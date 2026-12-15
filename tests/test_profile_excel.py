from contextlib import closing
from datetime import date, datetime
from io import BytesIO
from unittest import TestCase

from openpyxl import Workbook, load_workbook
from profile_excel import category_preview, preview, workbook
from stage_workbook import SUMMARY, apply_edits, empty_workbook


def legacy_file(title, headers, rows):
    book = Workbook()
    sheet = book.active
    sheet.title = title
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    output = BytesIO()
    book.save(output)
    book.close()
    return {'raw': output.getvalue()}


def schedule(*names):
    return apply_edits(empty_workbook(), [dict(sheet=SUMMARY,row=i,col=1,value=name)
                                         for i,name in enumerate(names,2)])


class ProfileExcelTests(TestCase):
    def test_event_scopes_are_valid_without_a_schedule_and_round_trip(self):
        labels = ['鸿蒙智行','问界','智界','享界','尊界','尚界']
        headers = ['事件时间','事件名称','相关车型']
        def imported(entries, names=(), previous=None):
            data = dict(benefits=[],rivals=[],events=previous or [])
            file = legacy_file('营销事件', headers, entries)
            result = category_preview(schedule(*names),file,data,{},display_names={'M9旧名':'问界 M9 2026款'})
            return result['profiles']['events']
        entries = [['2026-12-15',name+'活动',name] for name in labels]
        events = imported(entries)['rows']
        self.assertEqual([e['models'] for e in events], [[s] for s in labels])
        known = ['问界 M9 2026款','智界 RX 2027款']
        self.assertEqual(imported(entries,known,events)['changes'], [])
        mixed = [
            ['2026-12-16','跨品牌','问界、M9旧名、尊界、智界 RX 2027款'],
            ['2026-12-17','全系','智界、鸿蒙智行、问界 M9 2026款'],
        ]
        rows = imported(mixed,known)['rows']
        self.assertEqual(rows[0]['models'],['问界','尊界','智界 RX 2027款'])
        self.assertEqual(rows[1]['models'],['鸿蒙智行'])
        self.assertEqual(imported(mixed,known,rows)['changes'],[])
        with self.assertRaisesRegex(ValueError,'未知车型'):
            imported([['2026-12-18','活动','问界、未知车型']],known)

    def test_event_template_dates_aliases_export_and_reimport(self):
        headers = ['事件时间','事件名称','相关车型']
        aliases = {'车型旧名':'车型 甲'}
        def read(file, events=None):
            data = dict(benefits=[],rivals=[],events=events or [])
            result = category_preview(schedule('车型旧名','乙'), file, data, {'events':[]}, display_names=aliases)
            return result['profiles']['events']
        incoming = legacy_file('营销事件',headers,[
            [datetime(2026,12,12,18,30),'发布会','车型旧名、乙'],
            [date(2026,12,13),'体验日','乙'],
            ['2026/1/3 0:00','开售','车型甲']])
        events = read(incoming)['rows']
        self.assertEqual([e['time'] for e in events],['2026-12-12 18:30','2026-12-13','2026-01-03 00:00'])
        self.assertEqual(events[0]['models'],['车型 甲','乙'])
        self.assertEqual(read(incoming,events)['changes'],[])
        duplicate = ['2026-12-12 09:00','同一场','乙']
        with self.assertRaisesRegex(ValueError,'第 3 行营销事件重复'):
            read(legacy_file('营销事件',headers,[duplicate,duplicate]))
        row = events[0]
        exported = workbook('events',[[row['time'],row['name'],'乙、车型 甲',row['id']]])
        self.assertEqual(read({'raw':exported},events)['changes'],[])
        with closing(load_workbook(BytesIO(exported))) as book:
            self.assertTrue(book.active.column_dimensions['D'].hidden)
            book.active['A2'] = datetime(2026,12,20,0,0)
            book.active['C2'] = None
            updated = BytesIO()
            book.save(updated)
        result = read({'raw':updated.getvalue()},events)
        self.assertEqual(result['rows'],[dict(row,time='2026-12-20 00:00'),*events[1:]])
        self.assertEqual(len(result['changes']),1)
        for cells, message in [
            (['2026-12-01','发布会','未知车型'],'第 2 行相关车型'),
            (['2026-12-01','发布会',''],'第 2 行请选择相关车型'),
            (['2026-02-30','体验日','乙'],'第 2 行事件时间')]:
            with self.subTest(cells=cells), self.assertRaisesRegex(ValueError,message):
                read(legacy_file('营销事件',headers,[cells]),events)

    def test_template_one_source_updates_only_its_own_targets_without_ids(self):
        source = '尊界 V800/V680 2026款'
        targets = ['尊界 V680 2026款', '尊界 V800 2026款']
        shared = dict(version=['D3P','D5M'], start='2026-12-01', end='', category='明补',
                      item='选配金', details='独立权益')
        other = dict(shared, model=targets[0], id='separate')
        data = dict(benefits=[other], rivals=[], benefitModelMatches={source:targets})

        def upload(details, version='D5M\nD3P', known=targets):
            file = legacy_file('购车权益', ['适用车型','权益分类','权益项目','权益内容','适用版本','生效日期','结束日期'],
                               [[source,'明补','选配金',details,version,'2026-12-01','']])
            return category_preview(schedule(*known), {**file,'reviewBenefitModels':True}, data, {'benefits':known})

        review = upload('新权益', known=targets[:1])
        self.assertEqual(review, {'benefitReview':{'known':targets[:1], 'missing':[(source,1)]}})
        added = upload('新权益')['profiles']['benefits']
        self.assertEqual(len(added['changes']), 2)
        unchanged, first, second = added['rows']
        self.assertEqual(unchanged, other)
        self.assertEqual([first['model'],second['model']], targets)
        self.assertEqual({row['sourceModel'] for row in (first,second)}, {source})
        self.assertEqual({row['sourceId'] for row in (first,second)}, {first['id']})
        self.assertNotEqual(first['id'], second['id'])
        data['benefits'] = added['rows']
        exported = {'raw':workbook('benefits', [first, second]), 'reviewBenefitModels':True}
        restored = category_preview(schedule(*targets), exported, data, {'benefits':targets})
        self.assertEqual(restored['profiles']['benefits'], {'rows':added['rows'], 'changes':[]})
        repeated = upload('新权益', 'D3P\nD5M')['profiles']['benefits']
        self.assertEqual(repeated, {'rows':added['rows'], 'changes':[]})
        edited = upload('更新权益')['profiles']['benefits']
        self.assertEqual(edited['rows'], [other, dict(first,details='更新权益'), dict(second,details='更新权益')])
        self.assertEqual(data['benefits'][1]['details'], '新权益')

    def test_template_explicit_source_id_and_exported_copy_ids_are_distinct(self):
        source, first, second = '原车型', '车型甲', '车型乙'
        data = dict(benefits=[], rivals=[], benefitModelMatches={source:[first,second]})
        original = dict(model=source, id='source-row', version='D5M', start='2026-12-01', end='',
                        category='其他权益', item='金融权益', details='方案一')

        def upload(*records):
            file = {'raw':workbook('benefits', list(records)), 'reviewBenefitModels':True}
            return category_preview(schedule(first,second), file, data, {'benefits':[first,second]})['profiles']['benefits']

        result = upload(original)
        a, b = data['benefits'] = result['rows']
        self.assertEqual(a['id'], original['id'])
        self.assertNotEqual(a['id'], b['id'])
        self.assertEqual([r['sourceId'] for r in (a,b)], ['source-row','source-row'])
        self.assertEqual(upload(original)['changes'], [])
        self.assertEqual(upload(dict(original, details='方案二'))['rows'],
                         [dict(a,details='方案二'), dict(b,details='方案二')])
        # A target can have its own mapping. Its exported row still only edits that copy.
        data['benefitModelMatches'][second] = [first,second]
        self.assertEqual(upload(a,b), {'rows':[a,b], 'changes':[]})
        self.assertEqual(upload(dict(b,details='乙专属'))['rows'], [a,dict(b,details='乙专属')])
        with self.assertRaisesRegex(ValueError, '编号与原车型不一致'):
            upload(dict(original,id=b['id']))

    def test_template_source_can_be_one_of_the_scheduled_targets(self):
        source, second = '日程甲', '日程乙'
        data = dict(benefits=[], rivals=[], benefitModelMatches={source:[source, second]})
        file = {'raw':workbook('benefits', [[source,'','2026-12-01','','共同礼包','']]),
                'reviewBenefitModels':True}
        def upload(raw):
            return category_preview(schedule(source,second), raw, data, {'benefits':[source,second]})['profiles']['benefits']
        first, other = data['benefits'] = upload(file)['rows']
        self.assertEqual([first['model'],other['model']], [source,second])
        self.assertEqual(upload(file)['changes'], [])
        exported = {'raw':workbook('benefits', [dict(first, details='甲专属'), other]), 'reviewBenefitModels':True}
        self.assertEqual(upload(exported)['rows'], [dict(first,details='甲专属'),other])

    def test_template_review_resolves_before_merge_and_ignores_stale_targets(self):
        source, target = '尊界 V800/V680 2026款', '尊界 V680&V800 2026款'
        existing = dict(id='original',model=target,version='D5M',start='2026-12-01',end='',details='原权益')
        data = {'rivals':[],'benefits':[existing]}
        raw = workbook('benefits',[[source,'D5M','2026-12-01','','新权益','']])
        def check(matches):
            return category_preview(schedule(target), {'raw':raw,'reviewBenefitModels':True},
                                    {**data,'benefitModelMatches':matches}, {'benefits':[target]})
        self.assertEqual(check({})['benefitReview'], {'known':[target],'missing':[(source,1)]})
        self.assertIn('benefitReview',check({source:'已移除的车型'}))
        self.assertEqual(check({source:target})['profiles']['benefits']['rows'],[dict(existing,details='新权益')])
        kept = check({source:source})['profiles']['benefits']['rows']
        self.assertEqual([row['model'] for row in kept],[target,source])
        self.assertEqual(data['benefits'][0]['details'],'原权益')

    def test_benefit_import_matches_display_names_without_rewriting_existing_records(self):
        original, standard = '智界RX 2027款', '智界 RX 2027款'
        benefit = dict(id='existing', model=original, version='Ultra', start='2026-11-01', end='', details='原权益')
        data = {'rivals':[], 'benefits':[benefit]}
        def import_row(model, details, ident):
            row = [model,'Ultra','2026-11-01','',details,ident]
            result = category_preview(schedule(standard), {'raw':workbook('benefits',[row])}, data,
                                      {'benefits':[standard]}, display_names={original:standard})
            return result['profiles']['benefits']
        for model in (original, standard):
            for ident in ('', 'existing'):
                with self.subTest(model=model,ident=ident):
                    self.assertEqual(import_row(model,'原权益',ident), {'rows':[benefit],'changes':[]})
                    modified = import_row(model, '新权益', ident)
                    self.assertEqual(modified['rows'],[{**benefit,'details':'新权益'}])
                    self.assertEqual(modified['changes'],[[standard+' · Ultra','权益内容：原权益','权益内容：新权益']])
        with self.assertRaisesRegex(ValueError,'车型不存在'):
            import_row('智界 RX 2028款','新权益','existing')

    def test_rival_series_can_be_added_with_or_without_competitors(self):
        existing = dict(id='linked',name='保留竞品',version='',price='',models=['问界 M5'])
        data = {'benefits':[], 'rivals':[existing], 'rivalSeries':['原有车系']}
        file = {'raw':workbook('rivals', [['问界 M5',''],['享界 S7','竞品甲、竞品乙'],
                                          ['尊界 V800',''],['原有车系','']])}
        result = category_preview(empty_workbook(),file,data,{'rivals':[], 'benefits':[]})
        self.assertEqual(result['edits'], [])
        imported = result['profiles']['rivals']
        self.assertEqual(imported['rivalSeries'], ['原有车系','享界 S7','尊界 V800'])
        self.assertEqual(imported['changes'], [
            ['享界 S7','','新增车系'], ['尊界 V800','','新增车系'], ['享界 S7','','竞品甲、竞品乙']])
        self.assertEqual([(r['name'],r['models']) for r in imported['rows']], [
            ('保留竞品',['问界 M5']), ('竞品甲',['享界 S7']), ('竞品乙',['享界 S7'])])
        self.assertEqual(data['rivalSeries'], ['原有车系'])
        saved = {**data,'rivals':imported['rows'],'rivalSeries':imported['rivalSeries']}
        self.assertEqual(preview('rivals',file,saved,[])['changes'], [])

    def test_only_explicit_single_series_can_be_created_from_excel(self):
        data = {'benefits':[],'rivals':[]}
        for header, model, error in [('车型','未知车型','车型不存在'),('车系','','有效的车系'),
                                    ('车系','尚界 Z7&Z7T','分别新增'),('车系','甲、乙','有效的车系')]:
            with self.subTest(header=header,model=model):
                file = legacy_file('竞品车型',[header,'竞品车型'],[[model,'竞品甲']])
                with self.assertRaisesRegex(ValueError, f'第 2 行.*{error}'):
                    preview('rivals',file,data,[])

    def test_category_import_recognizes_partial_workbooks_and_names_invalid_sheets(self):
        empty = {'benefits':[], 'rivals':[]}
        models = {'benefits':['甲'], 'rivals':['甲']}
        base = schedule('甲')
        file = legacy_file('竞品车型', ['车型','竞品车型'], [['甲','竞品一']])
        result = category_preview(base,file,empty,models)
        self.assertEqual(result['edits'],[])
        self.assertEqual(set(result['profiles']),{'rivals'})
        self.assertEqual(result['profiles']['rivals']['changes'],[['甲','','竞品一']])
        book = load_workbook(BytesIO(file['raw']))
        benefits = book.create_sheet('购车权益')
        benefits.append(['车型','适用版本','生效日期','结束日期','权益内容','编号'])
        benefits.append(['未知车型','','2026-12-01','','权益',''])
        output = BytesIO()
        book.save(output)
        book.close()
        with self.assertRaisesRegex(ValueError,'购车权益.*第 2 行车型不存在'):
            category_preview(base,{'raw':output.getvalue()},empty,models)
        self.assertEqual(empty, {'benefits':[], 'rivals':[]})
        with self.assertRaisesRegex(ValueError,'车型资料文件需要'):
            category_preview(base,legacy_file('选配金',['车型'],[['甲']]),empty,models)

    def test_category_roundtrip_and_old_sheet_preserves_category(self):
        item = dict(model='车甲',version='',start='2026-12-01',end='',details='购车礼',category='随车礼包',id='a')
        data = {'benefits':[item],'rivals':[]}
        file = {'raw':workbook('benefits',[item])}
        self.assertEqual(preview('benefits',file,data,['车甲'])['changes'],[])
        other = dict(item,id='',category='暗补',item='现车优惠')
        imported = preview('benefits',{'raw':workbook('benefits',[other])},data,['车甲'])
        self.assertEqual([(row['category'],row['item']) for row in imported['rows']],[('明补','随车礼包'),('暗补','现车优惠')])
        with self.assertRaisesRegex(ValueError,'第 2 行权益分类'):
            preview('benefits',{'raw':workbook('benefits',[dict(other,category='错误')])},data,['车甲'])
        old = legacy_file('购车权益',['车型','适用版本','生效日期','结束日期','权益内容','编号'],
                          [['车甲','','','','更新内容','a']])
        self.assertEqual(preview('benefits',old,data,['车甲'])['rows'],[dict(item,details='更新内容',category='明补',item='随车礼包')])
        book = load_workbook(BytesIO(file['raw']))
        self.assertEqual(book.active.data_validations.dataValidation[0].formula1,'"明补,暗补,其他权益"')
        book.close()

    def test_benefit_version_set_matches_without_id_and_can_be_reset(self):
        row = dict(id='old', model='甲', version='Max', start='2026-01-01', end='', details='购车礼')
        def imported(old, value, ident):
            raw = workbook('benefits', [['甲',value,'2026-01-01','','购车礼',ident]])
            return preview('benefits', {'raw':raw}, {'benefits':[old],'rivals':[]}, ['甲'])
        multi, = imported(row, 'Max\nPro', 'old')['rows']
        self.assertEqual(multi, {**row,'version':['Max','Pro']})
        self.assertEqual(imported(multi, 'Pro\nMax', '')['changes'], [])
        self.assertEqual(imported(multi, '', 'old')['rows'], [multi])
        self.assertEqual(imported(multi, '全部版本', 'old')['rows'], [{**row,'version':''}])
        with self.assertRaisesRegex(ValueError, '全部版本和具体版本'):
            imported(multi, '全部版本\nPro', 'old')

    def test_same_category_items_and_unscheduled_models_round_trip(self):
        model = '享界 S9 2026款'
        rows = [dict(model=model, id=f'b{i}', version='D5M', start='2026-12-01', end='',
                     category='其他权益', item=item, details=details)
                for i,(item,details) in enumerate([('金融权益','方案一\n方案二'), ('用户运营','积分奖励')])]
        data = {'benefits':rows, 'rivals':[]}
        file = {'raw':workbook('benefits',rows)}
        self.assertEqual(category_preview(empty_workbook(),file,data,{'benefits':[]})['profiles']['benefits']['changes'],[])
        candidate = {**rows[0],'model':'享界S9 2026款','id':'','details':'方案三'}
        previewed = preview('benefits',{'raw':workbook('benefits',[candidate])},data,[])
        self.assertEqual(previewed['rows'],[{**rows[0],'details':'方案三'},rows[1]])
        previous = legacy_file('购车权益', ['适用车型','权益分类','权益内容','适用版本','生效日期','结束日期'],
                               [[model,'选配金','历史补贴','D5M','2026-12-01','']])
        last = preview('benefits',previous,data,[])['rows'][-1]
        self.assertEqual((last['category'],last['item']),('明补','选配金'))

    def test_legacy_model_header_adds_to_same_named_series_but_new_header_can_replace(self):
        existing = {'benefits':[], 'rivals': [
            dict(id='legacy', name='往年竞品', version='', price='', models=['智界RX 2025款'])]}
        source = [['智界 RX','新竞品']]
        old_file = legacy_file('竞品车型', ['车型','竞品车型'], source)
        legacy = preview('rivals', old_file, existing, ['智界RX'])
        self.assertEqual(legacy['changes'], [['智界 RX','往年竞品','往年竞品、新竞品']])
        self.assertEqual([row['models'] for row in legacy['rows']], [['智界 RX'],['智界 RX']])
        new_file = {'raw':workbook('rivals', source)}
        modern = preview('rivals', new_file, existing, ['智界RX'])
        self.assertEqual(modern['changes'], [['智界 RX','往年竞品','新竞品']])
        self.assertEqual([row['models'] for row in modern['rows']], [[],['智界 RX']])

    def test_rival_import_merges_model_years_and_export_has_one_row_per_series(self):
        old_rows = [
            ['问界 M9 2024款', '外部甲、外部乙'],
            ['享界 S9 2026款', ''],
            ['问界 M9 Ultimate 2026款', '外部乙\n外部丙'],
            ['问界 M9&M9U 2026款', ''],
            ['享界 S9T 2025款', '外部丁'],
        ]
        rivals = [dict(id='a', name='外部甲', version='', price='', models=['问界 M9 2024款','享界 S9 2026款']),
                  dict(id='b', name='旧关联', version='旧版', price='30', models=['问界 M9 Ultra 2026款','享界 S9 2026款'])]
        data = {'benefits': [], 'rivals': rivals}
        old_file = legacy_file('竞品车型', ['车型','竞品车型'], old_rows)
        allowed = ['问界 M9', '享界 S9', '享界 S9T 2026款']
        updated = preview('rivals', old_file, data, allowed)
        self.assertEqual(updated['changes'], [['问界 M9','外部甲、旧关联','外部甲、旧关联、外部乙、外部丙'],
                                             ['享界 S9T','','外部丁']])
        self.assertEqual([(r['name'],r['models']) for r in updated['rows']], [
            ('外部甲',['问界 M9','享界 S9']), ('旧关联',['问界 M9','享界 S9']), ('外部乙',['问界 M9']),
            ('外部丙',['问界 M9']), ('外部丁',['享界 S9T'])])
        self.assertEqual(rivals[0]['models'], ['问界 M9 2024款','享界 S9 2026款'])
        self.assertEqual(preview('rivals', old_file, {**data,'rivals':updated['rows']}, allowed)['changes'], [])
        for template in (False, True):
            with self.subTest(template=template):
                rows = [[model, '' if template else value] for model, value in old_rows]
                with BytesIO(workbook('rivals', rows)) as stream:
                    book = load_workbook(stream, read_only=True)
                    self.assertEqual(list(book.active.values), [
                        ('车系','竞品车型'), ('问界 M9',None if template else '外部甲、外部乙、外部丙'),
                        ('享界 S9',None), ('享界 S9T',None if template else '外部丁')])
                    book.close()

    def test_legacy_combined_rows_add_to_each_member_and_series_edits_stay_independent(self):
        headers = ['车型','竞品车型']
        combined = '尚界 Z7&Z7T 2026款'
        source = [[combined,'共同竞品'],['尚界 Z7 2025款','Z7另一竞品'],['尚界 Z7T 2025款','']]
        current = [dict(id='z',name='Z7原竞品',price='',version='',models=['尚界 Z7 2024款']),
                   dict(id='t',name='Z7T原竞品',price='',version='',models=['尚界 Z7T 2024款'])]
        data = {'benefits':[],'rivals':current}
        result = preview('rivals', legacy_file('竞品车型',headers,source), data, [combined])
        self.assertEqual(result['changes'], [
            ['尚界 Z7','Z7原竞品','Z7原竞品、共同竞品、Z7另一竞品'], ['尚界 Z7T','Z7T原竞品','Z7T原竞品、共同竞品']])
        data = {**data,'rivals':result['rows']}
        self.assertEqual(data['rivals'][2]['models'], ['尚界 Z7','尚界 Z7T'])
        explicit = workbook('rivals', [['尚界 Z7','Z7原竞品']])
        updated = preview('rivals', {'raw':explicit}, data, [combined])
        self.assertEqual(updated['changes'], [['尚界 Z7','Z7原竞品、共同竞品、Z7另一竞品','Z7原竞品']])
        self.assertEqual(updated['rows'][2]['models'], ['尚界 Z7T'])
        raw = workbook('rivals', source)
        with BytesIO(raw) as stream:
            book = load_workbook(stream, read_only=True)
            self.assertEqual(list(book.active.values), [('车系','竞品车型'),('尚界 Z7','共同竞品、Z7另一竞品'),('尚界 Z7T','共同竞品')])
            book.close()

    def test_same_name_legacy_versions_preserve_all_links_and_blank_models(self):
        rivals=[dict(id='1',name='竞品',version='标准',price='20',models=['甲','乙']),
                dict(id='2',name='竞品',version='长续航',price='24',models=['甲']),
                dict(id='3',name='其他',version='',price='',models=['乙'])]
        raw=workbook('rivals',[['甲','竞品\n新增'],['乙','']])
        result=preview('rivals',{'raw':raw},{'benefits':[],'rivals':rivals},['甲','乙'])
        self.assertEqual(result['changes'],[['甲','竞品','竞品、新增']])
        self.assertEqual([r['models'] for r in result['rows']],[['甲','乙'],['甲'],['乙'],['甲']])
        self.assertEqual(result['rows'][1]['price'],'24')

    def test_benefit_blank_optional_fields_and_omitted_rows_are_preserved(self):
        row=dict(id='old',model='甲',name='首销',version='Pro',start='2026-01-01',end='2026-01-31',details='原内容')
        other={**row,'id':'other','model':'乙'}
        raw=workbook('benefits',[['甲','首销','','2026-01-01','','新内容','old']])
        result=preview('benefits',{'raw':raw},{'benefits':[row.copy(),other],'rivals':[]},['甲','乙'])
        self.assertEqual(result['rows'],[{**row,'details':'新内容'},other])
        self.assertEqual(len(result['changes']),1)
        with self.assertRaisesRegex(ValueError,'缺少工作表'):
            preview('rivals',{'raw':raw},{'benefits':[],'rivals':[]},[])

    def test_new_benefit_template_and_details_only_rows(self):
        raw = workbook('benefits', [['已有车型','','','','',''], ['甲','','','','免费充电','']])
        with BytesIO(raw) as stream:
            book = load_workbook(stream, read_only=True)
            self.assertEqual(next(book.active.values), ('车型','适用版本','生效日期','结束日期','权益内容','权益分类','权益项目','编号'))
            book.close()
        empty = {'benefits': [], 'rivals': []}
        result = preview('benefits', {'raw': raw}, empty, ['甲','已有车型'])
        row, = result['rows']
        self.assertEqual((row['model'],row['details'],row['start']), ('甲','免费充电',date.today().isoformat()))
        self.assertNotIn('name', row)
        self.assertTrue(row['id'])
        self.assertEqual(empty['benefits'], [])

        update = workbook('benefits', [['甲','','','','升级权益','']])
        updated = preview('benefits', {'raw':update}, {'benefits':[row],'rivals':[]}, ['甲'])
        edited, = updated['rows']
        self.assertEqual(edited, {**row, 'details':'升级权益'})

    def test_legacy_name_only_benefit_round_trips_in_new_and_old_files(self):
        old = dict(id='old',model='甲',name='首销礼遇',version='Max',start='2026-01-01',end='',details='')
        other = {**old,'id':'other','name':'焕新礼遇'}
        data = {'benefits':[old,other],'rivals':[]}
        raw = workbook('benefits', [['甲','Max','2026-01-01','','首销礼遇','old']])
        self.assertEqual(preview('benefits', {'raw':raw}, data, ['甲'])['changes'], [])
        old_file = legacy_file('购车权益', ['车型','权益名称','适用版本','生效日期','结束日期','权益内容','编号'],
                               [['甲','首销礼遇','Max','2026-01-01','','新增内容','']])
        result = preview('benefits', old_file, data, ['甲'])
        self.assertEqual(result['rows'], [{**old, 'details':'新增内容'},other])
        ambiguous = workbook('benefits', [['甲','Max','2026-01-01','','新内容','']])
        with self.assertRaisesRegex(ValueError, '匹配多个权益'):
            preview('benefits', {'raw':ambiguous}, data, ['甲'])
        self.assertEqual(old['details'], '')

    def test_competitor_exports_use_chinese_separator_and_read_old_cells(self):
        old_file = legacy_file('竞品车型',['车型','竞品车型'],[['甲','外部一\n外部二、外部三、外部二']])
        empty = {'benefits':[],'rivals':[]}
        rows = preview('rivals', old_file, empty, ['甲'])['rows']
        self.assertEqual([(r['name'],r['models']) for r in rows],
                         [(name,['甲']) for name in ('外部一','外部二','外部三')])
        raw = workbook('rivals', [['甲','外部一\n外部二、外部三']])
        with BytesIO(raw) as stream:
            book = load_workbook(stream, read_only=True)
            self.assertEqual(list(book.active.values)[1], ('甲','外部一、外部二、外部三'))
            book.close()
        self.assertEqual(preview('rivals', {'raw':raw}, {'benefits':[],'rivals':rows}, ['甲'])['changes'], [])
