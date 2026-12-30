import base64
import json
import sqlite3
import os
from contextlib import closing
from datetime import datetime
from io import BytesIO
from tempfile import TemporaryDirectory
from threading import Thread
import unittest
from unittest.mock import patch
from urllib.error import HTTPError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from openpyxl import Workbook, load_workbook
from pathlib import Path
from server import make_server
from stage_workbook import DAILY, PROGRESS_SHEETS, SUMMARY, SUMMARY_FIELDS


def stage_field(row, col, value):
    return {'sheet': SUMMARY, 'row': row, 'col': col, 'value': value}


def daily_count(day, value):
    return {'sheet': DAILY, 'model': '车型甲', 'date': day, 'value': value}


def setUpModule():
    # These fixtures create workbooks only. Keep the application default independent.
    from unittest import enterModuleContext
    from unittest.mock import patch
    enterModuleContext(patch.dict("os.environ", ORDER_SOURCE_MODE="excel"))


class CampaignApiTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.server = make_server(self.root, port=0)
        self.addCleanup(self.server.server_close)
        worker = Thread(target=self.server.serve_forever, daemon=True)
        worker.start()
        self.addCleanup(worker.join)
        self.addCleanup(self.server.shutdown)
        self.base = f'http://127.0.0.1:{self.server.server_port}/vehicle-config/api/'
        with urlopen(self.base + 'session') as response:
            self.token = json.load(response)['csrf']

    def post(self, action, body, token=None):
        return urlopen(Request(self.base + 'campaign/' + action, data=json.dumps(body).encode(),
                               headers={'X-CSRF-Token': self.token if token is None else token}))

    def draft(self):
        with urlopen(self.base + 'campaign/state') as response:
            return json.load(response)

    def test_cancel_total_accepts_order_analysis_value_only(self):
        edit = stage_field(2,22,7)
        body = {'revision':0, 'edits':[stage_field(2,1,'车型甲')], 'scopeStages':[['车型甲','']]}
        with patch('server.build_order_preview',return_value={'rows':[{'edit':edit}]}):
            with self.post('order-analysis-preview',body) as response:
                verified = json.load(response)['rows'][0]['edit']
        for changed in (stage_field(2,22,8),dict(verified,value=0),dict(stage_field(2,22,4),sheet='车型汇总')):
            with self.assertRaises(HTTPError) as failed:
                self.post('preview',{**body,'edits':[*body['edits'],changed]})
            self.assertEqual(failed.exception.code,400)
            failed.exception.close()
        with self.post('save',{**body,'owner':'测试','edits':[*body['edits'],verified]}) as response:
            self.assertEqual(json.load(response)['sheets'][0]['rows'][1][21],7)

    def test_order_analysis_preview_uses_shared_files_and_unsaved_editor_without_saving(self):
        directory = self.root/'shared'/'订单汇总'
        directory.mkdir(parents=True)
        book = Workbook()
        model = '车型甲'
        sheet = book.active
        sheet.title = model + 'by天'
        sheet.append(['周期', 'D1', 'D2'])
        sheet.append(['时间', datetime(2020, 1, 1), datetime(2020, 1, 2)])
        sheet.append(['当日直接大定数量', 12, 0])
        book.save(directory/'鸿蒙智行首销期订单节奏.xlsx')
        book.close()
        edits = [stage_field(2, 1, model), stage_field(2, 11, '2020-01-01'),
                 stage_field(2, 12, '2020-01-02'),
                 {'sheet':'直接大定进度', 'model':model, 'secondary':'', 'day':1, 'section':1, 'value':9}]
        body = {'revision':0, 'merge':True, 'edits':edits, 'scopeStages':[[model, '']]}
        with patch.dict(os.environ, SHARED_DATA_ROOT=str(directory.parent)):
            with self.post('order-analysis-preview',body) as response:
                preview = json.load(response)
            with self.post('order-analysis-preview',{**body, 'scopeStages':[]}) as response:
                self.assertFalse(json.load(response)['rows'])
            with self.post('order-analysis-check',{**body, 'scopeSheet':'直接大定进度'}) as response:
                self.assertEqual(json.load(response)['rows'], [
                    dict(model=model, secondary='', day=1, after=12),
                    dict(model=model, secondary='', day=2, after=0)])
            with self.assertRaises(HTTPError) as rejected:
                self.post('order-analysis-check',{**body, 'scopeSheet':SUMMARY})
            self.assertEqual(rejected.exception.code,400)
            rejected.exception.close()
        values = [r for r in preview['rows'] if r['sheet']=='直接大定进度' and r.get('edit')]
        self.assertEqual([(r['day'], r['before'], r['after']) for r in values], [(1, 9, 12), (2, None, 0)])
        self.assertEqual(self.draft()['revision'],0)
        selected = next(r['edit'] for r in values if r['day']==2)
        with self.post('save', {**body, 'edits':[*edits, selected], 'owner':'测试'}) as response:
            state = json.load(response)
        row = next(s for s in state['sheets'] if s['name']=='直接大定进度')['rows'][1]
        self.assertEqual(row[1:3], [9, 0])
        self.assertEqual(state['publishedRevision'], 0)

    def test_vehicle_profile_workbook_previews_new_model_and_saves_both_drafts_atomically(self):
        def download(**options):
            body = {'rows':{'benefits':[], 'rivals':[]}, **options}
            request = Request(self.base+'profiles/category-workbook', data=json.dumps(body).encode(),
                              headers={'X-CSRF-Token':self.token})
            with urlopen(request) as response:
                return load_workbook(BytesIO(response.read()))

        book = download(template=True)
        self.assertEqual(book.sheetnames, ['车型与日程','购车权益','营销事件','竞品车型','渠道门店数'])
        self.assertEqual(book.active.max_column,17)
        self.assertNotIn('编号',next(book['购车权益'].values))
        model = '问界 M9 2026款'
        book.active.append([model,'首销','高配','40–50万'])
        book['竞品车型'].append(['问界 M9','竞品甲、竞品乙'])
        book['购车权益'].append([model,'明补','随车礼包','购车礼','','2026-12-01'])
        book['营销事件'].append(['2026-12-12 14:30','冬季发布会',model])
        raw = BytesIO()
        book.save(raw)
        book.close()
        empty = {'benefits':[], 'rivals':[]}
        preview_body = dict(revision=0,edits=[],merge=True,name='资料.xlsx',
                            content=base64.b64encode(raw.getvalue()).decode(), data=empty, models=dict(empty,events=[]))
        with self.post('profile-import-preview',preview_body) as response:
            result = json.load(response)
        self.assertEqual(self.draft()['revision'],0)
        data = {scope:value['rows'] for scope,value in result['profiles'].items()}
        self.assertEqual([r['name'] for r in data['rivals']],['竞品甲','竞品乙'])
        self.assertEqual(data['benefits'][0]['model'],model)
        self.assertEqual(data['events'][0]['models'],[model])
        edits = result['edits']
        for source, expected_name in [('editor',model),('draft',None),('published',None)]:
            book = download(source=source,revision=0,edits=edits,campaignRevision=0,profileRevision=0)
            self.assertEqual(book.active['A2'].value,expected_name)
            self.assertEqual(book.active['O1'].value,'价格档位')
            self.assertEqual(book.active['O2'].value,'40–50万' if expected_name else None)
            book.close()
        body = dict(revision=0,merge=True,edits=edits,owner='联合验收',profileData=data,profileRevision=19)
        with self.assertRaises(HTTPError) as stale:
            self.post('profile-save',body)
        with stale.exception as response:
            self.assertEqual(response.code,409)
        self.assertEqual(self.draft()['revision'],0)
        body['profileRevision']=0
        with self.post('profile-save',body) as response:
            saved=json.load(response)
        self.assertEqual(saved['campaign']['sheets'][0]['rows'][1][:3],[model,'首销','高配'])
        self.assertEqual(saved['profiles']['draft'],data)
        self.assertEqual(saved['profiles']['revision'],1)
        self.assertEqual(saved['profiles']['publishedRevision'],0)
        for campaign_revision, profile_revision in [(0,1),(1,0)]:
            with self.assertRaises(HTTPError) as stale:
                download(source='draft',campaignRevision=campaign_revision,profileRevision=profile_revision)
            with stale.exception as response:
                self.assertEqual(response.code,409)
                self.assertIn('重新打开导出',json.load(response)['error'])
        book = download(source='draft',campaignRevision=1,profileRevision=1)
        self.assertEqual(book.active['A2'].value,model)
        book.close()
        # Changes confined to either draft don't invalidate the published snapshot.
        book = download(source='published',campaignRevision=0,profileRevision=0)
        self.assertIsNone(book.active['A2'].value)
        book.close()

    def test_combined_history_filters_and_paginates_both_sources_together(self):
        def history(**params):
            with urlopen(self.base + 'change-history?' + urlencode(params)) as response:
                return json.load(response)

        self.assertEqual(history(), {'history': [], 'total': 0, 'page': 1})
        with closing(sqlite3.connect(self.root / 'campaigns' / 'campaigns.sqlite3')) as campaign, \
             closing(sqlite3.connect(self.root / 'rules' / 'rules.sqlite3')) as rules:
            with campaign, rules:
                for index in range(1, 24):
                    stamp = f'2026-11-20T00:00:{index:02d}+00:00'
                    campaign.execute('INSERT INTO publications VALUES(?,?,?,?)', (index, '{}', 'Operator', stamp))
                    rules.execute('INSERT INTO events VALUES(?,?,?,?,?,?)',
                                  (index, '保存草稿', 'operator', stamp, '{}', '[]'))

        first = history()
        last = history(page=99)
        self.assertEqual((first['total'], len(first['history']), last['page'], len(last['history'])), (46, 40, 2, 6))
        events = first['history'] + last['history']
        self.assertEqual([(event['id'], event['source']) for event in events],
                         [(index, source) for index in range(23, 0, -1) for source in ('campaign', 'rules')])
        self.assertEqual(history(q='OPERATOR')['total'], 46)
        self.assertEqual(history(q='订单规则')['total'], 23)
        self.assertEqual(history(q='#23')['history'], events[:2])
        self.assertEqual(history(page=2, q='无匹配'), {'history': [], 'total': 0, 'page': 1})
        with self.assertRaises(HTTPError) as error:
            history(page=0)
        with error.exception as response:
            self.assertEqual(response.code, 400)

    def save_edits(self, base, edits, **options):
        body = {'revision':base['revision'], 'owner':'协同验收', 'edits':edits, 'merge':True, **options}
        if base.get('viewToken'):
            body['viewToken'] = base['viewToken']
        with self.post('save', body) as response:
            return json.load(response)

    def test_history_preview_is_bounded_and_matches_the_full_comparison(self):
        from campaign_store import CampaignStore
        from product_profiles import save
        store = CampaignStore(self.root)
        store.save(0, [stage_field(i+2,1,f'车型{i}') for i in range(43)], '甲', publish=True)
        save(store.connect, dict(benefits=[],rivals=[],events=[
            dict(id='1',name='发布会',time='2026-12-01',models=['问界'])]),0,'乙',True)
        changes = [dict(table='gen_names', id=str(i), field='记录', before=None,
                        after=dict(source=str(i), target=f'标准{i}')) for i in range(8)]
        with closing(sqlite3.connect(self.root/'rules'/'rules.sqlite3')) as db, db:
            db.execute('INSERT INTO events VALUES(?,?,?,?,?,?)',
                       (1,'草稿','丙','2026-12-03','{}',json.dumps(changes)))

        def get(path):
            with urlopen(self.base+path) as response:
                return json.load(response)
        records = get('change-history?preview=1')['history']
        self.assertEqual(len(records),3)
        for record in records:
            source = record['source']
            detail = get(f'{source}/history/1?page=1')
            self.assertNotIn('data',detail)
            self.assertEqual(record['preview']['changes'],detail['changes'][:6])
            self.assertEqual(record['preview']['total'],{'campaign':43,'rules':8,'profiles':3}[source])
        self.assertIn('data',get('rules/history/1'))
        self.assertNotIn('preview',get('change-history')['history'][0])

    def test_history_detail_uses_the_selected_edition_and_publish_baseline(self):
        from campaign_store import CampaignStore
        from product_profiles import save
        store = CampaignStore(self.root)
        def detail(source, ident, page=1):
            with urlopen(self.base + f'{source}/history/{ident}?page={page}') as response:
                return json.load(response)
        store.save(0, [stage_field(2,1,'车型甲'),stage_field(2,4,'纯电')], '甲', publish=True)
        store.save(1, [stage_field(2,4,'增程')], '甲', publish=True)
        store.save(2, [stage_field(2,4,'其他')], '乙')
        self.assertIn([SUMMARY,'车型甲','修改','能源类型','纯电','增程'], detail('campaign',2)['changes'])
        one = dict(id='0',model='车型甲',version='',start='2026-01-01',end='',details='原权益')
        original = dict(benefits=[one],rivals=[])
        save(store.connect,original,0,'甲',True)
        draft = dict(benefits=[{**one,'details':'草稿权益'}],rivals=[])
        save(store.connect,draft,1,'甲',False)
        final = dict(benefits=[{**one,'details':'正式权益','version':['Pro','Max']}],rivals=[])
        save(store.connect,final,2,'乙',True)
        self.assertEqual(detail('profiles',2)['changes'][0][-2:], ['原权益','草稿权益'])
        changes = detail('profiles',3)['changes']
        self.assertIn(['原权益','正式权益'], [r[-2:] for r in changes])
        self.assertIn(['全部版本',['Pro','Max']], [r[-2:] for r in changes])
        many = dict(benefits=[{**one,'id':str(i),'details':str(i)} for i in range(25)],rivals=[])
        save(store.connect,many,3,'甲',False)
        first, second = detail('profiles',4), detail('profiles',4,2)
        self.assertTrue(first['hasMore'])
        self.assertEqual(len(first['changes']),40)
        self.assertNotEqual(first['changes'][0],second['changes'][0])
        for source in ('profiles','campaign'):
            with self.assertRaises(HTTPError) as failed:
                detail(source,999)
            with failed.exception as response:
                self.assertEqual(response.code,400)

    def conflicts(self, base, edits, **options):
        with self.assertRaises(HTTPError) as failed:
            self.save_edits(base, edits, **options)
        with failed.exception as response:
            self.assertEqual(response.code, 409)
            return json.load(response)['conflicts']

    def test_same_row_number_for_concurrent_new_models(self):
        base = self.draft()
        self.save_edits(base, [stage_field(2,1,'甲'),stage_field(2,4,'纯电')])
        self.save_edits(base, [stage_field(2,1,'乙'),stage_field(2,4,'增程')])
        rows = self.draft()['sheets'][0]['rows'][1:]
        self.assertEqual({r[0]:r[3] for r in rows}, {'甲':'纯电', '乙':'增程'})

    def test_conflict_choice_is_tied_to_the_value_seen_and_save_is_atomic(self):
        self.save_edits(self.draft(), [stage_field(2,1,'车型甲'),stage_field(2,3,'原档位')])
        base = self.draft()
        self.save_edits(base, [stage_field(2,3,'档位甲')])
        edits = [stage_field(2,3,'我的档位'),stage_field(2,4,'增程')]
        only, = self.conflicts(base, edits)
        self.assertEqual((only['base'], only['local'], only['current']), ('原档位','我的档位','档位甲'))
        self.assertNotIn('增程', self.draft()['sheets'][0]['rows'][1])
        self.save_edits(self.draft(), [stage_field(2,3,'档位乙')])
        choices = {only['id']:{'choice':'mine','current':only['current']}}
        revised, = self.conflicts(base, edits, resolutions=choices)
        self.assertEqual(revised['current'], '档位乙')
        choices = {revised['id']:{'choice':'theirs','current':revised['current']}}
        self.save_edits(base, edits, resolutions=choices)
        self.assertEqual(self.draft()['sheets'][0]['rows'][1][2:4], ['档位乙','增程'])

    def test_same_daily_value_is_idempotent_and_days_merge(self):
        self.save_edits(self.draft(), [stage_field(2,1,'车型甲')])
        base = self.draft()
        first = daily_count('2026-11-26', 0)
        self.save_edits(base, [first])
        revision = self.draft()['revision']
        self.save_edits(base, [first])
        self.assertEqual(self.draft()['revision'], revision)
        self.save_edits(base, [daily_count('2026-11-27',5)])
        daily_sheet = next(s for s in self.draft()['sheets'] if s['name'] == DAILY)
        head, row = daily_sheet['rows'][:2]
        self.assertEqual([row[head.index(day)] for day in ('2026-11-26','2026-11-27')], [0,5])

    def test_second_save_compares_against_visible_values(self):
        self.save_edits(self.draft(), [stage_field(2,1,'车型甲'),stage_field(2,3,'原档位'),stage_field(2,4,'纯电')])
        base = self.draft()
        self.save_edits(base, [stage_field(2,3,'其他人已改')])
        local = self.save_edits(base, [stage_field(2,4,'增程')])
        self.assertEqual(local['sheets'][0]['rows'][1][2:4], ['原档位','增程'])
        self.assertEqual(self.draft()['sheets'][0]['rows'][1][2:4], ['其他人已改','增程'])
        edits = [stage_field(2,3,'我的新档位')]
        only, = self.conflicts(local, edits)
        self.assertEqual((only['base'], only['current']), ('原档位','其他人已改'))
        self.save_edits(local, edits, resolutions={only['id']:{'choice':'mine','current':only['current']}})
        self.assertEqual(self.draft()['sheets'][0]['rows'][1][2:4], ['我的新档位','增程'])

    def test_existing_daily_cell_follows_its_date_when_an_earlier_column_is_added(self):
        self.save_edits(self.draft(), [
            stage_field(2,1,'车型甲'), daily_count('2026-11-27', 3)])
        base = self.draft()
        daily_rows = next(s['rows'] for s in base['sheets'] if s['name'] == DAILY)
        local = {'sheet':DAILY, 'row':2, 'col':daily_rows[0].index('2026-11-27')+1, 'value':8}
        self.save_edits(base, [daily_count('2026-11-26', 9)])
        self.save_edits(base, [local])
        head, row = next(s['rows'] for s in self.draft()['sheets'] if s['name'] == DAILY)
        self.assertEqual([row[head.index(day)] for day in ('2026-11-26', '2026-11-27')], [9, 8])

    def test_rename_merges_with_another_stage_and_preserves_reporting(self):
        base = self.draft()
        self.save_edits(base,[stage_field(2,1,'车型甲'),stage_field(3,1,'车型乙'),
                              daily_count('2026-11-26',4)])
        base = self.draft()
        self.save_edits(base,[stage_field(3,3,'他人的档位')])
        visible = self.save_edits(base,[stage_field(2,1,'甲新名'), stage_field(3,4,'我的能源')])
        self.assertNotIn('他人的档位', visible['sheets'][0]['rows'][2])
        shared = self.draft()
        self.assertEqual(shared['sheets'][0]['rows'][2][2:4], ['他人的档位','我的能源'])
        report = next(s for s in shared['sheets'] if s['name'] == DAILY)
        head, row = report['rows'][:2]
        self.assertEqual((row[0], row[head.index('2026-11-26')]), ('甲新名',4))

    def test_conflicting_rename_does_not_discard_other_edits(self):
        self.save_edits(self.draft(),[stage_field(2,1,'车型甲'),stage_field(3,1,'车型乙')])
        base = self.draft()
        self.save_edits(base,[stage_field(2,1,'甲的新名称'),stage_field(3,3,'他人的档位')])
        edits = [stage_field(2,1,'我的甲名称'),stage_field(3,4,'我的能源')]
        conflict, = self.conflicts(base, edits)
        visible = self.save_edits(base, edits, resolutions={
            conflict['id']:{'choice':'theirs','current':conflict['current']}})
        rows = {row[0]:row for row in self.draft()['sheets'][0]['rows'][1:]}
        self.assertEqual(set(rows), {'甲的新名称','车型乙'})
        self.assertEqual(rows['车型乙'][2:4], ['他人的档位','我的能源'])
        self.assertNotIn('他人的档位', next(row for row in visible['sheets'][0]['rows'] if row[0]=='车型乙'))

    def test_publish_versions_and_custom_export_without_excel_source(self):
        edits = [{'sheet':'阶段汇总','row':2,'col':1,'value':'测试车型'},
                 {'sheet':'阶段汇总','row':2,'col':9,'value':'2026-11-25'},
                 {'sheet':'小订进度','model':'测试车型','date':'2026-11-25','value':0},
                 {'sheet':'小订进度','model':'测试车型','date':'2026-11-26','value':12},
                 {'sheet':'小转大进度','model':'测试车型','day':1,'value':0},
                 {'sheet':'直接大定进度','model':'测试车型','day':1,'value':4}]
        with self.post('save', {'revision':0,'edits':edits,'owner':'测试编辑'}) as response:
            draft = json.load(response)
        with urlopen(self.base + 'campaign/published') as response:
            self.assertEqual(json.load(response)['revision'], 0)
        with self.post('publish', {'revision':draft['revision'],'edits':[],'owner':'测试发布'}) as response:
            self.assertEqual(json.load(response)['publishedRevision'], 1)
        with urlopen(self.base + 'campaign/published?revision=1') as response:
            edition = json.load(response)
            self.assertEqual(edition['sheets'][0]['rows'][1][0], '测试车型')
            sheets = {sheet['name']:sheet for sheet in edition['sheets']}
            self.assertNotIn('大定进度', sheets)
            direct = sheets['直接大定进度']['rows']
            self.assertEqual(direct[1][direct[0].index('D1')], 4)
        with self.post('export', {'scope':'reporting','sheets':['小订进度'],'models':['测试车型'],
                                  'dateFrom':'2026-11-25','dateTo':'2026-11-25'}) as response:
            book = load_workbook(BytesIO(response.read()), data_only=True)
        try:
            self.assertEqual(book.sheetnames, ['小订进度'])
            entries = list(book.active.values)
            self.assertIn(0, entries[1])
            self.assertNotIn(12, entries[1])
        finally:
            book.close()

    def test_module_templates_are_blank_and_import_only_entered_quantities(self):
        def template(scope):
            with urlopen(self.base+'campaign/template?scope='+scope) as response:
                self.assertEqual(response.headers.get_content_type(),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                raw = response.read()
            self.assertEqual(preview(scope, raw), [])
            book = load_workbook(BytesIO(raw))
            self.addCleanup(book.close)
            self.assertTrue(all(sheet.max_row==1 for sheet in book))
            return book

        def preview(scope, raw):
            with self.post('module-import-preview', {
                'scope':scope, 'revision':revision, 'name':'已填写的模板.xlsx',
                'content':base64.b64encode(raw).decode('ascii'),
            }) as response:
                return json.load(response)['edits']

        def fill_and_save(scope, book):
            output = BytesIO()
            book.save(output)
            edits = preview(scope, output.getvalue())
            with self.post('save', {'revision':revision,'edits':edits,'owner':'验收'}) as response:
                return json.load(response)

        revision = 0
        schedule = template('schedule')
        self.assertEqual(schedule.sheetnames,[SUMMARY])
        self.assertEqual(schedule.active.max_column,17)
        schedule.active.append(['车型甲','阶段一','高配','20–25万','纯电','发布',datetime(2026,11,1),'下午',
                                datetime(2026,11,2)])
        state = fill_and_save('schedule',schedule)
        revision = state['revision']
        self.assertEqual(state['sheets'][0]['rows'][1][7:9],['2026-11-01','2026-11-02'])
        self.assertEqual(state['sheets'][0]['rows'][1][14],'20–25万')
        template('schedule')  # The saved vehicle must not appear in a new template.

        report = template('reporting')
        self.assertEqual(report.sheetnames,['阶段汇总','小订进度',*PROGRESS_SHEETS])
        for sheet in report:
            self.assertEqual(sheet.freeze_panes,'C2')
            if sheet.title!='阶段汇总':
                self.assertEqual([cell.value for cell in sheet[1]], [*SUMMARY_FIELDS[:2],*[f'D{n}' for n in range(1,71)]])
            sheet.append(['车型甲','阶段一'])
        report['小订进度']['H2'] = 0  # D6 with a 2 November preorder start
        for name in PROGRESS_SHEETS:
            report[name]['C2'] = 5
        review = report['阶段汇总']
        columns = list(next(review.values))
        self.assertEqual(columns,['代际名','二级代际名','首销期留存大定','首销期锁单'])
        review.cell(2,columns.index('首销期锁单')+1,7)
        state = fill_and_save('reporting',report)
        sheets = {item['name']:item['rows'] for item in state['sheets']}
        self.assertEqual(sheets[DAILY][1][sheets[DAILY][0].index('2026-11-07')],0)
        self.assertEqual(sheets[SUMMARY][1][SUMMARY_FIELDS.index('首销期锁单')],7)
        for name in PROGRESS_SHEETS:
            self.assertEqual(sheets[name][1][sheets[name][0].index('D1')],5)
        with self.post('template?scope=reporting&view=directOrders', {
                'stages':[{'model':'新增车型','secondary':'发布','noSmallOrders':True}]}) as response:
            selected = load_workbook(BytesIO(response.read()),read_only=True)
        try:
            self.assertEqual(selected.active.title,'阶段汇总')
            self.assertEqual(selected.sheetnames,report.sheetnames)
            self.assertTrue(all(ws.max_row==1 for ws in selected))
        finally:
            selected.close()
        with self.assertRaises(HTTPError) as failed:
            urlopen(self.base+'campaign/template?scope=other')
        self.assertEqual(failed.exception.code,400)
        failed.exception.close()

    def test_schedule_only_exports_selected_stage_and_saved_edition(self):
        values = [(2, 1, '车型甲'), (2, 2, '甲一期'), (2, 3, '标准'),
                  (2, 9, '2026-11-04'), (2, 10, '2026-11-06'), (2, 28, 35),
                  (3, 1, '车型甲'), (3, 2, '甲二期')]
        edits = [{'sheet': SUMMARY, 'row': row, 'col': col, 'value': value}
                 for row, col, value in values]
        with self.post('publish', {'revision': 0, 'edits': edits, 'owner':'测试发布'}) as response:
            revision = json.load(response)['revision']
        with self.post('save', {'revision': revision, 'owner':'测试编辑', 'edits': [
                {'sheet': SUMMARY, 'row': 2, 'col': 3, 'value': '新档位'}]}) as response:
            self.assertTrue(json.load(response)['hasUnpublishedChanges'])
        for source, tier in [('draft', '新档位'), ('published', '标准')]:
            with self.post('export', {'scope': 'schedule', 'models': ['甲一期'], 'source': source,
                                      'sheets': [SUMMARY, '大定进度']}) as response:
                book = load_workbook(BytesIO(response.read()), read_only=True)
            try:
                self.assertEqual(book.sheetnames, [SUMMARY])
                headers, row = list(book.active.values)
                self.assertEqual(headers, tuple(SUMMARY_FIELDS[:15]+SUMMARY_FIELDS[30:34]))
                self.assertEqual(row[:3], ('车型甲', '甲一期', tier))
                self.assertEqual(row[8], datetime(2026, 11, 4))
                self.assertEqual(row[12], 3)
            finally:
                book.close()

    def test_publication_preview_returns_json_without_writing_or_requiring_an_owner(self):
        body = {'revision': 0, 'edits': [{'sheet':SUMMARY, 'row':2, 'col':1, 'value':'车型甲'}]}
        with self.post('publish-preview', body) as response:
            preview = json.load(response)
        self.assertEqual((preview['revision'], preview['publishedRevision'], preview['error']), (0, 0, ''))
        table, = preview['changes']
        self.assertEqual((table['name'], table['added'], table['stages']), (SUMMARY, 1, [['车型甲', '']]))
        for request, token, expected in ((body, 'invalid', 403), ({**body, 'revision':1}, None, 409)):
            with self.assertRaises(HTTPError) as failed:
                self.post('publish-preview', request, token)
            self.assertEqual(failed.exception.code, expected)
            failed.exception.close()
        with urlopen(self.base + 'campaign/state') as response:
            state = json.load(response)
        self.assertEqual((state['revision'], state['publishedRevision'], state['hasUnpublishedChanges']), (0, 0, False))

    def test_campaign_publication_history_excludes_initial_version_and_drafts(self):
        def history(query=''):
            with urlopen(self.base + 'campaign/history' + query) as response:
                return json.load(response)

        self.assertEqual(history(), {'history': [], 'total': 0, 'page': 1})
        with self.post('save', {'revision': 0, 'owner':'测试编辑', 'edits': [
                {'sheet': SUMMARY, 'row': 2, 'col': 1, 'value': '车型甲'}]}) as response:
            draft_revision = json.load(response)['revision']
        self.assertEqual(history()['total'], 0)
        with self.post('publish', {'revision': draft_revision, 'edits': [], 'owner':'测试发布'}) as response:
            published_revision = json.load(response)['publishedRevision']
        entry, = history()['history']
        self.assertEqual((entry['id'], entry['kind']), (published_revision, '发布'))
        self.assertEqual(entry['actor'], '测试发布')
        self.assertIsInstance(datetime.fromisoformat(entry['time']), datetime)
        self.assertEqual(history('?q=does-not-match')['total'], 0)

    def test_retired_routes_leave_the_database_unchanged(self):
        for path, expected in [('campaign/import',404), ('campaign/import-preview',404),
                               ('campaign/undo-import',404), ('rules/reload',404), ('campaign/export',400)]:
            with self.subTest(path=path):
                request = Request(self.base + path, data=b'{}', headers={'X-CSRF-Token':self.token})
                with self.assertRaises(HTTPError) as failed:
                    urlopen(request)
                self.assertEqual(failed.exception.code, expected)
                failed.exception.close()
        self.assertEqual(self.draft()['revision'], 0)

    def test_invalid_upload_and_missing_csrf_leave_empty_draft(self):
        for body, token, status in (({'revision':0,'content':'bad'}, None, 404),
                                    ({'revision':0,'content':'anything'}, 'invalid', 403)):
            with self.assertRaises(HTTPError) as failed:
                self.post('import', body, token)
            self.assertEqual(failed.exception.code, status)
            failed.exception.close()
        with urlopen(self.base + 'campaign/state') as response:
            state = json.load(response)
            self.assertEqual(state['revision'], 0)
            self.assertFalse(state['hasUnpublishedChanges'])

    def test_campaign_rename_and_delete_sync_or_warn_rules(self):
        rules_data = {
            'gen_names': [],
            'option_names': [],
            'merge_groups': [{'id': 'm1', 'name': '合组', 'members': ['问界 M9 2026款', '问界 M9T 2026款']}],
            'battery_rules': [{'id': 'b1', 'generation': ['问界 M9 2026款'], 'version': [], 'sku': [], 'capacity': '52度'}],
            'option_prices': [{'id': 'p1', 'generation': '问界 M9 2026款', 'category': '外观', 'name': '白',
                               'price': 0, 'default': True, 'versions': [], 'match_versions': [], 'seat': ''}],
        }
        with urlopen(Request(self.base + 'rules/save',
                             data=json.dumps({'data': rules_data, 'revision': 0, 'owner': '规则员'}).encode(),
                             headers={'X-CSRF-Token': self.token})) as response:
            self.assertEqual(json.load(response)['draft']['revision'], 1)
        with self.post('save', {'revision': 0, 'owner': '编辑', 'edits': [stage_field(2, 1, '问界 M9 2026款')]}) as response:
            created = json.load(response)
        with self.post('save', {'revision': created['revision'], 'owner': '编辑',
                                'edits': [stage_field(2, 1, '问界 M9 新版 2026款')]}) as response:
            renamed = json.load(response)
        self.assertEqual(renamed['rulesUpdatedCount'], 3)
        with urlopen(self.base + 'rules/state') as response:
            rules_state = json.load(response)
        self.assertEqual(rules_state['draft']['data']['option_prices'][0]['generation'], '问界 M9 新版 2026款')
        with self.post('save', {'revision': renamed['revision'], 'owner': '编辑',
                                'edits': [{'sheet': SUMMARY, 'action': 'deleteModel', 'value': '问界 M9 新版 2026款'}]}) as response:
            deleted = json.load(response)
        self.assertEqual(deleted['rulesDeletedReferences'], 3)
