from datetime import date
from io import BytesIO
from unittest import TestCase

from openpyxl import Workbook, load_workbook
from profile_excel import preview, workbook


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


class ProfileExcelTests(TestCase):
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
            self.assertEqual(next(book.active.values), ('车型','适用版本','生效日期','结束日期','权益内容','编号'))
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
