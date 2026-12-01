from datetime import datetime
from io import BytesIO
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import to_excel

from stage_workbook import (
    DAILY, SUMMARY, apply_edits, empty_workbook, export_workbook, module_import_edits, module_template,
    template_stages,
)


def summary_cell(row, col, value):
    return dict(sheet=SUMMARY, row=row, col=col, value=value)


def daily_entry(stage, date, value):
    return dict(sheet=DAILY, model='测试车型', secondary=stage, date=date, value=value)


def change_export(data, selection, changes):
    exported = export_workbook(data, selection)
    book = load_workbook(BytesIO(exported))
    try:
        for sheet, address, value in changes:
            book[sheet][address] = value
        result = BytesIO()
        book.save(result)
        return result.getvalue()
    finally:
        book.close()


class ModuleImportTests(unittest.TestCase):
    def setUp(self):
        edits = [
            summary_cell(2, 1, '测试车型'), summary_cell(2, 2, '一期'), summary_cell(2, 3, '标准'),
            summary_cell(2, 26, 28), summary_cell(3, 1, '测试车型'), summary_cell(3, 2, '二期'),
            summary_cell(3, 3, '运动'), summary_cell(3, 26, 9),
            daily_entry('一期', '2026-11-01', 8), daily_entry('一期', '2026-11-02', 6),
            daily_entry('二期', '2026-11-01', 12),
        ]
        self.data = apply_edits(empty_workbook(), edits)

    def assert_import_matches_edits(self, raw, scope, expected_edits):
        edits = module_import_edits(self.data, raw, scope)
        actual = apply_edits(self.data, edits)
        expected = apply_edits(self.data, expected_edits)
        self.assertEqual({s['name']: s['rows'] for s in actual['sheets']},
                         {s['name']: s['rows'] for s in expected['sheets']})

    def test_schedule_round_trip_matches_stage_and_preserves_reporting(self):
        selection = {'scope': 'schedule', 'models': ['二期']}
        self.assert_import_matches_edits(export_workbook(self.data, selection), 'schedule', [])
        raw = change_export(self.data, selection, [(SUMMARY, 'C2', '高配')])
        self.assert_import_matches_edits(raw, 'schedule', [summary_cell(3, 3, '高配')])

    def test_schedule_import_ignores_other_sheets_and_business_metrics(self):
        book = load_workbook(BytesIO(export_workbook(self.data)))
        try:
            summary = book[SUMMARY]
            summary['C2'] = '增配'
            summary['D1'] = '内部标记'
            summary['D2'] = '#REF!'
            summary['M2'] = '=BROKEN()'
            summary['P2'] = '=NA()'
            summary['AD1'] = '总小订'
            summary['AE1'] = '临时指标'
            summary['AE2'] = '#REF!'
            summary['AF2'] = '#DIV/0!'
            book.create_sheet('小订按天')['XFD1'] = '=NA()'
            out = BytesIO()
            book.save(out)
            self.assert_import_matches_edits(out.getvalue(), 'schedule', [summary_cell(2, 3, '增配')])
            summary['I2'] = '=1/0'
            out = BytesIO()
            book.save(out)
            with self.assertRaisesRegex(ValueError, '车型汇总 I2'):
                module_import_edits(self.data, out.getvalue(), 'schedule')
        finally:
            book.close()

    def test_schedule_duration_is_read_only_for_stages_with_a_historical_override(self):
        summary = self.data['sheets'][0]
        summary['literalCells'] = ['2:13']
        changes = [(SUMMARY,'M2',4), (SUMMARY,'N2','=BROKEN()'), (SUMMARY,'M3','#REF!'),
                   (SUMMARY,'O1','小订期天数'), (SUMMARY,'O3','#DIV/0!')]
        raw = change_export(self.data, {'scope':'schedule'}, changes)
        self.assert_import_matches_edits(raw,'schedule',[summary_cell(2,13,4)])
        bad = change_export(self.data, {'scope':'schedule'}, [(SUMMARY,'M2','#REF!')])
        with self.assertRaisesRegex(ValueError,'车型汇总 M2'):
            module_import_edits(self.data,bad,'schedule')

    def test_reporting_daily_round_trip_preserves_other_dates_and_accepts_zero(self):
        selection = {'sheets': [DAILY], 'models': ['一期'], 'dateFrom': '2026-11-02', 'dateTo': '2026-11-02'}
        self.assert_import_matches_edits(export_workbook(self.data, selection), 'reporting', [])
        raw = change_export(self.data, selection, [(DAILY, 'B2', 0)])
        self.assert_import_matches_edits(raw, 'reporting', [daily_entry('一期', '2026-11-02', 0)])

    def test_reporting_summary_ignores_schedule_fields_and_updates_selected_stage(self):
        selection = {'sheets': [SUMMARY], 'models': ['二期']}
        raw = change_export(self.data, selection, [
            (SUMMARY, 'C2', '外部资料'), (SUMMARY, 'I2', '无效日程日期'),
            (SUMMARY, 'W1', '小订后退定\n 占比'), (SUMMARY, 'W2', '=NA()'),
            (SUMMARY, 'Z1', '首销期\n 留存大定'), (SUMMARY, 'Z2', 0),
            (SUMMARY, 'AC2', '=IFERROR(AB2/Z2,"")'),
        ])
        self.assert_import_matches_edits(raw, 'reporting', [summary_cell(3, 26, 0)])

    def test_labelled_reporting_sheets_match_columns_and_dates_and_preserve_empty_cells(self):
        book = Workbook()
        sheet = book.active
        sheet.title = DAILY
        sheet.append(['小订量','日期','发布阶段','车型'])
        for index, day in enumerate(('2026/11/2',datetime(2026,11,3),to_excel(datetime(2026,11,4)))):
            sheet.append([index,day,'一期','测试车型'])
        sheet.append([None,'待定','二期','测试车型'])
        progress = book.create_sheet('小转大进度')
        progress.append(['小转大量','车型','第几天','发布阶段'])
        progress.append([4,'测试车型','D1','二期'])
        progress.append([0,'测试车型',2,'二期'])
        expected = [daily_entry('一期',f'2026-11-0{day}',day-2) for day in (2,3,4)]
        expected += [dict(sheet=progress.title,model='测试车型',secondary='二期',day=day,value=qty)
                     for day,qty in [(1,4),(2,0)]]
        raw = BytesIO()
        book.save(raw)
        book.close()
        self.assert_import_matches_edits(raw.getvalue(),'reporting',expected)

    def test_labelled_reporting_rejects_ambiguous_or_incomplete_quantities(self):
        for bad_row, problem in ((['测试车型','一期','2026-11-02',3],'匹配多条记录'),
                                 (['测试车型','一期',None,0],'缺少日期'),
                                 (['测试车型','一期','2026/11/31',2],'第 3 行'),
                                 (['测试车型','一期','2026-11-04',1.5],'数量须为整数')):
            with self.subTest(problem=problem):
                book = Workbook()
                sheet = book.active
                sheet.title = DAILY
                sheet.append(['车型','发布阶段','日期','小订量'])
                sheet.append(['测试车型','一期','2026-11-02',2])
                sheet.append(bad_row)
                raw = BytesIO()
                book.save(raw)
                book.close()
                with self.assertRaisesRegex(ValueError,problem):
                    module_import_edits(self.data,raw.getvalue(),'reporting')

    def test_review_template_preserves_backfill_until_a_different_total_is_entered(self):
        data = apply_edits(self.data,[summary_cell(2,9,'2026-11-01'),summary_cell(2,10,'2026-11-02')])
        self.assertEqual(data['sheets'][0]['rows'][1][15],14)
        book = load_workbook(BytesIO(module_template('reporting',template_stages(data),'businessTotals')))
        self.addCleanup(book.close)
        review = book.active
        total = review.cell(2,[cell.value for cell in review[1]].index('总小订')+1)
        self.assertIn('自动回填',review.cell(1,total.column).comment.text)
        def preview(value):
            total.value = value
            out = BytesIO()
            book.save(out)
            return module_import_edits(data,out.getvalue(),'reporting')
        self.assertEqual(preview(None),[])
        self.assertEqual(preview(14),[])
        edits = preview(18)
        self.assertEqual(edits,[summary_cell(2,16,18)])
        saved = apply_edits(data,edits)
        self.assertIn('2:16',saved['sheets'][0]['reportedTotals'])
        changed = apply_edits(saved,[daily_entry('一期','2026-11-01',9)])
        self.assertEqual(changed['sheets'][0]['rows'][1][15],18)

    def test_no_preorder_stage_cannot_receive_preorder_amounts_through_reporting_import(self):
        data = apply_edits(self.data,[summary_cell(2,9,'NA')])
        data = apply_edits(data,[summary_cell(2,16,88)])
        self.assertEqual(module_import_edits(data,export_workbook(data),'reporting'),[])
        for name, cells in ((SUMMARY,[('C2',6)]),
                            (DAILY,[('A3','测试车型'),('B3','一期'),('C3','2026/11/5'),('D3',1)])):
            with self.subTest(name=name):
                book = load_workbook(BytesIO(module_template('reporting',template_stages(data))))
                sheet = book[name]
                for address,value in cells:
                    sheet[address].value = value
                out = BytesIO()
                book.save(out)
                book.close()
                with self.assertRaisesRegex(ValueError,'无小订阶段'):
                    module_import_edits(data,out.getvalue(),'reporting')

    def test_labelled_progress_does_not_treat_a_vehicle_named_like_a_header_as_end_of_sheet(self):
        data = apply_edits(self.data,[summary_cell(4,1,'车型')])
        book = Workbook()
        sheet = book.active
        sheet.title = '小转大进度'
        sheet.append(['车型','发布阶段','第几天','小转大量'])
        sheet.append(['车型',None,1,5])
        sheet.append(['测试车型','一期',1,6])
        raw = BytesIO()
        book.save(raw)
        book.close()
        edits = module_import_edits(data,raw.getvalue(),'reporting')
        self.assertEqual([edit['value'] for edit in edits],[5,6])

    def test_reporting_import_reads_only_model_quantities_and_validates_their_formulas(self):
        name = '小转大进度'
        def workbook(daily_value, progress_value):
            book = Workbook()
            daily = book.active
            daily.title = DAILY
            daily.append(['代际名','2026-11-01','合计','二级代际名'])
            daily.append(['测试车型',daily_value,'=BROKEN()','一期'])
            daily.append(['总计','=BROKEN()','=BROKEN()'])
            daily.append(['代际名','2026-11-02','合计','二级代际名'])
            daily.append(['测试车型',0,'=BROKEN()','一期'])
            progress = book.create_sheet(name)
            progress.append(['代际名','二级代际名','留资','总小订','D1'])
            progress.append(['测试车型','一期','=NOW()','=BROKEN()',progress_value])
            progress.append(['合计',None,None,None,'=BROKEN()'])
            progress.append(['=BROKEN()','未填报',None,'=BROKEN()'])
            progress.append(['代际名','比例说明','D1'])
            progress.append(['测试车型',None,'=BROKEN()'])
            with BytesIO() as stream:
                book.save(stream)
                book.close()
                return stream.getvalue()

        raw = workbook(5, 7)
        self.assert_import_matches_edits(raw, 'reporting', [
            daily_entry('一期','2026-11-01',5), daily_entry('一期','2026-11-02',0),
            dict(sheet=name,model='测试车型',secondary='一期',day=1,value=7)])
        for daily_value, progress_value, address in (('=BROKEN()',7,'B2'), (5,'=BROKEN()','E2')):
            with self.subTest(address=address), self.assertRaisesRegex(ValueError,address):
                module_import_edits(self.data,workbook(daily_value,progress_value),'reporting')

    def test_reporting_requires_stage_identity_only_for_rows_that_supply_quantities(self):
        book = Workbook()
        try:
            daily = book.active
            daily.title = DAILY
            daily.append(['代际名','二级代际名','2026-11-02'])
            daily.append(['测试车型','一期',3])
            sheet = book.create_sheet(SUMMARY)
            sheet.append(['内部注记','产品档位'])
            sheet.append(['#REF!','过往阶段'])
            def read():
                stream = BytesIO()
                book.save(stream)
                return module_import_edits(self.data,stream.getvalue(),'reporting')
            expected = apply_edits(self.data,[daily_entry('一期','2026-11-02',3)])
            self.assertEqual(apply_edits(self.data,read()),expected)
            sheet['C1'] = '总小订'
            self.assertEqual(apply_edits(self.data,read()),expected)
            sheet['C2'] = 0
            with self.assertRaisesRegex(ValueError,'缺少代际名'):
                read()
            sheet['D1'], sheet['E1'] = '车型名称','二级代际名'
            sheet['D2'], sheet['E2'] = '测试车型','二期'
            sheet['D3'], sheet['E3'] = '#REF!','忽略行'
            expected = apply_edits(expected,[summary_cell(3,16,0)])
            self.assertEqual(apply_edits(self.data,read()),expected)
        finally:
            book.close()

    def test_duplicate_daily_observations_only_accept_unchanged_values(self):
        data = empty_workbook()
        daily = next(sheet for sheet in data['sheets'] if sheet['name'] == DAILY)
        daily['rows'] = [['代际名', '2026-11-01', '合计', '二级代际名'],
                         ['测试车型', 8, 8, '一期'], ['测试车型', 12, 12, '一期']]
        self.assertEqual(module_import_edits(data, export_workbook(data), 'reporting'), [])
        for changed in (16, 12):
            with self.subTest(changed=changed):
                raw = change_export(data, {}, [(DAILY, 'B2', changed)])
                with self.assertRaisesRegex(ValueError, '2026-11-01.*匹配多条记录'):
                    module_import_edits(data, raw, 'reporting')


if __name__ == '__main__':
    unittest.main()
