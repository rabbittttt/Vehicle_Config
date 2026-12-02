from datetime import datetime
from io import BytesIO
import unittest

from openpyxl import Workbook, load_workbook

from stage_workbook import (
    DAILY, SUMMARY, apply_edits, empty_workbook, export_workbook, import_workbook, module_import_edits, module_template,
)


def summary_cell(row, col, value):
    return dict(sheet=SUMMARY, row=row, col=col, value=value)


def daily_entry(stage, date, value):
    return dict(sheet=DAILY, model='测试车型', secondary=stage, date=date, value=value)


def quantity_workbook(sheets):
    book = Workbook()
    book.remove(book.active)
    for title, rows in sheets.items():
        sheet = book.create_sheet(title)
        for row in rows:
            sheet.append(row)
    raw = BytesIO()
    book.save(raw)
    book.close()
    return raw.getvalue()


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
            summary_cell(2, 9, '2026-11-01'), summary_cell(3, 9, '2026-11-30'),
            daily_entry('一期', '2026-11-01', 8), daily_entry('一期', '2026-11-02', 6),
            daily_entry('二期', '2026-11-01', 12),
        ]
        self.data = apply_edits(empty_workbook(), edits)

    def test_off_schedule_dates_export_losslessly_and_reimport_as_read_only(self):
        selection = {'scope':'reporting','sheets':[DAILY]}
        raw = export_workbook(self.data,selection)
        with BytesIO(raw) as stream:
            book = load_workbook(stream)
            sheet = book['小订进度']
            column = next(cell.column for cell in sheet[1] if cell.value=='只读日期 2026-11-01')
            cell = sheet.cell(3,column)
            self.assertEqual(cell.value,12)
            cell.value = 10
            output = BytesIO()
            book.save(output)
            book.close()
        self.assertEqual(module_import_edits(self.data,raw,'reporting'),[])
        with self.assertRaisesRegex(ValueError,'只读日期'):
            module_import_edits(self.data,output.getvalue(),'reporting')

    def assert_import_matches_edits(self, raw, scope, expected_edits):
        edits = module_import_edits(self.data, raw, scope)
        actual = apply_edits(self.data, edits)
        expected = apply_edits(self.data, expected_edits)
        self.assertEqual({s['name']: s['rows'] for s in actual['sheets']},
                         {s['name']: s['rows'] for s in expected['sheets']})

    def test_historical_daily_stage_has_stable_independent_d1(self):
        raw = export_workbook(empty_workbook())
        book = load_workbook(BytesIO(raw))
        daily = book[DAILY]
        daily.title = '小订by天'
        book[SUMMARY].title = '车型汇总'
        daily.delete_rows(1, daily.max_row)
        daily.append(['代际名','2026-11-01','2026-11-03','二级代际名'])
        daily.append(['早开车型',9,None,None])
        daily.append(['旧车型',None,0,'一期'])
        daily.append(['代际名','2026-11-05','二级代际名'])
        daily.append(['旧车型',11,'一期'])
        daily.append(['旧车型',22,'二期'])
        out = BytesIO()
        book.save(out)
        book.close()
        data = import_workbook(out.getvalue())
        selection = {'scope':'reporting','sheets':[DAILY]}
        self.assertEqual(len(data['sheets'][0]['rows']), 1)
        def exported(data, **filters):
            raw = export_workbook(data, {**selection, **filters})
            book = load_workbook(BytesIO(raw))
            head, *rows = book[DAILY].values
            book.close()
            return {(r[0],r[1]):dict(zip(head,r)) for r in rows}
        rows = exported(data)
        first = rows['旧车型','一期']
        self.assertEqual([first[d] for d in ('D1','D2','D3')], [0,None,11])
        self.assertEqual(rows['旧车型','二期']['D1'], 22)
        self.assertEqual(exported(data,dateFrom='2026-11-05')['旧车型','一期']['D3'], 11)
        self.assertEqual(module_import_edits(data,export_workbook(data,selection),'reporting'), [])
        updates = quantity_workbook({DAILY:[['代际名','二级代际名','D1'],['旧车型','一期',4]]})
        edits = module_import_edits(data,updates,'reporting')
        self.assertEqual(len(edits),1)
        cleared = apply_edits(data,[{**edits[0],'value':None}])
        self.assertEqual(exported(cleared)['旧车型','一期']['D3'], 11)
        self.assertEqual(exported(apply_edits(cleared,module_import_edits(cleared,updates,'reporting')))['旧车型','一期']['D1'],4)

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
            with self.assertRaisesRegex(ValueError, '阶段汇总 I2'):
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
        with self.assertRaisesRegex(ValueError,'阶段汇总 M2'):
            module_import_edits(self.data,bad,'schedule')

    def test_reporting_daily_rejects_calendar_quantities(self):
        for rows in [
            [['代际名','二级代际名','2026-11-02'],['测试车型','一期',0]],
            [['代际名',datetime(2026,11,2),'二级代际名'],['测试车型',8,'一期']],
            [['车型','发布阶段','日期','小订量'],['测试车型','一期','2026/11/02',0]],
            [['车型','发布阶段','D1','2026-11-02'],['测试车型','一期',3,0]],
        ]:
            with self.subTest(header=rows[0]), self.assertRaisesRegex(ValueError,'D1'):
                module_import_edits(self.data,quantity_workbook({DAILY:rows}),'reporting')

    def test_reporting_summary_ignores_schedule_fields_and_updates_selected_stage(self):
        selection = {'sheets': [SUMMARY], 'models': ['二期']}
        raw = change_export(self.data, selection, [
            (SUMMARY, 'C2', '外部资料'), (SUMMARY, 'I2', '无效日程日期'),
            (SUMMARY, 'W1', '小订后退定\n 占比'), (SUMMARY, 'W2', '=NA()'),
            (SUMMARY, 'Z1', '首销期\n 留存大定'), (SUMMARY, 'Z2', 0),
            (SUMMARY, 'AC2', '=IFERROR(AB2/Z2,"")'),
        ])
        self.assert_import_matches_edits(raw, 'reporting', [summary_cell(3, 26, 0)])

    def test_day_columns_resolve_each_stage_start_and_preserve_empty_cells(self):
        raw = quantity_workbook({
            DAILY:[['车型','发布阶段','D2','D1','D3'],
                   ['测试车型','一期',0,None,None],['测试车型','二期',4,6],['测试车型','一期',None,None,9]],
            '小转大进度':[['代际名','二级代际名','D2','D1'],['测试车型','二期',0,4]],
        })
        expected = [daily_entry('一期','2026-11-02',0),daily_entry('一期','2026-11-03',9),
                    daily_entry('二期','2026-12-01',4),daily_entry('二期','2026-11-30',6)]
        expected += [dict(sheet='小转大进度',model='测试车型',secondary='二期',day=day,value=qty)
                     for day,qty in [(2,0),(1,4)]]
        self.assert_import_matches_edits(raw,'reporting',expected)
        self.assertEqual(module_import_edits(apply_edits(self.data,expected),raw,'reporting'),[])

    def test_daily_wide_rejects_invalid_or_ambiguous_quantities(self):
        header = ['车型','发布阶段','D1','D2']
        for rows, problem in [
            ([header,['测试车型','一期',1],['测试车型','一期',2]], '重复|多条'),
            ([['车型','发布阶段','D1','D1'],['测试车型','一期',2,3]], '重复'),
            ([['车型','发布阶段','D0'],['测试车型','一期',3]], '日序'),
            ([header,['测试车型','一期',None,1.5]], '整数'),
            ([header,['不存在','一期',0]], '不存在|找不到|核对|未找到'),
        ]:
            with self.subTest(rows=rows), self.assertRaisesRegex(ValueError,problem):
                module_import_edits(self.data,quantity_workbook({DAILY:rows}),'reporting')

    def test_daily_missing_start_only_blocks_nonblank_day_values(self):
        data = apply_edits(self.data,[summary_cell(3,9,None)])
        rows = [['代际名','二级代际名','D2'],['测试车型','二期',None]]
        self.assertEqual(module_import_edits(data,quantity_workbook({DAILY:rows}),'reporting'),[])
        rows[1][2] = 0
        with self.assertRaisesRegex(ValueError,'开始日期|开始日'):
            module_import_edits(data,quantity_workbook({DAILY:rows}),'reporting')

    def test_daily_ambiguous_schedule_dates_cannot_locate_day_one(self):
        # Old databases may contain two summary rows with the same stage identity.
        data = self.data
        rows = data['sheets'][0]['rows']
        second_start = rows[1].copy()
        second_start[8] = '2026-11-10'
        rows.append(second_start)
        raw = quantity_workbook({DAILY:[['车型','发布阶段','D1'],['测试车型','一期',3]]})
        with self.assertRaisesRegex(ValueError,'多条|重复|唯一|冲突'):
            module_import_edits(data,raw,'reporting')

    def test_review_template_preserves_backfill_until_a_different_total_is_entered(self):
        data = apply_edits(self.data,[summary_cell(2,9,'2026-11-01'),summary_cell(2,10,'2026-11-02')])
        self.assertEqual(data['sheets'][0]['rows'][1][15],14)
        book = load_workbook(BytesIO(module_template('reporting')))
        self.addCleanup(book.close)
        review = book.active
        review.append(['测试车型','一期'])
        total = review.cell(2,[cell.value for cell in review[1]].index('总小订')+1)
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
        self.assertEqual(module_import_edits(data,export_workbook(data,{'sheets':[SUMMARY]}),'reporting'),[])
        for name in ('阶段汇总','小订进度'):
            with self.subTest(name=name):
                book = load_workbook(BytesIO(module_template('reporting')))
                sheet = book[name]
                sheet.append(['测试车型','一期',6])
                out = BytesIO()
                book.save(out)
                book.close()
                with self.assertRaisesRegex(ValueError,'无小订'):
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
            daily.append(['代际名','D1','合计','二级代际名','D2'])
            daily.append(['测试车型',daily_value,'=BROKEN()','一期',0])
            daily.append(['总计','=BROKEN()','=BROKEN()'])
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
            daily.append(['代际名','二级代际名','D2'])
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

    def test_daily_quantities_require_an_unambiguous_target_record(self):
        data = self.data
        daily = next(sheet for sheet in data['sheets'] if sheet['name'] == DAILY)
        daily['rows'] = [['代际名', '2026-11-01', '合计', '二级代际名'],
                         ['测试车型', 8, 8, '一期'], ['测试车型', 12, 12, '一期']]
        daily['headerRows'] = [1]
        for quantity in (8,16):
            with self.subTest(quantity=quantity):
                raw = quantity_workbook({DAILY:[['车型','发布阶段','D1'],['测试车型','一期',quantity]]})
                with self.assertRaisesRegex(ValueError, '多条|重复|唯一'):
                    module_import_edits(data, raw, 'reporting')


if __name__ == '__main__':
    unittest.main()
