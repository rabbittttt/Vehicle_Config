from datetime import datetime
from io import BytesIO
import unittest

from openpyxl import Workbook, load_workbook

from stage_workbook import (DAILY, SUMMARY, apply_edits, empty_workbook, module_import_edits, module_template)
from tests.workbook_fixture import export_workbook, import_workbook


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

    def test_reporting_export_round_trips_writable_columns_only(self):
        selection = {'scope':'reporting','sheets':[SUMMARY,DAILY]}
        raw = export_workbook(self.data,selection)
        book = load_workbook(BytesIO(raw))
        self.addCleanup(book.close)
        self.assertEqual(next(book[SUMMARY].values),('代际名','二级代际名','首销期留存大定','首销期锁单'))
        self.assertEqual(list(book[SUMMARY].values)[1],('测试车型','一期',28,None))
        self.assertTrue(all(cell.value.startswith('D') for cell in book[DAILY][1][2:]))
        self.assertEqual(book[DAILY].max_row,2)
        self.assertEqual(book[DAILY]['C2'].value,8)
        self.assertEqual(module_import_edits(self.data,raw,'reporting'),[])
        changed = change_export(self.data,selection,[(SUMMARY,'C2',0),(SUMMARY,'D2',5)])
        self.assert_import_matches_edits(changed,'reporting',[summary_cell(2,26,0),summary_cell(2,28,5)])

    def test_reporting_export_distinguishes_empty_and_named_stages(self):
        name = '小订期退订进度'
        data = apply_edits(self.data,[
            summary_cell(4,1,'测试车型'),
            dict(sheet=name,model='测试车型',secondary='',day=1,value=0),
            dict(sheet=name,model='测试车型',secondary='一期',day=1,value=5),
        ])
        def export(models):
            raw = export_workbook(data,dict(scope='reporting',models=models,sheets=[SUMMARY,name]))
            book = load_workbook(BytesIO(raw),read_only=True)
            try:
                return [[row[1] for row in list(ws.values)[1:]] for ws in book]
            finally:
                book.close()
        self.assertEqual(export([['测试车型','']]),[[None],[None]])
        self.assertEqual(export([['测试车型','一期'],['测试车型','二期']]),[['一期','二期'],['一期']])
        self.assertEqual(export(['测试车型']),export([]))
        self.assertEqual(export(['一期']),export([['测试车型','一期']]))
        with self.assertRaisesRegex(ValueError,'不存在'):
            export([['测试车型','旧阶段']])
        with self.assertRaisesRegex(ValueError,'无效'):
            export([['测试车型',None]])

    def test_old_read_only_dates_can_only_be_reimported_unchanged(self):
        def old_file(value):
            return quantity_workbook({DAILY:[['代际名','二级代际名','只读日期 2026-11-01'],['测试车型','二期',value]]})
        self.assertEqual(module_import_edits(self.data,old_file(12),'reporting'),[])
        with self.assertRaisesRegex(ValueError,'只读日期'):
            module_import_edits(self.data,old_file(10),'reporting')

    def assert_import_matches_edits(self, raw, scope, expected_edits):
        edits = module_import_edits(self.data, raw, scope)
        actual = apply_edits(self.data, edits)
        expected = apply_edits(self.data, expected_edits)
        self.assertEqual({s['name']: s['rows'] for s in actual['sheets']},
                         {s['name']: s['rows'] for s in expected['sheets']})

    def test_historical_daily_stage_outside_schedule_is_excluded(self):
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
        self.assertEqual(rows, {})
        updates = quantity_workbook({DAILY:[['代际名','二级代际名','D1'],['旧车型','一期',4]]})
        with self.assertRaisesRegex(ValueError, '找不到车型阶段'):
            module_import_edits(data,updates,'reporting')

    def test_delete_model_removes_all_stages_and_shifts_only_surviving_coordinates(self):
        edits = [summary_cell(n,1,name) for n,name in enumerate(('问界 M9 2026款','问界 M9 2027款','问界 M9 2026款'),2)]
        edits += [summary_cell(4,2,'首发')]
        for stage in ('','首发'):
            edits.append(dict(sheet='直接大定进度',model='问界 M9 2026款',secondary=stage,day=1,value=7))
        edits.append(dict(sheet='直接大定进度',model='问界 M9 2027款',day=1,value=0))
        before = apply_edits(empty_workbook(),edits)
        before['sheets'][0]['literalCells'] = ['2:15','3:15','4:15']
        delete = dict(sheet=SUMMARY,action='deleteModel',value='问界 M9 2026款')
        after = apply_edits(before,[delete])
        self.assertEqual(after['sheets'][0]['literalCells'], ['2:15'])
        self.assertEqual([r[0] for r in after['sheets'][0]['rows'][1:]], ['问界 M9 2027款'])
        detail = next(s for s in after['sheets'] if s['name']=='直接大定进度')
        self.assertEqual(detail['rows'][1][:2], ['问界 M9 2027款',0])
        self.assertFalse(any(r and r[0]==delete['value'] for s in after['sheets'] for r in s['rows']))
        self.assertEqual(len(before['sheets'][0]['rows']),4)

    def test_schedule_round_trip_matches_stage_and_preserves_reporting(self):
        selection = {'scope': 'schedule', 'models': ['二期']}
        self.assert_import_matches_edits(export_workbook(self.data, selection), 'schedule', [])
        raw = change_export(self.data, selection, [(SUMMARY, 'C2', '高配')])
        self.assert_import_matches_edits(raw, 'schedule', [summary_cell(3, 3, '高配')])

    def test_price_tier_matches_stage_and_survives_blank_or_legacy_import(self):
        data = apply_edits(self.data, [summary_cell(2, 15, '20万以下'), summary_cell(3, 15, '25–30万')])
        header = ['代际名','二级代际名','产品档位','价格档位']
        for cols, tier in [(header[:3], []), (header, [None]), (header, ['  '])]:
            raw = quantity_workbook({'车型与日程': [cols, ['测试车型','二期','运动',*tier]]})
            self.assertEqual(module_import_edits(data, raw, 'schedule'), [])
        raw = quantity_workbook({'车型与日程': [header, ['测试车型','二期',None,'30–35万']]})
        self.assertEqual(module_import_edits(data, raw, 'schedule'), [summary_cell(3, 15, '30–35万')])
        self.assertEqual(module_import_edits(data, export_workbook(data, {'scope':'schedule'}), 'schedule'), [])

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
        self.assert_import_matches_edits(raw,'schedule',[])
        bad = change_export(self.data, {'scope':'schedule'}, [(SUMMARY,'M2','#REF!')])
        self.assertEqual(module_import_edits(self.data,bad,'schedule'),[])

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

    def test_review_template_import_cannot_override_calculated_quantities(self):
        data = apply_edits(self.data,[summary_cell(2,9,'2026-11-01'),summary_cell(2,10,'2026-11-02')])
        self.assertEqual(data['sheets'][0]['rows'][1][15],14)
        book = load_workbook(BytesIO(module_template('reporting')))
        self.addCleanup(book.close)
        review = book.active
        review.append(['测试车型','一期'])
        review.cell(1,review.max_column+1,'总小订')  # Extra read-only column in an older workbook.
        total = review.cell(2,review.max_column)
        def preview(value):
            total.value = value
            out = BytesIO()
            book.save(out)
            return module_import_edits(data,out.getvalue(),'reporting')
        self.assertEqual(preview(None),[])
        self.assertEqual(preview(14),[])
        self.assertEqual(preview(18),[])
        changed = apply_edits(data,[daily_entry('一期','2026-11-01',9)])
        self.assertEqual(changed['sheets'][0]['rows'][1][15],15)

    def test_no_preorder_stage_cannot_receive_preorder_amounts_through_reporting_import(self):
        data = apply_edits(self.data,[summary_cell(2,9,'NA')])
        self.assertEqual(module_import_edits(data,export_workbook(data,{'sheets':[SUMMARY]}),'reporting'),[])
        for name in ('阶段汇总','小订进度'):
            with self.subTest(name=name):
                book = load_workbook(BytesIO(module_template('reporting')))
                sheet = book[name]
                sheet.append(['测试车型','一期'])
                if name==SUMMARY:
                    sheet.cell(1,sheet.max_column+1,'小订及首销期退订总数')
                column = [c.value for c in sheet[1]].index('小订及首销期退订总数' if name==SUMMARY else 'D1')+1
                sheet.cell(2,column,6)
                out = BytesIO()
                book.save(out)
                book.close()
                if name==SUMMARY:
                    self.assertEqual(module_import_edits(data,out.getvalue(),'reporting'),[])
                else:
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
            self.assertEqual(apply_edits(self.data,read()),expected)
            sheet['C1'] = '首销期锁单'
            with self.assertRaisesRegex(ValueError,'缺少代际名'):
                read()
            sheet['D1'], sheet['E1'] = '车型名称','二级代际名'
            sheet['D2'], sheet['E2'] = '测试车型','二期'
            sheet['D3'], sheet['E3'] = '#REF!','忽略行'
            expected = apply_edits(expected,[summary_cell(3,28,0)])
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
