import unittest
from io import BytesIO

from openpyxl import load_workbook

from stage_workbook import (BACKFILLED, COMPUTED, DAILY, SUMMARY, apply_edits, backfill_totals, empty_workbook, review_daily_totals)
from tests.workbook_fixture import export_workbook, import_workbook


def header_edit(col, value, row=2):
    return dict(sheet=SUMMARY,row=row,col=col,value=value)


def observation(name, day, value):
    return dict(sheet=name,model='甲',secondary='一期',section=1,day=day,value=value)


def schedule():
    return [header_edit(col,value) for col,value in [
        (1,'甲'),(2,'一期'),(9,'2026-01-01'),(10,'2026-01-02'),
        (11,'2026-02-01'),(12,'2026-02-02'),
    ]]


def sheet(data,name):
    return next(s for s in data['sheets'] if s['name']==name)


def review(data,col):
    row = sheet(data,SUMMARY)['rows'][1]
    return row[col-1] if len(row)>=col else None


class BackfillTests(unittest.TestCase):
    def test_rates_follow_their_business_totals_and_repair_old_net_rate(self):
        data = apply_edits(empty_workbook(),schedule()+[
            dict(header_edit(col,value),adminTotal=True)
            for col,value in [(16,200),(17,60),(19,100),(20,40),(22,10)]
        ]+[header_edit(26,40),header_edit(28,30)])
        summary = sheet(data,SUMMARY)
        summary['rows'][1][26] = .2
        summary['literalCells'].append('2:27')
        refreshed = backfill_totals(data)
        self.assertNotIn('2:27',sheet(refreshed,SUMMARY)['literalCells'])
        def rates(book):
            return [review(book,col) for col in (18,21,23,27,29,30)]
        self.assertEqual(rates(refreshed),[.3,.4,.05,.4,.75,.3])
        adjusted = apply_edits(refreshed,[dict(header_edit(19,80),adminTotal=True)])
        self.assertEqual(rates(adjusted),[.3,.5,.05,.5,.75,.375])
        empty = apply_edits(adjusted,[dict(header_edit(19,0),adminTotal=True)])
        self.assertEqual(rates(empty),[.3,None,.05,None,.75,None])

    def test_admin_totals_survive_refresh_and_keep_daily_evidence(self):
        initial = apply_edits(empty_workbook(), schedule()+[
            observation('小转大进度',1,2), observation('小转大进度',2,3)])
        cols = [16,17,19,20,22]
        fixed = apply_edits(initial,[dict(header_edit(col,v),adminTotal=True) for col,v in zip(cols,[10,4,7,3,2])])
        refreshed = backfill_totals(fixed)
        self.assertEqual([review(refreshed,col) for col in cols],[10,4,7,3,2])
        self.assertEqual(review(refreshed,18),0.4)
        self.assertEqual(review_daily_totals(refreshed)[2][17],5)
        resumed = apply_edits(refreshed,[dict(header_edit(17,None),adminTotal=True)])
        self.assertEqual(review(resumed,17),5)

    def test_daily_and_manual_totals_never_retain_a_second_comparison_value(self):
        initial = apply_edits(empty_workbook(), schedule()+[
            observation('小转大进度',1,17000), observation('小转大进度',2,126)])
        sheet(initial,SUMMARY)['importedTotals'] = {'2:16':0,'2:17':16050,'2:19':27163,'2:20':11113}
        refreshed = apply_edits(initial,[])
        self.assertNotIn('importedTotals',sheet(refreshed,SUMMARY))
        self.assertEqual(review(refreshed,17),17126)
        manual = apply_edits(initial,[dict(header_edit(17,17127),adminTotal=True)])
        self.assertEqual(review(manual,17),17127)
        self.assertEqual(review_daily_totals(manual)[2][17],17126)
        resumed = apply_edits(manual,[dict(header_edit(17,None),adminTotal=True)])
        self.assertEqual(review(resumed,17),17126)
        for col in (16,17,19,20):
            zero = apply_edits(initial,[dict(header_edit(col,0),adminTotal=True)])
            self.assertEqual(review(zero,col),0)
            self.assertNotIn('importedTotals',sheet(zero,SUMMARY))
        with self.assertRaisesRegex(ValueError,'刷新'):
            apply_edits(initial,[dict(header_edit(17,17126),adminTotal=True,correctOriginal=True)])

    def test_refund_review_sums_cumulative_launch_d1_and_subsequent_daily_counts(self):
        small, launch = '小订期退订进度', '首销期退订进度'
        data = apply_edits(empty_workbook(), schedule()+[header_edit(11,'2026-01-02'), header_edit(12,'2026-01-03'),
            header_edit(22,10), observation(small,1,4), observation(small,2,2),
            observation(launch,1,6), observation(launch,2,3)])
        self.assertEqual(review_daily_totals(data)[2][22],9)
        self.assertEqual(review(data,22),10)
        for changes in ([observation(launch,2,None)], [observation(launch,1,None)]):
            self.assertNotIn(22,review_daily_totals(apply_edits(data,changes))[2])

    def test_stage_deletion_preserves_manual_zero_and_updated_daily_evidence(self):
        source = apply_edits(empty_workbook(),[header_edit(1,'前一车型')]+[
            {**edit,'row':3} for edit in schedule()]+[
            observation('小转大进度',1,2), observation('小转大进度',2,0)])
        book = load_workbook(BytesIO(export_workbook(source)))
        book[SUMMARY]['Q3'] = 0
        stream = BytesIO()
        book.save(stream)
        book.close()
        imported = import_workbook(stream.getvalue())
        data = apply_edits(imported,[dict(sheet=SUMMARY,action='deleteModel',value='前一车型')])
        self.assertNotIn('importedTotals',sheet(data,SUMMARY))
        self.assertEqual(review(data,17),0)
        self.assertEqual(sheet(data,SUMMARY)['manualTotals'],['2:17'])
        self.assertEqual(review_daily_totals(data)[2][17],2)
        partial = apply_edits(data,[observation('小转大进度',2,None)])
        self.assertNotIn(17,review_daily_totals(partial)[2])
        fixed = apply_edits(partial,[observation('小转大进度',1,0), observation('小转大进度',2,0)])
        self.assertNotIn('importedTotals',sheet(fixed,SUMMARY))
        self.assertEqual(review(fixed,17),0)
        self.assertEqual(review_daily_totals(fixed)[2][17],0)

    def test_compact_quantity_sheet_only_requires_days_within_stage(self):
        base = apply_edits(empty_workbook(), schedule())
        book = load_workbook(BytesIO(export_workbook(base)))
        try:
            progress = book['小转大进度']
            progress.delete_rows(1,progress.max_row)
            progress.append(['代际名','二级代际名','开始大定日期','小转大结束日期','首销期天数','D1','D2','D3','D4'])
            progress.append(['甲','一期','2026-01-31','2026-02-05',None,2,0,None,5])
            book[SUMMARY]['Q2'] = 20
            stream = BytesIO()
            book.save(stream)
            book[SUMMARY]['Q2'] = None
            no_total = BytesIO()
            book.save(no_total)
        finally:
            book.close()
        imported = import_workbook(stream.getvalue())
        waiting = import_workbook(no_total.getvalue())
        progress = sheet(waiting,'小转大进度')
        self.assertEqual(progress['headerRows'],[1])
        self.assertEqual(review(imported,17),20)
        # D3 is empty and D4 is populated, but the scheduled launch ends at D2.
        self.assertEqual(review(waiting,17),2)
        self.assertEqual(review_daily_totals(imported)[2][17],2)
        extended = apply_edits(waiting,[header_edit(12,'2026-02-04')])
        self.assertIsNone(review(extended,17))
        self.assertEqual(review(apply_edits(extended,[observation('小转大进度',3,0)]),17),7)
        for data in (imported,waiting):
            progress = sheet(data,'小转大进度')
            quantity = dict(zip(*progress['rows'][:2]))
            self.assertNotIn('小转大结束日期',progress['rows'][0])
            self.assertNotIn('开始大定日期',progress['rows'][0])
            self.assertEqual([quantity.get(day) for day in ('D1','D2','D3','D4')],[2,0,None,5])
            self.assertEqual(len(progress['rows']),2)
        self.assertEqual(import_workbook(export_workbook(imported)),imported)

    def test_quantity_series_write_preview_totals_but_never_assume_missing_days(self):
        names = ['小转大进度','直接大定进度']
        daily = [dict(sheet=DAILY,model='甲',secondary='一期',date=day,value=count)
                 for day,count in [('2026-01-01',4),('2026-01-02',6)]]
        base = apply_edits(empty_workbook(),schedule()+daily)
        partial = apply_edits(base,[observation(name,1,qty) for name,qty in zip(names,[3,4])])
        self.assertEqual([review(partial,col) for col in (17,19,20)], [None]*3)
        full = apply_edits(partial,[observation(name,2,0) for name in names])
        self.assertEqual([review(full,col) for col in (17,19,20,18,21)], [3,7,4,.3,4/7])
        self.assertEqual([review(full,col) for col in (22,26,28)], [None]*3)
        direct = sheet(full,'直接大定进度')
        col = direct['rows'][0].index('D1')+1
        correction = dict(sheet='直接大定进度',row=2,col=col,value=0)
        self.assertEqual(review(apply_edits(full,[correction]),20),0)
        self.assertIsNone(review(apply_edits(full,[observation('直接大定进度',2,None)]),19))
        extra = apply_edits(full,[observation(name,3,4) for name in names])
        self.assertEqual(review(extra,19),7)
        self.assertEqual(review(apply_edits(extra,[header_edit(12,'2026-02-03')]),19),15)
        extended = apply_edits(full,[header_edit(12,'2026-02-03')])
        self.assertIsNone(review(extended,17))
        self.assertEqual(review(apply_edits(extended,[observation('小转大进度',3,0)]),17),3)

    def test_daily_blocks_join_by_date_and_stage_without_double_counting(self):
        data = apply_edits(empty_workbook(),schedule())
        daily = sheet(data,DAILY)
        daily['rows'] = [
            ['代际名','2025-12-31','2026-01-01','二级代际名'], ['甲',80,4,'一期'],
            ['代际名','二级代际名','2026-01-01','2026-01-02','2026-01-03'],
            ['甲','一期',4,0,90], ['甲','二期',6,7,8],
        ]
        daily['headerRows'] = [1,3]
        self.assertEqual(review(backfill_totals(data),16),4)
        for value, reason in ((None,'小订进度缺 D2'),(-1,'小订进度 D2 数量无效')):
            daily['rows'][3][3] = value
            issues = {}
            self.assertNotIn(16,review_daily_totals(data,issues=issues)[2])
            self.assertEqual(issues[2][16],reason)
        daily['rows'][3][2:4] = [5,0]
        issues = {}
        self.assertNotIn(16,review_daily_totals(data,issues=issues)[2])
        self.assertEqual(issues[2][16],'小订进度 D1 有多条不同的数量')

    def test_review_names_missing_days_and_only_the_affected_gross_components(self):
        data = apply_edits(empty_workbook(),schedule()+[header_edit(12,'2026-02-05'),
            observation('小转大进度',1,0),observation('小转大进度',4,3),observation('小转大进度',6,4),
            *[observation('直接大定进度',i,0) for i in range(1,6)]])
        issues = {}
        totals = review_daily_totals(data,issues=issues)
        self.assertEqual(totals[2],{20:0})
        self.assertEqual(issues[2][17],'小转大进度缺 D2～D3、D5')
        self.assertEqual(issues[2][19],issues[2][17])
        self.assertEqual(issues[2][22],'首销期退订进度缺 D1～D5')
        no_launch_end = apply_edits(data,[header_edit(12,None)])
        issues = {}
        review_daily_totals(no_launch_end,issues=issues)
        self.assertEqual(issues[2][19],'首销期起止日期缺失或无效')

    def test_stage_cutoff_and_read_only_legacy_total(self):
        name = '小转大进度'
        full = apply_edits(empty_workbook(),schedule()+[observation(name,1,2),observation(name,2,0)])
        self.assertEqual(review(full,17),2)
        extended = apply_edits(full,[header_edit(12,'2026-02-04')])
        self.assertIsNone(review(extended,17))
        changes = [observation(name,3,1),observation(name,4,7)]
        self.assertEqual(review(apply_edits(extended,changes),17),10)
        summary = sheet(extended,SUMMARY)
        summary['rows'][1][16] = 99
        summary['reportedTotals'] = ['2:17']
        historical = apply_edits(extended,[])
        self.assertEqual(review(historical,17),99)
        self.assertEqual(sheet(historical,SUMMARY)['manualTotals'],['2:17'])
        self.assertNotIn('reportedTotals',sheet(historical,SUMMARY))
        filled = apply_edits(extended,changes)
        self.assertEqual(review(filled,17),99)
        self.assertEqual(review_daily_totals(filled)[2][17],10)
        self.assertEqual(review(apply_edits(filled,[observation(name,4,9)]),17),99)
        replaced = apply_edits(filled,[dict(header_edit(17,12),adminTotal=True)])
        self.assertEqual(review(replaced,17),12)
        self.assertEqual(sheet(replaced,SUMMARY)['manualTotals'],['2:17'])
        self.assertNotIn('adminTotals',sheet(replaced,SUMMARY))
        resumed = apply_edits(replaced,[dict(header_edit(17,None),adminTotal=True)])
        self.assertEqual(review(resumed,17),10)
        self.assertNotIn('manualTotals',sheet(resumed,SUMMARY))

    def test_existing_total_beats_later_detail_even_when_first_complete_sum_matches(self):
        data = apply_edits(empty_workbook(),schedule()+[observation('小转大进度',1,4)])
        row = sheet(data,SUMMARY)['rows'][1]
        row.extend([None]*(17-len(row)))
        row[16] = 5
        filled = apply_edits(data,[observation('小转大进度',2,1)])
        updated = apply_edits(filled,[observation('小转大进度',2,3)])
        self.assertEqual(review(updated,17),5)
        self.assertEqual(review_daily_totals(updated)[2][17],7)
        self.assertIn('2:17',sheet(updated,SUMMARY)['manualTotals'])

    def test_all_six_rates_ignore_stale_cells_and_never_fall_back_to_zero(self):
        base = apply_edits(empty_workbook(),schedule()+[
            dict(header_edit(i,v),adminTotal=True) for i,v in [(16,100),(17,20),(19,40),(20,20),(22,5)]
        ]+[header_edit(26,30),header_edit(28,15)])
        cols = (18,21,23,27,29,30)
        summary = sheet(base,SUMMARY)
        summary['literalCells'] = ['2:13'] + [f'2:{i}' for i in cols]
        summary['zeroFallbackCells'] = [f'2:{i}' for i in cols]
        for col in cols:
            summary['rows'][1][col-1] = .77
        updated = apply_edits(base,[])
        self.assertEqual([review(updated,i) for i in cols],[.2,.5,.05,.75,.5,.375])
        self.assertEqual(sheet(updated,SUMMARY)['literalCells'],['2:13'])
        self.assertNotIn('zeroFallbackCells',sheet(updated,SUMMARY))
        for value in (0,None):
            reset = apply_edits(base,[dict(header_edit(i,value),adminTotal=True) for i in (16,19)]+[header_edit(26,value)])
            self.assertEqual([review(reset,i) for i in cols],[None]*6)

    def test_derived_summary_cells_are_read_only_even_for_historical_values(self):
        data = apply_edits(empty_workbook(), schedule())
        sheet(data,SUMMARY)['computed'] = []  # A saved edition predating calculated fields.
        sheet(data,SUMMARY)['literalCells'] = [f'2:{col}' for col in COMPUTED]
        for col in BACKFILLED.union(COMPUTED):
            for value in (0,None):
                with self.subTest(col=col,value=value), self.assertRaisesRegex(ValueError,'系统计算'):
                    apply_edits(data,[header_edit(col,value)])

    def test_old_draft_rate_blocks_do_not_enter_a_new_edition(self):
        data = apply_edits(empty_workbook(),schedule()+[observation('小转大进度',1,5)])
        progress = sheet(data,'小转大进度')
        progress['headerRows'].append(3)
        progress['rows'].extend([progress['rows'][0].copy(),progress['rows'][1].copy()])
        progress['derivedCells']=['4:12']
        cleaned = apply_edits(data,[observation('小转大进度',2,3)])
        for item in cleaned['sheets'][2:]:
            self.assertEqual(item['headerRows'],[1])
            self.assertNotIn('derivedCells',item)
        self.assertEqual(progress['headerRows'],[1,3])
        self.assertEqual(review(cleaned,17),8)

    def test_legacy_import_derives_gross_despite_duplicate_rows_on_the_unused_sheet(self):
        name = '大定进度'
        source = '直接大定进度'
        complete = apply_edits(empty_workbook(),schedule()+[observation(source,1,5),observation(source,2,1),
                               observation('小转大进度',1,0),observation('小转大进度',2,0)])
        sheet(complete,SUMMARY)['rows'][1][18] = None
        self.assertEqual(review(import_workbook(export_workbook(complete)),19),6)
        self.assertEqual(review(backfill_totals(complete),19),6)
        book = load_workbook(BytesIO(export_workbook(complete)))
        ws = book.create_sheet(name)
        ws.append(['代际名','二级代际名','D1'])
        ws.append(['甲','一期',999])
        ws.append(['甲','一期','#REF!'])
        book[SUMMARY]['S2']=None
        output=BytesIO()
        book.save(output)
        book.close()
        self.assertEqual(review(import_workbook(output.getvalue()),19),6)
        sheet(complete,SUMMARY)['rows'][1][18]=14
        self.assertEqual(review(apply_edits(complete,[observation(source,2,9)]),19),14)
        matched=apply_edits(complete,[observation(source,2,9)])
        changed = apply_edits(matched,[observation(source,2,10)])
        self.assertEqual(review(changed,19),14)
        self.assertEqual(review_daily_totals(changed)[2][19],15)

    def test_daily_gross_is_absent_from_all_new_data_and_rejects_edits(self):
        base = apply_edits(empty_workbook(),schedule()+[
            observation('直接大定进度',1,3),observation('小转大进度',1,2),
            observation('直接大定进度',2,0),observation('小转大进度',2,0)])
        self.assertEqual(review(base,19),5)
        self.assertNotIn('大定进度',[s['name'] for s in base['sheets']])
        for edit in (observation('大定进度',1,10),dict(sheet='大定进度',row=2,col=3,value=10)):
            with self.assertRaises(ValueError):
                apply_edits(base,[edit])
        book = load_workbook(BytesIO(export_workbook(base)),read_only=True)
        try:
            self.assertNotIn('大定进度',book.sheetnames)
        finally:
            book.close()

    def test_old_refund_totals_and_dates_are_ignored_even_when_both_tables_agree(self):
        names = ('小订期退订进度','首销期退订进度')
        base = apply_edits(empty_workbook(),schedule())
        book = load_workbook(BytesIO(export_workbook(base)))
        try:
            for name in names:
                ws = book[name]
                ws.delete_rows(1,ws.max_row)
                ws.append(['代际名','退订','二级代际名','小订开始日期','开始大定日期','小转大结束日期','D1','D2'])
                ws.append(['甲',2,'一期','#REF!','#REF!','#REF!',2,0])
            out = BytesIO()
            book.save(out)
        finally:
            book.close()
        migrated = import_workbook(out.getvalue())
        for name in names:
            headers,row = sheet(migrated,name)['rows']
            self.assertEqual({key:value for key,value in zip(headers,row) if value is not None},
                             {'代际名':'甲','二级代际名':'一期','D1':2,'D2':0})
            self.assertFalse(set(headers)&{'退订','小订开始日期','开始大定日期','小转大结束日期'})
        self.assertIsNone(review(migrated,22))
        same_window = apply_edits(migrated,[header_edit(11,'2026-01-01'),header_edit(12,'2026-01-02')])
        self.assertIsNone(review(same_window,22))
        manual = apply_edits(same_window,[header_edit(22,9)])
        updated = apply_edits(manual,[observation(names[0],1,0),observation(names[1],1,0)])
        self.assertEqual(review(updated,22),9)


if __name__=='__main__':
    unittest.main()
