import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook

from campaign_order_fill import build_order_preview
from stage_workbook import CONVERTED, DAILY, DIRECT, PRIMARY, SECONDARY, SUMMARY, apply_edits, empty_workbook, review_daily_totals


def schedule(model='甲', secondary='', small=('2026-01-01', '2026-01-02'),
             launch=('2026-01-02', '2026-01-03')):
    return [model, secondary, *([None] * 6), *small, *launch]


def workbook(*stages):
    data = empty_workbook()
    data['sheets'][0]['rows'].extend(stages)
    return data


def days(**metrics):
    facts = {}
    for metric, amounts in metrics.items():
        for n, value in enumerate(amounts, 1):
            if value is not None:
                stamp = f'2026-01-{n:02d}'
                facts.setdefault(stamp, {})[metric] = {'value':value, 'source':metric + ' ' + stamp}
    return facts


def preview(data, facts, today='2026-01-05', scope=None):
    with patch('campaign_order_fill.load_order_facts', return_value=(facts, [])) as load:
        result = build_order_preview(data['sheets'], '.', today, scope)
    return result['rows'], load


def setUpModule():
    # These fixtures create workbooks only. Keep the application default independent.
    from unittest import enterModuleContext
    from unittest.mock import patch
    enterModuleContext(patch.dict("os.environ", ORDER_SOURCE_MODE="excel"))


class OrderPreviewTests(unittest.TestCase):
    def test_review_and_order_analysis_share_stage_boundaries_for_all_five_totals(self):
        data = workbook(schedule())
        facts = {'甲':days(small=[4,0,15], small_cancel=[1,2,3], cumulative_cancel=[1,3,None],
                          converted=[9,1,2], direct=[9,3,4], net=[9,1,0], lock=[9,0,0])}
        rows, _ = preview(data,facts)
        filled = apply_edits(data,[row['edit'] for row in rows if 'edit' in row])
        expected = {16:4,17:3,19:10,20:7,22:6}
        for extra in (0,9):
            changes = [dict(sheet=DAILY,model='甲',date='2026-01-03',value=extra)]
            changes.extend(dict(sheet=name,model='甲',day=3,value=extra)
                           for name in (CONVERTED,DIRECT,'首销期退订进度'))
            updated = apply_edits(filled,changes)
            issues = {}
            self.assertEqual(review_daily_totals(updated,issues=issues),{2:expected})
            self.assertEqual(issues,{})
            verified, _ = preview(updated,facts)
            self.assertEqual(len(verified),len(rows))
            self.assertTrue(all(r['before']==r['after'] and 'edit' not in r for r in verified))

    def test_launch_cancel_d1_uses_only_cumulative_column_in_daily_cancel_sheet(self):
        data = workbook(schedule())
        with TemporaryDirectory() as directory:
            for cumulative in (0,None):
                book = Workbook()
                ws = book.active
                ws.title = '甲_日度退订'
                ws.append(['取消日期','当日小订退','累计小订退'])
                ws.append(['2026-01-02',7,cumulative])
                ws.append(['2026-01-03',2,80])
                book.save(Path(directory)/'鸿蒙智行小订退订分析.xlsx')
                book.close()
                result = build_order_preview(data['sheets'],directory,'2026-01-05',scope_sheet='首销期退订进度')
                changes = {r['day']:r for r in result['rows'] if 'edit' in r}
                self.assertEqual(changes[2]['after'],2)
                if cumulative is None:
                    self.assertNotIn(1,changes)
                else:
                    self.assertEqual(changes[1]['after'],0)
                    self.assertIn('甲_日度退订!C2',changes[1]['source'])

    def test_preview_and_edits_are_scoped_to_each_reporting_tab(self):
        data = workbook(schedule())
        facts = {'甲':days(small=[4,0], small_cancel=[1,2,3], converted=[0,1,2],
                          direct=[0,3,4], net=[0,1,0], lock=[0,0,0])}
        all_rows, _ = preview(data, facts)
        for sheet in (SUMMARY, DAILY, CONVERTED, DIRECT, '小订期退订进度', '首销期退订进度'):
            with self.subTest(sheet=sheet), patch('campaign_order_fill.load_order_facts', return_value=(facts, [])):
                scoped = build_order_preview(data['sheets'], '.', '2026-01-05', scope_sheet=sheet)
                self.assertEqual(scoped['rows'], [r for r in all_rows if r['sheet']==sheet])
                self.assertTrue(all(r['edit']['sheet']==sheet for r in scoped['rows'] if 'edit' in r))

    def test_cancellation_report_aliases_share_one_stage_and_skip_conflicting_counts(self):
        raw, standard = '智界RX 2027款', '智界 RX 2027款'
        aliases = {raw:standard, '老名称':standard, '发布原名':'首发阶段'}
        data = workbook(schedule(model=raw, secondary='发布原名'), schedule('其他车型'))
        with TemporaryDirectory() as directory:
            book = Workbook()
            book.remove(book.active)
            for model, day1, day2 in [('老名称',0,4), (standard,0,9), (raw,0,4)]:
                sheet = book.create_sheet(model+'_日度退订')
                sheet.append(['取消日期','当日小订退订'])
                sheet.append(['2026-01-01',day1])
                sheet.append(['2026-01-02',day2])
            book.save(Path(directory)/'鸿蒙智行小订退订分析.xlsx')
            book.close()
            result = build_order_preview(data['sheets'], directory, '2026-01-05',
                                         {(raw,'发布原名')}, display_names=aliases)
            self.assertTrue(all((r['model'],r['secondary'])==(standard,'首发阶段') for r in result['rows']))
            daily = [r for r in result['rows'] if r['sheet']=='小订期退订进度' and 'edit' in r]
            self.assertEqual([r['edit'] for r in daily], [dict(
                sheet='小订期退订进度',model=standard,secondary='首发阶段',day=1,value=0)])
            self.assertTrue(any(standard in note and '冲突' in note for note in result['notes']))

    def test_five_curves_keep_zero_and_split_stages_by_actual_date(self):
        data = workbook(schedule())
        facts = {'甲':days(small=[4, 0, 15], small_cancel=[1, 2, 3], cumulative_cancel=[1,3,None], converted=[9, 1, 2],
                          direct=[9, 3, 4], net=[9, 1, 0], lock=[9, 0, 0])}
        rows, _ = preview(data, facts)
        self.assertTrue(all('edit' in r for r in rows if not r.get('derived')))
        derived = {r['field']:r['after'] for r in rows if r.get('derived')}
        self.assertEqual(derived, {'总小订':4, '小订转大定量':3, '直接大定量':7, '大定量':10})
        self.assertFalse(any('edit' in r for r in rows if r.get('derived')))
        edits = [r['edit'] for r in rows if 'edit' in r]
        updated = apply_edits(data, edits)
        summary = updated['sheets'][0]['rows'][1]
        self.assertEqual([summary[c-1] for c in (16, 17, 19, 20, 22, 26, 28)],
                         [4, 3, 10, 7, 6, 1, 0])
        values = {(r['sheet'], r['day']):r['after'] for r in rows if 'day' in r}
        self.assertEqual(values[('小订期退订进度', 2)], 2)
        self.assertEqual(values[('首销期退订进度', 1)], 3)
        self.assertEqual(values[('首销期退订进度', 2)], 3)
        self.assertEqual(values[(CONVERTED, 1)], 1)
        self.assertEqual(values[(DIRECT, 1)], 3)
        self.assertEqual(values[(DAILY, 2)], 0)
        verified = preview(updated, facts)[0]
        self.assertEqual(len(verified), len(rows))
        self.assertTrue(all(r['before'] == r['after'] and 'edit' not in r for r in verified))
        del facts['甲']['2026-01-02']['small']
        missing = next(r for r in preview(updated, facts)[0] if r['sheet']==DAILY and r.get('day')==2)
        self.assertEqual((missing['before'], missing['after']), (0, None))

    def test_derived_totals_respect_period_completion_zero_and_no_preorder(self):
        facts = {'甲':days(small=[0,0], converted=[None,0,0], direct=[None,1,2])}

        def amounts(data, today='2026-01-05'):
            rows, _ = preview(data, facts, today)
            return {r['field']:r['after'] for r in rows if r.get('derived')}

        self.assertEqual(amounts(workbook(schedule()), '2026-01-03'),
                         {'总小订':0, '小订转大定量':None, '直接大定量':None, '大定量':None})
        self.assertEqual(amounts(workbook(schedule(small=('NA','NA')))), {'直接大定量':3, '大定量':3})
        del facts['甲']['2026-01-02']['direct']
        self.assertEqual(amounts(workbook(schedule())),
                         {'总小订':0, '小订转大定量':0, '直接大定量':None, '大定量':None})

    def test_as_of_does_not_write_today_future_or_partial_totals(self):
        data = workbook(schedule())
        facts = {'甲':days(small=[1, 9, 8], small_cancel=[0, 1, 1], converted=[None, 1, 7],
                          cumulative_cancel=[None, 1, 2], direct=[None, 0, 2])}
        rows, _ = preview(data, facts, '2026-01-02')
        self.assertTrue(any(r.get('partial') and r['after'] == 9 for r in rows))
        self.assertTrue(all('edit' not in r for r in rows if r.get('partial') or r.get('stageTotal')))
        self.assertFalse(any(r.get('date') == '2026-01-03' for r in rows if not r.get('stageTotal')))
        self.assertEqual({r.get('date') for r in rows if 'edit' in r}, {'2026-01-01'})

    def test_single_stage_uses_exact_terminal_cancellation_not_later_or_prior_totals(self):
        data = workbook(schedule())
        facts = {'甲':days(small_cancel=[1, None, None], cumulative_cancel=[None, 2, 3, 88], net=[None, 0, None])}
        rows, _ = preview(data, facts)
        amounts = {r['field']:r for r in rows if r.get('stageTotal')}
        self.assertEqual(amounts['小订后退定']['after'], 3)
        self.assertNotIn('edit', amounts['首销期净大定'])
        del facts['甲']['2026-01-03']['cumulative_cancel']
        rows, _ = preview(data, facts)
        self.assertFalse(any(r['field'] == '小订后退定' and 'edit' in r for r in rows))

    def test_scope_checks_same_model_peers_and_sums_nonoverlapping_stages_separately(self):
        data = workbook(schedule(secondary='一期'), schedule(secondary='二期', small=('2026-01-03','2026-01-04'),
                        launch=('2026-01-03','2026-01-04')), schedule('乙'))
        facts = {'甲':days(small=[1, 2, 3, 4], small_cancel=[0, 0, 7, 1], direct=[None, 2, 99, 4],
                          cumulative_cancel=[None, None, 7, 8], net=[None, 2, 7, 4])}
        scope = {('甲', '二期')}
        rows, load = preview(data, facts, scope=scope)
        load.assert_called_once_with('.', {'甲', '二期'}, display_names={}, reports=None, launch_starts={'二期':'2026-01-03'})
        self.assertTrue(all((r['model'], r['secondary']) in scope for r in rows))
        self.assertTrue(any(r.get('reason', '').startswith('同一代际') for r in rows))
        self.assertFalse(any(r['sheet'] == DIRECT and r.get('after') == 99 for r in rows))
        self.assertFalse(any(r.get('stageTotal') and 'edit' in r for r in rows))
        data['sheets'][0]['rows'][1][11] = '2026-01-02'
        rows, _ = preview(data, facts, scope=scope)
        amounts = {r['field']:r['after'] for r in rows if r.get('stageTotal')}
        self.assertEqual(amounts['首销期净大定'], 11)
        facts['甲']['2026-01-04']['cumulative_cancel']['value'] = 100
        rows, _ = preview(data, facts, scope=scope)
        self.assertEqual(next(r['after'] for r in rows if r['field'] == '小订后退定'), 8)

    def test_no_preorder_duplicates_and_empty_scope(self):
        data = workbook(schedule(small=('NA', 'NA')), schedule('乙'), schedule('乙'))
        facts = {'甲':days(small=[2], direct=[1, 2, 3], small_cancel=[1, 2, 3])}
        rows, _ = preview(data, facts)
        self.assertEqual({r['field'] for r in rows if r['model']=='甲'},
                         {'直接大定量', '大定量', '首销期锁单', '首销期净大定'})
        self.assertEqual([r['reason'] for r in rows if r['model']=='乙'], ['车型与日程存在同名重复阶段'])
        rows, load = preview(data, facts, scope=set())
        self.assertEqual(rows, [])
        load.assert_not_called()

    def test_historical_d1_retained_and_does_not_extend_beyond_last_record(self):
        data = workbook()
        daily = data['sheets'][1]
        daily['rows'] = [[PRIMARY, SECONDARY, '2026-01-01', '2026-01-02', '2026-01-03'],
                         ['甲', None, None, None, 5]]
        daily['historicalDayStarts'] = [['甲', '', '2026-01-01']]
        facts = {'甲':days(small=[1, 2, 5, 8], converted=[None, 2])}
        rows, _ = preview(data, facts)
        self.assertEqual([(r['sheet'],r['day'],r['after']) for r in rows if 'edit' in r], [(DAILY,1,1),(DAILY,2,2)])

    def test_apply_existing_addresses_before_any_logical_edit_can_insert_columns(self):
        data = workbook(schedule(), schedule('乙'))
        daily = data['sheets'][1]
        daily['rows'] = [[PRIMARY, '2026-01-02', SECONDARY], ['甲', 8], ['乙', 8]]
        facts = {m:days(small=[100, 0]) for m in ('甲', '乙')}
        rows, _ = preview(data, facts)
        edits = [r['edit'] for r in rows if 'edit' in r]
        actual = apply_edits(data, edits)['sheets'][1]['rows']
        self.assertEqual(actual,[ [PRIMARY, '2026-01-01', '2026-01-02', SECONDARY], ['甲', 100, 0], ['乙', 100, 0]])

    def test_exact_secondary_has_priority_and_owns_overlapping_dates(self):
        data = workbook(schedule('甲', '甲初版'), schedule('甲', '甲改款', launch=('2026-01-03','2026-01-04')))
        facts = {'甲':days(direct=[None, 11, 22, 33], small=[2, 8]),
                 '甲初版':days(direct=[None, 0, 4], small=[9])}
        rows, load = preview(data, facts, scope={('甲', '甲初版')})
        load.assert_called_once_with('.', {'甲', '甲初版'}, display_names={}, reports=None, launch_starts={'甲初版':'2026-01-02'})
        self.assertEqual([(r['day'],r['after']) for r in rows if r['sheet'] == DIRECT and 'edit' in r],
                         [(1,0),(2,4)])
        self.assertEqual([(r['day'],r['after']) for r in rows if r['sheet'] == DAILY and 'edit' in r],[(1,9)])
        facts['甲初版'] = days(direct=[None, None, 0])
        rows, _ = preview(data, facts, scope={('甲', '甲初版')})
        self.assertEqual([(r['day'],r['after']) for r in rows if r['sheet'] == DIRECT and 'edit' in r],
                         [(1,11),(2,0)])

    def test_ambiguous_stage_name_and_hidden_primary_cannot_claim_their_report(self):
        for other in (schedule('乙','改款'), schedule('改款'), schedule('改 款')):
            with self.subTest(other=other[:2]):
                data = workbook(schedule('甲', '改款'), other)
                facts = {'改款':days(direct=[None, 1, 2]), '甲':days(direct=[None, 3, 4])}
                rows, load = preview(data, facts, scope={('甲','改款')})
                load.assert_called_once_with('.', {'甲'}, display_names={}, reports=None, launch_starts={'甲':'2026-01-02'})
                self.assertEqual([r['after'] for r in rows if r.get('edit') and r['sheet'] == DIRECT], [3,4])
                self.assertTrue(any(r['field']=='报表归属' for r in rows))

    def test_partial_secondary_preserves_other_usable_days_metrics_and_models(self):
        data = workbook(schedule('甲', '首发'), schedule('乙'))
        facts = {'甲':days(small=[0, 5], direct=[None, 4, 7]),
                 '首发':days(small=[2, 8], net=[None, 10]),
                 '乙':days(direct=[None, 6, 0])}
        facts['首发']['2026-01-01']['small']['partial'] = True
        data = apply_edits(data, [dict(sheet=SUMMARY, row=2, col=26, value=88)])
        rows, _ = preview(data, facts)
        proposed = [r for r in rows if r.get('edit')]
        values = {(r['model'], r['sheet'], r.get('day')):r['after'] for r in proposed}
        self.assertEqual([values['甲', DAILY, i] for i in (1, 2)], [0, 8])
        self.assertEqual([values['甲', DIRECT, i] for i in (1, 2)], [4, 7])
        self.assertEqual([values['乙', DIRECT, i] for i in (1, 2)], [6, 0])
        saved = apply_edits(data, [r['edit'] for r in proposed])
        self.assertEqual(saved['sheets'][0]['rows'][1][25], 88)
        overlapping = workbook(schedule('甲','首发'), schedule('甲','二期'))
        rows, _ = preview(overlapping, facts, scope={('甲','首发')})
        first = next(r for r in rows if r['sheet']==DAILY and r.get('day')==1)
        self.assertTrue(first['partial'])
        self.assertNotIn('edit', first)

    def test_mismatched_secondary_cumulative_preserves_valid_parent_for_that_metric(self):
        data = workbook(schedule('甲','首发'))
        facts = {'甲':days(cumulative_net=[None,None,6]), '首发':days(cumulative_net=[None,None,99],
                                                                 cumulative_lock=[None,None,0])}
        stamp = '2026-01-03'
        facts['甲'][stamp]['cumulative_net']['start'] = '2026-01-02'
        facts['首发'][stamp]['cumulative_net']['start'] = '2026-01-01'
        facts['首发'][stamp]['cumulative_lock']['start'] = '2026-01-02'
        rows, _ = preview(data, facts)
        values = {r['field']:r['after'] for r in rows if r.get('stageTotal') and r.get('edit')}
        self.assertEqual(values, {'首销期净大定':6, '首销期锁单':0})
        data['sheets'][0]['rows'].append(schedule('甲', '二期'))
        rows, _ = preview(data, facts, scope={('甲','首发')})
        self.assertFalse(any(r['field']=='首销期净大定' and r.get('edit') for r in rows))

    def test_terminal_net_and_lock_must_start_on_maintained_launch_d1(self):
        data = workbook(schedule())
        facts = {'甲':days(cumulative_net=[None, None, 11], cumulative_lock=[None, None, 7])}
        terminal = facts['甲']['2026-01-03']
        terminal['cumulative_net']['start'] = '2026-01-01'
        terminal['cumulative_lock']['start'] = '2026-01-02'
        rows, _ = preview(data, facts)
        amounts = {r['field']:r for r in rows if r.get('stageTotal')}
        self.assertNotIn('edit', amounts['首销期净大定'])
        self.assertEqual(amounts['首销期锁单']['after'], 7)
        self.assertEqual(amounts['首销期锁单']['date'], '2026-01-03')

    def test_coverage_includes_unchanged_and_partial_observations_excludes_future_out_of_phase_and_hidden(self):
        data = workbook(schedule(), schedule('乙'))
        facts = {'甲':days(small=[3, 8, 99], direct=[None, None, 3, 99]), '乙':days(direct=[None, 10, 7])}
        data = apply_edits(data,[{'sheet':DAILY,'model':'甲','date':'2026-01-01','value':3}])
        facts['甲']['2026-01-02']['small']['partial'] = True
        with patch('campaign_order_fill.load_order_facts', return_value=(facts, [])):
            result = build_order_preview(data['sheets'], '.', '2026-01-05', {('甲','')})
            self.assertEqual(result['dataThrough'], '2026-01-03')
            small = next(r for r in result['rows'] if r.get('partial'))
            self.assertNotIn('edit', small)
            self.assertIn('分时', small['reason'])
            result = build_order_preview(data['sheets'], '.', '2026-01-01', {('甲','')})
            self.assertEqual(result['dataThrough'], '2026-01-01')
            del facts['甲']['2026-01-02'], facts['甲']['2026-01-03']['direct']
            result = build_order_preview(data['sheets'], '.', '2026-01-05', {('甲','')})
            self.assertEqual(result['dataThrough'], '2026-01-01')
