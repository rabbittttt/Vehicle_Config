import json
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Barrier
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import load_workbook

from campaign_store import CampaignStore, encode
from campaign_merge import MergeConflict
from catalog import Conflict
from tests.workbook_fixture import export_workbook


def edit(column, value):
    return {'sheet': '阶段汇总', 'row': 2, 'col': column, 'value': value}


class CampaignStoreTests(unittest.TestCase):
    def test_concurrent_new_progress_rows_keep_quantities_on_their_own_stage(self):
        name = '小转大进度'
        def quantity(model, value):
            return dict(sheet=name,model=model,day=1,value=value)
        def progress(state):
            return next(sheet for sheet in state['sheets'] if sheet['name']==name)['rows']
        initial = self.store.save(0,[edit(1,'车型甲'),dict(sheet='阶段汇总',row=3,col=1,value='车型乙')],'初始')
        revision = initial['revision']
        pending = [quantity('车型甲',4)]
        rows = progress(self.store.preview(revision,pending))
        self.assertNotIn('小转大结束日期',rows[0])
        pending.append(dict(sheet=name,model='车型甲',day=2,value=5))
        self.store.save(revision,[quantity('车型乙',9)],'编辑乙')
        visible = self.store.save(revision,pending,'编辑甲',merge=True)
        self.assertFalse(any(r and r[0]=='车型乙' for r in progress(visible)))
        shared = progress(self.store.get())
        day = shared[0].index('D1')
        day2 = shared[0].index('D2')
        values = {r[0]:(r[day],r[day2] if len(r)>day2 else None) for r in shared[1:]}
        self.assertEqual(values, {'车型甲':(4,5),'车型乙':(9,None)})

    def setUp(self):
        self.temp = TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.store = CampaignStore(self.temp.name)
        self.edits = [edit(1, '测试车型 2026款'), edit(5, '标准发布'),
                      edit(9, '2026-01-01'), edit(10, '2026-01-07'),
                      edit(11, '2026-01-08'), edit(12, '2026-01-31')]




    def test_preview_draft_then_publish(self):
        initial = self.store.get()
        preview = self.store.preview(0, self.edits)
        self.assertTrue(preview['hasUnpublishedChanges'])
        self.assertEqual(self.store.get(), initial)
        draft = self.store.save(0, self.edits, '甲')
        self.assertEqual(draft['sheets'], preview['sheets'])
        self.assertFalse(self.store.snapshot.exists())
        self.assertEqual(self.store.published()['revision'], 0)
        with self.assertRaises(Conflict):
            self.store.save(0, self.edits, '乙', publish=True)
        state = self.store.save(1, [], '甲', publish=True)
        self.assertFalse(state['hasUnpublishedChanges'])
        self.assertEqual(state['publishedRevision'], 1)
        self.assertEqual(json.loads(self.store.snapshot.read_text('utf-8')), self.store.published())
        self.assertEqual(CampaignStore(self.temp.name).get(), state)
        self.assertFalse(list(Path(self.temp.name).rglob('*.xlsx')))

    def test_legacy_period_header_survives_edit_and_export(self):
        previous = self.store.save(0, [*self.edits, edit(6, '上午')], '甲', publish=True)
        legacy = {'sheets': previous['sheets']}
        legacy['sheets'][0]['rows'][0][5] = '小订发布时间'
        payload = encode(legacy)
        with self.store._write() as db:
            db.execute('UPDATE publications SET data=? WHERE revision=1', (payload,))
            db.execute('UPDATE draft SET data=?', (payload,))

        draft = self.store.get()
        self.assertFalse(draft['hasUnpublishedChanges'])
        self.assertEqual(self.store.save(draft['revision'], [], '乙')['revision'], draft['revision'])
        for source in ('draft', 'published'):
            with BytesIO(self.store.export({'scope':'schedule'}, source=source)) as stream:
                workbook = load_workbook(stream, read_only=True)
                header, row = workbook.active.values
                self.assertEqual((header[5], row[5]), ('小订发布时段', '上午'))
                workbook.close()
        self.store.save(draft['revision'], [edit(6, '晚上')], '乙', publish=True)
        rows = self.store.published()['sheets'][0]['rows']
        self.assertEqual((rows[0][5], rows[1][5], rows[1][8]), ('小订发布时段','晚上','2026-01-01'))
        self.assertEqual(self.store.published(1)['sheets'], legacy['sheets'])

    def test_price_tier_uses_old_separator_without_rewriting_published_history(self):
        initial = self.store.save(0, [*self.edits, edit(3, '中型'), edit(26, 18)], '甲', publish=True)
        old = {'sheets': initial['sheets']}
        old['sheets'][0]['rows'][0][14] = None
        with self.store._write() as db:
            db.execute('UPDATE publications SET data=? WHERE revision=1', (encode(old),))
            db.execute('UPDATE draft SET data=?', (encode(old),))

        draft = self.store.get()
        self.assertFalse(draft['hasUnpublishedChanges'])
        self.assertEqual(draft['sheets'][0]['rows'][0][14], '价格档位')
        saved = self.store.save(draft['revision'], [edit(15, ' 25–30万 ')], '乙')
        change, = self.store.publish_preview(saved['revision'], [])['changes']
        self.assertEqual(change['fields'], ['价格档位'])
        self.store.save(saved['revision'], [], '乙', publish=True)
        header, row = self.store.published()['sheets'][0]['rows']
        self.assertEqual(header[14:16], ['价格档位', '总小订'])
        self.assertEqual((row[2], row[14], row[25]), ('中型', '25–30万', 18))
        self.assertEqual(self.store.published(1)['sheets'], old['sheets'])

    def test_old_historical_daily_record_gets_d1_without_new_revision(self):
        previous = self.store.save(0, self.edits, '甲', publish=True)
        data = {'sheets':previous['sheets']}
        daily = next(s for s in data['sheets'] if s['name']=='小订进度')
        daily['rows'] = [['代际名','2026-11-07','二级代际名'],['独有车型',0]]
        daily['historicalIdentities'] = [['独有车型','']]
        payload = encode(data)
        with self.store._write() as db:
            db.execute('UPDATE publications SET data=? WHERE revision=1',(payload,))
            db.execute('UPDATE draft SET data=?',(payload,))
        draft = self.store.get()
        self.assertFalse(draft['hasUnpublishedChanges'])
        current = next(s for s in draft['sheets'] if s['name']=='小订进度')
        self.assertEqual(current['historicalDayStarts'], [['独有车型','','2026-11-07']])
        self.assertEqual(self.store.save(draft['revision'], [], '乙')['revision'],draft['revision'])
        self.assertEqual(self.store.published(1)['sheets'], data['sheets'])

    def test_old_cancel_rate_headers_in_stored_draft_and_published_edition(self):
        published = self.store.save(0, self.edits, '甲', publish=True)
        legacy = {'sheets': published['sheets']}
        name = '小订期退订进度'
        title = '小订结束日退订率'
        old = '小订期期结束日退订率'
        def rate_headers(data):
            sheet = next(s for s in data['sheets'] if s['name'] == name)
            return [sheet['rows'][number-1] for number in sheet['headerRows']]
        legacy_progress = next(s for s in legacy['sheets'] if s['name']==name)
        head = legacy_progress['rows'][0]
        head.append(old)
        legacy_progress['headerRows'].append(len(legacy_progress['rows'])+1)
        legacy_progress['rows'].extend([head.copy(),['历史比例',.3]])
        payload = encode(legacy)
        with self.store._write() as db:
            db.execute('PRAGMA user_version=0')
            db.execute('UPDATE draft SET data=?', (payload,))
            db.execute('UPDATE publications SET data=? WHERE revision=1', (payload,))

        self.store = CampaignStore(self.temp.name)
        draft = self.store.get()
        self.assertFalse(draft['hasUnpublishedChanges'])
        self.assertEqual(self.store.publish_preview(draft['revision'], [])['changes'], [])
        self.assertEqual(len(rate_headers(draft)),1)
        self.assertNotIn(title,rate_headers(draft)[0])
        self.assertNotIn(old,rate_headers(draft)[0])
        self.store.save(draft['revision'], [edit(6, '上午')], '乙', publish=True)
        self.assertEqual(len(rate_headers(self.store.published())),1)
        self.assertNotIn(title,rate_headers(self.store.published())[0])
        self.assertEqual(rate_headers(self.store.published(1)),rate_headers(draft))

    def test_failed_publish_validation_keeps_existing_state(self):
        before = self.store.save(0, self.edits, '甲')
        with patch('campaign_store.validate_publication', side_effect=ValueError('日期错误')):
            with self.assertRaisesRegex(ValueError, '日期错误'):
                self.store.save(before['revision'], [], '甲', publish=True)
        self.assertEqual(self.store.get(), before)
        self.assertFalse(self.store.snapshot.exists())

    def test_publication_preview_combines_saved_and_local_changes_against_published(self):
        old_model = {**edit(1, '旧车型'), 'row':3}
        unrelated = {**edit(1, '其他车型'), 'row':4}
        baseline = self.store.save(0, [*self.edits, old_model, unrelated], '甲', publish=True)
        self.assertEqual(self.store.publish_preview(baseline['revision'], [])['changes'], [])
        draft = self.store.save(baseline['revision'], [edit(3, '新档位')], '乙')
        revision = draft['revision']
        saved_change, = self.store.publish_preview(revision, [])['changes']
        self.assertEqual((saved_change['name'], saved_change['updated'], saved_change['fields']),
                         ('阶段汇总', 1, ['产品档位']))
        self.assertEqual(self.store.publish_preview(revision, [edit(3, None)])['changes'], [])

        preview = self.store.publish_preview(revision, [{**old_model, 'value':'新车型'}])
        self.assertEqual((preview['revision'], preview['publishedRevision'], preview['error']), (revision, 1, ''))
        change, = preview['changes']
        self.assertEqual((change['added'], change['updated'], change['removed']), (1, 1, 1))
        self.assertEqual((change['stageCount'], change['fieldCount']), (3, 2))
        self.assertCountEqual(change['stages'], [('测试车型 2026款', ''), ('旧车型', ''), ('新车型', '')])
        self.assertCountEqual(change['fields'], ['代际名', '产品档位'])
        self.assertCountEqual(change['details'],[
            dict(stage='测试车型 2026款',kind='修改',field='产品档位',before=None,after='新档位'),
            dict(stage='新车型',kind='新增',field='代际名',before=None,after='新车型'),
            dict(stage='旧车型',kind='移除',field='代际名',before='旧车型',after=None),
        ])
        self.assertEqual(self.store.get(), draft)
        self.assertEqual(self.store.history_page()['total'], 1)
        with self.assertRaises(Conflict):
            self.store.publish_preview(baseline['revision'], [])

    def test_preview_distinguishes_rates_source_marks_and_actual_daily_edits(self):
        model = '测试车型 2026款'
        daily = dict(sheet='小订期退订进度',model=model,day=1,value=2)
        amounts = [dict(edit(col,value),adminTotal=True) for col,value in [(16,100),(17,20),(19,40)]]
        saved = self.store.save(0,[*self.edits,*amounts,edit(26,30),daily],'甲',publish=True)
        legacy = {'sheets':saved['sheets']}
        summary = legacy['sheets'][0]
        summary['manualTotals'].remove('2:17')
        summary['rows'][1][17] = .20000000000000004
        summary['rows'][1][26] = .3
        with closing(self.store.connect()) as db, db:
            db.execute('UPDATE draft SET data=?',(encode(legacy),))
            db.execute('UPDATE publications SET data=? WHERE revision=1',(encode(legacy),))
        preview = self.store.publish_preview(1,[dict(daily,value=0)])
        totals, progress = preview['changes']
        self.assertEqual(totals['updated'],1)
        fields = {d['field']:d for d in totals['details']}
        self.assertEqual(fields['小订转化率']['kind'],'仅精度差异')
        self.assertEqual(fields['净大定率'],dict(stage=model,field='净大定率',before=.3,after=.75,kind='公式重算',rate=True))
        self.assertEqual(fields['小订转大定量'],dict(stage=model,field='小订转大定量',before=20,after=20,
                                                   kind='来源变更',beforeSource='未标记',afterSource='手动填报值'))
        clear = self.store.publish_preview(1,[dict(daily,value=None)])
        self.assertEqual(clear['changes'][-1]['details'][0]['kind'],'清空')
        self.assertEqual(progress['name'],daily['sheet'])
        self.assertEqual(progress['details'],[dict(stage=model,field='D1',before=2,after=0,kind='修改')])
        self.assertEqual(self.store.get()['revision'],1)
        self.assertEqual(self.store.published()['sheets'],legacy['sheets'])

    def test_invalid_publication_preview_returns_validation_and_preserves_draft_and_snapshot(self):
        draft = self.store.save(0, self.edits, '甲', publish=True)
        snapshot = self.store.snapshot.read_bytes()
        preview = self.store.publish_preview(draft['revision'], [edit(10, '2025-12-31')])
        self.assertIn('结束日期早于开始日期', preview['error'])
        self.assertEqual(preview['changes'][0]['updated'], 1)
        self.assertEqual(self.store.get(), draft)
        self.assertEqual(self.store.snapshot.read_bytes(), snapshot)
        self.assertEqual(self.store.history_page()['total'], 1)

    def test_existing_draft_backfills_without_changing_published_history(self):
        schedule = [*self.edits, edit(12, '2026-01-09'), edit(10, '2026-01-01'),
                    dict(sheet='小订进度', model='测试车型 2026款', date='2026-01-01', value=20)]
        summary_before = self.store.preview(0, schedule)['sheets'][0]
        quantities = [{'sheet': '小转大进度', 'model': '测试车型 2026款', 'day': day, 'value': qty}
                      for day, qty in [(1, 0), (2, 5)]]
        self.store.save(0, schedule + quantities, '甲', publish=True)
        # Simulate the previous release: complete daily detail and an empty review field.
        old_data = {'sheets': self.store.published()['sheets']}
        old_data['sheets'][0] = summary_before
        with self.store._write() as db:
            db.execute('UPDATE draft SET data=?', (encode(old_data),))
            db.execute('UPDATE publications SET data=? WHERE revision=1', (encode(old_data),))
        store = CampaignStore(self.temp.name)
        old_snapshot = store.snapshot.read_bytes()
        draft = store.get()
        self.assertTrue(draft['hasUnpublishedChanges'])
        self.assertEqual(draft['sheets'][0]['rows'][1][16:18], [5, .25])
        self.assertEqual(store.preview(draft['revision'], [])['sheets'], draft['sheets'])
        for source, expected in [('published', None), ('draft', 5)]:
            row = store.export_data(source)['sheets'][0]['rows'][1]
            self.assertEqual(row[16] if len(row) > 16 else None, expected)
        self.assertEqual(store.snapshot.read_bytes(), old_snapshot)
        state = store.save(draft['revision'], [], '乙', publish=True)
        self.assertEqual(state['publishedRevision'], 2)
        self.assertFalse(state['hasUnpublishedChanges'])
        self.assertEqual(store.published(1)['sheets'], old_data['sheets'])
        self.assertEqual(store.published(2)['sheets'], draft['sheets'])
        self.assertEqual(CampaignStore(self.temp.name).get(), state)

    def test_projection_failure_retains_old_snapshot_and_recovers(self):
        state = self.store.save(0, self.edits, '甲', publish=True)
        old = self.store.published()
        with patch.object(self.store, '_replace_snapshot', side_effect=PermissionError):
            state = self.store.save(state['revision'], [edit(12, '2026-02-01')], '甲', publish=True)
            self.assertTrue(state['projectionPending'])
            state = self.store.save(state['revision'], [edit(5, '新发布类型')], '甲', merge=True)
            self.assertTrue(state['projectionPending'])
            self.assertEqual(json.loads(self.store.snapshot.read_text('utf-8')), old)
        self.assertEqual(self.store.published(1), old)
        repaired = CampaignStore(self.temp.name)
        self.assertFalse(repaired.get()['projectionPending'])
        self.assertEqual(json.loads(repaired.snapshot.read_text('utf-8')), repaired.published(2))
        repaired.snapshot.write_text('broken', 'utf-8')
        CampaignStore(self.temp.name)
        self.assertEqual(json.loads(repaired.snapshot.read_text('utf-8')), repaired.published(2))



    def test_independent_clients_cannot_both_commit_one_revision(self):
        barrier = Barrier(2)

        def persist(actor):
            client = CampaignStore(self.temp.name)
            barrier.wait(timeout=10)
            try:
                client.save(0, [edit(1, actor)], actor)
                return 'saved'
            except Conflict:
                return 'conflict'

        with ThreadPoolExecutor(max_workers=2) as pool:
            self.assertCountEqual(pool.map(persist, ['甲', '乙']), ['saved', 'conflict'])
        self.assertEqual(self.store.get()['revision'], 1)
        self.assertEqual(self.store.published()['revision'], 0)

    def test_concurrent_manual_totals_conflict_on_current_value(self):
        state = self.store.save(0,[edit(1,'甲'),edit(11,'2026-01-01'),edit(12,'2026-01-01'),
            dict(sheet='小转大进度',model='甲',day=1,value=17126)],'初始化')
        revision = state['revision']
        self.store.save(revision,[dict(edit(17,17127),adminTotal=True)],'甲',merge=True)
        mine = dict(edit(17,17128),adminTotal=True)
        with self.assertRaises(MergeConflict) as problem:
            self.store.save(revision,[mine],'乙',merge=True)
        conflict, = problem.exception.details['conflicts']
        self.assertEqual(conflict['current'],dict(value=17127,manual=True))
        self.assertEqual(conflict['local'],dict(value=17128,manual=True))
        self.store.save(revision,[mine],'乙',merge=True,
                        resolutions={conflict['id']:dict(choice='mine',current=conflict['current'])})
        summary = self.store.get()['sheets'][0]
        self.assertEqual(summary['rows'][1][16],17128)
        self.assertIn('2:17',summary['manualTotals'])
        self.assertNotIn('importedTotals',summary)

    def test_simultaneous_nonoverlapping_saves_keep_the_editor_views_separate(self):
        start = self.store.save(0,self.edits,'初始化')
        barrier = Barrier(2)

        def save(change):
            barrier.wait(timeout=10)
            return self.store.save(start['revision'],[change],'编辑',merge=True)

        with ThreadPoolExecutor(max_workers=2) as pool:
            a,b = pool.map(save,[edit(3,'高配'),edit(4,'纯电')])
        self.assertEqual(a['sheets'][0]['rows'][1][2:4], ['高配',None])
        self.assertEqual(b['sheets'][0]['rows'][1][2:4], [None,'纯电'])
        latest = self.store.get()
        self.assertEqual(latest['sheets'][0]['rows'][1][2:4], ['高配','纯电'])
        detached = a if 'viewToken' in a else b
        self.assertEqual(detached['revision'],latest['revision'])
        with self.assertRaises(Conflict):
            self.store.save(detached['revision'],[],'编辑',publish=True,merge=True,view_token=detached['viewToken'])
        self.assertEqual(self.store.published()['revision'],0)

    def test_expired_view_recovers_from_verified_browser_copy_after_restart(self):
        first = self.store.save(0,self.edits,'初始化')
        self.store.save(first['revision'],[edit(3,'他人的档位')],'甲')
        private = self.store.save(first['revision'],[edit(4,'纯电')],'乙',merge=True)
        token = private['viewToken']
        with closing(self.store.connect()) as db, db:
            db.execute("UPDATE edit_bases SET saved_at=datetime('now','-31 days') WHERE token=?",(token,))
        self.store.save(private['revision'],[edit(5,'其他类型')],'甲')
        reopened = CampaignStore(self.temp.name)
        pending = [edit(6,'上午')]
        with self.assertRaises(MergeConflict) as refresh:
            reopened.preview(private['revision'],pending,merge=True,view_token=token)
        self.assertTrue(refresh.exception.details['needsBase'])
        with self.assertRaises(Conflict):
            reopened.save(private['revision'],pending,'乙',merge=True,view_token=token,
                          base_sheets=reopened.get()['sheets'])
        mine = reopened.save(private['revision'],pending,'乙',merge=True,view_token=token,
                             base_sheets=private['sheets'])
        self.assertEqual(mine['sheets'][0]['rows'][1][2:6],[None,'纯电','标准发布','上午'])
        self.assertEqual(reopened.get()['sheets'][0]['rows'][1][2:6],['他人的档位','纯电','其他类型','上午'])


if __name__ == '__main__':
    unittest.main()
