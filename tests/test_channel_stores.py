import json
from contextlib import closing
from datetime import date
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import load_workbook

from campaign_merge import MergeConflict
from campaign_store import CampaignStore
from catalog import Conflict
from channel_stores import KEY, PERIODS, TITLE
from profile_excel import category_preview, category_workbook
from tests.test_profile_excel import legacy_file


def edit(n, subject='问界', channel='渠道甲'):
    return dict(sheet=TITLE, subject=subject, channel=channel, value=n)


class ChannelStoresTests(TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        root = Path(temp.name)
        self.store = CampaignStore(root / 'vehicle-config')
        self.path = root / 'orderiq' / 'channel-stores-legacy.json'
        self.path.parent.mkdir()
        self.legacy = {'问界': {'渠道甲': 10}, '智界': {'渠道乙': 20}}

    def seed(self):
        self.path.write_text(json.dumps(self.legacy), encoding='utf-8')

    def test_seed_draft_published_history_and_clear(self):
        store = self.store
        store.save(0, [dict(sheet='阶段汇总', row=2, col=1, value='车型甲')], '甲', publish=True)
        old = store.snapshot.read_bytes()
        with self.assertRaisesRegex(ValueError, '订单分析'):
            store.preview(1, [edit(9)])
        self.seed()
        self.assertFalse(store.get()['hasUnpublishedChanges'])
        self.assertEqual(store.get()[KEY], self.legacy)
        draft = store.save(1, [edit(0)], '乙', merge=True)
        self.assertEqual(draft[KEY]['问界']['渠道甲'], 0)
        self.assertEqual(store.snapshot.read_bytes(), old)
        changes = store.publish_preview(2, [])['changes']
        self.assertEqual([c['name'] for c in changes], [TITLE])
        self.assertEqual(changes[0]['details'][0]['before'], 10)
        store.save(2, [], '乙', publish=True)
        self.assertEqual(list(store.history_changes(2)), [[TITLE,'问界','修改','渠道甲',10,0]])
        self.assertNotIn(KEY, store.published(1))
        self.assertEqual(json.loads(store.snapshot.read_bytes())[KEY]['问界']['渠道甲'], 0)
        self.path.unlink()
        self.assertEqual(store.get()[KEY]['问界']['渠道甲'], 0)
        result = store.save(3, [edit(None)], '甲', publish=True)
        self.assertFalse(result['hasUnpublishedChanges'])
        self.assertEqual(store.published()[KEY], {'智界': {'渠道乙': 20}})

    def test_merge_uses_brand_and_channel(self):
        self.seed()
        self.store.save(0, [edit(11)], '甲', merge=True)
        self.store.save(0, [edit(12, '智界')], '乙', merge=True)
        self.assertEqual(self.store.get()[KEY], {'问界':{'渠道甲':11},'智界':{'渠道乙':20,'渠道甲':12}})
        with self.assertRaises(MergeConflict) as caught:
            self.store.save(0, [edit(13)], '丙', merge=True)
        item, = caught.exception.details['conflicts']
        self.assertEqual((item['model'],item['field'],item['current']), ('问界','渠道甲',11))
        self.store.save(0, [edit(13)], '丙', merge=True,
                        resolutions={item['id']:dict(choice='mine', current=11)})
        self.assertEqual(self.store.get()[KEY]['问界']['渠道甲'], 13)

    def test_excel_blank_skips_zero_updates_and_export_matches(self):
        self.seed()
        base = self.store.export_data('draft')
        def incoming(*rows):
            file = legacy_file(TITLE, ['渠道','智界','问界'], rows)
            return category_preview(base, file, {}, [])['edits']
        self.assertEqual(incoming(['渠道甲', 0, None], ['渠道乙', '20', None]), [edit(0,'智界')])
        for row in (['渠道乙', -1], ['渠道甲', 0.5], ['渠道甲', True], ['渠道甲', '=1+2']):
            with self.assertRaises(ValueError):
                incoming(row)
        with self.assertRaisesRegex(ValueError, '重复'):
            incoming(['渠道甲', 12], ['渠道甲', 13])
        payload = category_workbook(base, {}, [])
        with closing(load_workbook(BytesIO(payload))) as book:
            header, a, b = book[TITLE].values
            self.assertEqual(header[:4], ('生效日期','渠道','问界','智界'))
            self.assertEqual(a[:4], ('初始','渠道甲',10,None))
            self.assertEqual(b[:4], ('初始','渠道乙',None,20))

    def test_insert_period_without_rewriting_later_dates_and_remove(self):
        self.seed()
        def add(day):
            return dict(sheet=TITLE, action='addPeriod', value=day)
        early, late = '2026-09-01', '2026-12-10'
        self.store.save(0, [add(late), dict(edit(30), effectiveFrom=late)], '甲', publish=True)
        self.store.save(1, [add(early), dict(edit(0), effectiveFrom=early)], '乙', merge=True)
        state = self.store.get()
        self.assertEqual(state[KEY], self.legacy)
        self.assertEqual(state[PERIODS][late]['问界']['渠道甲'], 30)
        self.assertEqual(state[PERIODS][early], {'问界': {'渠道甲': 0}, '智界': {'渠道乙': 20}})
        self.assertNotIn(early, self.store.published()[PERIODS])
        preview = self.store.publish_preview(2, [])['changes'][0]
        self.assertEqual((preview['added'], preview['updated']), (1, 1))
        self.store.save(2, [], '乙', publish=True)
        self.assertIn([TITLE, early+' · 问界','修改','渠道甲',10,0], list(self.store.history_changes(2)))
        for day in ['', '26-12-12', '2026-02-29', late]:
            with self.assertRaises(ValueError):
                self.store.preview(3, [add(day)])
        self.store.save(3, [dict(sheet=TITLE, action='removePeriod', value=early)], '甲', publish=True)
        self.assertNotIn(early, self.store.published()[PERIODS])
        self.assertIn(early, self.store.published(2)[PERIODS])
        self.assertEqual(self.store.published()[PERIODS][late]['问界']['渠道甲'], 30)

    def test_concurrent_period_copy_and_independent_cells(self):
        self.seed()
        day = '2026-11-01'
        new = dict(sheet=TITLE, action='addPeriod', value=day)
        self.store.save(0, [edit(13)], '甲')
        with self.assertRaises(Conflict):
            self.store.save(0, [new], '乙', merge=True)
        self.store.save(1, [new], '乙')
        self.store.save(2, [edit(14)], '甲')
        self.store.save(2, [dict(edit(15),effectiveFrom=day)], '乙', merge=True)
        self.assertEqual(self.store.get()[KEY]['问界']['渠道甲'], 14)
        self.assertEqual(self.store.get()[PERIODS][day]['问界']['渠道甲'], 15)
        with self.assertRaises(MergeConflict) as caught:
            self.store.save(2, [dict(edit(16),effectiveFrom=day)], '丙', merge=True)
        self.assertEqual(caught.exception.details['conflicts'][0]['secondary'], day)

    def test_excel_periods_copy_in_time_order_and_round_trip(self):
        self.seed()
        def incoming(*rows):
            file = legacy_file(TITLE, ['生效日期','渠道','智界','问界'], rows)
            return category_preview(self.store.export_data('draft'), file, {}, [])['edits']
        edits = incoming(['2026/12/1','渠道甲',0,None], [date(2026,9,1),'渠道甲',None,22])
        self.store.save(0, edits, '甲')
        base = self.store.export_data('draft')
        self.assertEqual(base[PERIODS]['2026-12-01']['问界']['渠道甲'], 22)
        self.assertEqual(base[PERIODS]['2026-12-01']['智界']['渠道甲'], 0)
        self.assertEqual(base[KEY], self.legacy)
        file = dict(raw=category_workbook(base, {}, []))
        self.assertEqual(category_preview(base, file, {'benefits':[], 'rivals':[], 'events':[]},
                                          {'benefits':[], 'rivals':[]})['edits'], [])
        with self.assertRaisesRegex(ValueError, '生效日期'):
            incoming([None,'渠道甲',None,88])
        with self.assertRaisesRegex(ValueError, '重复'):
            incoming(['2026/9/1','渠道甲',10,None], ['2026-09-01','渠道甲',15,None])

    def test_reject_invalid_edits(self):
        self.seed()
        for change in (edit(-1), edit(True), edit(0.2), edit(2**53), edit(2,'无效'), edit(2,channel=' ')):
            with self.assertRaises(ValueError):
                self.store.save(0, [change], '甲')
        self.assertEqual(self.store.get()[KEY], self.legacy)
