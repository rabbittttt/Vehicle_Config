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
from channel_stores import CHANGES, COLUMNS, KEY, PERIODS, TITLE, project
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
            self.assertEqual(header, ('品牌','渠道','生效日期','门店数'))
            self.assertEqual(a, ('问界','渠道甲','初始',10))
            self.assertEqual(b, ('智界','渠道乙','初始',20))

    def test_dates_are_local_to_a_brand_and_channel(self):
        self.seed()
        early, mid, late = '2026-09-01', '2026-10-01', '2026-12-10'
        other = dict(edit(23, '智界', '渠道甲'), effectiveFrom=mid)
        sibling = dict(edit(8, '问界', '渠道乙'), effectiveFrom=mid)
        later = dict(edit(30), effectiveFrom=late)
        first = dict(edit(0), effectiveFrom=early)
        self.store.save(0, [other, sibling, later], '甲', publish=True)
        self.store.save(1, [first], '乙', merge=True)
        state = self.store.get()
        self.assertEqual(state[KEY], self.legacy)
        self.assertEqual(state[CHANGES][early], {'问界': {'渠道甲': 0}})
        self.assertNotIn(early, self.store.published()[PERIODS])
        preview = self.store.publish_preview(2, [])['changes'][0]
        self.assertEqual((preview['added'], preview['updated']), (1, 0))
        self.store.save(2, [], '乙', publish=True)
        self.assertEqual(list(self.store.history_changes(2)), [[TITLE,early+' · 问界','新增','渠道甲',10,0]])
        self.assertFalse(self.store.get()['hasUnpublishedChanges'])
        snapshots = self.store.published()[PERIODS]
        self.assertEqual(snapshots[mid]['问界'], {'渠道甲':0, '渠道乙':8})
        self.assertEqual(snapshots[late]['问界'], {'渠道甲':30, '渠道乙':8})
        self.assertEqual(snapshots[mid]['智界'], {'渠道甲':23, '渠道乙':20})
        self.store.save(3, [dict(other, action='removePeriod', value=None)], '甲', publish=True)
        self.assertEqual(self.store.published()[PERIODS][mid]['智界'], self.legacy['智界'])
        self.assertEqual(self.store.published()[PERIODS][mid]['问界'], snapshots[mid]['问界'])
        self.assertEqual(self.store.published(2)[PERIODS], snapshots)
        for day in ['26-12-12', '2026-02-29', None]:
            with self.assertRaises(ValueError):
                self.store.preview(4, [dict(first, effectiveFrom=day)])
        with self.assertRaises(ValueError):
            self.store.preview(4, [dict(sheet=TITLE, action='removePeriod', value=mid)])

    def test_explicit_same_count_is_a_boundary_and_unknown_differs_from_remove(self):
        self.seed()
        day = '2026-05-03'
        same = dict(edit(10), effectiveFrom=day)
        self.store.save(0, [same], '甲', publish=True)
        self.store.save(1, [edit(12)], '甲', publish=True)
        self.assertEqual(self.store.published()[PERIODS][day]['问界']['渠道甲'], 10)
        self.store.save(2, [dict(same,value=None)], '甲', publish=True)
        self.assertNotIn('问界', self.store.published()[PERIODS][day])
        self.store.save(3, [dict(same,value=None,action='removePeriod')], '甲', publish=True)
        self.assertNotIn(PERIODS, self.store.published())
        self.assertEqual(self.store.published()[KEY]['问界']['渠道甲'], 12)

    def test_legacy_snapshot_copies_do_not_create_false_boundaries(self):
        self.seed()
        a, b, c = '2026-01-01', '2026-02-01', '2026-03-01'
        legacy = self.store.export_data('draft')
        legacy[PERIODS] = {
            a:{'问界':{'渠道甲':11}, '智界':{'渠道乙':20}},
            b:{'问界':{'渠道甲':11}, '智界':{'渠道乙':25}},
            c:{'智界':{'渠道乙':25}}}
        payload = json.dumps(legacy)
        with closing(self.store.connect()) as db, db:
            db.execute('UPDATE draft SET data=?', (payload,))
            db.execute('UPDATE publications SET data=? WHERE revision=0', (payload,))
        draft = self.store.get()
        self.assertFalse(draft['hasUnpublishedChanges'])
        self.assertEqual(draft[CHANGES], {a:{'问界':{'渠道甲':11}}, b:{'智界':{'渠道乙':25}}, c:{'问界':{'渠道甲':None}}})
        project(draft)
        self.assertEqual(draft[PERIODS], legacy[PERIODS])
        self.store.save(0, [dict(edit(12),effectiveFrom=a)], '甲', publish=True)
        self.assertEqual(self.store.published()[PERIODS][b]['问界']['渠道甲'], 12)
        self.assertNotIn('问界', self.store.published()[PERIODS][c])
        self.assertEqual(self.store.published(0)[PERIODS], legacy[PERIODS])

    def test_concurrent_independent_dates_merge_but_same_key_conflicts(self):
        self.seed()
        day, later = '2026-11-01', '2026-11-03'
        first = dict(edit(15),effectiveFrom=day)
        self.store.save(0, [first], '甲', merge=True)
        self.store.save(0, [dict(edit(22, '智界'),effectiveFrom=day),
                            dict(edit(16),effectiveFrom=later)], '乙', merge=True)
        self.assertEqual(self.store.get()[CHANGES][day], {'问界':{'渠道甲':15}, '智界':{'渠道甲':22}})
        self.assertEqual(self.store.get()[CHANGES][later], {'问界':{'渠道甲':16}})
        with self.assertRaises(MergeConflict) as caught:
            self.store.save(0, [dict(first,value=17)], '丙', merge=True)
        conflict, = caught.exception.details['conflicts']
        self.assertEqual(conflict['secondary'], day)
        self.store.save(0, [dict(first,value=17)], '丙', merge=True,
                        resolutions={conflict['id']:dict(choice='mine',current=15)})
        self.assertEqual(self.store.get()[CHANGES][day]['问界']['渠道甲'], 17)

    def test_excel_independent_dates_round_trip_and_legacy_import(self):
        self.seed()
        def incoming(*rows):
            file = legacy_file(TITLE, list(COLUMNS), rows)
            return category_preview(self.store.export_data('draft'), file, {}, [])['edits']
        edits = incoming(['智界','渠道甲','2026/12/1',0], ['问界','渠道甲',date(2026,9,1),22],
                         ['问界','渠道乙','2026-09-01',5], ['智界','渠道乙','初始',None])
        self.store.save(0, edits, '甲')
        base = self.store.export_data('draft')
        self.assertEqual(base[CHANGES]['2026-12-01'], {'智界':{'渠道甲':0}})
        self.assertEqual(base[CHANGES]['2026-09-01'], {'问界':{'渠道甲':22,'渠道乙':5}})
        self.assertEqual(base[KEY], self.legacy)
        file = dict(raw=category_workbook(base, {}, []))
        self.assertEqual(category_preview(base, file, {'benefits':[], 'rivals':[], 'events':[]},
                                          {'benefits':[], 'rivals':[]})['edits'], [])
        with self.assertRaisesRegex(ValueError, '生效日期'):
            incoming(['问界','渠道甲',None,88])
        with self.assertRaisesRegex(ValueError, '重复'):
            incoming(['问界','渠道甲','2026/9/1',10], ['问界','渠道甲','2026-09-01',15])
        wide = legacy_file(TITLE, ['生效日期','渠道','智界','问界'], [['2027-01-01','渠道甲',1,22]])
        changes = category_preview(base, wide, {}, [])['edits']
        self.assertEqual(changes, [dict(edit(1,'智界'),effectiveFrom='2027-01-01',previous=0)])

    def test_reject_invalid_edits(self):
        self.seed()
        for change in (edit(-1), edit(True), edit(0.2), edit(2**53), edit(2,'无效'), edit(2,channel=' ')):
            with self.assertRaises(ValueError):
                self.store.save(0, [change], '甲')
        self.assertEqual(self.store.get()[KEY], self.legacy)
