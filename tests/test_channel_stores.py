import json
from contextlib import closing
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import load_workbook

from campaign_merge import MergeConflict
from campaign_store import CampaignStore
from channel_stores import KEY, TITLE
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
            self.assertEqual(header[:3], ('渠道','问界','智界'))
            self.assertEqual(a[:3], ('渠道甲',10,None))
            self.assertEqual(b[:3], ('渠道乙',None,20))

    def test_reject_invalid_edits(self):
        self.seed()
        for change in (edit(-1), edit(True), edit(0.2), edit(2**53), edit(2,'无效'), edit(2,channel=' ')):
            with self.assertRaises(ValueError):
                self.store.save(0, [change], '甲')
        self.assertEqual(self.store.get()[KEY], self.legacy)
