from contextlib import closing
import json
from tempfile import TemporaryDirectory
import unittest

from campaign_merge import remember_base
from campaign_store import CampaignStore, encode
from catalog import Conflict
from stage_workbook import DAILY, PRIMARY, SECONDARY, empty_workbook


class StoredDailyIdentityTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = tmp.name
        self.store = CampaignStore(self.root)
        self.old = empty_workbook()
        summary, daily = self.old['sheets'][:2]
        summary['rows'] += [
            ['车型甲','首发'] + [None]*6 + ['2026-02-01','2026-02-02'],
            ['车型甲','焕新'] + [None]*6 + ['2026-03-01','2026-03-02'],
        ]
        daily['rows'] = [[PRIMARY,'2026-03-01','2026-03-02',SECONDARY],
                         ['焕新',0,7], ['车型甲',0,None,'焕新']]
        daily['historicalIdentities'] = [['焕新','']]

    def seed(self):
        raw = encode(self.old)
        with closing(self.store.connect()) as db, db:
            db.execute('PRAGMA user_version=2')
            db.execute('INSERT INTO publications VALUES (1,?, ?, ?)',(raw,'甲','原发布时间'))
            db.execute('UPDATE draft SET data=?,revision=4,published_revision=1 WHERE id=1',(raw,))
            db.execute('INSERT INTO import_backup VALUES (1,4,?)',(raw,))
            remember_base(db,3,self.old)

    def assert_correct(self, data):
        daily = next(s for s in data['sheets'] if s['name']==DAILY)
        header_rows = set(daily['headerRows'])
        entries = []
        for i,row in enumerate(daily['rows'],1):
            if i in header_rows:
                head = row
            elif row and row[0] and row[0] not in ('合计','总计'):
                entries.append(dict(zip(head,row)))
        self.assertEqual(len(entries),1)
        record = entries[0]
        self.assertEqual([record[key] for key in (PRIMARY, SECONDARY, '2026-03-01', '2026-03-02')],
                         ['车型甲','焕新',0,7])
        self.assertNotIn(['焕新',''], daily.get('historicalIdentities',[]))

    def test_old_draft_repairs_once_then_publishes_as_a_new_edition(self):
        self.seed()
        store = CampaignStore(self.root)
        current = store.get()
        self.assert_correct(current)
        self.assertEqual((current['revision'],current['publishedRevision']),(5,1))
        self.assertTrue(current['hasUnpublishedChanges'])
        self.assertTrue(current['canUndoImport'])
        self.assertEqual(store.published(1)['sheets'], self.old['sheets'])
        self.assert_correct(store.published(1,editor=True))
        self.assert_correct(store.export_data('published'))
        with self.assertRaises(Conflict):
            store.save(4, [], '旧页面', merge=True)
        with closing(store.connect()) as db:
            self.assert_correct(json.loads(db.execute('SELECT previous_data FROM import_backup').fetchone()[0]))
        self.assertEqual(CampaignStore(self.root).get()['revision'],5)
        self.assertIn(DAILY,[change['name'] for change in store.publish_preview(5,[])['changes']])
        published = store.save(5,[],'乙',publish=True)
        self.assertEqual(published['publishedRevision'],2)
        self.assert_correct(store.published(2))
        self.assertFalse(published['hasUnpublishedChanges'])

    def test_conflicting_existing_counts_survive_upgrade_and_undo(self):
        self.old['sheets'][1]['rows'][2][1] = 9
        self.seed()
        store = CampaignStore(self.root)
        current = store.get()
        expected = [['车型甲',0,7,'焕新'], ['车型甲',9,None,'焕新']]
        self.assertEqual(current['sheets'][1]['rows'][1:],expected)
        self.assertEqual(current['revision'],5)
        restored = store.undo_import(5,'乙')
        self.assertEqual(restored['sheets'][1]['rows'][1:],expected)
