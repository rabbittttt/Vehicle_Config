from contextlib import closing
from copy import deepcopy
import json
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from campaign_merge import remember_base
from campaign_store import CampaignStore, encode
from catalog import Conflict
from stage_workbook import PRIMARY, SECONDARY, SUMMARY, empty_workbook


def legacy_payload():
    data = empty_workbook()
    summary = data['sheets'][0]
    assert summary['name'] == SUMMARY
    summary['rows'].append(['车型甲', '阶段甲'] + [None]*16 + [101, 40, None, 9])
    for sheet in data['sheets'][2:]:
        sheet['rows'] = [
            [PRIMARY, '开始大定日期', '小转大结束日期', '退订', 'D2', 'D1', SECONDARY],
            ['车型甲', '2026-01-01', '2026-01-02', 77, 0, 3, '阶段甲'],
        ]
    gross = deepcopy(data['sheets'][-1])
    gross.update(name='大定进度', reportedQuantities=['2:D1'])
    data['sheets'].append(gross)
    return data


class ProgressMigrationTests(unittest.TestCase):
    def setUp(self):
        self.root = TemporaryDirectory()
        self.addCleanup(self.root.cleanup)
        self.store = CampaignStore(self.root.name)
        self.old = legacy_payload()
        raw = encode(self.old)
        with closing(self.store.connect()) as db, db:
            db.execute('PRAGMA user_version=0')
            for revision in (1, 2):
                db.execute('INSERT INTO publications VALUES (?, ?, ?, ?)', (revision,raw,'甲',str(revision)))
            db.execute('UPDATE draft SET revision=7, published_revision=2, projected_revision=2, data=?',(raw,))
            db.execute('CREATE TABLE import_backup (id INTEGER PRIMARY KEY, import_revision INTEGER, previous_data TEXT)')
            db.execute('INSERT INTO import_backup VALUES (1,7,?)',(raw,))
            remember_base(db, 6, self.old)
        self.store.snapshot.write_text(raw, encoding='utf-8')

    def assert_clean(self, data):
        self.assertNotIn('大定进度', [s['name'] for s in data['sheets']])
        self.assertEqual(data['sheets'][0], self.old['sheets'][0])
        for sheet in data['sheets'][2:]:
            head, row = sheet['rows']
            self.assertEqual(dict(zip(head,row)), {PRIMARY:'车型甲',SECONDARY:'阶段甲','D1':3,'D2':0})

    def test_migrates_editions_snapshot_draft_without_losing_visible_values(self):
        store = CampaignStore(self.root.name)
        with closing(store.connect()) as db:
            for rev, raw, actor, stamp in db.execute('SELECT * FROM publications WHERE revision>0'):
                self.assertEqual((actor,stamp), ('甲',str(rev)))
                self.assert_clean(json.loads(raw))
            self.assertEqual(db.execute('SELECT COUNT(*) FROM edit_bases').fetchone()[0],0)
            self.assert_clean(json.loads(db.execute('SELECT data FROM draft').fetchone()[0]))
            self.assertEqual(db.execute('SELECT previous_data FROM import_backup').fetchone()[0],encode(self.old))
        self.assert_clean(json.loads(store.snapshot.read_text(encoding='utf-8')))
        self.assertEqual(store.published()['revision'],2)
        with self.assertRaises(Conflict):
            store.save(7, [], '旧页面', merge=True)
        reopened = CampaignStore(self.root.name)
        self.assertEqual(reopened.get()['revision'],8)

    def test_failure_rolls_back_all_editions_and_retries_on_restart(self):
        from stage_workbook import prune_progress_data
        def fail_on_second_edition(data):
            if data['sheets'][0].get('fail'):
                raise ValueError('interrupted')
            return prune_progress_data(data)
        damaged = deepcopy(self.old)
        damaged['sheets'][0]['fail'] = True
        with closing(self.store.connect()) as db, db:
            db.execute('UPDATE publications SET data=? WHERE revision=2',(encode(damaged),))
        with patch('campaign_store.prune_progress_data',side_effect=fail_on_second_edition), self.assertRaises(ValueError):
            CampaignStore(self.root.name)
        with closing(self.store.connect()) as db:
            self.assertEqual(db.execute('PRAGMA user_version').fetchone()[0],0)
            self.assertEqual(json.loads(db.execute('SELECT data FROM publications WHERE revision=1').fetchone()[0]),self.old)
        self.assert_clean(CampaignStore(self.root.name).published(1))

    def test_unrelated_archived_sheet_is_preserved_only_in_the_original_publication(self):
        archived = {'name':'历史备注', 'rows':[['备注'], ['原始记录']], 'headerRows':[1]}
        data = {**self.old, 'sheets':[*self.old['sheets'], archived]}
        with closing(self.store.connect()) as db, db:
            db.execute('UPDATE publications SET data=? WHERE revision=1',(encode(data),))
        store = CampaignStore(self.root.name)
        self.assertEqual(store.published(1)['sheets'][-1], archived)
        self.assert_clean(store.published(1, editor=True))

    def test_retired_preorder_progress_keeps_observations_but_drops_its_own_dates(self):
        archived = {'name':'小订进度', 'headerRows':[1,3], 'noPreorderRows':[4], 'rows':[
            [PRIMARY,'留资','小订结束日期','D1'], ['甲','2026-01-01','2026-01-02',0],
            [PRIMARY,'D1','开始大定日期','小转大结束日期'], ['乙',7,'2026-04-01','2026-04-06'],
        ]}
        data = {**self.old, 'sheets':[*self.old['sheets'], archived]}
        with closing(self.store.connect()) as db, db:
            db.execute('PRAGMA user_version=1')
            db.execute('UPDATE publications SET data=? WHERE revision=1',(encode(data),))
        sheet = CampaignStore(self.root.name).published(1)['sheets'][-1]
        self.assertNotIn('noPreorderRows',sheet)
        self.assertEqual(sheet['rows'],[
            [PRIMARY,None,None,'D1'],['甲',None,None,0],
            [PRIMARY,'D1',None,None],['乙',7,None,None],
        ])
