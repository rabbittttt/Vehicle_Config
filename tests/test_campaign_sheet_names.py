from contextlib import closing
from copy import deepcopy
import json
from tempfile import TemporaryDirectory
import unittest
import zlib

from campaign_merge import remember_base
from campaign_store import ARCHIVED_PREORDER_PROGRESS, CampaignStore, encode
from catalog import Conflict
from stage_workbook import DAILY, LEGACY_DAILY, LEGACY_SUMMARY, PRIMARY, SECONDARY, SUMMARY, empty_workbook


class CampaignSheetNamesTests(unittest.TestCase):
    def test_upgrade_preserves_history_draft_undo_cached_edits_and_snapshot(self):
        with TemporaryDirectory() as root:
            store = CampaignStore(root)
            data = empty_workbook()
            data['sheets'][0]['name'] = LEGACY_SUMMARY
            data['sheets'][0]['rows'].append(['小订by天', '车型汇总'])
            daily = data['sheets'][1]
            daily.update(name=LEGACY_DAILY, rows=[
                [PRIMARY,SECONDARY,'2026-11-01','2026-11-02'], ['小订by天','车型汇总',0,8],
            ])
            base = encode(data)
            archived = {'name':DAILY,'headerRows':[1],'rows':[[PRIMARY,'D1'],['小订by天',.5]]}
            edition = deepcopy(data)
            edition['sheets'].append(archived)
            with closing(store.connect()) as db, db:
                db.execute('PRAGMA user_version=3')
                db.execute('INSERT INTO publications VALUES(8,?,?,?)',(encode(edition),'甲','历史时间'))
                db.execute('UPDATE draft SET revision=11,published_revision=8,projected_revision=8,data=?',(base,))
                db.execute('INSERT INTO import_backup VALUES (1,11,?)',(base,))
                token = remember_base(db,10,data,private=True)
            store.snapshot.write_text(encode(edition),encoding='utf-8')
            migrated = CampaignStore(root)
            current = migrated.get()
            self.assertEqual((current['revision'],current['publishedRevision']),(11,8))
            self.assertTrue(current['canUndoImport'])
            self.assertEqual(current['sheets'][1]['rows'],daily['rows'])
            published = migrated.published(8)
            self.assertEqual([s['name'] for s in published['sheets'][:2]],[SUMMARY,DAILY])
            self.assertEqual(published['sheets'][-1],{**archived,'name':ARCHIVED_PREORDER_PROGRESS})
            self.assertEqual(json.loads(migrated.snapshot.read_text(encoding='utf-8')),published)
            expected = deepcopy(data)
            expected['sheets'][0]['name'],expected['sheets'][1]['name'] = SUMMARY,DAILY
            with closing(migrated.connect()) as db, db:
                self.assertEqual(json.loads(db.execute('SELECT previous_data FROM import_backup').fetchone()[0]),expected)
                cached = db.execute('SELECT data FROM edit_bases WHERE token=?',(token,)).fetchone()[0]
                self.assertEqual(json.loads(zlib.decompress(cached)),expected)
                db.execute('UPDATE edit_bases SET data=NULL WHERE token=?',(token,))
            # An editor opened before the upgrade may resubmit the original signed
            # sheet list and use the old edit target. Business text stays untouched.
            edit = {'sheet':LEGACY_SUMMARY,'row':2,'col':3,'value':'中型'}
            result = migrated.preview(10,[edit],merge=True,view_token=token,base_sheets=data['sheets'])
            self.assertEqual(result['sheets'][0]['rows'][1][:3],['小订by天','车型汇总','中型'])
            tampered = deepcopy(data['sheets'])
            tampered[1]['rows'][1][-1] = 99
            with self.assertRaises(Conflict):
                migrated.preview(10,[edit],merge=True,view_token=token,base_sheets=tampered)
            self.assertEqual(CampaignStore(root).published(8),published)
            restored = migrated.undo_import(11,'甲')
            self.assertEqual(restored['sheets'][1],expected['sheets'][1])

    def test_ambiguous_summary_names_roll_back_the_whole_upgrade(self):
        with TemporaryDirectory() as root:
            store = CampaignStore(root)
            old = empty_workbook()
            old['sheets'][0]['name'],old['sheets'][1]['name'] = LEGACY_SUMMARY,LEGACY_DAILY
            conflict = deepcopy(old)
            conflict['sheets'].append({**conflict['sheets'][0],'name':SUMMARY})
            with closing(store.connect()) as db, db:
                db.execute('PRAGMA user_version=3')
                db.execute('UPDATE publications SET data=?',(encode(old),))
                db.execute('UPDATE draft SET data=?',(encode(conflict),))
            with self.assertRaisesRegex(ValueError,'两张'):
                CampaignStore(root)
            with closing(store.connect()) as db:
                self.assertEqual(db.execute('PRAGMA user_version').fetchone()[0],3)
                self.assertEqual(json.loads(db.execute('SELECT data FROM publications').fetchone()[0]),old)
