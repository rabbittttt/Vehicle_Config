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
    def test_upgrade_preserves_history_draft_cached_edits_and_snapshot(self):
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
                db.execute('CREATE TABLE import_backup (id INTEGER PRIMARY KEY, import_revision INTEGER, previous_data TEXT)')
                db.execute('INSERT INTO import_backup VALUES (1,11,?)',(base,))
                token = remember_base(db,10,data,private=True)
            store.snapshot.write_text(encode(edition),encoding='utf-8')
            migrated = CampaignStore(root)
            current = migrated.get()
            self.assertEqual((current['revision'],current['publishedRevision']),(11,8))
            self.assertEqual(current['sheets'][1]['rows'],daily['rows'])
            published = migrated.published(8)
            self.assertEqual([s['name'] for s in published['sheets'][:2]],[SUMMARY,DAILY])
            self.assertEqual(published['sheets'][-1],{**archived,'name':ARCHIVED_PREORDER_PROGRESS})
            self.assertEqual(json.loads(migrated.snapshot.read_text(encoding='utf-8')),published)
            expected = deepcopy(data)
            expected['sheets'][0]['name'],expected['sheets'][1]['name'] = SUMMARY,DAILY
            with closing(migrated.connect()) as db, db:
                self.assertEqual(db.execute('SELECT previous_data FROM import_backup').fetchone()[0],base)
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

    def test_v4_totals_cleanup_preserves_effective_values_versions_and_cached_edits(self):
        with TemporaryDirectory() as root:
            store = CampaignStore(root)
            edits = [dict(sheet=SUMMARY,row=2,col=col,value=value)
                     for col,value in [(1,'甲'),(11,'2026-01-01'),(12,'2026-01-01')]]
            edits += [dict(sheet='小转大进度',model='甲',day=1,value=17126),
                      dict(sheet=SUMMARY,row=2,col=20,value=11158,adminTotal=True)]
            saved = store.save(0,edits,'甲',publish=True)
            published = store.published()
            legacy = {'sheets':deepcopy(saved['sheets'])}
            legacy['sheets'][0]['adminTotals'] = legacy['sheets'][0].pop('manualTotals')
            legacy['sheets'][0]['importedTotals'] = {'2:17':16050,'2:20':11113}
            with closing(store.connect()) as db, db:
                db.execute('PRAGMA user_version=4')
                db.execute('UPDATE draft SET data=?',(encode(legacy),))
                db.execute('UPDATE publications SET data=? WHERE revision=1',(encode(legacy),))
                token = remember_base(db,1,legacy,private=True)
            store.snapshot.write_text(encode(legacy),encoding='utf-8')
            upgraded = CampaignStore(root)
            self.assertEqual(upgraded.get(),saved)
            self.assertEqual(upgraded.published(1),published)
            self.assertEqual(json.loads(store.snapshot.read_text(encoding='utf-8')),published)
            with closing(upgraded.connect()) as db, db:
                self.assertEqual(db.execute('PRAGMA user_version').fetchone()[0],6)
                self.assertNotIn('importedTotals',db.execute('SELECT data FROM draft').fetchone()[0])
                base = db.execute('SELECT data FROM edit_bases WHERE token=?',(token,)).fetchone()[0]
                self.assertEqual(json.loads(zlib.decompress(base)),{'sheets':saved['sheets']})
                db.execute('UPDATE edit_bases SET data=NULL WHERE token=?',(token,))
            result = upgraded.preview(1,[],merge=True,view_token=token,base_sheets=legacy['sheets'])
            self.assertEqual(result['sheets'],saved['sheets'])
            self.assertEqual(CampaignStore(root).get(),saved)

    def test_v5_same_day_sum_and_manual_zero_stay_manual_after_upgrade(self):
        with TemporaryDirectory() as root:
            store = CampaignStore(root)
            edits = [dict(sheet=SUMMARY,row=2,col=col,value=value)
                     for col,value in [(1,'甲'),(11,'2026-01-01'),(12,'2026-01-01')]]
            converted = dict(sheet='小转大进度',model='甲',day=1,value=3)
            edits.extend([converted, dict(sheet='直接大定进度',model='甲',day=1,value=2)])
            edits.extend(dict(sheet=SUMMARY,row=2,col=col,value=value,adminTotal=True)
                         for col,value in [(16,10),(17,3),(20,0)])
            saved = store.save(0,edits,'甲',publish=True)
            legacy = {'sheets':deepcopy(saved['sheets'])}
            summary = legacy['sheets'][0]
            summary.pop('manualTotals')
            summary['reportedTotals'] = ['2:16','2:17']
            summary['adminTotals'] = ['2:20']
            summary['rows'][1][17] = .77
            summary['literalCells'] = ['2:18']
            with closing(store.connect()) as db, db:
                db.execute('PRAGMA user_version=5')
                db.execute('UPDATE draft SET data=?',(encode(legacy),))
                db.execute('UPDATE publications SET data=? WHERE revision=1',(encode(legacy),))
            upgraded = CampaignStore(root)
            draft = upgraded.get()
            current = draft['sheets'][0]
            self.assertEqual(current['manualTotals'],['2:16','2:17','2:20'])
            self.assertNotIn('reportedTotals',current)
            self.assertNotIn('adminTotals',current)
            self.assertEqual(current['rows'][1][15:20],[10,3,.3,5,0])
            self.assertTrue(draft['hasUnpublishedChanges'])
            self.assertTrue(upgraded.publish_preview(1,[])['changes'])
            self.assertFalse(upgraded.save(1,[],'甲',publish=True)['hasUnpublishedChanges'])
            self.assertEqual(upgraded.published(1)['sheets'][0]['rows'][1][17],.77)
            self.assertEqual(upgraded.published(2)['sheets'][0]['rows'][1][17],.3)
            changed = upgraded.save(2,[dict(converted,value=6)],'甲')
            self.assertEqual(changed['sheets'][0]['rows'][1][15:20],[10,3,.3,8,0])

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
