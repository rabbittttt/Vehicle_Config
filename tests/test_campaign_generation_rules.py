from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from campaign_store import CampaignStore
from catalog import Conflict
from shared_rules import RuleStore
from stage_workbook import (SUMMARY)
from tests.workbook_fixture import export_workbook


RAW = '智界RX 2027款'
STANDARD = '智界 RX 2027款'
PROGRESS = '小订期退订进度'


class CampaignGenerationRuleTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.rules = RuleStore(self.root)
        self.addCleanup(self.rules.db.close)
        self.store = CampaignStore(self.root, self.rules.published_display_names)

    def publish_rule(self):
        rules = self.rules.get()['draft']
        rules['data']['gen_names'] = [dict(id='display',source=RAW,target=STANDARD)]
        saved = self.rules.save(rules['data'],rules['revision'],'甲')
        self.assertEqual(self.store.get()['generationDisplayNames'], {})
        self.rules.publish(saved['draft']['data'],saved['draft']['revision'],'乙')

    def test_existing_publication_uses_new_display_name_only_after_republication(self):
        initial = self.store.save(0,[
            dict(sheet=SUMMARY,row=2,col=1,value=RAW),
            dict(sheet=PROGRESS,model=RAW,day=1,value=0),
        ],'甲',publish=True)
        before = self.store.snapshot.read_bytes()
        self.publish_rule()
        current = self.store.get()
        self.assertEqual(current['generationDisplayNames'], {RAW:STANDARD})
        self.assertTrue(current['hasUnpublishedChanges'])
        self.assertEqual(current['sheets'][0]['rows'][1][0],STANDARD)
        progress = next(s for s in current['sheets'] if s['name']==PROGRESS)
        self.assertEqual(progress['rows'][1][:2], [STANDARD,0])
        self.assertEqual(self.store.snapshot.read_bytes(), before)
        with self.assertRaises(Conflict):
            self.store.save(initial['revision'],[dict(sheet=PROGRESS,model=RAW,day=1,value=7)],'旧编辑器',merge=True)
        saved = self.store.save(current['revision'],[dict(sheet=PROGRESS,model=RAW,day=1,value=7)],'甲',merge=True)
        self.store.save(saved['revision'],[],'乙',publish=True)
        self.assertEqual(self.store.published(1)['sheets'],initial['sheets'])
        published = self.store.published(2)
        self.assertEqual(next(s for s in published['sheets'] if s['name']==PROGRESS)['rows'][1][:2],[STANDARD,7])
        self.assertNotIn('generationDisplayNames',published)
        self.assertFalse(self.store.get()['hasUnpublishedChanges'])
        self.assertEqual(CampaignStore(self.root,self.rules.published_display_names).get()['revision'],self.store.get()['revision'])


    def test_cyclic_rule_cannot_be_published(self):
        rules = self.rules.get()['draft']
        rules['data']['gen_names'] = [dict(id='a',source=RAW,target=STANDARD),dict(id='b',source=STANDARD,target=RAW)]
        preview = self.rules.preview(rules['data'],rules['revision'])
        self.assertTrue(preview['errors'])
        with self.assertRaises(ValueError):
            self.rules.publish(rules['data'],rules['revision'],'甲')
        self.assertEqual(self.store.get()['generationDisplayNames'],{})
