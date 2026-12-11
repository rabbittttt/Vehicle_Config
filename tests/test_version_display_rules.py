import tempfile
import unittest
from pathlib import Path

from shared_rules import RuleStore, decode_constant, encode_constant, parse_source


class VersionDisplayRuleTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.script = self.root / 'shared_config.py'
        self.legacy = b"# keep this comment\r\nOTHER = 1\r\nGEN_DISPLAY_NAME_MAP = {}\r\n"
        self.script.write_bytes(self.legacy)

    def store(self):
        rules = RuleStore(self.root, self.script)
        self.addCleanup(rules.db.close)
        return rules

    def test_old_script_preview_publish_reload_and_clear(self):
        rules = self.store()
        state = rules.get()
        draft = state['draft']['data']
        self.assertEqual(draft['version_names'], [])
        self.assertEqual(rules.preview(draft, 0)['script_diff'], '')
        names = {'原始版': '标准版', '标准版': '其他版', 'PRO': '专业版', 'Pro': '豪华版'}
        draft['version_names'] = decode_constant('version_names', names)
        saved = rules.save(draft, 0, 'tester')
        rev = saved['draft']['revision']
        self.assertEqual(self.script.read_bytes(), self.legacy)
        preview = rules.preview(draft, rev)
        self.assertEqual(preview['errors'], [])
        self.assertIn('VERSION_DISPLAY_NAME_MAP', preview['script_diff'])
        state = rules.publish(draft, rev, preview['source_hash'], 'tester')
        self.assertTrue(self.script.read_bytes().startswith(self.legacy))
        self.assertEqual(parse_source(self.script.read_bytes())['values']['VERSION_DISPLAY_NAME_MAP'], names)
        external = {'  外部版  ': '  统一版  '}
        self.script.write_bytes(self.legacy + f'VERSION_DISPLAY_NAME_MAP = {external!r}\r\n'.encode())
        state = rules.reload(state['draft']['revision'], rules.get()['source']['hash'], 'tester')
        draft = state['draft']['data']
        self.assertEqual(encode_constant('version_names', draft['version_names']), {'外部版': '统一版'})
        draft['version_names'] = []
        rules.publish(draft, state['draft']['revision'], state['source']['hash'], 'tester')
        self.assertEqual(parse_source(self.script.read_bytes())['values']['VERSION_DISPLAY_NAME_MAP'], {})

    def test_upgrade_preserves_old_draft_revision_and_history(self):
        names = {'原版': '标准'}
        self.script.write_bytes(self.legacy + f'VERSION_DISPLAY_NAME_MAP = {names!r}\r\n'.encode())
        old = self.store()
        draft = old.get()['draft']['data']
        draft['gen_names'] = decode_constant('gen_names', {'代际A': '新名称'})
        old.save(draft, 0, 'tester')
        with old.db:
            old.db.execute("UPDATE state SET data=json_remove(data,'$.version_names')")
            old.db.execute("UPDATE events SET data=json_remove(data,'$.version_names')")
        old.db.close()
        upgraded = self.store()
        state = upgraded.get()
        self.assertEqual(state['draft']['revision'], 1)
        self.assertEqual(state['published']['revision'], 0)
        self.assertEqual(state['draft']['data']['gen_names'], draft['gen_names'])
        self.assertEqual(state['published']['data']['gen_names'], [])
        for snapshot in (state['draft'], state['published']):
            self.assertEqual(encode_constant('version_names', snapshot['data']['version_names']), names)
        self.assertNotIn('version_names', upgraded.history(1)['data'])
        self.assertEqual(len(state['history']), 1)
        self.script.write_bytes(self.legacy)
        self.assertEqual(upgraded.get()['published'], state['published'])

    def test_invalid_maps_fail_script_check(self):
        for mapping in ({'Pro': '版本甲', ' Pro ': '版本乙'}, {'版本': ' '}, {'版本': 1}):
            with self.subTest(mapping=mapping), self.assertRaises(ValueError):
                parse_source(f'VERSION_DISPLAY_NAME_MAP = {mapping!r}'.encode())
