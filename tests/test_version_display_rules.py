import json
import unittest
from contextlib import closing
from tempfile import TemporaryDirectory

from shared_rules import RuleStore, empty_rules


class RetiredVersionRuleTests(unittest.TestCase):
    def test_older_states_and_history_only_expose_active_rules(self):
        retired = dict(id='v1', source='版本甲', target='显示甲')
        kept = dict(id='g1', source='代际乙', target='显示乙')
        archived = {**empty_rules(), 'gen_names': [kept], 'version_names': [retired]}
        changes = [dict(table='version_names', id='v1', field='记录', before=None, after=retired),
                   dict(table='gen_names', id='g1', field='记录', before=None, after=kept)]
        with TemporaryDirectory() as root:
            store = RuleStore(root)
            with closing(store.db), store.db:
                store.db.execute('UPDATE state SET data=?', (json.dumps(archived),))
                store._event('发布', '甲', archived, changes)
            store = RuleStore(root)
            with closing(store.db):
                state = store.get()
                for snapshot in (state['draft'], state['published']):
                    self.assertNotIn('version_names', snapshot['data'])
                    self.assertEqual(snapshot['data']['gen_names'], [kept])
                    self.assertEqual(snapshot['revision'], 0)
                record = store.history(state['history'][0]['id'])
                self.assertEqual(record['changes'], [changes[1]])
                self.assertEqual(record['data'], state['published']['data'])
                raw, = store.db.execute('SELECT data FROM events WHERE id=1').fetchone()
                self.assertEqual(json.loads(raw), archived)
                with self.assertRaises(ValueError):
                    store.save(archived, 0, '旧页面')
                restored = store.save(record['data'], 0, '乙')
                self.assertEqual(restored['draft']['revision'], 1)
                self.assertEqual(restored['draft']['data'], record['data'])
