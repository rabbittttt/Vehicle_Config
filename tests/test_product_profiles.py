import copy
import unittest
from tempfile import TemporaryDirectory

from campaign_store import CampaignStore
from catalog import Conflict
from product_profiles import read, save


class ProductProfilesTests(unittest.TestCase):
    def test_links_publish_independently_and_stale_writes_preserve_other_products(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            rivals = [{'id': 'x', 'name': '竞品甲', 'price': '19.8', 'version': '', 'models': ['产品甲', '产品乙']},
                      {'id': 'y', 'name': '竞品乙', 'price': '', 'version': '', 'models': ['产品甲']}]
            data = {'rivals': rivals, 'benefits': []}
            snapshot = save(store.connect, data, 0, '维护人', False)
            self.assertEqual(snapshot['published']['rivals'], [])
            released = save(store.connect, data, snapshot['revision'], '维护人', True)
            edited = copy.deepcopy(data)
            edited['rivals'][0]['models'].remove('产品甲')
            current = save(store.connect, edited, released['revision'], '另一位维护人', False)
            with self.assertRaises(Conflict):
                save(store.connect, data, released['revision'], '旧页面', True)
            self.assertEqual(read(store.connect), current)
            self.assertEqual(current['published'], data)
            self.assertEqual(current['draft']['rivals'][0]['models'], ['产品乙'])
            duplicate = copy.deepcopy(edited)
            duplicate['rivals'].append({**rivals[0], 'id': 'z'})
            with self.assertRaises(ValueError):
                save(store.connect, duplicate, current['revision'], '维护人', True)
            self.assertEqual(read(store.connect), current)

    def test_new_benefit_has_content_only_and_old_title_still_loads(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            new = dict(id='new',model='甲',version='',start='2026-01-01',end='',details='终身质保')
            legacy = {**new,'id':'old','details':'','name':'首销礼'}
            data = {'benefits':[new,legacy],'rivals':[]}
            save(store.connect, data, 0, '验收', True)
            self.assertEqual(read(store.connect)['published'], data)
            with self.assertRaisesRegex(ValueError, '请填写权益内容'):
                save(store.connect, {'benefits':[{**new,'details':''}],'rivals':[]}, 1, '验收', True)
            self.assertEqual(read(store.connect)['published'], data)
