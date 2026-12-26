import copy
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from openpyxl import Workbook, load_workbook
from shared_rules import RuleStore, validate, Conflict, find_model_in_rules, rename_model_in_rules
from rules_excel import rules_excel, preview_rules_import

SOURCE = b'# keep\r\nMERGE_GROUPS = {"A&B": ["A", "B"]}\r\nOTHER = 3\r\ndef keep():\r\n    return OTHER\r\n'

REJECTED_GROUPS = [
    {'外层': ['内层'], '内层': ['车型']},
    {'Ｓ９': ['车型甲'], 'S9': ['车型乙']},
    {'组一': ['品牌 车型 2026款'], '组二': ['品牌 车型 2026款BETA']},
    {'组一': ['车型', '车型（ＢＥＴＡ）']},
    {'组一': ['车型 2025款', '车型＿BETA＿2025款']},
    {'组一': ['BETA']},
    {'BETA': ['车型']},
]

def workbook_file(name, sheet, rows):
    book = Workbook()
    book.active.title = sheet
    for row in rows:
        book.active.append(row)
    out = BytesIO()
    book.save(out)
    return {'name': name, 'raw': out.getvalue()}


class RuleTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name);self.path=self.root/'shared_config.py';self.path.write_bytes(SOURCE);self.store=RuleStore(self.root)
    def tearDown(self):
        self.store.db.close();self.tmp.cleanup()
    def changed(self):
        data=copy.deepcopy(self.store.get()['draft']['data'])
        data['battery_rules']=[{'id':'b1','generation':['A','2026'],'version':['Ultra'],'sku':[],'capacity':'53度'}]
        data['option_prices']=[{'id':'p1','generation':'A','category':'外观','name':'白色','price':6000,'default':False,'versions':['Max'],'match_versions':[],'seat':'六座'}]
        return data
    def test_database_only_publish(self):
        data = self.changed()
        self.store.save(data, 0, '编辑')
        self.assertNotEqual(self.store.get()['published']['data'], data)
        self.assertEqual(self.store.preview(data, 1)['errors'], [])
        self.assertEqual(self.store.publish(data, 1, '发布人')['published']['data'], data)
        self.assertEqual(self.path.read_bytes(), SOURCE)
        self.assertFalse((self.root/'rules'/'backups').exists())
        with self.assertRaises(Conflict):
            self.store.publish(data, 1, '旧页面')
        self.path.unlink()
        self.store.db.close()
        self.store = RuleStore(self.root)
        self.assertEqual(self.store.get()['published']['data'], data)

    def test_legacy_control_characters_export_without_mutating_rules(self):
        data = self.changed()
        data['gen_names'] = [dict(id='a',source='原\x0b名',target='新名')]
        data['battery_rules'][0]['generation'] = ['甲\x01款', '乙\n款']
        data['option_prices'][0]['price'] = {'价\x0b格':1200,'default':0}
        original = copy.deepcopy(data)
        with self.assertRaisesRegex(ValueError,'无效字符'):
            self.store.save(data,0,'甲')
        restored = preview_rules_import({name:[] for name in data},[{'raw':rules_excel(data)}])
        self.assertEqual(restored['errors'], [])
        self.assertEqual(restored['data']['gen_names'][0]['source'], '原名')
        self.assertEqual(restored['data']['battery_rules'][0]['generation'], ['甲款', '乙\n款'])
        self.assertEqual(restored['data']['option_prices'][0]['price'], {'价格':1200,'default':0})
        self.assertEqual(data, original)
        data['option_prices'][0]['price']['价格'] = 900
        with self.assertRaisesRegex(ValueError,'价格条件为空或重复'):
            rules_excel(data)

    def test_excel_roundtrip_blank_and_conflicts(self):
        data=self.changed();p=preview_rules_import(data,[{'raw':rules_excel(data),'name':'test.xlsx'}]);self.assertEqual(p['errors'],[]);self.assertEqual(p['changes'],[])
        other=copy.deepcopy(data);other['option_prices'][0]['price']=7
        p=preview_rules_import(data,[{'raw':rules_excel(data)},{'raw':rules_excel(other)}]);self.assertTrue(any('冲突' in x for x in p['errors']))
        p=preview_rules_import(data,[{'raw':rules_excel(data,True)}]);self.assertEqual(p['data'],data)

    def test_all_rule_templates_accept_rows_without_ids_or_ranks(self):
        base = {name:[] for name in self.changed()}
        book = load_workbook(BytesIO(rules_excel(base, template=True)))
        for name,values in {
            '代际显示名称':['原车型','车型甲'], '代际合并':['合并组','车型甲\n车型乙'],
            '电池包规则':['车型甲','纯电','大电池','80度'], '选配名称合并':['音响旧名','音响'],
            '选配金':['车型甲','音响','升级音响',0,'否','Max',None,'六座'],
        }.items():
            book[name].append(values)
        out = BytesIO()
        book.save(out)
        book.close()
        result = preview_rules_import(base,[{'raw':out.getvalue()}])
        self.assertEqual(result['issues'],[])
        self.assertEqual(result['summary']['added'],5)
        second = preview_rules_import(result['data'],[{'raw':out.getvalue()}])
        self.assertEqual(second['issues'],[])
        self.assertEqual(second['changes'],[])

    def test_empty_sku_exports_blank_and_old_clear_marker_still_imports(self):
        data = self.changed()
        raw = rules_excel(data, scope='options')
        book = load_workbook(BytesIO(raw))
        self.assertIsNone(book['电池包规则']['D2'].value)
        book.close()
        data['battery_rules'][0]['sku'] = ['52度']
        blank = preview_rules_import(data, [{'raw':raw}], 'options')
        self.assertEqual(blank['data'], data)
        old = workbook_file('旧表.xlsx', '电池包规则', [['编号','sku'], ['b1','[]']])
        cleared = preview_rules_import(data, [old], 'options')
        self.assertEqual(cleared['errors'], [])
        self.assertEqual(cleared['data']['battery_rules'][0]['sku'], [])

    def test_excel_scope_controls_download_and_mixed_workbook_import(self):
        base = self.changed()
        edited = copy.deepcopy(base)
        edited['gen_names'].append({'id':'g2','source':'旧传播名','target':'标准传播名'})
        edited['option_prices'][0]['price'] = 300
        book = load_workbook(BytesIO(rules_excel(edited)))
        retired = book.create_sheet('版本显示名称')
        retired.append(['版本中文名称', '标准名称'])
        retired.append(['旧版本', '显示名'])
        raw = BytesIO()
        book.save(raw)
        book.close()
        old_export = {'raw': raw.getvalue()}
        for scope, titles, changed_table in (
            ('generation',['代际显示名称','代际合并'],'gen_names'),
            ('options',['电池包规则','选配名称合并','选配金'],'option_prices')
        ):
            with self.subTest(scope=scope):
                for template in (True,False):
                    raw = rules_excel(edited,template=template,active_table='option_prices',scope=scope)
                    book = load_workbook(BytesIO(raw))
                    self.assertEqual(book.sheetnames,titles)
                    self.assertEqual(book.active.title,titles[0])
                    book.close()
                result = preview_rules_import(base,[old_export],scope)
                expected = dict(base)
                expected[changed_table] = edited[changed_table]
                self.assertEqual(result['issues'],[])
                self.assertEqual(result['data'],expected)
        wrong = preview_rules_import(base,[{'raw':rules_excel(edited,scope='generation')}],'options')
        self.assertIn('电池包规则', wrong['errors'][0])
        self.assertEqual(wrong['data'],base)

    def test_excel_fixed_and_conditional_prices_roundtrip(self):
        data = self.changed()
        prices = data['option_prices']
        for i, price in enumerate([{'条件甲': 18.5, '条件乙': 0}, {'default': 40, '条件丙': 30}], 2):
            prices.append(dict(prices[0], id=f'p{i}', name=f'选配{i}', price=price))
        raw = rules_excel(data)
        with BytesIO(raw) as stream:
            book = load_workbook(stream)
            sheet = book['选配金']
            for tab in book:
                self.assertFalse(tab.column_dimensions['A'].hidden)
                self.assertTrue(tab.column_dimensions[tab[1][-1].column_letter].hidden)
                self.assertEqual(tab[1][-1].value, '编号')
            self.assertEqual(sheet['A1'].value, '代际')
            cells = [sheet.cell(row, 4) for row in (2, 3, 4)]
            self.assertEqual([cell.data_type for cell in cells], ['n', 's', 's'])
            self.assertEqual([cell.value for cell in cells], [6000, '{"条件甲":18.5,"条件乙":0}', '{"default":40,"条件丙":30}'])
            book.close()
        preview = preview_rules_import(data, [{'raw': raw}])
        self.assertEqual(preview['issues'], [])
        self.assertEqual(preview['changes'], [])
        self.assertEqual(list(preview['data']['option_prices'][1]['price']), ['条件甲', '条件乙'])
        with BytesIO(rules_excel(data, template=True, active_table='option_prices')) as stream:
            book = load_workbook(stream)
            self.assertEqual(book.active.title, '选配金')
            for tab in book:
                self.assertNotIn('编号',[cell.value for cell in tab[1]])
                self.assertFalse(tab.column_dimensions[tab[1][-1].column_letter].hidden)
            validation, = [v for v in book['选配金'].data_validations.dataValidation if 'D2' in v]
            self.assertEqual(validation.type, 'custom')
            self.assertIn('条件价格', validation.prompt)
            book.close()

    def test_excel_condition_price_edits_and_rejections(self):
        data = self.changed()
        data['option_prices'][0]['price'] = {'甲': 3, '乙': 5}

        def price_file(value):
            return workbook_file('价格.xlsx', '选配金', [['编号', '金额'], ['p1', value]])

        reverse = price_file('{"乙":5,"甲":3}')
        changed = preview_rules_import(data, [reverse])
        self.assertFalse(changed['issues'])
        self.assertEqual(changed['summary']['updated'], 1)
        self.assertEqual(len(changed['changes']), 1)
        self.assertEqual(list(changed['data']['option_prices'][0]['price']), ['乙', '甲'])
        conflict = preview_rules_import(data, [reverse, price_file('{"甲":3,"乙":5}')])
        self.assertIn('冲突', conflict['issues'][0]['message'])
        for invalid in ('{"甲":4,"甲":5}', '{"甲":-3}', '{"甲":1e400}', '{"甲":true}', '{}', '{"甲":"20"}', '{"甲":'):
            with self.subTest(value=invalid):
                result = preview_rules_import(data, [price_file(invalid)])
                self.assertEqual(result['data'], data)
                issue, = result['issues']
                self.assertEqual((issue['sheet'], issue['row'], issue['field']), ('选配金', 2, '金额'))


    def test_price_error_handles_non_finite_and_oversized_values(self):
        data = self.changed()
        for value, detail in [(True, 'bool'), (float('inf'), '有限数值'),
                              (1 << 17000, '范围'), (['x' * 10000], 'list')]:
            data['option_prices'][0]['price'] = value
            message, = validate(data)
            self.assertIn(detail, message)
            self.assertIn('A / 外观 / 白色', message)
            self.assertLess(len(message), 400)


    def test_renamed_option_matches_new_key_and_releases_old_key(self):
        data = self.changed()
        rename = workbook_file('改名.xlsx', '选配金', [
            ['编号', '名称', '默认选配'], ['p1', '雾蓝', None],
        ])
        prices = workbook_file('价格.xlsx', '选配金', [
            ['代际', '选配分类', '名称', '版本包含（每行一项）', '座位类型', '金额'],
            ['A', '外观', '雾蓝', 'Max', '六座', 42],
            ['A', '外观', '白色', 'Max', '六座', 18],
            ['A', '外观', '白色', 'Max', '六座', None],
        ])
        result = preview_rules_import(data, [rename, prices])
        self.assertEqual(result['issues'], [])
        blue, white = result['data']['option_prices']
        self.assertEqual(blue, data['option_prices'][0] | {'name':'雾蓝', 'price':42})
        self.assertNotEqual(white['id'], 'p1')
        self.assertEqual((white['name'], white['price']), ('白色', 18))
        self.assertEqual(result['summary'], {'added':1, 'updated':1, 'unchanged':0})
        self.assertEqual(data['option_prices'][0]['name'], '白色')

    def test_transient_ambiguous_key_and_cross_file_conflict(self):
        data = self.changed()
        data['gen_names'] = [
            dict(id='a', source='原甲', target='标准甲'),
            dict(id='b', source='原乙', target='标准乙'),
        ]
        rename = workbook_file('改名.xlsx', '代际显示名称', [
            ['编号', '原名称', '标准名称'],
            ['b', '原甲', ''], [None, '原甲', '无法判定'],
            ['a', '原丙', ''], [None, '原甲', '更新后'],
        ])
        conflict = workbook_file('合并.xlsx', '代际显示名称', [
            ['原名称', '标准名称'], ['原甲', '其他值'],
        ])
        result = preview_rules_import(data, [rename, conflict])
        self.assertEqual([(i['file'],i['row'],i['field'],i['message']) for i in result['issues']], [
            ('改名.xlsx', 3, '编号', '无法唯一匹配，请填写编号'),
            ('合并.xlsx', 2, '标准名称', '同一规则在本批文件中的值冲突'),
        ])
        self.assertEqual(result['data']['gen_names'], [
            dict(id='a', source='原丙', target='标准甲'),
            dict(id='b', source='原甲', target='更新后'),
        ])

    def test_rank_only_updates_are_counted(self):
        data = self.changed()
        data['battery_rules'].append(dict(data['battery_rules'][0], id='b2', generation=['B']))
        priorities = workbook_file('顺序.xlsx', '电池包规则', [
            ['编号', '优先级'], ['b2', 1], ['b1', 2],
        ])
        result = preview_rules_import(data, [priorities])
        self.assertEqual(result['issues'], [])
        self.assertEqual(result['summary'], {'added':0, 'updated':2, 'unchanged':0})
        self.assertEqual([r['id'] for r in result['data']['battery_rules']], ['b2', 'b1'])


    def test_publication_checks_sop_generation_identity(self):
        before = self.store.get()
        for groups in REJECTED_GROUPS:
            with self.subTest(groups=groups):
                data = copy.deepcopy(before['draft']['data'])
                data['merge_groups'] = [
                    {'id': str(i), 'name': name, 'members': members}
                    for i, (name, members) in enumerate(groups.items())
                ]
                preview = self.store.preview(data, 0)
                self.assertTrue(preview['errors'])
                with self.assertRaises(ValueError):
                    self.store.publish(data, 0, 'tester')
                self.assertEqual(self.path.read_bytes(), SOURCE)
                self.assertEqual(self.store.get()['published'], before['published'])

    def test_rename_model_and_reference_counts_in_rules(self):
        data = self.changed()
        data['gen_names'] = [{'id': 'g1', 'source': '原名', 'target': 'A'}]
        data['merge_groups'] = [{'id': 'm1', 'name': '组', 'members': ['A', 'B']}]
        data['battery_rules'].append({'id': 'b2', 'generation': ['A', 'C'], 'version': [], 'sku': [], 'capacity': '70度'})
        data['option_prices'][0]['generation'] = 'A'
        self.store.save(data, 0, '编辑')
        self.store.publish(data, 1, '发布')

        refs = find_model_in_rules(data, 'A')
        self.assertEqual(refs, {'gen_names': 1, 'merge_groups': 1, 'battery_rules': 2, 'option_prices': 1})
        self.assertEqual(self.store.model_reference_count('A'), 5)

        updated, count = rename_model_in_rules(data, 'A', 'B')
        self.assertEqual(count, 5)
        self.assertEqual(updated['merge_groups'][0]['members'], ['B'])
        self.assertEqual(updated['gen_names'][0]['target'], 'B')
        self.assertEqual(updated['option_prices'][0]['generation'], 'B')

        moved = self.store.rename_model_draft('A', 'A改款', '管理员')
        self.assertEqual(moved, 5)
        # Draft is updated, published snapshot waits for explicit rule publish.
        self.assertEqual(self.store.get()['draft']['data']['option_prices'][0]['generation'], 'A改款')
        self.assertEqual(self.store.get()['published']['data']['option_prices'][0]['generation'], 'A')
        self.assertEqual(self.store.rename_model_draft('A', 'A改款', '管理员'), 0)


if __name__=='__main__':unittest.main()
