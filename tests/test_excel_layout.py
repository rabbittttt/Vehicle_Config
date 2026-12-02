from contextlib import closing
from io import BytesIO
from unittest import TestCase

from openpyxl import load_workbook

from profile_excel import category_workbook
from rules_excel import FIELDS, rules_excel
from stage_workbook import DAILY, SUMMARY, apply_edits, empty_workbook, export_workbook, module_template


class ExcelLayoutTests(TestCase):
    def test_blank_templates_match_populated_exports(self):
        data = apply_edits(empty_workbook(), [
            dict(sheet=SUMMARY, row=2, col=1, value='车型甲'),
            dict(sheet=SUMMARY, row=2, col=9, value='2026-01-02'),
            dict(sheet=DAILY, model='车型甲', secondary='', date='2026-01-01', value=7),
            dict(sheet=DAILY, model='车型甲', secondary='', date='2026-04-01', value=0),
        ])
        profiles = {'rivals': [['车型甲', '竞品乙']], 'benefits': [['车型甲', '', '', '', '权益', 'id']]}
        rules = {table: [] for table in FIELDS}
        rules['gen_names'] = [dict(id='1', source='车型甲', target='甲')]
        pairs = [
            (category_workbook(data, profiles, [], True), category_workbook(data, profiles, [])),
            (module_template('reporting', data), export_workbook(data, {'scope': 'reporting'})),
            (rules_excel(rules, True), rules_excel(rules)),
        ]
        for template, export in pairs:
            with closing(load_workbook(BytesIO(template))) as blank, closing(load_workbook(BytesIO(export))) as filled:
                self.assertEqual(blank.sheetnames, filled.sheetnames)
                for sheet in blank:
                    other = filled[sheet.title]
                    with self.subTest(sheet=sheet.title):
                        self.assertEqual(sheet.max_row, 1)
                        self.assertEqual(sheet.freeze_panes, other.freeze_panes)
                        self.assertEqual(list(sheet.values)[0], next(other.values))
                        def column_formats(ws):
                            return [(key, col.width, col.hidden, col.number_format)
                                    for key, col in ws.column_dimensions.items()]
                        self.assertEqual(column_formats(sheet), column_formats(other))
                        for cell in (*sheet[1], *other[1]):
                            self.assertEqual(cell.fill.fgColor.rgb, 'FF2859F5')
                            self.assertEqual(cell.font.color.rgb, 'FFFFFFFF')
                            self.assertTrue(cell.font.bold)
                if '小订进度' in blank:
                    headers = next(blank['小订进度'].values)
                    self.assertIn('D90', headers)
                    self.assertIn('只读日期 2026-01-01', headers)
