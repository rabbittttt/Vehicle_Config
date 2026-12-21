from contextlib import closing
from io import BytesIO
from unittest import TestCase

from openpyxl import load_workbook

from profile_excel import category_workbook
from rules_excel import FIELDS, rules_excel
from stage_workbook import (DAILY, SUMMARY, apply_edits, empty_workbook, module_template)
from tests.workbook_fixture import export_workbook


class ExcelLayoutTests(TestCase):
    def test_templates_follow_web_order_and_contain_only_inputs(self):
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
        expected = {
            '车型与日程': ('代际名','二级代际名','产品档位','价格档位','能源类型','发布类型','留资日期','小订发布时段','小订开始日期','盲订开始日期','配置公开日期','小订结束日期','小订延期至','首销发布时段','开始大定日期','首销结束日期','首销延期至'),
            '竞品车型': ('车系','竞品车型'),
            '渠道门店数': ('品牌','渠道','生效日期','门店数'),
            '购车权益': ('适用车型','权益分类','权益项目','权益内容','适用版本','生效日期','结束日期'),
            '营销事件': ('事件时间','事件名称','相关车型'),
            '阶段汇总': ('代际名','二级代际名','首销期留存大定','首销期锁单'),
            '代际显示名称': ('原名称','标准名称'), '代际合并': ('名称','源代际'),
            '电池包规则': ('代际关键词','动力及版本关键词','SKU 关键词','电池容量'),
            '选配名称合并': ('原名称','标准名称'),
            '选配金': ('代际','选配分类','名称','金额','默认选配','版本包含','版本精确','座位类型'),
        }
        for template, export in pairs:
            with closing(load_workbook(BytesIO(template))) as blank, closing(load_workbook(BytesIO(export))) as filled:
                self.assertEqual(blank.sheetnames, filled.sheetnames)
                for sheet in blank:
                    with self.subTest(sheet=sheet.title):
                        self.assertEqual(sheet.max_row, 1)
                        self.assertEqual(sheet.freeze_panes, filled[sheet.title].freeze_panes)
                        headers = next(sheet.values)
                        if sheet.title in expected:
                            self.assertEqual(headers,expected[sheet.title])
                        else:
                            self.assertEqual(headers[:2],('代际名','二级代际名'))
                            self.assertEqual(headers[2:],tuple(sorted(headers[2:],key=lambda day:int(day[1:]))))
                            self.assertTrue(all(day.startswith('D') for day in headers[2:]))
                        self.assertFalse(any(col.hidden for col in sheet.column_dimensions.values()))
                        if sheet.title == '车型与日程':
                            self.assertEqual(sheet.column_dimensions['D'].number_format, '@')
                            self.assertEqual(filled[sheet.title].column_dimensions['O'].number_format, '@')
                        for cell in sheet[1]:
                            self.assertEqual(cell.fill.fgColor.rgb, 'FF2859F5')
                            self.assertEqual(cell.font.color.rgb, 'FFFFFFFF')
                            self.assertTrue(cell.font.bold)
                if '小订进度' in blank:
                    self.assertIn('D90', next(blank['小订进度'].values))
                    for sheet in blank:
                        self.assertEqual(next(sheet.values), next(filled[sheet.title].values))
                if '购车权益' in blank:
                    self.assertIn('B2', blank['购车权益'].data_validations.dataValidation[0])
