from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook

from order_analysis_source import load_order_facts


def setUpModule():
    # These fixtures create workbooks only. Keep the application default independent.
    from unittest import enterModuleContext
    from unittest.mock import patch
    enterModuleContext(patch.dict("os.environ", ORDER_SOURCE_MODE="excel"))


class MixLayoutTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)

    def write_report(self, kind, rows):
        book = Workbook()
        sheet = book.active
        sheet.title = '测试车型 by天'
        for row in rows:
            sheet.append(row)
        book.save(self.root / f'鸿蒙智行{kind}选配比例分析.xlsx')
        book.close()

    def result(self):
        facts, notes = load_order_facts(self.root, ['测试车型'])
        return facts.get('测试车型', {}), [note for note in notes if not note.startswith('未找到')]

    def test_header_words_are_optional_but_exact_quantity_is_required(self):
        for kind, label, metric in [('小订', '小订', 'small'), ('大定', '留存大定', 'net'),
                                    ('锁单', '交车锁单', 'lock')]:
            self.write_report(kind, [
                ['选配报表'],
                ['维度', '口径', '明细', date(2026, 10, 1), None, date(2026, 10, 2), '总计'],
                [label, '占比', '数量', 1, None, 1, 1],
                [None, '数量', '某版本', 70, None, 90, 160],
                [None, None, ' 数量 ', 0, 22, 6, 23],
            ])
            with self.subTest(kind=kind):
                days, notes = self.result()
                self.assertEqual(notes, [])
                self.assertEqual(set(days), {'2026-10-01', '2026-10-02'})
                self.assertEqual(days['2026-10-01'][metric]['value'], 0)
                self.assertEqual(days['2026-10-02'][metric]['value'], 6)
                self.assertIn('!F5', days['2026-10-02'][metric]['source'])

    def test_unnamed_descriptors_and_leading_empty_column(self):
        self.write_report('小订', [
            [None, None, None, None, date(2026, 10, 1), date(2026, 10, 2)],
            [None, '净小订', '数量', '数量', 100, 10],
            [None, '小订', '数量', '数量', None, 0],
        ])
        days, notes = self.result()
        self.assertEqual(notes, [])
        self.assertEqual(set(days), {'2026-10-02'})
        self.assertEqual(days['2026-10-02']['small']['value'], 0)

    def test_report_as_of_date_is_not_a_daily_column(self):
        self.write_report('小订', [
            ['报表生成日期', None, None, date(2026, 10, 3)],
            ['指标', '统计类型', '分类', '总计'],
            ['小订', '数量', '数量', 500],
        ])
        days, notes = self.result()
        self.assertEqual(days, {})
        self.assertIn('缺少可识别的日期列', notes[0])
