from datetime import date
from io import BytesIO
from pathlib import Path
import re
import tempfile
import unittest
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.utils.datetime import to_excel

from order_analysis_source import load_order_facts


def setUpModule():
    # These fixtures create workbooks only. Keep the application default independent.
    from unittest import enterModuleContext
    from unittest.mock import patch
    enterModuleContext(patch.dict("os.environ", ORDER_SOURCE_MODE="excel"))


class LaunchLayoutTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.directory = Path(temp.name)
        self.path = self.directory / '鸿蒙智行首销期订单节奏.xlsx'
        self.book = Workbook()
        self.addCleanup(self.book.close)
        self.book.remove(self.book.active)

    def sheet(self, rows, title='首发车型by天'):
        sheet = self.book.create_sheet(title)
        for row in rows:
            sheet.append(row)

    def read(self, starts=None):
        return load_order_facts(self.directory, ['首发车型'], launch_starts=starts)

    def test_truncated_dimension_and_date_strings_in_second_row_with_blank_corner(self):
        self.sheet([['首销日序', 'D1', 'D2', 'D3', 'D4', 'D5', '总计'],
                    [None, '26/9/1', '2026-09-02T12:34:56', '26年9月3日',
                     str(int(to_excel(date(2026, 9, 4)))), date(2026, 9, 5), date(2026, 9, 6)],
                    ['当日直接大定数量', 0, 1, 2, 3, 4, 10],
                    ['累计留存大定数量', 3, 4, 5, 6, 7, 99]])
        stream = BytesIO()
        self.book.save(stream)
        with ZipFile(stream) as source, ZipFile(self.path, 'w') as target:
            for info in source.infolist():
                data = source.read(info)
                if info.filename == 'xl/worksheets/sheet1.xml':
                    data = re.sub(rb'<dimension ref="[^"]+"', b'<dimension ref="A1:A1"', data)
                target.writestr(info, data)
        facts, _ = self.read()
        days = facts['首发车型']
        self.assertEqual([days[f'2026-09-{i:02d}']['direct']['value'] for i in range(1, 6)], [0, 1, 2, 3, 4])
        self.assertEqual(days['2026-09-05']['cumulative_net']['start'], '2026-09-01')
        self.assertNotIn('2026-09-06', days)

    def test_only_day_numbers_require_unique_schedule_and_match_by_label(self):
        self.sheet([['周期', 'D 1', '第3天', '总计'], ['当日大定数量', 6, 8, 14],
                    ['当日小订转大定数量', 0, 6, 6], ['累计交车锁单数量', 2, 12, 12]])
        self.book.save(self.path)
        facts, notes = self.read()
        self.assertFalse(facts)
        self.assertTrue(any('D1' in text for text in notes))
        facts, _ = self.read({'首发车型':'2025-12-31'})
        days = facts['首发车型']
        self.assertEqual(set(days), {'2025-12-31', '2026-01-02'})
        self.assertEqual(days['2025-12-31']['converted']['value'], 0)
        self.assertEqual(days['2026-01-02']['cumulative_lock']['start'], '2025-12-31')
        self.assertIn('维护的首销 D1', days['2026-01-02']['converted']['source'])

    def test_yearless_date_requires_agreement_and_bad_dates_are_not_replaced(self):
        ws = self.book.create_sheet('首发车型by天')
        ws.append(['周期', 'D1', 'D2'])
        ws.append(['日期', '12月31日', '1/1'])
        ws.append(['当日直接大定数量', 4, 0])
        starts = {'首发车型':'2025-12-31'}
        self.book.save(self.path)
        self.assertEqual(self.read(starts)[0]['首发车型']['2026-01-01']['direct']['value'], 0)
        ws['C2'] = '12/29'
        self.book.save(self.path)
        self.assertFalse(self.read(starts)[0])
        for bad in ('13/40', '#VALUE!'):
            ws['C2'] = bad
            self.book.save(self.path)
            self.assertEqual(set(self.read(starts)[0]['首发车型']), {'2025-12-31'})
        ws['B2'] = date(2024, 12, 31)
        self.book.save(self.path)
        self.assertEqual(set(self.read(starts)[0]['首发车型']), {'2024-12-31'})

    def test_undated_phases_do_not_share_a_maintained_d1(self):
        for title in ('首发车型by天', '首发车型by天第2期'):
            self.sheet([['周期', 'D1'], ['当日直接大定数量', 9]], title)
        self.book.save(self.path)
        self.assertFalse(self.read({'首发车型':'2026-01-01'})[0])

    def test_source_date_titles_precede_schedule_and_numeric_day_indices_are_not_dates(self):
        starts = {'首发车型':'2026-08-01'}
        self.sheet([['首销日序', 'D1', 'D2'],
                    ['订单时间', to_excel(date(2026, 9, 1)), to_excel(date(2026, 9, 2))],
                    ['当日直接大定数量', 8, 0]])
        sheet = self.book.active
        for label in ('日期时间', '订单时间', '订单发生日期'):
            sheet['A2'] = label
            self.book.save(self.path)
            facts, _ = self.read(starts)
            self.assertEqual(facts['首发车型']['2026-09-01']['direct']['value'], 8)
            self.assertNotIn(starts['首发车型'], facts['首发车型'])
        for typ in (str, int):
            sheet['B2'], sheet['C2'] = typ(1), typ(2)
            self.book.save(self.path)
            self.assertFalse(self.read(starts)[0])
        sheet['A2'], sheet['B2'], sheet['C2'] = '经营日期', '26/9/1', '26/9/2'
        self.book.save(self.path)
        self.assertEqual(self.read(starts)[0]['首发车型']['2026-09-01']['direct']['value'], 8)
        sheet['A2'], sheet['B2'], sheet['C2'] = '当日大定数量', '46100.0', '46101.0'
        self.book.save(self.path)
        self.assertEqual(self.read(starts)[0]['首发车型']['2026-08-01']['direct']['value'], 8)
