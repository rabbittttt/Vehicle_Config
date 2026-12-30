import tempfile
import unittest
from contextlib import contextmanager
from datetime import date
from io import BytesIO
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904, to_excel

from order_analysis_source import load_order_facts


def setUpModule():
    # These fixtures create workbooks only. Keep the application default independent.
    from unittest import enterModuleContext
    from unittest.mock import patch
    enterModuleContext(patch.dict("os.environ", ORDER_SOURCE_MODE="excel"))


class OrderAnalysisSourceTests(unittest.TestCase):
    model = '问界 M9 2026款'
    edition = '问界 M9 Ultimate 2026款'
    first = date(2026, 8, 1)
    second = date(2026, 8, 2)

    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.directory = Path(tmp.name)

    @contextmanager
    def book(self, report):
        book = Workbook()
        book.remove(book.active)
        try:
            yield book
            book.save(self.directory / f'鸿蒙智行{report}.xlsx')
        finally:
            book.close()

    def sheet(self, book, title, *rows):
        sheet = book.create_sheet(title)
        for row in rows:
            sheet.append(row)

    def test_priority_edition_periods_and_source_cells(self):
        header = ['指标', '统计类型', '分类', self.first, self.second]
        with self.book('小订选配比例分析') as book:
            self.sheet(book, self.model + 'by天', header, ['净小订', '数量', '数量', 50, 60],
                       ['小订', '数量', '数量', 0, None])
            self.sheet(book, self.model + 'by天图表', header, ['小订', '数量', '数量', 60, 70])
        with self.book('大定选配比例分析') as book:
            self.sheet(book, self.model + 'by天', header, ['大定', '数量', '数量', 99, 99],
                       ['留存大定', '数量', '数量', 20, 30])
        with self.book('锁单选配比例分析') as book:
            self.sheet(book, self.model + 'by天', header, ['已交付', '数量', '数量', 80, 80],
                       ['交车锁单', '数量', '数量', 6, 7])
        with self.book('首销期订单节奏') as book:
            book.epoch = CALENDAR_MAC_1904
            for phase, day, value in ((1, self.first, 1), (2, self.second, 2)):
                self.sheet(book, self.model.replace(' ', '') + f'by天第{phase}期',
                           ['周期', 'D1'], ['时间', to_excel(day, book.epoch)], ['当日小订转大定数量', value],
                           ['当日直接大定数量', 9], ['当日净大定数量', 0 if phase == 1 else None],
                           ['累计交车锁单数量', 123], ['当日交车锁单数量', 0 if phase == 1 else None])
            self.sheet(book, self.edition + 'by天', ['时间', self.first], ['当日直接大定数量', 99])
        with self.book('小订退订分析') as book:
            self.sheet(book, self.model + '_小订分时退订', ['小订日期', '小订小时', '小订数'],
                       [self.first, 20, 15], [self.second, 15, 10], [self.second, '16:00', 5])
            self.sheet(book, self.model + '_日度退订', ['日度退订'],
                       ['取消日期', '当日小订退', '累计小订退', '当日退订数', '整体 - 小订退 %'],
                       [self.first, 4, 10, 99, 0.1], [self.second, 0, 10, 109, 0.2])

        facts, notes = load_order_facts(self.directory, [self.model, self.edition])
        self.assertEqual(notes, [])
        first, second = (facts[self.model][day.isoformat()] for day in (self.first, self.second))
        self.assertEqual({k: v['value'] for k, v in first.items()}, {
            'small': 0, 'net': 0, 'lock': 0, 'converted': 1, 'direct': 9,
            'small_cancel': 4, 'cumulative_cancel': 10, 'cumulative_lock': 123})
        self.assertEqual({k: v['value'] for k, v in second.items()}, {
            'small': 15, 'net': 30, 'lock': 7, 'converted': 2, 'direct': 9,
            'small_cancel': 0, 'cumulative_cancel': 10, 'cumulative_lock': 123})
        self.assertEqual(second['cumulative_lock']['start'], self.second.isoformat())
        self.assertTrue(second['small']['partial'])
        self.assertNotIn('partial', first['small'])
        self.assertIn('首销期订单节奏.xlsx', first['net']['source'])
        self.assertIn('by天第1期!B5', first['net']['source'])
        self.assertIn('小订选配比例分析.xlsx', first['small']['source'])
        self.assertIn('最晚采集 16 时', second['small']['source'])
        self.assertEqual({k: v['value'] for k, v in facts[self.edition][self.first.isoformat()].items()},
                         {'direct': 99})

    def test_year_parts_are_discovered_for_all_five_reports_without_a_main_file(self):
        for title,label in [('小订选配比例分析','小订'),('大定选配比例分析','留存大定'),('锁单选配比例分析','交车锁单')]:
            with self.book(title+'_2021-2025') as book:
                self.sheet(book,self.model+'by天',['指标','统计类型','分类',self.first],
                           [label,'数量','数量',0])
        with self.book('小订退订分析_2025') as book:
            self.sheet(book,self.model+'_日度退订',['取消日期','当日小订退'],[self.first,2])
        with self.book('首销订单节奏_2021-2025') as book:
            self.sheet(book,self.model+'by天',['时间',self.first],['当日直接大定数量',3])
        facts,notes = load_order_facts(self.directory,[self.model])
        self.assertEqual(notes,[])
        day = facts[self.model][self.first.isoformat()]
        self.assertEqual({k:v['value'] for k,v in day.items()},
                         {'small':0,'net':0,'lock':0,'small_cancel':2,'direct':3})
        self.assertIn('首销订单节奏_2021-2025.xlsx',day['direct']['source'])

    def test_archive_overlap_only_excludes_conflicting_metric_and_keeps_other_dates(self):
        for suffix,qty in [('',4),('_2021-2025',5),('_备份',99)]:
            with self.book('首销期订单节奏'+suffix) as book:
                self.sheet(book,self.model+'by天',['时间',self.first,self.second],['当日直接大定数量',qty,8 if suffix else None],
                           ['当日小订转大定数量',99 if suffix=='_备份' else 2,None])
        (self.directory/'鸿蒙智行首销期订单节奏_2022.xlsx').write_bytes(b'damaged')
        facts,notes = load_order_facts(self.directory,[self.model],reports={'launch'})
        first,second = (facts[self.model][day.isoformat()] for day in (self.first,self.second))
        self.assertEqual(set(first),{'converted'})
        self.assertEqual(first['converted']['value'],2)
        self.assertEqual(second['direct']['value'],8)
        self.assertTrue(any('1 项' in note and '冲突' in note for note in notes))
        self.assertTrue(any('_2022.xlsx' in note for note in notes))
        self.assertFalse(any('未找到' in note for note in notes))

    def test_conflicts_duplicates_invalid_hours_and_unknowns(self):
        with self.book('小订退订分析') as book:
            self.sheet(book, self.model + '_小订分时退订', ['小订日期', '小订小时', '小订数'],
                       [self.first, 18, 2], [self.first, 18, 2], [self.second, 24, 6])
        with self.book('首销期订单节奏') as book:
            for phase, quantity in ((1, 10), (2, 12)):
                self.sheet(book, self.model + f'by天第{phase}期',
                           ['时间', self.first, self.second], ['当日直接大定数量', quantity, -1],
                           ['当日小订转大定数量', 2, 0.5], ['当日交车锁单数量', False, '20%'])
        with self.book('销量数据汇总') as book:
            self.sheet(book, self.model + 'by天', ['时间', self.first], ['当日直接大定数量', 1000])
        facts, notes = load_order_facts(self.directory, [self.model])
        self.assertEqual(set(facts[self.model]), {self.first.isoformat()})
        self.assertEqual(set(facts[self.model][self.first.isoformat()]), {'converted'})
        self.assertTrue(any('冲突' in n for n in notes))
        self.assertTrue(any('2 天分时' in n for n in notes))
        self.assertTrue(any('未找到' in n for n in notes))

    def test_full_hourly_day_and_incomplete_snapshots_keep_distinct_dates(self):
        third = date(2026, 8, 3)
        with self.book('小订退订分析') as book:
            self.sheet(book, self.model + '_小订分时退订',
                       ['日期', '小订日期', '小订小时', '小订数', '小订数量'],
                       *[[third, self.first, hour, int(hour in (0, 23)), 99] for hour in range(24)],
                       [third, self.second, 12, 5, 99], [third, self.second, 23, 7, 99],
                       [self.first, third, 12, 3, 99])
            self.sheet(book, self.model + '_日度退订', ['日期', '取消日期', '当日小订退'],
                       [third, self.first, 8])
        facts, _ = load_order_facts(self.directory, [self.model])
        first = facts[self.model][self.first.isoformat()]
        self.assertEqual(first['small']['value'], 2)
        self.assertNotIn('partial', first['small'])
        self.assertEqual(first['small_cancel']['value'], 8)
        for day, count in ((self.second, 12), (third, 3)):
            partial = facts[self.model][day.isoformat()]['small']
            self.assertTrue(partial['partial'])
            self.assertEqual(partial['value'], count)

    def test_cumulative_requires_a_unique_d1_and_consistent_calendar_date(self):
        third = date(2026, 8, 3)
        with self.book('首销期订单节奏') as book:
            self.sheet(book, self.model + 'by天',
                       ['周期', 'D1', 'D2', 'D5'], ['时间', self.first, self.second, third],
                       ['累计留存大定数量', 10, 15, 19], ['累计交车锁单数量', 0, 8, 9])
            self.sheet(book, self.edition + 'by天',
                       ['周期', 'D2', 'D3'], ['时间', self.second, third], ['累计净大定数量', 11, 12])
        facts, _ = load_order_facts(self.directory, [self.model, self.edition])
        self.assertNotIn(self.edition, facts)
        self.assertNotIn(third.isoformat(), facts[self.model])
        second = facts[self.model][self.second.isoformat()]
        self.assertEqual(second['cumulative_net']['value'], 15)
        self.assertEqual(second['cumulative_lock']['value'], 8)
        self.assertEqual(second['cumulative_net']['start'], self.first.isoformat())

    def test_unreadable_sheet_keeps_other_models_and_reports_for_the_same_model(self):
        with self.book('小订退订分析') as book:
            self.sheet(book, self.model + '_日度退订', ['取消日期', '当日小订退'],
                       [self.first, 123], [self.second, 987654])
            self.sheet(book, self.model + '_小订分时退订', ['小订日期', '小订小时', '小订数'],
                       [self.first, 20, 0])
            self.sheet(book, self.edition + '_日度退订', ['取消日期', '当日小订退'],
                       [self.second, 0])
        path = self.directory/'鸿蒙智行小订退订分析.xlsx'
        with ZipFile(BytesIO(path.read_bytes())) as original, ZipFile(path, 'w') as target:
            for member in original.infolist():
                data = original.read(member)
                if member.filename == 'xl/worksheets/sheet1.xml':
                    self.assertIn(b'<v>987654</v>', data)
                    data = data.replace(b'<v>987654</v>', b'<v>invalid-number</v>')
                target.writestr(member, data)
        facts, notes = load_order_facts(self.directory, [self.model, self.edition])
        self.assertEqual(set(facts[self.model][self.first.isoformat()]), {'small'})
        self.assertEqual(facts[self.edition][self.second.isoformat()]['small_cancel']['value'], 0)
        self.assertTrue(any(self.model + '_日度退订' in note and '已跳过' in note for note in notes))

    def test_damaged_or_replaced_book_does_not_contribute_partial_facts(self):
        with self.book('首销期订单节奏') as book:
            self.sheet(book, self.model + 'by天', ['时间', self.first], ['当日直接大定数量', 7])
        (self.directory / '鸿蒙智行小订退订分析.xlsx').write_bytes(b'incomplete')
        path_stat = Path.stat
        def stat(path, *args, **kwargs):
            result = path_stat(path, *args, **kwargs)
            if path.name == '鸿蒙智行首销期订单节奏.xlsx':
                stat.reads += 1
                if stat.reads == 2:
                    from types import SimpleNamespace
                    return SimpleNamespace(st_size=result.st_size + 1, st_ino=result.st_ino,
                                           st_mtime_ns=result.st_mtime_ns)
            return result
        stat.reads = 0
        with patch.object(Path, 'stat', stat):
            facts, notes = load_order_facts(self.directory, [self.model])
        self.assertFalse(facts)
        self.assertTrue(any('读取期间已更新' in n for n in notes))
        self.assertTrue(any('无法读取鸿蒙智行小订退订分析' in n for n in notes))
