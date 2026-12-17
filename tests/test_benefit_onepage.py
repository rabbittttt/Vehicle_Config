from datetime import date
from io import BytesIO
import unittest

from openpyxl import Workbook

from benefit_onepage import filename_period_key, parse_onepage


class OnepageTests(unittest.TestCase):
    def workbook(self):
        book = Workbook()
        sheet = book.active
        sheet.title = '权益'
        for row in [
            ['品牌', None, '问界', None, '智界'],
            ['车型', None, 'M9', None, 'R7'],
            ['代际名', None, 'M9 2026款', None, 'R7 2027款'],
            ['主激光雷达', None, 'D5M', 'D3P', None],
            ['版本', None, 'ALL', 'Max', '全部版本'],
            ['活动周期', None, '2026年12月1日00时—2027年1月4日24时'],
            ['明补\n（VMALL）\n下单即体现', '选配金', '权益甲\n含适用条件', None, '/'],
            [None, '尾款减免', 0, None, '无额外条件'],
            ['暗补\n(HIMA助手)', '现车优惠（库存车）', '/', '权益乙'],
            ['其他权益（不在订单里体现）', '金融权益', '权益丙'],
        ]:
            sheet.append(row)
        for area in ('C1:D1', 'C2:D2', 'C3:D3', 'C6:E6', 'A7:A8', 'C7:D7', 'C10:E10'):
            sheet.merge_cells(area)
        return book, sheet

    def parse(self, book, filename='样例权益一页纸.xlsx', reference_date=date(2030, 4, 30)):
        data = BytesIO()
        book.save(data)
        book.close()
        return parse_onepage(data.getvalue(), filename=filename, reference_date=reference_date)

    def test_only_first_sheet_even_when_another_is_active(self):
        book, sheet = self.workbook()
        archive = book.copy_worksheet(sheet)
        archive.title = '历史权益'
        archive['C7'] = '上期内容'
        book.active = archive
        rows = self.parse(book)
        self.assertEqual(len(rows), 8)
        self.assertEqual({r['details'] for r in rows if r['item'] == '选配金'}, {'权益甲\n含适用条件'})

    def test_no_fallback_to_later_sheet(self):
        book, _ = self.workbook()
        book.create_sheet('说明', 0)['A1'] = '工作簿说明'
        with self.assertRaisesRegex(ValueError, '第一张工作表.*没有可导入的权益'):
            self.parse(book)

    def test_offset_table_with_merged_headers_and_hidden_margin(self):
        book = Workbook()
        sheet = book.active
        sheet.title = '权益一页纸'
        sheet.column_dimensions['A'].hidden = True
        sheet.append(['排版备注'])
        for label, value in [('品牌', '测试品牌'), ('车型', '示例'), ('代际名', '示例 2026款'),
                             ('主激光雷达', 'D5M'), ('版本', 'All'), ('下单入口', '入口'), ('活动周期', None)]:
            sheet.append([None, label, None, value])
            sheet.merge_cells(f'B{sheet.max_row}:C{sheet.max_row}')
        sheet.append([None, '明补\n（VMALL）\n下单即体现', '选配金', '权益甲'])
        sheet.append([None, None, '尾款减免', '权益乙'])
        sheet.append([None, None, 'ADS标准补贴', '/'])
        sheet.append([None, None, '随车精品/积分', None])
        sheet.append([None, None, '专项活动', '权益活动'])
        sheet.merge_cells('B9:B13')
        sheet.append([None, '暗补\n（HIMA助手）\n（勾选后生效）', '专项补贴', '权益丙'])
        sheet.append([None, '其他权益\n（不在订单里体现）', '金融权益', '权益丁'])
        rows = self.parse(book, '【权益一页纸】测试12月周期（12.1-1.4）2C权益部署-11.30.xlsx', date(2026, 11, 30))
        self.assertEqual([(r['category'], r['item'], r['details']) for r in rows], [
            ('明补', '选配金', '权益甲'), ('明补', '尾款减免', '权益乙'),
            ('明补', '专项活动', '权益活动'), ('暗补', '专项补贴', '权益丙'), ('其他权益', '金融权益', '权益丁')])
        self.assertEqual({(r['model'], r['version'], r['start'], r['end']) for r in rows},
                         {('测试品牌 示例 2026款', 'D5M', '2026-12-01', '2027-01-04')})

    def test_layout_normalizes_only_labels_and_keeps_actual_error_coordinates(self):
        book, sheet = self.workbook()
        sheet['A3'] = '代\u200b际名'
        sheet['A7'] = '明补_x000D_\n（VMALL）'
        sheet['C7'] = '条件\u200b甲'
        self.assertIn('条件\u200b甲', {r['details'] for r in self.parse(book)})
        book = Workbook()
        sheet = book.active
        sheet['D4'], sheet['F4'] = '代际名', '示例'
        sheet['D9'], sheet['F9'] = '明补', '测试内容'
        with self.assertRaisesRegex(ValueError, 'E9 缺少权益项目'):
            self.parse(book, '权益一页纸 12.1-1.4.xlsx')

    def test_model_scopes_categories_and_merged_content(self):
        book, _ = self.workbook()
        rows = self.parse(book)
        self.assertEqual(len(rows), 8)
        self.assertEqual({r['category'] for r in rows}, {'明补','暗补','其他权益'})
        self.assertEqual({(r['start'],r['end']) for r in rows}, {('2026-12-01','2027-01-04')})
        selected = [r for r in rows if r['item'] == '选配金']
        self.assertEqual({r['version'] for r in selected}, {'D5M','D3P · Max'})
        self.assertEqual({r['model'] for r in selected}, {'问界 M9 2026款'})
        self.assertEqual({r['details'] for r in selected}, {'权益甲\n含适用条件'})
        self.assertEqual([r['details'] for r in rows if r['version']=='D5M' and r['item']=='尾款减免'], ['0'])
        self.assertEqual({r['version'] for r in rows if r['model'] == '智界 R7 2027款'}, {''})

    def test_combined_series_preserves_generation_spelling(self):
        for series, generation in [
            ('V680&V800', 'V800/V680 2026款'),
            ('尊界 V800/V680', '尊界 V680&V800 2026款'),
            ('Ｖ８００ ／ Ｖ６８０', 'V680＆V800 2026款'),
        ]:
            with self.subTest(series=series, generation=generation):
                book, sheet = self.workbook()
                sheet['C1'], sheet['C2'], sheet['C3'] = '尊界', series, generation
                models = {r['model'] for r in self.parse(book) if r['item'] == '选配金'}
                self.assertEqual(models, {'尊界 ' + generation.removeprefix('尊界 ')})

    def test_refined_generation_and_version_in_either_header(self):
        name='M9 Ultimate 2026款'
        for radar, trim in [(name,'Max/Max+/Ultra'), ('Max/Max+/Ultra','问界 '+name)]:
            with self.subTest(radar=radar):
                book,sheet = self.workbook()
                sheet['C4'],sheet['C5'] = radar,trim
                rows = [r for r in self.parse(book) if r['details']=='权益甲\n含适用条件']
                refined, = [r for r in rows if 'baseModel' in r]
                self.assertEqual(refined['model'],'问界 '+name)
                self.assertEqual(refined['baseModel'],'问界 M9 2026款')
                self.assertEqual(refined['version'],'Max/Max+/Ultra')
        book,sheet = self.workbook()
        sheet['C4'],sheet['C5']='问界 M9 2026款','All'
        self.assertTrue(any(r['model']=='问界 M9 2026款' and r['version']=='' and 'baseModel' not in r
                            for r in self.parse(book)))

    def test_short_year_first_and_multiple_lower_generations(self):
        for radar,trim,model,version in [
            ('Ultimate 2026款','D3P','问界 M9 Ultimate 2026款','D3P'),
            ('M9 Ultimate 2026款\nD5M','All','问界 M9 Ultimate 2026款','D5M'),
            ('D3P','M9 Ultimate 2026款 · Max/Max+/Ultra','问界 M9 Ultimate 2026款','D3P · Max/Max+/Ultra'),
            ('M9\nUltra\n2026款','Max','问界 M9 Ultra 2026款','Max'),
            ('D5M','2026款 M9 Ultimate','问界 2026款 M9 Ultimate','D5M'),
            ('M9 Ultimate','Max/Max+/Ultra','问界 M9 Ultimate','Max/Max+/Ultra'),
            ('M9 Ultimate 2026款','M9 Ultimate 2026款 先行者',
             '问界 M9 Ultimate 2026款 / 问界 M9 Ultimate 2026款 先行者',''),
        ]:
            with self.subTest(radar=radar,trim=trim):
                book,sheet=self.workbook()
                sheet['C4'],sheet['C5']=radar,trim
                first, = [r for r in self.parse(book) if r['item']=='选配金' and 'baseModel' in r]
                self.assertEqual((first['model'],first['version'],first['baseModel']),
                                 (model,version,'问界 M9 2026款'))

    def test_different_combined_series_are_not_folded(self):
        for generation in ['V800/V780 2026款', 'V800 2026款', '问界 V800/V680 2026款']:
            with self.subTest(generation=generation):
                book, sheet = self.workbook()
                sheet['C1'], sheet['C2'], sheet['C3'] = '尊界', 'V680&V800', generation
                models = {r['model'] for r in self.parse(book) if r['item'] == '选配金'}
                self.assertEqual(models, {'尊界 V680&V800 ' + generation})

    def test_date_precedence_and_filename_fallback(self):
        book, sheet = self.workbook()
        sheet.unmerge_cells('C6:E6')
        rows = self.parse(book, '样例 权益一页纸12.1-1.4 修订2.xlsx', date(2030, 1, 1))
        self.assertEqual({(r['start'],r['end']) for r in rows}, {('2026-12-01','2027-01-04')})
        book, sheet = self.workbook()
        sheet['C6'] = None
        rows = self.parse(book, '样例 权益一页纸12.1-1.4 修订2.xlsx', date(2027, 1, 1))
        self.assertEqual({(r['start'],r['end']) for r in rows}, {('2026-12-01','2027-01-04')})
        book, sheet = self.workbook()
        sheet.unmerge_cells('C6:E6')
        sheet['D6'] = '2027-03-01 至 2027-04-03'
        rows = self.parse(book, '样例权益一页纸12.1-1.4.xlsx')
        self.assertEqual({(r['start'],r['end']) for r in rows if r['version']=='D3P · Max'},
                         {('2027-03-01','2027-04-03')})
        self.assertEqual(filename_period_key('权益一页纸12.1-1.4修订1.xlsx'),
                         filename_period_key('新版权益一页纸 12月01日 至 1月04日.xlsx'))

    def test_filename_year_determines_yearless_cell_when_copying_archive(self):
        book, sheet = self.workbook()
        sheet.unmerge_cells('C6:E6')
        sheet['C6'] = '12月1日-1月4日'
        sheet['D6'] = '2023年12月1日 至 2024年1月4日'
        rows = self.parse(book, '权益一页纸 2024.12.1-2025.1.4.xlsx', date(2026,12,3))
        self.assertEqual({(r['start'], r['end']) for r in rows if r['version'] != 'D3P · Max'},
                         {('2024-12-01','2025-01-04')})
        self.assertEqual({(r['start'], r['end']) for r in rows if r['version'] == 'D3P · Max'},
                         {('2023-12-01','2024-01-04')})

    def test_duplicate_identity_and_invalid_period(self):
        book, sheet = self.workbook()
        sheet['D4'], sheet['D5'] = 'D5M', 'ALL'
        sheet['D8'] = '同一适用条件下的不同内容'
        with self.assertRaisesRegex(ValueError, 'C8.*D8.*冲突'):
            self.parse(book)
        book, sheet = self.workbook()
        sheet['C6'] = '2026年2月30日—2026年3月2日'
        with self.assertRaisesRegex(ValueError, '活动周期日期无效'):
            self.parse(book, '权益一页纸12.1-1.4.xlsx')

    def test_no_undated_or_empty_import(self):
        book, sheet = self.workbook()
        sheet['C6'] = None
        with self.assertRaisesRegex(ValueError, '缺少有效的活动周期'):
            self.parse(book)
        book, sheet = self.workbook()
        for row in sheet.iter_rows(min_row=7, min_col=3):
            for cell in row:
                if cell.value is not None:
                    cell.value = '/'
        with self.assertRaisesRegex(ValueError, '没有可导入的权益'):
            self.parse(book)
