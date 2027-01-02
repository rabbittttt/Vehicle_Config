import base64
from io import BytesIO
import unittest
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from openpyxl import Workbook

from demand_forecast import inspect


def forecast(brand='享界', model='S9T 26款', amount=12):
    book = Workbook()
    sheet = book.active
    sheet.title = brand
    header = ['净大定\n2C+2B', '车型', '25年12月', '26年1月', '11月', '12月',
              '27年1月', '2月', '26年合计', '说明']
    sheet.append(header)
    sheet.append([brand, model, 999, 999, 999, 999, 999, 999])
    sheet.append([])
    sheet.append(['要货预测\n历史部分：2C+2B\n未来部分：2C', *header[1:]])
    sheet.append([brand, model, '=1/0', -1, '历史', amount, 0, None, 987, '说明'])
    sheet.append([None, 'S9 老款', None, None, None, None, 20, 11])
    sheet.merge_cells('A5:A6')
    sheet.append([None, '合计', None, None, None, 999])
    sheet.append([None, '其他', None, None, None, 999])
    book.create_sheet('要货计划').append(['要货预测', '车型', '错误'])
    stream = BytesIO()
    book.save(stream)
    book.close()
    return base64.b64encode(stream.getvalue()).decode()


class ForecastTests(unittest.TestCase):
    def test_first_sheet_forecast_only(self):
        self.assertEqual(inspect(forecast(), '2026-12'), [
            dict(brand='享界', model='S9T 26款', values={'2026-12': 12, '2027-01': 0}),
            dict(brand='享界', model='S9 老款', values={'2027-01': 20, '2027-02': 11})])
        self.assertEqual(inspect(forecast(), '2027-02')[0]['values'], {'2027-02': 11})
        with self.assertRaisesRegex(ValueError, '没有'):
            inspect(forecast(), '2027-03')

    def test_bad_quantity_and_cache(self):
        for amount in (-1, 0.5, '=2+2', '#DIV/0!'):
            with self.assertRaisesRegex(ValueError, 'F5'):
                inspect(forecast(amount=amount), '2026-12')
        source = BytesIO(base64.b64decode(forecast(amount='=2+2')))
        result = BytesIO()
        with ZipFile(source) as src, ZipFile(result, 'w') as dst:
            for key in src.namelist():
                data = src.read(key)
                if key == 'xl/worksheets/sheet1.xml':
                    root = ET.fromstring(data)
                    cell = root.find(".//{*}c[@r='F5']")
                    self.assertEqual(cell.findtext('{*}f'), '2+2')
                    value = cell.find('{*}v')
                    if value is None:
                        value = ET.SubElement(cell, cell.tag[:-1] + 'v')
                    value.text = '4'
                    data = ET.tostring(root, encoding='utf-8')
                dst.writestr(key, data)
        rows = inspect(base64.b64encode(result.getvalue()).decode(), '2026-12')
        self.assertEqual(rows[0]['values']['2026-12'], 4)

    def test_template_fallback(self):
        from demand_refresh import prepare
        data = prepare({'edits': [dict(brand='享界', model='S9T 2026款', quantity=2, month='2026-12')]})
        self.assertIsNone(inspect(data['content'], '2026-12'))
