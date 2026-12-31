"""Read the first sheet of a brand's monthly demand forecast, never the order table."""
import base64
import io
import re
import unicodedata
import zipfile
from datetime import date
from xml.etree.ElementTree import ParseError

from openpyxl.utils import get_column_letter

from xlsx_input import WorkbookBatch, open_workbook_pair


def _text(value):
    return ''.join(unicodedata.normalize('NFKC', str(value or '')).split())


def _month(value):
    if isinstance(value, date):
        return value.year, value.month
    match = re.fullmatch(r'(?:(20\d\d|\d\d)[年./-])?(0?[1-9]|1[012])月?', _text(value))
    if not match:
        return None
    year, month = match.groups()
    return (2000 + int(year) % 100 if year else None), int(month)


def _columns(header, start, current):
    labels = [(i, parsed) for i, cell in enumerate(header) if i > start
              and (parsed := _month(cell.value))]
    anchor = next((i for i, (_, (y, _)) in enumerate(labels) if y), None)
    if anchor is None:
        raise ValueError('要货预测表头缺少年份，请至少标明一个月份的年份')
    year, previous = labels[anchor][1]
    dates = {}
    for i, (_, month) in reversed(labels[:anchor]):
        year -= month >= previous
        dates[i] = f'{year:04}-{month:02}'
        previous = month
    last = ''
    for i, (explicit, month) in labels[anchor:]:
        year = explicit or year + (month < previous)
        key = f'{year:04}-{month:02}'
        if key <= last and key >= current:
            raise ValueError(f'要货预测 {get_column_letter(i+1)} 列月份重复或倒序')
        dates[i] = last = key
        previous = month
    return {i: key for i, key in sorted(dates.items()) if key >= current}


def _quantity(cell, cached, address):
    value = cached.value
    if cached.data_type == 'e' or (cell.data_type == 'f' and value is None):
        raise ValueError(f'要货预测 {address} 缺少有效结果，请在 Excel 重算并保存')
    if value is None or isinstance(value, str) and not value.strip():
        return None
    if isinstance(value, str) and re.fullmatch(r'(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)', value.strip()):
        value = int(value.strip().replace(',', ''))
    if type(value) not in (int, float) or not 0 <= value <= 10**12 or int(value) != value:
        raise ValueError(f'要货预测 {address} 须为非负整数')
    return int(value)


def _extract(rows, current):
    has_orders = False
    for header, _ in rows:
        labels = [_text(c.value) for c in header]
        marker = next((i for i, label in enumerate(labels) if label.startswith('要货预测')), None)
        if marker is None:
            if '车型' in labels and any(label.startswith('净大定') for label in labels):
                has_orders = True
            continue
        if '车型' not in labels:
            raise ValueError('要货预测表头缺少车型列')
        model_col = labels.index('车型')
        columns = _columns(header, model_col, current)
        break
    else:
        if has_orders:
            raise ValueError('首张工作表只找到净大定，未找到要货预测')
        return None
    result, brand = [], ''
    for cells, cached in rows:
        if len(cells) <= model_col:
            continue
        label = _text(cached[marker].value) if marker < len(cached) else ''
        model = str(cached[model_col].value or '').strip()
        if any(x in ('合计', '总计', '小计', '车型') or x.endswith('合计') for x in (label, _text(model))):
            break
        brand = label or brand
        values = {}
        for index, month in columns.items():
            if index >= len(cells) or cells[index].value is None:
                continue
            qty = _quantity(cells[index], cached[index], cells[index].coordinate)
            if qty is not None:
                values[month] = qty
        if values:
            if not model or not brand:
                raise ValueError(f'要货预测「{model}」缺少品牌或车型')
            result.append(dict(brand=brand, model=model, values=values))
    if not result:
        raise ValueError(f'首张工作表的要货预测中没有 {current} 及以后的有效数量')
    return result


def inspect(content, current):
    if not isinstance(content, str) or len(content) > 16 * 1024 * 1024:
        raise ValueError('请选择不超过 12 MB 的要货计划表')
    try:
        raw = base64.b64decode(content, validate=True)
        with zipfile.ZipFile(io.BytesIO(raw)) as archive:
            items = archive.infolist()
            if len(items) > 2000 or sum(i.file_size for i in items) > 96 * 1024 * 1024:
                raise ValueError('要货计划工作簿过大')
            for item in items:
                if item.flag_bits & 1 or item.file_size > 32 * 1024 * 1024:
                    raise ValueError('工作簿已加密或内部文件过大')
                if item.filename.lower().endswith(('.xml', '.rels')):
                    xml = archive.read(item).upper()
                    if b'<!DOCTYPE' in xml or b'<!ENTITY' in xml:
                        raise ValueError('工作簿包含不支持的 XML 内容')
        book, cached = open_workbook_pair(raw, lambda names: names[:1])
        try:
            rows = WorkbookBatch([{}]).worksheet_value_rows(
                book.worksheets[0], cached.worksheets[0], 15000, 256, 1_500_000)
            try:
                return _extract(rows, current)
            finally:
                rows.close()
        finally:
            cached.close()
            book.close()
    except (zipfile.BadZipFile, ParseError, IndexError, KeyError, OSError) as exc:
        raise ValueError('无法读取首张工作表，请核对 Excel 文件') from exc
