"""Read the model-by-benefit matrix in an 权益一页纸 workbook."""
from collections import defaultdict
from datetime import date
from itertools import groupby
import json
import re
import unicodedata
from xml.etree.ElementTree import iterparse

from openpyxl.utils import get_column_letter, range_boundaries

from xlsx_input import WorkbookBatch, open_workbook_pair


GROUPS = ('明补', '暗补', '其他权益')
HEADERS = {'品牌', '车型', '代际名', '主激光雷达', '版本', '活动周期'}
MAX_ROWS, MAX_COLS, MAX_CELLS = 1000, 1024, 1_000_000
EMPTY = {'', '/', '／', '—', '-'}


def _date_pattern(prefix):
    return (rf'(?:(?P<{prefix}y>\d{{4}})[年./-])?'
            rf'(?P<{prefix}m>\d{{1,2}})[月./-](?P<{prefix}d>\d{{1,2}})日?'
            r'(?:\s*\d{1,2}(?:[时点](?:\d{1,2}分?)?|:\d{2}(?::\d{2})?))?')


PERIOD = re.compile(r'(?<!\d)' + _date_pattern('s') + r'\s*(?:至|到|[-~—–－]+)\s*'
                    + _date_pattern('e') + r'(?!\d)')


def _match_period(text):
    matches = list(PERIOD.finditer(unicodedata.normalize('NFKC', text)))
    if len(matches) > 1:
        raise ValueError(f'包含多个活动周期：{text}')
    return matches[0] if matches else None


def filename_period_key(filename):
    """Ignore edition numbers and copy suffixes when dating yearless periods."""
    match = _match_period(filename)
    if not match:
        return ''
    return ':'.join(str(int(part)) if part else '' for part in match.groups())


def _period(text, reference_date):
    match = _match_period(text)
    if not match:
        return None
    sy, ey = (int(match[k]) if match[k] else None for k in ('sy', 'ey'))
    sm, sd, em, ed = (int(match[k]) for k in ('sm', 'sd', 'em', 'ed'))
    rollover = (em, ed) < (sm, sd)
    if sy or ey:
        years = [sy if sy else ey - rollover]
    else:
        years = range(reference_date.year - 1, reference_date.year + 2)
    choices = []
    for year in years:
        try:
            start, end = date(year, sm, sd), date(ey or year + rollover, em, ed)
        except ValueError:
            continue
        if start <= end:
            distance = max((start - reference_date).days, (reference_date - end).days, 0)
            choices.append((distance, start, end))
    if not choices:
        raise ValueError(f'活动周期日期无效：{text}')
    _, start, end = min(choices)
    return start.isoformat(), end.isoformat()


def _text(value):
    return '' if value is None else str(value).strip()


def _compact(text):
    return ''.join(text.split())


def _same_combined_series(series, generation):
    # Compare complete code lists, but keep the original generation spelling for review.
    def compact_key(value):
        return _compact(unicodedata.normalize('NFKC', value)).casefold()

    codes = re.split(r'[/&]', compact_key(series))
    if len(codes) < 2 or not all(re.fullmatch(r'[a-z]+[0-9]+[a-z]*', code) for code in codes):
        return False
    stem = re.sub(r'(?:19|20)[0-9]{2}年?款$', '', compact_key(generation))
    return sorted(codes) == sorted(re.split(r'[/&]', stem))


def _model(brand, series, generation):
    generation = ' '.join(generation.split())
    series = ' '.join(series.split())
    if not generation:
        raise ValueError('缺少代际名')
    if brand and generation.startswith(brand):
        generation = generation[len(brand):].strip()
    if brand and series.startswith(brand):
        series = series[len(brand):].strip()
    if (series and _compact(series).casefold() not in _compact(generation).casefold()
            and not _same_combined_series(series, generation)):
        generation = f'{series} {generation}'
    return ' '.join(filter(None, (brand, generation)))


_CODE = re.compile(r'(?:全新|焕新|新)?([a-z]+\d+|rx)', re.I)
_YEAR = re.compile(r'(?:19|20)\d{2}年?款')
_TRIM = re.compile(r'(?:d\d+[a-z]+|(?:max|pro|ultra)\+?(?:/(?:max|pro|ultra)\+?)*)', re.I)


def _heading_parts(value):
    """Separate explicit trims on their own line, without breaking a wrapped model name."""
    parts = re.split(r'[\r\n·|]+',value)
    if len(parts) > 1 and _YEAR.search(_compact(value)):
        trims = []
        while parts and _TRIM.fullmatch(_compact(parts[0])):
            trims.append(parts.pop(0))
        while parts and _TRIM.fullmatch(_compact(parts[-1])):
            trims.append(parts.pop())
        if trims:
            return [' '.join(parts), *trims]
    return [value]


def _header_scope(brand, series, generation, headings):
    """Classify each lower heading separately, retaining the parent for review."""
    def key(value):
        return _compact(unicodedata.normalize('NFKC',value)).casefold()

    base = _model(brand, series, generation) if generation not in EMPTY else ''
    series_code = _CODE.search(key(series or base))
    names, labels = {}, {}
    for part in headings:
        part = ' '.join(part.split())
        token = key(part)
        if part in EMPTY or token in {'all','全部','全系','全部版本',key(generation),key(base)}:
            continue
        # A radar code like D3P is a version constraint even when the trim reads All.
        stem = token.removeprefix(key(brand))
        year = _YEAR.search(stem)
        code = _CODE.match(_YEAR.sub('',stem))
        same_series = code and series_code and code[1] == series_code[1]
        if re.fullmatch(r'd\d+[a-z]+',stem):
            labels.setdefault(token,part)
            continue
        if code and (year or (same_series and stem != series_code[1])):
            name = _model(brand,'',part)
        elif year and not code and series_code:
            # The series may be merged above a shortened heading, e.g. Ultimate 2026款.
            name = _model(brand,series or series_code[1].upper(),part)
        else:
            labels.setdefault(token,part)
            continue
        if key(name) != key(base):
            names.setdefault(key(name),name)
    if not names and not base:
        raise ValueError('缺少代际名')
    model = ' / '.join(names.values()) or base
    # Keep different source names separate until the operator confirms the target.
    result = dict(model=model, version=' · '.join(labels.values()))
    if names:
        result['baseModel'] = base or _model(brand,'',series or model)
    return result


def _header_key(base, radar, trim):
    return json.dumps([base, radar, trim],ensure_ascii=False,separators=(',',':'))


def _column_scope(meta):
    headings = [meta.get(field,'') for field in ('主激光雷达','版本')]
    scope = _header_scope(meta.get('品牌',''), meta.get('车型',''), meta.get('代际名',''),
                          (part for heading in headings for part in _heading_parts(heading)))
    if any(headings):
        scope['headerKey'] = _header_key(scope.get('baseModel',scope['model']), *(' '.join(h.split()) for h in headings))
    return scope


def header_key(row, origin=None):
    """Reconstruct earlier one-page headings from the original labels, never the selected trims."""
    if row.get('headerKey'):
        return row['headerKey']
    if not row.get('sourceId',row['id']).startswith('onepage-'):
        return None
    source = row.get('sourceModel') or origin or row['model']
    raw = row.get('sourceVersion',row['version'])
    if not isinstance(raw,str):
        return None
    if row.get('baseModel'):
        return _header_key(row['baseModel'],source,raw)
    if not raw:
        return None
    left,sep,right = raw.partition(' · ')
    if not sep and not re.fullmatch(r'd\d+[a-z]+',left,re.I):
        left,right = '',left
    return _header_key(source,left,right)


def legacy_scope(row, origin=None):
    """Old imports joined both lower headings in the version field. Never edit the row on read."""
    if row.get('headerKey') or row.get('baseModel') or not row.get('sourceId',row['id']).startswith('onepage-'):
        return None
    raw = row.get('sourceVersion') or row['version']
    if not isinstance(raw,str) or not raw:
        return None
    base = row.get('sourceModel') or origin or row['model']
    code = _CODE.search(base)
    if not code:
        return None
    brand = base[:code.start()].strip()
    scope = _header_scope(brand,code[1],base,raw.split(' · '))
    if 'baseModel' in scope:
        scope['baseModel'] = base
        return scope
    return None


def _worksheet(sheet, cached, batch):
    """Keep formula caches and fill only cells covered by real Excel merges."""
    values = {}
    errors = set()
    for row, (cells, cached_cells) in enumerate(
            batch.worksheet_value_rows(sheet, cached, MAX_ROWS, MAX_COLS, MAX_CELLS), 1):
        for col, (cell, cache) in enumerate(zip(cells, cached_cells), 1):
            if cell.value is None:
                continue
            value = cache.value if cell.data_type == 'f' else cell.value
            if cache.data_type == 'e' or cell.data_type == 'e' or value is None:
                errors.add((row, col))
            values[row, col] = _text(value)

    # Read-only worksheets omit merge metadata from their cell iterator.
    # A full editable open would materialize formatted, otherwise empty cells.
    merged_cells = 0
    with sheet._get_source() as src:
        for _, node in iterparse(src):
            if node.tag.endswith('}mergeCell'):
                left, top, right, bottom = range_boundaries(node.attrib['ref'])
                key = (top, left)
                if key in values:
                    merged_cells += (right-left+1) * (bottom-top+1)
                    if bottom > MAX_ROWS or right > MAX_COLS or merged_cells > MAX_CELLS:
                        raise ValueError(f'{sheet.title} 合并单元格范围过大')
                    for r in range(top, bottom+1):
                        for c in range(left, right+1):
                            values[r, c] = values[key]
                            if key in errors:
                                errors.add((r, c))
            node.clear()
    return values, errors


def _layout(sheet, values):
    # A merged heading (e.g. B4:C4) appears in both columns. Only the
    # category column has 明补/暗补/其他权益 beneath that heading.
    headers = defaultdict(list)
    categories = defaultdict(list)
    for (r, c), text in values.items():
        title = _compact(re.sub(r'[\u200b-\u200d\ufeff]|_x000[ad]_', '', text, flags=re.I))
        if title in HEADERS:
            headers[c].append((r, title))
        else:
            group = next((name for name in GROUPS if title == name or
                          title.startswith((name + '（', name + '('))), None)
            if group:
                categories[c].append((r, group))

    for c in sorted(headers.keys() & categories.keys()):
        body = sorted(categories[c])
        labels = [(r, title) for r, title in headers[c] if r < body[0][0]]
        if not any(title == '代际名' for _, title in labels):
            continue
        header = {}
        for r, title in sorted(labels):
            if title in header:
                raise ValueError(f'{sheet.title} 第 {r} 行重复表头「{title}」')
            header[title] = r
        return c, header, body

    reason = '未找到「代际名」表头'
    if any(title == '代际名' for labels in headers.values() for _, title in labels):
        reason = '未在「代际名」下方找到明补、暗补或其他权益'
    raise ValueError(f'第一张工作表「{sheet.title}」没有可导入的权益，{reason}')


def _parse_sheet(sheet, cached, batch, filename, reference_date):
    values, errors = _worksheet(sheet, cached, batch)
    category_col, header, body = _layout(sheet, values)
    item_col, first_model_col = category_col + 1, category_col + 2
    errors = {(r, c) for r, c in errors if c >= category_col}
    if errors:
        r, c = min(errors)
        raise ValueError(f'{sheet.title} {get_column_letter(c)}{r} 含错误值或公式缺少结果，请在 Excel 重算并保存')
    group_rows = dict(body)
    last_col = max(c for _, c in values)
    for r in range(body[0][0], max(r for r, c in values)+1):
        if r not in group_rows and values.get((r,item_col)) and any(
                values.get((r,c), '') not in EMPTY for c in range(first_model_col, last_col+1)):
            raise ValueError(f'{sheet.title} {get_column_letter(category_col)}{r} 权益分类无法识别')

    # A workbook with missing per-brand dates can still anchor a yearless
    # filename to an explicit year on another column of the same sheet.
    period_row = header.get('活动周期')
    file_anchor = reference_date
    hints = [filename, *dict.fromkeys(v for (r,c),v in values.items() if r == period_row and c >= first_model_col)]
    for text in hints:
        match = _match_period(text)
        if match and (match['sy'] or match['ey']):
            file_anchor = date.fromisoformat(_period(text, reference_date)[0])
            break
    result = []
    for col in range(first_model_col, last_col+1):
        entries = [(r, group, values[(r, col)]) for r,group in body
                   if values.get((r, col), '') not in EMPTY]
        if not entries:
            continue
        meta = {field:values.get((r, col), '') for field,r in header.items()}
        location = f'{sheet.title} 第 {get_column_letter(col)} 列'
        try:
            scope = _column_scope(meta)
            raw_period = meta.get('活动周期', '')
            if raw_period not in EMPTY:
                period = _period(raw_period, file_anchor)
                if period is None:
                    raise ValueError(f'活动周期无法识别：{raw_period}')
            else:
                period = _period(filename, file_anchor)
            if period is None:
                raise ValueError('表内与文件名均缺少有效的活动周期')
        except ValueError as exc:
            raise ValueError(f'{location}：{exc}') from exc
        for r, category, details in entries:
            item = values.get((r, item_col), '')
            coordinate = f'{sheet.title}!{get_column_letter(col)}{r}'
            if item in EMPTY:
                raise ValueError(f'{sheet.title}!{get_column_letter(item_col)}{r} 缺少权益项目')
            result.append((coordinate, dict(**scope, start=period[0], end=period[1],
                                            category=category, item=item, details=details)))
    return result


def parse_onepage(content, *, filename, reference_date):
    """Read benefits from the first tab in workbook order, regardless of the active tab."""
    batch = WorkbookBatch([{}])
    book, cached = open_workbook_pair(content, select_sheets=lambda names: names[:1])
    groups = defaultdict(list)
    try:
        if not book.worksheets:
            raise ValueError('权益一页纸的第一张表不是可读取的工作表')
        sheet = book.worksheets[0]
        for coordinate, row in _parse_sheet(sheet, cached[sheet.title], batch, filename, reference_date):
            key = (row.get('headerKey'), row['model'], row['version'], row['category'], row['item'])
            groups[key].append((coordinate, row))
    finally:
        book.close()
        cached.close()
    if not groups:
        raise ValueError(f'第一张工作表「{sheet.title}」没有可导入的权益，请核对表头、权益分类和内容')
    result = []
    for entries in groups.values():
        previous = None
        entries.sort(key=lambda entry: (entry[1]['start'], entry[1]['end']))
        for _, block in groupby(entries, key=lambda entry: (entry[1]['start'], entry[1]['end'])):
            coordinate, row = next(block)
            for other, duplicate in block:
                if duplicate['details'] != row['details']:
                    raise ValueError(f'{coordinate} 与 {other} 同一车型、版本、项目及周期的权益内容冲突')
            if previous and row['start'] <= previous[1]['end']:
                raise ValueError(f'{previous[0]} 与 {coordinate} 同一车型、版本及项目的活动周期重叠')
            result.append(row)
            previous = coordinate, row
    return result
