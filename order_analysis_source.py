"""Read observed quantities from the workbench's shared order-analysis reports."""
from collections import defaultdict
from contextlib import closing
from datetime import date, datetime, time
from pathlib import Path
import re
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile
from zlib import error as ZlibError

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel
from openpyxl.utils.exceptions import InvalidFileException


REPORTS = {
    '首销期订单节奏': 'launch',
    '小订选配比例分析': 'small',
    '小订退订分析': 'cancel',
    '大定选配比例分析': 'net',
    '锁单选配比例分析': 'lock',
}
MIX_LABELS = {'small': ('小订',), 'net': ('净大定', '留存大定'), 'lock': ('交车锁单',)}
LAUNCH_LABELS = {
    '当日小订转大定数量': 'converted', '当日直接大定数量': 'direct',
    '当日留存大定数量': 'net', '当日净大定数量': 'net', '当日交车锁单数量': 'lock',
}
LAUNCH_TOTALS = {
    '累计留存大定数量': 'cumulative_net', '累计净大定数量': 'cumulative_net',
    '累计交车锁单数量': 'cumulative_lock',
}
DAILY_SHEET = re.compile(r'(.+?)\s*by天(?:第\s*\d+\s*期)?', re.IGNORECASE)
CANCEL_SHEET = re.compile(r'(.+?)_(日度退订|小订分时退订)')
READ_ERRORS = (OSError, BadZipFile, InvalidFileException, ParseError, SyntaxError,
               EOFError, ZlibError, ValueError, KeyError, TypeError, IndexError)


def _name(value):
    return ''.join(str(value).split()).casefold()


def _day(value, epoch):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            value = from_excel(value, epoch)
        except (ValueError, OverflowError):
            return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, str):
        match = re.fullmatch(r'(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?', value.strip())
        if match:
            try:
                return date(*map(int, match.groups())).isoformat()
            except ValueError:
                pass
    return None


def _quantity(value):
    if not isinstance(value, (int, float, str)) or isinstance(value, bool):
        return None
    text = str(value).strip()
    if not re.fullmatch(r'(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?', text):
        return None
    try:
        return int(text.split('.')[0].replace(',', ''))
    except ValueError:
        return None


def _hour(value):
    if isinstance(value, (datetime, time)):
        return value.hour if not (value.minute or value.second or value.microsecond) else None
    match = re.fullmatch(r'(\d{1,2})(?:\.0+|\s*[时点]|:00(?::00)?)?', str(value).strip())
    return int(match[1]) if match and int(match[1]) < 24 else None


def _cell(values, index):
    return values[index] if index < len(values) else None


def _matrix_values(dates, row, number, start, metric, rank, qualifiers=None):
    for index in range(start, min(len(dates), len(row))):
        day, value = dates[index], _quantity(row[index])
        if day and value is not None:
            yield day, metric, value, rank, f'{get_column_letter(index + 1)}{number}', qualifiers


def _launch_anchors(periods, dates):
    """A cumulative belongs to a stage only when its labelled Dn agrees with its D1."""
    days = [(str(label or '').strip().upper(), day) for label, day in zip(periods, dates)]
    starts = [day for label, day in days if label == 'D1']
    if len(starts) != 1 or not starts[0]:
        return [], None
    start = date.fromisoformat(starts[0])
    anchored = []
    for label, day in days:
        index = (date.fromisoformat(day) - start).days + 1 if day else 0
        anchored.append(day if index > 0 and label == f'D{index}' else None)
    return anchored, {'start': starts[0]}


def _matrix(sheet, report, epoch, notes):
    rows = iter(enumerate(sheet.values, 1))
    if report == 'launch':
        periods, dates, anchored = [], [], []
        stage = None
        for number, row in rows:
            label = str(_cell(row, 0) or '').strip()
            if label == '周期':
                periods = row
            elif label == '时间':
                dates = [_day(v, epoch) for v in row]
                anchored, stage = _launch_anchors(periods, dates)
            elif dates and label in LAUNCH_LABELS:
                yield from _matrix_values(dates, row, number, 1, LAUNCH_LABELS[label], 0)
            elif anchored and label in LAUNCH_TOTALS:
                yield from _matrix_values(anchored, row, number, 1, LAUNCH_TOTALS[label], 0, stage)
        if not any(dates):
            notes.append(f'{sheet.title} 缺少首销明细的绝对日期')
        return
    _, header = next(rows, (0, ()))
    if tuple(str(v or '').strip() for v in header[:3]) != ('指标', '统计类型', '分类'):
        notes.append(f'{sheet.title} 无法识别选配数量表头')
        return
    dates = [_day(v, epoch) for v in header]
    metric = ''
    for number, row in rows:
        metric = str(_cell(row, 0) or metric).strip()
        if metric in MIX_LABELS[report] and row[1:3] == ('数量', '数量'):
            yield from _matrix_values(dates, row, number, 3, report, 0 if report == 'small' else 1)
            return


def _cancel(sheet, kind, epoch, notes):
    hourly = kind == '小订分时退订'
    headers = ({'day': ('小订日期', '下单日期', '日期'), 'hour': ('小订小时', '小时', '时段'),
                'small': ('小订数', '小订数量')} if hourly else
               {'day': ('取消日期', '退订日期', '日期'), 'small_cancel': ('当日小订退', '当日小订退订'),
                'cumulative_cancel': ('累计小订退', '累计小订退订')})
    rows = iter(enumerate(sheet.values, 1))
    for number, row in rows:
        labels = [str(value or '').strip() for value in row]
        cols = {}
        for field, aliases in headers.items():
            for label in aliases:
                if label in labels:
                    cols[field] = labels.index(label)
                    break
        if 'day' in cols and (len(cols) == 3 if hourly else len(cols) >= 2):
            break
        if number >= 10:
            notes.append(f'{sheet.title} 无法识别{kind}表头')
            return
    else:
        notes.append(f'{sheet.title} 无法识别{kind}表头')
        return
    grouped = defaultdict(dict)
    invalid = set()
    for number, row in rows:
        day = _day(_cell(row, cols['day']), epoch)
        if not day:
            continue
        if hourly:
            hour = _hour(_cell(row, cols['hour']))
            col = cols['small']
            value = _quantity(_cell(row, col))
            if value is None or hour is None or hour in grouped[day]:
                invalid.add(day)
            else:
                grouped[day][hour] = (value, f'{get_column_letter(col + 1)}{number}')
        else:
            for metric in ('small_cancel', 'cumulative_cancel'):
                if metric in cols:
                    col = cols[metric]
                    value = _quantity(_cell(row, col))
                    if value is not None:
                        yield day, metric, value, 0, f'{get_column_letter(col + 1)}{number}', None
    for day, hours in grouped.items():
        if day in invalid:
            continue
        # The source has no coverage watermark and does not declare missing hours to be zero.
        # A partial snapshot may be previewed, but is never a past day's writable total.
        partial = len(hours) < 24
        span = f'已记录 {len(hours)}/24 个小时，最晚采集 {max(hours):02d} 时'
        cells = '、'.join(cell for _, cell in hours.values())
        yield (day, 'small', sum(value for value, _ in hours.values()), 2 if partial else 1,
               f'{cells}（{span}）', {'partial': True} if partial else None)
    if invalid:
        notes.append(f'{sheet.title} 有 {len(invalid)} 天分时数量或小时无效、重复，已跳过这些日期的分时小订数')


def _read_report(path, report, model_names, display_names):
    records, notes = [], []
    before = path.stat()
    with closing(load_workbook(path, read_only=True, data_only=True, keep_links=False)) as book:
        for sheet in book:
            match = (CANCEL_SHEET if report == 'cancel' else DAILY_SHEET).fullmatch(sheet.title.strip())
            if not match:
                continue
            source_name = match[1].strip()
            model = model_names.get(_name(display_names.get(source_name, source_name)))
            if not model:
                continue
            sheet_notes = []
            values = (_cancel(sheet, match[2], book.epoch, sheet_notes) if report == 'cancel' else
                      _matrix(sheet, report, book.epoch, sheet_notes))
            for day, metric, value, rank, cell, qualifiers in values:
                fact = {'value': value, 'source': f'{path.name} / {sheet.title}!{cell}', **(qualifiers or {})}
                records.append(((model, day, metric), rank, fact))
            notes.extend(f'{path.name} / {issue}' for issue in sheet_notes)
    after = path.stat()
    if (before.st_mtime_ns, before.st_size, before.st_ino) != (after.st_mtime_ns, after.st_size, after.st_ino):
        return [], [f'{path.name} 在读取期间已更新，请重新取数']
    return records, notes


def load_order_facts(directory, models, *, display_names=None):
    """Return observed quantities by supplied model name, ISO date and metric, and source issues."""
    names, notes = {}, []
    display_names = display_names or {}
    for model in models:
        if not isinstance(model, str) or not model.strip():
            continue
        key = _name(display_names.get(model, model))
        if key in names and names[key] != model:
            names[key] = None
        else:
            names[key] = model
    if None in names.values():
        notes.append('有车型名称仅空格或大小写不同，无法唯一匹配，已跳过')
    root = Path(directory)
    if not root.is_dir():
        return {}, ['无法读取订单汇总目录']
    selected = {}
    for title, report in REPORTS.items():
        path = root / f'鸿蒙智行{title}.xlsx'
        try:
            records, problems = _read_report(path, report, names, display_names)
        except FileNotFoundError:
            notes.append(f'未找到{path.name}')
            continue
        except READ_ERRORS:
            notes.append(f'无法读取{path.name}，请检查文件是否完整并可访问')
            continue
        notes.extend(problems)
        for key, rank, fact in records:
            previous = selected.get(key)
            if previous is None or rank < previous[0]:
                selected[key] = rank, fact
            elif rank == previous[0] and previous[1] is not None:
                earlier = previous[1]
                if fact['value'] != earlier['value'] or fact.get('start') != earlier.get('start'):
                    selected[key] = rank, None
    facts = {}
    conflicts = defaultdict(int)
    for (model, day, metric), (_, fact) in selected.items():
        if fact is None:
            conflicts[model] += 1
        else:
            facts.setdefault(model, {}).setdefault(day, {})[metric] = fact
    notes.extend(f'{model} 有 {count} 项同日同指标的来源数值冲突，已跳过' for model, count in conflicts.items())
    return facts, notes
