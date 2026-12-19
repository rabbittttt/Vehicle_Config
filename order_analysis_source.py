"""Read observed quantities from the workbench's shared order-analysis reports."""
from collections import defaultdict
from contextlib import closing
from datetime import date, datetime, time, timedelta
from pathlib import Path
import re
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile
from zlib import error as ZlibError

from order_source import SourceError, resolve_files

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
SHEET_ERRORS = (BadZipFile, ParseError, SyntaxError, EOFError, ZlibError, ValueError,
                KeyError, TypeError, IndexError, OverflowError)
READ_ERRORS = (OSError, InvalidFileException, *SHEET_ERRORS)


def _name(value):
    return ''.join(str(value).split()).casefold()


def _day(value, epoch):
    if isinstance(value, str):
        text = value.strip()
        if re.fullmatch(r'(?:[2-9]\d{4})(?:\.\d+)?', text):
            value = float(text)
        else:
            # The order-analysis exports use both long and two-digit years,
            # sometimes with a clock value even on a daily sheet.
            match = re.fullmatch(
                r'(\d{4}|\d{2})[-/.\\年](\d{1,2})[-/.\\月](\d{1,2})日?'
                r'(?:[ T]+(\d{1,2})[:：](\d{1,2})(?:[:：](\d{1,2})(?:\.\d+)?)?)?', text)
            if not match:
                return None
            year, month, day, hour, minute, second = (int(part or 0) for part in match.groups())
            try:
                return datetime(year + 2000 if len(match[1]) == 2 else year,
                                month, day, hour, minute, second).date().isoformat()
            except ValueError:
                return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if not 20000 < value < 100000:
            return None  # Bare day numbers and times are not absolute dates.
        try:
            value = from_excel(value, epoch)
        except (ValueError, OverflowError):
            return None
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        return value.isoformat() if value.year > 1904 else None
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


def _mix_values(rows, title, report, epoch, notes):
    dates = []
    offset = 0
    reading_data = False
    metric = stat = ''
    for number, row in rows:
        if not reading_data:
            # Some exports have a title above the date axis or leave the three
            # descriptor headings unnamed. Recognize the axis and the count row
            # independently, as in the order-analysis report.
            labels = [str(value or '').strip() for value in row]
            if '指标' in labels:
                offset = labels.index('指标')
            stat_col = next((i for i, value in enumerate(labels) if i and value in ('数量', '占比')), None)
            if stat_col is None or '指标' in labels:
                descriptors = [v for v in labels[offset:offset + 3] if v]
                is_axis = (len(descriptors) != 1 or
                           descriptors[0] in ('指标', '日期', '时间', '项目', '统计类型', '分类'))
                if is_axis and any(labels[offset + 3:]):
                    dates = [None] * (offset + 3) + [_day(value, epoch) for value in row[offset + 3:]]
                continue
            offset = stat_col - 1
            reading_data = True
        metric = str(_cell(row, offset) or metric).strip()
        stat = str(_cell(row, offset + 1) or stat).strip()
        category = str(_cell(row, offset + 2) or '').strip()
        if metric in MIX_LABELS[report] and stat == category == '数量':
            if not any(dates):
                notes.append(f'{title} 找到{metric}数量行，缺少可识别的日期列')
                return
            yield from _matrix_values(dates, row, number, offset + 3, report, 0 if report == 'small' else 1)
            return


def _period(value):
    match = re.fullmatch(r'(?:D\s*([1-9]\d{0,3})|第\s*([1-9]\d{0,3})\s*天)',
                         str(value or '').strip(), re.IGNORECASE)
    return 'D' + (match[1] or match[2]) if match else ''


def _launch_axis(periods, raw_dates, epoch, start):
    dates = [_day(value, epoch) for value in raw_dates]
    # Totals and comparison columns do not belong to a labelled daily series.
    if periods:
        dates = [dates[i] if label and i < len(dates) else None for i, label in enumerate(periods)]
    if any(dates) or not start or not periods:
        return dates, False
    labels = [label for label in periods if label]
    if 'D1' not in labels or len(labels) != len(set(labels)):
        return dates, False
    first = date.fromisoformat(start)
    for i, label in enumerate(periods):
        if not label:
            continue
        offset = int(label[1:]) - 1
        if offset > (date.max - first).days:
            continue
        expected = first + timedelta(days=offset)
        raw = _cell(raw_dates, i)
        if raw is not None and str(raw).strip():
            # A yearless date can verify the configured Dn. Never interpret an
            # unrecognised or contradictory source value as an empty date.
            match = re.fullmatch(r'(\d{1,2})[-/.月](\d{1,2})日?', str(raw).strip())
            if not match:
                continue
            try:
                month_day = date(2000, int(match[1]), int(match[2]))
            except ValueError:
                continue
            if (month_day.month, month_day.day) != (expected.month, expected.day):
                return [], False
        dates[i] = expected.isoformat()
    return dates, True


def _launch_values(sheet, epoch, notes, start):
    periods, raw_dates, metrics = [], [], []
    for number, row in enumerate(sheet.values, 1):
        index = next((i for i, value in enumerate(row) if value is not None and str(value).strip()), None)
        if index is None:
            continue
        label = ''.join(str(row[index]).split())
        if label in LAUNCH_LABELS or label in LAUNCH_TOTALS:
            metrics.append((number, index + 1, label, row))
        elif not metrics:
            if re.fullmatch(r'(?:(?:订单|统计|自然|首销|下单)(?:发生)?)?(?:日期时间|日期|时间)', label):
                raw_dates = [None] * (index + 1) + list(row[index + 1:])
            elif any(_period(value) for value in row):
                periods = [_period(value) for value in row]
            elif periods and not raw_dates:
                aligned = [value if period else None for period, value in zip(periods, row)]
                # Empty corner or an unfamiliar date-row title. For an unknown
                # title, require actual date types or explicit calendar text so
                # quantities in an unrelated metric row never become Excel dates.
                if ((index < len(periods) and periods[index]) or
                    any(isinstance(v, date) or (isinstance(v, str) and not re.fullmatch(r'[\d.]+', v.strip())
                                                and _day(v, epoch)) for v in aligned)):
                    raw_dates = aligned
    dates, inferred = _launch_axis(periods, raw_dates, epoch, start)
    if not any(dates):
        notes.append(f'{sheet.title} 缺少可核对的首销日期，请检查日期行、D1 日序和首销日程')
        return
    anchored, stage = _launch_anchors(periods, dates)
    for number, first_value, label, row in metrics:
        if label in LAUNCH_LABELS:
            values = _matrix_values(dates, row, number, first_value, LAUNCH_LABELS[label], 0)
        else:
            values = _matrix_values(anchored, row, number, first_value, LAUNCH_TOTALS[label], 0, stage)
        for day, metric, value, rank, cell, qualifiers in values:
            if inferred:
                cell += f'（按维护的首销 D1 {start} 对齐）'
            yield day, metric, value, rank, cell, qualifiers


def _matrix(sheet, report, epoch, notes, start=None):
    if report == 'launch':
        yield from _launch_values(sheet, epoch, notes, start)
        return
    rows = iter(enumerate(sheet.values, 1))
    yield from _mix_values(rows, sheet.title, report, epoch, notes)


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


def _read_report(path, report, model_names, display_names, launch_starts):
    records, notes = [], []
    before = path.stat()
    with closing(load_workbook(path, read_only=True, data_only=True, keep_links=False)) as book:
        matches = defaultdict(list)
        for sheet in book.worksheets:
            title = sheet.title
            match = (CANCEL_SHEET if report == 'cancel' else DAILY_SHEET).fullmatch(title.strip())
            if not match:
                continue
            source_name = match[1].strip()
            model = model_names.get(_name(display_names.get(source_name, source_name)))
            if model:
                matches[model].append((sheet, match))
        for model, sheets in matches.items():
            for sheet, match in sheets:
                title = sheet.title
                # Some exports declare A1:A1 (or just the heading) despite
                # storing a full matrix in sheetData. Iterate its physical rows.
                sheet.reset_dimensions()
                sheet_notes = []
                start = (launch_starts.get(model) if report == 'launch' and len(sheets) == 1
                         and not re.search(r'第\s*\d+\s*期$', title.strip()) else None)
                values = (_cancel(sheet, match[2], book.epoch, sheet_notes) if report == 'cancel' else
                          _matrix(sheet, report, book.epoch, sheet_notes, start))
                sheet_records = []
                try:
                    for day, metric, value, rank, cell, qualifiers in values:
                        fact = {'value': value, 'source': f'{path.name} / {sheet.title}!{cell}', **(qualifiers or {})}
                        sheet_records.append(((model, day, metric), rank, fact))
                except SHEET_ERRORS:
                    notes.append(f'{path.name} / {title} 无法读取，已跳过该工作表')
                    continue
                records.extend(sheet_records)
                notes.extend(f'{path.name} / {issue}' for issue in sheet_notes)
    after = path.stat()
    if (before.st_mtime_ns, before.st_size, before.st_ino) != (after.st_mtime_ns, after.st_size, after.st_ino):
        return [], [f'{path.name} 在读取期间已更新，请重新取数']
    return records, notes


def _report_files(root, reports, notes):
    needed = [f'鸿蒙智行{title}.xlsx' for title, report in REPORTS.items()
              if reports is None or report in reports]
    if not needed:
        return
    try:
        entries = resolve_files(root, required=needed, only=needed)
    except SourceError as exc:
        # Reject the preview as a whole if the input database is unreadable.
        raise ValueError(str(exc)) from exc
    for title, report in REPORTS.items():
        if reports is not None and report not in reports:
            continue
        base = '首销期?订单节奏' if report == 'launch' else re.escape(title)
        pattern = re.compile(rf'鸿蒙智行{base}(?:_\d{{4}}(?:-\d{{4}})?)?\.xlsx', re.IGNORECASE)
        matches = [path for path in entries if pattern.fullmatch(path.name)]
        if not matches:
            notes.append(f'未找到鸿蒙智行{title}.xlsx 或对应年份分册')
        for path in matches:
            yield path, report


def load_order_facts(directory, models, *, display_names=None, launch_starts=None, reports=None):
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
    selected = {}
    for path, report in _report_files(root, reports, notes):
        try:
            records, problems = _read_report(path, report, names, display_names, launch_starts or {})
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
