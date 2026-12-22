"""Read observed quantities from the workbench's shared order-analysis reports."""
from collections import defaultdict
from contextlib import closing
from datetime import date, datetime, time, timedelta
from pathlib import Path
import re
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile
from zlib import error as ZlibError

from order_source import Report, SourceError, report_snapshot, resolve_files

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
               {'day': ('取消日期', '退订日期', '日期'), 'small_cancel': ('当日小订退', '当日小订退订', '当日小订后退订'),
                'cumulative_cancel': ('累计小订退', '累计小订退订', '累计小订后退订')})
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


def _native_metrics(db, sid, report, grain):
    """Return the same day, metric, count, rank and stage provenance as Excel."""
    if report in MIX_LABELS:
        for day, dimension, value in db.execute("""
              SELECT p.period_key, i.dimension, m.quantity FROM op2_mix_item i
              JOIN op2_mix m USING(series_id,item_no)
              JOIN op2_period p USING(series_id,period_no)
              WHERE i.series_id=? AND i.role='kpi' AND p.status='observed'
                AND p.period_key NOT IN ('total','last28') AND m.quantity IS NOT NULL
              """, (sid,)):
            if dimension in MIX_LABELS[report]:
                yield day, report, value, 0 if report == 'small' else 1, dimension, {}
    elif report == 'launch':
        periods = list(db.execute("""
              SELECT p.period_key, substr(p.start_at,1,10), l.converted,l.direct,l.retained,l.locked,
                     l.retained_cum,l.locked_cum FROM op2_launch l JOIN op2_period p USING(series_id,period_no)
              WHERE p.series_id=? AND p.status='observed' AND p.period_key<>'total'
              ORDER BY p.period_no""", (sid,)))
        anchors, stage = _launch_anchors([r[0] for r in periods], [r[1] for r in periods])
        fields = ('converted', 'direct', 'net', 'lock', 'cumulative_net', 'cumulative_lock')
        for i, (key, day, *counts) in enumerate(periods):
            for metric, value in zip(fields, counts):
                cumulative = metric.startswith('cumulative_')
                if value is not None and (not cumulative or (stage and anchors[i])):
                    yield day, metric, value, 0, key, stage if cumulative else {}
    elif grain == 'day':
        for day, small, big, total, cumulative in db.execute("""
              SELECT p.period_key, c.small_cancel,c.order_cancel,c.cancelled,c.small_cancel_cum
              FROM op2_cancel_day c JOIN op2_period p USING(series_id,period_no)
              WHERE p.series_id=? AND p.status='observed' AND p.period_key<>'total'""", (sid,)):
            if None in (small, big) or small + big != total:
                raise ValueError('小订退订报表的日度总退与分项不一致')
            yield day, 'small_cancel', small, 0, '当日小订后退订', {}
            if cumulative is not None:
                yield day, 'cumulative_cancel', cumulative, 0, '累计小订退', {}
    else:
        hours = defaultdict(dict)
        for key, count in db.execute("""
              SELECT p.period_key,c.small_orders FROM op2_cancel_hour c JOIN op2_period p USING(series_id,period_no)
              WHERE p.series_id=? AND p.status='observed' AND p.period_key<>'total'""", (sid,)):
            day, hour = key.split(' ')
            if count is not None:
                hours[day][hour] = count
        for day, values in hours.items():
            partial = len(values) < 24
            yield day, 'small', sum(values.values()), 2 if partial else 1, f'分时小订 {len(values)}/24', {'partial': partial}


def _published_sources(sources, model_names, display_names):
    reports = [ref for ref, _ in sources]
    if not reports:
        return
    try:
        with report_snapshot(reports) as (db, current):
            for ref, report in sources:
                record = current[ref.name]
                series = db.execute("""
                      SELECT series_id, subject_key, name, grain, phase FROM op2_series WHERE report_id=?
                      ORDER BY sort_no, series_id""", (ref.report_id,)).fetchall()
                if len(series) != record['series_count']:
                    raise ValueError('订单报表序列不完整')
                cutoff = datetime.fromisoformat(ref.data_as_of).date()
                for sid, identity, subject, grain, phase in series:
                    # A display name can change between reports. Reuse a unique
                    # canonical generation/model name when the new label is absent.
                    key = _name(display_names.get(subject, subject))
                    if key not in model_names and identity.startswith(('gen:', 'model:')):
                        original = identity.split(':', 1)[1]
                        key = _name(display_names.get(original, original))
                    model = model_names.get(key)
                    if not model or not (grain == 'day' or report == 'cancel' and grain == 'hour'):
                        continue
                    source = f'{ref.name} / {subject} · 第{phase}期' if phase else f'{ref.name} / {subject}'
                    for day, metric, value, rank, label, qualifiers in _native_metrics(db, sid, report, grain):
                        stamp = date.fromisoformat(day)
                        if _quantity(value) is None:
                            raise ValueError('订单报表数量无效')
                        if stamp >= cutoff:
                            qualifiers = {**qualifiers, 'partial': True}
                        yield ((model, day, metric), rank,
                               {'value': value, 'source': f'{source} / {day} {label} [{ref.revision}]', **qualifiers})
    except SourceError as exc:
        raise ValueError(str(exc)) from exc


def _all_records(root, reports, notes, names, display_names, starts):
    paths = list(_report_files(root, reports, notes))
    native = [(path, report) for path, report in paths if isinstance(path, Report)]
    yield from _published_sources(native, names, display_names)
    for path, report in paths:
        if isinstance(path, Report):
            continue
        try:
            records, problems = _read_report(path, report, names, display_names, starts)
        except FileNotFoundError:
            notes.append(f'未找到{path.name}')
            continue
        except READ_ERRORS:
            notes.append(f'无法读取{path.name}，请检查文件是否完整并可访问')
            continue
        notes.extend(problems)
        yield from records
    if native:
        latest = [(path, report) for path, report in _report_files(root, reports, []) if isinstance(path, Report)]
        if latest != native:
            raise ValueError('订单报表在读取期间已更新，请重试')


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
    for key, rank, fact in _all_records(root, reports, notes, names, display_names, launch_starts or {}):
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
