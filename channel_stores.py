"""Brand channel totals carried by the same edition as the campaign schedule."""
from copy import deepcopy
from datetime import date, datetime
import json
import re

TITLE = '渠道门店数'
BRANDS = ('问界', '智界', '享界', '尊界', '尚界')
KEY = 'channelStores'
PERIODS = 'channelStorePeriods'
CHANGES = 'channelStoreChanges'
INHERIT = '沿用上期'
UNKNOWN = '未配置'
DATE_COLUMN = '生效日期'
INITIAL = '初始'
COLUMNS = ('品牌', '渠道', DATE_COLUMN, '门店数')


def legacy_counts(root):
    path = root.parent / 'orderiq' / 'channel-stores-legacy.json'
    if not path.is_file():
        return None
    data = json.loads(path.read_text(encoding='utf-8-sig'))
    validate(data)
    return data


def name(value):
    if not isinstance(value, str) or not value.strip() or len(value) > 120 or not value.isprintable():
        raise ValueError('请填写有效的渠道或品牌名称（最多 120 字）')
    return value.strip()


def count(value):
    if type(value) is not int or not 0 <= value <= 9007199254740991:
        raise ValueError('门店数须为非负整数')
    return value


def validate(stores):
    if not isinstance(stores, dict):
        raise ValueError('渠道门店数格式无效')
    for subject, channels in stores.items():
        name(subject)
        if not isinstance(channels, dict):
            raise ValueError('渠道门店数格式无效')
        for channel, value in channels.items():
            name(channel)
            count(value)


def effective_date(value):
    if isinstance(value, str) and re.fullmatch(r'\d{4}-\d{2}-\d{2}', value):
        try:
            return date.fromisoformat(value).isoformat()
        except ValueError:
            pass
    raise ValueError('渠道门店数的生效日期须为有效的 YYYY-MM-DD 日期')


def _assign(matrix, subject, channel, value):
    if value is not None:
        matrix.setdefault(subject, {})[channel] = value
    elif subject in matrix:
        matrix[subject].pop(channel, None)
        if not matrix[subject]:
            del matrix[subject]


def _entries(matrix):
    for subject, channels in matrix.items():
        for channel, value in channels.items():
            yield subject, channel, value


def unpack(data):
    """Old full matrices carried unrelated cells forward. Only transitions start a new period."""
    snapshots = data.pop(PERIODS, {})
    if snapshots and CHANGES not in data:
        prior = data.get(KEY, {})
        for start, stores in sorted(snapshots.items()):
            for subject in dict.fromkeys([*stores, *prior]):
                left, right = prior.get(subject, {}), stores.get(subject, {})
                for channel in dict.fromkeys([*right, *left]):
                    if left.get(channel) != right.get(channel):
                        data.setdefault(CHANGES, {}).setdefault(start, {}).setdefault(subject, {})[channel] = right.get(channel)
            prior = stores
    return data


def project(data):
    """Publish the full snapshots expected by existing reports, retaining explicit same-value dates."""
    if not data.get(CHANGES):
        return
    stores = deepcopy(data[KEY])
    snapshots = {}
    for start, changes in sorted(data[CHANGES].items()):
        for subject, channel, value in _entries(changes):
            _assign(stores, subject, channel, value)
        snapshots[start] = deepcopy(stores)
    data[PERIODS] = snapshots


def record(data, start, subject, channel):
    if not start:
        return data.get(KEY, {}).get(subject, {}).get(channel)
    return data.get(CHANGES, {}).get(start, {}).get(subject, {}).get(channel, INHERIT)


def edit_counts(data, edit):
    if KEY not in data:
        raise ValueError('尚未收到渠道门店数，请先启动新版订单分析并刷新页面')
    action = edit.get('action')
    if action not in (None, 'removePeriod') or (action and 'effectiveFrom' not in edit):
        raise ValueError('请刷新页面后按品牌和渠道维护生效日期')
    subject, channel = name(edit.get('subject')), name(edit.get('channel'))
    start = edit.get('effectiveFrom', '')
    if subject not in BRANDS and subject not in data[KEY] and not any(
            subject in changes for changes in data.get(CHANGES, {}).values()):
        raise ValueError('渠道门店数的品牌无效')
    value = edit['value']
    if value is not None:
        count(value)
    if start == '':
        if action:
            raise ValueError('初始配置不能移除生效期')
        _assign(data[KEY], subject, channel, value)
        return
    effective_date(start)
    if not action:
        # An explicit null means unconfigured from this date. An absent key inherits.
        data.setdefault(CHANGES, {}).setdefault(start, {}).setdefault(subject, {})[channel] = value
        return
    if value is not None or record(data, start, subject, channel) == INHERIT:
        raise ValueError('该品牌和渠道的生效记录不存在')
    changes = data[CHANGES][start]
    _assign(changes, subject, channel, None)
    if not changes:
        del data[CHANGES][start]
    if not data[CHANGES]:
        del data[CHANGES]


def schedules(data):
    result = {}
    for start, matrix in [('', data.get(KEY, {})), *sorted(data.get(CHANGES, {}).items())]:
        for subject, channel, value in _entries(matrix):
            result.setdefault((subject, channel), {})[start] = value
    return result


def differences(before, after):
    old, new = schedules(before), schedules(after)
    for subject, channel in dict.fromkeys([*new, *old]):
        a = old.get((subject, channel), {})
        b = new.get((subject, channel), {})
        left = right = None
        for start in sorted(a.keys() | b.keys()):
            left, right = a.get(start, left), b.get(start, right)
            if a.get(start, INHERIT) == b.get(start, INHERIT):
                continue
            action = '修改'
            if start and start not in a:
                action = '新增'
            elif start and start not in b:
                action = '移除'
            label = f'{start} · {subject}' if start else subject
            yield [TITLE, label, action, channel, left, right]


def matrix(data):
    yield list(COLUMNS)
    for (subject, channel), changes in schedules(data).items():
        for start, value in reversed(changes.items()):
            yield [subject, channel, start or INITIAL, UNKNOWN if value is None else value]


def _excel_date(value, required):
    if value == INITIAL or (not required and value in (None, '')):
        return ''
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, str) and re.fullmatch(r'\d{4}[-/]\d{1,2}[-/]\d{1,2}', value):
        year, month, day = value.replace('/', '-').split('-')
        value = f'{year}-{month.zfill(2)}-{day.zfill(2)}'
    return effective_date(value)


def _excel_count(value):
    if value == UNKNOWN:
        return None
    if isinstance(value, str) and re.fullmatch(r'[0-9]{1,16}', value.strip()):
        value = int(value)
    if type(value) is float and value.is_integer():
        value = int(value)
    return count(value)


def import_edits(base, rows):
    head = next(rows, [])
    single = tuple(head) == COLUMNS
    offset = int(head[:1] == [DATE_COLUMN])
    subjects = head[offset+1:]
    schedules_before = schedules(base)
    allowed = set(BRANDS).union(subject for subject, _ in schedules_before)
    if not single:
        if head[offset:offset+1] != ['渠道'] or not subjects:
            raise ValueError('渠道门店数需要品牌、渠道、生效日期和门店数四列')
        if len(set(head)) != len(head) or any(s not in allowed for s in subjects):
            raise ValueError('渠道门店数表头含重复或未知品牌')

    incoming = {}
    for i, row in enumerate(rows, 2):
        if not any(v not in (None, '') for v in row):
            continue
        if len(row) > len(head):
            raise ValueError(f'渠道门店数第 {i} 行有未命名的列')
        row = list(row) + [None] * (len(head) - len(row))
        try:
            if single:
                subject, channel, day, value = row
                cells = [(subject, value)]
            else:
                channel, day = row[offset], row[0] if offset else None
                cells = zip(subjects, row[offset+1:])
            for subject, value in cells:
                if value is None or (isinstance(value, str) and not value.strip()):
                    continue
                if subject not in allowed:
                    raise ValueError('请核对品牌')
                pair = subject, name(channel)
                start = _excel_date(day, single or offset or bool(schedules_before.get(pair, {}).keys() - {''}))
                group = incoming.setdefault(pair, {})
                if start in group:
                    raise ValueError(f'{subject} · {channel} 的生效日期重复')
                group[start] = _excel_count(value)
        except ValueError as exc:
            raise ValueError(f'渠道门店数第 {i} 行：{exc}') from exc

    for (subject, channel), values in incoming.items():
        previous = schedules_before.get((subject, channel), {})
        inherited = None
        for day in sorted(previous.keys() | values.keys()):
            prior = previous.get(day, inherited)
            if day in values:
                value = values[day]
                # The old wide export duplicated every unchanged count on every date.
                duplicate = not single and day not in previous and prior == value
                if not duplicate and value != previous.get(day, INHERIT if day else None):
                    change = dict(sheet=TITLE, subject=subject, channel=channel, value=value)
                    if day:
                        change['effectiveFrom'] = day
                    if prior is not None:
                        change['previous'] = prior
                    yield change
                inherited = value
            else:
                inherited = prior
