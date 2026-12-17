"""Brand channel totals carried by the same edition as the campaign schedule."""
from copy import deepcopy
from datetime import date, datetime
import json
import re

TITLE = '渠道门店数'
BRANDS = ('问界', '智界', '享界', '尊界', '尚界')
KEY = 'channelStores'
PERIODS = 'channelStorePeriods'
DATE_COLUMN = '生效日期'
INITIAL = '初始'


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


def period(data, start):
    if not start:
        return data.get(KEY, {})
    return data.get(PERIODS, {}).get(start)


def preceding(data, start):
    earlier = max((day for day in data.get(PERIODS, {}) if day < start), default='')
    return period(data, earlier)


def edit_counts(data, edit):
    if KEY not in data:
        raise ValueError('尚未收到渠道门店数，请先启动新版订单分析并刷新页面')
    action = edit.get('action')
    if action in ('addPeriod', 'removePeriod'):
        start = effective_date(edit['value'])
        if action == 'addPeriod':
            if period(data, start) is not None:
                raise ValueError(f'渠道门店数已有 {start} 生效的配置')
            data.setdefault(PERIODS, {})[start] = deepcopy(preceding(data, start))
        else:
            if period(data, start) is None:
                raise ValueError('该期渠道门店数不存在')
            del data[PERIODS][start]
            if not data[PERIODS]:
                del data[PERIODS]
        return
    if action is not None:
        raise ValueError('未知的渠道门店数操作')
    start = edit.get('effectiveFrom', '')
    stores = period(data, effective_date(start) if start != '' else '')
    if stores is None:
        raise ValueError('该期渠道门店数不存在')
    subject = name(edit.get('subject'))
    channel = name(edit.get('channel'))
    if subject not in BRANDS and subject not in stores and subject not in data[KEY]:
        raise ValueError('渠道门店数的品牌无效')
    value = edit['value']
    if value is None:
        if subject in stores:
            stores[subject].pop(channel, None)
            if not stores[subject]:
                del stores[subject]
    else:
        stores.setdefault(subject, {})[channel] = count(value)


def differences(before, after):
    dates = sorted(set(before.get(PERIODS, {})) | set(after.get(PERIODS, {})))
    for start in ['', *dates]:
        left, right = period(before, start), period(after, start)
        if left is None:
            yield [TITLE, start, '新增', '生效日期', None, start]
            left = preceding(after, start)
        elif right is None:
            yield [TITLE, start, '移除', '生效日期', start, None]
            right = preceding(after, start)
        for subject in dict.fromkeys([*right, *left]):
            label = subject if not dates else f'{start or INITIAL} · {subject}'
            a, b = left.get(subject, {}), right.get(subject, {})
            for field in dict.fromkeys([*b, *a]):
                if a.get(field) != b.get(field):
                    yield [TITLE, label, '修改', field, a.get(field), b.get(field)]


def matrix(data):
    periods = {**data.get(PERIODS, {}), '': data.get(KEY, {})}
    subjects = list(dict.fromkeys([*BRANDS, *(key for values in periods.values() for key in values)]))
    yield [DATE_COLUMN, '渠道', *subjects]
    for start in sorted(periods, reverse=True):
        stores = periods[start]
        channels = dict.fromkeys(key for s in subjects for key in stores.get(s, {}))
        for channel in channels:
            yield [start or INITIAL, channel, *(stores.get(s, {}).get(channel) for s in subjects)]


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


def import_edits(base, rows):
    head = next(rows, [])
    dated = head[:1] == [DATE_COLUMN]
    offset = 1 if dated else 0
    if head[offset:offset+1] != ['渠道'] or len(head) <= offset+1:
        raise ValueError('渠道门店数需要生效日期、渠道和品牌列')
    subjects = head[offset+1:]
    if len(set(head)) != len(head) or any(s not in BRANDS and s not in base.get(KEY, {}) for s in subjects):
        raise ValueError('渠道门店数表头含重复或未知品牌')
    seen, groups = set(), {}
    for i, row in enumerate(rows, 2):
        if not any(v not in (None, '') for v in row):
            continue
        if len(row) > len(head) or len(row) <= offset:
            raise ValueError(f'渠道门店数第 {i} 行列数不正确')
        try:
            start = _excel_date(row[0] if dated else None, dated or bool(base.get(PERIODS)))
        except ValueError:
            raise ValueError(f'渠道门店数第 {i} 行请填写生效日期或「{INITIAL}」') from None
        channel = name(row[offset])
        if (start, channel) in seen:
            raise ValueError(f'渠道门店数第 {i} 行同一期渠道重复：{channel}')
        seen.add((start, channel))
        for subject, value in zip(subjects, row[offset+1:]):
            if value is None or (isinstance(value, str) and not value.strip()):
                continue
            if isinstance(value, str) and re.fullmatch(r'[0-9]{1,16}', value.strip()):
                value = int(value)
            if type(value) is float and value.is_integer():
                value = int(value)
            try:
                count(value)
            except ValueError as exc:
                raise ValueError(f'渠道门店数第 {i} 行 {subject}：{exc}') from exc
            groups.setdefault(start, []).append((subject, channel, value))

    # Process chronologically so a new period inherits the preceding imported values.
    work = deepcopy({k: base[k] for k in (KEY, PERIODS) if k in base})
    for start in sorted(groups):
        if period(work, start) is None:
            create = dict(sheet=TITLE, action='addPeriod', value=start)
            edit_counts(work, create)
            yield create
        for subject, channel, value in groups[start]:
            if period(work, start).get(subject, {}).get(channel) == value:
                continue
            change = dict(sheet=TITLE, subject=subject, channel=channel, value=value)
            if start:
                change['effectiveFrom'] = start
                change['previous'] = period(work, start).get(subject, {}).get(channel)
            edit_counts(work, change)
            yield change
