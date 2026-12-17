"""Brand channel totals carried by the same edition as the campaign schedule."""
import json
import re

TITLE = '渠道门店数'
BRANDS = ('问界', '智界', '享界', '尊界', '尚界')
KEY = 'channelStores'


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


def edit_counts(data, edit):
    subject = name(edit.get('subject'))
    channel = name(edit.get('channel'))
    if KEY not in data:
        raise ValueError('尚未收到渠道门店数，请先启动新版订单分析并刷新页面')
    stores = data[KEY]
    if subject not in BRANDS and subject not in stores:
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
    left, right = before.get(KEY, {}), after.get(KEY, {})
    for subject in dict.fromkeys([*right, *left]):
        a, b = left.get(subject, {}), right.get(subject, {})
        for field in dict.fromkeys([*b, *a]):
            if a.get(field) != b.get(field):
                yield [TITLE, subject, '修改', field, a.get(field), b.get(field)]


def matrix(stores):
    subjects = list(dict.fromkeys([*BRANDS, *stores]))
    channels = list(dict.fromkeys(key for s in subjects for key in stores.get(s, {})))
    yield ['渠道', *subjects]
    for channel in channels:
        yield [channel, *(stores.get(s, {}).get(channel) for s in subjects)]


def import_edits(base, rows):
    stores = base.get(KEY, {})
    head = next(rows, [])
    if not head or head[0] != '渠道' or len(head) < 2:
        raise ValueError('渠道门店数需要渠道列和品牌列')
    if len(set(head)) != len(head) or any(s not in BRANDS and s not in stores for s in head[1:]):
        raise ValueError('渠道门店数表头含重复或未知品牌')
    seen = set()
    for i, row in enumerate(rows, 2):
        if not any(v not in (None, '') for v in row):
            continue
        if len(row) > len(head):
            raise ValueError(f'渠道门店数第 {i} 行有未命名的列')
        channel = name(row[0])
        if channel in seen:
            raise ValueError(f'渠道门店数第 {i} 行渠道重复：{channel}')
        seen.add(channel)
        for subject, value in zip(head[1:], row[1:]):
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
            if stores.get(subject, {}).get(channel) != value:
                yield dict(sheet=TITLE,subject=subject,channel=channel,value=value)
