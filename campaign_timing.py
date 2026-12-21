"""One campaign timeline. Editing uses planned dates, readers see effective dates."""
from datetime import date

FIELDS = ('盲订开始日期', '配置公开日期', '小订延期至', '首销延期至')
GROUPS = {'blind': (30, 31), 'small': (32,), 'launch': (33,)}
PLANNED = ('原定小订开始', '原定小订结束', '原定首销开始', '原定首销结束', '原定小订天数', '原定首销天数')


def values(row):
    return (row[30:34] + [None] * 4)[:4]


def window(row, *, strict=False):
    start, end, launch, finish = (row[8:12] + [None] * 4)[:4]
    blind, reveal, delay, extra = values(row)
    if not any((blind, reveal, delay, extra)):
        return start, end, launch, finish
    no_small = 'NA' in (start, end)
    if strict:
        if no_small and (blind or reveal or delay):
            raise ValueError('无小订车型不能设置盲订或小订延期')
        if reveal and not blind:
            raise ValueError('请先填写盲订开始日期')
        if blind and reveal and blind >= reveal:
            raise ValueError('配置公开日期须晚于盲订开始日期')
        if delay and (not (blind or start) or not end or not launch or not finish):
            raise ValueError('小订延期前请补齐小订和首销的原定日程')
        if delay and (date.fromisoformat(launch)-date.fromisoformat(end)).days not in (0, 1):
            raise ValueError('小订结束和首销开始须在同一天，零点交接时为相邻两天')
        if delay and delay <= end:
            raise ValueError('小订延期须晚于原定小订结束日期')
    if blind and not no_small:
        start = blind
    if delay and not no_small and end and launch and finish:
        try:
            # A midnight handoff has adjacent calendar dates. Preserve that boundary.
            shift = date.fromisoformat(delay) - date.fromisoformat(end)
            launch = (date.fromisoformat(launch) + shift).isoformat()
            finish = (date.fromisoformat(finish) + shift).isoformat()
        except OverflowError:
            raise ValueError('首销顺延后超出日期范围') from None
        end = delay
    if strict:
        if blind and (not end or blind > end or (reveal and reveal > end)):
            raise ValueError('盲订和配置公开日期须在小订结束前或当天')
        if extra and (not launch or not finish or extra <= finish):
            raise ValueError(f'首销延期须晚于顺延后的首销结束日期 {finish or "（待补齐）"}')
        for left, right in ((start, end), (launch, extra or finish)):
            if left and right and 'NA' not in (left, right):
                days = (date.fromisoformat(right) - date.fromisoformat(left)).days + 1
                if not 1 <= days <= 366:
                    raise ValueError('生效后的小订期和首销期须各为 1 至 366 天')
    return start, end, launch, extra or finish


def effective(row):
    if not any(row[30:34]):
        return row
    result = list(row)
    result[8:12] = window(row)
    for i in (8, 10):
        start, end = result[i:i+2]
        result[12+(i-8)//2] = ((date.fromisoformat(end)-date.fromisoformat(start)).days+1
                               if start and end and 'NA' not in (start,end) else None)
    return result


def project(sheet):
    rows = sheet['rows']
    if not any(any(r[30:34]) for r in rows[1:]):
        return
    rows[0].extend(PLANNED)
    for i, row in enumerate(rows[1:], 1):
        if any(row[30:34]):
            rows[i] = (effective(row) + [None]*4)[:34] + row[8:14]


def restore(sheet):
    rows = sheet['rows']
    if rows[0][34:40] == list(PLANNED):
        del rows[0][34:]
        for row in rows[1:]:
            if len(row) >= 40:
                row[8:14] = row[34:40]
                del row[34:]
                while row and row[-1] is None:
                    row.pop()
    if len(rows[0]) == 30:
        rows[0].extend(FIELDS)
