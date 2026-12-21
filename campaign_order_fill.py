"""Match actual order quantities to the current campaign draft without changing it."""
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone

from campaign_timing import window as campaign_window
from order_analysis_source import _name, load_order_facts
from stage_workbook import (
    CONVERTED, DAILY, DIRECT, MAX_COLUMNS, NO_PREORDER, REPORT_QUANTITIES,
    SUMMARY, SUMMARY_FIELDS, _detail_rows, _get, _historical_daily_starts, _is_date, _key,
    _quantity_axis, normalize_generation_names,
)


DAILY_METRICS = (
    (DAILY, 'small', 'small'),
    ('小订期退订进度', 'small_cancel', 'small'),
    (CONVERTED, 'converted', 'launch'),
    (DIRECT, 'direct', 'launch'),
    ('首销期退订进度', 'small_cancel', 'launch'),
)
AMBIGUOUS = '同一代际的多个阶段可能包含该日期'


def _stamp(value):
    return date.fromisoformat(value) if _is_date(value) else None


@dataclass
class Window:
    start: date | None
    end: date | None

    @property
    def valid(self):
        return self.start is not None and self.end is not None and self.start <= self.end

    def may_own(self, day):
        return (self.start is None or self.start <= day) and (self.end is None or self.end >= day)

    @property
    def length(self):
        return (self.end - self.start).days + 1


@dataclass
class Stage:
    key: tuple
    number: int | None
    row: list
    small: Window
    launch: Window
    no_preorder: bool

    def window(self, phase):
        return self.small if phase == 'small' else self.launch

    def may_own(self, day, metric):
        if self.no_preorder and metric in ('small', 'small_cancel', 'converted'):
            return False
        if metric == 'small':
            return self.small.may_own(day)
        if self.number is None:
            return metric == 'small_cancel' and self.small.may_own(day)
        if metric == 'small_cancel':
            # Cancellations between the two reporting windows still belong to this campaign.
            return Window(self.small.start, self.launch.end).may_own(day)
        return self.launch.may_own(day)


def _stages(sheets, records):
    stages = []
    for number, row in enumerate(sheets[SUMMARY]['rows'][1:], 2):
        if _get(row, 0):
            start, end, launch, finish = campaign_window(row)
            stages.append(Stage(_key(row, 1), number, row,
                                Window(_stamp(start), _stamp(end)),
                                Window(_stamp(launch), _stamp(finish)),
                                NO_PREORDER in row[8:10]))
    scheduled = {stage.key for stage in stages}
    for key, start in _historical_daily_starts(sheets[DAILY], scheduled).items():
        # D1 is retained even if its original cell was cleared. Historical data does
        # not establish a launch window or authorize extending this small-order period.
        dates = [stamp for _, row, axes in records[DAILY][key]
                 for stamp, idx in axes.items() if _get(row, idx) is not None]
        stages.append(Stage(key, None, [], Window(_stamp(start), _stamp(max(dates, default=start))),
                            Window(None, None), False))
    return stages


def _records(sheets):
    result = {}
    for name, _, _ in DAILY_METRICS:
        by_key = defaultdict(list)
        last_head = axes = None
        for number, row, head, secondary in _detail_rows(sheets[name]):
            if _get(row, 0) == '总计':
                continue
            if head is not last_head:
                if last_head is not None and name != DAILY:
                    break
                axes = {field: i for i, field in enumerate(head) if _quantity_axis(name, field)}
                last_head = head
            by_key[_key(row, secondary)].append((number, row, axes))
        result[name] = by_key
    return result


def _daily_target(stage, name, records, day, index):
    axis = day.isoformat() if name == DAILY else f'D{index}'
    matches = [(n, row, axes[axis]) for n, row, axes in records if axis in axes]
    if len(matches) > 1 or (not matches and len(records) > 1):
        return None, None, '同一车型阶段的填报位置不唯一'
    if matches:
        number, row, column = matches[0]
        return _get(row, column), {'row':number, 'col':column + 1}, None
    if stage.number is None:
        return None, None, '历史小订记录没有该日期列'
    if index > MAX_COLUMNS - 20:
        return None, None, '日序超出填报表范围'
    location = {'date':axis} if name == DAILY else {'day':index}
    return None, {'model':stage.key[0], 'secondary':stage.key[1], **location}, None


def _item(stage, sheet, field, **kwargs):
    return dict(model=stage.key[0], secondary=stage.key[1], sheet=sheet, field=field,
                before=None, after=None, **kwargs)


def _offer(item, before, value, source, location, *, partial=None):
    item.update(before=before, after=value, source=source)
    if partial:
        item.update(partial=True, reason=partial)
    elif before != value:
        item['edit'] = dict(sheet=item['sheet'], value=value, **location)
    return item


def _ambiguous(stage, peers, day, metric, fact):
    return not fact.get('specific') and any(other is not stage and other.may_own(day, metric) for other in peers)


def _daily_rows(stage, peers, records, facts, today, observed, scope_sheet=None):
    for name, metric, phase in DAILY_METRICS:
        if scope_sheet and name != scope_sheet:
            continue
        if stage.number is None and name != DAILY:
            continue
        if stage.no_preorder and metric != 'direct':
            continue
        window = stage.window(phase)
        item = _item(stage, name, REPORT_QUANTITIES[name])
        if not window.valid:
            yield {**item, 'reason':'阶段起止日期缺失或无效'}
            continue
        end = min(today, window.end)
        if end < window.start:
            continue
        missing = (end - window.start).days + 1
        conflicts = {}
        def source_metric(day):
            return 'cumulative_cancel' if name == '首销期退订进度' and day == window.start else metric
        for day, fields in facts.items():
            source_key = source_metric(day)
            if day < window.start or day > end or source_key not in fields:
                continue
            fact = fields[source_key]
            missing -= 1
            index = (day - window.start).days + 1
            before, location, reason = _daily_target(stage, name, records[name][stage.key], day, index)
            if (source_key == 'cumulative_cancel' and not _owns_cancel_total(stage, peers, fact)
                    or _ambiguous(stage, peers, day, metric, fact)):
                reason = AMBIGUOUS
            if reason:
                conflicts[reason] = conflicts.get(reason, 0) + 1
                continue
            observed.add(day)
            partial = ('当日快照，仅预览' if day == today else
                       '分时数据未覆盖完整日期，仅预览' if fact.get('partial') else None)
            yield _offer({**item, 'date':day.isoformat(), 'day':index}, before,
                         fact['value'], fact['source'], location, partial=partial)
        if missing:
            # Retain filled cells individually so a missing observation cannot make them look empty.
            recorded = set()
            for _, record, axes in records[name][stage.key]:
                for axis, column in axes.items():
                    if _get(record, column) is None:
                        continue
                    index = ((_stamp(axis) - window.start).days + 1 if name == DAILY else int(axis[1:]))
                    if 1 <= index <= (end - window.start).days + 1:
                        recorded.add(index)
            for index in sorted(recorded):
                day = window.start + timedelta(days=index - 1)
                if source_metric(day) in facts.get(day, {}):
                    continue
                before, _, reason = _daily_target(stage, name, records[name][stage.key], day, index)
                missing -= 1
                if reason:
                    conflicts[reason] = conflicts.get(reason, 0) + 1
                else:
                    yield {**item, 'day':index, 'date':day.isoformat(), 'before':before, 'reason':'缺少订单分析实数'}
        if missing:
            yield {**item, 'unfilled':True, 'reason':f'有 {missing} 天缺少订单分析实数'}
        for reason, count in conflicts.items():
            yield {**item, 'reason':f'{reason}（{count} 天）'}


def _sum_window(stage, peers, facts, window, metric):
    used = [(day, fields[metric]) for day, fields in facts.items()
            if window.start <= day <= window.end and metric in fields]
    if len(used) != window.length or any(fact.get('partial') for _, fact in used):
        return None, None, '阶段内的每日数量不完整'
    if any(_ambiguous(stage, peers, day, metric, fact) for day, fact in used):
        return None, None, AMBIGUOUS
    # Keep the terminal source example concise even when every date has a cell reference.
    origin = max(used, key=lambda entry: entry[0])[1]['source']
    return sum(fact['value'] for _, fact in used), f'{window.start} 至 {window.end} 逐日合计（{window.length} 天），末日来源 {origin}', None


def _owns_cancel_total(stage, peers, fact):
    return fact.get('specific') or not any(other is not stage and not other.no_preorder for other in peers)


def _terminal_fact(stage, peers, facts, window, metric):
    if metric == 'small_cancel':
        cum = facts.get(window.end, {}).get('cumulative_cancel')
        # A generation-level cumulative can include another small-order campaign.
        if cum and _owns_cancel_total(stage, peers, cum):
            return cum
    else:
        cum = facts.get(window.end, {}).get('cumulative_' + metric)
        if not cum or cum.get('start') != window.start.isoformat():
            return None
        for other in peers:
            if other is stage or other.number is None or cum.get('specific'):
                continue
            earlier = other.launch.end and other.launch.end < window.start
            later = other.launch.start and other.launch.start > window.end
            if not earlier and not later:
                return None
        return cum
    return None


def _derived_stage_rows(stage, peers, facts, today, observed):
    totals = {}
    for col, metric, window in ((16, 'small', stage.small), (17, 'converted', stage.launch),
                                (20, 'direct', stage.launch)):
        if stage.no_preorder and metric != 'direct':
            continue
        item = _item(stage, SUMMARY, SUMMARY_FIELDS[col - 1], stageTotal=True, derived=True)
        item['before'] = _get(stage.row, col - 1)
        if not window.valid:
            item['reason'] = '阶段起止日期缺失或无效'
        else:
            item['date'] = window.end.isoformat()
            if window.end >= today:
                item['reason'] = '阶段尚未结束'
            else:
                value, source, reason = _sum_window(stage, peers, facts, window, metric)
                if reason:
                    item['reason'] = reason
                else:
                    item.update(after=value, source=source)
                    observed.add(window.end)
        totals[col] = item
        yield item

    gross = _item(stage, SUMMARY, SUMMARY_FIELDS[18], stageTotal=True, derived=True)
    gross['before'] = _get(stage.row, 18)
    parts = [totals[20]] if stage.no_preorder else [totals[17], totals[20]]
    if stage.launch.valid:
        gross['date'] = stage.launch.end.isoformat()
    missing = next((part for part in parts if part['after'] is None), None)
    if missing is None:
        gross['after'] = sum(part['after'] for part in parts)
        gross['source'] = '无小订，总大定取总直接大定' if stage.no_preorder else '总小转大 + 总直接大定'
    else:
        gross['reason'] = missing['reason']
    yield gross


def _stage_rows(stage, peers, facts, today, observed):
    if stage.number is None:
        return
    yield from _derived_stage_rows(stage, peers, facts, today, observed)
    for col, metric in ((22, 'small_cancel'), (26, 'net'), (28, 'lock')):
        if metric == 'small_cancel' and stage.no_preorder:
            continue
        window = stage.launch
        before = _get(stage.row, col - 1)
        item = _item(stage, SUMMARY, SUMMARY_FIELDS[col - 1], stageTotal=True)
        item['before'] = before
        if not window.valid:
            yield {**item, 'reason':'首销阶段起止日期缺失或无效'}
            continue
        item['date'] = window.end.isoformat()
        if metric == 'small_cancel':
            window = Window(stage.small.start, window.end)
            if not window.valid:
                yield {**item, 'reason':'缺少可核对的小订开始日期'}
                continue
        observed.update(day for day, fields in facts.items() if window.start <= day <= min(window.end, today)
                        and metric in fields and not _ambiguous(stage, peers, day, metric, fields[metric]))
        terminal = _terminal_fact(stage, peers, facts, window, metric)
        if terminal and window.end <= today:
            observed.add(window.end)
        if window.end >= today:
            yield {**item, 'reason':'首销阶段尚未结束'}
            continue
        if terminal and not terminal.get('partial'):
            value, source = terminal['value'], terminal['source']
        else:
            value, source, reason = _sum_window(stage, peers, facts, window, metric)
            if reason:
                yield {**item, 'reason':reason}
                continue
        yield _offer(item, before, value, source, {'row':stage.number, 'col':col})


def _source_names(stages, name_key):
    # Resolve names across the full draft. A visible secondary can also be the
    # primary of a hidden model, or the same secondary in an unrelated family.
    owners = defaultdict(set)
    for stage in stages:
        primary, secondary = stage.key
        owners[name_key(primary)].add(('model', primary))
        if secondary and name_key(primary) != name_key(secondary):
            owners[name_key(secondary)].add(('stage', stage.key))
    return owners


def _stage_sources(stage, owners, name_key):
    primary, secondary = stage.key
    broad = primary if owners[name_key(primary)] == {('model', primary)} else None
    exact = secondary if secondary and owners[name_key(secondary)] == {('stage', stage.key)} else None
    return broad, exact


def _stage_facts(raw, broad, exact, stage, peers):
    days = {date.fromisoformat(stamp):dict(fields) for stamp, fields in raw.get(broad, {}).items()}
    for stamp, fields in raw.get(exact, {}).items():
        day = date.fromisoformat(stamp)
        target = days.setdefault(day, {})
        for metric, fact in fields.items():
            if metric in ('cumulative_net', 'cumulative_lock') and _stamp(fact.get('start')) != stage.launch.start:
                continue
            if fact.get('partial'):
                # A partial hourly observation cannot displace a complete, attributable daily count.
                parent = target.get(metric)
                if parent and not parent.get('partial') and not _ambiguous(stage, peers, day, metric, parent):
                    continue
            target[metric] = {**fact, 'specific':True}
    return days


def build_order_preview(tables, directory, as_of=None, scope_stages=None, *, display_names=None, scope_sheet=None):
    """Preview actual quantities for visible stages; ownership checks use all stages."""
    reports = {SUMMARY:('small','launch','net','lock','cancel'), DAILY:('small','cancel'),
               CONVERTED:('launch',), DIRECT:('launch',),
               '小订期退订进度':('cancel',), '首销期退订进度':('cancel',)}
    if scope_sheet is not None and (not isinstance(scope_sheet,str) or scope_sheet not in reports):
        raise ValueError('未知的填报子标签')
    today = as_of or datetime.now(timezone(timedelta(hours=8))).date()
    if isinstance(today, datetime):
        today = today.date()
    if isinstance(today, str):
        today = date.fromisoformat(today)
    result = {'asOf':today.isoformat(), 'dataThrough':None, 'rows':[], 'notes':[]}
    if not tables or scope_stages == set():
        return result
    display_names = display_names or {}
    def name_key(name):
        return _name(display_names.get(name, name))
    tables = normalize_generation_names({'sheets':tables}, display_names)['sheets']
    sheets = {sheet['name']:sheet for sheet in tables}
    records = _records(sheets)
    stages = _stages(sheets, records)
    by_model = defaultdict(list)
    for stage in stages:
        by_model[stage.key[0]].append(stage)
    if display_names and scope_stages is not None:
        present = {stage.key for stage in stages}
        scope_stages = {key if key in present else tuple(display_names.get(v,v) for v in key)
                        for key in scope_stages}
    selected = [stage for stage in stages if scope_stages is None or stage.key in scope_stages]
    if not selected:
        return result
    owners = _source_names(stages, name_key)
    names = {stage.key:_stage_sources(stage, owners, name_key) for stage in selected}
    query = {name for pair in names.values() for name in pair if name}
    # A D1-only source needs a unique launch even when the UI filters its sibling stages out.
    launch_starts = {}
    for stage in selected:
        peers = by_model[stage.key[0]]
        if not stage.launch.valid or sum(peer.key == stage.key for peer in peers) != 1:
            continue
        broad, exact = names[stage.key]
        if exact:
            launch_starts[exact] = stage.launch.start.isoformat()
        if broad and len(peers) == 1:
            launch_starts[broad] = stage.launch.start.isoformat()
    raw, result['notes'] = load_order_facts(directory, query, display_names=display_names,
                                            launch_starts=launch_starts, reports=reports.get(scope_sheet)) if query else ({}, [])
    seen, observed = set(), set()
    rows = result['rows']
    for stage in selected:
        peers = by_model[stage.key[0]]
        if stage.key in seen:
            continue
        seen.add(stage.key)
        if sum(other.key == stage.key for other in peers) > 1:
            rows.append(_item(stage, scope_sheet or SUMMARY, '阶段', reason='车型与日程存在同名重复阶段'))
            continue
        broad, exact = names[stage.key]
        if not broad or (stage.key[1] and name_key(stage.key[0]) != name_key(stage.key[1]) and not exact):
            rows.append(_item(stage, scope_sheet or SUMMARY, '报表归属', reason='代际名称匹配多个对象，已跳过该名称的独立报表'))
        facts = _stage_facts(raw, broad, exact, stage, peers)
        if scope_sheet != SUMMARY:
            rows.extend(_daily_rows(stage, peers, records, facts, today, observed, scope_sheet))
        if scope_sheet in (None,SUMMARY):
            rows.extend(_stage_rows(stage, peers, facts, today, observed))
    if observed:
        result['dataThrough'] = max(observed).isoformat()
    # Physical addresses must be applied before logical edits can insert an axis or row.
    rows.sort(key=lambda r: ('row' not in r.get('edit', {}), r['model'], r['secondary'],
                             r['sheet'], r['field'], r.get('date', '')))
    return result
