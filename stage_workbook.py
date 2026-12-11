"""Web-owned campaign schedules, daily orders and historical progress series."""
from bisect import bisect_right
from copy import deepcopy
from datetime import date, datetime, time, timedelta
from io import BytesIO
from itertools import chain
import math
from pathlib import Path
import re
from zipfile import BadZipFile

from openpyxl import Workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.datetime import from_excel

from excel_style import style_header
from generation_names import generation_display_names
from xlsx_input import MAX_BYTES, WorkbookBatch


SUMMARY = '阶段汇总'
DAILY = '小订进度'
LEGACY_SUMMARY = '车型汇总'
LEGACY_DAILY = '小订by天'
RENAMED_SHEETS = {LEGACY_SUMMARY:SUMMARY, LEGACY_DAILY:DAILY}
CONVERTED = '小转大进度'
DIRECT = '直接大定进度'
PRIMARY = '代际名'
SECONDARY = '二级代际名'
SUMMARY_FIELDS = [PRIMARY, SECONDARY, '产品档位', '能源类型', '发布类型', '小订发布时段',
                  '首销发布时段', '留资', '小订开始日期', '小订结束日期', '开始大定日期',
                  '首销结束日期', '小订天数', '首销期天数', None, '总小订', '小订转大定量',
                  '小订转化率', '大定量', '直接大定量', '直接大定占比', '小订后退定', '小订后退定占比',
                  None, None, '首销期净大定', '净大定率', '首销期锁单',
                  '留存大定到锁单率', '大定到锁单率']
PROGRESS_SHEETS = ('小订期退订进度', CONVERTED, DIRECT, '首销期退订进度')
DATE_FIELDS = {'留资', '小订开始日期', '小订结束日期', '开始大定日期', '首销结束日期'}
PREORDER_DATES = ('小订开始日期', '小订结束日期')
NO_PREORDER = 'NA'
RATIOS = {18:(17,16), 21:(20,19), 23:(22,16), 27:(26,16), 29:(28,26), 30:(28,19)}
SUMMARY_INPUTS = {13:(9,10), 14:(11,12), **RATIOS}
COMPUTED = sorted(SUMMARY_INPUTS)
RATE_FIELDS = {'小订转化率', '直接大定占比', '小订后退定占比', '净大定率',
               '留存大定到锁单率', '大定到锁单率'}
MAX_COLUMNS = 1024
MAX_ROWS = 10000
MAX_CELLS = 1200000
DEFAULT_PROGRESS_DAYS = 70
IMPORT_SHEETS = (SUMMARY, DAILY, *PROGRESS_SHEETS)
REPORT_QUANTITIES = {DAILY:'小订量', '小订期退订进度':'小订期退订量', CONVERTED:'小转大量',
                     DIRECT:'直接大定量', '首销期退订进度':'首销期退订量'}
PREORDER_SHEETS = (DAILY,'小订期退订进度',CONVERTED)
SHEET_ALIASES = {**RENAMED_SHEETS, '传播名汇总':SUMMARY, '小订按天':DAILY, '小订期退定进度':'小订期退订进度',
                 '小订转大定进度':'小转大进度',
                 '首销期退定进度':'首销期退订进度'}
HEADER_ALIASES = {
    PRIMARY:('传播名','历史传播名','车型','车型名称'), SECONDARY:('二级代际','发布阶段'),
    '留资':('留资日期',), '小订发布时段':('小订发布时间',), '首销发布时段':('首销发布时间',),
    '小订开始日期':('小订开始','小订开启日期','小订发布日期','小订开始时间'), '小订结束日期':('小订结束','小订截止日期'),
    '开始大定日期':('大定开始日期','首销开始日期','发布日','上市日期'),
    '首销结束日期':('首销期结束日期','首销结束','首销截止日期','首销截止'),
    '小订天数':('小订期天数',), '首销期天数':('首销天数','首销周期天数'),
    '总小订':('小订总量','累计小订','总小订量'), '小订转大定量':('小订转大定','小转大','总小转大','小转大总量'),
    '小订转化率':('小转大率','小订转大定率','小转大转化率'), '大定量':('总大定','大定总量','首销期大定'),
    '直接大定量':('总直接大定','直接大定','直接大定总量'), '直接大定占比':('大定直接占比','直接大定比例'),
    '小订后退定':('小订及首销期退订总数','小订后退订','退订','退订量','总退订'), '小订后退定占比':('小订后退订占比','退订率','退订占比'),
    '首销期净大定':('首销期留存大定','留存大定','净大定'), '净大定率':('留存大定率','首销期留存大定率','首销期净大定率'),
    '首销期锁单':('锁单量',)
}
ALIAS_TO_HEADER = {alias:field for field,aliases in HEADER_ALIASES.items() for alias in aliases}


def _sheet(name, rows):
    return {'name': name, 'rows': rows,
            'headerRows': [i for i,r in enumerate(rows, 1) if r and r[0] == PRIMARY],
            'computed': COMPUTED.copy() if name == SUMMARY else [], 'literalCells': []}


def empty_workbook():
    sheets = [_sheet(SUMMARY, [SUMMARY_FIELDS.copy()]), _sheet(DAILY, [[PRIMARY, SECONDARY]])]
    for name in PROGRESS_SHEETS:
        head = [PRIMARY, *(f'D{i}' for i in range(1, DEFAULT_PROGRESS_DAYS+1)), SECONDARY]
        sheets.append(_sheet(name, [head]))
    return {'sheets': sheets}


def _get(row, index):
    return row[index] if 0 <= index < len(row) else None


def _put(row, index, value):
    if len(row) <= index:
        row.extend([None] * (index + 1 - len(row)))
    row[index] = value


def _trim(row):
    while row and row[-1] is None:
        row.pop()
    return row


def _date(value):
    try:
        if not isinstance(value, str) or len(value) != 10:
            raise ValueError
        return date.fromisoformat(value).isoformat()
    except ValueError:
        raise ValueError('日期须为 YYYY-MM-DD') from None


def _is_date(value):
    if not isinstance(value, str) or not re.fullmatch(r'\d{4}-\d{2}-\d{2}', value):
        return False
    try:
        return bool(date.fromisoformat(value))
    except ValueError:
        return False


def _num(value, *, integer=False):
    if isinstance(value, bool):
        raise ValueError('请输入有效数字')
    try:
        number = float(value)
    except (TypeError, ValueError, OverflowError):
        raise ValueError('请输入有效数字') from None
    if not math.isfinite(number) or number < 0:
        raise ValueError('数字须为有限的非负值')
    if integer and not number.is_integer():
        raise ValueError('数量须为整数')
    return int(number) if number.is_integer() else number


def _text(value):
    if not isinstance(value, str) or len(value) > 1000 or re.search(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', value):
        raise ValueError('文本格式无效或过长')
    return value.strip() or None


def _header(sheet, row_number):
    number = sheet['headerRows'][bisect_right(sheet['headerRows'], row_number) - 1]
    return sheet['rows'][number - 1]


def _key(row, secondary_index):
    return (_get(row,0), _get(row,secondary_index) or '')


class _DailyStages:
    def __init__(self, keys):
        self.by_model = {}
        self.by_stage = {}
        for model, stage in keys:
            if model:
                self.by_model.setdefault(model, set()).add((model,stage))
                if stage:
                    self.by_stage.setdefault(stage, set()).add((model,stage))

    def resolve(self, key, *, single_primary=False):
        model, stage = key
        models = self.by_model.get(model, ())
        aliases = self.by_stage.get(stage or model, set())
        if key in models and (stage or not single_primary):
            return key
        if models and not stage:
            candidates = models | aliases
        elif not model or not stage or model == stage:
            candidates = aliases
        else:
            return key  # An explicit historical pair can be absent from today's roster.
        if len(candidates) == 1:
            return next(iter(candidates))
        if candidates:
            raise ValueError(f'「{stage or model}」对应多个阶段，请填写完整的代际名和二级代际名')
        if not model:
            raise ValueError(f'二级代际「{stage}」找不到所属车型，请核对车型与日程')
        return key


def normalize_daily_identities(data, *, strict=False, resolve_names=None):
    """Resolve stage-only daily observations against this workbook's own schedule."""
    sheets = {s['name']:s for s in data['sheets']}
    daily = sheets.get(DAILY)
    if not daily or SUMMARY not in sheets:
        return data
    roster = _DailyStages(_key(row,1) for row in sheets[SUMMARY]['rows'][1:])
    rows = daily['rows']
    groups = {}
    block_ends = {}
    for block, start in enumerate(daily['headerRows']):
        head = rows[start-1]
        stage_col = head.index(SECONDARY)
        dates = {date:i for i,date in enumerate(head) if _is_date(date)}
        end = daily['headerRows'][block+1]-1 if block+1 < len(daily['headerRows']) else len(rows)
        block_ends[start-1] = end
        for idx in range(start, end):
            key = _key(rows[idx],stage_col)
            if not any(key) or key[0] in ('合计','总计'):
                continue
            try:
                target = roster.resolve(resolve_names(key) if resolve_names else key)
            except ValueError as exc:
                if strict:
                    raise ValueError(f'{DAILY} 第 {idx+1} 行：{exc}') from exc
                continue
            groups.setdefault(target, []).append((key,idx,start-1,dates))

    updated = list(rows)
    renamed = set()
    def rekey_separately(entries, target):
        # Keep each independent observation editable when the saved rows cannot collapse.
        for key,idx,header_index,_ in entries:
            if key != target:
                record = list(rows[idx])
                record[0] = target[0]
                _put(record,rows[header_index].index(SECONDARY),target[1] or None)
                updated[idx] = _trim(record)
                renamed.add(key)

    for target, entries in groups.items():
        if all(key == target for key, *_ in entries):
            continue
        values = {}
        origins = {}
        conflict = False
        for _, idx, _, dates in entries:
            for stamp,col in dates.items():
                value = _get(rows[idx],col)
                if value is None:
                    continue
                if stamp in values and value != values[stamp]:
                    if strict:
                        raise ValueError(f'{DAILY}「{target[0]} / {target[1]}」{stamp} 第 {origins[stamp]+1} 与第 {idx+1} 行的小订量不同，请核对')
                    conflict = True
                    break
                values[stamp], origins[stamp] = value, idx
            if conflict:
                break
        if conflict:
            if resolve_names is None:
                rekey_separately(entries, target)
            continue
        # Prefer the canonical row. Keep other blocks' headers and physical row positions.
        _, keep, header_index, _ = min(entries, key=lambda entry: (len(values.keys() - entry[3].keys()), entry[0] != target))
        head = list(updated[header_index])
        columns = {field:i for i,field in enumerate(head)}
        missing = sorted(values.keys() - columns.keys())
        if len(values) + 2 > MAX_COLUMNS:
            if strict:
                raise ValueError(f'{DAILY}「{target[0]} / {target[1]}」合并后日期列超过上限')
            rekey_separately(entries, target)
            continue
        members = {idx for _,idx,_,_ in entries}
        shared_block = missing and any(i not in members and _get(rows[i],0) not in ('合计','总计')
                                       and any(_key(rows[i],columns[SECONDARY]))
                                       for i in range(header_index+1,block_ends[header_index]))
        if shared_block or len(head) + len(missing) > MAX_COLUMNS:
            # Preserve the original date coverage of every other model in this block.
            if len(updated)+2 > MAX_ROWS:
                if strict:
                    raise ValueError(f'{DAILY} 合并后行数超过上限')
                rekey_separately(entries, target)
                continue
            days = sorted(values)
            updated.extend([[PRIMARY,*days,SECONDARY],[target[0],*(values[d] for d in days),target[1] or None]])
            for key,idx,_,_ in entries:
                updated[idx] = []
                if key != target:
                    renamed.add(key)
            continue
        for stamp in missing:
            columns[stamp] = len(head)
            head.append(stamp)
        updated[header_index] = head
        record = list(rows[keep])
        record[0] = target[0]
        _put(record,columns[SECONDARY],target[1] or None)
        for stamp,value in values.items():
            _put(record,columns[stamp],value)
        for key, idx, _, _ in entries:
            updated[idx] = _trim(record) if idx == keep else []
            if key != target:
                renamed.add(key)
    if not renamed:
        return data
    replacement = {**daily, 'rows':updated}
    _refresh_headers(replacement)
    if 'historicalIdentities' in replacement:
        identities = [key for key in replacement['historicalIdentities'] if tuple(key) not in renamed]
        if identities:
            replacement['historicalIdentities'] = identities
        else:
            replacement.pop('historicalIdentities')
    return {**data,'sheets':[replacement if s is daily else s for s in data['sheets']]}


def _detail_rows(sheet):
    """Legacy blocks use different secondary/date column coordinates in each header."""
    head = []
    for n,row in enumerate(sheet['rows'],1):
        primary = _get(row,0)
        if primary == PRIMARY:
            head = row
            secondary = head.index(SECONDARY)
        elif primary and primary != '合计':
            yield n,row,head,secondary


def _normalize_progress_sheet(sheet, resolve, strict):
    rows = list(sheet['rows'])
    groups = {}
    for n,row,head,col in _detail_rows(sheet):
        key = _key(row,col)
        target = resolve(key)
        groups.setdefault((id(head),target),[]).append((n,head,col,key))
    for (_,target),entries in groups.items():
        if all(key==target for _,_,_,key in entries):
            continue
        first, head, secondary, _ = entries[0]
        merged = list(rows[first-1])
        merged[0] = target[0]
        _put(merged,secondary,target[1] or None)
        conflict = False
        for n,_,_,_ in entries[1:]:
            for col,value in enumerate(rows[n-1]):
                if value is None or not _quantity_axis(sheet['name'],_get(head,col)):
                    continue
                if _get(merged,col) not in (None,value):
                    if strict:
                        raise ValueError(f'{sheet["name"]}「{target[0]} / {target[1]}」{head[col]} 数量冲突，请核对第 {first}、{n} 行')
                    conflict = True
                    break
                _put(merged,col,value)
            if conflict:
                break
        if not conflict:
            rows[first-1] = _trim(merged)
            for n,_,_,_ in entries[1:]:
                rows[n-1] = []
    return dict(sheet,rows=rows) if rows != sheet['rows'] else sheet


def _project_identity_metadata(original, sheet, resolve, roster):
    # Conflicting aliases may remain independently editable in a saved draft.
    if not any(field in original for field in ('historicalIdentities','historicalDayStarts')):
        return sheet
    actual = {_key(row,col) for _,row,_,col in _detail_rows(sheet)}
    for field in ('historicalIdentities','historicalDayStarts'):
        if field not in original:
            continue
        normalized = {}
        for model,stage,*rest in original[field]:
            raw = (model,stage)
            key = raw if raw in actual else resolve(raw)
            if key in actual and key not in roster.by_model.get(key[0],()):
                normalized[(*key,*rest)] = None
        records = list(map(list,normalized))
        if records != sheet.get(field,[]):
            sheet = dict(sheet)
            if records:
                sheet[field] = records
            else:
                sheet.pop(field,None)
    return sheet


def normalize_generation_names(data, display_names, *, strict=False):
    """Project registered aliases onto schedule and observations, preserving physical row positions."""
    if not display_names:
        return data
    summary = next(s for s in data['sheets'] if s['name'] == SUMMARY)
    def mapped(key):
        return tuple(display_names.get(part, part) for part in key)
    origins = {}
    for row in summary['rows'][1:]:
        key = _key(row,1)
        if key[0]:
            origins.setdefault(mapped(key),set()).add(key)
    ambiguous = {key for key,raw in origins.items() if len(raw)>1}
    if strict and ambiguous:
        raise ValueError(f'{SUMMARY}中多个日程行对应同一标准车型阶段，请核对：{sorted(ambiguous)[0]}')
    def identity(key):
        canonical = mapped(key)
        return key if canonical in ambiguous else canonical
    rows = list(summary['rows'])
    for i,row in enumerate(rows[1:],1):
        key = _key(row,1)
        if key[0] and identity(key) != key:
            model,stage = identity(key)
            rows[i] = [model,stage or None,*row[2:]]
    projected = dict(summary,rows=rows) if rows != summary['rows'] else summary
    roster = _DailyStages(_key(row,1) for row in rows[1:])
    alias_names = set(display_names) | set(display_names.values())
    def detail_key(key):
        target = identity(key)
        if any(part in alias_names for part in key):
            try:
                return roster.resolve(target)
            except ValueError:
                if strict:
                    raise
        return target
    results = []
    for sheet in data['sheets']:
        if sheet is summary:
            updated = projected
        elif sheet['name'] == DAILY:
            anchors = {}
            for model,stage,stamp in sheet.get('historicalDayStarts',()):
                key = detail_key((model,stage))
                if key not in roster.by_model.get(key[0],()):
                    anchors.setdefault(key,set()).add(stamp)
            disputed = {key for key,starts in anchors.items() if len(starts)>1}
            if strict and disputed:
                raise ValueError(f'{DAILY}的历史起始日冲突，请核对：{sorted(disputed)[0]}')
            def daily_identity(key):
                return key if detail_key(key) in disputed else identity(key)
            daily = normalize_daily_identities({'sheets':[projected,sheet]},strict=strict,resolve_names=daily_identity)['sheets'][1]
            updated = _project_identity_metadata(sheet,daily,detail_key,roster)
        elif sheet['name'] in PROGRESS_SHEETS:
            progress = _normalize_progress_sheet(sheet,detail_key,strict)
            updated = _project_identity_metadata(sheet,progress,detail_key,roster)
        else:
            updated = sheet
        results.append(updated)
    return dict(data,sheets=results) if any(a is not b for a,b in zip(results,data['sheets'])) else data


def _historical_daily_starts(daily, scheduled):
    """Keep imported D1 stable even if its quantity is later cleared."""
    saved = {(model, stage):stamp for model, stage, stamp in daily.get('historicalDayStarts', ())}
    starts = {}
    for _, row, head, secondary in _detail_rows(daily):
        key = _key(row, secondary)
        if key in scheduled or key[0] == '总计':
            continue
        if key in saved:
            starts[key] = saved[key]
            continue
        dates = (stamp for stamp, value in zip(head, row) if value is not None and value != '' and _is_date(stamp))
        first = min(dates, default=None)
        if first and (key not in starts or first < starts[key]):
            starts[key] = first
    return starts


def anchor_historical_days(data):
    by_name = {s['name']:s for s in data['sheets']}
    daily = by_name.get(DAILY)
    if daily is None or SUMMARY not in by_name:
        return data
    scheduled = {_key(row,1) for row in by_name[SUMMARY]['rows'][1:]}
    starts = [[*key, stamp] for key,stamp in sorted(_historical_daily_starts(daily, scheduled).items())]
    if starts == daily.get('historicalDayStarts', []):
        return data
    replacement = dict(daily)
    if starts:
        replacement['historicalDayStarts'] = starts
    else:
        replacement.pop('historicalDayStarts', None)
    return {**data,'sheets':[replacement if s is daily else s for s in data['sheets']]}


def _normalize_input(sheet, number, col, value):
    if value is None or value == '':
        return None
    title = _get(_header(sheet, number), col - 1)
    name = sheet['name']
    if title in (PRIMARY, SECONDARY) or (name == SUMMARY and col <= 7):
        return _text(value)
    if title in DATE_FIELDS:
        if title in PREORDER_DATES and _is_na(value):
            return NO_PREORDER
        return _date(value)
    if title is None:
        raise ValueError('分隔列不可填写')
    if title in RATE_FIELDS:
        if isinstance(value, str) and value.strip().endswith('%'):
            return _num(value.strip()[:-1])/100
        return _num(value)
    return _num(value, integer=True)


def _is_na(value):
    return isinstance(value, str) and value.strip().upper() in ('NA', 'N/A', '#N/A')


def _na_date_columns(cells, caches, columns):
    marked = set()
    for j in columns:
        cell = cells[j]
        if cell.data_type == 'f':
            value = caches[j].value
            if value is None and re.fullmatch(r'=\s*NA\s*\(\s*\)\s*', str(cell.value), re.I):
                value = NO_PREORDER
        else:
            value = cell.value
        if _is_na(value):
            marked.add(j)
    return marked


def _mark_no_preorder(row, dates, location):
    if any(_get(row,j) not in (None,NO_PREORDER) for j in dates):
        raise ValueError(f'{location}的小订日期同时包含实际日期和 NA，请核对小订开始、结束日期')
    for j in dates:
        _put(row,j,NO_PREORDER)


def _import_scalar(cell, field, epoch):
    value = cell.value
    if isinstance(value, datetime):
        return value.date().isoformat() if field in DATE_FIELDS or value.time() == time.min else value.isoformat()
    if isinstance(value, (time, date)):
        return value.isoformat()
    if field in DATE_FIELDS and isinstance(value, (float, int)) and not isinstance(value, bool):
        parsed = from_excel(value, epoch)
        if isinstance(parsed, datetime):
            return parsed.date().isoformat()
    if cell.data_type == 'e':
        raise ValueError(f'单元格 {cell.coordinate} 含 Excel 错误 {value}')
    if field in DATE_FIELDS and value not in (None,''):
        text = str(value).strip()
        if field == '小订开始日期' and re.match(r'^\d{4}-\d{2}-\d{2}[T ]\d{2}:', text):
            return datetime.fromisoformat(text).date().isoformat()
        match = re.fullmatch(r'(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?',text)
        if match:
            return date(*map(int,match.groups())).isoformat()
        raise ValueError(f'{cell.coordinate} 无法识别日期 {value}')
    return value


def _canonical_sheet_name(raw, scope=None):
    name = raw.strip()
    if scope == 'schedule' and name == '车型与日程': return SUMMARY
    return SHEET_ALIASES.get(name, name)


def _selected_sheet_names(names, scope, included):
    # Legacy workbooks used 小订进度 for a separate D-indexed statistics sheet.
    # Resolve that collision from the directory before opening either worksheet.
    titles = {name.strip() for name in names}
    legacy = bool(titles.intersection((LEGACY_DAILY,'小订按天')))
    return [name for name in names if _canonical_sheet_name(name,scope) in included
            and not (legacy and name.strip()==DAILY)]


def _sheet_sources(names, scope):
    sources = {}
    for raw in names:
        canonical = _canonical_sheet_name(raw,scope)
        if canonical in sources:
            raise ValueError(f'{sources[canonical]} 与 {raw} 同时对应 {canonical}，请核对工作表')
        sources[canonical] = raw
    missing = [name for name in IMPORT_SHEETS if name not in sources] if scope is None else []
    if missing:
        raise ValueError('缺少工作表：'+'、'.join(missing))
    return sources


def _summary_title(cell):
    compact = ''.join(str(cell.value or '').split())
    return ALIAS_TO_HEADER.get(compact,compact)


def _summary_layout(cells, scope, source):
    mapping = {}
    ignored = set()
    included_fields = None
    if scope == 'schedule':
        included_fields = SUMMARY_FIELDS[:12]
    elif scope == 'reporting':
        included_fields = {PRIMARY, SECONDARY} | {SUMMARY_FIELDS[col-1] for col in REPORT_INPUTS}
    for j,cell in enumerate(cells):
        field = str(cell.value or '').strip()
        title = _summary_title(cell)
        if (included_fields is not None and title not in included_fields) or title in ('备注','说明','备注说明','小订待转单','小订待转单占比'):
            ignored.add(j)
            continue
        if not field:
            if j in (23,24): ignored.add(j)
            continue
        if title not in SUMMARY_FIELDS:
            raise ValueError(f'{source} {cell.coordinate} 含未识别字段「{field}」，请核对表头')
        idx = SUMMARY_FIELDS.index(title)
        if idx in mapping.values() and title != '小订开始日期':
            raise ValueError(f'{source} {cell.coordinate} 重复对应字段「{title}」')
        mapping[j] = idx
    if 0 not in mapping.values():
        raise ValueError(f'{source}缺少代际名或车型名称')
    if scope and 1 not in mapping.values():
        raise ValueError('按阶段导入需要二级代际名列')
    return mapping, ignored


def _cached(cell, cache_cell, sheet, numeric):
    if cell.data_type != 'f':
        if cell.data_type == 'e':
            raise ValueError(f'{sheet} {cell.coordinate} 含 Excel 错误 {cell.value}')
        return cell
    if not numeric:
        raise ValueError(f'{sheet} {cell.coordinate} 的公式位于未识别的数值或日期字段，请核对')
    if cache_cell.value is None or cache_cell.data_type == 'e':
        raise ValueError(f'{sheet} {cell.coordinate} 缺少有效的公式结果，请先在 Excel 中重算、保存并核对该单元格')
    if not isinstance(cache_cell.value,(int,float,date,time)) or isinstance(cache_cell.value,bool):
        raise ValueError(f'{sheet} {cell.coordinate} 的公式缓存不是数值或日期，请先核对')
    return cache_cell


def _summary_formula(formula, col, n, mapping):
    """Recognize only equations over the mapped input columns on this row."""
    if not isinstance(formula,str):
        return None
    formula = re.sub(r'\$(?=[A-Z0-9])','',formula.strip().upper())
    formula = re.sub(r'\s*([=/(),+*-])\s*', r'\1', formula)
    refs = {idx+1:get_column_letter(source+1)+str(n) for source,idx in mapping.items()}
    try:
        if col in RATIOS:
            a,b = RATIOS[col]
            division = f'{refs[a]}/{refs[b]}'
            if formula == '='+division:
                return 'derived'
            for fallback,kind in (('0','zero'),('""','blank')):
                if formula in (f'=IFERROR({division},{fallback})',
                               f'=IF({refs[b]}=0,{fallback},{division})'):
                    return kind
        elif col in (13,14):
            a,b = SUMMARY_INPUTS[col]
            if any(formula == f'={refs[b]}-{get_column_letter(j+1)}{n}+1'
                   for j,idx in mapping.items() if idx == a-1):
                return 'derived'
    except KeyError:
        pass  # An input column is absent from this workbook.
    return None


def _legacy_ratio_value(formula, cells, caches, n, source_column, division_error):
    """Read a historical same-row division using its own operands."""
    if not isinstance(formula,str):
        return NotImplemented
    ref = rf'\$?([A-Z]{{1,3}})\$?{n}'
    match = re.fullmatch(rf'=\s*{ref}\s*/\s*{ref}\s*',formula,re.IGNORECASE)
    if not match:
        return NotImplemented
    a,b = (column_index_from_string(column)-1 for column in match.groups())
    if source_column in (a,b) or max(a,b)>=len(cells):
        return NotImplemented
    if division_error:
        return None  # Excel has already determined that this rate is undefined.
    numerator,denominator = caches[a].value,caches[b].value
    if cells[b].value is None or (type(denominator) in (int,float) and denominator==0):
        return None
    if type(denominator) not in (int,float):
        return NotImplemented
    if cells[a].value is None:
        return None
    if type(numerator) not in (int,float):
        return NotImplemented
    return _num(numerator/denominator)


def _summary_row(cells, caches, mapping, ignored, n, epoch, source, full_import=True):
    row = [None] * len(SUMMARY_FIELDS)
    override = set()
    zero_fallback = set()
    pending = {}
    template_only = True
    na_dates = _na_date_columns(cells,caches,(j for j,idx in mapping.items() if idx in (8,9) and j < len(cells)))
    for j,cell in enumerate(cells):
        if cell.value is None or j in ignored:
            continue
        if j not in mapping:
            if not full_import:
                continue
            raise ValueError(f'{source} {cell.coordinate} 所在列有数据但缺少表头，请核对')
        idx = mapping[j]
        col = idx+1
        field = SUMMARY_FIELDS[idx]
        if na_dates and field=='小订天数':
            continue  # No duration applies, including stale Excel formula results.
        cache = caches[j]
        kind = _summary_formula(cell.value,col,n,mapping) if cell.data_type=='f' and col in COMPUTED else None
        division_error = col in RATIOS and cache.data_type=='e' and cache.value=='#DIV/0!'
        if kind=='zero' and col in RATIOS:
            zero_fallback.add(col)
        missing_result = cache.value is None or division_error or (cache.data_type=='str' and cache.value=='')
        if not kind and cell.data_type=='f' and field in RATE_FIELDS and missing_result:
            value = _legacy_ratio_value(cell.value,cells,caches,n,j,division_error)
            if value is not NotImplemented:
                row[idx] = value
                override.add(col)
                if value not in (None,0):
                    template_only = False
                continue
        # Subtracting two empty dates and adding one gives 1 on a template row.
        empty_days = col in (13,14) and cache.value==1
        if not kind or (cache.value not in (None,'',0) and not division_error and not empty_days):
            template_only = False
        if kind and missing_result:
            pending[col] = kind
            continue
        resolved = None if j in na_dates else _cached(cell,cache,source,field in DATE_FIELDS or idx>=12)
        try:
            value = NO_PREORDER if resolved is None else _import_scalar(resolved,field,epoch)
            if field in (PRIMARY,SECONDARY) and value is not None:
                value = _text(value)
            if idx>=12 and value is not None:
                if field in RATE_FIELDS and isinstance(value,str) and value.strip().endswith('%'):
                    value = _num(value.strip()[:-1])/100
                else:
                    value = _num(value,integer=field not in RATE_FIELDS)
            if field == '小订开始日期':
                if value in (None, ''):
                    continue
                if row[idx] is not None and value != row[idx]:
                    raise ValueError('与同一行的另一列小订开始日期不一致')
            row[idx] = value
        except (TypeError,ValueError,OverflowError) as exc:
            raise ValueError(f'{source} {cell.coordinate}「{field}」：{exc}') from exc
        if col in COMPUTED and cell.data_type=='f':
            if not kind:
                override.add(col)
        elif col==30:
            override.add(col)
    if template_only:
        return [],[],[]
    if na_dates:
        _mark_no_preorder(row,(8,9),f'{source}第 {n} 行')
    for col,kind in sorted(pending.items()):
        row[col-1] = _calculated_summary_value(row,col,zero_fallback=kind=='zero')
    for col,(a,b) in RATIOS.items():
        value,numerator,denominator = (row[i-1] for i in (col,a,b))
        if col in zero_fallback and denominator==0 and value==0:
            continue
        if value is not None and (not denominator or numerator is None or
                                 not math.isclose(value,numerator/denominator,rel_tol=1e-9,abs_tol=1e-12)):
            override.add(col)
    for a,b,col in ((9,10,13),(11,12,14)):
        expected = _days(row[a-1],row[b-1])
        if full_import and col-1 not in mapping.values():
            row[col-1] = expected
        elif row[col-1] is not None and row[col-1]!=expected:
            override.add(col)
    return (_trim(row),[f'{n}:{col}' for col in sorted(override)],
            [f'{n}:{col}' for col in sorted(zero_fallback - override)])


def _detail_head(name,cells,epoch,scope=None):
    head = []
    for j,cell in enumerate(cells):
        value = _import_scalar(cell,None,epoch) if name == DAILY else cell.value
        if isinstance(value,str):
            value = value.strip() or None
        if j==0:
            value = PRIMARY
        elif value == SECONDARY or value in HEADER_ALIASES[SECONDARY]:
            value = SECONDARY
        elif name==DAILY:
            if value in ('备注','说明','备注说明','填报说明','注释','总计','合计'):
                value = '备注'
            elif value is not None:
                value = _import_scalar(cell,'留资',epoch)
                if not _is_date(value):
                    raise ValueError(f'{cell.coordinate} 的日期列表头无法识别')
        elif value is not None:
            if name == '首销期退订进度' and value == 'D1(累加小订期退订)':
                value = 'D1'
            day = re.fullmatch(r'(?:[dD]|第)?0*(\d+)天?',str(value))
            if day and int(day[1])>0:
                number = int(day[1])
                if number > MAX_COLUMNS-20:
                    raise ValueError(f'{cell.coordinate} 进度天数超出有效范围')
                value = f'D{number}'
            else:
                value = None
        if value is not None and value in head and not (name == DAILY and value == '备注'):
            raise ValueError(f'{cell.coordinate} 重复对应「{value}」')
        head.append(value)
    if scope and SECONDARY not in head:
        raise ValueError('按阶段导入需要二级代际名列')
    # Reserve the input column positions before adding an implicit stage key.
    if name == DAILY or SECONDARY in head:
        _trim(head)
    if SECONDARY not in head:
        head.append(SECONDARY)
    return head


def _daily_note(cells,label,headers):
    note = isinstance(label,str) and re.match(r'^(?:备注|说明|注)\s*(?:[:：]|$)',label)
    if not (note or label in (None,'') or not headers and label in (DAILY,LEGACY_DAILY,'小订按天','每日小订','小订')):
        return False
    for j,cell in enumerate(cells[1:],1):
        if _get(headers,j) in ('备注','合计') or cell.value is None:
            continue
        if not note or cell.data_type not in ('s','inlineStr'):
            return False
        try:
            float(cell.value.strip().removesuffix('%'))
        except ValueError:
            continue  # An explicitly labeled note may span multiple text cells.
        return False
    return True


def _without_note_columns(row,note_columns):
    return [value for j,value in enumerate(row) if j not in note_columns] if note_columns else row


def _quantity_axis(name, field):
    if name == DAILY:
        return _is_date(field)
    return isinstance(field,str) and re.fullmatch(r'D\d+',field)


def _check_daily_quantity(cell):
    if '%' in (cell.number_format or '') or isinstance(cell.value,str) and cell.value.strip().endswith('%'):
        raise ValueError(f'{cell.coordinate} 是百分比，请填写当日小订数量')


def _read_detail(name,cells,caches,headers,epoch,columns=None, *, mixed_daily=False):
    row = [None] * len(cells)
    if columns is None:
        columns = range(len(cells))
    for j in columns:
        if j >= len(cells):
            continue
        field = _get(headers,j)
        if name == DAILY and field in ('备注','合计'):
            continue
        cell,cache_cell = cells[j],caches[j]
        numeric = field not in (None,PRIMARY,SECONDARY)
        cell = _cached(cell,cache_cell,name,numeric)
        if mixed_daily and cell.value is not None and _is_date(field):
            _check_daily_quantity(cell)
        value = _import_scalar(cell,field,epoch)
        if field in (PRIMARY,SECONDARY) and value is not None:
            try:
                value = _text(value)
            except ValueError as exc:
                raise ValueError(f'{cell.coordinate} 的代际名称无效') from exc
        if value is not None and field is None and _get(cells,0).value:
            raise ValueError(f'{cell.coordinate} 所在列有数据但缺少字段名')
        if numeric and value is not None and field not in DATE_FIELDS and cells[0].value not in ('合计','总计'):
            if name == DAILY and isinstance(value,str) and value.endswith('%'):
                value = _num(value[:-1])/100
            else:
                value = _num(value, integer=name in PROGRESS_SHEETS)
        row[j] = value
    return _trim(row)


def _read_summary(row_pairs, epoch, scope, other_sources, source):
    head, _ = next(row_pairs, ((), ()))
    result = _sheet(SUMMARY, [SUMMARY_FIELDS.copy()])
    if scope == 'reporting':
        fields = {SUMMARY_FIELDS[col-1] for col in REPORT_INPUTS}
        quantities = [j for j,cell in enumerate(head) if _summary_title(cell) in fields]
        if not quantities:
            displayed = {SUMMARY_FIELDS[col-1] for col in BACKFILLED.union(RATIOS, {ORDER_CANCEL_TOTAL})}
            if not other_sources and not any(_summary_title(cell) in displayed for cell in head):
                raise ValueError('填报导入需要阶段汇总字段或逐日数量工作表')
            return result
        # An accompanying schedule with no reported quantities contributes no stage keys.
        mapping = None
    else:
        mapping, ignored = _summary_layout(head,scope,source)
    for n,(cells,caches) in enumerate(row_pairs,2):
        if scope == 'reporting':
            if not any(j < len(cells) and cells[j].value not in (None,'') for j in quantities):
                continue
            if mapping is None:
                mapping, ignored = _summary_layout(head,scope,source)
        row,special,zeros = _summary_row(cells,caches,mapping,ignored,n,epoch,source,full_import=scope is None)
        result['rows'].append(row)
        if scope is None:
            for col in BACKFILLED:
                value = _get(row,col-1)
                if _whole_count(value):
                    result.setdefault('importedTotals', {})[f'{n}:{col}'] = value
        result['literalCells'].extend(special)
        if zeros:
            result.setdefault('zeroFallbackCells',[]).extend(zeros)
    while not result['rows'][-1]:
        result['rows'].pop()
    return result


DAILY_DATE_IMPORT_HINT = '小订进度请按 D1、D2 等日序列填报；完整旧表请使用「数据工具 → 导入小订首销旧表」'
REFERENCE_DATE = '只读日期 '


def _report_day(value):
    label = str(value).strip()
    match = re.fullmatch(r'(?:[dD]|第)?(\d+)天?',label)
    if match:
        digits = match[1].lstrip('0')
        day = int(digits or '0') if len(digits)<=len(str(MAX_COLUMNS-20)) else 0
        if not 1 <= day <= MAX_COLUMNS-20:
            raise ValueError(f'进度天数超出有效范围，日序须为 D1 至 D{MAX_COLUMNS-20}')
        return f'D{day}'
    if re.match(r'^[dD]',label) or re.fullmatch(r'第.+天|[+-]?\d+(?:\.\d+)?',label):
        if label == '第几天':
            return None
        raise ValueError(f'日序「{label}」无效，请填写 D1 至 D{MAX_COLUMNS-20}')
    return None


def _report_entries(name, head, row_pairs, first_number, *, mixed_daily=False):
    """Read day columns by label, including reordered identity and quantity columns."""
    labels = [_summary_title(cell) for cell in head]
    days = {}
    calendar = set()
    for j,cell in enumerate(head):
        try:
            day = _report_day(cell.value)
        except ValueError as exc:
            raise ValueError(f'{name} {cell.coordinate}：{exc}') from exc
        if name == DAILY and str(cell.value).startswith(REFERENCE_DATE):
            day = REFERENCE_DATE + _date(cell.value[len(REFERENCE_DATE):])
        if day:
            if day in days:
                raise ValueError(f'{name} {cell.coordinate} 重复对应「{day}」')
            days[day] = j
        elif isinstance(cell.value,date) or re.match(r'^\d{4}[-/.年]\d',str(cell.value)):
            calendar.add(j)
    quantity = REPORT_QUANTITIES[name]
    long_axis = '日期' if name==DAILY else '第几天'
    long_format = long_axis in labels
    if not days and not long_format:
        return None  # Legacy daily workbooks may have several calendar blocks.
    identities = [label for label in (PRIMARY, SECONDARY) if label in labels] if name == DAILY else [PRIMARY, SECONDARY]
    if not identities:
        raise ValueError(f'{name} 需要代际名或二级代际名')
    required = (*identities,long_axis,quantity) if long_format else identities
    if any(labels.count(label) != 1 for label in required):
        raise ValueError(f'{name} 需要且只能有一列：{"、".join(required)}')
    if days and long_format:
        raise ValueError(f'{name} 混用了日序列和逐行填报格式，请核对表头')
    model_col = labels.index(PRIMARY) if PRIMARY in identities else None
    stage_col = labels.index(SECONDARY) if SECONDARY in identities else None
    if mixed_daily and days and model_col == 0 and min(days.values()) == 1 and stage_col in (None,len(labels)-1):
        raise ValueError('小订进度的表头也可能来自旧统计页。请用填报模板的「代际名、二级代际名、D1…」表头导入逐日数量')
    axes = {j:day for day,j in days.items()}
    if long_format:
        axis_col = labels.index(long_axis)
        axes[labels.index(quantity)] = None
    entries = []
    for n,(cells,caches) in enumerate(row_pairs,first_number+1):
        identity_col = model_col if model_col is not None else stage_col
        if cells[identity_col].value in ('合计','总计'):
            continue
        try:
            if (name == DAILY and _summary_title(cells[identity_col]) == labels[identity_col]
                    and any(cells[j].value==head[j].value for j in axes)):
                raise ValueError('小订进度含重复日序表头，请仅导入一个逐日数量区段')
            if (name in PROGRESS_SHEETS and _summary_title(cells[model_col])==PRIMARY
                    and _summary_title(cells[stage_col])==SECONDARY
                    and any(cells[j].value==head[j].value for j in axes)):
                break  # Later sections of a progress export contain calculated percentages.
            if any(cells[j].value not in (None,'') for j in calendar):
                raise ValueError(DAILY_DATE_IMPORT_HINT if name==DAILY else '进度数量请使用 D1、D2 等日序列')
            filled = [j for j in axes if cells[j].value not in (None,'')
                      and not (isinstance(cells[j].value,str) and not cells[j].value.strip())]
            if not filled:
                continue
            if name==DAILY and long_format:
                raise ValueError(DAILY_DATE_IMPORT_HINT)
            model = _text(_cached(cells[model_col],caches[model_col],name,False).value or '') if model_col is not None else None
            stage = (_text(_cached(cells[stage_col],caches[stage_col],name,False).value or '') or '') if stage_col is not None else ''
            if not model and not (name == DAILY and stage):
                raise ValueError('缺少车型')
            if long_format:
                day = _report_day(_cached(cells[axis_col],caches[axis_col],name,True).value)
                if not day:
                    raise ValueError('第几天须为正整数')
            for j in filled:
                if name == DAILY:
                    _check_daily_quantity(cells[j])
                count = _num(_cached(cells[j],caches[j],name,True).value,integer=True)
                entries.append(((model,stage),n,day if long_format else axes[j],count))
        except (ValueError,TypeError,OverflowError) as exc:
            raise ValueError(f'{name} 第 {n} 行：{exc}') from exc
    return entries


def _read_workbook_sheets(path_or_bytes, scope=None, display_names=None):
    names = display_names or {}
    if isinstance(path_or_bytes, bytes):
        raw = path_or_bytes
    else:
        path = Path(path_or_bytes)
        if path.stat().st_size > MAX_BYTES:
            raise ValueError('历史文件超过 8MB')
        raw = path.read_bytes()
    included = (SUMMARY,) if scope == 'schedule' else IMPORT_SHEETS
    try:
        batch = WorkbookBatch([{}])
        book, cached = batch.open_selected(raw, select_sheets=lambda names: _selected_sheet_names(names,scope,included))
    except (BadZipFile, KeyError, SyntaxError, OSError) as exc:
        raise ValueError('无法读取历史 XLSX 工作簿') from exc
    try:
        sources = _sheet_sources(book.sheetnames,scope)
        if scope == 'schedule' and not sources:
            raise ValueError('请导入包含「车型与日程」的工作簿')
        if scope == 'reporting' and not sources:
            raise ValueError('请选择包含可填写数量的工作表')
        result = []
        stages_by_model = {}
        daily_stages = None
        for name in included:
            if name not in sources:
                continue
            ws = book[sources[name]]
            cached_ws = cached[sources[name]]
            mixed_daily = (name == DAILY and ws.title.strip() == DAILY
                           and sources.get(SUMMARY,'').strip() in (LEGACY_SUMMARY,'传播名汇总'))
            progress = name in PROGRESS_SHEETS
            section_headers = {PRIMARY, *HEADER_ALIASES[PRIMARY]} if progress else set()
            row_pairs = batch.worksheet_value_rows(ws, cached_ws, MAX_ROWS, MAX_COLUMNS, MAX_CELLS, section_headers)
            if name == SUMMARY:
                result.append(_read_summary(row_pairs,book.epoch,scope,len(sources)>1,ws.title))
                if scope is None:
                    for row in result[-1]['rows'][1:]:
                        model, stage = (names.get(v,v) for v in _key(row,1))
                        if model:
                            stages_by_model.setdefault(model,set()).add(stage)
                    daily_stages = _DailyStages((model,stage) for model,stages in stages_by_model.items() for stage in stages)
                continue
            if scope == 'reporting':
                prefix = []
                for first in row_pairs:
                    prefix.append(first)
                    if any(c.value is not None for c in first[0]) and not (
                        name==DAILY and _daily_note(first[0],first[0][0].value,[])
                    ):
                        break
                head = prefix[-1][0] if prefix else ()
                # Alias headers such as 车型 are also valid model names in data rows.
                # Only the reserved canonical identity can delimit a block by itself.
                if head and head[0].value==PRIMARY:
                    section_headers.intersection_update({PRIMARY})
                else:
                    section_headers.clear()
                entries = _report_entries(name, head, row_pairs, len(prefix),mixed_daily=mixed_daily)
                if entries is not None:
                    result.append({'name':name, 'entries':entries,
                                   'singlePrimary':name == DAILY and all(_summary_title(c) != SECONDARY for c in head)})
                    continue
                row_pairs = chain(prefix,row_pairs)
            rows, headers = [], []
            source_headers = []
            quantity_axes = None
            quantity_columns = None
            note_columns = set()
            implicit_stage = False
            stage_as_first = False
            for n,(cells, cache_cells) in enumerate(row_pairs, 1):
                raw_label = cells[0].value if cells else None
                label = raw_label.strip() if isinstance(raw_label,str) else raw_label
                is_head = label in (PRIMARY,*HEADER_ALIASES[PRIMARY]) or (label=='小订' and name==DAILY)
                if name == DAILY and cells and _summary_title(cells[0]) == SECONDARY:
                    is_head = any(isinstance(c.value,date) or re.match(r'^\d{4}[-/.年]\d',str(c.value)) for c in cells[1:])
                if is_head and headers and name==DAILY and scope=='reporting' and label not in (PRIMARY,'小订'):
                    is_head = any(isinstance(c.value,date) or re.match(r'^\d{4}[-/.年]\d',str(c.value))
                                  for c in cells[1:])
                if ((name==DAILY and _daily_note(cells,label,source_headers)) or
                        (headers and label in ('合计','总计'))):
                    continue
                try:
                    if is_head:
                        if mixed_daily and scope is None and any(re.fullmatch(r'[Dd][1-9]\d*',str(c.value).strip()) for c in cells[1:]):
                            raise ValueError('整表迁入需要「小订by天」或使用自然日期列的「小订进度」，请核对工作表')
                        headers = _detail_head(name,cells,book.epoch,scope)
                        stage_as_first = name == DAILY and _summary_title(cells[0]) == SECONDARY
                        implicit_stage = scope is None and not any(_summary_title(cell) == SECONDARY for cell in cells)
                        width = max((j+1 for j,c in enumerate(cells) if c.value is not None),default=0)
                        source_headers = headers[:width]
                        if name == DAILY:
                            note_columns = {j for j,title in enumerate(headers) if title == '备注'}
                        if scope=='reporting':
                            quantity_axes = [j for j,title in enumerate(source_headers) if _quantity_axis(name,title)]
                            quantity_columns = [0,headers.index(SECONDARY),*quantity_axes]
                        elif progress:
                            quantity_columns = [j for j,field in enumerate(source_headers) if field is not None]
                        rows.append(_without_note_columns(headers,note_columns))
                    elif not headers:
                        raise ValueError('第一行须包含代际名或车型表头')
                    else:
                        if quantity_axes is not None and not any(j < len(cells) and cells[j].value not in (None,'') for j in quantity_axes):
                            row = []
                        elif name==DAILY and scope=='reporting':
                            raise ValueError(DAILY_DATE_IMPORT_HINT)
                        else:
                            row = _read_detail(name,cells,cache_cells,source_headers,book.epoch,quantity_columns,
                                               mixed_daily=mixed_daily)
                        model = _get(row,0)
                        known = stages_by_model.get(names.get(model,model),())
                        if name == DAILY and daily_stages and implicit_stage and model:
                            daily_stages.resolve((names.get(model,model),''), single_primary=True)
                        if stage_as_first and model:
                            row[0] = None
                            _put(row,headers.index(SECONDARY),model)
                        elif known and not _get(row,headers.index(SECONDARY)):
                            if len(known) == 1:
                                stage = next(iter(known))
                                if stage and name != DAILY:
                                    _put(row,headers.index(SECONDARY),stage)
                            elif implicit_stage or '' not in known:
                                raise ValueError(f'「{model}」对应多个阶段，请补齐二级代际名')
                        if name == DAILY and not any(_key(row,headers.index(SECONDARY))) and any(v is not None for v in row):
                            raise ValueError('每日数量尚未填写车型')
                        rows.append(_without_note_columns(row,note_columns))
                except (ValueError,TypeError,OverflowError) as exc:
                    raise ValueError(f'{ws.title} 第 {n} 行：{exc}') from exc
            while rows and not rows[-1]:
                rows.pop()
            if not rows or not rows[0] or rows[0][0] != PRIMARY:
                raise ValueError(f'{ws.title} 缺少代际名表头')
            sheet = _sheet(name, rows)
            for idx in sheet['headerRows']:
                head = rows[idx - 1]
                if name != SUMMARY and (SECONDARY not in head or
                                        (name in PROGRESS_SHEETS and not any(_quantity_axis(name,title) for title in head))):
                    raise ValueError(f'{ws.title} 第 {idx} 行的表头无法识别')
            result.append(sheet)
        return result
    finally:
        book.close()
        cached.close()


def import_workbook(path_or_bytes, *, display_names=None):
    """Explicit migration of a complete workbook."""
    data = {'sheets':_read_workbook_sheets(path_or_bytes,display_names=display_names)}
    result = (normalize_generation_names(data,display_names,strict=True) if display_names else
              normalize_daily_identities(data,strict=True))['sheets']
    keys = {_key(row,1) for row in result[0]['rows'][1:]}
    for sheet in result[1:]:
        historic = {_key(row,idx) for _,row,_,idx in _detail_rows(sheet)} - keys
        if historic:
            sheet['historicalIdentities'] = [list(key) for key in sorted(historic)]
    return backfill_totals({'sheets': result})


def _days(start, end):
    if not start or not end or NO_PREORDER in (start,end):
        return None
    count = (date.fromisoformat(end) - date.fromisoformat(start)).days + 1
    return count


def _calculated_summary_value(row, col, *, zero_fallback=False):
    values = [_get(row,i-1) for i in SUMMARY_INPUTS[col]]
    if col in (13,14):
        return _days(*values)
    if not all(isinstance(value,(int,float)) for value in values):
        return None
    amount,total = values
    if total:
        return amount/total
    return 0 if zero_fallback else None


def _summary_calculate(sheet, n, changed):
    row = sheet['rows'][n-1]
    for col in COMPUTED:
        coord = f'{n}:{col}'
        if changed.intersection(SUMMARY_INPUTS[col]) and coord not in sheet['literalCells']:
            _put(row,col-1,_calculated_summary_value(row,col,zero_fallback=coord in sheet.get('zeroFallbackCells',())))
            changed.add(col)


def _locations(sheet, primary, secondary, section=None):
    rows = sheet['rows']
    for i,start in enumerate(sheet['headerRows']):
        if section is not None and i + 1 != section:
            continue
        header = rows[start - 1]
        secondary_idx = header.index(SECONDARY)
        end = sheet['headerRows'][i+1]-1 if i+1<len(sheet['headerRows']) else len(rows)
        for j in range(start,end):
            if _get(rows[j],0) == primary and (_get(rows[j],secondary_idx) or '') == secondary:
                yield j, start, end


def _refresh_headers(sheet):
    sheet['headerRows'] = [n for n,row in enumerate(sheet['rows'],1) if _get(row,0) == PRIMARY]


def _add_axis(sheet, start, end, label):
    rows = sheet['rows']
    head = rows[start-1]
    if label in head:
        return head.index(label)
    idx = head.index(SECONDARY)
    if sheet['name'] == DAILY:
        idx = next((j for j,v in enumerate(head[:idx]) if _is_date(v) and v > label), idx)
    elif label.startswith('D'):
        idx = next((j for j,v in enumerate(head[:idx]) if isinstance(v,str) and re.fullmatch(r'D\d+',v) and int(v[1:])>int(label[1:])),idx)
    if len(head) >= MAX_COLUMNS:
        raise ValueError('日期或进度列超过上限')
    for row in rows[start-1:end]:
        if len(row) > idx:
            row.insert(idx,None)
    head[idx] = label
    return idx


# One-based columns of the review sheet backed by reported quantities.
PROGRESS_TOTALS = {CONVERTED:17, DIRECT:20}
BACKFILLED = {16, 17, 19, 20}
REPORT_INPUTS = {26, 28}
ORDER_CANCEL_TOTAL = 22
REVIEW_COLUMNS = BACKFILLED | REPORT_INPUTS | {ORDER_CANCEL_TOTAL}
REPORT_LABELS = {17:'总小转大', 20:'总直接大定', 19:'总大定', ORDER_CANCEL_TOTAL:'小订及首销期退订总数'}
REPORT_COLUMN_ORDER = (1, 2, 16, 17, 18, 20, 19, 21, 22, 23, 26, 27, 28, 29, 30)
PREORDER_TOTAL_COLUMNS = {16,17,22}


def _summary_import_edits(target, source, scope, display_names):
    records = {}
    for n,row in enumerate(target['rows'][1:],2):
        key = tuple(display_names.get(v,v) for v in _key(row,1))
        records.setdefault(key,[]).append((n,row))
    next_row = len(target['rows'])+1
    columns = range(1,13) if scope=='schedule' else sorted(REPORT_INPUTS)
    seen = set()
    for row in source['rows'][1:]:
        if not row:
            continue
        key = _key(row,1)
        if not key[0] or key in seen or len(records.get(key,[]))>1:
            raise ValueError(f'{SUMMARY}中的车型与二级代际缺失或重复：{key}')
        seen.add(key)
        if key in records:
            n, current = records[key][0]
        elif scope=='schedule':
            n, current = next_row, []
            next_row += 1
        else:
            raise ValueError(f'请先在车型与日程中建立阶段：{key}')
        for col in columns:
            value = _get(row,col-1)
            if value is None or value == _get(current,col-1):
                continue
            if scope=='reporting' and col in PREORDER_TOTAL_COLUMNS and NO_PREORDER in current[8:10]:
                raise ValueError(f'{key[0]} {key[1]} 为无小订阶段，不能填报「{SUMMARY_FIELDS[col-1]}」')
            yield dict(sheet=SUMMARY,row=n,col=col,value=value)


def _report_import_edits(target, source, stages, display_names):
    daily = source['name']==DAILY
    def quantity_rows(sheet):
        for block,start in enumerate(sheet['headerRows']):
            if block and not daily:
                break
            end = sheet['headerRows'][block+1]-1 if block+1<len(sheet['headerRows']) else len(sheet['rows'])
            head = sheet['rows'][start-1]
            secondary = head.index(SECONDARY)
            axes = {label:i for i,label in enumerate(head) if _quantity_axis(sheet['name'],label)}
            for n in range(start+1,end+1):
                row = sheet['rows'][n-1]
                if _get(row,0) not in (None,'合计'):
                    yield _key(row,secondary),n,row,axes
                elif _get(row,0) is None and any(_get(row,i) is not None for i in axes.values()):
                    raise ValueError(f'{sheet["name"]} 第 {n} 行缺少车型')
    def wide_entries(sheet):
        for key,n,row,axes in quantity_rows(sheet):
            for axis,i in axes.items():
                value = _get(row,i)
                if value is not None:
                    yield key,n,axis,value

    roster = _DailyStages(stages)
    alias_names = set(display_names) | set(display_names.values())
    def register_key(raw_key, single_primary=False):
        key = tuple(display_names.get(v,v) for v in raw_key)
        if daily or any(part in alias_names for part in raw_key):
            return roster.resolve(key,single_primary=single_primary)
        return key
    current = {}
    for key,n,row,axes in quantity_rows(target):
        if any(part in alias_names for part in key):
            try:
                key = register_key(key)
            except ValueError:
                pass  # Unrelated ambiguous historical rows can still be edited by physical row.
        current.setdefault(key,[]).append((n,row,axes))
    seen = {}
    entries = source['entries'] if 'entries' in source else wide_entries(source)
    for input_key,source_row,axis,value in entries:
        where = f'{source["name"]} 第 {source_row} 行「{" / ".join(filter(None,input_key))}」'
        try:
            key = register_key(input_key,source.get('singlePrimary',False))
        except ValueError as exc:
            raise ValueError(f'{where}：{exc}') from exc
        if key not in stages:
            raise ValueError(f'{where} 找不到车型阶段，请核对车型与日程')
        stage_rows = stages.get(key,[])
        if len(stage_rows)>1:
            raise ValueError(f'{where} 在车型与日程中匹配多条记录，请核对重复阶段')
        no_orders = stage_rows and NO_PREORDER in stage_rows[0][8:10]
        if daily:
            if axis.startswith(REFERENCE_DATE):
                stamp = axis[len(REFERENCE_DATE):]
                original = {_get(r,a[stamp]) for _,r,a in current.get(key,[]) if stamp in a}
                if original - {None} == {value}:
                    continue
                raise ValueError(f'{where} 的 {stamp} 是只读日期。请核对小订开始日期后按日序导入')
            if _is_date(axis):
                raise ValueError(f'{where}：{DAILY_DATE_IMPORT_HINT}')
            if no_orders:
                raise ValueError(f'{where} 为无小订阶段，不能填报小订量')
            start = _get(stage_rows[0],8)
            if not _is_date(start):
                raise ValueError(f'{where} 请先在车型与日程中填写小订开始日期，再导入 {axis}')
            try:
                axis = (date.fromisoformat(start) + timedelta(days=int(axis[1:])-1)).isoformat()
            except OverflowError as exc:
                raise ValueError(f'{where} 的 {axis} 超出可用日期范围') from exc
        matches = [(n,r,a[axis]) for n,r,a in current.get(key,[]) if axis in a]
        if (key,axis) in seen:
            previous,previous_key = seen[key,axis]
            if previous == value and (daily or previous_key != input_key):
                continue
            raise ValueError(f'{where} 的 {axis} 匹配多条记录，请核对同一车型阶段的重复填报')
        seen[key,axis] = (value,input_key)
        if len(matches)>1:
            if daily and {_get(r,col) for _,r,col in matches} - {None} == {value}:
                continue  # Unchanged export of already reconciled observations.
            raise ValueError(f'{source["name"]} {key} {axis} 匹配多条记录，请在页面明细里定位')
        if not matches and len(current.get(key,[]))>1:
            raise ValueError(f'{source["name"]} {key} {axis} 匹配多条记录，请在页面明细里定位')
        if matches:
            n, old, col = matches[0]
            if _get(old,col)==value:
                continue
        if no_orders and source['name'] in PREORDER_SHEETS:
            raise ValueError(f'{source["name"]} 第 {source_row} 行为无小订阶段，不能填报{REPORT_QUANTITIES[source["name"]]}')
        if matches:
            yield dict(sheet=source['name'],row=n,col=col+1,value=value)
        else:
            # A previously absent axis may require inserting a date/day column.
            location = {'date':axis} if daily else {'day':int(axis[1:])}
            yield dict(sheet=source['name'],model=key[0],secondary=key[1],value=value,**location)


def module_import_edits(data, raw_bytes, scope, *, display_names=None):
    """Merge populated, writable cells by stage and date/day into the active draft."""
    if scope not in ('schedule','reporting'):
        raise ValueError('未知的导入模块')
    data = normalize_generation_names(data,display_names)
    current = {sheet['name']:sheet for sheet in data['sheets']}
    stages = {}
    for row in current[SUMMARY]['rows'][1:]:
        key = _key(row,1)
        stages.setdefault(key,[]).append(row)
    fixed, additions = [], []
    for source in _read_workbook_sheets(raw_bytes, scope, display_names):
        name = source['name']
        if name == SUMMARY and display_names:
            source = normalize_generation_names({'sheets':[source]},display_names,strict=True)['sheets'][0]
        changes = (_summary_import_edits(current[name],source,scope,display_names or {}) if name==SUMMARY else
                   _report_import_edits(current[name],source,stages,display_names or {}))
        for edit in changes:
            (additions if 'model' in edit else fixed).append(edit)
            if len(fixed)+len(additions)>20000:
                raise ValueError('单次最多导入 20000 个更改，请拆分工作簿')
    # Keep physical row/column edits ahead of series inserts that shift coordinates.
    return fixed + additions


def _quantity_records(sheet):
    """Only one physical quantity row may own a total for each stage."""
    records = {}
    for _,row,head,secondary in _detail_rows(sheet):
        key = _key(row,secondary)
        records[key] = None if key in records else (head,row)
    return records


def _whole_count(value):
    return type(value) is int and value >= 0 or type(value) is float and value >= 0 and value.is_integer()


def _daily_sum(record, stage):
    if record is None or NO_PREORDER in stage[8:10]:
        return None
    head,row = record
    columns = [(day, _get(row,j)) for j,day in enumerate(head) if _is_date(day)]
    filled = {day:amount for day,amount in columns if amount is not None}
    if not filled or not all(_whole_count(amount) for amount in filled.values()):
        return None
    first,last = _get(stage,8),_get(stage,9)
    if first and last:
        complete = min(filled)==first and max(filled)==last and len(filled)==_days(first,last)
    else:
        complete = not first and not last and len(filled)==len(columns)
    return sum(filled.values()) if complete else None


def _progress_counts(record, length):
    if record is None or not length or length < 1:
        return None
    head, row = record
    amounts = {int(day[1:]): value for day, value in zip(head, row)
               if value is not None and _quantity_axis(CONVERTED, day)}
    if len(amounts) == length and min(amounts) == 1 and max(amounts) == length and all(_whole_count(value) for value in amounts.values()):
        return amounts
    return None


def _observed_totals(sheets, *, include_cancellations=False):
    progress_totals = dict(PROGRESS_TOTALS)
    if include_cancellations:
        # Launch D1 already includes cancellations through the first launch day.
        progress_totals['首销期退订进度'] = ORDER_CANCEL_TOTAL
    sources = {name:_quantity_records(sheets[name]) for name in (DAILY,*progress_totals)}
    stages = {}
    for n,row in enumerate(sheets[SUMMARY]['rows'][1:],2):
        key = _key(row,1)
        if key[0]:
            stages[key] = None if key in stages else (n,row)
    totals = {}
    for key,stage in stages.items():
        if stage is None:
            continue
        n,row = stage
        no_preorder = NO_PREORDER in row[8:10]
        amounts = {16:_daily_sum(sources[DAILY].get(key),row)}
        length = _days(_get(row,10),_get(row,11))
        for name,col in progress_totals.items():
            if not no_preorder or name == DIRECT:
                counts = _progress_counts(sources[name].get(key),length)
                if counts is not None:
                    amounts[col] = sum(counts.values())
        direct = amounts.get(20)
        if direct is not None:
            if no_preorder:
                amounts[19] = direct
            elif amounts.get(17) is not None:
                amounts[19] = amounts[17] + direct
        totals[n] = {col:value for col,value in amounts.items() if value is not None}
    return totals


def review_daily_totals(data):
    sheets = {s['name']:s for s in data['sheets']}
    return _observed_totals(sheets, include_cancellations=True)


def _reconcile_totals(sheets, previous=None):
    summary = sheets[SUMMARY]
    current = _observed_totals(sheets)
    historical_reports = set(summary.get('reportedTotals', ()))
    overrides = set(summary.get('adminTotals', ()))
    after_edit = previous is not None
    previous = previous or {}
    for n in previous.keys() | current.keys():
        row = summary['rows'][n-1]
        changed = set()
        before,after = previous.get(n,{}),current.get(n,{})
        for col in before.keys() | after.keys():
            historical_reports.discard(f'{n}:{col}')
            if f'{n}:{col}' in overrides:
                continue
            value = _get(row,col-1)
            # Old drafts may still have an independent total when the final missing day is filled.
            if col not in before and col in after and _whole_count(value) and (after_edit or value != after[col]):
                summary.setdefault('importedTotals', {}).setdefault(f'{n}:{col}', value)
            # When evidence disappears, clear a formerly calculated total. Historical
            # totals without a complete source are outside both sets and stay intact.
            if value != after.get(col):
                _put(row,col-1,after.get(col))
                changed.add(col)
        _summary_calculate(summary,n,changed)
    if historical_reports:
        summary['reportedTotals'] = sorted(historical_reports)
    else:
        summary.pop('reportedTotals',None)


def prune_progress_data(data):
    """Project old workbook payloads onto the supported sheets without changing the input."""
    sheets = []
    for sheet in data['sheets']:
        name = sheet['name']
        if name not in IMPORT_SHEETS:
            continue
        if name == SUMMARY and sheet['computed'] != COMPUTED:
            sheet = {**sheet, 'computed':COMPUTED.copy()}
        if name in PROGRESS_SHEETS:
            rows = sheet['rows']
            head = rows[0]
            days = [i for i,field in enumerate(head) if _quantity_axis(name,field)]
            columns = [head.index(PRIMARY), *days, head.index(SECONDARY)]
            quantity_end = sheet['headerRows'][1]-1 if len(sheet['headerRows']) > 1 else len(rows)
            if columns != list(range(len(head))) or quantity_end != len(rows):
                rows = [_trim([_get(row,i) for i in columns]) for row in rows[:quantity_end]]
            sheet = {'name':name, 'rows':rows, 'headerRows':[1], 'computed':[], 'literalCells':[],
                     **({'historicalIdentities':sheet['historicalIdentities']} if sheet.get('historicalIdentities') else {})}
        sheets.append(sheet)
    return {**data, 'sheets':sheets}


def backfill_totals(data):
    data = anchor_historical_days(prune_progress_data(data))
    sheets = {sheet['name']:sheet for sheet in data['sheets']}
    _reconcile_totals(sheets)
    return data


def _series_edit(sheet, edit):
    rows = sheet['rows']
    primary = _text(edit.get('model'))
    if not primary or primary in (PRIMARY, '合计'):
        raise ValueError('请选择有效车型')
    secondary = _text(edit.get('secondary') or '') or ''
    daily = sheet['name'] == DAILY
    section = None if daily else edit.get('section',1)
    if not daily and (type(section) is not int or not 1 <= section <= len(sheet['headerRows'])):
        raise ValueError('请选择有效的进度分区')
    if daily:
        label = _date(edit.get('date'))
    else:
        day = edit.get('day')
        if type(day) is not int or not 1 <= day <= MAX_COLUMNS-20:
            raise ValueError('进度天数超出有效范围')
        label = f'D{day}'
    found = list(_locations(sheet,primary,secondary,section))
    if len(found)>1:
        raise ValueError('车型和二级代际匹配到多行，请在表格里定位具体记录')
    if not found and edit.get('value') in ('', None):
        return
    if found:
        j,start,end = found[0]
    elif daily:
        if len(rows)==1:
            start = 1
        else:
            start = len(rows)+1
            rows.append([PRIMARY,SECONDARY])
        row = [primary]
        _put(row,rows[start-1].index(SECONDARY),secondary or None)
        rows.append(row)
        j, end = len(rows)-1,len(rows)
    else:
        start = sheet['headerRows'][section-1]
        end = sheet['headerRows'][section]-1 if section<len(sheet['headerRows']) else len(rows)
        j = end
        while j>start and not _get(rows[j-1],0):
            j -= 1
        row = [primary]
        head = rows[start-1]
        _put(row,head.index(SECONDARY),secondary or None)
        rows.insert(j,row)
        end += 1
    _refresh_headers(sheet)
    col = _add_axis(sheet,start,end,label)
    _put(rows[j],col,_normalize_input(sheet,j+1,col+1,edit['value']))


def _update_dependents(sheets, source, n, before):
    after = source['rows'][n-1]
    old_key, new_key = _key(before,1), _key(after,1)
    if not old_key[0] or old_key == new_key:
        return
    matches = [(row,idx) for sheet in sheets.values() if sheet is not source
               for _,row,_,idx in _detail_rows(sheet) if _key(row,idx) == old_key]
    if not matches:
        return
    competing_keys = {_key(row,1) for j,row in enumerate(source['rows'][1:],2) if j != n}
    if old_key in competing_keys or not new_key[0] or new_key in competing_keys:
        raise ValueError('该车型已有每日记录，无法清空或改为重复的代际与二级代际')
    for row,idx in matches:
        _put(row,0,new_key[0])
        _put(row,idx,new_key[1] or None)


def _delete_model(sheets, name, previous):
    if not isinstance(name, str) or not name or not any(
            _get(row,0)==name for row in sheets[SUMMARY]['rows'][1:]):
        raise ValueError('车型与日程中找不到要删除的车型')
    for sheet in sheets.values():
        rows = []
        positions = {}
        for n,row in enumerate(sheet['rows'],1):
            if _get(row,0)!=name:
                rows.append(row)
                positions[n] = len(rows)
        sheet['rows'] = rows
        _refresh_headers(sheet)
        if 'importedTotals' in sheet:
            totals = {}
            for address, value in sheet['importedTotals'].items():
                n, col = map(int,address.split(':'))
                if n in positions:
                    totals[f'{positions[n]}:{col}'] = value
            if totals:
                sheet['importedTotals'] = totals
            else:
                del sheet['importedTotals']
        for field in ('literalCells','reportedTotals','adminTotals','derivedCells','zeroFallbackCells'):
            if field in sheet:
                coords = (value.split(':') for value in sheet[field])
                sheet[field] = [f'{positions[int(n)]}:{col}' for n,col in coords if int(n) in positions]
        for field in ('historicalIdentities','historicalDayStarts'):
            if field in sheet:
                sheet[field] = [key for key in sheet[field] if key[0]!=name]
        if sheet['name']==SUMMARY:
            previous = {positions[n]:values for n,values in previous.items() if n in positions}
    return previous


def apply_edits(data, edits, *, observe=None, display_names=None):
    if not isinstance(edits,list) or len(edits)>20000:
        raise ValueError('单次最多修改 20000 个单元格')
    result = backfill_totals(deepcopy(normalize_generation_names(data,display_names)))
    if not edits:
        return result
    sheets = {s['name']:s for s in result['sheets']}
    previous = _observed_totals(sheets)
    schedule_identity_changed = False
    alias_names = set(display_names or {}) | set((display_names or {}).values())
    roster = None
    for edit in edits:
        if not isinstance(edit,dict) or not isinstance(edit.get('sheet'),str) or 'value' not in edit:
            raise ValueError('修改记录缺少表名或值')
        if edit['sheet'] in RENAMED_SHEETS:
            edit = {**edit, 'sheet':RENAMED_SHEETS[edit['sheet']]}
        if edit['sheet'] not in sheets:
            raise ValueError('修改记录的工作表不存在')
        sheet = sheets[edit['sheet']]
        if edit.get('action')=='deleteModel':
            if sheet['name']!=SUMMARY:
                raise ValueError('请从车型与日程删除车型')
            previous = _delete_model(sheets,edit['value'],previous)
            roster = None
            continue
        if 'model' in edit:
            if sheet['name'] == SUMMARY:
                raise ValueError(f'{SUMMARY}使用行和列定位')
            if display_names and isinstance(edit['model'],str) and isinstance(edit.get('secondary',''),str):
                raw = (edit['model'].strip(),edit.get('secondary','').strip())
                if any(v in alias_names for v in raw):
                    if roster is None:
                        roster = _DailyStages(_key(row,1) for row in sheets[SUMMARY]['rows'][1:])
                    section = None if sheet['name']==DAILY else edit.get('section',1)
                    # A conflicting saved row keeps its exact key until an editor fixes it.
                    if not any(_locations(sheet,*raw,section)):
                        key = roster.resolve(tuple(display_names.get(v,v) for v in raw))
                        edit = {**edit,'model':key[0],'secondary':key[1]}
            if observe is not None:
                observe(sheet,edit)
            _series_edit(sheet,edit)
            continue
        n,col = edit.get('row'),edit.get('col')
        rows = sheet['rows']
        if type(n) is not int or type(col) is not int or not 2 <= n <= min(MAX_ROWS,len(rows)+1):
            raise ValueError('无效行列')
        if n in sheet['headerRows']:
            raise ValueError('表头不可直接修改')
        header = _header(sheet,n)
        if not 1 <= col <= len(header) or header[col-1] is None:
            raise ValueError('请选择有字段名的数据列')
        admin_total = edit.get('adminTotal') is True and sheet['name']==SUMMARY and col in BACKFILLED | {ORDER_CANCEL_TOTAL}
        if col in sheet['computed'] or (sheet['name']==SUMMARY and col in BACKFILLED and not admin_total) or (sheet['name']==DAILY and header[col-1]=='合计'):
            raise ValueError('此项由系统计算')
        if n == len(rows)+1:
            rows.append([])
        if _get(rows[n-1],0) == '合计':
            raise ValueError('合计行不可填写')
        if col==1 and edit['value'] in (PRIMARY,'合计'):
            raise ValueError('该名称为保留表头')
        if display_names and header[col-1] in (PRIMARY,SECONDARY) and isinstance(edit['value'],str):
            value = edit['value'].strip()
            edit = {**edit,'value':display_names.get(value,value)}
        if observe is not None:
            observe(sheet,edit)
        before = list(rows[n-1]) if sheet['name']==SUMMARY and col in (1,2) else []
        row = rows[n-1]
        value = _normalize_input(sheet,n,col,edit['value'])
        if admin_total:
            if col in PREORDER_TOTAL_COLUMNS and NO_PREORDER in row[8:10]:
                raise ValueError('无小订阶段不能核定小订指标')
            if value is not None and not _whole_count(value):
                raise ValueError('核定总数须为非负整数')
            recalculate = {f'{n}:{rate}' for rate,inputs in RATIOS.items() if col in inputs}
            sheet['literalCells'] = [cell for cell in sheet['literalCells'] if cell not in recalculate]
            if col in BACKFILLED:
                address = f'{n}:{col}'
                overrides = set(sheet.get('adminTotals', ()))
                if value is None:
                    overrides.discard(address)
                else:
                    overrides.add(address)
                if overrides:
                    sheet['adminTotals'] = sorted(overrides)
                else:
                    sheet.pop('adminTotals',None)
        if header[col-1] in PREORDER_DATES:
            # The two cells describe one period. Reopening it with just a start
            # date leaves the end unknown; opting out clears its duration.
            for j,field in enumerate(header):
                if field in PREORDER_DATES and (value==NO_PREORDER or _get(row,j)==NO_PREORDER):
                    _put(row,j,NO_PREORDER if value==NO_PREORDER else None)
            if value==NO_PREORDER and '小订天数' in header:
                duration = header.index('小订天数')
                _put(row,duration,None)
                address = f'{n}:{duration+1}'
                if address in sheet['literalCells']:
                    sheet['literalCells'].remove(address)
        _put(row,col-1,value)
        if sheet['name'] == SUMMARY:
            if col in (1,2):
                schedule_identity_changed = True
                roster = None
            _summary_calculate(sheet,n,{col})
            if before:
                _update_dependents(sheets,sheet,n,before)
    if display_names:
        result = normalize_generation_names(result,display_names)
        sheets = {sheet['name']:sheet for sheet in result['sheets']}
    elif schedule_identity_changed:
        result = normalize_daily_identities(result)
        sheets = {sheet['name']:sheet for sheet in result['sheets']}
    _reconcile_totals(sheets, previous)
    size = sum(len(row) for s in result['sheets'] for row in s['rows'])
    if size > MAX_CELLS or any(len(s['rows'])>MAX_ROWS for s in result['sheets']):
        raise ValueError('数据表超出大小限制')
    return anchor_historical_days(result)


def validate_publication(data):
    seen = set()
    for n,row in enumerate(data['sheets'][0]['rows'][1:],2):
        if not any(v is not None for v in row):
            continue
        key = (_get(row,0),_get(row,1) or '')
        if not key[0] or key in seen:
            raise ValueError(f'{SUMMARY}第 {n} 行缺少代际名或车型与二级代际重复')
        seen.add(key)
        for a,b in ((8,9),(10,11)):
            duration = _days(_get(row,a),_get(row,b))
            if duration is not None and duration < 1:
                raise ValueError(f'{SUMMARY}第 {n} 行结束日期早于开始日期')
    for sheet in data['sheets'][1:]:
        allowed = seen | {tuple(key) for key in sheet.get('historicalIdentities',[])}
        for n,row,head,idx in _detail_rows(sheet):
            if _key(row,idx) not in allowed:
                raise ValueError(f'{sheet["name"]} 第 {n} 行的代际名及二级代际名无法匹配{SUMMARY}')
        for n,row in enumerate(sheet['rows'],1):
            if not _get(row,0) and any(isinstance(v,(int,float)) for v in row):
                raise ValueError(f'{sheet["name"]} 第 {n} 行尚未填写车型')


def _selected_rows(sheet, models):
    if not models:
        return enumerate(sheet['rows'],1)
    selected = []
    rows = sheet['rows']
    for i,start in enumerate(sheet['headerRows']):
        end = sheet['headerRows'][i+1]-1 if i+1<len(sheet['headerRows']) else len(rows)
        head = rows[start-1]
        secondary = head.index(SECONDARY)
        matches = [(j+1,rows[j]) for j in range(start,end)
                   if _get(rows[j],0) in models or _get(rows[j],secondary) in models]
        if matches or sheet['name'] != DAILY:
            selected.extend([(start,head),*matches])
    return selected or [(1,rows[0])]


def daily_export_sheet(sheet, start_date=None, end_date=None):
    """Project each daily block using its own header, omitting legacy row totals."""
    rows, projected = sheet['rows'], []
    filter_dates = bool(start_date or end_date)
    for i,start in enumerate(sheet['headerRows']):
        end = sheet['headerRows'][i+1]-1 if i+1<len(sheet['headerRows']) else len(rows)
        head = rows[start-1]
        if filter_dates:
            dates = [j for j,v in enumerate(head) if _is_date(v) and
                     (not start_date or start_date <= v) and (not end_date or v <= end_date)]
            if not dates:
                continue
            columns = [0, *dates, head.index(SECONDARY)]
        else:
            columns = [j for j,v in enumerate(head) if v not in ('合计','总计')]
        projected.append(_trim([head[j] for j in columns]))
        for row in rows[start:end]:
            if _get(row,0) in (None,'','合计','总计'):
                continue
            projected.append(_trim([_get(row,j) for j in columns]) if row else [])
    return _sheet(DAILY,projected or [[PRIMARY,SECONDARY]])


def module_template(scope, data=None):
    if scope == 'schedule':
        return export_workbook(empty_workbook(), {'scope':'schedule','template':True})
    if scope == 'reporting':
        return reporting_workbook(data, {}, template=True)
    raise ValueError('请选择车型与日程或小订首销填报模板')


def _export_sheets(selection, available):
    sheets = selection.get('sheets', available)
    if not isinstance(sheets,(list,tuple)) or not sheets or any(not isinstance(name,str) for name in sheets):
        raise ValueError('请至少选择一张有效的数据表')
    names = [RENAMED_SHEETS.get(name,name) for name in sheets]
    if any(name not in available for name in names):
        raise ValueError('请至少选择一张有效的数据表')
    return names


def reporting_workbook(data, selection, template=False):
    """Project the six reporting views. Daily columns use each stage's own D1."""
    sheets = _export_sheets(selection, IMPORT_SHEETS)
    models = selection.get('models', [])
    if not isinstance(models,list) or any(not isinstance(m,str) for m in models):
        raise ValueError('导出车型条件无效')
    models = set(models)
    start, end = (_date(selection[k]) if selection.get(k) else None for k in ('dateFrom','dateTo'))
    if start and end and start>end:
        raise ValueError('导出结束日期早于开始日期')
    source = {sheet['name']:sheet for sheet in data['sheets']} if data else {}
    summary = source[SUMMARY]['rows'][1:] if source else []
    starts = {_key(row,1):_get(row,8) for row in summary}
    scheduled = set(starts)
    book = Workbook()
    book.remove(book.active)
    remaining = MAX_CELLS
    for name in IMPORT_SHEETS:
        if name not in sheets:
            continue
        ws = book.create_sheet(name)
        if name == SUMMARY:
            cols = [c-1 for c in REPORT_COLUMN_ORDER if not template or c in (1,2) or c in REPORT_INPUTS]
            labels = {**REPORT_LABELS,26:'首销期留存大定'} if template else REPORT_LABELS
            ws.append([labels.get(i+1, SUMMARY_FIELDS[i]) for i in cols])
            for j, col in enumerate(cols, 1):
                if col+1 in RATIOS:
                    ws.column_dimensions[get_column_letter(j)].number_format = '0.00%'
            row_number = 1
            for row in (() if template else summary):
                if _get(row,0) and (not models or models.intersection(_key(row,1))):
                    row_number += 1
                    ws.append([_get(row,i) for i in cols])
                    for j,col in enumerate(cols,1):
                        cell = ws.cell(row_number,j)
                        if isinstance(cell.value,str):
                            cell.data_type = 's'
                        elif col+1 in RATIOS:
                            cell.number_format = '0.00%'
            remaining -= ws.max_row*len(cols)
        else:
            records = {}
            days = set(range(1, DEFAULT_PROGRESS_DAYS+1))
            if source:
                sheet = source[name]
                for _,row,head,secondary in _detail_rows(sheet):
                    key = _key(row,secondary)
                    if key not in scheduled or (models and not models.intersection(key)):
                        continue
                    values = records.setdefault(key,{}) if not template else {}
                    for i,axis in enumerate(head):
                        value = _get(row,i)
                        if value is None or not _quantity_axis(name,axis):
                            continue
                        if name == DAILY:
                            if (start and axis<start) or (end and axis>end):
                                continue
                            anchor = starts.get(key)
                            offset = (date.fromisoformat(axis)-date.fromisoformat(anchor)).days+1 if _is_date(anchor) else 0
                            day = offset if 1<=offset<=MAX_COLUMNS-20 else REFERENCE_DATE+axis
                        else:
                            day = int(axis[1:])
                        if day in values:
                            if name == DAILY and values[day] == value:
                                continue
                            raise ValueError(f'{key[0]} {key[1]} 在「{ws.title}」存在重复的 D{day}')
                        values[day] = value
                        if not template or isinstance(day,int):
                            days.add(day)
            axis = sorted(day for day in days if isinstance(day,int)) + sorted(day for day in days if isinstance(day,str))
            remaining -= (sum(bool(values) for values in records.values())+1)*(2+len(axis))
            if remaining < 0 or len(axis)+2 > MAX_COLUMNS:
                raise ValueError('导出范围过大，请缩小车型或日期范围')
            ws.append([PRIMARY,SECONDARY,*(f'D{day}' if isinstance(day,int) else day for day in axis)])
            row_number = 1
            for key,values in records.items():
                if values:
                    row_number += 1
                    ws.append([*key,*(values.get(day) for day in axis)])
                    for col in (1,2):
                        ws.cell(row_number,col).data_type = 's'
        ws.freeze_panes = 'C2'
        for cell in ws[1]:
            style_header(cell)
            ws.column_dimensions[cell.column_letter].width = 32 if cell.column<=2 else 15
    stream = BytesIO()
    book.save(stream)
    book.close()
    return stream.getvalue()


def export_workbook(data, selection=None):
    if isinstance(selection,dict) and selection.get('scope')=='reporting':
        return reporting_workbook(data,selection)
    book = build_export_workbook(data, selection)
    stream = BytesIO()
    book.save(stream)
    book.close()
    return stream.getvalue()


def build_export_workbook(data, selection=None):
    selection = {} if selection is None else selection
    if not isinstance(selection,dict):
        raise ValueError('导出条件无效')
    scope = selection.get('scope', 'full')
    if scope not in ('full', 'schedule'):
        raise ValueError('未知的导出范围')
    available = [sheet['name'] for sheet in data['sheets']]
    sheets = [SUMMARY] if scope == 'schedule' else _export_sheets(selection,available)
    models = selection.get('models', [])
    if not isinstance(models,list) or any(not isinstance(v,str) or not v for v in models):
        raise ValueError('导出车型条件无效')
    start = end = None
    if DAILY in sheets:
        start = _date(selection['dateFrom']) if selection.get('dateFrom') else None
        end = _date(selection['dateTo']) if selection.get('dateTo') else None
        if start and end and start > end:
            raise ValueError('导出结束日期早于开始日期')
    book = Workbook()
    book.remove(book.active)
    for sheet in data['sheets']:
        if sheet['name'] not in sheets:
            continue
        if scope == 'schedule':
            if selection.get('template'):
                # Same groups as the schedule editor: identity, release, preorder, launch.
                columns = (0,1,2,3,4,7,5,8,9,6,10,11)
                header = ['留资日期' if i==7 else SUMMARY_FIELDS[i] for i in columns]
                sheet = {**sheet,'rows':[header],'headerRows':[1]}
            else:
                sheet = {**sheet, 'rows': [row[:14] for row in sheet['rows']]}
        if sheet['name'] == DAILY:
            sheet = daily_export_sheet(sheet,start,end)
        ws = book.create_sheet(sheet['name'])
        for target,(n,row) in enumerate(_selected_rows(sheet,set(models)),1):
            head = _header(sheet,n)
            is_head = n in sheet['headerRows']
            for j,v in enumerate(row,1):
                if v is None:
                    continue
                cell = ws.cell(target,j)
                title = _get(head,j-1)
                if _is_date(v) and (title in DATE_FIELDS or (is_head and sheet['name']==DAILY)):
                    cell.value = date.fromisoformat(v)
                    cell.number_format = 'yyyy-mm-dd'
                else:
                    cell.value = v
                    if isinstance(v,str):
                        cell.data_type = 's'
                    elif title in RATE_FIELDS:
                        cell.number_format = '0.00%'
                if is_head:
                    style_header(cell)
        ws.column_dimensions['A'].width = 34
        for j,title in enumerate(sheet['rows'][0][1:],2):
            ws.column_dimensions[get_column_letter(j)].width = 30 if title==SECONDARY else 14
            if title in DATE_FIELDS or title=='留资日期':
                ws.column_dimensions[get_column_letter(j)].number_format = 'yyyy-mm-dd'
        ws.freeze_panes = 'B2'
    return book
