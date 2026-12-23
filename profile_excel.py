"""Excel round trips for product profiles."""
from collections import defaultdict
from contextlib import closing
from copy import deepcopy
from datetime import date, datetime
from io import BytesIO
import re
from uuid import uuid4

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Alignment
from openpyxl.styles.numbers import is_datetime
from openpyxl.utils import get_column_letter

import channel_stores
from excel_style import style_header
from product_profiles import (excel_text, BENEFIT_CATEGORIES, EVENT_LABELS, EVENT_SCOPES, benefit_targets, event_targets,
                              event_time, manual_series_name, normalize_benefit_category, series_members,
                              series_profiles, validate)
from stage_workbook import SUMMARY, SHEET_ALIASES, apply_edits, build_export_workbook, empty_workbook, module_import_edits
from xlsx_input import WorkbookBatch, MAX_ROWS

COLUMNS = {
    'benefits': ('购车权益', ('车型', '适用版本', '生效日期', '结束日期', '权益内容', '权益分类', '权益项目', '编号')),
    'events': ('营销事件', (*EVENT_LABELS.values(), '编号')),
    'rivals': ('竞品车型', ('车系', '竞品车型')),
}
BENEFIT_FIELDS = ('model', 'version', 'start', 'end', 'details', 'category', 'item', 'id')
PREVIOUS_BENEFIT_FIELDS = (*BENEFIT_FIELDS[:5], 'id')
PREVIOUS_BENEFIT_HEADERS = (*COLUMNS['benefits'][1][:5], '编号')
LEGACY_BENEFIT_HEADERS = ('车型', '权益名称', *PREVIOUS_BENEFIT_HEADERS[1:])
BENEFIT_TEMPLATE_FIELDS = ('model','category','item','details','version','start','end')
BENEFIT_TEMPLATE_HEADERS = ('适用车型','权益分类','权益项目','权益内容','适用版本','生效日期','结束日期')
LEGACY_RIVAL_HEADERS = ('车型', '竞品车型')
LEGACY_BENEFIT_FIELDS = ('model', 'name', *PREVIOUS_BENEFIT_FIELDS[1:])
BENEFIT_LABELS = {**dict(zip(BENEFIT_FIELDS, COLUMNS['benefits'][1])), 'name':'权益名称'}


def benefit_export_row(row):
    metadata = {'sourceId','sourceModel','sourceVersion','baseModel','headerKey'}
    if isinstance(row, dict) and metadata.intersection(row):
        # The exported ID identifies this target's row, not the entire source group.
        row = {k:v for k,v in row.items() if k not in metadata}
        row.setdefault('category', '')
        if isinstance(row.get('version'), list) and all(isinstance(v, str) for v in row['version']):
            row['version'] = '\n'.join(row['version'])
    if isinstance(row, dict) and row.keys() | {'item'} == set(BENEFIT_FIELDS):
        row = normalize_benefit_category(row)
        return [row.get(field, '') for field in BENEFIT_FIELDS]
    if isinstance(row, list):
        if len(row)==len(PREVIOUS_BENEFIT_FIELDS):
            return [*row[:-1], '', '', row[-1]]
        if len(row)==len(LEGACY_BENEFIT_FIELDS):
            model, name, version, start, end, details, ident = row
            return [model, version, start, end, details or name, '', '', ident]
    raise ValueError('购车权益导出字段无效')


def rival_names(value):
    return [name.strip() for name in re.split(r'[、\r\n]+', value) if name.strip()]


def add_rival_names(grouped, model, names):
    selected = grouped.setdefault(model, {})
    for name in names:
        selected.setdefault(name.casefold(), name)


def layout(scope):
    if scope not in COLUMNS:
        raise ValueError('请选择有效的车型资料工作表')
    return COLUMNS[scope]


def append_profile_sheet(book, scope, rows, template=False):
    title, headers = layout(scope)
    if not isinstance(rows, list) or len(rows) > MAX_ROWS:
        raise ValueError('导出最多支持 10000 行')
    if scope == 'benefits':
        rows = [benefit_export_row(row) for row in rows]
    for row in rows:
        if not isinstance(row, list) or len(row) != len(headers) or any(not isinstance(v, str) or len(v)>32767 for v in row):
            raise ValueError('导出数据超出 Excel 单元格限制')
    if scope == 'rivals':
        grouped = {}
        for model, value in rows:
            names = rival_names(value)
            for series in series_members(model):
                add_rival_names(grouped, series, names)
            if len(grouped) > MAX_ROWS:
                raise ValueError('导出最多支持 10000 行')
        rows = [[model, '、'.join(names.values())] for model, names in grouped.items()]
        if any(len(names) > 32767 for _, names in rows):
            raise ValueError('导出数据超出 Excel 单元格限制')
    if template:
        rows = []
        if scope=='benefits':
            headers = BENEFIT_TEMPLATE_HEADERS
        elif scope=='events':
            headers = headers[:-1]
    sheet = book.create_sheet(title)
    sheet.freeze_panes = 'B2'
    for i, header in enumerate(headers, 1):
        sheet.column_dimensions[get_column_letter(i)].width = 36 if header in ('车型','适用车型','车系','竞品车型','权益内容','编号','事件名称','相关车型') else 20
        if header == '编号':
            sheet.column_dimensions[get_column_letter(i)].hidden = True
    if scope == 'benefits':
        choices = DataValidation(type='list', formula1='"'+','.join(BENEFIT_CATEGORIES)+'"', allow_blank=True,
                                 showErrorMessage=True, error='请选择列表中的权益分类')
        sheet.data_validations.append(choices)
        column = get_column_letter(headers.index('权益分类')+1)
        choices.add(f'{column}2:{column}{MAX_ROWS+1}')
    sheet.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{len(rows)+1}'
    alignment = Alignment(vertical='top', wrap_text=True)
    sheet.append([style_header(WriteOnlyCell(sheet, value=header)) for header in headers])
    for row in rows:
        cells = []
        for value in row:
            cell = WriteOnlyCell(sheet,value=excel_text(value))
            cell.data_type = 's'
            cell.alignment = alignment
            cells.append(cell)
        sheet.append(cells)


def workbook(scope, rows, template=False):
    book = Workbook(write_only=True)
    append_profile_sheet(book, scope, rows, template)
    output = BytesIO()
    book.save(output)
    return output.getvalue()


def append_channel_stores(book, schedule):
    ws = book.create_sheet(channel_stores.TITLE)
    for row in channel_stores.matrix(schedule):
        ws.append(row)
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = 's'
    for cell in ws[1]:
        style_header(cell)
        ws.column_dimensions[cell.column_letter].width = 30 if cell.column == 2 else 16
    ws.freeze_panes = 'D2'


def channel_rows(book, cached, batch):
    title = channel_stores.TITLE
    rows = batch.worksheet_value_rows(book[title], cached[title], MAX_ROWS+1, 256, batch.cells+200_000)
    for n,(cells,_) in enumerate(rows,1):
        if any(c.data_type in ('f','e') for c in cells):
            raise ValueError(f'{title} 第 {n} 行请填写值')
        yield [c.value.strip() if isinstance(c.value,str) else c.value for c in cells]


def category_workbook(schedule, rows, models, template=False):
    book = build_export_workbook(empty_workbook() if template else schedule, {'scope':'schedule','models':models,'template':template})
    book.active.title = '车型与日程'
    try:
        if not isinstance(rows, dict):
            raise ValueError('车型资料导出格式无效')
        for scope in COLUMNS:
            append_profile_sheet(book, scope, [] if template else rows.get(scope, []), template)
        append_channel_stores(book, {} if template else schedule)
        output = BytesIO()
        book.save(output)
        return output.getvalue()
    finally:
        book.close()


def import_rows(scope, file):
    title, _ = layout(scope)
    batch = WorkbookBatch([file])
    _, raw = batch.decode(file)
    book, cached = batch.open_selected(raw, lambda name: name == title)
    with closing(book), closing(cached):
        yield from sheet_records(scope, book, cached, batch)


def sheet_records(scope, book, cached, batch):
    title, headers = layout(scope)
    if title not in book.sheetnames:
        raise ValueError('缺少工作表「'+title+'」')
    width = len(headers)
    limit = batch.cells + (MAX_ROWS+1)*width
    rows = batch.worksheet_value_rows(book[title], cached[title], MAX_ROWS+1, width, limit)
    i = 0
    for i,(cells,_) in enumerate(rows,1):
        values = []
        for cell in cells:
            value = cell.value
            if cell.data_type in ('f','e'):
                raise ValueError(f'{title} 第 {i} 行请填写值')
            if isinstance(value, datetime):
                if scope == 'events' and not values and (value.time() != datetime.min.time() or is_datetime(cell.number_format) == 'datetime'):
                    value = value.isoformat(' ')
                else:
                    value = value.date()
            values.append(value.isoformat() if isinstance(value,date) else str(value).strip() if value is not None else '')
        if i == 1:
            if scope == 'events' and tuple(values) in (headers, headers[:-1]):
                fields = (*EVENT_LABELS, 'id')[:len(values)]
            elif tuple(values) == headers:
                fields = BENEFIT_FIELDS if scope == 'benefits' else ('series','rivals')
            elif scope == 'rivals' and tuple(values) == LEGACY_RIVAL_HEADERS:
                fields = ('model','rivals')
            elif scope == 'benefits' and tuple(values) == BENEFIT_TEMPLATE_HEADERS:
                fields = BENEFIT_TEMPLATE_FIELDS
            elif scope == 'benefits' and tuple(values) == tuple(h for h in headers if h != '权益项目'):
                fields = tuple(f for f in BENEFIT_FIELDS if f != 'item')
            elif scope == 'benefits' and tuple(values) == tuple(h for h in BENEFIT_TEMPLATE_HEADERS if h != '权益项目'):
                fields = tuple(f for f in BENEFIT_TEMPLATE_FIELDS if f != 'item')
            elif scope == 'benefits' and tuple(values) == PREVIOUS_BENEFIT_HEADERS:
                fields = PREVIOUS_BENEFIT_FIELDS
            elif scope == 'benefits' and tuple(values) == LEGACY_BENEFIT_HEADERS:
                fields = LEGACY_BENEFIT_FIELDS
            else:
                raise ValueError('表头与当前模块的模板不一致')
        elif any(values):
            if any(values[len(fields):]):
                raise ValueError(f'{title} 第 {i} 行含表头外的数据')
            yield i, dict(zip(fields, values + ['']*len(fields)))
    if not i:
        raise ValueError('缺少表头')


def version_names(value):
    return value if isinstance(value, list) else [value] if value else []


def version_label(value):
    return '、'.join(version_names(value)) or '全部版本'


def _import_versions(raw, i):
    names = list(dict.fromkeys(v.strip() for v in raw.splitlines() if v.strip()))
    if '全部版本' in names:
        if len(names) > 1:
            raise ValueError(f'第 {i} 行不能同时填写全部版本和具体版本')
        return []
    return names


def _same_benefit(row, candidate):
    return all(not candidate.get(k) or row.get(k) == candidate[k]
               for k in ('start', 'category', 'item', 'name'))


def merge_benefits(rows, incoming, allowed, display_names):
    canonical = {}
    for model in [*allowed, *(row['model'] for row in rows)]:
        name = display_names.get(model, model)
        canonical.setdefault(''.join(name.split()).casefold(), name)

    def display(model):
        name = display_names.get(model, model)
        return canonical.get(''.join(name.split()).casefold(), name)

    def benefit_scope(row):
        return display(row['model']), frozenset(version_names(row['version']))

    allowed = set(canonical.values())
    ids = {row['id']: row for row in rows}
    scopes = defaultdict(list)
    for row in rows:
        scopes[benefit_scope(row)].append(row)

    changes = []
    seen = set()
    for i, candidate in incoming:
        if not any(value for key, value in candidate.items() if key != 'model'):
            continue  # Empty prefilled model row.
        candidate = normalize_benefit_category(candidate)
        category = candidate.get('category')
        if category and category not in BENEFIT_CATEGORIES:
            raise ValueError(f'第 {i} 行权益分类「{category}」不在可选范围内')
        ident = candidate.get('id')
        old = ids.get(ident)
        raw_version = candidate['version']
        if old and raw_version == '\n'.join(version_names(old['version'])):
            candidate['version'] = old['version']
        elif raw_version:
            names = _import_versions(raw_version, i)
            candidate['version'] = names if len(names) > 1 else next(iter(names), '')
        if not candidate['model'] and old:
            candidate['model'] = old['model']
        candidate['model'] = display(candidate['model'])
        if candidate['model'] not in allowed:
            raise ValueError(f'第 {i} 行车型不存在')
        if not ident:
            matches = [row for row in scopes[benefit_scope(candidate)] if _same_benefit(row, candidate)]
            if len(matches) > 1:
                raise ValueError(f'第 {i} 行匹配多个权益，请使用导出表的编号')
            old = next(iter(matches), None)
        candidate['id'] = ident or (old['id'] if old else str(uuid4()))
        if candidate['id'] in seen:
            raise ValueError(f'第 {i} 行权益重复')
        seen.add(candidate['id'])
        if old:
            model_label = candidate['model']
            if candidate['model'] == display(old['model']):
                candidate['model'] = old['model']  # A display alias does not move the original record.
            # A title-only historical benefit exports its title in the content column.
            # Round-tripping that fallback alone must not create a new revision.
            if not old['details'] and candidate['details'] == old.get('name'):
                candidate['details'] = ''
            edits = {k:v for k,v in candidate.items() if k != 'version' and v and v != old.get(k)}
            if raw_version and set(version_names(old['version'])) != set(version_names(candidate['version'])):
                edits['version'] = candidate['version']
            if not edits:
                continue
            def describe(record):
                return '；'.join(BENEFIT_LABELS[k]+'：'+(
                    version_label(record[k]) if k == 'version' else record.get(k, '')
                ) for k in edits if k in BENEFIT_LABELS)
            label = model_label + ' · ' + version_label(edits.get('version', old['version']))
            changes.append([label, describe(old), describe(edits)])
            scope = benefit_scope(old)
            old.update(edits)
            new_scope = benefit_scope(old)
            if scope != new_scope:
                scopes[scope].remove(old)
                scopes[new_scope].append(old)
        else:
            if not (candidate['details'] or candidate.get('name')):
                raise ValueError(f'第 {i} 行请填写权益内容')
            if not candidate['start']:
                candidate['start'] = date.today().isoformat()
            changes.append([candidate['model'],'',candidate['details'] or candidate['name']])
            rows.append(candidate)
            ids[candidate['id']] = candidate
            scopes[benefit_scope(candidate)].append(candidate)
    return changes


def merge_events(rows, incoming, allowed, display_names):
    def key(name):
        return ''.join(name.split()).casefold()

    def display(name):
        return name if name in EVENT_SCOPES else display_names.get(name, name)

    def label(row):
        return ' · '.join([row['time'], row['name'], '、'.join(row['models'])])

    known = {key(scope):scope for scope in EVENT_SCOPES}
    for model in allowed:
        name = display(model)
        known[key(name)] = name
    by_id = {row['id']:row for row in rows}
    by_event = {(row['time'],row['name'].casefold()):row for row in rows}
    changes, seen = [], set()
    for i, record in incoming:
        ident = record.get('id')
        old = by_id.get(ident)
        raw_time = record['time'] or (old or {}).get('time','')
        name = record['name'] or (old or {}).get('name','')
        if not raw_time or not name:
            raise ValueError(f'第 {i} 行请填写事件时间和事件名称')
        try:
            stamp = event_time(raw_time)
        except ValueError as exc:
            raise ValueError(f'第 {i} 行{exc}') from exc
        if not ident:
            old = by_event.get((stamp,name.casefold()))
        ident = ident or (old['id'] if old else str(uuid4()))
        if ident in seen:
            raise ValueError(f'第 {i} 行营销事件重复，请将同一场事件的车型合并到一行')
        seen.add(ident)
        previous = old['models'] if old else []
        models = previous
        if record['models']:
            # Keep existing references intact even if their schedule has since changed.
            existing = {key(display(m)):m for m in previous}
            picked = {}
            for part in re.split(r'[、,，;；\r\n]+', record['models']):
                model = part.strip()
                if not model:
                    continue
                target = key(display(model))
                if target not in known and target not in existing:
                    raise ValueError(f'第 {i} 行相关车型「{model}」不在车型与日程中')
                picked[target] = existing.get(target) or known[target]
            targets = event_targets(list(picked.values()), display_names)
            if set(targets) != set(previous):
                models = targets
        if not models:
            raise ValueError(f'第 {i} 行请选择相关车型')
        row = dict(id=ident, time=stamp, name=name, models=models)
        if row == old:
            continue
        by_event[stamp,name.casefold()] = row
        changes.append(['营销事件', label(old) if old else '', label(row)])
        if old:
            old.update(row)
        else:
            rows.append(row)
    return changes


def preview(scope, file, data, models, *, display_names=None):
    return preview_rows(scope, import_rows(scope,file), data, models, display_names=display_names)


def preview_rows(scope, incoming, data, models, *, display_names=None):
    layout(scope)
    data = validate(data)
    if not isinstance(models,list) or any(not isinstance(n,str) for n in models):
        raise ValueError('车型列表无效')
    changes = []
    if scope == 'rivals':
        data = series_profiles(data)
        allowed = {series for model in models for series in series_members(model)}
        registered = list(data.get('rivalSeries', []))
        allowed.update(registered)
        rows = data['rivals']
        targets = {}
        explicit = set()
        index = {}
        for r in rows:
            index.setdefault(r['name'].casefold(),r)
        existing = {}
        for r in rows:
            for m in r['models']:
                existing.setdefault(m, {})[r['name'].casefold()] = r['name']
        allowed.update(existing)
        by_name = {series.casefold():series for series in sorted(allowed)}
        added = []
        for i,record in incoming:
            model = record['series'] if 'series' in record else record['model']
            names = rival_names(record['rivals'])
            if not names and 'series' not in record:
                continue
            members = tuple(series if series in allowed else by_name.get(series.casefold(),series)
                            for series in series_members(model))
            if any(series not in allowed for series in members):
                if 'series' not in record:
                    raise ValueError(f'第 {i} 行车型不存在：{model}')
                try:
                    new = manual_series_name(model)
                except ValueError as exc:
                    raise ValueError(f'第 {i} 行：{exc}') from exc
                added.append(new)
                allowed.add(new)
                by_name[new.casefold()] = new
            if not names:
                continue  # A blank competitor cell never clears existing associations.
            if 'series' in record and len(members) == 1 and model.casefold() == members[0].casefold():
                explicit.add(members[0])
            for series in members:
                add_rival_names(targets, series, names)
        for model, selected in targets.items():
            previous = existing.get(model,{})
            if model not in explicit:
                # Legacy years, trims and combined models supply only part of a series list.
                selected = targets[model] = {**previous, **selected}
            if previous.keys() != selected.keys():
                changes.append([model,'、'.join(previous.values()),'、'.join(selected.values())])
            for key,name in selected.items():
                if key not in index:
                    r = dict(id=str(uuid4()),name=name,version='',price='',models=[])
                    rows.append(r)
                    index[key] = r
                if key not in previous:
                    index[key]['models'].append(model)
        for r in rows:
            r['models'] = [m for m in r['models'] if m not in targets or r['name'].casefold() in targets[m]]
        if added:
            data['rivalSeries'] = registered + added
            changes[:0] = [[name,'','新增车系'] for name in added]
    else:
        rows = deepcopy(data.get(scope, []))
        data = {**data, scope:rows}
        merge = merge_events if scope == 'events' else merge_benefits
        changes = merge(rows, incoming, models, display_names or {})
    validate(data)
    result = {'rows':rows,'changes':changes}
    if scope == 'rivals' and added:
        result['rivalSeries'] = data['rivalSeries']
    return result


def _review_benefit_models(incoming, allowed, data, display_names):
    """Resolve confirmed names before merge_benefits looks up existing rows by model."""
    def key(name):
        return ''.join(display_names.get(name, name).split()).casefold()

    scheduled = {key(name) for name in allowed}
    matches = data.get('benefitModelMatches', {})
    existing = {row['id']:row for row in data['benefits']}
    sources = defaultdict(list)
    copies = {}
    for row in existing.values():
        if 'sourceId' in row:
            sources[row['sourceModel'], frozenset(version_names(row['version']))].append(row)
            copies[row['sourceModel'], row['sourceId'], key(row['model'])] = row['id']
    missing = defaultdict(int)
    kept = set()
    resolved = []
    for i, row in incoming:
        model = row['model']
        if not any(v for k, v in row.items() if k != 'model'):
            continue
        old = existing.get(row.get('id'))
        targets = benefit_targets(matches.get(model))
        # Exports contain one record per target with that record's own hidden ID.
        # Even a target whose name is itself a source must round-trip independently.
        if (not model or (old and 'sourceId' in old and key(old['model']) == key(model))
                or (not targets and key(model) in scheduled)):
            resolved.append((i, row))
            continue
        if not targets or any(target != model and key(target) not in scheduled for target in targets):
            missing[model] += 1
            continue
        if model in targets:
            kept.add(model)
        if len(targets) == 1:
            resolved.append((i, dict(row, model=targets[0])))
            continue

        # A template has no ID. Resolve its original group before looking up targets,
        # so unrelated benefits of the same model, version and date stay untouched.
        row = normalize_benefit_category(row)
        scope = model, frozenset(_import_versions(row['version'], i))
        source_id = row.get('id')
        if source_id:
            if old and (old.get('sourceModel', old['model']) != model or old.get('sourceId', source_id) != source_id):
                raise ValueError(f'第 {i} 行权益编号与原车型不一致')
        else:
            ids = {r['sourceId'] for r in sources[scope] if _same_benefit(r, row)}
            if len(ids) > 1:
                raise ValueError(f'第 {i} 行匹配多个权益，请使用导出表的编号')
            source_id = next(iter(ids), None) or str(uuid4())
        if len(resolved) + len(targets) > MAX_ROWS:
            raise ValueError('匹配后的购车权益超过 10000 条')
        source = dict(row, sourceId=source_id, sourceModel=model)
        sources[scope].append(source)
        for index, target in enumerate(targets):
            copy_key = model, source_id, key(target)
            ident = copies.get(copy_key)
            if not ident:
                prior = existing.get(source_id)
                ident = source_id if not index and not (prior and 'sourceId' in prior) else str(uuid4())
                copies[copy_key] = ident
            resolved.append((i, dict(source, id=ident, model=target)))
    if missing:
        return {'known': sorted(allowed), 'missing': list(missing.items())}
    incoming[:] = resolved
    allowed.extend(kept)


def category_preview(base, file, data, models, *, display_names=None):
    batch = WorkbookBatch([file])
    _, raw = batch.decode(file)
    profile_titles = {title for title,_ in COLUMNS.values()} | {channel_stores.TITLE}
    def includes(title):
        name = title.strip()
        return title in profile_titles or name == '车型与日程' or SHEET_ALIASES.get(name, name) == SUMMARY
    book, cached = batch.open_selected(raw, includes)
    with closing(book), closing(cached):
        if not book.sheetnames:
            raise ValueError('车型资料文件需要车型与日程、购车权益、营销事件、竞品车型或渠道门店数工作表')
        edits = []
        if any(title not in profile_titles for title in book.sheetnames):
            edits = module_import_edits(base, raw, 'schedule', display_names=display_names)
            if edits:
                base = apply_edits(base, edits, display_names=display_names)
        if channel_stores.TITLE in book.sheetnames:
            edits.extend(channel_stores.import_edits(base, channel_rows(book, cached, batch)))
        stages = next(sheet for sheet in base['sheets'] if sheet['name']==SUMMARY)
        scheduled = {row[0] for row in stages['rows'][1:] if row and row[0]}
        profiles = {}
        for scope in COLUMNS:
            title = layout(scope)[0]
            if title not in book.sheetnames:
                continue
            # Event choices come from the post-import schedule, including newly added models.
            if scope != 'events' and (not isinstance(models,dict) or not isinstance(models.get(scope),list)
                                      or any(not isinstance(n,str) for n in models[scope])):
                raise ValueError('车型列表无效')
            allowed = list(scheduled)
            incoming = sheet_records(scope,book,cached,batch)
            try:
                if scope=='benefits' and file.get('reviewBenefitModels') is True:
                    incoming = list(incoming)
                    review = _review_benefit_models(incoming, allowed, validate(data), display_names or {})
                    if review:
                        return {'benefitReview':review}
                profiles[scope] = preview_rows(scope,incoming,data,allowed,display_names=display_names)
            except ValueError as exc:
                raise ValueError(f'{title}：{exc}') from exc
        return {'edits':edits, 'profiles':profiles}
