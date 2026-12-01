"""Excel round trips for the two product-profile views."""
from collections import defaultdict
from contextlib import closing
from copy import deepcopy
from datetime import date, datetime
from io import BytesIO
import re
from uuid import uuid4

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from product_profiles import validate
from xlsx_input import WorkbookBatch, MAX_ROWS

COLUMNS = {
    'benefits': ('购车权益', ('车型', '适用版本', '生效日期', '结束日期', '权益内容', '编号')),
    'rivals': ('竞品车型', ('车型', '竞品车型')),
}
BENEFIT_FIELDS = ('model', 'version', 'start', 'end', 'details', 'id')
LEGACY_BENEFIT_HEADERS = ('车型', '权益名称', *COLUMNS['benefits'][1][1:])
LEGACY_BENEFIT_FIELDS = ('model', 'name', *BENEFIT_FIELDS[1:])
BENEFIT_LABELS = dict(zip(LEGACY_BENEFIT_FIELDS, LEGACY_BENEFIT_HEADERS))


def rival_names(value):
    return [name.strip() for name in re.split(r'[、\r\n]+', value) if name.strip()]


def layout(scope):
    if scope not in COLUMNS:
        raise ValueError('请选择购车权益或竞品车型')
    return COLUMNS[scope]


def workbook(scope, rows):
    title, headers = layout(scope)
    if not isinstance(rows, list) or len(rows) > MAX_ROWS:
        raise ValueError('导出最多支持 10000 行')
    book = Workbook(write_only=True)
    sheet = book.create_sheet(title)
    sheet.freeze_panes = 'B2'
    for i, header in enumerate(headers, 1):
        sheet.column_dimensions[get_column_letter(i)].width = 36 if header in ('车型','竞品车型','权益内容','编号') else 20
    sheet.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{len(rows)+1}'
    alignment = Alignment(vertical='top', wrap_text=True)
    widths = {len(headers)}
    if scope == 'benefits':
        widths.add(len(LEGACY_BENEFIT_FIELDS))
    for row in rows:
        if not isinstance(row, list) or len(row) not in widths or any(not isinstance(v, str) or len(v)>32767 for v in row):
            raise ValueError('导出数据超出 Excel 单元格限制')
    sheet.append(headers)
    for row in rows:
        if scope == 'rivals':
            row = [row[0], '、'.join(rival_names(row[1]))]
        elif len(row) == len(LEGACY_BENEFIT_FIELDS):
            model, name, version, start, end, details, ident = row
            row = [model, version, start, end, details or name, ident]
        cells = []
        for value in row:
            cell = WriteOnlyCell(sheet,value=value)
            cell.data_type = 's'
            cell.alignment = alignment
            cells.append(cell)
        sheet.append(cells)
    output = BytesIO()
    book.save(output)
    return output.getvalue()


def import_rows(scope, file):
    title, headers = layout(scope)
    batch = WorkbookBatch([file])
    _, raw = batch.decode(file)
    book, cached = batch.open_selected(raw, lambda name: name == title)
    with closing(book), closing(cached):
        if title not in book.sheetnames:
            raise ValueError('缺少工作表「'+title+'」')
        width = len(LEGACY_BENEFIT_HEADERS) if scope == 'benefits' else len(headers)
        rows = batch.worksheet_value_rows(book[title], cached[title], MAX_ROWS+1, width, (MAX_ROWS+1)*width)
        for i,(cells,_) in enumerate(rows,1):
            values = []
            for cell in cells:
                value = cell.value
                if cell.data_type in ('f','e'):
                    raise ValueError(f'{title} 第 {i} 行请填写值')
                if isinstance(value, datetime):
                    value = value.date()
                values.append(value.isoformat() if isinstance(value,date) else str(value).strip() if value is not None else '')
            if i == 1:
                if tuple(values) == headers:
                    fields = BENEFIT_FIELDS if scope == 'benefits' else ('model','rivals')
                elif scope == 'benefits' and tuple(values) == LEGACY_BENEFIT_HEADERS:
                    fields = LEGACY_BENEFIT_FIELDS
                else:
                    raise ValueError('表头与当前模块的模板不一致')
            elif any(values):
                if any(values[len(fields):]):
                    raise ValueError(f'{title} 第 {i} 行含表头外的数据')
                yield i, dict(zip(fields, values + ['']*len(fields)))
        if not batch.cells:
            raise ValueError('缺少表头')


def merge_benefits(rows, incoming, allowed):
    ids = {row['id']: row for row in rows}
    scopes = defaultdict(list)
    for row in rows:
        scopes[row['model'], row['version']].append(row)

    changes = []
    seen = set()
    for i, candidate in incoming:
        if not any(value for key, value in candidate.items() if key != 'model'):
            continue  # Empty prefilled model row.
        ident = candidate['id']
        old = ids.get(ident)
        if not candidate['model'] and old:
            candidate['model'] = old['model']
        if candidate['model'] not in allowed:
            raise ValueError(f'第 {i} 行车型不存在')
        if not ident:
            matches = scopes[candidate['model'], candidate['version']]
            if candidate['start']:
                matches = [row for row in matches if row['start'] == candidate['start']]
            if candidate.get('name'):
                matches = [row for row in matches if row.get('name') == candidate['name']]
            if len(matches) > 1:
                raise ValueError(f'第 {i} 行匹配多个权益，请使用导出表的编号')
            old = next(iter(matches), None)
        candidate['id'] = ident or (old['id'] if old else str(uuid4()))
        if candidate['id'] in seen:
            raise ValueError(f'第 {i} 行权益重复')
        seen.add(candidate['id'])
        if old:
            # A title-only historical benefit exports its title in the content column.
            # Round-tripping that fallback alone must not create a new revision.
            if not old['details'] and candidate['details'] == old.get('name'):
                candidate['details'] = ''
            edits = {k:v for k,v in candidate.items() if v and v != old.get(k)}
            if not edits:
                continue
            def describe(record):
                return '；'.join(BENEFIT_LABELS[k]+'：'+record.get(k, '') for k in edits)
            label = candidate['model'] + ' · ' + (candidate['version'] or old['version'] or '全部版本')
            changes.append([label, describe(old), describe(edits)])
            scope = old['model'], old['version']
            old.update(edits)
            new_scope = old['model'], old['version']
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
            scopes[candidate['model'],candidate['version']].append(candidate)
    return changes


def preview(scope, file, data, models):
    layout(scope)
    validate(data)
    data = {**data, scope:deepcopy(data[scope])}
    if not isinstance(models,list) or any(not isinstance(n,str) for n in models):
        raise ValueError('车型列表无效')
    allowed = set(models)
    changes = []
    if scope == 'rivals':
        rows = data['rivals']
        targets = {}
        index = {}
        for r in rows:
            index.setdefault(r['name'].casefold(),r)
        existing = {}
        for r in rows:
            for m in r['models']:
                existing.setdefault(m, {})[r['name'].casefold()] = r['name']
        for i,record in import_rows(scope,file):
            model = record['model']
            names = rival_names(record['rivals'])
            if not names:
                continue
            if model not in allowed or model in targets:
                raise ValueError(f'第 {i} 行车型不存在或重复：{model}')
            selected = {name.casefold():name for name in names}
            targets[model] = selected
            previous = existing.get(model,{})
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
    else:
        rows = data['benefits']
        changes = merge_benefits(rows, import_rows(scope,file), allowed)
    validate(data)
    return {'rows':rows,'changes':changes}
