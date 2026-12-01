"""Excel round trips for the two product-profile views."""
from contextlib import closing
from datetime import date, datetime
from io import BytesIO
from uuid import uuid4

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from product_profiles import validate
from xlsx_input import WorkbookBatch, MAX_ROWS

COLUMNS = {
    'benefits': ('购车权益', ('车型', '权益名称', '适用版本', '生效日期', '结束日期', '权益内容', '编号')),
    'rivals': ('竞品车型', ('车型', '竞品车型')),
}
BENEFIT_FIELDS = ('model', 'name', 'version', 'start', 'end', 'details', 'id')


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
    for i in range(len(headers)):
        sheet.column_dimensions[get_column_letter(i+1)].width = 36 if i in (0,1,5) else 20
    sheet.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{len(rows)+1}'
    alignment = Alignment(vertical='top', wrap_text=True)
    for row in rows:
        if not isinstance(row, list) or len(row) != len(headers) or any(not isinstance(v, str) or len(v)>32767 for v in row):
            raise ValueError('导出数据超出 Excel 单元格限制')
    sheet.append(headers)
    for row in rows:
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
        rows = batch.worksheet_value_rows(book[title], cached[title], MAX_ROWS+1, len(headers), (MAX_ROWS+1)*len(headers))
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
                if tuple(values) != headers:
                    raise ValueError('表头与当前模块的模板不一致')
            elif any(values):
                yield i, (values + ['']*len(headers))[:len(headers)]
        if not batch.cells:
            raise ValueError('缺少表头')


def preview(scope, file, data, models):
    validate(data)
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
        for i,(model,names) in import_rows(scope,file):
            if not names:
                continue
            if model not in allowed or model in targets:
                raise ValueError(f'第 {i} 行车型不存在或重复：{model}')
            selected = {n.strip().casefold():n.strip() for n in names.splitlines() if n.strip()}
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
        ids = {r['id']:r for r in rows}
        identity = lambda r: tuple(r[k] for k in ('model','name','version','start'))
        keys = {}
        for r in rows:
            keys.setdefault(identity(r),[]).append(r)
        seen = set()
        for i,values in import_rows(scope,file):
            candidate = dict(zip(BENEFIT_FIELDS,values))
            if candidate['model'] not in allowed:
                raise ValueError(f'第 {i} 行车型不存在')
            ident = candidate['id']
            matches = keys.get(identity(candidate),[])
            if not ident and len(matches)>1:
                raise ValueError(f'第 {i} 行匹配多个权益，请使用导出表的编号')
            old = ids.get(ident) if ident else next(iter(matches),None)
            candidate['id'] = ident or (old['id'] if old else str(uuid4()))
            if candidate['id'] in seen:
                raise ValueError(f'第 {i} 行权益重复')
            seen.add(candidate['id'])
            if old:
                updated = {k:v or old[k] for k,v in candidate.items()}
                if updated == old:
                    continue
                fields = [k for k in BENEFIT_FIELDS if updated[k]!=old[k]]
                headers=COLUMNS['benefits'][1]
                def describe(record):
                    return '；'.join(headers[BENEFIT_FIELDS.index(k)]+'：'+record[k] for k in fields)
                changes.append([updated['model']+' · '+updated['name'],describe(old),describe(updated)])
                keys[identity(old)].remove(old)
                old.update(updated)
                keys.setdefault(identity(old),[]).append(old)
            else:
                changes.append([candidate['model'],'',candidate['name']+' · '+candidate['start']])
                rows.append(candidate)
                ids[candidate['id']]=candidate
                keys.setdefault(identity(candidate),[]).append(candidate)
    validate(data)
    return {'rows':rows,'changes':changes}
