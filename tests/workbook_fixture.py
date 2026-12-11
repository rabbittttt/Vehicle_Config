"""Historical workbook fixtures used to test previously stored snapshots."""
import json
import math
import re
from contextlib import closing
from datetime import date
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import Workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from xlsx_input import MAX_BYTES, WorkbookBatch
from stage_workbook import (
    BACKFILLED, COMPUTED, DAILY, DATE_FIELDS, HEADER_ALIASES, IMPORT_SHEETS, LEGACY_SUMMARY,
    MAX_CELLS, MAX_COLUMNS, MAX_ROWS, NO_PREORDER, PRIMARY, PROGRESS_SHEETS, RATE_FIELDS, RATIOS,
    SECONDARY, SUMMARY, SUMMARY_FIELDS, SUMMARY_INPUTS, _DailyStages, _append_excel_sheet, _cached,
    _calculated_summary_value, _daily_note, _days, _detail_head, _detail_rows, _export_sheets,
    _get, _import_scalar, _is_date, _key, _mark_no_preorder, _na_date_columns, _num, _put,
    _quantity_axis, _read_detail, _selected_sheet_names, _sheet, _sheet_sources, _summary_layout,
    _text, _trim, _whole_count, _without_note_columns, _summary_title, backfill_totals,
    export_workbook as export_module, normalize_daily_identities, normalize_generation_names,
)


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


def _summary_row(cells, caches, mapping, ignored, n, epoch, source):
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
        if col-1 not in mapping.values():
            row[col-1] = expected
        elif row[col-1] is not None and row[col-1]!=expected:
            override.add(col)
    return (_trim(row),[f'{n}:{col}' for col in sorted(override)],
            [f'{n}:{col}' for col in sorted(zero_fallback - override)])


def _archive_summary(row_pairs, epoch, source):
    head, _ = next(row_pairs, ((), ()))
    result = _sheet(SUMMARY, [SUMMARY_FIELDS.copy()])
    mapping, ignored = _summary_layout(head,None,source)
    for n,(cells,caches) in enumerate(row_pairs,2):
        row,special,zeros = _summary_row(cells,caches,mapping,ignored,n,epoch,source)
        result['rows'].append(row)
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


def _read_archive(path_or_bytes, display_names=None):
    scope = None
    names = display_names or {}
    if isinstance(path_or_bytes, bytes):
        raw = path_or_bytes
    else:
        path = Path(path_or_bytes)
        if path.stat().st_size > MAX_BYTES:
            raise ValueError('历史文件超过 8MB')
        raw = path.read_bytes()
    included = IMPORT_SHEETS
    try:
        batch = WorkbookBatch([{}])
        book, cached = batch.open_selected(raw, select_sheets=lambda names: _selected_sheet_names(names,scope,included))
    except (BadZipFile, KeyError, SyntaxError, OSError) as exc:
        raise ValueError('无法读取历史 XLSX 工作簿') from exc
    try:
        sources = _sheet_sources(book.sheetnames,scope)
        missing = [name for name in IMPORT_SHEETS if name not in sources]
        if missing:
            raise ValueError('缺少工作表：'+'、'.join(missing))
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
                result.append(_archive_summary(row_pairs,book.epoch,ws.title))
                for row in result[-1]['rows'][1:]:
                    model, stage = (names.get(v,v) for v in _key(row,1))
                    if model:
                        stages_by_model.setdefault(model,set()).add(stage)
                daily_stages = _DailyStages((model,stage) for model,stages in stages_by_model.items() for stage in stages)
                continue
            rows, headers = [], []
            source_headers = []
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
                if ((name==DAILY and _daily_note(cells,label,source_headers)) or
                        (headers and label in ('合计','总计'))):
                    continue
                try:
                    if is_head:
                        if mixed_daily and any(re.fullmatch(r'[Dd][1-9]\d*',str(c.value).strip()) for c in cells[1:]):
                            raise ValueError('整表迁入需要「小订by天」或使用自然日期列的「小订进度」，请核对工作表')
                        headers = _detail_head(name,cells,book.epoch,scope)
                        stage_as_first = name == DAILY and _summary_title(cells[0]) == SECONDARY
                        implicit_stage = not any(_summary_title(cell) == SECONDARY for cell in cells)
                        width = max((j+1 for j,c in enumerate(cells) if c.value is not None),default=0)
                        source_headers = headers[:width]
                        if name == DAILY:
                            note_columns = {j for j,title in enumerate(headers) if title == '备注'}
                        if progress:
                            quantity_columns = [j for j,field in enumerate(source_headers) if field is not None]
                        rows.append(_without_note_columns(headers,note_columns))
                    elif not headers:
                        raise ValueError('第一行须包含代际名或车型表头')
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


def import_workbook(path_or_bytes, *, display_names=None):
    """Reconstruct a historical snapshot for database and calculation regression fixtures."""
    data = {'sheets':_read_archive(path_or_bytes,display_names=display_names)}
    result = (normalize_generation_names(data,display_names,strict=True) if display_names else
              normalize_daily_identities(data,strict=True))['sheets']
    keys = {_key(row,1) for row in result[0]['rows'][1:]}
    for sheet in result[1:]:
        historic = {_key(row,idx) for _,row,_,idx in _detail_rows(sheet)} - keys
        if historic:
            sheet['historicalIdentities'] = [list(key) for key in sorted(historic)]
    return backfill_totals({'sheets': result})


def export_workbook(data, selection=None):
    selection = selection or {}
    if selection.get('scope') in ('schedule','reporting'):
        return export_module(data, selection)
    names = _export_sheets(selection, [sheet['name'] for sheet in data['sheets']])
    book = Workbook()
    book.remove(book.active)
    for sheet in data['sheets']:
        if sheet['name'] in names:
            if sheet['name'] == DAILY:
                sheet = daily_export_sheet(sheet, selection.get('dateFrom'), selection.get('dateTo'))
            _append_excel_sheet(book, sheet, selection.get('models', []))
    out = BytesIO()
    book.save(out)
    book.close()
    return out.getvalue()


def seed_saved_workbook(store, raw):
    """Install an existing draft in an isolated test store without an upload route."""
    with closing(store.connect()) as db, db:
        db.execute('UPDATE draft SET data=?, revision=revision+1 WHERE id=1',
                   (json.dumps(import_workbook(raw),ensure_ascii=False),))
    return store.get()
