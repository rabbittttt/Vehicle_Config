"""SQLite-backed campaign drafts and immutable published editions."""
from contextlib import closing, contextmanager
from collections import Counter, defaultdict
from functools import partial
import json
import math
import os
from pathlib import Path
import sqlite3
from tempfile import NamedTemporaryFile

from catalog import Conflict, now, read_history_page
import product_profiles
import channel_stores
import campaign_timing as timing
from campaign_merge import merge_workbooks, recalled_base, remember_base, rename_cached_workbooks
from stage_workbook import (
    BACKFILLED, DAILY, DATE_FIELDS, IMPORT_SHEETS, LEGACY_DAILY, NO_PREORDER, PREORDER_DATES,
    RATE_FIELDS, RATIOS, RENAMED_SHEETS, SECONDARY, SUMMARY, SUMMARY_FIELDS,
    apply_edits, backfill_totals, prune_progress_data, empty_workbook, export_workbook, normalize_total_sources,
    anchor_historical_days, normalize_daily_identities, normalize_generation_names, review_daily_totals, validate_publication,
)


def encode(data):
    return json.dumps(data, ensure_ascii=False, separators=(',', ':'), allow_nan=False)


ARCHIVED_PREORDER_PROGRESS = '小订进度（历史）'


def _normalize_stored_sheets(data):
    """Upgrade sheet names and drop obsolete comparison copies without changing cell values."""
    sheets = data['sheets']
    has_legacy_daily = any(sheet['name'] == LEGACY_DAILY for sheet in sheets)
    renamed = []
    names = set()
    for sheet in sheets:
        name = RENAMED_SHEETS.get(sheet['name'],sheet['name'])
        if sheet['name'] == DAILY and (has_legacy_daily or any(
                isinstance(field, str) and field.startswith('D') and field[1:].isdigit()
                for field in sheet['rows'][0])):
            name = ARCHIVED_PREORDER_PROGRESS
        if name in names:
            raise ValueError(f'数据中有两张「{name}」，无法确定对应的工作表')
        names.add(name)
        if name == SUMMARY:
            sheet = normalize_total_sources(sheet)
        renamed.append(sheet if name == sheet['name'] else {**sheet,'name':name})
    if all(original is updated for original, updated in zip(sheets, renamed)):
        return data
    return {**data,'sheets':renamed}


def _preorder_date_rows(sheet):
    header_rows = set(sheet['headerRows'])
    columns = []
    for number, row in enumerate(sheet['rows'], 1):
        if number in header_rows:
            columns = [i for i, field in enumerate(row) if field in PREORDER_DATES]
        elif columns:
            yield number, row, columns


def _report_payload(editor_payload):
    """Existing report readers accept only ISO dates or null in date columns."""
    data = json.loads(editor_payload)
    channel_stores.project(data)
    timing.project(data["sheets"][0])
    for sheet in data['sheets']:
        marked = []
        for number, row, columns in _preorder_date_rows(sheet):
            if any(i < len(row) and row[i] == NO_PREORDER for i in columns):
                marked.append(number)
                for i in columns:
                    if i < len(row):
                        row[i] = None
        if not marked:
            continue
        sheet['noPreorderRows'] = marked
        if sheet['name'] == SUMMARY:
            head = sheet['rows'][0]
            head.append('有小订')
            for number in marked:
                row = sheet['rows'][number-1]
                row.extend([None] * (len(head)-1-len(row)))
                row.append(False)
    return encode(data)


def decode_workbook(payload):
    data = json.loads(payload)
    for sheet in data['sheets']:
        if sheet['name'] == DAILY:
            # Previously opened editors and merge baselines address physical cells.
            # Clear retired values without shifting their remaining row or column coordinates.
            sheet.pop('totalRows',None)
            headers = set(sheet['headerRows'])
            total_columns = []
            for n,row in enumerate(sheet['rows'],1):
                if n in headers:
                    total_columns = [i for i,title in enumerate(row) if title in ('合计','总计')]
                elif row and row[0] in ('合计','总计'):
                    row[:] = ['合计']
                else:
                    for i in total_columns:
                        if i < len(row):
                            row[i] = None
        marked = set(sheet.pop('noPreorderRows', []))
        if not marked:
            continue
        summary = sheet['name'] == SUMMARY
        if summary:
            sheet['rows'][0].pop()  # Report-only 有小订 column.
        for number, row, columns in _preorder_date_rows(sheet):
            if number not in marked:
                continue
            for i in columns:
                row[i] = NO_PREORDER
            if summary:
                row.pop()
                while row and row[-1] is None:
                    row.pop()
    timing.restore(data['sheets'][0])
    header = data['sheets'][0]['rows'][0]
    # Retain physical column offsets for saved edits and downstream readers.
    # Normalize older summary headers only in the editor representation.
    if header[23:25] == ['小订待转单','小订待转单占比']:
        summary = data['sheets'][0]
        for row in summary['rows']:
            for i in range(23,min(25,len(row))):
                row[i] = None
        summary['computed'] = [c for c in summary['computed'] if c not in (24,25)]
        for field in ('literalCells','derivedCells','zeroFallbackCells'):
            if field in summary:
                summary[field] = [v for v in summary[field] if v.rsplit(':',1)[-1] not in ('24','25')]
    if header[5] == '小订发布时间':
        header[5] = SUMMARY_FIELDS[5]
    if header[14] is None:
        header[14] = SUMMARY_FIELDS[14]
    return anchor_historical_days(prune_progress_data(data))


def _edited_workbook(draft, edits, *, observe=None, display_names=None):
    data = apply_edits(draft, edits, observe=observe, display_names=display_names)
    # Keep editor previews and restored editions identical after report padding.
    for row in data['sheets'][0]['rows'][1:]:
        if NO_PREORDER in row[8:10] or len(row) > 30:
            while row and row[-1] is None:
                row.pop()
    return data


def _publication_rows(sheet):
    """Match spreadsheet rows by block and stage, including duplicate historical entries."""
    indexed = {}
    if sheet is None:
        return indexed
    marks = defaultdict(dict)
    for tag in ('manualTotals', 'literalCells', 'derivedCells', 'zeroFallbackCells'):
        for address in sheet.get(tag, []):
            row, col = map(int, address.split(':'))
            marks[row].setdefault(col-1, []).append(tag)
    starts = sheet['headerRows']
    for block, start in enumerate(starts):
        head = sheet['rows'][start-1]
        secondary = head.index(SECONDARY)
        end = starts[block+1]-1 if block+1 < len(starts) else len(sheet['rows'])
        occurrences = Counter()
        for n in range(start, end):
            row = sheet['rows'][n]
            if not any(value is not None and value != '' for value in row):
                continue
            stage = (row[0] or '', (row[secondary] or '') if secondary < len(row) else '')
            indexed[block, stage, occurrences[stage]] = (head, row, marks.get(n+1, {}))
            occurrences[stage] += 1
    return indexed


def _publication_fields(record):
    if record is None:
        return {}
    headers, row, marks = record
    values = dict(zip(headers, row))
    for index, tags in marks.items():
        field = headers[index]
        values[field] = (values.get(field), tags)
    return values


def _sheet_differences(old, new):
    """Keep the preview and published history aligned on the same row and field keys."""
    old_heads, new_heads = ([s['rows'][n-1] for n in s['headerRows']] if s else [] for s in (old,new))
    for i in range(max(len(old_heads), len(new_heads))):
        a = old_heads[i] if i < len(old_heads) else []
        b = new_heads[i] if i < len(new_heads) else []
        if a != b:
            yield None, f'第 {i+1} 段', '修改', '表头', a, b
    left, right = _publication_rows(old), _publication_rows(new)
    old_order = {key:i for i,key in enumerate(left,1)}
    new_order = {key:i for i,key in enumerate(right,1)}
    reordered = left.keys() == right.keys() and old_order != new_order
    for key in dict.fromkeys([*right,*left]):
        block, stage, occurrence = key
        label = ' · '.join(v for v in stage if v)
        if max(len(old_heads),len(new_heads)) > 1:
            label += f' · 第 {block+1} 段'
        if occurrence:
            label += f' · 同名第 {occurrence+1} 行'
        if reordered and old_order[key] != new_order[key]:
            yield key, label, '修改', '行序', old_order[key], new_order[key]
        if left.get(key) == right.get(key):
            continue
        a, b = _publication_fields(left.get(key)), _publication_fields(right.get(key))
        action = '新增' if key not in left else '移除' if key not in right else '修改'
        for field in dict.fromkeys([*b,*a]):
            if field and a.get(field) != b.get(field):
                yield key, label, action, field, a.get(field), b.get(field)


AUTO_TOTAL_FIELDS = {SUMMARY_FIELDS[col-1] for col in BACKFILLED}
_SOURCE_LABELS = {'manualTotals':'手动填报值','literalCells':'历史值','derivedCells':'计算值','zeroFallbackCells':'缺值按零'}


def _value_source(cell):
    if isinstance(cell, tuple):
        value, tags = cell
        return value, '、'.join(_SOURCE_LABELS.get(t,t) for t in tags)
    return cell, ''


def _preview_detail(name, label, action, field, left, right):
    before, source = _value_source(left)
    after, target = _value_source(right)
    rate = name == SUMMARY and field in RATE_FIELDS
    kind = action
    if action == '修改':
        if field in ('表头','行序'):
            kind = field + '变更'
        elif before == after:
            kind = '来源变更'
        elif rate:
            # Do not present spreadsheet rounding noise as a business adjustment.
            tiny = (source == target and isinstance(before,(int,float)) and isinstance(after,(int,float))
                    and math.isclose(before,after,rel_tol=1e-13))
            kind = '仅精度差异' if tiny else '公式重算'
        elif after is None:
            kind = '清空'
        elif name == SUMMARY and field in AUTO_TOTAL_FIELDS:
            kind = '手动填报值' if target else '逐日合计'
    detail = dict(stage=label, field=field, kind=kind, before=before, after=after)
    if rate:
        detail['rate'] = True
    if source != target:
        if before is not None:
            detail['beforeSource'] = source or '未标记'
        if after is not None:
            calculated = '公式计算' if rate else '逐日合计' if field in AUTO_TOTAL_FIELDS else '未标记'
            detail['afterSource'] = target or calculated
    return detail


def publication_changes(published, candidate):
    previous = {s['name']:s for s in published['sheets']}
    current = {s['name']:s for s in candidate['sheets']}
    changes = []
    for name in dict.fromkeys([*current, *previous]):
        old, new = previous.get(name), current.get(name)
        if old == new:
            continue
        stages, fields, rows, details = {}, {}, {}, []
        for key,label,action,field,a,b in _sheet_differences(old,new):
            details.append(_preview_detail(name,label,action,field,a,b))
            if key is None:
                continue
            rows[key] = action
            stage = key[1]
            if stage[0] and stage[0] != '合计':
                stages[stage] = None
            fields[field] = None
        counts = Counter(rows.values())
        changes.append({'name':name, 'added':counts['新增'], 'removed':counts['移除'], 'updated':counts['修改'],
                        'stageCount':len(stages), 'stages':list(stages)[:4],
                        'fieldCount':len(fields), 'fields':list(fields)[:6], 'details':details})
    stores = list(channel_stores.differences(published, candidate))
    if stores:
        subjects = list(dict.fromkeys(row[1] for row in stores))
        fields = list(dict.fromkeys(row[3] for row in stores))
        counts = {kind:sum(row[2] == kind for row in stores) for kind in ('新增','移除','修改')}
        changes.append(dict(name=channel_stores.TITLE, added=counts['新增'], removed=counts['移除'], updated=counts['修改'],
                            stageCount=len(subjects), stages=[[s,''] for s in subjects[:4]],
                            fieldCount=len(fields), fields=fields[:6],
                            details=[_preview_detail(*row) for row in stores]))
    return changes


def _history_value(cell):
    value, source = _value_source(cell)
    return f"{value if value is not None else '—'}（{source}）" if source else value


def publication_details(before, after):
    yield from channel_stores.differences(before, after)
    previous = {s['name']:s for s in before['sheets']}
    current = {s['name']:s for s in after['sheets']}
    for name in IMPORT_SHEETS:
        old, new = previous.get(name), current.get(name)
        if old != new:
            for _,label,action,field,a,b in _sheet_differences(old,new):
                yield [name, label, action, field, _history_value(a), _history_value(b)]


def _timing_key(record, names):
    model = record[0]
    stage = (record[1] if len(record) > 1 else '') or ''
    return names.get(model, model), names.get(stage, stage)


def _published_timings(published, names):
    rows = [(_timing_key(r, names), r) for r in published['sheets'][0]['rows'][1:] if r]
    counts = Counter(key for key, _ in rows)
    return [[*key, *timing.values(r)] for key, r in rows if counts[key] == 1]


class CampaignStore:
    def __init__(self, root, display_names=None, *, readonly=False):
        self.display_names = display_names
        self.root = Path(root) / 'campaigns'
        self.readonly = readonly
        self.path = self.root / 'campaigns.sqlite3'
        self.snapshot = self.root / 'published.json'
        if readonly:
            return
        self.root.mkdir(exist_ok=True, parents=True)
        with closing(self.connect()) as db:
            self._initialize(db)
        self._project(check_contents=True)

    def _initialize(self, db):
        db.executescript("""
            CREATE TABLE IF NOT EXISTS publications (
                revision INTEGER PRIMARY KEY, data TEXT NOT NULL,
                actor TEXT NOT NULL, created_at TEXT NOT NULL
            );
            CREATE VIEW IF NOT EXISTS events AS
                SELECT revision AS id, '发布' AS kind, actor, created_at AS time
                FROM publications WHERE revision > 0;
            CREATE TABLE IF NOT EXISTS draft (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                revision INTEGER NOT NULL, published_revision INTEGER NOT NULL,
                projected_revision INTEGER NOT NULL, data TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS profile_versions (
                id INTEGER PRIMARY KEY, kind TEXT NOT NULL, actor TEXT NOT NULL, time TEXT NOT NULL, data TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS activity (
                revision INTEGER PRIMARY KEY, action TEXT NOT NULL,
                actor TEXT NOT NULL, created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS edit_bases (
                token TEXT PRIMARY KEY, revision INTEGER NOT NULL, digest TEXT NOT NULL,
                data BLOB, saved_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            );
            CREATE INDEX IF NOT EXISTS cached_edit_bases ON edit_bases(saved_at) WHERE data IS NOT NULL;
            CREATE TABLE IF NOT EXISTS generation_context (
                id INTEGER PRIMARY KEY CHECK (id=1), display_names TEXT NOT NULL
            );
        """)
        with db:
            db.execute('BEGIN IMMEDIATE')
            initial = encode(empty_workbook())
            db.execute("INSERT OR IGNORE INTO publications VALUES (0, ?, '', '')", (initial,))
            db.execute("INSERT OR IGNORE INTO draft VALUES (1, 0, 0, 0, ?)", (initial,))
            version = db.execute('PRAGMA user_version').fetchone()[0]
            # Older migrations below also run against the current sheet names.
            if version < 6:
                self._migrate_stored_sheets(db)
            if version < 2:
                self._migrate_progress_data(db, version)
            if version < 3:
                self._repair_daily_draft_identities(db)
            if version < 6:
                db.execute('PRAGMA user_version=6')

    @staticmethod
    def _migrate_stored_sheets(db):
        for table, key, column in (('publications','revision','data'), ('draft','id','data')):
            for identity, payload in db.execute(f'SELECT {key},{column} FROM {table}'):
                before = json.loads(payload)
                after = _normalize_stored_sheets(before)
                if after is not before:
                    db.execute(f'UPDATE {table} SET {column}=? WHERE {key}=?',(encode(after),identity))
        rename_cached_workbooks(db,_normalize_stored_sheets)

    @staticmethod
    def _repair_daily_draft_identities(db):
        def repair(raw):
            data = json.loads(raw)
            repaired = normalize_daily_identities(data)
            return encode(repaired) if repaired != data else None

        draft = db.execute('SELECT revision,data FROM draft WHERE id=1').fetchone()
        repaired = repair(draft['data'])
        if repaired is not None:
            # Merging daily rows can invalidate physical coordinates held by open editors.
            db.execute('UPDATE draft SET revision=revision+1,data=? WHERE id=1',(repaired,))
            db.execute('DELETE FROM edit_bases')
        db.execute('PRAGMA user_version=3')

    @staticmethod
    def _migrate_progress_data(db, version):
        def cleaned(payload, *, published=False):
            before = json.loads(payload)
            after = prune_progress_data(before)
            if published:
                # Old editions can contain retired sheets unrelated to this migration.
                retained = {sheet['name']: sheet for sheet in after['sheets']}
                # Early editions also had a 小订进度 sheet. Preserve its archived
                # observations and column positions, stripping only the per-row dates.
                for sheet in before['sheets']:
                    if sheet['name'] != ARCHIVED_PREORDER_PROGRESS:
                        continue
                    header_rows = set(sheet['headerRows'])
                    columns = set()
                    rows = []
                    for number, row in enumerate(sheet['rows'], 1):
                        if number in header_rows:
                            columns = {i for i, field in enumerate(row)
                                       if field in DATE_FIELDS or field == '小转大结束日期'}
                        rows.append([None if i in columns else value for i, value in enumerate(row)])
                    archived = {**sheet, 'rows':rows}
                    archived.pop('noPreorderRows', None)
                    retained[sheet['name']] = archived
                after['sheets'] = [retained.get(sheet['name'], sheet) for sheet in before['sheets']
                                   if sheet['name'] not in ('大定进度', '总大定进度')]
            return encode(after) if before != after else None

        # Preserve edition numbers, timestamps and summary values exactly as published.
        for edition in db.execute('SELECT revision, data FROM publications ORDER BY revision'):
            payload = cleaned(edition['data'], published=True)
            if payload is not None:
                db.execute('UPDATE publications SET data=? WHERE revision=?', (payload, edition['revision']))

        draft = db.execute('SELECT revision, data FROM draft WHERE id=1').fetchone()
        payload = cleaned(draft['data'])
        if payload is not None:
            # Browsers may still hold physical coordinates from the old column layout.
            db.execute('UPDATE draft SET revision=revision+1, data=? WHERE id=1', (payload,))
        if version == 0 or payload is not None:
            db.execute('DELETE FROM edit_bases')
        db.execute('PRAGMA user_version=2')

    def connect(self):
        if self.readonly:
            if self.path.is_file():
                db = sqlite3.connect(self.path.resolve().as_uri() + '?mode=ro', uri=True, timeout=15)
            else:
                db = sqlite3.connect(':memory:')
                db.row_factory = sqlite3.Row
                self._initialize(db)
            db.execute('PRAGMA query_only=ON')
        else:
            db = sqlite3.connect(self.path, timeout=15)
        db.row_factory = sqlite3.Row
        return db

    @contextmanager
    def _write(self):
        if self.readonly:
            raise PermissionError('服务维护中，暂不可写入')
        with closing(self.connect()) as db, db:
            db.execute('BEGIN IMMEDIATE')
            yield db

    @staticmethod
    def _current(db):
        return db.execute("""
            SELECT d.*, p.data AS published_data FROM draft d
            JOIN publications p ON p.revision = d.published_revision
            WHERE d.id = 1
        """).fetchone()

    def _context(self, db):
        row = dict(self._current(db))
        names = self.display_names() if self.display_names else {}
        row['display_names'] = names
        if self.readonly or not self.display_names:
            return row, None
        previous = db.execute('SELECT display_names FROM generation_context WHERE id=1').fetchone()
        signature = encode(dict(sorted(names.items())))
        if previous is not None and previous[0] == signature:
            return row, None
        return row, (signature, previous is not None or bool(names and row['revision']))

    def _editing_row(self, db):
        """Invalidate stale coordinates only inside the serialized transaction."""
        row, change = self._context(db)
        if change:
            signature, invalidate = change
            db.execute('INSERT OR REPLACE INTO generation_context VALUES (1,?)', (signature,))
            if invalidate:
                db.execute('UPDATE draft SET revision=revision+1 WHERE id=1')
                db.execute('DELETE FROM edit_bases')
                row['revision'] += 1
        return row

    @contextmanager
    def _read(self, *, published=False):
        with closing(self.connect()) as db, db:
            db.execute('BEGIN')
            if published:
                yield db, self._current(db)
                return
            row, change = self._context(db)
            if not change or not change[1]:
                yield db, row
                return
        # Release the read snapshot before competing with writers, then recheck.
        with self._edit() as snapshot:
            yield snapshot

    @contextmanager
    def _edit(self):
        with self._write() as db:
            yield db, self._editing_row(db)

    def _editor_data(self, payload):
        data = channel_stores.unpack(decode_workbook(payload))
        # Old editions predate channel counts. Never re-seed a web edition, even if empty.
        if channel_stores.KEY not in data:
            legacy = channel_stores.legacy_counts(self.root.parent)
            if legacy is not None:
                data[channel_stores.KEY] = legacy
        return data

    def _draft(self, row):
        return normalize_generation_names(self._editor_data(row['data']), row['display_names'])

    @staticmethod
    def _edition(revision, data):
        return {**data, 'schemaVersion': 1, 'revision': revision}

    def _project(self, check_contents=False):
        """Serialize replacements with publication writes, always projecting the newest edition."""
        with self._write() as db:
            row = self._current(db)
            revision = row['published_revision']
            if not revision:
                return ''
            try:
                if not check_contents and row['projected_revision'] == revision and self.snapshot.is_file():
                    return ''
                data = self._edition(revision, json.loads(row['published_data']))
                payload = encode(data).encode('utf-8')
                if not (check_contents and self.snapshot.is_file()
                        and self.snapshot.read_bytes() == payload):
                    self._replace_snapshot(payload)
                db.execute('UPDATE draft SET projected_revision = ? WHERE id = 1', (revision,))
            except OSError:
                db.execute('UPDATE draft SET projected_revision = -1 WHERE id = 1')
                return '发布版本已保存，报表数据文件暂未更新。请检查目录写入权限或文件占用后重新载入。'
        return ''

    def _replace_snapshot(self, data):
        temporary = None
        try:
            with NamedTemporaryFile(dir=self.root, prefix='.publish-', suffix='.tmp', delete=False) as f:
                temporary = Path(f.name)
                f.write(data)
                f.flush()
                os.fsync(f.fileno())
            os.replace(temporary, self.snapshot)
        finally:
            if temporary is not None:
                temporary.unlink(missing_ok=True)

    def _response(self, row, data=None, error='', *, shared=None):
        if data is None:
            data = backfill_totals(self._draft(row))
        issues = {}
        daily_totals = review_daily_totals(data, issues=issues)
        published = self._editor_data(row['published_data'])
        return {
            **data,
            'effectiveDates': [timing.effective(r)[8:14] for r in data['sheets'][0]['rows'][1:]],
            'publishedTimings': _published_timings(published, row['display_names']),
            'reviewDailyTotals': daily_totals,
            'reviewDailyIssues': issues,
            'summaryRates': [[rate-1, top-1, bottom-1] for rate,(top,bottom) in RATIOS.items()],
            'available': True,
            'generationDisplayNames': row['display_names'],
            'revision': row['revision'],
            'publishedRevision': row['published_revision'],
            'hasUnpublishedChanges': (data if shared is None else shared) != published,
            'projectionPending': bool(error),
            'projectionError': error,
            'edits': [],
        }

    def _needs_projection(self, row):
        return row['published_revision'] and (
            row['projected_revision'] != row['published_revision'] or not self.snapshot.is_file())

    def _read_row(self):
        with self._read() as (_, row):
            return row

    def get(self):
        row = self._read_row()
        if self._needs_projection(row):
            if self.readonly:
                return self._response(row, error='发布快照待同步')
            error = self._project()
            return self._response(self._read_row(), error=error)
        return self._response(row)

    def history_page(self, page=1, query=''):
        with closing(self.connect()) as db:
            return read_history_page(db, page, query)

    def history_changes(self, edition):
        if edition < 1:
            raise ValueError('发布记录不存在')
        with closing(self.connect()) as db:
            rows = db.execute('SELECT revision,data FROM publications WHERE revision<=? ORDER BY revision DESC LIMIT 2',
                              (edition,)).fetchall()
        if not rows or rows[0]['revision'] != edition:
            raise ValueError('发布记录不存在')
        return publication_details(self._editor_data(rows[1]['data']), self._editor_data(rows[0]['data']))

    def published(self, revision=None, *, editor=False):
        with closing(self.connect()) as db:
            if revision is None:
                row = self._current(db)
                revision, payload = row['published_revision'], row['published_data']
            else:
                row = db.execute('SELECT data FROM publications WHERE revision = ?', (revision,)).fetchone()
                if row is None:
                    raise ValueError('找不到指定的车型日程与填报发布版本')
                payload = row['data']
        data = normalize_daily_identities(self._editor_data(payload)) if editor else json.loads(payload)
        return self._edition(revision, data)

    @staticmethod
    def _check(row, revision):
        if type(revision) is not int or revision < 0:
            raise ValueError('缺少有效的车型日程与填报草稿版本')
        if row['revision'] != revision:
            raise Conflict('车型日程与填报草稿已被其他人修改，请重新载入后核对')

    def _base(self, db,row,revision,view_token,base_sheets,current=None):
        if type(revision) is not int or revision<0:
            raise ValueError('缺少有效的草稿版本')
        if revision==row['revision'] and view_token is None:
            return current if current is not None else backfill_totals(self._draft(row))
        return channel_stores.unpack(recalled_base(db,revision,view_token,base_sheets,_normalize_stored_sheets))

    def preview(self, revision, edits, *, merge=False, view_token=None, base_sheets=None):
        with self._read() as (db, row):
            if merge and (view_token is not None or revision != row['revision']):
                base = self._base(db,row,revision,view_token,base_sheets)
            else:
                self._check(row, revision)
                base = None
        if base is None:
            base = self._draft(row)
        data = _edited_workbook(base, edits, display_names=row['display_names'])
        response = self._response(row, data)
        response['revision'] = revision
        if merge and view_token:
            response['viewToken'] = view_token
        return response

    def publish_preview(self, revision, edits):
        with self._read() as (_, row):
            self._check(row, revision)
        data = _edited_workbook(self._draft(row), edits, display_names=row['display_names'])
        changes = publication_changes(self._editor_data(row['published_data']), data)
        error = ''
        if changes:
            try:
                validate_publication(normalize_generation_names(data, row['display_names'], strict=True))
            except ValueError as exc:
                error = str(exc)
        return {'revision':revision, 'publishedRevision':row['published_revision'], 'changes':changes, 'error':error}

    def timing(self, request, actor=None):
        """Only apply selected fields to the published stage, never publish the draft."""
        requested = (request.get('model'), request.get('secondary') or '')
        if not all(isinstance(part, str) for part in requested) or not requested[0]:
            raise ValueError('请提供有效的车型和阶段')

        def locate(data):
            hits = [(i, r) for i,r in enumerate(data['sheets'][0]['rows'][1:],2)
                    if r and _timing_key(r, names) == key]
            if len(hits) > 1:
                raise ValueError('多条日程对应同一标准车型阶段，请先核对代际显示名称')
            if len(hits) != 1:
                raise ValueError('请先在车型与日程发布该车型和阶段，核对代际名后再试')
            return hits[0]

        transaction = self._read if actor is None else self._edit
        with transaction() as (db, row):
            names = row['display_names']
            key = _timing_key(requested, names)
            draft = self._draft(row)
            published = channel_stores.unpack(decode_workbook(row['published_data']))
            pn, base = locate(published)
            dn, staged = locate(draft)
            result = dict(revision=row['revision'], publishedRevision=row['published_revision'],
                          dates=list(timing.window(base)), planned=base[8:12],
                          published=timing.values(base), draft=timing.values(staged))
            if 'changes' not in request:
                if actor is not None:
                    raise ValueError('请选择发布项目')
                return result
            self._check(row, request.get('revision'))
            changes = request['changes']
            if not isinstance(changes,dict) or not changes or changes.keys()-timing.GROUPS.keys():
                raise ValueError('请选择盲订、小订延期或首销延期')
            def update(data, number, display_names=None):
                edits = []
                for group, values in changes.items():
                    slots = timing.GROUPS[group]
                    if not isinstance(values,list) or len(values)!=len(slots):
                        raise ValueError('日程字段不完整')
                    for col, value in zip(slots,values):
                        edits.append(dict(sheet=SUMMARY,row=number,col=col+1,value=value))
                return _edited_workbook(data, edits, display_names=display_names)
            # Only use aliases for matching. Full roster changes belong to a regular release.
            candidate = update(published, pn)
            updated = locate(candidate)[1]
            result['after'] = list(timing.window(updated, strict=True))
            result['changed'] = timing.values(updated) != result['published']
            if actor is None:
                return result
            if not result['changed']:
                raise ValueError('所选日程与已发布版本一致')
            merged = update(draft, dn, names)
            # Unrelated draft fields, including unfinished dates, stay editable.
            self._update(db, row, encode(merged), '发布', actor, published=encode(candidate))
            result.update(revision=row['revision']+1, publishedRevision=row['published_revision']+1)
        result['projectionError'] = self._project()
        return result

    def _update(self, db, row, data, action, actor, *, previous=None, published=None):
        if previous is None:
            previous = backfill_totals(self._draft(row))
        remember_base(db,row['revision'],previous)
        revision = row['revision'] + 1
        edition = row['published_revision']
        timestamp = now()
        if action == '发布':
            edition += 1
            db.execute('INSERT INTO publications VALUES (?, ?, ?, ?)', (edition, _report_payload(published or data), actor, timestamp))
        db.execute('UPDATE draft SET revision=?, published_revision=?, data=? WHERE id=1',
                   (revision, edition, data))
        db.execute('INSERT INTO activity VALUES (?, ?, ?, ?)', (revision, action, actor, timestamp))

    def save_merged(self, revision, edits, actor, view_token=None, resolutions=None, base_sheets=None, *, profiles=None):
        if resolutions is not None and not isinstance(resolutions,dict):
            raise ValueError('冲突处理选择无效')
        with self._edit() as (db, row):
            current = backfill_totals(self._draft(row))
            base = self._base(db,row,revision,view_token,base_sheets,current)
            replay = partial(_edited_workbook,display_names=row['display_names'])
            merged,visible = merge_workbooks(base,current,edits,resolutions or {},row['revision'],replay)
            if merged!=current:
                self._update(db,row,encode(merged),'草稿',actor,previous=current)
                row = {**self._current(db), 'display_names':row['display_names']}
            token = None if visible==merged else remember_base(db,row['revision'],visible,private=True)
            if profiles is not None:
                profile_state = product_profiles.save_in_transaction(db,profiles['data'],profiles['revision'],actor,
                                                                     can_clear_benefits=profiles.get('can_clear_benefits',False),
                                                                     resolutions=profiles.get('resolutions'))
        error = self._project() if self._needs_projection(row) else ''
        result = self._response(row,visible,error,shared=merged)
        if token:
            result['viewToken'] = token
        if profiles is not None:
            return {'campaign':result, 'profiles':profile_state}
        return result

    def save(self, revision, edits, actor, publish=False, *, merge=False, view_token=None,
             resolutions=None, base_sheets=None):
        if merge and not publish:
            return self.save_merged(revision,edits,actor,view_token,resolutions,base_sheets)
        with self._edit() as (db, row):
            if publish and view_token is not None:
                raise Conflict('请核对最新共享草稿后发布')
            self._check(row, revision)
            draft = self._draft(row)
            data = _edited_workbook(draft, edits, display_names=row['display_names'])
            if publish:
                data = normalize_generation_names(data, row['display_names'], strict=True)
                validate_publication(data)
                if data == self._editor_data(row['published_data']):
                    raise ValueError('没有需要发布的车型日程与填报变更')
            if publish or data != draft:
                self._update(db, row, encode(data), '发布' if publish else '草稿', actor)
        return self.get()

    def export(self, selection, source='published'):
        return export_workbook(self.export_data(source), selection)

    def export_data(self, source, *, profile_versions=None):
        if source not in ('draft', 'published'):
            raise ValueError('未知的导出来源')
        with self._read(published=source == 'published') as (db, row):
            if profile_versions is not None:
                if any(type(value) is not int or value < 0 for value in profile_versions):
                    raise ValueError('缺少导出版本，请重新打开导出')
                published = source == 'published'
                condition = " WHERE kind='发布'" if published else ''
                profiles = db.execute('SELECT COALESCE(MAX(id),0) FROM profile_versions'+condition).fetchone()[0]
                revision = row['published_revision'] if published else row['revision']
                if profile_versions != (revision,profiles):
                    raise Conflict('车型资料已更新，请重新打开导出')
        if source == 'published' and not row['published_revision']:
            if profile_versions is not None:
                return empty_workbook()
            raise ValueError('车型日程与填报数据尚未发布')
        if source == 'draft':
            return backfill_totals(self._draft(row))
        return normalize_daily_identities(self._editor_data(row['published_data']))
