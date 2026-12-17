"""Import user-selected one-page benefits into the existing versioned profile draft."""
from collections import defaultdict
from contextlib import closing
from datetime import date
import hashlib
import json
import re
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from catalog import Conflict
from benefit_onepage import filename_period_key, header_key, legacy_scope, parse_onepage
from campaign_merge import MergeConflict
import product_profiles


def _json(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(',', ':'))


def clear_benefits(connect, *, actor, revision, clear_matches=False):
    """Reset all periods and their import baselines in one administrator draft save."""
    if type(revision) is not int or revision < 0 or type(clear_matches) is not bool:
        raise ValueError('车型资料版本或清空选项无效')
    with closing(connect()) as db, db:
        db.execute('BEGIN IMMEDIATE')
        current = product_profiles.state(db)
        if revision != current['revision']:
            raise Conflict('车型资料已更新，请重新载入草稿后再清空')
        draft = {**current['draft'], 'benefits':[]}
        if clear_matches:
            draft.update(benefitModelMatches={}, benefitVersionMatches={}, benefitMatches={})
        # Created lazily on the first upload. Originals and prior versions stay intact.
        for table in ('benefit_import_periods', 'benefit_import_files'):
            if db.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table,)).fetchone():
                db.execute(f'DELETE FROM {table}')
        return product_profiles.save_in_transaction(db, draft, revision, actor, can_clear_benefits=True)


def _scope_key(row):
    version = row['version']
    versions = tuple(sorted(version)) if isinstance(version,list) else (version,)
    return row['model'], versions, row['category'], row['item']


def _periods(rows):
    periods = defaultdict(dict)
    for row in rows:
        period = row['start'], row['end']
        key = [*period, *_scope_key(row)]
        if 'headerKey' in row:
            key.append(row['headerKey'])
        ident = 'onepage-' + hashlib.sha256(_json(key).encode()).hexdigest()
        entry = {**row,'id':ident}
        if ident in periods[period] and periods[period][ident] != entry:
            raise ValueError(f'{row["model"]} 的「{row["item"]}」在同一适用版本和活动期有重复内容')
        periods[period][ident] = entry
    if not periods:
        raise ValueError('未识别到权益明细')
    return periods


def _mapped_rows(source, draft):
    """Project both sides of an import diff using identical per-generation IDs."""
    matches = draft.get('benefitModelMatches', {})
    version_matches = draft.get('benefitVersionMatches', {})
    existing = {(row.get('sourceId', row['id']), row['model']):row for row in draft['benefits']}
    used_ids = {row['id'] for row in draft['benefits']}
    projected = []
    for row in source:
        name, ident = row['model'], row['id']
        decision = draft.get('benefitMatches',{}).get(header_key(row))
        targets = tuple(decision) if decision else product_profiles.benefit_targets(matches.get(name, name))
        if len(projected)+len(targets) > 10000:
            raise ValueError('匹配后的购车权益超过 10000 条')
        for index, target in enumerate(targets):
            prior = existing.get((ident, target))
            # The first generation inherits the source ID. Additional targets
            # keep their own ID even if the original first target is removed.
            item = {**row, 'model':target}
            if prior:
                item['id'] = prior['id']
            elif index or ident in used_ids:
                item['id'] = 'onepage-copy-' + hashlib.sha256(_json([ident,target]).encode()).hexdigest()
            if decision or (prior and 'sourceId' in prior) or (not prior and (len(targets)>1 or target!=name)):
                item.update(sourceId=ident, sourceModel=name)
            raw = row['version']
            if decision:
                item.update(sourceVersion=raw, version=decision[target], headerKey=header_key(row))
            elif isinstance(raw, str) and raw:
                selected = version_matches.get(target,{}).get(raw)
                if selected or (prior and prior.get('sourceVersion')==raw):
                    item.update(sourceVersion=raw, version=selected or raw)
            projected.append(item)
    return projected


def _align_reviewed_headers(old, incoming, draft):
    """Keep the original ID when a reviewed legacy heading now parses as a generation."""
    reviewed = {r.get('sourceId',r['id']) for r in draft['benefits'] if r.get('baseModel')}
    ids = {}
    legacy = defaultdict(list)
    for row in old:
        if row['id'] in reviewed:
            row.update(legacy_scope(row) or {})
        key = _scope_key(row)
        if 'headerKey' in row:
            ids[key,row['headerKey']] = row['id']
        else:
            legacy[key].append(row['id'])
    for row in incoming:
        key = _scope_key(row)
        ident = ids.get((key,row.get('headerKey')))
        if not ident and legacy.get(key):
            ident = legacy[key].pop()
        if ident:
            row['id'] = ident


def _merge_period(db, draft, period, modified, filename, rows):
    previous = db.execute('SELECT data FROM benefit_import_periods WHERE start=? AND end=?',period).fetchone()
    old = json.loads(previous['data']) if previous else []
    incoming = list(rows.values())
    if old:
        _align_reviewed_headers(old,incoming,draft)
    encoded = _json(sorted(incoming, key=lambda row:row['id']))
    if not previous or previous['data'] != encoded:
        try:
            draft = product_profiles._merge_draft(
                {'benefits':_mapped_rows(old,draft),'rivals':[]}, draft,
                {'benefits':_mapped_rows(incoming,draft),'rivals':[]}, {})
        except MergeConflict as exc:
            conflict = exc.details['conflicts'][0]
            raise ValueError(f'{conflict["model"]}「{conflict["field"]}」与已保存的人工修改冲突，请核对草稿和源文件') from exc
    # The last explicit upload wins, even when the user selects an older revision.
    db.execute('INSERT OR REPLACE INTO benefit_import_periods VALUES(?,?,?,?,?)',
               (*period, modified, filename, encoded))
    return draft


def _receive(source, output, size):
    digest = hashlib.sha256()
    while size:
        chunk = source.read(min(size, 1024*1024))
        if not chunk:
            raise ValueError('文件上传不完整，请重新选择文件')
        output.write(chunk)
        digest.update(chunk)
        size -= len(chunk)
    return digest.hexdigest()


def _archive_path(directory, filename, digest, size):
    original = directory / filename
    path = original
    number = 1
    while path.is_symlink() or path.exists():
        if not path.is_symlink() and path.is_file() and path.stat().st_size == size:
            with path.open('rb') as existing:
                if hashlib.file_digest(existing,'sha256').hexdigest() == digest:
                    return path, False
        number += 1
        path = original.with_name(f'{original.stem}（{number}）{original.suffix}')
    return path, True


def _read_periods(db, path, filename, digest, reference):
    key = (digest, filename_period_key(filename))
    db.execute("""CREATE TABLE IF NOT EXISTS benefit_import_files(
        digest TEXT NOT NULL, period_hint TEXT NOT NULL, reference_date TEXT NOT NULL,
        PRIMARY KEY(digest,period_hint))""")
    existing = db.execute('SELECT reference_date FROM benefit_import_files WHERE digest=? AND period_hint=?',key).fetchone()
    if existing:
        reference = date.fromisoformat(existing[0])
    with path.open('rb') as stream:
        try:
            periods = _periods(parse_onepage(stream, filename=filename, reference_date=reference))
        except (BadZipFile, KeyError, ParseError, InvalidFileException) as exc:
            raise ValueError('无法读取工作簿，请检查 Excel 文件是否完整') from exc
    return periods, (*key,reference.isoformat())


def _save(db, path, directory, filename, digest, size, modified_ms, periods, source, actor, revision):
    archived = None
    try:
        with db:
            db.execute('BEGIN IMMEDIATE')
            state = product_profiles.state(db)
            if state['revision'] != revision:
                raise Conflict('车型资料已更新，请重新载入草稿后再导入')
            destination, create = _archive_path(directory, filename, digest, size)
            db.execute("""CREATE TABLE IF NOT EXISTS benefit_import_periods(
                start TEXT NOT NULL, end TEXT NOT NULL, modified INTEGER NOT NULL, filename TEXT NOT NULL,
                data TEXT NOT NULL, PRIMARY KEY(start,end))""")
            draft = state['draft']
            for period, rows in sorted(periods.items()):
                draft = _merge_period(db, draft, period, modified_ms*1_000_000, destination.name, rows)
            db.execute('INSERT OR IGNORE INTO benefit_import_files VALUES(?,?,?)',source)
            saved = product_profiles.save_in_transaction(db,draft,revision,actor)
            if create:
                path.replace(destination)
                archived = destination
    except BaseException:
        if archived is not None:
            archived.unlink(missing_ok=True)
        raise
    return {'state':saved, 'filename':destination.name, 'count':sum(map(len,periods.values()))}


def import_onepage(directory, connect, stream, *, filename, size, modified_ms, actor, revision):
    """Archive a single selected workbook and merge all its periods into one draft revision."""
    if (not isinstance(filename, str) or not filename or filename != filename.strip()
            or not filename.isprintable() or filename.startswith('~$')
            or any(char in filename for char in '<>:"/\\|?*')
            or Path(filename).suffix.lower() not in ('.xlsx','.xlsm')
            or re.fullmatch(r'CON|PRN|AUX|NUL|(?:COM|LPT)[0-9¹²³]', filename.split('.')[0].rstrip(), re.I)):
        raise ValueError('请选择有效的 .xlsx 或 .xlsm 权益一页纸文件')
    if type(size) is not int or size <= 0:
        raise ValueError('文件内容为空或上传不完整')
    if type(revision) is not int or revision < 0:
        raise ValueError('缺少车型资料版本')
    try:
        reference = date.fromtimestamp(modified_ms // 1000)
    except (TypeError, ValueError, OverflowError, OSError) as exc:
        raise ValueError('文件修改日期无效') from exc

    directory = Path(directory)
    try:
        directory.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=directory, prefix='.benefits-') as tmp, closing(connect()) as db:
            path = Path(tmp) / 'upload'
            with path.open('wb') as output:
                digest = _receive(stream, output, size)
            periods, source = _read_periods(db, path, filename, digest, reference)
            return _save(db, path, directory, filename, digest, size, modified_ms, periods, source, actor, revision)
    except OSError as exc:
        raise ValueError('无法保存权益一页纸，请检查 shared/权益 目录的写入权限和可用空间') from exc
