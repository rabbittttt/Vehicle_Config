"""Import shared one-page benefits into the existing versioned profile draft."""
from collections import defaultdict
from contextlib import closing
from datetime import date
import hashlib
import json
import logging
from pathlib import Path
import sqlite3
import threading
from zipfile import BadZipFile

from benefit_onepage import filename_period_key, parse_onepage
from campaign_merge import MergeConflict
import product_profiles


def _json(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(',', ':'))


def _periods(rows):
    periods = defaultdict(dict)
    for row in rows:
        period = row['start'], row['end']
        version = row['version']
        versions = sorted(version) if isinstance(version,list) else [version]
        key = [*period, row['model'], versions, row['category'], row['item']]
        ident = 'onepage-' + hashlib.sha256(_json(key).encode()).hexdigest()
        entry = {**row,'id':ident}
        if ident in periods[period] and periods[period][ident] != entry:
            raise ValueError(f'{row["model"]} 的「{row["item"]}」在同一适用版本和活动期有重复内容')
        periods[period][ident] = entry
    if not periods:
        raise ValueError('未识别到权益明细')
    return periods


def _apply_period(connect, period, modified, filename, rows):
    encoded = _json(sorted(rows.values(),key=lambda row:row['id']))
    with closing(connect()) as db, db:
        db.execute('BEGIN IMMEDIATE')
        db.execute("""CREATE TABLE IF NOT EXISTS benefit_import_periods(
            start TEXT NOT NULL, end TEXT NOT NULL, modified INTEGER NOT NULL, filename TEXT NOT NULL,
            data TEXT NOT NULL, PRIMARY KEY(start,end))""")
        previous = db.execute('SELECT * FROM benefit_import_periods WHERE start=? AND end=?',period).fetchone()
        # Removing a newer revision from the folder must not reinstate an older copy.
        if previous and modified < previous['modified'] and filename != previous['filename']:
            return
        if not previous or previous['data'] != encoded:
            old_rows = json.loads(previous['data']) if previous else []
            state = product_profiles.state(db)
            matches = state['draft'].get('benefitModelMatches', {})

            def matched(source):
                # IDs and the stored snapshot belong to the original Excel names.
                # Apply the same single lookup on both sides of the import diff.
                return [{**row, 'model':matches.get(row['model'], row['model'])} for row in source]

            # Reuse the editor's field-level merge. Import only the source-owned rows.
            try:
                draft = product_profiles._merge_draft(
                    {'benefits':matched(old_rows),'rivals':[]}, state['draft'],
                    {'benefits':matched(rows.values()),'rivals':[]}, {})
            except MergeConflict as exc:
                conflict = exc.details['conflicts'][0]
                raise ValueError(f'{conflict["model"]}「{conflict["field"]}」与已保存的人工修改冲突，请核对草稿和源文件') from exc
            product_profiles.save_in_transaction(db,draft,state['revision'],'权益一页纸自动导入')
        if not previous or (previous['modified'], previous['filename'], previous['data']) != (modified,filename,encoded):
            db.execute('INSERT OR REPLACE INTO benefit_import_periods VALUES(?,?,?,?,?)',
                       (*period,modified,filename,encoded))


def _signature(path):
    stat = path.stat()
    return stat.st_mtime_ns, stat.st_size, stat.st_ctime_ns


def _parse_file(connect, path, signature):
    with path.open('rb') as stream, closing(connect()) as db, db:
        # Hash and parse the same open file without loading its attachments into memory.
        digest = hashlib.file_digest(stream, 'sha256').hexdigest()
        stream.seek(0)
        # A copied file with a yearless period keeps its original reference date.
        key = (digest, filename_period_key(path.name))
        db.execute("""CREATE TABLE IF NOT EXISTS benefit_import_files(
            digest TEXT NOT NULL, period_hint TEXT NOT NULL, reference_date TEXT NOT NULL,
            PRIMARY KEY(digest,period_hint))""")
        existing = db.execute('SELECT reference_date FROM benefit_import_files WHERE digest=? AND period_hint=?',key).fetchone()
        reference = date.fromisoformat(existing[0]) if existing else date.fromtimestamp(signature[0]//10**9)
        result = _periods(parse_onepage(stream,filename=path.name,reference_date=reference))
        if signature != _signature(path):
            raise ValueError('文件正在更新，稍后自动重试')
        if not existing:
            db.execute('INSERT OR IGNORE INTO benefit_import_files VALUES(?,?,?)',(*key,reference.isoformat()))
    return result


class BenefitSync:
    def __init__(self, directory, connect):
        self.directory = Path(directory)
        self.connect = connect
        self.errors = []
        self._lock = threading.Lock()
        self._cached = {}
        self._last = None
        self._stop = threading.Event()
        self._worker = threading.Thread(target=self._run,name='benefit-import',daemon=True)

    def start(self):
        self._worker.start()

    def close(self):
        self._stop.set()
        if self._worker.ident is not None:
            self._worker.join()

    def _run(self):
        while not self._stop.is_set():
            self.scan()
            self._stop.wait(30)

    def scan(self):
        with self._lock:
            errors = []
            try:
                self._scan(errors)
            except (OSError,sqlite3.Error) as exc:
                errors.append('权益自动导入失败：'+str(exc))
            except Exception:
                logging.exception('权益自动导入失败')
                errors.append('权益自动导入失败，请查看服务日志')
            if errors != self.errors and errors:
                logging.warning('权益自动导入：%s','；'.join(errors))
            self.errors = errors
            return list(errors)

    def _scan(self, errors):
        try:
            paths = sorted(self.directory.iterdir())
        except FileNotFoundError:
            paths = []
        paths = [p for p in paths if not p.name.startswith('~$') and '权益一页纸' in p.stem
                 and p.suffix.lower() in ('.xlsx','.xlsm','.xls') and p.is_file()]
        signatures = {p:_signature(p) for p in paths}
        if signatures == self._last and not self.errors:
            return
        self._last = signatures
        self._cached = {p:cached for p,cached in self._cached.items() if p in signatures}
        candidates = defaultdict(list)
        for path,signature in signatures.items():
            try:
                if path.suffix.lower()=='.xls':
                    raise ValueError('请将旧格式 .xls 另存为 .xlsx')
                if path not in self._cached or self._cached[path][0] != signature:
                    self._cached[path] = (signature,_parse_file(self.connect,path,signature))
                for period,rows in self._cached[path][1].items():
                    candidates[period].append((signature[0],path.name,rows))
            except (ValueError, OSError, BadZipFile, KeyError) as exc:
                errors.append(f'{path.name}：{exc}')
            except Exception:
                logging.exception('无法解析权益文件 %s',path.name)
                errors.append(f'{path.name}：无法读取工作簿，请检查文件并查看服务日志')
        for period,files in sorted(candidates.items()):
            modified,filename,rows = max(files,key=lambda candidate:(candidate[0],candidate[1]))
            if any(stamp==modified and other!=rows for stamp,_,other in files):
                errors.append(f'{period[0]} 至 {period[1]} 有多份修改时间相同、内容不同的权益文件')
                continue
            try:
                _apply_period(self.connect, period, modified, filename, rows)
            except ValueError as exc:
                errors.append(f'{filename}：{exc}')
