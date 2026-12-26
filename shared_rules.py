"""Manage the draft and published vehicle configuration rules."""
import json
import math
import re
import reprlib
import sqlite3
import threading
import unicodedata
from datetime import datetime, timezone
from pathlib import Path
from catalog import Conflict, read_history_page, recent_history
from generation_names import generation_display_names
from xlsx_input import UNSAFE_EXCEL

TABLES = {
    'gen_names':['id','source','target'],
    'option_names':['id','source','target'],
    'merge_groups':['id','name','members'],
    'battery_rules':['id','generation','version','sku','capacity'],
    'option_prices':['id','generation','category','name','price','default','versions','match_versions','seat'],
}
FIELDS = TABLES
ARRAY_FIELDS = {'merge_groups':{'members'},'battery_rules':{'generation','version','sku'},'option_prices':{'versions','match_versions'}}
NAME_MAPS = {'gen_names','option_names'}


def empty_rules(): return {key:[] for key in TABLES}
def now(): return datetime.now(timezone.utc).isoformat()
def dump(value): return json.dumps(value,ensure_ascii=False,separators=(',',':'))


def active_snapshot(raw):
    """Read the supported tables without rewriting an archived snapshot."""
    return {table: rows for table, rows in json.loads(raw).items() if table in TABLES}


def _amount_error(value):
    if type(value) not in (int, float):
        return '请填写数字'
    try:
        if not math.isfinite(value):
            return '金额必须是有限数值'
    except OverflowError:
        return '金额超过可处理的数值范围'
    return '金额不能小于 0' if value < 0 else ''


def _price_sample(value):
    if type(value).__module__ != 'builtins':
        sample = '未知类型的值'
    elif type(value) is int and value.bit_length() > 1024:
        sample = f'整数（{value.bit_length()} 个二进制位）'
    else:
        try:
            sample = reprlib.repr(value)
            if len(sample) > 120:
                sample = sample[:117] + '...'
        except (ValueError, OverflowError):
            sample = '过大的原值'
    return f'{sample}（{type(value).__name__}）'


def option_price_error(row):
    price = row['price']
    if isinstance(price, dict):
        detail = '至少需要一条条件价格' if not price else ''
        for condition, amount in price.items():
            if not isinstance(condition, str) or not condition.strip() or len(condition) > 4000:
                detail = f'价格条件 {_price_sample(condition)} 须为 1 至 4000 字符的非空文本'
                break
            reason = _amount_error(amount)
            if reason:
                detail = f'条件「{condition[:100]}」的金额为 {_price_sample(amount)}，{reason}'
                break
    else:
        reason = _amount_error(price)
        detail = f'金额为 {_price_sample(price)}，{reason}' if reason else ''
    if not detail:
        return ''
    location = ' / '.join(row[k][:100] for k in ('generation','category','name')
                          if isinstance(row.get(k),str) and row[k])
    return f'选配金「{location}」：{detail}' if location else detail


def same_price(left, right):
    if isinstance(left, dict) and isinstance(right, dict):
        return list(left.items()) == list(right.items())
    return left == right


def validate(data, *, for_export=False):
    errors=[]
    if not isinstance(data,dict) or set(data)!=set(TABLES):return ['规则表不完整，请刷新页面后重试']
    for table,fields in TABLES.items():
        if not isinstance(data[table],list):return [table+' 必须为列表']
        if len(data[table])>10000:return [table+' 超过 10000 行']
        ids=set();keys=set()
        for number, row in enumerate(data[table], 1):
            if not isinstance(row,dict) or set(row)!=set(fields):return [table+' 字段不完整或包含未知字段']
            for field,value in row.items():
                if field in ARRAY_FIELDS.get(table,set()):
                    if not isinstance(value,list) or any(not isinstance(v,str) or not v.strip() or len(v)>4000 for v in value):return [table+' / '+field+' 必须是非空文本组成的列表']
                    if table != 'battery_rules' and len(value)!=len(set(value)):errors.append(table+' / '+row.get('id','')+' / '+field+' 存在重复成员')
                elif field=='price':
                    error = option_price_error(row)
                    if error:
                        return [error]
                elif field=='default':
                    if not isinstance(value,bool):return ['默认选配必须为布尔值']
                elif not isinstance(value,str) or len(value)>4000:return [table+' / '+field+' 必须是文本']
                # The editor cleans pasted text. Other callers must not persist
                # invisible changes to matching keys or condition names.
                if not for_export:
                    texts = value if isinstance(value, (dict,list)) else [value]
                    if any(isinstance(s,str) and UNSAFE_EXCEL.search(s) for s in texts):
                        return [f'第 {number} 行规则含无效字符，请核对 {table} / {field}']
            ident=row['id']
            if not ident.strip() or ident in ids:errors.append(table+' 编号缺失或重复')
            ids.add(ident)
            required=('source','target') if table in NAME_MAPS else {
                'merge_groups':['name'],'battery_rules':['capacity'],'option_prices':['generation','category','name']}[table]
            for field in required:
                if not row[field].strip():errors.append(table+' / '+ident+' / '+field+' 不能为空')
            if table in NAME_MAPS:key=row['source']
            elif table=='merge_groups':
                key=row['name']
                if not row['members']:errors.append('汇总组 '+row['name']+' 至少选择一个成员')
            elif table=='battery_rules':key=dump([row['generation'],row['version'],row['sku']])
            else:key=dump([row['generation'],row['category'],row['name'],row['versions'],row['match_versions'],row['seat']])
            if key in keys:errors.append(table+' / '+ident+' 存在重复规则')
            keys.add(key)
    owners={};groups={r['name']:r['members'] for r in data['merge_groups']}
    for name,members in groups.items():
        for member in members:
            if member in owners and owners[member]!=name:errors.append(member+' 同时归属 '+owners[member]+' 和 '+name)
            owners[member]=name
    visiting=set();done=set()
    def visit(name):
        if name in visiting:errors.append('汇总组存在循环：'+name);return
        if name in done:return
        visiting.add(name)
        for member in groups[name]:
            if member in groups:visit(member)
        visiting.remove(name);done.add(name)
    for name in groups:visit(name)
    return errors


def diff_rules(before,after):
    changes=[]
    for table in TABLES:
        left={r['id']:r for r in before[table]};right={r['id']:r for r in after[table]}
        for ident in left.keys()|right.keys():
            old, new = left.get(ident), right.get(ident)
            if old != new or (table == 'option_prices' and not same_price(old['price'], new['price'])):
                changes.append({'table':table,'id':ident,'field':'记录','before':old,'after':new})
        if table=='battery_rules' and [r['id'] for r in before[table]]!=[r['id'] for r in after[table]]:
            changes.append({'table':table,'id':'priority','field':'优先级','before':[r['id'] for r in before[table]],'after':[r['id'] for r in after[table]]})
    return changes


def _replace_list_item(values, old_name, new_name):
    changed = False
    updated = []
    seen = set()
    for item in values:
        next_item = new_name if item == old_name else item
        if next_item != item:
            changed = True
        if next_item not in seen:
            updated.append(next_item)
            seen.add(next_item)
    return updated, changed


def rename_model_in_rules(data, old_name, new_name):
    """Replace exact model-name references in rule tables, deduplicating lists."""
    if not old_name or not new_name or old_name == new_name:
        return data, 0
    updated = json.loads(dump(data))
    changed = 0
    for row in updated.get('gen_names', []):
        if row.get('target') == old_name:
            row['target'] = new_name
            changed += 1
    for row in updated.get('merge_groups', []):
        members, hit = _replace_list_item(row.get('members', []), old_name, new_name)
        if hit:
            row['members'] = members
            changed += 1
    for row in updated.get('battery_rules', []):
        generations, hit = _replace_list_item(row.get('generation', []), old_name, new_name)
        if hit:
            row['generation'] = generations
            changed += 1
    for row in updated.get('option_prices', []):
        if row.get('generation') == old_name:
            row['generation'] = new_name
            changed += 1
    return updated, changed


def find_model_in_rules(data, name):
    """Count exact references to a model name across rule tables."""
    if not name:
        return {}
    counts = {
        'gen_names': sum(1 for row in data.get('gen_names', []) if row.get('target') == name or row.get('source') == name),
        'merge_groups': sum(1 for row in data.get('merge_groups', []) if name in row.get('members', []) or row.get('name') == name),
        'battery_rules': sum(1 for row in data.get('battery_rules', []) if name in row.get('generation', [])),
        'option_prices': sum(1 for row in data.get('option_prices', []) if row.get('generation') == name),
    }
    return {k: v for k, v in counts.items() if v}


def generation_key(name):
    """Match the SOP reader's generation identity; keep the published spelling."""
    value = unicodedata.normalize("NFKC", name.strip())
    value = re.sub(r"(20\d{2}款)\s*BETA(?=$|[\s_\-–—]|汇总$)", r"\1", value, flags=re.I)
    value = re.sub(r"[\s_\-–—]*[\(\[\{]\s*BETA\s*[\)\]\}][\s_\-–—]*", " ", value, flags=re.I)
    value = re.sub(r"(^|[\s_\-–—])BETA(?=$|[\s_\-–—])[\s_\-–—]*", " ", value, flags=re.I)
    return " ".join(value.split())


def validate_published_groups(rows):
    """Publication must be readable by SOP, even when repairing an older draft."""
    summaries, owners = {}, {}
    for row in rows:
        name = row['name']
        key = generation_key(name)
        if not key:
            raise ValueError(f'汇总组名称归一后为空：{name}')
        if key in summaries:
            raise ValueError(f'汇总组名称归一后重复：{summaries[key]}、{name}')
        summaries[key] = name
        for member in row['members']:
            key = generation_key(member)
            if not key:
                raise ValueError(f'汇总组 {name} 的成员名称归一后为空：{member}')
            if key in owners:
                raise ValueError(f'汇总组成员归一后重复：{member}（{owners[key]}、{name}）')
            owners[key] = name
    for key, name in summaries.items():
        if key in owners:
            raise ValueError(f'汇总组不能作为成员：{name} 属于 {owners[key]}')


class RuleStore:
    def __init__(self,root,*,readonly=False):
        self.root=Path(root)/'rules'
        if not readonly:
            self.root.mkdir(parents=True,exist_ok=True)
        self.lock=threading.RLock()
        self.path=self.root/'rules.sqlite3'
        if readonly and self.path.is_file():
            self.db=sqlite3.connect(self.path.resolve().as_uri()+'?mode=ro',uri=True,check_same_thread=False,timeout=15)
            return
        self.db=sqlite3.connect(':memory:' if readonly else self.path,check_same_thread=False,timeout=15)
        self.db.execute('PRAGMA synchronous=FULL')
        self.db.executescript("""
            CREATE TABLE IF NOT EXISTS state(id INTEGER PRIMARY KEY, revision INTEGER NOT NULL, data TEXT NOT NULL);
            CREATE TABLE IF NOT EXISTS events(id INTEGER PRIMARY KEY, kind TEXT, actor TEXT, time TEXT, data TEXT, changes TEXT);
        """)
        with self.db:
            self.db.executemany('INSERT OR IGNORE INTO state VALUES(?,0,?)',
                                [(ident, dump(empty_rules())) for ident in (1, 2)])
            # Keep an interrupted file-based publication available in history for review.
            if self.db.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='journal'").fetchone():
                for raw, in self.db.execute('SELECT payload FROM journal'):
                    pending = json.loads(raw)
                    self.db.execute('INSERT INTO events(kind,actor,time,data,changes) VALUES(?,?,?,?,?)',
                                    ('中断的发布', pending['actor'], pending['time'],
                                     dump(pending['data']), dump(pending['changes'])))
                self.db.execute('DELETE FROM journal')

        if readonly:
            self.db.execute('PRAGMA query_only=ON')

    def _state(self,ident):
        revision,raw=self.db.execute('SELECT revision,data FROM state WHERE id=?',(ident,)).fetchone()
        return {'revision':revision,'data':active_snapshot(raw)}
    def published_display_names(self):
        with self.lock:
            raw, = self.db.execute("SELECT json_extract(data, '$.gen_names') FROM state WHERE id=2").fetchone()
            return generation_display_names({row['source']: row['target'] for row in json.loads(raw)})
    def get(self):
        with self.lock:
            return {'draft':self._state(1), 'published':self._state(2), 'history':recent_history(self.db)}

    def history_page(self,page=1,query=''):
        with self.lock:return read_history_page(self.db,page,query)
    def _revision(self,revision,message='规则草稿已被其他人修改，请重新载入草稿'):
        if revision!=self._state(1)['revision']:raise Conflict(message)
    def _validate(self,data):
        errors=validate(data)
        if errors:raise ValueError('\n'.join(errors))
    def _event(self,kind,actor,data,changes):self.db.execute('INSERT INTO events(kind,actor,time,data,changes) VALUES(?,?,?,?,?)',(kind,actor,now(),dump(data),dump(changes)))
    def save(self,data,revision,actor):
        with self.lock:
            self._validate(data)
            with self.db:
                self.db.execute('BEGIN IMMEDIATE');self._revision(revision)
                changes=diff_rules(self._state(1)['data'],data)
                self.db.execute('UPDATE state SET revision=revision+1,data=? WHERE id=1',(dump(data),));self._event('草稿',actor,data,changes)
            return self.get()

    def rename_model_draft(self, old_name, new_name, actor):
        """Update exact model references in the rule draft without auto-publishing."""
        with self.lock:
            with self.db:
                self.db.execute('BEGIN IMMEDIATE')
                before = self._state(1)['data']
                after, changed = rename_model_in_rules(before, old_name, new_name)
                if not changed:
                    return 0
                self._validate(after)
                changes = diff_rules(before, after)
                self.db.execute('UPDATE state SET revision=revision+1,data=? WHERE id=1', (dump(after),))
                self._event('草稿', actor, after, changes)
                return changed

    def model_reference_count(self, name):
        """Total references in rule draft or published snapshot for delete warnings."""
        with self.lock:
            draft_refs = find_model_in_rules(self._state(1)['data'], name)
            pub_refs = find_model_in_rules(self._state(2)['data'], name)
            return sum(max(draft_refs.get(k, 0), pub_refs.get(k, 0)) for k in set(draft_refs) | set(pub_refs))
    def preview(self, data, revision):
        with self.lock:
            self._revision(revision)
            errors = validate(data)
            if not errors:
                try:
                    generation_display_names({row['source']: row['target'] for row in data['gen_names']}, strict=True)
                    validate_published_groups(data['merge_groups'])
                except ValueError as exc:
                    errors.append(str(exc))
            return {'errors': errors, 'changes': [] if errors else diff_rules(self._state(2)['data'], data)}

    def publish(self, data, revision, actor):
        with self.lock:
            with self.db:
                self.db.execute('BEGIN IMMEDIATE')
                preview = self.preview(data, revision)
                if preview['errors']:
                    raise ValueError('\n'.join(preview['errors']))
                if not preview['changes']:
                    raise ValueError('没有需要发布的规则变更')
                self.db.execute('UPDATE state SET revision=revision+1,data=? WHERE id IN (1,2)', (dump(data),))
                self._event('发布', actor, data, preview['changes'])
            return self.get()

    def history(self,ident,*,changes_only=False):
        with self.lock:
            columns = 'changes' if changes_only else 'changes,data'
            row=self.db.execute(f'SELECT {columns} FROM events WHERE id=?',(ident,)).fetchone()
            if not row:raise ValueError('规则版本不存在')
            result={'changes':[item for item in json.loads(row[0]) if item['table'] in TABLES]}
            if not changes_only:
                result['data']=active_snapshot(row[1])
            return result
