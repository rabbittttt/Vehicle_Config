"""Versioned benefits, competitor models and marketing events."""
from contextlib import closing
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from functools import lru_cache
import json
import re
from openpyxl import load_workbook

from benefit_onepage import header_key, legacy_scope
from catalog import Conflict, now
from order_source import Report, report_snapshot
from campaign_merge import MergeConflict

EMPTY = {'benefits': [], 'rivals': []}
BENEFIT_CATEGORIES = ('明补', '暗补', '其他权益')
_OLD_CATEGORIES = {
    '选配金':'明补', '定向选配优惠':'明补', '尾款减免':'明补', 'ADS标准补贴':'明补',
    '随车礼包':'明补', '积分赠送':'明补', '未提车补贴':'暗补', '现车优惠':'暗补',
    '交付激励':'暗补', '展车优惠':'暗补', '增换购补贴':'暗补', '精英大客户':'暗补',
}
LOCK_WORKBOOK = '鸿蒙智行锁单选配比例分析.xlsx'
FIELDS = {
    'benefits': ('model', 'version', 'start', 'end', 'details'),
    'rivals': ('name', 'version', 'price'),
    'events': ('time', 'name', 'models'),
}
PROFILE_TITLES = {'benefits':'购车权益', 'events':'营销事件', 'rivals':'竞品车型'}
EVENT_LABELS = {'time':'事件时间', 'name':'事件名称', 'models':'相关车型'}
ALL_VEHICLES = '鸿蒙智行'
VEHICLE_BRANDS = ('问界','智界','享界','尊界','尚界')
EVENT_SCOPES = (ALL_VEHICLES, *VEHICLE_BRANDS)

MODEL_YEAR = re.compile(r'(?<![0-9])(?:19|20)[0-9]{2}\s*年?\s*款(?![0-9])')
BRAND = re.compile(r'^(' + '|'.join(VEHICLE_BRANDS) + r')\s*(.*)$')
MODEL_CODE = re.compile(
    r'(?:全新|焕新|新)?\s*([a-z]+[0-9]+[a-z]*|rx)'
    r'(?:\s*(?:ultimate|ultra|max\+?|pro\+?|plus|grand\s+design|典藏大观|盲订|小订|首销|汇总))*',
    re.IGNORECASE | re.ASCII,
)


@lru_cache(maxsize=2)
def _lock_versions(path, file_identity):
    """Index the 版本 / 数量 blocks once per workbook revision, keeping model years separate."""
    catalog = {}
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        for sheet in book.worksheets:
            if not sheet.title.endswith('by月') or ' ' not in sheet.title:
                continue
            rows = sheet.iter_rows(max_col=3, values_only=True)
            if next(rows, ()) != ('指标', '统计类型', '分类'):
                continue
            versions = catalog.setdefault(''.join(sheet.title[:-3].split()).casefold(), {})
            section = statistic = None
            for metric, kind, category in rows:
                if metric is not None:
                    section = metric
                if kind is not None:
                    statistic = kind
                if section == '版本' and statistic == '数量' and category is not None:
                    version = str(category).strip()
                    if version:
                        versions[version] = None
    finally:
        book.close()
    return {key:tuple(versions) for key,versions in catalog.items()}


@lru_cache(maxsize=2)
def _report_versions(ref):
    # The published dictionary includes versions without orders.
    catalog = {}
    with report_snapshot([ref]) as (db, current):
        for identity, name, label in db.execute("""
            SELECT s.subject_key, s.name, i.label FROM op2_series s JOIN op2_mix_item i USING(series_id)
            WHERE s.report_id=? AND s.grain='month' AND s.scope IN ('generation','combined','model')
              AND i.role='option' AND i.dimension='版本'
            ORDER BY s.sort_no,s.series_id,i.item_no
        """, (ref.report_id,)):
            if label.strip():
                versions = catalog.setdefault(''.join(name.split()).casefold(), {})
                versions[label.strip()] = None
                if identity.startswith(('gen:', 'model:')):
                    original = identity.split(':', 1)[1]
                    catalog.setdefault(''.join(original.split()).casefold(), versions)
    return {key: tuple(versions) for key, versions in catalog.items()}


def benefit_version_catalog(path):
    if isinstance(path, Report):
        return _report_versions(path)
    stat = path.stat()
    return _lock_versions(path, (stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns))


def benefit_versions(path, model):
    return benefit_version_catalog(path).get(''.join(model.split()).casefold(), ())


def series_members(value):
    """Only rival associations use series. Preserve unfamiliar model designations."""
    original = ' '.join(value.split())
    label = ' '.join(MODEL_YEAR.sub(' ', original).split()) or original
    match = BRAND.fullmatch(label)
    if not match:
        return (label,)
    brand, parts = match.groups()
    codes = []
    for part in re.split(r'\s*[&＆]\s*', parts):
        match = MODEL_CODE.fullmatch(part.removeprefix(brand).strip())
        if not match:
            return (label,)
        code = match[1].upper()
        if brand == '问界' and code in ('M9U', 'M9ULTIMATE', 'M9ULTRA'):
            code = 'M9'
        if code not in codes:
            codes.append(code)
    return tuple(f'{brand} {code}' for code in codes)


def normalize_benefit_category(row):
    category = row.get('category')
    if isinstance(category, str) and category in _OLD_CATEGORIES:
        return {**row, 'category': _OLD_CATEGORIES[category], 'item':row.get('item') or category}
    return row


def series_profiles(data):
    return {**data, 'benefits':[normalize_benefit_category(row) for row in data['benefits']], 'rivals': [
        {**row, 'models': list(dict.fromkeys(series for name in row['models'] for series in series_members(name)))}
        for row in data['rivals']
    ]}


def manual_series_name(name):
    if (not isinstance(name, str) or not name.strip() or len(name) > 256
            or re.search(r'[\x00-\x1f\x7f、]', name)):
        raise ValueError('请填写有效的车系名称')
    members = series_members(name)
    if len(members) != 1:
        raise ValueError('请分别新增每个车系')
    if len(members[0]) > 256:
        raise ValueError('车系名称不能超过 256 字')
    return members[0]


def benefit_targets(value):
    """Single-target decisions in existing revisions are strings."""
    if isinstance(value, list):
        return tuple(value)
    return (value,) if value else ()


def version_choices(data):
    return {(model,source):targets for model,choices in data.get('benefitVersionMatches',{}).items()
            for source,targets in choices.items()}


def _validate_version_choices(matches):
    if not isinstance(matches, dict) or len(matches)>10000:
        raise ValueError('权益版本匹配格式无效')
    count = 0
    for model, choices in matches.items():
        if not isinstance(choices, dict) or not choices:
            raise ValueError('权益版本匹配格式无效')
        count += len(choices)
        if count>10000:
            raise ValueError('权益版本匹配超过 10000 条')
        for source,value in choices.items():
            _validate_version_selection(model, value, source)


def _validate_version_selection(model, value, source=None, *, allow_all=False):
    targets = benefit_targets(value)
    names = [model,*targets]
    if source is not None:
        names.append(source)
    if ((not targets and not (allow_all and value=='')) or (isinstance(value,list) and len(targets)<2)
            or any(not isinstance(s,str) or not s or len(s)>256 or s.strip()!=s
                   or re.search(r'[\x00-\x1f\x7f]',s) for s in names)
            or len(set(targets))!=len(targets) or len('\n'.join(targets))>32767):
        raise ValueError('权益版本匹配名称无效或重复')


def event_targets(models, display_names=None):
    """Store the selected scopes, never a snapshot of their current descendants."""
    if ALL_VEHICLES in models:
        return [ALL_VEHICLES]
    brands = set(models).intersection(VEHICLE_BRANDS)
    if not brands:
        return models
    display_names = display_names or {}
    def covered(name):
        display = display_names.get(name, name)
        return next((b for b in VEHICLE_BRANDS if b in display), None) in brands
    return [m for m in models if m in brands or not covered(m)]


def event_time(value):
    # Keep date-only events distinct from events scheduled for midnight.
    parts = re.fullmatch(r'(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::00)?)?', value)
    if parts:
        try:
            stamp = datetime(*map(int, parts.groups('0')))
            return stamp.isoformat(' ', timespec='minutes') if parts[4] else stamp.date().isoformat()
        except ValueError:
            pass
    raise ValueError('事件时间请填写有效的日期或日期和时分')


def _headers(value):
    if not isinstance(value,str) or len(value)>4800 or not value.startswith('["'):
        raise ValueError('权益表头无效')
    try:
        parts = json.loads(value)
    except (ValueError, RecursionError):
        raise ValueError('权益表头无效') from None
    if (not isinstance(parts,list) or len(parts)!=3 or not parts[0] or
            any(not isinstance(p,str) or len(p)>256 or p.strip()!=p or re.search(r'[\x00-\x1f\x7f]',p)
                for p in parts) or json.dumps(parts,ensure_ascii=False,separators=(',',':'))!=value):
        raise ValueError('权益表头无效')
    return parts


def _validate_matches(matches):
    if not isinstance(matches,dict) or len(matches)>10000:
        raise ValueError('权益匹配格式无效')
    count = 0
    for key, decisions in matches.items():
        _headers(key)
        if not isinstance(decisions,dict) or not decisions:
            raise ValueError('请选择权益适用代际')
        count += len(decisions)
        if count>10000 or len({''.join(name.split()).casefold() for name in decisions if isinstance(name,str)})!=len(decisions):
            raise ValueError('权益匹配目标重复或超过上限')
        for name,value in decisions.items():
            _validate_version_selection(name, value, allow_all=True)


def _match_label(choices):
    return [' · '.join([name,'、'.join(benefit_targets(value)) or '全部版本'])
            for name,value in choices.items()] if choices else None


_UNSAFE_EXCEL = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]')


def excel_text(value):
    """Keep line breaks and tabs; strip characters XML cannot store."""
    return _UNSAFE_EXCEL.sub('', value)


def _clean_row(row, fields):
    if not isinstance(row, dict):
        return row
    cleaned = dict(row)
    for field in fields:
        value = row.get(field)
        if isinstance(value, str) and _UNSAFE_EXCEL.search(value):
            cleaned[field] = excel_text(value).strip()
    return cleaned


def validate(data):
    if (not isinstance(data, dict) or not EMPTY.keys() <= data.keys()
            or data.keys() - FIELDS.keys() - {'rivalSeries','benefitModelMatches','benefitVersionMatches','benefitMatches'}):
        raise ValueError('车型资料格式无效')
    if 'benefitMatches' in data:
        _validate_matches(data['benefitMatches'])
    if 'benefitVersionMatches' in data:
        _validate_version_choices(data['benefitVersionMatches'])
    if 'benefitModelMatches' in data:
        matches = data['benefitModelMatches']
        if not isinstance(matches, dict) or len(matches) > 10000:
            raise ValueError('权益车型匹配格式无效或超过 10000 条')
        for source, value in matches.items():
            targets = benefit_targets(value)
            if not targets or (isinstance(value, list) and len(targets) < 2):
                raise ValueError('权益车型匹配目标无效')
            if any(not isinstance(name, str) or not name or len(name) > 256 or name != name.strip()
                   or re.search(r'[\x00-\x1f\x7f]', name) for name in (source, *targets)):
                raise ValueError('权益车型匹配名称无效')
            if len({''.join(name.split()).casefold() for name in targets}) != len(targets):
                raise ValueError('权益车型匹配目标重复')
    if 'rivalSeries' in data:
        names = data['rivalSeries']
        if not isinstance(names, list) or len(names) > 10000:
            raise ValueError('车系列表无效或超过 10000 条')
        normalized = [manual_series_name(name) for name in names]
        if len({name.casefold() for name in normalized}) != len(names):
            raise ValueError('车系列表有重复名称')
        data = {**data, 'rivalSeries': normalized}
    data = dict(data)
    for table, fields in FIELDS.items():
        rows = data.get(table, [])
        if not isinstance(rows, list) or len(rows) > 10000:
            raise ValueError('车型资料条数无效')
        if table in ('benefits','rivals'):
            cleanable = ('details','item','name') if table=='benefits' else ('name',)
            data[table] = rows = [_clean_row(row, cleanable) for row in rows]
        ids, names = set(), set()
        for row in rows:
            if not isinstance(row, dict):
                raise ValueError('资料字段不完整')
            keys = {'id', *fields}
            if table == 'rivals':
                keys.add('models')
            elif table == 'benefits':
                row = normalize_benefit_category(row)
                keys.update(row.keys() & {'name','category','item','sourceVersion','baseModel','headerKey'})
                if 'headerKey' in row:
                    _headers(row['headerKey'])
                if 'sourceId' in row or 'sourceModel' in row:
                    keys.update(('sourceId','sourceModel'))
            if row.keys() != keys:
                raise ValueError('资料字段不完整')
            for field in keys - {'models'}:
                value = row[field]
                if field == 'headerKey':
                    continue
                if table == 'benefits' and field == 'version' and isinstance(value, list):
                    if (len(value) < 2 or any(not isinstance(v, str) or not v or v != v.strip()
                                             or len(v) > 256 or _UNSAFE_EXCEL.search(v) for v in value)
                            or len(value) != len(set(value))
                            or len('\n'.join(value)) > 32767):
                        raise ValueError('适用版本无效或重复')
                    continue
                if (not isinstance(value, str) or len(value) > (4000 if field == 'details' else 256)
                        or value != value.strip() or _UNSAFE_EXCEL.search(value)):
                    raise ValueError('资料字段内容无效')
            if not row['id'] or row['id'] in ids:
                raise ValueError('记录编号不能为空或重复')
            ids.add(row['id'])
            if table == 'events':
                if not row['name'] or re.search(r'[\x00-\x1f\x7f]', row['name']):
                    raise ValueError('请填写有效的事件名称')
                if event_time(row['time']) != row['time']:
                    raise ValueError('事件时间格式无效')
                key = (row['time'], row['name'].casefold())
                if key in names:
                    raise ValueError('同一时间已有同名营销事件，请编辑已有事件的相关车型')
                names.add(key)
                models = row['models']
                if (not isinstance(models, list) or not models or
                        any(not isinstance(m, str) or not m or m != m.strip() or len(m) > 256
                            or re.search(r'[\x00-\x1f\x7f]', m) for m in models)
                        or len(models) != len({''.join(m.split()).casefold() for m in models})
                        or len('、'.join(models)) > 32767):
                    raise ValueError('请选择有效的相关车型，不能重复或超出 Excel 单元格限制')
            elif table == 'benefits':
                if 'sourceId' in row and (not row['sourceId'] or not row['sourceModel']):
                    raise ValueError('权益来源编号和车型不能为空')
                if row.get('baseModel')=='' or (row.get('sourceVersion')=='' and not row.get('headerKey')):
                    raise ValueError('权益原始代际或版本不能为空')
                if row.get('category') and row['category'] not in BENEFIT_CATEGORIES:
                    raise ValueError('权益分类不在可选范围内')
                if not (row['details'] or row.get('name')):
                    raise ValueError('请填写权益内容')
                if not row['model'] or not row['start']:
                    raise ValueError('请选择适用车型和生效日期')
                for field in ('start', 'end'):
                    if row[field] and date.fromisoformat(row[field]).isoformat() != row[field]:
                        raise ValueError('日期格式无效')
                if row['end'] and row['start'] > row['end']:
                    raise ValueError('结束日期不能早于生效日期')
            else:
                if not row['name']:
                    raise ValueError('请填写竞品名称')
                key = (row['name'].casefold(), row['version'].casefold())
                if key in names:
                    raise ValueError('该竞品车型和版本已存在，请直接关联')
                names.add(key)
                models = row['models']
                if not isinstance(models, list) or any(not isinstance(m, str) or not m or m != m.strip() or len(m) > 256 or _UNSAFE_EXCEL.search(m) for m in models) or len(models) != len(set(models)):
                    raise ValueError('关联车型无效或重复')
                if row['price']:
                    try:
                        price = Decimal(row['price'])
                    except InvalidOperation:
                        raise ValueError('指导价须为非负数字') from None
                    if not price.is_finite() or price < 0:
                        raise ValueError('指导价须为非负数字')
    result = {**data, 'benefits':[normalize_benefit_category(row) for row in data['benefits']]}
    if 'events' in data:
        result['events'] = [dict(row, models=event_targets(row['models'])) for row in data['events']]
    return result


def _legacy_benefit_origins(db, draft):
    """Only an original import ID can disambiguate older renamed benefits."""
    matches = draft.get('benefitModelMatches', {})
    targets = {name for source, value in matches.items() for name in benefit_targets(value) if name != source}
    if not targets:
        return {}
    candidates = {r['id']:r['model'] for r in draft['benefits'] if 'sourceModel' not in r
                  and r['id'].startswith('onepage-') and r['model'] in targets}
    if not candidates or not db.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='benefit_import_periods'").fetchone():
        return {}
    origins = {}
    for snapshot in db.execute('SELECT data FROM benefit_import_periods'):
        for raw in json.loads(snapshot['data']):
            model = candidates.pop(raw['id'], None)
            if model and raw['model'] != model and model in benefit_targets(matches.get(raw['model'])):
                origins[raw['id']] = raw['model']
        if not candidates:
            break
    return origins


def state(db):
    rows = db.execute("""SELECT id,kind,data FROM profile_versions WHERE id IN
        (SELECT MAX(id) FROM profile_versions UNION SELECT MAX(id) FROM profile_versions WHERE kind='发布')
        ORDER BY id DESC""").fetchall()
    versions = [(row['kind'], series_profiles(json.loads(row['data']))) for row in rows]
    result = {'benefitCategories': BENEFIT_CATEGORIES, 'revision': rows[0]['id'] if rows else 0, 'draft': versions[0][1] if versions else EMPTY,
              'published': next((data for kind, data in versions if kind == '发布'), EMPTY),
              'publishedRevision': next((row['id'] for row in rows if row['kind'] == '发布'), 0)}
    origins = _legacy_benefit_origins(db, result['draft'])
    if origins:
        result['benefitOrigins'] = origins
    scopes = {r['id']:scope for r in result['draft']['benefits']
              if (scope := legacy_scope(r,origins.get(r['id'])))}
    if scopes:
        result['benefitScopes'] = scopes
    headers = {r['id']:key for r in result['draft']['benefits']
               if 'headerKey' not in r and (key := header_key(r,origins.get(r['id'])))}
    if headers:
        result['benefitHeaders'] = headers
    return result


def read(connect):
    with closing(connect()) as db:
        return state(db)


def history_changes(connect, ident):
    with closing(connect()) as db:
        current = db.execute('SELECT kind,data FROM profile_versions WHERE id=?', (ident,)).fetchone()
        if not current:
            raise ValueError('车型资料记录不存在')
        previous = db.execute("""SELECT data FROM profile_versions WHERE id<?
            AND (? != '发布' OR kind='发布') ORDER BY id DESC LIMIT 1""", (ident, current['kind'])).fetchone()
    before = json.loads(previous['data']) if previous else EMPTY
    after = json.loads(current['data'])
    old_joint, new_joint = before.get('benefitMatches',{}), after.get('benefitMatches',{})
    for key in sorted(old_joint.keys() | new_joint.keys()):
        left, right = old_joint.get(key), new_joint.get(key)
        if left != right:
            action = '新增' if left is None else '移除' if right is None else '修改'
            yield ['购车权益', ' · '.join(filter(None,_headers(key))), action, '权益匹配',
                   _match_label(left), _match_label(right)]
    old_matches = before.get('benefitModelMatches', {})
    new_matches = after.get('benefitModelMatches', {})
    for source in sorted(old_matches.keys() | new_matches.keys()):
        left, right = old_matches.get(source), new_matches.get(source)
        if left != right:
            action = '新增' if left is None else '移除' if right is None else '修改'
            yield ['购车权益', source, action, '车型匹配', left, right]
    old_versions, new_versions = version_choices(before), version_choices(after)
    for key in sorted(old_versions.keys() | new_versions.keys()):
        left, right = old_versions.get(key), new_versions.get(key)
        if left != right:
            action = '新增' if left is None else '移除' if right is None else '修改'
            yield ['购车权益', ' · '.join(key), action, '版本匹配', left, right]
    old_series = set(before.get('rivalSeries', []))
    new_series = set(after.get('rivalSeries', []))
    for series in sorted(new_series - old_series):
        yield ['竞品车型', series, '新增', '车系', None, series]
    for series in sorted(old_series - new_series):
        yield ['竞品车型', series, '移除', '车系', series, None]
    labels = {'model':'适用车型','version':'适用版本','start':'生效日期','end':'结束日期','details':'权益内容','category':'权益分类','item':'权益项目',
              'name':'名称','models':'关联车型','price':'指导价'}
    for table, title in PROFILE_TITLES.items():
        old = {r['id']:r for r in before.get(table, [])}
        new = {r['id']:r for r in after.get(table, [])}
        if table == 'benefits':
            old = {key:normalize_benefit_category(row) for key,row in old.items()}
            new = {key:normalize_benefit_category(row) for key,row in new.items()}
        for key in dict.fromkeys([*new,*old]):
            a, b = old.get(key, {}), new.get(key, {})
            if a == b:
                continue
            row = b or a
            item = (row['model'] + ' · ' + (row['details'] or row.get('name',''))) if table == 'benefits' else row['name']
            action = '新增' if not a else '移除' if not b else '修改'
            fields = EVENT_LABELS if table == 'events' else labels
            for field in fields:
                left, right = a.get(field), b.get(field)
                if field == 'version' and table == 'benefits':
                    left = (left or '全部版本') if a else None
                    right = (right or '全部版本') if b else None
                if left != right and (left or right):
                    label = '版本' if field == 'version' and table == 'rivals' else fields[field]
                    yield [title, item, action, label, left, right]


def _check_split_edits(base, current, local, original, latest, edited):
    # A changed set of targets creates/removes rows. Combining the row IDs alone
    # could retain a discarded target, or silently duplicate an independently split row.
    sources = {name for matches in (original, latest, edited) for name, value in matches.items()
               if isinstance(value, list) and not (original.get(name) == latest.get(name) == edited.get(name))}
    if not sources:
        return
    # The original row may predate sourceModel on the side that did not split it.
    origins = {r['sourceId']:r['sourceModel'] for data in (base, current, local)
               for r in data['benefits'] if 'sourceId' in r}

    def groups(data, matches):
        rows = {name:{} for name in sources}
        for row in data['benefits']:
            source = row.get('sourceModel') or origins.get(row['id'], row['model'])
            if source in rows:
                rows[source][row['id']] = row
        return {name:(matches.get(name), rows[name]) for name in sources}

    before, remote, mine = groups(base, original), groups(current, latest), groups(local, edited)
    for source in sources:
        if remote[source] != before[source] and mine[source] != before[source] and mine[source] != remote[source]:
            raise Conflict(f'「{source}」的权益或车型匹配已被其他人修改，请重新载入草稿后核对')


def _merge_draft(base, current, local, resolutions):
    if not isinstance(resolutions, dict):
        raise ValueError('冲突处理选择无效')
    conflicts = []
    labels = {'model':'适用车型','version':'适用版本','category':'权益分类','item':'权益项目','details':'权益内容',
              'sourceId':'权益来源编号','sourceModel':'权益原名','sourceVersion':'权益原版本','baseModel':'表头代际名',
              'name':'名称','start':'生效日期','end':'结束日期','models':'关联车型','price':'指导价'}

    def choose(field, before, remote, mine):
        key = json.dumps([table, ident, field], ensure_ascii=False)
        if mine == before or mine == remote:
            return remote
        if remote == before and key not in resolutions:
            return mine
        choice = resolutions.get(key)
        if isinstance(choice, dict) and 'current' in choice and choice['current'] == remote:
            if choice.get('choice') == 'mine':
                return mine
            if choice.get('choice') == 'theirs':
                return remote
        conflicts.append(dict(id=key, profileTable=table, sheet=title, model=row.get('model') or row.get('name'),
                              secondary=(row.get('details') or row.get('name')) if table=='benefits' else '',
                              field=(EVENT_LABELS if table=='events' else labels).get(field,field),
                              base=before, current=remote, local=mine))
        return remote

    result = dict(current)
    model_choices = {}
    if 'benefitMatches' in local:
        original, latest, edited = (item.get('benefitMatches',{}) for item in (base,current,local))
        merged = latest.copy()
        # Compare the choices and all of their copies together. Two editors can
        # choose the same split but generate different IDs for the extra targets.
        def indexed(data):
            rows = {}
            for row in data['benefits']:
                key = header_key(row)
                if key:
                    rows.setdefault(key,{})[row['id']] = row
            return rows
        base_rows, current_rows, local_rows = map(indexed,(base,current,local))
        for key in original.keys() | edited.keys() | latest.keys():
            if original.get(key) == latest.get(key) == edited.get(key):
                continue
            before = original.get(key),base_rows.get(key)
            remote = latest.get(key),current_rows.get(key)
            mine = edited.get(key),local_rows.get(key)
            if mine == before:
                continue
            if remote != before and mine != remote:
                raise Conflict(f'「{" · ".join(_headers(key))}」的权益或匹配已修改，请重新载入草稿后核对')
            if key in edited:
                merged[key] = edited[key]
            else:
                merged.pop(key,None)
        result['benefitMatches'] = merged
    if 'benefitVersionMatches' in local:
        original, latest, edited = map(version_choices,(base,current,local))
        merged = latest.copy()
        for key in original.keys() | edited.keys():
            before, remote, mine = original.get(key), latest.get(key), edited.get(key)
            if before == mine:
                continue
            if remote not in (before,mine):
                raise Conflict(f'「{key[0]} · {key[1]}」的权益版本匹配已修改，请重新载入草稿后核对')
            if mine is None:
                merged.pop(key,None)
            else:
                merged[key] = mine
        result['benefitVersionMatches'] = {}
        for (model,source),targets in merged.items():
            result['benefitVersionMatches'].setdefault(model,{})[source] = targets
    if 'benefitModelMatches' in local:
        original, latest, edited = (data.get('benefitModelMatches', {}) for data in (base,current,local))
        _check_split_edits(base, current, local, original, latest, edited)
        merged = latest.copy()
        table, title = 'benefits', '购车权益'
        for ident in sorted(original.keys() | edited.keys()):
            before, remote, mine = original.get(ident), latest.get(ident), edited.get(ident)
            if before == mine:
                continue
            row = {'model':ident}
            selected = choose('车型匹配', before, remote, mine)
            if selected is None:
                merged.pop(ident, None)
            else:
                merged[ident] = selected
                # Resolve a concurrent choice once for all lines of the same model.
                if remote and mine and remote != mine and remote != before:
                    model_choices[before or ident, remote, mine] = selected
        result['benefitModelMatches'] = merged
    for table, title in PROFILE_TITLES.items():
        if table not in local:
            continue  # Older clients and benefits-only imports do not edit events.
        original, latest, edited = ({r['id']:r for r in data.get(table, [])} for data in (base,current,local))
        merged = latest.copy()
        for ident in dict.fromkeys([*original,*edited]):
            before, remote, mine = original.get(ident), latest.get(ident), edited.get(ident)
            if table == 'benefits' and model_choices and before and remote and mine:
                selected = model_choices.get((before['model'], remote['model'], mine['model']))
                if selected:
                    merged[ident] = remote = {**remote, 'model':selected}
                    mine = {**mine, 'model':selected}
            if before == mine:
                continue
            row = before or mine
            if before is None or remote is None or mine is None:
                value = choose('整条记录',before,remote,mine)
            else:
                value = remote.copy()
                for field in dict.fromkeys([*before,*mine]):
                    if before.get(field) != mine.get(field):
                        selected = choose(field,before.get(field),remote.get(field),mine.get(field))
                        if selected is None:
                            value.pop(field,None)
                        else:
                            value[field] = selected
                if table=='benefits' and value['end'] and value['start'] > value['end']:
                    dates = lambda record: [record['start'],record['end']]
                    value['start'], value['end'] = choose('有效期',dates(before),dates(remote),dates(mine))
            if value is None:
                merged.pop(ident,None)
            else:
                merged[ident] = value
        result[table] = list(merged.values())
    if conflicts:
        raise MergeConflict('请选择冲突字段要保留的值', conflicts=conflicts)
    if 'rivalSeries' in local:
        original = set(base.get('rivalSeries', []))
        local_names = set(local['rivalSeries'])
        result['rivalSeries'] = list(dict.fromkeys([
            *(n for n in current.get('rivalSeries', []) if n not in original or n in local_names),
            *(n for n in local['rivalSeries'] if n not in original)]))
    return validate(result)


def publish_other_profiles(connect, data, revision, actor):
    """Publish events and rivals without accepting any benefit data from the editor."""
    if (type(revision) is not int or revision < 0 or not isinstance(data, dict)
            or data.keys() != {'events', 'rivals', 'rivalSeries'}):
        raise ValueError('请核对营销事件、竞品车型及草稿版本')
    other = series_profiles(validate({**data, 'benefits':[]}))
    del other['benefits']
    for key in ('events', 'rivalSeries'):
        if not other[key]:
            del other[key]

    def snapshot(source):
        return {**other, **{key:source[key] for key in ('benefits','benefitModelMatches','benefitVersionMatches','benefitMatches')
                            if key in source}}

    with closing(connect()) as db, db:
        db.execute('BEGIN IMMEDIATE')
        current = state(db)
        if current['revision'] != revision:
            raise Conflict('车型资料已被其他人修改，请重新载入草稿后核对')
        published = snapshot(current['published'])
        if published == current['published']:
            return current
        draft = snapshot(current['draft'])
        # Readers use the latest 发布 as the public snapshot and the latest row as
        # the editable revision. Write both atomically when their benefits differ.
        rows = [('发布', published)]
        if draft != published:
            rows.append(('保留草稿', draft))
        stamp = now()
        db.executemany('INSERT INTO profile_versions(kind,actor,time,data) VALUES(?,?,?,?)',
                       [(kind,actor,stamp,json.dumps(item,ensure_ascii=False)) for kind,item in rows])
        return state(db)


def save(connect, data, revision, actor, publish, *, resolutions=None, can_clear_benefits=False):
    with closing(connect()) as db, db:
        db.execute('BEGIN IMMEDIATE')
        return save_in_transaction(db,data,revision,actor,publish,resolutions=resolutions,
                                   can_clear_benefits=can_clear_benefits)


def save_in_transaction(db, data, revision, actor, publish=False, *, resolutions=None, can_clear_benefits=False):
    data = series_profiles(validate(data))
    current = state(db)
    if current['revision'] != revision:
        if publish or resolutions is None:
            raise Conflict('车型资料已被其他人修改，请重新载入草稿后核对')
        entry = db.execute('SELECT data FROM profile_versions WHERE id=?', (revision,)).fetchone()
        if revision != 0 and not entry:
            raise Conflict('原车型资料版本不存在，请重新载入草稿后核对')
        base = series_profiles(json.loads(entry['data'])) if entry else EMPTY
        # An older editor omitting matches did not change its own baseline.
        data.setdefault('benefitModelMatches', base.get('benefitModelMatches', {}))
        data = _merge_draft(base,current['draft'],data,resolutions)
    # Check the final merged snapshot under the write lock, including combined
    # schedule/profile saves and publication of a previously cleared draft.
    if not can_clear_benefits and not data['benefits'] and (
            current['draft']['benefits'] or (publish and current['published']['benefits'])):
        raise PermissionError('仅工作台管理员可清空购车权益或发布清空结果')
    # Keep decisions unknown to older editors, but allow explicit removal.
    for field in ('rivalSeries','benefitModelMatches','benefitVersionMatches','benefitMatches','events'):
        if field not in data and current['draft'].get(field):
            data[field] = current['draft'][field]
        elif field in data and not data[field]:
            del data[field]
    # Older editors do not send fields introduced after their view loaded.
    previous = {r['id']:{k:r[k] for k in ('category','item','sourceId','sourceModel','sourceVersion','baseModel','headerKey') if k in r}
                for r in current['draft']['benefits']}
    # A former version consisting solely of a generation has been consumed by model review.
    for row in data['benefits']:
        scope = current.get('benefitScopes',{}).get(row['id'])
        if scope and not scope['version'] and row.get('sourceModel') == scope['model'] and row.get('baseModel'):
            previous[row['id']].pop('sourceVersion',None)
    data = {**data, 'benefits':[{**previous.get(r['id'],{}),**r} for r in data['benefits']]}
    if data != current['draft'] or (publish and data != current['published']):
        db.execute('INSERT INTO profile_versions(kind,actor,time,data) VALUES(?,?,?,?)',
                   ('发布' if publish else '保存草稿', actor, now(), json.dumps(data, ensure_ascii=False)))
    return state(db)
