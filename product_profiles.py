"""Versioned product benefits and reusable competitor models."""
from contextlib import closing
from datetime import date
from decimal import Decimal, InvalidOperation
import json

from catalog import Conflict, now

EMPTY = {'benefits': [], 'rivals': []}
FIELDS = {
    'benefits': ('model', 'version', 'start', 'end', 'details'),
    'rivals': ('name', 'version', 'price'),
}


def validate(data):
    if not isinstance(data, dict) or data.keys() != FIELDS.keys():
        raise ValueError('车型资料格式无效')
    for table, fields in FIELDS.items():
        rows = data[table]
        if not isinstance(rows, list) or len(rows) > 10000:
            raise ValueError('车型资料条数无效')
        ids, names = set(), set()
        for row in rows:
            if not isinstance(row, dict):
                raise ValueError('资料字段不完整')
            keys = {'id', *fields}
            if table == 'rivals':
                keys.add('models')
            elif 'name' in row:
                keys.add('name')  # Older benefit snapshots may contain a title.
            if row.keys() != keys:
                raise ValueError('资料字段不完整')
            for field in keys - {'models'}:
                value = row[field]
                if not isinstance(value, str) or len(value) > (4000 if field == 'details' else 256) or value != value.strip():
                    raise ValueError('资料字段内容无效')
            if not row['id'] or row['id'] in ids:
                raise ValueError('记录编号不能为空或重复')
            ids.add(row['id'])
            if table == 'benefits':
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
                if not isinstance(models, list) or any(not isinstance(m, str) or not m or m != m.strip() or len(m) > 256 for m in models) or len(models) != len(set(models)):
                    raise ValueError('关联车型无效或重复')
                if row['price']:
                    try:
                        price = Decimal(row['price'])
                    except InvalidOperation:
                        raise ValueError('指导价须为非负数字') from None
                    if not price.is_finite() or price < 0:
                        raise ValueError('指导价须为非负数字')


def state(db):
    rows = db.execute("""SELECT id,kind,data FROM profile_versions WHERE id IN
        (SELECT MAX(id) FROM profile_versions UNION SELECT MAX(id) FROM profile_versions WHERE kind='发布')
        ORDER BY id DESC""").fetchall()
    return {'revision': rows[0]['id'] if rows else 0, 'draft': json.loads(rows[0]['data']) if rows else EMPTY,
            'published': next((json.loads(row['data']) for row in rows if row['kind'] == '发布'), EMPTY)}


def read(connect):
    with closing(connect()) as db:
        return state(db)


def save(connect, data, revision, actor, publish):
    validate(data)
    with closing(connect()) as db, db:
        db.execute('BEGIN IMMEDIATE')
        current = state(db)
        if current['revision'] != revision:
            raise Conflict('车型资料已被其他人修改，请重新载入草稿后核对')
        if data != current['draft'] or (publish and data != current['published']):
            db.execute('INSERT INTO profile_versions(kind,actor,time,data) VALUES(?,?,?,?)',
                       ('发布' if publish else '保存草稿', actor, now(), json.dumps(data, ensure_ascii=False)))
        return state(db)
