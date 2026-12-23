"""Shared history queries for the web editors."""
import sqlite3
from contextlib import closing
from datetime import datetime, timezone

def now(): return datetime.now(timezone.utc).isoformat()
class Conflict(Exception): pass

HISTORY_PAGE_SIZE = 40
EVENT_FIELDS = ('id','kind','actor','time')

def recent_history(db):
    rows=db.execute('SELECT id,kind,actor,time FROM events ORDER BY id DESC LIMIT ?', (HISTORY_PAGE_SIZE,))
    return [dict(zip(EVENT_FIELDS,row)) for row in rows]

def combined_history_page(campaign_path, rules_path, page=1, query=''):
    # An empty read-only installation has no databases to attach yet.
    def source(path):
        return path.resolve().as_uri() + '?mode=ro' if path.is_file() else ':memory:'
    campaigns, rules = source(campaign_path), source(rules_path)
    with closing(sqlite3.connect(campaigns, uri=True, timeout=15)) as db:
        db.execute('ATTACH DATABASE ? AS rules', (rules,))
        if campaigns == ':memory:':
            db.execute('CREATE TABLE events(id,kind,actor,time)')
            db.execute('CREATE TABLE profile_versions(id,kind,actor,time)')
        if rules == ':memory:':
            db.execute('CREATE TABLE rules.events(id,kind,actor,time)')
        db.execute('BEGIN')  # Keep the count and page on the same snapshot.
        return read_history_page(db, page, query, combined=True)

def read_history_page(db, page=1, query='', *, combined=False):
    if page < 1:
        raise ValueError('历史页码必须为正整数')
    table = 'events'
    fields = EVENT_FIELDS
    order = 'id DESC'
    search = "id || ' ' || kind || ' ' || actor || ' ' || time"
    if combined:
        table = """(SELECT id,kind,actor,time,'campaign' AS source,'日程与填报 车型与日程 小订首销填报 渠道门店数' AS label FROM main.events
                    UNION ALL
                    SELECT id,kind,actor,time,'profiles' AS source,'车型资料 购车权益 竞品车型 营销事件' AS label FROM main.profile_versions WHERE kind!='保留草稿'
                    UNION ALL
                    SELECT id,kind,actor,time,'rules' AS source,'订单规则 规则变更记录' AS label FROM rules.events)"""
        fields = (*EVENT_FIELDS, 'source')
        order = 'time DESC, source, id DESC'
        search = "'#' || " + search + " || ' ' || label"
    where = ''
    args = ()
    if query:
        db.create_function('casefold',1,str.casefold,deterministic=True)
        where = f" WHERE instr(casefold({search}), ?) > 0"
        args = (query.casefold(),)
    total = db.execute(f'SELECT COUNT(*) FROM {table}{where}', args).fetchone()[0]
    page = min(page, max(1, (total + HISTORY_PAGE_SIZE - 1) // HISTORY_PAGE_SIZE))
    rows = db.execute(f"SELECT {','.join(fields)} FROM {table}{where} ORDER BY {order} LIMIT ? OFFSET ?",
                      (*args, HISTORY_PAGE_SIZE, (page - 1) * HISTORY_PAGE_SIZE))
    return {'history':[dict(zip(fields,row)) for row in rows], 'total':total, 'page':page}
