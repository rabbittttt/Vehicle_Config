"""Forward a checked workbook to the running plan store on the same workbench."""
from http.client import HTTPConnection, HTTPException
import base64
import io
import re
import hmac
import json
import time

from catalog import Conflict


def refresh(rules_path, body, *, confirm, owner, gateway, preview_key):
    filename = body.get('filename')
    content = body.get('content')
    if (not isinstance(filename, str) or not filename.lower().endswith('.xlsx')
            or filename.startswith('~$')):
        raise ValueError('请选择 .xlsx 格式的要货计划表')
    if not isinstance(content, str) or not content.isascii() or not 0 < len(content) <= 16 * 1024 * 1024:
        raise ValueError('请选择不超过 12 MB 的要货计划表')

    def proof(revision):
        # Standalone users supply their display name in the confirmation dialog.
        message = json.dumps([owner if gateway else '', revision, content]).encode()
        return hmac.digest(preview_key, message, 'sha256').hex()

    payload = dict(action='confirm' if confirm else 'preview', owner=owner, content=content,
                   gateway=gateway, timestamp=int(time.time()))
    if confirm:
        revision = body.get('revision')
        token = body.get('proof')
        if (type(revision) is not int or not isinstance(token, str) or not token.isascii()
                or not hmac.compare_digest(token, proof(revision))):
            raise Conflict('要货计划预览已失效，请重新选择文件核对')
        payload['revision'] = revision

    result = _request(rules_path, payload)
    if not confirm:
        result['proof'] = proof(result['demand_revision'])
    return result



def _request(rules_path, payload):
    try:
        service = json.loads(rules_path.with_name('.demand-service.json').read_text('utf-8'))
        port = service['port']
        key = bytes.fromhex(service['key'])
        if type(port) is not int or not 1 <= port <= 65535 or len(key) != 32:
            raise ValueError
    except (OSError, KeyError, ValueError, TypeError):
        raise ValueError('要货计划服务尚未就绪，请确认工作台已启动新版 SOP 服务') from None
    raw = json.dumps(payload, ensure_ascii=False, separators=(',', ':')).encode()
    connection = HTTPConnection('127.0.0.1', port, timeout=60)
    try:
        connection.request('POST', '/_vehicle-demand', raw, {
            'Content-Type': 'application/json',
            'X-Demand-Signature': hmac.digest(key, raw, 'sha256').hex(),
        })
        response = connection.getresponse()
        result = json.loads(response.read(20_000_000))
        if not isinstance(result, dict):
            raise ValueError
    except (OSError, HTTPException, ValueError):
        raise ValueError('要货计划服务未响应，请稍后重试') from None
    finally:
        connection.close()
    if response.status == 409:
        raise Conflict(result.get('error') or '要货计划已更新，请重新选择文件核对')
    if response.status == 403:
        raise PermissionError(result.get('error', '要货计划暂不可写入'))
    if response.status != 200 or not result.get('ok'):
        raise ValueError(result.get('error', '要货计划处理失败，请核对后重试'))
    return result


def read(rules_path, action, owner, gateway):
    result = _request(rules_path, dict(action='export' if action == 'export' else 'state',
                                      owner=owner, gateway=gateway, timestamp=int(time.time())))
    if action == 'export':
        return base64.b64decode(result['content'], validate=True)
    if action == 'template':
        return _workbook(result['months'], {})
    return result


def prepare(body):
    edits = body.get('edits') if isinstance(body, dict) else None
    if not isinstance(edits, list) or not 1 <= len(edits) <= 50000:
        raise ValueError('请提交 1 至 50000 项要货量')
    rows, months = {}, set()
    for edit in edits:
        if not isinstance(edit, dict):
            raise ValueError('要货计划格式无效')
        brand, model, month, quantity = (edit.get(k) for k in ('brand', 'model', 'month', 'quantity'))
        if (not all(isinstance(v, str) and v.strip() and len(v) <= 200 and v.isprintable()
                    for v in (brand, model)) or not isinstance(month, str)
                or not re.fullmatch(r'20[0-9]{2}-(0[1-9]|1[0-2])', month)
                or type(quantity) is not int or not 0 <= quantity <= 10**12):
            raise ValueError('请核对品牌、车型年款、月份及非负整数要货量')
        values = rows.setdefault((brand, model), {})
        if month in values:
            raise ValueError('同一车型同一月份不能重复填报')
        values[month] = quantity
        months.add(month)
    if len(months) > 120 or len(months) * len(rows) > 250000:
        raise ValueError('单次填报范围过大，请分批保存')
    raw = _workbook(sorted(months), rows)
    return {'filename': '要货计划.xlsx', 'content': base64.b64encode(raw).decode('ascii')}


def _workbook(months, rows):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    book = Workbook()
    sheet = book.active
    sheet.title = '要货计划'
    sheet.append(['品牌', '车型', *months])
    sheet.freeze_panes = 'C2'
    for cell in sheet[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='36577E')
        sheet.column_dimensions[cell.column_letter].width = 32 if cell.column == 2 else 14
    for number, ((brand, model), values) in enumerate(rows.items(), 2):
        sheet.append([brand, model, *(values.get(m) for m in months)])
        for column in (1, 2):
            sheet.cell(number, column).data_type = 's'
    stream = io.BytesIO()
    book.save(stream)
    book.close()
    return stream.getvalue()
