"""Forward a checked workbook to the running plan store on the same workbench."""
from http.client import HTTPConnection, HTTPException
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
        result = json.loads(response.read(2_000_000))
        if not isinstance(result, dict):
            raise ValueError
    except (OSError, HTTPException, ValueError):
        raise ValueError('要货计划服务未响应，请稍后重新选择文件核对') from None
    finally:
        connection.close()
    if response.status == 409:
        raise Conflict(result.get('error') or '要货计划已更新，请重新选择文件核对')
    if response.status == 403:
        raise PermissionError(result.get('error', '要货计划暂不可写入'))
    if response.status != 200 or not result.get('ok'):
        raise ValueError(result.get('error', '要货计划处理失败，请核对后重试'))
    if not confirm:
        result['proof'] = proof(result['demand_revision'])
    return result
