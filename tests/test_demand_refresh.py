"""Exercise both local HTTP services against disposable databases."""
import base64
import importlib.util
import json
import os
import sys
import tempfile
import unittest
from datetime import datetime
from http.client import HTTPConnection
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from threading import Thread
from unittest.mock import patch
from urllib.parse import quote

from openpyxl import Workbook, load_workbook

from server import make_server


SOP_ROOT = Path(__file__).resolve().parents[2] / 'SOP维护'


def workbook(quantity):
    book = Workbook()
    sheet = book.active
    sheet.title = '要货计划'
    sheet.append(['品牌', '车型', '2026-11', '2026-12'])
    sheet.append(['智界', '测试车 2027款', quantity, 0])
    stream = BytesIO()
    book.save(stream)
    book.close()
    return {'filename': '要货计划.xlsx', 'content': base64.b64encode(stream.getvalue()).decode()}


@unittest.skipUnless((SOP_ROOT / 'sop' / 'vehicle_demand.py').is_file(), '需要同级 SOP 要货服务')
class DemandRefreshTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        rules = self.root / 'rules' / 'rules.sqlite3'
        environ = patch.dict(os.environ, SOP_VEHICLE_RULES_DB=str(rules),
                             PLANHUB_DATA_ROOT=str(self.root), SHARED_DATA_ROOT=str(self.root / 'shared'),
                             SOP_DATA_DIR=str(self.root / 'sop'), SOP_SOURCE_DIR=str(self.root / 'source'))
        environ.start()
        self.addCleanup(environ.stop)
        imports = patch.object(sys, 'path', [str(SOP_ROOT), *sys.path])
        imports.start()
        self.addCleanup(imports.stop)
        # Load the sibling's server.py without replacing the vehicle server module.
        spec = importlib.util.spec_from_file_location('sop_dashboard', SOP_ROOT / 'server.py')
        dashboard = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(dashboard)
        from sop.store import SOPStore, TZ
        from sop.vehicle_demand import DemandService

        self.vehicle = self.serve(make_server(self.root, port=0))
        self.store = SOPStore(self.root / 'sop.sqlite3', self.root / 'sales.json',
                              lambda: datetime(2026, 11, 17, 12, tzinfo=TZ))
        self.addCleanup(self.store.close)
        self.gateway = dashboard.GatewayConfig('/sop', 'http://127.0.0.1:4173', 'test' * 8,
                                               allow_writes=True, local_debug=True,
                                               paths={'vehicle_rules_db': rules})
        sop = ThreadingHTTPServer(('127.0.0.1', 0), BaseHTTPRequestHandler)
        sop.RequestHandlerClass = dashboard.make_handler(self.store, SOP_ROOT / 'web', sop.server_port,
                                                         gateway=self.gateway)
        sop.demand_service = DemandService(rules, sop.server_port)
        self.addCleanup(sop.demand_service.close)
        self.sop = self.serve(sop)

    def serve(self, server):
        self.addCleanup(server.server_close)
        thread = Thread(target=server.serve_forever, args=(0.05,), daemon=True)
        thread.start()
        self.addCleanup(thread.join)
        self.addCleanup(server.shutdown)
        return server

    def request(self, server, path, body=None, *, headers=None, expected=200):
        connection = HTTPConnection('127.0.0.1', server.server_port, timeout=10)
        try:
            connection.request('GET' if body is None else 'POST', path,
                               None if body is None else json.dumps(body).encode(),
                               {'Content-Type': 'application/json', **(headers or {})})
            response = connection.getresponse()
            result = json.loads(response.read())
            self.assertEqual(response.status, expected, result)
            return result
        finally:
            connection.close()

    def post(self, action, body, expected=200, server=None):
        server = server or self.vehicle
        token = self.request(server, '/vehicle-config/api/session')['csrf']
        return self.request(server, '/vehicle-config/api/demand/' + action, body,
                            headers={'X-CSRF-Token': token}, expected=expected)

    def preview(self, quantity):
        upload = workbook(quantity)
        preview = self.post('preview', upload)
        self.assertTrue(preview['ok'])
        self.assertEqual((preview['imported'], preview['created'], len(preview['changes'])), (2, 1, 2))
        return {**upload, 'revision': preview['demand_revision'], 'proof': preview['proof'], 'owner': '测试甲'}

    def download(self, action):
        token = self.request(self.vehicle, '/vehicle-config/api/session')['csrf']
        connection = HTTPConnection('127.0.0.1', self.vehicle.server_port, timeout=10)
        try:
            connection.request('POST', '/vehicle-config/api/demand/' + action, '{}',
                               {'Content-Type': 'application/json', 'X-CSRF-Token': token})
            response = connection.getresponse()
            content = response.read()
            self.assertEqual(response.status, 200, content[:200])
            return content
        finally:
            connection.close()

    def test_grid_template_and_export_share_the_sop_plan(self):
        initial = self.post('state', {})
        book = load_workbook(BytesIO(self.download('template')))
        self.assertEqual(book.sheetnames, ['要货计划'])
        self.assertEqual(list(book.active.values), [('品牌', '车型', *initial['months'])])
        book.close()
        self.post('confirm', self.preview(20))
        old = self.download('export')
        book = load_workbook(BytesIO(old))
        header, values = list(book.active.values)[1:3]
        self.assertEqual(values[header.index('2026-11')], 20)
        self.assertEqual(values[header.index('2026-12')], 0)
        book.close()
        snapshot = self.post('state', {})
        row = snapshot['rows'][0]
        edit = dict(brand=row['brand'], model=row['model'], month='2026-11', quantity=0)
        for invalid in [-1, True, 1.5, '']:
            self.post('prepare', {'edits': [dict(edit, quantity=invalid)]}, 400)
        self.post('prepare', {'edits': [edit, edit]}, 400)
        upload = self.post('prepare', {'edits': [edit]})
        preview = self.post('preview', upload)
        self.assertEqual(preview['demand_revision'], snapshot['demand_revision'])
        self.assertEqual(preview['imported'], 1)
        self.assertEqual(self.post('state', {}), snapshot)
        self.post('confirm', dict(upload, revision=preview['demand_revision'], proof=preview['proof'], owner='测试乙'))
        self.assertEqual(self.post('state', {})['rows'][0]['values'], {'2026-11': 0, '2026-12': 0})
        unchanged = self.post('preview', dict(filename='要货计划.xlsx', content=base64.b64encode(old).decode()))
        self.assertEqual(unchanged['imported'], 0)

    def test_preview_confirm_replay_and_conflicting_edit(self):
        first = self.preview(20)
        stale = self.preview(30)
        self.assertEqual(first['revision'], 0)
        self.post('confirm', {**first, 'content': stale['content']}, 409)
        self.post('confirm', {**first, 'revision': 1}, 409)
        self.assertEqual(self.store.state()['demand_plans'], [])
        self.assertEqual(self.store.state()['products'], [])
        result = self.post('confirm', first)
        self.assertEqual(result['imported'], 2)
        self.assertTrue(self.post('confirm', first)['replayed'])
        self.post('confirm', stale, 409)
        state = self.store.state()
        self.assertEqual(state['demand_revision'], result['demand_revision'])
        self.assertEqual([(r['month'], r['quantity'], r['owner']) for r in state['demand_plans']],
                         [('2026-11', 20, '测试甲'), ('2026-12', 0, '测试甲')])
        self.assertEqual(self.store.db.execute('SELECT COUNT(*) FROM plans').fetchone()[0], 0)

    def test_only_writable_vehicle_service_may_refresh(self):
        upload = workbook(10)
        readonly = self.serve(make_server(self.root, port=0, readonly=True))
        self.post('preview', upload, 403, server=readonly)
        self.request(self.sop, '/_vehicle-demand', upload, expected=403)
        identity = quote(json.dumps(dict(account='tester', roleCode='staff', roleName='维护人')))
        headers = {'Origin': self.gateway.public_origin, 'X-SOP-Proxy-Key': self.gateway.proxy_secret,
                   'Sop-Frame-Identity': identity}
        old = {'filename': upload['filename'], 'content_base64': upload['content'], 'base_revision': 0}
        denied = self.request(self.sop, '/sop/api/demand/import', old, headers=headers, expected=403)
        self.assertIn('车型配置', denied['error'])
        self.assertEqual(self.store.state()['demand_plans'], [])

    def test_preview_is_bound_to_the_portal_account(self):
        key = 'test' * 8
        server = self.serve(make_server(self.root, port=0, proxy_secret=key))
        headers = {'X-Config-Proxy-Key': key}
        session = self.request(server, '/vehicle-config/api/session', headers=headers)
        headers['X-CSRF-Token'] = session['csrf']

        def as_user(account, action, body, expected=200):
            identity = dict(account=account, roleCode='staff', roleName='维护人')
            return self.request(server, '/vehicle-config/api/demand/' + action, body,
                                headers={**headers, 'X-Config-User': account,
                                         'Sop-Frame-Identity': quote(json.dumps(identity))},
                                expected=expected)

        upload = workbook(45)
        preview = as_user('author', 'preview', upload)
        body = {**upload, 'proof': preview['proof'], 'revision': preview['demand_revision'], 'owner': 'fake'}
        as_user('other', 'confirm', body, 409)
        self.assertEqual(self.store.state()['demand_plans'], [])
        as_user('author', 'confirm', body)
        self.assertEqual({r['owner'] for r in self.store.state()['demand_plans']}, {'author'})
