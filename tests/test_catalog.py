import json, tempfile, threading, unittest, urllib.request, urllib.error
import os
from unittest.mock import patch
from urllib.parse import quote
from pathlib import Path
from server import make_server

class ServiceTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
    def test_http_security_and_prefix(self):
        server=make_server(Path(self.tmp.name),port=0,origins=['http://localhost:8080']);thread=threading.Thread(target=server.serve_forever,daemon=True);thread.start();base='http://127.0.0.1:'+str(server.server_port)
        try:
            state=json.load(urllib.request.urlopen(base+'/vehicle-config/api/session'));self.assertIn('csrf',state)
            with urllib.request.urlopen(base+'/vehicle-config/api/runtime') as response:
                runtime = json.load(response)
            root = Path(self.tmp.name).resolve()
            for key, relative in [('rules_db','rules/rules.sqlite3'), ('campaign_db','campaigns/campaigns.sqlite3')]:
                self.assertEqual(Path(runtime[key]), root / relative)
                self.assertTrue((root / relative).is_file())
            self.assertNotIn('catalog', runtime)
            for name in ('catalog', 'catalog.sqlite3'):
                self.assertFalse((root / name).exists())
            with self.assertRaises(urllib.error.HTTPError) as retired:
                urllib.request.urlopen(base+'/vehicle-config/api/state')
            with retired.exception as response:
                self.assertEqual(response.code,404)
            for origin,token in [('http://evil.test',state['csrf']),('http://localhost:8080','wrong')]:
                req=urllib.request.Request(base+'/api/campaign/save',data=json.dumps({'edits':[dict(sheet='阶段汇总',row=2,col=1,value='甲')],'revision':0}).encode(),headers={'Origin':origin,'X-CSRF-Token':token})
                with self.assertRaises(urllib.error.HTTPError) as ctx:urllib.request.urlopen(req)
                self.assertEqual(ctx.exception.code,403)
            def save_local(owner):
                return urllib.request.urlopen(urllib.request.Request(base+'/api/campaign/publish',
                    data=json.dumps({'edits':[dict(sheet='阶段汇总',row=2,col=1,value='甲')],'revision':0,'owner':owner}).encode(),
                    headers={'Origin':'http://localhost:8080','X-CSRF-Token':state['csrf']}))
            for owner in (None, '', 'a'*101, '操\n作'):
                with self.assertRaises(urllib.error.HTTPError) as failed:
                    save_local(owner)
                self.assertEqual(failed.exception.code, 400)
                failed.exception.close()
            with save_local('本地编辑') as response:
                self.assertEqual(json.load(response)['revision'],1)
            self.assertEqual(json.load(urllib.request.urlopen(base+'/api/change-history'))['history'][0]['actor'], '本地编辑')
            self.assertEqual(urllib.request.urlopen(base+'/vehicle-config/app.js').status,200)
        finally:server.shutdown();server.server_close();thread.join()
    def test_debug_can_review_only_in_writable_local_workbench(self):
        root = Path(self.tmp.name)
        log_dir = str(root/'logs'/'vehicle-config')
        data_dir = root/'database'/'vehicle-config'
        for log, readonly, proxy, account, permitted in [
            (log_dir,False,None,'local-debug',True),
            (log_dir,False,None,'other',False),
            (log_dir,False,None,None,False),
            ('',False,None,'local-debug',False),
            (log_dir,True,None,'local-debug',False),
            (log_dir,False,'gateway-secret','local-debug',False),
        ]:
            with self.subTest(log=log,readonly=readonly,proxy=bool(proxy),account=account):
                with patch.dict(os.environ,PLANHUB_APP_LOG_DIR=log):
                    server = make_server(data_dir,port=0,readonly=readonly,proxy_secret=proxy)
                thread = threading.Thread(target=server.serve_forever,daemon=True)
                thread.start()
                try:
                    base = 'http://127.0.0.1:'+str(server.server_port)+'/api/'
                    headers = {}
                    if account:
                        identity = dict(account=account,roleCode='debug',roleName='本地调试')
                        headers['Sop-Frame-Identity'] = quote(json.dumps(identity))
                    if proxy:
                        headers.update({'X-Config-User':account,'X-Config-Proxy-Key':proxy})
                    with urllib.request.urlopen(urllib.request.Request(base+'session',headers=headers)) as response:
                        session = json.load(response)
                    self.assertEqual(session['canReviewTotals'],permitted)
                    edits = [dict(sheet='阶段汇总',row=2,col=1,value='甲')]
                    edits.extend(dict(sheet='阶段汇总',row=2,col=i,value=4,adminTotal=True)
                                 for i in (16,17,19,20,22))
                    body = dict(revision=0,owner='local-debug',edits=edits)
                    headers['X-CSRF-Token'] = session['csrf']
                    request = urllib.request.Request(base+'campaign/preview',data=json.dumps(body).encode(),headers=headers)
                    if permitted:
                        with urllib.request.urlopen(request) as response:
                            row = json.load(response)['sheets'][0]['rows'][1]
                        self.assertEqual([row[i-1] for i in (16,17,19,20,22)],[4]*5)
                    else:
                        with self.assertRaises(urllib.error.HTTPError) as denied:
                            urllib.request.urlopen(request)
                        self.assertEqual(denied.exception.code,403)
                        denied.exception.close()
                finally:
                    server.shutdown()
                    server.server_close()
                    thread.join()

    def test_proxy_identity(self):
        server=make_server(Path(self.tmp.name),port=0,proxy_secret='test-secret');thread=threading.Thread(target=server.serve_forever,daemon=True);thread.start();base='http://127.0.0.1:'+str(server.server_port)
        try:
            self.assertEqual(urllib.request.urlopen(base+'/healthz').status,200)
            identity = {'account':'测试员工', 'roleCode':'0', 'roleName':'计划员'}
            def encoded(fields):
                return quote(json.dumps(fields, ensure_ascii=False))
            def get(path, headers):
                return urllib.request.urlopen(urllib.request.Request(base+path,headers=headers))
            transport = {'X-Config-Proxy-Key':'test-secret','X-Config-User':'DOMAIN/user'}
            headers = {**transport, 'Sop-Frame-Identity':encoded(identity)}
            with get('/api/session', transport) as response:
                pending = json.load(response)
            self.assertEqual((pending['mode'], pending['user'], pending['canWrite']), ('gateway', None, False))
            request = urllib.request.Request(base+'/api/campaign/import', data=b'{}',
                                             headers={**transport, 'X-CSRF-Token':pending['csrf']})
            with self.assertRaises(urllib.error.HTTPError) as blocked:
                urllib.request.urlopen(request)
            with blocked.exception as response:
                self.assertEqual(response.code, 403)
                self.assertIn('请从计划工作台重新打开', json.load(response)['error'])
            with get('/api/campaign/state', headers) as response:
                self.assertEqual(json.load(response)['revision'], 0)
            with self.assertRaises(urllib.error.HTTPError) as denied:
                get('/api/change-history', transport)
            with denied.exception as response:
                self.assertEqual(response.code, 403)
            with get('/api/change-history', headers) as response:
                self.assertEqual(json.load(response)['total'], 0)
            with get('/vehicle-config/', transport) as response:
                self.assertEqual(response.status, 200)
            invalid_identity = [{}, {**identity, 'account':' '}, {**identity, 'roleCode':0},
                                {**identity, 'account':'a'*101}, {**identity, 'roleName':'bad\nvalue'}]
            rejected = [{'Sop-Frame-Identity':encoded(identity)}, transport,
                        {**transport, 'Sop-Frame-Identity':'%FF'}]
            rejected.extend({**transport, 'Sop-Frame-Identity':encoded(fields)} for fields in invalid_identity)
            for invalid in rejected:
                with self.assertRaises(urllib.error.HTTPError) as failed:
                    get('/api/campaign/state', invalid)
                self.assertEqual(failed.exception.code, 403)
                failed.exception.close()
            with get('/api/session', headers) as response:
                session = json.load(response)
            self.assertTrue(session['canWrite'])
            admin_identity = encoded({**identity,'account':'z00523094'})
            for actor, permitted in [('DOMAIN\\other',False),('DOMAIN\\Z00523094',True),('z00523094@example.test',True)]:
                actor_headers = {**headers,'X-Config-User':actor,'Sop-Frame-Identity':admin_identity}
                with get('/api/session',actor_headers) as response:
                    self.assertEqual(json.load(response)['canReviewTotals'],permitted)
                body = {'revision':0,'edits':[dict(sheet='阶段汇总',row=2,col=1,value='测试车型'),
                    dict(sheet='阶段汇总',row=2,col=16,value=3,adminTotal=True)]}
                request = urllib.request.Request(base+'/api/campaign/preview',data=json.dumps(body).encode(),
                    headers={**actor_headers,'X-CSRF-Token':session['csrf']})
                if permitted:
                    with urllib.request.urlopen(request) as response:
                        self.assertEqual(json.load(response)['sheets'][0]['rows'][1][15],3)
                else:
                    with self.assertRaises(urllib.error.HTTPError) as denied:
                        urllib.request.urlopen(request)
                    self.assertEqual(denied.exception.code,403)
                    denied.exception.close()
            self.assertEqual((session['user'], session['roleCode'], session['roleName']), ('测试员工','0','计划员'))
            req = urllib.request.Request(base+'/api/campaign/publish',
                data=json.dumps({'edits':[dict(sheet='阶段汇总',row=2,col=1,value='甲')],'revision':0,'owner':'旧账号'}).encode(),
                headers={**headers,'X-CSRF-Token':session['csrf']})
            with urllib.request.urlopen(req) as response:
                self.assertEqual(json.load(response)['revision'], 1)
            self.assertEqual(json.load(get('/api/change-history',headers))['history'][0]['actor'], '测试员工')
        finally:server.shutdown();server.server_close();thread.join()
if __name__=='__main__':unittest.main()
