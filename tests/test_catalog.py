import json, tempfile, threading, unittest, urllib.request, urllib.error
import os
from contextlib import closing
from unittest.mock import Mock, patch
from urllib.parse import quote
from pathlib import Path
from server import frame_policy, make_server

class ServiceTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def test_busy_reply_handles_disconnected_client(self):
        server = make_server(Path(self.tmp.name),port=0)
        self.addCleanup(server.server_close)
        request = Mock()
        request.sendall.side_effect = ConnectionResetError()
        with patch.object(server.slots,'acquire',return_value=False), patch.object(server.slots,'release') as release:
            server.process_request(request,('127.0.0.1',0))
            request.sendall.assert_called_once()
            self.assertIn(b'503',request.sendall.call_args.args[0])
            request.close.assert_called_once()
            release.assert_not_called()

    def test_frame_policy_respects_the_outer_portal(self):
        self.assertIn("frame-ancestors 'self'",frame_policy(None,()))
        self.assertNotIn('frame-ancestors',frame_policy('gateway',()))
        self.assertIn("frame-ancestors 'self' https://portal.test",frame_policy('gateway',['https://portal.test']))
        with self.assertRaises(ValueError):
            frame_policy('gateway',['https://portal.test/other'])

    def test_empty_readonly_service_leaves_directory_untouched(self):
        root = Path(self.tmp.name)/'empty'
        server = make_server(root,port=0,readonly=True)
        worker = threading.Thread(target=server.serve_forever,args=(0.05,),daemon=True)
        worker.start()
        try:
            base = f'http://127.0.0.1:{server.server_port}/api/'
            for path in ('campaign/state','rules/state','profiles/state','change-history'):
                with urllib.request.urlopen(base+path) as response:
                    self.assertEqual(response.status,200)
            self.assertFalse(root.exists())
        finally:
            server.shutdown()
            worker.join()
            server.server_close()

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
                ctx.exception.close()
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
    def test_admin_requires_authenticated_portal_decision_for_every_request(self):
        root = Path(self.tmp.name)
        log_dir = str(root/'logs'/'vehicle-config')
        data_dir = root/'database'/'vehicle-config'
        for readonly, proxy, account, decision, permitted in [
            (False,None,'local-debug','1',False),
            (False,None,None,'1',False),
            (False,'gateway-secret','local-debug','1',True),
            (False,'gateway-secret','local-debug','0',False),
            (True,'gateway-secret','local-debug','1',False),
            (False,'gateway-secret','manager','true',False),
        ]:
            with self.subTest(readonly=readonly,proxy=bool(proxy),account=account,decision=decision):
                with patch.dict(os.environ,PLANHUB_APP_LOG_DIR=log_dir):
                    server = make_server(data_dir,port=0,readonly=readonly,proxy_secret=proxy)
                thread = threading.Thread(target=server.serve_forever,daemon=True)
                thread.start()
                try:
                    base = 'http://127.0.0.1:'+str(server.server_port)+'/api/'
                    headers = {'X-Config-Admin':decision, 'X-Config-User':'local-debug'}
                    if account:
                        identity = dict(account=account,roleCode='debug',roleName='本地调试')
                        headers['Sop-Frame-Identity'] = quote(json.dumps(identity))
                    if proxy:
                        headers.update({'X-Config-User':account,'X-Config-Proxy-Key':proxy})
                    with urllib.request.urlopen(urllib.request.Request(base+'session',headers=headers)) as response:
                        session = json.load(response)
                    self.assertEqual(session['canReviewTotals'],permitted)
                    self.assertEqual(session['canClearBenefits'],permitted)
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

    def test_only_portal_admin_may_empty_benefits_even_through_other_save_paths(self):
        from campaign_store import CampaignStore
        import product_profiles
        root = Path(self.tmp.name)
        store = CampaignStore(root)
        row = dict(id='b',model='车型甲',version='',start='2026-12-01',end='',details='选配金')
        before = product_profiles.save(store.connect,dict(benefits=[row],rivals=[]),0,'甲',True)
        empty = dict(benefits=[],rivals=[])
        secret = 'test-secret'
        server = make_server(root,port=0,proxy_secret=secret)
        thread = threading.Thread(target=server.serve_forever,daemon=True)
        thread.start()
        self.addCleanup(thread.join)
        self.addCleanup(server.server_close)
        self.addCleanup(server.shutdown)
        base = f'http://127.0.0.1:{server.server_port}/api/'
        identity = dict(account='manager',roleName='管理员',roleCode='admin')
        headers = {'X-Config-Proxy-Key':secret,'Sop-Frame-Identity':quote(json.dumps(identity))}
        with urllib.request.urlopen(urllib.request.Request(base+'session',headers=headers)) as response:
            headers['X-CSRF-Token'] = json.load(response)['csrf']

        def post(path, body, *, admin=False, expected=403, actor=None):
            actor = actor or ('portal-admin' if admin else 'member')
            req = urllib.request.Request(base+path,data=json.dumps(body).encode(),
                headers={**headers,'X-Config-User':actor,'X-Config-Admin':'1' if admin else '0'})
            try:
                response = urllib.request.urlopen(req)
            except urllib.error.HTTPError as error:
                response = error
            with response:
                self.assertEqual(response.code,expected)
                return json.load(response)

        clear = dict(revision=1,confirm=True,owner='manager',canClearBenefits=True)
        post('profiles/clear-benefits',clear)
        post('profiles/clear-benefits',dict(clear,confirm=False),admin=True,expected=400)
        post('profiles/clear-benefits',dict(clear,revision=0),admin=True,expected=409)
        for action in ('save','publish'):
            post('profiles/'+action,dict(clear,data=empty))
        post('campaign/profile-save',dict(revision=0,profileRevision=1,profileData=empty,
             edits=[dict(sheet='阶段汇总',row=2,col=1,value='车型甲')],canClearBenefits=True))
        self.assertEqual(store.get()['revision'],0)
        self.assertEqual(product_profiles.read(store.connect),before)
        after = post('profiles/clear-benefits',clear,admin=True,expected=200)
        self.assertEqual(after['draft'],empty)
        self.assertEqual(after['published'],before['published'])
        with closing(store.connect()) as db:
            self.assertEqual(db.execute('SELECT actor FROM profile_versions WHERE id=2').fetchone()[0],'portal-admin')
        draft_state = product_profiles.read(store.connect)
        post('profiles/publish',dict(revision=2,data=empty))
        self.assertEqual(product_profiles.read(store.connect),draft_state)
        post('profiles/publish',dict(revision=2,data=empty),admin=True,expected=200,actor='publisher')
        with closing(store.connect()) as db:
            self.assertEqual(db.execute('SELECT actor FROM profile_versions WHERE id=3').fetchone()[0],'publisher')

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
            claimed_admin = encoded({**identity,'account':'manager','roleName':'管理员','roleCode':'admin'})
            for actor, decision, permitted in [('DOMAIN\\manager',None,False),('DOMAIN\\manager','0',False),
                                               ('DOMAIN\\manager','1',True),('other@example.test','1',True)]:
                actor_headers = {**headers,'X-Config-User':actor,'Sop-Frame-Identity':claimed_admin}
                if decision:
                    actor_headers['X-Config-Admin']=decision
                with get('/api/session',actor_headers) as response:
                    permissions = json.load(response)
                    self.assertEqual(permissions['canReviewTotals'],permitted)
                    self.assertEqual(permissions['canClearBenefits'],permitted)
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
            review = dict(revision=1,edits=[dict(sheet='阶段汇总',row=2,col=16,value=3,adminTotal=True)])
            req = urllib.request.Request(base+'/api/campaign/publish',data=json.dumps(review).encode(),
                headers={**headers,'X-Config-Admin':'1','X-CSRF-Token':session['csrf']})
            with urllib.request.urlopen(req) as response:
                self.assertEqual(json.load(response)['revision'],2)
            self.assertEqual(json.load(get('/api/change-history',headers))['history'][0]['actor'],'DOMAIN/user')
            review['revision'] = 2
            review['edits'][0]['value'] = 5
            req = urllib.request.Request(base+'/api/campaign/save',data=json.dumps(review).encode(),
                headers={**headers,'X-Config-Admin':'1','X-CSRF-Token':session['csrf']})
            with urllib.request.urlopen(req) as response:
                self.assertEqual(json.load(response)['revision'],3)
            other = {**headers,'X-Config-User':'DOMAIN/publisher',
                     'Sop-Frame-Identity':encoded({**identity,'account':'发布人'})}
            req = urllib.request.Request(base+'/api/campaign/publish',data=json.dumps(dict(revision=3,edits=[])).encode(),
                headers={**other,'X-CSRF-Token':session['csrf']})
            with urllib.request.urlopen(req) as response:
                self.assertEqual(json.load(response)['revision'],4)
            with get('/api/change-history',other) as response:
                self.assertEqual(json.load(response)['history'][0]['actor'],'发布人')
        finally:server.shutdown();server.server_close();thread.join()
if __name__=='__main__':unittest.main()
