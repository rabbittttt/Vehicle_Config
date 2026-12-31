from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from functools import lru_cache
from itertools import islice
import argparse, hmac, json, os, re, secrets, sys, threading, zipfile
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlsplit
from catalog import HISTORY_PAGE_SIZE, Conflict, combined_history_page
from shared_rules import RuleStore, validate as validate_rules
from rules_excel import rules_excel, preview_rules_import
import profile_excel
import product_profiles
from benefit_sync import clear_benefits, import_onepage
import demand_refresh
import demand_forecast
from campaign_store import CampaignStore
from campaign_merge import MergeConflict
from campaign_order_fill import build_order_preview
from order_source import SourceError, mode, resolve_files
from stage_workbook import BACKFILLED, ORDER_CANCEL_TOTAL, RENAMED_SHEETS, REPORT_QUANTITIES, SUMMARY, module_import_edits, module_template
from xlsx_input import WorkbookBatch
ROOT=Path(__file__).resolve().parent

def valid_identity_text(value):
    return (isinstance(value, str) and 0 < len(value) <= 100
            and value == value.strip() and value.isprintable())

def frame_identity(headers):
    values = headers.get_all('Sop-Frame-Identity', [])
    if not values:
        return {}
    if len(values) != 1 or len(values[0]) > 4096 or not values[0].isascii():
        raise PermissionError('门户账号信息无效')
    try:
        fields = json.loads(unquote(values[0], errors='strict'))
    except (ValueError, RecursionError):
        raise PermissionError('门户账号信息无效') from None
    if (not isinstance(fields, dict) or fields.keys() != {'account', 'roleCode', 'roleName'}
            or not all(valid_identity_text(value) for value in fields.values())):
        raise PermissionError('门户账号信息无效')
    return fields

def operation_owner(identity, body):
    if identity:
        return identity['account']
    owner = body.get('owner') if isinstance(body, dict) else None
    if not valid_identity_text(owner):
        raise ValueError('请填写操作人（最多 100 字）')
    return owner

def import_preview(body, draft, preview, validate, conflict_message):
    if body.get('revision') != draft['revision']:
        raise Conflict(conflict_message)
    base = draft['data']
    if 'editor' in body:
        base = body['editor']
        errors = validate(base)
        if errors:
            raise ValueError(errors[0])
    return {**preview(base, body.get('files')), 'revision': draft['revision']}

def shared_directory(data_dir):
    if os.environ.get('SHARED_DATA_ROOT'):
        shared = ROOT/os.environ['SHARED_DATA_ROOT']
    elif os.environ.get('PLANHUB_DATA_ROOT'):
        shared = ROOT/os.environ['PLANHUB_DATA_ROOT']/'shared'
    elif data_dir.parent.name == 'database':
        shared = data_dir.parent.parent/'shared'
    elif data_dir.name == '车型配置':
        shared = data_dir.parent
    else:
        shared = ROOT.parent/'工作台数据'/'shared'
    return shared


def order_reports_directory(data_dir):
    return shared_directory(data_dir)/'订单汇总'


def lock_workbook_path(data_dir):
    name = product_profiles.LOCK_WORKBOOK
    directory = order_reports_directory(data_dir)
    if os.environ.get('SOP_SOURCE_DIR'):
        directory = (ROOT.parent/'SOP维护'/os.environ['SOP_SOURCE_DIR']).resolve()
    paths = resolve_files(directory, required=(name,), only=(name,))
    for path in paths:
        if path.name.casefold() == name.casefold():
            return path
    if mode() == 'database':
        raise SourceError(f'缺数据：{name}')
    if not directory.parent.exists() and not (os.environ.get('SHARED_DATA_ROOT') or os.environ.get('SOP_SOURCE_DIR')):
        return ROOT.parent/'SOP维护'/'input_file'/name
    return directory/name


def requested_stage_keys(body):
    if 'scopeStages' not in body:
        return None
    pairs = body['scopeStages']
    if not isinstance(pairs, list) or any(
        not isinstance(pair, list) or len(pair) != 2 or not all(isinstance(key, str) for key in pair)
        for pair in pairs
    ):
        raise ValueError('所选车型阶段无效，请重新筛选')
    return {tuple(pair) for pair in pairs}


def _summary_model_names(sheets):
    summary = next((s for s in sheets if s.get('name') == SUMMARY), None)
    if not summary:
        return []
    return [row[0] if row else None for row in summary.get('rows', [])[1:]]


def _sync_rules_after_campaign(before_names, after_names, edits, rules, actor):
    sim = list(before_names)
    renames = []
    deletes = []
    for edit in edits or ():
        if not isinstance(edit, dict) or edit.get('sheet') != SUMMARY:
            continue
        if edit.get('action') == 'deleteModel':
            target = edit.get('value')
            if isinstance(target, str) and target:
                deletes.append(target)
                sim = [name for name in sim if name != target]
            continue
        row_index = edit.get('row')
        if edit.get('col') == 1 and type(row_index) is int and 2 <= row_index <= len(sim) + 1:
            old_name = sim[row_index - 2]
            new_name = edit.get('value')
            if isinstance(old_name, str) and isinstance(new_name, str) and old_name and new_name and old_name != new_name:
                renames.append((old_name, new_name))
                sim[row_index - 2] = new_name
    after_set = {name for name in after_names if isinstance(name, str) and name}
    updated = 0
    seen_renames = set()
    for old_name, new_name in renames:
        if old_name in after_set or new_name not in after_set or (old_name, new_name) in seen_renames:
            continue
        seen_renames.add((old_name, new_name))
        updated += rules.rename_model_draft(old_name, new_name, actor)
    deleted_refs = 0
    for name in dict.fromkeys(deletes):
        if name not in after_set:
            deleted_refs += rules.model_reference_count(name)
    return updated, deleted_refs


def frame_policy(proxy_secret, ancestors):
    policy = "default-src 'self'; script-src 'self'; style-src 'self'; object-src 'none'; base-uri 'none'"
    # A gateway may be embedded in a separate enterprise portal. Its full chain
    # must be configured explicitly; public-origin is only the workbench itself.
    if proxy_secret and not ancestors:
        return policy
    for origin in ancestors:
        if not re.fullmatch(r'https?://(?:[a-zA-Z0-9.-]+|\[[0-9a-fA-F:]+\])(?::[0-9]{1,5})?', origin):
            raise ValueError('嵌入来源必须是完整的 HTTP 或 HTTPS 源')
        urlsplit(origin).port  # Check the numeric port range.
    return policy + "; frame-ancestors " + ' '.join(["'self'", *ancestors])


def make_server(root,host='127.0.0.1',port=8790,prefix='/vehicle-config/',origins=(),readonly=False,proxy_secret=None,rules=None,path_sources=None,*,benefit_directory=None,frame_ancestors=()):
    csp=frame_policy(proxy_secret,frame_ancestors)
    token=secrets.token_urlsafe(32)
    order_key=secrets.token_bytes(32)
    demand_key=secrets.token_bytes(32)

    def is_cancel_total(edit):
        if not isinstance(edit,dict) or edit.get('col')!=ORDER_CANCEL_TOTAL:
            return False
        sheet=edit.get('sheet')
        return isinstance(sheet,str) and RENAMED_SHEETS.get(sheet,sheet)==SUMMARY

    def order_proof(revision,edit):
        fields=[revision,{k:v for k,v in sorted(edit.items()) if k!='orderProof'}]
        return hmac.digest(order_key,json.dumps(fields).encode(),'sha256').hex()
    rules=rules or RuleStore(root,readonly=readonly)
    campaigns=CampaignStore(root,display_names=rules.published_display_names,readonly=readonly)

    def history_changes(source, ident):
        if source == 'campaign':
            return campaigns.history_changes(ident)
        if source == 'profiles':
            return product_profiles.history_changes(campaigns.connect, ident)
        return iter(rules.history(ident, changes_only=True)['changes'])

    # Published editions and recorded edits are immutable. Cache only the visible lines and count.
    @lru_cache(maxsize=120)
    def history_preview(source, ident):
        changes = history_changes(source, ident)
        visible = list(islice(changes, 6))
        return {'changes':visible, 'total':len(visible) + sum(1 for _ in changes)}

    if benefit_directory is None:
        benefit_directory=shared_directory(Path(root))/'权益'
    class Handler(BaseHTTPRequestHandler):
        timeout=60  # Idle socket timeout. Long-running transfers can continue making progress.

        def send(self,status,obj,kind='application/json; charset=utf-8'):
            raw=obj if isinstance(obj,bytes) else json.dumps(obj,ensure_ascii=False).encode()
            self.send_response(status);self.send_header('Content-Type',kind);self.send_header('Content-Length',str(len(raw)))
            for k,v in {'Cache-Control':'no-store','X-Content-Type-Options':'nosniff','Content-Security-Policy':csp}.items():self.send_header(k,v)
            if kind.startswith('application/vnd'):self.send_header('Content-Disposition','attachment; filename="vehicle-config.xlsx"')
            self.end_headers();self.wfile.write(raw)
        def route(self):
            path=urlsplit(self.path).path
            if path.startswith(prefix):path='/'+path[len(prefix):]
            return path
        def campaign_template(self):
            params=parse_qs(urlsplit(self.path).query)
            scope=params.get('scope',[''])[0]
            data=campaigns.export_data(params.get('source',['draft'])[0]) if scope=='reporting' else None
            raw=module_template(scope,data)
            return self.send(200,raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        def check_host(self):
            host=urlsplit('http://'+self.headers.get('Host','')).hostname
            allowed={'localhost','127.0.0.1','::1'}|{urlsplit(origin).hostname for origin in origins}
            if host not in allowed:raise PermissionError('Host 不受信任')
        def request_identity(self, required):
            if proxy_secret:
                keys = self.headers.get_all('X-Config-Proxy-Key', [])
                if len(keys) != 1 or not keys[0].isascii() or not secrets.compare_digest(keys[0], proxy_secret):
                    raise PermissionError('缺少可信代理身份')
            identity = frame_identity(self.headers)
            if proxy_secret and required and not identity:
                raise PermissionError('本次请求未收到门户账号。请从计划工作台重新打开「车型配置」后重试。如果仍然提示，请管理员检查代理是否转发 Sop-Frame-Identity。')
            return identity
        def do_GET(self):
            try:
                path=self.route()
                self.check_host()
                if path=='/healthz':return self.send(200,{'ok':True,'app':'vehicle-config','public_prefix':prefix})
                identity = self.request_identity(required=path.startswith('/api/') and path != '/api/session')
                if path=='/api/session':
                    admin = bool(self.portal_admin(identity))
                    return self.send(200, {'csrf':token, 'readonly':readonly, 'mode':'gateway' if proxy_secret else 'console',
                                           'user':identity.get('account'), **identity, 'canReviewTotals':admin, 'canClearBenefits':admin,
                                           'canWrite':not readonly and (not proxy_secret or bool(identity))})
                if path=='/api/runtime':
                    return self.send(200,runtime_info(root,path_sources or {}))
                if path=='/api/profiles/state':
                    return self.send(200,product_profiles.read(campaigns.connect))
                if path in ('/api/profiles/benefit-versions','/api/profiles/benefit-version-catalog'):
                    model = parse_qs(urlsplit(self.path).query).get('model', [''])[0]
                    try:
                        source = lock_workbook_path(root)
                        if path.endswith('/benefit-version-catalog'):
                            return self.send(200,{'catalog':product_profiles.benefit_version_catalog(source)})
                        versions = product_profiles.benefit_versions(source, model)
                    except SourceError as exc:
                        return self.send(200,{'versions':[], 'error':str(exc)})
                    except (OSError, ValueError, zipfile.BadZipFile, KeyError) as exc:
                        print(f'购车权益版本来源 {product_profiles.LOCK_WORKBOOK}: {exc}',file=sys.stderr)
                        return self.send(200,{'versions':[], 'error':'无法读取《鸿蒙智行锁单选配比例分析.xlsx》，请检查订单汇总目录中的文件。'})
                    return self.send(200,{'versions':versions})
                if path=='/api/rules/state':return self.send(200,rules.get())
                if path=='/api/campaign/state':return self.send(200,campaigns.get())
                if path=='/api/campaign/template':
                    return self.campaign_template()
                if path=='/api/campaign/published':
                    params=parse_qs(urlsplit(self.path).query)
                    requested=params.get('revision')
                    editor=params.get('view')==['editor']
                    return self.send(200,campaigns.published(int(requested[0]) if requested else None,editor=editor))
                if path in ('/api/change-history','/api/rules/history','/api/campaign/history'):
                    params=parse_qs(urlsplit(self.path).query)
                    page=int(params.get('page',['1'])[0])
                    query=params.get('q',[''])[0]
                    if path=='/api/change-history':
                        result = combined_history_page(campaigns.path,rules.path,page,query)
                        if params.get('preview') == ['1']:
                            for record in result['history']:
                                try:
                                    record['preview'] = history_preview(record['source'],record['id'])
                                except (KeyError, ValueError, IndexError, TypeError):
                                    # One damaged legacy edition must not hide the other records.
                                    record['preview'] = None
                        return self.send(200,result)
                    owner={'/api/rules/history':rules,'/api/campaign/history':campaigns}[path]
                    return self.send(200,owner.history_page(page,query))
                if path.startswith(('/api/campaign/history/', '/api/profiles/history/', '/api/rules/history/')):
                    source = path.split('/')[2]
                    ident = int(path.rsplit('/',1)[1])
                    params = parse_qs(urlsplit(self.path).query)
                    if source == 'rules' and 'page' not in params:
                        return self.send(200,rules.history(ident))
                    page = int(params.get('page',['1'])[0])
                    if page < 1:
                        raise ValueError('历史页码必须为正整数')
                    changes = history_changes(source, ident)
                    start = (page-1)*HISTORY_PAGE_SIZE
                    rows = list(islice(changes, start, start+HISTORY_PAGE_SIZE+1))
                    return self.send(200,{'changes':rows[:HISTORY_PAGE_SIZE], 'hasMore':len(rows)>HISTORY_PAGE_SIZE})
                if path=='/api/rules/template':
                    params=parse_qs(urlsplit(self.path).query)
                    return self.send(200,rules_excel(rules.get()['draft']['data'],template=True,active_table=params.get('view',[None])[0],scope=params.get('scope',[None])[0]),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                if path=='/rules.html':
                    self.send_response(302)
                    self.send_header('Location','./')
                    self.send_header('Content-Length','0')
                    self.end_headers()
                    return
                files={'/demand.js':'demand.js','/timing.js':'timing.js','/timing.css':'timing.css','/profiles.js':'profiles.js','/':'index.html','/app.js':'app.js','/rules.js':'rules.js','/campaign.js':'campaign.js','/frame-account.js':'frame-account.js','/style.css':'style.css'}
                if path not in files:return self.send(404,{'error':'未找到'})
                ext={'/demand.js':'text/javascript; charset=utf-8','/timing.js':'text/javascript; charset=utf-8','/timing.css':'text/css; charset=utf-8','/profiles.js':'text/javascript; charset=utf-8','/':'text/html; charset=utf-8','/app.js':'text/javascript; charset=utf-8','/rules.js':'text/javascript; charset=utf-8','/campaign.js':'text/javascript; charset=utf-8','/frame-account.js':'text/javascript; charset=utf-8','/style.css':'text/css; charset=utf-8'}
                self.send(200,(ROOT/'web'/files[path]).read_bytes(),ext[path])
            except PermissionError as e:self.send(403,{'error':str(e)})
            except (ValueError,KeyError) as e:self.send(400,{'error':str(e)})
            except Exception as e:
                print(type(e).__name__,str(e),file=sys.stderr);self.send(500,{'error':'读取失败，请检查服务日志'})
        def portal_admin(self, identity):
            # request_identity has already authenticated the proxy. Only its access
            # policy can grant admin rights, never the embedded page's role or owner.
            if readonly or not proxy_secret or not identity or self.headers.get_all('X-Config-Admin', []) != ['1']:
                return None
            actors = self.headers.get_all('X-Config-User', [])
            return actors[0] if len(actors)==1 and valid_identity_text(actors[0]) else None

        def do_POST(self):
            try:
                self.check_host()
                frame_user = self.request_identity(required=True)
                admin = self.portal_admin(frame_user)
                origin=self.headers.get('Origin')
                allowed=set(origins)|{'http://'+self.headers.get('Host','')}
                if origin and origin not in allowed:raise PermissionError('来源不受信任')
                if not secrets.compare_digest(self.headers.get('X-CSRF-Token',''),token):raise PermissionError('请求校验失败，请刷新页面')
                path=self.route()
                try:
                    size=int(self.headers.get('Content-Length',0))
                except ValueError:
                    raise ValueError('请求长度无效，请重新提交') from None
                if readonly and path not in ['/api/demand/state','/api/demand/template','/api/demand/export','/api/rules/export','/api/campaign/export','/api/campaign/template',
                                             '/api/campaign/order-analysis-check','/api/profiles/workbook','/api/profiles/category-workbook']:
                    # An unread request body can cause a Windows TCP reset before the 403 arrives.
                    if 0 < size <= 65536:
                        self.rfile.read(size)
                    raise PermissionError('服务维护中，暂不可写入')
                if path=='/api/profiles/benefit-onepage':
                    if self.headers.get_content_type()!='application/octet-stream':
                        raise ValueError('请上传权益一页纸 Excel 文件')
                    try:
                        owner=unquote(self.headers.get('X-Benefit-Owner',''),errors='strict')
                        filename=unquote(self.headers.get('X-Benefit-Filename',''),errors='strict')
                        modified_ms=int(self.headers.get('X-Benefit-Modified',''))
                        revision=int(self.headers.get('X-Benefit-Revision','-1'))
                    except ValueError:
                        raise ValueError('权益文件信息不完整或格式无效，请重新选择文件') from None
                    result=import_onepage(benefit_directory,campaigns.connect,self.rfile,
                        filename=filename,size=size,modified_ms=modified_ms,
                        actor=operation_owner(frame_user,{'owner':owner}),revision=revision)
                    return self.send(200,result)
                # A preview can include both a full editor snapshot and encoded workbooks.
                limit_mb = 16 if path in ('/api/profiles/import-preview', '/api/rules/import','/api/campaign/module-import-preview') else 8
                if path in ('/api/demand/inspect','/api/demand/preview','/api/demand/confirm'):
                    limit_mb = 18
                # An evicted, signed-by-digest baseline may be supplied alongside edits.
                if path in ('/api/campaign/save','/api/campaign/preview','/api/campaign/module-import-preview',
                            '/api/campaign/profile-import-preview','/api/campaign/order-analysis-preview','/api/campaign/order-analysis-check',
                            '/api/campaign/profile-save','/api/profiles/category-workbook'):
                    limit_mb = 64
                if readonly and path=='/api/campaign/order-analysis-check':
                    limit_mb = 8
                if size <= 0 or size > limit_mb * 1_000_000:
                    raise ValueError(f'请求正文不能为空或超过 {limit_mb} MB')
                raw=self.rfile.read(size);path=self.route()
                try:
                    body=json.loads(raw)
                except (ValueError, RecursionError):
                    raise ValueError('请求内容不完整或格式无效，请重试') from None
                if readonly and path=='/api/campaign/order-analysis-check' and isinstance(body,dict):
                    if any(body.get(key) for key in ('edits','baseSheets','viewToken')):
                        raise ValueError('只读核对仅支持已保存的数据')
                if path in ('/api/demand/state','/api/demand/template','/api/demand/export'):
                    action = path.split('/')[-1]
                    result = demand_refresh.read(rules.path, action, operation_owner(frame_user,{}) if frame_user else '',
                                                 gateway=bool(proxy_secret))
                    if action=='state':
                        return self.send(200,result)
                    return self.send(200,result,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                if path=='/api/demand/inspect':
                    state = demand_refresh.read(rules.path, 'state', operation_owner(frame_user,{}) if frame_user else '',
                                                gateway=bool(proxy_secret))
                    rows = demand_forecast.inspect(body.get('content') if isinstance(body,dict) else None, state['current'])
                    return self.send(200, {'rows':rows, 'current':state['current']})
                if path=='/api/demand/prepare':
                    return self.send(200,demand_refresh.prepare(body))
                if path=='/api/profiles/clear-benefits':
                    if not admin:
                        raise PermissionError('仅工作台管理员可清空购车权益')
                    if not isinstance(body,dict) or body.get('confirm') is not True:
                        raise ValueError('请确认清空购车权益')
                    return self.send(200,clear_benefits(campaigns.connect,actor=admin,revision=body.get('revision'),
                                                        clear_matches=body.get('clearMatches',False)))
                if path in ('/api/demand/preview','/api/demand/confirm'):
                    if not isinstance(body,dict):
                        raise ValueError('要货计划请求格式无效')
                    confirm = path == '/api/demand/confirm'
                    owner = operation_owner(frame_user,body) if confirm or frame_user else ''
                    return self.send(200,demand_refresh.refresh(
                        rules.path,body,confirm=confirm,owner=owner,gateway=bool(proxy_secret),
                        preview_key=demand_key))
                review_actor=None
                if isinstance(body,dict) and isinstance(body.get('edits'),list):
                    for edit in body['edits']:
                        if isinstance(edit,dict) and 'adminTotal' in edit:
                            if not admin:
                                raise PermissionError('仅工作台管理员可核定阶段汇总')
                            if (edit['adminTotal'] is not True or edit.get('sheet')!=SUMMARY
                                    or edit.get('col') not in BACKFILLED | {ORDER_CANCEL_TOTAL}):
                                raise ValueError('核定字段无效')
                            review_actor=admin
                        elif is_cancel_total(edit):
                            proof=edit.get('orderProof')
                            if not isinstance(proof,str) or not proof.isascii() or not secrets.compare_digest(proof,order_proof(body.get('revision'),edit)):
                                raise ValueError('小订及首销期退订总数只读，请从订单分析取数')
                if path=='/api/profiles/category-workbook':
                    if not isinstance(body,dict):raise ValueError('车型资料请求格式无效')
                    template=body.get('template') is True
                    source=body.get('source','draft')
                    if template:
                        schedule=None
                    elif source=='editor':
                        schedule=campaigns.preview(body['revision'],body['edits'],merge=body.get('merge') is True,
                                                   view_token=body.get('viewToken'),base_sheets=body.get('baseSheets'))
                    else:
                        schedule=campaigns.export_data(source,profile_versions=(body.get('campaignRevision'),body.get('profileRevision')))
                    raw=profile_excel.category_workbook(schedule,body['rows'],body.get('models',[]),template)
                    return self.send(200,raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                if path=='/api/profiles/workbook':
                    return self.send(200,profile_excel.workbook(body['scope'],body['rows'],template=body.get('template') is True),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                if path=='/api/profiles/import-preview':
                    return self.send(200,profile_excel.preview(body['scope'],body['file'],body['data'],body['models'],
                                                              display_names=rules.published_display_names()))
                if path in ('/api/profiles/save','/api/profiles/publish'):
                    if not isinstance(body,dict):raise ValueError('车型资料请求格式无效')
                    if path=='/api/profiles/publish' and body.get('withoutBenefits') is True:
                        return self.send(200,product_profiles.publish_other_profiles(
                            campaigns.connect,body['data'],body['revision'],operation_owner(frame_user,body)))
                    return self.send(200,product_profiles.save(campaigns.connect,body['data'],body['revision'],
                                         operation_owner(frame_user, body),path.endswith('/publish'),
                                         resolutions=body.get('resolutions'),clear_actor=admin))
                if path.startswith('/api/campaign/'):
                    if not isinstance(body,dict):raise ValueError('小订与首销请求格式无效')
                    if path=='/api/campaign/template':
                        return self.campaign_template()
                    merge_args = dict(merge=body.get('merge') is True,view_token=body.get('viewToken'),
                                      base_sheets=body.get('baseSheets'))
                    if path=='/api/campaign/timing':
                        return self.send(200,campaigns.timing(body))
                    if path=='/api/campaign/timing-publish':
                        return self.send(200,campaigns.timing(body,operation_owner(frame_user,body)))
                    if path in ('/api/campaign/order-analysis-preview','/api/campaign/order-analysis-check'):
                        check = path.endswith('-check')
                        scope = body.get('scopeSheet')
                        if check and (not isinstance(scope, str) or scope not in REPORT_QUANTITIES):
                            raise ValueError('请选择逐日进度表')
                        stages = requested_stage_keys(body)
                        base = campaigns.preview(body['revision'], body.get('edits', []), **merge_args)
                        result = build_order_preview(base['sheets'], order_reports_directory(root), scope_stages=stages, scope_sheet=scope,
                                                     display_names=base['generationDisplayNames'])
                        if check:
                            # Include matches too, so a subsequent local edit can be checked without reading the files again.
                            observations = [
                                {k:row[k] for k in ('model','secondary','day','after')}
                                for row in result['rows'] if row.get('day') and row['after'] is not None and not row.get('partial')
                            ]
                            try:
                                return self.send(200, {'rows':observations})
                            except ConnectionError:
                                return  # The user closed the page during the background read.
                        for row in result['rows']:
                            edit=row.get('edit')
                            if is_cancel_total(edit):
                                edit['orderProof']=order_proof(body['revision'],edit)
                        return self.send(200, result)
                    if path=='/api/campaign/profile-import-preview':
                        base=campaigns.preview(body['revision'],body.get('edits',[]),**merge_args)
                        return self.send(200,profile_excel.category_preview(base,body,body['data'],body['models'],
                                                                          display_names=base['generationDisplayNames']))
                    if path=='/api/campaign/profile-save':
                        actor=review_actor or operation_owner(frame_user,body)
                        before_names=_summary_model_names(campaigns.get()['sheets'])
                        result=campaigns.save_merged(body['revision'],body['edits'],actor,
                                    view_token=body.get('viewToken'),base_sheets=body.get('baseSheets'),
                                    resolutions=body.get('resolutions'),
                                    profiles={'data':body['profileData'],'revision':body['profileRevision'],
                                              'clear_actor':admin,
                                              'resolutions':body.get('resolutions') if body.get('profileMerge') is True else None})
                        after_names=_summary_model_names(result['campaign']['sheets'])
                        rules_updated,rules_refs=_sync_rules_after_campaign(before_names,after_names,body.get('edits'),rules,actor)
                        if rules_updated:
                            result['campaign']['rulesUpdatedCount']=rules_updated
                        if rules_refs:
                            result['campaign']['rulesDeletedReferences']=rules_refs
                        return self.send(200,result)
                    if path=='/api/campaign/module-import-preview':
                        _,content=WorkbookBatch([body]).decode(body)
                        base=campaigns.preview(body['revision'],body.get('edits',[]),**merge_args)
                        edits=module_import_edits(base,content,body.get('scope'),display_names=base['generationDisplayNames'])
                        return self.send(200,{'revision':base['revision'],'edits':edits})

                    if path in ('/api/campaign/save','/api/campaign/publish'):
                        actor=review_actor or operation_owner(frame_user, body)
                        before_names=_summary_model_names(campaigns.get()['sheets'])
                        result=campaigns.save(body['revision'],body['edits'],actor,
                                              publish=path.endswith('/publish'),resolutions=body.get('resolutions'),**merge_args)
                        after_names=_summary_model_names(result['sheets'])
                        rules_updated,rules_refs=_sync_rules_after_campaign(before_names,after_names,body.get('edits'),rules,actor)
                        if rules_updated:
                            result['rulesUpdatedCount']=rules_updated
                        if rules_refs:
                            result['rulesDeletedReferences']=rules_refs
                        return self.send(200,result)
                    if path=='/api/campaign/preview':
                        return self.send(200,campaigns.preview(body['revision'],body['edits'],**merge_args))
                    if path=='/api/campaign/publish-preview':
                        if body.get('viewToken') is not None:raise Conflict('请核对最新共享草稿后发布')
                        return self.send(200,campaigns.publish_preview(body['revision'],body['edits']))
                    if path=='/api/campaign/export':
                        selection={key:body[key] for key in ('scope','sheets','models','dateFrom','dateTo') if key in body}
                        if selection.get('scope') not in ('schedule','reporting'):
                            raise ValueError('请选择导出模块')
                        result=campaigns.export(selection,source=body.get('source','published'))
                        return self.send(200,result,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                    return self.send(404,{'error':'未找到'})
                if path.startswith('/api/rules/'):
                    if not isinstance(body,dict):raise ValueError('规则请求格式无效')
                    action=path.rsplit('/',1)[1]
                    if action=='validate':return self.send(200,{'errors':validate_rules(body['data'])})
                    if action=='export':return self.send(200,rules_excel(body['data'],scope=body.get('scope')),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                    if action=='save':return self.send(200,rules.save(body['data'],body['revision'],operation_owner(frame_user, body)))
                    if action=='preview':return self.send(200,rules.preview(body['data'],body['revision']))
                    if action=='publish':return self.send(200,rules.publish(body['data'],body['revision'],operation_owner(frame_user, body)))
                    if action=='import':
                        state=rules.get()['draft']
                        preview=lambda data,files: preview_rules_import(data,files,scope=body.get('scope'))
                        return self.send(200,import_preview(body,state,preview,validate_rules,'规则草稿已被其他人修改，请重新载入草稿后导入'))
                    return self.send(404,{'error':'未找到'})
                self.send(404,{'error':'未找到'})
            except MergeConflict as e:self.send(409,{'error':str(e),**e.details})
            except Conflict as e:self.send(409,{'error':str(e)})
            except PermissionError as e:self.send(403,{'error':str(e)})
            except (KeyError,TypeError):self.send(400,{'error':'缺少必填字段或数据格式不正确'})
            except zipfile.BadZipFile:self.send(400,{'error':'无法读取工作簿，请核对文件格式'})
            except ValueError as e:self.send(400,{'error':str(e)})
            except Exception as e:
                print(type(e).__name__,str(e),file=sys.stderr);self.send(500,{'error':'保存或读取失败，请检查服务日志并核对当前数据状态'})
    class Server(ThreadingHTTPServer):
        slots=threading.BoundedSemaphore(32)

        def process_request(self, request, client_address):
            if not self.slots.acquire(blocking=False):
                try:
                    request.settimeout(1)
                    request.sendall(b'HTTP/1.0 503 Service Unavailable\r\nRetry-After: 2\r\nContent-Length: 0\r\n\r\n')
                except OSError:
                    # The client may already have disconnected while queued.
                    pass
                finally:
                    self.shutdown_request(request)
                return
            try:
                super().process_request(request,client_address)
            except BaseException:
                self.slots.release()
                raise

        def process_request_thread(self, request, client_address):
            try:
                super().process_request_thread(request,client_address)
            finally:
                self.slots.release()

        def server_close(self):
            super().server_close()
            rules.db.close()
    return Server((host,port),Handler)

def runtime_info(directory,sources):
    root=Path(directory).resolve()
    manifest=ROOT.parent/'app-release.json'
    release={}
    if ROOT.name=='payload' and manifest.is_file():
        try:
            candidate=json.loads(manifest.read_text('utf-8-sig'))
            if isinstance(candidate,dict) and candidate.get('appId')=='vehicle-config':
                release={k:candidate.get(k) for k in ('version','gitCommit','sourceDirty','sourceRevision')}
        except (ValueError,OSError):pass
    return {'release':release,'data_dir':str(root),
            'rules_db':str(root/'rules'/'rules.sqlite3'),'campaign_db':str(root/'campaigns'/'campaigns.sqlite3'),
            'sources':sources,'excel':'浏览器下载目录'}

def main():
    p=argparse.ArgumentParser();p.add_argument('--host',default='127.0.0.1');p.add_argument('--port',type=int,default=8790);p.add_argument('--public-prefix',default='/vehicle-config/');p.add_argument('--data-dir');p.add_argument('--public-origin',action='append',default=[]);p.add_argument('--read-only',action='store_true');p.add_argument('--require-proxy-identity',action='store_true');p.add_argument('--show-paths',action='store_true')
    p.add_argument('--frame-ancestor',action='append',default=[])
    a=p.parse_args()
    if a.host not in ['127.0.0.1','::1']:p.error('仅允许回环监听，通过部门门户代理访问')
    if not a.public_prefix.startswith('/') or not a.public_prefix.endswith('/') or '..' in a.public_prefix:p.error('公共前缀格式无效')
    workspace=next((x for x in ROOT.parents if x.name=='Project'),None)
    data_root=(ROOT / os.environ['PLANHUB_DATA_ROOT']).resolve() if os.environ.get('PLANHUB_DATA_ROOT') else ROOT.parent/'工作台数据'
    directory=a.data_dir or str(data_root/'database'/'vehicle-config')
    sources={'data_dir':'--data-dir' if a.data_dir else 'PLANHUB_DATA_ROOT' if os.environ.get('PLANHUB_DATA_ROOT') else '工作区默认'}
    if a.show_paths:
        print(json.dumps(runtime_info(directory,sources),ensure_ascii=False,indent=2))
        return
    legacy=(workspace/'共享数据'/'车型配置') if workspace else None
    if legacy and Path(directory).resolve()==(data_root/'database'/'vehicle-config').resolve():
        root=Path(directory)
        for old_path, targets in (
            ('rules/rules.sqlite3', (root/'rules'/'rules.sqlite3',)),
        ):
            if (legacy/old_path).is_file() and not any(path.is_file() and path.stat().st_size for path in targets):
                p.error(f'旧车型配置数据库 {old_path} 尚未迁移，请停服迁移后启动。')
    secret=os.environ.get('VEHICLE_CONFIG_PROXY_SECRET')
    if a.require_proxy_identity and not secret:p.error('缺少 VEHICLE_CONFIG_PROXY_SECRET')
    root=Path(directory).resolve()
    if not a.read_only:
        # Lifetime OS lock prevents two versions writing the same persistent catalog.
        root.mkdir(parents=True,exist_ok=True)
        lock=open(root/'service.lock','a+b');lock.seek(0);lock.write(b'0');lock.flush();lock.seek(0)
        if os.name=='nt':
            import msvcrt
            msvcrt.locking(lock.fileno(),msvcrt.LK_NBLCK,1)
        else:
            import fcntl
            fcntl.flock(lock,fcntl.LOCK_EX|fcntl.LOCK_NB)
    server=make_server(root,a.host,a.port,a.public_prefix,a.public_origin,a.read_only,secret,
                       path_sources=sources,frame_ancestors=a.frame_ancestor)
    try:
        print(f'车型配置管理 http://{a.host}:{a.port}{a.public_prefix} | {root}',flush=True)
        server.serve_forever()
    except KeyboardInterrupt:pass
    finally:
        server.server_close()
        if not a.read_only:lock.close()
if __name__=='__main__':main()
