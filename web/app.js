'use strict';
const $ = s => document.querySelector(s);
const frameAccount = window.vehicleConfigFrameAccount;
const cleanText = text => text.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/gu,'');
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const sections = {
  schedule: typeof productProfiles==='undefined'?['schedule']:['schedule',...productProfiles.scopes,'channelStores'],
  generation: ['gen_names', 'merge_groups'],
  options: ['battery_rules', 'option_names', 'option_prices'],
  reporting: ['businessTotals', ...Object.keys(campaignEditor.reportMetrics)],
  demand: ['demand'],
  history: ['history'],
};
const viewLabels = {
  schedule:'车型与日程', channelStores:'渠道门店数', benefits:'购车权益', rivals:'竞品车型', events:'营销事件', ...orderRules.titles,
  ...campaignEditor.reportMetrics, businessTotals:campaignEditor.summaryName,
  launchCancellations:'首销期退订进度（仅小订退订）',
};
let tab='schedule', view=sections.schedule[0], csrf='', readonly=true, busy=false, confirmAction=null;
let sessionUser = '';
let canReviewTotals = false;
let canClearBenefits = false;
let readonlyStatus = '维护中 · 只读';
let page=1, brand='', model='', year='';
let scheduleToolsAvailable=false;
const pageSize=40;
const queries={};
const searchScope=()=>isProfileView() || view==='channelStores'?view:tab;
const searchValue=()=>queries[searchScope()] || '';
const isReportingView=()=>tab==='reporting';
const isProfileView=()=>tab==='schedule' && view!=='schedule' && view!=='channelStores';
const isCampaignView=()=>view==='schedule' || view==='channelStores' || isReportingView();
const isRuleView=()=>Object.hasOwn(orderRules.titles,view);
const activeEditor=()=>tab==='demand'?demandEditor:isProfileView()?productProfiles:isRuleView()?orderRules:campaignEditor;
const draftControls=()=>(tab==='schedule' || tab==='reporting') && typeof scheduleExcel!=='undefined'
  ?scheduleExcel.controls(activeEditor()):activeEditor();
const excelLabels={demand:'要货计划',schedule:'车型资料',reporting:'小订首销填报',options:'电池与选配',generation:'代际规则'};
const reportingExcel={
  openExport:campaignEditor.openExport,
  importFiles:files=>campaignEditor.importModule(files,'reporting'),
  template:campaignEditor.downloadTemplate,
};
function excelTools(group) {
  if (group==='demand') return demandEditor;
  if (group==='schedule') return scheduleExcel;
  if (group==='reporting') return reportingExcel;
  if (group==='generation' || group==='options') return orderRules;
}
const publishGroups = [
  {title:'车型与日程、小订首销填报、渠道门店数', editor:campaignEditor},
  {title:'代际规则、电池与选配', editor:orderRules},
  ...(typeof productProfiles==='undefined'?[]:[{title:productProfiles.scopes.map(key=>viewLabels[key]).join('、'), editor:productProfiles}]),
];
const modelYear=name=>String(name ?? '').match(/(?:19|20)\d{2}(?=\s*款)/)?.[0] || '';
// Use the same brand order and name matching as the order and forecast reports.
const vehicleBrands=['问界','智界','享界','尊界','尚界'];
const productBrand=name=>vehicleBrands.find(b=>String(name ?? '').includes(b)) || '其他';
const matchesBrand=name=>!brand || productBrand(name)===brand;
function matchesModelAndYear(primary,secondary) {
  const display=campaignEditor.displayName(primary);
  return matchesBrand(display) && (!model || display===model) && (!year || modelYear(display)===year || modelYear(campaignEditor.displayName(secondary))===year);
}
function newId() {
  if(crypto.randomUUID)return crypto.randomUUID();
  const bytes=crypto.getRandomValues(new Uint8Array(16));bytes[6]=(bytes[6]&15)|64;bytes[8]=(bytes[8]&63)|128;
  const hex=[...bytes].map(b=>b.toString(16).padStart(2,'0')).join('');return [hex.slice(0,8),hex.slice(8,12),hex.slice(12,16),hex.slice(16,20),hex.slice(20)].join('-');
}
function option(value,text,current) {return `<option value="${esc(value)}" ${current===value?'selected':''}>${esc(text)}</option>`;}
function setText(element, value) {
  if (element.textContent !== value) element.textContent = value;
}
let noticeTimer;
function notice(text='',error=false) {
  clearTimeout(noticeTimer);
  setText($('#error-notice'), error ? text : '');
  $('#error-detail').hidden=!error || !text;
  setText($('#notice'), error ? '' : text);
  $('#notice').title=error ? '' : text;
  if (text && !error) noticeTimer=setTimeout(()=>setText($('#notice'),''),4000);
}
function serviceFetch(path,body) {
  const headers = body===undefined ? {} : {'Content-Type':'application/json','X-CSRF-Token':csrf};
  let payload;
  if (path==='profiles/benefit-onepage') {
    // Send the File directly. The ordinary workbook tools use size-limited JSON batches.
    payload=body.file;
    headers['Content-Type']='application/octet-stream';
    headers['X-Benefit-Filename']=encodeURIComponent(payload.name);
    headers['X-Benefit-Modified']=String(payload.lastModified);
    headers['X-Benefit-Revision']=String(body.revision);
    if (body.owner) headers['X-Benefit-Owner']=encodeURIComponent(body.owner);
  } else if (body!==undefined) payload=JSON.stringify(body);
  if (window.parent !== window) {
    const identity = frameAccount?.current;
    if (!identity) throw Error('等待门户账号。');
    headers['Sop-Frame-Identity'] = encodeURIComponent(JSON.stringify(identity));
  }
  return fetch('api/'+path,{method:body===undefined?'GET':'POST',headers,body:payload});
}
function responseError(response) {
  const detail={
    401:'登录已失效，请重新打开工作台',403:'请确认工作台账号和访问权限',
    413:'文件或数据过大，请缩小范围后重试',502:'工作台暂时无法连接车型配置',
    503:'服务暂不可用，请稍后重试',504:'响应超时，请先核对最新数据'
  }[response.status] || '服务返回异常，请核对最新数据后重试';
  return Object.assign(new Error(detail+'（HTTP '+response.status+'）'),{status:response.status});
}
async function responseData(response) {
  try {
    const result=await response.json();
    if(result && typeof result==='object')return result;
  }catch{}
  throw responseError(response);
}
async function api(path,body) {
  const response=await serviceFetch(path,body);
  const result=await responseData(response);
  if(!response.ok) throw Object.assign(new Error(result.error||'请求失败'),{status:response.status,details:result});
  return result;
}
async function writeApi(path, body) {
  if (readonly || !csrf) throw Error('当前无法写入');
  if (sessionUser) return api(path, body);
  const owner = ($('#dialog[open] #write-owner') || $('#owner')).value.trim();
  if (!owner) throw Error('请填写维护人');
  const result = await api(path, {...body, owner});
  $('#owner').value = owner;
  try { localStorage.setItem('vehicle-config-owner', owner); } catch { /* The save has succeeded. */ }
  return result;
}
// Disable all live inputs for the entire request, including dialogs. Never let a save response replace newer edits.
function flags() {
  document.querySelectorAll('[data-request-disabled]').forEach(e=>{e.disabled=e.dataset.requestDisabled==='true';delete e.dataset.requestDisabled;});
  const editor=draftControls(), ready=editor.ready(), history=tab==='history';
  $('#save').disabled=readonly || history || !ready || !editor.isDirty();
  $('#publish').disabled=readonly || !csrf || !publishGroups.some(({editor})=>!editor.ready() || editor.hasPendingPublish());
  for(const id of ['save','undo','redo']) $('#'+id).hidden=history;
  const excelReady=tab==='schedule' && scheduleToolsAvailable
    ?campaignEditor.ready() && typeof productProfiles!=='undefined' && productProfiles.ready():ready;
  $('#import').disabled=history || readonly || !excelReady;
  $('#publish').hidden=tab==='demand';
  $('#save').classList.toggle('primary',tab==='demand');
  setText($('#save'),tab==='demand'?'保存要货计划':'保存草稿');
  $('#benefit-import').hidden=readonly || !scheduleToolsAvailable || typeof productProfiles==='undefined';
  $('#benefit-import').disabled=readonly || !campaignEditor.ready() || typeof productProfiles==='undefined' || !productProfiles.ready();
  $('#benefit-clear').hidden=!canClearBenefits || $('#benefit-import').hidden;
  $('#benefit-clear').disabled=$('#benefit-clear').hidden || $('#benefit-import').disabled;
  $('#export').disabled=$('#template').disabled=history || !excelReady;
  $('#clear-filters').disabled=!hasActiveFilters();
  $('#undo').disabled=readonly || history || !editor.canUndo();
  $('#redo').disabled=readonly || history || !editor.canRedo();
  updateDraftStatus();
  $('#reload').disabled=busy;
  if (csrf) setText($('#reload'),history?'刷新记录':tab==='demand'?'重新载入':'重新载入草稿');
  else if (!busy) setText($('#reload'),'重新连接');
  document.body.setAttribute('aria-busy',String(busy));
  if(busy) document.querySelectorAll('button,input,select,textarea').forEach(e=>{e.dataset.requestDisabled=String(e.disabled);e.disabled=true;});
}
let showProgress=false, progressLabel='正在载入…';
function updateDraftStatus() {
  let state, kind;
  if (showProgress) { state=progressLabel; kind='busy'; }
  else if (!csrf) { state=busy?'正在载入…':'未载入'; kind=busy?'busy':'error'; }
  else if (readonly) { state=readonlyStatus; kind='readonly'; }
  else if (tab==='demand') {
    kind=!demandEditor.ready()?'error':demandEditor.isDirty()?'dirty':'clean';
    state=kind==='error'?'未载入':kind==='dirty'?demandEditor.count()+' 项未保存':'无未保存修改';
  }
  else if (publishGroups.some(({editor})=>editor.isDirty())) { state='有未保存修改'; kind='dirty'; }
  else if (publishGroups.some(({editor})=>!editor.ready())) { state='草稿未完整载入'; kind='pending'; }
  else if (publishGroups.some(({editor})=>editor.hasPendingPublish())) { state='待发布'; kind='pending'; }
  else { state='无待发布变更'; kind='clean'; }
  if (tab!=='demand' && !showProgress && campaignEditor.hasPendingProjection()) {
    state+=' · 报表数据待同步';
    if (kind==='clean') kind='pending';
  }
  const label=(tab==='demand'?'要货计划 · ':'配置草稿 · ')+state;
  const statusEl=$('#status');
  setText(statusEl,label);
  statusEl.title=label;
  statusEl.dataset.state=kind;
}
async function run(fn, label='正在处理…') {
  if(busy)return;
  busy=true;
  progressLabel=label;
  const focused=document.activeElement;
  const progress=setTimeout(()=>{showProgress=true;updateDraftStatus();},180);
  flags();
  try {await fn();} catch(e) {if($('#dialog').open)$('#dialog-error').textContent=e.message; else notice(e.message,true);}
  finally {
    clearTimeout(progress);
    showProgress=false;busy=false;flags();
    // Disabling the focused input can send the keyboard to the document body.
    if (document.activeElement===document.body || document.activeElement===$('#dialog')) {
      if ($('#dialog').open) {
        const owner=$('#write-owner');
        (owner?.required && !owner.value.trim() ? owner : $('#cancel')).focus({preventScroll:true});
      } else if (focused?.isConnected && !focused.disabled) {
        focused.focus({preventScroll:true});
      }
    }
  }
}
function renderKeepingScroll() {
  const scroll=$('#content .scroll');
  const top=scroll?.scrollTop, left=scroll?.scrollLeft;
  const active=document.activeElement?.dataset;
  const selector=active?.ruleId?`[data-rule-action="${CSS.escape(active.ruleAction)}"][data-rule-id="${CSS.escape(active.ruleId)}"]`:'';
  render();
  if(selector)$('#content')?.querySelector(selector)?.focus({preventScroll:true});
  if(top||left)$('#content .scroll')?.scrollTo(left,top);
}
// Rule tables may also reference generations outside the reporting schedule.
function allProductNames() {
  if(tab==='demand')return demandEditor.names();
  const names=campaignEditor.modelNames();
  if (view==='rivals') return productProfiles.filterNames(names);
  if (view==='benefits') return productProfiles.benefitModelNames(names);
  if (view==='events') return productProfiles.namesFor('events',undefined,names);
  if (isRuleView()) names.push(...orderRules.modelNames());
  return [...new Set(names.map(campaignEditor.displayName))];
}
function filters() {
  const products=allProductNames();
  model=campaignEditor.displayName(model);
  const stores=view==='channelStores';
  for (const select of [$('#model'),$('#year')]) select.closest('label').hidden=stores;
  const present=new Set(stores?vehicleBrands:products.map(productBrand));
  if (view==='events') for (const name of productProfiles.eventBrands()) present.add(name);
  const brands=[...vehicleBrands,'其他'].filter(b=>present.has(b));
  if (!present.has(brand)) brand='';
  updateOptions($('#brand'),option('','全部品牌','')+brands.map(b=>option(b,b,'')).join(''),brand);
  const names=products.filter(matchesBrand);
  if (!names.includes(model)) model='';
  const yearNames=tab==='demand'?names:campaignEditor.reportStages().filter(stage=>matchesBrand(stage.model)).flatMap(stage=>[stage.model,stage.secondary]).concat(isRuleView()?orderRules.yearNames():[],names);
  const years=[...new Set(yearNames.map(modelYear).filter(Boolean))].sort().reverse();
  if (!years.includes(year)) year='';
  updateOptions($('#year'),option('','全部年款','')+years.map(y=>option(y,y+'款','')).join(''),year);
  updateOptions($('#model'),option('','全部车型','')+names.map(n=>option(n,n,'')).join(''),model);
  const count=(stores?[brand,searchValue()]:[brand,model,year,searchValue()]).filter(Boolean).length;
  setText(filterToggle,count?'筛选 · '+count:'筛选');
}
const renderedOptions=new WeakMap();
function updateOptions(select, html, value) {
  if(renderedOptions.get(select)!==html) {
    select.innerHTML=html;
    renderedOptions.set(select,html);
  }
  if(select.value!==value) select.value=value;
}
const reduceMotion = matchMedia('(prefers-reduced-motion: reduce)');
let viewAnimation;
reduceMotion.addEventListener('change', () => { if (reduceMotion.matches) viewAnimation?.cancel(); });
function revealView() {
  const content = $('#content');
  const ongoing = viewAnimation?.playState === 'running';
  const from = ongoing ? getComputedStyle(content).opacity : '0.82';
  viewAnimation?.cancel();
  if (reduceMotion.matches || !content.animate) return;
  const style = getComputedStyle(content);
  viewAnimation = content.animate([{opacity:from},{opacity:1}], {
    duration: parseFloat(style.getPropertyValue('--motion-view')),
    easing: style.getPropertyValue('--ease-out').trim(),
  });
}
function switchView(nextTab, nextView=sections[nextTab]?.[0], {refresh=true}={}) {
  if(!sections[nextTab]?.includes(nextView) || tab===nextTab && view===nextView)return;
  clearTimeout(searchTimer);
  cancelAnimationFrame(searchFrame);
  const content=$('#content');
  delete content.dataset.historyView;
  content.removeAttribute('aria-busy');
  tab=nextTab;
  view=nextView;
  page=1;
  $('#search').value=searchValue();
  notice();
  render();
  revealView();
  if(tab==='demand' && !demandEditor.isDirty())return run(demandEditor.load,'正在读取要货计划…');
  if(view==='benefits' && refresh) return run(async()=>{
    await productProfiles.refreshBenefits();
    if (!readonly && !orderRules.ready()) await orderRules.load();
    await productProfiles.reviewBenefits();
  },'正在读取购车权益…');
  if(tab!=='history' && !activeEditor().ready())run(activeEditor().load,'正在读取数据…');
}
function updateScrollHints(row) {
  if (!row || row.hidden) return;
  row.toggleAttribute('data-scroll-left', row.scrollLeft > 2);
  row.toggleAttribute('data-scroll-right', row.scrollLeft + row.clientWidth < row.scrollWidth - 2);
}
function revealActiveTab(row) {
  const active = row.querySelector('.active');
  if (active && row.scrollWidth > row.clientWidth) {
    const bounds = row.getBoundingClientRect();
    const item = active.getBoundingClientRect();
    if (item.left < bounds.left) row.scrollLeft += item.left - bounds.left;
    else if (item.right > bounds.right) row.scrollLeft += item.right - bounds.right;
  }
  updateScrollHints(row);
}
const nav = $('header nav');
const toolsButton = $('#data-tools');
const toolsPanel = $('#data-tools-panel');
function showDataTools(open) {
  toolsPanel.hidden = !open;
  toolsButton.setAttribute('aria-expanded', String(open));
}
toolsButton.onclick = () => showDataTools(toolsPanel.hidden);
toolsButton.parentElement.addEventListener('keydown', event => {
  if (event.key === 'Escape' && !toolsPanel.hidden) {
    event.preventDefault();
    showDataTools(false);
    toolsButton.focus();
  }
});
toolsButton.parentElement.addEventListener('focusout', event => {
  if (!toolsButton.parentElement.contains(event.relatedTarget)) showDataTools(false);
});
document.addEventListener('click', event => {
  if (!toolsPanel.hidden && !toolsButton.parentElement.contains(event.target)) showDataTools(false);
});
const filterToggle = $('.mobile-filter-toggle');
filterToggle.onclick = () => {
  filterToggle.setAttribute('aria-expanded', String(filterToggle.getAttribute('aria-expanded') !== 'true'));
};
const viewTabs = $('#view-tabs');
function updateExcelActions() {
  const scope = excelLabels[tab];
  for (const [id, description] of [
    ['template', '下载' + scope + '模板（Excel）'],
    ['import', '导入' + scope + '（Excel）'],
    ['export', '导出' + scope + '（Excel）'],
  ]) {
    const button = $('#' + id);
    button.title = tab==='history' ? '变更记录不支持'+button.textContent.trim() : description;
    button.setAttribute('aria-label', id==='import'?'导入':button.title);
  }
}
const tabSizes = new ResizeObserver(entries => entries.forEach(entry => revealActiveTab(entry.target)));
tabSizes.observe(nav);
tabSizes.observe(viewTabs);
nav.addEventListener('scroll', () => updateScrollHints(nav), {passive:true});
viewTabs.addEventListener('scroll', () => updateScrollHints(viewTabs), {passive:true});
function render() {
  filters();
  if (nav.dataset.active !== tab) {
    updateExcelActions();
    nav.querySelectorAll('[data-tab]').forEach(b=>{b.classList.toggle('active',b.dataset.tab===tab);b.setAttribute('aria-current',b.dataset.tab===tab?'page':'false');});
    nav.dataset.active = tab;
    viewTabs.hidden = sections[tab].length === 1;
    viewTabs.innerHTML = viewTabs.hidden ? '' : sections[tab].map(t => `<button id="view-${t}" data-view="${t}">${viewLabels[t]}</button>`).join('');
    revealActiveTab(nav);
  }
  if (viewTabs.dataset.active !== view) {
    for (const button of viewTabs.children) {
      const active = button.dataset.view === view;
      button.classList.toggle('active', active);
      button.setAttribute('aria-pressed', String(active));
    }
    viewTabs.dataset.active = view;
    viewTabs.closest('section').setAttribute('aria-labelledby',viewTabs.hidden ? 'tab-'+tab : 'view-'+view);
    revealActiveTab(viewTabs);
  }
  updateScrollHints(nav);
  updateScrollHints(viewTabs);
  if(tab==='demand') demandEditor.render();
  else if(isCampaignView()) campaignEditor.render(view,searchValue());
  else if(isProfileView()) productProfiles.render();
  else if(isRuleView()) orderRules.render(view,searchValue());
  else {
    $('#actions').replaceChildren();
    renderHistory(searchValue());
  }
  flags();
}
function paginator(total, rowsPerPage=pageSize) {
  const pages=Math.max(1,Math.ceil(total/rowsPerPage));page=Math.min(page,pages);
  $('#pagination').innerHTML=pages>1?`<span>第 ${page} / ${pages} 页</span><button data-page="${page-1}" ${page===1?'disabled':''}>上一页</button><button data-page="${page+1}" ${page===pages?'disabled':''}>下一页</button>`:'';
  return [(page-1)*rowsPerPage,page*rowsPerPage];
}
const historyValue=v=>Array.isArray(v)?v.filter(x=>x!=null).join('、'):v==null || v===''?'—':v;
function historyList(source,changes) {
  const lines=changes.map(change=>{
    if (source==='campaign') return campaignEditor.historyLine(change);
    if (source==='rules') return orderRules.historyLine(change);
    const [section,item,action,field,before,after]=change;
    const subject=field==='权益内容' ? item.split(' · ')[0] : item;
    const detail=field==='车系' ? action+'车系' : `${field} ${historyValue(before)} → ${historyValue(after)}`;
    return [`${section} · ${subject}`,detail];
  });
  const common=lines.length>1 && lines.every(([subject])=>subject===lines[0][0]);
  const list=lines.map(([subject,detail])=>
    `<li>${common?'':`<strong>${esc(subject)}</strong> `}${esc(detail)}</li>`).join('');
  return `${common?`<strong>${esc(lines[0][0])}</strong>`:''}<ul class="history-changes">${list}</ul>`;
}
function historyTitle(source,changes) {
  if (source==='rules') return '订单规则';
  if (source==='profiles') return '车型资料';
  return changes?.some(row=>row[0]===viewLabels.channelStores) ? '车型资料与填报' : '日程与填报';
}
function historyPreview({source,id,preview}) {
  if (!preview) return preview===null?'详情暂不可用':'—';
  const {changes,total}=preview;
  if (!total) return '—';
  const first=historyList(source,changes);
  if (total===changes.length) return first;
  return first+`<details class="history-more" data-source="${esc(source)}" data-id="${esc(id)}" data-skip="${changes.length}">
    <summary><span>展开其余 ${total-changes.length} 项变更</span><span>收起变更</span>（共 ${total} 项）</summary>
    <div></div><button type="button" class="link" data-load-changes="1">加载更多</button></details>`;
}
async function loadHistoryChanges(button) {
  const details=button.closest('details');
  const {source,id,skip}=details.dataset;
  const n=Number(button.dataset.loadChanges);
  if (button.disabled) return;
  button.disabled=true;
  button.textContent='正在读取…';
  try {
    const {changes,hasMore}=await api(source+'/history/'+id+'?page='+n);
    if (!details.isConnected) return;
    const extra=n===1?changes.slice(Number(skip)):changes;
    details.querySelector('div').insertAdjacentHTML('beforeend',historyList(source,extra));
    button.dataset.loadChanges=String(n+1);
    button.hidden=!hasMore;
    button.textContent='加载更多';
  } catch {
    button.textContent='读取失败，重试';
  } finally {
    button.disabled=false;
  }
}
$('#content').addEventListener('toggle',event=>{
  const details=event.target;
  if (details.open && details.matches('.history-more')) {
    const first=details.querySelector('[data-load-changes="1"]');
    if (first) loadHistoryChanges(first);
  }
},true);
let historyRequest=0;
async function renderHistory(search=searchValue(),notifyRefresh=false) {
  const request=++historyRequest, requestedView=view;
  if (notifyRefresh) notice();
  const content=$('#content');
  content.setAttribute('aria-busy','true');
  if(content.dataset.historyView!==requestedView) {
    $('#count').textContent='';
    $('#pagination').replaceChildren();
    content.textContent='正在读取变更记录…';
    content.dataset.historyView=requestedView;
  }
  try {
    const result=await api('change-history?'+new URLSearchParams({page,q:search,preview:1}));
    if(request!==historyRequest || view!==requestedView)return;
    page=result.page;
    paginator(result.total);
    $('#count').textContent=result.total ? `${result.total} 条记录` : '';
    const rows=result.history.map(record=>{
      const rules=record.source==='rules';
      const action=rules?`data-rule-action="history" data-rule-id="${esc(record.id)}"`:
        `data-history-source="${esc(record.source)}" data-history-id="${esc(record.id)}"`;
      const link=`<button class="link" ${action}>查看差异</button>`;
      const time=new Date(record.time).toLocaleString('sv-SE');
      return `<tr><td>${historyTitle(record.source,record.preview?.changes)} <small>#${esc(record.id)}</small></td>
        <td>${esc(record.kind)}${link}</td><td>${esc(record.actor)}</td><td>${esc(time)}</td><td>${historyPreview(record)}</td></tr>`;
    });
    const empty=hasActiveFilters()?'<strong>没有匹配的变更记录</strong><button type="button" data-clear>重置筛选</button>':'<strong>暂无变更记录</strong>';
    content.innerHTML=rows.length?`<div class="scroll"><table class="history-table"><thead><tr><th>来源</th><th>变更</th><th>操作人</th><th>时间</th><th>详情</th></tr></thead><tbody>${rows.join('')}</tbody></table></div>`:`<div class="empty">${empty}</div>`;
    if (notifyRefresh) notice('已刷新变更记录');
  } catch(error) {
    if(request!==historyRequest || view!==requestedView)return;
    $('#count').textContent='';
    $('#pagination').replaceChildren();
    content.textContent=error.status===404?'请重启车型配置服务后刷新记录。':error.message;
  } finally {
    if(request===historyRequest && view===requestedView)content.removeAttribute('aria-busy');
  }
}
async function showHistoryDetails(button) {
  const {historySource:source,historyId:id,detailPage='1'}=button.dataset;
  const n=Number(detailPage);
  const {changes,hasMore}=await api(source+'/history/'+id+'?page='+n);
  const value=historyValue;
  const hasDiffValue=v=>Array.isArray(v)?v.some(x=>x!=null && x!==''):v!==null && v!==undefined && v!=='';
  const rows=changes.map(([section,item,action,field,before,after])=>
    `<tr><td>${esc(section)} · ${esc(action)}<small>${esc(item)}</small></td><td>${esc(source==='campaign' && section!==viewLabels.channelStores?campaignEditor.fieldLabel(field):field)}</td><td${hasDiffValue(before)?' class="diff-before"':''}>${esc(value(before))}</td><td${hasDiffValue(after)?' class="diff-after"':''}>${esc(value(after))}</td></tr>`).join('');
  const nav=(p,label,disabled)=>`<button data-history-source="${esc(source)}" data-history-id="${esc(id)}" data-detail-page="${p}" ${disabled?'disabled':''}>${label}</button>`;
  const pages=n>1 || hasMore ? `<div class="pagination">${nav(n-1,'上一页',n===1)}第 ${n} 页${nav(n+1,'下一页',!hasMore)}</div>` : '';
  modal(historyTitle(source,changes)+' #'+id, rows?
    `<div class="scroll"><table class="diff"><thead><tr><th>变更项目</th><th>字段</th><th>修改前</th><th>修改后</th></tr></thead><tbody>${rows}</tbody></table></div>${pages}`:
    '<div class="empty">没有字段变更</div>');
  $('#cancel').textContent='关闭';
}
let initialForm=null, discardPrompt=null, lastOpener='', returnFocus='';
document.addEventListener('click',event=>{
  const button=event.target.closest('button');
  if(!button||button.closest('dialog'))return;
  if(toolsPanel.contains(button)){lastOpener='#data-tools';return;}
  const attrs=button.getAttributeNames().filter(name=>name.startsWith('data-')&&name!=='data-request-disabled');
  lastOpener=button.id?'#'+CSS.escape(button.id):attrs.map(name=>`[${name}="${CSS.escape(button.getAttribute(name))}"]`).join('');
},true);
$('#dialog').addEventListener('close',()=>{
  if (!$('#dialog').open) confirmAction=null;
  if($('#dialog').open||document.activeElement!==document.body&&!$('#dialog').contains(document.activeElement))return;
  const opener=returnFocus ? $(returnFocus) : null;
  (opener?.getClientRects().length&&!opener.disabled?opener:$('#view-tabs .active') || nav.querySelector('.active'))?.focus({preventScroll:true});
});
function formSnapshot() {
  const form=$('#dialog-body form:not([data-save-conflicts])');
  return form?JSON.stringify([...new FormData(form)]):null;
}
function hasFormInput() {
  return $('#dialog').open && initialForm!==null && initialForm!==formSnapshot();
}
function closeOrKeepEditing() {
  if(busy)return;
  if(discardPrompt){
    $('#dialog-title').textContent=discardPrompt.title;
    $('#confirm').textContent=discardPrompt.confirm;
    $('#confirm').disabled=discardPrompt.disabled;
    $('#confirm').classList.toggle('danger', Boolean(discardPrompt.danger));
    $('#confirm').classList.toggle('primary', !discardPrompt.danger);
    $('#cancel').textContent='取消';
    $('#dialog-body').hidden=$('#dialog-error').hidden=false;
    const focus=discardPrompt.focus;
    discardPrompt=null;
    (focus?.isConnected?focus:$('#dialog-body form input, #dialog-body form select, #dialog-body form textarea'))?.focus();
  }else if(hasFormInput()){
    discardPrompt={title:$('#dialog-title').textContent, confirm:$('#confirm').textContent,
      disabled:$('#confirm').disabled, danger:$('#confirm').classList.contains('danger'), focus:$('#dialog-body form :focus')};
    $('#dialog-title').textContent='放弃尚未应用的输入？';
    $('#dialog-body').hidden=$('#dialog-error').hidden=true;
    $('#confirm').textContent='放弃输入';
    $('#confirm').disabled=false;
    $('#confirm').classList.remove('danger');
    $('#confirm').classList.add('primary');
    $('#cancel').textContent='继续编辑';
    $('#cancel').focus();
  }else $('#dialog').close();
}
function modal(title,html,action,label='确定',options={}) {
  discardPrompt=null;
  $('#dialog-body').hidden=$('#dialog-error').hidden=false;
  $('#cancel').textContent='取消';
  $('#dialog-body').onchange=null;$('#dialog-title').textContent=title;$('#dialog-body').innerHTML=html;$('#dialog-error').textContent='';confirmAction=action;
  $('#confirm').textContent=label;$('#confirm').hidden=!action;$('#confirm').disabled=false;
  $('#confirm').classList.toggle('danger', Boolean(options.danger));
  $('#confirm').classList.toggle('primary', !options.danger);
  initialForm=formSnapshot();
  if(!$('#dialog').open){returnFocus=lastOpener;$('#dialog').showModal();}flags();
  const form=$('#dialog-body form');
  if(form){
    const controls=[...form.querySelectorAll('input:not([type=checkbox],[type=hidden],:disabled),select:not(:disabled),textarea:not(:disabled)')];
    (controls.find(control=>control.required&&!control.value)||controls[0])?.focus();
  }
}
function writeModal(title,html,action,label) {
  if (action) {
    const owner = sessionUser || $('#owner').value.trim();
    html += '<label>本次维护人<input id="write-owner" maxlength="100" value="' + esc(owner) + '" ' + (sessionUser?'readonly':'required') + '></label>';
  }
  modal(title,html,action,label);
  if (action && !sessionUser && !$('#write-owner').value) $('#write-owner').focus();
}

async function refreshAfterPublication(results) {
  const groups = publishGroups.filter(({editor})=>!editor.isDirty());
  const loads = await Promise.allSettled(groups.map(({editor})=>editor.load()));
  if (tab==='history') await renderHistory();
  else renderKeepingScroll();
  const messages = results.map(result=>result.message);
  loads.forEach((load,index)=>{
    if (load.status==='rejected') messages.push(groups[index].title+'刷新失败：'+load.reason.message);
  });
  notice(messages.join('。'), loads.some(load=>load.status==='rejected') || results.some(result=>result.warning));
}

async function reviewPublication(groups=publishGroups, completed=[], previousOwner='') {
  async function prepare(group, scheduleReview) {
    try {
      if (!group.editor.ready()) await group.editor.load();
      const preview = await group.editor.preparePublish(scheduleReview);
      return preview ? {title:group.title, ...preview, group} : null;
    } catch (error) {
      return {group,title:group.title,html:`<p class="error">${esc(error.message)}</p>`,publish:null};
    }
  }
  const schedule = groups.find(group=>group.editor===campaignEditor);
  const scheduleReview = schedule && prepare(schedule);
  const prepared = await Promise.all(groups.map(group=>group===schedule ? scheduleReview : prepare(group,scheduleReview)));
  const deferred = prepared.find(item=>item?.deferred)?.deferred;
  const pending = prepared.filter(item=>item && (!item.deferred || item.publish));
  if (deferred && !pending.length && !previousOwner) {
    return deferred.open(async next=>{
      // Keep save and undo available if publication was opened from the schedule.
      productProfiles.replace(next,view==='schedule'?scheduleExcel.nextStep(true):undefined);
      await reviewPublication(groups,completed,previousOwner);
      return false;
    });
  }
  const sections = pending.map(({title,html})=>`<section><h3>${esc(title)}</h3>${html}</section>`).join('');
  const excluded = deferred ? `<p class="muted">购车权益 · ${esc(deferred.reason)}，本次不发布</p>` : '';
  const receipt = completed.map(result=>`<p>${esc(result.message)}</p>`).join('');
  if (!pending.length) {
    if (previousOwner) await refreshAfterPublication(completed);
    modal('发布', receipt + (excluded || '<p>当前没有待发布的变更。</p>'));
    $('#cancel').textContent='关闭';
    return;
  }

  async function publish() {
    const owner = $('#write-owner').value.trim();
    if (!owner) {
      throw Error('请填写维护人');
    }
    const results = [...completed];
    for (const [index, item] of pending.entries()) {
      try {
        const warning = await item.publish();
        results.push({message:item.title+'已发布'+(warning?'。'+warning:''), warning});
      } catch (error) {
        const remaining = pending.slice(index).map(step=>step.group);
        const details = [
          ...results.map(result=>`<p>${esc(result.message)}</p>`),
          `<p class="error">${esc(item.title)}：${esc(error.message)}</p>`,
          ...pending.slice(index+1).map(step=>`<p>${esc(step.title)}尚未执行</p>`),
        ].join('');
        modal('发布结果', details, async () => {
          await reviewPublication(remaining, results, owner);
          return false;
        }, '重新核对');
        $('#cancel').textContent='关闭';
        return false;
      }
    }
    await refreshAfterPublication(results);
  }
  const valid = pending.every(item=>item.publish);
  writeModal('核对发布变更', receipt+excluded+sections, valid ? publish : null, '确认发布');
  for (const item of pending) item.mount?.();
  if (valid && previousOwner && !sessionUser) $('#write-owner').value=previousOwner;
  if (!valid) $('#cancel').textContent='关闭';
}
function formSelect(field,values,current,mandatory=false) {return `<select name="${field}" ${mandatory?'required':''}>${option('','请选择',current)+values.map(([id,text])=>option(id,text,current)).join('')}</select>`;}
async function download(path,body,filename) {
  const response=await serviceFetch(path,body);
  if (!response.ok) {
    const result=await responseData(response);
    throw Object.assign(new Error(result.error || '下载失败'),{status:response.status,details:result});
  }
  if(response.headers.get('content-type')?.includes('text/html') || response.status===204)throw responseError(response);
  const url=URL.createObjectURL(await response.blob()),a=document.createElement('a');a.href=url;a.download=filename;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);
}
function fileBase64(file) {return new Promise((resolve,reject)=>{const reader=new FileReader();reader.onload=()=>resolve(String(reader.result).split(',')[1]);reader.onerror=()=>reject(Error('读取文件失败：'+file.name));reader.readAsDataURL(file);});}
async function encodeWorkbooks(files) {
  if(files.length>10)throw Error('每批最多 10 个 Excel 文件');
  if(files.some(f=>!f.name.toLowerCase().endsWith('.xlsx')))throw Error('请选择 .xlsx 文件');
  if(files.reduce((n,f)=>n+f.size,0)>5_500_000)throw Error('本批文件总大小不能超过 5.5 MB');
  return Promise.all(files.map(async f=>({name:f.name,content:await fileBase64(f)})));
}
$('#confirm').onclick=()=>{
  if(discardPrompt){discardPrompt=null;$('#dialog').close();return;}
  const form=$('#dialog-body form');if(form&&!form.reportValidity())return;
  const values=form?new FormData(form):null;
  run(async()=>{if(confirmAction){$('#dialog-error').textContent='';const done=await confirmAction(values);if(done!==false)$('#dialog').close();}});
};
$('#close').onclick=$('#cancel').onclick=closeOrKeepEditing;
$('#dialog').addEventListener('cancel',e=>{e.preventDefault();closeOrKeepEditing();});
document.addEventListener('click',e=>{
  if(busy)return;const b=e.target.closest('button');if(!b)return;
  if(toolsPanel.contains(b)){
    showDataTools(false);
    toolsButton.focus({preventScroll:true});
  }
  if(b.id==='benefit-clear' && canClearBenefits) return run(confirmClearBenefits,'正在核对权益草稿…');
  if(b.hasAttribute('data-runtime'))return run(async()=>{
    const info=await api('runtime');
    const rows=[['数据目录',info.data_dir,info.sources.data_dir],
      ['车型资料、小订首销填报数据库',info.campaign_db],
      ['电池与选配、代际规则数据库',info.rules_db],
      ['Excel 导出',info.excel]];
    if(info.release.version)rows.push(['运行包版本',info.release.version],['构建提交',info.release.gitCommit||'旧包未记录',info.release.sourceDirty?'含未提交修改':'']);
    modal('运行路径','<dl>'+rows.map(([label,value,source])=>`<dt>${esc(label)}</dt><dd>${esc(value)} ${source?'（'+esc(source)+'）':''}</dd>`).join('')+'</dl>');
  });
  if(b.dataset.tab)return switchView(b.dataset.tab);
  if(b.dataset.view)return switchView(tab,b.dataset.view);
  if(b.dataset.profileAction && isProfileView())return productProfiles.handle(b);
  if(b.dataset.campaignAction && isCampaignView())return campaignEditor.handle(b);
  if(b.dataset.ruleAction && (isRuleView() || tab==='history'))return orderRules.handleClick(b,view);
  if(b.dataset.historySource && tab==='history')return run(()=>showHistoryDetails(b));
  if(b.dataset.loadChanges && tab==='history')return loadHistoryChanges(b);
  if(b.dataset.page){page=Number(b.dataset.page);render();}
  if(b.hasAttribute('data-clear'))resetFilters();
});
const hasActiveFilters=()=>Boolean(brand || (view!=='channelStores' && (model || year)) || searchValue() || (view==='rivals' && typeof productProfiles!=='undefined' && productProfiles.hasLocalFilter?.()));
function resetFilters() {
  brand=''; model=''; year='';
  queries[searchScope()]='';
  $('#search').value='';
  if (typeof productProfiles!=='undefined' && productProfiles.resetLocalFilters) productProfiles.resetLocalFilters();
  page=1;
  render();
}
$('#clear-filters').onclick=resetFilters;
$('#brand').onchange=e=>{brand=e.target.value;page=1;render();};
$('#model').onchange=e=>{model=e.target.value;page=1;render();};
$('#year').onchange=e=>{year=e.target.value;page=1;render();};
let searchTimer, searchFrame;
function updateSearch() {
  if(busy)return;
  const value=$('#search').value.trim();
  queries[searchScope()]=value;
  page=1;
  clearTimeout(searchTimer);
  cancelAnimationFrame(searchFrame);
  if (tab==='history') {
    historyRequest++;
    searchTimer=setTimeout(render,120);
  } else {
    searchFrame=requestAnimationFrame(render);
  }
}
$('#search').oninput=e=>{if(!e.isComposing)updateSearch();};
$('#search').addEventListener('compositionend',updateSearch);
$('#save').onclick=()=>{
  if(tab==='demand')return run(demandEditor.save,'正在核对要货计划…');
  const editor=draftControls();
  if (!sessionUser && !$('#owner').value.trim()) writeModal('保存草稿','',editor.save,'保存草稿');
  else run(editor.save,'正在保存草稿…');
};
$('#error-detail').onclick=()=>modal('操作未完成',`<p class="error">${esc($('#error-notice').textContent)}</p>`);
$('#publish').onclick=()=>run(()=>reviewPublication(),'正在核对发布差异…');
$('#reload').onclick=()=>{
  if (!csrf) return run(async()=>{await start(); notice('已重新连接');},'正在连接…');
  if (tab==='demand') {
    if (!demandEditor.isDirty()) return run(demandEditor.load);
    return modal('放弃未保存的修改？','',demandEditor.load,'放弃修改并载入',{danger:true});
  }
  if (tab==='history') return run(()=>renderHistory(searchValue(),true),'正在刷新记录…');
  const editor=draftControls();
  const load=async()=>{
    await editor.load();
    notice(editor===campaignEditor && editor.hasPendingProjection()?'草稿已载入，报表数据仍待同步':'已重新载入草稿');
    if (view==='benefits' && await productProfiles.reviewBenefits()) return false;
  };
  if (!editor.isDirty()) return run(load,'正在重新载入草稿…');
  const title=editor!==activeEditor()?'车型资料':publishGroups.find(group=>group.editor===editor).title;
  modal('放弃未保存的修改？',`<p>「${esc(title)}」将恢复到最近保存的草稿。</p>`,load,'放弃修改并载入',{danger:true});
  $('#cancel').focus();
};
$('#undo').onclick=()=>draftControls().undo();
$('#redo').onclick=()=>draftControls().redo();
$('#export').onclick=()=>{
  if(tab==='schedule' && !scheduleToolsAvailable) return notice('重启车型配置服务后可导出车型资料。',true);
  run(excelTools(tab).openExport,'正在导出…');
};
$('#template').onclick=()=>run(excelTools(tab).template);
$('#demand-file').onchange=event=>{
  const [file]=event.target.files;
  event.target.value='';
  if (!file || busy || readonly) return;
  if (!/\.xlsx$/i.test(file.name) || file.name.startsWith('~$')) return notice('请选择 .xlsx 格式的要货计划表',true);
  if (!file.size || file.size>12*1024*1024) return notice('请选择不超过 12 MB 的要货计划表',true);
  run(async()=>{
    await previewDemand({filename:file.name,content:await fileBase64(file)});
  },'正在核对要货计划…');
};

async function previewDemand(workbook, revision=null) {
  const preview=await api('demand/preview',workbook);
  const stale=revision!==null && revision!==preview.demand_revision;
  if (stale && preview.imported>preview.changes.length)
    throw Error('要货计划已有更新，变更超过预览范围，请重新载入后核对');
  if (!preview.imported && !preview.created) {
    if ($('#dialog').open) $('#dialog').close();
    await demandEditor.load();
    notice('要货计划已是最新');
    return;
  }
  const rows=preview.changes.map(row=>`<tr><td>${esc(row.brand)} ${esc(row.model)}</td>
    <td>${esc(row.month)}</td><td>${esc(row.before ?? '—')}</td><td class="diff-after">${esc(row.after)}</td></tr>`).join('');
  const range=preview.imported>preview.changes.length ? `（显示前 ${preview.changes.length} 项）` : '';
  const models=preview.created ? `，新增 ${preview.created} 个 SOP 车型` : '';
  const source=revision===null?`<div class="file-list"><span>${esc(workbook.filename)}</span></div>`:'';
  const warning=stale?'<p class="error">要货计划已有更新，请核对最新差异。</p>':'';
  const summary=`${source}${warning}
    <p>更新 ${preview.imported} 项月度要货量${range}${models}</p>`;
  const table=rows ? `<div class="scroll"><table class="diff demand-preview"><thead><tr><th>车型</th><th>月份</th>
    <th>刷新前</th><th>刷新后</th></tr></thead><tbody>${rows}</tbody></table></div>` : '';
  writeModal('核对要货计划',summary+table,async()=>{
    try {
      const result=await writeApi('demand/confirm',{...workbook,revision:preview.demand_revision,proof:preview.proof});
      await demandEditor.afterSave();
      notice(result.replayed ? '本次要货计划已处理' : `要货计划已刷新 · 更新 ${result.imported} 项`);
    } catch (error) {
      if (error.status!==409) throw error;
      await previewDemand(workbook,revision);
      if ($('#dialog').open) $('#dialog-error').textContent='要货计划已有更新，请核对最新差异。';
      return false;
    }
  },revision===null?'确认导入':'确认保存');
}

async function confirmClearBenefits() {
  if (productProfiles.isDirty()) throw Error('请先保存车型资料草稿');
  await productProfiles.refreshBenefits();
  const revision=productProfiles.revision(), draft=productProfiles.editing();
  const matches=Object.keys(draft.benefitMatches || {}).length + Object.keys(draft.benefitModelMatches || {}).length +
    Object.values(draft.benefitVersionMatches || {}).reduce((count,entries)=>count+Object.keys(entries).length,0);
  modal('清空购车权益？',`<p>将清空所有周期的 <strong>${draft.benefits.length} 条</strong>草稿权益及一页纸导入记录。</p>
    <p class="muted">已发布版本、历史记录和 Excel 原件保留。</p>
    ${matches?`<label class="check-label"><input id="clear-benefit-matches" type="checkbox">同时清除权益匹配关系（${matches} 条）</label>`:''}`,
    async()=>{
      const clearMatches=$('#clear-benefit-matches')?.checked===true;
      const next=await writeApi('profiles/clear-benefits',{revision,clearMatches,confirm:true});
      productProfiles.accept(next);
      switchView('schedule','benefits',{refresh:false});
      notice('已清空购车权益及导入记录 · 草稿已保存');
    },'确认清空',{danger:true});
  $('#cancel').focus();
}

$('#benefit-import').onclick=()=>{
  if (productProfiles.isDirty()) return notice('请先保存车型资料草稿',true);
  $('#benefit-file').click();
};
$('#benefit-file').onchange=e=>{
  const [file]=e.target.files;
  e.target.value='';
  if (!file || readonly || busy) return;
  if (!/\.xls[xm]$/i.test(file.name) || file.name.startsWith('~$')) return notice('请选择 .xlsx 或 .xlsm 权益一页纸文件',true);
  const revision=productProfiles.revision();
  writeModal('导入权益一页纸','<div class="file-list"><span>'+esc(file.name)+'</span></div>',async()=>{
    const result=await writeApi('profiles/benefit-onepage',{file,revision});
    productProfiles.accept(result.state);
    switchView('schedule','benefits',{refresh:false});
    notice('已导入 '+result.count+' 条权益到草稿 · shared/权益/'+result.filename);
    if (await productProfiles.reviewBenefits()) return false;
  },'导入草稿');
};
$('#import').onclick=()=>{
  if(tab==='demand'){
    if(demandEditor.isDirty())return notice('请先保存或撤销修改，再导入要货计划',true);
    return $('#demand-file').click();
  }
  $('#file').multiple=tab==='generation' || tab==='options';
  $('#file').click();
};
$('#file').onchange=e=>{
  const files=[...e.target.files];e.target.value='';
  if(files.length)run(()=>excelTools(tab).importFiles(files),'正在预览导入…');
};
window.addEventListener('keydown',event=>{
  if(event.defaultPrevented||event.altKey||event.isComposing||!(event.ctrlKey||event.metaKey))return;
  const key=event.key.toLowerCase();
  if(key==='s'){
    event.preventDefault();
    if(!busy&&!$('#dialog').open&&!$('#save').disabled)$('#save').click();
    return;
  }
  if(busy||$('#dialog').open||event.target.isContentEditable)return;
  if(!event.target.closest('.demand-grid') && event.target.closest('textarea,input:not([type=checkbox])'))return;
  const action=key==='z'?(event.shiftKey?'redo':'undo'):key==='y'?'redo':'';
  if(action&&!$('#'+action).disabled){event.preventDefault();draftControls()[action]();}
});
window.addEventListener('beforeunload',e=>{
  if(frameAccount && !frameAccount.current)return;
  if(demandEditor.isDirty()||publishGroups.some(({editor})=>editor.isDirty())||hasFormInput()){e.preventDefault();e.returnValue='';}
});
async function start() {
  if (window.parent !== window && !frameAccount) throw Error('请重启车型配置服务后重新载入，核对门户账号。');
  if (frameAccount) await frameAccount.ready;
  let session;
  try {
    session=await api('session');
    scheduleToolsAvailable=true;
  } catch(error) {
    if (error.status!==404) throw error;
    if (frameAccount) throw Error('请重启车型配置服务后重新载入，核对门户账号。');
    session=await api('state');
  }
  if (!session.csrf) throw Error('无法确认操作人会话，请刷新后重试。');
  if (session.mode===undefined && session.canWrite===undefined) {
    if (frameAccount) throw Error('请重启车型配置服务后重新载入，核对门户账号。');
    readonly=true;
    readonlyStatus='只读 · 重启车型配置服务后可署名写入';
  } else {
    if (!['gateway','console'].includes(session.mode) || typeof session.canWrite!=='boolean')
      throw Error('无法确认操作人会话，请刷新后重试。');
    if (frameAccount && (!frameAccount.current || session.user !== frameAccount.current.account))
      throw Error('门户账号与服务端会话不一致。');
    sessionUser=typeof session.user==='string'?session.user.trim():'';
    canReviewTotals=session.canReviewTotals===true;
    canClearBenefits=session.canClearBenefits===true;
    if (session.mode==='gateway' && !sessionUser) throw Error('请从计划工作台打开「车型配置」，以当前门户账号进入。');
    const owner=$('#owner');
    owner.readOnly=Boolean(sessionUser);
    if (sessionUser) owner.value=sessionUser;
    else {
      try { owner.value=localStorage.getItem('vehicle-config-owner') || ''; } catch { owner.value=''; }
    }
    $('#owner-label').hidden=false;
    readonly=session.readonly || !session.canWrite;
  }
  csrf=session.csrf;
  render();
  if (readonly) {
    await campaignEditor.load();
    if (scheduleToolsAvailable && typeof productProfiles!=='undefined') await productProfiles.load();
  } else {
    const loads = await Promise.allSettled(publishGroups.map(group=>group.editor.load()));
    filters();
    const failures = loads.flatMap((result,index)=>result.status==='rejected'
      ? [publishGroups[index].title+'：'+result.reason.message] : []);
    if (failures.length) throw Error(failures.join('。'));
  }
}
run(start,frameAccount?'等待门户账号…':'正在载入…');
