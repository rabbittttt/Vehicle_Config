'use strict';

const campaignEditor = (() => {
  const draftName = '车型日程与填报草稿';
  const summaryName = '阶段汇总';
  const storeName = '渠道门店数';
  const dailyName = '小订进度';
  const summaryLabels = new Map(Object.entries({
    '小订转大定量':'总小转大', '直接大定量':'总直接大定', '大定量':'总大定',
    '小订后退定':'小订及首销期退订总数', '首销期净大定':'首销期留存大定',
    '小订后退定占比':'小订退订占比', '净大定率':'留存大定率',
  }));
  const fieldLabel = name => summaryLabels.get(name) ?? name;
  const reportMetrics = {
    dailyOrders:dailyName, smallOrderCancellations:'小订期退订进度', conversions:'小转大进度',
    directOrders:'直接大定进度', launchCancellations:'首销期退订进度',
  };
  const configSheetNames = new Set([summaryName, storeName, ...Object.values(reportMetrics)]);
  const isConfigSheet = sheet => configSheetNames.has(sheet.name);
  const smallOrderMetrics = new Set([dailyName, reportMetrics.smallOrderCancellations, reportMetrics.conversions]);
  const noSmallOrders = row => row[8]==='NA' && row[9]==='NA';
  const acceptsMetric = stage => !(stage.noSmallOrders && smallOrderMetrics.has(progressName));
  let saved, current;
  let edits = [], undo = [], redo = [];
  let uncertainPublish = null;
  let progressName = dailyName;

  const ready = () => Boolean(current?.available);
  const isDirty = () => edits.length > 0;
  const hasPendingProjection = () => Boolean(saved?.projectionPending);
  const sheet = name => current?.sheets.find(item => item.name === name);
  const reportingSheets = () => current.sheets.filter(info=>Object.values(reportMetrics).includes(info.name));
  const snapshot = ({sheets,channelStores,channelStoreChanges}) => ({sheets,channelStores,channelStoreChanges});
  async function draftRequest(path,changes,extra={},request=api) {
    const body={revision:saved.revision,viewToken:saved.viewToken,merge:true,edits:changes,...extra};
    try {
      return await request(path,body);
    } catch(error) {
      if (error.status!==409 || !error.details?.needsBase) throw error;
      return request(path,{...body,baseSheets:snapshot(saved)});
    }
  }

  function accept(result) {
    saved = current = result;
    uncertainPublish = null;
    edits = []; undo = []; redo = [];
    if (isCampaignView()) renderKeepingScroll();
    else flags();
  }
  function applyDisplayNames(names) {
    if (!names || typeof names !== 'object') return;
    if (saved) saved = {...saved, generationDisplayNames: names};
    if (current) current = {...current, generationDisplayNames: names};
    if (isCampaignView()) renderKeepingScroll();
    else flags();
  }
  async function load() { accept(await api('campaign/state')); }
  async function apply(changes,group) {
    if (!changes.length) return;
    const next = edits.concat(changes);
    const result = await draftRequest('campaign/preview',next);
    undo.push({offset:edits.length,group:group ?? scheduleExcel.nextStep()});
    if (undo.length > 30) undo.shift();
    redo = [];
    edits = next;
    current = result;
    renderKeepingScroll();
  }
  async function stepLocal(back) {
    const entry=(back?undo:redo).at(-1);
    if (!entry) return;
    const next = back ? edits.slice(0,entry.offset) : edits.concat(entry.changes);
    const result = next.length ? await draftRequest('campaign/preview',next) : saved;
    if (back) { redo.push({changes:edits.slice(entry.offset),group:entry.group}); undo.pop(); }
    else { undo.push({offset:edits.length,group:entry.group}); redo.pop(); }
    edits = next; current = result;
    renderKeepingScroll();
  }
  function conflictValue(value) {
    if (value===null || value===undefined || value==='') return '（空）';
    if (Array.isArray(value)) {
      if (value.every(date=>date==='NA')) return '无小订';
      return '开始 '+conflictValue(value[0])+'　结束 '+conflictValue(value[1]);
    }
    if (typeof value==='object') return conflictValue(value.value)+(value.manual?'（手动填报值）':'（自动回填）');
    return String(value);
  }
  function chooseConflicts(conflicts,previous,owner,retry) {
    const fields=conflicts.map((item,i)=>{
      const heading=[item.sheet,item.model,item.secondary,fieldLabel(item.field)].filter(Boolean).map(esc).join(' · ');
      const format=value=>item.profileTable ? productProfiles.conflictText(item,value) : conflictValue(value);
      const choice=(key,label,value)=>`<label><input type="radio" name="c${i}" value="${key}" required><span>${label}<strong>${esc(format(value))}</strong></span></label>`;
      if (item.structural) return `<fieldset data-save-conflict><legend>${heading}</legend>
        <p>${esc(conflictValue(item.current))}</p><p class="muted">我的修改　${esc(conflictValue(item.local))}</p>
        <label><input type="radio" name="c${i}" value="theirs" required>放弃此处修改</label></fieldset>`;
      return `<fieldset data-save-conflict><legend>${heading}</legend>
        <p class="muted">原值　${esc(format(item.base))}</p>
        ${choice('mine','保留我的值',item.local)}${choice('theirs','采用当前草稿值',item.current)}
      </fieldset>`;
    }).join('');
    writeModal('解决保存冲突',`<form data-save-conflicts>${fields}</form>`,values=>{
      const choices={...previous};
      conflicts.forEach((item,i)=>{choices[item.id]={choice:values.get('c'+i),current:item.current};});
      return retry(choices);
    },'保存所选结果');
    if (owner && !sessionUser) $('#write-owner').value=owner;
  }
  async function saveWithChoices(resolutions,profiles) {
    const owner=($('#dialog[open] #write-owner') || $('#owner')).value.trim();
    let campaignResult;
    try {
      if (profiles) {
        const result=await draftRequest('campaign/profile-save',edits,{...profiles,resolutions},writeApi);
        campaignResult=result.campaign;
        accept(result.campaign);
        productProfiles.accept(result.profiles);
      } else {
        campaignResult=await draftRequest('campaign/save',edits,{resolutions},writeApi);
        accept(campaignResult);
      }
    } catch(error) {
      if (error.status!==409 || !error.details?.conflicts?.length) throw error;
      chooseConflicts(error.details.conflicts,resolutions,owner,choices=>saveWithChoices(choices,profiles));
      return false;
    }
    const notes=[(profiles?'车型资料草稿':draftName)+'已保存'];
    if (campaignResult?.rulesUpdatedCount) {
      notes.push('已同步更新规则草稿中的 '+campaignResult.rulesUpdatedCount+' 处车型引用，请前往规则页核对并发布');
      if (typeof orderRules!=='undefined' && orderRules.ready() && !orderRules.isDirty()) {
        try { await orderRules.load(); } catch (_) {}
      }
    }
    if (campaignResult?.rulesDeletedReferences) {
      notes.push('规则库中仍有 '+campaignResult.rulesDeletedReferences+' 处该车型引用，请前往规则页核对');
    }
    notice(notes.join('；'));
  }
  const save=()=>saveWithChoices({});
  const hasPendingPublish = () => Boolean(current?.hasUnpublishedChanges);
  const preciseRate = new Intl.NumberFormat('zh-CN',{style:'percent',maximumFractionDigits:20});
  function publicationField(name,field) {
    if (name===storeName) return field;
    return field==='D1' && name===reportMetrics.launchCancellations ? 'D1(累加小订期)' : fieldLabel(field);
  }
  function publicationFormatter(before,after,rate) {
    const exact = rate && before!==after && rateText(before)===rateText(after);
    return value=>{
      if (Array.isArray(value)) return value.map(displayValue).join('、');
      if (rate && Number.isFinite(value)) return exact ? preciseRate.format(value) : rateText(value);
      return numericText(value);
    };
  }
  function historyLine([section,item,action,field,before,after]) {
    const title=publicationField(section,field);
    const format=publicationFormatter(before,after,section===summaryName && /率|占比/.test(field));
    const context=section===summaryName ? item : `${section} · ${item}`;
    if (section!==storeName && field==='表头') return [context,'调整表头'];
    if (section===storeName && action!=='修改') return [context,`${action}生效记录 · ${title} ${format(before)} → ${format(after)}`];
    if (field==='代际名' && action!=='修改') return [context,action+(section===summaryName?'车型阶段':'进度记录')];
    return [context,`${title} ${format(before)} → ${format(after)}`];
  }
  function publicationRow(detail,name) {
    const {stage,field,before,after,kind,rate,beforeSource,afterSource}=detail;
    const format=publicationFormatter(before,after,rate);
    const cell = (value,source,label,style)=>`<td class="${style}" data-label="${label}">${esc(format(value))}${source?`<small>${esc(source)}</small>`:''}</td>`;
    const title=publicationField(name,field);
    return `<tr><td>${esc(stage)}</td><td>${esc(title)}</td>${cell(before,beforeSource,'已发布','diff-before')}${cell(after,afterSource,'待发布','diff-after')}<td>${esc(kind)}</td></tr>`;
  }
  function renderPublicationSheet(section,change) {
    const {name,added,updated,removed,details}=change;
    const counts=[['新增',added],['修改',updated],['移出',removed]].filter(([,n])=>n)
      .map(([label,n])=>label+' '+n+(name===storeName?' 条':' 行')).join('、');
    const title=`<div class="publish-sheet-title"><strong>${esc(name)}</strong><span>${esc(counts)}</span></div>`;
    if (!details?.length) {
      section.innerHTML=title+`<p>${esc(change.fields.map(fieldLabel).join('、') || '表结构或计算设置有变更')}</p>`;
      return;
    }
    const rank={'来源变更':1,'公式重算':2,'仅精度差异':3};
    const sorted=[...details].sort((a,b)=>(rank[a.kind]||0)-(rank[b.kind]||0));
    const kinds=new Map();
    for (const item of sorted) kinds.set(item.kind,(kinds.get(item.kind)||0)+1);
    const breakdown=kinds.size>1 ? `<div class="publish-kinds">${[...kinds].map(([k,n])=>esc(k)+' '+n+' 项').join(' · ')}</div>` : '';
    const hint=name===storeName?'搜索日期、品牌或渠道':'搜索车型或字段';
    const filters=`<div class="publish-filters"><input type="search" aria-label="${esc(name)}${hint}" placeholder="${hint}">
      <select aria-label="${esc(name)}变更类型"><option value="">全部类型（${details.length}）</option>${[...kinds].map(([k,n])=>option(k,k+'（'+n+'）')).join('')}</select></div>`;
    section.innerHTML=`<div class="publish-sheet-bar"><div>${title}${breakdown}</div>${filters}</div>
      <div class="scroll"><table aria-label="${esc(name)}发布明细"><thead><tr>${name===storeName?'<th>生效日期 / 品牌</th><th>渠道</th>':'<th>车型与阶段</th><th>字段</th>'}<th>已发布</th><th>待发布</th><th>变更类型</th></tr></thead><tbody></tbody></table></div>
      <div class="pagination"></div>`;
    const search=section.querySelector('input'), kind=section.querySelector('select');
    const nav=section.querySelector('.pagination'), size=25;
    let filtered=sorted, index=0;
    function draw() {
      const start=index*size, end=Math.min(start+size,filtered.length);
      section.querySelector('tbody').innerHTML=filtered.slice(start,end).map(item=>publicationRow(item,name)).join('') ||
        '<tr><td colspan="5">没有匹配的变更</td></tr>';
      section.querySelector('.scroll').scrollTop=0;
      nav.hidden=filtered.length<=size;
      if (nav.hidden) {nav.replaceChildren();return;}
      nav.innerHTML=`<button type="button" ${index===0?'disabled':''}>上一页</button>${start+1}–${end} / ${filtered.length}<button type="button" ${end===filtered.length?'disabled':''}>下一页</button>`;
      nav.firstElementChild.onclick=()=>{index--;draw();};
      nav.lastElementChild.onclick=()=>{index++;draw();};
    }
    search.oninput=kind.onchange=()=>{
      const q=lower(search.value.trim());
      const day=/^d[1-9]\d*$/.test(q);
      filtered=sorted.filter(item=>(!kind.value || kind.value===item.kind) &&
        (day ? lower(item.field)===q : matched([item.stage,publicationField(name,item.field)],q)));
      index=0;
      draw();
    };
    draw();
  }

  async function preparePublish() {
    const attempt = uncertainPublish?.edits === edits ? uncertainPublish : null;
    const latest=await api('campaign/state');
    if (attempt && latest.publishedRevision >= attempt.edition) {
      const edition=await api('campaign/published?view=editor&revision='+attempt.edition);
      if (JSON.stringify(snapshot(edition))===JSON.stringify(snapshot(attempt))) {
        accept(latest);
        return null;
      }
    }
    const dirty=isDirty();
    const differentBase=(saved.viewToken || latest.revision!==saved.revision) &&
      JSON.stringify(snapshot(saved))!==JSON.stringify(snapshot(latest));
    if (dirty && differentBase) {
      throw Error(draftName+'有并发修改，请先保存草稿，再核对发布变更。');
    }
    if (!(dirty?current:latest).hasUnpublishedChanges) {
      // Opening the review alone keeps the editor's private merged view.
      if (!dirty) accept({...latest,revision:saved.revision,viewToken:saved.viewToken,
        ...snapshot(saved),reviewDailyTotals:saved.reviewDailyTotals,reviewDailyIssues:saved.reviewDailyIssues});
      return null;
    }
    const candidate={revision:latest.revision,edits};
    const changedDuringReview=()=>Error(dirty?'草稿已更新，请先保存本地修改，再核对发布变更。':'草稿已更新，请重新核对发布变更。');
    let preview;
    try {
      preview=await api('campaign/publish-preview',candidate);
    } catch(error) {
      if (error.status===409) throw changedDuringReview();
      throw error;
    }
    if (!preview.changes.length) return null;

    const changes=preview.changes.filter(isConfigSheet);
    const html=`<p class="publish-version">草稿 r${preview.revision} → 发布 v${preview.publishedRevision+1}</p>`+
      changes.map(()=>'<section class="publish-sheet"></section>').join('');
    const mount=()=>$('#dialog-body').querySelectorAll('.publish-sheet').forEach((el,i)=>renderPublicationSheet(el,changes[i]));
    if (preview.error) return {html:html+`<p class="error">${esc(preview.error)}</p>`, mount, publish:null};
    return {html, mount, publish:async () => {
      let result;
      try {
        result = await writeApi('campaign/publish', candidate);
      } catch (error) {
        if (error.status===409) throw changedDuringReview();
        if (!error.status || error.status >= 500) {
          uncertainPublish = {edits:candidate.edits,edition:preview.publishedRevision+1,
            ...snapshot(dirty?current:latest)};
        }
        throw error;
      }
      accept(result);
      const messages=[];
      if (result.rulesUpdatedCount) {
        messages.push('已同步更新规则草稿中的 '+result.rulesUpdatedCount+' 处车型引用，请前往规则页核对并发布');
        if (typeof orderRules!=='undefined' && orderRules.ready() && !orderRules.isDirty()) {
          try { await orderRules.load(); } catch (_) {}
        }
      }
      if (result.rulesDeletedReferences) {
        messages.push('规则库中仍有 '+result.rulesDeletedReferences+' 处该车型引用，请前往规则页核对');
      }
      if (result.projectionPending) messages.push(result.projectionError || '数据已发布，下游同步待重试');
      return messages.join('；');
    }};
  }
  const action = (kind,label,attrs='') => `<button type="button" data-campaign-action="${kind}" ${attrs}>${label}</button>`;
  const empty = (message, resettable = false) => `<div class="empty"><strong>${esc(message)}</strong>${resettable?'<button type="button" data-clear>重置筛选</button>':''}</div>`;
  const dateText = value => String(value ?? '').slice(0,10);
  const displayValue = value => value === null || value === undefined || value === '' ? '—' : String(value);
  const lower = text => String(text ?? '').toLocaleLowerCase();
  const matched = (values,query) => !query || values.some(value => lower(value).includes(lower(query)));
  function displayName(name) {
    const names=current?.generationDisplayNames;
    return names && Object.hasOwn(names,name)?names[name]:name;
  }
  function identitySearch(query) {
    const search=lower(query);
    const targets=new Set(Object.entries(current?.generationDisplayNames || {})
      .filter(([source])=>lower(source).includes(search)).map(([,target])=>target));
    return (...names)=>matched(names,search) || names.some(name=>targets.has(displayName(name)));
  }
  const numbers = new Intl.NumberFormat('zh-CN',{maximumFractionDigits:6});
  const numericText = value => typeof value === 'number' ? numbers.format(value) : displayValue(value);
  const percentage = value => typeof value === 'number' ? Number((value*100).toFixed(6))+'%' : displayValue(value);
  const used = value => value !== '' && value !== null && value !== undefined;
  function table(headings,body) {
    return `<div class="scroll"><table class="campaign-table"><thead><tr>${headings.map(h=>`<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${body}</tbody></table></div>`;
  }
  function pageRows(rows) {
    const interval = paginator(rows.length);
    $('#count').textContent = rows.length ? `${rows.length} 条记录` : '';
    return rows.slice(...interval);
  }
  function stages() {
    return (sheet(summaryName)?.rows.slice(1) || []).filter(r => r?.[0]);
  }
  const modelNames = () => [...new Set(stages().map(row=>row[0]))];
  function stageSelect(target) {
    const key = JSON.stringify([target.model,target.secondary]);
    return `<input type="hidden" name="stage" value="${esc(key)}"><label class="wide">车型与阶段<output>${esc(stageLabel(target.model,target.secondary))}</output></label>`;
  }
  const priceTier = 14;
  const vehicleSpecs = [2,priceTier,3];
  const scheduleGroups = [
    ['车型资料',[0,1,...vehicleSpecs]], ['发布信息',[4,7]], ['小订期',[5,8,30,31,9,32,12]], ['首销期',[6,10,11,33,13]],
  ];
  const scheduleColumns = scheduleGroups.flatMap(([,columns])=>columns);
  const smallOrderTotals = [15,16,21];
  const totalsGroups = [
    ['小订与转化',smallOrderTotals],
    ['大定与留存',[19,18,25]],
    ['锁单',[27]],
  ];
  const readOnlyTotalColumns = [15,16,19,18,21];
  const manualTotalColumns = [25,27];
  const totalColumns = [...readOnlyTotalColumns,...manualTotalColumns];
  const computedCoordinates = new WeakMap();
  function isComputed(info,row,col) {
    if (info.name===summaryName) return info.computed.includes(col) || readOnlyTotalColumns.includes(col-1);
    if (!computedCoordinates.has(info)) computedCoordinates.set(info,{
      derived:new Set(info.derivedCells),literal:new Set(info.literalCells),
    });
    const {derived,literal}=computedCoordinates.get(info);
    const coord=row+':'+col;
    return derived.has(coord) || (info.computed.includes(col) && !literal.has(coord));
  }
  // Allow long column names to wrap at a word boundary on smaller screens.
  const summaryHeading = label => esc(label).replace(/^(小订及首销期|小订后|小订|首销期|总直接|直接大定|留存大定|大定到)/,'$1<wbr>');
  function quantityClass(index) {
    return readonly || readOnlyTotalColumns.includes(index) ? 'summary-readonly' : 'summary-input';
  }
  // Zero-based summary columns: ratio, numerator, denominator.
  // Same order as the reporting export. Only quantities belong in the editing form.
  const summaryColumns = [15,16,17,19,18,20,21,22,25,26,27,28,29];
  const rateFormat = new Intl.NumberFormat('zh-CN',{style:'percent',minimumFractionDigits:2,maximumFractionDigits:2});
  const rateText = value => Number.isFinite(value) ? rateFormat.format(value) : '—';
  function summaryRows(query, columns, extraMatch) {
    const info = sheet(summaryName);
    const matchesName=identitySearch(query);
    return info.rows.map((r,i)=>({r,row:i+1,release:dateKey(current.effectiveDates?.[i-1]?.[2]||r[10])})).slice(1)
      .filter(({r,row})=>r[0] && matchesModelAndYear(r[0],r[1]) &&
        (matchesName(r[0],r[1]) || matched(columns.map(index=>r[index]),query) || extraMatch?.(row) || (columns.includes(8) && noSmallOrders(r) && matched(['无小订'],query))))
      .sort(byRelease);
  }
  function stageLabel(primary,secondary) {
    return secondary && !String(secondary).startsWith(primary) ? primary+' · '+secondary : secondary || primary;
  }
  function describeScheduleChanges(changes) {
    const {rows}=sheet(summaryName);
    const stages=new Map();
    for (const {row,col,value} of changes) {
      if (!stages.has(row)) stages.set(row,(rows[row-1] || []).slice(0,2));
      if (col<=2) stages.get(row)[col-1]=value;
    }
    return changes.map(({row,col,value})=>[
      stageLabel(...stages.get(row))+' · '+rows[0][col-1],rows[row-1]?.[col-1] ?? '',value,
    ]);
  }
  function periodSummary(start,end,period,days) {
    const dates = start && end ? `${start} 至 ${end}` : start ? `${start} 起` : end ? `截至 ${end}` : '';
    const detail = [used(period) ? '发布：'+period : '', used(days) ? days+' 天' : ''].filter(Boolean).join(' · ');
    return dates && detail ? `${esc(dates)}<small>${esc(detail)}</small>` : esc(dates || detail || '—');
  }
  const storeToday = () => {
    const now=new Date();
    return new Date(now.getTime()-now.getTimezoneOffset()*60000).toISOString().slice(0,10);
  };
  let storeDay=storeToday();

  // Each cell owns its timeline. A change elsewhere never starts a new period here.
  function storeSchedules() {
    const rows=new Map();
    const add=(start,matrix)=>{
      for (const [subject,counts] of Object.entries(matrix)) {
        for (const [name,value] of Object.entries(counts)) {
          if (!rows.has(name)) rows.set(name,new Map());
          const row=rows.get(name);
          if (!row.has(subject)) row.set(subject,new Map());
          row.get(subject).set(start,value);
        }
      }
    };
    add('',current.channelStores);
    for (const day of Object.keys(current.channelStoreChanges || {}).sort()) {
      add(day,current.channelStoreChanges[day]);
    }
    return rows;
  }

  function storeCell(subject,channel,periods) {
    const days=[...periods.keys()];
    const start=days.filter(day=>day<=storeDay).at(-1);
    const next=days.find(day=>day>storeDay);
    const n=periods.get(start);
    const formatDay=day=>{
      const year=day.slice(0,4);
      const sameYear=year===storeDay.slice(0,4);
      return `<time datetime="${esc(day)}"><span class="store-year${sameYear?' same-year':''}">${esc(year)}-</span>${esc(day.slice(5))}</time>`;
    };
    const date=start?`<small>${formatDay(start)} 起</small>`:'';
    const future=next?`<small class="store-next">下期 ${formatDay(next)}</small>`:'';
    const text=`<span class="store-count">${esc(displayValue(n))}</span>${date}${future}`;
    const title=[subject,channel,start || '初始',n==null?'未配置':n+' 家',next && '下期 '+next].filter(Boolean).join(' · ');
    const attrs=`class="link store-value${n==null?' unconfigured':''}" data-subject="${esc(subject)}" data-channel="${esc(channel)}" aria-label="${esc(title)}"`;
    return `<td data-label="${esc(subject)}" title="${esc(title)}">${action('store-cell',text,attrs)}</td>`;
  }

  function renderChannelStores(query) {
    if (!current.channelStores) {
      $('#actions').replaceChildren();
      pageRows([]);
      $('#content').innerHTML=empty('尚未收到订单分析的渠道门店数');
      return;
    }
    $('#actions').innerHTML=`<label class="profile-date store-period"><span>查看日期</span><input id="store-day" aria-label="查看日期" type="date" value="${esc(storeDay)}"></label>`+
      (storeDay===storeToday()?'':action('store-today','今天'))+(readonly?'':action('add-channel','新增渠道'));
    $('#store-day').onchange=e=>{
      storeDay=e.target.value || storeToday();
      renderKeepingScroll();
    };
    const schedules=storeSchedules();
    const all=new Set(vehicleBrands);
    for (const row of schedules.values()) for (const name of row.keys()) all.add(name);
    const subjects=[...all].filter(matchesBrand);
    const names=[...schedules.keys()].filter(name=>matched([name,...subjects],query));
    const body=pageRows(names).map(channel=>{
      const values=subjects.map(subject=>storeCell(subject,channel,schedules.get(channel).get(subject) || new Map())).join('');
      return `<tr><td class="identity-name">${esc(channel)}</td>${values}</tr>`;
    }).join('');
    $('#content').innerHTML=body?`<div class="channel-stores">${table(['渠道',...subjects],body)}</div>`
      :empty(query?'没有匹配的渠道':'暂无渠道',Boolean(query));
  }

  function editStoreCell(subject,channel) {
    const schedules=storeSchedules();
    const existing=schedules.get(channel)?.get(subject) || new Map();
    const add=channel===undefined;
    const identity=add?`<div class="form">
      <label>品牌<select name="subject">${vehicleBrands.map(b=>option(b,b,brand)).join('')}</select></label>
      <label>渠道<input name="channel" maxlength="120" required></label></div>`:'';
    const periodRow=(day,value,fresh=false)=>{
      const date=day==='' && !fresh?'<span>初始</span>':
        `<input type="date" name="date" aria-label="生效日期" value="${esc(day)}" ${readonly?'disabled':'required'}>`;
      const remove=!readonly && (day || fresh)?`<button type="button" class="link" data-remove-period>${fresh?'取消':'移除'}</button>`:'';
      return `<div class="store-entry" ${fresh?'data-fresh':''}>${date}
        <input type="number" name="amount" inputmode="numeric" min="0" step="1" max="${Number.MAX_SAFE_INTEGER}"
          placeholder="未配置" aria-label="门店数" value="${value??''}" ${readonly?'disabled':fresh?'required':''}>${remove}</div>`;
    };
    const periods=[...existing].filter(([day])=>day).reverse().map(([day,n])=>periodRow(day,n)).join('');
    const initialRow=!existing.size && !readonly?periodRow(storeDay,null,true):'';
    const plus=readonly?'':'<button type="button" id="store-add" class="link">＋ 新增一期</button>';
    const html=`<form class="store-editor">${identity}
      <div class="store-entry store-fields"><span>生效日期</span><span>门店数</span>${plus}</div>
      <div class="store-entries">${initialRow}${periods}${periodRow('',existing.get(''))}</div></form>`;
    modal(add?'新增渠道':subject+' · '+channel,html,readonly?null:async values=>{
      const name=add?values.get('channel').trim():channel;
      const brandName=add?values.get('subject'):subject;
      if (!name) throw Error('请填写渠道名称');
      if (add && schedules.has(name)) throw Error('渠道已存在，请在对应品牌下编辑');
      const updated=new Map();
      for (const row of $('#dialog-body').querySelectorAll('.store-entries .store-entry:not(.removed)')) {
        const day=row.querySelector('[name=date]')?.value || '';
        const raw=row.querySelector('[name=amount]').value;
        if (row.hasAttribute('data-fresh') && raw==='') continue;
        if (updated.has(day)) throw Error('生效日期重复：'+day);
        if (day || raw!=='') updated.set(day,raw===''?null:Number(raw));
      }
      if (add && !updated.size) throw Error('请填写门店数');
      const edits=[];
      for (const effectiveFrom of new Set([...existing.keys(),...updated.keys()])) {
        if (existing.get(effectiveFrom)===updated.get(effectiveFrom)) continue;
        const edit={sheet:storeName,subject:brandName,channel:name,effectiveFrom,value:updated.get(effectiveFrom)??null};
        if (effectiveFrom && !updated.has(effectiveFrom)) edit.action='removePeriod';
        edits.push(edit);
      }
      await apply(edits);
    },'应用');
    if (readonly) return;
    const entries=$('#dialog-body .store-entries');
    if (initialRow) {
      const suggested=entries.querySelector('[name=amount]');
      const initial=entries.lastElementChild.querySelector('[name=amount]');
      initial.oninput=()=>{suggested.required=initial.value==='';};
    }
    $('#store-add').onclick=()=>{
      const used=[...entries.querySelectorAll('[name=date]:enabled')].some(input=>input.value===storeDay);
      entries.insertAdjacentHTML('afterbegin',periodRow(used?'':storeDay,null,true));
      entries.querySelector(used?'[name=date]':'[name=amount]').focus();
    };
    entries.onclick=e=>{
      const button=e.target.closest('[data-remove-period]');
      if (!button) return;
      const row=button.parentElement;
      if (row.hasAttribute('data-fresh')) return row.remove();
      const removed=row.classList.toggle('removed');
      for (const control of row.querySelectorAll('input')) control.disabled=removed;
      button.textContent=removed?'撤销':'移除';
    };
    bindSubmit();
  }

  function renderSchedule(query) {
    $('#actions').innerHTML = readonly ? '' : action('add-stage','新增车型');
    const headings = ['车型与阶段','车型资料','发布信息','小订期','首销期','操作'];
    const fields = sheet(summaryName).rows[0];
    const specs = vehicleSpecs.filter(i=>used(fields[i]));
    const body = pageRows(summaryRows(query,scheduleColumns)).map(({r,row})=>`<tr>
      <td><span class="identity-name">${esc(r[0])}</span>${r[1] ? `<small>${esc(r[1])}</small>` : ''}</td>
      <td><dl class="vehicle-specs">${specs.map(i=>`<div><dt>${esc(fields[i])}</dt><dd>${esc(displayValue(r[i]))}</dd></div>`).join('')}</dl></td>
      <td data-label="发布信息">${esc(displayValue(r[4]))}${r[7] ? `<small>留资 ${esc(r[7])}</small>` : ''}</td>
      <td data-label="小订期">${noSmallOrders(r) ? '无小订' : periodSummary(r[30]||r[8],r[32]||r[9],r[5],current.effectiveDates[row-2]?.[4])}${r[30]?'<small>盲订 · '+(r[31]?esc(r[31])+' 公开':'待公开')+'</small>':''}${r[32]?'<small>小订已延期</small>':''}</td>
      <td data-label="首销期">${periodSummary(current.effectiveDates[row-2]?.[2],current.effectiveDates[row-2]?.[3],r[6],current.effectiveDates[row-2]?.[5])}${r[33]?'<small>首销已延期</small>':''}</td>
      <td class="operation">${action('stage',readonly?'查看':'编辑',`class="link" data-row="${row}"`)}</td>
      </tr>`).join('');
    $('#content').innerHTML = body ? `<div class="schedule-list">${table(headings,body)}</div>` : empty(query||brand||model||year?'没有匹配的车型与日程':'暂无车型资料', Boolean(query||brand||model||year));
  }
  function totalAmount(record,row,index,form) {
    const input=form?.elements['f'+index];
    if (!input) return record[index];
    if (!input.value && readOnlyTotalColumns.includes(index) && index!==21) return current.reviewDailyTotals?.[row]?.[index+1];
    return input.validity.valid && Number.isFinite(input.valueAsNumber) ? input.valueAsNumber : null;
  }
  function totalChecks(info,row,index,form=null) {
    const record=info.rows[row-1], notes=[];
    if (!readOnlyTotalColumns.includes(index) || (noSmallOrders(record) && smallOrderTotals.includes(index))) return notes;
    const compare=(label,reported,expected,detail)=>{
      if (!Number.isFinite(reported) || !Number.isFinite(expected) || reported===expected) return;
      const delta=reported-expected;
      const short=`${label} ${delta>0?'+':'−'}${numericText(Math.abs(delta))}`;
      notes.push({short,detail:`${detail}，${short}`});
    };
    const amount=i=>totalAmount(record,row,i,form);
    const observed=current.reviewDailyTotals?.[row]?.[index+1], reported=amount(index);
    const source=index===21?'填报总计':'手动填报值';
    compare('逐日差额',reported,observed,`${source} ${numericText(reported)}，逐日合计 ${numericText(observed)}`);
    if (current.reviewDailyTotals && !Number.isFinite(observed) && used(reported)) {
      notes.push({detail:current.reviewDailyIssues?.[row]?.[index+1] || '缺少可核对的完整逐日明细'});
    }
    if (index===18) {
      const direct=amount(19), converted=noSmallOrders(record)?0:amount(16);
      if (Number.isFinite(direct) && Number.isFinite(converted)) {
        const sum=direct+converted, parts=noSmallOrders(record)?'总直接大定':'小转大与直接大定合计';
        compare('汇总差额',amount(index),sum,`总大定 ${numericText(amount(index))}，${parts} ${numericText(sum)}`);
      }
    }
    return notes;
  }
  function renderTotals(query) {
    $('#actions').innerHTML = !readonly && !stages().length ? action('new-stage','新增发布日程') : '';
    const info=sheet(summaryName), labels=info.rows[0].map(fieldLabel);
    const reviewRates=current.summaryRates;
    const rateColumns = new Map(reviewRates.map(rate=>[rate[0],rate]));
    const matchesRate=row=>reviewRates.some(([i])=>rateText(info.rows[row-1][i]).includes(query));
    const entries=summaryRows(query,[0,1,...totalColumns],matchesRate).map(({r,row})=>({
      r,row,model:r[0],secondary:r[1] || '',
    }));
    const visible=entries.slice(...paginator(entries.length));
    $('#count').textContent='';
    const body=visible.map(stage=>{
      const {r,row}=stage;
      const cells=summaryColumns.map(index=>{
        if (rateColumns.has(index)) return `<td class="summary-rate">${rateText(r[index])}</td>`;
        const notes=totalChecks(info,row,index).map(({short,detail})=>short
          ? `<small class="campaign-discrepancy" title="${esc(detail)}">${esc(short)}</small>`
          : `<small class="campaign-daily-issue">${esc(detail).replaceAll('，','<br>')}</small>`).join('');
        return `<td class="${quantityClass(index)}">${esc(numericText(r[index]))}${notes}</td>`;
      }).join('');
      return `<tr data-model="${esc(stage.model)}" data-secondary="${esc(stage.secondary)}">${reportIdentity(stage,noSmallOrders(r)?'<small>无小订</small>':'')}${cells}<td class="report-actions">${action('totals','核对',`class="link" data-row="${row}"`)}</td></tr>`;
    }).join('');
    if(!body) {
      $('#content').innerHTML=empty(query||brand||model||year?'没有匹配的车型':'暂无可核对的车型', Boolean(query||brand||model||year));
      return;
    }
    const headings=summaryColumns.map(i=>{
      const rate=rateColumns.get(i);
      if (!rate) return `<th scope="col" class="${quantityClass(i)}">${summaryHeading(labels[i])}</th>`;
      const [,numerator,denominator]=rate;
      return `<th scope="col" class="summary-rate" title="${esc(labels[numerator]+' ÷ '+labels[denominator])}">${summaryHeading(labels[i])}</th>`;
    }).join('');
    $('#content').innerHTML=`<div class="report-matrix scroll campaign-totals"><table><thead><tr>
      <th scope="col">车型与阶段<span class="report-count">（${entries.length}）</span></th>${headings}<th scope="col">操作</th>
      </tr></thead><tbody>${body}</tbody></table></div>`;
    if (!readonly) $('#actions').innerHTML=orderAnalysisButton(entries);
  }
  function reviewTotals(info,row,subject) {
    const labels=info.rows[0].map(fieldLabel), record=info.rows[row-1];
    const noOrders=noSmallOrders(record);
    const groups=noOrders ? totalsGroups.map(([name,cols])=>[name,cols.filter(i=>!smallOrderTotals.includes(i) || used(record[i]))])
      .filter(([,cols])=>cols.length) : totalsGroups;
    rowForm(info,row,totalColumns,subject+' · '+viewLabels.businessTotals,groups);
    const form=$('#dialog-body form');
    for(const input of form.querySelectorAll('input[type="number"]')) input.step='1';
    const checks=new Map();
    for (const index of readOnlyTotalColumns) {
      const control=form.querySelector(`[data-review-total="${index}"]`);
      if (!control) continue;
      const id='review-total-check-'+index;
      const hint=document.createElement('span');
      hint.id=id;
      checks.set(index,hint);
      control.closest('label').append(hint);
      control.setAttribute('aria-describedby',id);
    }
    function renderChecks() {
      for (const [index,hint] of checks) {
        const notes=totalChecks(info,row,index,form);
        hint.hidden=!notes.length;
        hint.innerHTML=notes.map(note=>
          `<small class="${note.short?'campaign-discrepancy':'muted'}">${esc(note.detail)}</small>`).join('');
      }
    }
    renderChecks();
    form.addEventListener('input',renderChecks);

    form.insertAdjacentHTML('beforeend','<details class="campaign-rates wide"><summary>查看比例</summary><dl></dl></details>');
    const details=form.querySelector('.campaign-rates');
    function renderRates() {
      details.querySelector('dl').innerHTML=current.summaryRates.map(([rate,numerator,denominator])=>{
        const top=totalAmount(record,row,numerator,form), bottom=totalAmount(record,row,denominator,form);
        if (noOrders && denominator===15 && !used(bottom)) return '';
        const value=Number.isFinite(top) && Number.isFinite(bottom) && bottom>0 ? top/bottom : null;
        const formula=`${labels[numerator]} ${numericText(top)} ÷ ${labels[denominator]} ${numericText(bottom)}`;
        return `<div><dt>${esc(labels[rate])}</dt><dd><output aria-label="${esc(labels[rate])}">${esc(percentage(value))}</output><small>${esc(formula)}</small></dd></div>`;
      }).join('');
    }
    details.ontoggle=()=>{if(details.open)renderRates();};
    form.addEventListener('input',()=>{if(details.open)renderRates();});
  }
  const timelinePositions = new Map();
  let indexedWorkbook, indexedReports, stopTimeline;
  function dateKey(value) {
    const stamp = dateText(value);
    return /^\d{4}-\d{2}-\d{2}$/.test(stamp) && Number.isFinite(Date.parse(stamp)) ? stamp : '';
  }
  function dayNumber(stamp) {
    return Date.parse(stamp) / 86400000;
  }
  function reportIndex() {
    if (indexedWorkbook === current) return indexedReports;
    const models = new Map(), metricDays = new Map();
    let lastDailyDay = 1;
    function findStage(model, secondary) {
      if (!models.has(model)) models.set(model, new Map());
      const variants = models.get(model);
      if (!variants.has(secondary)) variants.set(secondary, {
        model, secondary, label:stageLabel(model,secondary), start:'', release:'', records:new Map(), observed:new Set(),
      });
      return variants.get(secondary);
    }
    const schedule=sheet(summaryName).rows;
    for (const [index,row] of schedule.entries()) {
      if(!index||!row?.[0])continue;
      const stage = findStage(row[0], row[1] || '');
      // Duplicate summary identities do not unambiguously specify an anchor.
      stage.start = stage.hasSummary ? '' : dateKey(row[30] || row[8]);
      stage.release = stage.hasSummary ? '' : dateKey(current.effectiveDates?.[index-1]?.[2] || row[10]);
      stage.noSmallOrders = noSmallOrders(row) && (!stage.hasSummary || stage.noSmallOrders);
      stage.hasSummary = true;
      const end = dateKey(row[32] || row[9]);
      if (stage.start && end) lastDailyDay = Math.max(lastDailyDay,dayNumber(end)-dayNumber(stage.start)+1);
      stage.openEnded = !end;
    }
    for (const info of reportingSheets()) {
      const daily = info.name === dailyName;
      const headers = info.headerRows || [1];
      // Later progress blocks contain rates, not the reported quantities.
      for (const [i, head] of (daily ? headers : headers.slice(0,1)).entries()) {
        const labels = info.rows[head-1];
        const secondaryColumn = labels.indexOf('二级代际名');
        const columns = new Map();
        labels.forEach((label, index) => {
          const axis = daily ? dateKey(label) : /^D[1-9]\d*$/.test(label) ? label : '';
          if (axis) columns.set(axis,index+1);
        });
        if (!daily) metricDays.set(info.name,[...columns.keys()]);
        const end = (headers[i+1] || info.rows.length+1)-1;
        for (let r = head; r < end; r++) {
          const row = info.rows[r], model = row[0];
          if (!model || model === '合计' || model === '总计') continue;
          const stage = models.get(model)?.get(row[secondaryColumn] || '');
          if (!stage) continue;
          if (!stage.records.has(info.name)) stage.records.set(info.name, []);
          stage.records.get(info.name).push({row:r+1, values:row, columns});
          for (const [key,col] of columns) {
            if (!used(row[col-1])) continue;
            stage.observed.add(info.name);
            if (!daily) continue;
            if (!stage.lastDate || key>stage.lastDate) stage.lastDate=key;
          }
        }
      }
    }
    const stageList = Array.from(models.values()).flatMap(variants=>Array.from(variants.values())).sort(byRelease);
    indexedWorkbook = current;
    for (const stage of stageList) {
      if (stage.start && stage.lastDate) {
        const day=dayNumber(stage.lastDate)-dayNumber(stage.start)+1;
        lastDailyDay=Math.max(lastDailyDay,day+(stage.openEnded ? 1 : 0));
      }
    }
    indexedReports = {models,stageList,lastDailyDay,metricDays};
    return indexedReports;
  }
  function reportStages() {
    return ready() ? reportIndex().stageList : [];
  }
  function dailyEntries(target) {
    const stage = reportIndex().models.get(target.model)?.get(target.secondary);
    const entries = [];
    for (const record of stage?.records.get(dailyName) || []) {
      if (target.row && record.row!==Number(target.row)) continue;
      for (const [date,col] of record.columns) {
        const value = record.values[col-1];
        if (used(value)) entries.push({date,col,row:record.row,value});
      }
    }
    return entries.sort((a,b)=>a.date.localeCompare(b.date) || a.row-b.row);
  }
  function progressBlock(name=progressName) {
    const s = sheet(name);
    const starts = s.headerRows || [1];
    const start = starts[0]-1;
    const end = starts[1] ? starts[1]-1 : s.rows.length;
    const labels = s.rows[start];
    const days = labels.map((name,i)=>/^D\d+$/i.test(name)?i:-1).filter(i=>i>=0);
    return {s,start,end,labels,days};
  }
  function byRelease(a,b) {
    return b.release.localeCompare(a.release);
  }
  function reportIdentity(stage,extra='') {
    const secondary=stage.secondary && stage.secondary!==stage.model
      ? `<small>${esc(stage.secondary)}</small>` : '';
    return `<th scope="row" aria-colindex="1"><span class="report-name">${esc(stage.model)}</span>${secondary}${extra}</th>`;
  }
  function timelineDays(index) {
    let days = index.lastDailyDay, extra = [];
    if (progressName !== dailyName) {
      const keys = index.metricDays.get(progressName) || [];
      // New progress columns follow the service limit. Keep imported sparse headers verbatim.
      days = Math.min(1004,Math.max(1,...keys.map(key=>Number(key.slice(1)))));
      extra = keys.filter(key=>Number(key.slice(1))>days).sort((a,b)=>a.length-b.length || a.localeCompare(b));
    }
    return {length:days+extra.length, key:i=>i<days ? 'D'+(i+1) : extra[i-days],
      index:key=>Number(key.slice(1))<=days ? Number(key.slice(1))-1 : days+extra.indexOf(key)};
  }
  let dailyCheck;
  function dailyAnalysisValues(rows) {
    const values=new Map();
    for (const {model,secondary,day,after,partial} of rows) {
      if (partial || !Number.isInteger(day) || !Number.isFinite(after)) continue;
      const key=JSON.stringify([model,secondary]);
      if (!values.has(key)) values.set(key,new Map());
      values.get(key).set('D'+day,after);
    }
    return values;
  }
  async function readDailyAnalysis(check,scopeSheet,scopeStages,preview=false) {
    clearTimeout(check.timer);
    const path=preview?'campaign/order-analysis-preview':'campaign/order-analysis-check';
    const request=draftRequest(path,edits,{scopeSheet,scopeStages});
    check.pending=request;
    check.error=null;
    check.values=null;
    check.refresh?.();
    try {
      const result=await request;
      // A newer explicit preview takes precedence over a slow background read.
      if (check.pending===request) {
        check.values=dailyAnalysisValues(result.rows);
        check.updated=new Date().toLocaleTimeString('zh-CN',{hour12:false});
      }
      return result;
    } catch (error) {
      if (check.pending===request) check.error=error;
      if (preview) throw error;
    } finally {
      if (check.pending===request) {
        check.pending=null;
        check.refresh?.();
      }
    }
  }
  function dailyCheckCounts(stages,scopeSheet,values) {
    // The timeline only mounts a few columns. Count all days on this page, including off-screen cells.
    let filled=0, compared=0, different=0;
    for (const stage of stages) {
      const days=values.get(JSON.stringify([stage.model,stage.secondary]));
      for (const record of stage.records.get(scopeSheet) || []) {
        for (const [axis,col] of record.columns) {
          const quantity=record.values[col-1];
          if (!Number.isFinite(quantity)) continue;
          let key=axis;
          if (scopeSheet===dailyName) {
            if (!stage.start || axis<stage.start) continue;
            key='D'+(dayNumber(axis)-dayNumber(stage.start)+1);
          }
          filled++;
          if (!days?.has(key)) continue;
          compared++;
          if (days.get(key)!==quantity) different++;
        }
      }
    }
    return {filled,compared,different};
  }
  function watchDailyAnalysis(stages,grid) {
    const scopeSheet=progressName, scopeStages=stages.map(s=>[s.model,s.secondary]);
    // A quantity edit changes the comparison, but only a schedule change can move the source day.
    const key=JSON.stringify([scopeSheet,scopeStages,edits.filter(e=>e.sheet===summaryName)]);
    if (dailyCheck?.base!==saved || dailyCheck.key!==key) dailyCheck={base:saved,key};
    const check=dailyCheck;
    const status=$('#actions .daily-check-status');
    const hasEntries=stages.some(s=>s.observed.has(scopeSheet));
    const load=()=>readDailyAnalysis(check,scopeSheet,scopeStages);
    function updateStatus() {
      const show=(state,text,title='')=>{
        status.dataset.state=state;
        status.textContent=text;
        status.title=title;
      };
      if (!hasEntries) return show('empty','本页暂无填报值');
      if (check.error) {
        show('error','订单分析核对失败',check.error.message);
        const retry=document.createElement('button');
        retry.type='button';
        retry.className='link';
        retry.textContent='重试';
        retry.onclick=load;
        status.append(retry);
        return;
      }
      if (!check.values) return show('loading','正在核对订单分析…');
      const {filled,compared,different}=dailyCheckCounts(stages,scopeSheet,check.values);
      const title=`订单分析读取于 ${check.updated}，本页已填 ${filled} 项，已核对 ${compared} 项，差异 ${different} 处`;
      if (!compared) return show('empty','订单分析暂无可比数据',title);
      show(different?'different':'done',`核对完成 · ${different?different+' 处差异':'无差异'}`,title);
      const counts=document.createElement('small');
      counts.textContent=`已填 ${filled} 项 · 可比 ${compared} 项`;
      status.append(counts);
    }
    function annotate() {
      if (!check.values || !grid.isConnected) return;
      for (const row of grid.querySelectorAll('tr[data-model]')) {
        const {model,secondary}=row.dataset;
        const values=check.values.get(JSON.stringify([model,secondary]));
        if (!values) continue;
        for (const cell of row.querySelectorAll('td[data-quantity]')) {
          const actual=Number(cell.dataset.quantity), expected=values.get(cell.dataset.day);
          if (expected===undefined || actual===expected || cell.querySelector('.campaign-discrepancy')) continue;
          const note=document.createElement('small'), delta=actual-expected;
          note.className='campaign-discrepancy';
          note.textContent='自动 '+numericText(expected);
          note.title=`填报值 ${numericText(actual)}，自动分析 ${numericText(expected)}，差额 ${delta>0?'+':'−'}${numericText(Math.abs(delta))}`;
          cell.append(note);
        }
      }
    }
    check.refresh=()=>{
      updateStatus();
      grid.querySelectorAll('.campaign-discrepancy').forEach(note=>note.remove());
      annotate();
    };
    updateStatus();
    if (hasEntries && !check.values && !check.pending && !check.error) {
      check.timer=setTimeout(()=>{if (grid.isConnected) load();},180);
    }
    return {annotate,dispose(){
      clearTimeout(check.timer);
      check.refresh=null;
      if (!grid.isConnected && dailyCheck===check) dailyCheck=null;
    }};
  }
  function reportCell(stage,records,key,colIndex) {
    let target = key;
    if (progressName === dailyName) {
      if (!stage.start) return `<td aria-colindex="${colIndex}">—</td>`;
      const time = (dayNumber(stage.start) + Number(key.slice(1)) - 1) * 86400000;
      target = new Date(time).toISOString().split('T')[0];
      if (!dateKey(target)) return `<td aria-colindex="${colIndex}">—</td>`;
    }
    const matches = records.filter(record=>record.columns.has(target));
    let comparison='';
    // Disjoint blocks and repeated historical rows retain their physical coordinates.
    const buttons = (matches.length ? matches : [null]).map(record=>{
      const col = record?.columns.get(target);
      const value = record?.values[col-1];
      if (matches.length===1 && Number.isFinite(value)) comparison=` data-day="${key}" data-quantity="${value}"`;
      const text = esc(numericText(value));
      const cls = 'report-value'+(used(value) ? '' : ' missing');
      if (readonly || !acceptsMetric(stage) || (!record && records.length > 1)) return `<span class="${cls}">${text}</span>`;
      const attributes = `data-model="${esc(stage.model)}" data-secondary="${esc(stage.secondary)}" data-key="${esc(key)}"`;
      const location = record ? `data-row="${record.row}" data-col="${col}"` : '';
      const label = [stage.label, key, matches.length > 1 ? '第 '+record.row+' 行' : '',
        used(value) ? numericText(value) : '未填'].filter(Boolean).join(' · ');
      const title = [stage.label, key, progressName === dailyName ? target : '', matches.length > 1 ? '第 '+record.row+' 行' : '',
        used(value) ? numericText(value) : '未填'].filter(Boolean).join(' · ');
      return action('report-cell',text,`class="${cls}" ${attributes} ${location} aria-label="${esc(label)}" title="${esc(title)}"`);
    });
    return `<td aria-colindex="${colIndex}"${comparison}>${buttons.join(' ')}</td>`;
  }
  function showTimeline(stages,count,times) {
    const positionKey = progressName;
    const records = stages.map(stage=>stage.records.get(progressName) || []);
    const spacer = '<td class="report-spacer" aria-hidden="true"></td>';
    const rows = stages.map((stage,i)=>{
      const entries = records[i];
      const attrs = `class="link" data-model="${esc(stage.model)}" data-secondary="${esc(stage.secondary)}"`;
      const actions = [];
      const missingStart=progressName===dailyName && !stage.start;
      const editable=!readonly && acceptsMetric(stage);
      const label=editable?'修改':'查看';
      if (progressName!==dailyName && entries.length) {
        entries.forEach((entry,n)=>actions.push(action('report-detail',entries.length>1?label+' '+(n+1):label,`${attrs} data-row="${entry.row}"`)));
      } else if (progressName===dailyName && stage.observed.has(dailyName) && (!missingStart || stage.noSmallOrders)) {
        actions.push(action('report-detail',label,attrs));
      } else if (editable && !missingStart && entries.length<=1) {
        actions.push(action('report-entry',label,attrs));
      }
      const issue=!acceptsMetric(stage)?'<small>无小订</small>':missingStart && !stage.noSmallOrders?'<small>请核对小订开始日期</small>':'';
      return `<tr data-model="${esc(stage.model)}" data-secondary="${esc(stage.secondary)}">${reportIdentity(stage,issue)}${spacer}${spacer}<td class="report-actions" aria-colindex="${times.length+2}">${actions.join(' ')}</td></tr>`;
    }).join('');
    const blankHead = '<th class="report-spacer" aria-hidden="true"></th>';
    $('#content').innerHTML = `<div class="report-matrix report-timeline scroll" tabindex="0" role="region" aria-label="填报时间表"><table aria-colcount="${times.length+2}"><colgroup></colgroup><thead><tr><th scope="col" aria-colindex="1">车型与阶段<span class="report-count">（${count}）</span></th>${blankHead}${blankHead}<th scope="col" aria-colindex="${times.length+2}">操作</th></tr></thead><tbody>${rows}</tbody></table></div>`;
    const grid = $('#content .report-timeline'), table = grid.firstElementChild;
    const analysis=watchDailyAnalysis(stages,grid);
    const columns = table.querySelector('colgroup');
    const bands = [...table.rows].map(row=>({before:row.cells[1], after:row.cells[2]}));
    let start=0, end=0, cellWidth=0, scale=1, track=0, available=0, modelWidth=0, actionsWidth=0, outerWidth, scrollFrame;
    let firstDayExtra=0;
    const offset = index=>index*cellWidth+Math.min(index,1)*firstDayExtra;
    const position = ()=>{
      const left=grid.scrollLeft/scale, firstWidth=cellWidth+firstDayExtra;
      return left<firstWidth ? left/firstWidth : (left-firstDayExtra)/cellWidth;
    };
    function paint(force=false) {
      const first = Math.min(times.length-1,Math.floor(position()));
      const limit = Math.min(times.length,first+Math.ceil(available/cellWidth)+1);
      if (!force && scale===1 && first>=start && limit<=end) return;
      const next = Math.max(0,first-4), until = Math.min(times.length,limit+4);
      const span = offset(until)-offset(next);
      const leading = Math.max(0,Math.min(track-span,offset(next)+grid.scrollLeft*(1-1/scale)));
      const trailing = Math.max(0,track-leading-span);
      const widths=[modelWidth,leading,...Array.from({length:until-next},(_,i)=>i+next===0?cellWidth+firstDayExtra:cellWidth),trailing,actionsWidth];
      columns.replaceChildren(...widths.map(width=>{
        const col=document.createElement('col');
        col.style.width=width+'px';
        return col;
      }));
      // Keep the intersecting cells in place so a scroll preserves focus and existing buttons.
      const overlapStart = Math.min(end,Math.max(start,next));
      const overlapEnd = Math.max(overlapStart,Math.min(end,until));
      const focused=grid.contains(document.activeElement) ? document.activeElement : null;
      for (let r=0;r<bands.length;r++) {
        const {before,after} = bands[r];
        for(let i=start;i<overlapStart;i++) before.nextElementSibling.remove();
        for(let i=overlapEnd;i<end;i++) after.previousElementSibling.remove();
        const cells = (from,to)=>{
          let html='';
          for(let i=from;i<to;i++) {
            const key=times.key(i);
            if (!r && key==='D1' && progressName===reportMetrics.launchCancellations) {
              html+=`<th scope="col" class="launch-cancel-d1" aria-colindex="${i+2}" title="D1(累加小订期退订)">D1(累加小订期)</th>`;
            } else if (!r) html+=`<th scope="col" aria-colindex="${i+2}">${esc(key)}</th>`;
            else html+=reportCell(stages[r-1],records[r-1],key,i+2);
          }
          return html;
        };
        if (overlapStart===overlapEnd) before.insertAdjacentHTML('afterend',cells(next,until));
        else {
          if (next<overlapStart) before.insertAdjacentHTML('afterend',cells(next,overlapStart));
          if (until>overlapEnd) after.insertAdjacentHTML('beforebegin',cells(overlapEnd,until));
        }
      }
      if (focused && !focused.isConnected) grid.focus({preventScroll:true});
      start=next; end=until;
      analysis.annotate();
    }
    function measure() {
      const width=grid.clientWidth;
      if (!width || width===outerWidth) return;
      const at=cellWidth ? position() : null;
      const css=getComputedStyle(grid);
      const px=(name,fallback)=>parseFloat(css.getPropertyValue(name)) || fallback;
      modelWidth=px('--report-model-width',180);
      actionsWidth=px('--report-actions-width',80);
      available=Math.max(1,width-modelWidth-actionsWidth);
      cellWidth=Math.max(px('--report-time-width',68),available/times.length);
      // Date arithmetic can span centuries. Stay inside the browser's maximum layout width.
      firstDayExtra=progressName===reportMetrics.launchCancellations ? Math.max(0,112-cellWidth) : 0;
      const full=offset(times.length);
      track=Math.min(full,16000000);
      scale=track===full ? 1 : (track-available)/(full-available);
      outerWidth=width;
      table.style.width=(modelWidth+actionsWidth+track)+'px';
      const target=at ?? timelinePositions.get(positionKey) ?? 0;
      grid.scrollLeft=offset(target)*scale;
      paint(true);
    }
    measure();
    const observer = new ResizeObserver(()=>{
      if (grid.isConnected) measure();
      else dispose();
    });
    observer.observe(grid);
    grid.onscroll=()=>{
      timelinePositions.set(positionKey,position());
      if (!scrollFrame) scrollFrame=requestAnimationFrame(()=>{scrollFrame=0;paint();});
    };
    grid.onkeydown=event=>{
      const button=event.target.closest('[data-campaign-action="report-cell"]');
      if (!button) return;
      if (['ArrowUp','ArrowDown'].includes(event.key)) {
        event.preventDefault();
        const key=CSS.escape(button.dataset.key);
        let row=button.closest('tr');
        while (row=(event.key==='ArrowUp'?row.previousElementSibling:row.nextElementSibling)) {
          const target=row.querySelector(`[data-campaign-action="report-cell"][data-key="${key}"]`);
          if (target) {
            target.scrollIntoView({block:'nearest',inline:'nearest'});
            target.focus({preventScroll:true});
            break;
          }
        }
        return;
      }
      if (!['ArrowLeft','ArrowRight','Home','End'].includes(event.key)) return;
      event.preventDefault();
      const i=times.index(button.dataset.key), row=button.closest('tr');
      const next=event.key==='Home'?0:event.key==='End'?times.length-1:Math.max(0,Math.min(times.length-1,i+(event.key==='ArrowLeft'?-1:1)));
      const left=grid.scrollLeft/scale;
      if(offset(next)<left) grid.scrollLeft=offset(next)*scale;
      else if(offset(next+1)>left+available) grid.scrollLeft=(offset(next+1)-available)*scale;
      paint();
      const target=row.querySelector('[data-key="'+CSS.escape(times.key(next))+'"]');
      (target || grid).focus({preventScroll:true});
    };
    function dispose() {
      analysis.dispose();
      if (grid.isConnected && cellWidth) {
        timelinePositions.set(positionKey,position());
      }
      observer.disconnect();
      cancelAnimationFrame(scrollFrame);
      if (stopTimeline===dispose) stopTimeline=null;
    }
    stopTimeline=dispose;
  }
  function renderReport(query) {
    const index = reportIndex();
    const matchesName=identitySearch(query);
    const times = timelineDays(index);
    const stages = index.stageList.filter(stage=>
      matchesModelAndYear(stage.model,stage.secondary) &&
      matchesName(stage.model,stage.secondary));
    const toolbar = [];
    if (stages.length) toolbar.push('<span class="daily-check-status" role="status" aria-atomic="true"></span>');
    if (!readonly) {
      if (stages.length) toolbar.push(orderAnalysisButton(stages));
      else if (!index.stageList.length) toolbar.push(action('new-stage','新增发布日程'));
    }
    $('#actions').innerHTML = toolbar.join('');
    const shown = stages.slice(...paginator(stages.length));
    $('#count').textContent = '';
    if (!stages.length) { $('#content').innerHTML = empty(query||brand||model||year ? '没有匹配的车型' : '暂无车型', Boolean(query||brand||model||year)); return; }
    showTimeline(shown,stages.length,times);
  }
  function renderView(view,query) {
    stopTimeline?.();
    if (!Object.hasOwn(reportMetrics,view)) dailyCheck=null;
    orderAnalysisStages=[];
    if (!ready()) {
      $('#count').textContent = '';
      $('#pagination').innerHTML = $('#actions').innerHTML = '';
      $('#content').innerHTML = empty(current?.reason || '正在读取车型日程与填报数据…');
      return;
    }
    if (Object.hasOwn(reportMetrics,view)) {
      progressName=reportMetrics[view];
      renderReport(query);
    }
    else if (view==='businessTotals') renderTotals(query);
    else if (view==='channelStores') renderChannelStores(query);
    else renderSchedule(query);
  }

  function numericValue(value,percent=false) {
    const text = String(value).trim();
    if (!text) return null;
    const amount = Number(text.replace(/%$/,''));
    if (!Number.isFinite(amount) || amount<0) throw Error('数值须为有限的非负数');
    return percent || text.endsWith('%') ? amount/100 : amount;
  }
  function bindTimingPublication(form, row, record, fields) {
    const model=record[0], secondary=record[1]||'';
    const publishedStage=()=>current.publishedTimings?.find(item=>item[0]===model && item[1]===secondary);
    let baseline=publishedStage();
    if(!baseline)return;
    const title=$('#dialog-title').textContent;
    let revision=saved.revision;
    const panel=document.createElement('div');
    panel.className='wide timing-publication';
    panel.innerHTML='<div><strong>单独发布</strong><select aria-label="发布项目"></select><button type="button">核对变更</button></div><div role="status"></div>';
    form.querySelector('details').before(panel);
    const select=panel.querySelector('select'),button=panel.querySelector('button'),summary=panel.lastElementChild;
    const input=i=>form.elements['f'+(30+i)];
    let owner;
    if(!sessionUser && !$('#owner').value.trim()){
      const label=document.createElement('label');
      label.innerHTML='本次维护人<input id="write-owner" maxlength="100">';
      label.hidden=true;
      summary.after(label);
      owner=label.querySelector('input');
      owner.onkeydown=e=>{if(e.key==='Enter' && !e.isComposing){e.preventDefault();button.focus();}};
    }
    let reviewed=null;
    function update(event) {
      if(owner && event?.target===owner)return;
      reviewed=null;
      if(owner)owner.parentElement.hidden=true;
      if(!baseline){panel.hidden=true;return;}
      summary.replaceChildren();
      button.textContent='核对变更';
      const controls=form.elements;
      const sameStage=controls.f0.value.trim()===model && controls.f1.value.trim()===secondary;
      const pending=Object.keys(campaignTiming.sets).filter(id=>
        (id==='launch'||!controls.noSmallOrders.checked) &&
        campaignTiming.sets[id].some(i=>(input(i).value||null)!==baseline[i+2]));
      panel.hidden=!sameStage||!pending.length;
      const edited=pending.find(id=>campaignTiming.sets[id].some(i=>input(i)===event?.target));
      const selected=edited||select.value;
      select.replaceChildren(...pending.map(id=>new Option(campaignTiming.names[id],id)));
      select.hidden=pending.length<=1;
      panel.querySelector('strong').textContent=pending.length===1?'单独发布 · '+campaignTiming.names[pending[0]]:'单独发布';
      if(pending.length>1)select.add(new Option('以上一起发布','all'));
      if([...select.options].some(o=>o.value===selected))select.value=selected;
    }
    form.addEventListener('input',update);
    form.addEventListener('change',update);
    update();
    button.onclick=async()=>{
      if(busy || panel.hidden)return;
      const ids=select.value==='all'?[...select.options].slice(0,-1).map(o=>o.value):[select.value];
      const changes=Object.fromEntries(ids.map(id=>[id,campaignTiming.sets[id].map(i=>input(i).value||null)]));
      const request={model,secondary,revision,changes};
      const publishing=Boolean(reviewed);
      if(publishing && owner && !owner.value.trim()){
        owner.focus();
        owner.setCustomValidity('请填写维护人');
        owner.reportValidity();
        owner.setCustomValidity('');
        return;
      }
      let success,refreshed=false;
      await run(async()=>{
        $('#dialog-error').textContent='';
        if(!publishing){
          const result=await api('campaign/timing',request);
          if(!result.changed)throw Error('所选日程与已发布版本一致');
          reviewed=request;
          if(owner)owner.parentElement.hidden=false;
          campaignTiming.compare(summary,result,changes);
          button.textContent='确认发布';
          return;
        }
        success=await writeApi('campaign/timing-publish',reviewed);
        const columns=new Set(ids.flatMap(id=>campaignTiming.sets[id]).map(i=>31+i));
        const remaining=edits.filter(edit=>!(edit.sheet===summaryName && edit.row===row && columns.has(edit.col)));
        const latest=await api('campaign/state');
        if(!remaining.length && latest.revision===success.revision)accept(latest);
        else if(!saved.viewToken && latest.revision===success.revision){
          const preview=await api('campaign/preview',{revision:latest.revision,edits:remaining});
          saved=latest;current=preview;edits=remaining;undo=[];redo=[];
          renderKeepingScroll();
        }else{
          // The shared row order may have changed. Replay against the original view.
          const committedDates=[...columns].map(col=>({sheet:summaryName,row,col,value:form.elements['f'+(col-1)].value||null}));
          const next=remaining.concat(committedDates);
          current=await draftRequest('campaign/preview',next);
          edits=next;undo=[];redo=[];
          renderKeepingScroll();
        }
        // Keep other inputs in the open form, including edits that have not been applied yet.
        const committed=new Map();
        for(const field of fields)if(columns.has(field.i+1)){
          const key='f'+field.i;
          field.original=form.elements[key].value;
          committed.set(key,field.original);
        }
        initialForm=JSON.stringify(JSON.parse(initialForm).map(([key,value])=>[key,committed.get(key)??value]));
        refreshed=true;
      },publishing?'正在发布…':'正在核对…');
      if(success){
        const message='已发布 v'+success.publishedRevision+(success.projectionError?' · 快照待同步':'');
        if(!refreshed){
          baseline=null;
          update();
          $('#dialog-error').textContent=message+'，页面未刷新。'+$('#dialog-error').textContent;
          return;
        }
        if(!hasFormInput()){
          $('#dialog').close();
          notice(message,Boolean(success.projectionError));
        }else{
          revision=success.revision;
          baseline=publishedStage();
          update();
          $('#dialog-title').textContent=title+' · '+message;
        }
      }else if(reviewed && !publishing){
        (owner && !owner.value.trim()?owner:button).focus({preventScroll:true});
        panel.scrollIntoView({block:'nearest'});
      }
    };
  }

  function dateField(label) { return label==='留资' || String(label).includes('日期') || String(label).endsWith('延期至'); }
  function rowForm(info,row,indexes,title,groups=null,readOnly=readonly) {
    const r = info.rows[row-1] || [];
    const head = (info.headerRows || [1]).filter(x=>x<=row).at(-1) || 1;
    const labels = info.rows[head-1];
    const changes = [];
    function control(i) {
      const field = labels[i]==='小订发布时间' ? '小订发布时段' : String(fieldLabel(labels[i]));
      const adminTotal = canReviewTotals && info.name===summaryName && readOnlyTotalColumns.includes(i);
      const computed = !adminTotal && isComputed(info,row,i+1);
      const date = dateField(field);
      const number = !date && field!=='二级代际名' && (info.name===summaryName ? i>=12 && i!==priceTier : i>0);
      const percent = /率|占比/.test(field);
      let val = r[i] ?? '';
      if (percent && typeof val === 'number') val = Number((val*100).toFixed(10));
      if (date) val = dateText(val);
      const unit = percent?'（%）':'';
      const label = field==='留资'?'留资日期':field;
      const total = info.name===summaryName && totalColumns.includes(i);
      const historicSmallTotal = total && noSmallOrders(r) && smallOrderTotals.includes(i);
      const planned=groups===scheduleGroups && r.slice(30,34).some(Boolean) && [8,9,10,11,12,13].includes(i);
      const heading = (planned?'原定':'')+esc(label)+unit;
      const totalAttr = total ? ` data-review-total="${i}"` : '';
      if (readOnly || computed || historicSmallTotal) return `<label>${heading}<output aria-label="${esc(label)}${unit}"${totalAttr}>${esc(val==='NA' && date ? '无小订' : displayValue(val))}</output></label>`;
      // Keep the manual input empty when the visible total is a daily fallback.
      const autoTotal = adminTotal && i!==21;
      const daily = autoTotal ? current.reviewDailyTotals?.[row]?.[i+1] : null;
      if (autoTotal && !info.manualTotals?.includes(row+':'+(i+1))) val='';
      const fallback = Number.isFinite(daily) ? ` placeholder="${daily}"` : '';
      const type = date?'date':number?'number':'text';
      const opts = number?'min="0" step="any"':'maxlength="256"';
      changes.push({i,number,percent,adminTotal,original:String(val)});
      const accessibleLabel = total ? ` aria-label="${esc(label)}"${totalAttr}` : '';
      const list = i===0 ? 'required list="campaign-models"' : field==='小订发布时段' ? 'list="small-order-periods"'
        : field==='价格档位' ? 'list="price-tiers"' : '';
      return `<label>${heading}<input name="f${i}" type="${type}"${accessibleLabel}${fallback} ${opts} value="${esc(date && val==='NA' ? '' : val)}" ${list}></label>`;
    }
    const renderFields = columns => columns.filter(i=>used(labels[i])).map(control).join('');
    const controls = groups ? groups.map(([name,columns])=>{
      const smallPeriod=groups===scheduleGroups && columns.includes(8);
      if (smallPeriod && readOnly && noSmallOrders(r)) return '<fieldset class="wide campaign-field-group"><legend>小订期</legend>无小订</fieldset>';
      const toggle=smallPeriod && !readOnly ? `<label class="check-label"><input type="checkbox" name="noSmallOrders" aria-controls="small-order-dates"${noSmallOrders(r)?' checked':''}>无小订</label>` : '';
      const attrs=toggle ? ` id="small-order-dates"${noSmallOrders(r)?' hidden':''}` : '';
      const specs = groups===scheduleGroups && columns.includes(priceTier) ? ' vehicle-fields' : '';
      return `<fieldset class="wide campaign-field-group"><legend>${esc(name)}</legend>${toggle}<div class="form${specs}"${attrs}>${renderFields(columns)}</div></fieldset>`;
    }).join('') : renderFields(indexes);
    const suggestions = indexes.includes(0) ? `<datalist id="campaign-models">${modelNames().map(name=>option(name,name,'')).join('')}</datalist>` : '';
    const tiers = !readOnly && groups===scheduleGroups
      ? `<datalist id="price-tiers">${[...new Set(stages().map(row=>row[priceTier]).filter(used))].map(tier=>option(tier,tier,'')).join('')}</datalist>` : '';
    const periods = !readonly && info.name===summaryName && indexes.includes(5)
      ? '<datalist id="small-order-periods"><option value="上午"></option><option value="下午"></option><option value="晚上"></option></datalist>' : '';
    let remove='';
    if (groups===scheduleGroups && !readOnly && row<=info.rows.length) {
      const count=stages().filter(stage=>stage[0]===r[0]).length;
      remove=`<details class="wide"><summary>删除车型</summary><p>将删除「${esc(r[0])}」的 ${count} 条日程、填报数据和购车权益。同车系还有其他年款，或已在竞品页单独登记时，保留竞品清单。</p>
        ${action('delete-model','确认删除车型',`class="link danger" data-row="${row}"`)}</details>`;
    }
    modal(title,`<form class="form campaign-form">${controls}${suggestions}${tiers}${periods}${remove}</form>`, readOnly?null:async values=>{
      const pending = [];
      for (const {i,number,percent,adminTotal,original} of changes) {
        const noOrders = groups===scheduleGroups && values.has('noSmallOrders');
        if (noOrders && (i===5 || i===12)) continue;
        const raw = noOrders && [30,31,32].includes(i) ? '' : noOrders && (i===8 || i===9) ? 'NA' : String(values.get('f'+i)).trim();
        if (raw===original) continue;
        pending.push({sheet:info.name,row,col:i+1,value:number?numericValue(raw,percent):raw||null,...(adminTotal?{adminTotal:true}:{})});
      }
      const rosterChange=groups===scheduleGroups && pending.some(edit=>edit.col===1 || edit.col===2);
      const renameEdit=groups===scheduleGroups && row<=info.rows.length
        ? pending.find(edit=>edit.sheet===summaryName && edit.col===1 && edit.value && edit.value!==r[0])
        : null;
      const oldModelName=renameEdit ? r[0] : null;
      const newModelName=renameEdit ? renameEdit.value : null;
      const stepGroup=rosterChange?scheduleExcel.nextStep(true):undefined;
      if (oldModelName && !productProfiles.ready()) await productProfiles.load();
      await apply(pending,stepGroup);
      if (oldModelName && newModelName && !stages().some(stage=>stage[0]===oldModelName)) {
        productProfiles.renameScheduledModel(oldModelName,newModelName,stepGroup);
      }
    },'应用');
    const switchSmallOrders=$('#dialog-body [name=noSmallOrders]');
    if(switchSmallOrders){
      const form=switchSmallOrders.form;
      if(row<=info.rows.length && current.publishedRevision)bindTimingPublication(form,row,r,changes);
      const smallEnd=form.elements.f9, launch=form.elements.f10;
      let midnight=dayNumber(launch.value)-dayNumber(smallEnd.value)===1;
      function syncBoundary(event){
        const source=event.target;
        smallEnd.setCustomValidity('');
        launch.setCustomValidity('');
        if(switchSmallOrders.checked || !source.value)return;
        try {
          if(source===launch){
            const gap=dayNumber(launch.value)-dayNumber(smallEnd.value);
            if(gap===0 || gap===1)midnight=gap===1;
            else smallEnd.value=offsetDate(launch.value,midnight?-1:0);
          }else{
            launch.value=offsetDate(smallEnd.value,midnight?1:0);
          }
        }catch(error){
          source.setCustomValidity(error.message);
          source.reportValidity();
        }
      }
      smallEnd.onchange=launch.onchange=syncBoundary;
      switchSmallOrders.onchange=()=>{
        $('#small-order-dates').hidden=switchSmallOrders.checked;
        smallEnd.setCustomValidity('');
        launch.setCustomValidity('');
      };
      const blind=form.elements.f30,reveal=form.elements.f31;
      blind.onchange=()=>{
        if(blind.value&&!reveal.value&&form.elements.f8.value>blind.value)reveal.value=form.elements.f8.value;
        if(!blind.value)reveal.value='';
      };
    }
    if(info.name===summaryName && row>info.rows.length) {
      const form=$('#dialog-body form');
      const manual=new Set();
      const specs=vehicleSpecs.filter(i=>form.elements['f'+i]);
      for(const i of specs) form.elements['f'+i].oninput=()=>manual.add(i);
      form.elements.f0.oninput=()=>{
        const name=form.elements.f0.value.trim();
        const existing=stages().filter(r=>r[0]===name);
        const common=i=>{
          const values=[...new Set(existing.map(r=>r[i]).filter(used))];
          return values.length===1?values[0]:'';
        };
        for(const index of specs) {
          if(!manual.has(index))form.elements['f'+index].value=common(index);
        }
      };
    }
    bindSubmit();
  }
  function bindSubmit() {
    initialForm=formSnapshot();
    const form = $('#dialog-body form');
    if (form) form.onsubmit = e=>{e.preventDefault();if (!readonly) $('#confirm').click();};
  }
  function normalizedDay(raw) {
    const match=/^(?:D?0*([1-9]\d*)|第0*([1-9]\d*)天)$/i.exec(raw);
    const day=match && (match[1] || match[2]);
    if (!day || !Number.isSafeInteger(Number(day))) throw Error('日序须为 D1、D2 等正整数');
    return 'D'+day;
  }
  function offsetDate(date,offset) {
    if (!date) throw Error('无法确定该阶段的小订开始日期，请在「车型与日程」核对后再按日序填报');
    const value=new Date((dayNumber(date)+offset)*86400000);
    if (!Number.isFinite(value.getTime()) || value.getUTCFullYear()>9999 || value.getUTCFullYear()<1) throw Error('日期超出有效范围');
    return value.toISOString().slice(0,10);
  }
  let orderAnalysisStages=[];
  function orderAnalysisButton(entries) {
    const stages=new Map();
    for (const {model,secondary} of entries) {
      const pair=[model,secondary];
      stages.set(JSON.stringify(pair),pair);
    }
    orderAnalysisStages=[...stages.values()];
    return action('order-analysis','按自动分析填报');
  }
  async function previewOrderAnalysis() {
    const scopeStages=orderAnalysisStages;
    const scopeSheet=view==='businessTotals'?summaryName:reportMetrics[view];
    if (!scopeStages.length) return;
    let preview;
    await run(async()=>{
      preview=scopeSheet!==summaryName && dailyCheck
        ? await readDailyAnalysis(dailyCheck,scopeSheet,scopeStages,true)
        : await draftRequest('campaign/order-analysis-preview',edits,{scopeStages,scopeSheet});
    },'正在读取订单分析…');
    if (!preview || tab!=='reporting' || scopeSheet!==(view==='businessTotals'?summaryName:reportMetrics[view])) return;

    const {dataThrough,notes=[]}=preview;
    const rows=preview.rows.filter(row=>row.sheet===scopeSheet);
    const selected=new Set();
    const writable=row=>row.edit && !row.partial && used(row.after) && row.before!==row.after;
    rows.forEach((row,i)=>{if (writable(row) && !used(row.before)) selected.add(i);});
    const candidates=[], snapshots=[], matched=[], derived=[], skipped=[];
    rows.forEach((row,i)=>{
      if (writable(row)) candidates.push(i);
      else if (row.partial) snapshots.push(i);
      else if (row.derived && used(row.after)) derived.push(i);
      else if (used(row.after)) matched.push(i);
      else skipped.push(i);
    });
    const hasChanges=candidates.length>0;
    const pageLength=50;
    function resultsTable(id,count) {
      const paging=count>pageLength ? '<div class="pagination"><button type="button" data-prev>上一页</button><span data-page-count></span><button type="button" data-next>下一页</button></div>' : '';
      return `<div data-results="${id}"><div class="scroll"><table><thead><tr><th>选择</th><th>车型与阶段</th><th>填报指标</th><th>当前值</th><th>订单分析值</th><th>核对结果</th></tr></thead><tbody></tbody></table></div>${paging}</div>`;
    }
    const models=[...new Set(scopeStages.map(([model])=>model))];
    const displayField=row=>row.sheet===summaryName?fieldLabel(row.field):row.field;
    const present=new Set(rows.filter(row=>row.stageTotal).map(displayField));
    const metrics=totalColumns.map(col=>fieldLabel(sheet(summaryName).rows[0][col])).filter(label=>present.has(label));
    const days=[...new Set(rows.map(row=>row.day).filter(Number.isInteger))].sort((a,b)=>a-b);
    let modelFilter='', metricFilter='', dayFilter=0, filledFilter='', comparisonFilter='';
    function comparison(row) {
      if (row.partial || !used(row.before) || !used(row.after)) return 'unknown';
      return row.before===row.after?'same':'different';
    }
    function inScope(i) {
      const row=rows[i];
      if (modelFilter && row.model!==modelFilter) return false;
      if (metricFilter && displayField(row)!==metricFilter) return false;
      if (dayFilter && row.day!==dayFilter) return false;
      if (filledFilter) {
        // Diagnostic summaries can cover multiple cells with different current values.
        if (!row.day && !row.stageTotal && !row.unfilled) return false;
        if ((filledFilter==='yes')!==used(row.before)) return false;
      }
      return !comparisonFilter || comparisonFilter===comparison(row);
    }
    const html=`<section class="order-analysis-preview">
      <div class="order-analysis-filters">
      <label>车型 <select data-model-filter>${option('','全部车型','')}${models.map(m=>option(m,m,'')).join('')}</select></label>
      ${scopeSheet===summaryName?`<label>填报指标 <select data-metric-filter>${option('','全部指标','')}${metrics.map(m=>option(m,m,'')).join('')}</select></label>`:
        `<label>日序 <select data-day-filter>${option('','全部日序','')}${days.map(day=>option(String(day),'D'+day,'')).join('')}</select></label>`}
      <label>是否已有填报值 <select data-filled-filter><option value="">全部</option><option value="yes">已填报</option><option value="no">未填报</option></select></label>
      <label>与填报值是否一致 <select data-comparison-filter><option value="">全部</option><option value="same">一致</option><option value="different">不一致</option><option value="unknown">无法比较</option></select></label>
      </div>
      <div class="order-analysis-summary">
        <p data-counts></p>
        <div class="order-analysis-bulk" data-bulk-actions hidden>
          <button type="button" data-bulk="all">全选可填</button>
          <button type="button" data-bulk="blank">仅选空值</button>
          <button type="button" data-bulk="none">清空选择</button>
        </div>
      </div><div data-quantities></div>
      ${notes.length ? `<details><summary>本次取数的源表提示（${notes.length}）</summary><ul>${notes.map(note=>`<li>${esc(note)}</li>`).join('')}</ul></details>` : ''}
      <details data-skipped><summary></summary><div data-missing></div></details></section>`;
    modal('按自动分析填报 · '+viewLabels[view],html,hasChanges ? async()=>{
      // Keep the service's edit order: adding a date can shift physical cell coordinates.
      const changes=rows.filter((_,i)=>inScope(i) && selected.has(i)).map(row=>row.edit);
      if (!changes.length) return false;
      await apply(changes);
      notice('已应用 '+changes.length+' 项填报值');
    } : null,'应用');
    if (!hasChanges) $('#cancel').textContent='关闭';
    const panel=$('#dialog-body .order-analysis-preview');
    function updateButton() {
      const count=[...selected].filter(inScope).length;
      $('#confirm').textContent=`应用（${count}）`;
      $('#confirm').disabled=!count;
    }
    function resultRow(i) {
      const row=rows[i], stage=stageLabel(row.model,row.secondary), field=displayField(row);
      const when=[row.day?'D'+String(row.day).replace(/^D/i,''):'',row.stageTotal && row.date?'截至 '+row.date:row.date].filter(Boolean).join(' · ');
      const label=[stage,field,when].filter(Boolean).join(' · ');
      const box=writable(row)?`<label class="row-hit"><input type="checkbox" data-index="${i}" aria-label="${esc(label)}" ${selected.has(i)?'checked':''}></label>`:'—';
      const status=row.reason || (row.partial?'分时快照，仅预览':used(row.before)?(row.before===row.after?'一致':'不一致'):row.derived?'当前值为空':'填补空值');
      const kind=row.reason?'muted':row.partial?'partial':used(row.before)?(row.before===row.after?'same':'diff'):row.derived?'muted':'fill';
      return `<tr><td${writable(row)?' class="check-cell"':''}>${box}</td><td>${esc(stage)}</td><td>${esc(field)}${when?`<small>${esc(when)}</small>`:''}</td>
        <td>${esc(numericText(row.before))}</td><td>${esc(numericText(row.after))}</td>
        <td><span class="oa-status oa-${kind}">${esc(status)}</span>${row.source?`<small>${esc(row.source)}</small>`:''}</td></tr>`;
    }
    function showResults(id,indices) {
      if (!indices.length) return;
      const group=panel.querySelector(`[data-results="${id}"]`);
      const pages=Math.ceil(indices.length/pageLength);
      const renderPage=at=>{
        const start=at*pageLength;
        group.querySelector('tbody').innerHTML=indices.slice(start,start+pageLength).map(resultRow).join('');
        if (pages<=1) return;
        group.querySelector('.scroll').scrollTop=0;
        group.querySelector('[data-page-count]').textContent=`第 ${at+1} / ${pages} 页`;
        const prev=group.querySelector('[data-prev]'), next=group.querySelector('[data-next]');
        prev.disabled=at===0;
        next.disabled=at===pages-1;
        prev.onclick=()=>renderPage(at-1);
        next.onclick=()=>renderPage(at+1);
      };
      renderPage(0);
    }
    function filterResults() {
      modelFilter=panel.querySelector('[data-model-filter]').value;
      metricFilter=panel.querySelector('[data-metric-filter]')?.value || '';
      dayFilter=Number(panel.querySelector('[data-day-filter]')?.value || 0);
      filledFilter=panel.querySelector('[data-filled-filter]').value;
      comparisonFilter=panel.querySelector('[data-comparison-filter]').value;
      const changes=candidates.filter(inScope), same=matched.filter(inScope), partial=snapshots.filter(inScope), missing=skipped.filter(inScope);
      const calculated=derived.filter(inScope);
      const quantities=changes.concat(calculated,same,partial);
      const stages=scopeStages.filter(([model])=>!modelFilter || model===modelFilter).length;
      panel.querySelector('[data-counts]').textContent=`${stages} 个车型阶段 · 可填报 ${changes.length} 项${calculated.length?' · 计算核对 '+calculated.length+' 项':''}${same.length?' · 一致 '+same.length+' 项':''}${partial.length?' · 快照 '+partial.length+' 项':''}${dataThrough?' · 本次取数最近日期 '+dataThrough:''}`;
      panel.querySelector('[data-bulk-actions]').hidden=!changes.length;
      panel.querySelector('[data-quantities]').innerHTML=quantities.length ? resultsTable('quantities',quantities.length) : (metricFilter || dayFilter || filledFilter || comparisonFilter ? '<p>当前筛选没有匹配的数量</p>' : '<p>当前范围没有可填报的变更</p>');
      const detail=panel.querySelector('[data-skipped]');
      detail.hidden=!missing.length;
      detail.querySelector('summary').textContent=`未取数（${missing.length}）`;
      detail.querySelector('[data-missing]').innerHTML=missing.length ? resultsTable('skipped',missing.length) : '';
      showResults('quantities',quantities);
      showResults('skipped',missing);
      updateButton();
    }
    panel.querySelector('.order-analysis-filters').onchange=filterResults;
    panel.querySelector('[data-bulk-actions]').onclick=event=>{
      const bulk=event.target.closest('[data-bulk]')?.dataset.bulk;
      if (!bulk) return;
      for (const i of candidates) {
        if (!inScope(i)) continue;
        if (bulk==='all' || (bulk==='blank' && !used(rows[i].before))) selected.add(i);
        else selected.delete(i);
      }
      for (const box of panel.querySelectorAll('[data-results="quantities"] tbody [data-index]')) {
        box.checked=selected.has(Number(box.dataset.index));
      }
      updateButton();
    };
    panel.onchange=event=>{
      if (!event.target.matches('[data-index]')) return;
      const i=Number(event.target.dataset.index);
      if (event.target.checked) selected.add(i);
      else selected.delete(i);
      updateButton();
    };
    filterResults();
  }
  function entryForm(target) {
    const daily = progressName===dailyName;
    const info = sheet(progressName);
    const title = viewLabels[view];
    const amountName = daily?'小订量':'数量';
    const stage=reportIndex().models.get(target.model)?.get(target.secondary);
    if (!stage || daily && !stage.start) throw Error('请核对小订开始日期');
    const records=(stage.records.get(info.name) || []).filter(r=>!target.row || r.row===Number(target.row));
    const dayInput = `<label>日序<input type="number" name="day" min="1" step="1" ${target.key?'readonly':''} required></label>`;
    const dayControl = daily ? `<div class="field-with-hint">${dayInput}<small class="muted field-hint" data-day-date></small></div>` : dayInput;
    const inputs = `${dayControl}<label>${amountName}<input name="amount" type="number" min="0" step="1"></label>`;
    let sourceCell=null;
    const storageKey=raw=>daily?offsetDate(stage.start,Number(raw.slice(1))-1):raw;
    modal('修改 · '+title,`<form class="form campaign-form">${stageSelect(target)}${inputs}</form>`,async values=>{
      const [model,secondary]=JSON.parse(values.get('stage'));
      const raw=String(values.get('amount')).trim();
      const value=raw===''?null:Number(raw);
      if (value!==null && (!Number.isSafeInteger(value) || value<0)) throw Error('数量须为非负整数');
      const key=storageKey(normalizedDay(String(values.get('day'))));
      if (sourceCell) {
        if ((sourceCell.value ?? null)!==value) await apply([{sheet:info.name,row:sourceCell.row,col:sourceCell.col,value}]);
      } else {
        const destination=daily?{date:key}:{section:1,day:Number(key.slice(1))};
        await apply([{sheet:info.name,model,secondary,...destination,value}]);
      }
    },'应用');
    const form=$('#dialog-body form');
    const control=form.elements.day, amount=form.elements.amount;
    function syncAmount() {
      let label;
      if (control.validity.valid) {
        try { label=storageKey(normalizedDay(control.value)); }
        catch { /* Invalid or out-of-range input is reported when submitted. */ }
      }
      if (daily) {
        const hint=form.querySelector('[data-day-date]');
        if (hint) hint.textContent=label ? '对应日期 '+label : '';
      }
      const found=[];
      for (const record of records) {
        const col=record.columns.get(label);
        if(col && (!target.col || col===Number(target.col))) found.push({row:record.row,col,value:record.values[col-1]});
      }
      sourceCell=found.length===1?found[0]:null;
      amount.value=sourceCell?.value ?? '';
      amount.required=!used(sourceCell?.value);
    }
    if (target.key) control.value=target.key.slice(1);
    else if (daily) control.value=stage.lastDate ? Math.max(1,dayNumber(stage.lastDate)-dayNumber(stage.start)+2) : 1;
    else {
      const block=progressBlock();
      const record=records.length===1?records[0].values:[];
      const last=block.days.filter(i=>used(record[i])).at(-1);
      control.value=last===undefined?1:Number(block.labels[last].slice(1))+1;
    }
    control.addEventListener('input',syncAmount);
    syncAmount();
    if (target.key) {
      amount.focus();amount.select();
    }
    bindSubmit();
  }
  function dailyDetail(target) {
    const entries=dailyEntries(target);
    const stage=reportIndex().models.get(target.model)?.get(target.secondary);
    const readOnly=readonly || stage?.noSmallOrders;
    const title=stageLabel(target.model,target.secondary)+' · '+viewLabels.dailyOrders;
    if (!entries.length) return modal(title,empty('暂无小订记录'));
    const fields=entries.map(({date,row,value},i)=>{
      const repeated=entries[i-1]?.date===date || entries[i+1]?.date===date;
      const source=repeated?'第 '+row+' 行':'';
      const offset=stage.start ? dayNumber(date)-dayNumber(stage.start) : null;
      const day=offset===null ? date : offset<0?'开始前 '+(-offset)+' 天':'D'+(offset+1);
      const dayCell=esc(day)+(repeated?`<small>${source}</small>`:'');
      const input=`<input type="number" name="n${i}" aria-label="${esc([day,source,'小订量'].filter(Boolean).join(' '))}" min="0" step="1" value="${esc(value)}">`;
      return `<tr><td>${dayCell}</td><td>${readOnly?esc(numericText(value)):input}</td></tr>`;
    }).join('');
    modal(title,`<form class="campaign-form">${table([stage.start?'日序':'日期','小订量'],fields)}</form>`,readOnly?null:async values=>{
      const changes=[];
      entries.forEach(({row,col,value},i)=>{
        const raw=values.get('n'+i);
        const next=raw.trim()===''?null:Number(raw);
        if (next!==null && (!Number.isSafeInteger(next) || next<0)) throw Error('小订量须为非负整数');
        if (next!==value) changes.push({sheet:dailyName,row,col,value:next});
      });
      await apply(changes);
    },'应用');
    bindSubmit();
  }
  function handle(button) {
    const kind=button.dataset.campaignAction;
    if(!ready())return;
    const target=button.dataset;
    const row=Number(target.row);
    if(kind==='report-detail'){
      if(progressName===dailyName)return dailyDetail(target);
      if(!row)return modal(stageLabel(target.model,target.secondary)+' · '+viewLabels[view],empty('暂无进度记录'));
      const p=progressBlock();
      const record=p.s.rows[row-1];
      const secondary=record[p.labels.indexOf('二级代际名')] || '';
      const subject=stageLabel(record[0],secondary);
      const stage=reportIndex().models.get(record[0])?.get(secondary);
      rowForm(p.s,row,p.days,subject+' · '+viewLabels[view],null,readonly || (stage && !acceptsMetric(stage)));
      return;
    }
    if(kind==='stage'||kind==='totals'){
      const s=sheet(summaryName);
      const record=s.rows[row-1];
      const subject=stageLabel(record[0],record[1]);
      if(kind==='stage')return rowForm(s,row,scheduleColumns,subject+' · 车型与日程',scheduleGroups);
      return reviewTotals(s,row,subject);
    }
    if(kind==='store-today') {storeDay=storeToday();return renderKeepingScroll();}
    if(kind==='store-cell')return editStoreCell(target.subject,target.channel);
    if(readonly)return;
    if(kind==='add-channel')return editStoreCell();
    if(kind==='delete-model') {
      const name=sheet(summaryName).rows[row-1][0];
      return run(async()=>{
        if (!productProfiles.ready()) await productProfiles.load();
        const group=scheduleExcel.nextStep(true);
        await apply([{sheet:summaryName,action:'deleteModel',value:name}],group);
        productProfiles.removeScheduledModel(name,group);
        $('#dialog').close();
      });
    }
    if(kind==='new-stage') switchView('schedule');
    if(kind==='new-stage'||kind==='add-stage') {
      const s=sheet(summaryName);
      return rowForm(s,s.rows.length+1,scheduleColumns,'新增车型',scheduleGroups);
    }
    if(kind==='order-analysis') return previewOrderAnalysis();
    if(kind==='report-cell'||kind==='report-entry')return entryForm(target);
  }
  function downloadTemplate() {
    const source=saved.publishedRevision?'published':'draft';
    return download('campaign/template?scope=reporting&source='+source,undefined,'小订首销填报.xlsx');
  }
  async function openExport() {
    if(!ready())return;
    const check=(name,value,label)=>`<label><input type="checkbox" name="${name}" value="${esc(value)}" ${name==='sheets'?'checked':''}>${esc(label)}</label>`;
    const publishedData=saved.publishedRevision?await api('campaign/published'):null;
    const exportData=publishedData||saved;
    const sheetBoxes=dataset=>dataset.sheets.filter(isConfigSheet).map(s=>check('sheets',s.name,s.name)).join('');
    const stageName=key=>JSON.parse(key).filter(Boolean).join(' · ');
    const modelBoxes=(dataset,selected=[])=>{
      const rows=dataset.sheets.find(s=>s.name===summaryName).rows.slice(1);
      const keys=new Set(rows.filter(r=>r[0]).map(r=>JSON.stringify([r[0],r[1]||''])));
      // Keep missing selections visible so a version switch cannot silently export every model.
      const missing=selected.filter(key=>!keys.has(key));
      return [...keys,...missing].map(key=>check('models',key,stageName(key)+(keys.has(key)?'':'（该版本无此阶段）'))).join('');
    };
    const models=modelBoxes(exportData);
    const sheetOptions=`<fieldset><legend>工作表</legend><div class="members campaign-export-sheets">${sheetBoxes(exportData)}</div></fieldset>
      <fieldset class="campaign-window"><legend>小订日期范围</legend><div class="form">
        <label>开始日期<input type="date" name="dateFrom"></label><label>截止日期<input type="date" name="dateTo"></label></div></fieldset>`;
    modal('导出小订首销填报',`<form class="campaign-export"><label>数据版本<select name="source">
      ${saved.publishedRevision ? '<option value="published">已发布数据</option>':''}<option value="draft">已保存草稿</option></select></label>
      ${sheetOptions}
      <details class="campaign-export-models" ${models?'':'hidden'}><summary>筛选车型（默认全部）</summary><div class="members">${models}</div></details></form>`,async values=>{
      const sheets=values.getAll('sheets');
      if(!sheets.length)throw Error('请至少选择一个工作表');
      const selection={scope:'reporting',sheets,models:values.getAll('models').map(key=>JSON.parse(key)),source:values.get('source')};
      if(sheets.includes(dailyName)) {
        const start=values.get('dateFrom'),end=values.get('dateTo');
        if(start && end && start>end)throw Error('小订截止日期不能早于开始日期');
        if(start)selection.dateFrom=start;
        if(end)selection.dateTo=end;
      }
      await download('campaign/export',selection,'小订首销填报.xlsx');
    },'下载 Excel');
    const sheetArea=$('.campaign-export-sheets');
    const updateWindow=()=>{$('.campaign-window').hidden=!sheetArea.querySelector(`[value="${dailyName}"]`)?.checked;};
    sheetArea.onchange=updateWindow;
    const area=$('.campaign-export-models');
    const checkedKeys=()=>[...area.querySelectorAll('input:checked')].map(input=>input.value);
    const showSelection=()=>{
      const keys=checkedKeys();
      area.querySelector('summary').textContent=keys.length
        ? '筛选车型（已选 '+keys.length+'） · '+keys.slice(0,2).map(stageName).join('、')+(keys.length>2?'…':'')
        : '筛选车型（默认全部）';
    };
    area.onchange=showSelection;
    $('[name="source"]').onchange=e=>{
      const selected=e.target.value==='published'?publishedData:saved;
      const unchecked=new Set([...sheetArea.querySelectorAll('input:not(:checked)')].map(input=>input.value));
      sheetArea.innerHTML=sheetBoxes(selected);
      for(const input of sheetArea.querySelectorAll('input'))input.checked=!unchecked.has(input.value);
      updateWindow();
      const keys=checkedKeys();
      const names=modelBoxes(selected,keys);
      area.querySelector('.members').innerHTML=names;
      for(const input of area.querySelectorAll('input')) input.checked=keys.includes(input.value);
      area.hidden=!names;
      showSelection();
    };
  }
  async function importModule(files,scope) {
    if (files.length!==1) throw Error('请选择一份 Excel 工作簿');
    const [file]=await encodeWorkbooks(files);
    const {edits:changes}=await draftRequest('campaign/module-import-preview',edits,{...file,scope});
    const counts=new Map();
    for (const edit of changes) counts.set(edit.sheet,(counts.get(edit.sheet)||0)+1);
    const summary=[...counts].map(([name,count])=>`<dt>${esc(name)}</dt><dd>${count} 处更改</dd>`).join('');
    modal('导入预览',`<div class="file-list"><span>${esc(file.name)}</span></div>${summary?`<dl>${summary}</dl>`:empty('没有可导入的更改')}`,
      changes.length ? ()=>apply(changes) : null,'应用');
    if (!changes.length) $('#cancel').textContent='关闭';
  }
  return {ready,isDirty,summaryName,reportMetrics,modelNames,reportStages,fieldLabel,historyLine,hasPendingPublish,
    hasUnpublishedChanges:()=>Boolean(current?.hasUnpublishedChanges),applyDisplayNames,
    canUndo:()=>undo.length>0,canRedo:()=>redo.length>0,undo:()=>run(()=>stepLocal(true)),redo:()=>run(()=>stepLocal(false)),
    displayName,identitySearch,historyStep:back=>(back?undo:redo).at(-1)?.group,stepLocal,clearRedo:()=>{redo=[];},
    apply,accept,describeScheduleChanges,chooseConflicts,saveWithProfiles:profiles=>saveWithChoices({},profiles),
    categoryRequest:(path,extra,request)=>draftRequest(path,edits,extra,request),
    render:renderView,load,hasPendingProjection,handle,save,preparePublish,openExport,downloadTemplate,importModule};
})();
