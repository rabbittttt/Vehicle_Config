'use strict';

const campaignEditor = (() => {
  const draftName = '车型日程与填报草稿';
  const summaryName = '阶段汇总';
  const dailyName = '小订进度';
  const summaryLabels = new Map(Object.entries({
    '小订转大定量':'总小转大', '直接大定量':'总直接大定', '大定量':'总大定',
    '小订后退定':'小订及首销期退订总数', '首销期净大定':'首销期留存大定',
  }));
  const fieldLabel = name => summaryLabels.get(name) ?? name;
  const reportMetrics = {
    dailyOrders:dailyName, smallOrderCancellations:'小订期退订进度', conversions:'小转大进度',
    directOrders:'直接大定进度', launchCancellations:'首销期退订进度',
  };
  const configSheetNames = new Set([summaryName, ...Object.values(reportMetrics)]);
  const isConfigSheet = sheet => configSheetNames.has(sheet.name);
  const smallOrderMetrics = new Set([dailyName, reportMetrics.smallOrderCancellations, reportMetrics.conversions]);
  const noSmallOrders = row => row[8]==='NA' && row[9]==='NA';
  const acceptsMetric = stage => !(stage.noSmallOrders && smallOrderMetrics.has(progressName));
  let saved, current;
  let edits = [], undo = [], redo = [];
  let uncertainPublish = null;
  let progressName = dailyName, lastModel = '';

  const ready = () => Boolean(current?.available);
  const isDirty = () => edits.length > 0;
  const hasPendingProjection = () => Boolean(saved?.projectionPending);
  const canUndoImport = () => Boolean(saved?.canUndoImport && !isDirty());
  const sheet = name => current?.sheets.find(item => item.name === name);
  const reportingSheets = () => current.sheets.filter(info=>Object.values(reportMetrics).includes(info.name));
  async function draftRequest(path,changes,extra={},request=api) {
    const body={revision:saved.revision,viewToken:saved.viewToken,merge:true,edits:changes,...extra};
    try {
      return await request(path,body);
    } catch(error) {
      if (error.status!==409 || !error.details?.needsBase) throw error;
      return request(path,{...body,baseSheets:saved.sheets});
    }
  }

  function accept(result) {
    saved = current = result;
    uncertainPublish = null;
    edits = []; undo = []; redo = [];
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
    edits = next; current = result; renderKeepingScroll();
  }
  function conflictValue(value) {
    if (value===null || value===undefined || value==='') return '（空）';
    if (Array.isArray(value)) {
      if (value.every(date=>date==='NA')) return '无小订';
      return '开始 '+conflictValue(value[0])+'　结束 '+conflictValue(value[1]);
    }
    if (typeof value==='object') return conflictValue(value.value)+(value.manual?'（手动核定）':'（自动回填）');
    return String(value);
  }
  function chooseConflicts(conflicts,previous,owner,profiles) {
    const fields=conflicts.map((item,i)=>{
      const heading=[item.sheet,item.model,item.secondary,fieldLabel(item.field)].filter(Boolean).map(esc).join(' · ');
      const choice=(key,label,value)=>`<label><input type="radio" name="c${i}" value="${key}" required><span>${label}<strong>${esc(conflictValue(value))}</strong></span></label>`;
      if (item.structural) return `<fieldset data-save-conflict><legend>${heading}</legend>
        <p>${esc(conflictValue(item.current))}</p><p class="muted">我的修改　${esc(conflictValue(item.local))}</p>
        <label><input type="radio" name="c${i}" value="theirs" required>放弃此处修改</label></fieldset>`;
      return `<fieldset data-save-conflict><legend>${heading}</legend>
        <p class="muted">原值　${esc(conflictValue(item.base))}</p>
        ${choice('mine','保留我的值',item.local)}${choice('theirs','采用当前草稿值',item.current)}
      </fieldset>`;
    }).join('');
    writeModal('解决保存冲突',`<form data-save-conflicts>${fields}</form>`,values=>{
      const choices={...previous};
      conflicts.forEach((item,i)=>{choices[item.id]={choice:values.get('c'+i),current:item.current};});
      return saveWithChoices(choices,profiles);
    },'保存所选结果');
    if (owner && !sessionUser) $('#write-owner').value=owner;
  }
  async function saveWithChoices(resolutions,profiles) {
    const owner=($('#dialog[open] #write-owner') || $('#owner')).value.trim();
    try {
      if (profiles) {
        const result=await draftRequest('campaign/profile-save',edits,{...profiles,resolutions},writeApi);
        accept(result.campaign);
        productProfiles.accept(result.profiles);
      } else accept(await draftRequest('campaign/save',edits,{resolutions},writeApi));
    } catch(error) {
      if (error.status!==409 || !error.details?.conflicts?.length) throw error;
      chooseConflicts(error.details.conflicts,resolutions,owner,profiles);
      return false;
    }
    notice((profiles?'车型资料草稿':draftName)+'已保存');
  }
  const save=()=>saveWithChoices({});
  const hasPendingPublish = () => Boolean(current?.hasUnpublishedChanges);
  function acceptPublication(result,visible) {
    accept({...result,revision:visible.revision,viewToken:visible.viewToken,sheets:visible.sheets,reviewDailyTotals:visible.reviewDailyTotals});
  }
  async function preparePublish() {
    const attempt = uncertainPublish?.edits === edits ? uncertainPublish : null;
    const latest=await api('campaign/state');
    if (attempt && latest.publishedRevision >= attempt.edition) {
      const edition=await api('campaign/published?view=editor&revision='+attempt.edition);
      if (JSON.stringify(edition.sheets)===JSON.stringify(attempt.sheets)) {
        acceptPublication(latest,attempt.visible);
        return null;
      }
    }
    const dirty=isDirty();
    const differentBase=(saved.viewToken || latest.revision!==saved.revision) &&
      JSON.stringify(saved.sheets)!==JSON.stringify(latest.sheets);
    if (dirty && differentBase) {
      throw Error(draftName+'有并发修改，请先保存草稿，再核对发布变更。');
    }
    if (!(dirty?current:latest).hasUnpublishedChanges) {
      if (!dirty) acceptPublication(latest,saved);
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
    const visible=differentBase ? saved :
      {revision:preview.revision+1,sheets:current.sheets};

    function sample(values, total, unit) {
      return esc(values.join('、') + (values.length < total ? `等 ${total} ${unit}` : ''));
    }
    const summary = preview.changes.filter(isConfigSheet).map(change => {
      const stages = change.stages.map(([primary, secondary]) => stageLabel(primary, secondary));
      const counts = [['新增', change.added], ['修改', change.updated], ['移出', change.removed]]
        .filter(([,count])=>count).map(([label,count])=>`${label} ${count} 行`).join('、');
      const details = counts
        ? [counts, sample(stages, change.stageCount, '个车型阶段'),
           sample(change.fields.map(fieldLabel), change.fieldCount, '个字段')].filter(Boolean).join(' · ')
        : '表结构、行序或计算设置有变更';
      return `<dt>${esc(change.name)}</dt><dd>${details}</dd>`;
    }).join('');
    const version = `<p>草稿 r${preview.revision} → 发布 v${preview.publishedRevision+1}</p>`;
    const html = summary ? version + `<dl>${summary}</dl>` : version;
    if (preview.error) return {html:html+`<p class="error">${esc(preview.error)}</p>`, publish:null};
    return {html, publish:async () => {
      let result;
      try {
        result = await writeApi('campaign/publish', candidate);
      } catch (error) {
        if (error.status===409) throw changedDuringReview();
        if (!error.status || error.status >= 500) {
          uncertainPublish = {edits:candidate.edits,edition:preview.publishedRevision+1,
            sheets:dirty?current.sheets:latest.sheets,visible};
        }
        throw error;
      }
      acceptPublication(result,visible);
      return result.projectionPending ? result.projectionError || '数据已发布，下游同步待重试' : '';
    }};
  }
  const action = (kind,label,attrs='') => `<button type="button" data-campaign-action="${kind}" ${attrs}>${label}</button>`;
  const empty = message => `<div class="empty"><strong>${esc(message)}</strong></div>`;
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
  const scheduleGroups = [
    ['车型资料',[0,1,2,3]], ['发布信息',[4,7]], ['小订期',[5,8,9,12]], ['首销期',[6,10,11,13]],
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
  const lockedTotal=(info,stage,col)=>isComputed(info,stage.row,col+1) || (noSmallOrders(stage.r) && smallOrderTotals.includes(col));
  function reviewHeading(label,index,noteId='') {
    const manual = !readOnlyTotalColumns.includes(index);
    const note = `<span class="review-mode${manual?' manual':''}"${noteId?` id="${noteId}"`:''}>${manual?'手动填报':'只读'}</span>`;
    return `<span class="review-heading">${esc(label)}${note}</span>`;
  }
  // Zero-based summary columns: ratio, numerator, denominator.
  const reviewRates = [[17,16,15],[20,19,18],[22,21,15],[26,25,15],[28,27,25],[29,27,18]];
  function summaryRows(query, columns) {
    const info = sheet(summaryName);
    const matchesName=identitySearch(query);
    return info.rows.map((r,i)=>({r,row:i+1,release:dateKey(r[10])})).slice(1)
      .filter(({r})=>r[0] && matchesModelAndYear(r[0],r[1]) &&
        (matchesName(r[0],r[1]) || matched(columns.map(index=>r[index]),query) || (columns.includes(8) && noSmallOrders(r) && matched(['无小订'],query))))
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
  function renderSchedule(query) {
    $('#actions').innerHTML = readonly ? '' : action('add-stage','新增车型');
    const headings = ['车型与阶段','车型资料','发布信息','小订期','首销期','操作'];
    const body = pageRows(summaryRows(query,scheduleColumns)).map(({r,row})=>`<tr>
      <td><span class="identity-name">${esc(r[0])}</span>${r[1] ? `<small>${esc(r[1])}</small>` : ''}</td>
      <td><dl class="vehicle-specs"><div><dt>产品档位</dt><dd>${esc(displayValue(r[2]))}</dd></div>
        <div><dt>能源类型</dt><dd>${esc(displayValue(r[3]))}</dd></div></dl></td>
      <td data-label="发布信息">${esc(displayValue(r[4]))}${r[7] ? `<small>留资 ${esc(r[7])}</small>` : ''}</td>
      <td data-label="小订期">${noSmallOrders(r) ? '无小订' : periodSummary(r[8],r[9],r[5],r[12])}</td>
      <td data-label="首销期">${periodSummary(r[10],r[11],r[6],r[13])}</td>
      <td class="operation">${action('stage',readonly?'查看':'编辑',`class="link" data-row="${row}"`)}</td>
      </tr>`).join('');
    $('#content').innerHTML = body ? `<div class="schedule-list">${table(headings,body)}</div>` : empty(query||brand||model||year?'没有匹配的车型与日程':'暂无车型资料');
  }
  function totalChecks(info,row,index) {
    const record=info.rows[row-1], notes=[];
    if (!readOnlyTotalColumns.includes(index) || (noSmallOrders(record) && smallOrderTotals.includes(index))) return notes;
    const compare=(label,reported,expected,detail)=>{
      if (!Number.isFinite(reported) || !Number.isFinite(expected) || reported===expected) return;
      const delta=reported-expected;
      const short=`${label} ${delta>0?'+':'−'}${numericText(Math.abs(delta))}`;
      notes.push({short,detail:`${detail}，${short}`});
    };
    const col=index+1, observed=current.reviewDailyTotals?.[row]?.[col];
    const reported=index===21 ? record[index] : info.importedTotals?.[row+':'+col];
    const source=index===21?'填报总计':'原填总计';
    compare('逐日差额',reported,observed,`${source} ${numericText(reported)}，逐日合计 ${numericText(observed)}`);
    if (current.reviewDailyTotals && !Number.isFinite(observed) && (used(reported) || used(record[index]))) {
      notes.push({detail:'缺少可核对的完整逐日明细'});
    } else if (Number.isFinite(observed) && !Number.isFinite(reported)) {
      notes.push({detail:`逐日合计 ${numericText(observed)}，无独立填报总计`});
    }
    if (index===18) {
      const direct=record[19], converted=noSmallOrders(record)?0:record[16];
      if (Number.isFinite(direct) && Number.isFinite(converted)) {
        const sum=direct+converted, parts=noSmallOrders(record)?'总直接大定':'小转大与直接大定合计';
        compare('汇总差额',record[index],sum,`总大定 ${numericText(record[index])}，${parts} ${numericText(sum)}`);
      }
    }
    return notes;
  }
  function renderTotals(query) {
    $('#actions').innerHTML = !readonly && !stages().length ? action('new-stage','新增发布日程') : '';
    const info=sheet(summaryName), labels=info.rows[0].map(fieldLabel);
    const entries=summaryRows(query,[0,1,...totalColumns]).map(({r,row})=>({
      r,row,model:r[0],secondary:r[1] || '',
    }));
    const visible=entries.slice(...paginator(entries.length));
    $('#count').textContent='';
    const body=visible.map(stage=>{
      const {r,row}=stage;
      const cells=totalColumns.map(index=>{
        const differences=totalChecks(info,row,index).filter(note=>note.short).map(note=>
          `<small class="campaign-discrepancy" title="${esc(note.detail)}">${esc(note.short)}</small>`).join('');
        const anchor=readonly || lockedTotal(info,stage,index)?'':` tabindex="0" data-summary-col="${index}" title="从此格开始粘贴"`;
        return `<td${anchor}>${esc(numericText(r[index]))}${differences}</td>`;
      }).join('');
      return `<tr data-model="${esc(stage.model)}" data-secondary="${esc(stage.secondary)}">${reportIdentity(stage,noSmallOrders(r)?'<small>无小订</small>':'')}${cells}<td class="report-actions">${action('totals','核对',`class="link" data-row="${row}"`)}</td></tr>`;
    }).join('');
    if(!body) {
      $('#content').innerHTML=empty(query||brand||model||year?'没有匹配的车型':'暂无可核对的车型');
      return;
    }
    const headings=totalColumns.map(i=>`<th scope="col">${reviewHeading(labels[i],i)}</th>`).join('');
    $('#content').innerHTML=`<div class="report-matrix scroll campaign-totals"><table><thead><tr>
      <th scope="col">车型与阶段<span class="report-count">（${entries.length}）</span></th>${headings}<th scope="col">操作</th>
      </tr></thead><tbody>${body}</tbody></table></div>`;
    if (!readonly) {
      $('#actions').innerHTML=orderAnalysisButton(entries)+action('batch','批量粘贴');
      installPasteTable($('#content .campaign-totals'),visible,'totals',
        {length:totalColumns.length,key:i=>labels[totalColumns[i]],index:key=>totalColumns.findIndex(col=>labels[col]===key)});
    }
  }
  function reviewTotals(info,row,subject) {
    const labels=info.rows[0].map(fieldLabel), record=info.rows[row-1];
    const noOrders=noSmallOrders(record);
    const groups=noOrders ? totalsGroups.map(([name,cols])=>[name,cols.filter(i=>!smallOrderTotals.includes(i) || used(record[i]))])
      .filter(([,cols])=>cols.length) : totalsGroups;
    rowForm(info,row,totalColumns,subject+' · '+viewLabels.businessTotals,groups);
    const form=$('#dialog-body form');
    const historical=new Set(info.literalCells || []);
    for(const input of form.querySelectorAll('input[type="number"]')) input.step='1';
    for (const index of readOnlyTotalColumns) {
      const control=form.querySelector(`output[aria-describedby="review-mode-${index}"]`);
      if (!control) continue;
      const notes=totalChecks(info,row,index);
      if (!notes.length) continue;
      const id='review-total-check-'+index;
      control.closest('label').insertAdjacentHTML('beforeend',`<span id="${id}">${notes.map(note=>
        `<small class="${note.short?'campaign-discrepancy':'muted'}">${esc(note.detail)}</small>`).join('')}</span>`);
      control.setAttribute('aria-describedby',control.getAttribute('aria-describedby')+' '+id);
    }

    form.insertAdjacentHTML('beforeend','<details class="campaign-rates wide"><summary>查看比例</summary><dl></dl></details>');
    const details=form.querySelector('.campaign-rates');
    function quantity(index) {
      const input=form.elements['f'+index];
      if(!input) return record[index];
      return input.validity.valid && Number.isFinite(input.valueAsNumber) ? input.valueAsNumber : null;
    }
    function renderRates() {
      const applicable=reviewRates.filter(([rate,,denominator])=>!noOrders || denominator!==15 || used(record[rate]));
      details.querySelector('dl').innerHTML=applicable.map(([rate,numerator,denominator])=>{
        const top=quantity(numerator), bottom=quantity(denominator);
        const computed=Number.isFinite(top) && bottom>0 ? top/bottom : null;
        const stored=record[rate];
        // Imported exceptions retain their reported value when the quantities change.
        const independent=historical.has(row+':'+(rate+1)) && Number.isFinite(stored);
        const value=independent ? stored : computed;
        const formula=`${labels[numerator]} ${numericText(top)} ÷ ${labels[denominator]} ${numericText(bottom)}`;
        const note=independent ? `<small>历史值${computed!==null && percentage(computed)!==percentage(stored) ? '，按数量计算 '+esc(percentage(computed)) : ''}</small>` : '';
        return `<div><dt>${esc(labels[rate])}</dt><dd><output aria-label="${esc(labels[rate])}">${esc(percentage(value))}</output>${note}<small>${esc(formula)}</small></dd></div>`;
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
    for (const row of stages()) {
      const stage = findStage(row[0], row[1] || '');
      // Duplicate summary identities do not unambiguously specify an anchor.
      stage.start = stage.hasSummary ? '' : dateKey(row[8]);
      stage.release = stage.hasSummary ? '' : dateKey(row[10]);
      stage.noSmallOrders = noSmallOrders(row) && (!stage.hasSummary || stage.noSmallOrders);
      stage.hasSummary = true;
      const end = dateKey(row[9]);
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
  function reportCell(stage,records,key,colIndex) {
    let target = key;
    if (progressName === dailyName) {
      if (!stage.start) return `<td aria-colindex="${colIndex}">—</td>`;
      const time = (dayNumber(stage.start) + Number(key.slice(1)) - 1) * 86400000;
      target = new Date(time).toISOString().split('T')[0];
      if (!dateKey(target)) return `<td aria-colindex="${colIndex}">—</td>`;
    }
    const matches = records.filter(record=>record.columns.has(target));
    // Disjoint blocks and repeated historical rows retain their physical coordinates.
    const buttons = (matches.length ? matches : [null]).map(record=>{
      const col = record?.columns.get(target);
      const value = record?.values[col-1];
      const text = esc(numericText(value));
      const cls = 'report-value'+(used(value) ? '' : ' missing');
      if (readonly || !acceptsMetric(stage) || (!record && records.length > 1)) return `<span class="${cls}">${text}</span>`;
      const attributes = `data-model="${esc(stage.model)}" data-secondary="${esc(stage.secondary)}" data-key="${esc(key)}"`;
      const location = record ? `data-row="${record.row}" data-col="${col}"` : '';
      const label = [stage.label, key, matches.length > 1 ? '第 '+record.row+' 行' : '',
        used(value) ? numericText(value) : '未填'].filter(Boolean).join(' · ');
      return action('report-cell',text,`class="${cls}" ${attributes} ${location} aria-label="${esc(label)}" title="${esc(label)}"`);
    });
    return `<td aria-colindex="${colIndex}">${buttons.join(' ')}</td>`;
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
    if (!readonly) installPasteTable(grid,stages,'day',times);
    const columns = table.querySelector('colgroup');
    const bands = [...table.rows].map(row=>({before:row.cells[1], after:row.cells[2]}));
    let start=0, end=0, cellWidth=0, scale=1, track=0, available=0, modelWidth=0, actionsWidth=0, outerWidth, scrollFrame;
    const position = ()=>grid.scrollLeft/(cellWidth*scale);
    function paint(force=false) {
      const first = Math.min(times.length-1,Math.floor(position()));
      const limit = Math.min(times.length,first+Math.ceil(available/cellWidth)+1);
      if (!force && scale===1 && first>=start && limit<=end) return;
      const next = Math.max(0,first-4), until = Math.min(times.length,limit+4);
      const span = (until-next)*cellWidth;
      const leading = Math.max(0,Math.min(track-span,next*cellWidth+grid.scrollLeft*(1-1/scale)));
      const trailing = Math.max(0,track-leading-span);
      const widths=[modelWidth,leading,...Array(until-next).fill(cellWidth),trailing,actionsWidth];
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
            if (!r) html+=`<th scope="col" aria-colindex="${i+2}">${esc(key)}</th>`;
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
      const full=cellWidth*times.length;
      track=Math.min(full,16000000);
      scale=track===full ? 1 : (track-available)/(full-available);
      outerWidth=width;
      table.style.width=(modelWidth+actionsWidth+track)+'px';
      const target=at ?? timelinePositions.get(positionKey) ?? 0;
      grid.scrollLeft=target*cellWidth*scale;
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
      if (!button || !['ArrowLeft','ArrowRight','Home','End'].includes(event.key)) return;
      event.preventDefault();
      const i=times.index(button.dataset.key), row=button.closest('tr');
      const next=event.key==='Home'?0:event.key==='End'?times.length-1:Math.max(0,Math.min(times.length-1,i+(event.key==='ArrowLeft'?-1:1)));
      const left=grid.scrollLeft/scale;
      if(next*cellWidth<left) grid.scrollLeft=next*cellWidth*scale;
      else if((next+1)*cellWidth>left+available) grid.scrollLeft=((next+1)*cellWidth-available)*scale;
      paint();
      const target=row.querySelector('[data-key="'+CSS.escape(times.key(next))+'"]');
      (target || grid).focus({preventScroll:true});
    };
    function dispose() {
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
    const daily = progressName === dailyName;
    const times = timelineDays(index);
    const stages = index.stageList.filter(stage=>
      matchesModelAndYear(stage.model,stage.secondary) &&
      matchesName(stage.model,stage.secondary));
    const toolbar = [];
    if (!readonly) {
      if (stages.length) toolbar.push(orderAnalysisButton(stages));
      if (stages.some(stage=>acceptsMetric(stage) && (!daily || stage.start))) toolbar.push(action('batch','批量粘贴'));
      else if (!index.stageList.length) toolbar.push(action('new-stage','新增发布日程'));
    }
    $('#actions').innerHTML = toolbar.join('');
    const shown = stages.slice(...paginator(stages.length));
    $('#count').textContent = '';
    if (!stages.length) { $('#content').innerHTML = empty(query||brand||model||year ? '没有匹配的车型' : '暂无车型'); return; }
    showTimeline(shown,stages.length,times);
  }
  function renderView(view,query) {
    stopTimeline?.();
    pasteTable=null;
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
    else renderSchedule(query);
  }

  function numericValue(value,percent=false) {
    const text = String(value).trim();
    if (!text) return null;
    const amount = Number(text.replace(/%$/,''));
    if (!Number.isFinite(amount) || amount<0) throw Error('数值须为有限的非负数');
    return percent || text.endsWith('%') ? amount/100 : amount;
  }
  function dateField(label) { return label==='留资' || String(label).includes('日期'); }
  function rowForm(info,row,indexes,title,groups=null,readOnly=readonly) {
    const r = info.rows[row-1] || [];
    const head = (info.headerRows || [1]).filter(x=>x<=row).at(-1) || 1;
    const labels = info.rows[head-1];
    const changes = [];
    function control(i) {
      const field = labels[i]==='小订发布时间' ? '小订发布时段' : String(fieldLabel(labels[i]));
      const computed = isComputed(info,row,i+1);
      const date = dateField(field);
      const number = !date && field!=='二级代际名' && ((info.name===summaryName && i>=12) || (info.name!==summaryName && i>0));
      const percent = /率|占比/.test(field);
      let val = r[i] ?? '';
      if (percent && typeof val === 'number') val = Number((val*100).toFixed(10));
      if (date) val = dateText(val);
      const unit = percent?'（%）':'';
      const label = field==='留资'?'留资日期':field;
      const noteId = info.name===summaryName && totalColumns.includes(i) ? 'review-mode-'+i : '';
      const historicSmallTotal = info.name===summaryName && noSmallOrders(r) && smallOrderTotals.includes(i);
      const heading = historicSmallTotal ? `<span class="review-heading">${esc(label)}<span class="review-mode" id="${noteId}">历史值</span></span>`
        : noteId ? reviewHeading(label,i,noteId) : esc(label)+unit;
      const description = noteId ? ` aria-describedby="${noteId}"` : '';
      if (readOnly || computed || historicSmallTotal) return `<label>${heading}<output aria-label="${esc(label)}${unit}"${description}>${esc(val==='NA' && date ? '无小订' : displayValue(val))}</output></label>`;
      const type = date?'date':number?'number':'text';
      const opts = number?'min="0" step="any"':'maxlength="256"';
      changes.push({i,number,percent,original:String(val)});
      const accessibleLabel = noteId ? ` aria-label="${esc(label)}"${description}` : '';
      const list = i===0 ? 'required list="campaign-models"' : field==='小订发布时段' ? 'list="small-order-periods"' : '';
      return `<label>${heading}<input name="f${i}" type="${type}"${accessibleLabel} ${opts} value="${esc(date && val==='NA' ? '' : val)}" ${list}></label>`;
    }
    const renderFields = columns => columns.filter(i=>used(labels[i])).map(control).join('');
    const controls = groups ? groups.map(([name,columns])=>{
      const smallPeriod=groups===scheduleGroups && columns.includes(8);
      if (smallPeriod && readOnly && noSmallOrders(r)) return '<fieldset class="wide campaign-field-group"><legend>小订期</legend>无小订</fieldset>';
      const toggle=smallPeriod && !readOnly ? `<label class="check-label"><input type="checkbox" name="noSmallOrders" aria-controls="small-order-dates"${noSmallOrders(r)?' checked':''}>无小订</label>` : '';
      const attrs=toggle ? ` id="small-order-dates"${noSmallOrders(r)?' hidden':''}` : '';
      return `<fieldset class="wide campaign-field-group"><legend>${esc(name)}</legend>${toggle}<div class="form"${attrs}>${renderFields(columns)}</div></fieldset>`;
    }).join('') : renderFields(indexes);
    const suggestions = indexes.includes(0) ? `<datalist id="campaign-models">${modelNames().map(name=>option(name,name,'')).join('')}</datalist>` : '';
    const periods = !readonly && info.name===summaryName && indexes.includes(5)
      ? '<datalist id="small-order-periods"><option value="上午"></option><option value="下午"></option><option value="晚上"></option></datalist>' : '';
    let remove='';
    if (groups===scheduleGroups && !readOnly && row<=info.rows.length) {
      const count=stages().filter(stage=>stage[0]===r[0]).length;
      remove=`<details class="wide"><summary>删除车型</summary><p>将删除「${esc(r[0])}」的 ${count} 条日程、填报数据和购车权益。同车系还有其他年款，或已在竞品页单独登记时，保留竞品清单。</p>
        ${action('delete-model','确认删除车型',`class="link" data-row="${row}"`)}</details>`;
    }
    modal(title,`<form class="form campaign-form">${controls}${suggestions}${periods}${remove}</form>`, readOnly?null:async values=>{
      const pending = [];
      for (const {i,number,percent,original} of changes) {
        const noOrders = groups===scheduleGroups && values.has('noSmallOrders');
        if (noOrders && (i===5 || i===12)) continue;
        const raw = noOrders && (i===8 || i===9) ? 'NA' : String(values.get('f'+i)).trim();
        if (raw===original) continue;
        pending.push({sheet:info.name,row,col:i+1,value:number?numericValue(raw,percent):raw||null});
      }
      const rosterChange=groups===scheduleGroups && pending.some(edit=>edit.col===1 || edit.col===2);
      await apply(pending,rosterChange?scheduleExcel.nextStep(true):undefined);
    },'应用');
    const switchSmallOrders=$('#dialog-body [name=noSmallOrders]');
    if (switchSmallOrders) switchSmallOrders.onchange=()=>{
      $('#small-order-dates').hidden=switchSmallOrders.checked;
    };
    if(info.name===summaryName && row>info.rows.length) {
      const form=$('#dialog-body form');
      const manual=new Set();
      for(const i of [2,3]) form.elements['f'+i].oninput=()=>manual.add(i);
      form.elements.f0.oninput=()=>{
        const name=form.elements.f0.value.trim();
        const existing=stages().filter(r=>r[0]===name);
        const common=i=>{
          const values=[...new Set(existing.map(r=>r[i]).filter(used))];
          return values.length===1?values[0]:'';
        };
        for(const index of [2,3]) {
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
  let pasteTable=null;
  const quantityHeaders={
    dailyOrders:'小订量',smallOrderCancellations:'小订期退订量',conversions:'小转大量',
    directOrders:'直接大定量',launchCancellations:'首销期退订量',
  };
  function installPasteTable(grid,rows,axis,columns) {
    const variantsByModel=new Map();
    for (const stage of rows) {
      if (!variantsByModel.has(stage.model)) variantsByModel.set(stage.model,[]);
      variantsByModel.get(stage.model).push(stage);
    }
    const context={rows,variantsByModel,axis,columns};
    pasteTable=context;
    function anchor(event) {
      const cell=event.target.closest('[data-summary-col], [data-campaign-action="report-cell"]');
      if (!cell) return null;
      return {row:cell.closest('tr').sectionRowIndex,
        key:cell.dataset.key || columns.key(totalColumns.indexOf(Number(cell.dataset.summaryCol))),source:cell.dataset.row};
    }
    grid.addEventListener('focusin',event=>{const at=anchor(event);if (at) context.lastFocus=at;});
    grid.onpaste=event=>{
      const at=anchor(event);
      if (!at || busy || readonly) return;
      const text=event.clipboardData?.getData('text/plain');
      if (!text) return;
      event.preventDefault();
      openPastedGrid(text,at.row,at.key,at.source);
    };
  }
  function normalizedAxis(raw,daily) {
    if (!daily) {
      const match=/^(?:D?0*([1-9]\d*)|第0*([1-9]\d*)天)$/i.exec(raw);
      const day=match && (match[1] || match[2]);
      if (!day || !Number.isSafeInteger(Number(day))) throw Error('日序须为 D1、D2 等正整数');
      return 'D'+day;
    }
    const match=/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/.exec(raw);
    const date=match && [match[1],match[2].padStart(2,'0'),match[3].padStart(2,'0')].join('-');
    if (!date || match[1]==='0000' || !Number.isFinite(Date.parse(date)) || new Date(date).toISOString().slice(0,10)!==date) throw Error('日期无效，请使用年、月、日');
    return date;
  }
  function offsetDate(date,offset) {
    if (!date) throw Error('无法确定该阶段的小订开始日期，请在「车型与日程」核对后再按日序填报');
    const value=new Date((dayNumber(date)+offset)*86400000);
    if (!Number.isFinite(value.getTime()) || value.getUTCFullYear()>9999 || value.getUTCFullYear()<1) throw Error('日期超出有效范围');
    return value.toISOString().slice(0,10);
  }
  function matrixKey(context,start,offset) {
    const {axis,columns}=context;
    const index=columns.index(start), visible=index>=0 && index<columns.length && columns.key(index)===start;
    if (visible && index+offset<columns.length) return columns.key(index+offset);
    if (axis==='totals') throw Error('超出当前表格的列范围');
    const base=visible?columns.key(columns.length-1):start;
    const step=visible?index+offset-columns.length+1:offset;
    return 'D'+(Number(base.slice(1))+step);
  }
  function pastedCount(raw) {
    const text=raw.trim();
    const digits=/^\d{1,3}(,\d{3})+(\.0+)?$/.test(text)?text.replace(/,/g,''):text;
    const value=Number(digits);
    if (!/^\d+(\.0+)?$/.test(digits) || !Number.isSafeInteger(value)) throw Error('数量须为非负整数');
    return value;
  }
  function pasteChange(stage,key,value,axis,sourceRow) {
    if (axis==='totals') {
      const info=sheet(summaryName), index=info.rows[0].findIndex(label=>fieldLabel(label)===key);
      if (!totalColumns.includes(index) || lockedTotal(info,stage,index)) throw Error('该汇总格为只读，请核对明细');
      return {change:{sheet:summaryName,row:stage.row,col:index+1,value},previous:stage.r[index],label:key};
    }
    if (!acceptsMetric(stage)) throw Error('该车型阶段没有小订');
    const daily=progressName===dailyName;
    if (daily && !stage.start) throw Error('请核对小订开始日期');
    const target=daily && axis==='day'?offsetDate(stage.start,Number(key.slice(1))-1):key;
    const records=stage.records.get(progressName) || [];
    const matches=records.filter(r=>r.columns.has(target) && (!sourceRow || r.row===Number(sourceRow)));
    if (matches.length>1 || (!matches.length && records.length>1)) throw Error('该位置无法唯一确定填报记录，请选择具体明细');
    const label=target===key?key:key+' · '+target;
    const day=daily?null:Number(key.slice(1));
    if (!matches.length && day>1004) throw Error('进度日序须为 D1 至 D1004');
    if (matches.length && (records.length>1 || day>1004)) {
      const record=matches[0], col=record.columns.get(target);
      return {change:{sheet:progressName,row:record.row,col,value},previous:record.values[col-1],label};
    }
    const destination=daily?{date:target}:{section:1,day};
    const found=matches[0], previous=found?.values[found.columns.get(target)-1];
    return {change:{sheet:progressName,model:stage.model,secondary:stage.secondary,...destination,value},previous,label};
  }
  function pastePlan(text,startRow,startKey,sourceRow,paired=false) {
    const context=pasteTable, daily=progressName===dailyName, summary=context.axis==='totals';
    const cells=parseClipboardGrid(text);
    const headings=(cells[0] || []).map(item=>item.trim());
    const named=['车型','代际名'].includes(headings[0]);
    const totals=summary?sheet(summaryName).rows[0].map(fieldLabel):[];
    const dataHeads=(named?headings.slice(2):headings).map(h=>summary?fieldLabel(h):h);
    const keyedHead=!summary && (['第几天','日序'].includes(dataHeads[0]) || (daily && dataHeads[0]==='日期'));
    // Without identity columns a numeric first row is data. Only explicit D1 / 第1天 labels identify a header.
    const dayLabel=named?/^(?:D?\d+|第\d+天)$/i:/^(?:D\d+|第\d+天)$/i;
    const dayHead=!summary && dataHeads.length>0 && dataHeads.every(h=>dayLabel.test(h));
    const dayKeys=dayHead?dataHeads.map(h=>normalizedAxis(h,false)):[];
    if (dayKeys.some(k=>Number(k.slice(1))>1004)) throw Error('进度日序须为 D1 至 D1004');
    if (new Set(dayKeys).size!==dayKeys.length) throw Error('日序表头重复，请核对 D1、D2 等列');
    const summaryHead=summary && dataHeads.length && dataHeads.every(h=>totalColumns.some(col=>totals[col]===h));
    if (named && (!['发布阶段','二级代际名'].includes(headings[1]) || !keyedHead && !summaryHead && !dayHead)) throw Error('表头与当前填报页不符');
    if (keyedHead && (dataHeads.length!==2 || ![quantityHeaders[view],'数量'].includes(dataHeads[1]))) throw Error('数量表头与当前填报指标不符');
    const header=named || keyedHead || summaryHead || dayHead;
    const first=cells[0] || [];
    const explicit=!summary && !dayHead && (paired || keyedHead || (first.length===2 && /^(?:D\d+|第\d+天|\d{4}[-/]\d{1,2}[-/]\d{1,2})$/i.test(first[0].trim())));
    const datePairs=daily && (keyedHead?dataHeads[0]==='日期':/^\d{4}[-/]/.test(first[0]?.trim() || ''));
    const axis=dayHead?'day':explicit?(datePairs?'date':'day'):context.axis;
    if (!explicit && !dayHead && !summary) startKey=normalizedAxis(startKey,false);
    const plan=[], seen=new Set();
    for (let r=header?1:0; r<cells.length; r++) {
      const line=cells[r].map(s=>s.trim()), values=named?line.slice(2):line;
      if (!values.some(Boolean) || explicit && !values.slice(1).some(Boolean)) continue;
      let stage=context.rows[startRow+(explicit?0:r-Number(Boolean(header)))];
      if (named) {
        const all=reportIndex().models;
        const primary=all.has(line[0])?line[0]:displayName(line[0]);
        const rawStage=line[1] || '';
        const secondary=all.get(primary)?.has(rawStage)?rawStage:displayName(rawStage);
        const variants=context.variantsByModel.get(primary) || [];
        const matches=variants.filter(s=>s.secondary===secondary);
        stage=matches.length===1?matches[0]:!line[1] && variants.length===1 &&
          all.get(primary)?.size===1?variants[0]:null;
      }
      if (!stage) throw Error(`第 ${r+1} 行未匹配当前车型和阶段，请核对粘贴范围`);
      if (explicit && values.length!==2) throw Error(`第 ${r+1} 行应为${datePairs?'日期':'日序'}和数量两列`);
      for (let c=explicit?1:0; c<values.length; c++) {
        if (!values[c]) continue;
        try {
          const key=dayHead?dayKeys[c]:explicit?normalizedAxis(values[0],datePairs):summaryHead?dataHeads[c]:matrixKey(context,startKey,c);
          if (!key) throw Error('这一列没有对应的表头');
          const item=pasteChange(stage,key,pastedCount(values[c]),axis,
            !named && stage===context.rows[startRow]?sourceRow:null);
          const id=JSON.stringify([stage.model,stage.secondary,item.label]);
          if (seen.has(id)) throw Error('同一位置重复');
          seen.add(id);
          if (seen.size>20000) throw Error('一次最多粘贴 20000 个数值');
          if (item.previous!==item.change.value) plan.push({...item,model:stageLabel(stage.model,stage.secondary)});
        } catch(error) {throw Error(`第 ${r+1} 行第 ${c+(named?3:1)} 列（${stage.model}）：${error.message}`);}
      }
    }
    return {changes:plan,needsStage:!named,needsStart:!explicit && !summaryHead && !dayHead};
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
      preview=await draftRequest('campaign/order-analysis-preview',edits,{scopeStages,scopeSheet});
    },'正在读取订单分析…');
    if (!preview || tab!=='reporting' || scopeSheet!==(view==='businessTotals'?summaryName:reportMetrics[view])) return;

    const {dataThrough,rows,notes=[]}=preview;
    const selected=new Set();
    const writable=row=>row.edit && !row.partial && used(row.after) && row.before!==row.after;
    rows.forEach((row,i)=>{if (writable(row) && !used(row.before)) selected.add(i);});
    const candidates=[], snapshots=[], matched=[], skipped=[];
    rows.forEach((row,i)=>{
      if (writable(row)) candidates.push(i);
      else if (row.partial) snapshots.push(i);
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
    const metrics=[...new Set(rows.filter(row=>row.stageTotal || row.sheet!==summaryName).map(displayField))];
    let modelFilter='', metricFilter='', filledFilter='', comparisonFilter='';
    function comparison(row) {
      if (row.partial || !used(row.before) || !used(row.after)) return 'unknown';
      return row.before===row.after?'same':'different';
    }
    function inScope(i) {
      const row=rows[i];
      if (modelFilter && row.model!==modelFilter) return false;
      if (metricFilter && displayField(row)!==metricFilter) return false;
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
      ${scopeSheet===summaryName?`<label>填报指标 <select data-metric-filter>${option('','全部指标','')}${metrics.map(m=>option(m,m,'')).join('')}</select></label>`:''}
      <label>是否已有填报值 <select data-filled-filter><option value="">全部</option><option value="yes">已填报</option><option value="no">未填报</option></select></label>
      <label>与填报值是否一致 <select data-comparison-filter><option value="">全部</option><option value="same">一致</option><option value="different">不一致</option><option value="unknown">无法比较</option></select></label>
      </div>
      <p data-counts></p><div data-quantities></div>
      ${notes.length ? `<details><summary>本次取数的源表提示（${notes.length}）</summary><ul>${notes.map(note=>`<li>${esc(note)}</li>`).join('')}</ul></details>` : ''}
      <details data-skipped><summary></summary><div data-missing></div></details></section>`;
    modal('按自动分析填报 · '+scopeSheet,html,hasChanges ? async()=>{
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
      const box=writable(row)?`<input type="checkbox" data-index="${i}" aria-label="${esc(label)}" ${selected.has(i)?'checked':''}>`:'—';
      const status=row.reason || (row.partial?'分时快照，仅预览':used(row.before)?(row.before===row.after?'一致':'不一致'):'填补空值');
      return `<tr><td>${box}</td><td>${esc(stage)}</td><td>${esc(field)}${when?`<small>${esc(when)}</small>`:''}</td>
        <td>${esc(numericText(row.before))}</td><td>${esc(numericText(row.after))}</td>
        <td>${esc(status)}${row.source?`<small>${esc(row.source)}</small>`:''}</td></tr>`;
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
      filledFilter=panel.querySelector('[data-filled-filter]').value;
      comparisonFilter=panel.querySelector('[data-comparison-filter]').value;
      const changes=candidates.filter(inScope), same=matched.filter(inScope), partial=snapshots.filter(inScope), missing=skipped.filter(inScope);
      const quantities=changes.concat(same,partial);
      const stages=scopeStages.filter(([model])=>!modelFilter || model===modelFilter).length;
      panel.querySelector('[data-counts]').textContent=`${stages} 个车型阶段 · 可填报 ${changes.length} 项${same.length?' · 一致 '+same.length+' 项':''}${partial.length?' · 快照 '+partial.length+' 项':''}${dataThrough?' · 本次取数最近日期 '+dataThrough:''}`;
      panel.querySelector('[data-quantities]').innerHTML=quantities.length ? resultsTable('quantities',quantities.length) : (metricFilter || filledFilter || comparisonFilter ? '<p>当前筛选没有匹配的数量</p>' : '<p>当前范围没有可填报的变更</p>');
      const detail=panel.querySelector('[data-skipped]');
      detail.hidden=!missing.length;
      detail.querySelector('summary').textContent=`未取数（${missing.length}）`;
      detail.querySelector('[data-missing]').innerHTML=missing.length ? resultsTable('skipped',missing.length) : '';
      showResults('quantities',quantities);
      showResults('skipped',missing);
      updateButton();
    }
    panel.querySelector('.order-analysis-filters').onchange=filterResults;
    panel.onchange=event=>{
      if (!event.target.matches('[data-index]')) return;
      const i=Number(event.target.dataset.index);
      if (event.target.checked) selected.add(i);
      else selected.delete(i);
      updateButton();
    };
    filterResults();
  }
  function applyPaste(plan) {
    // Write physical coordinates before adding any dates or stage rows that could move them.
    const changes=plan.map(item=>item.change);
    return apply([...changes.filter(change=>change.row),...changes.filter(change=>!change.row)]);
  }
  function previewHtml(plan) {
    if (!plan.length) return '<p>没有需要修改的数量</p>';
    const shown=plan.slice(0,30);
    return `<p>${plan.length} 个数值将更新${shown.length<plan.length?'（显示前 30 项）':''}</p>`+
      table(['车型与阶段','填报位置','原值','新值'],shown.map(p=>`<tr><td>${esc(p.model)}</td><td>${esc(p.label)}</td><td>${esc(displayValue(p.previous))}</td><td>${esc(p.change.value)}</td></tr>`).join(''));
  }
  function openPastedGrid(text,startRow,key,sourceRow) {
    try {
      const {changes:plan}=pastePlan(text,startRow,key,sourceRow);
      if (!plan.length) return notice('没有需要修改的数量');
      modal('粘贴预览',previewHtml(plan),()=>applyPaste(plan),'应用');
    } catch(error) {
      if ($('#dialog').open) $('#dialog-error').textContent=error.message;
      else notice(error.message,true);
    }
  }
  function batchForm() {
    const {rows,axis,columns,lastFocus}=pasteTable;
    const selected=lastFocus?.row ?? rows.findIndex(s=>JSON.stringify([s.model,s.secondary])===lastModel);
    const options=rows.map((s,i)=>option(String(i),stageLabel(s.model,s.secondary),String(Math.max(0,selected)))).join('');
    const start=lastFocus?.key || columns.key(0);
    const manualFields=axis==='totals'?manualTotalColumns.map(col=>fieldLabel(sheet(summaryName).rows[0][col])):[];
    const startInput=axis==='totals'?`<select name="start">${manualFields.map(label=>option(label,label,start)).join('')}</select>`:
      `<input name="start" type="text" value="${esc(start)}">`;
    const mode=axis==='totals' || progressName===dailyName?'':'<label>粘贴格式<select name="format"><option value="auto">表格区域</option><option value="pairs">日序＋数量</option></select></label>';
    const html=`<form class="form campaign-form"><label>起始车型与阶段<select name="stage">${options}</select></label><label>起始${axis==='totals'?'指标':'日序'}${startInput}</label>${mode}<label class="wide">Excel 数据<textarea name="rows" rows="5" required></textarea></label><div class="wide" data-paste-preview></div></form>`;
    function plan(values) {return pastePlan(String(values.get('rows')),Number(values.get('stage')),String(values.get('start')),null,values.get('format')==='pairs');}
    modal('批量粘贴 · '+viewLabels[view],html,values=>applyPaste(plan(values).changes),'应用');
    const form=$('#dialog-body form'), preview=form.querySelector('[data-paste-preview]');
    form.oninput=()=>{
      const values=new FormData(form);
      const stageLabel=form.elements.stage.closest('label'), startLabel=form.elements.start.closest('label');
      stageLabel.hidden=startLabel.hidden=false;
      $('#dialog-error').textContent='';
      $('#confirm').disabled=true;
      if (!values.get('rows').trim()) {preview.replaceChildren();return;}
      try {
        const {changes,needsStage,needsStart}=plan(values);
        stageLabel.hidden=!needsStage;
        startLabel.hidden=!needsStart;
        preview.innerHTML=previewHtml(changes);
        $('#confirm').disabled=!changes.length;
      } catch(error) {preview.replaceChildren();$('#dialog-error').textContent=error.message;}
    };
    form.elements.rows.focus();
    form.oninput();
    bindSubmit();
  }
  function entryForm(target) {
    const daily = progressName===dailyName;
    const info = sheet(progressName);
    const title = viewLabels[view];
    const amountName = daily?'小订量':'数量';
    const stage=reportIndex().models.get(target.model)?.get(target.secondary);
    if (!stage || daily && !stage.start) throw Error('请核对小订开始日期');
    const records=(stage.records.get(info.name) || []).filter(r=>!target.row || r.row===Number(target.row));
    const inputs = `<label>日序<input type="number" name="day" min="1" step="1" ${target.key?'readonly':''} required></label><label>${amountName}<input name="amount" type="number" min="0" step="1"></label>`;
    let sourceCell=null;
    const storageKey=raw=>daily?offsetDate(stage.start,Number(raw.slice(1))-1):raw;
    modal('修改 · '+title,`<form class="form campaign-form">${stageSelect(target)}${inputs}</form>`,async values=>{
      lastModel=values.get('stage');
      const [model,secondary]=JSON.parse(lastModel);
      const raw=String(values.get('amount')).trim();
      const value=raw===''?null:Number(raw);
      if (value!==null && (!Number.isSafeInteger(value) || value<0)) throw Error('数量须为非负整数');
      const key=storageKey(normalizedAxis(String(values.get('day')),false));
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
        try { label=storageKey(normalizedAxis(control.value,false)); }
        catch { /* Invalid or out-of-range input is reported when submitted. */ }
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
      amount.onpaste=event=>{
        const text=event.clipboardData?.getData('text/plain');
        if (!text || !/[\t\r\n]/.test(text.replace(/\r?\n$/,''))) return;
        event.preventDefault();
        const first=pasteTable.rows.findIndex(s=>s.model===target.model && s.secondary===target.secondary);
        openPastedGrid(text,first,target.key,target.row);
      };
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
      if(!row)return modal(stageLabel(target.model,target.secondary)+' · '+progressName,empty('暂无进度记录'));
      const p=progressBlock();
      const record=p.s.rows[row-1];
      const secondary=record[p.labels.indexOf('二级代际名')] || '';
      const subject=stageLabel(record[0],secondary);
      const stage=reportIndex().models.get(record[0])?.get(secondary);
      rowForm(p.s,row,p.days,subject+' · '+progressName,null,readonly || (stage && !acceptsMetric(stage)));
      return;
    }
    if(kind==='stage'||kind==='totals'){
      const s=sheet(summaryName);
      const record=s.rows[row-1];
      const subject=stageLabel(record[0],record[1]);
      if(kind==='stage')return rowForm(s,row,scheduleColumns,subject+' · 车型与日程',scheduleGroups);
      return reviewTotals(s,row,subject);
    }
    if(readonly)return;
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
    if(kind==='batch' && pasteTable) return batchForm();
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
    const modelBoxes=dataset=>{
      const rows=dataset.sheets.find(s=>s.name===summaryName).rows.slice(1);
      return [...new Set(rows.filter(r=>r[0]).map(r=>r[1]||r[0]))].map(m=>check('models',m,m)).join('');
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
      const selection={scope:'reporting',sheets,models:values.getAll('models'),source:values.get('source')};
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
    $('[name="source"]').onchange=e=>{
      const area=$('.campaign-export-models');
      const selected=e.target.value==='published'?publishedData:saved;
      const unchecked=new Set([...sheetArea.querySelectorAll('input:not(:checked)')].map(input=>input.value));
      sheetArea.innerHTML=sheetBoxes(selected);
      for(const input of sheetArea.querySelectorAll('input'))input.checked=!unchecked.has(input.value);
      updateWindow();
      const names=modelBoxes(selected);
      area.querySelector('.members').innerHTML=names;
      area.hidden=!names;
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
  const saveBeforeImport = '车型日程或填报数据有未保存修改。请先保存草稿，再导入旧表。';
  function selectLegacy() {
    if (readonly || busy) return;
    if (isDirty()) {notice(saveBeforeImport,true);return;}
    $('#campaign-file').click();
  }
  function stageList(label, stages) {
    if (!stages.length) return '';
    const list = stages.map(s=>`<li>${esc([s.generation,s.subgeneration].filter(Boolean).join(' · '))}</li>`).join('');
    return `<details><summary>${label} · ${stages.length} 项</summary><ul>${list}</ul></details>`;
  }
  async function importFiles(files) {
    if (readonly) return;
    if (isDirty()) throw Error(saveBeforeImport);
    if (files.length!==1) throw Error('请选择一份旧工作簿');
    const file=files[0];
    if(file.size>8*1024*1024) throw Error('旧表不能超过 8 MB');
    // Use the current server revision. Other editors keep their own local input and undo stacks.
    const latest=await api('campaign/state');
    const content=await fileBase64(file);
    const result=await api('campaign/import-preview',{revision:latest.revision,content});
    const changes=result.changes;
    const rows=changes.tables.filter(isConfigSheet).map(t=>`<tr><td>${esc(t.name)}</td><td>${esc(t.before)}</td><td>${esc(t.after)}</td><td>${t.changed?'有变更':'相同'}</td></tr>`).join('');
    const comparison=table(['工作表','导入前记录数','导入后记录数','内容'],rows);
    const description=result.identical?'旧表与当前草稿相同。':result.requiresConfirmation
      ? `确认后，整份${draftName}将替换为旧表内容。核对后可另行发布。`
      : `旧表将导入为${draftName}。`;
    writeModal('旧表导入预览',`<div class="file-list"><span>${esc(file.name)}</span></div><p>${description}</p>${comparison}
      <div class="campaign-import-stages">${stageList('新增车型阶段',changes.addedStages)}${stageList('移出车型阶段',changes.removedStages)}</div>`,
      result.identical ? null : async()=>{
        const imported=await writeApi('campaign/import',{revision:result.revision,content,confirmReplace:true});
        accept(imported); notice(`旧表已导入${draftName}`);
      }, result.requiresConfirmation?'替换草稿':'导入草稿');
    if(result.identical)$('#cancel').textContent='关闭';
  }
  function undoImport() {
    if (readonly || busy || !canUndoImport()) return;
    const revision=saved.revision;
    writeModal('撤销旧表导入',`<p>恢复导入前的${draftName}。</p>`,async()=>{
      accept(await writeApi('campaign/undo-import',{revision}));
      notice('已恢复导入前的草稿');
    },'恢复草稿');
  }
  return {ready,isDirty,summaryName,reportMetrics,modelNames,reportStages,fieldLabel,canUndoImport,selectLegacy,undoImport,hasPendingPublish,
    canUndo:()=>undo.length>0,canRedo:()=>redo.length>0,undo:()=>run(()=>stepLocal(true)),redo:()=>run(()=>stepLocal(false)),
    displayName,identitySearch,historyStep:back=>(back?undo:redo).at(-1)?.group,stepLocal,clearRedo:()=>{redo=[];},
    apply,accept,describeScheduleChanges,saveWithProfiles:profiles=>saveWithChoices({},profiles),
    categoryRequest:(path,extra,request)=>draftRequest(path,edits,extra,request),
    render:renderView,load,hasPendingProjection,handle,save,preparePublish,openExport,downloadTemplate,importFiles,importModule};
})();
