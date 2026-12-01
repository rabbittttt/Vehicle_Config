'use strict';
const productProfiles = (() => {
  let state, draft, undo = [], redo = [];
  let onDate = localDate(), allDates = false;
  function localDate() {
    const now = new Date();
    return [now.getFullYear(), String(now.getMonth()+1).padStart(2,'0'), String(now.getDate()).padStart(2,'0')].join('-');
  }
  const same = (a,b) => JSON.stringify(a) === JSON.stringify(b);
  const ready = () => Boolean(state);
  const dirty = () => ready() && !same(draft,state.draft);
  const pending = () => ready() && !same(draft,state.published);
  const modelNames = () => draft ? [...new Set([...draft.benefits.map(row=>row.model),...draft.rivals.flatMap(row=>row.models)])] : [];
  const products = () => [...new Set([...campaignEditor.reportStages().filter(s=>s.hasSummary).map(s=>s.model),...modelNames()])];
  function accept(next) {
    state=next; draft=next.draft; undo=[]; redo=[];
    if (isProfileView()) renderKeepingScroll(); else flags();
  }
  async function load() { accept(await api('profiles/state')); }
  function reload() {
    if (dirty()) modal('放弃未保存的车型资料修改？','',load,'重新载入草稿');
    else run(load);
  }
  function change(key, rows) {
    const next={...draft,[key]:rows};
    if (same(next,draft)) return;
    undo.push(draft); if (undo.length>30) undo.shift();
    redo=[]; draft=next; renderKeepingScroll();
  }
  function step(from,to) {
    if (!from.length || readonly || busy) return;
    to.push(draft); draft=from.pop(); renderKeepingScroll();
  }
  async function write(action) {
    accept(await writeApi('profiles/'+action,{data:draft,revision:state.revision}));
  }
  async function preparePublish() {
    const latest=await api('profiles/state');
    if (latest.revision!==state.revision) {
      if (dirty() && !same(draft,latest.draft)) throw Error('车型资料已被其他人修改，请重新载入草稿后核对');
      accept(latest);
    }
    if (!pending()) return null;
    const changes=[];
    for(const key of ['benefits','rivals']) {
      const before=new Map(state.published[key].map(r=>[r.id,r]));
      for(const row of draft[key]) {
        const previous=before.get(row.id); before.delete(row.id);
        if (!same(previous,row)) changes.push((previous?'修改':'新增')+' · '+viewLabels[key]+' · '+row.name);
      }
      for(const row of before.values()) changes.push('移除 · '+viewLabels[key]+' · '+row.name);
    }
    return {html:'<ul>'+changes.map(c=>'<li>'+esc(c)+'</li>').join('')+'</ul>',publish:()=>write('publish')};
  }
  function button(action,label,id='') {
    return `<button type="button" class="${id?'link':'quiet'}" data-profile-action="${action}" data-id="${esc(id)}">${label}</button>`;
  }
  function input(label,key,value='',attrs='') {
    return `<label>${label}<input name="${key}" value="${esc(value)}" maxlength="256" ${attrs}></label>`;
  }
  function productSelect(selected) {
    const names=products();
    return '<label>适用车型'+formSelect('model',names.map(n=>[n,n]),selected || model || (names.length===1?names[0]:''),true)+'</label>';
  }
  function editBenefit(row={}) {
    const html=productSelect(row.model)+input('权益名称','name',row.name,'required')+
      input('适用版本','version',row.version,'placeholder="全部版本"')+
      input('生效日期','start',row.start || localDate(),'type="date" required')+
      input('结束日期','end',row.end,'type="date"')+
      `<label class="wide">权益内容<textarea name="details" maxlength="4000">${esc(row.details)}</textarea></label>`;
    modal(row.id?'编辑购车权益':'新增购车权益',form(html),values=>{
      const next=Object.fromEntries([...values].map(([k,v])=>[k,v.trim()]));
      if (!next.name) throw Error('请填写权益名称');
      if (next.end && next.end<next.start) throw Error('结束日期不能早于生效日期');
      upsert('benefits',row,{...next,id:row.id || newId()});
      if (!allDates && (next.start>onDate || next.end && next.end<onDate)) notice('权益已应用，可在「全部日期」查看');
    },'应用');
  }
  const form = html=>'<form class="form campaign-form">'+html+'</form>';
  function upsert(key,old,row) {
    change(key,old.id?draft[key].map(r=>r.id===old.id?row:r):[...draft[key],row]);
  }
  function rivalIndex() {
    const byModel=new Map();
    for(const r of draft.rivals) for(const m of r.models) {
      if (!byModel.has(m)) byModel.set(m,new Map());
      byModel.get(m).set(r.name.toLowerCase(),r.name);
    }
    return byModel;
  }
  function linkedRows(base,target,names,ids) {
    const selected=new Map(names.map(n=>[n.toLowerCase(),n]));
    const missing=new Map(selected);
    const linked=new Set(base.filter(r=>r.models.includes(target)).map(r=>r.name.toLowerCase()));
    const rows=base.map(r=>{
      const key=r.name.toLowerCase();
      if (!selected.has(key)) return r.models.includes(target)?{...r,models:r.models.filter(m=>m!==target)}:r;
      missing.delete(key);
      if (linked.has(key)) return r;
      linked.add(key);
      return {...r,models:[...r.models,target]};
    });
    for(const [key,name] of missing) {
      if (!ids.has(key)) ids.set(key,newId());
      rows.push({id:ids.get(key),name,version:'',price:'',models:[target]});
    }
    return rows;
  }
  function renderRivals(active,query) {
    const index=rivalIndex();
    const rows=allProductNames().filter(active).map(m=>[m,[...(index.get(m)?.values() || [])]])
      .filter(([m,names])=>[m,...names].some(n=>n.toLowerCase().includes(query)));
    if (!rows.length) {
      $('#content').innerHTML='<div class="empty"><strong>暂无符合条件的车型</strong></div>';
      return;
    }
    const [start,end]=paginator(rows.length);
    $('#count').textContent=rows.length+' 款车型';
    const body=rows.slice(start,end).map(([m,names])=>{
      const value=esc(names.join('\n'));
      const cell=readonly?value:`<textarea data-rival-model="${esc(m)}" aria-label="${esc(m)}的竞品车型" rows="${Math.max(1,Math.min(4,names.length))}">${value}</textarea>`;
      return `<tr><th scope="row">${esc(m)}</th><td>${cell}</td></tr>`;
    });
    $('#content').innerHTML='<div class="scroll"><table class="rival-table"><thead><tr><th>车型</th><th>竞品车型'+(readonly?'':'（每行一个）')+'</th></tr></thead><tbody>'+body.join('')+'</tbody></table></div>';
    for(const field of $('#content').querySelectorAll('[data-rival-model]')) {
      let base;
      const ids=new Map();
      field.onfocus=()=>{base=draft;};
      field.oninput=()=>{
        if (readonly || busy) return;
        base ||= draft;
        const lines=field.value.split(/\r?\n/).map(n=>n.trim()).filter(Boolean);
        const rows=linkedRows(base.rivals,field.dataset.rivalModel,lines,ids);
        field.rows=Math.min(4,Math.max(1,field.value.split('\n').length));
        if (same(rows,draft.rivals)) return;
        if (draft===base) {
          undo.push(base); if (undo.length>30) undo.shift();
          redo=[];
        }
        if (same(rows,base.rivals)) { undo.pop(); draft=base; }
        else draft={...base,rivals:rows};
        flags();
      };
    }
  }
  async function excel(template=false) {
    const scope=view, index=rivalIndex();
    const rows=scope==='rivals'?allProductNames().map(m=>[m,template?'':[...(index.get(m)?.values() || [])].join('\n')]):
      template?[]:draft.benefits.map(r=>[r.model,r.name,r.version,r.start,r.end,r.details,r.id]);
    await download('profiles/workbook',{scope,rows},viewLabels[scope]+(template?'模板':'')+'.xlsx');
  }
  async function importFiles(files) {
    const scope=view, [file]=await encodeWorkbooks(files);
    const result=await api('profiles/import-preview',{scope,file,data:draft,models:allProductNames()});
    if (!result.changes.length) return notice('与当前资料一致');
    const rows=result.changes.map(([label,before,after])=>`<tr><td>${esc(label)}</td><td>${esc(before)}</td><td>${esc(after)}</td></tr>`);
    modal('导入'+viewLabels[scope]+' · '+rows.length+' 项变更','<div class="scroll"><table><thead><tr><th>车型 / 项目</th><th>修改前</th><th>修改后</th></tr></thead><tbody>'+rows.join('')+'</tbody></table></div>',
      ()=>change(scope,result.rows),'应用到编辑区');
  }

  function render() {
    const actions=$('#actions');
    actions.replaceChildren(); $('#count').textContent=''; $('#pagination').replaceChildren();
    if (!ready()) { $('#content').textContent='车型资料未载入'; return; }
    const matchingStages=new Set(campaignEditor.reportStages().filter(s=>matchesModelAndYear(s.model,s.secondary)).map(s=>s.model));
    const active=n=>matchesModelAndYear(n,'') || matchingStages.has(n);
    const query=searchValue().toLowerCase();
    if (view==='rivals') return renderRivals(active,query);
    actions.innerHTML=`<label class="profile-date">有效日期<input aria-label="有效日期" type="date" value="${esc(onDate)}" ${allDates?'disabled':''}></label><label class="profile-all"><input type="checkbox" ${allDates?'checked':''}>全部日期</label>`;
    actions.querySelector('[type=date]').onchange=e=>{onDate=e.target.value || localDate();page=1;render();};
    actions.querySelector('[type=checkbox]').onchange=e=>{allDates=e.target.checked;page=1;render();};
    if (!readonly && products().length) actions.insertAdjacentHTML('beforeend',button('new','新增权益'));
    const rows=draft.benefits.filter(r=>{
      if (!active(r.model) || !allDates && (r.start>onDate || r.end && r.end<onDate)) return false;
      return Object.entries(r).some(([k,v])=>k!=='id' && String(v).toLowerCase().includes(query));
    });
    if (!rows.length) {
      const msg=!products().length?'请先在「车型与日程」新增车型':'暂无符合条件的购车权益';
      $('#content').innerHTML='<div class="empty"><strong>'+msg+'</strong></div>'; return;
    }
    const headers=['适用车型','购车权益','适用版本','有效期'];
    if (!readonly) headers.push('操作');
    const [start,end]=paginator(rows.length); $('#count').textContent=rows.length+' 条记录';
    const body=rows.slice(start,end).map(r=>{
      const cells=[esc(r.model),esc(r.name)+'<small>'+esc(r.details)+'</small>',esc(r.version || '全部版本'),esc(r.start)+' 至 '+esc(r.end || '长期')];
      if (!readonly) cells.push(button('edit','编辑',r.id)+button('remove','移除',r.id));
      return '<tr>'+cells.map(c=>'<td>'+c+'</td>').join('')+'</tr>';
    });
    $('#content').innerHTML='<div class="scroll"><table class="profile-table"><thead><tr>'+headers.map(h=>'<th>'+h+'</th>').join('')+'</tr></thead><tbody>'+body.join('')+'</tbody></table></div>';
  }
  function handle(b) {
    if (!ready() || readonly || busy) return;
    const action=b.dataset.profileAction, row=draft[view].find(r=>r.id===b.dataset.id);
    if (action==='remove' && row) {
      const key=view;
      return modal('移除'+viewLabels[key]+'？',esc(row.name),()=>change(key,draft[key].filter(r=>r.id!==row.id)),'移除');
    }
    if (action==='new' || row) editBenefit(row);
  }
  return {openExport:()=>excel(),template:()=>excel(true),importFiles,ready,modelNames,isDirty:dirty,hasPendingPublish:pending,load,reload,save:()=>write('save'),preparePublish,
    canUndo:()=>undo.length>0,canRedo:()=>redo.length>0,undo:()=>step(undo,redo),redo:()=>step(redo,undo),render,handle};
})();
