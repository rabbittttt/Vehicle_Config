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
  function checkList(caption,key,choices,selected) {
    return `<fieldset class="wide profile-checks"><legend>${caption}</legend>${choices.map(([id,label])=>
      `<label><input type="checkbox" name="${key}" value="${esc(id)}" ${selected.includes(id)?'checked':''}>${esc(label)}</label>`).join('')}</fieldset>`;
  }
  function editRival(row={}) {
    const names=products(), defaults=model?[model]:names.length===1?names:[];
    const html=input('竞品车型','name',row.name,'required')+input('竞品版本','version',row.version)+
      input('指导价（万元）','price',row.price,'type="number" min="0" step="any"')+
      checkList('关联产品','models',names.map(n=>[n,n]),row.models || defaults);
    modal(row.id?'编辑竞品':'新增竞品',form(html),values=>{
      const name=values.get('name').trim(), version=values.get('version').trim();
      if (!name) throw Error('请填写竞品车型');
      if (draft.rivals.some(r=>r.id!==row.id && r.name.toLowerCase()===name.toLowerCase() && r.version.toLowerCase()===version.toLowerCase()))
        throw Error('该竞品和版本已存在，请直接关联');
      upsert('rivals',row,{id:row.id || newId(),name,version,price:values.get('price'),models:values.getAll('models')});
    },'应用');
  }
  function linkRivals() {
    const choices=draft.rivals.map(r=>[r.id,[r.name,r.version].filter(Boolean).join(' · ')]);
    const changes=new Map();
    modal('关联竞品',form(productSelect(model)+checkList('竞品车型','ids',choices,[])+
      '<input type="hidden" name="changes" value="[]">'),()=>{
      change('rivals',draft.rivals.map(r=>{
        const models=new Set(r.models);
        for (const [target,ids] of changes) {
          if (ids.includes(r.id)) models.add(target); else models.delete(target);
        }
        return {...r,models:[...models]};
      }));
    },'应用');
    const select=$('#dialog-body [name=model]');
    const controls=[...$('#dialog-body').querySelectorAll('[name=ids]')];
    const linked=target=>draft.rivals.filter(r=>r.models.includes(target)).map(r=>r.id);
    function reflect() {
      const selected=new Set(changes.get(select.value) || linked(select.value));
      for(const control of controls) {
        control.checked=selected.has(control.value); control.disabled=!select.value;
      }
    }
    for(const control of controls) control.onchange=()=>{
      const ids=controls.filter(c=>c.checked).map(c=>c.value);
      if (same(ids,linked(select.value))) changes.delete(select.value);
      else changes.set(select.value,ids);
      $('#dialog-body [name=changes]').value=JSON.stringify([...changes]);
    };
    select.onchange=reflect; reflect();
    initialForm=formSnapshot();
  }
  function render() {
    const benefits=view==='benefits', key=view, actions=$('#actions');
    actions.replaceChildren(); $('#count').textContent=''; $('#pagination').replaceChildren();
    if (!ready()) { $('#content').textContent='车型资料未载入'; return; }
    const matchingStages=new Set(campaignEditor.reportStages().filter(s=>matchesModelAndYear(s.model,s.secondary)).map(s=>s.model));
    const active=n=>matchesModelAndYear(n,'') || matchingStages.has(n);
    if (benefits) {
      actions.innerHTML=`<label class="profile-date">有效日期<input aria-label="有效日期" type="date" value="${esc(onDate)}" ${allDates?'disabled':''}></label><label class="profile-all"><input type="checkbox" ${allDates?'checked':''}>全部日期</label>`;
      actions.querySelector('[type=date]').onchange=e=>{onDate=e.target.value || localDate();page=1;render();};
      actions.querySelector('[type=checkbox]').onchange=e=>{allDates=e.target.checked;page=1;render();};
    }
    if (!readonly) {
      if (!benefits && draft.rivals.length && products().length) actions.insertAdjacentHTML('beforeend',button('link','关联竞品'));
      if (!benefits || products().length) actions.insertAdjacentHTML('beforeend',button('new',benefits?'新增权益':'新增竞品'));
    }
    const query=searchValue().toLowerCase();
    const rows=draft[key].filter(r=>{
      if (benefits && (!active(r.model) || !allDates && (r.start>onDate || r.end && r.end<onDate))) return false;
      if (!benefits && (model || year) && !r.models.some(active)) return false;
      return Object.entries(r).some(([k,v])=>k!=='id' && String(v).toLowerCase().includes(query));
    });
    if (!rows.length) {
      const msg=benefits && !products().length?'请先在「车型与日程」新增车型':benefits?'暂无符合条件的购车权益':'暂无符合条件的竞品车型';
      $('#content').innerHTML='<div class="empty"><strong>'+msg+'</strong></div>'; return;
    }
    const headers=benefits?['适用车型','购车权益','适用版本','有效期']:['竞品车型','版本','指导价（万元）','关联产品'];
    if (!readonly) headers.push('操作');
    const [start,end]=paginator(rows.length); $('#count').textContent=rows.length+' 条记录';
    const body=rows.slice(start,end).map(r=>{
      const cells=benefits?[esc(r.model),esc(r.name)+'<small>'+esc(r.details)+'</small>',esc(r.version || '全部版本'),esc(r.start)+' 至 '+esc(r.end || '长期')]:
        [esc(r.name),esc(r.version || '—'),esc(r.price || '—'),esc(r.models.join('、') || '尚未关联')];
      if (!readonly) cells.push(button('edit','编辑',r.id)+(benefits || !r.models.length?button('remove','移除',r.id):''));
      return '<tr>'+cells.map(c=>'<td>'+c+'</td>').join('')+'</tr>';
    });
    $('#content').innerHTML='<div class="scroll"><table class="profile-table"><thead><tr>'+headers.map(h=>'<th>'+h+'</th>').join('')+'</tr></thead><tbody>'+body.join('')+'</tbody></table></div>';
  }
  function handle(b) {
    if (!ready() || readonly || busy) return;
    const action=b.dataset.profileAction, row=draft[view].find(r=>r.id===b.dataset.id);
    if (action==='link') return linkRivals();
    if (action==='remove' && row && (view==='benefits' || !row.models.length)) {
      const key=view;
      return modal('移除'+viewLabels[key]+'？',esc(row.name),()=>change(key,draft[key].filter(r=>r.id!==row.id)),'移除');
    }
    if (action==='new' || row) (view==='benefits'?editBenefit:editRival)(row);
  }
  return {ready,modelNames,isDirty:dirty,hasPendingPublish:pending,load,reload,save:()=>write('save'),preparePublish,
    canUndo:()=>undo.length>0,canRedo:()=>redo.length>0,undo:()=>step(undo,redo),redo:()=>step(redo,undo),render,handle};
})();
