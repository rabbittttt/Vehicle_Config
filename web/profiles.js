'use strict';
const productProfiles = (() => {
  let state, draft, undo = [], redo = [];
  let onDate = localDate(), allDates = false;
  let rivalSeries = '';
  function localDate() {
    const now = new Date();
    return [now.getFullYear(), String(now.getMonth()+1).padStart(2,'0'), String(now.getDate()).padStart(2,'0')].join('-');
  }
  const same = (a,b) => JSON.stringify(a) === JSON.stringify(b);
  const ready = () => Boolean(state);
  const dirty = () => ready() && !same(draft,state.draft);
  const pending = () => ready() && !same(draft,state.published);
  const modelNames = () => draft ? draft.benefits.map(row=>row.model) : [];
  function filterNames(known) {
    const names=new Set([...known,...modelNames()]);
    const represented=new Set([...names].flatMap(seriesMembers));
    for (const row of draft?.rivals || []) {
      for (const series of row.models.flatMap(seriesMembers)) {
        if (!represented.has(series)) names.add(series);
      }
    }
    return [...names];
  }
  // Match product_profiles.series_members when projecting unsaved schedule edits into the grid.
  function seriesMembers(name) {
    const original=name.trim().replace(/\s+/g,' ');
    const label=original.replace(/(?<![0-9])(?:19|20)[0-9]{2}\s*年?\s*款(?![0-9])/g,' ').trim().replace(/\s+/g,' ') || original;
    const brand=vehicleBrands.find(b=>label.startsWith(b));
    if (!brand) return [label];
    const codes=new Set();
    for (let part of label.slice(brand.length).split(/[&＆]/)) {
      part=part.trim();
      if (part.startsWith(brand)) part=part.slice(brand.length).trim();
      const match=part.match(/^(?:全新|焕新|新)?\s*([a-z]+[0-9]+[a-z]*|RX)(?:\s*(?:ultimate|ultra|max\+?|pro\+?|plus|grand\s+design|典藏大观|盲订|小订|首销|汇总))*$/i);
      if (!match) return [label];
      const code=match[1].toUpperCase();
      codes.add(brand==='问界' && ['M9U','M9ULTIMATE','M9ULTRA'].includes(code)?'M9':code);
    }
    return [...codes].map(code=>brand+' '+code);
  }
  function namesFor(scope) {
    let names=[...campaignEditor.modelNames(),...modelNames()];
    if (scope==='rivals') {
      const linked=draft?.rivals.flatMap(row=>row.models) || [];
      names=[...names,...linked].flatMap(seriesMembers);
    }
    // Order Analysis's full model selector sorts by brand and compact subject name.
    const rows=[...new Set(names)].map(name=>{
      const key=name.replace(/\s+/g,'').replace(/\u2011/g,'-');
      const brand=key.match(/^([\u4e00-\u9fff]{1,3}界)/)?.[1];
      const index=vehicleBrands.indexOf(brand);
      return {name,key,rank:index<0?vehicleBrands.length:index};
    });
    rows.sort((a,b)=>a.rank-b.rank || (a.key<b.key?-1:a.key>b.key?1:0));
    return rows.map(row=>row.name);
  }
  function accept(next) {
    state=next; draft=next.draft; undo=[]; redo=[];
    if (isProfileView()) renderKeepingScroll(); else flags();
  }
  async function load() { accept(await api('profiles/state')); }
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
        if (!same(previous,row)) changes.push((previous?'修改':'新增')+' · '+viewLabels[key]+' · '+recordLabel(key,row));
      }
      for(const row of before.values()) changes.push('移除 · '+viewLabels[key]+' · '+recordLabel(key,row));
    }
    return {html:'<ul>'+changes.map(c=>'<li>'+esc(c)+'</li>').join('')+'</ul>',publish:()=>write('publish')};
  }
  function benefitText(row) {
    return row.details || row.name || '';
  }
  function versionsOf(row) {
    return Array.isArray(row?.version) ? row.version : row?.version ? [row.version] : [];
  }
  function versionLabel(row) {
    return versionsOf(row).join('、') || '全部版本';
  }
  function recordLabel(key,row) {
    return key==='benefits' ? [row.model,versionLabel(row),row.start,benefitText(row)].join(' · ') : row.name;
  }
  function benefitGroups() {
    const groups=new Map(namesFor('benefits').map(name=>[name,[]]));
    for (const row of draft.benefits) groups.get(row.model).push(row);
    return groups;
  }
  async function editBenefit(modelName,row) {
    const source=await api('profiles/benefit-versions?model='+encodeURIComponent(modelName));
    const selected=versionsOf(row);
    const versions=new Set([...source.versions,...selected]);
    const options=[...versions].map(v=>`<label><input type="checkbox" name="version" value="${esc(v)}" ${selected.includes(v)?'checked':''}>${esc(v)}</label>`).join('');
    const html=`<form class="form campaign-form"><label>适用车型<output>${esc(modelName)}</output></label>
      <fieldset class="wide benefit-versions"><legend>适用版本</legend><div>
      <label><input type="checkbox" name="allVersions" ${selected.length?'':'checked'}>全部版本</label>${options}</div></fieldset>
      <label class="wide">权益内容<textarea name="details" maxlength="4000" required>${esc(row?benefitText(row):'')}</textarea></label>
      <label>生效日期<input name="start" type="date" value="${esc(row?.start || (allDates?localDate():onDate))}" required></label>
      <label>结束日期<input name="end" type="date" value="${esc(row?.end || '')}"></label></form>`;
    modal(row?'编辑购车权益':'新增购车权益',html,values=>{
      const details=values.get('details').trim(), start=values.get('start'), end=values.get('end');
      if (!details) throw Error('请填写权益内容');
      if (end && end<start) throw Error('结束日期不能早于生效日期');
      const picked=values.getAll('version');
      const unchanged=picked.length===selected.length && picked.every(v=>selected.includes(v));
      const version=unchanged && row ? row.version : picked.length>1 ? picked : (picked[0] || '');
      const next={...(row || {id:newId(),model:modelName}),
        version,start,end,
        details:row && !row.details && details===row.name ? '' : details};
      change('benefits',row?draft.benefits.map(r=>r.id===row.id?next:r):[...draft.benefits,next]);
      if (!allDates && (start>onDate || end && end<onDate)) notice('权益已应用，可在「全部日期」查看');
    },'应用');
    const form=$('#dialog-body form');
    const all=form.elements.allVersions;
    form.querySelector('.benefit-versions').onchange=e=>{
      if (e.target===all && all.checked) {
        for (const box of form.querySelectorAll('[name=version]')) box.checked=false;
      }
      all.checked=!form.querySelector('[name=version]:checked');
    };
    form.onsubmit=e=>{e.preventDefault();$('#confirm').click();};
    if (source.error) $('#dialog-error').textContent=source.error;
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
  function rivalTiles(names) {
    return names.map(name=>`<span class="rival-tile">${esc(name)}</span>`).join('');
  }
  function batchRivals(families, pasted='') {
    const target=pasted?'':rivalSeries || (families.length===1?families[0]:'');
    const choices=option('','多个车系',target)+families.map(m=>option(m,m,target)).join('');
    modal('批量粘贴竞品车型',`<form class="form"><label>车系<select name="series">${choices}</select></label>
      <label class="wide">竞品车型<textarea name="rows" rows="8" required></textarea></label></form>`,values=>{
      const series=values.get('series'), additions=new Map();
      const grid=parseClipboardGrid(values.get('rows')).map(cells=>cells.map(v=>v.trim()));
      const first=grid.findIndex(cells=>cells.some(Boolean));
      const header=grid[first] || [];
      const headed=header.length===2 && header.includes('车系') && header.includes('竞品车型');
      const listHeader=header.length===1 && header[0]==='竞品车型';
      for (const [i,cells] of grid.entries()) {
        if (!cells.some(Boolean) || (i===first && (headed || listHeader))) continue;
        const parts=cells.flatMap(v=>v.split('、')).map(v=>v.trim());
        let model=series, names;
        if (headed) {
          if (cells.length>2) throw Error(`第 ${i+1} 行超出车系和竞品车型两列`);
          model=cells[header.indexOf('车系')];
          names=(cells[header.indexOf('竞品车型')] || '').split('、').map(v=>v.trim()).filter(Boolean);
          if (!names.length) continue;
        } else {
          if (!series || (cells.length>1 && families.includes(cells[0]))) model=parts.shift();
          names=parts.filter(Boolean);
        }
        if (series && series!==model) throw Error(`第 ${i+1} 行属于「${model}」，请选择「多个车系」`);
        if (!families.includes(model)) throw Error(`第 ${i+1} 行车系不存在：${model || '（空）'}`);
        if (!names.length) throw Error(`第 ${i+1} 行缺少竞品车型`);
        if (names.some(n=>n.length>256)) throw Error(`第 ${i+1} 行竞品名称超过 256 个字符`);
        if (!additions.has(model)) additions.set(model,new Set());
        for (const name of names) additions.get(model).add(name);
      }
      if (!additions.size) throw Error('请粘贴竞品车型');
      const current=rivalIndex();
      let rows=draft.rivals;
      for (const [model,names] of additions) {
        rows=linkedRows(rows,model,[...(current.get(model)?.values() || []),...names],new Map());
      }
      if (rows.length>10000) throw Error('竞品车型记录不能超过 10000 条');
      change('rivals',rows);
    },'应用');
    const form=$('#dialog-body form');
    const hint=()=>{form.elements.rows.placeholder=form.elements.series.value?'竞品甲、竞品乙':'车系一、竞品甲、竞品乙\n车系二、竞品丙';};
    form.elements.series.onchange=hint;
    hint();
    form.elements.rows.value=pasted;
    form.elements.rows.focus();
  }
  function renderRivals(query) {
    const index=rivalIndex();
    const eligibleModels = allProductNames().filter(name=>matchesModelAndYear(name));
    const eligibleStages = campaignEditor.reportStages().filter(stage=>matchesModelAndYear(stage.model,stage.secondary));
    const eligibleSeries = new Set([...eligibleModels,...eligibleStages.map(stage=>stage.model)].flatMap(seriesMembers));
    const families = namesFor('rivals').filter(name=>eligibleSeries.has(name));
    if (!families.includes(rivalSeries)) rivalSeries='';
    $('#actions').innerHTML='<label class="profile-date">车系<select id="rival-series">'+
      option('','全部车系',rivalSeries)+families.map(name=>option(name,name,rivalSeries)).join('')+'</select></label>'+
      (!readonly && families.length?'<button id="batch-rivals">批量粘贴</button>':'');
    $('#rival-series').onchange=e=>{rivalSeries=e.target.value;page=1;render();};
    if ($('#batch-rivals')) $('#batch-rivals').onclick=()=>batchRivals(families);
    const rows=families.filter(name=>!rivalSeries || name===rivalSeries)
      .map(m=>[m,[...(index.get(m)?.values() || [])]])
      .filter(([m,names])=>[m,...names].some(n=>n.toLowerCase().includes(query)));
    if (!rows.length) {
      $('#content').innerHTML='<div class="empty"><strong>暂无符合条件的车系</strong></div>';
      return;
    }
    const [start,end]=paginator(rows.length);
    $('#count').textContent=rows.length+' 个车系';
    const body=rows.slice(start,end).map(([m,names])=>{
      const tiles=`<div class="rival-tiles"${readonly?'':' aria-hidden="true"'}>${rivalTiles(names)}</div>`;
      const cell=readonly?tiles:`<div class="rival-cell">${tiles}<input type="text" data-rival-model="${esc(m)}" aria-label="${esc(m)}的竞品车型" value="${esc(names.join('、'))}"></div>`;
      return `<tr><th scope="row">${esc(m)}</th><td>${cell}</td></tr>`;
    });
    $('#content').innerHTML='<div class="scroll"><table class="rival-table"><thead><tr><th>车系</th><th>竞品车型</th></tr></thead><tbody>'+body.join('')+'</tbody></table></div>';
    for(const field of $('#content').querySelectorAll('[data-rival-model]')) {
      let base;
      const ids=new Map();
      field.onfocus=()=>{base=draft;};
      field.onkeydown=e=>{if (e.key==='Enter' && !e.isComposing) field.blur();};
      field.onblur=()=>{
        const names=[...(rivalIndex().get(field.dataset.rivalModel)?.values() || [])];
        field.value=names.join('、');
        field.previousElementSibling.innerHTML=rivalTiles(names);
      };
      field.onpaste=event=>{
        const pasted=event.clipboardData?.getData('text/plain') || '';
        if (!/[\r\n\t]/.test(pasted)) return;
        event.preventDefault();
        let grid;
        try { grid=parseClipboardGrid(pasted).filter(row=>row.some(v=>v.trim())); }
        catch (error) { notice(error.message,true); return; }
        if (!grid.length) return;
        const first=grid[0].map(v=>v.trim());
        if (first.length>1 && (first.includes('车系') || families.includes(first[0]))) {
          batchRivals(families,pasted); return;
        }
        if (first.length===1 && first[0]==='竞品车型') grid.shift();
        const names=grid.flat().flatMap(v=>v.split(/[、\n]/)).map(v=>v.trim()).filter(Boolean);
        if (!names.length) return;
        field.setRangeText(names.join('、'),field.selectionStart,field.selectionEnd,'end');
        field.dispatchEvent(new Event('input',{bubbles:true}));
      };
      field.oninput=()=>{
        if (readonly || busy) return;
        base ||= draft;
        const names=field.value.split('、').map(n=>n.trim()).filter(Boolean);
        const rows=linkedRows(base.rivals,field.dataset.rivalModel,names,ids);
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
    const rows=scope==='rivals'?namesFor(scope).map(m=>[m,template?'':[...(index.get(m)?.values() || [])].join('、')]):
      template?namesFor(scope).map(m=>[m,'','','','','']):
        [...benefitGroups().values()].flatMap(records=>records.map(r=>[r.model,versionsOf(r).join('\n'),r.start,r.end,benefitText(r),r.id]));
    await download('profiles/workbook',{scope,rows,template},viewLabels[scope]+(template?'模板':'')+'.xlsx');
  }
  async function importFiles(files) {
    const scope=view, [file]=await encodeWorkbooks(files);
    const result=await api('profiles/import-preview',{scope,file,data:draft,models:namesFor(scope)});
    if (!result.changes.length) return notice('与当前资料一致');
    const rows=result.changes.map(([label,before,after])=>`<tr><td>${esc(label)}</td><td>${esc(before)}</td><td>${esc(after)}</td></tr>`);
    modal('导入'+viewLabels[scope]+' · '+rows.length+' 项变更','<div class="scroll"><table><thead><tr><th>车型 / 项目</th><th>修改前</th><th>修改后</th></tr></thead><tbody>'+rows.join('')+'</tbody></table></div>',
      ()=>change(scope,result.rows),'应用到编辑区');
  }

  function render() {
    const actions=$('#actions');
    actions.replaceChildren(); $('#count').textContent=''; $('#pagination').replaceChildren();
    if (!ready()) { $('#content').textContent='车型资料未载入'; return; }
    const query=searchValue().toLowerCase();
    if (view==='rivals') return renderRivals(query);
    const matchingStages=new Set(campaignEditor.reportStages().filter(s=>matchesModelAndYear(s.model,s.secondary)).map(s=>s.model));
    const active=n=>matchesModelAndYear(n,'') || matchingStages.has(n);
    actions.innerHTML=`<label class="profile-date">有效日期<input aria-label="有效日期" type="date" value="${esc(onDate)}" ${allDates?'disabled':''}></label><label class="profile-all"><input type="checkbox" ${allDates?'checked':''}>全部日期</label>`;
    actions.querySelector('[type=date]').onchange=e=>{onDate=e.target.value || localDate();page=1;render();};
    actions.querySelector('[type=checkbox]').onchange=e=>{allDates=e.target.checked;page=1;render();};
    const groups=[];
    for (const [name,records] of benefitGroups()) {
      if (!active(name)) continue;
      const matchName=name.toLowerCase().includes(query);
      const visible=records.filter(r=>{
        if (!allDates && (r.start>onDate || r.end && r.end<onDate)) return false;
        return matchName || [r.details,r.name,versionLabel(r),r.start,r.end].some(v=>String(v || '').toLowerCase().includes(query));
      });
      if (matchName || visible.length) groups.push([name,visible]);
    }
    if (!groups.length) {
      $('#content').innerHTML='<div class="empty"><strong>暂无符合条件的车型</strong></div>';
      return;
    }
    const [start,end]=paginator(groups.length);
    $('#count').textContent=groups.length+' 款车型';
    const headers=['适用车型','权益内容','适用版本','有效期'];
    if (!readonly) headers.push('操作');
    const body=groups.slice(start,end).map(([name,records])=>{
      const count=records.length || 1;
      const add=`<button class="link" data-profile-action="new" data-model="${esc(name)}">新增权益</button>`;
      return (records.length?records:[null]).map((r,i)=>{
        const heading=i===0?`<th scope="${count>1?'rowgroup':'row'}" rowspan="${count}">${esc(name)}</th>`:'';
        const cells=r?`<td class="benefit-detail">${esc(benefitText(r))}</td>
          <td class="benefit-version">${esc(versionLabel(r))}</td>
          <td class="benefit-period">${esc(r.start)} 至 ${esc(r.end || '长期')}</td>`:'<td class="benefit-blank" colspan="3"></td>';
        const controls=r?`<span class="benefit-record-actions"><button class="link" data-profile-action="edit" data-id="${esc(r.id)}">编辑</button>
          <button class="link" data-profile-action="remove" data-id="${esc(r.id)}">移除</button></span>`:'';
        return '<tr>'+heading+cells+
          (readonly?'':'<td class="operation">'+controls+(i===0?add:'')+'</td>')+'</tr>';
      }).join('');
    });
    $('#content').innerHTML='<div class="scroll"><table class="profile-table"><thead><tr>'+headers.map(h=>'<th>'+h+'</th>').join('')+'</tr></thead>'+body.map(group=>'<tbody>'+group+'</tbody>').join('')+'</table></div>';
  }
  function handle(b) {
    if (!ready() || readonly || busy || view!=='benefits') return;
    const action=b.dataset.profileAction;
    if (action==='new') return run(()=>editBenefit(b.dataset.model));
    const row=draft.benefits.find(r=>r.id===b.dataset.id);
    if (!row) return;
    if (action==='edit') return run(()=>editBenefit(row.model,row));
    if (action==='remove') modal('移除购车权益？',esc(recordLabel('benefits',row)),
      ()=>change('benefits',draft.benefits.filter(r=>r.id!==row.id)),'移除');
  }
  return {openExport:()=>excel(),template:()=>excel(true),importFiles,ready,filterNames,isDirty:dirty,hasPendingPublish:pending,load,save:()=>write('save'),preparePublish,
    canUndo:()=>undo.length>0,canRedo:()=>redo.length>0,undo:()=>step(undo,redo),redo:()=>step(redo,undo),render,handle};
})();
