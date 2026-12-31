'use strict';
const demandEditor=(()=>{
  let data=null;
  const pending=new Map(), past=[], future=[];
  const name=row=>campaignEditor.displayName(row.model.startsWith(row.brand)?row.model:row.brand+' '+row.model);
  const key=(row,month)=>row.id+':'+month;
  const value=(row,month)=>pending.get(key(row,month))?.quantity ?? row.values?.[month] ?? '';
  const valid=text=>/^\d+$/.test(text) && Number(text)<=1e12;

  function identity(row){
    const compact=text=>text.normalize('NFKC').replace(/\s+/g,'').toUpperCase();
    const label=compact(row.model),prefix=compact(row.brand);
    const short=label.startsWith(prefix)?label.slice(prefix.length):label;
    return short.replace(/(?:20)?(\d{2})年?款$/,'20$1款').replace(/(20\d{2})$/,'$1款');
  }
  function match(row){
    const key=identity(row);
    const options=data.rows.filter(item=>item.brand===row.brand);
    const exact=options.filter(item=>identity(item)===key);
    const candidates=exact.length?exact:options.filter(item=>identity(item).replace(/20\d{2}款$/,'')===key);
    return {...row,options,target:candidates.length===1?candidates[0]:null};
  }
  async function importFiles(files){
    if(files.length>10)throw Error('一次最多选择 10 份要货预测表');
    const rows=[];
    for(const file of files){
      if(!/\.xlsx$/i.test(file.name)||file.name.startsWith('~$')||!file.size||file.size>12*1024*1024)
        throw Error(file.name+' 请选择不超过 12 MB 的 .xlsx 文件');
      const workbook={filename:file.name,content:await fileBase64(file)};
      let result;
      try {result=await api('demand/inspect',workbook);}
      catch(error){throw Error(file.name+' · '+error.message);}
      if(result.rows===null){
        if(files.length===1)return previewDemand(workbook);
        throw Error(file.name+' 首张工作表没有要货预测，普通模板请单独导入');
      }
      if(result.current!==data.current)throw Error('月份已变化，请重新载入要货计划');
      rows.push(...result.rows.map(match));
    }
    const submit=async()=>{
      const edits=[],seen=new Set();
      for(const row of rows){
        if(!row.target)continue;
        const {brand,model}=row.target;
        for(const [month,quantity] of Object.entries(row.values)){
          const id=JSON.stringify([brand,identity(row.target),month]);
          if(seen.has(id))throw Error(name(row.target)+' '+month+' 重复填报，请核对文件和车型');
          seen.add(id);
          edits.push({brand,model,month,quantity});
        }
      }
      if(!edits.length)throw Error('未选择可导入的车型');
      const workbook=await api('demand/prepare',{edits});
      workbook.filename=files.map(f=>f.name).join('、');
      await previewDemand(workbook);
      return false;
    };
    const missing=rows.filter(row=>!row.target);
    if(!missing.length)return submit();
    const fields=missing.map(({brand,model,options},i)=>`<label>${esc(brand)} ${esc(model)}
      <select required name="row${i}"><option value="">选择车型</option>
      ${options.map((item,j)=>`<option value="${j}">${esc(name(item))}</option>`).join('')}
      <option value="new">新增车型</option><option value="skip">跳过此行</option></select>
      <input hidden name="new${i}" maxlength="200" placeholder="车型（含年款）"></label>`).join('');
    modal('核对未匹配车型','<form class="form">'+fields+'</form>',form=>{
      missing.forEach((row,i)=>{
        const selected=form.get('row'+i);
        row.target=row.options[selected];
        if(selected==='new'){
          const model=form.get('new'+i).trim();
          if(!modelYear(model))throw Error(row.model+' 请选择或补全年款');
          row.target={brand:row.brand,model};
        }
      });
      return submit();
    },'预览变更');
    $('#dialog-body form').onchange=event=>{
      const select=event.target;
      if(select.tagName!=='SELECT')return;
      const input=select.nextElementSibling;
      input.hidden=select.value!=='new';
      input.required=!input.hidden;
      if(!input.hidden){
        if(!input.value)input.value=missing[Number(select.name.slice(3))].model;
        input.focus();
      }
    };
  }

  async function load(){
    const snapshot=await api('demand/state',{});
    snapshot.rows.forEach((row,id)=>row.id=id);
    data=snapshot;
    pending.clear();
    past.length=future.length=0;
    render();
  }
  async function afterSave(){
    try {await load();}
    catch {
      data=null;
      pending.clear();
      past.length=future.length=0;
      render();
      throw Error('要货计划已保存，页面刷新失败，请重新载入');
    }
  }
  function apply(batch,field){
    for(const {row,month,...change} of batch){
      const quantity=change[field], id=key(row,month);
      if(quantity==='' || quantity===row.values?.[month])pending.delete(id);
      else pending.set(id,{brand:row.brand,model:row.model,month,quantity});
    }
    flags();
  }
  function change(batch){
    const changes=batch.map(item=>({...item,before:value(item.row,item.month)}))
      .filter(item=>item.before!==item.after);
    if(!changes.length)return;
    past.push(changes);
    if(past.length>100)past.shift();
    future.length=0;
    apply(changes,'after');
    notice();
  }
  function replay(from,to,field){
    const batch=from.pop();
    if(!batch)return;
    to.push(batch);
    apply(batch,field);
    draw(true);
  }
  function add(){
    modal('新增车型',`<form class="form"><label>品牌<input name="brand" required maxlength="200"></label>
      <label>车型（含年款）<input name="model" required maxlength="200"></label></form>`,form=>{
      const row={brand:form.get('brand').trim(),model:form.get('model').trim(),id:data.rows.length};
      if(!row.brand || !modelYear(row.model))throw Error('请填写品牌和带年款的车型');
      if(data.rows.some(r=>name(r).replaceAll(' ','')===name(row).replaceAll(' ','')))throw Error('该车型已在要货计划中');
      data.rows.unshift(row);
      resetFilters();
      const input=$('.demand-grid input[data-month="'+data.current+'"]');
      if(input)setTimeout(()=>input.focus(),0);
    },'添加');
  }
  function draw(keep=false){
    const content=$('#content'), previous=content.querySelector('.demand-scroll');
    $('#pagination').replaceChildren();
    $('#count').textContent='';
    $('#actions').replaceChildren();
    if(!data){content.innerHTML='<div class="empty">暂无要货计划数据</div>';return;}
    if(!readonly){
      $('#actions').innerHTML='<button type="button" id="demand-add">新增车型</button>';
      $('#actions button').onclick=add;
    }
    const query=searchValue().toLowerCase();
    const rows=data.rows.filter(row=>matchesModelAndYear(name(row)) && name(row).toLowerCase().includes(query));
    $('#count').textContent=rows.length+' 个车型';
    if(!rows.length){content.innerHTML='<div class="empty">暂无符合条件的车型</div>';return;}
    const {months,current}=data;
    const left=previous?.scrollLeft,top=previous?.scrollTop;
    const header=months.map(m=>`<th class="${m===current?'current':''}">${esc(m)}</th>`).join('');
    const body=rows.map((row,i)=>`<tr><th scope="row">${esc(name(row))}</th>${months.map((month,j)=>
      `<td><input inputmode="numeric" data-i="${i}" data-j="${j}" data-month="${esc(month)}"
      aria-label="${esc(name(row))} ${esc(month)}" value="${esc(value(row,month))}"
      class="${pending.has(key(row,month))?'changed':''}" ${readonly?'readonly':''}></td>`).join('')}</tr>`).join('');
    content.innerHTML=`<div class="scroll demand-scroll"><table class="demand-grid"><thead><tr><th>车型</th>${header}</tr></thead><tbody>${body}</tbody></table></div>`;
    const grid=content.firstChild;
    grid.scrollLeft=left ?? Math.max(0,(months.indexOf(current)-1)*96);
    if(keep)grid.scrollTop=top;
    if(readonly)return;
    grid.onfocusin=e=>{if(e.target.matches('input'))e.target.select();};
    grid.oninput=e=>{
      const input=e.target,{i,month}=input.dataset,row=rows[i],text=input.value.trim();
      if(text && !valid(text)){
        input.value=value(row,month);
        return notice('要货量须为 0 至 1 万亿之间的整数',true);
      }
      change([{row,month,after:text===''?(row.values?.[month] ?? ''):Number(text)}]);
      input.classList.toggle('changed',pending.has(key(row,month)));
    };
    grid.onfocusout=e=>{
      const {i,month}=e.target.dataset;
      if(rows[i])e.target.value=value(rows[i],month);
    };
    grid.onpaste=e=>{
      e.preventDefault();
      const {i,j}=e.target.dataset,batch=[];
      const lines=e.clipboardData.getData('text/plain').replace(/\r\n?/g,'\n').split('\n');
      for(const [y,line] of lines.entries()){
        for(const [x,raw] of line.split('\t').entries()){
          const text=raw.trim();
          if(!text)continue;
          const row=rows[Number(i)+y],month=months[Number(j)+x];
          if(!row || !month)return notice('粘贴超出当前车型或月份范围，未修改',true);
          if(!valid(text))return notice(name(row)+' '+month+' 要货量须为非负整数，未修改',true);
          batch.push({row,month,after:Number(text)});
        }
      }
      change(batch);
      draw(true);
      gridFocus(i,j);
    };
    grid.onkeydown=e=>{
      if(e.key==='Enter'){
        e.preventDefault();
        gridFocus(Number(e.target.dataset.i)+(e.shiftKey?-1:1),e.target.dataset.j);
      }
    };
  }
  function gridFocus(i,j){
    $(`.demand-grid input[data-i="${i}"][data-j="${j}"]`)?.focus();
  }
  return {
    ready:()=>!!data, isDirty:()=>pending.size>0, count:()=>pending.size,
    names:()=>data?.rows.map(name) || [], render:draw, load, afterSave, importFiles,
    canUndo:()=>past.length>0,canRedo:()=>future.length>0,
    undo:()=>replay(past,future,'before'),redo:()=>replay(future,past,'after'),
    save:async()=>previewDemand(await api('demand/prepare',{edits:[...pending.values()]}),data.demand_revision),
    template:()=>download('demand/template',{},'要货计划-导入模板.xlsx'),
    openExport:()=>pending.size?notice('请先保存或撤销修改，再导出要货计划',true):download('demand/export',{},'要货计划.xlsx')
  };
})();
