'use strict';
(() => {
  const root = new URL('.', document.currentScript.src);
  const fields = ['盲订开始日期','配置公开日期','小订延期至','首销延期至'];
  const sets = {blind:[0,1],small:[2],launch:[3]};
  const names = {blind:'盲订时间',small:'小订延期',launch:'首销延期'};
  const labels = ['小订开始','小订结束','首销开始','首销结束'];
  const css = document.createElement('link');
  css.rel='stylesheet';
  css.href=new URL('timing.css',root);

  async function portalRequest() {
    const account = window.parent.planHubFrameAccount?.current;
    if (!account) throw Error('未取得门户账号，请从计划工作台重新打开销量预测');
    const headers = {'Sop-Frame-Identity':encodeURIComponent(JSON.stringify(account))};
    async function request(path, body) {
      if (JSON.stringify(window.parent.planHubFrameAccount?.current)!==JSON.stringify(account))
        throw Error('门户账号已变化，请重新打开日程');
      const reply = await fetch(new URL('api/'+path,root),{
        method:body?'POST':'GET',headers,body:body?JSON.stringify(body):undefined
      });
      if (!reply.headers.get('content-type')?.includes('application/json'))
        throw Error('无法连接车型配置，请检查工作台访问权限');
      const data=await reply.json().catch(()=>null);
      if(!data || typeof data!=='object')throw Error('日程响应异常，请核对最新数据（HTTP '+reply.status+'）');
      if(!reply.ok)throw Error(data.error||'日程请求失败');
      return data;
    }
    const session=await request('session');
    if(!session.canWrite)throw Error('当前账号无法发布车型日程');
    headers['X-CSRF-Token']=session.csrf;
    headers['Content-Type']='application/json';
    return request;
  }

  function compare(summary,result,changes){
    summary.replaceChildren();
    if(changes.blind && result.published[1]!==changes.blind[1]){
      const line=document.createElement('div');
      line.textContent='配置公开　'+(result.published[1]||'—')+' → '+(changes.blind[1]||'—');
      line.className='changed';
      summary.append(line);
    }
    labels.forEach((name,i)=>{
      const line=document.createElement('div');
      const changed=result.dates[i]!==result.after[i];
      line.textContent=name+'　'+(result.dates[i]||'—')+(changed?' → '+(result.after[i]||'—'):'');
      if(changed)line.className='changed';
      summary.append(line);
    });
  }
  window.campaignTiming={sets,names,compare};

  window.openCampaignTiming=async ({model,secondary='',group='blind',afterPublish})=>{
    if(document.querySelector('.campaign-timing'))return;
    if(!css.isConnected)document.head.append(css);
    const dialog=document.createElement('dialog');
    dialog.className='campaign-timing';
    dialog.setAttribute('aria-label','发布日程');
    dialog.innerHTML='<h3></h3><form hidden><select aria-label="发布项目"></select><div class="dates"></div><div class="comparison"></div></form><p role="status">正在读取日程…</p><footer><button type="button">取消</button><button type="button" hidden>核对变更</button></footer>';
    const [close,submit]=dialog.querySelectorAll('button');
    const form=dialog.querySelector('form'),select=form.querySelector('select');
    const status=dialog.querySelector('p'),summary=dialog.querySelector('.comparison');
    dialog.querySelector('h3').textContent=[model,secondary].filter(Boolean).join(' · ');
    close.onclick=()=>dialog.close();
    dialog.onclose=()=>dialog.remove();
    dialog.oncancel=e=>{if(close.disabled)e.preventDefault();};
    document.body.append(dialog);
    dialog.showModal();
    try {
      const send=await portalRequest();
      const key={model,secondary};
      const state=await send('campaign/timing',key);
      const active=state.planned[0]==='NA'?['launch']:Object.keys(sets);
      for(const id of active)select.add(new Option(names[id],id));
      if(active.length>1)select.add(new Option('三项一起发布','all'));
      select.value=active.includes(group)?group:active[0];
      let preview=false;
      const inputs=fields.map((name,i)=>{
        const label=document.createElement('label'),input=document.createElement('input');
        label.textContent=name;
        input.type='date';
        input.value=state.draft[i]||'';
        const published=document.createElement('small');
        published.textContent='已发布 '+(state.published[i]||'—');
        label.append(input,published);
        form.querySelector('.dates').append(label);
        return input;
      });
      const groups=()=>select.value==='all'?active:[select.value];
      function reset(){
        preview=false;
        submit.textContent='核对变更';
        summary.replaceChildren();
        const indexes=groups().flatMap(id=>sets[id]);
        inputs.forEach((input,i)=>{input.parentElement.hidden=!indexes.includes(i);});
        status.textContent=indexes.some(i=>state.draft[i]!==state.published[i])?'含未发布的日程草稿':'';
      }
      form.oninput=reset;
      select.onchange=reset;
      form.onsubmit=e=>e.preventDefault();
      reset();
      form.hidden=submit.hidden=false;
      submit.onclick=async()=>{
        const changes=Object.fromEntries(groups().map(id=>[id,sets[id].map(i=>inputs[i].value||null)]));
        const body={...key,revision:state.revision,changes};
        const publishing=preview;
        submit.disabled=close.disabled=form.inert=true;
        status.textContent=publishing?'正在发布…':'正在核对…';
        try{
          const result=await send(publishing?'campaign/timing-publish':'campaign/timing',body);
          if(publishing){
            form.hidden=submit.hidden=true;
            close.textContent='完成';
            status.textContent='已发布 v'+result.publishedRevision+(result.projectionError?' · 快照待同步':' · 待预测刷新');
            if(afterPublish)await afterPublish(result,changes);
            return;
          }
          if(!result.changed){status.textContent='所选日程与已发布版本一致';return;}
          compare(summary,result,changes);
          status.textContent='';
          preview=true;
          submit.textContent='确认发布';
        }catch(e){status.textContent=(form.hidden?'已发布，页面未刷新。':'')+e.message;}
        finally{submit.disabled=close.disabled=form.inert=false;}
      };
    } catch(e){status.textContent=e.message;}
  };
})();
