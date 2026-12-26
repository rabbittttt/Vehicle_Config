'use strict';
const productProfiles = (() => {
  const scopes=['benefits','events','rivals'];
  const allVehicles='鸿蒙智行';
  const isEventScope=name=>name===allVehicles || vehicleBrands.includes(name);
  let state, draft, undo = [], redo = [];
  let onDate = localDate(), allDates = false;
  let rivalSeries = '', revealSeries = '', revealEvent = '';
  function localDate() {
    const now = new Date();
    return [now.getFullYear(), String(now.getMonth()+1).padStart(2,'0'), String(now.getDate()).padStart(2,'0')].join('-');
  }
  function same(a,b) {
    if(a===b)return true;
    if(!a || !b || typeof a!=='object' || typeof b!=='object')return false;
    if(Array.isArray(a))return Array.isArray(b) && a.length===b.length && a.every((value,i)=>same(value,b[i]));
    const keys=Object.keys(a);
    return !Array.isArray(b) && keys.length===Object.keys(b).length && keys.every(key=>Object.hasOwn(b,key) && same(a[key],b[key]));
  }
  const ready = () => Boolean(state);
  const dirty = () => ready() && !same(draft,state.draft);
  const pending = () => ready() && !same(draft,state.published);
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
  const modelKey = name => name.replace(/\s+/g,'').toLowerCase();
  // Suggestions only. The real schedule spelling survives confirmation and export.
  function matchParts(name) {
    const normalized=modelKey(name.normalize('NFKC'));
    const brand=vehicleBrands.find(b=>normalized.startsWith(b)) || '';
    const year=normalized.match(/((?:19|20)\d{2})年?款/)?.[1] || '';
    const parts=normalized.replace(/(?:19|20)\d{2}年?款/,'').split(/[&/、]/)
      .map(part=>part.startsWith(brand)?part.slice(brand.length):part).filter(Boolean).sort();
    const codes=parts.flatMap(part=>part.match(/[a-z]+\d+[a-z]*|^rx$/g) || []);
    return {brand,year,parts:parts.join('&'),codes};
  }
  function matchScore(source, target) {
    if (source.brand!==target.brand || source.year && target.year && source.year!==target.year) return 0;
    const sameYear=source.year===target.year;
    if (source.parts && source.parts===target.parts) return sameYear ? 4 : 2;
    if (!source.codes.some(code=>target.codes.includes(code))) return 0;
    if (source.codes.join('&')===target.codes.join('&')) return sameYear ? 3 : 2;
    return 1;
  }
  const targetNames=value=>Array.isArray(value)?value:value?[value]:[];
  // Older one-page drafts can still have a generation in the combined version text.
  // Only use the recovered headings for review until the operator confirms a match.
  const recovered=row=>row.baseModel ? null : state?.benefitScopes?.[row.id];
  const sourceOf=row=>recovered(row)?.model || row.sourceModel || state?.benefitOrigins?.[row.id] || row.model;
  const headerOf=row=>row.headerKey || state?.benefitHeaders?.[row.id];
  const labelOf=key=>JSON.parse(key).filter(Boolean).join(' · ');
  const versionKey=text=>modelKey(text.normalize('NFKC')).replace(/(max|pro)plus/g,'$1+');
  function powerOf(text) {
    const key=versionKey(text);
    if (/增程|erev|reev/.test(key)) return '增程';
    if (/纯电|bev/.test(key)) return '纯电';
    return '';
  }
  function powerYear(text) {
    const hint=versionKey(text).match(/(?:增程|纯电)(?:版|款)?[-·/（(]?(?:20)?(2\d|3\d)(?!\d)/);
    return hint ? '20'+hint[1] : '';
  }
  function versionDecision(data,model,raw) {
    const choices=data.benefitVersionMatches?.[model];
    return choices && Object.hasOwn(choices,raw) ? choices[raw] : undefined;
  }
  function suggestVersions(raw, names) {
    const parts=[...new Set(raw.normalize('NFKC').split(/[·/、,;|&\n]+/).map(versionKey).filter(Boolean))];
    const radar=parts.find(p=>/^d\d+[a-z]+$/.test(p));
    const trims=parts.filter(p=>p!==radar);
    const power=powerOf(raw);
    const candidates=names.map(name=>{
      const key=versionKey(name);
      const sensor=key.match(/d\d+[a-z](?!\d)/)?.[0];
      const tokens=key.replace(sensor || '','').match(/[a-z]+\d*\+?/g) || [];
      return {name,key,sensor,tokens,power:powerOf(key)};
    }).filter(c=>(!radar || !c.sensor || c.sensor===radar) && (!power || !c.power || power===c.power));
    const recommended=new Set(), related=new Set();
    let complete=true;
    for (const part of (trims.length?trims:[radar])) {
      const found=candidates.filter(c=>c.key===part || (part===radar ? c.sensor===radar :
        c.tokens.includes(part) || c.key.replace(c.sensor || '','')===part || (powerOf(part) && powerOf(part)===c.power)));
      found.forEach(c=>related.add(c.name));
      const scoped=radar ? found.filter(c=>c.sensor===radar) : [];
      const best=scoped.length ? scoped : found;
      if (best.length===1) recommended.add(best[0].name);
      else complete=false;
    }
    return {related, suggested:complete ? [...recommended] : []};
  }
  function collectMatches(data) {
    const groups=new Map();
    for (const row of data.benefits) {
      const source=sourceOf(row), key=headerOf(row);
      const id=key || source;
      if (!groups.has(id)) {
        const scope=recovered(row);
        const raw=key ? (scope?.version ?? row.sourceVersion ?? (typeof row.version==='string'?row.version:'')) : '';
        const [base,radar,trim]=key?JSON.parse(key):[source,'',''];
        const hint=radar+' · '+trim;
        const saved=key && data.benefitMatches?.[key];
        const prev=targetNames(data.benefitModelMatches?.[source]);
        groups.set(id,{id,key,source,base,radar,trim,raw,saved,prev,scope,
          year:powerYear(hint),power:powerOf(hint),ids:new Set()});
      }
      groups.get(id).ids.add(row.sourceId || row.id);
    }
    return [...groups.values()];
  }
  function modelChoices(group,targets,canonical,versions) {
    const {source,base,year,power,raw,saved,prev}=group;
    const refined=base!==source, combined=matchParts(source);
    const headings=refined && (!combined.brand || source.includes(' / '+combined.brand)) ? source.split(' / ') : [source];
    const parts=headings.map(heading=>matchParts(campaignEditor.displayName(heading)));
    for (const item of parts) item.year ||= year || matchParts(base).year;
    const ranked=targets.map(({name,parts:target})=>{
      let score=Math.max(...parts.map(item=>{
        const value=matchScore(item,target);
        if (value===4 && parts.some(other=>other.year===item.year && other.parts!==item.parts &&
            item.parts.startsWith(other.parts))) return 4.5;
        if (refined && value===3 && name!==canonical(base) && target.parts!==target.codes.join('&') &&
            item.parts.startsWith(target.parts)) return 3.5;
        return value;
      }));
      if (score && group.key) {
        const kind=powerOf(name);
        if (power && kind && kind!==power) score=0;
        else {
          const available=versions(name);
          if (power && (kind===power || available.some(v=>powerOf(v)===power))) score+=0.4;
          if (raw && (available.includes(raw) || suggestVersions(raw,available).suggested.length)) score+=0.2;
        }
      }
      return {name,score};
    }).sort((a,b)=>b.score-a.score);
    const best=ranked[0];
    const suggested=best?.score>=(refined && !year ? 3.5 : 3) && best.score!==ranked[1]?.score ? best.name : '';
    const previous=saved ? Object.keys(saved) : year || group.scope ? [] : prev;
    const selected=previous.map(canonical).filter(Boolean);
    if (!previous.length) {
      const proposed=(year && suggested) || canonical(source) || suggested;
      if (proposed) selected.push(proposed);
    }
    return {ranked,selected:new Set(selected)};
  }
  async function prepareMatches(data,includeAll=false) {
    const groups=collectMatches(data);
    const needsCatalog=groups.some(g=>g.key && (g.raw || g.saved || includeAll));
    const {catalog={},error}=needsCatalog ? await api('profiles/benefit-version-catalog') : {};
    const versions=name=>{
      const key=modelKey(campaignEditor.displayName(name));
      return Object.hasOwn(catalog,key) ? catalog[key] : [];
    };
    const known=campaignEditor.modelNames();
    const exact=new Set(known.map(name=>modelKey(campaignEditor.displayName(name))));
    const pending=includeAll ? groups : groups.filter(g=>{
      const {source,base,saved,prev,year,scope,raw,key}=g;
      if (!saved && (scope || year || (key && prev.length) || base!==source)) return true;
      return (saved?Object.keys(saved):prev.length?prev:[source]).some(name=>{
        const kept=name===source && (saved || prev.includes(name));
        if (!kept && !exact.has(modelKey(campaignEditor.displayName(name)))) return true;
        if (!key) return false;
        const available=versions(name);
        const choice=saved?saved[name]:versionDecision(data,name,raw);
        if (choice===undefined) return raw && !available.includes(raw);
        return choice!==raw && available.length && targetNames(choice).some(v=>!available.includes(v));
      });
    });
    return {pending,known,versions,error};
  }
  function applyMatches(data,updates) {
    const byId=new Map(), matches=new Map(Object.entries(data.benefitModelMatches || {}));
    const joint={...data.benefitMatches};
    for (const {group,choices} of updates) {
      const names=Object.keys(choices);
      if (group.key) joint[group.key]=choices;
      else matches.set(group.source,names.length===1?names[0]:names);
      for (const id of group.ids) byId.set(id,{group,choices});
    }
    const grouped=new Map();
    for (const row of data.benefits) {
      const id=row.sourceId || row.id;
      if (!grouped.has(id)) grouped.set(id,[]);
      grouped.get(id).push(row);
    }
    const benefits=[];
    for (const [sourceId,rows] of grouped) {
      const update=byId.get(sourceId);
      if (!update) {benefits.push(...rows);continue;}
      const {group,choices}=update, first=rows[0], names=Object.keys(choices);
      const prior=new Map(rows.map(r=>[r.model,r]));
      for (const [i,name] of names.entries()) {
        const existing=prior.get(name);
        const id=existing?.id || (i===0 && !names.some(n=>prior.has(n)) ? first.id : newId());
        const copy={...(existing || first),id,model:name,sourceId,sourceModel:group.source};
        if (group.key) {
          copy.headerKey=group.key;
          if (group.scope) copy.baseModel=group.base;
          const previous=group.saved?.[name] ?? versionDecision(data,name,group.raw);
          // Preserve a period-specific manual exception to a previous match.
          const custom=existing && previous!==undefined && !same(existing.version,previous) && !group.scope;
          if (!custom) copy.version=choices[name];
          copy.sourceVersion=group.raw;
        }
        benefits.push(copy);
      }
    }
    if (benefits.length>10000) throw Error('匹配后的购车权益超过 10000 条');
    const next={...data,benefits};
    if (matches.size) next.benefitModelMatches=Object.fromEntries(matches);
    if (Object.keys(joint).length) next.benefitMatches=joint;
    return next;
  }
  function showMatches({pending,known,versions,error},data,apply) {
    if (!pending.length) return false;
    const names=new Map();
    for (const raw of known) {
      const name=campaignEditor.displayName(raw);
      if (!names.has(modelKey(name))) names.set(modelKey(name),name);
    }
    const canonical=name=>names.get(modelKey(campaignEditor.displayName(name)));
    const targets=[...names.values()].map(name=>({name,parts:matchParts(name)}));
    const check=(field,value,label,checked,exclusive=false)=>`<label><input type="checkbox" name="${field}" value="${esc(value)}" ${exclusive?'data-exclusive':''} ${checked?'checked':''}>${esc(label)}</label>`;
    const more=(title,items)=>items.length?`<details><summary>${title}（${items.length}）</summary>${items.join('')}</details>`:'';
    function versionFields(g,i,name) {
      const raw=g.raw, known=versions(name);
      const choice=g.saved?.[name] ?? versionDecision(data,name,raw);
      const previous=targetNames(choice);
      const kept=choice===raw;
      const obsolete=kept || !known.length ? [] : previous.filter(v=>!known.includes(v));
      const {related,suggested}=raw?suggestVersions(raw,known):{related:new Set(),suggested:[]};
      const selected=new Set(choice!==undefined ? previous : known.includes(raw)?[raw]:suggested);
      const primary=[], others=[], field='version-'+i+'-'+namesIndex(name);
      if (raw && !known.includes(raw)) primary.push(check(field,raw,'保留原条件 · '+raw,kept || (choice===undefined && !selected.size),true));
      primary.push(check(field,'','全部版本',choice==='' || (!raw && choice===undefined),true));
      for (const v of known.length?known:previous) {
        if (v===raw && !known.includes(raw)) continue;
        (selected.has(v) || related.has(v) || (!related.size && known.length<=6) ? primary : others)
          .push(check(field,v,v,selected.has(v)));
      }
      return `<fieldset aria-label="${esc(name+' '+raw)}" data-target="${esc(name)}"><legend>${esc(name)} · 适用版本</legend>
        ${obsolete.length?`<small class="error">清单已移除 · ${esc(obsolete.join('、'))}</small>`:''}
        ${primary.join('')}${more('其他版本',others)}</fieldset>`;
    }
    const indices=new Map();
    function namesIndex(name) {
      if (!indices.has(name)) indices.set(name,indices.size);
      return indices.get(name);
    }
    const blocks=pending.map((g,i)=>{
      const {source,key,base,radar,trim}=g;
      const {ranked,selected}=modelChoices(g,targets,canonical,versions);
      const primary=[], others=[], field='match-'+i;
      if (!canonical(source)) primary.push(check(field,'','保留原名',!selected.size,true));
      for (const {name,score} of ranked) {
        (selected.has(name) || score || name===canonical(base)?primary:others)
          .push(check(field,name,name,selected.has(name)));
      }
      const initial=selected.size?[...selected]:[source];
      const labels=key ? `<dl><dt>主激光雷达</dt><dd>${esc(radar || '—')}</dd><dt>版本</dt><dd>${esc(trim || '—')}</dd></dl>`:'';
      return `<div class="benefit-match-row ${key?'joint-match':''}" data-match-index="${i}">
        <div class="match-source"><span class="muted">${key?'代际名':'权益原名'} · ${g.count ?? g.ids.size} 条</span>
          <strong>${esc(base)}</strong>${labels}</div>
        <fieldset class="generation" aria-label="${esc(source+' 对应代际')}"><legend>适用代际 · 可多选</legend>
          ${primary.join('')}${more('其他代际',others)}</fieldset>
        ${key?`<div class="match-versions">${initial.map(name=>versionFields(g,i,name)).join('')}</div>`:''}</div>`;
    });
    modal('确认购车权益匹配',`<form class="benefit-matches">${blocks.join('')}</form>`,async values=>{
      const updates=[];
      for (const [i,group] of pending.entries()) {
        const {source,prev,key,saved}=group;
        const picked=values.getAll('match-'+i).map(n=>n || source);
        if (!picked.length) throw Error('请确认「'+(key?labelOf(key):source)+'」的适用代际');
        const previous=saved?Object.keys(saved):prev;
        const ordered=[...previous.filter(t=>picked.includes(t)),...picked.filter(t=>!previous.includes(t))];
        if (!key && (same(ordered,previous) || (!previous.length && ordered.length===1 && ordered[0]===canonical(source)))) continue;
        const choices=Object.fromEntries(ordered.map(name=>{
          if (!key) return [name,''];
          const versions=values.getAll('version-'+i+'-'+namesIndex(name));
          if (!versions.length) throw Error('请确认「'+labelOf(key)+' → '+name+'」的适用版本');
          const prior=targetNames(saved?.[name]);
          if (prior.length===versions.length && prior.every(v=>versions.includes(v))) return [name,saved[name]];
          return [name,versions.length===1?versions[0]:versions];
        }));
        if (!saved || !same(choices,saved) || group.scope) updates.push({group,choices});
      }
      if (!updates.length) return;
      const next=applyMatches(data,updates);
      if (apply) return apply(next);
      if (view==='benefits' && updates.some(u=>u.group.source===model)) model='';
      replace(next);
    },'确认匹配');
    if (error) $('#dialog-error').textContent=error;
    const cache=new Map();
    $('#dialog-body form').onchange=e=>{
      const box=e.target;
      if (box.type!=='checkbox') return;
      const field=box.closest('fieldset');
      if (box.checked) for (const other of field.querySelectorAll('input')) {
        if (other!==box && (box.hasAttribute('data-exclusive') || other.hasAttribute('data-exclusive'))) other.checked=false;
      }
      if (!field.classList.contains('generation')) return;
      const row=field.closest('.benefit-match-row'), i=Number(row.dataset.matchIndex), group=pending[i];
      if (!group.key) return;
      const container=row.querySelector('.match-versions');
      for (const panel of container.children) cache.set(i+'-'+panel.dataset.target,panel);
      container.replaceChildren();
      for (const input of field.querySelectorAll(':checked')) {
        const name=input.value || group.source, panel=cache.get(i+'-'+name);
        if (panel) container.append(panel);
        else container.insertAdjacentHTML('beforeend',versionFields(group,i,name));
      }
    };
    return true;
  }
  async function reviewBenefits(includeAll=false) {
    if (readonly || !draft || !campaignEditor.ready()) return false;
    return showMatches(await prepareMatches(draft,includeAll),draft);
  }
  // A regular profile workbook can introduce models before its preview has any benefits.
  function reviewBenefitModels({data,known,missing,apply}) {
    const pending=[...missing].map(([source,count])=>({source,base:source,prev:targetNames(data.benefitModelMatches?.[source]),
      ids:new Set(data.benefits.filter(r=>!headerOf(r) && sourceOf(r)===source).map(r=>r.sourceId || r.id)), count}));
    return showMatches({pending,known,versions:()=>[]},data,apply);
  }
  function benefitModelNames(known,data=draft,display=campaignEditor.displayName) {
    const names=new Map();
    for (const raw of [...known,...(data?.benefits || []).map(row=>row.model)]) {
      const name=display(raw), key=modelKey(name);
      if (!names.has(key)) names.set(key,name);
    }
    return [...names.values()];
  }
  function namesFor(scope,data=draft,known=campaignEditor.modelNames(),display=campaignEditor.displayName) {
    let names=known.map(display);
    if (scope==='rivals') {
      names=[...names,...(data?.rivalSeries || []),...(data?.rivals || []).flatMap(r=>r.models)].flatMap(seriesMembers);
    } else if (scope==='events') {
      const unique=new Map();
      for (const name of [...names,...(data?.events || []).flatMap(r=>eventModels(r,display))]) {
        if (!isEventScope(name) && !unique.has(modelKey(name))) unique.set(modelKey(name),name);
      }
      names=[...unique.values()];
    } else names=benefitModelNames(known,data,display);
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
  function filterNames(known,data=draft,display=campaignEditor.displayName) {
    const names=[...new Set(known.map(display))];
    const represented=new Set(names.flatMap(seriesMembers));
    return names.concat(namesFor('rivals',data,known,display).filter(series=>!represented.has(series)));
  }
  function accept(next) {
    state=next; draft=next.draft; undo=[]; redo=[];
    if (isProfileView()) renderKeepingScroll(); else flags();
  }
  async function load() { accept(await api('profiles/state')); }
  async function refreshBenefits() {
    if (dirty()) return;
    const latest=await api('profiles/state');
    if (!state || latest.revision!==state.revision) accept(latest);
  }
  function change(key, rows) {
    replace({...draft,[key]:rows});
  }
  function replace(next,group) {
    if (same(next,draft)) return;
    undo.push({data:draft,group:group ?? scheduleExcel.nextStep()}); if (undo.length>30) undo.shift();
    redo=[]; draft=next; renderKeepingScroll();
  }
  function stepLocal(back) {
    const from=back?undo:redo, to=back?redo:undo;
    if (!from.length) return;
    const entry=from.pop();
    to.push({data:draft,group:entry.group}); draft=entry.data; renderKeepingScroll();
  }
  async function save(resolutions={}) {
    const owner=($('#dialog[open] #write-owner') || $('#owner')).value.trim();
    try {
      accept(await writeApi('profiles/save',{data:draft,revision:state.revision,resolutions}));
    } catch(error) {
      if (error.status!==409 || !error.details?.conflicts?.length) throw error;
      campaignEditor.chooseConflicts(error.details.conflicts,resolutions,owner,save);
      return false;
    }
  }
  function conflictText(item,value) {
    if (item.field==='整条记录') {
      if (!value) return '（无此记录）';
      if (item.profileTable==='events' || item.profileTable==='benefits') return recordLabel(item.profileTable,value);
      return [value.name,value.version,value.price,...value.models].filter(Boolean).join(' · ');
    }
    if (item.field==='有效期') return value[0]+' 至 '+(value[1] || '长期');
    if (Array.isArray(value)) return value.join('、') || '（空）';
    if (item.field==='适用版本' && !value) return '全部版本';
    return value || '（空）';
  }
  const benefitFields = ['benefits','benefitModelMatches','benefitVersionMatches','benefitMatches'];
  const sameBenefits = (a,b) => benefitFields.every(key=>same(a[key],b[key]));
  async function deferredBenefits() {
    if (sameBenefits(draft,state.published)) return null;
    let review;
    try {
      review=await prepareMatches(draft);
    } catch (error) {
      return {reason:'版本清单读取失败',open:()=>{throw error;}};
    }
    return review.pending.length ? {reason:'匹配待确认',open:apply=>showMatches(review,draft,apply)} : null;
  }
  async function publishOtherProfiles() {
    const data={rivals:draft.rivals,rivalSeries:draft.rivalSeries || [],events:draft.events || []};
    const local=draft, unsaved=!sameBenefits(draft,state.draft);
    const next=await writeApi('profiles/publish',{withoutBenefits:true,data,revision:state.revision});
    accept(next);
    // Unconfirmed edits belong to the current editor until the user saves them.
    if (unsaved) {
      const edited={...next.draft};
      for (const key of benefitFields) {
        if (Object.hasOwn(local,key)) edited[key]=local[key];
        else delete edited[key];
      }
      replace(edited,view==='schedule'?scheduleExcel.nextStep(true):undefined);
    }
  }
  async function preparePublish(scheduleReview) {
    const latest=await api('profiles/state');
    if (latest.revision!==state.revision) {
      if (dirty() && !same(draft,latest.draft)) throw Error('车型资料已被其他人修改，请重新载入草稿后核对');
      accept(latest);
    }
    if (!pending()) return null;
    if (!canClearBenefits && !draft.benefits.length && (state.draft.benefits.length || state.published.benefits.length)) {
      throw Error('仅工作台管理员可发布清空购车权益的变更');
    }
    // Fetch each group's draft in parallel, then match against the refreshed schedule.
    await scheduleReview;
    const deferred=await deferredBenefits();
    const changes=[];
    if (!deferred) addMatchChanges(changes);
    const beforeSeries=new Set(state.published.rivalSeries || []);
    const afterSeries=new Set(draft.rivalSeries || []);
    for (const name of afterSeries) if (!beforeSeries.has(name)) changes.push('新增车系 · '+name);
    for (const name of beforeSeries) if (!afterSeries.has(name)) changes.push('移除车系 · '+name);
    for(const key of scopes) {
      if (deferred && key==='benefits') continue;
      const before=new Map((state.published[key] || []).map(r=>[r.id,r]));
      for(const row of draft[key] || []) {
        const previous=before.get(row.id); before.delete(row.id);
        if (!same(previous,row)) changes.push((previous?'修改':'新增')+' · '+viewLabels[key]+' · '+recordLabel(key,row));
      }
      for(const row of before.values()) changes.push('移除 · '+viewLabels[key]+' · '+recordLabel(key,row));
    }
    const html='<ul>'+changes.map(c=>'<li>'+esc(c)+'</li>').join('')+'</ul>';
    if (deferred) return {deferred,html,title:'营销事件、竞品车型',publish:changes.length?publishOtherProfiles:null};
    return {html,publish:async()=>{
      accept(await writeApi('profiles/publish',{data:draft,revision:state.revision}));
    }};
  }
  function addMatchChanges(changes) {
    const before=state.published.benefitMatches || {}, after=draft.benefitMatches || {};
    for (const key of new Set([...Object.keys(before),...Object.keys(after)])) {
      if (same(before[key],after[key])) continue;
      const targets=Object.entries(after[key] || {}).map(([name,v])=>name+' · '+(targetNames(v).join('、') || '全部版本'));
      changes.push('购车权益 · 权益匹配 · '+labelOf(key)+' → '+(targets.join('，') || '移除'));
    }
    for (const source of Object.keys(state.published.benefitModelMatches || {})) {
      if (!Object.hasOwn(draft.benefitModelMatches || {},source)) changes.push('移除 · 购车权益 · 车型匹配 · '+source);
    }
    for (const [name,choices] of Object.entries(state.published.benefitVersionMatches || {})) {
      for (const source of Object.keys(choices)) {
        if (!Object.hasOwn(draft.benefitVersionMatches?.[name] || {},source)) {
          changes.push('移除 · 购车权益 · 版本匹配 · '+name+' · '+source);
        }
      }
    }
    for (const [source,target] of Object.entries(draft.benefitModelMatches || {})) {
      if (!same(state.published.benefitModelMatches?.[source],target)) {
        changes.push('购车权益 · 车型匹配 · '+source+' → '+(source===target?'保留原名':targetNames(target).join('、')));
      }
    }
    for (const [name,choices] of Object.entries(draft.benefitVersionMatches || {})) {
      for (const [source,target] of Object.entries(choices)) {
        if (!same(state.published.benefitVersionMatches?.[name]?.[source],target)) {
          changes.push('购车权益 · 版本匹配 · '+name+' · '+source+' → '+(source===target?'保留原名':targetNames(target).join('、')));
        }
      }
    }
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
  function benefitRange(first,last=first) {
    return first.start+' 至 '+(last.end || '长期');
  }
  function recordLabel(key,row) {
    if (key==='events') return [row.time,row.name,eventModels(row).join('、')].join(' · ');
    return key==='benefits' ? [campaignEditor.displayName(row.model),versionLabel(row),benefitRange(row),row.category,row.item,benefitText(row)].filter(Boolean).join(' · ') : row.name;
  }
  function benefitGroups(data=draft,known=campaignEditor.modelNames(),display=campaignEditor.displayName) {
    const groups=new Map(namesFor('benefits',data,known,display).map(name=>[name,[]]));
    const byKey=new Map([...groups].map(([name,records])=>[modelKey(name),records]));
    for (const row of data.benefits) byKey.get(modelKey(display(row.model))).push(row);
    const rank=new Map(state.benefitCategories.map((category,index)=>[category,index]));
    for (const records of groups.values()) {
      records.sort((a,b)=>(rank.get(a.category) ?? rank.size)-(rank.get(b.category) ?? rank.size));
    }
    return groups;
  }
  // Join dates only in the grid. Every period retains its own ID for edits and export.
  function benefitPeriods(records) {
    const latest=new Map(), runs=new Map();
    for (const row of [...records].sort((a,b)=>a.start.localeCompare(b.start))) {
      const key=JSON.stringify([row.category || '',row.item || '',benefitText(row),versionsOf(row).slice().sort()]);
      const prior=latest.get(key);
      // Date-only ISO strings parse as UTC, including at year and leap-day boundaries.
      const adjacent=prior?.end && Date.parse(row.start)-Date.parse(prior.end)===86400000;
      const run=adjacent?runs.get(prior):[];
      run.push(row);
      runs.set(row,run);
      latest.set(key,row);
    }
    // Preserve category and item order even when the newest period was imported first.
    return [...new Set(records.map(row=>runs.get(row)))];
  }
  function benefitActions(row) {
    const last=!canClearBenefits && state.draft.benefits.length && draft.benefits.length===1;
    return `<span class="benefit-record-actions"><button class="link" data-profile-action="edit" data-id="${esc(row.id)}">编辑</button>
      <button class="link danger" data-profile-action="remove" data-id="${esc(row.id)}" ${last?'disabled title="仅工作台管理员可清空购车权益"':''}>移除</button></span>`;
  }
  function showBenefitPeriods(periods) {
    const first=periods[0];
    const summary=[campaignEditor.displayName(first.model),versionLabel(first),first.category,first.item].filter(Boolean).join(' · ');
    const rows=periods.map(row=>{
      const current=!allDates && row.start<=onDate && (!row.end || onDate<=row.end);
      return `<li${current?' aria-current="date"':''}><span>${esc(benefitRange(row))}</span>
        ${readonly?'':benefitActions(row)}</li>`;
    }).join('');
    modal('权益明细 · '+periods.length+' 期',`<div class="benefit-periods"><div class="muted">${esc(summary)}</div>
      <p>${esc(benefitText(first))}</p><ul>${rows}</ul></div>`);
    $('#cancel').textContent='关闭';
  }
  async function editBenefit(modelName,row) {
    const source=await api('profiles/benefit-versions?model='+encodeURIComponent(modelName));
    const selected=versionsOf(row);
    const versions=new Set([...source.versions,...selected]);
    const options=[...versions].map(v=>`<label><input type="checkbox" name="version" value="${esc(v)}" ${selected.includes(v)?'checked':''}>${esc(v)}</label>`).join('');
    const html=`<form class="form campaign-form"><label>适用车型<output>${esc(campaignEditor.displayName(modelName))}</output></label>
      <label><span id="benefit-category-label">权益分类</span><select name="category" aria-labelledby="benefit-category-label">${option('','未分类',row?.category || '')}${state.benefitCategories.map(c=>option(c,c,row?.category)).join('')}</select></label>
      <label class="wide">权益项目<input name="item" maxlength="256" value="${esc(row?.item || '')}"></label>
      <fieldset class="wide benefit-versions"><legend>适用版本</legend><div>
      <label><input type="checkbox" name="allVersions" ${selected.length?'':'checked'}>全部版本</label>${options}</div></fieldset>
      <label class="wide">权益内容<textarea name="details" maxlength="4000" required>${esc(row?benefitText(row):'')}</textarea></label>
      <label>生效日期<input name="start" type="date" value="${esc(row?.start || (allDates?localDate():onDate))}" required></label>
      <label>结束日期<input name="end" type="date" value="${esc(row?.end || '')}"></label></form>`;
    modal(row?'编辑购车权益':'新增购车权益',html,values=>{
      const details=cleanText(values.get('details')).trim(), start=values.get('start'), end=values.get('end');
      if (!details) throw Error('请填写权益内容');
      if (end && end<start) throw Error('结束日期不能早于生效日期');
      const picked=values.getAll('version');
      const unchanged=picked.length===selected.length && picked.every(v=>selected.includes(v));
      const version=unchanged && row ? row.version : picked.length>1 ? picked : (picked[0] || '');
      const next={...(row || {id:newId(),model:modelName}),
        version,start,end,
        details:row && !row.details && details===row.name ? '' : details};
      const category=values.get('category');
      if (category || row?.category) next.category=category;
      const item=cleanText(values.get('item')).trim();
      if (item || row?.item) next.item=item;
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
  function rivalIndex(data=draft) {
    const byModel=new Map();
    for(const r of data.rivals) for(const m of r.models) {
      if (!byModel.has(m)) byModel.set(m,new Map());
      byModel.get(m).set(r.name.toLowerCase(),r.name);
    }
    return byModel;
  }
  function competitorNames(text) {
    return cleanText(text).split(/[、,，;；]+/).map(n=>n.trim()).filter(Boolean);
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
  function modelTiles(names) {
    return names.map(name=>`<span class="rival-tile">${esc(name)}</span>`).join('');
  }
  function removeScheduledModel(name,group) {
    const remaining=new Set([...campaignEditor.modelNames().flatMap(seriesMembers),...(draft.rivalSeries || [])]);
    const removed=new Set(seriesMembers(name).filter(series=>!remaining.has(series)));
    const next={...draft,benefits:draft.benefits.filter(row=>campaignEditor.displayName(row.model)!==name),
      rivals:draft.rivals.flatMap(row=>{
        if (!row.models.some(m=>removed.has(m))) return [row];
        const models=row.models.filter(m=>!removed.has(m));
        return models.length?[{...row,models}]:[];
      })};
    replace(next,group);
  }
  function renameScheduledModel(oldName,newName,group) {
    if (!oldName || !newName || oldName===newName) return;
    const oldDisplay=campaignEditor.displayName(oldName);
    const newDisplay=campaignEditor.displayName(newName);
    const remainingModels=new Set(campaignEditor.modelNames().flatMap(n=>[n,campaignEditor.displayName(n)]));
    if (remainingModels.has(oldName) || remainingModels.has(oldDisplay)) return;
    const remainingSeries=new Set(campaignEditor.modelNames().flatMap(seriesMembers));
    const oldSeries=seriesMembers(oldName);
    const newSeries=seriesMembers(newName);
    const replaceSeries=oldSeries.length===1 && newSeries.length===1 && oldSeries[0]!==newSeries[0] && !remainingSeries.has(oldSeries[0]);
    const remapList=(items)=>{
      const out=[];
      const seen=new Set();
      let changed=false;
      for (const item of items || []) {
        let nextItem=item;
        if (item===oldName || item===oldDisplay) nextItem=newName;
        else if (replaceSeries && item===oldSeries[0]) nextItem=newSeries[0];
        if (nextItem!==item) changed=true;
        if (!seen.has(nextItem)) { out.push(nextItem); seen.add(nextItem); }
        else changed=true;
      }
      return {items:out,changed};
    };
    let touched=false;
    const benefits=draft.benefits.map(row=>{
      const hitModel=row.model===oldName || row.model===oldDisplay || campaignEditor.displayName(row.model)===oldDisplay;
      const hitBase=row.baseModel===oldName || row.baseModel===oldDisplay;
      if (!hitModel && !hitBase) return row;
      touched=true;
      return {
        ...row,
        ...(hitModel?{model:newName}:{}),
        ...(hitBase?{baseModel:newName}:{}),
      };
    });
    const events=(draft.events || []).map(row=>{
      const mapped=remapList(row.models);
      if (!mapped.changed) return row;
      touched=true;
      return {...row,models:mapped.items};
    });
    const rivals=draft.rivals.map(row=>{
      if (!replaceSeries || !row.models.includes(oldSeries[0])) return row;
      const mapped=remapList(row.models);
      if (!mapped.changed) return row;
      touched=true;
      return {...row,models:mapped.items};
    });
    const next={...draft,benefits,events,rivals};
    if (replaceSeries && Array.isArray(draft.rivalSeries) && draft.rivalSeries.includes(oldSeries[0])) {
      const mapped=remapList(draft.rivalSeries);
      if (mapped.changed) {
        next.rivalSeries=mapped.items;
        touched=true;
      }
    }
    if (touched) replace(next,group);
  }
  function addRivalSeries() {
    modal('新增车系',`<form class="form">
      <label class="wide">车系<input name="series" required maxlength="256" placeholder="问界 M9"></label>
      <label class="wide">竞品车型<input name="competitors" placeholder="竞品甲、竞品乙"></label>
      <button type="submit" hidden>添加</button></form>`,values=>{
      const raw=cleanText(values.get('series')).trim();
      const members=seriesMembers(raw);
      if (!raw) throw Error('请填写车系');
      if (members.length!==1 || /[\x00-\x1f\x7f、]/.test(raw)) throw Error('请一次填写一个车系');
      const [name]=members;
      if (name.length>256) throw Error('车系名称不能超过 256 字');
      if (namesFor('rivals').some(m=>m.toLowerCase()===name.toLowerCase())) throw Error('车系「'+name+'」已存在');
      const rivals=competitorNames(values.get('competitors'));
      if (rivals.some(n=>n.length>256)) throw Error('竞品名称不能超过 256 个字符');
      const next={...draft,rivalSeries:[...(draft.rivalSeries || []),name],
        rivals:linkedRows(draft.rivals,name,rivals,new Map())};
      if (next.rivalSeries.length>10000 || next.rivals.length>10000) throw Error('车系或竞品记录不能超过 10000 条');
      if (!matchesBrand(name)) brand='';
      model=''; year='';
      const query=searchValue().toLowerCase();
      if (![name,...rivals].some(n=>n.toLowerCase().includes(query))) {
        queries[searchScope()]=''; $('#search').value='';
      }
      if (rivalSeries) rivalSeries=name;
      revealSeries=name;
      replace(next);
      notice('已添加「'+name+'」');
    },'添加');
    $('#dialog-body form').onsubmit=e=>{e.preventDefault();$('#confirm').click();};
  }
  function removeRivalSeries(name) {
    const linked=draft.rivals.filter(r=>r.models.includes(name));
    modal('移除「'+name+'」？',linked.length?'同时移除这个车系的竞品关联。':'',()=>{
      const remaining=(draft.rivalSeries || []).filter(series=>series!==name);
      const next={...draft,rivalSeries:remaining,rivals:linkedRows(draft.rivals,name,[],new Map())};
      if (!remaining.length && !state.draft.rivalSeries?.length) delete next.rivalSeries;
      replace(next);
    },'移除',{danger:true});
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
      (readonly?'':'<button id="new-rival-series">新增车系</button>');
    $('#rival-series').onchange=e=>{rivalSeries=e.target.value;page=1;render();};
    if ($('#new-rival-series')) $('#new-rival-series').onclick=addRivalSeries;
    const rows=families.filter(name=>!rivalSeries || name===rivalSeries)
      .map(m=>[m,[...(index.get(m)?.values() || [])]])
      .filter(([m,names])=>[m,...names].some(n=>n.toLowerCase().includes(query)));
    if (!rows.length) {
      const filtered=Boolean(query || brand || model || year || rivalSeries);
      $('#content').innerHTML=`<div class="empty"><strong>暂无符合条件的车系</strong>${filtered?'<button type="button" data-clear>重置筛选</button>':''}</div>`;
      return;
    }
    if (revealSeries) {
      const name=revealSeries;
      revealSeries='';
      const index=rows.findIndex(([series])=>series===name);
      if (index>=0) {
        page=Math.floor(index/pageSize)+1;
        requestAnimationFrame(()=>$('#content [data-rival-model="'+CSS.escape(name)+'"]')?.focus());
      }
    }
    const [start,end]=paginator(rows.length);
    $('#count').textContent=rows.length+' 个车系';
    const removable=new Set(draft.rivalSeries || []);
    for (const series of campaignEditor.modelNames().map(campaignEditor.displayName).flatMap(seriesMembers)) removable.delete(series);
    const body=rows.slice(start,end).map(([m,names])=>{
      const tiles=`<div class="rival-tiles"${readonly?'':' aria-hidden="true"'}>${modelTiles(names)}</div>`;
      const cell=readonly?tiles:`<div class="rival-cell">${tiles}<input type="text" data-rival-model="${esc(m)}" aria-label="${esc(m)}的竞品车型" placeholder="顿号或逗号分隔，如：竞品甲、竞品乙" value="${esc(names.join('、'))}"></div>`;
      const remove=!readonly && removable.has(m)?`<button class="link danger" data-profile-action="remove-series" data-model="${esc(m)}" aria-label="移除${esc(m)}">移除</button>`:'';
      return `<tr><th scope="row">${esc(m)}</th><td>${remove?`<div class="manual-rival-row">${cell}${remove}</div>`:cell}</td></tr>`;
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
        field.previousElementSibling.innerHTML=modelTiles(names);
      };
      field.oninput=()=>{
        if (readonly || busy) return;
        base ||= draft;
        const names=competitorNames(field.value);
        const rows=linkedRows(base.rivals,field.dataset.rivalModel,names,ids);
        if (same(rows,draft.rivals)) return;
        if (draft===base) {
          undo.push({data:base,group:scheduleExcel.nextStep()}); if (undo.length>30) undo.shift();
          redo=[];
        }
        if (same(rows,base.rivals)) { undo.pop(); draft=base; }
        else draft={...base,rivals:rows};
        flags();
      };
    }
  }
  function eventModels(row, display=campaignEditor.displayName) {
    return [...new Set(row.models.map(name=>isEventScope(name)?name:display(name)))];
  }
  function eventBrands() {
    const used=new Set((draft?.events || []).flatMap(row=>row.models));
    return vehicleBrands.filter(b=>used.has(allVehicles) || used.has(b));
  }
  // Like order annotations, a model inherits its brand and group. Keep these
  // parent names out of the model picker and resolve them against each view.
  function inheritedTargets(names) {
    const targets=new Set();
    for (const name of names) {
      targets.add(name);
      targets.add(allVehicles);
      const parent=productBrand(name);
      if (parent!=='其他') targets.add(parent);
    }
    return targets;
  }
  function sortedEvents(data) {
    return (data.events || []).slice().sort((a,b)=>b.time.localeCompare(a.time));
  }
  function editEvent(row) {
    const [day,clock='']=(row?.time || localDate()).split(' ');
    const previous=new Map((row?.models || []).map(raw=>[modelKey(isEventScope(raw)?raw:campaignEditor.displayName(raw)),raw]));
    const names=namesFor('events',{events:row?[row]:[]});
    const selected=name=>row ? previous.has(modelKey(name)) : name===model;
    const choice=name=>`<label><input name="models" type="checkbox" value="${esc(name)}" ${selected(name)?'checked':''}>${esc(name)}</label>`;
    const html=`<form class="form event-form">
      <div class="event-time"><label>事件时间<input type="date" name="day" value="${esc(day)}" required max="9999-12-31"></label>
        <label>时分（选填）<input type="time" name="clock" value="${esc(clock)}"></label></div>
      <label>事件名称<input name="name" required maxlength="256" value="${esc(row?.name || '')}"></label>
      <fieldset class="wide event-models"><legend>相关车型 <output></output></legend>
        <div class="members event-scopes">${[allVehicles,...vehicleBrands].map(choice).join('')}</div>
        ${names.length>8?'<input type="search" placeholder="搜索车型" aria-label="搜索相关车型">':''}
        ${names.length?`<div class="members event-list">${names.map(choice).join('')}</div><span class="muted" hidden>未找到匹配的车型</span>`:''}
      </fieldset></form>`;
    modal(row?'编辑营销事件':'新增营销事件',html,values=>{
      const time=[values.get('day'),values.get('clock')].filter(Boolean).join(' ');
      const name=cleanText(values.get('name')).trim();
      if (!name) throw Error('请填写事件名称');
      const picked=values.getAll('models');
      if (!picked.length) throw Error('请选择相关车型');
      const events=draft.events || [];
      if (events.some(r=>r.id!==row?.id && r.time===time && r.name.toLowerCase()===name.toLowerCase())) {
        throw Error('同一时间已有同名营销事件，请编辑已有事件的相关车型');
      }
      const models=row && picked.length===previous.size && picked.every(selected)
        ?row.models:picked.map(m=>previous.get(modelKey(m)) || m);
      if (models.join('、').length>32767) throw Error('相关车型超出 Excel 单元格限制');
      const next={...(row || {id:newId()}),time,name,models};
      if (same(next,row)) return;
      revealEvent=next.id;
      change('events',row?events.map(r=>r.id===row.id?next:r):[...events,next]);
    },'应用');
    const form=$('#dialog-body form'), search=form.querySelector('[type=search]');
    const boxes=[...form.querySelectorAll('[name=models]')];
    // Only enabled choices are submitted. Deselecting a parent restores the
    // user's previous selections, including those hidden by the search.
    const explicit=new Set(boxes.filter(box=>box.checked).map(box=>box.value));
    function updateChoices() {
      const all=explicit.has(allVehicles);
      let brands=0, models=0;
      for (const box of boxes) {
        const name=box.value;
        const parent=productBrand(name);
        box.disabled=all ? name!==allVehicles : !isEventScope(name) && parent!=='其他' && explicit.has(parent);
        box.checked=box.disabled || explicit.has(name);
        if (!box.disabled && box.checked) {
          if (isEventScope(name)) brands++;
          else models++;
        }
      }
      const count=[brands && brands+' 个品牌', models && models+' 款车型'].filter(Boolean).join('、');
      form.querySelector('output').textContent=all?'全部车型':count?'已选 '+count:'';
    }
    updateChoices();
    form.onchange=({target})=>{
      if (target.name!=='models') return;
      if (target.checked) explicit.add(target.value);
      else explicit.delete(target.value);
      updateChoices();
    };
    if (search) search.oninput=()=>{
      const query=modelKey(search.value), matches=campaignEditor.identitySearch(search.value.trim());
      let visible=0;
      for (const box of boxes) {
        if (isEventScope(box.value)) continue;
        const show=matches(box.value) || modelKey(box.value).includes(query);
        box.parentElement.hidden=!show;
        if (show) visible++;
      }
      form.querySelector('.muted').hidden=visible>0;
    };
    form.onsubmit=e=>{e.preventDefault();$('#confirm').click();};
  }
  function renderEvents(query,active) {
    if (!readonly && campaignEditor.ready()) {
      $('#actions').innerHTML='<button data-profile-action="new">新增事件</button>';
    }
    const matches=campaignEditor.identitySearch(query);
    const filtered=Boolean(brand || model || year);
    const eligible=filtered || query ? namesFor('events').filter(active) : [];
    if (!model && !year) eligible.push(...vehicleBrands.filter(matchesBrand));
    const allowed=filtered?inheritedTargets(eligible):null;
    const searched=query?inheritedTargets(eligible.filter(name=>matches(name) || modelKey(name).includes(modelKey(query)))):null;
    const rows=sortedEvents(draft).filter(row=>{
      const names=eventModels(row);
      if (allowed && !names.some(name=>allowed.has(name))) return false;
      return !query || row.time.includes(query) || row.name.toLowerCase().includes(query)
        || names.some(name=>searched.has(name)) || matches(...names);
    });
    if (revealEvent) {
      const id=revealEvent, index=rows.findIndex(row=>row.id===id);
      revealEvent='';
      if (index<0) notice('已应用，事件不符合当前筛选条件');
      else {
        page=Math.floor(index/pageSize)+1;
        requestAnimationFrame(()=>$('#content .event-table [data-id="'+CSS.escape(id)+'"]')?.scrollIntoView({block:'nearest'}));
      }
    }
    if (!rows.length) {
      const reset=filtered || query;
      $('#content').innerHTML=`<div class="empty"><strong>${reset?'暂无符合条件的营销事件':'暂无营销事件'}</strong>${reset?'<button type="button" data-clear>重置筛选</button>':''}</div>`;
      return;
    }
    const [start,end]=paginator(rows.length);
    $('#count').textContent=rows.length+' 个事件';
    const body=rows.slice(start,end).map(row=>{
      const actions=readonly?'':`<td class="operation"><button class="link" data-profile-action="edit" data-id="${esc(row.id)}">编辑</button><button class="link danger" data-profile-action="remove" data-id="${esc(row.id)}">移除</button></td>`;
      return `<tr><td><time datetime="${esc(row.time.replace(' ','T'))}">${esc(row.time)}</time></td><th scope="row">${esc(row.name)}</th>
        <td class="event-cars"><div class="rival-tiles">${modelTiles(eventModels(row))}</div></td>${actions}</tr>`;
    }).join('');
    $('#content').innerHTML=`<div class="scroll"><table class="event-table"><thead><tr><th>事件时间</th><th>事件名称</th><th>相关车型</th>${readonly?'':'<th>操作</th>'}</tr></thead><tbody>${body}</tbody></table></div>`;
  }
  function handleEvent(action,id) {
    if (action==='new') return editEvent();
    const row=draft.events?.find(r=>r.id===id);
    if (!row) return;
    if (action==='edit') return editEvent(row);
    if (action==='remove') modal('移除营销事件？',esc(recordLabel('events',row)),()=>{
      const next={...draft, events:draft.events.filter(r=>r.id!==id)};
      if (!next.events.length && !state.draft.events) delete next.events;
      replace(next);
    },'移除',{danger:true});
  }
  function workbookRows(data,known,models=[],display=campaignEditor.displayName) {
    const selected=new Set(models), series=new Set(models.flatMap(seriesMembers));
    const index=rivalIndex(data);
    const rivals=namesFor('rivals',data,known,display).filter(m=>!series.size || series.has(m))
      .map(m=>[m,[...(index.get(m)?.values() || [])].join('、')]);
    const benefits=[...benefitGroups(data,known,display)].filter(([name])=>!selected.size || selected.has(name))
      .flatMap(([name,records])=>records.map(r=>({model:name,version:versionsOf(r).join('\n'),start:r.start,end:r.end,details:benefitText(r),category:r.category || '',item:r.item || '',id:r.id})));
    // A matching event is exported in full so reimport cannot detach its other models.
    const targets=inheritedTargets(models);
    const events=sortedEvents(data).map(row=>[row,eventModels(row,display)])
      .filter(([,names])=>!targets.size || names.some(name=>targets.has(name)))
      .map(([row,names])=>[row.time,row.name,names.join('、'),row.id]);
    return {rivals,benefits,events};
  }

  function render() {
    const actions=$('#actions');
    actions.replaceChildren(); $('#count').textContent=''; $('#pagination').replaceChildren();
    if (!ready()) { $('#content').textContent='车型资料未载入'; return; }
    const query=searchValue().toLowerCase();
    if (view==='rivals') return renderRivals(query);
    const matchingStages=new Set(campaignEditor.reportStages().filter(s=>matchesModelAndYear(s.model,s.secondary)).map(s=>s.model));
    const active=n=>matchesModelAndYear(n,'') || matchingStages.has(n);
    if (view==='events') return renderEvents(query,active);
    actions.innerHTML=`<label class="profile-date">有效日期<input aria-label="有效日期" type="date" value="${esc(onDate)}" ${allDates?'disabled':''}></label><label class="profile-all"><input type="checkbox" ${allDates?'checked':''}>全部日期</label>`;
    if (!readonly && campaignEditor.ready()) {
      if (draft.benefits.length) actions.insertAdjacentHTML('beforeend','<button class="quiet" data-profile-action="match">权益匹配</button>');
    }
    actions.querySelector('[type=date]').onchange=e=>{onDate=e.target.value || localDate();page=1;render();};
    actions.querySelector('[type=checkbox]').onchange=e=>{allDates=e.target.checked;page=1;render();};
    const groups=[];
    const nameMatches=campaignEditor.identitySearch(query);
    for (const [name,records] of benefitGroups()) {
      if (!active(name)) continue;
      const matchName=nameMatches(name);
      const visible=benefitPeriods(records).filter(periods=>{
        const end=periods.at(-1).end;
        if (!allDates && (periods[0].start>onDate || end && end<onDate)) return false;
        return matchName || periods.some(r=>[r.details,r.name,r.category || '未分类',r.item,versionLabel(r),r.start,r.end]
          .some(v=>String(v || '').toLowerCase().includes(query)));
      });
      if (matchName || visible.length) groups.push([name,visible]);
    }
    if (!groups.length) {
      const filtered=Boolean(query || brand || model || year);
      $('#content').innerHTML=`<div class="empty"><strong>暂无符合条件的车型</strong>${filtered?'<button type="button" data-clear>重置筛选</button>':''}</div>`;
      return;
    }
    const [start,end]=paginator(groups.length);
    $('#count').textContent=groups.length+' 款车型';
    const headers=['适用车型','权益分类','权益项目','权益内容','适用版本','有效期'];
    if (!readonly) headers.push('操作');
    const mergedPeriods=new Map();
    const body=groups.slice(start,end).map(([name,records])=>{
      const count=records.length || 1;
      const add=`<button class="link benefit-add" data-profile-action="new" data-model="${esc(name)}">新增权益</button>`;
      return (records.length?records:[[]]).map((periods,i)=>{
        const r=periods[0], merged=periods.length>1;
        if (merged) mergedPeriods.set(r.id,periods);
        const viewPeriods=merged?`<button class="link" data-benefit-periods="${esc(r.id)}" aria-haspopup="dialog">查看 ${periods.length} 期</button>`:'';
        const heading=i===0?`<th scope="${count>1?'rowgroup':'row'}" rowspan="${count}">${esc(name)}</th>`:'';
        const cells=r?`<td class="benefit-category">${esc(r.category || '未分类')}</td><td class="benefit-item">${esc(r.item || '')}</td><td class="benefit-detail">${esc(benefitText(r))}</td>
          <td class="benefit-version">${esc(versionLabel(r))}</td>
          <td class="benefit-period">${esc(benefitRange(r,periods.at(-1)))}${readonly?viewPeriods:''}</td>`:'<td class="benefit-blank" colspan="5"></td>';
        const controls=merged?`<span class="benefit-record-actions">${viewPeriods}</span>`:r?benefitActions(r):'';
        return '<tr>'+heading+cells+
          (readonly?'':'<td class="operation">'+controls+(i===0?add:'')+'</td>')+'</tr>';
      }).join('');
    });
    $('#content').innerHTML='<div class="scroll"><table class="profile-table"><thead><tr>'+headers.map(h=>'<th>'+h+'</th>').join('')+'</tr></thead>'+body.map(group=>'<tbody>'+group+'</tbody>').join('')+'</table></div>';
    for (const button of $('#content').querySelectorAll('[data-benefit-periods]')) {
      button.onclick=()=>showBenefitPeriods(mergedPeriods.get(button.dataset.benefitPeriods));
    }
  }
  function handle(b) {
    if (!ready() || readonly || busy) return;
    const action=b.dataset.profileAction;
    if (view==='events') return handleEvent(action,b.dataset.id);
    if (view==='rivals' && action==='remove-series') return removeRivalSeries(b.dataset.model);
    if (view!=='benefits') return;
    if (action==='match') return run(()=>reviewBenefits(true),'正在读取权益匹配…');
    if (action==='new') return run(()=>editBenefit(b.dataset.model));
    const row=draft.benefits.find(r=>r.id===b.dataset.id);
    if (!row) return;
    if (action==='edit') return run(()=>editBenefit(row.model,row));
    if (action==='remove') modal('移除购车权益？',esc(recordLabel('benefits',row)),
      ()=>change('benefits',draft.benefits.filter(r=>r.id!==row.id)),'移除',{danger:true});
  }
  return {scopes,ready,filterNames,removeScheduledModel,renameScheduledModel,isDirty:dirty,hasPendingPublish:pending,load,refreshBenefits,save:()=>save(),conflictText,preparePublish,
    namesFor,eventBrands,benefitModelNames,reviewBenefitModels,reviewBenefits,workbookRows,editing:()=>draft,revision:()=>state.revision,replace,accept,
    hasLocalFilter:()=>Boolean(rivalSeries),resetLocalFilters:()=>{rivalSeries='';},
    historyStep:back=>(back?undo:redo).at(-1)?.group,stepLocal,clearRedo:()=>{redo=[];},
    canUndo:()=>undo.length>0,canRedo:()=>redo.length>0,undo:()=>stepLocal(true),redo:()=>stepLocal(false),render,handle};
})();

const scheduleExcel = (() => {
  let sequence=0, firstImport=0;
  const editors=()=>[campaignEditor,productProfiles];
  const ready=()=>editors().every(e=>e.ready());
  const inHistory=(editor,back)=>Boolean(firstImport && (editor.historyStep(back) || 0)>=firstImport);
  function nextStep(importing=false) {
    if (firstImport) {
      const stillApplied=editors().some(e=>inHistory(e,true));
      for (const editor of editors()) editor.clearRedo();
      if (!stillApplied) firstImport=0;
    }
    sequence++;
    if (importing && !firstImport) firstImport=sequence;
    return sequence;
  }

  // One workbook can touch both editor histories. Matching step numbers are undone together.
  function controls(local) {
    if (!firstImport || !editors().some(e=>inHistory(e,true) || inHistory(e,false))) return local;
    function targets(back) {
      const eligible=editors().filter(e=>e===local || inHistory(e,back));
      const steps=eligible.map(e=>e.historyStep(back)).filter(Number.isFinite);
      const next=back?Math.max(...steps):Math.min(...steps);
      return eligible.filter(e=>e.historyStep(back)===next);
    }
    const step=back=>run(async()=>{
      for (const editor of targets(back)) await editor.stepLocal(back);
    });
    async function save() {
      const changed=editors().filter(e=>e.isDirty());
      if (changed.length===2) {
        return campaignEditor.saveWithProfiles({profileRevision:productProfiles.revision(),profileData:productProfiles.editing(),profileMerge:true});
      }
      if (changed.length) return changed[0].save();
    }
    async function load() {
      const [campaign,profiles]=await Promise.all([api('campaign/state'),api('profiles/state')]);
      campaignEditor.accept(campaign);
      productProfiles.accept(profiles);
      firstImport=0;
    }
    return {ready,isDirty:()=>editors().some(e=>e.isDirty()),save,load,
      canUndo:()=>targets(true).length>0,canRedo:()=>targets(false).length>0,
      undo:()=>step(true),redo:()=>step(false)};
  }
  async function writeBook(source,template,models,data,known,revisions={},display) {
    const filename='车型资料.xlsx';
    const body={source,template,models,rows:template?{}:productProfiles.workbookRows(data,known,models,display),...revisions};
    const path='profiles/category-workbook';
    if (!template && source==='editor') {
      return campaignEditor.categoryRequest(path,body,(url,payload)=>download(url,payload,filename));
    }
    return download(path,body,filename);
  }
  function template() {
    return writeBook('draft',true,[],productProfiles.editing(),campaignEditor.modelNames());
  }
  async function openExport() {
    const [campaign,profiles]=await Promise.all([api('campaign/state'),api('profiles/state')]);
    const hasPublished=Boolean(campaign.publishedRevision || profiles.publishedRevision);
    const published=campaign.publishedRevision?await api('campaign/published'):null;
    function modelsIn(snapshot) {
      const names=new Set();
      for (const sheet of snapshot?.sheets || []) {
        if (sheet.name!==campaignEditor.summaryName) continue;
        const headers=new Set(sheet.headerRows);
        sheet.rows.forEach((row,i)=>{
          if (row[0] && !headers.has(i+1) && !['合计','总计'].includes(row[0])) names.add(row[0]);
        });
      }
      return [...names];
    }
    const editions={
      editor:{data:productProfiles.editing(),known:campaignEditor.modelNames()},
      draft:{data:profiles.draft,known:modelsIn(campaign),display:name=>Object.hasOwn(campaign.generationDisplayNames || {},name)?campaign.generationDisplayNames[name]:name,
        revisions:{campaignRevision:campaign.revision,profileRevision:profiles.revision}},
      published:{data:profiles.published,known:modelsIn(published),display:name=>name,
        revisions:{campaignRevision:published?.revision || 0,profileRevision:profiles.publishedRevision}},
    };
    const choices=key=>{
      const {data,known,display}=editions[key];
      const names=productProfiles.benefitModelNames(known,data,display);
      const all=names.concat(productProfiles.namesFor('events',data,[],display));
      return productProfiles.filterNames(all,data,display).map(name=>
        `<label><input type="checkbox" name="models" value="${esc(name)}">${esc(name)}</label>`).join('');
    };
    const options=choices('editor');
    modal('导出车型资料',`<form class="campaign-export"><label>数据版本<select name="source">
      <option value="editor">当前编辑区</option><option value="draft">已保存草稿</option>${hasPublished?'<option value="published">已发布数据</option>':''}</select></label>
      <details class="campaign-export-models" ${options?'':'hidden'}><summary>筛选车型（默认全部）</summary><div class="members">${options}</div></details></form>`,values=>{
      const key=values.get('source'), {data,known,revisions,display}=editions[key];
      return writeBook(key,false,values.getAll('models'),data,known,revisions,display);
    },'下载 Excel');
    $('[name="source"]').onchange=e=>{
      const area=$('.campaign-export-models');
      const selected=new Set(new FormData(e.target.form).getAll('models'));
      const options=choices(e.target.value);
      area.querySelector('.members').innerHTML=options; area.hidden=!options;
      for (const field of area.querySelectorAll('[name=models]')) field.checked=selected.has(field.value);
    };
  }
  async function importFiles(files) {
    if (files.length!==1) throw Error('请选择一份车型资料工作簿');
    const [file]=await encodeWorkbooks(files);
    return previewImport(file,productProfiles.editing());
  }
  async function previewImport(file,data) {
    const {scopes}=productProfiles;
    const models=Object.fromEntries(scopes.map(key=>[key,productProfiles.namesFor(key)]));
    const result=await campaignEditor.categoryRequest('campaign/profile-import-preview',{...file,data,models,reviewBenefitModels:true});
    if (result.benefitReview) {
      const {known,missing}=result.benefitReview;
      productProfiles.reviewBenefitModels({data,known,missing,apply:async next=>{
        await previewImport(file,next);
        return false;
      }});
      return;
    }
    const changes=scopes.filter(key=>result.profiles[key]?.changes.length);
    const original=productProfiles.editing();
    const choices=Object.entries(data.benefitModelMatches || {}).filter(([source,target])=>
      JSON.stringify(original.benefitModelMatches?.[source])!==JSON.stringify(target));
    if (!result.edits.length && !changes.length && !choices.length) return notice('与当前资料一致');
    const next={...data}, groups=[];
    const rows=campaignEditor.describeScheduleChanges(result.edits.filter(edit=>edit.sheet!==viewLabels.channelStores));
    if (rows.length) groups.push(`<dt>车型与日程</dt><dd>${rows.length} 处更改</dd>`);
    const counts=result.edits.filter(edit=>edit.sheet===viewLabels.channelStores);
    if (counts.length) groups.push(`<dt>渠道门店数</dt><dd>${counts.length} 处更改</dd>`);
    for (const {subject,channel,value,effectiveFrom,previous} of counts) {
      rows.push([[subject,channel,effectiveFrom || '初始'].join(' · '),previous ?? '未配置',value ?? '未配置']);
    }
    if (choices.length) {
      groups.push('<dt>权益车型匹配</dt><dd>'+choices.length+' 款车型</dd>');
      for (const [source,target] of choices) rows.push(['权益车型匹配',source,source===target?'保留原名':[target].flat().join('、')]);
    }
    for (const key of changes) {
      const entries=result.profiles[key];
      next[key]=entries.rows;
      if (key==='rivals' && entries.rivalSeries) next.rivalSeries=entries.rivalSeries;
      groups.push(`<dt>${viewLabels[key]}</dt><dd>${entries.changes.length} 处更改</dd>`);
      rows.push(...entries.changes);
    }
    const detailRows=rows.map(cells=>`<tr><td>${esc(cells[0])}</td><td${cells[1]!==''?' class="diff-before"':''}>${esc(cells[1])}</td><td${cells[2]!==''?' class="diff-after"':''}>${esc(cells[2])}</td></tr>`).join('');
    const details=`<div class="scroll"><table class="diff"><thead><tr><th>车型 / 项目</th><th>修改前</th><th>修改后</th></tr></thead><tbody>${detailRows}</tbody></table></div>`;
    modal('导入预览',`<div class="file-list"><span>${esc(file.name)}</span></div><dl>${groups.join('')}</dl>${details}`,async()=>{
      // The campaign preview can fail. Complete it before replacing the profile tables.
      const group=sequence+1;
      if (result.edits.length) await campaignEditor.apply(result.edits,group);
      nextStep(true);
      if (changes.length || choices.length) productProfiles.replace(next,group);
    },'应用到编辑区');
  }
  return {ready,controls,nextStep,template,openExport,importFiles};
})();
