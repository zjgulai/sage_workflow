(async()=>{
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
const R={steps:[],errors:[]};const log=m=>{R.steps.push(m)};
try{
  const BASE='http://localhost:18923/answers/7709037473922387775/';
  const [ajRaw,rubRaw,exRaw]=await Promise.all([
    fetch(BASE+'answer.json').then(r=>r.json()),
    fetch(BASE+'tmp/rubrics_fill.json').then(r=>r.json()),
    fetch(BASE+'tmp/form_extra.json').then(r=>r.json())
  ]);
  const fm={};for(const it of ajRaw){if(it.字段&&!fm[it.字段])fm[it.字段]=it.内容}
  const host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
  if(!host){R.errors.push('no shadow host');window.__fillR=R;return R}
  const sr=host.shadowRoot;
  const $=fid=>sr.querySelector(`[data-field-id="${fid}"]`);
  const $$=sel=>[...sr.querySelectorAll(sel)];
  const setVal=(el,v)=>{if(!el)return 'MISS';const proto=el.tagName==='TEXTAREA'?HTMLTextAreaElement.prototype:el.tagName==='SELECT'?HTMLSelectElement.prototype:HTMLInputElement.prototype;const s=Object.getOwnPropertyDescriptor(proto,'value').set;s.call(el,v);el.dispatchEvent(new Event('input',{bubbles:true,composed:true}));el.dispatchEvent(new Event('change',{bubbles:true,composed:true}));el.dispatchEvent(new Event('blur',{bubbles:true,composed:true}));return 'OK'};
  const F=(fid,v)=>{const r=setVal($(fid),v);if(r!=='OK')R.errors.push('field '+fid);return r};

  // ===== 1. 专家信息 =====
  F('platform-nickname-textarea',exRaw.nickname||'Pray');
  F('feishu-contact-textarea',exRaw.feishu||'');
  F('expert-position-textarea',exRaw.position||'数据科学家');
  F('expert-qualification-textarea',exRaw.qualification||'');
  log('identity done');

  // ===== 2. 能力选择（按 form_extra.ability_pick 索引点击，自动探测选项总数） =====
  const optIds=[...sr.querySelectorAll('[data-field-id^="task-skill-ability-option-"]')]
    .map(e=>e.getAttribute('data-field-id')).sort((a,b)=>parseInt(a.split('-').pop())-parseInt(b.split('-').pop()));
  const pick=new Set(exRaw.ability_pick||[]);
  R.abilityTotal=optIds.length;
  optIds.forEach((fid,i)=>{
    const idx=parseInt(fid.split('-').pop());
    const el=$(fid);
    if(el&&pick.has(idx)!==!!el.checked)el.click();
  });
  R.ability=optIds.map(fid=>{const el=$(fid);return el?el.checked:null});
  R.abilityPick=[...pick];
  log('ability done total='+optIds.length);

  // ===== 3. 作业内容 =====
  F('prompt-text-textarea',fm['提示词']);
  F('long-attachment-necessity-note-1-textarea',fm['长附件必要性说明1']);
  F('ideal-steps-textarea',fm['理想执行步骤（Ideal Steps）']);
  F('golden-response-textarea',fm['理想回复文本（golden response）']);
  F('long-attachment-necessity-note-textarea',fm['长附件必要性说明2']);
  log('content done');

  // ===== 4. 难度/联网/时限 radio =====
  const radio=(fid)=>{const el=$(fid);if(el){el.click();return el.checked!==false}return false};
  radio('difficulty-radio-group-option-'+(exRaw.difficulty||'medium'));
  radio('need-internet-radio-group-option-'+(exRaw.online?'yes':'no'));
  radio('internet-time-limited-radio-group-option-'+(exRaw.online?'yes':'no'));
  log('radios done');

  // ===== 5. Rubrics =====
  const rubKeys=Object.keys(rubRaw).sort((a,b)=>parseInt(a.match(/\d+/)[0])-parseInt(b.match(/\d+/)[0]));
  const rowCount=()=>sr.querySelectorAll('[data-field-id^="rubrics-row-"][data-field-id$="-select"]').length;
  const addBtn=$('rubrics-add-row');
  for(let i=rowCount();i<rubKeys.length;i++){ if(addBtn){addBtn.click(); await sleep(400)} }
  await sleep(600);
  if(rowCount()>rubKeys.length)R.errors.push('extra rubric rows: '+rowCount()+' > '+rubKeys.length);
  for(let i=0;i<rubKeys.length;i++){
    const key=rubKeys[i], data=rubRaw[key];
    const isBonus=key.includes('加分项');
    const sel=$(`rubrics-row-${i}-select`);
    if(sel)sel.click();
    await sleep(400);
    radio(`rubrics-row-${i}-type-${isBonus?'bonus':'required'}`);
    F(`rubrics-row-${i}-core-scoring-point`,data['核心判分点']);
    F(`rubrics-row-${i}-passing-criteria`,data['达标标准']);
    F(`rubrics-row-${i}-professional-judgment`,data['专业判断说明']);
    F(`rubrics-row-${i}-evidence-source`,data['依据来源与位置']);
    F(`rubrics-row-${i}-failure-candidates`,data['核心失败候选及原因']);
    // numeric/boundary via exact ids (toggle then fill)
    if(!sr.querySelector(`[data-field-id="rubrics-row-${i}-numeric-tolerance"]`)){
      const b=sr.querySelector(`[data-field-id="rubrics-row-${i}-numeric-toggle"]`);if(b)b.click();
    }
    if(!sr.querySelector(`[data-field-id="rubrics-row-${i}-alternative-boundary"]`)){
      const b=sr.querySelector(`[data-field-id="rubrics-row-${i}-boundary-toggle"]`);if(b)b.click();
    }
    await sleep(500);
    const num=sr.querySelector(`[data-field-id="rubrics-row-${i}-numeric-tolerance"]`);
    const bnd=sr.querySelector(`[data-field-id="rubrics-row-${i}-alternative-boundary"]`);
    if(num)setVal(num,data['数值与容差']||''); else R.errors.push(`row${i} numeric missing`);
    if(bnd)setVal(bnd,data['合理替代或判定边界']||''); else R.errors.push(`row${i} boundary missing`);
    log(`rubric ${i+1} done`);
  }
  R.rubricRows=rowCount();

  // ===== 6. 豆包实测证据 =====
  const cb=$('expert-mode-model-version-confirm-checkbox');
  if(cb&&!cb.checked)cb.click();
  F('expert-mode-output-text-textarea',fm['豆包工作任务模式（2.1 Pro）输出文本']||'');
  F('expert-mode-output-share-link-textarea',fm['豆包工作任务模式（2.1 Pro）回答分享链接']||'');
  F('expert-mode-output-feedback-link-textarea',fm['豆包工作任务模式（2.1 Pro）回答反馈链接']||'');
  const ratingMap={'不达标':'poor','基本达标':'pass','优秀':'excellent'};
  const ratingKey=ratingMap[fm['豆包工作任务模式（2.1 Pro）回答评级']];
  if(ratingKey)radio('expert-mode-rating-radio-group-option-'+ratingKey);else R.errors.push('unknown rating');
  F('expert-mode-comment-textarea',fm['豆包工作任务模式（2.1 Pro）回答评价']||'');
  const durationText=String(fm['豆包工作任务模式（2.1 Pro）模型运行时长']||'');
  radio('expert-mode-duration-radio-group-option-'+(durationText.includes('40min及以上')?'gte-40-min':'lt-40-min'));
  R.doubao={rating:fm['豆包工作任务模式（2.1 Pro）回答评级'],duration:durationText};
  log('doubao evidence done');
  window.__fillR=R;
  return R;
}catch(e){R.errors.push('FATAL '+e.message);window.__fillR=R;return R}
})()
