(async()=>{
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
const R={steps:[],errors:[]};const log=m=>{R.steps.push(m)};
try{
  const [ajRaw,rubRaw]=await Promise.all([
    fetch('http://localhost:18923/answer.json').then(r=>r.json()),
    fetch('http://localhost:18923/tmp/rubrics_fill.json').then(r=>r.json())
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
  F('platform-nickname-textarea','Pray');
  F('feishu-contact-textarea','13680382537');
  F('expert-position-textarea','数据科学家');
  F('expert-qualification-textarea','具备商业分析、电商运营分析及数据驱动决策相关学习与项目经验，熟悉品牌营销传播、整合营销方案策划、受众分层、渠道组合、预算分配与商业数据分析流程。曾参与多个数据分析项目，能够基于业务数据进行指标拆解、问题定位和策略建议。本 Task 聚焦零售电商整合传播方案制定场景，结合传播目标分解、受众分层与渠道组合、预算分配、内容日历编排、风险预案与统一口径进行综合决策');
  log('identity done');

  // ===== 2. 能力选择：定义营销传播目标+制定整合传播方案+分配传播渠道预算 =====
  [0,1,2].forEach(i=>{const el=$('task-skill-ability-option-'+i);if(el&&!el.checked)el.click()});
  R.ability=[0,1,2,3,4,5].map(i=>{const el=$('task-skill-ability-option-'+i);return el?el.checked:null});
  log('ability done');

  // ===== 3. 作业内容 =====
  F('prompt-text-textarea',fm['提示词']);
  F('long-attachment-necessity-note-1-textarea',fm['长附件必要性说明1']);
  F('ideal-steps-textarea',fm['理想执行步骤（Ideal Steps）']);
  F('golden-response-textarea',fm['理想回复文本（golden response）']);
  F('long-attachment-necessity-note-textarea',fm['长附件必要性说明2']);
  log('content done');

  // ===== 4. 难度/联网/时限 radio =====
  const radio=(fid)=>{const el=$(fid);if(el){el.click();return el.checked!==false}return false};
  radio('difficulty-radio-group-option-medium');
  radio('need-internet-radio-group-option-no');
  radio('internet-time-limited-radio-group-option-no');
  log('radios done');

  // ===== 5. Rubrics =====
  const addBtn=$('rubrics-add-row');
  for(let i=0;i<9;i++){ if(addBtn){addBtn.click(); await sleep(350)} }
  await sleep(600);
  const rubKeys=Object.keys(rubRaw).sort((a,b)=>parseInt(a.match(/\d+/)[0])-parseInt(b.match(/\d+/)[0]));
  for(let i=0;i<rubKeys.length;i++){
    const key=rubKeys[i], data=rubRaw[key];
    const isBonus=key.includes('加分项');
    const sel=$(`rubrics-row-${i}-select`);
    if(sel)sel.click();
    await sleep(250);
    radio(`rubrics-row-${i}-type-${isBonus?'bonus':'required'}`);
    F(`rubrics-row-${i}-core-scoring-point`,data['核心判分点']);
    F(`rubrics-row-${i}-passing-criteria`,data['达标标准']);
    F(`rubrics-row-${i}-professional-judgment`,data['专业判断说明']);
    F(`rubrics-row-${i}-evidence-source`,data['依据来源与位置']);
    F(`rubrics-row-${i}-failure-candidates`,data['核心失败候选及原因']);
    const nt=$(`rubrics-row-${i}-numeric-toggle`), bt=$(`rubrics-row-${i}-boundary-toggle`);
    if(nt)nt.click(); if(bt)bt.click();
    await sleep(350);
    const rowEls=$$(`[data-field-id^="rubrics-row-${i}-"]`);
    const pick=(kw)=>{
      const el=rowEls.find(e=>e.getAttribute('data-field-id')&&!['core-scoring-point','passing-criteria','professional-judgment','evidence-source','failure-candidates','select','move-up','move-down','duplicate','delete','numeric-toggle','boundary-toggle'].includes(e.getAttribute('data-field-id').replace(`rubrics-row-${i}-`,''))&&(e.placeholder||'').includes(kw));
      return el;
    };
    const numEl=pick('容差')||pick('数值');
    const bndEl=pick('替代')||pick('边界');
    if(numEl)setVal(numEl,data['数值与容差']); else R.errors.push(`row${i} numeric field not found`);
    if(bndEl)setVal(bndEl,data['合理替代或判定边界']); else R.errors.push(`row${i} boundary field not found`);
    log(`rubric ${i+1} done`);
  }
  R.rubricRows=sr.querySelectorAll('[data-field-id^="rubrics-row-"][data-field-id$="-select"]').length;

  window.__fillR=R;
  return R;
}catch(e){R.errors.push('FATAL '+e.message);window.__fillR=R;return R}
})()
