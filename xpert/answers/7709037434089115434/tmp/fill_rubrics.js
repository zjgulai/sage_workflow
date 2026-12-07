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
  const radio=(fid)=>{const el=$(fid);if(el){el.click();return el.checked!==false}return false};

  // ===== 5. Rubrics =====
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

  R.rubricRows=sr.querySelectorAll('[data-field-id^="rubrics-row-"][data-field-id$="-select"]').length;

  window.__fillR=R;
  return R;
}catch(e){R.errors.push('FATAL '+e.message);window.__fillR=R;return R}
})()
