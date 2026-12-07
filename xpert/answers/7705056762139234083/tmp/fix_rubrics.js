(async()=>{
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
const R={steps:[],errors:[]};
window.__rubFix=R;
try{
  const [rubRaw]=await Promise.all([fetch('http://localhost:18923/tmp/rubrics_fill.json').then(r=>r.json())]);
  const host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
  const sr=host.shadowRoot;
  const $=(fid)=>sr.querySelector(`[data-field-id="${fid}"]`);
  const setVal=(el,v)=>{if(!el)return false;const proto=el.tagName==='TEXTAREA'?HTMLTextAreaElement.prototype:HTMLInputElement.prototype;const s=Object.getOwnPropertyDescriptor(proto,'value').set;s.call(el,v);el.dispatchEvent(new Event('input',{bubbles:true,composed:true}));el.dispatchEvent(new Event('change',{bubbles:true,composed:true}));el.dispatchEvent(new Event('blur',{bubbles:true,composed:true}));return true};
  const rubKeys=Object.keys(rubRaw).sort((a,b)=>parseInt(a.match(/\d+/)[0])-parseInt(b.match(/\d+/)[0]));
  for(let i=0;i<rubKeys.length;i++){
    const data=rubRaw[rubKeys[i]];
    // 选中该行（确保编辑面板渲染）
    const sel=$(`rubrics-row-${i}-select`);
    if(sel&&!sel.className.includes('is-selected')){sel.click();await sleep(600)}
    else if(sel){await sleep(300)}
    // 数值与容差：元素不存在则点 toggle
    let num=$(`rubrics-row-${i}-numeric-tolerance`);
    if(!num){const t=$(`rubrics-row-${i}-numeric-toggle`);if(t){t.click();await sleep(400);num=$(`rubrics-row-${i}-numeric-tolerance`)}}
    if(num){setVal(num,data['数值与容差']);R.steps.push(`row${i} numeric OK`)}else R.errors.push(`row${i} numeric MISS`);
    // 合理替代或判定边界
    let bnd=$(`rubrics-row-${i}-alternative-boundary`);
    if(!bnd){const t=$(`rubrics-row-${i}-boundary-toggle`);if(t){t.click();await sleep(400);bnd=$(`rubrics-row-${i}-alternative-boundary`)}}
    if(bnd){setVal(bnd,data['合理替代或判定边界']);R.steps.push(`row${i} boundary OK`)}else R.errors.push(`row${i} boundary MISS`);
    R.steps.push(`row${i} done`);
  }
  R.finished=true;
}catch(e){R.errors.push('FATAL '+e.message)}
return R;
})()
