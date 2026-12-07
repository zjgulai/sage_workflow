(async()=>{
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
const R={done:[],errors:[]};
try{
  const data=await fetch('http://localhost:18923/tmp/rubric_patch.json').then(r=>r.json());
  const host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
  const sr=host.shadowRoot;
  const setVal=(el,v)=>{if(!el)return false;const proto=el.tagName==='TEXTAREA'?HTMLTextAreaElement.prototype:HTMLInputElement.prototype;const s=Object.getOwnPropertyDescriptor(proto,'value').set;s.call(el,v);el.dispatchEvent(new Event('input',{bubbles:true,composed:true}));el.dispatchEvent(new Event('change',{bubbles:true,composed:true}));el.dispatchEvent(new Event('blur',{bubbles:true,composed:true}));return true};
  for(const i of Object.keys(data).sort((a,b)=>a-b)){
    const d=data[i];
    // ensure row expanded
    if(!sr.querySelector(`[data-field-id="rubrics-row-${i}-core-scoring-point"]`)){
      const sel=sr.querySelector(`[data-field-id="rubrics-row-${i}-select"]`);if(sel)sel.click();await sleep(500);
    }
    // ensure toggles on
    for(const t of ['numeric','boundary']){
      const tid=`rubrics-row-${i}-${t}-tolerance`, bid=`rubrics-row-${i}-${t==='numeric'?'alternative-boundary':'x'}`;
    }
    if(!sr.querySelector(`[data-field-id="rubrics-row-${i}-numeric-tolerance"]`)){
      const b=sr.querySelector(`[data-field-id="rubrics-row-${i}-numeric-toggle"]`);if(b)b.click();
    }
    if(!sr.querySelector(`[data-field-id="rubrics-row-${i}-alternative-boundary"]`)){
      const b=sr.querySelector(`[data-field-id="rubrics-row-${i}-boundary-toggle"]`);if(b)b.click();
    }
    await sleep(500);
    const num=sr.querySelector(`[data-field-id="rubrics-row-${i}-numeric-tolerance"]`);
    const bnd=sr.querySelector(`[data-field-id="rubrics-row-${i}-alternative-boundary"]`);
    if(num){setVal(num,d['数值与容差']||'');}else R.errors.push(`row${i} num missing`);
    if(bnd){setVal(bnd,d['合理替代或判定边界']||'');}else R.errors.push(`row${i} bnd missing`);
    R.done.push(i);
  }
  window.__patchR=R;
}catch(e){R.errors.push('FATAL '+e.message);window.__patchR=R}
})()
