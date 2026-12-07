(async()=>{
const R={steps:[],errors:[]};
try{
  const host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
  const sr=host.shadowRoot;
  const inp=[...sr.querySelectorAll('input[type=file]')][1];
  const fn='双11第一周直播内容风险识别与处置清单.xlsx';
  const r=await fetch('http://localhost:18923/deliverables/'+encodeURIComponent(fn));
  if(!r.ok){R.errors.push('fetch '+r.status)}else{
    const b=await r.blob();
    const dt=new DataTransfer();
    dt.items.add(new File([b],fn,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
    inp.files=dt.files;
    inp.dispatchEvent(new Event('change',{bubbles:true,composed:true}));
    inp.dispatchEvent(new Event('input',{bubbles:true,composed:true}));
    R.steps.push('golden uploaded');
  }
}catch(e){R.errors.push('FATAL '+e.message)}
window.__upG=R;return R;
})()
