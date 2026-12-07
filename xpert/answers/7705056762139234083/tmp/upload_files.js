(async()=>{
const R={steps:[],errors:[]};
try{
  const host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
  const sr=host.shadowRoot;
  const fileInputs=[...sr.querySelectorAll('input[type=file]')];
  R.fileInputCount=fileInputs.length;
  const jobs=[
    {idx:0,files:['附件01_直播话术记录.xlsx','附件02_直播内容合规规则.xlsx','附件03_风险判定口径与边界案例.xlsx','附件04_处置SOP与输出要求.xlsx']},
    {idx:1,files:['双11第一周直播内容风险识别与处置清单.xlsx']},
  ];
  for(const job of jobs){
    const inp=fileInputs[job.idx];
    if(!inp){R.errors.push('no file input idx '+job.idx);continue}
    const dt=new DataTransfer();
    for(const fn of job.files){
      const url='http://localhost:18923/attachments/'+encodeURIComponent(fn);
      const r=await fetch(url);
      if(!r.ok){R.errors.push('fetch '+fn+' -> '+r.status);continue}
      const b=await r.blob();
      const mime=b.type||'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      dt.items.add(new File([b],fn,{type:mime}));
    }
    inp.files=dt.files;
    inp.dispatchEvent(new Event('change',{bubbles:true,composed:true}));
    inp.dispatchEvent(new Event('input',{bubbles:true,composed:true}));
    R.steps.push('input'+job.idx+' <- '+job.files.length+' files');
    await new Promise(r=>setTimeout(r,800));
  }
}catch(e){R.errors.push('FATAL '+e.message)}
window.__upR=R;return R;
})()
