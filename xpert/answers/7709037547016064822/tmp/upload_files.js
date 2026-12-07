(async()=>{
const R={steps:[],errors:[]};
try{
  const host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
  const sr=host.shadowRoot;
  const fileInputs=[...sr.querySelectorAll('input[type=file]')];
  R.fileInputCount=fileInputs.length;
  const jobs=[
    {idx:0,files:["answers/7709037547016064822/attachments/附件01_国内全渠道分品类经营流水.xlsx", "answers/7709037547016064822/attachments/附件02_国内母婴行业市场与竞争对标表.xlsx", "answers/7709037547016064822/attachments/附件03_国内SKU货盘库存与库龄明细.xlsx", "answers/7709037547016064822/attachments/附件04_2026国内年度预算池与约束参数.xlsx", "answers/7709037547016064822/attachments/附件05_2026品类角色定位规则与验收标准.xlsx"]},
    {idx:1,files:["answers/7709037547016064822/deliverables/2026国内全渠道品类角色定位与资源配置表.xlsx"]},
  ];
  for(const job of jobs){
    const inp=fileInputs[job.idx];
    if(!inp){R.errors.push('no file input idx '+job.idx);continue}
    const dt=new DataTransfer();
    let ok=0;
    for(const path of job.files){
      const fn=path.split('/').pop();
      const url='http://localhost:18923/'+encodeURI(path);
      const r=await fetch(url);
      if(!r.ok){R.errors.push('fetch '+path+' -> '+r.status);continue}
      const b=await r.blob();
      const mime=b.type||'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      dt.items.add(new File([b],fn,{type:mime}));
      ok++;
    }
    if(!ok){R.errors.push('no files for input'+job.idx);continue}
    inp.files=dt.files;
    inp.dispatchEvent(new Event('change',{bubbles:true,composed:true}));
    inp.dispatchEvent(new Event('input',{bubbles:true,composed:true}));
    R.steps.push('input'+job.idx+' <- '+ok+' files');
    await new Promise(r=>setTimeout(r,1200));
  }
}catch(e){R.errors.push('FATAL '+e.message)}
window.__upR=R;return R;
})()
