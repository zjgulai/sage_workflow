(async()=>{
const R={steps:[],errors:[]};
try{
  const host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
  const sr=host.shadowRoot;
  const fileInputs=[...sr.querySelectorAll('input[type=file]')];
  R.fileInputCount=fileInputs.length;
  const jobs=[
    {idx:0,files:["answers/7709037456608087871/attachments/附件01_美墨准入申请清单与商品属性.xlsx", "answers/7709037456608087871/attachments/附件02_美墨禁限售规则矩阵.xlsx", "answers/7709037456608087871/attachments/附件03_商家资质与条件材料台账.xlsx", "answers/7709037456608087871/attachments/附件04_保证金矩阵与缴纳规则.xlsx", "answers/7709037456608087871/attachments/附件05_边界判例与硬阻断复核规则.xlsx"]},
    {idx:1,files:["answers/7709037456608087871/deliverables/棉朵BloomBaby_2026-02美墨跨境商家准入清单核验报告.xlsx"]},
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
