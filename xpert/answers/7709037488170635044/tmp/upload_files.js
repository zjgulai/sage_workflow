(async()=>{
const R={steps:[],errors:[]};
try{
  const host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
  const sr=host.shadowRoot;
  const fileInputs=[...sr.querySelectorAll('input[type=file]')];
  R.fileInputCount=fileInputs.length;
  const jobs=[
    {idx:0,files:["answers/7709037488170635044/attachments/附件01_清退执行批次商家总账.xlsx", "answers/7709037488170635044/attachments/附件02_商品下架与店铺冻结执行日志.xlsx", "answers/7709037488170635044/attachments/附件03_权限回收与API密钥吊销台账.xlsx", "answers/7709037488170635044/attachments/附件04_关闭顺序依赖与回滚重试规则矩阵.xlsx", "answers/7709037488170635044/attachments/附件05_执行事件流水与补偿工单台账.xlsx"]},
    {idx:1,files:["answers/7709037488170635044/deliverables/棉朵BloomBaby_2026-Q1商家经营权限关闭执行报告.xlsx"]},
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
