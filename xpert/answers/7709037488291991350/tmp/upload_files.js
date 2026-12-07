(async()=>{
const R={steps:[],errors:[]};
try{
  const host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
  const sr=host.shadowRoot;
  const fileInputs=[...sr.querySelectorAll('input[type=file]')];
  R.fileInputCount=fileInputs.length;
  const jobs=[
    {idx:0,files:["answers/7709037488291991350/attachments/附件01_TikTok圣诞候选货盘与价格表.xlsx", "answers/7709037488291991350/attachments/附件02_美西海外仓与FBA库存及合规证照表.xlsx", "answers/7709037488291991350/attachments/附件03_跨境到岸COGS与USD费用明细表.xlsx", "answers/7709037488291991350/attachments/附件04_历史直播表现与视觉演示评估表.xlsx", "answers/7709037488291991350/attachments/附件05_TikTokUS圣诞选品规则与评分口径.xlsx"]},
    {idx:1,files:["answers/7709037488291991350/deliverables/TikTok_Shop_US圣诞季直播货盘筛选与审计台账.xlsx"]},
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
