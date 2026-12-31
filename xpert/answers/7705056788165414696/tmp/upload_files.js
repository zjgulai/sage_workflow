(async()=>{
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
const R={steps:[],errors:[],groups:{}};
try{
  const host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
  if(!host){R.errors.push('no shadow host');window.__upR=R;return R}
  const sr=host.shadowRoot;
  const $=fid=>sr.querySelector(`[data-field-id="${fid}"]`);
  const $$=sel=>[...sr.querySelectorAll(sel)];
  const jobs=[{"prefix": "prompt-attachments-upload", "files": ["answers/7705056788165414696/attachments/附件01_新品上市项目计划.xlsx", "answers/7705056788165414696/attachments/附件02_渠道上架规范矩阵.xlsx", "answers/7705056788165414696/attachments/附件03_产品合规要求清单.xlsx", "answers/7705056788165414696/attachments/附件04_验收设计约束与治理要求.xlsx", "answers/7705056788165414696/attachments/附件05_首批质检与备货数据.xlsx"]}, {"prefix": "golden-response-attachments-upload", "files": ["answers/7705056788165414696/deliverables/2026春季新品上市验收标准.xlsx"]}, {"prefix": "expert-mode-output-attachments-upload", "files": ["answers/7705056788165414696/doubao_output/2026春季新品上市验收标准.xlsx"]}];
  const clearExisting=async(prefix)=>{
    for(let n=0;n<30;n++){
      const del=$(`${prefix}-delete-btn-0`);
      if(!del)break;
      del.click();
      await sleep(900);
    }
    const left=$$(`[data-field-id^="${prefix}-delete-btn-"]`).length;
    return left;
  };
  for(const job of jobs){
    const left=await clearExisting(job.prefix);
    if(left)R.errors.push(job.prefix+' existing files not cleared: '+left);
    const inp=$(job.prefix);
    if(!inp){R.errors.push('no file input '+job.prefix);continue}
    const dt=new DataTransfer();
    let ok=0;
    for(const path of job.files){
      const fn=path.split('/').pop();
      const url='http://localhost:18923/'+encodeURI(path);
      const r=await fetch(url);
      if(!r.ok){R.errors.push('fetch '+path+' -> '+r.status);continue}
      const b=await r.blob();
      const mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      dt.items.add(new File([b],fn,{type:mime}));
      ok++;
    }
    if(!ok){R.errors.push('no files for '+job.prefix);continue}
    inp.files=dt.files;
    inp.dispatchEvent(new Event('change',{bubbles:true,composed:true}));
    inp.dispatchEvent(new Event('input',{bubbles:true,composed:true}));
    R.steps.push(job.prefix+' <- '+ok+' files');
    let previews=0;
    for(let n=0;n<24;n++){
      await sleep(500);
      previews=$$(`[data-field-id^="${job.prefix}-preview-btn-"]`).length;
      if(previews>=ok)break;
    }
    R.groups[job.prefix]={expected:ok,uploaded:previews};
    if(previews!==ok)R.errors.push(job.prefix+' preview count '+previews+' != '+ok);
  }
}catch(e){R.errors.push('FATAL '+e.message)}
window.__upR=R;return R;
})()
