(function(){
var host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
var sr=host.shadowRoot;
var s=sr.querySelector('[data-field-id=rubrics-row-0-select]');
if(s)s.click();
setTimeout(()=>{
  var c=sr.querySelector('[data-field-id=rubrics-row-0-core-scoring-point]');
  var all=[...sr.querySelectorAll('[data-field-id]')].map(e=>e.getAttribute('data-field-id')).filter(f=>f.includes('scoring')||f.includes('criteria')||f.includes('judgment')||f.includes('evidence')||f.includes('failure')||f.includes('numeric')||f.includes('boundary')||f.includes('tolerance'));
  window.__probe2=JSON.stringify({hasCore:!!c,coreVal:c?c.value:null,fieldFids:all.slice(0,20),selCls:s.className});
},800);
})()
