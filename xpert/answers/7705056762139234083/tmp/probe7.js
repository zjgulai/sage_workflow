(function(){
var host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
var sr=host.shadowRoot;
var rows=[];
for(var i=0;i<10;i++){
  var sel=sr.querySelector('[data-field-id="rubrics-row-'+i+'-select"]');
  rows.push(sel?sel.textContent.trim().replace(/\s+/g,' ').slice(0,40):'row'+i+' none');
}
// also count 已完成 markers in rubric section
var sec=sr.textContent.match(/已完成/g);
window.__probe7=JSON.stringify({rows:rows,doneCount:sec?sec.length:0});
})()
