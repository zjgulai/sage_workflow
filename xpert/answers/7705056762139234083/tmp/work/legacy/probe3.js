(function(){
var host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
var sr=host.shadowRoot;
var f=['core-scoring-point','passing-criteria','professional-judgment','evidence-source','numeric-tolerance','alternative-boundary','failure-candidates'];
var o={};
f.forEach(k=>{var e=sr.querySelector('[data-field-id="rubrics-row-0-'+k+'"]');o[k]=e?(e.value||'').length:-1});
var t=sr.querySelector('[data-field-id=rubrics-row-0-type-required]');
var b=sr.querySelector('[data-field-id=rubrics-row-0-type-bonus]');
o.typeReq=t?t.checked:null;o.typeBonus=b?b.checked:null;
window.__probe3=JSON.stringify(o);
})()
