(function(){
var host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
var sr=host.shadowRoot;
var o={sel:null,fields:{}};
var sel=[...sr.querySelectorAll('[data-field-id$=-select].is-selected')][0];
if(sel)o.sel=sel.getAttribute('data-field-id');
var m=o.sel&&o.sel.match(/row-(\d+)/);
if(m){var i=m[1];
 ['core-scoring-point','passing-criteria','professional-judgment','evidence-source','numeric-tolerance','alternative-boundary','failure-candidates'].forEach(k=>{
   var e=sr.querySelector('[data-field-id="rubrics-row-'+i+'-'+k+'"]');
   o.fields[k]=e?(e.value||'').slice(0,25):-1;
 });
 var tr=sr.querySelector('[data-field-id="rubrics-row-'+i+'-type-required"]');
 var tb=sr.querySelector('[data-field-id="rubrics-row-'+i+'-type-bonus"]');
 o.typeReq=tr?tr.checked:null;o.typeBonus=tb?tb.checked:null;
}
window.__probe4=JSON.stringify(o);
})()
