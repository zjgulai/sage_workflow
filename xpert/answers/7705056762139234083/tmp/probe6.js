(function(){
var host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
var sr=host.shadowRoot;
var sel=[...sr.querySelectorAll('[data-field-id$=-select].is-selected')].map(e=>e.getAttribute('data-field-id'));
var num=sr.querySelectorAll('[data-field-id$=-numeric-tolerance]').length;
var bnd=sr.querySelectorAll('[data-field-id$=-alternative-boundary]').length;
var tog=sr.querySelectorAll('[data-field-id$=-numeric-toggle]').length;
window.__probe6=JSON.stringify({sel:sel,num:num,bnd:bnd,tog:tog,fix:window.__rubFix?window.__rubFix.steps.length:-1});
})()
