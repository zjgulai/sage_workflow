(function(){
var host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
var sr=host.shadowRoot;
var fids=[...sr.querySelectorAll('[data-field-id^=rubrics-row-]')].map(e=>e.getAttribute('data-field-id'));
var rows=[...new Set(fids.map(f=>(f.match(/rubrics-row-(\d+)/)||[])[1]).filter(Boolean))];
var sel=[...sr.querySelectorAll('[data-field-id$=-select].is-selected')].map(e=>e.getAttribute('data-field-id'));
window.__probe=JSON.stringify({rowsWithFields:rows,selected:sel,total:fids.length});
})()
