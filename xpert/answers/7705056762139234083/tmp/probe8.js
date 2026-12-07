(function(){
var host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
var sr=host.shadowRoot;
function st(fid){var e=sr.querySelector('[data-field-id="'+fid+'"]');if(!e)return null;if(e.type==='checkbox'||e.type==='radio')return e.checked;return (e.value||'').length}
window.__probe8=JSON.stringify({
 diff:st('difficulty-radio-group-option-medium'),
 net:st('need-internet-radio-group-option-no'),
 tl:st('internet-time-limited-radio-group-option-no'),
 abil:st('task-skill-ability-option-4'),
 prompt:st('prompt-text-textarea'),
 steps:st('ideal-steps-textarea'),
 golden:st('golden-response-textarea'),
 note1:st('long-attachment-necessity-note-1-textarea'),
 note2:st('long-attachment-necessity-note-textarea')
});
})()
