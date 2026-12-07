(function(){
var host=[...document.querySelectorAll('div')].find(d=>d.shadowRoot&&d.shadowRoot.textContent.includes('评分标准'));
var sr=host.shadowRoot;
// attachment chips: look for filename text in shadow root
var txt=sr.textContent;
var chips=['附件01_直播话术记录','附件02_直播内容合规规则','附件03_风险判定口径','附件04_处置SOP','双11第一周直播内容风险识别与处置清单'];
var found=chips.map(c=>({c:c.slice(0,12),has:txt.includes(c)}));
var sel=[...sr.querySelectorAll('[data-field-id$=-select].is-selected')].map(e=>e.getAttribute('data-field-id'));
window.__probe5=JSON.stringify({chips:found,selected:sel});
})()
