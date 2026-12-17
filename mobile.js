
'use strict';
(()=>{
 const menu=document.getElementById('mobileMenu'), panel=document.getElementById('dataMenu');
 menu.addEventListener('click',()=>{const open=panel.classList.toggle('open');menu.setAttribute('aria-expanded',String(open));});
 const body=document.getElementById('tbody'),head=document.getElementById('thead');
 function labelRows(){const labels=Array.from(head.querySelectorAll('th'),th=>th.textContent.replace(/ [↑↓]$/,'').trim());for(const row of body.rows){Array.from(row.cells).forEach((cell,i)=>{cell.dataset.label=labels[i]||'';});}}
 new MutationObserver(labelRows).observe(body,{childList:true});
 labelRows();
 document.querySelectorAll('[data-view]').forEach(b=>b.addEventListener('click',()=>{panel.classList.remove('open');menu.setAttribute('aria-expanded','false');}));
 // Safari may ignore viewport zoom restrictions for accessibility.
})();
