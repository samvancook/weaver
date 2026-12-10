// Uses the existing admin session and rating UI. Never sends on load/preview.
(function(){
 const $=id=>document.getElementById(id);let preview=null,busy=false;
 const status=t=>$('assign-reviews-status').textContent=t;
 async function api(action,body){const response=await adminFetch('/api/admin/review-assignments/'+action,body?{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)}:{cache:'no-store'});const data=await response.json();if(!response.ok||!data.ok)throw Error(data.error||'Assignment request failed.');return data;}
 const mailLabel=s=>({sent:'Accepted by Mandrill',queued:'Queued by Mandrill',not_sent:'Not sent',sending:'Sending — verify outcome',uncertain:'Delivery uncertain',not_needed:'No email needed'}[s]||'Unknown');
 const input=()=>({eventId:$('assign-reviews-event').value,emails:$('assign-reviews-emails').value,cap:Number($('assign-reviews-cap').value||0)});
 const node=(tag,text)=>{const e=document.createElement(tag);e.textContent=text;return e;};
 function table(headers,rows){const t=document.createElement('table');t.className='video-progress-table';const head=document.createElement('thead'),h=document.createElement('tr');headers.forEach(x=>h.append(node('th',x)));head.append(h);t.append(head);const body=document.createElement('tbody');rows.forEach(row=>{const tr=document.createElement('tr');row.forEach(x=>tr.append(node('td',String(x))));body.append(tr);});t.append(body);return t;}
 function invalidate(){preview=null;$('assign-reviews-commit').hidden=true;$('assign-reviews-preview').replaceChildren();}
 async function action(fn){if(busy)return;busy=true;for(const b of $('assign-reviews').querySelectorAll('button, input, select, textarea'))b.disabled=true;try{await fn();}catch(e){status(e.message);}finally{busy=false;for(const b of $('assign-reviews').querySelectorAll('button, input, select, textarea'))b.disabled=false;}}
 async function progress(){const d=await api('progress');const box=$('assign-reviews-progress');box.replaceChildren();if(!d.batches.length){box.append(node('p','No review assignments yet.'));return;}
  d.batches.forEach(batch=>{box.append(node('h4',batch.label+' — '+batch.createdAt.slice(0,10)));box.append(table(['Reviewer','Assigned','Done','Still open','Covered by others','Removed','Email'],batch.readers.map(r=>[r.email,r.assigned,r.done,r.open,r.covered,r.removed,mailLabel(r.mail.status)])));
   if(batch.readers.some(r=>r.mail.status==='not_sent')){const b=node('button','Send only unsent assignment emails');b.type='button';b.className='button button--secondary';b.onclick=()=>action(async()=>{await api('send-unsent',{batchId:batch.id});await progress();status('Email results refreshed. Queued, sent, sending and uncertain emails were not repeated.');});box.append(b);}
   if(batch.readers.some(r=>['sending','uncertain'].includes(r.mail.status)))box.append(node('p','An email needs delivery verification. It will not be retried automatically.'));
  });
 }
 $('assign-reviews-load').onclick=()=>action(async()=>{invalidate();const d=await api('options');const select=$('assign-reviews-event');select.replaceChildren(new Option('Choose an event',''),...d.events.map(e=>new Option(e.label,e.id)));status(d.mailConfigured?'Choose an event and staff emails, then preview.':'Mandrill is not configured; preview is available, assignment/email is disabled.');await progress();});
 for(const id of ['assign-reviews-event','assign-reviews-emails','assign-reviews-cap'])$(id).addEventListener('input',invalidate);
 $('assign-reviews-plan').onclick=()=>action(async()=>{invalidate();const body=input(),p=await api('preview',body);preview={...body,digest:p.digest};const box=$('assign-reviews-preview');box.replaceChildren(node('p',`${p.assigned} reviews to assign; ${p.unplaced} remaining review slots cannot be placed with this selection. Five independent reviewers per video.`),table(['Reviewer','New video reviews'],p.readers.map(r=>[r.email,r.itemIds.length])));
  for(const n of p.notices){const details=document.createElement('details');details.append(node('summary','Email preview — '+n.email),node('pre',n.subject+'\n\n'+n.text));box.append(details);}
  const b=$('assign-reviews-commit');b.hidden=!p.assigned||!p.mailConfigured;b.textContent='Assign '+p.assigned+' reviews and email '+p.notices.length+(p.notices.length===1?' person':' people');status(p.mailConfigured?'Check the split and email previews. Nothing has been assigned or emailed yet.':'Mandrill is not configured. Nothing has been assigned or emailed.');
 });
 $('assign-reviews-commit').onclick=()=>action(async()=>{if(!preview)return;const body=preview;preview=null;$('assign-reviews-commit').hidden=true;status('Saving assignments and sending emails…');try{const result=await api('commit',body);status(result.alreadyCommitted?'This assignment was already recorded. No emails were repeated.':'Assignments saved. Check each email result below.');}catch(e){status(e.message+' If the request timed out, its outcome is unknown. Load assignment progress before retrying.');}await progress();});
 $('assign-reviews-refresh').onclick=()=>action(progress);
})();
