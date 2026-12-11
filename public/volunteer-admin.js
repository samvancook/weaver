// Uses the established staff session. Opening/previewing an event sends no mail.
(()=>{
  const $=id=>document.getElementById(id);let busy=false,preview=null;
  const status=text=>{$('curation-event-status').textContent=text;};
  async function api(action,body){
    const r=await adminFetch('/api/admin/curation/'+action,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)}),d=await r.json();
    if(!r.ok||!d.ok)throw Error(d.error||'Curation action failed');return d;
  }
  function invalidate(){preview=null;$('curation-send').hidden=true;$('curation-mail-preview').textContent='';}
  const action=fn=>async()=>{if(busy)return;busy=true;try{await fn();}catch(e){status(e.message);}finally{busy=false;}};
  for(const id of ['assign-reviews-event','curation-message-kind'])$(id).addEventListener('change',invalidate);
  for(const [id,open] of [['curation-open',true],['curation-close',false]])$(id).onclick=action(async()=>{
    invalidate();const eventId=$('assign-reviews-event').value;if(!eventId)throw Error('Choose an event above.');
    const d=await api('events',{eventId,open});status((open?'Open to active curators: ':'Closed to curators: ')+d.url+' · No email sent.');
  });
  $('curation-preview').onclick=action(async()=>{
    invalidate();const body={eventId:$('assign-reviews-event').value,kind:$('curation-message-kind').value};
    const d=await api('mail/preview',body);preview={...body,digest:d.digest};
    $('curation-mail-preview').textContent=`${d.count} active recipients\nSubject: ${d.subject}\n\n${d.text}`;
    $('curation-send').hidden=!d.emailEnabled||!d.count;status(d.emailEnabled?'Preview only. Nothing sent.':'Preview only. Real curator email remains disabled.');
  });
  $('curation-send').onclick=action(async()=>{
    if(!preview)return;const body=preview;invalidate();
    const d=await api('mail/send',body);status(d.alreadyStarted?'This batch already started; nothing was repeated.':d.batch.outcomes.map(r=>`${r.email}: ${r.status}`).join('\n'));
  });
})();
