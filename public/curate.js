import {emailLinkAction} from './curate-auth.js?v=20261211';
const $=id=>document.getElementById(id),status=message=>{$('status').textContent=message;};
let auth,sdk,user,profile,items=[],index=0,rating='',saving=false,uncertain=false;
const query=new URLSearchParams(location.search),requestedEvent=query.get('event')||'';
async function request(path,body){
  const token=await user.getIdToken();
  const r=await fetch(path,{method:body?'POST':'GET',headers:{Authorization:`Bearer ${token}`,'X-Weaver-Session':'curator','Content-Type':'application/json'},...(body?{body:JSON.stringify(body)}:{}),signal:AbortSignal.timeout(45000),cache:'no-store'});
  const data=await r.json();if(!r.ok||!data.ok)throw Error(data.error||'Request failed');return data;
}
function showScale(){const numeric=profile?.scale==='numbers';$('buttons').hidden=numeric;$('number-label').hidden=!numeric;$('scale').textContent=numeric?'Switch to buttons':'Switch to numbers';}
function render(){
  const item=items[index];$('video').hidden=!item;if(!item)return;
  $('title').textContent=[item.author,item.title].filter(Boolean).join(' — ');
  // Only an exact Drive identity is embedded, never arbitrary returned HTML/URLs.
  const id=String(item.videoUrl||'').match(/\/d\/([a-zA-Z0-9_-]+)/)?.[1];
  $('player').src=id?`https://drive.google.com/file/d/${id}/preview`:'about:blank';
  $('open-video').href=id?`https://drive.google.com/file/d/${id}/view`:'#';
  rating=item.review?.rating||'';$('number').value=item.review?.ratingSource==='numeric'?item.review.numericScore:'';
  $('notes').value=item.review?.notes||'';$('excerpt').value='';$('save-status').textContent='';uncertain=false;
  for(const b of $('buttons').querySelectorAll('button'))b.setAttribute('aria-pressed',String(b.dataset.rating===rating));
  $('previous').disabled=index===0;$('next').disabled=index===items.length-1;$('save').disabled=false;showScale();
  $('progress').textContent=`${items.filter(v=>v.review?.rating).length} of ${items.length} reviewed · Video ${index+1} of ${items.length}`;
}
async function loadEvent(){
  if(saving||uncertain)throw Error('Confirm the outstanding save before changing events.');
  $('video').hidden=true;items=[];
  if(!$('event').value)return;
  const e=await request('/api/curate/events/'+encodeURIComponent($('event').value));items=e.items;index=0;
  history.replaceState(null,'','/curate?event='+encodeURIComponent(e.id));render();status(items.length?'Watch each video and save your rating. Excerpts are optional.':'This event has no available videos.');
}
async function start(){
  profile=await request('/api/curate/me');$('identity').textContent=profile.email;
  const result=await request('/api/curate/events');$('event').replaceChildren(new Option('Choose an event',''));
  for(const e of result.events)$('event').add(new Option(`${e.label} · ${e.reviewed}/${e.total}`,e.id));
  $('signin').hidden=true;$('workspace').hidden=false;status(result.events.length?'Choose an event to curate.':'No events are open for curation yet.');
  if(requestedEvent){if(!result.events.some(e=>e.id===requestedEvent))throw Error('This event is not currently open to your curator account.');$('event').value=requestedEvent;await loadEvent();}
}
const handle=fn=>async()=>{try{await fn();}catch(e){status(e.message);}};
$('event').addEventListener('change',handle(loadEvent));
for(const button of $('buttons').querySelectorAll('button'))button.onclick=()=>{rating=button.dataset.rating;for(const b of $('buttons').querySelectorAll('button'))b.setAttribute('aria-pressed',String(b===button));};
$('scale').onclick=handle(async()=>{if(saving||uncertain)throw Error('Finish the outstanding save first.');profile=await request('/api/curate/me',{scale:profile.scale==='numbers'?'buttons':'numbers'});showScale();});
$('previous').onclick=()=>{if(!saving&&!uncertain){index--;render();}};
$('next').onclick=()=>{if(!saving&&!uncertain){index++;render();}};
$('save').onclick=async()=>{
  if(saving||uncertain)return;
  const item=items[index],body={prioritySetId:item.prioritySetId,sourceFileId:item.sourceFileId,notes:$('notes').value,excerptText:$('excerpt').value,requestId:crypto.randomUUID()};
  if(profile.scale==='numbers'){
    if(!$('number').checkValidity()||!$('number').value){$('save-status').textContent='Enter a score from 1 to 10.';return;}body.numericScore=Number($('number').value);
  }else{if(!rating){$('save-status').textContent='Choose a rating.';return;}body.rating=rating;}
  saving=true;$('save').disabled=true;$('save-status').textContent='Saving…';
  try{const result=await request('/api/curate/votes',body);item.review=result.record;$('excerpt').value='';render();$('save-status').textContent='Rating saved. You can update it later.';}
  catch(e){
    // Never replay an uncertain vote/excerpt. Preserve the entry for inspection.
    uncertain=true;$('save-status').textContent=`${e.message}\nYour entry is kept here. Do not resubmit an uncertain save. Reference: ${body.requestId}`;
  }finally{saving=false;$('save').disabled=uncertain;}
};
$('signout').onclick=handle(async()=>{await sdk.signOut(auth);items=[];$('workspace').hidden=true;$('signin').hidden=false;status('Signed out.');});
async function init(){
  if(location.pathname==='/curate/unsubscribe'){
    $('pause').hidden=false;status('Email preferences');$('pause-confirm').onclick=handle(async()=>{
      const r=await fetch('/api/curate/unsubscribe',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({token:query.get('token')})});const d=await r.json();if(!r.ok)throw Error(d.error);status(d.message);$('pause').hidden=true;
    });return;
  }
  const config=await (await fetch('/api/curate/config',{cache:'no-store'})).json();
  if(!config.ok||!config.enabled){status('Volunteer sign-in is being prepared. Please check back with Button Poetry.');return;}
  const app=await import('https://www.gstatic.com/firebasejs/11.10.0/firebase-app.js');
  sdk=await import('https://www.gstatic.com/firebasejs/11.10.0/firebase-auth.js');auth=sdk.getAuth(app.initializeApp(config.firebase));
  let completingEmailLink=sdk.isSignInWithEmailLink(auth,location.href);
  $('signin').hidden=false;$('google').disabled=!config.providers.includes('google.com');$('magic').disabled=!config.emailSignInEnabled&&!completingEmailLink;
  $('email-status').textContent=config.emailLinkConfigured&&!config.emailSignInEnabled?'Email-link sign-in is configured. Sending new sign-in emails is paused.':'';
  $('google').onclick=handle(()=>sdk.signInWithPopup(auth,new sdk.GoogleAuthProvider()));
  $('magic').onclick=handle(async()=>{
    if(!config.emailLinkConfigured)throw Error('Email-link sign-in is not configured yet.');
    const result=await emailLinkAction({sdk,auth,email:$('email').value,href:location.href,origin:location.origin,eventId:requestedEvent,sendingEnabled:config.emailSignInEnabled});
    if(result.kind==='completed'){completingEmailLink=false;history.replaceState(null,'',result.cleanUrl);$('magic').disabled=!config.emailSignInEnabled;}
    else status('Check your email for the sign-in link.');
  });
  if(completingEmailLink){$('magic').textContent='Complete email sign-in';status('Enter the email that received this link to finish signing in.');}
  sdk.onAuthStateChanged(auth,async value=>{user=value;if(!user){$('workspace').hidden=true;$('signin').hidden=false;status(completingEmailLink?'Enter the email that received this link to finish signing in.':'Sign in with your registered curator account.');return;}
    try{await start();}catch(e){$('workspace').hidden=true;status(e.message);}
  });
}
init().catch(e=>status('Unable to load curation: '+e.message));
