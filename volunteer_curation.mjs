import {createHash,randomBytes} from 'node:crypto';
import {curatorKey} from './curation_store.mjs';
import {reviewInput} from './video_review_input.mjs';

const fail=(message,statusCode=400)=>{throw Object.assign(Error(message),{statusCode});};
const digest=v=>createHash('sha256').update(JSON.stringify(v)).digest('hex');
export function createVolunteerCuration({store,loadLibrary,getEvent,saveReview,saveExcerpt,mail,baseUrl,
  emailEnabled=()=>false,now=Date.now}) {
  const iso=()=>new Date(now()).toISOString();
  async function member(principal){
    const row=await store.read('curators',curatorKey(principal.email));
    if(row?.value.email!==principal.email||row.value.status!=='active')fail('You are not on the active curator list. Contact Button Poetry.',403);
    return row;
  }
  async function profile(principal,change){
    const id=curatorKey(principal.email),old=await store.read('reviewerPreferences',id);
    if(change!==undefined){
      if(!['buttons','numbers'].includes(change))fail('Choose buttons or numbers');
      await store.write('reviewerPreferences',id,{email:principal.email,scale:change,updatedAt:iso()},old?.version);
    }
    return {ok:true,email:principal.email,scale:change||old?.value.scale||'buttons'};
  }
  async function allowedEvent(principal,id){
    await member(principal);
    const config=await store.read('curationEvents',id);
    if(!getEvent(id)||!config?.value.open)fail('This event is not open for curation',403);
    return config.value;
  }
  const visibleItems=library=>(library.items||[]).filter(item=>!item.publicationRestricted&&!item.videoReleaseStatus);
  const publicItem=item=>({sourceFileId:item.sourceFileId,prioritySetId:item.prioritySetId,title:item.poemTitle||item.sourceFileName,
    author:item.author||'',videoUrl:item.videoUrl,review:item.review?{rating:item.review.rating,ratingSource:item.review.ratingSource,
      numericScore:item.review.numericScore??null,notes:item.review.notes||'',updatedAt:item.review.updatedAt}:null});
  async function event(principal,id){
    await allowedEvent(principal,id);
    const library=await loadLibrary(principal.email,id),items=visibleItems(library);
    return {ok:true,id,label:getEvent(id).label,items:items.map(publicItem),total:items.length,reviewed:items.filter(i=>i.review?.rating).length};
  }
  async function events(principal){
    await member(principal);
    const configs=await store.list('curationEvents'),rows=[];
    for(const config of configs.filter(c=>c.value.open&&getEvent(c.id))){
      const e=await event(principal,config.id);rows.push({id:e.id,label:e.label,total:e.total,reviewed:e.reviewed,url:`${baseUrl}/curate?event=${encodeURIComponent(e.id)}`});
    }
    return {ok:true,events:rows};
  }
  async function rateLimit(email){
    const id=curatorKey(email),old=await store.read('curationRateLimits',id),value=old?.value;
    const same=value&&now()-value.startedAt<60000;
    if(same&&value.count>=30)fail('Please wait a minute before saving more reviews',429);
    await store.write('curationRateLimits',id,{startedAt:same?value.startedAt:now(),count:same?value.count+1:1},old?.version);
  }
  async function vote(principal,body){
    await allowedEvent(principal,body.prioritySetId);
    const input=reviewInput(body,principal);
    if(!/^[a-f0-9-]{36}$/.test(body.requestId||''))fail('A review request identifier is required');
    const excerpt=String(body.excerptText||'').trim();
    if(excerpt.length>10000)fail('Excerpt is too long');
    const attemptId=digest([principal.email,body.requestId]),fingerprint=digest({input,excerpt}),prior=await store.read('curationVoteAttempts',attemptId);
    if(prior){
      if(prior.value.fingerprint!==fingerprint)fail('This request identifier belongs to a different review',409);
      if(prior.value.status==='saved')return {ok:true,record:prior.value.record,alreadySaved:true};
      fail('The earlier save needs confirmation. Do not submit it again; contact Button Poetry.',409);
    }
    const library=await loadLibrary(principal.email,input.prioritySetId),item=visibleItems(library).find(i=>i.sourceFileId===input.sourceFileId);
    if(!item)fail('This video is unavailable for volunteer curation',403);
    delete input.excerptRecordId;
    for(const field of ['author','poemTitle','bookTitle','eventName'])input[field]=item[field]||'';
    if(excerpt&&(!item.author||!item.poemTitle))fail('This video needs title/author metadata before adding an excerpt. You can save the rating without an excerpt.');
    await rateLimit(principal.email);
    const started={id:attemptId,requestId:body.requestId,reviewerEmail:principal.email,fingerprint,status:'saving',createdAt:iso()};
    await store.write('curationVoteAttempts',attemptId,started);
    // No blind replay after an uncertain sheet/storage response. An existing
    // attempt stays held; the verified review itself remains one per person.
    if(excerpt){
      const saved=await saveExcerpt({...item,email:principal.email,quote:excerpt,recordId:`weaver:curator:${attemptId}`});
      if(!saved?.ok||!saved.recordId)fail('Excerpt save needs confirmation; do not submit again',409);
      input.excerptRecordId=saved.recordId;
    }
    const result=await saveReview(input);
    if(!result?.ok||!result.record)fail('Review save needs confirmation; do not submit again',409);
    const claimed=await store.read('curationVoteAttempts',attemptId);
    await store.write('curationVoteAttempts',attemptId,{...started,status:'saved',record:publicItem({review:result.record}).review,updatedAt:iso()},claimed.version);
    return {ok:true,record:publicItem({review:result.record}).review};
  }
  async function setEvent(actor,id,open){
    if(!getEvent(id)||typeof open!=='boolean')fail('Choose a known event and open/closed state');
    const old=await store.read('curationEvents',id);
    await store.write('curationEvents',id,{id,open,updatedBy:actor.email,updatedAt:iso()},old?.version);
    return {ok:true,id,open,url:`${baseUrl}/curate?event=${encodeURIComponent(id)}`};
  }
  async function previewMail({eventId,kind='new_event'}){
    if(!getEvent(eventId)||!['new_event','reminder','thank_you'].includes(kind))fail('Choose an event and message type');
    const config=await store.read('curationEvents',eventId);
    if(!config?.value.open)fail('Open the event for curation before preparing an email');
    const recipients=(await store.list('curators')).filter(r=>r.value.status==='active').map(r=>r.value.email).sort();
    const label=getEvent(eventId).label,url=`${baseUrl}/curate?event=${encodeURIComponent(eventId)}`;
    const subject=kind==='thank_you'?`Thank you for curating ${label}`:kind==='reminder'?`Reminder: curate ${label}`:`New videos to curate: ${label}`;
    const text=`${kind==='thank_you'?'Thank you for reviewing these videos.':'Please watch the videos and save your rating.'}\n\n${label}\nSign in with your curator account:\n${url}\n\nYour saved rating can be updated. Excerpts are optional.\n\nPause curator emails: {{unsubscribeUrl}}\n\nButton Poetry`;
    const spec={eventId,kind,recipients,subject,text};
    return {ok:true,previewOnly:true,count:recipients.length,subject,text,digest:digest(spec),emailEnabled:emailEnabled()};
  }
  async function sendMail(actor,body){
    if(!emailEnabled())fail('Real curator email is disabled. Preview only until Sam approves a controlled first send.',403);
    const preview=await previewMail(body);
    if(body.digest!==preview.digest)fail('The recipients or message changed; preview again',409);
    const id=preview.digest,existing=await store.read('curationMailBatches',id);
    if(existing)return {ok:true,alreadyStarted:true,batch:existing.value};
    const recipients=(await store.list('curators')).filter(r=>r.value.status==='active').map(r=>r.value.email).sort();
    let batch={id,eventId:body.eventId,kind:body.kind||'new_event',createdBy:actor.email,createdAt:iso(),outcomes:recipients.map(email=>({email,status:'pending'}))};
    await store.write('curationMailBatches',id,batch);
    for(const row of batch.outcomes){
      const current=await store.read('curators',curatorKey(row.email));
      if(current?.value.status!=='active'){row.status='skipped';}
      else {
        const token=randomBytes(32).toString('hex');
        await store.write('curatorUnsubscribes',curatorKey(token),{email:row.email,createdAt:iso()});
        row.status='sending';
        const claimed=await store.read('curationMailBatches',id);
        await store.write('curationMailBatches',id,batch,claimed.version);
        // Durable sending state precedes provider call. Uncertain outcomes are
        // never automatically retried, including after a process restart.
        const outcome=await mail({email:row.email,message:{subject:preview.subject,text:preview.text.replace('{{unsubscribeUrl}}',`${baseUrl}/curate/unsubscribe?token=${token}`)}});
        Object.assign(row,outcome);
      }
      const version=await store.read('curationMailBatches',id);
      await store.write('curationMailBatches',id,batch,version.version);
    }
    return {ok:true,batch};
  }
  async function unsubscribe(token){
    if(!/^[a-f0-9]{64}$/.test(token||''))fail('Invalid pause link');
    const link=await store.read('curatorUnsubscribes',curatorKey(token));
    if(!link)fail('Invalid pause link',404);
    const id=curatorKey(link.value.email),row=await store.read('curators',id);
    if(row?.value.status==='active')await store.write('curators',id,{...row.value,status:'paused',updatedAt:iso()},row.version);
    return {ok:true,message:'Curator emails are paused.'};
  }
  return {member,profile,event,events,vote,setEvent,previewMail,sendMail,unsubscribe};
}
