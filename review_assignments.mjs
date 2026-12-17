// Planning/progress adapted from PP functions/read-assignments.js,
// blob cf286353487c141cc5c00a2dc8575f28c009c440 (Assign reads / PR506).
// Weaver retains its own reviews, five-reviewer policy and release gates.
import {createHash} from 'node:crypto';
export const REVIEW_TARGET=5;
function notificationMode(body){if(body.sendEmail!==undefined&&typeof body.sendEmail!=='boolean')throw Error('Email notification must be true or false.');return body.sendEmail===true?'email':'none';}
const hash=v=>createHash('sha256').update(JSON.stringify(v)).digest('hex');
export function normalizeReaders(input,allowedDomains=['buttonpoetry.com']) {
 const values=Array.isArray(input)?input:String(input||'').split(/[\s,;]+/);
 const emails=[...new Set(values.map(v=>String(v).trim().toLowerCase()).filter(Boolean))].sort();
 if(!emails.length||emails.length>20||emails.some(e=>e.length>254||! /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)||!allowedDomains.includes(e.split('@')[1])))throw Error('Choose 1–20 staff email addresses in the configured work domains.');
 return emails;
}
export function planAssignments({eventId,label,items,readers,cap=0,reservations={},revision='',notificationMode='none'}) {
 if(!Number.isInteger(cap)||cap<0||cap>200)throw Error('Per-person cap must be a whole number from 0 to 200.');
 const plan=readers.map(email=>({email,itemIds:[]}));let unplaced=0;
 const eligible=items.filter(x=>!x.restricted&&!x.sent&&x.voters.length<REVIEW_TARGET).sort((a,b)=>a.voters.length-b.voters.length||a.id.localeCompare(b.id));
 const pendingKeys=new Set();for(const x of eligible)for(const [key,r] of Object.entries(reservations))if(r.eventId===eventId&&r.fileId===x.id&&!x.voters.includes(r.email))pendingKeys.add(key);
 const keyFor=(id,email)=>hash([eventId,id,email]);
 const pendingFor=x=>[...pendingKeys].filter(k=>reservations[k].fileId===x.id).length;
 for(const row of eligible){const need=Math.max(0,REVIEW_TARGET-row.voters.length-pendingFor(row));let placed=0;
  for(let n=0;n<need;n++){let best=-1;for(let i=0;i<readers.length;i++){
   if((cap&&plan[i].itemIds.length>=cap)||row.voters.includes(readers[i])||pendingKeys.has(keyFor(row.id,readers[i]))||plan[i].itemIds.includes(row.id))continue;
   if(best<0||plan[i].itemIds.length<plan[best].itemIds.length)best=i;
  }if(best<0)break;plan[best].itemIds.push(row.id);placed++;}unplaced+=need-placed;
 }
 const assigned=plan.reduce((n,r)=>n+r.itemIds.length,0);if(assigned>500)throw Error('Limit each assignment batch to 500 reviews. Use a per-person cap.');
 const snapshot=items.map(x=>[x.id,[...x.voters].sort(),Boolean(x.restricted),Boolean(x.sent),x.title||'',x.author||'']).sort((a,b)=>a[0].localeCompare(b[0]));
 const digest=hash({eventId,label,readers,cap,revision,notificationMode,snapshot,reservations,plan});
 return {eventId,label,target:REVIEW_TARGET,notificationMode,cap,readers:plan,assigned,unplaced,digest,items:eligible.map(x=>({id:x.id,title:x.title,author:x.author,reviews:x.voters.length,pending:pendingFor(x)}))};
}
export function assignmentProgress(batch,items,baseUrl) {
 const byId=new Map(items.map(x=>[x.id,x]));
 return batch.readers.map(reader=>{const result={email:reader.email,assigned:reader.itemIds.length,done:0,open:0,covered:0,removed:0,mail:reader.mail||{status:'not_sent'},items:[]};
  for(const id of reader.itemIds){const item=byId.get(id);const state=item?.voters.includes(reader.email)?'done':!item||item.restricted||item.sent?'removed':item.voters.length>=REVIEW_TARGET?'covered':'open';result[state]++;result.items.push({id,title:item?.title||'',author:item?.author||'',state});}if(baseUrl)result.remainingLinks=assignmentLinks(baseUrl,batch.eventId,result.items.filter(x=>x.state==='open').map(x=>x.id));return result;});
}
export function assignmentLinks(base,eventId,ids){const links=[];for(let i=0;i<ids.length;i+=50){const u=new URL('/',base);u.searchParams.set('videoSet',eventId);u.searchParams.set('reviewFiles',ids.slice(i,i+50).join(','));links.push(u.href);}return links;}
export function assignmentMessage({label,itemIds,base,eventId}){return {subject:`Weaver: ${itemIds.length} video review${itemIds.length===1?'':'s'} assigned to you`,text:[`You have ${itemIds.length} video reviews from ${label}.`,'','Sign in with the work account that received this assignment. Watch each assigned video and save your rating. Each video needs five independent reviewers; updating an existing rating does not add a reviewer.','Excerpts are optional when saving a rating. Collect a strong excerpt if the video still needs one.','',...assignmentLinks(base,eventId,itemIds),'','These are review assignments. Saving a rating can advance eligible content under the existing 8.5/five-reviewer rule and unchanged release gates. It does not schedule or publish anything.','','Questions? Reply to this email.','Button Poetry'].join('\n')};}
export function createAssignmentService({store,getItems,getEvent,mail,mailConfigured,baseUrl,allowedDomains}){
 async function context(eventId){if(!/^[a-zA-Z0-9][\w-]{0,119}$/.test(eventId||'')||!getEvent(eventId))throw Error('Choose an existing Weaver event.');const [state,items]=await Promise.all([store.state(),getItems(eventId)]);return {state,items};}
 async function preview(body){const {state,items}=await context(body.eventId);const p=planAssignments({eventId:body.eventId,label:getEvent(body.eventId).label,items,readers:normalizeReaders(body.emails,allowedDomains),cap:Number(body.cap||0),reservations:state.value.reservations||{},revision:state.version||'',notificationMode:notificationMode(body)});return {...p,mailConfigured:mailConfigured(),notices:p.readers.filter(r=>r.itemIds.length).map(r=>({email:r.email,...assignmentMessage({...r,label:p.label,eventId:p.eventId,base:baseUrl})}))};}
 async function deliver(batchId){let batch=await store.batch(batchId);if(!batch)throw Error('Assignment batch unavailable.');
  if(batch.value.notificationMode==='none'||!mailConfigured())return batch;
  const liveItems=await getItems(batch.value.eventId),byId=new Map(liveItems.map(x=>[x.id,x]));
  for(const email of batch.value.readers.filter(r=>r.mail.status==='not_sent').map(r=>r.email)){
   batch=await store.batch(batchId);const reader=batch.value.readers.find(r=>r.email===email);if(reader.mail.status!=='not_sent')continue;
   const openIds=reader.itemIds.filter(id=>{const x=byId.get(id);return x&&!x.restricted&&!x.sent&&!x.voters.includes(email)&&x.voters.length<REVIEW_TARGET;});
   if(!openIds.length){const skipped=structuredClone(batch.value);skipped.readers.find(r=>r.email===email).mail={status:'not_needed',checkedAt:new Date().toISOString()};await store.updateBatch(batchId,skipped,batch.version);continue;}
   const claimed=structuredClone(batch.value);claimed.readers.find(r=>r.email===email).mail={status:'sending',attemptedAt:new Date().toISOString()};
   // No automatic retries or lease takeover. A lost claim acknowledgement never sends.
   try{await store.updateBatch(batchId,claimed,batch.version);}catch{continue;}
   let outcome;try{outcome=await mail({email,message:assignmentMessage({...reader,itemIds:openIds,label:batch.value.label,eventId:batch.value.eventId,base:baseUrl})});}catch{outcome={status:'uncertain'};}
   const current=await store.batch(batchId),next=structuredClone(current.value);next.readers.find(r=>r.email===email).mail={...claimed.readers.find(r=>r.email===email).mail,...outcome,checkedAt:new Date().toISOString()};
   // If this write fails the durable status stays sending, prohibiting duplicate mail.
   await store.updateBatch(batchId,next,current.version);
  }return await store.batch(batchId);
 }
 async function commit(body,actor){if(!/^[a-f0-9]{64}$/.test(body.digest||''))throw Error('Preview the assignment first.');
  const existing=await store.batch(body.digest);if(existing)return {alreadyCommitted:true,batch:existing.value};
  if(notificationMode(body)==='email'&&!mailConfigured())throw Error('Mandrill is not configured. Nothing was assigned or emailed.');
  const {state,items}=await context(body.eventId),p=planAssignments({eventId:body.eventId,label:getEvent(body.eventId).label,items,readers:normalizeReaders(body.emails,allowedDomains),cap:Number(body.cap||0),reservations:state.value.reservations||{},revision:state.version||'',notificationMode:notificationMode(body)});
  if(p.digest!==body.digest){const e=Error('Reviews or assignments changed. Preview again before assigning.');e.statusCode=409;throw e;}if(!p.assigned)throw Error('No reviews can be assigned to these people.');
  const reservations={...state.value.reservations};const byId=new Map(items.map(x=>[x.id,x]));
  for(const [k,r] of Object.entries(reservations)){const item=byId.get(r.fileId);if(r.eventId===p.eventId&&item&&(item.voters.includes(r.email)||item.voters.length>=REVIEW_TARGET))delete reservations[k];}
  const readers=p.readers.filter(r=>r.itemIds.length).map(r=>({...r,mail:{status:p.notificationMode==='email'?'not_sent':'not_requested'}}));
  for(const r of readers)for(const fileId of r.itemIds)reservations[hash([p.eventId,fileId,r.email])]={eventId:p.eventId,fileId,email:r.email,batchId:p.digest};
  if(Object.keys(reservations).length>2000||Buffer.byteLength(JSON.stringify(reservations))>800000)throw Error('Open assignment capacity reached; review existing work before assigning more.');
  const batch={id:p.digest,eventId:p.eventId,label:p.label,target:REVIEW_TARGET,notificationMode:p.notificationMode,createdAt:new Date().toISOString(),createdBy:actor,readers};
  try{await store.createBatch(batch,{reservations},state.version);}catch(e){const found=await store.batch(p.digest);if(found)return {alreadyCommitted:true,batch:found.value};throw e;}
  const result=p.notificationMode==='email'?await deliver(p.digest):await store.batch(p.digest);return {alreadyCommitted:false,batch:result.value};
 }
 async function progress(){const rows=await store.batches();const data=[],cache=new Map();for(const batch of rows){if(!cache.has(batch.eventId))cache.set(batch.eventId,await getItems(batch.eventId));const items=cache.get(batch.eventId);data.push({...batch,readers:assignmentProgress(batch,items,baseUrl)});}return data;}
 async function sendUnsent(id){if(!/^[a-f0-9]{64}$/.test(id||''))throw Error('Choose a valid batch.');return (await deliver(id)).value;}
 return {preview,commit,progress,sendUnsent};
}
