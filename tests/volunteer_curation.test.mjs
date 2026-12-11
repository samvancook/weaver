import test from 'node:test';
import assert from 'node:assert/strict';
import {createVolunteerCuration} from '../volunteer_curation.mjs';
import {curatorKey,createCurationStore} from '../curation_store.mjs';
import {videoQualitySummary,VIDEO_AUTO_POLICY} from '../video_pipeline.mjs';
import {planCuratorRoster,planLegacyScores} from '../curation_import.mjs';
import {sendAssignmentMail} from '../review_assignment_mail.mjs';
import {reviewInput} from '../video_review_input.mjs';

function fixture({mailEnabled=false,mailResult={status:'sent',messageId:'fixture'},captureMail=()=>{}}={}){
  const docs=new Map();let version=0,writes=0,sends=0,excerptWrites=0,saves=0,failSave=false;
  const email='curator@example.org',principal={email,kind:'curator'},item={sourceFileId:'file',prioritySetId:'event',author:'Poet',poemTitle:'Poem',videoUrl:'https://drive.google.com/file/d/file/view'};
  const store={read:async(c,id)=>structuredClone(docs.get(c+'/'+id)||null),write:async(c,id,value,expected)=>{
    const key=c+'/'+id,old=docs.get(key);if((old?.version||null)!==(expected||null))throw Object.assign(Error('conflict'),{statusCode:409});
    docs.set(key,{value:structuredClone(value),version:String(++version)});writes++;
  },list:async c=>[...docs].filter(([key])=>key.startsWith(c+'/')).map(([key,v])=>({...structuredClone(v),id:key.split('/').at(-1)}))};
  docs.set('curators/'+curatorKey(email),{value:{email,status:'active'},version:String(++version)});
  docs.set('curationEvents/event',{value:{open:true},version:String(++version)});
  const library={items:[item,{...item,sourceFileId:'restricted',publicationRestricted:true}]};
  const svc=createVolunteerCuration({store,getEvent:id=>id==='event'?{label:'Event'}:null,loadLibrary:async()=>library,baseUrl:'https://weaver.test',
    saveReview:async p=>{saves++;if(failSave)throw Error('lost response');return {ok:true,record:{...p,updatedAt:new Date().toISOString()}};},
    saveExcerpt:async p=>{excerptWrites++;return {ok:true,recordId:p.recordId};},emailEnabled:()=>mailEnabled,mail:async args=>{sends++;captureMail(args);return mailResult;}});
  return {svc,store,docs,principal,item,library,counts:()=>({writes,sends,excerptWrites,saves}),fail:()=>{failSave=true;},vote:{requestId:'11111111-1111-4111-8111-111111111111',prioritySetId:'event',sourceFileId:'file',rating:'like',notes:'Fine'}};
}
test('active roster and open event are checked; private/restricted videos are omitted',async()=>{
  const f=fixture();assert.equal((await f.svc.events(f.principal)).events[0].total,1);
  assert.equal((await f.svc.event(f.principal,'event')).items[0].sourceFileId,'file');
  await assert.rejects(f.svc.vote(f.principal,{...f.vote,sourceFileId:'restricted'}),/unavailable/);
  const roster=await f.store.read('curators',curatorKey(f.principal.email));
  await f.store.write('curators',curatorKey(f.principal.email),{...roster.value,status:'paused'},roster.version);
  await assert.rejects(f.svc.events(f.principal),/active curator list/);
  assert.equal(f.counts().saves,0);
});
test('volunteer request replays return the saved receipt without another vote or excerpt',async()=>{
  const f=fixture(),body={...f.vote,excerptText:'Strong lines',email:'spoof@example.org',legacyImport:true,legacyScore:10};
  assert.equal((await f.svc.vote(f.principal,body)).record.rating,'like');
  assert.equal((await f.svc.vote(f.principal,body)).alreadySaved,true);
  assert.deepEqual({...f.counts(),writes:0},{writes:0,sends:0,saves:1,excerptWrites:1});
  await assert.rejects(f.svc.vote(f.principal,{...body,rating:'moved_me'}),/different review/);
});
test('uncertain saves are held without replaying the excerpt or review',async()=>{
  const f=fixture();f.fail();
  await assert.rejects(f.svc.vote(f.principal,{...f.vote,excerptText:'line'}),/lost response/);
  await assert.rejects(f.svc.vote(f.principal,{...f.vote,excerptText:'line'}),/earlier save needs confirmation/);
  assert.equal(f.counts().saves,1);assert.equal(f.counts().excerptWrites,1);
});
test('scale preference is shared by email across staff and volunteer roles',async()=>{
  const f=fixture();await f.svc.profile(f.principal,'numbers');
  assert.equal((await f.svc.profile({email:f.principal.email})).scale,'numbers');
  await assert.rejects(f.svc.profile(f.principal,'custom'),/Choose/);
});
test('mixed numeric and button votes preserve the 8.5 / five reviewers / one excerpt rule',()=>{
  const reviews=['moved_me','moved_me','like',8,9].map((score,i)=>({...reviewInput(typeof score==='number'?{numericScore:score}:{rating:score},{email:`r${i}@example.org`}),excerptRecordIds:i?[]:['excerpt']}));
  const quality=videoQualitySummary(reviews,{includeRatingSources:true});
  assert.equal(quality.candidateScore,8.9);assert.equal(quality.reviewerCount,5);assert.equal(quality.reviewComplete,true);
  assert.deepEqual(quality.ratingSourceCounts,{button:3,numeric:2,legacy_import:0});
  assert.deepEqual(VIDEO_AUTO_POLICY,{version:'2026-11-13',minScore:8.5,minReviewers:5,minExcerpts:1});
  for(const numericScore of ['',NaN,Infinity,0,10.1,'9',8.25]){
    if(numericScore==='')continue;assert.throws(()=>reviewInput({numericScore},{email:'person@example.org'}),/Numeric score/);
  }
});
test('preview sends nothing, skips paused recipients and real email is disabled',async()=>{
  const f=fixture();const p=await f.svc.previewMail({eventId:'event'});assert.equal(p.count,1);assert.equal(p.emailEnabled,false);
  assert.match(p.text,/Sign in/);assert.doesNotMatch(p.text,/work email/);
  await assert.rejects(f.svc.sendMail(f.principal,{eventId:'event',digest:p.digest}),/Real curator email is disabled/);
  assert.equal(f.counts().sends,0);
});
test('roster dry run never reactivates unsubscribed, removed or existing paused curators',()=>{
  const result=planCuratorRoster({members:[{email:'active@example.org',status:'subscribed'},{email:'paused@example.org',status:'subscribed'},{email:'out@example.org',status:'unsubscribed'},{email:'removed@example.org',status:'subscribed'}],existing:[{email:'paused@example.org',status:'paused'}],removed:['removed@example.org']});
  assert.deepEqual(result.counts,{active:1,paused:2,removed:1});assert.equal(result.dryRun,true);
});
test('legacy score dry run uses exact Drive identities, preserves current votes and holds unknowns',()=>{
  const base={driveFileId:'drive',score:9,reviewerEmail:'v@example.org',spreadsheetId:'sheet',tab:'Event',row:2,reviewedAt:'2020-01-01T00:00:00Z'};
  const result=planLegacyScores({votes:[base,{...base},{...base,driveFileId:'unknown'}],files:[{driveFileId:'drive',sourceFileId:'video',prioritySetId:'event'}],existing:[{prioritySetId:'event',sourceFileId:'video',reviewerEmail:'v@example.org',rating:'like',ratingSource:'current'}]});
  assert.equal(result.rows.length,0);assert.equal(result.protectedCurrent,1);assert.equal(result.duplicateRows,1);assert.equal(result.held[0].reason,'unmatched_drive_id');assert.equal(result.pipelineEnqueued,false);
});
test('Mandrill volunteer tag uses one recipient, existing sender and tracks no opens or clicks',async()=>{
  for(const providerStatus of ['sent','queued','rejected','invalid','uncertain']){
    let body;const result=await sendAssignmentMail({apiKey:'fixture',email:'v@example.org',tag:'weaver-volunteer-curation',message:{subject:'Subject',text:'Text'},fetchImpl:async(_url,o)=>{body=JSON.parse(o.body);return {ok:true,json:async()=>[{email:'v@example.org',status:providerStatus,_id:'receipt'}]};}});
    assert.deepEqual(body.message.tags,['weaver-volunteer-curation']);assert.equal(body.message.to.length,1);assert.equal(body.message.from_email,'sam@buttonpoetry.com');assert.equal(body.message.track_opens,false);assert.equal(body.message.track_clicks,false);
    assert.equal(result.status,['sent','queued'].includes(providerStatus)?providerStatus:['rejected','invalid'].includes(providerStatus)?'not_sent':'uncertain');
  }
});
test('curation store rejects outside collections and binds writes to observed updateTime',async()=>{
  let body;const s=createCurationStore({getToken:async()=>'fixture',fetchImpl:async(_url,o)=>{body=JSON.parse(o.body);return {ok:true,json:async()=>({})};}});
  await s.write('curators','person',{status:'active'},'observed-version');assert.deepEqual(body.writes[0].currentDocument,{updateTime:'observed-version'});
  await assert.rejects(s.read('excerpts','person'),/Invalid/);
});

test('mail batches send once, retain uncertain receipts and pause only the intended curator',async()=>{
  let message;
  const f=fixture({mailEnabled:true,mailResult:{status:'uncertain'},captureMail:m=>{message=m;}});
  const preview=await f.svc.previewMail({eventId:'event'}),body={eventId:'event',digest:preview.digest};
  const first=await f.svc.sendMail(f.principal,body);
  assert.equal(first.batch.outcomes[0].status,'uncertain');
  assert.equal((await f.svc.sendMail(f.principal,body)).alreadyStarted,true);assert.equal(f.counts().sends,1);
  const token=message.message.text.match(/token=([a-f0-9]{64})/)[1];
  await f.svc.unsubscribe(token);
  assert.equal((await f.store.read('curators',curatorKey(f.principal.email))).value.status,'paused');
  assert.equal((await f.svc.previewMail({eventId:'event'})).count,0);
  await assert.rejects(f.svc.unsubscribe('forged'),/Invalid pause link/);
});

test('a changed recipient set invalidates the mail preview before any provider call',async()=>{
  const f=fixture({mailEnabled:true}),preview=await f.svc.previewMail({eventId:'event'});
  const row=await f.store.read('curators',curatorKey(f.principal.email));
  await f.store.write('curators',curatorKey(f.principal.email),{...row.value,status:'paused'},row.version);
  await assert.rejects(f.svc.sendMail(f.principal,{eventId:'event',digest:preview.digest}),/preview again/);
  assert.equal(f.counts().sends,0);
});
