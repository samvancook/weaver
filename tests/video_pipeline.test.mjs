import test from 'node:test';import assert from 'node:assert/strict';
import {VIDEO_AUTO_POLICY,videoQualitySummary,localVideoPipelineState,applyVideoPipelineReceiver,publicVideoPipelineState,advanceVideoPipeline,videoPipelineKey} from '../video_pipeline.mjs';
import {verifyVideoPipelineCaller,VIDEO_PIPELINE_AUDIENCE,VIDEO_PIPELINE_SERVICE_ACCOUNT} from '../video_pipeline_auth.mjs';
const now=Date.parse('2026-11-13T16:00:00Z');
test('held states distinguish opt-out, review-only intake and saved curation decisions without clearing holds',()=>{
 const base={prioritySetId:'event',sourceFileId:'file',videoRecordId:'weaver:video:file',reviewCount:3,baseScore:10,excerptRecordIds:['one'],sourceMediaType:'FV'};
 for(const [patch,pattern]of [[{releaseStatus:'opted_out'},/opted out/],[{releaseStatus:'inventory_curation_only'},/2 more independent reviews/],[{gate:{decision:'hold'}},/Curation hold/],[{gate:{decision:'reject'}},/Rejected/]]){
  const state=localVideoPipelineState({...base,...patch},{},now);
  assert.equal(state.stage,'held');assert.equal(state.calendarReady,false);assert.match(state.message,pattern);
 }
});
const c={prioritySetId:'event',sourceFileId:'fv',videoRecordId:'weaver:video:root',sourceEvent:'Event',author:'Poet',poemTitle:'Poem',baseScore:8.5,reviewCount:5,excerptRecordIds:['caption-source'],sourceMediaType:'FV',requiresManualIdentityReview:false};
const received={receiver:{received:true,sourceRecordId:c.videoRecordId,canonicalVideoId:'canonical',media:{durableCopyStatus:'verified',storageMode:'durable',durableByteCount:100,durableChecksum:'hash'},review:{reviewCount:5,selectedExcerptIdCount:1}}};
const ready={schemaVersion:'1',canonicalVideoId:'canonical',sourceRecordId:c.videoRecordId,checkedAt:new Date(now).toISOString(),media:{status:'verified',assetId:'asset',outputFileId:'output',mode:'durable',verifiedAt:new Date(now).toISOString()},caption:{status:'approved',canonicalExcerptId:'EXC',fingerprint:'text-fingerprint',approvedAt:new Date(now).toISOString()}};
test('five independent valid current reviews and 8.5 qualify; excerpts add no score',()=>{
 const reviews=Array.from({length:5},(_,i)=>({reviewerEmail:`r${i}@x`,rating:i<2?'moved_me':'like',updatedAt:'2026-11-13',excerptRecordIds:i===0?['one']:[]}));
 assert.deepEqual(videoQualitySummary(reviews),{reviewerCount:5,excerptCount:1,candidateScore:8.5,reviewComplete:true});
 assert.equal(videoQualitySummary([...reviews,{...reviews[0],reviewerEmail:'R0@X'}]).reviewerCount,5);
 assert.equal(videoQualitySummary([...reviews,{...reviews[0],rating:'dislike',updatedAt:'2026-11-14'}]).candidateScore,7);
 assert.equal(videoQualitySummary(reviews.map(r=>({...r,rating:'invalid'}))).reviewerCount,0);
 assert.equal(VIDEO_AUTO_POLICY.minScore,8.5);
});
test('qualification respects reviewer minimum, score, excerpt, editing, identity, restrictions and holds',()=>{
 assert.equal(localVideoPipelineState(c).stage,'ready');
 for(const [patch,stage]of [[{reviewCount:4},'awaiting_reviews'],[{baseScore:8.49},'below_threshold'],[{excerptRecordIds:[]},'needs_excerpt'],[{sourceMediaType:'OM'},'needs_editing'],[{requiresManualIdentityReview:true},'needs_identity'],[{publicationRestricted:true},'held'],[{gate:{decision:'hold'}},'held'],[{sourceMediaType:'OM',gate:{decision:'send_to_editing'}},'needs_editing'],[{sourceMediaType:'unknown'},'needs_media_classification'],[{gate:{decision:'send_to_editing'}},'needs_editing_decision']])assert.equal(localVideoPipelineState({...c,...patch}).stage,stage);
});
test('receiver acceptance, media completion and approved caption are separate positive gates',()=>{
 const state=localVideoPipelineState(c,{},now);
 assert.equal(applyVideoPipelineReceiver(state,c,{receiver:{...received.receiver,media:{durableCopyStatus:'queued'}}},now).stage,'media_pending');
 assert.equal(applyVideoPipelineReceiver(state,c,received,now).stage,'awaiting_pp_readiness');
 const final=applyVideoPipelineReceiver(state,c,{...received,readiness:ready},now);assert.equal(final.calendarReady,true);assert.equal(final.calendarEvidence.captionExcerptId,'EXC');
 for(const patch of [{schemaVersion:'2'},{canonicalVideoId:'wrong'},{sourceRecordId:'wrong'},{caption:{...ready.caption,status:'collected'}},{media:{...ready.media,status:'queued'}},{checkedAt:'2026-11-12'}])assert.equal(applyVideoPipelineReceiver(state,c,{...received,readiness:{...ready,...patch}},now).calendarReady,false);
 assert.equal(applyVideoPipelineReceiver(state,{...c,gate:{decision:'hold'}},{...received,readiness:ready},now).calendarReady,false);
 assert.equal(publicVideoPipelineState(final,now+16*60000).calendarReady,false);
 assert.throws(()=>applyVideoPipelineReceiver(state,c,{receiver:{...received.receiver,sourceRecordId:'wrong'}},now),/source/);
});
test('full progression sends once, then reconciles an existing canonical without replacing its media',async()=>{
 let sends=0;
 const first=await advanceVideoPipeline({candidates:[c],inspect:async()=>({receiver:{...received.receiver,media:{durableCopyStatus:'queued'}}}),deliver:async()=>{sends++;return{ok:true};},now:()=>now});
 assert.equal(first.states[0].stage,'media_pending');assert.equal(sends,1);
 const sent={...c,existingCanonicalVideoId:'canonical',gate:{poetryPleaseHandoff:{status:'sent_to_poetry_please'}}};
 const next=await advanceVideoPipeline({candidates:[sent],previous:first.states,inspect:async()=>({...received,readiness:ready}),deliver:async()=>{throw Error('Never replace an existing canonical');},now:()=>now});
 assert.equal(next.states[0].calendarReady,true);assert.equal(next.sends,0);
 const stale=localVideoPipelineState({...sent,gate:{decision:'hold',poetryPleaseHandoff:{status:'sent_to_poetry_please'}}},next.states[0],now);assert.equal(stale.calendarReady,false);
});
test('unknown send outcomes are rechecked, never blindly replayed; checks are bounded and rotate',async()=>{
 let sends=0;const first=await advanceVideoPipeline({candidates:[c],inspect:async()=>received,deliver:async()=>{sends++;throw Error('timeout');},now:()=>now});assert.equal(first.states[0].stage,'needs_attention');
 const uncertain={...c,gate:{poetryPleaseHandoff:{status:'needs_reconciliation'}}};
 const second=await advanceVideoPipeline({candidates:[uncertain],previous:first.states,inspect:async()=>received,deliver:async()=>{sends++;},now:()=>now});assert.equal(second.states[0].stage,'awaiting_pp_readiness');assert.equal(sends,1);
 const noReceipt=await advanceVideoPipeline({candidates:[uncertain],inspect:async()=>({receiver:{sourceRecordId:c.videoRecordId,received:false}}),deliver:async()=>{throw Error('No replay');},now:()=>now});assert.equal(noReceipt.states[0].stage,'needs_reconciliation');
 const variants=[0,1].map(i=>({...uncertain,sourceFileId:'variant'+i})),prior=variants.map((v,i)=>({...localVideoPipelineState(v,{},now),pipelineId:videoPipelineKey(v),receiverCheckedAt:new Date(now-i*60000).toISOString()}));let checked=[];
 await advanceVideoPipeline({candidates:variants,previous:prior,maxChecks:1,inspect:async v=>{checked.push(v.sourceFileId);return received;},deliver:async()=>{},now:()=>now});assert.deepEqual(checked,['variant1']);
});
test('fresh receiver checks clear old errors without resending; unchecked records and fresh failures retain errors',async()=>{
 const sent={...c,existingCanonicalVideoId:'canonical',gate:{poetryPleaseHandoff:{status:'sent_to_poetry_please'}}};
 const prior={...localVideoPipelineState(sent,{},now),error:'Receiver check failed (500)',stage:'needs_attention'};
 const run=inspect=>advanceVideoPipeline({candidates:[sent],previous:[prior],inspect,deliver:async()=>{assert.fail('Existing video must not be resent');},now:()=>now});
 const success=await run(async()=>({...received,readiness:ready}));
 assert.equal(success.sends,0);assert.equal(success.states[0].stage,'calendar_ready');assert.equal(success.states[0].error,'');
 assert.equal(success.states[0].calendarEvidence.captionExcerptId,'EXC');
 const pending=await run(async()=>received);assert.equal(pending.states[0].stage,'awaiting_pp_readiness');assert.equal(pending.states[0].error,'');
 const missing=await run(async()=>({receiver:{sourceRecordId:c.videoRecordId,received:false}}));
 assert.equal(missing.states[0].stage,'needs_reconciliation');assert.equal(missing.states[0].calendarReady,false);assert.equal(missing.states[0].error,'');
 const failed=await run(async()=>{throw Error('Current receiver timeout');});
 assert.equal(failed.states[0].error,'Current receiver timeout');assert.equal(failed.states[0].calendarReady,false);
 const wrong=await run(async()=>({receiver:{...received.receiver,sourceRecordId:'another-source'}}));
 assert.match(wrong.states[0].error,/source/);assert.equal(wrong.states[0].calendarReady,false);
 const unchecked=await advanceVideoPipeline({candidates:[sent],previous:[prior],maxChecks:0,inspect:async()=>assert.fail('No inspection expected'),deliver:async()=>assert.fail('No send expected'),now:()=>now});
 assert.equal(unchecked.states[0].error,prior.error);
});
test('scheduled worker accepts only the existing runtime identity with the fixed audience',async()=>{
 let config;const verify={verifyIdToken:async options=>{config=options;return{getPayload:()=>({email:VIDEO_PIPELINE_SERVICE_ACCOUNT,email_verified:true})};}};
 await verifyVideoPipelineCaller({headers:{authorization:'Bearer signed-token'}},verify);assert.equal(config.audience,VIDEO_PIPELINE_AUDIENCE);
 await assert.rejects(verifyVideoPipelineCaller({headers:{authorization:'Bearer signed-token'}},{verifyIdToken:async()=>({getPayload:()=>({email:'other@example.com',email_verified:true})})}),/denied/);
 await assert.rejects(verifyVideoPipelineCaller({headers:{}},verify),/required/);
});
test('exact selected verified platform rendition confirms media but never caption or calendar readiness',()=>{
 const selected={id:'asset',contentCollection:'videos',contentDocId:'canonical',sourceRecordId:c.videoRecordId,sourceVersionFileId:'fv',profileId:'platform-1080p-h264-aac',profileVersion:'1',status:'active',storageMode:'drive_reference',validationState:'verified_bytes',outputFileId:'output',byteCount:123,verifiedByteCount:123,sha256:'a'.repeat(64),verifiedSha256:'a'.repeat(64)};
 const inspect=patch=>({receiver:{...received.receiver,media:{},renditions:[selected],selectedRendition:{...selected,...patch}}});
 const valid=applyVideoPipelineReceiver(localVideoPipelineState(c,{},now),c,inspect({}),now);
 assert.equal(valid.mediaReady,true);assert.equal(valid.stage,'awaiting_pp_readiness');assert.equal(valid.captionReady,false);assert.equal(valid.calendarReady,false);
 for(const patch of [{sourceVersionFileId:'other'},{sourceRecordId:'other'},{contentDocId:'other'},{profileId:'other'},{profileVersion:'2'},{validationState:'source_reported'},{verifiedByteCount:0},{verifiedSha256:'b'.repeat(64)},{id:'not-listed'}])assert.equal(applyVideoPipelineReceiver(localVideoPipelineState(c,{},now),c,inspect(patch),now).mediaReady,false);
});
