import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
const server = fs.readFileSync(new URL('../server.mjs', import.meta.url), 'utf8');
const app = fs.readFileSync(new URL('../public/app.js', import.meta.url), 'utf8');
function fn(source, name) {
  const match = source.match(new RegExp(`^(?:async )?function ${name}\\([\\s\\S]*?^}\\n`, 'm'));
  assert.ok(match, name); return match[0];
}
const approved = id => ({pigCompletionId:id,graphicsRequestId:'original-'+id,graphicsQcDecision:'APPROVE',
  storageTarget:'firestore',contentType:'QI',author:'Saved author',poemTitle:'Saved title',quoteText:'Saved text',
  contentId:'canonical-'+id,imageId:'canonical-'+id,textHash:'hash',pigProjectId:'project-'+id,
  editableProjectFileId:'sidecar-'+id,editableProjectUrl:'https://example.com/project',assetSet:[{index:1,assetFileId:'card-one'}]});
function manualHarness() {
  const c = vm.createContext({Set,Map,Date,Number,Array,String,Error,Promise,
    cleanSheetWhitespace:v=>String(v||'').trim(),appVersion:'test',invalidateQueueSnapshots:()=>{},
    inferPoetryPleaseContentType:r=>r.contentType,
    getReviewedPigGraphicsRecords:async()=>[approved('one'),approved('two')],
    getManualGraphicsReworkHistory:async()=>[], validateEditableProjectForRework:async r=>r,
  });
  const calls=[];
  c.syncWeaverRuntimeDb=async(action,payload)=>{calls.push({action,payload});return {ok:true,records:payload.requests,createdCount:payload.requests.length};};
  vm.runInContext(fn(server,'normalizeGraphicsQcDecision')+fn(server,'createManualGraphicsReworkRequests'),c);return {c,calls};
}
test('approved revision reloads authoritative metadata and preserves canonical identity, project and cards',async()=>{
  const {c,calls}=manualHarness();
  const result=await c.createManualGraphicsReworkRequests([{pigCompletionId:'one',graphicsRequestId:'original-one',author:'Untrusted',contentType:'FPI'}],'Improve line breaks');
  const r=calls[0].payload.requests[0];
  assert.equal(r.graphicsRequestId,'manual-rework:one');assert.equal(r.contentType,'QI');
  assert.equal(r.sourcePayload.author,'Saved author');assert.equal(r.sourcePayload.quoteText,'Saved text');
  assert.equal(r.contentId,'canonical-one');assert.equal(r.sourcePayload.imageId,'canonical-one');
  assert.equal(r.pigProjectId,'project-one');assert.equal(r.sourcePayload.editableProjectFileId,'sidecar-one');
  assert.equal(r.sourcePayload.assetSet[0].assetFileId,'card-one');assert.equal(r.requestedChanges,'Improve line breaks');
  assert.equal(calls[0].payload.createManualReworkOnly,true);assert.equal(result.createdCount,1);
});
test('stale, forged and duplicate selections cannot cause partial batch writes',async()=>{
  for(const selected of [
    [{pigCompletionId:'one',graphicsRequestId:'original-one'},{pigCompletionId:'missing',graphicsRequestId:'original-missing'}],
    [{pigCompletionId:'one',graphicsRequestId:'wrong'}],
    [{pigCompletionId:'one',graphicsRequestId:'original-one'},{pigCompletionId:'one',graphicsRequestId:'original-one'}],
  ]) {const {c,calls}=manualHarness();await assert.rejects(c.createManualGraphicsReworkRequests(selected,'Please revise'));assert.equal(calls.length,0);}
});
test('existing legacy revision is reused without a new write or resetting its status',async()=>{
  const {c,calls}=manualHarness();const old={graphicsRequestId:'manual-rework:one:old-timestamp',sourceCompletionId:'one',handoffStatus:'approved'};
  c.getManualGraphicsReworkHistory=async()=>[old];
  const result=await c.createManualGraphicsReworkRequests([{pigCompletionId:'one',graphicsRequestId:'original-one'}],'Please revise');
  assert.equal(calls.length,0);assert.equal(result.createdCount,0);assert.equal(result.existingCount,1);assert.equal(result.requests[0].handoffStatus,'approved');
});
test('unacknowledged revision write cannot report success',async()=>{
  const {c}=manualHarness();c.syncWeaverRuntimeDb=async()=>({ok:false,records:[]});
  await assert.rejects(c.createManualGraphicsReworkRequests([{pigCompletionId:'one',graphicsRequestId:'original-one'}],'Revise'),/not fully acknowledged/);
});
test('reviewed readers retain sheet-only approvals while current Firestore states win',async()=>{
  const calls=[];const c=vm.createContext({process:{env:{WEAVER_GRAPHICS_QC_READ_BACKEND:'firestore'}},Map,
    cleanSheetWhitespace:v=>String(v||'').trim(),
    readPigCompletedGraphicsRows:async()=>['legacy','revoked','pending'].map(id=>[id]),
    PIG_COMPLETION_COLUMNS:{completionId:1,requestId:1},getCanonicalGraphicsBookAuthorMap:async()=>null,
    getRuntimeGraphicsState:async()=>({}),getRuntimeGraphicsHandoffState:async()=>({}),
    buildPigQcRecordFromSheetRow:row=>({pigCompletionId:row[0],graphicsQcDecision:'APPROVE'}),
    overlayRuntimeGraphicsState:r=>r,overlayRuntimeHandoffState:r=>r,
    syncWeaverRuntimeDb:async(action,payload)=>{calls.push({action,payload});return {ok:true,records:[
      {pigCompletionId:'live',graphicsQcDecision:'APPROVE'}, {pigCompletionId:'revoked',graphicsQcDecision:'REJECT'},
      {pigCompletionId:'pending',graphicsQcDecision:''}]};}});
  vm.runInContext(fn(server,'normalizeGraphicsQcDecision')+fn(server,'getReviewedPigGraphicsRecords'),c);
  assert.deepEqual(Array.from(await c.getReviewedPigGraphicsRecords('APPROVE'),r=>r.pigCompletionId),['legacy','live']);
  assert.deepEqual(Array.from(await c.getReviewedPigGraphicsRecords('REJECT'),r=>r.pigCompletionId),['revoked']);
  assert.ok(calls.every(x=>x.payload.includeReviewed===true));
});
test('mismatch list keeps unresolved cases but omits the same request after a newer matching-text approval',async()=>{
  const rejected=['repaired','unresolved'].map(id=>({...approved(id),graphicsQcDecision:'REJECT',completedAt:'2026-11-01',rejectReason:'mismatched_graphic'}));
  const replacement={...approved('replacement'),graphicsRequestId:'original-repaired',completedAt:'2026-11-02'};
  const c=vm.createContext({Promise,Date,cleanSheetWhitespace:v=>String(v||'').trim(),getCachedQueueSnapshot:(_k,load)=>load(),
    getReviewedPigGraphicsRecords:async d=>d==='REJECT'?rejected:[replacement],buildGraphicsMismatchRecord:r=>r});
  vm.runInContext(fn(server,'getPigMismatchRecords'),c);const rows=await c.getPigMismatchRecords();
  assert.deepEqual(Array.from(rows,r=>r.pigCompletionId),['unresolved']);
  replacement.textHash='different';assert.equal((await c.getPigMismatchRecords()).length,2);
});
function uiHarness() {
  const selected={dataset:{pigCompletionId:'one',graphicsRequestId:'original-one'},querySelector:()=>({})};
  const button={disabled:false};const calls=[];
  const c=vm.createContext({Array,Number,isSaving:false,document:{getElementById:id=>id==='graphics-rework-note'?{value:'Please revise'}:button},
    elements:{graphicsList:{querySelectorAll:()=>[selected]},graphicsBookSelect:{value:'Book'}},
    setStatus:msg=>calls.push(msg),setSubmitState:busy=>{c.isSaving=busy;},loadGraphicsBooks:async()=>{},loadGraphicsRecords:async()=>{},
    adminFetch:async()=>({ok:true,json:async()=>({ok:true,requests:[{sourceCompletionId:'one'}],createdCount:1,existingCount:0})})});
  vm.runInContext(fn(app,'submitGraphicsReworkRequests'),c);return {c,calls,button};
}
test('a refresh failure after confirmed revision creation does not report a failed save',async()=>{
  const {c,calls,button}=uiHarness();c.loadGraphicsBooks=async()=>{throw Error('read unavailable');};
  await c.submitGraphicsReworkRequests();assert.match(calls.at(-1),/Revision requests confirmed.*Do not resubmit/);assert.equal(button.disabled,false);assert.equal(c.isSaving,false);
});
test('double-clicking approved rework sends only one request',async()=>{
  const {c}=uiHarness();let resolve,count=0;c.adminFetch=()=>{count++;return new Promise(r=>{resolve=r;});};
  const first=c.submitGraphicsReworkRequests();await c.submitGraphicsReworkRequests();assert.equal(count,1);
  resolve({ok:true,json:async()=>({ok:true,requests:[{sourceCompletionId:'one'}],createdCount:1,existingCount:0})});await first;
});
test('Graphics QC exposes its existing mode selector so mismatch pairing is reachable',()=>{
  const mode={};const states=new Map();const c=vm.createContext({
    elements:{graphicsModuleTitle:{},graphicsModeField:mode},currentGraphicsView:'qc',getSelectedGraphicsMode:()=> 'mismatch',
    setElementForcedHidden:(element,hidden)=>states.set(element,hidden),
  });
  vm.runInContext(fn(app,'updateGraphicsModuleTitle'),c);c.updateGraphicsModuleTitle();assert.equal(states.get(mode),false);
});
