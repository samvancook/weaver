import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
const app=fs.readFileSync(new URL('../public/app.js',import.meta.url),'utf8');
const server=fs.readFileSync(new URL('../server.mjs',import.meta.url),'utf8');
const fn=(s,n)=>s.match(new RegExp(`^(?:async )?function ${n}\\([\\s\\S]*?^}\\n`,'m'))[0];
const saved={pigCompletionId:'one',graphicsRequestId:'request-one',graphicsQcDecision:'APPROVE',sheetRow:9,
  author:'Saved author',assetLinkUrl:'saved-image',assetSet:[{index:1,assetFileId:'a'},{index:2,assetFileId:'b'}]};
function sender(){
  const calls=[];const c=vm.createContext({Array,Map,Set,String,Number,Date,Error,
    cleanSheetWhitespace:x=>String(x||'').trim(),normalizeGraphicsQcDecision:x=>x,
    getReviewedPigGraphicsRecords:async(_d,opts)=>{assert.equal(opts.requireCurrentState,true);return [saved];},
    buildPoetryPleaseGraphicRecord:r=>({...r,sourceCompletionId:r.pigCompletionId,sourceRequestId:r.graphicsRequestId}),
    handoffApprovedGraphicsToPoetryPlease:async r=>{calls.push(['send',r]);return {ok:true,createdCount:1};},
    batchUpdateSheetValuesServer:async r=>calls.push(['sheet',r]),pigCompletedGraphicsSheetName:'Completed',
    syncWeaverRuntimeDb:async(a,p)=>calls.push([a,p])});
  vm.runInContext(fn(server,'retryFailedGraphicsHandoffs'),c);return {c,calls};
}
test('retry uses saved approval, media, ordered cards and row, ignoring browser metadata',async()=>{
  const h=sender();await h.c.retryFailedGraphicsHandoffs([{...saved,author:'Forged',sheetRow:99,assetLinkUrl:'wrong',assetSet:[]}]);
  const sent=h.calls.find(x=>x[0]==='send')[1][0];assert.equal(sent.author,'Saved author');
  assert.equal(sent.assetLinkUrl,'saved-image');assert.equal(sent.assetSet.length,2);
  assert.equal(h.calls.find(x=>x[0]==='sheet')[1][0].range,"'Completed'!Q9");
});
test('revoked, wrong-request, duplicate or missing approvals reject the entire retry batch before any send',async()=>{
  for(const records of [[saved,{...saved,pigCompletionId:'missing'}],[{...saved,graphicsRequestId:'wrong'}],[saved,saved],[{graphicsRequestId:'request-one'}]]){
    const h=sender();await assert.rejects(h.c.retryFailedGraphicsHandoffs(records));assert.equal(h.calls.length,0);
  }
  const h=sender();h.c.getReviewedPigGraphicsRecords=async()=>[];
  await assert.rejects(h.c.retryFailedGraphicsHandoffs([saved]));assert.equal(h.calls.length,0);
});
test('retry fails closed when current state cannot be read',async()=>{
  const h=sender();h.c.getReviewedPigGraphicsRecords=async()=>{throw Error('ledger unavailable');};
  await assert.rejects(h.c.retryFailedGraphicsHandoffs([saved]),/ledger unavailable/);assert.equal(h.calls.length,0);
  const c=vm.createContext({Array,Error,cleanSheetWhitespace:x=>x,syncWeaverRuntimeDb:async()=>({ok:false,error:'unavailable'})});
  vm.runInContext(fn(server,'getRuntimeGraphicsState'),c);
  await assert.rejects(c.getRuntimeGraphicsState(['one'],{required:true}),/unavailable/);
});
const ops=['syncPoetryPleaseRepairCanary','retryPoetryPleaseRepairStatus','applyStalledPigRecovery','submitGraphicsHandoffRetries'];
function ui(name){
  const messages=[],calls=[];const card={dataset:saved,querySelector:()=>({checked:true})};
  const c=vm.createContext({Array,Number,String,Error,encodeURIComponent,isSaving:false,
    elements:{graphicsList:{querySelectorAll:()=>[card]},graphicsBookSelect:{value:'Book'}},
    window:{confirm:()=>true},getStalledRecoveryWindow:()=>({startDate:'2026-01-01',endDate:'2026-12-01'}),
    recoveryDateStartIso:x=>x,recoveryDateEndExclusiveIso:x=>x,
    setSubmitState:busy=>{c.isSaving=busy;},setStatus:m=>messages.push(m),
    loadGraphicsBooks:async()=>{},loadGraphicsRecords:async()=>{throw Error('read unavailable');},
    adminFetch:async()=>{calls.push('post');return {ok:true,json:async()=>({ok:true,status:'resolved',repairedCount:1,retriedCount:1,poetryPlease:{ok:true}})};}});
  vm.runInContext(fn(app,name),c);return {c,calls,messages,args:name==='applyStalledPigRecovery'?[saved]:'exact-request'};
}
for(const name of ops){
  test(`${name}: refresh failure preserves confirmed operation and does not resend`,async()=>{
    const h=ui(name);await h.c[name](h.args);assert.match(h.messages.at(-1),/Refresh failed.*Do not resubmit/);
    assert.equal(h.calls.length,1);assert.equal(h.c.isSaving,false);
  });
  test(`${name}: double click makes one request and uncertain outcomes are not retried`,async()=>{
    const h=ui(name);let reject;h.c.adminFetch=()=>{h.calls.push('post');return new Promise((_r,j)=>{reject=j;});};
    const first=h.c[name](h.args);await h.c[name](h.args);assert.equal(h.calls.length,1);
    reject(Error('connection lost'));await first;assert.match(h.messages.at(-1),/not confirmed.*No automatic retry/);
    assert.equal(h.c.isSaving,false);
  });
}
