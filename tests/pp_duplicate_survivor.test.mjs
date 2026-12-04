import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {runInNewContext} from 'node:vm';
import {readSurvivingContent,verifySurvivingContent,excerptFingerprint} from '../excerpt_receipt.mjs';
import {runVideoExcerptDeliveries,videoExcerptDeliveryFingerprint} from '../video_excerpt_delivery.mjs';
const record={recordId:'source',sourceRecordId:'source',contentType:'EXC',author:'Poet',poemTitle:'Poem',excerpt:'Approved words',poetryPleaseItemId:'OLD'};
const row=(id,extra={})=>({imageId:id,item:['Poet','Poem','',id,'','','','EXC','Approved words'],...extra});
const source=readFileSync(new URL('../server.mjs',import.meta.url),'utf8');
const fn=name=>source.match(new RegExp(`(?:async )?function ${name}\\([^]*?\\n}\\n`))[0];
const cleanSheetWhitespace=s=>String(s??'').trim();
test('explicit survivor chains resolve to matching current content without an import',async()=>{
 const calls=[];const resolved=await readSurvivingContent('OLD',async id=>{calls.push(id);return id==='OLD'?row(id,{maintenanceDuplicateOf:'MID'}):id==='MID'?{imageId:id,maintenanceDuplicateOf:'KEPT'}:row(id);});
 assert.deepEqual(calls,['OLD','MID','KEPT']);assert.equal(verifySurvivingContent(record,resolved).canonicalItemId,'KEPT');assert.equal(resolved.survivorChain.length,2);
});
test('cycles, broken pointers, crossed ids, hidden survivors and overlong chains remain held',async()=>{
 for(const read of [async id=>row(id,{maintenanceDuplicateOf:id}),async()=>row('WRONG'),async id=>row(id,{maintenanceDuplicateOf:42}),async id=>row(id,{maintenanceDuplicateOf:'bad/path'}),async id=>row(id,{reviewOnly:true}),async id=>row(id,{maintenanceHiddenBy:'maintenance'}),async()=>{throw Error('404');},async id=>row(id,{maintenanceDuplicateOf:id+'x'})])await assert.rejects(readSurvivingContent('OLD',read));
});
test('a survivor cannot cross approved words, author, title, type, book, poem key or video performance',async()=>{
 const resolved=await readSurvivingContent('OLD',async id=>id==='OLD'?row(id,{maintenanceDuplicateOf:'KEPT'}):row(id,{sourceContentId:'VIDEO'}));
 for(const changed of [{...record,excerpt:'Other'},{...record,author:'Other'},{...record,poemTitle:'Other'},{...record,contentType:'FP'},{...record,bookTitle:'Other'},{...record,poemKey:'BPP-1'}])assert.throws(()=>verifySurvivingContent(changed,resolved));
 assert.throws(()=>verifySurvivingContent({...record,sourceVideoFileId:'file'},resolved));assert.throws(()=>verifySurvivingContent(record,resolved,'OTHER'));
 assert.equal(verifySurvivingContent(record,resolved,'VIDEO').canonicalItemId,'KEPT');
});
test('known excerpt ids use authenticated GETs and never call the import endpoint',async()=>{
 const calls=[];const context={cleanSheetWhitespace,poetryPleaseApiKey:'key',poetryPleaseApiUrl:'https://pp.invalid/api',AbortSignal,readSurvivingContent,verifySurvivingContent,buildPoetryPleaseExcerptRecord:r=>r,
 fetch:async(url,options)=>{calls.push(url);assert.equal(options.method,undefined);assert.equal(options.headers['x-api-key'],'key');return{ok:true,json:async()=>url.endsWith('id=OLD')?row('OLD',{maintenanceDuplicateOf:'KEPT'}):row('KEPT')};}};
 const send=runInNewContext(fn('readExistingPoetryPleaseHandoff')+'\n'+fn('handoffApprovedExcerptsToPoetryPlease')+';handoffApprovedExcerptsToPoetryPlease',context);
 const result=await send([record]);assert.equal(result.results[0].poetryPleaseItemId,'KEPT');assert.equal(result.createdCount,0);assert.equal(result.updatedCount,0);assert.equal(calls.length,2);assert.ok(calls.every(url=>url.includes('contentById')));
 context.fetch=async()=>({ok:false,status:404,json:async()=>({})});assert.equal((await send([record])).ok,false);
});
test('legacy retry with a saved PP id reconciles only and keeps the verified actor',async()=>{
 let imports=0;const calls=[];const retry=runInNewContext(`(${fn('retryExcerptHandoffs')})`,{cleanSheetWhitespace,normalizeExcerptHandoffStatus:s=>String(s||'').toLowerCase(),getExcerptHandoffRecords:async()=>({records:[record]}),inspectExcerptHandoffReceipt:async(...args)=>{calls.push(args);return{record:{...record,poetryPleaseItemId:'KEPT'}};},handoffApprovedExcerptsToPoetryPlease:async()=>{imports++;throw Error('No import allowed');}});
 const r=await retry({checkedBy:'operator'});assert.equal(imports,0);assert.equal(r.retriedCount,0);assert.equal(r.reconciledCount,1);assert.deepEqual(Array.from(calls[0]),['source','operator',true]);
});
test('a queued video excerpt with an existing receiver id performs no claim or send',async()=>{
 let sends=0;const calls=[];const r={...record,delivery:{schemaVersion:'1',state:'queued',sourceFingerprint:videoExcerptDeliveryFingerprint(record)}};
 const result=await runVideoExcerptDeliveries({db:async action=>{calls.push(action);if(action==='get_video_excerpt_delivery_queue')return{ok:true,records:[r]};throw Error('No mutation expected');},loadApproved:async()=>[r],inspect:async()=>calls.push('inspect'),canSend:async()=>{throw Error('No send preflight');},send:async()=>{sends++;}});
 assert.equal(result.sends,0);assert.equal(sends,0);assert.deepEqual(calls,['get_video_excerpt_delivery_queue','inspect']);
});
test('a saved graphic resolves its survivor and remains on the existing repair path, with no import',async()=>{
 const calls=[];const send=runInNewContext(fn('readExistingPoetryPleaseHandoff')+'\n'+fn('handoffApprovedGraphicsToPoetryPlease')+';handoffApprovedGraphicsToPoetryPlease',{cleanSheetWhitespace,poetryPleaseApiKey:'key',poetryPleaseApiUrl:'https://pp.invalid/api',AbortSignal,readSurvivingContent,verifySurvivingContent,fetch:async(url,options)=>{calls.push(url);assert.equal(options.method,undefined);return{ok:true,json:async()=>url.endsWith('id=OLD')?row('OLD',{maintenanceDuplicateOf:'KEPT'}):row('KEPT')};}});
 await assert.rejects(send([{...record,contentType:'QI'}]),/resolves to KEPT.*repair path/);assert.equal(calls.length,2);
});

test('receipt-only reconciliation persists the verified survivor chain and rejects a different performance',async()=>{
 const {findExcerptAcknowledgement,findExactExcerptAcknowledgement,verifyExcerptReadback}=await import('../excerpt_receipt.mjs');
 for(const parent of ['VIDEO','OTHER']) {
  const approved={...record,sourceVideoFileId:'file'};let saved=null;
  const health={ok:true,ledgers:[{id:'ledger',status:'completed',outcomes:[{sourceRecordId:'source',contentId:'OLD',canonicalVideoId:'VIDEO',outcome:'created'}]}]};
  const context={cleanSheetWhitespace,poetryPleaseApiKey:'key',poetryPleaseApiUrl:'https://pp.invalid/api',AbortSignal,excerptFingerprint,findExcerptAcknowledgement,findExactExcerptAcknowledgement,verifyExcerptReadback,readSurvivingContent,verifySurvivingContent,
   getApprovedExcerptsExportFromSheets:async()=>({ok:true,records:[approved]}),buildExcerptHandoffFromApprovedExportRecord:r=>r,buildPoetryPleaseExcerptRecord:r=>r,videoFamilyForFile:()=>null,poetryPleaseVideoIdForSourceFile:()=> 'VIDEO',invalidateQueueSnapshots(){},
   syncWeaverRuntimeDb:async(action,p)=>{if(action==='get_video_curation_gates')return{records:[]};if(action==='reconcile_excerpt_handoff'){saved=p;return{saved:true};}return{records:[saved?{...approved,handoffStatus:'sent',poetryPleaseItemId:'KEPT'}:approved]};},
   fetch:async(url,options)=>{assert.equal(options.method,undefined);assert.equal(options.headers['x-api-key'],'key');return{ok:true,json:async()=>url.includes('weaverImportHealth')?health:url.endsWith('id=OLD')?row('OLD',{maintenanceDuplicateOf:'KEPT'}):row('KEPT',{sourceContentId:parent})};}};
  const inspect=runInNewContext(`(${fn('inspectExcerptHandoffReceipt')})`,context);
  if(parent==='OTHER'){await assert.rejects(inspect('source','operator',true),/video-parent binding/);assert.equal(saved,null);}
  else {const r=await inspect('source','operator',true);assert.equal(r.saved,true);assert.equal(saved.receipt.originalCanonicalExcerptId,'OLD');assert.equal(saved.receipt.canonicalExcerptId,'KEPT');assert.equal(saved.receipt.survivorChain[0].fromItemId,'OLD');assert.equal(saved.expectedRecord.poetryPleaseItemId,'OLD');}
 }
});

test('full-poem survivor receipts retain distinct intake and established PP source ids',async()=>{
 const {findExcerptAcknowledgement,verifyExcerptReadback}=await import('../excerpt_receipt.mjs');
 const approved={...record,contentType:'FP'};let saved;
 const health={ok:true,ledgers:[{id:'ledger',status:'completed',outcomes:[{sourceRecordId:'canonical-full-poem-source',contentId:'OLD',outcome:'created'}]}]};
 const inspect=runInNewContext(`(${fn('inspectExcerptHandoffReceipt')})`,{cleanSheetWhitespace,poetryPleaseApiKey:'key',poetryPleaseApiUrl:'https://pp.invalid/api',AbortSignal,excerptFingerprint,findExcerptAcknowledgement,verifyExcerptReadback,readSurvivingContent,verifySurvivingContent,
  getApprovedExcerptsExportFromSheets:async()=>({ok:true,records:[approved]}),buildExcerptHandoffFromApprovedExportRecord:r=>r,buildPoetryPleaseExcerptRecord:r=>({...r,sourceRecordId:'canonical-full-poem-source'}),invalidateQueueSnapshots(){},
  syncWeaverRuntimeDb:async(action,p)=>{if(action==='reconcile_excerpt_handoff'){saved=p;return{saved:true};}return{records:[saved?{...approved,handoffStatus:'sent',poetryPleaseItemId:'KEPT'}:approved]};},
  fetch:async(url,options)=>{assert.equal(options.method,undefined);const body=url.includes('weaverImportHealth')?health:url.endsWith('id=OLD')?row('OLD',{maintenanceDuplicateOf:'KEPT'}):row('KEPT');if(body.item)body.item[7]='FP';return{ok:true,json:async()=>body};}});
 assert.equal((await inspect('source','operator',true)).saved,true);assert.equal(saved.receipt.sourceRecordId,'source');assert.equal(saved.receipt.receiverSourceRecordId,'canonical-full-poem-source');assert.equal(saved.receipt.canonicalExcerptId,'KEPT');
});


test('a failed legacy outcome without a saved PP id is reconciliation-only, not evidence of absence',async()=>{
 let imports=0,inspections=0;const pending={...record,poetryPleaseItemId:'',handoffStatus:'failed'};
 const retry=runInNewContext(`(${fn('retryExcerptHandoffs')})`,{cleanSheetWhitespace,normalizeExcerptHandoffStatus:s=>String(s||'').toLowerCase(),getExcerptHandoffRecords:async()=>({records:[pending]}),inspectExcerptHandoffReceipt:async()=>{inspections++;throw Error('No exact receipt; do not resend');},handoffApprovedExcerptsToPoetryPlease:async()=>{imports++;}});
 await assert.rejects(retry({checkedBy:'operator'}),/do not resend/);assert.equal(inspections,1);assert.equal(imports,0);
});

test('a graphic with an uncertain prior handoff and no PP id never makes an import call',async()=>{
 const send=runInNewContext(`(${fn('handoffApprovedGraphicsToPoetryPlease')})`,{cleanSheetWhitespace,poetryPleaseApiKey:'key',fetch:async()=>{throw Error('No network request allowed');}});
 await assert.rejects(send([{contentType:'QI',previousPoetryPleaseAttempt:true}]),/receipt reconciliation; do not re-import/);
});
