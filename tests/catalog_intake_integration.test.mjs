import test from 'node:test';import assert from 'node:assert/strict';
import {buildApprovedRuntimeExport,buildCatalogApprovalFeed} from '../approved_excerpt_export.mjs';
import {runCatalogIntake,CATALOG_INTAKE_PROTOCOL,CATALOG_INTAKE_AUDIENCE,CATALOG_INTAKE_WRITER} from '../catalog_intake_sender.mjs';
import {createCatalogIntakeStore} from '../catalog_intake_store.mjs';import {createCatalogIntakeClient} from '../catalog_intake_client.mjs';
const reply=(d,s=200)=>new Response(JSON.stringify(d),{status:s});
const raw=id=>({sourceRecordId:id,sourceRow:100,author:'Poet',poemTitle:'Poem',bookTitle:'Book',excerptText:'Approved exact words',reviewDecision:'ACCEPT',approvedForUse:true,updatedAt:'2026-12-18T12:00:00Z',poemKey:'BPP-00001'});
const makeFeed=records=>buildCatalogApprovalFeed({legacyRecords:records.map(r=>buildApprovedRuntimeExport(r)),runtimeSourceRecords:records});
for(const lostResponse of [false,true])test('real adapters: frozen history, concurrent ticks and restart produce one receipt'+(lostResponse?' despite a lost response':''),async()=>{
 let feed=makeFeed([raw('historical')]),version=0,accepted=null,posts=0;const docs=new Map(),RID='wr-'+'c'.repeat(24),CID='CX-500001',FP='b'.repeat(64);
 const store=createCatalogIntakeStore({getToken:async()=> 'own-runtime-access',fetchImpl:async(url,o)=>{
  const u=new URL(url),path=u.pathname.split('/documents/')[1];assert.ok(path.startsWith('catalogIntake'));
  if(o.method==='PATCH'){const current=docs.get(path);if(u.searchParams.get('currentDocument.exists')==='false'&&current||u.searchParams.has('currentDocument.updateTime')&&u.searchParams.get('currentDocument.updateTime')!==current?.updateTime)return reply({},409);const body=JSON.parse(o.body),d={name:u.pathname.slice(4),fields:body.fields,updateTime:'v'+(++version)};docs.set(path,d);return reply(d);}
  if(path==='catalogIntakeDeliveries')return reply({documents:[...docs.entries()].filter(([p])=>p.startsWith(path+'/')).map(([,v])=>v)});
  return docs.has(path)?reply(docs.get(path)):reply({error:{status:'NOT_FOUND'}},404);
 }});
 const receiver=createCatalogIntakeClient({getIdToken:async()=> 'own-runtime-id',fetchImpl:async(url,o)=>{
  assert.ok(url.startsWith(CATALOG_INTAKE_AUDIENCE));assert.equal(o.redirect,'error');const u=new URL(url);
  if(u.pathname.endsWith('/bounded')){
   if(o.method==='POST'){posts++;assert.equal(posts,1);const selector=JSON.parse(o.body),r=feed.records.find(r=>r.sourceRecordId===selector.sourceRecordId);assert.equal(r.sourceRecordId,'future');assert.deepEqual(Object.keys(selector).sort(),['recordPayloadSha256','sourceRecordId']);accepted={r,v:selector.recordPayloadSha256};if(lostResponse)throw Error('response lost after commit');return reply({...receipt(),protocol:CATALOG_INTAKE_PROTOCOL,selection:{...selector,catalogId:CID},replayed:false});}
   if(u.searchParams.has('source_record_id')){const r=feed.records.find(r=>r.sourceRecordId===u.searchParams.get('source_record_id'));return reply({protocol:CATALOG_INTAKE_PROTOCOL,sourceRecordId:r.sourceRecordId,recordPayloadSha256:u.searchParams.get('record_payload_sha256'),poemKey:r.poemKey,excerptHash:r.excerptHash,catalogFingerprint:FP,absent:true,legacyAssociationsChecked:true,aliasesChecked:true,snapshotAndIntakeFingerprintsChecked:true});}
   return reply({protocol:CATALOG_INTAKE_PROTOCOL,enabled:true,writer:CATALOG_INTAKE_WRITER,audience:CATALOG_INTAKE_AUDIENCE,selection:'one_source_version',absenceChecks:'live_legacy_alias_snapshot_and_intake',transactionalRecheck:true,noCheckpointAdvance:true});
  }
  if(u.pathname.endsWith('/sources'))return accepted?reply({source:{source_kind:'weaver',source_record_id:'future',state:'active',held_reason:null,current_payload_version:accepted.v,catalog_id:CID},current:{catalog_excerpt_id:CID,source_text_hash:accepted.r.excerptHash,poem_key:accepted.r.poemKey,excerpt_hash:FP},versions:[{payload_version:accepted.v,text_hash:accepted.r.excerptHash,text_algorithm:'sha256-utf8-exact-v1',poem_key:accepted.r.poemKey,catalog_excerpt_hash:FP,first_receipt_id:RID}],receipts:[{receipt_id:RID,payload_version:accepted.v,catalog_id:CID}]}):reply({error:'not_found'},404);
  if(u.pathname.includes('/receipts/'))return reply({...receipt(),item_results:[{source_kind:'weaver',source_record_id:'future',payload_version:accepted.v,catalog_id:CID,action:'created'}]});
  if(u.pathname==='/excerpts/additions')return reply({projection:'identity',catalog_revision:'rev',snapshot_id:'snap',total:1,rows:[{id:CID,excerpt_hash:FP}],next_after_id:null});
  if(u.pathname.startsWith('/excerpts/by-poem-key/'))return reply({catalog_added_excerpts:[{catalog_excerpt_id:CID,excerpt_hash:FP,excerpt_text:accepted.r.excerptText}]});
  throw Error('Unexpected receiver request');
 }});
 function receipt(){return {receipt_id:RID,caller:CATALOG_INTAKE_WRITER,items:1,counts:{created:1},checkpoint:{next_since:null,policy:'bounded_source_no_advance'}};}
 const run=()=>runCatalogIntake({enabled:true,store,receiver,loadFeed:async()=>structuredClone(feed)});
 await run();assert.equal(posts,0);feed=makeFeed([raw('historical'),raw('future')]);const before=structuredClone(feed);
 await Promise.all([run(),run()]);await run();assert.equal(posts,1);assert.deepEqual(feed,before);
 const entries=await store.entries();assert.equal(entries.length,1);assert.equal(entries[0].value.state,'received');assert.equal(entries[0].value.attempts,1);assert.equal(entries[0].value.receiptId,RID);assert.equal(entries[0].value.proof.readbackRounds,2);assert.ok(!JSON.stringify(entries).includes('Approved exact words'));
});
