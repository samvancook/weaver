import {createHash,randomUUID} from 'node:crypto';
import {exportSince} from './approved_excerpt_export.mjs';
export const CATALOG_INTAKE_PROTOCOL='weaver-catalog-bounded-v1';
export const CATALOG_INTAKE_AUDIENCE='https://button-poetry-catalog-350789123099.us-central1.run.app';
export const CATALOG_INTAKE_WRITER='weaver-runtime@button-weaver-internal.iam.gserviceaccount.com';
const stable=v=>Array.isArray(v)?v.map(stable):v&&typeof v==='object'?Object.fromEntries(Object.keys(v).sort().map(k=>[k,stable(v[k])])):v;
export const catalogPayloadDigest=v=>createHash('sha256').update(JSON.stringify(stable(v))).digest('hex');
export const catalogSourceKey=id=>catalogPayloadDigest(['weaver',id]);
const isHash=v=>typeof v==='string'&&/^[a-f0-9]{64}$/.test(v);
export function checkCatalogFeed(feed) {
 const coverage=feed?.sourceCoverage;
 if(feed?.protocol!=='weaver-catalog-approval-v2'||feed.schemaVersion!==2||coverage?.complete!==true||coverage.unaccountedLegacyKeys!==0||coverage.eligibleBeforeBoundary!==0
  ||!Array.isArray(feed.records)||!Array.isArray(feed.held)||!Array.isArray(feed.sourceDispositions))throw Error('Complete current Catalog source snapshot required');
 if(!isHash(feed.sourceSnapshotHash))throw Error('Unverified Catalog source snapshot');
 const dispositions=new Map();
 for(const d of feed.sourceDispositions){if(d.sourceKind!=='weaver'||typeof d.sourceRecordId!=='string'||!d.sourceRecordId.trim()||d.sourceRecordId!==d.sourceRecordId.trim()||dispositions.has(d.sourceRecordId))throw Error('Ambiguous Catalog source identity');dispositions.set(d.sourceRecordId,d);}
 if(dispositions.size!==coverage.sourceKeys||feed.records.length!==coverage.eligibleKeys||feed.held.length!==coverage.heldKeys||dispositions.size!==feed.records.length+feed.held.length)throw Error('Incomplete Catalog source accounting');
 const seen=new Set(),candidates=[];
 for(const r of feed.records){const d=dispositions.get(r.sourceRecordId);if(seen.has(r.sourceRecordId)||r.sourceKind!=='weaver'||d?.disposition!=='eligible_returned'||!isHash(d.recordPayloadSha256)||d.recordPayloadHashAlgorithm!=='weaver-stable-json-sha256-v1'||catalogPayloadDigest(r)!==d.recordPayloadSha256)throw Error('Catalog source payload version mismatch');
  seen.add(r.sourceRecordId);
  if(/^weaver:row-\d+$/i.test(r.sourceRecordId)||!r.poemKey?.trim()||r.approval?.reviewDecision!=='approve'||r.approval.approvedForUse!==true||r.status?.excluded!==false||r.status.needsCorrection!==false)throw Error('Catalog source is not eligible');
  exportSince(r.sourceUpdatedAt);if(!r.sourceUpdatedAt||r.excerptHashAlgorithm!=='sha256-utf8-exact-v1'||createHash('sha256').update(r.excerptText,'utf8').digest('hex')!==r.excerptHash)throw Error('Unverified Catalog source text or clock');
  if(['author','poemTitle','excerptText'].some(k=>typeof r[k]!=='string'||!r[k].trim())||r.canonical?.canonicalAuthor!==r.author||r.canonical?.canonicalPoemTitle!==r.poemTitle||r.canonical?.canonicalBookTitle!==r.bookTitle)throw Error('Unverified Catalog source credit');
  const e=r.sourcePayload?.effectiveApprovedState;if(r.sourcePayload?.schemaVersion!==2||r.sourcePayload?.sourceKind!=='weaver'||r.sourcePayload?.sourceRecordId!==r.sourceRecordId||['author','poemTitle','bookTitle','excerptText','poemKey'].some(k=>e?.[k]!==r[k])||catalogPayloadDigest(e?.approval)!==catalogPayloadDigest(r.approval))throw Error('Conflicting Catalog source provenance');
  candidates.push({sourceKey:catalogSourceKey(r.sourceRecordId),sourceRecordId:r.sourceRecordId,payloadVersion:d.recordPayloadSha256,poemKey:r.poemKey,exactTextHash:r.excerptHash,sourceUpdatedAt:r.sourceUpdatedAt});
 }
 for(const h of feed.held){const d=dispositions.get(h.sourceRecordId);if(seen.has(h.sourceRecordId)||h.sourceKind!=='weaver'||d?.disposition!=='held'||catalogPayloadDigest(h)!==catalogPayloadDigest(d))throw Error('Catalog hold accounting mismatch');seen.add(h.sourceRecordId);}
 return {keys:[...dispositions.keys()].map(catalogSourceKey).sort(),candidates:candidates.sort((a,b)=>a.sourceRecordId.localeCompare(b.sourceRecordId)),snapshotHash:feed.sourceSnapshotHash};
}
export function checkCatalogCapabilities(c) {
 if(c?.protocol!==CATALOG_INTAKE_PROTOCOL||c.enabled!==true||c.writer!==CATALOG_INTAKE_WRITER||c.audience!==CATALOG_INTAKE_AUDIENCE||c.selection!=='one_source_version'||c.absenceChecks!=='live_legacy_alias_snapshot_and_intake'||c.transactionalRecheck!==true||c.noCheckpointAdvance!==true)throw Error('Published bounded Catalog intake is not ready');
}
function sameTarget(a,b){return a.sourceRecordId===b.sourceRecordId&&a.payloadVersion===b.payloadVersion&&a.poemKey===b.poemKey&&a.exactTextHash===b.exactTextHash;}
export async function runCatalogIntake({enabled=false,dryRun=false,store,loadFeed,receiver,now=Date.now,max=2,budgetMs=90000}) {
 const out={ok:true,enabled,enrolled:0,checked:0,submissions:0,received:0,held:0};if(!enabled&&!dryRun)return {...out,reason:'disabled'};
 const started=now(),stamp=()=>new Date(now()).toISOString(),feed=checkCatalogFeed(await loadFeed()),control=await store.control(),entries=await store.entries();
 for(const e of entries){const v=e.value;if(v.schemaVersion!==1||catalogSourceKey(v.sourceRecordId)!==v.sourceKey||!isHash(v.payloadVersion)||!isHash(v.exactTextHash)||![0,1].includes(v.attempts)||!['queued','waiting','held','claimed','reconciling','received'].includes(v.state))throw Error('Unverified Catalog delivery ledger');}
 if(dryRun)return {...out,dryRun:true,baselineInitialized:Boolean(control),sourceKeys:feed.keys.length,eligibleKeys:feed.candidates.length,knownDeliveries:entries.length,heldUpdates:entries.filter(e=>e.value.pendingVersionHeld).length,states:entries.reduce((o,e)=>(o[e.value.state]=(o[e.value.state]||0)+1,o),{}),reason:'read_only_no_enrollment_or_submission'};
 if(!control&&entries.length)throw Error('Catalog baseline missing while delivery records exist; restore before continuing');
 if(!control){await receiver.capabilities().then(checkCatalogCapabilities);const baseline={schemaVersion:1,initializedAt:stamp(),sourceSnapshotHash:feed.snapshotHash,baselineKeysHash:catalogPayloadDigest(feed.keys),baselineKeys:feed.keys};if(Buffer.byteLength(JSON.stringify(baseline))>700000)throw Error('Catalog baseline exceeds safe ledger size; no enrollment performed');const saved=await store.initialize(baseline);return {...out,baselineInitialized:Boolean(saved),baselineKeys:feed.keys.length,reason:saved?'historical_sources_frozen_no_submission':'baseline_initialization_raced'};}
 if(control.value.schemaVersion!==1||!Array.isArray(control.value.baselineKeys)||control.value.baselineKeys.some(k=>!isHash(k))||catalogPayloadDigest(control.value.baselineKeys)!==control.value.baselineKeysHash)throw Error('Unverified Catalog baseline; no enrollment');
 const baseline=new Set(control.value.baselineKeys),byKey=new Map(entries.map(e=>[e.value.sourceKey,e]));
 let enrollmentChecks=0;
 for(const c of feed.candidates){
  if(baseline.has(c.sourceKey))continue;const known=byKey.get(c.sourceKey);
  if(known&&(known.value.payloadVersion===c.payloadVersion||known.value.pendingVersionHeld===c.payloadVersion))continue;
  if(enrollmentChecks>=20||now()-started>budgetMs-45000)break;enrollmentChecks++;
  if(known){const changed=await store.update({...known.value,pendingVersionHeld:c.payloadVersion},known.version);if(changed)byKey.set(c.sourceKey,changed);continue;}
  const row=await store.create({...c,schemaVersion:1,state:'queued',attempts:0,createdAt:stamp(),checkedAt:stamp()});if(row){byKey.set(c.sourceKey,row);out.enrolled++;}
 }
 const ready=[...byKey.values()].filter(e=>['queued','waiting','claimed','reconciling'].includes(e.value.state)).sort((a,b)=>a.value.checkedAt.localeCompare(b.value.checkedAt)||a.value.sourceKey.localeCompare(b.value.sourceKey));
 const pending=ready.filter(e=>e.value.attempts>0),unsent=ready.filter(e=>e.value.attempts===0),work=pending.length&&unsent.length?[pending[0],unsent[0],...pending.slice(1),...unsent.slice(1)]:[...pending,...unsent];
 const save=(entry,patch)=>store.update({...entry.value,...patch,checkedAt:stamp()},entry.version);
 for(let entry of work){if(out.checked>=Math.max(1,Math.min(max,10))||now()-started>budgetMs-30000)break;out.checked++;const v=entry.value;
  if(v.attempts>0){try{const proof=await receiver.inspect(v);if(proof.status==='received'){await save(entry,{state:'received',reason:null,proof,receiptId:proof.receiptId,catalogId:proof.catalogId});out.received++;}else{await save(entry,{state:proof.status==='conflict'?'held':'reconciling',reason:proof.reason||'receiver_outcome_unproven'});out.held++;}}catch{await save(entry,{state:'reconciling',reason:'receiver_read_unavailable'});out.held++;}continue;}
  if(baseline.has(v.sourceKey)){await save(entry,{state:'held',reason:'historical_baseline_source'});out.held++;continue;}
  const current=feed.candidates.find(c=>c.sourceKey===v.sourceKey);
  if(!current||!sameTarget(v,current)){await save(entry,{state:'held',reason:'source_or_approval_changed'});out.held++;continue;}
  let inspection;
  try{inspection=await receiver.inspect(v);}catch{await save(entry,{state:'waiting',reason:'receiver_read_unavailable'});out.held++;continue;}
  if(inspection.status==='received'){await save(entry,{state:'received',reason:null,proof:inspection,receiptId:inspection.receiptId,catalogId:inspection.catalogId});out.received++;continue;}
  if(inspection.status!=='absent'){await save(entry,{state:'held',reason:inspection.reason||'receiver_identity_unresolved'});out.held++;continue;}
  let preflight;
  try{checkCatalogCapabilities(await receiver.capabilities());preflight=await receiver.preflight(v);if(preflight.status!=='absent'||!isHash(preflight.catalogFingerprint)){await save(entry,{state:'held',reason:preflight.reason||'receiver_identity_unresolved'});out.held++;continue;}}
  catch{await save(entry,{state:'waiting',reason:'bounded_preflight_unavailable'});out.held++;continue;}
  const fresh=checkCatalogFeed(await loadFeed()).candidates.find(c=>c.sourceKey===v.sourceKey);
  if(!fresh||!sameTarget(v,fresh)){await save(entry,{state:'held',reason:'source_or_approval_changed'});out.held++;continue;}
  // A successful CAS is a permanent attempt claim, not an expiring resend lease.
  // A lost claim response or stopped process can only be reconciled with GET.
  entry=await save(entry,{state:'claimed',reason:null,attempts:1,attemptId:randomUUID(),claimedAt:stamp(),preflightCatalogFingerprint:preflight.catalogFingerprint});if(!entry)continue;
  const afterClaim=checkCatalogFeed(await loadFeed()).candidates.find(c=>c.sourceKey===v.sourceKey);
  if(!afterClaim||!sameTarget(v,afterClaim)){await save(entry,{state:'held',reason:'source_changed_after_claim_no_submission'});out.held++;continue;}
  let acknowledgement=null;
  try{out.submissions++;acknowledgement=await receiver.send(v);}catch{/* Unknown outcome remains claimed until GET reconciliation. */}
  try{const proof=await receiver.inspect(entry.value);if(proof.status!=='received')throw Error('unproven');if(acknowledgement&&(acknowledgement.receiptId!==proof.receiptId||acknowledgement.catalogId!==proof.catalogId))throw Error('conflicting acknowledgement');await save(entry,{state:'received',reason:null,proof,receiptId:proof.receiptId,catalogId:proof.catalogId});out.received++;}
  catch{await save(entry,{state:'reconciling',reason:'receiver_outcome_unproven'});out.held++;}
 }
 return out;
}
