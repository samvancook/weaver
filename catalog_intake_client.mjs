import {createHash} from 'node:crypto';
import {CATALOG_INTAKE_PROTOCOL,CATALOG_INTAKE_AUDIENCE,CATALOG_INTAKE_WRITER} from './catalog_intake_sender.mjs';
// Proposed regular contract, pending Catalog publication. Never use the old
// full-snapshot writer or the one-off pilot as a fallback.
export const CATALOG_BOUNDED_PATH='/excerpts/intake/weaver/bounded';
const fail=()=>{throw Error('Catalog receipt identity/readback is unproven');};
export function createCatalogIntakeClient({getIdToken,fetchImpl=fetch}) {
 async function request(path,{method='GET',body}={}) {
  const r=await fetchImpl(CATALOG_INTAKE_AUDIENCE+path,{method,redirect:'error',signal:AbortSignal.timeout(25000),headers:{Authorization:'Bearer '+await getIdToken(),'Accept':'application/json',...(body?{'Content-Type':'application/json'}:{})},...(body?{body:JSON.stringify(body)}:{})});
  if(r.status===404&&method==='GET'){const data=await r.json();if(data?.error==='not_found')return null;throw Error('Unrecognized Catalog absence response');}
  if(!r.ok)throw Error('Catalog '+method+' unavailable ('+r.status+'); reconcile with GET');
  const data=await r.json();if(!data||typeof data!=='object'||Array.isArray(data))throw Error('Malformed Catalog response');return data;
 }
 const trace=e=>request('/excerpts/intake/sources?'+new URLSearchParams({source_kind:'weaver',source_record_id:e.sourceRecordId}));
 async function additions(){let after='CX-000000',version=null,total=null;const rows=[],seen=new Set();for(let page=0;page<1000;page++){
  const d=await request('/excerpts/additions?'+new URLSearchParams({after_id:after,limit:'5000'}));if(!d||d.projection!=='identity'||!d.catalog_revision||!d.snapshot_id||!Number.isInteger(d.total)||d.total<0||!Array.isArray(d.rows))fail();
  const v=JSON.stringify([d.catalog_revision,d.snapshot_id]);if(version!==null&&version!==v||total!==null&&total!==d.total)fail();version=v;total=d.total;let last=after;
  for(const r of d.rows){if(!/^CX-\d{6}$/.test(r.id)||r.id<=last||seen.has(r.id)||!/^[a-f0-9]{64}$/.test(r.excerpt_hash))fail();last=r.id;seen.add(r.id);rows.push(r);}
  if(d.next_after_id==null){if(rows.length!==total)fail();return {rows,version};}
  if(d.next_after_id!==last||last<=after)fail();after=last;
 }fail();}
 async function inspect(e){let first=null;for(let round=0;round<2;round++){
  const t=await trace(e);if(!t)return {status:'absent',reason:'no_intake_trace_requires_bounded_preflight'};
  const s=t.source,c=t.current,versions=t.versions?.filter(v=>v.payload_version===e.payloadVersion);
  if(s?.source_kind!=='weaver'||s.source_record_id!==e.sourceRecordId||s.state!=='active'||s.held_reason||s.current_payload_version!==e.payloadVersion||!/^CX-\d{6}$/.test(s.catalog_id)||versions?.length!==1)return {status:'conflict',reason:'existing_receiver_identity_or_version'};
  const v=versions[0],catalogId=s.catalog_id;
  if(v.text_hash!==e.exactTextHash||v.text_algorithm!=='sha256-utf8-exact-v1'||v.poem_key!==e.poemKey||c?.catalog_excerpt_id!==catalogId||c.source_text_hash!==e.exactTextHash||c.poem_key!==e.poemKey||c.excerpt_hash!==v.catalog_excerpt_hash||e.preflightCatalogFingerprint&&e.preflightCatalogFingerprint!==v.catalog_excerpt_hash)fail();
  const receiptId=v.first_receipt_id;if(typeof receiptId!=='string'||!/^wr-[a-f0-9]{24}$/.test(receiptId))fail();
  const links=t.receipts?.filter(i=>i.receipt_id===receiptId&&i.payload_version===e.payloadVersion&&i.catalog_id===catalogId);if(links?.length!==1)fail();
  const receipt=await request('/excerpts/intake/receipts/'+encodeURIComponent(receiptId)),items=receipt?.item_results?.filter(i=>i.source_kind==='weaver'&&i.source_record_id===e.sourceRecordId&&i.payload_version===e.payloadVersion&&i.catalog_id===catalogId&&['created','linked_existing','unchanged','updated'].includes(i.action));
  if(receipt?.receipt_id!==receiptId||receipt.caller!==CATALOG_INTAKE_WRITER||items?.length!==1)fail();
  if(e.attempts>0&&(receipt.items!==1||receipt.item_results.length!==1||receipt.counts?.created!==1||Object.keys(receipt.counts).length!==1||receipt.checkpoint?.next_since!==null||receipt.checkpoint.policy!=='bounded_source_no_advance'))fail();
  const a=await additions(),matching=a.rows.filter(r=>r.id===catalogId);if(matching.length!==1||matching[0].excerpt_hash!==v.catalog_excerpt_hash||a.rows.some(r=>r.excerpt_hash===v.catalog_excerpt_hash&&r.id!==catalogId))fail();
  const bundle=await request('/excerpts/by-poem-key/'+encodeURIComponent(e.poemKey)+'?page=1&limit=500');if(!Array.isArray(bundle?.catalog_added_excerpts))fail();const exact=bundle.catalog_added_excerpts.filter(r=>(r.id||r.catalog_excerpt_id)===catalogId);if(exact.length!==1||exact[0].excerpt_hash!==v.catalog_excerpt_hash||typeof exact[0].excerpt_text!=='string'||createHash('sha256').update(exact[0].excerpt_text,'utf8').digest('hex')!==e.exactTextHash)fail();
  const proof={status:'received',sourceRecordId:e.sourceRecordId,payloadVersion:e.payloadVersion,poemKey:e.poemKey,exactTextHash:e.exactTextHash,catalogFingerprint:v.catalog_excerpt_hash,catalogId,receiptId,readbackRounds:2};
  if(first&&JSON.stringify(proof)!==JSON.stringify(first))fail();first=proof;
 }return first;}
 return {
  capabilities:()=>request(CATALOG_BOUNDED_PATH),inspect,
  async preflight(e){const d=await request(CATALOG_BOUNDED_PATH+'?'+new URLSearchParams({source_record_id:e.sourceRecordId,record_payload_sha256:e.payloadVersion}));if(d?.protocol!==CATALOG_INTAKE_PROTOCOL||d.sourceRecordId!==e.sourceRecordId||d.recordPayloadSha256!==e.payloadVersion||d.poemKey!==e.poemKey||d.excerptHash!==e.exactTextHash||!/^[a-f0-9]{64}$/.test(d.catalogFingerprint))throw Error('Bounded preflight does not bind the current source');return d.absent===true&&d.legacyAssociationsChecked===true&&d.aliasesChecked===true&&d.snapshotAndIntakeFingerprintsChecked===true?{status:'absent',catalogFingerprint:d.catalogFingerprint}:{status:'conflict',reason:'receiver_absence_unproven'};},
  async send(e){const d=await request(CATALOG_BOUNDED_PATH,{method:'POST',body:{sourceRecordId:e.sourceRecordId,recordPayloadSha256:e.payloadVersion}});if(d.protocol!==CATALOG_INTAKE_PROTOCOL||d.selection?.sourceRecordId!==e.sourceRecordId||d.selection?.recordPayloadSha256!==e.payloadVersion||!/^wr-[a-f0-9]{24}$/.test(d.receipt_id)||!/^CX-\d{6}$/.test(d.selection.catalogId)||d.replayed!==false||d.items!==1||d.counts?.created!==1||Object.keys(d.counts).length!==1||d.checkpoint?.next_since!==null||d.checkpoint.policy!=='bounded_source_no_advance')throw Error('Catalog acknowledgement unproven; GET reconciliation only');return {receiptId:d.receipt_id,catalogId:d.selection.catalogId};}
 };
}
