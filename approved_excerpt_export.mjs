import {createHash} from 'node:crypto';
const text = v => String(v ?? '').trim();
const yes = v => v === true || v === 1 || /^(?:y|yes|true|1)$/i.test(text(v));
export function exportSince(value='') {
  if (!text(value)) return null;
  if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})$/.test(text(value)) || !Number.isFinite(Date.parse(value))) {
    const e=new Error('since must be an ISO 8601 timestamp with timezone');e.statusCode=400;throw e;
  }
  return Date.parse(value);
}
function iso(value) {
  const v=text(value);
  return /^\d{4}-\d{2}-\d{2}T/.test(v) && Number.isFinite(Date.parse(v)) ? new Date(v).toISOString() : null;
}
export function buildApprovedRuntimeExport(record, {approvedVideoFileIds=new Set()}={}) {
  const decision=text(record.reviewDecision).toUpperCase();
  if (yes(record.excluded)||yes(record.needsCorrection)||['REJECT','NEEDS_CORRECTION','RETURN_TO_REVIEW'].includes(decision)) return null;
  if (!['ACCEPT','ACCEPT_SKIP_GRAPHIC'].includes(decision) && !(decision===''&&yes(record.approvedForUse))) return null;
  const sourceRecordId=text(record.sourceRecordId||record.recordId),author=text(record.correctedAuthor||record.author),
    poemTitle=text(record.correctedPoemTitle||record.poemTitle),bookTitle=text(record.correctedBookTitle||record.bookTitle),
    excerptText=text(record.correctedExcerptText||record.excerptText),sourceUpdatedAt=iso(record.updatedAt);
  if (!sourceRecordId||!author||!poemTitle||!excerptText) return null;
  // An invalid clock cannot silently disappear behind a successful incremental
  // watermark. The caller must hold the export until its provenance is repaired.
  if (!sourceUpdatedAt) throw new Error(`Approved excerpt ${sourceRecordId} has no valid updatedAt`);
  const video=record.intakeMode==='video'||record.intakeLabel==='Add a quote from a video';
  const sourceVideoFileId=text(record.sourceVideoFileId)||text(record.sourceVideoUrl).match(/(?:\/d\/|[?&]id=)([\w-]+)/)?.[1]||null;
  if (video && (!sourceVideoFileId||!approvedVideoFileIds.has(sourceVideoFileId))) return null;
  if (!video&&!bookTitle) return null;
  if (text(record.duplicateGroupId).startsWith('video-exact:')) return null;
  const graphic=decision!=='ACCEPT_SKIP_GRAPHIC'&&yes(record.approvedForQuoteImage),sourceEvent=text(record.sourceEvent)||null;
  const socialMediaHandle=text(record.socialMediaHandle);
  return {sourceKind:'weaver',sourceRecordId,sourceRow:Number(record.sourceRow)||0,poemKey:text(record.poemKey)||null,
    poemKeySource:text(record.poemKeySource)||null,sourceApprovedAt:iso(record.approvedAt),sourceUpdatedAt,
    sourceEvent,sourceEventLabel:sourceEvent,sourceVideoUrl:text(record.sourceVideoUrl)||null,sourceVideoFileId,
    curationRating:record.curationRating||null,curationLegacyScore:record.curationLegacyScore??null,curationNotes:record.curationNotes||null,
    curation:video?{rating:record.curationRating||null,legacyScore:record.curationLegacyScore??null,notes:record.curationNotes||null}:null,
    author,poemTitle,bookTitle,excerptText,
    excerptHash:createHash('sha256').update(excerptText,'utf8').digest('hex'),excerptHashAlgorithm:'sha256-utf8-exact-v1',
    approval:{reviewDecision:'approve',approvedForUse:true,approvedForQuoteImage:graphic,approvedForGraphics:graphic},
    status:{excluded:false,needsCorrection:false,correctionApplied:Boolean(record.correctedAuthor||record.correctedPoemTitle||record.correctedBookTitle||record.correctedExcerptText),validationStatus:text(record.validation?.status),duplicateGroupId:text(record.duplicateGroupId)},
    canonical:{canonicalAuthor:author,canonicalPoemTitle:poemTitle,canonicalBookTitle:bookTitle,catalogMatchId:'',libraryMatchId:''},
    metadata:{wordCount:excerptText.split(/\s+/).filter(Boolean).length,lineCount:excerptText.split(/\r?\n/).filter(l=>l.trim()).length,updatedAt:sourceUpdatedAt,sourceEvent,sourceEventLabel:sourceEvent},
    contentType:text(record.contentType)||'EXC',socialMediaHandle,instagramHandle:socialMediaHandle,igHandle:socialMediaHandle,
    bookShortener:text(record.bookShortener),releaseCatalog:text(record.releaseCatalog),bookLink:'',driveLink:'',sourceUrl:'',
    poetryPleaseStatus:text(record.poetryPleaseStatus),poetryPleaseUpdatedAt:text(record.poetryPleaseUpdatedAt),poetryPleaseNote:text(record.poetryPleaseNote),sourcePayload:{}};
}
export function buildApprovedRuntimeFeed(records, {since='',approvedVideoFileIds=new Set()}={}) {
  const boundary=exportSince(since),seen=new Set();
  return records.map(record=>{
    const id=text(record.sourceRecordId||record.recordId);
    if (!id||seen.has(id)) throw new Error('Excerpt source identity is missing or duplicated');
    seen.add(id);return buildApprovedRuntimeExport(record,{approvedVideoFileIds});
  }).filter(Boolean).filter(r=>boundary===null||Date.parse(r.sourceUpdatedAt)>=boundary)
    .sort((a,b)=>a.sourceUpdatedAt.localeCompare(b.sourceUpdatedAt)||a.sourceRecordId.localeCompare(b.sourceRecordId));
}

// Before replacing the compatibility source, prove that the complete approval
// population is accounted for. A successful subset export is not a migration.
// This read-only guard never assigns IDs, chooses a duplicate, or advances a
// cursor past unresolved source identities.
export function assertApprovedExportCoverage(legacyRecords, runtimeRecords) {
  const key = r => `${text(r.sourceKind)||'weaver'}|${text(r.sourceRecordId)}`;
  const group = rows => {const m=new Map();for(const row of rows){const k=key(row);if(!m.has(k))m.set(k,[]);m.get(k).push(row);}return m;};
  const legacy=group(legacyRecords),runtime=group(runtimeRecords),holds={};
  const hold=reason=>{holds[reason]=(holds[reason]||0)+1;};
  let matched=0;
  for(const [id,observations] of legacy){
    const candidates=runtime.get(id)||[];
    if(observations.length!==1||candidates.length>1){hold('repeated_source_identity');continue;}
    if(!text(observations[0].sourceRecordId)||/^weaver:row-\d+$/.test(text(observations[0].sourceRecordId))){hold('unstable_legacy_row_identity');continue;}
    if(candidates.length!==1){hold('missing_runtime_source');continue;}
    const old=observations[0],next=candidates[0];
    const same=['author','poemTitle','bookTitle','excerptText','poemKey'].every(field=>text(old[field])===text(next[field]))
      && ['approvedForUse','approvedForQuoteImage','approvedForGraphics'].every(field=>old.approval?.[field]===next.approval?.[field]);
    if(!same){hold('source_state_conflict');continue;}
    matched++;
  }
  for(const [id,rows] of runtime){
    if(!legacy.has(id))hold('runtime_approval_missing_from_compatibility_source');
  }
  const receipt={legacyRows:legacyRecords.length,legacyKeys:legacy.size,runtimeRows:runtimeRecords.length,runtimeKeys:runtime.size,matchedKeys:matched,heldKeys:Object.values(holds).reduce((a,b)=>a+b,0),holds};
  if(receipt.heldKeys){
    const error=new Error('Approved excerpt source reconciliation required; no complete replacement export or cursor was issued.');
    error.statusCode=409;error.coverage={...receipt,complete:false,checkpointBlocked:true};throw error;
  }
  return {...receipt,complete:true,checkpointBlocked:false};
}
