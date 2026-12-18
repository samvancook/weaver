import {createHash} from 'node:crypto';
const text = v => String(v ?? '').trim();
const yes = v => v === true || v === 1 || /^(?:y|yes|true|1)$/i.test(text(v));
function isIsoStamp(value) {
  const match=text(value).match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})$/);
  if(!match||!Number.isFinite(Date.parse(value)))return false;
  const [year,month,day,hour,minute,second]=match.slice(1).map(Number),date=new Date(0);
  date.setUTCFullYear(year,month-1,day);date.setUTCHours(hour,minute,second,0);
  return date.getUTCFullYear()===year&&date.getUTCMonth()===month-1&&date.getUTCDate()===day
    &&date.getUTCHours()===hour&&date.getUTCMinutes()===minute&&date.getUTCSeconds()===second;
}
export function exportSince(value='') {
  if (!text(value)) return null;
  if (!isIsoStamp(value)) {
    const e=new Error('since must be an ISO 8601 timestamp with timezone');e.statusCode=400;throw e;
  }
  return Date.parse(value);
}
function iso(value) {
  const v=text(value);
  return isIsoStamp(v) ? new Date(v).toISOString() : null;
}
export function buildApprovedRuntimeExport(record, {approvedVideoFileIds=new Set()}={}) {
  const decision=text(record.reviewDecision).toUpperCase();
  if (yes(record.excluded)||yes(record.needsCorrection)||['REJECT','NEEDS_CORRECTION','RETURN_TO_REVIEW'].includes(decision)) return null;
  if (!['ACCEPT','ACCEPT_SKIP_GRAPHIC'].includes(decision) && !(decision===''&&yes(record.approvedForUse))) return null;
  const sourceRecordId=text(record.sourceRecordId||record.recordId),author=text(record.correctedAuthor||record.author),
    poemTitle=text(record.correctedPoemTitle||record.poemTitle),bookTitle=text(record.correctedBookTitle||record.bookTitle),
    excerptText=String(record.correctedExcerptText||record.excerptText||''),sourceUpdatedAt=iso(record.updatedAt);
  if (!sourceRecordId||!author||!poemTitle||!excerptText.trim()) return null;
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
    approval:{reviewDecision:'approve',approvedForUse:true,approvedForQuoteImage:graphic,approvedForGraphics:decision!=='ACCEPT_SKIP_GRAPHIC'&&yes(record.approvedForGraphics??record.approvedForQuoteImage)},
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

const sourceKey = record => JSON.stringify([text(record.sourceKind)||'weaver',text(record.sourceRecordId||record.recordId)]);
function stable(value) {
  if(Array.isArray(value))return value.map(stable);
  if(value&&typeof value==='object')return Object.fromEntries(Object.keys(value).sort().map(k=>[k,stable(value[k])]));
  return value;
}
const digest = value => createHash('sha256').update(JSON.stringify(stable(value))).digest('hex');
const groupSources = rows => {
  const groups=new Map();
  for(const row of rows){const id=sourceKey(row);if(!text(row.sourceRecordId||row.recordId))throw new Error('Source observation has no identity');if(!groups.has(id))groups.set(id,[]);groups.get(id).push(row);}
  return groups;
};
const approvedCandidate = r => !yes(r.excluded)&&!yes(r.needsCorrection)
  && (['ACCEPT','ACCEPT_SKIP_GRAPHIC'].includes(text(r.reviewDecision).toUpperCase())
      ||(!text(r.reviewDecision)&&yes(r.approvedForUse)));
const approvedStateDifferences = (old,next) => [
  ...(String(old.excerptText??'')===String(next.excerptText??'')?[]:['excerptText']),
  ...['author','poemTitle','bookTitle','poemKey','sourceEvent','sourceVideoFileId','contentType','releaseCatalog','bookShortener','curationRating','curationLegacyScore','curationNotes'].filter(k=>text(old[k])!==text(next[k])),
  ...['approvedForUse','approvedForQuoteImage','approvedForGraphics'].filter(k=>old.approval?.[k]!==next.approval?.[k]).map(k=>'approval.'+k)
];
const sameApprovedState = (old,next) => approvedStateDifferences(old,next).length===0;

// Catalog v2 is a reconciliation export, not a replacement of the operational
// approval source. Every historical key/observation receives a disposition.
// Unknown identities/times remain held; no source or receipt is written here.
export function buildCatalogApprovalFeed({legacyRecords,runtimeSourceRecords,approvedVideoFileIds=new Set(),since=''}={}) {
  if(!Array.isArray(legacyRecords)||!Array.isArray(runtimeSourceRecords))throw new Error('Complete source arrays are required');
  const boundary=exportSince(since),legacy=groupSources(legacyRecords),runtime=groupSources(runtimeSourceRecords),assessments=new Map();
  for(const [key,rows] of runtime){
    let output=null,reason=null;
    if(rows.length!==1)reason='repeated_runtime_identity';
    else{
      try{output=buildApprovedRuntimeExport(rows[0],{approvedVideoFileIds});if(!output)reason='runtime_state_not_exportable';}
      catch{reason='runtime_update_time_unverified';}
    }
    assessments.set(key,{output,reason});
  }
  const keys=new Set(legacy.keys());
  // Do not expose pending runtime-only submissions. Approved runtime-only
  // candidates are accounted for as holds, with digests rather than their text.
  for(const [key,rows] of runtime)if(rows.some(approvedCandidate))keys.add(key);
  const records=[],held=[],dispositions=[],legacyObservationIds=new Set();
  let beforeBoundary=0,legacyKeysWithoutRuntimeExport=0;
  for(const key of [...keys].sort()){
    const olds=legacy.get(key)||[],raw=runtime.get(key)||[],assessment=assessments.get(key)||{output:null,reason:'missing_runtime_source'},next=assessment.output;
    const [sourceKind,sourceRecordId]=JSON.parse(key);
    if(olds.length&&!next)legacyKeysWithoutRuntimeExport++;
    const observations=olds.map(row=>{
      const observationId=digest({schema:'weaver-legacy-observation-v1',record:row});
      if(legacyObservationIds.has(observationId))throw new Error('Repeated source observation: complete source read must be reconciled');
      legacyObservationIds.add(observationId);
      return {observationId,sourceRow:Number(row.sourceRow)||null,contentHash:digest({author:row.author,poemTitle:row.poemTitle,bookTitle:row.bookTitle,excerptText:row.excerptText}),
        legacyTimeValue:row.sourceUpdatedAt??null,legacyTimeMeaning:'source_creation_time_not_verified_update'};
    }).sort((a,b)=>a.observationId.localeCompare(b.observationId));
    // Hash only the source facts relevant to eligibility/content. Never expose
    // submitter email, staff notes or a private raw sourcePayload in this feed.
    const runtimeVersions=raw.map(row=>digest(Object.fromEntries(['sourceRecordId','recordId','sourceRow','author','poemTitle','bookTitle','excerptText','poemKey','reviewDecision','approvedForUse','approvedForQuoteImage','approvedForGraphics','excluded','needsCorrection','duplicateGroupId','correctedAuthor','correctedPoemTitle','correctedBookTitle','correctedExcerptText','sourceEvent','sourceVideoFileId','contentType','releaseCatalog','bookShortener','curationRating','curationLegacyScore','curationNotes','updatedAt'].map(k=>[k,row[k]??null])))).sort();
    let reason=null;
    if(olds.length>1)reason='repeated_source_identity';
    else if(/^weaver:row-\d+$/.test(sourceRecordId))reason='unstable_legacy_row_identity';
    else if(!olds.length)reason='runtime_only_approval';
    else if(raw.length>1)reason='repeated_runtime_identity';
    else if(!next)reason=assessment.reason;
    else if(sourceKey(next)!==key)reason='source_identity_conflict';
    else if(!sameApprovedState(olds[0],next))reason='source_state_conflict';
    // Approval is preserved, but Catalog intake requires a verified poem identity.
    else if(!text(next.poemKey))reason='missing_poem_key';
    const base={sourceKind,sourceRecordId,legacyObservations:observations,runtimeVersionHashes:runtimeVersions};
    if(reason){
      const item={...base,disposition:'held',reason,...(reason==='source_state_conflict'?{conflictingFields:approvedStateDifferences(olds[0],next)}:{}),sourceUpdatedAt:null,sourceApprovedAt:null};
      held.push(item);dispositions.push(item);
    }else{
      const returned=boundary===null||Date.parse(next.sourceUpdatedAt)>=boundary;
      const payload={...next,sourcePayload:{schemaVersion:2,sourceKind,sourceRecordId,
        legacyObservationIds:observations.map(o=>o.observationId),runtimeVersionHashes:runtimeVersions,
        effectiveApprovedState:{author:next.author,poemTitle:next.poemTitle,bookTitle:next.bookTitle,excerptText:next.excerptText,poemKey:next.poemKey,approval:next.approval},
        sourceUpdatedAt:next.sourceUpdatedAt,sourceApprovedAt:next.sourceApprovedAt,
        provenance:'matching_approved_source_observations',privateIntakeFieldsIncluded:false}};
      dispositions.push({...base,disposition:returned?'eligible_returned':'eligible_before_boundary',sourceUpdatedAt:next.sourceUpdatedAt,
        excerptHash:next.excerptHash,excerptHashAlgorithm:next.excerptHashAlgorithm,
        recordPayloadSha256:digest(payload),recordPayloadHashAlgorithm:'weaver-stable-json-sha256-v1'});
      if(returned)records.push(payload);else beforeBoundary++;
    }
  }
  const accounted=new Set(dispositions.map(sourceKey));
  const unaccountedLegacyKeys=[...legacy.keys()].filter(k=>!accounted.has(k));
  if(unaccountedLegacyKeys.length||legacyObservationIds.size!==legacyRecords.length||accounted.size!==keys.size)throw new Error('Source coverage accounting failed');
  const reasons={};for(const item of held)reasons[item.reason]=(reasons[item.reason]||0)+1;
  const sourceCoverage={complete:true,meaning:'all_source_keys_accounted_not_all_intake_ready',legacyRows:legacyRecords.length,legacyKeys:legacy.size,
    accountedLegacyKeys:legacy.size,accountedLegacyObservations:legacyObservationIds.size,unaccountedLegacyKeys:0,
    legacyKeysWithoutRuntimeExport,previouslyMissingLegacyKeysAccounted:legacyKeysWithoutRuntimeExport,
    runtimeSourceRecords:runtimeSourceRecords.length,sourceKeys:keys.size,eligibleKeys:records.length+beforeBoundary,
    returnedEligibleKeys:records.length,eligibleBeforeBoundary:beforeBoundary,heldKeys:held.length,holds:reasons};
  const sourceSnapshotHash=digest({schema:'weaver-catalog-approval-v2',dispositions:dispositions.map(r=>({...r,disposition:r.disposition.startsWith('eligible_')?'eligible':r.disposition}))});
  const sourceImportId='weaver-catalog-v2-'+digest({sourceSnapshotHash,since:boundary===null?null:new Date(boundary).toISOString()});
  records.sort((a,b)=>a.sourceUpdatedAt.localeCompare(b.sourceUpdatedAt)||sourceKey(a).localeCompare(sourceKey(b)));
  return {ok:true,schemaVersion:2,protocol:'weaver-catalog-approval-v2',sourceImportId,sourceSnapshotHash,
    exportOnly:true,sourceCoverage,records,held,sourceDispositions:dispositions,
    checkpoint:{blocked:held.length>0,reason:held.length?'unresolved_source_dispositions':null,
      nextSince:held.length?null:(records.at(-1)?.sourceUpdatedAt|| (boundary===null?null:new Date(boundary).toISOString()))}};
}
