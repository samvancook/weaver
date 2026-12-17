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
