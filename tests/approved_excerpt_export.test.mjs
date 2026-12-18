import {runInNewContext} from 'node:vm';
import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {buildApprovedRuntimeFeed,buildApprovedRuntimeExport,exportSince,assertApprovedExportCoverage,buildCatalogApprovalFeed} from '../approved_excerpt_export.mjs';
const source=()=>({sourceRecordId:'weaver:example',sourceRow:123,author:'Poet',poemTitle:'Title',bookTitle:'Book',excerptText:'First line\nsecond line',reviewDecision:'ACCEPT',approvedForUse:true,approvedForQuoteImage:true,updatedAt:'2026-12-11T17:33:24.970Z',createdAt:'2026-12-11T16:17:56.873Z',poemKey:'BPP-00001',validation:{canonicalAuthor:'weaver:wrong',matchedPoemTitle:'Poet'}});
test('export uses authoritative source identity and update clock, never shifted validation columns or creation time',()=>{
 const r=buildApprovedRuntimeExport(source());assert.equal(r.canonical.canonicalAuthor,'Poet');assert.equal(r.canonical.canonicalPoemTitle,'Title');assert.equal(r.sourceUpdatedAt,'2026-12-11T17:33:24.970Z');assert.equal(r.sourceApprovedAt,null);assert.equal(r.poemKey,'BPP-00001');assert.equal(r.metadata.lineCount,2);assert.match(r.excerptHash,/^[a-f0-9]{64}$/);
 const corrected=buildApprovedRuntimeExport({...source(),correctedPoemTitle:'Fixed',correctedExcerptText:'Correct words'});assert.equal(corrected.poemTitle,'Fixed');assert.notEqual(corrected.excerptHash,r.excerptHash);
});
test('incremental boundary is numeric and inclusive, invalid clocks cannot silently advance it',()=>{
 const r=source();assert.equal(buildApprovedRuntimeFeed([r],{since:r.updatedAt}).length,1);
 assert.equal(buildApprovedRuntimeFeed([r],{since:'2026-12-11T17:33:24.971Z'}).length,0);
 assert.equal(buildApprovedRuntimeFeed([{...r,updatedAt:'2026-09-15T17:00:00Z'}],{since:'2026-12-01T00:00:00Z'}).length,0);
 assert.throws(()=>exportSince('9/15/2026'),/ISO/);assert.throws(()=>buildApprovedRuntimeFeed([{...r,updatedAt:'9/15/2026'}]),/updatedAt/);
 assert.throws(()=>buildApprovedRuntimeFeed([r,r]),/duplicated/);
});
test('current holds/rejections override prior approval; caption-only is kept and graphics remain off',()=>{
 for(const patch of [{reviewDecision:'REJECT'},{reviewDecision:'NEEDS_CORRECTION'},{reviewDecision:'RETURN_TO_REVIEW'},{excluded:true},{needsCorrection:true},{duplicateGroupId:'video-exact:abc'}])assert.equal(buildApprovedRuntimeExport({...source(),...patch}),null);
 assert.equal(buildApprovedRuntimeExport({...source(),reviewDecision:'ACCEPT_SKIP_GRAPHIC'}).approval.approvedForGraphics,false);
});
test('video source still needs its existing video approval gate and no source mutation occurs',()=>{
 const r={...source(),intakeMode:'video',sourceVideoFileId:'drive-1',bookTitle:''};const before=structuredClone(r);
 assert.equal(buildApprovedRuntimeExport(r),null);assert.ok(buildApprovedRuntimeExport(r,{approvedVideoFileIds:new Set(['drive-1'])}));assert.deepEqual(r,before);
});
test('hosted route reads runtime records and image context excludes the baked excerpt database',()=>{
 const server=readFileSync(new URL('../server.mjs',import.meta.url),'utf8');const part=server.slice(server.indexOf('async function getApprovedExcerptsExportFromSheets('),server.indexOf('async function getCorrectionBooksFromSheets('));
 assert.match(part,/get_excerpt_records/);assert.match(part,/buildCatalogApprovalFeed/);assert.match(part,/getLegacyApprovedExcerptsExportFromSheets/);
 for(const file of ['.dockerignore','.gcloudignore'])assert.doesNotMatch(readFileSync(new URL('../'+file,import.meta.url),'utf8'),/^!data\/excerpt_library_runtime\.db$/m);
});

test('library links use only explicit Catalog IDs; a legacy source row never opens an unrelated entry',()=>{
 const ui=readFileSync(new URL('../public/app.js',import.meta.url),'utf8');
 const start=ui.indexOf('function buildLibraryExcerptLink('),end=ui.indexOf('function slugify(',start);
 const {buildLibraryExcerptLink}=runInNewContext(ui.slice(start,end)+';({buildLibraryExcerptLink})',{URL,window:{location:{origin:'https://weaver.example'}},escapeHtml:v=>v});
 assert.match(buildLibraryExcerptLink({catalogEntryId:2,sourceRow:999}),/entryId=2/);
 assert.doesNotMatch(buildLibraryExcerptLink({catalogEntryId:2,sourceRow:999}),/sourceRow/);
 assert.equal(buildLibraryExcerptLink({sourceRow:2}),'');
});

test('a replacement export cannot omit existing legacy approvals or include unpaired runtime approvals',()=>{
 const r=buildApprovedRuntimeExport(source());
 const old={...r,sourceRecordId:'legacy-stable-id'};
 assert.throws(()=>assertApprovedExportCoverage([r,old],[r]),e=>e.statusCode===409&&e.coverage.holds.missing_runtime_source===1&&e.coverage.checkpointBlocked);
 assert.throws(()=>assertApprovedExportCoverage([r],[r,old]),e=>e.coverage.holds.runtime_approval_missing_from_compatibility_source===1);
 assert.equal(assertApprovedExportCoverage([r],[r]).complete,true);
});
test('repeated identities, row-based identities and conflicting source state stay held without selecting a winner',()=>{
 const r=buildApprovedRuntimeExport(source()),before=structuredClone(r);
 assert.throws(()=>assertApprovedExportCoverage([r,{...r,bookTitle:'Other'}],[r]),e=>e.coverage.holds.repeated_source_identity===1);
 const row={...r,sourceRecordId:'weaver:row-123'};
 assert.throws(()=>assertApprovedExportCoverage([row],[row]),e=>e.coverage.holds.unstable_legacy_row_identity===1);
 assert.throws(()=>assertApprovedExportCoverage([r],[{...r,excerptText:'Different words'}]),e=>e.coverage.holds.source_state_conflict===1);
 assert.deepEqual(r,before);
});

test('Catalog reconciliation accounts for every legacy key and each repeated observation, preserving unresolved source state',()=>{
 const r=source(),known=buildApprovedRuntimeExport(r);
 const legacy=[known,{...known,sourceRecordId:'legacy:absent',sourceRow:124},{...known,sourceRecordId:'repeat',sourceRow:125},{...known,sourceRecordId:'repeat',sourceRow:126,poemTitle:'Other'}];
 const before=structuredClone(legacy),feed=buildCatalogApprovalFeed({legacyRecords:legacy,runtimeSourceRecords:[r]});
 assert.equal(feed.sourceCoverage.complete,true);assert.equal(feed.sourceCoverage.legacyRows,4);assert.equal(feed.sourceCoverage.accountedLegacyObservations,4);
 assert.equal(feed.sourceCoverage.accountedLegacyKeys,3);assert.equal(feed.sourceCoverage.unaccountedLegacyKeys,0);
 assert.equal(feed.records.length,1);assert.equal(feed.held.length,2);assert.equal(feed.held.find(x=>x.sourceRecordId==='repeat').legacyObservations.length,2);
 assert.ok(legacy.every(old=>feed.sourceDispositions.some(d=>d.sourceRecordId===old.sourceRecordId)));
 assert.deepEqual(legacy,before);assert.equal(feed.checkpoint.nextSince,null);
});
test('unknown clocks and row-derived identities stay visible when since is after every observed date',()=>{
 const r=source(),legacy=buildApprovedRuntimeExport(r),row={...legacy,sourceRecordId:'weaver:row-9',sourceRow:9,sourceUpdatedAt:'9/15/2026 09:00:00'};
 const feed=buildCatalogApprovalFeed({legacyRecords:[legacy,row],runtimeSourceRecords:[{...r,updatedAt:'9/15/2026 09:00:00'}],since:'2030-01-01T00:00:00Z'});
 assert.equal(feed.records.length,0);assert.equal(feed.held.length,2);assert.equal(feed.checkpoint.blocked,true);
 assert.equal(feed.held.find(x=>x.sourceRecordId===r.sourceRecordId).reason,'runtime_update_time_unverified');
 assert.equal(feed.held.find(x=>x.sourceRecordId===row.sourceRecordId).sourceUpdatedAt,null);
 assert.equal(feed.held.find(x=>x.sourceRecordId===row.sourceRecordId).legacyObservations[0].legacyTimeValue,row.sourceUpdatedAt);
});
test('batch identity is stable on retries, input order and equivalent boundaries; snapshot identity is independent of since',()=>{
 const r=source(),other={...source(),sourceRecordId:'second',sourceRow:124},legacy=[buildApprovedRuntimeExport(r),buildApprovedRuntimeExport(other)];
 const a=buildCatalogApprovalFeed({legacyRecords:legacy,runtimeSourceRecords:[r,other],since:r.updatedAt});
 const b=buildCatalogApprovalFeed({legacyRecords:[...legacy].reverse(),runtimeSourceRecords:[other,r],since:'2026-12-11T11:33:24.970-06:00'});
 assert.deepEqual(a,b);
 const later=buildCatalogApprovalFeed({legacyRecords:legacy,runtimeSourceRecords:[r,other],since:'2027-01-01T00:00:00Z'});
 assert.equal(later.records.length,0);assert.equal(later.sourceCoverage.eligibleBeforeBoundary,2);assert.equal(later.sourceSnapshotHash,a.sourceSnapshotHash);assert.notEqual(later.sourceImportId,a.sourceImportId);
 const changed=buildCatalogApprovalFeed({legacyRecords:legacy,runtimeSourceRecords:[{...r,updatedAt:'2026-12-12T00:00:00Z'},other]});
 assert.notEqual(changed.sourceSnapshotHash,a.sourceSnapshotHash);
});
test('runtime-only candidates get a disposition without exposing their text, private notes or emails',()=>{
 const privateText='NOT PREVIOUSLY EXPORTED PRIVATE WORDS';const r={...source(),excerptText:privateText,submittedBy:'private@example.test',notes:'PRIVATE NOTE'};
 const feed=buildCatalogApprovalFeed({legacyRecords:[],runtimeSourceRecords:[r]});
 assert.equal(feed.records.length,0);assert.equal(feed.held[0].reason,'runtime_only_approval');assert.equal(feed.sourceCoverage.sourceKeys,1);
 for(const value of [privateText,r.submittedBy,r.notes])assert.ok(!JSON.stringify(feed).includes(value));
});
test('existing PP source calls use only the compatibility source, not Catalog migration readiness',async()=>{
 const server=readFileSync(new URL('../server.mjs',import.meta.url),'utf8');const a=server.indexOf('async function getApprovedExcerptsExportFromSheets('),b=server.indexOf('async function getCatalogApprovedExcerptExport(',a);
 let calls=0;const expected={ok:true,records:[{sourceRecordId:'already-delivered'}]};
 const {getApprovedExcerptsExportFromSheets}=runInNewContext(server.slice(a,b)+';({getApprovedExcerptsExportFromSheets})',{getLegacyApprovedExcerptsExportFromSheets:async o=>{calls++;assert.equal(o.since,'existing');return expected;}});
 assert.equal(await getApprovedExcerptsExportFromSheets({since:'existing'}),expected);assert.equal(calls,1);
});
test('incomplete source pagination cannot return a successful reconciliation export',async()=>{
 const server=readFileSync(new URL('../server.mjs',import.meta.url),'utf8');const a=server.indexOf('async function getCatalogApprovedExcerptExport('),b=server.indexOf('async function getLegacyApprovedExcerptsExportFromSheets(',a);
 const {getCatalogApprovedExcerptExport}=runInNewContext(server.slice(a,b)+';({getCatalogApprovedExcerptExport})',{exportSince,buildCatalogApprovalFeed,appVersion:'test',getApprovedVideoFileIds:async()=>new Set(),getLegacyApprovedExcerptsExportFromSheets:async()=>({ok:true,records:[]}),syncWeaverRuntimeDb:async()=>({ok:true,records:[],count:10})});
 await assert.rejects(getCatalogApprovedExcerptExport(),/Complete approved excerpt sources/);
});

test('a different video parent or publication context is held even when the excerpt words agree',()=>{
 const r=source(),legacy=buildApprovedRuntimeExport(r);
 for(const patch of [{sourceVideoFileId:'another-recording'},{sourceEvent:'Other event'},{releaseCatalog:'Other catalog'},{curationNotes:'New private note'}]){
  const feed=buildCatalogApprovalFeed({legacyRecords:[{...legacy,...patch}],runtimeSourceRecords:[r]});
  assert.equal(feed.records.length,0);assert.equal(feed.held[0].reason,'source_state_conflict');assert.ok(feed.held[0].conflictingFields.includes(Object.keys(patch)[0]));
 }
});
test('eligible sourcePayload preserves approved words and evidence, not private intake fields',()=>{
 const r={...source(),submittedBy:'private@example.test',sourcePayload:{secret:'private-intake'}};
 const feed=buildCatalogApprovalFeed({legacyRecords:[buildApprovedRuntimeExport(r)],runtimeSourceRecords:[r]});
 const payload=feed.records[0].sourcePayload;assert.equal(payload.effectiveApprovedState.excerptText,r.excerptText);
 assert.equal(payload.privateIntakeFieldsIncluded,false);assert.equal(payload.legacyObservationIds.length,1);
 assert.ok(!JSON.stringify(feed).includes(r.submittedBy));assert.ok(!JSON.stringify(feed).includes('private-intake'));
});

test('approved line breaks and outer whitespace are preserved as an exact text version',()=>{
 const r={...source(),excerptText:'  indented opening\nsecond line\n'};
 const approved=buildApprovedRuntimeExport(r);assert.equal(approved.excerptText,r.excerptText);
 const changed=buildCatalogApprovalFeed({legacyRecords:[{...approved,excerptText:r.excerptText.trim()}],runtimeSourceRecords:[r]});
 assert.equal(changed.records.length,0);assert.equal(changed.held[0].reason,'source_state_conflict');
});

test('a confirmed correction is visible by its actual update time, not its old creation clock',()=>{
 const r=source(),before=buildApprovedRuntimeExport(r),corrected={...r,correctedExcerptText:'Corrected approved words',updatedAt:'2026-12-13T00:00:00Z'};
 const result=buildCatalogApprovalFeed({legacyRecords:[{...before,excerptText:corrected.correctedExcerptText}],runtimeSourceRecords:[corrected],since:'2026-12-12T00:00:00Z'});
 assert.equal(result.records.length,1);assert.equal(result.records[0].excerptText,corrected.correctedExcerptText);
 assert.equal(result.records[0].sourceUpdatedAt,corrected.updatedAt.replace('Z','.000Z'));
 assert.notEqual(result.records[0].excerptHash,before.excerptHash);
});
test('the snapshot binds the entire eligible payload, including metadata beyond the matching fields',()=>{
 const r=source(),legacy=buildApprovedRuntimeExport(r),a=buildCatalogApprovalFeed({legacyRecords:[legacy],runtimeSourceRecords:[r]}),b=buildCatalogApprovalFeed({legacyRecords:[legacy],runtimeSourceRecords:[{...r,socialMediaHandle:'author-handle'}]});
 assert.equal(a.records[0].excerptHash,b.records[0].excerptHash);
 assert.notEqual(a.sourceDispositions[0].recordPayloadSha256,b.sourceDispositions[0].recordPayloadSha256);
 assert.notEqual(a.sourceSnapshotHash,b.sourceSnapshotHash);assert.notEqual(a.sourceImportId,b.sourceImportId);
});

test('unzoned ISO timestamps and impossible dates are never assigned an assumed timezone or rollover date',()=>{
 for(const updatedAt of ['2026-12-11T17:33:24','2026-02-30T12:00:00Z','2026-12-11T25:00:00Z']){
  assert.throws(()=>exportSince(updatedAt),/ISO/);
  const r=source(),legacy=buildApprovedRuntimeExport(r),feed=buildCatalogApprovalFeed({legacyRecords:[legacy],runtimeSourceRecords:[{...r,updatedAt}]});
  assert.equal(feed.held[0].reason,'runtime_update_time_unverified');assert.equal(feed.held[0].sourceUpdatedAt,null);
 }
});
test('a runtime source kind cannot silently become a different exported source identity',()=>{
 const r={...source(),sourceKind:'other-source'},legacy={...buildApprovedRuntimeExport(r),sourceKind:'other-source'};
 const feed=buildCatalogApprovalFeed({legacyRecords:[legacy],runtimeSourceRecords:[r]});
 assert.equal(feed.records.length,0);assert.equal(feed.held[0].reason,'source_identity_conflict');
});


test('Catalog holds missing poem keys without changing approvals, compatibility exports or source coverage',()=>{
 const keyed=source();
 const missing=[null,undefined,'','   '].map((poemKey,i)=>({...source(),sourceRecordId:'missing-key-'+i,sourceRow:200+i,poemKey}));
 const runtime=[keyed,...missing],legacy=runtime.map(r=>buildApprovedRuntimeExport(r)),before=structuredClone({runtime,legacy});
 const feed=buildCatalogApprovalFeed({legacyRecords:legacy,runtimeSourceRecords:runtime});
 assert.equal(feed.records.length,1);assert.equal(feed.records[0].sourceRecordId,keyed.sourceRecordId);
 assert.equal(feed.held.length,4);assert.ok(feed.held.every(r=>r.reason==='missing_poem_key'));
 assert.equal(feed.sourceCoverage.sourceKeys,5);assert.equal(feed.sourceCoverage.accountedLegacyObservations,5);
 assert.equal(feed.sourceCoverage.unaccountedLegacyKeys,0);assert.equal(feed.sourceCoverage.holds.missing_poem_key,4);
 assert.equal(feed.sourceCoverage.eligibleKeys,1);assert.equal(feed.sourceCoverage.heldKeys,4);
 assert.deepEqual({runtime,legacy},before);assert.deepEqual(buildApprovedRuntimeFeed(runtime),buildApprovedRuntimeFeed(before.runtime));
 assert.ok(missing.every(r=>buildApprovedRuntimeExport(r).approval.approvedForUse));
 const later=buildCatalogApprovalFeed({legacyRecords:legacy,runtimeSourceRecords:runtime,since:'2030-01-01T00:00:00Z'});
 assert.deepEqual(later.held,feed.held);assert.equal(later.sourceSnapshotHash,feed.sourceSnapshotHash);
 assert.equal(later.checkpoint.blocked,true);assert.equal(later.checkpoint.nextSince,null);
});
test('missing poem keys do not conceal existing identity or approved-state conflicts',()=>{
 const runtime={...source(),poemKey:null},legacy=buildApprovedRuntimeExport(runtime);
 const conflict=buildCatalogApprovalFeed({legacyRecords:[{...legacy,poemTitle:'Different approved title'}],runtimeSourceRecords:[runtime]});
 assert.equal(conflict.held[0].reason,'source_state_conflict');
 const repeated=buildCatalogApprovalFeed({legacyRecords:[legacy,{...legacy,sourceRow:124}],runtimeSourceRecords:[runtime]});
 assert.equal(repeated.held[0].reason,'repeated_source_identity');
 const unpaired=buildCatalogApprovalFeed({legacyRecords:[],runtimeSourceRecords:[runtime]});
 assert.equal(unpaired.held[0].reason,'runtime_only_approval');
});
