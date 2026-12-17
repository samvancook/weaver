import {runInNewContext} from 'node:vm';
import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {buildApprovedRuntimeFeed,buildApprovedRuntimeExport,exportSince} from '../approved_excerpt_export.mjs';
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
 assert.match(part,/excerptStorageMode !== "sheet"/);assert.match(part,/get_excerpt_records/);assert.match(part,/buildApprovedRuntimeFeed/);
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
