import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
const server=fs.readFileSync(new URL('../server.mjs',import.meta.url),'utf8');
const fn=name=>{const match=server.match(new RegExp(`^function ${name}\\([\\s\\S]*?^}\\n`,'m'));assert.ok(match,name);return match[0];};
function builder(){
 const context={SHEET_SOURCE_CONFIG:vm.runInNewContext('('+server.match(/const SHEET_SOURCE_CONFIG = (\{[\s\S]*?^\});/m)[1]+')'),
  resolveGraphicsAuthor:v=>String(v),resolvePublishingBookMeta:()=>null,
  parseIntakeMetadataFromNotes:()=>({}),parseChicagoSheetTimestampToIso:v=>v,
  resolveExcerptPoemKey:()=>({poemKey:'BPP-test'}),extractGoogleDriveFileId:()=>null};
 vm.createContext(context);vm.runInContext(['cleanSheetWhitespace','normalizeDecision','normalizeReviewDecisionValue','isSheetYes','isAcceptedExcerptReviewDecision','getSheetExcerptReviewDecision','buildApprovedExcerptExportRecordFromSheetRow'].map(fn).join('\n'),context);
 return context.buildApprovedExcerptExportRecordFromSheetRow;
}
function source(video=false){const r=Array(65).fill('');Object.assign(r,{0:'2026-12-01T00:00:00Z',2:video?'Add a quote from a video':'Add a quote from a book',24:'weaver:source',25:'Poet',26:'Reviewed title',27:'  Opening *word*\nsecond “line”\n',28:'Reviewed book',34:'Y',46:'MATCH',47:'Shifted helper book',48:'weaver:source',49:'Poet',54:'ACCEPT'});if(video)Object.assign(r,{9:'Video poet',11:'Video title',12:r[27],13:'Video book'});return r;}
for(const video of [false,true]){
 test(`approved ${video?'video':'book'} uses reviewed identity instead of shifted validation cells`,()=>{
  const row=source(video),before=structuredClone(row),r=builder()(row,0);
  assert.equal(r.canonical.canonicalAuthor,r.author);assert.equal(r.canonical.canonicalPoemTitle,r.poemTitle);assert.equal(r.canonical.canonicalBookTitle,r.bookTitle);
  assert.equal(r.author,video?'Video poet':'Poet');assert.equal(r.poemTitle,video?'Video title':'Reviewed title');assert.equal(r.excerptText,row[27]);
  assert.equal(r.sourceRecordId,'weaver:source');assert.equal(r.approval.approvedForUse,true);assert.deepEqual(row,before);
 });
 test(`explicit ${video?'video':'book'} correction overrides survive both export projections`,()=>{
  const row=source(video);Object.assign(row,{56:'Curated poet',57:'Curated title',58:'Curated book',59:'  Curated *text*\nwith indentation\n'});
  const before=structuredClone(row),r=builder()(row,0);
  assert.equal(r.author,'Curated poet');assert.equal(r.canonical.canonicalAuthor,'Curated poet');assert.equal(r.canonical.canonicalPoemTitle,'Curated title');assert.equal(r.canonical.canonicalBookTitle,'Curated book');assert.equal(r.excerptText,row[59]);assert.equal(r.status.correctionApplied,true);assert.deepEqual(row,before);
 });
}
test('conflicting validation suggestions do not override reviewed identity even when they look plausible',()=>{
 const row=source();Object.assign(row,{47:'Another book',48:'Another poet',49:'Another title'});
 const r=builder()(row,0);assert.equal(r.canonical.canonicalAuthor,'Poet');assert.equal(r.canonical.canonicalPoemTitle,'Reviewed title');assert.equal(r.canonical.canonicalBookTitle,'Reviewed book');
});
test('metadata repair does not turn rejection, correction or exclusion into approval',()=>{
 for(const [column,value] of [[54,'REJECT'],[54,'NEEDS_CORRECTION'],[29,'Y']]){const row=source();row[column]=value;assert.equal(builder()(row,0),null);}
});
