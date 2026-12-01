import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
const app=fs.readFileSync(new URL('../public/app.js',import.meta.url),'utf8');
const server=fs.readFileSync(new URL('../server.mjs',import.meta.url),'utf8');
function fn(source,name){const m=source.match(new RegExp(`^(?:async )?function ${name}\\([\\s\\S]*?^}\\n`,'m'));assert.ok(m,name);return m[0];}
const fields={correctedAuthor:'Poet',correctedTitle:'Poem',correctedBookTitle:'Book',correctedExcerpt:'Original text'};
const selectors={'.corrected-author':'correctedAuthor','.corrected-title':'correctedTitle','.corrected-book-title':'correctedBookTitle','.corrected-excerpt':'correctedExcerpt'};
function card(decision='needs_correction',edits={},overrides={}){
 const saved=Object.fromEntries(Object.keys(fields).map(k=>[k,overrides[k]||'']));const defaults={...fields,...overrides};
 return {dataset:{sourceRow:'2',recordId:'source-2',correctionDefaults:JSON.stringify(defaults),correctionOverrides:JSON.stringify(saved)},
 querySelector:s=>s==='input[type="radio"]:checked'?{value:decision}:s==='.correction-note'?{value:'Check punctuation'}:selectors[s]?{value:edits[selectors[s]]??defaults[selectors[s]]}:null};
}
function collect(c){const context=vm.createContext({elements:{correctionList:{querySelectorAll:()=>[c]}},currentValidationByRecordId:new Map()});
 vm.runInContext(['normalizeDecision','normalizeCorrectionNote','getEffectiveReviewDecision','collectUpdatesFromContainer','collectCorrectionUpdates','filterChangedUpdates'].map(n=>fn(app,n)).join('\n'),context);return context;}
const row={sourceRow:2,recordId:'source-2',author:'Poet',title:'Poem',bookTitle:'Book',excerptText:'Original text',excerptReviewDecision:'NEEDS_CORRECTION',correctionNote:'Check punctuation'};
test('untouched prefilled corrections are not submitted or converted into new source overrides',()=>{
 const c=collect(card());const updates=c.collectCorrectionUpdates();for(const key of Object.keys(fields))assert.equal(updates[0][key],'');
 assert.equal(c.filterChangedUpdates(updates,[row]).length,0);
});
test('only an actually edited correction field is saved and existing overrides remain intact',()=>{
 const c=collect(card('needs_correction',{correctedTitle:'Fixed title'},{correctedAuthor:'Saved poet'}));const updates=c.collectCorrectionUpdates();
 assert.equal(updates[0].correctedTitle,'Fixed title');assert.equal(updates[0].correctedAuthor,'Saved poet');assert.equal(updates[0].correctedExcerpt,'');
 assert.equal(c.filterChangedUpdates(updates,[{...row,correctedAuthor:'Saved poet'}]).length,1);
});
test('Return to review is explicit while No decision in ordinary review remains a no-op',()=>{
 const c=collect(card(''));const ordinary=c.collectUpdatesFromContainer(c.elements.correctionList);assert.equal(ordinary[0].reviewDecision,'');
 const returned=c.collectCorrectionUpdates();assert.equal(returned[0].reviewDecision,'return_to_review');assert.equal(returned[0].useForQi,false);assert.equal(returned[0].useForInt,false);
 assert.equal(c.filterChangedUpdates(returned,[row]).length,1);
});
test('correction editor stays visible when choosing Return to review or approval in Needs correction',()=>{
 for(const module of ['corrections','review','weird']){
  const toggles=[],events=[];const radio={value:'',checked:true,addEventListener:(_n,f)=>events.push(f)};
  const element={dataset:{},querySelector:s=>s==='.correction-block'?{classList:{toggle:(_name,v)=>toggles.push(v)}}:null,
    querySelectorAll:s=>s.startsWith('input[name=')?[radio]:[]};
  const c=vm.createContext({currentModule:module==='corrections'?'review':'corrections',document:{createElement:()=>element},currentValidationByRecordId:new Map(),
    escapeHtml:v=>String(v||''),escapeAttribute:v=>String(v||''),resolveExcerptDisplayAuthor:r=>r.author,getLibraryBadgeLabel:()=>'',
    buildValidationMarkup:()=>'',resolveWordCount:()=>3,getWordCountBadgeClass:()=>''});
  vm.runInContext(['normalizeDecision','normalizeCorrectionNote','getEffectiveReviewDecision','buildExcerptCard'].map(n=>fn(app,n)).join('\n'),c);
  c.buildExcerptCard(row,'synthetic',module==='corrections');events[0]();assert.equal(toggles[0],module==='corrections');
 }
});
test('saving a note while keeping Needs correction does not remove that record or decrement its count',async()=>{
 let opts,delta;const c=vm.createContext({currentCorrectionExcerpts:[{sourceRow:2},{sourceRow:3}],elements:{correctionBookSelect:{value:'Book'}},
  collectCorrectionUpdates:()=>[],submitExcerptSet:o=>{opts=o;},normalizeDecision:v=>v,renderCorrectionExcerpts:()=>{},updateCorrectionBookOptionCount:(_k,d)=>{delta=d;}});
 vm.runInContext(fn(app,'submitCorrections'),c);await c.submitCorrections();
 opts.afterSaveOptimistic([{sourceRow:2,reviewDecision:'needs_correction'},{sourceRow:3,reviewDecision:'return_to_review'}]);
 assert.deepEqual(Array.from(c.currentCorrectionExcerpts,r=>r.sourceRow),[2]);assert.equal(delta,-1);
});
test('Extra review book counts and visible-row classification agree when author metadata is missing',()=>{
 const c=vm.createContext({currentValidationByRecordId:new Map(),String});
 vm.runInContext(['resolveExcerptDisplayAuthor','getLibraryMatch','isPdfOnlyCatalogValidation','isLikelyCorrectionStatus','isExtraReviewExcerpt','isExtraReviewRecord'].map(n=>fn(app,n)).join('\n'),c);
 for(const canonical of ['', 'Canonical poet']){
  const validation={status:'catalog_match',bookCanonicalAuthor:canonical};const record={recordId:'one',author:'',catalogValidation:validation};
  c.currentValidationByRecordId.set('one',validation);assert.equal(c.isExtraReviewRecord(record),c.isExtraReviewExcerpt(record));assert.equal(c.isExtraReviewRecord(record),!canonical);
 }
});
test('same-save approval handoff uses corrected text and metadata while preserving source identity',()=>{
 const c=vm.createContext({normalizeReviewDecisionValue:v=>v.toUpperCase(),normalizeDecision:v=>v,normalizeExcerptContentType:v=>v,
  resolveExcerptPoemKey:()=>({poemKey:'existing-key'}),cleanSheetWhitespace:v=>String(v||'').trim(),normalizeCurationRating:()=>null,
  normalizeOptionalCurationScore:()=>null,extractGoogleDriveFileId:()=>''});
 vm.runInContext(fn(server,'buildAcceptedExcerptHandoff'),c);
 const h=c.buildAcceptedExcerptHandoff({sourceRow:2,recordId:'same-source',reviewDecision:'accept_skip_graphic',author:'Old author',title:'Old title',bookTitle:'Old book',excerptText:'Old words',correctedAuthor:'Fixed author',correctedTitle:'Fixed title',correctedBookTitle:'Fixed book',correctedExcerpt:'Fixed words'});
 assert.equal(h.sourceRecordId,'same-source');assert.equal(h.excerpt,'Fixed words');assert.equal(h.author,'Fixed author');assert.equal(h.poemTitle,'Fixed title');assert.equal(h.bookTitle,'Fixed book');assert.equal(h.poemKey,'existing-key');
 for(const reviewDecision of ['reject','needs_correction','return_to_review'])assert.equal(c.buildAcceptedExcerptHandoff({reviewDecision}),null);
});
test('legacy graphics flags alone do not turn an untouched displayed record into a new decision',()=>{
 for(const [decision,storedDecision,useForQi] of [['needs_correction','NEEDS_CORRECTION',true],['accept','ACCEPT',false]]){
  const c=collect(card(decision));const updates=c.collectUpdatesFromContainer(c.elements.correctionList);
  assert.equal(c.filterChangedUpdates(updates,[{...row,excerptReviewDecision:storedDecision,useForQi}]).length,0);
 }
});
test('the correction renderer supplies its own screen context even after navigation changes',()=>{
 let options;const c=vm.createContext({currentModule:'review',elements:{correctionList:{},correctionExcerptCountBadge:{}},renderExcerptCollection:(...args)=>{options=args[4];}});
 vm.runInContext(fn(app,'renderCorrectionExcerpts'),c);c.renderCorrectionExcerpts([row]);assert.equal(options.correctionMode,true);
});
