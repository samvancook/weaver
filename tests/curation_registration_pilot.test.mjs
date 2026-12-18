import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs';import vm from 'node:vm';
const file=fs.readFileSync(new URL('../integrations/footage-helper/CurationRegistrationPilot.gs',import.meta.url),'utf8');
const PAGES='PAGES footage from Rudy Francisco 2026';
function scope(){const props={},ownerChecks={n:0};const s={weaverRequireOwner_:()=>ownerChecks.n++,PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]||null})}};vm.createContext(s);vm.runInContext(file,s);return {s,props,approve:(eventName=PAGES)=>props.WEAVER_CURATION_PILOT_APPROVAL=JSON.stringify({eventName,previewKey:'k'}),checks:()=>ownerChecks.n};}
test('pilot rejects every other event and defaults to disabled for production appends',()=>{const f=scope();assert.throws(()=>f.s.curationProductionGuard_('MPMU',false),/one configured pilot event/);assert.throws(()=>f.s.curationProductionGuard_('PAGES footage from Rudy Francisco 2026',true),/not authorized/);f.s.curationProductionGuard_('PAGES footage from Rudy Francisco 2026',false);f.approve();f.s.curationProductionGuard_('PAGES footage from Rudy Francisco 2026',true);assert.equal(f.checks(),4);});
test('owner can move the single pilot to the chosen /curate event; an approval for another event does not carry over',()=>{
 const f=scope();f.approve(PAGES);f.props.WEAVER_CURATION_PILOT_EVENT='Pilot Night 2027';
 assert.throws(()=>f.s.curationProductionGuard_(PAGES,false),/one configured pilot event/);
 assert.throws(()=>f.s.curationProductionGuard_('Pilot Night 2027',true),/not authorized/);
 f.approve('Pilot Night 2027');f.s.curationProductionGuard_('Pilot Night 2027',true);
});
test('a Weaver link added next to an existing Google Form changes only the link list',()=>{
 const {s}=scope(),form='https://docs.google.com/forms/d/e/legacy/viewform',url='https://weaver.buttonpoetry.com/curate?event=pilot';
 const before={event:{curationLinks:[form],needs:false,eventNeeds:false,ready:false,closed:false,picker:false},otherHashes:{curation:'a'},pickerMatches:true};
 const after=structuredClone(before);after.event.curationLinks=[form,url];
 assert.equal(s.curationPilotVerifyDerived_(before,after,url,false),true);
 const dropped=structuredClone(after);dropped.event.curationLinks=[url];assert.equal(s.curationPilotVerifyDerived_(before,dropped,url,false),false);
 const flipped=structuredClone(after);flipped.event.ready=true;assert.equal(s.curationPilotVerifyDerived_(before,flipped,url,false),false);
 assert.equal(s.curationPilotVerifyDerived_(before,before,url,true),true);
});
test('production verifier preserves unrelated hashes and requires exact restoration',()=>{
 const {s}=scope(),before={event:{curationLinks:[],needs:true,eventNeeds:true,ready:false,closed:false,picker:false},otherHashes:{curation:'a',needs:'b',eventNeeds:'c',ready:'d',closed:'e',picker:'f'},pickerMatches:true};
 const after={event:{curationLinks:['https://weaver/task'],needs:false,eventNeeds:false,ready:true,closed:false,picker:true},otherHashes:{...before.otherHashes},pickerMatches:true};
 assert.equal(s.curationPilotVerifyDerived_(before,after,'https://weaver/task',false),true);
 for(const key of Object.keys(before.otherHashes)){const bad=structuredClone(after);bad.otherHashes[key]='changed';assert.equal(s.curationPilotVerifyDerived_(before,bad,'https://weaver/task',false),false,key);}
 assert.equal(s.curationPilotVerifyDerived_(before,before,'https://weaver/task',true),true);
 const changed=structuredClone(before);changed.event.closed=true;assert.equal(s.curationPilotVerifyDerived_(before,changed,'https://weaver/task',true),false);
});
test('shared spreadsheet adapter still refuses arbitrary production use and guards before source append',()=>{
 let writes=0,guardCalls=0;const source={getLastColumn:()=>99,appendRow:()=>writes++};const audit={};const book={getId:()=> 'production',getSheetByName:name=>name==='Form Responses 1'?source:name==='Curation'?{}:null};
 const s={RETITLE_CONFIG:{spreadsheetId:'production'},curationProductionGuard_:(_event,write)=>{guardCalls++;if(write)throw Error('disabled');}};vm.createContext(s);vm.runInContext(fs.readFileSync(new URL('../integrations/footage-helper/CurationRegistration.gs',import.meta.url),'utf8'),s);
 assert.throws(()=>s.curationRegistrationSpreadsheetStore_(book,{eventName:'PAGES'}),/not an allowed destination/);
 assert.throws(()=>s.curationRegistrationSpreadsheetStore_(book,{eventName:'PAGES'},{pilot:true,auditBook:book}),/not an allowed destination/);
 const ownAudit={getId:()=> 'own-audit',getSheetByName:()=>audit};const store=s.curationRegistrationSpreadsheetStore_(book,{eventName:'PAGES'},{pilot:true,auditBook:ownAudit,action:'register'});
 assert.throws(()=>store.append({}),/disabled/);assert.equal(writes,0);assert.equal(guardCalls,2);
});
