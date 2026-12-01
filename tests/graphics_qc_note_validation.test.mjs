import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
const server=fs.readFileSync(new URL('../server.mjs',import.meta.url),'utf8');
const app=fs.readFileSync(new URL('../public/app.js',import.meta.url),'utf8');
const fn=(s,n)=>s.match(new RegExp(`^(?:async )?function ${n}\\([\\s\\S]*?^}\\n`,'m'))[0];
const c=vm.createContext({String,Array,Set,Number,Error,
  cleanSheetWhitespace:x=>String(x||'').trim(),
  GRAPHICS_QC_REJECT_REASON_LABELS:new Map([['mismatched_graphic','Mismatched graphic'],['correct_and_recreate','Correct and recreate'],['final_reject','Final reject']])});
vm.runInContext(['normalizeGraphicsQcDecision','normalizeGraphicsQcRejectReason','parseGraphicsQcStructuredNoteServer','validateGraphicsQcRejection','validateGraphicsQcBatch'].map(n=>fn(server,n)).join('\n'),c);
const defaults='Correct and recreate: choose the metadata and/or aesthetic issue, then add any needed details.';
const update=(note,extra={})=>({storageTarget:'firestore',pigCompletionId:'one',graphicsRequestId:'request-one',qcDecision:'reject',qcNote:note,...extra});
test('generated headers, default text and whitespace cannot satisfy required repair notes',()=>{
  for(const note of [
    'Reject reason: Mismatched graphic',
    'Reject reason: Mismatched graphic\nDetails: Mismatched graphic: the image and excerpt are not the same piece.',
    'Reject reason: Correct and recreate\nMetadata issue: Wrong title',
    `Reject reason: Correct and recreate\nMetadata issue: Wrong title\nDetails: ${defaults}`,
    'Reject reason: Correct and recreate\nAesthetic issue: Other\nDetails:   ',
    'Reject reason: Correct and recreate\nMetadata issue: No metadata correction\nAesthetic issue: No aesthetic adjustment',
  ])assert.throws(()=>c.validateGraphicsQcBatch([update(note)]),/required QC repair details/);
});
test('actual mismatch and metadata instructions pass; named aesthetic categories and final reject need no new note',()=>{
  for(const note of [
    'Reject reason: Mismatched graphic\nDetails: This image is another poem; compare the first line.',
    'Reject reason: Correct and recreate\nMetadata issue: Wrong title\nDetails: Change the title to the saved poem title.',
    'Reject reason: Correct and recreate\nAesthetic issue: Better line breaks',
    'Reject reason: Final reject',
  ])assert.equal(c.validateGraphicsQcBatch([update(note)]).length,1);
});
test('a missing repair note rejects the batch before any QC source operation',async()=>{
  const calls=[];c.ensurePigCompletedGraphicsSheetServer=async()=>calls.push('write');
  vm.runInContext(fn(server,'saveGraphicsQcToSheets'),c);
  await assert.rejects(c.saveGraphicsQcToSheets([update('Reject reason: Correct and recreate\nAesthetic issue: Other')]),/No decisions were saved/);
  assert.equal(calls.length,0);
});
test('the browser checks actual details rather than its generated structured reason',async()=>{
  const statuses=[];let requests=0;
  const ui=vm.createContext({isSaving:false,getSelectedGraphicsMode:()=> 'qc',
    collectGraphicsQcUpdates:()=>[{qcDecision:'reject',rejectReason:'mismatched_graphic',qcNote:'Reject reason: Mismatched graphic',qcDetailText:''}],
    filterChangedGraphicsQcUpdates:x=>x,setStatus:s=>statuses.push(s),adminFetch:async()=>{requests++;}});
  vm.runInContext(fn(app,'submitGraphicsQc'),ui);await ui.submitGraphicsQc();
  assert.equal(requests,0);assert.match(statuses.at(-1),/missing QC detail/);
});
