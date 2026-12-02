import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
const app=fs.readFileSync(new URL('../public/app.js',import.meta.url),'utf8');
const fn=n=>app.match(new RegExp(`^(?:async )?function ${n}\\([\\s\\S]*?^}\\n`,'m'))[0];
function view(records=[],mode='current_titles',visible=[]){
  const c=vm.createContext({pendingReviewDataLoaded:true,currentPendingRecords:records,excerptReviewTask:null,
    elements:{bookSelect:{value:''}},getVisibleReviewBookSummaries:()=>visible,getSelectedReviewFilter:()=>mode,
    isVideoReviewRecord:r=>r.intakeMode==='video',getPendingVideoRecords:()=>records.filter(r=>r.intakeMode==='video')});
  vm.runInContext(fn('getReviewQueueEmptyMessage')+fn('getEmptyStateMessage'),c);return c;
}
test('empty books with pending videos is explicitly clear for books and points to video work',()=>{
  const c=view(Array.from({length:46},()=>({intakeMode:'video'})));
  assert.match(c.getReviewQueueEmptyMessage(),/book excerpt review queue is clear.*46 video excerpts are waiting.*Video excerpts/);
  assert.equal(c.getEmptyStateMessage(),c.getReviewQueueEmptyMessage());
});
test('hidden pending book records never produce an all-clear message',()=>{
  const c=view([{intakeMode:'book',bookTitle:'Other release'}]);
  assert.match(c.getReviewQueueEmptyMessage(),/No books match.*Other pending book excerpts remain/);
  assert.doesNotMatch(c.getReviewQueueEmptyMessage(),/queue is clear/);
});
test('unloaded data and populated views are not reported as clear',()=>{
  const c=view();c.pendingReviewDataLoaded=false;assert.equal(c.getReviewQueueEmptyMessage(),'');
  assert.equal(view([{intakeMode:'book'}],'all',[{title:'Book'}]).getReviewQueueEmptyMessage(),'');
  assert.match(view([{intakeMode:'video'}],'videos',[{title:'Video'}]).getEmptyStateMessage(),/Choose an event or video/);
});
test('video and assignment empty states stay scoped to their respective queues',()=>{
  const c=view([],'videos');assert.match(c.getReviewQueueEmptyMessage(),/video excerpt review queue is clear/);
  c.excerptReviewTask={videoFileIds:['one']};assert.equal(c.getReviewQueueEmptyMessage(),'No pending excerpts remain for this video assignment.');
});
test('malformed pending response is a load error, never an empty-queue success',async()=>{
  const status=[];let applied=false;
  const c=vm.createContext({Array,Error,requestReviewApi:async()=>({ok:true}),runtimeConfig:{sheetReadFallbackEnabled:false},
    setStatus:m=>status.push(m),applyPendingBookData:()=>{applied=true;}});
  vm.runInContext(fn('loadBooks'),c);assert.equal(await c.loadBooks(),false);
  assert.equal(applied,false);assert.match(status.at(-1),/Book load failed.*incomplete/);
});
