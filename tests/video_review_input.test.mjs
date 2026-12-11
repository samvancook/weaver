import test from 'node:test';
import assert from 'node:assert/strict';
import {acceptVideoReview,reviewInput} from '../video_review_input.mjs';

test('unsigned reviewer cannot save or enqueue', async()=>{
  let writes=0;
  await assert.rejects(acceptVideoReview({}, {rating:'like'}, {
    verify:async()=>{throw Object.assign(Error('authentication_required'),{statusCode:401});},
    save:async()=>{writes++;}
  }), /authentication_required/);
  assert.equal(writes,0);
});
test('identity and import fields cannot be supplied by review client',async()=>{
  const payload={prioritySetId:'event',sourceFileId:'video',rating:'like',email:'forged@example.org',reviewerEmail:'forged@example.org',legacyImport:true,legacyScore:10,legacyNotes:'fake',ratingSource:'legacy_import',publicationRestricted:false,sourceFileName:'fake'};
  let saved;
  await acceptVideoReview({},payload,{verify:async()=>({email:'Real@Example.org'}),save:async p=>{saved=p;return {ok:true};}});
  assert.deepEqual(saved,{prioritySetId:'event',sourceFileId:'video',reviewerEmail:'real@example.org',rating:'like'});
  assert.throws(()=>reviewInput({rating:'invented'},{email:'real@example.org'}),/rating/);
});
