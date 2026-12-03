import test from 'node:test';
import assert from 'node:assert/strict';
import {assertIsolated,assertBackupUri,documentDigest,assertNoCredentials,main} from '../scripts/weaver-recovery.mjs';
test('production and foreign database targets are rejected before any credentials or API calls',async()=>{
  for(const id of ['weaverledger','(default)','poetryplease','../weaverledger','weaver-restorecheck-']){
    assert.throws(()=>assertIsolated(id));
    await assert.rejects(main(['import','--database',id,'--uri','gs://button-weaver-internal-recovery/firestore/test']));
  }
  assertIsolated('weaver-restorecheck-20261203');
});
test('exports and imports cannot target another bucket or traversal path',()=>{
  for(const uri of ['gs://other-project/firestore/test','gs://button-weaver-internal-recovery/other/test','gs://button-weaver-internal-recovery/firestore/../test'])assert.throws(()=>assertBackupUri(uri));
  assertBackupUri('gs://button-weaver-internal-recovery/firestore/weaverledger-20261203-162800');
});
test('restore comparison ignores database prefixes and key order but preserves document identity, types and array order',()=>{
  const doc=(database,id,fields)=>({name:`projects/button-weaver-internal/databases/${database}/documents/records/${id}`,fields});
  const a=doc('weaverledger','one',{a:{stringValue:'text'},b:{arrayValue:{values:[{integerValue:'1'},{integerValue:'2'}]}}});
  const b=doc('weaver-restorecheck-test','one',{b:a.fields.b,a:a.fields.a});
  assert.equal(documentDigest([a]),documentDigest([b]));
  assert.notEqual(documentDigest([a]),documentDigest([{...b,name:b.name.replace('/one','/two')}]));
  assert.notEqual(documentDigest([a]),documentDigest([doc('weaver-restorecheck-test','one',{...b.fields,a:{integerValue:'1'}})]));
  const reversed=structuredClone(b);reversed.fields.b.arrayValue.values.reverse();assert.notEqual(documentDigest([a]),documentDigest([reversed]));
});
test('cloud evidence rejects resolved credentials while permitting Secret Manager references',()=>{
  for(const key of ['refresh_token','private_key','apiKey','access_token'])assert.throws(()=>assertNoCredentials({nested:[{[key]:'must not leave the operator connection'}]}));
  assertNoCredentials({env:[{name:'POETRY_PLEASE_API_KEY',valueFrom:{secretKeyRef:{name:'secret-name',key:'latest'}}}]});
});
