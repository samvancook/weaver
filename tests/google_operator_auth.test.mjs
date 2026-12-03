import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {getGoogleOperatorAuth} from '../scripts/google-operator-auth.mjs';
test('existing operator authorization remains preferred without starting another login',async()=>{
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),'weaver-auth-fixture-'));
  try{const file=path.join(dir,'fixture.json');fs.writeFileSync(file,JSON.stringify({tokens:{default:{client_id:'fixture',refresh_token:'fixture-only'}}}));
    const client=await getGoogleOperatorAuth({authFile:file,getDefaultClient:()=>{throw Error('Unexpected fallback');}});
    assert.equal(client.credentials.refresh_token,'fixture-only');
  }finally{fs.rmSync(dir,{recursive:true,force:true});}
});
test('cloud/default identity works without a workstation clasp file',async()=>{
  const expected={cloudIdentity:true};assert.equal(await getGoogleOperatorAuth({authFile:'/nonexistent-weaver-test-connection',explicitAuthFile:false,getDefaultClient:()=>expected}),expected);
});
test('explicit missing or incomplete connections fail instead of silently selecting another identity',async()=>{
  let selected=false;const getDefaultClient=()=>{selected=true;};
  await assert.rejects(getGoogleOperatorAuth({authFile:'/nonexistent-weaver-test-connection',explicitAuthFile:true,getDefaultClient}),/Explicit.*missing/);
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),'weaver-auth-fixture-'));
  try{const file=path.join(dir,'fixture.json');fs.writeFileSync(file,'{}');await assert.rejects(getGoogleOperatorAuth({authFile:file,getDefaultClient}),/incomplete/);}finally{fs.rmSync(dir,{recursive:true,force:true});}
  assert.equal(selected,false);
});
