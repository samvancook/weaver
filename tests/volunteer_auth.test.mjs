import test from 'node:test';
import assert from 'node:assert/strict';
import {generateKeyPairSync,sign} from 'node:crypto';
import {createVolunteerVerifier} from '../volunteer_auth.mjs';
const seconds=Math.floor(Date.now()/1000);
const claims={aud:'button-weaver',iss:'https://securetoken.google.com/button-weaver',sub:'user',email:'volunteer@example.org',email_verified:true,iat:seconds-10,auth_time:seconds-10,exp:seconds+1800};
const {publicKey,privateKey}=generateKeyPairSync('rsa',{modulusLength:2048});
function token(c=claims){const input=Buffer.from(JSON.stringify({alg:'RS256',kid:'fixture'})).toString('base64url')+'.'+Buffer.from(JSON.stringify(c)).toString('base64url');return input+'.'+sign('RSA-SHA256',Buffer.from(input),privateKey).toString('base64url');}
const req=t=>({headers:{authorization:'Bearer '+t,'x-weaver-session':'curator'}});
function verifier(getRoster=async email=>({email,status:'active'})){
  return createVolunteerVerifier({getRoster,fetchImpl:async()=>({ok:true,headers:new Headers({'cache-control':'max-age=300'}),json:async()=>({fixture:publicKey.export({type:'spki',format:'pem'})})})});
}
test('real signed Firebase-shaped token is verified; roster removal takes immediate effect',async()=>{
  let status='active';const verify=verifier(async email=>({email,status}));
  assert.equal((await verify(req(token()))).email,claims.email);status='removed';
  await assert.rejects(verify(req(token())),/active curator list/);
});
test('wrong project, issuer, signature, expiry, verification, subject and missing auth are refused',async()=>{
  const verify=verifier();
  await assert.rejects(verify({headers:{}}),/authentication_required/);
  await assert.rejects(verify({headers:{authorization:'Bearer '+token()}}),/authentication_required/);
  for(const change of [{aud:'other'},{iss:'https://other'},{exp:seconds-1},{email_verified:false},{sub:''},{auth_time:seconds+60},{iat:seconds+60}])await assert.rejects(verify(req(token({...claims,...change}))));
  const forged=token().split('.');forged[1]=Buffer.from(JSON.stringify({...claims,email:'admin@buttonpoetry.com'})).toString('base64url');
  await assert.rejects(verify(req(forged.join('.'))),/token_invalid/);
});
