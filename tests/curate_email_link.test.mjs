import test from 'node:test';
import assert from 'node:assert/strict';
import {emailLinkAction} from '../public/curate-auth.js';

function fixture(isLink=false){
  const calls=[];
  const sdk={isSignInWithEmailLink:()=>isLink,signInWithEmailLink:async(...args)=>calls.push(['complete',...args]),sendSignInLinkToEmail:async(...args)=>calls.push(['send',...args])};
  return {calls,sdk,auth:{fixture:true},email:' Reader@Example.org ',href:'https://weaver.test/curate?mode=signIn&oobCode=fixture&event=event-id',origin:'https://weaver.test',eventId:'event-id'};
}
test('disabled email sending makes no Firebase email request',async()=>{
  const f=fixture();await assert.rejects(emailLinkAction({...f,sendingEnabled:false}),/Sending new sign-in emails is paused/);assert.equal(f.calls.length,0);
});
test('an existing email link can complete with email sending paused and clears auth parameters',async()=>{
  const f=fixture(true),r=await emailLinkAction({...f,sendingEnabled:false});
  assert.deepEqual(r,{kind:'completed',cleanUrl:'/curate?event=event-id'});assert.equal(f.calls.length,1);assert.equal(f.calls[0][0],'complete');assert.equal(f.calls[0][2],'reader@example.org');
});
test('enabled sending uses the fixed same-origin curator route and retains assignment scope',async()=>{
  const f=fixture(),r=await emailLinkAction({...f,sendingEnabled:true});assert.equal(r.kind,'sent');assert.equal(f.calls.length,1);
  assert.deepEqual(f.calls[0][3],{url:'https://weaver.test/curate?event=event-id',handleCodeInApp:true});
});
test('invalid email cannot trigger either completion or sending',async()=>{
  const f=fixture(true);await assert.rejects(emailLinkAction({...f,email:'not-an-email',sendingEnabled:true}),/Enter your curator email/);assert.equal(f.calls.length,0);
});
