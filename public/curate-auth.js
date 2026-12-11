// Firebase owns email-link verification. Keep sending separate from completing
// a link so setup can be verified while real emails are paused.
export async function emailLinkAction({sdk,auth,email,href,origin,eventId='',sendingEnabled=false}) {
  email=String(email||'').trim().toLowerCase();
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw Error('Enter your curator email.');
  const target=new URL('/curate',origin);
  if(eventId)target.searchParams.set('event',eventId);
  if(sdk.isSignInWithEmailLink(auth,href)) {
    await sdk.signInWithEmailLink(auth,email,href);
    return {kind:'completed',cleanUrl:target.pathname+target.search};
  }
  if(!sendingEnabled)throw Error('Email sign-in is configured. Sending new sign-in emails is paused.');
  await sdk.sendSignInLinkToEmail(auth,email,{url:target.href,handleCodeInApp:true});
  return {kind:'sent'};
}
