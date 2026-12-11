// Verify Firebase ID tokens against Google's current signing certificates.
// Staff OAuth tokens continue through verifyAdministrativeCaller, unchanged.
export function createVolunteerVerifier({projectId='button-weaver',getRoster,fetchImpl=fetch,verifyJwt,now=Date.now}) {
  let certificates,expiresAt=0;
  return async req=>{
    const token=String(req.headers.authorization||'').match(/^Bearer\s+(\S+)$/i)?.[1];
    const fail=(message,code=401)=>{throw Object.assign(Error(message),{statusCode:code});};
    if(!token||req.headers['x-weaver-session']!=='curator')fail('curator_authentication_required');
    let header;
    try{if(token.length>16384||token.split('.').length!==3)throw Error();header=JSON.parse(Buffer.from(token.split('.')[0],'base64url').toString('utf8'));}catch{fail('curator_token_invalid');}
    if(header.alg!=='RS256'||typeof header.kid!=='string'||!header.kid)fail('curator_token_invalid');
    if(!certificates||expiresAt<=now()){
      const r=await fetchImpl('https://www.googleapis.com/robot/v1/metadata/x509/securetoken@system.gserviceaccount.com',{signal:AbortSignal.timeout(10000)});
      if(!r.ok)fail('curator_identity_verification_unavailable',503);
      certificates=await r.json();expiresAt=now()+Math.min(3600,Number((r.headers.get('cache-control')||'').match(/max-age=(\d+)/)?.[1]||60))*1000;
    }
    if(!Object.hasOwn(certificates,header.kid))fail('curator_token_invalid');
    let claims;
    try {
      if(verifyJwt)claims=await verifyJwt(token,certificates,projectId);
      else {
        const {OAuth2Client}=await import('google-auth-library');
        const ticket=await new OAuth2Client().verifySignedJwtWithCertsAsync(token,certificates,projectId,[`https://securetoken.google.com/${projectId}`],3600);
        claims=ticket.getPayload();
      }
    }catch{fail('curator_token_invalid');}
    const seconds=Math.floor(now()/1000);
    if(claims?.aud!==projectId||claims?.iss!==`https://securetoken.google.com/${projectId}`||typeof claims.sub!=='string'||!claims.sub||claims.sub.length>128
      ||!Number.isFinite(claims.exp)||claims.exp<=seconds||!Number.isFinite(claims.iat)||claims.iat>seconds
      ||!Number.isFinite(claims.auth_time)||claims.auth_time>seconds||claims.email_verified!==true
      ||typeof claims.email!=='string'||!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(claims.email))fail('curator_verified_identity_required');
    const email=claims.email.trim().toLowerCase();
    // Re-read on every request. Pausing/removal takes effect without token expiry.
    const roster=await getRoster(email);
    if(roster?.email!==email||roster?.status!=='active')fail('You are not on the active curator list. Contact Button Poetry.',403);
    return {email,subject:claims.sub,kind:'curator',roster};
  };
}
