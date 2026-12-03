import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {GoogleAuth,OAuth2Client} from 'google-auth-library';

// Reuse existing authorization. Never starts sign-in, grants IAM, or logs tokens.
export async function getGoogleOperatorAuth({
  authFile=process.env.WEAVER_AUTH_FILE||path.join(os.homedir(),'.clasprc.json'),
  explicitAuthFile=Boolean(process.env.WEAVER_AUTH_FILE),
  getDefaultClient=()=>new GoogleAuth({scopes:['https://www.googleapis.com/auth/cloud-platform']}).getClient()
}={}){
  if(fs.existsSync(authFile)){
    const c=JSON.parse(fs.readFileSync(authFile)).tokens?.default;
    if(!c?.client_id||!c?.refresh_token)throw Error('Existing Google/clasp connection is incomplete');
    const client=new OAuth2Client(c.client_id,c.client_secret);client.setCredentials(c);return client;
  }
  if(explicitAuthFile)throw Error('Explicit WEAVER_AUTH_FILE is missing; no alternate identity was selected');
  return getDefaultClient();
}
