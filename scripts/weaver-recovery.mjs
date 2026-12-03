#!/usr/bin/env node
// Weaver-only cloud backup tooling. Imports can target isolated test databases only.
import fs from 'node:fs';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {createHash} from 'node:crypto';
import {getGoogleOperatorAuth} from './google-operator-auth.mjs';

export const PROJECT='button-weaver-internal';
export const SOURCE='weaverledger';
export const BUCKET='button-weaver-internal-recovery';
const api='https://firestore.googleapis.com/v1/';
const source=`projects/${PROJECT}/databases/${SOURCE}`;
export function assertIsolated(id){
  if(!/^weaver-restorecheck-[a-z0-9-]+$/.test(id||'')||id.length>63)
    throw Error('Only a weaver-restorecheck-* database is allowed; production imports are forbidden');
}
export function assertBackupUri(uri){
  if(!new RegExp(`^gs://${BUCKET}/firestore/[a-zA-Z0-9/_-]+$`).test(uri||''))
    throw Error('Use the dedicated Weaver recovery bucket and a firestore/ prefix');
}
export function canonical(value){
  if(Array.isArray(value))return value.map(canonical);
  if(value&&typeof value==='object')return Object.fromEntries(Object.keys(value).sort().map(k=>[k,canonical(value[k])]));
  return value;
}
export function documentDigest(documents){
  const rows=documents.map(d=>({path:d.name.split('/documents/')[1],fields:canonical(d.fields||{})}));
  rows.sort((a,b)=>a.path.localeCompare(b.path));
  return createHash('sha256').update(JSON.stringify(rows)).digest('hex');
}
export function assertNoCredentials(value){
  if(Array.isArray(value)){value.forEach(assertNoCredentials);return;}
  if(!value||typeof value!=='object')return;
  for(const [key,v] of Object.entries(value)){
    if(/^(access_token|refresh_token|client_secret|private_key|password|api_key|apiKey)$/i.test(key)&&typeof v==='string'&&v.trim())
      throw Error('Evidence must not include resolved credentials');
    assertNoCredentials(v);
  }
}
export async function main(argv=process.argv.slice(2)){
  const mode=argv.shift(),o={};
  for(let i=0;i<argv.length;i+=2){if(!argv[i]?.startsWith('--')||!argv[i+1])throw Error('Use --name value pairs');o[argv[i].slice(2)]=argv[i+1];}
  const modes=['status','protect','bucket','export','create-test','import','verify','operation','save-evidence'];
  if(!modes.includes(mode))throw Error('Use '+modes.join(', '));
  if(['create-test','import','verify'].includes(mode))assertIsolated(o.database);
  if(['export','import'].includes(mode))assertBackupUri(o.uri);
  if(mode==='export'&&(!o.snapshot||!/^\d{4}-\d\d-\d\dT\d\d:\d\d:00(?:\.000)?Z$/.test(o.snapshot)))
    throw Error('A whole-minute UTC --snapshot is required for a consistent export');
  const a=await getGoogleOperatorAuth();
  const request=async(url,method='GET',data,params)=> (await a.request({url,method,data,params,headers:{'x-goog-user-project':PROJECT,...(Buffer.isBuffer(data)?{'Content-Type':'application/octet-stream'}:{})}})).data;
  const get=p=>request(api+p);
  let result;
  if(mode==='status'){
    result={database:await get(source),schedules:await get(source+'/backupSchedules'),backups:await get(`projects/${PROJECT}/locations/nam5/backups`)};
  }else if(mode==='protect'){
    const before=await get(source);let operation=null;
    if(before.pointInTimeRecoveryEnablement!=='POINT_IN_TIME_RECOVERY_ENABLED')
      operation=await request(api+source,'PATCH',{name:source,pointInTimeRecoveryEnablement:'POINT_IN_TIME_RECOVERY_ENABLED'},{updateMask:'point_in_time_recovery_enablement'});
    const schedules=await get(source+'/backupSchedules');
    let daily=(schedules.backupSchedules||[]).find(s=>s.dailyRecurrence);
    if(!daily)daily=await request(api+source+'/backupSchedules','POST',{retention:'1209600s',dailyRecurrence:{}});
    else if(parseInt(daily.retention,10)<1209600)
      daily=await request(api+daily.name,'PATCH',{retention:'1209600s'},{updateMask:'retention'});
    result={operation,dailySchedule:daily,database:await get(source)};
  }else if(mode==='bucket'){
    let bucket;try{bucket=await request('https://storage.googleapis.com/storage/v1/b/'+BUCKET);}catch(e){
      if(e.response?.status!==404)throw e;
      bucket=await request('https://storage.googleapis.com/storage/v1/b','POST',{
        name:BUCKET,location:'US',storageClass:'STANDARD',
        iamConfiguration:{uniformBucketLevelAccess:{enabled:true},publicAccessPrevention:'enforced'},
        labels:{application:'weaver',purpose:'recovery'}
      },{project:PROJECT});
    }
    if(String(bucket.projectNumber)!=='912447899335')throw Error('Backup bucket is not in the Weaver project');
    if(!bucket.iamConfiguration?.uniformBucketLevelAccess?.enabled||bucket.iamConfiguration?.publicAccessPrevention!=='enforced')
      throw Error('Backup bucket must enforce uniform access and public access prevention');
    result={name:bucket.name,location:bucket.location,projectNumber:bucket.projectNumber,iamConfiguration:bucket.iamConfiguration};
  }else if(mode==='export'){
    // This never writes source documents. The managed service writes directly to GCS.
    result=await request(api+source+':exportDocuments','POST',{outputUriPrefix:o.uri,snapshotTime:o.snapshot});
  }else if(mode==='create-test'){
    const target=`projects/${PROJECT}/databases/${o.database}`;
    try{result=await get(target);}catch(e){
      if(e.response?.status!==404)throw e;
      result=await request(api+`projects/${PROJECT}/databases`,'POST',{
        locationId:'nam5',type:'FIRESTORE_NATIVE',concurrencyMode:'PESSIMISTIC',
        appEngineIntegrationMode:'DISABLED',deleteProtectionState:'DELETE_PROTECTION_DISABLED'
      },{databaseId:o.database});
    }
  }else if(mode==='import'){
    // Hard guard above deliberately provides no production override.
    const existing=await request(api+`projects/${PROJECT}/databases/${o.database}/documents:listCollectionIds`,'POST',{pageSize:1});
    if(existing.collectionIds?.length)throw Error('Restore test target is not empty; reconcile it before any retry');
    result=await request(api+`projects/${PROJECT}/databases/${o.database}:importDocuments`,'POST',{inputUriPrefix:o.uri});
  }else if(mode==='operation'){
    if(!o.name?.startsWith(`projects/${PROJECT}/databases/`))throw Error('Use a Weaver database operation name');
    result=await get(o.name);
  }else if(mode==='verify'){
    if(!o.snapshot)throw Error('Use the export snapshot time');
    const target=`projects/${PROJECT}/databases/${o.database}`;
    async function collections(db,time){
      let token='',all=[];do{const d=await request(api+db+'/documents:listCollectionIds','POST',{pageSize:1000,...(time?{readTime:time}:{}),...(token?{pageToken:token}:{})});all.push(...(d.collectionIds||[]));token=d.nextPageToken||'';}while(token);return all.sort();
    }
    async function documents(db,id,time){
      let token='',all=[];do{const d=await request(api+db+'/documents/'+encodeURIComponent(id),'GET',undefined,{pageSize:1000,...(time?{readTime:time}:{}),...(token?{pageToken:token}:{})});all.push(...(d.documents||[]));token=d.nextPageToken||'';}while(token);return all;
    }
    const expected=await collections(source,o.snapshot),actual=await collections(target);
    if(JSON.stringify(expected)!==JSON.stringify(actual))throw Error('Source/restored collection lists differ');
    const rows=[];let total=0;
    for(const id of expected){
      const before=await documents(source,id,o.snapshot),after=await documents(target,id);
      const expectedHash=documentDigest(before),actualHash=documentDigest(after);
      const equal=before.length===after.length&&expectedHash===actualHash;
      rows.push({collection:id,sourceCount:before.length,restoredCount:after.length,sourceSha256:expectedHash,restoredSha256:actualHash,equal});total+=before.length;
    }
    // The complete managed export count catches unverified nested documents.
    if(!o['export-count']||total!==Number(o['export-count']))throw Error(`Root readback ${total} differs from complete export count ${o['export-count']}; nested-data verification remains open`);
    result={ok:rows.every(r=>r.equal),checkedAt:new Date().toISOString(),sourceDatabase:SOURCE,restoredDatabase:o.database,snapshotTime:o.snapshot,collections:rows,totalDocuments:total,completeExportCount:Number(o['export-count']),productionWrites:false};
    if(!result.ok)throw Error('Restored content differs from the source snapshot');
  }else if(mode==='save-evidence'){
    if(!o.file||!o.object?.startsWith('evidence/')||o.object.includes('..'))throw Error('Use --file and an evidence/ object');
    const bytes=fs.readFileSync(o.file);
    assertNoCredentials(JSON.parse(bytes.toString('utf8')));
    result=await request('https://storage.googleapis.com/upload/storage/v1/b/'+BUCKET+'/o','POST',bytes,{uploadType:'media',name:o.object,ifGenerationMatch:0});
    result={bucket:result.bucket,name:result.name,generation:result.generation,md5Hash:result.md5Hash,size:result.size};
  }
  if(o.output){fs.mkdirSync(path.dirname(path.resolve(o.output)),{recursive:true});fs.writeFileSync(o.output,JSON.stringify(result,null,2),{mode:0o600});}
  console.log(JSON.stringify(result));return result;
}
if(process.argv[1]&&path.resolve(process.argv[1])===fileURLToPath(import.meta.url))
  main().catch(e=>{console.error(JSON.stringify({error:e.response?.data?.error?.message||e.message,status:e.response?.status}));process.exitCode=1;});
