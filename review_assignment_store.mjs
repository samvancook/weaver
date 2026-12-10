// Keyless Cloud Run runtime -> existing Weaver Firestore. No workstation auth.
export function createAssignmentStore({getToken,projectId='button-weaver-internal',databaseId='weaverledger',fetchImpl=fetch}){
 const base=`https://firestore.googleapis.com/v1/projects/${projectId}/databases/${databaseId}/documents`;
 const statePath='reviewAssignmentState/current',batchPath=id=>'reviewAssignmentBatches/'+id;
 const encode=value=>({json:{stringValue:JSON.stringify(value)}});
 async function request(url,options={}){const r=await fetchImpl(url,{...options,signal:AbortSignal.timeout(20000),headers:{Authorization:`Bearer ${await getToken()}`,'Content-Type':'application/json'}});if(r.status===404&&(!options.method||options.method==='GET'))return null;if(!r.ok){const e=Error(`Assignment storage request failed (${r.status}). Reload and reconcile before retrying.`);e.statusCode=r.status===409||r.status===412?409:503;throw e;}return r.json();}
 async function read(path){const d=await request(base+'/'+path);return d?{value:JSON.parse(d.fields.json.stringValue),version:d.updateTime}:null;}
 const precondition=version=>version?{updateTime:version}:{exists:false};
 const update=(path,value,version)=>({update:{name:base.replace('https://firestore.googleapis.com/v1/','')+'/'+path,fields:encode(value)},currentDocument:precondition(version)});
 return {state:async()=>await read(statePath)||{value:{reservations:{}},version:null},batch:id=>read(batchPath(id)),
  createBatch:async(batch,state,version)=>request(base+':commit',{method:'POST',body:JSON.stringify({writes:[update(statePath,state,version),update(batchPath(batch.id),batch,null)]})}),
  updateBatch:async(id,value,version)=>request(base+':commit',{method:'POST',body:JSON.stringify({writes:[update(batchPath(id),value,version)]})}),
  batches:async()=>{const rows=[];let pageToken='';do{const u=new URL(base+'/reviewAssignmentBatches');u.searchParams.set('pageSize','1000');if(pageToken)u.searchParams.set('pageToken',pageToken);const d=await request(u);rows.push(...(d.documents||[]).map(x=>JSON.parse(x.fields.json.stringValue)));pageToken=d.nextPageToken||'';}while(pageToken);return rows.sort((a,b)=>b.createdAt.localeCompare(a.createdAt));}
 };
}
