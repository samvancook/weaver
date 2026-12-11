import {createHash} from 'node:crypto';
export const curatorKey = email => createHash('sha256').update(String(email).trim().toLowerCase()).digest('hex');

// Same keyless REST/CAS path as review_assignment_store; only Weaver's ledger.
export function createCurationStore({getToken,fetchImpl=fetch}) {
  const root='https://firestore.googleapis.com/v1/projects/button-weaver-internal/databases/weaverledger/documents';
  const collections=new Set(['curators','reviewerPreferences','curationEvents','curationVoteAttempts','curationMailBatches','curationRateLimits','curatorUnsubscribes']);
  function valid(collection,id) {
    if(!collections.has(collection)||!id||!/^[a-zA-Z0-9_-]{1,200}$/.test(id)) throw Error('Invalid curation storage key');
  }
  async function request(url,options={}) {
    const response=await fetchImpl(url,{...options,signal:AbortSignal.timeout(20000),headers:{Authorization:`Bearer ${await getToken()}`,'Content-Type':'application/json'}});
    if(response.status===404&&(!options.method||options.method==='GET'))return null;
    if(!response.ok)throw Object.assign(Error(`Curation storage unavailable (${response.status}); reload before retrying`),{statusCode:[409,412].includes(response.status)?409:503});
    return response.json();
  }
  const decode=d=>d?{value:JSON.parse(d.fields.json.stringValue),version:d.updateTime}:null;
  return {
    async read(collection,id){valid(collection,id);return decode(await request(`${root}/${collection}/${id}`));},
    async write(collection,id,value,version=null){
      valid(collection,id);
      return request(root+':commit',{method:'POST',body:JSON.stringify({writes:[{
        update:{name:root.replace('https://firestore.googleapis.com/v1/','')+`/${collection}/${id}`,fields:{json:{stringValue:JSON.stringify(value)}}},
        currentDocument:version?{updateTime:version}:{exists:false}
      }]})});
    },
    async list(collection){
      if(!collections.has(collection))throw Error('Invalid curation collection');
      const rows=[];let pageToken='';
      do{const url=new URL(`${root}/${collection}`);url.searchParams.set('pageSize','1000');if(pageToken)url.searchParams.set('pageToken',pageToken);
        const d=await request(url);for(const doc of d?.documents||[])rows.push({...decode(doc),id:doc.name.split('/').at(-1)});pageToken=d?.nextPageToken||'';
      }while(pageToken);
      return rows;
    }
  };
}
