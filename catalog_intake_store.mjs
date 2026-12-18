// Weaver-owned receipt ledger. No source/approval collection is writable here.
export function createCatalogIntakeStore({getToken,fetchImpl=fetch}) {
 const base='https://firestore.googleapis.com/v1/projects/button-weaver-internal/databases/weaverledger/documents';
 const key=id=>{if(!/^[a-f0-9]{64}$/.test(id))throw Error('Invalid Catalog delivery key');return id;};
 async function request(path,options={}) {
  const r=await fetchImpl(base+'/'+path,{...options,redirect:'error',signal:AbortSignal.timeout(20000),headers:{Authorization:'Bearer '+await getToken(),'Content-Type':'application/json'}});
  if(r.status===404&&(!options.method||options.method==='GET'))return null;
  if([409,412].includes(r.status))return {conflict:true};
  if(!r.ok)throw Error('Catalog delivery storage unavailable ('+r.status+'); reconcile before another attempt');
  return r.json();
 }
 const decode=d=>{if(!d)return null;if(typeof d.updateTime!=='string'||!d.updateTime||typeof d.fields?.json?.stringValue!=='string')throw Error('Unverified Catalog ledger readback');return {value:JSON.parse(d.fields.json.stringValue),version:d.updateTime};};
 async function write(path,value,version=null) {
  const condition=version?'currentDocument.updateTime='+encodeURIComponent(version):'currentDocument.exists=false';
  const r=await request(path+'?'+condition,{method:'PATCH',body:JSON.stringify({fields:{json:{stringValue:JSON.stringify(value)}}})});
  if(r.conflict)return null;const saved=decode(r);if(JSON.stringify(saved.value)!==JSON.stringify(value))throw Error('Catalog ledger write readback differs from requested state');return saved;
 }
 return {
  control:async()=>decode(await request('catalogIntakeControl/current')),
  initialize:value=>write('catalogIntakeControl/current',value),
  async entries(){let pageToken='';const rows=[],seen=new Set(),tokens=new Set();do{const u=new URL(base+'/catalogIntakeDeliveries');u.searchParams.set('pageSize','1000');if(pageToken)u.searchParams.set('pageToken',pageToken);const d=await request(u.pathname.split('/documents/')[1]+u.search);for(const doc of d?.documents||[]){const row=decode(doc);if(key(doc.name.split('/').at(-1))!==row.value.sourceKey||seen.has(row.value.sourceKey))throw Error('Catalog delivery identity mismatch');seen.add(row.value.sourceKey);rows.push(row);}pageToken=d?.nextPageToken||'';if(pageToken&&tokens.has(pageToken))throw Error('Repeated Catalog ledger page');if(pageToken)tokens.add(pageToken);}while(pageToken);return rows;},
  create:value=>write('catalogIntakeDeliveries/'+key(value.sourceKey),value),
  update:(value,version)=>{if(!version)throw Error('Catalog delivery update requires a current version');return write('catalogIntakeDeliveries/'+key(value.sourceKey),value,version);}
 };
}
