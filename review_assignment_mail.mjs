// Adapted from PP functions/author-invite-mail.js; Mandrill remains the sole sender.
export async function sendAssignmentMail({apiKey,email,message,tag='weaver-review-assignment',fetchImpl=fetch}){
 if(!['weaver-review-assignment','weaver-volunteer-curation'].includes(tag))throw Error('Invalid review email tag');
 if(!apiKey)return {status:'not_sent',reason:'mail_not_configured'};
 try{const r=await fetchImpl('https://mandrillapp.com/api/1.0/messages/send',{method:'POST',headers:{'Content-Type':'application/json'},signal:AbortSignal.timeout(15000),body:JSON.stringify({key:apiKey,async:false,message:{from_email:'sam@buttonpoetry.com',from_name:'Button Poetry',to:[{email,type:'to'}],headers:{'Reply-To':'sam@buttonpoetry.com'},subject:message.subject,text:message.text,track_opens:false,track_clicks:false,tags:[tag]}})});
  if(r.status>=400&&r.status<500)return {status:'not_sent',reason:'provider_rejected_request'};
  if(!r.ok)return {status:'uncertain'};const data=await r.json(),d=Array.isArray(data)?data[0]:null;
  if(d&&['sent','queued'].includes(d.status)&&typeof d._id==='string'&&d._id.length>0&&String(d.email).toLowerCase()===email)return {status:d.status,messageId:String(d._id||'')};
  if(d&&['rejected','invalid'].includes(d.status)&&String(d.email).toLowerCase()===email)return {status:'not_sent',reason:'provider_rejected_recipient'};
  return {status:'uncertain'};
 }catch{return {status:'uncertain'};}
}
