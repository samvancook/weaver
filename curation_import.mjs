import {createHash} from 'node:crypto';
import {curatorKey} from './curation_store.mjs';
const email=v=>String(v||'').trim().toLowerCase();
const validEmail=v=>/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);
export function planCuratorRoster({members=[],profiles=[],removed=[],existing=[]}={}) {
  const byEmail=new Map(),held=[];
  const removal=new Set(removed.map(r=>email(r.email||r))),current=new Map(existing.map(r=>[email(r.email),r]));
  const people=new Map(profiles.filter(r=>validEmail(email(r.email))).map(r=>[email(r.email),r]));
  for(const member of members){
    const id=email(member.email||member.email_address);
    if(!validEmail(id)){held.push({reason:'invalid_email'});continue;}
    const status=removal.has(id)?'removed':member.status==='subscribed'?'active':'paused';
    const prior=current.get(id),profile=people.get(id)||{};
    // An existing pause/removal always wins over historical subscription state.
    const final=prior&&['paused','removed'].includes(prior.status)?prior.status:status;
    const value={email:id,name:String(prior?.name||profile.name||member.name||'').trim(),status:final,
      profile:{favoritePoet:String(profile.favoritePoet||''),firstBook:String(profile.firstBook||''),mostRecentBook:String(profile.mostRecentBook||''),howFound:String(profile.howFound||'')},
      source:'volunteer_curators_migration'};
    const duplicate=byEmail.get(id);
    if(duplicate&&duplicate.status!==value.status){value.status=[duplicate.status,value.status].includes('removed')?'removed':'paused';}
    byEmail.set(id,value);
  }
  for(const id of removal){if(validEmail(id)&&!byEmail.has(id))byEmail.set(id,{email:id,name:current.get(id)?.name||'',status:'removed',source:'volunteer_curators_migration'});}
  const rows=[...byEmail.values()].sort((a,b)=>a.email.localeCompare(b.email));
  return {dryRun:true,rows,held,counts:rows.reduce((out,r)=>(out[r.status]++,out),{active:0,paused:0,removed:0}),
    writes:rows.filter(r=>JSON.stringify(r)!==JSON.stringify(current.get(r.email))).map(r=>({id:curatorKey(r.email),record:r}))};
}

// Use exact Drive IDs only. Title or filename similarity never maps a vote.
export function planLegacyScores({votes=[],files=[],existing=[]}={}){
  const map=new Map(),held=[],latest=new Map();let duplicateRows=0;
  for(const file of files){
    const key=file.driveFileId||file.sourceFileId;
    if(!key||!file.prioritySetId||!file.sourceFileId)continue;
    if(map.has(key)&&JSON.stringify(map.get(key))!==JSON.stringify(file))map.set(key,null);else if(!map.has(key))map.set(key,file);
  }
  const existingByIdentity=new Map(existing.map(r=>[[r.prioritySetId,r.sourceFileId,email(r.reviewerEmail)].join('|'),r]));
  for(const vote of votes){
    const file=map.get(vote.driveFileId),score=vote.score;
    if(!file){held.push({spreadsheetId:vote.spreadsheetId,tab:vote.tab,row:vote.row,reason:map.has(vote.driveFileId)?'ambiguous_drive_id':'unmatched_drive_id'});continue;}
    if(typeof score!=='number'||!Number.isFinite(score)||score<0||score>10){held.push({spreadsheetId:vote.spreadsheetId,tab:vote.tab,row:vote.row,reason:'invalid_score'});continue;}
    const raw=email(vote.reviewerEmail),name=String(vote.reviewerName||'').trim().toLowerCase();
    // Names alone are not globally unique. Missing email stays scoped to its
    // source tab and row and can never impersonate a current verified account.
    if(!validEmail(raw)&&(!vote.spreadsheetId||!vote.tab||!Number.isInteger(vote.row))){held.push({reason:'missing_reviewer_provenance'});continue;}
    const reviewer=validEmail(raw)?raw:`legacy-${createHash('sha256').update(JSON.stringify([vote.spreadsheetId,vote.tab,name||vote.row])).digest('hex')}@anonymous.invalid`;
    const identity=[file.prioritySetId,file.sourceFileId,reviewer].join('|'),prior=latest.get(identity);
    const reviewedAt=Date.parse(vote.reviewedAt);
    if(!Number.isFinite(reviewedAt)){held.push({spreadsheetId:vote.spreadsheetId,tab:vote.tab,row:vote.row,reason:'invalid_reviewed_at'});continue;}
    const record={prioritySetId:file.prioritySetId,sourceFileId:file.sourceFileId,reviewerEmail:reviewer,legacyImport:true,
      legacyScore:score,legacyNotes:String(vote.notes||''),legacyReviewedAt:new Date(reviewedAt).toISOString(),legacySourceSpreadsheetId:vote.spreadsheetId,legacySource:'numeric_curation_form'};
    if(prior&&prior.legacyScore===score&&prior.legacyReviewedAt===record.legacyReviewedAt){duplicateRows++;continue;}
    if(prior&&prior.legacyReviewedAt===record.legacyReviewedAt&&prior.legacyScore!==score){held.push({identity,reason:'conflicting_same_time_vote'});latest.set(identity,{...prior,held:true});continue;}
    if(!prior||record.legacyReviewedAt>prior.legacyReviewedAt)latest.set(identity,record);
  }
  const rows=[],unchanged=[],protectedCurrent=[];
  for(const [identity,row]of latest){
    if(row.held)continue;
    const prior=existingByIdentity.get(identity);
    if(prior?.rating&&prior.ratingSource!=='legacy_import'){protectedCurrent.push(identity);continue;}
    if(prior&&Number(prior.legacyScore)===row.legacyScore&&String(prior.legacyReviewedAt)>=row.legacyReviewedAt){unchanged.push(identity);continue;}
    if(prior&&String(prior.legacyReviewedAt)>row.legacyReviewedAt){unchanged.push(identity);continue;}
    rows.push(row);
  }
  const groups=new Map();
  for(const row of latest.values()){if(row.held)continue;const key=[row.prioritySetId,row.sourceFileId].join('|');if(!groups.has(key))groups.set(key,[]);groups.get(key).push(row.legacyScore);}
  return {dryRun:true,rows,held,duplicateRows,unchanged:unchanged.length,protectedCurrent:protectedCurrent.length,matchedVideos:groups.size,
    passesScoreAndReviewerRule:[...groups.values()].filter(scores=>scores.length>=5&&scores.reduce((a,b)=>a+b,0)/scores.length>=8.5).length,
    pipelineEnqueued:false};
}
