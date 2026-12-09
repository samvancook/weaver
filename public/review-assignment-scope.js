// Shared scoped links contain only existing event/file IDs, never access grants.
(function(root){
 function scope(items,search,eventId){const p=new URLSearchParams(search);if(!p.has('reviewFiles'))return items;
  if(p.getAll('reviewFiles').length!==1||p.getAll('videoSet').length!==1||p.get('videoSet')!==eventId||p.has('video')||p.has('task'))throw Error('Invalid assigned review scope. No unrelated videos were opened.');
  const ids=p.get('reviewFiles').split(',');if(!ids.length||ids.length>50||new Set(ids).size!==ids.length||ids.some(id=>!/^[-\w]{15,100}$/.test(id)))throw Error('Invalid assigned video IDs. No unrelated videos were opened.');
  const selected=new Set(ids);const result=items.filter(x=>selected.has(x.sourceFileId)||(x.versionSourceFileIds||[]).some(id=>selected.has(id)));
  if(ids.some(id=>!result.some(x=>x.sourceFileId===id||(x.versionSourceFileIds||[]).includes(id))))throw Error('An assigned video is unavailable in this event. No other work was substituted.');
  return result;
 }
 root.WeaverAssignmentScope=Object.freeze({scope});
})(globalThis);
