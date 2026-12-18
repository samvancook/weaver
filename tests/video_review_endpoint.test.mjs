import test from 'node:test';
import assert from 'node:assert/strict';
import {spawn} from 'node:child_process';
import net from 'node:net';
import {once} from 'node:events';

test('actual HTTP review and curation routes refuse unsigned requests before storage',async t=>{
  const probe=net.createServer();probe.listen(0,'127.0.0.1');await once(probe,'listening');const port=probe.address().port;await new Promise(resolve=>probe.close(resolve));
  const child=spawn(process.execPath,['server.mjs'],{cwd:new URL('../',import.meta.url),env:{...process.env,PORT:String(port),K_SERVICE:'',WEAVER_CURATION_FIREBASE_CONFIG:'',WEAVER_CURATOR_EMAIL_ENABLED:'false',WEAVER_CURATOR_SIGNIN_EMAIL_ENABLED:'false'},stdio:['ignore','pipe','pipe']});
  t.after(()=>child.kill());
  await Promise.race([new Promise((resolve,reject)=>{child.stdout.on('data',b=>{if(b.toString().includes('server running'))resolve();});child.once('exit',code=>reject(Error('Server exited '+code)));}),new Promise((_,reject)=>setTimeout(()=>reject(Error('Server start timed out')),10000).unref())]);
  const base=`http://127.0.0.1:${port}`;
  for(const path of ['/api/intake/video-review','/api/curate/votes','/api/admin/curation/mail/send','/api/internal/catalog-intake/tick']){
    const r=await fetch(base+path,{method:'POST',headers:{'Content-Type':'application/json'},body:'{malformed'});
    assert.equal(r.status,401,path);assert.equal((await r.json()).ok,false);
  }
  for(const action of ['options','progress']){const r=await fetch(base+'/api/admin/review-assignments/'+action);assert.equal(r.status,401);assert.equal(r.headers.get('cache-control'),'no-store');}
  const events=await fetch(base+'/api/curate/events');assert.equal(events.status,401);
  const page=await fetch(base+'/curate');assert.equal(page.status,200);assert.match(await page.text(),/Volunteer curation/);
  const config=await(await fetch(base+'/api/curate/config')).json();assert.equal(config.enabled,false);assert.equal(config.emailSignInEnabled,false);
});
