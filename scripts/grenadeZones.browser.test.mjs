import assert from 'node:assert/strict';
import { build } from 'esbuild';
import { chromium } from 'playwright';
import http from 'node:http';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
const root=path.resolve(fileURLToPath(new URL('..',import.meta.url)));
const bundle=await build({entryPoints:[path.join(root,'main.js')],bundle:true,format:'esm',platform:'browser',write:false,alias:{'@owlbear-rodeo/sdk':path.join(root,'scripts/fixtures/mockSdk.js')}});
const gmBundle=await build({entryPoints:[path.join(root,'gm-extension/main.js')],bundle:true,format:'esm',platform:'browser',write:false,alias:{'@owlbear-rodeo/sdk':path.join(root,'scripts/fixtures/mockSdk.js')}});
const server=http.createServer(async(req,res)=>{try {const url=new URL(req.url,'http://localhost');if(url.pathname==='/gm-extension/assets/main.js'){res.setHeader('Content-Type','text/javascript');res.end(gmBundle.outputFiles[0].text);return;}if(url.pathname==='/assets/main.js'){res.setHeader('Content-Type','text/javascript');res.end(bundle.outputFiles[0].text);return;}const file=path.resolve(root,'.'+decodeURIComponent(url.pathname==='/'?'/index.html':url.pathname));if(!file.startsWith(root+path.sep)){res.writeHead(403);res.end();return;}res.setHeader('Content-Type',file.endsWith('.css')?'text/css':file.endsWith('.html')?'text/html':'application/octet-stream');res.end(await fs.readFile(file));}catch{res.writeHead(404);res.end();}});
await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
const browser=await chromium.launch(process.env.PLAYWRIGHT_CHANNEL?{channel:process.env.PLAYWRIGHT_CHANNEL}:process.env.PLAYWRIGHT_EXECUTABLE?{executablePath:process.env.PLAYWRIGHT_EXECUTABLE,args:['--no-sandbox']}:{});
try{
 const page=await browser.newPage({viewport:{width:900,height:1200}}),errors=[];page.setDefaultTimeout(10000);page.on('pageerror',e=>errors.push(e.message));
 await page.addInitScript(()=>{globalThis.odysseyInitialInventory={version:5,magazines:[],items:[
  {id:'frag',name:'Frag',kind:'consumable',subtype:'grenade',quantity:9,blastRadius:3,blastDamage:10},
  {id:'smoke',name:'Smoke',kind:'consumable',subtype:'grenade',quantity:9,blastRadius:4,effectDuration:'5 rounds',bonuses:{attributes:{Perception:-2},skills:{}}},
  {id:'emp',name:'EMP',kind:'consumable',subtype:'grenade',quantity:9,blastRadius:2,empStrength:10},
  {id:'quiet',name:'Quiet',kind:'consumable',subtype:'grenade',quantity:9,blastRadius:2,blastDamage:10,leaveZone:false}]};});
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-od-action="add-item"]').waitFor({state:'attached'});
 const zones=()=>page.evaluate(()=>window.odysseyTest.state.items.filter(i=>i.metadata&&i.metadata['com.codex.body-hp/grenade-zone']).map(i=>({id:i.id,name:i.name,kind:i.metadata['com.codex.body-hp/grenade-zone'].kind,w:i.width,x:i.position.x,y:i.position.y,color:i.fillColor,locked:i.locked,disableHit:i.disableHit,layer:i.layer,shape:i.shapeType})));
 const stock=id=>page.evaluate(id=>window.odysseyTest.data().odyssey.inventory.items.find(i=>i.id===id).quantity,id);
 const idle=async()=>{await page.waitForFunction(()=>![...document.querySelectorAll('button[data-od-action]')].some(b=>b.disabled));};
 const throwItem=async(id,x,y)=>{for(let i=0;i<30;i++){try{await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));const b=page.locator('[data-od-action="throw-grenade"][data-id="'+id+'"]');await b.scrollIntoViewIfNeeded({timeout:1000});await b.click({timeout:1000,position:{x:200,y:4}});break;}catch{await page.waitForTimeout(100);}}
  await page.waitForFunction(()=>window.odysseyTest.state.targetMode&&/Click the map/.test(document.querySelector('#statusBox').textContent));await page.evaluate(([x,y])=>window.odysseyTest.state.targetMode.onToolClick({},{pointerPosition:{x,y}}),[x,y]);};
 const detonate=async()=>{await page.locator('dialog.od-grenade-dialog[open]').waitFor();await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));};
 // ---- GM: the area stays on the map, drawn for everyone (a shared scene item, not a local preview).
 await throwItem('frag',300,100);await detonate();await page.waitForFunction(()=>window.odysseyTest.state.items.some(i=>i.metadata&&i.metadata['com.codex.body-hp/grenade-zone']));await idle();
 let z=await zones();assert.equal(z.length,1);
 assert.deepEqual([z[0].name,z[0].kind,z[0].w,z[0].x,z[0].y,z[0].color,z[0].locked,z[0].disableHit,z[0].layer,z[0].shape],['Frag · Odyssey Ranger','frag',600,300,100,'#ff5a3d',undefined,undefined,'DRAWING','CIRCLE']);// 3 m at 100 px per metre
 assert.equal(await page.evaluate(()=>window.odysseyTest.state.local.filter(i=>i.metadata&&i.metadata['com.codex.body-hp/grenade-blast']).length),0,'the aiming preview is gone, the zone is not local');
 await throwItem('smoke',150,100);await detonate();await page.waitForFunction(()=>window.odysseyTest.state.items.filter(i=>i.metadata&&i.metadata['com.codex.body-hp/grenade-zone']).length===2);await idle();
 await throwItem('emp',200,100);await detonate();await page.waitForFunction(()=>window.odysseyTest.state.items.filter(i=>i.metadata&&i.metadata['com.codex.body-hp/grenade-zone']).length===3);await idle();
 z=await zones();assert.deepEqual(z.map(i=>[i.name.split(' · ')[0],i.kind,i.color,i.w]).sort(),[['EMP','emp','#3ea6ff',400],['Frag','frag','#ff5a3d',600],['Smoke','effect','#9ca3af',800]].sort());// blast = red, EMP = blue, effect/smoke = grey
 // A grenade set not to leave an area, and a dud, leave nothing.
 await throwItem('quiet',300,100);await detonate();await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.find(i=>i.id==='quiet').quantity===8);await idle();assert.equal((await zones()).length,3);
 await throwItem('frag',300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();await page.locator('dialog [name="option"]').selectOption('dud');await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.find(i=>i.id==='frag').quantity===7);await idle();assert.equal((await zones()).length,3);
 // ---- A player gets no confirmation window: the throw is applied as rolled and the area appears.
 await page.evaluate(()=>window.odysseyTest.setRole('PLAYER'));await page.waitForFunction(()=>document.querySelector('[data-od-action="throw-grenade"]'));
 const beforeStock=await stock('frag');await throwItem('frag',250,100);
 await page.waitForFunction(b=>window.odysseyTest.data().odyssey.inventory.items.find(i=>i.id==='frag').quantity===b-1,beforeStock);await idle();
 await page.waitForFunction(()=>window.odysseyTest.state.items.filter(i=>i.metadata&&i.metadata['com.codex.body-hp/grenade-zone']).length===4);
 assert.equal(await page.locator('dialog.od-grenade-dialog').count(),0,'no throw dialog for players');assert.equal((await zones()).length,4);
 assert.match(await page.locator('#statusBox').textContent(),/Odyssey Ranger throws Frag/);
 // ---- A player who may not draw: the area is requested from the GM's client over the channel.
 await page.evaluate(()=>{window.odysseyTest.state.denyPlayerItems=true;window.odysseyTest.state.sent=[];});
 await throwItem('smoke',250,100);await page.waitForFunction(()=>window.odysseyTest.state.sent.some(m=>m.channel==='com.codex.body-hp/grenade-zone'));await idle();
 assert.equal((await zones()).length,4,'the player could not draw it');assert.equal(await page.locator('dialog.od-grenade-dialog').count(),0);
 const message=await page.evaluate(()=>window.odysseyTest.state.sent.find(m=>m.channel==='com.codex.body-hp/grenade-zone').data);
 assert.deepEqual([message.zone.kind,message.zone.radiusMeters,message.zone.center.x],['effect',4,250]);
 // The GM's client draws it; a player's client ignores such messages; bad messages are ignored or clamped.
 const deliver=data=>page.evaluate(data=>{for(const cb of window.odysseyTest.state.broadcastHandlers['com.codex.body-hp/grenade-zone']||[])cb({data});},data);
 await deliver(message);await page.waitForTimeout(300);assert.equal((await zones()).length,4,'a player client does not draw it');
 await page.evaluate(()=>{window.odysseyTest.state.denyPlayerItems=false;window.odysseyTest.setRole('GM');});await page.waitForFunction(()=>document.querySelector('#zonesBtn')&&!document.querySelector('#zonesBtn').hidden);
 await deliver(message);await page.waitForFunction(()=>window.odysseyTest.state.items.filter(i=>i.metadata&&i.metadata['com.codex.body-hp/grenade-zone']).length===5);
 await deliver(message);await page.waitForTimeout(300);assert.equal((await zones()).length,5,'the same zone id is not drawn twice');
 for(const bad of [{zone:{id:'x',center:{x:1,y:1},radiusMeters:3}},{zone:{id:'long-enough-id',center:{x:'a',y:1},radiusMeters:3}},{zone:{id:'long-enough-id',center:{x:1,y:1},radiusMeters:-4}},{},null])await deliver(bad);
 await deliver({zone:{id:'huge-zone-id',center:{x:10,y:10},radiusMeters:9999,name:'N'.repeat(500),kind:'nonsense'}});await page.waitForFunction(()=>window.odysseyTest.state.items.filter(i=>i.metadata&&i.metadata['com.codex.body-hp/grenade-zone']).length===6);
 z=await zones();const huge=z.find(i=>i.id==='huge-zone-id');assert.deepEqual([huge.kind,huge.w,huge.name.length],['frag',40000,80]);// radius clamped to 200 m, name to 80 characters, unknown kind falls back
 assert.equal(z.length,6);
 // ---- GM: list the areas and remove them (one by one, or all).
 assert.equal(await page.locator('#zonesBtn').getAttribute('aria-label'),'Grenade zones (6)');
 await page.locator('#zonesBtn').click();await page.locator('dialog.od-zones-dialog[open]').waitFor();assert.equal(await page.locator('dialog .od-zone-row').count(),6);
 assert.match(await page.locator('dialog .od-zones-dialog,dialog.od-zones-dialog').first().textContent(),/Frag · Odyssey Ranger/);assert.match(await page.locator('dialog.od-zones-dialog').textContent(),/Effect \/ smoke · radius 4 m/);
 await page.locator('dialog .od-zone-row',{hasText:'EMP'}).locator('[data-zone-remove]').click();await page.waitForFunction(()=>document.querySelectorAll('dialog.od-zones-dialog .od-zone-row').length===5);assert.equal((await zones()).some(i=>i.kind==='emp'),false);
 await page.locator('dialog [data-zone-remove-all]').click();await page.waitForFunction(()=>document.querySelectorAll('dialog.od-zones-dialog .od-zone-row').length===0);assert.equal((await zones()).length,0);assert.match(await page.locator('dialog.od-zones-dialog').textContent(),/No grenade areas on the map/);
 await page.locator('dialog.od-zones-dialog [type="submit"]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));
 // Players do not see the button.
 await page.evaluate(()=>window.odysseyTest.setRole('PLAYER'));await page.waitForFunction(()=>document.querySelector('#zonesBtn').hidden);
 assert.deepEqual(errors,[]);console.log('Grenade zones passed: shared area left after a throw (colours by type), none for dud/opt-out, no dialog for players, GM draws it for players without permission, GM list and removal.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
