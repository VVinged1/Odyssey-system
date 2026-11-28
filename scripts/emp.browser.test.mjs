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
  {id:'imp',name:'Cyber arm',kind:'implant',quantity:1,equippedPart:'Torso',slots:['any'],criticalMax:1,bonuses:{attributes:{Strength:3}},empProtection:0,hp:3},
  {id:'vest',name:'Plain vest',kind:'armor',quantity:1,equippedPart:'',slots:['any'],armor:0,criticalMax:0},
  {id:'nade',name:'EMP grenade',kind:'consumable',subtype:'grenade',quantity:3,blastRadius:4.5,blastDamage:0,empStrength:20,effectDuration:'3 rounds'}]};});
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-od-action="add-item"]').waitFor({state:'attached'});
 // Both tokens start with the same sheet in the mock: an electronic implant (implants are electronic by default) and an electronic rifle.
 // Weapons are electronic by default, so the blade is switched off here to keep it out of the rolls.
 await page.evaluate(()=>{for(const id of ['hero','enemy']){const o=window.odysseyTest.data(id).odyssey;o.empVersion=2;Object.assign(o.weapons.ranged[0],{electronic:true,empProtection:0,hp:1,hpDamage:0});o.weapons.melee[0].electronic=false;}window.odysseyTest.refresh();});
 const seed=values=>page.evaluate(values=>{window.rollSeq=values;Math.random=()=>window.rollSeq.length?window.rollSeq.shift():.5;},values);
 const idle=async()=>{await page.waitForFunction(()=>![...document.querySelectorAll('button[data-od-action]')].some(b=>b.disabled));};
 const clickThrow=async()=>{for(let i=0;i<30;i++){try{await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));const b=page.locator('[data-od-action="throw-grenade"]');await b.scrollIntoViewIfNeeded({timeout:1000});await b.click({timeout:1000,position:{x:200,y:4}});return;}catch{await page.waitForTimeout(100);}}throw new Error('Throw button not clickable');};
 const throwAt=async(x,y)=>{await clickThrow();await page.waitForFunction(()=>window.odysseyTest.state.targetMode&&/Click the map/.test(document.querySelector('#statusBox').textContent));await page.evaluate(([x,y])=>window.odysseyTest.state.targetMode.onToolClick({},{pointerPosition:{x,y}}),[x,y]);await page.locator('dialog.od-grenade-dialog[open]').waitFor();};
 const detonate=async()=>{await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));};
 const mod=(id,what)=>page.evaluate(([id,what])=>{const o=window.odysseyTest.data(id).odyssey;return what==='imp'?[o.inventory.items.find(i=>i.id==='imp').offline,o.inventory.items.find(i=>i.id==='imp').offlineNote]:[o.weapons.ranged[0].offline,o.weapons.ranged[0].offlineNote];},[id,what]);
 const log=()=>page.evaluate(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).map(e=>({title:e.title,body:e.body}));});
 // The editor lets the GM mark any module electronic and set its protection; grenades get an EMP strength.
 assert.match(await page.locator('.od-item-usable').first().textContent(),/Blast 4.5 m/);
 // Throw 1 at the enemy (aim 300,100; hero is 2 m away in the 50% ring). Rolls: scatter x2, enemy implant, enemy rifle, hero implant, hero rifle.
 await seed([.5,.5, .395,.495, .945,.5, .945,.5, .945,.5]);await throwAt(300,100);
 assert.match(await page.locator('dialog.od-grenade-dialog').textContent(),/Throw EMP grenade/);await detonate();await idle();
 assert.deepEqual(await mod('enemy','imp'),['offline','3 rounds']);// 40 vs 50+20: lost by 30
 assert.deepEqual(await mod('enemy','rifle'),['','']);// protection roll 95 always resists
 assert.deepEqual(await mod('hero','imp'),['','']);assert.deepEqual(await mod('hero','rifle'),['','']);
 await page.waitForFunction(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).some(e=>/throws EMP grenade/.test(e.title));});
 const first=(await log()).find(e=>/throws EMP grenade/.test(e.title)).body;
 for(const part of ['EMP strength','Protection d100 + module + shielding','Pulse d100 + strength x share','Cyber arm','40 + 0 + 0 = 40','50 + 20 = 70','offline; lost by 30','durability 3/3','Rifle','95 + 0 + 0 = 95','resisted (critical resist)'])assert.ok(first.includes(part),'log has: '+part+'\n'+first);
 assert.match(await page.evaluate(()=>window.odysseyTest.data('enemy').history[0].summary),/EMP: Cyber arm offline, Rifle resisted/);
 // Throw 2: the GM drops it at the thrower's feet. Hero (0 m, 100%): implant offline, rifle burned out (roll 5). Enemy (2 m, 50%): rolls resisted.
 await seed([.5,.5, .395,.495, .045,.5, .945,.5, .945,.5]);await throwAt(300,100);await page.locator('dialog [name="option"]').selectOption('thrower');await detonate();await idle();
 assert.deepEqual(await mod('hero','imp'),['offline','3 rounds']);assert.deepEqual(await mod('hero','rifle'),['burned','']);
 assert.deepEqual(await mod('enemy','imp'),['offline','3 rounds']);// already offline and it resisted: stays offline
 await page.waitForFunction(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).filter(e=>/throws EMP grenade/.test(e.title)).length>=2;});
 const second=(await log()).find(e=>/throws EMP grenade/.test(e.title)).body;
 for(const part of ['5 + 0 + 0 = 5','burned out (critical failure); lost by','= 2 crits','durability 0/1 (-1)','offline; lost by 30','(already offline)'])assert.ok(second.includes(part),'second log has: '+part+'\n'+second);
 // The hero sheet shows it to everyone; the offline implant no longer gives its Strength bonus.
 await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));
 const cards=await page.locator('article.cp-card').evaluateAll(a=>a.map(x=>x.textContent));
 assert.ok(cards.some(t=>/Cyber arm/.test(t)&&/Offline · 3 rounds/.test(t)&&/⚡ EMP 0/.test(t)),'implant card shows Offline');assert.ok(cards.some(t=>/Rifle/.test(t)&&/Burned out/.test(t)&&/Durability 0\/1/.test(t)),'rifle card shows Burned out and Durability 0/1');assert.ok(cards.some(t=>/Cyber arm/.test(t)&&/Durability 3\/3/.test(t)),'implant shows its durability');
 assert.ok(!cards.some(t=>/Plain vest/.test(t)&&/⚡/.test(t)),'non-electronic armor has no EMP pill');
 // A burned weapon cannot be used for an attack until the GM repairs it.
 await page.locator('[data-attack-field="weaponName"]').selectOption('ranged:rifle');
 await page.locator('[data-combat-layout="attack"] [data-action="pick-attack-target"]').click();
 await page.evaluate(async()=>{await window.odysseyTest.state.targetMode.onToolClick({}, {target:window.odysseyTest.state.items.find(i=>i.id==='enemy')});});
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.attackDraft.targetTokenId==='enemy');
 const loaded=()=>page.evaluate(()=>window.odysseyTest.data().odyssey.weapons.ranged[0].loaded),before=await loaded();
 const attack=async()=>{for(let i=0;i<30;i++){try{await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));const b=page.locator('[data-combat-layout="attack"] [data-action="perform-attack"]');await b.scrollIntoViewIfNeeded({timeout:1000});await b.click({timeout:1000});return;}catch{await page.waitForTimeout(100);}}throw new Error('Attack button not clickable');};
 await attack();await page.waitForFunction(()=>/Rifle is burned out \(EMP\)\. The GM can restore it\./.test(document.querySelector('#statusBox').textContent));assert.equal(await loaded(),before);
 // Players see the state but have no restore button and no shielding input.
 await page.evaluate(()=>window.odysseyTest.setRole('PLAYER'));await page.waitForFunction(()=>!document.querySelector('[data-emp-shield]'));assert.equal(await page.locator('[data-od-action="emp-restore"]').count(),0);assert.match(await page.locator('article.cp-card',{hasText:'Rifle'}).first().textContent(),/Burned out/);
 await page.evaluate(()=>window.odysseyTest.setRole('GM'));await page.waitForFunction(()=>document.querySelector('[data-emp-shield]'));
 // GM repairs the rifle, restores the implant and sets character-wide shielding.
 const restore=async(text)=>{for(let i=0;i<30;i++){try{const b=page.locator('[data-od-action="emp-restore"][aria-label="'+text+'"]').first();await b.scrollIntoViewIfNeeded({timeout:1000});await b.click({timeout:1000});return;}catch{await page.waitForTimeout(100);}}throw new Error('restore button not clickable');};
 assert.equal(await page.locator('[data-od-action="emp-restore"][aria-label="Repair system"]').count(),1);assert.equal(await page.locator('[data-od-action="emp-restore"][aria-label="Restore system"]').count(),1);// burned rifle: repair; offline implant (no HP lost): restore
 await restore('Repair system');await page.waitForFunction(()=>window.odysseyTest.data().odyssey.weapons.ranged[0].offline===''&&window.odysseyTest.data().odyssey.weapons.ranged[0].hpDamage===0);await idle();
 await restore('Restore system');await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.find(i=>i.id==='imp').offline==='');await idle();
 assert.deepEqual(await mod('hero','imp'),['','']);assert.deepEqual(await mod('hero','rifle'),['','']);assert.equal(await page.locator('[data-od-action="emp-restore"]').count(),0);
 await attack();await page.waitForFunction(b=>window.odysseyTest.data().odyssey.weapons.ranged[0].loaded===b-1,before);// the repaired rifle fires again
 await page.locator('[data-emp-shield]').fill('40');await page.locator('[data-emp-shield]').dispatchEvent('change');await page.waitForFunction(()=>window.odysseyTest.data().odyssey.empShield===40);
 assert.deepEqual(errors,[]);console.log('EMP passed: per-module rolls with log, offline implant and burned weapon, attack blocked, GM restore/repair, shielding, player view.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
