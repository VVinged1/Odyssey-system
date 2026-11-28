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
 const page=await browser.newPage({viewport:{width:900,height:1100}}),errors=[];page.setDefaultTimeout(10000);page.on('pageerror',e=>errors.push(e.message));
 await page.addInitScript(()=>{globalThis.odysseyInitialInventory={version:5,magazines:[],items:[{id:'nade',name:'Frag grenade',kind:'consumable',subtype:'grenade',quantity:5,blastRadius:1.5,blastDamage:40,blastPenetration:0,effectDuration:'3 rounds',bonuses:{attributes:{Perception:-4},skills:{}}}]};});
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-od-action="add-item"]').waitFor({state:'attached'});
 const state=()=>page.evaluate(()=>{const t=window.odysseyTest.data('enemy'),h=window.odysseyTest.data('hero');return {torso:t.body.Torso,effects:t.odyssey.effects,quantity:h.odyssey.inventory.items.find(i=>i.id==='nade').quantity,heroTorso:h.body.Torso.current,local:window.odysseyTest.state.local.length,status:document.querySelector('#statusBox').textContent};});
 const log=()=>page.evaluate(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).map(e=>({title:e.title,body:e.body}));});
 const idle=async()=>{try{await page.waitForFunction(()=>![...document.querySelectorAll('button[data-od-action]')].some(b=>b.disabled));}catch(e){console.log('STUCK',await page.evaluate(()=>({dis:[...document.querySelectorAll('button[data-od-action]')].filter(b=>b.disabled).map(b=>b.dataset.odAction+'|'+b.dataset.id),status:document.querySelector('#statusBox').textContent,dialogs:document.querySelectorAll('dialog[open]').length})));throw e;}};
 // The panel re-renders after writes and can detach a node mid-call: retry.
 const clickThrow=async()=>{for(let i=0;i<30;i++){try{await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));const b=page.locator('[data-od-action="throw-grenade"]');await b.scrollIntoViewIfNeeded({timeout:1000});await b.click({timeout:1000,position:{x:200,y:4}});return;}catch{await page.waitForTimeout(100);}}throw new Error('Throw button not clickable');};
 const throwAt=async(x,y)=>{await clickThrow();
  await page.waitForFunction(()=>window.odysseyTest.state.targetMode&&/Click the map/.test(document.querySelector('#statusBox').textContent));
  await page.evaluate(([x,y])=>window.odysseyTest.state.targetMode.onToolClick({},{pointerPosition:{x,y}}),[x,y]);};
 assert.match(await page.locator('[data-od-action="throw-grenade"]').evaluate(b=>b.closest('article').textContent),/Blast 1.5 m · DMG 40 · 3 rounds/);
 // Clicking the description button inside the card shows the description and does not start a throw; the keyboard works on the card.
 await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));
 await page.locator('.od-item-usable .cp-info').scrollIntoViewIfNeeded();await page.locator('.od-item-usable .cp-info').click();await page.locator('dialog.od-description-dialog[open]').waitFor();await page.keyboard.press('Escape');await page.waitForFunction(()=>!document.querySelector('dialog[open]'));
 assert.doesNotMatch(await page.locator('#statusBox').textContent(),/Click the map/);
 // The blast circle follows the cursor while the spot is being picked (one shape, moved), and disappears on cancel.
 await page.locator('.od-item-usable').focus();await page.keyboard.press('Enter');
 await page.waitForFunction(()=>window.odysseyTest.state.targetMode&&/Click the map/.test(document.querySelector('#statusBox').textContent));
 const blasts=()=>page.evaluate(()=>window.odysseyTest.state.local.filter(i=>i.metadata['com.codex.body-hp/grenade-blast']).map(i=>({x:i.position.x,y:i.position.y,w:i.width})));
 // Many pointer moves in the same tick, before any circle exists (the real tool fires them faster than the scene answers), still leave exactly one circle at the last position.
 await page.evaluate(()=>{window.odysseyTest.state.localLatency=25;for(let i=0;i<12;i++)window.odysseyTest.state.targetMode.onToolMove({},{pointerPosition:{x:500+i*10,y:200}});});
 await page.waitForFunction(()=>window.odysseyTest.state.local.filter(i=>i.metadata['com.codex.body-hp/grenade-blast']).some(i=>i.position.x===610));await page.waitForTimeout(500);
 assert.deepEqual(await blasts(),[{x:610,y:200,w:300}]);await page.evaluate(()=>{window.odysseyTest.state.localLatency=0;});
 await page.evaluate(()=>window.odysseyTest.state.targetMode.onToolMove({},{pointerPosition:{x:200,y:100}}));await page.waitForFunction(()=>window.odysseyTest.state.local.some(i=>i.metadata['com.codex.body-hp/grenade-blast']&&i.position.x===200));
 await page.evaluate(()=>window.odysseyTest.state.targetMode.onToolMove({},{pointerPosition:{x:420,y:150}}));await page.waitForFunction(()=>window.odysseyTest.state.local.filter(i=>i.metadata['com.codex.body-hp/grenade-blast']).every(i=>i.position.x===420&&i.position.y===150));
 assert.deepEqual(await blasts(),[{x:420,y:150,w:300}]);// 1.5 m radius at 100 px per metre
 await page.evaluate(()=>window.odysseyTest.state.targetMode.onKeyDown({},{key:'Escape'}));await page.waitForFunction(()=>!window.odysseyTest.state.local.some(i=>i.metadata['com.codex.body-hp/grenade-blast']));await idle();
 // Cancelling the map pick (Esc) spends nothing.
 await clickThrow();await page.waitForFunction(()=>window.odysseyTest.state.targetMode&&/Click the map/.test(document.querySelector('#statusBox').textContent));
 await page.evaluate(()=>window.odysseyTest.state.targetMode.onKeyDown({},{key:'Escape'}));await page.waitForFunction(()=>/Throw cancelled/.test(document.querySelector('#statusBox').textContent));await idle();assert.equal((await state()).quantity,5);
 // Throw check with a skill: critical failure drops it at the thrower, critical success cannot be avoided, a plain failure beyond 5 m scatters, within 5 m it still lands.
 const seed=values=>page.evaluate(values=>{window.rollSeq=values;Math.random=()=>window.rollSeq.length?window.rollSeq.shift():.5;},values);
 const setSkill=(skill,level)=>page.evaluate(([skill,level])=>{const h=window.odysseyTest.data('hero');h.odyssey.inventory.items[0].useSkill=skill;h.odyssey.skills.Medicine=level;window.odysseyTest.refresh();},[skill,level]);
 const peek=async(x,y,rolls)=>{await seed(rolls);await throwAt(x,y);await page.locator('dialog.od-grenade-dialog[open]').waitFor();const info={text:await page.locator('dialog p').first().textContent(),rolls:await page.locator('dialog p.cp-muted').first().textContent().catch(()=>''),option:await page.locator('dialog [name="option"]').inputValue(),avoidDisabled:await page.locator('dialog [name="avoid"]').evaluateAll(n=>n.map(i=>i.disabled))};await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));await idle();return info;};
 await setSkill('Medicine',0);
 let peeked=await peek(300,100,[0]);assert.match(peeked.text,/Critical failure/);assert.equal(peeked.option,'thrower');// roll 1 fails even with no difficulty
 peeked=await peek(300,100,[.999]);assert.match(peeked.text,/Critical success/);assert.equal(peeked.option,'aimed');assert.deepEqual(peeked.avoidDisabled,[true]);// near: no difficulty draw
 peeked=await peek(450,100,[.5]);assert.match(peeked.text,/Throw succeeded/);assert.equal(peeked.option,'aimed');assert.match(peeked.rolls,/≤5 m: difficulty 0/);// 3.5 m: difficulty 0
 peeked=await peek(1000,100,[.5,.99,.25,.5]);assert.match(peeked.text,/Throw failed/);assert.equal(peeked.option,'scatter');assert.match(peeked.rolls,/5–15 m: d100/);// 9 m: 51 vs 100
 peeked=await peek(2000,100,[.495,.455,.25,.5]);assert.match(peeked.text,/Throw failed/);assert.equal(peeked.option,'scatter');assert.match(peeked.rolls,/d100 \+4/);// 19 m: 50 vs 46+4
 assert.equal((await state()).quantity,5);await setSkill('',0);await seed([]);
 // On target: only the enemy (hero is 2 m away, radius 1.5). Preview circle is drawn, cancelling the dialog spends nothing.
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();
 const rows=await page.locator('dialog .od-avoid b').allTextContents();assert.deepEqual(rows,['Training Target']);assert.ok((await state()).local>0,'blast circle is shown');
 await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));await idle();
 let s=await state();assert.equal(s.quantity,5);assert.equal(s.local,0,'preview removed');assert.equal(s.torso.current,3);
 // Detonate: 40 - 6 armor = 34 → 1 critical; effect with its duration note.
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();await page.locator('dialog button[type="submit"]').click();
 await page.waitForFunction(()=>window.odysseyTest.data('enemy').body.Torso.current===2);await idle();
 s=await state();assert.equal(s.quantity,4);assert.equal(s.local,0);assert.equal(s.effects.length,1);assert.equal(s.effects[0].bonuses.attributes.Perception,-4);assert.equal(s.effects[0].duration,'3 rounds');
 // The public log carries the whole throw: rolls, distance, zones, armor maths, wound changes and the effect.
 const entry=(await log()).find(e=>/throws Frag grenade/.test(e.title));assert.ok(entry,'throw is logged');
 for(const part of ['Odyssey Ranger','Distance to aim','Check','Blast radius','1.5 m','Damage / penetration','40 / 0','Perception -4 · 3 rounds','Training Target','0 m','100%','armor 6 - AP 0 = 6','damage 40 x 100% = 40','margin 34','HP 3/3 · minor 0 · serious 0 -> HP 2/3','Critical damage: 1 Crit'])assert.ok(entry.body.includes(part),'log has: '+part+'\n'+entry.body);
 assert.match(await page.evaluate(()=>window.odysseyTest.data('enemy').history[0].summary),/^Frag grenade: Training Target \(0 m · 100%\)/);
 // GM marks the target as avoided: damage and effect are halved (20 - 6 = 14 → serious hit; -4 → -2).
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();await page.locator('dialog [name="avoid"]').check();await page.locator('dialog button[type="submit"]').click();
 await page.waitForFunction(()=>window.odysseyTest.data('enemy').odyssey.effects.length===2);await idle();
 const avoidedLog=(await log()).find(e=>/throws Frag grenade/.test(e.title)&&e.body.includes('avoided, halved'));assert.ok(avoidedLog&&avoidedLog.body.includes('damage 40 x 50% = 20')&&avoidedLog.body.includes('margin 14'),'avoided throw is logged with the halved maths');
 s=await state();assert.equal(s.quantity,3);assert.equal(s.torso.serious,1);assert.equal(s.torso.current,2);assert.equal(s.effects[1].bonuses.attributes.Perception,-2);
 // GM override: dud explodes nothing but still spends the grenade.
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();await page.locator('dialog [name="option"]').selectOption('dud');assert.equal(await page.locator('dialog [name="avoid"]').count(),0);await page.locator('dialog button[type="submit"]').click();
 await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.inventory.items.find(i=>i.id==='nade').quantity===2);await idle();s=await state();assert.equal(s.torso.serious,1);assert.equal(s.effects.length,2);
 // Zones: radius 4.5 → hero (2 m from the aim) is in the 50% ring, the enemy at the centre takes 100%.
 await page.evaluate(()=>{window.odysseyTest.data('hero').odyssey.inventory.items[0].blastRadius=4.5;window.odysseyTest.refresh();});
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();
 assert.deepEqual(await page.locator('dialog .od-avoid .cp-muted').allTextContents().then(t=>t.map(x=>x.match(/\d+(\.\d+)? m · \d+%/)[0])),['0 m · 100%','2 m · 50%']);
 await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.inventory.items[0].quantity===1);await idle();
 s=await state();assert.equal(await page.evaluate(()=>window.odysseyTest.data('hero').body.Torso.serious),1);// 40*.5-6 = 14 → serious hit
 assert.equal(await page.evaluate(()=>window.odysseyTest.data('hero').odyssey.effects.at(-1).bonuses.attributes.Perception),-2);// -4 * 50%
 assert.equal(s.effects.at(-1).bonuses.attributes.Perception,-4);
 await page.evaluate(()=>{window.odysseyTest.data('hero').odyssey.inventory.items[0].blastRadius=1.5;window.odysseyTest.refresh();});
 // Dropped at the thrower's feet hits the thrower (hero), not the enemy.
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();await page.locator('dialog [name="option"]').selectOption('thrower');
 assert.deepEqual(await page.locator('dialog .od-avoid b').allTextContents(),['Odyssey Ranger']);await page.locator('dialog button[type="submit"]').click();
 await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.inventory.items.find(i=>i.id==='nade').quantity===0);await page.waitForFunction(()=>/drops at the thrower/.test(document.querySelector('#statusBox').textContent));s=await state();assert.equal(s.heroTorso,2);
 assert.equal(await page.locator('.od-item-usable.is-empty').count(),1);assert.equal(await page.locator('[data-od-action="throw-grenade"]').count(),0);// empty stack: not clickable
 assert.deepEqual(errors,[]);console.log('Grenade flow passed: clickable card, circle follows the cursor, difficulty bands, criticals, scatter, damage zones, cancel, preview circle, damage, effect and duration, avoided, dud, thrower override, empty stock.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
