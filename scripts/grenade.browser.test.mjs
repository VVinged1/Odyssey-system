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
 await page.addInitScript(()=>{globalThis.odysseyInitialInventory={version:5,magazines:[],items:[{id:'nade',name:'Frag grenade',kind:'consumable',subtype:'grenade',quantity:7,blastRadius:1.5,blastDamage:40,blastPenetration:0,effectDuration:'3 rounds',bonuses:{attributes:{Perception:-4},skills:{}}}]};});
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-od-action="add-item"]').waitFor({state:'attached'});
 const state=()=>page.evaluate(()=>{const t=window.odysseyTest.data('enemy'),h=window.odysseyTest.data('hero');return {torso:t.body.Torso,effects:t.odyssey.effects,quantity:h.odyssey.inventory.items.find(i=>i.id==='nade').quantity,heroTorso:h.body.Torso.current,local:window.odysseyTest.state.local.filter(i=>!i.metadata['com.codex.body-hp/move-overlay']).length,status:document.querySelector('#statusBox').textContent};});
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
 await page.evaluate(()=>window.odysseyTest.state.targetMode.onKeyDown({},{key:'Escape'}));await page.waitForFunction(()=>/Throw cancelled/.test(document.querySelector('#statusBox').textContent));await idle();assert.equal((await state()).quantity,7);
 // Throw check with a skill: critical failure drops it at the thrower, critical success, a plain failure beyond 5 m scatters, within 5 m it still lands.
 const seed=values=>page.evaluate(values=>{window.rollSeq=values;Math.random=()=>window.rollSeq.length?window.rollSeq.shift():.5;},values);
 const setSkill=(skill,level)=>page.evaluate(([skill,level])=>{const h=window.odysseyTest.data('hero');h.odyssey.inventory.items[0].useSkill=skill;h.odyssey.skills.Medicine=level;window.odysseyTest.refresh();},[skill,level]);
 const peek=async(x,y,rolls)=>{await seed(rolls);await throwAt(x,y);await page.locator('dialog.od-grenade-dialog[open]').waitFor();const info={text:await page.locator('dialog p').first().textContent(),rolls:await page.locator('dialog p.cp-muted').first().textContent().catch(()=>''),option:await page.locator('dialog [name="option"]').inputValue()};await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));await idle();return info;};
 await setSkill('Medicine',0);
 let peeked=await peek(300,100,[0]);assert.match(peeked.text,/Critical failure/);assert.equal(peeked.option,'thrower');// roll 1 fails even with no difficulty
 peeked=await peek(300,100,[.999]);assert.match(peeked.text,/Critical success/);assert.equal(peeked.option,'aimed');// near: no difficulty draw
 peeked=await peek(450,100,[.5]);assert.match(peeked.text,/Throw succeeded/);assert.equal(peeked.option,'aimed');assert.match(peeked.rolls,/≤5 m: difficulty 0/);// 3.5 m: difficulty 0
 peeked=await peek(1000,100,[.5,.99,.25,.5]);assert.match(peeked.text,/Throw failed/);assert.equal(peeked.option,'scatter');assert.match(peeked.rolls,/>5 m: d100 \+4/);// 9 m: 51 vs 100+4
 peeked=await peek(2000,100,[.495,.455,.25,.5]);assert.match(peeked.text,/Throw failed/);assert.equal(peeked.option,'scatter');assert.match(peeked.rolls,/d100 \+14/);// 19 m: 50 vs 46+14 (would pass without the distance)
 assert.equal((await state()).quantity,7);await setSkill('',0);await seed([]);
 // On target: only the enemy (hero is 2 m away, radius 1.5). Preview circle is drawn, cancelling the dialog spends nothing.
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();
 const rows=await page.locator('dialog .od-hit b').allTextContents();assert.deepEqual(rows,['Training Target']);assert.ok((await state()).local>0,'blast circle is shown');
 await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));await idle();
 let s=await state();assert.equal(s.quantity,7);assert.equal(s.local,0,'preview removed');assert.equal(s.torso.current,3);
 // Detonate: 40 - 6 armor = 34 → 1 critical; effect with its duration note.
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();await page.locator('dialog button[type="submit"]').click();
 await page.waitForFunction(()=>window.odysseyTest.data('enemy').body.Torso.current===2);await idle();
 s=await state();assert.equal(s.quantity,6);assert.equal(s.local,0);assert.equal(s.effects.length,1);assert.equal(s.effects[0].bonuses.attributes.Perception,-4);assert.equal(s.effects[0].duration,'3 rounds');
 // The public log carries the whole throw: rolls, distance, zones, armor maths, wound changes and the effect.
 const entry=(await log()).find(e=>/throws Frag grenade/.test(e.title));assert.ok(entry,'throw is logged');
 for(const part of ['Odyssey Ranger','Distance to aim','Check','Blast radius','1.5 m','Damage / penetration','40 / 0','Perception -4 · 3 rounds','Training Target','0 m','100%','armor 6 - AP 0 = 6','damage 40 x 100% = 40','margin 34','CD 3/3 · minor 0 · serious 0 -> CD 2/3','Critical damage: 1 Crit'])assert.ok(entry.body.includes(part),'log has: '+part+'\n'+entry.body);
 assert.match(await page.evaluate(()=>window.odysseyTest.data('enemy').history[0].summary),/^Frag grenade: Training Target \(0 m · 100%\)/);
 // GM override: dud explodes nothing but still spends the grenade; nobody gets an avoid option any more.
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();await page.locator('dialog [name="option"]').selectOption('dud');assert.equal(await page.locator('dialog .od-hit').count(),0);await page.locator('dialog button[type="submit"]').click();
 await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.inventory.items.find(i=>i.id==='nade').quantity===5);await idle();s=await state();assert.equal(s.torso.serious,0);assert.equal(s.effects.length,1);
 // Zones: radius 4.5 → hero (2 m from the aim) is in the 50% ring, the enemy at the centre takes 100%.
 await page.evaluate(()=>{window.odysseyTest.data('hero').odyssey.inventory.items[0].blastRadius=4.5;window.odysseyTest.refresh();});
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();
 assert.deepEqual(await page.locator('dialog .od-hit .cp-muted').allTextContents().then(t=>t.map(x=>x.match(/\d+(\.\d+)? m · \d+%/)[0])),['0 m · 100%','2 m · 50%']);
 await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.inventory.items[0].quantity===4);await idle();
 s=await state();assert.equal(await page.evaluate(()=>window.odysseyTest.data('hero').body.Torso.serious),1);// 40*.5-6 = 14 → serious hit
 assert.equal(await page.evaluate(()=>window.odysseyTest.data('hero').odyssey.effects.at(-1).bonuses.attributes.Perception),-2);// -4 * 50%
 assert.equal(s.effects.at(-1).bonuses.attributes.Perception,-4);
 await page.evaluate(()=>{window.odysseyTest.data('hero').odyssey.inventory.items[0].blastRadius=1.5;window.odysseyTest.refresh();});
 // Dropped at the thrower's feet hits the thrower (hero), not the enemy.
 await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();await page.locator('dialog [name="option"]').selectOption('thrower');
 assert.deepEqual(await page.locator('dialog .od-hit b').allTextContents(),['Odyssey Ranger']);await page.locator('dialog button[type="submit"]').click();
 await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.inventory.items.find(i=>i.id==='nade').quantity===3);await page.waitForFunction(()=>/drops at the thrower/.test(document.querySelector('#statusBox').textContent));s=await state();assert.equal(s.heroTorso,2);
 // Critical success: damage x2 (the effect is not doubled). 80 - 6 armor = 74 → 2 crits.
 await setSkill('Medicine',0);await seed([.999]);const before=await state();await throwAt(300,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();
 assert.match(await page.locator('dialog .od-hit').first().textContent(),/damage ×2/);await page.locator('dialog button[type="submit"]').click();
 await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.inventory.items.find(i=>i.id==='nade').quantity===2);await page.waitForFunction(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).some(e=>/🎯 .*throws Frag grenade/.test(e.title));});
 s=await state();assert.equal(before.torso.current-s.torso.current,Math.min(before.torso.current,2));assert.equal(s.effects.at(-1).bonuses.attributes.Perception,-4);assert.equal(s.effects.length,before.effects.length+1);
 const critLog=(await log()).find(e=>/🎯 .*throws Frag grenade/.test(e.title));assert.ok(critLog&&critLog.body.includes('damage 40 x 100% x2 (critical success) = 80')&&critLog.body.includes('margin 74')&&critLog.body.includes('critical success: damage x2'),'critical success logged: '+(critLog&&critLog.body));
 await setSkill('',0);await seed([]);
 // Walls. The hero stands at x=100, the enemy at x=300, a wall at x=200 between them; radius 4.5.
 // Throws are aimed at (150,100) on the hero's side: the enemy (1.5 m away, behind the wall) is shielded.
 await page.evaluate(()=>{window.odysseyTest.data('hero').odyssey.inventory.items[0].blastRadius=4.5;window.odysseyTest.refresh();});
 const enemyShielded=async()=>{await throwAt(150,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();const text=await page.locator('dialog .od-hit',{hasText:'Training Target'}).textContent();await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));await idle();return text.includes('behind a wall');};
 const smokeMeta=meta=>page.evaluate(meta=>{const s=window.odysseyTest.state;s.items=s.items.filter(i=>i.id!=='ss1');const m={};for(const [k,v] of Object.entries(meta))m['com.battle-system.smoke/'+k]=v;s.items.push({id:'ss1',type:'CURVE',layer:'POINTER',visible:true,position:{x:0,y:0},rotation:0,scale:{x:1,y:1},points:[{x:200,y:-100},{x:200,y:400}],style:{closed:false},metadata:m});window.odysseyTest.refresh();},meta);
 // Smoke & Spectre vision lines (CURVE items with metadata flags): closed lines and doors shield, open doors and windows do not.
 await smokeMeta({isVisionLine:true,blocking:true});assert.equal(await enemyShielded(),true,'closed vision line shields');
 await smokeMeta({isVisionLine:true,blocking:false,isDoor:true});assert.equal(await enemyShielded(),false,'open door does not shield');
 await smokeMeta({isVisionLine:true,blocking:true,isDoor:true});assert.equal(await enemyShielded(),true,'closed door shields');
 await smokeMeta({isVisionLine:true,blocking:true,isWindow:true});assert.equal(await enemyShielded(),false,'window lets the blast through');
 await smokeMeta({});assert.equal(await enemyShielded(),false,'an ordinary curve is not a wall');
 await page.evaluate(()=>{const s=window.odysseyTest.state;s.items=s.items.filter(i=>i.id!=='ss1');s.items.push({id:'w1',type:'WALL',layer:'FOG',visible:true,position:{x:0,y:0},rotation:0,scale:{x:1,y:1},points:[{x:200,y:-100},{x:200,y:400}],blocking:true,doubleSided:true,metadata:{}});window.odysseyTest.refresh();});
 const checks=()=>page.locator('dialog .od-hit').evaluateAll(rows=>rows.map(r=>({name:r.querySelector('b').textContent,hit:r.querySelector('input').checked,text:r.textContent})));
 const snap=id=>page.evaluate(id=>{const t=window.odysseyTest.data(id);return JSON.stringify([t.body.Torso,t.odyssey.effects.length]);},id);// a hit changes the torso and adds the effect
 const logHas=text=>page.waitForFunction(text=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).some(e=>e.body.includes(text));},text);
 // Nobody can throw through a wall: players are refused (nothing rolled or spent), the GM is asked and may cancel.
 const spent=()=>page.evaluate(()=>window.odysseyTest.data('hero').odyssey.inventory.items[0].quantity);const stock=await spent();
 await page.evaluate(()=>window.odysseyTest.setRole('PLAYER'));await page.waitForFunction(()=>document.querySelector('[data-od-action="throw-grenade"]'));
 await throwAt(300,100);await page.waitForFunction(()=>/a grenade cannot be thrown through a wall/.test(document.querySelector('#statusBox').textContent));await idle();assert.equal(await spent(),stock);assert.equal(await page.locator('dialog[open]').count(),0);
 await page.evaluate(()=>window.odysseyTest.setRole('GM'));await page.waitForFunction(()=>document.querySelector('[data-od-action="throw-grenade"]'));
 await throwAt(300,100);await page.locator('dialog[open]').waitFor();assert.match(await page.locator('dialog[open]').textContent(),/Wall in the way/);await page.locator('dialog [data-cancel]').click();
 await page.waitForFunction(()=>/Throw cancelled; no grenade spent/.test(document.querySelector('#statusBox').textContent));await idle();assert.equal(await spent(),stock);
 // Throw 1: aimed on the hero's side. The enemy behind the wall is shielded and listed unticked; the hero beside the aim point is hit.
 await throwAt(150,100);await page.locator('dialog.od-grenade-dialog[open]').waitFor();
 const wallRows=await checks();assert.deepEqual(wallRows.map(r=>[r.name,r.hit]),[['Odyssey Ranger',true],['Training Target',false]]);assert.match(wallRows[1].text,/behind a wall, not hit/);assert.doesNotMatch(wallRows[0].text,/wall/);
 const heroBefore=await snap('hero'),enemyBefore=await snap('enemy');await page.locator('dialog button[type="submit"]').click();
 await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.inventory.items[0].quantity===1);await idle();
 assert.notEqual(await snap('hero'),heroBefore,'hero beside the aim point is hit');assert.equal(await snap('enemy'),enemyBefore,'shielded enemy untouched');
 await logHas('Behind a wall, not hit');const wallLog=(await log()).find(e=>e.body.includes('Behind a wall, not hit'));assert.ok(wallLog.body.includes('Training Target (1.5 m)'));assert.ok(!wallLog.body.includes('threw through a wall'));
 // Throw 2: the GM confirms throwing through the wall at the enemy, then overrules: include the shielded hero, exclude the enemy.
 const heroBefore2=await snap('hero'),enemyBefore2=await snap('enemy');
 await throwAt(300,100);await page.locator('dialog[open]').waitFor();assert.match(await page.locator('dialog[open]').textContent(),/Wall in the way/);await page.locator('dialog button[type="submit"]').click();
 await page.locator('dialog.od-grenade-dialog[open]').waitFor();
 await page.locator('dialog .od-hit',{hasText:'Odyssey Ranger'}).locator('input').check();await page.locator('dialog .od-hit',{hasText:'Training Target'}).locator('input').uncheck();
 await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.inventory.items[0].quantity===0);await idle();
 assert.notEqual(await snap('hero'),heroBefore2,'GM included the shielded hero');assert.equal(await snap('enemy'),enemyBefore2,'GM excluded the enemy');
 await logHas('GM included despite a wall');const forcedLog=(await log()).find(e=>e.body.includes('GM included despite a wall'));assert.ok(forcedLog.body.includes('GM excluded')&&forcedLog.body.includes('Training Target (0 m)')&&forcedLog.body.includes('GM threw through a wall'));
 assert.equal(await page.locator('.od-item-usable.is-empty').count(),1);assert.equal(await page.locator('[data-od-action="throw-grenade"]').count(),0);// empty stack: not clickable
 assert.deepEqual(errors,[]);console.log('Grenade flow passed: no throwing through walls, native and Smoke & Spectre walls shield targets (GM can overrule), critical success doubles damage, clickable card, circle follows the cursor, difficulty bands, criticals, scatter, damage zones, cancel, preview circle, damage, effect and duration, dud, thrower override, empty stock.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
