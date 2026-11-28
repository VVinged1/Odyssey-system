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
  {id:'smoke',name:'Smoke',kind:'consumable',subtype:'grenade',quantity:9,blastRadius:2,cloud:'smoke'},
  {id:'gas',name:'Gas',kind:'consumable',subtype:'grenade',quantity:9,blastRadius:2,cloud:'gas'},
  {id:'visor',name:'Thermal visor',kind:'armor',quantity:1,equippedPart:'',slots:['any'],armor:0,criticalMax:2,thermal:true},
  {id:'suit',name:'Sealed suit',kind:'armor',quantity:1,equippedPart:'',slots:['any'],armor:0,criticalMax:2,gasProtection:true}]};});
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-od-action="add-item"]').waitFor({state:'attached'});
 const set=(id,fn)=>page.evaluate(([id,src])=>{const o=window.odysseyTest.data(id).odyssey;new Function('o','window',src)(o,window);window.odysseyTest.refresh();},[id,fn]);
 await set('enemy',"o.attributes.Endurance=12");
 // Both tokens have Smoke & Spectre vision; the hero is also blind by the GM's own choice later.
 await page.evaluate(()=>{for(const id of ['hero','enemy'])window.odysseyTest.state.items.find(i=>i.id===id).metadata['com.battle-system.smoke/hasVision']=true;window.odysseyTest.refresh();});
 const blind=id=>page.evaluate(id=>{const m=window.odysseyTest.state.items.find(i=>i.id===id).metadata;return [m['com.battle-system.smoke/visionBlind']===true,!!m['com.codex.body-hp/cloud-blind']];},id);
 const waitBlind=(id,value)=>page.waitForFunction(([id,value])=>window.odysseyTest.state.items.find(i=>i.id===id).metadata['com.battle-system.smoke/visionBlind']===value,[id,value]);
 const effects=id=>page.evaluate(id=>(window.odysseyTest.data(id).odyssey.effects||[]).filter(e=>e.id.startsWith('cloud:')).map(e=>({id:e.id,name:e.name,bonuses:e.bonuses,duration:e.duration})),id);
 const waitEffects=(id,count)=>page.waitForFunction(([id,count])=>(window.odysseyTest.data(id).odyssey.effects||[]).filter(e=>e.id.startsWith('cloud:')).length===count,[id,count]);
 const overlays=()=>page.evaluate(()=>window.odysseyTest.state.local.filter(i=>i.metadata&&i.metadata['com.codex.body-hp/cloud-overlay']).map(i=>({zone:i.metadata['com.codex.body-hp/cloud-overlay'].zone,opacity:i.fillOpacity,color:i.fillColor,layer:i.layer,z:i.zIndex,w:i.width,x:i.position.x,y:i.position.y,disableHit:i.disableHit})));
 const zones=()=>page.evaluate(()=>window.odysseyTest.state.items.filter(i=>i.metadata&&i.metadata['com.codex.body-hp/grenade-zone']).map(i=>({id:i.id,kind:i.metadata['com.codex.body-hp/grenade-zone'].kind,meta:i.metadata['com.codex.body-hp/grenade-zone']})));
 const log=()=>page.evaluate(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).map(e=>({title:e.title,body:e.body}));});
 const throwItem=async(id,x,y)=>{for(let i=0;i<30;i++){try{await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));const b=page.locator('[data-od-action="throw-grenade"][data-id="'+id+'"]');await b.scrollIntoViewIfNeeded({timeout:1000});await b.click({timeout:1000,position:{x:200,y:4}});break;}catch{await page.waitForTimeout(100);}}
  await page.waitForFunction(()=>window.odysseyTest.state.targetMode&&/Click the map/.test(document.querySelector('#statusBox').textContent));await page.evaluate(([x,y])=>window.odysseyTest.state.targetMode.onToolClick({},{pointerPosition:{x,y}}),[x,y]);
  await page.locator('dialog.od-grenade-dialog[open]').waitFor();await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));};
 // ---- Smoke thrown at (350,100): radius 2 m = 200 px. The enemy (300,100) is inside, the hero (100,100) is 250 px away, outside.
 await throwItem('smoke',350,100);await waitEffects('enemy',1);
 const [zone]=await zones();assert.deepEqual([zone.kind,zone.meta.radiusPx,zone.meta.center],['smoke',200,{x:350,y:100}]);
 let fx=await effects('enemy');assert.deepEqual([fx[0].id,fx[0].name,fx[0].duration],['cloud:'+zone.id,'Smoke cloud','while in the cloud']);assert.deepEqual(fx[0].bonuses,{attributes:{Perception:-5,Reaction:-5},skills:{},accuracy:-50});
 assert.deepEqual(await effects('hero'),[]);
 await waitBlind('enemy',true);assert.deepEqual(await blind('enemy'),[true,true],'inside smoke the token is Blind (and we remember we did it)');assert.deepEqual(await blind('hero'),[false,false],'outside: untouched');
 // The chip shows it; the effective sheet carries the penalties.
 // ---- Walking out removes the effect, walking back in restores it.
 await set('enemy',"window.odysseyTest.state.items.find(i=>i.id==='enemy').position.x=1500");await waitEffects('enemy',0);await waitBlind('enemy',false);assert.deepEqual(await blind('enemy'),[false,false],'sight and the marker are given back');
 await set('enemy',"window.odysseyTest.state.items.find(i=>i.id==='enemy').position.x=400");await waitEffects('enemy',1);await waitBlind('enemy',true);// 50 px from the centre
 await page.evaluate(()=>{window.odysseyTest.state.items.find(i=>i.id==='hero').metadata['com.battle-system.smoke/visionBlind']=true;});// the GM blinded the hero by hand
 await set('hero',"window.odysseyTest.state.items.find(i=>i.id==='hero').position.x=550");await waitEffects('hero',1);// 200 px: exactly on the edge counts as inside
 await page.waitForTimeout(500);assert.deepEqual(await blind('hero'),[true,false],'already blind: no marker is added');
 await set('hero',"window.odysseyTest.state.items.find(i=>i.id==='hero').position.x=100");await waitEffects('hero',0);await page.waitForTimeout(500);assert.deepEqual(await blind('hero'),[true,false],'a hand-made Blind is never undone');
 await page.evaluate(()=>{window.odysseyTest.state.items.find(i=>i.id==='hero').metadata['com.battle-system.smoke/visionBlind']=false;window.odysseyTest.refresh();});
 // ---- A thermal imager cancels the smoke: the effect stays (same cloud) but has nothing in it.
 await set('enemy',"o.inventory.items.find(i=>i.id==='visor').equippedPart='Head'");
 await page.waitForFunction(()=>{const e=(window.odysseyTest.data('enemy').odyssey.effects||[]).find(e=>e.id.startsWith('cloud:'));return e&&!e.bonuses.accuracy&&!Object.keys(e.bonuses.attributes).length;});
 await waitBlind('enemy',false);assert.deepEqual(await blind('enemy'),[false,false],'a working thermal imager: no Blind');
 await set('enemy',"o.inventory.items.find(i=>i.id==='visor').offline='offline'");await waitBlind('enemy',true);// knocked out by EMP: blind again
// EMP knocks the imager out: the smoke bites again
 await page.waitForFunction(()=>{const e=(window.odysseyTest.data('enemy').odyssey.effects||[]).find(e=>e.id.startsWith('cloud:'));return e&&e.bonuses.accuracy===-50;});
 await set('enemy',"o.inventory.items.find(i=>i.id==='visor').offline='';o.inventory.items.find(i=>i.id==='visor').equippedPart=''");await page.waitForFunction(()=>{const e=(window.odysseyTest.data('enemy').odyssey.effects||[]).find(e=>e.id.startsWith('cloud:'));return e&&e.bonuses.accuracy===-50;});
 // ---- The overlay: see-through for the GM, opaque for a player without an imager, see-through again with one.
 let ov=await overlays();assert.equal(ov.length,1);assert.deepEqual([ov[0].zone,ov[0].opacity,ov[0].color,ov[0].layer,ov[0].w,ov[0].x,ov[0].y,ov[0].disableHit,ov[0].z],[zone.id,0.16,'#9ca3af','POINTER',400,350,100,true,100000]);// the GM sees a faint tint, above the fog layer
 await page.evaluate(()=>window.odysseyTest.setRole('PLAYER'));await page.waitForFunction(()=>window.odysseyTest.state.local.some(i=>i.metadata&&i.metadata['com.codex.body-hp/cloud-overlay']&&i.fillOpacity===1));
 await set('hero',"o.inventory.items.find(i=>i.id==='visor').equippedPart='Head'");await page.waitForFunction(()=>window.odysseyTest.state.local.some(i=>i.metadata&&i.metadata['com.codex.body-hp/cloud-overlay']&&i.fillOpacity===0.16));// the player's own thermal visor
 await set('hero',"o.inventory.items.find(i=>i.id==='visor').equippedPart=''");await page.waitForFunction(()=>window.odysseyTest.state.local.some(i=>i.metadata&&i.metadata['com.codex.body-hp/cloud-overlay']&&i.fillOpacity===1));
 assert.deepEqual((await overlays()).map(o=>[o.opacity,o.color,o.layer]),[[1,'#0b0d13','POINTER']],'a player without an imager gets an opaque dark disc above the fog (fog-dark, not grey)');
 assert.equal((await overlays()).length,1,'never more than one overlay per cloud');
 await page.evaluate(()=>window.odysseyTest.setRole('GM'));await page.waitForFunction(()=>window.odysseyTest.state.local.some(i=>i.metadata&&i.metadata['com.codex.body-hp/cloud-overlay']&&i.fillOpacity===0.16));
 // ---- Gas: the same effects plus -5 Endurance and an Endurance check on entering (Endurance 12 - 5 = 7; a d20 of 5 passes). A thermal imager does not help here.
 await page.evaluate(()=>{Math.random=()=>0.2;});// d20 = 5
 await throwItem('gas',350,100);await waitEffects('enemy',2);
 fx=await effects('enemy');const gas=fx.find(e=>e.name==='Gas cloud');assert.deepEqual(gas.bonuses,{attributes:{Perception:-5,Reaction:-5,Endurance:-5},skills:{},accuracy:-50});// the gas carries the sight penalties
 await page.waitForFunction(()=>{const s=(window.odysseyTest.data('enemy').odyssey.effects||[]).find(e=>e.name==='Smoke cloud');return s&&!s.bonuses.accuracy&&!Object.keys(s.bonuses.attributes).length;});// the smoke over the same character adds nothing: -50 once, not -100
 await page.waitForFunction(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).some(e=>/enters the gas cloud/.test(e.title));});
 const entry=(await log()).find(e=>/enters the gas cloud/.test(e.title));assert.match(entry.title,/Training Target enters the gas cloud/);assert.ok(entry.body.includes('Endurance in the gas cloud (7 with the cloud'),entry.body);assert.ok(entry.body.includes('Check Passed')&&/\b5\b/.test(entry.body));
 assert.match(await page.evaluate(()=>window.odysseyTest.data('enemy').history[0].summary),/Gas cloud: Endurance 5 vs 7 \(Check Passed\)/);
 // Walking out and in again is a new entry (a new check, now with a failing roll); staying inside never re-rolls.
 await page.evaluate(()=>{Math.random=()=>0.9;});
 await set('enemy',"window.odysseyTest.state.items.find(i=>i.id==='enemy').position.x=1500");await waitEffects('enemy',0);
 await set('enemy',"window.odysseyTest.state.items.find(i=>i.id==='enemy').position.x=400");await waitEffects('enemy',2);
 await page.waitForFunction(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).filter(e=>/enters the gas cloud/.test(e.title)).length===2;});
 await page.waitForTimeout(800);assert.equal((await log()).filter(e=>/enters the gas cloud/.test(e.title)).length,2,'no extra checks while staying inside');
 // With a thermal imager the gas keeps its toxic part only.
 await set('enemy',"o.inventory.items.find(i=>i.id==='visor').equippedPart='Head'");
 await page.waitForFunction(()=>{const g=(window.odysseyTest.data('enemy').odyssey.effects||[]).find(e=>e.name==='Gas cloud');return g&&!g.bonuses.accuracy&&g.bonuses.attributes.Endurance===-5&&!g.bonuses.attributes.Perception;});
 // ---- Gas protection: a sealed suit means no Endurance penalty and no check (the sight penalties stay).
 await set('enemy',"o.inventory.items.find(i=>i.id==='visor').equippedPart=''");await page.waitForFunction(()=>{const g=(window.odysseyTest.data('enemy').odyssey.effects||[]).find(e=>e.name==='Gas cloud');return g&&g.bonuses.accuracy===-50;});
 await set('enemy',"o.inventory.items.find(i=>i.id==='suit').equippedPart='Torso'");
 await page.waitForFunction(()=>{const g=(window.odysseyTest.data('enemy').odyssey.effects||[]).find(e=>e.name==='Gas cloud');return g&&g.bonuses.attributes.Endurance===undefined&&g.bonuses.accuracy===-50;});
 await page.evaluate(()=>{Math.random=()=>0.9;});
 await set('enemy',"window.odysseyTest.state.items.find(i=>i.id==='enemy').position.x=1500");await waitEffects('enemy',0);
 await set('enemy',"window.odysseyTest.state.items.find(i=>i.id==='enemy').position.x=400");await waitEffects('enemy',2);await page.waitForTimeout(800);
 assert.equal((await log()).filter(e=>/enters the gas cloud/.test(e.title)).length,2,'a gas-proof character rolls no Endurance check');
 await set('enemy',"o.inventory.items.find(i=>i.id==='suit').criticalDamage=2");// the suit is destroyed: the poison gets through (no new check: still inside)
 await page.waitForFunction(()=>{const g=(window.odysseyTest.data('enemy').odyssey.effects||[]).find(e=>e.name==='Gas cloud');return g&&g.bonuses.attributes.Endurance===-5;});
 await set('enemy',"o.inventory.items.find(i=>i.id==='suit').criticalDamage=0;o.inventory.items.find(i=>i.id==='suit').equippedPart=''");
 await page.waitForFunction(()=>{const g=(window.odysseyTest.data('enemy').odyssey.effects||[]).find(e=>e.name==='Gas cloud');return g&&g.bonuses.attributes.Endurance===-5;});
 // ---- Accuracy: a character in a cloud attacks with -50 (the hero steps in; the attack log shows the row and the 50 penalty).
 await set('enemy',"o.inventory.items.find(i=>i.id==='visor').equippedPart=''");
 await set('hero',"window.odysseyTest.state.items.find(i=>i.id==='hero').position.x=350");await waitEffects('hero',2);
 await page.evaluate(()=>{Math.random=()=>0.5;});
 await page.locator('[data-attack-field="weaponName"]').selectOption('ranged:rifle');await page.locator('[data-combat-layout="attack"] [data-action="pick-attack-target"]').click();
 await page.evaluate(async()=>{await window.odysseyTest.state.targetMode.onToolClick({}, {target:window.odysseyTest.state.items.find(i=>i.id==='enemy')});});await page.waitForFunction(()=>window.odysseyTest.data().odyssey.attackDraft.targetTokenId==='enemy');
 const attack=async()=>{for(let i=0;i<30;i++){try{await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));const b=page.locator('[data-combat-layout="attack"] [data-action="perform-attack"]');await b.scrollIntoViewIfNeeded({timeout:1000});await b.click({timeout:1000});return;}catch{await page.waitForTimeout(100);}}throw new Error('no attack button');};
 await attack();await page.waitForFunction(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).some(e=>/attacks/.test(e.title));});
 const attackLog=(await log()).find(e=>/attacks/.test(e.title)).body;assert.ok(attackLog.includes('Effect accuracy (cloud…)')&&/- 50 =/.test(attackLog),attackLog);
 // ---- Removing the areas removes the effects and the overlays everywhere.
 await page.locator('#zonesBtn').click();await page.locator('dialog.od-zones-dialog[open]').waitFor();await page.locator('dialog [data-zone-remove-all]').click();await page.waitForFunction(()=>document.querySelectorAll('dialog.od-zones-dialog .od-zone-row').length===0);
 await waitEffects('enemy',0);await waitEffects('hero',0);await waitBlind('enemy',false);await waitBlind('hero',false);assert.deepEqual(await blind('enemy'),[false,false]);assert.deepEqual(await blind('hero'),[false,false]);await page.waitForFunction(()=>!window.odysseyTest.state.local.some(i=>i.metadata&&i.metadata['com.codex.body-hp/cloud-overlay']));
 assert.deepEqual(errors,[]);console.log('Clouds passed: smoke/gas effects follow the area, S&S Blind inside (restored, never undone by hand), gas-proof suits, thermal and EMP, gas check on entry, overlays by viewer, accuracy in attacks, cleanup.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
