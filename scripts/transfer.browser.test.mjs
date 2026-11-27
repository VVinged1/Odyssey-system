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
 await page.addInitScript(()=>{globalThis.odysseyInitialInventory={version:5,items:[{id:'arm',name:'Cyber arm',kind:'implant',quantity:1,slots:['any'],criticalMax:2,playerRemovable:true,bonuses:{attributes:{Strength:2}},abilities:[{id:'a1',name:'Punch',level:1,description:'Hits hard',kind:'attack',damage:7,accuracy:1,skill:'Melee'}]},{id:'kit',name:'Bandage',kind:'item',quantity:4}],magazines:[]};});
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-od-action="add-item"]').waitFor({state:'attached'});
 const give=async(type,id,target,quantity)=>{await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));await page.locator('[data-od-action="transfer-entry"][data-entry-type="'+type+'"][data-id="'+id+'"]').click();await page.locator('dialog [name="target"]').selectOption(target);if(quantity)await page.locator('dialog [name="quantity"]').fill(String(quantity));await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));};
 const inv=id=>page.evaluate(id=>{const o=window.odysseyTest.data(id).odyssey;return {items:o.inventory.items,weapons:o.weapons.ranged.map(w=>w.name),ammo:o.ammunition.map(a=>[a.name,a.quantity])};},id);
 // Rifle (ranged weapon) hero -> enemy.
 await give('weapon-ranged','rifle','enemy');
 await page.waitForFunction(()=>window.odysseyTest.data('enemy').odyssey.weapons.ranged.length===2);
 let hero=await inv('hero'),enemy=await inv('enemy');assert.deepEqual(hero.weapons,[]);assert.ok(enemy.weapons.includes('Rifle'));
 // Implant with its ability.
 await give('item','arm','enemy');
 await page.waitForFunction(()=>window.odysseyTest.data('enemy').odyssey.inventory.items.some(i=>i.name==='Cyber arm'));
 hero=await inv('hero');enemy=await inv('enemy');
 assert.ok(!hero.items.some(i=>i.name==='Cyber arm'));
 const arm=enemy.items.find(i=>i.name==='Cyber arm');// The mock gives both tokens the same starting stock, so the received arm stacks with the target's own.
 assert.equal(arm.quantity,2);assert.equal(arm.abilities[0].name,'Punch');assert.equal(arm.abilities[0].damage,7);assert.equal(arm.bonuses.attributes.Strength,2);
 // Partial stack (4 -> 1 left, receiver 4 + 3 = 7).
 await give('item','kit','enemy',3);
 await page.waitForFunction(()=>window.odysseyTest.data('enemy').odyssey.inventory.items.some(i=>i.name==='Bandage'&&i.quantity===7));
 hero=await inv('hero');assert.equal(hero.items.find(i=>i.name==='Bandage').quantity,1);

 // Drag and drop: grip -> recipient chip. A single unit moves immediately, no dialog.
 const drag=async(type,id,chipText)=>{await page.locator('[data-give-drag="'+type+'"][data-id="'+id+'"]').waitFor({state:'visible'});await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));
  await page.waitForFunction(()=>![...document.querySelectorAll('button[data-od-action]')].some(b=>b.disabled));// a previous action may still be finishing
  let grip;for(let i=0;i<40&&!grip;i++){grip=await page.locator('[data-give-drag="'+type+'"][data-id="'+id+'"]').boundingBox();if(!grip)await page.waitForTimeout(100);}
  assert.ok(grip,'drag handle must be visible');assert.equal(await page.locator('.od-give-chip').count(),0,'drop targets exist only while dragging');
  await page.mouse.move(grip.x+grip.width/2,grip.y+grip.height/2);await page.mouse.down();await page.mouse.move(grip.x+30,grip.y+30,{steps:4});
  const chip=await page.locator('.od-give-chip',{hasText:chipText}).boundingBox();assert.ok(chip,'drop targets appear when dragging starts');
  await page.mouse.move(chip.x+chip.width/2,chip.y+chip.height/2,{steps:6});await page.waitForFunction(()=>document.querySelectorAll('.od-give-chip.is-over').length===1);await page.mouse.up();assert.equal(await page.locator('.od-give-chip').count(),0);};
 await drag('item','kit','Training Target');
 await page.waitForFunction(()=>window.odysseyTest.data('enemy').odyssey.inventory.items.some(i=>i.name==='Bandage'&&i.quantity===8));
 hero=await inv('hero');assert.ok(!hero.items.some(i=>i.name==='Bandage'));assert.equal(await page.locator('dialog[open]').count(),0);
 // Dropping outside any chip changes nothing; Escape cancels mid-drag.
 const writes=await page.evaluate(()=>window.odysseyTest.state.writes);
 const g=await page.locator('[data-give-drag="weapon-melee"]').first().boundingBox();await page.mouse.move(g.x+8,g.y+8);await page.mouse.down();await page.mouse.move(g.x+200,g.y+200,{steps:5});await page.mouse.up();
 await page.mouse.move(g.x+8,g.y+8);await page.mouse.down();await page.mouse.move(g.x+60,g.y+60,{steps:3});await page.keyboard.press('Escape');await page.mouse.up();
 assert.equal(await page.evaluate(()=>window.odysseyTest.state.writes),writes);assert.equal(await page.locator('.od-drag-ghost').count(),0);
 // The Give button remembers the last recipient.
 await page.locator('[data-od-action="transfer-entry"]').first().click();assert.equal(await page.locator('dialog [name="target"]').inputValue(),'enemy');await page.locator('dialog [data-cancel]').click();
 assert.deepEqual(errors,[]);console.log('Browser transfer passed: weapon, implant with ability, partial stack, drag and drop, cancel, remembered recipient.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
