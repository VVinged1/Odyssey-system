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
 const page=await browser.newPage({viewport:{width:700,height:1100}}),errors=[];page.setDefaultTimeout(10000);page.on('pageerror',e=>errors.push(e.message));
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-od-action="add-item"]').waitFor({state:'attached'});
 await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));
 const openEditor=async kind=>{await page.locator('[data-od-action="add-item"]').click();await page.locator('dialog [name="kind"]').selectOption(kind);};
 const save=async()=>{await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));};
 const section=key=>page.locator('dialog details.od-section[data-section="'+key+'"]');
 const badge=key=>section(key).locator(':scope>summary .od-section-count');
 // Passive bonuses: closed while nothing is set, the fields are not shown, the title says what it is.
 await openEditor('resource');
 assert.equal(await section('bonuses').count(),1);assert.equal(await section('bonuses').evaluate(d=>d.open),false);assert.equal(await page.locator('dialog [name="attr:Strength"]').isVisible(),false);
 assert.match(await section('bonuses').locator(':scope>summary').textContent(),/Passive bonuses/);assert.equal(await page.locator('dialog legend',{hasText:'Passive bonuses'}).count(),0);assert.equal(await badge('bonuses').count(),0);
 await section('bonuses').locator(':scope>summary').click();assert.equal(await page.locator('dialog [name="attr:Strength"]').isVisible(),true);
 // The badge follows what is typed.
 await page.locator('dialog [name="attr:Strength"]').fill('2');assert.equal(await badge('bonuses').textContent(),'1 set');await page.locator('dialog [name="attr:Agility"]').fill('-1');assert.equal(await badge('bonuses').textContent(),'2 set');
 await page.locator('dialog [name="attr:Agility"]').fill('0');assert.equal(await badge('bonuses').textContent(),'1 set');await page.locator('dialog [name="attr:Strength"]').fill('0');assert.equal(await badge('bonuses').count(),0);await page.locator('dialog [name="attr:Strength"]').fill('2');
 // The open/closed choice survives switching the item type; values entered in a collapsed section are still saved.
 await page.locator('dialog [name="kind"]').selectOption('implant');assert.equal(await section('bonuses').evaluate(d=>d.open),true);assert.equal(await page.locator('dialog [name="attr:Strength"]').inputValue(),'2');
 await section('bonuses').locator(':scope>summary').click();assert.equal(await section('bonuses').evaluate(d=>d.open),false);assert.equal(await page.locator('dialog [name="attr:Strength"]').isVisible(),false);
 await page.locator('dialog [name="kind"]').selectOption('resource');assert.equal(await section('bonuses').evaluate(d=>d.open),false,'a section the user closed stays closed');assert.match(await badge('bonuses').textContent(),/1 set/);
 await page.locator('dialog [name="name"]').fill('Gloves');await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.some(i=>i.name==='Gloves'));
 assert.equal(await page.evaluate(()=>window.odysseyTest.data().odyssey.inventory.items.find(i=>i.name==='Gloves').bonuses.attributes.Strength),2);
 // Editing an item that already has bonuses opens the section with its badge; an item without any starts closed.
 await page.locator('article.cp-card',{hasText:'Gloves'}).locator('[data-od-action="edit-entry"]').click();assert.equal(await section('bonuses').evaluate(d=>d.open),true);assert.equal(await badge('bonuses').textContent(),'1 set');await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));
 // Range penalty reduction (weapons) is collapsible in the same way, and also saved when set.
 await openEditor('weapon');await page.locator('dialog [name="weaponKind"]').selectOption('ranged');
 assert.equal(await section('range:weaponRange:').count(),1);assert.equal(await section('range:weaponRange:').evaluate(d=>d.open),false);assert.equal(await page.locator('dialog [name="weaponRange:long"]').isVisible(),false);
 assert.match(await section('range:weaponRange:').locator(':scope>summary').textContent(),/Range penalty reduction · per band/);assert.equal(await page.locator('dialog legend',{hasText:'Range penalty reduction'}).count(),0);
 await section('range:weaponRange:').locator(':scope>summary').click();await page.locator('dialog [name="weaponRange:long"]').fill('5');assert.equal(await badge('range:weaponRange:').textContent(),'1 set');
 await page.locator('dialog [name="name"]').fill('Long rifle');await page.locator('dialog [name="weaponCategory"]').selectOption('sniper');await page.locator('dialog [name="acceptsMagazines"]').uncheck();await page.locator('dialog [name="capacity"]').fill('5');await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.weapons.ranged.some(w=>w.name==='Long rifle'));
 assert.equal(await page.evaluate(()=>window.odysseyTest.data().odyssey.weapons.ranged.find(w=>w.name==='Long rifle').rangeReduction.long),5);
 await page.locator('article.cp-card',{hasText:'Long rifle'}).locator('[data-od-action="edit-entry"]').click();assert.equal(await section('range:weaponRange:').evaluate(d=>d.open),true,'a weapon with relief opens its range block');await page.locator('dialog [data-cancel]').click();
 // A stim (attributes only) has the nested range block inside Passive bonuses; the badge of the outer block counts it too.
 await page.waitForFunction(()=>!document.querySelector('dialog[open]'));await openEditor('consumable');await page.locator('dialog [name="subtype"]').selectOption('stim');
 await section('bonuses').locator(':scope>summary').click();assert.equal(await section('range:bonusRange:').count(),1);await section('range:bonusRange:').locator(':scope>summary').click();await page.locator('dialog [name="bonusRange:short"]').fill('3');
 assert.equal(await badge('range:bonusRange:').textContent(),'1 set');assert.equal(await badge('bonuses').textContent(),'1 set');
 assert.deepEqual(errors,[]);console.log('Editor sections passed: collapsed by default, live badge, state kept when switching type, saved while collapsed, opened when set, weapons range block, nested range in stims.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
