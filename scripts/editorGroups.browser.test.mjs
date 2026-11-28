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
 const page=await browser.newPage({viewport:{width:760,height:1200}}),errors=[];page.setDefaultTimeout(10000);page.on('pageerror',e=>errors.push(e.message));
 await page.addInitScript(()=>{globalThis.odysseyInitialInventory={version:5,magazines:[],items:[{id:'plate',name:'Plate',kind:'armor',quantity:2,equippedPart:'Torso',slots:['Torso'],armor:5,criticalMax:3,criticalDamage:2,electronic:true,empProtection:7,offline:'offline',offlineNote:'2 rounds'}]};});
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-od-action="add-item"]').waitFor({state:'attached'});
 await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));
 const openEditor=async kind=>{await page.locator('[data-od-action="add-item"]').click();await page.locator('dialog [name="kind"]').selectOption(kind);};
 const save=async()=>{await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));};
 const group=key=>page.locator('dialog details.od-section[data-section="'+key+'"]'),note=key=>group(key).locator(':scope>summary .od-section-count'),isOpen=key=>group(key).evaluate(d=>d.open);
 const open=async key=>{if(!await isOpen(key))await group(key).locator(':scope>summary').click();};
 const data=()=>page.evaluate(()=>window.odysseyTest.data().odyssey);
 // ---- Electronics & durability: closed, with a live summary.
 await openEditor('weapon');
 assert.equal(await isOpen('electronics'),false);assert.equal(await page.locator('dialog [name="empProtection"]').isVisible(),false);assert.match(await group('electronics').locator(':scope>summary').textContent(),/Electronics & durability/);
 assert.equal(await note('electronics').textContent(),'⚡ EMP 10 · CD 1');// weapon defaults
 await open('electronics');await page.locator('dialog [name="empProtection"]').fill('25');assert.equal(await note('electronics').textContent(),'⚡ EMP 25 · CD 1');
 await page.locator('dialog [name="hp"]').fill('3');assert.equal(await note('electronics').textContent(),'⚡ EMP 25 · CD 3');
 await page.locator('dialog [name="electronic"]').uncheck();assert.equal(await note('electronics').textContent(),'Not electronic · CD 3');
 await page.locator('dialog [name="kind"]').selectOption('implant');assert.equal(await isOpen('electronics'),true,'the choice to open it is kept');
 await page.locator('dialog [name="kind"]').selectOption('armor');assert.equal(await note('electronics').textContent(),'Not electronic');// armor: its CD is a main field, not in the group
 await page.locator('dialog [name="kind"]').selectOption('resource');assert.equal(await note('durability').textContent(),'CD 3');assert.equal(await isOpen('durability'),false);
 await page.locator('dialog [name="kind"]').selectOption('implant');await page.locator('dialog [name="electronic"]').check();assert.equal(await page.locator('dialog [name="electronic"]').isChecked(),true);
 await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));
 await openEditor('implant');assert.equal(await note('electronics').textContent(),'⚡ EMP -10 · CD 1');// implant defaults
 // ---- Equipment slots: closed while a slot is chosen (Any part), open when none is; a failed save opens it.
 assert.equal(await isOpen('slots'),false);assert.equal(await note('slots').textContent(),'Any part');
 await open('slots');await page.locator('dialog [name="equipmentSlot"][value="any"]').uncheck();assert.equal(await note('slots').textContent(),'none selected');
 await page.locator('dialog [name="name"]').fill('Test implant');await group('slots').locator(':scope>summary').click();assert.equal(await isOpen('slots'),false);
 await page.locator('dialog button[type="submit"]').click();assert.equal(await isOpen('slots'),true,'validation opens the group');assert.match(await group('slots').textContent(),/Choose at least one allowed slot/);
 await page.locator('dialog [name="equipmentSlot"][value="Torso"]').check();await page.locator('dialog [name="equipmentSlot"][value="Head"]').check();assert.equal(await note('slots').textContent(),'2 parts');
 // ---- Granted abilities (implants): closed while empty, the summary counts them.
 assert.equal(await isOpen('abilities'),false);assert.equal(await note('abilities').textContent(),'none');
 await open('abilities');await page.locator('dialog [data-add-ability]').click();await page.waitForFunction(()=>document.querySelector('dialog details[data-section="abilities"] .od-section-count')?.textContent==='1 ability');
 await page.locator('dialog [name="abilityName"]').first().fill('Boost');await page.locator('dialog [data-add-ability]').click();await page.waitForFunction(()=>document.querySelector('dialog details[data-section="abilities"] .od-section-count')?.textContent==='2 abilities');
 await page.locator('dialog [name="abilityName"]').nth(1).fill('Second');await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.some(i=>i.name==='Test implant'));
 let saved=(await data()).inventory.items.find(i=>i.name==='Test implant');assert.deepEqual([saved.slots.sort().join(),saved.abilities.length,saved.electronic,saved.empProtection,saved.hp],['Head,Torso',2,true,-10,1]);
 // Editing: the abilities group opens when there are abilities.
 await page.locator('article.cp-card',{hasText:'Test implant'}).locator('[data-od-action="edit-entry"]').click();assert.equal(await isOpen('abilities'),true);assert.equal(await note('abilities').textContent(),'2 abilities');assert.equal(await isOpen('slots'),false);assert.equal(await note('slots').textContent(),'2 parts');
 await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));
 // ---- Duplicate: opens a NEW entry prefilled from the source; equipped state, damage and offline state are reset; the source is untouched.
 const duplicateBtn=(name)=>page.locator('article.cp-card',{hasText:typeof name==='string'?name:name}).first().locator('[data-od-action="duplicate-entry"]');
 assert.equal(await duplicateBtn('Plate').getAttribute('aria-label'),'Duplicate');
 await duplicateBtn('Plate').click();await page.locator('dialog [name="name"]').waitFor();
 assert.match(await page.locator('dialog h2').textContent(),/New item/);assert.equal(await page.locator('dialog [name="name"]').inputValue(),'Plate copy');assert.equal(await page.locator('dialog [name="quantity"]').inputValue(),'1');assert.equal(await page.locator('dialog [name="armor"]').inputValue(),'5');assert.equal(await page.locator('dialog [name="criticalMax"]').inputValue(),'3');assert.equal(await page.locator('dialog [name="criticalDamage"]').inputValue(),'0');
 assert.equal(await page.locator('dialog [data-from-pool]').count(),0,'a duplicate does not offer the pool shortcut');
 await open('electronics');assert.equal(await page.locator('dialog [name="electronic"]').isChecked(),true);assert.equal(await page.locator('dialog [name="empProtection"]').inputValue(),'7');
 await page.locator('dialog [name="name"]').fill('Plate B');await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.some(i=>i.name==='Plate B'));
 const items=(await data()).inventory.items,plate=items.find(i=>i.name==='Plate'),copy=items.find(i=>i.name==='Plate B');
 assert.deepEqual([plate.equippedPart,plate.criticalDamage,plate.offline,plate.quantity],['Torso',2,'offline',1]);// the original is untouched (a worn unit is split from its spare copy: 2 -> 1 worn + 1 spare)
 assert.deepEqual([copy.equippedPart,copy.criticalDamage,copy.offline,copy.quantity,copy.armor,copy.criticalMax,copy.electronic,copy.empProtection,copy.id!==plate.id],['',0,'',1,5,3,true,7,true]);
 // A cancelled duplicate creates nothing; weapons, ammunition and magazines can be duplicated too.
 const countItems=async()=>{const o=await data();return [o.inventory.items.length,o.weapons.melee.length+o.weapons.ranged.length,o.ammunition.length,o.inventory.magazines.length];};
 const before=await countItems();await duplicateBtn('Blade').click();await page.locator('dialog [name="name"]').waitFor();assert.equal(await page.locator('dialog [name="name"]').inputValue(),'Blade copy');await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));assert.deepEqual(await countItems(),before);
 await duplicateBtn('Blade').click();await page.locator('dialog [name="name"]').waitFor();await save();await page.waitForFunction(()=>window.odysseyTest.data().odyssey.weapons.melee.some(w=>w.name==='Blade copy'));
 const blade=(await data()).weapons.melee.find(w=>w.name==='Blade copy');assert.deepEqual([blade.damage,blade.accuracy],[5,2]);
 await duplicateBtn('Ball').click();await page.locator('dialog [name="name"]').waitFor();assert.equal(await page.locator('dialog [name="name"]').inputValue(),'Ball copy');assert.equal(await page.locator('dialog [name="quantity"]').inputValue(),'0');await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.ammunition.some(a=>a.name==='Ball copy'));assert.deepEqual([(await data()).ammunition.find(a=>a.name==='Ball copy').damage,(await data()).ammunition.find(a=>a.name==='Ball').quantity],[12,20]);
 const rifleBefore=(await data()).weapons.ranged[0];await duplicateBtn(/^Rifle magazine/).click();await page.locator('dialog [name="name"]').waitFor();assert.equal(await page.locator('dialog [name="name"]').inputValue(),'Rifle magazine copy');await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.magazines.some(m=>m.name==='Rifle magazine copy'));assert.equal((await data()).weapons.ranged[0].magazineId,rifleBefore.magazineId);// the rifle keeps its own magazine
 // ---- Clouds and thermal imagers.
 await openEditor('consumable');await page.locator('dialog [name="subtype"]').selectOption('grenade');
 assert.deepEqual(await page.locator('dialog [name="cloud"] option').allTextContents(),['No cloud','Smoke cloud','Gas cloud']);assert.equal(await page.locator('dialog [name="cloud"]').inputValue(),'');assert.match(await page.locator('dialog').textContent(),/−50 accuracy, −5 Perception and Reaction\. Gas also −5 Endurance and an Endurance check when entering\. A thermal imager cancels the smoke part/);
 await page.locator('dialog [name="name"]').fill('Gas grenade');await page.locator('dialog [name="blastRadius"]').fill('3');await page.locator('dialog [name="cloud"]').selectOption('gas');await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.some(i=>i.name==='Gas grenade'));assert.equal((await data()).inventory.items.find(i=>i.name==='Gas grenade').cloud,'gas');
 assert.match(await page.locator('article.cp-card',{hasText:'Gas grenade'}).first().textContent(),/Gas cloud · Blast 3 m/);
 for(const kind of ['armor','shield','implant','resource']){await openEditor(kind);assert.equal(await page.locator('dialog [name="thermal"]').count(),1,kind+' can be a thermal imager');assert.equal(await page.locator('dialog [name="thermal"]').isChecked(),false);await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));}
 for(const kind of ['armor','shield','implant']){await openEditor(kind);assert.equal(await page.locator('dialog [name="gasProtection"]').count(),1,kind+' can protect against gas');assert.equal(await page.locator('dialog [name="gasProtection"]').isChecked(),false);await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));}
 for(const kind of ['resource','weapon','consumable']){await openEditor(kind);assert.equal(await page.locator('dialog [name="gasProtection"]').count(),0,kind+' does not (worn gear only)');await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));}
 for(const kind of ['weapon','consumable','ammo','magazine']){await openEditor(kind);assert.equal(await page.locator('dialog [name="thermal"]').count(),0,kind+' is not');await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));}
 await openEditor('armor');await page.locator('dialog [name="name"]').fill('Sealed suit');await page.locator('dialog [name="gasProtection"]').check();await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.some(i=>i.name==='Sealed suit'));assert.equal((await data()).inventory.items.find(i=>i.name==='Sealed suit').gasProtection,true);assert.match(await page.locator('article.cp-card',{hasText:'Sealed suit'}).first().textContent(),/Gas-proof/);
 await openEditor('resource');await page.locator('dialog [name="name"]').fill('Thermal goggles');await page.locator('dialog [name="thermal"]').check();await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.some(i=>i.name==='Thermal goggles'));assert.equal((await data()).inventory.items.find(i=>i.name==='Thermal goggles').thermal,true);
 assert.match(await page.locator('article.cp-card',{hasText:'Thermal goggles'}).first().textContent(),/Thermal/);
 // ---- "Start from the campaign item pool" only on a truly new item; it opens the pool.
 await openEditor('resource');assert.equal(await page.locator('dialog [data-from-pool]').count(),1);assert.match(await page.locator('dialog [data-from-pool]').textContent(),/start from the campaign item pool/);
 await page.locator('dialog [data-from-pool]').click();await page.locator('dialog.od-pool-dialog[open]').waitFor();assert.equal(await page.locator('dialog.od-item-editor[open]').count(),0);
 await page.keyboard.press('Escape');
 assert.deepEqual(errors,[]);console.log('Editor groups passed: electronics/durability summary, slots (open when none), abilities count, duplicate (items, weapons, ammo, magazines; resets), pool shortcut.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
