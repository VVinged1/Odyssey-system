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
 const openEditor=async kind=>{await page.locator('[data-od-action="add-item"]').click();await page.locator('dialog [name="kind"]').selectOption(kind);while(await page.locator('dialog details.od-section:not([open])>summary:visible').count())await page.locator('dialog details.od-section:not([open])>summary:visible').first().click();};// the groups (electronics, slots, bonuses) start closed
 const save=async()=>{await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));};
 // New implants are electronic by default; armor is not; both can be set. Protection accepts negative values (vulnerable).
 await openEditor('implant');assert.equal(await page.locator('dialog [name="electronic"]').isChecked(),true);assert.equal(await page.locator('dialog [name="empProtection"]').inputValue(),'-10');assert.equal(await page.locator('dialog [name="hp"]').inputValue(),'1');// implant defaults: electronic, -10, durability 1
 assert.equal(await page.locator('dialog label',{hasText:/^CD/}).count()>0,true);assert.doesNotMatch(await page.locator('dialog').textContent(),/\bHP\b/);assert.match(await page.locator('dialog').textContent(),/CD = critical durability: how many critical hits it can take/);// titles say CD, the description spells it out
 assert.equal(await page.locator('dialog .od-emp-protection').isVisible(),true);await page.locator('dialog [name="electronic"]').uncheck();assert.equal(await page.locator('dialog .od-emp-protection').isVisible(),false,'protection is hidden while not electronic');await page.locator('dialog [name="electronic"]').check();assert.equal(await page.locator('dialog .od-emp-protection').isVisible(),true);
 await page.locator('dialog [name="kind"]').selectOption('armor');while(await page.locator('dialog details.od-section:not([open])>summary:visible').count())await page.locator('dialog details.od-section:not([open])>summary:visible').first().click();assert.equal(await page.locator('dialog [name="electronic"]').isChecked(),true);assert.equal(await page.locator('dialog [name="hp"]').count(),0);// kept while switching type; armor uses its critical durability instead of HP
 await page.locator('dialog [name="electronic"]').uncheck();await page.locator('dialog [name="kind"]').selectOption('shield');while(await page.locator('dialog details.od-section:not([open])>summary:visible').count())await page.locator('dialog details.od-section:not([open])>summary:visible').first().click();assert.equal(await page.locator('dialog [name="electronic"]').isChecked(),false);
 await page.locator('dialog [data-cancel]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));
 await openEditor('armor');assert.equal(await page.locator('dialog [name="electronic"]').isChecked(),false);assert.equal(await page.locator('dialog .od-emp-protection').isVisible(),false);// armor: electronic is off, so no protection field
 await page.locator('dialog [name="name"]').fill('Powered plate');await page.locator('dialog [name="armor"]').fill('10');await page.locator('dialog [name="electronic"]').check();await page.locator('dialog [name="empProtection"]').fill('-20');
 await page.locator('dialog [name="equipmentSlot"][value="any"]').check();await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.some(i=>i.name==='Powered plate'));
 let item=await page.evaluate(()=>window.odysseyTest.data().odyssey.inventory.items.find(i=>i.name==='Powered plate'));assert.deepEqual([item.electronic,item.empProtection,item.offline],[true,-20,'']);
 // Weapons (melee and ranged) carry the same two fields.
 await openEditor('weapon');await page.locator('dialog [name="weaponKind"]').selectOption('melee');while(await page.locator('dialog details.od-section:not([open])>summary:visible').count())await page.locator('dialog details.od-section:not([open])>summary:visible').first().click();assert.equal(await page.locator('dialog [name="electronic"]').isChecked(),true);assert.equal(await page.locator('dialog [name="empProtection"]').inputValue(),'10');assert.equal(await page.locator('dialog [name="hp"]').inputValue(),'1');// weapon defaults: electronic, 10, durability 1
 await page.locator('dialog [name="name"]').fill('Arc blade');await page.locator('dialog [name="damage"]').fill('5');await page.locator('dialog [name="empProtection"]').fill('15');await page.locator('dialog [name="hp"]').fill('2');await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.weapons.melee.some(w=>w.name==='Arc blade'));
 let weapon=await page.evaluate(()=>window.odysseyTest.data().odyssey.weapons.melee.find(w=>w.name==='Arc blade'));assert.deepEqual([weapon.electronic,weapon.empProtection,weapon.hp,weapon.hpDamage,weapon.offline],[true,15,2,0,'']);
 // Editing keeps an EMP state set in play: the edit form does not wipe "offline".
 await page.evaluate(()=>{const w=window.odysseyTest.data().odyssey.weapons.melee.find(w=>w.name==='Arc blade');w.offline='offline';w.offlineNote='2 rounds';w.hpDamage=1;window.odysseyTest.refresh();});
 await page.locator('article.cp-card',{hasText:'Arc blade'}).locator('[data-od-action="edit-entry"]').click();while(await page.locator('dialog details.od-section:not([open])>summary:visible').count())await page.locator('dialog details.od-section:not([open])>summary:visible').first().click();await page.locator('dialog [name="empProtection"]').fill('30');await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.weapons.melee.find(w=>w.name==='Arc blade').empProtection===30);
 weapon=await page.evaluate(()=>window.odysseyTest.data().odyssey.weapons.melee.find(w=>w.name==='Arc blade'));assert.deepEqual([weapon.offline,weapon.offlineNote,weapon.hpDamage],['offline','2 rounds',1]);// editing keeps the EMP state and the critical damage taken
 await page.locator('article.cp-card',{hasText:'Arc blade'}).locator('[data-od-action="edit-entry"]').click();while(await page.locator('dialog details.od-section:not([open])>summary:visible').count())await page.locator('dialog details.od-section:not([open])>summary:visible').first().click();assert.equal(await page.locator('dialog [name="hpDamage"]').inputValue(),'1');assert.match(await page.locator('dialog label',{hasText:'CD taken'}).first().textContent(),/CD taken/);await page.locator('dialog [name="hpDamage"]').fill('0');await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.weapons.melee.find(w=>w.name==='Arc blade').hpDamage===0);// GM correction
 // Grenades have an EMP strength; other usables do not.
 await openEditor('consumable');assert.equal(await page.locator('dialog [name="hp"]').inputValue(),'1');// every item has a critical durability
 await page.locator('dialog [name="subtype"]').selectOption('grenade');while(await page.locator('dialog details.od-section:not([open])>summary:visible').count())await page.locator('dialog details.od-section:not([open])>summary:visible').first().click();assert.equal(await page.locator('dialog [name="empStrength"]').count(),1);
 assert.equal(await page.locator('dialog [name="leaveZone"]').isChecked(),true);// the area stays on the map by default
 await page.locator('dialog [name="name"]').fill('EMP grenade');await page.locator('dialog [name="empStrength"]').fill('45');await page.locator('dialog [name="blastRadius"]').fill('4');await page.locator('dialog [name="leaveZone"]').uncheck();await save();
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.inventory.items.some(i=>i.name==='EMP grenade'));
 assert.deepEqual(await page.evaluate(()=>{const g=window.odysseyTest.data().odyssey.inventory.items.find(i=>i.name==='EMP grenade');return [g.empStrength,g.leaveZone];}),[45,false]);
 await openEditor('consumable');await page.locator('dialog [name="subtype"]').selectOption('medkit');assert.equal(await page.locator('dialog [name="empStrength"]').count(),0);await page.locator('dialog [data-cancel]').click();
 assert.deepEqual(errors,[]);console.log('EMP editor passed: electronic flag defaults, protection (negative too), weapons, offline state kept on edit, grenade EMP strength.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
