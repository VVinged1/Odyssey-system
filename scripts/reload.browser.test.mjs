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
 await page.addInitScript(()=>{globalThis.odysseyInitialInventory={version:5,items:[],magazines:[{id:'m1',name:'Rifle mag A',capacity:6,loaded:5,loadedAmmoId:'ball'},{id:'m2',name:'Rifle mag B',capacity:6,loaded:0,loadedAmmoId:''}]};});
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-od-action="add-item"]').waitFor({state:'attached'});
 const hero=()=>page.evaluate(()=>{const o=window.odysseyTest.data('hero').odyssey;return {w:o.weapons.ranged.map(w=>[w.loaded,w.magazineId||'']),ammo:o.ammunition[0].quantity,mags:Object.fromEntries(o.inventory.magazines.map(m=>[m.id,m.loaded]))};});
 const click=async sel=>{for(let i=0;i<30;i++){try{await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));const b=page.locator(sel).first();await b.scrollIntoViewIfNeeded({timeout:1000});await b.click({timeout:1000});return;}catch{await page.waitForTimeout(100);}}throw new Error('no button '+sel);};
 const waitStatus=re=>page.waitForFunction(re=>new RegExp(re).test(document.querySelector('#statusBox').textContent),re);
 // The character's owner (a player, not the GM) can reload.
 await page.evaluate(()=>window.odysseyTest.setRole('PLAYER','owner'));
 await click('[data-od-action="quick-reload"]');await waitStatus('Swapped in Rifle mag A');
 let h=await hero();assert.deepEqual(h.w,[[6,'m1']]);assert.equal(h.ammo,19);assert.equal(h.mags.m1,6);
 await click('[data-od-action="quick-reload"]');await waitStatus('already full');
 // Magazine button: the empty spare is filled from the reserve.
 await click('[data-od-action="quick-reload-mag"][data-id="m2"]');await waitStatus('Rifle mag B filled');
 h=await hero();assert.equal(h.mags.m2,6);assert.equal(h.ammo,13);
 assert.deepEqual(errors,[]);
 console.log('reload browser tests passed');
}finally{await browser.close();server.close();}
