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
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-od-action="add-item"]').waitFor({state:'attached'});
 const expand=async()=>{while(await page.locator('dialog details.od-section:not([open])>summary:visible').count())await page.locator('dialog details.od-section:not([open])>summary:visible').first().click();};
 await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));await page.locator('[data-od-action="add-item"]').click();await page.locator('dialog [name="kind"]').selectOption('armor');await expand();
 assert.equal(await page.locator('dialog [name="armorRelief"]').count(),0,'only implants can negate armor penalties');
 await page.locator('dialog [name="kind"]').selectOption('implant');await expand();
 await page.locator('dialog [name="name"]').fill('Exoskeleton');await page.locator('dialog [name="armorRelief"]').check();
 await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));
 await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.inventory.items.some(i=>i.name==='Exoskeleton'&&i.armorRelief===true));
 await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));
 assert.ok(await page.locator('.cp-pill',{hasText:'No armor penalties'}).count(),'the card shows the relief badge');
 assert.deepEqual(errors,[]);
 console.log('armor relief editor passed');
}finally{await browser.close();server.close();}
