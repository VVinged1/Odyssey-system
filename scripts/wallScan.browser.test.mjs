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
 const page=await browser.newPage({viewport:{width:700,height:900}}),errors=[];page.setDefaultTimeout(10000);page.on('pageerror',e=>errors.push(e.message));
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('#scanWallsBtn').waitFor({state:'visible'});
 await page.evaluate(()=>{const s=window.odysseyTest.state;
  s.items.push({id:'w1',type:'WALL',layer:'FOG',visible:true,position:{x:0,y:0},rotation:0,scale:{x:1,y:1},points:[{x:200,y:-100},{x:200,y:400}],blocking:true,doubleSided:true,metadata:{}});
  s.items.push({id:'ss1',type:'CURVE',layer:'FOG',visible:true,position:{x:10,y:10},rotation:0,scale:{x:1,y:1},points:[{x:0,y:0},{x:90,y:0}],metadata:{'com.battle-system.smoke/vision':{blocking:true}}});});
 await page.locator('#scanWallsBtn').click();await page.locator('dialog.od-report-dialog[open]').waitFor();
 const text=await page.locator('dialog textarea').inputValue();
 for(const part of ['Native WALL items: 1 (blocking 1, open/non-blocking 0, one-sided 0)','segments used for grenade line of sight: 1','FOG / WALL x1','FOG / CURVE x1','com.battle-system.smoke/vision  [FOG / CURVE] x1','values: {"blocking":true} x1'])assert.ok(text.includes(part),'report has: '+part+'\n'+text);
 assert.doesNotMatch(text,/com\.codex\.body-hp/);
 assert.match(await page.locator('#statusBox').textContent(),/Walls found: 1 native \(1 blocking\), 0 Smoke & Spectre lines, 1 segments used/);
 await page.locator('dialog.od-report-dialog [type="submit"]').click();await page.waitForFunction(()=>!document.querySelector('dialog[open]'));
 // Players do not see the button, and cannot trigger it.
 await page.evaluate(()=>window.odysseyTest.setRole('PLAYER'));await page.waitForFunction(()=>document.querySelector('#scanWallsBtn').hidden);
 assert.deepEqual(errors,[]);console.log('Scan walls passed: native walls, other-extension keys with examples, own data hidden, GM only.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
