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
 const mv=id=>page.evaluate(id=>window.odysseyTest.data(id).odyssey.movement,id);
 const place=async(id,x,y)=>{await page.evaluate(([id,x,y])=>{const t=window.odysseyTest.state.items.find(i=>i.id===id);t.position={x,y};t.lastModifiedUserId='owner';window.odysseyTest.refresh();},[id,x,y]);};
 const waitSpent=(v)=>page.waitForFunction(v=>window.odysseyTest.data('hero').odyssey.movement?.spent===v,v);
 const pos=id=>page.evaluate(id=>window.odysseyTest.state.items.find(i=>i.id===id).position,id);
 // Baseline: first sight only records where the token stands.
 // The GM's own free-move toggle: not counted.
 await page.evaluate(()=>{document.querySelectorAll('details').forEach(d=>d.open=true);});
 await page.locator('[data-move-free]').check();
 await page.waitForTimeout(600);await place('hero',200,100);await page.waitForFunction(()=>window.odysseyTest.data('hero').odyssey.movement?.last?.x===200);
 assert.equal((await mv('hero')).spent,0);
 await page.locator('[data-move-free]').uncheck();
 // Counted move: 200 -> 500 px = 3 m.
 await place('hero',500,100);await waitSpent(3);
 assert.match(await page.locator('[data-movement-text]').innerText(),/^3 \/ 12 m/);
 // Wall between 500 and 800: the move is put back and not counted.
 await page.evaluate(()=>{window.odysseyTest.state.items.push({id:'wall',type:'WALL',layer:'DRAWING',visible:true,position:{x:0,y:0},points:[{x:650,y:0},{x:650,y:400}],metadata:{'com.battle-system.smoke/blocking':true}});});
 await place('hero',800,100);await page.waitForFunction(()=>window.odysseyTest.state.items.find(i=>i.id==='hero').position.x===500);
 assert.equal((await mv('hero')).spent,3);
 await page.waitForFunction(()=>/Stopped by WALL on layer DRAWING/.test(JSON.stringify(window.odysseyTest.state.room)));
 // Over the limit only warns.
 await place('hero',500,500);await waitSpent(7);
 await place('hero',500,900);await waitSpent(11);
 await place('hero',500,1300);await waitSpent(15);
 await page.waitForFunction(()=>JSON.stringify(window.odysseyTest.state.room).includes('over the movement limit'));
 // Undo returns the last step.
 await page.locator('[data-od-action="move-undo"]').click();await waitSpent(11);
 assert.deepEqual(await pos('hero'),{x:500,y:900});
 // GM sets what was spent, then restores.
 await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));
 await page.locator('[data-move-spent]').fill('2');await page.locator('[data-move-spent]').dispatchEvent('change');await waitSpent(2);
 await page.locator('[data-od-action="move-restore"]').click();await waitSpent(0);
 // New turn for everyone.
 await place('hero',600,900);await waitSpent(1);
 await page.locator('#newTurnBtn').click();await waitSpent(0);
 // Initiative active flag renews the budget.
 await place('hero',700,900);await waitSpent(1);
 await page.evaluate(()=>{const t=window.odysseyTest.state.items.find(i=>i.id==='hero');t.metadata['com.codex.odyssey-initiative/metadata']={active:false};window.odysseyTest.refresh();});
 await page.waitForTimeout(400);
 await page.evaluate(()=>{const t=window.odysseyTest.state.items.find(i=>i.id==='hero');t.metadata['com.codex.odyssey-initiative/metadata']={active:true};window.odysseyTest.refresh();});
 await waitSpent(0);
 // Selected token shows a ring and label.
 await page.waitForFunction(()=>window.odysseyTest.state.local.some(i=>i.metadata&&i.metadata['com.codex.body-hp/move-overlay']));
 // Editing a body part rebuilds the sheet; the scroll position stays.
 await page.setViewportSize({width:900,height:500});await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));
 const partInput=page.locator('input[data-action="set-field"][data-field="max"]').first();await partInput.scrollIntoViewIfNeeded();
 const before=await page.evaluate(()=>document.scrollingElement.scrollTop);assert.ok(before>100,'page must be scrolled for this check');
 await partInput.fill('9');await partInput.dispatchEvent('change');await page.waitForTimeout(800);
 assert.equal(await page.evaluate(()=>document.scrollingElement.scrollTop),before,'scroll position kept after a body part edit');
 assert.deepEqual(errors,[]);
 console.log('movement browser tests passed');
}finally{await browser.close();server.close();}
