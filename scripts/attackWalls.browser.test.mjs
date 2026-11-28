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
 await page.goto(`http://127.0.0.1:${server.address().port}/`);await page.locator('[data-combat-layout="attack"] [data-action="pick-attack-target"]').waitFor({state:'attached'});
 await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));
 const loaded=()=>page.evaluate(()=>window.odysseyTest.data().odyssey.weapons.ranged[0].loaded),status=()=>page.locator('#statusBox').textContent();
 const idle=()=>page.waitForFunction(()=>!document.querySelector('dialog[open]'));
 const attack=async()=>{for(let i=0;i<30;i++){try{await page.evaluate(()=>document.querySelectorAll('details').forEach(d=>d.open=true));const b=page.locator('[data-combat-layout="attack"] [data-action="perform-attack"]');await b.scrollIntoViewIfNeeded({timeout:1000});await b.click({timeout:1000});return;}catch{await page.waitForTimeout(100);}}throw new Error('Attack button not clickable');};// the panel re-renders and can detach the node mid-call
 const log=()=>page.evaluate(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).map(e=>({title:e.title,body:e.body}));});
 await page.locator('[data-attack-field="weaponName"]').selectOption('ranged:rifle');
 await page.locator('[data-combat-layout="attack"] [data-action="pick-attack-target"]').click();
 await page.evaluate(async()=>{await window.odysseyTest.state.targetMode.onToolClick({}, {target:window.odysseyTest.state.items.find(i=>i.id==='enemy')});});
 await page.waitForFunction(()=>window.odysseyTest.data().odyssey.attackDraft.targetTokenId==='enemy');
 const wall=()=>page.evaluate(()=>{window.odysseyTest.state.items.push({id:'w1',type:'WALL',layer:'FOG',visible:true,position:{x:0,y:0},rotation:0,scale:{x:1,y:1},points:[{x:200,y:-100},{x:200,y:400}],blocking:true,doubleSided:true,metadata:{}});window.odysseyTest.refresh();});
 const noWalls=()=>page.evaluate(()=>{const s=window.odysseyTest.state;s.items=s.items.filter(i=>i.type!=='WALL'&&i.type!=='CURVE');window.odysseyTest.refresh();});
 assert.equal(await loaded(),4);
 // Open ground: the shot is fired and no wall dialog appears.
 await attack();await page.waitForFunction(()=>window.odysseyTest.data().odyssey.weapons.ranged[0].loaded===3);assert.equal(await page.locator('dialog[open]').count(),0);
 // A wall between hero (100,100) and enemy (300,100): the GM is asked; cancelling spends nothing.
 const enemyHistory=()=>page.evaluate(()=>window.odysseyTest.data('enemy').history?.length||0),historyBefore=await enemyHistory();
 await wall();await attack();await page.locator('dialog[open]').waitFor();assert.match(await page.locator('dialog[open]').textContent(),/Target behind a wall/);
 await page.locator('dialog [data-cancel]').click();await idle();await page.waitForFunction(()=>/Attack cancelled: the target is behind a wall/.test(document.querySelector('#statusBox').textContent));
 assert.equal(await loaded(),3);assert.equal(await enemyHistory(),historyBefore);
 // The GM can attack anyway; the log says so.
 await attack();await page.locator('dialog[open]').waitFor();await page.locator('dialog button[type="submit"]').click();await page.waitForFunction(()=>window.odysseyTest.data().odyssey.weapons.ranged[0].loaded===2);await idle();
 await page.waitForFunction(()=>{const room=window.odysseyTest.state.room,key=Object.keys(room).find(k=>/debug/i.test(k));return (room[key]||[]).some(e=>e.body.includes('GM attacked through a wall'));});
 // Players cannot: nothing is rolled or spent.
 await page.evaluate(()=>window.odysseyTest.setRole('PLAYER'));await page.waitForFunction(()=>document.querySelector('[data-combat-layout="attack"] [data-action="perform-attack"]'));
 await attack();await page.waitForFunction(()=>/behind a wall: the attack is blocked/.test(document.querySelector('#statusBox').textContent));
 assert.equal(await loaded(),2);assert.equal(await page.locator('dialog[open]').count(),0);
 // Smoke & Spectre lines block too; an open door or a window lets the shot through.
 await noWalls();
 const smokeLine=meta=>page.evaluate(meta=>{const s=window.odysseyTest.state;s.items=s.items.filter(i=>i.id!=='ss1');const m={};for(const [k,v] of Object.entries(meta))m['com.battle-system.smoke/'+k]=v;s.items.push({id:'ss1',type:'CURVE',layer:'POINTER',visible:true,position:{x:0,y:0},rotation:0,scale:{x:1,y:1},points:[{x:200,y:-100},{x:200,y:400}],style:{closed:false},metadata:m});window.odysseyTest.refresh();},meta);
 await smokeLine({isVisionLine:true,blocking:true});await attack();await page.waitForFunction(()=>/behind a wall: the attack is blocked/.test(document.querySelector('#statusBox').textContent));assert.equal(await loaded(),2);
 await page.evaluate(()=>{document.querySelector('#statusBox').textContent='';});
 await smokeLine({isVisionLine:true,blocking:false,isDoor:true});await attack();await page.waitForFunction(()=>window.odysseyTest.data().odyssey.weapons.ranged[0].loaded===1);// open door
 await smokeLine({isVisionLine:true,blocking:true,isWindow:true});await attack();await page.waitForFunction(()=>window.odysseyTest.data().odyssey.weapons.ranged[0].loaded===0);// window
 assert.deepEqual(errors,[]);console.log('Attack walls passed: open ground, GM prompt/cancel/override with log, player blocked, Smoke & Spectre lines, open door, window.');
}catch(error){console.error(error);process.exitCode=1;}finally{await browser.close();server.close();}
