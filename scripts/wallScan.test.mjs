import assert from 'node:assert/strict';
import {scanSceneWalls} from '../wallScan.js';
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
const wall=(over={})=>({id:'w',type:'WALL',layer:'FOG',blocking:true,doubleSided:true,position:{x:0,y:0},rotation:0,scale:{x:1,y:1},points:[{x:0,y:0},{x:10,y:0}],metadata:{},...over});
test('Counts native walls (blocking, open, one-sided) and reports the segments the grenade check would use',()=>{
  const items=[wall(),wall({id:'w2',blocking:false}),wall({id:'w3',doubleSided:false}),{id:'t',type:'IMAGE',layer:'CHARACTER',metadata:{'com.codex.body-hp/data':{}}}];
  const r=scanSceneWalls(items,list=>list.filter(i=>i.type==='WALL'&&i.blocking!==false).map(()=>[0,0,1,1]));
  assert.equal(r.walls,3);assert.equal(r.blocking,2);
  assert.match(r.text,/Scene items: 4/);assert.match(r.text,/Native WALL items: 3 \(blocking 2, open\/non-blocking 1, one-sided 1\)/);assert.match(r.text,/segments used for grenade line of sight: 2/);assert.match(r.text,/FOG \/ WALL x3/);assert.match(r.text,/CHARACTER \/ IMAGE x1/);assert.match(r.text,/First wall: .*"points"/);
});
test('Lists other extensions\' metadata keys with layer/type, counts and an example, but not our own data',()=>{
  const ss=(id,type)=>({id,type,layer:'FOG',position:{x:5,y:6},rotation:0,scale:{x:1,y:1},points:[{x:0,y:0},{x:50,y:0}],metadata:{'com.battle-system.smoke/vision':{blocking:true,id}}});
  const r=scanSceneWalls([ss('a','CURVE'),ss('b','CURVE'),ss('c','LINE'),{id:'t',type:'IMAGE',layer:'CHARACTER',metadata:{'com.codex.body-hp/data':{secret:1}}}]);
  assert.deepEqual(r.extensionKeys.sort(),['com.battle-system.smoke/vision  [FOG / CURVE]','com.battle-system.smoke/vision  [FOG / LINE]']);
  assert.match(r.text,/com\.battle-system\.smoke\/vision  \[FOG \/ CURVE\] x2/);assert.match(r.text,/values: .*"id":"a"\} x1/);assert.match(r.text,/example geometry: .*"points"/);
  assert.doesNotMatch(r.text,/secret/);
});
test('Value distributions are shown, with Smoke & Spectre line stats when provided',()=>{
  const line=(blocking,extra={})=>({id:String(Math.random()),type:'CURVE',layer:'POINTER',metadata:{'com.battle-system.smoke/blocking':blocking,...extra}});
  const r=scanSceneWalls([line(true),line(true),line(false,{'com.battle-system.smoke/isWindow':true})],()=>[1,2],()=>({smoke:3,smokeDoors:1,smokeOpen:1,smokeWindows:1}));
  assert.match(r.text,/blocking  \[POINTER \/ CURVE\] x3\n    values: true x2, false x1/);assert.match(r.text,/Smoke & Spectre vision lines: 3 \(doors 1, open\/non-blocking 1, windows 1/);assert.equal(r.smoke,3);assert.equal(r.segments,2);
});
test('An empty or ordinary scene says so and long values are shortened',()=>{
  assert.match(scanSceneWalls([]).text,/Native WALL items: 0/);assert.match(scanSceneWalls([]).text,/No items carry other extensions' metadata/);
  const r=scanSceneWalls([{id:'x',type:'PATH',layer:'FOG',metadata:{'other/key':{blob:'y'.repeat(5000)}}}]);assert.ok(r.text.length<1500);assert.match(r.text,/…/);
});
console.log(n+' wall scan cases passed.');
