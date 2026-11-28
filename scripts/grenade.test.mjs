import assert from 'node:assert/strict';
globalThis.window??=globalThis;// the browser test SDK expects a window
import {build} from 'esbuild';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
// grenade.js reuses the real V1 damage math, which lives in a module that imports the Owlbear SDK: bundle it against the test SDK.
const root=path.resolve(fileURLToPath(new URL('..',import.meta.url)));
const bundle=await build({entryPoints:[path.join(root,'grenade.js')],bundle:true,format:'esm',platform:'node',write:false,alias:{'@owlbear-rodeo/sdk':path.join(root,'scripts/fixtures/mockSdk.js')}});
const {throwResolution,scatterOffset,blastDamage,blastBonuses,hasBlastEffect,blastTargets,blastFactor,wallSegments,wallStats,SMOKE_WINDOWS_BLOCK,lineBlocked,throwDifficulty,rollThrowCheck,resolveThrowCheck,SCATTER_METERS}=await import('data:text/javascript;base64,'+Buffer.from(bundle.outputFiles[0].text).toString('base64'));
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
const seq=values=>{const queue=[...values];return ()=>{if(!queue.length)throw Error('Unexpected random draw.');return queue.shift();};};
const stage=outcome=>({kind:'skill',result:{outcome}});
const check=(success,...outcomes)=>({mode:'skill',success,stages:outcomes.map(stage)});
test('Difficulty: none up to 5 m, above that d100 +1 for every full metre past 5',()=>{
  assert.deepEqual(throwDifficulty(1,seq([])),{value:0,label:'≤5 m: difficulty 0'});assert.equal(throwDifficulty(5,seq([])).value,0);// no draw in the near band
  assert.equal(throwDifficulty(5.1,seq([.495])).value,50);assert.equal(throwDifficulty(5.9,seq([.495])).value,50);// no full metre past 5 yet
  assert.equal(throwDifficulty(6,seq([.495])).value,51);assert.equal(throwDifficulty(9.9,seq([.495])).value,54);assert.equal(throwDifficulty(20,seq([.005])).value,16);assert.equal(throwDifficulty(45.9,seq([.995])).value,140);
  assert.equal(throwDifficulty(10,seq([.495])).label,'>5 m: d100 +5');
});
test('Throw check: d100 + skill×10 against the difficulty; criticals are the usual 95+/5- rolls',()=>{
  let r=rollThrowCheck(0,3,seq([.495]));assert.equal(r.outcome,'success');assert.equal(r.totalSecondary,0);
  r=rollThrowCheck(3,10,seq([.195,.445]));assert.equal([r.totalPrimary,r.totalSecondary,r.outcome].join('|'),'50|50|failure');// 20+30 vs 45+5: a tie fails
  r=rollThrowCheck(3,10,seq([.205,.445]));assert.equal(r.outcome,'success');// 51 > 50
  r=rollThrowCheck(0,40,seq([.945,.995]));assert.equal(r.outcome,'critical-success');// roll 95 beats any difficulty
  r=rollThrowCheck(10,3,seq([.045]));assert.equal(r.outcome,'critical-failure');// roll 5 fails even with no difficulty and a maxed skill
  assert.equal(rollThrowCheck(0,3,seq([.935])).outcome,'success');assert.equal(rollThrowCheck(0,3,seq([.055])).outcome,'success');// 94 and 6 are not critical
  assert.match(rollThrowCheck(0,20,seq([.5,.5])).note,/d100 \+15/);
});
test('Throw check pipeline: no skill = no roll; unknown skill = characteristic first, then level 0',()=>{
  const odyssey={skills:{Throwing:2},skillLabels:{Throwing:'Throwing'},grantedSkills:{},attributes:{Reaction:10}},attributes=['Reaction','Agility'];let rolled=[];
  const run=(useSkill,{attribute='',char={outcome:'success'},throwRolls=[.495,.495],distance=10}={})=>resolveThrowCheck({odyssey,item:{useSkill},attribute,distance,attributes,rollCharacter:()=>({...char}),rollThrow:(level,d)=>{rolled.push(level);return rollThrowCheck(level,d,seq(throwRolls));}});
  let r=run('');assert.deepEqual([r.mode,r.success,r.stages.length],['none',true,0]);
  r=run('Throwing',{throwRolls:[.395,.495]});assert.deepEqual([r.mode,rolled.at(-1),r.success],['skill',2,true]);// 40+20 > 50
  r=run('Throwing',{throwRolls:[.195,.495]});assert.equal(r.success,false);
  assert.throws(()=>run('Alchemy'),/Choose a characteristic/);
  rolled=[];r=run('Alchemy',{attribute:'Reaction',char:{outcome:'failure'}});assert.equal(r.success,false);assert.equal(rolled.length,0);assert.equal(r.stages.length,1);// failed characteristic: no throw roll
  r=run('Alchemy',{attribute:'Reaction',throwRolls:[.495,.0]});assert.deepEqual([rolled.at(-1),r.stages.map(s=>s.kind)],[0,['attribute','random']]);
});
test('Landing: success on target, failure scatters, critical failure at the thrower, critical success is noted',()=>{
  assert.deepEqual(throwResolution(check(true,'success')),{landing:'aimed',crit:''});assert.equal(throwResolution(check(false,'failure')).landing,'scatter');
  assert.equal(throwResolution(check(false,'critical-failure')).landing,'thrower');assert.equal(throwResolution(check(false,'success','critical-failure')).landing,'thrower');// attribute passed, throw critically failed
  assert.deepEqual(throwResolution(check(true,'critical-success')),{landing:'aimed',crit:'success'});
  assert.deepEqual(throwResolution({mode:'none',success:true,stages:[]}),{landing:'aimed',crit:''});
});
test('Scatter offset stays within the configured distance band',()=>{
  const [min,max]=SCATTER_METERS;for(const [a,b] of [[0,0],[.25,.5],[.99,.999],[.5,1-1e-9]]){const o=scatterOffset(a,b);assert.ok(o.meters>=min&&o.meters<=max);assert.ok(Math.abs(Math.hypot(o.dx,o.dy)-o.meters)<1e-9);}
});
test('Zones: 100% in the inner third of the radius, 50% in the middle, 25% in the outer, boundaries inclusive',()=>{
  const f=(m,r)=>blastFactor(m,r);
  assert.deepEqual([0,1,2,2.01,4,4.01,6].map(m=>f(m,6)),[1,1,1,.5,.5,.25,.25]);assert.deepEqual([1.5,1.51,3,3.01,4.5].map(m=>f(m,4.5)),[1,.5,.5,.25,.25]);assert.equal(f(0,0),.25);
});
test('Blast damage: zone factor and margin over armor',()=>{
  const item={blastDamage:40};
  assert.equal(blastDamage(item,6,1).crit,1);// 34
  assert.equal(blastDamage(item,6,.5).serious,1);// 20-6
  assert.equal(blastDamage(item,6,.25).minor,1);// 10-6
  assert.equal(blastDamage(item,6,.125).label,'No damage.');// 5 < armor
  assert.equal(blastDamage({blastDamage:0},0,1).crit,0);assert.equal(blastDamage({blastDamage:20},0).serious,1);
});
test('Effect bonuses scale and round toward zero; vanished entries are dropped',()=>{
  const item={bonuses:{attributes:{Reaction:-5,Perception:-3,Endurance:-1},skills:{Shoot:-4}}};
  assert.deepEqual(blastBonuses(item,1).attributes,{Reaction:-5,Perception:-3,Endurance:-1});
  assert.deepEqual([blastBonuses(item,.5).attributes,blastBonuses(item,.5).skills],[{Reaction:-2,Perception:-1},{Shoot:-2}]);
  assert.deepEqual([blastBonuses(item,.25).attributes,blastBonuses(item,.25).skills],[{Reaction:-1},{Shoot:-1}]);
  assert.equal(hasBlastEffect(item),true);assert.equal(hasBlastEffect({bonuses:blastBonuses({bonuses:{attributes:{Endurance:-1},skills:{}}},.25)}),false);assert.equal(hasBlastEffect({}),false);
});
const wall=(over={})=>({type:'WALL',blocking:true,doubleSided:true,position:{x:0,y:0},rotation:0,scale:{x:1,y:1},points:[{x:200,y:-100},{x:200,y:400}],...over});
test('Walls: blocking WALL items become world-space segments (position, rotation, scale); open doors and other items are ignored',()=>{
  assert.deepEqual(wallSegments([wall()]),[[200,-100,200,400]]);
  assert.deepEqual(wallSegments([wall({position:{x:10,y:20}})]),[[210,-80,210,420]]);
  assert.deepEqual(wallSegments([wall({scale:{x:2,y:.5}})]),[[400,-50,400,200]]);
  const rotated=wallSegments([wall({rotation:90,points:[{x:0,y:0},{x:100,y:0}]})])[0];assert.ok(Math.abs(rotated[2]-0)<1e-9&&Math.abs(rotated[3]-100)<1e-9);// 90 degrees turns +x into +y
  assert.deepEqual(wallSegments([wall({blocking:false}),{type:'IMAGE',points:[{x:0,y:0},{x:1,y:1}]},wall({points:[{x:0,y:0}]})]),[]);
  assert.equal(wallSegments([wall({points:[{x:0,y:0},{x:10,y:0},{x:10,y:10}]})]).length,2);// a polyline: one segment per pair
});
test('Line of sight: crossing blocks; same side, past the end, parallel and gaps do not; touching counts as blocked',()=>{
  const segs=wallSegments([wall()]),block=(a,b)=>lineBlocked(a,b,segs);// wall: x=200 from y=-100 to y=400
  assert.equal(block({x:300,y:100},{x:100,y:100}),true);assert.equal(block({x:100,y:100},{x:300,y:100}),true);// either direction
  assert.equal(block({x:300,y:100},{x:250,y:100}),false);// same side
  assert.equal(block({x:300,y:500},{x:100,y:500}),false);// passes below the wall's end
  assert.equal(block({x:300,y:-300},{x:150,y:-300}),false);
  assert.equal(block({x:300,y:100},{x:300,y:300}),false);// parallel
  assert.equal(block({x:300,y:100},{x:200,y:100}),true);// ends exactly on the wall
  assert.equal(block({x:200,y:-300},{x:200,y:600}),true);// collinear overlap
  assert.equal(block({x:300,y:100},{x:100,y:100}),true);assert.equal(lineBlocked({x:0,y:0},{x:10,y:10},[]),false);
});
const smoke=(over={},meta={})=>({type:'CURVE',layer:'POINTER',position:{x:0,y:0},rotation:0,scale:{x:1,y:1},points:[{x:200,y:-100},{x:200,y:400}],style:{closed:false},metadata:{'com.battle-system.smoke/isVisionLine':true,'com.battle-system.smoke/blocking':true,'com.battle-system.smoke/doubleSided':true,...meta},...over});
test('Smoke & Spectre vision lines (CURVE + isVisionLine) block; open doors, windows and ordinary drawings do not',()=>{
  assert.deepEqual(wallSegments([smoke()]),[[200,-100,200,400]]);
  assert.deepEqual(wallSegments([smoke({position:{x:10,y:20}})]),[[210,-80,210,420]]);
  assert.equal(wallSegments([smoke({},{'com.battle-system.smoke/blocking':false})]).length,0);// open door
  assert.equal(wallSegments([smoke({},{'com.battle-system.smoke/isDoor':true})]).length,1);// closed door blocks
  assert.equal(wallSegments([smoke({},{'com.battle-system.smoke/isDoor':true,'com.battle-system.smoke/blocking':false})]).length,0);
  assert.equal(wallSegments([smoke({},{'com.battle-system.smoke/isWindow':true})]).length,0);// windows let a blast through
  assert.equal(SMOKE_WINDOWS_BLOCK,false);
  assert.equal(wallSegments([smoke({metadata:{}}),smoke({metadata:{'com.battle-system.smoke/isVisionLine':false}}),smoke({type:'SHAPE'})]).length,0);// plain drawings
  const noFlag=smoke();delete noFlag.metadata['com.battle-system.smoke/blocking'];assert.equal(wallSegments([noFlag]).length,1);// no flag = blocking
  assert.equal(wallSegments([smoke({points:[{x:0,y:0},{x:10,y:0},{x:10,y:10}],style:{closed:true}})]).length,3);// closed curve adds its last edge
  assert.equal(wallSegments([smoke({points:[{x:0,y:0}]})]).length,0);
});
test('Line of sight works with Smoke & Spectre lines the same way as with native walls',()=>{
  const segs=wallSegments([smoke()]);assert.equal(lineBlocked({x:300,y:100},{x:100,y:100},segs),true);assert.equal(lineBlocked({x:300,y:100},{x:250,y:100},segs),false);
});
test('Wall stats count native walls and Smoke & Spectre lines, doors, open lines and windows',()=>{
  const stats=wallStats([wall(),wall({blocking:false}),smoke(),smoke({},{'com.battle-system.smoke/isDoor':true}),smoke({},{'com.battle-system.smoke/blocking':false}),smoke({},{'com.battle-system.smoke/isWindow':true}),{type:'IMAGE'}]);
  assert.deepEqual(stats,{native:2,nativeOpen:1,smoke:4,smokeDoors:1,smokeOpen:1,smokeWindows:1});
});
await (async()=>{
  const tokens=[{id:'a',d:0},{id:'b',d:4.9},{id:'c',d:5},{id:'d',d:5.01},{id:'e',d:null}];
  const hits=await blastTargets({x:0,y:0},tokens,5,async(_,t)=>t.d);
  assert.deepEqual(hits.map(h=>h.token.id),['a','b','c']);n++;console.log('PASS Everyone within the radius is hit, boundary included, nearest first');
})();
test('Smoke & Spectre doors: doorOpen=true opens a door that still says blocking=true; closed doors and windows keep their rules',()=>{
  const line=meta=>({type:'CURVE',metadata:Object.fromEntries(Object.entries({isVisionLine:true,...meta}).map(([k,v])=>['com.battle-system.smoke/'+k,v])),points:[{x:0,y:-50},{x:0,y:50}],position:{x:0,y:0},rotation:0,scale:{x:1,y:1}});
  const blocks=item=>lineBlocked({x:-20,y:0},{x:20,y:0},wallSegments([item]));
  assert.equal(blocks(line({blocking:true,isDoor:true,doorOpen:true})),false);
  assert.equal(blocks(line({blocking:true,isDoor:true,doorOpen:false})),true);
  assert.equal(blocks(line({blocking:true,isDoor:true})),true);
  assert.equal(blocks(line({blocking:false,isDoor:true})),false);
});
console.log(n+' grenade cases passed.');
