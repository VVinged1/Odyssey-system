import assert from 'node:assert/strict';
globalThis.window??=globalThis;// the browser test SDK expects a window
import {build} from 'esbuild';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
// grenade.js reuses the real V1 damage math, which lives in a module that imports the Owlbear SDK: bundle it against the test SDK.
const root=path.resolve(fileURLToPath(new URL('..',import.meta.url)));
const bundle=await build({entryPoints:[path.join(root,'grenade.js')],bundle:true,format:'esm',platform:'node',write:false,alias:{'@owlbear-rodeo/sdk':path.join(root,'scripts/fixtures/mockSdk.js')}});
const {throwResolution,scatterOffset,blastDamage,blastBonuses,hasBlastEffect,blastTargets,SCATTER_METERS}=await import('data:text/javascript;base64,'+Buffer.from(bundle.outputFiles[0].text).toString('base64'));
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
const stage=outcome=>({kind:'skill',result:{outcome}});
const check=(success,...outcomes)=>({mode:'skill',success,stages:outcomes.map(stage)});
test('Success lands on target; failure beyond 5 m scatters; inside 5 m a plain failure still lands',()=>{
  assert.deepEqual(throwResolution(check(true,'success'),12),{landing:'aimed',crit:'',noDodge:false});
  assert.equal(throwResolution(check(false,'failure'),12).landing,'scatter');
  assert.equal(throwResolution(check(false,'failure'),5).landing,'aimed');assert.equal(throwResolution(check(false,'failure'),5.1).landing,'scatter');
});
test('Critical failure always drops at the thrower; critical success lands exactly and cannot be avoided',()=>{
  for(const d of [1,5,30])assert.equal(throwResolution(check(false,'critical-failure'),d).landing,'thrower');
  assert.equal(throwResolution(check(false,'success','critical-failure'),2).landing,'thrower');// attribute passed, skill critically failed
  assert.deepEqual(throwResolution(check(true,'critical-success'),30),{landing:'aimed',crit:'success',noDodge:true});
  assert.equal(throwResolution(check(false,'critical-success'),30).crit,'success');
});
test('No skill means no roll: always on target, no criticals',()=>{
  assert.deepEqual(throwResolution({mode:'none',success:true,stages:[]},50),{landing:'aimed',crit:'',noDodge:false});
});
test('Scatter offset stays within the configured distance band',()=>{
  const [min,max]=SCATTER_METERS;for(const [a,b] of [[0,0],[.25,.5],[.99,.999],[.5,1-1e-9]]){const o=scatterOffset(a,b);assert.ok(o.meters>=min&&o.meters<=max);assert.ok(Math.abs(Math.hypot(o.dx,o.dy)-o.meters)<1e-9);}
});
test('Blast damage is the margin over armor; avoiding halves it',()=>{
  assert.equal(blastDamage({blastDamage:20},0).serious,1);assert.equal(blastDamage({blastDamage:20},19).minor,1);assert.equal(blastDamage({blastDamage:20},20).label,'No damage.');
  assert.equal(blastDamage({blastDamage:40},0).crit,1);assert.equal(blastDamage({blastDamage:40},0,true).serious,1);assert.equal(blastDamage({blastDamage:0},0).crit,0);
});
test('Effect bonuses halve toward zero when avoided and empty effects are detected',()=>{
  const item={bonuses:{attributes:{Reaction:-5,Perception:-3,Endurance:-1},skills:{Shoot:-4}}};
  assert.deepEqual(blastBonuses(item,true).attributes,{Reaction:-2,Perception:-1});assert.deepEqual(blastBonuses(item,true).skills,{Shoot:-2});assert.equal(blastBonuses(item).attributes.Reaction,-5);
  assert.equal(hasBlastEffect(item),true);assert.equal(hasBlastEffect({bonuses:{attributes:{},skills:{}}}),false);assert.equal(hasBlastEffect({}),false);
});
await (async()=>{
  const tokens=[{id:'a',d:0},{id:'b',d:4.9},{id:'c',d:5},{id:'d',d:5.01},{id:'e',d:null}];
  const hits=await blastTargets({x:0,y:0},tokens,5,async(_,t)=>t.d);
  assert.deepEqual(hits.map(h=>h.token.id),['a','b','c']);n++;console.log('PASS Everyone within the radius is hit, boundary included, nearest first');
})();
console.log(n+' grenade cases passed.');
