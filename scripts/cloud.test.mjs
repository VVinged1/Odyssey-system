import assert from 'node:assert/strict';
import {thermalActive,gasProtected,blindFromClouds,cloudBonuses,desiredCloudEffects,reconcileCloudEffects,pointInZone,cloudEffectId,isCloudKind,OBSCURING} from '../cloud.js';
import {effectiveOdyssey,normalizeEffects,normalizeBonuses} from '../characterRules.js';
import {effectChips} from '../ui/characterView.js';
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
const odyssey=(items=[],extra={})=>({attributes:{Perception:12,Reaction:10,Endurance:9},skills:{},skillLabels:{},skillCategories:{},skillPerks:{},skillStrengthBonuses:{},skillRangeReduction:{},effects:[],inventory:{items},...extra});
const gear=over=>({id:'g',name:'Thermal visor',kind:'armor',quantity:1,equippedPart:'Head',thermal:true,criticalMax:2,criticalDamage:0,offline:'',...over});
test('A thermal imager works while worn or carried, and not when unequipped, destroyed, offline or gone',()=>{
  assert.equal(thermalActive(odyssey([gear()])),true);
  assert.equal(thermalActive(odyssey([gear({kind:'implant',criticalMax:0})])),true);
  assert.equal(thermalActive(odyssey([gear({kind:'resource',equippedPart:''})])),true);// a carried gadget
  assert.equal(thermalActive(odyssey([gear({equippedPart:''})])),false);// armor in the bag
  assert.equal(thermalActive(odyssey([gear({offline:'offline'})])),false);assert.equal(thermalActive(odyssey([gear({offline:'burned'})])),false);// EMP
  assert.equal(thermalActive(odyssey([gear({criticalDamage:2})])),false);// destroyed armor
  assert.equal(thermalActive(odyssey([gear({quantity:0})])),false);assert.equal(thermalActive(odyssey([gear({thermal:false})])),false);
  assert.equal(thermalActive(odyssey([])),false);assert.equal(thermalActive(undefined),false);assert.equal(thermalActive(odyssey([gear({kind:'tool'})])),false);
});
test('Smoke: -50 accuracy, -5 Perception and Reaction; gas adds -5 Endurance; a thermal imager cancels only the obscuring part',()=>{
  assert.deepEqual(cloudBonuses('smoke'),{attributes:{Perception:-5,Reaction:-5},skills:{},accuracy:-50});
  assert.deepEqual(cloudBonuses('gas'),{attributes:{Perception:-5,Reaction:-5,Endurance:-5},skills:{},accuracy:-50});
  assert.deepEqual(cloudBonuses('smoke',{thermal:true}),{attributes:{},skills:{}});
  assert.deepEqual(cloudBonuses('gas',{thermal:true}),{attributes:{Endurance:-5},skills:{}});// breathing is not helped by thermal vision
  assert.deepEqual(OBSCURING,{accuracy:-50,attributes:{Perception:-5,Reaction:-5}});assert.equal(isCloudKind('smoke'),true);assert.equal(isCloudKind('gas'),true);assert.equal(isCloudKind('frag'),false);
});
const zone=(id,x,y,r,kind='smoke')=>({id,center:{x,y},radiusPx:r,kind});
test('Inside means within the radius (edge included); several clouds each give their own effect; other zone kinds are ignored',()=>{
  const z=zone('a',100,100,50);
  assert.equal(pointInZone({x:150,y:100},z),true);assert.equal(pointInZone({x:150.01,y:100},z),false);assert.equal(pointInZone({x:130,y:130},z),true);assert.equal(pointInZone({x:140,y:140},z),false);
  const eff=desiredCloudEffects({x:100,y:100},odyssey(),[z,zone('b',120,100,80,'gas'),zone('c',100,100,500,'frag'),zone('d',900,900,10)]);
  assert.deepEqual(eff.map(e=>[e.id,e.kind,e.name,e.thermal]),[[cloudEffectId('b'),'gas','Gas cloud',false],[cloudEffectId('a'),'smoke','Smoke cloud',false]]);// gas first
  assert.deepEqual(desiredCloudEffects({x:100,y:100},odyssey([gear()]),[z])[0].bonuses,{attributes:{},skills:{}});
});
test('Overlapping clouds do not stack the sight penalties: they ride on one cloud (gas first) and move on when it is gone; toxic parts stack',()=>{
  const smokeA=zone('a',0,0,50),smokeB=zone('b',0,0,50),gas1=zone('g1',0,0,50,'gas'),gas2=zone('g2',0,0,50,'gas'),at={x:0,y:0};
  let eff=desiredCloudEffects(at,odyssey(),[smokeA,smokeB]);assert.deepEqual(eff.map(e=>[e.id,e.bonuses.accuracy??0]),[[cloudEffectId('a'),-50],[cloudEffectId('b'),0]]);// -50 once, not -100
  eff=desiredCloudEffects(at,odyssey(),[smokeA,gas1]);assert.deepEqual(eff.map(e=>[e.kind,e.bonuses.accuracy??0,e.bonuses.attributes.Perception??0,e.bonuses.attributes.Endurance??0]),[['gas',-50,-5,-5],['smoke',0,0,0]]);
  eff=desiredCloudEffects(at,odyssey(),[smokeA,gas1,gas2]);assert.deepEqual(eff.map(e=>e.bonuses.attributes.Endurance??0),[-5,-5,0]);// two gas clouds: Endurance -10 in total, sight -5 / -50 once
  const total=list=>list.reduce((sum,e)=>sum+(e.bonuses.accuracy||0),0);assert.equal(total(eff),-50);
  // the cloud that carried the penalties disappears: the next one takes them over
  eff=desiredCloudEffects(at,odyssey(),[smokeA]);assert.equal(eff[0].bonuses.accuracy,-50);
  // a thermal imager: nobody carries sight penalties, gas still poisons
  eff=desiredCloudEffects(at,odyssey([gear()]),[smokeA,gas1]);assert.deepEqual(eff.map(e=>[e.kind,e.bonuses.accuracy??0,e.bonuses.attributes.Endurance??0]),[['gas',0,-5],['smoke',0,0]]);
});
test('Gas protection: worn armor, shield or implant with the flag; physical, so EMP does not switch it off; a destroyed plate stops it',()=>{
  const suit=over=>({id:'s',name:'Sealed suit',kind:'armor',quantity:1,equippedPart:'Torso',gasProtection:true,criticalMax:3,criticalDamage:0,offline:'',...over});
  assert.equal(gasProtected(odyssey([suit()])),true);assert.equal(gasProtected(odyssey([suit({kind:'shield'})])),true);assert.equal(gasProtected(odyssey([suit({kind:'implant',criticalMax:0})])),true);
  assert.equal(gasProtected(odyssey([suit({offline:'burned'})])),true,'not an electronic function');
  assert.equal(gasProtected(odyssey([suit({equippedPart:''})])),false);assert.equal(gasProtected(odyssey([suit({criticalDamage:3})])),false);assert.equal(gasProtected(odyssey([suit({quantity:0})])),false);
  assert.equal(gasProtected(odyssey([suit({gasProtection:false})])),false);assert.equal(gasProtected(odyssey([suit({kind:'resource'})])),false,'worn gear only');assert.equal(gasProtected(undefined),false);
  // in gas: no Endurance penalty; the sight penalties stay (they are not poison); thermal + sealed leaves nothing
  assert.deepEqual(cloudBonuses('gas',{sealed:true}),{attributes:{Perception:-5,Reaction:-5},skills:{},accuracy:-50});
  assert.deepEqual(cloudBonuses('gas',{sealed:true,thermal:true}),{attributes:{},skills:{}});assert.deepEqual(cloudBonuses('smoke',{sealed:true}),cloudBonuses('smoke'));
  const eff=desiredCloudEffects({x:0,y:0},odyssey([suit()]),[zone('g',0,0,10,'gas')]);assert.deepEqual([eff[0].sealed,eff[0].bonuses.attributes.Endurance],[true,undefined]);
  assert.equal(desiredCloudEffects({x:0,y:0},odyssey(),[zone('g',0,0,10,'gas')])[0].sealed,false);
});
test('A character in a cloud is made blind unless a thermal imager works',()=>{
  const smoke=zone('a',0,0,10);
  assert.equal(blindFromClouds([]),false);assert.equal(blindFromClouds(desiredCloudEffects({x:0,y:0},odyssey(),[smoke])),true);
  assert.equal(blindFromClouds(desiredCloudEffects({x:0,y:0},odyssey([gear()]),[smoke])),false);assert.equal(blindFromClouds(desiredCloudEffects({x:99,y:0},odyssey(),[smoke])),false);
  assert.equal(blindFromClouds(desiredCloudEffects({x:0,y:0},odyssey([gear({offline:'offline'})]),[smoke,zone('g',0,0,10,'gas')])),true);// the imager is knocked out
});
test('Reconcile adds effects on entering, removes them on leaving, updates them when thermal changes, keeps other effects and is idempotent',()=>{
  const mine=[{id:'stim',name:'Stim',bonuses:{attributes:{Agility:1},skills:{}}}];
  const inSmoke=desiredCloudEffects({x:0,y:0},odyssey(),[zone('s',0,0,10)]);
  let r=reconcileCloudEffects(mine,inSmoke);
  assert.deepEqual([r.changed,r.entered.map(e=>e.kind),r.effects.map(e=>e.id)],[true,['smoke'],['stim',cloudEffectId('s')]]);assert.equal(r.effects[1].duration,'while in the cloud');assert.equal(r.effects[1].bonuses.accuracy,-50);
  let again=reconcileCloudEffects(r.effects,inSmoke);assert.deepEqual([again.changed,again.entered.length],[false,0]);
  // put on a thermal imager: the same cloud now gives less
  const thermal=desiredCloudEffects({x:0,y:0},odyssey([gear()]),[zone('s',0,0,10)]);
  again=reconcileCloudEffects(r.effects,thermal);assert.deepEqual([again.changed,again.entered.length,again.effects[1].bonuses],[true,0,{attributes:{},skills:{}}]);
  // walk out: the cloud effect goes, the stim stays
  const out=reconcileCloudEffects(r.effects,[]);assert.deepEqual([out.changed,out.effects.map(e=>e.id)],[true,['stim']]);assert.equal(reconcileCloudEffects(out.effects,[]).changed,false);
  // walking into a second cloud only counts that one as entered
  const two=desiredCloudEffects({x:0,y:0},odyssey(),[zone('s',0,0,10),zone('g',0,0,10,'gas')]);
  const next=reconcileCloudEffects(r.effects,two);assert.deepEqual(next.entered.map(e=>e.kind),['gas']);
});
test('Accuracy is an effect modifier: it sums across effects, survives normalization and shows on the effect chip',()=>{
  const effects=normalizeEffects([{id:'cloud:a',name:'Smoke cloud',bonuses:{accuracy:-50,attributes:{Perception:-5}}},{id:'x',name:'Aim',bonuses:{accuracy:20}},{id:'big',name:'Huge',bonuses:{accuracy:99999}},{id:'junk',name:'Junk',bonuses:{accuracy:'abc'}}]);
  assert.deepEqual(effects.map(e=>e.bonuses.accuracy),[-50,20,999,undefined]);assert.deepEqual(normalizeBonuses({accuracy:0}),{attributes:{},skills:{}});
  const eff=effectiveOdyssey(odyssey([],{effects:effects.slice(0,2)}));assert.equal(eff.modifiers.accuracy,-30);assert.equal(eff.attributes.Perception,7);
  assert.equal(effectiveOdyssey(odyssey()).modifiers.accuracy,0);
  assert.match(effectChips(effectiveOdyssey(odyssey([],{effects:effects.slice(0,1)})),true),/Accuracy -50 · Perception -5/);// an accuracy-only effect is listed too
  assert.match(effectChips(effectiveOdyssey(odyssey([],{effects:[{id:'o',name:'Only acc',bonuses:{accuracy:-10}}]})),false),/Only acc/);
});
console.log(n+' cloud cases passed.');
