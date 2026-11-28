import assert from 'node:assert/strict';
import {effectiveOdyssey,armorSummary} from '../characterRules.js';
import {movementBudget} from '../movement.js';
const make=(armor,skills={})=>({attributes:{Strength:10,Agility:12,Endurance:10,Reaction:10,Perception:10,Intelligence:10,Charisma:10,Willpower:10,Magic:0},skills:{Parry:5,...skills},skillLabels:{},skillCategories:{},skillPerks:{},skillStrengthBonuses:{},effects:[],
  inventory:{items:[{id:'a',name:'Armor',kind:'armor',quantity:1,equippedPart:'Torso',armor,criticalMax:2,criticalDamage:0,bonuses:{}}]}});
const fx=o=>effectiveOdyssey(o);
let n=0;const test=(name,f)=>{f();n++;console.log('PASS',name);};
test('Class boundaries: 70 / 140 / 260',()=>{for(const [v,k] of [[1,'light_armor'],[70,'light_armor'],[71,'medium_armor'],[140,'medium_armor'],[141,'heavy_armor'],[260,'heavy_armor'],[261,'superheavy_armor'],[350,'superheavy_armor']])assert.equal(armorSummary(make(v)).key,k,String(v));});
test('Untrained attribute penalties',()=>{
  let e=fx(make(50));assert.deepEqual([e.attributes.Agility,e.attributes.Endurance,e.attributes.Strength],[11,9,10]);
  e=fx(make(100));assert.deepEqual([e.attributes.Agility,e.attributes.Endurance,e.attributes.Strength],[10,8,8]);
  for(const v of [200,300]){e=fx(make(v));assert.deepEqual([e.attributes.Agility,e.attributes.Endurance,e.attributes.Strength],[8,5,6],String(v));}});
test('Light armor trained: no penalties at all',()=>{const e=fx(make(50,{light_armor:1}));assert.equal(e.attributes.Agility,12);assert.equal(e.skills.Parry,5);assert.equal(e.modifiers.movement,0);assert.equal(movementBudget(e),12);});
test('Medium armor trained: Parry -1, movement -3 m, no attribute penalties',()=>{const e=fx(make(100,{medium_armor:1}));assert.deepEqual([e.attributes.Agility,e.attributes.Endurance,e.attributes.Strength],[12,10,10]);assert.equal(e.skills.Parry,4);assert.equal(e.modifiers.movement,-3);assert.equal(movementBudget(e),9);});
test('Heavy trained: Parry -3, movement -3 m; superheavy: Parry -3, movement -6 m',()=>{for(const [v,m] of [[200,-3],[300,-6]]){const e=fx(make(v,{[v>260?'superheavy_armor':'heavy_armor']:1}));assert.equal(e.skills.Parry,2,String(v));assert.equal(e.modifiers.movement,m);assert.equal(movementBudget(e),12+m);assert.match(e.effectRows.find(r=>r.id==='armor-training').name,/stealth auto-fails/);}});
test('Parry never drops below 0 and is not invented when the character has none',()=>{let e=fx(make(200,{heavy_armor:1,Parry:1}));assert.equal(e.skills.Parry,0);
  const o=make(200,{heavy_armor:1});delete o.skills.Parry;e=fx(o);assert.equal(Object.hasOwn(e.skills,'Parry'),false);assert.equal(e.modifiers.movement,-3);});
test('Untrained armor has no extra training penalties on top',()=>{const e=fx(make(200));assert.equal(e.skills.Parry,5);assert.equal(e.modifiers.movement,0);});
const withImplant=(o,extra={})=>{o.inventory.items.push({id:'exo',name:'Exoskeleton',kind:'implant',quantity:1,equippedPart:'L.Arm',armor:0,criticalMax:1,criticalDamage:0,armorRelief:true,bonuses:{},...extra});return o;};
test('Exoskeleton implant removes untrained attribute penalties and the trained Parry/movement penalties',()=>{
  let e=fx(withImplant(make(200)));assert.equal(e.attributes.Agility,12);assert.equal(e.attributes.Endurance,10);assert.equal(e.attributes.Strength,10);assert.equal(e.armorRelief,true);
  e=fx(withImplant(make(300,{superheavy_armor:1})));assert.equal(e.skills.Parry,5);assert.equal(e.modifiers.movement,0);assert.equal(movementBudget(e),12);
  assert.equal(e.effectRows.some(r=>r.id==='armor-penalty'||r.id==='armor-training'),false);});
test('Relief needs the item worn, working and not EMP-offline; it does not touch other bonuses',()=>{
  for(const extra of [{equippedPart:''},{offline:'offline'},{criticalMax:1,criticalDamage:1,kind:'armor'}]){const e=fx(withImplant(make(200),extra));assert.equal(e.attributes.Agility,8,JSON.stringify(extra));}
  const e=fx(withImplant(make(200),{bonuses:{attributes:{Strength:2},skills:{}}}));assert.equal(e.attributes.Strength,12);});
console.log(n+' armor training cases passed.');
