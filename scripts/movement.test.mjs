import assert from 'node:assert/strict';
import {movementBudget,normalizeMovement,emptyMovement,recordMove,undoMove,resetMovement,setSpent,remainingMovement,crossedLimit,round1,BASE_MOVEMENT} from '../movement.js';
import {effectiveOdyssey,normalizeEffects,normalizeBonuses} from '../characterRules.js';
import {effectChips} from '../ui/characterView.js';
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
const o=(agility,extra={})=>({attributes:{Agility:agility},modifiers:{},...extra});
test('Budget: 10 m, +1 m for every point of Agility above 10, never below 10 for low Agility, plus modifiers',()=>{
  assert.equal(BASE_MOVEMENT,10);
  assert.deepEqual([5,10,11,12,15,20].map(a=>movementBudget(o(a))),[10,10,11,12,15,20]);
  assert.equal(movementBudget(o(12,{modifiers:{movement:-3}})),9);assert.equal(movementBudget(o(12,{modifiers:{movement:2.5}})),14.5);assert.equal(movementBudget(o(10,{modifiers:{movement:-99}})),0);// never negative
  assert.equal(movementBudget({}),10);assert.equal(movementBudget(undefined),10);assert.equal(movementBudget(o('x')),10);
});
test('Movement modifier is an effect value: summed from effects, kept through normalization, shown on the chip',()=>{
  const effects=normalizeEffects([{id:'a',name:'Cold',bonuses:{movement:-3}},{id:'b',name:'Boots',bonuses:{movement:1.26}},{id:'c',name:'Huge',bonuses:{movement:9999}},{id:'d',name:'Junk',bonuses:{movement:'x'}}]);
  assert.deepEqual(effects.map(e=>e.bonuses.movement),[-3,1.5,99,undefined]);assert.deepEqual(normalizeBonuses({movement:0}),{attributes:{},skills:{}});
  const base={attributes:{Agility:12},skills:{},skillLabels:{},skillCategories:{},skillPerks:{},skillStrengthBonuses:{},skillRangeReduction:{},inventory:{items:[]}};
  const eff=effectiveOdyssey({...base,effects:effects.slice(0,2)});assert.equal(eff.modifiers.movement,-1.5);assert.equal(movementBudget(eff),10.5);// 10 + 2 - 1.5
  assert.equal(effectiveOdyssey({...base,effects:[]}).modifiers.movement,0);
  assert.match(effectChips(effectiveOdyssey({...base,effects:effects.slice(0,1)}),false),/Cold<\/b> Movement -3 m/);
});
test('Moves add up, are rounded to 0.1 m, and only the last 20 are kept',()=>{
  const A={x:0,y:0},B={x:300,y:0},C={x:300,y:200};
  let m=recordMove(emptyMovement(),{from:A,to:B,meters:3});assert.deepEqual([m.spent,m.last,m.moves.length],[3,B,1]);
  m=recordMove(m,{from:B,to:C,meters:2.26});assert.deepEqual([m.spent,m.last],[5.3,C]);assert.equal(round1(0.04),0);assert.equal(round1(1.25),1.3);
  let many=emptyMovement();for(let i=0;i<30;i++)many=recordMove(many,{from:A,to:B,meters:1});assert.deepEqual([many.spent,many.moves.length],[30,20]);
  assert.deepEqual(normalizeMovement(undefined),emptyMovement());assert.deepEqual(normalizeMovement({spent:-5,last:{x:'a'},moves:[{from:{x:1,y:1}}]}),{spent:0,last:null,moves:[]});assert.equal(normalizeMovement({spent:1e9}).spent,9999);
});
test('Undo takes the last step back and returns the position to go back to; nothing to undo is null',()=>{
  const A={x:0,y:0},B={x:300,y:0},C={x:300,y:200};
  let m=recordMove(recordMove(emptyMovement(),{from:A,to:B,meters:3}),{from:B,to:C,meters:2});
  let u=undoMove(m);assert.deepEqual([u.move.from,u.movement.spent,u.movement.last,u.movement.moves.length],[B,3,B,1]);
  u=undoMove(u.movement);assert.deepEqual([u.move.from,u.movement.spent,u.movement.last,u.movement.moves.length],[A,0,A,0]);
  assert.equal(undoMove(u.movement),null);assert.equal(undoMove(emptyMovement()),null);
  assert.equal(undoMove({spent:2,last:C,moves:[]}),null,'a GM-set value has no steps to undo');
});
test('Reset (new turn / GM restore) clears spent and steps but keeps the position; the GM can set an exact value',()=>{
  const A={x:0,y:0},B={x:300,y:0};let m=recordMove(emptyMovement(),{from:A,to:B,meters:3});
  assert.deepEqual(resetMovement(m),{spent:0,last:B,moves:[]});
  assert.equal(setSpent(m,1.26).spent,1.3);assert.equal(setSpent(m,-4).spent,0);assert.equal(setSpent(m,'abc').spent,0);assert.deepEqual(setSpent(m,7).moves.length,1);
});
test('Remaining and the moment the budget is crossed',()=>{
  assert.equal(remainingMovement(12,{spent:7.5}),4.5);assert.equal(remainingMovement(12,{spent:13}),-1);assert.equal(remainingMovement(12,undefined),12);
  assert.equal(crossedLimit(12,10,12),false);assert.equal(crossedLimit(12,10,12.1),true);assert.equal(crossedLimit(12,13,15),false);assert.equal(crossedLimit(12,0,50),true);
});
console.log(n+' movement cases passed.');
