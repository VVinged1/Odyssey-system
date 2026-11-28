import assert from 'node:assert/strict';
import {rollEmpCheck,critsFromMargin,moduleHp,electronicModules,applyEmp,restoreModule,moduleOffline} from '../emp.js';
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
const seq=values=>{const queue=[...values];return ()=>{if(!queue.length)throw Error('Unexpected random draw.');return queue.shift();};};
// Rolls come in pairs: the protection d100 first, then the pulse d100. .495 -> 50, .395 -> 40, .995 -> 100, .985 -> 99, .945 -> 95, .045 -> 5, .935 -> 94, .055 -> 6, .195 -> 20, .005 -> 1
test('Protection side (d100 + protection + shielding) against the pulse (d100 + strength x ring share); a tie loses',()=>{
  let r=rollEmpCheck({protection:20,shield:10,strength:60,factor:.5,rand:seq([.495,.395])});// 80 vs 40+30
  assert.deepEqual([r.protectionTotal,r.pulseTotal,r.margin,r.outcome,r.crits],[80,70,-10,'resisted',0]);
  r=rollEmpCheck({protection:20,shield:0,strength:60,factor:.5,rand:seq([.395,.395])});// 60 vs 70
  assert.deepEqual([r.protectionTotal,r.pulseTotal,r.margin,r.outcome,r.crits],[60,70,10,'offline',0]);
  r=rollEmpCheck({rand:seq([.495,.495])});assert.deepEqual([r.margin,r.outcome,r.crits],[0,'offline',0]);// 50 vs 50
  r=rollEmpCheck({strength:25,factor:.25,rand:seq([.495,.495])});assert.equal(r.pulseTotal,56);// 25 x 25% = 6.25 rounds to 6
  r=rollEmpCheck({protection:-30,rand:seq([.495,.395])});assert.deepEqual([r.protectionTotal,r.outcome],[20,'offline']);// negative protection = vulnerable
});
test('Critical hits on the module come from the margin exactly like weapon damage: 1-30 none, 31-60 one, 61-90 two, 91-120 three',()=>{
  assert.deepEqual([0,1,30,31,60,61,90,91,120,121].map(critsFromMargin),[0,0,0,1,1,2,2,3,3,4]);
  const margin=strength=>rollEmpCheck({strength,rand:seq([.495,.995])});// protection 50 vs 100 + strength
  assert.deepEqual([margin(0),margin(10),margin(11),margin(40),margin(41)].map(r=>[r.margin,r.crits,r.outcome]),[[50,1,'offline'],[60,1,'offline'],[61,2,'offline'],[90,2,'offline'],[91,3,'offline']]);
  assert.deepEqual(rollEmpCheck({rand:seq([.495,.795])}).crits,0);assert.equal(rollEmpCheck({rand:seq([.495,.805])}).crits,1);// margin 30 / 31
});
test('Protection roll 95+ always resists; 5 or less always costs at least 2 critical hits; 6 and 94 are ordinary',()=>{
  let r=rollEmpCheck({strength:500,rand:seq([.945,.995])});assert.deepEqual([r.outcome,r.crits,r.critical],['resisted',0,'success']);
  r=rollEmpCheck({protection:999,rand:seq([.045,.005])});assert.deepEqual([r.outcome,r.crits,r.critical],['offline',2,'failure']);// even with huge protection
  r=rollEmpCheck({rand:seq([.045,.995])});assert.deepEqual([r.margin,r.crits],[95,3]);// the margin's 3 crits beat the minimum of 2
  r=rollEmpCheck({rand:seq([.045,.545])});assert.deepEqual([r.margin,r.crits],[50,2]);// margin 50 = 1 crit: the minimum of 2 applies
  assert.equal(rollEmpCheck({protection:999,rand:seq([.055,.005])}).outcome,'resisted');assert.equal(rollEmpCheck({rand:seq([.935,.995])}).critical,'');
});
test('Module durability: armor and shields use criticalMax/criticalDamage, everything else its own durability',()=>{
  assert.deepEqual(moduleHp({kind:'armor',criticalMax:5,criticalDamage:2,hp:1,hpDamage:1}),{max:5,damage:2});
  assert.deepEqual(moduleHp({kind:'shield',criticalMax:3}),{max:3,damage:0});
  assert.deepEqual(moduleHp({kind:'implant',hp:2,hpDamage:1,criticalMax:9}),{max:2,damage:1});// an implant's criticalMax is its body-part critical durability bonus, not its own durability
  assert.deepEqual(moduleHp({hp:1}),{max:1,damage:0});assert.deepEqual(moduleHp(undefined),{max:0,damage:0});
});
const character=()=>({empShield:10,
  inventory:{items:[
    {id:'arm',name:'Cyber arm',kind:'implant',quantity:1,equippedPart:'R.Arm',electronic:true,empProtection:20,hp:1,hpDamage:0,offline:''},
    {id:'eye',name:'Eye',kind:'implant',quantity:1,equippedPart:'Head',electronic:true,empProtection:0,hp:2,hpDamage:0,offline:''},
    {id:'vest',name:'Plain vest',kind:'armor',quantity:1,equippedPart:'Torso',electronic:false,criticalMax:5,criticalDamage:0,offline:''},
    {id:'suit',name:'Powered suit',kind:'armor',quantity:1,equippedPart:'Torso',electronic:true,empProtection:5,criticalMax:5,criticalDamage:0,offline:''},
    {id:'spare',name:'Spare implant',kind:'implant',quantity:1,equippedPart:'',electronic:true,hp:1,offline:''},
    {id:'gone',name:'Empty',kind:'implant',quantity:0,equippedPart:'Head',electronic:true,hp:1,offline:''},
    {id:'bag',name:'Bag item',kind:'tool',quantity:1,equippedPart:'',electronic:true,hp:1,offline:''}]},
  weapons:{melee:[{id:'blade',name:'Blade',electronic:false,hp:1,hpDamage:0,offline:''}],ranged:[{id:'rifle',name:'Smart rifle',electronic:true,empProtection:30,hp:1,hpDamage:0,offline:''},{name:'Pistol',electronic:true,empProtection:0,hp:1,hpDamage:0,offline:''}]}});
test('Only worn electronic armor/shields/implants and electronic weapons are modules',()=>{
  assert.deepEqual(electronicModules(character()).map(m=>[m.type,m.name,m.protection]),[['item','Cyber arm',20],['item','Eye',0],['item','Powered suit',5],['weapon-ranged','Smart rifle',30],['weapon-ranged','Pistol',0]]);
});
test('applyEmp: every module rolls with the shielding; a loss is offline, 31+ also costs durability, used-up durability burns the module out',()=>{
  const o=character(),by=id=>o.inventory.items.find(i=>i.id===id);
  // arm 50+20+10=80 vs 40: resisted | eye 40+0+10=50 vs 50: tie, margin 0 -> offline, no durability lost | suit 20+5+10=35 vs 100: margin 65 -> 2 crits on its durability |
  // rifle: critical resist | pistol: protection roll 5 -> 2 crits, durability 1 -> burned out
  const rows=applyEmp(o,{strength:0,factor:1,duration:'3 rounds',rand:seq([.495,.395, .395,.495, .195,.995, .945,.995, .045,.005])});
  assert.deepEqual(rows.map(r=>[r.name,r.outcome,r.crits,r.hpLost]),[['Cyber arm','resisted',0,0],['Eye','offline',0,0],['Powered suit','offline',2,2],['Smart rifle','resisted',0,0],['Pistol','burned',2,1]]);
  assert.deepEqual([by('arm').offline,by('eye').offline,by('eye').offlineNote,by('eye').hpDamage],['','offline','3 rounds',0]);
  assert.deepEqual([by('suit').offline,by('suit').offlineNote,by('suit').criticalDamage,rows[2].hpLeft,rows[2].hpMax],['offline','3 rounds',2,3,5]);// armor loses durability, not hpDamage
  assert.deepEqual([o.weapons.ranged[0].offline,o.weapons.ranged[1].offline,o.weapons.ranged[1].offlineNote,o.weapons.ranged[1].hpDamage],['','burned','',1]);
  assert.equal(by('vest').offline,'');assert.equal(by('spare').offline,'');assert.equal(by('spare').hpDamage??0,0);assert.deepEqual(rows.map(r=>r.shield),[10,10,10,10,10]);
  // A second pulse: crits accumulate, nothing gets better, the burned pistol stays burned even when it resists, an offline module stays offline with its note.
  const again=applyEmp(o,{strength:0,duration:'later',rand:seq([.395,.995, .395,.995, .395,.995, .945,.5, .945,.5])});
  assert.deepEqual(again.map(r=>[r.name,r.outcome,r.crits,r.hpLost]),[['Cyber arm','offline',0,0],['Eye','offline',1,1],['Powered suit','offline',1,1],['Smart rifle','resisted',0,0],['Pistol','resisted',0,0]]);// the roll itself resisted; the pistol stays burned out
  assert.deepEqual([by('arm').offline,by('arm').offlineNote,by('eye').hpDamage,by('eye').offlineNote,by('suit').criticalDamage,o.weapons.ranged[1].offline],['offline','later',1,'3 rounds',3,'burned']);// the eye keeps its first note
  // A third one knocks the last durability out of the eye: burned out, note cleared.
  const third=applyEmp(o,{strength:0,rand:seq([.945,.5, .395,.995, .945,.5, .945,.5, .945,.5])});
  assert.deepEqual([third[1].outcome,third[1].hpLeft,by('eye').offline,by('eye').offlineNote],['burned',0,'burned','']);
  assert.deepEqual(applyEmp({inventory:{items:[]},weapons:{melee:[],ranged:[]}},{strength:50,rand:seq([])}),[]);
});
test('A module with no durability can go offline but never burns out; armor burns out when its durability is gone',()=>{
  const o={inventory:{items:[{id:'a',name:'Old implant',kind:'implant',quantity:1,equippedPart:'Head',electronic:true,hp:0,offline:''},{id:'s',name:'Thin shield',kind:'shield',quantity:1,equippedPart:'L.Arm',electronic:true,criticalMax:1,criticalDamage:0,offline:''}]},weapons:{melee:[],ranged:[]}};
  const rows=applyEmp(o,{strength:100,rand:seq([.045,.995, .045,.995])});// protection 5: at least 2 crits each
  assert.deepEqual(rows.map(r=>[r.name,r.outcome,r.hpLost,r.hpMax]),[['Old implant','offline',0,0],['Thin shield','burned',1,1]]);
  assert.deepEqual([o.inventory.items[0].offline,o.inventory.items[1].offline,o.inventory.items[1].criticalDamage],['offline','burned',1]);
});
test('Restore clears the state; repair also removes all critical damage (armor included); unknown modules are refused',()=>{
  const o=character();o.inventory.items[0].offline='burned';o.inventory.items[0].offlineNote='x';o.inventory.items[0].hpDamage=1;o.weapons.ranged[1].offline='offline';o.weapons.ranged[1].hpDamage=1;o.inventory.items[3].criticalDamage=4;o.inventory.items[3].offline='burned';
  restoreModule(o,'item','arm');assert.deepEqual([o.inventory.items[0].offline,o.inventory.items[0].offlineNote,o.inventory.items[0].hpDamage],['','',1]);// plain restore keeps the critical damage
  restoreModule(o,'item','arm',{repair:true});assert.equal(o.inventory.items[0].hpDamage,0);
  restoreModule(o,'weapon-ranged','1',{repair:true});assert.deepEqual([o.weapons.ranged[1].offline,o.weapons.ranged[1].hpDamage],['',0]);// weapon without an id is addressed by its index
  restoreModule(o,'item','suit',{repair:true});assert.deepEqual([o.inventory.items[3].offline,o.inventory.items[3].criticalDamage],['',0]);
  assert.throws(()=>restoreModule(o,'item','nope'),/no longer exists/);assert.throws(()=>restoreModule(o,'weapon-melee','9'),/no longer exists/);
  assert.equal(moduleOffline({offline:'offline'}),true);assert.equal(moduleOffline({offline:'burned'}),true);assert.equal(moduleOffline({offline:''}),false);assert.equal(moduleOffline(undefined),false);
});
console.log(n+' EMP cases passed.');
