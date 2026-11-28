import {normalizeEffects,effectiveOdyssey,reconcileEquipment,ARMOR_TRAINING,useItemOnTracker,absorbEquipmentCritical,setCombinedPartHp,setCombinedPartMax} from '../characterRules.js';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';
import { normalizeInventory, swapMagazine, fillMagazine, emptyMagazine, setMagazineRounds, equipItem, unequipItem, consumeItem, inventoryAmmoTotal,saveInventoryEntry,deleteInventoryEntry } from '../inventory.js';
import { sanitizeAmmunition, sanitizeMagazine, reloadMagazine, getAmmoShot, consumeAmmo } from '../ammunition.js';
import { makeTemplate, instantiateTemplate, profileData, normalizeLibrary, emptyLibrary, mergeLibraries, readLibrary, writeLibrary, libraryFromScenes, LIBRARY_ITEM_KEY, LIBRARY_STORAGE_KEY } from '../profiles.js';
import { attributeCards, skillCards, inventoryView } from '../ui/characterView.js';
const source=readFileSync(new URL('../shared.js',import.meta.url),'utf8').replace(/^import .*;\r?$/gm,'').replace(/^export \{ OBR \};\r?$/gm,'').replace(/^export /gm,'');
const ctx=vm.createContext({normalizeMovement:(await import("../movement.js")).normalizeMovement,structuredClone,normalizeEffects,effectiveOdyssey,reconcileEquipment,setCombinedPartHp,setCombinedPartMax,ARMOR_TRAINING,normalizeInventory,sanitizeAmmunition,sanitizeMagazine,OBR:{},console});
vm.runInContext(source+'\nthis.sanitize=sanitizeTrackerData; this.canControl=canPlayerControlToken;',ctx);
const sanitize=ctx.sanitize;
import {activeImplantAbilities} from '../implantAbilities.js';
import {captureBlueprint,copyBlueprint} from '../itemPool.js';
import {applyEmp} from '../emp.js';
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
const tracker=(inventoryItems=[],odyssey={})=>sanitize({enabled:true,body:{Torso:{current:3,max:3,armor:6}},odyssey:{empVersion:2,attributes:{Strength:10},skills:{},weapons:{melee:[],ranged:[]},inventory:{version:5,items:inventoryItems,magazines:[]},...odyssey}});// empVersion 2: already on the current EMP defaults, nothing is migrated
test('Electronic flag defaults: implants are electronic unless stated, everything else is not; values are clamped and filtered',()=>{
  const t=tracker([{id:'i',name:'Eye',kind:'implant',quantity:1},{id:'a',name:'Vest',kind:'armor',quantity:1},{id:'x',name:'Cold implant',kind:'implant',quantity:1,electronic:false,empProtection:5000,offline:'weird',offlineNote:'n'.repeat(200)},{id:'p',name:'Powered',kind:'armor',quantity:1,electronic:true,empProtection:-500,offline:'burned',offlineNote:'x'},{id:'g',name:'EMP grenade',kind:'consumable',subtype:'grenade',quantity:1,empStrength:12345}]);
  const by=id=>t.odyssey.inventory.items.find(i=>i.id===id);
  assert.deepEqual([by('i').electronic,by('a').electronic,by('x').electronic,by('p').electronic],[true,false,false,true]);
  assert.deepEqual([by('i').empProtection,by('a').empProtection,by('i').hp,by('a').hp,by('g').hp,by('i').hpDamage],[-10,0,1,1,1,0]);// implants -10, others 0; every item has 1 HP
  assert.deepEqual([by('x').empProtection,by('x').offline,by('x').offlineNote.length,by('p').empProtection,by('p').offline,by('p').offlineNote,by('g').empStrength],[999,'',80,-99,'burned','x',999]);
});
test('Weapons keep their electronic flag, protection and offline state; character EMP shielding is clamped',()=>{
  const t=tracker([],{empShield:5000,weapons:{melee:[{name:'Stun baton',electronic:true,empProtection:12,offline:'offline',offlineNote:'3 rounds'}],ranged:[{id:'r',name:'Rifle',capacity:6,loaded:0,ammoIds:[]},{id:'s',name:'Smart rifle',electronic:true,offline:'nope',capacity:6,loaded:0,ammoIds:[]}]}});
  assert.equal(t.odyssey.empShield,999);assert.equal(sanitize({enabled:true,body:{},odyssey:{empShield:-500}}).odyssey.empShield,-99);assert.equal(sanitize({enabled:true,body:{}}).odyssey.empShield,0);
  const [baton]=t.odyssey.weapons.melee,[rifle,smart]=t.odyssey.weapons.ranged;
  assert.deepEqual([baton.electronic,baton.empProtection,baton.offline,baton.offlineNote],[true,12,'offline','3 rounds']);
  assert.deepEqual([rifle.electronic,rifle.empProtection,rifle.hp,rifle.hpDamage,rifle.offline],[true,10,1,0,'']);assert.deepEqual([smart.electronic,smart.offline],[true,'']);// weapons: electronic, 10 protection, 1 HP unless stated
});
test('An offline or burned module gives no bonuses, skills or abilities; armor value and implant HP stay',()=>{
  const items=state=>[{id:'imp',name:'Cyber arm',kind:'implant',quantity:1,equippedPart:'Torso',slots:['any'],criticalMax:2,bonuses:{attributes:{Strength:3}},offline:state,abilities:[{id:'a1',name:'Punch',level:1,kind:'attack',damage:7,skill:'Melee'},{id:'a2',name:'Boost',level:2,kind:'skill'}]},{id:'suit',name:'Suit',kind:'armor',quantity:1,equippedPart:'Torso',slots:['any'],armor:20,criticalMax:5,bonuses:{attributes:{Charisma:2}},offline:state}];
  const online=effectiveOdyssey(tracker(items('')).odyssey);assert.equal(online.attributes.Strength,13);assert.equal(online.attributes.Charisma,2);assert.ok(Object.values(online.skillLabels).includes('Boost'));assert.equal(activeImplantAbilities(tracker(items('')).odyssey).length,1);
  for(const state of ['offline','burned']){
    const t=tracker(items(state)),o=effectiveOdyssey(t.odyssey);
    assert.equal(o.attributes.Strength,10,state+' implant bonus off');assert.ok(!(o.attributes.Charisma>0),state+' armor bonus off');assert.ok(!Object.values(o.skillLabels).includes('Boost'),state+' granted skill off');assert.equal(activeImplantAbilities(t.odyssey).length,0,state+' attack ability off');
    const onlineBody=tracker(items('')).body.Torso;assert.ok(t.body.Torso.armor>=20,'the armor plates give armor');assert.equal(t.body.Torso.armor,onlineBody.armor,'physical armor value stays');assert.equal(t.body.Torso.max,onlineBody.max,'implant HP stays');
  }
  // a bonus effect created by an implant ability disappears with it
  const t=tracker(items('offline'),{effects:[{id:'implant-effect:imp:a2',name:'Cyber arm · Boost',sourceItemId:'imp',bonuses:{attributes:{Strength:5}}},{id:'free',name:'Stim',bonuses:{attributes:{Strength:1}}}]});
  assert.equal(effectiveOdyssey(t.odyssey).attributes.Strength,11);// only the stim
});
test('Templates keep protection and shielding but reset EMP damage',()=>{
  const t=tracker([{id:'imp',name:'Eye',kind:'implant',quantity:1,equippedPart:'Torso',slots:['any'],empProtection:10,hp:2,hpDamage:2,offline:'burned',offlineNote:'x'}],{empShield:15,weapons:{melee:[{name:'Baton',electronic:true,empProtection:5,hp:3,hpDamage:2,offline:'offline',offlineNote:'2 rounds'}],ranged:[]}});
  const template=makeTemplate('EMP test',t),data=template.data.odyssey;
  assert.deepEqual([data.inventory.items[0].offline,data.inventory.items[0].offlineNote,data.inventory.items[0].empProtection,data.inventory.items[0].electronic,data.inventory.items[0].hp,data.inventory.items[0].hpDamage],['','',10,true,2,0]);
  assert.deepEqual([data.weapons.melee[0].offline,data.weapons.melee[0].offlineNote,data.weapons.melee[0].empProtection,data.weapons.melee[0].electronic,data.weapons.melee[0].hp,data.weapons.melee[0].hpDamage],['','',5,true,3,0]);assert.equal(data.empShield,15);assert.equal(data.empVersion,2);
  assert.deepEqual([t.odyssey.inventory.items[0].offline,t.odyssey.inventory.items[0].hpDamage],['burned',2]);// the live character is untouched
});
test('The inventory shows EMP protection, durability and offline state to everyone; only the GM gets Restore/Repair and the shielding input',()=>{
  const t=tracker([{id:'imp',name:'Eye',kind:'implant',quantity:1,equippedPart:'Torso',slots:['any'],empProtection:10,hp:2,offline:'offline',offlineNote:'3 rounds'},{id:'dead',name:'Dead arm',kind:'implant',quantity:1,equippedPart:'',slots:['any'],hp:1,hpDamage:1,offline:'burned'},{id:'hurt',name:'Hurt implant',kind:'implant',quantity:1,equippedPart:'',slots:['any'],hp:3,hpDamage:1}],{empShield:7,weapons:{melee:[{id:'b',name:'Baton',electronic:true,empProtection:5,hp:1,hpDamage:1,offline:'burned'}],ranged:[]}});
  const gm=inventoryView(t,true),player=inventoryView(t,false);
  for(const html of [gm,player]){assert.match(html,/⚡ EMP 10/);assert.match(html,/Offline · 3 rounds/);assert.match(html,/Burned out/);assert.match(html,/⚡ EMP 5/);assert.match(html,/>CD 2\/2</);assert.match(html,/>CD 0\/1</);assert.match(html,/>CD 2\/3</);assert.match(html,/title="Critical durability: how many critical hits it can take"/);assert.doesNotMatch(html,/>HP \d|Durability \d/);}
  assert.equal((gm.match(/aria-label="Restore system"|>Restore system</g)||[]).length,1);// only the temporary offline one
  assert.equal((gm.match(/>Repair system</g)||[]).length,3);// burned implant, burned weapon, implant that lost HP
  assert.equal((gm.match(/data-repair="1"/g)||[]).length,3);assert.match(gm,/value="7" data-emp-shield/);
  assert.equal((player.match(/emp-restore/g)||[]).length,0);assert.doesNotMatch(player,/data-emp-shield/);
});
test('Data saved before the EMP defaults is migrated once (empVersion 2): weapons electronic with 10, implants -10, 1 HP everywhere',()=>{
  const raw=()=>({enabled:true,body:{Torso:{current:3,max:3,armor:6}},odyssey:{attributes:{Strength:10},skills:{},weapons:{melee:[{id:'k',name:'Knife',electronic:false,empProtection:0},{id:'b',name:'Baton',electronic:true,empProtection:12}],ranged:[{id:'r',name:'Rifle',capacity:6,loaded:0,ammoIds:[],electronic:false}]},inventory:{version:5,items:[{id:'a',name:'Arm',kind:'implant',quantity:1,electronic:true,empProtection:0},{id:'b',name:'Brain',kind:'implant',quantity:1,electronic:true,empProtection:5},{id:'v',name:'Vest',kind:'armor',quantity:1,electronic:false,criticalMax:3},{id:'t',name:'Tool',kind:'tool',quantity:1}],magazines:[]}}});
  const migrated=sanitize(raw()),o=migrated.odyssey,item=id=>o.inventory.items.find(i=>i.id===id);
  assert.equal(o.empVersion,2);
  assert.deepEqual(o.weapons.melee.map(w=>[w.name,w.electronic,w.empProtection,w.hp]),[['Knife',true,10,1],['Baton',true,12,1]]);// explicit 12 stays, the unset 0 becomes 10, the flag becomes on
  assert.deepEqual([o.weapons.ranged[0].electronic,o.weapons.ranged[0].empProtection],[true,10]);
  assert.deepEqual([item('a').empProtection,item('b').empProtection,item('v').electronic,item('v').empProtection,item('t').electronic,item('a').hp,item('v').hp,item('t').hp],[-10,5,false,0,false,1,1,1]);
  // Once saved, GM choices stick: nothing is migrated again.
  const saved=structuredClone(migrated);saved.odyssey.weapons.melee[0].electronic=false;saved.odyssey.weapons.melee[0].empProtection=0;saved.odyssey.inventory.items[0].empProtection=0;
  const again=sanitize(saved).odyssey;assert.deepEqual([again.weapons.melee[0].electronic,again.weapons.melee[0].empProtection,again.inventory.items.find(i=>i.id==='a').empProtection],[false,0,0]);
  // New weapons created without the fields (old pool JSON) get the defaults even on a current sheet.
  const fresh=tracker([],{weapons:{melee:[{name:'Spear'}],ranged:[]}}).odyssey.weapons.melee[0];assert.deepEqual([fresh.electronic,fresh.empProtection,fresh.hp,fresh.hpDamage],[true,10,1,0]);
});
test('Durability is clamped: damage never exceeds it, 0 is allowed, values are capped',()=>{
  const t=tracker([{id:'a',name:'A',kind:'implant',quantity:1,hp:2,hpDamage:9},{id:'b',name:'B',kind:'implant',quantity:1,hp:0,hpDamage:3},{id:'c',name:'C',kind:'implant',quantity:1,hp:5000}],{weapons:{melee:[{name:'W',hp:1,hpDamage:9},{name:'Z',hp:0,hpDamage:2}],ranged:[]}});
  const by=id=>t.odyssey.inventory.items.find(i=>i.id===id);
  assert.deepEqual([by('a').hp,by('a').hpDamage,by('b').hp,by('b').hpDamage,by('c').hp],[2,2,0,0,999]);
  assert.deepEqual(t.odyssey.weapons.melee.map(w=>[w.hp,w.hpDamage]),[[1,1],[0,0]]);
});
test('Pool definitions carry electronic, EMP protection and EMP strength, but never an offline state',()=>{
  const t=tracker([{id:'imp',name:'Eye',kind:'implant',quantity:1,equippedPart:'Torso',slots:['any'],electronic:true,empProtection:12,hp:3,hpDamage:2,offline:'burned',offlineNote:'x'},{id:'g',name:'EMP grenade',kind:'consumable',subtype:'grenade',quantity:2,blastRadius:4,empStrength:45,effectDuration:'3 rounds'}],{weapons:{melee:[{id:'b',name:'Baton',electronic:true,empProtection:8,hp:2,hpDamage:1,offline:'offline'}],ranged:[]}});
  const eye=captureBlueprint(t,'item','imp'),grenade=captureBlueprint(t,'item','g'),baton=captureBlueprint(t,'weapon-melee','b');
  assert.deepEqual([eye.values.electronic,eye.values.empProtection,eye.values.hp,eye.values.hpDamage,eye.values.offline],[true,12,3,undefined,undefined]);assert.equal(grenade.values.empStrength,45);assert.deepEqual([baton.values.electronic,baton.values.empProtection,baton.values.hp,baton.values.hpDamage,baton.values.offline],[true,8,2,undefined,undefined]);
  const target=tracker();copyBlueprint(target,eye,1,'new-eye');copyBlueprint(target,grenade,1,'new-nade');copyBlueprint(target,baton,1,'new-baton');
  const copied=target.odyssey.inventory.items.find(i=>i.id==='new-eye'),nade=target.odyssey.inventory.items.find(i=>i.id==='new-nade'),weapon=target.odyssey.weapons.melee.find(w=>w.name==='Baton');
  assert.deepEqual([copied.electronic,copied.empProtection,copied.hp,copied.hpDamage,copied.offline],[true,12,3,0,'']);assert.equal(nade.empStrength,45);assert.deepEqual([weapon.electronic,weapon.empProtection,weapon.hp],[true,8,2]);assert.ok(!weapon.offline&&!weapon.hpDamage);// a fresh copy is never offline (the field is simply absent until sanitized)
});
test('EMP crits on worn armor reduce its durability and the body part\'s combined HP; a destroyed plate gives no armor',()=>{
  const t=tracker([{id:'suit',name:'Powered suit',kind:'armor',quantity:1,equippedPart:'Torso',slots:['any'],armor:20,criticalMax:3,criticalDamage:0,electronic:true,empProtection:0}]);
  const part=t.body.Torso,before={current:part.current,max:part.max,armor:part.armor};
  const rows=applyEmp(t.odyssey,{strength:100,rand:()=>.495});// 50 vs 150: margin 100 = 3 crits -> the whole 3 durability
  assert.deepEqual([rows[0].crits,rows[0].hpLost,rows[0].outcome],[3,3,'burned']);
  reconcileEquipment(t);
  assert.equal(t.odyssey.inventory.items[0].criticalDamage,3);assert.equal(part.current,before.current-3,'combined HP follows the lost durability');assert.equal(part.max,before.max);
  assert.equal(part.armor,before.armor-20,'a destroyed armor plate stops giving armor');
});
console.log(n+' EMP data cases passed.');
