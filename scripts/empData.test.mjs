import {normalizeEffects,effectiveOdyssey,reconcileEquipment,ARMOR_TRAINING,useItemOnTracker,absorbEquipmentCritical,setCombinedPartHp,setCombinedPartMax} from '../characterRules.js';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';
import { normalizeInventory, swapMagazine, fillMagazine, emptyMagazine, setMagazineRounds, equipItem, unequipItem, consumeItem, inventoryAmmoTotal,saveInventoryEntry,deleteInventoryEntry } from '../inventory.js';
import { sanitizeAmmunition, sanitizeMagazine, reloadMagazine, getAmmoShot, consumeAmmo } from '../ammunition.js';
import { makeTemplate, instantiateTemplate, profileData, normalizeLibrary, emptyLibrary, mergeLibraries, readLibrary, writeLibrary, libraryFromScenes, LIBRARY_ITEM_KEY, LIBRARY_STORAGE_KEY } from '../profiles.js';
import { attributeCards, skillCards, inventoryView } from '../ui/characterView.js';
const source=readFileSync(new URL('../shared.js',import.meta.url),'utf8').replace(/^import .*;\r?$/gm,'').replace(/^export \{ OBR \};\r?$/gm,'').replace(/^export /gm,'');
const ctx=vm.createContext({structuredClone,normalizeEffects,effectiveOdyssey,reconcileEquipment,setCombinedPartHp,setCombinedPartMax,ARMOR_TRAINING,normalizeInventory,sanitizeAmmunition,sanitizeMagazine,OBR:{},console});
vm.runInContext(source+'\nthis.sanitize=sanitizeTrackerData; this.canControl=canPlayerControlToken;',ctx);
const sanitize=ctx.sanitize;
import {activeImplantAbilities} from '../implantAbilities.js';
import {captureBlueprint,copyBlueprint} from '../itemPool.js';
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
const tracker=(inventoryItems=[],odyssey={})=>sanitize({enabled:true,body:{Torso:{current:3,max:3,armor:6}},odyssey:{attributes:{Strength:10},skills:{},weapons:{melee:[],ranged:[]},inventory:{version:5,items:inventoryItems,magazines:[]},...odyssey}});
test('Electronic flag defaults: implants are electronic unless stated, everything else is not; values are clamped and filtered',()=>{
  const t=tracker([{id:'i',name:'Eye',kind:'implant',quantity:1},{id:'a',name:'Vest',kind:'armor',quantity:1},{id:'x',name:'Cold implant',kind:'implant',quantity:1,electronic:false,empProtection:5000,offline:'weird',offlineNote:'n'.repeat(200)},{id:'p',name:'Powered',kind:'armor',quantity:1,electronic:true,empProtection:-500,offline:'burned',offlineNote:'x'},{id:'g',name:'EMP grenade',kind:'consumable',subtype:'grenade',quantity:1,empStrength:12345}]);
  const by=id=>t.odyssey.inventory.items.find(i=>i.id===id);
  assert.deepEqual([by('i').electronic,by('a').electronic,by('x').electronic,by('p').electronic],[true,false,false,true]);
  assert.deepEqual([by('x').empProtection,by('x').offline,by('x').offlineNote.length,by('p').empProtection,by('p').offline,by('p').offlineNote,by('g').empStrength],[999,'',80,-99,'burned','x',999]);
});
test('Weapons keep their electronic flag, protection and offline state; character EMP shielding is clamped',()=>{
  const t=tracker([],{empShield:5000,weapons:{melee:[{name:'Stun baton',electronic:true,empProtection:12,offline:'offline',offlineNote:'3 rounds'}],ranged:[{id:'r',name:'Rifle',capacity:6,loaded:0,ammoIds:[]},{id:'s',name:'Smart rifle',electronic:true,offline:'nope',capacity:6,loaded:0,ammoIds:[]}]}});
  assert.equal(t.odyssey.empShield,999);assert.equal(sanitize({enabled:true,body:{},odyssey:{empShield:-500}}).odyssey.empShield,-99);assert.equal(sanitize({enabled:true,body:{}}).odyssey.empShield,0);
  const [baton]=t.odyssey.weapons.melee,[rifle,smart]=t.odyssey.weapons.ranged;
  assert.deepEqual([baton.electronic,baton.empProtection,baton.offline,baton.offlineNote],[true,12,'offline','3 rounds']);
  assert.deepEqual([rifle.electronic,rifle.empProtection,rifle.offline],[false,0,'']);assert.deepEqual([smart.electronic,smart.offline],[true,'']);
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
  const t=tracker([{id:'imp',name:'Eye',kind:'implant',quantity:1,equippedPart:'Torso',slots:['any'],empProtection:10,offline:'burned',offlineNote:'x'}],{empShield:15,weapons:{melee:[{name:'Baton',electronic:true,empProtection:5,offline:'offline',offlineNote:'2 rounds'}],ranged:[]}});
  const template=makeTemplate('EMP test',t),data=template.data.odyssey;
  assert.deepEqual([data.inventory.items[0].offline,data.inventory.items[0].offlineNote,data.inventory.items[0].empProtection,data.inventory.items[0].electronic],['','',10,true]);
  assert.deepEqual([data.weapons.melee[0].offline,data.weapons.melee[0].offlineNote,data.weapons.melee[0].empProtection,data.weapons.melee[0].electronic],['','',5,true]);assert.equal(data.empShield,15);
  assert.equal(t.odyssey.inventory.items[0].offline,'burned');// the live character is untouched
});
test('The inventory shows EMP protection and offline state to everyone, but only the GM gets the restore button and the shielding input',()=>{
  const t=tracker([{id:'imp',name:'Eye',kind:'implant',quantity:1,equippedPart:'Torso',slots:['any'],empProtection:10,offline:'offline',offlineNote:'3 rounds'},{id:'dead',name:'Dead arm',kind:'implant',quantity:1,equippedPart:'',slots:['any'],offline:'burned'}],{empShield:7,weapons:{melee:[{id:'b',name:'Baton',electronic:true,empProtection:5,offline:'burned'}],ranged:[]}});
  const gm=inventoryView(t,true),player=inventoryView(t,false);
  for(const html of [gm,player]){assert.match(html,/⚡ EMP 10/);assert.match(html,/Offline · 3 rounds/);assert.match(html,/Burned out/);assert.match(html,/⚡ EMP 5/);}
  assert.equal((gm.match(/data-od-action="emp-restore"/g)||[]).length,3);assert.match(gm,/Restore system/);assert.match(gm,/Repair system/);assert.match(gm,/data-emp-shield[^>]*>/);assert.match(gm,/value="7" data-emp-shield/);
  assert.equal((player.match(/emp-restore/g)||[]).length,0);assert.doesNotMatch(player,/data-emp-shield/);
});
test('Pool definitions carry electronic, EMP protection and EMP strength, but never an offline state',()=>{
  const t=tracker([{id:'imp',name:'Eye',kind:'implant',quantity:1,equippedPart:'Torso',slots:['any'],electronic:true,empProtection:12,offline:'burned',offlineNote:'x'},{id:'g',name:'EMP grenade',kind:'consumable',subtype:'grenade',quantity:2,blastRadius:4,empStrength:45,effectDuration:'3 rounds'}],{weapons:{melee:[{id:'b',name:'Baton',electronic:true,empProtection:8,offline:'offline'}],ranged:[]}});
  const eye=captureBlueprint(t,'item','imp'),grenade=captureBlueprint(t,'item','g'),baton=captureBlueprint(t,'weapon-melee','b');
  assert.deepEqual([eye.values.electronic,eye.values.empProtection,eye.values.offline],[true,12,undefined]);assert.equal(grenade.values.empStrength,45);assert.deepEqual([baton.values.electronic,baton.values.empProtection,baton.values.offline],[true,8,undefined]);
  const target=tracker();copyBlueprint(target,eye,1,'new-eye');copyBlueprint(target,grenade,1,'new-nade');copyBlueprint(target,baton,1,'new-baton');
  const copied=target.odyssey.inventory.items.find(i=>i.id==='new-eye'),nade=target.odyssey.inventory.items.find(i=>i.id==='new-nade'),weapon=target.odyssey.weapons.melee.find(w=>w.name==='Baton');
  assert.deepEqual([copied.electronic,copied.empProtection,copied.offline],[true,12,'']);assert.equal(nade.empStrength,45);assert.deepEqual([weapon.electronic,weapon.empProtection],[true,8]);assert.ok(!weapon.offline);// a fresh copy is never offline (the field is simply absent until sanitized)
});
console.log(n+' EMP data cases passed.');
