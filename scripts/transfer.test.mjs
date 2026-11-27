import assert from 'node:assert/strict';
import {transferEntry,orderRecipients} from '../transfer.js';
import {normalizeInventory} from '../inventory.js';
const make=()=>({odyssey:{vehicle:undefined,skillLabels:{},ammunition:[],weapons:{melee:[],ranged:[]},inventory:normalizeInventory({items:[],magazines:[]})}});
const pistolSetup=()=>{
  const a=make(),b=make();
  a.odyssey.ammunition.push({id:'9mm',name:'9mm',damage:3,penetration:1,quantity:30,description:''});
  a.odyssey.inventory.magazines.push({id:'m1',name:'Pistol mag',capacity:10,loaded:7,loadedAmmoId:'9mm',description:''});
  a.odyssey.weapons.ranged.push({id:'w1',name:'Pistol',accuracy:0,damage:5,weaponCategory:'pistol',acceptsMagazines:true,acceptedMagazineIds:['m1'],capacity:10,ammoIds:['9mm'],loaded:7,loadedAmmoId:'9mm',magazineId:'m1'});
  return [a,b];
};
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
test('Pistol moves with its loaded magazine; ammo type is recreated on the receiver',()=>{
  const [a,b]=pistolSetup();transferEntry(a,b,'weapon-ranged','w1');
  assert.equal(a.odyssey.weapons.ranged.length,0);assert.equal(a.odyssey.inventory.magazines.length,0);
  const w=b.odyssey.weapons.ranged[0],m=b.odyssey.inventory.magazines[0];
  assert.equal(w.name,'Pistol');assert.equal(w.magazineId,m.id);assert.equal(m.loaded,7);assert.equal(w.loaded,7);
  assert.equal(b.odyssey.ammunition.length,1);assert.equal(b.odyssey.ammunition[0].quantity,0);assert.equal(m.loadedAmmoId,b.odyssey.ammunition[0].id);
  assert.equal(a.odyssey.ammunition[0].quantity,30);assert.deepEqual(w.acceptedMagazineIds,[m.id]);
});
test('Weapon name clash on receiver gets a suffix instead of failing',()=>{
  const [a,b]=pistolSetup();b.odyssey.weapons.melee.push({id:'x',name:'Pistol',accuracy:0,damage:1});
  transferEntry(a,b,'weapon-ranged','w1');assert.deepEqual(b.odyssey.weapons.ranged.map(w=>w.name),['Pistol (2)']);
});
test('Stack split: partial transfer keeps remainder, merges into receiver stack',()=>{
  const a=make(),b=make();const item={id:'i1',name:'Bandage',kind:'item',quantity:5};
  a.odyssey.inventory=normalizeInventory({items:[item]});b.odyssey.inventory=normalizeInventory({items:[{...item,id:'other',quantity:2}]});
  transferEntry(a,b,'item','i1',3);
  assert.equal(a.odyssey.inventory.items[0].quantity,2);assert.equal(b.odyssey.inventory.items.length,1);assert.equal(b.odyssey.inventory.items[0].quantity,5);
  transferEntry(a,b,'item',a.odyssey.inventory.items[0].id,2);assert.equal(a.odyssey.inventory.items.length,0);assert.equal(b.odyssey.inventory.items[0].quantity,7);
});
test('Equipped items, oversize quantities and missing entries are rejected without changes',()=>{
  const a=make(),b=make();a.odyssey.inventory=normalizeInventory({items:[{id:'v',name:'Vest',kind:'armor',quantity:1,equippedPart:'Torso',slots:['Torso']},{id:'t',name:'Tool',kind:'tool',quantity:2}]});
  assert.throws(()=>transferEntry(a,b,'item','v'),/Unequip/);assert.throws(()=>transferEntry(a,b,'item','t',3),/Not enough/);
  assert.throws(()=>transferEntry(a,b,'item','nope'),/no longer exists/);assert.throws(()=>transferEntry(a,a,'item','t'),/different/);
  assert.equal(a.odyssey.inventory.items.find(i=>i.id==='t').quantity,2);assert.equal(b.odyssey.inventory.items.length,0);
});
test('Ammo moves by quantity; magazines refuse while mounted',()=>{
  const [a,b]=pistolSetup();transferEntry(a,b,'ammo','9mm',12);
  assert.equal(a.odyssey.ammunition[0].quantity,18);assert.equal(b.odyssey.ammunition[0].quantity,12);assert.throws(()=>transferEntry(a,b,'ammo','9mm',99),/Not enough/);
  assert.throws(()=>transferEntry(a,b,'magazine','m1'),/Detach/);
});
test('Loose magazine moves with rounds; built-in weapon maps its ammo',()=>{
  const [a,b]=pistolSetup();a.odyssey.weapons.ranged[0].magazineId='';a.odyssey.weapons.ranged[0].loaded=0;a.odyssey.weapons.ranged[0].loadedAmmoId='';
  transferEntry(a,b,'magazine','m1');assert.equal(b.odyssey.inventory.magazines[0].loaded,7);assert.deepEqual(a.odyssey.weapons.ranged[0].acceptedMagazineIds,[]);
  const c=make(),d=make();c.odyssey.ammunition.push({id:'s',name:'Shells',damage:4,penetration:0,quantity:5,description:''});
  c.odyssey.weapons.ranged.push({id:'sg',name:'Shotgun',accuracy:0,damage:6,acceptsMagazines:false,acceptedMagazineIds:[],capacity:4,ammoIds:['s'],loaded:3,loadedAmmoId:'s',magazineId:''});
  transferEntry(c,d,'weapon-ranged','sg');const w=d.odyssey.weapons.ranged[0];assert.equal(w.loaded,3);assert.equal(w.loadedAmmoId,d.odyssey.ammunition[0].id);assert.deepEqual(w.ammoIds,[w.loadedAmmoId]);
});
test('Implant keeps its abilities, bonuses and flags; equipped copy is refused',()=>{
  const a=make(),b=make();const implant={id:'imp',name:'Cyber arm',kind:'implant',quantity:1,slots:['Arm'],criticalMax:3,playerRemovable:true,bonuses:{attributes:{Strength:2}},abilities:[{id:'ab1',name:'Punch',level:2,description:'Hits hard',kind:'attack',damage:7,accuracy:1,skill:'Melee'},{id:'ab2',name:'Boost',level:1,description:'',kind:'bonus',bonuses:{attributes:{Agility:1}}}]};
  a.odyssey.inventory=normalizeInventory({items:[{...implant,equippedPart:'Arm'}]});assert.throws(()=>transferEntry(a,b,'item','imp'),/Unequip/);
  a.odyssey.inventory.items[0].equippedPart='';transferEntry(a,b,'item','imp');
  const got=b.odyssey.inventory.items[0];assert.equal(a.odyssey.inventory.items.length,0);
  assert.deepEqual(got.abilities.map(x=>[x.name,x.kind,x.damage,x.skill]),[['Punch','attack',7,'Melee'],['Boost','bonus',0,'']]);
  assert.equal(got.bonuses.attributes.Strength,2);assert.equal(got.playerRemovable,true);assert.equal(got.equippedPart,'');
});
test('Recipients are ordered nearest first and stay stable for equal distances',()=>{
  const at=(id,x,y)=>({id,position:{x,y}}),me=at('me',0,0);
  assert.deepEqual(orderRecipients(me,[at('far',500,0),at('near',50,50),at('tie1',100,0),at('tie2',0,100)]).map(t=>t.id),['near','tie1','tie2','far']);
  assert.deepEqual(orderRecipients(me,[]),[]);assert.deepEqual(orderRecipients(me,[{id:'nopos'},at('a',10,0)]).map(t=>t.id),['nopos','a']);
});
console.log(n+' transfer cases passed.');
