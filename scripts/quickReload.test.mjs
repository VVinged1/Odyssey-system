import assert from 'node:assert/strict';
import {quickReloadWeapon,quickReloadMagazine} from '../quickReload.js';
const make=()=>({ammunition:[{id:'a',name:'9mm',damage:3,penetration:0,quantity:20},{id:'b',name:'AP',damage:4,penetration:2,quantity:5}],
  inventory:{magazines:[{id:'m1',name:'Mag 1',capacity:10,loaded:4,loadedAmmoId:'a'},{id:'m2',name:'Mag 2',capacity:10,loaded:9,loadedAmmoId:'a'},{id:'m3',name:'Mag 3',capacity:10,loaded:0,loadedAmmoId:''}]},
  weapons:{melee:[],ranged:[{id:'w',name:'Pistol',acceptsMagazines:true,capacity:10,ammoIds:['a','b'],magazineId:'m1',loaded:4,loadedAmmoId:'a'}]}});
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
test('Fuller spare magazine is swapped in; the old one keeps its rounds',()=>{const o=make();const text=quickReloadWeapon(o,0);const w=o.weapons.ranged[0];
  assert.equal(w.magazineId,'m2');assert.equal(w.loaded,10);assert.equal(o.inventory.magazines.find(m=>m.id==='m1').loaded,4);assert.match(text,/Swapped in Mag 2/);assert.match(text,/9 → 10/);assert.equal(o.ammunition[0].quantity,19);assert.equal(o.inventory.magazines.find(m=>m.id==='m2').loaded,10);});
test('No better spare: the mounted magazine is topped up from the reserve',()=>{const o=make();o.inventory.magazines=o.inventory.magazines.filter(m=>m.id==='m1');quickReloadWeapon(o,0);
  assert.equal(o.weapons.ranged[0].loaded,10);assert.equal(o.ammunition[0].quantity,14);assert.equal(o.inventory.magazines[0].loaded,10);});
test('Empty magazine takes the first ammo in stock; refill never mixes types',()=>{const o=make();o.inventory.magazines=[o.inventory.magazines[2]];Object.assign(o.weapons.ranged[0],{magazineId:'m3',loaded:0,loadedAmmoId:''});o.ammunition[0].quantity=0;
  quickReloadWeapon(o,0);assert.equal(o.weapons.ranged[0].loadedAmmoId,'b');assert.equal(o.weapons.ranged[0].loaded,5);assert.equal(o.ammunition[1].quantity,0);});
test('Full weapon, empty reserve and no magazine give clear errors',()=>{let o=make();o.inventory.magazines=[o.inventory.magazines[0]];Object.assign(o.weapons.ranged[0],{loaded:10});assert.throws(()=>quickReloadWeapon(o,0),/already full/);
  o=make();o.inventory.magazines=[o.inventory.magazines[0]];o.ammunition.forEach(a=>a.quantity=0);assert.throws(()=>quickReloadWeapon(o,0),/No compatible ammunition/);
  o=make();Object.assign(o.weapons.ranged[0],{magazineId:'',loaded:0,loadedAmmoId:''});o.inventory.magazines=[o.inventory.magazines[2]];assert.throws(()=>quickReloadWeapon(o,0),/No loaded magazine/);});
test('Built-in magazine reloads from the reserve and returns other ammo types',()=>{const o=make();Object.assign(o.weapons.ranged[0],{acceptsMagazines:false,magazineId:'',loaded:3,loadedAmmoId:'a'});quickReloadWeapon(o,0);
  assert.equal(o.weapons.ranged[0].loaded,10);assert.equal(o.ammunition[0].quantity,13);});
test('Detached magazine is filled; a mounted one refills the weapon without swapping',()=>{let o=make();quickReloadMagazine(o,'m1');assert.equal(o.weapons.ranged[0].magazineId,'m1');assert.equal(o.weapons.ranged[0].loaded,10);
  o=make();const text=quickReloadMagazine(o,'m2');assert.equal(o.inventory.magazines.find(m=>m.id==='m2').loaded,10);assert.equal(o.ammunition[0].quantity,19);assert.match(text,/filled/);
  o=make();assert.throws(()=>quickReloadMagazine(o,'m2')&&quickReloadMagazine(o,'m2'),/already full/);});
console.log(n+' quick reload cases passed.');
