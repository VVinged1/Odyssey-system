import assert from 'node:assert/strict';
import {rollEmpCheck,electronicModules,applyEmp,restoreModule,moduleOffline,EMP_BURN_MARGIN} from '../emp.js';
let n=0;const test=(name,fn)=>{fn();n++;console.log('PASS',name);};
const seq=values=>{const queue=[...values];return ()=>{if(!queue.length)throw Error('Unexpected random draw.');return queue.shift();};};
// Rolls come in pairs: the protection d100 first, then the pulse d100. .495 -> 50, .395 -> 40, .995 -> 100, .985 -> 99, .945 -> 95, .045 -> 5, .935 -> 94, .055 -> 6
test('Protection side (d100 + protection + shielding) against the pulse (d100 + strength x ring share); a tie loses',()=>{
  let r=rollEmpCheck({protection:20,shield:10,strength:60,factor:.5,rand:seq([.495,.395])});// 80 vs 40+30
  assert.deepEqual([r.protectionTotal,r.pulseTotal,r.margin,r.outcome],[80,70,-10,'resisted']);
  r=rollEmpCheck({protection:20,shield:0,strength:60,factor:.5,rand:seq([.395,.395])});// 60 vs 70
  assert.deepEqual([r.protectionTotal,r.pulseTotal,r.margin,r.outcome],[60,70,10,'offline']);
  r=rollEmpCheck({rand:seq([.495,.495])});assert.deepEqual([r.margin,r.outcome],[0,'offline']);// 50 vs 50
  r=rollEmpCheck({strength:25,factor:.25,rand:seq([.495,.495])});assert.equal(r.pulseTotal,56);// 25 x 25% = 6.25 rounds to 6
  r=rollEmpCheck({protection:-30,rand:seq([.495,.395])});assert.deepEqual([r.protectionTotal,r.outcome],[20,'offline']);// negative protection = vulnerable
});
test('Losing by 50 or more burns the module out; criticals on the protection roll decide whatever the totals',()=>{
  assert.equal(EMP_BURN_MARGIN,50);
  assert.deepEqual(rollEmpCheck({rand:seq([.495,.995])}).outcome,'burned');// 50 vs 100: margin 50
  assert.equal(rollEmpCheck({rand:seq([.495,.985])}).outcome,'offline');// margin 49
  let r=rollEmpCheck({strength:500,rand:seq([.945,.995])});assert.deepEqual([r.outcome,r.critical],['resisted','success']);// roll 95 always resists
  r=rollEmpCheck({protection:999,rand:seq([.045,.005])});assert.deepEqual([r.outcome,r.critical],['burned','failure']);// roll 5 always burns
  assert.equal(rollEmpCheck({protection:999,rand:seq([.055,.005])}).outcome,'resisted');assert.equal(rollEmpCheck({rand:seq([.935,.995])}).critical,'');// 6 and 94 are not critical
});
const character=()=>({empShield:10,
  inventory:{items:[
    {id:'arm',name:'Cyber arm',kind:'implant',quantity:1,equippedPart:'R.Arm',electronic:true,empProtection:20,offline:''},
    {id:'eye',name:'Eye',kind:'implant',quantity:1,equippedPart:'Head',electronic:true,empProtection:0,offline:''},
    {id:'vest',name:'Plain vest',kind:'armor',quantity:1,equippedPart:'Torso',electronic:false,offline:''},
    {id:'suit',name:'Powered suit',kind:'armor',quantity:1,equippedPart:'Torso',electronic:true,empProtection:5,offline:''},
    {id:'spare',name:'Spare implant',kind:'implant',quantity:1,equippedPart:'',electronic:true,offline:''},
    {id:'gone',name:'Empty',kind:'implant',quantity:0,equippedPart:'Head',electronic:true,offline:''},
    {id:'bag',name:'Bag item',kind:'tool',quantity:1,equippedPart:'',electronic:true,offline:''}]},
  weapons:{melee:[{id:'blade',name:'Blade',electronic:false,offline:''}],ranged:[{id:'rifle',name:'Smart rifle',electronic:true,empProtection:30,offline:''},{name:'Pistol',electronic:true,offline:''}]}});
test('Only worn electronic armor/shields/implants and electronic weapons are modules',()=>{
  const modules=electronicModules(character());
  assert.deepEqual(modules.map(m=>[m.type,m.name,m.protection]),[['item','Cyber arm',20],['item','Eye',0],['item','Powered suit',5],['weapon-ranged','Smart rifle',30],['weapon-ranged','Pistol',0]]);
});
test('applyEmp rolls every module with the character shielding and writes the worst result, never lowering it',()=>{
  const o=character();
  // arm: 50+20+10=80 vs 40+0 -> resisted | eye: 40+0+10=50 vs 50 -> offline | suit: 20+5+10=35 vs 100 (margin 65) -> burned | rifle: resisted (critical 95) | pistol: 5 -> burned
  const rows=applyEmp(o,{strength:0,factor:1,duration:'3 rounds',rand:seq([.495,.395, .395,.495, .195,.995, .945,.995, .045,.005])});
  assert.deepEqual(rows.map(r=>[r.name,r.outcome]),[['Cyber arm','resisted'],['Eye','offline'],['Powered suit','burned'],['Smart rifle','resisted'],['Pistol','burned']]);
  const by=id=>o.inventory.items.find(i=>i.id===id);
  assert.deepEqual([by('arm').offline,by('eye').offline,by('eye').offlineNote,by('suit').offline,by('suit').offlineNote],['','offline','3 rounds','burned','']);
  assert.deepEqual([o.weapons.ranged[0].offline,o.weapons.ranged[1].offline],['','burned']);assert.equal(by('vest').offline,'');assert.equal(by('spare').offline,'');
  assert.deepEqual(rows.map(r=>r.shield),[10,10,10,10,10]);assert.equal(rows[1].before,'');assert.equal(rows[1].after,'offline');
  // A second pulse: the burned suit stays burned even if it now resists; the offline eye burns when it loses by a lot; resisted modules stay online.
  const again=applyEmp(o,{strength:0,rand:seq([.995,.005, .195,.995, .995,.005, .995,.005, .995,.005])});
  assert.deepEqual([by('suit').offline,by('eye').offline,by('eye').offlineNote],['burned','burned','']);assert.equal(again[2].before,'burned');
  const none=applyEmp({inventory:{items:[]},weapons:{melee:[],ranged:[]}},{strength:50,rand:seq([])});assert.deepEqual(none,[]);
});
test('Offline modules can be restored by item id or weapon id/index; unknown modules are refused',()=>{
  const o=character();o.inventory.items[0].offline='burned';o.inventory.items[0].offlineNote='x';o.weapons.ranged[1].offline='offline';
  restoreModule(o,'item','arm');assert.deepEqual([o.inventory.items[0].offline,o.inventory.items[0].offlineNote],['','']);
  restoreModule(o,'weapon-ranged','1');assert.equal(o.weapons.ranged[1].offline,'');// weapon without an id is addressed by its index
  assert.throws(()=>restoreModule(o,'item','nope'),/no longer exists/);assert.throws(()=>restoreModule(o,'weapon-melee','9'),/no longer exists/);
  assert.equal(moduleOffline({offline:'offline'}),true);assert.equal(moduleOffline({offline:'burned'}),true);assert.equal(moduleOffline({offline:''}),false);assert.equal(moduleOffline(undefined),false);
});
console.log(n+' EMP cases passed.');
