import {normalizeRangeReduction,RANGE_BANDS} from './rangeRules.js';
// Derived character values. Base attributes/skills are never overwritten by effects.
export const ARMOR_TRAINING = {light_armor:'Light Armor',medium_armor:'Medium Armor',heavy_armor:'Heavy Armor',superheavy_armor:'Superheavy Armor'};
export const ATTRIBUTES = ['Strength','Agility','Reaction','Endurance','Perception','Intelligence','Charisma','Willpower','Magic'];
const n = v => Math.max(-999,Math.min(999,Math.trunc(Number(v)||0)));
export function normalizeBonuses(raw) {
  const clean=(rows,attributes=false)=>Object.fromEntries(Object.entries(rows||{}).filter(([k,v])=>k.length<=80&&!['__proto__','constructor','prototype'].includes(k)&&(!attributes||ATTRIBUTES.includes(k))&&n(v)).slice(0,80).map(([k,v])=>[k,n(v)]));
  const rangeReduction=normalizeRangeReduction(raw?.rangeReduction);
  const skillCategories=Object.fromEntries(Object.keys(clean(raw?.skills)).filter(k=>['combat','applied'].includes(raw?.skillCategories?.[k])).map(k=>[k,raw.skillCategories[k]]));
  const accuracy=Math.max(-999,Math.min(999,Math.trunc(Number(raw?.accuracy)||0))),movement=Math.max(-99,Math.min(99,Math.round((Number(raw?.movement)||0)*2)/2));
  return {attributes:clean(raw?.attributes,true),skills:clean(raw?.skills),...(accuracy?{accuracy}:{}),...(movement?{movement}:{}),...(Object.keys(skillCategories).length?{skillCategories}:{}),...(Object.keys(rangeReduction).length?{rangeReduction}:{})};
}
export function normalizeEffects(raw) {
  const seen=new Set();return (Array.isArray(raw)?raw:[]).slice(0,100).filter(e=>e&&typeof e.id==='string'&&!seen.has(e.id)&&seen.add(e.id)).map(e=>({id:e.id.slice(0,120),name:String(e.name||'Effect').slice(0,120),bonuses:normalizeBonuses(e.bonuses),...(e.duration?{duration:String(e.duration).slice(0,80)}:{}),...(e.sourceItemId?{sourceItemId:String(e.sourceItemId).slice(0,120)}:{})}));
}
export function equipmentFits(item,partName,part) {
  const slots=Array.isArray(item.slots)?item.slots:[item.slot||'any'];
  return slots.includes('any')||slots.includes(partName)||slots.includes(part?.slot);
}
export function itemActive(item) { return item.quantity>0 && (item.kind==='implant' || !item.criticalMax || item.criticalDamage<item.criticalMax); }
export function armorSummary(o) {
  const total=(o.inventory?.items||[]).filter(i=>['armor','shield'].includes(i.kind)&&i.equippedPart&&itemActive(i)).reduce((sum,i)=>sum+i.armor,0);
  const key=total<=0?null:total<=70?'light_armor':total<=140?'medium_armor':total<=260?'heavy_armor':'superheavy_armor';
  // SOURCE boundaries: 1–70, 71–140, 141–260, 261+. Trained removes penalties per requested rule.
  return {total,key,name:key?ARMOR_TRAINING[key]:'No armor'};
}
// Worn, working equipment (an exoskeleton implant, for example) that cancels every armor penalty. An EMP-offline or destroyed module does not.
export const armorReliefActive=o=>(o?.inventory?.items||[]).some(i=>i.armorRelief&&i.quantity>0&&itemActive(i)&&!i.offline&&['armor','shield','implant'].includes(i.kind)&&i.equippedPart);
export function effectiveOdyssey(base) {
  const o=structuredClone(base),rows=[],canonical=new Map(),available=new Set(),direct=new Set();
  o.baseAttributes=structuredClone(base.attributes);o.baseSkills={};o.grantedSkills={};o.skillAliases={};
  const nameKey=value=>String(value||'').trim().toLocaleLowerCase();
  const register=(key,label,level,category,source='',isAvailable=false)=>{
    const name=nameKey(label),existing=canonical.get(name);if(existing){o.skillAliases[key]=existing;return existing;}
    canonical.set(name,key);o.skills[key]=level;o.baseSkills[key]=level;o.skillLabels[key]=label;o.skillCategories[key]=category;
    if(source)o.grantedSkills[key]=source;if(isAvailable)available.add(key);return key;
  };
  o.skills={};
  // Directly learned skills own the name, category, level and description.
  for(const [key,value]of Object.entries(base.skills||{})){const k=register(key,base.skillLabels[key]||key,value,base.skillCategories[key]);if(k===key){available.add(k);direct.add(k);}}
  for(const i of o.inventory?.items||[]) {
    if(!itemActive(i)||i.offline)continue; // an EMP-offline module gives no bonuses or abilities
    if(i.kind==='resource'||(['armor','shield','implant'].includes(i.kind)&&i.equippedPart))rows.push({id:i.id,name:i.name,bonuses:['resource','implant'].includes(i.kind)?{...i.bonuses,rangeReduction:{}}:i.bonuses,passive:true,implant:i.kind==='implant'});
    if(i.kind==='implant'&&i.equippedPart)for(const a of i.abilities||[]) {
      if(a.kind&&a.kind!=='skill')continue;
      const key=register('implant:'+i.id+':'+a.id,a.name,a.level,'abilities',i.name,true);
      if(!direct.has(key)){o.skillDescriptions??={};o.skillDescriptions[key]??=a.description||'';o.skillPerks[key]??=[];}
    }
  }
  rows.push(...(base.effects||[]).filter(e=>!e.sourceItemId||(o.inventory?.items||[]).some(i=>i.id===e.sourceItemId&&i.equippedPart&&itemActive(i)&&!i.offline)).map(e=>({...e,implant:!!e.sourceItemId})));
  // Register implant skills before resources, independent of inventory order.
  for(const row of [...rows].sort((a,b)=>Number(b.implant)-Number(a.implant)))for(const [key]of Object.entries(row.bonuses?.skills||{})){
    const label=base.skillLabels[key]||key,k=canonical.get(nameKey(label))||register(key,label,0,row.bonuses?.skillCategories?.[key]||'applied',row.name);
    o.skillAliases[key]=k;if(row.implant)available.add(k);
    if(!direct.has(k)){o.skillStrengthBonuses[k]??=false;o.skillPerks[k]??=[];}
  }
  const skillMods={};
  for(const row of rows){const skills={};for(const [key,value]of Object.entries(row.bonuses?.skills||{})){
    const k=o.skillAliases[key]||canonical.get(nameKey(base.skillLabels[key]||key))||key;
    skills[k]=(skills[k]||0)+value;if(available.has(k))skillMods[k]=(skillMods[k]||0)+value;
  }row.bonuses={...row.bonuses,skills};}
  o.availableSkills=[...available];
  for(const [k,v]of Object.entries(skillMods))o.skills[k]=Math.max(0,Math.min(Object.hasOwn(ARMOR_TRAINING,k)?1:10,o.skills[k]+v));
  const armor=armorSummary(o),relief=armorReliefActive(o),trained=!armor.key||(o.skills[armor.key]||0)>=1;
  o.armorRelief=relief;
  if(!trained&&!relief) {
    const penalties=armor.key==='light_armor'?{Agility:-1,Endurance:-1}:armor.key==='medium_armor'?{Agility:-2,Endurance:-2,Strength:-2}:{Agility:-4,Endurance:-5,Strength:-4};
    rows.push({id:'armor-penalty',name:`${armor.name} · untrained (${armor.total})`,bonuses:{attributes:penalties,skills:{}},passive:true});
  }
  if(trained&&!relief&&armor.key&&armor.key!=='light_armor') {
    // Penalties that remain even with the training: movement (-3 m medium and heavy, -6 m superheavy) and the Parry skill (-1 medium over 70, -3 heavy and above).
    const heavy=armor.key!=='medium_armor',movement=armor.key==='superheavy_armor'?-6:-3,parry=heavy?3:(armor.total>70?1:0);
    const skills=parry&&available.has('Parry')&&Object.hasOwn(o.skills,'Parry')?{Parry:-Math.min(parry,o.skills.Parry)}:{};
    for(const [k,v] of Object.entries(skills)){o.skills[k]+=v;skillMods[k]=(skillMods[k]||0)+v;}
    rows.push({id:'armor-training',name:`${armor.name} · trained (${armor.total}) · `+(heavy?'stealth auto-fails; standing up costs movement and an action':'stealth bonus -30'),bonuses:{attributes:{},skills,movement},passive:true});
  }
  o.modifiers={attributes:{},skills:skillMods,accuracy:0,movement:0};
  for(const row of rows)for(const [k,v] of Object.entries(row.bonuses?.attributes||{}))o.modifiers.attributes[k]=(o.modifiers.attributes[k]||0)+v;
  o.modifiers.movement=rows.reduce((sum,row)=>sum+(Number(row.bonuses?.movement)||0),0); // metres per turn
  o.modifiers.accuracy=rows.reduce((sum,row)=>sum+(Number(row.bonuses?.accuracy)||0),0); // flat modifier to every attack roll (e.g. smoke)
  for(const k of ATTRIBUTES)o.attributes[k]=Math.max(0,(base.attributes[k]||0)+(o.modifiers.attributes[k]||0));
  o.rangeReduction=Object.fromEntries(RANGE_BANDS.map(([key])=>[key,rows.reduce((sum,row)=>sum+(normalizeRangeReduction(row.bonuses?.rangeReduction)[key]||0),0)]));
  o.effectRows=rows.filter(r=>Object.keys(r.bonuses?.attributes||{}).length||Number(r.bonuses?.accuracy)||Number(r.bonuses?.movement)||Object.keys(r.bonuses?.skills||{}).length||Object.keys(r.bonuses?.rangeReduction||{}).length);o.armorSummary={...armor,trained};return o;
}
export function reconcileEquipment(tracker) {
  const inv=tracker.odyssey.inventory;if(!inv)return;
  inv.baseArmor??={}; inv.baseMax??={};
  for(const [partName,part] of Object.entries(tracker.body)) {
    const equipped=inv.items.filter(i=>['armor','shield','implant'].includes(i.kind)&&i.equippedPart===partName);
    const implantHp=equipped.filter(i=>i.kind==='implant'&&itemActive(i)).reduce((sum,i)=>sum+(Number(i.criticalMax)||0),0);
    const armor=equipped.filter(i=>['armor','shield'].includes(i.kind)&&i.quantity>0);
    const pool={max:armor.reduce((sum,i)=>sum+(Number(i.criticalMax)||0),0),remaining:armor.reduce((sum,i)=>sum+Math.max(0,(Number(i.criticalMax)||0)-(Number(i.criticalDamage)||0)),0)};
    inv.armorHp??={};const previous=inv.armorHp[partName]?.remaining||0;
    const hpBonus=implantHp+pool.max;
    if(hpBonus&&!Object.hasOwn(inv.baseMax,partName))inv.baseMax[partName]=part.max;
    if(Object.hasOwn(inv.baseMax,partName)) {
      part.max=Math.min(999,inv.baseMax[partName]+hpBonus);part.current=Math.max(0,Math.min(part.current+pool.remaining-previous,part.max));
      if(!hpBonus)delete inv.baseMax[partName];
    }
    if(pool.max)inv.armorHp[partName]=pool;else delete inv.armorHp[partName];
    if(!equipped.length) {
      if(Object.hasOwn(inv.baseArmor,partName)){part.armor=inv.baseArmor[partName];delete inv.baseArmor[partName];}
      continue;
    }
    if(!Object.hasOwn(inv.baseArmor,partName)) {
      // V2 token migration: old equipment replaced armor and recorded its baseline.
      const legacy=equipped.find(i=>i.legacyEquipment);inv.baseArmor[partName]=legacy?legacy.previousArmor:part.armor;
    }
    part.armor=inv.baseArmor[partName]+equipped.filter(itemActive).reduce((sum,i)=>sum+i.armor,0);
    for(const i of equipped)i.legacyEquipment=false;
  }
}
// Critical damage is absorbed by equipped durability before reaching body HP.
// Minor/serious promotion still follows V1 rules. Special protection runs first.
export function absorbEquipmentCritical(tracker,partName,critical) {
  let remaining=Math.max(0,Number(critical)||0),absorbed=0;
  const items=tracker.odyssey.inventory?.items||[];
  for(const i of items.filter(i=>['armor','shield'].includes(i.kind)&&i.equippedPart===partName&&i.criticalMax>0&&itemActive(i)).sort((a,b)=>(a.kind==='implant')-(b.kind==='implant'))) {
    const amount=Math.min(remaining,i.criticalMax-i.criticalDamage);i.criticalDamage+=amount;remaining-=amount;absorbed+=amount;if(!remaining)break;
  }
  reconcileEquipment(tracker);return {remaining,absorbed};
}
export function armorHealth(tracker,partName) {
  const gear=tracker.odyssey.inventory.items.filter(i=>['armor','shield'].includes(i.kind)&&i.equippedPart===partName&&i.quantity>0);
  return {max:gear.reduce((sum,i)=>sum+i.criticalMax,0),remaining:gear.reduce((sum,i)=>sum+i.criticalMax-i.criticalDamage,0)};
}
export function partWounds(tracker,partName){
  const part=tracker.body?.[partName];if(!part)return {minor:0,serious:0,critical:0};
  const pool=armorHealth(tracker,partName),bodyMax=Math.max(0,part.max-pool.max),bodyCurrent=Math.max(0,part.current-pool.remaining);
  return {minor:Math.max(0,part.minor||0),serious:Math.max(0,part.serious||0),critical:Math.max(0,bodyMax-bodyCurrent)};
}
export function restorePartWound(tracker,partName,kind){
  const part=tracker.body?.[partName];if(!part)throw Error('Body part no longer exists.');
  if(!['minor','serious','critical'].includes(kind))throw Error('Unknown wound type.');
  const wounds=partWounds(tracker,partName);if(!wounds[kind])return false;
  if(kind==='minor'||kind==='serious')part[kind]=Math.max(0,part[kind]-1);
  else part.current=Math.min(part.max,part.current+1);
  return true;
}
export function adjustPartWound(tracker,partName,kind,delta){
  if(![-1,1].includes(delta))throw Error('Choose a single wound step.');
  if(delta===-1)return restorePartWound(tracker,partName,kind);
  const part=tracker.body?.[partName];if(!part)throw Error('Body part no longer exists.');
  if(!['minor','serious','critical'].includes(kind))throw Error('Unknown wound type.');
  let critical=kind==='critical'?1:0;
  if(kind==='minor')part.minor=(part.minor||0)+1;
  if(kind==='serious')part.serious=(part.serious||0)+1;
  part.serious=(part.serious||0)+Math.floor((part.minor||0)/4);part.minor=(part.minor||0)%4;
  critical+=Math.floor(part.serious/2);part.serious%=2;
  // Manual body-wound controls never damage or repair equipped armor.
  if(critical){const pool=armorHealth(tracker,partName);part.current=Math.max(Math.min(pool.remaining,part.current),part.current-critical);}
  return true;
}
// Manual HP edits and external HP deltas use the same combined pool as attacks.
export function setCombinedPartMax(tracker,partName,value) {
  const part=tracker.body[partName];if(!part)return;
  const inv=tracker.odyssey.inventory,goal=Math.max(0,Math.min(999,Number(value)||0));
  if(Object.hasOwn(inv.baseMax||{},partName))inv.baseMax[partName]=Math.max(0,goal-(part.max-inv.baseMax[partName]));
  part.max=goal;part.current=Math.min(part.current,part.max);reconcileEquipment(tracker);
}
export function setCombinedPartHp(tracker,partName,value) {
  const part=tracker.body[partName];if(!part)return;
  const goal=Math.max(0,Math.min(Number(value)||0,part.max)),delta=goal-part.current;
  if(delta<0)absorbEquipmentCritical(tracker,partName,-delta);
  if(delta>0) {
    const pool=armorHealth(tracker,partName),bodyCurrent=Math.max(0,part.current-pool.remaining),bodyMax=Math.max(0,part.max-pool.max);
    let repair=Math.max(0,delta-Math.max(0,bodyMax-bodyCurrent));
    for(const i of tracker.odyssey.inventory.items.filter(i=>['armor','shield'].includes(i.kind)&&i.equippedPart===partName&&i.quantity>0)) {
      const heal=Math.min(repair,i.criticalDamage);i.criticalDamage-=heal;repair-=heal;
    }
    reconcileEquipment(tracker);
  }
  part.current=goal;
}
export function useItemOnTracker(target,item,partName,effectId) {
  if(item.subtype==='grenade')throw new Error('Throw grenades with the Throw action.');
  if(item.subtype==='stim'){target.odyssey.effects??=[];if(target.odyssey.effects.length>=100)throw new Error('Too many active effects.');target.odyssey.effects.push({id:effectId,name:item.name,bonuses:normalizeBonuses(item.bonuses)});return;}
  if(item.subtype==='repairkit') {
    const gear=target.odyssey.inventory.items.find(i=>i.id===partName&&['armor','shield'].includes(i.kind)&&i.quantity>0);
    if(!gear||!gear.criticalDamage)throw new Error('Choose damaged armor from inventory.');
    if(!item.healCritical)throw new Error('Repair amount must be greater than zero.');
    let repaired=gear;
    if(gear.quantity>1){if(target.odyssey.inventory.items.length>=1000)throw new Error('Inventory is full; cannot separate a repaired unit.');if(!effectId||target.odyssey.inventory.items.some(i=>i.id===effectId))throw new Error('Repair instance ID is unavailable.');gear.quantity--;repaired={...structuredClone(gear),id:effectId,quantity:1};target.odyssey.inventory.items.push(repaired);}
    repaired.criticalDamage=Math.max(0,repaired.criticalDamage-item.healCritical);reconcileEquipment(target);return;
  }
  const part=target.body[partName];if(!part)throw new Error('Choose a body part.');
  if(item.subtype==='medkit') {
    const pool=armorHealth(target,partName),missing=Math.max(0,part.max-pool.max-Math.max(0,part.current-pool.remaining));
    if(!item.healCritical||!missing)throw new Error('No critical wounds to heal on this part.');
    part.current+=Math.min(missing,item.healCritical);return;
  }
  throw new Error('This item cannot be used.');
}
