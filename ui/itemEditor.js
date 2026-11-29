import {WEAPON_CATEGORIES,RANGE_BANDS,normalizeRangeReduction} from '../rangeRules.js';
import { esc } from './characterView.js';
import { ATTRIBUTES } from '../characterRules.js';
export const ITEM_TYPES=[['consumable','Usable'],['resource','Resource'],['ammo','Ammunition'],['magazine','Magazine'],['weapon','Weapon'],['armor','Armor'],['shield','Shield'],['implant','Implant']];
export function itemEditor({existing={},type='resource',skills=[],parts=[],ammunition=[],magazines=[]}) {
  const dialog=document.createElement('dialog');dialog.className='od-dialog od-item-editor';
  const field=(name,label,value='',inputType='text',max=999)=>`<label>${esc(label)}<input name="${name}" type="${inputType}" value="${esc(value)}" ${inputType==='number'?`min="${['damage','accuracy','penetration','abilityAccuracy','empProtection'].includes(name)||name.startsWith('abilityAttr:')||name==='abilityBonusValue'?-999:0}" max="${max}" step="1"`:'maxlength="120"'}></label>`;
  const select=(name,label,options,value)=>`<label>${esc(label)}<select name="${name}">${options.map(([k,l])=>`<option value="${esc(k)}" ${k===value?'selected':''}>${esc(l)}</option>`).join('')}</select></label>`;
  // EMP: a compact row, the protection field only exists while "Electronic" is ticked. Weapons and implants are electronic by default.
  const emp=kind=>{const on=values.electronic??(kind==='implant'||kind==='weapon'),protection=values.empProtection??(kind==='weapon'?10:kind==='implant'?-10:0);return '<div class="od-emp-row"><label class="od-check"><input name="electronic" type="checkbox" '+(on?'checked':'')+'>Electronic: affected by EMP</label><label class="od-emp-protection" '+(on?'':'hidden')+'>EMP protection<input name="empProtection" type="number" min="-99" max="999" step="1" value="'+esc(protection)+'"></label></div>';};
  const gasBox=()=>checkbox('gasProtection','Gas protection: no Endurance penalty and no Endurance check in gas clouds (worn)',values.gasProtection);
  const reliefBox=()=>checkbox('armorRelief','Negates armor penalties: attributes, Parry and movement (worn, e.g. an exoskeleton; not while EMP-offline)',values.armorRelief);
  const thermalBox=()=>checkbox('thermal','Thermal imager: sees through smoke clouds (worn armor, shield or implant; a carried resource)',values.thermal);
  // Every item has its own critical durability (how many critical hits it can take), like armor and shields (their fields are criticalMax / criticalDamage).
  const cdNote='<p class="cp-muted">CD = critical durability: how many critical hits it can take before it is burned out or destroyed.'+(existing.id?' CD taken: critical damage already suffered (GM correction).':'')+'</p>';
  const electronics=kind=>{const on=values.electronic??(kind==='implant'||kind==='weapon'),prot=values.empProtection??(kind==='weapon'?10:kind==='implant'?-10:0);return section('electronics','Electronics & durability',0,emp(kind)+(kind==='armor'||kind==='shield'?'':hpFields()),(on?'⚡ EMP '+prot:'Not electronic')+(kind==='armor'||kind==='shield'?'':' · CD '+(values.hp??1)));};
  const hpFields=()=>field('hp','CD',values.hp??1,'number')+(existing.id?field('hpDamage','CD taken',values.hpDamage??0,'number'):'')+cdNote;
  const checkbox=(name,label,checked)=>`<label class="od-check"><input name="${name}" type="checkbox" ${checked?'checked':''}>${esc(label)}</label>`;
  const values={...existing,kind:type,acceptsMagazines:existing.acceptsMagazines!==false};
  values.slots??=[existing.slot||'any'];
  values.acceptedMagazineIds??=existing.id?magazines.filter(m=>m.id===existing.magazineId||(m.capacity===existing.capacity&&(!m.loaded||(existing.ammoIds||[]).includes(m.loadedAmmoId)))).map(m=>m.id):[];
  const magazineChoices=[...new Map(magazines.map(m=>[JSON.stringify([m.name,m.capacity]),m])).values()];
  const skillChoices=[...skills];
  const findSkill=(rows,name)=>rows.find(([key,label])=>[key,label].some(v=>String(v).trim().toLowerCase()===String(name).trim().toLowerCase()));
  const ownSkill=name=>findSkill(skills,name);
  if(values.bonuses){
    values.bonuses=structuredClone(values.bonuses);const merged={},categories={};
    for(const [key,value]of Object.entries(values.bonuses.skills||{})){const own=ownSkill(key),canonical=own?.[0]||key;merged[canonical]=(merged[canonical]||0)+value;const category=own?.[2]||values.bonuses.skillCategories?.[key];if(['combat','applied'].includes(category))categories[canonical]=category;}
    values.bonuses.skills=merged;values.bonuses.skillCategories=categories;
  }
  for(const key of Object.keys(values.bonuses?.skills||{}))if(!skillChoices.some(([k])=>k===key))skillChoices.push([key,key]);
  dialog.innerHTML=`<form><h2>${existing.id?'Edit item':'New item'}</h2>${existing.id||existing.name?'':'<p class="cp-muted">Or <button type="button" class="od-text-button" data-from-pool>start from the campaign item pool</button> (everything you save is added to it).</p>'}${select('kind','Type',ITEM_TYPES,type)}${field('name','Name',existing.name||'')}${field('quantity','Quantity / ammo reserve',existing.quantity??1,'number',999999)}<div data-type-fields></div><label>Description<textarea name="description" maxlength="2000">${esc(existing.description||'')}</textarea></label><div class="cp-row"><button type="button" data-cancel>Cancel</button><button type="submit">Save</button></div></form>`;
  const form=dialog.querySelector('form'),host=dialog.querySelector('[data-type-fields]');
  // Long optional groups are collapsible: closed while nothing is set, open when something is (or when the user opened them; that choice survives re-renders).
  const sectionState=new Map();
  // note mode: a short summary of what is inside, kept up to date by refreshNotes (the group stays closed unless asked otherwise).
  const section=(key,title,count,body,note)=>{const open=sectionState.has(key)?sectionState.get(key):count>0;const badge=note!==undefined?(note?'<span class="od-section-count">'+esc(note)+'</span>':''):(count?'<span class="od-section-count">'+count+' set</span>':'');return '<details class="od-section" data-section="'+key+'" '+(note!==undefined?'':'data-counted ')+(open?'open':'')+'><summary>'+title+badge+'</summary>'+body+'</details>';};
  const rangeEditor=(prefix,value={})=>section('range:'+prefix,'Range penalty reduction · per band',RANGE_BANDS.filter(([key])=>Number(value[key])).length,'<fieldset class="od-range-reduction">'+RANGE_BANDS.map(([key,label])=>field(prefix+key,label,value[key]||0,'number')).join('')+'</fieldset>');
  function bonusEditor(bonuses={},allowSkills=true,allowRange=true) {
    const assigned=Object.entries(bonuses.skills||{}),available=skillChoices.filter(([key])=>!assigned.some(([assignedKey])=>key===assignedKey));
    const rows=assigned.map(([key,value])=>{
      const own=ownSkill(key),label=own?.[1]||skillChoices.find(([k])=>k===key)?.[1]||key;
      const category=own?(['combat','applied'].includes(own[2])?'<input type="hidden" name="skillCategory:'+esc(key)+'" value="'+esc(own[2])+'">':''):select('skillCategory:'+key,'Category',[['combat','Combat'],['applied','Applied']],bonuses.skillCategories?.[key]||'applied');
      return '<div class="od-bonus-skill-row">'+field('skill:'+key,label+' · level bonus',value,'number')+category+'<button type="button" data-remove-bonus-skill="'+esc(key)+'" aria-label="Remove '+esc(label)+' bonus" title="Remove skill bonus">×</button></div>';
    }).join('');
    const picker='<div class="od-bonus-skill-picker">'+select('bonusSkillChoice','Skill',[['','Choose skill'],...available.map(([key,label])=>[key,label])],'')+field('bonusSkillValue','Level bonus',1,'number',10)+'<button type="button" data-add-existing-bonus-skill title="Add selected skill bonus">+ Skill bonus</button></div>';
    const setCount=Object.values(bonuses.attributes||{}).filter(Number).length+assigned.length+(allowRange?RANGE_BANDS.filter(([key])=>Number(bonuses.rangeReduction?.[key])).length:0);
    return section('bonuses','Passive bonuses',setCount,'<fieldset class="od-bonuses">'+(allowRange?rangeEditor('bonusRange:',bonuses.rangeReduction):'')+ATTRIBUTES.map(k=>field('attr:'+k,k,bonuses.attributes?.[k]||0,'number')).join('')+(allowSkills?'<div class="od-bonus-skills">'+rows+picker+'<details class="od-new-bonus-skill"><summary>New skill</summary><div class="od-bonus-new-fields">'+field('newBonusSkillName','New skill name')+field('newBonusSkillValue','Level bonus',1,'number',10)+select('newBonusSkillCategory','Category',[['combat','Combat'],['applied','Applied']],'applied')+'<button type="button" data-add-bonus-skill title="Add new skill bonus">+ Skill bonus</button></div></details></div>':'')+'</fieldset>');
  }
  const abilityDrafts=new Map((existing.abilities||[]).map(a=>[a.id,structuredClone(a)]));
  function abilityBonusSkill(key='',value=0){return '<div class="cp-row od-ability-bonus-skill">'+field('abilityBonusSkill','Skill name',key)+field('abilityBonusValue','Level bonus',value,'number',10)+'<button type="button" data-remove-ability-bonus aria-label="Remove skill bonus">×</button></div>';}
  function abilityRow(a={}) {const kind=a.kind||'skill';return '<fieldset class="od-ability-row" data-ability-id="'+esc(a.id||crypto.randomUUID())+'">'+field('abilityName','Ability',a.name||'')+select('abilityKind','Ability type',[['skill','Granted skill'],['bonus','Activate bonuses'],['attack','Attack']],kind)+(kind==='skill'?field('abilityLevel','Level',a.level||0,'number',10):kind==='attack'?field('abilityDamage','Damage',a.damage||0,'number')+field('abilityAccuracy','Accuracy',a.accuracy||0,'number')+field('abilitySkill','Attack skill',a.skill||''):ATTRIBUTES.map(k=>field('abilityAttr:'+k,k,a.bonuses?.attributes?.[k]||0,'number')).join('')+'<div data-ability-bonus-skills>'+Object.entries(a.bonuses?.skills||{}).map(([k,v])=>abilityBonusSkill(k,v)).join('')+'</div><button type="button" data-add-ability-bonus>Add skill bonus</button>')+field('abilityDescription','Description',a.description||'')+'<button type="button" data-remove-ability aria-label="Remove ability">×</button></fieldset>';}
  function readAbilityRow(row){
    const previous=abilityDrafts.get(row.dataset.abilityId)||{},get=(name,fallback='')=>row.querySelector('[name="'+name+'"]')?.value??fallback;
    const bonuses=structuredClone(previous.bonuses||{attributes:{},skills:{}});
    if(row.querySelector('[name^="abilityAttr:"]')){bonuses.attributes={};for(const input of row.querySelectorAll('[name^="abilityAttr:"]'))if(Number(input.value))bonuses.attributes[input.name.slice(12)]=Number(input.value);}
    if(row.querySelector('[data-ability-bonus-skills]')){bonuses.skills={};for(const r of row.querySelectorAll('.od-ability-bonus-skill')){const name=r.querySelector('[name="abilityBonusSkill"]').value.trim(),v=Number(r.querySelector('[name="abilityBonusValue"]').value)||0;if(name&&v)bonuses.skills[name]=(bonuses.skills[name]||0)+v;}}
    const ability={id:row.dataset.abilityId,name:get('abilityName'),kind:get('abilityKind'),level:Number(get('abilityLevel',previous.level))||0,description:get('abilityDescription'),damage:Number(get('abilityDamage',previous.damage))||0,accuracy:Number(get('abilityAccuracy',previous.accuracy))||0,skill:get('abilitySkill',previous.skill||''),bonuses};abilityDrafts.set(ability.id,ability);return ability;
  }
  function collect() {
    const data=Object.fromEntries(new FormData(form));Object.assign(values,data);
    if(form.elements.useSkill){const input=String(values.useSkill||'').trim();const match=skillChoices.find(([key,label])=>key.toLowerCase()===input.toLowerCase()||label.toLowerCase()===input.toLowerCase());values.useSkill=match?match[1]:input;}
    if(form.elements.acceptsMagazines)values.acceptsMagazines=form.elements.acceptsMagazines.checked;
    if(form.querySelector('[name="magazineCompatible"]'))values.acceptedMagazineIds=[...form.querySelectorAll('[name="magazineCompatible"]:checked')].map(e=>e.value);
    if(form.querySelector('[data-equipment-slots]'))values.slots=[...form.querySelectorAll('[name="equipmentSlot"]:checked')].map(e=>e.value);
    values.playerRemovable=!!form.elements.playerRemovable?.checked;
    if(form.elements.electronic)values.electronic=form.elements.electronic.checked;
    if(form.elements.leaveZone)values.leaveZone=form.elements.leaveZone.checked;
    if(form.elements.thermal)values.thermal=form.elements.thermal.checked;
    if(form.elements.gasProtection)values.gasProtection=form.elements.gasProtection.checked;
    if(form.elements.armorRelief)values.armorRelief=form.elements.armorRelief.checked;
    const bonuses={attributes:{},skills:{},skillCategories:{}};
    for(const input of form.querySelectorAll('[name^="attr:"],[name^="skill:"]')) {
      const [kind,...key]=input.name.split(':');const value=Number(input.value)||0;if(value)bonuses[kind==='attr'?'attributes':'skills'][key.join(':')]=value;
    }
    for(const input of form.querySelectorAll('[name^="skillCategory:"]'))bonuses.skillCategories[input.name.slice(14)]=input.value;
    if(form.querySelector('.od-bonuses')){bonuses.rangeReduction=normalizeRangeReduction(Object.fromEntries(RANGE_BANDS.map(([key])=>[key,data['bonusRange:'+key]])));values.bonuses=bonuses;}
    if(form.elements['weaponRange:clinch'])values.rangeReduction=normalizeRangeReduction(Object.fromEntries(RANGE_BANDS.map(([key])=>[key,data['weaponRange:'+key]])));
    if(form.querySelector('[data-abilities]'))values.abilities=[...form.querySelectorAll('.od-ability-row')].map(readAbilityRow).filter(a=>a.name.trim());
    values.ammoIds=[...form.querySelectorAll('[name="ammoCompatible"]:checked')].map(e=>e.value);
  }
  function render() {
    const kind=form.elements.kind.value;values.kind=kind;
    let html='';
    if(kind==='consumable') {
      html+=select('subtype','Use type',[['grenade','Grenade'],['medkit','Medkit'],['repairkit','Repair kit'],['stim','Stim']],values.subtype||'grenade');
      html+='<label>Use skill · optional<input name="useSkill" maxlength="80" list="od-item-use-skills" value="'+esc(values.useSkill||'')+'" placeholder="None · no check"></label><datalist id="od-item-use-skills">'+skillChoices.map(([key,label])=>'<option value="'+esc(label)+'"></option>').join('')+'</datalist>'+((values.subtype||'grenade')==='grenade'?'<p class="cp-muted">Unknown skill: choose a characteristic first, then the throw is rolled with skill level 0.</p>':'<p class="cp-muted">Known skill: skill check. Unknown skill: choose a characteristic, then d100 vs d100. Failed checks spend the item.</p>');
      if(['medkit','repairkit'].includes(values.subtype))html+=field('healCritical','Critical wounds restored',values.healCritical??1,'number');
      if(values.subtype==='stim')html+=bonusEditor(values.bonuses,false);
      if(!values.subtype||values.subtype==='grenade') {
        const num=(name,label,value,{min=0,step=1}={})=>'<label>'+label+'<input name="'+name+'" type="number" min="'+min+'" max="999" step="'+step+'" value="'+esc(value??0)+'"></label>';
        html+=num('blastRadius','Blast radius · m',values.blastRadius??3,{step:0.5})+num('blastDamage','Damage to Torso · 0 = none',values.blastDamage??0)+num('empStrength','EMP strength · 0 = no EMP',values.empStrength??0)+select('cloud','Cloud left on the map',[['','No cloud'],['smoke','Smoke cloud'],['gas','Gas cloud']],values.cloud||'')+'<p class="cp-muted">A cloud stays on the map (until the GM removes it) and affects everyone inside while they stay: −50 accuracy, −5 Perception and Reaction. Gas also −5 Endurance and an Endurance check when entering. A thermal imager cancels the smoke part. Players without one cannot see through it.</p>'+checkbox('leaveZone','Leave the blast area on the map until the GM removes it',values.leaveZone??true)+num('blastPenetration','Armor penetration',values.blastPenetration??0,{min:-99})+'<label>Effect duration · note<input name="effectDuration" maxlength="80" value="'+esc(values.effectDuration||'')+'" placeholder="e.g. 3 rounds"></label>'+'<p class="cp-muted">Thrown at a spot on the map; everyone in the radius is hit: 100% in the inner third, 50% in the middle third, 25% in the outer third. Damage hits the Torso (armor reduced by penetration). Set “Use skill” above (e.g. Throwing) for the throw check, d100 + skill vs a difficulty by distance: up to 5 m none, 5–15 m d100, beyond that d100 +1 per metre over 15. Without a skill the grenade always lands on target with no criticals.</p>';
      }
    }
    if(kind==='consumable')html+=section('durability','Critical durability (CD)',0,hpFields(),'CD '+(values.hp??1));
    if(kind==='resource')html+=thermalBox()+bonusEditor(values.bonuses,true,false)+section('durability','Critical durability (CD)',0,hpFields(),'CD '+(values.hp??1));
    if(kind==='ammo')html+=field('damage','Damage / round',values.damage??0,'number')+field('penetration','Armor penetration',values.penetration??0,'number');
    if(kind==='magazine')html+=field('capacity','Capacity',values.capacity??6,'number')+field('loaded','Rounds · GM correction',values.loaded??0,'number')+select('loadedAmmoId','Ammunition', [['','Empty'],...ammunition.map(a=>[a.id,a.name])],values.loadedAmmoId||'');
    if(kind==='weapon') {
      html+=select('weaponKind','Weapon type',[['melee','Melee'],['ranged','Ranged']],values.weaponKind||'melee')+field('accuracy','Accuracy',values.accuracy??0,'number')+electronics(kind);
      if(values.weaponKind==='ranged') {
        html+=select('weaponCategory','Weapon category',WEAPON_CATEGORIES,values.weaponCategory||'')+rangeEditor('weaponRange:',values.rangeReduction);
        html+=checkbox('acceptsMagazines','Accepts detachable magazines',values.acceptsMagazines);
        if(values.acceptsMagazines)html+='<fieldset><legend>Compatible magazines</legend>'+magazineChoices.map(m=>checkbox('magazineCompatible',m.name+' · '+m.capacity+' rounds',values.acceptedMagazineIds.some(id=>magazines.some(reference=>reference.id===id&&reference.name===m.name&&reference.capacity===m.capacity))).replace('name="magazineCompatible"','name="magazineCompatible" value="'+esc(m.id)+'"')).join('')+(magazines.length?'':'<p class="cp-muted">Create a magazine in Items first.</p>')+'</fieldset>';
        else html+=field('capacity','Built-in magazine capacity',values.capacity||6,'number')+field('loaded','Loaded rounds · GM correction',values.loaded||0,'number')+select('loadedAmmoId','Loaded ammunition',[['','Empty'],...ammunition.map(a=>[a.id,a.name])],values.loadedAmmoId||'')+'<fieldset><legend>Compatible ammunition</legend>'+ammunition.map(a=>checkbox('ammoCompatible',a.name,(values.ammoIds||[]).includes(a.id)).replace('name="ammoCompatible"','name="ammoCompatible" value="'+esc(a.id)+'"')).join('')+'</fieldset>';
      }
      else html+=field('damage','Damage',values.damage??0,'number');
    }
    if(['armor','shield','implant'].includes(kind)) {
      html+=field('armor','Armor',values.armor??0,'number')+field('criticalMax',kind==='implant'?'CD / body part CD bonus':'CD',values.criticalMax??1,'number')+(kind==='implant'?'':field('criticalDamage','CD taken',values.criticalDamage??0,'number'))+(kind==='implant'?'<p class="cp-muted">With Armor 0 this is a permanent bonus to the critical durability (CD) of the body part it is installed in. With Armor above 0 the implant works like armor: its CD is shared with the body part, attacks damage it, and it stops working at 0. Equipping does not heal wounds.</p>':'<p class="cp-muted">CD = critical durability: how many critical hits it can take before it is destroyed.</p>')+'<fieldset data-equipment-slots class="od-equipment-slots"><legend>Equipment slots · choose allowed parts</legend>'+[['any','Any part'],...parts,...values.slots.filter(key=>key!=='any'&&!parts.some(([k])=>k===key)).map(key=>[key,key])].map(([key,label])=>checkbox('equipmentSlot',label,values.slots.includes(key)).replace('name="equipmentSlot"','name="equipmentSlot" value="'+esc(key)+'"')).join('')+'</fieldset>';
      html+=thermalBox()+gasBox()+(kind==='implant'?reliefBox():'')+electronics(kind);
      if(kind==='implant')html+=checkbox('playerRemovable','Player may equip / remove this implant',values.playerRemovable)+bonusEditor(values.bonuses,true,false)+`<fieldset><legend>Granted abilities · available only while equipped</legend><div data-abilities>${(values.abilities||[]).map(abilityRow).join('')}</div><button type="button" data-add-ability>+ Ability</button></fieldset>`;
    }
    host.innerHTML=html;
    // Slots and abilities are wrapped into the same collapsible groups after rendering (slots stay open until one is chosen).
    const wrap=(el,key,title,open)=>{if(!el)return;const d=document.createElement('details');d.className='od-section';d.dataset.section=key;d.open=sectionState.has(key)?sectionState.get(key):open;const summary=document.createElement('summary');summary.textContent=title;el.replaceWith(d);d.append(summary,el);el.querySelector(':scope>legend')?.remove();};
    wrap(host.querySelector('[data-equipment-slots]'),'slots','Equipment slots',!(values.slots||[]).length);
    wrap(host.querySelector('[data-abilities]')?.closest('fieldset'),'abilities','Granted abilities · available only while equipped',(values.abilities||[]).length>0);
    refreshNotes();
    if(form.elements.weaponCategory&&!existing.id)form.elements.weaponCategory.required=true;
    // Bonus inputs accept signed modifiers.
    for(const input of host.querySelectorAll('[name^="attr:"],[name^="skill:"]'))input.min='-999';
    form.elements.quantity.closest('label').hidden=kind==='weapon'||(kind==='magazine'&&!!existing.id);
  }
  // Short summaries in the group titles: electronics, durability, slots, abilities.
  const setNote=(key,text)=>{const d=form.querySelector('details[data-section="'+key+'"]');if(!d)return;const summary=d.querySelector(':scope>summary');let n=summary.querySelector('.od-section-count');if(!text){n?.remove();return;}if(!n){n=document.createElement('span');n.className='od-section-count';summary.append(n);}n.textContent=text;};
  function refreshNotes() {
    const f=form.elements,plural=(n,one,many)=>n+' '+(n===1?one:many);
    if(f.electronic)setNote('electronics',(f.electronic.checked?'⚡ EMP '+(Number(f.empProtection?.value)||0):'Not electronic')+(f.hp?' · CD '+(Number(f.hp.value)||0):''));
    else if(f.hp)setNote('durability','CD '+(Number(f.hp.value)||0));
    if(form.querySelector('[data-equipment-slots]')){const on=[...form.querySelectorAll('[name="equipmentSlot"]:checked')];setNote('slots',!on.length?'none selected':on.some(c=>c.value==='any')?'Any part':plural(on.length,'part','parts'));}
    if(form.querySelector('[data-abilities]')){const n=form.querySelectorAll('.od-ability-row').length;setNote('abilities',n?plural(n,'ability','abilities'):'none');}
  }
  form.addEventListener('input',refreshNotes);form.addEventListener('change',()=>refreshNotes());form.addEventListener('click',()=>setTimeout(refreshNotes,0));
  // The "N set" badge follows what is typed, for the section and the one around it.
  const countSet=d=>[...d.querySelectorAll('input[type="number"]')].filter(i=>/^(attr:|skill:|bonusRange:|weaponRange:)/.test(i.name)&&Number(i.value)).length;
  form.addEventListener('input',e=>{
    for(let d=e.target.closest?.('details[data-section]');d;d=d.parentElement?.closest('details[data-section]')) {
      if(!d.hasAttribute('data-counted'))continue;
      const summary=d.querySelector(':scope>summary'),n=countSet(d);let badge=summary.querySelector('.od-section-count');
      if(!n){badge?.remove();continue;}
      if(!badge){badge=document.createElement('span');badge.className='od-section-count';summary.append(badge);}
      badge.textContent=n+' set';
    }
  });
  form.addEventListener('toggle',e=>{const d=e.target;if(d.matches?.('details[data-section]'))sectionState.set(d.dataset.section,d.open);},true);
  form.addEventListener('change',e=>{
    if(e.target.name==='electronic'){const protection=form.querySelector('.od-emp-protection');if(protection)protection.hidden=!e.target.checked;return;}
    if(e.target.name==='abilityKind'){
      const row=e.target.closest('.od-ability-row'),ability=readAbilityRow(row),scrollTop=dialog.scrollTop;
      const template=document.createElement('template');template.innerHTML=abilityRow(ability);const replacement=template.content.firstElementChild;row.replaceWith(replacement);replacement.querySelector('[name="abilityKind"]').focus({preventScroll:true});dialog.scrollTop=scrollTop;return;
    }
    if(['kind','subtype','weaponKind','acceptsMagazines'].includes(e.target.name)){collect();render();}
  });
  form.addEventListener('input',e=>{if(e.target.name==='newBonusSkillName')form.elements.newBonusSkillCategory.closest('label').hidden=!!ownSkill(e.target.value);});
  form.addEventListener('click',e=>{
    const remove=e.target.closest('[data-remove-bonus-skill]');if(remove){collect();delete values.bonuses.skills[remove.dataset.removeBonusSkill];delete values.bonuses.skillCategories?.[remove.dataset.removeBonusSkill];render();return;}
    if(e.target.closest('[data-add-existing-bonus-skill]')){const key=form.elements.bonusSkillChoice.value,bonus=Number(form.elements.bonusSkillValue.value)||0;if(!key||!bonus)return;collect();values.bonuses.skills[key]=bonus;const own=ownSkill(key);if(own&&['combat','applied'].includes(own[2]))values.bonuses.skillCategories[key]=own[2];render();return;}
    if(e.target.closest('[data-add-bonus-skill]')) {
    const input=form.elements.newBonusSkillName,name=input.value.trim(),bonus=Number(form.elements.newBonusSkillValue.value)||0;
    if(!name||name.length>40||['__proto__','constructor','prototype'].includes(name)){input.setCustomValidity('Enter a skill name (1–40 characters).');input.reportValidity();input.oninput=()=>input.setCustomValidity('');return;}
    collect();let choice=findSkill(skillChoices,name);
    if(!choice){choice=[name,name];skillChoices.push(choice);}values.bonuses.skills[choice[0]]=bonus;values.bonuses.skillCategories??={};const own=ownSkill(choice[0]);if(!own||['combat','applied'].includes(own[2]))values.bonuses.skillCategories[choice[0]]=own?own[2]:values.newBonusSkillCategory;render();return;
  }if(e.target.closest('[data-add-ability-bonus]')){e.target.closest('.od-ability-row').querySelector('[data-ability-bonus-skills]').insertAdjacentHTML('beforeend',abilityBonusSkill());}e.target.closest('[data-remove-ability-bonus]')?.closest('.od-ability-bonus-skill').remove();if(e.target.closest('[data-add-ability]')){host.querySelector('[data-abilities]').insertAdjacentHTML('beforeend',abilityRow());}e.target.closest('[data-remove-ability]')?.closest('.od-ability-row').remove();});
  document.body.append(dialog);render();
  return new Promise(resolve=>{
    const finish=v=>{dialog.close();dialog.remove();resolve(v);};
    form.querySelector('[data-cancel]').onclick=()=>finish(null);form.querySelector('[data-from-pool]')?.addEventListener('click',()=>finish({openPool:true}));dialog.addEventListener('cancel',e=>{e.preventDefault();finish(null);});
    form.addEventListener('submit',e=>{e.preventDefault();collect();if(['armor','shield','implant'].includes(values.kind)&&!values.slots.length){host.querySelector('details[data-section="slots"]')?.setAttribute('open','');host.querySelector('[data-equipment-slots]').insertAdjacentHTML('beforeend','<p class="cp-muted">Choose at least one allowed slot.</p>');return;}if(!values.name.trim()){form.elements.name.setCustomValidity('Enter a name.');form.elements.name.reportValidity();form.elements.name.oninput=()=>form.elements.name.setCustomValidity('');return;}finish(values);});dialog.showModal();
  });
}
export function skillEditor(o,key) {
  const existing=key&&Object.hasOwn(o.skills,key),core=['Melee','Parry'].includes(key);
  const dialog=document.createElement('dialog');dialog.className='od-dialog';
  dialog.innerHTML=`<form><h2>${existing?'Edit skill':'New skill'}</h2><label>Name<input name="name" required maxlength="40" value="${esc(existing?o.skillLabels[key]||key:'')}"></label><label>Description<textarea name="description" maxlength="2000">${esc(o.skillDescriptions?.[key]||'')}</textarea></label><label>Base level<input name="level" type="number" min="0" max="10" value="${existing?o.skills[key]:0}"></label><label>Category<select name="category">${['combat','abilities','applied'].map(c=>`<option ${o.skillCategories[key]===c?'selected':''}>${c}</option>`).join('')}</select></label><label class="od-check"><input name="strength" type="checkbox" ${o.skillStrengthBonuses[key]?'checked':''}>Strength bonus for attack damage</label><fieldset><legend>Perks</legend><p class="cp-muted">Combined perk relief for attacks using this skill. Enter each distance band separately.</p>${RANGE_BANDS.map(([band,label])=>`<label>${esc(label)} · penalty reduction<input name="perkRange:${band}" type="number" min="0" max="999" value="${o.skillRangeReduction?.[key]?.[band]||0}"></label>`).join('')}<div data-perks></div><button type="button" data-add-perk>+ Perk</button></fieldset><div class="cp-row"><button type="button" data-cancel>Cancel</button>${existing&&!core?'<button type="button" class="danger" data-delete>Delete skill</button>':''}<button type="submit">Save</button></div></form>`;
  const list=dialog.querySelector('[data-perks]');
  const add=value=>list.insertAdjacentHTML('beforeend',`<div class="cp-row"><input name="perk" maxlength="40" value="${esc(value)}" aria-label="Perk"><textarea name="perkDescription" maxlength="2000" aria-label="Perk description" placeholder="Perk description">${esc(o.skillPerkDescriptions?.[key]?.[value]||'')}</textarea><button type="button" data-remove-perk aria-label="Remove perk">×</button></div>`);
  for(const p of o.skillPerks[key]||[])add(p);
  document.body.append(dialog);
  return new Promise(resolve=>{const finish=v=>{dialog.close();dialog.remove();resolve(v);};dialog.querySelector('[data-cancel]').onclick=()=>finish(null);dialog.querySelector('[data-delete]')?.addEventListener('click',()=>finish({delete:true}));dialog.addEventListener('cancel',e=>{e.preventDefault();finish(null);});dialog.addEventListener('click',e=>{if(e.target.closest('[data-add-perk]')&&list.children.length<12)add('');e.target.closest('[data-remove-perk]')?.parentElement.remove();});dialog.querySelector('form').onsubmit=e=>{e.preventDefault();const f=e.target;finish({name:f.elements.name.value.trim(),level:Number(f.elements.level.value),category:f.elements.category.value,description:f.elements.description.value.trim(),perkDescriptions:Object.fromEntries([...list.children].map(row=>[row.querySelector('[name="perk"]').value.trim(),row.querySelector('[name="perkDescription"]').value.trim()]).filter(([name])=>name)),strength:f.elements.strength.checked,rangeReduction:normalizeRangeReduction(Object.fromEntries(RANGE_BANDS.map(([band])=>[band,f.elements['perkRange:'+band].value]))),perks:[...list.querySelectorAll('input')].map(e=>e.value.trim()).filter(Boolean)});};dialog.showModal();});
}
