import {groupNamedItems} from '../itemGroups.js';
import {activeImplantAbilities} from '../implantAbilities.js';
import {descriptionButton} from './descriptions.js';
import {weaponCategoryLabel,RANGE_BANDS} from '../rangeRules.js';
import {magazineCompatible} from '../inventory.js';
import { ARMOR_TRAINING, equipmentFits } from '../characterRules.js';
const esc=value=>String(value??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
export {esc};
const bonusText=b=>[...Object.entries(b?.attributes||{}),...Object.entries(b?.skills||{}),...RANGE_BANDS.filter(([key])=>b?.rangeReduction?.[key]).map(([key,label])=>[label.split(' · ')[0]+' relief',b.rangeReduction[key]])].map(([k,v])=>`${k} ${v>0?'+':''}${v}`).join(' · ');
export function attributeCards(o,fields,editable) {
  return `<div class="cp-screen"><div class="cp-row cp-roll-options"><label>Roll modifier <input type="number" value="0" data-profile-modifier="attribute" aria-label="Characteristic roll modifier"></label></div><div class="cp-attrs">${fields.map(([k,label])=>{const delta=o.modifiers?.attributes?.[k]||0;return `<div class="cp-attr-wrap"><button type="button" class="cp-attr" data-action="profile-roll-char" data-attribute="${esc(k)}" aria-label="Roll ${esc(label)}"><span class="cp-attr-val">${o.attributes[k]??0}</span><span class="cp-attr-code">${esc(label)}</span>${delta?`<span class="cp-mod ${delta>0?'good':'bad'}">${delta>0?'+':''}${delta}</span>`:''}</button>${editable?`<label class="cp-edit-value">Base <input type="number" min="0" max="20" value="${o.baseAttributes?.[k]??o.attributes[k]??0}" data-action="set-odyssey-attribute" data-attribute="${esc(k)}" aria-label="Edit ${esc(label)}"></label>`:''}</div>`;}).join('')}</div></div>`;
}
export function skillCards(o,groups,editable) {
 const passives=Object.entries(ARMOR_TRAINING).filter(([k])=>Object.hasOwn(o.skills,k)&&(editable||o.skills[k]===1));
 const skillRow=([k,value])=>{const name=o.skillLabels[k]||k,perks=o.skillPerks[k]||[],mod=o.modifiers?.skills?.[k]||0;
  const relief=RANGE_BANDS.filter(([band])=>o.skillRangeReduction?.[k]?.[band]).map(([band,label])=>'<span class="cp-pill">'+esc(label.split(' · ')[0])+' relief '+o.skillRangeReduction[k][band]+'</span>').join('');
  return '<div class="cp-skill-wrap"><div class="cp-skill-row"><button class="cp-card cp-skill-card" type="button" data-action="profile-roll-skill" data-skill="'+esc(k)+'" aria-label="Roll '+esc(name)+'"><span><b>'+esc(name)+'</b>'+(o.skillStrengthBonuses[k]?'<span class="cp-pill">STR</span>':'')+relief+'</span><span class="cp-skill-level"><span class="cp-pips">'+Array.from({length:10},(_,i)=>'<i class="cp-pip '+(i<value?'on':'')+'"></i>').join('')+'</span><strong>'+value+'/10</strong>'+(mod?'<span class="cp-mod '+(mod>0?'good':'bad')+'">'+(mod>0?'+':'')+mod+'</span>':'')+'</span></button>'+descriptionButton(name,o.skillDescriptions?.[k])+(editable&&!o.grantedSkills?.[k]?'<button type="button" class="cp-pencil" data-od-action="edit-skill" data-skill="'+esc(k)+'" aria-label="Edit '+esc(name)+'">✎</button>':'')+'</div>'+(perks.length?'<div class="cp-perks cp-perk-descriptions">'+perks.map(p=>'<span class="cp-pill">'+esc(p)+descriptionButton(p,o.skillPerkDescriptions?.[k]?.[p])+'</span>').join('')+'</div>':'')+'</div>';
 };
 return '<div class="cp-screen"><div class="cp-row cp-roll-options"><label>Roll modifier <input type="number" value="0" data-profile-modifier="skill" aria-label="Skill roll modifier"></label><button type="button" class="secondary" data-action="profile-random-skill">d100 vs d100</button>'+(editable?'<button type="button" class="secondary" data-od-action="add-skill">+ Skill</button>':'')+'</div>'+groups.filter(([,entries])=>entries.length).map(([label,entries])=>'<div class="cp-section-title">'+esc(label)+'</div><div class="cp-list">'+entries.map(skillRow).join('')+'</div>').join('')+(passives.length?'<div class="cp-passives cp-row"><span class="cp-muted">Armor training</span>'+passives.map(([k,label])=>'<span class="cp-pill">'+esc(label)+' '+o.skills[k]+'</span>').join('')+(editable?'<button type="button" class="cp-pencil" data-od-action="edit-training" aria-label="Edit armor training">✎</button>':'')+'</div>':'')+'</div>';
}
export function effectChips(o,gm) {
  const rows=o.effectRows||[];
  return `<div class="cp-row cp-effects">${rows.map(e=>`<span class="cp-effect" title="${esc(bonusText(e.bonuses))}"><b>${esc(e.name)}</b> ${esc(bonusText(e.bonuses))}${e.duration?` <i>· ${esc(e.duration)}</i>`:''}${gm&&!e.passive?`<button type="button" data-od-action="remove-effect" data-id="${esc(e.id)}" aria-label="Remove ${esc(e.name)}">×</button>`:''}</span>`).join('')}${o.armorSummary?.total?`<span class="cp-pill">${esc(o.armorSummary.name)} · ${o.armorSummary.total} · ${o.armorSummary.trained?'trained':'untrained'}</span>`:''}</div>`;
}
export function inventoryView(tracker,gm,recipients=[]) {
  const o=tracker.odyssey,inv=o.inventory;
  const edit=(type,id)=>gm?`<button type="button" class="cp-pencil" data-od-action="edit-entry" data-entry-type="${type}" data-id="${esc(id)}" aria-label="Edit item">✎</button><button type="button" class="danger cp-pencil" data-od-action="delete-entry" data-entry-type="${type}" data-id="${esc(id)}" aria-label="Remove item">×</button>`:'';
  // EMP: which modules are electronic (with their protection) and which are knocked out.
  const empPills=(m,isWeapon=false)=>{
    const hpMax=Number(m.hp)||0,hpPill=(m.kind==='implant'||isWeapon)&&hpMax?'<span class="cp-pill'+((m.hpDamage||0)>=hpMax?' bad':'')+'" title="Critical durability: how many critical hits it can take">CD '+Math.max(0,hpMax-(m.hpDamage||0))+'/'+hpMax+'</span>':'';
    return (m.electronic?'<span class="cp-pill" title="Electronic: affected by EMP">⚡ EMP '+(m.empProtection||0)+'</span>':'')+hpPill+(m.offline?'<span class="cp-pill bad">'+(m.offline==='burned'?'Burned out':'Offline'+(m.offlineNote?' · '+esc(m.offlineNote):''))+'</span>':'');
  };
  // GM: "Restore system" brings an offline module back; "Repair system" also repairs all its critical damage (needed for a burned-out one).
  const restoreBtn=(type,id,m)=>{
    if(!gm)return '';
    const armor=['armor','shield'].includes(m.kind),damaged=m.offline==='burned'||(!armor&&(m.hpDamage||0)>0);
    const button=(label,repair)=>'<button type="button" data-od-action="emp-restore"'+(repair?' data-repair="1"':'')+' data-entry-type="'+type+'" data-id="'+esc(id)+'">'+label+'</button>';
    return (m.offline==='offline'?button('Restore system',false):'')+(damaged?button('Repair system',true):'');
  };
  // The drag handle needs someone to give to; recipients is empty for read-only views. Drop targets appear only while dragging.
  const canGive=recipients.length>0;
  const grip=(type,id)=>!canGive?'':'<span class="od-grip" role="img" data-give-drag="'+type+'" data-id="'+esc(id)+'" title="Drag onto a character to give" aria-label="Drag onto a character to give"><svg viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round"><path d="M9 6h.01M15 6h.01M9 12h.01M15 12h.01M9 18h.01M15 18h.01"></path></svg></span>';
  const renderItem=i=>{
    const equipment=['armor','shield','implant'].includes(i.kind),broken=i.kind!=='implant'&&i.criticalMax>0&&i.criticalDamage>=i.criticalMax;
    const usable=['consumable','medical'].includes(i.kind),subtype=i.kind==='medical'?'medkit':i.subtype;
    let controls='';
    if(equipment) {
      const label=i.equippedPart?'<span class="cp-muted">'+esc(tracker.body[i.equippedPart]?.label||i.equippedPart)+'</span>':'';
      if(!gm&&i.kind==='implant'&&!i.playerRemovable)controls=label+'<span class="cp-pill">GM installation / removal only</span>';
      else if(i.equippedPart)controls=label+'<button type="button" data-od-action="unequip" data-id="'+esc(i.id)+'">Unequip</button>';
      else {
        const options=Object.entries(tracker.body).filter(([key,p])=>(gm||!p.hidden)&&equipmentFits(i,key,p)&&(i.kind==='implant'||!inv.items.some(other=>['armor','shield'].includes(other.kind)&&other.equippedPart===key)));
        controls='<label>Slot <select data-equip-part="'+esc(i.id)+'">'+options.map(([key,p])=>'<option value="'+esc(key)+'">'+esc(p.label||key)+'</option>').join('')+'</select></label><button type="button" data-od-action="equip" data-id="'+esc(i.id)+'" '+(!i.quantity||!options.length?'disabled':'')+'>Equip</button>';
      }
    }
    // Usable items are used by clicking the card (like skills); equipment keeps its slot controls.
    const action=usable&&!equipment?(subtype==='grenade'?'throw-grenade':'use-item'):'',verb=subtype==='grenade'?'throw':'use';
    const cardAttrs=action?' role="button" tabindex="0" aria-label="'+(verb==='throw'?'Throw ':'Use ')+esc(i.name)+'"'+(i.quantity?' data-od-action="'+action+'" data-id="'+esc(i.id)+'" title="Click to '+verb+'"':' aria-disabled="true" title="None left"'):'';
    return '<article class="cp-card'+(action?' od-item-usable'+(i.quantity?'':' is-empty'):'')+'"'+cardAttrs+'><div class="cp-row">'+(i.equippedPart||!i.quantity?'':grip('item',i.id))+'<b>'+esc(i.name)+'</b><span class="cp-pill">'+esc(usable?subtype:i.kind)+'</span><span class="cp-pill">×'+i.quantity+'</span>'+(i.armor?'<span class="cp-pill">Armor '+i.armor+'</span>':'')+(i.kind==='implant'&&i.criticalMax?'<span class="cp-pill" title="Body part critical durability bonus">Body CD +'+i.criticalMax+'</span>':i.criticalMax?'<span class="cp-pill '+(broken?'bad':'')+'" title="Critical durability">CD '+(i.criticalMax-i.criticalDamage)+'/'+i.criticalMax+'</span>':'')+(usable&&subtype==='grenade'&&i.blastRadius?'<span class="cp-pill">Blast '+i.blastRadius+' m'+(i.blastDamage?' · DMG '+i.blastDamage:'')+(i.effectDuration?' · '+esc(i.effectDuration):'')+'</span>':'')+(usable&&i.useSkill?'<span class="cp-pill">Use: '+esc(i.useSkill)+'</span>':'')+empPills(i)+descriptionButton(i.name,i.description)+restoreBtn('item',i.id,i)+edit('item',i.id)+'</div>'+(bonusText(i.bonuses)?'<p class="cp-muted">'+esc(bonusText(i.bonuses))+'</p>':'')+'<div class="cp-row">'+controls+'</div></article>';

  };
  const abilities=activeImplantAbilities(o).map(({item,ability,key})=>'<article class="cp-card cp-row"><b>'+esc(ability.name)+'</b><span class="cp-muted">'+esc(item.name)+'</span>'+descriptionButton(ability.name,ability.description)+(ability.kind==='attack'?'<span class="cp-pill">DMG '+ability.damage+' · '+esc(ability.skill)+'</span><button type="button" data-od-action="implant-attack" data-key="'+esc(key)+'">Prepare attack</button>':'<button type="button" data-od-action="activate-implant" data-id="'+esc(item.id)+'" data-ability-id="'+esc(ability.id)+'" '+((o.effects||[]).some(e=>e.id==='implant-effect:'+item.id+':'+ability.id)?'disabled':'')+'>Activate bonuses</button>')+'</article>').join('');
  const equippedItems=inv.items.filter(i=>i.equippedPart).map(renderItem).join('');
  const items=groupNamedItems(inv.items.filter(i=>!i.equippedPart)).map(rows=>rows.length===1?renderItem(rows[0]):'<details class="cp-card od-named-group"><summary>'+esc(rows[0].name)+' · ×'+rows.reduce((sum,i)=>sum+i.quantity,0)+' · '+rows.length+' variants</summary>'+rows.map(renderItem).join('')+'</details>').join('');
  const ammo=o.ammunition.map(a=>`<article class="cp-card cp-row">${a.quantity?grip('ammo',a.id):''}<b>${esc(a.name)}</b><span class="cp-pill">Ammo ×${a.quantity}</span><span class="cp-muted">DMG ${a.damage} · AP ${a.penetration}</span>${descriptionButton(a.name,a.description)}${edit('ammo',a.id)}</article>`).join('');
  const mags=inv.magazines.map(m=>{const w=o.weapons.ranged.find(w=>w.magazineId===m.id),a=o.ammunition.find(a=>a.id===m.loadedAmmoId);return `<article class="cp-card"><div class="cp-row">${w?'':grip('magazine',m.id)}<b>${esc(m.name)}</b><span class="cp-pill">Magazine ${m.loaded}/${m.capacity}</span><span class="cp-muted">${esc(a?.name||'Empty')}${w?' · '+esc(w.name):''}</span>${gm?`<button type="button" class="secondary" data-od-action="set-mag-rounds" data-id="${esc(m.id)}">GM · Set rounds…</button>`:''}${descriptionButton(m.name,m.description)}${edit('magazine',m.id)}</div>${gm&&!w?`<div class="cp-row"><select aria-label="Magazine ammunition" data-mag-ammo="${esc(m.id)}">${o.ammunition.map(a=>`<option value="${esc(a.id)}">${esc(a.name)} (${a.quantity})</option>`).join('')}</select><button type="button" data-od-action="fill-mag" data-id="${esc(m.id)}">Fill</button><button type="button" data-od-action="empty-mag" data-id="${esc(m.id)}">Empty to reserve</button></div>`:''}</article>`;}).join('');
  const weapons=['melee','ranged'].flatMap(kind=>o.weapons[kind].map((w,index)=>{
    let controls='';
    if(gm&&kind==='ranged') {
      if(w.acceptsMagazines!==false) {
        const compatible=inv.magazines.filter(m=>m.id===w.magazineId||(!o.weapons.ranged.some(x=>x.magazineId===m.id)&&magazineCompatible(o,w,m)));
        controls='<div class="cp-row"><label>Magazine<select data-weapon-mag="'+index+'"><option value="">Detached</option>'+compatible.map(m=>'<option value="'+esc(m.id)+'" '+(m.id===w.magazineId?'selected':'')+'>'+esc(m.name)+' · '+m.loaded+'/'+m.capacity+'</option>').join('')+'</select></label><button type="button" data-od-action="mount-mag" data-index="'+index+'">Apply magazine</button></div>';
      } else controls='<div class="cp-row"><label>Ammo<select data-reload-kind="'+index+'">'+o.ammunition.filter(a=>w.ammoIds.includes(a.id)).map(a=>'<option value="'+esc(a.id)+'" '+(a.id===w.loadedAmmoId?'selected':'')+'>'+esc(a.name)+' ('+a.quantity+')</option>').join('')+'</select></label><button type="button" data-od-action="reload-weapon" data-index="'+index+'">Reload built-in magazine</button></div>';
    }
    return '<article class="cp-card"><div class="cp-row">'+grip('weapon-'+kind,w.id||String(index))+'<b>'+esc(w.name)+'</b><span class="cp-pill">'+esc(kind==='ranged'?weaponCategoryLabel(w.weaponCategory):kind)+'</span><span class="cp-muted">ACC '+w.accuracy+(kind==='melee'?' · DMG '+w.damage:' · '+(w.acceptsMagazines===false?'Built-in ':'Magazine ')+w.loaded+'/'+w.capacity)+'</span>'+(Object.keys(w.rangeReduction||{}).length?'<span class="cp-muted">'+esc(bonusText({rangeReduction:w.rangeReduction}))+'</span>':'')+empPills(w,true)+descriptionButton(w.name,w.description)+restoreBtn('weapon-'+kind,w.id||String(index),w)+edit('weapon-'+kind,w.id||String(index))+'</div>'+controls+'</article>';
  }));
  const group=(label,html)=>html?`<div class="cp-section-title">${label}</div><div class="cp-list">${html}</div>`:'';
  return `<div class="cp-screen">${gm?'<div class="cp-row"><label class="cp-muted od-emp-shield" title="Added to every electronic module\'s EMP check on this character">EMP shielding <input type="number" min="-99" max="999" step="1" value="'+(o.empShield||0)+'" data-emp-shield aria-label="EMP shielding"></label></div><div class="cp-row"><button type="button" data-od-action="add-item">+ Item</button><button type="button" data-od-action="open-item-pool">Campaign item pool</button></div>':''}${group('Implant abilities',abilities)}${group('Equipped',equippedItems)}${group('Items',items)}${group('Weapons',weapons.join(''))}${group('Ammunition',ammo)}${group('Magazines',mags)}${!equippedItems&&!items&&!ammo&&!mags&&!weapons.length?'<p class="cp-muted">Inventory is empty.</p>':''}</div>`;
}

export function templatesView(library, gm) {
  if(!gm)return "";
  return `<div class="cp-screen cp-templates"><div class="cp-section-title">Character Templates</div><p class="cp-muted">Templates are saved in this browser. Export JSON for backup, or save a library scene to your Owlbear account. Account save opens the Assets folder picker; it creates a snapshot.</p><div class="cp-row"><button type="button" data-od-action="save-template">Save character as template</button><button type="button" data-od-action="export-library">Export JSON</button><button type="button" data-od-action="import-library">Import JSON</button><button type="button" data-od-action="account-save">Save to account</button><button type="button" data-od-action="account-load">Load from account</button></div><div class="cp-list">${library.templates.map(t=>`<article class="cp-card cp-row"><b>${esc(t.name)}</b>${gm?`<button type="button" data-od-action="apply-template" data-id="${esc(t.id)}">Apply to token…</button>`:''}<button type="button" class="secondary" data-od-action="rename-template" data-id="${esc(t.id)}">Rename</button><button type="button" class="secondary" data-od-action="duplicate-template" data-id="${esc(t.id)}">Duplicate</button><button type="button" class="danger" data-od-action="delete-template" data-id="${esc(t.id)}">Remove</button></article>`).join('')||'<p class="cp-muted">No templates saved.</p>'}</div></div>`;
}
