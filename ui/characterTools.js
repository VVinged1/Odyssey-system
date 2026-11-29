import {armorPooled} from '../armorPool.js';
import {itemUseRequirement} from '../itemUse.js';
import {installDescriptions} from './descriptions.js';
import {createCampaignPoolStore} from '../campaignPoolStore.js';
import {captureBlueprint,blueprintText,blueprintId,validateBlueprint,poolEntries,parsePoolJSON,exportPool,copyBlueprint,ITEM_POOL_PREFIX,ITEM_POOL_ASSET_KEY,poolFromScenes} from '../itemPool.js';
import {showItemPool} from './itemPoolView.js';
import {itemEditor,skillEditor} from './itemEditor.js';
import {ARMOR_TRAINING,ATTRIBUTES,effectiveOdyssey,reconcileEquipment} from '../characterRules.js';
import {orderRecipients} from '../transfer.js';
import {restoreModule} from '../emp.js';
import {findInventoryEntry,saveInventoryEntry,deleteInventoryEntry} from '../inventory.js';
import {reloadMagazine} from '../ammunition.js';
import {quickReloadWeapon,quickReloadMagazine} from '../quickReload.js';
import { buildText, buildSceneUpload } from '@owlbear-rodeo/sdk';
import { newId, swapMagazine, fillMagazine, emptyMagazine, setMagazineRounds, equipItem, unequipItem, consumeItem } from '../inventory.js';
import { makeTemplate, instantiateTemplate, readLibrary, writeLibrary, emptyLibrary, mergeLibraries, normalizeLibrary, libraryFromScenes, LIBRARY_ITEM_KEY, LIBRARY_STORAGE_KEY } from '../profiles.js';
import { inventoryView, templatesView, esc } from './characterView.js';

// A dialog lives outside the character panel so scene refreshes cannot destroy its draft.
export function formDialog(title, fields, {danger = false, message = '', onChange, submitLabel = 'Save'} = {}) {
  const dialog = document.createElement('dialog'); dialog.className='od-dialog';
  dialog.innerHTML=`<form><h2>${esc(title)}</h2>${message?`<p>${esc(message)}</p>`:''}${fields.map(f=>`<label>${esc(f.label)}${f.options?`<select name="${esc(f.name)}" ${f.required?'required':''}>${f.options.map(([v,l])=>`<option value="${esc(v)}" ${v===f.value?'selected':''}>${esc(l)}</option>`).join('')}</select>`:f.type==='textarea'?`<textarea name="${esc(f.name)}" maxlength="2000">${esc(f.value)}</textarea>`:`<input name="${esc(f.name)}" type="${esc(f.type||'text')}" value="${esc(f.value ?? '')}" ${f.required?'required':''} ${f.type==='number'?`min="${f.min ?? 0}" max="${f.max ?? 999999}" step="1"`:'maxlength="120"'}>`}</label>`).join('')}<div class="cp-row"><button type="button" data-cancel>Cancel</button><button type="submit" class="${danger?'danger':''}">${danger?'Apply':esc(submitLabel)}</button></div></form>`;
  document.body.append(dialog);
  if(onChange)dialog.querySelector('form').addEventListener('change',event=>onChange(event.target.form,event));
  return new Promise(resolve=>{
    let done=false; const finish=value=>{if(done)return;done=true;dialog.close();dialog.remove();resolve(value);};
    dialog.querySelector('[data-cancel]').onclick=()=>finish(null);
    dialog.addEventListener('cancel',e=>{e.preventDefault();finish(null);});
    dialog.querySelector('form').addEventListener('submit',e=>{e.preventDefault();finish(Object.fromEntries(new FormData(e.target)));});
    dialog.showModal();
  });
}
// Throw preview: where it lands and who is hit; the GM can override the detonation point.
function grenadeDialog(prep, gm, host) {
  const labels = {aimed: 'On the aimed spot', scatter: 'Missed: scattered landing', thrower: 'Dropped at the thrower’s feet', dud: 'Dud: no explosion'};
  const keys = [...new Set([prep.proposed, ...Object.keys(prep.options), 'dud'])];
  const dialog = document.createElement('dialog'); dialog.className = 'od-dialog od-grenade-dialog';
  let key = prep.proposed;
  const outcome = (prep.crit === 'success' ? '🎯 Critical success: damage ×2. ' : prep.crit === 'failure' ? '💀 Critical failure. ' : '') + (prep.rolled ? (prep.success ? 'Throw succeeded.' : 'Throw failed.') : 'No throw check.');
  const draw = () => {
    const chosen = key === 'dud' ? null : prep.options[key], list = chosen?.entries || [];
    dialog.innerHTML = '<form><h2>Throw ' + esc(prep.itemName) + '</h2>'
      + '<p>' + esc(outcome) + ' Distance ' + prep.distance + ' m · blast ' + prep.radius + ' m.</p>'
      + (prep.rolls ? '<p class="cp-muted">' + esc(prep.rolls) + '</p>' : '')
      + (gm ? '<label>Detonation<select name="option">' + keys.map(k => '<option value="' + k + '" ' + (k === key ? 'selected' : '') + '>' + esc(labels[k]) + (k === prep.proposed ? ' · rolled' : '') + '</option>').join('') + '</select></label>' : '<p>' + esc(labels[key]) + '.</p>')
      + '<div class="cp-section-title">' + (list.length ? 'In the blast' + (gm ? ' · ticked = hit' : '') : 'Nobody is in the blast') + '</div>'
      + list.map(a => '<label class="od-hit"><input type="checkbox" name="hit" value="' + esc(a.id) + '" ' + (a.covered ? '' : 'checked') + (gm ? '' : ' disabled') + '><span><b>' + esc(a.name) + '</b><br><span class="cp-muted">' + a.meters + ' m · ' + Math.round((a.factor || 1) * 100) + '% of damage and effect' + (prep.crit === 'success' ? ' · damage ×2' : '') + (a.covered ? ' · behind a wall, not hit' : '') + (gm ? ' · tick to change' : '') + '</span></span></label>').join('')
      + '<div class="cp-row"><button type="submit">Detonate</button><button type="button" class="secondary" data-cancel>Cancel</button></div></form>';
    void host.showBlast(chosen?.center, prep.radius);
  };
  return new Promise(resolve => {
    let done = false; const finish = value => { if (done) return; done = true; void host.clearBlast(); dialog.close(); dialog.remove(); resolve(value); };
    draw(); document.body.append(dialog);
    dialog.addEventListener('change', e => { if (e.target.name === 'option') { key = e.target.value; draw(); dialog.querySelector('[name="option"]')?.focus(); } });
    dialog.addEventListener('click', e => { if (e.target.closest('[data-cancel]')) finish(null); });
    dialog.addEventListener('cancel', e => { e.preventDefault(); finish(null); });
    dialog.addEventListener('submit', e => { e.preventDefault(); finish({option: key, hitIds: [...dialog.querySelectorAll('[name="hit"]:checked')].map(i => i.value)}); });
    dialog.showModal();
  });
}
export function installCharacterTools(host) {
  installDescriptions();
  const { OBR, sanitize, getToken, getRole, canControl, update, refreshOverlay, render, status, download } = host;
  let library, storageError='';
  try { library=readLibrary(window.localStorage,sanitize); } catch(e) { library=emptyLibrary();storageError=e.message; }
  let poolMetadata={},catalog={entries:[],errors:0},poolDialog=null,scanTimer=null,scanPromise=null,scanFingerprint='',scanWarning='',poolWarning='',scanRetryAt=0;
  const knownBlueprintIds=new Map();
  const refreshPool=(metadata,warning=poolWarning)=>{poolMetadata=metadata||{};poolWarning=warning;catalog={...poolEntries(poolMetadata),warning:[poolWarning,scanWarning].filter(Boolean).join(' ')};poolDialog?.refresh();render();};
  const requirePoolGM=async()=>{if(getRole()!=='GM'||await OBR.player.getRole()!=='GM')throw new Error('Only the GM can edit the campaign item pool.');};
  const poolStore=createCampaignPoolStore({room:OBR.room,scene:OBR.scene,storage:window.localStorage,roomId:OBR.room.id,requireGM:requirePoolGM,canSync:()=>getRole()==='GM',onChange:refreshPool});
  const readPool=()=>poolStore.read();
  const putBlueprints=async(blueprints,automatic=false)=>{
    await requirePoolGM();const metadata=await readPool(),patch={};let count=Object.entries(metadata).filter(([key,value])=>key.startsWith(ITEM_POOL_PREFIX)&&value&&!value.deleted).length;
    for(const blueprint of blueprints) {
      validateBlueprint(blueprint);const text=blueprintText(blueprint);let id=knownBlueprintIds.get(text);if(!id){id=await blueprintId(blueprint);knownBlueprintIds.set(text,id);}
      const key=ITEM_POOL_PREFIX+id;if(metadata[key]&&(automatic||!metadata[key].deleted))continue;if(Object.hasOwn(patch,key))continue;
      if((!metadata[key]||metadata[key].deleted)&&++count>2000)throw new Error('Campaign item pool is full. Export a backup and remove unused definitions.');patch[key]={blueprint};
    }
    await requirePoolGM();if(Object.keys(patch).length)await poolStore.write(patch);await readPool();
  };
  const importBlueprints=async blueprints=>{const clean=blueprints.map(raw=>{const t=sanitize({}),id=newId();copyBlueprint(t,raw,1,id);return captureBlueprint(sanitize(t),raw.type,id);});await putBlueprints(clean);};
  const scanPool=(force=false)=>{
    if(force){scanFingerprint='';scanRetryAt=0;}
    if(getRole()!=='GM')return Promise.resolve();if(scanPromise)return scanPromise;
    scanPromise=(async()=>{
    try {
      let tokens=host.getTokens();const issues=[];try{if(host.getPoolTokens)tokens=await host.getPoolTokens();}catch(e){issues.push('Scene reload failed: '+e.message);}
      const candidates=new Map();for(const token of tokens) {try{
        const t=host.tracker(token),o=t.odyssey;
        const entries=[...o.inventory.items.map(i=>['item',i.id]),...o.inventory.magazines.map(i=>['magazine',i.id]),...o.ammunition.map(i=>['ammo',i.id]),...['melee','ranged'].flatMap(kind=>o.weapons[kind].map(i=>['weapon-'+kind,i.id]))];
        for(const [type,id]of entries){try{const blueprint=captureBlueprint(t,type,id);validateBlueprint(blueprint);candidates.set(blueprintText(blueprint),blueprint);}catch(e){issues.push((token.name||'Character')+': '+e.message);}}
      }catch(e){issues.push((token.name||'Character')+': '+e.message);}}
      const nextWarning=issues.length?'Some items could not be recovered: '+issues.slice(0,3).join('; '):'';if(nextWarning!==scanWarning){scanWarning=nextWarning;refreshPool(poolStore.metadata());}
      const fingerprint=[...candidates.keys()].sort().join('\n');if(fingerprint===scanFingerprint)return;
      await putBlueprints([...candidates.values()],true);scanFingerprint=fingerprint;
    } catch(e){scanFingerprint='';scanRetryAt=Date.now()+30000;scanWarning='Item pool: '+e.message;refreshPool(poolStore.metadata());status(scanWarning,'error');}
    })().finally(()=>{scanPromise=null;});return scanPromise;
  };
  const schedulePoolScan=()=>{if(getRole()!=='GM'||scanTimer||Date.now()<scanRetryAt)return;scanTimer=setTimeout(()=>{scanTimer=null;void scanPool();},400);};
  void readPool().catch(e=>status('Item pool: '+e.message,'error'));
  let busy=false;
  const saveLibrary=next=>{if(getRole()!=='GM')throw new Error('Only the GM can edit templates.');writeLibrary(window.localStorage,next);library=next;storageError='';render();};
  const check=(id,gm=false)=>{
    const token=getToken(id);
    if(!token||!canControl(token)||(gm&&getRole()!=='GM')) throw new Error(gm?'Only the GM can perform this action.':'You cannot control this character.');
    return token;
  };
  const mutate=async(id,fn,gm=false)=>{
    check(id,gm);
    await update(id,current=>{check(id,gm);const next=structuredClone(current);fn(next);return next;});
    await refreshOverlay(id);render();
  };
  const readSelect=(root,attribute,value)=>Array.from(root.querySelectorAll(`[${attribute}]`)).find(e=>e.getAttribute(attribute)===String(value))?.value || '';
  // Everyone this character may give to, nearest first. Empty when the panel is read-only.
  const recipientsFor=source=>{
    if(!source||!canControl(source)||host.tracker(source).odyssey.vehicle?.enabled)return [];
    return orderRecipients(source,host.getTokens().filter(t=>t.id!==source.id&&(getRole()==='GM'||t.visible!==false)&&!host.tracker(t).odyssey.vehicle?.enabled));
  };
  // Called when an entry is dropped on a character. Stacks ask only for the quantity.
  async function giveFlow(tokenId,type,id,target) {
    const token=check(tokenId),entry=findInventoryEntry(host.tracker(token),type,id);if(!entry)throw new Error('Item no longer exists.');
    const max=type==='ammo'||type==='item'?Number(entry.quantity)||0:1;if(max<1)throw new Error('Nothing to give.');
    const to=recipientsFor(token).find(t=>t.id===target);if(!to)throw new Error('Choose a character.');
    let quantity=1;
    if(max>1) {
      const value=await formDialog('Give '+entry.name+' → '+(to.name||to.id),[{name:'quantity',label:'Quantity (1–'+max+')',type:'number',min:1,max,value:1,required:true}],{submitLabel:'Give'});if(!value)return;
      quantity=Number(value.quantity);
    }
    const result=await host.transferEntry(tokenId,target,type,id,quantity);status(result.summary,'success');
  }
  // Pointer-based drag from the grip handle: works with mouse, pen and touch (the handle opts out of scrolling).
  let dragging=false;
  function startDrag(grip,event) {
    if(dragging||busy||(event.pointerType==='mouse'&&event.button!==0))return;
    const tokenId=grip.closest('#selectedTokenPanel')?.dataset.tokenId||host.getToken()?.id,type=grip.dataset.giveDrag,id=grip.dataset.id;if(!tokenId)return;
    event.preventDefault();dragging=true;
    const startX=event.clientX,startY=event.clientY,label=grip.closest('.cp-card')?.querySelector('b')?.textContent||'Item';
    let ghost=null,bar=null,over=null,moved=false,frame=0,lastX=startX,lastY=startY;
    const chipAt=(x,y)=>document.elementFromPoint(x,y)?.closest?.('[data-give-target]')||null;
    // Re-applied every frame so highlighting survives any re-render.
    const mark=chip=>{if(chip!==over)over?.classList.remove('is-over');over=chip;over?.classList.add('is-over');};
    const refresh=()=>{if(!moved)return;mark(chipAt(lastX,lastY));frame=requestAnimationFrame(refresh);};
    const move=e=>{
      lastX=e.clientX;lastY=e.clientY;
      if(!moved){if(Math.hypot(e.clientX-startX,e.clientY-startY)<6)return;moved=true;ghost=document.createElement('div');ghost.className='od-drag-ghost';ghost.textContent=label;document.body.append(ghost);
        // Drop targets exist only while dragging, pinned to the bottom of the view so they never cover the inventory.
        bar=document.createElement('div');bar.className='od-give-overlay';bar.innerHTML='<span class="cp-muted">Drop on a character to give “'+esc(label)+'”</span>'+recipientsFor(host.getToken(tokenId)).map(t=>'<span class="od-give-chip" data-give-target="'+esc(t.id)+'">'+esc(t.name||t.id)+'</span>').join('');document.body.append(bar);document.body.classList.add('od-giving');frame=requestAnimationFrame(refresh);}
      ghost.style.transform='translate('+(e.clientX+12)+'px,'+(e.clientY+12)+'px)';mark(chipAt(e.clientX,e.clientY));
    };
    const cleanup=()=>{cancelAnimationFrame(frame);window.removeEventListener('pointermove',move);window.removeEventListener('pointerup',up);window.removeEventListener('pointercancel',cancel);window.removeEventListener('keydown',key);ghost?.remove();bar?.remove();over?.classList.remove('is-over');document.body.classList.remove('od-giving');dragging=false;};
    const cancel=()=>cleanup();
    const key=e=>{if(e.key==='Escape')cleanup();};
    const up=e=>{
      const target=moved?chipAt(e.clientX,e.clientY)?.dataset.giveTarget:'';cleanup();
      if(moved){const block=ev=>{ev.stopPropagation();ev.preventDefault();};window.addEventListener('click',block,{capture:true,once:true});setTimeout(()=>window.removeEventListener('click',block,true),60);} // a finished drag is not a click on the card
      if(!target)return;
      busy=true;giveFlow(tokenId,type,id,target).catch(error=>status(error.message,'error')).finally(()=>{busy=false;render();});
    };
    window.addEventListener('pointermove',move);window.addEventListener('pointerup',up);window.addEventListener('pointercancel',cancel);window.addEventListener('keydown',key);
  }
  document.addEventListener('pointerdown',event=>{const grip=event.target.closest?.('[data-give-drag]');if(grip)startDrag(grip,event);});
  async function handle(action,node) {
    if(action==='move-undo'||action==='move-restore'){const id=node.closest('#selectedTokenPanel')?.dataset.tokenId||host.getToken()?.id;if(!id)return;if(action==='move-undo')await host.undoMove(id);else{await host.restoreMovement(id);status('Movement restored.','success');}return;}
    if(action==='vehicle-toggle'||action==='vehicle-enter'||action==='vehicle-exit'){
      const vehicle=getToken(),data=vehicle&&host.tracker(vehicle);if(!vehicle||vehicle.visible===false&&getRole()!=='GM')throw Error('Vehicle is unavailable.');
      if(action==='vehicle-toggle'){if(getRole()!=='GM')throw Error('Only the GM can configure vehicles.');if(data.odyssey.vehicle?.pilotTokenId)throw Error('Exit the vehicle before changing its type.');await host.setVehicle(vehicle.id,!data.odyssey.vehicle?.enabled);}
      else if(action==='vehicle-exit')await host.setVehicle(vehicle.id,true,'');
      else{const tokens=host.getTokens(),choices=tokens.filter(t=>t.id!==vehicle.id&&canControl(t)&&!host.tracker(t).odyssey.vehicle?.enabled&&!tokens.some(v=>host.tracker(v).odyssey.vehicle?.pilotTokenId===t.id));const value=await formDialog('Enter vehicle',[{name:'pilot',label:'Driver / pilot',value:'',required:true,options:[['','Choose character'],...choices.map(t=>[t.id,t.name||t.id])]}],{submitLabel:'Enter',message:'Vehicle body, items and weapons stay on this token. Characteristics and skill rolls use the driver.'});if(!value)return;await host.setVehicle(vehicle.id,true,value.pilot);}
      status('Vehicle updated.','success');return;
    }
    const token=check(); const tokenId=token.id, panel=node.closest('#selectedTokenPanel'), id=node.dataset.id;
    const gmActions=['add-item','edit-item','delete-item','add-mag','fill-mag','set-mag-rounds','empty-mag','delete-mag','mount-mag','apply-template'];
    if(action==='open-item-pool')check(tokenId,true);
    if(gmActions.includes(action)||action.includes('template')||action.includes('library')||action.startsWith('account-')) check(tokenId,true);
    if(action==='activate-implant'){await host.activateAbility(tokenId,id,node.dataset.abilityId);status('Implant bonuses activated.','success');return;}
    if(action==='implant-attack'){host.selectImplantAttack(tokenId,node.dataset.key);status('Implant attack selected. Choose a target in Attack.','success');return;}
    if(action==='add-item'||action==='edit-entry'||action==='duplicate-entry') {
      check(tokenId,true);const t=host.tracker(token),o=t.odyssey,type=node.dataset.entryType||'item';
      const source=action==='add-item'?null:findInventoryEntry(t,type,id);
      if(action!=='add-item'&&!source)throw new Error('Item no longer exists.');
      // Duplicate: the editor opens as a NEW entry prefilled from the source (unequipped, undamaged, online, not loaded into a weapon).
      const duplicateOf=e=>{const c=structuredClone(e);delete c.id;return {...c,name:(c.name||'Item')+' copy',...(c.kind?{quantity:1,equippedPart:'',previousArmor:0,criticalDamage:0,hpDamage:0,offline:'',offlineNote:'',legacyEquipment:false}:{}),...(type==='ammo'?{quantity:0}:{}),...(type==='magazine'?{quantity:1}:{}),...(type.startsWith('weapon-')?{magazineId:'',hpDamage:0,offline:'',offlineNote:'',...(c.acceptsMagazines!==false?{loaded:0,loadedAmmoId:''}:{})}:{})};};
      const existing=action==='duplicate-entry'?duplicateOf(source):source;
      const kind=type.startsWith('weapon-')?'weapon':type==='item'?(['item','tool'].includes(existing?.kind)?'resource':existing?.kind==='medical'?'consumable':existing?.kind||'resource'):type;
      const values=await itemEditor({existing:{...existing,...(type.startsWith('weapon-')?{weaponKind:type.slice(7)}:{})},type:kind,skills:Object.entries(o.skills).map(([k])=>[k,o.skillLabels[k]||k,o.skillCategories[k]]),parts:Object.entries(t.body).map(([k,p])=>[k,p.label||k]),ammunition:o.ammunition,magazines:o.inventory.magazines});if(!values)return;
      if(values.openPool)return handle('open-item-pool',node);
      const entryId=action==='edit-entry'?existing.id:newId(),entryType=values.kind==='weapon'?'weapon-'+values.weaponKind:['ammo','magazine'].includes(values.kind)?values.kind:'item';let blueprint;
      await mutate(tokenId,t=>{saveInventoryEntry(t,action==='edit-entry'?{type,id}:null,values,entryId);blueprint=captureBlueprint(sanitize(t),entryType,entryId);},true);
      try{await putBlueprints([blueprint]);}catch(e){throw new Error('Item saved on character; campaign pool was not updated: '+e.message);}
    } else if(action==='open-item-pool') {
      await requirePoolGM();await readPool();await scanPool(true);await readPool();
      poolDialog=showItemPool({getCatalog:()=>catalog,character:token.name||'Character',
        onRefresh:async()=>{await readPool();await scanPool(true);await readPool();},
        onGive:async entryId=>{
          const entry=catalog.entries.find(e=>e.id===entryId);if(!entry)throw new Error('Item definition no longer exists.');
          const value=await formDialog('Give '+entry.blueprint.values.name,[{name:'quantity',label:'Quantity',type:'number',min:1,max:entry.blueprint.type==='ammo'?999999:entry.blueprint.type.startsWith('weapon-')?20:1000,value:1}]);if(!value)return false;
          const copyId=newId();await mutate(tokenId,t=>copyBlueprint(t,entry.blueprint,Number(value.quantity),copyId),true);return true;
        },
        onDelete:async entryId=>{if(!await formDialog('Remove from campaign pool?',[],{danger:true,message:'Existing items on characters are kept.'}))return false;await requirePoolGM();await poolStore.write({[ITEM_POOL_PREFIX+entryId]:{deleted:true}});await readPool();return true;},
        onAccountSave:async()=>{await requirePoolGM();await readPool();if(!catalog.entries.length)throw Error('No item definitions to save.');const items=catalog.entries.map(entry=>buildText().name(entry.blueprint.values.name).plainText(entry.blueprint.values.name).position({x:0,y:0}).metadata({[ITEM_POOL_ASSET_KEY]:exportPool([entry])}).build());await OBR.assets.uploadScenes([buildSceneUpload().name('Odyssey Item Pool').items(items).build()],true);return {message:'Assets folder picker closed. Verify the item-pool snapshot in your Owlbear account.'};},
        onAccountLoad:async()=>{await requirePoolGM();const scenes=await OBR.assets.downloadScenes(true,'Odyssey Item Pool');if(!scenes?.length)return false;await importBlueprints(poolFromScenes(scenes));return {message:'Item pool library loaded.'};},
        onExport:async()=>{await requirePoolGM();download('odyssey-item-pool.json',JSON.stringify(exportPool(catalog.entries),null,2));},
        onImport:()=>new Promise((resolve,reject)=>{
          const input=document.createElement('input');input.type='file';input.accept='.json,application/json';input.addEventListener('cancel',()=>resolve(false));
          input.onchange=async()=>{try{const file=input.files?.[0];if(!file){resolve(false);return;}if(file.size>4*1024*1024)throw new Error('Item pool JSON must be under 4 MB.');await requirePoolGM();await importBlueprints(parsePoolJSON(JSON.parse(await file.text())));resolve(true);}catch(e){reject(e);}};input.click();
        }),
      });await poolDialog.closed;poolDialog=null;
    } else if(action==='delete-entry') {
      check(tokenId,true);if(!await formDialog('Remove item?',[],{danger:true,message:'Remove this item from this token?'}))return;
      await mutate(tokenId,t=>deleteInventoryEntry(t,node.dataset.entryType,id),true);
    } else if(action==='add-skill'||action==='edit-skill') {
      check(tokenId,true);if(host.getEffective?.(token).pilot)throw Error('Edit skills on the driver character token.');const key=node.dataset.skill,o=host.tracker(token).odyssey;
      const value=await skillEditor(o,key);if(!value)return;
      const skillKey=key||newId();await mutate(tokenId,t=>{
        const d=t.odyssey;if(key&&!Object.hasOwn(d.skills,key))throw new Error('Skill no longer exists.');
        if(value.delete){if(['Melee','Parry'].includes(key))throw new Error('Core combat skill cannot be removed.');for(const field of ['skills','skillLabels','skillCategories','skillStrengthBonuses','skillPerks','skillDescriptions','skillPerkDescriptions','skillRangeReduction'])delete d[field][key];return;}
        d.skills[skillKey]=value.level;d.skillLabels[skillKey]=value.name;d.skillCategories[skillKey]=value.category;d.skillStrengthBonuses[skillKey]=value.strength;d.skillPerks[skillKey]=value.perks;d.skillDescriptions[skillKey]=value.description;d.skillPerkDescriptions[skillKey]=value.perkDescriptions;d.skillRangeReduction??={};d.skillRangeReduction[skillKey]=value.rangeReduction;
      },true);
    } else if(action==='edit-training') {
      check(tokenId,true);const o=host.tracker(token).odyssey;
      const value=await formDialog('Armor training',Object.entries(ARMOR_TRAINING).map(([key,label])=>({name:key,label,type:'number',min:0,max:1,value:o.skills[key]||0})));if(!value)return;
      await mutate(tokenId,t=>{for(const key of Object.keys(ARMOR_TRAINING))t.odyssey.skills[key]=Number(value[key])>=1?1:0;},true);
    } else if(action==='remove-effect') {
      await mutate(tokenId,t=>{t.odyssey.effects=t.odyssey.effects.filter(e=>e.id!==id);},true);
    } else if(action==='use-item') {
      const item=host.tracker(token).odyssey.inventory.items.find(i=>i.id===id);if(!item)throw new Error('Item no longer exists.');
      const targets=host.getTokens().filter(t=>getRole()==='GM'||t.visible!==false);
      const partsFor=target=>Object.entries(host.tracker(target).body).filter(([,p])=>getRole()==='GM'||!p.hidden).map(([k,p])=>[k,p.label||k]);
      const fields=[{name:'target',label:'Target',value:'',options:[['','Self'],...targets.filter(t=>t.id!==tokenId).map(t=>[t.id,t.name||t.id])]}];
      const repairOptions=target=>host.tracker(target).odyssey.inventory.items.filter(i=>armorPooled(i)&&i.quantity>0&&i.criticalDamage>0&&(getRole()==='GM'||!i.equippedPart||!host.tracker(target).body[i.equippedPart]?.hidden)).map(i=>[i.id,i.name+' · CD '+(i.criticalMax-i.criticalDamage)+'/'+i.criticalMax+(i.equippedPart?' · equipped':' · inventory')]);
      if(item.subtype==='repairkit')fields.push({name:'gear',label:'Armor in inventory',options:[['','Choose damaged armor'],...repairOptions(token)]});
      else if(item.subtype!=='stim')fields.push({name:'part',label:'Body part',options:partsFor(token)});
      const value=await formDialog('Use '+item.name,fields,{submitLabel:'Use item',onChange:(form,event)=>{
        if(event.target.name!=='target')return;
        if(form.elements.gear){const target=host.getToken(form.elements.target.value||tokenId);form.elements.gear.innerHTML='<option value="">Choose damaged armor</option>'+(target?repairOptions(target).map(([key,label])=>'<option value="'+esc(key)+'">'+esc(label)+'</option>').join(''):'');return;}
        if(!form.elements.part)return;
        const target=host.getToken(form.elements.target.value||tokenId);form.elements.part.innerHTML=target?partsFor(target).map(([key,label])=>'<option value="'+esc(key)+'">'+esc(label)+'</option>').join(''):'';
      }});if(!value)return;
      check(tokenId);const target=host.getToken(value.target||tokenId);if(!target)throw new Error('Target no longer exists.');
      const currentItem=host.tracker(check(tokenId)).odyssey.inventory.items.find(row=>row.id===id);if(!currentItem)throw Error('Item no longer exists.');
      const useOdyssey=host.getEffective?host.getEffective(check(tokenId)):effectiveOdyssey(host.tracker(check(tokenId)).odyssey),requirement=itemUseRequirement(useOdyssey,currentItem);let attribute='';
      if(requirement.mode==='attribute'){
        const choice=await formDialog('Use '+currentItem.name+' · choose characteristic',[{name:'attribute',label:'Characteristic',value:'',required:true,options:[['','Choose a characteristic'],...ATTRIBUTES.map(key=>[key,key+' ('+(useOdyssey.attributes[key]||0)+')'])]}],{submitLabel:'Roll and use',message:'Unknown skill: '+requirement.skill+'. First pass a characteristic check, then d100 vs d100. A failed check spends one item without an effect.'});if(!choice)return;attribute=choice.attribute;
      }
      const result=await host.useItem(tokenId,id,target.id,item.subtype==='repairkit'?value.gear||'':value.part||'',attribute);
      status(result.summary,result.success?'success':'error');return;
    } else if(action==='throw-grenade') {
      const item=host.tracker(token).odyssey.inventory.items.find(i=>i.id===id);if(!item||item.subtype!=='grenade')throw new Error('Grenade no longer exists.');
      if(!(item.blastRadius>0))throw new Error('This grenade has no blast radius. The GM sets it in the item editor.');
      const useOdyssey=host.getEffective?host.getEffective(token):effectiveOdyssey(host.tracker(token).odyssey),requirement=itemUseRequirement(useOdyssey,item);let attribute='';
      if(requirement.mode==='attribute'){
        const choice=await formDialog('Throw '+item.name+' · choose characteristic',[{name:'attribute',label:'Characteristic',value:'',required:true,options:[['','Choose a characteristic'],...ATTRIBUTES.map(key=>[key,key+' ('+(useOdyssey.attributes[key]||0)+')'])]}],{submitLabel:'Pick target spot',message:'Unknown skill: '+requirement.skill+'. First pass a characteristic check, then d100 vs d100.'});if(!choice)return;attribute=choice.attribute;
      }
      const point=await host.pickPoint(tokenId,item.blastRadius);if(!point){await host.clearBlast();status('Throw cancelled; no grenade spent.','info');return;}
      const prep=await host.prepareThrow(tokenId,id,point,attribute);if(!prep){await host.clearBlast();status('Throw cancelled; no grenade spent.','info');return;}
      // Only the GM sees the throw preview (and may override the landing); a player's throw is applied as rolled.
      const decision=getRole()==='GM'?await grenadeDialog(prep,true,host):{option:prep.proposed};if(!decision){status('Throw cancelled; no grenade spent.','info');return;}
      const result=await host.commitThrow(prep,decision);status(result.summary,'success');return;
    } else if(action==='emp-restore') {
      await mutate(tokenId,t=>{restoreModule(t.odyssey,node.dataset.entryType,id,{repair:node.dataset.repair==='1'});reconcileEquipment(t);},true);
    } else if(action==='quick-reload'||action==='quick-reload-mag') {
      let text='';await mutate(tokenId,t=>{text=action==='quick-reload'?quickReloadWeapon(t.odyssey,Number(node.dataset.index)):quickReloadMagazine(t.odyssey,id);});status(text,'success');return;
    } else if(action==='reload-weapon') {
      const index=Number(node.dataset.index),ammoId=readSelect(panel,'data-reload-kind',index);await mutate(tokenId,t=>reloadMagazine(t.odyssey,index,ammoId),true);
    } else if(action==='delete-item') {
      const yes=await formDialog('Remove item?',[],{danger:true,message:'This removes the item from this token.'});if(!yes)return;
      await mutate(tokenId,t=>{unequipItem(t,id);t.odyssey.inventory.items=t.odyssey.inventory.items.filter(i=>i.id!==id);},true);
    } else if(action==='consume') await mutate(tokenId,t=>consumeItem(t,id));
    else if(action==='equip') {const part=readSelect(panel,'data-equip-part',id);await mutate(tokenId,t=>equipItem(t,id,part,getRole()==='GM'));}
    else if(action==='unequip') await mutate(tokenId,t=>unequipItem(t,id,getRole()==='GM'));
    else if(action==='add-mag') {
      const value=await formDialog('New magazine',[{name:'name',label:'Name',required:true,value:'Magazine'},{name:'capacity',label:'Capacity',type:'number',min:1,max:999,value:6}]);if(!value)return;
      const magazine={id:newId(),name:value.name,capacity:Number(value.capacity),loaded:0,loadedAmmoId:''};
      await mutate(tokenId,t=>{if(t.odyssey.inventory.magazines.length>=200)throw new Error('Magazine limit is 200.');t.odyssey.inventory.magazines.push(magazine);},true);
    } else if(action==='set-mag-rounds') {
      const tracker=host.tracker(check(tokenId,true)), o=tracker.odyssey;
      const mag=o.inventory.magazines.find(m=>m.id===id);
      if(!mag)throw new Error('Magazine no longer exists.');
      const weapon=o.weapons.ranged.find(w=>w.magazineId===id);
      const ammo=o.ammunition.filter(a=>!weapon||Array.isArray(weapon.acceptedMagazineIds)||weapon.ammoIds.includes(a.id));
      const value=await formDialog('GM · Set magazine rounds',[
        {name:'rounds',label: 'Rounds (0–'+mag.capacity+')',type:'number',min:0,max:mag.capacity,value:mag.loaded,required:true},
        {name:'ammoId',label:'Ammunition type',value:mag.loadedAmmoId,options:[['','Empty / no ammunition'],...ammo.map(a=>[a.id,a.name])]},
      ],{message:'Direct GM correction. Ammunition reserve is not changed; this is not a reload.'});
      if(!value)return;
      await mutate(tokenId,t=>setMagazineRounds(t.odyssey,id,Number(value.rounds),value.ammoId),true);
    } else if(action==='fill-mag') {const ammoId=readSelect(panel,'data-mag-ammo',id);await mutate(tokenId,t=>fillMagazine(t.odyssey,id,ammoId),true);}
    else if(action==='empty-mag') await mutate(tokenId,t=>emptyMagazine(t.odyssey,id),true);
    else if(action==='delete-mag') await mutate(tokenId,t=>{emptyMagazine(t.odyssey,id);t.odyssey.inventory.magazines=t.odyssey.inventory.magazines.filter(m=>m.id!==id);},true);
    else if(action==='mount-mag') {const index=Number(node.dataset.index),magId=readSelect(panel,'data-weapon-mag',index);await mutate(tokenId,t=>swapMagazine(t.odyssey,index,magId),true);}
    else if(action==='save-template') {
      const value=await formDialog('Save character template',[{name:'name',label:'Template name',required:true,value:token.name||'Character'}],{message:'Saves a healthy character. Owner, target, history and bridge events are excluded.'});if(!value)return;
      if(storageError)throw new Error('Export the unreadable local library before importing a replacement. '+storageError);
      const current=check(tokenId);const template=makeTemplate(value.name,host.tracker(current));saveLibrary(mergeLibraries(library,{...emptyLibrary(),templates:[template]}));
    } else if(action==='export-library') {
      const json=storageError?window.localStorage.getItem(LIBRARY_STORAGE_KEY):JSON.stringify(library,null,2);
      download('odyssey-templates.json',json||'{}');return;
    } else if(action==='import-library') {
      const input=document.createElement('input');input.type='file';input.accept='.json,application/json';
      input.onchange=async()=>{try {const file=input.files?.[0];if(!file)return;if(file.size>4*1024*1024)throw new Error('Library must be under 4 MB.');const incoming=normalizeLibrary(JSON.parse(await file.text()),sanitize);if(storageError){const yes=await formDialog('Replace unreadable library?',[],{danger:true,message:'Export your existing JSON first. This replaces the unreadable local copy.'});if(!yes)return;saveLibrary(incoming);}else saveLibrary(mergeLibraries(library,incoming));status('Template library imported.','success');}catch(e){status(e.message,'error');}};
      input.click();return;
    } else if(action==='apply-template') {
      const template=library.templates.find(t=>t.id===id);if(!template)throw new Error('Template no longer exists.');
      const yes=await formDialog(`Apply ${template.name}?`,[],{danger:true,message:'Replaces body, attributes, skills, weapons and inventory on this token. Destination owner and history are preserved. Saved attack target is cleared.'});if(!yes)return;
      const source=check(tokenId,true), next=instantiateTemplate(host.tracker(source),template,sanitize);
      await mutate(tokenId,t=>{t.enabled=next.enabled;t.minor=next.minor;t.serious=next.serious;t.body=next.body;t.odyssey={...next.odyssey,owner:t.odyssey.owner};},true);
      host.resetDraft?.(tokenId);
    } else if(action==='rename-template'||action==='duplicate-template') {
      const t=library.templates.find(t=>t.id===id);if(!t)throw new Error('Template no longer exists.');
      const value=await formDialog(action==='rename-template'?'Rename template':'Duplicate template',[{name:'name',label:'Name',required:true,value:t.name+(action==='duplicate-template'?' copy':'')}]);if(!value)return;
      const copy={...structuredClone(t),name:value.name.trim(),updatedAt:new Date().toISOString()};
      const next=structuredClone(library);if(action==='duplicate-template'){copy.id=newId();next.templates.push(copy);}else next.templates=next.templates.map(x=>x.id===id?copy:x);
      saveLibrary(normalizeLibrary(next,sanitize));
    } else if(action==='delete-template') {
      const yes=await formDialog('Remove template?',[],{danger:true,message:'Existing characters are unaffected.'});if(!yes)return;
      saveLibrary({...library,templates:library.templates.filter(t=>t.id!==id)});
    } else if(action==='account-save') {
      if(!library.templates.length)throw new Error('Save at least one template first.');
      const items=library.templates.map(t=>buildText().name(t.name).plainText(t.name).position({x:0,y:0}).metadata({[LIBRARY_ITEM_KEY]:{...emptyLibrary(),templates:[t]}}).build());
      await OBR.assets.uploadScenes([buildSceneUpload().name('Odyssey Templates').items(items).build()],true);
      status('Assets folder picker closed. Verify the library snapshot in your Owlbear account.','info');return;
    } else if(action==='account-load') {
      const scenes=await OBR.assets.downloadScenes(true,'Odyssey Templates');if(!scenes?.length)return;
      const incoming=libraryFromScenes(scenes,sanitize);
      if(storageError){const yes=await formDialog('Replace unreadable library?',[],{danger:true,message:'Export your existing JSON before replacing it with the account snapshot.'});if(!yes)return;saveLibrary(incoming);}else saveLibrary(mergeLibraries(library,incoming));
    }
    status('Saved.','success');
  }
  document.addEventListener('click',event=>{
    const node=event.target.closest?.('[data-od-action]');
    if(node?.matches('.od-item-usable')){const inner=event.target.closest('button,select,input,label,summary,a,.od-grip,[data-description-title]');if(inner&&inner!==node)return;} // description / grip clicks inside a usable card are not "use"
    if(!node||node.disabled||node.getAttribute('aria-disabled')==='true'||busy)return;
    busy=true;document.querySelectorAll('[data-od-action]').forEach(e=>{if(e instanceof HTMLButtonElement)e.disabled=true;else if(e.matches('.od-item-usable'))e.setAttribute('aria-disabled','true');});
    handle(node.dataset.odAction,node).catch(e=>status(e.message,'error')).finally(()=>{busy=false;render();if(node.isConnected){node.disabled=false;if(node.matches('.od-item-usable')&&!node.classList.contains('is-empty'))node.removeAttribute('aria-disabled');}});
  });
  // Character-wide EMP shielding (GM): added to every electronic module's check.
  document.addEventListener('change',event=>{
    const input=event.target.closest?.('[data-emp-shield]');if(!input)return;
    const tokenId=input.closest('#selectedTokenPanel')?.dataset.tokenId||host.getToken()?.id;if(!tokenId)return;
    const value=Math.max(-99,Math.min(999,Math.trunc(Number(input.value)||0)));
    mutate(tokenId,t=>{t.odyssey.empShield=value;},true).catch(error=>status(error.message,'error'));
  });
  // GM: correct what a character has spent this turn; toggle free moves for the GM's own client.
  document.addEventListener('change',event=>{
    const spent=event.target.closest?.('[data-move-spent]');
    if(spent){const id=spent.closest('#selectedTokenPanel')?.dataset.tokenId||host.getToken()?.id;if(id)host.setMovementSpent(id,Number(spent.value)||0).catch(error=>status(error.message,'error'));return;}
    const free=event.target.closest?.('[data-move-free]');if(free)host.setFreeMove?.(free.checked);
  });
  // Usable item cards behave like buttons for the keyboard.
  document.addEventListener('keydown',event=>{if((event.key==='Enter'||event.key===' ')&&event.target.matches?.('.od-item-usable[data-od-action]')){event.preventDefault();event.target.click();}});
  const reload=()=>{try {library=readLibrary(window.localStorage,sanitize);storageError='';render();}catch(e){storageError=e.message;render();}};
  window.addEventListener('storage',event=>{if(event.key===LIBRARY_STORAGE_KEY)reload();});
  const disabledWhileBusy=html=>busy?html.replaceAll('<button ', '<button disabled ').replaceAll('<select ', '<select disabled ').replaceAll('<input ', '<input disabled ').replaceAll('<article class="cp-card od-item-usable"','<article aria-disabled="true" class="cp-card od-item-usable"'):html;
  return {renderVehicle:token=>{
      const vehicle=host.tracker(token).odyssey.vehicle;if(!vehicle?.enabled&&getRole()!=='GM')return '';
      const driver=vehicle?.pilotTokenId&&getToken(vehicle.pilotTokenId),canExit=getRole()==='GM'||driver&&canControl(driver);
      return '<div class="cp-screen cp-row od-vehicle"><span class="cp-section-title">Vehicle</span>'+(vehicle?.enabled?(vehicle.pilotTokenId?'<span class="cp-pill">Driver: '+esc(driver?.name||'Unavailable')+'</span>'+(canExit?'<button type="button" data-od-action="vehicle-exit" title="Exit vehicle">Exit vehicle</button>':''):'<span class="cp-muted">No driver</span><button type="button" data-od-action="vehicle-enter" title="Enter vehicle">Enter vehicle</button>'):'')+(getRole()==='GM'?'<button type="button" data-od-action="vehicle-toggle" title="'+(vehicle?.enabled?'Make ordinary character':'Mark as vehicle')+'">'+(vehicle?.enabled?'Make ordinary character':'Mark as vehicle')+'</button>':'')+'</div>';
    },syncPool:schedulePoolScan,isBusy:()=>busy,renderInventory:tracker=>disabledWhileBusy(inventoryView(tracker,getRole()==='GM',recipientsFor(host.getToken()))),renderTemplates:()=>getRole()!=='GM'?'':disabledWhileBusy(`${storageError?`<p class="cp-banner err">Local library could not be read: ${esc(storageError)}. Export JSON before replacing it.</p>`:''}${templatesView(library,getRole()==='GM')}`)};
}
