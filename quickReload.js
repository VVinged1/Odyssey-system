import {swapMagazine, magazineCompatible, magazineWeapon} from './inventory.js';
import {reloadMagazine} from './ammunition.js';
// One-click reload for the owner or GM. Pure data operations on a tracker's odyssey data; a throw means nothing is saved.
// Weapon with magazines: a fuller spare magazine is swapped in (the old one returns to the inventory); otherwise the mounted
// magazine is topped up from the ammo reserve. Built-in magazines are topped up from the reserve.
const stocked = (o, ids) => o.ammunition.filter(a => a.quantity > 0 && (!ids || ids.includes(a.id)));
function syncMounted(o, weapon) {
  const mag = o.inventory.magazines.find(m => m.id === weapon.magazineId);
  if (mag) Object.assign(mag, {loaded: weapon.loaded, loadedAmmoId: weapon.loadedAmmoId, capacity: weapon.capacity});
}
const roundsText = w => `${w.loaded}/${w.capacity}`;
export function quickReloadWeapon(o, index, {refillOnly = false} = {}) {
  const weapon = o.weapons.ranged[index];
  if (!weapon) throw new Error('Weapon no longer exists.');
  if (weapon.acceptsMagazines === false) {
    const ammo = (weapon.loaded > 0 && o.ammunition.find(a => a.id === weapon.loadedAmmoId && a.quantity > 0)) || stocked(o, weapon.ammoIds)[0];
    if (weapon.loaded >= weapon.capacity && weapon.capacity > 0) throw new Error(`${weapon.name} is already full.`);
    if (!ammo) throw new Error('No compatible ammunition in the reserve.');
    const before = weapon.loaded;
    reloadMagazine(o, index, ammo.id);
    return `${weapon.name} reloaded: ${before} → ${roundsText(weapon)} (${ammo.name}).`;
  }
  let swapped = '';
  if (!refillOnly) {
    const spare = o.inventory.magazines.filter(m => m.id !== weapon.magazineId && !magazineWeapon(o, m.id) && m.loaded > 0 && magazineCompatible(o, weapon, m)).sort((a, b) => b.loaded - a.loaded)[0];
    if (spare && (!weapon.magazineId || spare.loaded > weapon.loaded)) { swapMagazine(o, index, spare.id); swapped = `Swapped in ${spare.name} (${spare.loaded}/${spare.capacity}). `; }
  }
  if (!weapon.magazineId) throw new Error('No loaded magazine to mount. Fill a magazine first.');
  if (weapon.loaded >= weapon.capacity) {
    if (swapped) return `${weapon.name}: ${swapped.trim()}`;
    throw new Error(`${weapon.name} is already full.`);
  }
  const ammo = (weapon.loaded > 0 && o.ammunition.find(a => a.id === weapon.loadedAmmoId && a.quantity > 0)) || stocked(o, weapon.ammoIds.length ? weapon.ammoIds : null)[0];
  if (!ammo) { if (swapped) return `${weapon.name}: ${swapped.trim()}`; throw new Error('No compatible ammunition in the reserve.'); }
  if (weapon.loaded > 0 && weapon.loadedAmmoId && weapon.loadedAmmoId !== ammo.id) throw new Error('Empty the magazine before changing ammunition.');
  const before = weapon.loaded, count = Math.min(weapon.capacity - weapon.loaded, ammo.quantity);
  weapon.loadedAmmoId = ammo.id; weapon.loaded += count; ammo.quantity -= count;
  if (Array.isArray(weapon.acceptedMagazineIds)) weapon.ammoIds = [ammo.id];
  syncMounted(o, weapon);
  return `${weapon.name} reloaded: ${swapped}${before} → ${roundsText(weapon)} (${ammo.name}).`;
}
export function quickReloadMagazine(o, id) {
  const mag = o.inventory.magazines.find(m => m.id === id);
  if (!mag) throw new Error('Magazine no longer exists.');
  const mounted = o.weapons.ranged.findIndex(w => w.magazineId === id);
  if (mounted >= 0) return quickReloadWeapon(o, mounted, {refillOnly: true});
  if (mag.loaded >= mag.capacity) throw new Error(`${mag.name} is already full.`);
  const ammo = (mag.loaded > 0 && o.ammunition.find(a => a.id === mag.loadedAmmoId && a.quantity > 0)) || (mag.loaded > 0 ? null : stocked(o)[0]);
  if (!ammo) throw new Error('No matching ammunition in the reserve.');
  const before = mag.loaded, count = Math.min(mag.capacity - mag.loaded, ammo.quantity);
  mag.loadedAmmoId = ammo.id; mag.loaded += count; ammo.quantity -= count;
  return `${mag.name} filled: ${before} → ${mag.loaded}/${mag.capacity} (${ammo.name}).`;
}
