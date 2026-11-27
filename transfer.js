import {newId, normalizeInventory} from './inventory.js';
// Moves one inventory entry from a character's tracker data to another's.
// Pure data operation on in-memory tracker copies. A throw means the caller must not
// persist either side, so a rejected transfer never leaves a half-moved entry.
export const TRANSFERABLE_TYPES = ['item', 'ammo', 'magazine', 'weapon-melee', 'weapon-ranged'];
const sameAmmo = (a, b) => a.name === b.name && a.damage === b.damage && a.penetration === b.penetration && (a.description || '') === (b.description || '');

// Ammo ids are per character, so a moved magazine/weapon points at the matching
// ammo type on the receiver (created with 0 rounds when the receiver lacks it).
function ammoFor(from, to, ammoId) {
  const source = from.ammunition.find(a => a.id === ammoId);
  if (!source) return '';
  let found = to.ammunition.find(a => sameAmmo(a, source));
  if (!found) {
    if (to.ammunition.length >= 200) throw new Error('Receiver has too many ammo types.');
    found = {...structuredClone(source), id: newId(), quantity: 0};
    to.ammunition.push(found);
  }
  return found.id;
}
const uniqueName = (taken, name) => {
  if (!taken.has(name)) return name;
  for (let n = 2; ; n++) { const next = `${name} (${n})`; if (!taken.has(next)) return next; }
};
function dropMagazineRefs(o, id) {
  const removed = o.inventory.magazines.find(m => m.id === id);
  const replacement = removed && o.inventory.magazines.find(m => m.id !== id && m.name === removed.name && m.capacity === removed.capacity);
  o.inventory.magazines = o.inventory.magazines.filter(m => m.id !== id);
  for (const w of o.weapons.ranged) if (Array.isArray(w.acceptedMagazineIds)) w.acceptedMagazineIds = [...new Set(w.acceptedMagazineIds.flatMap(m => m === id ? replacement ? [replacement.id] : [] : [m]))];
}
const takeMagazine = (from, to, mag) => {
  const copy = {...structuredClone(mag), id: newId(), loadedAmmoId: mag.loaded ? ammoFor(from, to, mag.loadedAmmoId) : ''};
  if (!copy.loadedAmmoId) copy.loaded = 0;
  return copy;
};

export function transferEntry(source, target, type, id, quantity = 1) {
  if (!source || !target || source === target) throw new Error('Choose a different character.');
  if (!TRANSFERABLE_TYPES.includes(type)) throw new Error('This entry cannot be transferred.');
  const from = source.odyssey, to = target.odyssey;
  if (from.vehicle?.enabled || to.vehicle?.enabled) throw new Error('Vehicles cannot give or receive items.');
  quantity = Number(quantity);
  if (!Number.isInteger(quantity) || quantity < 1) throw new Error('Quantity must be a whole number of at least 1.');

  if (type === 'item') {
    const item = from.inventory.items.find(i => i.id === id);
    if (!item) throw new Error('Item no longer exists.');
    if (item.equippedPart) throw new Error('Unequip the item before giving it away.');
    if (quantity > item.quantity) throw new Error('Not enough units to give.');
    if (to.inventory.items.length >= 1000) throw new Error('Receiver inventory is full.');
    const newItemId = newId();
    to.inventory.items.push({...structuredClone(item), id: newItemId, quantity, equippedPart: '', previousArmor: 0, legacyEquipment: false});
    item.quantity -= quantity;
    if (!item.quantity) from.inventory.items = from.inventory.items.filter(i => i !== item);
    to.inventory = normalizeInventory(to.inventory, to.weapons.ranged, newItemId, to.skillLabels);
    return {name: item.name, quantity};
  }
  if (type === 'ammo') {
    const ammo = from.ammunition.find(a => a.id === id);
    if (!ammo) throw new Error('Ammunition no longer exists.');
    if (quantity > ammo.quantity) throw new Error('Not enough rounds in reserve.');
    const receiverId = ammoFor(from, to, id), receiver = to.ammunition.find(a => a.id === receiverId);
    if (receiver.quantity + quantity > 999999) throw new Error('Receiver ammo reserve is full.');
    receiver.quantity += quantity; ammo.quantity -= quantity;
    return {name: ammo.name, quantity};
  }
  if (type === 'magazine') {
    const mag = from.inventory.magazines.find(m => m.id === id);
    if (!mag) throw new Error('Magazine no longer exists.');
    if (from.weapons.ranged.some(w => w.magazineId === id)) throw new Error('Detach the magazine from its weapon first.');
    if (to.inventory.magazines.length >= 1000) throw new Error('Receiver magazine limit reached.');
    to.inventory.magazines.push(takeMagazine(from, to, mag));
    dropMagazineRefs(from, id);
    return {name: mag.name, quantity: 1};
  }
  // Weapons: a mounted magazine travels with its weapon so rounds are never lost.
  const kind = type.slice(7), index = from.weapons[kind].findIndex((w, i) => (w.id || String(i)) === id);
  if (index < 0) throw new Error('Weapon no longer exists.');
  if (to.weapons[kind].length >= 20) throw new Error('Receiver weapon limit is 20 per type.');
  const weapon = from.weapons[kind][index], copy = structuredClone(weapon);
  copy.id = newId();
  copy.name = uniqueName(new Set([...to.weapons.melee, ...to.weapons.ranged].map(w => w.name)), weapon.name);
  if (kind === 'ranged') {
    const mag = weapon.acceptsMagazines === false ? null : from.inventory.magazines.find(m => m.id === weapon.magazineId);
    if (mag && to.inventory.magazines.length >= 1000) throw new Error('Receiver magazine limit reached.');
    copy.ammoIds = [...new Set((weapon.ammoIds || []).map(a => ammoFor(from, to, a)).filter(Boolean))];
    copy.loadedAmmoId = weapon.loaded && weapon.loadedAmmoId ? ammoFor(from, to, weapon.loadedAmmoId) : '';
    if (!copy.loadedAmmoId && weapon.acceptsMagazines === false) copy.loaded = 0;
    if (weapon.acceptsMagazines !== false) {
      const carried = mag ? takeMagazine(from, to, mag) : null;
      if (carried) to.inventory.magazines.push(carried);
      Object.assign(copy, {magazineId: carried?.id || '', loaded: carried?.loaded || 0, loadedAmmoId: carried?.loadedAmmoId || ''});
      if (Array.isArray(weapon.acceptedMagazineIds)) copy.acceptedMagazineIds = carried ? [carried.id] : [];
      if (carried?.loadedAmmoId && Array.isArray(weapon.acceptedMagazineIds)) copy.ammoIds = [carried.loadedAmmoId];
    }
    if (mag) dropMagazineRefs(from, mag.id);
  }
  to.weapons[kind].push(copy);
  from.weapons[kind].splice(index, 1);
  to.inventory = normalizeInventory(to.inventory, to.weapons.ranged, '', to.skillLabels);
  return {name: weapon.name, quantity: 1};
}

// Nearest characters first (by map position); ties keep the scene order.
export function orderRecipients(source, tokens) {
  const at = t => t?.position || {x: 0, y: 0}, from = at(source);
  const distance = t => Math.hypot(at(t).x - from.x, at(t).y - from.y);
  return tokens.map((token, index) => ({token, index, distance: distance(token)}))
    .sort((a, b) => a.distance - b.distance || a.index - b.index).map(row => row.token);
}
