import {itemActive} from './characterRules.js';
// Smoke and gas clouds. A cloud is a blast area left on the map (see main.js); every character inside it gets an
// effect for as long as it stays inside. Pure rules: the scene, rolls and writes live in main.js.
export const CLOUDS = {
  smoke: {label: 'Smoke cloud', color: '#9ca3af'},
  gas: {label: 'Gas cloud', color: '#84cc16', check: 'Endurance'},
};
// What the cloud does to those inside. "Obscuring" is what a thermal imager cancels; "toxic" is not.
export const OBSCURING = {accuracy: -50, attributes: {Perception: -5, Reaction: -5}};
export const TOXIC = {gas: {attributes: {Endurance: -5}}};
export const isCloudKind = kind => Object.hasOwn(CLOUDS, kind);
export const cloudEffectId = zoneId => 'cloud:' + zoneId;
export const isCloudEffectId = id => String(id).startsWith('cloud:');

// A thermal imager works while worn (armor, shields, implants) or carried (resources), is not destroyed and not knocked offline by EMP.
export function thermalActive(odyssey) {
  return (odyssey?.inventory?.items || []).some(i => i.thermal && !i.offline && i.quantity > 0 && itemActive(i)
    && (i.kind === 'resource' || (['armor', 'shield', 'implant'].includes(i.kind) && i.equippedPart)));
}
// `obscuring: false` leaves the sight penalties out (a second cloud over the same character does not stack them).
// Gas protection: worn armor, shield or implant with the flag (a sealed suit, filters). It is physical, so EMP does not switch it off;
// only a destroyed plate stops working. Its wearer gets no Endurance penalty and no Endurance check in gas.
export function gasProtected(odyssey) {
  return (odyssey?.inventory?.items || []).some(i => i.gasProtection && i.quantity > 0 && itemActive(i) && ['armor', 'shield', 'implant'].includes(i.kind) && i.equippedPart);
}
export function cloudBonuses(kind, {thermal = false, obscuring = true, sealed = false} = {}) {
  const attributes = {}, bonuses = {};
  const add = part => { for (const [key, value] of Object.entries(part.attributes || {})) attributes[key] = (attributes[key] || 0) + value; };
  if (!thermal && obscuring) { add(OBSCURING); bonuses.accuracy = OBSCURING.accuracy; }
  if (TOXIC[kind] && !sealed) add(TOXIC[kind]);
  return {attributes, skills: {}, ...(bonuses.accuracy ? {accuracy: bonuses.accuracy} : {})};
}
export const pointInZone = (point, zone) => Math.hypot(point.x - zone.center.x, point.y - zone.center.y) <= zone.radiusPx;

// Desired cloud effects for one character standing at `center` with `odyssey`. The sight penalties (accuracy,
// Perception, Reaction) count once however many clouds overlap; they ride on the first cloud (gas before smoke,
// then by id) and move to the next one when that cloud goes away. Toxic parts stack per cloud.
const KIND_ORDER = {gas: 0, smoke: 1};
export function desiredCloudEffects(center, odyssey, zones) {
  const thermal = thermalActive(odyssey), sealed = gasProtected(odyssey);
  const inside = zones.filter(zone => isCloudKind(zone.kind) && pointInZone(center, zone))
    .sort((a, b) => (KIND_ORDER[a.kind] - KIND_ORDER[b.kind]) || String(a.id).localeCompare(String(b.id)));
  return inside.map((zone, index) => ({
    id: cloudEffectId(zone.id), zoneId: zone.id, kind: zone.kind, name: CLOUDS[zone.kind].label, thermal, sealed, bonuses: cloudBonuses(zone.kind, {thermal, obscuring: index === 0, sealed}),
  }));
}
// Brings a character's effects in line with the clouds it stands in. `entered` = clouds it just walked into.
export function reconcileCloudEffects(effects, desired) {
  const isCloud = e => isCloudEffectId(e.id), before = effects.filter(isCloud), byId = new Map(before.map(e => [e.id, e]));
  const entries = desired.map(d => ({id: d.id, name: d.name, bonuses: d.bonuses, duration: 'while in the cloud'}));
  const entered = desired.filter(d => !byId.has(d.id));
  const key = list => JSON.stringify([...list].sort((a, b) => a.id.localeCompare(b.id)).map(e => [e.id, e.name, e.bonuses]));
  return {effects: [...effects.filter(e => !isCloud(e)), ...entries], entered, changed: key(before) !== key(entries)};
}
// Smoke & Spectre has a per-token "Blind" setting: inside any cloud, without a working thermal imager, a character cannot see.
export const blindFromClouds = desired => desired.length > 0 && !desired[0].thermal;
