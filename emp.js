// EMP (electromagnetic pulse). Pure rules: callers own persistence and the random source.
// Every electronic module (worn armor/shield/implants and weapons) rolls its own check:
//   protection side  d100 + the module's EMP protection + the character's EMP shielding
//   pulse side       d100 + pulse strength × ring share (100/50/25%)
// Losing the check puts the module offline. The margin is turned into critical hits on the module
// exactly like weapon damage (every 30 over 30: 31–60 = 1, 61–90 = 2 …); a module whose critical
// durability (the critical hits it can take) is used up is burned out until repaired.
// Protection roll ≥95 always resists; ≤5 always costs at least 2 critical hits (like an attacker's critical hit).
const d100 = rand => Math.floor(rand() * 100) + 1;
export const critsFromMargin = margin => margin >= 31 ? Math.ceil(margin / 30) - 1 : 0;

export function rollEmpCheck({protection = 0, shield = 0, strength = 0, factor = 1, rand = Math.random}) {
  const protectionRoll = d100(rand), pulseRoll = d100(rand);
  const protectionTotal = protectionRoll + (Number(protection) || 0) + (Number(shield) || 0), pulseTotal = pulseRoll + Math.round((Number(strength) || 0) * factor);
  const margin = pulseTotal - protectionTotal;
  const resisted = protectionRoll >= 95 || (protectionRoll > 5 && protectionTotal > pulseTotal);
  const crits = resisted ? 0 : Math.max(critsFromMargin(margin), protectionRoll <= 5 ? 2 : 0);
  return {protectionRoll, pulseRoll, protectionTotal, pulseTotal, margin, crits, outcome: resisted ? 'resisted' : 'offline', critical: protectionRoll >= 95 ? 'success' : protectionRoll <= 5 ? 'failure' : ''};
}

// A module's critical durability: armor and shields use criticalMax/criticalDamage, everything else its own hp/hpDamage fields.
export const moduleHp = ref => ['armor', 'shield'].includes(ref?.kind)
  ? {max: Number(ref.criticalMax) || 0, damage: Number(ref.criticalDamage) || 0}
  : {max: Number(ref?.hp) || 0, damage: Number(ref?.hpDamage) || 0};
const setHpDamage = (ref, value) => { if (['armor', 'shield'].includes(ref.kind)) ref.criticalDamage = value; else ref.hpDamage = value; };

// Everything on a character that EMP can touch: worn electronic armor/shields/implants and electronic weapons.
export function electronicModules(odyssey) {
  const modules = [];
  for (const item of odyssey.inventory?.items || []) {
    if (item.electronic && item.equippedPart && item.quantity > 0 && ['armor', 'shield', 'implant'].includes(item.kind)) modules.push({type: 'item', ref: item});
  }
  for (const kind of ['melee', 'ranged']) for (const weapon of odyssey.weapons?.[kind] || []) if (weapon.electronic) modules.push({type: 'weapon-' + kind, ref: weapon});
  return modules.map(m => ({...m, name: m.ref.name, protection: Number(m.ref.empProtection) || 0}));
}

const severity = state => state === 'burned' ? 2 : state === 'offline' ? 1 : 0;
// Rolls every module and writes the result onto it. Crits accumulate; a module never gets better by rolling again.
// A module without durability (max 0) can go offline but cannot be burned out. Callers that use armor must reconcileEquipment afterwards.
export function applyEmp(odyssey, {strength, factor = 1, duration = '', rand = Math.random}) {
  const shield = Number(odyssey.empShield) || 0;
  return electronicModules(odyssey).map(module => {
    const check = rollEmpCheck({protection: module.protection, shield, strength, factor, rand});
    const before = module.ref.offline || '', hpBefore = moduleHp(module.ref), hpMax = hpBefore.max;
    let outcome = check.outcome, lost = 0;
    if (check.outcome === 'offline') {
      lost = hpMax > 0 ? Math.min(check.crits, Math.max(0, hpMax - hpBefore.damage)) : 0;
      if (lost) setHpDamage(module.ref, hpBefore.damage + lost);
      if (hpMax > 0 && hpBefore.damage + lost >= hpMax) outcome = 'burned';
      if (severity(outcome) > severity(before)) {
        module.ref.offline = outcome;
        module.ref.offlineNote = outcome === 'offline' ? String(duration || '').slice(0, 80) : '';
      }
    }
    return {name: module.name, type: module.type, protection: module.protection, shield, ...check, outcome, crits: check.crits, hpLost: lost, hpMax, hpLeft: hpMax ? hpMax - moduleHp(module.ref).damage : 0, before, after: module.ref.offline || ''};
  });
}
// GM: bring a module back online. With repair it also loses all its critical damage (a burned module needs this).
export function restoreModule(odyssey, type, id, {repair = false} = {}) {
  const ref = type === 'item' ? (odyssey.inventory?.items || []).find(i => i.id === id) : (odyssey.weapons?.[type.slice(7)] || []).find((w, index) => (w.id || String(index)) === id);
  if (!ref) throw new Error('Module no longer exists.');
  ref.offline = ''; ref.offlineNote = '';
  if (repair) setHpDamage(ref, 0);
  return ref;
}
export const moduleOffline = ref => ref?.offline === 'offline' || ref?.offline === 'burned';
