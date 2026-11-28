// EMP (electromagnetic pulse). Pure rules: callers own persistence and the random source.
// Every electronic module (worn armor/shield/implants and weapons) rolls its own check:
//   protection side  d100 + the module's EMP protection + the character's EMP shielding
//   pulse side       d100 + pulse strength × ring share (100/50/25%)
// Protection roll ≥95 always resists, ≤5 always burns the module out.
export const EMP_BURN_MARGIN = 50; // lost by this much or more: burned out until repaired; any smaller loss: offline for the grenade's duration
const d100 = rand => Math.floor(rand() * 100) + 1;

export function rollEmpCheck({protection = 0, shield = 0, strength = 0, factor = 1, rand = Math.random}) {
  const protectionRoll = d100(rand), pulseRoll = d100(rand);
  const protectionTotal = protectionRoll + (Number(protection) || 0) + (Number(shield) || 0), pulseTotal = pulseRoll + Math.round((Number(strength) || 0) * factor);
  const margin = pulseTotal - protectionTotal;
  let outcome;
  if (protectionRoll >= 95) outcome = 'resisted';
  else if (protectionRoll <= 5) outcome = 'burned';
  else if (protectionTotal > pulseTotal) outcome = 'resisted';
  else outcome = margin >= EMP_BURN_MARGIN ? 'burned' : 'offline';
  return {protectionRoll, pulseRoll, protectionTotal, pulseTotal, margin, outcome, critical: protectionRoll >= 95 ? 'success' : protectionRoll <= 5 ? 'failure' : ''};
}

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
// Rolls every electronic module and writes the result onto it (never lowering an existing, worse state).
export function applyEmp(odyssey, {strength, factor = 1, duration = '', rand = Math.random}) {
  const shield = Number(odyssey.empShield) || 0;
  return electronicModules(odyssey).map(module => {
    const check = rollEmpCheck({protection: module.protection, shield, strength, factor, rand}), before = module.ref.offline || '';
    if (severity(check.outcome) > severity(before)) {
      module.ref.offline = check.outcome;
      module.ref.offlineNote = check.outcome === 'offline' ? String(duration || '').slice(0, 80) : '';
    }
    return {name: module.name, type: module.type, protection: module.protection, shield, ...check, before, after: module.ref.offline || ''};
  });
}
// GM: bring a module back online / repair it.
export function restoreModule(odyssey, type, id) {
  const ref = type === 'item' ? (odyssey.inventory?.items || []).find(i => i.id === id) : (odyssey.weapons?.[type.slice(7)] || []).find((w, index) => (w.id || String(index)) === id);
  if (!ref) throw new Error('Module no longer exists.');
  ref.offline = ''; ref.offlineNote = '';
  return ref;
}
export const moduleOffline = ref => ref?.offline === 'offline' || ref?.offline === 'burned';
