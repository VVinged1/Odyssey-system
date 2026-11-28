import {calculateDamage} from './odyssey_rules.js';
import {normalizeBonuses} from './characterRules.js';
// Grenade rules. Pure helpers: map access, rolls and persistence stay in main.js.
export const ROLL_ZONE_METERS = 5; // inside this a grenade is rolled to the exact spot
export const SCATTER_METERS = [1, 3]; // a missed throw lands this far from the aim point

// Where does a thrown grenade land? `check` is the item-use check ({mode, success, stages}).
// 'aimed' = on the spot, 'scatter' = misses, 'thrower' = critical failure (drops at the thrower's feet).
// Inside the roll zone a plain failure still lands on target; only criticals matter.
export function throwResolution(check, distanceMeters) {
  const results = (check?.stages || []).map(stage => stage.result?.outcome);
  const critFail = results.includes('critical-failure');
  const critSuccess = !critFail && results.at(-1) === 'critical-success';
  const rolled = check && check.mode !== 'none';
  if (critFail) return {landing: 'thrower', crit: 'failure', noDodge: false};
  if (!rolled || critSuccess || check.success || distanceMeters <= ROLL_ZONE_METERS) return {landing: 'aimed', crit: critSuccess ? 'success' : '', noDodge: critSuccess};
  return {landing: 'scatter', crit: '', noDodge: false};
}
// Deterministic helper: r1,r2 in [0,1) → offset in metres.
export function scatterOffset(r1, r2) {
  const angle = r1 * Math.PI * 2, [min, max] = SCATTER_METERS, meters = min + r2 * (max - min);
  return {dx: Math.cos(angle) * meters, dy: Math.sin(angle) * meters, meters};
}
// Damage is automatic: the grenade's damage is the margin over armor (armor already
// reduced by penetration). Avoiding (GM discretion) halves the damage.
export function blastDamage(item, armor, avoided = false) {
  const base = Math.max(0, Number(item.blastDamage) || 0), damage = avoided ? Math.floor(base / 2) : base;
  return calculateDamage(0, 0, damage, Math.max(0, Number(armor) || 0));
}
// Effect penalties/bonuses; an avoided blast halves each value, rounding toward zero.
export function blastBonuses(item, avoided = false) {
  const bonuses = normalizeBonuses(item.bonuses);
  if (!avoided) return bonuses;
  const half = rows => Object.fromEntries(Object.entries(rows || {}).map(([key, value]) => [key, Math.trunc(value / 2)]).filter(([, value]) => value));
  return {...bonuses, attributes: half(bonuses.attributes), skills: half(bonuses.skills)};
}
export const hasBlastEffect = item => {
  const b = normalizeBonuses(item.bonuses);
  return Object.keys(b.attributes).length > 0 || Object.keys(b.skills).length > 0;
};
// Everyone whose centre lies within the radius. `measure(point, token)` → metres or null.
export async function blastTargets(center, tokens, radiusMeters, measure) {
  const hits = [];
  for (const token of tokens) {
    const meters = await measure(center, token);
    if (Number.isFinite(meters) && meters <= radiusMeters) hits.push({token, meters});
  }
  return hits.sort((a, b) => a.meters - b.meters);
}
