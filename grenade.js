import {calculateDamage} from './odyssey_rules.js';
import {normalizeBonuses} from './characterRules.js';
import {itemUseRequirement} from './itemUse.js';
// Grenade rules. Pure helpers: map access, persistence and the real roll functions stay in main.js.
export const NEAR_METERS = 5;   // up to here the throw has no difficulty (rolled along the ground)
export const MID_METERS = 15;   // up to here the difficulty is a d100; beyond it +1 per metre over this
export const SCATTER_METERS = [1, 3]; // a missed throw lands this far from the aim point
export const BLAST_ZONES = [[1 / 3, 1], [2 / 3, 0.5], [1, 0.25]]; // share of the radius → damage/effect multiplier

const percent = rand => Math.floor(rand() * 100) + 1;
// Throw difficulty by distance: ≤5 m none, ≤15 m d100, beyond that d100 +1 for every full metre past 15.
export function throwDifficulty(distance, rand = Math.random) {
  if (distance <= NEAR_METERS) return {value: 0, label: `≤${NEAR_METERS} m: difficulty 0`};
  const roll = percent(rand);
  if (distance <= MID_METERS) return {value: roll, label: `${NEAR_METERS}–${MID_METERS} m: d100`};
  const extra = Math.floor(distance - MID_METERS);
  return {value: roll + extra, label: `>${MID_METERS} m: d100 +${extra}`};
}
// Accuracy roll: d100 + skill×10 against the difficulty. Criticals work as for any skill check (roll ≥95 / ≤5).
export function rollThrowCheck(skillLevel, distance, rand = Math.random) {
  const rollPrimary = percent(rand), level = Number(skillLevel) || 0, totalPrimary = rollPrimary + level * 10;
  const difficulty = throwDifficulty(distance, rand);
  let result = totalPrimary > difficulty.value ? 'Check Passed' : 'Check Failed', outcome = result === 'Check Passed' ? 'success' : 'failure';
  if (rollPrimary >= 95) { result = 'Critical Success'; outcome = 'critical-success'; }
  else if (rollPrimary <= 5) { result = 'Critical Failure'; outcome = 'critical-failure'; }
  return {rollPrimary, rollSecondary: difficulty.value, baseSkill: level, modifier: 0, totalPrimary, totalSecondary: difficulty.value, result, outcome, note: difficulty.label};
}
const passed = result => ['success', 'critical-success'].includes(result.outcome);
// Same stages as other checked items, but the opposing roll is the distance difficulty.
// No use skill: no check at all. Unknown skill: a characteristic check first, then level 0.
export function resolveThrowCheck({odyssey, item, attribute, distance, rollCharacter, rollThrow, attributes}) {
  const requirement = itemUseRequirement(odyssey, item), stages = [];
  if (requirement.mode === 'none') return {...requirement, stages, success: true};
  if (requirement.mode === 'attribute') {
    if (!(attributes || []).includes(attribute)) throw new Error('Choose a characteristic for the unknown skill.');
    const result = rollCharacter(odyssey.attributes[attribute] || 0, 0);
    stages.push({kind: 'attribute', name: attribute, result});
    if (!passed(result)) return {...requirement, stages, success: false};
  }
  const result = rollThrow(requirement.mode === 'skill' ? requirement.level : 0, distance);
  stages.push({kind: requirement.mode === 'skill' ? 'skill' : 'random', name: requirement.mode === 'skill' ? requirement.skill : 'd100', result});
  return {...requirement, stages, success: passed(result)};
}
// Where does a thrown grenade land? 'aimed' = on the spot, 'scatter' = misses,
// 'thrower' = critical failure (drops at the thrower's feet).
export function throwResolution(check) {
  const outcomes = (check?.stages || []).map(stage => stage.result?.outcome);
  const critFail = outcomes.includes('critical-failure');
  const critSuccess = !critFail && outcomes.at(-1) === 'critical-success';
  if (critFail) return {landing: 'thrower', crit: 'failure'};
  if (check?.mode === 'none' || critSuccess || check?.success) return {landing: 'aimed', crit: critSuccess ? 'success' : ''};
  return {landing: 'scatter', crit: ''};
}
// Deterministic helper: r1,r2 in [0,1) → offset in metres.
export function scatterOffset(r1, r2) {
  const angle = r1 * Math.PI * 2, [min, max] = SCATTER_METERS, meters = min + r2 * (max - min);
  return {dx: Math.cos(angle) * meters, dy: Math.sin(angle) * meters, meters};
}
// 100% in the inner third of the radius, 50% in the middle third, 25% in the outer third.
export function blastFactor(meters, radius) {
  const share = radius > 0 ? meters / radius : 1;
  return (BLAST_ZONES.find(([limit]) => share <= limit + 1e-9) || BLAST_ZONES.at(-1))[1];
}
// Damage is automatic: the grenade's damage (× zone factor) is the margin
// over armor (armor already reduced by penetration).
export function blastDamage(item, armor, factor = 1) {
  const damage = Math.floor(Math.max(0, Number(item.blastDamage) || 0) * factor);
  return calculateDamage(0, 0, damage, Math.max(0, Number(armor) || 0));
}
// Effect penalties/bonuses scaled the same way, rounding toward zero (small values may vanish).
export function blastBonuses(item, factor = 1) {
  const bonuses = normalizeBonuses(item.bonuses);
  if (factor === 1) return bonuses;
  const scale = rows => Object.fromEntries(Object.entries(rows || {}).map(([key, value]) => [key, Math.trunc(value * factor)]).filter(([, value]) => value));
  return {...bonuses, attributes: scale(bonuses.attributes), skills: scale(bonuses.skills)};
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

// ---- Walls ------------------------------------------------------------------------------------
// Two sources are understood:
//  * Owlbear's own WALL items (a polyline of points, `blocking` on/off);
//  * Smoke & Spectre vision lines: CURVE items with the metadata flag `.../isVisionLine`. They block
//    unless `.../blocking` is false (an open door). Doors follow that flag. Windows (`.../isWindow`)
//    are see-through, so a blast passes them: change SMOKE_WINDOWS_BLOCK to treat them as walls.
// One-sided walls block from both sides: the side they face is not exposed to extensions.
const SMOKE = 'com.battle-system.smoke/';
export const SMOKE_WINDOWS_BLOCK = false;
function wallKind(item) {
  if (item?.type === 'WALL') return item.blocking === false ? 'open' : 'wall';
  const meta = item?.metadata;
  if ((item?.type === 'CURVE') && meta?.[SMOKE + 'isVisionLine'] === true) {
    if (meta[SMOKE + 'blocking'] === false) return 'open';
    if (meta[SMOKE + 'isWindow'] === true && !SMOKE_WINDOWS_BLOCK) return 'window';
    return meta[SMOKE + 'isDoor'] === true ? 'door' : 'smoke';
  }
  return '';
}
export function wallSegments(items) {
  const segments = [];
  for (const wall of items || []) {
    const kind = wallKind(wall);
    if (!['wall', 'door', 'smoke'].includes(kind) || !Array.isArray(wall.points) || wall.points.length < 2) continue;
    const rad = (Number(wall.rotation) || 0) * Math.PI / 180, cos = Math.cos(rad), sin = Math.sin(rad);
    const sx = Number(wall.scale?.x ?? 1), sy = Number(wall.scale?.y ?? 1), ox = Number(wall.position?.x) || 0, oy = Number(wall.position?.y) || 0;
    const world = wall.points.map(p => ({x: ox + p.x * sx * cos - p.y * sy * sin, y: oy + p.x * sx * sin + p.y * sy * cos}));
    for (let i = 1; i < world.length; i++) segments.push([world[i - 1].x, world[i - 1].y, world[i].x, world[i].y]);
    if (wall.type === 'CURVE' && wall.style?.closed && world.length > 2) segments.push([world.at(-1).x, world.at(-1).y, world[0].x, world[0].y]);
  }
  return segments;
}
// Counts for the "Scan walls" report.
export function wallStats(items) {
  const stats = {native: 0, nativeOpen: 0, smoke: 0, smokeDoors: 0, smokeOpen: 0, smokeWindows: 0};
  for (const item of items || []) {
    const kind = wallKind(item), isSmoke = item?.type === 'CURVE' && item.metadata?.[SMOKE + 'isVisionLine'] === true;
    if (item?.type === 'WALL') { stats.native++; if (kind === 'open') stats.nativeOpen++; }
    else if (isSmoke) { stats.smoke++; if (kind === 'door') stats.smokeDoors++; if (kind === 'open') stats.smokeOpen++; if (kind === 'window') stats.smokeWindows++; }
  }
  return stats;
}
const side = (ax, ay, bx, by, cx, cy) => (bx - ax) * (cy - ay) - (by - ay) * (cx - ax);
const within = (a, b, c) => c >= Math.min(a, b) - 1e-9 && c <= Math.max(a, b) + 1e-9;
function crosses(px, py, qx, qy, ax, ay, bx, by) {
  const d1 = side(px, py, qx, qy, ax, ay), d2 = side(px, py, qx, qy, bx, by), d3 = side(ax, ay, bx, by, px, py), d4 = side(ax, ay, bx, by, qx, qy);
  if (d1 * d2 < 0 && d3 * d4 < 0) return true;
  const on = (d, x1, y1, x2, y2, x, y) => Math.abs(d) < 1e-9 && within(x1, x2, x) && within(y1, y2, y);
  return on(d1, px, py, qx, qy, ax, ay) || on(d2, px, py, qx, qy, bx, by) || on(d3, ax, ay, bx, by, px, py) || on(d4, ax, ay, bx, by, qx, qy);
}
// Is the straight line between two points cut by any wall segment?
export const lineBlocked = (from, to, segments) => segments.some(([ax, ay, bx, by]) => crosses(from.x, from.y, to.x, to.y, ax, ay, bx, by));
