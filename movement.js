// Movement per turn. Pure rules: the scene, rolls and writes live in main.js.
// Budget: 10 m, plus 1 m for every point of (effective) Agility above 10, plus effect modifiers (e.g. cold, boots).
export const BASE_MOVEMENT = 10;
export const MOVE_JITTER_PX = 1; // a token nudged by less than this did not move
export const round1 = n => Math.round((Number(n) || 0) * 10) / 10;
const point = p => p && Number.isFinite(Number(p.x)) && Number.isFinite(Number(p.y)) ? {x: Number(p.x), y: Number(p.y)} : null;

export const movementBudget = odyssey => Math.max(0, BASE_MOVEMENT + Math.max(0, (Number(odyssey?.attributes?.Agility) || 0) - 10) + (Number(odyssey?.modifiers?.movement) || 0));
export const emptyMovement = () => ({spent: 0, last: null, moves: []});
export function normalizeMovement(raw) {
  const moves = (Array.isArray(raw?.moves) ? raw.moves : []).map(m => ({from: point(m?.from), to: point(m?.to), meters: Math.max(0, Math.min(9999, round1(m?.meters)))})).filter(m => m.from && m.to).slice(-20);
  return {spent: Math.max(0, Math.min(9999, round1(raw?.spent))), last: point(raw?.last), moves};
}
export const remainingMovement = (budget, movement) => round1(budget - (movement?.spent || 0));
export function recordMove(movement, {from, to, meters}) {
  const m = normalizeMovement(movement);
  return normalizeMovement({spent: m.spent + meters, last: to, moves: [...m.moves, {from, to, meters}]});
}
// Takes the last step back. null when there is nothing to undo.
export function undoMove(movement) {
  const m = normalizeMovement(movement), move = m.moves.at(-1);
  if (!move) return null;
  return {move, movement: normalizeMovement({spent: Math.max(0, m.spent - move.meters), last: move.from, moves: m.moves.slice(0, -1)})};
}
export const resetMovement = movement => normalizeMovement({...normalizeMovement(movement), spent: 0, moves: []});
export const setSpent = (movement, value) => normalizeMovement({...normalizeMovement(movement), spent: Math.max(0, Number(value) || 0)});
// Did this step take the character over the budget for the first time?
export const crossedLimit = (budget, before, after) => before <= budget && after > budget;
