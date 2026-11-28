// Describes how walls and fog are stored in the open scene, so we can see whether other extensions
// (e.g. Smoke & Spectre) use Owlbear's native WALL items or their own data. Pure: callers pass the scene items.
const OWN_PREFIX = 'com.codex.body-hp';
const short = (value, max = 280) => { let text; try { text = JSON.stringify(value); } catch { text = String(value); } return text.length > max ? text.slice(0, max) + '…' : text; };
const count = (map, key) => map.set(key, (map.get(key) || 0) + 1);
const rows = map => [...map.entries()].sort((a, b) => b[1] - a[1] || String(a[0]).localeCompare(String(b[0])));

export function scanSceneWalls(items, segmentsOf = () => [], statsOf = () => null) {
  const lines = [];
  const walls = items.filter(i => i?.type === 'WALL');
  const blocking = walls.filter(w => w.blocking !== false);
  const oneSided = blocking.filter(w => w.doubleSided === false);
  lines.push(`Scene items: ${items.length}`);
  lines.push(`Native WALL items: ${walls.length} (blocking ${blocking.length}, open/non-blocking ${walls.length - blocking.length}, one-sided ${oneSided.length})`);
  const segments = segmentsOf(items).length, stats = statsOf(items);
  lines.push(`Wall segments used for grenade line of sight: ${segments}`);
  if (stats) lines.push(`Smoke & Spectre vision lines: ${stats.smoke} (doors ${stats.smokeDoors}, open/non-blocking ${stats.smokeOpen}, windows ${stats.smokeWindows} — windows let a blast through)`);
  if (walls[0]) lines.push('First wall: ' + short({position: walls[0].position, rotation: walls[0].rotation, scale: walls[0].scale, points: walls[0].points, blocking: walls[0].blocking, doubleSided: walls[0].doubleSided, layer: walls[0].layer}, 400));

  const kinds = new Map();
  for (const item of items) count(kinds, `${item.layer || '?'} / ${item.type || '?'}`);
  lines.push('', 'Items by layer / type:');
  for (const [key, n] of rows(kinds)) lines.push(`  ${key} x${n}`);

  // Anything carrying another extension's metadata may be that extension's walls, lights or doors.
  const keys = new Map(), examples = new Map(), values = new Map();
  for (const item of items) for (const key of Object.keys(item.metadata || {})) {
    if (key.startsWith(OWN_PREFIX)) continue;
    const label = `${key}  [${item.layer || '?'} / ${item.type || '?'}]`;
    count(keys, label);
    if (!examples.has(label)) examples.set(label, item);
    const seen = values.get(label) || values.set(label, new Map()).get(label);
    count(seen, short(item.metadata[key], 60));
  }
  lines.push('', keys.size ? 'Items with other extensions\' metadata (key [layer / type] x count):' : 'No items carry other extensions\' metadata.');
  for (const [label, n] of rows(keys)) {
    const item = examples.get(label), key = label.split('  [')[0];
    const distinct = rows(values.get(label));
    lines.push(`  ${label} x${n}`, distinct.length <= 4 ? `    values: ${distinct.map(([v, c]) => `${v} x${c}`).join(', ')}` : `    example value: ${short(item.metadata[key])} (${distinct.length} distinct values)`);
    if (item.points || item.commands) lines.push(`    example geometry: ${short({position: item.position, rotation: item.rotation, scale: item.scale, points: item.points, commands: item.commands && item.commands.slice(0, 6)}, 300)}`);
  }
  return {text: lines.join('\n'), walls: walls.length, blocking: blocking.length, smoke: stats?.smoke ?? 0, segments, extensionKeys: [...keys.keys()]};
}
