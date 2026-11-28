# Grenades

A consumable with use type **Grenade** (Items → Usable). Click the grenade's card in the inventory (usable items work like skill cards: the whole card is the control; Enter/Space also work), then click a spot on the map. The blast circle follows the cursor while you choose. Clicking the “i” or the drag handle inside the card does not throw.

## Item fields (GM, item editor)
- **Blast radius (m)**. There is no throw range limit: distance only changes the difficulty.
- **Damage to Torso** and **Armor penetration**: 0 damage = no damage.
- **Effect**: a grenade item that carries attribute/skill bonuses (negative = penalties) turns them into a temporary effect on everyone hit, with **Effect duration** as a note on the chip (effects are removed by hand, GM ×). The grenade editor no longer shows the bonus editor, so new grenades only do damage until an effect editor/types are added; items that already carry bonuses keep working.
- **Use skill** (optional, e.g. Throwing): the throw check. Without a skill the grenade always lands on target and has no criticals. A skill the character does not know asks for a characteristic first, then d100 vs d100, like other usables.

So a frag grenade is "damage", a flashbang is "Endurance/Reaction/Perception penalties", smoke is "Perception and shooting/melee skill penalties", and a grenade may have both. EMP and other technology effects are not automated yet: the GM calls the check (d100 vs d100 + protection) by hand.

## Throw
1. The map click picks the aim point; distance from the thrower is measured with the scene grid (needs metres/feet ruler units).
2. **A wall in the way.** If a blocking wall lies on the straight line between the thrower and the chosen spot, the throw is impossible: players get "A wall blocks the throw", nothing is rolled or spent. The GM is asked "Throw anyway?" (and the log notes "GM threw through a wall"). Open doors and windows do not block; windows let a grenade through.
3. Accuracy roll **d100 + skill×10** against a difficulty set by the distance:
   | Distance | Difficulty |
   | --- | --- |
   | up to 5 m | none (0): only a critical failure can go wrong |
   | over 5 m | d100 + 1 for every full metre past 5 (9.9 m → +4, 20 m → +15) |
   Ties fail. Criticals are the usual ones: roll ≥95 critical success (lands exactly and **damage ×2**; effect values are not doubled), roll ≤5 critical failure (drops at the thrower's feet). A plain failure **scatters** the grenade 1–3 m in a random direction.
4. **Walls shield targets.** If the straight line from the blast centre to a character's centre crosses a blocking wall, they are not hit (the blast does not bend around corners). Two kinds of walls are read: Owlbear's own `WALL` items (blocking on), and **Smoke & Spectre** vision lines (CURVE items with the metadata flag `com.battle-system.smoke/isVisionLine`): they block unless `.../blocking` is false or `.../doorOpen` is true (an open door); closed doors block; **windows (`.../isWindow`) let a blast through** (`SMOKE_WINDOWS_BLOCK` in `grenade.js` flips this). Closed curves count their last edge too. One-sided walls block from both sides (the side they face is not exposed).
5. A preview shows the blast circle on the map and everyone inside the radius (centre-to-centre distance and damage share; ticked = hit, shielded ones are unticked and marked; hidden characters included, players see "Hidden character"). Nothing is spent until **Detonate**; Cancel spends nothing.
6. The GM can override the detonation point (aimed spot / scattered landing / thrower's feet / dud) and tick or untick each target (e.g. a token at the very edge of a wall). Players see the list but cannot change it. There is no avoidance: everyone hit takes their ring's share.
7. One grenade is spent and everyone hit is written in a single update.

## Damage
Automatic hit on the **Torso**. Damage and effect fall off from the centre in three equal rings of the radius: **100%** in the inner third, **50%** in the middle third, **25%** in the outer third (boundaries count as the inner ring). The scaled damage (rounded down) is the margin over armor (armor reduced by penetration), using the same thresholds as weapon damage: >0 minor, ≥6 serious, ≥31 critical (1 Crit per started 30). Special protection and worn equipment absorb as for a normal hit. Effect values are scaled the same way, rounding toward zero (a small penalty can vanish at the edge).

## Public log
Every throw writes one entry to the combat log with: thrower, grenade, distance, each roll (characteristic d20 and the d100 + skill×10 against the difficulty band), the rolled landing and any GM override, the blast radius with its 100/50/25 ring limits, damage/penetration/effect, and who was shielded by walls or overruled by the GM, and a table per target: distance, ring share, armor − penetration, damage × share, margin, wound label and applied damage, Torso CD/minor/serious before → after (special CD too), and the effect with its duration note. Each target also gets a short line in its own roll history.

## EMP
A grenade with an **EMP strength** makes the electronic modules (worn armor/implants, weapons) of everyone in the blast roll a check instead of, or besides, taking damage: see `emp.md`.

## Scan walls
A GM-only **Scan walls** button (top of the panel, next to Rebuild Overlays) opens a copyable report of how the scene stores walls: the number of native `WALL` items (blocking / open / one-sided), how many segments the grenade check uses, all items by layer and type, and every other extension's metadata key with a count and an example value. It also counts Smoke & Spectre vision lines (doors, open lines, windows) and shows the distribution of each metadata value (e.g. `true x150, false x8`). In a real scene, Smoke & Spectre stores its walls as CURVE items on the POINTER layer, not as native walls, which is why they are read separately.

## Notes
- The public log is stored in room metadata (16 KB limit). Entries are now trimmed to fit (oldest dropped first, a single oversized entry is shortened) so long grenade entries cannot make later log writes fail.
- The blast circle is one shape that is moved while aiming; all circle changes are serialized so fast pointer moves cannot leave extra circles.
- The blast circle assumes Owlbear draws circle shapes from their centre; verify once in a real scene.
- Tests: `scripts/grenade.test.mjs` (rules) and `scripts/grenade.browser.test.mjs` (full flow with the mock SDK).

## Blast area left on the map
After a detonation (not a dud) the grenade leaves its **blast area on the map**: a dashed circle, drawn on the Drawing layer as a shared scene item, so everyone sees where the grenade went off and who stands inside. Colours: blast with damage = red, EMP = blue, effect only (flash…) = grey and a bit more opaque; smoke and gas clouds are described below. It is locked and does not catch clicks (like the aiming circle and the cloud overlay), so it cannot be dragged or selected by accident. It stays until the GM removes it: the GM-only **Grenade zones (N)** button (next to Scan walls) lists the areas with **Remove** and **Remove all**. A grenade can opt out with "Leave the blast area on the map…" unticked in its editor.

If a player's room permissions do not allow drawing, their client asks the GM's client over a broadcast channel to draw it (the message is validated and clamped; the same area is never drawn twice).

**Players get no confirmation window** after picking the spot: the throw is applied as rolled. Only the GM sees the preview (and can override the landing or the targets).

## Smoke and gas clouds
A grenade with **Cloud left on the map** = Smoke or Gas leaves its area as a *cloud* (the area is always left for a cloud). Everyone inside the circle gets an effect **while they stay inside** (the GM's client keeps it up to date as tokens move; it is removed when they leave or the area is removed):

| | Effect |
| --- | --- |
| Smoke cloud | **−50 accuracy** (every attack roll), **−5 Perception**, **−5 Reaction** |
| Gas cloud | the same, plus **−5 Endurance** and an **Endurance check** when a character walks in (d20 against the Endurance that already includes the cloud's penalties; passed/failed goes to the log and the character's history) |

- The sight penalties count **once** however many clouds overlap (they ride on the gas cloud if there is one); the toxic −5 Endurance stacks per gas cloud. Staying inside never re-rolls the check; walking out and in again does.
- **Accuracy** is a new effect modifier. The attack log shows an "Effect accuracy (cloud…)" row and the penalty is part of the attacker's total.
- **Thermal imager**: an item (worn armor, shield or implant, or a carried resource) with **Thermal imager** ticked. While it works (not unequipped, destroyed, or offline/burned by EMP) its owner takes no smoke sight penalties (the gas's Endurance part stays) and sees through the cloud.
- **What players see** (a local overlay, per client, above the tokens): an opaque grey (smoke) or green (gas) disc for players without an active imager; a faint disc for the GM and for players who control a character with an active imager. The shared dashed circle underneath stays for everyone. This hides the map for those players on their own screen only; it is not Smoke & Spectre fog.
- The effects and the gas check need the **GM's client** to be connected. Dragging a cloud moves the area with it.

**Overlay colour and layer.** For players without an active imager the cloud is drawn **dark like the fog of war** (near-black; a very dark green for gas), fully opaque, on the **Pointer layer above the fog** with a high z-index, so it also covers what their own vision would reveal inside the cloud (the light around their token). The GM and imager owners see only a faint tint of grey (smoke) or green (gas). 

**Blindness (Smoke & Spectre).** S&S has a per-token **Blind** setting ("temporarily disables this token's sight while preserving all other vision settings", the `com.battle-system.smoke/visionBlind` key). While a character with S&S vision (`hasVision`) is inside a smoke or gas cloud **without a working thermal imager**, the GM's client switches Blind on for its token, so S&S itself stops revealing anything around it (also outside the cloud). It is put back when the character leaves, gets an imager, or the area is removed. We remember that we did it: a token you made Blind by hand is never un-blinded, and tokens without S&S vision are not touched. The dark overlay on top still hides the inside of the cloud for the players who cannot see through it.

**Gas protection.** An armor, shield or implant (worn) with **Gas protection** ticked gives its wearer no Endurance penalty from gas and **no Endurance check** when entering a gas cloud; the sight penalties (accuracy, Perception, Reaction) still apply, and a thermal imager is a separate item. It is not an electronic function: EMP does not switch it off, but a destroyed plate stops protecting. A gas-proof character already inside gets the penalty (without a new check) if the suit is taken off or destroyed.
