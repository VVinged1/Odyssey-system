# Grenades

A consumable with use type **Grenade** (Items → Usable). Click **Throw…** on the item, then click a spot on the map.

## Item fields (GM, item editor)
- **Blast radius (m)** and **Throw range (m, 0 = unlimited)**.
- **Damage to Torso** and **Armor penetration**: 0 damage = no damage.
- **Effect**: attribute/skill bonuses (use negative values for penalties) become a temporary effect on everyone hit. **Effect duration** is only a note shown on the effect chip; effects are removed by hand (GM, × on the chip).
- **Use skill** (optional, e.g. Throwing): the throw check. Without a skill the grenade always lands on target and has no criticals. A skill the character does not know asks for a characteristic first, then d100 vs d100, like other usables.

So a frag grenade is "damage", a flashbang is "Endurance/Reaction/Perception penalties", smoke is "Perception and shooting/melee skill penalties", and a grenade may have both. EMP and other technology effects are not automated yet: the GM calls the check (d100 vs d100 + protection) by hand.

## Throw
1. The map click picks the aim point; distance from the thrower is measured with the scene grid (needs metres/feet ruler units).
2. The check is rolled: **critical failure** drops the grenade at the thrower's feet; **critical success** lands exactly and nobody can avoid it. Within **5 m** (rolled along the ground) a plain failure still lands on target; further away a plain failure **scatters** 1–3 m in a random direction.
3. A preview shows the blast circle on the map and everyone inside the radius (centre-to-centre distance, hidden characters included; players see "Hidden character"). Nothing is spent until **Detonate**; Cancel spends nothing.
4. The GM can override the detonation point (aimed spot / scattered landing / thrower's feet / dud) and tick **avoided** per target (Reaction, at the GM's discretion): damage and effect are halved. Players' throws apply without avoidance; the GM can fix results by hand.
5. One grenade is spent and everyone hit is written in a single update.

## Damage
Automatic hit on the **Torso**, no spread by distance. The grenade's damage is the margin over armor (armor reduced by penetration), using the same thresholds as weapon damage: >0 minor, ≥6 serious, ≥31 critical (1 Crit per started 30). Special protection and worn equipment absorb as for a normal hit. Avoided: damage is halved (rounded down) first.

## Notes
- The blast circle assumes Owlbear draws circle shapes from their centre; verify once in a real scene.
- Tests: `scripts/grenade.test.mjs` (rules) and `scripts/grenade.browser.test.mjs` (full flow with the mock SDK).
