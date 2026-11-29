# EMP (electromagnetic pulse)

An **EMP grenade** is a grenade (see `grenades.md`) with **EMP strength** above 0. It is thrown, blocked by walls, ringed 100/50/25% and logged like any grenade; instead of (or besides) damage it makes every *electronic module* of every character in the blast roll a check.

## Modules and defaults
Electronic modules are **worn** armor, shields and implants with **Electronic: affected by EMP** ticked, and **weapons** (melee and ranged) with the flag ticked. Items in the bag, magazines, ammunition and plain gear are never affected.

Every item has its own **critical durability** (**CD**: how many critical hits it can take, the same idea as the threshold of a body part or of armor) and each module its **EMP protection**. The protection field in the editor only appears while Electronic is ticked.

| | Electronic | EMP protection | CD (critical durability) |
| --- | --- | --- | --- |
| Weapon | on | 10 | 1 |
| Implant / prosthesis | on | -10 | 1 |
| Armor, shield | off | 0 | its critical durability (already there) |
| Any other item | off | 0 | 1 |

New items get these values; everything saved earlier is migrated once (`empVersion 2`): all existing weapons become electronic with protection 10 (a non-zero value you had set is kept), implants with protection 0 become -10, every item without durability gets 1. After that your choices are never overwritten. A character-wide **EMP shielding** (GM, top of the inventory) is added to every module's check.

## The check (per module)
| Side | Roll |
| --- | --- |
| Protection | d100 + module protection + character shielding |
| Pulse | d100 + EMP strength × ring share (100% / 50% / 25%) |

- Protection total higher than the pulse: **resisted** (a tie loses). Protection roll **95+** always resists.
- Lost: the module goes **offline** for the grenade's *Effect duration* note.
- The margin also costs **critical hits on the module**, like weapon damage: every 30 over 30, so 31–60 = 1 crit, 61–90 = 2, 91–120 = 3…
- Protection roll **5 or less** costs at least 2 critical hits.
- When all its critical durability is used up the module is **burned out** until repaired. Armor and shields lose their critical durability (and the body part's combined critical threshold with it; a destroyed plate stops giving armor). A module with 0 durability can go offline but cannot burn out.
- A module never gets better by rolling again: crits accumulate, a burned module stays burned, an offline one keeps its first duration note.

## What offline / burned means
- The module gives **no bonuses and no abilities** (items' bonuses, implant skills, attack and bonus abilities, effects created by its abilities). The armor value of plates and the body-part bonus of implants stay (they are physical) unless the plate is destroyed.
- A weapon cannot be used for an attack: "Rifle is offline/burned out (EMP). The GM can restore it."
- The card shows ⚡ EMP *protection*, **CD left/max** and an **Offline · note** / **Burned out** pill to everyone. The GM gets **Restore system** (offline modules: back online, damage stays as it is) and **Repair system** (burned out or damaged: online again with all critical damage repaired; for armor all its durability). The duration is only a note, nothing expires by itself. The editor has the field "CD taken" (critical damage already suffered) for GM corrections.
- Templates keep the flags, protection, durability and shielding, but reset offline/burned and critical damage taken. Pool definitions carry flags, protection, durability and strength, never the state.

## Log
The grenade entry gets a table per module: target, module, `d100 + protection + shielding = total`, `d100 + strength × share = total`, result (with critical marks, "lost by N = k crits", CD left and "was offline"). The target's own history gets "EMP: Cyber arm offline, Rifle resisted". Vehicles are ordinary tokens: their modules work the same way.

## Not done yet
Other damage types (fire, acid, cryo, shock) and per-round effects; protection from other types; automatic expiry of the duration; EMP damage to the body of non-electronic targets (there is none).

Tests: `scripts/emp.test.mjs` (rules), `scripts/empData.test.mjs` (data, templates, view), `scripts/emp.browser.test.mjs` (full flow), `scripts/empEditor.browser.test.mjs` (editor).

## Implants that give armor
An implant with **Armor above 0** and CD works like armor: its CD joins the body part's combined HP, attacks (and EMP critical hits) damage it, repair kits and healing restore it, and at 0 CD it is destroyed and gives no armor, bonuses or abilities. Regular armor absorbs a hit before such an implant does. An implant with Armor 0 keeps the old meaning: a permanent body part CD bonus that takes no damage.
