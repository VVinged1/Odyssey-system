# EMP (electromagnetic pulse)

An **EMP grenade** is a grenade (see `grenades.md`) with **EMP strength** above 0. It is thrown, blocked by walls, ringed 100/50/25% and logged like any grenade; instead of (or besides) damage it makes every *electronic module* of every character in the blast roll a check.

## Modules
Electronic modules are:
- **worn** armor, shields and implants with **Electronic: affected by EMP** ticked (implants are electronic by default; armor and shields are not);
- **weapons** (melee and ranged) with the flag ticked.

Items in the bag, magazines, ammunition and plain gear are never affected. Each module has an **EMP protection** number in the item/weapon editor (negative = vulnerable). The character has an **EMP shielding** number (GM, top of the inventory) that is added to every module's check (a shielded suit, a Faraday cloak…).

## The check (per module)
| Side | Roll |
| --- | --- |
| Protection | d100 + module protection + character shielding |
| Pulse | d100 + EMP strength × ring share (100% / 50% / 25%) |

- Protection total higher than the pulse: **resisted**. A tie loses.
- Lost by 1–49: **offline** for the grenade's *Effect duration* note.
- Lost by **50 or more** (`EMP_BURN_MARGIN` in `emp.js`): **burned out** until the GM repairs it.
- Protection roll **95+** always resists; **5 or less** always burns the module out.
- A module never moves to a better state by rolling again: a burned module stays burned, an offline one can burn out.

## What offline / burned means
- The module gives **no bonuses and no abilities** (items' bonuses, implant skills, attack and bonus abilities, effects created by its abilities).
- The armor value of plates and the HP bonus of implants **stay** (they are physical).
- A weapon cannot be used for an attack: "Rifle is offline/burned out (EMP). The GM can restore it."
- The card shows ⚡ EMP *protection* and an **Offline · note** / **Burned out** pill to everyone. The GM gets **Restore system** (offline) or **Repair system** (burned out); the duration is only a note, nothing expires by itself.
- Templates keep the flags, protection and shielding, but reset offline/burned (a healthy character). Pool definitions carry the flags and strength, never the state.

## Log
The grenade entry gets a table per module: target, module, `d100 + protection + shielding = total`, `d100 + strength × share = total`, result (with critical marks and "was offline"). The target's own history gets "EMP: Cyber arm offline, Rifle resisted". Vehicles are ordinary tokens: their modules work the same way.

## Not done yet
Other damage types (fire, acid, cryo, shock) and per-round effects; protection from other types; automatic expiry of the duration; EMP damage to the body of non-electronic targets (there is none).

Tests: `scripts/emp.test.mjs` (rules), `scripts/empData.test.mjs` (data, templates, view), `scripts/emp.browser.test.mjs` (full flow), `scripts/empEditor.browser.test.mjs` (editor).
