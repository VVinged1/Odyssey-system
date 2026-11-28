# Item editor

- **Main fields** are always visible: type, name, quantity and the fields every item of that type needs (damage, accuracy, armor, CD…).
- **Optional groups** are collapsible, with a short summary on the right of the title:
  - *Electronics & durability*: Electronic flag, EMP protection (only visible while Electronic is ticked) and CD for weapons and implants ("⚡ EMP 10 · CD 1"); *Critical durability (CD)* for other usables and resources. Armor and shields keep their CD as a main field.
  - *Equipment slots*: closed while a slot is chosen ("Any part", "2 parts"), **open when none is** (a save with no slot opens it).
  - *Granted abilities* (implants): "none" / "2 abilities"; open when the implant has abilities.
  - *Passive bonuses* and *Range penalty reduction · per band*: closed while nothing is set, otherwise open, with an "N set" badge that follows what you type.
  Values in a closed group are still saved. Opening or closing a group is remembered while you switch the item type.
- **Duplicate** (GM, on every item, weapon, ammunition and magazine card): opens the editor as a **new** entry prefilled from the source, named "… copy". The copy is unequipped, undamaged (CD taken 0), online, quantity 1 (ammunition 0), and a weapon copy has no magazine mounted. Cancelling creates nothing. Saved items also land in the campaign item pool, as before.
- **Start from the campaign item pool**: a link at the top of a new-item dialog closes it and opens the pool, where any definition (everything you ever saved) can be given to the character.
- Tests: `scripts/editorSections.browser.test.mjs` (bonus/range groups), `scripts/editorGroups.browser.test.mjs` (the other groups, duplicate, pool link).
