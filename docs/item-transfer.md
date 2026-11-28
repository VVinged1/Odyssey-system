# Item transfer between characters

Weapons, items, ammunition and loose magazines can be given to another character from the inventory panel. Logic lives in `transfer.js`; both tokens are written in one `updateItems` call (`transferCharacterEntry` in `main.js`), so a rejected transfer changes neither side.

- **Drag:** grab the dotted handle on a card, drag, and drop on a character name in the bar that appears at the bottom while dragging. Pointer events are used, so it works with mouse, pen and touch. Esc or dropping elsewhere cancels. A single unit moves immediately; stacks ask for a quantity.
- **No button:** dragging is the only way to give. Recipients in the bar are ordered nearest first (by map position).
- **Dragging onto a token on the map is not possible:** the panel runs in its own frame and cannot see drops over Owlbear's canvas.
- **Rules:** equipped armor/shield/implants must be unequipped first (an implant keeps its abilities and bonuses, but active effects are dropped by unequipping). A mounted magazine travels with its weapon. Ammo types are matched by name/damage/penetration on the receiver, or created with 0 rounds. Weapon names that clash get a "(2)" suffix. Vehicles cannot give or receive. Players can give only from characters they control, to characters visible to them; the GM can use any.

- Usable items (medkits, repair kits, stims, grenades) are used by clicking their card. Armor, shields and implants keep their slot selector and Equip/Unequip button, because the slot has to be chosen.
