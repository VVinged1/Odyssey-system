# Armor classes and training penalties

Class is chosen by the total armor value of equipped, working armor: **light 1–70, medium 71–140, heavy 141–260, superheavy 261+**.

| Class | Without the skill | With the skill |
|---|---|---|
| Light | Agility -1, Endurance -1 | none |
| Medium | Agility -2, Endurance -2, Strength -2 | Parry skill -1 (armor over 70), movement -3 m, stealth bonus -30 (reminder) |
| Heavy | Agility -4, Endurance -5, Strength -4 | Parry skill -3, movement -6 m, stealth auto-fails and standing up costs movement and an action (reminder) |
| Superheavy | same as heavy | same as heavy |

Parry never drops below 0 and is only reduced when the character has the Parry skill. Movement penalties change the per-turn movement budget (see `movement.md`). Stealth, stun protection and the attacker's hit bonus against stunned targets are not modelled: they are shown as reminders in the effect name only.
