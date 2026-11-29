// Armor, shields and implants that give armor share one critical-durability (CD) pool: attacks that hit the part damage it,
// its CD adds to the body part's combined HP, and it stops working when the CD is gone. Other implants keep the older meaning
// of "body part CD bonus" (a permanent addition that takes no damage).
export const armorPooled = item => ['armor', 'shield'].includes(item?.kind) || (item?.kind === 'implant' && Number(item.armor) > 0 && Number(item.criticalMax) > 0);
