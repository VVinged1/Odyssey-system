import {playerBodyPartsView} from './ui/playerBodyParts.js';
import {implantAttacks,resolveAbilitySkill,activateImplantAbility} from './implantAbilities.js';
import {applyCheckedItemUse,itemUseSummary} from './itemUse.js';
import {scanSceneWalls} from './wallScan.js';
import { descriptionButton } from "./ui/descriptions.js";
import {movementBudget,recordMove,undoMove,resetMovement,setSpent,remainingMovement,crossedLimit,round1,MOVE_JITTER_PX} from './movement.js';
import {applyEmp} from './emp.js';
import {throwResolution,scatterOffset,blastDamage,blastBonuses,hasBlastEffect,blastTargets,blastFactor,resolveThrowCheck,rollThrowCheck,wallSegments,wallStats,lineBlocked} from './grenade.js';
import {createFieldDrafts,createTokenWriteQueue} from './fieldDrafts.js';
import {rangeAdjustment,rangeAdjustmentLabel,distanceMeters} from './rangeRules.js';
import {createTargetDistance} from './targetDistance.js';
import {arrangeCombatPanels} from './ui/combatLayout.js';
import {installCompactButtons} from './ui/compactButtons.js';
import {transferEntry} from './transfer.js';
import {CLOUDS,isCloudKind,desiredCloudEffects,reconcileCloudEffects,thermalActive,isCloudEffectId,blindFromClouds} from './cloud.js';
import {effectiveOdyssey,ATTRIBUTES,ARMOR_TRAINING,partWounds,adjustPartWound,useItemOnTracker,absorbEquipmentCritical,setCombinedPartHp,setCombinedPartMax,reconcileEquipment} from './characterRules.js';
import { compactHud } from "./ui/compactHud.js";
import { attributeCards, skillCards, effectChips } from "./ui/characterView.js";
import { installCharacterTools, formDialog } from "./ui/characterTools.js";
import { profileData } from "./profiles.js";
import { swapMagazine } from "./inventory.js";
import { Command, buildImage, buildLabel, buildPath, buildRuler, buildShape } from "@owlbear-rodeo/sdk";
import { reloadMagazine, getAmmoShot, consumeAmmo, effectiveArmor } from "./ammunition.js";
import {
  ABILITIES_SKILL_CATEGORY,
  APPLIED_SKILL_CATEGORY,
  BODY_ORDER,
  BODY_PART_SLOTS,
  BODY_PART_SLOT_LABELS,
  COMBAT_SKILL_CATEGORY,
  DEFAULT_ODYSSEY_SKILLS,
  MELEE_SKILL_NAME,
  META_KEY,
  OBR,
  PARRY_SKILL_NAME,
  canPlayerControlToken,
  clamp,
  enableActionResize,
  ensureOverlayForToken,
  formatOverlayText,
  getArmorTotal,
  getAvailableWeapons,
  getBodyTotals,
  getBodyPartNames,
  getBodyPartAttackPenalty,
  getBodyPartLabel,
  getCharacterName,
  getOdysseyData as getTokenOdysseyData,
  getTargetableBodyParts,
  getTrackerData,
  hasConfiguredSpecial,
  SHIELD_PART_NAME,
  SPECIAL_PART_NAME,
  isCharacterToken,
  isTrackedCharacter,
  removeOverlaysForToken,
  sanitizeTrackerData,
  sortCharacters,
  syncTrackedOverlays,
  updateTrackerData as persistTrackerData,
} from "./shared.js";
import {
  formatAttackOutcomeLabel,
  getAttackOutcomeIcon,
  resolveAttack,
  rollDice,
} from "./odyssey_rules.js";

const DEBUG_LOG_KEY = "com.codex.body-hp/debugLog";
const DEBUG_BROADCAST_CHANNEL = "com.codex.body-hp/debug";
const DEBUG_ENTRY_LIMIT = 50;
const TARGET_PICK_TOOL_ID = "com.codex.body-hp/attack-target-picker";
const TARGET_PICK_MODE_ID = "pick-target";
const TARGET_HIGHLIGHT_KEY = "com.codex.body-hp/local-attack-target";
const LOCAL_SELF_VIEW_KEY = "com.codex.body-hp/local-self-view";
const ATTACK_TARGET_CONTEXT_MENU_ID = "com.codex.body-hp/set-attack-target";
const SHOW_EMBEDDED_PUBLIC_LOG = false;
const EXTENSION_ICON_URL = new URL("./icon.svg", window.location.href).href;
const TARGET_PICK_CURSOR = `url("data:image/svg+xml,${encodeURIComponent(
  `<svg xmlns="http://www.w3.org/2000/svg" width="32" height="32" viewBox="0 0 32 32">
    <circle cx="16" cy="16" r="3.25" fill="#ef4444" stroke="#7f1d1d" stroke-width="1.5"/>
    <path d="M16 2v8M16 22v8M2 16h8M22 16h8" stroke="#ef4444" stroke-width="2.5" stroke-linecap="round"/>
    <path d="M16 6v4M16 22v4M6 16h4M22 16h4" stroke="#7f1d1d" stroke-width="1.2" stroke-linecap="round"/>
  </svg>`,
)}") 16 16, crosshair`;
const HUD_MODE = new URLSearchParams(window.location.search).get("hud") === "1";
let measuredTargetDistance=null,targetDistance=null;
function paintTargetDistance(reading) {
  measuredTargetDistance=reading;
  for(const node of document.querySelectorAll('[data-target-distance]'))node.textContent=reading?.sourceId===activeTokenId?reading.label:'—';
  paintRangeAdjustments();
}
function paintRangeAdjustments() {
  const token=getCharacterById(activeTokenId);if(!token)return;
  const odyssey=getOdysseyData(token);
  for(const node of document.querySelectorAll('[data-range-modifier]')) {
    const manual=node.dataset.rangeModifier==='manual',prefix=manual?'data-manual-attack-field':'data-attack-field';
    const weapon=getWeaponByName(token,getActionFieldValue(`[${prefix}="weaponName"]`));
    const skill=getActionFieldValue(`[${prefix}="skill"]`),raw=getActionFieldValue('[data-manual-attack-field="distanceMeters"]');
    const meters=manual?(String(raw??'').trim()===''?null:Number(raw)):(measuredTargetDistance?.sourceId===token.id?measuredTargetDistance.meters:null);
    const result=rangeAdjustment(weapon,meters,odyssey,skill);node.hidden=!result.category;node.textContent=rangeAdjustmentLabel(result);node.classList.toggle('bad',result.modifier<0);node.classList.toggle('good',result.modifier>0);
  }
}
function refreshTargetDistance() {
  if(!targetDistance)return;
  if(targetPickState.active){const source=getCharacterById(targetPickState.attackerTokenId);if(!source||!canUseToken(source)||source.id!==activeTokenId)void stopTargetPick();return;}
  const source=getCharacterById(activeTokenId),targetId=source?getOdysseyData(source).attackDraft.targetTokenId:'';
  const target=getCharacterById(targetId);
  if(source&&target&&target.visible!==false&&canUseToken(source))void targetDistance.measure(source,target);else paintTargetDistance(null);
}

document.documentElement.classList.toggle("od-hud-mode", HUD_MODE);
const CORE_COMBAT_SKILLS = Object.keys(DEFAULT_ODYSSEY_SKILLS);
const ATTACK_ONLY_EXCLUDED_SKILLS = new Set([PARRY_SKILL_NAME]);
const UNARMED_WEAPON_NAME = "Not Armed";
const TOKEN_EXPORT_FORMAT = "odyssey-token-profile";
const TOKEN_EXPORT_VERSION = 1;
const ATTRIBUTE_FIELDS = [
  ["Strength", "Strength"],
  ["Agility", "Agility"],
  ["Reaction", "Reaction"],
  ["Endurance", "Endurance"],
  ["Perception", "Perception"],
  ["Intelligence", "Intelligence"],
  ["Charisma", "Charisma"],
  ["Willpower", "Willpower"],
  ["Magic", "Magic"],
];

const ATTRIBUTE_UI_FIELDS = [
  ["Strength", "Strength"],
  ["Agility", "Agility"],
  ["Reaction", "Reaction"],
  ["Endurance", "Endurance"],
  ["Perception", "Perception"],
  ["Intelligence", "Intelligence"],
  ["Charisma", "Charisma"],
  ["Willpower", "Willpower"],
  ["Magic", "Magic"],
];

const ui = {
  roleBadge: document.getElementById("roleBadge"),
  refreshBtn: document.getElementById("refreshBtn"),
  syncBtn: document.getElementById("syncBtn"),
  scanWallsBtn: document.getElementById("scanWallsBtn"),
  zonesBtn: document.getElementById("zonesBtn"),
  newTurnBtn: document.getElementById("newTurnBtn"),
  statusBox: document.getElementById("statusBox"),
  selectionHint: document.getElementById("selectionHint"),
  selectedTokenPanel: document.getElementById("selectedTokenPanel"),
  debugConsole: document.getElementById("debugConsole"),
  clearDebugBtn: document.getElementById("clearDebugBtn"),
  trackedSection: document.getElementById("trackedSection"),
  trackedCount: document.getElementById("trackedCount"),
  trackedList: document.getElementById("trackedList"),
  allTokensSection: document.getElementById("allTokensSection"),
  allCount: document.getElementById("allCount"),
  allTokensList: document.getElementById("allTokensList"),
};

let characterTools = null;
let profileRollPending = false;
let playerRole = "PLAYER";
let playerId = "";
let playerName = "";
let playerColor = "#facc15";
let sceneItems = [];
let localSceneItems = [];
let selectionIds = [];
let activeTokenId = null;
let debugEntries = [];
let partyPlayers = [];
let sortedPartyPlayersCache = [];
let characterListCache = [];
let trackedCharacterListCache = [];
let charactersByIdCache = new Map();
let gmPrivateEntries = [];
let ammunitionAddOpen = false;
let weaponAddOpen = false;
let bodyPartAddOpen = false;
let skillAddOpen = false;
let skillPerkAddSkill = "";
const pendingLocalDebugEntryIds = new Set();
let pendingLocalDebugClear = false;
const collapsibleSectionState = new Map();
const attackFormDrafts = new Map();
const inputAutosaveTimers = new Map();
const pendingFieldDrafts=createFieldDrafts();
const queueTrackerWrite=createTokenWriteQueue();
let selectionPollTimer = null;
let renderScheduled = false;
let sceneSideEffectsTimer = null;
const targetPickState = {
  active: false,
  attackerTokenId: null,
  previousToolId: "",
  previousModeId: undefined,
  toolReady: false,
  restoring: false,
  pointResolve: null,
  blastRadius: 0,
};

function rebuildSceneCaches() {
  characterListCache = sortCharacters(sceneItems.filter(isCharacterToken));
  trackedCharacterListCache = characterListCache.filter(isTrackedCharacter);
  charactersByIdCache = new Map(characterListCache.map((item) => [item.id, item]));
}

function setSceneItems(items) {
  sceneItems = Array.isArray(items) ? items : [];
  rebuildSceneCaches();
}

function setLocalSceneItems(items) {
  localSceneItems = Array.isArray(items) ? items : [];
}

function setSelectionState(selection) {
  selectionIds = selection ?? [];
  scheduleMovementSync();
}

function setPartyPlayersState(players) {
  partyPlayers = players ?? [];
  sortedPartyPlayersCache = [...partyPlayers].sort((left, right) =>
    String(left?.name ?? "").localeCompare(String(right?.name ?? ""))
  );
}

function removeLocalItemsFromCache(ids) {
  if (!ids.length) return;
  const removeSet = new Set(ids);
  setLocalSceneItems(localSceneItems.filter((item) => !removeSet.has(item.id)));
}

function upsertLocalItemsInCache(items) {
  if (!items.length) return;
  const byId = new Map(localSceneItems.map((item) => [item.id, item]));
  for (const item of items) {
    byId.set(item.id, item);
  }
  setLocalSceneItems([...byId.values()]);
}

function scheduleRender() {
  if (renderScheduled) return;
  renderScheduled = true;
  window.requestAnimationFrame(() => {
    renderScheduled = false;
    render();
  });
}

function scheduleSceneSideEffects(items = sceneItems) {
  if (sceneSideEffectsTimer) {
    clearTimeout(sceneSideEffectsTimer);
  }

  sceneSideEffectsTimer = window.setTimeout(() => {
    sceneSideEffectsTimer = null;
    void syncLocalOwnedHiddenTokenViews(items).catch((error) => {
      console.warn("[Body HP] Unable to sync local hidden-token views", error);
    });
    void syncTargetHighlight().catch((error) => {
      console.warn("[Body HP] Unable to sync target highlight", error);
    });
  }, 60);
}

function sanitizeDebugEntries(raw) {
  if (!Array.isArray(raw)) return [];
  return raw
    .filter((entry) => entry && typeof entry === "object")
    .map((entry) => ({
      id: Number(entry.id) || Date.now(),
      title: String(entry.title ?? "Debug"),
      body: String(entry.body ?? ""),
      kind: String(entry.kind ?? "info"),
      timestamp: String(entry.timestamp ?? ""),
    }))
    .slice(0, DEBUG_ENTRY_LIMIT);
}

// Room metadata is limited to 16 KB. Long entries (e.g. a grenade with many targets) must not make
// the write fail, which would also block every later entry: keep the newest ones that fit, and
// shorten a single oversized entry instead of losing it.
const ROOM_LOG_BUDGET = 16000;
function fitDebugEntriesToRoom(entries, metadata) {
  const rows = [...entries], bytes = () => new TextEncoder().encode(JSON.stringify({ ...metadata, [DEBUG_LOG_KEY]: rows })).length;
  while (rows.length > 1 && bytes() > ROOM_LOG_BUDGET) rows.pop();
  while (rows.length === 1 && bytes() > ROOM_LOG_BUDGET && rows[0].body.length > 200) {
    const over = bytes() - ROOM_LOG_BUDGET;
    rows[0] = { ...rows[0], body: rows[0].body.slice(0, Math.max(100, rows[0].body.length - over - 40)).replace(/\n?[^\n]*$/, "") + "\n… (shortened to fit the room log)" };
  }
  return rows;
}

function mergeDebugEntries(...entryGroups) {
  const merged = new Map();

  for (const group of entryGroups) {
    for (const entry of sanitizeDebugEntries(group)) {
      merged.set(entry.id, entry);
    }
  }

  return [...merged.values()]
    .sort((left, right) => Number(right.id) - Number(left.id))
    .slice(0, DEBUG_ENTRY_LIMIT);
}

function setStatus(message, kind = "info") {
  ui.statusBox.textContent = message;
  ui.statusBox.className = `status ${kind}`;
  console[kind === "error" ? "error" : "log"](`[Body HP] ${message}`);
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

function getSkillCategory(odyssey, skillName) {
  const category = odyssey?.skillCategories?.[skillName];
  if (category === COMBAT_SKILL_CATEGORY) return COMBAT_SKILL_CATEGORY;
  if (category === ABILITIES_SKILL_CATEGORY) return ABILITIES_SKILL_CATEGORY;
  return APPLIED_SKILL_CATEGORY;
}

function getSkillStrengthBonusFlag(odyssey, skillName) {
  return Boolean(odyssey?.skillStrengthBonuses?.[skillName]);
}

function getSkillLabel(odyssey, skillName) {
  return String(odyssey?.skillLabels?.[skillName] ?? skillName).trim() || skillName;
}

function getSortedSkillEntries(odyssey) {
  return Object.entries(odyssey?.skills ?? {}).sort(([left], [right]) =>
    left.localeCompare(right),
  );
}

function getCombatSkillEntries(odyssey) {
  return getSortedSkillEntries(odyssey).filter(
    ([skillName]) => getSkillCategory(odyssey, skillName) === COMBAT_SKILL_CATEGORY,
  );
}

function getAbilitiesSkillEntries(odyssey) {
  return getSortedSkillEntries(odyssey).filter(
    ([skillName]) => getSkillCategory(odyssey, skillName) === ABILITIES_SKILL_CATEGORY,
  );
}

function getAttackSkillEntries(odyssey) {
  const assigned=implantAttacks(odyssey).map(w=>resolveAbilitySkill(odyssey,w.boundSkill)).filter(Boolean);
  return [...new Map([...getCombatSkillEntries(odyssey), ...getAbilitiesSkillEntries(odyssey),...assigned.map(key=>[key,odyssey.skills[key]])]).entries()].filter(
    ([skillName]) => !ATTACK_ONLY_EXCLUDED_SKILLS.has(skillName),
  );
}

function getAppliedSkillEntries(odyssey) {
  return getSortedSkillEntries(odyssey).filter(
    ([skillName]) => getSkillCategory(odyssey, skillName) === APPLIED_SKILL_CATEGORY,
  );
}

function buildSkillOptions(skillEntries, selectedValue = "", odyssey = null) {
  return skillEntries
    .map(
      ([key, value]) => `<option value="${escapeHtml(key)}" ${
        key === selectedValue ? "selected" : ""
      }>${escapeHtml(getSkillLabel(odyssey, key))} (${value})</option>`,
    )
    .join("");
}

function buildGroupedSkillOptions(odyssey, selectedValue = "") {
  const combatOptions = buildSkillOptions(getCombatSkillEntries(odyssey), selectedValue, odyssey);
  const abilitiesOptions = buildSkillOptions(getAbilitiesSkillEntries(odyssey), selectedValue, odyssey);
  const appliedOptions = buildSkillOptions(getAppliedSkillEntries(odyssey), selectedValue, odyssey);

  return [
    combatOptions ? `<optgroup label="Combat">${combatOptions}</optgroup>` : "",
    abilitiesOptions ? `<optgroup label="Abilities">${abilitiesOptions}</optgroup>` : "",
    appliedOptions ? `<optgroup label="Applied">${appliedOptions}</optgroup>` : "",
  ]
    .filter(Boolean)
    .join("");
}

function getTransientFieldKey(field) {
  if (!(field instanceof HTMLInputElement || field instanceof HTMLSelectElement)) {
    return "";
  }

  if(field.dataset.bodyField)return 'new-body:'+field.dataset.bodyField;
  if(field.dataset.weaponDraft){const row=field.closest('.weapon-entry');return 'weapon-draft:'+(row?.dataset.weaponType||'new')+':'+(row?.dataset.weaponIndex||'')+':'+field.dataset.weaponDraft+':'+(field.dataset.ammoId||'');}
  if(field.dataset.ammoDraft){const row=field.closest('.ammo-entry');return 'ammo-draft:'+(row?.dataset.ammoId||'new')+':'+field.dataset.ammoDraft;}
  if(field.dataset.skillPerkField)return 'new-perk:'+skillPerkAddSkill+':'+field.dataset.skillPerkField;
  if(field.dataset.action==='rename-body-part')return 'part-label:'+field.dataset.part;
  if (field.dataset.attackField === "ammoId" || field.dataset.manualAttackField === "ammoId") return "";
  if (field.dataset.attackField) return `attack:${field.dataset.attackField}`;
  if (field.dataset.manualAttackField) return `manual-attack:${field.dataset.manualAttackField}`;
  if (field.dataset.weaponMag !== undefined) return `inventory:weapon-mag:${field.dataset.weaponMag}`;
  if (field.dataset.magAmmo) return `inventory:mag-ammo:${field.dataset.magAmmo}`;
  if (field.dataset.equipPart) return `inventory:equip-part:${field.dataset.equipPart}`;
  if (field.dataset.profileModifier) return `profile:${field.dataset.profileModifier}`;
  if (field.dataset.rollField) return `roll:${field.dataset.rollField}`;
  if (field.dataset.rollCharField) return `roll-char:${field.dataset.rollCharField}`;
  if (field.dataset.rollSkillField) return `roll-skill:${field.dataset.rollSkillField}`;
  if (field.dataset.gmRollField) return `gm-roll:${field.dataset.gmRollField}`;
  if (field.dataset.skillField) return `new-skill:${field.dataset.skillField}`;
  if (field.dataset.weaponField) return `new-weapon:${field.dataset.weaponField}`;

  if (field.dataset.action === "select-owner-player") return "owner";
  if (field.dataset.action === "set-odyssey-skill") return `skill:${field.dataset.skill ?? ""}`;
  if (field.dataset.action === "set-skill-strength-bonus") {
    return `skill-strength:${field.dataset.skill ?? ""}`;
  }
  if (field.dataset.action === "set-odyssey-attribute") {
    return `attribute:${field.dataset.attribute ?? ""}`;
  }
  if (field.dataset.action === "set-weapon-name") {
    return `weapon-name:${field.dataset.weaponIndex ?? ""}`;
  }
  if (field.dataset.action === "set-weapon-damage") {
    return `weapon-damage:${field.dataset.weaponIndex ?? ""}`;
  }
  if (field.dataset.action === "set-weapon-accuracy") {
    return `weapon-accuracy:${field.dataset.weaponIndex ?? ""}`;
  }
  if (field.dataset.action === "set-field") {
    return `part:${field.dataset.part ?? ""}:${field.dataset.field ?? ""}`;
  }

  return "";
}

function shouldPreserveFieldValue(fieldKey, focusedKey) {
  return (
    fieldKey === focusedKey ||
    pendingFieldDrafts.get(ui.selectedTokenPanel.dataset.tokenId,fieldKey)||
    fieldKey.startsWith('new-body:')||fieldKey.startsWith('weapon-draft:')||fieldKey.startsWith('ammo-draft:')||fieldKey.startsWith('new-perk:')||
    fieldKey.startsWith("attack:") ||
    fieldKey.startsWith("manual-attack:") ||
    fieldKey.startsWith("inventory:") ||
    fieldKey.startsWith("profile:") ||
    fieldKey.startsWith("roll:") ||
    fieldKey.startsWith("roll-char:") ||
    fieldKey.startsWith("roll-skill:") ||
    fieldKey.startsWith("gm-roll:") ||
    fieldKey.startsWith("new-skill:") ||
    fieldKey.startsWith("new-weapon:")
  );
}

function captureSelectedPanelState() {
  ui.selectedTokenPanel.querySelectorAll("details[data-section-key]").forEach(section=>collapsibleSectionState.set(section.dataset.sectionKey,section.open));
  const renderedTokenId = String(ui.selectedTokenPanel.dataset.tokenId ?? "").trim();
  if (!renderedTokenId || !ui.selectedTokenPanel.childElementCount) return null;

  let focusedKey = "";
  let selectionStart = null;
  let selectionEnd = null;
  const activeField = document.activeElement;
  if (
    (activeField instanceof HTMLInputElement || activeField instanceof HTMLSelectElement) &&
    ui.selectedTokenPanel.contains(activeField)
  ) {
    focusedKey = getTransientFieldKey(activeField);
    if (
      activeField instanceof HTMLInputElement &&
      typeof activeField.selectionStart === "number" &&
      typeof activeField.selectionEnd === "number"
    ) {
      selectionStart = activeField.selectionStart;
      selectionEnd = activeField.selectionEnd;
    }
  }

  const fields = [];
  ui.selectedTokenPanel.querySelectorAll("input, select").forEach((field) => {
    if (!(field instanceof HTMLInputElement || field instanceof HTMLSelectElement)) return;
    const key = getTransientFieldKey(field);
    if (!key || !shouldPreserveFieldValue(key, focusedKey)) return;
    fields.push([
      key,
      field instanceof HTMLInputElement && field.type === "checkbox"
        ? { kind: "checkbox", checked: field.checked }
        : { kind: "value", value: pendingFieldDrafts.get(renderedTokenId,key)?.value ?? field.value },
    ]);
  });

  return {
    tokenId: renderedTokenId,
    fields,
    focusedKey,
    selectionStart,
    selectionEnd,
  };
}

function restoreSelectedPanelState(panelState) {
  if (!panelState || panelState.tokenId !== activeTokenId) return;

  const fieldValues = new Map(panelState.fields ?? []);
  let focusedField = null;

  ui.selectedTokenPanel.querySelectorAll("input, select").forEach((field) => {
    if (!(field instanceof HTMLInputElement || field instanceof HTMLSelectElement)) return;
    const key = getTransientFieldKey(field);
    if (!key || !fieldValues.has(key)) return;

    const nextValue = fieldValues.get(key);
    if (
      field instanceof HTMLInputElement &&
      field.type === "checkbox" &&
      nextValue &&
      typeof nextValue === "object" &&
      nextValue.kind === "checkbox"
    ) {
      field.checked = Boolean(nextValue.checked);
    } else {
      const normalizedValue =
        nextValue && typeof nextValue === "object" && nextValue.kind === "value"
          ? nextValue.value
          : typeof nextValue === "string"
            ? nextValue
            : "";
      if (field instanceof HTMLSelectElement) {
        const hasMatchingOption = Array.from(field.options).some(
          (option) => option.value === normalizedValue,
        );
        if (!hasMatchingOption) return;
      }
      field.value = (field.dataset.attackField === "rounds" || field.dataset.manualAttackField === "rounds")
        ? String(Math.max(1, Math.min(Number(normalizedValue) || 1, Number(field.max))))
        : normalizedValue;
    }
    if (key === panelState.focusedKey) {
      focusedField = field;
    }
  });

  if (!focusedField) return;

  focusedField.focus({ preventScroll: true });
  if (
    focusedField instanceof HTMLInputElement &&
    typeof panelState.selectionStart === "number" &&
    typeof panelState.selectionEnd === "number"
  ) {
    try {
      focusedField.setSelectionRange(panelState.selectionStart, panelState.selectionEnd);
    } catch (error) {
      console.warn("[Body HP] Unable to restore cursor position", error);
    }
  }
}

function getSortedPartyPlayers() {
  return sortedPartyPlayersCache;
}

function getCharacters() {
  return characterListCache;
}

function getTrackedCharacters() {
  return trackedCharacterListCache;
}

function getControllableCharacters() {
  return getTrackedCharacters().filter((token) =>
    canPlayerControlToken(playerRole, playerId, token)
  );
}

function getCharacterById(tokenId) {
  return charactersByIdCache.get(tokenId) ?? null;
}

function resolveActiveTokenId() {
  const characters = getCharacters();
  const selectedCharacterId = selectionIds.find((id) =>
    characters.some((character) => character.id === id)
  );

  if (selectedCharacterId) return selectedCharacterId;
  if (activeTokenId && characters.some((character) => character.id === activeTokenId)) {
    return activeTokenId;
  }

  if (playerRole !== "GM") {
    const firstControllable = getControllableCharacters()[0];
    if (firstControllable) return firstControllable.id;
  }

  const firstTracked = getTrackedCharacters()[0];
  if (firstTracked) return firstTracked.id;

  return characters[0]?.id ?? null;
}

function isEditable() {
  return playerRole === "GM";
}

function getOdysseyData(token){return getTokenOdysseyData(token,characterListCache);}
function canUseToken(token) {
  return canPlayerControlToken(playerRole, playerId, token,characterListCache);
}

function canEditTokenData(token) {
  return canUseToken(token);
}

function canViewAttackBlock(token) {
  return canUseToken(token);
}

function canViewBodyHpSummary(token) {
  return canUseToken(token);
}

function canViewDiceBlock(token) {
  return canUseToken(token);
}

function canViewOverlayPreview(token) {
  return canUseToken(token);
}

function applyLocalTrackerDataUpdate(tokenId, updater) {
  const nextItems = sceneItems.map((item) => {
    if (item.id !== tokenId) return item;
    const nextItem = structuredClone(item);
    nextItem.metadata ??= {};
    nextItem.metadata[META_KEY] = updater(getTrackerData(item));
    return nextItem;
  });

  setSceneItems(nextItems);
}

async function updateTrackerData(tokenId, updater) {
  return queueTrackerWrite(tokenId,async()=>{
  applyLocalTrackerDataUpdate(tokenId, updater);
  scheduleRender();
  try {
    await persistTrackerData(tokenId, updater);
  } catch (error) {
    setSceneItems(await OBR.scene.items.getItems());
    scheduleRender();
    throw error;
  }
  });
}

async function initializeCharacterToken(tokenId) {
  const token = getCharacterById(tokenId);
  if (!token || !isCharacterToken(token)) return false;
  const shouldInitialize = !isTrackedCharacter(token);
  if (!shouldInitialize) return false;

  await updateTrackerData(tokenId, (current) => current);
  await ensureOverlayForToken(tokenId);
  return shouldInitialize;
}

function resolveDefaultTargetTokenId(attackerId) {
  const visibleTargets = getCharacters().filter(
    (token) => token.id !== attackerId && token.visible !== false,
  );
  const otherSelected = selectionIds.find(
    (id) => id !== attackerId && visibleTargets.some((token) => token.id === id),
  );
  if (otherSelected) return otherSelected;
  const fallback = visibleTargets[0];
  return fallback?.id ?? "";
}

async function pushDebugEntry(title, body, kind = "info") {
  const entry = {
    id: Date.now() * 1000 + Math.floor(Math.random() * 1000),
    title,
    body,
    kind,
    timestamp: new Date().toLocaleTimeString(),
  };
  const metadata = await OBR.room.getMetadata();
  const nextEntries = mergeDebugEntries([entry], metadata?.[DEBUG_LOG_KEY], debugEntries);
  debugEntries = nextEntries;
  renderDebugConsole();
  characterTools?.syncPool();
  pendingLocalDebugEntryIds.add(entry.id);
  await OBR.broadcast.sendMessage(
    DEBUG_BROADCAST_CHANNEL,
    { type: "debug-entry", entry },
    { destination: "ALL" },
  );

  if (playerRole === "GM") {
    await OBR.room.setMetadata({
      [DEBUG_LOG_KEY]: fitDebugEntriesToRoom(nextEntries, metadata),
    });
  }
}

async function clearDebugConsole() {
  if (playerRole !== "GM") {
    setStatus("Only the GM can clear the debug console.", "error");
    return;
  }

  debugEntries = [];
  renderDebugConsole();
  pendingLocalDebugClear = true;
  await OBR.broadcast.sendMessage(
    DEBUG_BROADCAST_CHANNEL,
    { type: "debug-clear" },
    { destination: "ALL" },
  );
  await OBR.room.setMetadata({
    [DEBUG_LOG_KEY]: [],
  });
  setStatus("Debug console cleared.", "success");
}

function renderDebugConsole() {
  if (!debugEntries.length) {
    ui.debugConsole.innerHTML = `
      <div class="hint-box">
        <div class="field-label">Current viewer</div>
        <pre class="console-output">Name: ${escapeHtml(playerName || "Unknown")}
Player ID: ${escapeHtml(playerId || "Unavailable")}

Actions from all players and the GM will appear here after rolls and attacks.</pre>
      </div>`;
    return;
  }

  ui.debugConsole.innerHTML = debugEntries
    .map(
      (entry) => `
        <div class="debug-entry">
          <div class="debug-head">
            <div class="debug-title">${escapeHtml(entry.title)}</div>
            <div class="muted">${escapeHtml(entry.timestamp)}</div>
          </div>
          <pre class="console-output">${escapeHtml(entry.body)}</pre>
        </div>`
    )
    .join("");
}

async function loadSharedDebugConsole() {
  const metadata = await OBR.room.getMetadata();
  debugEntries = sanitizeDebugEntries(metadata?.[DEBUG_LOG_KEY]);
}

function arraysEqual(left, right) {
  if (left.length !== right.length) return false;
  return left.every((value, index) => value === right[index]);
}

async function handleSelectionChange(selection, allowInitialize = true) {
  const nextSelection = selection ?? [];
  setSelectionState(nextSelection);

  const selectedCharacterId = nextSelection.find((id) => charactersByIdCache.has(id));
  if (selectedCharacterId) {
    activeTokenId = selectedCharacterId;
    if (allowInitialize) {
      await initializeCharacterToken(selectedCharacterId);
    }
  } else if (activeTokenId && !charactersByIdCache.has(activeTokenId)) {
    activeTokenId = null;
  } else {
    activeTokenId = resolveActiveTokenId();
  }

  scheduleRender();
  await syncTargetHighlight();
}

function startSelectionPolling() {
  if (selectionPollTimer) {
    clearInterval(selectionPollTimer);
  }

  selectionPollTimer = setInterval(() => {
    void OBR.player
      .getSelection()
      .then((selection) => selection ?? [])
      .then((selection) => {
        if (!arraysEqual(selectionIds, selection)) {
          return handleSelectionChange(selection);
        }
        return null;
      })
      .catch((error) => {
        console.warn("[Body HP] Selection polling failed", error);
      });
  }, 1500);
}

function formatAttackDebug({
  range,
  distance,
  attackerName,
  targetName,
  targetPart,
  attackSkillName,
  attackSkillValue,
  weaponDamage,
  weaponAccuracy,
  strengthBonus,
  manualAttackBonuses,
  totalAttackBonuses,
  manualAttackPenalties,
  automaticTargetPenalty,
  effectAccuracy,
  totalAttackPenalties,
  defenseBonuses,
  defensePenalties,
  baseTargetParry,
  targetParry,
  parryMode,
  targetArmor,
  specialArmor,
  specialActive,
  result,
  beforeHp,
  afterHp,
  specialBeforeHp,
  specialAfterHp,
  beforeMinor,
  afterMinor,
  beforeSerious,
  afterSerious,
  critApplied,
  damageAppliedLabel,
  wallNote,
}) {
  const accuracyTable = formatTextTable(
    ["Side", "Attacking", "Defending"],
    [
      [
        "Accuracy",
        `${result.attackRoll} + ${attackSkillValue * 10} + ${totalAttackBonuses} - ${totalAttackPenalties} = ${result.attackTotal}`,
        `${result.defenseRoll} + ${targetParry * 10} + ${defenseBonuses} - ${defensePenalties} = ${result.defenseTotal}`,
      ],
      [
        "Damage",
        `${result.attackTotal} + ${weaponDamage}`,
        `${result.defenseTotal} + ${targetArmor}`,
      ],
      [
        "Result",
        `${result.damage?.totalAttack ?? result.attackTotal}`,
        `${result.damage?.totalDefense ?? result.defenseTotal}`,
      ],
    ],
  );

  const damageRows = [
    ["Attacker", attackerName],
    ["Target", `${targetName} -> ${targetPart}`],
    ["Attack Skill", `${attackSkillName} (${attackSkillValue})`],
    ["Strength Bonus", strengthBonus],
    ["Weapon Accuracy", weaponAccuracy],
    ...(range?.category?[["Weapon range",rangeAdjustmentLabel(range)]]:[]),
    ["Manual Attack Bonus", manualAttackBonuses],
    ["Total Attack Bonus", totalAttackBonuses],
    ["Manual Attack Penalty", manualAttackPenalties],
    ["Auto Target Penalty", automaticTargetPenalty],
    ...(effectAccuracy ? [["Effect accuracy (cloud…)", effectAccuracy]] : []),
    ["Parry Mode", getParryModeLabel(parryMode)],
    ...(distance?[["Target distance",distance.label]]:[]),
    ...(wallNote?[["Wall",wallNote]]:[]),
    ["Base Parry", baseTargetParry],
    ["Effective Parry", targetParry],
    ["Armor", targetArmor],
  ];

  if (specialActive) {
    damageRows.push(["Special Armor", specialArmor]);
    damageRows.push(["Special CD", formatStateTransition(specialBeforeHp, specialAfterHp)]);
  }

  damageRows.push(
    ["Outcome", formatAttackOutcomeLabel(result.outcome)],
    ["Applied Damage", damageAppliedLabel ?? formatAppliedDamageLabel(result.damage, critApplied)],
    ["Damage Diff", result.damage?.damageDiff ?? 0],
    ["Damage Label", result.damage?.label ?? "No damage"],
    ["Applied Min/Sir/Crit", `${result.damage?.minor ?? 0} / ${result.damage?.serious ?? 0} / ${result.damage?.crit ?? 0}`],
    ["Converted Crit", critApplied],
  );

  const damageTable = formatTextTable(
    ["Parameter", "Value"],
    damageRows,
  );

  return [
    `Damage Applied: ${damageAppliedLabel ?? formatAppliedDamageLabel(result.damage, critApplied)}`,
    `Result: ${formatAttackOutcomeLabel(result.outcome)}`,
    "",
    accuracyTable,
    "",
    damageTable,
  ].join("\n");
}

function projectPartDamage(part, damage) {
  const next = {
    current: Number(part?.current) || 0,
    max: Number(part?.max) || 0,
    armor: Number(part?.armor) || 0,
    minor: Number(part?.minor) || 0,
    serious: Number(part?.serious) || 0,
  };

  next.minor = Math.max(0, next.minor + (Number(damage?.minor) || 0));
  next.serious = Math.max(0, next.serious + (Number(damage?.serious) || 0));

  const promotedSerious = Math.floor(next.minor / 4);
  next.minor %= 4;
  next.serious += promotedSerious;

  const convertedCrit = Math.floor(next.serious / 2);
  next.serious %= 2;

  const directCrit = Math.max(0, Number(damage?.crit) || 0);
  const totalCrit = directCrit + convertedCrit;
  next.current = clamp(next.current - totalCrit, 0, next.max);

  return {
    ...next,
    critApplied: totalCrit,
  };
}

function getNormalizedPartState(part) {
  return {
    current: Number(part?.current) || 0,
    max: Number(part?.max) || 0,
    armor: Number(part?.armor) || 0,
    minor: Number(part?.minor) || 0,
    serious: Number(part?.serious) || 0,
  };
}

function projectDamageWithSpecialProtection({
  specialPart,
  targetPart,
  damage,
  targetPartName,
}) {
  const normalizedSpecial = getNormalizedPartState(specialPart);
  const normalizedTarget = getNormalizedPartState(targetPart);

  if (!damage) {
    return {
      specialProjectedState: normalizedSpecial,
      projectedTargetState: {
        ...normalizedTarget,
        critApplied: 0,
      },
      specialActive: false,
      specialArmor: 0,
      damageAppliedLabel: "No Damage",
    };
  }

  const specialActive =
    hasConfiguredSpecial({ body: { [SPECIAL_PART_NAME]: normalizedSpecial } }) &&
    normalizedSpecial.max > 0 &&
    normalizedSpecial.current > 0;

  if (!specialActive) {
    const projectedTargetState = projectPartDamage(normalizedTarget, damage);
    return {
      specialProjectedState: normalizedSpecial,
      projectedTargetState,
      specialActive: false,
      specialArmor: 0,
      damageAppliedLabel: formatAppliedDamageLabel(damage, projectedTargetState.critApplied ?? 0),
    };
  }

  const specialProjectedState = projectPartDamage(normalizedSpecial, damage);
  const absorbedHp = Math.max(0, normalizedSpecial.current - specialProjectedState.current);
  const totalSpecialCrit = Math.max(0, Number(specialProjectedState.critApplied) || 0);
  const specialCritApplied = Math.min(totalSpecialCrit, absorbedHp);
  const overflowCrit = Math.max(0, totalSpecialCrit - specialCritApplied);
  const overflowDamage = overflowCrit > 0 ? { crit: overflowCrit, serious: 0, minor: 0 } : null;
  const projectedTargetState = overflowDamage
    ? projectPartDamage(normalizedTarget, overflowDamage)
    : {
        ...normalizedTarget,
        critApplied: 0,
      };
  const specialAppliedLabel = formatAppliedDamageLabel(
    {
      serious: damage.serious,
      minor: damage.minor,
    },
    specialCritApplied,
  );
  const targetAppliedLabel = overflowDamage
    ? formatAppliedDamageLabel(overflowDamage, projectedTargetState.critApplied ?? 0)
    : "No Damage";

  let damageAppliedLabel = "No Damage";
  if (specialAppliedLabel !== "No Damage") {
    damageAppliedLabel = `Special ${specialAppliedLabel}`;
  }
  if (targetAppliedLabel !== "No Damage") {
    damageAppliedLabel =
      damageAppliedLabel === "No Damage"
        ? `${targetPartName} ${targetAppliedLabel}`
        : `${damageAppliedLabel}; ${targetPartName} ${targetAppliedLabel}`;
  }

  return {
    specialProjectedState,
    projectedTargetState,
    specialActive: true,
    specialArmor: normalizedSpecial.armor,
    damageAppliedLabel,
  };
}

function formatRawDiceRolls(result) {
  return result.rolls.join(", ");
}

function formatDiceRollsWithModifier(result) {
  const modifier = Number(result.modifier) || 0;
  return result.rolls.map((roll) => (Number(roll) || 0) + modifier).join(", ");
}

function buildDiceRollSummary(diceLabel, result) {
  return `Rolled ${diceLabel}: raw [${formatRawDiceRolls(result)}], sum ${result.subtotal}, with modifier ${formatDiceRollsWithModifier(result)}`;
}

function formatOverlayPreviewText(data) {
  return `Armor Total ${getArmorTotal(data)}\n${formatOverlayText(data)}`;
}

function formatDiceDebug({ tokenName, result }) {
  return formatTextTable(
    ["Parameter", "Value"],
    [
      ["Actor", tokenName],
      ["Dice", `${result.count}d${result.sides}`],
      ["Raw Dice", formatRawDiceRolls(result)],
      ["Dice Sum", result.subtotal],
      ["With Modifier", formatDiceRollsWithModifier(result)],
    ],
  );
}

function getCurrentPlayerColor() {
  return String(
    playerColor ||
      partyPlayers.find((player) => player?.id === playerId)?.color ||
      "#facc15",
  );
}

function getParryDivisor(mode) {
  if (mode === "off") return 0;
  const numeric = Number(mode);
  if (Number.isInteger(numeric) && numeric >= 1 && numeric <= 5) {
    return numeric;
  }
  return 1;
}

function getParryModeLabel(mode) {
  if (mode === "off") return "Ignore Parry";
  const divisor = getParryDivisor(mode);
  return `${divisor} Opponent${divisor === 1 ? "" : "s"}`;
}

function formatAppliedDamageLabel(damage, critApplied = 0) {
  const parts = [];
  const totalCrit = Math.max(0, Number(critApplied) || 0);
  const serious = Math.max(0, Number(damage?.serious) || 0);
  const minor = Math.max(0, Number(damage?.minor) || 0);

  if (totalCrit > 0) {
    parts.push(`${totalCrit} Crit`);
  }
  if (serious > 0) {
    parts.push(`${serious} Serious`);
  }
  if (minor > 0) {
    parts.push(`${minor} Minor`);
  }

  return parts.length ? parts.join(", ") : "No Damage";
}

function formatStateTransition(before, after) {
  if (before == null || after == null) return "-";
  return `${before} -> ${after}`;
}

function getCheckResultIcon(resultLabel) {
  return String(resultLabel).trim() === "Check Passed" ? "✅" : "❌";
}

function formatCheckResultLabel(resultLabel) {
  const normalized = String(resultLabel).trim() || "Check Failed";
  return `${getCheckResultIcon(normalized)} ${normalized}`;
}

function getResolvedCheckResultIcon(resultLabel) {
  const normalized = String(resultLabel).trim();
  if (normalized === "Critical Success") return "🎯";
  if (normalized === "Critical Failure") return "💀";
  if (normalized === "Check Passed") return "✅";
  return "❌";
}

function isResolvedCheckResultSuccess(resultLabel) {
  const normalized = String(resultLabel).trim();
  return normalized === "Check Passed" || normalized === "Critical Success";
}

function formatResolvedCheckResultLabel(resultLabel) {
  const normalized = String(resultLabel).trim() || "Check Failed";
  return `${getResolvedCheckResultIcon(normalized)} ${normalized}`;
}

function formatRollCharDebug({ tokenName, attributeLabel, result }) {
  return [
    `Character: ${tokenName}`,
    `Characteristic: ${attributeLabel}`,
    `${formatResolvedCheckResultLabel(result.result)}`,
    "",
    formatTextTable(
      ["Roll", "Base Attribute", "Modifier", "Final Attribute"],
      [[result.roll, result.baseAttribute, result.modifier, result.finalAttribute]],
    ),
  ].join("\n");
}

function formatRollSkillDebug({ tokenName, skillName, result }) {
  return [
    `Character: ${tokenName}`,
    `Skill: ${skillName}`,
    `${formatResolvedCheckResultLabel(result.result)}`,
    "",
    formatTextTable(
      ["Parameter", "Value"],
      [
        ["First Roll", `${result.rollPrimary} + ${result.baseSkill * 10} + ${result.modifier} = ${result.totalPrimary}`],
        ["Second Roll", `${result.rollSecondary} = ${result.totalSecondary}`],
      ],
    ),
  ].join("\n");
}

function formatTextTable(headers, rows) {
  const normalizedHeaders = headers.map((cell) => String(cell ?? ""));
  const normalizedRows = rows.map((row) => row.map((cell) => String(cell ?? "")));
  const widths = normalizedHeaders.map((header, columnIndex) =>
    Math.max(
      header.length,
      ...normalizedRows.map((row) => (row[columnIndex] ?? "").length),
    ),
  );

  const renderBorder = (left, middle, right, fill) =>
    `${left}${widths.map((width) => fill.repeat(width + 2)).join(middle)}${right}`;
  const renderRow = (row) =>
    `│ ${row
      .map((cell, columnIndex) => String(cell ?? "").padEnd(widths[columnIndex], " "))
      .join(" │ ")} │`;

  return [
    renderBorder("╒", "╤", "╕", "═"),
    renderRow(normalizedHeaders),
    renderBorder("╞", "╪", "╡", "═"),
    ...normalizedRows.map(renderRow),
    renderBorder("╘", "╧", "╛", "═"),
  ].join("\n");
}

function getAttackDraft(token, data, targetCharacters) {
  const availableWeapons = getAttackSelectableWeapons(token);
  const defaultWeapon = getDefaultAttackWeapon(token);
  const stored = attackFormDrafts.get(token.id) ?? {};
  const persistedTargetTokenId = String(data.odyssey?.attackDraft?.targetTokenId ?? "").trim();
  const persistedTargetTokenName = String(data.odyssey?.attackDraft?.targetTokenName ?? "").trim();
  const combatSkillNames = getAttackSkillEntries(data.odyssey).map(([skillName]) => skillName);
  const fallbackSkill =
    combatSkillNames[0] ??
    CORE_COMBAT_SKILLS.find((key) => key in data.odyssey.skills) ??
    CORE_COMBAT_SKILLS[0];
  const hasStoredTargetTokenId = Object.prototype.hasOwnProperty.call(stored, "targetTokenId");
  const draftTargetTokenId = persistedTargetTokenId ||
    (hasStoredTargetTokenId ? String(stored.targetTokenId ?? "").trim() : null);
  const draftTargetTokenName =
    persistedTargetTokenName || String(stored.targetTokenName ?? "").trim();
  const targetTokenId =
    draftTargetTokenId && draftTargetTokenId !== token.id
      ? draftTargetTokenId
      : "";
  const resolvedTarget = targetTokenId
    ? targetCharacters.find((target) => target.id === targetTokenId) ?? null
    : null;
  const storedWeaponName = String(stored.weaponName ?? "").trim();
  const selectedWeapon =
    availableWeapons.find((weapon) => (weapon.selectionKey ?? weapon.name) === storedWeaponName) ?? defaultWeapon;

  return {
    skill: combatSkillNames.includes(stored.skill)
      ? stored.skill
      : fallbackSkill,
    targetTokenId,
    targetTokenName: resolvedTarget ? getCharacterName(resolvedTarget) : draftTargetTokenName,
    targetPart:
      String(stored.targetPart ?? "").trim() && stored.targetPart !== SPECIAL_PART_NAME
        ? String(stored.targetPart).trim()
        : "Torso",
    weaponName: selectedWeapon?.selectionKey ?? selectedWeapon?.name ?? defaultWeapon.name,
    weaponDamage: stored.weaponDamage ?? String(selectedWeapon?.damage ?? defaultWeapon.damage ?? 0),
    weaponAccuracy: String(selectedWeapon?.accuracy ?? defaultWeapon.accuracy ?? 0),
    attackBonuses: stored.attackBonuses ?? "0",
    attackPenalties: stored.attackPenalties ?? "0",
    manualAttackBonuses: stored.manualAttackBonuses ?? stored.attackBonuses ?? "0",
    manualAttackPenalties: stored.manualAttackPenalties ?? stored.attackPenalties ?? "0",
    defenseBonuses: stored.defenseBonuses ?? "0",
    defensePenalties: stored.defensePenalties ?? "0",
    distanceMeters: stored.distanceMeters ?? "",
    manualArmor: stored.manualArmor ?? "0",
    manualParry: stored.manualParry ?? "0",
    rounds: stored.rounds ?? "1",
    parryMode: ["off", "1", "2", "3", "4", "5"].includes(String(stored.parryMode))
      ? String(stored.parryMode)
      : (getOdysseyData(token).preferences?.parryMode || "off"),
  };
}

function saveAttackDraftValue(tokenId, field, value) {
  if (!tokenId || !field) return;
  const current = attackFormDrafts.get(tokenId) ?? {};
  attackFormDrafts.set(tokenId, {
    ...current,
    [field]: value,
  });
}

function getSharedAttackDraftField(manualField) {
  if (manualField === "distanceMeters") return "distanceMeters";
  if (manualField === "rounds") return "rounds";
  if (manualField === "targetPart") return "targetPart";
  if (manualField === "skill") return "skill";
  if (manualField === "weaponName") return "weaponName";
  if (manualField === "weaponDamage") return "weaponDamage";
  if (manualField === "attackBonuses") return "manualAttackBonuses";
  if (manualField === "attackPenalties") return "manualAttackPenalties";
  if (manualField === "manualArmor") return "manualArmor";
  if (manualField === "manualParry") return "manualParry";
  return "";
}

function buildWeaponOptions(weapons, selectedWeaponName = "") {
  return weapons
    .map(
      (weapon) => `<option value="${escapeHtml(weapon.selectionKey ?? weapon.name)}" ${
        (weapon.selectionKey ?? weapon.name) === selectedWeaponName ? "selected" : ""
      }>${escapeHtml(weapon.name)} (${weapon.rangedIndex == null ? `DMG ${weapon.damage}, ` : `Ammo ${weapon.loaded}/${weapon.capacity}, `}ACC ${weapon.accuracy >= 0 ? "+" : ""}${weapon.accuracy})</option>`,
    )
    .join("");
}

function getAttackSelectableWeapons(token) {
  const odyssey = getOdysseyData(token);
  const meleeWeapons = odyssey.weapons?.melee ?? [];
  return [
    { name: UNARMED_WEAPON_NAME, damage: 0, accuracy: 0 },
    ...meleeWeapons,
    ...implantAttacks(odyssey),
    ...(odyssey.weapons?.ranged ?? []).map((weapon, rangedIndex) => ({ ...weapon, damage: 0, rangedIndex, selectionKey: `ranged:${weapon.id}` })),
  ];
}

function getDefaultAttackWeapon(token) {
  const odyssey = getOdysseyData(token);
  const meleeWeapons = odyssey.weapons?.melee ?? [];
  return meleeWeapons[0] ?? { name: UNARMED_WEAPON_NAME, damage: 0, accuracy: 0 };
}

function getWeaponByName(token, weaponName) {
  const normalizedWeaponName = String(weaponName ?? "").trim();
  const weapons = getAttackSelectableWeapons(token);
  return weapons.find((weapon) => (weapon.selectionKey ?? weapon.name) === normalizedWeaponName) ?? getDefaultAttackWeapon(token);
}

function syncAttackWeaponInputs(tokenId, weaponName, weaponDamage, weaponAccuracy = 0) {
  scheduleRender();
  if (!tokenId) return;

  const chosen=getWeaponByName(getCharacterById(tokenId),weaponName);if(chosen.implantId){const skill=resolveAbilitySkill(getOdysseyData(getCharacterById(tokenId)),chosen.boundSkill);if(skill){saveAttackDraftValue(tokenId,'skill',skill);ui.selectedTokenPanel.querySelectorAll('[data-attack-field="skill"],[data-manual-attack-field="skill"],[data-hud-attack-field="skill"]').forEach(field=>field.value=skill);}}
  saveAttackDraftValue(tokenId, "weaponName", weaponName);
  saveAttackDraftValue(tokenId, "weaponDamage", String(weaponDamage));
  saveAttackDraftValue(tokenId, "weaponAccuracy", String(weaponAccuracy));

  const attackWeaponSelect = ui.selectedTokenPanel.querySelector('[data-attack-field="weaponName"]');
  if (attackWeaponSelect instanceof HTMLSelectElement) {
    const hasOption = Array.from(attackWeaponSelect.options).some(
      (option) => option.value === weaponName,
    );
    if (hasOption) {
      attackWeaponSelect.value = weaponName;
    }
  }

  const manualWeaponSelect = ui.selectedTokenPanel.querySelector('[data-manual-attack-field="weaponName"]');
  if (manualWeaponSelect instanceof HTMLSelectElement) {
    const hasOption = Array.from(manualWeaponSelect.options).some(
      (option) => option.value === weaponName,
    );
    if (hasOption) {
      manualWeaponSelect.value = weaponName;
    }
  }

  ui.selectedTokenPanel
    .querySelectorAll('[data-attack-field="weaponDamage"], [data-manual-attack-field="weaponDamage"]')
    .forEach((field) => {
      if (field instanceof HTMLInputElement) {
        field.value = String(weaponDamage);
      }
    });

  ui.selectedTokenPanel
    .querySelectorAll("[data-weapon-accuracy-display]")
    .forEach((field) => {
      field.textContent = `${weaponAccuracy >= 0 ? "+" : ""}${weaponAccuracy}`;
    });
}

function sanitizeFileName(value) {
  return String(value ?? "")
    .trim()
    .replace(/[<>:"/\\|?*\u0000-\u001F]/g, "-")
    .replace(/\s+/g, "_")
    .slice(0, 80) || "token";
}

function buildTokenExportPayload(token) {
  return {format:TOKEN_EXPORT_FORMAT, version:TOKEN_EXPORT_VERSION, exportedAt:new Date().toISOString(), tokenName:getCharacterName(token), data:profileData(getTrackerData(token))};
}
function normalizeImportedTokenPayload(raw) {
  if (!raw || typeof raw !== "object") throw new Error("Invalid token profile.");
  const source = raw.format === TOKEN_EXPORT_FORMAT && raw.data ? raw.data : raw.trackerData ?? raw;
  return profileData(sanitizeTrackerData(source));
}

function downloadTextFile(filename, content, mimeType = "application/json") {
  const blob = new Blob([content], { type: `${mimeType};charset=utf-8` });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => {
    URL.revokeObjectURL(url);
  }, 0);
}

async function exportSelectedTokenData() {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can export token data.", "error");
    return;
  }

  const payload = buildTokenExportPayload(token);
  const timestamp = new Date().toISOString().slice(0, 10);
  const fileName = `${sanitizeFileName(getCharacterName(token))}-${timestamp}.odyssey-token.json`;
  downloadTextFile(fileName, JSON.stringify(payload, null, 2));
  setStatus(`Exported ${getCharacterName(token)} data to ${fileName}.`, "success");
}

function openTokenImportPicker() {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can import token data.", "error");
    return;
  }

  const input = ui.selectedTokenPanel.querySelector("[data-token-import-input]");
  if (!(input instanceof HTMLInputElement)) {
    setStatus("Import control is not available for this token.", "error");
    return;
  }
  input.value = "";
  input.click();
}

async function importSelectedTokenData(file) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can import token data.", "error");
    return;
  }
  if (!(file instanceof File)) {
    setStatus("Choose an import file first.", "error");
    return;
  }

  const text = await file.text();
  let parsed;
  try {
    parsed = JSON.parse(text);
  } catch (error) {
    throw new Error("Import file must contain valid JSON.");
  }

  const imported = normalizeImportedTokenPayload(parsed);
  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.enabled = imported.enabled;
    next.minor = imported.minor;
    next.serious = imported.serious;
    next.body = structuredClone(imported.body);
    next.odyssey.skills = structuredClone(imported.odyssey.skills);
    next.odyssey.skillCategories = structuredClone(imported.odyssey.skillCategories);
    next.odyssey.skillStrengthBonuses = structuredClone(imported.odyssey.skillStrengthBonuses);
    next.odyssey.skillLabels = structuredClone(imported.odyssey.skillLabels);
    next.odyssey.skillPerks = structuredClone(imported.odyssey.skillPerks);
    next.odyssey.attributes = structuredClone(imported.odyssey.attributes);
    next.odyssey.weapons = structuredClone(imported.odyssey.weapons);
    next.odyssey.ammunition = structuredClone(imported.odyssey.ammunition);
    next.odyssey.inventory = structuredClone(imported.odyssey.inventory);
    return next;
  });
  await ensureOverlayForToken(token.id);
  const fallbackWeapon = getDefaultAttackWeapon(getCharacterById(token.id) ?? token);
  syncAttackWeaponInputs(
    token.id,
    fallbackWeapon.name,
    fallbackWeapon.damage,
    fallbackWeapon.accuracy ?? 0,
  );
  setStatus(`Imported token data into ${getCharacterName(token)}.`, "success");
}

async function persistAttackTargetToken(tokenId, targetTokenId) {
  if (!tokenId) return;

  const token = getCharacterById(tokenId);
  if (!token) return;

  const normalizedTargetTokenId = String(targetTokenId ?? "").trim();
  const targetToken = normalizedTargetTokenId ? getCharacterById(normalizedTargetTokenId) : null;
  const normalizedTargetTokenName = targetToken ? getCharacterName(targetToken) : "";
  const currentAttackDraft = getOdysseyData(token).attackDraft ?? {};
  const currentTargetTokenId = String(currentAttackDraft.targetTokenId ?? "").trim();
  const currentTargetTokenName = String(currentAttackDraft.targetTokenName ?? "").trim();
  if (
    currentTargetTokenId === normalizedTargetTokenId &&
    currentTargetTokenName === normalizedTargetTokenName
  ) {
    return;
  }

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.odyssey ??= structuredClone(getTrackerData(token).odyssey);
    next.odyssey.attackDraft ??= { targetTokenId: "", targetTokenName: "" };
    next.odyssey.attackDraft.targetTokenId = normalizedTargetTokenId;
    next.odyssey.attackDraft.targetTokenName = normalizedTargetTokenName;
    return next;
  });
}

async function assignAttackTarget(attacker, target, successMessage) {
  if (!attacker || !isCharacterToken(attacker)) {
    setStatus("Select an attacker token first.", "error");
    return false;
  }

  if (!canUseToken(attacker)) {
    setStatus("You cannot roll for this attacker token.", "error");
    return false;
  }

  if (!target || !isCharacterToken(target)) {
    setStatus("Choose a valid target token.", "error");
    return false;
  }

  if (target.visible === false) {
    setStatus("Hidden tokens cannot be targeted.", "error");
    return false;
  }

  if (target.id === attacker.id) {
    setStatus("Attacker and target must be different tokens.", "error");
    return false;
  }

  saveAttackDraftValue(attacker.id, "targetTokenId", target.id);
  saveAttackDraftValue(attacker.id, "targetTokenName", getCharacterName(target));
  await persistAttackTargetToken(attacker.id, target.id);
  activeTokenId = attacker.id;
  scheduleRender();

  const targetField = ui.selectedTokenPanel.querySelector('[data-attack-field="targetTokenId"]');
  if (targetField instanceof HTMLInputElement || targetField instanceof HTMLSelectElement) {
    targetField.value = target.id;
  }

  await syncTargetHighlight();
  setStatus(successMessage || `Target set to ${getCharacterName(target)}.`, "success");
  return true;
}

function buildCircleCommands(radius, segments = 28) {
  const safeRadius = Math.max(radius, 8);
  const commands = [];

  for (let index = 0; index <= segments; index += 1) {
    const angle = (Math.PI * 2 * index) / segments - Math.PI / 2;
    const x = Math.cos(angle) * safeRadius;
    const y = Math.sin(angle) * safeRadius;

    if (index === 0) {
      commands.push([Command.MOVE, x, y]);
    } else {
      commands.push([Command.LINE, x, y]);
    }
  }

  commands.push([Command.CLOSE]);
  return commands;
}

function isLocalTargetHighlight(item) {
  return Boolean(item?.metadata?.[TARGET_HIGHLIGHT_KEY]);
}

async function clearTargetHighlight() {
  const highlightIds = localSceneItems
    .filter(isLocalTargetHighlight)
    .map((item) => item.id);

  if (highlightIds.length) {
    await OBR.scene.local.deleteItems(highlightIds);
    removeLocalItemsFromCache(highlightIds);
  }
}

async function buildTargetHighlightItem(targetToken) {
  let bounds = null;
  try {
    bounds = await OBR.scene.items.getItemBounds([targetToken.id]);
  } catch (error) {
    console.warn("[Body HP] Unable to read target bounds for highlight", error);
  }

  const width = Math.max(
    bounds?.width ?? 0,
    (targetToken.width || 140) * Math.abs(targetToken.scale?.x ?? 1),
    56,
  );
  const height = Math.max(
    bounds?.height ?? 0,
    (targetToken.height || 140) * Math.abs(targetToken.scale?.y ?? 1),
    56,
  );
  const diameter = Math.max(24, Math.min(width, height));
  const radius = diameter / 2;
  const center = bounds?.center ?? targetToken.position;

  return buildPath()
    .name(`Attack Target: ${getCharacterName(targetToken)}`)
    .commands(buildCircleCommands(radius))
    .position(center)
    .rotation(0)
    .attachedTo(targetToken.id)
    .disableAttachmentBehavior(["ROTATION"])
    .layer("ATTACHMENT")
    .locked(true)
    .disableHit(true)
    .fillColor(getCurrentPlayerColor())
    .fillOpacity(0.22)
    .strokeColor(getCurrentPlayerColor())
    .strokeOpacity(0)
    .strokeWidth(0)
    .metadata({
      [TARGET_HIGHLIGHT_KEY]: {
        playerId,
        playerName,
        attackerTokenId: activeTokenId ?? "",
        targetTokenId: targetToken.id,
      },
    })
    .build();
}

async function syncTargetHighlight() {
  const attacker = getCharacterById(activeTokenId);
  if (!attacker || !isCharacterToken(attacker) || !canViewAttackBlock(attacker)) {
    await clearTargetHighlight();
    return;
  }

  const targetCharacters = getCharacters().filter(
    (item) => item.id !== attacker.id && item.visible !== false,
  );
  const draft = getAttackDraft(attacker, getTrackerData(attacker), targetCharacters);
  const target = getCharacterById(draft.targetTokenId);
  const existingHighlights = localSceneItems.filter(isLocalTargetHighlight);

  if (!target || !isCharacterToken(target) || target.visible === false || target.id === attacker.id) {
    if (existingHighlights.length) {
      const highlightIds = existingHighlights.map((item) => item.id);
      await OBR.scene.local.deleteItems(highlightIds);
      removeLocalItemsFromCache(highlightIds);
    }
    return;
  }

  if (
    existingHighlights.length === 1 &&
    existingHighlights[0]?.metadata?.[TARGET_HIGHLIGHT_KEY]?.targetTokenId === target.id &&
    existingHighlights[0]?.metadata?.[TARGET_HIGHLIGHT_KEY]?.attackerTokenId === attacker.id
  ) {
    return;
  }

  if (existingHighlights.length) {
    const highlightIds = existingHighlights.map((item) => item.id);
    await OBR.scene.local.deleteItems(highlightIds);
    removeLocalItemsFromCache(highlightIds);
  }

  const nextHighlight = await buildTargetHighlightItem(target);
  await OBR.scene.local.addItems([nextHighlight]);
  upsertLocalItemsInCache([nextHighlight]);
}

function isLocalSelfViewItem(item) {
  return Boolean(item?.metadata?.[LOCAL_SELF_VIEW_KEY]);
}

function buildLocalSelfViewSignature(token) {
  return [
    token.lastModified,
    token.position?.x ?? 0,
    token.position?.y ?? 0,
    token.rotation ?? 0,
    token.scale?.x ?? 1,
    token.scale?.y ?? 1,
    token.zIndex ?? 0,
  ].join("|");
}

async function buildLocalSelfViewItem(token) {
  return buildImage(token.image, token.grid)
    .name(`${getCharacterName(token)} (Local View)`)
    .position(token.position)
    .rotation(token.rotation ?? 0)
    .scale(token.scale ?? { x: 1, y: 1 })
    .zIndex((token.zIndex ?? 0) + 1)
    .visible(true)
    .layer("CHARACTER")
    .locked(true)
    .disableHit(true)
    .metadata({
      [LOCAL_SELF_VIEW_KEY]: {
        tokenId: token.id,
        ownerPlayerId: playerId,
        signature: buildLocalSelfViewSignature(token),
      },
    })
    .build();
}

async function clearLocalSelfViews() {
  const localViewIds = localSceneItems.filter(isLocalSelfViewItem).map((item) => item.id);
  if (localViewIds.length) {
    await OBR.scene.local.deleteItems(localViewIds);
    removeLocalItemsFromCache(localViewIds);
  }
}

async function syncLocalOwnedHiddenTokenViews(items = sceneItems) {
  if (playerRole === "GM" || !playerId) {
    await clearLocalSelfViews();
    return;
  }

  const desiredTokens = items.filter(
    (item) => isCharacterToken(item) && item.visible === false && canUseToken(item),
  );
  const desiredTokenIds = new Set(desiredTokens.map((token) => token.id));
  const existingViews = localSceneItems.filter(isLocalSelfViewItem);
  const staleViewIds = existingViews
    .filter((item) => !desiredTokenIds.has(String(item.metadata?.[LOCAL_SELF_VIEW_KEY]?.tokenId ?? "")))
    .map((item) => item.id);

  if (staleViewIds.length) {
    await OBR.scene.local.deleteItems(staleViewIds);
    removeLocalItemsFromCache(staleViewIds);
  }

  const currentViews = localSceneItems.filter(isLocalSelfViewItem);
  const viewIdsToReplace = [];
  const itemsToAdd = [];

  for (const token of desiredTokens) {
    const existingView = currentViews.find(
      (item) => item.metadata?.[LOCAL_SELF_VIEW_KEY]?.tokenId === token.id,
    );
    const nextSignature = buildLocalSelfViewSignature(token);
    if (existingView?.metadata?.[LOCAL_SELF_VIEW_KEY]?.signature === nextSignature) {
      continue;
    }
    if (existingView) {
      viewIdsToReplace.push(existingView.id);
    }
    itemsToAdd.push(await buildLocalSelfViewItem(token));
  }

  if (viewIdsToReplace.length) {
    await OBR.scene.local.deleteItems(viewIdsToReplace);
    removeLocalItemsFromCache(viewIdsToReplace);
  }
  if (itemsToAdd.length) {
    await OBR.scene.local.addItems(itemsToAdd);
    upsertLocalItemsInCache(itemsToAdd);
  }
}

async function teardownTargetPickerTool() {
  if (!targetPickState.toolReady) return;

  try {
    await OBR.tool.removeMode(TARGET_PICK_MODE_ID);
  } catch (error) {
    console.warn("[Body HP] Unable to remove target picker mode", error);
  }

  try {
    await OBR.tool.remove(TARGET_PICK_TOOL_ID);
  } catch (error) {
    console.warn("[Body HP] Unable to remove target picker tool", error);
  }

  targetPickState.toolReady = false;
}

async function restorePreviousTool() {
  const previousToolId = targetPickState.previousToolId;
  const previousModeId = targetPickState.previousModeId;
  if (!previousToolId || previousToolId === TARGET_PICK_TOOL_ID) return;

  targetPickState.restoring = true;
  try {
    await OBR.tool.activateTool(previousToolId);
    if (previousModeId) {
      try {
        await OBR.tool.activateMode(previousToolId, previousModeId);
      } catch (error) {
        console.warn("[Body HP] Unable to restore previous tool mode", error);
      }
    }
  } finally {
    targetPickState.restoring = false;
  }
}

async function stopTargetPick(statusMessage = "", statusKind = "info") {
  const pendingPoint = targetPickState.pointResolve;targetPickState.pointResolve = null; // a cancelled map-point pick resolves with null
  if (pendingPoint) void clearGrenadeBlast();
  targetPickState.blastRadius = 0;
  const wasActive = targetPickState.active;
  targetPickState.active = false;
  targetPickState.attackerTokenId = null;
  await targetDistance?.clear();
  scheduleRender();

  if (wasActive) {
    await restorePreviousTool();
  }

  await teardownTargetPickerTool();

  targetPickState.previousToolId = "";
  targetPickState.previousModeId = undefined;

  if (statusMessage) {
    setStatus(statusMessage, statusKind);
  }
  pendingPoint?.(null);
}

async function ensureTargetPickerTool() {
  if (targetPickState.toolReady) return;

  await OBR.tool.create({
    id: TARGET_PICK_TOOL_ID,
    icons: [{ icon: EXTENSION_ICON_URL, label: "Pick Attack Target" }],
    defaultMode: TARGET_PICK_MODE_ID,
  });

  await OBR.tool.createMode({
    id: TARGET_PICK_MODE_ID,
    icons: [{ icon: EXTENSION_ICON_URL, label: "Pick Attack Target" }],
    cursors: [{ cursor: TARGET_PICK_CURSOR }],
    onToolMove: (_context,event)=>{
      if(!targetPickState.active||!targetDistance)return;
      const source=getCharacterById(targetPickState.attackerTokenId);if(!source||!canUseToken(source))return;
      const hovered=event.target&&isCharacterToken(event.target)&&event.target.visible!==false?getCharacterById(event.target.id)||event.target:null;
      const target=targetPickState.pointResolve?event.pointerPosition:(hovered||event.pointerPosition);if(target)targetDistance.preview(source,target);if(targetPickState.pointResolve&&targetPickState.blastRadius>0&&event.pointerPosition)void showGrenadeBlast(event.pointerPosition,targetPickState.blastRadius);
    },
    onToolClick: async (_context, event) => {
      if (!targetPickState.active) return false;
      if (targetPickState.pointResolve) { // grenade: any spot on the map
        const resolve = targetPickState.pointResolve, point = event.pointerPosition;
        targetPickState.pointResolve = null;
        await stopTargetPick();
        resolve(point ? {x: point.x, y: point.y} : null);
        return false;
      }

      const attacker = getCharacterById(targetPickState.attackerTokenId);
      const clickedTargetId = event.target?.id ?? "";
      const liveItems = clickedTargetId ? await OBR.scene.items.getItems() : [];
      const target =
        (clickedTargetId ? liveItems.find((item) => item.id === clickedTargetId) : null) ?? event.target;

      if (!attacker || !isCharacterToken(attacker)) {
        await stopTargetPick("Select an attacker token first.", "error");
        return false;
      }

      if (!target || !isCharacterToken(target)) {
        setStatus("Click a visible character token to use it as target.", "error");
        return false;
      }

      if (target.visible === false) {
        setStatus("Hidden tokens cannot be targeted.", "error");
        return false;
      }

      if (target.id === attacker.id) {
        setStatus("Attacker and target must be different tokens.", "error");
        return false;
      }

      const assigned = await assignAttackTarget(attacker, target);
      if (!assigned) return false;
      await stopTargetPick();
      return false;
    },
    onKeyDown: (_context, event) => {
      if (event.key === "Escape" && targetPickState.active) {
        void stopTargetPick("Target picking cancelled.", "info");
      }
    },
    onDeactivate: () => {
      if (targetPickState.active && !targetPickState.restoring) {
        void stopTargetPick("Target picking cancelled.", "info");
      }
    },
  });

  targetPickState.toolReady = true;
}

async function startTargetPick() {
  const attacker = getCharacterById(activeTokenId);
  if (!attacker) {
    setStatus("Select an attacker token first.", "error");
    return;
  }
  if (!canUseToken(attacker)) {
    setStatus("You cannot roll for this attacker token.", "error");
    return;
  }

  const targetCharacters = getCharacters().filter(
    (item) => item.id !== attacker.id && item.visible !== false,
  );
  if (!targetCharacters.length) {
    setStatus("Add at least one visible target token.", "error");
    return;
  }

  if (targetPickState.active && targetPickState.attackerTokenId === attacker.id) {
    await stopTargetPick("Target picking cancelled.", "info");
    return;
  }

  if (targetPickState.active) {
    await stopTargetPick();
  }

  targetPickState.previousToolId = await OBR.tool.getActiveTool();
  targetPickState.previousModeId = await OBR.tool.getActiveToolMode();
  targetPickState.attackerTokenId = attacker.id;
  targetPickState.active = true;
  measuredTargetDistance=null;

  await ensureTargetPickerTool();
  await OBR.tool.activateTool(TARGET_PICK_TOOL_ID);
  await OBR.tool.activateMode(TARGET_PICK_TOOL_ID, TARGET_PICK_MODE_ID);
  scheduleRender();
  setStatus("Click a visible target token on the map to assign it.", "info");
}

async function removeAttackTargetContextMenu() {
  try {
    await OBR.contextMenu.remove(ATTACK_TARGET_CONTEXT_MENU_ID);
  } catch (_error) {
    // Ignore missing menu registrations from older extension builds.
  }
}

function renderCollapsibleSection(title, content, open = false, sectionKey = "") {
  const scopedSectionKey = `${activeTokenId ?? "global"}:${sectionKey || title}`;
  const resolvedOpen = collapsibleSectionState.has(scopedSectionKey)
    ? collapsibleSectionState.get(scopedSectionKey)
    : open;

  return `
    <details class="collapsible-block" data-section-key="${escapeHtml(scopedSectionKey)}" ${resolvedOpen ? "open" : ""}>
      <summary class="collapsible-title">${escapeHtml(title)}</summary>
      <div class="collapsible-body">${content}</div>
    </details>
  `;
}

function pushPrivateGmEntry(title, body) {
  gmPrivateEntries = [
    {
      id: Date.now(),
      title,
      body,
      timestamp: new Date().toLocaleTimeString(),
    },
    ...gmPrivateEntries,
  ].slice(0, 12);
}

function rollCharacterCheck(attributeValue, modifier = 0) {
  const baseAttribute = Number(attributeValue) || 0;
  const finalAttribute = Math.max(0, baseAttribute + (Number(modifier) || 0));
  const roll = Math.floor(Math.random() * 20) + 1;
  let result = roll <= finalAttribute ? "Check Passed" : "Check Failed";
  let outcome = result === "Check Passed" ? "success" : "failure";

  if (roll === 1) {
    result = "Critical Success";
    outcome = "critical-success";
  } else if (roll === 20) {
    result = "Critical Failure";
    outcome = "critical-failure";
  }

  return {
    roll,
    baseAttribute,
    modifier: Number(modifier) || 0,
    finalAttribute,
    result,
    outcome,
  };
}

function rollSkillCheck(skillValue, modifier = 0) {
  const baseSkill = Number(skillValue) || 0;
  const rollPrimary = Math.floor(Math.random() * 100) + 1;
  const rollSecondary = Math.floor(Math.random() * 100) + 1;
  const totalPrimary = rollPrimary + baseSkill * 10 + (Number(modifier) || 0);
  const totalSecondary = rollSecondary;
  let result = totalPrimary > totalSecondary ? "Check Passed" : "Check Failed";
  let outcome = result === "Check Passed" ? "success" : "failure";

  if (rollPrimary >= 95) {
    result = "Critical Success";
    outcome = "critical-success";
  } else if (rollPrimary <= 5) {
    result = "Critical Failure";
    outcome = "critical-failure";
  }

  return {
    rollPrimary,
    rollSecondary,
    baseSkill,
    modifier: Number(modifier) || 0,
    totalPrimary,
    totalSecondary,
    result,
    outcome,
  };
}

function renderOwnerFields(data, disabledAttr) {
  const playerOptions = [
    `<option value="">Unassigned</option>`,
    ...getSortedPartyPlayers().map(
      (player) => `
        <option value="${escapeHtml(player.id)}" ${
          data.odyssey.owner.playerId === player.id ? "selected" : ""
        }>${escapeHtml(player.name || player.id)}</option>`
    ),
  ].join("");

  return renderCollapsibleSection(
    "Ownership",
    `
      <div class="hint-box">
        <div class="field-label">Current viewer</div>
        <pre class="console-output">Name: ${escapeHtml(playerName || "Unknown")}
Player ID: ${escapeHtml(playerId || "Unavailable")}</pre>
      </div>
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Assigned Player</span>
          <select data-action="select-owner-player" ${disabledAttr}>${playerOptions}</select>
        </label>
      </div>
      <div class="ownership-transfer">
        <input type="file" accept=".json,.txt,.odyssey-token.json" data-token-import-input hidden>
        ${isEditable()&&characterTools?characterTools.renderTemplates():""}
      </div>
    `,
    false,
  );
}

function legacyRenderCharacteristicsBlock(data, disabledAttr) {
  const attributeInputs = ATTRIBUTE_FIELDS.map(
    ([key, label]) => `
      <label class="field-stack">
        <span class="field-label">${escapeHtml(label)}</span>
        <input type="text" inputmode="numeric" value="${data.odyssey.attributes[key] ?? 0}" data-action="set-odyssey-attribute" data-attribute="${escapeHtml(key)}" ${disabledAttr}>
      </label>`
  ).join("");

  return renderCollapsibleSection(
    "Characteristics",
    `<div class="form-grid">${attributeInputs}</div>`,
    false,
  );
}

function legacyRenderSkillsBlock(data, disabledAttr) {
  const skillRows = Object.entries(data.odyssey.skills)
    .map(
      ([key, value]) => `
        <div class="skill-row">
          <div class="skill-name">${escapeHtml(key)}</div>
          <input type="number" min="0" max="10" value="${value}" data-action="set-odyssey-skill" data-skill="${escapeHtml(key)}" ${disabledAttr}>
          <button type="button" class="danger" data-action="remove-skill" data-skill="${escapeHtml(key)}" ${disabledAttr}>Remove</button>
        </div>`
    )
    .join("");

  return renderCollapsibleSection(
    "Навыки",
    `
      <div class="list">${skillRows || '<div class="empty">No skills yet.</div>'}</div>
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Название Навыка</span>
          <input type="text" data-skill-field="new-name" placeholder="New skill" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Значение</span>
          <input type="number" min="0" max="10" value="0" data-skill-field="new-value" ${disabledAttr}>
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" class="secondary" data-action="add-skill" ${disabledAttr}>Add Skill</button>
      </div>
    `,
    false,
  );
}

function legacyRenderCombatBlock(token, data, tokenLocked) {
  const targetCharacters = getCharacters().filter((item) => item.id !== token.id);
  const defaultTargetId = resolveDefaultTargetTokenId(token.id);
  const disabledAttr = tokenLocked || !targetCharacters.length ? "disabled" : "";
  const skillOptions = Object.entries(data.odyssey.skills)
    .map(([key, value]) => `<option value="${escapeHtml(key)}">${escapeHtml(key)} (${value})</option>`)
    .join("");
  const defaultWeapon = getAvailableWeapons(token, "melee")[0] ?? { damage: 0 };

  return renderCollapsibleSection(
    "Атака",
    `
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Attack skill</span>
          <select data-attack-field="skill">${skillOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Target token</span>
          <select data-attack-field="targetTokenId" ${disabledAttr}>
            ${targetCharacters
              .map(
                (target) =>
                  `<option value="${target.id}" ${target.id === draft.targetTokenId ? "selected" : ""}>${escapeHtml(
                    getCharacterName(target)
                  )}</option>`
              )
              .join("")}
          </select>
        </label>
        <label class="field-stack">
          <span class="field-label">Target body part</span>
          <select data-attack-field="targetPart">
            ${BODY_ORDER.map(
              (part) =>
                `<option value="${part}" ${part === draft.targetPart ? "selected" : ""}>${part}</option>`
            ).join("")}
          </select>
        </label>
        <label class="field-stack">
          <span class="field-label">Weapon damage</span>
          <input type="number" value="${draft.weaponDamage}" data-attack-field="weaponDamage" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Attack bonuses</span>
          <input type="number" value="${draft.attackBonuses}" data-attack-field="attackBonuses" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Attack penalties</span>
          <input type="number" value="${draft.attackPenalties}" data-attack-field="attackPenalties" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Defense bonuses</span>
          <input type="number" value="${draft.defenseBonuses}" data-attack-field="defenseBonuses" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Defense penalties</span>
          <input type="number" value="${draft.defensePenalties}" data-attack-field="defensePenalties" ${disabledAttr}>
        </label>
      </div>
      <div class="muted">${
        targetCharacters.length
          ? "Attack goes from the selected attacker token to the chosen target token."
          : "Add at least two character tokens to perform an attack."
      }</div>
      <div class="muted">For Hand/Cold attacks, Strength above 10 adds bonus weapon damage automatically.</div>
      <div class="row row-gap">
        <button type="button" class="success" data-action="perform-attack" ${disabledAttr}>Attack</button>
      </div>
    `,
    true,
  );
}

function legacyRenderDiceBlock(token, data, tokenLocked) {
  if (!canViewDiceBlock(token)) return "";

  const attributeOptions = ATTRIBUTE_FIELDS
    .filter(([key]) => key !== "Parry")
    .map(
      ([key, label]) =>
        `<option value="${escapeHtml(key)}">${escapeHtml(label)} (${data.odyssey.attributes[key] ?? 0})</option>`
    )
    .join("");
  const skillOptions = Object.entries(data.odyssey.skills)
    .map(([key, value]) => `<option value="${escapeHtml(key)}">${escapeHtml(key)} (${value})</option>`)
    .join("");
  const tokenLockedAttr = tokenLocked ? "disabled" : "";

  return renderCollapsibleSection(
    "Dice",
    `
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Dice sides</span>
          <input type="number" min="2" value="20" data-roll-field="dice">
        </label>
        <label class="field-stack">
          <span class="field-label">Modifier</span>
          <input type="number" value="0" data-roll-field="modifier">
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-roll-dice">Roll Dice</button>
      </div>

      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Roll_Char</span>
          <select data-roll-char-field="attribute" ${tokenLockedAttr}>${attributeOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Bonus / Penalty</span>
          <input type="number" value="0" data-roll-char-field="modifier" ${tokenLockedAttr}>
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-roll-char" ${tokenLockedAttr}>Roll Char</button>
      </div>

      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Roll_Skill</span>
          <select data-roll-skill-field="skill" ${tokenLockedAttr}>${skillOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Bonus / Penalty</span>
          <input type="number" value="0" data-roll-skill-field="modifier" ${tokenLockedAttr}>
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-roll-skill" ${tokenLockedAttr}>Roll Skill</button>
      </div>
    `,
    false,
  );
}

function legacyRenderPrivateGmDiceBlock() {
  if (!isEditable()) return "";

  const privateLog = gmPrivateEntries.length
    ? gmPrivateEntries
        .map(
          (entry) => `
            <div class="debug-entry">
              <div class="debug-head">
                <div class="debug-title">${escapeHtml(entry.title)}</div>
                <div class="muted">${escapeHtml(entry.timestamp)}</div>
              </div>
              <pre class="console-output">${escapeHtml(entry.body)}</pre>
            </div>`
        )
        .join("")
    : '<div class="empty">Private GM rolls will stay visible only here.</div>';

  return renderCollapsibleSection(
    "GM Private Dice",
    `
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Dice sides</span>
          <input type="number" min="2" value="20" data-gm-roll-field="dice">
        </label>
        <label class="field-stack">
          <span class="field-label">Modifier</span>
          <input type="number" value="0" data-gm-roll-field="modifier">
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-gm-private-roll">GM Roll</button>
      </div>
      <div class="list">${privateLog}</div>
    `,
    false,
  );
}

function legacyRenderSelectedToken() {
  activeTokenId = resolveActiveTokenId();
  const token = getCharacterById(activeTokenId);

  if (!token) {
    ui.selectionHint.textContent = "No character token selected";
    delete ui.selectedTokenPanel.dataset.tokenId;
    ui.selectedTokenPanel.innerHTML =
      '<div class="empty">Add a character token to the map from Owlbear Rodeo Characters, then select it.</div>';
    return;
  }

  const tracked = isTrackedCharacter(token);
  const data = getTrackerData(token);
  const odyssey = getOdysseyData(token);
  const totals = getBodyTotals(data);
  const selected = selectionIds.includes(token.id);
  const tokenLocked = !canUseToken(token);
  const lastRollText = data.lastRoll
    ? escapeHtml(data.lastRoll.summary || "Last roll recorded")
    : "No rolls synced yet";

  ui.selectionHint.textContent = selected ? "Selected on map" : "Showing current focus";

  const fieldDisabled = !canEditTokenData(token) ? "disabled" : "";
  const odysseyOwnerDisabled = !isEditable() ? "disabled" : "";

  ui.selectedTokenPanel.dataset.tokenId = token.id;
  ui.selectedTokenPanel.innerHTML = `
    <div class="selected-card">
      <div class="selected-head">
        <div>
          <div class="token-name">${escapeHtml(getCharacterName(token))}</div>
          <div class="token-meta">${escapeHtml(token.id.slice(0, 8))} - ${
            tracked ? "Initialized" : "Auto-init on selection"
          } - ${tokenLocked ? "Read only" : "Controllable"}</div>
        </div>
        <div class="row row-gap">
          <button type="button" data-action="open-character-hud" class="secondary">Floating HUD</button>
          <button type="button" data-action="focus-token" class="secondary">Select On Map</button>
          <button type="button" data-action="reload-token-visuals" class="secondary" ${tokenLocked ? "disabled" : ""}>Reload Token</button>
        </div>
      </div>

      <div class="summary-strip">
        ${
          canViewBodyHpSummary(token)
            ? `
              <div class="stat-chip">
                <span class="chip-label" title="Critical durability">Body CD</span>
                <span class="chip-value">${totals.current}/${totals.max}</span>
              </div>
            `
            : ""
        }
        ${renderMovementChip(token)}
        <div class="stat-chip">
          <span class="chip-label">Owner</span>
          <span class="chip-value">${escapeHtml(odyssey.owner.playerName || odyssey.owner.playerId || "Unassigned")}</span>
        </div>
      </div>
      ${renderMovementTools(token)}

      ${renderOwnerFields({ odyssey }, odysseyOwnerDisabled)}
      ${renderCharacteristicsBlock({ odyssey }, odysseyOwnerDisabled)}
      ${renderSkillsBlock({ odyssey }, odysseyOwnerDisabled)}
      ${renderCombatBlock(token, { odyssey }, tokenLocked)}
      ${renderDiceBlock(token, { odyssey }, tokenLocked)}
      ${
        SHOW_EMBEDDED_PUBLIC_LOG
          ? renderCollapsibleSection(
              "Last roll summary",
              `<pre class="console-output">${lastRollText}</pre>`,
              false,
            )
          : ""
      }
      ${renderCollapsibleSection(
        "Part",
        `
          <div class="row row-gap">
            <button type="button" class="secondary" data-action="heal-limbs" ${fieldDisabled}>Heal</button>
          </div>
          <div class="body-table-wrap">
            <table class="body-table">
              <thead>
                <tr>
                  <th>Part</th>
                  <th title="Critical durability">Current CD</th>
                  <th title="Critical durability">Max CD</th>
                  <th>Armor</th>
                </tr>
              </thead>
              <tbody>
                ${BODY_ORDER.map((partName) => {
                  const part = data.body[partName];
                  return `
                    <tr>
                      <td class="part-name">${escapeHtml(partName)}</td>
                      <td>
                        <div class="inline-stepper">
                          <button type="button" data-action="change-part" data-part="${escapeHtml(
                            partName
                          )}" data-field="current" data-delta="-1" ${fieldDisabled}>-</button>
                          <input type="text" inputmode="numeric" min="0" max="${part.max}" value="${part.current}" data-action="set-field" data-part="${escapeHtml(
                            partName
                          )}" data-field="current" ${fieldDisabled}>
                          <button type="button" data-action="change-part" data-part="${escapeHtml(
                            partName
                          )}" data-field="current" data-delta="1" ${fieldDisabled}>+</button>
                        </div>
                      </td>
                      <td>
                        <input class="compact-input" type="text" inputmode="numeric" min="0" max="999" value="${part.max}" data-action="set-field" data-part="${escapeHtml(
                          partName
                        )}" data-field="max" ${fieldDisabled}>
                      </td>
                      <td>
                        <input class="compact-input" type="text" inputmode="numeric" min="0" max="999" value="${part.armor}" data-action="set-field" data-part="${escapeHtml(
                          partName
                        )}" data-field="armor" ${fieldDisabled}>
                      </td>
                    </tr>
                  `;
                }).join("")}
              </tbody>
            </table>
          </div>
        `,
        true,
      )}
      ${
        canViewOverlayPreview(token)
          ? renderCollapsibleSection(
              "Overlay preview",
              `<pre class="console-output">${escapeHtml(formatOverlayPreviewText(data))}</pre>`,
              false,
            )
          : ""
      }
    </div>`;
}

function renderCharacteristicsBlock(data) {
  return renderCollapsibleSection("Characteristics", attributeCards(data.odyssey, ATTRIBUTE_UI_FIELDS, isEditable()&&!data.odyssey.pilot), true);
}

function renderSkillsBlock(data, disabledAttr) {
  const skillRows = Object.entries(data.odyssey.skills)
    .map(
      ([key, value]) => `
        <div class="skill-row">
          <div class="skill-name">${escapeHtml(key)}</div>
          <input type="number" min="0" max="10" value="${value}" data-action="set-odyssey-skill" data-skill="${escapeHtml(key)}" ${disabledAttr}>
          <button type="button" class="danger" data-action="remove-skill" data-skill="${escapeHtml(key)}" ${
            CORE_COMBAT_SKILLS.includes(key) ? "disabled" : disabledAttr
          }>${CORE_COMBAT_SKILLS.includes(key) ? "Core" : "Remove"}</button>
        </div>`
    )
    .join("");

  return renderCollapsibleSection(
    "Навыки",
    `
      <div class="list">${skillRows || '<div class="empty">No skills yet.</div>'}</div>
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Название навыка</span>
          <input type="text" data-skill-field="new-name" placeholder="New skill" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Значение</span>
          <input type="number" min="0" max="10" value="0" data-skill-field="new-value" ${disabledAttr}>
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" class="secondary" data-action="add-skill" ${disabledAttr}>Add Skill</button>
      </div>
    `,
    false,
  );
}

function renderCombatBlock(token, data, tokenLocked) {
  const targetCharacters = getCharacters().filter(
    (item) => item.id !== token.id && item.visible !== false,
  );
  const disabledAttr = tokenLocked || !targetCharacters.length ? "disabled" : "";
  const draft = getAttackDraft(token, data, targetCharacters);
  const skillOptions = CORE_COMBAT_SKILLS.map(
    (key) =>
      `<option value="${escapeHtml(key)}" ${
        draft.skill === key ? "selected" : ""
      }>${escapeHtml(key)} (${data.odyssey.skills[key] ?? 0})</option>`
  ).join("");

  return renderCollapsibleSection(
    "Атака",
    `
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Attack skill</span>
          <select data-attack-field="skill" ${disabledAttr}>${skillOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Target token</span>
          <select data-attack-field="targetTokenId" ${disabledAttr}>
            ${targetCharacters
              .map(
                (target) =>
                  `<option value="${target.id}" ${target.id === draft.targetTokenId ? "selected" : ""}>${escapeHtml(
                    getCharacterName(target)
                  )}</option>`
              )
              .join("")}
          </select>
        </label>
        <label class="field-stack">
          <span class="field-label">Target body part</span>
          <select data-attack-field="targetPart" ${disabledAttr}>
            ${BODY_ORDER.map(
              (part) =>
                `<option value="${part}" ${part === draft.targetPart ? "selected" : ""}>${part}</option>`
            ).join("")}
          </select>
        </label>
        <label class="field-stack">
          <span class="field-label">Weapon damage</span>
          <input type="number" value="${draft.weaponDamage}" data-attack-field="weaponDamage" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Attack bonuses</span>
          <input type="number" value="${draft.attackBonuses}" data-attack-field="attackBonuses" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Attack penalties</span>
          <input type="number" value="${draft.attackPenalties}" data-attack-field="attackPenalties" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Defense bonuses</span>
          <input type="number" value="${draft.defenseBonuses}" data-attack-field="defenseBonuses" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Defense penalties</span>
          <input type="number" value="${draft.defensePenalties}" data-attack-field="defensePenalties" ${disabledAttr}>
        </label>
      </div>
      <div class="muted">${
        targetCharacters.length
          ? "Attack goes from the selected attacker token to the chosen target token."
          : "Add at least two character tokens to perform an attack."
      }</div>
      <div class="muted">For Hand/Cold attacks, Strength above 10 adds bonus weapon damage automatically.</div>
      <div class="row row-gap">
        <button type="button" class="success" data-action="perform-attack" ${disabledAttr}>Attack</button>
      </div>
    `,
    true,
  );
}

function renderDiceBlock(token, data, tokenLocked) {
  const attributeOptions = ATTRIBUTE_UI_FIELDS
    .filter(([key]) => key !== "Parry")
    .map(
      ([key, label]) =>
        `<option value="${escapeHtml(key)}">${escapeHtml(label)} (${data.odyssey.attributes[key] ?? 0})</option>`
    )
    .join("");
  const skillOptions = Object.entries(data.odyssey.skills)
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([key, value]) => `<option value="${escapeHtml(key)}">${escapeHtml(key)} (${value})</option>`)
    .join("");
  const tokenLockedAttr = tokenLocked ? "disabled" : "";

  return renderCollapsibleSection(
    "Dice",
    `
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Dice sides</span>
          <input type="number" min="2" value="20" data-roll-field="dice">
        </label>
        <label class="field-stack">
          <span class="field-label">Modifier</span>
          <input type="number" value="0" data-roll-field="modifier">
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-roll-dice">Roll Dice</button>
      </div>

      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Roll_Char</span>
          <select data-roll-char-field="attribute" ${tokenLockedAttr}>${attributeOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Bonus / Penalty</span>
          <input type="number" value="0" data-roll-char-field="modifier" ${tokenLockedAttr}>
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-roll-char" ${tokenLockedAttr}>Roll Char</button>
      </div>

      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Roll_Skill</span>
          <select data-roll-skill-field="skill" ${tokenLockedAttr}>${skillOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Bonus / Penalty</span>
          <input type="number" value="0" data-roll-skill-field="modifier" ${tokenLockedAttr}>
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-roll-skill" ${tokenLockedAttr}>Roll Skill</button>
      </div>
    `,
    false,
  );
}

function renderOdysseySkillRows(odyssey, skillEntries, disabledAttr) {
  return skillEntries
    .map(
      ([key, value]) => {
        const perks = Array.isArray(odyssey.skillPerks?.[key]) ? odyssey.skillPerks[key] : [];
        const canRemove = !CORE_COMBAT_SKILLS.includes(key);
        return `
        <div class="skill-row">
          <div class="skill-name"><input type="text" value="${escapeHtml(getSkillLabel(odyssey, key))}" data-action="rename-odyssey-skill" data-skill="${escapeHtml(key)}" maxlength="40" ${disabledAttr}></div>
          <input type="number" min="0" max="10" value="${value}" data-action="set-odyssey-skill" data-skill="${escapeHtml(key)}" ${disabledAttr}>
          <label class="skill-toggle">
            <input type="checkbox" data-action="set-skill-strength-bonus" data-skill="${escapeHtml(key)}" ${disabledAttr} ${
              getSkillStrengthBonusFlag(odyssey, key) ? "checked" : ""
            }>
            <span>STR Bonus</span>
          </label>
          ${canRemove ? `<button type="button" class="square-icon-button danger" data-action="remove-skill" data-skill="${escapeHtml(key)}" title="Remove skill" aria-label="Remove ${escapeHtml(getSkillLabel(odyssey, key))}" ${disabledAttr}>×</button>` : ""}
          ${perks.length ? `<div class="skill-perks">${perks.map((perk, perkIndex) => `<span class="skill-perk">${escapeHtml(perk)}<button type="button" data-action="remove-skill-perk" data-skill="${escapeHtml(key)}" data-perk-index="${perkIndex}" title="Remove perk" aria-label="Remove perk">-</button></span>`).join("")}</div>` : ""}
          ${skillPerkAddSkill === key ? `<div class="skill-perk-editor"><input type="text" maxlength="40" placeholder="Perk name" data-skill-perk-field="name"><button type="button" class="square-icon-button" data-action="save-skill-perk" data-skill="${escapeHtml(key)}" title="Save perk" aria-label="Save perk">▣</button><button type="button" class="square-icon-button danger" data-action="cancel-skill-perk" title="Cancel" aria-label="Cancel">×</button></div>` : ""}
          <div class="skill-perk-actions"><button type="button" class="skill-perk-add" data-action="open-skill-perk" data-skill="${escapeHtml(key)}" title="Add perk" aria-label="Add perk" ${disabledAttr}>+</button></div>
        </div>`;
      },
    )
    .join("");
}

function renderOdysseySkillsBlock(data, disabledAttr) {
  const combatSkillRows = renderOdysseySkillRows(
    data.odyssey,
    getCombatSkillEntries(data.odyssey),
    disabledAttr,
  );
  const appliedSkillRows = renderOdysseySkillRows(
    data.odyssey,
    getAppliedSkillEntries(data.odyssey),
    disabledAttr,
  );

  return renderCollapsibleSection(
    "РќР°РІС‹РєРё",
    `
      <div class="field-label">Боевые</div>
      <div class="list">${combatSkillRows || '<div class="empty">Нет боевых навыков.</div>'}</div>
      <div class="field-label">Прикладные</div>
      <div class="list">${appliedSkillRows || '<div class="empty">Нет прикладных навыков.</div>'}</div>
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">РќР°Р·РІР°РЅРёРµ РЅР°РІС‹РєР°</span>
          <input type="text" data-skill-field="new-name" placeholder="New skill" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Р—РЅР°С‡РµРЅРёРµ</span>
          <input type="number" min="0" max="10" value="0" data-skill-field="new-value" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Категория</span>
          <select data-skill-field="new-category" ${disabledAttr}>
            <option value="${COMBAT_SKILL_CATEGORY}">Боевой</option>
            <option value="${ABILITIES_SKILL_CATEGORY}">Abilities</option>
            <option value="${APPLIED_SKILL_CATEGORY}" selected>Прикладной</option>
          </select>
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" class="secondary" data-action="add-skill" ${disabledAttr}>Add Skill</button>
      </div>
    `,
    false,
  );
}

function renderOdysseyAttackBlock(token, data, tokenLocked) {
  const targetCharacters = getCharacters().filter(
    (item) => item.id !== token.id && item.visible !== false,
  );
  const disabledAttr = tokenLocked || !targetCharacters.length ? "disabled" : "";
  const draft = getAttackDraft(token, data, targetCharacters);
  const combatSkillEntries = getCombatSkillEntries(data.odyssey);
  const skillOptions = buildSkillOptions(combatSkillEntries, draft.skill, data.odyssey);

  return renderCollapsibleSection(
    "РђС‚Р°РєР°",
    `
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Attack skill</span>
          <select data-attack-field="skill" ${disabledAttr}>${skillOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Target token</span>
          <select data-attack-field="targetTokenId" ${disabledAttr}>
            ${targetCharacters
              .map(
                (target) =>
                  `<option value="${target.id}" ${target.id === draft.targetTokenId ? "selected" : ""}>${escapeHtml(
                    getCharacterName(target)
                  )}</option>`
              )
              .join("")}
          </select>
        </label>
        <label class="field-stack">
          <span class="field-label">Target body part</span>
          <select data-attack-field="targetPart" ${disabledAttr}>
            ${BODY_ORDER.map(
              (part) =>
                `<option value="${part}" ${part === draft.targetPart ? "selected" : ""}>${part}</option>`
            ).join("")}
          </select>
        </label>
        <label class="field-stack">
          <span class="field-label">Weapon damage</span>
          <input type="number" value="${draft.weaponDamage}" data-attack-field="weaponDamage" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Attack bonuses</span>
          <input type="number" value="${draft.attackBonuses}" data-attack-field="attackBonuses" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Attack penalties</span>
          <input type="number" value="${draft.attackPenalties}" data-attack-field="attackPenalties" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Defense bonuses</span>
          <input type="number" value="${draft.defenseBonuses}" data-attack-field="defenseBonuses" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Defense penalties</span>
          <input type="number" value="${draft.defensePenalties}" data-attack-field="defensePenalties" ${disabledAttr}>
        </label>
      </div>
      <div class="muted">${
        targetCharacters.length
          ? "Attack goes from the selected attacker token to the chosen target token."
          : "Add at least two character tokens to perform an attack."
      }</div>
      <div class="muted">Для навыка "${escapeHtml(MELEE_SKILL_NAME)}" сила выше 10 автоматически добавляется к урону оружия.</div>
      <div class="row row-gap">
        <button type="button" class="success" data-action="perform-attack" ${disabledAttr}>Attack</button>
      </div>
    `,
    true,
  );
}

function renderOdysseyDiceBlock(token, data, tokenLocked) {
  const attributeOptions = ATTRIBUTE_UI_FIELDS
    .filter(([key]) => key !== "Parry")
    .map(
      ([key, label]) =>
        `<option value="${escapeHtml(key)}">${escapeHtml(label)} (${data.odyssey.attributes[key] ?? 0})</option>`
    )
    .join("");
  const skillOptions = buildGroupedSkillOptions(data.odyssey);
  const tokenLockedAttr = tokenLocked ? "disabled" : "";

  return renderCollapsibleSection(
    "Dice",
    `
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Dice sides</span>
          <input type="number" min="2" value="20" data-roll-field="dice">
        </label>
        <label class="field-stack">
          <span class="field-label">Modifier</span>
          <input type="number" value="0" data-roll-field="modifier">
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-roll-dice">Roll Dice</button>
      </div>

      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Характеристика</span>
          <select data-roll-char-field="attribute" ${tokenLockedAttr}>${attributeOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Bonus / Penalty</span>
          <input type="number" value="0" data-roll-char-field="modifier" ${tokenLockedAttr}>
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-roll-char" ${tokenLockedAttr}>Характеристика</button>
      </div>

      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Навык</span>
          <select data-roll-skill-field="skill" ${tokenLockedAttr}>${skillOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Bonus / Penalty</span>
          <input type="number" value="0" data-roll-skill-field="modifier" ${tokenLockedAttr}>
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-roll-skill" ${tokenLockedAttr}>Навык</button>
      </div>
    `,
    false,
  );
}

function renderEnglishSkillsBlock(data) {
  const groups=[["Combat",getCombatSkillEntries(data.odyssey)],["Abilities",getAbilitiesSkillEntries(data.odyssey)],["Applied",getAppliedSkillEntries(data.odyssey)]];
  return renderCollapsibleSection("Skills",skillCards(data.odyssey,groups.map(([label,entries])=>[label,entries.filter(([key])=>!Object.hasOwn(ARMOR_TRAINING,key))]),isEditable()&&!data.odyssey.pilot),true);
}

function renderAmmunitionBlock(odyssey) {
  const numberField = (ammo, field, label, min = 0, max = 999) => `
    <label class="field-stack"><span class="field-label">${label}</span>
      <input type="number" min="${min}" max="${max}" step="1" value="${ammo[field]}"
        data-ammo-draft="${field}"></label>`;
  return renderCollapsibleSection("Ammunition", `
    ${(odyssey.ammunition ?? []).map((ammo) => `
      <div class="ammo-entry" data-ammo-id="${escapeHtml(ammo.id)}">
        <label class="field-stack"><span class="field-label">Name</span>
          <input type="text" value="${escapeHtml(ammo.name)}" data-ammo-draft="name"></label>
        <div class="ammo-stats">
          ${numberField(ammo, "damage", "Damage / Round")}
          ${numberField(ammo, "penetration", "Armor Penetration", -999)}
          ${numberField(ammo, "quantity", "Reserve", 0, 999999)}
        </div>
        <div class="ammo-actions">
          <button type="button" class="square-icon-button" data-action="ammo-save" data-ammo-id="${escapeHtml(ammo.id)}" title="Save ammunition" aria-label="Save ammunition">▣</button>
          <button type="button" class="square-icon-button danger" data-action="ammo-remove" data-ammo-id="${escapeHtml(ammo.id)}" title="Remove ammunition" aria-label="Remove ammunition">×</button>
        </div>
      </div>`).join("") || '<div class="empty">No ammunition.</div>'}
    ${ammunitionAddOpen ? `<div class="ammo-entry ammo-new-form">
	  <label class="field-stack">
		<span class="field-label">Ammunition Name</span>
		<input type="text" data-ammo-draft="name" placeholder="New ammunition">
	  </label>

	  <div class="ammo-stats">
		<label class="field-stack"><span class="field-label">Damage / Round</span>
		  <input type="number" min="0" max="999" value="0" data-ammo-draft="damage"></label>
		<label class="field-stack"><span class="field-label">Armor Penetration</span>
		  <input type="number" min="-999" max="999" value="0" data-ammo-draft="penetration"></label>
		<label class="field-stack"><span class="field-label">Reserve</span>
		  <input type="number" min="0" max="999999" value="0" data-ammo-draft="quantity"></label>
	  </div>
	  <div class="ammo-actions"><button type="button" class="square-icon-button" data-action="ammo-save" title="Save ammunition" aria-label="Save ammunition">▣</button><button type="button" class="square-icon-button danger" data-action="close-ammo-add" title="Cancel" aria-label="Cancel">×</button></div>
	</div>` : ""}
    <div class="item-toolbar item-toolbar-bottom"><button type="button" class="square-icon-button" data-action="open-ammo-add" title="Add ammunition" aria-label="Add ammunition">+</button></div>
  `, false);
}

function renderWeaponRow(weapon, type, index, ammunition, disabledAttr) {
  const ranged = type === "ranged";
  const identity = weapon ? `data-weapon-type="${type}" data-weapon-index="${index}"` : "";
  return `
    <div class="weapon-entry" ${identity}>
      <div class="weapon-form-grid">
        <label class="field-stack"><span class="field-label">Type</span>
          <select data-weapon-draft="type" ${disabledAttr}>
            <option value="melee" ${!ranged ? "selected" : ""}>Melee</option>
            <option value="ranged" ${ranged ? "selected" : ""}>Ranged</option>
          </select></label>
        <label class="field-stack weapon-name-field"><span class="field-label">Weapon</span>
          <input type="text" value="${escapeHtml(weapon?.name ?? "")}" data-weapon-draft="name" ${disabledAttr}></label>
        <label class="field-stack"><span class="field-label">Accuracy</span>
          <input type="number" min="-999" max="999" value="${weapon?.accuracy ?? 0}" data-weapon-draft="accuracy" ${disabledAttr}></label>
        <label class="field-stack weapon-melee-fields ${ranged ? "hidden" : ""}"><span class="field-label">Weapon Damage</span>
          <input type="number" min="-999" max="999" value="${weapon?.damage ?? 0}" data-weapon-draft="damage" ${disabledAttr}></label>
        <label class="field-stack weapon-ranged-fields ${ranged ? "" : "hidden"}"><span class="field-label">Magazine Capacity</span>
          <input type="number" min="0" max="999" step="1" value="${weapon?.capacity ?? 0}" data-weapon-draft="capacity" ${disabledAttr}></label>
        ${weapon && ranged ? `<div class="weapon-loaded"><span class="field-label">Loaded</span>
          <strong>${weapon.loaded} / ${weapon.capacity}</strong><span>${escapeHtml(ammunition.find((ammo) => ammo.id === weapon.loadedAmmoId)?.name || "Empty")}</span></div>` : ""}
      </div>
      ${weapon && ranged ? `
        <details data-section-key="ammo-compatible:${escapeHtml(weapon.id)}"><summary>Compatible Ammunition</summary>
          ${ammunition.map((ammo) => `<label class="ammo-choice"><input type="checkbox"
            data-weapon-draft="compatible" data-ammo-id="${escapeHtml(ammo.id)}"
            ${weapon.ammoIds.includes(ammo.id) ? "checked" : ""} ${disabledAttr}>${escapeHtml(ammo.name)}</label>`).join("")}
        </details>
        <div class="weapon-reload">
          <label class="field-stack"><span class="field-label">Reload Ammo</span>
            <select data-reload-ammo="${index}" ${disabledAttr}>
              ${ammunition.filter((ammo) => weapon.ammoIds.includes(ammo.id)).map((ammo) => `<option value="${escapeHtml(ammo.id)}" ${ammo.id === weapon.loadedAmmoId ? "selected" : ""}>${escapeHtml(ammo.name)} (${ammo.quantity})</option>`).join("")}
            </select></label>
          <div class="weapon-actions">
            <button type="button" data-action="ammo-reload" data-ranged-index="${index}" ${disabledAttr}>Reload</button>
            <button type="button" class="secondary" data-action="ammo-unload" data-ranged-index="${index}" ${disabledAttr}>Unload</button>
          </div>
        </div>
      ` : ""}
      <div class="weapon-actions weapon-actions-footer">
        <button type="button" class="square-icon-button" data-action="weapon-save" ${identity} ${disabledAttr} title="Save weapon" aria-label="Save weapon">▣</button>
        ${weapon ? `<button type="button" class="square-icon-button danger" data-action="weapon-remove" ${identity} ${disabledAttr} title="Remove weapon" aria-label="Remove weapon">×</button>` : `<button type="button" class="square-icon-button danger" data-action="close-weapon-add" ${disabledAttr} title="Cancel" aria-label="Cancel">×</button>`}
      </div>
    </div>`;
}

function toggleWeaponDraftFields(select) {
  const row = select.closest(".weapon-entry");
  if (!row) return;
  const ranged = select.value === "ranged";
  row.querySelectorAll(".weapon-melee-fields").forEach((field) => field.classList.toggle("hidden", ranged));
  row.querySelectorAll(".weapon-ranged-fields").forEach((field) => field.classList.toggle("hidden", !ranged));
}

async function saveWeapon(node) {
  if (!isEditable()) {
    throw new Error("Only the GM can edit weapons.");
  }

  const token = getCharacterById(activeTokenId);
  if (!token) throw new Error("Select a token first.");

  const row = node.closest(".weapon-entry");
  if (!row) throw new Error("Weapon form is missing.");
  const read = (field) => row.querySelector(`[data-weapon-draft="${field}"]`);
  const name = String(read("name")?.value ?? "").trim();
  const nextType = read("type")?.value === "ranged" ? "ranged" : "melee";
  const type = node.dataset.weaponType;
  const index = Number(node.dataset.weaponIndex);
  const accuracy = clamp(Number(read("accuracy")?.value) || 0, -999, 999);
  const damage = clamp(Number(read("damage")?.value) || 0, -999, 999);
  const capacity = clamp(Number(read("capacity")?.value) || 0, 0, 999);
  const ammoIds = Array.from(row.querySelectorAll('[data-weapon-draft="compatible"]:checked')).map((field) => field.dataset.ammoId);
  if (!name) throw new Error("Enter a weapon name first.");

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    const source = type ? next.odyssey.weapons[type] ?? [] : [];
    const weapon = Number.isInteger(index) ? source[index] : null;
    const allWeapons = [...(next.odyssey.weapons.melee ?? []), ...(next.odyssey.weapons.ranged ?? [])];
    if (allWeapons.some((item) => item !== weapon && item.name === name)) throw new Error("A weapon with this name already exists.");
    if (weapon && type !== nextType) {
      if (type === "ranged" && weapon.magazineId) swapMagazine(next.odyssey, index, "");
      if (type === "ranged" && weapon.loaded > 0) {
        const loadedAmmo = next.odyssey.ammunition.find((ammo) => ammo.id === weapon.loadedAmmoId);
        if (loadedAmmo) loadedAmmo.quantity += weapon.loaded;
      }
      source.splice(index, 1);
    }
    if (nextType === "ranged") {
      const ranged = weapon && type === "ranged" ? weapon : { id: crypto.randomUUID(), loaded: 0, loadedAmmoId: "", ammoIds: [], damage: 0 };
      if (capacity < ranged.loaded) throw new Error("Unload rounds before reducing capacity.");
      if (ranged.loaded > 0 && !ammoIds.includes(ranged.loadedAmmoId)) throw new Error("Loaded ammunition must remain compatible.");
      Object.assign(ranged, { name, accuracy, capacity, ammoIds });
      if (!weapon || type !== "ranged") next.odyssey.weapons.ranged.push(ranged);
    } else {
      const melee = weapon && type === "melee" ? weapon : {};
      Object.assign(melee, { name, damage, accuracy });
      if (!weapon || type !== "melee") next.odyssey.weapons.melee.push(melee);
    }
    return next;
  });
}

async function saveAmmunition(node) {
  if (!isEditable()) throw new Error("Only the GM can edit ammunition.");
  const token = getCharacterById(activeTokenId);
  if (!token) throw new Error("Select a token first.");

  const row = node.closest(".ammo-entry");
  if (!row) throw new Error("Ammunition form is missing.");
  const read = (field) => row.querySelector(`[data-ammo-draft="${field}"]`);
  const name = String(read("name")?.value ?? "").trim();
  const ammoId = node.dataset.ammoId;
  if (!name) throw new Error("Enter an ammunition name first.");

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    const ammunition = next.odyssey.ammunition ??= [];
    const ammo = ammunition.find((item) => item.id === ammoId);
    if (ammunition.some((item) => item !== ammo && item.name === name)) throw new Error("Ammunition with this name already exists.");
    const values = {
      name,
      damage: clamp(Number(read("damage")?.value) || 0, 0, 999),
      penetration: clamp(Number(read("penetration")?.value) || 0, -999, 999),
      quantity: clamp(Number(read("quantity")?.value) || 0, 0, 999999),
    };
    if (ammo) Object.assign(ammo, values);
    else ammunition.push({ id: crypto.randomUUID(), ...values });
    return next;
  });
}

function renderEnglishWeaponsBlock(data, disabledAttr) {
  const ammunition = data.odyssey.ammunition ?? [];
  const weapons = [
    ...(data.odyssey.weapons?.melee ?? []).map((weapon, index) => renderWeaponRow(weapon, "melee", index, ammunition, disabledAttr)),
    ...(data.odyssey.weapons?.ranged ?? []).map((weapon, index) => renderWeaponRow(weapon, "ranged", index, ammunition, disabledAttr)),
  ].join("");
  return renderCollapsibleSection("Weapons", `
    ${weapons || '<div class="empty">No weapons yet.</div>'}
    ${weaponAddOpen ? renderWeaponRow(null, "melee", -1, ammunition, disabledAttr) : ""}
    <div class="item-toolbar item-toolbar-bottom"><button type="button" class="square-icon-button" data-action="open-weapon-add" title="Add weapon" aria-label="Add weapon">+</button></div>
  `, false);
}

function renderAttackAmmunition(token, draft, manual, disabledAttr) {
  const weapon = getWeaponByName(token, draft.weaponName);
  if (weapon.rangedIndex == null) return "";
  const ammo = getOdysseyData(token).ammunition ?? [];
  const prefix = manual ? "data-manual-attack-field" : "data-attack-field";
  return `<label class="field-stack"><span class="field-label">Ammunition (${weapon.loaded}/${weapon.capacity})</span>
    <select ${prefix}="ammoId" ${disabledAttr}>
      <option value="" ${!weapon.loadedAmmoId ? "selected" : ""}>Empty</option>
      ${ammo.filter((item) => weapon.ammoIds.includes(item.id)).map((item) => `<option value="${escapeHtml(item.id)}"
        ${item.id === weapon.loadedAmmoId ? "selected" : "disabled"}>${escapeHtml(item.name)} (DMG ${item.damage}, AP ${item.penetration})${item.id === weapon.loadedAmmoId ? "" : " - Not loaded"}</option>`).join("")}
    </select></label>
    <label class="field-stack"><span class="field-label">Rounds / Attack</span>
      <input type="number" min="1" max="${weapon.loaded}" step="1" value="${Math.min(Number(draft.rounds) || 1, weapon.loaded) || 1}" ${prefix}="rounds" ${disabledAttr} ${weapon.loaded ? "" : "disabled"}></label>`;
}

async function editAmmunition(action, node) {
  if (!isEditable()) throw new Error("Only the GM can edit ammunition and reload weapons.");
  const token = getCharacterById(activeTokenId);
  if (!token) throw new Error("Select a token first.");
  const index = Number(node.dataset.rangedIndex);
  const ammoId = node.dataset.ammoId;
  const reloadId = action === "ammo-reload" ? getActionFieldValue(`[data-reload-ammo="${index}"]`) : "";
  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    const data = next.odyssey;
    data.ammunition ??= [];
    const weapon = data.weapons.ranged[index];
    if (action === "ammo-remove") {
      if (data.inventory.magazines.some(m => m.loadedAmmoId === ammoId && m.loaded > 0)) throw new Error("Empty all magazines using this ammo first.");
      if (data.weapons.ranged.some((item) => item.loadedAmmoId === ammoId && item.loaded > 0)) throw new Error("Unload this ammunition before removing it.");
      data.ammunition = data.ammunition.filter((item) => item.id !== ammoId);
      for (const item of data.weapons.ranged) item.ammoIds = item.ammoIds.filter((id) => id !== ammoId);
    }
    if (action === "ammo-reload") {
      if (weapon && !weapon.magazineId) {
        const id = `reload-mag-${weapon.id}`;
        if (!data.inventory.magazines.some(m => m.id === id)) data.inventory.magazines.push({id,name:weapon.name+" magazine",capacity:weapon.capacity,loaded:0,loadedAmmoId:""});
        swapMagazine(data,index,id);
      }
      reloadMagazine(data, index, reloadId);
    }
    if (action === "ranged-remove" && weapon?.magazineId) swapMagazine(data, index, "");
    if ((action === "ranged-remove" || action === "ammo-unload") && weapon) {
      const loadedAmmo = data.ammunition.find((item) => item.id === weapon.loadedAmmoId);
      if (weapon.loaded && !loadedAmmo) throw new Error("Loaded ammunition is missing.");
      if (loadedAmmo) {
        if (loadedAmmo.quantity + weapon.loaded > 999999) throw new Error("Ammo reserve is full.");
        loadedAmmo.quantity += weapon.loaded;
      }
      weapon.loaded = 0;
      weapon.loadedAmmoId = "";
      if (action === "ranged-remove") data.weapons.ranged.splice(index, 1);
    }
    return next;
  });
}

function renderEnglishAttackBlock(token, data, tokenLocked) {
  if (!canViewAttackBlock(token)) return "";

  const targetCharacters = getCharacters().filter(
    (item) => item.id !== token.id && item.visible !== false,
  );
  const disabledAttr = tokenLocked ? "disabled" : "";
  const pickDisabledAttr = tokenLocked || !targetCharacters.length ? "disabled" : "";
  const draft = getAttackDraft(token, data, targetCharacters);
  const skillOptions = buildSkillOptions(getAttackSkillEntries(data.odyssey), draft.skill, data.odyssey);
  const weaponOptions = buildWeaponOptions(getAttackSelectableWeapons(token), draft.weaponName);
  const selectedTarget = targetCharacters.find((target) => target.id === draft.targetTokenId) ?? null;
  const selectedTargetData = selectedTarget ? getTrackerData(selectedTarget) : null;
  const targetableBodyParts = getTargetableBodyParts(selectedTargetData, isEditable());
  const targetName = selectedTarget
    ? getCharacterName(selectedTarget)
    : draft.targetTokenName || "No target selected";
  const isPickingTarget = targetPickState.active && targetPickState.attackerTokenId === token.id;
  const attackDisabledAttr = tokenLocked || !draft.targetTokenId ? "disabled" : "";
  const weaponAccuracyDisplay = Number(draft.weaponAccuracy) || 0;

  return renderCollapsibleSection(
    "Attack",
    `
      <div data-combat-layout="attack">
      <div class="combat-form-grid">
        <input type="hidden" value="${escapeHtml(draft.targetTokenId)}" data-attack-field="targetTokenId">
        <label class="field-stack">
          <span class="field-label">Attack Skill</span>
          <select data-attack-field="skill" ${disabledAttr}>${skillOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Weapon</span>
          <select data-attack-field="weaponName" ${disabledAttr}>${weaponOptions}</select>
          <span class="od-range-readout cp-muted" data-range-modifier="attack"></span>
        </label>
        <label class="field-stack">
          <span class="field-label">Current Target</span>
          <div class="combat-value">${escapeHtml(targetName)}</div>
          <span class="od-target-distance" data-target-distance title="Distance between token centres">${measuredTargetDistance?.sourceId===token.id?escapeHtml(measuredTargetDistance.label):"—"}</span>
        </label>
        <label class="field-stack">
          <span class="field-label">Pick On Map</span>
          <button type="button" class="secondary" data-action="pick-attack-target" ${pickDisabledAttr}>
            ${isPickingTarget ? "Cancel Target Pick" : "Pick Target On Map"}
          </button>
        </label>
        <label class="field-stack">
          <span class="field-label">Target Body Part</span>
          <select data-attack-field="targetPart" ${disabledAttr}>
            ${targetableBodyParts.map(
              (part) =>
                `<option value="${part}" ${part === draft.targetPart ? "selected" : ""}>${escapeHtml(getBodyPartLabel(selectedTargetData, part))}</option>`
            ).join("")}
          </select>
        </label>
        <label class="field-stack ${getWeaponByName(token, draft.weaponName).rangedIndex != null ? "hidden" : ""}">
          <span class="field-label">Weapon Damage</span>
          <input type="number" value="${getWeaponByName(token, draft.weaponName).rangedIndex != null ? 0 : draft.weaponDamage}" data-attack-field="weaponDamage" ${disabledAttr} ${getWeaponByName(token, draft.weaponName).rangedIndex != null ? "disabled" : ""}>
        </label>
        ${renderAttackAmmunition(token, draft, false, disabledAttr)}
        <label class="field-stack">
          <span class="field-label">Weapon Accuracy</span>
          <div class="combat-value" data-weapon-accuracy-display>${weaponAccuracyDisplay >= 0 ? "+" : ""}${weaponAccuracyDisplay}</div>
        </label>
      </div>
      <div class="combat-modifiers">
        <label class="field-stack">
          <span class="field-label">Attack Bonus</span>
          <input type="number" value="${draft.attackBonuses}" data-attack-field="attackBonuses" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Attack Penalty</span>
          <input type="number" value="${draft.attackPenalties}" data-attack-field="attackPenalties" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Defense Bonus</span>
          <input type="number" value="${draft.defenseBonuses}" data-attack-field="defenseBonuses" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Defense Penalty</span>
          <input type="number" value="${draft.defensePenalties}" data-attack-field="defensePenalties" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Parry Mode</span>
          <select data-attack-field="parryMode" ${disabledAttr}>
            <option value="off" ${draft.parryMode === "off" ? "selected" : ""}>Do Not Count Parry</option>
            ${[1, 2, 3, 4, 5]
              .map(
                (value) =>
                  `<option value="${value}" ${String(value) === draft.parryMode ? "selected" : ""}>${value} Opponent${value === 1 ? "" : "s"}</option>`
              )
              .join("")}
          </select>
        </label>
      </div>
      <details class="combat-notes">
        <summary>Attack rules</summary>
        <div>Weapon Accuracy is added to Attack Bonus. Called shots: Head -30, arms/legs -15. STR Bonus affects enabled attack skills; ${escapeHtml(PARRY_SKILL_NAME)} is counted unless disabled.</div>
      </details>
      <div class="combat-action">
        <button type="button" class="success" data-action="perform-attack" ${attackDisabledAttr}>Attack</button>
      </div>
      </div>
    `,
    true,
  );
}

function renderEnglishNoTargetAttackBlock(token, data, tokenLocked) {
  if (!canViewAttackBlock(token)) return "";

  const targetCharacters = getCharacters().filter(
    (item) => item.id !== token.id && item.visible !== false,
  );
  const draft = getAttackDraft(token, data, targetCharacters);
  const skillOptions = buildSkillOptions(getAttackSkillEntries(data.odyssey), draft.skill, data.odyssey);
  const weaponOptions = buildWeaponOptions(getAttackSelectableWeapons(token), draft.weaponName);
  const disabledAttr = tokenLocked ? "disabled" : "";
  const weaponAccuracyDisplay = Number(draft.weaponAccuracy) || 0;

  return renderCollapsibleSection(
    "No Target Attack",
    `
      <div data-combat-layout="manual">
      <div class="combat-form-grid">
        <label class="field-stack">
          <span class="field-label">Attack Skill</span>
          <select data-manual-attack-field="skill" ${disabledAttr}>${skillOptions}</select>
        </label>
        <label class="field-stack">
          <span class="field-label">Weapon</span>
          <select data-manual-attack-field="weaponName" ${disabledAttr}>${weaponOptions}</select>
          <span class="od-range-readout cp-muted" data-range-modifier="manual"></span>
        </label>
        <label class="field-stack"><span class="field-label">Distance · metres</span><input type="number" min="0" step="0.1" value="${escapeHtml(draft.distanceMeters)}" data-manual-attack-field="distanceMeters" ${disabledAttr}></label>
        <label class="field-stack ${getWeaponByName(token, draft.weaponName).rangedIndex != null ? "hidden" : ""}">
          <span class="field-label">Weapon Damage</span>
          <input type="number" value="${getWeaponByName(token, draft.weaponName).rangedIndex != null ? 0 : draft.weaponDamage}" data-manual-attack-field="weaponDamage" ${disabledAttr} ${getWeaponByName(token, draft.weaponName).rangedIndex != null ? "disabled" : ""}>
        </label>
        ${renderAttackAmmunition(token, draft, true, disabledAttr)}
        <label class="field-stack">
          <span class="field-label">Weapon Accuracy</span>
          <div class="combat-value" data-weapon-accuracy-display>${weaponAccuracyDisplay >= 0 ? "+" : ""}${weaponAccuracyDisplay}</div>
        </label>
      </div>
      <div class="combat-modifiers">
        <label class="field-stack">
          <span class="field-label">Attack Bonus</span>
          <input type="number" value="${draft.manualAttackBonuses}" data-manual-attack-field="attackBonuses" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Attack Penalty</span>
          <input type="number" value="${draft.manualAttackPenalties}" data-manual-attack-field="attackPenalties" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Armor</span>
          <input type="number" min="0" max="999" value="${draft.manualArmor}" data-manual-attack-field="manualArmor" ${disabledAttr}>
        </label>
        <label class="field-stack">
          <span class="field-label">Parry</span>
          <input type="number" min="0" max="10" value="${draft.manualParry}" data-manual-attack-field="manualParry" ${disabledAttr}>
        </label>
      </div>
      <details class="combat-notes">
        <summary>Manual defense</summary>
        <div>Uses Armor and Parry entered here and does not change the saved map target. Weapon Accuracy is added to Attack Bonus.</div>
      </details>
      <div class="combat-action">
        <button type="button" class="success" data-action="perform-manual-attack" ${disabledAttr}>No Target Attack</button>
      </div>
      </div>
    `,
    false,
  );
}

function renderTokenTransferBlock(disabledAttr) {
  return renderCollapsibleSection(
    "Import / Export",
    `
      <div class="row row-gap">
        <button type="button" class="secondary" data-action="export-token-data" ${disabledAttr}>Export Token Data</button>
        <button type="button" class="secondary" data-action="open-token-import" ${disabledAttr}>Import Token Data</button>
      </div>
      <input type="file" accept=".json,.txt,.odyssey-token.json" data-token-import-input hidden>
      <div class="muted">Exports and imports body parts, attributes, skills and weapons as JSON text.</div>
      <div class="muted">Current owner, saved target and roll history stay on the destination token.</div>
    `,
    false,
  );
}

function renderEnglishDiceBlock(token, data, tokenLocked) {
  if (!canViewDiceBlock(token)) return "";

  const attributeOptions = ATTRIBUTE_UI_FIELDS
    .map(
      ([key, label]) =>
        `<option value="${escapeHtml(key)}">${escapeHtml(label)} (${data.odyssey.attributes[key] ?? 0})</option>`
    )
    .join("");
  const skillOptions = buildGroupedSkillOptions(data.odyssey);
  const tokenLockedAttr = tokenLocked ? "disabled" : "";

  return renderCollapsibleSection(
    "Dice",
    `
      <div class="dice-rolls">
        <div class="dice-roll-row">
          <div class="dice-roll-fields dice-roll-fields-three">
            <label class="field-stack"><span class="field-label">Dice Sides</span><input type="number" min="2" value="20" data-roll-field="dice"></label>
            <label class="field-stack"><span class="field-label">Dice Count</span><input type="number" min="1" max="100" value="1" data-roll-field="count"></label>
            <label class="field-stack"><span class="field-label">Modifier</span><input type="number" value="0" data-roll-field="modifier"></label>
          </div>
          <button type="button" data-action="perform-roll-dice">Roll Dice</button>
        </div>
        <div class="dice-roll-row">
          <div class="dice-roll-fields">
            <label class="field-stack"><span class="field-label">Characteristic</span><select data-roll-char-field="attribute" ${tokenLockedAttr}>${attributeOptions}</select></label>
            <label class="field-stack"><span class="field-label">Bonus / Penalty</span><input type="number" value="0" data-roll-char-field="modifier" ${tokenLockedAttr}></label>
          </div>
          <button type="button" data-action="perform-roll-char" ${tokenLockedAttr}>Roll Characteristic</button>
        </div>
        <div class="dice-roll-row">
          <div class="dice-roll-fields">
            <label class="field-stack"><span class="field-label">Skill</span><select data-roll-skill-field="skill" ${tokenLockedAttr}>${skillOptions}</select></label>
            <label class="field-stack"><span class="field-label">Bonus / Penalty</span><input type="number" value="0" data-roll-skill-field="modifier" ${tokenLockedAttr}></label>
          </div>
          <button type="button" data-action="perform-roll-skill" ${tokenLockedAttr}>Roll Skill</button>
        </div>
      </div>
    `,
    false,
  );
}

function renderPrivateGmDiceBlock() {
  if (!isEditable()) return "";

  const privateLog = gmPrivateEntries.length
    ? gmPrivateEntries
        .map(
          (entry) => `
            <div class="debug-entry">
              <div class="debug-head">
                <div class="debug-title">${escapeHtml(entry.title)}</div>
                <div class="muted">${escapeHtml(entry.timestamp)}</div>
              </div>
              <pre class="console-output">${escapeHtml(entry.body)}</pre>
            </div>`
        )
        .join("")
    : '<div class="empty">Private GM rolls will stay visible only here.</div>';

  return renderCollapsibleSection(
    "GM Private Dice",
    `
      <div class="form-grid">
        <label class="field-stack">
          <span class="field-label">Dice sides</span>
          <input type="number" min="2" value="20" data-gm-roll-field="dice">
        </label>
        <label class="field-stack">
          <span class="field-label">Dice Count</span>
          <input type="number" min="1" max="100" value="1" data-gm-roll-field="count">
        </label>
        <label class="field-stack">
          <span class="field-label">Modifier</span>
          <input type="number" value="0" data-gm-roll-field="modifier">
        </label>
      </div>
      <div class="row row-gap">
        <button type="button" data-action="perform-gm-private-roll">GM Roll</button>
      </div>
      <div class="list private-roll-log">${privateLog}</div>
    `,
    false,
  );
}

function renderTokenHud(token, data) {
  const targets = getCharacters().filter(t => t.id !== token.id && t.visible !== false);
  const draft = getAttackDraft(token, data, targets);
  const target = targets.find(t => t.id === draft.targetTokenId);
  const targetData = target ? getTrackerData(target) : null;
  return compactHud({token,floating:HUD_MODE,tracker:data,target,targetData,draft,
    skills:buildSkillOptions(getAttackSkillEntries(data.odyssey),draft.skill,data.odyssey),
    weapons:buildWeaponOptions(getAttackSelectableWeapons(token),draft.weaponName),
    parts:getTargetableBodyParts(targetData,isEditable()).map(k=>[k,getBodyPartLabel(targetData,k)]),
    ammunition:renderAttackAmmunition(token,draft,false,""),
  });
}

// The panel is rebuilt on every write; keep the scroll position of whatever scrolls around it.
function scrollParents() {
  const list = [];
  for (let node = ui.selectedTokenPanel; node; node = node.parentElement) if (node.scrollTop > 0) list.push([node, node.scrollTop]);
  const root = document.scrollingElement;
  if (root && root.scrollTop > 0 && !list.some(([node]) => node === root)) list.push([root, root.scrollTop]);
  return list;
}
function renderSelectedToken() {
  const saved = scrollParents();
  try { renderSelectedTokenNow(); } finally {
    const restore = () => { for (const [node, top] of saved) if (node.scrollTop !== top) node.scrollTop = top; };
    restore();
    if (saved.length) {
      // Observers that tidy the new buttons (icons, tooltips) run as microtasks and can shift the page: put it back before painting.
      queueMicrotask(() => { restore(); queueMicrotask(restore); });
      window.requestAnimationFrame(restore);
    }
  }
}
function renderSelectedTokenNow() {
  const panelState = captureSelectedPanelState();
  activeTokenId = resolveActiveTokenId();
  const token = getCharacterById(activeTokenId);

  if (!token) {
    ui.selectionHint.textContent = "No character token selected";
    delete ui.selectedTokenPanel.dataset.tokenId;
    ui.selectedTokenPanel.innerHTML =
      '<div class="empty">Add a character token to the map from Owlbear Rodeo Characters, then select it.</div>';
    return;
  }

  const tracked = isTrackedCharacter(token);
  const data = getTrackerData(token);
  const odyssey = getOdysseyData(token);
  const totals = getBodyTotals(data);
  const selected = selectionIds.includes(token.id);
  const tokenLocked = !canUseToken(token);
  const bodyFieldDisabled = !canEditTokenData(token) ? "disabled" : "";
  const gmOnlyDisabled = !isEditable() ? "disabled" : "";
  const showPartBlock = isEditable() || Boolean(playerId&&data.odyssey.owner.playerId===playerId);
  const lastRollText = data.lastRoll
    ? escapeHtml(data.lastRoll.summary || "Last roll recorded")
    : "No rolls synced yet";

  ui.selectionHint.textContent = selected ? "Selected on map" : "Showing current focus";

  ui.selectedTokenPanel.dataset.tokenId = token.id;
  ui.selectedTokenPanel.innerHTML = `
    <div class="selected-card">
      ${HUD_MODE && canUseToken(token) ? renderTokenHud(token, data) : ""}
      <div class="selected-head">
        <div>
          <div class="token-name">${escapeHtml(getCharacterName(token))}</div>
          <div class="token-meta">${escapeHtml(token.id.slice(0, 8))} - ${
            tracked ? "Initialized" : "Auto-init on selection"
          } - ${tokenLocked ? "Read only" : "Controllable"}</div>
        </div>
        <div class="row row-gap">
          <button type="button" data-action="open-character-hud" class="secondary">Floating HUD</button>
          <button type="button" data-action="focus-token" class="secondary">Select On Map</button>
          <button type="button" data-action="reload-token-visuals" class="secondary" ${tokenLocked ? "disabled" : ""}>Reload Token</button>
        </div>
      </div>

      <div class="summary-strip">
        ${
          canViewBodyHpSummary(token)
            ? `
              <div class="stat-chip">
                <span class="chip-label" title="Critical durability">Body CD</span>
                <span class="chip-value">${totals.current}/${totals.max}</span>
              </div>
            `
            : ""
        }
        ${renderMovementChip(token)}
        <div class="stat-chip">
          <span class="chip-label">Assigned Player</span>
          <span class="chip-value">${escapeHtml(odyssey.owner.playerName || odyssey.owner.playerId || "Unassigned")}</span>
        </div>
      </div>
      ${renderMovementTools(token)}

      ${
        isEditable()
          ? `
            ${renderOwnerFields({ odyssey }, gmOnlyDisabled)}
          `
          : ""
      }
      ${characterTools?characterTools.renderVehicle(token):''}
      ${canUseToken(token) ? effectChips(odyssey,isEditable()) : ""}
      ${canUseToken(token) ? renderCharacteristicsBlock({ odyssey }) : ""}
      ${canUseToken(token) ? renderEnglishSkillsBlock({ odyssey }, gmOnlyDisabled) : ""}
      ${canUseToken(token) && characterTools ? renderCollapsibleSection("Items", characterTools.renderInventory(data), false) : ""}



      ${renderEnglishAttackBlock(token, { odyssey }, tokenLocked)}
      ${renderEnglishNoTargetAttackBlock(token, { odyssey }, tokenLocked)}
      ${renderEnglishDiceBlock(token, { odyssey }, tokenLocked)}
      ${
        SHOW_EMBEDDED_PUBLIC_LOG
          ? renderCollapsibleSection(
              "Last Roll",
              `<pre class="console-output">${lastRollText}</pre>`,
              false,
            )
          : ""
      }
      ${
        showPartBlock
          ? isEditable() ? renderCollapsibleSection(
              "Body Parts",
              `
                <div class="row row-gap">
                  <button type="button" class="secondary" data-action="heal-limbs" ${bodyFieldDisabled}>Heal</button>
                </div>
                <div class="body-table-wrap">
                  <table class="body-table body-table-compact">
                    <thead><tr><th>Part</th><th title="Critical durability">CD</th><th>Max</th><th>Armor</th><th>Position</th><th>Other</th></tr></thead>
                    <tbody>${[SPECIAL_PART_NAME, ...getBodyPartNames(data)].map((partName) => {
                      const part = data.body[partName];
                      const fixedPart = partName === "Torso" || partName === SPECIAL_PART_NAME;
                      const penaltyDisabled = part.slot !== "other" ? "disabled" : bodyFieldDisabled;
                      const wounds=partWounds(data,partName),bodyCriticalMax=Math.max(0,part.max-(data.odyssey.inventory.armorHp?.[partName]?.max||0));const woundButtons=['minor','serious','critical'].map(kind=>'<span class="od-wound-group"><button type="button" class="od-wound-button" data-action="adjust-part-wound" data-part="'+escapeHtml(partName)+'" data-wound="'+kind+'" data-delta="-1" title="Remove 1 '+kind+' wound" aria-label="Remove '+kind+' wound on '+escapeHtml(getBodyPartLabel(data,partName))+'" '+(bodyFieldDisabled||!wounds[kind]?'disabled':'')+'>−</button><span class="od-wound-count" title="'+kind+' wounds"><b>'+({minor:'M',serious:'S',critical:'C'}[kind])+'</b><small>'+wounds[kind]+'</small></span><button type="button" class="od-wound-button" data-action="adjust-part-wound" data-part="'+escapeHtml(partName)+'" data-wound="'+kind+'" data-delta="1" title="Add 1 '+kind+' wound'+(kind==='critical'?' to body · armor unchanged':'')+'" aria-label="Add '+kind+' wound on '+escapeHtml(getBodyPartLabel(data,partName))+'" '+(bodyFieldDisabled||(kind==='critical'&&wounds.critical>=bodyCriticalMax)?'disabled':'')+'>+</button></span>').join('');
                      return `<tr>
                        <td><div class="body-part-name-line">${fixedPart ? `<span class="body-part-eye-spacer" title="Always visible"></span>` : `<label class="check-label body-part-visible" title="Visible to players"><input type="checkbox" data-action="toggle-part-hidden" data-part="${escapeHtml(partName)}" ${part.hidden ? "" : "checked"} ${bodyFieldDisabled}><span></span></label>`}<input class="body-part-name-input" type="text" maxlength="40" value="${escapeHtml(getBodyPartLabel(data, partName))}" data-action="rename-body-part" data-part="${escapeHtml(partName)}" ${fixedPart ? "disabled" : bodyFieldDisabled}>${fixedPart ? "" : `<button type="button" class="body-part-remove" data-action="remove-body-part" data-part="${escapeHtml(partName)}" title="Remove body part" aria-label="Remove ${escapeHtml(partName)}" ${bodyFieldDisabled}>×</button>`}</div></td>
                        <td><div class="inline-stepper"><button type="button" data-action="change-part" data-part="${escapeHtml(partName)}" data-field="current" data-delta="-1" ${bodyFieldDisabled}>-</button><input type="text" inputmode="numeric" maxlength="3" value="${part.current}" data-action="set-field" data-part="${escapeHtml(partName)}" data-field="current" ${bodyFieldDisabled}><button type="button" data-action="change-part" data-part="${escapeHtml(partName)}" data-field="current" data-delta="1" ${bodyFieldDisabled}>+</button></div><div class="od-part-recovery">${woundButtons}</div></td>
                        <td><input class="compact-input" type="text" inputmode="numeric" maxlength="3" value="${part.max}" data-action="set-field" data-part="${escapeHtml(partName)}" data-field="max" ${bodyFieldDisabled}></td>
                        <td><input class="compact-input" type="text" inputmode="numeric" maxlength="3" value="${part.armor}" data-action="set-field" data-part="${escapeHtml(partName)}" data-field="armor" ${bodyFieldDisabled}></td>
                        <td>${partName === "Torso" ? "Main" : partName === SPECIAL_PART_NAME ? "Special" : `<select data-action="set-field" data-part="${escapeHtml(partName)}" data-field="slot" ${bodyFieldDisabled}>${BODY_PART_SLOTS.map((slot) => `<option value="${slot}" ${part.slot === slot ? "selected" : ""}>${BODY_PART_SLOT_LABELS[slot]}</option>`).join("")}</select>`}</td>
                        <td><input class="compact-input" type="text" inputmode="numeric" maxlength="3" value="${part.attackPenalty ?? 0}" data-action="set-field" data-part="${escapeHtml(partName)}" data-field="attackPenalty" ${penaltyDisabled}></td>
                      </tr>`;
                    }).join("")}</tbody>
                  </table>
                </div>
                ${bodyPartAddOpen ? `<div class="body-part-add">
                  <label class="field-stack"><span class="field-label">Part</span><input type="text" maxlength="40" data-body-field="new-name" placeholder="Extra arm" ${bodyFieldDisabled}></label>
                  <label class="field-stack"><span class="field-label">Position</span><select data-body-field="new-slot" ${bodyFieldDisabled}>${BODY_PART_SLOTS.map((slot) => `<option value="${slot}" ${slot === "other" ? "selected" : ""}>${BODY_PART_SLOT_LABELS[slot]}</option>`).join("")}</select></label>
                  <label class="field-stack"><span class="field-label" title="Critical durability">CD</span><input type="text" inputmode="numeric" maxlength="3" min="0" max="999" value="1" data-body-field="new-max" ${bodyFieldDisabled}></label>
                  <label class="field-stack"><span class="field-label">Armor</span><input type="text" inputmode="numeric" maxlength="3" min="0" max="999" value="0" data-body-field="new-armor" ${bodyFieldDisabled}></label>
                  <label class="field-stack"><span class="field-label">Other Penalty</span><input type="text" inputmode="numeric" maxlength="3" min="0" max="999" value="0" data-body-field="new-attack-penalty" ${bodyFieldDisabled}></label>
                  <label class="check-label body-part-visible" title="Visible to players"><input type="checkbox" data-body-field="new-visible" ${bodyFieldDisabled}><span></span></label>
                  <div class="body-part-add-actions"><button type="button" class="square-icon-button" data-action="add-body-part" title="Save body part" aria-label="Save body part" ${bodyFieldDisabled}>▣</button><button type="button" class="square-icon-button danger" data-action="close-body-part-add" title="Cancel" aria-label="Cancel" ${bodyFieldDisabled}>×</button></div>
                </div>` : ""}
                <div class="item-toolbar item-toolbar-bottom"><button type="button" class="square-icon-button" data-action="open-body-part-add" title="Add body part" aria-label="Add body part" ${bodyFieldDisabled}>+</button></div>
              `,
              true,
            )
          : renderCollapsibleSection("Body Parts",playerBodyPartsView(data,[SPECIAL_PART_NAME,...getBodyPartNames(data)]),true)
          : ""
      }
      ${
        canViewOverlayPreview(token)
          ? renderCollapsibleSection(
              "Overlay Preview",
              `<pre class="console-output">${escapeHtml(formatOverlayPreviewText(data))}</pre>`,
              false,
            )
          : ""
      }
    </div>`;

  if(characterTools?.isBusy())ui.selectedTokenPanel.querySelectorAll('[data-od-action]').forEach(e=>{if(e instanceof HTMLButtonElement)e.disabled=true;});
  characterTools?.syncPool();
  arrangeCombatPanels(ui.selectedTokenPanel);
  restoreSelectedPanelState(panelState);
  ui.selectedTokenPanel.querySelectorAll('[data-weapon-draft="type"]').forEach(toggleWeaponDraftFields);
  paintRangeAdjustments();
  refreshTargetDistance();
}

function renderTrackedList() {
  const trackedCharacters = getTrackedCharacters();
  ui.trackedCount.textContent = String(trackedCharacters.length);

  if (!trackedCharacters.length) {
    ui.trackedList.innerHTML =
      '<div class="empty">No initialized characters yet. Click a token on the map to initialize it automatically.</div>';
    return;
  }

  ui.trackedList.innerHTML = trackedCharacters
    .map((token) => {
      const data = getTrackerData(token);
      const totals = getBodyTotals(data);
      const controllable = canUseToken(token);
      return `
        <button type="button" class="list-item${
          token.id === activeTokenId ? " active" : ""
        }" data-action="select-character" data-token-id="${token.id}">
          <div class="list-item-head">
            <span>${escapeHtml(getCharacterName(token))}</span>
            <span class="pill hp">${totals.current}/${totals.max}</span>
          </div>
          <div class="list-item-sub">${controllable ? "Playable" : "Read only"}</div>
        </button>`;
    })
    .join("");
}

function renderAllCharacters() {
  const characters = getCharacters();
  ui.allCount.textContent = String(characters.length);

  if (!characters.length) {
    ui.allTokensList.innerHTML =
      '<div class="empty">No character tokens are on the scene yet.</div>';
    return;
  }

  ui.allTokensList.innerHTML = characters
    .map((token) => {
      const tracked = isTrackedCharacter(token);
      const controllable = canUseToken(token);
      return `
        <div class="token-row${token.id === activeTokenId ? " active" : ""}">
          <div>
            <div class="token-row-name">${escapeHtml(getCharacterName(token))}</div>
            <div class="token-row-sub">${escapeHtml(token.id.slice(0, 8))} - ${controllable ? "Playable" : "Read only"}</div>
          </div>
          <div class="row row-gap">
            <button type="button" class="secondary" data-action="select-character" data-token-id="${
              token.id
            }">Select</button>
            <span class="pill ${tracked ? "hp" : "armor"}">${
              tracked ? "Initialized" : "Ready"
            }</span>
          </div>
        </div>`;
    })
    .join("");
}

function render() {
  ui.roleBadge.textContent = playerRole === "GM" ? "GM" : "PLAYER";
  if (ui.scanWallsBtn) ui.scanWallsBtn.hidden = playerRole !== "GM";
  if (ui.newTurnBtn) ui.newTurnBtn.hidden = playerRole !== "GM";
  if (ui.zonesBtn) { ui.zonesBtn.hidden = playerRole !== "GM"; refreshZonesButton(); }


  ui.clearDebugBtn?.classList.toggle("hidden", playerRole !== "GM");
  renderSelectedToken();
  renderDebugConsole();

}

async function syncState(showToast = false) {
  const [role, id, name, color, items, selection, players] = await Promise.all([
    OBR.player.getRole(),
    OBR.player.getId(),
    OBR.player.getName(),
    OBR.player.getColor(),
    OBR.scene.items.getItems(),
    OBR.player.getSelection(),
    OBR.party.getPlayers(),
  ]);

  playerRole = role;
  playerId = id;
  playerName = name;
  playerColor = color;
  setPartyPlayersState(players);
  setSceneItems(items);
  setSelectionState(selection);

  const selectedCharacterId = selectionIds.find((selectionId) =>
    charactersByIdCache.has(selectionId)
  );
  if (selectedCharacterId) {
    activeTokenId = selectedCharacterId;
    const initialized = await initializeCharacterToken(selectedCharacterId);
    if (initialized) {
      setSceneItems(await OBR.scene.items.getItems());
    }
  } else if (activeTokenId && !charactersByIdCache.has(activeTokenId)) {
    activeTokenId = resolveActiveTokenId();
  }

  await syncLocalOwnedHiddenTokenViews(sceneItems);
  scheduleRender();
  await syncTargetHighlight();

  if (showToast) {
    setStatus(
      `Loaded ${getCharacters().length} character token(s), ${getTrackedCharacters().length} tracked.`,
      "success"
    );
  }
}

async function selectCharacter(tokenId) {
  activeTokenId = tokenId;
  await OBR.player.select([tokenId], true);
  await initializeCharacterToken(tokenId);
  scheduleRender();
  await syncTargetHighlight();
}

async function reloadTokenVisuals() {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!canUseToken(token)) {
    setStatus("You cannot reload this token.", "error");
    return;
  }

  const currentItems = await OBR.scene.items.getItems();
  const liveToken = currentItems.find((item) => item.id === token.id) ?? token;
  if (liveToken.visible === false) {
    await syncLocalOwnedHiddenTokenViews(currentItems);
  } else {
    await removeOverlaysForToken(token.id, currentItems);
    await ensureOverlayForToken(token.id);
  }

  setSceneItems(await OBR.scene.items.getItems());
  await syncLocalOwnedHiddenTokenViews(sceneItems);
  scheduleRender();
  await syncTargetHighlight();
  setStatus(`${getCharacterName(token)} visuals reloaded.`, "success");
}

async function recoverPartWound(partName,kind,delta=-1){
 const token=getCharacterById(activeTokenId);if(!token||!isEditable()||!canEditTokenData(token))throw Error('Only the GM can edit wounds.');
 await updateTrackerData(token.id,current=>{if(!isEditable()||!canEditTokenData(getCharacterById(token.id)))throw Error('Only the GM can edit wounds.');const next=structuredClone(current);adjustPartWound(next,partName,kind,delta);return next;});
 await ensureOverlayForToken(token.id);setStatus(getBodyPartLabel(getTrackerData(getCharacterById(token.id)),partName)+' · '+kind+' wound '+(delta>0?'added':'removed'),'success');
}
async function healLimbs() {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!canEditTokenData(token)) {
    setStatus("Only the GM or assigned player can heal this token.", "error");
    return;
  }

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    for (const partName of getBodyPartNames(next)) {
      const part = next.body?.[partName];
      if (!part) continue;
      setCombinedPartHp(next,partName,part.max);
      part.minor = 0;
      part.serious = 0;
    }
    return next;
  });
  await ensureOverlayForToken(token.id);
  setStatus(`${getCharacterName(token)} healed.`, "success");
}

async function changeBodyField(partName, field, delta) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!canEditTokenData(token)) {
    setStatus("Only the GM or assigned player can edit this token.", "error");
    return;
  }

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    const part = next.body[partName];
    if (!part) return next;

    if (field === "current") {
      setCombinedPartHp(next,partName,part.current+delta);
    } else if (field === "max") {
      setCombinedPartMax(next,partName,part.max+delta);
      part.current = clamp(part.current, 0, part.max);
    } else if (field === "armor") {
      part.armor = clamp(part.armor + delta, 0, 999);
    }

    return next;
  });
  await ensureOverlayForToken(token.id);
}

async function setBodyField(partName, field, value) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!canEditTokenData(token)) {
    setStatus("Only the GM or assigned player can edit this token.", "error");
    return;
  }

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    const part = next.body[partName];
    if (!part) return next;

    const numericValue = clamp(Number(value) || 0, 0, 999);
    if (field === "current") {
      setCombinedPartHp(next,partName,numericValue);
    } else if (field === "max") {
      setCombinedPartMax(next,partName,numericValue);
      part.current = clamp(part.current, 0, part.max);
    } else if (field === "armor") {
      const inv=next.odyssey.inventory;
      if(Object.hasOwn(inv.baseArmor||{},partName))inv.baseArmor[partName]=Math.max(0,numericValue-(part.armor-inv.baseArmor[partName]));
      part.armor = numericValue;
    } else if (field === "attackPenalty") {
      part.attackPenalty = numericValue;
    } else if (field === "slot" && BODY_PART_SLOTS.includes(value)) {
      part.slot = value;
      part.attackPenalty = getBodyPartAttackPenalty(next.body, partName);
    }

    return next;
  });
  await ensureOverlayForToken(token.id);
}

async function addBodyPart() {
  const token = getCharacterById(activeTokenId);
  if (!token) throw new Error("Select a character first.");
  if (!canEditTokenData(token)) throw new Error("Only the GM or assigned player can edit this token.");
  const name = getActionFieldValue('[data-body-field="new-name"]').trim();
  const slot = getActionFieldValue('[data-body-field="new-slot"]');
  const max = clamp(Number(getActionFieldValue('[data-body-field="new-max"]')) || 0, 0, 999);
  const armor = clamp(Number(getActionFieldValue('[data-body-field="new-armor"]')) || 0, 0, 999);
  const attackPenalty = clamp(Number(getActionFieldValue('[data-body-field="new-attack-penalty"]')) || 0, 0, 999);
  const hidden = document.querySelector('[data-body-field="new-visible"]')?.checked !== true;
  if (!name) throw new Error("Enter a body part name first.");
  if (!BODY_PART_SLOTS.includes(slot)) throw new Error("Choose a body part position first.");

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    if (next.body[name]) throw new Error("A body part with this name already exists.");
    next.body[name] = {
      current: max,
      max,
      armor,
      minor: 0,
      serious: 0,
      slot,
      attackPenalty,
      hidden,
      label: name,
    };
    return next;
  });
  await ensureOverlayForToken(token.id);
}

async function removeBodyPart(partName) {
  const token = getCharacterById(activeTokenId);
  if (!token) throw new Error("Select a character first.");
  if (!canEditTokenData(token)) throw new Error("Only the GM or assigned player can edit this token.");
  if (partName === "Torso") throw new Error("Torso cannot be removed.");
  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    delete next.body[partName];
    return next;
  });
  await ensureOverlayForToken(token.id);
}

async function renameBodyPart(partName, value) {
  const token = getCharacterById(activeTokenId);
  if (!token) throw new Error("Select a character first.");
  if (!canEditTokenData(token)) throw new Error("Only the GM or assigned player can edit this token.");

  const nextName = String(value ?? "").trim().slice(0, 40);
  if (!nextName) throw new Error("Enter a body part name first.");

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    if (!next.body[partName] || nextName === partName) return next;
    next.body[partName].label = nextName;
    return next;
  });
  await ensureOverlayForToken(token.id);
}

async function toggleBodyPartHidden(partName, hidden) {
  const token = getCharacterById(activeTokenId);
  if (!token) throw new Error("Select a character first.");
  if (!canEditTokenData(token)) throw new Error("Only the GM or assigned player can edit this token.");

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    if (next.body[partName] && partName !== "Torso") next.body[partName].hidden = hidden;
    return next;
  });
  await ensureOverlayForToken(token.id);
}

async function setOwnerPlayer(ownerPlayerId) {
  if (!isEditable()) {
    setStatus("Only the GM can assign token owners.", "error");
    return;
  }

  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }

  const selectedPlayer = getSortedPartyPlayers().find((player) => player.id === ownerPlayerId);

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.odyssey ??= structuredClone(getTrackerData(token).odyssey);
    next.odyssey.owner ??= { playerId: "", playerName: "" };
    next.odyssey.owner.playerId = selectedPlayer?.id ?? "";
    next.odyssey.owner.playerName = selectedPlayer?.name ?? "";
    return next;
  });
  await ensureOverlayForToken(token.id);
}

async function setOdysseySkill(skill, value) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can edit Odyssey skills.", "error");
    return;
  }

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.odyssey.skills[skill] = clamp(Number(value) || 0, 0, 10);
    return next;
  });
}

async function setOdysseySkillStrengthBonus(skill, enabled) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can edit Odyssey skills.", "error");
    return;
  }

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.odyssey.skillStrengthBonuses ??= {};
    next.odyssey.skillStrengthBonuses[skill] = Boolean(enabled);
    return next;
  });
}

async function renameOdysseySkill(skill, label) {
  const token = getCharacterById(activeTokenId);
  if (!token) throw new Error("Select a character first.");
  if (!isEditable()) throw new Error("Only the GM can edit Odyssey skills.");
  const nextLabel = String(label ?? "").trim().slice(0, 40);
  if (!nextLabel) throw new Error("Enter a skill name first.");

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    if (!next.odyssey.skills[skill] && next.odyssey.skills[skill] !== 0) return next;
    next.odyssey.skillLabels ??= {};
    next.odyssey.skillLabels[skill] = nextLabel;
    return next;
  });
}

async function addOdysseySkillPerk(skill, perk) {
  const token = getCharacterById(activeTokenId);
  if (!token) throw new Error("Select a character first.");
  if (!isEditable()) throw new Error("Only the GM can edit skill perks.");
  const name = String(perk ?? "").trim().slice(0, 40);
  if (!name) throw new Error("Enter a perk name first.");

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.odyssey.skillPerks ??= {};
    const perks = next.odyssey.skillPerks[skill] ??= [];
    if (!perks.includes(name) && perks.length < 12) perks.push(name);
    return next;
  });
}

async function removeOdysseySkillPerk(skill, perkIndex) {
  const token = getCharacterById(activeTokenId);
  if (!token) throw new Error("Select a character first.");
  if (!isEditable()) throw new Error("Only the GM can edit skill perks.");

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    const perks = next.odyssey.skillPerks?.[skill];
    if (Array.isArray(perks)) perks.splice(perkIndex, 1);
    return next;
  });
}

async function setOdysseyAttribute(attribute, value) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can edit characteristics.", "error");
    return;
  }

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.odyssey.attributes[attribute] = clamp(Number(value) || 0, 0, 20);
    return next;
  });
}

async function addWeapon() {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can edit weapons.", "error");
    return;
  }

  const name = getActionFieldValue('[data-weapon-field="new-name"]').trim() || "New Weapon";
  const damage = clamp(Number(getActionFieldValue('[data-weapon-field="new-damage"]')) || 0, -999, 999);
  const accuracy = clamp(Number(getActionFieldValue('[data-weapon-field="new-accuracy"]')) || 0, -999, 999);
  
  const rangedField = ui.selectedTokenPanel.querySelector(
    '[data-weapon-field="new-ranged"]',
  );

  const ranged =
    rangedField instanceof HTMLInputElement && rangedField.checked;

	await updateTrackerData(token.id, (current) => {
	  const next = structuredClone(current);

	  if (ranged) {
		next.odyssey.weapons.ranged ??= [];

		next.odyssey.weapons.ranged.push({
		  id: crypto.randomUUID(),
		  name,
		  damage: 0,
		  accuracy,
		  capacity: 0,
		  loaded: 0,
		  loadedAmmoId: "",
		  ammoIds: [],
		});
	  } else {
		next.odyssey.weapons.melee ??= [];

		next.odyssey.weapons.melee.push({
		  name,
		  damage,
		  accuracy,
		});
	  }

	  return next;
	});

	if (!ranged) {
	  syncAttackWeaponInputs(token.id, name, damage, accuracy);
	}
  setStatus(`Weapon "${name}" saved for ${getCharacterName(token)}.`, "success");
}

async function setWeaponDamage(index, value) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can edit weapons.", "error");
    return;
  }

  const currentWeapon = getOdysseyData(token).weapons?.melee?.[index] ?? { name: "Default", damage: 0, accuracy: 0 };
  const currentWeaponName = currentWeapon.name ?? "Default";
  const nextDamage = clamp(Number(value) || 0, -999, 999);

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.odyssey.weapons.melee ??= [];
    if (!next.odyssey.weapons.melee[index]) {
      next.odyssey.weapons.melee[index] = { name: "Default", damage: 0, accuracy: 0 };
    }
    next.odyssey.weapons.melee[index].damage = nextDamage;
    return next;
  });
  const currentDraft = attackFormDrafts.get(token.id) ?? {};
  if (currentDraft.weaponName === currentWeaponName) {
    syncAttackWeaponInputs(token.id, currentWeaponName, nextDamage, currentWeapon.accuracy ?? 0);
  }
}

async function setWeaponAccuracy(index, value) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can edit weapons.", "error");
    return;
  }

  const currentWeapon = getOdysseyData(token).weapons?.melee?.[index] ?? { name: "Default", damage: 0, accuracy: 0 };
  const currentWeaponName = currentWeapon.name ?? "Default";
  const nextAccuracy = clamp(Number(value) || 0, -999, 999);

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.odyssey.weapons.melee ??= [];
    if (!next.odyssey.weapons.melee[index]) {
      next.odyssey.weapons.melee[index] = { name: "Default", damage: 0, accuracy: 0 };
    }
    next.odyssey.weapons.melee[index].accuracy = nextAccuracy;
    return next;
  });
  const currentDraft = attackFormDrafts.get(token.id) ?? {};
  if (currentDraft.weaponName === currentWeaponName) {
    syncAttackWeaponInputs(token.id, currentWeaponName, currentWeapon.damage ?? 0, nextAccuracy);
  }
}

async function setWeaponName(index, value) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can edit weapons.", "error");
    return;
  }

  const previousWeapon = getOdysseyData(token).weapons?.melee?.[index] ?? { name: "Default", damage: 0, accuracy: 0 };
  const nextWeaponName = String(value || "").trim() || "Default";

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.odyssey.weapons.melee ??= [];
    if (!next.odyssey.weapons.melee[index]) {
      next.odyssey.weapons.melee[index] = { name: "Default", damage: 0, accuracy: 0 };
    }
    next.odyssey.weapons.melee[index].name = nextWeaponName;
    return next;
  });
  const currentDraft = attackFormDrafts.get(token.id) ?? {};
  if (currentDraft.weaponName === previousWeapon.name) {
    syncAttackWeaponInputs(token.id, nextWeaponName, previousWeapon.damage, previousWeapon.accuracy ?? 0);
  }
}

async function removeWeapon(type = "melee", index) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!isEditable()) {
    setStatus("Only the GM can edit weapons.", "error");
    return;
  }

 const currentWeapons = getOdysseyData(token).weapons?.[type] ?? [];
 const removedWeapon = currentWeapons[index];
  if (!removedWeapon) {
    setStatus("Weapon not found.", "error");
    return;
  }

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
	const weapons = next.odyssey.weapons[type] ?? [];
	const weapon = weapons[index];

	if (type === "ranged" && weapon?.magazineId) swapMagazine(next.odyssey, index, "");
	if (type === "ranged" && weapon?.loaded > 0) {
	  const ammo = next.odyssey.ammunition.find(
		(item) => item.id === weapon.loadedAmmoId,
	  );

	  if (ammo) {
		ammo.quantity += weapon.loaded;
	  }
	}

	next.odyssey.weapons[type] = weapons.filter(
	  (_weapon, weaponIndex) => weaponIndex !== index,
	);
    return next;
  });
  const refreshedToken = getCharacterById(token.id);
  const fallbackWeapon = refreshedToken
    ? getDefaultAttackWeapon(refreshedToken)
    : { name: UNARMED_WEAPON_NAME, damage: 0, accuracy: 0 };
  syncAttackWeaponInputs(token.id, fallbackWeapon.name, fallbackWeapon.damage, fallbackWeapon.accuracy ?? 0);
  setStatus(`Weapon "${removedWeapon.name}" removed.`, "success");
}

async function autosaveDraftField(draft) {
  const token = getCharacterById(draft.tokenId);
  if (!token) return;

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);

    if (draft.action === "set-odyssey-skill") {
      if (!isEditable()) return next;
      next.odyssey.skills[draft.skill] = clamp(Number(draft.value) || 0, 0, 10);
      return next;
    }

    if (draft.action === "set-odyssey-attribute") {
      if (!isEditable()) return next;
      next.odyssey.attributes[draft.attribute] = clamp(Number(draft.value) || 0, 0, 20);
      return next;
    }

    if (draft.action === "set-weapon-damage") {
      next.odyssey.weapons.melee ??= [];
      if (!next.odyssey.weapons.melee[draft.weaponIndex]) {
        next.odyssey.weapons.melee[draft.weaponIndex] = { name: "Default", damage: 0, accuracy: 0 };
      }
      next.odyssey.weapons.melee[draft.weaponIndex].damage = clamp(Number(draft.value) || 0, -999, 999);
      return next;
    }

    if (draft.action === "set-weapon-accuracy") {
      next.odyssey.weapons.melee ??= [];
      if (!next.odyssey.weapons.melee[draft.weaponIndex]) {
        next.odyssey.weapons.melee[draft.weaponIndex] = { name: "Default", damage: 0, accuracy: 0 };
      }
      next.odyssey.weapons.melee[draft.weaponIndex].accuracy = clamp(Number(draft.value) || 0, -999, 999);
      return next;
    }

    if (draft.action === "set-weapon-name") {
      next.odyssey.weapons.melee ??= [];
      if (!next.odyssey.weapons.melee[draft.weaponIndex]) {
        next.odyssey.weapons.melee[draft.weaponIndex] = { name: "Default", damage: 0, accuracy: 0 };
      }
      next.odyssey.weapons.melee[draft.weaponIndex].name = String(draft.value || "").trim() || "Default";
      return next;
    }

    if (draft.action === "set-field") {
      if (!canEditTokenData(token)) return next;
      const part = next.body[draft.partName];
      if (!part) return next;
      const numericValue = clamp(Number(draft.value) || 0, 0, 999);
      if (draft.field === "current") {
        setCombinedPartHp(next,draft.partName,numericValue);
      } else if (draft.field === "max") {
        setCombinedPartMax(next,draft.partName,numericValue);
        part.current = clamp(part.current, 0, part.max);
      } else if (draft.field === "armor") {
        part.armor = numericValue;
      }
      return next;
    }

    return next;
  });

  if (draft.action === "set-field") {
    await ensureOverlayForToken(token.id);
  }
}

function queueInputAutosave(draft) {
  const key = [
    draft.tokenId,
    draft.action,
    draft.field ?? "",
    draft.skill ?? "",
    draft.attribute ?? "",
    draft.weaponIndex ?? "",
    draft.partName ?? "",
  ].join("|");
  const fieldKey=draft.action==='set-field'?'part:'+draft.partName+':'+draft.field:draft.action==='set-odyssey-attribute'?'attribute:'+draft.attribute:draft.action==='set-odyssey-skill'?'skill:'+draft.skill:draft.action==='set-weapon-name'?'weapon-name:'+draft.weaponIndex:draft.action==='set-weapon-damage'?'weapon-damage:'+draft.weaponIndex:'weapon-accuracy:'+draft.weaponIndex;
  const pending=pendingFieldDrafts.set(draft.tokenId,fieldKey,draft.value);
  const existing = inputAutosaveTimers.get(key);
  if (existing) {
    clearTimeout(existing);
  }

  const timeoutId = setTimeout(() => {
    inputAutosaveTimers.delete(key);
    void autosaveDraftField(draft).then(()=>{pendingFieldDrafts.finish(draft.tokenId,fieldKey,pending);},error=>{console.warn('[Body HP] Autosave failed',error);setStatus('Unable to save field. Your input is retained; edit it to retry.','error');});
  }, 250);

  inputAutosaveTimers.set(key, timeoutId);
}

function getActionFieldValue(selector) {
  const tokenPanel = ui.selectedTokenPanel;
  const field = tokenPanel.querySelector(selector);
  if (!(field instanceof HTMLInputElement || field instanceof HTMLSelectElement)) {
    return "";
  }
  return field.value;
}

let attackPending = false;
async function performAttack(options = {}) {
  if (attackPending) return;
  attackPending = true;
  try {
    await performAttackOnce(options);
  } finally {
    attackPending = false;
  }
}

// Walls interrupt attacks: a blocking wall on the straight line between the two tokens' centres.
async function attackLineBlocked(attacker, target) {
  const segments = wallSegments(await OBR.scene.items.getItems());
  if (!segments.length) return false;
  const [from, to] = await Promise.all([tokenCenter(attacker), tokenCenter(target)]);
  return lineBlocked(from, to, segments);
}

async function performAttackOnce({ manualDefense = false } = {}) {
  const attacker = getCharacterById(activeTokenId);
  if (!attacker) {
    setStatus("Select an attacker token first.", "error");
    return;
  }
  if (!canUseToken(attacker)) {
    setStatus("You cannot roll for this attacker token.", "error");
    return;
  }

  const savedTargetTokenId = getActionFieldValue('[data-attack-field="targetTokenId"]') || "";
  const targetTokenId = manualDefense ? "" : savedTargetTokenId;
  const target = targetTokenId ? getCharacterById(targetTokenId) : null;
  if (!manualDefense && !targetTokenId) {
    setStatus("Pick a target on the map first.", "error");
    return;
  }
  if (targetTokenId && !target) {
    setStatus("Choose a valid target token.", "error");
    return;
  }
  if (target?.visible === false) {
    setStatus("Hidden tokens cannot be targeted.", "error");
    return;
  }
  if (target && target.id === attacker.id) {
    setStatus("Attacker and target must be different tokens.", "error");
    return;
  }
  // Nothing is rolled or spent before this check. Players cannot attack through a wall; the GM may overrule it.
  let wallNote = "";
  if (target && await attackLineBlocked(attacker, target)) {
    if (playerRole !== "GM") {
      setStatus("The target is behind a wall: the attack is blocked.", "error");
      return;
    }
    const proceed = await formDialog("Target behind a wall", [], { message: "A wall blocks the line between the two tokens. Attack anyway?", submitLabel: "Attack anyway" });
    if (!proceed) {
      setStatus("Attack cancelled: the target is behind a wall.", "info");
      return;
    }
    wallNote = "GM attacked through a wall";
  }

  const attackerOdyssey = getOdysseyData(attacker);
  const targetData = target ? getTrackerData(target) : null;
  const targetOdyssey = target ? getOdysseyData(target) : null;
  let skillName =
    manualDefense
      ? getActionFieldValue('[data-manual-attack-field="skill"]') || getActionFieldValue('[data-attack-field="skill"]')
      : getActionFieldValue('[data-attack-field="skill"]');
  const weaponName =
    manualDefense
      ? getActionFieldValue('[data-manual-attack-field="weaponName"]') || getActionFieldValue('[data-attack-field="weaponName"]')
      : getActionFieldValue('[data-attack-field="weaponName"]');
  if(attackerOdyssey.pilotMissing)throw Error('Vehicle driver is unavailable. Exit the vehicle or select another driver.');
  if(weaponName?.startsWith('implant:')&&!implantAttacks(attackerOdyssey).some(w=>w.selectionKey===weaponName))throw Error('Implant attack is no longer equipped. Select a weapon.');
  const selectedWeapon = getWeaponByName(attacker, weaponName);
  // An EMP-hit weapon cannot be used until the GM restores it.
  const downWeapon = [...(attackerOdyssey.weapons?.melee || []), ...(attackerOdyssey.weapons?.ranged || [])].find((w) => w.name === selectedWeapon.name && w.offline);
  if (downWeapon) throw new Error(`${downWeapon.name} is ${downWeapon.offline === "burned" ? "burned out" : "offline"} (EMP). The GM can restore it.`);
  if(selectedWeapon.implantId){skillName=resolveAbilitySkill(attackerOdyssey,selectedWeapon.boundSkill);if(!skillName)throw Error('Learn or grant the implant attack skill before attacking.');}
  const shotPrefix = manualDefense ? "data-manual-attack-field" : "data-attack-field";
  const shot = selectedWeapon.rangedIndex == null ? null : getAmmoShot(
    attackerOdyssey,
    selectedWeapon.rangedIndex,
    getActionFieldValue(`[${shotPrefix}="ammoId"]`),
    Number(getActionFieldValue(`[${shotPrefix}="rounds"]`)),
  );
  const requestedTargetPart = manualDefense ? "Torso" : getActionFieldValue('[data-attack-field="targetPart"]');
  const weaponDamage = Number(
    manualDefense
      ? getActionFieldValue('[data-manual-attack-field="weaponDamage"]') || getActionFieldValue('[data-attack-field="weaponDamage"]')
      : getActionFieldValue('[data-attack-field="weaponDamage"]')
  ) || 0;
  const manualAttackBonuses = Number(
    manualDefense
      ? getActionFieldValue('[data-manual-attack-field="attackBonuses"]') || getActionFieldValue('[data-attack-field="attackBonuses"]')
      : getActionFieldValue('[data-attack-field="attackBonuses"]')
  ) || 0;
  const weaponAccuracy = Number(selectedWeapon?.accuracy) || 0;
  const attackDistance=target&&targetDistance?await targetDistance.measure(attacker,target):null;
  const enteredDistance=manualDefense?getActionFieldValue('[data-manual-attack-field="distanceMeters"]'):null;
  const meters=manualDefense?(String(enteredDistance??'').trim()===''?null:Number(enteredDistance)):attackDistance?.meters;
  const range=rangeAdjustment(selectedWeapon,meters,attackerOdyssey,skillName);
  if(range.required)throw new Error(manualDefense?'Enter distance in metres for this weapon.':'Set scene ruler units to metres or feet to calculate weapon range.');
  const effectAccuracy = Number(attackerOdyssey.modifiers?.accuracy) || 0; // e.g. -50 inside a smoke cloud
  const attackBonuses = manualAttackBonuses + weaponAccuracy + Math.max(0,range.modifier) + Math.max(0,effectAccuracy);
  const manualAttackPenalties = Number(
    manualDefense
      ? getActionFieldValue('[data-manual-attack-field="attackPenalties"]') || getActionFieldValue('[data-attack-field="attackPenalties"]')
      : getActionFieldValue('[data-attack-field="attackPenalties"]')
  ) || 0;
  const availableTargetParts = getTargetableBodyParts(targetData, isEditable());
  const targetPart = manualDefense ? "Torso" : (availableTargetParts.includes(requestedTargetPart) ? requestedTargetPart : "Torso");
  const automaticTargetPenalty = manualDefense ? 0 : getBodyPartAttackPenalty(targetData, targetPart);
  const totalAttackPenalties = manualAttackPenalties + automaticTargetPenalty + Math.max(0,-range.modifier) + Math.max(0,-effectAccuracy);
  const defenseBonuses = Number(getActionFieldValue('[data-attack-field="defenseBonuses"]')) || 0;
  const defensePenalties = Number(getActionFieldValue('[data-attack-field="defensePenalties"]')) || 0;
  const manualArmor = clamp(
    Number(
      manualDefense
        ? getActionFieldValue('[data-manual-attack-field="manualArmor"]') || getActionFieldValue('[data-attack-field="manualArmor"]')
        : getActionFieldValue('[data-attack-field="manualArmor"]')
    ) || 0,
    0,
    999,
  );
  const manualParry = clamp(
    Number(
      manualDefense
        ? getActionFieldValue('[data-manual-attack-field="manualParry"]') || getActionFieldValue('[data-attack-field="manualParry"]')
        : getActionFieldValue('[data-attack-field="manualParry"]')
    ) || 0,
    0,
    10,
  );
  const parryMode = getActionFieldValue('[data-attack-field="parryMode"]') || "off";
  const parryDivisor = getParryDivisor(parryMode);
  saveAttackDraftValue(attacker.id, "skill", skillName);
  saveAttackDraftValue(attacker.id, "weaponName", weaponName);
  if (!manualDefense) {
    saveAttackDraftValue(attacker.id, "targetTokenId", targetTokenId);
    saveAttackDraftValue(attacker.id, "targetTokenName", target ? getCharacterName(target) : "");
    await persistAttackTargetToken(attacker.id, targetTokenId);
  }
  saveAttackDraftValue(attacker.id, "targetPart", targetPart);
  saveAttackDraftValue(attacker.id, "weaponDamage", String(weaponDamage));
  saveAttackDraftValue(
    attacker.id,
    manualDefense ? "manualAttackBonuses" : "attackBonuses",
    manualDefense
      ? getActionFieldValue('[data-manual-attack-field="attackBonuses"]')
      : getActionFieldValue('[data-attack-field="attackBonuses"]'),
  );
  saveAttackDraftValue(
    attacker.id,
    manualDefense ? "manualAttackPenalties" : "attackPenalties",
    manualDefense
      ? getActionFieldValue('[data-manual-attack-field="attackPenalties"]')
      : getActionFieldValue('[data-attack-field="attackPenalties"]'),
  );
  saveAttackDraftValue(attacker.id, "defenseBonuses", getActionFieldValue('[data-attack-field="defenseBonuses"]'));
  saveAttackDraftValue(attacker.id, "defensePenalties", getActionFieldValue('[data-attack-field="defensePenalties"]'));
  saveAttackDraftValue(
    attacker.id,
    "manualArmor",
    manualDefense
      ? getActionFieldValue('[data-manual-attack-field="manualArmor"]')
      : getActionFieldValue('[data-attack-field="manualArmor"]'),
  );
  saveAttackDraftValue(
    attacker.id,
    "manualParry",
    manualDefense
      ? getActionFieldValue('[data-manual-attack-field="manualParry"]')
      : getActionFieldValue('[data-attack-field="manualParry"]'),
  );
  saveAttackDraftValue(attacker.id, "parryMode", parryMode);
  const specialPartState = targetData?.body?.[SPECIAL_PART_NAME] ?? null;
  const specialWasActive =
    Boolean(target) &&
    hasConfiguredSpecial(targetData) &&
    (Number(specialPartState?.max) || 0) > 0 &&
    (Number(specialPartState?.current) || 0) > 0;
  const baseTargetArmor = target
    ? (Number(targetData?.body?.[targetPart]?.armor) || 0) +
      (specialWasActive ? Number(specialPartState?.armor) || 0 : 0)
    : manualArmor;
  const targetArmor = effectiveArmor(baseTargetArmor, shot?.penetration ?? 0);
  const targetPartState = targetData?.body?.[targetPart] ?? { current: 0, max: 0, armor: 0, minor: 0, serious: 0 };
  const beforeHp = target ? (targetPartState.current ?? 0) : null;
  const beforeMinor = target ? (targetPartState.minor ?? 0) : null;
  const beforeSerious = target ? (targetPartState.serious ?? 0) : null;
  const specialBeforeHp = specialWasActive ? Number(specialPartState?.current) || 0 : null;
  const strengthBonus = !shot && getSkillStrengthBonusFlag(attackerOdyssey, skillName)
    ? Math.max((attackerOdyssey.attributes.Strength ?? 0) - 10, 0)
    : 0;
  const finalWeaponDamage = shot ? shot.damage : (selectedWeapon.implantId?selectedWeapon.damage:weaponDamage) + strengthBonus;
  const baseTargetParry = target
    ? (targetOdyssey?.skills?.[PARRY_SKILL_NAME] ?? 0)
    : manualParry;
  const targetParry =
    parryDivisor <= 0
      ? 0
      : Math.max(Math.floor(baseTargetParry / parryDivisor), 0);

  const result = resolveAttack({
    attackSkill: attackerOdyssey.skills[skillName] ?? 0,
    weaponDamage: finalWeaponDamage,
    defenseBonuses,
    defensePenalties,
    attackBonuses,
    attackPenalties: totalAttackPenalties,
    parry: targetParry,
    targetPart,
    targetArmor,
  });
  const specialResolution =
    target && result.hit && result.damage
      ? projectDamageWithSpecialProtection({
          specialPart: specialPartState,
          targetPart: targetPartState,
          damage: result.damage,
          targetPartName: targetPart,
        })
      : {
          specialProjectedState: specialPartState ? getNormalizedPartState(specialPartState) : null,
          projectedTargetState: {
            ...(target ? getNormalizedPartState(targetPartState) : {}),
            critApplied: 0,
          },
          specialActive: false,
          specialArmor: 0,
          damageAppliedLabel: "No Damage",
        };
  const projectedPartState = specialResolution.projectedTargetState;
  const equipmentCrit=projectedPartState.critApplied||0;
  if(target&&result.hit&&equipmentCrit) {
    const preview=getTrackerData(target),equipment=absorbEquipmentCritical(preview,result.targetPart,equipmentCrit);
    projectedPartState.current=Math.max(0,(targetPartState.current||0)-equipmentCrit);
  }
  const projectedSpecialState = specialResolution.specialProjectedState;
  const afterHp = target ? (projectedPartState.current ?? beforeHp) : null;
  const afterMinor = target ? (projectedPartState.minor ?? beforeMinor) : null;
  const afterSerious = target ? (projectedPartState.serious ?? beforeSerious) : null;
  const specialAfterHp = specialWasActive ? (projectedSpecialState?.current ?? specialBeforeHp) : null;
  const resolvedTargetName = target ? getCharacterName(target) : "Manual Defense";
  const damageSummary =
    specialResolution.specialActive &&
    result.hit &&
    specialResolution.damageAppliedLabel !== "No Damage"
      ? `${result.summary} Applied: ${specialResolution.damageAppliedLabel}.`
      : result.summary;
  const resolvedAttackSummary = shot
    ? `${damageSummary} ${shot.name} x${shot.count}; ammo damage ${shot.damage}; armor ${baseTargetArmor} -> ${targetArmor} (AP ${shot.penetration}).`
    : damageSummary;

  await updateTrackerData(attacker.id, (current) => {
    const next = structuredClone(current);
    if(attackerOdyssey.pilot?.id&&next.odyssey.vehicle?.pilotTokenId!==attackerOdyssey.pilot.id)throw Error('Vehicle driver changed. Retry the attack.');
    if(selectedWeapon.implantId){const ability=implantAttacks(next.odyssey).find(w=>w.id===selectedWeapon.id);if(!ability||ability.damage!==selectedWeapon.damage||ability.accuracy!==selectedWeapon.accuracy||ability.boundSkill!==selectedWeapon.boundSkill)throw Error('Implant attack changed. Retry the attack.');}
    if (shot) {
      if (next.odyssey.weapons.ranged[selectedWeapon.rangedIndex]?.id !== selectedWeapon.id) throw new Error("Weapon changed. Please retry the attack.");
      consumeAmmo(next.odyssey, selectedWeapon.rangedIndex, shot);
    }
    next.lastRoll = {
      eventId: 0,
      actorName: playerName || "Owlbear Player",
      summary: `${getCharacterName(attacker)} -> ${resolvedTargetName}: ${resolvedAttackSummary}`,
      outcome: result.outcome,
      total: result.attackTotal,
      targetPart: result.targetPart,
      timestamp: new Date().toISOString(),
      source: "owlbear-extension",
    };
    next.history = [next.lastRoll, ...(next.history ?? [])].slice(0, 12);
    return next;
  });

  if (target) {
    await updateTrackerData(target.id, (current) => {
      const next = structuredClone(current);
      if (specialResolution.specialActive && next.body[SPECIAL_PART_NAME]) {
        setCombinedPartHp(next,SPECIAL_PART_NAME,projectedSpecialState.current);
        next.body[SPECIAL_PART_NAME].minor = projectedSpecialState.minor;
        next.body[SPECIAL_PART_NAME].serious = projectedSpecialState.serious;
      }
      if (result.hit && next.body[result.targetPart]) {
        absorbEquipmentCritical(next,result.targetPart,equipmentCrit);
        next.body[result.targetPart].current = projectedPartState.current;
        next.body[result.targetPart].minor = projectedPartState.minor;
        next.body[result.targetPart].serious = projectedPartState.serious;
      }
      next.lastRoll = {
        eventId: 0,
        actorName: getCharacterName(attacker),
        summary: resolvedAttackSummary,
        outcome: result.outcome,
        total: result.attackTotal,
        targetPart: result.targetPart,
        timestamp: new Date().toISOString(),
        source: "owlbear-extension",
      };
      next.history = [next.lastRoll, ...(next.history ?? [])].slice(0, 12);
      return next;
    });
  }

  if (target) {
    await ensureOverlayForToken(target.id);
  }
  await pushDebugEntry(
    `${getAttackOutcomeIcon(result.outcome)} ${getCharacterName(attacker)} attacks ${resolvedTargetName}`,
    formatAttackDebug({
      distance: attackDistance||(Number.isFinite(meters)?{label:meters+' m (manual)'}:null),
      range,
      attackerName: getCharacterName(attacker),
      targetName: resolvedTargetName,
      targetPart,
      attackSkillName: skillName,
      attackSkillValue: attackerOdyssey.skills[skillName] ?? 0,
      weaponDamage: finalWeaponDamage,
      weaponAccuracy,
      strengthBonus,
      manualAttackBonuses,
      totalAttackBonuses: attackBonuses,
      manualAttackPenalties,
      automaticTargetPenalty,
      effectAccuracy,
      totalAttackPenalties,
      defenseBonuses,
      defensePenalties,
      baseTargetParry,
      targetParry,
      parryMode,
      targetArmor,
      specialArmor: specialResolution.specialArmor,
      specialActive: specialResolution.specialActive,
      result,
      beforeHp,
      afterHp,
      specialBeforeHp,
      specialAfterHp,
      beforeMinor,
      afterMinor,
      beforeSerious,
      afterSerious,
      critApplied: projectedPartState.critApplied ?? 0,
      damageAppliedLabel: specialResolution.damageAppliedLabel,
      wallNote,
    }),
    result.hit ? "success" : "info",
  );
  setStatus(`${getCharacterName(attacker)} -> ${resolvedTargetName}: ${resolvedAttackSummary}`, result.hit ? "success" : "info");
}

async function performRollDice() {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!canUseToken(token)) {
    setStatus("You cannot roll for this token.", "error");
    return;
  }

  const dice = Number(getActionFieldValue('[data-roll-field="dice"]')) || 20;
  const count = Number(getActionFieldValue('[data-roll-field="count"]')) || 1;
  const modifier = Number(getActionFieldValue('[data-roll-field="modifier"]')) || 0;
  const result = rollDice(dice, modifier, count);
  const diceLabel = `${result.count}d${result.sides}`;
  const summary = buildDiceRollSummary(diceLabel, result);

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.lastRoll = {
      eventId: 0,
      actorName: playerName || "Owlbear Player",
      summary,
      outcome: "roll",
      total: result.total,
      targetPart: "",
      timestamp: new Date().toISOString(),
      source: "owlbear-extension",
    };
    next.history = [next.lastRoll, ...(next.history ?? [])].slice(0, 12);
    return next;
  });

  await pushDebugEntry(`${getCharacterName(token)} rolls dice`, formatDiceDebug({
    tokenName: getCharacterName(token),
    result,
  }), "success");
  setStatus(summary, "success");
}

async function addOdysseySkill() {
  if (!isEditable()) {
    setStatus("Only the GM can add skills.", "error");
    return;
  }

  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }

  const name = getActionFieldValue('[data-skill-field="new-name"]').trim();
  const value = clamp(Number(getActionFieldValue('[data-skill-field="new-value"]')) || 0, 0, 10);
  const strengthBonusField = ui.selectedTokenPanel.querySelector(
    '[data-skill-field="new-strength-bonus"]',
  );
  const addStrengthBonus =
    strengthBonusField instanceof HTMLInputElement ? strengthBonusField.checked : false;
  if (!name) {
    setStatus("Enter a skill name first.", "error");
    return;
  }
  const category =
    name === MELEE_SKILL_NAME || name === PARRY_SKILL_NAME
      ? COMBAT_SKILL_CATEGORY
      : getActionFieldValue('[data-skill-field="new-category"]') === COMBAT_SKILL_CATEGORY
        ? COMBAT_SKILL_CATEGORY
        : getActionFieldValue('[data-skill-field="new-category"]') === ABILITIES_SKILL_CATEGORY
          ? ABILITIES_SKILL_CATEGORY
          : APPLIED_SKILL_CATEGORY;

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.odyssey.skills[name] = value;
    next.odyssey.skillCategories ??= {};
    next.odyssey.skillStrengthBonuses ??= {};
    next.odyssey.skillLabels ??= {};
    next.odyssey.skillPerks ??= {};
    next.odyssey.skillCategories[name] = category;
    next.odyssey.skillStrengthBonuses[name] =
      name === MELEE_SKILL_NAME
        ? true
        : name === PARRY_SKILL_NAME
          ? false
          : Boolean(addStrengthBonus);
    next.odyssey.skillLabels[name] = name;
    next.odyssey.skillPerks[name] = [];
    return next;
  });
  setStatus(`Skill "${name}" saved for ${getCharacterName(token)}.`, "success");
}

async function removeOdysseySkill(skillName) {
  if (!isEditable()) {
    setStatus("Only the GM can remove skills.", "error");
    return;
  }
  if (CORE_COMBAT_SKILLS.includes(skillName)) {
    setStatus("Core combat skills cannot be removed.", "error");
    return;
  }

  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    delete next.odyssey.skills[skillName];
    delete next.odyssey.skillCategories?.[skillName];
    delete next.odyssey.skillStrengthBonuses?.[skillName];
    delete next.odyssey.skillLabels?.[skillName];
    delete next.odyssey.skillPerks?.[skillName];
    return next;
  });
  setStatus(`Skill "${skillName}" removed.`, "success");
}

async function performRollCharOnce(options = {}) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!canUseToken(token)) {
    setStatus("You cannot roll for this token.", "error");
    return;
  }

  const attribute = options.attribute ?? (getActionFieldValue('[data-roll-char-field="attribute"]') || "Strength");
  if (!ATTRIBUTE_UI_FIELDS.some(([key]) => key === attribute)) throw new Error("Unknown characteristic.");
  const modifier = options.modifier ?? (Number(getActionFieldValue('[data-roll-char-field="modifier"]')) || 0);
  const odyssey = getOdysseyData(token);
  if(odyssey.pilotMissing)throw Error('Vehicle driver is unavailable.');
  const result = rollCharacterCheck(odyssey.attributes[attribute] ?? 0, modifier);
  const attributeLabel =
    ATTRIBUTE_UI_FIELDS.find(([key]) => key === attribute)?.[1] ?? attribute;
  const summary = `${getResolvedCheckResultIcon(result.result)} Characteristic ${attributeLabel}: ${result.roll} vs ${result.finalAttribute} (${result.result})`;

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.lastRoll = {
      eventId: 0,
      actorName: getCharacterName(token),
      summary,
      outcome: "roll-char",
      total: result.roll,
      targetPart: "",
      timestamp: new Date().toISOString(),
      source: "owlbear-extension",
    };
    next.history = [next.lastRoll, ...(next.history ?? [])].slice(0, 12);
    return next;
  });

  await pushDebugEntry(
    `${getResolvedCheckResultIcon(result.result)} ${getCharacterName(token)} rolls characteristic`,
    formatRollCharDebug({
      tokenName: getCharacterName(token),
      attributeLabel,
      result,
    }),
    isResolvedCheckResultSuccess(result.result) ? "success" : result.result === "Critical Failure" ? "error" : "info",
  );
  setStatus(summary, isResolvedCheckResultSuccess(result.result) ? "success" : "error");
}

async function setVehicleState(vehicleId,enabled,pilotId=''){
 const fresh=(await OBR.scene.items.getItems()).filter(isCharacterToken);
 await queueTrackerWrite(vehicleId,()=>OBR.scene.items.updateItems([vehicleId],changed=>{
  const items=[...fresh.filter(t=>t.id!==vehicleId),...changed];const vehicle=changed.find(t=>t.id===vehicleId);if(!vehicle)throw Error('Vehicle is unavailable.');const data=getTrackerData(vehicle),current=data.odyssey.vehicle;
  if(playerRole!=='GM'&&(!current?.enabled||!enabled))throw Error('Only the GM can configure vehicles.');
  if(current?.pilotTokenId&&pilotId&&current.pilotTokenId!==pilotId)throw Error('Vehicle already has a driver. Exit first.');
  if(!pilotId&&current?.pilotTokenId&&playerRole!=='GM'){const previous=items.find(t=>t.id===current.pilotTokenId);if(!previous||!canPlayerControlToken(playerRole,playerId,previous))throw Error('Only the driver or GM can exit this vehicle.');}
  if(pilotId){const pilot=items.find(t=>t.id===pilotId);if(!pilot||pilot.id===vehicle.id||getTrackerData(pilot).odyssey.vehicle?.enabled||!canPlayerControlToken(playerRole,playerId,pilot))throw Error('Choose a character you control as driver.');if(items.some(t=>t.id!==vehicleId&&getTrackerData(t).odyssey.vehicle?.pilotTokenId===pilotId))throw Error('This character is already driving another vehicle.');}
  if(enabled)data.odyssey.vehicle={enabled:true,pilotTokenId:pilotId};else delete data.odyssey.vehicle;
  vehicle.metadata[META_KEY]=sanitizeTrackerData(data);
 }));await syncState();scheduleRender();
}

async function transferCharacterEntry(sourceId,targetId,type,entryId,quantity=1) {
  let result,names;
  await queueTrackerWrite(sourceId,()=>OBR.scene.items.updateItems([sourceId,targetId],items=>{
    const source=items.find(t=>t.id===sourceId),target=items.find(t=>t.id===targetId);
    if(!source||!target||source===target||!canUseToken(source))throw new Error('Character is unavailable.');
    if(playerRole!=='GM'&&target.visible===false)throw new Error('Target is unavailable.');
    const sourceData=getTrackerData(source),targetData=getTrackerData(target);
    result=transferEntry(sourceData,targetData,type,entryId,quantity);names=[getCharacterName(source),getCharacterName(target)];
    source.metadata[META_KEY]=sanitizeTrackerData(sourceData);target.metadata[META_KEY]=sanitizeTrackerData(targetData);
  }));
  await syncState();await Promise.all([sourceId,targetId].map(ensureOverlayForToken));scheduleRender();
  const summary=names[0]+' gives '+result.name+(result.quantity>1?' ×'+result.quantity:'')+' to '+names[1];
  try{await pushDebugEntry('Item transfer',summary,'info');}catch(error){console.warn('[Odyssey] Transfer was saved; public log failed',error);}
  return {summary};
}

// ---- Grenades -------------------------------------------------------------
const GRENADE_BLAST_KEY = "com.codex.body-hp/grenade-blast";
// A blast area left on the map after a throw (shared, visible to everyone) until the GM removes it.
const GRENADE_ZONE_KEY = "com.codex.body-hp/grenade-zone";
const GRENADE_ZONE_CHANNEL = "com.codex.body-hp/grenade-zone";
const ZONE_STYLES = { frag: { color: "#ff5a3d", fill: 0.22, label: "Blast" }, emp: { color: "#3ea6ff", fill: 0.22, label: "EMP" }, effect: { color: "#9ca3af", fill: 0.38, label: "Effect" }, smoke: { color: "#9ca3af", fill: 0.18, label: "Smoke cloud" }, gas: { color: "#84cc16", fill: 0.18, label: "Gas cloud" } };
// Anything that arrives over the channel is untrusted: clamp every value.
function sanitizeZone(raw) {
  const x = Number(raw?.center?.x), y = Number(raw?.center?.y), radiusMeters = Number(raw?.radiusMeters);
  if (!Number.isFinite(x) || !Number.isFinite(y) || !Number.isFinite(radiusMeters) || radiusMeters <= 0) return null;
  const id = String(raw.id || "").slice(0, 80);
  if (id.length < 8) return null;
  return { id, center: { x, y }, radiusMeters: Math.min(200, radiusMeters), name: String(raw.name || "Blast area").slice(0, 80), kind: Object.hasOwn(ZONE_STYLES, raw.kind) ? raw.kind : "frag" };
}
async function createGrenadeZoneShape(zone) {
  if ((await OBR.scene.items.getItems()).some((i) => i.id === zone.id)) return;
  const [dpi, scale] = await Promise.all([OBR.scene.grid.getDpi(), OBR.scene.grid.getScale()]), perCell = distanceMeters(1, scale);
  if (!perCell) throw new Error("Set scene ruler units to metres or feet to draw the blast area.");
  const radius = (zone.radiusMeters / perCell) * dpi, style = ZONE_STYLES[zone.kind];
  const shape = buildShape().id(zone.id).name(zone.name).shapeType("CIRCLE").width(radius * 2).height(radius * 2).position(zone.center)
    .fillColor(style.color).fillOpacity(style.fill).strokeColor(style.color).strokeOpacity(0.95).strokeWidth(3).strokeDash([14, 8])
    .layer("DRAWING").locked(true).disableHit(true).metadata({ [GRENADE_ZONE_KEY]: { kind: zone.kind, radiusMeters: zone.radiusMeters, radiusPx: radius, center: zone.center, origin: zone.center, name: zone.name } }).build();
  await OBR.scene.items.addItems([shape]);
  scheduleCloudSync();
}
// Players may not be allowed to draw: then the GM's client draws it from a broadcast.
async function leaveGrenadeZone({ center, radiusMeters, item, actorName }) {
  const zone = { id: crypto.randomUUID(), center: { x: center.x, y: center.y }, radiusMeters, name: `${item.name} · ${actorName}`.slice(0, 80), kind: item.cloud ? item.cloud : item.empStrength > 0 ? "emp" : item.blastDamage > 0 ? "frag" : "effect" };
  try {
    if (playerRole !== "GM" && typeof OBR.player.hasPermission === "function" && !(await OBR.player.hasPermission("DRAWING_CREATE"))) throw new Error("No permission to draw.");
    await createGrenadeZoneShape(zone);
  } catch (error) {
    if (playerRole === "GM") throw error;
    await OBR.broadcast.sendMessage(GRENADE_ZONE_CHANNEL, { zone }, { destination: "ALL" });
  }
}
const grenadeZoneItems = async () => (await OBR.scene.items.getItems()).filter((i) => i.metadata?.[GRENADE_ZONE_KEY]);
// GM: list the areas left on the map, remove one or all.
async function showGrenadeZones() {
  const dialog = document.createElement("dialog");
  dialog.className = "od-dialog od-zones-dialog";
  document.body.append(dialog);
  const draw = async () => {
    const zones = await grenadeZoneItems();
    dialog.innerHTML = `<form method="dialog"><h2>Grenade zones</h2>${zones.length ? zones.map((z) => { const m = z.metadata[GRENADE_ZONE_KEY], style = ZONE_STYLES[m.kind] || ZONE_STYLES.frag; return `<div class="od-zone-row"><span class="od-zone-swatch" style="background:${style.color}"></span><span><b>${escapeHtml(z.name || m.name || "Blast area")}</b><br><span class="cp-muted">${escapeHtml(style.label)} · radius ${Math.round(m.radiusMeters * 10) / 10} m</span></span><button type="button" data-zone-remove="${escapeHtml(z.id)}">Remove</button></div>`; }).join("") : '<p class="cp-muted">No grenade areas on the map.</p>'}<div class="cp-row">${zones.length ? '<button type="button" data-zone-remove-all>Remove all</button>' : ""}<button type="submit">Close</button></div></form>`;
  };
  dialog.addEventListener("click", (event) => {
    const one = event.target.closest("[data-zone-remove]"), all = event.target.closest("[data-zone-remove-all]");
    if (!one && !all) return;
    void (async () => {
      const ids = one ? [one.dataset.zoneRemove] : (await grenadeZoneItems()).map((i) => i.id);
      if (ids.length) await OBR.scene.items.deleteItems(ids);
      await draw(); refreshZonesButton();
    })().catch((error) => setStatus(error?.message ?? "Could not remove the area.", "error"));
  });
  dialog.addEventListener("close", () => dialog.remove());
  await draw();
  dialog.showModal();
}
function refreshZonesButton() {
  if (!ui.zonesBtn || playerRole !== "GM") return;
  const n = sceneItems.filter((i) => i.metadata?.[GRENADE_ZONE_KEY]).length, label = `Grenade zones (${n})`;
  ui.zonesBtn.title = label; ui.zonesBtn.setAttribute("aria-label", label); ui.zonesBtn.dataset.count = String(n);
}
async function sceneMeasure() {
  const scale = await OBR.scene.grid.getScale();
  return async (from, to) => distanceMeters(await OBR.scene.grid.getDistance(from, to), scale);
}
const tokenCenter = async (token) => (await OBR.scene.items.getItemBounds([token.id])).center;
let grenadeBlast = null; // { id, radiusMeters } while a blast circle is on the map
let blastWanted, blastRunner = null; // undefined = nothing pending, null = remove, {center, radiusMeters} = show there
// Every circle change goes through one runner and only the latest request counts, so rapid pointer
// moves can never create a second shape while the first is still being added.
function requestGrenadeBlast(wanted) {
  blastWanted = wanted;
  blastRunner ??= (async () => {
    try {
      while (blastWanted !== undefined) { const next = blastWanted; blastWanted = undefined; await applyGrenadeBlastRequest(next); }
    } finally { blastRunner = null; }
  })();
  return blastRunner;
}
async function removeGrenadeBlastShapes() {
  grenadeBlast = null;
  try {
    const ids = (await OBR.scene.local.getItems()).filter((i) => i.metadata?.[GRENADE_BLAST_KEY]).map((i) => i.id);
    if (ids.length) await OBR.scene.local.deleteItems(ids);
  } catch (error) { console.warn("[Odyssey] Could not clear blast preview", error); }
}
async function applyGrenadeBlastRequest(wanted) {
  if (!wanted) { await removeGrenadeBlastShapes(); return; }
  const { center, radiusMeters } = wanted;
  try {
    if (grenadeBlast && grenadeBlast.radiusMeters === radiusMeters) {
      const id = grenadeBlast.id;
      await OBR.scene.local.updateItems([id], (items) => { for (const item of items) item.position = { x: center.x, y: center.y }; });
      return;
    }
    await removeGrenadeBlastShapes();
    const [dpi, scale] = await Promise.all([OBR.scene.grid.getDpi(), OBR.scene.grid.getScale()]), perCell = distanceMeters(1, scale);
    if (!perCell) return;
    const radius = (radiusMeters / perCell) * dpi;
    const shape = buildShape().shapeType("CIRCLE").width(radius * 2).height(radius * 2).position({ x: center.x, y: center.y })
      .fillColor("#ff5a3d").fillOpacity(0.22).strokeColor("#ff5a3d").strokeOpacity(0.9).strokeWidth(3)
      .layer("DRAWING").locked(true).disableHit(true).metadata({ [GRENADE_BLAST_KEY]: true }).build();
    await OBR.scene.local.addItems([shape]);
    grenadeBlast = { id: shape.id, radiusMeters };
  } catch (error) { console.warn("[Odyssey] Could not draw blast preview", error); }
}
const showGrenadeBlast = (center, radiusMeters) => requestGrenadeBlast(center ? { center, radiusMeters } : null);
const clearGrenadeBlast = () => requestGrenadeBlast(null);
// Resolves with a map point, or null when cancelled (Esc, tool change).
async function pickGrenadePoint(sourceId, radiusMeters = 0) {
  const source = getCharacterById(sourceId);
  if (!source || !canUseToken(source)) throw new Error("Character is unavailable.");
  if (targetPickState.active) await stopTargetPick();
  targetPickState.previousToolId = await OBR.tool.getActiveTool();
  targetPickState.previousModeId = await OBR.tool.getActiveToolMode();
  targetPickState.attackerTokenId = source.id;
  targetPickState.active = true;
  measuredTargetDistance = null;
  await ensureTargetPickerTool();
  targetPickState.blastRadius = radiusMeters;
  const picked = new Promise((resolve) => { targetPickState.pointResolve = resolve; });
  await OBR.tool.activateTool(TARGET_PICK_TOOL_ID);
  await OBR.tool.activateMode(TARGET_PICK_TOOL_ID, TARGET_PICK_MODE_ID);
  scheduleRender();
  setStatus("Click the map where the grenade should land. Esc cancels.", "info");
  return picked;
}
const checkStagesText = (check) => check.stages.map((stage) => stage.kind === "attribute"
  ? `${stage.name}: ${stage.result.roll} vs ${stage.result.finalAttribute} (${stage.result.result})`
  : `${stage.name}: ${stage.result.totalPrimary} vs ${stage.result.totalSecondary}${stage.result.note ? " [" + stage.result.note + "]" : ""} (${stage.result.result})`).join(" → ");

// Rolls the throw and works out who is hit for every possible detonation point.
// Nothing is written and no grenade is spent until commitGrenadeThrow.
async function prepareGrenadeThrow(sourceId, itemId, aim, attribute = "") {
  const source = getCharacterById(sourceId);
  if (!source || !canUseToken(source)) throw new Error("Character is unavailable.");
  const odyssey = getOdysseyData(source), item = getTrackerData(source).odyssey.inventory.items.find((i) => i.id === itemId);
  if (!item || item.subtype !== "grenade" || item.quantity < 1) throw new Error("No grenade available.");
  if (odyssey.pilotMissing) throw new Error("Vehicle driver is unavailable.");
  if (!(item.blastRadius > 0)) throw new Error("This grenade has no blast radius. Set it in the item editor.");
  const measure = await sceneMeasure(), origin = await tokenCenter(source), distance = await measure(origin, aim);
  if (distance == null) throw new Error("Set scene ruler units to metres or feet to measure the throw.");
  // A wall between the thrower and the spot makes the throw impossible (the GM may overrule); nothing is rolled or spent first.
  const sceneAll = await OBR.scene.items.getItems(), walls = wallSegments(sceneAll);
  let throughWall = false;
  if (lineBlocked(origin, aim, walls)) {
    if (playerRole !== "GM") throw new Error("A wall blocks the throw: a grenade cannot be thrown through a wall.");
    const proceed = await formDialog("Wall in the way", [], { message: "A wall blocks the throw between the thrower and the target spot. Throw anyway?", submitLabel: "Throw anyway" });
    if (!proceed) return null;
    throughWall = true;
  }
  const check = resolveThrowCheck({ odyssey, item, attribute, distance, attributes: ATTRIBUTES, rollCharacter: rollCharacterCheck, rollThrow: rollThrowCheck });
  const resolution = throwResolution(check);
  const [dpi, scale] = await Promise.all([OBR.scene.grid.getDpi(), OBR.scene.grid.getScale()]), pxPerMeter = dpi / distanceMeters(1, scale);
  const offset = scatterOffset(Math.random(), Math.random());
  const points = { aimed: aim, thrower: origin, scatter: { x: aim.x + offset.dx * pxPerMeter, y: aim.y + offset.dy * pxPerMeter } };
  const tokens = sceneAll.filter(isCharacterToken);
  const centers = new Map(await Promise.all(tokens.map(async (token) => [token.id, await tokenCenter(token)])));
  const options = {};
  for (const key of new Set([resolution.landing, "aimed", "thrower"])) {
    const hits = await blastTargets(points[key], tokens, item.blastRadius, async (point, token) => measure(point, centers.get(token.id)));
    // A blocking wall between the blast centre and a token's centre shields it (straight line, the blast does not bend around corners).
    options[key] = { center: points[key], entries: hits.map(({ token, meters }) => ({ id: token.id, name: token.visible === false && playerRole !== "GM" ? "Hidden character" : getCharacterName(token), meters: Math.round(meters * 10) / 10, factor: blastFactor(meters, item.blastRadius), covered: lineBlocked(points[key], centers.get(token.id), walls) })) };
  }
  return { sourceId, itemId, itemName: item.name, radius: item.blastRadius, distance: Math.round(distance * 10) / 10, proposed: resolution.landing, crit: resolution.crit,
    rolled: check.mode !== "none", success: check.success, rolls: checkStagesText(check), stages: structuredClone(check.stages), scatterMeters: Math.round(offset.meters * 10) / 10, throughWall, options };
}

// Torso damage (special/equipment aware, like a normal hit) and the item's effect.
// Returns everything the public log needs for this target.
function applyGrenadeBlast(data, item, factor, damageBoost = 1) {
  const info = { factor, damageBoost, damage: null, effect: null };
  if (item.blastDamage > 0) {
    const part = data.body?.Torso;
    if (!part) info.damage = { missing: true };
    else {
      const special = data.body[SPECIAL_PART_NAME], specialActive = hasConfiguredSpecial(data) && (Number(special?.max) || 0) > 0 && (Number(special?.current) || 0) > 0;
      const baseArmor = (Number(part.armor) || 0) + (specialActive ? Number(special.armor) || 0 : 0), armor = effectiveArmor(baseArmor, item.blastPenetration);
      const scaled = Math.floor(item.blastDamage * factor * damageBoost), damage = blastDamage(item, armor, factor * damageBoost), before = getNormalizedPartState(part);
      const specialBefore = specialActive ? Number(special.current) || 0 : null;
      const resolved = projectDamageWithSpecialProtection({ specialPart: special ?? null, targetPart: part, damage, targetPartName: "Torso" });
      const projected = resolved.projectedTargetState, equipmentCrit = projected.critApplied || 0;
      if (resolved.specialActive && special) {
        setCombinedPartHp(data, SPECIAL_PART_NAME, resolved.specialProjectedState.current);
        special.minor = resolved.specialProjectedState.minor; special.serious = resolved.specialProjectedState.serious;
      }
      if (equipmentCrit) { absorbEquipmentCritical(data, "Torso", equipmentCrit); projected.current = Math.max(0, before.current - equipmentCrit); }
      part.current = projected.current; part.minor = projected.minor; part.serious = projected.serious;
      info.damage = { baseArmor, armor, penetration: item.blastPenetration, base: item.blastDamage, scaled, diff: damage.damageDiff, label: damage.label, applied: resolved.damageAppliedLabel,
        before, after: getNormalizedPartState(part), specialBefore, specialAfter: specialActive ? Number(special.current) || 0 : null };
    }
  }
  if (item.empStrength > 0) { info.emp = applyEmp(data.odyssey, { strength: item.empStrength, factor, duration: item.effectDuration }); reconcileEquipment(data); } // armor durability lost to EMP changes the body part's combined HP
  const scaledBonuses = blastBonuses(item, factor);
  if (hasBlastEffect({ bonuses: scaledBonuses })) {
    data.odyssey.effects ??= [];
    if (data.odyssey.effects.length >= 100) info.effect = { skipped: "too many active effects" };
    else {
      data.odyssey.effects.push({ id: crypto.randomUUID(), name: item.name, bonuses: scaledBonuses, ...(item.effectDuration ? { duration: item.effectDuration } : {}) });
      info.effect = { bonuses: scaledBonuses, duration: item.effectDuration || "" };
    }
  }
  return info;
}
const bonusLine = (b) => [...Object.entries(b?.attributes || {}), ...Object.entries(b?.skills || {})].map(([k, v]) => `${k} ${v > 0 ? "+" : ""}${v}`).join(", ");
const woundState = (s) => `CD ${s.current}/${s.max} · minor ${s.minor} · serious ${s.serious}`;
// One-line summary of what happened to a single target.
function grenadeTargetSummary(hit, info) {
  const parts = [];
  if (info.damage?.missing) parts.push("no Torso");
  else if (info.damage) parts.push(`Torso ${info.damage.label.replace(/\.$/, "")}`);
  if (info.effect?.bonuses) parts.push(`effect ${bonusLine(info.effect.bonuses)}${info.effect.duration ? " · " + info.effect.duration : ""}`);
  else if (info.effect?.skipped) parts.push(info.effect.skipped);
  if (info.emp) parts.push(info.emp.length ? `EMP: ${info.emp.map((r) => `${r.name} ${r.outcome === "burned" ? "burned out" : r.outcome}`).join(", ")}` : "EMP: no electronic modules");
  return `${hit.name} (${hit.meters} m · ${Math.round(info.factor * 100)}%): ${parts.join("; ") || "no effect"}`;
}
// The complete record of a throw for the public combat log.
function formatGrenadeDebug({ actorName, item, prep, key, overridden, hits, walls }) {
  const where = { aimed: "on the aimed spot", scatter: "missed, scattered " + prep.scatterMeters + " m from the aim point", thrower: "dropped at the thrower's feet", dud: "dud, no explosion" };
  const stages = prep.stages.map((stage) => stage.kind === "attribute"
    ? [`Characteristic ${stage.name}`, `d20 ${stage.result.roll} vs ${stage.result.finalAttribute} → ${stage.result.result}`]
    : [stage.kind === "skill" ? `Skill ${stage.name}` : "Throw, skill level 0", `d100 ${stage.result.rollPrimary} + ${stage.result.baseSkill * 10} = ${stage.result.totalPrimary} vs difficulty ${stage.result.totalSecondary} (${stage.result.note}) → ${stage.result.result}`]);
  const throwTable = formatTextTable(["Throw", "Value"], [
    ["Thrower", actorName], ["Grenade", item.name], ["Distance to aim", `${prep.distance} m`],
    ...(stages.length ? stages : [["Check", "none (no use skill): lands on target"]]),
    ["Rolled result", where[prep.proposed] + (prep.crit === "success" ? " · critical success: damage x2" : prep.crit === "failure" ? " · critical failure" : "")],
    ...(overridden ? [["GM override", where[key]]] : []),
    ...(prep.throughWall ? [["Wall", "GM threw through a wall"]] : []),
  ]);
  const blastRows = [["Blast radius", `${item.blastRadius} m (100% to ${Math.round(item.blastRadius / 3 * 10) / 10} m, 50% to ${Math.round(item.blastRadius * 2 / 3 * 10) / 10} m, 25% to ${item.blastRadius} m)`],
    ["Damage / penetration", item.blastDamage > 0 ? `${item.blastDamage} / ${item.blastPenetration}` : "none"],
    ...(item.empStrength > 0 ? [["EMP strength", `${item.empStrength} (x ring share, modules roll d100 + protection + shielding against d100 + pulse)`]] : [])];
  const effectBonuses = bonusLine(blastBonuses(item, 1));
  if (effectBonuses) blastRows.push(["Effect", effectBonuses + (item.effectDuration ? ` · ${item.effectDuration}` : "")]);
  const names = (list) => list.map((e) => `${e.name} (${e.meters} m)`).join(", ");
  if (walls.blocked.length) blastRows.push(["Behind a wall, not hit", names(walls.blocked)]);
  if (walls.forced.length) blastRows.push(["GM included despite a wall", names(walls.forced)]);
  if (walls.removed.length) blastRows.push(["GM excluded", names(walls.removed)]);
  const blastTable = formatTextTable(["Blast", "Value"], blastRows);
  const targetRows = hits.flatMap(({ hit, info }) => {
    const d = info.damage;
    return [[hit.name, `${hit.meters} m`, `${Math.round(info.factor * 100)}%`,
      d?.missing ? "no Torso" : d ? `armor ${d.baseArmor} - AP ${d.penetration} = ${d.armor}; damage ${d.base} x ${Math.round(info.factor * 100)}%${info.damageBoost > 1 ? ` x${info.damageBoost} (critical success)` : ""} = ${d.scaled}; margin ${d.diff}` : "no damage",
      d?.missing ? "-" : d ? `${d.label} Applied: ${d.applied}` : "-",
      d?.missing ? "-" : d ? `${woundState(d.before)} -> ${woundState(d.after)}${d.specialBefore != null ? `; special CD ${d.specialBefore} -> ${d.specialAfter}` : ""}` : "-",
      info.effect?.bonuses ? `${bonusLine(info.effect.bonuses)}${info.effect.duration ? " · " + info.effect.duration : ""}` : info.effect?.skipped || "-"]];
  });
  const targets = hits.length ? formatTextTable(["Target", "Distance", "Share", "Calculation", "Damage", "Torso", "Effect"], targetRows) : "Nobody is in the blast.";
  let empTable = "";
  if (item.empStrength > 0 && hits.length) {
    const label = (r) => `${r.outcome === "burned" ? "burned out" : r.outcome}${r.critical === "success" ? " (critical resist)" : r.critical === "failure" ? " (critical failure)" : ""}${r.outcome !== "resisted" ? `; lost by ${r.margin}${r.crits ? ` = ${r.crits} crit${r.crits > 1 ? "s" : ""}` : ""}` : ""}${r.hpMax ? `; CD ${r.hpLeft}/${r.hpMax}${r.hpLost ? ` (-${r.hpLost})` : ""}` : ""}${r.before && r.before !== r.after ? ` (was ${r.before})` : r.before && r.outcome === "resisted" ? ` (already ${r.before})` : ""}`;
    const rows = hits.flatMap(({ hit, info }) => (info.emp || []).map((r) => [hit.name, r.name, `${r.protectionRoll} + ${r.protection} + ${r.shield} = ${r.protectionTotal}`, `${r.pulseRoll} + ${Math.round(item.empStrength * info.factor)} = ${r.pulseTotal}`, label(r)]));
    empTable = rows.length ? "\n\n" + formatTextTable(["Target", "Module", "Protection d100 + module + shielding", "Pulse d100 + strength x share", "Result"], rows) : "\n\nEMP: no electronic modules in the blast.";
  }
  return [`${actorName} throws ${item.name}: ${where[key]}.`, "", throwTable, "", blastTable, "", targets].join("\n") + empTable;
}

// Spends the grenade and applies the blast to every affected token in one write.
async function commitGrenadeThrow(prep, { option, hitIds } = {}) {
  const gm = playerRole === "GM", key = gm && option ? option : prep.proposed;
  const chosen = key === "dud" ? null : prep.options[key];
  if (key !== "dud" && !chosen) throw new Error("Unknown detonation point.");
  // Default: everyone in the radius who is not behind a wall. Only the GM can overrule that per target.
  const entries = chosen?.entries ?? [], picked = gm && Array.isArray(hitIds) ? new Set(hitIds) : null;
  const isHit = (e) => (picked ? picked.has(e.id) : !e.covered), affected = entries.filter(isHit);
  const walls = { blocked: entries.filter((e) => e.covered && !isHit(e)), forced: entries.filter((e) => e.covered && isHit(e)), removed: entries.filter((e) => !e.covered && !isHit(e)) };
  const ids = [...new Set([prep.sourceId, ...affected.map((a) => a.id)])];
  let hits = [], logItem = null, actorName = "";
  await queueTrackerWrite(prep.sourceId, () => OBR.scene.items.updateItems(ids, (items) => {
    const source = items.find((t) => t.id === prep.sourceId);
    if (!source || !canUseToken(source)) throw new Error("Character is unavailable.");
    const trackers = new Map(items.map((t) => [t.id, getTrackerData(t)])), sourceData = trackers.get(source.id);
    const item = sourceData.odyssey.inventory.items.find((i) => i.id === prep.itemId);
    if (!item || item.subtype !== "grenade" || item.quantity < 1) throw new Error("Grenade is no longer available.");
    hits = [];
    const stamp = new Date().toISOString();
    for (const entry of affected) {
      const token = items.find((t) => t.id === entry.id);
      if (!token) continue;
      const hit = entry, data = trackers.get(entry.id), info = applyGrenadeBlast(data, item, Number(entry.factor) || 1, prep.crit === "success" ? 2 : 1);
      hits.push({ hit, info });
      if (token.id !== source.id) { // targets keep a short record of what hit them, like after an attack
        data.lastRoll = { eventId: 0, actorName: getCharacterName(source), summary: `${item.name}: ${grenadeTargetSummary(hit, info)}`, outcome: "item-use", total: 0, targetPart: "Torso", timestamp: stamp, source: "owlbear-extension" };
        data.history = [data.lastRoll, ...(data.history || [])].slice(0, 12);
      }
    }
    item.quantity -= 1;
    logItem = structuredClone(item); actorName = getCharacterName(source);
    const where = key === "dud" ? "dud" : key === "scatter" ? "scattered" : key === "thrower" ? "dropped at the thrower" : "on target";
    sourceData.lastRoll = { eventId: 0, actorName, summary: `${item.name} · ${where}${prep.rolls ? " · " + prep.rolls : ""}${hits.length ? " → " + hits.map(({ hit, info }) => grenadeTargetSummary(hit, info)).join(" | ") : ""}`, outcome: "item-use", total: 0, targetPart: "", timestamp: stamp, source: "owlbear-extension" };
    sourceData.history = [sourceData.lastRoll, ...(sourceData.history || [])].slice(0, 12);
    for (const token of items) token.metadata[META_KEY] = sanitizeTrackerData(trackers.get(token.id));
  }));
  await syncState(); await Promise.all(ids.map(ensureOverlayForToken)); scheduleRender();
  const where = key === "dud" ? "a dud: nothing explodes" : key === "scatter" ? "the throw goes wide" : key === "thrower" ? "the grenade drops at the thrower's feet" : "on target";
  const crit = prep.crit === "success" ? " 🎯" : prep.crit === "failure" ? " 💀" : "";
  const summary = `${actorName} throws ${logItem.name}${crit}: ${where}. ${hits.length ? hits.map(({ hit, info }) => grenadeTargetSummary(hit, info)).join(" · ") : "Nobody is in the blast."}`;
  try { await pushDebugEntry(`${prep.crit === "success" ? "🎯" : prep.crit === "failure" ? "💀" : "💥"} ${actorName} throws ${logItem.name}`, formatGrenadeDebug({ actorName, item: logItem, prep, key, overridden: key !== prep.proposed, hits, walls }), hits.length ? "success" : "info"); }
  catch (error) { console.warn("[Odyssey] Throw was saved; public log failed", error); }
  await clearGrenadeBlast();
  if (chosen && (logItem.leaveZone !== false || logItem.cloud)) { try { await leaveGrenadeZone({ center: chosen.center, radiusMeters: prep.radius, item: logItem, actorName }); } catch (error) { console.warn("[Odyssey] Throw was saved; the blast area could not be drawn", error); } }
  return { summary };
}

// ---- Smoke and gas clouds --------------------------------------------------------------------
// A cloud is a blast area (zone) of kind smoke/gas. Two things follow from it:
//  * the GM's client keeps an effect on every character inside (and removes it when they leave or the zone is removed);
//    gas also rolls an Endurance check when a character walks in;
//  * every client draws a local overlay over the area: opaque for those without a thermal imager, see-through for
//    the GM and for players who control a character with an active imager.
const CLOUD_OVERLAY_KEY = "com.codex.body-hp/cloud-overlay";
// Dark like the fog of war. Players without a thermal imager get it fully opaque and ABOVE the fog layer, so it also hides what
// their own vision would reveal inside the cloud; the GM and imager owners get a faint tint of the cloud colour instead.
const CLOUD_OVERLAY_COLORS = { smoke: { dark: "#0b0d13", tint: "#9ca3af" }, gas: { dark: "#0d170b", tint: "#84cc16" } };
function cloudZones(items) {
  return items.filter((i) => i.metadata?.[GRENADE_ZONE_KEY] && isCloudKind(i.metadata[GRENADE_ZONE_KEY].kind)).map((item) => {
    const m = item.metadata[GRENADE_ZONE_KEY], origin = m.origin || m.center || item.position, c = m.center || item.position;
    // The area may have been dragged: follow it.
    return { id: item.id, kind: m.kind, radiusPx: Number(m.radiusPx) || 0, center: { x: c.x + item.position.x - origin.x, y: c.y + item.position.y - origin.y }, name: item.name };
  }).filter((z) => z.radiusPx > 0);
}
let cloudTimer = null, cloudRunning = false, cloudAgain = false;
function scheduleCloudSync() {
  if (cloudTimer) clearTimeout(cloudTimer);
  cloudTimer = setTimeout(() => { cloudTimer = null; void runCloudSync(); }, 250);
}
async function runCloudSync() {
  if (cloudRunning) { cloudAgain = true; return; }
  cloudRunning = true;
  try {
    do { cloudAgain = false; await requestCloudOverlays(); await reconcileCloudEffectsOnScene(); } while (cloudAgain);
  } catch (error) { console.warn("[Odyssey] Cloud sync failed", error); } finally { cloudRunning = false; }
}
let cloudOverlayWanted = false, cloudOverlayRunner = null;
function requestCloudOverlays() {
  cloudOverlayWanted = true;
  cloudOverlayRunner ??= (async () => {
    try { while (cloudOverlayWanted) { cloudOverlayWanted = false; await applyCloudOverlays(); } } finally { cloudOverlayRunner = null; }
  })();
  return cloudOverlayRunner;
}
async function applyCloudOverlays() {
  const zones = cloudZones(sceneItems);
  const seeThrough = playerRole === "GM" || characterListCache.some((t) => canUseToken(t) && thermalActive(getTrackerData(t).odyssey));
  const signature = (z) => JSON.stringify([z.kind, Math.round(z.radiusPx), Math.round(z.center.x), Math.round(z.center.y), seeThrough]);
  const existing = (await OBR.scene.local.getItems()).filter((i) => i.metadata?.[CLOUD_OVERLAY_KEY]);
  const keep = new Set(), remove = [];
  for (const item of existing) {
    const info = item.metadata[CLOUD_OVERLAY_KEY], zone = zones.find((z) => z.id === info.zone);
    if (zone && !keep.has(zone.id) && info.sig === signature(zone)) keep.add(zone.id); else remove.push(item.id);
  }
  if (remove.length) await OBR.scene.local.deleteItems(remove);
  const add = zones.filter((z) => !keep.has(z.id)).map((z) => {
    const colors = CLOUD_OVERLAY_COLORS[z.kind] || CLOUD_OVERLAY_COLORS.smoke, color = seeThrough ? colors.tint : colors.dark;
    return buildShape().shapeType("CIRCLE").width(z.radiusPx * 2).height(z.radiusPx * 2).position(z.center).fillColor(color).fillOpacity(seeThrough ? 0.16 : 1)
      .strokeColor(color).strokeOpacity(seeThrough ? 0.5 : 1).strokeWidth(2).layer("POINTER").zIndex(100000).locked(true).disableHit(true)
      .metadata({ [CLOUD_OVERLAY_KEY]: { zone: z.id, sig: signature(z) } }).build();
  });
  if (add.length) await OBR.scene.local.addItems(add);
}
// Smoke & Spectre's per-token "Blind" setting ("Temporarily disables this token's sight while preserving all other vision settings").
// Inside a cloud without a working thermal imager the token is made blind; we remember that WE did it, so a token the GM blinded by
// hand is never un-blinded, and everything is put back when the character leaves or the area is removed.
const SS_BLIND_KEY = "com.battle-system.smoke/visionBlind", SS_HAS_VISION_KEY = "com.battle-system.smoke/hasVision", CLOUD_BLIND_MARK = "com.codex.body-hp/cloud-blind";
async function syncCloudBlindness(token, shouldBlind) {
  const meta = token.metadata || {}, mark = meta[CLOUD_BLIND_MARK], blind = meta[SS_BLIND_KEY] === true;
  if (shouldBlind && meta[SS_HAS_VISION_KEY] === true) {
    if (blind && !mark) return;   // already blind by the GM's own choice
    if (blind && mark) return;    // already done
    await queueTrackerWrite(token.id, () => OBR.scene.items.updateItems([token.id], (items) => {
      for (const item of items) { if (item.metadata[SS_BLIND_KEY] !== true) item.metadata[CLOUD_BLIND_MARK] = { was: false }; item.metadata[SS_BLIND_KEY] = true; }
    }));
  } else if (!shouldBlind && mark) {
    await queueTrackerWrite(token.id, () => OBR.scene.items.updateItems([token.id], (items) => {
      for (const item of items) { if (item.metadata[SS_BLIND_KEY] === true) item.metadata[SS_BLIND_KEY] = item.metadata[CLOUD_BLIND_MARK]?.was === true; delete item.metadata[CLOUD_BLIND_MARK]; }
    }));
  }
}
// GM only: effects follow the character in and out of the clouds.
async function reconcileCloudEffectsOnScene() {
  if (playerRole !== "GM") return;
  const zones = cloudZones(sceneItems);
  const tokens = characterListCache.filter((t) => !getTrackerData(t).odyssey.vehicle?.enabled);
  if (!zones.length && !tokens.some((t) => (getTrackerData(t).odyssey.effects || []).some((e) => isCloudEffectId(e.id)) || t.metadata?.[CLOUD_BLIND_MARK])) return;
  for (const token of tokens) {
    const data = getTrackerData(token), center = zones.length ? await tokenCenter(token) : { x: 0, y: 0 };
    const desired = zones.length ? desiredCloudEffects(center, data.odyssey, zones) : [];
    await syncCloudBlindness(token, blindFromClouds(desired));
    const plan = reconcileCloudEffects(data.odyssey.effects || [], desired);
    if (!plan.changed) continue;
    // Gas: an Endurance check when walking in, made with the cloud's penalties already applied. Rolled once, outside the updater.
    const checks = plan.entered.filter((e) => CLOUDS[e.kind].check && !e.sealed).map((entered) => { // a gas-proof suit: no check
      const preview = structuredClone(data); preview.odyssey.effects = plan.effects;
      const endurance = effectiveOdyssey(preview.odyssey).attributes.Endurance ?? 0;
      return { entered, endurance, result: rollCharacterCheck(endurance, 0) };
    });
    const name = getCharacterName(token);
    await updateTrackerData(token.id, (current) => {
      const next = structuredClone(current);
      next.odyssey.effects = reconcileCloudEffects(next.odyssey.effects || [], desired).effects.slice(0, 100);
      for (const { entered, endurance, result } of checks) {
        next.lastRoll = { eventId: 0, actorName: name, summary: `${entered.name}: Endurance ${result.roll} vs ${endurance} (${result.result})`, outcome: "roll-char", total: result.roll, targetPart: "", timestamp: new Date().toISOString(), source: "owlbear-extension" };
        next.history = [next.lastRoll, ...(next.history ?? [])].slice(0, 12);
      }
      return next;
    });
    for (const { entered, endurance, result } of checks) {
      try { await pushDebugEntry(`${getResolvedCheckResultIcon(result.result)} ${name} enters the ${entered.name.toLowerCase()}`, formatRollCharDebug({ tokenName: name, attributeLabel: `Endurance in the ${entered.name.toLowerCase()} (${endurance} with the cloud's penalties)`, result }), isResolvedCheckResultSuccess(result.result) ? "success" : "error"); }
      catch (error) { console.warn("[Odyssey] Cloud check was saved; public log failed", error); }
    }
  }
}

// ---- Movement ---------------------------------------------------------------------------------
// The GM's client watches where tokens are dropped. Each move is measured with the scene grid (same rules as the ruler), added to
// what the character spent this turn, and checked against the walls: a move through a blocking wall is put back. Going over the
// budget is allowed (a warning, the GM can send the token back). The budget is renewed when the token becomes the active one in the
// initiative tracker, or by the GM ("New turn" / "Restore").
const INITIATIVE_META_KEY = "com.codex.odyssey-initiative/metadata";
const MOVE_OVERLAY_KEY = "com.codex.body-hp/move-overlay";
let gmFreeMove = false; // GM only: the GM's own moves are not counted or blocked
const movementBaseline = new Map(), lastActiveTurn = new Map();
let movementTimer = null, movementRunning = false, movementAgain = false;
function scheduleMovementSync() {
  if (movementTimer) clearTimeout(movementTimer);
  movementTimer = setTimeout(() => { movementTimer = null; void runMovementSync(); }, 150);
}
async function runMovementSync() {
  if (movementRunning) { movementAgain = true; return; }
  movementRunning = true;
  try { do { movementAgain = false; await processMovement(); await requestMovementOverlays(); } while (movementAgain); }
  catch (error) { console.warn("[Odyssey] Movement sync failed", error); } finally { movementRunning = false; }
}
const movementTokens = () => characterListCache.filter((t) => getTrackerData(t).enabled && !getTrackerData(t).odyssey.vehicle?.enabled);
async function processMovement() {
  if (playerRole !== "GM") return;
  const tokens = movementTokens();
  if (!tokens.length) return;
  const measure = await sceneMeasure(), walls = wallSegments(sceneItems);
  for (const token of tokens) {
    const data = getTrackerData(token), name = getCharacterName(token);
    let movement = data.odyssey.movement, changed = false, note = null;
    // A new turn in the initiative tracker renews the budget.
    const active = token.metadata?.[INITIATIVE_META_KEY]?.active === true, wasActive = lastActiveTurn.get(token.id);
    lastActiveTurn.set(token.id, active);
    if (active && wasActive === false) { movement = resetMovement(movement); changed = true; }
    const pos = { x: token.position.x, y: token.position.y }, last = movement.last ?? movementBaseline.get(token.id);
    if (!last) movementBaseline.set(token.id, pos); // first sight: remember where it stands, nothing is written
    else if (Math.hypot(pos.x - last.x, pos.y - last.y) > MOVE_JITTER_PX) {
      if (gmFreeMove && token.lastModifiedUserId === playerId) { movement = { ...movement, last: pos }; changed = true; }
      else {
        const center = await tokenCenter(token), from = { x: center.x - (pos.x - last.x), y: center.y - (pos.y - last.y) };
        if (lineBlocked(from, center, walls)) {
          // Walls are hard: the token goes back where it was.
          await queueTrackerWrite(token.id, () => OBR.scene.items.updateItems([token.id], (items) => { for (const item of items) item.position = { x: last.x, y: last.y }; }));
          note = [`🧱 ${name}'s move was blocked by a wall and put back`, `${name} tried to move through a wall; the token was returned to its previous position.${playerRole === "GM" ? ` ${describeBlockingWall(from, center)}` : ""}`, "info"];
        } else {
          const meters = await measure(last, pos);
          if (meters != null) {
            const budget = movementBudget(getOdysseyData(token)), before = movement.spent;
            movement = recordMove(movement, { from: last, to: pos, meters: round1(meters) }); changed = true;
            if (crossedLimit(budget, before, movement.spent)) note = [`🏃 ${name} is over the movement limit`, `${name} has moved ${movement.spent} m of ${round1(budget)} m this turn (over by ${round1(movement.spent - budget)} m). The GM can send the token back or restore movement.`, "error"];
          }
        }
      }
    }
    if (changed) await updateTrackerData(token.id, (current) => { const next = structuredClone(current); next.odyssey.movement = movement; return next; });
    if (note) { setStatus(note[1], note[2] === "error" ? "error" : "info"); try { await pushDebugEntry(note[0], note[1], note[2]); } catch (error) { console.warn("[Odyssey] Movement note was saved; public log failed", error); } }
  }
}
// Which scene item stopped a move, with its type and Smoke & Spectre data: lets the GM see why a door counts as closed.
function describeBlockingWall(from, to) {
  const item = sceneItems.find((candidate) => { const segments = wallSegments([candidate]); return segments.length && lineBlocked(from, to, segments); });
  if (!item) return "";
  const smoke = Object.entries(item.metadata ?? {}).filter(([key]) => key.startsWith("com.battle-system.smoke/")).map(([key, value]) => `${key.split("/")[1]}=${JSON.stringify(value)}`).join(", ");
  return `Stopped by ${item.type} on layer ${item.layer} (${item.id.slice(0, 8)})${item.type === "WALL" ? `, blocking=${item.blocking}` : ""}${smoke ? `: ${smoke}` : ""}.`;
}
// Take the last step back (the owner or the GM): the token returns and the metres are given back.
async function undoMovement(tokenId) {
  const token = getCharacterById(tokenId);
  if (!token || !canUseToken(token)) throw new Error("You cannot move this character.");
  const undone = undoMove(getTrackerData(token).odyssey.movement);
  if (!undone) throw new Error("There is no step to undo.");
  await queueTrackerWrite(tokenId, () => OBR.scene.items.updateItems([tokenId], (items) => {
    for (const item of items) {
      const data = getTrackerData(item); data.odyssey.movement = undone.movement;
      item.position = { x: undone.move.from.x, y: undone.move.from.y };
      item.metadata[META_KEY] = sanitizeTrackerData(data);
    }
  }));
  await syncState(); scheduleRender(); scheduleMovementSync();
  setStatus(`${getCharacterName(token)} stepped back ${undone.move.meters} m.`, "info");
}
// GM: give movement back (all of it, or set what was spent), or start a new turn for everyone.
async function gmChangeMovement(tokenId, change) {
  if (playerRole !== "GM") throw new Error("Only the GM can change movement.");
  const ids = tokenId ? [tokenId] : movementTokens().map((t) => t.id);
  for (const id of ids) await updateTrackerData(id, (current) => { const next = structuredClone(current); next.odyssey.movement = change(next.odyssey.movement); return next; });
  await syncState(); scheduleRender(); scheduleMovementSync();
}
const restoreMovement = (tokenId) => gmChangeMovement(tokenId, resetMovement);
const setMovementSpent = (tokenId, value) => gmChangeMovement(tokenId, (m) => setSpent(m, value));
const MOVEMENT_HELP = "Movement per turn: 10 m plus 1 m for every point of Agility above 10 (plus movement bonuses). Tracked from where the token was last dropped. Walls stop a move; going over the limit only warns. Undo returns the last step; the GM can restore movement, set the spent value, or make their own moves free.";
const movementShown = (token) => canUseToken(token) && !getTrackerData(token).odyssey.vehicle?.enabled;
// Compact chip for the summary strip (next to Body CD / owner).
function renderMovementChip(token) {
  if (!movementShown(token)) return "";
  const movement = getTrackerData(token).odyssey.movement, budget = round1(movementBudget(getOdysseyData(token))), left = remainingMovement(budget, movement), over = left < 0;
  const pct = budget > 0 ? Math.min(100, Math.round((movement.spent / budget) * 100)) : 100;
  return `<div class="stat-chip od-move-chip${over ? " over" : ""}" data-movement title="${over ? `over by ${round1(-left)} m` : `${left} m left`}">
    <span class="chip-label">Move</span><span class="chip-value" data-movement-text>${movement.spent} / ${budget} m</span>
    <span class="od-move-bar" role="progressbar" aria-valuemin="0" aria-valuemax="${budget}" aria-valuenow="${movement.spent}"><span style="width:${pct}%"></span></span>
    ${descriptionButton("Movement", MOVEMENT_HELP)}
  </div>`;
}
// Undo (owner/GM) and the GM's correction tools, one compact row under the strip.
function renderMovementTools(token) {
  if (!movementShown(token)) return "";
  const movement = getTrackerData(token).odyssey.movement, gm = playerRole === "GM";
  if (!gm && !movement.moves.length) return "";
  return `<div class="cp-row od-move-tools">
    ${movement.moves.length ? '<button type="button" data-od-action="move-undo">Undo last move</button>' : ""}
    ${gm ? `<button type="button" data-od-action="move-restore">Restore movement</button>
      <label class="cp-muted od-move-spent">Spent <input type="number" min="0" max="9999" step="0.5" value="${movement.spent}" data-move-spent aria-label="Movement spent"></label>
      <label class="cp-muted"><input type="checkbox" data-move-free ${gmFreeMove ? "checked" : ""}> My moves are free</label>` : ""}
  </div>`;
}
// Remaining range ring and a label for the selected characters (the viewer's own; the GM sees all). Local to each client.
let movementOverlayWanted = false, movementOverlayRunner = null;
function requestMovementOverlays() {
  movementOverlayWanted = true;
  movementOverlayRunner ??= (async () => {
    try { while (movementOverlayWanted) { movementOverlayWanted = false; await applyMovementOverlays(); } } finally { movementOverlayRunner = null; }
  })();
  return movementOverlayRunner;
}
async function applyMovementOverlays() {
  const wanted = [];
  const tokens = characterListCache.filter((t) => selectionIds.includes(t.id) && (playerRole === "GM" || canUseToken(t)) && getTrackerData(t).enabled && !getTrackerData(t).odyssey.vehicle?.enabled);
  if (tokens.length) {
    const [dpi, scale] = await Promise.all([OBR.scene.grid.getDpi(), OBR.scene.grid.getScale()]), perCell = distanceMeters(1, scale);
    for (const token of tokens) {
      const data = getTrackerData(token), budget = round1(movementBudget(getOdysseyData(token))), left = remainingMovement(budget, data.odyssey.movement);
      const bounds = await OBR.scene.items.getItemBounds([token.id]), radius = perCell ? (Math.max(0, left) / perCell) * dpi : 0;
      wanted.push({ id: token.id, center: bounds.center, top: bounds.min.y, radius, over: left < 0, text: `${data.odyssey.movement.spent} / ${budget} m`, left });
    }
  }
  const signature = (w) => JSON.stringify([Math.round(w.center.x), Math.round(w.center.y), Math.round(w.radius), w.text, w.over]);
  const existing = (await OBR.scene.local.getItems()).filter((i) => i.metadata?.[MOVE_OVERLAY_KEY]);
  const keep = new Set(), remove = [];
  for (const item of existing) {
    const info = item.metadata[MOVE_OVERLAY_KEY], w = wanted.find((x) => x.id === info.token);
    if (w && info.sig === signature(w) && !keep.has(`${w.id}:${info.part}`)) keep.add(`${w.id}:${info.part}`); else remove.push(item.id);
  }
  if (remove.length) await OBR.scene.local.deleteItems(remove);
  const add = [];
  for (const w of wanted) {
    const meta = (part) => ({ [MOVE_OVERLAY_KEY]: { token: w.id, part, sig: signature(w) } }), color = w.over ? "#ef4444" : "#4ade80";
    if (!keep.has(`${w.id}:ring`) && w.radius > 0) add.push(buildShape().shapeType("CIRCLE").width(w.radius * 2).height(w.radius * 2).position(w.center).fillColor(color).fillOpacity(0.06).strokeColor(color).strokeOpacity(0.55).strokeWidth(2).strokeDash([10, 8]).layer("DRAWING").locked(true).disableHit(true).metadata(meta("ring")).build());
    if (!keep.has(`${w.id}:label`)) add.push(buildLabel().plainText(w.text).position({ x: w.center.x, y: w.top - 8 }).backgroundColor(w.over ? "#7f1d1d" : "#14532d").backgroundOpacity(0.9).pointerDirection("DOWN").layer("TEXT").locked(true).disableHit(true).metadata(meta("label")).build());
  }
  if (add.length) await OBR.scene.local.addItems(add);
}

async function useCharacterItem(sourceId,itemId,targetId,partName,attribute='') {
  const effectId=crypto.randomUUID();let result,actorName;
  await queueTrackerWrite(sourceId,()=>OBR.scene.items.updateItems([...new Set([sourceId,targetId])],items=>{
    const source=items.find(t=>t.id===sourceId),target=items.find(t=>t.id===targetId);
    if(!source||!target||!canUseToken(source))throw new Error('Character is unavailable.');
    if(playerRole!=='GM'&&(target.visible===false||getTrackerData(target).body[partName]?.hidden))throw new Error('Target is unavailable.');
    if(getOdysseyData(source).pilotMissing)throw Error('Vehicle driver is unavailable.');
    const sourceData=getTrackerData(source),targetData=source===target?sourceData:getTrackerData(target);
    const item=sourceData.odyssey.inventory.items.find(i=>i.id===itemId);
    if(playerRole!=='GM'&&item?.subtype==='repairkit'){const gear=targetData.odyssey.inventory.items.find(i=>i.id===partName);if(gear?.equippedPart&&targetData.body[gear.equippedPart]?.hidden)throw new Error('Target is unavailable.');}
    result=applyCheckedItemUse({source:sourceData,target:targetData,itemId,selection:partName,attribute,effectId,actorOdyssey:getOdysseyData(source),rollCharacter:rollCharacterCheck,rollSkill:rollSkillCheck});
    actorName=getCharacterName(source);result.summary=itemUseSummary(result)+' → '+getCharacterName(target);
    if(result.mode!=='none'){
      const last=result.stages.at(-1)?.result;result.source.lastRoll={eventId:0,actorName,summary:result.summary,outcome:'item-use',total:last?.totalPrimary??last?.roll??0,targetPart:item?.subtype==='medkit'?partName:'',timestamp:new Date().toISOString(),source:'owlbear-extension'};
      result.source.history=[result.source.lastRoll,...(result.source.history||[])].slice(0,12);
    }
    source.metadata[META_KEY]=sanitizeTrackerData(result.source);
    if(source!==target&&result.success)target.metadata[META_KEY]=sanitizeTrackerData(result.target);
  }));
  await syncState();await Promise.all([...new Set([sourceId,targetId])].map(ensureOverlayForToken));scheduleRender();
  if(result.mode!=='none')try{await pushDebugEntry(actorName+' uses '+result.itemName,result.summary,result.success?'success':'error');}catch(error){console.warn('[Odyssey] Item use was saved; public log failed',error);result.summary+=' · Public log unavailable; result saved on character.';}
  return {summary:result.summary,success:result.success};
}

async function performRollSkillOnce(options = {}) {
  const token = getCharacterById(activeTokenId);
  if (!token) {
    setStatus("Select a character first.", "error");
    return;
  }
  if (!canUseToken(token)) {
    setStatus("You cannot roll for this token.", "error");
    return;
  }

  const skillName = options.raw ? "Random d100" : options.skill ?? getActionFieldValue('[data-roll-skill-field="skill"]');
  if (!skillName) {
    setStatus("Choose a skill first.", "error");
    return;
  }

  const modifier = options.modifier ?? (Number(getActionFieldValue('[data-roll-skill-field="modifier"]')) || 0);
  const odyssey = getOdysseyData(token);
  if(odyssey.pilotMissing)throw Error('Vehicle driver is unavailable.');
  if (!options.raw && !Object.hasOwn(odyssey.skills, skillName)) throw new Error("Skill no longer exists.");
  const result = rollSkillCheck(options.raw ? 0 : (odyssey.skills[skillName] ?? 0), modifier);
  const summary = `${getResolvedCheckResultIcon(result.result)} Skill ${skillName}: ${result.totalPrimary} vs ${result.totalSecondary} (${result.result})`;

  await updateTrackerData(token.id, (current) => {
    const next = structuredClone(current);
    next.lastRoll = {
      eventId: 0,
      actorName: getCharacterName(token),
      summary,
      outcome: "roll-skill",
      total: result.totalPrimary,
      targetPart: "",
      timestamp: new Date().toISOString(),
      source: "owlbear-extension",
    };
    next.history = [next.lastRoll, ...(next.history ?? [])].slice(0, 12);
    return next;
  });

  await pushDebugEntry(
    `${getResolvedCheckResultIcon(result.result)} ${getCharacterName(token)} checks skill`,
    formatRollSkillDebug({
      tokenName: getCharacterName(token),
      skillName,
      result,
    }),
    isResolvedCheckResultSuccess(result.result) ? "success" : result.result === "Critical Failure" ? "error" : "info",
  );
  setStatus(summary, isResolvedCheckResultSuccess(result.result) ? "success" : "error");
}

async function performRollChar(options) {
  if (profileRollPending) return;
  profileRollPending = true;
  try { await performRollCharOnce(options); } finally { profileRollPending = false; }
}
async function performRollSkill(options) {
  if (profileRollPending) return;
  profileRollPending = true;
  try { await performRollSkillOnce(options); } finally { profileRollPending = false; }
}

async function performPrivateGmRoll() {
  if (!isEditable()) {
    setStatus("Only the GM can use private rolls.", "error");
    return;
  }

  const dice = Number(getActionFieldValue('[data-gm-roll-field="dice"]')) || 20;
  const count = Number(getActionFieldValue('[data-gm-roll-field="count"]')) || 1;
  const modifier = Number(getActionFieldValue('[data-gm-roll-field="modifier"]')) || 0;
  const result = rollDice(dice, modifier, count);
  const diceLabel = `${result.count}d${result.sides}`;
  const summary = buildDiceRollSummary(diceLabel, result);

  pushPrivateGmEntry(
    `GM private ${diceLabel}`,
    formatDiceDebug({
      tokenName: "GM private roll",
      result,
    }),
  );
  scheduleRender();
  setStatus(`Private GM roll. ${summary}`, "success");
}

// Read-only text dialog (selectable, with a Copy button) for diagnostics.
function showTextReport(title, text) {
  const dialog = document.createElement("dialog");
  dialog.className = "od-dialog od-report-dialog";
  dialog.innerHTML = `<form method="dialog"><h2>${escapeHtml(title)}</h2><textarea class="od-report" readonly spellcheck="false"></textarea><div class="cp-row"><button type="button" data-copy-report>Copy report</button><button type="submit">Close</button></div></form>`;
  const area = dialog.querySelector("textarea");
  area.value = text;
  dialog.querySelector("[data-copy-report]").addEventListener("click", async () => {
    try { await navigator.clipboard.writeText(text); setStatus("Report copied.", "success"); }
    catch { area.focus(); area.select(); setStatus("Select the text and copy it (Ctrl+C).", "info"); }
  });
  dialog.addEventListener("close", () => dialog.remove());
  document.body.append(dialog);
  dialog.showModal();
}

function bindUiEvents() {
  ui.refreshBtn.addEventListener("click", () => {
    void syncState(true).catch((error) => {
      setStatus(error?.message ?? "Refresh failed.", "error");
    });
  });

  ui.newTurnBtn?.addEventListener("click", () => {
    if (!isEditable()) { setStatus("Only the GM can start a new turn.", "error"); return; }
    void restoreMovement(null).then(() => setStatus("Movement restored for everyone.", "success")).catch((error) => setStatus(error?.message ?? "Could not restore movement.", "error"));
  });

  ui.zonesBtn?.addEventListener("click", () => {
    if (!isEditable()) { setStatus("Only the GM can manage grenade zones.", "error"); return; }
    void showGrenadeZones().catch((error) => setStatus(error?.message ?? "Could not open the zones.", "error"));
  });

  ui.scanWallsBtn?.addEventListener("click", () => {
    if (!isEditable()) { setStatus("Only the GM can scan walls.", "error"); return; }
    void (async () => {
      const report = scanSceneWalls(await OBR.scene.items.getItems(), wallSegments, wallStats);
      showTextReport("Scene walls", report.text);
      setStatus(`Walls found: ${report.walls} native (${report.blocking} blocking), ${report.smoke} Smoke & Spectre lines, ${report.segments} segments used.`, "info");
    })().catch((error) => setStatus(error?.message ?? "Scan failed.", "error"));
  });

  ui.syncBtn.addEventListener("click", () => {
    if (!isEditable()) {
      setStatus("Only the GM can rebuild overlays.", "error");
      return;
    }

    void syncTrackedOverlays()
      .then(() => syncState())
      .then(() => {
        setStatus("Tracked overlays rebuilt.", "success");
      })
      .catch((error) => {
        setStatus(error?.message ?? "Overlay rebuild failed.", "error");
      });
  });

  document.addEventListener(
    "toggle",
    (event) => {
      const target = event.target;
      if (!(target instanceof HTMLDetailsElement)) return;
      if (!target.isConnected || !target.dataset.sectionKey) return;
      collapsibleSectionState.set(target.dataset.sectionKey, target.open);
    },
    true,
  );

  document.addEventListener("click", (event) => {
    const target = event.target;
    if (!(target instanceof HTMLElement)) return;

    const actionNode = target.closest("[data-action]");
    if (!(actionNode instanceof HTMLElement)) return;

	const action = actionNode.dataset.action;
    if (actionNode.disabled) return;
    if (action === "close-character-hud") {
      void OBR.popover.close("com.codex.body-hp/character-hud").catch(error => setStatus(error.message,"error"));return;
    }
    if (action === "open-character-hud") {
      const id = "com.codex.body-hp/character-hud";
      void OBR.popover.close(id).catch(() => {}).then(() => OBR.popover.open({id,
        url:new URL("./index.html?hud=1",window.location.href).href,width:920,height:420,
        anchorReference:"POSITION",anchorPosition:{left:20,top:80},
        anchorOrigin:{horizontal:"LEFT",vertical:"TOP"},transformOrigin:{horizontal:"LEFT",vertical:"TOP"},disableClickAway:true,
      })).catch(error => setStatus(error.message,"error"));
      return;
    }
    if (action === "profile-roll-char" || action === "profile-roll-skill" || action === "profile-random-skill") {
      const kind = action === "profile-roll-char" ? "attribute" : "skill";
      const modifier = clamp(Number(ui.selectedTokenPanel.querySelector(`[data-profile-modifier="${kind}"]`)?.value) || 0, -999, 999);
      actionNode.disabled = true;
      const operation = kind === "attribute" ? performRollChar({attribute: actionNode.dataset.attribute, modifier}) : performRollSkill({skill: actionNode.dataset.skill, raw:action==="profile-random-skill", modifier});
      void operation.catch(error => setStatus(error.message, "error")).finally(() => { if (actionNode.isConnected) actionNode.disabled = false; });
      return;
    }

    if (action === "open-ammo-add") {
      ammunitionAddOpen = true;
      scheduleRender();
      return;
    }

    if (action === "close-ammo-add") {
      ammunitionAddOpen = false;
      scheduleRender();
      return;
    }

    if (action === "open-weapon-add") {
      weaponAddOpen = true;
      scheduleRender();
      return;
    }

    if (action === "close-weapon-add") {
      weaponAddOpen = false;
      scheduleRender();
      return;
    }

    if (action === "open-body-part-add") {
      bodyPartAddOpen = true;
      scheduleRender();
      return;
    }

    if (action === "close-body-part-add") {
      bodyPartAddOpen = false;
      scheduleRender();
      return;
    }

    if (action === "open-skill-add") {
      skillAddOpen = true;
      scheduleRender();
      return;
    }

    if (action === "close-skill-add") {
      skillAddOpen = false;
      scheduleRender();
      return;
    }

    if (action === "open-skill-perk") {
      skillPerkAddSkill = actionNode.dataset.skill ?? "";
      scheduleRender();
      return;
    }

    if (action === "cancel-skill-perk") {
      skillPerkAddSkill = "";
      scheduleRender();
      return;
    }

    if (action === "save-skill-perk") {
      const row = actionNode.closest(".skill-row");
      const field = row?.querySelector('[data-skill-perk-field="name"]');
      void addOdysseySkillPerk(actionNode.dataset.skill ?? "", field?.value ?? "").then(() => {
        skillPerkAddSkill = "";
        scheduleRender();
      }).catch((error) => setStatus(error.message, "error"));
      return;
    }

    if (action === "remove-skill-perk") {
      void removeOdysseySkillPerk(actionNode.dataset.skill ?? "", Number(actionNode.dataset.perkIndex ?? -1)).catch((error) => {
        setStatus(error.message, "error");
      });
      return;
    }

	if (action === "weapon-save") {
	  void saveWeapon(actionNode).then(() => {
        if (actionNode.dataset.weaponType == null) {
          weaponAddOpen = false;
          scheduleRender();
        }
	  }).catch((error) => {
		setStatus(error.message, "error");
	  });
	  return;
	}

	if (action === "ammo-save") {
	  void saveAmmunition(actionNode).then(() => {
        if (!actionNode.dataset.ammoId) {
          ammunitionAddOpen = false;
          scheduleRender();
        }
      }).catch((error) => {
		setStatus(error.message, "error");
	  });
	  return;
	}

	if (action === "weapon-remove") {
	  const type = actionNode.dataset.weaponType;
	  const weaponIndex = Number(actionNode.dataset.weaponIndex ?? -1);

	  if (weaponIndex < 0) return;

	  void removeWeapon(type, weaponIndex).catch((error) => {
		setStatus(error.message, "error");
	  });

	  return;
	}
	
    if (["ammo-remove", "ammo-reload", "ammo-unload"].includes(action)) {
      void editAmmunition(action, actionNode).catch((error) => {
        setStatus(error.message, "error");
        scheduleRender();
      });
      return;
    }
    const tokenId = actionNode.dataset.tokenId;
    const partName = actionNode.dataset.part;
    const field = actionNode.dataset.field;
    const delta = Number(actionNode.dataset.delta ?? 0);
    const skill = actionNode.dataset.skill;

    if (action === "select-character" && tokenId) {
      void selectCharacter(tokenId).catch((error) => {
        setStatus(error?.message ?? "Unable to select token.", "error");
      });
    }

    if (action === "focus-token" && activeTokenId) {
      void selectCharacter(activeTokenId).catch((error) => {
        setStatus(error?.message ?? "Unable to focus token.", "error");
      });
    }

    if (action === "reload-token-visuals") {
      void reloadTokenVisuals().catch((error) => {
        setStatus(error?.message ?? "Unable to reload token visuals.", "error");
      });
      return;
    }

    if(action==='adjust-part-wound'){void recoverPartWound(actionNode.dataset.part,actionNode.dataset.wound,Number(actionNode.dataset.delta)).catch(error=>setStatus(error.message,'error'));return;}
    if (action === "heal-limbs") {
      void healLimbs().catch((error) => {
        setStatus(error?.message ?? "Unable to heal limbs.", "error");
      });
      return;
    }

    if (action === "add-body-part") {
      void addBodyPart().then(() => {
        bodyPartAddOpen = false;
        scheduleRender();
      }).catch((error) => {
        setStatus(error.message, "error");
      });
      return;
    }

    if (action === "remove-body-part") {
      void removeBodyPart(actionNode.dataset.part ?? "").catch((error) => {
        setStatus(error.message, "error");
      });
      return;
    }

    if (action === "toggle-part-hidden" && actionNode instanceof HTMLInputElement) {
      void toggleBodyPartHidden(actionNode.dataset.part ?? "", !actionNode.checked).catch((error) => {
        setStatus(error.message, "error");
      });
      return;
    }

    if (action === "pick-attack-target") {
      void startTargetPick().catch((error) => {
        setStatus(error?.message ?? "Unable to start target picking.", "error");
      });
      return;
    }

    if (action === "clear-debug-console") {
      void clearDebugConsole().catch((error) => {
        setStatus(error?.message ?? "Unable to clear debug console.", "error");
      });
      return;
    }

    if (action === "change-part" && partName && field) {
      void changeBodyField(partName, field, delta).catch((error) => {
        setStatus(error?.message ?? "Unable to update body value.", "error");
      });
    }

    if (action === "perform-attack") {
      void performAttack().catch((error) => {
        setStatus(error?.message ?? "Unable to resolve attack.", "error");
      });
      return;
    }

    if (action === "perform-manual-attack") {
      void performAttack({ manualDefense: true }).catch((error) => {
        setStatus(error?.message ?? "Unable to resolve no target attack.", "error");
      });
      return;
    }

    if (action === "perform-roll-dice") {
      void performRollDice().catch((error) => {
        setStatus(error?.message ?? "Unable to roll dice.", "error");
      });
      return;
    }

    if (action === "perform-roll-char") {
      void performRollChar().catch((error) => {
        setStatus(error?.message ?? "Unable to resolve Roll_Char.", "error");
      });
      return;
    }

    if (action === "perform-roll-skill") {
      void performRollSkill().catch((error) => {
        setStatus(error?.message ?? "Unable to resolve Roll_Skill.", "error");
      });
      return;
    }

    if (action === "perform-gm-private-roll") {
      void performPrivateGmRoll().catch((error) => {
        setStatus(error?.message ?? "Unable to perform private GM roll.", "error");
      });
      return;
    }

    if (action === "add-skill") {
      void addOdysseySkill().then(() => {
        skillAddOpen = false;
        scheduleRender();
      }).catch((error) => {
        setStatus(error?.message ?? "Unable to add skill.", "error");
      });
      return;
    }

    if (action === "add-weapon") {
      void addWeapon().catch((error) => {
        setStatus(error?.message ?? "Unable to add weapon.", "error");
      });
      return;
    }

    if (action === "export-token-data") {
      void exportSelectedTokenData().catch((error) => {
        setStatus(error?.message ?? "Unable to export token data.", "error");
      });
      return;
    }

    if (action === "open-token-import") {
      openTokenImportPicker();
      return;
    }

    if (action === "remove-skill" && skill) {
      void removeOdysseySkill(skill).catch((error) => {
        setStatus(error?.message ?? "Unable to remove skill.", "error");
      });
      return;
    }

    if (action === "remove-weapon") {
      const weaponIndex = Number(actionNode.dataset.weaponIndex ?? -1);
      if (weaponIndex < 0) return;
      void removeWeapon(weaponIndex).catch((error) => {
        setStatus(error?.message ?? "Unable to remove weapon.", "error");
      });
    }
  });

  document.addEventListener("change", (event) => {
    const target = event.target;
    if (!(target instanceof HTMLInputElement || target instanceof HTMLSelectElement)) return;
    if (target.dataset.attackField||target.dataset.manualAttackField||target.dataset.hudAttackField)queueMicrotask(paintRangeAdjustments);
    if (target.dataset.hudAttackField) {
      const field=target.dataset.hudAttackField;
      const original=ui.selectedTokenPanel.querySelector(`[data-attack-field="${field}"]`);
      if (original) { original.value=target.value; original.dispatchEvent(new Event("change",{bubbles:true})); }
      scheduleRender();return;
    }
    if (target.dataset.weaponDraft === "type") {
      toggleWeaponDraftFields(target);
      return;
    }
    if (target.dataset.rangedEdit) {
      void editAmmunition("ranged-edit", target).catch((error) => {
        setStatus(error.message, "error");
        scheduleRender();
      });
      return;
    }

    if (target.dataset.attackField && activeTokenId) {
      if (target.dataset.attackField === "weaponName") {
        const token = getCharacterById(activeTokenId);
        const selectedWeapon = token ? getWeaponByName(token, target.value) : null;
        if (selectedWeapon) {
          syncAttackWeaponInputs(
            activeTokenId,
            selectedWeapon.selectionKey ?? selectedWeapon.name,
            selectedWeapon.damage,
            selectedWeapon.accuracy ?? 0,
          );
        }
        return;
      }
      saveAttackDraftValue(activeTokenId, target.dataset.attackField, target.value);
      if(target.dataset.attackField==='parryMode')void updateTrackerData(activeTokenId,current=>{const next=structuredClone(current);next.odyssey.preferences.parryMode=target.value;return next;}).catch(e=>setStatus(e.message,'error'));
      if (target.dataset.attackField === "targetTokenId") {
        const selectedTarget = target.value ? getCharacterById(target.value) : null;
        saveAttackDraftValue(
          activeTokenId,
          "targetTokenName",
          selectedTarget ? getCharacterName(selectedTarget) : "",
        );
        void persistAttackTargetToken(activeTokenId, target.value).catch((error) => {
          console.warn("[Body HP] Unable to persist attack target", error);
        });
        void syncTargetHighlight().catch((error) => {
          console.warn("[Body HP] Unable to sync target highlight", error);
        });
      }
    }

    if (target.dataset.manualAttackField && activeTokenId) {
      if (target.dataset.manualAttackField === "weaponName") {
        const token = getCharacterById(activeTokenId);
        const selectedWeapon = token ? getWeaponByName(token, target.value) : null;
        if (selectedWeapon) {
          syncAttackWeaponInputs(
            activeTokenId,
            selectedWeapon.selectionKey ?? selectedWeapon.name,
            selectedWeapon.damage,
            selectedWeapon.accuracy ?? 0,
          );
        }
        return;
      }
      const draftField = getSharedAttackDraftField(target.dataset.manualAttackField);
      if (draftField) {
        saveAttackDraftValue(activeTokenId, draftField, target.value);
      }
    }

    if (target.dataset.action === "select-owner-player") {
      void setOwnerPlayer(target.value).catch((error) => {
        setStatus(error?.message ?? "Unable to save owner.", "error");
      });
      return;
    }

    if (target.dataset.action === "set-odyssey-skill") {
      const skill = target.dataset.skill;
      if (!skill) return;
      void setOdysseySkill(skill, target.value).catch((error) => {
        setStatus(error?.message ?? "Unable to save skill.", "error");
      });
      return;
    }

    if (target.dataset.action === "rename-odyssey-skill") {
      const skill = target.dataset.skill;
      if (!skill) return;
      void renameOdysseySkill(skill, target.value).catch((error) => {
        setStatus(error.message, "error");
        scheduleRender();
      });
      return;
    }

    if (target.dataset.action === "set-skill-strength-bonus") {
      const skill = target.dataset.skill;
      if (!skill || !(target instanceof HTMLInputElement)) return;
      void setOdysseySkillStrengthBonus(skill, target.checked).catch((error) => {
        setStatus(error?.message ?? "Unable to save strength bonus flag.", "error");
      });
      return;
    }

    if (target.dataset.action === "set-odyssey-attribute") {
      if(getOdysseyData(getCharacterById(activeTokenId)).pilot)return;
      const attribute = target.dataset.attribute;
      if (!attribute) return;
      void setOdysseyAttribute(attribute, target.value).catch((error) => {
        setStatus(error?.message ?? "Unable to save attribute.", "error");
      });
      return;
    }

    if (target.dataset.action === "set-weapon-damage") {
      const index = Number(target.dataset.weaponIndex ?? 0);
      void setWeaponDamage(index, target.value).catch((error) => {
        setStatus(error?.message ?? "Unable to save weapon damage.", "error");
      });
      return;
    }

    if (target.dataset.action === "set-weapon-accuracy") {
      const index = Number(target.dataset.weaponIndex ?? 0);
      void setWeaponAccuracy(index, target.value).catch((error) => {
        setStatus(error?.message ?? "Unable to save weapon accuracy.", "error");
      });
      return;
    }

    if (target.dataset.action === "set-weapon-name") {
      const index = Number(target.dataset.weaponIndex ?? 0);
      void setWeaponName(index, target.value).catch((error) => {
        setStatus(error?.message ?? "Unable to save weapon name.", "error");
      });
      return;
    }

    if (target.dataset.tokenImportInput != null) {
      const [file] = target.files ?? [];
      target.value = "";
      void importSelectedTokenData(file).catch((error) => {
        setStatus(error?.message ?? "Unable to import token data.", "error");
      });
      return;
    }

    if (target.dataset.action === "rename-body-part") {
      const partName = target.dataset.part;
      if (!partName) return;
      void renameBodyPart(partName, target.value).catch((error) => {
        setStatus(error.message, "error");
        scheduleRender();
      });
      return;
    }

    if (target.dataset.action !== "set-field") return;

    const partName = target.dataset.part;
    const field = target.dataset.field;
    if (!partName || !field) return;

    void setBodyField(partName, field, target.value).catch((error) => {
      setStatus(error?.message ?? "Unable to save field.", "error");
    });
  });

  document.addEventListener("input", (event) => {
    const target = event.target;
    if (!(target instanceof HTMLInputElement)) return;
    if (!activeTokenId) return;

    if(target.dataset.attackField||target.dataset.manualAttackField||target.dataset.hudAttackField)queueMicrotask(paintRangeAdjustments);
    if (target.dataset.hudAttackField) {
      const field=target.dataset.hudAttackField;
      const original=ui.selectedTokenPanel.querySelector(`[data-attack-field="${field}"]`);
      if (original) original.value=target.value;
      saveAttackDraftValue(activeTokenId,field,target.value);
    }
    if (target.dataset.attackField) {
      saveAttackDraftValue(activeTokenId, target.dataset.attackField, target.value);
    }

    if (target.dataset.manualAttackField) {
      const draftField = getSharedAttackDraftField(target.dataset.manualAttackField);
      if (draftField) {
        saveAttackDraftValue(activeTokenId, draftField, target.value);
      }
    }

    if (target.dataset.action === "set-odyssey-skill") {
      const skill = target.dataset.skill;
      if (!skill) return;
      queueInputAutosave({
        tokenId: activeTokenId,
        action: "set-odyssey-skill",
        skill,
        value: target.value,
      });
      return;
    }

    if (target.dataset.action === "set-odyssey-attribute") {
      const attribute = target.dataset.attribute;
      if (!attribute) return;
      queueInputAutosave({
        tokenId: activeTokenId,
        action: "set-odyssey-attribute",
        attribute,
        value: target.value,
      });
      return;
    }

    if (target.dataset.action === "set-weapon-damage") {
      queueInputAutosave({
        tokenId: activeTokenId,
        action: "set-weapon-damage",
        weaponIndex: Number(target.dataset.weaponIndex ?? 0),
        value: target.value,
      });
      return;
    }

    if (target.dataset.action === "set-weapon-accuracy") {
      queueInputAutosave({
        tokenId: activeTokenId,
        action: "set-weapon-accuracy",
        weaponIndex: Number(target.dataset.weaponIndex ?? 0),
        value: target.value,
      });
      return;
    }

    if (target.dataset.action === "set-weapon-name") {
      queueInputAutosave({
        tokenId: activeTokenId,
        action: "set-weapon-name",
        weaponIndex: Number(target.dataset.weaponIndex ?? 0),
        value: target.value,
      });
      return;
    }

    if (target.dataset.action === "set-field") {
      const partName = target.dataset.part;
      const field = target.dataset.field;
      if (!partName || !field) return;
      queueInputAutosave({
        tokenId: activeTokenId,
        action: "set-field",
        partName,
        field,
        value: target.value,
      });
    }
  });
}

OBR.onReady(async () => {
  installCompactButtons();
  try {
    enableActionResize(document.querySelector("[data-action-resize]"), {
      storageKey: "com.codex.body-hp/action-size",
      defaultWidth: 560,
      defaultHeight: 860,
    });
    characterTools = installCharacterTools({OBR, sanitize:sanitizeTrackerData, tracker:getTrackerData,
      getPoolTokens:async()=>(await OBR.scene.items.getItems()).filter(isCharacterToken),getTokens:()=>characterListCache,getEffective:getOdysseyData,activateAbility:async(tokenId,itemId,abilityId)=>{await updateTrackerData(tokenId,current=>{const next=structuredClone(current);activateImplantAbility(next,itemId,abilityId);return next;});await syncState();scheduleRender();}, setVehicle:setVehicleState, selectImplantAttack:(tokenId,key)=>{const token=getCharacterById(tokenId),weapon=getWeaponByName(token,key);syncAttackWeaponInputs(tokenId,key,weapon.damage,weapon.accuracy);const skill=resolveAbilitySkill(getOdysseyData(token),weapon.boundSkill);if(skill)saveAttackDraftValue(tokenId,'skill',skill);scheduleRender();}, useItem:useCharacterItem, transferEntry:transferCharacterEntry, undoMove:undoMovement, restoreMovement, setMovementSpent, setFreeMove:(on)=>{gmFreeMove=!!on;}, pickPoint:pickGrenadePoint, prepareThrow:prepareGrenadeThrow, commitThrow:commitGrenadeThrow, showBlast:showGrenadeBlast, clearBlast:clearGrenadeBlast, getToken:id => getCharacterById(id ?? activeTokenId), getRole:() => playerRole,
      canControl:canUseToken, update:updateTrackerData, refreshOverlay:ensureOverlayForToken,
      render:scheduleRender, status:setStatus, download:downloadTextFile,
      resetDraft:id => { pendingFieldDrafts.clear(id);attackFormDrafts.delete(id); for (const [key,timer] of inputAutosaveTimers) { if (key.startsWith(id+"|")) {clearTimeout(timer);inputAutosaveTimers.delete(key);} } },
    });
    targetDistance=createTargetDistance({OBR,buildRuler,onRead:paintTargetDistance,context:HUD_MODE?'hud':'main'});
    OBR.scene.grid.onChange(()=>{targetDistance.invalidate();refreshTargetDistance();});
    window.addEventListener('beforeunload',()=>{void targetDistance.clear();});
    bindUiEvents();
    await removeAttackTargetContextMenu();
    await Promise.all([
      loadSharedDebugConsole(),
      OBR.scene.local.getItems().then((items) => {
        setLocalSceneItems(items);
      }),
    ]);
    await syncState(true);
    startSelectionPolling();
    setStatus(
      "Ready. Select a character token on the map to edit it here.",
      "info"
    );

    OBR.scene.items.onChange((items) => {
      setSceneItems(items);
      scheduleRender();
      scheduleSceneSideEffects(items);
      scheduleCloudSync();
      scheduleMovementSync();
    });
    scheduleCloudSync();
    scheduleMovementSync();

    OBR.scene.local.onChange((items) => {
      setLocalSceneItems(items);
    });

    OBR.player.onChange((player) => {
      if (playerRole !== player.role) { scheduleCloudSync(); scheduleMovementSync(); }
      playerRole = player.role;
      playerId = player.id ?? playerId;
      playerName = player.name ?? playerName;
      playerColor = player.color ?? playerColor;
      void handleSelectionChange(player.selection ?? []).then(() => {
        scheduleRender();
        return syncLocalOwnedHiddenTokenViews(sceneItems);
      }).catch((error) => {
        console.warn("[Body HP] Player state sync failed", error);
        scheduleRender();
      });
    });

    OBR.party.onChange((players) => {
      setPartyPlayersState(players);
      scheduleRender();
    });

    // A player who may not draw asks the GM's client to leave the blast area.
    OBR.broadcast.onMessage(GRENADE_ZONE_CHANNEL, (event) => {
      if (playerRole !== "GM") return;
      const zone = sanitizeZone(event?.data?.zone);
      if (zone) void createGrenadeZoneShape(zone).catch((error) => console.warn("[Odyssey] Could not draw a player's blast area", error));
    });

    OBR.broadcast.onMessage(DEBUG_BROADCAST_CHANNEL, (event) => {
      const payload = event?.data;
      if (!payload || typeof payload !== "object") return;

      if (payload.type === "debug-clear") {
        if (pendingLocalDebugClear) {
          pendingLocalDebugClear = false;
          return;
        }
        debugEntries = [];
        renderDebugConsole();
        return;
      }

      if (payload.type !== "debug-entry") return;
      if (pendingLocalDebugEntryIds.has(payload.entry?.id)) {
        pendingLocalDebugEntryIds.delete(payload.entry.id);
        return;
      }

      const nextEntries = mergeDebugEntries([payload.entry], debugEntries);
      debugEntries = nextEntries;
      renderDebugConsole();

      if (playerRole === "GM") {
        void OBR.room.getMetadata().then((metadata) => OBR.room.setMetadata({
          [DEBUG_LOG_KEY]: fitDebugEntriesToRoom(nextEntries, metadata),
        })).catch((error) => {
          console.warn("[Body HP] Unable to persist broadcast debug entry", error);
        });
      }
    });

    OBR.room.onMetadataChange((metadata) => {
      debugEntries = sanitizeDebugEntries(metadata?.[DEBUG_LOG_KEY]);
      renderDebugConsole();
    });
  } catch (error) {
    setStatus(error?.message ?? "Extension failed to initialize.", "error");
  }
});
