import * as XLSX from 'xlsx';
import type {
  DayEntry,
  DispositifId,
  NetVieGroup,
  ParserMappingConfig,
  PlanningDataset,
  Professional,
  ShiftCategory,
  ShiftRule,
  UnitId,
} from '../types/planning';
import {
  DEFAULT_MAPPING_CONFIG,
  DEFAULT_SHIFT_RULES,
  MDRA_TIME_PAUSE_RULES,
  MOTIF_LABELS,
  NIGHT_SHIFT_UNIT_MAP,
  buildPlanningKey,
  getEffectiveShiftRulesForPlanning,
  inferDispositifFromText,
} from '../data/defaultConfig';
import { applySixWeekEquity } from './equityEngine';
import {
  MONTHS_FR,
  formatTimeMinutes,
  getDaysInMonth,
  normalizeText,
  parseTimeToMinutes,
  shiftTimeRange,
  toDateKey,
} from '../utils/dateUtils';

const MONTH_NAME_MAP: Array<{ tokens: string[]; month: number }> = [
  { tokens: ['janvier', 'janv', 'jan'], month: 1 },
  { tokens: ['fevrier', 'fevr', 'fev', 'feb'], month: 2 },
  { tokens: ['mars', 'mar'], month: 3 },
  { tokens: ['avril', 'avr', 'apr'], month: 4 },
  { tokens: ['mai', 'may'], month: 5 },
  { tokens: ['juin', 'jun'], month: 6 },
  { tokens: ['juillet', 'juil', 'jul'], month: 7 },
  { tokens: ['aout', 'aug'], month: 8 },
  { tokens: ['septembre', 'sept', 'sep'], month: 9 },
  { tokens: ['octobre', 'oct'], month: 10 },
  { tokens: ['novembre', 'nov'], month: 11 },
  { tokens: ['decembre', 'dec'], month: 12 },
];

const NON_MONTH_SHEET_NAMES = [
  'tab',
  'legende',
  'legend',
  'notice',
  'presence',
  'presence mensuel',
  'parametres',
  'params',
  'config',
  'stats',
  'recap',
  'infos',
];

export function detectMonthFromSheetName(sheetName: string): { month: number | null; year: number | null } {
  const norm = normalizeText(sheetName);
  if (
    NON_MONTH_SHEET_NAMES.some((t) => norm === t || norm.startsWith(`${t} `)) ||
    /^feuil\s*\d+$/i.test(norm) ||
    /^sheet\s*\d+$/i.test(norm)
  ) {
    return { month: null, year: null };
  }

  const yearMatch = norm.match(/\b(20\d{2})\b/);
  const year = yearMatch ? Number(yearMatch[1]) : null;

  const numMonthFirst = norm.match(/^(\d{1,2})[-_/\s]+(20\d{2})$/);
  if (numMonthFirst) {
    const m = Number(numMonthFirst[1]);
    if (m >= 1 && m <= 12) return { month: m, year: Number(numMonthFirst[2]) };
  }
  const numYearFirst = norm.match(/^(20\d{2})[-_/\s]+(\d{1,2})$/);
  if (numYearFirst) {
    const m = Number(numYearFirst[2]);
    if (m >= 1 && m <= 12) return { month: m, year: Number(numYearFirst[1]) };
  }

  for (const entry of MONTH_NAME_MAP) {
    for (const token of entry.tokens) {
      const rx = new RegExp(`(?:^|[^a-z])${token}(?:$|[^a-z])`, 'i');
      if (rx.test(norm)) {
        return { month: entry.month, year };
      }
    }
  }
  return { month: null, year };
}

function isOldVersionSheetName(sheetName: string): boolean {
  const norm = normalizeText(sheetName);
  return /\b(ancienne|ancien|old|archive|brouillon|v1)\b/.test(norm);
}

/**
 * Détecte un préfixe d'unité réel (`U1`, `U2`, `U3`, `Unité 1`, `Unité 2`, `Unité 3`).
 */
function detectUnitPrefix(text: string): UnitId | null {
  const norm = normalizeText(text);
  const uMatch = norm.match(/\bu\s*([123])\b/i);
  if (uMatch) return `U${uMatch[1]}`;
  const uniteMatch = norm.match(/\bunite\s*([123])\b/i);
  if (uniteMatch) return `U${uniteMatch[1]}`;
  return null;
}

const NIGHT_WORD_CODES = ['INTERNAT', 'REPIT', 'MDRE', 'MDRA', 'MAS', 'TM', 'TV', 'T1', 'T2', 'T3', 'T'];

/**
 * Détecte un code poste (`M1`, `M2`, `M2a`, `M2b`, `M3`, `M5`, `N1`, `N2`, `T`, `T1`, `T2`, `T3`, `TM`, `TV`, `MAS`, `MDRE`, `MDRA`, `REPIT`, `INTERNAT` ou règles perso).
 */
function detectShiftCodeToken(
  text: string,
  rules: ShiftRule[] = DEFAULT_SHIFT_RULES,
  allowNightWords = false
): { code: string; inlineGroup: NetVieGroup; isNightCode?: boolean } | null {
  const m = text.match(/(?:^|[\s\-_/|(])(M[1235])\s*([ABab])?(?:$|[\s\-_/|)])/);
  if (m) {
    const code = m[1].toUpperCase();
    const inlineGroup = m[2] ? (m[2].toUpperCase() as 'A' | 'B') : null;
    return { code, inlineGroup };
  }

  // Codes N1/N2/etc. provenant des règles personnalisées
  const customCodes = rules
    .filter(
      (r) =>
        r.category === 'work' &&
        r.code &&
        !/^M[1235]$/i.test(r.code) &&
        !/^(MT|HS|TR)$/i.test(r.code) &&
        !NIGHT_WORD_CODES.includes(r.code.toUpperCase())
    )
    .map((r) => r.code.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
    .sort((a, b) => b.length - a.length);
  if (customCodes.length > 0) {
    const rx = new RegExp(`(?:^|[\\s\\-_/|(])(${customCodes.join('|')})\\s*([ABab])?(?:$|[\\s\\-_/|)])`, 'i');
    const dm = text.match(rx);
    if (dm) {
      return {
        code: dm[1].toUpperCase(),
        inlineGroup: dm[2] ? (dm[2].toUpperCase() as 'A' | 'B') : null,
      };
    }
  }

  // Codes Nuit explicites (T1, T2, T3, TM, TV, T, MAS, MDRE, MDRA, Répit, Internat)
  const norm = normalizeText(text).toUpperCase();
  const codesToCheck = allowNightWords
    ? NIGHT_WORD_CODES
    : ['T1', 'T2', 'T3', 'TM', 'TV', 'MDRE', 'MDRA', 'REPIT', 'INTERNAT', 'MAS'];
  for (const nc of codesToCheck) {
    const rx = new RegExp(`(?:^|[\\s\\-_/|(])${nc}(?:$|[\\s\\-_/|)])`);
    if (rx.test(norm)) {
      return { code: nc, inlineGroup: null, isNightCode: true };
    }
  }

  return null;
}

/**
 * Motifs officiels issus de Legende / TAB de tous les dispositifs (2026 & 2027).
 * Priorité : MT avant ABS afin que "ABS MT" soit classé Mi-temps (grisé).
 */
const MOTIF_PRIORITY_ORDER = [
  'RCF',
  'RJF',
  'RTT',
  'REC',
  'MT',
  'ABS',
  'CP',
  'CA',
  'CT',
  'CS',
  'AM',
  'PV',
  'HS',
  'TR',
  'EF',
  'EM',
  'NP',
  'RH',
  'RE',
  'NT',
  'JF',
  'F',
  'C',
];

function detectMotifToken(text: string): string | null {
  // Normaliser "/ sup" ou " sup" en HS (ex: "U3 M3/ sup")
  const normalized = text
    .toUpperCase()
    .replace(/(?:\/|\s+)SUP\b/g, ' HS ');
  for (const code of MOTIF_PRIORITY_ORDER) {
    const rx = new RegExp(`(?:^|[\\s\\-_/|(])${code}(?:$|[\\s\\-_/|)])`);
    if (rx.test(normalized)) return code;
  }
  return null;
}

/**
 * Extrait la mention A ou B (Pause / NetVie) sans faux positifs sur AM, ABS, CA, CP, MT, etc.
 */
function detectNetVieGroup(text: string, fallbackPhase: NetVieGroup = null): NetVieGroup {
  const upper = text.toUpperCase();

  const attached = upper.match(/\bM[123]([AB])\b/);
  if (attached) return attached[1] as 'A' | 'B';

  const grpWord = upper.match(/\b(?:GROUPE|GRP|GR\.?|PHASE|PAUSE)\s*[:.]?\s*([AB])\b/);
  if (grpWord) return grpWord[1] as 'A' | 'B';

  const cleaned = upper.replace(
    /\b(?:CA|CP|CT|CS|AM|ABS|MAL|AT|CM|MT|EF|EM|RCF|RJF|REC|RH|RE|NT|NP|PV|HS|TR|RTT|JF|U[123]|M[1235]|T[123MV]?|MAS|MDRA|MDRE|REPIT|INTERNAT)\b/g,
    ' '
  );

  const standalone = cleaned.match(/(?:^|[\s\-_/|(])([AB])(?:$|[\s\-_/|)])/);
  if (standalone) return standalone[1] as 'A' | 'B';

  return fallbackPhase;
}

function extractNote(text: string): { core: string; note?: string } {
  const noteParts: string[] = [];
  let core = text;

  if (core.includes('|')) {
    const parts = core.split('|');
    core = parts[0].trim();
    const extra = parts.slice(1).join(' | ').trim();
    if (extra) noteParts.push(extra);
  }

  core = core.replace(/\(([^)]+)\)/g, (full, inner: string) => {
    const trimmed = inner.trim();
    if (/^[AB]$/i.test(trimmed)) return full;
    if (/^(?:P|PAUSE)\s*\d/i.test(trimmed)) return full;
    noteParts.push(trimmed);
    return ' ';
  });

  return {
    core: core.replace(/\s+/g, ' ').trim(),
    note: noteParts.length > 0 ? noteParts.join(' · ') : undefined,
  };
}

function extractExplicitPause(text: string): {
  pauseStart?: string;
  pauseEnd?: string;
  pauseMinutes?: number;
  rest: string;
} {
  const rangeRx = /\b(?:PAUSE|P)\s*[:.]?\s*(\d{1,2}[hH:]\d{0,2})\s*[-–/àa]\s*(\d{1,2}[hH:]\d{0,2})/i;
  const m = text.match(rangeRx);
  if (m) {
    const sMin = parseTimeToMinutes(m[1]);
    const eMin = parseTimeToMinutes(m[2]);
    if (sMin !== null && eMin !== null) {
      let dur = eMin - sMin;
      if (dur < 0) dur += 1440;
      return {
        pauseStart: formatTimeMinutes(sMin),
        pauseEnd: formatTimeMinutes(eMin),
        pauseMinutes: dur,
        rest: text.replace(rangeRx, ' ').trim(),
      };
    }
  }
  return { rest: text };
}

/**
 * Normalise toutes les fautes de frappe d'horaires observées dans les vrais Excel 2026/2027 :
 * - `7hH18H` -> `7h-18h`
 * - `8h30h-21h30` -> `8h30-21h30`
 * - `9h13H15  13H45-18h` -> `9h-13h15 13h45-18h`
 * - `12h3021h30` -> `12h30-21h30`
 * - `7H16H20` -> `7h-16h20`
 * - `7H19H` -> `7h-19h`
 * - `13H30/21H30` -> `13h30-21h30`
 * - `7-19h` -> `7h-19h`
 * - `13h45-18` -> `13h45-18h`
 */
function normalizeTimeTokens(raw: string): string {
  let s = String(raw ?? '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  // Corriger double h : "7hH18H" -> "7h-18h", "8h30h-21h30" -> "8h30-21h30"
  s = s.replace(/(\d{1,2})\s*[hH]\s*[hH]\s*(\d{1,2})/g, '$1h-$2');
  s = s.replace(/(\d{1,2}[hH]\d{2})\s*[hH](?=\s*[-–/])/g, '$1');

  // Séparer deux horaires collés sans tiret :
  // - 4 chiffres après h : "12h3021h30" -> "12h30-21h30"
  // - 1 ou 2 chiffres après h : "7H19H" -> "7H-19H", "7H16H20" -> "7H-16H20", "9h13H15" -> "9h-13H15"
  s = s.replace(/(\d{1,2}[hH]\d{2})(\d{2}[hH])/g, '$1-$2');
  s = s.replace(/(\d{1,2}[hH])(\d{1,2}[hH])/g, '$1-$2');

  // Remplacer slash entre deux horaires : "13H30/21H30" -> "13H30-21H30"
  s = s.replace(/(\d{1,2}(?:[hH:]\d{2}|[hH]))\s*\/\s*(\d{1,2}(?:[hH:]\d{2}|[hH]?))/g, '$1-$2');

  // Corriger "7-19h" -> "7h-19h"
  s = s.replace(/(?:^|(?<=\s))(\d{1,2})\s*[-–]\s*(\d{1,2}[hH]\d{0,2})/g, '$1h-$2');

  // Corriger "13h45-18" -> "13h45-18h"
  s = s.replace(/(\d{1,2}[hH:]\d{0,2})\s*[-–]\s*(\d{1,2})(?=$|[\s)])/g, '$1-$2h');

  // Corriger espace entre deux horaires complets : "9H00 17H00" -> "9H00-17H00", "11h30 19h" -> "11h30-19h"
  // (seulement si la chaîne n'a pas déjà 4 horaires de vacation coupée !)
  const timeMatches = s.match(/\d{1,2}[hH:]\d{0,2}/g) || [];
  if (timeMatches.length === 2) {
    s = s.replace(/(\d{1,2}(?:[hH:]\d{2}|[hH]))\s+(\d{1,2}(?:[hH:]\d{2}|[hH]))/, '$1-$2');
  }

  return s;
}

interface ExtractedTimeInfo {
  startTime?: string;
  endTime?: string;
  pauseStart?: string;
  pauseEnd?: string;
  pauseMinutes?: number;
  grossHours?: number;
  netHours?: number;
  isSplit?: boolean;
}

/**
 * Extrait soit une plage simple ("07:00-19:00"), soit un horaire coupé en 2 segments
 * ("9h-13h15 13h45-17h30" => début 09:00, fin 17:30, pause 13:15–13:45 = 30 min, net 8h).
 */
function extractTimeRange(text: string): ExtractedTimeInfo {
  const norm = normalizeTimeTokens(text);

  // Cas horaire coupé : 2 plages horaires distinctes dans la même cellule
  const pairRx = /(\d{1,2}(?:[hH:]\d{2}|[hH]))\s*[-–]\s*(\d{1,2}(?:[hH:]\d{2}|[hH]))/g;
  const segments: Array<{ s: number; e: number }> = [];
  let match: RegExpExecArray | null;
  while ((match = pairRx.exec(norm)) !== null) {
    const sMin = parseTimeToMinutes(match[1]);
    const eMin = parseTimeToMinutes(match[2]);
    if (sMin !== null && eMin !== null && sMin >= 0 && sMin < 1440 && eMin >= 0 && eMin <= 1440) {
      let dur = eMin - sMin;
      if (dur <= 0) dur += 1440;
      if (dur <= 18 * 60) {
        segments.push({ s: sMin, e: eMin });
      }
    }
  }

  if (segments.length >= 2) {
    const first = segments[0];
    const second = segments[1];
    let grossMin = second.e - first.s;
    if (grossMin <= 0) grossMin += 1440;
    let pauseMin = second.s - first.e;
    if (pauseMin < 0) pauseMin += 1440;
    // Ignorer si pause absurde > 6h
    if (pauseMin >= 0 && pauseMin <= 6 * 60) {
      const seg1 = first.e >= first.s ? first.e - first.s : first.e + 1440 - first.s;
      const seg2 = second.e >= second.s ? second.e - second.s : second.e + 1440 - second.s;
      return {
        startTime: formatTimeMinutes(first.s),
        endTime: formatTimeMinutes(second.e),
        pauseStart: pauseMin > 0 ? formatTimeMinutes(first.e) : undefined,
        pauseEnd: pauseMin > 0 ? formatTimeMinutes(second.s) : undefined,
        pauseMinutes: pauseMin > 0 ? pauseMin : undefined,
        grossHours: Math.round((grossMin / 60) * 100) / 100,
        netHours: Math.round(((seg1 + seg2) / 60) * 100) / 100,
        isSplit: true,
      };
    }
  }

  if (segments.length === 1) {
    const seg = segments[0];
    const durMin = seg.e > seg.s ? seg.e - seg.s : seg.e + 1440 - seg.s;
    return {
      startTime: formatTimeMinutes(seg.s),
      endTime: formatTimeMinutes(seg.e),
      grossHours: Math.round((durMin / 60) * 100) / 100,
    };
  }

  return {};
}

function findRuleByCode(code: string, rules: ShiftRule[]): ShiftRule | undefined {
  const u = code.toUpperCase();
  return rules.find((r) => r.code.toUpperCase() === u);
}

function classifyMotif(motif: string): ShiftCategory {
  if (
    motif === 'RH' ||
    motif === 'RE' ||
    motif === 'NT' ||
    motif === 'RCF' ||
    motif === 'RJF' ||
    motif === 'REC' ||
    motif === 'JF' ||
    motif === 'R'
  ) {
    return 'rest';
  }
  if (
    motif === 'CP' ||
    motif === 'CA' ||
    motif === 'CT' ||
    motif === 'CS' ||
    motif === 'C' ||
    motif === 'RTT' ||
    motif === 'EF' ||
    motif === 'EM'
  ) {
    return 'leave';
  }
  if (motif === 'AM' || motif === 'ABS' || motif === 'MT') {
    return 'absence';
  }
  if (motif === 'F') {
    return 'training';
  }
  if (motif === 'PV') {
    return 'vacant';
  }
  if (motif === 'HS' || motif === 'TR') {
    return 'work';
  }
  return 'unknown';
}

/**
 * Analyse une cellule Excel brute (tous formats réels 2026/2027 :
 * AS_JOUR `M1`/`M2`/`M3`/`U1 M2 AM`, AS_NUIT `T`/`T1`/`T2`/`T3`/`TM`/`TV`/`RE`,
 * IDE_JOUR `7H19H`/`7hH18H`/`9H00 17H00`/`RJF`, IDE_NUIT `MAS`/`MDRE`/`T`,
 * AS_EDUC_MDRA `9h-13h15 13h45-17h30`/`8h30h-21h30`/`7h-17h30 CS`).
 */
export function parseShiftCell(
  raw: string,
  dateKey: string,
  defaultUnit: UnitId,
  rules: ShiftRule[] = DEFAULT_SHIFT_RULES,
  defaultPhase: NetVieGroup = null,
  options?: { isReplacementRow?: boolean; allowNightWords?: boolean }
): DayEntry | null {
  const rawValue = String(raw ?? '').replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim();
  if (!rawValue || rawValue === '-' || rawValue === '—' || rawValue === '.') {
    return null;
  }

  const { core: withoutNote, note } = extractNote(rawValue);
  const pauseExtracted = extractExplicitPause(withoutNote);
  const core = pauseExtracted.rest;

  const prefixUnit = detectUnitPrefix(core);
  const explicitTimes = extractTimeRange(core);
  const shiftToken = detectShiftCodeToken(core, rules, Boolean(options?.allowNightWords));
  const motifToken = detectMotifToken(core);
  const hasSup = /(?:\/|\s+)SUP\b/i.test(core);
  const effectiveMotifToken = motifToken ?? (hasSup ? 'HS' : null);

  const nightUnit = shiftToken?.isNightCode ? NIGHT_SHIFT_UNIT_MAP[shiftToken.code] : undefined;
  const unit = prefixUnit ?? nightUnit ?? defaultUnit;
  const netVieGroup = shiftToken?.inlineGroup ?? detectNetVieGroup(core, defaultPhase);
  const isReplacement = Boolean(options?.isReplacementRow || prefixUnit);

  // Cas 1 : Code poste réel M1/M2/M3/M5, N1/N2, ou Nuit T/T1/T2/T3/TM/TV/MAS/MDRE/MDRA/REPIT/INTERNAT
  if (shiftToken) {
    const baseRule = findRuleByCode(shiftToken.code, rules);
    const motifCat = effectiveMotifToken ? classifyMotif(effectiveMotifToken) : null;
    const motifLabel = effectiveMotifToken ? MOTIF_LABELS[effectiveMotifToken] ?? effectiveMotifToken : undefined;

    const startTime = explicitTimes.startTime ?? baseRule?.startTime ?? undefined;
    const endTime = explicitTimes.endTime ?? baseRule?.endTime ?? undefined;
    const grossHours = explicitTimes.grossHours ?? baseRule?.grossHours ?? 0;

    let pauseStart = pauseExtracted.pauseStart ?? explicitTimes.pauseStart ?? baseRule?.pauseStart ?? '';
    let pauseEnd = pauseExtracted.pauseEnd ?? explicitTimes.pauseEnd ?? baseRule?.pauseEnd ?? '';
    const pauseMinutes = pauseExtracted.pauseMinutes ?? explicitTimes.pauseMinutes ?? baseRule?.pauseMinutes ?? 0;
    let pauseStaggered = false;

    if (
      !pauseExtracted.pauseStart &&
      !explicitTimes.pauseStart &&
      netVieGroup === 'B' &&
      pauseStart &&
      pauseEnd &&
      baseRule?.groupBPauseOffsetMinutes &&
      baseRule.groupBPauseOffsetMinutes > 0
    ) {
      const shifted = shiftTimeRange(pauseStart, pauseEnd, baseRule.groupBPauseOffsetMinutes);
      pauseStart = shifted.start;
      pauseEnd = shifted.end;
      pauseStaggered = true;
    }

    const workNetHours =
      explicitTimes.netHours !== undefined
        ? explicitTimes.netHours
        : baseRule?.netHours && !pauseExtracted.pauseMinutes && !explicitTimes.grossHours
        ? baseRule.netHours
        : grossHours > 0
        ? Math.max(0, Math.round((grossHours - pauseMinutes / 60) * 100) / 100)
        : 0;

    // Règle métier VACATAIRE : actif en remplacement
    if (options?.isReplacementRow) {
      const shiftCode = effectiveMotifToken ? `${shiftToken.code} ${effectiveMotifToken}` : shiftToken.code;
      const replacementReason =
        motifLabel && effectiveMotifToken !== 'HS' ? motifLabel : undefined;
      return {
        date: dateKey,
        rawValue,
        category: 'work',
        shiftCode,
        baseShiftCode: shiftToken.code,
        motifCode: effectiveMotifToken ?? undefined,
        motifLabel,
        replacementReason,
        isGreyedOut: false,
        label: motifLabel
          ? `${baseRule?.label ?? shiftToken.code} · Remplacement (${motifLabel})`
          : `${baseRule?.label ?? shiftToken.code} · Remplacement`,
        startTime: startTime || undefined,
        endTime: endTime || undefined,
        pauseStart: pauseStart || undefined,
        pauseEnd: pauseEnd || undefined,
        pauseMinutes: pauseMinutes || undefined,
        netHours: workNetHours,
        grossHours,
        unit,
        netVieGroup: shiftToken.code === 'M5' || shiftToken.isNightCode ? null : netVieGroup,
        pauseStaggeredWithBinome: pauseStaggered,
        isReplacement: true,
        note,
      };
    }

    // Règle métier TITULAIRE : absence / congé / repos / formation / MT / PV -> horaire conservé EN GRIS
    if (
      effectiveMotifToken &&
      motifCat &&
      (motifCat === 'leave' ||
        motifCat === 'absence' ||
        motifCat === 'rest' ||
        motifCat === 'vacant' ||
        motifCat === 'training')
    ) {
      return {
        date: dateKey,
        rawValue,
        category: motifCat,
        shiftCode: `${shiftToken.code} ${effectiveMotifToken}`,
        baseShiftCode: shiftToken.code,
        motifCode: effectiveMotifToken,
        motifLabel,
        isGreyedOut: true,
        label: motifLabel || effectiveMotifToken,
        startTime: startTime || undefined,
        endTime: endTime || undefined,
        pauseStart: pauseStart || undefined,
        pauseEnd: pauseEnd || undefined,
        pauseMinutes: pauseMinutes || undefined,
        unit,
        netVieGroup: null,
        netHours: motifCat === 'training' ? workNetHours : 0,
        grossHours: motifCat === 'training' ? grossHours : 0,
        isReplacement,
        note,
      };
    }

    const shiftCode = effectiveMotifToken ? `${shiftToken.code} ${effectiveMotifToken}` : shiftToken.code;
    const label = motifLabel
      ? `${baseRule?.label ?? shiftToken.code} · ${motifLabel}`
      : baseRule?.label ?? `Poste ${shiftToken.code}`;

    return {
      date: dateKey,
      rawValue,
      category: 'work',
      shiftCode,
      baseShiftCode: shiftToken.code,
      motifCode: effectiveMotifToken ?? undefined,
      motifLabel,
      isGreyedOut: false,
      label,
      startTime: startTime || undefined,
      endTime: endTime || undefined,
      pauseStart: pauseStart || undefined,
      pauseEnd: pauseEnd || undefined,
      pauseMinutes: pauseMinutes || undefined,
      netHours: workNetHours,
      grossHours,
      unit,
      netVieGroup: shiftToken.code === 'M5' || shiftToken.isNightCode ? null : netVieGroup,
      pauseStaggeredWithBinome: pauseStaggered,
      isReplacement,
      note,
    };
  }

  // Cas 2 : Plage horaire explicite (simple ou coupée, avec ou sans motif ex: "9h30-20h RCF", "7h-17h30 CS", "8h-16h F")
  if (explicitTimes.startTime && explicitTimes.endTime && explicitTimes.grossHours) {
    const matchedByTimes = rules.find(
      (r) => r.startTime === explicitTimes.startTime && r.endTime === explicitTimes.endTime
    );
    const mdraRule = !explicitTimes.isSplit
      ? MDRA_TIME_PAUSE_RULES.find(
          (r) => r.startTime === explicitTimes.startTime && r.endTime === explicitTimes.endTime
        )
      : undefined;

    const pauseStart =
      pauseExtracted.pauseStart ?? explicitTimes.pauseStart ?? matchedByTimes?.pauseStart ?? '';
    const pauseEnd =
      pauseExtracted.pauseEnd ?? explicitTimes.pauseEnd ?? matchedByTimes?.pauseEnd ?? '';
    const pauseMinutes =
      pauseExtracted.pauseMinutes ??
      explicitTimes.pauseMinutes ??
      mdraRule?.pauseMinutes ??
      matchedByTimes?.pauseMinutes ??
      0;

    const workNetHours =
      explicitTimes.netHours !== undefined
        ? explicitTimes.netHours
        : mdraRule && !pauseExtracted.pauseMinutes
        ? mdraRule.netHours
        : matchedByTimes?.netHours && !pauseExtracted.pauseMinutes
        ? matchedByTimes.netHours
        : Math.max(0, Math.round((explicitTimes.grossHours - pauseMinutes / 60) * 100) / 100);

    const compactLabel = `${explicitTimes.startTime.replace(':00', 'h').replace(':', 'h')}-${explicitTimes.endTime.replace(':00', 'h').replace(':', 'h')}`;
    const baseCode = matchedByTimes?.code ?? compactLabel;
    const motifCat = effectiveMotifToken ? classifyMotif(effectiveMotifToken) : null;
    const motifLabel = effectiveMotifToken ? MOTIF_LABELS[effectiveMotifToken] ?? effectiveMotifToken : undefined;

    if (options?.isReplacementRow && effectiveMotifToken) {
      return {
        date: dateKey,
        rawValue,
        category: 'work',
        shiftCode: `${baseCode} ${effectiveMotifToken}`,
        baseShiftCode: baseCode,
        motifCode: effectiveMotifToken,
        motifLabel,
        replacementReason: effectiveMotifToken !== 'HS' ? motifLabel : undefined,
        isGreyedOut: false,
        label: motifLabel ? `Remplacement (${motifLabel})` : 'Remplacement',
        startTime: explicitTimes.startTime,
        endTime: explicitTimes.endTime,
        pauseStart: pauseStart || undefined,
        pauseEnd: pauseEnd || undefined,
        pauseMinutes: pauseMinutes || undefined,
        netHours: workNetHours,
        grossHours: explicitTimes.grossHours,
        unit,
        netVieGroup: null,
        isReplacement: true,
        note,
      };
    }

    if (
      effectiveMotifToken &&
      motifCat &&
      (motifCat === 'leave' ||
        motifCat === 'absence' ||
        motifCat === 'rest' ||
        motifCat === 'vacant' ||
        motifCat === 'training')
    ) {
      return {
        date: dateKey,
        rawValue,
        category: motifCat,
        shiftCode: `${baseCode} ${effectiveMotifToken}`,
        baseShiftCode: baseCode,
        motifCode: effectiveMotifToken,
        motifLabel,
        isGreyedOut: true,
        label: motifLabel || effectiveMotifToken,
        startTime: explicitTimes.startTime,
        endTime: explicitTimes.endTime,
        pauseStart: pauseStart || undefined,
        pauseEnd: pauseEnd || undefined,
        pauseMinutes: pauseMinutes || undefined,
        netHours: motifCat === 'training' ? workNetHours : 0,
        grossHours: motifCat === 'training' ? explicitTimes.grossHours : 0,
        unit,
        netVieGroup: null,
        isReplacement,
        note,
      };
    }

    return {
      date: dateKey,
      rawValue,
      category: matchedByTimes?.category ?? 'work',
      shiftCode: effectiveMotifToken ? `${baseCode} ${effectiveMotifToken}` : baseCode,
      baseShiftCode: baseCode,
      motifCode: effectiveMotifToken ?? undefined,
      motifLabel,
      isGreyedOut: false,
      label: explicitTimes.isSplit
        ? 'Horaire coupé'
        : matchedByTimes?.label ?? 'Poste',
      startTime: explicitTimes.startTime,
      endTime: explicitTimes.endTime,
      pauseStart: pauseStart || undefined,
      pauseEnd: pauseEnd || undefined,
      pauseMinutes: pauseMinutes || undefined,
      netHours: workNetHours,
      grossHours: explicitTimes.grossHours,
      unit,
      netVieGroup: null,
      isReplacement,
      note,
    };
  }

  // Cas 3 : Motif seul (RH, RE, NT, CP, CA, CS, C, AM, ABS, MT, RCF, RJF, F, EF, EM, PV, HS, TR, NP)
  if (effectiveMotifToken) {
    const rule = findRuleByCode(effectiveMotifToken, rules);
    const cat = rule?.category ?? classifyMotif(effectiveMotifToken);
    return {
      date: dateKey,
      rawValue,
      category: effectiveMotifToken === 'MT' ? 'absence' : cat,
      shiftCode: effectiveMotifToken,
      motifCode: effectiveMotifToken,
      motifLabel: MOTIF_LABELS[effectiveMotifToken] ?? rule?.label ?? effectiveMotifToken,
      isGreyedOut: effectiveMotifToken === 'MT' ? true : undefined,
      label: rule?.label ?? MOTIF_LABELS[effectiveMotifToken] ?? effectiveMotifToken,
      unit,
      netVieGroup: null,
      netHours: effectiveMotifToken === 'MT' ? 0 : rule?.netHours ?? 0,
      grossHours: effectiveMotifToken === 'MT' ? 0 : rule?.grossHours ?? 0,
      isReplacement,
      note,
    };
  }

  // Fallback inconnu conservé tel quel
  return {
    date: dateKey,
    rawValue,
    category: 'unknown',
    shiftCode: core.slice(0, 12),
    label: core,
    unit,
    netVieGroup: null,
    netHours: 0,
    grossHours: 0,
    isReplacement,
    note,
  };
}

function splitName(fullName: string): { firstName: string; lastName: string } {
  const cleaned = fullName.replace(/\s+(?:CDD|PV|STAGIAIRE)$/i, '').trim();
  const parts = cleaned.split(/\s+/);
  if (parts.length <= 1) {
    return { firstName: cleaned || fullName.trim(), lastName: '' };
  }
  return {
    firstName: parts[0],
    lastName: parts.slice(1).join(' '),
  };
}

function extractDayNumberFromHeaderCell(value: unknown): number | null {
  if (typeof value === 'number' && Number.isInteger(value) && value >= 1 && value <= 31) {
    return value;
  }
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.getDate();
  }
  if (typeof value === 'string') {
    const s = value.trim();
    if (/^\d{1,2}$/.test(s)) {
      const n = Number(s);
      if (n >= 1 && n <= 31) return n;
    }
    const prefix = s.match(/^(?:[a-zÀ-ÿ]+\.?\s*)?(\d{1,2})(?:er|\/\d{1,2})?$/i);
    if (prefix) {
      const n = Number(prefix[1]);
      if (n >= 1 && n <= 31) return n;
    }
  }
  return null;
}

interface DayColDef {
  colIdx: number;
  day: number;
  monthOffset: number; // 0 = mois courant, 1 = mois suivant (ex. IDE_NUIT 2026 Janv : 5..31 puis 1er)
}

function detectHeaderRowAndDayCols(
  rows: unknown[][],
  headerRowOverride?: number | null
): { headerRowIdx: number; dayColumns: DayColDef[] } | null {
  const scanIndices =
    headerRowOverride && headerRowOverride >= 1
      ? [headerRowOverride - 1]
      : rows.slice(0, Math.min(25, rows.length)).map((_, i) => i);

  let best: { headerRowIdx: number; dayColumns: DayColDef[] } | null = null;

  for (const r of scanIndices) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;
    const dayColumns: DayColDef[] = [];
    const seenKeys = new Set<string>();
    let maxSeen = 0;
    let wrappedToNextMonth = false;

    for (let c = 0; c < row.length; c++) {
      const day = extractDayNumberFromHeaderCell(row[c]);
      if (day === null) continue;
      if (!wrappedToNextMonth && maxSeen >= 28 && day <= 7) {
        wrappedToNextMonth = true;
      }
      const monthOffset = wrappedToNextMonth ? 1 : 0;
      const key = `${monthOffset}:${day}`;
      if (!seenKeys.has(key)) {
        seenKeys.add(key);
        dayColumns.push({ colIdx: c, day, monthOffset });
        if (!wrappedToNextMonth && day > maxSeen) maxSeen = day;
      }
    }

    if (dayColumns.length >= 14 && (!best || dayColumns.length > best.dayColumns.length)) {
      best = { headerRowIdx: r, dayColumns };
    }
  }

  return best;
}

interface DetectedColumns {
  phaseCol: number | null;
  nameCol: number;
  roleCol: number | null;
  distribMedocsCol: number | null;
  unitCol: number | null;
  dataStartRowIdx: number;
}

function looksLikePersonLabel(val: string): boolean {
  const norm = normalizeText(val);
  if (!norm || norm.length < 2) return false;
  if (/^\d+$/.test(norm)) return false;
  if (/^(oui|non|x|a|b|as|amp|aes|ide|aet|fonct|distrib medocs|pause|phase)$/.test(norm)) return false;
  return /[a-z]{2,}/.test(norm);
}

function detectColumnsForSheet(
  rows: unknown[][],
  headerRowIdx: number,
  firstDayColIdx: number,
  config: ParserMappingConfig
): DetectedColumns {
  const headerRow = rows[headerRowIdx] || [];
  const nextRow = rows[headerRowIdx + 1] || [];

  let phaseCol: number | null = null;
  let nameCol = config.nameColOverride ? config.nameColOverride - 1 : -1;
  let roleCol: number | null = config.roleColOverride ? config.roleColOverride - 1 : null;
  let distribMedocsCol: number | null = null;
  let unitCol: number | null = config.unitColOverride ? config.unitColOverride - 1 : null;
  const ignoredCols = new Set<number>();

  const nextRowText = normalizeText(
    nextRow.slice(0, firstDayColIdx).map((v) => String(v ?? '')).join(' ')
  );
  const nextRowDayLetters = nextRow
    .slice(firstDayColIdx, firstDayColIdx + 10)
    .map((v) => String(v ?? '').trim().toUpperCase())
    .filter((v) => /^[A-F]$|^(LU|MA|ME|JE|VE|SA|DI|L|M|J|V|S|D)/.test(v));
  const hasSubHeaderRow =
    /pause\s*:?\s*a\/b|phase\s*:?\s*a\/b|^20\d{2}$/.test(nextRowText) ||
    /\b20\d{2}\b/.test(nextRowText) ||
    nextRowDayLetters.length >= 4;

  for (let c = 0; c < firstDayColIdx; c++) {
    const label = normalizeText(String(headerRow[c] ?? ''));
    const subLabel = normalizeText(String(nextRow[c] ?? ''));
    if (roleCol === null && /(fonct|fonction|poste|metier|role|qualif)/.test(label)) {
      roleCol = c;
      ignoredCols.add(c);
    }
    if (distribMedocsCol === null && /(distrib|medoc|medic)/.test(label)) {
      distribMedocsCol = c;
      ignoredCols.add(c);
    }
    if (unitCol === null && /(unite|maison|secteur|service|pole)/.test(label)) {
      unitCol = c;
      ignoredCols.add(c);
    }
    if (/\baet\b/.test(label)) {
      ignoredCols.add(c);
    }
    if (nameCol < 0 && /(nom|prenom|salarie|professionnel|agent|equipe|intervenant)/.test(label)) {
      nameCol = c;
    }
    if (phaseCol === null && /(pause\s*:?\s*a\/b|phase\s*:?\s*a\/b|\ba\/b\b)/.test(`${label} ${subLabel}`)) {
      phaseCol = c;
      ignoredCols.add(c);
    }
  }

  // Détection intelligente de la colonne des noms (gère dynamiquement A vs E selon les mois)
  if (nameCol < 0) {
    let bestCol = 0;
    let bestScore = -1;
    const sampleEnd = Math.min(rows.length, headerRowIdx + 60);
    for (let c = 0; c < firstDayColIdx; c++) {
      if (ignoredCols.has(c)) continue;
      let score = 0;
      for (let r = headerRowIdx + (hasSubHeaderRow ? 2 : 1); r < sampleEnd; r++) {
        const raw = String(rows[r]?.[c] ?? '').trim();
        if (looksLikePersonLabel(raw)) score += 1;
      }
      if (score > bestScore) {
        bestScore = score;
        bestCol = c;
      }
    }
    if (bestScore > 0) {
      nameCol = bestCol;
    } else if (firstDayColIdx >= 8) {
      nameCol = 4;
    } else {
      nameCol = 0;
    }
  }

  if (phaseCol !== null && phaseCol < nameCol - 1 && nameCol >= 1) {
    phaseCol = nameCol - 1;
  }

  return {
    phaseCol,
    nameCol,
    roleCol,
    distribMedocsCol,
    unitCol,
    dataStartRowIdx: headerRowIdx + (hasSubHeaderRow ? 2 : 1),
  };
}

/**
 * Lit les horaires M1/M2/M3 ET leurs pauses éventuellement inscrits dans les 4 premières lignes d'un onglet AS_JOUR
 * Ex. MAI 2026 : "Planning AS/AES M1 07h-18h ; M2: 08h30-19h30; M3: 10h30-21h30 Pause-déjeuner: M1: 11h00-12h00; M2:13h30 - 14h30 M3: 15h-16h"
 * Ex. DEC 2026 / 2027 : "Planning M1 07h-16h ; M2: 08h-20h; M3: 9h30-21h30 Pause: M1: 11h30-12h30; M2a:13h-14h; M2b et M3: 13h30-14h30"
 */
export function applyBannerShiftOverrides(rows: unknown[][], baseRules: ShiftRule[]): ShiftRule[] {
  const banner = rows
    .slice(0, 5)
    .flat()
    .map((v) => String(v ?? ''))
    .join(' ')
    .replace(/\s+/g, ' ')
    .trim();

  // Séparer impérativement la partie "horaires" (avant "Pause") de la partie "pauses" (après "Pause")
  // afin que M1: 11h30-12h30 (pause) n'écrase JAMAIS M1: 07h-16h (horaire de travail) !
  const pauseSplit = banner.split(/\bpause(?:\s*[-–]?\s*d[eé]jeuner)?\s*:/i);
  const workPart = pauseSplit[0] || '';
  const pausePart = pauseSplit.slice(1).join(' ') || '';

  const workRx = /\b(M[123])\s*[:=]?\s*(\d{1,2}[hH:]\d{0,2})\s*[-–]\s*(\d{1,2}[hH:]\d{0,2})/g;
  const overrides = new Map<string, { startTime: string; endTime: string; grossHours: number }>();
  let m: RegExpExecArray | null;
  while ((m = workRx.exec(workPart)) !== null) {
    const code = m[1].toUpperCase();
    if (overrides.has(code)) continue;
    const sMin = parseTimeToMinutes(m[2]);
    const eMin = parseTimeToMinutes(m[3]);
    if (sMin !== null && eMin !== null && eMin > sMin && eMin - sMin >= 6 * 60) {
      overrides.set(code, {
        startTime: formatTimeMinutes(sMin),
        endTime: formatTimeMinutes(eMin),
        grossHours: Math.round(((eMin - sMin) / 60) * 100) / 100,
      });
    }
  }

  // Parser optionnellement les pauses exactes du bandeau (ex: "M1: 11h00-12h00; M2:13h30 - 14h30 M3: 15h-16h")
  const pauseOverrides = new Map<string, { pauseStart: string; pauseEnd: string; pauseMinutes: number }>();
  if (pausePart) {
    const pauseRx = /\b(M[123](?:[abAB])?)(?:\s+et\s+(M[123](?:[abAB])?))?\s*[:=]?\s*(\d{1,2}[hH:]\d{0,2})\s*[-–]\s*(\d{1,2}[hH:]\d{0,2})/g;
    let pm: RegExpExecArray | null;
    while ((pm = pauseRx.exec(pausePart)) !== null) {
      const sMin = parseTimeToMinutes(pm[3]);
      const eMin = parseTimeToMinutes(pm[4]);
      if (sMin === null || eMin === null || eMin <= sMin) continue;
      const dur = eMin - sMin;
      if (dur > 3 * 60) continue;
      const info = {
        pauseStart: formatTimeMinutes(sMin),
        pauseEnd: formatTimeMinutes(eMin),
        pauseMinutes: dur,
      };
      const targets = [pm[1], pm[2]].filter(Boolean) as string[];
      for (const t of targets) {
        const key = t.toUpperCase();
        // Pour M2a -> M2 base pause, pour M2b -> ignoré (géré par groupBPauseOffsetMinutes: 30)
        const mapped = key === 'M2A' ? 'M2' : key === 'M2B' ? '' : key;
        if (mapped && !pauseOverrides.has(mapped)) {
          pauseOverrides.set(mapped, info);
        }
      }
    }
  }

  if (overrides.size === 0 && pauseOverrides.size === 0) return baseRules;
  return baseRules.map((r) => {
    const code = r.code.toUpperCase();
    const ov = overrides.get(code);
    const pov = pauseOverrides.get(code);
    if (!ov && !pov) return r;
    const startTime = ov?.startTime ?? r.startTime;
    const endTime = ov?.endTime ?? r.endTime;
    const grossHours = ov?.grossHours ?? r.grossHours;
    const pauseStart = pov?.pauseStart ?? r.pauseStart;
    const pauseEnd = pov?.pauseEnd ?? r.pauseEnd;
    const pauseMinutes = pov?.pauseMinutes ?? r.pauseMinutes ?? 60;
    return {
      ...r,
      startTime,
      endTime,
      grossHours,
      pauseStart,
      pauseEnd,
      pauseMinutes,
      netHours: Math.max(0, Math.round((grossHours - pauseMinutes / 60) * 100) / 100),
    };
  });
}

function detectRowUnitFromColor(sheet: XLSX.WorkSheet, rowIdx: number, colIdx: number): UnitId | null {
  const addr = XLSX.utils.encode_cell({ r: rowIdx, c: colIdx });
  const cell = sheet[addr] as { s?: { fgColor?: { rgb?: string }; start?: { rgb?: string } } } | undefined;
  const rgb = (cell?.s?.fgColor?.rgb || cell?.s?.start?.rgb || '').toUpperCase().replace(/^FF/, '');
  if (rgb.length !== 6) return null;

  const r = parseInt(rgb.slice(0, 2), 16);
  const g = parseInt(rgb.slice(2, 4), 16);
  const b = parseInt(rgb.slice(4, 6), 16);
  if (r > 235 && g > 235 && b > 235) return null;
  if (Math.abs(r - g) < 12 && Math.abs(g - b) < 12) return null;

  if (b > r + 25 && b > 170) return 'U1';
  if (r > 200 && g > 120 && g < 220 && b < 150) return 'U2';
  if (g > r + 15 && g > b + 15) return 'U3';
  return null;
}

function isPlaceholderName(normName: string): boolean {
  return (
    normName === 'cdd' ||
    normName === 'stagiaire' ||
    normName === 'stagiaires' ||
    normName === 'poste vacant' ||
    normName === 'poste_vacant' ||
    normName === 'nom' ||
    normName === 'prenom' ||
    normName === 'as/aes jour' ||
    normName === 'fonct' ||
    normName === 'distrib medocs' ||
    /^\d{4}$/.test(normName) ||
    /^(janvier|fevrier|mars|avril|mai|juin|juillet|aout|septembre|octobre|novembre|decembre)$/.test(normName) ||
    normName.startsWith('total') ||
    normName.startsWith('effectif') ||
    normName.startsWith('legende') ||
    normName.startsWith('remarque') ||
    normName.startsWith('planning ') ||
    normName.startsWith('ide jour') ||
    normName.startsWith('ide nuit')
  );
}

function getDefaultUnitForDispositif(dispositif: DispositifId): UnitId {
  if (dispositif === 'AS_NUIT' || dispositif === 'IDE_NUIT') return 'NUIT';
  if (dispositif === 'IDE_JOUR') return 'IDE';
  if (dispositif === 'AS_EDUC_MDRA') return 'MDRA';
  if (dispositif === 'ASR_ASL') return 'ASR_ASL';
  return 'U1';
}

function getDefaultRoleForDispositif(dispositif: DispositifId, isVacataire: boolean, inEducSection: boolean): string {
  if (isVacataire) return 'Vacataire / Remplacement';
  if (inEducSection) return 'Éducateur';
  if (dispositif === 'AS_NUIT') return 'AS Nuit';
  if (dispositif === 'IDE_JOUR') return 'IDE';
  if (dispositif === 'IDE_NUIT') return 'IDE Nuit';
  if (dispositif === 'AS_EDUC_MDRA') return 'AS / Éduc MDRA';
  if (dispositif === 'ASR_ASL') return 'ASR / ASL';
  return 'AS / AES';
}

function normalizeProDisplayName(rawName: string, dispositif: DispositifId): string {
  if (dispositif === 'IDE_JOUR' || dispositif === 'IDE_NUIT') {
    return rawName.replace(/^IDE\s*\d+\s+/i, '').trim() || rawName;
  }
  return rawName;
}

/**
 * Parse un classeur Excel (.xlsx, .xls, .csv) — compatible avec les 6 dispositifs et
 * les variations de format 2026 vs 2027 (colonnes dynamiques, onglets masqués/anciens,
 * horaires de nuit `T/T1/T2/T3/TM/TV/MAS/MDRE`, horaires coupés MDRA, fautes de frappe IDE).
 */
export function parseWorkbookArrayBuffer(
  buffer: ArrayBuffer,
  options: {
    sourceId: string;
    title: string;
    origin: 'excel' | 'sharepoint';
    year?: number;
    dispositif?: DispositifId;
    planningKey?: string;
    rules?: ShiftRule[];
    mapping?: ParserMappingConfig;
    equityEnabled?: boolean;
  }
): PlanningDataset {
  const resolvedDispositif =
    options.dispositif || inferDispositifFromText(options.title) || 'AS_JOUR';
  const fallbackYear = options.year ?? options.mapping?.defaultYear ?? new Date().getFullYear();
  const resolvedPlanningKey =
    options.planningKey || buildPlanningKey(resolvedDispositif, fallbackYear);
  const baseRules = getEffectiveShiftRulesForPlanning(
    options.rules ?? DEFAULT_SHIFT_RULES,
    resolvedDispositif,
    fallbackYear
  );
  const mapping = options.mapping ?? DEFAULT_MAPPING_CONFIG;
  const isNightDispositif =
    resolvedDispositif === 'AS_NUIT' || resolvedDispositif === 'IDE_NUIT';
  const trustFonctAndMedocs =
    resolvedDispositif === 'AS_JOUR' || resolvedDispositif === 'AS_EDUC_MDRA';

  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true, cellStyles: true });
  const sheetNames = workbook.SheetNames;
  if (!sheetNames || sheetNames.length === 0) {
    throw new Error('Le fichier Excel ne contient aucun onglet lisible.');
  }

  // Filtrer les onglets masqués et les doublons "ancienne version" lorsqu'une version actualisée existe
  const hiddenFlags = new Map<string, boolean>();
  (workbook.Workbook?.Sheets || []).forEach((meta, idx) => {
    const nm = sheetNames[idx];
    if (nm && meta && (meta.Hidden === 1 || meta.Hidden === 2)) {
      hiddenFlags.set(nm, true);
    }
  });

  const candidateSheets: Array<{ name: string; month: number; year: number | null; isOld: boolean; isSpecialized: boolean }> = [];
  for (const name of sheetNames) {
    if (hiddenFlags.get(name)) continue;
    const detected = detectMonthFromSheetName(name);
    let month = detected.month;
    if (!month) {
      if (sheetNames.length === 1) {
        month = new Date().getMonth() + 1;
      } else {
        continue;
      }
    }
    const norm = normalizeText(name);
    candidateSheets.push({
      name,
      month,
      year: detected.year,
      isOld: isOldVersionSheetName(name),
      isSpecialized: /\bmdra\b/.test(norm),
    });
  }

  const monthsWithModernTab = new Set(
    candidateSheets.filter((s) => !s.isOld).map((s) => s.month)
  );
  const orderedSheets = candidateSheets
    .filter((s) => !(s.isOld && monthsWithModernTab.has(s.month)))
    // Traiter les onglets généraux après les anciens/spécialisés pour privilégier les versions complètes
    .sort((a, b) => a.month - b.month || Number(b.isSpecialized) - Number(a.isSpecialized));

  const proMap = new Map<string, Professional>();
  const availableMonthsSet = new Set<number>();
  let parsedAnySheet = false;

  for (const sheetMeta of orderedSheets) {
    const { name: sheetName, month } = sheetMeta;
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, raw: true, defval: '' });
    if (rows.length < 2) continue;

    const headerInfo = detectHeaderRowAndDayCols(rows, mapping.headerRowOverride);
    if (!headerInfo) continue;

    const { headerRowIdx, dayColumns } = headerInfo;
    const firstDayCol = Math.min(...dayColumns.map((d) => d.colIdx));
    const cols = detectColumnsForSheet(rows, headerRowIdx, firstDayCol, mapping);

    // Horaires dynamiques depuis le bandeau uniquement pour AS_JOUR (évite la pollution d'un modèle copié-collé)
    const sheetRules =
      resolvedDispositif === 'AS_JOUR'
        ? applyBannerShiftOverrides(rows, baseRules)
        : baseRules;

    // L'année demandée sur la source prime sauf si l'onglet contient explicitement une année plausible
    let sheetYear = fallbackYear;
    if (sheetMeta.year && Math.abs(sheetMeta.year - fallbackYear) <= 1) {
      sheetYear = sheetMeta.year;
    }

    let currentUnitIndex = 0;
    let currentBannerUnit: UnitId | null = null;
    let inReplacementsSection = false;
    let inEducSection = false;
    let sawContentInCurrentBlock = false;
    let sheetHasRows = false;

    for (let r = cols.dataStartRowIdx; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;

      const rawName = String(row[cols.nameCol] ?? '').replace(/\s+/g, ' ').trim();
      const rowJoined = row
        .slice(0, firstDayCol + 3)
        .map((v) => String(v ?? '').trim())
        .join(' ');
      const normJoined = normalizeText(rowJoined);
      const dayVals = dayColumns
        .map((dc) => String(row[dc.colIdx] ?? '').replace(/[\r\n]+/g, ' ').trim())
        .filter((v) => v !== '');
      const nonEmptyDayCells = dayVals.length;

      // Ignorer les lignes d'en-tête répétées dans les jours : jours de la semaine (Lu/Ma/Me...), numéros (1..31), ou lettres de cycle (A..F)
      if (nonEmptyDayCells >= 10) {
        const weekdayHits = dayVals.filter((v) =>
          /^(lu|ma|me|je|ve|sa|di|lun|mar|mer|jeu|ven|sam|dim)\.?$/i.test(v)
        ).length;
        const dayNumHits = dayVals.filter((v) => /^\d{1,2}(?:er)?$/i.test(v)).length;
        const cycleHits = dayVals.filter((v) => /^[A-E]$/i.test(v)).length;
        if (
          weekdayHits >= Math.max(8, nonEmptyDayCells * 0.6) ||
          dayNumHits >= Math.max(10, nonEmptyDayCells * 0.6) ||
          cycleHits >= Math.max(10, nonEmptyDayCells * 0.7)
        ) {
          continue;
        }
      }

      // Bannière "Remplacements" / "Vacataires"
      if (nonEmptyDayCells <= 2 && /(remplacements?|dispos\s*vac|^vacataires?$)/.test(normalizeText(rawName))) {
        inReplacementsSection = true;
        inEducSection = false;
        sawContentInCurrentBlock = false;
        continue;
      }
      if (nonEmptyDayCells === 0 && /(remplacements?\s+remplacements?|dispos\s*vac)/.test(normJoined)) {
        inReplacementsSection = true;
        inEducSection = false;
        sawContentInCurrentBlock = false;
        continue;
      }

      // Bannière "Educateurs" (MDRA)
      if (nonEmptyDayCells <= 2 && /^educateurs?$/.test(normalizeText(rawName))) {
        inEducSection = true;
        inReplacementsSection = false;
        continue;
      }

      // Ligne vide = séparateur entre blocs U1/U2/U3 (uniquement pour AS_JOUR)
      if (!rawName && nonEmptyDayCells === 0) {
        if (resolvedDispositif === 'AS_JOUR' && !inReplacementsSection && sawContentInCurrentBlock) {
          currentUnitIndex = Math.min(2, currentUnitIndex + 1);
          sawContentInCurrentBlock = false;
        }
        continue;
      }

      if (!rawName) continue;
      const normName = normalizeText(rawName);

      // Bannières d'unités / sections sans données
      const bannerUnit = nonEmptyDayCells <= 2 ? detectUnitPrefix(rawName) : null;
      if (bannerUnit && /^(unite|u)\s*[123]$/i.test(normName)) {
        currentUnitIndex = bannerUnit === 'U1' ? 0 : bannerUnit === 'U2' ? 1 : 2;
        sawContentInCurrentBlock = false;
        continue;
      }
      if (nonEmptyDayCells <= 2 && /^(mas|mdr|mdra|repit|internat)$/.test(normName)) {
        currentBannerUnit = normName === 'mdr' ? 'MDRA' : normName.toUpperCase();
        inReplacementsSection = false;
        continue;
      }

      // Lignes non-salariés (totaux, effectifs, bannières de titres, commentaires longs)
      if (
        normName === 'a remplacer' ||
        normName === 'hublo' ||
        normName === 'as/aes jour' ||
        normName.length > 48 ||
        /[=]|https?:\/\//i.test(rawName) ||
        /^(total|effectif|legende|remarque|planning |ide jour|ide nuit|semaine\b|horaire|note\b|rappel\b|attention\b|merci\b|nombre\b|nb\b|date\b|ferie\b|jour\s*ferie|du\s+\d|au\s+\d|mois\b|annee\b)/.test(normName)
      ) {
        continue;
      }
      if (isPlaceholderName(normName) && nonEmptyDayCells === 0) {
        continue;
      }
      const rawRoleCheck = cols.roleCol !== null ? normalizeText(String(row[cols.roleCol] ?? '')) : '';
      if (rawRoleCheck === 'fonct' || rawRoleCheck === 'fonction') {
        continue;
      }

      // Déterminer l'unité par défaut selon le dispositif
      const explicitColUnit =
        cols.unitCol !== null ? detectUnitPrefix(String(row[cols.unitCol] ?? '')) : null;
      const colorUnit =
        resolvedDispositif === 'AS_JOUR' && !inReplacementsSection
          ? detectRowUnitFromColor(sheet, r, cols.nameCol)
          : null;

      let defaultUnit: UnitId;
      if (inReplacementsSection) {
        defaultUnit = 'VAC';
      } else if (explicitColUnit) {
        defaultUnit = explicitColUnit;
      } else if (resolvedDispositif === 'AS_JOUR') {
        defaultUnit = colorUnit ?? (['U1', 'U2', 'U3'][currentUnitIndex] ?? 'U1');
        sawContentInCurrentBlock = true;
      } else {
        defaultUnit = currentBannerUnit ?? getDefaultUnitForDispositif(resolvedDispositif);
      }

      const rawPhase =
        resolvedDispositif === 'AS_JOUR' && cols.phaseCol !== null
          ? String(row[cols.phaseCol] ?? '').trim().toUpperCase()
          : '';
      const rowPhase: NetVieGroup = rawPhase === 'A' || rawPhase === 'B' ? (rawPhase as 'A' | 'B') : null;

      const rawRole = trustFonctAndMedocs && cols.roleCol !== null ? String(row[cols.roleCol] ?? '').trim() : '';
      const role = rawRole || getDefaultRoleForDispositif(resolvedDispositif, inReplacementsSection, inEducSection);
      const distribRaw =
        trustFonctAndMedocs && cols.distribMedocsCol !== null
          ? normalizeText(String(row[cols.distribMedocsCol] ?? ''))
          : '';
      const distribMedocs = distribRaw === 'oui' || distribRaw === 'x' || distribRaw === '1';

      const cleanedName = normalizeProDisplayName(rawName, resolvedDispositif);
      const isGenericPlaceholder = isPlaceholderName(normalizeText(cleanedName));
      const displayName =
        isGenericPlaceholder && !inReplacementsSection
          ? `${cleanedName} (${defaultUnit})`
          : cleanedName;
      const proKey = normalizeText(displayName).replace(/[^a-z0-9]+/g, '-');
      if (!proKey) continue;

      let pro = proMap.get(proKey);
      if (!pro) {
        const { firstName, lastName } = splitName(cleanedName);
        pro = {
          id: proKey,
          fullName: displayName,
          firstName,
          lastName,
          role,
          defaultUnit,
          defaultPhase: rowPhase,
          isVacataire: inReplacementsSection,
          distribMedocs,
          contractTag: /\bcdd\b/i.test(rawName)
            ? 'CDD'
            : /stagiaire/i.test(rawName)
            ? 'Stagiaire'
            : inReplacementsSection
            ? 'Vacataire'
            : undefined,
          entries: {},
        };
        proMap.set(proKey, pro);
      } else {
        if (rawRole && (!pro.role || pro.role === 'AS / AES')) pro.role = rawRole;
        if (rowPhase && !pro.defaultPhase) pro.defaultPhase = rowPhase;
        if (distribMedocs) pro.distribMedocs = true;
        if (inReplacementsSection) pro.isVacataire = true;
      }

      for (const dc of dayColumns) {
        const cellRaw = row[dc.colIdx];
        if (cellRaw === null || cellRaw === undefined || String(cellRaw).trim() === '') continue;

        const targetMonth = month - 1 + dc.monthOffset;
        const targetYear = targetMonth >= 12 ? sheetYear + 1 : sheetYear;
        const normalizedMonthIdx = targetMonth % 12;
        const maxDay = getDaysInMonth(targetYear, normalizedMonthIdx + 1);
        if (dc.day < 1 || dc.day > maxDay) continue;

        const dt = new Date(targetYear, normalizedMonthIdx, dc.day, 12, 0, 0, 0);
        const dateKey = toDateKey(dt);
        const entry = parseShiftCell(String(cellRaw), dateKey, defaultUnit, sheetRules, rowPhase, {
          isReplacementRow: inReplacementsSection,
          allowNightWords: isNightDispositif,
        });
        if (entry) {
          pro.entries[dateKey] = entry;
          sheetHasRows = true;
        }
      }
    }

    if (sheetHasRows) {
      availableMonthsSet.add(month);
      parsedAnySheet = true;
    }
  }

  const professionals = Array.from(proMap.values()).filter((p) => {
    const entries = Object.values(p.entries);
    if (entries.length === 0) return false;
    // Écarter les lignes purement parasites (uniquement des cellules "unknown" type en-têtes résiduels)
    const hasRecognized = entries.some((e) => e.category !== 'unknown');
    return hasRecognized;
  });
  if (!parsedAnySheet || professionals.length === 0) {
    throw new Error(
      'Aucun professionnel ou onglet mensuel reconnu dans ce fichier. Vérifiez que le classeur contient les onglets mensuels, les noms en lignes et les jours en colonnes, ou ajustez le mapping.'
    );
  }

  const rawDataset: PlanningDataset = {
    sourceId: options.sourceId,
    year: fallbackYear,
    dispositif: resolvedDispositif,
    planningKey: resolvedPlanningKey,
    title: options.title,
    updatedAt: new Date().toISOString(),
    origin: options.origin,
    professionals,
    availableMonths: Array.from(availableMonthsSet).sort((a, b) => a - b),
    sheetNames,
  };
  return applySixWeekEquity(rawDataset, baseRules, options.equityEnabled !== false);
}

/**
 * Génère un fichier Excel (.xlsx) modèle multi-onglets fidèle au format `PLANNING AS JOUR 2027.xlsx`.
 */
export function generateSampleWorkbook(dataset: PlanningDataset): Blob {
  const wb = XLSX.utils.book_new();
  const shortTabNames = ['JAN', 'FEV', 'MARS', 'AVRIL', 'MAI', 'JUIN', 'JUIL', 'AOUT', 'SEPTEMBRE', 'OCT', 'Nov', 'DEC'];
  const months = dataset.availableMonths.length > 0 ? dataset.availableMonths : [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];

  for (const month of months) {
    const dim = getDaysInMonth(dataset.year, month);
    const headerRow: Array<string | number> = [
      '',
      '',
      '',
      '',
      MONTHS_FR[month - 1],
      'FONCT',
      'DISTRIB MEDOCS',
      'AET',
      ...Array.from({ length: dim }, (_, i) => i + 1),
    ];
    const subHeaderRow: Array<string | number> = [
      '',
      '',
      '',
      'Pause : A/B',
      String(dataset.year),
      '',
      '',
      '',
      ...Array.from({ length: dim }, () => 'A'),
    ];

    const aoa: Array<Array<string | number>> = [
      ['', '', '', '', 'Planning M1 07h-16h ; M2: 08h-20h ; M3: 9h30-21h30 | Pause M1 11h30-12h30 ; M2/M3 13h30-14h30'],
      [],
      headerRow,
      subHeaderRow,
    ];

    const units: UnitId[] = ['U1', 'U2', 'U3'];
    for (const unit of units) {
      const pros = dataset.professionals.filter((p) => !p.isVacataire && p.defaultUnit === unit);
      for (const pro of pros) {
        const row: Array<string | number> = [
          '',
          '',
          '',
          pro.defaultPhase ?? '',
          pro.fullName,
          pro.role,
          pro.distribMedocs ? 'OUI' : '',
          '',
        ];
        for (let d = 1; d <= dim; d++) {
          const dt = new Date(dataset.year, month - 1, d, 12, 0, 0, 0);
          const entry = pro.entries[toDateKey(dt)];
          row.push(entry ? entry.rawValue : '');
        }
        aoa.push(row);
      }
      aoa.push([]);
    }

    const vacataires = dataset.professionals.filter((p) => p.isVacataire || p.defaultUnit === 'VAC');
    if (vacataires.length > 0) {
      aoa.push(['', '', '', '', 'Remplacements']);
      for (const pro of vacataires) {
        const row: Array<string | number> = ['', '', '', '', pro.fullName, pro.role, '', ''];
        for (let d = 1; d <= dim; d++) {
          const dt = new Date(dataset.year, month - 1, d, 12, 0, 0, 0);
          const entry = pro.entries[toDateKey(dt)];
          row.push(entry ? entry.rawValue : '');
        }
        aoa.push(row);
      }
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = [
      { wch: 4 },
      { wch: 4 },
      { wch: 4 },
      { wch: 11 },
      { wch: 22 },
      { wch: 12 },
      { wch: 14 },
      { wch: 6 },
      ...Array.from({ length: dim }, () => ({ wch: 11 })),
    ];
    XLSX.utils.book_append_sheet(wb, ws, shortTabNames[month - 1] ?? `M${month}`);
  }

  const out = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  return new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}
