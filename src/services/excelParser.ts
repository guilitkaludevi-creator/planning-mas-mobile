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
  MOTIF_LABELS,
  buildPlanningKey,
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
  if (NON_MONTH_SHEET_NAMES.some((t) => norm === t || norm.startsWith(`${t} `))) {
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

/**
 * Détecte un préfixe d'unité réel (`U1`, `U2`, `U3`, `Unité 1`, `Unité 2`, `Unité 3`).
 * Attention : dans PLANNING AS JOUR 2027.xlsx, `M1`/`M2`/`M3` sont des HORAIRES, pas des unités !
 */
function detectUnitPrefix(text: string): UnitId | null {
  const norm = normalizeText(text);
  const uMatch = norm.match(/\bu\s*([123])\b/i);
  if (uMatch) return `U${uMatch[1]}`;
  const uniteMatch = norm.match(/\bunite\s*([123])\b/i);
  if (uniteMatch) return `U${uniteMatch[1]}`;
  return null;
}

/**
 * Détecte un code poste réel (`M1`, `M2`, `M2a`, `M2b`, `M3`, `M5`, `N1`, `N2` ou règles personnalisées).
 */
function detectShiftCodeToken(
  text: string,
  rules: ShiftRule[] = DEFAULT_SHIFT_RULES
): { code: string; inlineGroup: NetVieGroup } | null {
  const m = text.match(/(?:^|[\s\-_/|(])(M[1235])\s*([ABab])?(?:$|[\s\-_/|)])/);
  if (m) {
    const code = m[1].toUpperCase();
    const inlineGroup = m[2] ? (m[2].toUpperCase() as 'A' | 'B') : null;
    return { code, inlineGroup };
  }
  const workCodes = rules
    .filter((r) => r.category === 'work' && r.code && !/^M[1235]$/i.test(r.code) && !/^(MT|HS|TR)$/i.test(r.code))
    .map((r) => r.code.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
    .sort((a, b) => b.length - a.length);
  if (workCodes.length > 0) {
    const rx = new RegExp(`(?:^|[\\s\\-_/|(])(${workCodes.join('|')})\\s*([ABab])?(?:$|[\\s\\-_/|)])`, 'i');
    const dm = text.match(rx);
    if (dm) {
      return {
        code: dm[1].toUpperCase(),
        inlineGroup: dm[2] ? (dm[2].toUpperCase() as 'A' | 'B') : null,
      };
    }
  }
  return null;
}

/**
 * Extrait un motif d'absence / statut issu de l'onglet `Legende` :
 * ABS, NT, RH, CP, AM, MT, RCF, PV, HS, TR, F, EF, EM, NP (+ CA, CT, RTT, REC, JF)
 */
const MOTIF_PRIORITY_ORDER = [
  'RCF',
  'ABS',
  'RTT',
  'REC',
  'CP',
  'CA',
  'CT',
  'AM',
  'MT',
  'PV',
  'HS',
  'TR',
  'EF',
  'EM',
  'NP',
  'RH',
  'NT',
  'JF',
  'F',
];

function detectMotifToken(text: string): string | null {
  const upper = text.toUpperCase();
  for (const code of MOTIF_PRIORITY_ORDER) {
    const rx = new RegExp(`(?:^|[\\s\\-_/|(])${code}(?:$|[\\s\\-_/|)])`);
    if (rx.test(upper)) return code;
  }
  return null;
}

/**
 * Extrait la mention A ou B (Pause / NetVie) sans faux positifs sur AM, ABS, CA, CP, MT, etc.
 */
function detectNetVieGroup(text: string, fallbackPhase: NetVieGroup = null): NetVieGroup {
  const upper = text.toUpperCase();

  // Motifs explicites : "M2a", "M2b", "M1 A", "Groupe A"
  const attached = upper.match(/\bM[123]([AB])\b/);
  if (attached) return attached[1] as 'A' | 'B';

  const grpWord = upper.match(/\b(?:GROUPE|GRP|GR\.?|PHASE|PAUSE)\s*[:.]?\s*([AB])\b/);
  if (grpWord) return grpWord[1] as 'A' | 'B';

  const cleaned = upper
    .replace(/\b(?:CA|CP|CT|AM|ABS|MAL|AT|CM|MT|EF|EM|RCF|REC|RH|NT|NP|PV|HS|TR|RTT|JF|U[123]|M[1235])\b/g, ' ');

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

function extractExplicitPause(text: string): { pauseStart?: string; pauseEnd?: string; pauseMinutes?: number; rest: string } {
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

function extractTimeRange(text: string): { startTime?: string; endTime?: string; grossHours?: number } {
  const rx = /(\d{1,2}(?:[hH:]\d{2}|[hH]))\s*[-–/]\s*(\d{1,2}(?:[hH:]\d{2}|[hH]))/;
  const m = text.match(rx);
  if (!m) return {};
  const sMin = parseTimeToMinutes(m[1]);
  const eMin = parseTimeToMinutes(m[2]);
  if (sMin === null || eMin === null) return {};
  let durMin = eMin - sMin;
  if (durMin <= 0) durMin += 1440;
  return {
    startTime: formatTimeMinutes(sMin),
    endTime: formatTimeMinutes(eMin),
    grossHours: Math.round((durMin / 60) * 100) / 100,
  };
}

function findRuleByCode(code: string, rules: ShiftRule[]): ShiftRule | undefined {
  const u = code.toUpperCase();
  return rules.find((r) => r.code.toUpperCase() === u);
}

function classifyMotif(motif: string): ShiftCategory {
  if (motif === 'RH' || motif === 'NT' || motif === 'RCF' || motif === 'REC' || motif === 'JF' || motif === 'R') {
    return 'rest';
  }
  if (motif === 'CP' || motif === 'CA' || motif === 'CT' || motif === 'RTT' || motif === 'EF' || motif === 'EM') {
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
 * Analyse une cellule Excel brute (format réel `PLANNING AS JOUR 2027.xlsx` :
 * `M1`, `M2`, `M3`, `M2a`, `M2b`, `M5`, `M1 CP`, `M2 MT`, `M3 AM`, `U1 M1 F`,
 * `U3 M1 RCF`, `U3 M3 PV`, `NT`, `RH`, ou plage horaire explicite).
 */
export function parseShiftCell(
  raw: string,
  dateKey: string,
  defaultUnit: UnitId,
  rules: ShiftRule[] = DEFAULT_SHIFT_RULES,
  defaultPhase: NetVieGroup = null,
  options?: { isReplacementRow?: boolean }
): DayEntry | null {
  const rawValue = String(raw ?? '').replace(/\s+/g, ' ').trim();
  if (!rawValue || rawValue === '-' || rawValue === '—' || rawValue === '.') {
    return null;
  }

  const { core: withoutNote, note } = extractNote(rawValue);
  const pauseExtracted = extractExplicitPause(withoutNote);
  const core = pauseExtracted.rest;

  const prefixUnit = detectUnitPrefix(core);
  const unit = prefixUnit ?? defaultUnit;
  const shiftToken = detectShiftCodeToken(core, rules);
  const motifToken = detectMotifToken(core);
  const explicitTimes = extractTimeRange(core);
  const netVieGroup = shiftToken?.inlineGroup ?? detectNetVieGroup(core, defaultPhase);
  const isReplacement = Boolean(options?.isReplacementRow || prefixUnit);

  // Cas 1 : Code poste réel M1 / M2 / M3 / M5 (seul ou combiné avec un motif ex: "M1 CP", "U3 M1 RCF", "M1 F", "M2 MT")
  if (shiftToken) {
    const baseRule = findRuleByCode(shiftToken.code, rules);
    const motifCat = motifToken ? classifyMotif(motifToken) : null;
    const motifLabel = motifToken ? MOTIF_LABELS[motifToken] ?? motifToken : undefined;

    const startTime = explicitTimes.startTime ?? baseRule?.startTime ?? undefined;
    const endTime = explicitTimes.endTime ?? baseRule?.endTime ?? undefined;
    const grossHours = explicitTimes.grossHours ?? baseRule?.grossHours ?? 0;

    let pauseStart = pauseExtracted.pauseStart ?? baseRule?.pauseStart ?? '';
    let pauseEnd = pauseExtracted.pauseEnd ?? baseRule?.pauseEnd ?? '';
    const pauseMinutes = pauseExtracted.pauseMinutes ?? baseRule?.pauseMinutes ?? 0;
    let pauseStaggered = false;

    if (
      !pauseExtracted.pauseStart &&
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
      baseRule?.netHours && !pauseExtracted.pauseMinutes && !explicitTimes.grossHours
        ? baseRule.netHours
        : grossHours > 0
        ? Math.max(0, Math.round((grossHours - pauseMinutes / 60) * 100) / 100)
        : 0;

    // Règle métier VACATAIRE : dès qu'un vacataire est inscrit sur l'Excel avec un horaire (même avec AM/CP/RCF/F/PV),
    // cela signifie qu'il TRAVAILLE en remplacement sur ce poste !
    if (options?.isReplacementRow) {
      const shiftCode = motifToken ? `${shiftToken.code} ${motifToken}` : shiftToken.code;
      const replacementReason = motifLabel && motifToken !== 'HS' ? motifLabel : undefined;
      return {
        date: dateKey,
        rawValue,
        category: 'work',
        shiftCode,
        baseShiftCode: shiftToken.code,
        motifCode: motifToken ?? undefined,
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
        netVieGroup: shiftToken.code === 'M5' ? null : netVieGroup,
        pauseStaggeredWithBinome: pauseStaggered,
        isReplacement: true,
        note,
      };
    }

    // Règle métier TITULAIRE : malade / absent / en formation / en congé / RCF / PV ->
    // conserver son horaire de base (`startTime`/`endTime`/`pause`) mais affiché EN GRIS (`isGreyedOut: true`).
    if (
      motifToken &&
      motifCat &&
      (motifCat === 'leave' || motifCat === 'absence' || motifCat === 'rest' || motifCat === 'vacant' || motifCat === 'training')
    ) {
      return {
        date: dateKey,
        rawValue,
        category: motifCat,
        shiftCode: `${shiftToken.code} ${motifToken}`,
        baseShiftCode: shiftToken.code,
        motifCode: motifToken,
        motifLabel,
        isGreyedOut: true,
        label: motifLabel || motifToken,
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

    // Poste titulaire travaillé normalement (M1, M2, M3, M5, M1 MT, M1 HS, M1 TR)
    const shiftCode = motifToken ? `${shiftToken.code} ${motifToken}` : shiftToken.code;
    const label = motifLabel
      ? `${baseRule?.label ?? shiftToken.code} · ${motifLabel}`
      : baseRule?.label ?? `Poste ${shiftToken.code}`;

    return {
      date: dateKey,
      rawValue,
      category: 'work',
      shiftCode,
      baseShiftCode: shiftToken.code,
      motifCode: motifToken ?? undefined,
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
      netVieGroup: shiftToken.code === 'M5' ? null : netVieGroup,
      pauseStaggeredWithBinome: pauseStaggered,
      isReplacement,
      note,
    };
  }

  // Cas 2 : Plage horaire explicite (ex: "7h-16h", "08:00-20:00")
  if (explicitTimes.startTime && explicitTimes.endTime && explicitTimes.grossHours) {
    const matchedByTimes = rules.find(
      (r) => r.startTime === explicitTimes.startTime && r.endTime === explicitTimes.endTime
    );
    const pauseStart = pauseExtracted.pauseStart ?? matchedByTimes?.pauseStart ?? '';
    const pauseEnd = pauseExtracted.pauseEnd ?? matchedByTimes?.pauseEnd ?? '';
    const pauseMinutes = pauseExtracted.pauseMinutes ?? matchedByTimes?.pauseMinutes ?? 0;
    const netHours =
      matchedByTimes?.netHours && !pauseExtracted.pauseMinutes
        ? matchedByTimes.netHours
        : Math.max(0, Math.round((explicitTimes.grossHours - pauseMinutes / 60) * 100) / 100);

    return {
      date: dateKey,
      rawValue,
      category: matchedByTimes?.category ?? 'work',
      shiftCode:
        matchedByTimes?.code ??
        `${explicitTimes.startTime.replace(':00', 'h').replace(':', 'h')}-${explicitTimes.endTime.replace(':00', 'h').replace(':', 'h')}`,
      label: matchedByTimes?.label ?? 'Poste',
      startTime: explicitTimes.startTime,
      endTime: explicitTimes.endTime,
      pauseStart: pauseStart || undefined,
      pauseEnd: pauseEnd || undefined,
      pauseMinutes: pauseMinutes || undefined,
      netHours,
      grossHours: explicitTimes.grossHours,
      unit,
      netVieGroup,
      isReplacement,
      note,
    };
  }

  // Cas 3 : Motif seul (RH, NT, CP, AM, ABS, RCF, F, EF, EM, PV, HS, TR, MT, NP)
  if (motifToken) {
    const rule = findRuleByCode(motifToken, rules);
    const cat = rule?.category ?? classifyMotif(motifToken);
    return {
      date: dateKey,
      rawValue,
      category: motifToken === 'MT' ? 'absence' : cat,
      shiftCode: motifToken,
      motifCode: motifToken,
      motifLabel: MOTIF_LABELS[motifToken] ?? rule?.label ?? motifToken,
      isGreyedOut: motifToken === 'MT' ? true : undefined,
      label: rule?.label ?? MOTIF_LABELS[motifToken] ?? motifToken,
      unit,
      netVieGroup: null,
      netHours: motifToken === 'MT' ? 0 : rule?.netHours ?? 0,
      grossHours: motifToken === 'MT' ? 0 : rule?.grossHours ?? 0,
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

function detectHeaderRowAndDayCols(
  rows: unknown[][],
  headerRowOverride?: number | null
): { headerRowIdx: number; dayColumns: Array<{ colIdx: number; day: number }> } | null {
  const scanIndices =
    headerRowOverride && headerRowOverride >= 1
      ? [headerRowOverride - 1]
      : rows.slice(0, Math.min(25, rows.length)).map((_, i) => i);

  let best: { headerRowIdx: number; dayColumns: Array<{ colIdx: number; day: number }> } | null = null;

  for (const r of scanIndices) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;
    const dayColumns: Array<{ colIdx: number; day: number }> = [];
    const seen = new Set<number>();
    for (let c = 0; c < row.length; c++) {
      const day = extractDayNumberFromHeaderCell(row[c]);
      if (day !== null && !seen.has(day)) {
        seen.add(day);
        dayColumns.push({ colIdx: c, day });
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

  // Vérifier la ligne juste sous les numéros de jours (dans PLANNING AS JOUR 2027.xlsx : row 12 contient "Pause : A/B" et "2027")
  const nextRowText = normalizeText(nextRow.slice(0, firstDayColIdx).map((v) => String(v ?? '')).join(' '));
  const hasSubHeaderRow = /pause\s*:?\s*a\/b|phase\s*:?\s*a\/b|^20\d{2}$/.test(nextRowText) || /\b20\d{2}\b/.test(nextRowText);

  for (let c = 0; c < firstDayColIdx; c++) {
    const label = normalizeText(String(headerRow[c] ?? ''));
    const subLabel = normalizeText(String(nextRow[c] ?? ''));
    if (roleCol === null && /(fonct|fonction|poste|metier|role|qualif)/.test(label)) {
      roleCol = c;
    }
    if (distribMedocsCol === null && /(distrib|medoc|medic)/.test(label)) {
      distribMedocsCol = c;
    }
    if (unitCol === null && /(unite|maison|secteur|service|pole)/.test(label)) {
      unitCol = c;
    }
    if (nameCol < 0 && /(nom|prenom|salarie|professionnel|agent|equipe|intervenant)/.test(label)) {
      nameCol = c;
    }
    if (phaseCol === null && /(pause\s*:?\s*a\/b|phase\s*:?\s*a\/b|\ba\/b\b)/.test(`${label} ${subLabel}`)) {
      phaseCol = c;
    }
  }

  // Fallback spécifique au gabarit réel PLANNING AS JOUR 2027.xlsx (Col D=phase, E=nom, F=FONCT, G=DISTRIB MEDOCS)
  if (nameCol < 0 && firstDayColIdx >= 8) {
    nameCol = 4; // Col E
    if (phaseCol === null) phaseCol = 3; // Col D
    if (roleCol === null) roleCol = 5; // Col F
    if (distribMedocsCol === null) distribMedocsCol = 6; // Col G
  } else if (nameCol < 0) {
    nameCol = 0;
  }

  // Si la colonne phaseCol est mal détectée sur A12:D12 fusionné, la colonne D (index 3) est juste avant nameCol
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

function detectRowUnitFromColor(sheet: XLSX.WorkSheet, rowIdx: number, colIdx: number): UnitId | null {
  const addr = XLSX.utils.encode_cell({ r: rowIdx, c: colIdx });
  const cell = sheet[addr] as { s?: { fgColor?: { rgb?: string }; start?: { rgb?: string } } } | undefined;
  const rgb = (cell?.s?.fgColor?.rgb || cell?.s?.start?.rgb || '').toUpperCase().replace(/^FF/, '');
  if (rgb.length !== 6) return null;

  const r = parseInt(rgb.slice(0, 2), 16);
  const g = parseInt(rgb.slice(2, 4), 16);
  const b = parseInt(rgb.slice(4, 6), 16);
  // Ignorer blanc / gris très clair
  if (r > 235 && g > 235 && b > 235) return null;
  if (Math.abs(r - g) < 12 && Math.abs(g - b) < 12) return null;

  // Bleu -> U1
  if (b > r + 25 && b > 170) return 'U1';
  // Orange -> U2
  if (r > 200 && g > 120 && g < 220 && b < 150) return 'U2';
  // Vert -> U3
  if (g > r + 15 && g > b + 15) return 'U3';
  return null;
}

function isPlaceholderName(normName: string): boolean {
  return (
    normName === 'cdd' ||
    normName === 'stagiaire' ||
    normName === 'stagiaires' ||
    normName === 'poste vacant' ||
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
    normName.startsWith('remarque')
  );
}

/**
 * Parse un classeur Excel (.xlsx, .xls, .csv) — calibré pour le vrai format
 * `PLANNING AS JOUR 2027.xlsx` (`JAN..DEC`, `Col D = Pause A/B`, `Col E = Nom`,
 * `Col F = FONCT`, `Col G = DISTRIB MEDOCS`, `Col I..AM = jours 1..31`,
 * blocs `U1`/`U2`/`U3` + section `Remplacements / Vacataires`).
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
  const rules = options.rules ?? DEFAULT_SHIFT_RULES;
  const mapping = options.mapping ?? DEFAULT_MAPPING_CONFIG;
  const fallbackYear = options.year ?? mapping.defaultYear ?? new Date().getFullYear();

  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true, cellStyles: true });
  const sheetNames = workbook.SheetNames;
  if (!sheetNames || sheetNames.length === 0) {
    throw new Error('Le fichier Excel ne contient aucun onglet lisible.');
  }

  const proMap = new Map<string, Professional>();
  const availableMonthsSet = new Set<number>();
  let parsedAnySheet = false;

  for (const sheetName of sheetNames) {
    const detected = detectMonthFromSheetName(sheetName);
    let month = detected.month;
    if (!month) {
      if (sheetNames.length === 1) {
        month = new Date().getMonth() + 1;
      } else {
        continue;
      }
    }

    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, raw: true, defval: '' });
    if (rows.length < 2) continue;

    const headerInfo = detectHeaderRowAndDayCols(rows, mapping.headerRowOverride);
    if (!headerInfo) continue;

    const { headerRowIdx, dayColumns } = headerInfo;
    const firstDayCol = Math.min(...dayColumns.map((d) => d.colIdx));
    const cols = detectColumnsForSheet(rows, headerRowIdx, firstDayCol, mapping);

    // Détecter l'année directement depuis la ligne E12 si présente
    let sheetYear = detected.year ?? fallbackYear;
    const possibleYearCell = String(rows[headerRowIdx + 1]?.[cols.nameCol] ?? '').trim();
    if (/^20\d{2}$/.test(possibleYearCell)) {
      sheetYear = Number(possibleYearCell);
    }

    const maxDay = getDaysInMonth(sheetYear, month);
    let currentUnitIndex = 0; // 0->U1, 1->U2, 2->U3
    let inReplacementsSection = false;
    let sawContentInCurrentBlock = false;
    let sheetHasRows = false;

    for (let r = cols.dataStartRowIdx; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;

      const rawName = String(row[cols.nameCol] ?? '').replace(/\s+/g, ' ').trim();
      const rowJoined = row
        .slice(0, firstDayCol + 4)
        .map((v) => String(v ?? '').trim())
        .join(' ');
      const normJoined = normalizeText(rowJoined);

      const nonEmptyDayCells = dayColumns.filter((dc) => String(row[dc.colIdx] ?? '').trim() !== '').length;

      // Ligne bannière "Remplacements" / "Vacataires" (uniquement si pas de vrais postes sur la ligne)
      if (nonEmptyDayCells <= 2 && /(remplacements?|dispos\s*vac|^vacataires?$)/.test(normalizeText(rawName))) {
        inReplacementsSection = true;
        sawContentInCurrentBlock = false;
        continue;
      }
      if (nonEmptyDayCells === 0 && /(remplacements?\s+remplacements?|dispos\s*vac)/.test(normJoined)) {
        inReplacementsSection = true;
        sawContentInCurrentBlock = false;
        continue;
      }

      // Ligne vide = séparateur entre Unité 1 / Unité 2 / Unité 3
      if (!rawName && nonEmptyDayCells === 0) {
        if (!inReplacementsSection && sawContentInCurrentBlock) {
          currentUnitIndex = Math.min(2, currentUnitIndex + 1);
          sawContentInCurrentBlock = false;
        }
        continue;
      }

      if (!rawName) continue;
      const normName = normalizeText(rawName);

      // Ignorer les lignes de séparation texte pure ("Unité 1", "Unité 2", "Unité 3") tout en mettant à jour le bloc
      const bannerUnit = nonEmptyDayCells <= 2 ? detectUnitPrefix(rawName) : null;
      if (bannerUnit && /^(unite|u)\s*[123]$/i.test(normName)) {
        currentUnitIndex = bannerUnit === 'U1' ? 0 : bannerUnit === 'U2' ? 1 : 2;
        sawContentInCurrentBlock = false;
        continue;
      }

      // Ignorer les lignes "à remplacer" / "Hublo" sans contenu utile, ou placeholders sans horaires
      if (normName === 'a remplacer' || normName === 'hublo') {
        continue;
      }
      if (isPlaceholderName(normName) && nonEmptyDayCells === 0) {
        continue;
      }
      // Ignorer une ligne d'en-tête / total / légende
      const rawRoleCheck = cols.roleCol !== null ? normalizeText(String(row[cols.roleCol] ?? '')) : '';
      if (
        rawRoleCheck === 'fonct' ||
        rawRoleCheck === 'fonction' ||
        normName === 'as/aes jour' ||
        /^\d{4}$/.test(normName) ||
        /^(janvier|fevrier|mars|avril|mai|juin|juillet|aout|septembre|octobre|novembre|decembre)$/.test(normName) ||
        normName.startsWith('total') ||
        normName.startsWith('effectif') ||
        normName.startsWith('legende') ||
        normName === 'nom' ||
        normName === 'prenom'
      ) {
        continue;
      }

      // Déterminer l'unité par défaut de la ligne (couleur si dispo, sinon colonne Unité, sinon bloc U1/U2/U3 ou VAC)
      const explicitColUnit =
        cols.unitCol !== null ? detectUnitPrefix(String(row[cols.unitCol] ?? '')) : null;
      const colorUnit = !inReplacementsSection
        ? detectRowUnitFromColor(sheet, r, cols.nameCol)
        : null;
      const defaultUnit: UnitId = inReplacementsSection
        ? 'VAC'
        : explicitColUnit ?? colorUnit ?? (['U1', 'U2', 'U3'][currentUnitIndex] ?? 'U1');

      if (!inReplacementsSection) {
        sawContentInCurrentBlock = true;
      }

      const rawPhase =
        cols.phaseCol !== null ? String(row[cols.phaseCol] ?? '').trim().toUpperCase() : '';
      const rowPhase: NetVieGroup = rawPhase === 'A' || rawPhase === 'B' ? (rawPhase as 'A' | 'B') : null;

      const role = cols.roleCol !== null ? String(row[cols.roleCol] ?? '').trim() : '';
      const distribRaw =
        cols.distribMedocsCol !== null ? normalizeText(String(row[cols.distribMedocsCol] ?? '')) : '';
      const distribMedocs = distribRaw === 'oui' || distribRaw === 'x' || distribRaw === '1';

      // Identifiant unique du pro (distinguer les placeholders répétés type "CDD" / "Stagiaire" / "POSTE VACANT")
      const isGenericPlaceholder = isPlaceholderName(normName);
      const displayName = isGenericPlaceholder && !inReplacementsSection ? `${rawName} (${defaultUnit})` : rawName;
      const proKey = normalizeText(displayName).replace(/[^a-z0-9]+/g, '-');

      let pro = proMap.get(proKey);
      if (!pro) {
        const { firstName, lastName } = splitName(rawName);
        pro = {
          id: proKey,
          fullName: displayName,
          firstName,
          lastName,
          role: role || (inReplacementsSection ? 'Vacataire / Remplacement' : 'AS / AES'),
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
        if (role && (!pro.role || pro.role === 'AS / AES')) pro.role = role;
        if (rowPhase && !pro.defaultPhase) pro.defaultPhase = rowPhase;
        if (distribMedocs) pro.distribMedocs = true;
        if (inReplacementsSection) pro.isVacataire = true;
      }

      for (const dc of dayColumns) {
        if (dc.day < 1 || dc.day > maxDay) continue;
        const cellRaw = row[dc.colIdx];
        if (cellRaw === null || cellRaw === undefined || String(cellRaw).trim() === '') continue;

        const dt = new Date(sheetYear, month - 1, dc.day, 12, 0, 0, 0);
        const dateKey = toDateKey(dt);
        const entry = parseShiftCell(String(cellRaw), dateKey, defaultUnit, rules, rowPhase, {
          isReplacementRow: inReplacementsSection,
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

  const professionals = Array.from(proMap.values()).filter((p) => Object.keys(p.entries).length > 0);
  if (!parsedAnySheet || professionals.length === 0) {
    throw new Error(
      'Aucun professionnel ou onglet mensuel reconnu dans ce fichier. Vérifiez que le classeur contient les onglets JAN..DEC, les noms en lignes et les jours (1–31) en colonnes, ou ajustez le mapping.'
    );
  }

  const resolvedDispositif =
    options.dispositif || inferDispositifFromText(options.title) || 'AS_JOUR';
  const resolvedPlanningKey =
    options.planningKey || buildPlanningKey(resolvedDispositif, fallbackYear);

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
  return applySixWeekEquity(rawDataset, rules, options.equityEnabled !== false);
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
      aoa.push([]); // séparateur d'unité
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
