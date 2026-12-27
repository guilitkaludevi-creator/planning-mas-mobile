import * as XLSX from 'xlsx';
import type {
  DayEntry,
  NetVieGroup,
  ParserMappingConfig,
  PlanningDataset,
  Professional,
  ShiftRule,
  UnitId,
} from '../types/planning';
import { DEFAULT_MAPPING_CONFIG, DEFAULT_SHIFT_RULES } from '../data/defaultConfig';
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

export function detectMonthFromSheetName(sheetName: string): { month: number | null; year: number | null } {
  const norm = normalizeText(sheetName);
  const yearMatch = norm.match(/\b(20\d{2})\b/);
  const year = yearMatch ? Number(yearMatch[1]) : null;

  // Format numérique type 01-2026 ou 2026-01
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

function detectUnitToken(text: string): UnitId | null {
  const norm = text.toUpperCase();
  const unitMatch = norm.match(/(?:^|[\s\-_/|(])(M[123])(?:$|[\s\-_/|)])/);
  if (unitMatch) return unitMatch[1];
  if (/\bNUIT\b/.test(norm)) return 'NUIT';
  if (/\bTRANSVERSAL\b|\bCOORD\b/.test(norm)) return 'TRANSVERSAL';
  return null;
}

/**
 * Extrait la mention NetVie A ou B sans faux positifs sur CA, AM, MAL, ABS, etc.
 */
function detectNetVieGroup(text: string): NetVieGroup {
  const upper = text.toUpperCase();

  // Motifs explicites : "M1 A", "M2-B", "M3/A", "Groupe A", "Gr. B"
  const explicitUnitGroup = upper.match(/\bM[123]\s*[-_/]?\s*([AB])\b/);
  if (explicitUnitGroup) return explicitUnitGroup[1] as 'A' | 'B';

  const explicitGroupWord = upper.match(/\b(?:GROUPE|GRP|GR\.?)\s*([AB])\b/);
  if (explicitGroupWord) return explicitGroupWord[1] as 'A' | 'B';

  // Retirer les codes qui ne sont PAS des mentions de groupe avant de chercher A ou B isolé
  const cleaned = upper
    .replace(/\b(?:CA|CT|AM|MAL|ABS|AT|CM|MAT|PAT|SAT|MAR|AVR|MAI|JANV|MARS|AOUT|SAM|BAR)\b/g, ' ')
    .replace(/\bM[123]\b/g, ' ');

  const standalone = cleaned.match(/(?:^|[\s\-_/|(])([AB])(?:$|[\s\-_/|)])/);
  if (standalone) return standalone[1] as 'A' | 'B';

  return null;
}

function extractNote(text: string): { core: string; note?: string } {
  let noteParts: string[] = [];
  let core = text;

  // Notes après "|"
  if (core.includes('|')) {
    const parts = core.split('|');
    core = parts[0].trim();
    const extra = parts.slice(1).join(' | ').trim();
    if (extra) noteParts.push(extra);
  }

  // Notes entre parenthèses (hors simple "(A)" ou "(B)")
  core = core.replace(/\(([^)]+)\)/g, (full, inner: string) => {
    const trimmed = inner.trim();
    if (/^[AB]$/i.test(trimmed)) return full;
    if (/^M[123]\s*[AB]?$/i.test(trimmed)) return full;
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
  // Formats : "P 12h30-13h", "Pause 12:30-13:15", "P:13h-13h30"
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
  if (durMin <= 0) durMin += 1440; // nuit ex: 21h-07h
  return {
    startTime: formatTimeMinutes(sMin),
    endTime: formatTimeMinutes(eMin),
    grossHours: Math.round((durMin / 60) * 100) / 100,
  };
}

function defaultPauseForGrossHours(startTime: string, endTime: string, grossHours: number): {
  pauseStart: string;
  pauseEnd: string;
  pauseMinutes: number;
} {
  const sMin = parseTimeToMinutes(startTime) ?? 480;
  const eMin = parseTimeToMinutes(endTime) ?? sMin + Math.round(grossHours * 60);
  const pauseMinutes = grossHours >= 12 ? 60 : grossHours >= 11 ? 45 : grossHours >= 6 ? 30 : 0;
  if (pauseMinutes === 0) {
    return { pauseStart: '', pauseEnd: '', pauseMinutes: 0 };
  }
  let span = eMin - sMin;
  if (span <= 0) span += 1440;
  const midpoint = sMin + Math.round(span / 2) - Math.round(pauseMinutes / 2);
  // Arrondir au quart d'heure
  const roundedStart = Math.round(midpoint / 15) * 15;
  return {
    pauseStart: formatTimeMinutes(roundedStart),
    pauseEnd: formatTimeMinutes(roundedStart + pauseMinutes),
    pauseMinutes,
  };
}

function findMatchingRule(
  coreText: string,
  extractedStart: string | undefined,
  extractedEnd: string | undefined,
  rules: ShiftRule[]
): ShiftRule | undefined {
  // 1. Correspondance par plage horaire normalisée
  if (extractedStart && extractedEnd) {
    const matchByTimes = rules.find((r) => r.startTime === extractedStart && r.endTime === extractedEnd);
    if (matchByTimes) return matchByTimes;
  }

  // 2. Correspondance par code exact (mot isolé)
  const upperCore = coreText.toUpperCase();
  const sortedRules = [...rules].sort((a, b) => b.code.length - a.code.length);
  for (const rule of sortedRules) {
    const codeUpper = rule.code.toUpperCase();
    const escaped = codeUpper.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const rx = new RegExp(`(?:^|[\\s\\-_/|(])${escaped}(?:$|[\\s\\-_/|)])`, 'i');
    if (rx.test(upperCore)) {
      return rule;
    }
  }

  return undefined;
}

/**
 * Analyse une cellule Excel brute en un objet DayEntry structuré.
 */
export function parseShiftCell(
  raw: string,
  dateKey: string,
  defaultUnit: UnitId,
  rules: ShiftRule[] = DEFAULT_SHIFT_RULES
): DayEntry | null {
  const rawValue = String(raw ?? '').trim();
  if (!rawValue || rawValue === '-' || rawValue === '—') {
    return null;
  }

  const { core: withoutNote, note } = extractNote(rawValue);
  const pauseExtracted = extractExplicitPause(withoutNote);
  const core = pauseExtracted.rest;

  const detectedUnit = detectUnitToken(core) ?? defaultUnit;
  const netVieGroup = detectNetVieGroup(core);
  const times = extractTimeRange(core);
  const matchedRule = findMatchingRule(core, times.startTime, times.endTime, rules);

  // Cas 1 : plage horaire explicite trouvée
  if (times.startTime && times.endTime && times.grossHours) {
    const isMUnit = detectedUnit === 'M1' || detectedUnit === 'M2' || detectedUnit === 'M3';
    let pauseStart = pauseExtracted.pauseStart ?? matchedRule?.pauseStart ?? '';
    let pauseEnd = pauseExtracted.pauseEnd ?? matchedRule?.pauseEnd ?? '';
    let pauseMinutes = pauseExtracted.pauseMinutes ?? matchedRule?.pauseMinutes ?? 0;
    let pauseStaggered = false;

    if (!pauseStart && times.grossHours >= 6) {
      const defPause = defaultPauseForGrossHours(times.startTime, times.endTime, times.grossHours);
      pauseStart = defPause.pauseStart;
      pauseEnd = defPause.pauseEnd;
      pauseMinutes = defPause.pauseMinutes;
    }

    if (
      !pauseExtracted.pauseStart &&
      netVieGroup === 'B' &&
      pauseStart &&
      pauseEnd &&
      matchedRule?.groupBPauseOffsetMinutes &&
      matchedRule.groupBPauseOffsetMinutes > 0
    ) {
      const shifted = shiftTimeRange(pauseStart, pauseEnd, matchedRule.groupBPauseOffsetMinutes);
      pauseStart = shifted.start;
      pauseEnd = shifted.end;
      pauseStaggered = true;
    }

    const netHours =
      matchedRule?.netHours && !pauseExtracted.pauseMinutes
        ? matchedRule.netHours
        : Math.max(0, Math.round((times.grossHours - pauseMinutes / 60) * 100) / 100);

    return {
      date: dateKey,
      rawValue,
      category: matchedRule?.category ?? 'work',
      shiftCode: matchedRule?.code ?? `${times.startTime.replace(':00', 'h').replace(':', 'h')}-${times.endTime.replace(':00', 'h').replace(':', 'h')}`,
      label: matchedRule?.label ?? (times.startTime >= '20:00' ? 'Veille de nuit' : 'Poste'),
      startTime: times.startTime,
      endTime: times.endTime,
      pauseStart: pauseStart || undefined,
      pauseEnd: pauseEnd || undefined,
      pauseMinutes: pauseMinutes || undefined,
      netHours,
      grossHours: times.grossHours,
      unit: detectedUnit,
      netVieGroup: isMUnit ? netVieGroup : null,
      pauseStaggeredWithBinome: pauseStaggered,
      note,
    };
  }

  // Cas 2 : code métier reconnu (RH, CA, CT, RTT, REC, F, MAL, JF...)
  if (matchedRule) {
    const isWork = matchedRule.category === 'work' || matchedRule.category === 'training';
    const isMUnit = detectedUnit === 'M1' || detectedUnit === 'M2' || detectedUnit === 'M3';
    let pauseStart = pauseExtracted.pauseStart ?? (matchedRule.pauseStart || undefined);
    let pauseEnd = pauseExtracted.pauseEnd ?? (matchedRule.pauseEnd || undefined);
    const pauseMinutes = pauseExtracted.pauseMinutes ?? (matchedRule.pauseMinutes || undefined);
    let pauseStaggered = false;

    if (
      isWork &&
      !pauseExtracted.pauseStart &&
      netVieGroup === 'B' &&
      pauseStart &&
      pauseEnd &&
      matchedRule.groupBPauseOffsetMinutes &&
      matchedRule.groupBPauseOffsetMinutes > 0
    ) {
      const shifted = shiftTimeRange(pauseStart, pauseEnd, matchedRule.groupBPauseOffsetMinutes);
      pauseStart = shifted.start;
      pauseEnd = shifted.end;
      pauseStaggered = true;
    }

    return {
      date: dateKey,
      rawValue,
      category: matchedRule.category,
      shiftCode: matchedRule.code,
      label: matchedRule.label,
      startTime: matchedRule.startTime || undefined,
      endTime: matchedRule.endTime || undefined,
      pauseStart,
      pauseEnd,
      pauseMinutes,
      netHours: matchedRule.netHours,
      grossHours: matchedRule.grossHours,
      unit: detectedUnit,
      netVieGroup: isWork && isMUnit ? netVieGroup : null,
      pauseStaggeredWithBinome: pauseStaggered,
      note,
    };
  }

  // Cas 3 : cellule contenant uniquement la mention A/B (ou unité + A/B)
  if (netVieGroup) {
    return {
      date: dateKey,
      rawValue,
      category: 'work',
      shiftCode: netVieGroup,
      label: `Présence Groupe ${netVieGroup}`,
      netHours: 0,
      grossHours: 0,
      unit: detectedUnit,
      netVieGroup: detectedUnit === 'M1' || detectedUnit === 'M2' || detectedUnit === 'M3' ? netVieGroup : null,
      note,
    };
  }

  // Fallback inconnu conservé tel quel pour visibilité
  return {
    date: dateKey,
    rawValue,
    category: 'unknown',
    shiftCode: core.slice(0, 12),
    label: core,
    netHours: 0,
    grossHours: 0,
    unit: detectedUnit,
    netVieGroup: null,
    note,
  };
}

function splitName(fullName: string): { firstName: string; lastName: string } {
  const parts = fullName.trim().split(/\s+/);
  if (parts.length <= 1) {
    return { firstName: fullName.trim(), lastName: '' };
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
    // Ex: "Lun 1", "01/12", "1er"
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
      : rows.slice(0, Math.min(20, rows.length)).map((_, i) => i);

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
    if (dayColumns.length >= 7 && (!best || dayColumns.length > best.dayColumns.length)) {
      best = { headerRowIdx: r, dayColumns };
    }
  }

  return best;
}

function detectMetaColumns(
  headerRow: unknown[],
  firstDayColIdx: number,
  config: ParserMappingConfig
): { nameCol: number; roleCol: number | null; unitCol: number | null } {
  let nameCol = config.nameColOverride ? config.nameColOverride - 1 : -1;
  let roleCol = config.roleColOverride ? config.roleColOverride - 1 : null;
  let unitCol = config.unitColOverride ? config.unitColOverride - 1 : null;

  for (let c = 0; c < Math.min(firstDayColIdx, headerRow.length); c++) {
    const label = normalizeText(String(headerRow[c] ?? ''));
    if (nameCol < 0 && /(nom|prenom|salarie|professionnel|pro|agent|equipe|intervenant)/.test(label)) {
      nameCol = c;
    }
    if (roleCol === null && /(fonction|poste|metier|role|statut)/.test(label)) {
      roleCol = c;
    }
    if (unitCol === null && /(unite|maison|secteur|service|pole)/.test(label)) {
      unitCol = c;
    }
  }

  if (nameCol < 0) nameCol = 0;
  return { nameCol, roleCol, unitCol };
}

function isSectionUnitBanner(rowText: string): UnitId | null {
  const norm = normalizeText(rowText);
  if (/^(?:unite|maison|secteur|service|pole)?\s*m1\b/.test(norm)) return 'M1';
  if (/^(?:unite|maison|secteur|service|pole)?\s*m2\b/.test(norm)) return 'M2';
  if (/^(?:unite|maison|secteur|service|pole)?\s*m3\b/.test(norm)) return 'M3';
  if (/^(?:equipe\s*(?:de\s*)?)?nuit\b/.test(norm)) return 'NUIT';
  if (/^transversal\b/.test(norm)) return 'TRANSVERSAL';
  return null;
}

/**
 * Parse un classeur Excel (.xlsx, .xls, .csv) en PlanningDataset structuré.
 */
export function parseWorkbookArrayBuffer(
  buffer: ArrayBuffer,
  options: {
    sourceId: string;
    title: string;
    origin: 'excel' | 'sharepoint';
    year?: number;
    rules?: ShiftRule[];
    mapping?: ParserMappingConfig;
  }
): PlanningDataset {
  const rules = options.rules ?? DEFAULT_SHIFT_RULES;
  const mapping = options.mapping ?? DEFAULT_MAPPING_CONFIG;
  const fallbackYear = options.year ?? mapping.defaultYear ?? new Date().getFullYear();

  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  const sheetNames = workbook.SheetNames;
  if (!sheetNames || sheetNames.length === 0) {
    throw new Error('Le fichier Excel ne contient aucun onglet lisible.');
  }

  const proMap = new Map<string, Professional>();
  const availableMonthsSet = new Set<number>();

  let parsedAnySheet = false;

  for (let sIdx = 0; sIdx < sheetNames.length; sIdx++) {
    const sheetName = sheetNames[sIdx];
    const detected = detectMonthFromSheetName(sheetName);
    let month = detected.month;
    const sheetYear = detected.year ?? fallbackYear;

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
    const { nameCol, roleCol, unitCol } = detectMetaColumns(rows[headerRowIdx], firstDayCol, mapping);

    let currentUnit: UnitId = 'M1';
    const maxDay = getDaysInMonth(sheetYear, month);
    let sheetHasRows = false;

    for (let r = headerRowIdx + 1; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;

      const rawName = String(row[nameCol] ?? '').trim();
      if (!rawName) continue;

      const nonEmptyDayCells = dayColumns.filter((dc) => String(row[dc.colIdx] ?? '').trim() !== '').length;

      // Détection d'une ligne de séparation d'unité (ex: "Unité M2")
      const bannerUnit = nonEmptyDayCells <= 2 ? isSectionUnitBanner(rawName) : null;
      if (bannerUnit) {
        currentUnit = bannerUnit;
        continue;
      }

      // Ignorer les lignes de totaux / légendes
      const normName = normalizeText(rawName);
      if (
        normName.startsWith('total') ||
        normName.startsWith('effectif') ||
        normName.startsWith('legende') ||
        normName.startsWith('remarque') ||
        normName === 'nom' ||
        normName === 'prenom'
      ) {
        continue;
      }

      const role = roleCol !== null ? String(row[roleCol] ?? '').trim() : '';
      const rowUnitRaw = unitCol !== null ? String(row[unitCol] ?? '').trim() : '';
      const rowUnit = detectUnitToken(rowUnitRaw) ?? currentUnit;

      const proKey = normalizeText(rawName).replace(/[^a-z0-9]+/g, '-');
      let pro = proMap.get(proKey);
      if (!pro) {
        const { firstName, lastName } = splitName(rawName);
        pro = {
          id: proKey,
          fullName: rawName,
          firstName,
          lastName,
          role: role || 'Équipe MAS',
          defaultUnit: rowUnit,
          entries: {},
        };
        proMap.set(proKey, pro);
      } else {
        if (!pro.role && role) pro.role = role;
      }

      for (const dc of dayColumns) {
        if (dc.day < 1 || dc.day > maxDay) continue;
        const cellRaw = row[dc.colIdx];
        if (cellRaw === null || cellRaw === undefined || String(cellRaw).trim() === '') continue;

        const dt = new Date(sheetYear, month - 1, dc.day, 12, 0, 0, 0);
        const dateKey = toDateKey(dt);
        const entry = parseShiftCell(String(cellRaw), dateKey, rowUnit, rules);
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

  const professionals = Array.from(proMap.values());
  if (!parsedAnySheet || professionals.length === 0) {
    throw new Error(
      'Aucun professionnel ou onglet mensuel reconnu dans ce fichier. Vérifiez que le classeur contient 1 onglet par mois (Janvier…Décembre), les noms en lignes et les jours (1–31) en colonnes, ou ajustez le mapping dans les réglages.'
    );
  }

  return {
    sourceId: options.sourceId,
    year: fallbackYear,
    title: options.title,
    updatedAt: new Date().toISOString(),
    origin: options.origin,
    professionals,
    availableMonths: Array.from(availableMonthsSet).sort((a, b) => a - b),
    sheetNames,
  };
}

/**
 * Génère un fichier Excel (.xlsx) modèle multi-onglets à partir d'un PlanningDataset.
 */
export function generateSampleWorkbook(dataset: PlanningDataset): Blob {
  const wb = XLSX.utils.book_new();
  const months = dataset.availableMonths.length > 0 ? dataset.availableMonths : [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];

  for (const month of months) {
    const dim = getDaysInMonth(dataset.year, month);
    const header = ['Nom & Prénom', 'Fonction', 'Unité', ...Array.from({ length: dim }, (_, i) => i + 1)];
    const aoa: Array<Array<string | number>> = [
      [`PLANNING MAS — ${MONTHS_FR[month - 1].toUpperCase()} ${dataset.year}`],
      [],
      header,
    ];

    for (const pro of dataset.professionals) {
      const row: Array<string | number> = [pro.fullName, pro.role, pro.defaultUnit];
      for (let d = 1; d <= dim; d++) {
        const dt = new Date(dataset.year, month - 1, d, 12, 0, 0, 0);
        const key = toDateKey(dt);
        const entry = pro.entries[key];
        row.push(entry ? entry.rawValue : '');
      }
      aoa.push(row);
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = [{ wch: 22 }, { wch: 18 }, { wch: 10 }, ...Array.from({ length: dim }, () => ({ wch: 14 }))];
    XLSX.utils.book_append_sheet(wb, ws, `${MONTHS_FR[month - 1]} ${dataset.year}`.slice(0, 31));
  }

  const out = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  return new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}
