import type { DayEntry, NetVieGroup, PlanningDataset, Professional, ShiftRule } from '../types/planning';
import { DEFAULT_SHIFT_RULES } from '../data/defaultConfig';
import { addDays, fromDateKey, getWeekStartKey, shiftTimeRange } from '../utils/dateUtils';

/**
 * Ancre du cycle de 6 semaines : lundi 28 décembre 2026 (Semaine 1 du cycle 2027).
 */
export const CYCLE_ANCHOR_MONDAY_KEY = '2026-12-28';
export const CYCLE_LENGTH_WEEKS = 6;

export function getCycleWeekNumber(dateKey: string, anchorMondayKey = CYCLE_ANCHOR_MONDAY_KEY): number {
  const weekMon = fromDateKey(getWeekStartKey(dateKey));
  const anchorMon = fromDateKey(anchorMondayKey);
  const diffDays = Math.round((weekMon.getTime() - anchorMon.getTime()) / 86400000);
  const diffWeeks = Math.floor(diffDays / 7);
  return ((diffWeeks % CYCLE_LENGTH_WEEKS) + CYCLE_LENGTH_WEEKS) % CYCLE_LENGTH_WEEKS + 1; // 1..6
}

export function getCycleBounds(dateKey: string, anchorMondayKey = CYCLE_ANCHOR_MONDAY_KEY): {
  cycleWeek: number;
  startKey: string;
  endKey: string;
} {
  const cycleWeek = getCycleWeekNumber(dateKey, anchorMondayKey);
  const currentMon = getWeekStartKey(dateKey);
  const startKey = addDays(currentMon, -(cycleWeek - 1) * 7);
  const endKey = addDays(startKey, CYCLE_LENGTH_WEEKS * 7 - 1);
  return { cycleWeek, startKey, endKey };
}

function findBaseRule(code: string | undefined, rules: ShiftRule[]): ShiftRule | undefined {
  if (!code) return undefined;
  const upper = code.toUpperCase();
  return rules.find((r) => r.code.toUpperCase() === upper);
}

function applyPauseAndShiftCodeForGroup(
  entry: DayEntry,
  group: NetVieGroup,
  rules: ShiftRule[]
): DayEntry {
  const baseCode = (entry.baseShiftCode || entry.shiftCode.split(/\s+/)[0] || '').toUpperCase();
  const baseRule = findBaseRule(baseCode, rules);

  let pauseStart = entry.pauseStart ?? baseRule?.pauseStart ?? undefined;
  let pauseEnd = entry.pauseEnd ?? baseRule?.pauseEnd ?? undefined;
  const pauseMinutes = entry.pauseMinutes ?? baseRule?.pauseMinutes ?? undefined;
  let pauseStaggered = false;
  let shiftCode = entry.shiftCode;

  if (baseRule && baseRule.pauseStart && baseRule.pauseEnd && (baseCode === 'M1' || baseCode === 'M2' || baseCode === 'M3')) {
    const offset = baseRule.groupBPauseOffsetMinutes ?? 0;
    if (group === 'B' && offset > 0) {
      const shifted = shiftTimeRange(baseRule.pauseStart, baseRule.pauseEnd, offset);
      pauseStart = shifted.start;
      pauseEnd = shifted.end;
      pauseStaggered = true;
    } else if (group === 'A' || (group === 'B' && offset === 0)) {
      pauseStart = baseRule.pauseStart;
      pauseEnd = baseRule.pauseEnd;
      pauseStaggered = false;
    }
  }

  // Afficher explicitement M2a (13h-14h) / M2b (13h30-14h30) pour les postes M2 actifs
  if (baseCode === 'M2' && (group === 'A' || group === 'B')) {
    const suffix = group === 'A' ? 'a' : 'b';
    const motifPart = entry.motifCode && entry.category === 'work' && !entry.isGreyedOut ? ` ${entry.motifCode}` : '';
    shiftCode = `M2${suffix}${motifPart}`;
  }

  return {
    ...entry,
    netVieGroup: group,
    shiftCode,
    pauseStart,
    pauseEnd,
    pauseMinutes,
    pauseStaggeredWithBinome: pauseStaggered,
  };
}

function normalizeTitularMtEntry(pro: Professional, entry: DayEntry): DayEntry {
  if (pro.isVacataire || pro.defaultUnit === 'VAC') return entry;
  const isMt =
    entry.motifCode?.toUpperCase() === 'MT' ||
    /\bMT\b/i.test(entry.shiftCode || '');
  if (!isMt) return entry;
  return {
    ...entry,
    category: 'absence',
    isGreyedOut: true,
    netHours: 0,
    grossHours: 0,
    netVieGroup: null,
    motifCode: 'MT',
    motifLabel: entry.motifLabel || 'Mi-temps',
  };
}

/**
 * Applique l'équité A/B sur un cycle de 6 semaines :
 * - Titulaires : inversion miroir A ↔ B d'une semaine à l'autre (S1/S3/S5 = base, S2/S4/S6 = opposé)
 *   => 3 semaines A / 3 semaines B (50 % / 50 %) sur chaque cycle de 6 semaines.
 * - Vacataires actifs : attribués dynamiquement au groupe minoritaire (A ou B) de leur unité le jour J,
 *   avec tie-break sur l'équité personnelle cumulée du vacataire.
 * - M2 : M2a (Groupe A) = 13:00–14:00 · M2b (Groupe B) = 13:30–14:30.
 */
export function applySixWeekEquity(
  dataset: PlanningDataset,
  rules: ShiftRule[] = DEFAULT_SHIFT_RULES,
  enabled = true
): PlanningDataset {
  const professionals: Professional[] = dataset.professionals.map((p) => ({
    ...p,
    entries: { ...p.entries },
  }));

  // L'équité A/B 6 semaines (M2a/M2b) s'applique uniquement à AS_JOUR (ou datasets de test sans dispositif explicite)
  const isAsJourScope = !dataset.dispositif || dataset.dispositif === 'AS_JOUR';
  const effectiveEnabled = enabled && isAsJourScope;

  if (!effectiveEnabled) {
    // Normaliser MT en grisé sur tous les dispositifs + appliquer les pauses M2a/M2b si AS_JOUR
    for (const pro of professionals) {
      for (const dateKey of Object.keys(pro.entries)) {
        const e = normalizeTitularMtEntry(pro, pro.entries[dateKey]);
        const cycleWeek = getCycleWeekNumber(dateKey);
        if (isAsJourScope && e.category === 'work' && !e.isGreyedOut) {
          pro.entries[dateKey] = {
            ...applyPauseAndShiftCodeForGroup(e, e.netVieGroup, rules),
            cycleWeekNumber: cycleWeek,
          };
        } else {
          pro.entries[dateKey] = { ...e, cycleWeekNumber: cycleWeek };
        }
      }
    }
    return { ...dataset, professionals };
  }

  // 1. Attribution de base équilibrée pour les titulaires n'ayant pas de Col D ("Pause : A/B")
  const unitBaseCounter: Record<string, number> = {};
  const proBasePhase = new Map<string, 'A' | 'B'>();

  for (const pro of professionals) {
    if (pro.isVacataire) continue;
    if (pro.defaultPhase === 'A' || pro.defaultPhase === 'B') {
      proBasePhase.set(pro.id, pro.defaultPhase);
    } else {
      const idx = unitBaseCounter[pro.defaultUnit] ?? 0;
      proBasePhase.set(pro.id, idx % 2 === 0 ? 'A' : 'B');
      unitBaseCounter[pro.defaultUnit] = idx + 1;
    }
  }

  // Collecter toutes les dates existantes
  const allDatesSet = new Set<string>();
  for (const pro of professionals) {
    for (const dk of Object.keys(pro.entries)) {
      allDatesSet.add(dk);
    }
  }
  const allDates = Array.from(allDatesSet).sort();

  // Compteurs d'équité personnelle pour les vacataires
  const vacBalance = new Map<string, { a: number; b: number }>();

  for (const dateKey of allDates) {
    const cycleWeek = getCycleWeekNumber(dateKey);
    const shouldFlip = cycleWeek % 2 === 0; // S2, S4, S6 inversent A <-> B => 3 sem. A + 3 sem. B

    // Compteurs quotidiens par unité (et par poste M2 pour échelonner les pauses M2a/M2b)
    const unitCounts: Record<string, { a: number; b: number; m2a: number; m2b: number }> = {};
    const ensureBucket = (unit: string) => {
      if (!unitCounts[unit]) unitCounts[unit] = { a: 0, b: 0, m2a: 0, m2b: 0 };
      return unitCounts[unit];
    };

    // Passe 1 : Titulaires actifs (non grisés)
    for (const pro of professionals) {
      if (pro.isVacataire) continue;
      const rawEntry = pro.entries[dateKey];
      if (!rawEntry) continue;
      const entry = normalizeTitularMtEntry(pro, rawEntry);

      if (entry.category === 'work' && !entry.isGreyedOut) {
        const baseCode = (entry.baseShiftCode || entry.shiftCode.split(/\s+/)[0] || '').toUpperCase();
        if (baseCode === 'M1' || baseCode === 'M2' || baseCode === 'M3') {
          const basePhase = proBasePhase.get(pro.id) ?? 'A';
          const effectiveGroup: 'A' | 'B' = shouldFlip
            ? basePhase === 'A'
              ? 'B'
              : 'A'
            : basePhase;
          const updated = applyPauseAndShiftCodeForGroup(entry, effectiveGroup, rules);
          pro.entries[dateKey] = { ...updated, cycleWeekNumber: cycleWeek };

          const bucket = ensureBucket(entry.unit);
          if (effectiveGroup === 'A') {
            bucket.a += 1;
            if (baseCode === 'M2') bucket.m2a += 1;
          } else {
            bucket.b += 1;
            if (baseCode === 'M2') bucket.m2b += 1;
          }
          continue;
        }
      }

      pro.entries[dateKey] = { ...entry, cycleWeekNumber: cycleWeek };
    }

    // Passe 2 : Vacataires actifs (rééquilibrage quotidien de l'unité & de leur propre équité A/B)
    for (const pro of professionals) {
      if (!pro.isVacataire) continue;
      const entry = pro.entries[dateKey];
      if (!entry) continue;

      if (entry.category === 'work' && !entry.isGreyedOut) {
        const baseCode = (entry.baseShiftCode || entry.shiftCode.split(/\s+/)[0] || '').toUpperCase();
        if (baseCode === 'M1' || baseCode === 'M2' || baseCode === 'M3') {
          const bucket = ensureBucket(entry.unit);
          const self = vacBalance.get(pro.id) ?? { a: 0, b: 0 };

          let chosen: 'A' | 'B';
          if (baseCode === 'M2' && bucket.m2a !== bucket.m2b) {
            chosen = bucket.m2a < bucket.m2b ? 'A' : 'B';
          } else if (bucket.a !== bucket.b) {
            chosen = bucket.a < bucket.b ? 'A' : 'B';
          } else {
            chosen = self.a <= self.b ? 'A' : 'B';
          }

          if (chosen === 'A') {
            bucket.a += 1;
            if (baseCode === 'M2') bucket.m2a += 1;
            self.a += 1;
          } else {
            bucket.b += 1;
            if (baseCode === 'M2') bucket.m2b += 1;
            self.b += 1;
          }
          vacBalance.set(pro.id, self);

          const updated = applyPauseAndShiftCodeForGroup(entry, chosen, rules);
          pro.entries[dateKey] = { ...updated, cycleWeekNumber: cycleWeek };
          continue;
        }
      }

      pro.entries[dateKey] = { ...entry, cycleWeekNumber: cycleWeek };
    }
  }

  return { ...dataset, professionals };
}

export interface SixWeekEquityStats {
  cycleWeek: number;
  startKey: string;
  endKey: string;
  countA: number;
  countB: number;
  percentA: number;
  percentB: number;
}

export function computeSixWeekEquityStats(pro: Professional, referenceDateKey: string): SixWeekEquityStats {
  const { cycleWeek, startKey, endKey } = getCycleBounds(referenceDateKey);
  let countA = 0;
  let countB = 0;
  for (let i = 0; i < CYCLE_LENGTH_WEEKS * 7; i++) {
    const dk = addDays(startKey, i);
    const e = pro.entries[dk];
    if (!e || e.category !== 'work' || e.isGreyedOut) continue;
    if (e.netVieGroup === 'A') countA += 1;
    if (e.netVieGroup === 'B') countB += 1;
  }
  const total = countA + countB;
  const percentA = total > 0 ? Math.round((countA / total) * 100) : 0;
  const percentB = total > 0 ? 100 - percentA : 0;
  return { cycleWeek, startKey, endKey, countA, countB, percentA, percentB };
}
