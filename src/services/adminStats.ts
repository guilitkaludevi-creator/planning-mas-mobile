import type { PlanningDataset, Professional, UnitId } from '../types/planning';
import { MONTHS_FR } from '../utils/dateUtils';

export interface AdminStatsFilters {
  month: number | 'ALL';
  unit: UnitId | 'ALL';
}

export interface TitularStatsRow {
  pro: Professional;
  am: number;
  abs: number;
  formation: number;
  cp: number;
  rcf: number;
  mt: number;
  efEm: number;
  pv: number;
  hs: number;
  workedDays: number;
  totalAbsences: number;
}

export interface VacataireStatsRow {
  pro: Professional;
  vacations: number;
  netHours: number;
  units: Record<string, number>;
  reasons: Record<string, number>;
}

export interface MonthlyBreakdownRow {
  month: number; // 1..12
  amDays: number;
  formationDays: number;
  otherAbsenceDays: number;
  vacationsCount: number;
  distinctVacataires: number;
}

export interface AdminStatsResult {
  titularTotals: {
    am: number;
    abs: number;
    formation: number;
    cp: number;
    rcf: number;
    mt: number;
    efEm: number;
    pv: number;
    hs: number;
    workedDays: number;
    distinctAmPros: number;
    distinctFormationPros: number;
    distinctAbsPros: number;
  };
  titularRows: TitularStatsRow[];
  vacatairesSolicitedCount: number;
  vacationsTotal: number;
  vacationsHours: number;
  vacationsByUnit: Record<string, number>;
  vacationsByReason: Record<string, number>;
  vacataireRows: VacataireStatsRow[];
  monthlyBreakdown: MonthlyBreakdownRow[];
}

function normalizeMotifCode(motifCode?: string, shiftCode?: string): string | null {
  const raw = (motifCode || '').toUpperCase().trim();
  if (raw) return raw;
  const s = (shiftCode || '').toUpperCase();
  if (/\bM5\b/.test(s)) return 'HS';
  return null;
}

export function computeAdminStats(
  dataset: PlanningDataset,
  filters: AdminStatsFilters
): AdminStatsResult {
  const yearPrefix = `${dataset.year}-`;
  const monthPrefix =
    filters.month === 'ALL'
      ? yearPrefix
      : `${dataset.year}-${String(filters.month).padStart(2, '0')}-`;

  const titularTotals = {
    am: 0,
    abs: 0,
    formation: 0,
    cp: 0,
    rcf: 0,
    mt: 0,
    efEm: 0,
    pv: 0,
    hs: 0,
    workedDays: 0,
    distinctAmPros: 0,
    distinctFormationPros: 0,
    distinctAbsPros: 0,
  };

  const titularRows: TitularStatsRow[] = [];
  const vacataireRows: VacataireStatsRow[] = [];
  const vacationsByUnit: Record<string, number> = { U1: 0, U2: 0, U3: 0, OTHER: 0 };
  const vacationsByReason: Record<string, number> = {};
  let vacationsTotal = 0;
  let vacationsHours = 0;

  // Série mensuelle 1..12 (filtrée uniquement par unité, pas par mois, pour visualiser l'année entière)
  const monthlyVacSet = Array.from({ length: 12 }, () => new Set<string>());
  const monthlyBreakdown: MonthlyBreakdownRow[] = Array.from({ length: 12 }, (_, idx) => ({
    month: idx + 1,
    amDays: 0,
    formationDays: 0,
    otherAbsenceDays: 0,
    vacationsCount: 0,
    distinctVacataires: 0,
  }));

  for (const pro of dataset.professionals) {
    const isVac = Boolean(pro.isVacataire) || pro.defaultUnit === 'VAC';

    if (isVac) {
      const row: VacataireStatsRow = {
        pro,
        vacations: 0,
        netHours: 0,
        units: {},
        reasons: {},
      };

      for (const [dateKey, entry] of Object.entries(pro.entries)) {
        if (!dateKey.startsWith(yearPrefix)) continue;
        if (entry.category !== 'work' || entry.isGreyedOut) continue;
        if (filters.unit !== 'ALL' && entry.unit !== filters.unit) continue;

        const mIdx = Number(dateKey.slice(5, 7)) - 1;
        if (mIdx >= 0 && mIdx < 12) {
          monthlyBreakdown[mIdx].vacationsCount += 1;
          monthlyVacSet[mIdx].add(pro.id);
        }

        if (!dateKey.startsWith(monthPrefix)) continue;

        row.vacations += 1;
        row.netHours += entry.netHours || 0;
        const uKey = entry.unit === 'U1' || entry.unit === 'U2' || entry.unit === 'U3' ? entry.unit : 'OTHER';
        row.units[uKey] = (row.units[uKey] ?? 0) + 1;
        vacationsByUnit[uKey] = (vacationsByUnit[uKey] ?? 0) + 1;

        const reasonKey = entry.motifCode ? entry.motifCode.toUpperCase() : 'REMPL';
        row.reasons[reasonKey] = (row.reasons[reasonKey] ?? 0) + 1;
        vacationsByReason[reasonKey] = (vacationsByReason[reasonKey] ?? 0) + 1;

        vacationsTotal += 1;
        vacationsHours += entry.netHours || 0;
      }

      if (row.vacations > 0 || filters.month === 'ALL') {
        row.netHours = Math.round(row.netHours * 100) / 100;
        vacataireRows.push(row);
      }
      continue;
    }

    // Titulaire
    const row: TitularStatsRow = {
      pro,
      am: 0,
      abs: 0,
      formation: 0,
      cp: 0,
      rcf: 0,
      mt: 0,
      efEm: 0,
      pv: 0,
      hs: 0,
      workedDays: 0,
      totalAbsences: 0,
    };

    for (const [dateKey, entry] of Object.entries(pro.entries)) {
      if (!dateKey.startsWith(yearPrefix)) continue;
      if (filters.unit !== 'ALL' && entry.unit !== filters.unit) continue;

      const motif = normalizeMotifCode(entry.motifCode, entry.shiftCode);
      const mIdx = Number(dateKey.slice(5, 7)) - 1;

      if (mIdx >= 0 && mIdx < 12) {
        if (motif === 'AM' || motif === 'MAL') {
          monthlyBreakdown[mIdx].amDays += 1;
        } else if (motif === 'F' || motif === 'FORM') {
          monthlyBreakdown[mIdx].formationDays += 1;
        } else if (motif === 'ABS' || motif === 'CP' || motif === 'CA' || motif === 'EF' || motif === 'EM') {
          monthlyBreakdown[mIdx].otherAbsenceDays += 1;
        }
      }

      if (!dateKey.startsWith(monthPrefix)) continue;

      if (motif === 'AM' || motif === 'MAL') {
        row.am += 1;
      } else if (motif === 'ABS') {
        row.abs += 1;
      } else if (motif === 'F' || motif === 'FORM') {
        row.formation += 1;
      } else if (motif === 'CP' || motif === 'CA' || motif === 'CT' || motif === 'RTT' || motif === 'CS' || motif === 'C') {
        row.cp += 1;
      } else if (motif === 'RCF' || motif === 'RJF' || motif === 'REC' || motif === 'RE') {
        row.rcf += 1;
      } else if (motif === 'MT') {
        row.mt += 1;
      } else if (motif === 'EF' || motif === 'EM') {
        row.efEm += 1;
      } else if (motif === 'PV') {
        row.pv += 1;
      } else if (motif === 'HS' || motif === 'M5') {
        row.hs += 1;
      }

      if (entry.category === 'work' && !entry.isGreyedOut) {
        row.workedDays += 1;
      }
    }

    row.totalAbsences = row.am + row.abs + row.formation + row.cp + row.rcf + row.efEm;
    titularTotals.am += row.am;
    titularTotals.abs += row.abs;
    titularTotals.formation += row.formation;
    titularTotals.cp += row.cp;
    titularTotals.rcf += row.rcf;
    titularTotals.mt += row.mt;
    titularTotals.efEm += row.efEm;
    titularTotals.pv += row.pv;
    titularTotals.hs += row.hs;
    titularTotals.workedDays += row.workedDays;

    if (row.am > 0) titularTotals.distinctAmPros += 1;
    if (row.formation > 0) titularTotals.distinctFormationPros += 1;
    if (row.abs > 0) titularTotals.distinctAbsPros += 1;

    titularRows.push(row);
  }

  for (let i = 0; i < 12; i++) {
    monthlyBreakdown[i].distinctVacataires = monthlyVacSet[i].size;
  }

  titularRows.sort(
    (a, b) =>
      b.totalAbsences - a.totalAbsences ||
      b.am - a.am ||
      a.pro.fullName.localeCompare(b.pro.fullName)
  );

  vacataireRows.sort(
    (a, b) =>
      b.vacations - a.vacations ||
      a.pro.fullName.localeCompare(b.pro.fullName)
  );

  const vacatairesSolicitedCount = vacataireRows.filter((r) => r.vacations > 0).length;

  return {
    titularTotals,
    titularRows,
    vacatairesSolicitedCount,
    vacationsTotal,
    vacationsHours: Math.round(vacationsHours * 100) / 100,
    vacationsByUnit,
    vacationsByReason,
    vacataireRows,
    monthlyBreakdown,
  };
}

function csvEscape(v: string | number): string {
  const s = String(v ?? '');
  if (/[;"\n\r]/.test(s)) {
    return `"${s.replace(/"/g, '""')}"`;
  }
  return s;
}

export function buildAdminStatsCsv(
  stats: AdminStatsResult,
  year: number,
  periodLabel: string
): string {
  const lines: string[] = [];
  lines.push(`Bilan Admin Planning MAS ${year} - ${periodLabel}`);
  lines.push('');
  lines.push('SYNTHESE VACATAIRES');
  lines.push(['Indicateur', 'Valeur'].join(';'));
  lines.push(['Vacataires distincts sollicites', stats.vacatairesSolicitedCount].join(';'));
  lines.push(['Vacations realisees (jours)', stats.vacationsTotal].join(';'));
  lines.push(['Heures nettes vacataires', stats.vacationsHours].join(';'));
  lines.push('');
  lines.push('DETAIL VACATAIRES');
  lines.push(['Nom', 'Role', 'Vacations (j)', 'Heures nettes', 'U1', 'U2', 'U3'].join(';'));
  for (const r of stats.vacataireRows) {
    lines.push(
      [
        csvEscape(r.pro.fullName),
        csvEscape(r.pro.role),
        r.vacations,
        r.netHours,
        r.units.U1 ?? 0,
        r.units.U2 ?? 0,
        r.units.U3 ?? 0,
      ].join(';')
    );
  }
  lines.push('');
  lines.push('DETAIL TITULAIRES (ABSENCES, FORMATIONS & ACTIVITE)');
  lines.push(
    ['Nom', 'Unite', 'Role', 'AM (Maladie)', 'Formation (F)', 'CP', 'ABS', 'RCF', 'MT', 'EF/EM', 'PV', 'HS', 'Jours travailles'].join(';')
  );
  for (const r of stats.titularRows) {
    lines.push(
      [
        csvEscape(r.pro.fullName),
        csvEscape(r.pro.defaultUnit),
        csvEscape(r.pro.role),
        r.am,
        r.formation,
        r.cp,
        r.abs,
        r.rcf,
        r.mt,
        r.efEm,
        r.pv,
        r.hs,
        r.workedDays,
      ].join(';')
    );
  }
  lines.push('');
  lines.push('EVOLUTION MENSUELLE');
  lines.push(['Mois', 'AM (j)', 'Formation (j)', 'Autres absences (j)', 'Vacations (j)', 'Vacataires distincts'].join(';'));
  for (const m of stats.monthlyBreakdown) {
    lines.push(
      [
        csvEscape(MONTHS_FR[m.month - 1]),
        m.amDays,
        m.formationDays,
        m.otherAbsenceDays,
        m.vacationsCount,
        m.distinctVacataires,
      ].join(';')
    );
  }

  return '\uFEFF' + lines.join('\r\n');
}
