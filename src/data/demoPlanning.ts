import type { DayEntry, NetVieGroup, PlanningDataset, Professional, ShiftRule, UnitId } from '../types/planning';
import { getDaysInMonth, toDateKey } from '../utils/dateUtils';
import { DEFAULT_SHIFT_RULES, MOTIF_LABELS } from './defaultConfig';
import { applySixWeekEquity } from '../services/equityEngine';

interface DemoProSeed {
  id: string;
  firstName: string;
  lastName: string;
  role: string;
  unit: UnitId;
  phase: NetVieGroup;
  distribMedocs?: boolean;
  isVacataire?: boolean;
  patternOffset: number;
}

const DEMO_PROS: DemoProSeed[] = [
  // Unité 1 (U1)
  { id: 'u1-camille-bernard', firstName: 'Camille', lastName: 'Bernard', role: 'AS', unit: 'U1', phase: 'A', distribMedocs: true, patternOffset: 0 },
  { id: 'u1-lucas-moreau', firstName: 'Lucas', lastName: 'Moreau', role: 'AES', unit: 'U1', phase: 'B', patternOffset: 1 },
  { id: 'u1-ines-diallo', firstName: 'Inès', lastName: 'Diallo', role: 'AMP', unit: 'U1', phase: 'A', patternOffset: 2 },
  { id: 'u1-thomas-petit', firstName: 'Thomas', lastName: 'Petit', role: 'AS', unit: 'U1', phase: 'B', distribMedocs: true, patternOffset: 3 },

  // Unité 2 (U2)
  { id: 'u2-lea-laurent', firstName: 'Léa', lastName: 'Laurent', role: 'AES', unit: 'U2', phase: 'A', patternOffset: 0 },
  { id: 'u2-karim-haddad', firstName: 'Karim', lastName: 'Haddad', role: 'AS', unit: 'U2', phase: 'B', distribMedocs: true, patternOffset: 1 },
  { id: 'u2-chloe-mercier', firstName: 'Chloé', lastName: 'Mercier', role: 'AMP', unit: 'U2', phase: 'A', patternOffset: 2 },
  { id: 'u2-nathan-girard', firstName: 'Nathan', lastName: 'Girard', role: 'AES', unit: 'U2', phase: 'B', patternOffset: 3 },

  // Unité 3 (U3)
  { id: 'u3-claire-dupont', firstName: 'Claire', lastName: 'Dupont', role: 'AS', unit: 'U3', phase: 'A', distribMedocs: true, patternOffset: 0 },
  { id: 'u3-mehdi-kaci', firstName: 'Mehdi', lastName: 'Kaci', role: 'AES', unit: 'U3', phase: 'B', patternOffset: 1 },
  { id: 'u3-manon-lefevre', firstName: 'Manon', lastName: 'Lefèvre', role: 'AMP', unit: 'U3', phase: 'A', patternOffset: 2 },
  { id: 'u3-david-nguyen', firstName: 'David', lastName: 'Nguyen', role: 'AS', unit: 'U3', phase: 'B', patternOffset: 3 },

  // Vacataires / Remplacements
  { id: 'vac-sofia-benali', firstName: 'Sofia', lastName: 'Benali', role: 'Vacataire AS', unit: 'VAC', phase: null, isVacataire: true, patternOffset: 0 },
  { id: 'vac-adam-toure', firstName: 'Adam', lastName: 'Touré', role: 'Vacataire AES', unit: 'VAC', phase: null, isVacataire: true, patternOffset: 1 },
];

const UNIT_CYCLES: string[][] = [
  ['M1', 'M1', 'M2', 'RH', 'RH', 'M2', 'M2', 'NT', 'RH', 'M3', 'M1', 'M1', 'RH', 'NT'],
  ['M2', 'M2', 'RH', 'M1', 'M3', 'RH', 'RH', 'M2', 'M1', 'NT', 'M3', 'M2', 'RH', 'RH'],
  ['RH', 'M3', 'M1', 'M2', 'NT', 'RH', 'M3', 'M1', 'M2', 'M1', 'RH', 'RH', 'M2', 'M2'],
  ['M3', 'RH', 'M2', 'NT', 'M1', 'M1', 'M1', 'RH', 'M3', 'M2', 'RH', 'M3', 'NT', 'RH'],
];

function findRule(code: string, rules: ShiftRule[]): ShiftRule | undefined {
  return rules.find((r) => r.code.toUpperCase() === code.toUpperCase());
}

/**
 * Génère de façon déterministe un planning de démonstration annuel fidèle au vrai format
 * `PLANNING AS JOUR 2027.xlsx` (`U1`, `U2`, `U3`, `Vacataires`, `M1=07h-16h`, `M2=08h-20h`, `M3=09h30-21h30`, `Pause A/B`).
 */
export function generateDemoPlanning(year = 2027, rules: ShiftRule[] = DEFAULT_SHIFT_RULES): PlanningDataset {
  const professionals: Professional[] = DEMO_PROS.map((seed) => ({
    id: seed.id,
    fullName: `${seed.firstName} ${seed.lastName}`,
    firstName: seed.firstName,
    lastName: seed.lastName,
    role: seed.role,
    defaultUnit: seed.unit,
    defaultPhase: seed.phase,
    distribMedocs: seed.distribMedocs,
    isVacataire: seed.isVacataire,
    contractTag: seed.isVacataire ? 'Vacataire' : undefined,
    entries: {},
  }));

  const startEpoch = new Date(year, 0, 1, 12, 0, 0, 0).getTime();

  const monthsToGen: Array<{ y: number; m: number }> = [];
  for (let m = 1; m <= 12; m++) monthsToGen.push({ y: year, m });
  if (year > 2020) monthsToGen.unshift({ y: year - 1, m: 12 }); // inclure déc. 2026 pour la date actuelle

  for (const { y, m } of monthsToGen) {
    const dim = getDaysInMonth(y, m);
    for (let d = 1; d <= dim; d++) {
      const dt = new Date(y, m - 1, d, 12, 0, 0, 0);
      const dateKey = toDateKey(dt);
      const dayIndex = Math.floor((dt.getTime() - startEpoch) / 86400000);
      const cycleIdx = ((dayIndex % 14) + 14) % 14;

      DEMO_PROS.forEach((seed, proIdx) => {
        const pro = professionals[proIdx];

        if (seed.isVacataire) {
          // Quelques remplacements réalistes sur U1 / U2 / U3 (ex: "U1 M1 F", "U2 M2 MT", "U3 M3")
          const hit = (Math.abs(dayIndex) + proIdx * 3) % 5 === 0;
          if (!hit) return;
          const targetUnit: UnitId = (['U1', 'U2', 'U3'] as const)[(((dayIndex + proIdx) % 3) + 3) % 3];
          const shiftCode = (['M1', 'M2', 'M3'] as const)[(((dayIndex + proIdx * 2) % 3) + 3) % 3];
          const motif =
            (Math.abs(dayIndex) + proIdx) % 15 === 0
              ? 'F'
              : (Math.abs(dayIndex) + proIdx) % 10 === 0
              ? 'MT'
              : undefined;
          const rule = findRule(shiftCode, rules) ?? DEFAULT_SHIFT_RULES[0];
          const rawValue = motif ? `${targetUnit} ${shiftCode} ${motif}` : `${targetUnit} ${shiftCode}`;
          const entry: DayEntry = {
            date: dateKey,
            rawValue,
            category: motif === 'F' ? 'training' : 'work',
            shiftCode: motif ? `${shiftCode} ${motif}` : shiftCode,
            baseShiftCode: shiftCode,
            motifCode: motif,
            motifLabel: motif ? MOTIF_LABELS[motif] : undefined,
            label: motif ? `${rule.label} · ${MOTIF_LABELS[motif]}` : rule.label,
            startTime: rule.startTime || undefined,
            endTime: rule.endTime || undefined,
            pauseStart: rule.pauseStart || undefined,
            pauseEnd: rule.pauseEnd || undefined,
            pauseMinutes: rule.pauseMinutes || undefined,
            netHours: rule.netHours,
            grossHours: rule.grossHours,
            unit: targetUnit,
            netVieGroup: null,
            isReplacement: true,
          };
          pro.entries[dateKey] = entry;
          return;
        }

        let code = UNIT_CYCLES[seed.patternOffset % UNIT_CYCLES.length][cycleIdx];
        let motif: string | undefined;

        if (m === 8 && d >= 3 && d <= 14 && proIdx % 4 === 0) {
          motif = 'CP';
        } else if (m === 1 && d === 6 && proIdx === 1) {
          motif = 'F';
        } else if (m === 12 && d === 28 && proIdx === 0) {
          motif = 'MT';
        } else if (m === 1 && d === 12 && proIdx === 5) {
          motif = 'RCF';
        }

        const rule = findRule(code, rules) ?? DEFAULT_SHIFT_RULES[0];
        const isWorkBase = rule.category === 'work';

        if (motif && (motif === 'CP' || motif === 'RCF')) {
          pro.entries[dateKey] = {
            date: dateKey,
            rawValue: isWorkBase ? `${code} ${motif}` : motif,
            category: motif === 'CP' ? 'leave' : 'rest',
            shiftCode: isWorkBase ? `${code} ${motif}` : motif,
            baseShiftCode: isWorkBase ? code : undefined,
            motifCode: motif,
            motifLabel: MOTIF_LABELS[motif],
            label: MOTIF_LABELS[motif],
            netHours: 0,
            grossHours: 0,
            unit: seed.unit,
            netVieGroup: null,
          };
          return;
        }

        pro.entries[dateKey] = {
          date: dateKey,
          rawValue: motif && isWorkBase ? `${code} ${motif}` : code,
          category: motif === 'F' ? 'training' : rule.category,
          shiftCode: motif && isWorkBase ? `${code} ${motif}` : code,
          baseShiftCode: isWorkBase ? code : undefined,
          motifCode: isWorkBase ? motif : undefined,
          motifLabel: motif && isWorkBase ? MOTIF_LABELS[motif] : undefined,
          label: motif && isWorkBase ? `${rule.label} · ${MOTIF_LABELS[motif]}` : rule.label,
          startTime: rule.startTime || undefined,
          endTime: rule.endTime || undefined,
          pauseStart: rule.pauseStart || undefined,
          pauseEnd: rule.pauseEnd || undefined,
          pauseMinutes: rule.pauseMinutes || undefined,
          netHours: rule.netHours,
          grossHours: rule.grossHours,
          unit: seed.unit,
          netVieGroup: isWorkBase ? seed.phase : null,
        };
      });
    }
  }

  const rawDemo: PlanningDataset = {
    sourceId: 'demo-mas-2027',
    year,
    title: `PLANNING AS JOUR ${year} (Démo)`,
    updatedAt: new Date().toISOString(),
    origin: 'demo',
    professionals,
    availableMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12],
    sheetNames: ['JAN', 'FEV', 'MARS', 'AVRIL', 'MAI', 'JUIN', 'JUIL', 'AOUT', 'SEPTEMBRE', 'OCT', 'Nov', 'DEC'],
  };
  return applySixWeekEquity(rawDemo, rules, true);
}
