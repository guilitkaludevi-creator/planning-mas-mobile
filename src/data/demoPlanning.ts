import type { DayEntry, NetVieGroup, PlanningDataset, Professional, ShiftRule, UnitId } from '../types/planning';
import { getDaysInMonth, shiftTimeRange, toDateKey } from '../utils/dateUtils';
import { DEFAULT_SHIFT_RULES } from './defaultConfig';

interface DemoProSeed {
  id: string;
  firstName: string;
  lastName: string;
  role: string;
  unit: UnitId;
  patternOffset: number;
  isNight?: boolean;
  isTransversal?: boolean;
}

const DEMO_PROS: DemoProSeed[] = [
  // M1 (6 pros)
  { id: 'm1-camille-bernard', firstName: 'Camille', lastName: 'Bernard', role: 'Aide-soignante', unit: 'M1', patternOffset: 0 },
  { id: 'm1-lucas-moreau', firstName: 'Lucas', lastName: 'Moreau', role: 'AES / AMP', unit: 'M1', patternOffset: 1 },
  { id: 'm1-ines-diallo', firstName: 'Inès', lastName: 'Diallo', role: 'Éducatrice spéc.', unit: 'M1', patternOffset: 2 },
  { id: 'm1-thomas-petit', firstName: 'Thomas', lastName: 'Petit', role: 'Aide-soignant', unit: 'M1', patternOffset: 3 },
  { id: 'm1-sarah-benali', firstName: 'Sarah', lastName: 'Benali', role: 'AES / AMP', unit: 'M1', patternOffset: 4 },
  { id: 'm1-julien-roux', firstName: 'Julien', lastName: 'Roux', role: 'IDE', unit: 'M1', patternOffset: 5 },

  // M2 (6 pros)
  { id: 'm2-lea-laurent', firstName: 'Léa', lastName: 'Laurent', role: 'AES / AMP', unit: 'M2', patternOffset: 0 },
  { id: 'm2-karim-haddad', firstName: 'Karim', lastName: 'Haddad', role: 'Aide-soignant', unit: 'M2', patternOffset: 1 },
  { id: 'm2-chloe-mercier', firstName: 'Chloé', lastName: 'Mercier', role: 'Éducatrice spéc.', unit: 'M2', patternOffset: 2 },
  { id: 'm2-nathan-girard', firstName: 'Nathan', lastName: 'Girard', role: 'AES / AMP', unit: 'M2', patternOffset: 3 },
  { id: 'm2-amina-toure', firstName: 'Amina', lastName: 'Touré', role: 'Aide-soignante', unit: 'M2', patternOffset: 4 },
  { id: 'm2-mathieu-faure', firstName: 'Mathieu', lastName: 'Faure', role: 'IDE', unit: 'M2', patternOffset: 5 },

  // M3 (4 pros)
  { id: 'm3-claire-dupont', firstName: 'Claire', lastName: 'Dupont', role: 'Aide-soignante', unit: 'M3', patternOffset: 0 },
  { id: 'm3-mehdi-kaci', firstName: 'Mehdi', lastName: 'Kaci', role: 'AES / AMP', unit: 'M3', patternOffset: 1 },
  { id: 'm3-manon-lefevre', firstName: 'Manon', lastName: 'Lefèvre', role: 'Éducatrice spéc.', unit: 'M3', patternOffset: 2 },
  { id: 'm3-david-nguyen', firstName: 'David', lastName: 'Nguyen', role: 'AES / AMP', unit: 'M3', patternOffset: 3 },

  // Nuit & Transversal (2 pros)
  { id: 'nuit-omar-sy', firstName: 'Omar', lastName: 'Sy', role: 'Veilleur de nuit', unit: 'NUIT', patternOffset: 0, isNight: true },
  { id: 'trans-sophie-martin', firstName: 'Sophie', lastName: 'Martin', role: 'IDE Coordinatrice', unit: 'TRANSVERSAL', patternOffset: 0, isTransversal: true },
];

// Cycles de 14 jours réalistes basés sur les amplitudes MAS réelles
const DAY_CYCLES_6: string[][] = [
  ['7h-14h30', '7h-14h30', '11h-21h30', 'RH', 'RH', '9h-21h30', '9h-21h30', 'RH', 'RH', '11h-21h30', '7h-14h30', '7h-14h30', 'RH', 'RH'],
  ['11h-21h30', '11h-21h30', 'RH', '7h-14h30', '11h-21h30', 'RH', 'RH', '9h15-21h00', '7h-14h30', 'RH', '11h-21h30', '9h15-21h00', 'RH', 'RH'],
  ['RH', '9h15-21h00', '7h-14h30', '11h-21h30', 'RH', 'RH', '11h-21h30', '7h-14h30', '11h-21h30', '7h-14h30', 'RH', 'RH', '9h-21h30', '9h-21h30'],
  ['9h15-21h00', 'RH', '9h15-21h00', 'RH', '7h-14h30', '7h-14h30', '7h-14h30', 'RH', '9h15-21h00', '9h15-21h00', 'RH', '11h-21h30', 'RH', 'RH'],
  ['7h-14h30', '8h-15h30', 'RH', '9h15-21h00', '9h15-21h00', 'RH', 'RH', '11h-21h30', '7h-14h30', 'RH', '8h-15h30', '7h-14h30', '11h-21h30', '11h-21h30'],
  ['8h-15h30', '7h-14h30', '14h-21h30', '14h-21h30', 'RH', '11h-21h30', 'RH', '7h-14h30', 'RH', '14h-21h30', '9h15-21h00', 'RH', '7h-14h30', '7h-14h30'],
];

const NIGHT_CYCLE = ['21h-07h', '21h-07h', 'RH', 'RH', '21h-07h', '21h-07h', '21h-07h', 'RH', 'RH', '21h-07h', '21h-07h', 'RH', 'RH', '21h-07h'];
const TRANS_CYCLE = ['8h-15h30', '9h15-21h00', '8h-15h30', '8h-15h30', '7h-14h30', 'RH', 'RH', '8h-15h30', '8h-15h30', '9h15-21h00', '8h-15h30', '7h-14h30', 'RH', 'RH'];

const SAMPLE_NOTES = [
  'Relève pluridisciplinaire à 14h15',
  'Synthèse projet personnalisé à 14h00',
  'Accompagnement rendez-vous médical',
  'Atelier sensoriel & médiation animale',
  'Vérification transmissions NetVie',
  'Sortie extérieure avec 3 résidents',
];

function findRule(code: string, rules: ShiftRule[]): ShiftRule | undefined {
  return rules.find((r) => r.code.toLowerCase() === code.toLowerCase());
}

function buildEntryFromRule(
  dateKey: string,
  unit: UnitId,
  rule: ShiftRule,
  netVieGroup: NetVieGroup,
  note?: string
): DayEntry {
  const isWork = rule.category === 'work' || rule.category === 'training';
  let pauseStart = rule.pauseStart || undefined;
  let pauseEnd = rule.pauseEnd || undefined;
  let pauseStaggered = false;

  if (
    isWork &&
    netVieGroup === 'B' &&
    pauseStart &&
    pauseEnd &&
    rule.groupBPauseOffsetMinutes &&
    rule.groupBPauseOffsetMinutes > 0
  ) {
    const shifted = shiftTimeRange(pauseStart, pauseEnd, rule.groupBPauseOffsetMinutes);
    pauseStart = shifted.start;
    pauseEnd = shifted.end;
    pauseStaggered = true;
  }

  const rawParts: string[] = [];
  if (isWork && (unit === 'M1' || unit === 'M2' || unit === 'M3')) {
    rawParts.push(unit);
    if (netVieGroup) rawParts.push(netVieGroup);
  }
  rawParts.push(rule.code);
  if (note) rawParts.push(`(${note})`);

  return {
    date: dateKey,
    rawValue: rawParts.join(' '),
    category: rule.category,
    shiftCode: rule.code,
    label: rule.label,
    startTime: rule.startTime || undefined,
    endTime: rule.endTime || undefined,
    pauseStart,
    pauseEnd,
    pauseMinutes: rule.pauseMinutes || undefined,
    netHours: rule.netHours,
    grossHours: rule.grossHours,
    unit,
    netVieGroup: isWork && (unit === 'M1' || unit === 'M2' || unit === 'M3') ? netVieGroup : null,
    pauseStaggeredWithBinome: pauseStaggered,
    note,
  };
}

/**
 * Génère de façon déterministe un planning de démonstration annuel complet (12 mois)
 * avec attribution cohérente des mentions NetVie A et B sur M1, M2, M3.
 */
export function generateDemoPlanning(year = 2026, rules: ShiftRule[] = DEFAULT_SHIFT_RULES): PlanningDataset {
  const professionals: Professional[] = DEMO_PROS.map((seed) => ({
    id: seed.id,
    fullName: `${seed.firstName} ${seed.lastName}`,
    firstName: seed.firstName,
    lastName: seed.lastName,
    role: seed.role,
    defaultUnit: seed.unit,
    entries: {},
  }));

  const startEpoch = new Date(year, 0, 1, 12, 0, 0, 0).getTime();

  // Générer sur les 12 mois de l'année + janvier de l'année suivante pour fluidité fin d'année
  const monthsToGenerate: Array<{ y: number; m: number }> = [];
  for (let m = 1; m <= 12; m++) {
    monthsToGenerate.push({ y: year, m });
  }
  monthsToGenerate.push({ y: year + 1, m: 1 });

  for (const { y, m } of monthsToGenerate) {
    const dim = getDaysInMonth(y, m);
    for (let d = 1; d <= dim; d++) {
      const dt = new Date(y, m - 1, d, 12, 0, 0, 0);
      const dateKey = toDateKey(dt);
      const dayIndex = Math.floor((dt.getTime() - startEpoch) / 86400000);

      // Par unité, on affecte en alternance A puis B parmi les présents pour garantir la couverture NetVie
      const unitCounters: Record<string, number> = { M1: 0, M2: 0, M3: 0 };

      DEMO_PROS.forEach((seed, proIdx) => {
        const pro = professionals[proIdx];
        const cycleIdx = ((dayIndex % 14) + 14) % 14;
        let code = 'RH';

        if (seed.isNight) {
          code = NIGHT_CYCLE[cycleIdx];
        } else if (seed.isTransversal) {
          code = TRANS_CYCLE[cycleIdx];
        } else {
          code = DAY_CYCLES_6[seed.patternOffset % DAY_CYCLES_6.length][cycleIdx];
        }

        // Quelques congés / formations réalistes et déterministes
        if (m === 8 && d >= 3 && d <= 16 && (proIdx === 0 || proIdx === 6 || proIdx === 12)) {
          code = 'CA';
        } else if (m === 4 && d >= 13 && d <= 17 && (proIdx === 2 || proIdx === 8)) {
          code = 'CT';
        } else if (m === 12 && d >= 21 && d <= 24 && proIdx === 3) {
          code = 'CA';
        } else if (m === 12 && d === 29 && proIdx === 1) {
          code = 'RTT';
        } else if (d === 15 && m % 3 === 0 && proIdx === 4) {
          code = 'F';
        } else if (m === 12 && d === 28 && proIdx === 14) {
          code = 'F';
        }

        // Fallback au cas où une règle aurait été modifiée
        const rule =
          findRule(code, rules) ||
          findRule('7h-14h30', rules) ||
          DEFAULT_SHIFT_RULES[0];

        let group: NetVieGroup = null;
        if (
          rule.category === 'work' &&
          (seed.unit === 'M1' || seed.unit === 'M2' || seed.unit === 'M3')
        ) {
          // Alternance hebdomadaire pour plus de réalisme + équilibre A/B quotidien
          const weekFlip = Math.floor(dayIndex / 7) % 2;
          const idxInUnit = unitCounters[seed.unit] ?? 0;
          group = (idxInUnit + weekFlip) % 2 === 0 ? 'A' : 'B';
          unitCounters[seed.unit] = idxInUnit + 1;
        }

        let note: string | undefined;
        if (rule.category === 'work' && ((dayIndex + proIdx * 5) % 13 === 0)) {
          note = SAMPLE_NOTES[(dayIndex + proIdx) % SAMPLE_NOTES.length];
        }

        pro.entries[dateKey] = buildEntryFromRule(dateKey, seed.unit, rule, group, note);
      });
    }
  }

  return {
    sourceId: 'demo-mas-2026',
    year,
    title: `Planning MAS ${year} (Démo réaliste)`,
    updatedAt: new Date().toISOString(),
    origin: 'demo',
    professionals,
    availableMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12],
    sheetNames: ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin', 'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'],
  };
}
