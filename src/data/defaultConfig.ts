import type {
  AzureAuthConfig,
  DispositifId,
  DispositifOption,
  ParserMappingConfig,
  SharePointSource,
  ShiftRule,
} from '../types/planning';

export const DISPOSITIFS: DispositifOption[] = [
  {
    id: 'AS_JOUR',
    label: 'AS Jour',
    shortLabel: 'AS Jour',
    description: 'Aides-soignants / AES de jour (M1 / M2 / M3)',
    defaultRole: 'AS',
  },
  {
    id: 'AS_NUIT',
    label: 'AS Nuit',
    shortLabel: 'AS Nuit',
    description: 'Aides-soignants / AES de nuit',
    defaultRole: 'AS Nuit',
  },
  {
    id: 'IDE_JOUR',
    label: 'IDE Jour',
    shortLabel: 'IDE Jour',
    description: 'Infirmiers diplômés d’État de jour',
    defaultRole: 'IDE',
  },
  {
    id: 'IDE_NUIT',
    label: 'IDE Nuit',
    shortLabel: 'IDE Nuit',
    description: 'Infirmiers diplômés d’État de nuit',
    defaultRole: 'IDE Nuit',
  },
  {
    id: 'ASR_ASL',
    label: 'ASR / ASL',
    shortLabel: 'ASR / ASL',
    description: 'Agents de services / Logistique / Restauration',
    defaultRole: 'ASR / ASL',
  },
  {
    id: 'AS_EDUC_MDRA',
    label: 'AS / Éduc MDRA',
    shortLabel: 'MDRA',
    description: 'AS / Éducateurs MDRA',
    defaultRole: 'AS / Éduc MDRA',
  },
];

export function buildPlanningKey(dispositif: DispositifId, year: number): string {
  const clean = String(dispositif || 'AS_JOUR')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '') || 'as_jour';
  return `${clean}_${year}`;
}

export function getDispositifOption(id?: DispositifId): DispositifOption {
  const found = DISPOSITIFS.find((d) => d.id === id);
  if (found) return found;
  const fallback = String(id || 'AS_JOUR').replace(/_/g, ' ').trim();
  return {
    id: id || 'AS_JOUR',
    label: fallback || 'AS Jour',
    shortLabel: fallback || 'AS Jour',
    description: 'Dispositif personnalisé',
    defaultRole: fallback || 'Pro',
  };
}

export function getDispositifLabel(id?: DispositifId): string {
  return getDispositifOption(id).label;
}

export function getDispositifShortLabel(id?: DispositifId): string {
  return getDispositifOption(id).shortLabel;
}

export function inferDispositifFromText(text: string): DispositifId | null {
  const n = String(text || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
  if (!n) return null;
  if (/\bmdra\b/.test(n)) return 'AS_EDUC_MDRA';
  if (/\b(asr|asl)\b/.test(n)) return 'ASR_ASL';
  if (/\bide\b/.test(n)) {
    return /\bnuit\b/.test(n) ? 'IDE_NUIT' : 'IDE_JOUR';
  }
  if (/\bas\b/.test(n) || /\baes\b/.test(n)) {
    return /\bnuit\b/.test(n) ? 'AS_NUIT' : 'AS_JOUR';
  }
  return null;
}

export const DEFAULT_SHAREPOINT_URL =
  import.meta.env.VITE_DEFAULT_SHAREPOINT_URL ||
  'https://fsjdparis.sharepoint.com/:x:/r/sites/planningmas-tidf-EquipeEncadrement/_layouts/15/doc2.aspx?action=edit&sourcedoc=%7Bfaf9204e-0363-4774-94c0-3c2b695f8e13%7D&wdExp=TEAMS-TREATMENT&web=1';

export const DEFAULT_SOURCES: SharePointSource[] = [
  {
    id: 'sp-as-jour-2027',
    label: 'PLANNING AS JOUR 2027',
    year: 2027,
    dispositif: 'AS_JOUR',
    url: DEFAULT_SHAREPOINT_URL,
    isDefault: true,
    sourceType: 'sharepoint',
  },
];

export const DEFAULT_AZURE_CONFIG: AzureAuthConfig = {
  clientId: import.meta.env.VITE_AZURE_CLIENT_ID || '',
  tenantId: import.meta.env.VITE_AZURE_TENANT_ID || 'organizations',
  loginHint: '',
  includeSitesScope: false,
};

export function getCurrentYearPair(now: Date = new Date()): [number, number] {
  const y = now.getFullYear();
  return [y, y + 1];
}

export const DEFAULT_MAPPING_CONFIG: ParserMappingConfig = {
  headerRowOverride: null,
  nameColOverride: null,
  roleColOverride: null,
  unitColOverride: null,
  defaultYear: new Date().getFullYear(),
};

export const AS_JOUR_2026_SHIFT_OVERRIDES: Record<string, Partial<ShiftRule>> = {
  M1: {
    label: 'Poste M1 (Matin)',
    startTime: '07:00',
    endTime: '18:00',
    pauseStart: '11:30',
    pauseEnd: '12:30',
    pauseMinutes: 60,
    netHours: 10.0,
    grossHours: 11.0,
    groupBPauseOffsetMinutes: 0,
  },
  M2: {
    label: 'Poste M2 (Journée)',
    startTime: '08:30',
    endTime: '19:30',
    pauseStart: '13:00',
    pauseEnd: '14:00',
    pauseMinutes: 60,
    netHours: 10.0,
    grossHours: 11.0,
    groupBPauseOffsetMinutes: 30,
  },
  M3: {
    label: 'Poste M3 (Soir)',
    startTime: '10:30',
    endTime: '21:30',
    pauseStart: '13:30',
    pauseEnd: '14:30',
    pauseMinutes: 60,
    netHours: 10.0,
    grossHours: 11.0,
    groupBPauseOffsetMinutes: 0,
  },
};

export function getEffectiveShiftRulesForPlanning(
  baseRules: ShiftRule[],
  dispositif?: DispositifId,
  year?: number
): ShiftRule[] {
  if (dispositif === 'AS_JOUR' && typeof year === 'number' && year <= 2026) {
    return baseRules.map((r) => {
      const ov = AS_JOUR_2026_SHIFT_OVERRIDES[r.code.toUpperCase()];
      return ov ? { ...r, ...ov } : r;
    });
  }
  return baseRules;
}

export const MDRA_TIME_PAUSE_RULES: Array<{
  startTime: string;
  endTime: string;
  pauseMinutes: number;
  netHours: number;
}> = [
  { startTime: '07:00', endTime: '20:00', pauseMinutes: 60, netHours: 12 },
  { startTime: '07:15', endTime: '20:15', pauseMinutes: 60, netHours: 12 },
  { startTime: '08:30', endTime: '21:30', pauseMinutes: 60, netHours: 12 },
  { startTime: '07:00', endTime: '17:30', pauseMinutes: 30, netHours: 10 },
  { startTime: '11:00', endTime: '21:30', pauseMinutes: 30, netHours: 10 },
  { startTime: '08:30', endTime: '19:00', pauseMinutes: 30, netHours: 10 },
  { startTime: '09:30', endTime: '20:00', pauseMinutes: 30, netHours: 10 },
  { startTime: '09:30', endTime: '18:00', pauseMinutes: 30, netHours: 8 },
];

export const NIGHT_SHIFT_UNIT_MAP: Record<string, string> = {
  T1: 'U1',
  T2: 'U2',
  T3: 'U3',
  TM: 'MDRA',
  MDRA: 'MDRA',
  MDRE: 'MDRA',
  TV: 'VOLANT',
  MAS: 'MAS',
  REPIT: 'REPIT',
  INTERNAT: 'INTERNAT',
  T: 'NUIT',
};

/**
 * Règles horaires & motifs réels extraits de PLANNING AS JOUR 2027.xlsx (onglets JAN & Legende).
 */
export const DEFAULT_SHIFT_RULES: ShiftRule[] = [
  {
    code: 'M1',
    label: 'Poste M1 (Matin)',
    startTime: '07:00',
    endTime: '16:00',
    pauseStart: '11:30',
    pauseEnd: '12:30',
    pauseMinutes: 60,
    netHours: 8.0,
    grossHours: 9.0,
    category: 'work',
    groupBPauseOffsetMinutes: 0,
  },
  {
    code: 'M2',
    label: 'Poste M2 (Grande journée)',
    startTime: '08:00',
    endTime: '20:00',
    pauseStart: '13:00',
    pauseEnd: '14:00',
    pauseMinutes: 60,
    netHours: 11.0,
    grossHours: 12.0,
    category: 'work',
    groupBPauseOffsetMinutes: 30, // M2a : 13h00-14h00 · M2b : 13h30-14h30
  },
  {
    code: 'M3',
    label: 'Poste M3 (Soirée longue)',
    startTime: '09:30',
    endTime: '21:30',
    pauseStart: '13:30',
    pauseEnd: '14:30',
    pauseMinutes: 60,
    netHours: 11.0,
    grossHours: 12.0,
    category: 'work',
    groupBPauseOffsetMinutes: 0,
  },
  {
    code: 'M5',
    label: 'Heure supplémentaire',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'work',
  },
  {
    code: 'N1',
    label: 'Poste N1 (Nuit)',
    startTime: '21:00',
    endTime: '07:00',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 10.0,
    grossHours: 10.0,
    category: 'work',
  },
  {
    code: 'N2',
    label: 'Poste N2 (Nuit longue)',
    startTime: '20:45',
    endTime: '07:15',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 10.5,
    grossHours: 10.5,
    category: 'work',
  },
  // Codes Nuit réels (AS_NUIT & IDE_NUIT 2026/2027)
  { code: 'T', label: 'Nuit', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  { code: 'T1', label: 'Nuit Unité 1', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  { code: 'T2', label: 'Nuit Unité 2', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  { code: 'T3', label: 'Nuit Unité 3', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  { code: 'TM', label: 'Nuit Maison des répits', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  { code: 'TV', label: 'Nuit Appartements / Volant', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  { code: 'MAS', label: 'Nuit MAS', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  { code: 'MDRE', label: 'Nuit MDRE', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  { code: 'MDRA', label: 'Nuit MDRA', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  { code: 'REPIT', label: 'Nuit Répit', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  { code: 'INTERNAT', label: 'Nuit Internat', startTime: '21:00', endTime: '07:00', pauseStart: '', pauseEnd: '', pauseMinutes: 0, netHours: 10.0, grossHours: 10.0, category: 'work' },
  // Repos & motifs issus de l'onglet Legende
  {
    code: 'RH',
    label: 'Repos hebdomadaire',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'rest',
  },
  {
    code: 'NT',
    label: 'Non travaillé',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'rest',
  },
  {
    code: 'R',
    label: 'Repos',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'rest',
  },
  {
    code: 'CP',
    label: 'Congés payés',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'leave',
  },
  {
    code: 'CA',
    label: 'Congés annuels',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'leave',
  },
  {
    code: 'CT',
    label: 'Congé trimestriel',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'leave',
  },
  {
    code: 'RTT',
    label: 'RTT',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'leave',
  },
  {
    code: 'RCF',
    label: 'Récupération de jour férié',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'rest',
  },
  {
    code: 'REC',
    label: 'Récupération',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'rest',
  },
  {
    code: 'F',
    label: 'Formation',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'training',
  },
  {
    code: 'AM',
    label: 'Arrêt maladie',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'absence',
  },
  {
    code: 'ABS',
    label: 'Absent',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'absence',
  },
  {
    code: 'EF',
    label: 'Événement familial',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'leave',
  },
  {
    code: 'EM',
    label: 'Enfant malade',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'leave',
  },
  {
    code: 'MT',
    label: 'Mi-temps',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'absence',
  },
  {
    code: 'HS',
    label: 'Heure supplémentaire',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'work',
  },
  {
    code: 'TR',
    label: 'Transfert',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'work',
  },
  {
    code: 'PV',
    label: 'Poste vacant',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'vacant',
  },
  {
    code: 'NP',
    label: 'Non précisé',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'unknown',
  },
  {
    code: 'JF',
    label: 'Jour férié',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'rest',
  },
  {
    code: 'RE',
    label: 'Repos équivalent',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'rest',
  },
  {
    code: 'RJF',
    label: 'Récupération jour férié',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'rest',
  },
  {
    code: 'CS',
    label: 'Congé sans solde',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'leave',
  },
  {
    code: 'C',
    label: 'Congé',
    startTime: '',
    endTime: '',
    pauseStart: '',
    pauseEnd: '',
    pauseMinutes: 0,
    netHours: 0,
    grossHours: 0,
    category: 'leave',
  },
];

export const MOTIF_LABELS: Record<string, string> = {
  ABS: 'Absent',
  NT: 'Non travaillé',
  RH: 'Repos hebdomadaire',
  RE: 'Repos équivalent',
  CP: 'Congés payés',
  CS: 'Congé sans solde',
  C: 'Congé',
  AM: 'Arrêt maladie',
  MT: 'Mi-temps',
  RCF: 'Récupération jour férié',
  RJF: 'Récupération jour férié',
  PV: 'Poste vacant',
  HS: 'Heure supplémentaire',
  TR: 'Transfert',
  F: 'Formation',
  EF: 'Événement familial',
  EM: 'Enfant malade',
  NP: 'Non précisé',
  CA: 'Congés annuels',
  CT: 'Congé trimestriel',
  RTT: 'RTT',
  JF: 'Jour férié',
};

export const UNIT_LABELS: Record<string, string> = {
  U1: 'Unité 1',
  U2: 'Unité 2',
  U3: 'Unité 3',
  MAS: 'MAS',
  MDRA: 'MDRA',
  REPIT: 'Répit',
  VOLANT: 'Volant / Appartements',
  NUIT: 'Nuit',
  IDE: 'IDE',
  INTERNAT: 'Internat',
  ASR_ASL: 'ASR / ASL',
  VAC: 'Vacataires / Remplacements',
  CDD: 'CDD',
  STAGIAIRE: 'Stagiaires',
  A_REMPLACER: 'À remplacer',
  HUBLO: 'Hublo',
};

export const UNIT_SHORT_ORDER = [
  'U1',
  'U2',
  'U3',
  'MAS',
  'MDRA',
  'REPIT',
  'VOLANT',
  'NUIT',
  'IDE',
  'INTERNAT',
  'ASR_ASL',
  'VAC',
  'A_REMPLACER',
  'HUBLO',
  'CDD',
  'STAGIAIRE',
];
