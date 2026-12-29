export type UnitId = 'U1' | 'U2' | 'U3' | 'VAC' | 'CDD' | 'STAGIAIRE' | 'A_REMPLACER' | 'HUBLO' | string;

export type DispositifId =
  | 'AS_JOUR'
  | 'AS_NUIT'
  | 'IDE_JOUR'
  | 'IDE_NUIT'
  | 'ASR_ASL'
  | 'AS_EDUC_MDRA'
  | string;

export interface DispositifOption {
  id: DispositifId;
  label: string;
  shortLabel: string;
  description: string;
  defaultRole: string;
}

export type NetVieGroup = 'A' | 'B' | null;

export type ShiftCategory = 'work' | 'rest' | 'leave' | 'training' | 'absence' | 'vacant' | 'unknown';

export type AppTab = 'day' | 'week' | 'month' | 'sharepoint' | 'admin';

export interface ShiftRule {
  code: string;
  label: string;
  startTime: string;
  endTime: string;
  pauseStart: string;
  pauseEnd: string;
  pauseMinutes: number;
  netHours: number;
  grossHours: number;
  category: ShiftCategory;
  /** Décalage éventuel en minutes appliqué si Groupe B (ex. 30 min pour M2a 13h-14h -> M2b 13h30-14h30) */
  groupBPauseOffsetMinutes?: number;
}

export interface DayEntry {
  date: string; // YYYY-MM-DD (temps local)
  rawValue: string;
  category: ShiftCategory;
  shiftCode: string; // Ex: M1, M2a, M2b, M3, RH, NT, CP, AM...
  baseShiftCode?: string; // Ex: M1 quand la cellule vaut "U3 M1 RCF" ou "M1 CP"
  motifCode?: string; // Ex: MT, AM, F, ABS, RCF, CP, PV, HS, TR, EF, EM
  motifLabel?: string; // Libellé humain du motif (ex: "Mi-temps", "Formation")
  /** Titulaire malade / en formation / absent / remplacé dont l'horaire reste affiché en gris */
  isGreyedOut?: boolean;
  /** Motif remplacé lorsqu'il s'agit d'un vacataire actif (ex: "Arrêt maladie", "Congés payés") */
  replacementReason?: string;
  /** Semaine dans le cycle d'équité de 6 semaines (1 à 6) */
  cycleWeekNumber?: number;
  label: string;
  startTime?: string;
  endTime?: string;
  pauseStart?: string;
  pauseEnd?: string;
  pauseMinutes?: number;
  netHours: number;
  grossHours: number;
  unit: UnitId;
  netVieGroup: NetVieGroup;
  pauseStaggeredWithBinome?: boolean;
  isReplacement?: boolean;
  note?: string;
}

export interface Professional {
  id: string;
  fullName: string;
  firstName: string;
  lastName: string;
  role: string;
  defaultUnit: UnitId;
  /** Phase / Groupe Pause & NetVie de base (A ou B) lu dans la colonne D ("Pause : A/B") */
  defaultPhase?: NetVieGroup;
  /** Indique si la ligne appartient au bloc Remplacements / Vacataires */
  isVacataire?: boolean;
  /** Indique si la colonne DISTRIB MEDOCS vaut "OUI" */
  distribMedocs?: boolean;
  /** Sous-catégorie éventuelle (CDD, Stagiaire, Poste vacant, Hublo, À remplacer) */
  contractTag?: string;
  entries: Record<string, DayEntry>;
}

export interface SharePointSource {
  id: string;
  label: string;
  year: number;
  dispositif: DispositifId;
  url: string;
  /** Optionnel : URL directe HTTPS (ex. flux Power Automate) renvoyant le fichier .xlsx sans Client ID Azure */
  directSyncUrl?: string;
  lastSyncedAt?: string;
  isDefault?: boolean;
  sourceType: 'sharepoint' | 'excel' | 'demo';
}

export interface ParserMappingConfig {
  headerRowOverride?: number | null;
  nameColOverride?: number | null;
  roleColOverride?: number | null;
  unitColOverride?: number | null;
  defaultYear: number;
}

export interface AzureAuthConfig {
  clientId: string;
  tenantId: string;
  /** Email pro sauvegardé uniquement en localStorage pour pré-remplir la page Microsoft 365 */
  loginHint?: string;
  /** Ajouter le scope Sites.Read.All (utile pour le fallback site + GUID doc2.aspx) */
  includeSitesScope?: boolean;
}

export interface PlanningDataset {
  sourceId: string;
  year: number;
  dispositif?: DispositifId;
  planningKey?: string;
  title: string;
  updatedAt: string;
  origin: 'demo' | 'excel' | 'sharepoint' | 'cloud';
  professionals: Professional[];
  availableMonths: number[]; // 1..12
  sheetNames: string[];
  publishedBy?: string;
}

export interface CloudPlanningSummary {
  planningKey: string;
  dispositif: DispositifId;
  year: number;
  title: string;
  sourceId: string;
  updatedAt: string;
  publishedBy?: string;
  proCount: number;
  availableMonths: number[];
  isLegacyActive?: boolean;
}

export interface ParsedSharePointUrl {
  originalUrl: string;
  isValid: boolean;
  hostname: string;
  sitePath: string;
  sourcedocGuid: string | null;
  siteRelativePath?: string | null;
  shareId: string;
  isExcelLink: boolean;
  error?: string;
}

export interface AdminSyncConfig {
  gatewayUrl: string;
  sources: SharePointSource[];
  updatedAt: string;
  updatedBy?: string;
}
