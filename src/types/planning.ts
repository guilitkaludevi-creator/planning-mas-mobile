export type UnitId = 'M1' | 'M2' | 'M3' | 'NUIT' | 'TRANSVERSAL' | string;

export type NetVieGroup = 'A' | 'B' | null;

export type ShiftCategory = 'work' | 'rest' | 'leave' | 'training' | 'absence' | 'unknown';

export type AppTab = 'day' | 'week' | 'month' | 'sharepoint';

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
  /** Décalage en minutes appliqué automatiquement si Groupe B (continuité auprès des résidents) */
  groupBPauseOffsetMinutes?: number;
}

export interface DayEntry {
  date: string; // YYYY-MM-DD (temps local)
  rawValue: string;
  category: ShiftCategory;
  shiftCode: string;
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
  note?: string;
}

export interface Professional {
  id: string;
  fullName: string;
  firstName: string;
  lastName: string;
  role: string;
  defaultUnit: UnitId;
  entries: Record<string, DayEntry>;
}

export interface SharePointSource {
  id: string;
  label: string;
  year: number;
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
  title: string;
  updatedAt: string;
  origin: 'demo' | 'excel' | 'sharepoint';
  professionals: Professional[];
  availableMonths: number[]; // 1..12
  sheetNames: string[];
}

export interface ParsedSharePointUrl {
  originalUrl: string;
  isValid: boolean;
  hostname: string;
  sitePath: string;
  sourcedocGuid: string | null;
  shareId: string;
  isExcelLink: boolean;
  error?: string;
}
