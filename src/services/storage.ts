import type {
  AzureAuthConfig,
  DispositifId,
  ParserMappingConfig,
  PlanningDataset,
  SharePointSource,
  ShiftRule,
} from '../types/planning';
import {
  DEFAULT_AZURE_CONFIG,
  DEFAULT_MAPPING_CONFIG,
  DEFAULT_SHIFT_RULES,
  DEFAULT_SOURCES,
  buildPlanningKey,
  inferDispositifFromText,
} from '../data/defaultConfig';

const KEYS = {
  sources: 'planning_mas_sources_v2',
  activeSourceId: 'planning_mas_active_source_v2',
  activePlanningKey: 'planning_mas_active_key_v1',
  dataset: 'planning_mas_dataset_v2',
  datasetPrefix: 'planning_mas_ds_v3_',
  datasetIndex: 'planning_mas_ds_index_v3',
  pinnedProId: 'planning_mas_pinned_pro_v1',
  pinnedByDispositif: 'planning_mas_pinned_by_disp_v1',
  azureConfig: 'planning_mas_azure_config_v1',
  shiftRules: 'planning_mas_shift_rules_v2',
  mappingConfig: 'planning_mas_mapping_config_v2',
  theme: 'planning_mas_theme_v1',
  liveSync: 'planning_mas_live_sync_v1',
  equityEnabled: 'planning_mas_equity_v1',
  dismissedRolloverYear: 'planning_mas_dismissed_rollover_year_v1',
  powerAutomateGatewayUrl: 'planning_mas_pa_gateway_v1',
} as const;

function safeGet<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

function safeSet(key: string, value: unknown): boolean {
  try {
    localStorage.setItem(key, JSON.stringify(value));
    return true;
  } catch {
    // QuotaExceededError ou mode navigation privée restreint
    return false;
  }
}

function normalizeSource(raw: Partial<SharePointSource> & { url: string; id: string; year: number }): SharePointSource {
  const inferred = raw.dispositif || inferDispositifFromText(raw.label || '') || 'AS_JOUR';
  return {
    id: raw.id,
    label: raw.label || `Planning ${raw.year}`,
    year: raw.year,
    dispositif: inferred,
    url: raw.url,
    directSyncUrl: raw.directSyncUrl,
    lastSyncedAt: raw.lastSyncedAt,
    isDefault: raw.isDefault,
    sourceType: raw.sourceType || 'sharepoint',
  };
}

export function loadSources(): SharePointSource[] {
  const saved = safeGet<SharePointSource[]>(KEYS.sources, []);
  if (Array.isArray(saved) && saved.length > 0) {
    return saved.map((s) => normalizeSource(s));
  }
  // Migrer si l'utilisateur avait déjà enregistré une URL directe Power Automate en v1
  const legacy = safeGet<SharePointSource[]>('planning_mas_sources_v1', []);
  if (Array.isArray(legacy) && legacy.length > 0) {
    const migrated = legacy.map((s) =>
      s.isDefault
        ? { ...DEFAULT_SOURCES[0], directSyncUrl: s.directSyncUrl, lastSyncedAt: s.lastSyncedAt }
        : normalizeSource(s)
    );
    safeSet(KEYS.sources, migrated);
    return migrated;
  }
  return DEFAULT_SOURCES;
}

export function saveSources(sources: SharePointSource[]): void {
  safeSet(KEYS.sources, sources.map((s) => normalizeSource(s)));
}

export function loadActiveSourceId(): string {
  const saved = safeGet<string>(KEYS.activeSourceId, DEFAULT_SOURCES[0].id);
  return saved || DEFAULT_SOURCES[0].id;
}

export function saveActiveSourceId(id: string): void {
  safeSet(KEYS.activeSourceId, id);
}

export function loadActivePlanningKey(): string {
  const fallback = buildPlanningKey(DEFAULT_SOURCES[0].dispositif, DEFAULT_SOURCES[0].year);
  const saved = safeGet<string>(KEYS.activePlanningKey, fallback);
  return saved || fallback;
}

export function saveActivePlanningKey(key: string): void {
  safeSet(KEYS.activePlanningKey, key);
}

export function listCachedPlanningKeys(): string[] {
  const idx = safeGet<Array<{ key: string; updatedAt: string }>>(KEYS.datasetIndex, []);
  return Array.isArray(idx) ? idx.map((i) => i.key) : [];
}

function updateCachedIndex(key: string, remove = false): void {
  const idx = safeGet<Array<{ key: string; updatedAt: string }>>(KEYS.datasetIndex, []);
  const filtered = (Array.isArray(idx) ? idx : []).filter((i) => i.key !== key);
  if (!remove) {
    filtered.unshift({ key, updatedAt: new Date().toISOString() });
  }
  safeSet(KEYS.datasetIndex, filtered.slice(0, 6));
}

export function loadCachedDatasetForKey(key: string): PlanningDataset | null {
  const data = safeGet<PlanningDataset | null>(`${KEYS.datasetPrefix}${key}`, null);
  if (data && Array.isArray(data.professionals) && data.professionals.length > 0) {
    return data;
  }
  // Rétrocompatibilité avec le cache v2 unique
  if (key === 'as_jour_2027' || key === 'active') {
    const legacy = safeGet<PlanningDataset | null>(KEYS.dataset, null);
    if (legacy && Array.isArray(legacy.professionals) && legacy.professionals.length > 0) {
      const disp = legacy.dispositif || 'AS_JOUR';
      if (disp === 'AS_JOUR' && legacy.year === 2027) {
        return { ...legacy, dispositif: 'AS_JOUR', planningKey: legacy.planningKey || 'as_jour_2027' };
      }
    }
  }
  return null;
}

export function saveCachedDatasetForKey(key: string, dataset: PlanningDataset): boolean {
  const payload: PlanningDataset = {
    ...dataset,
    planningKey: dataset.planningKey || key,
    dispositif: dataset.dispositif || inferDispositifFromText(dataset.title) || 'AS_JOUR',
  };
  const storageKey = `${KEYS.datasetPrefix}${key}`;
  if (safeSet(storageKey, payload)) {
    updateCachedIndex(key);
    return true;
  }
  // En cas de QuotaExceededError, supprimer l'ancien cache legacy v2 (~8 Mo) puis les caches les plus anciens
  try {
    localStorage.removeItem(KEYS.dataset);
  } catch {
    // ignore
  }
  if (safeSet(storageKey, payload)) {
    updateCachedIndex(key);
    return true;
  }
  const idx = safeGet<Array<{ key: string; updatedAt: string }>>(KEYS.datasetIndex, []);
  const candidates = (Array.isArray(idx) ? idx : []).filter((i) => i.key !== key).reverse();
  for (const old of candidates) {
    try {
      localStorage.removeItem(`${KEYS.datasetPrefix}${old.key}`);
      updateCachedIndex(old.key, true);
    } catch {
      // ignore
    }
    if (safeSet(storageKey, payload)) {
      updateCachedIndex(key);
      return true;
    }
  }
  return false;
}

export function clearCachedDatasetForKey(key: string): void {
  try {
    localStorage.removeItem(`${KEYS.datasetPrefix}${key}`);
    updateCachedIndex(key, true);
  } catch {
    // ignore
  }
}

export function loadCachedDataset(): PlanningDataset | null {
  const data = safeGet<PlanningDataset | null>(KEYS.dataset, null);
  if (!data || !Array.isArray(data.professionals) || data.professionals.length === 0) {
    return null;
  }
  return data;
}

export function saveCachedDataset(dataset: PlanningDataset): boolean {
  const disp = dataset.dispositif || 'AS_JOUR';
  const key = dataset.planningKey || buildPlanningKey(disp, dataset.year);
  try {
    localStorage.removeItem(KEYS.dataset);
  } catch {
    // ignore
  }
  return saveCachedDatasetForKey(key, dataset);
}

export function clearCachedDataset(): void {
  try {
    localStorage.removeItem(KEYS.dataset);
  } catch {
    // ignore
  }
}

export function loadPinnedProId(): string | null {
  return safeGet<string | null>(KEYS.pinnedProId, null);
}

export function savePinnedProId(id: string | null): void {
  safeSet(KEYS.pinnedProId, id);
}

export function loadPinnedProByDispositif(): Record<string, string | null> {
  const map = safeGet<Record<string, string | null>>(KEYS.pinnedByDispositif, {});
  const out: Record<string, string | null> = map && typeof map === 'object' ? { ...map } : {};
  const legacy = loadPinnedProId();
  if (legacy && out.AS_JOUR === undefined) {
    out.AS_JOUR = legacy;
  }
  return out;
}

export function savePinnedProForDispositif(dispositif: DispositifId, proId: string | null): void {
  const map = loadPinnedProByDispositif();
  map[dispositif] = proId;
  safeSet(KEYS.pinnedByDispositif, map);
  if (dispositif === 'AS_JOUR') {
    savePinnedProId(proId);
  }
}

export function loadAzureConfig(): AzureAuthConfig {
  const saved = safeGet<Partial<AzureAuthConfig>>(KEYS.azureConfig, {});
  return {
    clientId: saved.clientId ?? DEFAULT_AZURE_CONFIG.clientId,
    tenantId: saved.tenantId || DEFAULT_AZURE_CONFIG.tenantId || 'organizations',
    loginHint: saved.loginHint ?? '',
    includeSitesScope: Boolean(saved.includeSitesScope),
  };
}

export function saveAzureConfig(config: AzureAuthConfig): void {
  safeSet(KEYS.azureConfig, config);
}

export function loadShiftRules(): ShiftRule[] {
  const saved = safeGet<ShiftRule[]>(KEYS.shiftRules, []);
  if (!Array.isArray(saved) || saved.length === 0) {
    return DEFAULT_SHIFT_RULES;
  }
  // Règle métier : MT (Mi-temps) est toujours considéré comme non travaillé / grisé pour les titulaires
  const normalized = saved.map((r) =>
    r.code.toUpperCase() === 'MT' && r.category === 'work'
      ? { ...r, category: 'absence' as const, netHours: 0, grossHours: 0 }
      : r
  );
  // Fusionner les nouvelles règles par défaut (ex. N1/N2) sans écraser les personnalisations existantes
  const existingCodes = new Set(normalized.map((r) => r.code.toUpperCase()));
  const additions = DEFAULT_SHIFT_RULES.filter((r) => !existingCodes.has(r.code.toUpperCase()));
  return additions.length > 0 ? [...normalized, ...additions] : normalized;
}

export function saveShiftRules(rules: ShiftRule[]): void {
  safeSet(KEYS.shiftRules, rules);
}

export function loadMappingConfig(): ParserMappingConfig {
  const saved = safeGet<Partial<ParserMappingConfig>>(KEYS.mappingConfig, {});
  return {
    ...DEFAULT_MAPPING_CONFIG,
    ...saved,
  };
}

export function saveMappingConfig(config: ParserMappingConfig): void {
  safeSet(KEYS.mappingConfig, config);
}

export type ThemeMode = 'light' | 'dark';

export function loadTheme(): ThemeMode {
  const saved = safeGet<ThemeMode | null>(KEYS.theme, null);
  if (saved === 'light' || saved === 'dark') return saved;
  if (typeof window !== 'undefined' && window.matchMedia?.('(prefers-color-scheme: dark)').matches) {
    return 'dark';
  }
  return 'light';
}

export function saveTheme(mode: ThemeMode): void {
  safeSet(KEYS.theme, mode);
}

export function loadLiveSyncEnabled(): boolean {
  return safeGet<boolean>(KEYS.liveSync, true);
}

export function saveLiveSyncEnabled(enabled: boolean): void {
  safeSet(KEYS.liveSync, enabled);
}

export function loadEquityEnabled(): boolean {
  return safeGet<boolean>(KEYS.equityEnabled, true);
}

export function saveEquityEnabled(enabled: boolean): void {
  safeSet(KEYS.equityEnabled, enabled);
}

export function loadDismissedRolloverYear(): number | null {
  const val = safeGet<number | null>(KEYS.dismissedRolloverYear, null);
  return typeof val === 'number' && Number.isFinite(val) ? val : null;
}

export function saveDismissedRolloverYear(year: number): void {
  safeSet(KEYS.dismissedRolloverYear, year);
}

export function loadPowerAutomateGatewayUrl(): string {
  const saved = safeGet<string>(KEYS.powerAutomateGatewayUrl, '');
  if (typeof saved === 'string' && saved.trim()) return saved.trim();
  // Migration douce : réutiliser une URL directe Power Automate déjà renseignée sur une source
  const sources = safeGet<SharePointSource[]>(KEYS.sources, []);
  if (Array.isArray(sources)) {
    const match = sources.find((s) => {
      const u = s.directSyncUrl?.trim() || '';
      return u.startsWith('https://') && /(logic\.azure\.com|powerplatform\.com|powerautomate\.com)/i.test(u);
    });
    if (match?.directSyncUrl) {
      return match.directSyncUrl.trim();
    }
  }
  return '';
}

export function savePowerAutomateGatewayUrl(url: string): void {
  safeSet(KEYS.powerAutomateGatewayUrl, url.trim());
}
