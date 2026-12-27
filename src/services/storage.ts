import type {
  AzureAuthConfig,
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
} from '../data/defaultConfig';

const KEYS = {
  sources: 'planning_mas_sources_v2',
  activeSourceId: 'planning_mas_active_source_v2',
  dataset: 'planning_mas_dataset_v2',
  pinnedProId: 'planning_mas_pinned_pro_v1',
  azureConfig: 'planning_mas_azure_config_v1',
  shiftRules: 'planning_mas_shift_rules_v2',
  mappingConfig: 'planning_mas_mapping_config_v2',
  theme: 'planning_mas_theme_v1',
  liveSync: 'planning_mas_live_sync_v1',
  equityEnabled: 'planning_mas_equity_v1',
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

export function loadSources(): SharePointSource[] {
  const saved = safeGet<SharePointSource[]>(KEYS.sources, []);
  if (Array.isArray(saved) && saved.length > 0) {
    return saved;
  }
  // Migrer si l'utilisateur avait déjà enregistré une URL directe Power Automate en v1
  const legacy = safeGet<SharePointSource[]>('planning_mas_sources_v1', []);
  if (Array.isArray(legacy) && legacy.length > 0) {
    const migrated = legacy.map((s) =>
      s.isDefault
        ? { ...DEFAULT_SOURCES[0], directSyncUrl: s.directSyncUrl, lastSyncedAt: s.lastSyncedAt }
        : s
    );
    safeSet(KEYS.sources, migrated);
    return migrated;
  }
  return DEFAULT_SOURCES;
}

export function saveSources(sources: SharePointSource[]): void {
  safeSet(KEYS.sources, sources);
}

export function loadActiveSourceId(): string {
  const saved = safeGet<string>(KEYS.activeSourceId, DEFAULT_SOURCES[0].id);
  return saved || DEFAULT_SOURCES[0].id;
}

export function saveActiveSourceId(id: string): void {
  safeSet(KEYS.activeSourceId, id);
}

export function loadCachedDataset(): PlanningDataset | null {
  const data = safeGet<PlanningDataset | null>(KEYS.dataset, null);
  if (!data || !Array.isArray(data.professionals) || data.professionals.length === 0) {
    return null;
  }
  return data;
}

export function saveCachedDataset(dataset: PlanningDataset): boolean {
  return safeSet(KEYS.dataset, dataset);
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
  return saved;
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
