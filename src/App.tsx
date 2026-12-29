import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Layers, Plus } from 'lucide-react';
import type {
  AppTab,
  AzureAuthConfig,
  CloudPlanningSummary,
  DispositifId,
  NetVieGroup,
  ParserMappingConfig,
  PlanningDataset,
  SharePointSource,
  ShiftRule,
  UnitId,
} from './types/planning';
import {
  DEFAULT_SHIFT_RULES,
  DEFAULT_SOURCES,
  DISPOSITIFS,
  buildPlanningKey,
  getCurrentYearPair,
  getDispositifOption,
  getEffectiveShiftRulesForPlanning,
  inferDispositifFromText,
} from './data/defaultConfig';
import { generateDemoPlanning } from './data/demoPlanning';
import {
  clearCachedDataset,
  clearCachedDatasetForKey,
  listCachedPlanningKeys,
  loadActivePlanningKey,
  loadActiveSourceId,
  loadAzureConfig,
  loadCachedDataset,
  loadCachedDatasetForKey,
  loadDismissedRolloverYear,
  loadEquityEnabled,
  loadLiveSyncEnabled,
  loadMappingConfig,
  loadPinnedProByDispositif,
  loadPowerAutomateGatewayUrl,
  loadShiftRules,
  loadSources,
  loadTheme,
  saveActivePlanningKey,
  saveActiveSourceId,
  saveAzureConfig,
  saveCachedDatasetForKey,
  saveDismissedRolloverYear,
  saveEquityEnabled,
  saveLiveSyncEnabled,
  saveMappingConfig,
  savePinnedProForDispositif,
  savePowerAutomateGatewayUrl,
  saveShiftRules,
  saveSources,
  saveTheme,
  type ThemeMode,
} from './services/storage';
import {
  acquireGraphAccessToken,
  consumeSyncAfterLoginFlag,
  fetchDirectWorkbookUrl,
  fetchSharePointWorkbook,
  getActiveMsalAccount,
  handleMsalRedirect,
  resolveEffectiveDirectSyncUrl,
  signInMicrosoft365,
  signOutMicrosoft365,
} from './services/sharepointClient';
import { generateSampleWorkbook, parseWorkbookArrayBuffer } from './services/excelParser';
import { applySixWeekEquity } from './services/equityEngine';
import {
  deleteCloudPlanning,
  onFirebaseAdminChanged,
  publishDatasetToCloud,
  saveAdminSyncConfig,
  signInFirebaseAdmin,
  signOutFirebaseAdmin,
  subscribeAdminSyncConfig,
  subscribeToCloudCatalog,
  subscribeToCloudPlanning,
  type CloudSyncStatus,
} from './services/firebaseClient';
import { getTodayKey, normalizeText } from './utils/dateUtils';
import { TopBar } from './components/TopBar';
import { PlanningSwitcher } from './components/PlanningSwitcher';
import { ProSearchBar, type ViewScope } from './components/ProSearchBar';
import { DayView } from './components/DayView';
import { WeekView } from './components/WeekView';
import { MonthView } from './components/MonthView';
import { SharePointSheet } from './components/SharePointSheet';
import { AdminStatsView } from './components/AdminStatsView';
import { BottomDock } from './components/BottomDock';

interface ToastState {
  message: string;
  tone: 'success' | 'error' | 'info';
}

function makeEmptyDataset(dispositif: DispositifId, year: number): PlanningDataset {
  const opt = getDispositifOption(dispositif);
  return {
    sourceId: `empty-${buildPlanningKey(dispositif, year)}`,
    year,
    dispositif,
    planningKey: buildPlanningKey(dispositif, year),
    title: `${opt.label} ${year}`,
    updatedAt: new Date().toISOString(),
    origin: 'cloud',
    professionals: [],
    availableMonths: [],
    sheetNames: [],
  };
}

function shiftDateToYear(dateKey: string, targetYear: number): string {
  const m = Number(dateKey.slice(5, 7));
  const d = Number(dateKey.slice(8, 10));
  if (!Number.isFinite(m) || !Number.isFinite(d) || m < 1 || m > 12) {
    return `${targetYear}-01-01`;
  }
  const maxDay = new Date(targetYear, m, 0).getDate();
  const clampedDay = Math.min(d, maxDay);
  return `${targetYear}-${String(m).padStart(2, '0')}-${String(clampedDay).padStart(2, '0')}`;
}

export function App() {
  const [theme, setTheme] = useState<ThemeMode>(() => loadTheme());
  const [activeTab, setActiveTab] = useState<AppTab>('day');
  const [selectedDate, setSelectedDate] = useState<string>(() => getTodayKey());

  const [sources, setSources] = useState<SharePointSource[]>(() => loadSources());
  const [activeSourceId, setActiveSourceId] = useState<string>(() => loadActiveSourceId());

  const initialSlot = useMemo(() => {
    const key = loadActivePlanningKey();
    const savedSources = loadSources();
    const savedSrc = savedSources.find((s) => buildPlanningKey(s.dispositif, s.year) === key) ?? savedSources[0] ?? DEFAULT_SOURCES[0];
    return {
      dispositif: savedSrc.dispositif || 'AS_JOUR',
      year: savedSrc.year || 2027,
    };
  }, []);

  const [selectedDispositif, setSelectedDispositif] = useState<DispositifId>(initialSlot.dispositif);
  const [selectedYear, setSelectedYear] = useState<number>(initialSlot.year);
  const [cloudCatalog, setCloudCatalog] = useState<CloudPlanningSummary[]>([]);
  const [cachedKeys, setCachedKeys] = useState<string[]>(() => listCachedPlanningKeys());

  const [azureConfig, setAzureConfig] = useState<AzureAuthConfig>(() => loadAzureConfig());
  const [msalAccountName, setMsalAccountName] = useState<string | null>(null);
  const [shiftRules, setShiftRules] = useState<ShiftRule[]>(() => loadShiftRules());
  const [mappingConfig, setMappingConfig] = useState<ParserMappingConfig>(() => loadMappingConfig());

  const [dataset, setDataset] = useState<PlanningDataset>(() => {
    const key = buildPlanningKey(initialSlot.dispositif, initialSlot.year);
    const cached = loadCachedDatasetForKey(key);
    if (cached) return cached;
    if (initialSlot.dispositif === 'AS_JOUR' && initialSlot.year === 2027) {
      const legacy = loadCachedDataset();
      if (legacy) return legacy;
      return generateDemoPlanning(2027, loadShiftRules());
    }
    return makeEmptyDataset(initialSlot.dispositif, initialSlot.year);
  });

  const [pinnedByDispositif, setPinnedByDispositif] = useState<Record<string, string | null>>(() =>
    loadPinnedProByDispositif()
  );
  const pinnedProId = pinnedByDispositif[selectedDispositif] ?? null;

  const [selectedProId, setSelectedProId] = useState<string | null>(() => {
    const pinnedMap = loadPinnedProByDispositif();
    const pinned = pinnedMap[initialSlot.dispositif] ?? null;
    if (pinned) return pinned;
    const key = buildPlanningKey(initialSlot.dispositif, initialSlot.year);
    const cached = loadCachedDatasetForKey(key) ?? (initialSlot.dispositif === 'AS_JOUR' ? loadCachedDataset() : null);
    return cached?.professionals[0]?.id ?? null;
  });

  const [viewScope, setViewScope] = useState<ViewScope>('pro');
  const [unitFilter, setUnitFilter] = useState<UnitId | 'ALL'>('ALL');
  const [netVieFilter, setNetVieFilter] = useState<NetVieGroup | 'ALL'>('ALL');
  const [isSyncing, setIsSyncing] = useState(false);
  const [liveSyncEnabled, setLiveSyncEnabled] = useState<boolean>(() => loadLiveSyncEnabled());
  const [equityEnabled, setEquityEnabled] = useState<boolean>(() => loadEquityEnabled());
  const [cloudStatus, setCloudStatus] = useState<CloudSyncStatus>('connecting');
  const [cloudAdminEmail, setCloudAdminEmail] = useState<string | null>(null);
  const [powerAutomateGatewayUrl, setPowerAutomateGatewayUrl] = useState<string>(() =>
    loadPowerAutomateGatewayUrl()
  );
  const adminSyncSavingRef = useRef(false);
  const lastAllBgSyncRef = useRef<number>(0);
  const [dismissedRolloverYear, setDismissedRolloverYear] = useState<number | null>(() =>
    loadDismissedRolloverYear()
  );
  const [currentYear, nextYear] = useMemo(() => getCurrentYearPair(), []);
  const hasAnyCurrentYearPlanning = useMemo(
    () =>
      sources.some((s) => s.year === currentYear) ||
      cloudCatalog.some((c) => c.year === currentYear),
    [sources, cloudCatalog, currentYear]
  );
  const missingNextYearCount = useMemo(
    () =>
      DISPOSITIFS.filter(
        (d) =>
          !sources.some((s) => s.dispositif === d.id && s.year === nextYear) &&
          !cloudCatalog.some((c) => c.dispositif === d.id && c.year === nextYear)
      ).length,
    [sources, cloudCatalog, nextYear]
  );
  const showHomeRolloverBanner =
    Boolean(cloudAdminEmail) &&
    hasAnyCurrentYearPlanning &&
    missingNextYearCount > 0 &&
    dismissedRolloverYear !== nextYear;
  const [toast, setToast] = useState<ToastState | null>(null);
  const lastAutoSyncRef = useRef<number>(0);
  const preferredProNameRef = useRef<string | null>(null);

  const selectedPlanningKey = useMemo(
    () => buildPlanningKey(selectedDispositif, selectedYear),
    [selectedDispositif, selectedYear]
  );

  // Résoudre la clé Firestore réelle (supporte l'ancien document `active` pour AS_JOUR 2027)
  const resolvedCloudKey = useMemo(() => {
    const match = cloudCatalog.find(
      (c) => c.dispositif === selectedDispositif && c.year === selectedYear
    );
    return match ? match.planningKey : selectedPlanningKey;
  }, [cloudCatalog, selectedDispositif, selectedYear, selectedPlanningKey]);

  const showToast = useCallback((message: string, tone: ToastState['tone'] = 'info') => {
    setToast({ message, tone });
  }, []);

  useEffect(() => {
    if (!toast) return;
    const t = window.setTimeout(() => setToast(null), 3800);
    return () => window.clearTimeout(t);
  }, [toast]);

  // Appliquer le thème sur <html>
  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
    saveTheme(theme);
  }, [theme]);

  // Garder un pro valide sélectionné lorsque le dataset change (avec ré-appariement par nom lors d'un changement d'année)
  useEffect(() => {
    if (dataset.professionals.length === 0) {
      setSelectedProId(null);
      return;
    }
    if (preferredProNameRef.current) {
      const targetNorm = normalizeText(preferredProNameRef.current);
      const matched = dataset.professionals.find((p) => normalizeText(p.fullName) === targetNorm);
      if (matched) {
        preferredProNameRef.current = null;
        setSelectedProId(matched.id);
        return;
      }
      preferredProNameRef.current = null;
    }
    const exists = dataset.professionals.some((p) => p.id === selectedProId);
    if (!exists) {
      const pinnedExists = pinnedProId && dataset.professionals.some((p) => p.id === pinnedProId);
      setSelectedProId(pinnedExists ? pinnedProId : dataset.professionals[0].id);
    }
  }, [dataset, selectedProId, pinnedProId]);

  // Écoute admin Firebase Auth
  useEffect(() => {
    return onFirebaseAdminChanged((user) => {
      setCloudAdminEmail(user?.email ?? null);
    });
  }, []);

  // Synchro temps réel admin_config/sync (passerelle Power Automate + sources SharePoint entre PC/mobile/2 apps)
  useEffect(() => {
    if (!cloudAdminEmail) return;
    return subscribeAdminSyncConfig((cfg) => {
      if (adminSyncSavingRef.current || !cfg) return;
      if (cfg.gatewayUrl) {
        setPowerAutomateGatewayUrl(cfg.gatewayUrl);
        savePowerAutomateGatewayUrl(cfg.gatewayUrl);
      }
      if (Array.isArray(cfg.sources) && cfg.sources.length > 0) {
        setSources((prev) => {
          const mergedMap = new Map<string, SharePointSource>();
          for (const s of prev) mergedMap.set(`${s.dispositif}__${s.year}`, s);
          for (const rs of cfg.sources) mergedMap.set(`${rs.dispositif}__${rs.year}`, rs);
          const merged = Array.from(mergedMap.values()).sort(
            (a, b) => a.dispositif.localeCompare(b.dispositif) || a.year - b.year
          );
          saveSources(merged);
          return merged;
        });
      }
    });
  }, [cloudAdminEmail]);

  const persistAdminSyncConfig = useCallback(
    (nextGateway: string, nextSources: SharePointSource[]) => {
      if (!cloudAdminEmail) return;
      adminSyncSavingRef.current = true;
      void saveAdminSyncConfig(
        { gatewayUrl: nextGateway, sources: nextSources },
        cloudAdminEmail
      )
        .catch(() => {
          // non bloquant
        })
        .finally(() => {
          window.setTimeout(() => {
            adminSyncSavingRef.current = false;
          }, 800);
        });
    },
    [cloudAdminEmail]
  );

  // Écoute catalogue global de tous les dispositifs/années publiés
  useEffect(() => {
    return subscribeToCloudCatalog((items) => {
      setCloudCatalog(items);
    });
  }, []);

  // Écoute temps réel Firestore sur le planning (dispositif, année) actif
  useEffect(() => {
    const slotKey = selectedPlanningKey;
    const unsub = subscribeToCloudPlanning(
      resolvedCloudKey,
      (cloudDataset) => {
        const normalized: PlanningDataset = {
          ...cloudDataset,
          dispositif: selectedDispositif,
          planningKey: slotKey,
        };
        const effectiveRules = getEffectiveShiftRulesForPlanning(
          shiftRules,
          selectedDispositif,
          selectedYear
        );
        const withEquity = applySixWeekEquity(normalized, effectiveRules, equityEnabled);
        setDataset(withEquity);
        saveCachedDatasetForKey(slotKey, withEquity);
        setCachedKeys(listCachedPlanningKeys());
      },
      (status) => {
        setCloudStatus(status);
        if (status === 'empty') {
          const cached = loadCachedDatasetForKey(slotKey);
          if (cached) {
            setDataset(cached);
          } else if (selectedDispositif === 'AS_JOUR' && selectedYear === 2027) {
            setDataset(generateDemoPlanning(2027, shiftRules));
          } else {
            setDataset(makeEmptyDataset(selectedDispositif, selectedYear));
          }
        }
      }
    );
    return unsub;
  }, [resolvedCloudKey, selectedPlanningKey, selectedDispositif, selectedYear, shiftRules, equityEnabled]);

  const activeSource = useMemo(
    () =>
      sources.find((s) => s.dispositif === selectedDispositif && s.year === selectedYear) ??
      sources.find((s) => s.id === activeSourceId) ??
      sources[0],
    [sources, selectedDispositif, selectedYear, activeSourceId]
  );

  const handleSelectSlot = useCallback(
    (dispositif: DispositifId, year: number) => {
      const sameDisp = dispositif === selectedDispositif;
      if (sameDisp && selectedProId) {
        const cur = dataset.professionals.find((p) => p.id === selectedProId);
        if (cur) preferredProNameRef.current = cur.fullName;
      } else {
        preferredProNameRef.current = null;
      }

      if (year !== selectedYear) {
        setSelectedDate((prev) => shiftDateToYear(prev, year));
      }

      setSelectedDispositif(dispositif);
      setSelectedYear(year);
      const nextKey = buildPlanningKey(dispositif, year);
      saveActivePlanningKey(nextKey);

      const matchingSource = sources.find((s) => s.dispositif === dispositif && s.year === year);
      if (matchingSource) {
        setActiveSourceId(matchingSource.id);
        saveActiveSourceId(matchingSource.id);
      }

      const cached = loadCachedDatasetForKey(nextKey);
      if (cached) {
        setDataset(cached);
      } else {
        setDataset(makeEmptyDataset(dispositif, year));
      }
    },
    [selectedDispositif, selectedYear, selectedProId, dataset.professionals, sources]
  );

  const handleSyncSource = useCallback(
    async (source: SharePointSource, options?: { silent?: boolean; activateSlot?: boolean }) => {
      const silent = Boolean(options?.silent);
      const targetKey = buildPlanningKey(source.dispositif, source.year);
      const isCurrentSlot =
        source.dispositif === selectedDispositif && source.year === selectedYear;
      const shouldDisplay = Boolean(options?.activateSlot) || isCurrentSlot;

      const applyParsed = async (buffer: ArrayBuffer, fileName: string) => {
        const parsed = parseWorkbookArrayBuffer(buffer, {
          sourceId: source.id,
          title: `${source.label} (${fileName})`,
          origin: 'sharepoint',
          year: source.year,
          dispositif: source.dispositif,
          planningKey: targetKey,
          rules: shiftRules,
          mapping: mappingConfig,
          equityEnabled,
        });

        saveCachedDatasetForKey(targetKey, parsed);
        setCachedKeys(listCachedPlanningKeys());
        if (shouldDisplay) {
          setDataset(parsed);
          setSelectedDispositif(source.dispositif);
          setSelectedYear(source.year);
          saveActivePlanningKey(targetKey);
        }

        const syncedAt = new Date().toISOString();
        lastAutoSyncRef.current = Date.now();
        setSources((prev) => {
          const updated = prev.map((s) => (s.id === source.id ? { ...s, lastSyncedAt: syncedAt } : s));
          saveSources(updated);
          return updated;
        });

        if (cloudAdminEmail) {
          try {
            await publishDatasetToCloud(parsed, cloudAdminEmail);
          } catch {
            // non bloquant
          }
        }
        return parsed;
      };

      const effectiveDirectUrl = resolveEffectiveDirectSyncUrl(source, powerAutomateGatewayUrl);
      if (effectiveDirectUrl) {
        if (!silent) setIsSyncing(true);
        try {
          const { buffer, fileName } = await fetchDirectWorkbookUrl(effectiveDirectUrl);
          const parsed = await applyParsed(buffer, fileName);
          if (!silent) {
            showToast(
              cloudAdminEmail
                ? `Synchronisé & publié (${source.label}) : ${parsed.professionals.length} pros.`
                : `Synchronisé (${source.label}) : ${parsed.professionals.length} pros (${parsed.availableMonths.length} mois).`,
              'success'
            );
          }
        } catch (err) {
          if (!silent) {
            showToast(err instanceof Error ? err.message : 'Erreur lors de la synchronisation directe.', 'error');
          }
        } finally {
          if (!silent) setIsSyncing(false);
        }
        return;
      }

      if (!azureConfig.clientId.trim()) {
        if (!silent) {
          setActiveTab('sharepoint');
          showToast('Renseignez le Client ID Microsoft 365, une URL directe Power Automate, ou importez le fichier Excel (.xlsx).', 'error');
        }
        return;
      }

      if (!silent) setIsSyncing(true);
      try {
        const token = await acquireGraphAccessToken(azureConfig, { syncSourceIdOnReturn: source.id });
        if (token === 'redirect') {
          if (!silent) showToast('Redirection vers Microsoft 365…', 'info');
          return;
        }
        const { buffer, fileName } = await fetchSharePointWorkbook(source.url, token);
        const parsed = await applyParsed(buffer, fileName);
        if (!silent) {
          showToast(`Synchronisé (${source.label}) : ${parsed.professionals.length} pros.`, 'success');
        }
      } catch (err) {
        if (!silent) {
          showToast(err instanceof Error ? err.message : 'Erreur lors de la synchronisation.', 'error');
        }
      } finally {
        if (!silent) setIsSyncing(false);
      }
    },
    [
      selectedDispositif,
      selectedYear,
      azureConfig,
      powerAutomateGatewayUrl,
      shiftRules,
      mappingConfig,
      equityEnabled,
      cloudAdminEmail,
      showToast,
    ]
  );

  const handleSyncAllSources = useCallback(async () => {
    const targets = sources.filter(
      (s) =>
        Boolean(resolveEffectiveDirectSyncUrl(s, powerAutomateGatewayUrl)) ||
        Boolean(msalAccountName && azureConfig.clientId.trim())
    );
    if (targets.length === 0) {
      showToast('Aucune source prête pour la synchronisation automatique.', 'info');
      return;
    }
    setIsSyncing(true);
    let okCount = 0;
    let errCount = 0;
    try {
      for (const src of targets) {
        try {
          await handleSyncSource(src, { silent: true });
          okCount += 1;
        } catch {
          errCount += 1;
        }
      }
      showToast(
        errCount > 0
          ? `${okCount} planning(s) synchronisé(s), ${errCount} en erreur.`
          : `${okCount} planning(s) synchronisé(s)${cloudAdminEmail ? ' & publiés Cloud' : ''}.`,
        errCount > 0 ? 'info' : 'success'
      );
    } finally {
      setIsSyncing(false);
    }
  }, [sources, powerAutomateGatewayUrl, msalAccountName, azureConfig.clientId, handleSyncSource, cloudAdminEmail, showToast]);

  // Live Auto-Sync : planning actif toutes les 60 s (+ autres plannings en arrière-plan toutes les 5 min côté Admin)
  useEffect(() => {
    if (!liveSyncEnabled || !activeSource) return;
    if (activeSource.dispositif !== selectedDispositif || activeSource.year !== selectedYear) return;
    const activeEffectiveUrl = resolveEffectiveDirectSyncUrl(activeSource, powerAutomateGatewayUrl);
    const canSilentSync =
      Boolean(activeEffectiveUrl) || Boolean(msalAccountName && azureConfig.clientId.trim());
    if (!canSilentSync) return;

    const triggerIfDue = (cooldownMs: number) => {
      if (typeof document !== 'undefined' && document.visibilityState === 'hidden') return;
      if (Date.now() - lastAutoSyncRef.current >= cooldownMs) {
        void handleSyncSource(activeSource, { silent: true });
      }
      if (cloudAdminEmail && Date.now() - lastAllBgSyncRef.current >= 300_000) {
        lastAllBgSyncRef.current = Date.now();
        const others = sources.filter(
          (s) =>
            s.id !== activeSource.id &&
            Boolean(resolveEffectiveDirectSyncUrl(s, powerAutomateGatewayUrl))
        );
        for (const other of others) {
          void handleSyncSource(other, { silent: true });
        }
      }
    };

    triggerIfDue(5_000);
    const intervalId = window.setInterval(() => triggerIfDue(55_000), 60_000);
    const onVisibility = () => {
      if (document.visibilityState === 'visible') triggerIfDue(30_000);
    };
    const onFocus = () => triggerIfDue(30_000);

    document.addEventListener('visibilitychange', onVisibility);
    window.addEventListener('focus', onFocus);

    return () => {
      window.clearInterval(intervalId);
      document.removeEventListener('visibilitychange', onVisibility);
      window.removeEventListener('focus', onFocus);
    };
  }, [liveSyncEnabled, activeSource, selectedDispositif, selectedYear, powerAutomateGatewayUrl, sources, cloudAdminEmail, msalAccountName, azureConfig.clientId, handleSyncSource]);

  // Retour redirection Microsoft 365
  useEffect(() => {
    let cancelled = false;
    (async () => {
      if (!azureConfig.clientId.trim()) {
        setMsalAccountName(null);
        return;
      }
      try {
        const redirectRes = await handleMsalRedirect(azureConfig);
        if (cancelled) return;
        if (redirectRes?.account) {
          const label = redirectRes.account.username || redirectRes.account.name || 'Connecté';
          setMsalAccountName(label);
          showToast(`Connecté à Microsoft 365 (${label}).`, 'success');
          const pendingSourceId = consumeSyncAfterLoginFlag();
          if (pendingSourceId) {
            const target = sources.find((s) => s.id === pendingSourceId) ?? activeSource;
            if (target) await handleSyncSource(target);
          }
          return;
        }
        const acc = await getActiveMsalAccount(azureConfig);
        if (!cancelled) setMsalAccountName(acc?.username ?? acc?.name ?? null);
      } catch (err) {
        if (!cancelled) {
          showToast(err instanceof Error ? err.message : 'Erreur au retour de connexion Microsoft.', 'error');
        }
      }
    })();
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [azureConfig.clientId, azureConfig.tenantId]);

  const selectedPro = useMemo(
    () => dataset.professionals.find((p) => p.id === selectedProId) ?? null,
    [dataset, selectedProId]
  );

  const handleTogglePinPro = (proId: string) => {
    const next = pinnedProId === proId ? null : proId;
    savePinnedProForDispositif(selectedDispositif, next);
    setPinnedByDispositif((prev) => ({ ...prev, [selectedDispositif]: next }));
    if (next) {
      setSelectedProId(next);
      showToast('Épinglé comme « Mon planning ».', 'success');
    } else {
      showToast('Favori retiré.', 'info');
    }
  };

  const handleSavePowerAutomateGatewayUrl = (url: string) => {
    const trimmed = url.trim();
    setPowerAutomateGatewayUrl(trimmed);
    savePowerAutomateGatewayUrl(trimmed);
    persistAdminSyncConfig(trimmed, sources);
    showToast(
      trimmed
        ? 'Passerelle Power Automate enregistrée (auto-connexion active).'
        : 'Passerelle Power Automate retirée.',
      trimmed ? 'success' : 'info'
    );
  };

  const handleAddSource = (input: Omit<SharePointSource, 'id'>) => {
    const created: SharePointSource = {
      ...input,
      id: `sp-${buildPlanningKey(input.dispositif, input.year)}-${Date.now()}`,
    };
    const next = [...sources, created].sort(
      (a, b) => a.dispositif.localeCompare(b.dispositif) || a.year - b.year
    );
    setSources(next);
    saveSources(next);
    persistAdminSyncConfig(powerAutomateGatewayUrl, next);
    setActiveSourceId(created.id);
    saveActiveSourceId(created.id);
    handleSelectSlot(created.dispositif, created.year);
    const effUrl = resolveEffectiveDirectSyncUrl(created, powerAutomateGatewayUrl);
    if (effUrl) {
      showToast(`Source « ${created.label} » ajoutée · connexion & publication auto…`, 'info');
      void handleSyncSource(created, { activateSlot: true });
    } else {
      showToast(`Source « ${created.label} » ajoutée et activée.`, 'success');
    }
  };

  const handleUpdateSource = (sourceId: string, patch: Partial<Omit<SharePointSource, 'id'>>) => {
    let updatedItem: SharePointSource | null = null;
    const next = sources.map((s) => {
      if (s.id !== sourceId) return s;
      updatedItem = { ...s, ...patch };
      return updatedItem;
    });
    setSources(next);
    saveSources(next);
    persistAdminSyncConfig(powerAutomateGatewayUrl, next);
    if (updatedItem && resolveEffectiveDirectSyncUrl(updatedItem, powerAutomateGatewayUrl)) {
      showToast('Source mise à jour · synchronisation auto…', 'info');
      void handleSyncSource(updatedItem, { activateSlot: true });
    } else {
      showToast('Source SharePoint mise à jour.', 'success');
    }
  };

  const handleSelectSource = (sourceId: string) => {
    const src = sources.find((s) => s.id === sourceId);
    if (!src) return;
    setActiveSourceId(src.id);
    saveActiveSourceId(src.id);
    handleSelectSlot(src.dispositif, src.year);
    showToast(`Planning actif : ${src.label}`, 'info');
  };

  const handleDeleteSource = (sourceId: string) => {
    const next = sources.filter((s) => s.id !== sourceId);
    if (next.length === 0) return;
    setSources(next);
    saveSources(next);
    persistAdminSyncConfig(powerAutomateGatewayUrl, next);
    if (activeSourceId === sourceId) {
      setActiveSourceId(next[0].id);
      saveActiveSourceId(next[0].id);
    }
    showToast('Lien SharePoint supprimé.', 'info');
  };

  const handleUpdateSourceDirectUrl = (sourceId: string, directSyncUrl: string) => {
    const next = sources.map((s) =>
      s.id === sourceId ? { ...s, directSyncUrl: directSyncUrl.trim() || undefined } : s
    );
    setSources(next);
    saveSources(next);
    showToast(
      directSyncUrl.trim() ? 'URL de synchro directe enregistrée.' : 'URL de synchro directe retirée.',
      'success'
    );
  };

  const handleDeleteCloudPlanning = async (planningKey: string) => {
    try {
      await deleteCloudPlanning(planningKey);
      clearCachedDatasetForKey(planningKey);
      setCachedKeys(listCachedPlanningKeys());
      showToast('Planning supprimé du Cloud.', 'info');
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Suppression Cloud impossible.', 'error');
    }
  };

  const handleSaveAzureConfig = (cfg: AzureAuthConfig) => {
    setAzureConfig(cfg);
    saveAzureConfig(cfg);
    showToast('Réglages Microsoft 365 enregistrés sur cet appareil.', 'success');
  };

  const handleSignIn = async (configOverride?: AzureAuthConfig) => {
    const effective = configOverride ?? azureConfig;
    try {
      const res = await signInMicrosoft365(effective);
      if (res === 'redirect') {
        showToast('Redirection vers la page officielle Microsoft 365…', 'info');
        return;
      }
      setMsalAccountName(res.account.username || res.account.name || 'Connecté');
      showToast('Connecté à Microsoft 365.', 'success');
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Échec de connexion.', 'error');
    }
  };

  const handleSignOut = async () => {
    await signOutMicrosoft365(azureConfig);
    setMsalAccountName(null);
    showToast('Déconnecté de Microsoft 365.', 'info');
  };

  const handleImportExcelFile = async (
    file: File,
    target?: { dispositif: DispositifId; year: number }
  ) => {
    setIsSyncing(true);
    try {
      const buffer = await file.arrayBuffer();
      const yearMatch = file.name.match(/\b(20\d{2})\b/);
      const detectedYear = target?.year ?? (yearMatch ? Number(yearMatch[1]) : selectedYear);
      const detectedDisp =
        target?.dispositif ?? inferDispositifFromText(file.name) ?? selectedDispositif;
      const targetKey = buildPlanningKey(detectedDisp, detectedYear);

      const parsed = parseWorkbookArrayBuffer(buffer, {
        sourceId: `excel-${targetKey}-${Date.now()}`,
        title: file.name,
        origin: 'excel',
        year: detectedYear,
        dispositif: detectedDisp,
        planningKey: targetKey,
        rules: shiftRules,
        mapping: mappingConfig,
        equityEnabled,
      });

      setSelectedDispositif(detectedDisp);
      setSelectedYear(detectedYear);
      saveActivePlanningKey(targetKey);
      setDataset(parsed);
      saveCachedDatasetForKey(targetKey, parsed);
      setCachedKeys(listCachedPlanningKeys());
      if (detectedYear !== selectedYear) {
        setSelectedDate((prev) => shiftDateToYear(prev, detectedYear));
      }
      if (cloudAdminEmail) {
        try {
          await publishDatasetToCloud(parsed, cloudAdminEmail);
        } catch {
          // non bloquant
        }
      }
      setActiveTab('day');
      showToast(
        `Excel importé (${getDispositifOption(detectedDisp).shortLabel} ${detectedYear}) : ${parsed.professionals.length} pros.`,
        'success'
      );
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Impossible de lire ce fichier Excel.', 'error');
    } finally {
      setIsSyncing(false);
    }
  };

  const handleDownloadSampleExcel = () => {
    try {
      const blob = generateSampleWorkbook(dataset);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `Modele_${buildPlanningKey(selectedDispositif, selectedYear)}.xlsx`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      showToast('Fichier modèle .xlsx téléchargé.', 'success');
    } catch {
      showToast('Erreur lors de la génération du modèle Excel.', 'error');
    }
  };

  const handleResetDemo = () => {
    clearCachedDataset();
    clearCachedDatasetForKey('as_jour_2027');
    setCachedKeys(listCachedPlanningKeys());
    setSelectedDispositif('AS_JOUR');
    setSelectedYear(2027);
    saveActivePlanningKey('as_jour_2027');
    const demo = generateDemoPlanning(2027, shiftRules);
    setDataset({ ...demo, dispositif: 'AS_JOUR', planningKey: 'as_jour_2027' });
    setActiveTab('day');
    showToast('Données de démonstration AS Jour 2027 rechargées.', 'info');
  };

  const handleToggleLiveSync = (enabled: boolean) => {
    setLiveSyncEnabled(enabled);
    saveLiveSyncEnabled(enabled);
    showToast(enabled ? 'Mise à jour en live activée (60 s).' : 'Mise à jour en live désactivée.', 'info');
  };

  const handleToggleEquity = (enabled: boolean) => {
    setEquityEnabled(enabled);
    saveEquityEnabled(enabled);
    const effectiveRules = getEffectiveShiftRulesForPlanning(
      shiftRules,
      selectedDispositif,
      selectedYear
    );
    setDataset((prev) => applySixWeekEquity(prev, effectiveRules, enabled));
    showToast(
      enabled ? 'Équité A/B sur 6 semaines activée.' : 'Équité automatique désactivée.',
      'info'
    );
  };

  const handleCloudSignIn = async () => {
    try {
      const res = await signInFirebaseAdmin();
      if (res === 'redirect') {
        showToast('Redirection vers Google…', 'info');
        return;
      }
      setCloudAdminEmail(res.email ?? 'Connecté');
      showToast(`Admin connecté : ${res.email ?? 'OK'}`, 'success');
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Erreur connexion Admin Firebase.', 'error');
    }
  };

  const handleCloudSignOut = async () => {
    await signOutFirebaseAdmin();
    setCloudAdminEmail(null);
    if (activeTab === 'admin') {
      setActiveTab('day');
    }
    showToast('Déconnecté de l’admin Cloud.', 'info');
  };

  const handleCloudPublish = async () => {
    if (!cloudAdminEmail) {
      showToast('Connectez-vous en tant qu’admin Google d’abord.', 'error');
      return;
    }
    if (dataset.professionals.length === 0) {
      showToast('Importez ou synchronisez d’abord ce planning avant de le publier.', 'error');
      return;
    }
    setIsSyncing(true);
    try {
      const res = await publishDatasetToCloud(
        {
          ...dataset,
          dispositif: selectedDispositif,
          year: selectedYear,
          planningKey: selectedPlanningKey,
        },
        cloudAdminEmail
      );
      showToast(
        `Publié (${getDispositifOption(selectedDispositif).shortLabel} ${selectedYear}) : ${res.proCount} pros (${res.monthCount} mois).`,
        'success'
      );
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Erreur de publication Cloud.', 'error');
    } finally {
      setIsSyncing(false);
    }
  };

  const handleUpdateShiftRules = (nextRules: ShiftRule[]) => {
    setShiftRules(nextRules);
    saveShiftRules(nextRules);
    if (dataset.origin === 'demo') {
      setDataset(generateDemoPlanning(dataset.year, nextRules));
    }
  };

  const handleResetShiftRules = () => {
    setShiftRules(DEFAULT_SHIFT_RULES);
    saveShiftRules(DEFAULT_SHIFT_RULES);
    if (dataset.origin === 'demo') {
      setDataset(generateDemoPlanning(dataset.year, DEFAULT_SHIFT_RULES));
    }
    showToast('Règles horaires MAS rétablies.', 'info');
  };

  const handleUpdateMapping = (next: ParserMappingConfig) => {
    setMappingConfig(next);
    saveMappingConfig(next);
  };

  const openDayDetail = (dateKey: string) => {
    setSelectedDate(dateKey);
    setActiveTab('day');
    setViewScope('pro');
  };

  const isPlanningEmpty = dataset.professionals.length === 0;

  return (
    <>
      <div className="liquid-ambient" aria-hidden="true" />

      {toast && (
        <div className={`toast-banner glass-card-strong ${toast.tone}`} role="status" aria-live="polite">
          <span>{toast.message}</span>
        </div>
      )}

      <main className="app-shell">
        <TopBar
          dataset={dataset}
          activeSource={activeSource}
          theme={theme}
          isSyncing={isSyncing}
          liveSyncActive={
            liveSyncEnabled &&
            Boolean(
              (activeSource && resolveEffectiveDirectSyncUrl(activeSource, powerAutomateGatewayUrl)) ||
                msalAccountName
            )
          }
          isAdmin={Boolean(cloudAdminEmail)}
          isAdminTabActive={activeTab === 'admin'}
          onToggleTheme={() => setTheme((t) => (t === 'light' ? 'dark' : 'light'))}
          onQuickSync={() => {
            const match = sources.find((s) => s.dispositif === selectedDispositif && s.year === selectedYear);
            if (match) void handleSyncSource(match);
            else setActiveTab('sharepoint');
          }}
          onOpenSharePoint={() => setActiveTab('sharepoint')}
          onOpenAdmin={() => setActiveTab('admin')}
        />

        {activeTab !== 'sharepoint' && (
          <PlanningSwitcher
            selectedDispositif={selectedDispositif}
            selectedYear={selectedYear}
            sources={sources}
            cloudCatalog={cloudCatalog}
            cachedKeys={cachedKeys}
            onChangeSelection={handleSelectSlot}
          />
        )}

        {activeTab !== 'sharepoint' && showHomeRolloverBanner && (
          <div className="rollover-banner" role="status">
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 10, flexWrap: 'wrap' }}>
              <div style={{ fontSize: 12.5, fontWeight: 700, color: 'var(--ink-primary)' }}>
                Année {currentYear} en cours : pensez à lier vos SharePoint <strong>{nextYear}</strong> ({missingNextYearCount} dispositif{missingNextYearCount > 1 ? 's' : ''} restant{missingNextYearCount > 1 ? 's' : ''}).
              </div>
              <div style={{ display: 'flex', gap: 6 }}>
                <button
                  type="button"
                  className="btn btn-sm btn-primary pressable"
                  onClick={() => setActiveTab('sharepoint')}
                >
                  Ajouter {nextYear}
                </button>
                <button
                  type="button"
                  className="btn btn-sm btn-glass pressable"
                  onClick={() => {
                    saveDismissedRolloverYear(nextYear);
                    setDismissedRolloverYear(nextYear);
                  }}
                >
                  Plus tard
                </button>
              </div>
            </div>
          </div>
        )}

        {activeTab !== 'sharepoint' && activeTab !== 'admin' && !isPlanningEmpty && (
          <ProSearchBar
            professionals={dataset.professionals}
            selectedProId={selectedProId}
            pinnedProId={pinnedProId}
            viewScope={viewScope}
            unitFilter={unitFilter}
            netVieFilter={netVieFilter}
            onSelectPro={(id) => {
              setSelectedProId(id);
              setViewScope('pro');
            }}
            onTogglePinPro={handleTogglePinPro}
            onChangeScope={setViewScope}
            onChangeUnitFilter={setUnitFilter}
            onChangeNetVieFilter={setNetVieFilter}
          />
        )}

        {activeTab !== 'sharepoint' && activeTab !== 'admin' && isPlanningEmpty && (
          <section className="glass-card slot-empty-card">
            <Layers size={28} style={{ color: 'var(--accent)' }} aria-hidden="true" />
            <div style={{ fontSize: 16, fontWeight: 800 }}>
              {getDispositifOption(selectedDispositif).label} · {selectedYear} non encore chargé
            </div>
            <div style={{ fontSize: 13, color: 'var(--ink-secondary)', maxWidth: 420 }}>
              Liez le fichier SharePoint correspondant à ce dispositif et cette année (ou importez son fichier Excel `.xlsx`) pour afficher ses professionnels et le publier sur tous les téléphones.
            </div>
            <button
              type="button"
              className="btn btn-primary pressable"
              onClick={() => setActiveTab('sharepoint')}
            >
              <Plus size={15} />
              Lier / importer ce planning
            </button>
          </section>
        )}

        {activeTab === 'day' && !isPlanningEmpty && (
          <DayView
            professionals={dataset.professionals}
            selectedPro={selectedPro}
            selectedDate={selectedDate}
            viewScope={viewScope}
            unitFilter={unitFilter}
            netVieFilter={netVieFilter}
            onChangeDate={setSelectedDate}
            onSelectPro={(id) => {
              setSelectedProId(id);
              setViewScope('pro');
            }}
          />
        )}

        {activeTab === 'week' && !isPlanningEmpty && (
          <WeekView
            professionals={dataset.professionals}
            selectedPro={selectedPro}
            selectedDate={selectedDate}
            viewScope={viewScope}
            unitFilter={unitFilter}
            netVieFilter={netVieFilter}
            onChangeDate={setSelectedDate}
            onOpenDay={openDayDetail}
            onSelectPro={(id) => {
              setSelectedProId(id);
              setViewScope('pro');
            }}
          />
        )}

        {activeTab === 'month' && !isPlanningEmpty && (
          <MonthView
            selectedPro={selectedPro}
            selectedDate={selectedDate}
            onChangeDate={setSelectedDate}
            onOpenDay={openDayDetail}
          />
        )}

        {activeTab === 'sharepoint' && (
          <SharePointSheet
            sources={sources}
            activeSourceId={activeSourceId}
            selectedDispositif={selectedDispositif}
            selectedYear={selectedYear}
            cloudCatalog={cloudCatalog}
            dataset={dataset}
            azureConfig={azureConfig}
            msalAccountName={msalAccountName}
            shiftRules={shiftRules}
            mappingConfig={mappingConfig}
            isSyncing={isSyncing}
            liveSyncEnabled={liveSyncEnabled}
            equityEnabled={equityEnabled}
            cloudStatus={cloudStatus}
            cloudAdminEmail={cloudAdminEmail}
            powerAutomateGatewayUrl={powerAutomateGatewayUrl}
            onSavePowerAutomateGatewayUrl={handleSavePowerAutomateGatewayUrl}
            onToggleLiveSync={handleToggleLiveSync}
            onToggleEquity={handleToggleEquity}
            dismissedRolloverYear={dismissedRolloverYear}
            onDismissRolloverYear={(yr) => {
              saveDismissedRolloverYear(yr);
              setDismissedRolloverYear(yr);
            }}
            onCloudSignIn={handleCloudSignIn}
            onCloudSignOut={handleCloudSignOut}
            onCloudPublish={handleCloudPublish}
            onOpenAdmin={() => setActiveTab('admin')}
            onAddSource={handleAddSource}
            onUpdateSource={handleUpdateSource}
            onSelectSource={handleSelectSource}
            onSelectSlot={handleSelectSlot}
            onDeleteSource={handleDeleteSource}
            onUpdateSourceDirectUrl={handleUpdateSourceDirectUrl}
            onDeleteCloudPlanning={handleDeleteCloudPlanning}
            onSaveAzureConfig={handleSaveAzureConfig}
            onSignIn={handleSignIn}
            onSignOut={handleSignOut}
            onSyncSource={(src) => handleSyncSource(src, { activateSlot: true })}
            onSyncAllSources={handleSyncAllSources}
            onImportExcelFile={handleImportExcelFile}
            onDownloadSampleExcel={handleDownloadSampleExcel}
            onResetDemo={handleResetDemo}
            onUpdateShiftRules={handleUpdateShiftRules}
            onResetShiftRules={handleResetShiftRules}
            onUpdateMapping={handleUpdateMapping}
          />
        )}

        {activeTab === 'admin' && cloudAdminEmail && (
          <AdminStatsView
            dataset={dataset}
            onSelectPro={(id) => {
              setSelectedProId(id);
              setViewScope('pro');
              setActiveTab('day');
            }}
          />
        )}
      </main>

      <BottomDock activeTab={activeTab} onChangeTab={setActiveTab} />
    </>
  );
}

export default App;
