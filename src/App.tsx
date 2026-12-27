import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type {
  AppTab,
  AzureAuthConfig,
  NetVieGroup,
  ParserMappingConfig,
  PlanningDataset,
  SharePointSource,
  ShiftRule,
  UnitId,
} from './types/planning';
import { DEFAULT_SHIFT_RULES } from './data/defaultConfig';
import { generateDemoPlanning } from './data/demoPlanning';
import {
  clearCachedDataset,
  loadActiveSourceId,
  loadAzureConfig,
  loadCachedDataset,
  loadEquityEnabled,
  loadLiveSyncEnabled,
  loadMappingConfig,
  loadPinnedProId,
  loadShiftRules,
  loadSources,
  loadTheme,
  saveActiveSourceId,
  saveAzureConfig,
  saveCachedDataset,
  saveEquityEnabled,
  saveLiveSyncEnabled,
  saveMappingConfig,
  savePinnedProId,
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
  signInMicrosoft365,
  signOutMicrosoft365,
} from './services/sharepointClient';
import { generateSampleWorkbook, parseWorkbookArrayBuffer } from './services/excelParser';
import { applySixWeekEquity } from './services/equityEngine';
import {
  onFirebaseAdminChanged,
  publishDatasetToCloud,
  signInFirebaseAdmin,
  signOutFirebaseAdmin,
  subscribeToCloudPlanning,
  type CloudSyncStatus,
} from './services/firebaseClient';
import { getTodayKey } from './utils/dateUtils';
import { TopBar } from './components/TopBar';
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

export function App() {
  const [theme, setTheme] = useState<ThemeMode>(() => loadTheme());
  const [activeTab, setActiveTab] = useState<AppTab>('day');
  const [selectedDate, setSelectedDate] = useState<string>(() => getTodayKey());

  const [sources, setSources] = useState<SharePointSource[]>(() => loadSources());
  const [activeSourceId, setActiveSourceId] = useState<string>(() => loadActiveSourceId());
  const [azureConfig, setAzureConfig] = useState<AzureAuthConfig>(() => loadAzureConfig());
  const [msalAccountName, setMsalAccountName] = useState<string | null>(null);
  const [shiftRules, setShiftRules] = useState<ShiftRule[]>(() => loadShiftRules());
  const [mappingConfig, setMappingConfig] = useState<ParserMappingConfig>(() => loadMappingConfig());

  const [dataset, setDataset] = useState<PlanningDataset>(() => {
    const cached = loadCachedDataset();
    if (cached) return cached;
    return generateDemoPlanning(2027, loadShiftRules());
  });

  const [pinnedProId, setPinnedProId] = useState<string | null>(() => loadPinnedProId());
  const [selectedProId, setSelectedProId] = useState<string | null>(() => {
    const pinned = loadPinnedProId();
    if (pinned) return pinned;
    const cached = loadCachedDataset();
    if (cached?.professionals[0]) return cached.professionals[0].id;
    return null;
  });

  const [viewScope, setViewScope] = useState<ViewScope>('pro');
  const [unitFilter, setUnitFilter] = useState<UnitId | 'ALL'>('ALL');
  const [netVieFilter, setNetVieFilter] = useState<NetVieGroup | 'ALL'>('ALL');
  const [isSyncing, setIsSyncing] = useState(false);
  const [liveSyncEnabled, setLiveSyncEnabled] = useState<boolean>(() => loadLiveSyncEnabled());
  const [equityEnabled, setEquityEnabled] = useState<boolean>(() => loadEquityEnabled());
  const [cloudStatus, setCloudStatus] = useState<CloudSyncStatus>('connecting');
  const [cloudAdminEmail, setCloudAdminEmail] = useState<string | null>(null);
  const [toast, setToast] = useState<ToastState | null>(null);
  const lastAutoSyncRef = useRef<number>(0);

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

  // Garder un pro valide sélectionné lorsque le dataset change
  useEffect(() => {
    if (dataset.professionals.length === 0) {
      setSelectedProId(null);
      return;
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

  // Écoute temps réel Firestore : met à jour TOUS les téléphones sans configuration
  useEffect(() => {
    const unsub = subscribeToCloudPlanning(
      (cloudDataset) => {
        const withEquity = applySixWeekEquity(cloudDataset, shiftRules, equityEnabled);
        setDataset(withEquity);
        saveCachedDataset(withEquity);
      },
      (status) => {
        setCloudStatus(status);
      }
    );
    return unsub;
  }, [shiftRules, equityEnabled]);

  const handleSyncSource = useCallback(
    async (source: SharePointSource, options?: { silent?: boolean }) => {
      const silent = Boolean(options?.silent);
      // Option directe (Power Automate / URL HTTPS vers le .xlsx) sans Client ID Azure
      if (source.directSyncUrl?.trim()) {
        if (!silent) setIsSyncing(true);
        try {
          const { buffer, fileName } = await fetchDirectWorkbookUrl(source.directSyncUrl);
          const parsed = parseWorkbookArrayBuffer(buffer, {
            sourceId: source.id,
            title: `${source.label} (${fileName})`,
            origin: 'sharepoint',
            year: source.year,
            rules: shiftRules,
            mapping: mappingConfig,
            equityEnabled,
          });

          setDataset(parsed);
          saveCachedDataset(parsed);
          const syncedAt = new Date().toISOString();
          lastAutoSyncRef.current = Date.now();
          setSources((prev) => {
            const updated = prev.map((s) => (s.id === source.id ? { ...s, lastSyncedAt: syncedAt } : s));
            saveSources(updated);
            return updated;
          });
          setActiveSourceId(source.id);
          saveActiveSourceId(source.id);

          // Si admin Firebase connecté, publier automatiquement vers tous les téléphones !
          if (cloudAdminEmail) {
            try {
              await publishDatasetToCloud(parsed, cloudAdminEmail);
            } catch {
              // non bloquant en mode silencieux
            }
          }

          if (!silent) {
            showToast(
              cloudAdminEmail
                ? `Synchronisé & publié Cloud : ${parsed.professionals.length} pros.`
                : `Synchronisé en live : ${parsed.professionals.length} pros (${parsed.availableMonths.length} mois).`,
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
        const parsed = parseWorkbookArrayBuffer(buffer, {
          sourceId: source.id,
          title: `${source.label} (${fileName})`,
          origin: 'sharepoint',
          year: source.year,
          rules: shiftRules,
          mapping: mappingConfig,
          equityEnabled,
        });

        setDataset(parsed);
        saveCachedDataset(parsed);
        const syncedAt = new Date().toISOString();
        lastAutoSyncRef.current = Date.now();
        setSources((prev) => {
          const updated = prev.map((s) => (s.id === source.id ? { ...s, lastSyncedAt: syncedAt } : s));
          saveSources(updated);
          return updated;
        });
        setActiveSourceId(source.id);
        saveActiveSourceId(source.id);

        if (cloudAdminEmail) {
          try {
            await publishDatasetToCloud(parsed, cloudAdminEmail);
          } catch {
            // non bloquant
          }
        }

        if (!silent) {
          showToast(`Synchronisé : ${parsed.professionals.length} pros (${parsed.availableMonths.length} mois).`, 'success');
        }
      } catch (err) {
        if (!silent) {
          showToast(err instanceof Error ? err.message : 'Erreur lors de la synchronisation.', 'error');
        }
      } finally {
        if (!silent) setIsSyncing(false);
      }
    },
    [azureConfig, shiftRules, mappingConfig, equityEnabled, cloudAdminEmail, showToast]
  );

  const activeSource = useMemo(
    () => sources.find((s) => s.id === activeSourceId) ?? sources[0],
    [sources, activeSourceId]
  );

  // Live Auto-Sync : au chargement, au retour sur l'onglet/téléphone, et toutes les 60 s
  useEffect(() => {
    if (!liveSyncEnabled || !activeSource) return;
    const canSilentSync = Boolean(activeSource.directSyncUrl?.trim()) || Boolean(msalAccountName && azureConfig.clientId.trim());
    if (!canSilentSync) return;

    const triggerIfDue = (cooldownMs: number) => {
      if (Date.now() - lastAutoSyncRef.current < cooldownMs) return;
      if (typeof document !== 'undefined' && document.visibilityState === 'hidden') return;
      void handleSyncSource(activeSource, { silent: true });
    };

    // Synchro silencieuse immédiate au démarrage si une source live est prête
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
  }, [liveSyncEnabled, activeSource, msalAccountName, azureConfig.clientId, handleSyncSource]);

  // Traiter le retour de redirection Microsoft 365 (mobile / PWA) et vérifier la session existante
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
            if (target) {
              await handleSyncSource(target);
            }
          }
          return;
        }
        const acc = await getActiveMsalAccount(azureConfig);
        if (!cancelled) {
          setMsalAccountName(acc?.username ?? acc?.name ?? null);
        }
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
    setPinnedProId(next);
    savePinnedProId(next);
    if (next) {
      setSelectedProId(next);
      showToast('Épinglé comme « Mon planning ».', 'success');
    } else {
      showToast('Favori retiré.', 'info');
    }
  };

  const handleAddSource = (input: Omit<SharePointSource, 'id'>) => {
    const created: SharePointSource = {
      ...input,
      id: `sp-${input.year}-${Date.now()}`,
    };
    const next = [...sources, created].sort((a, b) => b.year - a.year);
    setSources(next);
    saveSources(next);
    setActiveSourceId(created.id);
    saveActiveSourceId(created.id);
    showToast(`Source « ${created.label} » ajoutée et activée.`, 'success');
  };

  const handleSelectSource = (sourceId: string) => {
    setActiveSourceId(sourceId);
    saveActiveSourceId(sourceId);
    const src = sources.find((s) => s.id === sourceId);
    if (src) {
      showToast(`Source active : ${src.label} (${src.year})`, 'info');
    }
  };

  const handleDeleteSource = (sourceId: string) => {
    const next = sources.filter((s) => s.id !== sourceId);
    if (next.length === 0) return;
    setSources(next);
    saveSources(next);
    if (activeSourceId === sourceId) {
      setActiveSourceId(next[0].id);
      saveActiveSourceId(next[0].id);
    }
    showToast('Source supprimée.', 'info');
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

  const handleImportExcelFile = async (file: File) => {
    setIsSyncing(true);
    try {
      const buffer = await file.arrayBuffer();
      const yearMatch = file.name.match(/\b(20\d{2})\b/);
      const detectedYear = yearMatch ? Number(yearMatch[1]) : activeSource?.year ?? new Date().getFullYear();
      const parsed = parseWorkbookArrayBuffer(buffer, {
        sourceId: `excel-${Date.now()}`,
        title: file.name,
        origin: 'excel',
        year: detectedYear,
        rules: shiftRules,
        mapping: mappingConfig,
      });
      setDataset(parsed);
      saveCachedDataset(parsed);
      setActiveTab('day');
      showToast(`Excel importé : ${parsed.professionals.length} pros chargés.`, 'success');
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
      a.download = `Modele_Planning_MAS_${dataset.year}.xlsx`;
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
    const demo = generateDemoPlanning(2027, shiftRules);
    setDataset(demo);
    setActiveTab('day');
    showToast('Données de démonstration 2027 rechargées.', 'info');
  };

  const handleToggleLiveSync = (enabled: boolean) => {
    setLiveSyncEnabled(enabled);
    saveLiveSyncEnabled(enabled);
    showToast(enabled ? 'Mise à jour en live activée (60 s).' : 'Mise à jour en live désactivée.', 'info');
  };

  const handleToggleEquity = (enabled: boolean) => {
    setEquityEnabled(enabled);
    saveEquityEnabled(enabled);
    setDataset((prev) => applySixWeekEquity(prev, shiftRules, enabled));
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
    setIsSyncing(true);
    try {
      const res = await publishDatasetToCloud(dataset, cloudAdminEmail);
      showToast(
        `Publié sur tous les téléphones : ${res.proCount} pros (${res.monthCount} mois).`,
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
          liveSyncActive={liveSyncEnabled && Boolean(activeSource?.directSyncUrl || msalAccountName)}
          isAdmin={Boolean(cloudAdminEmail)}
          isAdminTabActive={activeTab === 'admin'}
          onToggleTheme={() => setTheme((t) => (t === 'light' ? 'dark' : 'light'))}
          onQuickSync={() => activeSource && handleSyncSource(activeSource)}
          onOpenSharePoint={() => setActiveTab('sharepoint')}
          onOpenAdmin={() => setActiveTab('admin')}
        />

        {activeTab !== 'sharepoint' && activeTab !== 'admin' && (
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

        {activeTab === 'day' && (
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

        {activeTab === 'week' && (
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

        {activeTab === 'month' && (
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
            onToggleLiveSync={handleToggleLiveSync}
            onToggleEquity={handleToggleEquity}
            onCloudSignIn={handleCloudSignIn}
            onCloudSignOut={handleCloudSignOut}
            onCloudPublish={handleCloudPublish}
            onOpenAdmin={() => setActiveTab('admin')}
            onAddSource={handleAddSource}
            onSelectSource={handleSelectSource}
            onDeleteSource={handleDeleteSource}
            onUpdateSourceDirectUrl={handleUpdateSourceDirectUrl}
            onSaveAzureConfig={handleSaveAzureConfig}
            onSignIn={handleSignIn}
            onSignOut={handleSignOut}
            onSyncSource={handleSyncSource}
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
