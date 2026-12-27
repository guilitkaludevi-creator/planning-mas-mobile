import { useCallback, useEffect, useMemo, useState } from 'react';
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
  loadMappingConfig,
  loadPinnedProId,
  loadShiftRules,
  loadSources,
  loadTheme,
  saveActiveSourceId,
  saveAzureConfig,
  saveCachedDataset,
  saveMappingConfig,
  savePinnedProId,
  saveShiftRules,
  saveSources,
  saveTheme,
  type ThemeMode,
} from './services/storage';
import {
  acquireGraphAccessToken,
  fetchSharePointWorkbook,
  getActiveMsalAccount,
  signInMicrosoft365,
  signOutMicrosoft365,
} from './services/sharepointClient';
import { generateSampleWorkbook, parseWorkbookArrayBuffer } from './services/excelParser';
import { getTodayKey } from './utils/dateUtils';
import { TopBar } from './components/TopBar';
import { ProSearchBar, type ViewScope } from './components/ProSearchBar';
import { DayView } from './components/DayView';
import { WeekView } from './components/WeekView';
import { MonthView } from './components/MonthView';
import { SharePointSheet } from './components/SharePointSheet';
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
    return generateDemoPlanning(new Date().getFullYear(), loadShiftRules());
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
  const [toast, setToast] = useState<ToastState | null>(null);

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

  // Vérifier si un compte Microsoft 365 est déjà en session
  useEffect(() => {
    getActiveMsalAccount(azureConfig).then((acc) => {
      setMsalAccountName(acc?.username ?? acc?.name ?? null);
    });
  }, [azureConfig]);

  const activeSource = useMemo(
    () => sources.find((s) => s.id === activeSourceId) ?? sources[0],
    [sources, activeSourceId]
  );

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

  const handleSaveAzureConfig = (cfg: AzureAuthConfig) => {
    setAzureConfig(cfg);
    saveAzureConfig(cfg);
    showToast('Identifiants Microsoft 365 enregistrés.', 'success');
  };

  const handleSignIn = async () => {
    try {
      const res = await signInMicrosoft365(azureConfig);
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

  const handleSyncSource = async (source: SharePointSource) => {
    if (!azureConfig.clientId.trim()) {
      setActiveTab('sharepoint');
      showToast('Renseignez le Client ID Microsoft 365 ou importez le fichier Excel (.xlsx).', 'error');
      return;
    }

    setIsSyncing(true);
    try {
      const token = await acquireGraphAccessToken(azureConfig);
      const { buffer, fileName } = await fetchSharePointWorkbook(source.url, token);
      const parsed = parseWorkbookArrayBuffer(buffer, {
        sourceId: source.id,
        title: `${source.label} (${fileName})`,
        origin: 'sharepoint',
        year: source.year,
        rules: shiftRules,
        mapping: mappingConfig,
      });

      setDataset(parsed);
      saveCachedDataset(parsed);
      const syncedAt = new Date().toISOString();
      const updatedSources = sources.map((s) => (s.id === source.id ? { ...s, lastSyncedAt: syncedAt } : s));
      setSources(updatedSources);
      saveSources(updatedSources);
      setActiveSourceId(source.id);
      saveActiveSourceId(source.id);
      showToast(`Synchronisé : ${parsed.professionals.length} pros (${parsed.availableMonths.length} mois).`, 'success');
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Erreur lors de la synchronisation.', 'error');
    } finally {
      setIsSyncing(false);
    }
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
    const demo = generateDemoPlanning(new Date().getFullYear(), shiftRules);
    setDataset(demo);
    setActiveTab('day');
    showToast('Données de démonstration MAS rechargées.', 'info');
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
          onToggleTheme={() => setTheme((t) => (t === 'light' ? 'dark' : 'light'))}
          onQuickSync={() => activeSource && handleSyncSource(activeSource)}
          onOpenSharePoint={() => setActiveTab('sharepoint')}
        />

        {activeTab !== 'sharepoint' && (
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
            onAddSource={handleAddSource}
            onSelectSource={handleSelectSource}
            onDeleteSource={handleDeleteSource}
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
      </main>

      <BottomDock activeTab={activeTab} onChangeTab={setActiveTab} />
    </>
  );
}

export default App;
