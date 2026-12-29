import { useEffect, useMemo, useRef, useState } from 'react';
import {
  BarChart3,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Cloud,
  Copy,
  Download,
  ExternalLink,
  FileSpreadsheet,
  KeyRound,
  Layers,
  Pencil,
  Plus,
  RefreshCw,
  RotateCcw,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  DISPOSITIFS,
  buildPlanningKey,
  getCurrentYearPair,
  getDispositifOption,
  inferDispositifFromText,
} from '../data/defaultConfig';
import type {
  AzureAuthConfig,
  CloudPlanningSummary,
  DispositifId,
  ParserMappingConfig,
  PlanningDataset,
  SharePointSource,
  ShiftRule,
} from '../types/planning';
import {
  getAppRedirectUri,
  parseSharePointUrl,
  resolveEffectiveDirectSyncUrl,
} from '../services/sharepointClient';

interface SharePointSheetProps {
  sources: SharePointSource[];
  activeSourceId: string;
  selectedDispositif: DispositifId;
  selectedYear: number;
  cloudCatalog: CloudPlanningSummary[];
  dataset: PlanningDataset;
  azureConfig: AzureAuthConfig;
  msalAccountName: string | null;
  shiftRules: ShiftRule[];
  mappingConfig: ParserMappingConfig;
  isSyncing: boolean;
  liveSyncEnabled: boolean;
  equityEnabled: boolean;
  cloudStatus: string;
  cloudAdminEmail: string | null;
  powerAutomateGatewayUrl?: string;
  onSavePowerAutomateGatewayUrl?: (url: string) => void;
  onToggleLiveSync: (enabled: boolean) => void;
  onToggleEquity: (enabled: boolean) => void;
  onDismissRolloverYear?: (year: number) => void;
  dismissedRolloverYear?: number | null;
  initialBaseYear?: number | null;
  onCloudSignIn: () => Promise<void>;
  onCloudSignOut: () => Promise<void>;
  onCloudPublish: () => Promise<void>;
  onOpenAdmin?: () => void;
  onAddSource: (source: Omit<SharePointSource, 'id'>) => void;
  onUpdateSource: (sourceId: string, patch: Partial<Omit<SharePointSource, 'id'>>) => void;
  onSelectSource: (sourceId: string) => void;
  onSelectSlot: (dispositif: DispositifId, year: number) => void;
  onDeleteSource: (sourceId: string) => void;
  onUpdateSourceDirectUrl: (sourceId: string, directSyncUrl: string) => void;
  onDeleteCloudPlanning?: (planningKey: string) => Promise<void>;
  onSaveAzureConfig: (config: AzureAuthConfig) => void;
  onSignIn: (configOverride?: AzureAuthConfig) => Promise<void>;
  onSignOut: () => Promise<void>;
  onSyncSource: (source: SharePointSource) => Promise<void>;
  onSyncAllSources?: () => Promise<void>;
  onImportExcelFile: (
    file: File,
    target?: { dispositif: DispositifId; year: number }
  ) => Promise<void>;
  onDownloadSampleExcel: () => void;
  onResetDemo: () => void;
  onUpdateShiftRules: (rules: ShiftRule[]) => void;
  onResetShiftRules: () => void;
  onUpdateMapping: (config: ParserMappingConfig) => void;
}

export function SharePointSheet({
  sources,
  activeSourceId,
  selectedDispositif,
  selectedYear,
  cloudCatalog,
  dataset,
  azureConfig,
  msalAccountName,
  shiftRules,
  mappingConfig,
  isSyncing,
  liveSyncEnabled,
  equityEnabled,
  onDismissRolloverYear,
  dismissedRolloverYear,
  initialBaseYear,
  cloudStatus,
  cloudAdminEmail,
  powerAutomateGatewayUrl = '',
  onSavePowerAutomateGatewayUrl,
  onToggleLiveSync,
  onToggleEquity,
  onCloudSignIn,
  onCloudSignOut,
  onCloudPublish,
  onOpenAdmin,
  onAddSource,
  onUpdateSource,
  onSelectSource,
  onSelectSlot,
  onDeleteSource,
  onUpdateSourceDirectUrl: _onUpdateSourceDirectUrl,
  onDeleteCloudPlanning,
  onSaveAzureConfig,
  onSignIn,
  onSignOut,
  onSyncSource,
  onSyncAllSources,
  onImportExcelFile,
  onDownloadSampleExcel,
  onResetDemo,
  onUpdateShiftRules,
  onResetShiftRules,
  onUpdateMapping,
}: SharePointSheetProps) {
  const [currentYear, nextYear] = useMemo(() => getCurrentYearPair(), []);
  const [baseYear, setBaseYear] = useState<number>(() => initialBaseYear ?? currentYear);
  const [dispFilter, setDispFilter] = useState<DispositifId | 'ALL'>('ALL');

  const missingNextYearDispositifs = useMemo(
    () =>
      DISPOSITIFS.filter(
        (d) =>
          !sources.some((s) => s.dispositif === d.id && s.year === nextYear) &&
          !cloudCatalog.some((c) => c.dispositif === d.id && c.year === nextYear)
      ),
    [sources, cloudCatalog, nextYear]
  );

  const showRolloverCard =
    missingNextYearDispositifs.length > 0 && dismissedRolloverYear !== nextYear;

  const [showAddForm, setShowAddForm] = useState(false);
  const [editingSourceId, setEditingSourceId] = useState<string | null>(null);
  const [formDispositif, setFormDispositif] = useState<DispositifId>(selectedDispositif || 'AS_JOUR');
  const [formLabel, setFormLabel] = useState('');
  const [formYear, setFormYear] = useState(String(selectedYear || 2027));
  const [formUrl, setFormUrl] = useState('');
  const [formDirectUrl, setFormDirectUrl] = useState('');
  const [urlError, setUrlError] = useState('');

  const [importDispositif, setImportDispositif] = useState<DispositifId>(selectedDispositif || 'AS_JOUR');
  const [importYear, setImportYear] = useState<number>(selectedYear || 2027);

  const [loginHintDraft, setLoginHintDraft] = useState(azureConfig.loginHint ?? '');
  const [gatewayDraft, setGatewayDraft] = useState(powerAutomateGatewayUrl);
  useEffect(() => {
    setGatewayDraft(powerAutomateGatewayUrl);
  }, [powerAutomateGatewayUrl]);
  const [clientIdDraft, setClientIdDraft] = useState(azureConfig.clientId);
  const [tenantIdDraft, setTenantIdDraft] = useState(azureConfig.tenantId);
  const [includeSitesDraft, setIncludeSitesDraft] = useState(Boolean(azureConfig.includeSitesScope));
  const [showDsiGuide, setShowDsiGuide] = useState(false);
  const [showRules, setShowRules] = useState(false);
  const [copiedRedirect, setCopiedRedirect] = useState(false);
  const [copiedDsiMessage, setCopiedDsiMessage] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const formRef = useRef<HTMLFormElement>(null);
  const redirectUri = getAppRedirectUri();

  const pairYears = useMemo(() => [baseYear, baseYear + 1], [baseYear]);

  const configuredPairCount = useMemo(() => {
    let count = 0;
    for (const d of DISPOSITIFS) {
      for (const y of pairYears) {
        if (sources.some((s) => s.dispositif === d.id && s.year === y)) count += 1;
      }
    }
    return count;
  }, [sources, pairYears]);

  const publishedPairCount = useMemo(() => {
    let count = 0;
    for (const d of DISPOSITIFS) {
      for (const y of pairYears) {
        if (cloudCatalog.some((c) => c.dispositif === d.id && c.year === y)) count += 1;
      }
    }
    return count;
  }, [cloudCatalog, pairYears]);

  const syncableCount = useMemo(
    () =>
      sources.filter(
        (s) =>
          Boolean(resolveEffectiveDirectSyncUrl(s, powerAutomateGatewayUrl)) ||
          Boolean(msalAccountName && azureConfig.clientId.trim())
      ).length,
    [sources, powerAutomateGatewayUrl, msalAccountName, azureConfig.clientId]
  );

  const formAutoSyncPreview = useMemo(() => {
    if (formDirectUrl.trim()) return 'explicit';
    if (!formUrl.trim() || !powerAutomateGatewayUrl.trim()) return 'none';
    const parsed = parseSharePointUrl(formUrl);
    if (!parsed.isValid) return 'none';
    if (parsed.sourcedocGuid || parsed.siteRelativePath) return 'gateway';
    return 'missing_guid';
  }, [formUrl, formDirectUrl, powerAutomateGatewayUrl]);

  const openAddForSlot = (dispositif: DispositifId, year: number) => {
    const opt = getDispositifOption(dispositif);
    setEditingSourceId(null);
    setFormDispositif(dispositif);
    setFormYear(String(year));
    setFormLabel(`PLANNING ${opt.label.toUpperCase()} ${year}`);
    setFormUrl('');
    setFormDirectUrl('');
    setUrlError('');
    setShowAddForm(true);
    window.setTimeout(() => formRef.current?.scrollIntoView({ behavior: 'smooth', block: 'center' }), 60);
  };

  const openEditSource = (src: SharePointSource) => {
    setEditingSourceId(src.id);
    setFormDispositif(src.dispositif);
    setFormYear(String(src.year));
    setFormLabel(src.label);
    setFormUrl(src.url);
    setFormDirectUrl(src.directSyncUrl ?? '');
    setUrlError('');
    setShowAddForm(true);
    window.setTimeout(() => formRef.current?.scrollIntoView({ behavior: 'smooth', block: 'center' }), 60);
  };

  const handleFormSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const parsed = parseSharePointUrl(formUrl);
    if (!parsed.isValid) {
      setUrlError(parsed.error || 'URL SharePoint invalide.');
      return;
    }
    const yearNum = Number(formYear);
    if (!Number.isInteger(yearNum) || yearNum < 2020 || yearNum > 2050) {
      setUrlError('Année invalide (ex: 2027).');
      return;
    }
    setUrlError('');
    const opt = getDispositifOption(formDispositif);
    const label = formLabel.trim() || `PLANNING ${opt.label.toUpperCase()} ${yearNum}`;

    if (editingSourceId) {
      onUpdateSource(editingSourceId, {
        label,
        year: yearNum,
        dispositif: formDispositif,
        url: formUrl.trim(),
        directSyncUrl: formDirectUrl.trim() || undefined,
      });
    } else {
      onAddSource({
        label,
        year: yearNum,
        dispositif: formDispositif,
        url: formUrl.trim(),
        directSyncUrl: formDirectUrl.trim() || undefined,
        sourceType: 'sharepoint',
      });
    }
    setShowAddForm(false);
    setEditingSourceId(null);
    setFormUrl('');
    setFormDirectUrl('');
  };

  const handleCopyRedirect = () => {
    navigator.clipboard?.writeText(redirectUri).then(() => {
      setCopiedRedirect(true);
      setTimeout(() => setCopiedRedirect(false), 1800);
    });
  };

  const handleCopyDsiRequest = () => {
    const emailLine = loginHintDraft.trim() ? ` (compte concerné : ${loginHintDraft.trim()})` : '';
    const msg = [
      'Bonjour,',
      `Pour connecter notre petite application web mobile de lecture des plannings SharePoint MAS${emailLine}, pourriez-vous créer (ou autoriser) une inscription d’application dans Microsoft Entra ID ?`,
      '',
      '- Nom : Planning MAS Mobile',
      '- Type de plateforme : Single-page application (SPA)',
      `- URI de redirection : ${redirectUri}`,
      '- Autorisations API Microsoft Graph (déléguées, lecture seule) : User.Read, Files.Read.All (et optionnellement Sites.Read.All si lien doc2.aspx)',
      '- À nous transmettre : l’ID d’application (client) et l’ID de locataire (tenant).',
      '',
      'Merci beaucoup !',
    ].join('\n');
    navigator.clipboard?.writeText(msg).then(() => {
      setCopiedDsiMessage(true);
      setTimeout(() => setCopiedDsiMessage(false), 2200);
    });
  };

  const visibleDispositifs = useMemo(
    () => (dispFilter === 'ALL' ? DISPOSITIFS : DISPOSITIFS.filter((d) => d.id === dispFilter)),
    [dispFilter]
  );

  const workRules = shiftRules.filter((r) => r.category === 'work');

  const handleRuleFieldChange = (code: string, field: 'pauseStart' | 'pauseEnd' | 'netHours', val: string) => {
    const updated = shiftRules.map((r) => {
      if (r.code !== code) return r;
      if (field === 'netHours') {
        const n = Number(val.replace(',', '.'));
        return Number.isFinite(n) && n >= 0 ? { ...r, netHours: n } : r;
      }
      return { ...r, [field]: val };
    });
    onUpdateShiftRules(updated);
  };

  return (
    <div className="view-stack">
      {/* 0. Diffusion temps réel Firebase / Firestore */}
      <section className="glass-card section-card">
        <div className="section-header">
          <h2 className="section-title">
            <Cloud size={17} />
            Synchro Cloud (Tous les téléphones)
          </h2>
          <span className={`status-badge ${cloudStatus === 'live' ? 'ok' : 'warn'}`}>
            {cloudStatus === 'live'
              ? 'Cloud Live'
              : cloudStatus === 'connecting'
              ? 'Connexion…'
              : cloudStatus === 'empty'
              ? 'Non publié'
              : 'Hors ligne'}
          </span>
        </div>

        <p style={{ margin: 0, fontSize: 12.5, color: 'var(--ink-secondary)', lineHeight: 1.45 }}>
          Chaque couple <strong>Dispositif + Année</strong> dispose de son propre espace isolé dans{' '}
          <strong>Firebase Firestore</strong> : aucun écrasement entre vos 12 plannings, et tous les téléphones sont mis à jour en direct sans configuration.
        </p>

        {cloudAdminEmail ? (
          <div style={{ fontSize: 12.5, fontWeight: 700, color: 'var(--ink-secondary)' }}>
            Admin connecté : {cloudAdminEmail} (publication auto activée)
          </div>
        ) : null}

        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
          {!cloudAdminEmail ? (
            <button type="button" className="btn btn-sm btn-primary pressable" onClick={onCloudSignIn}>
              Connexion Admin (Google)
            </button>
          ) : (
            <>
              <button
                type="button"
                className="btn btn-sm btn-primary pressable"
                onClick={onCloudPublish}
                disabled={isSyncing || dataset.professionals.length === 0}
              >
                <Upload size={14} />
                Publier « {getDispositifOption(selectedDispositif).shortLabel} {selectedYear} »
              </button>
              {onOpenAdmin && (
                <button
                  type="button"
                  className="btn btn-sm btn-glass pressable"
                  onClick={onOpenAdmin}
                >
                  <BarChart3 size={14} />
                  Bilan Admin
                </button>
              )}
              <button type="button" className="btn btn-sm btn-danger pressable" onClick={onCloudSignOut}>
                Déconnexion Admin
              </button>
            </>
          )}
        </div>

        <label
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: 9,
            padding: '10px 12px',
            borderRadius: 14,
            background: 'var(--glass-bg-subtle)',
            border: '1px solid var(--glass-border-subtle)',
            fontSize: 12.5,
            fontWeight: 700,
            color: 'var(--ink-primary)',
            cursor: 'pointer',
          }}
        >
          <input
            type="checkbox"
            checked={equityEnabled}
            onChange={(e) => onToggleEquity(e.target.checked)}
          />
          <span>Équité A/B automatique sur cycle de 6 semaines (M2a 13h–14h · M2b 13h30–14h30)</span>
        </label>
      </section>

      {/* 1. Matrice multi-SharePoint : 6 Dispositifs × 2 Années */}
      <section className="glass-card section-card">
        <div className="section-header" style={{ flexWrap: 'wrap', gap: 8 }}>
          <div>
            <h2 className="section-title">
              <Layers size={17} />
              Plannings SharePoint (Dispositifs &amp; Années)
            </h2>
            <div className="tabular-nums" style={{ fontSize: 11.5, fontWeight: 700, color: 'var(--ink-secondary)', marginTop: 2 }}>
              {configuredPairCount} / {DISPOSITIFS.length * 2} liens configurés · {publishedPairCount} publiés Cloud
            </div>
          </div>

          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            {onSyncAllSources && syncableCount > 1 && (
              <button
                type="button"
                className="btn btn-sm btn-glass pressable"
                onClick={onSyncAllSources}
                disabled={isSyncing}
              >
                <RefreshCw size={13} className={isSyncing ? 'spinning' : ''} />
                Tout sync ({syncableCount})
              </button>
            )}
            <button
              type="button"
              className="btn btn-sm btn-primary pressable"
              onClick={() => openAddForSlot(selectedDispositif, selectedYear)}
            >
              <Plus size={14} />
              Ajouter un SharePoint
            </button>
          </div>
        </div>

        {/* Proposition automatique d'année suivante (2027 en 2026, puis 2028 dès le 1er janvier 2027, etc.) */}
        {showRolloverCard && (
          <div className="rollover-banner">
            <div style={{ display: 'flex', alignItems: 'flex-start', justifyContent: 'space-between', gap: 8 }}>
              <div>
                <div style={{ fontSize: 13, fontWeight: 800, color: 'var(--ink-primary)' }}>
                  Préparer les plannings SharePoint {nextYear}
                </div>
                <div style={{ fontSize: 11.5, color: 'var(--ink-secondary)', marginTop: 2 }}>
                  Bascule automatique chaque 1er janvier · Paire active : <strong>{currentYear} &amp; {nextYear}</strong> ({missingNextYearDispositifs.length} dispositif{missingNextYearDispositifs.length > 1 ? 's' : ''} à lier pour {nextYear}).
                </div>
              </div>
              {onDismissRolloverYear && (
                <button
                  type="button"
                  className="btn btn-sm btn-glass pressable"
                  style={{ flexShrink: 0 }}
                  onClick={() => onDismissRolloverYear(nextYear)}
                >
                  Plus tard
                </button>
              )}
            </div>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
              {missingNextYearDispositifs.map((d) => (
                <button
                  key={d.id}
                  type="button"
                  className="btn btn-sm btn-primary pressable"
                  onClick={() => {
                    setBaseYear(currentYear);
                    openAddForSlot(d.id, nextYear);
                  }}
                >
                  <Plus size={12} />
                  {d.shortLabel} {nextYear}
                </button>
              ))}
            </div>
          </div>
        )}

        {/* Passerelle Power Automate universelle (1 seul flux -> tous vos SharePoint 2026/2027/2028+) */}
        <div
          className="sp-source-card"
          style={{
            borderColor: powerAutomateGatewayUrl.trim()
              ? 'rgba(16, 185, 129, 0.42)'
              : 'var(--glass-border-subtle)',
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8, flexWrap: 'wrap' }}>
            <div style={{ fontSize: 12.5, fontWeight: 800, color: 'var(--ink-primary)' }}>
              Passerelle Power Automate universelle
            </div>
            <span className={`status-badge ${powerAutomateGatewayUrl.trim() ? 'ok' : 'warn'}`}>
              {powerAutomateGatewayUrl.trim() ? 'Auto-connexion active' : 'À configurer'}
            </span>
          </div>
          <div style={{ fontSize: 11.5, color: 'var(--ink-secondary)', lineHeight: 1.4 }}>
            Collez l’URL HTTPS du flux unique <strong>Sync Planning MAS Mobile</strong> : dès que vous ajoutez un lien SharePoint (2026, 2027, 2028…), l’app se connecte, lit le fichier et le publie en live sur Firestore pour tous les téléphones.
            {cloudAdminEmail ? ' Synchronisée automatiquement entre vos 2 apps.' : ''}
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            <input
              type="url"
              className="glass-input field-input"
              style={{ flex: '1 1 220px', fontSize: 12 }}
              placeholder="https://... (URL HTTP du flux Power Automate universel)"
              value={gatewayDraft}
              onChange={(e) => setGatewayDraft(e.target.value)}
            />
            <button
              type="button"
              className="btn btn-sm btn-primary pressable"
              onClick={() => onSavePowerAutomateGatewayUrl?.(gatewayDraft.trim())}
            >
              Enregistrer
            </button>
          </div>
        </div>

        {/* Sélecteur de paire d'années (année en cours + année suivante) */}
        <div className="sp-pair-bar">
          <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
            <button
              type="button"
              className="icon-btn pressable"
              style={{ width: 30, height: 30 }}
              onClick={() => setBaseYear((y) => Math.max(2020, y - 1))}
              aria-label="Années précédentes"
            >
              <ChevronLeft size={15} />
            </button>
            <span className="tabular-nums" style={{ fontSize: 12.5, fontWeight: 800 }}>
              Années {baseYear} &amp; {baseYear + 1}
            </span>
            <button
              type="button"
              className="icon-btn pressable"
              style={{ width: 30, height: 30 }}
              onClick={() => setBaseYear((y) => Math.min(2049, y + 1))}
              aria-label="Années suivantes"
            >
              <ChevronRight size={15} />
            </button>
          </div>
          <label style={{ display: 'flex', alignItems: 'center', gap: 7, fontSize: 12, fontWeight: 700, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={liveSyncEnabled}
              onChange={(e) => onToggleLiveSync(e.target.checked)}
            />
            <span>Auto-sync 60 s</span>
          </label>
        </div>

        {/* Filtres par dispositif */}
        <div className="sp-disp-filter-row" role="tablist" aria-label="Filtrer par dispositif">
          <button
            type="button"
            role="tab"
            aria-selected={dispFilter === 'ALL'}
            className={`chip pressable ${dispFilter === 'ALL' ? 'selected' : ''}`}
            onClick={() => setDispFilter('ALL')}
          >
            Tous (6)
          </button>
          {DISPOSITIFS.map((d) => (
            <button
              key={d.id}
              type="button"
              role="tab"
              aria-selected={dispFilter === d.id}
              className={`chip pressable ${dispFilter === d.id ? 'selected' : ''}`}
              onClick={() => setDispFilter(d.id)}
            >
              {d.shortLabel}
            </button>
          ))}
        </div>

        {/* Formulaire Ajout / Modification d'un lien SharePoint */}
        {showAddForm && (
          <form
            ref={formRef}
            onSubmit={handleFormSubmit}
            className="sp-source-card form-grid"
            style={{ borderColor: 'var(--accent)' }}
          >
            <div style={{ fontSize: 13, fontWeight: 800, color: 'var(--ink-primary)' }}>
              {editingSourceId ? 'Modifier le planning SharePoint' : 'Lier un planning SharePoint'}
            </div>
            <div className="form-row-2" style={{ gridTemplateColumns: '1fr 110px' }}>
              <label className="field-label">
                Dispositif
                <select
                  className="glass-input field-input"
                  value={formDispositif}
                  onChange={(e) => {
                    const nextDisp = e.target.value as DispositifId;
                    setFormDispositif(nextDisp);
                    if (!editingSourceId) {
                      setFormLabel(`PLANNING ${getDispositifOption(nextDisp).label.toUpperCase()} ${formYear}`);
                    }
                  }}
                >
                  {DISPOSITIFS.map((d) => (
                    <option key={d.id} value={d.id}>
                      {d.label}
                    </option>
                  ))}
                </select>
              </label>
              <label className="field-label">
                Année
                <input
                  type="number"
                  min={2020}
                  max={2050}
                  className="glass-input field-input tabular-nums"
                  value={formYear}
                  onChange={(e) => {
                    const y = e.target.value;
                    setFormYear(y);
                    if (!editingSourceId && /^\d{4}$/.test(y)) {
                      setFormLabel(`PLANNING ${getDispositifOption(formDispositif).label.toUpperCase()} ${y}`);
                    }
                  }}
                  required
                />
              </label>
            </div>
            <label className="field-label">
              Libellé
              <input
                type="text"
                className="glass-input field-input"
                placeholder="Ex: PLANNING AS NUIT 2027"
                value={formLabel}
                onChange={(e) => setFormLabel(e.target.value)}
              />
            </label>
            <label className="field-label">
              Lien SharePoint Excel (.xlsx / doc2.aspx)
              <input
                type="url"
                className="glass-input field-input"
                placeholder="https://fsjdparis.sharepoint.com/:x:/r/sites/..."
                value={formUrl}
                onChange={(e) => {
                  setFormUrl(e.target.value);
                  if (urlError) setUrlError('');
                }}
                required
              />
            </label>
            <label className="field-label">
              URL directe Power Automate / .xlsx (optionnel, sans Client ID Azure)
              <input
                type="url"
                className="glass-input field-input"
                placeholder="https://prod-xx.westeurope.logic.azure.com/..."
                value={formDirectUrl}
                onChange={(e) => setFormDirectUrl(e.target.value)}
              />
            </label>
            {formAutoSyncPreview === 'gateway' && (
              <div style={{ fontSize: 12, fontWeight: 700, color: '#047857' }}>
                ✓ Connexion Power Automate &amp; publication Firestore automatiques dès l’enregistrement !
              </div>
            )}
            {formAutoSyncPreview === 'missing_guid' && (
              <div style={{ fontSize: 11.5, fontWeight: 600, color: '#92400e' }}>
                Astuce : ce lien court ne contient pas d’identifiant `sourcedoc` ni `.xlsx`. Ouvrez le fichier dans SharePoint/Teams et copiez l’URL complète `doc2.aspx?sourcedoc=...` (ou renseignez une URL directe Power Automate ci-dessous).
              </div>
            )}
            {urlError && (
              <div style={{ fontSize: 12, fontWeight: 700, color: 'var(--status-absence)' }}>{urlError}</div>
            )}
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              <button type="submit" className="btn btn-sm btn-primary pressable">
                {editingSourceId
                  ? 'Enregistrer & synchroniser'
                  : formAutoSyncPreview === 'gateway' || formAutoSyncPreview === 'explicit'
                  ? 'Enregistrer, sync & publier'
                  : 'Enregistrer & activer'}
              </button>
              <button
                type="button"
                className="btn btn-sm btn-glass pressable"
                onClick={() => {
                  setShowAddForm(false);
                  setEditingSourceId(null);
                  setUrlError('');
                }}
              >
                Annuler
              </button>
            </div>
          </form>
        )}

        {/* Groupes par Dispositif (2 créneaux annuels + éventuelles années supplémentaires) */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
          {visibleDispositifs.map((disp) => {
            const dispSources = sources.filter((s) => s.dispositif === disp.id);
            const dispCloud = cloudCatalog.filter((c) => c.dispositif === disp.id);
            const yearsSet = new Set<number>(pairYears);
            dispSources.forEach((s) => yearsSet.add(s.year));
            dispCloud.forEach((c) => yearsSet.add(c.year));
            const sortedYears = Array.from(yearsSet).sort((a, b) => a - b);

            return (
              <div key={disp.id} className="sp-disp-group">
                <div className="sp-disp-group-head">
                  <div>
                    <div className="sp-disp-group-title">{disp.label}</div>
                    <div className="sp-disp-group-sub">{disp.description}</div>
                  </div>
                  <span className="section-count tabular-nums">
                    {dispSources.length} lien{dispSources.length > 1 ? 's' : ''} · {dispCloud.length} Cloud
                  </span>
                </div>

                <div className="sp-slot-grid">
                  {sortedYears.map((yr) => {
                    const src = dispSources.find((s) => s.year === yr);
                    const cloudItem = dispCloud.find((c) => c.year === yr);
                    const isActiveSlot = selectedDispositif === disp.id && selectedYear === yr;
                    const expectedKey = buildPlanningKey(disp.id, yr);

                    if (!src) {
                      return (
                        <div
                          key={`${disp.id}-${yr}`}
                          className={`sp-slot-empty ${isActiveSlot ? 'active' : ''}`}
                        >
                          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 6 }}>
                            <span className="tabular-nums" style={{ fontSize: 13.5, fontWeight: 800 }}>
                              {disp.shortLabel} · {yr}
                            </span>
                            {cloudItem ? (
                              <span className="status-badge ok" style={{ fontSize: 10 }}>
                                Cloud ({cloudItem.proCount} pros)
                              </span>
                            ) : (
                              <span style={{ fontSize: 11, fontWeight: 600, color: 'var(--ink-muted)' }}>
                                Vide
                              </span>
                            )}
                          </div>
                          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                            <button
                              type="button"
                              className="btn btn-sm btn-primary pressable"
                              onClick={() => openAddForSlot(disp.id, yr)}
                            >
                              <Plus size={13} />
                              Lier SharePoint
                            </button>
                            {cloudItem && (
                              <button
                                type="button"
                                className="btn btn-sm btn-glass pressable"
                                onClick={() => onSelectSlot(disp.id, yr)}
                              >
                                Ouvrir Cloud
                              </button>
                            )}
                            {cloudItem && cloudAdminEmail && onDeleteCloudPlanning && !cloudItem.isLegacyActive && (
                              <button
                                type="button"
                                className="btn btn-sm btn-danger pressable"
                                onClick={() => onDeleteCloudPlanning(cloudItem.planningKey || expectedKey)}
                                aria-label={`Supprimer ${disp.label} ${yr} du Cloud`}
                              >
                                <Trash2 size={12} />
                              </button>
                            )}
                          </div>
                        </div>
                      );
                    }

                    const isActiveSource = src.id === activeSourceId || isActiveSlot;
                    return (
                      <div key={src.id} className={`sp-source-card ${isActiveSource ? 'active' : ''}`}>
                        <div className="sp-source-top">
                          <div style={{ minWidth: 0 }}>
                            <div className="sp-source-title">
                              {src.label}{' '}
                              <span className="tabular-nums" style={{ opacity: 0.72 }}>
                                ({src.year})
                              </span>
                            </div>
                            <div className="sp-source-url">{src.url}</div>
                          </div>
                          <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end', gap: 4, flexShrink: 0 }}>
                            {isActiveSource && (
                              <span className="status-badge ok">
                                <CheckCircle2 size={11} />
                                Actif
                              </span>
                            )}
                            {cloudItem && (
                              <span className="status-badge ok" style={{ fontSize: 10 }}>
                                Cloud · {cloudItem.proCount}p
                              </span>
                            )}
                          </div>
                        </div>

                        {src.lastSyncedAt && (
                          <div style={{ fontSize: 11, fontWeight: 600, color: 'var(--ink-secondary)' }}>
                            Synchro : {new Date(src.lastSyncedAt).toLocaleString('fr-FR')}
                          </div>
                        )}
                        {src.directSyncUrl ? (
                          <div style={{ fontSize: 11, fontWeight: 700, color: 'var(--status-rest)' }}>
                            Flux direct Power Automate / .xlsx prêt
                          </div>
                        ) : resolveEffectiveDirectSyncUrl(src, powerAutomateGatewayUrl) ? (
                          <div style={{ fontSize: 11, fontWeight: 700, color: '#047857' }}>
                            Auto Power Automate prêt (passerelle universelle)
                          </div>
                        ) : null}

                        <div className="sp-source-actions">
                          {!isActiveSource && (
                            <button
                              type="button"
                              className="btn btn-sm btn-glass pressable"
                              onClick={() => onSelectSource(src.id)}
                            >
                              Afficher
                            </button>
                          )}
                          <button
                            type="button"
                            className="btn btn-sm btn-primary pressable"
                            onClick={() => onSyncSource(src)}
                            disabled={isSyncing}
                          >
                            <RefreshCw size={12} className={isSyncing ? 'spinning' : ''} />
                            Sync
                          </button>
                          <button
                            type="button"
                            className="btn btn-sm btn-glass pressable"
                            onClick={() => openEditSource(src)}
                            title="Modifier le lien SharePoint ou l’URL directe Power Automate"
                          >
                            <Pencil size={12} />
                            Modifier
                          </button>
                          <a
                            href={src.url}
                            target="_blank"
                            rel="noreferrer"
                            className="btn btn-sm btn-glass pressable"
                            style={{ textDecoration: 'none' }}
                          >
                            <ExternalLink size={12} />
                            Ouvrir
                          </a>
                          {!src.isDefault && (
                            <button
                              type="button"
                              className="btn btn-sm btn-danger pressable"
                              onClick={() => onDeleteSource(src.id)}
                              aria-label={`Supprimer ${src.label}`}
                            >
                              <Trash2 size={12} />
                            </button>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            );
          })}
        </div>
      </section>

      {/* 2. Connexion Microsoft 365 (Graph API) */}
      <section className="glass-card section-card">
        <div className="section-header">
          <h2 className="section-title">
            <KeyRound size={16} />
            Connexion Microsoft 365 (Directe)
          </h2>
          <span className={`status-badge ${msalAccountName ? 'ok' : 'warn'}`}>
            {msalAccountName ? 'Connecté' : 'Non connecté'}
          </span>
        </div>

        <p style={{ margin: 0, fontSize: 12.5, color: 'var(--ink-secondary)', lineHeight: 1.45 }}>
          Pour votre sécurité (et la double authentification Microsoft), la connexion se fait sur la page officielle{' '}
          <strong>login.microsoftonline.com</strong>. Votre mot de passe n’est jamais saisi ni stocké dans cette application.
        </p>

        {msalAccountName && (
          <div style={{ fontSize: 12.5, fontWeight: 700, color: 'var(--ink-secondary)' }}>
            Compte : {msalAccountName}
          </div>
        )}

        <div className="form-grid">
          <label className="field-label">
            Email professionnel Microsoft 365 (stocké uniquement sur cet appareil)
            <input
              type="email"
              className="glass-input field-input"
              placeholder="prenom.nom@organisation.fr"
              value={loginHintDraft}
              onChange={(e) => setLoginHintDraft(e.target.value)}
            />
          </label>
          <label className="field-label">
            Client ID (Application Entra ID / Azure AD)
            <input
              type="text"
              className="glass-input field-input"
              placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
              value={clientIdDraft}
              onChange={(e) => setClientIdDraft(e.target.value)}
            />
          </label>
          <label className="field-label">
            Tenant ID (ou « organizations »)
            <input
              type="text"
              className="glass-input field-input"
              placeholder="organizations"
              value={tenantIdDraft}
              onChange={(e) => setTenantIdDraft(e.target.value)}
            />
          </label>
          <label
            style={{
              display: 'flex',
              alignItems: 'center',
              gap: 8,
              fontSize: 12,
              fontWeight: 600,
              color: 'var(--ink-secondary)',
              cursor: 'pointer',
            }}
          >
            <input
              type="checkbox"
              checked={includeSitesDraft}
              onChange={(e) => setIncludeSitesDraft(e.target.checked)}
            />
            Activer la permission Sites.Read.All (fallback lien doc2.aspx)
          </label>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
            <button
              type="button"
              className="btn btn-sm btn-glass pressable"
              onClick={() =>
                onSaveAzureConfig({
                  clientId: clientIdDraft.trim(),
                  tenantId: tenantIdDraft.trim() || 'organizations',
                  loginHint: loginHintDraft.trim(),
                  includeSitesScope: includeSitesDraft,
                })
              }
            >
              Enregistrer les réglages
            </button>
            {!msalAccountName ? (
              <button
                type="button"
                className="btn btn-sm btn-primary pressable"
                onClick={() => {
                  const nextConfig: AzureAuthConfig = {
                    clientId: clientIdDraft.trim(),
                    tenantId: tenantIdDraft.trim() || 'organizations',
                    loginHint: loginHintDraft.trim(),
                    includeSitesScope: includeSitesDraft,
                  };
                  onSaveAzureConfig(nextConfig);
                  void onSignIn(nextConfig);
                }}
              >
                Se connecter Microsoft 365
              </button>
            ) : (
              <button type="button" className="btn btn-sm btn-danger pressable" onClick={onSignOut}>
                Se déconnecter
              </button>
            )}
          </div>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
            <a
              href="https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade"
              target="_blank"
              rel="noreferrer"
              className="btn btn-sm btn-glass pressable"
              style={{ textDecoration: 'none' }}
            >
              <ExternalLink size={13} />
              Ouvrir Entra ID (Azure)
            </a>
            <button type="button" className="btn btn-sm btn-glass pressable" onClick={handleCopyDsiRequest}>
              <Copy size={13} />
              {copiedDsiMessage ? 'Demande copiée !' : 'Copier la demande DSI'}
            </button>
          </div>
        </div>

        <button
          type="button"
          className="pressable"
          style={{
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            fontSize: 12.5,
            fontWeight: 700,
            color: 'var(--accent-strong)',
            paddingTop: 4,
          }}
          onClick={() => setShowDsiGuide((v) => !v)}
        >
          <span>Guide Entra ID / DSI (lecture directe SharePoint)</span>
          {showDsiGuide ? <ChevronUp size={16} /> : <ChevronDown size={16} />}
        </button>

        {showDsiGuide && (
          <div className="disclosure-body">
            <div>
              <strong>1.</strong> Sur portal.azure.com → <em>Inscriptions d’applications</em>, créer une app de type{' '}
              <em>Single-page application (SPA)</em> (sur mobile/PWA la connexion utilise automatiquement la redirection).
            </div>
            <div>
              <strong>2.</strong> Ajouter l’URI de redirection exacte :
              <div style={{ display: 'flex', alignItems: 'center', gap: 6, marginTop: 4, flexWrap: 'wrap' }}>
                <span className="code-chip">{redirectUri}</span>
                <button type="button" className="btn btn-sm btn-glass pressable" onClick={handleCopyRedirect}>
                  <Copy size={12} />
                  {copiedRedirect ? 'Copié' : 'Copier'}
                </button>
              </div>
            </div>
            <div>
              <strong>3.</strong> Autorisations API Microsoft Graph (déléguées) :{' '}
              <span className="code-chip">User.Read</span> <span className="code-chip">Files.Read.All</span>{' '}
              (optionnel : <span className="code-chip">Sites.Read.All</span>).
            </div>
            <div>
              <strong>4.</strong> Copier l’ID d’application (client) ci-dessus puis cliquer sur{' '}
              <strong>« Se connecter Microsoft 365 »</strong>.
            </div>
          </div>
        )}
      </section>

      {/* 3. Import Excel ciblé par dispositif et année */}
      <section className="glass-card section-card">
        <div className="section-header">
          <h2 className="section-title">
            <FileSpreadsheet size={16} />
            Import Excel (.xlsx) ciblé
          </h2>
          <span className="section-count">{dataset.professionals.length} pros affichés</span>
        </div>
        <p style={{ margin: 0, fontSize: 12.5, color: 'var(--ink-secondary)', lineHeight: 1.45 }}>
          Choisissez le dispositif et l’année cibles avant d’importer un fichier Excel (détection auto depuis le nom du fichier si reconnu, ex. <em>PLANNING IDE NUIT 2028.xlsx</em>).
        </p>

        <div className="form-row-2" style={{ gridTemplateColumns: '1fr 110px' }}>
          <label className="field-label">
            Dispositif cible
            <select
              className="glass-input field-input"
              value={importDispositif}
              onChange={(e) => setImportDispositif(e.target.value as DispositifId)}
            >
              {DISPOSITIFS.map((d) => (
                <option key={d.id} value={d.id}>
                  {d.label}
                </option>
              ))}
            </select>
          </label>
          <label className="field-label">
            Année cible
            <input
              type="number"
              min={2020}
              max={2050}
              className="glass-input field-input tabular-nums"
              value={importYear}
              onChange={(e) => setImportYear(Number(e.target.value) || selectedYear)}
            />
          </label>
        </div>

        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          style={{ display: 'none' }}
          onChange={async (e) => {
            const file = e.target.files?.[0];
            if (file) {
              const detectedDisp = inferDispositifFromText(file.name) ?? importDispositif;
              const ym = file.name.match(/\b(20\d{2})\b/);
              const detectedYear = ym ? Number(ym[1]) : importYear;
              setImportDispositif(detectedDisp);
              setImportYear(detectedYear);
              await onImportExcelFile(file, {
                dispositif: detectedDisp,
                year: detectedYear,
              });
            }
            e.target.value = '';
          }}
        />

        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
          <button
            type="button"
            className="btn btn-primary pressable"
            onClick={() => fileInputRef.current?.click()}
          >
            <Upload size={16} />
            Importer un Excel (.xlsx)
          </button>
          <button type="button" className="btn btn-glass pressable" onClick={onDownloadSampleExcel}>
            <Download size={16} />
            Modèle (.xlsx)
          </button>
          <button type="button" className="btn btn-glass pressable" onClick={onResetDemo}>
            <RotateCcw size={15} />
            Mode Démo
          </button>
        </div>
      </section>

      {/* 4. Règles horaires, pauses & Mapping */}
      <section className="glass-card section-card">
        <button
          type="button"
          className="section-header pressable"
          style={{ width: '100%' }}
          onClick={() => setShowRules((v) => !v)}
        >
          <h2 className="section-title">Horaires, pauses &amp; mapping Excel</h2>
          {showRules ? <ChevronUp size={18} /> : <ChevronDown size={18} />}
        </button>

        {showRules && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
            <div style={{ fontSize: 12, color: 'var(--ink-secondary)' }}>
              Ajustez les pauses par défaut associées à chaque amplitude horaire (jour &amp; nuit) :
            </div>
            <div className="rules-table">
              <div
                style={{
                  display: 'grid',
                  gridTemplateColumns: '1fr 78px 78px 58px',
                  gap: 6,
                  padding: '0 10px',
                  fontSize: 10.5,
                  fontWeight: 800,
                  color: 'var(--ink-muted)',
                }}
              >
                <span>Amplitude</span>
                <span style={{ textAlign: 'center' }}>Pause déb.</span>
                <span style={{ textAlign: 'center' }}>Pause fin</span>
                <span style={{ textAlign: 'center' }}>Net (h)</span>
              </div>
              {workRules.map((rule) => (
                <div key={rule.code} className="rule-row">
                  <div>
                    <div style={{ fontWeight: 800 }}>{rule.code}</div>
                    <div style={{ fontSize: 10.5, color: 'var(--ink-muted)' }}>{rule.label}</div>
                  </div>
                  <input
                    type="text"
                    className="glass-input rule-input tabular-nums"
                    value={rule.pauseStart}
                    onChange={(e) => handleRuleFieldChange(rule.code, 'pauseStart', e.target.value)}
                    aria-label={`Début de pause ${rule.code}`}
                  />
                  <input
                    type="text"
                    className="glass-input rule-input tabular-nums"
                    value={rule.pauseEnd}
                    onChange={(e) => handleRuleFieldChange(rule.code, 'pauseEnd', e.target.value)}
                    aria-label={`Fin de pause ${rule.code}`}
                  />
                  <input
                    type="text"
                    className="glass-input rule-input tabular-nums"
                    value={String(rule.netHours)}
                    onChange={(e) => handleRuleFieldChange(rule.code, 'netHours', e.target.value)}
                    aria-label={`Heures nettes ${rule.code}`}
                  />
                </div>
              ))}
            </div>

            <div className="form-row-2" style={{ gridTemplateColumns: '1fr 1fr' }}>
              <label className="field-label">
                Ligne en-tête jours (auto si vide)
                <input
                  type="number"
                  min={1}
                  className="glass-input field-input tabular-nums"
                  placeholder="Auto"
                  value={mappingConfig.headerRowOverride ?? ''}
                  onChange={(e) =>
                    onUpdateMapping({
                      ...mappingConfig,
                      headerRowOverride: e.target.value ? Number(e.target.value) : null,
                    })
                  }
                />
              </label>
              <label className="field-label">
                Colonne Nom (auto si vide)
                <input
                  type="number"
                  min={1}
                  className="glass-input field-input tabular-nums"
                  placeholder="Auto"
                  value={mappingConfig.nameColOverride ?? ''}
                  onChange={(e) =>
                    onUpdateMapping({
                      ...mappingConfig,
                      nameColOverride: e.target.value ? Number(e.target.value) : null,
                    })
                  }
                />
              </label>
            </div>

            <div>
              <button type="button" className="btn btn-sm btn-glass pressable" onClick={onResetShiftRules}>
                <RotateCcw size={13} />
                Rétablir les règles MAS par défaut
              </button>
            </div>
          </div>
        )}
      </section>
    </div>
  );
}
