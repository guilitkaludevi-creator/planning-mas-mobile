import { useRef, useState } from 'react';
import {
  BarChart3,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Cloud,
  Copy,
  Download,
  ExternalLink,
  FileSpreadsheet,
  KeyRound,
  Plus,
  RefreshCw,
  RotateCcw,
  Trash2,
  Upload,
} from 'lucide-react';
import type {
  AzureAuthConfig,
  ParserMappingConfig,
  PlanningDataset,
  SharePointSource,
  ShiftRule,
} from '../types/planning';
import { getAppRedirectUri, parseSharePointUrl } from '../services/sharepointClient';

interface SharePointSheetProps {
  sources: SharePointSource[];
  activeSourceId: string;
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
  onToggleLiveSync: (enabled: boolean) => void;
  onToggleEquity: (enabled: boolean) => void;
  onCloudSignIn: () => Promise<void>;
  onCloudSignOut: () => Promise<void>;
  onCloudPublish: () => Promise<void>;
  onOpenAdmin?: () => void;
  onAddSource: (source: Omit<SharePointSource, 'id'>) => void;
  onSelectSource: (sourceId: string) => void;
  onDeleteSource: (sourceId: string) => void;
  onUpdateSourceDirectUrl: (sourceId: string, directSyncUrl: string) => void;
  onSaveAzureConfig: (config: AzureAuthConfig) => void;
  onSignIn: (configOverride?: AzureAuthConfig) => Promise<void>;
  onSignOut: () => Promise<void>;
  onSyncSource: (source: SharePointSource) => Promise<void>;
  onImportExcelFile: (file: File) => Promise<void>;
  onDownloadSampleExcel: () => void;
  onResetDemo: () => void;
  onUpdateShiftRules: (rules: ShiftRule[]) => void;
  onResetShiftRules: () => void;
  onUpdateMapping: (config: ParserMappingConfig) => void;
}

export function SharePointSheet({
  sources,
  activeSourceId,
  dataset,
  azureConfig,
  msalAccountName,
  shiftRules,
  mappingConfig,
  isSyncing,
  liveSyncEnabled,
  equityEnabled,
  cloudStatus,
  cloudAdminEmail,
  onToggleLiveSync,
  onToggleEquity,
  onCloudSignIn,
  onCloudSignOut,
  onCloudPublish,
  onOpenAdmin,
  onAddSource,
  onSelectSource,
  onDeleteSource,
  onUpdateSourceDirectUrl,
  onSaveAzureConfig,
  onSignIn,
  onSignOut,
  onSyncSource,
  onImportExcelFile,
  onDownloadSampleExcel,
  onResetDemo,
  onUpdateShiftRules,
  onResetShiftRules,
  onUpdateMapping,
}: SharePointSheetProps) {
  const [showAddForm, setShowAddForm] = useState(false);
  const [newLabel, setNewLabel] = useState('');
  const [newYear, setNewYear] = useState(String(new Date().getFullYear() + 1));
  const [newUrl, setNewUrl] = useState('');
  const [newDirectUrl, setNewDirectUrl] = useState('');
  const [urlError, setUrlError] = useState('');
  const [editingDirectId, setEditingDirectId] = useState<string | null>(null);
  const [directUrlDraft, setDirectUrlDraft] = useState('');

  const [loginHintDraft, setLoginHintDraft] = useState(azureConfig.loginHint ?? '');
  const [clientIdDraft, setClientIdDraft] = useState(azureConfig.clientId);
  const [tenantIdDraft, setTenantIdDraft] = useState(azureConfig.tenantId);
  const [includeSitesDraft, setIncludeSitesDraft] = useState(Boolean(azureConfig.includeSitesScope));
  const [showDsiGuide, setShowDsiGuide] = useState(false);
  const [showRules, setShowRules] = useState(false);
  const [copiedRedirect, setCopiedRedirect] = useState(false);
  const [copiedDsiMessage, setCopiedDsiMessage] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const redirectUri = getAppRedirectUri();

  const handleAddSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const parsed = parseSharePointUrl(newUrl);
    if (!parsed.isValid) {
      setUrlError(parsed.error || 'URL SharePoint invalide.');
      return;
    }
    const yearNum = Number(newYear);
    if (!Number.isInteger(yearNum) || yearNum < 2020 || yearNum > 2050) {
      setUrlError('Année invalide (ex: 2027).');
      return;
    }
    setUrlError('');
    onAddSource({
      label: newLabel.trim() || `Planning MAS ${yearNum}`,
      year: yearNum,
      url: newUrl.trim(),
      directSyncUrl: newDirectUrl.trim() || undefined,
      sourceType: 'sharepoint',
    });
    setNewLabel('');
    setNewUrl('');
    setNewDirectUrl('');
    setNewYear(String(yearNum + 1));
    setShowAddForm(false);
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
      `Pour connecter notre petite application web mobile de lecture du planning SharePoint MAS${emailLine}, pourriez-vous créer (ou autoriser) une inscription d’application dans Microsoft Entra ID ?`,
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
      {/* 0. Diffusion temps réel Firebase / Firestore (tous les téléphones sans config) */}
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
              ? 'En attente'
              : 'Hors ligne'}
          </span>
        </div>

        <p style={{ margin: 0, fontSize: 12.5, color: 'var(--ink-secondary)', lineHeight: 1.45 }}>
          Grâce à <strong>Firebase Firestore</strong>, les pros n’ont rien à configurer sur leur téléphone :
          dès que vous (cadre/admin) publiez ou synchronisez depuis SharePoint, <strong>tous les téléphones se mettent à jour instantanément</strong>.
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
                disabled={isSyncing}
              >
                <Upload size={14} />
                Publier vers tous les téléphones
              </button>
              {onOpenAdmin && (
                <button
                  type="button"
                  className="btn btn-sm btn-glass pressable"
                  onClick={onOpenAdmin}
                >
                  <BarChart3 size={14} />
                  Bilan Admin (Absences & Vacataires)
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

      {/* 1. Sources SharePoint multi-années */}
      <section className="glass-card section-card">
        <div className="section-header">
          <h2 className="section-title">
            <Cloud size={17} />
            Plannings SharePoint par année
          </h2>
          <button
            type="button"
            className="btn btn-sm btn-primary pressable"
            onClick={() => setShowAddForm((v) => !v)}
          >
            <Plus size={14} />
            Nouvelle année
          </button>
        </div>

        <p style={{ margin: 0, fontSize: 12.5, color: 'var(--ink-secondary)', lineHeight: 1.45 }}>
          Ajoutez un nouveau lien SharePoint dès qu’une nouvelle année commence et basculez entre vos plannings en un tap.
        </p>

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
            checked={liveSyncEnabled}
            onChange={(e) => onToggleLiveSync(e.target.checked)}
          />
          <span>Mise à jour automatique en live (toutes les 60 s & au retour sur l’app)</span>
        </label>

        {showAddForm && (
          <form onSubmit={handleAddSubmit} className="sp-source-card form-grid" style={{ borderColor: 'var(--accent)' }}>
            <div className="form-row-2">
              <label className="field-label">
                Libellé
                <input
                  type="text"
                  className="glass-input field-input"
                  placeholder="Ex: Planning MAS 2027"
                  value={newLabel}
                  onChange={(e) => setNewLabel(e.target.value)}
                />
              </label>
              <label className="field-label">
                Année
                <input
                  type="number"
                  min={2020}
                  max={2050}
                  className="glass-input field-input tabular-nums"
                  value={newYear}
                  onChange={(e) => setNewYear(e.target.value)}
                  required
                />
              </label>
            </div>
            <label className="field-label">
              Lien SharePoint Excel (.xlsx / doc2.aspx)
              <input
                type="url"
                className="glass-input field-input"
                placeholder="https://fsjdparis.sharepoint.com/:x:/r/sites/..."
                value={newUrl}
                onChange={(e) => {
                  setNewUrl(e.target.value);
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
                value={newDirectUrl}
                onChange={(e) => setNewDirectUrl(e.target.value)}
              />
            </label>
            {urlError && (
              <div style={{ fontSize: 12, fontWeight: 700, color: 'var(--status-absence)' }}>{urlError}</div>
            )}
            <div style={{ display: 'flex', gap: 8 }}>
              <button type="submit" className="btn btn-sm btn-primary pressable">
                Enregistrer & activer
              </button>
              <button
                type="button"
                className="btn btn-sm btn-glass pressable"
                onClick={() => setShowAddForm(false)}
              >
                Annuler
              </button>
            </div>
          </form>
        )}

        <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
          {sources.map((src) => {
            const isActive = src.id === activeSourceId;
            return (
              <div key={src.id} className={`sp-source-card ${isActive ? 'active' : ''}`}>
                <div className="sp-source-top">
                  <div style={{ minWidth: 0 }}>
                    <div className="sp-source-title">
                      {src.label} <span className="tabular-nums" style={{ opacity: 0.75 }}>({src.year})</span>
                    </div>
                    <div className="sp-source-url">{src.url}</div>
                  </div>
                  {isActive && (
                    <span className="status-badge ok" style={{ flexShrink: 0 }}>
                      <CheckCircle2 size={12} />
                      Actif
                    </span>
                  )}
                </div>

                {src.lastSyncedAt && (
                  <div style={{ fontSize: 11, fontWeight: 600, color: 'var(--ink-secondary)' }}>
                    Dernière synchro : {new Date(src.lastSyncedAt).toLocaleString('fr-FR')}
                  </div>
                )}

                {src.directSyncUrl && (
                  <div style={{ fontSize: 11, fontWeight: 700, color: 'var(--status-rest)' }}>
                    Synchro directe Power Automate / .xlsx configurée
                  </div>
                )}

                {editingDirectId === src.id ? (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                    <input
                      type="url"
                      className="glass-input field-input"
                      placeholder="https://... (URL HTTPS Power Automate renvoyant le .xlsx)"
                      value={directUrlDraft}
                      onChange={(e) => setDirectUrlDraft(e.target.value)}
                    />
                    <div style={{ display: 'flex', gap: 6 }}>
                      <button
                        type="button"
                        className="btn btn-sm btn-primary pressable"
                        onClick={() => {
                          onUpdateSourceDirectUrl(src.id, directUrlDraft);
                          setEditingDirectId(null);
                        }}
                      >
                        Enregistrer
                      </button>
                      <button
                        type="button"
                        className="btn btn-sm btn-glass pressable"
                        onClick={() => setEditingDirectId(null)}
                      >
                        Annuler
                      </button>
                    </div>
                  </div>
                ) : null}

                <div className="sp-source-actions">
                  {!isActive && (
                    <button
                      type="button"
                      className="btn btn-sm btn-glass pressable"
                      onClick={() => onSelectSource(src.id)}
                    >
                      Activer
                    </button>
                  )}
                  <button
                    type="button"
                    className="btn btn-sm btn-primary pressable"
                    onClick={() => onSyncSource(src)}
                    disabled={isSyncing}
                  >
                    <RefreshCw size={13} className={isSyncing ? 'spinning' : ''} />
                    Synchroniser
                  </button>
                  <button
                    type="button"
                    className="btn btn-sm btn-glass pressable"
                    onClick={() => {
                      setEditingDirectId(editingDirectId === src.id ? null : src.id);
                      setDirectUrlDraft(src.directSyncUrl ?? '');
                    }}
                  >
                    Lien direct
                  </button>
                  <a
                    href={src.url}
                    target="_blank"
                    rel="noreferrer"
                    className="btn btn-sm btn-glass pressable"
                    style={{ textDecoration: 'none' }}
                  >
                    <ExternalLink size={13} />
                    Ouvrir
                  </a>
                  {!src.isDefault && (
                    <button
                      type="button"
                      className="btn btn-sm btn-danger pressable"
                      onClick={() => onDeleteSource(src.id)}
                      aria-label={`Supprimer ${src.label}`}
                    >
                      <Trash2 size={13} />
                    </button>
                  )}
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

      {/* 3. Import Excel de secours & Données */}
      <section className="glass-card section-card">
        <div className="section-header">
          <h2 className="section-title">
            <FileSpreadsheet size={16} />
            Import Excel de secours & Modèle
          </h2>
          <span className="section-count">{dataset.professionals.length} pros chargés</span>
        </div>
        <p style={{ margin: 0, fontSize: 12.5, color: 'var(--ink-secondary)', lineHeight: 1.45 }}>
          Vous pouvez aussi exporter le fichier Excel depuis SharePoint et l’importer ici (fonctionne hors connexion après import).
        </p>

        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          style={{ display: 'none' }}
          onChange={async (e) => {
            const file = e.target.files?.[0];
            if (file) {
              await onImportExcelFile(file);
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
          <h2 className="section-title">Horaires, pauses & mapping Excel</h2>
          {showRules ? <ChevronUp size={18} /> : <ChevronDown size={18} />}
        </button>

        {showRules && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
            <div style={{ fontSize: 12, color: 'var(--ink-secondary)' }}>
              Ajustez les pauses par défaut associées à chaque amplitude horaire :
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
