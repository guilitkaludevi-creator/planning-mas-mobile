import { BarChart3, Moon, RefreshCw, Settings, Sun } from 'lucide-react';
import type { PlanningDataset, SharePointSource } from '../types/planning';
import type { ThemeMode } from '../services/storage';

interface TopBarProps {
  dataset: PlanningDataset;
  activeSource: SharePointSource | undefined;
  theme: ThemeMode;
  isSyncing: boolean;
  liveSyncActive: boolean;
  isAdmin?: boolean;
  isAdminTabActive?: boolean;
  onToggleTheme: () => void;
  onQuickSync: () => void;
  onOpenSharePoint: () => void;
  onOpenAdmin?: () => void;
}

export function TopBar({
  dataset,
  activeSource,
  theme,
  isSyncing,
  liveSyncActive,
  isAdmin = false,
  isAdminTabActive = false,
  onToggleTheme,
  onQuickSync,
  onOpenSharePoint,
  onOpenAdmin,
}: TopBarProps) {
  const syncedTime = dataset.origin === 'cloud'
    ? new Date(dataset.updatedAt).toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' })
    : activeSource?.lastSyncedAt
    ? new Date(activeSource.lastSyncedAt).toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' })
    : null;

  const isLive = dataset.origin === 'cloud' || (dataset.origin === 'sharepoint' && liveSyncActive);

  const originLabel =
    dataset.origin === 'cloud'
      ? syncedTime
        ? `Cloud Live · MAJ ${syncedTime}`
        : `Cloud Live · ${dataset.year}`
      : dataset.origin === 'sharepoint' && liveSyncActive
      ? syncedTime
        ? `Live · MAJ ${syncedTime}`
        : `Live · ${dataset.year}`
      : dataset.origin === 'sharepoint'
      ? `SharePoint · ${dataset.year}`
      : dataset.origin === 'excel'
      ? `Excel · ${dataset.year}`
      : `Démo ${dataset.year} · ${activeSource?.year ?? dataset.year} prêt`;

  return (
    <header className="topbar glass-panel">
      <div className="topbar-brand">
        <div className="topbar-logo" aria-hidden="true">
          MAS
        </div>
        <div className="topbar-title-group">
          <h1 className="topbar-title">Planning MAS</h1>
          <button
            type="button"
            className="source-pill-btn pressable"
            onClick={onOpenSharePoint}
            title="Configurer la source SharePoint & Cloud Live"
          >
            {isLive ? (
              <span className="live-dot" aria-hidden="true" />
            ) : (
              <span className={`source-dot ${dataset.origin}`} aria-hidden="true" />
            )}
            <span className="tabular-nums">{originLabel}</span>
          </button>
        </div>
      </div>

      <div className="topbar-actions">
        {isAdmin && onOpenAdmin && (
          <button
            type="button"
            className={`icon-btn pressable pressable-hover ${isAdminTabActive ? 'active' : ''}`}
            onClick={onOpenAdmin}
            aria-label="Tableau de bord Admin"
            title="Bilan Admin (Absences & Vacataires)"
          >
            <BarChart3 size={17} />
          </button>
        )}
        <button
          type="button"
          className={`icon-btn pressable pressable-hover ${isSyncing ? 'spinning' : ''}`}
          onClick={onQuickSync}
          aria-label="Synchroniser depuis SharePoint"
          title="Synchroniser maintenant"
        >
          <RefreshCw size={17} />
        </button>
        <button
          type="button"
          className="icon-btn pressable pressable-hover"
          onClick={onToggleTheme}
          aria-label={theme === 'dark' ? 'Passer en mode clair' : 'Passer en mode nuit translucide'}
          title={theme === 'dark' ? 'Mode clair' : 'Mode nuit'}
        >
          {theme === 'dark' ? <Sun size={17} /> : <Moon size={17} />}
        </button>
        <button
          type="button"
          className="icon-btn pressable pressable-hover"
          onClick={onOpenSharePoint}
          aria-label="Paramètres et SharePoint"
          title="SharePoint & Réglages"
        >
          <Settings size={17} />
        </button>
      </div>
    </header>
  );
}
