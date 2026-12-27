import { Moon, RefreshCw, Settings, Sun } from 'lucide-react';
import type { PlanningDataset, SharePointSource } from '../types/planning';
import type { ThemeMode } from '../services/storage';

interface TopBarProps {
  dataset: PlanningDataset;
  activeSource: SharePointSource | undefined;
  theme: ThemeMode;
  isSyncing: boolean;
  onToggleTheme: () => void;
  onQuickSync: () => void;
  onOpenSharePoint: () => void;
}

export function TopBar({
  dataset,
  activeSource,
  theme,
  isSyncing,
  onToggleTheme,
  onQuickSync,
  onOpenSharePoint,
}: TopBarProps) {
  const originLabel =
    dataset.origin === 'sharepoint'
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
            title="Configurer la source SharePoint"
          >
            <span className={`source-dot ${dataset.origin}`} aria-hidden="true" />
            <span>{originLabel}</span>
          </button>
        </div>
      </div>

      <div className="topbar-actions">
        <button
          type="button"
          className={`icon-btn pressable pressable-hover ${isSyncing ? 'spinning' : ''}`}
          onClick={onQuickSync}
          aria-label="Synchroniser depuis SharePoint"
          title="Synchroniser depuis SharePoint"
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
