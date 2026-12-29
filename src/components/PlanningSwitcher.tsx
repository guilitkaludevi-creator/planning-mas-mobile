import { useMemo } from 'react';
import { CalendarDays, Layers } from 'lucide-react';
import {
  DISPOSITIFS,
  buildPlanningKey,
  getCurrentYearPair,
  getDispositifOption,
} from '../data/defaultConfig';
import type { CloudPlanningSummary, DispositifId, SharePointSource } from '../types/planning';

interface PlanningSwitcherProps {
  selectedDispositif: DispositifId;
  selectedYear: number;
  sources: SharePointSource[];
  cloudCatalog: CloudPlanningSummary[];
  cachedKeys: string[];
  onChangeSelection: (dispositif: DispositifId, year: number) => void;
  compact?: boolean;
}

export function PlanningSwitcher({
  selectedDispositif,
  selectedYear,
  sources,
  cloudCatalog,
  cachedKeys,
  onChangeSelection,
  compact = false,
}: PlanningSwitcherProps) {
  const cachedSet = useMemo(() => new Set(cachedKeys), [cachedKeys]);

  // Inclure les 6 dispositifs officiels + d'éventuels dispositifs personnalisés présents dans les sources/cloud
  const allDispositifs = useMemo(() => {
    const known = new Set(DISPOSITIFS.map((d) => d.id));
    const extras: typeof DISPOSITIFS = [];
    for (const s of sources) {
      if (s.dispositif && !known.has(s.dispositif)) {
        known.add(s.dispositif);
        extras.push(getDispositifOption(s.dispositif));
      }
    }
    for (const c of cloudCatalog) {
      if (c.dispositif && !known.has(c.dispositif)) {
        known.add(c.dispositif);
        extras.push(getDispositifOption(c.dispositif));
      }
    }
    return [...DISPOSITIFS, ...extras];
  }, [sources, cloudCatalog]);

  const hasDataForDispositif = (dispId: DispositifId) => {
    const inCloud = cloudCatalog.some((c) => c.dispositif === dispId);
    const inSources = sources.some((s) => s.dispositif === dispId);
    const inCache = cachedKeys.some((k) => k.startsWith(`${buildPlanningKey(dispId, 0).replace(/_0$/, '')}_`));
    return { inCloud, inSources, inCache };
  };

  // Années disponibles pour le dispositif courant (paire dynamique : 2026/2027 en 2026, puis 2027/2028 dès le 1er janvier 2027, etc.)
  const yearsForDispositif = useMemo(() => {
    const [currentYear, nextYear] = getCurrentYearPair();
    const set = new Set<number>([currentYear, nextYear, selectedYear]);
    for (const s of sources) {
      if (s.dispositif === selectedDispositif) set.add(s.year);
    }
    for (const c of cloudCatalog) {
      if (c.dispositif === selectedDispositif) set.add(c.year);
    }
    return Array.from(set).sort((a, b) => a - b);
  }, [selectedDispositif, selectedYear, sources, cloudCatalog]);

  const getYearStatus = (year: number): 'cloud' | 'local' | 'source' | 'empty' => {
    if (cloudCatalog.some((c) => c.dispositif === selectedDispositif && c.year === year)) {
      return 'cloud';
    }
    const key = buildPlanningKey(selectedDispositif, year);
    if (cachedSet.has(key)) return 'local';
    if (sources.some((s) => s.dispositif === selectedDispositif && s.year === year)) {
      return 'source';
    }
    return 'empty';
  };

  const activeStatus = getYearStatus(selectedYear);

  return (
    <section
      className={`planning-switcher glass-panel ${compact ? 'compact' : ''}`}
      aria-label="Choix du dispositif et de l'année"
    >
      <div className="ps-dispositif-row" role="tablist" aria-label="Dispositif">
        {allDispositifs.map((d) => {
          const isSel = d.id === selectedDispositif;
          const st = hasDataForDispositif(d.id);
          return (
            <button
              key={d.id}
              type="button"
              role="tab"
              aria-selected={isSel}
              className={`ps-disp-pill pressable ${isSel ? 'active' : ''}`}
              onClick={() => {
                if (isSel) return;
                // Choisir de préférence l'année déjà publiée en Cloud pour ce dispositif
                const matchingYears = [
                  ...cloudCatalog.filter((c) => c.dispositif === d.id).map((c) => c.year),
                  ...sources.filter((s) => s.dispositif === d.id).map((s) => s.year),
                ];
                const nextYear = matchingYears.includes(selectedYear)
                  ? selectedYear
                  : matchingYears.sort((a, b) => a - b)[0] ?? selectedYear;
                onChangeSelection(d.id, nextYear);
              }}
              title={d.description}
            >
              <span
                className={`ps-dot ${st.inCloud ? 'cloud' : st.inSources || st.inCache ? 'local' : 'empty'}`}
                aria-hidden="true"
              />
              <span>{d.shortLabel}</span>
            </button>
          );
        })}
      </div>

      <div className="ps-year-bar">
        <div className="ps-year-meta">
          <Layers size={13} aria-hidden="true" />
          <span>{getDispositifOption(selectedDispositif).label}</span>
          <span className={`ps-status-tag ${activeStatus}`}>
            {activeStatus === 'cloud'
              ? 'Cloud Live'
              : activeStatus === 'local'
              ? 'En cache'
              : activeStatus === 'source'
              ? 'Lien prêt'
              : 'Non lié'}
          </span>
        </div>

        <div className="ps-year-pills" role="group" aria-label="Année du planning">
          <CalendarDays size={13} className="ps-year-icon" aria-hidden="true" />
          {yearsForDispositif.map((yr) => {
            const isSel = yr === selectedYear;
            const ySt = getYearStatus(yr);
            return (
              <button
                key={yr}
                type="button"
                className={`ps-year-pill tabular-nums pressable ${isSel ? 'active' : ''}`}
                onClick={() => onChangeSelection(selectedDispositif, yr)}
                title={`${yr} — ${
                  ySt === 'cloud'
                    ? 'Publié Cloud Live'
                    : ySt === 'local'
                    ? 'Données locales'
                    : ySt === 'source'
                    ? 'SharePoint lié (à synchroniser)'
                    : 'Non configuré'
                }`}
              >
                <span className={`ps-dot ${ySt === 'cloud' ? 'cloud' : ySt === 'local' || ySt === 'source' ? 'local' : 'empty'}`} />
                {yr}
              </button>
            );
          })}
        </div>
      </div>
    </section>
  );
}
