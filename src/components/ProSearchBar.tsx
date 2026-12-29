import { useEffect, useMemo, useRef, useState } from 'react';
import { Search, Star, User, Users, X } from 'lucide-react';
import type { NetVieGroup, Professional, UnitId } from '../types/planning';
import { UNIT_SHORT_ORDER } from '../data/defaultConfig';
import { normalizeText } from '../utils/dateUtils';
import { MedocBadge, NetVieBadge, UnitBadge, VacataireBadge } from './NetVieBadges';

export type ViewScope = 'pro' | 'team';

interface ProSearchBarProps {
  professionals: Professional[];
  selectedProId: string | null;
  pinnedProId: string | null;
  viewScope: ViewScope;
  unitFilter: UnitId | 'ALL';
  netVieFilter: NetVieGroup | 'ALL';
  onSelectPro: (proId: string) => void;
  onTogglePinPro: (proId: string) => void;
  onChangeScope: (scope: ViewScope) => void;
  onChangeUnitFilter: (unit: UnitId | 'ALL') => void;
  onChangeNetVieFilter: (group: NetVieGroup | 'ALL') => void;
}

export function ProSearchBar({
  professionals,
  selectedProId,
  pinnedProId,
  viewScope,
  unitFilter,
  netVieFilter,
  onSelectPro,
  onTogglePinPro,
  onChangeScope,
  onChangeUnitFilter,
  onChangeNetVieFilter,
}: ProSearchBarProps) {
  const [query, setQuery] = useState('');
  const [isOpen, setIsOpen] = useState(false);
  const wrapRef = useRef<HTMLDivElement>(null);

  const selectedPro = professionals.find((p) => p.id === selectedProId) ?? null;

  const availableUnits = useMemo(() => {
    const set = new Set<string>();
    for (const p of professionals) {
      if (p.isVacataire) set.add('VAC');
      else if (p.defaultUnit) set.add(p.defaultUnit);
      for (const e of Object.values(p.entries)) {
        if (e.unit && e.unit !== 'VAC') set.add(e.unit);
      }
    }
    const order = (u: string) => {
      const idx = UNIT_SHORT_ORDER.indexOf(u);
      return idx >= 0 ? idx : 99;
    };
    return Array.from(set).sort((a, b) => order(a) - order(b) || a.localeCompare(b));
  }, [professionals]);

  const hasNetVieGroups = useMemo(
    () =>
      professionals.some(
        (p) =>
          p.defaultPhase === 'A' ||
          p.defaultPhase === 'B' ||
          Object.values(p.entries).some((e) => e.netVieGroup === 'A' || e.netVieGroup === 'B')
      ),
    [professionals]
  );

  useEffect(() => {
    const handleOutside = (e: MouseEvent) => {
      if (wrapRef.current && !wrapRef.current.contains(e.target as Node)) {
        setIsOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, []);

  const filteredPros = useMemo(() => {
    const q = normalizeText(query);
    if (!q) {
      // Afficher le pro épinglé en premier
      return [...professionals].sort((a, b) => {
        if (a.id === pinnedProId) return -1;
        if (b.id === pinnedProId) return 1;
        return a.defaultUnit.localeCompare(b.defaultUnit) || a.fullName.localeCompare(b.fullName);
      });
    }
    return professionals.filter((p) => {
      const hay = normalizeText(
        `${p.fullName} ${p.role} ${p.defaultUnit} ${p.isVacataire ? 'vacataire remplacement' : ''} ${p.distribMedocs ? 'medocs' : ''}`
      );
      return hay.includes(q);
    });
  }, [professionals, query, pinnedProId]);

  const handleChoose = (proId: string) => {
    onSelectPro(proId);
    onChangeScope('pro');
    setQuery('');
    setIsOpen(false);
  };

  return (
    <section className="search-section" aria-label="Recherche et filtres">
      <div className="search-box-wrap" ref={wrapRef}>
        <Search size={18} className="search-input-icon" aria-hidden="true" />
        <input
          type="search"
          className="glass-input search-input"
          placeholder={
            selectedPro && viewScope === 'pro'
              ? `${selectedPro.fullName} — changer de pro…`
              : 'Rechercher un pro, vacataire, unité (U1/U2/U3)…'
          }
          value={query}
          onFocus={() => setIsOpen(true)}
          onChange={(e) => {
            setQuery(e.target.value);
            setIsOpen(true);
          }}
          aria-label="Rechercher un professionnel"
        />
        {(query || isOpen) && (
          <button
            type="button"
            className="search-clear-btn pressable"
            onClick={() => {
              setQuery('');
              setIsOpen(false);
            }}
            aria-label="Fermer la recherche"
          >
            <X size={15} />
          </button>
        )}

        {isOpen && (
          <div className="search-dropdown glass-card-strong" role="listbox">
            {filteredPros.length === 0 ? (
              <div style={{ padding: '16px', textAlign: 'center', fontSize: '13px', color: 'var(--ink-secondary)' }}>
                Aucun professionnel trouvé pour « {query} ».
              </div>
            ) : (
              filteredPros.map((pro) => {
                const isSelected = pro.id === selectedProId && viewScope === 'pro';
                const isPinned = pro.id === pinnedProId;
                return (
                  <div
                    key={pro.id}
                    className={`search-result-row ${isSelected ? 'active' : ''}`}
                    role="option"
                    aria-selected={isSelected}
                  >
                    <button
                      type="button"
                      className="search-result-main"
                      style={{ flex: 1 }}
                      onClick={() => handleChoose(pro.id)}
                    >
                      <span className="search-result-name">
                        {pro.fullName}
                        {isPinned && (
                          <span style={{ marginLeft: 6, fontSize: 10.5, color: '#d97706', fontWeight: 800 }}>
                            Mon planning
                          </span>
                        )}
                      </span>
                      <span className="search-result-meta">
                        {pro.isVacataire ? <VacataireBadge /> : <UnitBadge unit={pro.defaultUnit} />}
                        <NetVieBadge group={pro.defaultPhase ?? null} withLabel={false} />
                        {pro.distribMedocs && <MedocBadge />}
                        <span>{pro.role}</span>
                      </span>
                    </button>
                    <div className="search-result-actions">
                      <button
                        type="button"
                        className={`pin-star-btn pressable ${isPinned ? 'pinned' : ''}`}
                        onClick={(e) => {
                          e.stopPropagation();
                          onTogglePinPro(pro.id);
                        }}
                        aria-label={isPinned ? 'Retirer des favoris' : 'Définir comme Mon planning'}
                        title={isPinned ? 'Retirer Mon planning' : 'Épingler comme Mon planning'}
                      >
                        <Star size={16} fill={isPinned ? 'currentColor' : 'none'} />
                      </button>
                    </div>
                  </div>
                );
              })
            )}
          </div>
        )}
      </div>

      {/* Bascule rapide Mon Planning / Équipe + Filtres Unités & NetVie */}
      <div className="quick-bar" role="toolbar" aria-label="Filtres rapides">
        <button
          type="button"
          className={`chip pressable ${viewScope === 'pro' ? 'selected' : ''}`}
          onClick={() => onChangeScope('pro')}
        >
          <User size={13} />
          <span>{pinnedProId && selectedProId === pinnedProId ? 'Mon planning' : 'Vue Pro'}</span>
        </button>
        <button
          type="button"
          className={`chip pressable ${viewScope === 'team' ? 'selected' : ''}`}
          onClick={() => onChangeScope('team')}
        >
          <Users size={13} />
          <span>Toute l’équipe</span>
        </button>

        {viewScope === 'team' && (
          <>
            {availableUnits.length > 1 && (
              <>
                <span className="chip-divider" aria-hidden="true" />
                <button
                  type="button"
                  className={`chip pressable ${unitFilter === 'ALL' ? 'selected' : ''}`}
                  onClick={() => onChangeUnitFilter('ALL')}
                >
                  Toutes
                </button>
                {availableUnits.map((u) => (
                  <button
                    key={u}
                    type="button"
                    className={`chip pressable ${unitFilter === u ? 'selected' : ''}`}
                    onClick={() => onChangeUnitFilter(u)}
                  >
                    {u === 'VAC' ? 'Vacataires' : u === 'REPIT' ? 'Répit' : u === 'VOLANT' ? 'Volant' : u === 'NUIT' ? 'Nuit' : u === 'ASR_ASL' ? 'ASR/ASL' : u}
                  </button>
                ))}
              </>
            )}
            {hasNetVieGroups && (
              <>
                <span className="chip-divider" aria-hidden="true" />
                <button
                  type="button"
                  className={`chip group-a pressable ${netVieFilter === 'A' ? 'selected' : ''}`}
                  onClick={() => onChangeNetVieFilter(netVieFilter === 'A' ? 'ALL' : 'A')}
                >
                  Pause A
                </button>
                <button
                  type="button"
                  className={`chip group-b pressable ${netVieFilter === 'B' ? 'selected' : ''}`}
                  onClick={() => onChangeNetVieFilter(netVieFilter === 'B' ? 'ALL' : 'B')}
                >
                  Pause B
                </button>
              </>
            )}
          </>
        )}
      </div>
    </section>
  );
}
