import { useMemo, useState } from 'react';
import { BarChart3, Download, ShieldCheck, Users } from 'lucide-react';
import type { PlanningDataset, UnitId } from '../types/planning';
import { MOTIF_LABELS, UNIT_LABELS, UNIT_SHORT_ORDER } from '../data/defaultConfig';
import { buildAdminStatsCsv, computeAdminStats } from '../services/adminStats';
import { MONTHS_FR, MONTHS_SHORT_FR, formatHoursFR } from '../utils/dateUtils';
import { UnitBadge, VacataireBadge } from './NetVieBadges';

type MotifFilter = 'ALL' | 'am' | 'formation' | 'cp' | 'abs' | 'rcf' | 'mt' | 'efEm' | 'pv' | 'hs';

interface AdminStatsViewProps {
  dataset: PlanningDataset;
  onSelectPro: (proId: string) => void;
}

const STAT_TILES: Array<{ key: Exclude<MotifFilter, 'ALL'>; label: string; code: string }> = [
  { key: 'am', label: 'Arrêt maladie', code: 'AM' },
  { key: 'formation', label: 'Formation', code: 'F' },
  { key: 'cp', label: 'Congés payés', code: 'CP' },
  { key: 'abs', label: 'Absent', code: 'ABS' },
  { key: 'rcf', label: 'Récup. férié', code: 'RCF' },
  { key: 'mt', label: 'Mi-temps', code: 'MT' },
  { key: 'efEm', label: 'EF / Enfant m.', code: 'EF/EM' },
  { key: 'pv', label: 'Poste vacant', code: 'PV' },
  { key: 'hs', label: 'Heures sup', code: 'HS' },
];

export function AdminStatsView({ dataset, onSelectPro }: AdminStatsViewProps) {
  const [monthFilter, setMonthFilter] = useState<number | 'ALL'>('ALL');
  const [unitFilter, setUnitFilter] = useState<UnitId | 'ALL'>('ALL');
  const [motifFilter, setMotifFilter] = useState<MotifFilter>('ALL');

  const availableUnits = useMemo(() => {
    const set = new Set<string>();
    for (const p of dataset.professionals) {
      if (!p.isVacataire && p.defaultUnit && p.defaultUnit !== 'VAC') {
        set.add(p.defaultUnit);
      }
      for (const e of Object.values(p.entries)) {
        if (e.unit && e.unit !== 'VAC') set.add(e.unit);
      }
    }
    const order = (u: string) => {
      const idx = UNIT_SHORT_ORDER.indexOf(u);
      return idx >= 0 ? idx : 99;
    };
    return Array.from(set).sort((a, b) => order(a) - order(b) || a.localeCompare(b));
  }, [dataset.professionals]);

  const stats = useMemo(
    () => computeAdminStats(dataset, { month: monthFilter, unit: unitFilter }),
    [dataset, monthFilter, unitFilter]
  );

  const periodLabel = monthFilter === 'ALL' ? `Année ${dataset.year}` : `${MONTHS_FR[monthFilter - 1]} ${dataset.year}`;

  const visibleTitularRows = useMemo(() => {
    if (motifFilter === 'ALL') return stats.titularRows;
    return stats.titularRows
      .filter((r) => r[motifFilter] > 0)
      .sort((a, b) => b[motifFilter] - a[motifFilter] || a.pro.fullName.localeCompare(b.pro.fullName));
  }, [stats.titularRows, motifFilter]);

  const maxMonthlyVal = useMemo(() => {
    let m = 1;
    for (const row of stats.monthlyBreakdown) {
      m = Math.max(m, row.vacationsCount, row.amDays);
    }
    return m;
  }, [stats.monthlyBreakdown]);

  const handleExportCsv = () => {
    const csv = buildAdminStatsCsv(stats, dataset.year, periodLabel);
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Bilan_Admin_MAS_${dataset.year}_${monthFilter === 'ALL' ? 'Annee' : MONTHS_FR[monthFilter - 1]}.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="view-stack">
      {/* En-tête Admin */}
      <section className="glass-card-strong section-card">
        <div className="section-header" style={{ flexWrap: 'wrap', gap: 10 }}>
          <div>
            <div style={{ display: 'flex', alignItems: 'center', gap: 7, flexWrap: 'wrap' }}>
              <h2 className="section-title" style={{ fontSize: 16 }}>
                <ShieldCheck size={17} />
                Tableau de bord Admin
              </h2>
              <span className="admin-badge">MAJ auto</span>
            </div>
            <div style={{ fontSize: 12, fontWeight: 600, color: 'var(--ink-secondary)', marginTop: 2 }}>
              {periodLabel} · {unitFilter === 'ALL' ? 'Toutes les unités' : UNIT_LABELS[unitFilter] ?? unitFilter}
            </div>
          </div>
          <button type="button" className="btn btn-sm btn-glass pressable" onClick={handleExportCsv}>
            <Download size={14} />
            CSV
          </button>
        </div>

        {/* Filtres période & unité */}
        <div className="form-row-2" style={{ gridTemplateColumns: '1fr 1fr' }}>
          <label className="field-label">
            Période
            <select
              className="glass-input field-input"
              value={monthFilter}
              onChange={(e) => setMonthFilter(e.target.value === 'ALL' ? 'ALL' : Number(e.target.value))}
            >
              <option value="ALL">Toute l’année {dataset.year}</option>
              {MONTHS_FR.map((label, i) => (
                <option key={label} value={i + 1}>
                  {label} {dataset.year}
                </option>
              ))}
            </select>
          </label>
          <label className="field-label">
            Unité
            <select
              className="glass-input field-input"
              value={unitFilter}
              onChange={(e) => setUnitFilter(e.target.value as UnitId | 'ALL')}
            >
              <option value="ALL">Toutes les unités</option>
              {availableUnits.map((u) => (
                <option key={u} value={u}>
                  {UNIT_LABELS[u] ?? u}
                </option>
              ))}
            </select>
          </label>
        </div>
      </section>

      {/* Section 1 : Vacataires sollicités */}
      <section className="glass-card section-card">
        <div className="section-header">
          <h3 className="section-title">
            <Users size={15} />
            Vacataires sollicités
          </h3>
          <VacataireBadge />
        </div>

        <div className="admin-kpi-3">
          <div className="glass-card kpi-tile" style={{ padding: '12px 6px' }}>
            <span className="kpi-value tabular-nums">{stats.vacatairesSolicitedCount}</span>
            <span className="kpi-label">Vacataires distincts</span>
          </div>
          <div className="glass-card kpi-tile" style={{ padding: '12px 6px' }}>
            <span className="kpi-value tabular-nums">{stats.vacationsTotal}</span>
            <span className="kpi-label">Vacations (j)</span>
          </div>
          <div className="glass-card kpi-tile" style={{ padding: '12px 6px' }}>
            <span className="kpi-value tabular-nums">{formatHoursFR(stats.vacationsHours)}</span>
            <span className="kpi-label">Heures nettes</span>
          </div>
        </div>

        {/* Répartition unités & motifs remplacés */}
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
          {(['U1', 'U2', 'U3'] as const).map((u) => (
            <span key={u} className="glass-pill tabular-nums" style={{ padding: '4px 10px', fontSize: 11.5, fontWeight: 700 }}>
              {u} : {stats.vacationsByUnit[u] ?? 0} vac.
            </span>
          ))}
          {Object.entries(stats.vacationsByReason)
            .sort((a, b) => b[1] - a[1])
            .slice(0, 5)
            .map(([code, count]) => (
              <span key={code} className="replacement-reason-pill tabular-nums">
                {code === 'REMPL' ? 'Rempl.' : MOTIF_LABELS[code] ?? code} : {count}
              </span>
            ))}
        </div>

        {stats.vacataireRows.filter((r) => r.vacations > 0).length === 0 ? (
          <div style={{ fontSize: 12.5, color: 'var(--ink-muted)', textAlign: 'center', padding: '10px 0' }}>
            Aucun vacataire sollicité sur cette période.
          </div>
        ) : (
          <div className="mate-list">
            {stats.vacataireRows
              .filter((r) => r.vacations > 0)
              .map((r) => (
                <button
                  key={r.pro.id}
                  type="button"
                  className="admin-row pressable pressable-hover"
                  onClick={() => onSelectPro(r.pro.id)}
                >
                  <div className="mate-info">
                    <span className="mate-name">{r.pro.fullName}</span>
                    <span className="mate-role tabular-nums">
                      {(['U1', 'U2', 'U3'] as const)
                        .filter((u) => (r.units[u] ?? 0) > 0)
                        .map((u) => `${u}: ${r.units[u]}`)
                        .join(' · ') || 'Vacataire'}
                    </span>
                  </div>
                  <div className="mate-right tabular-nums">
                    <span className="mate-time">{r.vacations} vac.</span>
                    <span className="mate-pause">{formatHoursFR(r.netHours)}</span>
                  </div>
                </button>
              ))}
          </div>
        )}
      </section>

      {/* Section 2 : Compteurs Titulaires (cliquables pour filtrer) */}
      <section className="glass-card section-card">
        <div className="section-header">
          <h3 className="section-title">Compteurs Titulaires (jours)</h3>
          {motifFilter !== 'ALL' && (
            <button
              type="button"
              className="period-today-link pressable"
              onClick={() => setMotifFilter('ALL')}
            >
              Afficher tous
            </button>
          )}
        </div>

        <div className="admin-stat-grid">
          {STAT_TILES.map((tile) => {
            const val = stats.titularTotals[tile.key];
            const isActive = motifFilter === tile.key;
            const sub =
              tile.key === 'am'
                ? `${stats.titularTotals.distinctAmPros} pro(s)`
                : tile.key === 'formation'
                ? `${stats.titularTotals.distinctFormationPros} pro(s)`
                : tile.key === 'abs'
                ? `${stats.titularTotals.distinctAbsPros} pro(s)`
                : tile.code;
            return (
              <button
                key={tile.key}
                type="button"
                className={`admin-stat-tile pressable ${isActive ? 'active' : ''}`}
                onClick={() => setMotifFilter(isActive ? 'ALL' : tile.key)}
              >
                <span className="admin-stat-num tabular-nums">{val}</span>
                <span className="admin-stat-label">{tile.label}</span>
                <span className="admin-stat-sub tabular-nums">{sub}</span>
              </button>
            );
          })}
        </div>

        <div className="section-header" style={{ marginTop: 4 }}>
          <span style={{ fontSize: 12.5, fontWeight: 800, color: 'var(--ink-secondary)' }}>
            Détail par titulaire
          </span>
          <span className="section-count tabular-nums">{visibleTitularRows.length} pro(s)</span>
        </div>

        {visibleTitularRows.length === 0 ? (
          <div style={{ fontSize: 12.5, color: 'var(--ink-muted)', textAlign: 'center', padding: '10px 0' }}>
            Aucun titulaire concerné pour ce filtre.
          </div>
        ) : (
          <div className="mate-list">
            {visibleTitularRows.map((r) => (
              <button
                key={r.pro.id}
                type="button"
                className="admin-row pressable pressable-hover"
                onClick={() => onSelectPro(r.pro.id)}
              >
                <div className="mate-info">
                  <div className="mate-name-line">
                    <span className="mate-name">{r.pro.fullName}</span>
                    <UnitBadge unit={r.pro.defaultUnit} />
                  </div>
                  <span className="mate-role tabular-nums">
                    {r.pro.role} · {r.workedDays} j travaillés
                  </span>
                </div>
                <div className="admin-pill-row tabular-nums">
                  {r.am > 0 && <span className="admin-count-pill am">AM {r.am}</span>}
                  {r.formation > 0 && <span className="admin-count-pill f">F {r.formation}</span>}
                  {r.cp > 0 && <span className="admin-count-pill cp">CP {r.cp}</span>}
                  {r.abs > 0 && <span className="admin-count-pill am">ABS {r.abs}</span>}
                  {r.rcf > 0 && <span className="admin-count-pill rcf">RCF {r.rcf}</span>}
                  {r.mt > 0 && <span className="admin-count-pill neutral">MT {r.mt}</span>}
                  {r.efEm > 0 && <span className="admin-count-pill cp">EF/EM {r.efEm}</span>}
                  {r.pv > 0 && <span className="admin-count-pill neutral">PV {r.pv}</span>}
                  {r.hs > 0 && <span className="admin-count-pill rcf">HS {r.hs}</span>}
                  {r.totalAbsences === 0 && r.mt === 0 && r.pv === 0 && r.hs === 0 && (
                    <span className="admin-count-pill neutral">0 abs.</span>
                  )}
                </div>
              </button>
            ))}
          </div>
        )}
      </section>

      {/* Section 3 : Évolution mensuelle (cliquer sur un mois pour filtrer) */}
      <section className="glass-card section-card">
        <div className="section-header">
          <h3 className="section-title">
            <BarChart3 size={15} />
            Évolution mensuelle {dataset.year}
          </h3>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10, fontSize: 10.5, fontWeight: 700 }}>
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
              <span style={{ width: 8, height: 8, borderRadius: 99, background: '#db2777' }} />
              Vacations
            </span>
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
              <span style={{ width: 8, height: 8, borderRadius: 99, background: '#dc2626' }} />
              AM
            </span>
          </div>
        </div>

        <div className="mini-bars-grid">
          {stats.monthlyBreakdown.map((m) => {
            const vacPct = Math.round((m.vacationsCount / maxMonthlyVal) * 100);
            const amPct = Math.round((m.amDays / maxMonthlyVal) * 100);
            const isSel = monthFilter === m.month;
            return (
              <button
                key={m.month}
                type="button"
                className={`mini-bar-col pressable ${isSel ? 'active' : ''}`}
                onClick={() => setMonthFilter(isSel ? 'ALL' : m.month)}
                title={`${MONTHS_FR[m.month - 1]} : ${m.vacationsCount} vac., ${m.amDays} j AM, ${m.formationDays} j F`}
              >
                <div className="mini-bar-pair">
                  <div className="mini-bar vac" style={{ height: `${Math.max(m.vacationsCount > 0 ? 8 : 2, vacPct)}%` }} />
                  <div className="mini-bar am" style={{ height: `${Math.max(m.amDays > 0 ? 8 : 2, amPct)}%` }} />
                </div>
                <span className="mini-bar-lbl">{MONTHS_SHORT_FR[m.month - 1].charAt(0).toUpperCase()}</span>
              </button>
            );
          })}
        </div>
      </section>
    </div>
  );
}
