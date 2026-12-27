import { useMemo } from 'react';
import { ChevronLeft, ChevronRight, Coffee } from 'lucide-react';
import type { NetVieGroup, Professional, UnitId } from '../types/planning';
import {
  WEEKDAYS_SHORT_FR,
  addDays,
  formatHoursFR,
  formatWeekRange,
  fromDateKey,
  getTodayKey,
  getWeekKeys,
  getWeekStartKey,
} from '../utils/dateUtils';
import { NetVieBadge, ShiftCodePill, UnitBadge, VacataireBadge } from './NetVieBadges';
import type { ViewScope } from './ProSearchBar';

interface WeekViewProps {
  professionals: Professional[];
  selectedPro: Professional | null;
  selectedDate: string;
  viewScope: ViewScope;
  unitFilter: UnitId | 'ALL';
  netVieFilter: NetVieGroup | 'ALL';
  onChangeDate: (dateKey: string) => void;
  onOpenDay: (dateKey: string) => void;
  onSelectPro: (proId: string) => void;
}

export function WeekView({
  professionals,
  selectedPro,
  selectedDate,
  viewScope,
  unitFilter,
  netVieFilter,
  onChangeDate,
  onOpenDay,
  onSelectPro,
}: WeekViewProps) {
  const todayKey = getTodayKey();
  const weekStartKey = getWeekStartKey(selectedDate);
  const weekKeys = useMemo(() => getWeekKeys(selectedDate), [selectedDate]);
  const isCurrentWeek = weekStartKey === getWeekStartKey(todayKey);

  const proStats = useMemo(() => {
    if (!selectedPro) return { hours: 0, worked: 0, rest: 0, countA: 0, countB: 0 };
    let hours = 0;
    let worked = 0;
    let rest = 0;
    let countA = 0;
    let countB = 0;
    for (const k of weekKeys) {
      const e = selectedPro.entries[k];
      if (!e) continue;
      if (e.category === 'work' || e.category === 'training') {
        worked += 1;
        hours += e.netHours;
        if (e.netVieGroup === 'A') countA += 1;
        if (e.netVieGroup === 'B') countB += 1;
      } else {
        rest += 1;
      }
    }
    return { hours, worked, rest, countA, countB };
  }, [selectedPro, weekKeys]);

  const filteredTeam = useMemo(() => {
    return professionals
      .filter((p) => {
        if (unitFilter === 'ALL') return true;
        if (unitFilter === 'VAC') return Boolean(p.isVacataire) || p.defaultUnit === 'VAC';
        return p.defaultUnit === unitFilter;
      })
      .sort((a, b) => a.defaultUnit.localeCompare(b.defaultUnit) || a.fullName.localeCompare(b.fullName));
  }, [professionals, unitFilter]);

  const nav = (
    <div className="period-nav glass-panel">
      <button
        type="button"
        className="nav-arrow-btn pressable pressable-hover"
        onClick={() => onChangeDate(addDays(selectedDate, -7))}
        aria-label="Semaine précédente"
      >
        <ChevronLeft size={19} />
      </button>
      <div className="period-nav-center">
        <span className="period-nav-title">{formatWeekRange(weekStartKey)}</span>
        {!isCurrentWeek && (
          <button
            type="button"
            className="period-today-link pressable"
            onClick={() => onChangeDate(todayKey)}
          >
            Semaine actuelle
          </button>
        )}
      </div>
      <button
        type="button"
        className="nav-arrow-btn pressable pressable-hover"
        onClick={() => onChangeDate(addDays(selectedDate, 7))}
        aria-label="Semaine suivante"
      >
        <ChevronRight size={19} />
      </button>
    </div>
  );

  if (viewScope === 'team') {
    return (
      <div className="view-stack">
        {nav}
        <div className="glass-card section-card">
          <div className="section-header">
            <h2 className="section-title">Grille équipe hebdomadaire</h2>
            <span className="section-count tabular-nums">{filteredTeam.length} pros</span>
          </div>
          <div className="team-week-scroll">
            <table className="team-week-table">
              <thead>
                <tr>
                  <th>Pro</th>
                  {weekKeys.map((k) => {
                    const dt = fromDateKey(k);
                    return (
                      <th key={k} className="tabular-nums">
                        <div>{WEEKDAYS_SHORT_FR[dt.getDay()].replace('.', '')}</div>
                        <div style={{ color: k === todayKey ? 'var(--accent-strong)' : 'inherit' }}>
                          {dt.getDate()}
                        </div>
                      </th>
                    );
                  })}
                </tr>
              </thead>
              <tbody>
                {filteredTeam.map((pro) => (
                  <tr key={pro.id}>
                    <td>
                      <button
                        type="button"
                        className="pressable"
                        style={{ textAlign: 'left', display: 'flex', flexDirection: 'column', gap: 2, paddingLeft: 4 }}
                        onClick={() => onSelectPro(pro.id)}
                      >
                        <span style={{ fontSize: 12.5, fontWeight: 800, whiteSpace: 'nowrap' }}>
                          {pro.firstName} {pro.lastName.charAt(0)}.
                        </span>
                        <UnitBadge unit={pro.isVacataire ? 'VAC' : pro.defaultUnit} />
                      </button>
                    </td>
                    {weekKeys.map((k) => {
                      const e = pro.entries[k];
                      const matchesGroup = netVieFilter === 'ALL' || e?.netVieGroup === netVieFilter;
                      if (!e || !matchesGroup) {
                        return (
                          <td key={k}>
                            <div className="team-week-cell" style={{ opacity: 0.35 }}>
                              —
                            </div>
                          </td>
                        );
                      }
                      const cls =
                        e.category === 'rest'
                          ? 'rest'
                          : e.category === 'leave'
                          ? 'leave'
                          : e.netVieGroup === 'A'
                          ? 'work-a'
                          : e.netVieGroup === 'B'
                          ? 'work-b'
                          : '';
                      return (
                        <td key={k}>
                          <button
                            type="button"
                            className={`team-week-cell pressable tabular-nums ${cls}`}
                            onClick={() => {
                              onSelectPro(pro.id);
                              onOpenDay(k);
                            }}
                          >
                            {e.startTime ? (
                              <>
                                <span>{e.baseShiftCode || e.shiftCode}</span>
                                {e.netVieGroup && <span>{e.netVieGroup}</span>}
                              </>
                            ) : (
                              <span>{e.shiftCode}</span>
                            )}
                          </button>
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    );
  }

  if (!selectedPro) {
    return (
      <div className="view-stack">
        {nav}
        <div className="glass-card empty-state">
          <strong>Sélectionnez un professionnel</strong>
        </div>
      </div>
    );
  }

  return (
    <div className="view-stack">
      {nav}

      {/* Compteurs hebdomadaires */}
      <div className="kpi-grid">
        <div className="glass-card kpi-tile">
          <span className="kpi-value tabular-nums">{formatHoursFR(proStats.hours)}</span>
          <span className="kpi-label">Heures nettes</span>
        </div>
        <div className="glass-card kpi-tile">
          <span className="kpi-value tabular-nums">{proStats.worked} j</span>
          <span className="kpi-label">Travaillés</span>
        </div>
        <div className="glass-card kpi-tile">
          <span className="kpi-value tabular-nums">{proStats.rest} j</span>
          <span className="kpi-label">Repos / Abs.</span>
        </div>
        <div className="glass-card kpi-tile">
          <span className="kpi-value tabular-nums">
            <span style={{ color: 'var(--group-a-ink)' }}>{proStats.countA}A</span>
            {' / '}
            <span style={{ color: 'var(--group-b-ink)' }}>{proStats.countB}B</span>
          </span>
          <span className="kpi-label">NetVie A/B</span>
        </div>
      </div>

      {/* 7 jours */}
      <div className="week-day-list">
        {weekKeys.map((k) => {
          const dt = fromDateKey(k);
          const e = selectedPro.entries[k];
          const isToday = k === todayKey;
          const isWork = e && !e.isGreyedOut && (e.category === 'work' || e.category === 'training');
          const isGreyed = Boolean(e?.isGreyedOut);

          return (
            <button
              key={k}
              type="button"
              className={`glass-card week-day-card pressable pressable-hover ${isToday ? 'today' : ''} ${isGreyed ? 'greyed' : ''}`}
              onClick={() => onOpenDay(k)}
            >
              <div className="week-day-date tabular-nums">
                <span className="week-day-dow">{WEEKDAYS_SHORT_FR[dt.getDay()].replace('.', '')}</span>
                <span className="week-day-num">{dt.getDate()}</span>
              </div>

              <div className="week-day-body">
                {!e ? (
                  <span className="week-day-primary" style={{ color: 'var(--ink-muted)' }}>
                    Non renseigné
                  </span>
                ) : isGreyed ? (
                  <>
                    <div className="week-day-primary tabular-nums">
                      <ShiftCodePill code={e.shiftCode} />
                      <span>
                        {e.startTime && e.endTime ? `${e.startTime} – ${e.endTime}` : e.label}
                      </span>
                      <span className="greyed-motif-pill">{e.motifLabel || e.label}</span>
                    </div>
                    <div className="week-day-secondary">
                      Horaire initial en gris · {e.motifLabel || e.label}
                    </div>
                  </>
                ) : isWork ? (
                  <>
                    <div className="week-day-primary tabular-nums">
                      <ShiftCodePill code={e.shiftCode} />
                      <span>
                        {e.startTime && e.endTime ? `${e.startTime} – ${e.endTime}` : e.label}
                      </span>
                      <UnitBadge unit={e.unit} />
                      <NetVieBadge group={e.netVieGroup} withLabel={false} />
                      {selectedPro.isVacataire && <VacataireBadge />}
                    </div>
                    <div className="week-day-secondary tabular-nums">
                      <span>{e.label}</span>
                      {e.pauseStart && e.pauseEnd && (
                        <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                          <Coffee size={12} />
                          {e.pauseStart}–{e.pauseEnd}
                        </span>
                      )}
                    </div>
                  </>
                ) : (
                  <>
                    <div className="week-day-primary">
                      <span
                        style={{
                          color:
                            e.category === 'rest'
                              ? 'var(--status-rest)'
                              : e.category === 'leave'
                              ? 'var(--status-leave)'
                              : 'var(--status-absence)',
                        }}
                      >
                        {e.label} ({e.shiftCode})
                      </span>
                    </div>
                    <div className="week-day-secondary">Journée non travaillée</div>
                  </>
                )}
              </div>

              <div className="week-day-hours tabular-nums">
                {isWork && e.netHours > 0 ? formatHoursFR(e.netHours) : '—'}
              </div>
            </button>
          );
        })}
      </div>
    </div>
  );
}
