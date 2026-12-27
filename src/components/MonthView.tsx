import { useMemo } from 'react';
import { ArrowUpRight, ChevronLeft, ChevronRight, Coffee } from 'lucide-react';
import type { Professional } from '../types/planning';
import {
  MONTHS_FR,
  WEEKDAYS_MONDAY_FIRST_SHORT,
  addMonths,
  computeMonthGrid,
  formatDayLong,
  formatHoursFR,
  fromDateKey,
  getTodayKey,
  isWeekend,
} from '../utils/dateUtils';
import { NetVieBadge, UnitBadge } from './NetVieBadges';

interface MonthViewProps {
  selectedPro: Professional | null;
  selectedDate: string;
  onChangeDate: (dateKey: string) => void;
  onOpenDay: (dateKey: string) => void;
}

export function MonthView({
  selectedPro,
  selectedDate,
  onChangeDate,
  onOpenDay,
}: MonthViewProps) {
  const todayKey = getTodayKey();
  const selDt = fromDateKey(selectedDate);
  const year = selDt.getFullYear();
  const month = selDt.getMonth() + 1;
  const isCurrentMonth =
    year === fromDateKey(todayKey).getFullYear() && month === fromDateKey(todayKey).getMonth() + 1;

  const cells = useMemo(() => computeMonthGrid(year, month), [year, month]);

  const stats = useMemo(() => {
    if (!selectedPro) {
      return { hours: 0, worked: 0, weekends: 0, restLeave: 0, countA: 0, countB: 0 };
    }
    let hours = 0;
    let worked = 0;
    let weekends = 0;
    let restLeave = 0;
    let countA = 0;
    let countB = 0;

    for (const c of cells) {
      if (!c.inMonth) continue;
      const e = selectedPro.entries[c.dateKey];
      if (!e) continue;
      if (e.category === 'work' || e.category === 'training') {
        worked += 1;
        hours += e.netHours;
        if (isWeekend(c.dateKey)) weekends += 1;
        if (e.netVieGroup === 'A') countA += 1;
        if (e.netVieGroup === 'B') countB += 1;
      } else {
        restLeave += 1;
      }
    }
    return { hours, worked, weekends, restLeave, countA, countB };
  }, [selectedPro, cells]);

  const selectedEntry = selectedPro?.entries[selectedDate];

  const changeMonth = (delta: number) => {
    const next = addMonths(year, month, delta);
    const key = `${next.year}-${String(next.month).padStart(2, '0')}-01`;
    onChangeDate(key);
  };

  return (
    <div className="view-stack">
      <div className="period-nav glass-panel">
        <button
          type="button"
          className="nav-arrow-btn pressable pressable-hover"
          onClick={() => changeMonth(-1)}
          aria-label="Mois précédent"
        >
          <ChevronLeft size={19} />
        </button>
        <div className="period-nav-center">
          <span className="period-nav-title">
            {MONTHS_FR[month - 1]} {year}
          </span>
          {!isCurrentMonth && (
            <button
              type="button"
              className="period-today-link pressable"
              onClick={() => onChangeDate(todayKey)}
            >
              Mois actuel
            </button>
          )}
        </div>
        <button
          type="button"
          className="nav-arrow-btn pressable pressable-hover"
          onClick={() => changeMonth(1)}
          aria-label="Mois suivant"
        >
          <ChevronRight size={19} />
        </button>
      </div>

      {/* Bilan mensuel */}
      <div className="kpi-grid">
        <div className="glass-card kpi-tile">
          <span className="kpi-value tabular-nums">{formatHoursFR(stats.hours)}</span>
          <span className="kpi-label">Heures nettes</span>
        </div>
        <div className="glass-card kpi-tile">
          <span className="kpi-value tabular-nums">{stats.worked} j</span>
          <span className="kpi-label">Travaillés</span>
        </div>
        <div className="glass-card kpi-tile">
          <span className="kpi-value tabular-nums">{stats.weekends} j</span>
          <span className="kpi-label">Week-ends</span>
        </div>
        <div className="glass-card kpi-tile">
          <span className="kpi-value tabular-nums">
            <span style={{ color: 'var(--group-a-ink)' }}>{stats.countA}A</span>
            {' / '}
            <span style={{ color: 'var(--group-b-ink)' }}>{stats.countB}B</span>
          </span>
          <span className="kpi-label">NetVie A/B</span>
        </div>
      </div>

      {/* Grille calendrier */}
      <div className="glass-card month-card">
        <div className="month-weekdays">
          {WEEKDAYS_MONDAY_FIRST_SHORT.map((d) => (
            <div key={d} className="month-weekday">
              {d}
            </div>
          ))}
        </div>
        <div className="month-grid">
          {cells.map((cell) => {
            const e = selectedPro?.entries[cell.dateKey];
            const isSel = cell.dateKey === selectedDate;
            const isToday = cell.dateKey === todayKey;
            const dayNum = fromDateKey(cell.dateKey).getDate();

            let tagClass = '';
            let tagText = '';
            if (e) {
              if (e.category === 'work') {
                tagClass = e.netVieGroup === 'A' ? 'work-a' : e.netVieGroup === 'B' ? 'work-b' : 'work';
                tagText = e.netVieGroup
                  ? `${e.startTime ? e.startTime.slice(0, 2) + 'h' : ''}${e.netVieGroup}`
                  : e.startTime
                  ? e.startTime.replace(':00', 'h').replace(':', 'h')
                  : e.shiftCode;
              } else if (e.category === 'training') {
                tagClass = 'training';
                tagText = 'FORM';
              } else if (e.category === 'rest') {
                tagClass = 'rest';
                tagText = e.shiftCode;
              } else if (e.category === 'leave') {
                tagClass = 'leave';
                tagText = e.shiftCode;
              } else if (e.category === 'absence') {
                tagClass = 'absence';
                tagText = e.shiftCode;
              }
            }

            return (
              <button
                key={cell.dateKey}
                type="button"
                className={`month-cell pressable ${cell.inMonth ? '' : 'outside'} ${isSel ? 'selected' : ''} ${isToday ? 'today' : ''}`}
                onClick={() => onChangeDate(cell.dateKey)}
              >
                <span className="month-cell-num tabular-nums">{dayNum}</span>
                {tagText && <span className={`month-cell-tag tabular-nums ${tagClass}`}>{tagText}</span>}
              </button>
            );
          })}
        </div>
      </div>

      {/* Inspecteur du jour sélectionné */}
      {selectedPro && (
        <div className="glass-card-strong section-card">
          <div className="section-header">
            <div>
              <div style={{ fontSize: 11.5, fontWeight: 700, color: 'var(--ink-muted)', textTransform: 'capitalize' }}>
                {formatDayLong(selectedDate)}
              </div>
              <div style={{ fontSize: 17, fontWeight: 800, marginTop: 2 }} className="tabular-nums">
                {!selectedEntry
                  ? 'Aucune entrée'
                  : selectedEntry.startTime && selectedEntry.endTime
                  ? `${selectedEntry.startTime} — ${selectedEntry.endTime}`
                  : selectedEntry.label}
              </div>
            </div>
            <button
              type="button"
              className="btn btn-sm btn-primary pressable"
              onClick={() => onOpenDay(selectedDate)}
            >
              Détails
              <ArrowUpRight size={14} />
            </button>
          </div>

          {selectedEntry && (selectedEntry.category === 'work' || selectedEntry.category === 'training') && (
            <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 8 }}>
              <UnitBadge unit={selectedEntry.unit} />
              <NetVieBadge group={selectedEntry.netVieGroup} />
              {selectedEntry.pauseStart && selectedEntry.pauseEnd && (
                <span
                  className="glass-pill tabular-nums"
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: 5,
                    padding: '4px 10px',
                    fontSize: 12,
                    fontWeight: 700,
                  }}
                >
                  <Coffee size={13} />
                  Pause {selectedEntry.pauseStart}–{selectedEntry.pauseEnd}
                </span>
              )}
              {selectedEntry.netHours > 0 && (
                <span style={{ fontSize: 12, fontWeight: 700, color: 'var(--ink-secondary)' }} className="tabular-nums">
                  {formatHoursFR(selectedEntry.netHours)} net
                </span>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
}
