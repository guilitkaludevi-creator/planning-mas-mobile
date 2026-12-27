import { useMemo } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Clock,
  Coffee,
  FileText,
  Sparkles,
  Users,
} from 'lucide-react';
import type { DayEntry, NetVieGroup, Professional, UnitId } from '../types/planning';
import { UNIT_LABELS, UNIT_SHORT_ORDER } from '../data/defaultConfig';
import {
  addDays,
  formatDayCompact,
  formatDayLong,
  formatHoursFR,
  getTodayKey,
  parseTimeToMinutes,
} from '../utils/dateUtils';
import { MedocBadge, NetVieBadge, ShiftCodePill, UnitBadge, VacataireBadge } from './NetVieBadges';
import type { ViewScope } from './ProSearchBar';
import { computeSixWeekEquityStats } from '../services/equityEngine';

interface DayViewProps {
  professionals: Professional[];
  selectedPro: Professional | null;
  selectedDate: string;
  viewScope: ViewScope;
  unitFilter: UnitId | 'ALL';
  netVieFilter: NetVieGroup | 'ALL';
  onChangeDate: (dateKey: string) => void;
  onSelectPro: (proId: string) => void;
}

function getPauseSliceStyle(entry: DayEntry): { left: string; width: string } | null {
  if (!entry.startTime || !entry.endTime || !entry.pauseStart || !entry.pauseEnd) return null;
  const s = parseTimeToMinutes(entry.startTime);
  const e = parseTimeToMinutes(entry.endTime);
  const ps = parseTimeToMinutes(entry.pauseStart);
  const pe = parseTimeToMinutes(entry.pauseEnd);
  if (s === null || e === null || ps === null || pe === null) return null;

  let span = e - s;
  if (span <= 0) span += 1440;
  let relStart = ps - s;
  if (relStart < 0) relStart += 1440;
  let pDur = pe - ps;
  if (pDur <= 0) pDur += 1440;

  if (relStart < 0 || relStart > span) return null;
  const leftPct = Math.max(0, Math.min(98, (relStart / span) * 100));
  const widthPct = Math.max(3, Math.min(100 - leftPct, (pDur / span) * 100));
  return { left: `${leftPct.toFixed(1)}%`, width: `${widthPct.toFixed(1)}%` };
}

export function DayView({
  professionals,
  selectedPro,
  selectedDate,
  viewScope,
  unitFilter,
  netVieFilter,
  onChangeDate,
  onSelectPro,
}: DayViewProps) {
  const todayKey = getTodayKey();
  const isToday = selectedDate === todayKey;

  const entry: DayEntry | undefined = selectedPro?.entries[selectedDate];

  // Coéquipiers + vacataires affectés + titulaires absents/grisés sur la même unité ce jour-là
  const teammates = useMemo(() => {
    if (!selectedPro || !entry) return [];
    const targetUnit = entry.unit || selectedPro.defaultUnit;
    if (targetUnit === 'VAC') return [];
    return professionals
      .filter((p) => p.id !== selectedPro.id)
      .map((p) => ({ pro: p, dayEntry: p.entries[selectedDate] }))
      .filter(
        (item): item is { pro: Professional; dayEntry: DayEntry } =>
          Boolean(item.dayEntry) &&
          item.dayEntry.unit === targetUnit &&
          (item.dayEntry.category === 'work' || item.dayEntry.category === 'training' || Boolean(item.dayEntry.isGreyedOut))
      )
      .sort((a, b) => {
        // Actifs d'abord, puis vacataires actifs, puis titulaires grisés en bas
        const ag = a.dayEntry.isGreyedOut ? 2 : a.pro.isVacataire ? 1 : 0;
        const bg = b.dayEntry.isGreyedOut ? 2 : b.pro.isVacataire ? 1 : 0;
        if (ag !== bg) return ag - bg;
        const ga = a.dayEntry.netVieGroup ?? 'Z';
        const gb = b.dayEntry.netVieGroup ?? 'Z';
        if (ga !== gb) return ga.localeCompare(gb);
        return (a.dayEntry.startTime ?? '').localeCompare(b.dayEntry.startTime ?? '');
      });
  }, [professionals, selectedPro, entry, selectedDate]);

  const equityStats = useMemo(
    () => (selectedPro ? computeSixWeekEquityStats(selectedPro, selectedDate) : null),
    [selectedPro, selectedDate]
  );

  // Prochains repères : demain + prochain RH / NT / CP
  const landmarks = useMemo(() => {
    if (!selectedPro) return { tomorrow: undefined, nextRestKey: null as string | null, nextRestEntry: undefined };
    const tomorrowKey = addDays(selectedDate, 1);
    const tomorrow = selectedPro.entries[tomorrowKey];

    let nextRestKey: string | null = null;
    let nextRestEntry: DayEntry | undefined;
    for (let i = 1; i <= 21; i++) {
      const k = addDays(selectedDate, i);
      const e = selectedPro.entries[k];
      if (e && (e.category === 'rest' || e.category === 'leave')) {
        nextRestKey = k;
        nextRestEntry = e;
        break;
      }
    }
    return { tomorrow, nextRestKey, nextRestEntry };
  }, [selectedPro, selectedDate]);

  // Groupes équipe par unité (incluant vacataires actifs et titulaires absents en gris)
  const teamGroups = useMemo(() => {
    const map = new Map<UnitId, Array<{ pro: Professional; dayEntry: DayEntry }>>();
    for (const pro of professionals) {
      const e = pro.entries[selectedDate];
      if (!e) continue;
      const isVisible = e.category === 'work' || e.category === 'training' || Boolean(e.isGreyedOut);
      if (!isVisible) continue;

      if (unitFilter === 'VAC') {
        if (!pro.isVacataire && pro.defaultUnit !== 'VAC') continue;
      } else if (unitFilter !== 'ALL') {
        if (e.unit !== unitFilter) continue;
      }

      if (netVieFilter !== 'ALL' && e.netVieGroup !== netVieFilter) continue;

      const groupKey: UnitId = unitFilter === 'VAC' ? 'VAC' : e.unit;
      const list = map.get(groupKey) ?? [];
      list.push({ pro, dayEntry: e });
      map.set(groupKey, list);
    }

    const keys = Array.from(map.keys()).sort((a, b) => {
      const ia = UNIT_SHORT_ORDER.indexOf(a);
      const ib = UNIT_SHORT_ORDER.indexOf(b);
      if (ia >= 0 && ib >= 0) return ia - ib;
      if (ia >= 0) return -1;
      if (ib >= 0) return 1;
      return a.localeCompare(b);
    });

    return keys.map((unit) => ({
      unit,
      items: (map.get(unit) ?? []).sort((a, b) => {
        const ag = a.dayEntry.isGreyedOut ? 2 : a.pro.isVacataire ? 1 : 0;
        const bg = b.dayEntry.isGreyedOut ? 2 : b.pro.isVacataire ? 1 : 0;
        if (ag !== bg) return ag - bg;
        const ga = a.dayEntry.netVieGroup ?? 'Z';
        const gb = b.dayEntry.netVieGroup ?? 'Z';
        if (ga !== gb) return ga.localeCompare(gb);
        return (a.dayEntry.startTime ?? '').localeCompare(b.dayEntry.startTime ?? '');
      }),
    }));
  }, [professionals, selectedDate, unitFilter, netVieFilter]);

  const dateNav = (
    <div className="period-nav glass-panel">
      <button
        type="button"
        className="nav-arrow-btn pressable pressable-hover"
        onClick={() => onChangeDate(addDays(selectedDate, -1))}
        aria-label="Jour précédent"
      >
        <ChevronLeft size={19} />
      </button>
      <div className="period-nav-center">
        <span className="period-nav-title">{formatDayLong(selectedDate)}</span>
        {!isToday && (
          <button
            type="button"
            className="period-today-link pressable"
            onClick={() => onChangeDate(todayKey)}
          >
            Revenir à aujourd’hui
          </button>
        )}
      </div>
      <button
        type="button"
        className="nav-arrow-btn pressable pressable-hover"
        onClick={() => onChangeDate(addDays(selectedDate, 1))}
        aria-label="Jour suivant"
      >
        <ChevronRight size={19} />
      </button>
    </div>
  );

  // Mode Toute l'équipe
  if (viewScope === 'team') {
    const totalPresent = teamGroups.reduce((acc, g) => acc + g.items.length, 0);
    return (
      <div className="view-stack">
        {dateNav}
        <div className="glass-card section-card">
          <div className="section-header">
            <h2 className="section-title">
              <Users size={16} />
              {unitFilter === 'VAC' ? 'Vacataires / Remplacements' : 'Équipe présente'}
            </h2>
            <span className="section-count tabular-nums">
              {totalPresent} pro{totalPresent > 1 ? 's' : ''}
            </span>
          </div>
          {teamGroups.length === 0 ? (
            <div className="empty-state">
              <span style={{ fontWeight: 700 }}>Aucun professionnel présent pour ce filtre.</span>
              <span style={{ fontSize: 12.5 }}>Essayez un autre jour ou retirez le filtre Unité / Pause A-B.</span>
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
              {teamGroups.map(({ unit, items }) => (
                <div key={unit} style={{ display: 'flex', flexDirection: 'column', gap: 7 }}>
                  <div className="section-header">
                    <div style={{ display: 'flex', alignItems: 'center', gap: 7 }}>
                      <UnitBadge unit={unit} />
                      <span style={{ fontSize: 13, fontWeight: 700, color: 'var(--ink-secondary)' }}>
                        {UNIT_LABELS[unit] ?? unit}
                      </span>
                    </div>
                    <span className="section-count tabular-nums">
                      {items.filter((i) => i.dayEntry.netVieGroup === 'A').length > 0 &&
                        `${items.filter((i) => i.dayEntry.netVieGroup === 'A').length} A`}
                      {items.filter((i) => i.dayEntry.netVieGroup === 'A').length > 0 &&
                        items.filter((i) => i.dayEntry.netVieGroup === 'B').length > 0 && ' · '}
                      {items.filter((i) => i.dayEntry.netVieGroup === 'B').length > 0 &&
                        `${items.filter((i) => i.dayEntry.netVieGroup === 'B').length} B`}
                    </span>
                  </div>
                  <div className="mate-list">
                    {items.map(({ pro, dayEntry }) => (
                      <button
                        key={pro.id}
                        type="button"
                        className={`mate-row pressable pressable-hover ${dayEntry.isGreyedOut ? 'greyed' : ''}`}
                        onClick={() => onSelectPro(pro.id)}
                      >
                        <div className="mate-info">
                          <div className="mate-name-line">
                            <span className="mate-name">{pro.fullName}</span>
                            <ShiftCodePill code={dayEntry.shiftCode} />
                            <NetVieBadge group={dayEntry.netVieGroup} withLabel={false} />
                            {pro.isVacataire && <VacataireBadge />}
                            {unitFilter === 'VAC' && dayEntry.unit !== 'VAC' && (
                              <UnitBadge unit={dayEntry.unit} />
                            )}
                            {dayEntry.isGreyedOut && dayEntry.motifLabel && (
                              <span className="greyed-motif-pill">{dayEntry.motifLabel}</span>
                            )}
                            {!dayEntry.isGreyedOut && dayEntry.replacementReason && (
                              <span className="replacement-reason-pill">Rempl. : {dayEntry.replacementReason}</span>
                            )}
                          </div>
                          <span className="mate-role" style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                            <span>{pro.role}</span>
                            {pro.distribMedocs && !dayEntry.isGreyedOut && <MedocBadge />}
                          </span>
                        </div>
                        <div className="mate-right tabular-nums">
                          <span className="mate-time">
                            {dayEntry.startTime && dayEntry.endTime
                              ? `${dayEntry.startTime} – ${dayEntry.endTime}`
                              : dayEntry.shiftCode}
                          </span>
                          {dayEntry.isGreyedOut ? (
                            <span className="mate-pause">Remplacé / Absent</span>
                          ) : (
                            dayEntry.pauseStart && dayEntry.pauseEnd && (
                              <span className="mate-pause">
                                Pause {dayEntry.pauseStart}–{dayEntry.pauseEnd}
                              </span>
                            )
                          )}
                        </div>
                      </button>
                    ))}
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    );
  }

  // Mode Vue Pro
  if (!selectedPro) {
    return (
      <div className="view-stack">
        {dateNav}
        <div className="glass-card empty-state">
          <Users size={28} />
          <strong>Sélectionnez un professionnel</strong>
          <span>Utilisez la barre de recherche ci-dessus pour afficher votre planning.</span>
        </div>
      </div>
    );
  }

  const isWork = entry && !entry.isGreyedOut && (entry.category === 'work' || entry.category === 'training');
  const isGreyed = Boolean(entry?.isGreyedOut);
  const toneClass = isGreyed
    ? 'tone-greyed'
    : entry?.category === 'rest'
    ? 'tone-rest'
    : entry?.category === 'leave'
    ? 'tone-leave'
    : entry?.category === 'absence' || entry?.category === 'vacant'
    ? 'tone-absence'
    : '';
  const pauseSlice = entry ? getPauseSliceStyle(entry) : null;

  return (
    <div className="view-stack">
      {dateNav}

      {/* Hero Liquid Glass Card */}
      <article className={`glass-card-strong hero-card ${toneClass}`}>
        <div className="hero-header">
          <div>
            <h2 className="hero-pro-name">{selectedPro.fullName}</h2>
            <div className="hero-pro-role" style={{ display: 'flex', alignItems: 'center', flexWrap: 'wrap', gap: 6, marginTop: 4 }}>
              <span>{selectedPro.role}</span>
              {selectedPro.isVacataire && <VacataireBadge />}
              {selectedPro.distribMedocs && <MedocBadge />}
            </div>
          </div>
          <UnitBadge unit={entry?.unit || selectedPro.defaultUnit} />
        </div>

        {!entry ? (
          <div className="hero-time-block">
            <span className="hero-status-label" style={{ color: 'var(--ink-muted)' }}>
              {selectedPro.isVacataire ? 'Aucun remplacement prévu' : 'Non renseigné'}
            </span>
            <div className="hero-time-range" style={{ fontSize: 28 }}>
              Aucune entrée
            </div>
            <div className="hero-time-sub">Pas de poste renseigné pour cette date dans le planning.</div>
          </div>
        ) : isGreyed ? (
          <div className="hero-time-block">
            <div style={{ display: 'flex', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
              <ShiftCodePill code={entry.shiftCode} />
              <span className="greyed-motif-pill">{entry.motifLabel || entry.label}</span>
            </div>
            <div className="hero-time-range tabular-nums">
              {entry.startTime && entry.endTime ? (
                <>
                  {entry.startTime} <span style={{ opacity: 0.45, fontWeight: 600 }}>—</span> {entry.endTime}
                </>
              ) : (
                entry.label
              )}
            </div>
            <div className="hero-time-sub">
              Horaire initial conservé (affiché en gris) — {entry.motifLabel || entry.label}
              {entry.pauseStart && entry.pauseEnd ? ` · Pause prévue ${entry.pauseStart}–${entry.pauseEnd}` : ''}
            </div>
            {entry.note && (
              <div className="note-strip" style={{ marginTop: 8 }}>
                <FileText size={15} style={{ flexShrink: 0 }} />
                <span>{entry.note}</span>
              </div>
            )}
          </div>
        ) : isWork ? (
          <>
            <div className="hero-time-block">
              <div style={{ display: 'flex', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
                <ShiftCodePill code={entry.shiftCode} />
                {entry.replacementReason && (
                  <span className="replacement-reason-pill">Rempl. : {entry.replacementReason}</span>
                )}
                <span className="hero-status-label">
                  {entry.category === 'training' ? 'Formation' : entry.label}
                </span>
              </div>
              <div className="hero-time-range tabular-nums">
                {entry.startTime && entry.endTime ? (
                  <>
                    {entry.startTime} <span style={{ opacity: 0.45, fontWeight: 600 }}>—</span> {entry.endTime}
                  </>
                ) : (
                  entry.shiftCode
                )}
              </div>
              <div className="hero-time-sub tabular-nums">
                <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                  <Clock size={14} />
                  {entry.netHours > 0 ? `${formatHoursFR(entry.netHours)} net` : entry.label}
                </span>
                {entry.grossHours > 0 && entry.grossHours !== entry.netHours && (
                  <span style={{ opacity: 0.72 }}>· {formatHoursFR(entry.grossHours)} d’amplitude</span>
                )}
              </div>
            </div>

            {/* Mention A / B (Col D : Pause / NetVie) */}
            {entry.netVieGroup && (
              <div className={`netvie-highlight ${entry.netVieGroup === 'B' ? 'group-b' : 'group-a'}`}>
                <div className="netvie-highlight-text">
                  <span className="netvie-highlight-title">
                    {entry.baseShiftCode || entry.shiftCode} · Mention {entry.netVieGroup} (Pause / NetVie)
                  </span>
                  <span className="netvie-highlight-sub">
                    {UNIT_LABELS[entry.unit] ?? entry.unit} — Groupe {entry.netVieGroup} (prise en charge résidents)
                  </span>
                </div>
                <div className="netvie-letter-orb" aria-label={`Groupe ${entry.netVieGroup}`}>
                  {entry.netVieGroup}
                </div>
              </div>
            )}

            {/* Heure de pause associée */}
            {entry.pauseStart && entry.pauseEnd && (
              <div className="pause-box">
                <div className="pause-box-left">
                  <div className="pause-icon-circle" aria-hidden="true">
                    <Coffee size={18} />
                  </div>
                  <div>
                    <div className="pause-label">Pause associée</div>
                    <div className="pause-time tabular-nums">
                      {entry.pauseStart} – {entry.pauseEnd}
                    </div>
                  </div>
                </div>
                <div className="pause-meta">
                  {entry.pauseMinutes && (
                    <span className="pause-duration-pill tabular-nums">{entry.pauseMinutes} min</span>
                  )}
                  {entry.isReplacement && (
                    <span className="pause-stagger-note">Remplacement {entry.unit}</span>
                  )}
                </div>
              </div>
            )}

            {/* Frise horaire visuelle */}
            {entry.startTime && entry.endTime && (
              <div className="timeline-bar-wrap" aria-hidden="true">
                <div className="timeline-track">
                  <div className="timeline-fill" />
                  {pauseSlice && <div className="timeline-pause-slice" style={pauseSlice} />}
                </div>
                <div className="timeline-labels tabular-nums">
                  <span>Début {entry.startTime}</span>
                  {entry.pauseStart && <span style={{ color: '#b45309' }}>Pause {entry.pauseStart}</span>}
                  <span>Fin {entry.endTime}</span>
                </div>
              </div>
            )}

            {/* Pause + équité cycle 6 semaines */}
            {equityStats && (equityStats.countA > 0 || equityStats.countB > 0) && (
              <div className="equity-strip tabular-nums">
                <span>Cycle 6 sem. · Sem. {equityStats.cycleWeek}/6</span>
                <span>
                  <span style={{ color: 'var(--group-a-ink)' }}>{equityStats.percentA}% A</span>
                  {' · '}
                  <span style={{ color: 'var(--group-b-ink)' }}>{equityStats.percentB}% B</span>
                </span>
              </div>
            )}

            {entry.note && (
              <div className="note-strip">
                <FileText size={15} style={{ flexShrink: 0, marginTop: 1 }} />
                <span>{entry.note}</span>
              </div>
            )}
          </>
        ) : (
          <div className="hero-time-block">
            <span
              className="hero-status-label"
              style={{
                color:
                  entry.category === 'rest'
                    ? 'var(--status-rest)'
                    : entry.category === 'leave'
                    ? 'var(--status-leave)'
                    : 'var(--status-absence)',
              }}
            >
              {entry.shiftCode}
            </span>
            <div className="hero-time-range" style={{ fontSize: 30 }}>
              {entry.label}
            </div>
            <div className="hero-time-sub">
              {entry.category === 'rest'
                ? 'Temps de repos / non travaillé.'
                : entry.category === 'vacant'
                ? 'Poste vacant signalé dans le planning.'
                : 'Absence enregistrée dans le planning.'}
            </div>
            {/* Pause + équité cycle 6 semaines */}
            {equityStats && (equityStats.countA > 0 || equityStats.countB > 0) && (
              <div className="equity-strip tabular-nums">
                <span>Cycle 6 sem. · Sem. {equityStats.cycleWeek}/6</span>
                <span>
                  <span style={{ color: 'var(--group-a-ink)' }}>{equityStats.percentA}% A</span>
                  {' · '}
                  <span style={{ color: 'var(--group-b-ink)' }}>{equityStats.percentB}% B</span>
                </span>
              </div>
            )}

            {entry.note && (
              <div className="note-strip" style={{ marginTop: 8 }}>
                <FileText size={15} style={{ flexShrink: 0 }} />
                <span>{entry.note}</span>
              </div>
            )}
          </div>
        )}
      </article>

      {/* Coéquipiers, vacataires & titulaires absents (grisés) sur la même unité */}
      {(isWork || isGreyed) && teammates.length > 0 && (
        <section className="glass-card section-card">
          <div className="section-header">
            <h3 className="section-title">
              <Users size={15} />
              Équipe sur {UNIT_LABELS[entry!.unit] ?? entry!.unit}
            </h3>
            <span className="section-count tabular-nums">
              {teammates.filter((t) => !t.dayEntry.isGreyedOut).length} actif
              {teammates.filter((t) => !t.dayEntry.isGreyedOut).length > 1 ? 's' : ''}
              {teammates.some((t) => t.dayEntry.isGreyedOut)
                ? ` · ${teammates.filter((t) => t.dayEntry.isGreyedOut).length} remplacé(s)`
                : ''}
            </span>
          </div>
          <div className="mate-list">
            {teammates.map(({ pro, dayEntry }) => (
              <button
                key={pro.id}
                type="button"
                className={`mate-row pressable pressable-hover ${dayEntry.isGreyedOut ? 'greyed' : ''}`}
                onClick={() => onSelectPro(pro.id)}
              >
                <div className="mate-info">
                  <div className="mate-name-line">
                    <span className="mate-name">{pro.fullName}</span>
                    <ShiftCodePill code={dayEntry.shiftCode} />
                    <NetVieBadge group={dayEntry.netVieGroup} withLabel={false} />
                    {pro.isVacataire && <VacataireBadge />}
                    {dayEntry.isGreyedOut && dayEntry.motifLabel && (
                      <span className="greyed-motif-pill">{dayEntry.motifLabel}</span>
                    )}
                    {!dayEntry.isGreyedOut && dayEntry.replacementReason && (
                      <span className="replacement-reason-pill">Rempl. : {dayEntry.replacementReason}</span>
                    )}
                  </div>
                  <span className="mate-role" style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                    <span>{pro.role}</span>
                    {pro.distribMedocs && !dayEntry.isGreyedOut && <MedocBadge />}
                  </span>
                </div>
                <div className="mate-right tabular-nums">
                  <span className="mate-time">
                    {dayEntry.startTime && dayEntry.endTime
                      ? `${dayEntry.startTime} – ${dayEntry.endTime}`
                      : dayEntry.shiftCode}
                  </span>
                  {dayEntry.isGreyedOut ? (
                    <span className="mate-pause">Absent / Remplacé</span>
                  ) : (
                    dayEntry.pauseStart && dayEntry.pauseEnd && (
                      <span className="mate-pause">
                        Pause {dayEntry.pauseStart}–{dayEntry.pauseEnd}
                      </span>
                    )
                  )}
                </div>
              </button>
            ))}
          </div>
        </section>
      )}

      {/* Prochains repères */}
      <section className="glass-card section-card">
        <div className="section-header">
          <h3 className="section-title">
            <Sparkles size={15} />
            Prochains repères
          </h3>
        </div>
        <div className="landmarks-grid">
          <button
            type="button"
            className="landmark-tile pressable pressable-hover"
            style={{ textAlign: 'left' }}
            onClick={() => onChangeDate(addDays(selectedDate, 1))}
          >
            <span className="landmark-kicker">Demain</span>
            <span className="landmark-val tabular-nums">
              {landmarks.tomorrow
                ? landmarks.tomorrow.startTime && landmarks.tomorrow.endTime
                  ? `${landmarks.tomorrow.shiftCode} · ${landmarks.tomorrow.startTime}`
                  : landmarks.tomorrow.label
                : 'Non renseigné'}
            </span>
            <span className="landmark-sub">
              {landmarks.tomorrow?.netVieGroup
                ? `${landmarks.tomorrow.unit} · Groupe ${landmarks.tomorrow.netVieGroup}`
                : landmarks.tomorrow?.pauseStart
                ? `Pause ${landmarks.tomorrow.pauseStart}`
                : formatDayCompact(addDays(selectedDate, 1))}
            </span>
          </button>

          <button
            type="button"
            className="landmark-tile pressable pressable-hover"
            style={{ textAlign: 'left' }}
            onClick={() => landmarks.nextRestKey && onChangeDate(landmarks.nextRestKey)}
            disabled={!landmarks.nextRestKey}
          >
            <span className="landmark-kicker">Prochain repos</span>
            <span className="landmark-val">
              {landmarks.nextRestKey ? formatDayCompact(landmarks.nextRestKey) : '—'}
            </span>
            <span className="landmark-sub">
              {landmarks.nextRestEntry ? landmarks.nextRestEntry.label : 'Aucun trouvé sur 21 j.'}
            </span>
          </button>
        </div>
      </section>
    </div>
  );
}
