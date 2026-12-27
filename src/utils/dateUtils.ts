/**
 * Utilitaires de dates STRICTEMENT en temps local (jamais .toISOString().slice(0,10)
 * afin d'éviter le décalage d'un jour en UTC+1 / UTC+2 à minuit).
 */

export const MONTHS_FR = [
  'Janvier',
  'Février',
  'Mars',
  'Avril',
  'Mai',
  'Juin',
  'Juillet',
  'Août',
  'Septembre',
  'Octobre',
  'Novembre',
  'Décembre',
] as const;

export const MONTHS_SHORT_FR = [
  'janv.',
  'févr.',
  'mars',
  'avr.',
  'mai',
  'juin',
  'juil.',
  'août',
  'sept.',
  'oct.',
  'nov.',
  'déc.',
] as const;

export const WEEKDAYS_FR = ['Dimanche', 'Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi'] as const;

export const WEEKDAYS_SHORT_FR = ['Dim.', 'Lun.', 'Mar.', 'Mer.', 'Jeu.', 'Ven.', 'Sam.'] as const;

/** Lundi -> Dimanche pour les grilles */
export const WEEKDAYS_MONDAY_FIRST_SHORT = ['Lun', 'Mar', 'Mer', 'Jeu', 'Ven', 'Sam', 'Dim'] as const;

export function toDateKey(date: Date): string {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  const d = String(date.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function fromDateKey(key: string): Date {
  const [y, m, d] = key.split('-').map(Number);
  return new Date(y, (m || 1) - 1, d || 1, 12, 0, 0, 0);
}

export function addDays(dateKey: string, delta: number): string {
  const dt = fromDateKey(dateKey);
  dt.setDate(dt.getDate() + delta);
  return toDateKey(dt);
}

export function addMonths(year: number, month: number, delta: number): { year: number; month: number } {
  const d = new Date(year, month - 1 + delta, 1, 12, 0, 0, 0);
  return { year: d.getFullYear(), month: d.getMonth() + 1 };
}

export function getTodayKey(): string {
  return toDateKey(new Date());
}

export function getDaysInMonth(year: number, month: number): number {
  return new Date(year, month, 0).getDate();
}

/** Retourne la clé YYYY-MM-DD du lundi de la semaine contenant dateKey */
export function getWeekStartKey(dateKey: string): string {
  const dt = fromDateKey(dateKey);
  const day = dt.getDay(); // 0=dim, 1=lun...
  const diffToMonday = day === 0 ? -6 : 1 - day;
  dt.setDate(dt.getDate() + diffToMonday);
  return toDateKey(dt);
}

/** Retourne les 7 clés YYYY-MM-DD du lundi au dimanche */
export function getWeekKeys(dateKey: string): string[] {
  const start = getWeekStartKey(dateKey);
  return Array.from({ length: 7 }, (_, i) => addDays(start, i));
}

/** Numéro de semaine ISO-8601 */
export function getIsoWeekNumber(dateKey: string): number {
  const dt = fromDateKey(dateKey);
  const target = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
  const dayNr = (target.getDay() + 6) % 7;
  target.setDate(target.getDate() - dayNr + 3);
  const firstThursday = new Date(target.getFullYear(), 0, 4);
  const firstDayNr = (firstThursday.getDay() + 6) % 7;
  firstThursday.setDate(firstThursday.getDate() - firstDayNr + 3);
  const weekNumber = 1 + Math.round((target.getTime() - firstThursday.getTime()) / (7 * 86400000));
  return weekNumber;
}

export function isWeekend(dateKey: string): boolean {
  const day = fromDateKey(dateKey).getDay();
  return day === 0 || day === 6;
}

export function formatDayLong(dateKey: string): string {
  const dt = fromDateKey(dateKey);
  return `${WEEKDAYS_FR[dt.getDay()]} ${dt.getDate()} ${MONTHS_FR[dt.getMonth()].toLowerCase()}`;
}

export function formatDayCompact(dateKey: string): string {
  const dt = fromDateKey(dateKey);
  return `${WEEKDAYS_SHORT_FR[dt.getDay()]} ${dt.getDate()} ${MONTHS_SHORT_FR[dt.getMonth()]}`;
}

export function formatWeekRange(weekStartKey: string): string {
  const endKey = addDays(weekStartKey, 6);
  const s = fromDateKey(weekStartKey);
  const e = fromDateKey(endKey);
  const weekNum = getIsoWeekNumber(weekStartKey);
  if (s.getMonth() === e.getMonth()) {
    return `Sem. ${weekNum} · ${s.getDate()} – ${e.getDate()} ${MONTHS_SHORT_FR[s.getMonth()]}`;
  }
  return `Sem. ${weekNum} · ${s.getDate()} ${MONTHS_SHORT_FR[s.getMonth()]} – ${e.getDate()} ${MONTHS_SHORT_FR[e.getMonth()]}`;
}

export function formatHoursFR(hours: number): string {
  if (!Number.isFinite(hours) || hours <= 0) return '0h00';
  const whole = Math.floor(hours + 1e-6);
  const mins = Math.round((hours - whole) * 60);
  if (mins === 60) {
    return `${whole + 1}h00`;
  }
  return `${whole}h${String(mins).padStart(2, '0')}`;
}

export function formatTimeMinutes(totalMinutes: number): string {
  const wrapped = ((totalMinutes % 1440) + 1440) % 1440;
  const h = Math.floor(wrapped / 60);
  const m = wrapped % 60;
  return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}`;
}

export function parseTimeToMinutes(timeStr: string): number | null {
  const m = timeStr.trim().match(/^(\d{1,2})[hH:](\d{0,2})$/);
  if (!m) return null;
  const h = Number(m[1]);
  const min = m[2] ? Number(m[2]) : 0;
  if (h < 0 || h > 24 || min < 0 || min > 59) return null;
  return h * 60 + min;
}

export function shiftTimeRange(startTime: string, endTime: string, offsetMinutes: number): { start: string; end: string } {
  const s = parseTimeToMinutes(startTime);
  const e = parseTimeToMinutes(endTime);
  if (s === null || e === null) return { start: startTime, end: endTime };
  return {
    start: formatTimeMinutes(s + offsetMinutes),
    end: formatTimeMinutes(e + offsetMinutes),
  };
}

export function computeMonthGrid(year: number, month: number): Array<{ dateKey: string; inMonth: boolean }> {
  const first = new Date(year, month - 1, 1, 12, 0, 0, 0);
  const daysInMonth = getDaysInMonth(year, month);
  const firstWeekdayMon = (first.getDay() + 6) % 7; // 0=lun..6=dim
  const cells: Array<{ dateKey: string; inMonth: boolean }> = [];

  for (let i = firstWeekdayMon - 1; i >= 0; i--) {
    const dt = new Date(year, month - 1, -i, 12, 0, 0, 0);
    cells.push({ dateKey: toDateKey(dt), inMonth: false });
  }
  for (let d = 1; d <= daysInMonth; d++) {
    const dt = new Date(year, month - 1, d, 12, 0, 0, 0);
    cells.push({ dateKey: toDateKey(dt), inMonth: true });
  }
  while (cells.length % 7 !== 0) {
    const last = fromDateKey(cells[cells.length - 1].dateKey);
    last.setDate(last.getDate() + 1);
    cells.push({ dateKey: toDateKey(last), inMonth: false });
  }
  return cells;
}

export function normalizeText(str: string): string {
  return str
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
}
