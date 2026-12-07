import { formatThaiMonthLabel } from './dailyArchive';

export type WeekFilterValue = 'all' | 1 | 2 | 3 | 4 | 5;

export interface WeekOption {
  value: 1 | 2 | 3 | 4 | 5;
  label: string;
  shortLabel: string;
  dayRange: string;
}

export const WEEK_OPTIONS: WeekOption[] = [
  { value: 1, label: 'สัปดาห์ที่ 1', shortLabel: 'ส.1 (1–7)', dayRange: '1–7' },
  { value: 2, label: 'สัปดาห์ที่ 2', shortLabel: 'ส.2 (8–14)', dayRange: '8–14' },
  { value: 3, label: 'สัปดาห์ที่ 3', shortLabel: 'ส.3 (15–21)', dayRange: '15–21' },
  { value: 4, label: 'สัปดาห์ที่ 4', shortLabel: 'ส.4 (22–28)', dayRange: '22–28' },
  { value: 5, label: 'สัปดาห์ที่ 5', shortLabel: 'ส.5 (29–31)', dayRange: '29–31' },
];

export const THAI_WEEKDAY_HEADERS = ['อา', 'จ', 'อ', 'พ', 'พฤ', 'ศ', 'ส'] as const;

export function getMonthKeyFromDateKey(dateKey: string): string {
  const m = /^(\d{4}-\d{2})-\d{2}$/.exec(dateKey);
  return m ? m[1] : dateKey.slice(0, 7);
}

export function getDayOfMonthFromDateKey(dateKey: string): number {
  const m = /^\d{4}-\d{2}-(\d{2})$/.exec(dateKey);
  if (!m) return 1;
  return Number(m[1]) || 1;
}

export function getWeekOfMonthFromDateKey(dateKey: string): 1 | 2 | 3 | 4 | 5 {
  const day = getDayOfMonthFromDateKey(dateKey);
  if (day <= 7) return 1;
  if (day <= 14) return 2;
  if (day <= 21) return 3;
  if (day <= 28) return 4;
  return 5;
}

export function shiftMonthKey(monthKey: string, deltaMonths: number): string {
  const [yStr, mStr] = monthKey.split('-');
  const y = Number(yStr);
  const m = Number(mStr);
  if (!y || !m) return monthKey;
  const d = new Date(Date.UTC(y, m - 1 + deltaMonths, 1));
  const nextY = d.getUTCFullYear();
  const nextM = String(d.getUTCMonth() + 1).padStart(2, '0');
  return `${nextY}-${nextM}`;
}

export interface MonthCalendarCell {
  dateKey: string;
  day: number;
  weekday: number; // 0 = Sun ... 6 = Sat
  isWeekend: boolean;
  weekOfMonth: 1 | 2 | 3 | 4 | 5;
}

export function buildMonthCalendarGrid(
  monthKey: string
): Array<MonthCalendarCell | null> {
  const [yStr, mStr] = monthKey.split('-');
  const year = Number(yStr);
  const month = Number(mStr);
  if (!year || !month || month < 1 || month > 12) return [];

  const firstDayWeekday = new Date(Date.UTC(year, month - 1, 1)).getUTCDay();
  const daysInMonth = new Date(Date.UTC(year, month, 0)).getUTCDate();

  const cells: Array<MonthCalendarCell | null> = [];
  for (let i = 0; i < firstDayWeekday; i++) {
    cells.push(null);
  }

  for (let day = 1; day <= daysInMonth; day++) {
    const dd = String(day).padStart(2, '0');
    const mm = String(month).padStart(2, '0');
    const dateKey = `${year}-${mm}-${dd}`;
    const weekday = (firstDayWeekday + day - 1) % 7;
    cells.push({
      dateKey,
      day,
      weekday,
      isWeekend: weekday === 0 || weekday === 6,
      weekOfMonth: getWeekOfMonthFromDateKey(dateKey),
    });
  }

  // Pad trailing cells to complete the last week row
  while (cells.length % 7 !== 0) {
    cells.push(null);
  }

  return cells;
}

export function formatWeekFilterLabel(week: WeekFilterValue): string {
  if (week === 'all') return 'ทุกสัปดาห์';
  const found = WEEK_OPTIONS.find((w) => w.value === week);
  return found ? `${found.label} (วันที่ ${found.dayRange})` : 'ทุกสัปดาห์';
}

export function formatMonthWithCount(monthKey: string, count: number): string {
  return `${formatThaiMonthLabel(monthKey)} (${count} วัน)`;
}
