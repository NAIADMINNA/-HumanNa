import type { ExcelEmployee, MatchedAttendanceRecord } from '../types/attendance';
import { formatDateKeyToThai, type PublicHoliday } from './adminSettings';
import { normalizeThaiName } from './thaiPdfDecoder';

export interface PlannedLeaveEntry {
  id: string;
  positionId: string;
  fullName: string;
  employmentType: string;
  positionTitle: string;
  reason: string;
  startDateKey: string; // YYYY-MM-DD (Gregorian)
  endDateKey: string; // YYYY-MM-DD (Gregorian)
  excludeWeekendsAndHolidays: boolean;
  note: string;
  createdAt: string;
}

const PLANNED_LEAVES_STORAGE_KEY = 'hr_attendance_planned_leaves_v1';

function normalizeId(raw: string | null | undefined): string {
  return String(raw ?? '')
    .trim()
    .replace(/\s+/g, '')
    .replace(/^0+(?=\d)/, '');
}

export function loadPlannedLeaves(): PlannedLeaveEntry[] {
  try {
    const raw = window.localStorage.getItem(PLANNED_LEAVES_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];
    return parsed
      .filter(
        (item): item is PlannedLeaveEntry =>
          Boolean(
            item &&
              typeof item === 'object' &&
              typeof (item as PlannedLeaveEntry).id === 'string' &&
              typeof (item as PlannedLeaveEntry).fullName === 'string' &&
              typeof (item as PlannedLeaveEntry).startDateKey === 'string' &&
              typeof (item as PlannedLeaveEntry).endDateKey === 'string' &&
              typeof (item as PlannedLeaveEntry).reason === 'string'
          )
      )
      .sort((a, b) => b.startDateKey.localeCompare(a.startDateKey));
  } catch {
    return [];
  }
}

export function savePlannedLeaves(entries: PlannedLeaveEntry[]): void {
  try {
    const sorted = [...entries].sort((a, b) =>
      b.startDateKey.localeCompare(a.startDateKey)
    );
    window.localStorage.setItem(
      PLANNED_LEAVES_STORAGE_KEY,
      JSON.stringify(sorted)
    );
  } catch {
    // Ignore storage quota errors
  }
}

export function getTodayDateKey(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function parseDateKeyUTC(dateKey: string): Date | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateKey.trim());
  if (!m) return null;
  const dt = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  return Number.isNaN(dt.getTime()) ? null : dt;
}

function formatDateKeyUTC(dt: Date): string {
  const y = dt.getUTCFullYear();
  const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const d = String(dt.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

/**
 * Expand a planned leave entry into exact YYYY-MM-DD dates.
 * Automatically skips Saturdays, Sundays, and configured public holidays when enabled.
 */
export function expandPlannedLeaveWorkdays(
  entry: Pick<
    PlannedLeaveEntry,
    'startDateKey' | 'endDateKey' | 'excludeWeekendsAndHolidays'
  >,
  holidays: PublicHoliday[] = []
): string[] {
  const start = parseDateKeyUTC(entry.startDateKey);
  const end = parseDateKeyUTC(entry.endDateKey || entry.startDateKey);
  if (!start || !end) return [];

  const from = start.getTime() <= end.getTime() ? start : end;
  const to = start.getTime() <= end.getTime() ? end : start;

  const holidaySet = new Set(holidays.map((h) => h.dateKey));
  const dates: string[] = [];

  // Guard max 366 days per entry to avoid accidental infinite loops
  const cursor = new Date(from.getTime());
  for (let i = 0; i < 366 && cursor.getTime() <= to.getTime(); i++) {
    const key = formatDateKeyUTC(cursor);
    const dayOfWeek = cursor.getUTCDay(); // 0 = Sun, 6 = Sat
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;
    const isHoliday = holidaySet.has(key);

    if (!entry.excludeWeekendsAndHolidays || (!isWeekend && !isHoliday)) {
      dates.push(key);
    }
    cursor.setUTCDate(cursor.getUTCDate() + 1);
  }

  return dates;
}

export function formatThaiDateRange(
  startDateKey: string,
  endDateKey: string
): string {
  const startLabel = formatDateKeyToThai(startDateKey);
  if (!endDateKey || endDateKey === startDateKey) {
    return startLabel;
  }
  return `${startLabel} – ${formatDateKeyToThai(endDateKey)}`;
}

export function formatPlannedLeaveRemark(entry: PlannedLeaveEntry): string {
  const reason = entry.reason.trim();
  const note = entry.note.trim();
  if (!note) return reason;
  return `${reason} (${note})`;
}

export function doesPlannedLeaveMatchEmployee(
  entry: Pick<PlannedLeaveEntry, 'positionId' | 'fullName'>,
  employee: { positionId?: string; resolvedId?: string; fullName: string }
): boolean {
  const entryPosId = normalizeId(entry.positionId);
  const empPosId = normalizeId(employee.positionId);
  const empResId = normalizeId(employee.resolvedId);
  if (entryPosId && (entryPosId === empPosId || entryPosId === empResId)) {
    return true;
  }
  const entryName = normalizeThaiName(entry.fullName);
  const empName = normalizeThaiName(employee.fullName);
  return Boolean(entryName && empName && entryName === empName);
}

export function findPlannedLeaveForEmployeeOnDate(
  entries: PlannedLeaveEntry[],
  employee: { positionId?: string; resolvedId?: string; fullName: string },
  dateKey: string,
  holidays: PublicHoliday[] = []
): PlannedLeaveEntry | null {
  if (!dateKey || entries.length === 0) return null;

  for (const entry of entries) {
    if (dateKey < entry.startDateKey || dateKey > entry.endDateKey) continue;
    if (!doesPlannedLeaveMatchEmployee(entry, employee)) continue;
    const workdays = expandPlannedLeaveWorkdays(entry, holidays);
    if (workdays.includes(dateKey)) {
      return entry;
    }
  }
  return null;
}

/**
 * Compute remarks keyed by "row-${emp.rowIndex}" for unscanned employees on a given date
 * using the Planned Leave Registry (never overrides an already entered remark or an employee who actually scanned in).
 */
export function applyPlannedLeavesToMatchedRecords(params: {
  records: MatchedAttendanceRecord[];
  plannedLeaves: PlannedLeaveEntry[];
  dateKey: string;
  holidays: PublicHoliday[];
}): {
  records: MatchedAttendanceRecord[];
  autoFilledRemarksByRowKey: Record<string, string>;
  autoFilledCount: number;
  conflictNames: string[];
} {
  const { records, plannedLeaves, dateKey, holidays } = params;
  if (!dateKey || plannedLeaves.length === 0) {
    return {
      records,
      autoFilledRemarksByRowKey: {},
      autoFilledCount: 0,
      conflictNames: [],
    };
  }

  const autoFilledRemarksByRowKey: Record<string, string> = {};
  const conflictNames: string[] = [];
  let autoFilledCount = 0;

  const updated = records.map((rec) => {
    const matchedPlan = findPlannedLeaveForEmployeeOnDate(
      plannedLeaves,
      {
        positionId: rec.employee.positionId,
        resolvedId: rec.resolvedId,
        fullName: rec.employee.fullName,
      },
      dateKey,
      holidays
    );
    if (!matchedPlan) return rec;

    // If employee actually scanned in during morning, keep actual scan time & report conflict
    if (rec.firstTime) {
      conflictNames.push(`${rec.employee.fullName} (แผน: ${matchedPlan.reason})`);
      return rec;
    }

    // Only auto-fill when remark is still empty and status is missing/unscanned
    const isMissingScan =
      rec.status === 'no_scan' ||
      rec.status === 'incomplete_scan' ||
      rec.status === 'not_in_pdf';
    if (isMissingScan && !rec.remark.trim()) {
      const remarkText = formatPlannedLeaveRemark(matchedPlan);
      autoFilledRemarksByRowKey[`row-${rec.employee.rowIndex}`] = remarkText;
      autoFilledCount++;
      return {
        ...rec,
        remark: remarkText,
      };
    }

    return rec;
  });

  return {
    records: updated,
    autoFilledRemarksByRowKey,
    autoFilledCount,
    conflictNames,
  };
}

export interface PlannedLeaveScanConflict {
  employeeName: string;
  firstTime: string;
  plannedReason: string;
  plannedDateRange: string;
}

export function detectPlannedLeaveScanConflicts(
  entries: PlannedLeaveEntry[],
  records: MatchedAttendanceRecord[],
  dateKey: string,
  holidays: PublicHoliday[] = []
): PlannedLeaveScanConflict[] {
  if (!dateKey || entries.length === 0 || records.length === 0) return [];
  const conflicts: PlannedLeaveScanConflict[] = [];

  for (const rec of records) {
    if (!rec.firstTime) continue;
    const plan = findPlannedLeaveForEmployeeOnDate(
      entries,
      {
        positionId: rec.employee.positionId,
        resolvedId: rec.resolvedId,
        fullName: rec.employee.fullName,
      },
      dateKey,
      holidays
    );
    if (plan) {
      conflicts.push({
        employeeName: rec.employee.fullName,
        firstTime: rec.firstTime,
        plannedReason: plan.reason,
        plannedDateRange: formatThaiDateRange(plan.startDateKey, plan.endDateKey),
      });
    }
  }
  return conflicts;
}

export function buildPlannedRemarksForUnscannedRoster(params: {
  roster: ExcelEmployee[];
  plannedLeaves: PlannedLeaveEntry[];
  dateKey: string;
  holidays: PublicHoliday[];
  scannedEmployeeKeys: Set<string>;
  existingRemarks: Record<string, string>;
}): Record<string, string> {
  const {
    roster,
    plannedLeaves,
    dateKey,
    holidays,
    scannedEmployeeKeys,
    existingRemarks,
  } = params;

  if (!dateKey || plannedLeaves.length === 0) return existingRemarks;

  const merged: Record<string, string> = { ...existingRemarks };
  for (const emp of roster) {
    const rowKey = `row-${emp.rowIndex}`;
    if (merged[rowKey]?.trim()) continue;
    if (scannedEmployeeKeys.has(rowKey)) continue;

    const plan = findPlannedLeaveForEmployeeOnDate(
      plannedLeaves,
      { positionId: emp.positionId, fullName: emp.fullName },
      dateKey,
      holidays
    );
    if (plan) {
      merged[rowKey] = formatPlannedLeaveRemark(plan);
    }
  }

  return merged;
}
