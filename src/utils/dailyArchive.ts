import type {
  AttendanceRules,
  AttendanceStatus,
  ExcelEmployee,
  MatchedAttendanceRecord,
} from '../types/attendance';
import { evaluateTimes } from './matcher';

export interface DailyEmployeeSnapshot {
  key: string;
  positionId: string;
  resolvedId: string;
  fullName: string;
  positionTitle: string;
  employmentType: string;
  firstTime: string | null;
  lastTime: string | null;
  workMinutes: number | null;
  lateMinutes: number;
  earlyLeaveMinutes: number;
  status: AttendanceStatus;
  remark: string;
}

export interface DailyAuditSnapshot {
  dateKey: string; // Sortable YYYY-MM-DD (Gregorian)
  rawDate: string; // e.g., "30/11/2026"
  thaiDateLabel: string; // e.g., "30/11/2569"
  monthKey: string; // e.g., "2026-11"
  savedAt: string; // ISO timestamp
  pdfFileName: string;
  totalExcel: number;
  totalPdf: number;
  onTime: number;
  late: number;
  earlyOut: number;
  incompleteScan: number;
  noScan: number;
  notInPdf: number;
  unresolvedCount: number; // no_scan / incomplete_scan / late without remark
  records: DailyEmployeeSnapshot[];
}

export interface EmployeeMonthlyRollup {
  key: string;
  positionId: string;
  fullName: string;
  positionTitle: string;
  employmentType: string;
  totalDaysTracked: number;
  onTimeDays: number;
  lateCount: number;
  totalLateMinutes: number;
  earlyOutCount: number;
  incompleteScanCount: number;
  noScanCount: number;
  explainedNoScanCount: number;
  notInPdfCount: number;
  dailyMap: Record<
    string,
    {
      status: AttendanceStatus;
      firstTime: string | null;
      lastTime: string | null;
      lateMinutes: number;
      remark: string;
    }
  >;
}

const ARCHIVE_STORAGE_KEY = 'hr_attendance_daily_archive_v1';
const MASTER_EXCEL_STORAGE_KEY = 'hr_attendance_master_excel_v1';
const ARCHIVE_CLEARED_KEY = 'hr_attendance_archive_cleared_by_admin_v1';

export function normalizeDateKey(rawDate: string): {
  dateKey: string;
  thaiDateLabel: string;
  monthKey: string;
} {
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(rawDate.trim());
  if (!m) {
    const today = new Date();
    const y = today.getFullYear();
    const mo = String(today.getMonth() + 1).padStart(2, '0');
    const d = String(today.getDate()).padStart(2, '0');
    return {
      dateKey: `${y}-${mo}-${d}`,
      thaiDateLabel: `${d}/${mo}/${y + 543}`,
      monthKey: `${y}-${mo}`,
    };
  }

  const dd = m[1].padStart(2, '0');
  const mm = m[2].padStart(2, '0');
  let year = Number(m[3]);
  // Convert Buddhist Era to Gregorian for sortable dateKey
  const gregorianYear = year > 2400 ? year - 543 : year;
  const buddhistYear = gregorianYear + 543;

  return {
    dateKey: `${gregorianYear}-${mm}-${dd}`,
    thaiDateLabel: `${dd}/${mm}/${buddhistYear}`,
    monthKey: `${gregorianYear}-${mm}`,
  };
}

export function formatThaiMonthLabel(monthKey: string): string {
  const THAI_MONTHS = [
    'มกราคม',
    'กุมภาพันธ์',
    'มีนาคม',
    'เมษายน',
    'พฤษภาคม',
    'มิถุนายน',
    'กรกฎาคม',
    'สิงหาคม',
    'กันยายน',
    'ตุลาคม',
    'พฤศจิกายน',
    'ธันวาคม',
  ];
  const m = /^(\d{4})-(\d{2})$/.exec(monthKey);
  if (!m) return monthKey;
  const yearBe = Number(m[1]) + 543;
  const monthIdx = Number(m[2]) - 1;
  return `${THAI_MONTHS[monthIdx] ?? m[2]} ${yearBe}`;
}

export function isRecordPendingAction(record: {
  status: AttendanceStatus;
  remark: string;
}): boolean {
  const needsReview =
    record.status === 'incomplete_scan' ||
    record.status === 'no_scan' ||
    record.status === 'late' ||
    record.status === 'early_out' ||
    record.status === 'late_and_early_out';
  return needsReview && !record.remark.trim();
}

export function buildDailySnapshot(
  rawDate: string,
  pdfFileName: string,
  totalPdf: number,
  records: MatchedAttendanceRecord[]
): DailyAuditSnapshot {
  const { dateKey, thaiDateLabel, monthKey } = normalizeDateKey(rawDate);

  let onTime = 0;
  let late = 0;
  let earlyOut = 0;
  let incompleteScan = 0;
  let noScan = 0;
  let notInPdf = 0;
  let unresolvedCount = 0;

  const compactRecords: DailyEmployeeSnapshot[] = records.map((r) => {
    switch (r.status) {
      case 'on_time':
        onTime++;
        break;
      case 'late':
        late++;
        break;
      case 'early_out':
        earlyOut++;
        break;
      case 'late_and_early_out':
        late++;
        earlyOut++;
        break;
      case 'incomplete_scan':
        incompleteScan++;
        break;
      case 'no_scan':
        noScan++;
        break;
      case 'not_in_pdf':
        notInPdf++;
        break;
    }

    if (isRecordPendingAction(r)) {
      unresolvedCount++;
    }

    return {
      key: r.key,
      positionId: r.employee.positionId,
      resolvedId: r.resolvedId,
      fullName: r.employee.fullName,
      positionTitle: r.employee.positionTitle,
      employmentType: r.employee.employmentType,
      firstTime: r.firstTime,
      lastTime: r.lastTime,
      workMinutes: r.workMinutes,
      lateMinutes: r.lateMinutes,
      earlyLeaveMinutes: r.earlyLeaveMinutes,
      status: r.status,
      remark: r.remark,
    };
  });

  return {
    dateKey,
    rawDate,
    thaiDateLabel,
    monthKey,
    savedAt: new Date().toISOString(),
    pdfFileName,
    totalExcel: records.length,
    totalPdf,
    onTime,
    late,
    earlyOut,
    incompleteScan,
    noScan,
    notInPdf,
    unresolvedCount,
    records: compactRecords,
  };
}

export function reevaluateDailySnapshot(
  snapshot: DailyAuditSnapshot,
  rules: AttendanceRules,
  excelEmployees?: ExcelEmployee[]
): DailyAuditSnapshot {
  let onTime = 0;
  let late = 0;
  let earlyOut = 0;
  let incompleteScan = 0;
  let noScan = 0;
  let notInPdf = 0;
  let unresolvedCount = 0;

  const empByName = new Map<string, ExcelEmployee>();
  const empById = new Map<string, ExcelEmployee>();
  if (excelEmployees) {
    for (const emp of excelEmployees) {
      if (emp.fullName) empByName.set(emp.fullName.trim(), emp);
      if (emp.positionId) empById.set(emp.positionId, emp);
    }
  }

  const updatedRecords: DailyEmployeeSnapshot[] = snapshot.records.map((rec) => {
    const hasPdfRecord = rec.status !== 'not_in_pdf';
    const ev = evaluateTimes(rec.firstTime, rec.lastTime, hasPdfRecord, rules);

    switch (ev.status) {
      case 'on_time':
        onTime++;
        break;
      case 'late':
        late++;
        break;
      case 'early_out':
        earlyOut++;
        break;
      case 'late_and_early_out':
        late++;
        earlyOut++;
        break;
      case 'incomplete_scan':
        incompleteScan++;
        break;
      case 'no_scan':
        noScan++;
        break;
      case 'not_in_pdf':
        notInPdf++;
        break;
    }

    if (isRecordPendingAction({ status: ev.status, remark: rec.remark })) {
      unresolvedCount++;
    }

    // Repair legacy cached snapshots where positionTitle accidentally held a numeric position ID
    let positionTitle = rec.positionTitle;
    let employmentType = rec.employmentType;
    if (
      excelEmployees &&
      (!positionTitle || /^\d+$/.test(positionTitle.trim()) || positionTitle === 'ไม่ระบุตำแหน่ง')
    ) {
      const matched =
        empByName.get(rec.fullName.trim()) ??
        (rec.positionId ? empById.get(rec.positionId) : undefined) ??
        (rec.resolvedId ? empById.get(rec.resolvedId) : undefined);
      if (matched) {
        positionTitle = matched.positionTitle;
        employmentType = matched.employmentType;
      }
    }

    return {
      ...rec,
      positionTitle,
      employmentType,
      workMinutes: ev.workMinutes,
      lateMinutes: ev.lateMinutes,
      earlyLeaveMinutes: ev.earlyLeaveMinutes,
      status: ev.status,
    };
  });

  return {
    ...snapshot,
    onTime,
    late,
    earlyOut,
    incompleteScan,
    noScan,
    notInPdf,
    unresolvedCount,
    records: updatedRecords,
  };
}

export function loadDailyArchive(): DailyAuditSnapshot[] {
  try {
    const raw = window.localStorage.getItem(ARCHIVE_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as DailyAuditSnapshot[];
    if (!Array.isArray(parsed)) return [];
    return parsed.sort((a, b) => a.dateKey.localeCompare(b.dateKey));
  } catch {
    return [];
  }
}

export function saveDailyArchive(snapshots: DailyAuditSnapshot[]): void {
  try {
    const sorted = [...snapshots].sort((a, b) =>
      a.dateKey.localeCompare(b.dateKey)
    );
    window.localStorage.setItem(ARCHIVE_STORAGE_KEY, JSON.stringify(sorted));
  } catch {
    // Ignore storage quota errors gracefully
  }
}

export function upsertDailySnapshot(
  existing: DailyAuditSnapshot[],
  snapshot: DailyAuditSnapshot
): DailyAuditSnapshot[] {
  const filtered = existing.filter((d) => d.dateKey !== snapshot.dateKey);
  const next = [...filtered, snapshot].sort((a, b) =>
    a.dateKey.localeCompare(b.dateKey)
  );
  saveDailyArchive(next);
  return next;
}

export function deleteDailySnapshot(
  existing: DailyAuditSnapshot[],
  dateKey: string
): DailyAuditSnapshot[] {
  const next = existing.filter((d) => d.dateKey !== dateKey);
  saveDailyArchive(next);
  return next;
}

export function clearAllDailySnapshots(): DailyAuditSnapshot[] {
  saveDailyArchive([]);
  return [];
}

export function isArchiveClearedByAdmin(): boolean {
  try {
    return window.localStorage.getItem(ARCHIVE_CLEARED_KEY) === '1';
  } catch {
    return false;
  }
}

export function markArchiveClearedByAdmin(cleared: boolean): void {
  try {
    if (cleared) {
      window.localStorage.setItem(ARCHIVE_CLEARED_KEY, '1');
    } else {
      window.localStorage.removeItem(ARCHIVE_CLEARED_KEY);
    }
  } catch {
    // Ignore storage errors
  }
}

export function clearMasterRosterFromStorage(): void {
  try {
    window.localStorage.removeItem(MASTER_EXCEL_STORAGE_KEY);
  } catch {
    // Ignore storage errors
  }
}

export function saveMasterRosterToStorage(
  fileName: string,
  employees: ExcelEmployee[]
): void {
  try {
    window.localStorage.setItem(
      MASTER_EXCEL_STORAGE_KEY,
      JSON.stringify({ fileName, savedAt: new Date().toISOString(), employees })
    );
  } catch {
    // Ignore storage quota errors
  }
}

export function loadMasterRosterFromStorage(): {
  fileName: string;
  savedAt: string;
  employees: ExcelEmployee[];
} | null {
  try {
    const raw = window.localStorage.getItem(MASTER_EXCEL_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as {
      fileName?: string;
      savedAt?: string;
      employees?: ExcelEmployee[];
    };
    if (!Array.isArray(parsed.employees) || parsed.employees.length === 0) {
      return null;
    }
    return {
      fileName: parsed.fileName ?? 'Master_Roster.xlsx',
      savedAt: parsed.savedAt ?? '',
      employees: parsed.employees,
    };
  } catch {
    return null;
  }
}

export function getEmploymentTypeSortRank(employmentType: string): number {
  const t = (employmentType || '').replace(/\s+/g, '').trim();
  if (!t || t === 'ไม่ระบุประเภท') return 6;
  if (t.includes('ข้าราชการ') || t.includes('ข้าราการ')) return 0;
  if (t.includes('พนักงานราชการ')) return 1;
  if (t.includes('พนักงานกองทุน') || t.includes('กองทุน')) return 2;
  if (t.includes('ลูกจ้างชั่วคราว')) return 3;
  if (t.includes('ลูกจ้าง')) return 4;
  return 5;
}

export function compareEmploymentTypes(typeA: string, typeB: string): number {
  const rankDiff =
    getEmploymentTypeSortRank(typeA) - getEmploymentTypeSortRank(typeB);
  if (rankDiff !== 0) return rankDiff;
  return (typeA || '').localeCompare(typeB || '', 'th');
}

export function compareMonthlyRollups(
  a: EmployeeMonthlyRollup,
  b: EmployeeMonthlyRollup
): number {
  const aHasLate = a.lateCount > 0;
  const bHasLate = b.lateCount > 0;

  if (aHasLate && bHasLate) {
    return (
      b.lateCount - a.lateCount ||
      b.totalLateMinutes - a.totalLateMinutes ||
      compareEmploymentTypes(a.employmentType, b.employmentType) ||
      a.fullName.localeCompare(b.fullName, 'th')
    );
  }
  if (aHasLate !== bHasLate) {
    return aHasLate ? -1 : 1;
  }

  return (
    compareEmploymentTypes(a.employmentType, b.employmentType) ||
    a.fullName.localeCompare(b.fullName, 'th')
  );
}

export function computeMonthlyRollups(
  snapshots: DailyAuditSnapshot[]
): EmployeeMonthlyRollup[] {
  const map = new Map<string, EmployeeMonthlyRollup>();

  for (const day of snapshots) {
    for (const rec of day.records) {
      const empIdKey = rec.resolvedId || rec.fullName;
      let agg = map.get(empIdKey);
      if (!agg) {
        agg = {
          key: empIdKey,
          positionId: rec.resolvedId || rec.positionId,
          fullName: rec.fullName,
          positionTitle: rec.positionTitle,
          employmentType: rec.employmentType,
          totalDaysTracked: 0,
          onTimeDays: 0,
          lateCount: 0,
          totalLateMinutes: 0,
          earlyOutCount: 0,
          incompleteScanCount: 0,
          noScanCount: 0,
          explainedNoScanCount: 0,
          notInPdfCount: 0,
          dailyMap: {},
        };
        map.set(empIdKey, agg);
      }

      agg.totalDaysTracked++;
      agg.dailyMap[day.dateKey] = {
        status: rec.status,
        firstTime: rec.firstTime,
        lastTime: rec.lastTime,
        lateMinutes: rec.lateMinutes,
        remark: rec.remark,
      };

      switch (rec.status) {
        case 'on_time':
          agg.onTimeDays++;
          break;
        case 'late':
          agg.lateCount++;
          agg.totalLateMinutes += rec.lateMinutes;
          break;
        case 'early_out':
          agg.earlyOutCount++;
          break;
        case 'late_and_early_out':
          agg.lateCount++;
          agg.totalLateMinutes += rec.lateMinutes;
          agg.earlyOutCount++;
          break;
        case 'incomplete_scan':
          agg.incompleteScanCount++;
          break;
        case 'no_scan':
          agg.noScanCount++;
          if (rec.remark.trim()) agg.explainedNoScanCount++;
          break;
        case 'not_in_pdf':
          agg.notInPdfCount++;
          break;
      }
    }
  }

  return Array.from(map.values()).sort(compareMonthlyRollups);
}
