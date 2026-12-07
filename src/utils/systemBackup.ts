import * as XLSX from 'xlsx';
import type { AttendanceRules, ExcelEmployee } from '../types/attendance';
import type { DailyAuditSnapshot } from './dailyArchive';
import type { LateAlertConfig, PublicHoliday } from './adminSettings';
import { normalizeAttendanceRules } from './matcher';
import { normalizeEmploymentType, normalizeThaiName } from './thaiPdfDecoder';

export interface RetiredEmployee {
  employee: ExcelEmployee;
  retiredAt: string; // ISO date string
  reason: string;
}

export interface SystemBackupPayload {
  schema: 'hr-attendance-system-backup';
  version: 1;
  exportedAt: string;
  masterRoster: {
    fileName: string;
    employees: ExcelEmployee[];
  };
  retiredEmployees: RetiredEmployee[];
  dailySnapshots: DailyAuditSnapshot[];
  rules: AttendanceRules;
  holidays: PublicHoliday[];
  lateAlertConfig: LateAlertConfig;
  confirmedIds: Record<string, string>;
  remarks: Record<string, string>;
}

export interface BackupSummaryPreview {
  exportedAt: string;
  employeeCount: number;
  retiredCount: number;
  savedDaysCount: number;
  holidayCount: number;
  morningStartPrimary: string;
  morningStartSecondary: string;
  masterFileName: string;
}

const RETIRED_EMPLOYEES_STORAGE_KEY = 'hr_attendance_retired_employees_v1';

export function loadRetiredEmployees(): RetiredEmployee[] {
  try {
    const raw = window.localStorage.getItem(RETIRED_EMPLOYEES_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (item): item is RetiredEmployee =>
        Boolean(
          item &&
            typeof item === 'object' &&
            (item as RetiredEmployee).employee &&
            typeof (item as RetiredEmployee).employee.fullName === 'string' &&
            typeof (item as RetiredEmployee).retiredAt === 'string'
        )
    );
  } catch {
    return [];
  }
}

export function saveRetiredEmployees(list: RetiredEmployee[]): void {
  try {
    window.localStorage.setItem(
      RETIRED_EMPLOYEES_STORAGE_KEY,
      JSON.stringify(list)
    );
  } catch {
    // Ignore storage quota errors
  }
}

export function createSystemBackupPayload(args: {
  excelFileName: string;
  excelEmployees: ExcelEmployee[];
  retiredEmployees: RetiredEmployee[];
  dailySnapshots: DailyAuditSnapshot[];
  rules: AttendanceRules;
  holidays: PublicHoliday[];
  lateAlertConfig: LateAlertConfig;
  confirmedIds: Record<string, string>;
  remarks: Record<string, string>;
}): SystemBackupPayload {
  return {
    schema: 'hr-attendance-system-backup',
    version: 1,
    exportedAt: new Date().toISOString(),
    masterRoster: {
      fileName: args.excelFileName || 'Master_Roster.xlsx',
      employees: args.excelEmployees,
    },
    retiredEmployees: args.retiredEmployees,
    dailySnapshots: args.dailySnapshots,
    rules: normalizeAttendanceRules(args.rules),
    holidays: args.holidays,
    lateAlertConfig: args.lateAlertConfig,
    confirmedIds: args.confirmedIds,
    remarks: args.remarks,
  };
}

export function downloadSystemBackupJson(payload: SystemBackupPayload): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  const hh = String(now.getHours()).padStart(2, '0');
  const mm = String(now.getMinutes()).padStart(2, '0');
  const fileName = `hr_attendance_backup_${y}-${m}-${d}_${hh}${mm}.json`;

  const blob = new Blob([JSON.stringify(payload, null, 2)], {
    type: 'application/json;charset=utf-8',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  return fileName;
}

function sanitizeEmployee(raw: unknown, idx: number): ExcelEmployee | null {
  if (!raw || typeof raw !== 'object') return null;
  const obj = raw as Record<string, unknown>;
  const fullName = String(obj.fullName ?? '').trim();
  if (!fullName) return null;
  const rawType = String(
    obj.rawEmploymentType ?? obj.employmentType ?? ''
  ).trim();
  const employmentType = normalizeEmploymentType(
    String(obj.employmentType ?? rawType)
  );
  return {
    rowIndex:
      typeof obj.rowIndex === 'number' && Number.isFinite(obj.rowIndex)
        ? obj.rowIndex
        : idx + 1,
    positionId: String(obj.positionId ?? '').trim(),
    fullName,
    normalizedName:
      typeof obj.normalizedName === 'string' && obj.normalizedName.trim()
        ? obj.normalizedName.trim()
        : normalizeThaiName(fullName),
    positionTitle: String(obj.positionTitle ?? '').trim() || 'ไม่ระบุตำแหน่ง',
    employmentType,
    rawEmploymentType: rawType || employmentType,
  };
}

function sanitizeStringRecord(raw: unknown): Record<string, string> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return {};
  const out: Record<string, string> = {};
  for (const [k, v] of Object.entries(raw as Record<string, unknown>)) {
    if (typeof v === 'string') out[k] = v;
  }
  return out;
}

export function parseAndValidateSystemBackupJson(
  jsonText: string
):
  | { ok: true; payload: SystemBackupPayload; preview: BackupSummaryPreview }
  | { ok: false; error: string } {
  let parsed: unknown;
  try {
    parsed = JSON.parse(jsonText);
  } catch {
    return {
      ok: false,
      error: 'ไฟล์ที่เลือกไม่ใช่ไฟล์ JSON ที่ถูกต้อง',
    };
  }

  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    return {
      ok: false,
      error: 'โครงสร้างไฟล์สำรองไม่ถูกต้อง',
    };
  }

  const root = parsed as Record<string, unknown>;
  if (root.schema !== 'hr-attendance-system-backup') {
    return {
      ok: false,
      error:
        'ไฟล์นี้ไม่ใช่ไฟล์สำรองข้อมูลของระบบตรวจเวลาปฏิบัติงาน (ไม่พบ schema ที่รองรับ)',
    };
  }

  const rawMaster = root.masterRoster as Record<string, unknown> | undefined;
  const rawEmployees = Array.isArray(rawMaster?.employees)
    ? rawMaster.employees
    : [];
  const employees = rawEmployees
    .map((item, idx) => sanitizeEmployee(item, idx))
    .filter((item): item is ExcelEmployee => item !== null);

  const rawRetired = Array.isArray(root.retiredEmployees)
    ? root.retiredEmployees
    : [];
  const retiredEmployees: RetiredEmployee[] = [];
  for (let i = 0; i < rawRetired.length; i++) {
    const entry = rawRetired[i] as Record<string, unknown> | null;
    if (!entry || typeof entry !== 'object') continue;
    const emp = sanitizeEmployee(entry.employee, i);
    if (!emp) continue;
    retiredEmployees.push({
      employee: emp,
      retiredAt:
        typeof entry.retiredAt === 'string'
          ? entry.retiredAt
          : new Date().toISOString(),
      reason: String(entry.reason ?? 'พ้นสภาพ').trim() || 'พ้นสภาพ',
    });
  }

  const rawSnapshots = Array.isArray(root.dailySnapshots)
    ? root.dailySnapshots
    : [];
  const dailySnapshots = rawSnapshots.filter(
    (s): s is DailyAuditSnapshot =>
      Boolean(
        s &&
          typeof s === 'object' &&
          typeof (s as DailyAuditSnapshot).dateKey === 'string' &&
          Array.isArray((s as DailyAuditSnapshot).records)
      )
  );

  const rawHolidays = Array.isArray(root.holidays) ? root.holidays : [];
  const holidays: PublicHoliday[] = rawHolidays
    .filter(
      (h): h is PublicHoliday =>
        Boolean(
          h &&
            typeof h === 'object' &&
            typeof (h as PublicHoliday).dateKey === 'string' &&
            typeof (h as PublicHoliday).label === 'string'
        )
    )
    .map((h) => ({
      dateKey: h.dateKey.trim(),
      label: h.label.trim(),
    }));

  const normalizedRules = normalizeAttendanceRules(
    (root.rules as Partial<AttendanceRules> | undefined) ?? undefined
  );

  const rawAlert = (root.lateAlertConfig ?? {}) as Partial<LateAlertConfig>;
  const lateAlertConfig: LateAlertConfig = {
    enabled:
      typeof rawAlert.enabled === 'boolean' ? rawAlert.enabled : true,
    maxLateCountPerMonth:
      typeof rawAlert.maxLateCountPerMonth === 'number' &&
      rawAlert.maxLateCountPerMonth >= 1
        ? Math.round(rawAlert.maxLateCountPerMonth)
        : 3,
    maxLateMinutesPerMonth:
      typeof rawAlert.maxLateMinutesPerMonth === 'number' &&
      rawAlert.maxLateMinutesPerMonth >= 1
        ? Math.round(rawAlert.maxLateMinutesPerMonth)
        : 30,
  };

  if (employees.length === 0 && dailySnapshots.length === 0) {
    return {
      ok: false,
      error: 'ไม่พบข้อมูลบุคลากรหรือประวัติรายวันในไฟล์สำรองนี้',
    };
  }

  const exportedAt =
    typeof root.exportedAt === 'string'
      ? root.exportedAt
      : new Date().toISOString();
  const masterFileName =
    typeof rawMaster?.fileName === 'string' && rawMaster.fileName.trim()
      ? rawMaster.fileName.trim()
      : 'Master_Roster.xlsx';

  const payload: SystemBackupPayload = {
    schema: 'hr-attendance-system-backup',
    version: 1,
    exportedAt,
    masterRoster: {
      fileName: masterFileName,
      employees,
    },
    retiredEmployees,
    dailySnapshots,
    rules: normalizedRules,
    holidays,
    lateAlertConfig,
    confirmedIds: sanitizeStringRecord(root.confirmedIds),
    remarks: sanitizeStringRecord(root.remarks),
  };

  return {
    ok: true,
    payload,
    preview: {
      exportedAt,
      employeeCount: employees.length,
      retiredCount: retiredEmployees.length,
      savedDaysCount: dailySnapshots.length,
      holidayCount: holidays.length,
      morningStartPrimary: normalizedRules.morningStartPrimary,
      morningStartSecondary: normalizedRules.morningStartSecondary,
      masterFileName,
    },
  };
}

export function exportMasterRosterToExcel(
  employees: ExcelEmployee[],
  fileNameBase = 'ทะเบียนบุคลากร_อัปเดต'
): void {
  const wb = XLSX.utils.book_new();
  const rows = employees.map((emp, idx) => ({
    ลำดับ: idx + 1,
    เลขตำแหน่ง: emp.positionId || '',
    'ชื่อ-สกุล': emp.fullName,
    ตำแหน่ง: emp.positionTitle,
    ประเภท: emp.employmentType,
  }));
  const ws = XLSX.utils.json_to_sheet(rows);
  ws['!cols'] = [
    { wch: 7 },
    { wch: 15 },
    { wch: 30 },
    { wch: 32 },
    { wch: 18 },
  ];
  XLSX.utils.book_append_sheet(wb, ws, 'ทะเบียนบุคลากร');

  const now = new Date();
  const y = now.getFullYear() + 543;
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  XLSX.writeFile(wb, `${fileNameBase}_${y}-${m}-${d}.xlsx`);
}
