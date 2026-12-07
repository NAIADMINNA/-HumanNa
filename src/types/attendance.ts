export interface ExcelEmployee {
  rowIndex: number;
  positionId: string; // เลขตำแหน่ง (may be empty)
  fullName: string; // ชื่อ-สกุล (with prefix)
  normalizedName: string; // stripped prefix & normalized spacing
  positionTitle: string; // ตำแหน่ง
  employmentType: string; // ประเภท (normalized)
  rawEmploymentType: string;
}

export interface PdfPunchRecord {
  date: string; // e.g., "30/11/2026"
  firstTime: string | null; // e.g., "08:35"
  lastTime: string | null; // e.g., "16:40"
  pageNumber: number;
}

export interface PdfEmployee {
  employeeId: string; // รหัสพนักงาน from PDF
  rawName: string; // raw extracted string
  decodedName: string; // Crystal Reports Thai decoded name
  normalizedName: string;
  pageNumber: number;
  punches: PdfPunchRecord[];
}

export interface PdfParseResult {
  reportTitle: string;
  dateRange: string;
  pageCount: number;
  employees: PdfEmployee[];
  availableDates: string[];
  crossPageFixedCount: number;
}

export type AuditMode = 'morning' | 'full_day';

export type MorningRuleSlot = 'primary' | 'secondary';

export interface AttendanceRules {
  auditMode: AuditMode; // 'morning' = ตรวจเวลาเข้างานตอนเช้า, 'full_day' = ตรวจครบวันเข้า-ออก
  workStart: string; // Effective active morning start time ("08:30" or "08:40"), synced with activeMorningSlot
  morningStartPrimary: string; // Admin Format 1 morning start time (default "08:30")
  morningStartPrimaryLabel: string; // Admin Format 1 display label
  morningStartSecondary: string; // Admin Format 2 morning start time (default "08:40")
  morningStartSecondaryLabel: string; // Admin Format 2 display label
  activeMorningSlot: MorningRuleSlot; // Active format shown on screen ('primary' | 'secondary')
  workEnd: string; // "16:30"
  morningCutoff: string; // "12:00" — scans at/after this with only 1 punch count as missing morning scan
  lateGraceMinutes: number; // 0
  earlyLeaveGraceMinutes: number; // 0
  minWorkMinutes: number; // 480 (8 hours)
  enableFlexGovernmentHours: boolean; // 07:30-15:30, 08:30-16:30, 09:30-17:30
}

export type MatchMethod =
  | 'exact_id'
  | 'name_missing_id'
  | 'name_mismatched_id'
  | 'unmatched_missing_id'
  | 'unmatched_has_id';

export type AttendanceStatus =
  | 'on_time'
  | 'late'
  | 'early_out'
  | 'late_and_early_out'
  | 'incomplete_scan'
  | 'no_scan'
  | 'not_in_pdf';

export interface MatchedAttendanceRecord {
  key: string;
  employee: ExcelEmployee;
  pdfEmployee: PdfEmployee | null;
  matchMethod: MatchMethod;
  resolvedId: string;
  idConfirmed: boolean;
  nameDiffNote: string | null;
  date: string;
  firstTime: string | null;
  lastTime: string | null;
  eveningTime: string | null;
  eveningEarlyMinutes: number;
  workMinutes: number | null;
  lateMinutes: number;
  earlyLeaveMinutes: number;
  status: AttendanceStatus;
  singleScanHint: string | null;
  remark: string;
}

export interface UnmatchedPdfEmployee {
  pdfEmployee: PdfEmployee;
  date: string;
  firstTime: string | null;
  lastTime: string | null;
}

export interface PositionSummaryRow {
  positionTitle: string;
  total: number;
  onTime: number;
  late: number;
  absent: number;
  incomplete: number;
  noScan: number;
  notInPdf: number;
}

export interface EmploymentTypeSummaryRow {
  type: string;
  total: number;
  onTime: number;
  present: number;
  late: number;
  absent: number;
  incomplete: number;
  noScan: number;
  notInPdf: number;
}

export interface AttendanceSummary {
  totalExcel: number;
  totalPdf: number;
  onTime: number;
  late: number;
  earlyOut: number;
  incompleteScan: number;
  noScan: number;
  notInPdf: number;
  hasEveningData: boolean;
  eveningScannedCount: number;
  eveningEarlyOutCount: number;
  eveningMissingOutCount: number;
  anomaliesCount: number;
  missingIdMatchedCount: number;
  mismatchedIdCount: number;
  pdfOnlyCount: number;
  byEmploymentType: EmploymentTypeSummaryRow[];
  byPositionTitle: PositionSummaryRow[];
}
