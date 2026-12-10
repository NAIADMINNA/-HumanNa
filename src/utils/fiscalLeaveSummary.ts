import * as XLSX from 'xlsx';
import type { AttendanceRules, AttendanceStatus } from '../types/attendance';
import {
  compareEmploymentTypes,
  type DailyAuditSnapshot,
} from './dailyArchive';
import { getMorningSlotMeta } from './matcher';
import { normalizeThaiName } from './thaiPdfDecoder';

export type FiscalEvaluationPeriod =
  | 'round1' // 1 ต.ค. – 31 มี.ค.
  | 'round2' // 1 เม.ย. – 30 ก.ย.
  | 'full_fiscal' // 1 ต.ค. – 30 ก.ย.
  | 'all_time'; // ทุกวันทำการในคลัง

export type LeaveBucket =
  | 'sick'
  | 'personal'
  | 'vacation'
  | 'other_leave'
  | 'official_duty'
  | 'forgot_scan'
  | 'other_explained'
  | 'none';

export interface IndividualDayHistoryEntry {
  dateKey: string;
  thaiDateLabel: string;
  firstTime: string | null;
  lastTime: string | null;
  primaryStatus: AttendanceStatus;
  primaryLateMinutes: number;
  secondaryStatus: AttendanceStatus;
  secondaryLateMinutes: number;
  remark: string;
  leaveBucket: LeaveBucket;
}

export interface EmployeeFiscalLeaveSummary {
  identityKey: string;
  positionId: string;
  resolvedId: string;
  fullName: string;
  positionTitle: string;
  employmentType: string;
  totalDaysTracked: number;
  onTimeDays1: number;
  onTimeDays2: number;
  lateCount1: number;
  lateMinutes1: number;
  lateCount2: number;
  lateMinutes2: number;
  sickLeaveDays: number;
  personalLeaveDays: number;
  vacationLeaveDays: number;
  otherLeaveDays: number;
  totalLeaveDays: number;
  officialDutyDays: number;
  forgotScanDays: number;
  otherExplainedDays: number;
  unexplainedMissingDays: number;
  dayEntries: IndividualDayHistoryEntry[];
}

export function classifyLeaveBucket(remark: string): LeaveBucket {
  const text = remark.trim();
  if (!text) return 'none';
  if (text.includes('ลาป่วย')) return 'sick';
  if (text.includes('ลากิจ')) return 'personal';
  if (text.includes('ลาพักผ่อน') || text.includes('พักร้อน')) return 'vacation';
  if (
    text.includes('ลาคลอด') ||
    text.includes('ลาอุปสมบท') ||
    text.includes('ลาศึกษา') ||
    text.startsWith('ลา')
  ) {
    return 'other_leave';
  }
  if (
    text.includes('ไปราชการ') ||
    text.includes('อบรม') ||
    text.includes('สัมมนา') ||
    text.includes('ประชุม') ||
    text.includes('นอกสถานที่') ||
    text.includes('ราชการ')
  ) {
    return 'official_duty';
  }
  if (text.includes('ลืมสแกน') || text.includes('เครื่องสแกน')) {
    return 'forgot_scan';
  }
  return 'other_explained';
}

export function getFiscalYearBE(dateKey: string): number {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateKey);
  if (!m) return new Date().getFullYear() + 543;
  const yearG = Number(m[1]);
  const month = Number(m[2]);
  // Thai Government Fiscal Year: Oct (10) – Dec (12) belong to next Fiscal Year
  const fiscalG = month >= 10 ? yearG + 1 : yearG;
  return fiscalG + 543;
}

export function getFiscalRound(dateKey: string): 'round1' | 'round2' {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateKey);
  if (!m) return 'round1';
  const month = Number(m[2]);
  // Round 1: Oct (10) - Mar (3); Round 2: Apr (4) - Sep (9)
  return month >= 10 || month <= 3 ? 'round1' : 'round2';
}

export function getAvailableFiscalYears(
  snapshots: DailyAuditSnapshot[]
): number[] {
  const set = new Set<number>();
  for (const s of snapshots) {
    set.add(getFiscalYearBE(s.dateKey));
  }
  return Array.from(set).sort((a, b) => b - a);
}

export function filterSnapshotsByFiscalPeriod(
  snapshots: DailyAuditSnapshot[],
  fiscalYearBE: number,
  period: FiscalEvaluationPeriod
): DailyAuditSnapshot[] {
  if (period === 'all_time') return snapshots;
  return snapshots.filter((s) => {
    const fy = getFiscalYearBE(s.dateKey);
    if (fy !== fiscalYearBE) return false;
    if (period === 'full_fiscal') return true;
    return getFiscalRound(s.dateKey) === period;
  });
}

export function formatFiscalPeriodLabel(
  fiscalYearBE: number,
  period: FiscalEvaluationPeriod
): string {
  if (period === 'all_time') return 'ข้อมูลทั้งหมดในคลัง';
  if (period === 'round1') {
    return `รอบประเมินครั้งที่ 1 ปีงบประมาณ ${fiscalYearBE} (1 ต.ค. ${fiscalYearBE - 1} – 31 มี.ค. ${fiscalYearBE})`;
  }
  if (period === 'round2') {
    return `รอบประเมินครั้งที่ 2 ปีงบประมาณ ${fiscalYearBE} (1 เม.ย. ${fiscalYearBE} – 30 ก.ย. ${fiscalYearBE})`;
  }
  return `ตลอดปีงบประมาณ ${fiscalYearBE} (1 ต.ค. ${fiscalYearBE - 1} – 30 ก.ย. ${fiscalYearBE})`;
}

function isMissingStatus(status: AttendanceStatus): boolean {
  return (
    status === 'incomplete_scan' ||
    status === 'no_scan' ||
    status === 'not_in_pdf'
  );
}

function isLateStatus(status: AttendanceStatus): boolean {
  return status === 'late' || status === 'late_and_early_out';
}

function buildEmployeeIdentityKey(rec: {
  fullName: string;
  positionId: string;
  resolvedId: string;
}): string {
  const normName = normalizeThaiName(rec.fullName);
  if (normName) return `name::${normName}`;
  const id = (rec.positionId || rec.resolvedId || '').trim();
  return id ? `id::${id}` : `raw::${rec.fullName.trim()}`;
}

export function computeFiscalLeaveSummaries(
  primarySnapshots: DailyAuditSnapshot[],
  secondarySnapshots: DailyAuditSnapshot[]
): EmployeeFiscalLeaveSummary[] {
  const sortedPrimary = [...primarySnapshots].sort((a, b) =>
    a.dateKey.localeCompare(b.dateKey)
  );
  const secondaryByDate = new Map<string, DailyAuditSnapshot>();
  for (const s of secondarySnapshots) {
    secondaryByDate.set(s.dateKey, s);
  }

  const byEmp = new Map<string, EmployeeFiscalLeaveSummary>();

  for (const snap1 of sortedPrimary) {
    const snap2 = secondaryByDate.get(snap1.dateKey);
    const secRecByIdentity = new Map<
      string,
      DailyAuditSnapshot['records'][number]
    >();
    if (snap2) {
      for (const r2 of snap2.records) {
        secRecByIdentity.set(buildEmployeeIdentityKey(r2), r2);
      }
    }

    for (const r1 of snap1.records) {
      const idKey = buildEmployeeIdentityKey(r1);
      const r2 = secRecByIdentity.get(idKey);
      let entry = byEmp.get(idKey);
      if (!entry) {
        entry = {
          identityKey: idKey,
          positionId: r1.positionId || '',
          resolvedId: r1.resolvedId || '',
          fullName: r1.fullName,
          positionTitle: r1.positionTitle || '',
          employmentType: r1.employmentType || 'ไม่ระบุประเภท',
          totalDaysTracked: 0,
          onTimeDays1: 0,
          onTimeDays2: 0,
          lateCount1: 0,
          lateMinutes1: 0,
          lateCount2: 0,
          lateMinutes2: 0,
          sickLeaveDays: 0,
          personalLeaveDays: 0,
          vacationLeaveDays: 0,
          otherLeaveDays: 0,
          totalLeaveDays: 0,
          officialDutyDays: 0,
          forgotScanDays: 0,
          otherExplainedDays: 0,
          unexplainedMissingDays: 0,
          dayEntries: [],
        };
        byEmp.set(idKey, entry);
      }

      // Keep freshest metadata
      if (r1.positionId) entry.positionId = r1.positionId;
      if (r1.resolvedId) entry.resolvedId = r1.resolvedId;
      if (r1.positionTitle && r1.positionTitle !== 'ไม่ระบุตำแหน่ง') {
        entry.positionTitle = r1.positionTitle;
      }
      if (r1.employmentType && r1.employmentType !== 'ไม่ระบุประเภท') {
        entry.employmentType = r1.employmentType;
      }

      entry.totalDaysTracked++;

      const status1 = r1.status;
      const status2 = r2?.status ?? r1.status;
      const lateMin1 = r1.lateMinutes ?? 0;
      const lateMin2 = r2?.lateMinutes ?? r1.lateMinutes ?? 0;

      if (status1 === 'on_time') entry.onTimeDays1++;
      if (status2 === 'on_time') entry.onTimeDays2++;
      if (isLateStatus(status1)) {
        entry.lateCount1++;
        entry.lateMinutes1 += lateMin1;
      }
      if (isLateStatus(status2)) {
        entry.lateCount2++;
        entry.lateMinutes2 += lateMin2;
      }

      const remark = (r1.remark || r2?.remark || '').trim();
      const bucket = classifyLeaveBucket(remark);

      switch (bucket) {
        case 'sick':
          entry.sickLeaveDays++;
          entry.totalLeaveDays++;
          break;
        case 'personal':
          entry.personalLeaveDays++;
          entry.totalLeaveDays++;
          break;
        case 'vacation':
          entry.vacationLeaveDays++;
          entry.totalLeaveDays++;
          break;
        case 'other_leave':
          entry.otherLeaveDays++;
          entry.totalLeaveDays++;
          break;
        case 'official_duty':
          entry.officialDutyDays++;
          break;
        case 'forgot_scan':
          entry.forgotScanDays++;
          break;
        case 'other_explained':
          entry.otherExplainedDays++;
          break;
        case 'none':
          if (isMissingStatus(status1)) {
            entry.unexplainedMissingDays++;
          }
          break;
      }

      entry.dayEntries.push({
        dateKey: snap1.dateKey,
        thaiDateLabel: snap1.thaiDateLabel,
        firstTime: r1.firstTime,
        lastTime: r1.lastTime,
        primaryStatus: status1,
        primaryLateMinutes: lateMin1,
        secondaryStatus: status2,
        secondaryLateMinutes: lateMin2,
        remark,
        leaveBucket: bucket,
      });
    }
  }

  return Array.from(byEmp.values()).sort(
    (a, b) =>
      compareEmploymentTypes(a.employmentType, b.employmentType) ||
      b.totalLeaveDays - a.totalLeaveDays ||
      b.lateCount1 - a.lateCount1 ||
      a.fullName.localeCompare(b.fullName, 'th')
  );
}

export function findEmployeeSummaryInList(
  summaries: EmployeeFiscalLeaveSummary[],
  target: { fullName: string; positionId?: string }
): EmployeeFiscalLeaveSummary | null {
  const targetNorm = normalizeThaiName(target.fullName);
  const targetId = (target.positionId ?? '').trim();
  return (
    summaries.find(
      (s) =>
        (targetNorm && normalizeThaiName(s.fullName) === targetNorm) ||
        (targetId && (s.positionId === targetId || s.resolvedId === targetId))
    ) ?? null
  );
}

export function exportFiscalLeaveSummaryToExcel(
  rows: EmployeeFiscalLeaveSummary[],
  periodLabel: string,
  rules: AttendanceRules
): void {
  const m1 = getMorningSlotMeta(rules, 'primary');
  const m2 = getMorningSlotMeta(rules, 'secondary');
  const wb = XLSX.utils.book_new();

  const detailRows = rows.map((r, idx) => {
    const leaveNotes = r.dayEntries
      .filter((d) => d.remark)
      .map((d) => `${d.thaiDateLabel.slice(0, 5)}: ${d.remark}`)
      .join(', ');
    return {
      ลำดับ: idx + 1,
      'ชื่อ-สกุล': r.fullName,
      ประเภทบุคลากร: r.employmentType,
      ตำแหน่ง: r.positionTitle || 'ไม่ระบุตำแหน่ง',
      'วันทำงานที่บันทึก (วัน)': r.totalDaysTracked,
      'ลาป่วย (วัน)': r.sickLeaveDays,
      'ลากิจ (วัน)': r.personalLeaveDays,
      'ลาพักผ่อน (วัน)': r.vacationLeaveDays,
      'ลาอื่นๆ (วัน)': r.otherLeaveDays,
      'รวมวันลา (วัน)': r.totalLeaveDays,
      'ไปราชการ/อบรม (วัน)': r.officialDutyDays,
      'ลืมสแกน (วัน)': r.forgotScanDays,
      'รอชี้แจง (วัน)': r.unexplainedMissingDays,
      [`มาสาย ${m1.time} (ครั้ง)`]: r.lateCount1,
      [`มาสาย ${m1.time} (นาที)`]: r.lateMinutes1,
      [`มาสาย ${m2.time} (ครั้ง)`]: r.lateCount2,
      [`มาสาย ${m2.time} (นาที)`]: r.lateMinutes2,
      รายละเอียดวันที่ลาและเหตุผล: leaveNotes || '—',
    };
  });

  const ws1 = XLSX.utils.json_to_sheet(detailRows);
  ws1['!cols'] = [
    { wch: 7 },
    { wch: 28 },
    { wch: 18 },
    { wch: 26 },
    { wch: 16 },
    { wch: 12 },
    { wch: 12 },
    { wch: 14 },
    { wch: 12 },
    { wch: 13 },
    { wch: 16 },
    { wch: 13 },
    { wch: 13 },
    { wch: 16 },
    { wch: 16 },
    { wch: 16 },
    { wch: 16 },
    { wch: 44 },
  ];
  XLSX.utils.book_append_sheet(wb, ws1, 'สรุปวันลารอบประเมิน');

  // Breakdown by Employment Type
  const byType = new Map<
    string,
    {
      type: string;
      staff: number;
      sick: number;
      personal: number;
      vacation: number;
      otherLeave: number;
      totalLeave: number;
      official: number;
      forgot: number;
      unexplained: number;
      late1: number;
      late2: number;
    }
  >();

  for (const r of rows) {
    let b = byType.get(r.employmentType);
    if (!b) {
      b = {
        type: r.employmentType,
        staff: 0,
        sick: 0,
        personal: 0,
        vacation: 0,
        otherLeave: 0,
        totalLeave: 0,
        official: 0,
        forgot: 0,
        unexplained: 0,
        late1: 0,
        late2: 0,
      };
      byType.set(r.employmentType, b);
    }
    b.staff++;
    b.sick += r.sickLeaveDays;
    b.personal += r.personalLeaveDays;
    b.vacation += r.vacationLeaveDays;
    b.otherLeave += r.otherLeaveDays;
    b.totalLeave += r.totalLeaveDays;
    b.official += r.officialDutyDays;
    b.forgot += r.forgotScanDays;
    b.unexplained += r.unexplainedMissingDays;
    b.late1 += r.lateCount1;
    b.late2 += r.lateCount2;
  }

  const orderedTypes = Array.from(byType.values()).sort((a, b) =>
    compareEmploymentTypes(a.type, b.type)
  );
  const summaryRows = orderedTypes.map((b) => ({
    รอบประเมิน: periodLabel,
    ประเภทบุคลากร: b.type,
    'จำนวนบุคลากร (คน)': b.staff,
    'ลาป่วย (วัน)': b.sick,
    'ลากิจ (วัน)': b.personal,
    'ลาพักผ่อน (วัน)': b.vacation,
    'ลาอื่นๆ (วัน)': b.otherLeave,
    'รวมวันลา (วัน)': b.totalLeave,
    'ไปราชการ/อบรม (วัน)': b.official,
    'ลืมสแกน (วัน)': b.forgot,
    'รอชี้แจง (วัน)': b.unexplained,
    [`สายรวม ${m1.time} (ครั้ง)`]: b.late1,
    [`สายรวม ${m2.time} (ครั้ง)`]: b.late2,
  }));

  const ws2 = XLSX.utils.json_to_sheet(summaryRows);
  ws2['!cols'] = [
    { wch: 36 },
    { wch: 20 },
    { wch: 16 },
    { wch: 12 },
    { wch: 12 },
    { wch: 14 },
    { wch: 12 },
    { wch: 14 },
    { wch: 18 },
    { wch: 14 },
    { wch: 14 },
    { wch: 18 },
    { wch: 18 },
  ];
  XLSX.utils.book_append_sheet(wb, ws2, 'สรุปภาพรวมแยกประเภท');

  const safeTag = periodLabel.replace(/[\\/:*?"<>|\s]+/g, '_').slice(0, 50);
  XLSX.writeFile(wb, `สรุปวันลารอบประเมิน_${safeTag}.xlsx`);
}
