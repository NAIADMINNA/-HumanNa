import type {
  AttendanceRules,
  AttendanceStatus,
  AttendanceSummary,
  ExcelEmployee,
  MatchedAttendanceRecord,
  MatchMethod,
  MorningRuleSlot,
  PdfEmployee,
  PdfParseResult,
  PositionSummaryRow,
  UnmatchedPdfEmployee,
} from '../types/attendance';
import { computeNameSimilarity } from './thaiPdfDecoder';

const RULES_STORAGE_KEY = 'hr_attendance_rules_v2';

export const DEFAULT_RULES: AttendanceRules = {
  auditMode: 'morning',
  workStart: '08:30',
  morningStartPrimary: '08:30',
  morningStartPrimaryLabel: 'แบบที่ 1 (เวลาปกติ 08:30 น.)',
  morningStartSecondary: '08:40',
  morningStartSecondaryLabel: 'แบบที่ 2 (เวลาผ่อนผัน 08:40 น.)',
  activeMorningSlot: 'primary',
  workEnd: '16:30',
  morningCutoff: '12:00',
  lateGraceMinutes: 0,
  earlyLeaveGraceMinutes: 0,
  minWorkMinutes: 480,
  enableFlexGovernmentHours: false,
};

function sanitizeTimeHHMM(val: unknown, fallback: string): string {
  if (typeof val !== 'string') return fallback;
  const trimmed = val.trim();
  return /^\d{2}:\d{2}$/.test(trimmed) ? trimmed : fallback;
}

export function normalizeAttendanceRules(
  raw?: Partial<AttendanceRules> | null
): AttendanceRules {
  const merged = { ...DEFAULT_RULES, ...(raw ?? {}) };
  const morningStartPrimary = sanitizeTimeHHMM(
    merged.morningStartPrimary,
    DEFAULT_RULES.morningStartPrimary
  );
  const morningStartSecondary = sanitizeTimeHHMM(
    merged.morningStartSecondary,
    DEFAULT_RULES.morningStartSecondary
  );
  const activeMorningSlot: MorningRuleSlot =
    merged.activeMorningSlot === 'secondary' ? 'secondary' : 'primary';

  const workStart =
    activeMorningSlot === 'secondary'
      ? morningStartSecondary
      : morningStartPrimary;

  return {
    auditMode: merged.auditMode === 'full_day' ? 'full_day' : 'morning',
    workStart,
    morningStartPrimary,
    morningStartPrimaryLabel:
      (merged.morningStartPrimaryLabel || '').trim() ||
      `แบบที่ 1 (เวลา ${morningStartPrimary} น.)`,
    morningStartSecondary,
    morningStartSecondaryLabel:
      (merged.morningStartSecondaryLabel || '').trim() ||
      `แบบที่ 2 (เวลา ${morningStartSecondary} น.)`,
    activeMorningSlot,
    workEnd: sanitizeTimeHHMM(merged.workEnd, DEFAULT_RULES.workEnd),
    morningCutoff: sanitizeTimeHHMM(
      merged.morningCutoff,
      DEFAULT_RULES.morningCutoff
    ),
    lateGraceMinutes: Math.max(0, Number(merged.lateGraceMinutes) || 0),
    earlyLeaveGraceMinutes: Math.max(
      0,
      Number(merged.earlyLeaveGraceMinutes) || 0
    ),
    minWorkMinutes: Math.max(60, Number(merged.minWorkMinutes) || 480),
    enableFlexGovernmentHours: Boolean(merged.enableFlexGovernmentHours),
  };
}

export function buildRulesForMorningSlot(
  rules: AttendanceRules,
  slot: MorningRuleSlot
): AttendanceRules {
  const normalized = normalizeAttendanceRules(rules);
  const slotTime =
    slot === 'secondary'
      ? normalized.morningStartSecondary
      : normalized.morningStartPrimary;
  return {
    ...normalized,
    activeMorningSlot: slot,
    workStart: slotTime,
  };
}

export function getMorningSlotMeta(
  rules: AttendanceRules,
  slot: MorningRuleSlot
): {
  slot: MorningRuleSlot;
  index: 1 | 2;
  time: string;
  timeDot: string;
  label: string;
  shortLabel: string;
} {
  const normalized = normalizeAttendanceRules(rules);
  if (slot === 'secondary') {
    const time = normalized.morningStartSecondary;
    return {
      slot: 'secondary',
      index: 2,
      time,
      timeDot: time.replace(':', '.'),
      label: normalized.morningStartSecondaryLabel,
      shortLabel: `แบบที่ 2 (${time} น.)`,
    };
  }
  const time = normalized.morningStartPrimary;
  return {
    slot: 'primary',
    index: 1,
    time,
    timeDot: time.replace(':', '.'),
    label: normalized.morningStartPrimaryLabel,
    shortLabel: `แบบที่ 1 (${time} น.)`,
  };
}

export function loadSavedRules(): AttendanceRules {
  try {
    const raw = window.localStorage.getItem(RULES_STORAGE_KEY);
    if (!raw) return DEFAULT_RULES;
    const parsed = JSON.parse(raw) as Partial<AttendanceRules>;
    return normalizeAttendanceRules(parsed);
  } catch {
    return DEFAULT_RULES;
  }
}

export function saveRulesToStorage(rules: AttendanceRules): void {
  try {
    const normalized = normalizeAttendanceRules(rules);
    window.localStorage.setItem(RULES_STORAGE_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore storage quota errors
  }
}

export function timeToMinutes(hhmm: string | null): number | null {
  if (!hhmm) return null;
  const match = /^(\d{1,2}):(\d{2})$/.exec(hhmm.trim());
  if (!match) return null;
  const h = Number(match[1]);
  const m = Number(match[2]);
  if (h < 0 || h > 23 || m < 0 || m > 59) return null;
  return h * 60 + m;
}

export function formatDurationThai(minutes: number | null): string {
  if (minutes === null || minutes < 0) return '—';
  const h = Math.floor(minutes / 60);
  const m = minutes % 60;
  return `${h} ชม. ${String(m).padStart(2, '0')} น.`;
}

export interface RuleEvaluation {
  status: AttendanceStatus;
  lateMinutes: number;
  earlyLeaveMinutes: number;
  eveningTime: string | null;
  eveningEarlyMinutes: number;
  workMinutes: number | null;
  singleScanHint: string | null;
}

export function evaluateTimes(
  firstTime: string | null,
  lastTime: string | null,
  hasPdfRecord: boolean,
  rules: AttendanceRules
): RuleEvaluation {
  if (!hasPdfRecord) {
    return {
      status: 'not_in_pdf',
      lateMinutes: 0,
      earlyLeaveMinutes: 0,
      eveningTime: null,
      eveningEarlyMinutes: 0,
      workMinutes: null,
      singleScanHint: null,
    };
  }

  const firstMin = timeToMinutes(firstTime);
  const lastMin = timeToMinutes(lastTime);
  const morningCutoffMin = timeToMinutes(rules.morningCutoff) ?? 12 * 60;

  // Detect whether this employee has an afternoon/evening scan (>= morningCutoff)
  let eveningTime: string | null = null;
  let eveningMin: number | null = null;
  if (lastMin !== null && lastMin >= morningCutoffMin) {
    eveningTime = lastTime;
    eveningMin = lastMin;
  } else if (firstMin !== null && firstMin >= morningCutoffMin) {
    eveningTime = firstTime;
    eveningMin = firstMin;
  }

  const expectedEndForEvening = rules.enableFlexGovernmentHours
    ? 15 * 60 + 30
    : timeToMinutes(rules.workEnd) ?? 16 * 60 + 30;
  const eveningEarlyMinutes =
    eveningMin !== null
      ? Math.max(
          0,
          expectedEndForEvening - rules.earlyLeaveGraceMinutes - eveningMin
        )
      : 0;

  if (firstMin === null && lastMin === null) {
    return {
      status: 'no_scan',
      lateMinutes: 0,
      earlyLeaveMinutes: 0,
      eveningTime: null,
      eveningEarlyMinutes: 0,
      workMinutes: null,
      singleScanHint: null,
    };
  }

  // Morning check-in audit mode: evaluates check-in time without requiring evening check-out scan
  if (rules.auditMode === 'morning') {
    const checkInMin = firstMin ?? lastMin!;
    const checkInStr = firstTime ?? lastTime!;
    const workMinutes =
      firstMin !== null && lastMin !== null && lastMin >= firstMin
        ? lastMin - firstMin
        : null;

    // If the earliest recorded scan is at or after noon (e.g. 12:58, 16:39, 18:08), morning check-in is missing
    if (checkInMin >= morningCutoffMin) {
      return {
        status: 'incomplete_scan',
        lateMinutes: 0,
        earlyLeaveMinutes: 0,
        eveningTime,
        eveningEarlyMinutes,
        workMinutes,
        singleScanHint: `ไม่พบสแกนช่วงเช้า (พบเวลา ${checkInStr} น.)`,
      };
    }

    let expectedStart = timeToMinutes(rules.workStart) ?? 8 * 60 + 30;
    if (rules.enableFlexGovernmentHours) {
      // Allow up to 09:30 in flexible government shift mode
      expectedStart = 9 * 60 + 30;
    }

    const lateMinutes = Math.max(
      0,
      checkInMin - (expectedStart + rules.lateGraceMinutes)
    );

    return {
      status: lateMinutes > 0 ? 'late' : 'on_time',
      lateMinutes,
      earlyLeaveMinutes: 0,
      eveningTime,
      eveningEarlyMinutes,
      workMinutes,
      singleScanHint: null,
    };
  }

  // Full-day audit mode: requires both check-in and check-out
  if (firstMin !== null && lastMin === null) {
    const hint =
      firstMin >= morningCutoffMin
        ? `พบสแกนครั้งเดียว (${firstTime}) — คาดว่าลืมสแกนเข้าช่วงเช้า`
        : `พบสแกนครั้งเดียว (${firstTime}) — คาดว่าลืมสแกนออกช่วงเย็น`;
    return {
      status: 'incomplete_scan',
      lateMinutes: 0,
      earlyLeaveMinutes: 0,
      eveningTime,
      eveningEarlyMinutes,
      workMinutes: null,
      singleScanHint: hint,
    };
  }

  if (firstMin === null && lastMin !== null) {
    return {
      status: 'incomplete_scan',
      lateMinutes: 0,
      earlyLeaveMinutes: 0,
      eveningTime,
      eveningEarlyMinutes,
      workMinutes: null,
      singleScanHint: `พบสแกนครั้งเดียว (${lastTime}) — คาดว่าลืมสแกนเข้าช่วงเช้า`,
    };
  }

  // Both firstMin and lastMin are present
  const startMin = firstMin!;
  const endMin = lastMin!;
  const workMinutes = endMin >= startMin ? endMin - startMin : 0;

  let expectedStart = timeToMinutes(rules.workStart) ?? 8 * 60 + 30;
  let expectedEnd = timeToMinutes(rules.workEnd) ?? 16 * 60 + 30;

  // Optional Thai government flexible shift mode (07:30-15:30, 08:30-16:30, 09:30-17:30)
  if (rules.enableFlexGovernmentHours) {
    const flexShifts = [
      { start: 7 * 60 + 30, end: 15 * 60 + 30 },
      { start: 8 * 60 + 30, end: 16 * 60 + 30 },
      { start: 9 * 60 + 30, end: 17 * 60 + 30 },
    ];
    let bestShift = flexShifts[1];
    let bestPenalty = Infinity;
    for (const shift of flexShifts) {
      const l = Math.max(0, startMin - (shift.start + rules.lateGraceMinutes));
      const e = Math.max(0, shift.end - rules.earlyLeaveGraceMinutes - endMin);
      const penalty = l + e;
      if (penalty < bestPenalty) {
        bestPenalty = penalty;
        bestShift = shift;
      }
    }
    expectedStart = bestShift.start;
    expectedEnd = bestShift.end;
  }

  const lateMinutes = Math.max(0, startMin - (expectedStart + rules.lateGraceMinutes));
  const earlyLeaveMinutes = Math.max(
    0,
    expectedEnd - rules.earlyLeaveGraceMinutes - endMin
  );

  let status: AttendanceStatus = 'on_time';
  if (lateMinutes > 0 && earlyLeaveMinutes > 0) {
    status = 'late_and_early_out';
  } else if (lateMinutes > 0) {
    status = 'late';
  } else if (earlyLeaveMinutes > 0) {
    status = 'early_out';
  }

  return {
    status,
    lateMinutes,
    earlyLeaveMinutes,
    eveningTime,
    eveningEarlyMinutes: earlyLeaveMinutes,
    workMinutes,
    singleScanHint: null,
  };
}

export interface MatchDatasetResult {
  records: MatchedAttendanceRecord[];
  unmatchedPdf: UnmatchedPdfEmployee[];
  summary: AttendanceSummary;
}

export function matchAttendanceData(
  excelEmployees: ExcelEmployee[],
  pdfResult: PdfParseResult,
  selectedDate: string,
  rules: AttendanceRules,
  confirmedIds: Record<string, string>,
  remarks: Record<string, string>
): MatchDatasetResult {
  const pdfById = new Map<string, PdfEmployee>();
  for (const emp of pdfResult.employees) {
    pdfById.set(emp.employeeId, emp);
  }

  const matchedPdfIds = new Set<string>();
  const records: MatchedAttendanceRecord[] = [];

  // Pass 1: Exact ID match (including any user-confirmed ID overrides)
  const pendingFallback: Array<{ emp: ExcelEmployee; key: string }> = [];

  for (const emp of excelEmployees) {
    const key = `row-${emp.rowIndex}`;
    const overriddenId = confirmedIds[key];
    const lookupId = overriddenId || emp.positionId;

    if (lookupId && pdfById.has(lookupId)) {
      const pdfEmp = pdfById.get(lookupId)!;
      matchedPdfIds.add(pdfEmp.employeeId);

      const punch = selectedDate
        ? pdfEmp.punches.find((p) => p.date === selectedDate) ?? null
        : pdfEmp.punches[0] ?? null;

      const sim = computeNameSimilarity(emp.fullName, pdfEmp.decodedName);
      const nameDiffNote =
        emp.normalizedName !== pdfEmp.normalizedName && sim < 0.99
          ? `ชื่อใน PDF: "${pdfEmp.decodedName}"`
          : null;

      const evalRes = evaluateTimes(
        punch?.firstTime ?? null,
        punch?.lastTime ?? null,
        true,
        rules
      );

      records.push({
        key,
        employee: emp,
        pdfEmployee: pdfEmp,
        matchMethod: overriddenId
          ? emp.positionId
            ? 'name_mismatched_id'
            : 'name_missing_id'
          : 'exact_id',
        resolvedId: pdfEmp.employeeId,
        idConfirmed: true,
        nameDiffNote,
        date: punch?.date ?? selectedDate,
        firstTime: punch?.firstTime ?? null,
        lastTime: punch?.lastTime ?? null,
        eveningTime: evalRes.eveningTime,
        eveningEarlyMinutes: evalRes.eveningEarlyMinutes,
        workMinutes: evalRes.workMinutes,
        lateMinutes: evalRes.lateMinutes,
        earlyLeaveMinutes: evalRes.earlyLeaveMinutes,
        status: evalRes.status,
        singleScanHint: evalRes.singleScanHint,
        remark: remarks[key] ?? '',
      });
    } else {
      pendingFallback.push({ emp, key });
    }
  }

  // Pass 2: Smart Name Fallback Matching against remaining unmatched PDF records
  const remainingPdf = pdfResult.employees.filter(
    (p) => !matchedPdfIds.has(p.employeeId)
  );

  for (const { emp, key } of pendingFallback) {
    let bestCandidate: PdfEmployee | null = null;
    let bestScore = 0;

    for (const pdfEmp of remainingPdf) {
      if (matchedPdfIds.has(pdfEmp.employeeId)) continue;
      const score = computeNameSimilarity(emp.fullName, pdfEmp.decodedName);
      if (score > bestScore) {
        bestScore = score;
        bestCandidate = pdfEmp;
      }
    }

    if (bestCandidate && bestScore >= 0.82) {
      matchedPdfIds.add(bestCandidate.employeeId);
      const punch = selectedDate
        ? bestCandidate.punches.find((p) => p.date === selectedDate) ?? null
        : bestCandidate.punches[0] ?? null;

      const matchMethod: MatchMethod = emp.positionId
        ? 'name_mismatched_id'
        : 'name_missing_id';

      const evalRes = evaluateTimes(
        punch?.firstTime ?? null,
        punch?.lastTime ?? null,
        true,
        rules
      );

      records.push({
        key,
        employee: emp,
        pdfEmployee: bestCandidate,
        matchMethod,
        resolvedId: bestCandidate.employeeId,
        idConfirmed: false,
        nameDiffNote:
          matchMethod === 'name_mismatched_id'
            ? `รหัส Excel (${emp.positionId}) ≠ PDF (${bestCandidate.employeeId})`
            : `เติมรหัสจาก PDF อัตโนมัติ (${bestCandidate.employeeId})`,
        date: punch?.date ?? selectedDate,
        firstTime: punch?.firstTime ?? null,
        lastTime: punch?.lastTime ?? null,
        eveningTime: evalRes.eveningTime,
        eveningEarlyMinutes: evalRes.eveningEarlyMinutes,
        workMinutes: evalRes.workMinutes,
        lateMinutes: evalRes.lateMinutes,
        earlyLeaveMinutes: evalRes.earlyLeaveMinutes,
        status: evalRes.status,
        singleScanHint: evalRes.singleScanHint,
        remark: remarks[key] ?? '',
      });
    } else {
      const matchMethod: MatchMethod = emp.positionId
        ? 'unmatched_has_id'
        : 'unmatched_missing_id';

      records.push({
        key,
        employee: emp,
        pdfEmployee: null,
        matchMethod,
        resolvedId: emp.positionId,
        idConfirmed: false,
        nameDiffNote: null,
        date: selectedDate,
        firstTime: null,
        lastTime: null,
        eveningTime: null,
        eveningEarlyMinutes: 0,
        workMinutes: null,
        lateMinutes: 0,
        earlyLeaveMinutes: 0,
        status: 'not_in_pdf',
        singleScanHint: null,
        remark: remarks[key] ?? '',
      });
    }
  }

  // Preserve original Excel row ordering
  records.sort((a, b) => a.employee.rowIndex - b.employee.rowIndex);

  // Collect PDF employees that have no counterpart in Excel
  const unmatchedPdf: UnmatchedPdfEmployee[] = pdfResult.employees
    .filter((p) => !matchedPdfIds.has(p.employeeId))
    .map((p) => {
      const punch = selectedDate
        ? p.punches.find((x) => x.date === selectedDate) ?? null
        : p.punches[0] ?? null;
      return {
        pdfEmployee: p,
        date: punch?.date ?? selectedDate,
        firstTime: punch?.firstTime ?? null,
        lastTime: punch?.lastTime ?? null,
      };
    });

  // Compute summary metrics
  let onTime = 0;
  let late = 0;
  let earlyOut = 0;
  let incompleteScan = 0;
  let noScan = 0;
  let notInPdf = 0;
  let eveningScannedCount = 0;
  let eveningEarlyOutCount = 0;
  let eveningMissingOutCount = 0;
  let missingIdMatchedCount = 0;
  let mismatchedIdCount = 0;

  const typeMap = new Map<
    string,
    {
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
  >();

  const positionMap = new Map<string, PositionSummaryRow>();

  for (const r of records) {
    const t = r.employee.employmentType;
    if (!typeMap.has(t)) {
      typeMap.set(t, {
        type: t,
        total: 0,
        onTime: 0,
        present: 0,
        late: 0,
        absent: 0,
        incomplete: 0,
        noScan: 0,
        notInPdf: 0,
      });
    }
    const bucket = typeMap.get(t)!;
    bucket.total++;

    const posName = r.employee.positionTitle.trim() || 'ไม่ระบุตำแหน่ง';
    if (!positionMap.has(posName)) {
      positionMap.set(posName, {
        positionTitle: posName,
        total: 0,
        onTime: 0,
        late: 0,
        absent: 0,
        incomplete: 0,
        noScan: 0,
        notInPdf: 0,
      });
    }
    const posBucket = positionMap.get(posName)!;
    posBucket.total++;

    if (r.matchMethod === 'name_missing_id') missingIdMatchedCount++;
    if (r.matchMethod === 'name_mismatched_id') mismatchedIdCount++;

    if (r.eveningTime !== null) {
      eveningScannedCount++;
      if (r.eveningEarlyMinutes > 0) {
        eveningEarlyOutCount++;
      }
    }

    switch (r.status) {
      case 'on_time':
        onTime++;
        bucket.onTime++;
        bucket.present++;
        posBucket.onTime++;
        break;
      case 'late':
        late++;
        bucket.present++;
        bucket.late++;
        posBucket.late++;
        break;
      case 'early_out':
        earlyOut++;
        bucket.onTime++;
        bucket.present++;
        posBucket.onTime++;
        break;
      case 'late_and_early_out':
        late++;
        earlyOut++;
        bucket.present++;
        bucket.late++;
        posBucket.late++;
        break;
      case 'incomplete_scan':
        incompleteScan++;
        bucket.incomplete++;
        bucket.absent++;
        posBucket.incomplete++;
        posBucket.absent++;
        break;
      case 'no_scan':
        noScan++;
        bucket.noScan++;
        bucket.absent++;
        posBucket.noScan++;
        posBucket.absent++;
        break;
      case 'not_in_pdf':
        notInPdf++;
        bucket.notInPdf++;
        bucket.absent++;
        posBucket.notInPdf++;
        posBucket.absent++;
        break;
    }
  }

  const hasEveningData = eveningScannedCount > 0;
  if (hasEveningData) {
    for (const r of records) {
      if (
        (r.status === 'on_time' || r.status === 'late') &&
        r.eveningTime === null
      ) {
        eveningMissingOutCount++;
      }
    }
  }

  const byEmploymentType = Array.from(typeMap.values()).sort(
    (a, b) => b.total - a.total
  );

  const byPositionTitle = Array.from(positionMap.values()).sort(
    (a, b) =>
      b.late - a.late ||
      b.total - a.total ||
      a.positionTitle.localeCompare(b.positionTitle, 'th')
  );

  const anomaliesCount =
    missingIdMatchedCount +
    mismatchedIdCount +
    incompleteScan +
    unmatchedPdf.length;

  return {
    records,
    unmatchedPdf,
    summary: {
      totalExcel: excelEmployees.length,
      totalPdf: pdfResult.employees.length,
      onTime,
      late,
      earlyOut,
      incompleteScan,
      noScan,
      notInPdf,
      hasEveningData,
      eveningScannedCount,
      eveningEarlyOutCount,
      eveningMissingOutCount,
      anomaliesCount,
      missingIdMatchedCount,
      mismatchedIdCount,
      pdfOnlyCount: unmatchedPdf.length,
      byEmploymentType,
      byPositionTitle,
    },
  };
}

export function getStatusLabel(
  status: AttendanceStatus,
  auditMode: 'morning' | 'full_day' = 'morning'
): string {
  switch (status) {
    case 'on_time':
      return auditMode === 'morning' ? 'เข้างานทันเวลา' : 'มาปกติ';
    case 'late':
      return 'มาสาย';
    case 'early_out':
      return 'กลับก่อนเวลา';
    case 'late_and_early_out':
      return 'สายและกลับก่อน';
    case 'incomplete_scan':
      return auditMode === 'morning' ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ';
    case 'no_scan':
      return auditMode === 'morning' ? 'ไม่พบเวลาสแกนเช้า' : 'ไม่พบเวลาสแกน';
    case 'not_in_pdf':
      return 'ไม่พบใน PDF';
  }
}

export function getMatchMethodLabel(method: MatchMethod): string {
  switch (method) {
    case 'exact_id':
      return 'ตรงเลขตำแหน่ง';
    case 'name_missing_id':
      return 'เทียบชื่อ (ไม่มีรหัสใน Excel)';
    case 'name_mismatched_id':
      return 'รหัสไม่ตรงกัน (เทียบชื่อ)';
    case 'unmatched_missing_id':
      return 'ไม่มีเลขตำแหน่งและไม่พบใน PDF';
    case 'unmatched_has_id':
      return 'ไม่พบเลขตำแหน่งนี้ใน PDF';
  }
}
