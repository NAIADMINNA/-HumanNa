import * as XLSX from 'xlsx';
import type {
  AttendanceRules,
  AttendanceSummary,
  AuditMode,
  MatchedAttendanceRecord,
  PdfEmployee,
  UnmatchedPdfEmployee,
} from '../types/attendance';
import type {
  DailyAuditSnapshot,
  EmployeeMonthlyRollup,
} from './dailyArchive';
import {
  formatDurationThai,
  getMatchMethodLabel,
  getMorningSlotMeta,
  getStatusLabel,
} from './matcher';

function safeSheetName(name: string): string {
  // Excel sheet names max 31 chars and cannot contain : \ / ? * [ ]
  return name.replace(/[:\\/?*[\]]/g, '-').slice(0, 31);
}

export interface DualAttendanceExportData {
  rules: AttendanceRules;
  primaryRecords: MatchedAttendanceRecord[];
  primarySummary: AttendanceSummary;
  secondaryRecords: MatchedAttendanceRecord[];
  secondarySummary: AttendanceSummary;
}

export interface DualSnapshotExportData {
  rules: AttendanceRules;
  primarySnapshot: DailyAuditSnapshot;
  secondarySnapshot: DailyAuditSnapshot;
}

export interface DualMonthlyExportData {
  rules: AttendanceRules;
  primarySnapshots: DailyAuditSnapshot[];
  primaryRollups: EmployeeMonthlyRollup[];
  secondarySnapshots: DailyAuditSnapshot[];
  secondaryRollups: EmployeeMonthlyRollup[];
}

export function buildDailyMorningBriefingText(
  records: MatchedAttendanceRecord[],
  summary: AttendanceSummary,
  dateLabel: string,
  rules: AttendanceRules
): string {
  const isMorning = rules.auditMode === 'morning';
  const activeMeta = getMorningSlotMeta(rules, rules.activeMorningSlot);
  const title = isMorning
    ? `รายงานตรวจสอบเวลาเข้าปฏิบัติงานภาคเช้า ประจำวันที่ ${dateLabel}`
    : `รายงานตรวจสอบเวลาปฏิบัติงานประจำวันที่ ${dateLabel}`;

  const ruleText = rules.enableFlexGovernmentHours
    ? isMorning
      ? 'โหมดเหลื่อมเวลาราชการ (เข้างานไม่เกิน 09:30 น.)'
      : 'โหมดเหลื่อมเวลาราชการ (07:30-15:30 / 08:30-16:30 / 09:30-17:30)'
    : isMorning
    ? `${activeMeta.label} — เกณฑ์เข้างานไม่เกิน ${activeMeta.time} น.${
        rules.lateGraceMinutes > 0 ? ` (ผ่อนผัน ${rules.lateGraceMinutes} นาที)` : ''
      }`
    : `${activeMeta.label} — เกณฑ์เวลาปฏิบัติงาน ${activeMeta.time} - ${rules.workEnd} น.`;

  const lateList = records.filter(
    (r) => r.status === 'late' || r.status === 'late_and_early_out'
  );
  const missingMorningList = records.filter((r) => r.status === 'incomplete_scan');
  const noScanList = records.filter((r) => r.status === 'no_scan');

  const lines: string[] = [
    title,
    ruleText,
    `────────────────────`,
    `• บุคลากรทั้งหมด (ตามทะเบียนรายชื่อ): ${summary.totalExcel} คน`,
    `• ${isMorning ? 'เข้างานทันเวลา' : 'มาปฏิบัติงานปกติ'}: ${summary.onTime} คน`,
    `• มาสาย: ${summary.late} คน`,
    `• ${isMorning ? 'ไม่พบสแกนช่วงเช้า (พบเฉพาะเวลาบ่าย/เย็น)' : 'สแกนเวลาไม่ครบ (1 ครั้ง)'}: ${summary.incompleteScan} คน`,
    `• ${isMorning ? 'ช่องเวลาว่างใน PDF (มีชื่อแต่ไม่มีเวลา เช่น ลา/ไปราชการ/ลืมสแกน)' : 'ช่องเวลาว่างใน PDF (ไม่พบเวลาสแกน)'}: ${summary.noScan} คน`,
    `• ไม่มีรายชื่อในไฟล์ PDF: ${summary.notInPdf} คน`,
  ];

  if (summary.hasEveningData) {
    lines.push(
      '',
      `สรุปเวลารอบเย็นเพิ่มเติม (พบข้อมูลรอบเย็นในไฟล์):`,
      `• สแกนออกรอบเย็นแล้ว: ${summary.eveningScannedCount} คน`,
      `• กลับก่อนเวลา (${rules.workEnd} น.): ${summary.eveningEarlyOutCount} คน`,
      `• เข้าเช้าแต่ไม่พบสแกนออกรอบเย็น: ${summary.eveningMissingOutCount} คน`
    );
  }

  if (summary.byEmploymentType.length > 0) {
    lines.push('', `สรุปแยกตามประเภทบุคลากร (${summary.byEmploymentType.length} กลุ่ม):`);
    summary.byEmploymentType.forEach((g) => {
      lines.push(
        `  • ${g.type} จำนวน ${g.total} คน | มาทันเวลา ${g.onTime} คน | มาสาย ${g.late} คน | ไม่มา/ไม่พบสแกน ${g.absent} คน`
      );
    });
  }

  if (lateList.length > 0) {
    lines.push('', `รายชื่อผู้มาสายตามเกณฑ์ ${activeMeta.time} น. (${lateList.length} คน):`);
    lateList.forEach((r, idx) => {
      const pos = r.employee.positionTitle || 'ไม่ระบุตำแหน่ง';
      const rem = r.remark ? ` [${r.remark}]` : '';
      lines.push(
        `  ${idx + 1}. ${r.employee.fullName} — ${pos} · เวลา ${r.firstTime ?? '-'} น. (สาย ${r.lateMinutes} นาที)${rem}`
      );
    });
  }

  if (missingMorningList.length > 0) {
    lines.push(
      '',
      `${isMorning ? 'ไม่พบสแกนช่วงเช้า' : 'สแกนไม่ครบ'} (${missingMorningList.length} คน):`
    );
    missingMorningList.forEach((r, idx) => {
      const pos = r.employee.positionTitle || 'ไม่ระบุตำแหน่ง';
      const rem = r.remark ? ` [${r.remark}]` : '';
      lines.push(
        `  ${idx + 1}. ${r.employee.fullName} — ${pos} · พบเวลา ${r.firstTime ?? r.lastTime ?? '-'} น.${rem}`
      );
    });
  }

  if (summary.byPositionTitle.length > 0) {
    lines.push('', `สรุปแยกตามตำแหน่งงาน (${summary.byPositionTitle.length} ตำแหน่ง):`);
    summary.byPositionTitle.forEach((pos) => {
      lines.push(
        `  • ${pos.positionTitle} จำนวน ${pos.total} คน | มาทัน ${pos.onTime} | มาสาย ${pos.late} | ไม่มา/ไม่พบสแกน ${pos.absent}`
      );
    });
  }

  const explainedNoScan = noScanList.filter((r) => r.remark.trim() !== '').length;
  if (noScanList.length > 0) {
    lines.push(
      '',
      `กลุ่มช่องเวลาว่างใน PDF ${noScanList.length} คน (ระบุเหตุผลลา/ไปราชการแล้ว ${explainedNoScan} คน, รอตรวจสอบ ${noScanList.length - explainedNoScan} คน)`
    );
  }

  return lines.join('\n');
}

export function buildDualDailyMorningBriefingText(
  primaryRecords: MatchedAttendanceRecord[],
  primarySummary: AttendanceSummary,
  secondaryRecords: MatchedAttendanceRecord[],
  secondarySummary: AttendanceSummary,
  dateLabel: string,
  rules: AttendanceRules
): string {
  const m1 = getMorningSlotMeta(rules, 'primary');
  const m2 = getMorningSlotMeta(rules, 'secondary');
  const absent1 =
    primarySummary.incompleteScan +
    primarySummary.noScan +
    primarySummary.notInPdf;
  const absent2 =
    secondarySummary.incompleteScan +
    secondarySummary.noScan +
    secondarySummary.notInPdf;

  const lateList1 = primaryRecords.filter(
    (r) => r.status === 'late' || r.status === 'late_and_early_out'
  );
  const lateList2 = secondaryRecords.filter(
    (r) => r.status === 'late' || r.status === 'late_and_early_out'
  );

  const lines: string[] = [
    `รายงานตรวจสอบเวลาเข้าปฏิบัติงานภาคเช้า (ครบ 2 รูปแบบ) ประจำวันที่ ${dateLabel}`,
    `กำหนดเวลาโดยแอดมิน: ${m1.label} และ ${m2.label}`,
    `════════════════════════════`,
    `สรุปเปรียบเทียบ 2 รูปแบบ (บุคลากรทั้งหมด ${primarySummary.totalExcel} คน):`,
    `  [1] ${m1.label} (ไม่เกิน ${m1.time} น.)`,
    `      • ทันเวลา ${primarySummary.onTime} คน | มาสาย ${primarySummary.late} คน | ไม่มา/ไม่พบสแกน ${absent1} คน`,
    `  [2] ${m2.label} (ไม่เกิน ${m2.time} น.)`,
    `      • ทันเวลา ${secondarySummary.onTime} คน | มาสาย ${secondarySummary.late} คน | ไม่มา/ไม่พบสแกน ${absent2} คน`,
    `────────────────────────────`,
  ];

  // Format 1 late list
  lines.push(`▸ รายชื่อผู้มาสายตาม ${m1.shortLabel} (${lateList1.length} คน):`);
  if (lateList1.length === 0) {
    lines.push(`  • ไม่มีผู้มาสาย`);
  } else {
    lateList1.forEach((r, idx) => {
      const pos = r.employee.positionTitle || 'ไม่ระบุตำแหน่ง';
      const rem = r.remark ? ` [${r.remark}]` : '';
      lines.push(
        `  ${idx + 1}. ${r.employee.fullName} — ${pos} · ${r.firstTime ?? '-'} น. (สาย ${r.lateMinutes} นาที)${rem}`
      );
    });
  }

  // Format 2 late list
  lines.push('', `▸ รายชื่อผู้มาสายตาม ${m2.shortLabel} (${lateList2.length} คน):`);
  if (lateList2.length === 0) {
    lines.push(`  • ไม่มีผู้มาสาย`);
  } else {
    lateList2.forEach((r, idx) => {
      const pos = r.employee.positionTitle || 'ไม่ระบุตำแหน่ง';
      const rem = r.remark ? ` [${r.remark}]` : '';
      lines.push(
        `  ${idx + 1}. ${r.employee.fullName} — ${pos} · ${r.firstTime ?? '-'} น. (สาย ${r.lateMinutes} นาที)${rem}`
      );
    });
  }

  // Employment type comparison
  if (primarySummary.byEmploymentType.length > 0) {
    const secByType = new Map(
      secondarySummary.byEmploymentType.map((g) => [g.type, g])
    );
    lines.push('', `สรุปแยกตามประเภทบุคลากร (เปรียบเทียบ ${m1.time} vs ${m2.time} น.):`);
    primarySummary.byEmploymentType.forEach((g1) => {
      const g2 = secByType.get(g1.type);
      lines.push(
        `  • ${g1.type} (${g1.total} คน) | ${m1.time}: ทัน ${g1.onTime} / สาย ${g1.late} | ${m2.time}: ทัน ${g2?.onTime ?? 0} / สาย ${g2?.late ?? 0} | ไม่มา ${g1.absent}`
      );
    });
  }

  return lines.join('\n');
}

function buildAuditSheetRows(
  records: MatchedAttendanceRecord[],
  summary: AttendanceSummary,
  reportDate: string,
  auditMode: AuditMode,
  thresholdLabel?: string
): Array<Record<string, string | number>> {
  const isMorning = auditMode === 'morning';
  return records.map((r, index) => {
    const base: Record<string, string | number> = {
      ลำดับ: index + 1,
      วันที่: reportDate || r.date,
      ...(thresholdLabel ? { เกณฑ์เวลา: thresholdLabel } : {}),
      เลขตำแหน่ง_Excel: r.employee.positionId || '(ว่าง)',
      รหัสอ้างอิง_PDF: r.resolvedId || '—',
      'ชื่อ-สกุล': r.employee.fullName,
      ตำแหน่ง: r.employee.positionTitle,
      ประเภท: r.employee.employmentType,
      เวลาเข้างาน_เช้า: r.firstTime ?? '—',
    };
    if (!isMorning) {
      base['เวลาออกงาน'] = r.lastTime ?? '—';
      base['ระยะเวลาปฏิบัติงาน'] = formatDurationThai(r.workMinutes);
    } else if (summary.hasEveningData) {
      base['เวลาออกงาน_รอบเย็น'] = r.eveningTime ?? '—';
      base['ระยะเวลาปฏิบัติงาน'] = formatDurationThai(r.workMinutes);
    }
    base['สาย (นาที)'] = r.lateMinutes > 0 ? r.lateMinutes : '';
    if (!isMorning) {
      base['กลับก่อน (นาที)'] = r.earlyLeaveMinutes > 0 ? r.earlyLeaveMinutes : '';
    } else if (summary.hasEveningData) {
      base['กลับก่อนเวลา (นาที)'] =
        r.eveningEarlyMinutes > 0 ? r.eveningEarlyMinutes : '';
    }
    base['สถานะตรวจสอบ'] = getStatusLabel(r.status, auditMode);
    base['การเชื่อมโยงข้อมูล'] = getMatchMethodLabel(r.matchMethod);
    base['หมายเหตุระบบ'] = r.singleScanHint || r.nameDiffNote || '';
    base['หมายเหตุเจ้าหน้าที่'] = r.remark || '';
    return base;
  });
}

function buildAttentionSheetRows(
  records: MatchedAttendanceRecord[],
  reportDate: string,
  auditMode: AuditMode,
  thresholdLabel?: string
): Array<Record<string, string | number>> {
  const attentionRecords = records.filter(
    (r) =>
      r.status === 'late' ||
      r.status === 'late_and_early_out' ||
      r.status === 'early_out' ||
      r.status === 'incomplete_scan' ||
      r.status === 'no_scan'
  );
  if (attentionRecords.length === 0) {
    return [{ หมายเหตุ: `ไม่พบรายชื่อมาสายหรือขาดสแกน${thresholdLabel ? ` (${thresholdLabel})` : ''}` }];
  }
  return attentionRecords.map((r, i) => ({
    ลำดับ: i + 1,
    วันที่: reportDate || r.date,
    ...(thresholdLabel ? { เกณฑ์เวลา: thresholdLabel } : {}),
    'ชื่อ-สกุล': r.employee.fullName,
    ตำแหน่ง: r.employee.positionTitle,
    ประเภท: r.employee.employmentType,
    เวลาเข้างาน: r.firstTime ?? '—',
    'สาย (นาที)': r.lateMinutes > 0 ? r.lateMinutes : '',
    สถานะ: getStatusLabel(r.status, auditMode),
    หมายเหตุเจ้าหน้าที่: r.remark || '',
    ข้อสังเกตระบบ: r.singleScanHint || '',
  }));
}

export function exportAttendanceToExcel(
  records: MatchedAttendanceRecord[],
  unmatchedPdf: UnmatchedPdfEmployee[],
  summary: AttendanceSummary,
  reportDate: string,
  auditMode: AuditMode = 'morning',
  dualData?: DualAttendanceExportData
): void {
  const wb = XLSX.utils.book_new();
  const safeDate = (reportDate || 'report').replace(/[^\dA-Za-z_-]/g, '-');
  const isMorning = auditMode === 'morning';

  if (dualData) {
    const m1 = getMorningSlotMeta(dualData.rules, 'primary');
    const m2 = getMorningSlotMeta(dualData.rules, 'secondary');
    const absent1 =
      dualData.primarySummary.incompleteScan +
      dualData.primarySummary.noScan +
      dualData.primarySummary.notInPdf;
    const absent2 =
      dualData.secondarySummary.incompleteScan +
      dualData.secondarySummary.noScan +
      dualData.secondarySummary.notInPdf;

    // Sheet 1: Side-by-side Dual Comparison Overview
    const compareRows = [
      {
        รูปแบบเกณฑ์เวลา: m1.label,
        เวลาเข้างานที่กำหนด: `${m1.time} น.`,
        วันที่: reportDate,
        บุคลากรทั้งหมด: dualData.primarySummary.totalExcel,
        มาทันเวลา: dualData.primarySummary.onTime,
        มาสาย: dualData.primarySummary.late,
        'ไม่มา/ไม่พบสแกน (รวม)': absent1,
        [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']:
          dualData.primarySummary.incompleteScan,
        ช่องเวลาว่างใน_PDF: dualData.primarySummary.noScan,
        ไม่พบในไฟล์_PDF: dualData.primarySummary.notInPdf,
      },
      {
        รูปแบบเกณฑ์เวลา: m2.label,
        เวลาเข้างานที่กำหนด: `${m2.time} น.`,
        วันที่: reportDate,
        บุคลากรทั้งหมด: dualData.secondarySummary.totalExcel,
        มาทันเวลา: dualData.secondarySummary.onTime,
        มาสาย: dualData.secondarySummary.late,
        'ไม่มา/ไม่พบสแกน (รวม)': absent2,
        [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']:
          dualData.secondarySummary.incompleteScan,
        ช่องเวลาว่างใน_PDF: dualData.secondarySummary.noScan,
        ไม่พบในไฟล์_PDF: dualData.secondarySummary.notInPdf,
      },
    ];
    const wsCompare = XLSX.utils.json_to_sheet(compareRows);
    wsCompare['!cols'] = [
      { wch: 28 },
      { wch: 18 },
      { wch: 14 },
      { wch: 15 },
      { wch: 13 },
      { wch: 11 },
      { wch: 22 },
      { wch: 16 },
      { wch: 18 },
      { wch: 16 },
    ];
    XLSX.utils.book_append_sheet(
      wb,
      wsCompare,
      safeSheetName(`เปรียบเทียบ_${m1.timeDot}_vs_${m2.timeDot}`)
    );

    // Format 1 sheets
    const ws1 = XLSX.utils.json_to_sheet(
      buildAuditSheetRows(
        dualData.primaryRecords,
        dualData.primarySummary,
        reportDate,
        auditMode,
        m1.shortLabel
      )
    );
    ws1['!cols'] = [
      { wch: 7 },
      { wch: 13 },
      { wch: 20 },
      { wch: 16 },
      { wch: 15 },
      { wch: 30 },
      { wch: 28 },
      { wch: 18 },
      { wch: 15 },
      { wch: 12 },
      { wch: 18 },
      { wch: 24 },
      { wch: 30 },
      { wch: 24 },
    ];
    XLSX.utils.book_append_sheet(
      wb,
      ws1,
      safeSheetName(`ตรวจเวลา_${m1.timeDot}`)
    );

    const wsAtt1 = XLSX.utils.json_to_sheet(
      buildAttentionSheetRows(
        dualData.primaryRecords,
        reportDate,
        auditMode,
        m1.shortLabel
      )
    );
    wsAtt1['!cols'] = [
      { wch: 7 },
      { wch: 13 },
      { wch: 20 },
      { wch: 30 },
      { wch: 28 },
      { wch: 18 },
      { wch: 13 },
      { wch: 11 },
      { wch: 18 },
      { wch: 24 },
      { wch: 30 },
    ];
    XLSX.utils.book_append_sheet(
      wb,
      wsAtt1,
      safeSheetName(`สาย-ไม่สแกน_${m1.timeDot}`)
    );

    // Format 2 sheets
    const ws2 = XLSX.utils.json_to_sheet(
      buildAuditSheetRows(
        dualData.secondaryRecords,
        dualData.secondarySummary,
        reportDate,
        auditMode,
        m2.shortLabel
      )
    );
    ws2['!cols'] = ws1['!cols'];
    XLSX.utils.book_append_sheet(
      wb,
      ws2,
      safeSheetName(`ตรวจเวลา_${m2.timeDot}`)
    );

    const wsAtt2 = XLSX.utils.json_to_sheet(
      buildAttentionSheetRows(
        dualData.secondaryRecords,
        reportDate,
        auditMode,
        m2.shortLabel
      )
    );
    wsAtt2['!cols'] = wsAtt1['!cols'];
    XLSX.utils.book_append_sheet(
      wb,
      wsAtt2,
      safeSheetName(`สาย-ไม่สแกน_${m2.timeDot}`)
    );

    // Dual Summary by Employment Type
    const secTypeMap = new Map(
      dualData.secondarySummary.byEmploymentType.map((b) => [b.type, b])
    );
    const typeRows = dualData.primarySummary.byEmploymentType.map((b1) => {
      const b2 = secTypeMap.get(b1.type);
      return {
        วันที่: reportDate,
        ประเภทบุคลากร: b1.type,
        จำนวนทั้งหมด: b1.total,
        [`มาทันเวลา (${m1.time})`]: b1.onTime,
        [`มาสาย (${m1.time})`]: b1.late,
        [`มาทันเวลา (${m2.time})`]: b2?.onTime ?? 0,
        [`มาสาย (${m2.time})`]: b2?.late ?? 0,
        'ไม่มา/ไม่พบสแกน (รวม)': b1.absent,
        [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: b1.incomplete,
        ช่องเวลาว่างใน_PDF: b1.noScan,
        ไม่พบในไฟล์_PDF: b1.notInPdf,
      };
    });
    typeRows.push({
      วันที่: reportDate,
      ประเภทบุคลากร: 'รวมทั้งหมด',
      จำนวนทั้งหมด: dualData.primarySummary.totalExcel,
      [`มาทันเวลา (${m1.time})`]: dualData.primarySummary.onTime,
      [`มาสาย (${m1.time})`]: dualData.primarySummary.late,
      [`มาทันเวลา (${m2.time})`]: dualData.secondarySummary.onTime,
      [`มาสาย (${m2.time})`]: dualData.secondarySummary.late,
      'ไม่มา/ไม่พบสแกน (รวม)': absent1,
      [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']:
        dualData.primarySummary.incompleteScan,
      ช่องเวลาว่างใน_PDF: dualData.primarySummary.noScan,
      ไม่พบในไฟล์_PDF: dualData.primarySummary.notInPdf,
    });
    const wsType = XLSX.utils.json_to_sheet(typeRows);
    wsType['!cols'] = [
      { wch: 13 },
      { wch: 22 },
      { wch: 14 },
      { wch: 16 },
      { wch: 14 },
      { wch: 16 },
      { wch: 14 },
      { wch: 20 },
      { wch: 16 },
      { wch: 16 },
      { wch: 16 },
    ];
    XLSX.utils.book_append_sheet(wb, wsType, 'สรุปตามประเภท_2เกณฑ์');

    // Dual Summary by Position Title
    const secPosMap = new Map(
      dualData.secondarySummary.byPositionTitle.map((p) => [p.positionTitle, p])
    );
    const posRows = dualData.primarySummary.byPositionTitle.map((p1, idx) => {
      const p2 = secPosMap.get(p1.positionTitle);
      return {
        ลำดับ: idx + 1,
        วันที่: reportDate,
        ตำแหน่ง: p1.positionTitle,
        จำนวนทั้งหมด: p1.total,
        [`มาทันเวลา (${m1.time})`]: p1.onTime,
        [`มาสาย (${m1.time})`]: p1.late,
        [`มาทันเวลา (${m2.time})`]: p2?.onTime ?? 0,
        [`มาสาย (${m2.time})`]: p2?.late ?? 0,
        [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: p1.incomplete,
        ช่องเวลาว่างใน_PDF: p1.noScan,
        ไม่มีชื่อใน_PDF: p1.notInPdf,
      };
    });
    const wsPos = XLSX.utils.json_to_sheet(posRows);
    wsPos['!cols'] = [
      { wch: 7 },
      { wch: 13 },
      { wch: 32 },
      { wch: 14 },
      { wch: 16 },
      { wch: 14 },
      { wch: 16 },
      { wch: 14 },
      { wch: 16 },
      { wch: 16 },
      { wch: 16 },
    ];
    XLSX.utils.book_append_sheet(wb, wsPos, 'สรุปแยกตำแหน่ง_2เกณฑ์');
  } else {
    // Fallback single-format export
    const ws1 = XLSX.utils.json_to_sheet(
      buildAuditSheetRows(records, summary, reportDate, auditMode)
    );
    XLSX.utils.book_append_sheet(wb, ws1, safeSheetName(`ตรวจเวลา_${safeDate}`));

    const wsAttention = XLSX.utils.json_to_sheet(
      buildAttentionSheetRows(records, reportDate, auditMode)
    );
    XLSX.utils.book_append_sheet(
      wb,
      wsAttention,
      safeSheetName(`สาย-ไม่สแกน_${safeDate}`)
    );

    const summaryRows = summary.byEmploymentType.map((b) => ({
      วันที่: reportDate,
      ประเภทบุคลากร: b.type,
      จำนวนทั้งหมด: b.total,
      มาทันเวลา: b.onTime,
      มาสาย: b.late,
      'ไม่มา/ไม่พบสแกน (รวม)': b.absent,
      [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: b.incomplete,
      ช่องเวลาว่างใน_PDF: b.noScan,
      ไม่พบในไฟล์_PDF: b.notInPdf,
    }));
    const ws2 = XLSX.utils.json_to_sheet(summaryRows);
    XLSX.utils.book_append_sheet(
      wb,
      ws2,
      safeSheetName(`สรุปตามประเภท_${safeDate}`)
    );

    const posRows = summary.byPositionTitle.map((p, idx) => ({
      ลำดับ: idx + 1,
      วันที่: reportDate,
      ตำแหน่ง: p.positionTitle,
      จำนวนทั้งหมด: p.total,
      มาทันเวลา: p.onTime,
      มาสาย: p.late,
      [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: p.incomplete,
      ช่องเวลาว่างใน_PDF: p.noScan,
      ไม่มีชื่อใน_PDF: p.notInPdf,
    }));
    const wsPos = XLSX.utils.json_to_sheet(posRows);
    XLSX.utils.book_append_sheet(
      wb,
      wsPos,
      safeSheetName(`สรุปแยกตำแหน่ง_${safeDate}`)
    );
  }

  // Anomalies & PDF-only records
  const anomalyRows: Array<Record<string, string>> = [];
  for (const r of records) {
    if (
      r.matchMethod === 'name_missing_id' ||
      r.matchMethod === 'name_mismatched_id' ||
      r.status === 'incomplete_scan'
    ) {
      anomalyRows.push({
        ประเภทความผิดปกติ:
          r.matchMethod === 'name_mismatched_id'
            ? 'รหัสใน Excel ไม่ตรงกับ PDF'
            : r.matchMethod === 'name_missing_id'
            ? 'ไม่มีเลขตำแหน่งใน Excel (จับคู่จากชื่อ)'
            : isMorning
            ? 'ไม่พบสแกนช่วงเช้า (พบเฉพาะเวลาบ่าย/เย็น)'
            : 'สแกนเวลาไม่ครบ (พบ 1 ครั้ง)',
        รหัส_Excel: r.employee.positionId || '(ว่าง)',
        รหัส_PDF: r.resolvedId || '—',
        'ชื่อ-สกุล': r.employee.fullName,
        เวลาที่พบ: [r.firstTime, r.lastTime].filter(Boolean).join(' - ') || '—',
        รายละเอียด: r.singleScanHint || r.nameDiffNote || '',
      });
    }
  }
  for (const u of unmatchedPdf) {
    anomalyRows.push({
      ประเภทความผิดปกติ: 'พบในไฟล์ PDF แต่ไม่มีชื่อใน Excel',
      รหัส_Excel: '—',
      รหัส_PDF: u.pdfEmployee.employeeId,
      'ชื่อ-สกุล': u.pdfEmployee.decodedName,
      เวลาที่พบ: [u.firstTime, u.lastTime].filter(Boolean).join(' - ') || '—',
      รายละเอียด: `พบใน PDF หน้า ${u.pdfEmployee.pageNumber}`,
    });
  }

  const wsAnom = XLSX.utils.json_to_sheet(
    anomalyRows.length > 0
      ? anomalyRows
      : [{ หมายเหตุ: 'ไม่พบความผิดปกติของข้อมูลในรอบนี้' }]
  );
  wsAnom['!cols'] = [
    { wch: 36 },
    { wch: 14 },
    { wch: 14 },
    { wch: 28 },
    { wch: 16 },
    { wch: 36 },
  ];
  XLSX.utils.book_append_sheet(wb, wsAnom, 'รายการต้องตรวจสอบ');

  const prefix = isMorning
    ? 'รายงานตรวจเวลาเข้างานเช้า'
    : 'รายงานตรวจเวลาปฏิบัติงาน';
  if (dualData) {
    const m1 = getMorningSlotMeta(dualData.rules, 'primary');
    const m2 = getMorningSlotMeta(dualData.rules, 'secondary');
    XLSX.writeFile(
      wb,
      `${prefix}_2เกณฑ์_${m1.timeDot}-${m2.timeDot}_${safeDate}.xlsx`
    );
  } else {
    XLSX.writeFile(wb, `${prefix}_${safeDate}.xlsx`);
  }
}

function buildSnapshotRows(
  snapshot: DailyAuditSnapshot,
  auditMode: AuditMode,
  thresholdLabel?: string
) {
  return snapshot.records.map((r, i) => ({
    ลำดับ: i + 1,
    วันที่: snapshot.thaiDateLabel,
    ...(thresholdLabel ? { เกณฑ์เวลา: thresholdLabel } : {}),
    'ชื่อ-สกุล': r.fullName,
    ตำแหน่ง: r.positionTitle,
    ประเภท: r.employmentType,
    เวลาเข้างาน_เช้า: r.firstTime ?? '—',
    เวลาล่าสุด: r.lastTime ?? '—',
    'สาย (นาที)': r.lateMinutes > 0 ? r.lateMinutes : '',
    สถานะ: getStatusLabel(r.status, auditMode),
    หมายเหตุ: r.remark || '',
  }));
}

function buildSnapshotAttentionRows(
  snapshot: DailyAuditSnapshot,
  auditMode: AuditMode,
  thresholdLabel?: string
) {
  const attention = snapshot.records.filter(
    (r) =>
      r.status === 'late' ||
      r.status === 'late_and_early_out' ||
      r.status === 'incomplete_scan' ||
      r.status === 'no_scan'
  );
  if (attention.length === 0) {
    return [{ หมายเหตุ: `ไม่พบรายชื่อมาสายหรือขาดสแกนในวันนี้${thresholdLabel ? ` (${thresholdLabel})` : ''}` }];
  }
  return attention.map((r, i) => ({
    ลำดับ: i + 1,
    วันที่: snapshot.thaiDateLabel,
    ...(thresholdLabel ? { เกณฑ์เวลา: thresholdLabel } : {}),
    'ชื่อ-สกุล': r.fullName,
    ตำแหน่ง: r.positionTitle,
    ประเภท: r.employmentType,
    เวลาที่พบ: r.firstTime ?? r.lastTime ?? '—',
    'สาย (นาที)': r.lateMinutes > 0 ? r.lateMinutes : '',
    สถานะ: getStatusLabel(r.status, auditMode),
    หมายเหตุ: r.remark || '',
  }));
}

export function exportSingleDaySnapshotToExcel(
  snapshot: DailyAuditSnapshot,
  auditMode: AuditMode = 'morning',
  dualData?: DualSnapshotExportData
): void {
  const wb = XLSX.utils.book_new();
  const safeDate = snapshot.thaiDateLabel.replace(/[^\dA-Za-z_-]/g, '-');
  const isMorning = auditMode === 'morning';

  if (dualData) {
    const m1 = getMorningSlotMeta(dualData.rules, 'primary');
    const m2 = getMorningSlotMeta(dualData.rules, 'secondary');
    const s1 = dualData.primarySnapshot;
    const s2 = dualData.secondarySnapshot;

    // Sheet 1: Comparison Overview
    const wsCompare = XLSX.utils.json_to_sheet([
      {
        รูปแบบเกณฑ์เวลา: m1.label,
        เวลาที่กำหนด: `${m1.time} น.`,
        วันที่: s1.thaiDateLabel,
        บุคลากรทั้งหมด: s1.totalExcel,
        มาทันเวลา: s1.onTime,
        มาสาย: s1.late,
        'ไม่มา/ไม่พบสแกน (รวม)': s1.incompleteScan + s1.noScan + s1.notInPdf,
        [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: s1.incompleteScan,
        ช่องเวลาว่างใน_PDF: s1.noScan,
        ไม่มีชื่อใน_PDF: s1.notInPdf,
      },
      {
        รูปแบบเกณฑ์เวลา: m2.label,
        เวลาที่กำหนด: `${m2.time} น.`,
        วันที่: s2.thaiDateLabel,
        บุคลากรทั้งหมด: s2.totalExcel,
        มาทันเวลา: s2.onTime,
        มาสาย: s2.late,
        'ไม่มา/ไม่พบสแกน (รวม)': s2.incompleteScan + s2.noScan + s2.notInPdf,
        [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: s2.incompleteScan,
        ช่องเวลาว่างใน_PDF: s2.noScan,
        ไม่มีชื่อใน_PDF: s2.notInPdf,
      },
    ]);
    wsCompare['!cols'] = [
      { wch: 28 },
      { wch: 14 },
      { wch: 14 },
      { wch: 15 },
      { wch: 13 },
      { wch: 11 },
      { wch: 22 },
      { wch: 16 },
      { wch: 18 },
      { wch: 16 },
    ];
    XLSX.utils.book_append_sheet(
      wb,
      wsCompare,
      safeSheetName(`เปรียบเทียบ_${m1.timeDot}_vs_${m2.timeDot}`)
    );

    const ws1 = XLSX.utils.json_to_sheet(
      buildSnapshotRows(s1, auditMode, m1.shortLabel)
    );
    const wsAtt1 = XLSX.utils.json_to_sheet(
      buildSnapshotAttentionRows(s1, auditMode, m1.shortLabel)
    );
    const ws2 = XLSX.utils.json_to_sheet(
      buildSnapshotRows(s2, auditMode, m2.shortLabel)
    );
    const wsAtt2 = XLSX.utils.json_to_sheet(
      buildSnapshotAttentionRows(s2, auditMode, m2.shortLabel)
    );
    const dayCols = [
      { wch: 7 },
      { wch: 13 },
      { wch: 20 },
      { wch: 28 },
      { wch: 26 },
      { wch: 18 },
      { wch: 15 },
      { wch: 12 },
      { wch: 11 },
      { wch: 18 },
      { wch: 24 },
    ];
    ws1['!cols'] = dayCols;
    ws2['!cols'] = dayCols;
    XLSX.utils.book_append_sheet(wb, ws1, safeSheetName(`รายวัน_${m1.timeDot}`));
    XLSX.utils.book_append_sheet(
      wb,
      wsAtt1,
      safeSheetName(`สาย-ไม่สแกน_${m1.timeDot}`)
    );
    XLSX.utils.book_append_sheet(wb, ws2, safeSheetName(`รายวัน_${m2.timeDot}`));
    XLSX.utils.book_append_sheet(
      wb,
      wsAtt2,
      safeSheetName(`สาย-ไม่สแกน_${m2.timeDot}`)
    );

    const prefix = isMorning
      ? 'รายงานตรวจเวลาเช้า_รายวัน'
      : 'รายงานตรวจเวลา_รายวัน';
    XLSX.writeFile(
      wb,
      `${prefix}_2เกณฑ์_${m1.timeDot}-${m2.timeDot}_${safeDate}.xlsx`
    );
    return;
  }

  // Fallback single-format snapshot export
  const ws1 = XLSX.utils.json_to_sheet(buildSnapshotRows(snapshot, auditMode));
  XLSX.utils.book_append_sheet(wb, ws1, safeSheetName(`รายวัน_${safeDate}`));

  const ws2 = XLSX.utils.json_to_sheet(
    buildSnapshotAttentionRows(snapshot, auditMode)
  );
  XLSX.utils.book_append_sheet(
    wb,
    ws2,
    safeSheetName(`สาย-ไม่สแกน_${safeDate}`)
  );

  const prefix = isMorning
    ? 'รายงานตรวจเวลาเช้า_รายวัน'
    : 'รายงานตรวจเวลา_รายวัน';
  XLSX.writeFile(wb, `${prefix}_${safeDate}.xlsx`);
}

export function exportAttendanceToCsv(
  records: MatchedAttendanceRecord[],
  reportDate: string,
  auditMode: AuditMode = 'morning',
  dualData?: {
    rules: AttendanceRules;
    primaryRecords: MatchedAttendanceRecord[];
    secondaryRecords: MatchedAttendanceRecord[];
  }
): void {
  const escapeCsv = (val: string | number) => {
    const str = String(val ?? '');
    if (str.includes(',') || str.includes('"') || str.includes('\n')) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  let lines: string[];
  let filenameSuffix = '';

  if (dualData) {
    const m1 = getMorningSlotMeta(dualData.rules, 'primary');
    const m2 = getMorningSlotMeta(dualData.rules, 'secondary');
    const secByKey = new Map(dualData.secondaryRecords.map((r) => [r.key, r]));
    filenameSuffix = `_2เกณฑ์_${m1.timeDot}-${m2.timeDot}`;

    const headers = [
      'ลำดับ',
      'วันที่',
      'เลขตำแหน่ง(Excel)',
      'รหัส(PDF)',
      'ชื่อ-สกุล',
      'ตำแหน่ง',
      'ประเภท',
      'เวลาเข้างาน(เช้า)',
      'เวลาสุดท้าย',
      'ระยะเวลาปฏิบัติงาน',
      `สาย_${m1.time}(นาที)`,
      `สถานะ_${m1.time}`,
      `สาย_${m2.time}(นาที)`,
      `สถานะ_${m2.time}`,
      'หมายเหตุ',
    ];

    lines = [
      headers.map(escapeCsv).join(','),
      ...dualData.primaryRecords.map((r1, i) => {
        const r2 = secByKey.get(r1.key);
        return [
          i + 1,
          reportDate || r1.date,
          r1.employee.positionId,
          r1.resolvedId,
          r1.employee.fullName,
          r1.employee.positionTitle,
          r1.employee.employmentType,
          r1.firstTime ?? '',
          r1.lastTime ?? '',
          formatDurationThai(r1.workMinutes),
          r1.lateMinutes > 0 ? r1.lateMinutes : '',
          getStatusLabel(r1.status, auditMode),
          r2 && r2.lateMinutes > 0 ? r2.lateMinutes : '',
          r2 ? getStatusLabel(r2.status, auditMode) : '',
          r1.remark || r1.singleScanHint || r1.nameDiffNote || '',
        ]
          .map(escapeCsv)
          .join(',');
      }),
    ];
  } else {
    const headers = [
      'ลำดับ',
      'วันที่',
      'เลขตำแหน่ง(Excel)',
      'รหัส(PDF)',
      'ชื่อ-สกุล',
      'ตำแหน่ง',
      'ประเภท',
      'เวลาเข้างาน(เช้า)',
      'เวลาสุดท้าย',
      'ระยะเวลาปฏิบัติงาน',
      'สาย(นาที)',
      'สถานะ',
      'หมายเหตุ',
    ];

    lines = [
      headers.map(escapeCsv).join(','),
      ...records.map((r, i) =>
        [
          i + 1,
          reportDate || r.date,
          r.employee.positionId,
          r.resolvedId,
          r.employee.fullName,
          r.employee.positionTitle,
          r.employee.employmentType,
          r.firstTime ?? '',
          r.lastTime ?? '',
          formatDurationThai(r.workMinutes),
          r.lateMinutes > 0 ? r.lateMinutes : '',
          getStatusLabel(r.status, auditMode),
          r.remark || r.singleScanHint || r.nameDiffNote || '',
        ]
          .map(escapeCsv)
          .join(',')
      ),
    ];
  }

  const blob = new Blob(['\uFEFF' + lines.join('\r\n')], {
    type: 'text/csv;charset=utf-8;',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const safeDate = (reportDate || 'report').replace(/[^\dA-Za-z_-]/g, '-');
  a.href = url;
  a.download = `รายงานตรวจเวลาเช้า${filenameSuffix}_${safeDate}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export function exportPdfExtractedToExcel(
  employees: PdfEmployee[],
  reportDate: string
): void {
  const wb = XLSX.utils.book_new();
  const rows: Array<Record<string, string | number>> = [];
  let seq = 1;

  for (const emp of employees) {
    if (emp.punches.length === 0) {
      rows.push({
        ลำดับ: seq++,
        รหัสพนักงาน: emp.employeeId,
        'ชื่อ-นามสกุล (จาก PDF)': emp.decodedName,
        วันที่: reportDate || '—',
        เวลาแรก: '—',
        เวลาสุดท้าย: '—',
        หน้าใน_PDF: emp.pageNumber,
      });
    } else {
      for (const p of emp.punches) {
        rows.push({
          ลำดับ: seq++,
          รหัสพนักงาน: emp.employeeId,
          'ชื่อ-นามสกุล (จาก PDF)': emp.decodedName,
          วันที่: p.date,
          เวลาแรก: p.firstTime ?? '—',
          เวลาสุดท้าย: p.lastTime ?? '—',
          หน้าใน_PDF: p.pageNumber,
        });
      }
    }
  }

  const ws = XLSX.utils.json_to_sheet(rows);
  ws['!cols'] = [
    { wch: 7 },
    { wch: 15 },
    { wch: 30 },
    { wch: 13 },
    { wch: 11 },
    { wch: 12 },
    { wch: 11 },
  ];
  XLSX.utils.book_append_sheet(wb, ws, 'รายชื่อจากPDF');

  const safeDate = (reportDate || 'pdf').replace(/[^\dA-Za-z_-]/g, '-');
  XLSX.writeFile(wb, `รายชื่อและเวลาจากPDF_${safeDate}.xlsx`);
}

function buildRollupRows(
  rollups: EmployeeMonthlyRollup[],
  thresholdLabel?: string
) {
  return rollups.map((r, i) => ({
    ลำดับ: i + 1,
    ...(thresholdLabel ? { เกณฑ์เวลา: thresholdLabel } : {}),
    'ชื่อ-สกุล': r.fullName,
    ประเภท: r.employmentType,
    ตำแหน่ง: r.positionTitle,
    วันทำการที่ตรวจ: r.totalDaysTracked,
    'มาทันเวลา (วัน)': r.onTimeDays,
    'มาสาย (ครั้ง)': r.lateCount,
    'เวลามาสายรวม (นาที)': r.totalLateMinutes,
    'ไม่มา/ไม่พบสแกน (วัน)':
      r.incompleteScanCount + r.noScanCount + r.notInPdfCount,
    'ระบุหมายเหตุลาแล้ว (วัน)': r.explainedNoScanCount,
  }));
}

function buildMatrixRows(
  snapshots: DailyAuditSnapshot[],
  rollups: EmployeeMonthlyRollup[],
  auditMode: AuditMode
) {
  const isMorning = auditMode === 'morning';
  return rollups.map((r, i) => {
    const row: Record<string, string | number> = {
      ลำดับ: i + 1,
      'ชื่อ-สกุล': r.fullName,
      ประเภท: r.employmentType,
      ตำแหน่ง: r.positionTitle,
    };
    for (const day of snapshots) {
      const cell = r.dailyMap[day.dateKey];
      if (!cell) {
        row[day.thaiDateLabel] = '—';
      } else if (cell.remark) {
        row[day.thaiDateLabel] =
          cell.status === 'no_scan'
            ? cell.remark
            : `${getStatusLabel(cell.status, auditMode)} (${cell.remark})`;
      } else if (cell.status === 'late') {
        row[day.thaiDateLabel] = `สาย +${cell.lateMinutes}น. (${cell.firstTime ?? ''})`;
      } else if (cell.status === 'on_time') {
        row[day.thaiDateLabel] = isMorning
          ? `${cell.firstTime ?? ''}`
          : `${cell.firstTime ?? ''}-${cell.lastTime ?? ''}`;
      } else {
        row[day.thaiDateLabel] = getStatusLabel(cell.status, auditMode);
      }
    }
    return row;
  });
}

export function exportMonthlyReportToExcel(
  snapshots: DailyAuditSnapshot[],
  rollups: EmployeeMonthlyRollup[],
  monthLabel: string,
  auditMode: AuditMode = 'morning',
  dualData?: DualMonthlyExportData
): void {
  const wb = XLSX.utils.book_new();
  const isMorning = auditMode === 'morning';

  if (dualData) {
    const m1 = getMorningSlotMeta(dualData.rules, 'primary');
    const m2 = getMorningSlotMeta(dualData.rules, 'secondary');
    const secByDate = new Map(
      dualData.secondarySnapshots.map((s) => [s.dateKey, s])
    );

    // Sheet 1: Daily overview comparing Format 1 & Format 2 side-by-side
    const dailyRows = dualData.primarySnapshots.map((d1, i) => {
      const d2 = secByDate.get(d1.dateKey);
      return {
        ลำดับ: i + 1,
        วันที่: d1.thaiDateLabel,
        ไฟล์_PDF: d1.pdfFileName,
        บุคลากรทั้งหมด: d1.totalExcel,
        [`ทันเวลา (${m1.time})`]: d1.onTime,
        [`มาสาย (${m1.time})`]: d1.late,
        [`ทันเวลา (${m2.time})`]: d2?.onTime ?? 0,
        [`มาสาย (${m2.time})`]: d2?.late ?? 0,
        'ไม่มา/ไม่พบสแกน (รวม)': d1.incompleteScan + d1.noScan + d1.notInPdf,
        [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: d1.incompleteScan,
        ช่องเวลาว่างใน_PDF: d1.noScan,
        ไม่พบใน_PDF: d1.notInPdf,
      };
    });
    const wsOverview = XLSX.utils.json_to_sheet(dailyRows);
    wsOverview['!cols'] = [
      { wch: 7 },
      { wch: 14 },
      { wch: 24 },
      { wch: 14 },
      { wch: 15 },
      { wch: 14 },
      { wch: 15 },
      { wch: 14 },
      { wch: 20 },
      { wch: 15 },
      { wch: 16 },
      { wch: 13 },
    ];
    XLSX.utils.book_append_sheet(wb, wsOverview, 'ภาพรวมรายวัน_2เกณฑ์');

    // Sheet 2 & 3: Cumulative employee rollups for Format 1 and Format 2
    const wsRollup1 = XLSX.utils.json_to_sheet(
      buildRollupRows(dualData.primaryRollups, m1.shortLabel)
    );
    const rollupCols = [
      { wch: 7 },
      { wch: 20 },
      { wch: 28 },
      { wch: 18 },
      { wch: 28 },
      { wch: 15 },
      { wch: 16 },
      { wch: 13 },
      { wch: 18 },
      { wch: 20 },
      { wch: 20 },
    ];
    wsRollup1['!cols'] = rollupCols;
    XLSX.utils.book_append_sheet(
      wb,
      wsRollup1,
      safeSheetName(`สะสมรายบุคคล_${m1.timeDot}`)
    );

    const wsRollup2 = XLSX.utils.json_to_sheet(
      buildRollupRows(dualData.secondaryRollups, m2.shortLabel)
    );
    wsRollup2['!cols'] = rollupCols;
    XLSX.utils.book_append_sheet(
      wb,
      wsRollup2,
      safeSheetName(`สะสมรายบุคคล_${m2.timeDot}`)
    );

    // Sheet 4 & 5: Matrix sheets for Format 1 and Format 2
    const matrixCols = [
      { wch: 7 },
      { wch: 28 },
      { wch: 18 },
      { wch: 28 },
      ...dualData.primarySnapshots.map(() => ({ wch: 16 })),
    ];
    const wsMat1 = XLSX.utils.json_to_sheet(
      buildMatrixRows(
        dualData.primarySnapshots,
        dualData.primaryRollups,
        auditMode
      )
    );
    wsMat1['!cols'] = matrixCols;
    XLSX.utils.book_append_sheet(
      wb,
      wsMat1,
      safeSheetName(`Matrix_${m1.timeDot}`)
    );

    const wsMat2 = XLSX.utils.json_to_sheet(
      buildMatrixRows(
        dualData.secondarySnapshots,
        dualData.secondaryRollups,
        auditMode
      )
    );
    wsMat2['!cols'] = matrixCols;
    XLSX.utils.book_append_sheet(
      wb,
      wsMat2,
      safeSheetName(`Matrix_${m2.timeDot}`)
    );

    // Per-day worksheets with both 08:30 and 08:40 columns side-by-side
    for (const day1 of dualData.primarySnapshots) {
      const day2 = secByDate.get(day1.dateKey);
      const secRecByKey = new Map(
        (day2?.records ?? []).map((r) => [r.key, r])
      );
      const safeDay = day1.thaiDateLabel.replace(/[^\dA-Za-z_-]/g, '-');
      const dayRows = day1.records.map((r1, idx) => {
        const r2 = secRecByKey.get(r1.key);
        return {
          ลำดับ: idx + 1,
          วันที่: day1.thaiDateLabel,
          'ชื่อ-สกุล': r1.fullName,
          ประเภท: r1.employmentType,
          ตำแหน่ง: r1.positionTitle,
          เวลาเข้างาน_เช้า: r1.firstTime ?? '—',
          เวลาล่าสุด: r1.lastTime ?? '—',
          [`สาย_${m1.time} (นาที)`]: r1.lateMinutes > 0 ? r1.lateMinutes : '',
          [`สถานะ (${m1.time})`]: getStatusLabel(r1.status, auditMode),
          [`สาย_${m2.time} (นาที)`]:
            r2 && r2.lateMinutes > 0 ? r2.lateMinutes : '',
          [`สถานะ (${m2.time})`]: r2
            ? getStatusLabel(r2.status, auditMode)
            : '—',
          หมายเหตุ: r1.remark || '',
        };
      });
      const wsDay = XLSX.utils.json_to_sheet(dayRows);
      wsDay['!cols'] = [
        { wch: 7 },
        { wch: 13 },
        { wch: 28 },
        { wch: 18 },
        { wch: 28 },
        { wch: 15 },
        { wch: 12 },
        { wch: 15 },
        { wch: 18 },
        { wch: 15 },
        { wch: 18 },
        { wch: 24 },
      ];
      XLSX.utils.book_append_sheet(wb, wsDay, safeSheetName(`วัน_${safeDay}`));
    }

    const safeMonth = monthLabel.replace(/\s+/g, '_');
    XLSX.writeFile(
      wb,
      `รายงานตรวจเวลา_2เกณฑ์_${m1.timeDot}-${m2.timeDot}_${safeMonth}.xlsx`
    );
    return;
  }

  // Fallback single-format monthly workbook
  const dailyRows = snapshots.map((d, i) => ({
    ลำดับ: i + 1,
    วันที่: d.thaiDateLabel,
    ไฟล์_PDF: d.pdfFileName,
    บุคลากรทั้งหมด: d.totalExcel,
    มาทันเวลา: d.onTime,
    มาสาย: d.late,
    'ไม่มา/ไม่พบสแกน (รวม)': d.incompleteScan + d.noScan + d.notInPdf,
    [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: d.incompleteScan,
    ช่องเวลาว่างใน_PDF: d.noScan,
    ไม่พบใน_PDF: d.notInPdf,
  }));
  const ws1 = XLSX.utils.json_to_sheet(dailyRows);
  XLSX.utils.book_append_sheet(wb, ws1, 'สรุปภาพรวมรายวัน');

  const ws2 = XLSX.utils.json_to_sheet(buildRollupRows(rollups));
  XLSX.utils.book_append_sheet(wb, ws2, 'สถิติสะสมรายบุคคล');

  const ws3 = XLSX.utils.json_to_sheet(
    buildMatrixRows(snapshots, rollups, auditMode)
  );
  XLSX.utils.book_append_sheet(wb, ws3, 'ตารางรายวัน_Matrix');

  const safeMonth = monthLabel.replace(/\s+/g, '_');
  XLSX.writeFile(wb, `รายงานตรวจเวลาแยกตามรายวัน_${safeMonth}.xlsx`);
}
