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
  getStatusLabel,
} from './matcher';

function safeSheetName(name: string): string {
  // Excel sheet names max 31 chars and cannot contain : \ / ? * [ ]
  return name.replace(/[:\\/?*[\]]/g, '-').slice(0, 31);
}

export function buildDailyMorningBriefingText(
  records: MatchedAttendanceRecord[],
  summary: AttendanceSummary,
  dateLabel: string,
  rules: AttendanceRules
): string {
  const isMorning = rules.auditMode === 'morning';
  const title = isMorning
    ? `รายงานตรวจสอบเวลาเข้าปฏิบัติงานภาคเช้า ประจำวันที่ ${dateLabel}`
    : `รายงานตรวจสอบเวลาปฏิบัติงานประจำวันที่ ${dateLabel}`;

  const ruleText = rules.enableFlexGovernmentHours
    ? isMorning
      ? 'โหมดเหลื่อมเวลาราชการ (เข้างานไม่เกิน 09:30 น.)'
      : 'โหมดเหลื่อมเวลาราชการ (07:30-15:30 / 08:30-16:30 / 09:30-17:30)'
    : isMorning
    ? `เกณฑ์เวลาเข้างานไม่เกิน ${rules.workStart} น.${
        rules.lateGraceMinutes > 0 ? ` (ผ่อนผัน ${rules.lateGraceMinutes} นาที)` : ''
      }`
    : `เกณฑ์เวลาปฏิบัติงาน ${rules.workStart} - ${rules.workEnd} น.`;

  const lateList = records.filter(
    (r) => r.status === 'late' || r.status === 'late_and_early_out'
  );
  const missingMorningList = records.filter((r) => r.status === 'incomplete_scan');
  const noScanList = records.filter((r) => r.status === 'no_scan');

  const lines: string[] = [
    title,
    ruleText,
    `────────────────────`,
    `• บุคลากรทั้งหมด (ตามทะเบียน Excel): ${summary.totalExcel} คน`,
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
    lines.push('', `รายชื่อผู้มาสาย (${lateList.length} คน):`);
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

export function exportAttendanceToExcel(
  records: MatchedAttendanceRecord[],
  unmatchedPdf: UnmatchedPdfEmployee[],
  summary: AttendanceSummary,
  reportDate: string,
  auditMode: AuditMode = 'morning'
): void {
  const wb = XLSX.utils.book_new();
  const safeDate = (reportDate || 'report').replace(/[^\dA-Za-z_-]/g, '-');
  const isMorning = auditMode === 'morning';

  // Sheet 1: Full daily attendance audit table
  const auditRows = records.map((r, index) => {
    const base: Record<string, string | number> = {
      ลำดับ: index + 1,
      วันที่: reportDate || r.date,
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

  const ws1 = XLSX.utils.json_to_sheet(auditRows);
  ws1['!cols'] = [
    { wch: 7 },
    { wch: 13 },
    { wch: 16 },
    { wch: 15 },
    { wch: 30 },
    { wch: 28 },
    { wch: 18 },
    { wch: 15 },
    { wch: 14 },
    { wch: 12 },
    { wch: 18 },
    { wch: 24 },
    { wch: 32 },
    { wch: 24 },
  ];
  XLSX.utils.book_append_sheet(
    wb,
    ws1,
    safeSheetName(`ตรวจเวลา_${safeDate}`)
  );

  // Sheet 2: Action list (Late + Missing Morning Scan + No Scan) separated for daily reporting
  const attentionRecords = records.filter(
    (r) =>
      r.status === 'late' ||
      r.status === 'late_and_early_out' ||
      r.status === 'early_out' ||
      r.status === 'incomplete_scan' ||
      r.status === 'no_scan'
  );
  const attentionRows =
    attentionRecords.length > 0
      ? attentionRecords.map((r, i) => ({
          ลำดับ: i + 1,
          วันที่: reportDate || r.date,
          'ชื่อ-สกุล': r.employee.fullName,
          ตำแหน่ง: r.employee.positionTitle,
          ประเภท: r.employee.employmentType,
          เวลาเข้างาน: r.firstTime ?? '—',
          'สาย (นาที)': r.lateMinutes > 0 ? r.lateMinutes : '',
          สถานะ: getStatusLabel(r.status, auditMode),
          หมายเหตุเจ้าหน้าที่: r.remark || '',
          ข้อสังเกตระบบ: r.singleScanHint || '',
        }))
      : [{ หมายเหตุ: 'ไม่พบรายชื่อมาสายหรือขาดสแกนในวันนี้' }];

  const wsAttention = XLSX.utils.json_to_sheet(attentionRows);
  wsAttention['!cols'] = [
    { wch: 7 },
    { wch: 13 },
    { wch: 30 },
    { wch: 28 },
    { wch: 18 },
    { wch: 13 },
    { wch: 11 },
    { wch: 18 },
    { wch: 24 },
    { wch: 32 },
  ];
  XLSX.utils.book_append_sheet(
    wb,
    wsAttention,
    safeSheetName(`สาย-ไม่สแกน_${safeDate}`)
  );

  // Sheet 3: Summary by employment type (จำนวนทั้งหมด / มาทันเวลา / มาสาย / ไม่มา-ไม่พบสแกน)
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
  summaryRows.push({
    วันที่: reportDate,
    ประเภทบุคลากร: 'รวมทั้งหมด',
    จำนวนทั้งหมด: summary.totalExcel,
    มาทันเวลา: summary.onTime,
    มาสาย: summary.late,
    'ไม่มา/ไม่พบสแกน (รวม)':
      summary.incompleteScan + summary.noScan + summary.notInPdf,
    [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: summary.incompleteScan,
    ช่องเวลาว่างใน_PDF: summary.noScan,
    ไม่พบในไฟล์_PDF: summary.notInPdf,
  });

  const ws2 = XLSX.utils.json_to_sheet(summaryRows);
  ws2['!cols'] = [
    { wch: 13 },
    { wch: 22 },
    { wch: 14 },
    { wch: 14 },
    { wch: 12 },
    { wch: 22 },
    { wch: 16 },
    { wch: 18 },
    { wch: 18 },
  ];
  XLSX.utils.book_append_sheet(
    wb,
    ws2,
    safeSheetName(`สรุปตามประเภท_${safeDate}`)
  );

  // Sheet 4: Daily summary by position title (On time vs Late per position)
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
  posRows.push({
    ลำดับ: posRows.length + 1,
    วันที่: reportDate,
    ตำแหน่ง: 'รวมทั้งหมด',
    จำนวนทั้งหมด: summary.totalExcel,
    มาทันเวลา: summary.onTime,
    มาสาย: summary.late,
    [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: summary.incompleteScan,
    ช่องเวลาว่างใน_PDF: summary.noScan,
    ไม่มีชื่อใน_PDF: summary.notInPdf,
  });

  const wsPos = XLSX.utils.json_to_sheet(posRows);
  wsPos['!cols'] = [
    { wch: 7 },
    { wch: 13 },
    { wch: 34 },
    { wch: 14 },
    { wch: 13 },
    { wch: 11 },
    { wch: 16 },
    { wch: 18 },
    { wch: 16 },
  ];
  XLSX.utils.book_append_sheet(
    wb,
    wsPos,
    safeSheetName(`สรุปแยกตำแหน่ง_${safeDate}`)
  );

  // Sheet 5: Anomalies & PDF-only records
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

  const ws3 = XLSX.utils.json_to_sheet(
    anomalyRows.length > 0
      ? anomalyRows
      : [{ หมายเหตุ: 'ไม่พบความผิดปกติของข้อมูลในรอบนี้' }]
  );
  ws3['!cols'] = [
    { wch: 36 },
    { wch: 14 },
    { wch: 14 },
    { wch: 28 },
    { wch: 16 },
    { wch: 36 },
  ];
  XLSX.utils.book_append_sheet(wb, ws3, 'รายการต้องตรวจสอบ');

  const prefix = isMorning
    ? 'รายงานตรวจเวลาเข้างานเช้า'
    : 'รายงานตรวจเวลาปฏิบัติงาน';
  XLSX.writeFile(wb, `${prefix}_${safeDate}.xlsx`);
}

export function exportSingleDaySnapshotToExcel(
  snapshot: DailyAuditSnapshot,
  auditMode: AuditMode = 'morning'
): void {
  const wb = XLSX.utils.book_new();
  const safeDate = snapshot.thaiDateLabel.replace(/[^\dA-Za-z_-]/g, '-');
  const isMorning = auditMode === 'morning';

  const rows = snapshot.records.map((r, i) => ({
    ลำดับ: i + 1,
    วันที่: snapshot.thaiDateLabel,
    เลขตำแหน่ง: r.resolvedId || r.positionId || '(ว่าง)',
    'ชื่อ-สกุล': r.fullName,
    ตำแหน่ง: r.positionTitle,
    ประเภท: r.employmentType,
    เวลาเข้างาน_เช้า: r.firstTime ?? '—',
    เวลาล่าสุด: r.lastTime ?? '—',
    'สาย (นาที)': r.lateMinutes > 0 ? r.lateMinutes : '',
    สถานะ: getStatusLabel(r.status, auditMode),
    หมายเหตุ: r.remark || '',
  }));

  const ws1 = XLSX.utils.json_to_sheet(rows);
  ws1['!cols'] = [
    { wch: 7 },
    { wch: 13 },
    { wch: 14 },
    { wch: 30 },
    { wch: 26 },
    { wch: 18 },
    { wch: 15 },
    { wch: 12 },
    { wch: 11 },
    { wch: 18 },
    { wch: 24 },
  ];
  XLSX.utils.book_append_sheet(wb, ws1, safeSheetName(`รายวัน_${safeDate}`));

  const attention = snapshot.records.filter(
    (r) =>
      r.status === 'late' ||
      r.status === 'late_and_early_out' ||
      r.status === 'incomplete_scan' ||
      r.status === 'no_scan'
  );
  const ws2 = XLSX.utils.json_to_sheet(
    attention.length > 0
      ? attention.map((r, i) => ({
          ลำดับ: i + 1,
          วันที่: snapshot.thaiDateLabel,
          'ชื่อ-สกุล': r.fullName,
          ตำแหน่ง: r.positionTitle,
          ประเภท: r.employmentType,
          เวลาที่พบ: r.firstTime ?? r.lastTime ?? '—',
          'สาย (นาที)': r.lateMinutes > 0 ? r.lateMinutes : '',
          สถานะ: getStatusLabel(r.status, auditMode),
          หมายเหตุ: r.remark || '',
        }))
      : [{ หมายเหตุ: 'ไม่พบรายชื่อมาสายหรือขาดสแกนในวันนี้' }]
  );
  ws2['!cols'] = [
    { wch: 7 },
    { wch: 13 },
    { wch: 30 },
    { wch: 28 },
    { wch: 18 },
    { wch: 13 },
    { wch: 11 },
    { wch: 18 },
    { wch: 24 },
  ];
  XLSX.utils.book_append_sheet(
    wb,
    ws2,
    safeSheetName(`สาย-ไม่สแกน_${safeDate}`)
  );

  // Sheet 3: Per-employment-type daily summary (ข้าราชการ, ลูกจ้างชั่วคราว, etc.)
  const typeMap = new Map<
    string,
    {
      type: string;
      total: number;
      onTime: number;
      late: number;
      absent: number;
      incomplete: number;
      noScan: number;
      notInPdf: number;
    }
  >();
  for (const r of snapshot.records) {
    const t = r.employmentType || 'ไม่ระบุประเภท';
    if (!typeMap.has(t)) {
      typeMap.set(t, {
        type: t,
        total: 0,
        onTime: 0,
        late: 0,
        absent: 0,
        incomplete: 0,
        noScan: 0,
        notInPdf: 0,
      });
    }
    const b = typeMap.get(t)!;
    b.total++;
    if (r.status === 'on_time' || r.status === 'early_out') b.onTime++;
    else if (r.status === 'late' || r.status === 'late_and_early_out') b.late++;
    else if (r.status === 'incomplete_scan') {
      b.incomplete++;
      b.absent++;
    } else if (r.status === 'no_scan') {
      b.noScan++;
      b.absent++;
    } else if (r.status === 'not_in_pdf') {
      b.notInPdf++;
      b.absent++;
    }
  }
  const sortedTypes = Array.from(typeMap.values()).sort(
    (a, b) => b.total - a.total
  );
  const wsType = XLSX.utils.json_to_sheet(
    sortedTypes.map((t, i) => ({
      ลำดับ: i + 1,
      วันที่: snapshot.thaiDateLabel,
      ประเภทบุคลากร: t.type,
      จำนวนทั้งหมด: t.total,
      มาทันเวลา: t.onTime,
      มาสาย: t.late,
      'ไม่มา/ไม่พบสแกน (รวม)': t.absent,
      [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: t.incomplete,
      ช่องเวลาว่างใน_PDF: t.noScan,
      ไม่มีชื่อใน_PDF: t.notInPdf,
    }))
  );
  wsType['!cols'] = [
    { wch: 7 },
    { wch: 13 },
    { wch: 22 },
    { wch: 14 },
    { wch: 13 },
    { wch: 11 },
    { wch: 22 },
    { wch: 16 },
    { wch: 18 },
    { wch: 16 },
  ];
  XLSX.utils.book_append_sheet(
    wb,
    wsType,
    safeSheetName(`สรุปตามประเภท_${safeDate}`)
  );

  // Sheet 4: Per-position daily summary for this snapshot
  const posMap = new Map<
    string,
    {
      positionTitle: string;
      total: number;
      onTime: number;
      late: number;
      absent: number;
      incomplete: number;
      noScan: number;
      notInPdf: number;
    }
  >();
  for (const r of snapshot.records) {
    const pos = r.positionTitle.trim() || 'ไม่ระบุตำแหน่ง';
    if (!posMap.has(pos)) {
      posMap.set(pos, {
        positionTitle: pos,
        total: 0,
        onTime: 0,
        late: 0,
        absent: 0,
        incomplete: 0,
        noScan: 0,
        notInPdf: 0,
      });
    }
    const b = posMap.get(pos)!;
    b.total++;
    if (r.status === 'on_time' || r.status === 'early_out') b.onTime++;
    else if (r.status === 'late' || r.status === 'late_and_early_out') b.late++;
    else if (r.status === 'incomplete_scan') {
      b.incomplete++;
      b.absent++;
    } else if (r.status === 'no_scan') {
      b.noScan++;
      b.absent++;
    } else if (r.status === 'not_in_pdf') {
      b.notInPdf++;
      b.absent++;
    }
  }
  const sortedPos = Array.from(posMap.values()).sort(
    (a, b) =>
      b.late - a.late ||
      b.total - a.total ||
      a.positionTitle.localeCompare(b.positionTitle, 'th')
  );
  const ws3 = XLSX.utils.json_to_sheet(
    sortedPos.map((p, i) => ({
      ลำดับ: i + 1,
      วันที่: snapshot.thaiDateLabel,
      ตำแหน่ง: p.positionTitle,
      จำนวนทั้งหมด: p.total,
      มาทันเวลา: p.onTime,
      มาสาย: p.late,
      'ไม่มา/ไม่พบสแกน (รวม)': p.absent,
      [isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ']: p.incomplete,
      ช่องเวลาว่างใน_PDF: p.noScan,
      ไม่มีชื่อใน_PDF: p.notInPdf,
    }))
  );
  ws3['!cols'] = [
    { wch: 7 },
    { wch: 13 },
    { wch: 34 },
    { wch: 14 },
    { wch: 13 },
    { wch: 11 },
    { wch: 22 },
    { wch: 16 },
    { wch: 18 },
    { wch: 16 },
  ];
  XLSX.utils.book_append_sheet(
    wb,
    ws3,
    safeSheetName(`สรุปแยกตำแหน่ง_${safeDate}`)
  );

  const prefix = isMorning
    ? 'รายงานตรวจเวลาเช้า_รายวัน'
    : 'รายงานตรวจเวลา_รายวัน';
  XLSX.writeFile(wb, `${prefix}_${safeDate}.xlsx`);
}

export function exportAttendanceToCsv(
  records: MatchedAttendanceRecord[],
  reportDate: string,
  auditMode: AuditMode = 'morning'
): void {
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

  const escapeCsv = (val: string | number) => {
    const str = String(val ?? '');
    if (str.includes(',') || str.includes('"') || str.includes('\n')) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  const lines = [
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

  const blob = new Blob(['\uFEFF' + lines.join('\r\n')], {
    type: 'text/csv;charset=utf-8;',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const safeDate = (reportDate || 'report').replace(/[^\dA-Za-z_-]/g, '-');
  a.href = url;
  a.download = `รายงานตรวจเวลาเช้า_${safeDate}.csv`;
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

export function exportMonthlyReportToExcel(
  snapshots: DailyAuditSnapshot[],
  rollups: EmployeeMonthlyRollup[],
  monthLabel: string,
  auditMode: AuditMode = 'morning'
): void {
  const wb = XLSX.utils.book_new();
  const isMorning = auditMode === 'morning';

  // Sheet 1: Daily overview table (one row per day)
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
  ws1['!cols'] = [
    { wch: 7 },
    { wch: 14 },
    { wch: 26 },
    { wch: 15 },
    { wch: 13 },
    { wch: 10 },
    { wch: 22 },
    { wch: 15 },
    { wch: 17 },
    { wch: 13 },
  ];
  XLSX.utils.book_append_sheet(wb, ws1, 'สรุปภาพรวมรายวัน');

  // Dedicated standalone worksheet PER DAY (ชื่อ-สกุล · ประเภท · ตำแหน่ง — no position ID)
  for (const day of snapshots) {
    const safeDay = day.thaiDateLabel.replace(/[^\dA-Za-z_-]/g, '-');
    const dayRows = day.records.map((r, idx) => ({
      ลำดับ: idx + 1,
      วันที่: day.thaiDateLabel,
      'ชื่อ-สกุล': r.fullName,
      ประเภท: r.employmentType,
      ตำแหน่ง: r.positionTitle,
      เวลาเข้างาน_เช้า: r.firstTime ?? '—',
      เวลาล่าสุด: r.lastTime ?? '—',
      'สาย (นาที)': r.lateMinutes > 0 ? r.lateMinutes : '',
      สถานะ: getStatusLabel(r.status, auditMode),
      หมายเหตุ: r.remark || '',
    }));
    const wsDay = XLSX.utils.json_to_sheet(dayRows);
    wsDay['!cols'] = [
      { wch: 7 },
      { wch: 13 },
      { wch: 28 },
      { wch: 18 },
      { wch: 28 },
      { wch: 15 },
      { wch: 12 },
      { wch: 11 },
      { wch: 18 },
      { wch: 24 },
    ];
    XLSX.utils.book_append_sheet(wb, wsDay, safeSheetName(`วัน_${safeDay}`));
  }

  // Cumulative employee summary sheet (ชื่อ-สกุล · ประเภท · ตำแหน่ง — no position ID)
  const empRows = rollups.map((r, i) => ({
    ลำดับ: i + 1,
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
  const ws2 = XLSX.utils.json_to_sheet(empRows);
  ws2['!cols'] = [
    { wch: 7 },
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
  XLSX.utils.book_append_sheet(wb, ws2, 'สถิติสะสมรายบุคคล');

  // Employee x Date Matrix sheet (ชื่อ-สกุล · ประเภท · ตำแหน่ง — no position ID)
  const matrixRows = rollups.map((r, i) => {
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
  const ws3 = XLSX.utils.json_to_sheet(matrixRows);
  ws3['!cols'] = [
    { wch: 7 },
    { wch: 28 },
    { wch: 18 },
    { wch: 28 },
    ...snapshots.map(() => ({ wch: 16 })),
  ];
  XLSX.utils.book_append_sheet(wb, ws3, 'ตารางรายวัน_Matrix');

  const safeMonth = monthLabel.replace(/\s+/g, '_');
  XLSX.writeFile(wb, `รายงานตรวจเวลาแยกตามรายวัน_${safeMonth}.xlsx`);
}
