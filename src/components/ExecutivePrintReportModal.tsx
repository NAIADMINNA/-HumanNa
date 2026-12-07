import { useState } from 'react';
import { FileText, Printer, X } from 'lucide-react';
import type {
  AttendanceRules,
  AttendanceSummary,
  MatchedAttendanceRecord,
} from '../types/attendance';
import type {
  DailyAuditSnapshot,
  EmployeeMonthlyRollup,
} from '../utils/dailyArchive';
import { getMorningSlotMeta } from '../utils/matcher';
import {
  summarizeRemarkCategories,
  type LateAlertConfig,
} from '../utils/adminSettings';

export type ExecutivePrintReportPayload =
  | {
      kind: 'daily';
      dateLabel: string;
      rules: AttendanceRules;
      primaryRecords: MatchedAttendanceRecord[];
      primarySummary: AttendanceSummary;
      secondaryRecords: MatchedAttendanceRecord[];
      secondarySummary: AttendanceSummary;
    }
  | {
      kind: 'monthly';
      periodTitle: string;
      rules: AttendanceRules;
      primarySnapshots: DailyAuditSnapshot[];
      primaryRollups: EmployeeMonthlyRollup[];
      secondarySnapshots: DailyAuditSnapshot[];
      secondaryRollups: EmployeeMonthlyRollup[];
      lateAlertConfig: LateAlertConfig;
    };

interface ExecutivePrintReportModalProps {
  payload: ExecutivePrintReportPayload | null;
  onClose: () => void;
}

const REPORT_META_KEY = 'hr_attendance_print_meta_v1';

interface PrintHeaderMeta {
  department: string;
  checkerName: string;
  checkerTitle: string;
  approverName: string;
  approverTitle: string;
}

function loadPrintMeta(): PrintHeaderMeta {
  try {
    const raw = window.localStorage.getItem(REPORT_META_KEY);
    if (!raw) {
      return {
        department: 'กลุ่มงานบริหารงานบุคคล / ฝ่ายอำนวยการ',
        checkerName: '',
        checkerTitle: 'เจ้าหน้าที่ผู้ตรวจสอบเวลาปฏิบัติงาน',
        approverName: '',
        approverTitle: 'ผู้อำนวยการ / หัวหน้าส่วนราชการ',
      };
    }
    const p = JSON.parse(raw) as Partial<PrintHeaderMeta>;
    return {
      department: p.department ?? 'กลุ่มงานบริหารงานบุคคล / ฝ่ายอำนวยการ',
      checkerName: p.checkerName ?? '',
      checkerTitle: p.checkerTitle ?? 'เจ้าหน้าที่ผู้ตรวจสอบเวลาปฏิบัติงาน',
      approverName: p.approverName ?? '',
      approverTitle: p.approverTitle ?? 'ผู้อำนวยการ / หัวหน้าส่วนราชการ',
    };
  } catch {
    return {
      department: 'กลุ่มงานบริหารงานบุคคล / ฝ่ายอำนวยการ',
      checkerName: '',
      checkerTitle: 'เจ้าหน้าที่ผู้ตรวจสอบเวลาปฏิบัติงาน',
      approverName: '',
      approverTitle: 'ผู้อำนวยการ / หัวหน้าส่วนราชการ',
    };
  }
}

export function ExecutivePrintReportModal({
  payload,
  onClose,
}: ExecutivePrintReportModalProps) {
  const [meta, setMeta] = useState<PrintHeaderMeta>(() => loadPrintMeta());

  if (!payload) return null;

  const updateMeta = (patch: Partial<PrintHeaderMeta>) => {
    setMeta((prev) => {
      const next = { ...prev, ...patch };
      try {
        window.localStorage.setItem(REPORT_META_KEY, JSON.stringify(next));
      } catch {
        // Ignore
      }
      return next;
    });
  };

  const m1 = getMorningSlotMeta(payload.rules, 'primary');
  const m2 = getMorningSlotMeta(payload.rules, 'secondary');

  const todayThai = (() => {
    const now = new Date();
    const dd = String(now.getDate()).padStart(2, '0');
    const mm = String(now.getMonth() + 1).padStart(2, '0');
    const yy = now.getFullYear() + 543;
    return `${dd}/${mm}/${yy}`;
  })();

  const handlePrint = () => {
    window.print();
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="รายงานพร้อมพิมพ์ A4 สำหรับผู้บริหาร"
      className="fixed inset-0 z-50 bg-[#0F2C52]/55 backdrop-blur-[2px] overflow-y-auto p-4 sm:p-6 print:static print:inset-auto print:bg-white print:p-0 print:overflow-visible"
    >
      {/* Top Action & Editable Signature Header Bar (hidden when printing) */}
      <div className="max-w-[210mm] mx-auto mb-4 clay-card p-4 space-y-3 no-print">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-2xl bg-[#E6F4FF] border-2 border-[#7DB7F8] flex items-center justify-center shrink-0">
              <FileText className="w-4 h-4 text-[#1D6FEB]" />
            </div>
            <div>
              <h2 className="font-display text-sm font-semibold text-[#123866]">
                ตัวอย่างเอกสารพร้อมพิมพ์ A4 (บันทึกข้อความ / รายงานเสนอลงนาม)
              </h2>
              <p className="text-[11px] text-[#4C7098]">
                สามารถกรอกชื่อหน่วยงานและชื่อผู้ลงนามด้านล่างก่อนกดสั่งพิมพ์หรือเลือก &ldquo;Save as PDF&rdquo;
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={handlePrint}
              className="clay-btn-primary inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold"
            >
              <Printer className="w-4 h-4" />
              <span>สั่งพิมพ์ / บันทึกเป็น PDF (A4)</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              className="clay-btn-secondary inline-flex items-center gap-1 px-3 py-2 text-xs font-semibold"
            >
              <X className="w-4 h-4" />
              <span>ปิด</span>
            </button>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 lg:grid-cols-5 gap-2.5 pt-2 border-t border-[#DCEBFF]">
          <input
            type="text"
            value={meta.department}
            onChange={(e) => updateMeta({ department: e.target.value })}
            placeholder="ส่วนราชการ / กลุ่มงาน"
            className="clay-input px-3 py-1.5 text-xs"
          />
          <input
            type="text"
            value={meta.checkerName}
            onChange={(e) => updateMeta({ checkerName: e.target.value })}
            placeholder="ชื่อผู้ตรวจสอบ (เว้นว่างไว้เขียนมือ)"
            className="clay-input px-3 py-1.5 text-xs"
          />
          <input
            type="text"
            value={meta.checkerTitle}
            onChange={(e) => updateMeta({ checkerTitle: e.target.value })}
            placeholder="ตำแหน่งผู้ตรวจสอบ"
            className="clay-input px-3 py-1.5 text-xs"
          />
          <input
            type="text"
            value={meta.approverName}
            onChange={(e) => updateMeta({ approverName: e.target.value })}
            placeholder="ชื่อผู้บังคับบัญชา (เว้นว่างได้)"
            className="clay-input px-3 py-1.5 text-xs"
          />
          <input
            type="text"
            value={meta.approverTitle}
            onChange={(e) => updateMeta({ approverTitle: e.target.value })}
            placeholder="ตำแหน่งผู้บังคับบัญชา"
            className="clay-input px-3 py-1.5 text-xs"
          />
        </div>
      </div>

      {/* Actual A4 Sheet Container */}
      <article className="print-sheet max-w-[210mm] mx-auto bg-white text-slate-900 rounded-2xl border-2 border-[#7DB7F8] shadow-2xl p-8 sm:p-10 print:shadow-none print:border-0 print:rounded-none print:p-0 print:max-w-none space-y-5 text-[13px] leading-relaxed">
        {/* Official Thai Memo Header */}
        <header className="border-b-2 border-slate-800 pb-3.5 space-y-2">
          <div className="text-center">
            <h1 className="font-display text-xl font-bold tracking-wide text-slate-950">
              บันทึกข้อความ / รายงานผลการตรวจสอบเวลาปฏิบัติงาน
            </h1>
            <p className="text-xs text-slate-600 mt-0.5">
              {meta.department || 'ส่วนราชการ'} · พิมพ์เมื่อวันที่{' '}
              <span className="font-mono tabular-nums">{todayThai}</span>
            </p>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-1 text-xs pt-1">
            <div>
              <strong>เรื่อง:</strong>{' '}
              {payload.kind === 'daily'
                ? `รายงานสรุปการมาปฏิบัติงานประจำวันที่ ${payload.dateLabel}`
                : `รายงานสรุปสถิติการมาปฏิบัติงานสะสม รอบ ${payload.periodTitle}`}
            </div>
            <div className="sm:text-right">
              <strong>เกณฑ์เวลาตรวจ 2 รูปแบบ:</strong>{' '}
              <span className="font-mono tabular-nums">
                {m1.time} น. / {m2.time} น.
              </span>
            </div>
          </div>
        </header>

        {payload.kind === 'daily' ? (
          <DailyPrintBody payload={payload} />
        ) : (
          <MonthlyPrintBody payload={payload} />
        )}

        {/* Official Thai Signature Blocks */}
        <footer className="pt-8 mt-6 border-t border-slate-300 grid grid-cols-2 gap-8 break-inside-avoid">
          <div className="text-center space-y-1.5">
            <div className="text-xs font-semibold text-slate-700">
              ผู้ตรวจสอบและจัดทำรายงาน
            </div>
            <div className="pt-8 text-xs text-slate-800">
              ลงชื่อ ................................................................
            </div>
            <div className="text-xs text-slate-800">
              ( {meta.checkerName || '......................................................'} )
            </div>
            <div className="text-[11px] text-slate-600">
              {meta.checkerTitle || 'เจ้าหน้าที่ผู้ตรวจสอบเวลาปฏิบัติงาน'}
            </div>
            <div className="text-[11px] text-slate-500">
              วันที่ ......... / ................... / .............
            </div>
          </div>

          <div className="text-center space-y-1.5">
            <div className="text-xs font-semibold text-slate-700">
              ความเห็นผู้บังคับบัญชา / ทราบ
            </div>
            <div className="pt-8 text-xs text-slate-800">
              ลงชื่อ ................................................................
            </div>
            <div className="text-xs text-slate-800">
              ( {meta.approverName || '......................................................'} )
            </div>
            <div className="text-[11px] text-slate-600">
              {meta.approverTitle || 'ผู้อำนวยการ / หัวหน้าส่วนราชการ'}
            </div>
            <div className="text-[11px] text-slate-500">
              วันที่ ......... / ................... / .............
            </div>
          </div>
        </footer>
      </article>
    </div>
  );
}

function DailyPrintBody({
  payload,
}: {
  payload: Extract<ExecutivePrintReportPayload, { kind: 'daily' }>;
}) {
  const m1 = getMorningSlotMeta(payload.rules, 'primary');
  const m2 = getMorningSlotMeta(payload.rules, 'secondary');
  const remarkStats = summarizeRemarkCategories(payload.primaryRecords);

  const secondaryByKey = new Map(
    payload.secondaryRecords.map((r) => [r.key, r])
  );

  // Personnel who are late in either format OR missing/unexplained/explained leave
  const notableRows = payload.primaryRecords.filter((r) => {
    const r2 = secondaryByKey.get(r.key);
    const lateEither =
      r.status === 'late' ||
      r.status === 'late_and_early_out' ||
      r2?.status === 'late' ||
      r2?.status === 'late_and_early_out';
    const missingOrRemark =
      r.status === 'incomplete_scan' ||
      r.status === 'no_scan' ||
      r.status === 'not_in_pdf' ||
      Boolean(r.remark.trim());
    return lateEither || missingOrRemark;
  });

  return (
    <>
      {/* Dual-Format Executive Summary Comparison */}
      <section className="space-y-2">
        <h2 className="font-display text-sm font-bold text-slate-900">
          1. สรุปภาพรวมการเข้าปฏิบัติงานเปรียบเทียบทั้ง 2 เกณฑ์เวลา
        </h2>
        <table className="w-full border-collapse text-xs border border-slate-400">
          <thead>
            <tr className="bg-slate-100 text-slate-800">
              <th className="border border-slate-400 px-3 py-2 text-left">
                รูปแบบเกณฑ์เวลา
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                บุคลากรทั้งหมด
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                มาทันเวลา
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                มาสาย
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                ไม่พบสแกนเช้า
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                ช่องเวลาว่าง
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                ไม่มีชื่อใน PDF
              </th>
            </tr>
          </thead>
          <tbody className="font-mono tabular-nums">
            <tr>
              <td className="border border-slate-400 px-3 py-2 font-sans font-semibold">
                {m1.label} (ไม่เกิน {m1.time} น.)
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {payload.primarySummary.totalExcel}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right font-bold text-emerald-800">
                {payload.primarySummary.onTime}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right font-bold text-amber-800">
                {payload.primarySummary.late}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {payload.primarySummary.incompleteScan}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {payload.primarySummary.noScan}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {payload.primarySummary.notInPdf}
              </td>
            </tr>
            <tr>
              <td className="border border-slate-400 px-3 py-2 font-sans font-semibold">
                {m2.label} (ไม่เกิน {m2.time} น.)
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {payload.secondarySummary.totalExcel}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right font-bold text-emerald-800">
                {payload.secondarySummary.onTime}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right font-bold text-amber-800">
                {payload.secondarySummary.late}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {payload.secondarySummary.incompleteScan}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {payload.secondarySummary.noScan}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {payload.secondarySummary.notInPdf}
              </td>
            </tr>
          </tbody>
        </table>

        {/* Explained Leave vs Unexplained Missing Breakdown */}
        <div className="rounded-lg border border-slate-300 bg-slate-50 px-3 py-2 text-xs flex flex-wrap items-center gap-x-4 gap-y-1">
          <span>
            <strong>การชี้แจง/การลา:</strong> ระบุเหตุผลแล้ว{' '}
            <strong className="font-mono tabular-nums">
              {remarkStats.explainedCount}
            </strong>{' '}
            คน (ลา {remarkStats.leaveCount} · ไปราชการ/อบรม{' '}
            {remarkStats.officialDutyCount} · ลืมสแกน {remarkStats.forgotScanCount})
          </span>
          <span>
            <strong>ไม่พบสแกน (ยังไม่ระบุเหตุผล):</strong>{' '}
            <strong className="font-mono tabular-nums text-rose-700">
              {remarkStats.unexplainedMissingCount}
            </strong>{' '}
            คน
          </span>
        </div>
      </section>

      {/* Personnel List Requiring Attention */}
      <section className="space-y-2">
        <h2 className="font-display text-sm font-bold text-slate-900">
          2. รายชื่อบุคลากรที่มาสาย / ลา / ไปราชการ / ไม่พบสแกนเช้า ({notableRows.length} คน)
        </h2>
        {notableRows.length === 0 ? (
          <p className="text-xs text-slate-600 border border-slate-300 rounded-lg p-3">
            บุคลากรทุกคนเข้าปฏิบัติงานตรงเวลาครบถ้วน ไม่มีผู้มาสายหรือขาดสแกน
          </p>
        ) : (
          <table className="w-full border-collapse text-[11px] border border-slate-400">
            <thead>
              <tr className="bg-slate-100 text-slate-800">
                <th className="border border-slate-400 px-2 py-1.5 text-right w-8">
                  #
                </th>
                <th className="border border-slate-400 px-2 py-1.5 text-left">
                  ชื่อ-สกุล / ตำแหน่ง · ประเภท
                </th>
                <th className="border border-slate-400 px-2 py-1.5 text-center w-16">
                  เวลาเข้า
                </th>
                <th className="border border-slate-400 px-2 py-1.5 text-left w-28">
                  ผล ({m1.time} น.)
                </th>
                <th className="border border-slate-400 px-2 py-1.5 text-left w-28">
                  ผล ({m2.time} น.)
                </th>
                <th className="border border-slate-400 px-2 py-1.5 text-left">
                  หมายเหตุ / ประเภทการลา
                </th>
              </tr>
            </thead>
            <tbody>
              {notableRows.map((r, i) => {
                const r2 = secondaryByKey.get(r.key);
                const statusText = (rec?: MatchedAttendanceRecord) => {
                  if (!rec) return '—';
                  if (rec.status === 'on_time') return 'ทันเวลา';
                  if (rec.status === 'late' || rec.status === 'late_and_early_out')
                    return `สาย +${rec.lateMinutes} น.`;
                  if (rec.status === 'incomplete_scan') return 'ไม่พบสแกนเช้า';
                  if (rec.status === 'no_scan') return 'ช่องเวลาว่าง';
                  if (rec.status === 'not_in_pdf') return 'ไม่มีใน PDF';
                  return rec.status;
                };
                return (
                  <tr key={r.key}>
                    <td className="border border-slate-400 px-2 py-1.5 text-right font-mono tabular-nums">
                      {i + 1}
                    </td>
                    <td className="border border-slate-400 px-2 py-1.5">
                      <div className="font-semibold text-slate-900">
                        {r.employee.fullName}
                      </div>
                      <div className="text-[10px] text-slate-600">
                        {r.employee.positionTitle} · {r.employee.employmentType}
                      </div>
                    </td>
                    <td className="border border-slate-400 px-2 py-1.5 text-center font-mono tabular-nums">
                      {r.firstTime ?? '—'}
                    </td>
                    <td className="border border-slate-400 px-2 py-1.5 font-mono tabular-nums">
                      {statusText(r)}
                    </td>
                    <td className="border border-slate-400 px-2 py-1.5 font-mono tabular-nums">
                      {statusText(r2)}
                    </td>
                    <td className="border border-slate-400 px-2 py-1.5">
                      {r.remark || '—'}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </section>
    </>
  );
}

function MonthlyPrintBody({
  payload,
}: {
  payload: Extract<ExecutivePrintReportPayload, { kind: 'monthly' }>;
}) {
  const m1 = getMorningSlotMeta(payload.rules, 'primary');
  const m2 = getMorningSlotMeta(payload.rules, 'secondary');

  const calcTotals = (
    snaps: DailyAuditSnapshot[],
    rollups: EmployeeMonthlyRollup[]
  ) => {
    let slots = 0;
    let onTime = 0;
    let late = 0;
    let absent = 0;
    for (const s of snaps) {
      slots += s.totalExcel;
      onTime += s.onTime;
      late += s.late;
      absent += s.incompleteScan + s.noScan + s.notInPdf;
    }
    const alertPeople = payload.lateAlertConfig.enabled
      ? rollups.filter(
          (r) =>
            r.lateCount >= payload.lateAlertConfig.maxLateCountPerMonth ||
            r.totalLateMinutes >=
              payload.lateAlertConfig.maxLateMinutesPerMonth
        )
      : [];
    return {
      days: snaps.length,
      rate: slots ? Math.round((onTime / slots) * 1000) / 10 : 0,
      late,
      absent,
      uniqueLate: rollups.filter((r) => r.lateCount > 0).length,
      alertPeople,
    };
  };

  const t1 = calcTotals(payload.primarySnapshots, payload.primaryRollups);
  const t2 = calcTotals(payload.secondarySnapshots, payload.secondaryRollups);

  const secMap = new Map(payload.secondaryRollups.map((r) => [r.key, r]));
  const combinedLateRollups = payload.primaryRollups
    .filter((r) => {
      const r2 = secMap.get(r.key);
      return (
        r.lateCount > 0 ||
        (r2?.lateCount ?? 0) > 0 ||
        r.noScanCount + r.incompleteScanCount > 0
      );
    })
    .sort((a, b) => b.lateCount - a.lateCount || b.totalLateMinutes - a.totalLateMinutes);

  return (
    <>
      <section className="space-y-2">
        <h2 className="font-display text-sm font-bold text-slate-900">
          1. สรุปสถิติสะสมรอบ {payload.periodTitle} ({t1.days} วันทำการ) เปรียบเทียบทั้ง 2 เกณฑ์เวลา
        </h2>
        <table className="w-full border-collapse text-xs border border-slate-400">
          <thead>
            <tr className="bg-slate-100 text-slate-800">
              <th className="border border-slate-400 px-3 py-2 text-left">
                รูปแบบเกณฑ์เวลา
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                วันทำการ
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                ทันเวลาเฉลี่ย
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                สายสะสม (ครั้ง)
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                ผู้เคยมาสาย (คน)
              </th>
              <th className="border border-slate-400 px-2 py-2 text-right">
                เข้าเกณฑ์แจ้งเตือน
              </th>
            </tr>
          </thead>
          <tbody className="font-mono tabular-nums">
            <tr>
              <td className="border border-slate-400 px-3 py-2 font-sans font-semibold">
                {m1.label} (ไม่เกิน {m1.time} น.)
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {t1.days}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right font-bold text-emerald-800">
                {t1.rate}%
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right font-bold text-amber-800">
                {t1.late}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {t1.uniqueLate}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right font-bold text-rose-700">
                {t1.alertPeople.length} คน
              </td>
            </tr>
            <tr>
              <td className="border border-slate-400 px-3 py-2 font-sans font-semibold">
                {m2.label} (ไม่เกิน {m2.time} น.)
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {t2.days}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right font-bold text-emerald-800">
                {t2.rate}%
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right font-bold text-amber-800">
                {t2.late}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right">
                {t2.uniqueLate}
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right font-bold text-rose-700">
                {t2.alertPeople.length} คน
              </td>
            </tr>
          </tbody>
        </table>
        {payload.lateAlertConfig.enabled && (
          <p className="text-[11px] text-slate-600">
            * เกณฑ์แจ้งเตือนมาสายสะสม: มาสายตั้งแต่{' '}
            <strong className="font-mono">
              {payload.lateAlertConfig.maxLateCountPerMonth}
            </strong>{' '}
            ครั้ง หรือสายรวมตั้งแต่{' '}
            <strong className="font-mono">
              {payload.lateAlertConfig.maxLateMinutesPerMonth}
            </strong>{' '}
            นาทีในรอบที่ตรวจสอบ
          </p>
        )}
      </section>

      <section className="space-y-2">
        <h2 className="font-display text-sm font-bold text-slate-900">
          2. สรุปสถิติรายบุคคลที่มีการมาสาย / ไม่พบสแกน ({combinedLateRollups.length} คน)
        </h2>
        {combinedLateRollups.length === 0 ? (
          <p className="text-xs text-slate-600 border border-slate-300 rounded-lg p-3">
            ไม่มีบุคลากรที่มาสายหรือขาดสแกนในรอบนี้
          </p>
        ) : (
          <table className="w-full border-collapse text-[11px] border border-slate-400">
            <thead>
              <tr className="bg-slate-100 text-slate-800">
                <th className="border border-slate-400 px-2 py-1.5 text-right w-8">
                  #
                </th>
                <th className="border border-slate-400 px-2 py-1.5 text-left">
                  ชื่อ-สกุล / ตำแหน่ง · ประเภท
                </th>
                <th className="border border-slate-400 px-2 py-1.5 text-right">
                  สาย ({m1.time} น.)
                </th>
                <th className="border border-slate-400 px-2 py-1.5 text-right">
                  สาย ({m2.time} น.)
                </th>
                <th className="border border-slate-400 px-2 py-1.5 text-right">
                  ไม่พบสแกน (แจ้งเหตุผล)
                </th>
                <th className="border border-slate-400 px-2 py-1.5 text-center">
                  หมายเหตุเกณฑ์เตือน
                </th>
              </tr>
            </thead>
            <tbody>
              {combinedLateRollups.map((emp, idx) => {
                const emp2 = secMap.get(emp.key);
                const missing =
                  emp.incompleteScanCount + emp.noScanCount + emp.notInPdfCount;
                const isAlert1 =
                  payload.lateAlertConfig.enabled &&
                  (emp.lateCount >=
                    payload.lateAlertConfig.maxLateCountPerMonth ||
                    emp.totalLateMinutes >=
                      payload.lateAlertConfig.maxLateMinutesPerMonth);
                const isAlert2 =
                  payload.lateAlertConfig.enabled &&
                  emp2 &&
                  (emp2.lateCount >=
                    payload.lateAlertConfig.maxLateCountPerMonth ||
                    emp2.totalLateMinutes >=
                      payload.lateAlertConfig.maxLateMinutesPerMonth);

                return (
                  <tr key={emp.key}>
                    <td className="border border-slate-400 px-2 py-1.5 text-right font-mono tabular-nums">
                      {idx + 1}
                    </td>
                    <td className="border border-slate-400 px-2 py-1.5">
                      <div className="font-semibold text-slate-900">
                        {emp.fullName}
                      </div>
                      <div className="text-[10px] text-slate-600">
                        {emp.positionTitle} · {emp.employmentType}
                      </div>
                    </td>
                    <td className="border border-slate-400 px-2 py-1.5 text-right font-mono tabular-nums">
                      {emp.lateCount > 0
                        ? `${emp.lateCount} ครั้ง (${emp.totalLateMinutes} น.)`
                        : '—'}
                    </td>
                    <td className="border border-slate-400 px-2 py-1.5 text-right font-mono tabular-nums">
                      {emp2 && emp2.lateCount > 0
                        ? `${emp2.lateCount} ครั้ง (${emp2.totalLateMinutes} น.)`
                        : '—'}
                    </td>
                    <td className="border border-slate-400 px-2 py-1.5 text-right font-mono tabular-nums">
                      {missing > 0
                        ? `${missing} วัน (ชี้แจง ${emp.explainedNoScanCount})`
                        : '—'}
                    </td>
                    <td className="border border-slate-400 px-2 py-1.5 text-center font-semibold">
                      {isAlert1 || isAlert2 ? (
                        <span className="text-rose-700">เข้าเกณฑ์แจ้งเตือน</span>
                      ) : (
                        <span className="text-slate-400">—</span>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </section>
    </>
  );
}
