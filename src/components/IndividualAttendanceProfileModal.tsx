import { useMemo, useRef, useState } from 'react';
import html2canvas from 'html2canvas-pro';
import { jsPDF } from 'jspdf';
import {
  AlertTriangle,
  CalendarDays,
  Check,
  Download,
  Loader2,
  User,
  X,
} from 'lucide-react';
import type { AttendanceRules, AttendanceStatus } from '../types/attendance';
import type { DailyAuditSnapshot } from '../utils/dailyArchive';
import type { LateAlertConfig } from '../utils/adminSettings';
import { getMorningSlotMeta } from '../utils/matcher';
import {
  computeFiscalLeaveSummaries,
  filterSnapshotsByFiscalPeriod,
  findEmployeeSummaryInList,
  formatFiscalPeriodLabel,
  getAvailableFiscalYears,
  type FiscalEvaluationPeriod,
  type IndividualDayHistoryEntry,
} from '../utils/fiscalLeaveSummary';

export interface IndividualProfileTarget {
  fullName: string;
  positionId?: string;
  positionTitle?: string;
  employmentType?: string;
}

interface IndividualAttendanceProfileModalProps {
  target: IndividualProfileTarget | null;
  primarySnapshots: DailyAuditSnapshot[];
  secondarySnapshots: DailyAuditSnapshot[];
  rules: AttendanceRules;
  lateAlertConfig: LateAlertConfig;
  onClose: () => void;
}

function formatStatusCell(status: AttendanceStatus, lateMinutes: number): {
  label: string;
  toneClass: string;
} {
  if (status === 'on_time') {
    return { label: 'ทันเวลา', toneClass: 'text-emerald-800 font-semibold' };
  }
  if (status === 'late' || status === 'late_and_early_out') {
    return {
      label: `สาย +${lateMinutes} น.`,
      toneClass: 'text-amber-800 font-semibold',
    };
  }
  if (status === 'early_out') {
    return { label: 'กลับก่อน', toneClass: 'text-amber-800' };
  }
  if (status === 'incomplete_scan') {
    return { label: 'ไม่พบสแกนเช้า', toneClass: 'text-orange-800' };
  }
  if (status === 'no_scan') {
    return { label: 'ช่องเวลาว่าง', toneClass: 'text-rose-700' };
  }
  return { label: 'ไม่มีใน PDF', toneClass: 'text-slate-500' };
}

export function IndividualAttendanceProfileModal({
  target,
  primarySnapshots,
  secondarySnapshots,
  rules,
  lateAlertConfig,
  onClose,
}: IndividualAttendanceProfileModalProps) {
  const availableYears = useMemo(
    () => getAvailableFiscalYears(primarySnapshots),
    [primarySnapshots]
  );

  const [period, setPeriod] = useState<FiscalEvaluationPeriod>('all_time');
  const [selectedYear, setSelectedYear] = useState<number>(
    () => availableYears[0] ?? new Date().getFullYear() + 543
  );
  const [onlyNotableDays, setOnlyNotableDays] = useState(false);
  const [isExportingPdf, setIsExportingPdf] = useState(false);
  const [pdfNotice, setPdfNotice] = useState<{
    tone: 'success' | 'error';
    text: string;
  } | null>(null);

  const sheetRef = useRef<HTMLElement | null>(null);

  const effectiveYear = availableYears.includes(selectedYear)
    ? selectedYear
    : availableYears[0] ?? selectedYear;

  const filteredPrimary = useMemo(
    () => filterSnapshotsByFiscalPeriod(primarySnapshots, effectiveYear, period),
    [primarySnapshots, effectiveYear, period]
  );
  const filteredSecondary = useMemo(
    () =>
      filterSnapshotsByFiscalPeriod(secondarySnapshots, effectiveYear, period),
    [secondarySnapshots, effectiveYear, period]
  );

  const employeeSummary = useMemo(() => {
    if (!target) return null;
    const allSummaries = computeFiscalLeaveSummaries(
      filteredPrimary,
      filteredSecondary
    );
    return findEmployeeSummaryInList(allSummaries, target);
  }, [filteredPrimary, filteredSecondary, target]);

  if (!target) return null;

  const m1 = getMorningSlotMeta(rules, 'primary');
  const m2 = getMorningSlotMeta(rules, 'secondary');
  const periodLabel = formatFiscalPeriodLabel(effectiveYear, period);

  const todayThai = (() => {
    const now = new Date();
    const dd = String(now.getDate()).padStart(2, '0');
    const mm = String(now.getMonth() + 1).padStart(2, '0');
    const yy = now.getFullYear() + 543;
    return `${dd}/${mm}/${yy}`;
  })();

  const allEntries: IndividualDayHistoryEntry[] =
    employeeSummary?.dayEntries ?? [];
  const displayedEntries = onlyNotableDays
    ? allEntries.filter(
        (d) =>
          d.primaryStatus !== 'on_time' ||
          d.secondaryStatus !== 'on_time' ||
          Boolean(d.remark)
      )
    : allEntries;

  const totalDays = employeeSummary?.totalDaysTracked ?? 0;
  const onTimeRate1 =
    totalDays > 0
      ? Math.round(((employeeSummary?.onTimeDays1 ?? 0) / totalDays) * 1000) / 10
      : 0;
  const onTimeRate2 =
    totalDays > 0
      ? Math.round(((employeeSummary?.onTimeDays2 ?? 0) / totalDays) * 1000) / 10
      : 0;

  const isAlert =
    lateAlertConfig.enabled &&
    employeeSummary &&
    (employeeSummary.lateCount1 >= lateAlertConfig.maxLateCountPerMonth ||
      employeeSummary.lateMinutes1 >= lateAlertConfig.maxLateMinutesPerMonth);

  const handleDownloadIndividualPdf = async () => {
    const sheetEl = sheetRef.current;
    if (!sheetEl || isExportingPdf) return;
    setIsExportingPdf(true);
    setPdfNotice(null);

    try {
      if (document.fonts?.ready) {
        await document.fonts.ready;
      }

      const sheetRect = sheetEl.getBoundingClientRect();
      const sheetWidth = Math.max(
        sheetEl.offsetWidth,
        sheetEl.scrollWidth,
        Math.ceil(sheetRect.width)
      );
      const sheetHeight = Math.max(
        sheetEl.scrollHeight,
        Math.ceil(sheetRect.height)
      );

      interface KeepBlock {
        top: number;
        bottom: number;
      }
      interface TableRange {
        left: number;
        right: number;
        tableTop: number;
        tableBottom: number;
        theadTop: number;
        theadBottom: number;
        rowBottoms: number[];
      }

      const relRect = (el: Element): KeepBlock => {
        const r = el.getBoundingClientRect();
        return {
          top: Math.max(0, r.top - sheetRect.top),
          bottom: Math.max(0, r.bottom - sheetRect.top),
        };
      };

      const rawKeepBlocks: KeepBlock[] = [];
      const pushKeep = (el: Element | null) => {
        if (!el) return;
        const b = relRect(el);
        if (b.bottom > b.top + 1) rawKeepBlocks.push(b);
      };

      sheetEl
        .querySelectorAll('header, footer, section.grid, table thead, table tbody > tr, p')
        .forEach((el) => pushKeep(el));

      sheetEl.querySelectorAll('h2').forEach((h2) => {
        const hRect = relRect(h2);
        const nextEl = h2.nextElementSibling;
        if (nextEl) {
          const firstRow =
            nextEl.querySelector('tbody > tr') ??
            nextEl.querySelector('thead') ??
            nextEl;
          const tRect = relRect(firstRow);
          rawKeepBlocks.push({
            top: hRect.top,
            bottom: Math.max(hRect.bottom, tRect.bottom),
          });
        } else {
          rawKeepBlocks.push(hRect);
        }
      });

      const rawTables: TableRange[] = [];
      sheetEl.querySelectorAll('table').forEach((tbl) => {
        const thead = tbl.querySelector('thead');
        if (!thead) return;
        const tr = tbl.getBoundingClientRect();
        const hr = thead.getBoundingClientRect();
        const tableTop = Math.max(0, tr.top - sheetRect.top);
        const tableBottom = Math.max(0, tr.bottom - sheetRect.top);
        const theadTop = Math.max(0, hr.top - sheetRect.top);
        const theadBottom = Math.max(0, hr.bottom - sheetRect.top);
        const rowBottoms: number[] = [];
        tbl.querySelectorAll('tbody > tr').forEach((row) => {
          const rr = row.getBoundingClientRect();
          rowBottoms.push(Math.max(0, rr.bottom - sheetRect.top));
        });
        if (theadBottom > theadTop + 2 && tableBottom > theadBottom + 4) {
          rawTables.push({
            left: Math.max(0, tr.left - sheetRect.left),
            right: Math.min(sheetWidth, tr.right - sheetRect.left),
            tableTop,
            tableBottom,
            theadTop,
            theadBottom,
            rowBottoms,
          });
        }
      });

      const canvas = await html2canvas(sheetEl, {
        scale: 2,
        useCORS: true,
        backgroundColor: '#ffffff',
        logging: false,
        scrollX: 0,
        scrollY: 0,
        width: sheetWidth,
        height: sheetHeight,
        windowWidth: Math.max(sheetWidth, 820),
        windowHeight: Math.max(sheetHeight, 1200),
        onclone: (clonedDoc) => {
          const clonedSheet = clonedDoc.querySelector(
            '[data-individual-sheet="true"]'
          ) as HTMLElement | null;
          if (clonedSheet) {
            clonedSheet.style.borderColor = 'transparent';
            clonedSheet.style.borderRadius = '0';
            clonedSheet.style.boxShadow = 'none';
            clonedSheet.style.overflow = 'visible';
            clonedSheet.style.width = `${sheetWidth}px`;
          }
        },
      });

      const scaleX = canvas.width / sheetWidth;
      const scaleY = canvas.height / sheetHeight;
      const borderPx = Math.max(1, Math.round(scaleY));

      const keepBlocks = rawKeepBlocks.map((b) => ({
        top: Math.max(0, Math.round(b.top * scaleY)),
        bottom: Math.min(canvas.height, Math.round(b.bottom * scaleY)),
      }));
      const tables: TableRange[] = rawTables.map((t) => ({
        left: Math.max(0, Math.floor(t.left * scaleX)),
        right: Math.min(canvas.width, Math.ceil(t.right * scaleX)),
        tableTop: Math.max(0, Math.floor(t.tableTop * scaleY)),
        tableBottom: Math.min(canvas.height, Math.ceil(t.tableBottom * scaleY)),
        theadTop: Math.max(0, Math.floor(t.tableTop * scaleY)),
        theadBottom: Math.min(canvas.height, Math.ceil(t.theadBottom * scaleY)),
        rowBottoms: t.rowBottoms.map((rb) =>
          Math.min(canvas.height, Math.ceil(rb * scaleY))
        ),
      }));

      const pageWidthMm = 210;
      const pageHeightMm = 297;
      const marginXMm = 8;
      const marginTopMm = 9;
      const marginBottomMm = 14;
      const contentWidthMm = pageWidthMm - marginXMm * 2;
      const contentHeightMm = pageHeightMm - marginTopMm - marginBottomMm;
      const maxPageHeightPx = Math.floor(
        (contentHeightMm / contentWidthMm) * canvas.width
      );

      const findTableContainingY = (y: number): TableRange | null => {
        for (const t of tables) {
          if (y > t.theadBottom + 2 && y < t.tableBottom - 2) return t;
        }
        return null;
      };

      const pageSlices: Array<{
        y0: number;
        y1: number;
        repeatHeader: TableRange | null;
        closeBottomTable: TableRange | null;
      }> = [];

      let cursorY = 0;
      let guard = 0;
      while (cursorY < canvas.height && guard < 40) {
        guard++;
        const repeatHeader =
          pageSlices.length > 0 ? findTableContainingY(cursorY) : null;
        const repeatHeaderPx = repeatHeader
          ? repeatHeader.theadBottom - repeatHeader.theadTop
          : 0;
        const bodyBudgetPx = Math.max(160, maxPageHeightPx - repeatHeaderPx);
        const rawCutY = cursorY + bodyBudgetPx;

        if (rawCutY >= canvas.height) {
          pageSlices.push({
            y0: cursorY,
            y1: canvas.height,
            repeatHeader,
            closeBottomTable: null,
          });
          break;
        }

        let cutY = rawCutY;
        for (let pass = 0; pass < 8; pass++) {
          let adjusted = cutY;
          for (const b of keepBlocks) {
            if (b.top < adjusted && b.bottom > adjusted && b.top > cursorY + 48) {
              adjusted = Math.min(adjusted, b.top);
            }
          }
          if (adjusted === cutY) break;
          cutY = adjusted;
        }

        const splitTable = findTableContainingY(cutY);
        if (splitTable) {
          let snappedRowBottom: number | null = null;
          for (const rb of splitTable.rowBottoms) {
            if (rb <= cutY + borderPx && rb > cursorY + 24) {
              snappedRowBottom = rb;
            }
          }
          if (snappedRowBottom !== null) cutY = snappedRowBottom;
        }

        const nextCutY = cutY > cursorY + 48 ? cutY : rawCutY;
        const closeBottomTable = findTableContainingY(nextCutY);
        pageSlices.push({
          y0: cursorY,
          y1: nextCutY,
          repeatHeader,
          closeBottomTable,
        });
        cursorY = nextCutY;
      }

      const pdf = new jsPDF({
        orientation: 'portrait',
        unit: 'mm',
        format: 'a4',
        compress: true,
      });

      const sliceToDataUrl = (
        yStart: number,
        yEnd: number,
        borderOpts?: {
          topBorderTable?: TableRange | null;
          bottomBorderTable?: TableRange | null;
        }
      ): string => {
        const h = Math.max(1, yEnd - yStart);
        const c = document.createElement('canvas');
        c.width = canvas.width;
        c.height = h;
        const ctx = c.getContext('2d');
        if (ctx) {
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, c.width, h);
          ctx.drawImage(canvas, 0, yStart, canvas.width, h, 0, 0, canvas.width, h);
          ctx.fillStyle = '#94a3b8';
          if (borderOpts?.topBorderTable) {
            const t = borderOpts.topBorderTable;
            ctx.fillRect(t.left, 0, Math.max(1, t.right - t.left), borderPx);
          }
          if (borderOpts?.bottomBorderTable) {
            const t = borderOpts.bottomBorderTable;
            ctx.fillRect(
              t.left,
              Math.max(0, h - borderPx),
              Math.max(1, t.right - t.left),
              borderPx
            );
          }
        }
        return c.toDataURL('image/png');
      };

      const renderFooter = (pageNum: number, totalPages: number): string => {
        const fc = document.createElement('canvas');
        fc.width = 1400;
        fc.height = 44;
        const ctx = fc.getContext('2d');
        if (ctx) {
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, fc.width, fc.height);
          ctx.strokeStyle = '#cbd5e1';
          ctx.lineWidth = 1.5;
          ctx.beginPath();
          ctx.moveTo(0, 6);
          ctx.lineTo(fc.width, 6);
          ctx.stroke();

          ctx.fillStyle = '#475569';
          ctx.font =
            '500 18px "Sarabun", "IBM Plex Sans Thai", "Noto Sans Thai", sans-serif';
          ctx.textBaseline = 'middle';
          ctx.textAlign = 'left';
          ctx.fillText(
            `ประวัติการมาปฏิบัติงานรายบุคคล · ${target.fullName}`,
            0,
            28
          );
          ctx.textAlign = 'right';
          ctx.fillText(`หน้า ${pageNum} / ${totalPages}`, fc.width, 28);
        }
        return fc.toDataURL('image/png');
      };

      const totalPages = pageSlices.length;
      pageSlices.forEach((slice, idx) => {
        if (idx > 0) pdf.addPage();
        let drawYmm = marginTopMm;

        if (slice.repeatHeader) {
          const rhH =
            slice.repeatHeader.theadBottom - slice.repeatHeader.theadTop;
          const rhMm = (rhH / canvas.width) * contentWidthMm;
          pdf.addImage(
            sliceToDataUrl(
              slice.repeatHeader.theadTop,
              slice.repeatHeader.theadBottom,
              {
                topBorderTable: slice.repeatHeader,
                bottomBorderTable: slice.repeatHeader,
              }
            ),
            'PNG',
            marginXMm,
            drawYmm,
            contentWidthMm,
            rhMm,
            undefined,
            'FAST'
          );
          drawYmm += rhMm;
        }

        const bodyH = slice.y1 - slice.y0;
        const bodyMm = (bodyH / canvas.width) * contentWidthMm;
        pdf.addImage(
          sliceToDataUrl(slice.y0, slice.y1, {
            bottomBorderTable: slice.closeBottomTable,
          }),
          'PNG',
          marginXMm,
          drawYmm,
          contentWidthMm,
          bodyMm,
          undefined,
          'FAST'
        );

        pdf.addImage(
          renderFooter(idx + 1, totalPages),
          'PNG',
          marginXMm,
          pageHeightMm - 11,
          contentWidthMm,
          6,
          undefined,
          'FAST'
        );
      });

      const safeName = target.fullName.replace(/[\\/:*?"<>|\s]+/g, '_');
      const fileName = `ประวัติการปฏิบัติงาน_${safeName}.pdf`;
      pdf.save(fileName);
      setPdfNotice({
        tone: 'success',
        text: `บันทึกไฟล์ "${fileName}" (${totalPages} หน้า A4) เรียบร้อยแล้ว`,
      });
    } catch (err) {
      setPdfNotice({
        tone: 'error',
        text:
          err instanceof Error
            ? `ไม่สามารถสร้างไฟล์ PDF ได้: ${err.message}`
            : 'ไม่สามารถสร้างไฟล์ PDF ได้ กรุณาลองใหม่อีกครั้ง',
      });
    } finally {
      setIsExportingPdf(false);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label={`ประวัติการมาปฏิบัติงานรายบุคคล ${target.fullName}`}
      className="fixed inset-0 z-50 bg-[#0F2C52]/55 backdrop-blur-[2px] overflow-y-auto p-4 sm:p-6"
    >
      {/* Top Toolbar */}
      <div className="max-w-[210mm] mx-auto mb-4 clay-card p-4 space-y-3 no-print">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-9 h-9 rounded-2xl bg-[#E6F4FF] border-2 border-[#7DB7F8] flex items-center justify-center shrink-0">
              <User className="w-4 h-4 text-[#1D6FEB]" />
            </div>
            <div className="min-w-0">
              <h2 className="font-display text-sm font-semibold text-[#123866] truncate">
                ประวัติการมาปฏิบัติงานรายบุคคล — {target.fullName}
              </h2>
              <p className="text-[11px] text-[#4C7098]">
                ดูสถิติมาสาย ยอดวันลาแยกประเภท และพิมพ์เอกสาร A4 แนบประกอบการประเมินผลการปฏิบัติงาน
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => void handleDownloadIndividualPdf()}
              disabled={isExportingPdf}
              className="clay-btn-primary inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold disabled:opacity-60 cursor-pointer"
            >
              {isExportingPdf ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <Download className="w-4 h-4" />
              )}
              <span>
                {isExportingPdf
                  ? 'กำลังสร้าง PDF...'
                  : 'ดาวน์โหลด PDF รายบุคคล (A4)'}
              </span>
            </button>
            <button
              type="button"
              onClick={onClose}
              className="clay-btn-secondary inline-flex items-center gap-1 px-3 py-2 text-xs font-semibold cursor-pointer"
            >
              <X className="w-4 h-4" />
              <span>ปิด</span>
            </button>
          </div>
        </div>

        {pdfNotice && (
          <div
            className={`rounded-xl px-3 py-2 text-xs font-medium flex items-center gap-2 ${
              pdfNotice.tone === 'success'
                ? 'bg-emerald-50 text-emerald-800 border border-emerald-200'
                : 'bg-rose-50 text-rose-800 border border-rose-200'
            }`}
          >
            {pdfNotice.tone === 'success' && (
              <Check className="w-3.5 h-3.5 shrink-0" />
            )}
            <span>{pdfNotice.text}</span>
          </div>
        )}

        {/* Fiscal Evaluation Period Filter Controls */}
        <div className="flex flex-wrap items-center justify-between gap-2.5 pt-2 border-t border-[#DCEBFF]">
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="text-[11px] font-semibold text-[#3C6696] inline-flex items-center gap-1 mr-1">
              <CalendarDays className="w-3.5 h-3.5 text-[#1D6FEB]" />
              ช่วงรอบประเมิน:
            </span>
            {(
              [
                { id: 'all_time', label: 'ทั้งหมดในคลัง' },
                { id: 'round1', label: 'รอบ 1 (ต.ค.–มี.ค.)' },
                { id: 'round2', label: 'รอบ 2 (เม.ย.–ก.ย.)' },
                { id: 'full_fiscal', label: 'ทั้งปีงบประมาณ' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setPeriod(opt.id)}
                className={`px-2.5 py-1 rounded-xl text-[11px] font-semibold transition-all cursor-pointer ${
                  period === opt.id
                    ? 'clay-btn-primary text-white'
                    : 'bg-white text-[#244E80] border border-sky-200 hover:bg-sky-50'
                }`}
              >
                {opt.label}
              </button>
            ))}

            {period !== 'all_time' && availableYears.length > 0 && (
              <select
                aria-label="เลือกปีงบประมาณ"
                value={effectiveYear}
                onChange={(e) => setSelectedYear(Number(e.target.value))}
                className="clay-input px-2.5 py-1 text-[11px] font-mono font-semibold"
              >
                {availableYears.map((fy) => (
                  <option key={fy} value={fy}>
                    ปีงบฯ {fy}
                  </option>
                ))}
              </select>
            )}
          </div>

          <label className="inline-flex items-center gap-1.5 text-[11px] font-medium text-[#244E80] cursor-pointer select-none">
            <input
              type="checkbox"
              checked={onlyNotableDays}
              onChange={(e) => setOnlyNotableDays(e.target.checked)}
              className="rounded border-sky-300 text-[#1D6FEB]"
            />
            <span>แสดงเฉพาะวันมาสาย / ลา / ไม่พบสแกน</span>
          </label>
        </div>
      </div>

      {/* Printable A4 Sheet */}
      <article
        ref={sheetRef}
        data-individual-sheet="true"
        className="max-w-[210mm] mx-auto bg-white text-slate-900 rounded-2xl border-2 border-[#7DB7F8] shadow-2xl p-6 sm:p-7 space-y-4 text-[12px] leading-snug"
      >
        <header className="border-t-4 border-[#0F2C52] border-b border-slate-300 pt-3 pb-3 flex flex-wrap items-start justify-between gap-3">
          <div className="space-y-0.5 min-w-0">
            <div className="text-[10px] font-semibold tracking-wider uppercase text-[#1D4E89]">
              INDIVIDUAL ATTENDANCE RECORD · แบบสรุปประวัติการปฏิบัติงานรายบุคคล
            </div>
            <h1 className="font-display text-[17px] font-bold text-slate-950 leading-tight flex items-center gap-2 flex-wrap">
              <span>{target.fullName}</span>
              {isAlert && (
                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-rose-100 border border-rose-300 text-rose-800 text-[10px] font-semibold">
                  <AlertTriangle className="w-3 h-3" />
                  เข้าเกณฑ์แจ้งเตือนมาสาย
                </span>
              )}
            </h1>
            <p className="text-[11px] text-slate-600">
              {employeeSummary?.positionTitle || target.positionTitle || 'ไม่ระบุตำแหน่ง'}{' '}
              · {employeeSummary?.employmentType || target.employmentType || 'ไม่ระบุประเภท'}
              {(employeeSummary?.positionId || target.positionId) && (
                <span>
                  {' '}
                  · รหัสอ้างอิง{' '}
                  <span className="font-mono">
                    {employeeSummary?.positionId || target.positionId}
                  </span>
                </span>
              )}
            </p>
          </div>
          <div className="text-right text-[11px] space-y-1 shrink-0">
            <div className="inline-block px-2.5 py-0.5 rounded-md bg-slate-100 border border-slate-300 font-semibold text-slate-800">
              {periodLabel}
            </div>
            <div className="text-[10px] text-slate-500">
              วันที่พิมพ์รายงาน:{' '}
              <span className="font-mono tabular-nums font-medium text-slate-700">
                {todayThai}
              </span>
            </div>
          </div>
        </header>

        {/* KPI Summary Strip */}
        <section className="grid grid-cols-4 gap-2.5">
          <div className="rounded-lg border border-slate-300 bg-slate-50/80 p-2.5">
            <div className="text-[10px] font-semibold text-slate-600">
              วันทำการที่บันทึก
            </div>
            <div className="mt-0.5 font-mono text-xl font-bold text-slate-900 tabular-nums">
              {totalDays}{' '}
              <span className="text-[11px] font-sans font-normal text-slate-600">
                วัน
              </span>
            </div>
            <div className="text-[10px] text-slate-500">
              ตามข้อมูลในรอบที่เลือก
            </div>
          </div>

          <div className="rounded-lg border border-emerald-300 bg-emerald-50/60 p-2.5">
            <div className="text-[10px] font-semibold text-emerald-900">
              มาปฏิบัติงานทันเวลา
            </div>
            <div className="mt-0.5 font-mono text-xl font-bold text-emerald-800 tabular-nums">
              {onTimeRate1}%
            </div>
            <div className="text-[10px] text-emerald-900/85 tabular-nums">
              {m1.time}: {employeeSummary?.onTimeDays1 ?? 0} วัน · {m2.time}:{' '}
              {employeeSummary?.onTimeDays2 ?? 0} วัน ({onTimeRate2}%)
            </div>
          </div>

          <div className="rounded-lg border border-amber-300 bg-amber-50/70 p-2.5">
            <div className="text-[10px] font-semibold text-amber-900">
              มาสายสะสม (2 เกณฑ์)
            </div>
            <div className="mt-0.5 font-mono text-xl font-bold text-amber-800 tabular-nums">
              {employeeSummary?.lateCount1 ?? 0} / {employeeSummary?.lateCount2 ?? 0}{' '}
              <span className="text-[11px] font-sans font-normal text-amber-800">
                ครั้ง
              </span>
            </div>
            <div className="text-[10px] text-amber-900/85 tabular-nums">
              {m1.time}: {employeeSummary?.lateMinutes1 ?? 0} น. · {m2.time}:{' '}
              {employeeSummary?.lateMinutes2 ?? 0} น.
            </div>
          </div>

          <div className="rounded-lg border border-sky-300 bg-sky-50/60 p-2.5">
            <div className="text-[10px] font-semibold text-sky-900">
              วันลาและชี้แจงรวม
            </div>
            <div className="mt-0.5 font-mono text-xl font-bold text-sky-900 tabular-nums">
              {employeeSummary?.totalLeaveDays ?? 0}{' '}
              <span className="text-[11px] font-sans font-normal text-sky-800">
                วันลา
              </span>
            </div>
            <div className="text-[10px] text-sky-900/85 tabular-nums">
              ราชการ {employeeSummary?.officialDutyDays ?? 0} · ลืมสแกน{' '}
              {employeeSummary?.forgotScanDays ?? 0} · รอชี้แจง{' '}
              {employeeSummary?.unexplainedMissingDays ?? 0}
            </div>
          </div>
        </section>

        {/* Section 1: Leave Breakdown Table */}
        <section className="space-y-1.5">
          <h2 className="font-display text-xs font-bold text-slate-900">
            1. สรุปยอดวันลาและการชี้แจงแยกตามประเภท (หน่วย: วัน)
          </h2>
          <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
            <thead>
              <tr className="bg-slate-100 text-slate-800">
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-center">
                  ลาป่วย
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-center">
                  ลากิจ
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-center">
                  ลาพักผ่อน
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-center">
                  ลาอื่นๆ
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-center bg-sky-50 text-sky-900">
                  รวมวันลา
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-center">
                  ไปราชการ/อบรม
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-center">
                  ลืมสแกน
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-center bg-rose-50 text-rose-800">
                  รอชี้แจง
                </th>
              </tr>
            </thead>
            <tbody className="font-mono tabular-nums text-center">
              <tr>
                <td className="border-r border-b border-slate-400 px-2 py-1.5 font-semibold text-sky-900">
                  {employeeSummary?.sickLeaveDays ?? 0} วัน
                </td>
                <td className="border-r border-b border-slate-400 px-2 py-1.5 font-semibold text-indigo-900">
                  {employeeSummary?.personalLeaveDays ?? 0} วัน
                </td>
                <td className="border-r border-b border-slate-400 px-2 py-1.5 font-semibold text-emerald-800">
                  {employeeSummary?.vacationLeaveDays ?? 0} วัน
                </td>
                <td className="border-r border-b border-slate-400 px-2 py-1.5">
                  {employeeSummary?.otherLeaveDays ?? 0} วัน
                </td>
                <td className="border-r border-b border-slate-400 px-2 py-1.5 font-bold text-sky-950 bg-sky-50/60">
                  {employeeSummary?.totalLeaveDays ?? 0} วัน
                </td>
                <td className="border-r border-b border-slate-400 px-2 py-1.5 text-amber-900">
                  {employeeSummary?.officialDutyDays ?? 0} วัน
                </td>
                <td className="border-r border-b border-slate-400 px-2 py-1.5 text-orange-800">
                  {employeeSummary?.forgotScanDays ?? 0} วัน
                </td>
                <td className="border-r border-b border-slate-400 px-2 py-1.5 font-bold text-rose-700 bg-rose-50/50">
                  {employeeSummary?.unexplainedMissingDays ?? 0} วัน
                </td>
              </tr>
            </tbody>
          </table>
        </section>

        {/* Section 2: Chronological Daily Log */}
        <section className="space-y-1.5">
          <h2 className="font-display text-xs font-bold text-slate-900">
            2. รายละเอียดประวัติการเข้าปฏิบัติงานรายวัน ({displayedEntries.length}{' '}
            วัน{onlyNotableDays ? ' — เฉพาะวันมาสาย/ลา/ไม่พบสแกน' : ''})
          </h2>
          {displayedEntries.length === 0 ? (
            <div className="rounded-lg border border-slate-300 bg-slate-50 px-3 py-3 text-center text-[11px] text-slate-600">
              {totalDays === 0
                ? 'ไม่พบข้อมูลการบันทึกเวลาของบุคลากรท่านนี้ในช่วงรอบประเมินที่เลือก'
                : 'ไม่พบประวัติมาสาย การลา หรือไม่พบสแกนในช่วงรอบประเมินนี้ (ปฏิบัติงานตรงเวลาครบทุกวัน)'}
            </div>
          ) : (
            <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
              <thead>
                <tr className="bg-slate-100 text-slate-800">
                  <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-7">
                    #
                  </th>
                  <th className="border-r border-b border-slate-400 px-2 py-1 text-center w-24">
                    วันที่
                  </th>
                  <th className="border-r border-b border-slate-400 px-2 py-1 text-center w-20">
                    เวลาเข้า
                  </th>
                  <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-28">
                    ผล ({m1.time} น.)
                  </th>
                  <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-28">
                    ผล ({m2.time} น.)
                  </th>
                  <th className="border-r border-b border-slate-400 px-2 py-1 text-left">
                    เหตุผล / ประเภทการลา / หมายเหตุ
                  </th>
                </tr>
              </thead>
              <tbody>
                {displayedEntries.map((d, idx) => {
                  const s1 = formatStatusCell(
                    d.primaryStatus,
                    d.primaryLateMinutes
                  );
                  const s2 = formatStatusCell(
                    d.secondaryStatus,
                    d.secondaryLateMinutes
                  );
                  const rowTint =
                    d.primaryStatus === 'late' ||
                    d.primaryStatus === 'late_and_early_out'
                      ? 'bg-amber-50/40'
                      : d.remark
                      ? 'bg-sky-50/35'
                      : d.primaryStatus !== 'on_time'
                      ? 'bg-rose-50/40'
                      : undefined;
                  return (
                    <tr key={d.dateKey} className={rowTint}>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums">
                        {idx + 1}
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-center font-mono tabular-nums font-medium">
                        {d.thaiDateLabel}
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-center font-mono tabular-nums">
                        {d.firstTime ?? '—'}
                      </td>
                      <td
                        className={`border-r border-b border-slate-400 px-2 py-1 font-mono tabular-nums ${s1.toneClass}`}
                      >
                        {s1.label}
                      </td>
                      <td
                        className={`border-r border-b border-slate-400 px-2 py-1 font-mono tabular-nums ${s2.toneClass}`}
                      >
                        {s2.label}
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-slate-800">
                        {d.remark ||
                          (d.primaryStatus === 'on_time'
                            ? '—'
                            : 'รอชี้แจงเหตุผล')}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
        </section>

        {/* Official Sign-Off Footer */}
        <footer className="pt-4 mt-2 border-t-2 border-slate-800 grid grid-cols-2 gap-6 break-inside-avoid">
          <div className="text-center space-y-1">
            <div className="text-[11px] font-semibold text-slate-800">
              ผู้ตรวจสอบข้อมูลการปฏิบัติงาน
            </div>
            <div className="pt-6 text-[11px] text-slate-800">
              ลงชื่อ ............................................................
            </div>
            <div className="text-[11px] text-slate-900">
              ( .................................................. )
            </div>
            <div className="text-[10px] text-slate-600">
              เจ้าหน้าที่ผู้ตรวจสอบเวลาปฏิบัติงาน
            </div>
            <div className="text-[10px] text-slate-500">
              วันที่ ........ / ................. / ............
            </div>
          </div>

          <div className="text-center space-y-1">
            <div className="text-[11px] font-semibold text-slate-800">
              ผู้บังคับบัญชา / ผู้ประเมิน
            </div>
            <div className="pt-6 text-[11px] text-slate-800">
              ลงชื่อ ............................................................
            </div>
            <div className="text-[11px] text-slate-900">
              ( .................................................. )
            </div>
            <div className="text-[10px] text-slate-600">
              ผู้อำนวยการ / หัวหน้าส่วนราชการ
            </div>
            <div className="text-[10px] text-slate-500">
              วันที่ ........ / ................. / ............
            </div>
          </div>
        </footer>
      </article>
    </div>
  );
}
