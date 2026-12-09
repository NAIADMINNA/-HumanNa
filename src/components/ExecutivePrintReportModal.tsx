import { useRef, useState } from 'react';
import html2canvas from 'html2canvas-pro';
import { jsPDF } from 'jspdf';
import {
  Check,
  Download,
  FileText,
  LayoutGrid,
  Loader2,
  Printer,
  X,
} from 'lucide-react';
import type {
  AttendanceRules,
  AttendanceSummary,
  MatchedAttendanceRecord,
} from '../types/attendance';
import {
  compareEmploymentTypes,
  type DailyAuditSnapshot,
  type EmployeeMonthlyRollup,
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

type PrintTemplateStyle = 'executive_one_page' | 'standard_memo';
type PrintSlotScope = 'both' | 'primary' | 'secondary';

interface ExecutivePrintReportModalProps {
  payload: ExecutivePrintReportPayload | null;
  onClose: () => void;
}

const REPORT_META_KEY = 'hr_attendance_print_meta_v2';

interface PrintHeaderMeta {
  department: string;
  checkerName: string;
  checkerTitle: string;
  approverName: string;
  approverTitle: string;
  templateStyle: PrintTemplateStyle;
  slotScope: PrintSlotScope;
}

function loadPrintMeta(): PrintHeaderMeta {
  const fallback: PrintHeaderMeta = {
    department: 'กลุ่มงานบริหารงานบุคคล / ฝ่ายอำนวยการ',
    checkerName: '',
    checkerTitle: 'เจ้าหน้าที่ผู้ตรวจสอบเวลาปฏิบัติงาน',
    approverName: '',
    approverTitle: 'ผู้อำนวยการ / หัวหน้าส่วนราชการ',
    templateStyle: 'executive_one_page',
    slotScope: 'both',
  };
  try {
    const raw =
      window.localStorage.getItem(REPORT_META_KEY) ||
      window.localStorage.getItem('hr_attendance_print_meta_v1');
    if (!raw) return fallback;
    const p = JSON.parse(raw) as Partial<PrintHeaderMeta>;
    return {
      department: p.department ?? fallback.department,
      checkerName: p.checkerName ?? '',
      checkerTitle: p.checkerTitle ?? fallback.checkerTitle,
      approverName: p.approverName ?? '',
      approverTitle: p.approverTitle ?? fallback.approverTitle,
      templateStyle:
        p.templateStyle === 'standard_memo'
          ? 'standard_memo'
          : 'executive_one_page',
      slotScope:
        p.slotScope === 'primary' || p.slotScope === 'secondary'
          ? p.slotScope
          : 'both',
    };
  } catch {
    return fallback;
  }
}

function isLateStatus(status: string): boolean {
  return status === 'late' || status === 'late_and_early_out';
}

function isMissingStatus(status: string): boolean {
  return (
    status === 'incomplete_scan' ||
    status === 'no_scan' ||
    status === 'not_in_pdf'
  );
}

export function ExecutivePrintReportModal({
  payload,
  onClose,
}: ExecutivePrintReportModalProps) {
  const [meta, setMeta] = useState<PrintHeaderMeta>(() => loadPrintMeta());
  const [isExportingPdf, setIsExportingPdf] = useState(false);
  const [pdfNotice, setPdfNotice] = useState<{
    tone: 'success' | 'info' | 'error';
    text: string;
  } | null>(null);
  const sheetRef = useRef<HTMLElement | null>(null);

  if (!payload) return null;

  const updateMeta = (patch: Partial<PrintHeaderMeta>) => {
    setMeta((prev) => {
      const next = { ...prev, ...patch };
      try {
        window.localStorage.setItem(REPORT_META_KEY, JSON.stringify(next));
      } catch {
        // Ignore storage errors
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

  const handleDownloadPdf = async () => {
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
      const sheetHeight = Math.max(sheetEl.scrollHeight, Math.ceil(sheetRect.height));

      // Measure indivisible DOM blocks & table headers in live layout coordinates (0..sheetHeight)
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

      // Keep top banner, signature footer, KPI strip, headings, table headers, and every table row intact
      sheetEl.querySelectorAll('header, footer').forEach((el) => pushKeep(el));
      sheetEl
        .querySelectorAll('section.grid, table thead, table tbody > tr, p')
        .forEach((el) => pushKeep(el));

      // Keep section headings & 3.1/3.2 sub-headings glued together with the top of their table/first row
      sheetEl.querySelectorAll('h2').forEach((h2) => {
        const hRect = relRect(h2);
        const nextEl = h2.nextElementSibling;
        if (nextEl) {
          const firstRow =
            nextEl.querySelector('tbody > tr') ??
            nextEl.querySelector('thead') ??
            nextEl;
          const targetRect = relRect(firstRow);
          rawKeepBlocks.push({
            top: hRect.top,
            bottom: Math.max(hRect.bottom, targetRect.bottom),
          });
        } else {
          rawKeepBlocks.push(hRect);
        }
      });

      sheetEl.querySelectorAll('table').forEach((tbl) => {
        const prev = tbl.previousElementSibling;
        if (prev && prev.tagName !== 'H2') {
          const pRect = relRect(prev);
          const firstRow =
            tbl.querySelector('tbody > tr') ?? tbl.querySelector('thead');
          if (firstRow) {
            const rRect = relRect(firstRow);
            rawKeepBlocks.push({
              top: pRect.top,
              bottom: Math.max(pRect.bottom, rRect.bottom),
            });
          }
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

      // Capture full exact sheet without mutating box-model dimensions (1:1 coordinate match)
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
            '[data-print-sheet="true"]'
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

      // Exact coordinate mapping (never subtract pixels from row top so previous row's bottom border is never sliced off)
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
      const marginBottomMm = 14; // leaves crisp room for Thai page footer
      const contentWidthMm = pageWidthMm - marginXMm * 2;
      const contentHeightMm = pageHeightMm - marginTopMm - marginBottomMm;
      const maxPageHeightPx = Math.floor(
        (contentHeightMm / contentWidthMm) * canvas.width
      );

      const findTableContainingY = (y: number): TableRange | null => {
        for (const t of tables) {
          if (y > t.theadBottom + 2 && y < t.tableBottom - 2) {
            return t;
          }
        }
        return null;
      };

      // Pre-compute clean page slices snapped to exact DOM & table-row boundaries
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
        const bodyBudgetPx = Math.max(
          160,
          maxPageHeightPx - repeatHeaderPx
        );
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
        // Iteratively push page cut above any straddling row, heading, or signature block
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

        // If cut falls inside a table, snap precisely to the bottom border of the last fitting row
        const splitTable = findTableContainingY(cutY);
        if (splitTable) {
          let snappedRowBottom: number | null = null;
          for (const rb of splitTable.rowBottoms) {
            if (rb <= cutY + borderPx && rb > cursorY + 24) {
              snappedRowBottom = rb;
            }
          }
          if (snappedRowBottom !== null) {
            cutY = snappedRowBottom;
          }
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

          // Reinforce crisp single-line borders on split/repeated table edges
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

      const renderThaiFooterImage = (
        pageNum: number,
        totalPages: number
      ): string => {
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
          const leftLabel =
            payload.kind === 'daily'
              ? `รายงานผลการตรวจสอบเวลาปฏิบัติงาน ประจำวันที่ ${payload.dateLabel}`
              : `รายงานสรุปสถิติการปฏิบัติงานสะสม รอบ ${payload.periodTitle}`;
          ctx.fillText(leftLabel, 0, 28);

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

        // Crisp Thai page footer at the bottom of every page
        const footerData = renderThaiFooterImage(idx + 1, totalPages);
        pdf.addImage(
          footerData,
          'PNG',
          marginXMm,
          pageHeightMm - 11,
          contentWidthMm,
          6,
          undefined,
          'FAST'
        );
      });

      const safeTag =
        payload.kind === 'daily'
          ? payload.dateLabel.replace(/[\\/\s]+/g, '-')
          : payload.periodTitle.replace(/[\\/\s]+/g, '_');
      const fileName =
        payload.kind === 'daily'
          ? `รายงานตรวจเวลา_${safeTag}.pdf`
          : `รายงานตรวจเวลาสะสม_${safeTag}.pdf`;

      pdf.save(fileName);
      setPdfNotice({
        tone: 'success',
        text: `บันทึกไฟล์ "${fileName}" (${totalPages} หน้า A4) เรียบร้อยแล้ว — จัดหน้าอัตโนมัติไม่ตัดกลางแถว พร้อมหัวตารางต่อเนื่องและเลขหน้าครบถ้วน`,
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

  const handlePrint = () => {
    setPdfNotice(null);
    let inIframe = false;
    try {
      inIframe = window.self !== window.top;
    } catch {
      inIframe = true;
    }
    try {
      window.print();
    } catch {
      // Blocked by sandboxed iframe
    }
    if (inIframe) {
      setPdfNotice({
        tone: 'info',
        text: 'หากหน้าต่างสั่งพิมพ์ไม่เด้งขึ้นในหน้าพรีวิว กรุณากดปุ่ม "ดาวน์โหลด PDF (A4)" สีฟ้า เพื่อบันทึกไฟล์แล้วสั่งพิมพ์ได้ทันทีครับ',
      });
    }
  };

  const isExecutive = meta.templateStyle === 'executive_one_page';

  const criterionLabel =
    meta.slotScope === 'primary'
      ? `เกณฑ์เวลา ${m1.time} น.`
      : meta.slotScope === 'secondary'
      ? `เกณฑ์เวลา ${m2.time} น.`
      : `เปรียบเทียบ ${m1.time} น. และ ${m2.time} น.`;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="รายงานพร้อมพิมพ์ A4 สำหรับผู้บริหาร"
      className="fixed inset-0 z-50 bg-[#0F2C52]/55 backdrop-blur-[2px] overflow-y-auto p-4 sm:p-6 print:static print:inset-auto print:bg-white print:p-0 print:overflow-visible"
    >
      {/* Top Action & Template Selector Bar (hidden when printing) */}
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
                เลือกสลับรูปแบบเอกสาร เกณฑ์เวลา และกรอกชื่อผู้ลงนามก่อนสั่งพิมพ์หรือบันทึกเป็น PDF
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => void handleDownloadPdf()}
              disabled={isExportingPdf}
              className="clay-btn-primary inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold disabled:opacity-60 cursor-pointer"
            >
              {isExportingPdf ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <Download className="w-4 h-4" />
              )}
              <span>
                {isExportingPdf ? 'กำลังสร้างไฟล์ PDF...' : 'ดาวน์โหลด PDF (A4)'}
              </span>
            </button>
            <button
              type="button"
              onClick={handlePrint}
              disabled={isExportingPdf}
              className="clay-btn-white inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-[#154A9B] cursor-pointer"
            >
              <Printer className="w-4 h-4" />
              <span>สั่งพิมพ์</span>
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
                : pdfNotice.tone === 'error'
                ? 'bg-rose-50 text-rose-800 border border-rose-200'
                : 'bg-sky-50 text-[#154A9B] border border-sky-200'
            }`}
          >
            {pdfNotice.tone === 'success' && (
              <Check className="w-3.5 h-3.5 shrink-0" />
            )}
            <span>{pdfNotice.text}</span>
          </div>
        )}

        {/* Template Style & Criterion Switcher */}
        <div className="flex flex-wrap items-center justify-between gap-2.5 pt-2 border-t border-[#DCEBFF]">
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="text-[11px] font-semibold text-[#3C6696] mr-1 inline-flex items-center gap-1">
              <LayoutGrid className="w-3.5 h-3.5 text-[#1D6FEB]" />
              รูปแบบรายงาน:
            </span>
            <button
              type="button"
              onClick={() => updateMeta({ templateStyle: 'executive_one_page' })}
              className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer ${
                isExecutive
                  ? 'clay-btn-primary text-white'
                  : 'clay-btn-white text-[#244E80]'
              }`}
            >
              แบบที่ 2: สรุปผู้บริหาร 1 หน้า A4
            </button>
            <button
              type="button"
              onClick={() => updateMeta({ templateStyle: 'standard_memo' })}
              className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer ${
                !isExecutive
                  ? 'clay-btn-primary text-white'
                  : 'clay-btn-white text-[#244E80]'
              }`}
            >
              แบบมาตรฐาน (รายละเอียด)
            </button>
          </div>

          {isExecutive && (
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-[11px] font-semibold text-[#3C6696]">
                เกณฑ์เวลา:
              </span>
              {(
                [
                  { id: 'both', label: `ทั้ง 2 เกณฑ์ (${m1.time} / ${m2.time})` },
                  { id: 'primary', label: `เฉพาะ ${m1.time} น.` },
                  { id: 'secondary', label: `เฉพาะ ${m2.time} น.` },
                ] as const
              ).map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => updateMeta({ slotScope: opt.id })}
                  className={`px-2.5 py-1 rounded-xl text-[11px] font-semibold transition-all cursor-pointer ${
                    meta.slotScope === opt.id
                      ? 'bg-[#D6FCE6] text-[#065F46] border border-emerald-400'
                      : 'bg-white text-[#3C6696] border border-sky-200 hover:bg-sky-50'
                  }`}
                >
                  {opt.label}
                </button>
              ))}
            </div>
          )}
        </div>

        {/* Editable Header & Signer Inputs */}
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
      {isExecutive ? (
        <article
          ref={sheetRef}
          data-print-sheet="true"
          className="print-sheet max-w-[210mm] mx-auto bg-white text-slate-900 rounded-2xl border-2 border-[#7DB7F8] shadow-2xl p-6 sm:p-7 print:shadow-none print:border-0 print:rounded-none print:p-0 print:max-w-none space-y-4 text-[12px] leading-snug"
        >
          <div className="space-y-4">
            {/* Executive One-Page Formal Top Banner */}
            <header className="border-t-4 border-[#0F2C52] border-b border-slate-300 pt-3 pb-3 flex flex-wrap items-start justify-between gap-3">
              <div className="space-y-0.5 min-w-0">
                <div className="text-[10px] font-semibold tracking-wider uppercase text-[#1D4E89]">
                  EXECUTIVE ATTENDANCE SUMMARY · รายงานสรุปผู้บริหาร (1 หน้า A4)
                </div>
                <h1 className="font-display text-[17px] font-bold text-slate-950 leading-tight">
                  {payload.kind === 'daily'
                    ? `รายงานสรุปการมาปฏิบัติงานประจำวันที่ ${payload.dateLabel}`
                    : `รายงานสรุปสถิติการปฏิบัติงานสะสม รอบ ${payload.periodTitle}`}
                </h1>
                <p className="text-[11px] text-slate-600">
                  {meta.department || 'ส่วนราชการ'}
                </p>
              </div>
              <div className="text-right text-[11px] space-y-1 shrink-0">
                <div className="inline-block px-2.5 py-0.5 rounded-md bg-slate-100 border border-slate-300 font-semibold text-slate-800">
                  {criterionLabel}
                </div>
                <div className="text-[10px] text-slate-500">
                  วันที่จัดทำรายงาน:{' '}
                  <span className="font-mono tabular-nums font-medium text-slate-700">
                    {todayThai}
                  </span>
                </div>
              </div>
            </header>

            {payload.kind === 'daily' ? (
              <ExecutiveDailyOnePageBody
                payload={payload}
                slotScope={meta.slotScope}
              />
            ) : (
              <ExecutiveMonthlyOnePageBody
                payload={payload}
                slotScope={meta.slotScope}
              />
            )}
          </div>

          {/* Compact Executive Sign-Off Footer */}
          <footer className="pt-4 mt-2 border-t-2 border-slate-800 grid grid-cols-2 gap-6 break-inside-avoid">
            <div className="text-center space-y-1">
              <div className="text-[11px] font-semibold text-slate-800">
                ผู้ตรวจสอบและจัดทำรายงาน
              </div>
              <div className="pt-6 text-[11px] text-slate-800">
                ลงชื่อ ............................................................
              </div>
              <div className="text-[11px] text-slate-900">
                ( {meta.checkerName || '..................................................'} )
              </div>
              <div className="text-[10px] text-slate-600">
                {meta.checkerTitle || 'เจ้าหน้าที่ผู้ตรวจสอบเวลาปฏิบัติงาน'}
              </div>
              <div className="text-[10px] text-slate-500">
                วันที่ ........ / ................. / ............
              </div>
            </div>

            <div className="text-center space-y-1">
              <div className="text-[11px] font-semibold text-slate-800 flex items-center justify-center gap-3">
                <span>ความเห็นผู้บังคับบัญชา:</span>
                <span className="font-normal text-slate-700">
                  ☐ ทราบ &nbsp; ☐ ดำเนินการตามเสนอ
                </span>
              </div>
              <div className="pt-6 text-[11px] text-slate-800">
                ลงชื่อ ............................................................
              </div>
              <div className="text-[11px] text-slate-900">
                ( {meta.approverName || '..................................................'} )
              </div>
              <div className="text-[10px] text-slate-600">
                {meta.approverTitle || 'ผู้อำนวยการ / หัวหน้าส่วนราชการ'}
              </div>
              <div className="text-[10px] text-slate-500">
                วันที่ ........ / ................. / ............
              </div>
            </div>
          </footer>
        </article>
      ) : (
        <article
          ref={sheetRef}
          data-print-sheet="true"
          className="print-sheet max-w-[210mm] mx-auto bg-white text-slate-900 rounded-2xl border-2 border-[#7DB7F8] shadow-2xl p-8 sm:p-10 print:shadow-none print:border-0 print:rounded-none print:p-0 print:max-w-none space-y-5 text-[13px] leading-relaxed"
        >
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
      )}
    </div>
  );
}

/* ============================================================================
 * Template 2: Executive One-Page A4 — Daily
 * ============================================================================ */
function ExecutiveDailyOnePageBody({
  payload,
  slotScope,
}: {
  payload: Extract<ExecutivePrintReportPayload, { kind: 'daily' }>;
  slotScope: PrintSlotScope;
}) {
  const m1 = getMorningSlotMeta(payload.rules, 'primary');
  const m2 = getMorningSlotMeta(payload.rules, 'secondary');

  const activeRecords =
    slotScope === 'secondary' ? payload.secondaryRecords : payload.primaryRecords;
  const activeSummary =
    slotScope === 'secondary' ? payload.secondarySummary : payload.primarySummary;
  const secondaryByKey = new Map(
    payload.secondaryRecords.map((r) => [r.key, r])
  );
  const remarkStats = summarizeRemarkCategories(activeRecords);

  const totalStaff = activeSummary.totalExcel || activeRecords.length;
  const rate1 = totalStaff
    ? Math.round((payload.primarySummary.onTime / totalStaff) * 1000) / 10
    : 0;
  const rate2 = totalStaff
    ? Math.round((payload.secondarySummary.onTime / totalStaff) * 1000) / 10
    : 0;
  const activeRate = slotScope === 'secondary' ? rate2 : rate1;

  const totalMissing =
    activeSummary.incompleteScan +
    activeSummary.noScan +
    activeSummary.notInPdf;

  // Group breakdown by Employment Type (ข้าราชการ -> พนักงานราชการ -> พนักงานกองทุน -> ลูกจ้างชั่วคราว)
  const typeBuckets = new Map<
    string,
    {
      employmentType: string;
      total: number;
      onTime1: number;
      late1: number;
      late2: number;
      explained: number;
      unexplainedMissing: number;
    }
  >();

  for (const r of payload.primaryRecords) {
    const r2 = secondaryByKey.get(r.key);
    const empType = r.employee.employmentType || 'ไม่ระบุประเภท';
    let b = typeBuckets.get(empType);
    if (!b) {
      b = {
        employmentType: empType,
        total: 0,
        onTime1: 0,
        late1: 0,
        late2: 0,
        explained: 0,
        unexplainedMissing: 0,
      };
      typeBuckets.set(empType, b);
    }
    b.total++;
    const refRec = slotScope === 'secondary' && r2 ? r2 : r;
    if (refRec.status === 'on_time') b.onTime1++;
    if (isLateStatus(r.status)) b.late1++;
    if (r2 && isLateStatus(r2.status)) b.late2++;
    if (refRec.remark.trim()) {
      b.explained++;
    } else if (isMissingStatus(refRec.status)) {
      b.unexplainedMissing++;
    }
  }

  const orderedTypes = Array.from(typeBuckets.values()).sort((a, b) =>
    compareEmploymentTypes(a.employmentType, b.employmentType)
  );

  // Focused Late-Only List
  const lateRows = payload.primaryRecords
    .filter((r) => {
      const r2 = secondaryByKey.get(r.key);
      if (slotScope === 'primary') return isLateStatus(r.status);
      if (slotScope === 'secondary') return Boolean(r2 && isLateStatus(r2.status));
      return isLateStatus(r.status) || Boolean(r2 && isLateStatus(r2.status));
    })
    .sort((a, b) => {
      const la =
        slotScope === 'secondary'
          ? secondaryByKey.get(a.key)?.lateMinutes ?? 0
          : a.lateMinutes;
      const lb =
        slotScope === 'secondary'
          ? secondaryByKey.get(b.key)?.lateMinutes ?? 0
          : b.lateMinutes;
      return lb - la || compareEmploymentTypes(a.employee.employmentType, b.employee.employmentType);
    });

  // Compact list of unexplained missing staff (names only to keep 1 page)
  const unexplainedMissingRows = activeRecords.filter(
    (r) => isMissingStatus(r.status) && !r.remark.trim()
  );

  return (
    <div className="space-y-3.5">
      {/* 1. Executive KPI Strip */}
      <section className="grid grid-cols-4 gap-2.5">
        <div className="rounded-lg border border-slate-300 bg-slate-50/80 p-2.5">
          <div className="text-[10px] font-semibold text-slate-600">
            บุคลากรในระบบทั้งหมด
          </div>
          <div className="mt-0.5 font-mono text-xl font-bold text-slate-900 tabular-nums">
            {totalStaff}{' '}
            <span className="text-[11px] font-sans font-normal text-slate-600">
              คน
            </span>
          </div>
          <div className="text-[10px] text-slate-500">
            สแกนเข้างาน {totalStaff - totalMissing} คน
          </div>
        </div>

        <div className="rounded-lg border border-emerald-300 bg-emerald-50/60 p-2.5">
          <div className="text-[10px] font-semibold text-emerald-900">
            มาปฏิบัติงานทันเวลา
          </div>
          <div className="mt-0.5 font-mono text-xl font-bold text-emerald-800 tabular-nums">
            {activeRate}%
          </div>
          <div className="text-[10px] text-emerald-800/90 tabular-nums">
            {slotScope === 'both'
              ? `${m1.time}: ${payload.primarySummary.onTime} · ${m2.time}: ${payload.secondarySummary.onTime} คน`
              : `${activeSummary.onTime} จาก ${totalStaff} คน`}
          </div>
        </div>

        <div className="rounded-lg border border-amber-300 bg-amber-50/70 p-2.5">
          <div className="text-[10px] font-semibold text-amber-900">
            มาสาย
          </div>
          <div className="mt-0.5 font-mono text-xl font-bold text-amber-800 tabular-nums">
            {slotScope === 'both'
              ? `${payload.primarySummary.late} / ${payload.secondarySummary.late}`
              : activeSummary.late}{' '}
            <span className="text-[11px] font-sans font-normal text-amber-800">
              คน
            </span>
          </div>
          <div className="text-[10px] text-amber-900/85 tabular-nums">
            {slotScope === 'both'
              ? `เกณฑ์ ${m1.time} น. / เกณฑ์ ${m2.time} น.`
              : `เกินเวลา ${slotScope === 'secondary' ? m2.time : m1.time} น.`}
          </div>
        </div>

        <div className="rounded-lg border border-rose-300 bg-rose-50/60 p-2.5">
          <div className="text-[10px] font-semibold text-rose-900">
            ไม่พบสแกนเช้า / ลา
          </div>
          <div className="mt-0.5 font-mono text-xl font-bold text-rose-800 tabular-nums">
            {totalMissing}{' '}
            <span className="text-[11px] font-sans font-normal text-rose-800">
              คน
            </span>
          </div>
          <div className="text-[10px] text-rose-900/85 tabular-nums">
            ชี้แจงแล้ว {remarkStats.explainedCount} · รอชี้แจง{' '}
            {remarkStats.unexplainedMissingCount}
          </div>
        </div>
      </section>

      {/* 2. Breakdown by Employment Type */}
      <section className="space-y-1.5">
        <h2 className="font-display text-xs font-bold text-slate-900 flex items-center justify-between">
          <span>1. สรุปภาพรวมแยกตามประเภทบุคลากร (หน่วย: คน)</span>
          <span className="text-[10px] font-normal text-slate-500">
            ลา {remarkStats.leaveCount} คน · ไปราชการ/อบรม{' '}
            {remarkStats.officialDutyCount} คน · ลืมสแกน {remarkStats.forgotScanCount} คน
          </span>
        </h2>
        <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
          <thead>
            <tr className="bg-slate-100 text-slate-800">
              <th className="border-r border-b border-slate-400 px-2.5 py-1.5 text-left">
                ประเภทบุคลากร
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-16">
                ทั้งหมด (คน)
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-18">
                ทันเวลา (คน)
              </th>
              {slotScope === 'both' ? (
                <>
                  <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-22">
                    สาย {m1.time} (คน)
                  </th>
                  <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-22">
                    สาย {m2.time} (คน)
                  </th>
                </>
              ) : (
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-18">
                  มาสาย (คน)
                </th>
              )}
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-22">
                ลา/ชี้แจง (คน)
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-22">
                รอชี้แจง (คน)
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-16">
                ทันเวลา%
              </th>
            </tr>
          </thead>
          <tbody className="font-mono tabular-nums">
            {orderedTypes.map((row) => {
              const pct = row.total
                ? Math.round((row.onTime1 / row.total) * 1000) / 10
                : 0;
              return (
                <tr key={row.employmentType}>
                  <td className="border-r border-b border-slate-400 px-2.5 py-1 font-sans font-medium text-slate-900">
                    {row.employmentType}
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right">
                    {row.total}
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold text-emerald-800">
                    {row.onTime1}
                  </td>
                  {slotScope === 'both' ? (
                    <>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold text-amber-800">
                        {row.late1}
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold text-amber-800">
                        {row.late2}
                      </td>
                    </>
                  ) : (
                    <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold text-amber-800">
                      {slotScope === 'secondary' ? row.late2 : row.late1}
                    </td>
                  )}
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right text-slate-700">
                    {row.explained}
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold text-rose-700">
                    {row.unexplainedMissing}
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold">
                    {pct}%
                  </td>
                </tr>
              );
            })}
            <tr className="bg-slate-100 font-bold">
              <td className="border-r border-b border-slate-400 px-2.5 py-1.5 font-sans">
                รวมทั้งหมด
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right">
                {totalStaff}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-emerald-800">
                {activeSummary.onTime}
              </td>
              {slotScope === 'both' ? (
                <>
                  <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-amber-800">
                    {payload.primarySummary.late}
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-amber-800">
                    {payload.secondarySummary.late}
                  </td>
                </>
              ) : (
                <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-amber-800">
                  {activeSummary.late}
                </td>
              )}
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right">
                {remarkStats.explainedCount}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-rose-700">
                {remarkStats.unexplainedMissingCount}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right">
                {activeRate}%
              </td>
            </tr>
          </tbody>
        </table>
      </section>

      {/* 3. Focused Late Personnel List */}
      <section className="space-y-1.5">
        <h2 className="font-display text-xs font-bold text-slate-900">
          2. รายชื่อเฉพาะผู้มาสาย ({lateRows.length} คน)
        </h2>
        {lateRows.length === 0 ? (
          <div className="rounded-lg border border-emerald-300 bg-emerald-50/50 px-3 py-2 text-[11px] text-emerald-900">
            ไม่มีบุคลากรมาสายในวันที่รายงาน บุคลากรที่สแกนเข้างานทุกคนปฏิบัติงานตรงเวลาครบถ้วน
          </div>
        ) : (
          <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
            <thead>
              <tr className="bg-slate-100 text-slate-800">
                <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-7">
                  #
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1 text-left">
                  ชื่อ-สกุล
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-28">
                  ประเภท
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1 text-center w-16">
                  เวลาเข้า
                </th>
                {slotScope === 'both' ? (
                  <>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-20">
                      สาย ({m1.time})
                    </th>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-20">
                      สาย ({m2.time})
                    </th>
                  </>
                ) : (
                  <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-24">
                    สาย (+นาที)
                  </th>
                )}
                <th className="border-r border-b border-slate-400 px-2 py-1 text-left">
                  หมายเหตุ
                </th>
              </tr>
            </thead>
            <tbody>
              {lateRows.map((r, idx) => {
                const r2 = secondaryByKey.get(r.key);
                return (
                  <tr key={r.key}>
                    <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums">
                      {idx + 1}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1 font-medium text-slate-900">
                      {r.employee.fullName}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1 text-[10px] text-slate-700">
                      {r.employee.employmentType}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1 text-center font-mono tabular-nums font-semibold">
                      {r.firstTime ?? '—'}
                    </td>
                    {slotScope === 'both' ? (
                      <>
                        <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums text-amber-800 font-semibold">
                          {r.lateMinutes > 0 ? `+${r.lateMinutes} น.` : 'ทันเวลา'}
                        </td>
                        <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums text-amber-800 font-semibold">
                          {r2 && r2.lateMinutes > 0
                            ? `+${r2.lateMinutes} น.`
                            : 'ทันเวลา'}
                        </td>
                      </>
                    ) : (
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums text-amber-800 font-semibold">
                        +
                        {slotScope === 'secondary'
                          ? r2?.lateMinutes ?? 0
                          : r.lateMinutes}{' '}
                        นาที
                      </td>
                    )}
                    <td className="border-r border-b border-slate-400 px-2 py-1 text-[10px] text-slate-700">
                      {r.remark || '—'}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </section>

      {/* 3. Explained Leave / Official Duty / Forgot Scan & Unexplained Missing Tables */}
      {(() => {
        const explainedLeaveRows = activeRecords
          .filter((r) => Boolean(r.remark.trim()) && !isLateStatus(r.status))
          .sort((a, b) =>
            compareEmploymentTypes(
              a.employee.employmentType,
              b.employee.employmentType
            )
          );
        const sortedUnexplained = [...unexplainedMissingRows].sort((a, b) =>
          compareEmploymentTypes(
            a.employee.employmentType,
            b.employee.employmentType
          )
        );
        if (explainedLeaveRows.length === 0 && sortedUnexplained.length === 0) {
          return null;
        }
        return (
          <section className="space-y-2.5">
            <h2 className="font-display text-xs font-bold text-slate-900">
              3. รายชื่อผู้ไม่พบสแกนเช้า (แยกกลุ่มลาป่วย/ลาพักผ่อน/ลืมสแกน และกลุ่มรอชี้แจง)
            </h2>

            {explainedLeaveRows.length > 0 && (
              <div className="space-y-1.5">
                <div className="text-[11px] font-semibold text-sky-900">
                  3.1 ระบุเหตุผลแล้ว — ลาป่วย / ลาพักผ่อน / ลากิจ / ไปราชการ / ลืมสแกน ({explainedLeaveRows.length} คน)
                </div>
                <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
                  <thead>
                    <tr className="bg-sky-50 text-slate-800">
                      <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-7">
                        #
                      </th>
                      <th className="border-r border-b border-slate-400 px-2 py-1 text-left">
                        ชื่อ-สกุล
                      </th>
                      <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-28">
                        ประเภท
                      </th>
                      <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-44">
                        เหตุผล / ประเภทการลา
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {explainedLeaveRows.map((r, i) => (
                      <tr key={r.key}>
                        <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums">
                          {i + 1}
                        </td>
                        <td className="border-r border-b border-slate-400 px-2 py-1 font-medium text-slate-900">
                          {r.employee.fullName}
                        </td>
                        <td className="border-r border-b border-slate-400 px-2 py-1 text-[10px] text-slate-700">
                          {r.employee.employmentType}
                        </td>
                        <td className="border-r border-b border-slate-400 px-2 py-1 font-medium text-sky-900">
                          {r.remark.trim()}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {sortedUnexplained.length > 0 && (
              <div className="space-y-1.5">
                <div className="text-[11px] font-semibold text-rose-900">
                  3.2 ยังไม่ระบุเหตุผล / รอชี้แจง ({sortedUnexplained.length} คน)
                </div>
                <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
                  <thead>
                    <tr className="bg-rose-50 text-slate-800">
                      <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-7">
                        #
                      </th>
                      <th className="border-r border-b border-slate-400 px-2 py-1 text-left">
                        ชื่อ-สกุล
                      </th>
                      <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-28">
                        ประเภท
                      </th>
                      <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-44">
                        สถานะ
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {sortedUnexplained.map((r, i) => (
                      <tr key={r.key}>
                        <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums">
                          {i + 1}
                        </td>
                        <td className="border-r border-b border-slate-400 px-2 py-1 font-medium text-slate-900">
                          {r.employee.fullName}
                        </td>
                        <td className="border-r border-b border-slate-400 px-2 py-1 text-[10px] text-slate-700">
                          {r.employee.employmentType}
                        </td>
                        <td className="border-r border-b border-slate-400 px-2 py-1 text-rose-700 font-medium">
                          {r.status === 'incomplete_scan'
                            ? 'ไม่พบสแกนเช้า (รอชี้แจง)'
                            : r.status === 'no_scan'
                            ? 'ช่องเวลาว่าง (รอชี้แจง)'
                            : 'ไม่พบในไฟล์ PDF (รอชี้แจง)'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </section>
        );
      })()}
    </div>
  );
}

/* ============================================================================
 * Template 2: Executive One-Page A4 — Monthly / Cumulative
 * ============================================================================ */
function ExecutiveMonthlyOnePageBody({
  payload,
  slotScope,
}: {
  payload: Extract<ExecutivePrintReportPayload, { kind: 'monthly' }>;
  slotScope: PrintSlotScope;
}) {
  const m1 = getMorningSlotMeta(payload.rules, 'primary');
  const m2 = getMorningSlotMeta(payload.rules, 'secondary');

  const activeSnapshots =
    slotScope === 'secondary'
      ? payload.secondarySnapshots
      : payload.primarySnapshots;
  const activeRollups =
    slotScope === 'secondary'
      ? payload.secondaryRollups
      : payload.primaryRollups;
  const secMap = new Map(payload.secondaryRollups.map((r) => [r.key, r]));

  const isAlertEmp = (emp?: EmployeeMonthlyRollup) =>
    Boolean(
      emp &&
        payload.lateAlertConfig.enabled &&
        (emp.lateCount >= payload.lateAlertConfig.maxLateCountPerMonth ||
          emp.totalLateMinutes >=
            payload.lateAlertConfig.maxLateMinutesPerMonth)
    );

  const calcTotals = (
    snaps: DailyAuditSnapshot[],
    rollups: EmployeeMonthlyRollup[]
  ) => {
    let slots = 0;
    let onTime = 0;
    let late = 0;
    let missing = 0;
    for (const s of snaps) {
      slots += s.totalExcel;
      onTime += s.onTime;
      late += s.late;
      missing += s.incompleteScan + s.noScan + s.notInPdf;
    }
    return {
      days: snaps.length,
      rate: slots ? Math.round((onTime / slots) * 1000) / 10 : 0,
      late,
      missing,
      uniqueLate: rollups.filter((r) => r.lateCount > 0).length,
      alertCount: rollups.filter((r) => isAlertEmp(r)).length,
    };
  };

  const t1 = calcTotals(payload.primarySnapshots, payload.primaryRollups);
  const t2 = calcTotals(payload.secondarySnapshots, payload.secondaryRollups);
  const tActive = slotScope === 'secondary' ? t2 : t1;

  // Breakdown by Employment Type (ข้าราชการ -> พนักงานราชการ -> พนักงานกองทุน -> ลูกจ้างชั่วคราว)
  const typeMap = new Map<
    string,
    {
      employmentType: string;
      staffCount: number;
      onTimeSlots: number;
      totalSlots: number;
      late1: number;
      late2: number;
      uniqueLate: number;
      explainedDays: number;
      unexplainedDays: number;
      alertCount: number;
    }
  >();

  // Also collect per-person explained leave/forgot-scan entries & unexplained missing days
  const explainedLeavePeople: Array<{
    key: string;
    fullName: string;
    employmentType: string;
    reasonSummary: string;
    totalDays: number;
  }> = [];
  const unexplainedMissingPeople: Array<{
    key: string;
    fullName: string;
    employmentType: string;
    days: number;
  }> = [];
  let totalExplainedDays = 0;
  let totalUnexplainedDays = 0;

  for (const r of payload.primaryRollups) {
    const r2 = secMap.get(r.key);
    const ref = slotScope === 'secondary' && r2 ? r2 : r;
    const empType = r.employmentType || 'ไม่ระบุประเภท';
    let b = typeMap.get(empType);
    if (!b) {
      b = {
        employmentType: empType,
        staffCount: 0,
        onTimeSlots: 0,
        totalSlots: 0,
        late1: 0,
        late2: 0,
        uniqueLate: 0,
        explainedDays: 0,
        unexplainedDays: 0,
        alertCount: 0,
      };
      typeMap.set(empType, b);
    }
    b.staffCount++;
    b.onTimeSlots += ref.onTimeDays;
    b.totalSlots += ref.totalDaysTracked;
    b.late1 += r.lateCount;
    b.late2 += r2?.lateCount ?? 0;
    if (ref.lateCount > 0) b.uniqueLate++;

    const reasonCounts = new Map<string, number>();
    let empExplained = 0;
    let empUnexplained = 0;
    for (const day of Object.values(ref.dailyMap)) {
      const remark = day.remark.trim();
      if (remark) {
        empExplained++;
        reasonCounts.set(remark, (reasonCounts.get(remark) ?? 0) + 1);
      } else if (isMissingStatus(day.status)) {
        empUnexplained++;
      }
    }

    b.explainedDays += empExplained;
    b.unexplainedDays += empUnexplained;
    totalExplainedDays += empExplained;
    totalUnexplainedDays += empUnexplained;

    if (empExplained > 0) {
      const summary = Array.from(reasonCounts.entries())
        .map(([label, cnt]) => (cnt > 1 ? `${label} ${cnt} วัน` : `${label} 1 วัน`))
        .join(', ');
      explainedLeavePeople.push({
        key: r.key,
        fullName: r.fullName,
        employmentType: empType,
        reasonSummary: summary,
        totalDays: empExplained,
      });
    }
    if (empUnexplained > 0) {
      unexplainedMissingPeople.push({
        key: r.key,
        fullName: r.fullName,
        employmentType: empType,
        days: empUnexplained,
      });
    }

    if (
      slotScope === 'both'
        ? isAlertEmp(r) || isAlertEmp(r2)
        : isAlertEmp(ref)
    ) {
      b.alertCount++;
    }
  }

  explainedLeavePeople.sort(
    (a, b) =>
      b.totalDays - a.totalDays ||
      compareEmploymentTypes(a.employmentType, b.employmentType)
  );
  unexplainedMissingPeople.sort(
    (a, b) =>
      b.days - a.days ||
      compareEmploymentTypes(a.employmentType, b.employmentType)
  );

  const orderedTypes = Array.from(typeMap.values()).sort((a, b) =>
    compareEmploymentTypes(a.employmentType, b.employmentType)
  );

  // Focused Executive List: Alerted staff first, then late staff (cap at 18 rows to keep 1 page A4 clean)
  const focusedLateRollups = payload.primaryRollups
    .filter((r) => {
      const r2 = secMap.get(r.key);
      if (slotScope === 'primary') return r.lateCount > 0;
      if (slotScope === 'secondary') return (r2?.lateCount ?? 0) > 0;
      return r.lateCount > 0 || (r2?.lateCount ?? 0) > 0;
    })
    .sort((a, b) => {
      const aAlert = isAlertEmp(a) || isAlertEmp(secMap.get(a.key)) ? 1 : 0;
      const bAlert = isAlertEmp(b) || isAlertEmp(secMap.get(b.key)) ? 1 : 0;
      if (bAlert !== aAlert) return bAlert - aAlert;
      const aCount =
        slotScope === 'secondary' ? secMap.get(a.key)?.lateCount ?? 0 : a.lateCount;
      const bCount =
        slotScope === 'secondary' ? secMap.get(b.key)?.lateCount ?? 0 : b.lateCount;
      if (bCount !== aCount) return bCount - aCount;
      return b.totalLateMinutes - a.totalLateMinutes;
    });

  const displayRollups = focusedLateRollups.slice(0, 18);
  const hiddenCount = Math.max(0, focusedLateRollups.length - displayRollups.length);

  return (
    <div className="space-y-3.5">
      {/* 1. Executive Monthly KPI Strip */}
      <section className="grid grid-cols-4 gap-2.5">
        <div className="rounded-lg border border-slate-300 bg-slate-50/80 p-2.5">
          <div className="text-[10px] font-semibold text-slate-600">
            วันทำการที่ตรวจสอบ
          </div>
          <div className="mt-0.5 font-mono text-xl font-bold text-slate-900 tabular-nums">
            {activeSnapshots.length}{' '}
            <span className="text-[11px] font-sans font-normal text-slate-600">
              วัน
            </span>
          </div>
          <div className="text-[10px] text-slate-500">
            บุคลากรทั้งหมด {activeRollups.length} คน
          </div>
        </div>

        <div className="rounded-lg border border-emerald-300 bg-emerald-50/60 p-2.5">
          <div className="text-[10px] font-semibold text-emerald-900">
            อัตรามาตรงเวลาเฉลี่ย
          </div>
          <div className="mt-0.5 font-mono text-xl font-bold text-emerald-800 tabular-nums">
            {tActive.rate}%
          </div>
          <div className="text-[10px] text-emerald-800/90 tabular-nums">
            {slotScope === 'both'
              ? `${m1.time}: ${t1.rate}% · ${m2.time}: ${t2.rate}%`
              : `ตามเกณฑ์ ${slotScope === 'secondary' ? m2.time : m1.time} น.`}
          </div>
        </div>

        <div className="rounded-lg border border-amber-300 bg-amber-50/70 p-2.5">
          <div className="text-[10px] font-semibold text-amber-900">
            มาสายสะสมทั้งหมด
          </div>
          <div className="mt-0.5 font-mono text-xl font-bold text-amber-800 tabular-nums">
            {slotScope === 'both' ? `${t1.late} / ${t2.late}` : tActive.late}{' '}
            <span className="text-[11px] font-sans font-normal text-amber-800">
              ครั้ง
            </span>
          </div>
          <div className="text-[10px] text-amber-900/85 tabular-nums">
            ผู้เคยมาสาย {tActive.uniqueLate} คน
          </div>
        </div>

        <div className="rounded-lg border border-rose-300 bg-rose-50/60 p-2.5">
          <div className="text-[10px] font-semibold text-rose-900">
            เข้าเกณฑ์แจ้งเตือน
          </div>
          <div className="mt-0.5 font-mono text-xl font-bold text-rose-800 tabular-nums">
            {tActive.alertCount}{' '}
            <span className="text-[11px] font-sans font-normal text-rose-800">
              คน
            </span>
          </div>
          <div className="text-[10px] text-rose-900/85 tabular-nums">
            ลา/ชี้แจง {totalExplainedDays} วัน · รอชี้แจง {totalUnexplainedDays} วัน
          </div>
        </div>
      </section>

      {/* 2. Breakdown by Employment Type */}
      <section className="space-y-1.5">
        <h2 className="font-display text-xs font-bold text-slate-900 flex items-center justify-between">
          <span>1. สรุปสถิติสะสมแยกตามประเภทบุคลากร</span>
          <span className="text-[10px] font-normal text-slate-500">
            จำนวนคน = บุคลากรทั้งหมด · สายสะสม = จำนวนครั้งรวมทุกวันทำการ
          </span>
        </h2>
        <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
          <thead>
            <tr className="bg-slate-100 text-slate-800">
              <th className="border-r border-b border-slate-400 px-2.5 py-1.5 text-left">
                ประเภทบุคลากร
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-16">
                จำนวน (คน)
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-16">
                ทันเวลา%
              </th>
              {slotScope === 'both' ? (
                <>
                  <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-22">
                    สาย {m1.time} (ครั้ง)
                  </th>
                  <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-22">
                    สาย {m2.time} (ครั้ง)
                  </th>
                </>
              ) : (
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-22">
                  สายสะสม (ครั้ง)
                </th>
              )}
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-18">
                ผู้เคยสาย (คน)
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-20">
                ลา/ชี้แจง (วัน)
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-20">
                รอชี้แจง (วัน)
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-18">
                แจ้งเตือน (คน)
              </th>
            </tr>
          </thead>
          <tbody className="font-mono tabular-nums">
            {orderedTypes.map((row) => {
              const rate = row.totalSlots
                ? Math.round((row.onTimeSlots / row.totalSlots) * 1000) / 10
                : 0;
              return (
                <tr key={row.employmentType}>
                  <td className="border-r border-b border-slate-400 px-2.5 py-1 font-sans font-medium text-slate-900">
                    {row.employmentType}
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right">
                    {row.staffCount} คน
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold text-emerald-800">
                    {rate}%
                  </td>
                  {slotScope === 'both' ? (
                    <>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold text-amber-800">
                        {row.late1} ครั้ง
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold text-amber-800">
                        {row.late2} ครั้ง
                      </td>
                    </>
                  ) : (
                    <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold text-amber-800">
                      {slotScope === 'secondary' ? row.late2 : row.late1} ครั้ง
                    </td>
                  )}
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right">
                    {row.uniqueLate} คน
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right text-sky-800">
                    {row.explainedDays} วัน
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right text-rose-700">
                    {row.unexplainedDays} วัน
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-semibold text-rose-700">
                    {row.alertCount} คน
                  </td>
                </tr>
              );
            })}
            <tr className="bg-slate-100 font-bold">
              <td className="border-r border-b border-slate-400 px-2.5 py-1.5 font-sans">
                รวมทั้งหมด
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right">
                {activeRollups.length} คน
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-emerald-800">
                {tActive.rate}%
              </td>
              {slotScope === 'both' ? (
                <>
                  <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-amber-800">
                    {t1.late} ครั้ง
                  </td>
                  <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-amber-800">
                    {t2.late} ครั้ง
                  </td>
                </>
              ) : (
                <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-amber-800">
                  {tActive.late} ครั้ง
                </td>
              )}
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right">
                {tActive.uniqueLate} คน
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-sky-800">
                {totalExplainedDays} วัน
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-rose-700">
                {totalUnexplainedDays} วัน
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right text-rose-700">
                {tActive.alertCount} คน
              </td>
            </tr>
          </tbody>
        </table>
      </section>

      {/* 3. Focused Executive Action List: Alerted & Late Personnel Only */}
      <section className="space-y-1.5">
        <h2 className="font-display text-xs font-bold text-slate-900">
          2. รายชื่อเฉพาะผู้มาสาย / กลุ่มเข้าเกณฑ์แจ้งเตือน ({focusedLateRollups.length} คน)
        </h2>
        {displayRollups.length === 0 ? (
          <div className="rounded-lg border border-emerald-300 bg-emerald-50/50 px-3 py-2 text-[11px] text-emerald-900">
            ไม่มีบุคลากรที่มาสายในรอบรายงานนี้
          </div>
        ) : (
          <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
            <thead>
              <tr className="bg-slate-100 text-slate-800">
                <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-7">
                  #
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1 text-left">
                  ชื่อ-สกุล
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-28">
                  ประเภท
                </th>
                {slotScope === 'both' ? (
                  <>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-26">
                      สาย ({m1.time})
                    </th>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-26">
                      สาย ({m2.time})
                    </th>
                  </>
                ) : (
                  <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-32">
                    จำนวนครั้ง (รวมนาที)
                  </th>
                )}
                <th className="border-r border-b border-slate-400 px-2 py-1 text-center w-26">
                  สถานะแจ้งเตือน
                </th>
              </tr>
            </thead>
            <tbody>
              {displayRollups.map((emp, idx) => {
                const emp2 = secMap.get(emp.key);
                const ref = slotScope === 'secondary' && emp2 ? emp2 : emp;
                const alerted =
                  slotScope === 'both'
                    ? isAlertEmp(emp) || isAlertEmp(emp2)
                    : isAlertEmp(ref);
                return (
                  <tr
                    key={emp.key}
                    className={alerted ? 'bg-rose-50/50' : undefined}
                  >
                    <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums">
                      {idx + 1}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1 font-medium text-slate-900">
                      {emp.fullName}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1 text-[10px] text-slate-700">
                      {emp.employmentType}
                    </td>
                    {slotScope === 'both' ? (
                      <>
                        <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums">
                          {emp.lateCount > 0
                            ? `${emp.lateCount} ครั้ง (${emp.totalLateMinutes} น.)`
                            : '—'}
                        </td>
                        <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums">
                          {emp2 && emp2.lateCount > 0
                            ? `${emp2.lateCount} ครั้ง (${emp2.totalLateMinutes} น.)`
                            : '—'}
                        </td>
                      </>
                    ) : (
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums font-semibold text-amber-800">
                        {ref.lateCount} ครั้ง ({ref.totalLateMinutes} นาที)
                      </td>
                    )}
                    <td className="border-r border-b border-slate-400 px-2 py-1 text-center font-semibold">
                      {alerted ? (
                        <span className="text-rose-700">เข้าเกณฑ์แจ้งเตือน</span>
                      ) : (
                        <span className="text-slate-500 font-normal">ติดตามปกติ</span>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
        {hiddenCount > 0 && (
          <p className="text-[10px] text-slate-500 text-right">
            * แสดงเฉพาะลำดับความสำคัญสูงสุด {displayRollups.length} คนแรก (มีผู้มาสายอีก {hiddenCount} คน สามารถดูรายละเอียดทั้งหมดในแบบมาตรฐานหรือส่งออก Excel)
          </p>
        )}
      </section>

      {/* 4. Leave / Official Duty / Forgot Scan & Unexplained Missing Tables */}
      {(explainedLeavePeople.length > 0 ||
        unexplainedMissingPeople.length > 0) && (
        <section className="space-y-2.5">
          <h2 className="font-display text-xs font-bold text-slate-900">
            3. รายชื่อผู้ไม่พบสแกนเช้า (แยกกลุ่มลาป่วย/ลาพักผ่อน/ลืมสแกน และกลุ่มรอชี้แจง)
          </h2>

          {explainedLeavePeople.length > 0 && (
            <div className="space-y-1.5">
              <div className="text-[11px] font-semibold text-sky-900">
                3.1 ระบุเหตุผลแล้ว — ลาป่วย / ลาพักผ่อน / ลากิจ / ไปราชการ / ลืมสแกน ({explainedLeavePeople.length} คน · รวม {totalExplainedDays} วัน)
              </div>
              <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
                <thead>
                  <tr className="bg-sky-50 text-slate-800">
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-7">
                      #
                    </th>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-left">
                      ชื่อ-สกุล
                    </th>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-28">
                      ประเภท
                    </th>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-20">
                      จำนวน (วัน)
                    </th>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-left">
                      รายละเอียดเหตุผล / การลา
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {explainedLeavePeople.map((p, i) => (
                    <tr key={p.key}>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums">
                        {i + 1}
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 font-medium text-slate-900">
                        {p.fullName}
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-[10px] text-slate-700">
                        {p.employmentType}
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums font-semibold text-sky-900">
                        {p.totalDays} วัน
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-slate-800">
                        {p.reasonSummary}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {unexplainedMissingPeople.length > 0 && (
            <div className="space-y-1.5">
              <div className="text-[11px] font-semibold text-rose-900">
                3.2 ไม่พบสแกนเช้าและยังไม่ระบุเหตุผล / รอชี้แจง ({unexplainedMissingPeople.length} คน · รวม {totalUnexplainedDays} วัน)
              </div>
              <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
                <thead>
                  <tr className="bg-rose-50 text-slate-800">
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-7">
                      #
                    </th>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-left">
                      ชื่อ-สกุล
                    </th>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-28">
                      ประเภท
                    </th>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-right w-24">
                      ไม่พบสแกน (วัน)
                    </th>
                    <th className="border-r border-b border-slate-400 px-2 py-1 text-left w-36">
                      สถานะ
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {unexplainedMissingPeople.map((p, i) => (
                    <tr key={p.key}>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums">
                        {i + 1}
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 font-medium text-slate-900">
                        {p.fullName}
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-[10px] text-slate-700">
                        {p.employmentType}
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-right font-mono tabular-nums font-semibold text-rose-700">
                        {p.days} วัน
                      </td>
                      <td className="border-r border-b border-slate-400 px-2 py-1 text-rose-700">
                        รอชี้แจงเหตุผล
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </section>
      )}
    </div>
  );
}

/* ============================================================================
 * Standard Detailed Template (Preserved)
 * ============================================================================ */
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
      isLateStatus(r.status) || Boolean(r2 && isLateStatus(r2.status));
    const missingOrRemark =
      isMissingStatus(r.status) || Boolean(r.remark.trim());
    return lateEither || missingOrRemark;
  });

  return (
    <>
      {/* Dual-Format Executive Summary Comparison */}
      <section className="space-y-2">
        <h2 className="font-display text-sm font-bold text-slate-900">
          1. สรุปภาพรวมการเข้าปฏิบัติงานเปรียบเทียบทั้ง 2 เกณฑ์เวลา
        </h2>
        <table className="w-full border-separate border-spacing-0 text-xs border-t border-l border-slate-400">
          <thead>
            <tr className="bg-slate-100 text-slate-800">
              <th className="border-r border-b border-slate-400 px-3 py-2 text-left">
                รูปแบบเกณฑ์เวลา
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                บุคลากรทั้งหมด
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                มาทันเวลา
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                มาสาย
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                ไม่พบสแกนเช้า
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                ช่องเวลาว่าง
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                ไม่มีชื่อใน PDF
              </th>
            </tr>
          </thead>
          <tbody className="font-mono tabular-nums">
            <tr>
              <td className="border-r border-b border-slate-400 px-3 py-2 font-sans font-semibold">
                {m1.label} (ไม่เกิน {m1.time} น.)
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {payload.primarySummary.totalExcel}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right font-bold text-emerald-800">
                {payload.primarySummary.onTime}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right font-bold text-amber-800">
                {payload.primarySummary.late}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {payload.primarySummary.incompleteScan}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {payload.primarySummary.noScan}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {payload.primarySummary.notInPdf}
              </td>
            </tr>
            <tr>
              <td className="border-r border-b border-slate-400 px-3 py-2 font-sans font-semibold">
                {m2.label} (ไม่เกิน {m2.time} น.)
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {payload.secondarySummary.totalExcel}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right font-bold text-emerald-800">
                {payload.secondarySummary.onTime}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right font-bold text-amber-800">
                {payload.secondarySummary.late}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {payload.secondarySummary.incompleteScan}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {payload.secondarySummary.noScan}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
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
          <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
            <thead>
              <tr className="bg-slate-100 text-slate-800">
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-8">
                  #
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-left">
                  ชื่อ-สกุล / ตำแหน่ง · ประเภท
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-center w-16">
                  เวลาเข้า
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-left w-28">
                  ผล ({m1.time} น.)
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-left w-28">
                  ผล ({m2.time} น.)
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-left">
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
                    <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right font-mono tabular-nums">
                      {i + 1}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1.5">
                      <div className="font-semibold text-slate-900">
                        {r.employee.fullName}
                      </div>
                      <div className="text-[10px] text-slate-600">
                        {r.employee.positionTitle} · {r.employee.employmentType}
                      </div>
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1.5 text-center font-mono tabular-nums">
                      {r.firstTime ?? '—'}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1.5 font-mono tabular-nums">
                      {statusText(r)}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1.5 font-mono tabular-nums">
                      {statusText(r2)}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1.5">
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
        <table className="w-full border-separate border-spacing-0 text-xs border-t border-l border-slate-400">
          <thead>
            <tr className="bg-slate-100 text-slate-800">
              <th className="border-r border-b border-slate-400 px-3 py-2 text-left">
                รูปแบบเกณฑ์เวลา
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                วันทำการ
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                ทันเวลาเฉลี่ย
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                สายสะสม (ครั้ง)
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                ผู้เคยมาสาย (คน)
              </th>
              <th className="border-r border-b border-slate-400 px-2 py-2 text-right">
                เข้าเกณฑ์แจ้งเตือน
              </th>
            </tr>
          </thead>
          <tbody className="font-mono tabular-nums">
            <tr>
              <td className="border-r border-b border-slate-400 px-3 py-2 font-sans font-semibold">
                {m1.label} (ไม่เกิน {m1.time} น.)
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {t1.days}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right font-bold text-emerald-800">
                {t1.rate}%
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right font-bold text-amber-800">
                {t1.late}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {t1.uniqueLate}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right font-bold text-rose-700">
                {t1.alertPeople.length} คน
              </td>
            </tr>
            <tr>
              <td className="border-r border-b border-slate-400 px-3 py-2 font-sans font-semibold">
                {m2.label} (ไม่เกิน {m2.time} น.)
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {t2.days}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right font-bold text-emerald-800">
                {t2.rate}%
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right font-bold text-amber-800">
                {t2.late}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right">
                {t2.uniqueLate}
              </td>
              <td className="border-r border-b border-slate-400 px-2 py-2 text-right font-bold text-rose-700">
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
          <table className="w-full border-separate border-spacing-0 text-[11px] border-t border-l border-slate-400">
            <thead>
              <tr className="bg-slate-100 text-slate-800">
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right w-8">
                  #
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-left">
                  ชื่อ-สกุล / ตำแหน่ง · ประเภท
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right">
                  สาย ({m1.time} น.)
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right">
                  สาย ({m2.time} น.)
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-right">
                  ไม่พบสแกน (แจ้งเหตุผล)
                </th>
                <th className="border-r border-b border-slate-400 px-2 py-1.5 text-center">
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
                    <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right font-mono tabular-nums">
                      {idx + 1}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1.5">
                      <div className="font-semibold text-slate-900">
                        {emp.fullName}
                      </div>
                      <div className="text-[10px] text-slate-600">
                        {emp.positionTitle} · {emp.employmentType}
                      </div>
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right font-mono tabular-nums">
                      {emp.lateCount > 0
                        ? `${emp.lateCount} ครั้ง (${emp.totalLateMinutes} น.)`
                        : '—'}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right font-mono tabular-nums">
                      {emp2 && emp2.lateCount > 0
                        ? `${emp2.lateCount} ครั้ง (${emp2.totalLateMinutes} น.)`
                        : '—'}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1.5 text-right font-mono tabular-nums">
                      {missing > 0
                        ? `${missing} วัน (ชี้แจง ${emp.explainedNoScanCount})`
                        : '—'}
                    </td>
                    <td className="border-r border-b border-slate-400 px-2 py-1.5 text-center font-semibold">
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
