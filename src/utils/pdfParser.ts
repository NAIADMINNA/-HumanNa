import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import type {
  PdfEmployee,
  PdfParseResult,
  PdfPunchRecord,
} from '../types/attendance';
import {
  decodeThaiCrystalPdf,
  hasCrystalReportsSignature,
  normalizeThaiName,
} from './thaiPdfDecoder';

let workerInitPromise: Promise<void> | null = null;

/**
 * Loads pdfjs-dist's bundled legacy WorkerMessageHandler onto globalThis.pdfjsWorker.
 * This avoids spawning an external module Web Worker URL (/assets/pdf.worker.*.mjs),
 * which can hang or fail under deployed auth proxies, iframes, CSP, subpath hosting,
 * or older browsers that lack ES2025 APIs such as Promise.try.
 */
async function ensurePdfWorkerReady(): Promise<void> {
  const g = globalThis as typeof globalThis & {
    pdfjsWorker?: { WorkerMessageHandler?: unknown };
  };
  if (g.pdfjsWorker?.WorkerMessageHandler) {
    return;
  }
  if (!workerInitPromise) {
    workerInitPromise = import('pdfjs-dist/legacy/build/pdf.worker.min.mjs')
      .then((workerMod) => {
        g.pdfjsWorker = workerMod;
      })
      .catch((err) => {
        workerInitPromise = null;
        throw err;
      });
  }
  await workerInitPromise;
}

function withTimeout<T>(
  promise: Promise<T>,
  ms: number,
  message: string
): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  return Promise.race([
    promise.finally(() => {
      if (timer !== undefined) clearTimeout(timer);
    }),
    new Promise<never>((_, reject) => {
      timer = setTimeout(() => reject(new Error(message)), ms);
    }),
  ]);
}

interface PositionedToken {
  x: number;
  y: number;
  str: string;
}

const EMPLOYEE_ID_REGEX = /^\d{5,8}$/;
const DATE_REGEX = /^(\d{1,2}\/\d{1,2}\/\d{4})$/;
const TIME_REGEX = /^(\d{1,2}:\d{2})$/;
const PAGE_NUM_REGEX = /^\d+\/\d+$/;
const FOOTER_TIMESTAMP_REGEX = /^\d{1,2}\/[A-Za-z]{3}\/\d{4,5}/;

export async function parseAttendancePdf(
  buffer: ArrayBuffer
): Promise<PdfParseResult> {
  await ensurePdfWorkerReady();

  const data = new Uint8Array(buffer.slice(0));
  const loadingTask = pdfjsLib.getDocument({
    data,
    verbosity: 0,
    useSystemFonts: true,
    disableFontFace: true,
  });

  // First pass: extract positioned rows per page and detect document-level Crystal Reports Thai font encoding
  const pagesRows: Array<{ pageNum: number; rows: PositionedToken[][] }> = [];
  let isCrystalReportsDoc = false;
  let pageCount = 0;

  try {
    const doc = await withTimeout(
      loadingTask.promise,
      30_000,
      'การอ่านไฟล์ PDF ใช้เวลานานเกินกำหนด กรุณาตรวจสอบว่าไฟล์ไม่เสียหายหรือไม่ได้ตั้งรหัสผ่าน'
    );
    pageCount = doc.numPages;

    for (let pageNum = 1; pageNum <= doc.numPages; pageNum++) {
      const page = await doc.getPage(pageNum);
      const content = await page.getTextContent();

      const rowBuckets = new Map<number, PositionedToken[]>();
      for (const rawItem of content.items) {
        if (!('str' in rawItem)) continue;
        const str = rawItem.str.trim();
        if (!str) continue;

        if (!isCrystalReportsDoc && hasCrystalReportsSignature(str)) {
          isCrystalReportsDoc = true;
        }

        const x = Math.round(rawItem.transform[4]);
        const y = Math.round(rawItem.transform[5]);

        let targetKey: number | null = null;
        for (const existingY of rowBuckets.keys()) {
          if (Math.abs(existingY - y) <= 3) {
            targetKey = existingY;
            break;
          }
        }
        if (targetKey === null) {
          rowBuckets.set(y, [{ x, y, str }]);
        } else {
          rowBuckets.get(targetKey)!.push({ x, y, str });
        }
      }

      const sortedYs = Array.from(rowBuckets.keys()).sort((a, b) => b - a);
      const rows = sortedYs.map((y) =>
        rowBuckets.get(y)!.sort((a, b) => a.x - b.x)
      );
      pagesRows.push({ pageNum, rows });
    }
  } finally {
    try {
      await loadingTask.destroy();
    } catch {
      // Ignore cleanup errors
    }
  }

  const employees: PdfEmployee[] = [];
  const employeeById = new Map<string, PdfEmployee>();
  const dateSet = new Set<string>();

  let reportTitle = 'รายงานข้อมูลดิบเวลาปฏิบัติงาน';
  let dateRange = '';
  let currentEmployee: PdfEmployee | null = null;
  let crossPageFixedCount = 0;

  for (const { pageNum, rows } of pagesRows) {
    let seenFirstEmployeeOnPage = false;

    for (const tokens of rows) {
      const joined = tokens.map((t) => t.str).join(' ');

      // Capture report title & Buddhist-era date range from header
      if (joined.includes('รายงาน') || /\d{2}\/\d{2}\/25\d{2}/.test(joined)) {
        const rangeMatch =
          /(\d{1,2}\/\d{1,2}\/\d{4})\s+\S+\s+(\d{1,2}\/\d{1,2}\/\d{4})/.exec(
            joined
          );
        if (rangeMatch && !dateRange) {
          dateRange =
            rangeMatch[1] === rangeMatch[2]
              ? rangeMatch[1]
              : `${rangeMatch[1]} ถึง ${rangeMatch[2]}`;
        }
        if (joined.includes('รายงาน')) {
          reportTitle = decodeThaiCrystalPdf(joined, isCrystalReportsDoc);
        }
        continue;
      }

      // Skip table column headers and page footers
      if (
        tokens.some((t) => FOOTER_TIMESTAMP_REGEX.test(t.str)) ||
        (tokens.length <= 2 && tokens.some((t) => PAGE_NUM_REGEX.test(t.str))) ||
        joined.includes('เวลาแรก') ||
        joined.includes('เวลาส»')
      ) {
        continue;
      }

      const firstToken = tokens[0];

      // Case 1: Employee ID + Name row
      if (firstToken && EMPLOYEE_ID_REGEX.test(firstToken.str) && firstToken.x < 80) {
        seenFirstEmployeeOnPage = true;
        const empId = firstToken.str;
        const rawName = tokens
          .slice(1)
          .map((t) => t.str)
          .join(' ')
          .trim();
        const decodedName = decodeThaiCrystalPdf(rawName, isCrystalReportsDoc);

        let existing = employeeById.get(empId);
        if (!existing) {
          existing = {
            employeeId: empId,
            rawName,
            decodedName,
            normalizedName: normalizeThaiName(decodedName),
            pageNumber: pageNum,
            punches: [],
          };
          employeeById.set(empId, existing);
          employees.push(existing);
        }
        currentEmployee = existing;
        continue;
      }

      // Case 2: Date & Punch Time row (belongs to currentEmployee, including across page breaks!)
      const dateToken = tokens.find((t) => DATE_REGEX.test(t.str));
      if (dateToken && currentEmployee) {
        if (!seenFirstEmployeeOnPage && pageNum > 1) {
          crossPageFixedCount++;
        }

        const timeTokens = tokens.filter((t) => TIME_REGEX.test(t.str));
        let firstTime: string | null = null;
        let lastTime: string | null = null;

        if (timeTokens.length >= 2) {
          firstTime = timeTokens[0].str;
          lastTime = timeTokens[timeTokens.length - 1].str;
        } else if (timeTokens.length === 1) {
          if (timeTokens[0].x > 370) {
            lastTime = timeTokens[0].str;
          } else {
            firstTime = timeTokens[0].str;
          }
        }

        const punch: PdfPunchRecord = {
          date: dateToken.str,
          firstTime,
          lastTime,
          pageNumber: pageNum,
        };

        currentEmployee.punches.push(punch);
        dateSet.add(dateToken.str);
      }
    }
  }

  const dateSortKey = (d: string): string => {
    const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(d.trim());
    if (!m) return d;
    const rawYear = Number(m[3]);
    const gYear = rawYear > 2400 ? rawYear - 543 : rawYear;
    return `${gYear}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  };
  const availableDates = Array.from(dateSet).sort((a, b) =>
    dateSortKey(a).localeCompare(dateSortKey(b))
  );

  return {
    reportTitle,
    dateRange: dateRange || availableDates[0] || '',
    pageCount,
    employees,
    availableDates,
    crossPageFixedCount,
  };
}
