import { useMemo, useState } from 'react';
import {
  CheckCircle2,
  Download,
  Loader2,
  ScanText,
  Search,
} from 'lucide-react';
import type { ExcelEmployee, PdfParseResult } from '../types/attendance';
import { exportPdfExtractedToExcel } from '../utils/exporter';

interface PdfNamesPanelProps {
  pdfResult: PdfParseResult;
  excelEmployees: ExcelEmployee[];
  selectedDate: string;
  extractionMode: 'decoder' | 'gemini';
  isRunningAiOcr: boolean;
  onRunAiOcr: () => void;
}

export function PdfNamesPanel({
  pdfResult,
  excelEmployees,
  selectedDate,
  extractionMode,
  isRunningAiOcr,
  onRunAiOcr,
}: PdfNamesPanelProps) {
  const [searchQuery, setSearchQuery] = useState('');
  const [pageFilter, setPageFilter] = useState<number | 'all'>('all');
  const [showRawColumn, setShowRawColumn] = useState(false);

  const excelById = useMemo(() => {
    const m = new Map<string, ExcelEmployee>();
    for (const e of excelEmployees) {
      if (e.positionId) m.set(e.positionId, e);
    }
    return m;
  }, [excelEmployees]);

  const excelByNormName = useMemo(() => {
    const m = new Map<string, ExcelEmployee>();
    for (const e of excelEmployees) {
      if (e.normalizedName) m.set(e.normalizedName, e);
    }
    return m;
  }, [excelEmployees]);

  const filtered = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return pdfResult.employees.filter((emp) => {
      if (pageFilter !== 'all' && emp.pageNumber !== pageFilter) return false;
      if (q) {
        const hay = `${emp.employeeId} ${emp.decodedName} ${emp.rawName}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [pdfResult.employees, pageFilter, searchQuery]);

  const pages = useMemo(() => {
    return Array.from({ length: pdfResult.pageCount }, (_, i) => i + 1);
  }, [pdfResult.pageCount]);

  return (
    <div className="space-y-6">
      {/* Top Info & Action Bar */}
      <section className="clay-card p-5 lg:p-6 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div className="space-y-1">
          <div className="flex items-center gap-2 font-display text-sm font-semibold text-[#143254]">
            <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
            <span>
              อ่านรายชื่อจากไฟล์ PDF ครบทั้งหมด{' '}
              <span className="font-mono tabular-nums text-[#1E6EE8]">
                {pdfResult.employees.length}
              </span>{' '}
              คน ({pdfResult.pageCount} หน้า)
            </span>
          </div>
          <p className="text-xs text-[#486B94] leading-relaxed max-w-3xl">
            วิธีอ่านปัจจุบัน:{' '}
            <strong className="text-[#143254]">
              {extractionMode === 'gemini'
                ? 'อ่านจากภาพหน้ากระดาษด้วย Gemini Vision AI'
                : 'ถอดรหัสฟอนต์ภาษาไทยอัตโนมัติ (Crystal Reports Decoder)'}
            </strong>{' '}
            — หากไฟล์ PDF ในอนาคตเป็นไฟล์สแกนภาพ หรือฟอนต์เพี้ยนรูปแบบใหม่ สามารถกดปุ่มด้านขวาเพื่อใช้ AI อ่านชื่อ-สกุลจากภาพเอกสารโดยตรงได้
          </p>
        </div>

        <div className="flex items-center gap-2.5 shrink-0 flex-wrap">
          <button
            type="button"
            disabled={isRunningAiOcr}
            onClick={onRunAiOcr}
            className="clay-btn-primary inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium disabled:opacity-60 whitespace-nowrap shrink-0"
          >
            {isRunningAiOcr ? (
              <>
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
                <span>กำลังอ่าน PDF ด้วย AI...</span>
              </>
            ) : (
              <>
                <ScanText className="w-3.5 h-3.5" />
                <span>อ่านชื่อด้วย AI (Gemini Vision)</span>
              </>
            )}
          </button>

          <button
            type="button"
            onClick={() =>
              exportPdfExtractedToExcel(
                pdfResult.employees,
                pdfResult.dateRange || selectedDate
              )
            }
            className="clay-btn-soft inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium whitespace-nowrap shrink-0"
          >
            <Download className="w-3.5 h-3.5" />
            <span>ส่งออกรายชื่อ PDF (.xlsx)</span>
          </button>
        </div>
      </section>

      {/* PDF Extracted Table */}
      <section className="clay-card overflow-hidden">
        <div className="p-4 lg:p-5 border-b border-sky-100 flex flex-col md:flex-row md:items-center md:justify-between gap-3">
          <div className="flex flex-col sm:flex-row sm:items-center gap-2.5 flex-1">
            <div className="relative sm:w-72">
              <Search className="w-4 h-4 text-sky-500/80 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="ค้นหารหัสพนักงาน หรือ ชื่อ-นามสกุลใน PDF..."
                className="clay-input w-full pl-9 pr-3 py-2 text-xs placeholder:text-[#6B8EB5]"
              />
            </div>

            <select
              aria-label="กรองตามหน้า PDF"
              value={pageFilter}
              onChange={(e) =>
                setPageFilter(e.target.value === 'all' ? 'all' : Number(e.target.value))
              }
              className="clay-input px-3 py-2 text-xs"
            >
              <option value="all">ทุกหน้า (1–{pdfResult.pageCount})</option>
              {pages.map((p) => (
                <option key={p} value={p}>
                  หน้า {p}
                </option>
              ))}
            </select>
          </div>

          <label className="inline-flex items-center gap-2 text-xs text-[#486B94] cursor-pointer select-none whitespace-nowrap">
            <input
              type="checkbox"
              checked={showRawColumn}
              onChange={(e) => setShowRawColumn(e.target.checked)}
              className="rounded border-sky-300 text-[#2279F0] focus:ring-sky-400"
            />
            <span>แสดงข้อความดิบก่อนถอดรหัสฟอนต์</span>
          </label>
        </div>

        <div className="clay-table-head px-5 py-2.5 border-b border-sky-100 text-xs text-[#486B94]">
          แสดงผล{' '}
          <strong className="font-mono text-[#143254] tabular-nums">
            {filtered.length}
          </strong>{' '}
          จากทั้งหมด{' '}
          <strong className="font-mono text-[#143254] tabular-nums">
            {pdfResult.employees.length}
          </strong>{' '}
          รายชื่อในไฟล์ PDF
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="clay-table-head border-b border-sky-100 text-[11px] font-semibold text-[#3B5F88]">
                <th className="py-2.5 pl-4 pr-2 w-12 text-right font-mono">#</th>
                <th className="py-2.5 px-3 w-28">รหัสพนักงาน</th>
                <th className="py-2.5 px-3 min-w-[210px]">
                  ชื่อ-นามสกุล (อ่านจาก PDF)
                </th>
                {showRawColumn && (
                  <th className="py-2.5 px-3 min-w-[180px] text-[#5B7FA8]">
                    ข้อความดิบในไฟล์ PDF
                  </th>
                )}
                <th className="py-2.5 px-3 min-w-[200px]">เทียบกับรายชื่อใน Excel</th>
                <th className="py-2.5 px-3 w-24 text-right">เวลาแรก</th>
                <th className="py-2.5 px-3 w-24 text-right">เวลาสุดท้าย</th>
                <th className="py-2.5 pl-3 pr-4 w-16 text-right">หน้า</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-sky-100/70 text-sm">
              {filtered.length === 0 ? (
                <tr>
                  <td
                    colSpan={showRawColumn ? 8 : 7}
                    className="py-10 text-center text-xs text-[#5B7FA8]"
                  >
                    ไม่พบรายชื่อที่ตรงกับคำค้นหา
                  </td>
                </tr>
              ) : (
                filtered.map((emp, idx) => {
                  const punch =
                    emp.punches.find((p) => p.date === selectedDate) ??
                    emp.punches[0] ??
                    null;
                  const matchedById = excelById.get(emp.employeeId);
                  const matchedByName = !matchedById
                    ? excelByNormName.get(emp.normalizedName)
                    : undefined;
                  const excelRef = matchedById ?? matchedByName;

                  return (
                    <tr key={emp.employeeId} className="hover:bg-sky-50/50 transition-colors">
                      <td className="py-2.5 pl-4 pr-2 text-right font-mono text-xs text-[#6B8EB5] tabular-nums">
                        {idx + 1}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-xs font-medium text-[#143254] tabular-nums">
                        {emp.employeeId}
                      </td>
                      <td className="py-2.5 px-3 font-medium text-[#143254]">
                        {emp.decodedName}
                      </td>
                      {showRawColumn && (
                        <td className="py-2.5 px-3 font-mono text-[11px] text-[#5B7FA8]">
                          {emp.rawName}
                        </td>
                      )}
                      <td className="py-2.5 px-3 text-xs">
                        {matchedById ? (
                          <span className="text-[#274B74]">
                            {matchedById.fullName}
                            {matchedById.normalizedName !== emp.normalizedName && (
                              <span className="text-amber-700 ml-1.5">
                                (สะกดต่างกัน)
                              </span>
                            )}
                          </span>
                        ) : matchedByName ? (
                          <span className="text-amber-700">
                            {matchedByName.fullName}
                            <span className="ml-1.5 font-mono">
                              ({matchedByName.positionId
                                ? `รหัส Excel: ${matchedByName.positionId}`
                                : 'ไม่มีรหัสใน Excel'}
                              )
                            </span>
                          </span>
                        ) : (
                          <span className="text-rose-700">
                            ไม่มีรายชื่อนี้ใน Excel
                          </span>
                        )}
                        {excelRef && (
                          <div className="text-[11px] text-[#5B7FA8]">
                            {excelRef.positionTitle} · {excelRef.employmentType}
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono text-xs tabular-nums text-[#143254]">
                        {punch?.firstTime ?? (
                          <span className="text-sky-300">—</span>
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono text-xs tabular-nums text-[#143254]">
                        {punch?.lastTime ?? (
                          <span className="text-sky-300">—</span>
                        )}
                      </td>
                      <td className="py-2.5 pl-3 pr-4 text-right font-mono text-xs text-[#5B7FA8] tabular-nums">
                        {emp.pageNumber}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  );
}
