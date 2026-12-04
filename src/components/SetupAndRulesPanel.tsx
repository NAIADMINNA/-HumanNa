import { useState, type ReactNode } from 'react';
import {
  Clock,
  FileSpreadsheet,
  FileText,
  Loader2,
  RotateCcw,
  Upload,
} from 'lucide-react';
import type { AttendanceRules, AttendanceSummary } from '../types/attendance';

interface SetupAndRulesPanelProps {
  rules: AttendanceRules;
  onUpdateRules: (next: AttendanceRules) => void;
  onUploadExcel: (file: File) => void;
  onUploadPdf: (file: File) => void;
  onReloadSample: () => void;
  excelFileName: string;
  pdfFileName: string;
  summary?: AttendanceSummary | null;
  isLoading: boolean;
  driveSection?: ReactNode;
}

export function SetupAndRulesPanel({
  rules,
  onUpdateRules,
  onUploadExcel,
  onUploadPdf,
  onReloadSample,
  excelFileName,
  pdfFileName,
  summary,
  isLoading,
  driveSection,
}: SetupAndRulesPanelProps) {
  const [draggingTarget, setDraggingTarget] = useState<'excel' | 'pdf' | null>(null);

  return (
    <div className="space-y-6">
      {driveSection}

      {/* File Upload Section with Real Drag-and-Drop */}
      <section className="clay-card p-6">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 pb-4 border-b border-sky-100">
          <div>
            <h2 className="font-display text-sm font-semibold text-[#143254]">
              นำเข้าไฟล์ชุดใหม่สำหรับตรวจสอบประจำวัน
            </h2>
            <p className="text-xs text-[#486B94] mt-0.5">
              ลากวางไฟล์ลงในกรอบด้านล่างหรือคลิกเลือกไฟล์ ประมวลผลทั้งหมดภายในเบราว์เซอร์ทันที
            </p>
          </div>
          <button
            type="button"
            onClick={onReloadSample}
            disabled={isLoading}
            className="clay-btn-soft inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium disabled:opacity-60 whitespace-nowrap shrink-0"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            <span>โหลดไฟล์ตัวอย่างที่แนบมาอีกครั้ง</span>
          </button>
        </div>

        <div className="mt-5 grid grid-cols-1 md:grid-cols-2 gap-5">
          {/* Excel / CSV Dropzone */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDraggingTarget('excel');
            }}
            onDragLeave={() => setDraggingTarget(null)}
            onDrop={(e) => {
              e.preventDefault();
              setDraggingTarget(null);
              const f = e.dataTransfer.files?.[0];
              if (f) onUploadExcel(f);
            }}
            className={`clay-ice-panel border-2 border-dashed p-5 flex flex-col justify-between gap-4 transition-all ${
              draggingTarget === 'excel'
                ? '!border-emerald-400 bg-emerald-50/60'
                : '!border-sky-200/90 hover:!border-sky-400'
            }`}
          >
            <div className="flex items-start gap-3.5">
              <div className="w-10 h-10 rounded-2xl bg-gradient-to-br from-emerald-100 to-emerald-50 border border-white shadow-[3px_5px_12px_rgba(16,185,129,0.18),inset_2px_2px_6px_rgba(255,255,255,0.95)] flex items-center justify-center shrink-0">
                <FileSpreadsheet className="w-5 h-5 text-emerald-700" />
              </div>
              <div className="min-w-0">
                <div className="font-display text-sm font-semibold text-[#143254]">
                  1. ไฟล์รายชื่ออ้างอิง (Excel / CSV)
                </div>
                <p className="text-xs text-[#486B94] mt-1 leading-relaxed">
                  รองรับไฟล์ <span className="font-mono">.xlsx</span>,{' '}
                  <span className="font-mono">.xls</span>,{' '}
                  <span className="font-mono">.csv</span> ที่มีคอลัมน์ เลขตำแหน่ง, ชื่อ-สกุล, ตำแหน่ง, ประเภท
                </p>
                <div className="mt-2.5 text-xs text-[#274B74] truncate">
                  ไฟล์ปัจจุบัน: <strong className="font-medium text-[#143254]">{excelFileName}</strong>
                </div>
              </div>
            </div>
            <div>
              <label
                className={`clay-btn-white inline-flex items-center gap-2 px-4 py-2 text-xs font-medium cursor-pointer select-none ${
                  isLoading ? 'opacity-60 pointer-events-none' : ''
                }`}
              >
                <input
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  disabled={isLoading}
                  className="sr-only"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) onUploadExcel(f);
                    e.target.value = '';
                  }}
                />
                {isLoading ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Upload className="w-3.5 h-3.5" />
                )}
                <span>{isLoading ? 'กำลังประมวลผลไฟล์...' : 'เลือกไฟล์ Excel / CSV'}</span>
              </label>
            </div>
          </div>

          {/* PDF Dropzone */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDraggingTarget('pdf');
            }}
            onDragLeave={() => setDraggingTarget(null)}
            onDrop={(e) => {
              e.preventDefault();
              setDraggingTarget(null);
              const f = e.dataTransfer.files?.[0];
              if (f) onUploadPdf(f);
            }}
            className={`clay-ice-panel border-2 border-dashed p-5 flex flex-col justify-between gap-4 transition-all ${
              draggingTarget === 'pdf'
                ? '!border-sky-400 bg-sky-100/60'
                : '!border-sky-200/90 hover:!border-sky-400'
            }`}
          >
            <div className="flex items-start gap-3.5">
              <div className="w-10 h-10 rounded-2xl bg-gradient-to-br from-rose-100 to-rose-50 border border-white shadow-[3px_5px_12px_rgba(244,63,94,0.16),inset_2px_2px_6px_rgba(255,255,255,0.95)] flex items-center justify-center shrink-0">
                <FileText className="w-5 h-5 text-rose-600" />
              </div>
              <div className="min-w-0">
                <div className="font-display text-sm font-semibold text-[#143254]">
                  2. ไฟล์รายงานเวลาสแกน (PDF)
                </div>
                <p className="text-xs text-[#486B94] mt-1 leading-relaxed">
                  รองรับไฟล์รายงานข้อมูลดิบจากเครื่องสแกนนิ้ว/ใบหน้า พร้อมระบบแก้ฟอนต์ภาษาไทยและต่อแถวข้ามหน้าอัตโนมัติ
                </p>
                <div className="mt-2.5 text-xs text-[#274B74] truncate">
                  ไฟล์ปัจจุบัน: <strong className="font-medium text-[#143254]">{pdfFileName}</strong>
                </div>
              </div>
            </div>
            <div>
              <label
                className={`clay-btn-white inline-flex items-center gap-2 px-4 py-2 text-xs font-medium cursor-pointer select-none ${
                  isLoading ? 'opacity-60 pointer-events-none' : ''
                }`}
              >
                <input
                  type="file"
                  accept=".pdf,application/pdf"
                  disabled={isLoading}
                  className="sr-only"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) onUploadPdf(f);
                    e.target.value = '';
                  }}
                />
                {isLoading ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Upload className="w-3.5 h-3.5" />
                )}
                <span>{isLoading ? 'กำลังอ่านไฟล์ PDF...' : 'เลือกไฟล์ PDF รายงานเวลา'}</span>
              </label>
            </div>
          </div>
        </div>
      </section>

      {/* Time Rule Configuration */}
      <section className="clay-card p-6">
        <div className="pb-4 border-b border-sky-100 flex flex-col md:flex-row md:items-center md:justify-between gap-3">
          <div>
            <h2 className="font-display text-sm font-semibold text-[#143254] flex items-center gap-2">
              <Clock className="w-4 h-4 text-[#2279F0]" />
              <span>โหมดตรวจสอบและเกณฑ์เวลาเข้างาน</span>
            </h2>
            <p className="text-xs text-[#486B94] mt-0.5">
              เลือกตรวจเฉพาะเวลาเข้างานช่วงเช้า หรือตรวจครบทั้งเวลาเข้าและเลิกงาน ตารางตรวจสอบจะคำนวณใหม่ทันที
            </p>
          </div>

          {/* Audit Mode Segmented Control */}
          <div className="clay-track inline-flex items-center gap-1 p-1 self-start md:self-auto">
            <button
              type="button"
              onClick={() => onUpdateRules({ ...rules, auditMode: 'morning' })}
              className={`px-3.5 py-1.5 text-xs font-medium transition-all whitespace-nowrap ${
                rules.auditMode === 'morning'
                  ? 'clay-tab-active font-semibold'
                  : 'text-[#486B94] hover:text-[#143254]'
              }`}
            >
              ตรวจเวลาตอนเช้า
            </button>
            <button
              type="button"
              onClick={() => onUpdateRules({ ...rules, auditMode: 'full_day' })}
              className={`px-3.5 py-1.5 text-xs font-medium transition-all whitespace-nowrap ${
                rules.auditMode === 'full_day'
                  ? 'clay-tab-active font-semibold'
                  : 'text-[#486B94] hover:text-[#143254]'
              }`}
            >
              ตรวจครบวัน (เข้า-ออก)
            </button>
          </div>
        </div>

        <div className="mt-5 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
          <label className="block">
            <span className="text-xs font-medium text-[#274B74]">
              {rules.auditMode === 'morning'
                ? 'เวลาเข้างานตอนเช้า (ไม่เกิน)'
                : 'เวลาเข้างานปกติ'}
            </span>
            <input
              type="time"
              value={rules.workStart}
              disabled={rules.enableFlexGovernmentHours}
              onChange={(e) =>
                onUpdateRules({ ...rules, workStart: e.target.value })
              }
              className="clay-input mt-1.5 w-full px-3.5 py-2 text-sm font-mono tabular-nums disabled:opacity-50"
            />
          </label>

          <label className="block">
            <span className="text-xs font-medium text-[#274B74]">
              ผ่อนผันมาสาย (นาที)
            </span>
            <input
              type="number"
              min={0}
              max={60}
              value={rules.lateGraceMinutes}
              onChange={(e) =>
                onUpdateRules({
                  ...rules,
                  lateGraceMinutes: Math.max(0, Number(e.target.value) || 0),
                })
              }
              className="clay-input mt-1.5 w-full px-3.5 py-2 text-sm font-mono tabular-nums"
            />
          </label>

          {rules.auditMode === 'morning' ? (
            <label className="block">
              <span className="text-xs font-medium text-[#274B74]">
                เวลาตัดรอบช่วงเช้า
              </span>
              <input
                type="time"
                value={rules.morningCutoff}
                onChange={(e) =>
                  onUpdateRules({ ...rules, morningCutoff: e.target.value })
                }
                className="clay-input mt-1.5 w-full px-3.5 py-2 text-sm font-mono tabular-nums"
              />
              <span className="mt-1 block text-[11px] text-[#5B7FA8]">
                สแกนหลังเวลานี้จะระบุเป็น &ldquo;ไม่พบสแกนเช้า&rdquo;
              </span>
            </label>
          ) : (
            <label className="block">
              <span className="text-xs font-medium text-[#274B74]">
                เวลาเลิกงานปกติ
              </span>
              <input
                type="time"
                value={rules.workEnd}
                disabled={rules.enableFlexGovernmentHours}
                onChange={(e) =>
                  onUpdateRules({ ...rules, workEnd: e.target.value })
                }
                className="clay-input mt-1.5 w-full px-3.5 py-2 text-sm font-mono tabular-nums disabled:opacity-50"
              />
            </label>
          )}

          <label className="block">
            <span className="text-xs font-medium text-[#274B74]">
              ผ่อนผันกลับก่อนเวลา (นาที)
            </span>
            <input
              type="number"
              min={0}
              max={60}
              disabled={rules.auditMode === 'morning'}
              value={rules.earlyLeaveGraceMinutes}
              onChange={(e) =>
                onUpdateRules({
                  ...rules,
                  earlyLeaveGraceMinutes: Math.max(0, Number(e.target.value) || 0),
                })
              }
              className="clay-input mt-1.5 w-full px-3.5 py-2 text-sm font-mono tabular-nums disabled:opacity-50"
            />
            {rules.auditMode === 'morning' && (
              <span className="mt-1 block text-[11px] text-[#7E9EC2]">
                ใช้งานเฉพาะโหมดตรวจครบวัน
              </span>
            )}
          </label>
        </div>

        {/* Flexible Government Shift Toggle */}
        <div className="mt-5 pt-4 border-t border-sky-100 flex items-start justify-between gap-4">
          <div>
            <div className="text-xs font-semibold text-[#143254]">
              โหมดเหลื่อมเวลาราชการ (3 ช่วงเวลาตามมติ ก.พ.)
            </div>
            <p className="text-xs text-[#486B94] mt-0.5">
              {rules.auditMode === 'morning'
                ? 'ในโหมดตรวจตอนเช้า จะถือว่าเข้างานทันเวลาหากสแกนไม่เกิน 09:30 น. ตามช่วงเหลื่อมเวลาสุดท้าย'
                : 'เปิดใช้งานเพื่อประเมินอัตโนมัติตามช่วง 07:30–15:30, 08:30–16:30 หรือ 09:30–17:30 โดยเลือกช่วงที่ใกล้เคียงเวลาสแกนที่สุด'}
            </p>
          </div>
          <button
            type="button"
            role="switch"
            aria-checked={rules.enableFlexGovernmentHours}
            onClick={() =>
              onUpdateRules({
                ...rules,
                enableFlexGovernmentHours: !rules.enableFlexGovernmentHours,
              })
            }
            className={`relative inline-flex h-7 w-12 shrink-0 cursor-pointer rounded-full p-0.5 transition-all focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-sky-400 ${
              rules.enableFlexGovernmentHours
                ? 'bg-gradient-to-r from-[#4BA8FF] to-[#2279F0] shadow-[inset_2px_2px_6px_rgba(16,65,165,0.3)]'
                : 'clay-track'
            }`}
          >
            <span
              className={`pointer-events-none inline-block h-6 w-6 rounded-full bg-white shadow-[2px_3px_8px_rgba(37,114,218,0.28)] transition-transform ${
                rules.enableFlexGovernmentHours ? 'translate-x-5' : 'translate-x-0'
              }`}
            />
          </button>
        </div>
      </section>

      {/* Summary Breakdown by Employment Type */}
      {summary && summary.byEmploymentType.length > 0 && (
      <section className="clay-card overflow-hidden">
        <div className="px-6 py-4 border-b border-sky-100">
          <h2 className="font-display text-sm font-semibold text-[#143254]">
            สรุปสถิติแยกตามประเภทบุคลากร
          </h2>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="clay-table-head border-b border-sky-100 text-[11px] text-[#3B5F88] font-semibold">
                <th className="py-3 px-6">ประเภทบุคลากร</th>
                <th className="py-3 px-3 text-right">ทั้งหมด</th>
                <th className="py-3 px-3 text-right">
                  {rules.auditMode === 'morning' ? 'เข้างานเช้าแล้ว' : 'มาปฏิบัติงาน'}
                </th>
                <th className="py-3 px-3 text-right">มาสาย</th>
                <th className="py-3 px-3 text-right">
                  {rules.auditMode === 'morning' ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ'}
                </th>
                <th className="py-3 px-3 text-right">
                  {rules.auditMode === 'morning' ? 'ไม่พบเวลาสแกนเช้า' : 'ไม่พบเวลาสแกน'}
                </th>
                <th className="py-3 px-6 text-right">ไม่พบใน PDF</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-sky-100/70">
              {summary.byEmploymentType.map((row) => (
                <tr key={row.type} className="hover:bg-sky-50/50 transition-colors">
                  <td className="py-3 px-6 font-medium text-[#143254]">{row.type}</td>
                  <td className="py-3 px-3 text-right font-mono tabular-nums text-[#274B74] font-medium">
                    {row.total}
                  </td>
                  <td className="py-3 px-3 text-right font-mono tabular-nums text-emerald-700 font-semibold">
                    {row.present}
                  </td>
                  <td className="py-3 px-3 text-right font-mono tabular-nums text-amber-700">
                    {row.late}
                  </td>
                  <td className="py-3 px-3 text-right font-mono tabular-nums text-orange-700">
                    {row.incomplete}
                  </td>
                  <td className="py-3 px-3 text-right font-mono tabular-nums text-rose-700">
                    {row.noScan}
                  </td>
                  <td className="py-3 px-6 text-right font-mono tabular-nums text-[#5B7FA8]">
                    {row.notInPdf}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </section>
      )}
    </div>
  );
}
