import { useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  DatabaseBackup,
  Download,
  ShieldCheck,
  Upload,
  X,
} from 'lucide-react';
import {
  parseAndValidateSystemBackupJson,
  type BackupSummaryPreview,
  type SystemBackupPayload,
} from '../utils/systemBackup';

interface SystemBackupRestoreCardProps {
  employeeCount: number;
  retiredCount: number;
  savedDaysCount: number;
  holidayCount: number;
  morningStartPrimary: string;
  morningStartSecondary: string;
  isLocked: boolean;
  onRequestUnlock: () => void;
  onDownloadBackup: () => void;
  onRestoreBackup: (payload: SystemBackupPayload) => void;
}

export function SystemBackupRestoreCard({
  employeeCount,
  retiredCount,
  savedDaysCount,
  holidayCount,
  morningStartPrimary,
  morningStartSecondary,
  isLocked,
  onRequestUnlock,
  onDownloadBackup,
  onRestoreBackup,
}: SystemBackupRestoreCardProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [restoreError, setRestoreError] = useState<string | null>(null);
  const [pendingRestore, setPendingRestore] = useState<{
    fileName: string;
    payload: SystemBackupPayload;
    preview: BackupSummaryPreview;
  } | null>(null);

  const handleSelectRestoreFile = async (file: File) => {
    setRestoreError(null);
    try {
      const text = await file.text();
      const result = parseAndValidateSystemBackupJson(text);
      if (!result.ok) {
        setRestoreError(result.error);
        return;
      }
      setPendingRestore({
        fileName: file.name,
        payload: result.payload,
        preview: result.preview,
      });
    } catch {
      setRestoreError('ไม่สามารถอ่านไฟล์สำรองที่เลือกได้ กรุณาลองใหม่');
    }
  };

  return (
    <section className="clay-card p-6 space-y-4">
      <div className="pb-3.5 border-b border-sky-200/80 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <div>
          <h2 className="font-display text-sm font-semibold text-[#123866] flex items-center gap-2">
            <DatabaseBackup className="w-4 h-4 text-emerald-700" />
            <span>สำรองและกู้คืนข้อมูลทั้งระบบในคลิกเดียว (Backup / Restore)</span>
          </h2>
          <p className="text-xs text-[#486B94] mt-0.5">
            ส่งออกทะเบียนบุคลากร ประวัติรายวันทั้งหมด หมายเหตุการลา วันหยุดราชการ และเกณฑ์เวลา 2 รูปแบบเป็นไฟล์เดียว (.json) เพื่อเก็บสำรองหรือย้ายเครื่องได้ทันที
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={onDownloadBackup}
            className="clay-btn-emerald inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            <span>สำรองข้อมูลทั้งระบบ (.json)</span>
          </button>

          <button
            type="button"
            onClick={() => {
              if (isLocked) {
                onRequestUnlock();
                return;
              }
              fileInputRef.current?.click();
            }}
            className="clay-btn-yellow inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold whitespace-nowrap"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>กู้คืนจากไฟล์สำรอง</span>
          </button>

          <input
            ref={fileInputRef}
            type="file"
            accept=".json,application/json"
            className="sr-only"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) void handleSelectRestoreFile(f);
              e.target.value = '';
            }}
          />
        </div>
      </div>

      {/* Live Snapshot Summary of What Gets Backed Up */}
      <div className="grid grid-cols-2 sm:grid-cols-5 gap-3 text-xs">
        <div className="clay-subcard p-3">
          <div className="text-[11px] text-[#557DA8]">ทะเบียนบุคลากร</div>
          <div className="mt-1 font-display text-lg font-bold text-[#123866] tabular-nums">
            {employeeCount} <span className="text-xs font-normal">คน</span>
          </div>
        </div>
        <div className="clay-subcard p-3">
          <div className="text-[11px] text-[#557DA8]">ประวัติผู้พ้นสภาพ</div>
          <div className="mt-1 font-display text-lg font-bold text-[#123866] tabular-nums">
            {retiredCount} <span className="text-xs font-normal">คน</span>
          </div>
        </div>
        <div className="clay-subcard p-3">
          <div className="text-[11px] text-[#557DA8]">คลังประวัติรายวัน</div>
          <div className="mt-1 font-display text-lg font-bold text-emerald-700 tabular-nums">
            {savedDaysCount} <span className="text-xs font-normal">วัน</span>
          </div>
        </div>
        <div className="clay-subcard p-3">
          <div className="text-[11px] text-[#557DA8]">วันหยุดราชการ</div>
          <div className="mt-1 font-display text-lg font-bold text-purple-700 tabular-nums">
            {holidayCount} <span className="text-xs font-normal">วัน</span>
          </div>
        </div>
        <div className="clay-subcard p-3 col-span-2 sm:col-span-1">
          <div className="text-[11px] text-[#557DA8]">เกณฑ์เวลา 2 แบบ</div>
          <div className="mt-1 font-mono text-sm font-bold text-[#1D6FEB] tabular-nums">
            {morningStartPrimary} / {morningStartSecondary}
          </div>
        </div>
      </div>

      {restoreError && (
        <div className="rounded-xl bg-rose-50 border border-rose-200 px-4 py-2.5 text-xs text-rose-800 flex items-center justify-between gap-2">
          <span className="inline-flex items-center gap-1.5 font-medium">
            <AlertTriangle className="w-4 h-4 shrink-0 text-rose-600" />
            <span>{restoreError}</span>
          </span>
          <button
            type="button"
            onClick={() => setRestoreError(null)}
            className="text-rose-700 underline shrink-0"
          >
            ปิด
          </button>
        </div>
      )}

      {/* Restore Preview & Confirmation Modal */}
      {pendingRestore && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-[#123562]/40 backdrop-blur-[3px] p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="clay-card w-full max-w-lg p-6 space-y-4">
            <div className="flex items-start justify-between gap-3 pb-3 border-b border-sky-200/80">
              <div>
                <h3 className="font-display text-base font-semibold text-[#123866] flex items-center gap-2">
                  <DatabaseBackup className="w-4 h-4 text-emerald-700" />
                  <span>ยืนยันการกู้คืนข้อมูลทั้งระบบ</span>
                </h3>
                <p className="text-xs text-[#557DA8] mt-0.5 truncate">
                  ไฟล์: <strong className="text-[#123866]">{pendingRestore.fileName}</strong>
                </p>
              </div>
              <button
                type="button"
                onClick={() => setPendingRestore(null)}
                className="p-1 text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="rounded-2xl bg-[#F2F8FF] border-2 border-[#B9DAFC] p-4 space-y-2 text-xs text-[#123866]">
              <div className="flex items-center justify-between">
                <span className="text-[#557DA8]">เวลาที่สำรองข้อมูล</span>
                <span className="font-mono font-semibold">
                  {new Date(pendingRestore.preview.exportedAt).toLocaleString(
                    'th-TH'
                  )}
                </span>
              </div>
              <div className="flex items-center justify-between">
                <span className="text-[#557DA8]">ทะเบียนบุคลากร</span>
                <span className="font-mono font-semibold">
                  {pendingRestore.preview.employeeCount} คน (พ้นสภาพ{' '}
                  {pendingRestore.preview.retiredCount} คน)
                </span>
              </div>
              <div className="flex items-center justify-between">
                <span className="text-[#557DA8]">คลังประวัติรายวัน</span>
                <span className="font-mono font-semibold text-emerald-700">
                  {pendingRestore.preview.savedDaysCount} วันทำการ
                </span>
              </div>
              <div className="flex items-center justify-between">
                <span className="text-[#557DA8]">วันหยุดราชการ</span>
                <span className="font-mono font-semibold">
                  {pendingRestore.preview.holidayCount} วัน
                </span>
              </div>
              <div className="flex items-center justify-between">
                <span className="text-[#557DA8]">เกณฑ์เวลา 2 รูปแบบ</span>
                <span className="font-mono font-semibold">
                  {pendingRestore.preview.morningStartPrimary} น. /{' '}
                  {pendingRestore.preview.morningStartSecondary} น.
                </span>
              </div>
            </div>

            <div className="rounded-xl bg-[#FFFBE0] border border-[#F2BE36] px-3.5 py-2.5 text-[11px] text-amber-950 flex items-start gap-2">
              <ShieldCheck className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
              <span>
                การกู้คืนจะแทนที่ข้อมูลในเบราว์เซอร์ปัจจุบันด้วยชุดข้อมูลจากไฟล์สำรองนี้ โดยยังคงรหัส Admin PIN ปัจจุบันไว้ตามเดิมเพื่อความปลอดภัย
              </span>
            </div>

            <div className="pt-2 flex items-center justify-end gap-2 border-t border-sky-100">
              <button
                type="button"
                onClick={() => setPendingRestore(null)}
                className="clay-btn-white px-4 py-2 text-xs font-semibold"
              >
                ยกเลิก
              </button>
              <button
                type="button"
                onClick={() => {
                  onRestoreBackup(pendingRestore.payload);
                  setPendingRestore(null);
                }}
                className="clay-btn-emerald inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold"
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                <span>ยืนยันกู้คืนข้อมูลทั้งระบบ</span>
              </button>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}
