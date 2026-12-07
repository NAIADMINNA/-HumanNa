import { useState, type ReactNode } from 'react';
import {
  AlertTriangle,
  CalendarHeart,
  CheckCircle2,
  Clock,
  FileSpreadsheet,
  FileText,
  KeyRound,
  Loader2,
  Lock,
  Plus,
  RotateCcw,
  ShieldCheck,
  Sparkles,
  Trash2,
  Unlock,
  Upload,
} from 'lucide-react';
import type {
  AttendanceRules,
  AttendanceSummary,
  MorningRuleSlot,
} from '../types/attendance';
import { normalizeAttendanceRules } from '../utils/matcher';
import {
  buildStandardThaiHolidaysForYear,
  formatDateKeyToThai,
  type LateAlertConfig,
  type PublicHoliday,
} from '../utils/adminSettings';

interface SetupAndRulesPanelProps {
  rules: AttendanceRules;
  onUpdateRules: (next: AttendanceRules) => void;
  holidays: PublicHoliday[];
  onUpdateHolidays: (next: PublicHoliday[]) => void;
  lateAlertConfig: LateAlertConfig;
  onUpdateLateAlertConfig: (next: LateAlertConfig) => void;
  adminPinEnabled: boolean;
  isAdminUnlocked: boolean;
  onRequestUnlock: () => void;
  onLockAdmin: () => void;
  onSetAdminPin: (pin: string) => Promise<void>;
  onDisableAdminPin: () => void;
  onUploadExcel: (file: File) => void;
  onUploadPdf: (file: File) => void;
  onReloadSample: () => void;
  excelFileName: string;
  pdfFileName: string;
  summary?: AttendanceSummary | null;
  isLoading: boolean;
  driveSection?: ReactNode;
  rosterSection?: ReactNode;
  backupSection?: ReactNode;
}

export function SetupAndRulesPanel({
  rules,
  onUpdateRules,
  holidays,
  onUpdateHolidays,
  lateAlertConfig,
  onUpdateLateAlertConfig,
  adminPinEnabled,
  isAdminUnlocked,
  onRequestUnlock,
  onLockAdmin,
  onSetAdminPin,
  onDisableAdminPin,
  onUploadExcel,
  onUploadPdf,
  onReloadSample,
  excelFileName,
  pdfFileName,
  summary,
  isLoading,
  driveSection,
  rosterSection,
  backupSection,
}: SetupAndRulesPanelProps) {
  const [draggingTarget, setDraggingTarget] = useState<'excel' | 'pdf' | null>(null);
  const [newHolidayDate, setNewHolidayDate] = useState('');
  const [newHolidayLabel, setNewHolidayLabel] = useState('');
  const [newPin, setNewPin] = useState('');
  const [confirmPin, setConfirmPin] = useState('');
  const [pinFormError, setPinFormError] = useState<string | null>(null);
  const [pinSavedNotice, setPinSavedNotice] = useState<string | null>(null);

  const isLocked = adminPinEnabled && !isAdminUnlocked;

  const applyRuleChange = (patch: Partial<AttendanceRules>) => {
    if (isLocked) {
      onRequestUnlock();
      return;
    }
    onUpdateRules(normalizeAttendanceRules({ ...rules, ...patch }));
  };

  const selectMorningSlot = (slot: MorningRuleSlot) => {
    // Switching display slot is allowed anytime; editing start times is PIN-protected
    onUpdateRules(normalizeAttendanceRules({ ...rules, activeMorningSlot: slot }));
  };

  const handleAddHoliday = () => {
    if (isLocked) {
      onRequestUnlock();
      return;
    }
    if (!newHolidayDate || !newHolidayLabel.trim()) return;
    const filtered = holidays.filter((h) => h.dateKey !== newHolidayDate);
    onUpdateHolidays([
      ...filtered,
      { dateKey: newHolidayDate, label: newHolidayLabel.trim() },
    ]);
    setNewHolidayDate('');
    setNewHolidayLabel('');
  };

  const handleLoadThaiYearHolidays = (gregorianYear: number) => {
    if (isLocked) {
      onRequestUnlock();
      return;
    }
    const presets = buildStandardThaiHolidaysForYear(gregorianYear);
    const merged = new Map<string, PublicHoliday>();
    for (const h of holidays) merged.set(h.dateKey, h);
    for (const h of presets) {
      if (!merged.has(h.dateKey)) merged.set(h.dateKey, h);
    }
    onUpdateHolidays(Array.from(merged.values()));
  };

  const handleSaveNewPin = async () => {
    const clean = newPin.trim();
    if (clean.length < 4 || clean.length > 12 || !/^\d+$/.test(clean)) {
      setPinFormError('กรุณากำหนดรหัส PIN เป็นตัวเลข 4–12 หลัก');
      return;
    }
    if (clean !== confirmPin.trim()) {
      setPinFormError('รหัส PIN ทั้ง 2 ช่องไม่ตรงกัน');
      return;
    }
    setPinFormError(null);
    await onSetAdminPin(clean);
    setNewPin('');
    setConfirmPin('');
    setPinSavedNotice('บันทึกรหัส PIN แอดมินและเปิดใช้งานระบบล็อกเรียบร้อยแล้ว');
    window.setTimeout(() => setPinSavedNotice(null), 3500);
  };

  return (
    <div className="space-y-6">
      {driveSection}

      {rosterSection}

      {backupSection}

      {/* File Upload Section with Real Drag-and-Drop */}
      <section className="clay-card p-6">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 pb-4 border-b border-sky-200/80">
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
                ? '!border-emerald-500 bg-emerald-50/70'
                : '!border-sky-400/90 hover:!border-sky-600'
            }`}
          >
            <div className="flex items-start gap-3.5">
              <div className="w-10 h-10 rounded-2xl bg-gradient-to-br from-emerald-100 to-emerald-50 border-2 border-emerald-300 shadow-[3px_5px_12px_rgba(16,185,129,0.18),inset_2px_2px_6px_rgba(255,255,255,0.95)] flex items-center justify-center shrink-0">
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
                ? '!border-sky-600 bg-sky-100/70'
                : '!border-sky-400/90 hover:!border-sky-600'
            }`}
          >
            <div className="flex items-start gap-3.5">
              <div className="w-10 h-10 rounded-2xl bg-gradient-to-br from-rose-100 to-rose-50 border-2 border-rose-300 shadow-[3px_5px_12px_rgba(244,63,94,0.16),inset_2px_2px_6px_rgba(255,255,255,0.95)] flex items-center justify-center shrink-0">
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

      {/* Admin Dual Morning Time Rule Configuration */}
      <section className="clay-card p-6">
        <div className="pb-4 border-b border-sky-200/80 flex flex-col md:flex-row md:items-center md:justify-between gap-3">
          <div>
            <h2 className="font-display text-sm font-semibold text-[#143254] flex items-center gap-2">
              <ShieldCheck className="w-4 h-4 text-[#2279F0]" />
              <span>ตั้งค่าเวลาเข้างานตอนเช้า 2 รูปแบบ (สำหรับแอดมิน)</span>
              {adminPinEnabled && (
                <span
                  className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-lg text-[10px] font-semibold border ${
                    isLocked
                      ? 'bg-amber-100 text-amber-900 border-amber-400'
                      : 'bg-emerald-100 text-emerald-800 border-emerald-400'
                  }`}
                >
                  {isLocked ? (
                    <>
                      <Lock className="w-3 h-3" /> ล็อกอยู่
                    </>
                  ) : (
                    <>
                      <Unlock className="w-3 h-3" /> ปลดล็อกแล้ว
                    </>
                  )}
                </span>
              )}
            </h2>
            <p className="text-xs text-[#486B94] mt-0.5">
              แอดมินสามารถกำหนดเวลาเข้างานตอนเช้าได้ทั้ง 2 รูปแบบ (ค่าเริ่มต้น 08:30 น. และ 08:40 น.) — รายงานทั้งหมด (หน้าจอ, LINE, Excel/CSV, Google Sheets) จะแสดงและออกรายงานครบทั้ง 2 รูปแบบอัตโนมัติ
            </p>
          </div>

          {/* Audit Mode Segmented Control */}
          <div className="clay-track inline-flex items-center gap-1 p-1 self-start md:self-auto">
            <button
              type="button"
              onClick={() => applyRuleChange({ auditMode: 'morning' })}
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
              onClick={() => applyRuleChange({ auditMode: 'full_day' })}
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

        {/* Admin PIN Lock Notice inside Time Rules Card */}
        {isLocked && (
          <div className="mt-4 clay-amber-panel px-4 py-3 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="flex items-center gap-2 text-amber-950 font-medium">
              <Lock className="w-4 h-4 text-amber-800 shrink-0" />
              <span>
                การแก้ไขเกณฑ์เวลา วันหยุดราชการ และเกณฑ์เตือนถูกล็อกโดย Admin PIN เพื่อป้องกันการเผลอเปลี่ยนค่า
              </span>
            </div>
            <button
              type="button"
              onClick={onRequestUnlock}
              className="clay-btn-yellow inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold whitespace-nowrap"
            >
              <Unlock className="w-3.5 h-3.5" />
              <span>กรอก PIN เพื่อปลดล็อกแก้ไข</span>
            </button>
          </div>
        )}

        {/* Two Admin-Configurable Morning Start-Time Cards */}
        <div className="mt-5 grid grid-cols-1 lg:grid-cols-2 gap-4">
          {/* Format 1 Card (Default 08:30) */}
          <div
            className={`p-5 space-y-4 ${
              rules.activeMorningSlot === 'primary'
                ? 'clay-mint-card-active'
                : 'clay-mint-card'
            }`}
          >
            <div className="flex items-start justify-between gap-3">
              <div>
                <div className="flex items-center gap-2">
                  <Clock className="w-4 h-4 text-emerald-700 shrink-0" />
                  <span className="font-display text-sm font-semibold text-emerald-950">
                    รูปแบบที่ 1 (เกณฑ์เวลาเข้างานแบบที่ 1)
                  </span>
                </div>
                <p className="text-[11px] text-emerald-900/80 mt-0.5">
                  ค่าเริ่มต้น 08:30 น. · แอดมินปรับเวลาและชื่อรูปแบบได้อิสระ
                </p>
              </div>
              <button
                type="button"
                onClick={() => selectMorningSlot('primary')}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold whitespace-nowrap shrink-0 ${
                  rules.activeMorningSlot === 'primary'
                    ? 'clay-btn-emerald'
                    : 'clay-btn-white text-emerald-800'
                }`}
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                <span>
                  {rules.activeMorningSlot === 'primary'
                    ? 'กำลังแสดงผลหลัก'
                    : 'ใช้แสดงผลหลัก'}
                </span>
              </button>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <label className="block">
                <span className="text-xs font-semibold text-emerald-950">
                  เวลาเข้างาน (รูปแบบที่ 1)
                </span>
                <input
                  type="time"
                  value={rules.morningStartPrimary}
                  disabled={rules.enableFlexGovernmentHours}
                  onChange={(e) =>
                    applyRuleChange({ morningStartPrimary: e.target.value })
                  }
                  className="clay-input mt-1.5 w-full px-3.5 py-2 text-sm font-mono font-semibold tabular-nums disabled:opacity-50"
                />
              </label>

              <label className="block">
                <span className="text-xs font-semibold text-emerald-950">
                  ชื่อรูปแบบในรายงาน
                </span>
                <input
                  type="text"
                  value={rules.morningStartPrimaryLabel}
                  onChange={(e) =>
                    applyRuleChange({ morningStartPrimaryLabel: e.target.value })
                  }
                  placeholder="แบบที่ 1 (เวลาปกติ 08:30 น.)"
                  className="clay-input mt-1.5 w-full px-3 py-2 text-xs"
                />
              </label>
            </div>

            <div className="flex items-center justify-between gap-2 pt-1 text-[11px] text-emerald-900/80">
              <span>
                เกณฑ์ปัจจุบัน:{' '}
                <strong className="font-mono text-emerald-950 tabular-nums">
                  ไม่เกิน {rules.morningStartPrimary} น.
                </strong>
              </span>
              {rules.morningStartPrimary !== '08:30' && (
                <button
                  type="button"
                  onClick={() =>
                    applyRuleChange({
                      morningStartPrimary: '08:30',
                      morningStartPrimaryLabel: 'แบบที่ 1 (เวลาปกติ 08:30 น.)',
                    })
                  }
                  className="text-emerald-800 hover:underline font-semibold"
                >
                  คืนค่า 08:30 น.
                </button>
              )}
            </div>
          </div>

          {/* Format 2 Card (Default 08:40) */}
          <div
            className={`p-5 space-y-4 ${
              rules.activeMorningSlot === 'secondary'
                ? 'clay-yellow-card-active'
                : 'clay-yellow-card'
            }`}
          >
            <div className="flex items-start justify-between gap-3">
              <div>
                <div className="flex items-center gap-2">
                  <Clock className="w-4 h-4 text-amber-800 shrink-0" />
                  <span className="font-display text-sm font-semibold text-amber-950">
                    รูปแบบที่ 2 (เกณฑ์เวลาเข้างานแบบที่ 2)
                  </span>
                </div>
                <p className="text-[11px] text-amber-900/80 mt-0.5">
                  ค่าเริ่มต้น 08:40 น. · แอดมินปรับเวลาและชื่อรูปแบบได้อิสระ
                </p>
              </div>
              <button
                type="button"
                onClick={() => selectMorningSlot('secondary')}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold whitespace-nowrap shrink-0 ${
                  rules.activeMorningSlot === 'secondary'
                    ? 'clay-btn-yellow'
                    : 'clay-btn-white text-amber-900'
                }`}
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                <span>
                  {rules.activeMorningSlot === 'secondary'
                    ? 'กำลังแสดงผลหลัก'
                    : 'ใช้แสดงผลหลัก'}
                </span>
              </button>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <label className="block">
                <span className="text-xs font-semibold text-amber-950">
                  เวลาเข้างาน (รูปแบบที่ 2)
                </span>
                <input
                  type="time"
                  value={rules.morningStartSecondary}
                  disabled={rules.enableFlexGovernmentHours}
                  onChange={(e) =>
                    applyRuleChange({ morningStartSecondary: e.target.value })
                  }
                  className="clay-input mt-1.5 w-full px-3.5 py-2 text-sm font-mono font-semibold tabular-nums disabled:opacity-50"
                />
              </label>

              <label className="block">
                <span className="text-xs font-semibold text-amber-950">
                  ชื่อรูปแบบในรายงาน
                </span>
                <input
                  type="text"
                  value={rules.morningStartSecondaryLabel}
                  onChange={(e) =>
                    applyRuleChange({
                      morningStartSecondaryLabel: e.target.value,
                    })
                  }
                  placeholder="แบบที่ 2 (เวลาผ่อนผัน 08:40 น.)"
                  className="clay-input mt-1.5 w-full px-3 py-2 text-xs"
                />
              </label>
            </div>

            <div className="flex items-center justify-between gap-2 pt-1 text-[11px] text-amber-900/80">
              <span>
                เกณฑ์ปัจจุบัน:{' '}
                <strong className="font-mono text-amber-950 tabular-nums">
                  ไม่เกิน {rules.morningStartSecondary} น.
                </strong>
              </span>
              {rules.morningStartSecondary !== '08:40' && (
                <button
                  type="button"
                  onClick={() =>
                    applyRuleChange({
                      morningStartSecondary: '08:40',
                      morningStartSecondaryLabel: 'แบบที่ 2 (เวลาผ่อนผัน 08:40 น.)',
                    })
                  }
                  className="text-amber-900 hover:underline font-semibold"
                >
                  คืนค่า 08:40 น.
                </button>
              )}
            </div>
          </div>
        </div>

        {/* Additional Shared Rules */}
        <div className="mt-5 grid grid-cols-1 sm:grid-cols-3 gap-4 pt-4 border-t border-sky-200/70">
          <label className="block">
            <span className="text-xs font-medium text-[#274B74]">
              ผ่อนผันมาสายเพิ่มเติม (นาที)
            </span>
            <input
              type="number"
              min={0}
              max={60}
              value={rules.lateGraceMinutes}
              onChange={(e) =>
                applyRuleChange({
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
                  applyRuleChange({ morningCutoff: e.target.value })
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
                onChange={(e) => applyRuleChange({ workEnd: e.target.value })}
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
                applyRuleChange({
                  earlyLeaveGraceMinutes: Math.max(
                    0,
                    Number(e.target.value) || 0
                  ),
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
              applyRuleChange({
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

      {/* Feature 2: Public Holidays Management + Feature 4: Monthly Late Alert Thresholds */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        {/* Public Holidays Card */}
        <section className="clay-card p-6 space-y-4">
          <div className="pb-3 border-b border-sky-200/80 flex flex-wrap items-start justify-between gap-2">
            <div>
              <h2 className="font-display text-sm font-semibold text-[#123866] flex items-center gap-2">
                <CalendarHeart className="w-4 h-4 text-purple-600" />
                <span>วันหยุดราชการ / วันหยุดนักขัตฤกษ์ ({holidays.length} วัน)</span>
              </h2>
              <p className="text-xs text-[#486B94] mt-0.5">
                แสดงแยกสีม่วงบนปฏิทินเดือน เพื่อให้แยกออกชัดเจนจากวันที่ยังไม่ได้อัปโหลดไฟล์
              </p>
            </div>
            <button
              type="button"
              onClick={() => handleLoadThaiYearHolidays(2026)}
              className="clay-btn-soft inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold whitespace-nowrap"
            >
              <Sparkles className="w-3.5 h-3.5 text-purple-600" />
              <span>โหลดวันหยุดไทย พ.ศ. 2569</span>
            </button>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-[150px_1fr_auto] gap-2">
            <input
              type="date"
              value={newHolidayDate}
              disabled={isLocked}
              onChange={(e) => setNewHolidayDate(e.target.value)}
              className="clay-input px-3 py-2 text-xs font-mono disabled:opacity-50"
            />
            <input
              type="text"
              value={newHolidayLabel}
              disabled={isLocked}
              onChange={(e) => setNewHolidayLabel(e.target.value)}
              placeholder="ชื่อวันหยุด เช่น วันพืชมงคล, วันหยุดชดเชย"
              className="clay-input px-3 py-2 text-xs disabled:opacity-50"
            />
            <button
              type="button"
              disabled={!newHolidayDate || !newHolidayLabel.trim()}
              onClick={handleAddHoliday}
              className="clay-btn-primary inline-flex items-center justify-center gap-1 px-3.5 py-2 text-xs font-semibold disabled:opacity-50 whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>เพิ่มวันหยุด</span>
            </button>
          </div>

          {holidays.length === 0 ? (
            <div className="rounded-2xl border-2 border-dashed border-[#B9DAFC] bg-[#F5FAFF] px-4 py-4 text-xs text-[#557DA8] text-center">
              ยังไม่ได้บันทึกวันหยุดราชการ กด &ldquo;โหลดวันหยุดไทย พ.ศ. 2569&rdquo; หรือเพิ่มเองด้านบนได้เลย
            </div>
          ) : (
            <div className="max-h-52 overflow-y-auto divide-y divide-sky-100 rounded-2xl border-2 border-[#B9DAFC] bg-white">
              {holidays.map((h) => (
                <div
                  key={h.dateKey}
                  className="px-3.5 py-2 flex items-center justify-between gap-2 text-xs"
                >
                  <div className="flex items-center gap-2.5 min-w-0">
                    <span className="font-mono font-semibold text-purple-800 bg-[#F5EEFF] border border-purple-300 px-2 py-0.5 rounded-lg tabular-nums shrink-0">
                      {formatDateKeyToThai(h.dateKey)}
                    </span>
                    <span className="text-[#123866] font-medium truncate">
                      {h.label}
                    </span>
                  </div>
                  <button
                    type="button"
                    aria-label={`ลบวันหยุด ${h.label}`}
                    onClick={() => {
                      if (isLocked) {
                        onRequestUnlock();
                        return;
                      }
                      onUpdateHolidays(
                        holidays.filter((x) => x.dateKey !== h.dateKey)
                      );
                    }}
                    className="p-1 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg shrink-0"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              ))}
            </div>
          )}
        </section>

        {/* Feature 4: Monthly Late Alert Thresholds + Feature 5: Admin PIN Lock */}
        <div className="space-y-6">
          {/* Monthly Late Alert Config */}
          <section className="clay-card p-6 space-y-4">
            <div className="pb-3 border-b border-sky-200/80 flex items-start justify-between gap-3">
              <div>
                <h2 className="font-display text-sm font-semibold text-[#123866] flex items-center gap-2">
                  <AlertTriangle className="w-4 h-4 text-amber-600" />
                  <span>เกณฑ์แจ้งเตือนมาสายสะสมประจำเดือน</span>
                </h2>
                <p className="text-xs text-[#486B94] mt-0.5">
                  ไฮไลต์รายชื่อบุคลากรในแดชบอร์ดและรายงาน A4 เมื่อมาสายสะสมถึงเกณฑ์
                </p>
              </div>
              <button
                type="button"
                role="switch"
                aria-checked={lateAlertConfig.enabled}
                onClick={() => {
                  if (isLocked) {
                    onRequestUnlock();
                    return;
                  }
                  onUpdateLateAlertConfig({
                    ...lateAlertConfig,
                    enabled: !lateAlertConfig.enabled,
                  });
                }}
                className={`relative inline-flex h-7 w-12 shrink-0 cursor-pointer rounded-full p-0.5 transition-all ${
                  lateAlertConfig.enabled
                    ? 'bg-gradient-to-r from-[#F59E0B] to-[#D97706]'
                    : 'clay-track'
                }`}
              >
                <span
                  className={`pointer-events-none inline-block h-6 w-6 rounded-full bg-white shadow transition-transform ${
                    lateAlertConfig.enabled ? 'translate-x-5' : 'translate-x-0'
                  }`}
                />
              </button>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <label className="block">
                <span className="text-xs font-semibold text-[#123866]">
                  เตือนเมื่อมาสายตั้งแต่ (ครั้ง/เดือน)
                </span>
                <input
                  type="number"
                  min={1}
                  max={31}
                  disabled={!lateAlertConfig.enabled || isLocked}
                  value={lateAlertConfig.maxLateCountPerMonth}
                  onChange={(e) => {
                    if (isLocked) {
                      onRequestUnlock();
                      return;
                    }
                    onUpdateLateAlertConfig({
                      ...lateAlertConfig,
                      maxLateCountPerMonth: Math.max(
                        1,
                        Number(e.target.value) || 1
                      ),
                    });
                  }}
                  className="clay-input mt-1.5 w-full px-3.5 py-2 text-sm font-mono font-semibold tabular-nums disabled:opacity-50"
                />
              </label>

              <label className="block">
                <span className="text-xs font-semibold text-[#123866]">
                  หรือสายสะสมตั้งแต่ (นาที/เดือน)
                </span>
                <input
                  type="number"
                  min={1}
                  max={600}
                  disabled={!lateAlertConfig.enabled || isLocked}
                  value={lateAlertConfig.maxLateMinutesPerMonth}
                  onChange={(e) => {
                    if (isLocked) {
                      onRequestUnlock();
                      return;
                    }
                    onUpdateLateAlertConfig({
                      ...lateAlertConfig,
                      maxLateMinutesPerMonth: Math.max(
                        1,
                        Number(e.target.value) || 1
                      ),
                    });
                  }}
                  className="clay-input mt-1.5 w-full px-3.5 py-2 text-sm font-mono font-semibold tabular-nums disabled:opacity-50"
                />
              </label>
            </div>
          </section>

          {/* Feature 5: Admin PIN Lock Card */}
          <section className="clay-card p-6 space-y-4">
            <div className="pb-3 border-b border-sky-200/80 flex items-start justify-between gap-3">
              <div>
                <h2 className="font-display text-sm font-semibold text-[#123866] flex items-center gap-2">
                  <KeyRound className="w-4 h-4 text-[#1D6FEB]" />
                  <span>โหมดล็อกสิทธิ์แอดมิน (Admin PIN)</span>
                </h2>
                <p className="text-xs text-[#486B94] mt-0.5">
                  ป้องกันการเผลอเปลี่ยนเวลาเข้างาน 08:30/08:40 น. หรือลบข้อมูลรายวันโดยไม่ได้ตั้งใจ
                </p>
              </div>
              {adminPinEnabled && (
                <button
                  type="button"
                  onClick={isLocked ? onRequestUnlock : onLockAdmin}
                  className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold whitespace-nowrap ${
                    isLocked ? 'clay-btn-yellow' : 'clay-btn-emerald'
                  }`}
                >
                  {isLocked ? (
                    <>
                      <Unlock className="w-3.5 h-3.5" />
                      <span>ปลดล็อก</span>
                    </>
                  ) : (
                    <>
                      <Lock className="w-3.5 h-3.5" />
                      <span>ล็อกทันที</span>
                    </>
                  )}
                </button>
              )}
            </div>

            {isLocked ? (
              <div className="rounded-2xl bg-[#FFFBE0] border-2 border-[#F2BE36] p-3.5 text-xs text-amber-950 flex items-center justify-between gap-2">
                <span>
                  เปิดใช้งาน Admin PIN แล้ว (กรุณาปลดล็อกก่อนหากต้องการเปลี่ยนหรือยกเลิก PIN)
                </span>
                <button
                  type="button"
                  onClick={onRequestUnlock}
                  className="clay-btn-yellow px-3 py-1 text-xs font-semibold shrink-0"
                >
                  ใส่ PIN
                </button>
              </div>
            ) : (
              <div className="space-y-3">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  <input
                    type="password"
                    inputMode="numeric"
                    maxLength={12}
                    value={newPin}
                    onChange={(e) => {
                      setNewPin(e.target.value.replace(/\D/g, ''));
                      setPinFormError(null);
                    }}
                    placeholder={
                      adminPinEnabled
                        ? 'รหัส PIN ใหม่ (4–12 หลัก)'
                        : 'ตั้งรหัส PIN (ตัวเลข 4–12 หลัก)'
                    }
                    className="clay-input px-3.5 py-2 text-xs font-mono tracking-widest"
                  />
                  <input
                    type="password"
                    inputMode="numeric"
                    maxLength={12}
                    value={confirmPin}
                    onChange={(e) => {
                      setConfirmPin(e.target.value.replace(/\D/g, ''));
                      setPinFormError(null);
                    }}
                    placeholder="ยืนยันรหัส PIN อีกครั้ง"
                    className="clay-input px-3.5 py-2 text-xs font-mono tracking-widest"
                  />
                </div>

                {pinFormError && (
                  <p className="text-xs text-rose-700 font-medium">
                    {pinFormError}
                  </p>
                )}
                {pinSavedNotice && (
                  <p className="text-xs text-emerald-700 font-semibold">
                    {pinSavedNotice}
                  </p>
                )}

                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    disabled={newPin.length < 4 || confirmPin.length < 4}
                    onClick={() => void handleSaveNewPin()}
                    className="clay-btn-primary inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold disabled:opacity-50"
                  >
                    <Lock className="w-3.5 h-3.5" />
                    <span>
                      {adminPinEnabled ? 'เปลี่ยนรหัส PIN' : 'ตั้งรหัสและเปิดล็อกแอดมิน'}
                    </span>
                  </button>

                  {adminPinEnabled && (
                    <button
                      type="button"
                      onClick={onDisableAdminPin}
                      className="clay-btn-secondary px-3.5 py-1.5 text-xs font-semibold text-rose-700"
                    >
                      ปิดการใช้ Admin PIN
                    </button>
                  )}
                </div>
              </div>
            )}
          </section>
        </div>
      </div>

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
