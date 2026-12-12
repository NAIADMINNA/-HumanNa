import {
  AlertTriangle,
  CalendarRange,
  ClipboardCheck,
  Cloud,
  CloudUpload,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  GitBranch,
  History,
  LayoutDashboard,
  Loader2,
  LogOut,
  SlidersHorizontal,
  Trash2,
  X,
} from 'lucide-react';
import { GoogleGLogo } from './GoogleDriveSyncCard';

export type AppView =
  | 'dashboard'
  | 'audit'
  | 'planned_leaves'
  | 'audit_log'
  | 'pdf_names'
  | 'anomalies'
  | 'setup'
  | 'architecture';

interface SidebarProps {
  activeView: AppView;
  onSelectView: (view: AppView) => void;
  anomalyCount: number;
  savedDaysCount: number;
  plannedLeavesCount: number;
  auditLogsCount: number;
  excelFileName: string;
  pdfFileName: string;
  reportDateRange: string;
  totalExcel: number;
  totalPdf: number;
  mobileOpen: boolean;
  onCloseMobile: () => void;
  driveConnected: boolean;
  driveUserName: string | null;
  driveUserEmail: string | null;
  driveFileCount: number;
  activeSheetUrl?: string | null;
  isSigningInDrive: boolean;
  isDriveBusy: boolean;
  isAdminLocked: boolean;
  onGoogleSignIn: () => void;
  onSaveToDrive: () => void;
  onSignOutDrive: () => void;
  onClearWorkspace?: () => void;
}

export function Sidebar({
  activeView,
  onSelectView,
  anomalyCount,
  savedDaysCount,
  plannedLeavesCount,
  auditLogsCount,
  excelFileName,
  pdfFileName,
  reportDateRange,
  totalExcel,
  totalPdf,
  mobileOpen,
  onCloseMobile,
  driveConnected,
  driveUserName,
  driveUserEmail,
  driveFileCount,
  activeSheetUrl,
  isSigningInDrive,
  isDriveBusy,
  isAdminLocked,
  onGoogleSignIn,
  onSaveToDrive,
  onSignOutDrive,
  onClearWorkspace,
}: SidebarProps) {
  const mainNav: Array<{
    id: AppView;
    label: string;
    icon: typeof ClipboardCheck;
    count?: number;
    warn?: boolean;
  }> = [
    {
      id: 'dashboard',
      label: 'แดชบอร์ดรายวัน / รายเดือน',
      icon: LayoutDashboard,
      count: savedDaysCount,
    },
    { id: 'audit', label: 'ตารางตรวจสอบรายวัน', icon: ClipboardCheck },
    {
      id: 'planned_leaves',
      label: 'ทะเบียนการลาล่วงหน้า',
      icon: CalendarRange,
      count: plannedLeavesCount,
    },
    { id: 'pdf_names', label: 'รายชื่อที่อ่านจาก PDF', icon: FileText, count: totalPdf },
    {
      id: 'anomalies',
      label: 'รายการต้องตรวจสอบ',
      icon: AlertTriangle,
      count: anomalyCount,
      warn: true,
    },
    {
      id: 'audit_log',
      label: 'ประวัติการแก้ไข',
      icon: History,
      count: auditLogsCount,
    },
  ];

  const systemNav: Array<{
    id: AppView;
    label: string;
    icon: typeof ClipboardCheck;
  }> = [
    { id: 'setup', label: 'นำเข้าไฟล์และตั้งค่าเวลา', icon: SlidersHorizontal },
    { id: 'architecture', label: 'แนวทางการพัฒนาระบบ', icon: GitBranch },
  ];

  const renderNavButton = (item: {
    id: AppView;
    label: string;
    icon: typeof ClipboardCheck;
    count?: number;
    warn?: boolean;
  }) => {
    const Icon = item.icon;
    const isActive = activeView === item.id;
    return (
      <button
        key={item.id}
        type="button"
        onClick={() => {
          onSelectView(item.id);
          onCloseMobile();
        }}
        className={`w-full flex items-center justify-between gap-3 px-3.5 py-2.5 text-[13px] font-medium transition-all duration-150 whitespace-nowrap focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-sky-400/70 ${
          isActive
            ? 'clay-btn-primary text-white font-semibold'
            : 'rounded-2xl text-[#254973] hover:bg-white/80 hover:text-[#154A9B] hover:shadow-[4px_6px_14px_rgba(37,114,218,0.12),inset_2px_3px_6px_rgba(255,255,255,0.95)]'
        }`}
      >
        <span className="flex items-center gap-2.5 min-w-0">
          <Icon
            className={`w-4 h-4 shrink-0 ${
              isActive ? 'text-white' : 'text-[#4B82C4]'
            }`}
          />
          <span className="truncate">{item.label}</span>
        </span>
        {typeof item.count === 'number' && item.count > 0 && (
          <span
            className={`font-mono text-[11px] tabular-nums shrink-0 px-2 py-0.5 rounded-xl ${
              isActive
                ? 'bg-white/22 text-white font-semibold'
                : item.warn
                ? 'bg-[#FEF08A] text-[#7A4B06] font-semibold shadow-[inset_1px_1px_3px_rgba(255,255,255,0.85)]'
                : item.id === 'dashboard'
                ? 'bg-[#BBF7D0] text-[#065F46] font-semibold shadow-[inset_1px_1px_3px_rgba(255,255,255,0.85)]'
                : 'bg-sky-100/80 text-[#3B699E] font-medium'
            }`}
          >
            {item.count}
          </span>
        )}
      </button>
    );
  };

  const content = (
    <div className="flex h-full flex-col clay-sidebar text-[#15365C]">
      {/* Brand Header */}
      <div className="flex h-16 items-center justify-between px-5 border-b border-sky-200/70">
        <div className="flex items-center gap-3 min-w-0">
          <div className="w-8 h-8 rounded-2xl clay-btn-primary flex items-center justify-center shrink-0">
            <svg
              viewBox="0 0 24 24"
              fill="none"
              className="w-4.5 h-4.5"
              aria-hidden="true"
            >
              <circle
                cx="12"
                cy="12"
                r="8"
                stroke="#FFFFFF"
                strokeWidth="2"
              />
              <path
                d="M12 7.5V12.2L15.2 14"
                stroke="#E0F2FE"
                strokeWidth="2"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
          </div>
          <span className="font-display text-[15px] font-semibold tracking-tight text-[#123B72] whitespace-nowrap shrink-0">
            ระบบตรวจเวลาปฏิบัติงาน
          </span>
        </div>
        <button
          type="button"
          onClick={onCloseMobile}
          aria-label="ปิดเมนู"
          className="lg:hidden p-1.5 text-[#3B6496] hover:text-[#123B72] rounded-xl hover:bg-white/70"
        >
          <X className="w-5 h-5" />
        </button>
      </div>

      {/* Navigation Groups */}
      <nav className="flex-1 px-3.5 py-5 space-y-6 overflow-y-auto" aria-label="เมนูหลัก">
        <div className="space-y-1.5">
          <div className="px-3 pb-1 text-[11px] font-semibold text-[#5580B2] tracking-wide">
            การตรวจสอบและรายงาน
          </div>
          {mainNav.map(renderNavButton)}
        </div>

        {!isAdminLocked && (
          <div className="space-y-1.5">
            <div className="px-3 pb-1 text-[11px] font-semibold text-[#5580B2] tracking-wide">
              การตั้งค่าและแนวทางระบบ (แอดมิน)
            </div>
            {systemNav.map(renderNavButton)}
          </div>
        )}
      </nav>

      {/* Google Drive Sync + Active Dataset Summary Footer */}
      <div className="p-3.5 space-y-3">
        {/* Compact Google Drive & Sheets Card */}
        <div className="clay-yellow-card p-3.5 space-y-2.5 text-xs">
          <div className="flex items-center justify-between gap-2">
            <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-[#6B4308]">
              <Cloud className="w-3.5 h-3.5 text-[#1F74EC]" />
              <span>Drive &amp; Google Sheets</span>
            </span>
            {driveConnected && (
              <span className="font-mono text-[10px] font-semibold bg-white/85 text-emerald-700 px-2 py-0.5 rounded-lg tabular-nums">
                {driveFileCount} ไฟล์
              </span>
            )}
          </div>

          {!driveConnected ? (
            <div className="space-y-2">
              <p className="text-[11px] text-[#7A4B06]/90 leading-snug">
                เก็บไฟล์ใน Drive และบันทึกข้อมูลลง Google Sheets อัตโนมัติ
              </p>
              <button
                type="button"
                onClick={onGoogleSignIn}
                disabled={isSigningInDrive}
                className="w-full font-sans inline-flex items-center justify-center gap-2.5 h-9 px-3 rounded-full bg-white text-[#1f1f1f] border border-[#747775] hover:bg-[#f8f9fa] shadow-xs text-xs font-medium transition-colors disabled:opacity-60 cursor-pointer"
              >
                {isSigningInDrive ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin text-[#4285F4]" />
                ) : (
                  <GoogleGLogo className="w-4 h-4" />
                )}
                <span className="truncate">
                  {isSigningInDrive ? 'กำลังเชื่อมต่อ...' : 'เชื่อมต่อ Google'}
                </span>
              </button>
            </div>
          ) : (
            <div className="space-y-2">
              <div className="min-w-0 leading-tight">
                <div className="font-semibold text-[#123764] truncate">
                  {driveUserName || 'บัญชี Google'}
                </div>
                {driveUserEmail && (
                  <div className="text-[10px] text-[#7A4B06]/85 truncate">
                    {driveUserEmail}
                  </div>
                )}
              </div>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={onSaveToDrive}
                  disabled={isDriveBusy}
                  className="flex-1 clay-btn-emerald inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-[11px] font-semibold disabled:opacity-50 whitespace-nowrap"
                >
                  {isDriveBusy ? (
                    <Loader2 className="w-3 h-3 animate-spin" />
                  ) : (
                    <CloudUpload className="w-3 h-3" />
                  )}
                  <span>บันทึกลง Sheets</span>
                </button>
                {activeSheetUrl && (
                  <a
                    href={activeSheetUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    title="เปิดฐานข้อมูล Google Sheets"
                    aria-label="เปิดฐานข้อมูล Google Sheets"
                    className="clay-btn-white p-1.5 text-emerald-700 hover:text-emerald-800"
                  >
                    <ExternalLink className="w-3.5 h-3.5" />
                  </a>
                )}
                <button
                  type="button"
                  onClick={onSignOutDrive}
                  disabled={isDriveBusy}
                  title="ออกจากระบบ Google"
                  aria-label="ออกจากระบบ Google"
                  className="clay-btn-white p-1.5 text-[#557DA8] hover:text-rose-600 disabled:opacity-50"
                >
                  <LogOut className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          )}
        </div>

        {/* Active Dataset Summary (hidden automatically when Drive / local archive is empty) */}
        {(totalPdf > 0 || savedDaysCount > 0) && (
          <div className="clay-mint-card p-4 space-y-3 text-xs">
            <div className="flex items-center justify-between gap-2">
              <span className="text-[11px] font-semibold text-emerald-800">
                ชุดข้อมูลที่กำลังตรวจสอบ
              </span>
              {onClearWorkspace ? (
                <button
                  type="button"
                  onClick={onClearWorkspace}
                  title="ล้างข้อมูลที่ค้างในหน้าจอนี้ (สิทธิ์แอดมิน)"
                  className="inline-flex items-center gap-1 px-2 py-0.5 rounded-lg bg-white/80 hover:bg-rose-50 text-[10px] font-semibold text-rose-600 hover:text-rose-700 border border-rose-200/70 transition-colors cursor-pointer shrink-0"
                >
                  <Trash2 className="w-2.5 h-2.5" />
                  <span>ล้างข้อมูล</span>
                </button>
              ) : (
                <span
                  className="w-2.5 h-2.5 rounded-full bg-amber-300 ring-2 ring-white shadow-xs shrink-0"
                  aria-hidden="true"
                />
              )}
            </div>

            <div className="space-y-2.5 text-[#254973]">
              <div className="flex items-start gap-2.5">
                <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600 mt-0.5 shrink-0" />
                <div className="min-w-0">
                  <div
                    className="font-medium text-[#123764] truncate"
                    title={excelFileName || 'ยังไม่มีไฟล์รายชื่อ'}
                  >
                    {excelFileName || 'ยังไม่มีไฟล์รายชื่อ'}
                  </div>
                  <div className="text-[11px] text-emerald-800/80 tabular-nums">
                    รายชื่ออ้างอิง {totalExcel} คน
                  </div>
                </div>
              </div>

              <div className="flex items-start gap-2.5">
                <FileText className="w-3.5 h-3.5 text-[#237CF0] mt-0.5 shrink-0" />
                <div className="min-w-0">
                  <div
                    className="font-medium text-[#123764] truncate"
                    title={pdfFileName || 'ยังไม่มีไฟล์รายงานเวลา PDF'}
                  >
                    {pdfFileName || 'ยังไม่มีไฟล์รายงานเวลา PDF'}
                  </div>
                  <div className="text-[11px] text-emerald-800/80 tabular-nums">
                    ข้อมูลสแกน {totalPdf} คน
                  </div>
                </div>
              </div>
            </div>

            {reportDateRange && (
              <div className="pt-2.5 border-t border-emerald-200/70 text-[11px] text-emerald-800/85 flex items-center justify-between">
                <span>รอบรายงาน</span>
                <span className="font-mono text-[#7A4B06] bg-[#FEF3B8] px-2 py-0.5 rounded-lg font-semibold tabular-nums">
                  {reportDateRange}
                </span>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );

  return (
    <>
      {/* Desktop Sidebar */}
      <aside className="hidden lg:block w-[272px] shrink-0 h-screen sticky top-0 no-print">
        {content}
      </aside>

      {/* Mobile Drawer */}
      {mobileOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex no-print">
          <div
            className="fixed inset-0 bg-[#123562]/30 backdrop-blur-[3px]"
            onClick={onCloseMobile}
            aria-hidden="true"
          />
          <div className="relative w-72 max-w-[85vw] h-full z-10">{content}</div>
        </div>
      )}
    </>
  );
}
