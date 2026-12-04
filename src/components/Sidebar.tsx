import {
  AlertTriangle,
  ClipboardCheck,
  FileSpreadsheet,
  FileText,
  GitBranch,
  LayoutDashboard,
  SlidersHorizontal,
  X,
} from 'lucide-react';

export type AppView =
  | 'dashboard'
  | 'audit'
  | 'pdf_names'
  | 'anomalies'
  | 'setup'
  | 'architecture';

interface SidebarProps {
  activeView: AppView;
  onSelectView: (view: AppView) => void;
  anomalyCount: number;
  savedDaysCount: number;
  excelFileName: string;
  pdfFileName: string;
  reportDateRange: string;
  totalExcel: number;
  totalPdf: number;
  mobileOpen: boolean;
  onCloseMobile: () => void;
}

export function Sidebar({
  activeView,
  onSelectView,
  anomalyCount,
  savedDaysCount,
  excelFileName,
  pdfFileName,
  reportDateRange,
  totalExcel,
  totalPdf,
  mobileOpen,
  onCloseMobile,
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
    { id: 'pdf_names', label: 'รายชื่อที่อ่านจาก PDF', icon: FileText, count: totalPdf },
    {
      id: 'anomalies',
      label: 'รายการต้องตรวจสอบ',
      icon: AlertTriangle,
      count: anomalyCount,
      warn: true,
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

        <div className="space-y-1.5">
          <div className="px-3 pb-1 text-[11px] font-semibold text-[#5580B2] tracking-wide">
            การตั้งค่าและแนวทางระบบ
          </div>
          {systemNav.map(renderNavButton)}
        </div>
      </nav>

      {/* Active Dataset Summary Footer */}
      <div className="p-3.5">
        <div className="clay-mint-card p-4 space-y-3 text-xs">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] font-semibold text-emerald-800">
              ชุดข้อมูลที่กำลังตรวจสอบ
            </span>
            <span className="w-2.5 h-2.5 rounded-full bg-amber-300 ring-2 ring-white shadow-xs shrink-0" aria-hidden="true" />
          </div>

          <div className="space-y-2.5 text-[#254973]">
            <div className="flex items-start gap-2.5">
              <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600 mt-0.5 shrink-0" />
              <div className="min-w-0">
                <div className="font-medium text-[#123764] truncate" title={excelFileName}>
                  {excelFileName}
                </div>
                <div className="text-[11px] text-emerald-800/80 tabular-nums">
                  รายชื่ออ้างอิง {totalExcel} คน
                </div>
              </div>
            </div>

            <div className="flex items-start gap-2.5">
              <FileText className="w-3.5 h-3.5 text-[#237CF0] mt-0.5 shrink-0" />
              <div className="min-w-0">
                <div className="font-medium text-[#123764] truncate" title={pdfFileName}>
                  {pdfFileName}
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
