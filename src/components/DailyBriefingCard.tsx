import { useMemo, useState } from 'react';
import {
  Check,
  ChevronDown,
  ChevronRight,
  Clock,
  Copy,
  Download,
  Printer,
  Search,
  Users,
  X,
} from 'lucide-react';
import type {
  AttendanceRules,
  AttendanceSummary,
  MatchedAttendanceRecord,
  MorningRuleSlot,
} from '../types/attendance';
import { getMorningSlotMeta, getStatusLabel } from '../utils/matcher';
import { summarizeRemarkCategories } from '../utils/adminSettings';

interface DailyBriefingCardProps {
  dateLabel: string;
  rules: AttendanceRules;
  records: MatchedAttendanceRecord[];
  summary: AttendanceSummary;
  primarySummary: AttendanceSummary;
  secondarySummary: AttendanceSummary;
  onSelectMorningSlot: (slot: MorningRuleSlot) => void;
  copiedBriefing: boolean;
  copiedDualBriefing: boolean;
  onCopyBriefing: () => void;
  onCopyDualBriefing: () => void;
  onExportDailyExcel: () => void;
  onPrintDailyReport: () => void;
  onFilterTableLate: () => void;
  onFilterTableMissingMorning: () => void;
}

type GroupViewMode = 'type' | 'position';
type MemberQuickFilter = 'all' | 'late' | 'absent' | 'on_time';

const STATUS_SORT_RANK: Record<string, number> = {
  late_and_early_out: 0,
  late: 1,
  incomplete_scan: 2,
  no_scan: 3,
  not_in_pdf: 4,
  early_out: 5,
  on_time: 6,
};

function sortMembers(list: MatchedAttendanceRecord[]): MatchedAttendanceRecord[] {
  return [...list].sort(
    (a, b) =>
      (STATUS_SORT_RANK[a.status] ?? 9) - (STATUS_SORT_RANK[b.status] ?? 9) ||
      b.lateMinutes - a.lateMinutes ||
      a.employee.fullName.localeCompare(b.employee.fullName, 'th')
  );
}

function isAbsentStatus(status: MatchedAttendanceRecord['status']): boolean {
  return (
    status === 'incomplete_scan' ||
    status === 'no_scan' ||
    status === 'not_in_pdf'
  );
}

export function DailyBriefingCard({
  dateLabel,
  rules,
  records,
  summary,
  primarySummary,
  secondarySummary,
  onSelectMorningSlot,
  copiedBriefing,
  copiedDualBriefing,
  onCopyBriefing,
  onCopyDualBriefing,
  onExportDailyExcel,
  onPrintDailyReport,
  onFilterTableLate,
  onFilterTableMissingMorning,
}: DailyBriefingCardProps) {
  const isMorning = rules.auditMode === 'morning';
  const m1 = getMorningSlotMeta(rules, 'primary');
  const m2 = getMorningSlotMeta(rules, 'secondary');
  const activeMeta = getMorningSlotMeta(rules, rules.activeMorningSlot);
  const remarkStats = useMemo(() => summarizeRemarkCategories(records), [records]);

  const [groupView, setGroupView] = useState<GroupViewMode>('type');
  const [expandedType, setExpandedType] = useState<string | null>(null);
  const [memberFilter, setMemberFilter] = useState<MemberQuickFilter>('all');

  const [positionFilter, setPositionFilter] = useState<'all' | 'has_late'>('all');
  const [positionSearch, setPositionSearch] = useState('');
  const [showAllPositions, setShowAllPositions] = useState(false);
  const [expandedPosition, setExpandedPosition] = useState<string | null>(null);

  const lateList = useMemo(
    () =>
      records
        .filter((r) => r.status === 'late' || r.status === 'late_and_early_out')
        .sort((a, b) => b.lateMinutes - a.lateMinutes),
    [records]
  );

  const missingMorningList = useMemo(
    () => records.filter((r) => r.status === 'incomplete_scan'),
    [records]
  );

  const recordsByType = useMemo(() => {
    const map = new Map<string, MatchedAttendanceRecord[]>();
    for (const r of records) {
      const t = r.employee.employmentType || 'ไม่ระบุประเภท';
      if (!map.has(t)) map.set(t, []);
      map.get(t)!.push(r);
    }
    for (const [k, list] of map.entries()) {
      map.set(k, sortMembers(list));
    }
    return map;
  }, [records]);

  const recordsByPosition = useMemo(() => {
    const map = new Map<string, MatchedAttendanceRecord[]>();
    for (const r of records) {
      const pos = r.employee.positionTitle.trim() || 'ไม่ระบุตำแหน่ง';
      if (!map.has(pos)) map.set(pos, []);
      map.get(pos)!.push(r);
    }
    for (const [k, list] of map.entries()) {
      map.set(k, sortMembers(list));
    }
    return map;
  }, [records]);

  const allPositions = summary.byPositionTitle;
  const latePositionsCount = useMemo(
    () => allPositions.filter((p) => p.late > 0).length,
    [allPositions]
  );

  const filteredPositions = useMemo(() => {
    const q = positionSearch.trim().toLowerCase();
    return allPositions.filter((p) => {
      if (positionFilter === 'has_late' && p.late === 0) return false;
      if (q && !p.positionTitle.toLowerCase().includes(q)) return false;
      return true;
    });
  }, [allPositions, positionFilter, positionSearch]);

  const visiblePositions = showAllPositions
    ? filteredPositions
    : filteredPositions.slice(0, 10);

  const totalAbsent = summary.incompleteScan + summary.noScan + summary.notInPdf;
  const onTimeRate =
    summary.totalExcel > 0
      ? Math.round((summary.onTime / summary.totalExcel) * 100)
      : 0;

  const primaryAbsent =
    primarySummary.incompleteScan +
    primarySummary.noScan +
    primarySummary.notInPdf;
  const secondaryAbsent =
    secondarySummary.incompleteScan +
    secondarySummary.noScan +
    secondarySummary.notInPdf;
  const primaryOnTimeRate =
    primarySummary.totalExcel > 0
      ? Math.round((primarySummary.onTime / primarySummary.totalExcel) * 100)
      : 0;
  const secondaryOnTimeRate =
    secondarySummary.totalExcel > 0
      ? Math.round((secondarySummary.onTime / secondarySummary.totalExcel) * 100)
      : 0;

  const activeTypeMembers = useMemo(() => {
    if (!expandedType) return [];
    const list = recordsByType.get(expandedType) ?? [];
    if (memberFilter === 'late') {
      return list.filter(
        (m) => m.status === 'late' || m.status === 'late_and_early_out'
      );
    }
    if (memberFilter === 'absent') {
      return list.filter((m) => isAbsentStatus(m.status));
    }
    if (memberFilter === 'on_time') {
      return list.filter(
        (m) => m.status === 'on_time' || m.status === 'early_out'
      );
    }
    return list;
  }, [expandedType, memberFilter, recordsByType]);

  const activeTypeRow = useMemo(
    () => summary.byEmploymentType.find((t) => t.type === expandedType) ?? null,
    [expandedType, summary.byEmploymentType]
  );

  return (
    <section
      aria-label={`รายงานสรุปประจำวันที่ ${dateLabel}`}
      className="clay-card overflow-hidden"
    >
      {/* Sky Blue + Mint + Pastel Yellow 3D Clay Hero Header Band */}
      <div className="relative clay-hero-band px-6 py-5 text-white overflow-hidden">
        <div
          aria-hidden="true"
          className="pointer-events-none absolute -right-14 -top-20 h-56 w-56 rounded-full bg-amber-200/35 blur-3xl"
        />
        <div
          aria-hidden="true"
          className="pointer-events-none absolute left-1/3 -bottom-24 h-52 w-52 rounded-full bg-emerald-200/30 blur-3xl"
        />

        <div className="relative flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div className="space-y-1.5">
            <div className="text-[11px] font-medium text-sky-100 tracking-wide">
              {isMorning
                ? `${activeMeta.label} · เกณฑ์ไม่เกิน ${activeMeta.time} น.`
                : `${activeMeta.label} · ${activeMeta.time} – ${rules.workEnd} น.`}
            </div>
            <h2 className="font-display text-xl sm:text-[22px] font-semibold tracking-tight text-white">
              สรุปแจ้งรับทราบประจำวันที่{' '}
              <span className="font-mono tabular-nums text-amber-200">
                {dateLabel}
              </span>
            </h2>
            <div className="flex items-center gap-x-4 gap-y-1 flex-wrap text-xs text-sky-100/95 pt-0.5">
              <span>
                ทั้งหมด{' '}
                <strong className="font-mono text-white tabular-nums">
                  {summary.totalExcel}
                </strong>{' '}
                คน
              </span>
              <span aria-hidden="true" className="text-white/35">
                ·
              </span>
              <span>
                มาทันเวลา{' '}
                <strong className="font-mono text-emerald-200 tabular-nums">
                  {summary.onTime}
                </strong>{' '}
                คน ({onTimeRate}%)
              </span>
              <span aria-hidden="true" className="text-white/35">
                ·
              </span>
              <span>
                มาสาย{' '}
                <strong className="font-mono text-amber-200 tabular-nums">
                  {summary.late}
                </strong>{' '}
                คน
              </span>
              <span aria-hidden="true" className="text-white/35">
                ·
              </span>
              <span>
                ไม่มา/ไม่พบสแกน{' '}
                <strong className="font-mono text-rose-200 tabular-nums">
                  {totalAbsent}
                </strong>{' '}
                คน
              </span>
              {remarkStats.explainedCount > 0 && (
                <>
                  <span aria-hidden="true" className="text-white/35">
                    ·
                  </span>
                  <span className="text-emerald-100">
                    ระบุเหตุผลแล้ว{' '}
                    <strong className="font-mono text-white tabular-nums">
                      {remarkStats.explainedCount}
                    </strong>{' '}
                    คน (ลา {remarkStats.leaveCount} · ไปราชการ{' '}
                    {remarkStats.officialDutyCount})
                  </span>
                </>
              )}
            </div>
          </div>

          <div className="flex items-center gap-2 flex-wrap shrink-0">
            <button
              type="button"
              onClick={onCopyDualBriefing}
              className="clay-btn-yellow inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold whitespace-nowrap"
            >
              {copiedDualBriefing ? (
                <>
                  <Check className="w-3.5 h-3.5 text-emerald-700" />
                  <span className="text-emerald-800">คัดลอกครบ 2 รูปแบบแล้ว</span>
                </>
              ) : (
                <>
                  <Copy className="w-3.5 h-3.5" />
                  <span>คัดลอกสรุป 2 รูปแบบ ({m1.time} &amp; {m2.time})</span>
                </>
              )}
            </button>

            <button
              type="button"
              onClick={onCopyBriefing}
              className="clay-btn-white inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold whitespace-nowrap"
            >
              {copiedBriefing ? (
                <>
                  <Check className="w-3.5 h-3.5 text-emerald-700" />
                  <span className="text-emerald-800">คัดลอกแล้ว</span>
                </>
              ) : (
                <>
                  <Copy className="w-3.5 h-3.5" />
                  <span>เฉพาะ {activeMeta.time} น.</span>
                </>
              )}
            </button>

            <button
              type="button"
              onClick={onExportDailyExcel}
              className="clay-btn-emerald inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Excel 2 รูปแบบ</span>
            </button>

            <button
              type="button"
              onClick={onPrintDailyReport}
              className="clay-btn-white inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold whitespace-nowrap"
            >
              <Printer className="w-3.5 h-3.5 text-[#1D6FEB]" />
              <span>พิมพ์รายงาน A4</span>
            </button>
          </div>
        </div>
      </div>

      {/* Body Content */}
      <div className="p-5 lg:p-6 space-y-6">
        {/* Dual Morning Start-Time Report Switcher & Side-by-Side Comparison */}
        <div className="space-y-2.5">
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-1">
            <h3 className="font-display text-xs font-semibold text-[#143254] flex items-center gap-1.5">
              <Clock className="w-3.5 h-3.5 text-[#2279F0]" />
              <span>เปรียบเทียบและสลับดูรายงานทั้ง 2 รูปแบบเวลาเข้างาน (คลิกที่การ์ดเพื่อสลับ)</span>
            </h3>
            <span className="text-[11px] text-[#486B94]">
              รายงานทุกส่วน (สรุปกลุ่ม, รายชื่อสาย, ตาราง, Excel, Google Sheets) รองรับทั้ง 2 เกณฑ์
            </span>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
            {/* Format 1 Card */}
            <button
              type="button"
              onClick={() => onSelectMorningSlot('primary')}
              className={`text-left p-4 transition-all ${
                rules.activeMorningSlot === 'primary'
                  ? 'clay-mint-card-active'
                  : 'clay-mint-card'
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <div className="min-w-0">
                  <div className="font-display text-sm font-semibold text-emerald-950 truncate">
                    {m1.label}
                  </div>
                  <div className="text-[11px] text-emerald-900/80 font-mono tabular-nums">
                    เกณฑ์เข้างานไม่เกิน {m1.time} น.
                  </div>
                </div>
                <span
                  className={`text-[11px] font-semibold px-2.5 py-1 rounded-xl border whitespace-nowrap ${
                    rules.activeMorningSlot === 'primary'
                      ? 'bg-emerald-600 text-white border-emerald-700'
                      : 'bg-white/90 text-emerald-800 border-emerald-300'
                  }`}
                >
                  {rules.activeMorningSlot === 'primary' ? 'กำลังแสดงผล' : 'สลับดูรูปแบบนี้'}
                </span>
              </div>

              <div className="grid grid-cols-3 gap-2 mt-3 pt-3 border-t border-emerald-300/70 text-xs">
                <div className="rounded-xl bg-white/90 border border-emerald-300/80 px-2.5 py-1.5">
                  <div className="text-[10px] text-emerald-800">ทันเวลา</div>
                  <div className="font-mono font-bold text-emerald-700 tabular-nums">
                    {primarySummary.onTime}{' '}
                    <span className="text-[10px] font-normal">({primaryOnTimeRate}%)</span>
                  </div>
                </div>
                <div className="rounded-xl bg-white/90 border border-amber-300/80 px-2.5 py-1.5">
                  <div className="text-[10px] text-amber-900">มาสาย</div>
                  <div className="font-mono font-bold text-amber-800 tabular-nums">
                    {primarySummary.late} คน
                  </div>
                </div>
                <div className="rounded-xl bg-white/90 border border-sky-300/80 px-2.5 py-1.5">
                  <div className="text-[10px] text-[#4C7098]">ไม่มา/ไม่สแกน</div>
                  <div className="font-mono font-bold text-rose-600 tabular-nums">
                    {primaryAbsent} คน
                  </div>
                </div>
              </div>
            </button>

            {/* Format 2 Card */}
            <button
              type="button"
              onClick={() => onSelectMorningSlot('secondary')}
              className={`text-left p-4 transition-all ${
                rules.activeMorningSlot === 'secondary'
                  ? 'clay-yellow-card-active'
                  : 'clay-yellow-card'
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <div className="min-w-0">
                  <div className="font-display text-sm font-semibold text-amber-950 truncate">
                    {m2.label}
                  </div>
                  <div className="text-[11px] text-amber-900/80 font-mono tabular-nums">
                    เกณฑ์เข้างานไม่เกิน {m2.time} น.
                  </div>
                </div>
                <span
                  className={`text-[11px] font-semibold px-2.5 py-1 rounded-xl border whitespace-nowrap ${
                    rules.activeMorningSlot === 'secondary'
                      ? 'bg-amber-600 text-white border-amber-700'
                      : 'bg-white/90 text-amber-900 border-amber-300'
                  }`}
                >
                  {rules.activeMorningSlot === 'secondary' ? 'กำลังแสดงผล' : 'สลับดูรูปแบบนี้'}
                </span>
              </div>

              <div className="grid grid-cols-3 gap-2 mt-3 pt-3 border-t border-amber-300/80 text-xs">
                <div className="rounded-xl bg-white/90 border border-emerald-300/80 px-2.5 py-1.5">
                  <div className="text-[10px] text-emerald-800">ทันเวลา</div>
                  <div className="font-mono font-bold text-emerald-700 tabular-nums">
                    {secondarySummary.onTime}{' '}
                    <span className="text-[10px] font-normal">({secondaryOnTimeRate}%)</span>
                  </div>
                </div>
                <div className="rounded-xl bg-white/90 border border-amber-300/80 px-2.5 py-1.5">
                  <div className="text-[10px] text-amber-900">มาสาย</div>
                  <div className="font-mono font-bold text-amber-800 tabular-nums">
                    {secondarySummary.late} คน
                  </div>
                </div>
                <div className="rounded-xl bg-white/90 border border-sky-300/80 px-2.5 py-1.5">
                  <div className="text-[10px] text-[#4C7098]">ไม่มา/ไม่สแกน</div>
                  <div className="font-mono font-bold text-rose-600 tabular-nums">
                    {secondaryAbsent} คน
                  </div>
                </div>
              </div>
            </button>
          </div>
        </div>

        {/* Section 1: Daily Breakdown by Employment Type (Default) or Position Title */}
        {summary.byEmploymentType.length > 0 && (
          <div className="space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
              <div>
                <h3 className="font-display text-sm font-semibold text-slate-900">
                  {groupView === 'type'
                    ? `สรุปแยกตามประเภทบุคลากรประจำวัน (${summary.byEmploymentType.length} กลุ่ม)`
                    : `สรุปแยกตามตำแหน่งงานประจำวัน (${allPositions.length} ตำแหน่ง)`}
                </h3>
                <p className="text-[11px] text-slate-500 mt-0.5">
                  {groupView === 'type'
                    ? 'แสดงจำนวนทั้งหมด มาทันเวลา มาสาย และไม่มา/ไม่พบสแกนของแต่ละกลุ่ม — คลิกที่การ์ดเพื่อดูรายชื่อ-สกุลและตำแหน่ง'
                    : 'แสดงจำนวนทั้งหมด มาทันเวลา มาสาย และไม่มา/ไม่พบสแกนของแต่ละตำแหน่งงาน — คลิกที่แถวเพื่อดูรายชื่อ-สกุล'}
                </p>
              </div>

              <div className="inline-flex items-center gap-1 p-1 clay-track self-start sm:self-auto shrink-0">
                <button
                  type="button"
                  onClick={() => setGroupView('type')}
                  className={`px-3 py-1.5 text-[11px] font-medium transition-all whitespace-nowrap ${
                    groupView === 'type'
                      ? 'clay-tab-active font-semibold'
                      : 'text-[#426A99] hover:text-[#154A9B]'
                  }`}
                >
                  แยกตามประเภท ({summary.byEmploymentType.length} กลุ่ม)
                </button>
                <button
                  type="button"
                  onClick={() => setGroupView('position')}
                  className={`px-3 py-1.5 text-[11px] font-medium transition-all whitespace-nowrap ${
                    groupView === 'position'
                      ? 'clay-tab-active font-semibold'
                      : 'text-[#426A99] hover:text-[#154A9B]'
                  }`}
                >
                  แยกตามตำแหน่งงาน ({allPositions.length} ตำแหน่ง)
                </button>
              </div>
            </div>

            {groupView === 'type' ? (
              <div className="space-y-3.5">
                {/* 2-Column Puffy Blue Clay Group Cards */}
                <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
                  {summary.byEmploymentType.map((group) => {
                    const isSelected = expandedType === group.type;
                    const gTotal = Math.max(group.total, 1);
                    const wOnTime = (group.onTime / gTotal) * 100;
                    const wLate = (group.late / gTotal) * 100;
                    const wAbsent = (group.absent / gTotal) * 100;
                    const absentDetails: string[] = [];
                    if (group.noScan > 0) {
                      absentDetails.push(`ช่องเวลาว่าง ${group.noScan}`);
                    }
                    if (group.incomplete > 0) {
                      absentDetails.push(
                        `${isMorning ? 'ไม่มีสแกนเช้า' : 'สแกนไม่ครบ'} ${group.incomplete}`
                      );
                    }
                    if (group.notInPdf > 0) {
                      absentDetails.push(`ไม่มีชื่อใน PDF ${group.notInPdf}`);
                    }

                    return (
                      <button
                        key={group.type}
                        type="button"
                        onClick={() => {
                          if (isSelected) {
                            setExpandedType(null);
                          } else {
                            setExpandedType(group.type);
                            setMemberFilter('all');
                          }
                        }}
                        className={`text-left p-4 ${
                          isSelected ? 'clay-subcard-active' : 'clay-subcard'
                        }`}
                      >
                        {/* Group Name & Total */}
                        <div className="flex items-center justify-between gap-3">
                          <div className="flex items-center gap-2 min-w-0">
                            {isSelected ? (
                              <ChevronDown className="w-4 h-4 text-[#1E72E8] shrink-0" />
                            ) : (
                              <ChevronRight className="w-4 h-4 text-sky-400 shrink-0" />
                            )}
                            <span className="font-display text-sm font-semibold text-[#123866] truncate">
                              {group.type}
                            </span>
                          </div>
                          <div className="text-xs text-slate-500 shrink-0">
                            จำนวน{' '}
                            <strong className="font-mono text-sm font-semibold text-slate-900 tabular-nums">
                              {group.total}
                            </strong>{' '}
                            คน
                          </div>
                        </div>

                        {/* 3-Metric Row: มาทันเวลา (Light Green) / มาสาย (Pastel Yellow) / ไม่มา */}
                        <div className="grid grid-cols-3 gap-2 mt-3 pt-3 border-t border-sky-100/90">
                          <div className="rounded-xl bg-[#E7FCEB]/90 px-2.5 py-2 shadow-[inset_1px_1px_4px_rgba(255,255,255,0.9)]">
                            <div className="text-[11px] text-emerald-800/85">
                              มาทันเวลา
                            </div>
                            <div className="font-mono text-base font-semibold text-emerald-700 tabular-nums mt-0.5">
                              {group.onTime}{' '}
                              <span className="text-[11px] font-sans font-normal text-emerald-700/75">
                                คน
                              </span>
                            </div>
                          </div>

                          <div className="rounded-xl bg-[#FEF7CA]/90 px-2.5 py-2 shadow-[inset_1px_1px_4px_rgba(255,255,255,0.9)]">
                            <div className="text-[11px] text-amber-900/85">
                              มาสาย
                            </div>
                            <div
                              className={`font-mono text-base font-semibold tabular-nums mt-0.5 ${
                                group.late > 0
                                  ? 'text-amber-800'
                                  : 'text-amber-700/45'
                              }`}
                            >
                              {group.late}{' '}
                              <span className="text-[11px] font-sans font-normal text-amber-800/75">
                                คน
                              </span>
                            </div>
                          </div>

                          <div className="rounded-xl bg-[#EDF5FF]/90 px-2.5 py-2 shadow-[inset_1px_1px_4px_rgba(255,255,255,0.9)]">
                            <div className="text-[11px] text-[#4C7098]">
                              ไม่มา / ไม่พบสแกน
                            </div>
                            <div
                              className={`font-mono text-base font-semibold tabular-nums mt-0.5 ${
                                group.absent > 0
                                  ? 'text-rose-700'
                                  : 'text-[#89A8C9]'
                              }`}
                            >
                              {group.absent}{' '}
                              <span className="text-[11px] font-sans font-normal text-[#5F81A8]">
                                คน
                              </span>
                            </div>
                          </div>
                        </div>

                        {/* Stacked Proportion Bar */}
                        <div className="mt-3 flex items-center gap-2.5">
                          <div className="h-2 flex-1 bg-sky-100/80 rounded-full overflow-hidden flex shadow-[inset_1px_2px_4px_rgba(37,114,218,0.12)]">
                            <div
                              style={{ width: `${wOnTime}%` }}
                              className="bg-emerald-400"
                              title={`มาทันเวลา ${group.onTime} คน`}
                            />
                            <div
                              style={{ width: `${wLate}%` }}
                              className="bg-amber-300"
                              title={`มาสาย ${group.late} คน`}
                            />
                            <div
                              style={{ width: `${wAbsent}%` }}
                              className="bg-rose-300"
                              title={`ไม่มา/ไม่พบสแกน ${group.absent} คน`}
                            />
                          </div>
                          <span className="font-mono text-[10px] text-emerald-700 font-semibold tabular-nums shrink-0">
                            ทันเวลา {Math.round(wOnTime)}%
                          </span>
                        </div>

                        {/* Subtle Absent Breakdown */}
                        {absentDetails.length > 0 && (
                          <div className="mt-2 text-[11px] text-slate-500">
                            ไม่พบสแกนประกอบด้วย: {absentDetails.join(' · ')}
                          </div>
                        )}
                      </button>
                    );
                  })}
                </div>

                {/* Expanded Member List for Selected Employment Type (Name + Position ONLY, NO Position ID) */}
                {expandedType && activeTypeRow && (
                  <div className="clay-ice-panel p-4 space-y-3">
                    <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5">
                      <div className="flex items-center gap-2 flex-wrap">
                        <h4 className="font-display text-xs font-semibold text-[#123866]">
                          รายชื่อบุคลากรกลุ่ม “{expandedType}” ({activeTypeRow.total} คน)
                        </h4>
                        <span className="text-[11px] text-[#537BA7]">
                          มาทัน {activeTypeRow.onTime} · มาสาย {activeTypeRow.late} · ไม่มา/ไม่พบสแกน {activeTypeRow.absent}
                        </span>
                      </div>

                      <div className="flex items-center gap-2 flex-wrap">
                        <div className="inline-flex items-center gap-1 p-1 clay-track text-[11px]">
                          <button
                            type="button"
                            onClick={() => setMemberFilter('all')}
                            className={`px-2.5 py-1 transition-all whitespace-nowrap ${
                              memberFilter === 'all'
                                ? 'clay-tab-active font-semibold'
                                : 'text-[#426A99] hover:text-[#154A9B]'
                            }`}
                          >
                            ทั้งหมด ({activeTypeRow.total})
                          </button>
                          <button
                            type="button"
                            onClick={() => setMemberFilter('late')}
                            className={`px-2.5 py-1 rounded-xl transition-all whitespace-nowrap ${
                              memberFilter === 'late'
                                ? 'bg-amber-500 text-white font-semibold shadow-xs'
                                : 'text-[#426A99] hover:text-[#154A9B]'
                            }`}
                          >
                            มาสาย ({activeTypeRow.late})
                          </button>
                          <button
                            type="button"
                            onClick={() => setMemberFilter('absent')}
                            className={`px-2.5 py-1 rounded-xl transition-all whitespace-nowrap ${
                              memberFilter === 'absent'
                                ? 'bg-rose-500 text-white font-semibold shadow-xs'
                                : 'text-[#426A99] hover:text-[#154A9B]'
                            }`}
                          >
                            ไม่มา ({activeTypeRow.absent})
                          </button>
                          <button
                            type="button"
                            onClick={() => setMemberFilter('on_time')}
                            className={`px-2.5 py-1 rounded-xl transition-all whitespace-nowrap ${
                              memberFilter === 'on_time'
                                ? 'bg-emerald-500 text-white font-semibold shadow-xs'
                                : 'text-[#426A99] hover:text-[#154A9B]'
                            }`}
                          >
                            มาทัน ({activeTypeRow.onTime})
                          </button>
                        </div>

                        <button
                          type="button"
                          onClick={() => setExpandedType(null)}
                          className="p-1.5 text-[#537BA7] hover:text-[#123866] rounded-xl hover:bg-white/80 transition-colors"
                          aria-label="ปิดรายชื่อ"
                        >
                          <X className="w-4 h-4" />
                        </button>
                      </div>
                    </div>

                    {activeTypeMembers.length === 0 ? (
                      <div className="py-5 text-center text-xs text-[#547CA8] bg-white/80 rounded-2xl border border-white">
                        ไม่มีบุคลากรในสถานะที่เลือก
                      </div>
                    ) : (
                      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5 max-h-80 overflow-y-auto pr-1">
                        {activeTypeMembers.map((m) => (
                          <MemberCard
                            key={m.key}
                            member={m}
                            auditMode={rules.auditMode}
                          />
                        ))}
                      </div>
                    )}
                  </div>
                )}
              </div>
            ) : (
              /* Secondary View: Per-Position Title Breakdown */
              <div className="space-y-3">
                <div className="flex items-center justify-between gap-2 flex-wrap">
                  <div className="relative w-56">
                    <Search className="w-3.5 h-3.5 text-[#5883B3] absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                    <input
                      type="text"
                      value={positionSearch}
                      onChange={(e) => setPositionSearch(e.target.value)}
                      placeholder="ค้นหาชื่อตำแหน่งงาน..."
                      className="clay-input w-full pl-8 pr-3 py-1.5 text-xs placeholder:text-[#7A9EC4]"
                    />
                  </div>

                  <div className="inline-flex items-center gap-1 p-1 clay-track">
                    <button
                      type="button"
                      onClick={() => setPositionFilter('all')}
                      className={`px-2.5 py-1 text-[11px] font-medium transition-all whitespace-nowrap ${
                        positionFilter === 'all'
                          ? 'clay-tab-active font-semibold'
                          : 'text-[#426A99] hover:text-[#154A9B]'
                      }`}
                    >
                      ทุกตำแหน่ง ({allPositions.length})
                    </button>
                    <button
                      type="button"
                      onClick={() => setPositionFilter('has_late')}
                      className={`px-2.5 py-1 text-[11px] font-medium transition-all whitespace-nowrap ${
                        positionFilter === 'has_late'
                          ? 'clay-tab-active text-amber-700 font-semibold'
                          : 'text-[#426A99] hover:text-[#154A9B]'
                      }`}
                    >
                      เฉพาะที่มีมาสาย ({latePositionsCount})
                    </button>
                  </div>
                </div>

                {visiblePositions.length === 0 ? (
                  <div className="clay-ice-panel py-8 text-center text-xs text-[#547CA8]">
                    ไม่พบตำแหน่งงานที่ตรงกับเงื่อนไขการค้นหา
                  </div>
                ) : (
                  <div className="overflow-x-auto border border-sky-200/70 rounded-2xl bg-white/80">
                    <table className="w-full text-left border-collapse text-xs">
                      <thead>
                        <tr className="clay-table-head border-b border-sky-200/70 text-[11px] font-semibold text-[#476F9C]">
                          <th className="py-2.5 pl-4 pr-3 min-w-[220px]">
                            ตำแหน่งงาน
                          </th>
                          <th className="py-2.5 px-3 min-w-[140px]">
                            สัดส่วนมาทัน / สาย / ไม่มา
                          </th>
                          <th className="py-2.5 px-2.5 text-right w-20">
                            ทั้งหมด
                          </th>
                          <th className="py-2.5 px-2.5 text-right w-24 text-emerald-700">
                            มาทันเวลา
                          </th>
                          <th className="py-2.5 px-2.5 text-right w-20 text-amber-700">
                            มาสาย
                          </th>
                          <th className="py-2.5 pl-2.5 pr-4 text-right w-28 text-rose-700">
                            ไม่มา/ไม่พบสแกน
                          </th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {visiblePositions.map((pos) => {
                          const isExpanded =
                            expandedPosition === pos.positionTitle;
                          const posTotal = Math.max(pos.total, 1);
                          const wOnTime = (pos.onTime / posTotal) * 100;
                          const wLate = (pos.late / posTotal) * 100;
                          const wAbsent = (pos.absent / posTotal) * 100;
                          const memberList =
                            recordsByPosition.get(pos.positionTitle) ?? [];

                          return (
                            <PositionFragmentRow
                              key={pos.positionTitle}
                              pos={pos}
                              wOnTime={wOnTime}
                              wLate={wLate}
                              wAbsent={wAbsent}
                              isExpanded={isExpanded}
                              onToggle={() =>
                                setExpandedPosition(
                                  isExpanded ? null : pos.positionTitle
                                )
                              }
                              memberList={memberList}
                              auditMode={rules.auditMode}
                            />
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                )}

                {filteredPositions.length > 10 && (
                  <div className="flex justify-center pt-1">
                    <button
                      type="button"
                      onClick={() => setShowAllPositions((v) => !v)}
                      className="clay-btn-soft px-4 py-1.5 text-xs font-semibold"
                    >
                      {showAllPositions
                        ? 'ย่อรายการตำแหน่ง'
                        : `แสดงครบทุกตำแหน่ง (ทั้งหมด ${filteredPositions.length} ตำแหน่ง)`}
                    </button>
                  </div>
                )}
              </div>
            )}
          </div>
        )}

        {/* Section 2: Late & Missing Morning Scan Lists (Name + Real Position ONLY, No Position ID) */}
        {(lateList.length > 0 || missingMorningList.length > 0) && (
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4 pt-2 border-t border-sky-100">
            {/* Late Employees Panel */}
            <div className="clay-amber-panel p-4 flex flex-col">
              <div className="flex items-center justify-between gap-2 pb-3 border-b border-amber-200/60">
                <div className="flex items-center gap-2">
                  <Clock className="w-4 h-4 text-amber-700 shrink-0" />
                  <h3 className="font-display text-xs font-semibold text-amber-950">
                    รายชื่อผู้เข้างานสายประจำวัน ({lateList.length} คน)
                  </h3>
                </div>
                {lateList.length > 0 && (
                  <button
                    type="button"
                    onClick={onFilterTableLate}
                    className="text-[11px] font-semibold text-[#1D6EE2] hover:underline whitespace-nowrap"
                  >
                    ดูในตารางหลัก →
                  </button>
                )}
              </div>

              {lateList.length === 0 ? (
                <div className="py-6 text-center text-xs text-slate-500">
                  ไม่มีบุคลากรเข้างานสายในวันนี้
                </div>
              ) : (
                <div className="divide-y divide-amber-200/45 mt-1">
                  {lateList.map((r, idx) => (
                    <div
                      key={r.key}
                      className="py-2.5 flex items-start justify-between gap-3"
                    >
                      <div className="flex items-start gap-2.5 min-w-0">
                        <span className="font-mono text-[11px] font-medium text-amber-700/80 tabular-nums pt-0.5 w-5 shrink-0">
                          {String(idx + 1).padStart(2, '0')}
                        </span>
                        <div className="min-w-0">
                          <div className="text-[13px] font-medium text-slate-900 leading-snug">
                            {r.employee.fullName}
                          </div>
                          <div className="text-xs text-slate-600 mt-0.5">
                            {r.employee.positionTitle || 'ไม่ระบุตำแหน่ง'}
                            {r.employee.employmentType && (
                              <span className="text-slate-400">
                                {' '}
                                · {r.employee.employmentType}
                              </span>
                            )}
                            {r.remark && (
                              <span className="text-slate-500">
                                {' '}
                                · หมายเหตุ: {r.remark}
                              </span>
                            )}
                          </div>
                        </div>
                      </div>

                      <div className="text-right shrink-0">
                        <div className="font-mono text-xs font-semibold text-amber-800 tabular-nums">
                          {r.firstTime} น.
                        </div>
                        <div className="font-mono text-[11px] text-amber-700 tabular-nums">
                          สาย {r.lateMinutes} นาที
                        </div>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>

            {/* Missing Morning Scan Panel */}
            <div className="clay-ice-panel p-4 flex flex-col">
              <div className="flex items-center justify-between gap-2 pb-3 border-b border-sky-200/70">
                <div className="flex items-center gap-2">
                  <Users className="w-4 h-4 text-orange-600 shrink-0" />
                  <h3 className="font-display text-xs font-semibold text-[#123866]">
                    {isMorning
                      ? `ไม่พบสแกนช่วงเช้า (${missingMorningList.length} คน)`
                      : `สแกนไม่ครบ 1 ครั้ง (${missingMorningList.length} คน)`}
                  </h3>
                </div>
                {missingMorningList.length > 0 && (
                  <button
                    type="button"
                    onClick={onFilterTableMissingMorning}
                    className="text-[11px] font-semibold text-[#1D6EE2] hover:underline whitespace-nowrap"
                  >
                    ดูในตารางหลัก →
                  </button>
                )}
              </div>

              {missingMorningList.length === 0 ? (
                <div className="py-6 text-center text-xs text-slate-500">
                  ไม่พบรายการที่ขาดสแกนช่วงเช้าในวันนี้
                </div>
              ) : (
                <div className="divide-y divide-slate-200/60 mt-1">
                  {missingMorningList.map((r, idx) => (
                    <div
                      key={r.key}
                      className="py-2.5 flex items-start justify-between gap-3"
                    >
                      <div className="flex items-start gap-2.5 min-w-0">
                        <span className="font-mono text-[11px] font-medium text-orange-700/80 tabular-nums pt-0.5 w-5 shrink-0">
                          {String(idx + 1).padStart(2, '0')}
                        </span>
                        <div className="min-w-0">
                          <div className="text-[13px] font-medium text-slate-900 leading-snug">
                            {r.employee.fullName}
                          </div>
                          <div className="text-xs text-slate-600 mt-0.5">
                            {r.employee.positionTitle || 'ไม่ระบุตำแหน่ง'}
                            {r.employee.employmentType && (
                              <span className="text-slate-400">
                                {' '}
                                · {r.employee.employmentType}
                              </span>
                            )}
                            {r.remark && (
                              <span className="text-slate-500">
                                {' '}
                                · หมายเหตุ: {r.remark}
                              </span>
                            )}
                          </div>
                        </div>
                      </div>

                      <div className="text-right shrink-0">
                        <div className="font-mono text-xs font-semibold text-orange-700 tabular-nums">
                          {r.firstTime ?? r.lastTime ?? '—'} น.
                        </div>
                        <div className="text-[11px] text-slate-500">
                          พบเวลาช่วงบ่าย/เย็น
                        </div>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}

        {/* Section 3: Conditional Evening Info Footer (Only shown when evening scans exist) */}
        {summary.hasEveningData ? (
          <div className="pt-4 border-t border-sky-100 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-xs">
            <div className="flex items-center gap-2 flex-wrap text-[#486B94]">
              <span className="font-semibold text-[#1E6EE8]">
                ข้อมูลรอบเย็นเพิ่มเติม:
              </span>
              <span>
                สแกนออกเย็นแล้ว{' '}
                <strong className="font-mono text-[#143254] tabular-nums">
                  {summary.eveningScannedCount}
                </strong>{' '}
                คน
              </span>
              <span aria-hidden="true" className="text-sky-300">
                ·
              </span>
              <span>
                กลับก่อน {rules.workEnd} น.{' '}
                <strong
                  className={`font-mono tabular-nums ${
                    summary.eveningEarlyOutCount > 0
                      ? 'text-amber-700'
                      : 'text-emerald-700'
                  }`}
                >
                  {summary.eveningEarlyOutCount}
                </strong>{' '}
                คน
              </span>
              <span aria-hidden="true" className="text-slate-300">
                ·
              </span>
              <span>
                เข้าเช้าแต่ไม่พบสแกนออกเย็น{' '}
                <strong
                  className={`font-mono tabular-nums ${
                    summary.eveningMissingOutCount > 0
                      ? 'text-orange-700'
                      : 'text-emerald-700'
                  }`}
                >
                  {summary.eveningMissingOutCount}
                </strong>{' '}
                คน
              </span>
            </div>
            <span className="text-[11px] text-slate-400 whitespace-nowrap">
              แสดงคอลัมน์รอบเย็นในตารางหลักแล้ว
            </span>
          </div>
        ) : (
          <div className="pt-3 border-t border-slate-100 text-[11px] text-slate-400">
            ไฟล์นี้ยังไม่มีข้อมูลสแกนรอบเย็น — ระบบซ่อนคอลัมน์รอบเย็นไว้และจะแสดงเพิ่มเติมให้อัตโนมัติเมื่อมีเวลารอบเย็น
          </div>
        )}
      </div>
    </section>
  );
}

interface MemberCardProps {
  member: MatchedAttendanceRecord;
  auditMode: AttendanceRules['auditMode'];
}

function MemberCard({ member, auditMode }: MemberCardProps) {
  const isLate =
    member.status === 'late' || member.status === 'late_and_early_out';
  const isOnTime = member.status === 'on_time';
  const statusColor = isOnTime
    ? 'text-emerald-700'
    : isLate
    ? 'text-amber-700'
    : member.status === 'incomplete_scan'
    ? 'text-orange-700'
    : member.status === 'no_scan'
    ? 'text-rose-700'
    : 'text-slate-400';

  const displayTime =
    auditMode === 'morning' && member.status === 'incomplete_scan'
      ? member.eveningTime ?? member.firstTime ?? '—'
      : member.firstTime ?? '—';

  return (
    <div className="bg-white/95 border border-white rounded-2xl px-3.5 py-2.5 flex items-center justify-between gap-2 shadow-[3px_5px_12px_rgba(37,114,218,0.09),inset_2px_2px_5px_rgba(255,255,255,0.95)]">
      <div className="min-w-0">
        <div className="text-xs font-semibold text-[#123866] truncate">
          {member.employee.fullName}
        </div>
        <div className="text-[11px] text-[#557DA8] truncate">
          {member.employee.positionTitle || 'ไม่ระบุตำแหน่ง'}
        </div>
      </div>
      <div className="text-right shrink-0">
        <div
          className={`font-mono text-[11px] font-semibold tabular-nums ${statusColor}`}
        >
          {displayTime !== '—' ? `${displayTime} น.` : '—'}
        </div>
        <div className={`text-[10px] font-medium ${statusColor}`}>
          {isLate
            ? `สาย ${member.lateMinutes} น.`
            : getStatusLabel(member.status, auditMode)}
        </div>
      </div>
    </div>
  );
}

interface PositionFragmentRowProps {
  pos: AttendanceSummary['byPositionTitle'][number];
  wOnTime: number;
  wLate: number;
  wAbsent: number;
  isExpanded: boolean;
  onToggle: () => void;
  memberList: MatchedAttendanceRecord[];
  auditMode: AttendanceRules['auditMode'];
}

function PositionFragmentRow({
  pos,
  wOnTime,
  wLate,
  wAbsent,
  isExpanded,
  onToggle,
  memberList,
  auditMode,
}: PositionFragmentRowProps) {
  return (
    <>
      <tr
        onClick={onToggle}
        className={`cursor-pointer transition-colors ${
          isExpanded ? 'bg-sky-50/75' : 'hover:bg-sky-50/45'
        }`}
      >
        <td className="py-2.5 pl-4 pr-3 font-medium text-[#123866]">
          <div className="flex items-center gap-2">
            {isExpanded ? (
              <ChevronDown className="w-3.5 h-3.5 text-[#1F74EC] shrink-0" />
            ) : (
              <ChevronRight className="w-3.5 h-3.5 text-sky-400 shrink-0" />
            )}
            <span>{pos.positionTitle}</span>
          </div>
        </td>
        <td className="py-2.5 px-3">
          <div className="flex items-center gap-2">
            <div className="h-1.5 flex-1 bg-slate-100 rounded-full overflow-hidden flex">
              <div
                style={{ width: `${wOnTime}%` }}
                className="bg-emerald-500"
                title={`มาทันเวลา ${pos.onTime} คน`}
              />
              <div
                style={{ width: `${wLate}%` }}
                className="bg-amber-500"
                title={`มาสาย ${pos.late} คน`}
              />
              <div
                style={{ width: `${wAbsent}%` }}
                className="bg-rose-300"
                title={`ไม่มา/ไม่พบสแกน ${pos.absent} คน`}
              />
            </div>
            <span className="font-mono text-[10px] text-slate-500 tabular-nums w-8 text-right">
              {Math.round(wOnTime)}%
            </span>
          </div>
        </td>
        <td className="py-2.5 px-2.5 text-right font-mono tabular-nums text-slate-700 font-medium">
          {pos.total}
        </td>
        <td className="py-2.5 px-2.5 text-right font-mono tabular-nums text-emerald-700 font-semibold">
          {pos.onTime}
        </td>
        <td
          className={`py-2.5 px-2.5 text-right font-mono tabular-nums ${
            pos.late > 0 ? 'text-amber-700 font-semibold' : 'text-slate-300'
          }`}
        >
          {pos.late}
        </td>
        <td
          className={`py-2.5 pl-2.5 pr-4 text-right font-mono tabular-nums ${
            pos.absent > 0 ? 'text-rose-700 font-medium' : 'text-slate-300'
          }`}
        >
          {pos.absent}
        </td>
      </tr>

      {isExpanded && (
        <tr className="bg-slate-50/70">
          <td colSpan={6} className="px-5 py-3.5">
            <div className="text-[11px] font-semibold text-slate-600 mb-2">
              รายชื่อ-สกุลในตำแหน่ง {pos.positionTitle} ({memberList.length} คน)
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">
              {memberList.map((m) => (
                <MemberCard key={m.key} member={m} auditMode={auditMode} />
              ))}
            </div>
          </td>
        </tr>
      )}
    </>
  );
}
