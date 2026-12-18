import { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDownUp,
  Calendar,
  CalendarDays,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  FileDown,
  Filter,
  FolderUp,
  LayoutGrid,
  Rows3,
} from 'lucide-react';
import type {
  AttendanceRules,
  AttendanceSummary,
  MorningRuleSlot,
} from '../types/attendance';
import { formatThaiMonthLabel, type DailyAuditSnapshot } from '../utils/dailyArchive';
import { getMorningSlotMeta } from '../utils/matcher';
import {
  WEEK_OPTIONS,
  getMonthKeyFromDateKey,
  getWeekOfMonthFromDateKey,
  type WeekFilterValue,
} from '../utils/dateCalendar';
import {
  MiniMonthCalendar,
  type CalendarDayMeta,
} from './MiniMonthCalendar';
import type { PublicHoliday } from '../utils/adminSettings';

export interface SeparatedDailyTab {
  dateKey: string;
  rawDate: string;
  thaiDateLabel: string;
  snapshot?: DailyAuditSnapshot;
  inCurrentPdf: boolean;
}

const DAYS_PER_PAGE = 10;
const THAI_SHORT_WEEKDAYS = ['อา.', 'จ.', 'อ.', 'พ.', 'พฤ.', 'ศ.', 'ส.'] as const;

function getThaiShortWeekday(dateKey: string): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateKey);
  if (!m) return '';
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  return THAI_SHORT_WEEKDAYS[d.getUTCDay()] ?? '';
}

interface AuditDateNavigatorProps {
  tabs: SeparatedDailyTab[];
  holidays: PublicHoliday[];
  activeDateKey: string | null;
  activeThaiDateLabel: string;
  activeSummary: AttendanceSummary;
  rules: AttendanceRules;
  isBatchImporting: boolean;
  isAdminLocked?: boolean;
  onSelectMorningSlot: (slot: MorningRuleSlot) => void;
  onUpdateRules: (next: AttendanceRules) => void;
  onBatchUploadPdfs: (files: FileList) => void;
  onSelectTab: (tab: SeparatedDailyTab) => void;
  onOpenSetup: () => void;
  onSaveCurrentDay: () => void;
  onExportCsv: () => void;
}

export function AuditDateNavigator({
  tabs,
  holidays,
  activeDateKey,
  activeThaiDateLabel,
  activeSummary,
  rules,
  isBatchImporting,
  isAdminLocked = false,
  onSelectMorningSlot,
  onUpdateRules,
  onBatchUploadPdfs,
  onSelectTab,
  onOpenSetup,
  onSaveCurrentDay,
  onExportCsv,
}: AuditDateNavigatorProps) {
  const quickMultiPdfRef = useRef<HTMLInputElement>(null);
  const activeSlotMeta = getMorningSlotMeta(rules, rules.activeMorningSlot);

  const availableMonths = useMemo(() => {
    const counts = new Map<string, number>();
    for (const t of tabs) {
      const mk = getMonthKeyFromDateKey(t.dateKey);
      counts.set(mk, (counts.get(mk) ?? 0) + 1);
    }
    return Array.from(counts.entries())
      .map(([monthKey, count]) => ({ monthKey, count }))
      .sort((a, b) => b.monthKey.localeCompare(a.monthKey));
  }, [tabs]);

  const activeMonthKey = activeDateKey
    ? getMonthKeyFromDateKey(activeDateKey)
    : availableMonths[0]?.monthKey ?? '';

  const [selectedMonth, setSelectedMonth] = useState<string>('all');
  const [selectedWeek, setSelectedWeek] = useState<WeekFilterValue>('all');
  const [calendarOpen, setCalendarOpen] = useState(false);
  const [calendarMonth, setCalendarMonth] = useState<string>(activeMonthKey);
  const [dayPage, setDayPage] = useState<number>(0);
  const [showAllDaysGrid, setShowAllDaysGrid] = useState<boolean>(false);
  const [sortNewestFirst, setSortNewestFirst] = useState<boolean>(true);
  const activeDayCardRef = useRef<HTMLButtonElement>(null);

  // Keep calendar month synced when active date changes
  useEffect(() => {
    if (activeMonthKey) {
      setCalendarMonth(activeMonthKey);
    }
  }, [activeMonthKey]);

  // Reset selectedMonth if that month no longer exists
  const effectiveSelectedMonth = useMemo(() => {
    if (selectedMonth === 'all') return 'all';
    const exists = availableMonths.some((m) => m.monthKey === selectedMonth);
    return exists ? selectedMonth : 'all';
  }, [availableMonths, selectedMonth]);

  // Tabs filtered by selected month
  const monthFilteredTabs = useMemo(() => {
    if (effectiveSelectedMonth === 'all') return tabs;
    return tabs.filter(
      (t) => getMonthKeyFromDateKey(t.dateKey) === effectiveSelectedMonth
    );
  }, [effectiveSelectedMonth, tabs]);

  // Count how many recorded days fall in each week of the filtered month(s)
  const weekCounts = useMemo(() => {
    const map: Record<1 | 2 | 3 | 4 | 5, number> = {
      1: 0,
      2: 0,
      3: 0,
      4: 0,
      5: 0,
    };
    for (const t of monthFilteredTabs) {
      const w = getWeekOfMonthFromDateKey(t.dateKey);
      map[w]++;
    }
    return map;
  }, [monthFilteredTabs]);

  // Final tabs filtered by selected month AND selected week
  const visibleTabs = useMemo(() => {
    if (selectedWeek === 'all') return monthFilteredTabs;
    return monthFilteredTabs.filter(
      (t) => getWeekOfMonthFromDateKey(t.dateKey) === selectedWeek
    );
  }, [monthFilteredTabs, selectedWeek]);

  // Display order for the multi-day grid (newest first by default for fast daily access)
  const orderedVisibleTabs = useMemo(() => {
    if (!sortNewestFirst) return visibleTabs;
    return [...visibleTabs].reverse();
  }, [sortNewestFirst, visibleTabs]);

  const totalDayPages = Math.max(
    1,
    Math.ceil(orderedVisibleTabs.length / DAYS_PER_PAGE)
  );
  const safeDayPage = Math.min(dayPage, totalDayPages - 1);

  // Automatically jump to the page containing the active day whenever filters/date/sort change
  useEffect(() => {
    if (!activeDateKey) {
      setDayPage(0);
      return;
    }
    const idx = orderedVisibleTabs.findIndex(
      (t) => t.dateKey === activeDateKey
    );
    if (idx >= 0) {
      setDayPage(Math.floor(idx / DAYS_PER_PAGE));
    } else {
      setDayPage(0);
    }
  }, [activeDateKey, orderedVisibleTabs]);

  // Smoothly scroll active day into view when expanded grid mode is open
  useEffect(() => {
    if (showAllDaysGrid && activeDayCardRef.current) {
      activeDayCardRef.current.scrollIntoView({
        block: 'nearest',
        behavior: 'smooth',
      });
    }
  }, [activeDateKey, showAllDaysGrid]);

  const displayedGridTabs = useMemo(() => {
    if (showAllDaysGrid || orderedVisibleTabs.length <= DAYS_PER_PAGE) {
      return orderedVisibleTabs;
    }
    const start = safeDayPage * DAYS_PER_PAGE;
    return orderedVisibleTabs.slice(start, start + DAYS_PER_PAGE);
  }, [orderedVisibleTabs, safeDayPage, showAllDaysGrid]);

  const pageRangeStart =
    orderedVisibleTabs.length === 0
      ? 0
      : showAllDaysGrid
      ? 1
      : safeDayPage * DAYS_PER_PAGE + 1;
  const pageRangeEnd = showAllDaysGrid
    ? orderedVisibleTabs.length
    : Math.min(
        orderedVisibleTabs.length,
        (safeDayPage + 1) * DAYS_PER_PAGE
      );

  // Build metadata map for MiniMonthCalendar
  const dayMetaByDateKey = useMemo(() => {
    const map = new Map<string, CalendarDayMeta>();
    for (const t of tabs) {
      const isActive = activeDateKey === t.dateKey;
      const onTimeCount = isActive
        ? activeSummary.onTime
        : t.snapshot?.onTime ?? 0;
      const lateCount = isActive
        ? activeSummary.late
        : t.snapshot?.late ?? 0;
      const missingCount = isActive
        ? activeSummary.incompleteScan + activeSummary.noScan
        : (t.snapshot?.incompleteScan ?? 0) + (t.snapshot?.noScan ?? 0);
      map.set(t.dateKey, {
        dateKey: t.dateKey,
        thaiDateLabel: t.thaiDateLabel,
        lateCount,
        missingCount,
        onTimeCount,
      });
    }
    return map;
  }, [activeDateKey, activeSummary, tabs]);

  const tabByDateKey = useMemo(
    () => new Map(tabs.map((t) => [t.dateKey, t])),
    [tabs]
  );

  // Prev / Next stepping within visibleTabs (or all tabs if active is outside filter)
  const stepList = visibleTabs.length > 0 ? visibleTabs : tabs;
  const activeStepIndex = stepList.findIndex(
    (t) => t.dateKey === activeDateKey
  );
  const prevTab = activeStepIndex > 0 ? stepList[activeStepIndex - 1] : null;
  const nextTab =
    activeStepIndex >= 0 && activeStepIndex < stepList.length - 1
      ? stepList[activeStepIndex + 1]
      : null;

  const handleSelectMonthChange = (nextMonth: string) => {
    setSelectedMonth(nextMonth);
    setSelectedWeek('all');
    if (nextMonth !== 'all') {
      setCalendarMonth(nextMonth);
      // Auto-jump to first/latest recorded day in that month if current active day isn't in it
      if (!activeDateKey || getMonthKeyFromDateKey(activeDateKey) !== nextMonth) {
        const inMonth = tabs.filter(
          (t) => getMonthKeyFromDateKey(t.dateKey) === nextMonth
        );
        if (inMonth.length > 0) {
          onSelectTab(inMonth[inMonth.length - 1]);
        }
      }
    }
  };

  const handleSelectWeekChange = (nextWeek: WeekFilterValue) => {
    setSelectedWeek(nextWeek);
    if (nextWeek !== 'all') {
      const inWeek = monthFilteredTabs.filter(
        (t) => getWeekOfMonthFromDateKey(t.dateKey) === nextWeek
      );
      if (
        inWeek.length > 0 &&
        (!activeDateKey || !inWeek.some((t) => t.dateKey === activeDateKey))
      ) {
        onSelectTab(inWeek[0]);
      }
    }
  };

  const handleJumpDateKey = (dateKey: string) => {
    const target = tabByDateKey.get(dateKey);
    if (!target) return;
    onSelectTab(target);
    const targetMonth = getMonthKeyFromDateKey(dateKey);
    if (
      effectiveSelectedMonth !== 'all' &&
      effectiveSelectedMonth !== targetMonth
    ) {
      setSelectedMonth(targetMonth);
      setSelectedWeek('all');
    } else if (
      selectedWeek !== 'all' &&
      getWeekOfMonthFromDateKey(dateKey) !== selectedWeek
    ) {
      setSelectedWeek(getWeekOfMonthFromDateKey(dateKey));
    }
    setCalendarMonth(targetMonth);
  };

  return (
    <section
      aria-label="เลือกดูข้อมูลแยกรายวัน"
      className="clay-card p-5 space-y-3.5"
    >
      {/* Row 1: Title + Dual Morning Format Switch + Audit Mode + Quick PDF Import */}
      <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <div className="flex items-center gap-2 text-xs flex-wrap">
          <CalendarDays className="w-4 h-4 text-[#237CF0] shrink-0" />
          <span className="font-display font-semibold text-[#123866]">
            นำทางข้อมูลรายวัน ({tabs.length} วันทำการ)
          </span>
          <span className="text-sky-300 hidden sm:inline">·</span>
          <span className="text-[#547CA8] hidden sm:inline">
            เลือกเดือน สัปดาห์ Dropdown หรือปฏิทินเพื่อกระโดดไปวันที่ต้องการในคลิกเดียว
          </span>
        </div>

        <div className="flex items-center gap-2 flex-wrap">
          {/* Quick Dual Morning Time Format Switch (Admin 08:30 / 08:40) */}
          <div
            role="group"
            aria-label="เลือกรูปแบบเวลาเข้างานตอนเช้า"
            className="inline-flex items-center gap-1 p-1 clay-track"
          >
            <button
              type="button"
              onClick={() => onSelectMorningSlot('primary')}
              className={`px-3 py-1 text-xs font-mono tabular-nums transition-all whitespace-nowrap ${
                rules.activeMorningSlot === 'primary'
                  ? 'clay-tab-active font-semibold'
                  : 'text-[#315D8D] hover:text-[#123866]'
              }`}
            >
              แบบที่ 1 · {rules.morningStartPrimary} น.
            </button>
            <button
              type="button"
              onClick={() => onSelectMorningSlot('secondary')}
              className={`px-3 py-1 text-xs font-mono tabular-nums transition-all whitespace-nowrap ${
                rules.activeMorningSlot === 'secondary'
                  ? 'clay-tab-active font-semibold'
                  : 'text-[#315D8D] hover:text-[#123866]'
              }`}
            >
              แบบที่ 2 · {rules.morningStartSecondary} น.
            </button>
          </div>

          {/* Quick Audit Mode Segmented Switch */}
          <div className="inline-flex items-center gap-1 p-1 clay-track">
            <button
              type="button"
              onClick={() => onUpdateRules({ ...rules, auditMode: 'morning' })}
              className={`px-3 py-1 text-xs font-medium transition-all whitespace-nowrap ${
                rules.auditMode === 'morning'
                  ? 'clay-tab-active font-semibold'
                  : 'text-[#426A99] hover:text-[#154A9B]'
              }`}
            >
              ตรวจเวลาตอนเช้า
            </button>
            <button
              type="button"
              onClick={() => onUpdateRules({ ...rules, auditMode: 'full_day' })}
              className={`px-3 py-1 text-xs font-medium transition-all whitespace-nowrap ${
                rules.auditMode === 'full_day'
                  ? 'clay-tab-active font-semibold'
                  : 'text-[#426A99] hover:text-[#154A9B]'
              }`}
            >
              ตรวจครบวัน
            </button>
          </div>

          <label
            className={`clay-btn-emerald inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold whitespace-nowrap shrink-0 cursor-pointer select-none ${
              isBatchImporting ? 'opacity-60 pointer-events-none' : ''
            }`}
          >
            <input
              ref={quickMultiPdfRef}
              type="file"
              accept=".pdf,application/pdf"
              multiple
              disabled={isBatchImporting}
              className="sr-only"
              onChange={(e) => {
                if (e.target.files && e.target.files.length > 0) {
                  onBatchUploadPdfs(e.target.files);
                }
                e.target.value = '';
              }}
            />
            <FolderUp className="w-3.5 h-3.5" />
            <span>
              {isBatchImporting ? 'กำลังนำเข้า...' : '+ เพิ่มไฟล์ PDF วันอื่น'}
            </span>
          </label>
        </div>
      </div>

      {/* Row 2: Month Selector + Quick Date Dropdown + Prev/Next + Calendar Popover Toggle */}
      <div className="clay-ice-panel p-3 flex flex-col xl:flex-row xl:items-center xl:justify-between gap-2.5">
        <div className="flex flex-wrap items-center gap-2">
          {/* Month Dropdown */}
          <div className="flex items-center gap-1.5">
            <label
              htmlFor="audit-month-select"
              className="text-[11px] font-semibold text-[#23548E] whitespace-nowrap"
            >
              เดือน:
            </label>
            <select
              id="audit-month-select"
              aria-label="เลือกเดือน"
              value={effectiveSelectedMonth}
              onChange={(e) => handleSelectMonthChange(e.target.value)}
              className="clay-input px-3 py-1.5 text-xs font-medium min-w-[165px]"
            >
              <option value="all">ทุกเดือน ({tabs.length} วัน)</option>
              {availableMonths.map((m) => (
                <option key={m.monthKey} value={m.monthKey}>
                  {formatThaiMonthLabel(m.monthKey)} ({m.count} วัน)
                </option>
              ))}
            </select>
          </div>

          {/* Quick Jump Date Dropdown */}
          <div className="flex items-center gap-1.5 flex-1 sm:flex-none">
            <label
              htmlFor="audit-date-jump"
              className="text-[11px] font-semibold text-[#23548E] whitespace-nowrap"
            >
              กระโดดไปวันที่:
            </label>
            <select
              id="audit-date-jump"
              aria-label="เลือกวันที่แบบ Dropdown"
              value={activeDateKey ?? ''}
              onChange={(e) => handleJumpDateKey(e.target.value)}
              className="clay-input px-3 py-1.5 text-xs font-mono tabular-nums min-w-[215px]"
            >
              {visibleTabs.length === 0 ? (
                <option value="">ไม่มีข้อมูลในช่วงที่เลือก</option>
              ) : (
                visibleTabs.map((t) => {
                  const isAct = activeDateKey === t.dateKey;
                  const late = isAct ? activeSummary.late : t.snapshot?.late ?? 0;
                  const miss = isAct
                    ? activeSummary.incompleteScan + activeSummary.noScan
                    : (t.snapshot?.incompleteScan ?? 0) +
                      (t.snapshot?.noScan ?? 0);
                  return (
                    <option key={t.dateKey} value={t.dateKey}>
                      {t.thaiDateLabel} — สาย {late} · ไม่พบสแกน {miss}
                    </option>
                  );
                })
              )}
            </select>
          </div>

          {/* Prev / Next Day Quick Stepper */}
          <div className="inline-flex items-center gap-1">
            <button
              type="button"
              disabled={!prevTab}
              onClick={() => prevTab && onSelectTab(prevTab)}
              title={
                prevTab
                  ? `วันก่อนหน้า (${prevTab.thaiDateLabel})`
                  : 'อยู่ที่วันแรกแล้ว'
              }
              className="clay-btn-secondary inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold disabled:opacity-40"
            >
              <ChevronLeft className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">ก่อนหน้า</span>
            </button>
            <button
              type="button"
              disabled={!nextTab}
              onClick={() => nextTab && onSelectTab(nextTab)}
              title={
                nextTab
                  ? `วันถัดไป (${nextTab.thaiDateLabel})`
                  : 'อยู่ที่วันล่าสุดแล้ว'
              }
              className="clay-btn-secondary inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold disabled:opacity-40"
            >
              <span className="hidden sm:inline">ถัดไป</span>
              <ChevronRight className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>

        {/* Toggle Mini Month Calendar */}
        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() => setCalendarOpen((v) => !v)}
            className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold whitespace-nowrap ${
              calendarOpen ? 'clay-btn-primary' : 'clay-btn-yellow'
            }`}
          >
            <Calendar className="w-3.5 h-3.5" />
            <span>{calendarOpen ? 'ซ่อนปฏิทินเดือน' : 'เปิดปฏิทินเลือกวัน'}</span>
          </button>
        </div>
      </div>

      {/* Row 3: Week Filter Bar */}
      <div className="flex flex-wrap items-center gap-2">
        <div className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-[#2B588C]">
          <Filter className="w-3.5 h-3.5 text-[#1D6FEB]" />
          <span>กรองตามสัปดาห์:</span>
        </div>

        <div
          role="group"
          aria-label="กรองตามสัปดาห์ของเดือน"
          className="inline-flex flex-wrap items-center gap-1 p-1 clay-track"
        >
          <button
            type="button"
            onClick={() => handleSelectWeekChange('all')}
            className={`px-2.5 py-1 text-xs font-medium transition-all whitespace-nowrap ${
              selectedWeek === 'all'
                ? 'clay-tab-active font-semibold'
                : 'text-[#315D8D] hover:text-[#123866]'
            }`}
          >
            ทุกสัปดาห์ ({monthFilteredTabs.length})
          </button>

          {WEEK_OPTIONS.map((w) => {
            const count = weekCounts[w.value];
            const isSelected = selectedWeek === w.value;
            return (
              <button
                key={w.value}
                type="button"
                disabled={count === 0}
                onClick={() => handleSelectWeekChange(w.value)}
                className={`px-2.5 py-1 text-xs font-mono tabular-nums transition-all whitespace-nowrap disabled:opacity-40 disabled:cursor-not-allowed ${
                  isSelected
                    ? 'clay-tab-active font-semibold'
                    : 'text-[#315D8D] hover:text-[#123866]'
                }`}
              >
                {w.shortLabel} · {count}
              </button>
            );
          })}
        </div>
      </div>

      {/* Row 4: Expandable Interactive Mini Month Calendar */}
      {calendarOpen && calendarMonth && (
        <MiniMonthCalendar
          monthKey={calendarMonth}
          availableMonths={availableMonths.map((m) => m.monthKey)}
          dayMetaByDateKey={dayMetaByDateKey}
          holidays={holidays}
          activeDateKey={activeDateKey}
          highlightedWeek={selectedWeek}
          onChangeMonth={setCalendarMonth}
          onSelectDateKey={(dk) => {
            handleJumpDateKey(dk);
            setCalendarOpen(false);
          }}
          onClose={() => setCalendarOpen(false)}
        />
      )}

      {/* Row 5: Filtered Multi-Day Responsive Grid (No awkward horizontal scrolling) */}
      {visibleTabs.length === 0 ? (
        <div className="rounded-2xl border-2 border-dashed border-[#99C8FA] bg-[#F4F9FF] px-4 py-3 text-xs text-[#4C7098] flex items-center justify-between gap-2">
          <span>ไม่พบวันที่มีข้อมูลในสัปดาห์ที่เลือก</span>
          <button
            type="button"
            onClick={() => setSelectedWeek('all')}
            className="text-[#1D6FEB] font-semibold hover:underline"
          >
            แสดงทุกสัปดาห์
          </button>
        </div>
      ) : (
        <div className="space-y-2.5">
          {/* Compact Multi-Day Controls Bar (shown when there is more than 1 day) */}
          {orderedVisibleTabs.length > 1 && (
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-[#315D8D]">
              <div className="flex items-center gap-2 flex-wrap">
                <span className="font-mono tabular-nums text-[#234B7A] font-semibold">
                  แสดงวันที่ {pageRangeStart}–{pageRangeEnd} จาก{' '}
                  {orderedVisibleTabs.length} วัน
                </span>
                <span aria-hidden="true" className="text-sky-300">
                  ·
                </span>
                <button
                  type="button"
                  onClick={() => setSortNewestFirst((v) => !v)}
                  className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#1D6FEB] hover:text-[#1249A6] hover:underline whitespace-nowrap"
                >
                  <ArrowDownUp className="w-3 h-3" />
                  <span>
                    {sortNewestFirst ? 'เรียง: ล่าสุดก่อน' : 'เรียง: เก่าไปใหม่'}
                  </span>
                </button>
              </div>

              {orderedVisibleTabs.length > DAYS_PER_PAGE && (
                <div className="flex items-center gap-2 flex-wrap">
                  {!showAllDaysGrid && (
                    <div className="inline-flex items-center gap-1">
                      <button
                        type="button"
                        disabled={safeDayPage <= 0}
                        onClick={() => setDayPage((p) => Math.max(0, p - 1))}
                        aria-label="ชุดวันก่อนหน้า"
                        className="clay-btn-secondary inline-flex items-center gap-0.5 px-2 py-1 text-[11px] font-semibold disabled:opacity-40 whitespace-nowrap"
                      >
                        <ChevronLeft className="w-3.5 h-3.5" />
                        <span>ก่อนหน้า</span>
                      </button>
                      <span className="px-2 text-[11px] font-mono tabular-nums font-semibold text-[#123866] whitespace-nowrap">
                        หน้า {safeDayPage + 1} / {totalDayPages}
                      </span>
                      <button
                        type="button"
                        disabled={safeDayPage >= totalDayPages - 1}
                        onClick={() =>
                          setDayPage((p) =>
                            Math.min(totalDayPages - 1, p + 1)
                          )
                        }
                        aria-label="ชุดวันถัดไป"
                        className="clay-btn-secondary inline-flex items-center gap-0.5 px-2 py-1 text-[11px] font-semibold disabled:opacity-40 whitespace-nowrap"
                      >
                        <span>ถัดไป</span>
                        <ChevronRight className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  )}

                  <button
                    type="button"
                    onClick={() => setShowAllDaysGrid((v) => !v)}
                    className="clay-btn-secondary inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-semibold whitespace-nowrap"
                  >
                    {showAllDaysGrid ? (
                      <>
                        <Rows3 className="w-3.5 h-3.5 text-[#1D6FEB]" />
                        <span>ย่อเป็นหน้าละ {DAYS_PER_PAGE} วัน</span>
                      </>
                    ) : (
                      <>
                        <LayoutGrid className="w-3.5 h-3.5 text-[#1D6FEB]" />
                        <span>ดูทั้งหมด ({orderedVisibleTabs.length} วัน)</span>
                      </>
                    )}
                  </button>
                </div>
              )}
            </div>
          )}

          {/* Responsive 5-Column Work-Week Grid (vertical wheel scroll when expanded) */}
          <div
            className={`grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5 gap-2.5 pt-0.5 pb-1 ${
              showAllDaysGrid && orderedVisibleTabs.length > DAYS_PER_PAGE
                ? 'max-h-[296px] overflow-y-auto pr-1'
                : ''
            }`}
          >
            {displayedGridTabs.map((tab) => {
              const isActive = activeDateKey === tab.dateKey;
              const weekdayLabel = getThaiShortWeekday(tab.dateKey);
              const lateNum = isActive
                ? activeSummary.late
                : tab.snapshot?.late ?? 0;
              const missingMorningNum = isActive
                ? activeSummary.incompleteScan
                : tab.snapshot?.incompleteScan ?? 0;
              const blankTimeNum = isActive
                ? activeSummary.noScan
                : tab.snapshot?.noScan ?? 0;

              return (
                <button
                  key={tab.dateKey}
                  ref={isActive ? activeDayCardRef : undefined}
                  type="button"
                  aria-pressed={isActive}
                  title="ไม่มีสแกนเช้า = พบเฉพาะเวลาบ่าย/เย็น · ช่องเวลาว่าง = มีชื่อใน PDF แต่ไม่มีเวลาสแกน (ลา/ไปราชการ/ลืมสแกน)"
                  onClick={() => onSelectTab(tab)}
                  className={`w-full text-left px-3.5 py-2.5 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#1D6FEB] ${
                    isActive
                      ? 'clay-subcard-active text-[#123866]'
                      : 'clay-subcard text-[#385E8A]'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-mono text-xs font-semibold tabular-nums truncate">
                      {weekdayLabel ? `${weekdayLabel} ` : ''}
                      {tab.thaiDateLabel}
                    </span>
                    {isActive && (
                      <span className="text-[11px] font-semibold text-emerald-700 whitespace-nowrap shrink-0">
                        กำลังดู
                      </span>
                    )}
                  </div>

                  <div className="mt-2 pt-1.5 border-t border-sky-200/80 grid grid-cols-3 gap-1">
                    <div className="min-w-0">
                      <div className="text-[10px] text-[#5A80AA] whitespace-nowrap truncate">
                        สาย
                      </div>
                      <div
                        className={`font-mono text-xs font-bold tabular-nums ${
                          lateNum > 0 ? 'text-amber-700' : 'text-[#4C7098]'
                        }`}
                      >
                        {lateNum}
                      </div>
                    </div>

                    <div className="min-w-0">
                      <div className="text-[10px] text-[#5A80AA] whitespace-nowrap truncate">
                        {rules.auditMode === 'morning'
                          ? 'ไม่สแกนเช้า'
                          : 'สแกนไม่ครบ'}
                      </div>
                      <div
                        className={`font-mono text-xs font-bold tabular-nums ${
                          missingMorningNum > 0
                            ? 'text-orange-600'
                            : 'text-[#4C7098]'
                        }`}
                      >
                        {missingMorningNum}
                      </div>
                    </div>

                    <div className="min-w-0">
                      <div className="text-[10px] text-[#5A80AA] whitespace-nowrap truncate">
                        เวลาว่าง
                      </div>
                      <div
                        className={`font-mono text-xs font-bold tabular-nums ${
                          blankTimeNum > 0 ? 'text-rose-600' : 'text-[#4C7098]'
                        }`}
                      >
                        {blankTimeNum}
                      </div>
                    </div>
                  </div>
                </button>
              );
            })}
          </div>
        </div>
      )}

      {/* Brief definition line */}
      <div className="text-[11px] text-[#557DA8] leading-relaxed">
        <strong className="font-semibold text-[#234B7A]">คำอธิบาย:</strong>{' '}
        <span>
          {rules.auditMode === 'morning'
            ? 'ไม่มีสแกนเช้า = มีเวลาเฉพาะช่วงบ่าย/เย็น'
            : 'สแกนไม่ครบ = พบเวลาสแกนเพียง 1 ครั้งในวันนั้น'}
        </span>
        <span className="mx-1.5 text-sky-300">·</span>
        <span>
          ช่องเวลาว่าง = มีชื่อใน PDF แต่ไม่มีเวลาสแกน (ลา/ไปราชการ/ลืมสแกน)
        </span>
      </div>

      {/* Contextual Rule & Quick Save Strip */}
      <div className="pt-3 border-t-2 border-[#B9DAFC] flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-xs text-[#315D8D]">
        <div className="flex items-center gap-2 flex-wrap">
          <span>เกณฑ์กำลังแสดงผล:</span>
          <strong className="font-mono text-[#123866] tabular-nums">
            {rules.enableFlexGovernmentHours
              ? rules.auditMode === 'morning'
                ? 'เหลื่อมเวลา (เข้าเช้าไม่เกิน 09:30 น.)'
                : 'เหลื่อมเวลา (07:30 / 08:30 / 09:30)'
              : rules.auditMode === 'morning'
              ? `${activeSlotMeta.label} (${activeSlotMeta.time} น.) · 2 รูปแบบแอดมิน: ${rules.morningStartPrimary} / ${rules.morningStartSecondary} น.`
              : `${activeSlotMeta.label} (${activeSlotMeta.time} – ${rules.workEnd} น.)`}
          </strong>
          {rules.lateGraceMinutes > 0 && (
            <>
              <span aria-hidden="true">·</span>
              <span>ผ่อนผันสาย {rules.lateGraceMinutes} น.</span>
            </>
          )}
          {!isAdminLocked && (
            <>
              <span aria-hidden="true">·</span>
              <button
                type="button"
                onClick={onOpenSetup}
                className="text-[#1F74EC] hover:underline font-semibold"
              >
                ตั้งค่าเวลาเข้างาน 2 รูปแบบ
              </button>
            </>
          )}
        </div>

        <div className="flex items-center gap-3 flex-wrap">
          <button
            type="button"
            onClick={onSaveCurrentDay}
            className="clay-btn-emerald inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold whitespace-nowrap"
          >
            <CheckCircle2 className="w-3.5 h-3.5" />
            <span>บันทึกยอดวัน {activeThaiDateLabel}</span>
          </button>

          <button
            type="button"
            onClick={onExportCsv}
            className="clay-btn-secondary inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold whitespace-nowrap"
          >
            <FileDown className="w-3.5 h-3.5" />
            <span>CSV 2 รูปแบบ</span>
          </button>
        </div>
      </div>
    </section>
  );
}
