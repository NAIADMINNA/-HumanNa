import { useMemo, useRef, useState } from 'react';
import {
  Activity,
  AlertTriangle,
  Calendar,
  CalendarDays,
  CheckCircle2,
  Clock,
  Download,
  ExternalLink,
  Filter,
  FolderUp,
  Lock,
  Printer,
  Search,
  Trash2,
  User,
  Users,
} from 'lucide-react';
import type {
  AttendanceRules,
  AttendanceStatus,
  AuditMode,
  MorningRuleSlot,
} from '../types/attendance';
import {
  compareEmploymentTypes,
  compareMonthlyRollups,
  computeMonthlyRollups,
  formatThaiMonthLabel,
  type DailyAuditSnapshot,
  type EmployeeMonthlyRollup,
} from '../utils/dailyArchive';
import {
  exportMonthlyReportToExcel,
  exportSingleDaySnapshotToExcel,
} from '../utils/exporter';
import { getMorningSlotMeta } from '../utils/matcher';
import {
  WEEK_OPTIONS,
  formatWeekFilterLabel,
  getWeekOfMonthFromDateKey,
  type WeekFilterValue,
} from '../utils/dateCalendar';
import type { LateAlertConfig, PublicHoliday } from '../utils/adminSettings';
import {
  MiniMonthCalendar,
  type CalendarDayMeta,
} from './MiniMonthCalendar';
import { detectLatePatterns } from '../utils/patternDetector';
import {
  computeFiscalLeaveSummaries,
  exportFiscalLeaveSummaryToExcel,
  filterSnapshotsByFiscalPeriod,
  formatFiscalPeriodLabel,
  getAvailableFiscalYears,
  getFiscalRound,
  type FiscalEvaluationPeriod,
} from '../utils/fiscalLeaveSummary';
import type { IndividualProfileTarget } from './IndividualAttendanceProfileModal';

interface DailyMonthlyDashboardProps {
  snapshots: DailyAuditSnapshot[];
  primarySnapshots: DailyAuditSnapshot[];
  secondarySnapshots: DailyAuditSnapshot[];
  holidays: PublicHoliday[];
  lateAlertConfig: LateAlertConfig;
  isAdminLocked: boolean;
  rules: AttendanceRules;
  onSelectMorningSlot: (slot: MorningRuleSlot) => void;
  auditMode: AuditMode;
  activeDateKey: string | null;
  masterExcelFileName: string;
  masterEmployeeCount: number;
  isBatchImporting: boolean;
  onBatchUploadPdfs: (files: FileList) => void;
  onOpenDaySnapshot: (snapshot: DailyAuditSnapshot) => void;
  onDeleteDaySnapshot: (dateKey: string) => void;
  onDeleteAllSnapshots: (scope?: { dateKeys: string[]; label: string }) => void;
  onSaveCurrentDay: () => void;
  onPrintMonthlyReport: (args: {
    periodTitle: string;
    primarySnapshots: DailyAuditSnapshot[];
    primaryRollups: EmployeeMonthlyRollup[];
    secondarySnapshots: DailyAuditSnapshot[];
    secondaryRollups: EmployeeMonthlyRollup[];
  }) => void;
  onOpenEmployeeProfile: (target: IndividualProfileTarget) => void;
  onOpenSetup: () => void;
  canSaveCurrentDay: boolean;
  currentDayLabel: string;
}

type TableViewMode = 'summary' | 'matrix' | 'fiscal_leave';
type PersonFilter =
  | 'all'
  | 'alert_late'
  | 'pattern_risk'
  | 'has_late'
  | 'has_absent'
  | 'perfect';

function getAbsentDays(emp: EmployeeMonthlyRollup): number {
  return emp.incompleteScanCount + emp.noScanCount + emp.notInPdfCount;
}

function renderMatrixCell(
  cell: {
    status: AttendanceStatus;
    firstTime: string | null;
    lastTime: string | null;
    lateMinutes: number;
    remark: string;
  },
  auditMode: AuditMode
) {
  const isMorning = auditMode === 'morning';
  if (cell.status === 'on_time') {
    return (
      <span
        className="text-emerald-700 font-mono text-xs font-medium tabular-nums"
        title={
          isMorning
            ? `มาทันเวลา ${cell.firstTime ?? '—'} น.`
            : `เข้า ${cell.firstTime ?? '—'} ออก ${cell.lastTime ?? '—'}`
        }
      >
        {cell.firstTime ?? 'ทันเวลา'}
      </span>
    );
  }
  if (cell.status === 'late' || cell.status === 'late_and_early_out') {
    return (
      <div
        className="leading-tight"
        title={`เข้า ${cell.firstTime ?? '—'} น. (สาย ${cell.lateMinutes} นาที)`}
      >
        <div className="text-amber-700 font-mono text-xs font-semibold tabular-nums">
          สาย {cell.lateMinutes} น.
        </div>
        {cell.firstTime && (
          <div className="text-[10px] font-mono text-slate-400 tabular-nums">
            {cell.firstTime}
          </div>
        )}
      </div>
    );
  }
  if (cell.status === 'early_out') {
    return <span className="text-amber-700 text-xs">กลับก่อน</span>;
  }
  if (cell.status === 'incomplete_scan') {
    return (
      <span
        className="text-orange-700 text-xs font-medium"
        title={
          cell.remark ||
          (isMorning
            ? `ไม่พบสแกนเช้า (พบเวลา ${cell.firstTime ?? cell.lastTime ?? ''} น.)`
            : `สแกนไม่ครบ (${cell.firstTime ?? cell.lastTime ?? ''})`)
        }
      >
        {cell.remark || 'ไม่มีเช้า'}
      </span>
    );
  }
  if (cell.status === 'no_scan') {
    return (
      <span
        className={
          cell.remark
            ? 'text-slate-700 text-xs font-medium'
            : 'text-rose-700 text-xs font-medium'
        }
        title={cell.remark || 'ไม่พบเวลาสแกนใน PDF'}
      >
        {cell.remark || 'ไม่มา'}
      </span>
    );
  }
  return (
    <span className="text-slate-400 text-xs" title="ไม่มีชื่อในไฟล์ PDF">
      ไม่มีใน PDF
    </span>
  );
}

export function DailyMonthlyDashboard({
  snapshots,
  primarySnapshots,
  secondarySnapshots,
  holidays,
  lateAlertConfig,
  isAdminLocked,
  rules,
  onSelectMorningSlot,
  auditMode,
  activeDateKey,
  masterExcelFileName,
  masterEmployeeCount,
  isBatchImporting,
  onBatchUploadPdfs,
  onOpenDaySnapshot,
  onDeleteDaySnapshot,
  onDeleteAllSnapshots,
  onSaveCurrentDay,
  onPrintMonthlyReport,
  onOpenEmployeeProfile,
  onOpenSetup,
  canSaveCurrentDay,
  currentDayLabel,
}: DailyMonthlyDashboardProps) {
  const isMorning = auditMode === 'morning';
  const m1 = getMorningSlotMeta(rules, 'primary');
  const m2 = getMorningSlotMeta(rules, 'secondary');
  const activeMeta = getMorningSlotMeta(rules, rules.activeMorningSlot);
  const batchInputRef = useRef<HTMLInputElement>(null);

  const availableMonths = useMemo(() => {
    const set = new Set(snapshots.map((s) => s.monthKey));
    return Array.from(set).sort().reverse();
  }, [snapshots]);

  const availableFiscalYears = useMemo(
    () => getAvailableFiscalYears(primarySnapshots),
    [primarySnapshots]
  );

  const [selectedMonth, setSelectedMonth] = useState<string>('all');
  const [selectedWeek, setSelectedWeek] = useState<WeekFilterValue>('all');
  const [calendarOpen, setCalendarOpen] = useState(false);
  const [calendarMonth, setCalendarMonth] = useState<string>(
    () => availableMonths[0] ?? ''
  );
  const [tableView, setTableView] = useState<TableViewMode>('summary');
  const [fiscalPeriod, setFiscalPeriod] = useState<FiscalEvaluationPeriod>(() => {
    const latestSnap = primarySnapshots[primarySnapshots.length - 1];
    return latestSnap ? getFiscalRound(latestSnap.dateKey) : 'round1';
  });
  const [selectedFiscalYear, setSelectedFiscalYear] = useState<number>(
    () => availableFiscalYears[0] ?? new Date().getFullYear() + 543
  );
  const [personFilter, setPersonFilter] = useState<PersonFilter>('all');
  const [showAllPatterns, setShowAllPatterns] = useState(false);
  const [typeFilter, setTypeFilter] = useState<string>('all');
  const [positionFilter, setPositionFilter] = useState<string>('all');
  const [searchQuery, setSearchQuery] = useState('');

  const effectiveFiscalYear = availableFiscalYears.includes(selectedFiscalYear)
    ? selectedFiscalYear
    : availableFiscalYears[0] ?? selectedFiscalYear;

  const fiscalPrimarySnapshots = useMemo(
    () =>
      filterSnapshotsByFiscalPeriod(
        primarySnapshots,
        effectiveFiscalYear,
        fiscalPeriod
      ),
    [primarySnapshots, effectiveFiscalYear, fiscalPeriod]
  );

  const fiscalSecondarySnapshots = useMemo(
    () =>
      filterSnapshotsByFiscalPeriod(
        secondarySnapshots,
        effectiveFiscalYear,
        fiscalPeriod
      ),
    [secondarySnapshots, effectiveFiscalYear, fiscalPeriod]
  );

  const fiscalLeaveSummaries = useMemo(
    () =>
      computeFiscalLeaveSummaries(
        fiscalPrimarySnapshots,
        fiscalSecondarySnapshots
      ),
    [fiscalPrimarySnapshots, fiscalSecondarySnapshots]
  );

  const filteredFiscalLeaveSummaries = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return fiscalLeaveSummaries.filter((emp) => {
      if (typeFilter !== 'all' && emp.employmentType !== typeFilter) {
        return false;
      }
      if (positionFilter !== 'all' && emp.positionTitle !== positionFilter) {
        return false;
      }
      if (q) {
        const hay =
          `${emp.fullName} ${emp.positionTitle} ${emp.employmentType}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [fiscalLeaveSummaries, positionFilter, searchQuery, typeFilter]);

  const fiscalLeaveTotals = useMemo(() => {
    let sick = 0;
    let personal = 0;
    let vacation = 0;
    let otherLeave = 0;
    let totalLeave = 0;
    let official = 0;
    let forgot = 0;
    let unexplained = 0;
    let late1 = 0;
    let lateMin1 = 0;
    for (const r of filteredFiscalLeaveSummaries) {
      sick += r.sickLeaveDays;
      personal += r.personalLeaveDays;
      vacation += r.vacationLeaveDays;
      otherLeave += r.otherLeaveDays;
      totalLeave += r.totalLeaveDays;
      official += r.officialDutyDays;
      forgot += r.forgotScanDays;
      unexplained += r.unexplainedMissingDays;
      late1 += r.lateCount1;
      lateMin1 += r.lateMinutes1;
    }
    return {
      sick,
      personal,
      vacation,
      otherLeave,
      totalLeave,
      official,
      forgot,
      unexplained,
      late1,
      lateMin1,
    };
  }, [filteredFiscalLeaveSummaries]);

  const fiscalPeriodLabel = formatFiscalPeriodLabel(
    effectiveFiscalYear,
    fiscalPeriod
  );

  const effectiveSelectedMonth = useMemo(() => {
    if (selectedMonth === 'all') return 'all';
    return availableMonths.includes(selectedMonth) ? selectedMonth : 'all';
  }, [availableMonths, selectedMonth]);

  const effectiveCalendarMonth = useMemo(() => {
    if (calendarMonth) return calendarMonth;
    if (effectiveSelectedMonth !== 'all') return effectiveSelectedMonth;
    return availableMonths[0] ?? '';
  }, [availableMonths, calendarMonth, effectiveSelectedMonth]);

  const monthOnlySnapshots = useMemo(() => {
    if (effectiveSelectedMonth === 'all') return snapshots;
    return snapshots.filter((s) => s.monthKey === effectiveSelectedMonth);
  }, [snapshots, effectiveSelectedMonth]);

  const weekCounts = useMemo(() => {
    const map: Record<1 | 2 | 3 | 4 | 5, number> = {
      1: 0,
      2: 0,
      3: 0,
      4: 0,
      5: 0,
    };
    for (const s of monthOnlySnapshots) {
      map[getWeekOfMonthFromDateKey(s.dateKey)]++;
    }
    return map;
  }, [monthOnlySnapshots]);

  const monthSnapshots = useMemo(() => {
    if (selectedWeek === 'all') return monthOnlySnapshots;
    return monthOnlySnapshots.filter(
      (s) => getWeekOfMonthFromDateKey(s.dateKey) === selectedWeek
    );
  }, [monthOnlySnapshots, selectedWeek]);

  const primaryMonthSnapshots = useMemo(() => {
    const byMonth =
      effectiveSelectedMonth === 'all'
        ? primarySnapshots
        : primarySnapshots.filter((s) => s.monthKey === effectiveSelectedMonth);
    if (selectedWeek === 'all') return byMonth;
    return byMonth.filter(
      (s) => getWeekOfMonthFromDateKey(s.dateKey) === selectedWeek
    );
  }, [primarySnapshots, effectiveSelectedMonth, selectedWeek]);

  const secondaryMonthSnapshots = useMemo(() => {
    const byMonth =
      effectiveSelectedMonth === 'all'
        ? secondarySnapshots
        : secondarySnapshots.filter(
            (s) => s.monthKey === effectiveSelectedMonth
          );
    if (selectedWeek === 'all') return byMonth;
    return byMonth.filter(
      (s) => getWeekOfMonthFromDateKey(s.dateKey) === selectedWeek
    );
  }, [secondarySnapshots, effectiveSelectedMonth, selectedWeek]);

  const snapshotByDateKey = useMemo(
    () => new Map(snapshots.map((s) => [s.dateKey, s])),
    [snapshots]
  );

  const calendarDayMetaMap = useMemo(() => {
    const map = new Map<string, CalendarDayMeta>();
    for (const s of snapshots) {
      map.set(s.dateKey, {
        dateKey: s.dateKey,
        thaiDateLabel: s.thaiDateLabel,
        lateCount: s.late,
        missingCount: s.incompleteScan + s.noScan,
        onTimeCount: s.onTime,
      });
    }
    return map;
  }, [snapshots]);

  const primaryByDate = useMemo(
    () => new Map(primaryMonthSnapshots.map((s) => [s.dateKey, s])),
    [primaryMonthSnapshots]
  );
  const secondaryByDate = useMemo(
    () => new Map(secondaryMonthSnapshots.map((s) => [s.dateKey, s])),
    [secondaryMonthSnapshots]
  );

  const rollups = useMemo(
    () => computeMonthlyRollups(monthSnapshots),
    [monthSnapshots]
  );
  const primaryRollups = useMemo(
    () => computeMonthlyRollups(primaryMonthSnapshots),
    [primaryMonthSnapshots]
  );
  const secondaryRollups = useMemo(
    () => computeMonthlyRollups(secondaryMonthSnapshots),
    [secondaryMonthSnapshots]
  );

  const patternSummary = useMemo(
    () => detectLatePatterns(rollups, monthSnapshots, rules),
    [rollups, monthSnapshots, rules]
  );

  const dualPeriodStats = useMemo(() => {
    const calc = (list: DailyAuditSnapshot[], rlist: EmployeeMonthlyRollup[]) => {
      let slots = 0;
      let onTime = 0;
      let late = 0;
      for (const d of list) {
        slots += d.totalExcel;
        onTime += d.onTime;
        late += d.late;
      }
      return {
        avgOnTimeRate: slots ? Math.round((onTime / slots) * 1000) / 10 : 0,
        totalLate: late,
        uniqueLatePeople: rlist.filter((r) => r.lateCount > 0).length,
      };
    };
    return {
      primary: calc(primaryMonthSnapshots, primaryRollups),
      secondary: calc(secondaryMonthSnapshots, secondaryRollups),
    };
  }, [
    primaryMonthSnapshots,
    primaryRollups,
    secondaryMonthSnapshots,
    secondaryRollups,
  ]);

  // Employment type cumulative breakdown across the selected period
  const typeSummary = useMemo(() => {
    const map = new Map<
      string,
      {
        type: string;
        headcount: number;
        onTimeDays: number;
        lateCount: number;
        absentDays: number;
        totalSlots: number;
      }
    >();

    for (const emp of rollups) {
      const t = emp.employmentType || 'ไม่ระบุประเภท';
      if (!map.has(t)) {
        map.set(t, {
          type: t,
          headcount: 0,
          onTimeDays: 0,
          lateCount: 0,
          absentDays: 0,
          totalSlots: 0,
        });
      }
      const g = map.get(t)!;
      g.headcount++;
      g.onTimeDays += emp.onTimeDays;
      g.lateCount += emp.lateCount;
      g.absentDays += getAbsentDays(emp);
      g.totalSlots += emp.totalDaysTracked;
    }

    return Array.from(map.values()).sort(
      (a, b) =>
        compareEmploymentTypes(a.type, b.type) || b.headcount - a.headcount
    );
  }, [rollups]);

  const employmentTypes = useMemo(
    () => typeSummary.map((t) => t.type),
    [typeSummary]
  );

  const positionTitles = useMemo(() => {
    const set = new Set<string>();
    for (const r of rollups) {
      if (typeFilter !== 'all' && r.employmentType !== typeFilter) continue;
      set.add(r.positionTitle || 'ไม่ระบุตำแหน่ง');
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'th'));
  }, [rollups, typeFilter]);

  const isLateAlertMatch = (r: EmployeeMonthlyRollup): boolean => {
    if (!lateAlertConfig.enabled) return false;
    return (
      r.lateCount >= lateAlertConfig.maxLateCountPerMonth ||
      r.totalLateMinutes >= lateAlertConfig.maxLateMinutesPerMonth
    );
  };

  const primaryAlertCount = useMemo(
    () =>
      lateAlertConfig.enabled
        ? primaryRollups.filter(
            (r) =>
              r.lateCount >= lateAlertConfig.maxLateCountPerMonth ||
              r.totalLateMinutes >= lateAlertConfig.maxLateMinutesPerMonth
          ).length
        : 0,
    [primaryRollups, lateAlertConfig]
  );

  const secondaryAlertCount = useMemo(
    () =>
      lateAlertConfig.enabled
        ? secondaryRollups.filter(
            (r) =>
              r.lateCount >= lateAlertConfig.maxLateCountPerMonth ||
              r.totalLateMinutes >= lateAlertConfig.maxLateMinutesPerMonth
          ).length
        : 0,
    [secondaryRollups, lateAlertConfig]
  );

  // Filter counts for person table
  const filterCounts = useMemo(() => {
    let alertLate = 0;
    let hasLate = 0;
    let hasAbsent = 0;
    let perfect = 0;
    for (const r of rollups) {
      const absent = getAbsentDays(r);
      if (
        lateAlertConfig.enabled &&
        (r.lateCount >= lateAlertConfig.maxLateCountPerMonth ||
          r.totalLateMinutes >= lateAlertConfig.maxLateMinutesPerMonth)
      ) {
        alertLate++;
      }
      if (r.lateCount > 0) hasLate++;
      if (absent > 0) hasAbsent++;
      if (r.lateCount === 0 && absent === 0 && r.onTimeDays > 0) perfect++;
    }
    return {
      all: rollups.length,
      alertLate,
      hasLate,
      hasAbsent,
      perfect,
    };
  }, [rollups, lateAlertConfig]);

  const filteredRollups = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return rollups
      .filter((r) => {
        const absent = getAbsentDays(r);
        if (personFilter === 'alert_late') {
          const hit =
            lateAlertConfig.enabled &&
            (r.lateCount >= lateAlertConfig.maxLateCountPerMonth ||
              r.totalLateMinutes >= lateAlertConfig.maxLateMinutesPerMonth);
          if (!hit) return false;
        }
        if (
          personFilter === 'pattern_risk' &&
          !patternSummary.alertsByKey.has(r.key)
        ) {
          return false;
        }
        if (personFilter === 'has_late' && r.lateCount === 0) return false;
        if (personFilter === 'has_absent' && absent === 0) return false;
        if (
          personFilter === 'perfect' &&
          (r.lateCount > 0 || absent > 0 || r.onTimeDays === 0)
        ) {
          return false;
        }
        if (typeFilter !== 'all' && r.employmentType !== typeFilter) return false;
        if (
          positionFilter !== 'all' &&
          (r.positionTitle || 'ไม่ระบุตำแหน่ง') !== positionFilter
        ) {
          return false;
        }
        if (q) {
          const hay =
            `${r.fullName} ${r.positionTitle} ${r.employmentType}`.toLowerCase();
          if (!hay.includes(q)) return false;
        }
        return true;
      })
      .sort((a, b) => {
        if (personFilter === 'pattern_risk') {
          const scoreA = patternSummary.alertsByKey.get(a.key)?.score ?? 0;
          const scoreB = patternSummary.alertsByKey.get(b.key)?.score ?? 0;
          if (scoreB !== scoreA) return scoreB - scoreA;
          return compareMonthlyRollups(a, b);
        }
        if (personFilter === 'has_absent') {
          return (
            getAbsentDays(b) - getAbsentDays(a) || compareMonthlyRollups(a, b)
          );
        }
        return compareMonthlyRollups(a, b);
      });
  }, [
    rollups,
    personFilter,
    typeFilter,
    positionFilter,
    searchQuery,
    lateAlertConfig,
    patternSummary,
  ]);

  const totals = useMemo(() => {
    const days = monthSnapshots.length;
    if (days === 0) {
      return {
        days: 0,
        avgOnTimeRate: 0,
        avgOnTimePerDay: 0,
        totalLate: 0,
        uniqueLatePeople: 0,
        totalAbsent: 0,
      };
    }

    let sumSlots = 0;
    let sumOnTime = 0;
    let totalLate = 0;
    let totalAbsent = 0;

    for (const d of monthSnapshots) {
      sumSlots += d.totalExcel;
      sumOnTime += d.onTime;
      totalLate += d.late;
      totalAbsent += d.incompleteScan + d.noScan + d.notInPdf;
    }

    return {
      days,
      avgOnTimeRate: sumSlots
        ? Math.round((sumOnTime / sumSlots) * 1000) / 10
        : 0,
      avgOnTimePerDay: Math.round(sumOnTime / days),
      totalLate,
      uniqueLatePeople: filterCounts.hasLate,
      totalAbsent,
    };
  }, [monthSnapshots, filterCounts.hasLate]);

  const baseMonthTitle =
    effectiveSelectedMonth === 'all'
      ? availableMonths.length === 1
        ? formatThaiMonthLabel(availableMonths[0])
        : 'ทุกเดือนที่บันทึกไว้'
      : formatThaiMonthLabel(effectiveSelectedMonth);

  const monthTitle =
    selectedWeek === 'all'
      ? baseMonthTitle
      : `${baseMonthTitle} · ${formatWeekFilterLabel(selectedWeek)}`;

  return (
    <div className="space-y-6">
      {/* 1. Sky Blue + Mint + Pastel Yellow 3D Clay Hero Banner */}
      <section className="relative overflow-hidden clay-hero text-white">
        <div
          aria-hidden="true"
          className="pointer-events-none absolute -right-16 -top-24 h-64 w-64 rounded-full bg-amber-200/35 blur-3xl"
        />
        <div
          aria-hidden="true"
          className="pointer-events-none absolute left-1/4 -bottom-28 h-64 w-64 rounded-full bg-emerald-200/30 blur-3xl"
        />

        <div className="relative px-6 py-6 lg:px-7 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-5">
          <div className="space-y-1.5 max-w-2xl">
            <div className="text-xs font-medium text-sky-100 tracking-wide">
              {isMorning
                ? 'สรุปการเข้างานช่วงเช้ารายวันและสถิติสะสม'
                : 'สรุปการปฏิบัติงานรายวันและสถิติสะสม'}
            </div>
            <h2 className="font-display text-2xl sm:text-[26px] font-semibold tracking-tight text-white leading-tight [text-wrap:balance]">
              แดชบอร์ดปฏิบัติงานรายวันและสะสมรายเดือน
            </h2>
            <div className="flex items-center gap-2 flex-wrap text-xs text-sky-100/95 pt-0.5">
              <span>รอบ {monthTitle}</span>
              <span aria-hidden="true" className="text-white/35">
                ·
              </span>
              <span className="font-mono tabular-nums text-amber-200 font-semibold">
                บันทึกแล้ว {totals.days} วันทำการ
              </span>
              <span aria-hidden="true" className="text-white/35">
                ·
              </span>
              <span>
                บุคลากร{' '}
                <strong className="font-mono font-semibold text-emerald-200 tabular-nums">
                  {masterEmployeeCount}
                </strong>{' '}
                คน ({masterExcelFileName})
              </span>
            </div>
          </div>

          <div className="flex items-center gap-2.5 flex-wrap shrink-0">
            <label
              className={`clay-btn-yellow inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold whitespace-nowrap shrink-0 cursor-pointer select-none ${
                isBatchImporting ? 'opacity-60 pointer-events-none' : ''
              }`}
            >
              <input
                ref={batchInputRef}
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
              <FolderUp className="w-4 h-4" />
              <span>
                {isBatchImporting
                  ? 'กำลังนำเข้าไฟล์...'
                  : 'นำเข้า PDF รายวัน'}
              </span>
            </label>

            {canSaveCurrentDay && (
              <button
                type="button"
                onClick={onSaveCurrentDay}
                className="clay-btn-emerald inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold whitespace-nowrap shrink-0"
              >
                <CheckCircle2 className="w-3.5 h-3.5 text-emerald-700" />
                <span>บันทึกวัน {currentDayLabel}</span>
              </button>
            )}

            <button
              type="button"
              disabled={monthSnapshots.length === 0}
              onClick={() =>
                exportMonthlyReportToExcel(
                  monthSnapshots,
                  rollups,
                  monthTitle,
                  auditMode,
                  {
                    rules,
                    primarySnapshots: primaryMonthSnapshots,
                    primaryRollups,
                    secondarySnapshots: secondaryMonthSnapshots,
                    secondaryRollups,
                  }
                )
              }
              className="clay-btn-white inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold disabled:opacity-40 whitespace-nowrap shrink-0"
            >
              <Download className="w-3.5 h-3.5" />
              <span>ส่งออก Excel 2 รูปแบบ</span>
            </button>

            <button
              type="button"
              disabled={monthSnapshots.length === 0}
              onClick={() =>
                onPrintMonthlyReport({
                  periodTitle: monthTitle,
                  primarySnapshots: primaryMonthSnapshots,
                  primaryRollups,
                  secondarySnapshots: secondaryMonthSnapshots,
                  secondaryRollups,
                })
              }
              className="clay-btn-white inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold disabled:opacity-40 whitespace-nowrap shrink-0"
            >
              <Printer className="w-3.5 h-3.5 text-[#1D6FEB]" />
              <span>พิมพ์รายงาน A4</span>
            </button>
          </div>
        </div>
      </section>

      {/* Month, Week Filter, Quick Date Jump Dropdown & Mini Month Calendar */}
      {snapshots.length > 0 && (
        <section
          aria-label="ตัวกรองเดือน สัปดาห์ และปฏิทินเลือกวันที่"
          className="clay-card p-5 space-y-3"
        >
          <div className="flex flex-col xl:flex-row xl:items-center xl:justify-between gap-2.5">
            <div className="flex flex-wrap items-center gap-2.5">
              {/* Month Selector */}
              <div className="flex items-center gap-1.5">
                <label
                  htmlFor="dash-month-select"
                  className="text-xs font-semibold text-[#123866] whitespace-nowrap"
                >
                  เลือกเดือน:
                </label>
                <select
                  id="dash-month-select"
                  aria-label="เลือกเดือนที่ต้องการดู"
                  value={effectiveSelectedMonth}
                  onChange={(e) => {
                    const next = e.target.value;
                    setSelectedMonth(next);
                    setSelectedWeek('all');
                    if (next !== 'all') setCalendarMonth(next);
                  }}
                  className="clay-input px-3 py-1.5 text-xs font-medium min-w-[175px]"
                >
                  <option value="all">ทุกเดือน ({snapshots.length} วัน)</option>
                  {availableMonths.map((m) => {
                    const cnt = snapshots.filter((s) => s.monthKey === m).length;
                    return (
                      <option key={m} value={m}>
                        {formatThaiMonthLabel(m)} ({cnt} วัน)
                      </option>
                    );
                  })}
                </select>
              </div>

              {/* 1-Click Jump to Any Specific Date Dropdown */}
              <div className="flex items-center gap-1.5">
                <label
                  htmlFor="dash-date-jump"
                  className="text-xs font-semibold text-[#123866] whitespace-nowrap"
                >
                  เปิดดูวันที่:
                </label>
                <select
                  id="dash-date-jump"
                  aria-label="กระโดดไปเปิดดูวันที่ต้องการ"
                  defaultValue=""
                  onChange={(e) => {
                    const dk = e.target.value;
                    if (!dk) return;
                    const target = snapshotByDateKey.get(dk);
                    if (target) onOpenDaySnapshot(target);
                    e.target.value = '';
                  }}
                  className="clay-input px-3 py-1.5 text-xs font-mono tabular-nums min-w-[225px]"
                >
                  <option value="">
                    — เลือกวันที่เพื่อเปิดดูทันที ({monthSnapshots.length} วัน) —
                  </option>
                  {monthSnapshots.map((d) => (
                    <option key={d.dateKey} value={d.dateKey}>
                      {d.thaiDateLabel} — ทันเวลา {d.onTime} · สาย {d.late}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <button
              type="button"
              onClick={() => setCalendarOpen((v) => !v)}
              className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold whitespace-nowrap self-start xl:self-auto ${
                calendarOpen ? 'clay-btn-primary' : 'clay-btn-yellow'
              }`}
            >
              <Calendar className="w-3.5 h-3.5" />
              <span>
                {calendarOpen ? 'ซ่อนปฏิทินเดือน' : 'เปิดปฏิทินเลือกวัน'}
              </span>
            </button>
          </div>

          {/* Week Filter Row */}
          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-[#2B588C]">
              <Filter className="w-3.5 h-3.5 text-[#1D6FEB]" />
              <span>กรองช่วงสัปดาห์:</span>
            </div>
            <div
              role="group"
              aria-label="กรองแดชบอร์ดตามสัปดาห์"
              className="inline-flex flex-wrap items-center gap-1 p-1 clay-track"
            >
              <button
                type="button"
                onClick={() => setSelectedWeek('all')}
                className={`px-2.5 py-1 text-xs font-medium transition-all whitespace-nowrap ${
                  selectedWeek === 'all'
                    ? 'clay-tab-active font-semibold'
                    : 'text-[#315D8D] hover:text-[#123866]'
                }`}
              >
                ทุกสัปดาห์ ({monthOnlySnapshots.length})
              </button>
              {WEEK_OPTIONS.map((w) => {
                const count = weekCounts[w.value];
                return (
                  <button
                    key={w.value}
                    type="button"
                    disabled={count === 0}
                    onClick={() => setSelectedWeek(w.value)}
                    className={`px-2.5 py-1 text-xs font-mono tabular-nums transition-all whitespace-nowrap disabled:opacity-40 disabled:cursor-not-allowed ${
                      selectedWeek === w.value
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

          {calendarOpen && effectiveCalendarMonth && (
            <MiniMonthCalendar
              monthKey={effectiveCalendarMonth}
              availableMonths={availableMonths}
              dayMetaByDateKey={calendarDayMetaMap}
              holidays={holidays}
              activeDateKey={activeDateKey}
              highlightedWeek={selectedWeek}
              onChangeMonth={setCalendarMonth}
              onSelectDateKey={(dk) => {
                const target = snapshotByDateKey.get(dk);
                if (target) {
                  setCalendarOpen(false);
                  onOpenDaySnapshot(target);
                }
              }}
              onClose={() => setCalendarOpen(false)}
            />
          )}
        </section>
      )}

      {/* Dual Morning Time Format Switcher & Comparison Cards */}
      <section className="clay-card p-5 space-y-3">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-1.5">
          <h3 className="font-display text-sm font-semibold text-[#123866] flex items-center gap-2">
            <Clock className="w-4 h-4 text-[#237CF0]" />
            <span>
              เลือกรูปแบบรายงานตามเกณฑ์เวลาที่แอดมินกำหนด (กำลังดู: {activeMeta.shortLabel})
            </span>
          </h3>
          <span className="text-[11px] text-[#557DA8]">
            คลิกการ์ดเพื่อสลับดูสถิติรายวันและรายเดือนของแต่ละเกณฑ์ · การส่งออก Excel จะรวมครบทั้ง 2 รูปแบบ
          </span>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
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
                <div className="text-[11px] font-mono text-emerald-900/80 tabular-nums">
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
                <div className="text-[10px] text-emerald-800">ทันเวลาเฉลี่ย</div>
                <div className="font-mono font-bold text-emerald-700 tabular-nums">
                  {dualPeriodStats.primary.avgOnTimeRate}%
                </div>
              </div>
              <div className="rounded-xl bg-white/90 border border-amber-300/80 px-2.5 py-1.5">
                <div className="text-[10px] text-amber-900">สายสะสม</div>
                <div className="font-mono font-bold text-amber-800 tabular-nums">
                  {dualPeriodStats.primary.totalLate} ครั้ง
                </div>
              </div>
              <div className="rounded-xl bg-white/90 border border-sky-300/80 px-2.5 py-1.5">
                <div className="text-[10px] text-[#4C7098]">คนเคยสาย</div>
                <div className="font-mono font-bold text-[#123866] tabular-nums">
                  {dualPeriodStats.primary.uniqueLatePeople} คน
                </div>
              </div>
            </div>
          </button>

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
                <div className="text-[11px] font-mono text-amber-900/80 tabular-nums">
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
                <div className="text-[10px] text-emerald-800">ทันเวลาเฉลี่ย</div>
                <div className="font-mono font-bold text-emerald-700 tabular-nums">
                  {dualPeriodStats.secondary.avgOnTimeRate}%
                </div>
              </div>
              <div className="rounded-xl bg-white/90 border border-amber-300/80 px-2.5 py-1.5">
                <div className="text-[10px] text-amber-900">สายสะสม</div>
                <div className="font-mono font-bold text-amber-800 tabular-nums">
                  {dualPeriodStats.secondary.totalLate} ครั้ง
                </div>
              </div>
              <div className="rounded-xl bg-white/90 border border-sky-300/80 px-2.5 py-1.5">
                <div className="text-[10px] text-[#4C7098]">คนเคยสาย</div>
                <div className="font-mono font-bold text-[#123866] tabular-nums">
                  {dualPeriodStats.secondary.uniqueLatePeople} คน
                </div>
              </div>
            </div>
          </button>
        </div>
      </section>

      {/* 2. Puffy 4-Metric KPI Cards (Sky Blue + Light Green + Pastel Yellow) */}
      <section className="grid grid-cols-2 lg:grid-cols-4 gap-3.5">
        <div className="clay-subcard px-5 py-4">
          <div className="text-xs font-medium text-[#4A709B]">
            วันทำการที่บันทึกไว้
          </div>
          <div className="mt-1.5 font-display text-3xl font-bold font-mono tabular-nums text-[#123866] tracking-tight">
            {totals.days}{' '}
            <span className="text-sm font-sans font-normal text-[#6C90B8]">
              วัน
            </span>
          </div>
          <div className="mt-1 text-[11px] text-[#5B81AA] truncate">
            รอบ {monthTitle}
          </div>
        </div>

        <div className="clay-mint-card px-5 py-4">
          <div className="text-xs font-medium text-emerald-800/90">
            อัตราเข้างานทันเวลาเฉลี่ย
          </div>
          <div className="mt-1.5 font-display text-3xl font-bold font-mono tabular-nums text-emerald-700 tracking-tight">
            {totals.avgOnTimeRate}%
          </div>
          <div className="mt-1 text-[11px] text-emerald-800/80 font-mono tabular-nums">
            เฉลี่ย {totals.avgOnTimePerDay} คน/วัน
          </div>
        </div>

        <div className="clay-yellow-card px-5 py-4">
          <div className="text-xs font-medium text-amber-900/90">
            มาสายสะสมทั้งหมด
          </div>
          <div className="mt-1.5 font-display text-3xl font-bold font-mono tabular-nums text-amber-800 tracking-tight">
            {totals.totalLate}{' '}
            <span className="text-sm font-sans font-normal text-amber-800/75">
              ครั้ง
            </span>
          </div>
          <div className="mt-1 text-[11px] text-amber-900/80">
            จำนวนบุคลากรที่เคยสาย {totals.uniqueLatePeople} คน
          </div>
        </div>

        <div className="clay-subcard px-5 py-4">
          <div className="text-xs font-medium text-[#4A709B]">
            ไม่มา / ไม่พบสแกนสะสม
          </div>
          <div className="mt-1.5 font-display text-3xl font-bold font-mono tabular-nums text-rose-600 tracking-tight">
            {totals.totalAbsent}{' '}
            <span className="text-sm font-sans font-normal text-[#6C90B8]">
              ครั้ง
            </span>
          </div>
          <div className="mt-1 text-[11px] text-[#5B81AA]">
            รวมช่องว่าง · ไม่มีเช้า · ไม่มีใน PDF
          </div>
        </div>
      </section>

      {/* 3. Summary by Employment Type (Click any group to filter the individual table below) */}
      {typeSummary.length > 0 && (
        <section className="clay-card p-5">
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 mb-4">
            <div>
              <h3 className="font-display text-sm font-semibold text-[#123866] flex items-center gap-2">
                <Users className="w-4 h-4 text-[#237CF0]" />
                <span>สรุปสะสมแยกตามประเภทบุคลากร ({typeSummary.length} กลุ่ม)</span>
              </h3>
              <p className="text-[11px] text-[#557DA8] mt-0.5">
                คลิกเลือกกลุ่มประเภทด้านล่างเพื่อกรองดูรายชื่อ-สกุลและตำแหน่งในตารางด้านล่างได้ทันที
              </p>
            </div>
            {typeFilter !== 'all' && (
              <button
                type="button"
                onClick={() => {
                  setTypeFilter('all');
                  setPositionFilter('all');
                }}
                className="text-xs font-semibold text-[#1D6EE2] hover:underline self-start sm:self-auto whitespace-nowrap"
              >
                แสดงทุกประเภท
              </button>
            )}
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-3.5">
            {typeSummary.map((g) => {
              const isSelected = typeFilter === g.type;
              const onTimePct =
                g.totalSlots > 0
                  ? Math.round((g.onTimeDays / g.totalSlots) * 100)
                  : 0;
              return (
                <button
                  key={g.type}
                  type="button"
                  onClick={() => {
                    const nextType = isSelected ? 'all' : g.type;
                    setTypeFilter(nextType);
                    setPositionFilter('all');
                  }}
                  className={`text-left p-4 ${
                    isSelected ? 'clay-subcard-active' : 'clay-subcard'
                  }`}
                >
                  <div className="flex items-baseline justify-between gap-2">
                    <span className="font-display text-sm font-semibold text-[#123866] truncate">
                      {g.type}
                    </span>
                    <span className="text-xs text-[#547CA8] shrink-0">
                      <strong className="font-mono text-sm font-semibold text-[#123866] tabular-nums">
                        {g.headcount}
                      </strong>{' '}
                      คน
                    </span>
                  </div>

                  <div className="grid grid-cols-3 gap-1.5 mt-3 pt-3 border-t border-sky-200/80 text-xs">
                    <div className="rounded-xl bg-[#E7FCEB]/90 border border-emerald-300/80 px-2 py-1.5">
                      <div className="text-[10px] text-emerald-800/85">ทันเวลา</div>
                      <div className="font-mono font-semibold text-emerald-700 tabular-nums mt-0.5">
                        {g.onTimeDays}
                      </div>
                    </div>
                    <div className="rounded-xl bg-[#FEF7CA]/90 border border-amber-300/80 px-2 py-1.5">
                      <div className="text-[10px] text-amber-900/85">มาสาย</div>
                      <div
                        className={`font-mono font-semibold tabular-nums mt-0.5 ${
                          g.lateCount > 0 ? 'text-amber-800' : 'text-amber-700/40'
                        }`}
                      >
                        {g.lateCount}
                      </div>
                    </div>
                    <div className="rounded-xl bg-[#EDF5FF]/90 border border-sky-300/80 px-2 py-1.5">
                      <div className="text-[10px] text-[#4C7098]">ไม่มา</div>
                      <div
                        className={`font-mono font-semibold tabular-nums mt-0.5 ${
                          g.absentDays > 0 ? 'text-rose-600' : 'text-[#89A8C9]'
                        }`}
                      >
                        {g.absentDays}
                      </div>
                    </div>
                  </div>

                  <div className="mt-2.5 flex items-center gap-2">
                    <div className="h-1.5 flex-1 bg-sky-100 rounded-full overflow-hidden">
                      <div
                        style={{ width: `${onTimePct}%` }}
                        className="h-full bg-emerald-500 rounded-full"
                      />
                    </div>
                    <span className="font-mono text-[10px] text-[#557DA8] tabular-nums">
                      {onTimePct}%
                    </span>
                  </div>
                </button>
              );
            })}
          </div>
        </section>
      )}

      {/* 4. Simplified Daily Overview Table (One clear row per day) */}
      <section className="clay-card overflow-hidden">
        <div className="px-5 py-4 border-b border-sky-100 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5">
          <div>
            <h3 className="font-display text-sm font-semibold text-[#123866] flex items-center gap-2">
              <CalendarDays className="w-4 h-4 text-[#237CF0]" />
              <span>สรุปยอดแยกตามรายวัน ({monthSnapshots.length} วัน)</span>
            </h3>
            <p className="text-[11px] text-[#557DA8] mt-0.5">
              กด “เปิดดูวันนั้น” เพื่อดูรายชื่อผู้มาสายและสรุปแยกตามประเภท/ตำแหน่งของวันนั้น หรือโหลด Excel เฉพาะวัน
            </p>
          </div>

          {!isAdminLocked && snapshots.length > 0 && (
            <div className="flex items-center gap-2 flex-wrap shrink-0">
              {monthSnapshots.length > 0 &&
                monthSnapshots.length < snapshots.length && (
                  <button
                    type="button"
                    onClick={() =>
                      onDeleteAllSnapshots({
                        dateKeys: monthSnapshots.map((s) => s.dateKey),
                        label: `ช่วงที่กำลังแสดง (${monthSnapshots.length} วัน)`,
                      })
                    }
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700 text-xs font-semibold transition-colors whitespace-nowrap"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    <span>ลบช่วงนี้ ({monthSnapshots.length} วัน)</span>
                  </button>
                )}
              <button
                type="button"
                onClick={() => onDeleteAllSnapshots()}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-rose-300 bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold shadow-xs transition-colors whitespace-nowrap"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>ลบข้อมูลที่บันทึกทั้งหมด ({snapshots.length} วัน)</span>
              </button>
            </div>
          )}
        </div>

        {monthSnapshots.length === 0 ? (
          <div className="p-10 text-center text-xs text-[#557DA8]">
            ยังไม่มีข้อมูลวันที่บันทึกไว้ กรุณากดปุ่ม &ldquo;นำเข้า PDF รายวัน&rdquo; ด้านบนเพื่อเริ่มเก็บสถิติ
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="clay-table-head border-b border-sky-200/70 text-[11px] text-[#476F9C] font-semibold">
                  <th className="py-3 pl-5 pr-3 w-36">วันที่</th>
                  <th className="py-3 px-3 min-w-[200px]">สัดส่วนการเข้างาน</th>
                  <th className="py-3 px-3 text-right">ทั้งหมด</th>
                  <th className="py-3 px-3 text-right text-emerald-700">
                    มาทันเวลา
                  </th>
                  <th className="py-3 px-3 text-right text-amber-700">มาสาย</th>
                  <th className="py-3 px-3 text-right text-rose-700">
                    ไม่มา/ไม่พบสแกน
                  </th>
                  <th className="py-3 pl-3 pr-5 text-right w-60">จัดการ</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {monthSnapshots.map((day) => {
                  const total = Math.max(day.totalExcel, 1);
                  const absent = day.incompleteScan + day.noScan + day.notInPdf;
                  const wOnTime = (day.onTime / total) * 100;
                  const wLate = (day.late / total) * 100;
                  const wAbsent = (absent / total) * 100;
                  const isCurrent = day.dateKey === activeDateKey;

                  return (
                    <tr
                      key={day.dateKey}
                      className={`transition-colors hover:bg-sky-50/40 ${
                        isCurrent ? 'bg-slate-50/70' : ''
                      }`}
                    >
                      <td className="py-3.5 pl-5 pr-3">
                        <div className="font-mono font-semibold text-slate-900 tabular-nums">
                          {day.thaiDateLabel}
                        </div>
                        <div
                          className="text-[11px] text-slate-400 truncate max-w-[140px] mt-0.5"
                          title={day.pdfFileName}
                        >
                          {day.pdfFileName}
                        </div>
                      </td>

                      <td className="py-3.5 px-3">
                        <div className="h-2 w-full bg-slate-100 rounded-full overflow-hidden flex">
                          <div
                            style={{ width: `${wOnTime}%` }}
                            className="bg-emerald-500"
                            title={`มาทันเวลา ${day.onTime} คน`}
                          />
                          <div
                            style={{ width: `${wLate}%` }}
                            className="bg-amber-500"
                            title={`มาสาย ${day.late} คน`}
                          />
                          <div
                            style={{ width: `${wAbsent}%` }}
                            className="bg-rose-300"
                            title={`ไม่มา/ไม่พบสแกน ${absent} คน`}
                          />
                        </div>
                        <div className="mt-1 text-[11px] text-slate-500 font-mono tabular-nums">
                          ทันเวลา {Math.round(wOnTime)}% ({day.onTime}/{day.totalExcel} คน)
                        </div>
                      </td>

                      <td className="py-3.5 px-3 text-right font-mono tabular-nums text-slate-700 font-medium">
                        {day.totalExcel}
                      </td>
                      <td className="py-3.5 px-3 text-right font-mono tabular-nums text-emerald-700 font-semibold">
                        {day.onTime}
                      </td>
                      <td
                        className={`py-3.5 px-3 text-right font-mono tabular-nums font-semibold ${
                          day.late > 0 ? 'text-amber-700' : 'text-slate-300'
                        }`}
                      >
                        {day.late}
                      </td>
                      <td
                        className={`py-3.5 px-3 text-right font-mono tabular-nums font-semibold ${
                          absent > 0 ? 'text-rose-700' : 'text-slate-300'
                        }`}
                      >
                        {absent}
                      </td>

                      <td className="py-3.5 pl-3 pr-5 text-right">
                        <div className="inline-flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => onOpenDaySnapshot(day)}
                            className="clay-btn-soft inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold whitespace-nowrap"
                          >
                            <ExternalLink className="w-3 h-3" />
                            <span>เปิดดูวันนั้น</span>
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              exportSingleDaySnapshotToExcel(day, auditMode, {
                                rules,
                                primarySnapshot:
                                  primaryByDate.get(day.dateKey) ?? day,
                                secondarySnapshot:
                                  secondaryByDate.get(day.dateKey) ?? day,
                              })
                            }
                            title={`ดาวน์โหลด Excel 2 รูปแบบ (${m1.time} & ${m2.time}) เฉพาะวันที่ ${day.thaiDateLabel}`}
                            className="clay-btn-emerald inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold whitespace-nowrap"
                          >
                            <Download className="w-3 h-3" />
                            <span>Excel 2 แบบ</span>
                          </button>
                          <button
                            type="button"
                            aria-label={`ลบข้อมูลวันที่ ${day.thaiDateLabel}`}
                            title={
                              isAdminLocked
                                ? 'ล็อกโดยแอดมิน (คลิกเพื่อกรอก PIN ปลดล็อกก่อนลบ)'
                                : `ลบข้อมูลวันที่ ${day.thaiDateLabel}`
                            }
                            onClick={() => onDeleteDaySnapshot(day.dateKey)}
                            className="p-1.5 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-xl transition-colors inline-flex items-center gap-0.5"
                          >
                            {isAdminLocked ? (
                              <Lock className="w-3.5 h-3.5 text-amber-600" />
                            ) : (
                              <Trash2 className="w-3.5 h-3.5" />
                            )}
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </section>

      {/* Monthly Cumulative Late Alert Banner (Feature 4) */}
      {monthSnapshots.length > 0 &&
        lateAlertConfig.enabled &&
        (filterCounts.alertLate > 0 ||
          primaryAlertCount > 0 ||
          secondaryAlertCount > 0) && (
          <section
            role="status"
            aria-label="แจ้งเตือนเกณฑ์มาสายสะสมประจำเดือน"
            className="clay-amber-panel p-5 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4"
          >
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-2xl bg-amber-100 border-2 border-amber-400 flex items-center justify-center shrink-0">
                <AlertTriangle className="w-5 h-5 text-amber-800" />
              </div>
              <div className="space-y-1">
                <div className="font-display text-sm font-semibold text-amber-950">
                  แจ้งเตือนบุคลากรมาสายสะสมเกินเกณฑ์ประจำเดือน ({activeMeta.time} น.: พบ{' '}
                  <span className="font-mono tabular-nums text-rose-700 font-bold">
                    {filterCounts.alertLate}
                  </span>{' '}
                  คน)
                </div>
                <p className="text-xs text-amber-900/90 leading-relaxed">
                  เกณฑ์เตือนปัจจุบัน: มาสายตั้งแต่{' '}
                  <strong className="font-mono tabular-nums">
                    {lateAlertConfig.maxLateCountPerMonth}
                  </strong>{' '}
                  ครั้ง หรือสายสะสมตั้งแต่{' '}
                  <strong className="font-mono tabular-nums">
                    {lateAlertConfig.maxLateMinutesPerMonth}
                  </strong>{' '}
                  นาที · เปรียบเทียบ 2 เกณฑ์: เกณฑ์ {m1.time} น. ={' '}
                  <strong className="font-mono tabular-nums">
                    {primaryAlertCount}
                  </strong>{' '}
                  คน · เกณฑ์ {m2.time} น. ={' '}
                  <strong className="font-mono tabular-nums">
                    {secondaryAlertCount}
                  </strong>{' '}
                  คน
                </p>
              </div>
            </div>

            <div className="flex items-center gap-2 shrink-0 flex-wrap">
              <button
                type="button"
                onClick={() =>
                  setPersonFilter((prev) =>
                    prev === 'alert_late' ? 'all' : 'alert_late'
                  )
                }
                className="clay-btn-yellow inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold whitespace-nowrap"
              >
                <AlertTriangle className="w-3.5 h-3.5" />
                <span>
                  {personFilter === 'alert_late'
                    ? 'แสดงรายชื่อทั้งหมด'
                    : `กรองดูเฉพาะผู้เข้าเกณฑ์เตือน (${filterCounts.alertLate})`}
                </span>
              </button>
              {!isAdminLocked && (
                <button
                  type="button"
                  onClick={onOpenSetup}
                  className="clay-btn-white px-3 py-2 text-xs font-semibold whitespace-nowrap"
                >
                  ปรับเกณฑ์เตือน
                </button>
              )}
            </div>
          </section>
        )}

      {/* 4.5 Behavioral Late Pattern Alert Card */}
      {monthSnapshots.length > 0 && (
        <section className="clay-card p-4 lg:p-5 space-y-3.5">
          <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
            <div className="flex items-start gap-3">
              <div
                className={`w-10 h-10 rounded-2xl border-2 flex items-center justify-center shrink-0 ${
                  patternSummary.counts.totalFlagged > 0
                    ? 'bg-[#F5EEFF] border-purple-300 text-purple-700'
                    : 'bg-[#E8FCEF] border-emerald-300 text-emerald-700'
                }`}
              >
                <Activity className="w-5 h-5" />
              </div>
              <div>
                <h3 className="font-display text-sm font-semibold text-[#123866] flex items-center gap-2 flex-wrap">
                  <span>
                    ตรวจจับพฤติกรรมมาสายซ้ำ (Pattern Alert)
                  </span>
                  {patternSummary.counts.totalFlagged > 0 && (
                    <span className="inline-flex items-center px-2 py-0.5 rounded-lg bg-purple-100 border border-purple-300 text-purple-900 font-mono text-[11px] font-semibold tabular-nums">
                      พบ {patternSummary.counts.totalFlagged} คน
                    </span>
                  )}
                </h3>
                <p className="text-xs text-[#557DA8] mt-0.5">
                  {monthSnapshots.length < 2
                    ? `ระบบจะเริ่มวิเคราะห์พฤติกรรมมาสายติดกัน / สายซ้ำวันเดิมของสัปดาห์ / สแกนเฉียดเส้นตาย (${patternSummary.deadlineWindowLabel}) อัตโนมัติเมื่อมีข้อมูลตั้งแต่ 2 วันทำการขึ้นไป`
                    : patternSummary.counts.totalFlagged > 0
                    ? `วิเคราะห์จาก ${monthSnapshots.length} วันทำการ (เกณฑ์ ${activeMeta.time} น. · ช่วงเฉียดเส้นตาย ${patternSummary.deadlineWindowLabel}) เพื่อช่วยหัวหน้างานตักเตือนเชิงป้องกัน`
                    : `วิเคราะห์ ${monthSnapshots.length} วันทำการแล้ว ไม่พบพฤติกรรมมาสายติดกัน สายซ้ำวันเดิม หรือสแกนเฉียดเส้นตายบ่อยในรอบนี้`}
                </p>
              </div>
            </div>

            {patternSummary.counts.totalFlagged > 0 && (
              <div className="flex items-center gap-2 flex-wrap shrink-0">
                <button
                  type="button"
                  onClick={() =>
                    setPersonFilter((prev) =>
                      prev === 'pattern_risk' ? 'all' : 'pattern_risk'
                    )
                  }
                  className="clay-btn-soft inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold whitespace-nowrap text-purple-900"
                >
                  <Activity className="w-3.5 h-3.5 text-purple-700" />
                  <span>
                    {personFilter === 'pattern_risk'
                      ? 'แสดงรายชื่อทั้งหมด'
                      : `กรองดูเฉพาะกลุ่มพฤติกรรมเสี่ยง (${patternSummary.counts.totalFlagged})`}
                  </span>
                </button>
              </div>
            )}
          </div>

          {monthSnapshots.length >= 2 &&
            patternSummary.counts.totalFlagged > 0 && (
              <>
                <div className="grid grid-cols-2 md:grid-cols-4 gap-2.5 text-xs">
                  <div className="clay-subcard px-3.5 py-2.5 flex items-center justify-between gap-2">
                    <span className="text-[#486B94]">สายติดกัน ≥ 2 วัน</span>
                    <span className="font-mono font-bold text-rose-700 tabular-nums">
                      {patternSummary.counts.consecutiveLate} คน
                    </span>
                  </div>
                  <div className="clay-subcard px-3.5 py-2.5 flex items-center justify-between gap-2">
                    <span className="text-[#486B94]">สายซ้ำวันเดิม (จ.–ศ.)</span>
                    <span className="font-mono font-bold text-purple-700 tabular-nums">
                      {patternSummary.counts.recurringWeekday} คน
                    </span>
                  </div>
                  <div className="clay-subcard px-3.5 py-2.5 flex items-center justify-between gap-2">
                    <span className="text-[#486B94]">สาย ≥ 50% ของวันมา</span>
                    <span className="font-mono font-bold text-amber-800 tabular-nums">
                      {patternSummary.counts.highLateRatio} คน
                    </span>
                  </div>
                  <div className="clay-subcard px-3.5 py-2.5 flex items-center justify-between gap-2">
                    <span className="text-[#486B94]">เฉียดเส้นตายบ่อย</span>
                    <span className="font-mono font-bold text-[#1D6FEB] tabular-nums">
                      {patternSummary.counts.nearDeadline} คน
                    </span>
                  </div>
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-2.5">
                  {(showAllPatterns
                    ? patternSummary.flaggedEmployees
                    : patternSummary.flaggedEmployees.slice(0, 6)
                  ).map((item) => (
                    <div
                      key={item.employeeKey}
                      className={`rounded-2xl border-2 px-3.5 py-2.5 space-y-1.5 ${
                        item.severity === 'high'
                          ? 'bg-rose-50/70 border-rose-200'
                          : 'bg-[#F8F5FF] border-purple-200'
                      }`}
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div className="min-w-0">
                          <div className="text-xs font-semibold text-[#123866] truncate">
                            {item.fullName}
                          </div>
                          <div className="text-[11px] text-[#557DA8] truncate">
                            {item.employmentType} · {item.positionTitle}
                          </div>
                        </div>
                        {item.lateCount > 0 && (
                          <span className="font-mono text-[11px] font-semibold text-amber-800 bg-white/90 border border-amber-300 px-2 py-0.5 rounded-lg shrink-0 tabular-nums">
                            สาย {item.lateCount} ครั้ง
                          </span>
                        )}
                      </div>
                      <div className="flex flex-wrap gap-1.5">
                        {item.findings.map((f, idx) => (
                          <span
                            key={`${item.employeeKey}-${f.kind}-${idx}`}
                            title={f.detailText}
                            className={`inline-flex items-center px-2 py-0.5 rounded-lg text-[10px] font-semibold border ${
                              f.kind === 'consecutive_late'
                                ? 'bg-rose-100 text-rose-900 border-rose-300'
                                : f.kind === 'recurring_weekday'
                                ? 'bg-purple-100 text-purple-900 border-purple-300'
                                : f.kind === 'high_late_ratio'
                                ? 'bg-amber-100 text-amber-900 border-amber-300'
                                : 'bg-sky-100 text-[#1755A8] border-sky-300'
                            }`}
                          >
                            {f.badgeText}
                          </span>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>

                {patternSummary.flaggedEmployees.length > 6 && (
                  <div className="text-right">
                    <button
                      type="button"
                      onClick={() => setShowAllPatterns((prev) => !prev)}
                      className="text-xs font-semibold text-[#1F74EC] hover:underline"
                    >
                      {showAllPatterns
                        ? 'ย่อรายการกลุ่มเสี่ยง'
                        : `ดูกลุ่มเสี่ยงครบทั้ง ${patternSummary.flaggedEmployees.length} คน`}
                    </button>
                  </div>
                )}
              </>
            )}
        </section>
      )}

      {/* 5. Individual Cumulative Table & Daily Matrix (Focused on ชื่อ-สกุล · ประเภท · ตำแหน่ง — NO Position ID) */}
      {monthSnapshots.length > 0 && (
        <section className="clay-card overflow-hidden">
          <div className="p-4 lg:px-5 border-b border-sky-100 space-y-3">
            {/* Top Toolbar Row: Title + View Switch */}
            <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
              <div>
                <h3 className="font-display text-sm font-semibold text-[#123866]">
                  {tableView === 'fiscal_leave'
                    ? `สรุปยอดวันลาสะสมตามรอบประเมิน (${filteredFiscalLeaveSummaries.length} คน)`
                    : `รายชื่อและสถิติสะสมรายบุคคล (${filteredRollups.length} คน)`}
                </h3>
                <p className="text-[11px] text-[#557DA8] mt-0.5">
                  {tableView === 'fiscal_leave'
                    ? `${fiscalPeriodLabel} · คลิกที่ชื่อบุคลากรเพื่อเปิดการ์ดประวัติรายบุคคลและพิมพ์ PDF (A4)`
                    : 'เรียงผู้มาสายไว้ด้านบน ส่วนรายชื่ออื่นเรียงตามลำดับ ข้าราชการ → พนักงานราชการ → พนักงานกองทุน → ลูกจ้างชั่วคราว · คลิกชื่อเพื่อดูประวัติรายบุคคล'}
                </p>
              </div>

              <div className="inline-flex flex-wrap items-center gap-1 p-1 clay-track self-start sm:self-auto shrink-0">
                <button
                  type="button"
                  onClick={() => setTableView('summary')}
                  className={`px-3 py-1.5 text-xs font-medium transition-all whitespace-nowrap cursor-pointer ${
                    tableView === 'summary'
                      ? 'clay-tab-active font-semibold'
                      : 'text-[#426A99] hover:text-[#154A9B]'
                  }`}
                >
                  สรุปสะสมรายบุคคล
                </button>
                <button
                  type="button"
                  onClick={() => setTableView('matrix')}
                  className={`px-3 py-1.5 text-xs font-medium transition-all whitespace-nowrap cursor-pointer ${
                    tableView === 'matrix'
                      ? 'clay-tab-active font-semibold'
                      : 'text-[#426A99] hover:text-[#154A9B]'
                  }`}
                >
                  ตารางเทียบรายวัน ({monthSnapshots.length} วัน)
                </button>
                <button
                  type="button"
                  onClick={() => setTableView('fiscal_leave')}
                  className={`px-3 py-1.5 text-xs font-medium transition-all whitespace-nowrap inline-flex items-center gap-1.5 cursor-pointer ${
                    tableView === 'fiscal_leave'
                      ? 'clay-tab-active font-semibold'
                      : 'text-[#426A99] hover:text-[#154A9B]'
                  }`}
                >
                  <CalendarDays className="w-3.5 h-3.5" />
                  <span>สรุปวันลาตามรอบประเมิน</span>
                </button>
              </div>
            </div>

            {tableView === 'fiscal_leave' && (
              <div className="rounded-2xl bg-[#F2F8FF] border border-sky-200/80 p-3.5 space-y-3">
                <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-2.5">
                  <div className="flex flex-wrap items-center gap-1.5">
                    <span className="text-xs font-semibold text-[#123866] mr-1">
                      รอบประเมินการลา:
                    </span>
                    {(
                      [
                        { id: 'round1', label: 'รอบ 1 (1 ต.ค.–31 มี.ค.)' },
                        { id: 'round2', label: 'รอบ 2 (1 เม.ย.–30 ก.ย.)' },
                        { id: 'full_fiscal', label: 'ทั้งปีงบประมาณ' },
                        { id: 'all_time', label: 'ทั้งหมดในคลัง' },
                      ] as const
                    ).map((opt) => (
                      <button
                        key={opt.id}
                        type="button"
                        onClick={() => setFiscalPeriod(opt.id)}
                        className={`px-2.5 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer ${
                          fiscalPeriod === opt.id
                            ? 'clay-btn-primary text-white'
                            : 'bg-white text-[#244E80] border border-sky-200 hover:bg-sky-50'
                        }`}
                      >
                        {opt.label}
                      </button>
                    ))}
                    {fiscalPeriod !== 'all_time' &&
                      availableFiscalYears.length > 0 && (
                        <select
                          aria-label="เลือกปีงบประมาณ"
                          value={effectiveFiscalYear}
                          onChange={(e) =>
                            setSelectedFiscalYear(Number(e.target.value))
                          }
                          className="clay-input px-2.5 py-1.5 text-xs font-mono font-semibold"
                        >
                          {availableFiscalYears.map((fy) => (
                            <option key={fy} value={fy}>
                              ปีงบประมาณ {fy}
                            </option>
                          ))}
                        </select>
                      )}
                  </div>

                  <button
                    type="button"
                    disabled={filteredFiscalLeaveSummaries.length === 0}
                    onClick={() =>
                      exportFiscalLeaveSummaryToExcel(
                        filteredFiscalLeaveSummaries,
                        fiscalPeriodLabel,
                        rules
                      )
                    }
                    className="clay-btn-emerald inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold whitespace-nowrap self-start lg:self-auto disabled:opacity-40 cursor-pointer"
                  >
                    <Download className="w-3.5 h-3.5 text-emerald-700" />
                    <span>ส่งออก Excel สรุปวันลารอบประเมิน</span>
                  </button>
                </div>

                <div className="grid grid-cols-2 lg:grid-cols-4 gap-2.5 text-xs">
                  <div className="clay-subcard px-3.5 py-2.5">
                    <div className="text-[11px] text-[#4C7098]">
                      รวมวันลาทุกประเภท ({fiscalPrimarySnapshots.length} วันทำการ)
                    </div>
                    <div className="mt-0.5 font-mono text-lg font-bold text-[#123866] tabular-nums">
                      {fiscalLeaveTotals.totalLeave}{' '}
                      <span className="text-[11px] font-sans font-normal text-[#4C7098]">
                        วัน
                      </span>
                    </div>
                  </div>
                  <div className="clay-subcard px-3.5 py-2.5">
                    <div className="text-[11px] text-[#4C7098]">
                      ป่วย / กิจ / พักผ่อน
                    </div>
                    <div className="mt-0.5 font-mono text-sm font-bold text-sky-900 tabular-nums">
                      ป่วย {fiscalLeaveTotals.sick} · กิจ {fiscalLeaveTotals.personal} · พักผ่อน {fiscalLeaveTotals.vacation}
                    </div>
                  </div>
                  <div className="clay-subcard px-3.5 py-2.5">
                    <div className="text-[11px] text-[#4C7098]">
                      ไปราชการ/อบรม · ลืมสแกน
                    </div>
                    <div className="mt-0.5 font-mono text-sm font-bold text-amber-800 tabular-nums">
                      ราชการ {fiscalLeaveTotals.official} วัน · ลืมสแกน {fiscalLeaveTotals.forgot} วัน
                    </div>
                  </div>
                  <div className="clay-subcard px-3.5 py-2.5">
                    <div className="text-[11px] text-[#4C7098]">
                      ไม่พบสแกนรอชี้แจง
                    </div>
                    <div className="mt-0.5 font-mono text-lg font-bold text-rose-700 tabular-nums">
                      {fiscalLeaveTotals.unexplained}{' '}
                      <span className="text-[11px] font-sans font-normal text-rose-700">
                        วัน
                      </span>
                    </div>
                  </div>
                </div>
              </div>
            )}

            {/* Second Toolbar Row: Status Filter + Search + Type & Position Filters */}
            <div className="flex flex-col xl:flex-row xl:items-center xl:justify-between gap-2.5">
              {tableView === 'fiscal_leave' ? (
                <div className="text-xs text-[#4C7098] font-medium">
                  แสดงยอดสะสมจากบันทึกในคลัง {fiscalPrimarySnapshots.length} วันทำการ ({fiscalPeriodLabel})
                </div>
              ) : (
                <div className="flex items-center gap-1 p-1 clay-track overflow-x-auto">
                  {(
                    [
                      { id: 'all', label: `ทั้งหมด (${filterCounts.all})` },
                      ...(lateAlertConfig.enabled && filterCounts.alertLate > 0
                        ? [
                            {
                              id: 'alert_late' as PersonFilter,
                              label: `เข้าเกณฑ์เตือน (${filterCounts.alertLate})`,
                            },
                          ]
                        : []),
                      ...(patternSummary.counts.totalFlagged > 0
                        ? [
                            {
                              id: 'pattern_risk' as PersonFilter,
                              label: `พฤติกรรมเสี่ยง (${patternSummary.counts.totalFlagged})`,
                            },
                          ]
                        : []),
                      {
                        id: 'has_late',
                        label: `เคยมาสาย (${filterCounts.hasLate})`,
                      },
                      {
                        id: 'has_absent',
                        label: `เคยไม่มา/ไม่พบสแกน (${filterCounts.hasAbsent})`,
                      },
                      {
                        id: 'perfect',
                        label: `มาทันเวลาทุกวัน (${filterCounts.perfect})`,
                      },
                    ] as Array<{ id: PersonFilter; label: string }>
                  ).map((tab) => (
                    <button
                      key={tab.id}
                      type="button"
                      onClick={() => setPersonFilter(tab.id)}
                      className={`px-2.5 py-1.5 text-xs font-medium transition-all whitespace-nowrap ${
                        personFilter === tab.id
                          ? 'clay-tab-active font-semibold'
                          : 'text-[#426A99] hover:text-[#154A9B]'
                      }`}
                    >
                      {tab.label}
                    </button>
                  ))}
                </div>
              )}

              <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2">
                <div className="relative sm:w-56">
                  <Search className="w-4 h-4 text-[#5883B3] absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="ค้นหาชื่อ-สกุล หรือ ตำแหน่ง..."
                    className="clay-input w-full pl-9 pr-3 py-2 text-xs placeholder:text-[#7A9EC4]"
                  />
                </div>

                <select
                  aria-label="กรองประเภทบุคลากร"
                  value={typeFilter}
                  onChange={(e) => {
                    setTypeFilter(e.target.value);
                    setPositionFilter('all');
                  }}
                  className="clay-input px-3 py-2 text-xs"
                >
                  <option value="all">ประเภท: ทั้งหมด</option>
                  {employmentTypes.map((t) => (
                    <option key={t} value={t}>
                      {t}
                    </option>
                  ))}
                </select>

                <select
                  aria-label="กรองตำแหน่งงาน"
                  value={positionFilter}
                  onChange={(e) => setPositionFilter(e.target.value)}
                  className="clay-input px-3 py-2 text-xs max-w-[220px]"
                >
                  <option value="all">ตำแหน่ง: ทั้งหมด</option>
                  {positionTitles.map((p) => (
                    <option key={p} value={p}>
                      {p}
                    </option>
                  ))}
                </select>
              </div>
            </div>
          </div>

          <div className="overflow-x-auto">
            {filteredRollups.length === 0 ? (
              <div className="p-10 text-center text-xs text-[#557DA8]">
                ไม่พบรายชื่อบุคลากรตามเงื่อนไขที่เลือก
              </div>
            ) : tableView === 'summary' ? (
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="clay-table-head border-b border-sky-200/70 text-[11px] text-[#476F9C] font-semibold">
                    <th className="py-3 pl-5 pr-2 w-10 text-right font-mono">#</th>
                    <th className="py-3 px-3 min-w-[200px]">ชื่อ-สกุล</th>
                    <th className="py-3 px-3 min-w-[125px]">ประเภท</th>
                    <th className="py-3 px-3 min-w-[200px]">ตำแหน่ง</th>
                    <th className="py-3 px-3 text-right text-emerald-700 whitespace-nowrap">
                      มาทันเวลา (วัน)
                    </th>
                    <th className="py-3 px-3 text-right text-amber-700 whitespace-nowrap">
                      มาสาย (ครั้ง / นาที)
                    </th>
                    <th className="py-3 px-3 text-right text-rose-700 whitespace-nowrap">
                      ไม่มา/ไม่พบสแกน (วัน)
                    </th>
                    <th className="py-3 pl-3 pr-5 text-right w-32 whitespace-nowrap">
                      สัดส่วนทันเวลา
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredRollups.map((emp, idx) => {
                    const absentDays = getAbsentDays(emp);
                    const pctOnTime =
                      emp.totalDaysTracked > 0
                        ? Math.round((emp.onTimeDays / emp.totalDaysTracked) * 100)
                        : 0;

                    const isAlert = isLateAlertMatch(emp);
                    const empPattern = patternSummary.alertsByKey.get(emp.key);
                    return (
                      <tr
                        key={emp.key}
                        className={`transition-colors ${
                          isAlert
                            ? 'bg-amber-50/70 hover:bg-amber-50'
                            : empPattern
                            ? 'bg-purple-50/40 hover:bg-purple-50/70'
                            : 'hover:bg-sky-50/40'
                        }`}
                      >
                        <td className="py-3 pl-5 pr-2 text-right font-mono text-slate-400 tabular-nums">
                          {idx + 1}
                        </td>
                        <td className="py-3 px-3 text-[13px] font-medium text-slate-900">
                          <div className="flex items-center gap-1.5 flex-wrap">
                            <button
                              type="button"
                              onClick={() =>
                                onOpenEmployeeProfile({
                                  fullName: emp.fullName,
                                  positionId: emp.positionId,
                                  positionTitle: emp.positionTitle,
                                  employmentType: emp.employmentType,
                                })
                              }
                              title="คลิกดูประวัติรายบุคคลและพิมพ์ A4"
                              className="inline-flex items-center gap-1 text-left font-medium text-[#123866] hover:text-[#1D6FEB] hover:underline cursor-pointer"
                            >
                              <User className="w-3.5 h-3.5 text-[#5883B3] shrink-0" />
                              <span>{emp.fullName}</span>
                            </button>
                            {isAlert && (
                              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-lg bg-rose-100 border border-rose-300 text-rose-800 text-[10px] font-semibold whitespace-nowrap">
                                <AlertTriangle className="w-3 h-3" />
                                เข้าเกณฑ์เตือน
                              </span>
                            )}
                            {empPattern?.findings.slice(0, 2).map((f, fIdx) => (
                              <span
                                key={`${emp.key}-row-${f.kind}-${fIdx}`}
                                title={f.detailText}
                                className={`inline-flex items-center px-2 py-0.5 rounded-lg text-[10px] font-semibold border whitespace-nowrap ${
                                  f.kind === 'consecutive_late'
                                    ? 'bg-rose-50 text-rose-800 border-rose-300'
                                    : f.kind === 'recurring_weekday'
                                    ? 'bg-purple-100 text-purple-900 border-purple-300'
                                    : f.kind === 'high_late_ratio'
                                    ? 'bg-amber-100 text-amber-900 border-amber-300'
                                    : 'bg-sky-100 text-[#1755A8] border-sky-300'
                                }`}
                              >
                                {f.badgeText}
                              </span>
                            ))}
                          </div>
                        </td>
                        <td className="py-3 px-3 text-xs text-slate-700 whitespace-nowrap">
                          {emp.employmentType}
                        </td>
                        <td className="py-3 px-3 text-xs text-slate-600">
                          {emp.positionTitle || 'ไม่ระบุตำแหน่ง'}
                        </td>
                        <td className="py-3 px-3 text-right font-mono tabular-nums text-emerald-700 font-semibold">
                          {emp.onTimeDays}
                        </td>
                        <td className="py-3 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                          {emp.lateCount > 0 ? (
                            <span className="text-amber-700 font-semibold">
                              {emp.lateCount} ครั้ง{' '}
                              <span className="text-slate-500 font-normal">
                                ({emp.totalLateMinutes} น.)
                              </span>
                            </span>
                          ) : (
                            <span className="text-slate-300">0</span>
                          )}
                        </td>
                        <td className="py-3 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                          {absentDays > 0 ? (
                            <span className="text-rose-700 font-semibold">
                              {absentDays}
                              {emp.explainedNoScanCount > 0 && (
                                <span className="text-slate-500 font-normal font-sans ml-1">
                                  (แจ้งเหตุผล {emp.explainedNoScanCount})
                                </span>
                              )}
                            </span>
                          ) : (
                            <span className="text-slate-300">0</span>
                          )}
                        </td>
                        <td className="py-3 pl-3 pr-5">
                          <div className="flex items-center justify-end gap-2">
                            <div className="h-1.5 w-14 bg-slate-100 rounded-full overflow-hidden">
                              <div
                                style={{ width: `${pctOnTime}%` }}
                                className="h-full bg-emerald-500 rounded-full"
                              />
                            </div>
                            <span className="font-mono text-[11px] text-slate-600 tabular-nums w-8 text-right">
                              {pctOnTime}%
                            </span>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            ) : tableView === 'fiscal_leave' ? (
              filteredFiscalLeaveSummaries.length === 0 ? (
                <div className="p-10 text-center text-xs text-[#557DA8]">
                  ไม่พบข้อมูลวันทำการในช่วง {fiscalPeriodLabel}
                </div>
              ) : (
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="clay-table-head border-b border-sky-200/70 text-[11px] text-[#476F9C] font-semibold">
                      <th className="py-3 pl-5 pr-2 w-10 text-right font-mono">#</th>
                      <th className="py-3 px-3 min-w-[210px]">
                        ชื่อ-สกุล (คลิกดูประวัติรายบุคคล)
                      </th>
                      <th className="py-3 px-3 min-w-[120px]">ประเภท</th>
                      <th className="py-3 px-2.5 text-right whitespace-nowrap">
                        วันบันทึก
                      </th>
                      <th className="py-3 px-2.5 text-right text-sky-900 whitespace-nowrap">
                        ลาป่วย
                      </th>
                      <th className="py-3 px-2.5 text-right text-indigo-900 whitespace-nowrap">
                        ลากิจ
                      </th>
                      <th className="py-3 px-2.5 text-right text-emerald-800 whitespace-nowrap">
                        ลาพักผ่อน
                      </th>
                      <th className="py-3 px-2.5 text-right text-[#123866] bg-sky-50/70 whitespace-nowrap">
                        รวมวันลา
                      </th>
                      <th className="py-3 px-2.5 text-right text-amber-800 whitespace-nowrap">
                        ราชการ/อบรม
                      </th>
                      <th className="py-3 px-2.5 text-right text-orange-800 whitespace-nowrap">
                        ลืมสแกน
                      </th>
                      <th className="py-3 px-2.5 text-right text-rose-700 whitespace-nowrap">
                        รอชี้แจง
                      </th>
                      <th className="py-3 pl-2.5 pr-5 text-right text-amber-800 whitespace-nowrap">
                        มาสาย ({m1.time})
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredFiscalLeaveSummaries.map((emp, idx) => (
                      <tr
                        key={emp.identityKey}
                        className="hover:bg-sky-50/40 transition-colors"
                      >
                        <td className="py-2.5 pl-5 pr-2 text-right font-mono text-slate-400 tabular-nums">
                          {idx + 1}
                        </td>
                        <td className="py-2.5 px-3">
                          <button
                            type="button"
                            onClick={() =>
                              onOpenEmployeeProfile({
                                fullName: emp.fullName,
                                positionId: emp.positionId,
                                positionTitle: emp.positionTitle,
                                employmentType: emp.employmentType,
                              })
                            }
                            title="คลิกดูประวัติรายบุคคลและพิมพ์ A4"
                            className="inline-flex items-center gap-1 text-left text-[13px] font-medium text-[#123866] hover:text-[#1D6FEB] hover:underline cursor-pointer"
                          >
                            <User className="w-3.5 h-3.5 text-[#5883B3] shrink-0" />
                            <span>{emp.fullName}</span>
                          </button>
                          <div className="text-[11px] text-slate-500 mt-0.5">
                            {emp.positionTitle || 'ไม่ระบุตำแหน่ง'}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 text-xs text-slate-700 whitespace-nowrap">
                          {emp.employmentType}
                        </td>
                        <td className="py-2.5 px-2.5 text-right font-mono tabular-nums text-slate-600">
                          {emp.totalDaysTracked}
                        </td>
                        <td className="py-2.5 px-2.5 text-right font-mono tabular-nums">
                          {emp.sickLeaveDays > 0 ? (
                            <span className="font-semibold text-sky-800">
                              {emp.sickLeaveDays}
                            </span>
                          ) : (
                            <span className="text-slate-300">0</span>
                          )}
                        </td>
                        <td className="py-2.5 px-2.5 text-right font-mono tabular-nums">
                          {emp.personalLeaveDays > 0 ? (
                            <span className="font-semibold text-indigo-800">
                              {emp.personalLeaveDays}
                            </span>
                          ) : (
                            <span className="text-slate-300">0</span>
                          )}
                        </td>
                        <td className="py-2.5 px-2.5 text-right font-mono tabular-nums">
                          {emp.vacationLeaveDays > 0 ? (
                            <span className="font-semibold text-emerald-700">
                              {emp.vacationLeaveDays}
                            </span>
                          ) : (
                            <span className="text-slate-300">0</span>
                          )}
                        </td>
                        <td className="py-2.5 px-2.5 text-right font-mono tabular-nums bg-sky-50/40 font-bold text-[#123866]">
                          {emp.totalLeaveDays}
                        </td>
                        <td className="py-2.5 px-2.5 text-right font-mono tabular-nums">
                          {emp.officialDutyDays > 0 ? (
                            <span className="font-semibold text-amber-800">
                              {emp.officialDutyDays}
                            </span>
                          ) : (
                            <span className="text-slate-300">0</span>
                          )}
                        </td>
                        <td className="py-2.5 px-2.5 text-right font-mono tabular-nums">
                          {emp.forgotScanDays > 0 ? (
                            <span className="font-semibold text-orange-700">
                              {emp.forgotScanDays}
                            </span>
                          ) : (
                            <span className="text-slate-300">0</span>
                          )}
                        </td>
                        <td className="py-2.5 px-2.5 text-right font-mono tabular-nums">
                          {emp.unexplainedMissingDays > 0 ? (
                            <span className="font-semibold text-rose-700">
                              {emp.unexplainedMissingDays}
                            </span>
                          ) : (
                            <span className="text-slate-300">0</span>
                          )}
                        </td>
                        <td className="py-2.5 pl-2.5 pr-5 text-right font-mono tabular-nums whitespace-nowrap">
                          {emp.lateCount1 > 0 ? (
                            <span className="font-semibold text-amber-700">
                              {emp.lateCount1} ครั้ง ({emp.lateMinutes1} น.)
                            </span>
                          ) : (
                            <span className="text-slate-300">0</span>
                          )}
                        </td>
                      </tr>
                    ))}
                    <tr className="bg-[#EBF5FF]/80 font-bold text-[#123866]">
                      <td colSpan={4} className="py-3 pl-5 pr-3 text-right">
                        รวมทั้งหมด ({filteredFiscalLeaveSummaries.length} คน)
                      </td>
                      <td className="py-3 px-2.5 text-right font-mono tabular-nums text-sky-900">
                        {fiscalLeaveTotals.sick}
                      </td>
                      <td className="py-3 px-2.5 text-right font-mono tabular-nums text-indigo-900">
                        {fiscalLeaveTotals.personal}
                      </td>
                      <td className="py-3 px-2.5 text-right font-mono tabular-nums text-emerald-800">
                        {fiscalLeaveTotals.vacation}
                      </td>
                      <td className="py-3 px-2.5 text-right font-mono tabular-nums bg-sky-100/70">
                        {fiscalLeaveTotals.totalLeave}
                      </td>
                      <td className="py-3 px-2.5 text-right font-mono tabular-nums text-amber-900">
                        {fiscalLeaveTotals.official}
                      </td>
                      <td className="py-3 px-2.5 text-right font-mono tabular-nums text-orange-800">
                        {fiscalLeaveTotals.forgot}
                      </td>
                      <td className="py-3 px-2.5 text-right font-mono tabular-nums text-rose-700">
                        {fiscalLeaveTotals.unexplained}
                      </td>
                      <td className="py-3 pl-2.5 pr-5 text-right font-mono tabular-nums text-amber-800 whitespace-nowrap">
                        {fiscalLeaveTotals.late1} ครั้ง ({fiscalLeaveTotals.lateMin1} น.)
                      </td>
                    </tr>
                  </tbody>
                </table>
              )
            ) : (
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="clay-table-head border-b border-sky-100 text-[11px] text-[#3B5F88] font-semibold">
                    <th className="py-3 pl-5 pr-3 sticky left-0 bg-[#EBF5FF] z-10 min-w-[220px] border-r border-sky-100">
                      ชื่อ-สกุล / ตำแหน่ง · ประเภท
                    </th>
                    {monthSnapshots.map((day) => (
                      <th
                        key={day.dateKey}
                        className="py-3 px-3 text-center font-mono tabular-nums whitespace-nowrap min-w-[84px]"
                      >
                        {day.thaiDateLabel.slice(0, 5)}
                      </th>
                    ))}
                    <th className="py-3 pl-3 pr-5 text-right whitespace-nowrap">
                      สรุปมาสาย
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-sky-100/70">
                  {filteredRollups.map((emp) => (
                    <tr
                      key={emp.key}
                      className="transition-colors hover:bg-sky-50/50"
                    >
                      <td className="py-2.5 pl-5 pr-3 sticky left-0 bg-white/95 z-10 border-r border-sky-100/70">
                        <button
                          type="button"
                          onClick={() =>
                            onOpenEmployeeProfile({
                              fullName: emp.fullName,
                              positionId: emp.positionId,
                              positionTitle: emp.positionTitle,
                              employmentType: emp.employmentType,
                            })
                          }
                          title="คลิกดูประวัติรายบุคคลและพิมพ์ A4"
                          className="text-left text-[13px] font-medium text-[#143254] hover:text-[#1D6FEB] hover:underline truncate max-w-[230px] block cursor-pointer"
                        >
                          {emp.fullName}
                        </button>
                        <div className="text-[11px] text-slate-500 truncate max-w-[230px] mt-0.5">
                          {emp.positionTitle || 'ไม่ระบุตำแหน่ง'} ·{' '}
                          {emp.employmentType}
                        </div>
                      </td>
                      {monthSnapshots.map((day) => {
                        const cell = emp.dailyMap[day.dateKey];
                        return (
                          <td
                            key={day.dateKey}
                            className="py-2.5 px-3 text-center whitespace-nowrap"
                          >
                            {cell ? renderMatrixCell(cell, auditMode) : '—'}
                          </td>
                        );
                      })}
                      <td className="py-2.5 pl-3 pr-5 text-right font-mono tabular-nums whitespace-nowrap">
                        {emp.lateCount > 0 ? (
                          <span className="text-amber-700 font-semibold">
                            {emp.lateCount} ครั้ง ({emp.totalLateMinutes} น.)
                          </span>
                        ) : (
                          <span className="text-slate-300">—</span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        </section>
      )}
    </div>
  );
}
