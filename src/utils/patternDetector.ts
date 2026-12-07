import type { AttendanceRules } from '../types/attendance';
import {
  compareEmploymentTypes,
  type DailyAuditSnapshot,
  type EmployeeMonthlyRollup,
} from './dailyArchive';
import { getMorningSlotMeta, timeToMinutes } from './matcher';

export type LatePatternKind =
  | 'consecutive_late'
  | 'recurring_weekday'
  | 'near_deadline'
  | 'high_late_ratio';

export type PatternSeverity = 'high' | 'medium';

export interface LatePatternFinding {
  kind: LatePatternKind;
  severity: PatternSeverity;
  badgeText: string;
  detailText: string;
}

export interface EmployeePatternAlert {
  employeeKey: string;
  fullName: string;
  employmentType: string;
  positionTitle: string;
  lateCount: number;
  totalLateMinutes: number;
  maxConsecutiveLate: number;
  nearDeadlineCount: number;
  topLateWeekdayLabel: string | null;
  topLateWeekdayCount: number;
  findings: LatePatternFinding[];
  severity: PatternSeverity;
  score: number;
}

export interface PatternDetectionSummary {
  alertsByKey: Map<string, EmployeePatternAlert>;
  flaggedEmployees: EmployeePatternAlert[];
  counts: {
    totalFlagged: number;
    consecutiveLate: number;
    recurringWeekday: number;
    nearDeadline: number;
    highLateRatio: number;
  };
  deadlineWindowLabel: string;
}

const THAI_WEEKDAY_FULL = [
  'วันอาทิตย์',
  'วันจันทร์',
  'วันอังคาร',
  'วันพุธ',
  'วันพฤหัสบดี',
  'วันศุกร์',
  'วันเสาร์',
];

function getWeekdayIndexFromDateKey(dateKey: string): number | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateKey);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  if (Number.isNaN(d.getTime())) return null;
  return d.getDay();
}

function formatDateKeyShortThai(dateKey: string): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateKey);
  if (!m) return dateKey;
  return `${m[3]}/${m[2]}`;
}

function minutesToHHMM(totalMinutes: number): string {
  const safe = Math.max(0, totalMinutes);
  const hh = Math.floor(safe / 60);
  const mm = safe % 60;
  return `${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`;
}

export function detectLatePatterns(
  rollups: EmployeeMonthlyRollup[],
  snapshots: DailyAuditSnapshot[],
  rules: AttendanceRules
): PatternDetectionSummary {
  const sortedDates = [...snapshots]
    .map((s) => s.dateKey)
    .sort((a, b) => a.localeCompare(b));

  const activeMeta = getMorningSlotMeta(rules, rules.activeMorningSlot);
  const startMin =
    (timeToMinutes(activeMeta.time) ?? 8 * 60 + 30) +
    Math.max(0, rules.lateGraceMinutes || 0);
  const nearWindowStart = Math.max(0, startMin - 5);
  const deadlineWindowLabel = `${minutesToHHMM(nearWindowStart)}–${minutesToHHMM(
    startMin
  )} น.`;

  const minNearDaysThreshold = sortedDates.length >= 5 ? 3 : 2;

  const alertsByKey = new Map<string, EmployeePatternAlert>();
  const flaggedEmployees: EmployeePatternAlert[] = [];

  let consecutiveLate = 0;
  let recurringWeekday = 0;
  let nearDeadline = 0;
  let highLateRatio = 0;

  for (const emp of rollups) {
    let currentStreak = 0;
    let maxStreak = 0;
    let currentStreakDates: string[] = [];
    let bestStreakDates: string[] = [];

    const weekdayLateCounts = new Map<number, number>();
    let nearDeadlineCount = 0;
    let presentDays = 0;

    for (const dateKey of sortedDates) {
      const cell = emp.dailyMap[dateKey];
      if (!cell) continue;

      const isLate =
        cell.status === 'late' || cell.status === 'late_and_early_out';
      const isPresent = isLate || cell.status === 'on_time' || cell.status === 'early_out';

      if (isPresent) presentDays++;

      if (isLate) {
        currentStreak++;
        currentStreakDates.push(dateKey);
        if (currentStreak > maxStreak) {
          maxStreak = currentStreak;
          bestStreakDates = [...currentStreakDates];
        }

        const wd = getWeekdayIndexFromDateKey(dateKey);
        if (wd !== null) {
          weekdayLateCounts.set(wd, (weekdayLateCounts.get(wd) ?? 0) + 1);
        }
      } else {
        currentStreak = 0;
        currentStreakDates = [];

        // Check near-deadline borderline scans on on-time days
        if (cell.status === 'on_time' && cell.firstTime) {
          const scanMin = timeToMinutes(cell.firstTime);
          if (
            scanMin !== null &&
            scanMin >= nearWindowStart &&
            scanMin <= startMin
          ) {
            nearDeadlineCount++;
          }
        }
      }
    }

    const findings: LatePatternFinding[] = [];
    let score = 0;

    // 1. Consecutive Late Streak (>= 2 consecutive workdays)
    if (maxStreak >= 2) {
      const sev: PatternSeverity = maxStreak >= 3 ? 'high' : 'medium';
      const rangeText =
        bestStreakDates.length >= 2
          ? ` (${formatDateKeyShortThai(bestStreakDates[0])}–${formatDateKeyShortThai(
              bestStreakDates[bestStreakDates.length - 1]
            )})`
          : '';
      findings.push({
        kind: 'consecutive_late',
        severity: sev,
        badgeText: `สายติดกัน ${maxStreak} วัน`,
        detailText: `มาสายต่อเนื่อง ${maxStreak} วันทำการติดต่อกัน${rangeText}`,
      });
      score += sev === 'high' ? 40 + maxStreak * 5 : 22;
      consecutiveLate++;
    }

    // 2. Recurring Weekday Pattern (>= 2 times on the same weekday)
    let topWeekday: number | null = null;
    let topWeekdayCount = 0;
    for (const [wd, count] of weekdayLateCounts.entries()) {
      if (count > topWeekdayCount) {
        topWeekday = wd;
        topWeekdayCount = count;
      }
    }
    const topLateWeekdayLabel =
      topWeekday !== null ? THAI_WEEKDAY_FULL[topWeekday] : null;

    if (topLateWeekdayLabel && topWeekdayCount >= 2) {
      const sev: PatternSeverity = topWeekdayCount >= 3 ? 'high' : 'medium';
      findings.push({
        kind: 'recurring_weekday',
        severity: sev,
        badgeText: `มักสาย${topLateWeekdayLabel} (${topWeekdayCount} ครั้ง)`,
        detailText: `พบมาสายซ้ำใน${topLateWeekdayLabel} รวม ${topWeekdayCount} ครั้ง`,
      });
      score += sev === 'high' ? 30 + topWeekdayCount * 3 : 18;
      recurringWeekday++;
    }

    // 3. High Late Ratio (>= 50% of present days when >= 2 late days & >= 2 present days)
    if (
      presentDays >= 2 &&
      emp.lateCount >= 2 &&
      emp.lateCount / presentDays >= 0.5
    ) {
      const pct = Math.round((emp.lateCount / presentDays) * 100);
      findings.push({
        kind: 'high_late_ratio',
        severity: 'high',
        badgeText: `สาย ${pct}% ของวันมาทำงาน`,
        detailText: `มาสาย ${emp.lateCount} จาก ${presentDays} วันที่มาปฏิบัติงาน (${pct}%)`,
      });
      score += 28;
      highLateRatio++;
    }

    // 4. Near-Deadline Borderline Scans (within last 5 mins before start time)
    if (nearDeadlineCount >= minNearDaysThreshold) {
      findings.push({
        kind: 'near_deadline',
        severity: 'medium',
        badgeText: `เฉียดเส้นตาย ${nearDeadlineCount} วัน`,
        detailText: `สแกนเข้างานช่วง ${deadlineWindowLabel} จำนวน ${nearDeadlineCount} วัน`,
      });
      score += 12 + nearDeadlineCount * 2;
      nearDeadline++;
    }

    if (findings.length > 0) {
      const severity: PatternSeverity = findings.some(
        (f) => f.severity === 'high'
      )
        ? 'high'
        : 'medium';

      const alert: EmployeePatternAlert = {
        employeeKey: emp.key,
        fullName: emp.fullName,
        employmentType: emp.employmentType,
        positionTitle: emp.positionTitle,
        lateCount: emp.lateCount,
        totalLateMinutes: emp.totalLateMinutes,
        maxConsecutiveLate: maxStreak,
        nearDeadlineCount,
        topLateWeekdayLabel,
        topLateWeekdayCount: topWeekdayCount,
        findings,
        severity,
        score,
      };
      alertsByKey.set(emp.key, alert);
      flaggedEmployees.push(alert);
    }
  }

  flaggedEmployees.sort(
    (a, b) =>
      b.score - a.score ||
      b.lateCount - a.lateCount ||
      compareEmploymentTypes(a.employmentType, b.employmentType) ||
      a.fullName.localeCompare(b.fullName, 'th')
  );

  return {
    alertsByKey,
    flaggedEmployees,
    counts: {
      totalFlagged: flaggedEmployees.length,
      consecutiveLate,
      recurringWeekday,
      nearDeadline,
      highLateRatio,
    },
    deadlineWindowLabel,
  };
}
