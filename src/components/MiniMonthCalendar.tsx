import { useMemo } from 'react';
import { CalendarDays, ChevronLeft, ChevronRight, X } from 'lucide-react';
import { formatThaiMonthLabel } from '../utils/dailyArchive';
import {
  THAI_WEEKDAY_HEADERS,
  buildMonthCalendarGrid,
  shiftMonthKey,
  type WeekFilterValue,
} from '../utils/dateCalendar';
import type { PublicHoliday } from '../utils/adminSettings';

export interface CalendarDayMeta {
  dateKey: string;
  thaiDateLabel: string;
  lateCount: number;
  missingCount: number;
  onTimeCount: number;
}

interface MiniMonthCalendarProps {
  monthKey: string;
  availableMonths: string[];
  dayMetaByDateKey: Map<string, CalendarDayMeta>;
  holidays?: PublicHoliday[];
  activeDateKey: string | null;
  highlightedWeek?: WeekFilterValue;
  onChangeMonth: (monthKey: string) => void;
  onSelectDateKey: (dateKey: string) => void;
  onClose?: () => void;
}

export function MiniMonthCalendar({
  monthKey,
  availableMonths,
  dayMetaByDateKey,
  holidays = [],
  activeDateKey,
  highlightedWeek = 'all',
  onChangeMonth,
  onSelectDateKey,
  onClose,
}: MiniMonthCalendarProps) {
  const cells = useMemo(() => buildMonthCalendarGrid(monthKey), [monthKey]);

  const holidayByDateKey = useMemo(
    () => new Map(holidays.map((h) => [h.dateKey, h])),
    [holidays]
  );

  const monthRecordedCount = useMemo(() => {
    let count = 0;
    for (const c of cells) {
      if (c && dayMetaByDateKey.has(c.dateKey)) count++;
    }
    return count;
  }, [cells, dayMetaByDateKey]);

  return (
    <div className="rounded-[20px] bg-white border-2 border-[#7DB7F8] p-4 shadow-[0_8px_22px_-10px_rgba(32,102,190,0.22)] space-y-3">
      {/* Header: Month navigation + Quick month chips + Close */}
      <div className="flex flex-wrap items-center justify-between gap-2 pb-2.5 border-b-2 border-[#DCEBFF]">
        <div className="flex items-center gap-2">
          <CalendarDays className="w-4 h-4 text-[#1D6FEB] shrink-0" />
          <span className="font-display text-sm font-semibold text-[#123866]">
            ปฏิทินเดือน {formatThaiMonthLabel(monthKey)}
          </span>
          <span className="text-[11px] font-mono tabular-nums px-2 py-0.5 rounded-lg bg-[#E6F4FF] border border-[#96C7FA] text-[#1755A8] font-semibold">
            มีข้อมูล {monthRecordedCount} วัน
          </span>
        </div>

        <div className="flex items-center gap-1.5">
          {availableMonths.length > 1 && (
            <select
              aria-label="สลับเดือนในปฏิทิน"
              value={monthKey}
              onChange={(e) => onChangeMonth(e.target.value)}
              className="clay-input px-2.5 py-1 text-xs font-medium"
            >
              {availableMonths.map((mk) => (
                <option key={mk} value={mk}>
                  {formatThaiMonthLabel(mk)}
                </option>
              ))}
            </select>
          )}
          <button
            type="button"
            aria-label="เดือนก่อนหน้า"
            onClick={() => onChangeMonth(shiftMonthKey(monthKey, -1))}
            className="clay-btn-secondary p-1.5"
          >
            <ChevronLeft className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            aria-label="เดือนถัดไป"
            onClick={() => onChangeMonth(shiftMonthKey(monthKey, 1))}
            className="clay-btn-secondary p-1.5"
          >
            <ChevronRight className="w-3.5 h-3.5" />
          </button>
          {onClose && (
            <button
              type="button"
              aria-label="ปิดปฏิทิน"
              onClick={onClose}
              className="clay-btn-secondary p-1.5 text-[#557DA8] hover:text-[#123866]"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          )}
        </div>
      </div>

      {/* Weekday Column Headers */}
      <div className="grid grid-cols-7 gap-1.5 text-center">
        {THAI_WEEKDAY_HEADERS.map((wd, idx) => (
          <div
            key={wd}
            className={`text-[11px] font-semibold py-1 rounded-lg ${
              idx === 0 || idx === 6
                ? 'text-rose-600 bg-rose-50/70'
                : 'text-[#3B6491] bg-[#EDF5FF]'
            }`}
          >
            {wd}
          </div>
        ))}
      </div>

      {/* Days Grid */}
      <div className="grid grid-cols-7 gap-1.5">
        {cells.map((cell, index) => {
          if (!cell) {
            return <div key={`empty-${index}`} className="h-12 sm:h-14" />;
          }

          const meta = dayMetaByDateKey.get(cell.dateKey);
          const holiday = holidayByDateKey.get(cell.dateKey);
          const isActive = activeDateKey === cell.dateKey;
          const isInHighlightedWeek =
            highlightedWeek === 'all' || cell.weekOfMonth === highlightedWeek;

          if (!meta) {
            if (holiday) {
              return (
                <div
                  key={cell.dateKey}
                  title={`วันหยุดราชการ: ${holiday.label}`}
                  className={`h-12 sm:h-14 rounded-xl border-2 px-1.5 py-1 flex flex-col justify-between select-none bg-[#F5EEFF] border-[#B68AF7] text-purple-950 ${
                    !isInHighlightedWeek ? 'opacity-50' : ''
                  }`}
                >
                  <div className="flex items-center justify-between gap-1">
                    <span className="font-mono text-xs font-bold tabular-nums leading-none">
                      {cell.day}
                    </span>
                    <span className="text-[9px] font-semibold px-1 rounded bg-purple-200 text-purple-900">
                      หยุด
                    </span>
                  </div>
                  <div className="text-[9px] font-medium truncate text-purple-800 leading-tight">
                    {holiday.label}
                  </div>
                </div>
              );
            }

            return (
              <div
                key={cell.dateKey}
                className={`h-12 sm:h-14 rounded-xl border px-1.5 py-1 flex flex-col justify-between select-none ${
                  cell.isWeekend
                    ? 'bg-rose-50/30 border-rose-100 text-rose-300'
                    : 'bg-slate-50/60 border-slate-200/70 text-slate-400'
                } ${!isInHighlightedWeek ? 'opacity-45' : ''}`}
              >
                <span className="font-mono text-xs tabular-nums leading-none">
                  {cell.day}
                </span>
                <span className="text-[9px] text-center opacity-60">—</span>
              </div>
            );
          }

          const hasLate = meta.lateCount > 0;

          return (
            <button
              key={cell.dateKey}
              type="button"
              onClick={() => onSelectDateKey(cell.dateKey)}
              title={`${meta.thaiDateLabel}${holiday ? ` (วันหยุด: ${holiday.label})` : ''} · ทันเวลา ${meta.onTimeCount} · สาย ${meta.lateCount} · ไม่พบสแกน ${meta.missingCount}`}
              className={`h-12 sm:h-14 rounded-xl border-2 px-1.5 py-1 flex flex-col justify-between text-left transition-all cursor-pointer ${
                isActive
                  ? 'bg-[#1D6FEB] border-[#0E4CB5] text-white shadow-[0_6px_14px_-4px_rgba(29,111,235,0.5)]'
                  : holiday
                  ? 'bg-[#F5EEFF] border-[#9B63F2] text-purple-950 hover:border-purple-700 hover:-translate-y-0.5'
                  : hasLate
                  ? 'bg-[#FFFBE0] border-[#F2BE36] text-amber-950 hover:border-[#D97706] hover:-translate-y-0.5'
                  : 'bg-[#E8FCEF] border-[#5BDCA3] text-emerald-950 hover:border-[#059669] hover:-translate-y-0.5'
              } ${!isInHighlightedWeek && !isActive ? 'opacity-50' : ''}`}
            >
              <div className="flex items-center justify-between gap-1">
                <span className="font-mono text-xs font-bold tabular-nums leading-none">
                  {cell.day}
                </span>
                {holiday ? (
                  <span
                    className={`text-[9px] font-semibold px-1 rounded ${
                      isActive
                        ? 'bg-white/25 text-white'
                        : 'bg-purple-200 text-purple-900'
                    }`}
                  >
                    หยุด
                  </span>
                ) : (
                  <span
                    aria-hidden="true"
                    className={`w-1.5 h-1.5 rounded-full ${
                      isActive
                        ? 'bg-white'
                        : hasLate
                        ? 'bg-amber-500'
                        : 'bg-emerald-500'
                    }`}
                  />
                )}
              </div>

              <div
                className={`text-[10px] font-mono tabular-nums truncate leading-tight font-semibold ${
                  isActive
                    ? 'text-sky-100'
                    : holiday
                    ? 'text-purple-800'
                    : hasLate
                    ? 'text-amber-800'
                    : 'text-emerald-700'
                }`}
              >
                {hasLate ? `สาย ${meta.lateCount}` : `ปกติ ${meta.onTimeCount}`}
              </div>
            </button>
          );
        })}
      </div>

      {/* Compact Legend */}
      <div className="pt-2 border-t border-[#DCEBFF] flex flex-wrap items-center justify-between gap-2 text-[11px] text-[#4C7098]">
        <div className="flex flex-wrap items-center gap-3">
          <span className="inline-flex items-center gap-1.5">
            <span className="w-3 h-3 rounded bg-[#E8FCEF] border-2 border-[#5BDCA3]" />
            มีข้อมูล (ไม่มีสาย)
          </span>
          <span className="inline-flex items-center gap-1.5">
            <span className="w-3 h-3 rounded bg-[#FFFBE0] border-2 border-[#F2BE36]" />
            มีข้อมูล (พบผู้มาสาย)
          </span>
          <span className="inline-flex items-center gap-1.5">
            <span className="w-3 h-3 rounded bg-[#F5EEFF] border-2 border-[#B68AF7]" />
            วันหยุดราชการ
          </span>
          <span className="inline-flex items-center gap-1.5">
            <span className="w-3 h-3 rounded bg-[#1D6FEB] border-2 border-[#0E4CB5]" />
            วันที่กำลังแสดงผล
          </span>
          <span className="inline-flex items-center gap-1.5">
            <span className="w-3 h-3 rounded bg-slate-50 border border-slate-300" />
            ยังไม่มีข้อมูล
          </span>
        </div>
        <span className="text-[#23548E] font-medium">
          คลิกวันที่ที่มีข้อมูลเพื่อเปิดดูทันที
        </span>
      </div>
    </div>
  );
}
