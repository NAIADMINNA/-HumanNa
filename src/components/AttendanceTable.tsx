import { useMemo, useState } from 'react';
import {
  AlertCircle,
  CalendarRange,
  Check,
  CheckCircle2,
  Clock,
  HelpCircle,
  MinusCircle,
  Pencil,
  Search,
  X,
  XCircle,
} from 'lucide-react';
import type {
  AttendanceStatus,
  AuditMode,
  MatchedAttendanceRecord,
} from '../types/attendance';
import { formatDurationThai, getStatusLabel } from '../utils/matcher';
import {
  QUICK_REASON_PRESETS,
  classifyRemarkCategory,
  summarizeRemarkCategories,
} from '../utils/adminSettings';
import type { StatusFilter } from './SummaryStrip';

interface AttendanceTableProps {
  records: MatchedAttendanceRecord[];
  auditMode: AuditMode;
  hasEveningData: boolean;
  statusFilter: StatusFilter;
  onStatusFilterChange: (filter: StatusFilter) => void;
  employmentTypes: string[];
  onConfirmId: (recordKey: string, pdfId: string) => void;
  onUpdateRemark: (recordKey: string, remark: string) => void;
  onOpenBatchLeave?: (record: MatchedAttendanceRecord) => void;
  onOpenEmployeeProfile?: (target: {
    fullName: string;
    positionId?: string;
    positionTitle?: string;
    employmentType?: string;
  }) => void;
}

const INLINE_QUICK_PRESETS = QUICK_REASON_PRESETS.slice(0, 6);

function StatusDisplay({
  status,
  auditMode,
  lateMinutes,
  earlyLeaveMinutes,
}: {
  status: AttendanceStatus;
  auditMode: AuditMode;
  lateMinutes: number;
  earlyLeaveMinutes: number;
}) {
  const label = getStatusLabel(status, auditMode);
  switch (status) {
    case 'on_time':
      return (
        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-700 whitespace-nowrap">
          <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
          <span>{label}</span>
        </span>
      );
    case 'late':
      return (
        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700 whitespace-nowrap">
          <Clock className="w-3.5 h-3.5 shrink-0" />
          <span>
            {label} <span className="font-mono tabular-nums">(+{lateMinutes} น.)</span>
          </span>
        </span>
      );
    case 'early_out':
      return (
        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700 whitespace-nowrap">
          <Clock className="w-3.5 h-3.5 shrink-0" />
          <span>
            {label}{' '}
            <span className="font-mono tabular-nums">(-{earlyLeaveMinutes} น.)</span>
          </span>
        </span>
      );
    case 'late_and_early_out':
      return (
        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-rose-700 whitespace-nowrap">
          <AlertCircle className="w-3.5 h-3.5 shrink-0" />
          <span>
            สาย +{lateMinutes} / ออกก่อน -{earlyLeaveMinutes} น.
          </span>
        </span>
      );
    case 'incomplete_scan':
      return (
        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-orange-700 whitespace-nowrap">
          <AlertCircle className="w-3.5 h-3.5 shrink-0" />
          <span>{label}</span>
        </span>
      );
    case 'no_scan':
      return (
        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-rose-700 whitespace-nowrap">
          <XCircle className="w-3.5 h-3.5 shrink-0" />
          <span>{label}</span>
        </span>
      );
    case 'not_in_pdf':
      return (
        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-500 whitespace-nowrap">
          <MinusCircle className="w-3.5 h-3.5 shrink-0" />
          <span>{label}</span>
        </span>
      );
  }
}

export function AttendanceTable({
  records,
  auditMode,
  hasEveningData,
  statusFilter,
  onStatusFilterChange,
  employmentTypes,
  onConfirmId,
  onUpdateRemark,
  onOpenBatchLeave,
  onOpenEmployeeProfile,
}: AttendanceTableProps) {
  const isMorning = auditMode === 'morning';
  const showEveningColumn = !isMorning || hasEveningData;
  const totalColumnCount = isMorning ? (showEveningColumn ? 7 : 6) : 8;
  const [searchQuery, setSearchQuery] = useState('');
  const [typeFilter, setTypeFilter] = useState<string>('all');
  const [editingKey, setEditingKey] = useState<string | null>(null);
  const [draftRemark, setDraftRemark] = useState('');

  const remarkStats = useMemo(() => summarizeRemarkCategories(records), [records]);

  const pendingCount = useMemo(
    () =>
      records.filter((r) => {
        const needsReview =
          r.status === 'incomplete_scan' ||
          r.status === 'no_scan' ||
          r.status === 'late' ||
          r.status === 'early_out' ||
          r.status === 'late_and_early_out';
        return needsReview && !r.remark.trim();
      }).length,
    [records]
  );

  const filteredRecords = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return records.filter((r) => {
      if (statusFilter !== 'all') {
        if (statusFilter === 'pending_action') {
          const needsReview =
            r.status === 'incomplete_scan' ||
            r.status === 'no_scan' ||
            r.status === 'late' ||
            r.status === 'early_out' ||
            r.status === 'late_and_early_out';
          if (!needsReview || r.remark.trim() !== '') return false;
        } else if (statusFilter === 'late') {
          if (r.status !== 'late' && r.status !== 'late_and_early_out') return false;
        } else if (statusFilter === 'early_out') {
          if (r.status !== 'early_out' && r.status !== 'late_and_early_out')
            return false;
        } else if (r.status !== statusFilter) {
          return false;
        }
      }

      if (typeFilter !== 'all' && r.employee.employmentType !== typeFilter) {
        return false;
      }

      if (q) {
        const hay = [
          r.employee.positionId,
          r.resolvedId,
          r.employee.fullName,
          r.employee.positionTitle,
          r.employee.employmentType,
          r.remark,
        ]
          .join(' ')
          .toLowerCase();
        if (!hay.includes(q)) return false;
      }

      return true;
    });
  }, [records, statusFilter, typeFilter, searchQuery]);

  const filterTabs: Array<{ id: StatusFilter; label: string }> = [
    { id: 'all', label: 'ทั้งหมด' },
    { id: 'pending_action', label: `รอใส่หมายเหตุ (${pendingCount})` },
    { id: 'on_time', label: isMorning ? 'เข้างานทันเวลา' : 'มาปกติ' },
    { id: 'late', label: 'มาสาย' },
    { id: 'incomplete_scan', label: isMorning ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ' },
    { id: 'no_scan', label: 'ช่องเวลาว่างใน PDF' },
    { id: 'not_in_pdf', label: 'ไม่มีชื่อใน PDF' },
  ];

  const startEditRemark = (record: MatchedAttendanceRecord) => {
    setEditingKey(record.key);
    setDraftRemark(record.remark);
  };

  const commitRemark = (key: string) => {
    onUpdateRemark(key, draftRemark.trim());
    setEditingKey(null);
  };

  return (
    <section className="clay-card overflow-hidden">
      {/* Table Toolbar */}
      <div className="p-4 lg:px-5 border-b border-sky-100 flex flex-col gap-3 xl:flex-row xl:items-center xl:justify-between">
        {/* Segmented Filter Control */}
        <div
          role="tablist"
          aria-label="กรองตามสถานะการมาทำงาน"
          className="flex items-center gap-1 p-1 clay-track overflow-x-auto"
        >
          {filterTabs.map((tab) => {
            const active = statusFilter === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                role="tab"
                aria-selected={active}
                onClick={() => onStatusFilterChange(tab.id)}
                className={`px-3 py-1.5 text-xs font-medium transition-all whitespace-nowrap shrink-0 ${
                  active
                    ? 'clay-tab-active font-semibold'
                    : 'text-[#426A99] hover:text-[#154A9B]'
                }`}
              >
                {tab.label}
              </button>
            );
          })}
        </div>

        {/* Search & Employment Type Select */}
        <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2.5">
          <div className="relative flex-1 sm:w-64">
            <Search className="w-4 h-4 text-[#5883B3] absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="ค้นหาเลขตำแหน่ง, ชื่อ-สกุล, ตำแหน่ง..."
              className="clay-input w-full pl-9 pr-3 py-2 text-xs placeholder:text-[#7A9EC4]"
            />
          </div>

          <select
            aria-label="กรองตามประเภทบุคลากร"
            value={typeFilter}
            onChange={(e) => setTypeFilter(e.target.value)}
            className="clay-input px-3 py-2 text-xs"
          >
            <option value="all">ประเภทบุคลากร: ทั้งหมด</option>
            {employmentTypes.map((t) => (
              <option key={t} value={t}>
                {t}
              </option>
            ))}
          </select>
        </div>
      </div>

      {/* Results count & Explained Leave vs Unexplained Missing Breakdown */}
      <div className="px-5 py-2.5 clay-table-head border-b border-sky-200/70 flex flex-wrap items-center justify-between gap-2 text-xs text-[#476F9C]">
        <div className="flex flex-wrap items-center gap-x-3 gap-y-1">
          <span>
            แสดงผล{' '}
            <strong className="font-mono text-[#123866] tabular-nums">
              {filteredRecords.length}
            </strong>{' '}
            จากทั้งหมด{' '}
            <strong className="font-mono text-[#123866] tabular-nums">
              {records.length}
            </strong>{' '}
            รายการ
          </span>
          {(remarkStats.explainedCount > 0 ||
            remarkStats.unexplainedMissingCount > 0) && (
            <>
              <span className="text-sky-300" aria-hidden="true">
                ·
              </span>
              <span className="text-emerald-800 font-medium font-mono tabular-nums">
                ระบุเหตุผลแล้ว {remarkStats.explainedCount} คน
                {remarkStats.explainedCount > 0 && (
                  <span className="font-sans font-normal text-[#4C7098] ml-1">
                    (ลา {remarkStats.leaveCount} · ไปราชการ/อบรม{' '}
                    {remarkStats.officialDutyCount} · ลืมสแกน{' '}
                    {remarkStats.forgotScanCount})
                  </span>
                )}
              </span>
              <span className="text-sky-300" aria-hidden="true">
                ·
              </span>
              <span className="text-rose-700 font-medium font-mono tabular-nums">
                ไม่พบสแกน (ยังไม่ระบุเหตุผล) {remarkStats.unexplainedMissingCount} คน
              </span>
            </>
          )}
        </div>
        {(searchQuery || statusFilter !== 'all' || typeFilter !== 'all') && (
          <button
            type="button"
            onClick={() => {
              setSearchQuery('');
              setTypeFilter('all');
              onStatusFilterChange('all');
            }}
            className="text-[#1E6EE8] hover:underline font-medium whitespace-nowrap"
          >
            ล้างตัวกรอง
          </button>
        )}
      </div>

      {/* High-Density Data Grid */}
      <div className="overflow-x-auto">
        <table className="w-full text-left border-collapse">
          <thead>
            <tr className="clay-table-head border-b border-sky-100 text-[11px] font-semibold text-[#3B5F88]">
              <th className="py-3 pl-5 pr-2 w-12 text-right font-mono">#</th>
              <th className="py-3 px-3 w-32">เลขตำแหน่ง</th>
              <th className="py-3 px-3 min-w-[230px]">ชื่อ-สกุล / ตำแหน่ง</th>
              <th
                className={`py-3 px-3 w-28 text-right ${
                  isMorning ? 'text-[#1E6EE8]' : ''
                }`}
              >
                {isMorning ? 'เวลาเข้างาน (เช้า)' : 'เวลาแรก'}
              </th>
              {showEveningColumn && (
                <th className="py-3 px-3 w-32 text-right">
                  {isMorning ? 'เวลาออก (รอบเย็น)' : 'เวลาสุดท้าย'}
                </th>
              )}
              {!isMorning && (
                <th className="py-3 px-3 w-28 text-right">ชั่วโมงทำงาน</th>
              )}
              <th className="py-3 px-3 w-44">สถานะตรวจสอบ</th>
              <th className="py-3 pl-3 pr-5 min-w-[210px]">หมายเหตุ / ตรวจสอบ</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-sky-100/70 text-sm">
            {filteredRecords.length === 0 ? (
              <tr>
                <td
                  colSpan={totalColumnCount}
                  className="py-12 text-center text-slate-500 text-sm"
                >
                  ไม่พบรายชื่อบุคลากรที่ตรงกับเงื่อนไขการค้นหา
                </td>
              </tr>
            ) : (
              filteredRecords.map((r, idx) => {
                const isNeedsConfirm =
                  !r.idConfirmed &&
                  (r.matchMethod === 'name_missing_id' ||
                    r.matchMethod === 'name_mismatched_id');

                return (
                  <tr
                    key={r.key}
                    className="hover:bg-sky-50/40 transition-colors align-top"
                  >
                    <td className="py-3 pl-5 pr-2 text-right font-mono text-xs text-slate-400 tabular-nums">
                      {idx + 1}
                    </td>

                    {/* Position ID */}
                    <td className="py-2.5 px-3">
                      <div className="font-mono text-xs font-medium text-slate-900 tabular-nums">
                        {r.resolvedId || (
                          <span className="text-slate-400 font-sans italic">ไม่มีรหัส</span>
                        )}
                      </div>
                      {r.matchMethod === 'name_mismatched_id' && (
                        <div className="text-[11px] text-rose-700 font-mono tabular-nums mt-0.5">
                          Excel: {r.employee.positionId}
                        </div>
                      )}
                      {r.matchMethod === 'name_missing_id' && (
                        <div className="text-[11px] text-amber-700 mt-0.5">
                          จับคู่จากชื่อใน PDF
                        </div>
                      )}
                    </td>

                    {/* Name & Metadata (Zero-pill unboxed typography) */}
                    <td className="py-2.5 px-3">
                      {onOpenEmployeeProfile ? (
                        <button
                          type="button"
                          onClick={() =>
                            onOpenEmployeeProfile({
                              fullName: r.employee.fullName,
                              positionId: r.resolvedId || r.employee.positionId,
                              positionTitle: r.employee.positionTitle,
                              employmentType: r.employee.employmentType,
                            })
                          }
                          title="คลิกดูประวัติรายบุคคลและพิมพ์ A4"
                          className="text-left font-medium text-[#123866] hover:text-[#1D6FEB] hover:underline leading-snug cursor-pointer"
                        >
                          {r.employee.fullName}
                        </button>
                      ) : (
                        <div className="font-medium text-slate-900 leading-snug">
                          {r.employee.fullName}
                        </div>
                      )}
                      <div className="mt-0.5 text-xs text-slate-500 flex items-center gap-1.5 flex-wrap">
                        <span>{r.employee.positionTitle}</span>
                        <span aria-hidden="true">·</span>
                        <span>{r.employee.employmentType}</span>
                      </div>
                      {r.nameDiffNote && (
                        <div className="mt-1 text-[11px] text-amber-700 flex items-center gap-1">
                          <HelpCircle className="w-3 h-3 shrink-0" />
                          <span>{r.nameDiffNote}</span>
                        </div>
                      )}
                    </td>

                    {/* First Time (Morning Check-in) */}
                    <td
                      className={`py-2.5 px-3 text-right font-mono text-xs tabular-nums ${
                        r.lateMinutes > 0
                          ? 'text-amber-700 font-semibold'
                          : isMorning && r.status === 'incomplete_scan'
                          ? 'text-slate-300'
                          : isMorning && r.status === 'on_time'
                          ? 'text-emerald-700 font-semibold'
                          : r.firstTime
                          ? 'text-slate-800'
                          : 'text-slate-300'
                      }`}
                    >
                      {isMorning && r.status === 'incomplete_scan'
                        ? '—'
                        : r.firstTime ??
                          (isMorning && !r.eveningTime ? r.lastTime ?? '—' : '—')}
                    </td>

                    {/* Evening / Last Time (Conditionally shown only when evening scans exist or in full-day mode) */}
                    {showEveningColumn && (
                      <td
                        className={`py-2.5 px-3 text-right font-mono text-xs tabular-nums ${
                          isMorning
                            ? r.eveningEarlyMinutes > 0
                              ? 'text-amber-700 font-semibold'
                              : r.eveningTime
                              ? 'text-slate-700'
                              : 'text-slate-300'
                            : r.earlyLeaveMinutes > 0
                            ? 'text-amber-700 font-semibold'
                            : r.lastTime
                            ? 'text-slate-800'
                            : 'text-slate-300'
                        }`}
                      >
                        <div>
                          {isMorning ? r.eveningTime ?? '—' : r.lastTime ?? '—'}
                        </div>
                        {isMorning && r.eveningTime && r.workMinutes !== null && (
                          <div className="text-[10px] font-sans text-slate-400 mt-0.5">
                            {formatDurationThai(r.workMinutes)}
                          </div>
                        )}
                      </td>
                    )}

                    {/* Duration (Full-day mode only) */}
                    {!isMorning && (
                      <td className="py-2.5 px-3 text-right font-mono text-xs text-slate-600 tabular-nums whitespace-nowrap">
                        {formatDurationThai(r.workMinutes)}
                      </td>
                    )}

                    {/* Status */}
                    <td className="py-2.5 px-3">
                      <StatusDisplay
                        status={r.status}
                        auditMode={auditMode}
                        lateMinutes={r.lateMinutes}
                        earlyLeaveMinutes={r.earlyLeaveMinutes}
                      />
                      {r.singleScanHint && (
                        <div className="mt-0.5 text-[11px] text-orange-700 leading-snug">
                          {r.singleScanHint}
                        </div>
                      )}
                    </td>

                    {/* HR Remark & 1-Click Leave/Reason Actions */}
                    <td className="py-2.5 pl-3 pr-4">
                      {isNeedsConfirm && r.pdfEmployee && (
                        <button
                          type="button"
                          onClick={() => onConfirmId(r.key, r.pdfEmployee!.employeeId)}
                          className="clay-btn-soft mb-1.5 inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium whitespace-nowrap"
                        >
                          <Check className="w-3 h-3" />
                          <span>ยืนยันใช้รหัส {r.pdfEmployee.employeeId}</span>
                        </button>
                      )}

                      {editingKey === r.key ? (
                        <div className="space-y-1.5">
                          <div className="flex items-center gap-1.5">
                            <input
                              type="text"
                              value={draftRemark}
                              onChange={(e) => setDraftRemark(e.target.value)}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') commitRemark(r.key);
                                if (e.key === 'Escape') setEditingKey(null);
                              }}
                              autoFocus
                              placeholder="ระบุเหตุผล เช่น ลาป่วย, ไปราชการ"
                              className="clay-input w-full px-2.5 py-1 text-xs"
                            />
                            <button
                              type="button"
                              onClick={() => commitRemark(r.key)}
                              className="clay-btn-primary px-2.5 py-1 text-xs font-medium whitespace-nowrap"
                            >
                              บันทึก
                            </button>
                          </div>
                          <div className="flex flex-wrap gap-1">
                            {QUICK_REASON_PRESETS.map((preset) => (
                              <button
                                key={preset.label}
                                type="button"
                                onClick={() => {
                                  onUpdateRemark(r.key, preset.label);
                                  setEditingKey(null);
                                }}
                                className={`px-2 py-0.5 text-[11px] font-medium rounded-lg border transition-colors ${preset.toneClass}`}
                              >
                                {preset.label}
                              </button>
                            ))}
                          </div>
                        </div>
                      ) : r.remark ? (
                        <div className="flex items-center flex-wrap gap-1.5">
                          {(() => {
                            const cat = classifyRemarkCategory(r.remark);
                            const badgeTone =
                              cat === 'leave'
                                ? 'bg-[#EBF5FF] text-[#154A9B] border-[#8EC3FA]'
                                : cat === 'official_duty'
                                ? 'bg-[#FFFBE0] text-amber-900 border-[#F2BE36]'
                                : cat === 'forgot_scan'
                                ? 'bg-[#FFF3E8] text-orange-800 border-orange-300'
                                : 'bg-slate-50 text-slate-800 border-slate-300';
                            return (
                              <span
                                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-lg border text-xs font-semibold ${badgeTone}`}
                              >
                                {r.remark}
                              </span>
                            );
                          })()}
                          <button
                            type="button"
                            onClick={() => startEditRemark(r)}
                            title="แก้ไขหมายเหตุ"
                            className="p-1 rounded-lg text-[#486B94] hover:text-[#1D6FEB] hover:bg-sky-50"
                          >
                            <Pencil className="w-3 h-3" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onUpdateRemark(r.key, '')}
                            title="ล้างหมายเหตุ"
                            className="p-1 rounded-lg text-[#7E9EC2] hover:text-rose-600 hover:bg-rose-50"
                          >
                            <X className="w-3 h-3" />
                          </button>
                          {onOpenBatchLeave && (
                            <button
                              type="button"
                              onClick={() => onOpenBatchLeave(r)}
                              title="ใส่เหตุผลนี้หลายวันติดกัน"
                              className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-lg border border-[#B9DAFC] bg-white text-[10px] font-semibold text-[#1D6FEB] hover:bg-sky-50 whitespace-nowrap"
                            >
                              <CalendarRange className="w-3 h-3" />
                              <span>หลายวัน</span>
                            </button>
                          )}
                        </div>
                      ) : (
                        <div className="space-y-1">
                          {r.status !== 'on_time' && (
                            <div className="flex flex-wrap gap-1">
                              {INLINE_QUICK_PRESETS.map((preset) => (
                                <button
                                  key={preset.label}
                                  type="button"
                                  onClick={() =>
                                    onUpdateRemark(r.key, preset.label)
                                  }
                                  className={`px-2 py-0.5 text-[11px] font-medium rounded-lg border transition-colors ${preset.toneClass}`}
                                >
                                  {preset.shortLabel}
                                </button>
                              ))}
                            </div>
                          )}
                          <div className="flex items-center gap-2">
                            <button
                              type="button"
                              onClick={() => startEditRemark(r)}
                              className="text-left text-[11px] text-[#557DA8] hover:text-[#1E6EE8] transition-colors font-medium"
                            >
                              + พิมพ์หมายเหตุเอง
                            </button>
                            {onOpenBatchLeave && (
                              <button
                                type="button"
                                onClick={() => onOpenBatchLeave(r)}
                                className="inline-flex items-center gap-1 text-[11px] text-[#1D6FEB] hover:underline font-semibold"
                              >
                                <CalendarRange className="w-3 h-3" />
                                <span>ใส่หลายวัน</span>
                              </button>
                            )}
                          </div>
                        </div>
                      )}
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>
    </section>
  );
}
