import { useMemo, useState } from 'react';
import {
  CalendarCheck2,
  CalendarRange,
  Check,
  CloudUpload,
  Pencil,
  Plus,
  Search,
  Trash2,
  X,
} from 'lucide-react';
import type { ExcelEmployee } from '../types/attendance';
import {
  QUICK_REASON_PRESETS,
  formatDateKeyToThai,
  type PublicHoliday,
} from '../utils/adminSettings';
import {
  expandPlannedLeaveWorkdays,
  formatThaiDateRange,
  getTodayDateKey,
  type PlannedLeaveEntry,
} from '../utils/plannedLeaves';

type RegistryFilter = 'upcoming' | 'all' | 'past';

interface PlannedLeavesPanelProps {
  entries: PlannedLeaveEntry[];
  roster: ExcelEmployee[];
  holidays: PublicHoliday[];
  driveConnected: boolean;
  isDriveBusy: boolean;
  onAddEntry: (entry: Omit<PlannedLeaveEntry, 'id' | 'createdAt'>) => void;
  onUpdateEntry: (entry: PlannedLeaveEntry) => void;
  onDeleteEntry: (id: string) => void;
  onSyncToSheet: () => void;
  onOpenEmployeeProfile?: (target: {
    positionId: string;
    resolvedId: string;
    fullName: string;
    employmentType: string;
    positionTitle: string;
  }) => void;
}

const PLANNED_PRESETS = QUICK_REASON_PRESETS.filter(
  (p) => p.category !== 'forgot_scan'
);

export function PlannedLeavesPanel({
  entries,
  roster,
  holidays,
  driveConnected,
  isDriveBusy,
  onAddEntry,
  onUpdateEntry,
  onDeleteEntry,
  onSyncToSheet,
  onOpenEmployeeProfile,
}: PlannedLeavesPanelProps) {
  const todayKey = useMemo(() => getTodayDateKey(), []);

  // Form state
  const [editingId, setEditingId] = useState<string | null>(null);
  const [employeeSearch, setEmployeeSearch] = useState('');
  const [selectedEmpIndex, setSelectedEmpIndex] = useState<string>('');
  const [reason, setReason] = useState('ลาพักผ่อน');
  const [startDateKey, setStartDateKey] = useState(todayKey);
  const [endDateKey, setEndDateKey] = useState(todayKey);
  const [excludeWeekendsAndHolidays, setExcludeWeekendsAndHolidays] =
    useState(true);
  const [note, setNote] = useState('');
  const [formError, setFormError] = useState<string | null>(null);

  // Table filter state
  const [registryFilter, setRegistryFilter] =
    useState<RegistryFilter>('upcoming');
  const [tableSearch, setTableSearch] = useState('');

  const filteredRoster = useMemo(() => {
    const q = employeeSearch.trim().toLowerCase();
    if (!q) return roster;
    return roster.filter(
      (emp) =>
        emp.fullName.toLowerCase().includes(q) ||
        emp.positionTitle.toLowerCase().includes(q) ||
        emp.employmentType.toLowerCase().includes(q) ||
        emp.positionId.toLowerCase().includes(q)
    );
  }, [employeeSearch, roster]);

  const selectedEmployee = useMemo(() => {
    if (!selectedEmpIndex) return null;
    const idx = Number(selectedEmpIndex);
    return roster.find((e) => e.rowIndex === idx) ?? null;
  }, [roster, selectedEmpIndex]);

  const previewWorkdays = useMemo(
    () =>
      expandPlannedLeaveWorkdays(
        {
          startDateKey,
          endDateKey: endDateKey >= startDateKey ? endDateKey : startDateKey,
          excludeWeekendsAndHolidays,
        },
        holidays
      ),
    [endDateKey, excludeWeekendsAndHolidays, holidays, startDateKey]
  );

  const stats = useMemo(() => {
    let activeToday = 0;
    let upcoming = 0;
    let totalWorkdays = 0;

    for (const item of entries) {
      const days = expandPlannedLeaveWorkdays(item, holidays);
      totalWorkdays += days.length;
      if (days.includes(todayKey)) {
        activeToday++;
      }
      if (item.endDateKey >= todayKey) {
        upcoming++;
      }
    }

    return {
      total: entries.length,
      activeToday,
      upcoming,
      totalWorkdays,
    };
  }, [entries, holidays, todayKey]);

  const filteredEntries = useMemo(() => {
    const q = tableSearch.trim().toLowerCase();
    return entries.filter((item) => {
      if (registryFilter === 'upcoming' && item.endDateKey < todayKey) {
        return false;
      }
      if (registryFilter === 'past' && item.endDateKey >= todayKey) {
        return false;
      }
      if (!q) return true;
      return (
        item.fullName.toLowerCase().includes(q) ||
        item.reason.toLowerCase().includes(q) ||
        item.note.toLowerCase().includes(q) ||
        item.positionTitle.toLowerCase().includes(q) ||
        item.employmentType.toLowerCase().includes(q)
      );
    });
  }, [entries, registryFilter, tableSearch, todayKey]);

  const resetForm = () => {
    setEditingId(null);
    setSelectedEmpIndex('');
    setEmployeeSearch('');
    setReason('ลาพักผ่อน');
    setStartDateKey(todayKey);
    setEndDateKey(todayKey);
    setExcludeWeekendsAndHolidays(true);
    setNote('');
    setFormError(null);
  };

  const handleStartEdit = (entry: PlannedLeaveEntry) => {
    setEditingId(entry.id);
    const matchedEmp =
      roster.find(
        (e) =>
          (entry.positionId && e.positionId === entry.positionId) ||
          e.fullName === entry.fullName
      ) ?? null;
    setSelectedEmpIndex(matchedEmp ? String(matchedEmp.rowIndex) : '');
    setEmployeeSearch(entry.fullName);
    setReason(entry.reason);
    setStartDateKey(entry.startDateKey);
    setEndDateKey(entry.endDateKey);
    setExcludeWeekendsAndHolidays(entry.excludeWeekendsAndHolidays);
    setNote(entry.note);
    setFormError(null);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setFormError(null);

    const existingEditing = editingId
      ? entries.find((item) => item.id === editingId) ?? null
      : null;

    const fullName =
      selectedEmployee?.fullName ||
      existingEditing?.fullName ||
      employeeSearch.trim();
    if (!fullName) {
      setFormError('กรุณาเลือกชื่อบุคลากรจากรายชื่อ');
      return;
    }
    if (!reason.trim()) {
      setFormError('กรุณาระบุประเภทการลาหรือเหตุผล');
      return;
    }
    if (!startDateKey) {
      setFormError('กรุณาระบุวันเริ่มต้น');
      return;
    }
    const normalizedEnd =
      endDateKey && endDateKey >= startDateKey ? endDateKey : startDateKey;
    const workdays = expandPlannedLeaveWorkdays(
      {
        startDateKey,
        endDateKey: normalizedEnd,
        excludeWeekendsAndHolidays,
      },
      holidays
    );
    if (workdays.length === 0) {
      setFormError(
        'ช่วงวันที่ที่เลือกตรงกับวันเสาร์–อาทิตย์หรือวันหยุดราชการทั้งหมด กรุณาตรวจสอบวันที่อีกครั้ง'
      );
      return;
    }

    const payload = {
      positionId:
        selectedEmployee?.positionId ?? existingEditing?.positionId ?? '',
      fullName,
      employmentType:
        selectedEmployee?.employmentType ??
        existingEditing?.employmentType ??
        '',
      positionTitle:
        selectedEmployee?.positionTitle ??
        existingEditing?.positionTitle ??
        '',
      reason: reason.trim(),
      startDateKey,
      endDateKey: normalizedEnd,
      excludeWeekendsAndHolidays,
      note: note.trim(),
    };

    if (existingEditing) {
      onUpdateEntry({
        ...existingEditing,
        ...payload,
      });
    } else {
      onAddEntry(payload);
    }

    resetForm();
  };

  return (
    <div className="space-y-5">
      {/* Top KPI Strip */}
      <section className="grid grid-cols-1 sm:grid-cols-3 gap-3.5">
        <div className="clay-subcard p-4">
          <div className="text-xs text-[#4C7098] font-medium">
            ทะเบียนการลาล่วงหน้าทั้งหมด
          </div>
          <div className="mt-1 font-mono text-2xl font-bold text-[#123866] tabular-nums">
            {stats.total}{' '}
            <span className="text-xs font-sans font-normal text-[#557DA8]">
              รายการ ({stats.totalWorkdays} วันทำการ)
            </span>
          </div>
        </div>

        <div className="clay-subcard p-4">
          <div className="text-xs text-[#4C7098] font-medium">
            อยู่ระหว่างลา / ไปราชการวันนี้ ({formatDateKeyToThai(todayKey)})
          </div>
          <div className="mt-1 font-mono text-2xl font-bold text-emerald-700 tabular-nums">
            {stats.activeToday}{' '}
            <span className="text-xs font-sans font-normal text-[#557DA8]">
              คน
            </span>
          </div>
        </div>

        <div className="clay-subcard p-4">
          <div className="text-xs text-[#4C7098] font-medium">
            รายการวันนี้และล่วงหน้า
          </div>
          <div className="mt-1 font-mono text-2xl font-bold text-[#1D6FEB] tabular-nums">
            {stats.upcoming}{' '}
            <span className="text-xs font-sans font-normal text-[#557DA8]">
              รายการที่รอเติมเหตุผลอัตโนมัติ
            </span>
          </div>
        </div>
      </section>

      {/* Add / Edit Planned Leave Form */}
      <section className="clay-card p-5 lg:p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 pb-3 border-b border-sky-100">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-2xl bg-[#E8FCEF] border border-emerald-200 flex items-center justify-center shrink-0">
              <CalendarRange className="w-5 h-5 text-emerald-700" />
            </div>
            <div>
              <h2 className="font-display text-sm font-semibold text-[#123866]">
                {editingId
                  ? 'แก้ไขแผนการลาล่วงหน้า / ไปราชการ'
                  : 'บันทึกแผนการลาล่วงหน้า / ไปราชการ'}
              </h2>
              <p className="text-xs text-[#4C7098] mt-0.5">
                เมื่อนำเข้าไฟล์ PDF สแกนหน้าในวันที่ตรงกัน ระบบจะเติมเหตุผลให้ผู้ที่ไม่พบสแกนอัตโนมัติ (หากวันนั้นเจ้าตัวมาสแกนจริง ระบบจะยึดเวลาสแกนจริงเป็นหลัก)
              </p>
            </div>
          </div>
          {editingId && (
            <button
              type="button"
              onClick={resetForm}
              className="clay-btn-white inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#4C7098] self-start sm:self-auto whitespace-nowrap cursor-pointer"
            >
              <X className="w-3.5 h-3.5" />
              <span>ยกเลิกการแก้ไข</span>
            </button>
          )}
        </div>

        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            {/* Employee Selector */}
            <div className="space-y-2">
              <label
                htmlFor="planned-emp-search"
                className="block text-xs font-semibold text-[#123866]"
              >
                1. เลือกบุคลากร ({roster.length} คนในระบบ)
              </label>
              <div className="relative">
                <Search className="w-4 h-4 text-[#5883B3] absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  id="planned-emp-search"
                  type="text"
                  value={employeeSearch}
                  onChange={(e) => setEmployeeSearch(e.target.value)}
                  placeholder="พิมพ์ค้นหาชื่อ-สกุล หรือตำแหน่ง..."
                  className="clay-input w-full pl-9 pr-3 py-2 text-xs"
                />
              </div>
              <select
                aria-label="เลือกรายชื่อบุคลากร"
                value={selectedEmpIndex}
                onChange={(e) => {
                  setSelectedEmpIndex(e.target.value);
                  const emp = roster.find(
                    (item) => String(item.rowIndex) === e.target.value
                  );
                  if (emp) setEmployeeSearch(emp.fullName);
                }}
                className="clay-input w-full px-3 py-2 text-xs"
              >
                <option value="">
                  — เลือกจากรายชื่อ ({filteredRoster.length} คน) —
                </option>
                {filteredRoster.map((emp) => (
                  <option key={emp.rowIndex} value={String(emp.rowIndex)}>
                    {emp.fullName} · {emp.employmentType} ({emp.positionTitle})
                  </option>
                ))}
              </select>
            </div>

            {/* Date Range */}
            <div className="space-y-2">
              <div className="text-xs font-semibold text-[#123866]">
                2. ช่วงวันที่ลา / ไปราชการ
              </div>
              <div className="grid grid-cols-2 gap-2.5">
                <div>
                  <label
                    htmlFor="planned-start-date"
                    className="block text-[11px] text-[#4C7098] mb-1"
                  >
                    ตั้งแต่วันที่
                  </label>
                  <input
                    id="planned-start-date"
                    type="date"
                    value={startDateKey}
                    onChange={(e) => {
                      const nextStart = e.target.value;
                      setStartDateKey(nextStart);
                      if (!endDateKey || endDateKey < nextStart) {
                        setEndDateKey(nextStart);
                      }
                    }}
                    className="clay-input w-full px-3 py-2 text-xs font-mono"
                    required
                  />
                </div>
                <div>
                  <label
                    htmlFor="planned-end-date"
                    className="block text-[11px] text-[#4C7098] mb-1"
                  >
                    ถึงวันที่
                  </label>
                  <input
                    id="planned-end-date"
                    type="date"
                    min={startDateKey}
                    value={endDateKey}
                    onChange={(e) => setEndDateKey(e.target.value)}
                    className="clay-input w-full px-3 py-2 text-xs font-mono"
                    required
                  />
                </div>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2 pt-0.5 text-xs">
                <label className="inline-flex items-center gap-2 text-[#2B4E77] cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={excludeWeekendsAndHolidays}
                    onChange={(e) =>
                      setExcludeWeekendsAndHolidays(e.target.checked)
                    }
                    className="w-4 h-4 rounded accent-[#2279F0]"
                  />
                  <span>ตัดเสาร์–อาทิตย์และวันหยุดราชการออกอัตโนมัติ</span>
                </label>
                <span className="font-mono text-xs font-semibold text-emerald-800 tabular-nums">
                  {startDateKey
                    ? `${formatThaiDateRange(
                        startDateKey,
                        endDateKey >= startDateKey ? endDateKey : startDateKey
                      )} · รวม ${previewWorkdays.length} วันทำการ`
                    : ''}
                </span>
              </div>
            </div>
          </div>

          {/* Reason Presets & Note */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            <div className="space-y-2">
              <div className="text-xs font-semibold text-[#123866]">
                3. ประเภทการลา / เหตุผล
              </div>
              <div className="flex flex-wrap gap-1.5">
                {PLANNED_PRESETS.map((preset) => {
                  const active = reason.trim() === preset.label;
                  return (
                    <button
                      key={preset.label}
                      type="button"
                      onClick={() => setReason(preset.label)}
                      className={`px-3 py-1.5 text-xs font-semibold rounded-xl border transition-all whitespace-nowrap cursor-pointer ${
                        active
                          ? 'bg-[#1D6FEB] text-white border-[#0F4EB8] shadow-xs'
                          : preset.toneClass
                      }`}
                    >
                      {preset.label}
                    </button>
                  );
                })}
              </div>
              <input
                type="text"
                value={reason}
                onChange={(e) => setReason(e.target.value)}
                placeholder="หรือพิมพ์เหตุผลอื่น เช่น ลาอุปสมบท, ลาคลอด..."
                className="clay-input w-full px-3 py-2 text-xs"
                required
              />
            </div>

            <div className="space-y-2">
              <label
                htmlFor="planned-leave-note"
                className="block text-xs font-semibold text-[#123866]"
              >
                4. หมายเหตุ / เลขที่ใบลา / คำสั่ง (ไม่บังคับ)
              </label>
              <input
                id="planned-leave-note"
                type="text"
                value={note}
                onChange={(e) => setNote(e.target.value)}
                placeholder="เช่น ใบลาเลขที่ 124/2569 หรือ คำสั่งไปราชการ จ.เชียงใหม่"
                className="clay-input w-full px-3 py-2 text-xs"
              />
              <div className="flex items-center justify-end gap-2 pt-2">
                {formError && (
                  <p className="text-xs text-rose-700 font-medium mr-auto">
                    {formError}
                  </p>
                )}
                <button
                  type="submit"
                  className="clay-btn-primary inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold whitespace-nowrap cursor-pointer"
                >
                  {editingId ? (
                    <>
                      <Check className="w-3.5 h-3.5" />
                      <span>บันทึกการแก้ไข</span>
                    </>
                  ) : (
                    <>
                      <Plus className="w-3.5 h-3.5" />
                      <span>บันทึกแผนการลาล่วงหน้า</span>
                    </>
                  )}
                </button>
              </div>
            </div>
          </div>
        </form>
      </section>

      {/* Registry Table */}
      <section className="clay-card overflow-hidden">
        <div className="p-4 lg:px-5 border-b border-sky-100 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div>
            <h3 className="font-display text-sm font-semibold text-[#123866]">
              รายการในทะเบียนการลาล่วงหน้า ({filteredEntries.length} รายการ)
            </h3>
            <p className="text-[11px] text-[#557DA8] mt-0.5">
              เก็บไว้ในแท็บ &ldquo;แผนการลาล่วงหน้า&rdquo; ของ Google Sheets เพื่อใช้งานร่วมกันทุกเครื่องและเติมเหตุผลอัตโนมัติเมื่ออัปโหลด PDF
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex items-center gap-1 p-1 clay-track">
              {(
                [
                  { id: 'upcoming', label: `วันนี้ / ล่วงหน้า (${stats.upcoming})` },
                  { id: 'all', label: `ทั้งหมด (${stats.total})` },
                  {
                    id: 'past',
                    label: `ผ่านมาแล้ว (${Math.max(0, stats.total - stats.upcoming)})`,
                  },
                ] as const
              ).map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setRegistryFilter(tab.id)}
                  className={`px-2.5 py-1.5 text-xs font-medium whitespace-nowrap cursor-pointer transition-all ${
                    registryFilter === tab.id
                      ? 'clay-tab-active font-semibold'
                      : 'text-[#426A99] hover:text-[#154A9B]'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>

            <div className="relative w-full sm:w-52">
              <Search className="w-3.5 h-3.5 text-[#5883B3] absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={tableSearch}
                onChange={(e) => setTableSearch(e.target.value)}
                placeholder="ค้นหาชื่อ หรือเหตุผล..."
                className="clay-input w-full pl-8 pr-3 py-1.5 text-xs"
              />
            </div>

            {driveConnected && (
              <button
                type="button"
                onClick={onSyncToSheet}
                disabled={isDriveBusy}
                className="clay-btn-emerald inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold whitespace-nowrap disabled:opacity-50 cursor-pointer"
              >
                <CloudUpload className="w-3.5 h-3.5" />
                <span>ซิงค์ลง Sheets</span>
              </button>
            )}
          </div>
        </div>

        {filteredEntries.length === 0 ? (
          <div className="p-10 text-center space-y-2">
            <CalendarCheck2 className="w-8 h-8 text-sky-300 mx-auto" />
            <div className="text-sm font-semibold text-[#123866]">
              ยังไม่มีรายการแผนการลาในมุมมองนี้
            </div>
            <p className="text-xs text-[#557DA8] max-w-md mx-auto">
              เพิ่มชื่อบุคลากรและช่วงวันที่ลาพักผ่อนหรือไปราชการจากแบบฟอร์มด้านบน เมื่ออัปโหลดไฟล์ PDF สแกนหน้าในวันจริง ระบบจะเติมเหตุผลให้โดยอัตโนมัติ
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="bg-[#EEF6FF] border-b border-sky-200/80 text-[11px] font-semibold text-[#315D8D]">
                  <th className="py-2.5 px-4 whitespace-nowrap">ชื่อ-สกุล / ตำแหน่ง</th>
                  <th className="py-2.5 px-3 whitespace-nowrap">ประเภทการลา / เหตุผล</th>
                  <th className="py-2.5 px-3 whitespace-nowrap">ช่วงวันที่ (พ.ศ.)</th>
                  <th className="py-2.5 px-3 text-right whitespace-nowrap">วันทำการ</th>
                  <th className="py-2.5 px-3 whitespace-nowrap">หมายเหตุ / เลขที่ใบลา</th>
                  <th className="py-2.5 px-3 whitespace-nowrap">สถานะ</th>
                  <th className="py-2.5 px-4 text-right whitespace-nowrap">จัดการ</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-sky-100 text-xs">
                {filteredEntries.map((item) => {
                  const workdays = expandPlannedLeaveWorkdays(item, holidays);
                  const isToday = workdays.includes(todayKey);
                  const isPast = item.endDateKey < todayKey;
                  const statusText = isToday
                    ? 'กำลังลาวันนี้'
                    : isPast
                    ? 'ผ่านมาแล้ว'
                    : 'รอดำเนินการล่วงหน้า';
                  const statusClass = isToday
                    ? 'text-emerald-700 font-semibold'
                    : isPast
                    ? 'text-slate-500'
                    : 'text-[#1D6FEB] font-medium';

                  return (
                    <tr
                      key={item.id}
                      className="hover:bg-[#F5FAFF] transition-colors"
                    >
                      <td className="py-2.5 px-4">
                        <div className="font-semibold text-[#123866]">
                          {onOpenEmployeeProfile ? (
                            <button
                              type="button"
                              onClick={() =>
                                onOpenEmployeeProfile({
                                  positionId: item.positionId,
                                  resolvedId: item.positionId,
                                  fullName: item.fullName,
                                  employmentType: item.employmentType,
                                  positionTitle: item.positionTitle,
                                })
                              }
                              className="text-left hover:text-[#1D6FEB] hover:underline cursor-pointer"
                            >
                              {item.fullName}
                            </button>
                          ) : (
                            item.fullName
                          )}
                        </div>
                        {(item.employmentType || item.positionTitle) && (
                          <div className="text-[11px] text-[#557DA8] mt-0.5">
                            {[item.employmentType, item.positionTitle]
                              .filter(Boolean)
                              .join(' · ')}
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-3 font-semibold text-[#154A9B] whitespace-nowrap">
                        {item.reason}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-[#274B74] tabular-nums whitespace-nowrap">
                        {formatThaiDateRange(item.startDateKey, item.endDateKey)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono font-semibold text-[#123866] tabular-nums whitespace-nowrap">
                        {workdays.length} วัน
                      </td>
                      <td className="py-2.5 px-3 text-[#4C7098] max-w-[240px] truncate" title={item.note}>
                        {item.note || '—'}
                      </td>
                      <td className={`py-2.5 px-3 whitespace-nowrap ${statusClass}`}>
                        {statusText}
                      </td>
                      <td className="py-2.5 px-4 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => handleStartEdit(item)}
                            title="แก้ไขรายการ"
                            className="clay-btn-white p-1.5 text-[#3B6496] hover:text-[#1D6FEB] cursor-pointer"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onDeleteEntry(item.id)}
                            title="ลบรายการ"
                            className="clay-btn-white p-1.5 text-[#557DA8] hover:text-rose-600 cursor-pointer"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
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
    </div>
  );
}
