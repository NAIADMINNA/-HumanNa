import { useEffect, useState } from 'react';
import { CalendarRange, CheckCircle2, X } from 'lucide-react';
import { QUICK_REASON_PRESETS } from '../utils/adminSettings';

export interface BatchLeaveDateOption {
  dateKey: string;
  thaiDateLabel: string;
}

interface BatchLeaveModalProps {
  open: boolean;
  employeeKey: string;
  employeeName: string;
  employeeSubtitle?: string;
  initialReason?: string;
  initialDateKey?: string | null;
  availableDates: BatchLeaveDateOption[];
  onApply: (employeeKey: string, dateKeys: string[], remark: string) => void;
  onClose: () => void;
}

export function BatchLeaveModal({
  open,
  employeeKey,
  employeeName,
  employeeSubtitle,
  initialReason = 'ลาพักผ่อน',
  initialDateKey,
  availableDates,
  onApply,
  onClose,
}: BatchLeaveModalProps) {
  const [reason, setReason] = useState(initialReason || 'ลาพักผ่อน');
  const [selectedDates, setSelectedDates] = useState<string[]>([]);

  useEffect(() => {
    if (!open) return;
    setReason(initialReason || 'ลาพักผ่อน');
    setSelectedDates(
      initialDateKey && availableDates.some((d) => d.dateKey === initialDateKey)
        ? [initialDateKey]
        : availableDates.slice(-1).map((d) => d.dateKey)
    );
  }, [open, initialReason, initialDateKey, availableDates]);

  if (!open) return null;

  const toggleDate = (dateKey: string) => {
    setSelectedDates((prev) =>
      prev.includes(dateKey)
        ? prev.filter((k) => k !== dateKey)
        : [...prev, dateKey]
    );
  };

  const selectAll = () => {
    setSelectedDates(availableDates.map((d) => d.dateKey));
  };

  const clearAll = () => {
    setSelectedDates([]);
  };

  const handleConfirm = () => {
    if (!reason.trim() || selectedDates.length === 0) return;
    onApply(employeeKey, selectedDates, reason.trim());
    onClose();
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="batch-leave-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F2C52]/45 backdrop-blur-[2px] p-4 no-print"
    >
      <div className="clay-card w-full max-w-xl p-6 space-y-4 max-h-[90vh] overflow-y-auto">
        <div className="flex items-start justify-between gap-3 pb-3 border-b-2 border-[#DCEBFF]">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-2xl bg-[#E8FCEF] border-2 border-[#5BDCA3] flex items-center justify-center shrink-0">
              <CalendarRange className="w-5 h-5 text-emerald-700" />
            </div>
            <div>
              <h2
                id="batch-leave-title"
                className="font-display text-sm font-semibold text-[#123866]"
              >
                ระบุเหตุผลลา / ไปราชการหลายวันพร้อมกัน
              </h2>
              <p className="text-xs text-[#315D8D] mt-0.5 font-medium">
                {employeeName}
                {employeeSubtitle ? ` · ${employeeSubtitle}` : ''}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="ปิดหน้าต่าง"
            className="p-1.5 rounded-xl text-[#557DA8] hover:text-[#123866] hover:bg-sky-50"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* 1-Click Reason Presets */}
        <div className="space-y-2">
          <div className="text-xs font-semibold text-[#123866]">
            1. เลือกประเภทเหตุผล (คลิกเดียว) หรือพิมพ์เอง:
          </div>
          <div className="flex flex-wrap gap-1.5">
            {QUICK_REASON_PRESETS.map((preset) => {
              const isSelected = reason.trim() === preset.label;
              return (
                <button
                  key={preset.label}
                  type="button"
                  onClick={() => setReason(preset.label)}
                  className={`px-3 py-1.5 text-xs font-semibold rounded-xl border-2 transition-all ${
                    isSelected
                      ? 'bg-[#1D6FEB] text-white border-[#0F4EB8] shadow-sm'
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
            placeholder="หรือพิมพ์เหตุผลเพิ่มเติม เช่น ไปราชการต่างจังหวัด (3 วัน)"
            className="clay-input w-full px-3.5 py-2 text-xs"
          />
        </div>

        {/* Multi-date Selection */}
        <div className="space-y-2">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-semibold text-[#123866]">
              2. เลือกวันที่ต้องการใส่เหตุผล ({selectedDates.length} /{' '}
              {availableDates.length} วัน):
            </span>
            <div className="flex items-center gap-2 text-[11px]">
              <button
                type="button"
                onClick={selectAll}
                className="text-[#1D6FEB] font-semibold hover:underline"
              >
                เลือกทุกวัน
              </button>
              <span className="text-sky-300">·</span>
              <button
                type="button"
                onClick={clearAll}
                className="text-[#557DA8] font-medium hover:underline"
              >
                ล้างการเลือก
              </button>
            </div>
          </div>

          {availableDates.length === 0 ? (
            <div className="rounded-xl bg-slate-50 border border-slate-200 p-3 text-xs text-slate-500">
              ยังไม่มีวันที่บันทึกไว้ในคลังข้อมูล
            </div>
          ) : (
            <div className="grid grid-cols-2 sm:grid-cols-3 gap-2 max-h-52 overflow-y-auto p-1">
              {availableDates.map((d) => {
                const checked = selectedDates.includes(d.dateKey);
                return (
                  <button
                    key={d.dateKey}
                    type="button"
                    onClick={() => toggleDate(d.dateKey)}
                    className={`px-3 py-2 rounded-xl border-2 text-left text-xs font-mono tabular-nums flex items-center justify-between gap-2 transition-all ${
                      checked
                        ? 'bg-[#E6F4FF] border-[#1D6FEB] text-[#123866] font-semibold'
                        : 'bg-white border-[#B9DAFC] text-[#4C7098] hover:border-[#7DB7F8]'
                    }`}
                  >
                    <span>{d.thaiDateLabel}</span>
                    {checked && (
                      <CheckCircle2 className="w-3.5 h-3.5 text-[#1D6FEB] shrink-0" />
                    )}
                  </button>
                );
              })}
            </div>
          )}
        </div>

        <div className="pt-3 border-t-2 border-[#DCEBFF] flex items-center justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="clay-btn-secondary px-4 py-2 text-xs font-semibold"
          >
            ยกเลิก
          </button>
          <button
            type="button"
            disabled={!reason.trim() || selectedDates.length === 0}
            onClick={handleConfirm}
            className="clay-btn-emerald inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold disabled:opacity-50"
          >
            <CheckCircle2 className="w-3.5 h-3.5" />
            <span>บันทึกเหตุผล ({selectedDates.length} วัน)</span>
          </button>
        </div>
      </div>
    </div>
  );
}
