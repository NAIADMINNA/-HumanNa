import { useEffect } from 'react';
import { AlertTriangle, CloudUpload, Loader2, X } from 'lucide-react';

export interface DriveConfirmModalProps {
  open: boolean;
  title: string;
  description: string;
  details?: string[];
  confirmLabel: string;
  cancelLabel?: string;
  variant?: 'primary' | 'danger';
  isBusy?: boolean;
  onConfirm: () => void;
  onCancel: () => void;
}

export function DriveConfirmModal({
  open,
  title,
  description,
  details,
  confirmLabel,
  cancelLabel = 'ยกเลิก',
  variant = 'primary',
  isBusy = false,
  onConfirm,
  onCancel,
}: DriveConfirmModalProps) {
  useEffect(() => {
    if (!open) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !isBusy) {
        onCancel();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [open, isBusy, onCancel]);

  if (!open) return null;

  const isDanger = variant === 'danger';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-4 no-print"
      role="dialog"
      aria-modal="true"
      aria-labelledby="drive-confirm-title"
    >
      {/* Backdrop */}
      <div
        className="fixed inset-0 bg-[#123562]/35 backdrop-blur-[4px]"
        onClick={() => {
          if (!isBusy) onCancel();
        }}
        aria-hidden="true"
      />

      {/* Claymorphism Modal Card */}
      <div className="relative z-10 w-full max-w-md clay-card p-6 space-y-5">
        <div className="flex items-start justify-between gap-3">
          <div className="flex items-start gap-3.5 min-w-0">
            <div
              className={`w-11 h-11 rounded-2xl flex items-center justify-center shrink-0 border border-white ${
                isDanger
                  ? 'bg-gradient-to-br from-rose-100 to-rose-50 text-rose-600 shadow-[3px_5px_12px_rgba(244,63,94,0.22),inset_2px_2px_6px_rgba(255,255,255,0.95)]'
                  : 'bg-gradient-to-br from-sky-100 to-emerald-50 text-[#1F74EC] shadow-[3px_5px_12px_rgba(37,114,218,0.2),inset_2px_2px_6px_rgba(255,255,255,0.95)]'
              }`}
            >
              {isDanger ? (
                <AlertTriangle className="w-5 h-5" />
              ) : (
                <CloudUpload className="w-5 h-5" />
              )}
            </div>
            <div className="min-w-0">
              <h3
                id="drive-confirm-title"
                className="font-display text-base font-semibold text-[#123866] leading-snug"
              >
                {title}
              </h3>
              <p className="mt-1 text-xs text-[#486B94] leading-relaxed">
                {description}
              </p>
            </div>
          </div>

          <button
            type="button"
            disabled={isBusy}
            onClick={onCancel}
            aria-label="ปิดหน้าต่างยืนยัน"
            className="p-1.5 rounded-xl text-[#5681B3] hover:text-[#123866] hover:bg-sky-50 disabled:opacity-50 shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {details && details.length > 0 && (
          <div className="clay-ice-panel p-4 space-y-2">
            <div className="text-[11px] font-semibold text-[#2E5785]">
              รายการที่จะดำเนินการใน Google Drive
            </div>
            <ul className="space-y-1.5 text-xs text-[#1A3F6E]">
              {details.map((item, idx) => (
                <li key={idx} className="flex items-start gap-2 leading-relaxed">
                  <span
                    className={`mt-1.5 w-1.5 h-1.5 rounded-full shrink-0 ${
                      isDanger ? 'bg-rose-500' : 'bg-emerald-500'
                    }`}
                    aria-hidden="true"
                  />
                  <span className="break-words min-w-0">{item}</span>
                </li>
              ))}
            </ul>
          </div>
        )}

        <div className="flex items-center justify-end gap-2.5 pt-1">
          <button
            type="button"
            disabled={isBusy}
            onClick={onCancel}
            className="clay-btn-white px-4 py-2 text-xs font-semibold text-[#274B74] disabled:opacity-50"
          >
            {cancelLabel}
          </button>
          <button
            type="button"
            disabled={isBusy}
            onClick={onConfirm}
            className={`inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold disabled:opacity-60 transition-all ${
              isDanger
                ? 'rounded-2xl bg-gradient-to-b from-rose-500 to-rose-600 text-white shadow-[0_6px_16px_rgba(225,29,72,0.32),inset_0_2px_4px_rgba(255,255,255,0.4)] hover:brightness-105'
                : 'clay-btn-emerald'
            }`}
          >
            {isBusy && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
            <span>{isBusy ? 'กำลังดำเนินการ...' : confirmLabel}</span>
          </button>
        </div>
      </div>
    </div>
  );
}
