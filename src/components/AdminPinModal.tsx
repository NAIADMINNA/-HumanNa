import { useState, type FormEvent } from 'react';
import { Lock, ShieldCheck, X } from 'lucide-react';

interface AdminPinModalProps {
  open: boolean;
  title?: string;
  description?: string;
  onVerifyPin: (pin: string) => Promise<boolean>;
  onUnlocked: () => void;
  onCancel: () => void;
}

export function AdminPinModal({
  open,
  title = 'ยืนยันรหัสผ่านแอดมิน (Admin PIN)',
  description = 'กรุณากรอกรหัส PIN แอดมินเพื่อปลดล็อกการแก้ไขเกณฑ์เวลาหรือลบข้อมูลรายวัน',
  onVerifyPin,
  onUnlocked,
  onCancel,
}: AdminPinModalProps) {
  const [pin, setPin] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [isChecking, setIsChecking] = useState(false);

  if (!open) return null;

  const handleSubmit = async (e: FormEvent) => {
    e.preventDefault();
    if (pin.trim().length < 4) {
      setError('กรุณากรอกรหัส PIN อย่างน้อย 4 หลัก');
      return;
    }
    setIsChecking(true);
    setError(null);
    try {
      const ok = await onVerifyPin(pin.trim());
      if (ok) {
        setPin('');
        setError(null);
        onUnlocked();
      } else {
        setError('รหัส PIN ไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง');
      }
    } finally {
      setIsChecking(false);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="admin-pin-modal-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F2C52]/45 backdrop-blur-[2px] p-4 no-print"
    >
      <div className="clay-card w-full max-w-md p-6 space-y-4">
        <div className="flex items-start justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-2xl bg-amber-100 border-2 border-amber-400 flex items-center justify-center shrink-0">
              <Lock className="w-5 h-5 text-amber-800" />
            </div>
            <div>
              <h2
                id="admin-pin-modal-title"
                className="font-display text-sm font-semibold text-[#123866]"
              >
                {title}
              </h2>
              <p className="text-xs text-[#4C7098] mt-0.5 leading-relaxed">
                {description}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={() => {
              setPin('');
              setError(null);
              onCancel();
            }}
            className="p-1.5 rounded-xl text-[#557DA8] hover:text-[#123866] hover:bg-sky-50"
            aria-label="ปิดหน้าต่าง"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={(e) => void handleSubmit(e)} className="space-y-3.5">
          <label className="block">
            <span className="text-xs font-semibold text-[#123866]">
              รหัส PIN แอดมิน (4–12 หลัก)
            </span>
            <input
              type="password"
              inputMode="numeric"
              maxLength={12}
              autoFocus
              value={pin}
              onChange={(e) => {
                setPin(e.target.value.replace(/\D/g, ''));
                setError(null);
              }}
              placeholder="กรอกรหัส PIN แอดมิน"
              className="clay-input mt-1.5 w-full px-4 py-2.5 text-center font-mono text-base tracking-[0.25em] font-bold"
            />
          </label>

          {error && (
            <div
              role="alert"
              className="rounded-xl bg-rose-50 border-2 border-rose-300 px-3 py-2 text-xs text-rose-700 font-medium"
            >
              {error}
            </div>
          )}

          <div className="flex items-center justify-end gap-2 pt-1">
            <button
              type="button"
              onClick={() => {
                setPin('');
                setError(null);
                onCancel();
              }}
              className="clay-btn-secondary px-4 py-2 text-xs font-semibold"
            >
              ยกเลิก
            </button>
            <button
              type="submit"
              disabled={isChecking || pin.length < 4}
              className="clay-btn-primary inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold disabled:opacity-50"
            >
              <ShieldCheck className="w-4 h-4" />
              <span>{isChecking ? 'กำลังตรวจสอบ...' : 'ปลดล็อกสิทธิ์แอดมิน'}</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
