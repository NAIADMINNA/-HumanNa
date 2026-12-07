export interface PublicHoliday {
  dateKey: string; // YYYY-MM-DD (Gregorian)
  label: string;
}

export interface LateAlertConfig {
  enabled: boolean;
  maxLateCountPerMonth: number;
  maxLateMinutesPerMonth: number;
}

export interface AdminPinConfig {
  enabled: boolean;
  pinHash: string;
}

export interface QuickReasonPreset {
  label: string;
  shortLabel: string;
  category: 'leave' | 'official_duty' | 'forgot_scan';
  toneClass: string;
}

export const QUICK_REASON_PRESETS: QuickReasonPreset[] = [
  {
    label: 'ลาป่วย',
    shortLabel: 'ลาป่วย',
    category: 'leave',
    toneClass:
      'bg-[#EBF5FF] text-[#1755A8] border-[#8EC3FA] hover:bg-[#DCEEFF]',
  },
  {
    label: 'ลากิจ',
    shortLabel: 'ลากิจ',
    category: 'leave',
    toneClass:
      'bg-[#EEF2FF] text-[#3730A3] border-[#A5B4FC] hover:bg-[#E0E7FF]',
  },
  {
    label: 'ลาพักผ่อน',
    shortLabel: 'ลาพักผ่อน',
    category: 'leave',
    toneClass:
      'bg-[#E8FCEF] text-emerald-800 border-[#68DFA8] hover:bg-[#D4F8E4]',
  },
  {
    label: 'ไปราชการ',
    shortLabel: 'ไปราชการ',
    category: 'official_duty',
    toneClass:
      'bg-[#FFFBE0] text-amber-900 border-[#F2BE36] hover:bg-[#FEF4B8]',
  },
  {
    label: 'อบรม/สัมมนา',
    shortLabel: 'อบรม',
    category: 'official_duty',
    toneClass:
      'bg-[#F5F0FF] text-purple-900 border-purple-300 hover:bg-purple-100',
  },
  {
    label: 'ลืมสแกนเช้า',
    shortLabel: 'ลืมสแกน',
    category: 'forgot_scan',
    toneClass:
      'bg-[#FFF3E8] text-orange-800 border-orange-300 hover:bg-orange-100',
  },
  {
    label: 'ปฏิบัติงานนอกสถานที่',
    shortLabel: 'นอกสถานที่',
    category: 'official_duty',
    toneClass:
      'bg-[#E6FAF8] text-teal-800 border-teal-300 hover:bg-teal-100',
  },
];

export type RemarkCategory =
  | 'leave'
  | 'official_duty'
  | 'forgot_scan'
  | 'other'
  | 'none';

export function classifyRemarkCategory(remark: string): RemarkCategory {
  const text = remark.trim();
  if (!text) return 'none';
  if (
    text.includes('ลาป่วย') ||
    text.includes('ลากิจ') ||
    text.includes('ลาพักผ่อน') ||
    text.includes('ลาคลอด') ||
    text.includes('ลาอุปสมบท') ||
    text.startsWith('ลา')
  ) {
    return 'leave';
  }
  if (
    text.includes('ไปราชการ') ||
    text.includes('อบรม') ||
    text.includes('สัมมนา') ||
    text.includes('ประชุม') ||
    text.includes('นอกสถานที่') ||
    text.includes('ราชการ')
  ) {
    return 'official_duty';
  }
  if (text.includes('ลืมสแกน') || text.includes('เครื่องสแกน')) {
    return 'forgot_scan';
  }
  return 'other';
}

export interface RemarkCategorySummary {
  explainedCount: number;
  leaveCount: number;
  officialDutyCount: number;
  forgotScanCount: number;
  otherExplainedCount: number;
  unexplainedMissingCount: number;
}

export function summarizeRemarkCategories(
  records: Array<{ status: string; remark: string }>
): RemarkCategorySummary {
  let explainedCount = 0;
  let leaveCount = 0;
  let officialDutyCount = 0;
  let forgotScanCount = 0;
  let otherExplainedCount = 0;
  let unexplainedMissingCount = 0;

  for (const r of records) {
    const cat = classifyRemarkCategory(r.remark);
    const isMissingStatus =
      r.status === 'no_scan' ||
      r.status === 'incomplete_scan' ||
      r.status === 'not_in_pdf';

    if (cat !== 'none') {
      explainedCount++;
      if (cat === 'leave') leaveCount++;
      else if (cat === 'official_duty') officialDutyCount++;
      else if (cat === 'forgot_scan') forgotScanCount++;
      else otherExplainedCount++;
    } else if (isMissingStatus) {
      unexplainedMissingCount++;
    }
  }

  return {
    explainedCount,
    leaveCount,
    officialDutyCount,
    forgotScanCount,
    otherExplainedCount,
    unexplainedMissingCount,
  };
}

const HOLIDAYS_STORAGE_KEY = 'hr_attendance_holidays_v1';
const LATE_ALERTS_STORAGE_KEY = 'hr_attendance_late_alerts_v1';
const ADMIN_PIN_STORAGE_KEY = 'hr_attendance_admin_pin_v2';

export const DEFAULT_LATE_ALERT_CONFIG: LateAlertConfig = {
  enabled: true,
  maxLateCountPerMonth: 3,
  maxLateMinutesPerMonth: 30,
};

export function loadPublicHolidays(): PublicHoliday[] {
  try {
    const raw = window.localStorage.getItem(HOLIDAYS_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];
    return parsed
      .filter(
        (item): item is PublicHoliday =>
          Boolean(
            item &&
              typeof item === 'object' &&
              typeof (item as PublicHoliday).dateKey === 'string' &&
              typeof (item as PublicHoliday).label === 'string'
          )
      )
      .sort((a, b) => a.dateKey.localeCompare(b.dateKey));
  } catch {
    return [];
  }
}

export function savePublicHolidays(holidays: PublicHoliday[]): void {
  try {
    const sorted = [...holidays].sort((a, b) =>
      a.dateKey.localeCompare(b.dateKey)
    );
    window.localStorage.setItem(HOLIDAYS_STORAGE_KEY, JSON.stringify(sorted));
  } catch {
    // Ignore storage quota errors
  }
}

export function buildStandardThaiHolidaysForYear(
  gregorianYear: number
): PublicHoliday[] {
  const y = String(gregorianYear);
  return [
    { dateKey: `${y}-01-01`, label: 'วันขึ้นปีใหม่' },
    { dateKey: `${y}-04-06`, label: 'วันจักรี' },
    { dateKey: `${y}-04-13`, label: 'วันสงกรานต์' },
    { dateKey: `${y}-04-14`, label: 'วันสงกรานต์' },
    { dateKey: `${y}-04-15`, label: 'วันสงกรานต์' },
    { dateKey: `${y}-05-04`, label: 'วันฉัตรมงคล' },
    { dateKey: `${y}-06-03`, label: 'วันเฉลิมฯ พระราชินี' },
    { dateKey: `${y}-07-28`, label: 'วันเฉลิมฯ ร.10' },
    { dateKey: `${y}-08-12`, label: 'วันแม่แห่งชาติ' },
    { dateKey: `${y}-10-13`, label: 'วันนวมินทรมหาราช' },
    { dateKey: `${y}-10-23`, label: 'วันปิยมหาราช' },
    { dateKey: `${y}-12-05`, label: 'วันพ่อแห่งชาติ' },
    { dateKey: `${y}-12-10`, label: 'วันรัฐธรรมนูญ' },
    { dateKey: `${y}-12-31`, label: 'วันสิ้นปี' },
  ];
}

export function formatDateKeyToThai(dateKey: string): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateKey);
  if (!m) return dateKey;
  return `${m[3]}/${m[2]}/${Number(m[1]) + 543}`;
}

export function loadLateAlertConfig(): LateAlertConfig {
  try {
    const raw = window.localStorage.getItem(LATE_ALERTS_STORAGE_KEY);
    if (!raw) return DEFAULT_LATE_ALERT_CONFIG;
    const parsed = JSON.parse(raw) as Partial<LateAlertConfig>;
    return {
      enabled:
        typeof parsed.enabled === 'boolean'
          ? parsed.enabled
          : DEFAULT_LATE_ALERT_CONFIG.enabled,
      maxLateCountPerMonth:
        typeof parsed.maxLateCountPerMonth === 'number' &&
        parsed.maxLateCountPerMonth >= 1
          ? Math.round(parsed.maxLateCountPerMonth)
          : DEFAULT_LATE_ALERT_CONFIG.maxLateCountPerMonth,
      maxLateMinutesPerMonth:
        typeof parsed.maxLateMinutesPerMonth === 'number' &&
        parsed.maxLateMinutesPerMonth >= 1
          ? Math.round(parsed.maxLateMinutesPerMonth)
          : DEFAULT_LATE_ALERT_CONFIG.maxLateMinutesPerMonth,
    };
  } catch {
    return DEFAULT_LATE_ALERT_CONFIG;
  }
}

export function saveLateAlertConfig(config: LateAlertConfig): void {
  try {
    window.localStorage.setItem(LATE_ALERTS_STORAGE_KEY, JSON.stringify(config));
  } catch {
    // Ignore storage errors
  }
}

const DEFAULT_ADMIN_PIN_HASH =
  '814003a83715591460a109af60b7b8228425ea170fa1e37057ec60ca9aa9107c';

export function loadAdminPinConfig(): AdminPinConfig {
  try {
    const raw = window.localStorage.getItem(ADMIN_PIN_STORAGE_KEY);
    if (!raw) {
      return { enabled: true, pinHash: DEFAULT_ADMIN_PIN_HASH };
    }
    const parsed = JSON.parse(raw) as Partial<AdminPinConfig>;
    if (parsed.enabled && typeof parsed.pinHash === 'string' && parsed.pinHash) {
      return { enabled: true, pinHash: parsed.pinHash };
    }
    if (parsed.enabled === false) {
      return { enabled: false, pinHash: '' };
    }
    return { enabled: true, pinHash: DEFAULT_ADMIN_PIN_HASH };
  } catch {
    return { enabled: true, pinHash: DEFAULT_ADMIN_PIN_HASH };
  }
}

export function saveAdminPinConfig(config: AdminPinConfig): void {
  try {
    window.localStorage.setItem(ADMIN_PIN_STORAGE_KEY, JSON.stringify(config));
  } catch {
    // Ignore storage errors
  }
}

export async function hashAdminPin(pin: string): Promise<string> {
  const salted = `hr-attendance-admin-pin-v1::${pin.trim()}`;
  if (typeof crypto !== 'undefined' && crypto.subtle) {
    const data = new TextEncoder().encode(salted);
    const buf = await crypto.subtle.digest('SHA-256', data);
    return Array.from(new Uint8Array(buf))
      .map((b) => b.toString(16).padStart(2, '0'))
      .join('');
  }
  // Fallback deterministic digest if SubtleCrypto is unavailable
  let h = 2166136261;
  for (let i = 0; i < salted.length; i++) {
    h ^= salted.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return `fnv1a_${(h >>> 0).toString(16)}`;
}

export async function verifyAdminPin(
  pin: string,
  expectedHash: string
): Promise<boolean> {
  if (!expectedHash) return false;
  const computed = await hashAdminPin(pin);
  return computed === expectedHash;
}
