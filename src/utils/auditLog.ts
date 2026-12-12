export type AuditLogCategory =
  | 'remark'
  | 'planned_leave'
  | 'roster'
  | 'upload'
  | 'snapshot'
  | 'settings'
  | 'sync';

export interface AuditLogEntry {
  id: string;
  category: AuditLogCategory;
  action: string;
  targetName: string;
  dateLabel: string;
  beforeValue: string;
  afterValue: string;
  actorName: string;
  createdAtIso: string;
}

const AUDIT_LOGS_STORAGE_KEY = 'hr_attendance_audit_logs_v1';
const AUDIT_ACTOR_STORAGE_KEY = 'hr_attendance_audit_actor_name_v1';
const MAX_LOCAL_AUDIT_LOGS = 250;

export function loadAuditActorName(): string {
  try {
    return (window.localStorage.getItem(AUDIT_ACTOR_STORAGE_KEY) ?? '').trim();
  } catch {
    return '';
  }
}

export function saveAuditActorName(name: string): void {
  try {
    const clean = name.trim().slice(0, 100);
    if (!clean) {
      window.localStorage.removeItem(AUDIT_ACTOR_STORAGE_KEY);
    } else {
      window.localStorage.setItem(AUDIT_ACTOR_STORAGE_KEY, clean);
    }
  } catch {
    // Ignore storage errors
  }
}

export function loadLocalAuditLogs(): AuditLogEntry[] {
  try {
    const raw = window.localStorage.getItem(AUDIT_LOGS_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];
    return parsed
      .filter(
        (item): item is AuditLogEntry =>
          Boolean(
            item &&
              typeof item === 'object' &&
              typeof (item as AuditLogEntry).id === 'string' &&
              typeof (item as AuditLogEntry).action === 'string'
          )
      )
      .slice(0, MAX_LOCAL_AUDIT_LOGS);
  } catch {
    return [];
  }
}

export function saveLocalAuditLogs(logs: AuditLogEntry[]): void {
  try {
    window.localStorage.setItem(
      AUDIT_LOGS_STORAGE_KEY,
      JSON.stringify(logs.slice(0, MAX_LOCAL_AUDIT_LOGS))
    );
  } catch {
    // Ignore quota errors
  }
}

export function createAuditLogId(): string {
  return `log-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

export function formatAuditTimestampThai(iso: string): string {
  if (!iso) return 'เมื่อสักครู่';
  try {
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return iso;
    return d.toLocaleString('th-TH', {
      day: '2-digit',
      month: 'short',
      year: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
    });
  } catch {
    return iso;
  }
}

export function isSameLocalDay(iso: string, refDate = new Date()): boolean {
  if (!iso) return false;
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return false;
  return (
    d.getFullYear() === refDate.getFullYear() &&
    d.getMonth() === refDate.getMonth() &&
    d.getDate() === refDate.getDate()
  );
}

export function getAuditCategoryMeta(category: AuditLogCategory): {
  label: string;
  badgeClass: string;
} {
  switch (category) {
    case 'remark':
      return {
        label: 'หมายเหตุรายวัน',
        badgeClass: 'bg-sky-100 text-[#154A9B]',
      };
    case 'planned_leave':
      return {
        label: 'แผนลาล่วงหน้า',
        badgeClass: 'bg-[#D6FCE6] text-[#065F46]',
      };
    case 'roster':
      return {
        label: 'ทะเบียนบุคลากร',
        badgeClass: 'bg-indigo-100 text-indigo-800',
      };
    case 'upload':
      return {
        label: 'นำเข้าไฟล์',
        badgeClass: 'bg-[#FEF3B8] text-[#7A4B06]',
      };
    case 'snapshot':
      return {
        label: 'คลังข้อมูลรายวัน',
        badgeClass: 'bg-rose-100 text-rose-800',
      };
    case 'settings':
      return {
        label: 'ตั้งค่าเกณฑ์/วันหยุด',
        badgeClass: 'bg-slate-100 text-slate-700',
      };
    case 'sync':
      return {
        label: 'ซิงค์ Google Sheets',
        badgeClass: 'bg-emerald-100 text-emerald-800',
      };
  }
}

export function exportAuditLogsToCsv(logs: AuditLogEntry[]): void {
  const headers = [
    'วันเวลาที่บันทึก',
    'หมวดหมู่',
    'รายการดำเนินการ',
    'เป้าหมาย / ชื่อบุคลากร',
    'วันที่อ้างอิง',
    'ค่าเดิม',
    'ค่าใหม่',
    'ผู้ดำเนินการ / เครื่อง',
  ];

  const escapeCsv = (val: string) => {
    const str = String(val ?? '');
    if (/[",\r\n]/.test(str)) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  const rows = logs.map((log) => [
    formatAuditTimestampThai(log.createdAtIso),
    getAuditCategoryMeta(log.category).label,
    log.action,
    log.targetName || '-',
    log.dateLabel || '-',
    log.beforeValue || '-',
    log.afterValue || '-',
    log.actorName || '-',
  ]);

  const csvContent =
    '\uFEFF' +
    [headers, ...rows].map((row) => row.map(escapeCsv).join(',')).join('\r\n');

  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  const today = new Date();
  const stamp = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;
  link.href = url;
  link.download = `ประวัติการแก้ไขระบบตรวจเวลา_${stamp}.csv`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}
