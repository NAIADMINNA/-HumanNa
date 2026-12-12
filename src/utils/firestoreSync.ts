import { getApps, initializeApp } from 'firebase/app';
import { getAuth } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDocFromServer,
  getFirestore,
  limit,
  onSnapshot,
  orderBy,
  query,
  serverTimestamp,
  setDoc,
  Timestamp,
  writeBatch,
  type Unsubscribe,
} from 'firebase/firestore';
import firebaseConfig from '../../firebase-applet-config.json';
import type { AttendanceRules, ExcelEmployee } from '../types/attendance';
import type { LateAlertConfig, PublicHoliday } from './adminSettings';
import type {
  DailyAuditSnapshot,
  DailyEmployeeSnapshot,
} from './dailyArchive';
import type { PlannedLeaveEntry } from './plannedLeaves';
import type { AuditLogCategory, AuditLogEntry } from './auditLog';

const app = getApps().length > 0 ? getApps()[0] : initializeApp(firebaseConfig);
export const db = getFirestore(app, firebaseConfig.firestoreDatabaseId);
export const firebaseAuth = getAuth(app);

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  };
}

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): never {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: firebaseAuth.currentUser?.uid ?? null,
      email: firebaseAuth.currentUser?.email ?? null,
      emailVerified: firebaseAuth.currentUser?.emailVerified ?? null,
      isAnonymous: firebaseAuth.currentUser?.isAnonymous ?? null,
      tenantId: firebaseAuth.currentUser?.tenantId ?? null,
      providerInfo:
        firebaseAuth.currentUser?.providerData?.map((provider) => ({
          providerId: provider.providerId,
          email: provider.email,
        })) ?? [],
    },
    operationType,
    path,
  };
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

export async function testFirestoreConnection(): Promise<boolean> {
  try {
    await getDocFromServer(doc(db, 'test', 'connection'));
    return true;
  } catch (error) {
    if (
      error instanceof Error &&
      error.message.includes('the client is offline')
    ) {
      console.error('Please check your Firebase configuration.');
      return false;
    }
    // Permission-denied on the probe doc confirms we reached Firestore online.
    return true;
  }
}

// Blueprint-synchronized validation & truncation helpers
const DATE_KEY_PATTERN = /^\d{4}-\d{2}-\d{2}$/;
const DOC_ID_PATTERN = /^[a-zA-Z0-9_-]{1,128}$/;

function clampStr(value: unknown, maxLen: number): string {
  const str = typeof value === 'string' ? value : String(value ?? '');
  return str.slice(0, maxLen);
}

function safeNumber(value: unknown, fallback = 0): number {
  const n = typeof value === 'number' ? value : Number(value);
  return Number.isFinite(n) ? n : fallback;
}

function sanitizeEmployee(emp: ExcelEmployee, idx: number): ExcelEmployee {
  return {
    rowIndex: safeNumber(emp.rowIndex, idx + 2),
    positionId: clampStr(emp.positionId, 64),
    fullName: clampStr(emp.fullName, 160),
    normalizedName: clampStr(emp.normalizedName, 160),
    positionTitle: clampStr(emp.positionTitle, 120),
    employmentType: emp.employmentType,
    rawEmploymentType: clampStr(emp.rawEmploymentType, 80),
  };
}

function sanitizeSavedRecord(rec: DailyEmployeeSnapshot): DailyEmployeeSnapshot {
  return {
    key: clampStr(rec.key, 64),
    positionId: clampStr(rec.positionId, 64),
    resolvedId: clampStr(rec.resolvedId, 64),
    fullName: clampStr(rec.fullName, 160),
    employmentType: clampStr(rec.employmentType, 80),
    positionTitle: clampStr(rec.positionTitle, 120),
    firstTime: rec.firstTime ? clampStr(rec.firstTime, 16) : null,
    lastTime: rec.lastTime ? clampStr(rec.lastTime, 16) : null,
    workMinutes:
      typeof rec.workMinutes === 'number' && Number.isFinite(rec.workMinutes)
        ? rec.workMinutes
        : null,
    lateMinutes: safeNumber(rec.lateMinutes, 0),
    earlyLeaveMinutes: safeNumber(rec.earlyLeaveMinutes, 0),
    status: rec.status,
    remark: clampStr(rec.remark, 300),
  };
}

export interface FirestoreRosterPayload {
  fileName: string;
  employees: ExcelEmployee[];
}

export interface FirestoreSettingsPayload {
  rules: AttendanceRules;
  holidays: PublicHoliday[];
  lateAlertConfig: LateAlertConfig;
}

export function subscribeToWorkspaceRoster(
  onData: (payload: FirestoreRosterPayload | null) => void,
  onError?: (err: Error) => void
): Unsubscribe {
  const path = 'workspace/roster';
  return onSnapshot(
    doc(db, 'workspace', 'roster'),
    (snap) => {
      if (!snap.exists()) {
        onData(null);
        return;
      }
      const data = snap.data() as {
        fileName?: unknown;
        employees?: unknown;
      };
      const employees = Array.isArray(data.employees)
        ? (data.employees as ExcelEmployee[])
        : [];
      onData({
        fileName: clampStr(data.fileName || 'ฐานข้อมูลบุคลากร (เรียลไทม์)', 200),
        employees,
      });
    },
    (error) => {
      try {
        handleFirestoreError(error, OperationType.GET, path);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(wrapped)));
      }
    }
  );
}

export async function saveRosterToFirestore(
  fileName: string,
  employees: ExcelEmployee[]
): Promise<void> {
  const path = 'workspace/roster';
  const bounded = employees.slice(0, 500).map(sanitizeEmployee);
  try {
    await setDoc(doc(db, 'workspace', 'roster'), {
      fileName: clampStr(fileName || 'ทะเบียนบุคลากร', 200),
      employeeCount: bounded.length,
      employees: bounded,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export function subscribeToWorkspaceSettings(
  onData: (payload: FirestoreSettingsPayload | null) => void,
  onError?: (err: Error) => void
): Unsubscribe {
  const path = 'workspace/settings';
  return onSnapshot(
    doc(db, 'workspace', 'settings'),
    (snap) => {
      if (!snap.exists()) {
        onData(null);
        return;
      }
      const data = snap.data() as Partial<FirestoreSettingsPayload>;
      if (data.rules && Array.isArray(data.holidays) && data.lateAlertConfig) {
        onData({
          rules: data.rules,
          holidays: data.holidays,
          lateAlertConfig: data.lateAlertConfig,
        });
      }
    },
    (error) => {
      try {
        handleFirestoreError(error, OperationType.GET, path);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(wrapped)));
      }
    }
  );
}

export async function saveSettingsToFirestore(
  payload: FirestoreSettingsPayload
): Promise<void> {
  const path = 'workspace/settings';
  try {
    await setDoc(doc(db, 'workspace', 'settings'), {
      rules: payload.rules,
      holidays: payload.holidays.slice(0, 100),
      lateAlertConfig: payload.lateAlertConfig,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export function subscribeToDailySnapshots(
  onData: (snapshots: DailyAuditSnapshot[]) => void,
  onError?: (err: Error) => void
): Unsubscribe {
  const path = 'dailySnapshots';
  const q = query(
    collection(db, path),
    orderBy('dateKey', 'desc'),
    limit(120)
  );
  return onSnapshot(
    q,
    (querySnap) => {
      const list: DailyAuditSnapshot[] = [];
      querySnap.forEach((docSnap) => {
        const d = docSnap.data() as {
          dateKey?: string;
          rawDate?: string;
          thaiDateLabel?: string;
          pdfFileName?: string;
          savedAt?: string;
          pdfEmployeeCount?: number;
          records?: DailyEmployeeSnapshot[];
        };
        if (!d.dateKey || !Array.isArray(d.records)) return;
        const records = d.records;
        let onTime = 0;
        let late = 0;
        let earlyOut = 0;
        let incompleteScan = 0;
        let noScan = 0;
        let notInPdf = 0;
        let unresolvedCount = 0;
        for (const r of records) {
          switch (r.status) {
            case 'on_time':
              onTime++;
              break;
            case 'late':
              late++;
              break;
            case 'early_out':
              earlyOut++;
              break;
            case 'late_and_early_out':
              late++;
              earlyOut++;
              break;
            case 'incomplete_scan':
              incompleteScan++;
              break;
            case 'no_scan':
              noScan++;
              break;
            case 'not_in_pdf':
              notInPdf++;
              break;
          }
          if (
            (r.status === 'late' ||
              r.status === 'early_out' ||
              r.status === 'late_and_early_out' ||
              r.status === 'incomplete_scan' ||
              r.status === 'no_scan') &&
            !String(r.remark ?? '').trim()
          ) {
            unresolvedCount++;
          }
        }
        list.push({
          dateKey: d.dateKey,
          rawDate: d.rawDate ?? d.dateKey,
          thaiDateLabel: d.thaiDateLabel ?? d.dateKey,
          monthKey: d.dateKey.slice(0, 7),
          pdfFileName: d.pdfFileName ?? '',
          savedAt: d.savedAt ?? '',
          totalExcel: records.length,
          totalPdf: safeNumber(d.pdfEmployeeCount, records.length),
          onTime,
          late,
          earlyOut,
          incompleteScan,
          noScan,
          notInPdf,
          unresolvedCount,
          records,
        });
      });
      // Sort ascending by dateKey to match existing dailySnapshots ordering
      list.sort((a, b) => a.dateKey.localeCompare(b.dateKey));
      onData(list);
    },
    (error) => {
      try {
        handleFirestoreError(error, OperationType.LIST, path);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(wrapped)));
      }
    }
  );
}

function buildSnapshotDocData(snapshot: DailyAuditSnapshot) {
  const boundedRecords = snapshot.records.slice(0, 500).map(sanitizeSavedRecord);
  return {
    dateKey: clampStr(snapshot.dateKey, 10),
    rawDate: clampStr(snapshot.rawDate, 32),
    thaiDateLabel: clampStr(snapshot.thaiDateLabel, 64),
    pdfFileName: clampStr(snapshot.pdfFileName, 200),
    savedAt: clampStr(snapshot.savedAt || new Date().toISOString(), 40),
    pdfEmployeeCount: Math.max(0, Math.min(2000, safeNumber(snapshot.totalPdf, boundedRecords.length))),
    records: boundedRecords,
    updatedAt: serverTimestamp(),
  };
}

export async function saveDailySnapshotToFirestore(
  snapshot: DailyAuditSnapshot
): Promise<void> {
  if (!DATE_KEY_PATTERN.test(snapshot.dateKey)) return;
  const path = `dailySnapshots/${snapshot.dateKey}`;
  try {
    await setDoc(doc(db, 'dailySnapshots', snapshot.dateKey), buildSnapshotDocData(snapshot));
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function saveDailySnapshotsBatchToFirestore(
  snapshots: DailyAuditSnapshot[]
): Promise<void> {
  const valid = snapshots.filter((s) => DATE_KEY_PATTERN.test(s.dateKey));
  if (valid.length === 0) return;

  // Firestore batch limit is 500 ops; chunk safely at 40
  for (let i = 0; i < valid.length; i += 40) {
    const chunk = valid.slice(i, i + 40);
    const batch = writeBatch(db);
    for (const snap of chunk) {
      batch.set(doc(db, 'dailySnapshots', snap.dateKey), buildSnapshotDocData(snap));
    }
    try {
      await batch.commit();
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, 'dailySnapshots');
    }
  }
}

export async function deleteDailySnapshotFromFirestore(
  dateKey: string
): Promise<void> {
  if (!DATE_KEY_PATTERN.test(dateKey)) return;
  const path = `dailySnapshots/${dateKey}`;
  try {
    await deleteDoc(doc(db, 'dailySnapshots', dateKey));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

export function subscribeToPlannedLeaves(
  onData: (entries: PlannedLeaveEntry[]) => void,
  onError?: (err: Error) => void
): Unsubscribe {
  const path = 'plannedLeaves';
  const q = query(
    collection(db, path),
    orderBy('startDateKey', 'desc'),
    limit(200)
  );
  return onSnapshot(
    q,
    (querySnap) => {
      const list: PlannedLeaveEntry[] = [];
      querySnap.forEach((docSnap) => {
        const d = docSnap.data() as Partial<PlannedLeaveEntry>;
        if (!d.id || !d.fullName || !d.startDateKey || !d.reason) return;
        list.push({
          id: d.id,
          positionId: d.positionId ?? '',
          fullName: d.fullName,
          employmentType: d.employmentType ?? '',
          positionTitle: d.positionTitle ?? '',
          reason: d.reason,
          startDateKey: d.startDateKey,
          endDateKey: d.endDateKey ?? d.startDateKey,
          excludeWeekendsAndHolidays: d.excludeWeekendsAndHolidays !== false,
          note: d.note ?? '',
          createdAt: d.createdAt ?? '',
        });
      });
      onData(list);
    },
    (error) => {
      try {
        handleFirestoreError(error, OperationType.LIST, path);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(wrapped)));
      }
    }
  );
}

function buildPlannedLeaveDocData(entry: PlannedLeaveEntry) {
  const safeId = DOC_ID_PATTERN.test(entry.id)
    ? entry.id
    : `pl-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
  const startDateKey = DATE_KEY_PATTERN.test(entry.startDateKey)
    ? entry.startDateKey
    : '2026-01-01';
  const endDateKey = DATE_KEY_PATTERN.test(entry.endDateKey)
    ? entry.endDateKey
    : startDateKey;
  return {
    id: safeId,
    positionId: clampStr(entry.positionId, 64),
    fullName: clampStr(entry.fullName.trim() || 'ไม่ระบุชื่อ', 160),
    employmentType: clampStr(entry.employmentType, 80),
    positionTitle: clampStr(entry.positionTitle, 120),
    reason: clampStr(entry.reason.trim() || 'ลาพักผ่อน', 120),
    startDateKey,
    endDateKey,
    excludeWeekendsAndHolidays: Boolean(entry.excludeWeekendsAndHolidays),
    note: clampStr(entry.note, 300),
    createdAt: clampStr(entry.createdAt || new Date().toISOString(), 40),
    updatedAt: serverTimestamp(),
  };
}

export async function savePlannedLeaveToFirestore(
  entry: PlannedLeaveEntry
): Promise<void> {
  const docData = buildPlannedLeaveDocData(entry);
  const path = `plannedLeaves/${docData.id}`;
  try {
    await setDoc(doc(db, 'plannedLeaves', docData.id), docData);
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function savePlannedLeavesBatchToFirestore(
  entries: PlannedLeaveEntry[]
): Promise<void> {
  if (entries.length === 0) return;
  for (let i = 0; i < entries.length; i += 40) {
    const chunk = entries.slice(i, i + 40);
    const batch = writeBatch(db);
    for (const entry of chunk) {
      const docData = buildPlannedLeaveDocData(entry);
      batch.set(doc(db, 'plannedLeaves', docData.id), docData);
    }
    try {
      await batch.commit();
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, 'plannedLeaves');
    }
  }
}

export async function deletePlannedLeaveFromFirestore(
  leaveId: string
): Promise<void> {
  if (!DOC_ID_PATTERN.test(leaveId)) return;
  const path = `plannedLeaves/${leaveId}`;
  try {
    await deleteDoc(doc(db, 'plannedLeaves', leaveId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

const VALID_AUDIT_CATEGORIES = new Set<AuditLogCategory>([
  'remark',
  'planned_leave',
  'roster',
  'upload',
  'snapshot',
  'settings',
  'sync',
]);

export function subscribeToAuditLogs(
  onData: (logs: AuditLogEntry[]) => void,
  onError?: (err: Error) => void
): Unsubscribe {
  const path = 'auditLogs';
  const q = query(
    collection(db, path),
    orderBy('createdAt', 'desc'),
    limit(250)
  );
  return onSnapshot(
    q,
    (querySnap) => {
      const list: AuditLogEntry[] = [];
      querySnap.forEach((docSnap) => {
        const d = docSnap.data() as {
          id?: string;
          category?: AuditLogCategory;
          action?: string;
          targetName?: string;
          dateLabel?: string;
          beforeValue?: string;
          afterValue?: string;
          actorName?: string;
          createdAt?: Timestamp | null;
        };
        if (!d.id || !d.action) return;
        const category: AuditLogCategory =
          d.category && VALID_AUDIT_CATEGORIES.has(d.category)
            ? d.category
            : 'remark';
        const createdAtIso =
          d.createdAt && typeof d.createdAt.toDate === 'function'
            ? d.createdAt.toDate().toISOString()
            : new Date().toISOString();
        list.push({
          id: d.id,
          category,
          action: d.action,
          targetName: d.targetName ?? '',
          dateLabel: d.dateLabel ?? '',
          beforeValue: d.beforeValue ?? '',
          afterValue: d.afterValue ?? '',
          actorName: d.actorName ?? 'เจ้าหน้าที่',
          createdAtIso,
        });
      });
      onData(list);
    },
    (error) => {
      try {
        handleFirestoreError(error, OperationType.LIST, path);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(wrapped)));
      }
    }
  );
}

export async function appendAuditLogToFirestore(
  entry: AuditLogEntry
): Promise<void> {
  const safeId = DOC_ID_PATTERN.test(entry.id)
    ? entry.id
    : `log-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
  const category: AuditLogCategory = VALID_AUDIT_CATEGORIES.has(entry.category)
    ? entry.category
    : 'remark';
  const path = `auditLogs/${safeId}`;
  try {
    await setDoc(doc(db, 'auditLogs', safeId), {
      id: safeId,
      category,
      action: clampStr(entry.action.trim() || 'แก้ไขข้อมูล', 120),
      targetName: clampStr(entry.targetName.trim(), 160),
      dateLabel: clampStr(entry.dateLabel.trim(), 64),
      beforeValue: clampStr(entry.beforeValue.trim(), 240),
      afterValue: clampStr(entry.afterValue.trim(), 240),
      actorName: clampStr(entry.actorName.trim() || 'เจ้าหน้าที่', 100),
      createdAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, path);
  }
}

