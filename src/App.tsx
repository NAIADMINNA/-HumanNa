import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { CloudUpload, Lock, Menu, RefreshCw, Table2, Unlock, Upload, X } from 'lucide-react';
import type {
  AttendanceRules,
  ExcelEmployee,
  MatchedAttendanceRecord,
  MorningRuleSlot,
  PdfEmployee,
  PdfParseResult,
} from './types/attendance';
import { parseExcelBuffer } from './utils/excelParser';
import { parseAttendancePdf } from './utils/pdfParser';
import { normalizeEmploymentType, normalizeThaiName } from './utils/thaiPdfDecoder';
import {
  DEFAULT_RULES,
  buildRulesForMorningSlot,
  getMorningSlotMeta,
  loadSavedRules,
  matchAttendanceData,
  normalizeAttendanceRules,
  saveRulesToStorage,
} from './utils/matcher';
import {
  buildDailyMorningBriefingText,
  buildDualDailyMorningBriefingText,
  exportAttendanceToCsv,
  exportAttendanceToExcel,
} from './utils/exporter';
import type { User } from 'firebase/auth';
import {
  buildDailySnapshot,
  clearAllDailySnapshots,
  clearMasterRosterFromStorage,
  deleteDailySnapshot,
  isArchiveClearedByAdmin,
  isRecordPendingAction,
  loadDailyArchive,
  loadMasterRosterFromStorage,
  markArchiveClearedByAdmin,
  normalizeDateKey,
  reevaluateDailySnapshot,
  saveDailyArchive,
  saveMasterRosterToStorage,
  upsertDailySnapshot,
  type DailyAuditSnapshot,
} from './utils/dailyArchive';
import {
  clearAccessToken,
  googleSignIn,
  initAuth,
  logout,
} from './utils/googleAuth';
import {
  DEFAULT_DRIVE_FOLDER_ID,
  DEFAULT_SHEET_TITLE,
  DRIVE_APP_FOLDER_NAME,
  DriveAuthExpiredError,
  deleteDriveFile,
  downloadDriveArchive,
  downloadDriveFileBuffer,
  ensureAppFolder,
  listDriveAppFiles,
  uploadFileToDrive,
  type DriveFileRole,
  type SavedDriveFile,
} from './utils/googleDriveStorage';
import {
  buildGoogleSheetUrl,
  loadAttendanceFromGoogleSheet,
  syncAttendanceToGoogleSheet,
} from './utils/googleSheetsStorage';
import {
  WORKSPACE_BRIDGE_TOKEN,
  checkWorkspaceBridgeStatus,
  isWorkspaceBridgeToken,
} from './utils/workspaceBridge';
import {
  applyPlannedLeavesToMatchedRecords,
  detectPlannedLeaveScanConflicts,
  doesPlannedLeaveMatchEmployee,
  expandPlannedLeaveWorkdays,
  formatPlannedLeaveRemark,
  formatThaiDateRange,
  getTodayDateKey,
  loadPlannedLeaves,
  savePlannedLeaves,
  type PlannedLeaveEntry,
} from './utils/plannedLeaves';
import {
  appendAuditLogToFirestore,
  deleteDailySnapshotFromFirestore,
  deletePlannedLeaveFromFirestore,
  saveDailySnapshotsBatchToFirestore,
  saveDailySnapshotToFirestore,
  savePlannedLeavesBatchToFirestore,
  savePlannedLeaveToFirestore,
  saveRosterToFirestore,
  saveSettingsToFirestore,
  subscribeToAuditLogs,
  subscribeToDailySnapshots,
  subscribeToPlannedLeaves,
  subscribeToWorkspaceRoster,
  subscribeToWorkspaceSettings,
  testFirestoreConnection,
} from './utils/firestoreSync';
import {
  createAuditLogId,
  loadAuditActorName,
  loadLocalAuditLogs,
  saveAuditActorName,
  saveLocalAuditLogs,
  type AuditLogCategory,
  type AuditLogEntry,
} from './utils/auditLog';
import { Sidebar, type AppView } from './components/Sidebar';
import { SummaryStrip, type StatusFilter } from './components/SummaryStrip';
import { DailyBriefingCard } from './components/DailyBriefingCard';
import { AttendanceTable } from './components/AttendanceTable';
import { DailyMonthlyDashboard } from './components/DailyMonthlyDashboard';
import { PdfNamesPanel } from './components/PdfNamesPanel';
import { AnomaliesPanel } from './components/AnomaliesPanel';
import { SetupAndRulesPanel } from './components/SetupAndRulesPanel';
import { SystemBlueprintPanel } from './components/SystemBlueprintPanel';
import { DriveConfirmModal } from './components/DriveConfirmModal';
import { GoogleDriveSyncCard } from './components/GoogleDriveSyncCard';
import { AuditDateNavigator } from './components/AuditDateNavigator';
import { BatchLeaveModal } from './components/BatchLeaveModal';
import { AdminPinModal } from './components/AdminPinModal';
import { PlannedLeavesPanel } from './components/PlannedLeavesPanel';
import { AuditLogPanel } from './components/AuditLogPanel';
import {
  ExecutivePrintReportModal,
  type ExecutivePrintReportPayload,
} from './components/ExecutivePrintReportModal';
import {
  IndividualAttendanceProfileModal,
  type IndividualProfileTarget,
} from './components/IndividualAttendanceProfileModal';
import {
  hashAdminPin,
  loadAdminPinConfig,
  loadLateAlertConfig,
  loadPublicHolidays,
  saveAdminPinConfig,
  saveLateAlertConfig,
  savePublicHolidays,
  verifyAdminPin,
  type AdminPinConfig,
  type LateAlertConfig,
  type PublicHoliday,
} from './utils/adminSettings';
import { PersonnelRosterManager } from './components/PersonnelRosterManager';
import { SystemBackupRestoreCard } from './components/SystemBackupRestoreCard';
import {
  createSystemBackupPayload,
  downloadSystemBackupJson,
  loadRetiredEmployees,
  saveRetiredEmployees,
  type RetiredEmployee,
  type SystemBackupPayload,
} from './utils/systemBackup';

const SAMPLE_EXCEL_URL = `${import.meta.env.BASE_URL}assets/aistudio/______00_120a7d02.csv`;
const SAMPLE_PDF_URL = `${import.meta.env.BASE_URL}assets/aistudio/013_30.11.2569_5afd1878.pdf`;

interface PendingDriveUploadItem {
  fileName: string;
  mimeType: string;
  data: ArrayBuffer | string;
  role: DriveFileRole;
  label: string;
}

interface PendingSheetSyncSpec {
  roster: ExcelEmployee[];
  snapshots: DailyAuditSnapshot[];
  includeDailyTabsForDateKeys?: string[];
  plannedLeaves?: PlannedLeaveEntry[];
  summaryLabel: string;
}

interface ConfirmModalConfig {
  title: string;
  description: string;
  details: string[];
  confirmLabel: string;
  variant: 'primary' | 'danger';
  onConfirm: () => Promise<void>;
}

function inferExcelMimeType(fileName: string, providedType?: string): string {
  if (providedType) return providedType;
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.csv')) return 'text/csv';
  if (lower.endsWith('.xls')) return 'application/vnd.ms-excel';
  return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
}

function mergeDailySnapshots(
  local: DailyAuditSnapshot[],
  remote: DailyAuditSnapshot[]
): DailyAuditSnapshot[] {
  const byDate = new Map<string, DailyAuditSnapshot>();
  for (const snap of local) {
    byDate.set(snap.dateKey, snap);
  }
  for (const snap of remote) {
    const existing = byDate.get(snap.dateKey);
    if (!existing || (snap.savedAt || '') >= (existing.savedAt || '')) {
      byDate.set(snap.dateKey, snap);
    }
  }
  const merged = Array.from(byDate.values()).sort((a, b) =>
    a.dateKey.localeCompare(b.dateKey)
  );
  saveDailyArchive(merged);
  return merged;
}

function normalizeIdForLookup(id: string | undefined | null): string {
  const s = (id ?? '').trim();
  if (!s) return '';
  return /^\d+$/.test(s) ? s.replace(/^0+/, '') || '0' : s.toLowerCase();
}

function doesSnapshotRecordMatchEmployee(
  rec: DailyAuditSnapshot['records'][number],
  emp: ExcelEmployee
): boolean {
  const empNormName = emp.normalizedName || normalizeThaiName(emp.fullName);
  if (empNormName && normalizeThaiName(rec.fullName) === empNormName) {
    return true;
  }
  const empNormId = normalizeIdForLookup(emp.positionId);
  if (empNormId) {
    if (normalizeIdForLookup(rec.positionId) === empNormId) return true;
    if (normalizeIdForLookup(rec.resolvedId) === empNormId) return true;
  }
  return false;
}

function extractRemarksForRoster(
  snapshot: DailyAuditSnapshot | undefined,
  roster: ExcelEmployee[]
): Record<string, string> {
  if (!snapshot) return {};
  const map: Record<string, string> = {};

  const byExactId = new Map<string, ExcelEmployee>();
  const byNormId = new Map<string, ExcelEmployee>();
  const byNormName = new Map<string, ExcelEmployee>();
  for (const emp of roster) {
    const pid = emp.positionId.trim();
    if (pid) {
      byExactId.set(pid, emp);
      byNormId.set(normalizeIdForLookup(pid), emp);
    }
    const nName = emp.normalizedName || normalizeThaiName(emp.fullName);
    if (nName) byNormName.set(nName, emp);
  }

  for (const rec of snapshot.records) {
    const trimmed = rec.remark?.trim();
    if (!trimmed) continue;

    map[rec.key] = trimmed;

    const pid = rec.positionId?.trim() || '';
    const rid = rec.resolvedId?.trim() || '';
    const matchedEmp =
      (pid
        ? byExactId.get(pid) ?? byNormId.get(normalizeIdForLookup(pid))
        : undefined) ??
      (rid
        ? byExactId.get(rid) ?? byNormId.get(normalizeIdForLookup(rid))
        : undefined) ??
      byNormName.get(normalizeThaiName(rec.fullName));

    if (matchedEmp) {
      map[`row-${matchedEmp.rowIndex}`] = trimmed;
    }
  }

  return map;
}

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

export default function App() {
  const [activeView, setActiveView] = useState<AppView>('audit');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [copiedBriefing, setCopiedBriefing] = useState(false);
  const [copiedDualBriefing, setCopiedDualBriefing] = useState(false);
  const [pendingSheetChanges, setPendingSheetChanges] = useState<
    Array<{ id: string; dateKey: string; label: string }>
  >([]);

  const [excelEmployees, setExcelEmployees] = useState<ExcelEmployee[]>([]);
  const [excelBuffer, setExcelBuffer] = useState<ArrayBuffer | null>(null);
  const [excelMimeType, setExcelMimeType] = useState<string>('text/csv');
  const [pdfResult, setPdfResult] = useState<PdfParseResult | null>(null);
  const [pdfBuffer, setPdfBuffer] = useState<ArrayBuffer | null>(null);
  const [pdfExtractionMode, setPdfExtractionMode] = useState<'decoder' | 'gemini'>('decoder');
  const [isRunningAiOcr, setIsRunningAiOcr] = useState(false);
  const [isBatchImporting, setIsBatchImporting] = useState(false);

  const [excelFileName, setExcelFileName] = useState('');
  const [pdfFileName, setPdfFileName] = useState('');

  const [selectedDate, setSelectedDate] = useState('');
  const [rules, setRules] = useState<AttendanceRules>(() => loadSavedRules());
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');

  const [confirmedIds, setConfirmedIds] = useState<Record<string, string>>({});
  const [remarks, setRemarks] = useState<Record<string, string>>({});

  const [dailySnapshots, setDailySnapshots] = useState<DailyAuditSnapshot[]>(() =>
    loadDailyArchive()
  );
  const [plannedLeaves, setPlannedLeaves] = useState<PlannedLeaveEntry[]>(() =>
    loadPlannedLeaves()
  );
  const [retiredEmployees, setRetiredEmployees] = useState<RetiredEmployee[]>(() =>
    loadRetiredEmployees()
  );

  // Feature 2: Public Holidays, Feature 4: Monthly Late Alerts, Feature 5: Admin PIN Lock
  const [holidays, setHolidays] = useState<PublicHoliday[]>(() =>
    loadPublicHolidays()
  );
  const [lateAlertConfig, setLateAlertConfig] = useState<LateAlertConfig>(() =>
    loadLateAlertConfig()
  );
  const [adminPinConfig, setAdminPinConfig] = useState<AdminPinConfig>(() =>
    loadAdminPinConfig()
  );
  const [isAdminUnlocked, setIsAdminUnlocked] = useState(false);
  const [pinModalOpen, setPinModalOpen] = useState(false);
  const [pendingProtectedAction, setPendingProtectedAction] = useState<
    (() => void) | null
  >(null);

  // Feature 1: Multi-day leave modal, Feature 3: Print-ready A4 Report modal
  const [batchLeaveTarget, setBatchLeaveTarget] =
    useState<MatchedAttendanceRecord | null>(null);
  const [printReportPayload, setPrintReportPayload] =
    useState<ExecutivePrintReportPayload | null>(null);
  const [profileTarget, setProfileTarget] =
    useState<IndividualProfileTarget | null>(null);

  const isAdminLocked = adminPinConfig.enabled && !isAdminUnlocked;

  // Google Drive Auth & Sync State (OAuth access token kept strictly in memory)
  const [driveUser, setDriveUser] = useState<User | null>(null);
  const [driveAccessToken, setDriveAccessToken] = useState<string | null>(null);
  const [workspaceBridgeEnabled, setWorkspaceBridgeEnabled] = useState(false);
  const [bridgeUnavailableReason, setBridgeUnavailableReason] = useState<
    'missing_env' | 'invalid_url' | 'no_backend' | null
  >(null);
  const firestoreHasDataRef = useRef({
    roster: false,
    snapshots: false,
    plannedLeaves: false,
  });
  const remarkFirestoreTimersRef = useRef<Record<string, number>>({});
  const remarkAuditBeforeRef = useRef<Record<string, string>>({});
  const [auditLogs, setAuditLogs] = useState<AuditLogEntry[]>(() =>
    loadLocalAuditLogs()
  );
  const [auditActorName, setAuditActorName] = useState<string>(() =>
    loadAuditActorName()
  );
  const [isSigningInDrive, setIsSigningInDrive] = useState(false);
  const [isDriveBusy, setIsDriveBusy] = useState(false);
  const [targetDriveFolderId, setTargetDriveFolderId] = useState<string>(() => {
    try {
      return (
        window.localStorage.getItem('hr_attendance_drive_folder_id_v1') ||
        DEFAULT_DRIVE_FOLDER_ID
      );
    } catch {
      return DEFAULT_DRIVE_FOLDER_ID;
    }
  });
  const [driveFolderName, setDriveFolderName] = useState<string | null>(null);
  const [driveFiles, setDriveFiles] = useState<SavedDriveFile[]>([]);
  const [hasUnsavedLocalUpload, setHasUnsavedLocalUpload] = useState(false);
  const [pendingDrivePdfUploads, setPendingDrivePdfUploads] = useState<
    Array<{ fileName: string; data: ArrayBuffer }>
  >([]);
  const [autoPromptAfterUpload, setAutoPromptAfterUpload] = useState(true);
  const [confirmModal, setConfirmModal] = useState<ConfirmModalConfig | null>(null);

  const [isLoading, setIsLoading] = useState(true);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  const activeDriveSheet = useMemo(
    () =>
      driveFiles.find(
        (f) => f.role === 'google_sheet' && f.name === DEFAULT_SHEET_TITLE
      ) ??
      driveFiles.find((f) => f.role === 'google_sheet') ??
      null,
    [driveFiles]
  );

  const activeSheetUrl = useMemo(
    () =>
      activeDriveSheet
        ? activeDriveSheet.webViewLink ||
          buildGoogleSheetUrl(activeDriveSheet.id)
        : null,
    [activeDriveSheet]
  );

  const showToast = useCallback((msg: string) => {
    setToastMessage(msg);
    window.setTimeout(() => {
      setToastMessage((prev) => (prev === msg ? null : prev));
    }, 3600);
  }, []);

  useEffect(() => {
    saveRulesToStorage(rules);
  }, [rules]);

  useEffect(() => {
    savePlannedLeaves(plannedLeaves);
  }, [plannedLeaves]);

  useEffect(() => {
    savePublicHolidays(holidays);
  }, [holidays]);

  useEffect(() => {
    saveLateAlertConfig(lateAlertConfig);
  }, [lateAlertConfig]);

  useEffect(() => {
    saveAdminPinConfig(adminPinConfig);
  }, [adminPinConfig]);

  useEffect(() => {
    saveRetiredEmployees(retiredEmployees);
  }, [retiredEmployees]);

  useEffect(() => {
    if (dailySnapshots.length > 0) {
      markArchiveClearedByAdmin(false);
    }
  }, [dailySnapshots.length]);

  const requestAdminUnlock = useCallback((afterUnlock?: () => void) => {
    setPendingProtectedAction(() => afterUnlock ?? null);
    setPinModalOpen(true);
  }, []);

  const handleSetAdminPin = useCallback(
    async (pin: string) => {
      const pinHash = await hashAdminPin(pin);
      setAdminPinConfig({ enabled: true, pinHash });
      setIsAdminUnlocked(true);
      showToast('ตั้งรหัส Admin PIN เรียบร้อยแล้ว');
    },
    [showToast]
  );

  const handleDisableAdminPin = useCallback(() => {
    setAdminPinConfig({ enabled: false, pinHash: '' });
    setIsAdminUnlocked(false);
    showToast('ปิดการใช้งานโหมดล็อกสิทธิ์แอดมินแล้ว');
  }, [showToast]);

  const handleLockAdmin = useCallback(() => {
    setIsAdminUnlocked(false);
    setActiveView((prev) =>
      prev === 'setup' || prev === 'architecture' ? 'dashboard' : prev
    );
    showToast('ล็อกสิทธิ์แอดมินและซ่อนเมนูตั้งค่าเรียบร้อยแล้ว');
  }, [showToast]);

  const handleSelectView = useCallback(
    (view: AppView) => {
      if ((view === 'setup' || view === 'architecture') && isAdminLocked) {
        requestAdminUnlock(() => setActiveView(view));
        return;
      }
      setActiveView(view);
    },
    [isAdminLocked, requestAdminUnlock]
  );

  const handleChangeAuditActorName = useCallback(
    (nextName: string) => {
      const clean = nextName.trim().slice(0, 100);
      setAuditActorName(clean);
      saveAuditActorName(clean);
      showToast(
        clean
          ? `ตั้งชื่อผู้ดำเนินการเครื่องนี้เป็น "${clean}" แล้ว`
          : 'ล้างชื่อเครื่องแล้ว (ใช้ค่าเริ่มต้น)'
      );
    },
    [showToast]
  );

  const recordAuditLog = useCallback(
    (params: {
      category: AuditLogCategory;
      action: string;
      targetName?: string;
      dateLabel?: string;
      beforeValue?: string;
      afterValue?: string;
    }) => {
      const actor =
        auditActorName.trim() ||
        driveUser?.displayName?.trim() ||
        'เจ้าหน้าที่ (ไม่ระบุชื่อ)';
      const entry: AuditLogEntry = {
        id: createAuditLogId(),
        category: params.category,
        action: params.action,
        targetName: params.targetName ?? '',
        dateLabel: params.dateLabel ?? '',
        beforeValue: params.beforeValue ?? '',
        afterValue: params.afterValue ?? '',
        actorName: actor,
        createdAtIso: new Date().toISOString(),
      };
      setAuditLogs((prev) => {
        const next = [entry, ...prev.filter((item) => item.id !== entry.id)].slice(
          0,
          250
        );
        saveLocalAuditLogs(next);
        return next;
      });
      void appendAuditLogToFirestore(entry).catch(() => {});
    },
    [auditActorName, driveUser]
  );

  const recordAuditLogRef = useRef(recordAuditLog);
  recordAuditLogRef.current = recordAuditLog;

  const handleUpdateRules = useCallback(
    (next: AttendanceRules) => {
      const normalized = normalizeAttendanceRules(next);
      setRules(normalized);
      void saveSettingsToFirestore({
        rules: normalized,
        holidays,
        lateAlertConfig,
      }).catch(() => {});
      recordAuditLogRef.current({
        category: 'settings',
        action: 'ปรับเกณฑ์เวลาเข้า–ออกงาน',
        targetName: 'เกณฑ์เวลาปฏิบัติงาน',
        afterValue: `รอบหลัก ${normalized.morningStartPrimary} / รอบรอง ${normalized.morningStartSecondary} น.`,
      });
    },
    [holidays, lateAlertConfig]
  );

  const handleUpdateHolidays = useCallback(
    (nextHolidays: PublicHoliday[]) => {
      setHolidays(nextHolidays);
      void saveSettingsToFirestore({
        rules,
        holidays: nextHolidays,
        lateAlertConfig,
      }).catch(() => {});
      recordAuditLogRef.current({
        category: 'settings',
        action: 'อัปเดตปฏิทินวันหยุดราชการ',
        targetName: 'วันหยุดนักขัตฤกษ์',
        afterValue: `${nextHolidays.length} วัน`,
      });
    },
    [lateAlertConfig, rules]
  );

  const handleUpdateLateAlertConfig = useCallback(
    (nextConfig: LateAlertConfig) => {
      setLateAlertConfig(nextConfig);
      void saveSettingsToFirestore({
        rules,
        holidays,
        lateAlertConfig: nextConfig,
      }).catch(() => {});
      recordAuditLogRef.current({
        category: 'settings',
        action: 'ปรับเกณฑ์แจ้งเตือนมาสายสะสม',
        targetName: 'เกณฑ์แจ้งเตือนรายเดือน',
        afterValue: nextConfig.enabled
          ? `เปิดแจ้งเตือน · สายเกิน ${nextConfig.maxLateCountPerMonth} ครั้ง/เดือน หรือ ${nextConfig.maxLateMinutesPerMonth} นาที/เดือน`
          : 'ปิดการแจ้งเตือนมาสายสะสม',
      });
    },
    [holidays, rules]
  );

  const handleSelectMorningSlot = useCallback((slot: MorningRuleSlot) => {
    setRules((prev) =>
      normalizeAttendanceRules({
        ...prev,
        activeMorningSlot: slot,
      })
    );
  }, []);

  const loadSampleFiles = useCallback(async (forceSample = false) => {
    setIsLoading(true);
    setErrorMessage(null);
    try {
      // On initial page load (forceSample === false), never inject phantom sample CSV/PDF files.
      // Restore only real locally saved data if present, otherwise start cleanly empty.
      if (!forceSample) {
        if (isArchiveClearedByAdmin()) {
          setExcelEmployees([]);
          setExcelBuffer(null);
          setExcelFileName('');
          setPdfResult(null);
          setPdfBuffer(null);
          setPdfFileName('');
          setSelectedDate('');
          setConfirmedIds({});
          setRemarks({});
          setIsLoading(false);
          return;
        }

        const savedRoster = loadMasterRosterFromStorage();
        const savedArchive = loadDailyArchive();

        if (savedRoster && savedRoster.employees.length > 0) {
          setExcelEmployees(savedRoster.employees);
          setExcelFileName(savedRoster.fileName);
        } else if (savedArchive.length > 0) {
          const latest = savedArchive[savedArchive.length - 1];
          const derivedRoster: ExcelEmployee[] = latest.records.map((r, idx) => ({
            rowIndex: idx + 1,
            positionId: r.resolvedId || '',
            fullName: r.fullName,
            normalizedName: normalizeThaiName(r.fullName),
            positionTitle: r.positionTitle || '',
            employmentType: normalizeEmploymentType(r.employmentType),
            rawEmploymentType: r.employmentType,
          }));
          setExcelEmployees(derivedRoster);
          setExcelFileName(
            derivedRoster.length > 0 ? 'ทะเบียนบุคลากร (จากคลังในเครื่อง)' : ''
          );
        } else {
          setExcelEmployees([]);
          setExcelFileName('');
        }

        if (savedArchive.length > 0) {
          const latest = savedArchive[savedArchive.length - 1];
          const syntheticEmployees: PdfEmployee[] = [];
          for (const rec of latest.records) {
            if (rec.status !== 'not_in_pdf' && rec.resolvedId) {
              syntheticEmployees.push({
                employeeId: rec.resolvedId,
                rawName: rec.fullName,
                decodedName: rec.fullName,
                normalizedName: normalizeThaiName(rec.fullName),
                pageNumber: 1,
                punches: [
                  {
                    date: latest.rawDate,
                    firstTime: rec.firstTime,
                    lastTime: rec.lastTime,
                    pageNumber: 1,
                  },
                ],
              });
            }
          }
          setPdfResult({
            reportTitle: `รายงานข้อมูลดิบ ${latest.thaiDateLabel}`,
            dateRange: latest.thaiDateLabel,
            pageCount: 1,
            employees: syntheticEmployees,
            availableDates: [latest.rawDate],
            crossPageFixedCount: 0,
          });
          setPdfBuffer(null);
          setPdfFileName(latest.pdfFileName);
          setSelectedDate(latest.rawDate);
          setRemarks({});
        } else {
          setPdfResult(null);
          setPdfBuffer(null);
          setPdfFileName('');
          setSelectedDate('');
          setRemarks({});
        }
        setConfirmedIds({});
        setIsLoading(false);
        return;
      }

      markArchiveClearedByAdmin(false);

      const [excelResp, pdfResp] = await Promise.all([
        fetch(SAMPLE_EXCEL_URL),
        fetch(SAMPLE_PDF_URL),
      ]);

      if (!excelResp.ok || !pdfResp.ok) {
        throw new Error(
          'ไม่สามารถโหลดไฟล์ตัวอย่างเริ่มต้นได้ กรุณาอัปโหลดไฟล์ Excel และ PDF ใหม่'
        );
      }

      const [excelBuf, pdfBuf] = await Promise.all([
        excelResp.arrayBuffer(),
        pdfResp.arrayBuffer(),
      ]);

      const parsedExcel = parseExcelBuffer(excelBuf, 'รายชื่อบุคลากร.csv');
      const resolvedExcelName = 'รายชื่อบุคลากร_ตัวอย่าง.csv';

      const parsedPdf = await parseAttendancePdf(pdfBuf);
      const firstDate = parsedPdf.availableDates[0] ?? '';

      setExcelEmployees(parsedExcel);
      setExcelBuffer(excelBuf);
      setExcelMimeType('text/csv');
      setPdfResult(parsedPdf);
      setPdfBuffer(pdfBuf);
      setPdfExtractionMode('decoder');
      setExcelFileName(resolvedExcelName);
      setPdfFileName('013_30.11.2569.pdf');
      setSelectedDate(firstDate);
      setConfirmedIds({});
      setRemarks({});

      setDailySnapshots((prev) => {
        const { dateKey } = normalizeDateKey(firstDate);
        const existing = prev.find((d) => d.dateKey === dateKey);
        const preservedRemarks = extractRemarksForRoster(existing, parsedExcel);
        const matched = matchAttendanceData(
          parsedExcel,
          parsedPdf,
          firstDate,
          DEFAULT_RULES,
          {},
          preservedRemarks
        );
        const snap = buildDailySnapshot(
          firstDate,
          '013_30.11.2569.pdf',
          parsedPdf.employees.length,
          matched.records
        );
        return upsertDailySnapshot(prev, snap);
      });
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'เกิดข้อผิดพลาดในการอ่านไฟล์ข้อมูล'
      );
    } finally {
      setIsLoading(false);
    }
  }, []);

  useEffect(() => {
    void loadSampleFiles(false);
  }, [loadSampleFiles]);

  // Listen to Firebase Auth state (token remains in-memory only)
  useEffect(() => {
    return initAuth(
      (user, token) => {
        setDriveUser(user);
        setDriveAccessToken(token);
      },
      (user) => {
        setDriveUser(user);
        setDriveAccessToken((prev) =>
          isWorkspaceBridgeToken(prev) ? prev : null
        );
      }
    );
  }, []);

  const handleDriveError = useCallback((err: unknown, fallback: string) => {
    if (err instanceof DriveAuthExpiredError) {
      clearAccessToken();
      setDriveAccessToken(null);
      setErrorMessage(err.message);
      return;
    }
    setErrorMessage(err instanceof Error ? err.message : fallback);
  }, []);

  const syncActiveWorkspaceAfterSnapshotsChange = useCallback(
    (nextSnapshots: DailyAuditSnapshot[], forceReloadLatest = false) => {
      if (nextSnapshots.length === 0) {
        setPdfResult(null);
        setPdfBuffer(null);
        setPdfFileName('');
        setSelectedDate('');
        setRemarks({});
        setConfirmedIds({});
        setStatusFilter('all');
        setHasUnsavedLocalUpload(false);
        markArchiveClearedByAdmin(true);
        return;
      }

      const currentDateKey = selectedDate
        ? normalizeDateKey(selectedDate).dateKey
        : null;
      const matchingExisting = currentDateKey
        ? nextSnapshots.find((s) => s.dateKey === currentDateKey) ?? null
        : null;

      if (!matchingExisting || forceReloadLatest) {
        const targetSnap =
          matchingExisting && forceReloadLatest
            ? matchingExisting
            : nextSnapshots[nextSnapshots.length - 1];
        const syntheticEmployees: PdfEmployee[] = [];
        for (const rec of targetSnap.records) {
          if (rec.status !== 'not_in_pdf' && rec.resolvedId) {
            syntheticEmployees.push({
              employeeId: rec.resolvedId,
              rawName: rec.fullName,
              decodedName: rec.fullName,
              normalizedName: normalizeThaiName(rec.fullName),
              pageNumber: 1,
              punches: [
                {
                  date: targetSnap.rawDate,
                  firstTime: rec.firstTime,
                  lastTime: rec.lastTime,
                  pageNumber: 1,
                },
              ],
            });
          }
        }
        setPdfResult({
          reportTitle: `รายงานข้อมูลดิบ ${targetSnap.thaiDateLabel}`,
          dateRange: targetSnap.thaiDateLabel,
          pageCount: 1,
          employees: syntheticEmployees,
          availableDates: [targetSnap.rawDate],
          crossPageFixedCount: 0,
        });
        setPdfBuffer(null);
        setPdfFileName(targetSnap.pdfFileName);
        setSelectedDate(targetSnap.rawDate);
        setRemarks({});
        setStatusFilter('all');
      }
    },
    [selectedDate]
  );

  const clearAllLocalWorkspaceData = useCallback(() => {
    const cleared = clearAllDailySnapshots();
    clearMasterRosterFromStorage();
    setDailySnapshots(cleared);
    setExcelEmployees([]);
    setExcelBuffer(null);
    setExcelFileName('');
    setPendingDrivePdfUploads([]);
    setPendingSheetChanges([]);
    syncActiveWorkspaceAfterSnapshotsChange(cleared, true);
  }, [syncActiveWorkspaceAfterSnapshotsChange]);

  const openSaveConfirmation = useCallback(
    (params: {
      driveItems: PendingDriveUploadItem[];
      sheetSync?: PendingSheetSyncSpec;
      extraDetails?: string[];
      title: string;
      description: string;
    }) => {
      const { driveItems, sheetSync, extraDetails, title, description } = params;
      if (driveItems.length === 0 && !sheetSync) {
        showToast('ยังไม่มีข้อมูลที่พร้อมบันทึกลง Google Drive / Google Sheets');
        return;
      }

      const needsSignIn = !driveAccessToken;
      const details: string[] = [];
      if (needsSignIn) {
        details.push(
          `เชื่อมต่อบัญชี Google ก่อนบันทึกเข้าโฟลเดอร์ปลายทาง (${driveFolderName || targetDriveFolderId})`
        );
      }
      for (const item of driveItems) {
        const existing = driveFiles.find(
          (f) => f.role === item.role && f.name === item.fileName
        );
        details.push(
          existing
            ? `เก็บไฟล์ลง Drive (เขียนทับไฟล์เดิม): ${item.fileName} (${item.label})`
            : `เก็บไฟล์ลง Drive (สร้างไฟล์ใหม่): ${item.fileName} (${item.label})`
        );
      }

      if (sheetSync) {
        const dualTag = `ครบ 2 รูปแบบ ${rules.morningStartPrimary} & ${rules.morningStartSecondary} น.`;
        details.push(
          activeDriveSheet
            ? `อัปเดตข้อมูลลง Google Sheets: ${activeDriveSheet.name} (${sheetSync.summaryLabel} · ${dualTag})`
            : `สร้าง/อัปเดต Google Sheets: ${DEFAULT_SHEET_TITLE} (${sheetSync.summaryLabel} · ${dualTag})`
        );
      }
      if (extraDetails && extraDetails.length > 0) {
        details.push(...extraDetails);
      }

      const activeFolderLabel = driveFolderName || DRIVE_APP_FOLDER_NAME;

      setConfirmModal({
        title,
        description,
        details,
        confirmLabel: needsSignIn
          ? sheetSync
            ? 'เชื่อมต่อ Google และบันทึกลง Drive + Sheets'
            : 'เชื่อมต่อ Google และบันทึกลง Drive'
          : sheetSync
          ? 'ยืนยันเก็บไฟล์และบันทึกลง Google Sheets'
          : 'ยืนยันบันทึกลง Google Drive',
        variant: 'primary',
        onConfirm: async () => {
          setIsDriveBusy(true);
          setErrorMessage(null);
          try {
            let activeToken = driveAccessToken;
            if (!activeToken) {
              setIsSigningInDrive(true);
              try {
                const signedIn = await googleSignIn();
                setDriveUser(signedIn.user);
                setDriveAccessToken(signedIn.accessToken);
                activeToken = signedIn.accessToken;
              } finally {
                setIsSigningInDrive(false);
              }
            }

            const folderId = await ensureAppFolder(
              activeToken,
              targetDriveFolderId
            );
            const currentList = await listDriveAppFiles(activeToken, folderId);
            setDriveFolderName(currentList.folder.name);
            const latestExisting = currentList.files;

            // 1. Store uploaded raw file(s) in the designated Google Drive folder
            const uploadedPdfNames = new Set<string>();
            for (const item of driveItems) {
              const existing = latestExisting.find(
                (f) => f.role === item.role && f.name === item.fileName
              );
              await uploadFileToDrive({
                accessToken: activeToken,
                folderId,
                fileName: item.fileName,
                mimeType: item.mimeType,
                data: item.data,
                role: item.role,
                existingFileId: existing?.id,
              });
              if (item.role === 'attendance_pdf') {
                uploadedPdfNames.add(item.fileName);
              }
            }

            // 2. Store structured roster & attendance records into Google Sheets (instead of Excel)
            let sheetTitleSaved = '';
            if (sheetSync) {
              const existingSheet =
                latestExisting.find(
                  (f) =>
                    f.role === 'google_sheet' && f.name === DEFAULT_SHEET_TITLE
                ) ?? latestExisting.find((f) => f.role === 'google_sheet');

              const syncRes = await syncAttendanceToGoogleSheet({
                accessToken: activeToken,
                folderId,
                existingSpreadsheetId: existingSheet?.id,
                spreadsheetTitle: existingSheet?.name || DEFAULT_SHEET_TITLE,
                roster: sheetSync.roster,
                snapshots: sheetSync.snapshots,
                plannedLeaves: sheetSync.plannedLeaves ?? plannedLeaves,
                rules,
                includeDailyTabsForDateKeys:
                  sheetSync.includeDailyTabsForDateKeys,
              });
              sheetTitleSaved = syncRes.spreadsheetTitle;
            }

            const refreshed = await listDriveAppFiles(activeToken, folderId);
            setDriveFolderName(refreshed.folder.name);
            setDriveFiles(refreshed.files);
            if (uploadedPdfNames.size > 0) {
              setPendingDrivePdfUploads((prev) =>
                prev.filter((p) => !uploadedPdfNames.has(p.fileName))
              );
            }
            if (sheetTitleSaved) {
              setPendingSheetChanges([]);
            }
            setHasUnsavedLocalUpload(false);
            setConfirmModal(null);

            const folderLabel = refreshed.folder.name || activeFolderLabel;
            if (sheetTitleSaved) {
              recordAuditLogRef.current({
                category: 'sync',
                action: 'ซิงค์ข้อมูลลง Google Sheets',
                targetName: sheetTitleSaved,
                afterValue: sheetSync?.summaryLabel || 'อัปเดตข้อมูลล่าสุด',
              });
            }
            if (sheetTitleSaved && driveItems.length > 0) {
              showToast(
                `เก็บไฟล์ ${driveItems.length} รายการลง Drive "${folderLabel}" และบันทึกข้อมูล 2 รูปแบบลง Google Sheets "${sheetTitleSaved}" สำเร็จแล้ว`
              );
            } else if (sheetTitleSaved) {
              showToast(
                `บันทึกข้อมูล 2 รูปแบบลง Google Sheets "${sheetTitleSaved}" ในโฟลเดอร์ "${folderLabel}" สำเร็จแล้ว`
              );
            } else {
              showToast(
                `เก็บไฟล์ ${driveItems.length} รายการลง Google Drive โฟลเดอร์ "${folderLabel}" สำเร็จแล้ว`
              );
            }
          } catch (err) {
            setConfirmModal(null);
            handleDriveError(
              err,
              'ไม่สามารถบันทึกไฟล์ลง Google Drive / Google Sheets ได้'
            );
          } finally {
            setIsDriveBusy(false);
          }
        },
      });
    },
    [
      activeDriveSheet,
      driveAccessToken,
      driveFiles,
      driveFolderName,
      handleDriveError,
      plannedLeaves,
      rules,
      showToast,
      targetDriveFolderId,
    ]
  );

  const loadLatestFromDrive = useCallback(
    async (
      token: string,
      files: SavedDriveFile[],
      options: { silentIfEmpty?: boolean; silentToast?: boolean; background?: boolean } = {}
    ) => {
      const latestSheet =
        files.find(
          (f) => f.role === 'google_sheet' && f.name === DEFAULT_SHEET_TITLE
        ) ?? files.find((f) => f.role === 'google_sheet');
      const latestArchive = files.find((f) => f.role === 'daily_archive');
      const latestExcel = files.find((f) => f.role === 'master_excel');
      const latestPdf = files.find((f) => f.role === 'attendance_pdf');

      if (!latestSheet && !latestArchive && !latestExcel && !latestPdf) {
        if (!options.silentIfEmpty && !options.silentToast) {
          showToast('ยังไม่พบข้อมูลหรือไฟล์ที่บันทึกไว้ในโฟลเดอร์นี้');
        }
        return;
      }

      if (!options.background) {
        setIsDriveBusy(true);
      }
      setErrorMessage(null);
      try {
        const restoredParts: string[] = [];
        let activeRoster = excelEmployees;
        let loadedRosterFromSheet = false;

        // 1. Prefer Google Sheets database first for roster & daily records
        if (latestSheet) {
          const sheetData = await loadAttendanceFromGoogleSheet(
            token,
            latestSheet.id
          );
          if (sheetData.roster.length > 0) {
            activeRoster = sheetData.roster;
            loadedRosterFromSheet = true;
            setExcelEmployees(sheetData.roster);
            setExcelFileName(`${sheetData.title} (Google Sheets)`);
            setConfirmedIds({});
            saveMasterRosterToStorage(
              `${sheetData.title} (Google Sheets)`,
              sheetData.roster
            );
            if (!firestoreHasDataRef.current.roster) {
              firestoreHasDataRef.current.roster = true;
              void saveRosterToFirestore(
                `${sheetData.title} (Google Sheets)`,
                sheetData.roster
              ).catch(() => {});
            }
            restoredParts.push(
              `รายชื่อจาก Google Sheets (${sheetData.roster.length} คน)`
            );
          }
          if (sheetData.snapshots.length > 0) {
            markArchiveClearedByAdmin(false);
            const sortedRemote = [...sheetData.snapshots].sort((a, b) =>
              a.dateKey.localeCompare(b.dateKey)
            );
            saveDailyArchive(sortedRemote);
            setDailySnapshots(sortedRemote);
            if (!firestoreHasDataRef.current.snapshots) {
              firestoreHasDataRef.current.snapshots = true;
              void saveDailySnapshotsBatchToFirestore(sortedRemote).catch(() => {});
            }
            if (!latestPdf) {
              syncActiveWorkspaceAfterSnapshotsChange(sortedRemote, true);
            }
            restoredParts.push(
              `บันทึกเวลาจาก Sheets (${sortedRemote.length} วัน)`
            );
          }
          if (sheetData.plannedLeaves !== undefined) {
            savePlannedLeaves(sheetData.plannedLeaves);
            setPlannedLeaves(sheetData.plannedLeaves);
            if (
              !firestoreHasDataRef.current.plannedLeaves &&
              sheetData.plannedLeaves.length > 0
            ) {
              firestoreHasDataRef.current.plannedLeaves = true;
              void savePlannedLeavesBatchToFirestore(
                sheetData.plannedLeaves
              ).catch(() => {});
            }
            if (sheetData.plannedLeaves.length > 0) {
              restoredParts.push(
                `แผนลาล่วงหน้า (${sheetData.plannedLeaves.length} รายการ)`
              );
            }
          }
        }

        // 2. Merge legacy JSON archive if present
        if (latestArchive) {
          const remoteSnapshots = await downloadDriveArchive(
            token,
            latestArchive.id
          );
          if (remoteSnapshots.length > 0) {
            setDailySnapshots((prev) =>
              mergeDailySnapshots(prev, remoteSnapshots)
            );
          }
        }

        // 3. Fallback to raw Excel/CSV file if no roster was found in Google Sheets
        if (latestExcel && !loadedRosterFromSheet) {
          const buf = await downloadDriveFileBuffer(token, latestExcel.id);
          const parsedExcel = parseExcelBuffer(buf, latestExcel.name);
          activeRoster = parsedExcel;
          setExcelEmployees(parsedExcel);
          setExcelBuffer(buf);
          setExcelMimeType(
            inferExcelMimeType(latestExcel.name, latestExcel.mimeType)
          );
          setExcelFileName(latestExcel.name);
          setConfirmedIds({});
          saveMasterRosterToStorage(latestExcel.name, parsedExcel);
          restoredParts.push(`รายชื่อ ${latestExcel.name}`);
        } else if (latestExcel) {
          // Keep buffer reference in case user re-syncs
          try {
            const buf = await downloadDriveFileBuffer(token, latestExcel.id);
            setExcelBuffer(buf);
            setExcelMimeType(
              inferExcelMimeType(latestExcel.name, latestExcel.mimeType)
            );
          } catch {
            // Non-critical if sheet roster is already loaded
          }
        }

        // 4. Load latest uploaded PDF from Drive if available
        if (latestPdf) {
          const buf = await downloadDriveFileBuffer(token, latestPdf.id);
          const parsedPdf = await parseAttendancePdf(buf);
          const firstDate = parsedPdf.availableDates[0] ?? '';
          setPdfResult(parsedPdf);
          setPdfBuffer(buf);
          setPdfExtractionMode('decoder');
          setPdfFileName(latestPdf.name);
          setSelectedDate(firstDate);
          setRemarks({});

          if (activeRoster.length > 0 && parsedPdf.availableDates.length > 0) {
            setDailySnapshots((prev) => {
              let next = prev;
              for (const d of parsedPdf.availableDates) {
                const { dateKey } = normalizeDateKey(d);
                const existing = next.find((s) => s.dateKey === dateKey);
                const preservedRemarks = extractRemarksForRoster(
                  existing,
                  activeRoster
                );
                const matched = matchAttendanceData(
                  activeRoster,
                  parsedPdf,
                  d,
                  rules,
                  {},
                  preservedRemarks
                );
                const autoFilled = applyPlannedLeavesToMatchedRecords({
                  records: matched.records,
                  plannedLeaves,
                  dateKey,
                  holidays,
                });
                const snap = buildDailySnapshot(
                  d,
                  latestPdf.name,
                  parsedPdf.employees.length,
                  autoFilled.records
                );
                next = upsertDailySnapshot(next, snap);
              }
              return next;
            });
          }

          restoredParts.push(`ไฟล์เวลา ${latestPdf.name}`);
        }

        if (restoredParts.length > 0) {
          setHasUnsavedLocalUpload(false);
          if (!options.silentToast) {
            showToast(
              `โหลดข้อมูลจาก Google Sheets / Drive สำเร็จ (${restoredParts.join(', ')})`
            );
          }
        }
      } catch (err) {
        if (!options.background) {
          handleDriveError(err, 'ไม่สามารถโหลดข้อมูลจาก Google Sheets / Drive ได้');
        }
      } finally {
        if (!options.background) {
          setIsDriveBusy(false);
        }
      }
    },
    [
      excelEmployees,
      handleDriveError,
      holidays,
      plannedLeaves,
      rules,
      showToast,
      syncActiveWorkspaceAfterSnapshotsChange,
    ]
  );

  const handleGoogleSignIn = useCallback(async () => {
    setIsSigningInDrive(true);
    setErrorMessage(null);
    try {
      const { user, accessToken } = await googleSignIn();
      setDriveUser(user);
      setDriveAccessToken(accessToken);

      const { folder, files } = await listDriveAppFiles(
        accessToken,
        targetDriveFolderId
      );
      setDriveFolderName(folder.name);
      setDriveFiles(files);

      if (files.length > 0) {
        await loadLatestFromDrive(accessToken, files, { silentIfEmpty: true });
      } else if (
        !hasUnsavedLocalUpload &&
        (dailySnapshots.length > 0 ||
          pdfResult !== null ||
          excelEmployees.length > 0)
      ) {
        // Drive folder is empty and there is no freshly uploaded unsaved file -> clear all stale local cache so UI matches Drive
        clearAllLocalWorkspaceData();
        showToast(
          `เชื่อมต่อโฟลเดอร์ "${folder.name}" (0 ไฟล์) — ล้างข้อมูลแคชค้างในเบราว์เซอร์ให้ตรงกับ Drive แล้ว`
        );
      } else {
        showToast(
          `เชื่อมต่อโฟลเดอร์ "${folder.name}" บน Google Drive สำเร็จ พร้อมบันทึกไฟล์แล้ว`
        );
      }
    } catch (err) {
      handleDriveError(
        err,
        'ไม่สามารถเข้าสู่ระบบ Google Drive ได้ กรุณาลองใหม่อีกครั้ง'
      );
    } finally {
      setIsSigningInDrive(false);
    }
  }, [
    clearAllLocalWorkspaceData,
    dailySnapshots.length,
    excelEmployees.length,
    handleDriveError,
    hasUnsavedLocalUpload,
    loadLatestFromDrive,
    pdfResult,
    showToast,
    targetDriveFolderId,
  ]);

  // Keep latest state/callbacks in refs for real-time bridge sync
  const loadLatestFromDriveRef = useRef(loadLatestFromDrive);
  loadLatestFromDriveRef.current = loadLatestFromDrive;
  const handleDriveErrorRef = useRef(handleDriveError);
  handleDriveErrorRef.current = handleDriveError;
  const isDriveBusyRef = useRef(isDriveBusy);
  isDriveBusyRef.current = isDriveBusy;
  const hasPendingEditsRef = useRef(false);
  hasPendingEditsRef.current =
    pendingSheetChanges.length > 0 || hasUnsavedLocalUpload;
  const lastLiveSyncAtRef = useRef(0);

  const syncFromBridgeNow = useCallback(
    async (options: { background?: boolean; silentToast?: boolean } = {}): Promise<boolean> => {
      if (isDriveBusyRef.current) return false;
      if (options.background && hasPendingEditsRef.current) return false;
      lastLiveSyncAtRef.current = Date.now();
      if (!options.background) {
        setIsDriveBusy(true);
      }
      try {
        const { folder, files } = await listDriveAppFiles(
          WORKSPACE_BRIDGE_TOKEN,
          targetDriveFolderId
        );
        setDriveFolderName(folder.name);
        setDriveFiles(files);
        if (files.length > 0) {
          await loadLatestFromDriveRef.current(WORKSPACE_BRIDGE_TOKEN, files, {
            silentIfEmpty: true,
            silentToast: options.silentToast,
            background: options.background,
          });
        }
        return true;
      } catch (err) {
        if (!options.background) {
          handleDriveErrorRef.current(
            err,
            'ไม่สามารถเชื่อมต่อ Google Drive / Sheets ผ่านโหมดไม่ต้อง Login ได้'
          );
        }
        return false;
      } finally {
        if (!options.background) {
          setIsDriveBusy(false);
        }
      }
    },
    [targetDriveFolderId]
  );

  const selectedDateRef = useRef(selectedDate);
  selectedDateRef.current = selectedDate;
  const syncActiveWorkspaceRef = useRef(syncActiveWorkspaceAfterSnapshotsChange);
  syncActiveWorkspaceRef.current = syncActiveWorkspaceAfterSnapshotsChange;

  // Real-time Firebase Firestore subscriptions (instant live sync across all devices without requiring login)
  useEffect(() => {
    void testFirestoreConnection();

    const unsubRoster = subscribeToWorkspaceRoster((payload) => {
      if (!payload || payload.employees.length === 0) return;
      firestoreHasDataRef.current.roster = true;
      setExcelEmployees(payload.employees);
      setExcelFileName(payload.fileName);
      saveMasterRosterToStorage(payload.fileName, payload.employees);
      setIsLoading(false);
    });

    const unsubSnapshots = subscribeToDailySnapshots((remoteSnapshots) => {
      if (remoteSnapshots.length === 0) return;
      firestoreHasDataRef.current.snapshots = true;
      markArchiveClearedByAdmin(false);
      saveDailyArchive(remoteSnapshots);
      setDailySnapshots(remoteSnapshots);
      const hasSelected = Boolean(selectedDateRef.current);
      if (!hasSelected) {
        syncActiveWorkspaceRef.current(remoteSnapshots, true);
      } else {
        const curKey = normalizeDateKey(selectedDateRef.current).dateKey;
        const stillExists = remoteSnapshots.some((s) => s.dateKey === curKey);
        if (!stillExists) {
          syncActiveWorkspaceRef.current(remoteSnapshots, true);
        }
      }
      setIsLoading(false);
    });

    const unsubPlanned = subscribeToPlannedLeaves((entries) => {
      if (entries.length === 0 && !firestoreHasDataRef.current.plannedLeaves) {
        return;
      }
      firestoreHasDataRef.current.plannedLeaves = entries.length > 0;
      savePlannedLeaves(entries);
      setPlannedLeaves(entries);
    });

    const unsubSettings = subscribeToWorkspaceSettings((payload) => {
      if (!payload) return;
      setRules(normalizeAttendanceRules(payload.rules));
      setHolidays(payload.holidays);
      setLateAlertConfig(payload.lateAlertConfig);
    });

    const unsubAuditLogs = subscribeToAuditLogs((remoteLogs) => {
      if (remoteLogs.length === 0) return;
      saveLocalAuditLogs(remoteLogs);
      setAuditLogs(remoteLogs);
    });

    const timersMap = remarkFirestoreTimersRef.current;
    return () => {
      unsubRoster();
      unsubSnapshots();
      unsubPlanned();
      unsubSettings();
      unsubAuditLogs();
      Object.values(timersMap).forEach((t) => window.clearTimeout(t));
    };
  }, []);

  // Auto-connect direct no-login Google Drive / Sheets bridge if configured on server
  useEffect(() => {
    let cancelled = false;
    let retryTimer: number | null = null;
    void (async () => {
      const status = await checkWorkspaceBridgeStatus();
      if (cancelled) return;
      if (!status.enabled) {
        setBridgeUnavailableReason(
          status.reason && status.reason !== 'ok' ? status.reason : 'missing_env'
        );
        return;
      }

      setBridgeUnavailableReason(null);
      setWorkspaceBridgeEnabled(true);
      setDriveAccessToken((prev) => prev || WORKSPACE_BRIDGE_TOKEN);
      // Only bootstrap from Google Sheets if Firestore does not yet have live data
      const ok = await syncFromBridgeNow({ background: false, silentToast: true });
      if (!ok && !cancelled) {
        retryTimer = window.setTimeout(() => {
          if (!cancelled) {
            void syncFromBridgeNow({ background: false, silentToast: true });
          }
        }, 2500);
      }
    })();

    return () => {
      cancelled = true;
      if (retryTimer !== null) {
        window.clearTimeout(retryTimer);
      }
    };
  }, [syncFromBridgeNow]);

  // Fallback background refresh from Google Sheets only when Firestore is not yet populated
  useEffect(() => {
    if (!workspaceBridgeEnabled) return;

    const intervalId = window.setInterval(() => {
      if (
        document.visibilityState === 'visible' &&
        !firestoreHasDataRef.current.snapshots
      ) {
        void syncFromBridgeNow({ background: true, silentToast: true });
      }
    }, 30_000);

    const handleVisibilityOrFocus = () => {
      if (
        document.visibilityState !== 'visible' ||
        firestoreHasDataRef.current.snapshots
      ) {
        return;
      }
      if (Date.now() - lastLiveSyncAtRef.current < 10_000) return;
      void syncFromBridgeNow({ background: true, silentToast: true });
    };

    document.addEventListener('visibilitychange', handleVisibilityOrFocus);
    window.addEventListener('focus', handleVisibilityOrFocus);

    return () => {
      window.clearInterval(intervalId);
      document.removeEventListener('visibilitychange', handleVisibilityOrFocus);
      window.removeEventListener('focus', handleVisibilityOrFocus);
    };
  }, [syncFromBridgeNow, workspaceBridgeEnabled]);

  const handleRefreshDriveFiles = useCallback(
    async (folderOverride?: string) => {
      if (!driveAccessToken) return;
      const folderId = folderOverride || targetDriveFolderId;
      setIsDriveBusy(true);
      setErrorMessage(null);
      try {
        const { folder, files } = await listDriveAppFiles(
          driveAccessToken,
          folderId
        );
        setDriveFolderName(folder.name);
        setDriveFiles(files);

        if (
          files.length === 0 &&
          !hasUnsavedLocalUpload &&
          (dailySnapshots.length > 0 ||
            pdfResult !== null ||
            excelEmployees.length > 0)
        ) {
          clearAllLocalWorkspaceData();
          showToast(
            `โฟลเดอร์ "${folder.name}" ไม่มีไฟล์ข้อมูล (0 ไฟล์) — ล้างข้อมูลแคชในหน้าจอให้ตรงกับ Drive แล้ว`
          );
        } else {
          showToast(
            `อัปเดตรายการไฟล์ในโฟลเดอร์ "${folder.name}" แล้ว (${files.length} ไฟล์)`
          );
        }
      } catch (err) {
        handleDriveError(err, 'ไม่สามารถดึงรายการไฟล์จาก Google Drive ได้');
      } finally {
        setIsDriveBusy(false);
      }
    },
    [
      clearAllLocalWorkspaceData,
      dailySnapshots.length,
      driveAccessToken,
      excelEmployees.length,
      handleDriveError,
      hasUnsavedLocalUpload,
      pdfResult,
      showToast,
      targetDriveFolderId,
    ]
  );

  const handleChangeDriveFolderId = useCallback(
    (nextFolderId: string) => {
      setTargetDriveFolderId(nextFolderId);
      setDriveFolderName(null);
      try {
        window.localStorage.setItem(
          'hr_attendance_drive_folder_id_v1',
          nextFolderId
        );
      } catch {
        // Ignore storage errors
      }
      if (driveAccessToken) {
        void handleRefreshDriveFiles(nextFolderId);
      } else {
        showToast('อัปเดตโฟลเดอร์ Google Drive ปลายทางแล้ว');
      }
    },
    [driveAccessToken, handleRefreshDriveFiles, showToast]
  );

  const handleSignOutDrive = useCallback(async () => {
    try {
      await logout();
    } finally {
      setDriveUser(null);
      if (workspaceBridgeEnabled) {
        setDriveAccessToken(WORKSPACE_BRIDGE_TOKEN);
        showToast('ออกจากบัญชี Google แล้ว (ยังคงเชื่อมต่อผ่านโหมดเชื่อมตรงไม่ต้อง Login)');
      } else {
        setDriveAccessToken(null);
        setDriveFolderName(null);
        setDriveFiles([]);
        showToast('ออกจากระบบ Google Drive เรียบร้อยแล้ว');
      }
    }
  }, [showToast, workspaceBridgeEnabled]);

  const handleSaveWorkspaceToDrive = useCallback(() => {
    const driveItems: PendingDriveUploadItem[] = [];
    if (excelBuffer && excelFileName && !excelFileName.includes('(Google Sheets)')) {
      driveItems.push({
        fileName: excelFileName,
        mimeType: inferExcelMimeType(excelFileName, excelMimeType),
        data: excelBuffer,
        role: 'master_excel',
        label: 'ไฟล์ต้นฉบับรายชื่อ',
      });
    }

    const addedPdfNames = new Set<string>();
    for (const item of pendingDrivePdfUploads) {
      if (addedPdfNames.has(item.fileName)) continue;
      addedPdfNames.add(item.fileName);
      driveItems.push({
        fileName: item.fileName,
        mimeType: 'application/pdf',
        data: item.data,
        role: 'attendance_pdf',
        label: 'ไฟล์ต้นฉบับ PDF',
      });
    }
    if (pdfBuffer && pdfFileName && !addedPdfNames.has(pdfFileName)) {
      driveItems.push({
        fileName: pdfFileName,
        mimeType: 'application/pdf',
        data: pdfBuffer,
        role: 'attendance_pdf',
        label: 'ไฟล์ต้นฉบับ PDF',
      });
    }

    const folderDisplay = driveFolderName || targetDriveFolderId;
    const sheetSummaryParts: string[] = [];
    if (excelEmployees.length > 0) {
      sheetSummaryParts.push(`รายชื่อ ${excelEmployees.length} คน`);
    }
    if (dailySnapshots.length > 0) {
      sheetSummaryParts.push(`ผลตรวจเวลา ${dailySnapshots.length} วัน`);
    }

    openSaveConfirmation({
      driveItems,
      sheetSync:
        excelEmployees.length > 0 || dailySnapshots.length > 0
          ? {
              roster: excelEmployees,
              snapshots: dailySnapshots,
              summaryLabel: sheetSummaryParts.join(' · ') || 'ข้อมูลปฏิบัติงาน',
            }
          : undefined,
      title: 'ยืนยันการเก็บไฟล์ลง Drive และบันทึกลง Google Sheets',
      description: `ระบบจะเก็บไฟล์ต้นฉบับลงในโฟลเดอร์ "${folderDisplay}" บน Google Drive และบันทึกข้อมูลตารางทั้งหมดลง Google Sheets แทนไฟล์ Excel`,
    });
  }, [
    dailySnapshots,
    driveFolderName,
    excelBuffer,
    excelEmployees,
    excelFileName,
    excelMimeType,
    openSaveConfirmation,
    pdfBuffer,
    pdfFileName,
    pendingDrivePdfUploads,
    targetDriveFolderId,
  ]);

  const handleLoadSpecificDriveFile = useCallback(
    async (file: SavedDriveFile) => {
      if (!driveAccessToken) {
        setErrorMessage('กรุณาเชื่อมต่อ Google Drive ก่อนโหลดไฟล์');
        return;
      }
      setIsDriveBusy(true);
      setErrorMessage(null);
      try {
        if (file.role === 'google_sheet') {
          const sheetData = await loadAttendanceFromGoogleSheet(
            driveAccessToken,
            file.id
          );
          const loadedParts: string[] = [];
          if (sheetData.roster.length > 0) {
            setExcelEmployees(sheetData.roster);
            setExcelFileName(`${sheetData.title} (Google Sheets)`);
            setConfirmedIds({});
            saveMasterRosterToStorage(
              `${sheetData.title} (Google Sheets)`,
              sheetData.roster
            );
            firestoreHasDataRef.current.roster = true;
            void saveRosterToFirestore(
              `${sheetData.title} (Google Sheets)`,
              sheetData.roster
            ).catch(() => {});
            loadedParts.push(`รายชื่อ ${sheetData.roster.length} คน`);
          }
          if (sheetData.snapshots.length > 0) {
            setDailySnapshots((prev) =>
              mergeDailySnapshots(prev, sheetData.snapshots)
            );
            setRemarks({});
            firestoreHasDataRef.current.snapshots = true;
            void saveDailySnapshotsBatchToFirestore(sheetData.snapshots).catch(
              () => {}
            );
            loadedParts.push(`ข้อมูลรายวัน ${sheetData.snapshots.length} วัน`);
          }
          if (sheetData.plannedLeaves && sheetData.plannedLeaves.length > 0) {
            setPlannedLeaves(sheetData.plannedLeaves);
            savePlannedLeaves(sheetData.plannedLeaves);
            firestoreHasDataRef.current.plannedLeaves = true;
            void savePlannedLeavesBatchToFirestore(
              sheetData.plannedLeaves
            ).catch(() => {});
            loadedParts.push(
              `แผนการลาล่วงหน้า ${sheetData.plannedLeaves.length} รายการ`
            );
          }
          showToast(
            loadedParts.length > 0
              ? `โหลดข้อมูลจาก Google Sheets "${sheetData.title}" สำเร็จ (${loadedParts.join(', ')})`
              : `ไม่พบแถวข้อมูลใน Google Sheets "${sheetData.title}"`
          );
        } else if (file.role === 'daily_archive') {
          const remoteSnapshots = await downloadDriveArchive(
            driveAccessToken,
            file.id
          );
          setDailySnapshots((prev) =>
            mergeDailySnapshots(prev, remoteSnapshots)
          );
          setRemarks({});
          showToast(
            `โหลดคลังประวัติจาก Drive สำเร็จ (${remoteSnapshots.length} วันทำการ)`
          );
        } else if (file.role === 'master_excel') {
          const buf = await downloadDriveFileBuffer(driveAccessToken, file.id);
          const parsed = parseExcelBuffer(buf, file.name);
          setExcelEmployees(parsed);
          setExcelBuffer(buf);
          setExcelMimeType(inferExcelMimeType(file.name, file.mimeType));
          setExcelFileName(file.name);
          setConfirmedIds({});
          saveMasterRosterToStorage(file.name, parsed);
          showToast(
            `โหลดรายชื่อ "${file.name}" จาก Drive สำเร็จ (${parsed.length} รายการ)`
          );
        } else if (file.role === 'attendance_pdf') {
          const buf = await downloadDriveFileBuffer(driveAccessToken, file.id);
          const parsed = await parseAttendancePdf(buf);
          const firstDate = parsed.availableDates[0] ?? '';
          setPdfResult(parsed);
          setPdfBuffer(buf);
          setPdfExtractionMode('decoder');
          setPdfFileName(file.name);
          setSelectedDate(firstDate);
          setRemarks({});

          if (excelEmployees.length > 0 && parsed.availableDates.length > 0) {
            setDailySnapshots((prev) => {
              let next = prev;
              for (const d of parsed.availableDates) {
                const { dateKey } = normalizeDateKey(d);
                const existing = next.find((s) => s.dateKey === dateKey);
                const preservedRemarks = extractRemarksForRoster(
                  existing,
                  excelEmployees
                );
                const matched = matchAttendanceData(
                  excelEmployees,
                  parsed,
                  d,
                  rules,
                  confirmedIds,
                  preservedRemarks
                );
                const appliedPlanned = applyPlannedLeavesToMatchedRecords({
                  records: matched.records,
                  plannedLeaves,
                  dateKey,
                  holidays,
                });
                const snap = buildDailySnapshot(
                  d,
                  file.name,
                  parsed.employees.length,
                  appliedPlanned.records
                );
                next = upsertDailySnapshot(next, snap);
              }
              return next;
            });
          }

          showToast(
            `โหลดไฟล์ PDF "${file.name}" จาก Drive สำเร็จ (${parsed.employees.length} รายชื่อ)`
          );
        }
      } catch (err) {
        handleDriveError(
          err,
          `ไม่สามารถโหลดไฟล์ "${file.name}" จาก Google Drive / Sheets ได้`
        );
      } finally {
        setIsDriveBusy(false);
      }
    },
    [
      confirmedIds,
      driveAccessToken,
      excelEmployees,
      handleDriveError,
      plannedLeaves,
      holidays,
      rules,
      showToast,
    ]
  );

  const handleRequestDeleteDriveFile = useCallback(
    (file: SavedDriveFile) => {
      if (!driveAccessToken) return;
      const openModal = () => {
        const syncImpactNote =
          file.role === 'google_sheet' || file.role === 'daily_archive'
            ? 'หน้าระบบจะล้างคลังข้อมูลรายวันที่ซิงก์ไว้ให้ตรงกันทันที'
            : file.role === 'attendance_pdf'
            ? 'หน้าระบบจะลบข้อมูลวันที่มาจากไฟล์ PDF นี้ออกจากแดชบอร์ดทันที'
            : 'หากเป็นไฟล์ทะเบียนรายชื่อที่ใช้อยู่ หน้าระบบจะปรับสถานะให้ตรงกันทันที';

        setConfirmModal({
          title: 'ยืนยันการลบไฟล์ออกจาก Google Drive',
          description:
            'การลบไฟล์นี้จะลบไฟล์ออกจาก Google Drive ของคุณทันที และปรับข้อมูลในหน้าระบบให้ตรงกันอัตโนมัติ',
          details: [`ลบไฟล์ถาวร: ${file.name}`, syncImpactNote],
          confirmLabel: 'ยืนยันลบไฟล์',
          variant: 'danger',
          onConfirm: async () => {
            setIsDriveBusy(true);
            setErrorMessage(null);
            try {
              await deleteDriveFile(driveAccessToken, file.id);
              setDriveFiles((prev) => prev.filter((f) => f.id !== file.id));

              // Immediately sync local system views to reflect the deleted file
              if (file.role === 'google_sheet' || file.role === 'daily_archive') {
                const cleared = clearAllDailySnapshots();
                setDailySnapshots(cleared);
                syncActiveWorkspaceAfterSnapshotsChange(cleared, true);
              } else if (file.role === 'attendance_pdf') {
                const remaining = dailySnapshots.filter(
                  (d) => d.pdfFileName !== file.name
                );
                saveDailyArchive(remaining);
                setDailySnapshots(remaining);
                if (pdfFileName === file.name || remaining.length === 0) {
                  syncActiveWorkspaceAfterSnapshotsChange(remaining, true);
                }
              } else if (file.role === 'master_excel' && excelFileName === file.name) {
                setExcelEmployees([]);
                setExcelBuffer(null);
                setExcelFileName('');
                clearMasterRosterFromStorage();
              }

              setConfirmModal(null);
              showToast(`ลบไฟล์ "${file.name}" และอัปเดตหน้าระบบเรียบร้อยแล้ว`);
            } catch (err) {
              setConfirmModal(null);
              handleDriveError(err, 'ไม่สามารถลบไฟล์ออกจาก Google Drive ได้');
            } finally {
              setIsDriveBusy(false);
            }
          },
        });
      };

      if (isAdminLocked) {
        requestAdminUnlock(openModal);
        return;
      }
      openModal();
    },
    [
      dailySnapshots,
      driveAccessToken,
      excelFileName,
      handleDriveError,
      isAdminLocked,
      pdfFileName,
      requestAdminUnlock,
      showToast,
      syncActiveWorkspaceAfterSnapshotsChange,
    ]
  );

  const handleRequestDeleteAllDriveFiles = useCallback(() => {
    if (!driveAccessToken || driveFiles.length === 0) return;

    const openModal = () => {
      const previewNames = driveFiles
        .slice(0, 5)
        .map((f) => `• ${f.name}`);
      if (driveFiles.length > 5) {
        previewNames.push(`• และอีก ${driveFiles.length - 5} ไฟล์`);
      }
      previewNames.push(
        'หน้าระบบจะล้างข้อมูลรายวันและรีเซ็ตหน้าจอทั้งหมดให้ตรงกับ Drive ทันที'
      );

      setConfirmModal({
        title: `ยืนยันลบไฟล์ที่บันทึกไว้ทั้งหมด (${driveFiles.length} ไฟล์)`,
        description:
          'สิทธิ์แอดมิน: ระบบจะลบไฟล์และ Google Sheets ที่บันทึกไว้ทั้งหมดในโฟลเดอร์ Google Drive นี้ออกถาวร พร้อมรีเซ็ตหน้าจอระบบให้เป็นค่าว่างทันที',
        details: previewNames,
        confirmLabel: `ยืนยันลบทั้งหมด (${driveFiles.length} ไฟล์)`,
        variant: 'danger',
        onConfirm: async () => {
          setIsDriveBusy(true);
          setErrorMessage(null);
          const failedIds = new Set<string>();
          let deletedCount = 0;
          let deletedMasterExcel = false;

          try {
            for (const f of driveFiles) {
              try {
                await deleteDriveFile(driveAccessToken, f.id);
                deletedCount++;
                if (f.role === 'master_excel') deletedMasterExcel = true;
              } catch {
                failedIds.add(f.id);
              }
            }

            setDriveFiles((prev) => prev.filter((f) => failedIds.has(f.id)));

            // Immediately sync & reset all local UI state (snapshots, PDF, and cached roster)
            if (failedIds.size === 0 || deletedMasterExcel) {
              clearAllLocalWorkspaceData();
            } else {
              const cleared = clearAllDailySnapshots();
              setDailySnapshots(cleared);
              syncActiveWorkspaceAfterSnapshotsChange(cleared, true);
            }

            setConfirmModal(null);
            if (failedIds.size > 0) {
              showToast(
                `ลบไฟล์สำเร็จ ${deletedCount} ไฟล์ (ลบไม่สำเร็จ ${failedIds.size} ไฟล์)`
              );
            } else {
              showToast(
                `ลบไฟล์ที่บันทึกไว้ทั้งหมด ${deletedCount} ไฟล์ และปรับหน้าระบบเรียบร้อยแล้ว`
              );
            }
          } catch (err) {
            setConfirmModal(null);
            handleDriveError(err, 'เกิดข้อผิดพลาดระหว่างลบไฟล์ทั้งหมดใน Drive');
          } finally {
            setIsDriveBusy(false);
          }
        },
      });
    };

    if (isAdminLocked) {
      requestAdminUnlock(openModal);
      return;
    }
    openModal();
  }, [
    clearAllLocalWorkspaceData,
    driveAccessToken,
    driveFiles,
    handleDriveError,
    isAdminLocked,
    requestAdminUnlock,
    showToast,
    syncActiveWorkspaceAfterSnapshotsChange,
  ]);

  const handleUploadExcel = useCallback(
    async (file: File) => {
      setIsLoading(true);
      setErrorMessage(null);
      try {
        const buf = await file.arrayBuffer();
        const mimeType = inferExcelMimeType(file.name, file.type);
        const parsed = parseExcelBuffer(buf, file.name);
        setExcelEmployees(parsed);
        setExcelBuffer(buf);
        setExcelMimeType(mimeType);
        setExcelFileName(file.name);
        setHasUnsavedLocalUpload(true);
        setConfirmedIds({});
        saveMasterRosterToStorage(file.name, parsed);
        firestoreHasDataRef.current.roster = true;
        void saveRosterToFirestore(file.name, parsed).catch(() => {});
        recordAuditLogRef.current({
          category: 'upload',
          action: 'นำเข้าไฟล์รายชื่อบุคลากร (Excel/CSV)',
          targetName: file.name,
          afterValue: `${parsed.length} รายชื่อ`,
        });
        showToast(`อัปเดตทะเบียนรายชื่อหลักสำเร็จ (${parsed.length} รายการ)`);

        if (autoPromptAfterUpload) {
          openSaveConfirmation({
            driveItems: [
              {
                fileName: file.name,
                mimeType,
                data: buf,
                role: 'master_excel',
                label: 'ไฟล์ต้นฉบับรายชื่อ',
              },
            ],
            sheetSync: {
              roster: parsed,
              snapshots: dailySnapshots,
              summaryLabel: `อัปเดตแท็บรายชื่อบุคลากร ${parsed.length} คน`,
            },
            title: 'เก็บไฟล์ลง Drive และบันทึกรายชื่อลง Google Sheets หรือไม่?',
            description: `ระบบจะเก็บไฟล์ "${file.name}" ลงในโฟลเดอร์ "${driveFolderName || targetDriveFolderId}" และบันทึกข้อมูลรายชื่อลง Google Sheets แทนไฟล์ Excel`,
          });
        }
      } catch (err) {
        setErrorMessage(
          err instanceof Error
            ? err.message
            : 'ไม่สามารถอ่านไฟล์ Excel/CSV ได้ กรุณาตรวจสอบรูปแบบไฟล์'
        );
      } finally {
        setIsLoading(false);
      }
    },
    [
      autoPromptAfterUpload,
      dailySnapshots,
      driveFolderName,
      openSaveConfirmation,
      showToast,
      targetDriveFolderId,
    ]
  );

  const handleUploadPdf = useCallback(
    async (file: File) => {
      setIsLoading(true);
      setErrorMessage(null);
      try {
        const buf = await file.arrayBuffer();
        const parsed = await parseAttendancePdf(buf);
        const firstDate = parsed.availableDates[0] ?? '';
        setPdfResult(parsed);
        setPdfBuffer(buf);
        setPdfExtractionMode('decoder');
        setPdfFileName(file.name);
        setHasUnsavedLocalUpload(true);
        setPendingDrivePdfUploads((prev) => [
          ...prev.filter((p) => p.fileName !== file.name),
          { fileName: file.name, data: buf },
        ]);
        setSelectedDate(firstDate);
        setRemarks({});

        // Auto-save all dates present in the uploaded PDF into the daily archive
        let updatedArchive = dailySnapshots;
        const uploadedDateKeys: string[] = [];
        const uploadedSnaps: DailyAuditSnapshot[] = [];
        let totalAutoFilled = 0;
        if (excelEmployees.length > 0 && parsed.availableDates.length > 0) {
          markArchiveClearedByAdmin(false);
          for (const d of parsed.availableDates) {
            const { dateKey } = normalizeDateKey(d);
            const existing = updatedArchive.find((s) => s.dateKey === dateKey);
            const preservedRemarks = extractRemarksForRoster(
              existing,
              excelEmployees
            );
            const matched = matchAttendanceData(
              excelEmployees,
              parsed,
              d,
              rules,
              confirmedIds,
              preservedRemarks
            );
            const autoFilled = applyPlannedLeavesToMatchedRecords({
              records: matched.records,
              plannedLeaves,
              dateKey,
              holidays,
            });
            totalAutoFilled += autoFilled.autoFilledCount;
            const snap = buildDailySnapshot(
              d,
              file.name,
              parsed.employees.length,
              autoFilled.records
            );
            uploadedDateKeys.push(snap.dateKey);
            uploadedSnaps.push(snap);
            updatedArchive = upsertDailySnapshot(updatedArchive, snap);
          }
          setDailySnapshots(updatedArchive);
          if (uploadedSnaps.length > 0) {
            firestoreHasDataRef.current.snapshots = true;
            void saveDailySnapshotsBatchToFirestore(uploadedSnaps).catch(() => {});
          }
        }

        recordAuditLogRef.current({
          category: 'upload',
          action: 'นำเข้าไฟล์รายงานเวลา (PDF)',
          targetName: file.name,
          dateLabel: parsed.availableDates[0] ?? '',
          afterValue: `${parsed.employees.length} รายชื่อ · ${parsed.availableDates.length} วันทำการ`,
        });

        showToast(
          totalAutoFilled > 0
            ? `อ่านไฟล์ PDF สำเร็จ (${parsed.employees.length} รายชื่อ, ${parsed.availableDates.length} วันทำการ) · เติมเหตุผลจากทะเบียนลาล่วงหน้าอัตโนมัติ ${totalAutoFilled} รายการ`
            : `อ่านไฟล์ PDF สำเร็จ (${parsed.employees.length} รายชื่อ, ${parsed.availableDates.length} วันทำการ)`
        );

        if (autoPromptAfterUpload) {
          openSaveConfirmation({
            driveItems: [
              {
                fileName: file.name,
                mimeType: 'application/pdf',
                data: buf,
                role: 'attendance_pdf',
                label: 'ไฟล์ต้นฉบับ PDF',
              },
            ],
            sheetSync:
              excelEmployees.length > 0 || updatedArchive.length > 0
                ? {
                    roster: excelEmployees,
                    snapshots: updatedArchive,
                    plannedLeaves,
                    includeDailyTabsForDateKeys: uploadedDateKeys,
                    summaryLabel: `บันทึกผลตรวจเวลา ${parsed.availableDates.length} วัน (สะสม ${updatedArchive.length} วัน)`,
                  }
                : undefined,
            title: 'เก็บไฟล์ PDF ลง Drive และบันทึกข้อมูลลง Google Sheets หรือไม่?',
            description: `ระบบจะเก็บไฟล์ "${file.name}" ลงในโฟลเดอร์ "${driveFolderName || targetDriveFolderId}" และบันทึกตารางผลตรวจเวลาลง Google Sheets`,
          });
        }
      } catch (err) {
        setErrorMessage(
          err instanceof Error
            ? err.message
            : 'ไม่สามารถอ่านไฟล์ PDF ได้ กรุณาตรวจสอบว่าไฟล์ไม่ได้ล็อกรหัสผ่าน'
        );
      } finally {
        setIsLoading(false);
      }
    },
    [
      autoPromptAfterUpload,
      confirmedIds,
      dailySnapshots,
      driveFolderName,
      excelEmployees,
      holidays,
      openSaveConfirmation,
      plannedLeaves,
      rules,
      showToast,
      targetDriveFolderId,
    ]
  );

  const handleBatchUploadPdfs = useCallback(
    async (files: FileList) => {
      if (excelEmployees.length === 0) {
        setErrorMessage('กรุณานำเข้าไฟล์รายชื่อ Excel/CSV ก่อนนำเข้าไฟล์ PDF');
        return;
      }

      setIsBatchImporting(true);
      setErrorMessage(null);
      let importedDays = 0;
      let totalAutoFilled = 0;
      let latestPdf: PdfParseResult | null = null;
      let latestBuffer: ArrayBuffer | null = null;
      let latestFileName = '';
      const uploadedPdfs: Array<{ fileName: string; data: ArrayBuffer }> = [];
      const uploadedDateKeys: string[] = [];
      const uploadedSnaps: DailyAuditSnapshot[] = [];

      try {
        markArchiveClearedByAdmin(false);
        let updatedArchive = dailySnapshots;

        for (const file of Array.from(files)) {
          const buf = await file.arrayBuffer();
          const parsed = await parseAttendancePdf(buf);
          latestPdf = parsed;
          latestBuffer = buf;
          latestFileName = file.name;
          uploadedPdfs.push({ fileName: file.name, data: buf });

          const datesToProcess =
            parsed.availableDates.length > 0
              ? parsed.availableDates
              : [parsed.dateRange || ''];

          for (const d of datesToProcess) {
            if (!d) continue;
            const { dateKey } = normalizeDateKey(d);
            const existing = updatedArchive.find((s) => s.dateKey === dateKey);
            const preservedRemarks = extractRemarksForRoster(
              existing,
              excelEmployees
            );
            const matched = matchAttendanceData(
              excelEmployees,
              parsed,
              d,
              rules,
              confirmedIds,
              preservedRemarks
            );
            const autoFilled = applyPlannedLeavesToMatchedRecords({
              records: matched.records,
              plannedLeaves,
              dateKey,
              holidays,
            });
            totalAutoFilled += autoFilled.autoFilledCount;
            const snap = buildDailySnapshot(
              d,
              file.name,
              parsed.employees.length,
              autoFilled.records
            );
            uploadedDateKeys.push(snap.dateKey);
            uploadedSnaps.push(snap);
            updatedArchive = upsertDailySnapshot(updatedArchive, snap);
            importedDays++;
          }
        }

        setDailySnapshots(updatedArchive);
        if (uploadedSnaps.length > 0) {
          firestoreHasDataRef.current.snapshots = true;
          void saveDailySnapshotsBatchToFirestore(uploadedSnaps).catch(() => {});
        }
        recordAuditLogRef.current({
          category: 'upload',
          action: 'นำเข้าไฟล์ PDF แบบกลุ่ม',
          targetName: `${uploadedPdfs.length} ไฟล์ PDF`,
          afterValue: `บันทึก ${importedDays} วันทำการ`,
        });
        setHasUnsavedLocalUpload(true);
        if (uploadedPdfs.length > 0) {
          setPendingDrivePdfUploads((prev) => {
            const uploadedNames = new Set(uploadedPdfs.map((u) => u.fileName));
            return [
              ...prev.filter((p) => !uploadedNames.has(p.fileName)),
              ...uploadedPdfs,
            ];
          });
        }

        if (latestPdf && latestBuffer) {
          setPdfResult(latestPdf);
          setPdfBuffer(latestBuffer);
          setPdfFileName(latestFileName);
          setPdfExtractionMode('decoder');
          setSelectedDate(latestPdf.availableDates[0] ?? '');
          setRemarks({});
        }

        showToast(
          totalAutoFilled > 0
            ? `นำเข้าและบันทึกข้อมูลลงคลังรายเดือนสำเร็จ ${importedDays} วันทำการ · เติมเหตุผลจากทะเบียนลาล่วงหน้าอัตโนมัติ ${totalAutoFilled} รายการ`
            : `นำเข้าและบันทึกข้อมูลลงคลังรายเดือนสำเร็จ ${importedDays} วันทำการ`
        );

        if (autoPromptAfterUpload && uploadedPdfs.length > 0) {
          openSaveConfirmation({
            driveItems: uploadedPdfs.map((item) => ({
              fileName: item.fileName,
              mimeType: 'application/pdf',
              data: item.data,
              role: 'attendance_pdf',
              label: 'ไฟล์ต้นฉบับ PDF',
            })),
            sheetSync: {
              roster: excelEmployees,
              snapshots: updatedArchive,
              plannedLeaves,
              includeDailyTabsForDateKeys: uploadedDateKeys,
              summaryLabel: `บันทึกผลตรวจเวลา ${importedDays} วัน (สะสม ${updatedArchive.length} วัน)`,
            },
            title: 'เก็บไฟล์ PDF ลง Drive และบันทึกข้อมูลลง Google Sheets หรือไม่?',
            description: `ระบบจะเก็บไฟล์ PDF ทั้ง ${uploadedPdfs.length} ไฟล์ลงในโฟลเดอร์ "${driveFolderName || targetDriveFolderId}" และบันทึกตารางผลตรวจเวลาลง Google Sheets`,
          });
        }
      } catch (err) {
        setErrorMessage(
          err instanceof Error
            ? err.message
            : 'เกิดข้อผิดพลาดระหว่างนำเข้าไฟล์ PDF แบบกลุ่ม'
        );
      } finally {
        setIsBatchImporting(false);
      }
    },
    [
      autoPromptAfterUpload,
      confirmedIds,
      dailySnapshots,
      driveFolderName,
      excelEmployees,
      holidays,
      openSaveConfirmation,
      plannedLeaves,
      rules,
      showToast,
      targetDriveFolderId,
    ]
  );

  const handleRunAiOcr = useCallback(async () => {
    if (!pdfBuffer || !pdfResult) return;
    setIsRunningAiOcr(true);
    setErrorMessage(null);
    try {
      const pdfBase64 = arrayBufferToBase64(pdfBuffer);
      const resp = await fetch('/api/ocr-pdf', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          pdfBase64,
          pageCount: pdfResult.pageCount,
        }),
      });

      const payload = (await resp.json()) as {
        error?: string;
        dateRange?: string;
        rows?: Array<{
          employeeId: string;
          fullName: string;
          date: string;
          firstTime: string | null;
          lastTime: string | null;
        }>;
      };

      if (!resp.ok) {
        throw new Error(payload.error || 'ไม่สามารถอ่าน PDF ด้วย AI ได้');
      }

      const aiRows = payload.rows ?? [];
      if (aiRows.length === 0) {
        throw new Error('AI ไม่พบข้อมูลรายชื่อในไฟล์ PDF นี้');
      }

      const existingById = new Map(
        pdfResult.employees.map((e) => [e.employeeId, e])
      );
      const mergedById = new Map<string, PdfEmployee>();
      const dateSet = new Set<string>(pdfResult.availableDates);

      for (const row of aiRows) {
        const prev = existingById.get(row.employeeId);
        const cleanName = row.fullName.replace(/\s+/g, ' ').trim();
        let emp = mergedById.get(row.employeeId);
        if (!emp) {
          emp = {
            employeeId: row.employeeId,
            rawName: prev?.rawName ?? cleanName,
            decodedName: cleanName,
            normalizedName: normalizeThaiName(cleanName),
            pageNumber: prev?.pageNumber ?? 1,
            punches: [],
          };
          mergedById.set(row.employeeId, emp);
        }
        if (row.date) {
          dateSet.add(row.date);
          emp.punches.push({
            date: row.date,
            firstTime: row.firstTime,
            lastTime: row.lastTime,
            pageNumber: emp.pageNumber,
          });
        }
      }

      for (const prev of pdfResult.employees) {
        if (!mergedById.has(prev.employeeId)) {
          mergedById.set(prev.employeeId, prev);
        }
      }

      const mergedEmployees = Array.from(mergedById.values());
      const availableDates = Array.from(dateSet).sort();

      setPdfResult({
        ...pdfResult,
        dateRange: payload.dateRange || pdfResult.dateRange,
        employees: mergedEmployees,
        availableDates,
      });
      setPdfExtractionMode('gemini');
      showToast(`อ่านชื่อ-สกุลด้วย Gemini Vision สำเร็จ (${aiRows.length} รายการ)`);
    } catch (err) {
      setErrorMessage(
        err instanceof Error
          ? err.message
          : 'เกิดข้อผิดพลาดขณะเรียกใช้ Gemini Vision OCR'
      );
    } finally {
      setIsRunningAiOcr(false);
    }
  }, [pdfBuffer, pdfResult, showToast]);

  const primaryRules = useMemo(
    () => buildRulesForMorningSlot(rules, 'primary'),
    [rules]
  );

  const secondaryRules = useMemo(
    () => buildRulesForMorningSlot(rules, 'secondary'),
    [rules]
  );

  const activeSlotMeta = useMemo(
    () => getMorningSlotMeta(rules, rules.activeMorningSlot),
    [rules]
  );

  const activeDateInfo = useMemo(
    () => (selectedDate ? normalizeDateKey(selectedDate) : null),
    [selectedDate]
  );

  // Automatically hydrate saved remarks from dailySnapshots / Google Sheets onto the active daily view,
  // with any in-session edits in `remarks` taking precedence
  const effectiveRemarks = useMemo(() => {
    const savedSnap = activeDateInfo
      ? dailySnapshots.find((s) => s.dateKey === activeDateInfo.dateKey)
      : undefined;
    const fromSnapshot = extractRemarksForRoster(savedSnap, excelEmployees);
    return {
      ...fromSnapshot,
      ...remarks,
    };
  }, [activeDateInfo, dailySnapshots, excelEmployees, remarks]);

  const primaryMatchResult = useMemo(() => {
    if (!pdfResult || excelEmployees.length === 0) return null;
    const base = matchAttendanceData(
      excelEmployees,
      pdfResult,
      selectedDate,
      primaryRules,
      confirmedIds,
      effectiveRemarks
    );
    if (!activeDateInfo || plannedLeaves.length === 0) return base;
    const autoFilled = applyPlannedLeavesToMatchedRecords({
      records: base.records,
      plannedLeaves,
      dateKey: activeDateInfo.dateKey,
      holidays,
    });
    return autoFilled.autoFilledCount > 0
      ? { ...base, records: autoFilled.records }
      : base;
  }, [
    activeDateInfo,
    excelEmployees,
    holidays,
    pdfResult,
    plannedLeaves,
    selectedDate,
    primaryRules,
    confirmedIds,
    effectiveRemarks,
  ]);

  const secondaryMatchResult = useMemo(() => {
    if (!pdfResult || excelEmployees.length === 0) return null;
    const base = matchAttendanceData(
      excelEmployees,
      pdfResult,
      selectedDate,
      secondaryRules,
      confirmedIds,
      effectiveRemarks
    );
    if (!activeDateInfo || plannedLeaves.length === 0) return base;
    const autoFilled = applyPlannedLeavesToMatchedRecords({
      records: base.records,
      plannedLeaves,
      dateKey: activeDateInfo.dateKey,
      holidays,
    });
    return autoFilled.autoFilledCount > 0
      ? { ...base, records: autoFilled.records }
      : base;
  }, [
    activeDateInfo,
    excelEmployees,
    holidays,
    pdfResult,
    plannedLeaves,
    selectedDate,
    secondaryRules,
    confirmedIds,
    effectiveRemarks,
  ]);

  const matchResult =
    rules.activeMorningSlot === 'secondary'
      ? secondaryMatchResult
      : primaryMatchResult;

  const plannedLeaveScanConflicts = useMemo(() => {
    if (!matchResult || !activeDateInfo || plannedLeaves.length === 0) {
      return [];
    }
    return detectPlannedLeaveScanConflicts(
      plannedLeaves,
      matchResult.records,
      activeDateInfo.dateKey,
      holidays
    );
  }, [activeDateInfo, holidays, matchResult, plannedLeaves]);

  const handleSaveCurrentDay = useCallback(() => {
    if (!matchResult || !pdfResult || !selectedDate) return;
    markArchiveClearedByAdmin(false);
    const snap = buildDailySnapshot(
      selectedDate,
      pdfFileName,
      pdfResult.employees.length,
      matchResult.records
    );
    const updatedArchive = upsertDailySnapshot(dailySnapshots, snap);
    setDailySnapshots(updatedArchive);
    firestoreHasDataRef.current.snapshots = true;
    void saveDailySnapshotToFirestore(snap).catch(() => {});
    showToast(
      `บันทึกยอดประจำวันที่ ${snap.thaiDateLabel} ลงคลังรายเดือนเรียบร้อยแล้ว`
    );

    if (autoPromptAfterUpload) {
      const driveItems: PendingDriveUploadItem[] = [];
      if (pdfBuffer && pdfFileName) {
        driveItems.push({
          fileName: pdfFileName,
          mimeType: 'application/pdf',
          data: pdfBuffer,
          role: 'attendance_pdf',
          label: 'ไฟล์ต้นฉบับ PDF',
        });
      }
      openSaveConfirmation({
        driveItems,
        sheetSync: {
          roster: excelEmployees,
          snapshots: updatedArchive,
          includeDailyTabsForDateKeys: [snap.dateKey],
          summaryLabel: `อัปเดตยอดประจำวันที่ ${snap.thaiDateLabel} (สะสม ${updatedArchive.length} วัน)`,
        },
        title: `บันทึกยอดวันที่ ${snap.thaiDateLabel} ลง Google Drive และ Google Sheets หรือไม่?`,
        description: `ระบบจะอัปเดตข้อมูลประจำวันที่ ${snap.thaiDateLabel} ลง Google Sheets และเก็บไฟล์ PDF ในโฟลเดอร์ "${driveFolderName || targetDriveFolderId}"`,
      });
    }
  }, [
    autoPromptAfterUpload,
    dailySnapshots,
    driveFolderName,
    excelEmployees,
    matchResult,
    openSaveConfirmation,
    pdfBuffer,
    pdfFileName,
    pdfResult,
    selectedDate,
    showToast,
    targetDriveFolderId,
  ]);

  const handleOpenDaySnapshot = useCallback(
    (snapshot: DailyAuditSnapshot) => {
      // Restore saved remarks for that date and load its records into the audit view
      const syntheticEmployees: PdfEmployee[] = [];
      for (const rec of snapshot.records) {
        if (rec.status !== 'not_in_pdf' && rec.resolvedId) {
          syntheticEmployees.push({
            employeeId: rec.resolvedId,
            rawName: rec.fullName,
            decodedName: rec.fullName,
            normalizedName: normalizeThaiName(rec.fullName),
            pageNumber: 1,
            punches: [
              {
                date: snapshot.rawDate,
                firstTime: rec.firstTime,
                lastTime: rec.lastTime,
                pageNumber: 1,
              },
            ],
          });
        }
      }

      // If current loaded PDF already contains that date, keep the rich PDF result; otherwise reconstruct from snapshot
      if (!pdfResult || !pdfResult.availableDates.includes(snapshot.rawDate)) {
        setPdfResult({
          reportTitle: `รายงานข้อมูลดิบ ${snapshot.thaiDateLabel}`,
          dateRange: snapshot.thaiDateLabel,
          pageCount: 1,
          employees: syntheticEmployees,
          availableDates: [snapshot.rawDate],
          crossPageFixedCount: 0,
        });
        setPdfFileName(snapshot.pdfFileName);
      }

      setSelectedDate(snapshot.rawDate);
      setRemarks({});
      setStatusFilter('all');
      setActiveView('audit');
    },
    [pdfResult]
  );

  const handleDeleteDaySnapshot = useCallback(
    (dateKey: string) => {
      const performDelete = () => {
        const removedSnap = dailySnapshots.find((s) => s.dateKey === dateKey);
        const next = deleteDailySnapshot(dailySnapshots, dateKey);
        setDailySnapshots(next);
        void deleteDailySnapshotFromFirestore(dateKey).catch(() => {});
        recordAuditLogRef.current({
          category: 'snapshot',
          action: 'ลบข้อมูลวันทำการออกจากคลัง',
          targetName: removedSnap?.pdfFileName || dateKey,
          dateLabel: removedSnap?.thaiDateLabel || dateKey,
          beforeValue: `${removedSnap?.records.length ?? 0} รายการ`,
        });
        syncActiveWorkspaceAfterSnapshotsChange(next);
        showToast('ลบข้อมูลวันที่เลือกและปรับหน้าระบบเรียบร้อยแล้ว');
      };
      if (isAdminLocked) {
        requestAdminUnlock(performDelete);
        return;
      }
      performDelete();
    },
    [
      dailySnapshots,
      isAdminLocked,
      requestAdminUnlock,
      showToast,
      syncActiveWorkspaceAfterSnapshotsChange,
    ]
  );

  const handleDeleteAllSnapshots = useCallback(
    (scope?: { dateKeys: string[]; label: string }) => {
      const isPartial = Boolean(scope && scope.dateKeys.length > 0);
      if (isPartial && dailySnapshots.length === 0) return;
      if (
        !isPartial &&
        dailySnapshots.length === 0 &&
        pdfResult === null &&
        excelEmployees.length === 0
      ) {
        return;
      }

      const openModal = () => {
        const count = isPartial ? scope!.dateKeys.length : dailySnapshots.length;
        setConfirmModal({
          title: isPartial
            ? `ยืนยันลบข้อมูลที่บันทึกใน${scope!.label}`
            : count > 0
            ? `ยืนยันลบข้อมูลที่บันทึกไว้ทั้งหมด (${count} วัน)`
            : 'ยืนยันล้างชุดข้อมูลที่ค้างในหน้าจอทั้งหมด',
          description: isPartial
            ? 'ระบบจะลบข้อมูลวันที่อยู่ในช่วงที่เลือกออกจากคลังประวัติ และปรับยอดแดชบอร์ดรวมถึงหน้าตรวจสอบให้ตรงกันทันที'
            : 'สิทธิ์แอดมิน: ระบบจะล้างประวัติข้อมูลรายวัน ไฟล์สแกน PDF และแคชชุดข้อมูลที่ค้างอยู่ในเบราว์เซอร์ทั้งหมด เพื่อให้หน้าจอว่างพร้อมเริ่มต้นใหม่ทันที',
          details: isPartial
            ? [
                `จำนวนวันที่จะลบ: ${count} วันทำการ`,
                `จำนวนวันที่จะเหลือในคลัง: ${Math.max(
                  0,
                  dailySnapshots.length - count
                )} วันทำการ`,
              ]
            : [
                ...(count > 0 ? [`ลบข้อมูลรายวันทั้งหมด: ${count} วันทำการ`] : []),
                'ล้างชุดข้อมูลที่กำลังตรวจสอบ (ไฟล์รายชื่อและไฟล์ PDF) ออกจากแคชเบราว์เซอร์',
                'รีเซ็ตหน้าแดชบอร์ด ตารางรายวัน ปฏิทิน และตัวเลขสรุปทั้งหมดทันที',
              ],
          confirmLabel: isPartial
            ? `ยืนยันลบ ${count} วัน`
            : count > 0
            ? `ยืนยันลบทั้งหมด (${count} วัน)`
            : 'ยืนยันล้างข้อมูลทั้งหมด',
          variant: 'danger',
          onConfirm: async () => {
            if (isPartial && scope) {
              const dropSet = new Set(scope.dateKeys);
              const remaining = dailySnapshots.filter(
                (d) => !dropSet.has(d.dateKey)
              );
              saveDailyArchive(remaining);
              setDailySnapshots(remaining);
              for (const dk of scope.dateKeys) {
                void deleteDailySnapshotFromFirestore(dk).catch(() => {});
              }
              recordAuditLogRef.current({
                category: 'snapshot',
                action: `ลบข้อมูลรายวัน (${scope.label})`,
                targetName: `${count} วันทำการ`,
                beforeValue: scope.dateKeys.slice(0, 5).join(', '),
              });
              syncActiveWorkspaceAfterSnapshotsChange(remaining);
              setConfirmModal(null);
              showToast(
                `ลบข้อมูล ${count} วัน และอัปเดตหน้าระบบเรียบร้อยแล้ว`
              );
            } else {
              clearAllLocalWorkspaceData();
              setConfirmModal(null);
              showToast(
                'ล้างข้อมูลที่บันทึกไว้และแคชชุดข้อมูลทั้งหมดเรียบร้อยแล้ว'
              );
            }
          },
        });
      };

      if (isAdminLocked) {
        requestAdminUnlock(openModal);
        return;
      }
      openModal();
    },
    [
      clearAllLocalWorkspaceData,
      dailySnapshots,
      excelEmployees.length,
      isAdminLocked,
      pdfResult,
      requestAdminUnlock,
      showToast,
      syncActiveWorkspaceAfterSnapshotsChange,
    ]
  );

  // Web-based Personnel Roster Management handlers
  const handleAddEmployee = useCallback(
    (input: {
      fullName: string;
      employmentType: string;
      positionTitle: string;
      positionId: string;
    }) => {
      const normalizedType = normalizeEmploymentType(input.employmentType);
      setExcelEmployees((prev) => {
        const maxRow = prev.reduce((m, e) => Math.max(m, e.rowIndex), 0);
        const newEmp: ExcelEmployee = {
          rowIndex: maxRow + 1,
          positionId: input.positionId.trim(),
          fullName: input.fullName.trim(),
          normalizedName: normalizeThaiName(input.fullName),
          positionTitle: input.positionTitle.trim() || 'ไม่ระบุตำแหน่ง',
          employmentType: normalizedType,
          rawEmploymentType: input.employmentType.trim() || normalizedType,
        };
        const next = [...prev, newEmp];
        saveMasterRosterToStorage(excelFileName, next);
        void saveRosterToFirestore(excelFileName, next).catch(() => {});
        return next;
      });
      recordAuditLogRef.current({
        category: 'roster',
        action: 'เพิ่มบุคลากรใหม่',
        targetName: input.fullName.trim(),
        afterValue: `${normalizedType} · ${input.positionTitle.trim() || 'ไม่ระบุตำแหน่ง'}`,
      });
      showToast(`เพิ่ม "${input.fullName.trim()}" เข้าทะเบียนบุคลากรเรียบร้อยแล้ว`);
    },
    [excelFileName, showToast]
  );

  const handleUpdateEmployee = useCallback(
    (
      targetRowIndex: number,
      targetFullName: string,
      updated: {
        fullName: string;
        employmentType: string;
        positionTitle: string;
        positionId: string;
      }
    ) => {
      const normalizedType = normalizeEmploymentType(updated.employmentType);
      const nextName = updated.fullName.trim();
      const nextTitle = updated.positionTitle.trim() || 'ไม่ระบุตำแหน่ง';
      const nextId = updated.positionId.trim();

      setExcelEmployees((prev) => {
        const next = prev.map((e) =>
          e.rowIndex === targetRowIndex && e.fullName === targetFullName
            ? {
                ...e,
                fullName: nextName,
                normalizedName: normalizeThaiName(nextName),
                employmentType: normalizedType,
                rawEmploymentType: updated.employmentType.trim() || normalizedType,
                positionTitle: nextTitle,
                positionId: nextId,
              }
            : e
        );
        saveMasterRosterToStorage(excelFileName, next);
        void saveRosterToFirestore(excelFileName, next).catch(() => {});
        return next;
      });

      // Sync updated employee metadata across archived daily snapshots so monthly reports stay accurate
      setDailySnapshots((prev) => {
        const updatedSnapshots = prev.map((snap) => ({
          ...snap,
          records: snap.records.map((rec) =>
            rec.fullName.trim() === targetFullName.trim()
              ? {
                  ...rec,
                  fullName: nextName,
                  employmentType: normalizedType,
                  positionTitle: nextTitle,
                  positionId: nextId || rec.positionId,
                }
              : rec
          ),
        }));
        saveDailyArchive(updatedSnapshots);
        if (updatedSnapshots.length > 0) {
          void saveDailySnapshotsBatchToFirestore(updatedSnapshots).catch(() => {});
        }
        return updatedSnapshots;
      });

      recordAuditLogRef.current({
        category: 'roster',
        action: 'แก้ไขข้อมูลบุคลากร',
        targetName: nextName,
        beforeValue: targetFullName,
        afterValue: `${nextName} (${normalizedType} · ${nextTitle})`,
      });
      showToast(`บันทึกการแก้ไขข้อมูล "${nextName}" เรียบร้อยแล้ว`);
    },
    [excelFileName, showToast]
  );

  const handleRetireEmployee = useCallback(
    (targetRowIndex: number, targetFullName: string, reason: string) => {
      const removed =
        excelEmployees.find(
          (e) => e.rowIndex === targetRowIndex && e.fullName === targetFullName
        ) ?? null;

      setExcelEmployees((prev) => {
        const next = prev.filter(
          (e) => !(e.rowIndex === targetRowIndex && e.fullName === targetFullName)
        );
        saveMasterRosterToStorage(excelFileName, next);
        void saveRosterToFirestore(excelFileName, next).catch(() => {});
        return next;
      });

      if (removed) {
        const entry: RetiredEmployee = {
          employee: removed,
          retiredAt: new Date().toISOString(),
          reason,
        };
        setRetiredEmployees((prev) => [entry, ...prev]);
      }
      recordAuditLogRef.current({
        category: 'roster',
        action: 'ปรับบุคลากรเป็นพ้นสภาพ',
        targetName: targetFullName,
        afterValue: reason,
      });
      showToast(`ปรับสถานะ "${targetFullName}" เป็นพ้นสภาพ (${reason}) แล้ว`);
    },
    [excelEmployees, excelFileName, showToast]
  );

  const handleRestoreRetiredEmployee = useCallback(
    (retiredIndex: number) => {
      const target = retiredEmployees[retiredIndex];
      if (!target) return;
      setRetiredEmployees((prev) => prev.filter((_, i) => i !== retiredIndex));
      setExcelEmployees((prev) => {
        const maxRow = prev.reduce((m, e) => Math.max(m, e.rowIndex), 0);
        const restored: ExcelEmployee = {
          ...target.employee,
          rowIndex: maxRow + 1,
        };
        const next = [...prev, restored];
        saveMasterRosterToStorage(excelFileName, next);
        void saveRosterToFirestore(excelFileName, next).catch(() => {});
        return next;
      });
      recordAuditLogRef.current({
        category: 'roster',
        action: 'กู้คืนบุคลากรกลับเข้าทะเบียน',
        targetName: target.employee.fullName,
        afterValue: target.employee.employmentType,
      });
      showToast(
        `กู้คืน "${target.employee.fullName}" กลับเข้าทะเบียนบุคลากรแล้ว`
      );
    },
    [excelFileName, retiredEmployees, showToast]
  );

  const handleDeleteRetiredPermanently = useCallback(
    (retiredIndex: number) => {
      const target = retiredEmployees[retiredIndex];
      setRetiredEmployees((prev) => prev.filter((_, i) => i !== retiredIndex));
      if (target) {
        showToast(`ลบประวัติ "${target.employee.fullName}" ออกจากระบบแล้ว`);
      }
    },
    [retiredEmployees, showToast]
  );

  // Full System Backup / Restore (1-click JSON)
  const handleDownloadSystemBackup = useCallback(() => {
    const payload = createSystemBackupPayload({
      excelFileName,
      excelEmployees,
      retiredEmployees,
      dailySnapshots,
      rules,
      holidays,
      lateAlertConfig,
      confirmedIds,
      remarks: effectiveRemarks,
    });
    const fileName = downloadSystemBackupJson(payload);
    showToast(`ดาวน์โหลดไฟล์สำรองข้อมูลทั้งระบบ (${fileName}) เรียบร้อยแล้ว`);
  }, [
    confirmedIds,
    dailySnapshots,
    effectiveRemarks,
    excelEmployees,
    excelFileName,
    holidays,
    lateAlertConfig,
    retiredEmployees,
    rules,
    showToast,
  ]);

  const handleRestoreSystemBackup = useCallback(
    (payload: SystemBackupPayload) => {
      const nextRules = normalizeAttendanceRules(payload.rules);
      setRules(nextRules);
      saveRulesToStorage(nextRules);

      setHolidays(payload.holidays);
      savePublicHolidays(payload.holidays);

      setLateAlertConfig(payload.lateAlertConfig);
      saveLateAlertConfig(payload.lateAlertConfig);

      setRetiredEmployees(payload.retiredEmployees);
      saveRetiredEmployees(payload.retiredEmployees);

      setConfirmedIds(payload.confirmedIds);
      setRemarks(payload.remarks);

      if (payload.masterRoster.employees.length > 0) {
        setExcelEmployees(payload.masterRoster.employees);
        setExcelFileName(payload.masterRoster.fileName);
        saveMasterRosterToStorage(
          payload.masterRoster.fileName,
          payload.masterRoster.employees
        );
        firestoreHasDataRef.current.roster = true;
        void saveRosterToFirestore(
          payload.masterRoster.fileName,
          payload.masterRoster.employees
        ).catch(() => {});
      }

      if (payload.dailySnapshots.length > 0) {
        const sortedSnaps = [...payload.dailySnapshots].sort((a, b) =>
          a.dateKey.localeCompare(b.dateKey)
        );
        markArchiveClearedByAdmin(false);
        setDailySnapshots(sortedSnaps);
        saveDailyArchive(sortedSnaps);
        firestoreHasDataRef.current.snapshots = true;
        void saveDailySnapshotsBatchToFirestore(sortedSnaps).catch(() => {});
        syncActiveWorkspaceAfterSnapshotsChange(sortedSnaps, true);
      }

      void saveSettingsToFirestore({
        rules: nextRules,
        holidays: payload.holidays,
        lateAlertConfig: payload.lateAlertConfig,
      }).catch(() => {});

      showToast(
        `กู้คืนข้อมูลทั้งระบบเรียบร้อยแล้ว (${payload.masterRoster.employees.length} คน · ${payload.dailySnapshots.length} วันทำการ)`
      );
    },
    [showToast, syncActiveWorkspaceAfterSnapshotsChange]
  );

  const employmentTypes = useMemo(() => {
    if (!matchResult) return [];
    return matchResult.summary.byEmploymentType.map((b) => b.type);
  }, [matchResult]);

  const handleConfirmId = useCallback(
    (recordKey: string, pdfId: string) => {
      setConfirmedIds((prev) => ({ ...prev, [recordKey]: pdfId }));
      showToast(`ยืนยันการใช้รหัส ${pdfId} เรียบร้อยแล้ว`);
    },
    [showToast]
  );

  const handleConfirmAllSuggested = useCallback(() => {
    if (!matchResult) return;
    const updates: Record<string, string> = {};
    let count = 0;
    for (const r of matchResult.records) {
      if (
        !r.idConfirmed &&
        r.pdfEmployee &&
        (r.matchMethod === 'name_missing_id' ||
          r.matchMethod === 'name_mismatched_id')
      ) {
        updates[r.key] = r.pdfEmployee.employeeId;
        count++;
      }
    }
    if (count > 0) {
      setConfirmedIds((prev) => ({ ...prev, ...updates }));
      showToast(`ยืนยันรหัสอ้างอิงจาก PDF ทั้งหมด ${count} รายการแล้ว`);
    }
  }, [matchResult, showToast]);

  const handleUpdateRemark = useCallback(
    (recordKey: string, remark: string) => {
      setRemarks((prev) => ({ ...prev, [recordKey]: remark }));
      // Keep saved snapshot in sync for the currently active date (matching both key and roster identity)
      if (activeDateInfo?.dateKey) {
        const targetEmp = excelEmployees.find(
          (emp) => `row-${emp.rowIndex}` === recordKey
        );
        const auditKey = `${activeDateInfo.dateKey}::${recordKey}`;
        const empLabel = targetEmp?.fullName || recordKey;
        const thaiDateLabel = activeDateInfo.thaiDateLabel;
        setDailySnapshots((prev) => {
          let changed = false;
          const next = prev.map((snap) => {
            if (snap.dateKey !== activeDateInfo.dateKey) return snap;
            let matchedAny = false;
            const updatedRecords = snap.records.map((r) => {
              const isMatch =
                r.key === recordKey ||
                (targetEmp ? doesSnapshotRecordMatchEmployee(r, targetEmp) : false);
              if (!isMatch) return r;
              matchedAny = true;
              if (!(auditKey in remarkAuditBeforeRef.current)) {
                remarkAuditBeforeRef.current[auditKey] = r.remark ?? '';
              }
              return { ...r, remark };
            });
            if (!matchedAny) return snap;
            changed = true;
            const unresolvedCount = updatedRecords.filter((r) =>
              isRecordPendingAction(r)
            ).length;
            return {
              ...snap,
              unresolvedCount,
              records: updatedRecords,
            };
          });
          if (changed) {
            saveDailyArchive(next);
            const updatedSnap = next.find(
              (s) => s.dateKey === activeDateInfo.dateKey
            );
            if (updatedSnap) {
              const dk = updatedSnap.dateKey;
              const prevTimer = remarkFirestoreTimersRef.current[dk];
              if (prevTimer) window.clearTimeout(prevTimer);
              remarkFirestoreTimersRef.current[dk] = window.setTimeout(() => {
                delete remarkFirestoreTimersRef.current[dk];
                void saveDailySnapshotToFirestore(updatedSnap).catch(() => {});
                const origBefore = (
                  remarkAuditBeforeRef.current[auditKey] ?? ''
                ).trim();
                delete remarkAuditBeforeRef.current[auditKey];
                const finalAfter = remark.trim();
                if (origBefore !== finalAfter) {
                  recordAuditLogRef.current({
                    category: 'remark',
                    action: finalAfter ? 'แก้ไขหมายเหตุรายวัน' : 'ล้างหมายเหตุรายวัน',
                    targetName: empLabel,
                    dateLabel: thaiDateLabel,
                    beforeValue: origBefore || '(ว่าง)',
                    afterValue: finalAfter || '(ล้างเหตุผล)',
                  });
                }
              }, 1200);
            }
          }
          return changed ? next : prev;
        });

        const changeId = `${activeDateInfo.dateKey}::${recordKey}`;
        const remarkLabel = remark.trim() || 'ล้างเหตุผล';
        setPendingSheetChanges((prev) => [
          ...prev.filter((c) => c.id !== changeId),
          {
            id: changeId,
            dateKey: activeDateInfo.dateKey,
            label: `${empLabel} (${activeDateInfo.thaiDateLabel}) → ${remarkLabel}`,
          },
        ]);
      }
    },
    [activeDateInfo, excelEmployees]
  );

  const handleApplyBatchLeave = useCallback(
    (employeeKey: string, dateKeys: string[], remark: string) => {
      const targetSet = new Set(dateKeys);
      const targetEmp = excelEmployees.find(
        (emp) => `row-${emp.rowIndex}` === employeeKey
      );
      setDailySnapshots((prev) => {
        const changedSnaps: DailyAuditSnapshot[] = [];
        const next = prev.map((snap) => {
          if (!targetSet.has(snap.dateKey)) return snap;
          const updatedRecords = snap.records.map((r) => {
            const isMatch =
              r.key === employeeKey ||
              (targetEmp ? doesSnapshotRecordMatchEmployee(r, targetEmp) : false);
            return isMatch ? { ...r, remark } : r;
          });
          const unresolvedCount = updatedRecords.filter((r) =>
            isRecordPendingAction(r)
          ).length;
          const updatedSnap = {
            ...snap,
            unresolvedCount,
            records: updatedRecords,
          };
          changedSnaps.push(updatedSnap);
          return updatedSnap;
        });
        saveDailyArchive(next);
        if (changedSnaps.length > 0) {
          void saveDailySnapshotsBatchToFirestore(changedSnaps).catch(() => {});
        }
        return next;
      });
      if (activeDateInfo?.dateKey && targetSet.has(activeDateInfo.dateKey)) {
        setRemarks((prev) => ({ ...prev, [employeeKey]: remark }));
      }
      const empLabel = targetEmp?.fullName || employeeKey;
      recordAuditLogRef.current({
        category: 'remark',
        action: `บันทึกเหตุผลหลายวัน (${dateKeys.length} วัน)`,
        targetName: empLabel,
        dateLabel: dateKeys.length > 1 ? `${dateKeys[0]} – ${dateKeys[dateKeys.length - 1]}` : dateKeys[0] ?? '',
        afterValue: remark,
      });
      setPendingSheetChanges((prev) => {
        const nextList = [...prev];
        for (const dk of dateKeys) {
          const cid = `${dk}::${employeeKey}`;
          const idx = nextList.findIndex((c) => c.id === cid);
          const item = {
            id: cid,
            dateKey: dk,
            label: `${empLabel} (${dk}) → ${remark}`,
          };
          if (idx >= 0) nextList[idx] = item;
          else nextList.push(item);
        }
        return nextList;
      });
      showToast(
        `บันทึกเหตุผล "${remark}" ให้ครบทั้ง ${dateKeys.length} วันเรียบร้อยแล้ว`
      );
    },
    [activeDateInfo, excelEmployees, showToast]
  );

  const backfillSnapshotsWithPlannedLeave = useCallback(
    (entry: PlannedLeaveEntry) => {
      const workdays = new Set(expandPlannedLeaveWorkdays(entry, holidays));
      if (workdays.size === 0) return 0;
      const remarkText = formatPlannedLeaveRemark(entry);
      let backfilledCount = 0;

      setDailySnapshots((prev) => {
        const changedSnaps: DailyAuditSnapshot[] = [];
        const next = prev.map((snap) => {
          if (!workdays.has(snap.dateKey)) return snap;
          let changed = false;
          const nextRecords = snap.records.map((rec) => {
            if (
              rec.firstTime ||
              rec.remark.trim() ||
              !doesPlannedLeaveMatchEmployee(entry, {
                positionId: rec.positionId,
                resolvedId: rec.resolvedId,
                fullName: rec.fullName,
              })
            ) {
              return rec;
            }
            const isMissing =
              rec.status === 'no_scan' ||
              rec.status === 'incomplete_scan' ||
              rec.status === 'not_in_pdf';
            if (!isMissing) return rec;
            changed = true;
            backfilledCount++;
            return { ...rec, remark: remarkText };
          });
          if (!changed) return snap;
          const nextUnresolved = nextRecords.filter(
            (r) =>
              (r.status === 'late' ||
                r.status === 'incomplete_scan' ||
                r.status === 'no_scan' ||
                r.status === 'early_out' ||
                r.status === 'late_and_early_out') &&
              !r.remark.trim()
          ).length;
          const updatedSnap = {
            ...snap,
            records: nextRecords,
            unresolvedCount: nextUnresolved,
          };
          changedSnaps.push(updatedSnap);
          return updatedSnap;
        });
        if (changedSnaps.length > 0) {
          void saveDailySnapshotsBatchToFirestore(changedSnaps).catch(() => {});
        }
        return next;
      });

      return backfilledCount;
    },
    [holidays]
  );

  const handleAddPlannedLeave = useCallback(
    (draft: Omit<PlannedLeaveEntry, 'id' | 'createdAt'>) => {
      const entry: PlannedLeaveEntry = {
        ...draft,
        id: `pl-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        createdAt: new Date().toISOString(),
      };
      setPlannedLeaves((prev) =>
        [entry, ...prev].sort((a, b) =>
          b.startDateKey.localeCompare(a.startDateKey)
        )
      );
      firestoreHasDataRef.current.plannedLeaves = true;
      void savePlannedLeaveToFirestore(entry).catch(() => {});
      backfillSnapshotsWithPlannedLeave(entry);
      const rangeLabel = formatThaiDateRange(entry.startDateKey, entry.endDateKey);
      recordAuditLogRef.current({
        category: 'planned_leave',
        action: 'บันทึกแผนการลาล่วงหน้า',
        targetName: entry.fullName,
        dateLabel: rangeLabel,
        afterValue: formatPlannedLeaveRemark(entry),
      });
      setPendingSheetChanges((prev) => [
        ...prev.filter((p) => p.id !== `plan_${entry.id}`),
        {
          id: `plan_${entry.id}`,
          dateKey: entry.startDateKey,
          label: `แผนลาล่วงหน้า: ${entry.fullName} → ${entry.reason} (${rangeLabel})`,
        },
      ]);
      showToast(
        `บันทึกแผน "${entry.reason}" ของ ${entry.fullName} (${rangeLabel}) เรียบร้อยแล้ว`
      );
    },
    [backfillSnapshotsWithPlannedLeave, showToast]
  );

  const handleUpdatePlannedLeave = useCallback(
    (updated: PlannedLeaveEntry) => {
      const previous = plannedLeaves.find((item) => item.id === updated.id);
      setPlannedLeaves((prev) =>
        prev
          .map((item) => (item.id === updated.id ? updated : item))
          .sort((a, b) => b.startDateKey.localeCompare(a.startDateKey))
      );
      firestoreHasDataRef.current.plannedLeaves = true;
      void savePlannedLeaveToFirestore(updated).catch(() => {});
      backfillSnapshotsWithPlannedLeave(updated);
      recordAuditLogRef.current({
        category: 'planned_leave',
        action: 'แก้ไขแผนการลาล่วงหน้า',
        targetName: updated.fullName,
        dateLabel: formatThaiDateRange(updated.startDateKey, updated.endDateKey),
        beforeValue: previous
          ? `${formatPlannedLeaveRemark(previous)} (${formatThaiDateRange(previous.startDateKey, previous.endDateKey)})`
          : '',
        afterValue: formatPlannedLeaveRemark(updated),
      });
      setPendingSheetChanges((prev) => [
        ...prev.filter((p) => p.id !== `plan_${updated.id}`),
        {
          id: `plan_${updated.id}`,
          dateKey: updated.startDateKey,
          label: `แก้ไขแผนลาล่วงหน้า: ${updated.fullName} → ${updated.reason}`,
        },
      ]);
      showToast(`อัปเดตแผนการลาล่วงหน้าของ ${updated.fullName} เรียบร้อยแล้ว`);
    },
    [backfillSnapshotsWithPlannedLeave, plannedLeaves, showToast]
  );

  const handleDeletePlannedLeave = useCallback(
    (id: string) => {
      const target = plannedLeaves.find((item) => item.id === id);
      setPlannedLeaves((prev) => prev.filter((item) => item.id !== id));
      void deletePlannedLeaveFromFirestore(id).catch(() => {});
      if (target) {
        recordAuditLogRef.current({
          category: 'planned_leave',
          action: 'ลบแผนการลาล่วงหน้า',
          targetName: target.fullName,
          dateLabel: formatThaiDateRange(target.startDateKey, target.endDateKey),
          beforeValue: formatPlannedLeaveRemark(target),
        });
        setPendingSheetChanges((prev) => [
          ...prev.filter((p) => p.id !== `plan_${id}`),
          {
            id: `plan_del_${id}`,
            dateKey: target.startDateKey,
            label: `ลบแผนลาล่วงหน้า: ${target.fullName} (${target.reason})`,
          },
        ]);
        showToast(`ลบแผนการลาล่วงหน้าของ ${target.fullName} แล้ว`);
      }
    },
    [plannedLeaves, showToast]
  );

  const handleSyncPlannedLeavesToSheet = useCallback(() => {
    openSaveConfirmation({
      driveItems: [],
      sheetSync: {
        roster: excelEmployees,
        snapshots: dailySnapshots,
        plannedLeaves,
        summaryLabel: `ซิงค์แผนการลาล่วงหน้า ${plannedLeaves.length} รายการ`,
      },
      title: 'ยืนยันซิงค์ทะเบียนการลาล่วงหน้าลง Google Sheets',
      description:
        'ระบบจะอัปเดตแท็บ "แผนการลาล่วงหน้า" ในไฟล์ Google Sheets เพื่อให้ทุกเครื่องใช้งานและเติมเหตุผลอัตโนมัติตรงกัน',
    });
  }, [dailySnapshots, excelEmployees, openSaveConfirmation, plannedLeaves]);

  const handleSyncPendingChangesToSheet = useCallback(() => {
    if (pendingSheetChanges.length === 0) return;

    // Ensure the currently active day snapshot is up-to-date in snapshots before syncing
    let snapshotsToSync = dailySnapshots;
    if (matchResult && pdfResult && selectedDate && activeDateInfo) {
      const snap = buildDailySnapshot(
        selectedDate,
        pdfFileName,
        pdfResult.employees.length,
        matchResult.records
      );
      snapshotsToSync = upsertDailySnapshot(dailySnapshots, snap);
      setDailySnapshots(snapshotsToSync);
    }

    const affectedDateKeys = Array.from(
      new Set(pendingSheetChanges.map((c) => c.dateKey))
    );
    const previewItems = pendingSheetChanges
      .slice(0, 5)
      .map((c) => `แก้ไขเหตุผล: ${c.label}`);
    if (pendingSheetChanges.length > 5) {
      previewItems.push(
        `และรายการที่แก้ไขเพิ่มเติมอีก ${pendingSheetChanges.length - 5} รายการ`
      );
    }

    openSaveConfirmation({
      driveItems: [],
      sheetSync: {
        roster: excelEmployees,
        snapshots: snapshotsToSync,
        plannedLeaves,
        includeDailyTabsForDateKeys: affectedDateKeys,
        summaryLabel: `อัปเดตเหตุผล/แผนลา ${pendingSheetChanges.length} รายการ`,
      },
      extraDetails: previewItems,
      title: `ยืนยันอัปเดตการแก้ไข ${pendingSheetChanges.length} รายการลง Google Sheets`,
      description:
        'ระบบจะบันทึกเหตุผล/การลาและทะเบียนแผนลาล่วงหน้าลงในไฟล์ Google Sheets ทันที เพื่อให้ทุกเครื่องเห็นข้อมูลล่าสุดตรงกัน',
    });
  }, [
    activeDateInfo,
    dailySnapshots,
    excelEmployees,
    matchResult,
    openSaveConfirmation,
    pdfFileName,
    pdfResult,
    pendingSheetChanges,
    plannedLeaves,
    selectedDate,
  ]);

  // Always re-evaluate saved daily snapshots against BOTH admin morning start times and current master roster
  const primaryDailySnapshots = useMemo(
    () =>
      dailySnapshots.map((snap) =>
        reevaluateDailySnapshot(snap, primaryRules, excelEmployees)
      ),
    [dailySnapshots, primaryRules, excelEmployees]
  );

  const secondaryDailySnapshots = useMemo(
    () =>
      dailySnapshots.map((snap) =>
        reevaluateDailySnapshot(snap, secondaryRules, excelEmployees)
      ),
    [dailySnapshots, secondaryRules, excelEmployees]
  );

  const evaluatedDailySnapshots =
    rules.activeMorningSlot === 'secondary'
      ? secondaryDailySnapshots
      : primaryDailySnapshots;

  // Build unified separated daily tabs from both the loaded PDF dates and re-evaluated daily snapshots
  const separatedDailyTabs = useMemo(() => {
    const map = new Map<
      string,
      {
        dateKey: string;
        rawDate: string;
        thaiDateLabel: string;
        snapshot?: DailyAuditSnapshot;
        inCurrentPdf: boolean;
      }
    >();

    for (const snap of evaluatedDailySnapshots) {
      map.set(snap.dateKey, {
        dateKey: snap.dateKey,
        rawDate: snap.rawDate,
        thaiDateLabel: snap.thaiDateLabel,
        snapshot: snap,
        inCurrentPdf: Boolean(pdfResult?.availableDates.includes(snap.rawDate)),
      });
    }

    if (pdfResult) {
      for (const d of pdfResult.availableDates) {
        const info = normalizeDateKey(d);
        const existing = map.get(info.dateKey);
        if (existing) {
          existing.inCurrentPdf = true;
          existing.rawDate = d;
        } else {
          map.set(info.dateKey, {
            dateKey: info.dateKey,
            rawDate: d,
            thaiDateLabel: info.thaiDateLabel,
            inCurrentPdf: true,
          });
        }
      }
    }

    return Array.from(map.values()).sort((a, b) =>
      a.dateKey.localeCompare(b.dateKey)
    );
  }, [evaluatedDailySnapshots, pdfResult]);

  const handleSelectDailyTab = useCallback(
    (tab: {
      dateKey: string;
      rawDate: string;
      snapshot?: DailyAuditSnapshot;
      inCurrentPdf: boolean;
    }) => {
      if (tab.inCurrentPdf) {
        setSelectedDate(tab.rawDate);
        setRemarks({});
        setStatusFilter('all');
      } else if (tab.snapshot) {
        handleOpenDaySnapshot(tab.snapshot);
      }
    },
    [handleOpenDaySnapshot]
  );

  const handleCopyBriefing = useCallback(async () => {
    if (!matchResult) return;
    const dateLabel = activeDateInfo?.thaiDateLabel || selectedDate;
    const text = buildDailyMorningBriefingText(
      matchResult.records,
      matchResult.summary,
      dateLabel,
      rules
    );
    try {
      await navigator.clipboard.writeText(text);
      setCopiedBriefing(true);
      showToast(
        `คัดลอกสรุปประจำวันที่ ${dateLabel} (${activeSlotMeta.label} ${activeSlotMeta.time} น.) แล้ว`
      );
      window.setTimeout(() => setCopiedBriefing(false), 2400);
    } catch {
      showToast('ไม่สามารถคัดลอกอัตโนมัติได้ กรุณาลองใหม่อีกครั้ง');
    }
  }, [activeDateInfo, activeSlotMeta, matchResult, rules, selectedDate, showToast]);

  const handleCopyDualBriefing = useCallback(async () => {
    if (!primaryMatchResult || !secondaryMatchResult) return;
    const dateLabel = activeDateInfo?.thaiDateLabel || selectedDate;
    const text = buildDualDailyMorningBriefingText(
      primaryMatchResult.records,
      primaryMatchResult.summary,
      secondaryMatchResult.records,
      secondaryMatchResult.summary,
      dateLabel,
      rules
    );
    try {
      await navigator.clipboard.writeText(text);
      setCopiedDualBriefing(true);
      showToast(
        `คัดลอกรายงานสรุปครบทั้ง 2 รูปแบบ (${rules.morningStartPrimary} & ${rules.morningStartSecondary} น.) แล้ว`
      );
      window.setTimeout(() => setCopiedDualBriefing(false), 2400);
    } catch {
      showToast('ไม่สามารถคัดลอกอัตโนมัติได้ กรุณาลองใหม่อีกครั้ง');
    }
  }, [
    activeDateInfo,
    primaryMatchResult,
    rules,
    secondaryMatchResult,
    selectedDate,
    showToast,
  ]);

  const upcomingPlannedLeavesCount = useMemo(() => {
    const todayKey = getTodayDateKey();
    return plannedLeaves.filter((item) => item.endDateKey >= todayKey).length;
  }, [plannedLeaves]);

  const viewTitleMap: Record<AppView, string> = {
    dashboard: 'แดชบอร์ดปฏิบัติงานรายวันและสะสมรายเดือน',
    audit:
      rules.auditMode === 'morning'
        ? 'ตรวจสอบเวลาเข้างานตอนเช้า (แยกรายวัน)'
        : 'ตารางตรวจสอบเวลารายวัน (ครบวัน)',
    planned_leaves: 'ทะเบียนการลาล่วงหน้าและไปราชการ',
    audit_log: 'ประวัติการแก้ไขข้อมูลย้อนหลัง',
    pdf_names: 'รายชื่อ-นามสกุลที่อ่านได้จากไฟล์ PDF',
    anomalies: 'รายการผิดปกติและต้องตรวจสอบ',
    setup: 'นำเข้าไฟล์และตั้งค่าเกณฑ์เวลา',
    architecture: 'แนวทางการพัฒนาระบบดำเนินการ',
  };

  const effectiveActiveView: AppView =
    isAdminLocked && (activeView === 'setup' || activeView === 'architecture')
      ? 'dashboard'
      : activeView;

  return (
    <div className="min-h-screen flex text-[#143254]">
      <Sidebar
        activeView={effectiveActiveView}
        onSelectView={handleSelectView}
        anomalyCount={matchResult?.summary.anomaliesCount ?? 0}
        savedDaysCount={dailySnapshots.length}
        plannedLeavesCount={upcomingPlannedLeavesCount}
        auditLogsCount={auditLogs.length}
        excelFileName={excelFileName}
        pdfFileName={pdfFileName}
        reportDateRange={pdfResult?.dateRange ?? ''}
        totalExcel={excelEmployees.length}
        totalPdf={pdfResult?.employees.length ?? 0}
        mobileOpen={mobileMenuOpen}
        onCloseMobile={() => setMobileMenuOpen(false)}
        driveConnected={Boolean(driveAccessToken)}
        driveUserName={
          driveUser?.displayName ??
          (isWorkspaceBridgeToken(driveAccessToken)
            ? 'เชื่อมตรง Drive / Sheets'
            : null)
        }
        driveUserEmail={
          driveUser?.email ??
          (isWorkspaceBridgeToken(driveAccessToken)
            ? 'โหมดไม่ต้อง Login (ทุกเครื่องใช้ร่วมกัน)'
            : null)
        }
        driveFileCount={driveFiles.length}
        activeSheetUrl={activeSheetUrl}
        isSigningInDrive={isSigningInDrive}
        isDriveBusy={isDriveBusy}
        isAdminLocked={isAdminLocked}
        onGoogleSignIn={() => void handleGoogleSignIn()}
        onSaveToDrive={handleSaveWorkspaceToDrive}
        onSignOutDrive={() => void handleSignOutDrive()}
        onClearWorkspace={() => handleDeleteAllSnapshots()}
      />

      {/* Main Content Area */}
      <div
        className={`flex-1 min-w-0 flex flex-col ${
          printReportPayload ? 'print:hidden' : ''
        }`}
      >
        {/* Top Bar Contract: Breadcrumb on left, 1-2 primary actions on right */}
        <header className="sticky top-0 z-30 h-16 clay-topbar px-4 lg:px-7 flex items-center justify-between gap-4 no-print">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              aria-label="เปิดเมนูนำทาง"
              className="lg:hidden p-2 -ml-1 text-[#25548A] hover:text-[#123B72] rounded-xl hover:bg-white/70"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="flex items-center gap-2 text-sm min-w-0 truncate">
              <span className="text-[#5681B3] hidden sm:inline whitespace-nowrap">
                ตรวจเวลาปฏิบัติงาน
              </span>
              <span className="text-sky-300 hidden sm:inline" aria-hidden="true">
                /
              </span>
              <h1 className="font-display font-semibold text-[#123866] truncate">
                {viewTitleMap[effectiveActiveView]}
              </h1>
              {activeDateInfo && effectiveActiveView === 'audit' && (
                <>
                  <span className="text-sky-300 hidden md:inline" aria-hidden="true">
                    ·
                  </span>
                  <span className="text-xs font-mono text-[#2372DF] font-semibold tabular-nums hidden md:inline whitespace-nowrap">
                    {activeDateInfo.thaiDateLabel}
                  </span>
                </>
              )}
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {workspaceBridgeEnabled && (
              <button
                type="button"
                onClick={() => void syncFromBridgeNow({ background: false, silentToast: false })}
                disabled={isDriveBusy}
                title="ดึงข้อมูลล่าสุดจาก Google Sheets ทันที"
                className="clay-btn-emerald inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                <RefreshCw
                  className={`w-3.5 h-3.5 ${isDriveBusy ? 'animate-spin' : ''}`}
                />
                <span className="hidden sm:inline">ซิงค์ล่าสุด</span>
              </button>
            )}
            {adminPinConfig.enabled && (
              <button
                type="button"
                onClick={() =>
                  isAdminLocked ? requestAdminUnlock() : handleLockAdmin()
                }
                title={
                  isAdminLocked
                    ? 'คลิกเพื่อกรอกรหัสแอดมิน เปิดเมนูการตั้งค่าและแนวทางระบบ'
                    : 'คลิกเพื่อล็อกและซ่อนเมนูแอดมิน'
                }
                className={`inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold whitespace-nowrap shrink-0 ${
                  isAdminLocked ? 'clay-btn-secondary' : 'clay-btn-soft'
                }`}
              >
                {isAdminLocked ? (
                  <>
                    <Lock className="w-3.5 h-3.5 text-amber-700" />
                    <span>แอดมิน</span>
                  </>
                ) : (
                  <>
                    <Unlock className="w-3.5 h-3.5 text-emerald-700" />
                    <span>ล็อกแอดมิน</span>
                  </>
                )}
              </button>
            )}

            {!isAdminLocked && (
              <button
                type="button"
                onClick={() => handleSelectView('setup')}
                className="clay-btn-yellow inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold whitespace-nowrap shrink-0"
              >
                <Upload className="w-3.5 h-3.5" />
                <span className="hidden sm:inline">อัปโหลดไฟล์ใหม่</span>
              </button>
            )}

            <button
              type="button"
              disabled={isDriveBusy || isSigningInDrive || (!matchResult && excelEmployees.length === 0)}
              onClick={() => {
                if (driveAccessToken) {
                  handleSaveWorkspaceToDrive();
                } else {
                  void handleGoogleSignIn();
                }
              }}
              className="clay-btn-emerald inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <Table2 className="w-3.5 h-3.5" />
              <span>
                {driveAccessToken
                  ? `บันทึกลง Google Sheets${activeDateInfo ? ` (${activeDateInfo.thaiDateLabel})` : ''}`
                  : 'เชื่อมต่อ Google เพื่อบันทึกลง Sheets'}
              </span>
            </button>
          </div>
        </header>

        {/* Workspace Viewport */}
        <main className="flex-1 p-4 lg:p-7 max-w-[1440px] w-full mx-auto space-y-5">
          {/* Error Banner */}
          {errorMessage && (
            <div
              role="alert"
              className="bg-rose-50 border border-rose-200 text-rose-800 rounded-xl px-4 py-3 text-xs flex items-center justify-between gap-4"
            >
              <span>{errorMessage}</span>
              <button
                type="button"
                onClick={() => setErrorMessage(null)}
                className="font-medium underline shrink-0"
              >
                ปิด
              </button>
            </div>
          )}

          {/* Daily Separated Date Navigator (Month + Week + Dropdown + Mini Calendar) on Audit View */}
          {!isLoading && matchResult && pdfResult && effectiveActiveView === 'audit' && (
            <AuditDateNavigator
              tabs={separatedDailyTabs}
              holidays={holidays}
              activeDateKey={activeDateInfo?.dateKey ?? null}
              activeThaiDateLabel={activeDateInfo?.thaiDateLabel || selectedDate}
              activeSummary={matchResult.summary}
              rules={rules}
              isBatchImporting={isBatchImporting}
              isAdminLocked={isAdminLocked}
              onSelectMorningSlot={handleSelectMorningSlot}
              onUpdateRules={handleUpdateRules}
              onBatchUploadPdfs={(files) => void handleBatchUploadPdfs(files)}
              onSelectTab={handleSelectDailyTab}
              onOpenSetup={() => handleSelectView('setup')}
              onSaveCurrentDay={handleSaveCurrentDay}
              onExportCsv={() =>
                exportAttendanceToCsv(
                  matchResult.records,
                  activeDateInfo?.thaiDateLabel || selectedDate,
                  rules.auditMode,
                  primaryMatchResult && secondaryMatchResult
                    ? {
                        rules,
                        primaryRecords: primaryMatchResult.records,
                        secondaryRecords: secondaryMatchResult.records,
                      }
                    : undefined
                )
              }
            />
          )}

          {/* Setup & File Upload View (Admin-only when Admin PIN lock is active) */}
          {effectiveActiveView === 'setup' ? (
            <SetupAndRulesPanel
              rules={rules}
              onUpdateRules={handleUpdateRules}
              holidays={holidays}
              onUpdateHolidays={handleUpdateHolidays}
              lateAlertConfig={lateAlertConfig}
              onUpdateLateAlertConfig={handleUpdateLateAlertConfig}
              adminPinEnabled={adminPinConfig.enabled}
              isAdminUnlocked={isAdminUnlocked}
              onRequestUnlock={() => requestAdminUnlock()}
              onLockAdmin={handleLockAdmin}
              onSetAdminPin={handleSetAdminPin}
              onDisableAdminPin={handleDisableAdminPin}
              onUploadExcel={(f) => void handleUploadExcel(f)}
              onUploadPdf={(f) => void handleUploadPdf(f)}
              onReloadSample={() => void loadSampleFiles(true)}
              excelFileName={excelFileName}
              pdfFileName={pdfFileName}
              summary={matchResult?.summary ?? null}
              isLoading={isLoading}
              driveSection={
                <GoogleDriveSyncCard
                  user={driveUser}
                  isConnected={Boolean(driveAccessToken)}
                  isBridgeMode={isWorkspaceBridgeToken(driveAccessToken)}
                  bridgeUnavailableReason={bridgeUnavailableReason}
                  isSigningIn={isSigningInDrive}
                  isDriveBusy={isDriveBusy}
                  driveFolderId={targetDriveFolderId}
                  driveFolderName={driveFolderName}
                  activeSheetId={activeDriveSheet?.id ?? null}
                  activeSheetName={activeDriveSheet?.name ?? null}
                  driveFiles={driveFiles}
                  hasLocalExcelBuffer={Boolean(excelBuffer)}
                  hasLocalPdfBuffer={Boolean(pdfBuffer)}
                  savedDaysCount={dailySnapshots.length}
                  autoPromptAfterUpload={autoPromptAfterUpload}
                  onToggleAutoPrompt={setAutoPromptAfterUpload}
                  onChangeFolderId={handleChangeDriveFolderId}
                  onSignIn={() => void handleGoogleSignIn()}
                  onSignOut={() => void handleSignOutDrive()}
                  onRefreshList={() => void handleRefreshDriveFiles()}
                  onSaveWorkspaceToDrive={handleSaveWorkspaceToDrive}
                  onLoadLatestFromDrive={() =>
                    driveAccessToken &&
                    void loadLatestFromDrive(driveAccessToken, driveFiles)
                  }
                  isAdminLocked={isAdminLocked}
                  onLoadSpecificFile={(file) =>
                    void handleLoadSpecificDriveFile(file)
                  }
                  onRequestDeleteFile={handleRequestDeleteDriveFile}
                  onRequestDeleteAllFiles={handleRequestDeleteAllDriveFiles}
                  onClearLocalCache={() => handleDeleteAllSnapshots()}
                />
              }
              rosterSection={
                <PersonnelRosterManager
                  employees={excelEmployees}
                  retiredEmployees={retiredEmployees}
                  isLocked={isAdminLocked}
                  onRequestUnlock={() => requestAdminUnlock()}
                  onAddEmployee={handleAddEmployee}
                  onUpdateEmployee={handleUpdateEmployee}
                  onRetireEmployee={handleRetireEmployee}
                  onRestoreRetiredEmployee={handleRestoreRetiredEmployee}
                  onDeleteRetiredPermanently={handleDeleteRetiredPermanently}
                />
              }
              backupSection={
                <SystemBackupRestoreCard
                  employeeCount={excelEmployees.length}
                  retiredCount={retiredEmployees.length}
                  savedDaysCount={dailySnapshots.length}
                  holidayCount={holidays.length}
                  morningStartPrimary={rules.morningStartPrimary}
                  morningStartSecondary={rules.morningStartSecondary}
                  isLocked={isAdminLocked}
                  onRequestUnlock={() => requestAdminUnlock()}
                  onDownloadBackup={handleDownloadSystemBackup}
                  onRestoreBackup={handleRestoreSystemBackup}
                />
              }
            />
          ) : effectiveActiveView === 'planned_leaves' ? (
            <PlannedLeavesPanel
              entries={plannedLeaves}
              roster={excelEmployees}
              holidays={holidays}
              driveConnected={Boolean(driveAccessToken)}
              isDriveBusy={isDriveBusy}
              onAddEntry={handleAddPlannedLeave}
              onUpdateEntry={handleUpdatePlannedLeave}
              onDeleteEntry={handleDeletePlannedLeave}
              onSyncToSheet={handleSyncPlannedLeavesToSheet}
              onOpenEmployeeProfile={(emp) => setProfileTarget(emp)}
            />
          ) : effectiveActiveView === 'audit_log' ? (
            <AuditLogPanel
              logs={auditLogs}
              actorName={auditActorName}
              googleUserDisplayName={driveUser?.displayName ?? null}
              onChangeActorName={handleChangeAuditActorName}
            />
          ) : isLoading || (isDriveBusy && dailySnapshots.length === 0) ? (
            <div className="space-y-4">
              {isDriveBusy && (
                <div className="clay-mint-card px-4 py-3 text-xs font-medium text-emerald-900 flex items-center gap-2.5">
                  <span className="w-2.5 h-2.5 rounded-full bg-emerald-500 animate-pulse shrink-0" />
                  <span>กำลังดึงข้อมูลล่าสุดจาก Google Sheets และ Google Drive...</span>
                </div>
              )}
              <div className="grid grid-cols-2 md:grid-cols-6 gap-3.5">
                {Array.from({ length: 6 }).map((_, i) => (
                  <div key={i} className="clay-subcard p-4 space-y-2 animate-pulse">
                    <div className="h-3 w-20 bg-sky-100 rounded-full" />
                    <div className="h-7 w-12 bg-sky-200/70 rounded-full" />
                    <div className="h-2.5 w-24 bg-sky-100/80 rounded-full" />
                  </div>
                ))}
              </div>
              <div className="clay-card p-5 space-y-3 animate-pulse">
                {Array.from({ length: 8 }).map((_, i) => (
                  <div key={i} className="h-10 bg-sky-100/70 rounded-xl" />
                ))}
              </div>
            </div>
          ) : !matchResult || !primaryMatchResult || !secondaryMatchResult || !pdfResult ? (
            <div className="clay-card p-10 text-center space-y-3">
              <p className="text-sm font-semibold text-[#123866]">
                ยังไม่มีข้อมูลผลการตรวจเวลาที่บันทึกไว้ในระบบ
              </p>
              <p className="text-xs text-[#547CA8]">
                {excelEmployees.length > 0
                  ? `มีทะเบียนบุคลากรพร้อมใช้งาน ${excelEmployees.length} คน — กรุณาอัปโหลดไฟล์รายงานเวลา PDF ใหม่ หรือโหลดไฟล์ตัวอย่าง`
                  : 'กรุณาอัปโหลดไฟล์รายชื่อ Excel/CSV และไฟล์รายงานเวลา PDF หรือโหลดชุดข้อมูลตัวอย่าง'}
              </p>
              <div className="pt-2 flex items-center justify-center gap-3 flex-wrap">
                <button
                  type="button"
                  onClick={() => void loadSampleFiles(true)}
                  className="clay-btn-primary px-4 py-2 text-xs font-semibold"
                >
                  โหลดไฟล์ตัวอย่าง
                </button>
                <button
                  type="button"
                  onClick={() => handleSelectView('setup')}
                  className="clay-btn-yellow px-4 py-2 text-xs font-semibold"
                >
                  อัปโหลดไฟล์เอง
                </button>
              </div>
            </div>
          ) : (
            <>
              {effectiveActiveView === 'dashboard' && (
                <DailyMonthlyDashboard
                  snapshots={evaluatedDailySnapshots}
                  primarySnapshots={primaryDailySnapshots}
                  secondarySnapshots={secondaryDailySnapshots}
                  holidays={holidays}
                  lateAlertConfig={lateAlertConfig}
                  isAdminLocked={isAdminLocked}
                  rules={rules}
                  onSelectMorningSlot={handleSelectMorningSlot}
                  auditMode={rules.auditMode}
                  activeDateKey={activeDateInfo?.dateKey ?? null}
                  masterExcelFileName={excelFileName}
                  masterEmployeeCount={excelEmployees.length}
                  isBatchImporting={isBatchImporting}
                  onBatchUploadPdfs={(files) => void handleBatchUploadPdfs(files)}
                  onOpenDaySnapshot={handleOpenDaySnapshot}
                  onDeleteDaySnapshot={handleDeleteDaySnapshot}
                  onDeleteAllSnapshots={handleDeleteAllSnapshots}
                  onSaveCurrentDay={handleSaveCurrentDay}
                  onPrintMonthlyReport={(args) =>
                    setPrintReportPayload({
                      kind: 'monthly',
                      periodTitle: args.periodTitle,
                      rules,
                      primarySnapshots: args.primarySnapshots,
                      primaryRollups: args.primaryRollups,
                      secondarySnapshots: args.secondarySnapshots,
                      secondaryRollups: args.secondaryRollups,
                      lateAlertConfig,
                    })
                  }
                  onOpenEmployeeProfile={(emp) => setProfileTarget(emp)}
                  onOpenSetup={() => handleSelectView('setup')}
                  canSaveCurrentDay={Boolean(matchResult && selectedDate)}
                  currentDayLabel={activeDateInfo?.thaiDateLabel ?? selectedDate}
                />
              )}

              {effectiveActiveView === 'audit' && (
                <>
                  <SummaryStrip
                    summary={matchResult.summary}
                    auditMode={rules.auditMode}
                    activeFilter={statusFilter}
                    onSelectFilter={setStatusFilter}
                  />

                  {/* Executive Daily Acknowledgement Briefing & Position Breakdown Card */}
                  <DailyBriefingCard
                    dateLabel={activeDateInfo?.thaiDateLabel || selectedDate}
                    rules={rules}
                    records={matchResult.records}
                    summary={matchResult.summary}
                    primarySummary={primaryMatchResult.summary}
                    secondarySummary={secondaryMatchResult.summary}
                    onSelectMorningSlot={handleSelectMorningSlot}
                    copiedBriefing={copiedBriefing}
                    copiedDualBriefing={copiedDualBriefing}
                    onCopyBriefing={() => void handleCopyBriefing()}
                    onCopyDualBriefing={() => void handleCopyDualBriefing()}
                    onExportDailyExcel={() =>
                      exportAttendanceToExcel(
                        matchResult.records,
                        matchResult.unmatchedPdf,
                        matchResult.summary,
                        activeDateInfo?.thaiDateLabel || selectedDate,
                        rules.auditMode,
                        {
                          rules,
                          primaryRecords: primaryMatchResult.records,
                          primarySummary: primaryMatchResult.summary,
                          secondaryRecords: secondaryMatchResult.records,
                          secondarySummary: secondaryMatchResult.summary,
                        }
                      )
                    }
                    onPrintDailyReport={() =>
                      setPrintReportPayload({
                        kind: 'daily',
                        dateLabel: activeDateInfo?.thaiDateLabel || selectedDate,
                        rules,
                        primaryRecords: primaryMatchResult.records,
                        primarySummary: primaryMatchResult.summary,
                        secondaryRecords: secondaryMatchResult.records,
                        secondarySummary: secondaryMatchResult.summary,
                      })
                    }
                    onFilterTableLate={() => setStatusFilter('late')}
                    onFilterTableMissingMorning={() =>
                      setStatusFilter('incomplete_scan')
                    }
                  />

                  {matchResult.summary.anomaliesCount > 0 && (
                    <div className="clay-amber-panel px-5 py-3.5 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-xs">
                      <div className="text-amber-900">
                        ตรวจพบ{' '}
                        <strong className="font-mono tabular-nums">
                          {matchResult.summary.anomaliesCount}
                        </strong>{' '}
                        รายการที่ควรตรวจสอบเพิ่มเติม (เลขตำแหน่งว่าง/ไม่ตรงกัน{' '}
                        {matchResult.summary.missingIdMatchedCount +
                          matchResult.summary.mismatchedIdCount}{' '}
                        · {rules.auditMode === 'morning' ? 'ไม่พบสแกนเช้า' : 'สแกนไม่ครบ'}{' '}
                        {matchResult.summary.incompleteScan} · พบเฉพาะใน PDF{' '}
                        {matchResult.summary.pdfOnlyCount})
                      </div>
                      <button
                        type="button"
                        onClick={() => setActiveView('anomalies')}
                        className="font-semibold text-amber-900 hover:underline whitespace-nowrap shrink-0 text-left"
                      >
                        เปิดหน้าตรวจสอบรายการผิดปกติ →
                      </button>
                    </div>
                  )}

                  {plannedLeaveScanConflicts.length > 0 && (
                    <div className="clay-yellow-card px-5 py-3.5 text-xs text-[#6B4308] space-y-1">
                      <div className="font-semibold text-[#5C3906]">
                        พบผู้ลงทะเบียนลาล่วงหน้าแต่วันนี้มาสแกนเข้างานจริง ({plannedLeaveScanConflicts.length} คน) — ระบบยึดเวลาสแกนจริงเป็นหลัก:
                      </div>
                      <div className="text-[11px] leading-relaxed">
                        {plannedLeaveScanConflicts
                          .map(
                            (c) =>
                              `${c.employeeName} (สแกน ${c.firstTime} น. · แผน: ${c.plannedReason})`
                          )
                          .join(' · ')}
                      </div>
                    </div>
                  )}

                  <AttendanceTable
                    records={matchResult.records}
                    auditMode={rules.auditMode}
                    hasEveningData={matchResult.summary.hasEveningData}
                    statusFilter={statusFilter}
                    onStatusFilterChange={setStatusFilter}
                    employmentTypes={employmentTypes}
                    onConfirmId={handleConfirmId}
                    onUpdateRemark={handleUpdateRemark}
                    onOpenBatchLeave={(rec) => setBatchLeaveTarget(rec)}
                    onOpenEmployeeProfile={(emp) => setProfileTarget(emp)}
                  />
                </>
              )}

              {effectiveActiveView === 'pdf_names' && (
                <PdfNamesPanel
                  pdfResult={pdfResult}
                  excelEmployees={excelEmployees}
                  selectedDate={selectedDate}
                  extractionMode={pdfExtractionMode}
                  isRunningAiOcr={isRunningAiOcr}
                  onRunAiOcr={() => void handleRunAiOcr()}
                />
              )}

              {effectiveActiveView === 'anomalies' && (
                <AnomaliesPanel
                  records={matchResult.records}
                  unmatchedPdf={matchResult.unmatchedPdf}
                  crossPageFixedCount={pdfResult.crossPageFixedCount}
                  onConfirmId={handleConfirmId}
                  onConfirmAllSuggested={handleConfirmAllSuggested}
                  onUpdateRemark={handleUpdateRemark}
                />
              )}

              {effectiveActiveView === 'architecture' && !isAdminLocked && (
                <SystemBlueprintPanel
                  summary={matchResult.summary}
                  crossPageFixedCount={pdfResult.crossPageFixedCount}
                  onGoToAudit={() => setActiveView('audit')}
                />
              )}
            </>
          )}
        </main>
      </div>

      {/* Explicit Confirmation Modal for all Google Drive Write/Overwrite/Delete Operations */}
      <DriveConfirmModal
        open={Boolean(confirmModal)}
        title={confirmModal?.title ?? ''}
        description={confirmModal?.description ?? ''}
        details={confirmModal?.details}
        confirmLabel={confirmModal?.confirmLabel ?? 'ยืนยัน'}
        variant={confirmModal?.variant ?? 'primary'}
        isBusy={isDriveBusy}
        onConfirm={() => {
          if (confirmModal) void confirmModal.onConfirm();
        }}
        onCancel={() => {
          if (!isDriveBusy) setConfirmModal(null);
        }}
      />

      {/* Feature 1: Multi-Day Batch Leave / Official Duty Modal */}
      <BatchLeaveModal
        open={Boolean(batchLeaveTarget)}
        employeeKey={batchLeaveTarget?.key ?? ''}
        employeeName={batchLeaveTarget?.employee.fullName ?? ''}
        employeeSubtitle={
          batchLeaveTarget
            ? `${batchLeaveTarget.employee.positionTitle} · ${batchLeaveTarget.employee.employmentType}`
            : undefined
        }
        initialReason={batchLeaveTarget?.remark || 'ลาพักผ่อน'}
        initialDateKey={activeDateInfo?.dateKey ?? null}
        availableDates={separatedDailyTabs.map((t) => ({
          dateKey: t.dateKey,
          thaiDateLabel: t.thaiDateLabel,
        }))}
        onApply={handleApplyBatchLeave}
        onClose={() => setBatchLeaveTarget(null)}
      />

      {/* Feature 5: Admin PIN Unlock Modal */}
      <AdminPinModal
        open={pinModalOpen}
        onVerifyPin={(pin) => verifyAdminPin(pin, adminPinConfig.pinHash)}
        onUnlocked={() => {
          setIsAdminUnlocked(true);
          setPinModalOpen(false);
          showToast(
            'ปลดล็อกสิทธิ์แอดมินแล้ว — แสดงเมนู "การตั้งค่าและแนวทางระบบ" ในแถบด้านซ้าย'
          );
          if (pendingProtectedAction) {
            const action = pendingProtectedAction;
            setPendingProtectedAction(null);
            action();
          }
        }}
        onCancel={() => {
          setPinModalOpen(false);
          setPendingProtectedAction(null);
        }}
      />

      {/* Feature 3: Print-Ready A4 Executive Report Modal */}
      <ExecutivePrintReportModal
        payload={printReportPayload}
        onClose={() => setPrintReportPayload(null)}
      />

      {/* Individual Attendance History Profile & A4 PDF Export Modal */}
      <IndividualAttendanceProfileModal
        target={profileTarget}
        primarySnapshots={primaryDailySnapshots}
        secondarySnapshots={secondaryDailySnapshots}
        rules={rules}
        lateAlertConfig={lateAlertConfig}
        onClose={() => setProfileTarget(null)}
      />

      {/* Floating Quick-Sync Bar whenever remarks/leaves are edited */}
      {pendingSheetChanges.length > 0 && !confirmModal && !printReportPayload && (
        <div
          role="region"
          aria-label="อัปเดตการแก้ไขลง Google Sheets"
          className="fixed bottom-5 left-1/2 -translate-x-1/2 z-40 max-w-[94vw] clay-card border-2 border-[#7DB7F8] px-4 py-2.5 flex flex-wrap items-center gap-3 shadow-2xl no-print"
        >
          <div className="text-xs font-medium text-[#123866]">
            มีการแก้ไขเหตุผล/การลา{' '}
            <strong className="font-mono text-[#1D6FEB] tabular-nums">
              {pendingSheetChanges.length}
            </strong>{' '}
            รายการที่ยังไม่อัปเดตขึ้น Google Sheets
          </div>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={handleSyncPendingChangesToSheet}
              disabled={isDriveBusy}
              className="clay-btn-primary inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold disabled:opacity-60 cursor-pointer"
            >
              <CloudUpload className="w-3.5 h-3.5" />
              <span>อัปเดตลง Google Sheets ทันที</span>
            </button>
            <button
              type="button"
              onClick={() => setPendingSheetChanges([])}
              title="ซ่อนแถบนี้ชั่วคราว"
              aria-label="ซ่อนแถบนี้ชั่วคราว"
              className="p-1.5 rounded-xl text-[#4C7098] hover:bg-sky-100 cursor-pointer"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>
      )}

      {/* Transient Feedback Toast */}
      {toastMessage && (
        <div
          role="status"
          className="fixed bottom-5 right-5 z-50 clay-btn-primary text-xs font-semibold px-4 py-2.5 no-print"
        >
          {toastMessage}
        </div>
      )}
    </div>
  );
}
