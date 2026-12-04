import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  CalendarDays,
  CheckCircle2,
  FileDown,
  FolderUp,
  Menu,
  Table2,
  Upload,
} from 'lucide-react';
import type {
  AttendanceRules,
  ExcelEmployee,
  PdfEmployee,
  PdfParseResult,
} from './types/attendance';
import { parseExcelBuffer } from './utils/excelParser';
import { parseAttendancePdf } from './utils/pdfParser';
import { normalizeThaiName } from './utils/thaiPdfDecoder';
import { DEFAULT_RULES, matchAttendanceData } from './utils/matcher';
import {
  buildDailyMorningBriefingText,
  exportAttendanceToCsv,
  exportAttendanceToExcel,
} from './utils/exporter';
import type { User } from 'firebase/auth';
import {
  buildDailySnapshot,
  deleteDailySnapshot,
  loadDailyArchive,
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
  const quickMultiPdfRef = useRef<HTMLInputElement>(null);

  const [excelEmployees, setExcelEmployees] = useState<ExcelEmployee[]>([]);
  const [excelBuffer, setExcelBuffer] = useState<ArrayBuffer | null>(null);
  const [excelMimeType, setExcelMimeType] = useState<string>('text/csv');
  const [pdfResult, setPdfResult] = useState<PdfParseResult | null>(null);
  const [pdfBuffer, setPdfBuffer] = useState<ArrayBuffer | null>(null);
  const [pdfExtractionMode, setPdfExtractionMode] = useState<'decoder' | 'gemini'>('decoder');
  const [isRunningAiOcr, setIsRunningAiOcr] = useState(false);
  const [isBatchImporting, setIsBatchImporting] = useState(false);

  const [excelFileName, setExcelFileName] = useState('รายชื่อบุคลากร.csv');
  const [pdfFileName, setPdfFileName] = useState('013_30.11.2569.pdf');

  const [selectedDate, setSelectedDate] = useState('');
  const [rules, setRules] = useState<AttendanceRules>(DEFAULT_RULES);
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');

  const [confirmedIds, setConfirmedIds] = useState<Record<string, string>>({});
  const [remarks, setRemarks] = useState<Record<string, string>>({});

  const [dailySnapshots, setDailySnapshots] = useState<DailyAuditSnapshot[]>(() =>
    loadDailyArchive()
  );

  // Google Drive Auth & Sync State (OAuth access token kept strictly in memory)
  const [driveUser, setDriveUser] = useState<User | null>(null);
  const [driveAccessToken, setDriveAccessToken] = useState<string | null>(null);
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

  const loadSampleFiles = useCallback(async () => {
    setIsLoading(true);
    setErrorMessage(null);
    try {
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
      const parsedPdf = await parseAttendancePdf(pdfBuf);
      const firstDate = parsedPdf.availableDates[0] ?? '';

      setExcelEmployees(parsedExcel);
      setExcelBuffer(excelBuf);
      setExcelMimeType('text/csv');
      setPdfResult(parsedPdf);
      setPdfBuffer(pdfBuf);
      setPdfExtractionMode('decoder');
      setExcelFileName('รายชื่อบุคลากร_ตัวอย่าง.csv');
      setPdfFileName('013_30.11.2569.pdf');
      setSelectedDate(firstDate);
      setConfirmedIds({});
      setRemarks({});

      // Ensure the real attached sample date (30/11/2569) is synced in the daily archive using current morning rules
      setDailySnapshots((prev) => {
        const { dateKey } = normalizeDateKey(firstDate);
        const existing = prev.find((d) => d.dateKey === dateKey);
        const preservedRemarks: Record<string, string> = {};
        if (existing) {
          for (const rec of existing.records) {
            if (rec.remark) preservedRemarks[rec.key] = rec.remark;
          }
        }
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
    void loadSampleFiles();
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
        setDriveAccessToken(null);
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

  const openSaveConfirmation = useCallback(
    (params: {
      driveItems: PendingDriveUploadItem[];
      sheetSync?: PendingSheetSyncSpec;
      title: string;
      description: string;
    }) => {
      const { driveItems, sheetSync, title, description } = params;
      if (!driveAccessToken) {
        setErrorMessage('กรุณาเชื่อมต่อ Google Drive ก่อนบันทึกข้อมูล');
        return;
      }
      if (driveItems.length === 0 && !sheetSync) {
        showToast('ยังไม่มีข้อมูลที่พร้อมบันทึกลง Google Drive / Google Sheets');
        return;
      }

      const details: string[] = driveItems.map((item) => {
        const existing = driveFiles.find(
          (f) => f.role === item.role && f.name === item.fileName
        );
        return existing
          ? `เก็บไฟล์ลง Drive (เขียนทับไฟล์เดิม): ${item.fileName} (${item.label})`
          : `เก็บไฟล์ลง Drive (สร้างไฟล์ใหม่): ${item.fileName} (${item.label})`;
      });

      if (sheetSync) {
        details.push(
          activeDriveSheet
            ? `อัปเดตข้อมูลลง Google Sheets: ${activeDriveSheet.name} (${sheetSync.summaryLabel})`
            : `สร้าง Google Sheets แทน Excel: ${DEFAULT_SHEET_TITLE} (${sheetSync.summaryLabel})`
        );
      }

      const activeFolderLabel = driveFolderName || DRIVE_APP_FOLDER_NAME;

      setConfirmModal({
        title,
        description,
        details,
        confirmLabel: sheetSync
          ? 'ยืนยันเก็บไฟล์และบันทึกลง Google Sheets'
          : 'ยืนยันบันทึกลง Google Drive',
        variant: 'primary',
        onConfirm: async () => {
          setIsDriveBusy(true);
          setErrorMessage(null);
          try {
            const folderId = await ensureAppFolder(
              driveAccessToken,
              targetDriveFolderId
            );
            const currentList = await listDriveAppFiles(
              driveAccessToken,
              folderId
            );
            setDriveFolderName(currentList.folder.name);
            const latestExisting = currentList.files;

            // 1. Store uploaded raw file(s) in the designated Google Drive folder
            for (const item of driveItems) {
              const existing = latestExisting.find(
                (f) => f.role === item.role && f.name === item.fileName
              );
              await uploadFileToDrive({
                accessToken: driveAccessToken,
                folderId,
                fileName: item.fileName,
                mimeType: item.mimeType,
                data: item.data,
                role: item.role,
                existingFileId: existing?.id,
              });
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
                accessToken: driveAccessToken,
                folderId,
                existingSpreadsheetId: existingSheet?.id,
                spreadsheetTitle: existingSheet?.name || DEFAULT_SHEET_TITLE,
                roster: sheetSync.roster,
                snapshots: sheetSync.snapshots,
                includeDailyTabsForDateKeys:
                  sheetSync.includeDailyTabsForDateKeys,
              });
              sheetTitleSaved = syncRes.spreadsheetTitle;
            }

            const refreshed = await listDriveAppFiles(
              driveAccessToken,
              folderId
            );
            setDriveFolderName(refreshed.folder.name);
            setDriveFiles(refreshed.files);
            setConfirmModal(null);

            const folderLabel = refreshed.folder.name || activeFolderLabel;
            if (sheetTitleSaved && driveItems.length > 0) {
              showToast(
                `เก็บไฟล์ ${driveItems.length} รายการลง Drive "${folderLabel}" และบันทึกข้อมูลลง Google Sheets "${sheetTitleSaved}" สำเร็จแล้ว`
              );
            } else if (sheetTitleSaved) {
              showToast(
                `บันทึกข้อมูลลง Google Sheets "${sheetTitleSaved}" ในโฟลเดอร์ "${folderLabel}" สำเร็จแล้ว`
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
      showToast,
      targetDriveFolderId,
    ]
  );

  const loadLatestFromDrive = useCallback(
    async (
      token: string,
      files: SavedDriveFile[],
      options: { silentIfEmpty?: boolean } = {}
    ) => {
      const latestSheet =
        files.find(
          (f) => f.role === 'google_sheet' && f.name === DEFAULT_SHEET_TITLE
        ) ?? files.find((f) => f.role === 'google_sheet');
      const latestArchive = files.find((f) => f.role === 'daily_archive');
      const latestExcel = files.find((f) => f.role === 'master_excel');
      const latestPdf = files.find((f) => f.role === 'attendance_pdf');

      if (!latestSheet && !latestArchive && !latestExcel && !latestPdf) {
        if (!options.silentIfEmpty) {
          showToast('ยังไม่พบข้อมูลหรือไฟล์ที่บันทึกไว้ในโฟลเดอร์นี้');
        }
        return;
      }

      setIsDriveBusy(true);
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
            restoredParts.push(
              `รายชื่อจาก Google Sheets (${sheetData.roster.length} คน)`
            );
          }
          if (sheetData.snapshots.length > 0) {
            setDailySnapshots((prev) =>
              mergeDailySnapshots(prev, sheetData.snapshots)
            );
            restoredParts.push(
              `บันทึกเวลาจาก Sheets (${sheetData.snapshots.length} วัน)`
            );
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
                const preservedRemarks: Record<string, string> = {};
                if (existing) {
                  for (const rec of existing.records) {
                    if (rec.remark) preservedRemarks[rec.key] = rec.remark;
                  }
                }
                const matched = matchAttendanceData(
                  activeRoster,
                  parsedPdf,
                  d,
                  rules,
                  {},
                  preservedRemarks
                );
                const snap = buildDailySnapshot(
                  d,
                  latestPdf.name,
                  parsedPdf.employees.length,
                  matched.records
                );
                next = upsertDailySnapshot(next, snap);
              }
              return next;
            });
          }

          restoredParts.push(`ไฟล์เวลา ${latestPdf.name}`);
        }

        if (restoredParts.length > 0) {
          showToast(
            `โหลดข้อมูลจาก Google Sheets / Drive สำเร็จ (${restoredParts.join(', ')})`
          );
        }
      } catch (err) {
        handleDriveError(err, 'ไม่สามารถโหลดข้อมูลจาก Google Sheets / Drive ได้');
      } finally {
        setIsDriveBusy(false);
      }
    },
    [excelEmployees, handleDriveError, rules, showToast]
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
  }, [handleDriveError, loadLatestFromDrive, showToast, targetDriveFolderId]);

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
        showToast(
          `อัปเดตรายการไฟล์ในโฟลเดอร์ "${folder.name}" แล้ว (${files.length} ไฟล์)`
        );
      } catch (err) {
        handleDriveError(err, 'ไม่สามารถดึงรายการไฟล์จาก Google Drive ได้');
      } finally {
        setIsDriveBusy(false);
      }
    },
    [driveAccessToken, handleDriveError, showToast, targetDriveFolderId]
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
      setDriveAccessToken(null);
      setDriveFolderName(null);
      setDriveFiles([]);
      showToast('ออกจากระบบ Google Drive เรียบร้อยแล้ว');
    }
  }, [showToast]);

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
    if (pdfBuffer && pdfFileName) {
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
            loadedParts.push(`รายชื่อ ${sheetData.roster.length} คน`);
          }
          if (sheetData.snapshots.length > 0) {
            setDailySnapshots((prev) =>
              mergeDailySnapshots(prev, sheetData.snapshots)
            );
            loadedParts.push(`ข้อมูลรายวัน ${sheetData.snapshots.length} วัน`);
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
                const matched = matchAttendanceData(
                  excelEmployees,
                  parsed,
                  d,
                  rules,
                  confirmedIds,
                  {}
                );
                const snap = buildDailySnapshot(
                  d,
                  file.name,
                  parsed.employees.length,
                  matched.records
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
      rules,
      showToast,
    ]
  );

  const handleRequestDeleteDriveFile = useCallback(
    (file: SavedDriveFile) => {
      if (!driveAccessToken) return;
      setConfirmModal({
        title: 'ยืนยันการลบไฟล์ออกจาก Google Drive',
        description:
          'การลบไฟล์นี้จะลบไฟล์ออกจาก Google Drive ของคุณทันที และไม่สามารถกู้คืนได้จากแอปนี้',
        details: [`ลบไฟล์ถาวร: ${file.name}`],
        confirmLabel: 'ยืนยันลบไฟล์',
        variant: 'danger',
        onConfirm: async () => {
          setIsDriveBusy(true);
          setErrorMessage(null);
          try {
            await deleteDriveFile(driveAccessToken, file.id);
            setDriveFiles((prev) => prev.filter((f) => f.id !== file.id));
            setConfirmModal(null);
            showToast(`ลบไฟล์ "${file.name}" ออกจาก Google Drive แล้ว`);
          } catch (err) {
            setConfirmModal(null);
            handleDriveError(err, 'ไม่สามารถลบไฟล์ออกจาก Google Drive ได้');
          } finally {
            setIsDriveBusy(false);
          }
        },
      });
    },
    [driveAccessToken, handleDriveError, showToast]
  );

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
        setConfirmedIds({});
        saveMasterRosterToStorage(file.name, parsed);
        showToast(`อัปเดตทะเบียนรายชื่อหลักสำเร็จ (${parsed.length} รายการ)`);

        if (driveAccessToken && autoPromptAfterUpload) {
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
      driveAccessToken,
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
        setSelectedDate(firstDate);
        setRemarks({});

        // Auto-save all dates present in the uploaded PDF into the daily archive
        let updatedArchive = dailySnapshots;
        const uploadedDateKeys: string[] = [];
        if (excelEmployees.length > 0 && parsed.availableDates.length > 0) {
          for (const d of parsed.availableDates) {
            const matched = matchAttendanceData(
              excelEmployees,
              parsed,
              d,
              rules,
              confirmedIds,
              {}
            );
            const snap = buildDailySnapshot(
              d,
              file.name,
              parsed.employees.length,
              matched.records
            );
            uploadedDateKeys.push(snap.dateKey);
            updatedArchive = upsertDailySnapshot(updatedArchive, snap);
          }
          setDailySnapshots(updatedArchive);
        }

        showToast(
          `อ่านไฟล์ PDF สำเร็จ (${parsed.employees.length} รายชื่อ, ${parsed.availableDates.length} วันทำการ)`
        );

        if (driveAccessToken && autoPromptAfterUpload) {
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
            sheetSync: {
              roster: excelEmployees,
              snapshots: updatedArchive,
              includeDailyTabsForDateKeys: uploadedDateKeys,
              summaryLabel: `บันทึกผลตรวจเวลา ${parsed.availableDates.length} วัน (สะสม ${updatedArchive.length} วัน)`,
            },
            title: 'เก็บไฟล์ PDF ลง Drive และบันทึกข้อมูลลง Google Sheets หรือไม่?',
            description: `ระบบจะเก็บไฟล์ "${file.name}" ลงในโฟลเดอร์ "${driveFolderName || targetDriveFolderId}" และบันทึกตารางผลตรวจเวลาลง Google Sheets แทนไฟล์ Excel`,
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
      driveAccessToken,
      driveFolderName,
      excelEmployees,
      openSaveConfirmation,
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
      let latestPdf: PdfParseResult | null = null;
      let latestBuffer: ArrayBuffer | null = null;
      let latestFileName = '';
      const uploadedPdfs: Array<{ fileName: string; data: ArrayBuffer }> = [];
      const uploadedDateKeys: string[] = [];

      try {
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
            const matched = matchAttendanceData(
              excelEmployees,
              parsed,
              d,
              rules,
              confirmedIds,
              {}
            );
            const snap = buildDailySnapshot(
              d,
              file.name,
              parsed.employees.length,
              matched.records
            );
            uploadedDateKeys.push(snap.dateKey);
            updatedArchive = upsertDailySnapshot(updatedArchive, snap);
            importedDays++;
          }
        }

        setDailySnapshots(updatedArchive);

        if (latestPdf && latestBuffer) {
          setPdfResult(latestPdf);
          setPdfBuffer(latestBuffer);
          setPdfFileName(latestFileName);
          setPdfExtractionMode('decoder');
          setSelectedDate(latestPdf.availableDates[0] ?? '');
          setRemarks({});
        }

        showToast(
          `นำเข้าและบันทึกข้อมูลลงคลังรายเดือนสำเร็จ ${importedDays} วันทำการ`
        );

        if (driveAccessToken && autoPromptAfterUpload && uploadedPdfs.length > 0) {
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
              includeDailyTabsForDateKeys: uploadedDateKeys,
              summaryLabel: `บันทึกผลตรวจเวลา ${importedDays} วัน (สะสม ${updatedArchive.length} วัน)`,
            },
            title: 'เก็บไฟล์ PDF ลง Drive และบันทึกข้อมูลลง Google Sheets หรือไม่?',
            description: `ระบบจะเก็บไฟล์ PDF ทั้ง ${uploadedPdfs.length} ไฟล์ลงในโฟลเดอร์ "${driveFolderName || targetDriveFolderId}" และบันทึกตารางผลตรวจเวลาลง Google Sheets แทนไฟล์ Excel`,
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
      driveAccessToken,
      driveFolderName,
      excelEmployees,
      openSaveConfirmation,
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

  const matchResult = useMemo(() => {
    if (!pdfResult || excelEmployees.length === 0) return null;
    return matchAttendanceData(
      excelEmployees,
      pdfResult,
      selectedDate,
      rules,
      confirmedIds,
      remarks
    );
  }, [excelEmployees, pdfResult, selectedDate, rules, confirmedIds, remarks]);

  const activeDateInfo = useMemo(
    () => (selectedDate ? normalizeDateKey(selectedDate) : null),
    [selectedDate]
  );

  const handleSaveCurrentDay = useCallback(() => {
    if (!matchResult || !pdfResult || !selectedDate) return;
    const snap = buildDailySnapshot(
      selectedDate,
      pdfFileName,
      pdfResult.employees.length,
      matchResult.records
    );
    setDailySnapshots((prev) => upsertDailySnapshot(prev, snap));
    showToast(
      `บันทึกยอดประจำวันที่ ${snap.thaiDateLabel} ลงคลังรายเดือนเรียบร้อยแล้ว`
    );
  }, [matchResult, pdfFileName, pdfResult, selectedDate, showToast]);

  const handleOpenDaySnapshot = useCallback(
    (snapshot: DailyAuditSnapshot) => {
      // Restore saved remarks for that date and load its records into the audit view
      const restoredRemarks: Record<string, string> = {};
      const syntheticEmployees: PdfEmployee[] = [];
      for (const rec of snapshot.records) {
        if (rec.remark) restoredRemarks[rec.key] = rec.remark;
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
      setRemarks(restoredRemarks);
      setStatusFilter('all');
      setActiveView('audit');
    },
    [pdfResult]
  );

  const handleDeleteDaySnapshot = useCallback(
    (dateKey: string) => {
      setDailySnapshots((prev) => deleteDailySnapshot(prev, dateKey));
      showToast('ลบข้อมูลวันที่เลือกออกจากคลังประวัติแล้ว');
    },
    [showToast]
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

  const handleUpdateRemark = useCallback((recordKey: string, remark: string) => {
    setRemarks((prev) => ({ ...prev, [recordKey]: remark }));
  }, []);

  // Always re-evaluate saved daily snapshots against the active rules and current master roster
  const evaluatedDailySnapshots = useMemo(
    () =>
      dailySnapshots.map((snap) =>
        reevaluateDailySnapshot(snap, rules, excelEmployees)
      ),
    [dailySnapshots, rules, excelEmployees]
  );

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
        if (tab.snapshot) {
          const restored: Record<string, string> = {};
          for (const rec of tab.snapshot.records) {
            if (rec.remark) restored[rec.key] = rec.remark;
          }
          setRemarks(restored);
        } else {
          setRemarks({});
        }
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
      showToast(`คัดลอกสรุปแจ้งรับทราบประจำวันที่ ${dateLabel} แล้ว`);
      window.setTimeout(() => setCopiedBriefing(false), 2400);
    } catch {
      showToast('ไม่สามารถคัดลอกอัตโนมัติได้ กรุณาลองใหม่อีกครั้ง');
    }
  }, [activeDateInfo, matchResult, rules, selectedDate, showToast]);

  const viewTitleMap: Record<AppView, string> = {
    dashboard: 'แดชบอร์ดปฏิบัติงานรายวันและสะสมรายเดือน',
    audit:
      rules.auditMode === 'morning'
        ? 'ตรวจสอบเวลาเข้างานตอนเช้า (แยกรายวัน)'
        : 'ตารางตรวจสอบเวลารายวัน (ครบวัน)',
    pdf_names: 'รายชื่อ-นามสกุลที่อ่านได้จากไฟล์ PDF',
    anomalies: 'รายการผิดปกติและต้องตรวจสอบ',
    setup: 'นำเข้าไฟล์และตั้งค่าเกณฑ์เวลา',
    architecture: 'แนวทางการพัฒนาระบบดำเนินการ',
  };

  return (
    <div className="min-h-screen flex text-[#143254]">
      <Sidebar
        activeView={activeView}
        onSelectView={setActiveView}
        anomalyCount={matchResult?.summary.anomaliesCount ?? 0}
        savedDaysCount={dailySnapshots.length}
        excelFileName={excelFileName}
        pdfFileName={pdfFileName}
        reportDateRange={pdfResult?.dateRange ?? ''}
        totalExcel={excelEmployees.length}
        totalPdf={pdfResult?.employees.length ?? 0}
        mobileOpen={mobileMenuOpen}
        onCloseMobile={() => setMobileMenuOpen(false)}
        driveConnected={Boolean(driveAccessToken)}
        driveUserName={driveUser?.displayName ?? null}
        driveUserEmail={driveUser?.email ?? null}
        driveFileCount={driveFiles.length}
        activeSheetUrl={activeSheetUrl}
        isSigningInDrive={isSigningInDrive}
        isDriveBusy={isDriveBusy}
        onGoogleSignIn={() => void handleGoogleSignIn()}
        onSaveToDrive={handleSaveWorkspaceToDrive}
        onSignOutDrive={() => void handleSignOutDrive()}
      />

      {/* Main Content Area */}
      <div className="flex-1 min-w-0 flex flex-col">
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
                {viewTitleMap[activeView]}
              </h1>
              {activeDateInfo && activeView === 'audit' && (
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

          <div className="flex items-center gap-2.5 shrink-0">
            <button
              type="button"
              onClick={() => setActiveView('setup')}
              className="clay-btn-yellow inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold whitespace-nowrap shrink-0"
            >
              <Upload className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">อัปโหลดไฟล์ใหม่</span>
            </button>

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

          {/* Daily Separated Date Selector Strip + Quick Multi-PDF Import on Audit View */}
          {!isLoading && matchResult && pdfResult && activeView === 'audit' && (
            <section
              aria-label="เลือกดูข้อมูลแยกรายวัน"
              className="clay-card p-5 space-y-3.5"
            >
              <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-3">
                <div className="flex items-center gap-2 text-xs">
                  <CalendarDays className="w-4 h-4 text-[#237CF0] shrink-0" />
                  <span className="font-display font-semibold text-[#123866]">
                    ข้อมูลแยกรายวัน ({separatedDailyTabs.length} วันทำการ)
                  </span>
                  <span className="text-sky-300 hidden sm:inline">·</span>
                  <span className="text-[#547CA8] hidden sm:inline">
                    คลิกเลือกแต่ละวันเพื่อตรวจสอบและออกรายงานแยกวันทันที
                  </span>
                </div>

                <div className="flex items-center gap-2.5 flex-wrap">
                  {/* Quick Audit Mode Segmented Switch */}
                  <div className="inline-flex items-center gap-1 p-1 clay-track">
                    <button
                      type="button"
                      onClick={() => setRules((r) => ({ ...r, auditMode: 'morning' }))}
                      className={`px-3 py-1 text-xs font-medium transition-all whitespace-nowrap ${
                        rules.auditMode === 'morning'
                          ? 'clay-tab-active font-semibold'
                          : 'text-[#426A99] hover:text-[#154A9B]'
                      }`}
                    >
                      ตรวจเวลาตอนเช้า
                    </button>
                    <button
                      type="button"
                      onClick={() => setRules((r) => ({ ...r, auditMode: 'full_day' }))}
                      className={`px-3 py-1 text-xs font-medium transition-all whitespace-nowrap ${
                        rules.auditMode === 'full_day'
                          ? 'clay-tab-active font-semibold'
                          : 'text-[#426A99] hover:text-[#154A9B]'
                      }`}
                    >
                      ตรวจครบวัน
                    </button>
                  </div>

                  <label
                    className={`clay-btn-emerald inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold whitespace-nowrap shrink-0 cursor-pointer select-none ${
                      isBatchImporting ? 'opacity-60 pointer-events-none' : ''
                    }`}
                  >
                    <input
                      ref={quickMultiPdfRef}
                      type="file"
                      accept=".pdf,application/pdf"
                      multiple
                      disabled={isBatchImporting}
                      className="sr-only"
                      onChange={(e) => {
                        if (e.target.files && e.target.files.length > 0) {
                          void handleBatchUploadPdfs(e.target.files);
                        }
                        e.target.value = '';
                      }}
                    />
                    <FolderUp className="w-3.5 h-3.5" />
                    <span>
                      {isBatchImporting ? 'กำลังนำเข้า...' : '+ เพิ่มไฟล์ PDF วันอื่น'}
                    </span>
                  </label>
                </div>
              </div>

              {/* Individual Day Tabs */}
              <div className="flex items-center gap-2.5 overflow-x-auto pb-1 pt-0.5">
                {separatedDailyTabs.map((tab) => {
                  const isActive = activeDateInfo?.dateKey === tab.dateKey;
                  const lateNum = isActive
                    ? matchResult.summary.late
                    : tab.snapshot?.late ?? 0;
                  const missingMorningNum = isActive
                    ? matchResult.summary.incompleteScan
                    : tab.snapshot?.incompleteScan ?? 0;
                  const blankTimeNum = isActive
                    ? matchResult.summary.noScan
                    : tab.snapshot?.noScan ?? 0;

                  return (
                    <button
                      key={tab.dateKey}
                      type="button"
                      title="ไม่มีสแกนเช้า = พบเฉพาะเวลาบ่าย/เย็น · ช่องเวลาว่าง = มีชื่อใน PDF แต่ไม่มีเวลาสแกน (ลา/ไปราชการ/ลืมสแกน)"
                      onClick={() => handleSelectDailyTab(tab)}
                      className={`text-left px-4 py-2.5 whitespace-nowrap shrink-0 ${
                        isActive
                          ? 'clay-subcard-active text-[#123866]'
                          : 'clay-subcard text-[#385E8A]'
                      }`}
                    >
                      <div className="flex items-center gap-2">
                        <span className="font-mono text-xs font-semibold tabular-nums">
                          {tab.thaiDateLabel}
                        </span>
                        {isActive && (
                          <span className="text-[10px] font-semibold text-emerald-800 bg-[#C7F9DC] px-2 py-0.5 rounded-lg">
                            กำลังแสดงผล
                          </span>
                        )}
                      </div>
                      <div className="mt-0.5 text-[11px] font-mono tabular-nums text-[#5A80AA]">
                        <span className={lateNum > 0 ? 'text-amber-600 font-semibold' : ''}>
                          สาย {lateNum}
                        </span>
                        <span className="mx-1.5 text-sky-300">·</span>
                        <span
                          className={
                            missingMorningNum > 0 ? 'text-orange-600 font-semibold' : ''
                          }
                        >
                          {rules.auditMode === 'morning'
                            ? 'ไม่มีสแกนเช้า'
                            : 'สแกนไม่ครบ'}{' '}
                          {missingMorningNum}
                        </span>
                        <span className="mx-1.5 text-sky-300">·</span>
                        <span
                          className={blankTimeNum > 0 ? 'text-rose-600 font-semibold' : ''}
                        >
                          ช่องเวลาว่าง {blankTimeNum}
                        </span>
                      </div>
                    </button>
                  );
                })}
              </div>

              {/* Brief definition line for clarity */}
              <div className="text-[11px] text-[#557DA8] leading-relaxed">
                <strong className="font-semibold text-[#234B7A]">คำอธิบาย:</strong>{' '}
                <span>
                  {rules.auditMode === 'morning'
                    ? 'ไม่มีสแกนเช้า = มีเวลาเฉพาะช่วงบ่าย/เย็น'
                    : 'สแกนไม่ครบ = พบเวลาสแกนเพียง 1 ครั้งในวันนั้น'}
                </span>
                <span className="mx-1.5 text-sky-300">·</span>
                <span>
                  ช่องเวลาว่าง = มีชื่อใน PDF แต่ไม่มีเวลาสแกน (ลา/ไปราชการ/ลืมสแกน)
                </span>
              </div>

              {/* Contextual Rule & Quick Save Strip */}
              <div className="pt-3 border-t border-sky-100 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-xs text-[#426996]">
                <div className="flex items-center gap-2 flex-wrap">
                  <span>เกณฑ์เวลา:</span>
                  <strong className="font-mono text-[#123866] tabular-nums">
                    {rules.enableFlexGovernmentHours
                      ? rules.auditMode === 'morning'
                        ? 'เหลื่อมเวลา (เข้าเช้าไม่เกิน 09:30 น.)'
                        : 'เหลื่อมเวลา (07:30 / 08:30 / 09:30)'
                      : rules.auditMode === 'morning'
                      ? `เข้างานเช้าไม่เกิน ${rules.workStart} น. (ตัดรอบเช้า ${rules.morningCutoff} น.)`
                      : `${rules.workStart} – ${rules.workEnd} น.`}
                  </strong>
                  {rules.lateGraceMinutes > 0 && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span>ผ่อนผันสาย {rules.lateGraceMinutes} น.</span>
                    </>
                  )}
                  <span aria-hidden="true">·</span>
                  <button
                    type="button"
                    onClick={() => setActiveView('setup')}
                    className="text-[#1F74EC] hover:underline font-semibold"
                  >
                    ปรับเกณฑ์เวลา
                  </button>
                </div>

                <div className="flex items-center gap-3 flex-wrap">
                  <button
                    type="button"
                    onClick={handleSaveCurrentDay}
                    className="clay-btn-emerald inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold whitespace-nowrap"
                  >
                    <CheckCircle2 className="w-3.5 h-3.5" />
                    <span>
                      บันทึกยอดวัน {activeDateInfo?.thaiDateLabel || selectedDate}
                    </span>
                  </button>

                  <button
                    type="button"
                    onClick={() =>
                      exportAttendanceToCsv(
                        matchResult.records,
                        activeDateInfo?.thaiDateLabel || selectedDate,
                        rules.auditMode
                      )
                    }
                    className="inline-flex items-center gap-1 text-xs text-[#346194] hover:text-[#154A9B] font-medium whitespace-nowrap"
                  >
                    <FileDown className="w-3.5 h-3.5" />
                    <span>CSV เฉพาะวันนี้</span>
                  </button>
                </div>
              </div>
            </section>
          )}

          {/* Setup & File Upload View is ALWAYS accessible (even while loading or when no dataset is loaded) */}
          {activeView === 'setup' ? (
            <SetupAndRulesPanel
              rules={rules}
              onUpdateRules={setRules}
              onUploadExcel={(f) => void handleUploadExcel(f)}
              onUploadPdf={(f) => void handleUploadPdf(f)}
              onReloadSample={() => void loadSampleFiles()}
              excelFileName={excelFileName}
              pdfFileName={pdfFileName}
              summary={matchResult?.summary ?? null}
              isLoading={isLoading}
              driveSection={
                <GoogleDriveSyncCard
                  user={driveUser}
                  isConnected={Boolean(driveAccessToken)}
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
                  onLoadSpecificFile={(file) =>
                    void handleLoadSpecificDriveFile(file)
                  }
                  onRequestDeleteFile={handleRequestDeleteDriveFile}
                />
              }
            />
          ) : isLoading ? (
            <div className="space-y-4">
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
          ) : !matchResult || !pdfResult ? (
            <div className="clay-card p-10 text-center space-y-3">
              <p className="text-sm font-semibold text-[#123866]">
                ยังไม่มีชุดข้อมูลสำหรับการตรวจสอบ
              </p>
              <p className="text-xs text-[#547CA8]">
                กรุณาอัปโหลดไฟล์รายชื่อ Excel/CSV และไฟล์รายงานเวลา PDF หรือโหลดชุดข้อมูลตัวอย่าง
              </p>
              <div className="pt-2 flex items-center justify-center gap-3">
                <button
                  type="button"
                  onClick={() => void loadSampleFiles()}
                  className="clay-btn-primary px-4 py-2 text-xs font-semibold"
                >
                  โหลดไฟล์ตัวอย่าง
                </button>
                <button
                  type="button"
                  onClick={() => setActiveView('setup')}
                  className="clay-btn-yellow px-4 py-2 text-xs font-semibold"
                >
                  อัปโหลดไฟล์เอง
                </button>
              </div>
            </div>
          ) : (
            <>
              {activeView === 'dashboard' && (
                <DailyMonthlyDashboard
                  snapshots={evaluatedDailySnapshots}
                  auditMode={rules.auditMode}
                  activeDateKey={activeDateInfo?.dateKey ?? null}
                  masterExcelFileName={excelFileName}
                  masterEmployeeCount={excelEmployees.length}
                  isBatchImporting={isBatchImporting}
                  onBatchUploadPdfs={(files) => void handleBatchUploadPdfs(files)}
                  onOpenDaySnapshot={handleOpenDaySnapshot}
                  onDeleteDaySnapshot={handleDeleteDaySnapshot}
                  onSaveCurrentDay={handleSaveCurrentDay}
                  canSaveCurrentDay={Boolean(matchResult && selectedDate)}
                  currentDayLabel={activeDateInfo?.thaiDateLabel ?? selectedDate}
                />
              )}

              {activeView === 'audit' && (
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
                    copiedBriefing={copiedBriefing}
                    onCopyBriefing={() => void handleCopyBriefing()}
                    onExportDailyExcel={() =>
                      exportAttendanceToExcel(
                        matchResult.records,
                        matchResult.unmatchedPdf,
                        matchResult.summary,
                        activeDateInfo?.thaiDateLabel || selectedDate,
                        rules.auditMode
                      )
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

                  <AttendanceTable
                    records={matchResult.records}
                    auditMode={rules.auditMode}
                    hasEveningData={matchResult.summary.hasEveningData}
                    statusFilter={statusFilter}
                    onStatusFilterChange={setStatusFilter}
                    employmentTypes={employmentTypes}
                    onConfirmId={handleConfirmId}
                    onUpdateRemark={handleUpdateRemark}
                  />
                </>
              )}

              {activeView === 'pdf_names' && (
                <PdfNamesPanel
                  pdfResult={pdfResult}
                  excelEmployees={excelEmployees}
                  selectedDate={selectedDate}
                  extractionMode={pdfExtractionMode}
                  isRunningAiOcr={isRunningAiOcr}
                  onRunAiOcr={() => void handleRunAiOcr()}
                />
              )}

              {activeView === 'anomalies' && (
                <AnomaliesPanel
                  records={matchResult.records}
                  unmatchedPdf={matchResult.unmatchedPdf}
                  crossPageFixedCount={pdfResult.crossPageFixedCount}
                  onConfirmId={handleConfirmId}
                  onConfirmAllSuggested={handleConfirmAllSuggested}
                  onUpdateRemark={handleUpdateRemark}
                />
              )}

              {activeView === 'architecture' && (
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
