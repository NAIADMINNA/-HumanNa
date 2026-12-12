import { useState } from 'react';
import type { User } from 'firebase/auth';
import {
  Check,
  ChevronDown,
  ChevronUp,
  Cloud,
  CloudDownload,
  CloudUpload,
  Copy,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Globe,
  History,
  Link2,
  Loader2,
  LogOut,
  RefreshCw,
  RotateCcw,
  Table2,
  Trash2,
} from 'lucide-react';
import {
  DEFAULT_DRIVE_FOLDER_ID,
  buildDriveFolderUrl,
  extractDriveFolderId,
  type DriveFileRole,
  type SavedDriveFile,
} from '../utils/googleDriveStorage';
import { buildGoogleSheetUrl } from '../utils/googleSheetsStorage';
import { APPS_SCRIPT_BRIDGE_TEMPLATE } from '../utils/workspaceBridge';

interface GoogleDriveSyncCardProps {
  user: User | null;
  isConnected: boolean;
  isBridgeMode?: boolean;
  bridgeUnavailableReason?: 'missing_env' | 'invalid_url' | 'no_backend' | null;
  isSigningIn: boolean;
  isDriveBusy: boolean;
  driveFolderId: string;
  driveFolderName: string | null;
  activeSheetId: string | null;
  activeSheetName: string | null;
  driveFiles: SavedDriveFile[];
  hasLocalExcelBuffer: boolean;
  hasLocalPdfBuffer: boolean;
  savedDaysCount: number;
  autoPromptAfterUpload: boolean;
  onToggleAutoPrompt: (next: boolean) => void;
  onChangeFolderId: (nextFolderId: string) => void;
  onSignIn: () => void;
  onSignOut: () => void;
  onRefreshList: () => void;
  onSaveWorkspaceToDrive: () => void;
  onLoadLatestFromDrive: () => void;
  isAdminLocked?: boolean;
  onLoadSpecificFile: (file: SavedDriveFile) => void;
  onRequestDeleteFile: (file: SavedDriveFile) => void;
  onRequestDeleteAllFiles: () => void;
  onClearLocalCache?: () => void;
}

export function GoogleGLogo({ className = 'w-[18px] h-[18px]' }: { className?: string }) {
  return (
    <svg
      viewBox="0 0 24 24"
      className={className}
      aria-hidden="true"
    >
      <path
        fill="#4285F4"
        d="M23.745 12.27c0-.79-.07-1.54-.19-2.27h-11.3v4.51h6.47c-.29 1.48-1.14 2.73-2.4 3.58v3h3.86c2.26-2.09 3.56-5.17 3.56-8.82z"
      />
      <path
        fill="#34A853"
        d="M12.255 24c3.24 0 5.95-1.08 7.93-2.91l-3.86-3c-1.08.72-2.45 1.16-4.07 1.16-3.13 0-5.78-2.11-6.73-4.96h-3.98v3.09C3.515 21.3 7.565 24 12.255 24z"
      />
      <path
        fill="#FBBC05"
        d="M5.525 14.29c-.25-.72-.38-1.49-.38-2.29s.14-1.57.38-2.29V6.62h-3.98a11.86 11.86 0 0 0 0 10.76l3.98-3.09z"
      />
      <path
        fill="#EA4335"
        d="M12.255 4.75c1.77 0 3.35.61 4.6 1.8l3.42-3.42C18.205 1.19 15.495 0 12.255 0c-4.69 0-8.74 2.7-10.71 6.62l3.98 3.09c.95-2.85 3.6-4.96 6.73-4.96z"
      />
    </svg>
  );
}

function formatFileSize(bytes: number): string {
  if (!bytes || bytes <= 0) return 'Google Sheet';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatThaiDateTime(iso: string): string {
  if (!iso) return '';
  try {
    const d = new Date(iso);
    return d.toLocaleString('th-TH', {
      day: '2-digit',
      month: 'short',
      year: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
    });
  } catch {
    return iso;
  }
}

function roleLabel(role: DriveFileRole): {
  label: string;
  badgeClass: string;
  icon: typeof FileSpreadsheet;
} {
  switch (role) {
    case 'google_sheet':
      return {
        label: 'Google Sheets (ฐานข้อมูล)',
        badgeClass: 'bg-emerald-100 text-emerald-800',
        icon: Table2,
      };
    case 'master_excel':
      return {
        label: 'ไฟล์ต้นฉบับ Excel/CSV',
        badgeClass: 'bg-[#D6FCE6] text-[#065F46]',
        icon: FileSpreadsheet,
      };
    case 'attendance_pdf':
      return {
        label: 'ไฟล์ต้นฉบับ PDF',
        badgeClass: 'bg-sky-100 text-[#154A9B]',
        icon: FileText,
      };
    case 'daily_archive':
      return {
        label: 'คลังสำรอง (JSON)',
        badgeClass: 'bg-[#FEF3B8] text-[#7A4B06]',
        icon: History,
      };
  }
}

export function GoogleDriveSyncCard({
  user,
  isConnected,
  isBridgeMode = false,
  bridgeUnavailableReason = null,
  isSigningIn,
  isDriveBusy,
  driveFolderId,
  driveFolderName,
  activeSheetId,
  activeSheetName,
  driveFiles,
  hasLocalExcelBuffer,
  hasLocalPdfBuffer,
  savedDaysCount,
  autoPromptAfterUpload,
  onToggleAutoPrompt,
  onChangeFolderId,
  onSignIn,
  onSignOut,
  onRefreshList,
  onSaveWorkspaceToDrive,
  onLoadLatestFromDrive,
  isAdminLocked = false,
  onLoadSpecificFile,
  onRequestDeleteFile,
  onRequestDeleteAllFiles,
  onClearLocalCache,
}: GoogleDriveSyncCardProps) {
  const [isEditingFolder, setIsEditingFolder] = useState(false);
  const [showBridgeGuide, setShowBridgeGuide] = useState(false);
  const [copiedScript, setCopiedScript] = useState(false);
  const [folderInput, setFolderInput] = useState(
    buildDriveFolderUrl(driveFolderId)
  );
  const [folderInputError, setFolderInputError] = useState<string | null>(null);

  const handleCopyAppsScript = async () => {
    try {
      await navigator.clipboard.writeText(APPS_SCRIPT_BRIDGE_TEMPLATE);
      setCopiedScript(true);
      window.setTimeout(() => setCopiedScript(false), 2500);
    } catch {
      // Clipboard API may be blocked in restricted contexts
    }
  };

  const canSaveAnything =
    hasLocalExcelBuffer || hasLocalPdfBuffer || savedDaysCount > 0;
  const folderUrl = buildDriveFolderUrl(driveFolderId);
  const activeSheetUrl = activeSheetId ? buildGoogleSheetUrl(activeSheetId) : null;
  const displayFolderTitle =
    driveFolderName || `โฟลเดอร์ปลายทาง (${driveFolderId.slice(0, 8)}…)`;

  const handleApplyFolder = () => {
    const extracted = extractDriveFolderId(folderInput);
    if (!extracted) {
      setFolderInputError(
        'กรุณาวางลิงก์โฟลเดอร์ Google Drive หรือรหัสโฟลเดอร์ที่ถูกต้อง'
      );
      return;
    }
    setFolderInputError(null);
    setIsEditingFolder(false);
    onChangeFolderId(extracted);
  };

  return (
    <section className="clay-card p-6 space-y-5">
      <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-4 pb-4 border-b border-sky-100">
        <div className="flex items-start gap-3.5 min-w-0">
          <div className="w-11 h-11 rounded-2xl bg-gradient-to-br from-[#D6FCE6] via-[#E8F6FF] to-[#FEF3B8] border border-white shadow-[3px_5px_12px_rgba(37,114,218,0.18),inset_2px_2px_6px_rgba(255,255,255,0.95)] flex items-center justify-center shrink-0">
            <Cloud className="w-5 h-5 text-[#1F74EC]" />
          </div>
          <div className="min-w-0">
            <h2 className="font-display text-sm font-semibold text-[#143254]">
              เก็บไฟล์ลง Google Drive และบันทึกข้อมูลลง Google Sheets
            </h2>
            <p className="text-xs text-[#486B94] mt-0.5 leading-relaxed">
              เมื่ออัปโหลดไฟล์ ระบบจะเก็บไฟล์ต้นฉบับไว้ในโฟลเดอร์ Google Drive ปลายทาง และจัดเก็บข้อมูลรายชื่อพร้อมผลตรวจเวลารายวันลงใน{' '}
              <strong className="font-semibold text-emerald-800">
                Google Sheets
              </strong>{' '}
              แทนไฟล์ Excel เพื่อเปิดดูและโหลดใช้งานต่อได้ทันที
            </p>
          </div>
        </div>

        {!isConnected ? (
          <button
            type="button"
            onClick={onSignIn}
            disabled={isSigningIn}
            className="font-sans inline-flex items-center justify-center gap-3 h-10 px-4 rounded-full bg-white text-[#1f1f1f] border border-[#747775] hover:bg-[#f8f9fa] active:bg-[#f1f3f4] shadow-xs text-[14px] font-medium tracking-[0.25px] transition-colors disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
          >
            {isSigningIn ? (
              <Loader2 className="w-4 h-4 animate-spin text-[#4285F4]" />
            ) : (
              <GoogleGLogo />
            )}
            <span>
              {isSigningIn ? 'กำลังเชื่อมต่อ...' : 'Sign in with Google'}
            </span>
          </button>
        ) : isBridgeMode ? (
          <div className="flex items-center gap-2.5 flex-wrap">
            <div className="clay-mint-card px-3.5 py-2 flex items-center gap-2.5 text-xs">
              <div className="w-7 h-7 rounded-full bg-emerald-600 text-white flex items-center justify-center shrink-0">
                <Globe className="w-4 h-4" />
              </div>
              <div className="min-w-0 leading-tight">
                <div className="font-semibold text-[#123866]">
                  เชื่อมตรง Google Drive / Sheets แล้ว
                </div>
                <div className="text-[11px] text-emerald-800/90">
                  โหมดไม่ต้อง Login · ทุกเครื่องใช้งานฐานข้อมูลเดียวกัน
                </div>
              </div>
            </div>
          </div>
        ) : (
          <div className="flex items-center gap-2.5 flex-wrap">
            <div className="clay-mint-card px-3.5 py-2 flex items-center gap-2.5 text-xs">
              {user?.photoURL ? (
                <img
                  src={user.photoURL}
                  alt={user.displayName ?? 'บัญชี Google'}
                  referrerPolicy="no-referrer"
                  className="w-7 h-7 rounded-full border-2 border-white shadow-xs shrink-0"
                />
              ) : (
                <div className="w-7 h-7 rounded-full bg-emerald-600 text-white font-semibold flex items-center justify-center text-xs shrink-0">
                  {(user?.displayName || user?.email || 'G').charAt(0).toUpperCase()}
                </div>
              )}
              <div className="min-w-0 leading-tight">
                <div className="font-semibold text-[#123866] truncate max-w-[170px]">
                  {user?.displayName || 'บัญชี Google'}
                </div>
                <div className="text-[11px] text-emerald-800/80 truncate max-w-[170px]">
                  {user?.email}
                </div>
              </div>
            </div>

            <button
              type="button"
              onClick={onSignOut}
              disabled={isDriveBusy}
              className="clay-btn-white inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-[#3B6496] hover:text-rose-700 disabled:opacity-50 whitespace-nowrap"
            >
              <LogOut className="w-3.5 h-3.5" />
              <span>ออกจากระบบ</span>
            </button>
          </div>
        )}
      </div>

      {/* Destination Folder & Active Google Sheet Strip */}
      <div className="clay-mint-card p-3.5 space-y-2.5 text-xs">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <div className="flex items-center gap-2 min-w-0 flex-wrap">
            <FolderOpen className="w-4 h-4 text-emerald-700 shrink-0" />
            <span className="font-semibold text-emerald-900 whitespace-nowrap">
              โฟลเดอร์ปลายทาง:
            </span>
            <span className="font-semibold text-[#123866] truncate">
              {displayFolderTitle}
            </span>
            <span className="hidden md:inline font-mono text-[11px] text-emerald-800/80 bg-white/80 px-2 py-0.5 rounded-lg truncate">
              {driveFolderId}
            </span>
          </div>

          <div className="flex items-center gap-2 shrink-0 flex-wrap">
            {activeSheetUrl && (
              <a
                href={activeSheetUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="clay-btn-emerald inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold"
                title={activeSheetName ?? 'เปิดฐานข้อมูล Google Sheets'}
              >
                <Table2 className="w-3 h-3" />
                <span>เปิด Google Sheets</span>
              </a>
            )}
            <a
              href={folderUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="clay-btn-white inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-[#1F74EC]"
            >
              <ExternalLink className="w-3 h-3" />
              <span>เปิดโฟลเดอร์ใน Drive</span>
            </a>
            <button
              type="button"
              onClick={() => {
                setFolderInput(buildDriveFolderUrl(driveFolderId));
                setFolderInputError(null);
                setIsEditingFolder((v) => !v);
              }}
              className="clay-btn-white inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-[#274B74]"
            >
              <Link2 className="w-3 h-3" />
              <span>{isEditingFolder ? 'ปิด' : 'เปลี่ยนลิงก์โฟลเดอร์'}</span>
            </button>
          </div>
        </div>

        {isEditingFolder && (
          <div className="pt-2 border-t border-emerald-200/70 space-y-2">
            <div className="flex flex-col sm:flex-row gap-2">
              <input
                type="text"
                value={folderInput}
                onChange={(e) => setFolderInput(e.target.value)}
                placeholder="วางลิงก์โฟลเดอร์ Google Drive หรือ Folder ID"
                className="clay-input flex-1 px-3 py-1.5 text-xs font-mono"
              />
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={handleApplyFolder}
                  className="clay-btn-primary inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold"
                >
                  <Check className="w-3.5 h-3.5" />
                  <span>ใช้โฟลเดอร์นี้</span>
                </button>
                {driveFolderId !== DEFAULT_DRIVE_FOLDER_ID && (
                  <button
                    type="button"
                    onClick={() => {
                      setFolderInput(buildDriveFolderUrl(DEFAULT_DRIVE_FOLDER_ID));
                      setFolderInputError(null);
                      setIsEditingFolder(false);
                      onChangeFolderId(DEFAULT_DRIVE_FOLDER_ID);
                    }}
                    className="clay-btn-white inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-[#274B74]"
                  >
                    <RotateCcw className="w-3 h-3" />
                    <span>ค่าเริ่มต้น</span>
                  </button>
                )}
              </div>
            </div>
            {folderInputError && (
              <p className="text-[11px] text-rose-700 font-medium">
                {folderInputError}
              </p>
            )}
          </div>
        )}
      </div>

      {!isConnected ? (
        <div className="clay-yellow-card p-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 text-xs text-[#6B4308]">
          <div className="leading-relaxed">
            <strong className="font-semibold text-[#5C3906]">
              เข้าสู่ระบบ Google เพื่อเก็บไฟล์ใน Drive และบันทึกข้อมูลลง Google Sheets:
            </strong>{' '}
            กดปุ่ม <strong className="font-semibold">Sign in with Google</strong>{' '}
            ด้วยบัญชีที่มีสิทธิ์แก้ไข (Editor) ในโฟลเดอร์ปลายทาง ระบบจะถามยืนยันรายการก่อนบันทึกหรือลบทุกครั้ง
          </div>
          {user && (
            <button
              type="button"
              onClick={onSignIn}
              disabled={isSigningIn}
              className="clay-btn-primary px-3.5 py-2 text-xs font-semibold whitespace-nowrap shrink-0"
            >
              เชื่อมต่อสิทธิ์ Google อีกครั้ง
            </button>
          )}
        </div>
      ) : (
        <div className="space-y-4">
          {/* Action Bar */}
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
            <div className="flex items-center gap-2.5 flex-wrap">
              <button
                type="button"
                onClick={onSaveWorkspaceToDrive}
                disabled={isDriveBusy || !canSaveAnything}
                className="clay-btn-emerald inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold disabled:opacity-50 whitespace-nowrap"
              >
                {isDriveBusy ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <CloudUpload className="w-3.5 h-3.5" />
                )}
                <span>เก็บไฟล์ลง Drive + บันทึกลง Google Sheets</span>
              </button>

              <button
                type="button"
                onClick={onLoadLatestFromDrive}
                disabled={isDriveBusy || driveFiles.length === 0}
                className="clay-btn-primary inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold disabled:opacity-50 whitespace-nowrap"
              >
                <CloudDownload className="w-3.5 h-3.5" />
                <span>โหลดข้อมูลล่าสุดจาก Sheets / Drive</span>
              </button>

              <button
                type="button"
                onClick={onRefreshList}
                disabled={isDriveBusy}
                className="clay-btn-white inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-[#274B74] disabled:opacity-50 whitespace-nowrap"
              >
                <RefreshCw
                  className={`w-3.5 h-3.5 ${isDriveBusy ? 'animate-spin' : ''}`}
                />
                <span>รีเฟรชรายการ</span>
              </button>
            </div>

            <label className="inline-flex items-center gap-2 text-xs text-[#345C8A] cursor-pointer select-none">
              <input
                type="checkbox"
                checked={autoPromptAfterUpload}
                onChange={(e) => onToggleAutoPrompt(e.target.checked)}
                className="w-4 h-4 rounded accent-[#2279F0]"
              />
              <span>ถามยืนยันเก็บไฟล์และซิงค์ลง Google Sheets หลังอัปโหลด</span>
            </label>
          </div>

          {/* Saved Files List */}
          <div className="clay-ice-panel p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex items-center gap-2 font-semibold text-[#123866]">
                <FolderOpen className="w-4 h-4 text-[#237CF0]" />
                <span>
                  ไฟล์และ Google Sheets ในโฟลเดอร์ &ldquo;{displayFolderTitle}&rdquo; (
                  {driveFiles.length} รายการ)
                </span>
              </div>
              <div className="flex items-center gap-2.5 flex-wrap">
                <span className="text-[11px] text-[#557DA8]">
                  เรียงจากอัปเดตล่าสุด
                </span>
                {!isAdminLocked && driveFiles.length > 0 && (
                  <button
                    type="button"
                    disabled={isDriveBusy}
                    onClick={onRequestDeleteAllFiles}
                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-xl border border-rose-300 bg-rose-50 hover:bg-rose-100 text-rose-700 text-[11px] font-semibold transition-colors disabled:opacity-50 whitespace-nowrap"
                  >
                    <Trash2 className="w-3 h-3" />
                    <span>ลบไฟล์ที่บันทึกทั้งหมด ({driveFiles.length})</span>
                  </button>
                )}
              </div>
            </div>

            {driveFiles.length === 0 ? (
              <div className="py-5 space-y-3 text-center text-xs text-[#557DA8]">
                <div>
                  ยังไม่มีไฟล์ในโฟลเดอร์นี้ — อัปโหลดไฟล์แล้วกดปุ่ม{' '}
                  <strong className="text-[#143254]">
                    เก็บไฟล์ลง Drive + บันทึกลง Google Sheets
                  </strong>{' '}
                  เพื่อสร้างฐานข้อมูล Google Sheets และเก็บไฟล์ต้นฉบับไว้ทันที
                </div>
                {!isAdminLocked && savedDaysCount > 0 && onClearLocalCache && (
                  <div className="mx-auto max-w-lg rounded-2xl bg-amber-50 border border-amber-300 px-4 py-3 flex flex-col sm:flex-row items-center justify-between gap-2.5 text-left">
                    <span className="text-amber-950 text-[11px] leading-snug">
                      พบข้อมูลแคชค้างอยู่ในเบราว์เซอร์{' '}
                      <strong className="font-mono">{savedDaysCount}</strong> วันทำการ (ทั้งที่ใน Drive ไม่มีไฟล์แล้ว)
                    </span>
                    <button
                      type="button"
                      onClick={onClearLocalCache}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-[11px] font-semibold whitespace-nowrap shrink-0"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      <span>ล้างแคชในเครื่อง ({savedDaysCount} วัน)</span>
                    </button>
                  </div>
                )}
              </div>
            ) : (
              <div className="divide-y divide-sky-100/90">
                {driveFiles.map((file) => {
                  const meta = roleLabel(file.role);
                  const Icon = meta.icon;
                  const sheetLink =
                    file.role === 'google_sheet'
                      ? file.webViewLink || buildGoogleSheetUrl(file.id)
                      : null;

                  return (
                    <div
                      key={file.id}
                      className="py-2.5 first:pt-0 last:pb-0 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5"
                    >
                      <div className="flex items-start gap-3 min-w-0">
                        <div className="w-8 h-8 rounded-xl bg-white shadow-xs border border-sky-100 flex items-center justify-center shrink-0 mt-0.5">
                          <Icon
                            className={`w-4 h-4 ${
                              file.role === 'google_sheet'
                                ? 'text-emerald-600'
                                : 'text-[#237CF0]'
                            }`}
                          />
                        </div>
                        <div className="min-w-0">
                          <div className="flex items-center gap-2 flex-wrap">
                            <span
                              className="text-xs font-semibold text-[#123866] truncate max-w-[260px] sm:max-w-[340px]"
                              title={file.name}
                            >
                              {file.name}
                            </span>
                            <span
                              className={`text-[10px] font-semibold px-2 py-0.5 rounded-lg whitespace-nowrap ${meta.badgeClass}`}
                            >
                              {meta.label}
                            </span>
                          </div>
                          <div className="text-[11px] text-[#557DA8] mt-0.5 flex items-center gap-2 flex-wrap tabular-nums">
                            <span>อัปเดต {formatThaiDateTime(file.modifiedTime)}</span>
                            <span aria-hidden="true">·</span>
                            <span>{formatFileSize(file.size)}</span>
                          </div>
                        </div>
                      </div>

                      <div className="flex items-center gap-2 shrink-0 self-end sm:self-center">
                        {sheetLink && (
                          <a
                            href={sheetLink}
                            target="_blank"
                            rel="noopener noreferrer"
                            className="clay-btn-white inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-emerald-700 whitespace-nowrap"
                          >
                            <ExternalLink className="w-3.5 h-3.5" />
                            <span>เปิดชีต</span>
                          </a>
                        )}
                        <button
                          type="button"
                          disabled={isDriveBusy}
                          onClick={() => onLoadSpecificFile(file)}
                          className="clay-btn-soft inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold disabled:opacity-50 whitespace-nowrap"
                        >
                          <CloudDownload className="w-3.5 h-3.5" />
                          <span>โหลดมาใช้งาน</span>
                        </button>
                        {!isAdminLocked && (
                          <button
                            type="button"
                            disabled={isDriveBusy}
                            onClick={() => onRequestDeleteFile(file)}
                            aria-label={`ลบไฟล์ ${file.name}`}
                            className="clay-btn-white inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-rose-600 hover:text-rose-700 disabled:opacity-50 whitespace-nowrap"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                            <span>ลบ</span>
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>
      )}

      {/* Multi-Device Direct No-Login Bridge Setup Guide */}
      {!isBridgeMode && (
        <div className="rounded-2xl border border-sky-200/80 bg-[#F4F9FF] p-3.5 space-y-3 text-xs">
          <button
            type="button"
            onClick={() => setShowBridgeGuide((v) => !v)}
            className="w-full flex items-center justify-between gap-2 text-left cursor-pointer"
          >
            <div className="flex items-center gap-2 min-w-0">
              <Globe className="w-4 h-4 text-[#1F74EC] shrink-0" />
              <span className="font-semibold text-[#123866]">
                ตั้งค่าให้เครื่องอื่นใช้งาน Google Drive / Sheets ร่วมกันได้โดยไม่ต้อง Login (Apps Script Bridge)
              </span>
            </div>
            {showBridgeGuide ? (
              <ChevronUp className="w-4 h-4 text-[#486B94] shrink-0" />
            ) : (
              <ChevronDown className="w-4 h-4 text-[#486B94] shrink-0" />
            )}
          </button>

          {showBridgeGuide && (
            <div className="pt-2 border-t border-sky-200/70 space-y-3 text-[#2B4E77] leading-relaxed">
              {bridgeUnavailableReason === 'missing_env' && (
                <div className="rounded-xl border border-amber-200 bg-amber-50/90 px-3 py-2 text-[11px] text-amber-900 leading-relaxed">
                  <strong>หมายเหตุสำหรับเว็บที่ Deploy แล้ว (Cloud Run):</strong>{' '}
                  เซิร์ฟเวอร์ปลายทางยังไม่ได้รับค่าตัวแปร{' '}
                  <code className="font-mono font-semibold">GOOGLE_APPS_SCRIPT_URL</code> และ{' '}
                  <code className="font-mono font-semibold">GOOGLE_APPS_SCRIPT_SECRET</code>{' '}
                  กรุณาเพิ่มค่าทั้ง 2 ตัวนี้ใน{' '}
                  <strong>Google Cloud Console → Cloud Run → Edit &amp; Deploy New Revision → Variables &amp; Secrets</strong>{' '}
                  แล้วเปิดลิงก์ใหม่อีกครั้ง
                </div>
              )}
              {bridgeUnavailableReason === 'no_backend' && (
                <div className="rounded-xl border border-amber-200 bg-amber-50/90 px-3 py-2 text-[11px] text-amber-900 leading-relaxed">
                  <strong>หมายเหตุสำหรับโฮสติ้งแบบ Static (เช่น GitHub Pages):</strong>{' '}
                  ลิงก์นี้ไม่มีเซิร์ฟเวอร์รันหลังบ้านจึงเรียกโหมดไม่ต้อง Login ไม่ได้ กรุณาใช้งานผ่านลิงก์ที่ Deploy บน{' '}
                  <strong>Cloud Run</strong> แทนครับ
                </div>
              )}
              {bridgeUnavailableReason === 'invalid_url' && (
                <div className="rounded-xl border border-amber-200 bg-amber-50/90 px-3 py-2 text-[11px] text-amber-900 leading-relaxed">
                  <strong>ตรวจสอบ URL:</strong> ค่า{' '}
                  <code className="font-mono font-semibold">GOOGLE_APPS_SCRIPT_URL</code>{' '}
                  ต้องขึ้นต้นด้วย{' '}
                  <code className="font-mono">https://script.google.com/macros/s/...</code>{' '}
                  (URL ของ Web App ที่ Deploy แล้ว ไม่ใช่ลิงก์หน้าแก้ไขสคริปต์)
                </div>
              )}
              <ol className="list-decimal pl-5 space-y-1.5">
                <li>
                  เปิดไฟล์ Google Sheets <strong>&ldquo;ฐานข้อมูลตรวจเวลาปฏิบัติงาน&rdquo;</strong> แล้วไปที่เมนู{' '}
                  <strong>ส่วนขยาย (Extensions) → Apps Script</strong>
                </li>
                <li>
                  ลบโค้ดเดิมออกแล้ววางโค้ดด้านล่าง จากนั้นแก้ไขค่า{' '}
                  <code className="px-1.5 py-0.5 rounded bg-white border border-sky-200 font-mono text-[11px]">
                    BRIDGE_SECRET
                  </code>{' '}
                  เป็นรหัสลับที่คุณตั้งเอง (เช่น รหัส 16 ตัวขึ้นไป)
                </li>
                <li>
                  กด <strong>ทำให้ใช้งานได้ (Deploy) → การทำให้ใช้งานได้รายการใหม่ (New deployment)</strong> เลือกประเภท{' '}
                  <strong>เว็บแอป (Web app)</strong>, ดำเนินการในฐานะ: <strong>ฉัน (Me)</strong>, ผู้ที่มีสิทธิ์เข้าถึง:{' '}
                  <strong>ทุกคน (Anyone)</strong> แล้วคัดลอก <strong>Web app URL</strong>
                </li>
                <li>
                  นำค่าทั้ง 2 ตัวไปใส่ในเมนู <strong>Settings → Secrets</strong> ของ AI Studio (และเพิ่มใน{' '}
                  <strong>Cloud Run → Variables &amp; Secrets</strong> หาก Deploy เป็นเว็บจริง):
                  <div className="mt-1 flex flex-wrap gap-1.5 font-mono text-[11px]">
                    <span className="px-2 py-0.5 rounded-lg bg-white border border-sky-200 text-[#123866]">
                      GOOGLE_APPS_SCRIPT_URL
                    </span>
                    <span className="px-2 py-0.5 rounded-lg bg-white border border-sky-200 text-[#123866]">
                      GOOGLE_APPS_SCRIPT_SECRET
                    </span>
                  </div>
                  เมื่อบันทึกค่าครบแล้ว ทุกเครื่องที่เปิดเว็บนี้จะเชื่อมตรงกับ Google Drive และ Google Sheets เดียวกันทันทีโดยไม่ต้องล็อกอินครับ
                </li>
              </ol>

              <div className="flex items-center justify-between gap-2 flex-wrap">
                <span className="text-[11px] font-semibold text-[#123866]">
                  โค้ด Google Apps Script (Code.gs)
                </span>
                <button
                  type="button"
                  onClick={() => void handleCopyAppsScript()}
                  className="clay-btn-primary inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold cursor-pointer"
                >
                  {copiedScript ? (
                    <>
                      <Check className="w-3.5 h-3.5" />
                      <span>คัดลอกโค้ดแล้ว!</span>
                    </>
                  ) : (
                    <>
                      <Copy className="w-3.5 h-3.5" />
                      <span>คัดลอกโค้ด Apps Script</span>
                    </>
                  )}
                </button>
              </div>

              <pre className="max-h-56 overflow-auto rounded-xl bg-slate-900 text-sky-100 p-3 text-[11px] font-mono leading-relaxed select-all">
                {APPS_SCRIPT_BRIDGE_TEMPLATE}
              </pre>
            </div>
          )}
        </div>
      )}
    </section>
  );
}
