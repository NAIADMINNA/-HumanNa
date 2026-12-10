import type { DailyAuditSnapshot } from './dailyArchive';
import {
  arrayBufferToBase64,
  base64ToArrayBuffer,
  callWorkspaceBridge,
  isWorkspaceBridgeToken,
} from './workspaceBridge';

export type DriveFileRole =
  | 'google_sheet'
  | 'master_excel'
  | 'attendance_pdf'
  | 'daily_archive';

export interface SavedDriveFile {
  id: string;
  name: string;
  mimeType: string;
  modifiedTime: string;
  size: number;
  role: DriveFileRole;
  webViewLink?: string;
}

export interface DriveFolderInfo {
  id: string;
  name: string;
  webViewLink: string;
}

export class DriveAuthExpiredError extends Error {
  constructor() {
    super('สิทธิ์การเชื่อมต่อ Google Drive หมดอายุ กรุณาเข้าสู่ระบบใหม่อีกครั้ง');
    this.name = 'DriveAuthExpiredError';
  }
}

const DRIVE_API_BASE = 'https://www.googleapis.com/drive/v3';
const DRIVE_UPLOAD_BASE = 'https://www.googleapis.com/upload/drive/v3';

export const DEFAULT_DRIVE_FOLDER_ID = '1qSqdxlTVj9wv1UZrA7Rjp6Qwwo4qJmRK';
export const DEFAULT_DRIVE_FOLDER_URL = `https://drive.google.com/drive/folders/${DEFAULT_DRIVE_FOLDER_ID}`;
export const DRIVE_APP_FOLDER_NAME = 'ระบบตรวจเวลาปฏิบัติงาน';
export const DRIVE_ARCHIVE_FILENAME = 'attendance_archive.json';
export const GOOGLE_SHEET_MIME_TYPE = 'application/vnd.google-apps.spreadsheet';
export const DEFAULT_SHEET_TITLE = 'ฐานข้อมูลตรวจเวลาปฏิบัติงาน';

export function buildDriveFolderUrl(folderId: string): string {
  return `https://drive.google.com/drive/folders/${encodeURIComponent(folderId)}`;
}

export function extractDriveFolderId(input: string): string | null {
  const trimmed = input.trim();
  if (!trimmed) return null;

  // Match URLs like https://drive.google.com/drive/folders/<ID>?usp=sharing or /u/0/folders/<ID>
  const urlMatch = /\/folders\/([a-zA-Z0-9_-]{10,})/.exec(trimmed);
  if (urlMatch?.[1]) {
    return urlMatch[1];
  }

  // Match query param ?id=<ID>
  const idParamMatch = /[?&]id=([a-zA-Z0-9_-]{10,})/.exec(trimmed);
  if (idParamMatch?.[1]) {
    return idParamMatch[1];
  }

  // Match raw Drive folder ID directly
  if (/^[a-zA-Z0-9_-]{10,}$/.test(trimmed)) {
    return trimmed;
  }

  return null;
}

async function driveFetch(
  url: string,
  accessToken: string,
  init: RequestInit = {}
): Promise<Response> {
  const headers = new Headers(init.headers);
  headers.set('Authorization', `Bearer ${accessToken}`);
  const resp = await fetch(url, { ...init, headers });
  if (resp.status === 401) {
    throw new DriveAuthExpiredError();
  }
  if (!resp.ok) {
    let detail = '';
    try {
      const errBody = (await resp.json()) as {
        error?: { message?: string };
      };
      detail = errBody?.error?.message ?? '';
    } catch {
      // Ignore JSON parse failure
    }
    if (resp.status === 404) {
      throw new Error(
        'ไม่พบโฟลเดอร์ Google Drive ปลายทาง หรือบัญชีที่เข้าสู่ระบบยังไม่มีสิทธิ์เข้าถึงโฟลเดอร์นี้ กรุณาตรวจสอบสิทธิ์การแชร์โฟลเดอร์ (Editor)'
      );
    }
    if (resp.status === 403) {
      throw new Error(
        'บัญชี Google นี้ไม่มีสิทธิ์แก้ไขหรือบันทึกไฟล์ในโฟลเดอร์ปลายทาง กรุณาตรวจสอบว่าโฟลเดอร์แชร์สิทธิ์เป็น "เอดิเตอร์ (Editor)" แล้ว'
      );
    }
    throw new Error(
      detail
        ? `Google Drive ตอบกลับผิดพลาด (${resp.status}): ${detail}`
        : `ไม่สามารถเชื่อมต่อ Google Drive ได้ (HTTP ${resp.status})`
    );
  }
  return resp;
}

function escapeQueryValue(val: string): string {
  return val.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
}

export async function getDriveFolderMetadata(
  accessToken: string,
  folderId: string
): Promise<DriveFolderInfo> {
  if (isWorkspaceBridgeToken(accessToken)) {
    const res = await callWorkspaceBridge<{ folder: DriveFolderInfo }>({
      action: 'getFolder',
      folderId,
    });
    return {
      id: res.folder?.id || folderId,
      name: res.folder?.name || DRIVE_APP_FOLDER_NAME,
      webViewLink: res.folder?.webViewLink || buildDriveFolderUrl(folderId),
    };
  }

  const params = new URLSearchParams({
    fields: 'id,name,mimeType,webViewLink',
    supportsAllDrives: 'true',
  });
  const resp = await driveFetch(
    `${DRIVE_API_BASE}/files/${encodeURIComponent(folderId)}?${params.toString()}`,
    accessToken
  );
  const data = (await resp.json()) as {
    id: string;
    name?: string;
    webViewLink?: string;
  };
  return {
    id: data.id || folderId,
    name: data.name || DRIVE_APP_FOLDER_NAME,
    webViewLink: data.webViewLink || buildDriveFolderUrl(folderId),
  };
}

export async function ensureAppFolder(
  accessToken: string,
  targetFolderId: string = DEFAULT_DRIVE_FOLDER_ID
): Promise<string> {
  const info = await getDriveFolderMetadata(accessToken, targetFolderId);
  return info.id;
}

function inferRole(file: {
  name: string;
  mimeType: string;
  appProperties?: Record<string, string>;
}): DriveFileRole | null {
  if (file.mimeType === GOOGLE_SHEET_MIME_TYPE) {
    return 'google_sheet';
  }
  const propRole = file.appProperties?.appRole;
  if (
    propRole === 'google_sheet' ||
    propRole === 'master_excel' ||
    propRole === 'attendance_pdf' ||
    propRole === 'daily_archive'
  ) {
    return propRole;
  }
  const lower = file.name.toLowerCase();
  if (lower === DRIVE_ARCHIVE_FILENAME) return 'daily_archive';
  if (lower.endsWith('.pdf') || file.mimeType === 'application/pdf') {
    return 'attendance_pdf';
  }
  if (
    lower.endsWith('.xlsx') ||
    lower.endsWith('.xls') ||
    lower.endsWith('.csv') ||
    file.mimeType === 'text/csv' ||
    file.mimeType === 'application/vnd.ms-excel' ||
    file.mimeType ===
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  ) {
    return 'master_excel';
  }
  return null;
}

export async function listDriveAppFiles(
  accessToken: string,
  targetFolderId: string = DEFAULT_DRIVE_FOLDER_ID
): Promise<{ folder: DriveFolderInfo; files: SavedDriveFile[] }> {
  if (isWorkspaceBridgeToken(accessToken)) {
    const res = await callWorkspaceBridge<{
      folder: DriveFolderInfo;
      files: Array<{
        id: string;
        name: string;
        mimeType: string;
        modifiedTime: string;
        size?: number;
        webViewLink?: string;
      }>;
    }>({
      action: 'listFiles',
      folderId: targetFolderId,
    });
    const files: SavedDriveFile[] = [];
    for (const f of res.files ?? []) {
      const role = inferRole(f);
      if (!role) continue;
      files.push({
        id: f.id,
        name: f.name,
        mimeType: f.mimeType,
        modifiedTime: f.modifiedTime,
        size: Number(f.size ?? 0) || 0,
        role,
        webViewLink: f.webViewLink,
      });
    }
    return {
      folder: {
        id: res.folder?.id || targetFolderId,
        name: res.folder?.name || DRIVE_APP_FOLDER_NAME,
        webViewLink:
          res.folder?.webViewLink || buildDriveFolderUrl(targetFolderId),
      },
      files,
    };
  }

  const folder = await getDriveFolderMetadata(accessToken, targetFolderId);

  const q = `'${escapeQueryValue(folder.id)}' in parents and trashed=false`;
  const params = new URLSearchParams({
    q,
    fields:
      'files(id,name,mimeType,modifiedTime,size,appProperties,webViewLink)',
    orderBy: 'modifiedTime desc',
    pageSize: '100',
    supportsAllDrives: 'true',
    includeItemsFromAllDrives: 'true',
  });

  const resp = await driveFetch(
    `${DRIVE_API_BASE}/files?${params.toString()}`,
    accessToken
  );
  const data = (await resp.json()) as {
    files?: Array<{
      id: string;
      name: string;
      mimeType: string;
      modifiedTime: string;
      size?: string;
      appProperties?: Record<string, string>;
      webViewLink?: string;
    }>;
  };

  const files: SavedDriveFile[] = [];
  for (const f of data.files ?? []) {
    const role = inferRole(f);
    if (!role) continue;
    files.push({
      id: f.id,
      name: f.name,
      mimeType: f.mimeType,
      modifiedTime: f.modifiedTime,
      size: Number(f.size ?? 0) || 0,
      role,
      webViewLink: f.webViewLink,
    });
  }

  return { folder, files };
}

export async function uploadFileToDrive(params: {
  accessToken: string;
  folderId: string;
  fileName: string;
  mimeType: string;
  data: ArrayBuffer | Blob | string;
  role: DriveFileRole;
  existingFileId?: string;
}): Promise<SavedDriveFile> {
  const {
    accessToken,
    folderId,
    fileName,
    mimeType,
    data,
    role,
    existingFileId,
  } = params;

  if (isWorkspaceBridgeToken(accessToken)) {
    let rawBuffer: ArrayBuffer;
    if (data instanceof Blob) {
      rawBuffer = await data.arrayBuffer();
    } else if (typeof data === 'string') {
      rawBuffer = new TextEncoder().encode(data).buffer;
    } else {
      rawBuffer = data;
    }
    const base64Data = arrayBufferToBase64(rawBuffer);
    const res = await callWorkspaceBridge<{
      file: {
        id: string;
        name: string;
        mimeType: string;
        modifiedTime: string;
        size?: number;
        webViewLink?: string;
      };
    }>({
      action: 'uploadFile',
      folderId,
      fileName,
      mimeType,
      base64Data,
      role,
      existingFileId: existingFileId ?? '',
    });
    return {
      id: res.file.id,
      name: res.file.name,
      mimeType: res.file.mimeType,
      modifiedTime: res.file.modifiedTime,
      size: Number(res.file.size ?? 0) || rawBuffer.byteLength,
      role,
      webViewLink: res.file.webViewLink,
    };
  }

  const metadata: Record<string, unknown> = {
    name: fileName,
    mimeType,
    appProperties: {
      appManaged: 'hr_attendance',
      appRole: role,
    },
  };
  if (!existingFileId) {
    metadata.parents = [folderId];
  }

  const contentBlob =
    data instanceof Blob
      ? data
      : typeof data === 'string'
      ? new Blob([data], { type: mimeType })
      : new Blob([data], { type: mimeType });

  const boundary = `hr_drive_boundary_${Date.now()}_${Math.random()
    .toString(36)
    .slice(2)}`;
  const multipartBody = new Blob(
    [
      `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n`,
      JSON.stringify(metadata),
      `\r\n--${boundary}\r\nContent-Type: ${mimeType}\r\n\r\n`,
      contentBlob,
      `\r\n--${boundary}--`,
    ],
    { type: `multipart/related; boundary=${boundary}` }
  );

  const url = existingFileId
    ? `${DRIVE_UPLOAD_BASE}/files/${encodeURIComponent(
        existingFileId
      )}?uploadType=multipart&supportsAllDrives=true&fields=id,name,mimeType,modifiedTime,size,appProperties,webViewLink`
    : `${DRIVE_UPLOAD_BASE}/files?uploadType=multipart&supportsAllDrives=true&fields=id,name,mimeType,modifiedTime,size,appProperties,webViewLink`;

  const resp = await driveFetch(url, accessToken, {
    method: existingFileId ? 'PATCH' : 'POST',
    headers: {
      'Content-Type': `multipart/related; boundary=${boundary}`,
    },
    body: multipartBody,
  });

  const saved = (await resp.json()) as {
    id: string;
    name: string;
    mimeType: string;
    modifiedTime: string;
    size?: string;
    webViewLink?: string;
  };

  return {
    id: saved.id,
    name: saved.name,
    mimeType: saved.mimeType,
    modifiedTime: saved.modifiedTime,
    size: Number(saved.size ?? 0) || contentBlob.size,
    role,
    webViewLink: saved.webViewLink,
  };
}

export async function downloadDriveFileBuffer(
  accessToken: string,
  fileId: string
): Promise<ArrayBuffer> {
  if (isWorkspaceBridgeToken(accessToken)) {
    const res = await callWorkspaceBridge<{ base64: string }>({
      action: 'downloadFile',
      fileId,
    });
    return base64ToArrayBuffer(res.base64 || '');
  }

  const resp = await driveFetch(
    `${DRIVE_API_BASE}/files/${encodeURIComponent(
      fileId
    )}?alt=media&supportsAllDrives=true`,
    accessToken
  );
  return resp.arrayBuffer();
}

export async function downloadDriveArchive(
  accessToken: string,
  fileId: string
): Promise<DailyAuditSnapshot[]> {
  let parsed: unknown;
  if (isWorkspaceBridgeToken(accessToken)) {
    const buf = await downloadDriveFileBuffer(accessToken, fileId);
    const text = new TextDecoder('utf-8').decode(buf);
    parsed = JSON.parse(text) as unknown;
  } else {
    const resp = await driveFetch(
      `${DRIVE_API_BASE}/files/${encodeURIComponent(
        fileId
      )}?alt=media&supportsAllDrives=true`,
      accessToken
    );
    parsed = (await resp.json()) as unknown;
  }
  if (Array.isArray(parsed)) {
    return parsed as DailyAuditSnapshot[];
  }
  if (
    parsed &&
    typeof parsed === 'object' &&
    'snapshots' in parsed &&
    Array.isArray((parsed as { snapshots?: unknown }).snapshots)
  ) {
    return (parsed as { snapshots: DailyAuditSnapshot[] }).snapshots;
  }
  return [];
}

export async function deleteDriveFile(
  accessToken: string,
  fileId: string
): Promise<void> {
  if (isWorkspaceBridgeToken(accessToken)) {
    await callWorkspaceBridge({
      action: 'deleteFile',
      fileId,
    });
    return;
  }

  await driveFetch(
    `${DRIVE_API_BASE}/files/${encodeURIComponent(
      fileId
    )}?supportsAllDrives=true`,
    accessToken,
    { method: 'DELETE' }
  );
}
