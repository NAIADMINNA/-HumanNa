export const WORKSPACE_BRIDGE_TOKEN = '__WORKSPACE_BRIDGE__';

export interface WorkspaceBridgeStatus {
  enabled: boolean;
  hasUrl: boolean;
  hasSecret: boolean;
  reason?: 'ok' | 'missing_env' | 'invalid_url' | 'no_backend';
}

export function isWorkspaceBridgeToken(
  token: string | null | undefined
): boolean {
  return token === WORKSPACE_BRIDGE_TOKEN;
}

function resolveBridgeApiPath(subpath: string): string {
  const base =
    typeof import.meta !== 'undefined' && import.meta.env?.BASE_URL
      ? String(import.meta.env.BASE_URL)
      : '/';
  const normalizedBase = base.endsWith('/') ? base : `${base}/`;
  const cleanSub = subpath.replace(/^\/+/, '');
  return `${normalizedBase}${cleanSub}`;
}

export async function checkWorkspaceBridgeStatus(): Promise<WorkspaceBridgeStatus> {
  const candidateUrls = Array.from(
    new Set([
      resolveBridgeApiPath('api/workspace-bridge/status'),
      '/api/workspace-bridge/status',
    ])
  );

  for (const url of candidateUrls) {
    try {
      const resp = await fetch(url, {
        cache: 'no-store',
      });
      if (!resp.ok) continue;
      const contentType = resp.headers.get('content-type') ?? '';
      if (!contentType.includes('application/json')) continue;
      const data = (await resp.json()) as Partial<WorkspaceBridgeStatus>;
      const enabled = Boolean(data.enabled);
      const hasUrl = Boolean(data.hasUrl);
      const hasSecret = Boolean(data.hasSecret);
      const reason = enabled
        ? 'ok'
        : hasUrl && hasSecret
        ? 'invalid_url'
        : 'missing_env';
      return { enabled, hasUrl, hasSecret, reason };
    } catch {
      // Try next candidate
    }
  }

  return {
    enabled: false,
    hasUrl: false,
    hasSecret: false,
    reason: 'no_backend',
  };
}

export async function callWorkspaceBridge<T>(
  payload: Record<string, unknown>
): Promise<T> {
  const url = resolveBridgeApiPath('api/workspace-bridge');
  const resp = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    cache: 'no-store',
    body: JSON.stringify(payload),
  });

  const data = (await resp.json().catch(() => ({}))) as {
    error?: string;
    [key: string]: unknown;
  };

  if (!resp.ok) {
    throw new Error(
      data.error ||
        `ไม่สามารถเชื่อมต่อ Google Drive / Sheets ผ่านโหมดเชื่อมตรงได้ (HTTP ${resp.status})`
    );
  }

  return data as T;
}

export function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

export function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const binary = atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

export const APPS_SCRIPT_BRIDGE_TEMPLATE = `/**
 * ตัวเชื่อมตรง Google Drive & Google Sheets (ไม่ต้อง Login Google บนเครื่องอื่น)
 * วิธีติดตั้ง:
 * 1. เปิดไฟล์ Google Sheets "ฐานข้อมูลตรวจเวลาปฏิบัติงาน" -> เมนู ส่วนขยาย (Extensions) -> Apps Script
 * 2. ลบโค้ดเดิมออกทั้งหมด แล้ววางโค้ดนี้ลงไป
 * 3. เปลี่ยนค่า BRIDGE_SECRET ด้านล่างเป็นรหัสลับที่คุณตั้งเอง (ต้องตรงกับ GOOGLE_APPS_SCRIPT_SECRET ใน Settings > Secrets)
 * 4. กด "ทำให้ใช้งานได้" (Deploy) -> "การทำให้ใช้งานได้รายการใหม่" (New deployment)
 *    - ประเภท: เว็บแอป (Web app)
 *    - ดำเนินการในฐานะ (Execute as): ฉัน (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง (Who has access): ทุกคน (Anyone)
 * 5. คัดลอก URL เว็บแอป ไปใส่ใน GOOGLE_APPS_SCRIPT_URL ใน Settings > Secrets ของแอป
 */
const BRIDGE_SECRET = 'ตั้งรหัสลับของคุณที่นี่-ให้ตรงกับ-GOOGLE_APPS_SCRIPT_SECRET';

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const req = JSON.parse(raw);

    if (!BRIDGE_SECRET || req.secret !== BRIDGE_SECRET) {
      return jsonOut({ ok: false, error: 'Unauthorized' });
    }

    switch (req.action) {
      case 'getFolder':
        return jsonOut(handleGetFolder(req.folderId));
      case 'listFiles':
        return jsonOut(handleListFiles(req.folderId));
      case 'downloadFile':
        return jsonOut(handleDownloadFile(req.fileId));
      case 'uploadFile':
        return jsonOut(handleUploadFile(req));
      case 'deleteFile':
        return jsonOut(handleDeleteFile(req.fileId));
      case 'loadSheet':
        return jsonOut(handleLoadSheet(req.spreadsheetId));
      case 'syncSheet':
        return jsonOut(handleSyncSheet(req));
      default:
        return jsonOut({ ok: false, error: 'Unknown action: ' + req.action });
    }
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function handleGetFolder(folderId) {
  const folder = DriveApp.getFolderById(folderId);
  return {
    ok: true,
    folder: {
      id: folder.getId(),
      name: folder.getName(),
      webViewLink: folder.getUrl(),
    },
  };
}

function handleListFiles(folderId) {
  const folder = DriveApp.getFolderById(folderId);
  const files = [];
  const iter = folder.getFiles();
  while (iter.hasNext()) {
    const f = iter.next();
    if (f.isTrashed()) continue;
    files.push({
      id: f.getId(),
      name: f.getName(),
      mimeType: f.getMimeType(),
      modifiedTime: f.getLastUpdated().toISOString(),
      size: f.getSize() || 0,
      webViewLink: f.getUrl(),
    });
  }
  files.sort(function (a, b) {
    return a.modifiedTime < b.modifiedTime ? 1 : -1;
  });
  return {
    ok: true,
    folder: {
      id: folder.getId(),
      name: folder.getName(),
      webViewLink: folder.getUrl(),
    },
    files: files,
  };
}

function handleDownloadFile(fileId) {
  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  return {
    ok: true,
    id: file.getId(),
    name: file.getName(),
    mimeType: blob.getContentType() || file.getMimeType(),
    base64: Utilities.base64Encode(blob.getBytes()),
  };
}

function handleUploadFile(req) {
  const folder = DriveApp.getFolderById(req.folderId);
  const bytes = Utilities.base64Decode(req.base64Data || '');
  const mimeType = req.mimeType || 'application/octet-stream';
  const fileName = req.fileName || 'file';
  const isText = mimeType === 'application/json' || mimeType.indexOf('text/') === 0;

  let savedFile;
  if (req.existingFileId && isText) {
    savedFile = DriveApp.getFileById(req.existingFileId);
    savedFile.setName(fileName);
    savedFile.setContent(Utilities.newBlob(bytes, mimeType, fileName).getDataAsString('UTF-8'));
  } else {
    const blob = Utilities.newBlob(bytes, mimeType, fileName);
    savedFile = folder.createFile(blob);
    if (req.existingFileId) {
      try {
        DriveApp.getFileById(req.existingFileId).setTrashed(true);
      } catch (e) {
        // Ignore if old file is already removed
      }
    }
  }

  return {
    ok: true,
    file: {
      id: savedFile.getId(),
      name: savedFile.getName(),
      mimeType: savedFile.getMimeType(),
      modifiedTime: savedFile.getLastUpdated().toISOString(),
      size: savedFile.getSize() || bytes.length,
      webViewLink: savedFile.getUrl(),
    },
  };
}

function handleDeleteFile(fileId) {
  DriveApp.getFileById(fileId).setTrashed(true);
  return { ok: true };
}

function handleLoadSheet(spreadsheetId) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const sheets = ss.getSheets();
  const rosterSheet = ss.getSheetByName('รายชื่อบุคลากร') || sheets[0] || null;
  const recordsSheet = ss.getSheetByName('บันทึกเวลารายวัน');
  const plannedSheet = ss.getSheetByName('แผนการลาล่วงหน้า');

  const rosterRows =
    rosterSheet && rosterSheet.getLastRow() > 0
      ? rosterSheet.getDataRange().getDisplayValues()
      : [];
  const recordRows =
    recordsSheet &&
    recordsSheet !== rosterSheet &&
    recordsSheet.getLastRow() > 0
      ? recordsSheet.getDataRange().getDisplayValues()
      : [];
  const plannedLeaveRows =
    plannedSheet && plannedSheet.getLastRow() > 0
      ? plannedSheet.getDataRange().getDisplayValues()
      : [];

  return {
    ok: true,
    title: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    rosterRows: rosterRows,
    recordRows: recordRows,
    plannedLeaveRows: plannedLeaveRows,
  };
}

function handleSyncSheet(req) {
  const tabs = req.tabs || [];
  let ss;
  let createdNew = false;

  if (req.existingSpreadsheetId) {
    ss = SpreadsheetApp.openById(req.existingSpreadsheetId);
  } else {
    ss = SpreadsheetApp.create(req.spreadsheetTitle || 'ฐานข้อมูลตรวจเวลาปฏิบัติงาน');
    const folder = DriveApp.getFolderById(req.folderId);
    DriveApp.getFileById(ss.getId()).moveTo(folder);
    createdNew = true;
  }

  const requiredTitles = tabs.map(function (t) {
    return t.title;
  });

  // Rename single default tab (e.g. Sheet1) on brand-new spreadsheet
  const initialSheets = ss.getSheets();
  if (
    initialSheets.length === 1 &&
    requiredTitles.length > 0 &&
    requiredTitles.indexOf(initialSheets[0].getName()) === -1
  ) {
    initialSheets[0].setName(requiredTitles[0]);
  }

  for (let tIdx = 0; tIdx < tabs.length; tIdx++) {
    const tab = tabs[tIdx];
    const rows = tab.rows || [];
    let sheet = ss.getSheetByName(tab.title);
    if (!sheet) {
      sheet = ss.insertSheet(tab.title);
    }

    sheet.clearContents();
    if (rows.length === 0) continue;

    let maxCols = 1;
    for (let r = 0; r < rows.length; r++) {
      if (rows[r].length > maxCols) maxCols = rows[r].length;
    }

    const padded = rows.map(function (row) {
      const copy = row.slice();
      while (copy.length < maxCols) copy.push('');
      return copy;
    });

    // Preserve exact strings (dates, HH:MM times, leading-zero IDs) in non-numeric columns
    if (padded.length > 1) {
      for (let c = 0; c < maxCols; c++) {
        let allNumeric = true;
        let hasAnyValue = false;
        for (let r = 1; r < padded.length; r++) {
          const val = padded[r][c];
          if (val === '' || val === null || val === undefined) continue;
          hasAnyValue = true;
          if (typeof val !== 'number') {
            allNumeric = false;
            break;
          }
        }
        if (!hasAnyValue || !allNumeric) {
          sheet.getRange(2, c + 1, padded.length - 1, 1).setNumberFormat('@');
        }
      }
    }

    sheet.getRange(1, 1, padded.length, maxCols).setValues(padded);
    sheet.setFrozenRows(1);
    sheet
      .getRange(1, 1, 1, maxCols)
      .setBackground('#DEF0FF')
      .setFontColor('#143866')
      .setFontWeight('bold');
  }

  SpreadsheetApp.flush();

  return {
    ok: true,
    spreadsheetId: ss.getId(),
    spreadsheetTitle: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    createdNew: createdNew,
    updatedTabs: requiredTitles,
  };
}
`;
