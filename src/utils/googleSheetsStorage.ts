import type {
  AttendanceStatus,
  ExcelEmployee,
} from '../types/attendance';
import {
  normalizeDateKey,
  type DailyAuditSnapshot,
  type DailyEmployeeSnapshot,
} from './dailyArchive';
import {
  DEFAULT_SHEET_TITLE,
  DriveAuthExpiredError,
  GOOGLE_SHEET_MIME_TYPE,
} from './googleDriveStorage';
import { normalizeThaiName } from './thaiPdfDecoder';

const SHEETS_API_BASE = 'https://sheets.googleapis.com/v4/spreadsheets';
const DRIVE_API_BASE = 'https://www.googleapis.com/drive/v3';

export const SHEET_TAB_ROSTER = 'รายชื่อบุคลากร';
export const SHEET_TAB_DAILY_SUMMARY = 'สรุปรายวัน';
export const SHEET_TAB_DAILY_RECORDS = 'บันทึกเวลารายวัน';

export interface SpreadsheetSyncResult {
  spreadsheetId: string;
  spreadsheetTitle: string;
  spreadsheetUrl: string;
  createdNew: boolean;
  updatedTabs: string[];
}

interface SheetMetadataResponse {
  spreadsheetId: string;
  spreadsheetUrl?: string;
  properties?: {
    title?: string;
  };
  sheets?: Array<{
    properties?: {
      sheetId?: number;
      title?: string;
    };
  }>;
}

const STATUS_LABELS_TH: Record<AttendanceStatus, string> = {
  on_time: 'เข้างานทันเวลา',
  late: 'มาสาย',
  early_out: 'กลับก่อนเวลา',
  late_and_early_out: 'มาสายและกลับก่อนเวลา',
  incomplete_scan: 'ไม่พบสแกนเช้า/สแกนไม่ครบ',
  no_scan: 'ช่องเวลาว่าง (ไม่พบเวลาสแกน)',
  not_in_pdf: 'ไม่พบในไฟล์ PDF',
};

const VALID_STATUSES = new Set<AttendanceStatus>([
  'on_time',
  'late',
  'early_out',
  'late_and_early_out',
  'incomplete_scan',
  'no_scan',
  'not_in_pdf',
]);

async function googleApiFetch(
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
      // ignore json parse failure
    }
    if (resp.status === 403) {
      throw new Error(
        detail
          ? `ไม่สามารถเข้าถึง Google Sheets ได้ (403): ${detail}`
          : 'บัญชี Google นี้ยังไม่มีสิทธิ์แก้ไข Google Sheets ในโฟลเดอร์ปลายทาง กรุณาตรวจสอบสิทธิ์ Editor หรือเข้าสู่ระบบใหม่'
      );
    }
    throw new Error(
      detail
        ? `Google Sheets ตอบกลับผิดพลาด (${resp.status}): ${detail}`
        : `ไม่สามารถเชื่อมต่อ Google Sheets ได้ (HTTP ${resp.status})`
    );
  }
  return resp;
}

export function buildGoogleSheetUrl(spreadsheetId: string): string {
  return `https://docs.google.com/spreadsheets/d/${encodeURIComponent(
    spreadsheetId
  )}/edit`;
}

function escapeSheetNameForA1(tabName: string): string {
  return `'${tabName.replace(/'/g, "''")}'`;
}

function sanitizeDailyTabTitle(thaiDateLabel: string, dateKey: string): string {
  const base = (thaiDateLabel || dateKey).replace(/[\\/?*[\]:]/g, '-').trim();
  return `วัน ${base}`.slice(0, 90);
}

/**
 * Create a new Google Spreadsheet directly inside the target Drive folder
 * using Drive API v3 (supports Shared Drives and shared folders).
 */
export async function createGoogleSheetInFolder(params: {
  accessToken: string;
  folderId: string;
  title?: string;
}): Promise<{ id: string; name: string; webViewLink: string }> {
  const { accessToken, folderId, title = DEFAULT_SHEET_TITLE } = params;
  const resp = await googleApiFetch(
    `${DRIVE_API_BASE}/files?supportsAllDrives=true&fields=id,name,webViewLink`,
    accessToken,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        name: title,
        mimeType: GOOGLE_SHEET_MIME_TYPE,
        parents: [folderId],
        appProperties: {
          appManaged: 'hr_attendance',
          appRole: 'google_sheet',
        },
      }),
    }
  );
  const created = (await resp.json()) as {
    id: string;
    name?: string;
    webViewLink?: string;
  };
  return {
    id: created.id,
    name: created.name || title,
    webViewLink: created.webViewLink || buildGoogleSheetUrl(created.id),
  };
}

async function fetchSpreadsheetMetadata(
  accessToken: string,
  spreadsheetId: string
): Promise<SheetMetadataResponse> {
  const resp = await googleApiFetch(
    `${SHEETS_API_BASE}/${encodeURIComponent(
      spreadsheetId
    )}?fields=spreadsheetId,spreadsheetUrl,properties.title,sheets.properties(sheetId,title)`,
    accessToken
  );
  return (await resp.json()) as SheetMetadataResponse;
}

async function ensureTabsExist(
  accessToken: string,
  spreadsheetId: string,
  requiredTabs: string[]
): Promise<{
  title: string;
  spreadsheetUrl: string;
  sheetIdByTitle: Map<string, number>;
}> {
  const meta = await fetchSpreadsheetMetadata(accessToken, spreadsheetId);
  const existingSheets = meta.sheets ?? [];
  const sheetIdByTitle = new Map<string, number>();

  for (const s of existingSheets) {
    if (s.properties?.title && typeof s.properties.sheetId === 'number') {
      sheetIdByTitle.set(s.properties.title, s.properties.sheetId);
    }
  }

  const missingTabs = requiredTabs.filter((t) => !sheetIdByTitle.has(t));
  const requests: Array<Record<string, unknown>> = [];

  // If this is a brand-new default spreadsheet with only 1 generic tab (e.g. Sheet1 / แผ่นงาน1),
  // rename that first tab to the first missing tab instead of leaving an empty Sheet1 behind.
  const firstSheet = existingSheets[0]?.properties;
  let startIdx = 0;
  if (
    existingSheets.length === 1 &&
    firstSheet &&
    typeof firstSheet.sheetId === 'number' &&
    firstSheet.title &&
    !requiredTabs.includes(firstSheet.title) &&
    missingTabs.length > 0
  ) {
    requests.push({
      updateSheetProperties: {
        properties: {
          sheetId: firstSheet.sheetId,
          title: missingTabs[0],
          gridProperties: { frozenRowCount: 1 },
        },
        fields: 'title,gridProperties.frozenRowCount',
      },
    });
    sheetIdByTitle.set(missingTabs[0], firstSheet.sheetId);
    startIdx = 1;
  }

  for (let i = startIdx; i < missingTabs.length; i++) {
    requests.push({
      addSheet: {
        properties: {
          title: missingTabs[i],
          gridProperties: { frozenRowCount: 1 },
        },
      },
    });
  }

  if (requests.length > 0) {
    const batchResp = await googleApiFetch(
      `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ requests }),
      }
    );
    const batchData = (await batchResp.json()) as {
      replies?: Array<{
        addSheet?: { properties?: { sheetId?: number; title?: string } };
      }>;
    };
    for (const reply of batchData.replies ?? []) {
      const props = reply.addSheet?.properties;
      if (props?.title && typeof props.sheetId === 'number') {
        sheetIdByTitle.set(props.title, props.sheetId);
      }
    }
  }

  return {
    title: meta.properties?.title || DEFAULT_SHEET_TITLE,
    spreadsheetUrl: meta.spreadsheetUrl || buildGoogleSheetUrl(spreadsheetId),
    sheetIdByTitle,
  };
}

async function styleHeaderRows(
  accessToken: string,
  spreadsheetId: string,
  sheetIds: number[]
): Promise<void> {
  if (sheetIds.length === 0) return;
  const requests = sheetIds.map((sheetId) => ({
    repeatCell: {
      range: {
        sheetId,
        startRowIndex: 0,
        endRowIndex: 1,
      },
      cell: {
        userEnteredFormat: {
          backgroundColor: { red: 0.87, green: 0.94, blue: 1.0 },
          textFormat: {
            bold: true,
            foregroundColor: { red: 0.08, green: 0.22, blue: 0.4 },
          },
        },
      },
      fields: 'userEnteredFormat(backgroundColor,textFormat)',
    },
  }));

  try {
    await googleApiFetch(
      `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ requests }),
      }
    );
  } catch {
    // Non-critical styling error; data is already written
  }
}

/**
 * Sync master roster and daily attendance snapshots into Google Sheets inside the target Drive folder.
 */
export async function syncAttendanceToGoogleSheet(params: {
  accessToken: string;
  folderId: string;
  existingSpreadsheetId?: string;
  spreadsheetTitle?: string;
  roster: ExcelEmployee[];
  snapshots: DailyAuditSnapshot[];
  includeDailyTabsForDateKeys?: string[];
}): Promise<SpreadsheetSyncResult> {
  const {
    accessToken,
    folderId,
    existingSpreadsheetId,
    spreadsheetTitle = DEFAULT_SHEET_TITLE,
    roster,
    snapshots,
    includeDailyTabsForDateKeys,
  } = params;

  let spreadsheetId = existingSpreadsheetId;
  let createdNew = false;

  if (!spreadsheetId) {
    const created = await createGoogleSheetInFolder({
      accessToken,
      folderId,
      title: spreadsheetTitle,
    });
    spreadsheetId = created.id;
    createdNew = true;
  }

  const requiredTabs: string[] = [];
  if (roster.length > 0) requiredTabs.push(SHEET_TAB_ROSTER);
  if (snapshots.length > 0) {
    requiredTabs.push(SHEET_TAB_DAILY_SUMMARY, SHEET_TAB_DAILY_RECORDS);
  }
  if (requiredTabs.length === 0) {
    requiredTabs.push(SHEET_TAB_ROSTER);
  }

  // Also create/update human-readable per-day tabs for selected/recent snapshots (up to 5 latest)
  const targetDailySnapshots = includeDailyTabsForDateKeys
    ? snapshots.filter((s) => includeDailyTabsForDateKeys.includes(s.dateKey))
    : snapshots.slice(-5);

  const dailyTabEntries = targetDailySnapshots.map((snap) => ({
    snap,
    tabName: sanitizeDailyTabTitle(snap.thaiDateLabel, snap.dateKey),
  }));

  for (const entry of dailyTabEntries) {
    if (!requiredTabs.includes(entry.tabName)) {
      requiredTabs.push(entry.tabName);
    }
  }

  const { title, spreadsheetUrl, sheetIdByTitle } = await ensureTabsExist(
    accessToken,
    spreadsheetId,
    requiredTabs
  );

  // Clear tabs before writing so stale trailing rows never remain
  const rangesToClear = requiredTabs.map(
    (tab) => `${escapeSheetNameForA1(tab)}!A:Z`
  );
  await googleApiFetch(
    `${SHEETS_API_BASE}/${encodeURIComponent(
      spreadsheetId
    )}/values:batchClear`,
    accessToken,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ranges: rangesToClear }),
    }
  );

  const valueData: Array<{ range: string; values: Array<Array<string | number>> }> =
    [];

  if (roster.length > 0) {
    const rosterRows: Array<Array<string | number>> = [
      ['เลขตำแหน่ง', 'ชื่อ-สกุล', 'ตำแหน่ง', 'ประเภท', 'ลำดับแถว'],
      ...roster.map((emp) => [
        emp.positionId || '',
        emp.fullName || '',
        emp.positionTitle || '',
        emp.employmentType || '',
        emp.rowIndex,
      ]),
    ];
    valueData.push({
      range: `${escapeSheetNameForA1(SHEET_TAB_ROSTER)}!A1`,
      values: rosterRows,
    });
  }

  if (snapshots.length > 0) {
    const sortedSnapshots = [...snapshots].sort((a, b) =>
      a.dateKey.localeCompare(b.dateKey)
    );

    const summaryRows: Array<Array<string | number>> = [
      [
        'วันที่',
        'รหัสวันที่',
        'ไฟล์ PDF',
        'บุคลากรทั้งหมด',
        'มาทันเวลา',
        'มาสาย',
        'กลับก่อนเวลา',
        'ไม่พบสแกนเช้า/ไม่ครบ',
        'ช่องเวลาว่าง',
        'ไม่พบใน PDF',
        'รอชี้แจง',
        'อัปเดตล่าสุด',
      ],
      ...sortedSnapshots.map((s) => [
        s.thaiDateLabel,
        s.dateKey,
        s.pdfFileName,
        s.totalExcel,
        s.onTime,
        s.late,
        s.earlyOut,
        s.incompleteScan,
        s.noScan,
        s.notInPdf,
        s.unresolvedCount,
        s.savedAt,
      ]),
    ];
    valueData.push({
      range: `${escapeSheetNameForA1(SHEET_TAB_DAILY_SUMMARY)}!A1`,
      values: summaryRows,
    });

    const recordRows: Array<Array<string | number>> = [
      [
        'รหัสวันที่',
        'วันที่',
        'รหัสอ้างอิง',
        'เลขตำแหน่ง',
        'ชื่อ-สกุล',
        'ประเภท',
        'ตำแหน่ง',
        'เวลาเข้า',
        'เวลาออก',
        'นาทีสาย',
        'นาทีกลับก่อน',
        'นาทีทำงาน',
        'สถานะ',
        'รหัสสถานะ',
        'หมายเหตุ',
        'ไฟล์ PDF',
        'อัปเดตล่าสุด',
      ],
    ];

    for (const s of sortedSnapshots) {
      for (const r of s.records) {
        recordRows.push([
          s.dateKey,
          s.thaiDateLabel,
          r.resolvedId || '',
          r.positionId || '',
          r.fullName || '',
          r.employmentType || '',
          r.positionTitle || '',
          r.firstTime ?? '',
          r.lastTime ?? '',
          r.lateMinutes ?? 0,
          r.earlyLeaveMinutes ?? 0,
          r.workMinutes ?? '',
          STATUS_LABELS_TH[r.status] || r.status,
          r.status,
          r.remark || '',
          s.pdfFileName,
          s.savedAt,
        ]);
      }
    }

    valueData.push({
      range: `${escapeSheetNameForA1(SHEET_TAB_DAILY_RECORDS)}!A1`,
      values: recordRows,
    });

    // Individual day tabs for quick human viewing in Google Sheets (no position ID clutter)
    for (const { snap, tabName } of dailyTabEntries) {
      const dayRows: Array<Array<string | number>> = [
        [
          'ลำดับ',
          'ชื่อ-สกุล',
          'ประเภท',
          'ตำแหน่ง',
          'เวลาเข้า',
          'เวลาออก',
          'มาสาย (นาที)',
          'สถานะ',
          'หมายเหตุ',
        ],
        ...snap.records.map((r, idx) => [
          idx + 1,
          r.fullName || '',
          r.employmentType || '',
          r.positionTitle || '',
          r.firstTime ?? '-',
          r.lastTime ?? '-',
          r.lateMinutes > 0 ? r.lateMinutes : 0,
          STATUS_LABELS_TH[r.status] || r.status,
          r.remark || '',
        ]),
      ];
      valueData.push({
        range: `${escapeSheetNameForA1(tabName)}!A1`,
        values: dayRows,
      });
    }
  }

  if (valueData.length > 0) {
    await googleApiFetch(
      `${SHEETS_API_BASE}/${encodeURIComponent(
        spreadsheetId
      )}/values:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          valueInputOption: 'USER_ENTERED',
          data: valueData,
        }),
      }
    );
  }

  const styledSheetIds = requiredTabs
    .map((tab) => sheetIdByTitle.get(tab))
    .filter((id): id is number => typeof id === 'number');
  await styleHeaderRows(accessToken, spreadsheetId, styledSheetIds);

  return {
    spreadsheetId,
    spreadsheetTitle: title,
    spreadsheetUrl,
    createdNew,
    updatedTabs: requiredTabs,
  };
}

function parseRosterRows(rows: string[][]): ExcelEmployee[] {
  if (rows.length < 2) return [];
  const header = rows[0].map((c) => String(c ?? '').trim());

  const findCol = (patterns: RegExp[], fallback: number): number => {
    const idx = header.findIndex((h) => patterns.some((p) => p.test(h)));
    return idx >= 0 ? idx : fallback;
  };

  const posIdCol = findCol([/เลขตำแหน่ง|รหัส/], 0);
  const nameCol = findCol([/ชื่อ.*สกุล|ชื่อ/], 1);
  const titleCol = findCol([/^ตำแหน่ง$|ชื่อตำแหน่ง/], 2);
  const typeCol = findCol([/ประเภท/], 3);

  const employees: ExcelEmployee[] = [];
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i] ?? [];
    const fullName = String(row[nameCol] ?? '').replace(/\s+/g, ' ').trim();
    if (!fullName) continue;
    const rawPosId = String(row[posIdCol] ?? '').trim();
    const positionTitle =
      String(row[titleCol] ?? '').trim() || 'ไม่ระบุตำแหน่ง';
    const employmentType =
      String(row[typeCol] ?? '').trim() || 'ไม่ระบุประเภท';

    employees.push({
      rowIndex: i + 1,
      positionId: rawPosId,
      fullName,
      normalizedName: normalizeThaiName(fullName),
      positionTitle,
      employmentType,
      rawEmploymentType: employmentType,
    });
  }
  return employees;
}

function parseDailyRecordRows(rows: string[][]): DailyAuditSnapshot[] {
  if (rows.length < 2) return [];

  const grouped = new Map<
    string,
    {
      dateKey: string;
      thaiDateLabel: string;
      pdfFileName: string;
      savedAt: string;
      records: DailyEmployeeSnapshot[];
    }
  >();

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i] ?? [];
    const dateKeyRaw = String(row[0] ?? '').trim();
    const thaiLabelRaw = String(row[1] ?? '').trim();
    const resolvedId = String(row[2] ?? '').trim();
    const positionId = String(row[3] ?? '').trim();
    const fullName = String(row[4] ?? '').trim();
    if (!dateKeyRaw || !fullName) continue;

    const employmentType = String(row[5] ?? '').trim() || 'ไม่ระบุประเภท';
    const positionTitle = String(row[6] ?? '').trim() || 'ไม่ระบุตำแหน่ง';
    const firstTime = String(row[7] ?? '').trim() || null;
    const lastTime = String(row[8] ?? '').trim() || null;
    const lateMinutes = Number(row[9] ?? 0) || 0;
    const earlyLeaveMinutes = Number(row[10] ?? 0) || 0;
    const workMinutesRaw = String(row[11] ?? '').trim();
    const workMinutes = workMinutesRaw ? Number(workMinutesRaw) || null : null;
    const statusCode = String(row[13] ?? '').trim() as AttendanceStatus;
    const status: AttendanceStatus = VALID_STATUSES.has(statusCode)
      ? statusCode
      : firstTime
      ? lateMinutes > 0
        ? 'late'
        : 'on_time'
      : 'no_scan';
    const remark = String(row[14] ?? '').trim();
    const pdfFileName = String(row[15] ?? '').trim() || 'Google Sheets';
    const savedAt = String(row[16] ?? '').trim() || new Date().toISOString();

    let group = grouped.get(dateKeyRaw);
    if (!group) {
      group = {
        dateKey: dateKeyRaw,
        thaiDateLabel: thaiLabelRaw || dateKeyRaw,
        pdfFileName,
        savedAt,
        records: [],
      };
      grouped.set(dateKeyRaw, group);
    }

    const recKey = `${positionId || resolvedId || fullName}_${group.records.length}`;
    group.records.push({
      key: recKey,
      positionId,
      resolvedId,
      fullName,
      positionTitle,
      employmentType,
      firstTime,
      lastTime,
      workMinutes,
      lateMinutes,
      earlyLeaveMinutes,
      status,
      remark,
    });
  }

  const snapshots: DailyAuditSnapshot[] = [];
  for (const g of grouped.values()) {
    // Convert YYYY-MM-DD -> DD/MM/YYYY for rawDate
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(g.dateKey);
    const rawDate = m ? `${m[3]}/${m[2]}/${m[1]}` : g.thaiDateLabel;
    const normalized = normalizeDateKey(rawDate);

    let onTime = 0;
    let late = 0;
    let earlyOut = 0;
    let incompleteScan = 0;
    let noScan = 0;
    let notInPdf = 0;
    let unresolvedCount = 0;

    for (const r of g.records) {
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
          r.status === 'incomplete_scan' ||
          r.status === 'no_scan' ||
          r.status === 'early_out' ||
          r.status === 'late_and_early_out') &&
        !r.remark.trim()
      ) {
        unresolvedCount++;
      }
    }

    snapshots.push({
      dateKey: g.dateKey,
      rawDate,
      thaiDateLabel: g.thaiDateLabel || normalized.thaiDateLabel,
      monthKey: normalized.monthKey,
      savedAt: g.savedAt,
      pdfFileName: g.pdfFileName,
      totalExcel: g.records.length,
      totalPdf: g.records.filter((r) => r.status !== 'not_in_pdf').length,
      onTime,
      late,
      earlyOut,
      incompleteScan,
      noScan,
      notInPdf,
      unresolvedCount,
      records: g.records,
    });
  }

  return snapshots.sort((a, b) => a.dateKey.localeCompare(b.dateKey));
}

/**
 * Load roster and/or daily snapshots back from a Google Sheet.
 * Always inspects spreadsheet metadata first instead of assuming "Sheet1".
 */
export async function loadAttendanceFromGoogleSheet(
  accessToken: string,
  spreadsheetId: string
): Promise<{
  title: string;
  spreadsheetUrl: string;
  roster: ExcelEmployee[];
  snapshots: DailyAuditSnapshot[];
}> {
  const meta = await fetchSpreadsheetMetadata(accessToken, spreadsheetId);
  const tabTitles = (meta.sheets ?? [])
    .map((s) => s.properties?.title)
    .filter((t): t is string => Boolean(t));

  const rangesToFetch: string[] = [];
  const rosterTab = tabTitles.includes(SHEET_TAB_ROSTER)
    ? SHEET_TAB_ROSTER
    : tabTitles[0];
  const recordsTab = tabTitles.includes(SHEET_TAB_DAILY_RECORDS)
    ? SHEET_TAB_DAILY_RECORDS
    : null;

  if (rosterTab) {
    rangesToFetch.push(`${escapeSheetNameForA1(rosterTab)}!A:F`);
  }
  if (recordsTab && recordsTab !== rosterTab) {
    rangesToFetch.push(`${escapeSheetNameForA1(recordsTab)}!A:Q`);
  }

  if (rangesToFetch.length === 0) {
    return {
      title: meta.properties?.title || DEFAULT_SHEET_TITLE,
      spreadsheetUrl: meta.spreadsheetUrl || buildGoogleSheetUrl(spreadsheetId),
      roster: [],
      snapshots: [],
    };
  }

  const params = new URLSearchParams();
  for (const r of rangesToFetch) {
    params.append('ranges', r);
  }

  const resp = await googleApiFetch(
    `${SHEETS_API_BASE}/${encodeURIComponent(
      spreadsheetId
    )}/values:batchGet?${params.toString()}`,
    accessToken
  );
  const data = (await resp.json()) as {
    valueRanges?: Array<{ range?: string; values?: string[][] }>;
  };

  const valueRanges = data.valueRanges ?? [];
  const rosterRows = valueRanges[0]?.values ?? [];
  const recordRows = recordsTab ? valueRanges[1]?.values ?? [] : [];

  return {
    title: meta.properties?.title || DEFAULT_SHEET_TITLE,
    spreadsheetUrl: meta.spreadsheetUrl || buildGoogleSheetUrl(spreadsheetId),
    roster: parseRosterRows(rosterRows),
    snapshots: parseDailyRecordRows(recordRows),
  };
}
