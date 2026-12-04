import * as XLSX from 'xlsx';
import type { ExcelEmployee } from '../types/attendance';
import { normalizeEmploymentType, normalizeThaiName } from './thaiPdfDecoder';

interface ColumnMapping {
  idCol: number;
  nameCol: number;
  positionCol: number;
  typeCol: number;
}

function detectColumns(headerRow: string[]): ColumnMapping {
  const lower = headerRow.map((h) => String(h ?? '').trim().toLowerCase());

  const findIndex = (
    patterns: string[],
    fallback: number,
    excludeIndices: number[] = []
  ): number => {
    const idx = lower.findIndex(
      (h, i) => !excludeIndices.includes(i) && patterns.some((p) => h.includes(p))
    );
    return idx >= 0 ? idx : fallback;
  };

  const idCol = findIndex(
    ['เลขตำแหน่ง', 'เลขที่ตำแหน่ง', 'รหัสพนักงาน', 'รหัสประจำตัว', 'รหัส', 'id', 'code'],
    0
  );
  const nameCol = findIndex(
    ['ชื่อ-สกุล', 'ชื่อ - นามสกุล', 'ชื่อ-นามสกุล', 'ชื่อ', 'name'],
    1,
    [idCol]
  );
  const typeCol = findIndex(
    ['ประเภท', 'กลุ่มบุคลากร', 'กลุ่ม', 'type', 'category'],
    3,
    [idCol, nameCol]
  );

  // Match exact position header first, then substring while strictly excluding ID columns ('เลข'/'รหัส')
  const exactPosIdx = lower.findIndex(
    (h, i) =>
      i !== idCol &&
      i !== nameCol &&
      i !== typeCol &&
      ['ตำแหน่ง', 'ชื่อตำแหน่ง', 'ตำแหน่งงาน', 'position', 'job title'].includes(h)
  );
  const partialPosIdx =
    exactPosIdx >= 0
      ? exactPosIdx
      : lower.findIndex(
          (h, i) =>
            i !== idCol &&
            i !== nameCol &&
            i !== typeCol &&
            !h.includes('เลข') &&
            !h.includes('รหัส') &&
            ['ตำแหน่ง', 'position', 'job'].some((p) => h.includes(p))
        );
  const positionCol = partialPosIdx >= 0 ? partialPosIdx : 2;

  return {
    idCol,
    nameCol,
    positionCol,
    typeCol,
  };
}

function cleanPositionId(raw: unknown): string {
  const str = String(raw ?? '').trim();
  if (!str) return '';
  // Strip accidental ".0" from Excel numeric cells and whitespace
  return str.replace(/\.0+$/, '').replace(/\s+/g, '');
}

export function parseExcelBuffer(
  buffer: ArrayBuffer,
  fileName: string
): ExcelEmployee[] {
  const isCsv = fileName.toLowerCase().endsWith('.csv');
  let workbook: XLSX.WorkBook;

  if (isCsv) {
    // Decode UTF-8 explicitly (handles Thai CSV with or without BOM cleanly)
    const decoder = new TextDecoder('utf-8');
    let text = decoder.decode(buffer);
    if (text.charCodeAt(0) === 0xfeff) {
      text = text.slice(1);
    }
    workbook = XLSX.read(text, { type: 'string', raw: true });
  } else {
    workbook = XLSX.read(buffer, { type: 'array', raw: false });
  }

  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) {
    throw new Error('ไม่พบแผ่นงาน (Sheet) ในไฟล์ Excel/CSV');
  }

  const sheet = workbook.Sheets[firstSheetName];
  const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    defval: '',
    blankrows: false,
  });

  if (rows.length < 2) {
    throw new Error('ไม่พบข้อมูลรายชื่อบุคลากรในไฟล์ที่อัปโหลด');
  }

  // Locate the header row within the first 10 rows
  let headerRowIndex = 0;
  for (let i = 0; i < Math.min(rows.length, 10); i++) {
    const rowStr = rows[i].map((c) => String(c ?? '')).join(' ');
    if (rowStr.includes('ชื่อ') || rowStr.includes('เลขตำแหน่ง') || rowStr.includes('รหัส')) {
      headerRowIndex = i;
      break;
    }
  }

  const headerRow = rows[headerRowIndex].map((c) => String(c ?? ''));
  const cols = detectColumns(headerRow);

  const employees: ExcelEmployee[] = [];
  for (let r = headerRowIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || row.length === 0) continue;

    const fullName = String(row[cols.nameCol] ?? '').trim();
    const positionId = cleanPositionId(row[cols.idCol]);
    const positionTitle = String(row[cols.positionCol] ?? '').trim();
    const rawEmploymentType = String(row[cols.typeCol] ?? '').trim();

    if (!fullName && !positionId) continue;

    employees.push({
      rowIndex: r + 1,
      positionId,
      fullName,
      normalizedName: normalizeThaiName(fullName),
      positionTitle: positionTitle || 'ไม่ระบุตำแหน่ง',
      employmentType: normalizeEmploymentType(rawEmploymentType),
      rawEmploymentType,
    });
  }

  return employees;
}
