/**
 * Decodes garbled Thai text produced by Crystal Reports / legacy Thai Windows
 * PDF generators (commonly exported by fingerprint attendance machines).
 * Also provides Thai name prefix stripping and similarity scoring for fallback matching.
 */

const CRYSTAL_MULTI_MAP: ReadonlyArray<readonly [string, string]> = [
  ['Îา', 'ำ'],
  ['ฏิ·', 'ฏิ'],
  ['ดิ์', 'ด'],
  ['ธิ์', 'ธ'],
  ['ถิ่', 'ถ'],
  ['ศั', 'ศ'],
  ['ชำ', 'ช'],
  ['อั', 'อ'],
  ['ณิ', 'ณ'],
  ['ภั', 'ภ'],
  ['ปิ', 'ป'],
  ['ม์', 'ม'],
  ['ษ์', 'ษ'],
  ['ผ่', 'ผ'],
];

const CRYSTAL_CHAR_MAP: Readonly<Record<string, string>> = {
  '´': 'ั',
  '·': 'ิ',
  '¸': 'ี',
  '¹': 'ึ',
  'º': 'ื',
  '»': 'ุ',
  '¼': 'ู',
  'Î': 'ำ',
  r: '์',
  'Í': '์',
  n: '่',
  'É': '่',
  o: '้',
  'Ê': '้',
  p: '๊',
  'È': '็',
};

const CORRUPTION_DETECT_REGEX =
  /[´·¸¹º»¼ÎÈÉÊÍ]|[ก-ฮ\u0E31\u0E34-\u0E3A][rno]|[ก-ฮ]p/;

export function hasCrystalReportsSignature(text: string): boolean {
  return CORRUPTION_DETECT_REGEX.test(text);
}

export function decodeThaiCrystalPdf(
  text: string,
  forceDecode = false
): string {
  if (!text) return '';
  if (!forceDecode && !CORRUPTION_DETECT_REGEX.test(text)) {
    return text.replace(/\s+/g, ' ').trim();
  }

  let s = text;
  for (const [corrupted, fixed] of CRYSTAL_MULTI_MAP) {
    s = s.split(corrupted).join(fixed);
  }

  let out = '';
  for (const ch of s) {
    out += CRYSTAL_CHAR_MAP[ch] ?? ch;
  }

  // Clean accidental double sara am artifacts if any remain
  out = out.replace(/ำา/g, 'ำ').replace(/\s+/g, ' ').trim();
  return out;
}

const THAI_PREFIX_REGEX =
  /^(ว่าที่ร้อยเอกหญิง|ว่าที่ร้อยโทหญิง|ว่าที่ร้อยตรีหญิง|ว่าที่ร้อยเอก|ว่าที่ร้อยโท|ว่าที่ร้อยตรี|พันตำรวจเอก|พันตำรวจโท|พันตำรวจตรี|ร้อยตำรวจเอก|ร้อยตำรวจโท|ร้อยตำรวจตรี|นางสาว|น\.ส\.|นาง|นาย|ดร\.|ผศ\.|รศ\.|ศ\.)\s*/;

export function stripThaiPrefix(fullName: string): string {
  return fullName.trim().replace(THAI_PREFIX_REGEX, '').replace(/\s+/g, ' ').trim();
}

export function normalizeThaiName(name: string): string {
  return stripThaiPrefix(name)
    .normalize('NFC')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Strips Thai tone marks & silent markers for fuzzy spelling comparison
 * (catches minor differences like เนียมขัน vs เนียมขันธ์ or เจียมวงษ์ vs เจียงวงศ์).
 */
export function stripThaiDiacritics(name: string): string {
  return normalizeThaiName(name)
    .replace(/[\u0E31\u0E34-\u0E3A\u0E47-\u0E4E]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export function levenshteinDistance(a: string, b: string): number {
  if (a === b) return 0;
  if (!a.length) return b.length;
  if (!b.length) return a.length;

  const dp: number[] = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    let prev = dp[0];
    dp[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const temp = dp[j];
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[j] = Math.min(dp[j] + 1, dp[j - 1] + 1, prev + cost);
      prev = temp;
    }
  }
  return dp[b.length];
}

export function computeNameSimilarity(nameA: string, nameB: string): number {
  const normA = normalizeThaiName(nameA);
  const normB = normalizeThaiName(nameB);
  if (!normA || !normB) return 0;
  if (normA === normB) return 1;

  // Handle truncated surname in fingerprint machine (e.g., "เมขลา อุดมสิ" vs "เมขลา อุดมสิริสถาพร")
  const [firstA, ...restA] = normA.split(' ');
  const [firstB, ...restB] = normB.split(' ');
  const lastA = restA.join(' ');
  const lastB = restB.join(' ');
  if (firstA && firstA === firstB && lastA && lastB) {
    if (lastA.startsWith(lastB) || lastB.startsWith(lastA)) {
      return 0.94;
    }
  }

  const maxLen = Math.max(normA.length, normB.length);
  const dist = levenshteinDistance(normA, normB);
  const baseScore = 1 - dist / maxLen;

  const bareA = stripThaiDiacritics(normA);
  const bareB = stripThaiDiacritics(normB);
  const bareScore =
    1 - levenshteinDistance(bareA, bareB) / Math.max(bareA.length, bareB.length, 1);

  return Math.max(baseScore, bareScore * 0.96);
}

export function normalizeEmploymentType(raw: string): string {
  const cleaned = raw.trim();
  if (!cleaned) return 'ไม่ระบุประเภท';
  // Fix known common typo in Thai HR spreadsheets ("ข้าราการ" -> "ข้าราชการ")
  if (cleaned === 'ข้าราการ') return 'ข้าราชการ';
  return cleaned;
}
