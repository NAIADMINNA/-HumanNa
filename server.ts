import 'dotenv/config';
import express from 'express';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = Number(process.env.PORT) || 3000;

app.use(express.json({ limit: '25mb' }));

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error(
      'ยังไม่ได้ตั้งค่า GEMINI_API_KEY กรุณาตรวจสอบที่เมนู Settings > Secrets'
    );
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

interface OcrPdfRow {
  employeeId: string;
  fullName: string;
  date: string;
  firstTime: string;
  lastTime: string;
}

app.post('/api/ocr-pdf', async (req, res) => {
  try {
    const { pdfBase64, pageCount } = req.body as {
      pdfBase64?: string;
      pageCount?: number;
    };

    if (!pdfBase64 || typeof pdfBase64 !== 'string') {
      res.status(400).json({ error: 'กรุณาส่งข้อมูลไฟล์ PDF (pdfBase64)' });
      return;
    }

    // Basic size guard (~20MB raw PDF max)
    if (pdfBase64.length > 28 * 1024 * 1024) {
      res.status(413).json({
        error: 'ไฟล์ PDF มีขนาดใหญ่เกินไปสำหรับการอ่านด้วย AI กรุณาแบ่งไฟล์ให้เล็กลง',
      });
      return;
    }

    const ai = getGeminiClient();

    const promptText = [
      'อ่านข้อมูลพนักงานทุกคนจากรายงานเวลาสแกนในไฟล์ PDF นี้ทุกหน้าให้ครบถ้วน 100% (อย่าข้ามคนใดคนหนึ่ง)',
      'ข้อควรระวังสำคัญ:',
      '1. อ่าน "รหัสพนักงาน" (ตัวเลข 5-8 หลัก) และ "ชื่อ - นามสกุล" ภาษาไทยให้สะกดถูกต้องตรงตามที่ปรากฏบนหน้ากระดาษทุกตัวอักษร สระ และวรรณยุกต์ (ห้ามเติมคำนำหน้าชื่อหากในเอกสารไม่มี)',
      '2. ระวังพนักงานที่อยู่บรรทัดสุดท้ายของแต่ละหน้า ซึ่งวันที่และเวลาอาจไปขึ้นต้นในหน้าถัดไป ให้เชื่อมวันที่และเวลากลับมาใส่ให้ตรงคนนั้นด้วย',
      '3. ถ้าพนักงานคนใดไม่มีเวลาสแกน ให้ส่งค่า "" (สตริงว่าง) ใน firstTime และ lastTime',
      '4. ถ้ามีเวลาสแกนเพียง 1 ครั้ง ให้ใส่ค่านั้นใน firstTime และให้ lastTime เป็น ""',
      pageCount ? `เอกสารนี้มีทั้งหมด ${pageCount} หน้า กรุณาอ่านให้ครบทุกหน้า` : '',
    ]
      .filter(Boolean)
      .join('\n');

    const response = await ai.models.generateContent({
      model: 'gemini-4-hydrogen',
      contents: {
        parts: [
          {
            inlineData: {
              mimeType: 'application/pdf',
              data: pdfBase64,
            },
          },
          { text: promptText },
        ],
      },
      config: {
        thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
        responseMimeType: 'application/json',
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            dateRange: {
              type: Type.STRING,
              description: 'ช่วงวันที่ของรายงานตามที่ปรากฏบนหัวเอกสาร เช่น 30/11/2569',
            },
            rows: {
              type: Type.ARRAY,
              description: 'รายการพนักงานและเวลาสแกนทุกคนในเอกสาร',
              items: {
                type: Type.OBJECT,
                properties: {
                  employeeId: {
                    type: Type.STRING,
                    description: 'รหัสพนักงาน เช่น 301074',
                  },
                  fullName: {
                    type: Type.STRING,
                    description: 'ชื่อ-นามสกุลภาษาไทยที่ถูกต้องครบถ้วนตามภาพในเอกสาร',
                  },
                  date: {
                    type: Type.STRING,
                    description: 'วันที่ของแถวข้อมูล เช่น 30/11/2026',
                  },
                  firstTime: {
                    type: Type.STRING,
                    description: 'เวลาแรก HH:MM หรือสตริงว่างหากไม่มี',
                  },
                  lastTime: {
                    type: Type.STRING,
                    description: 'เวลาสุดท้าย HH:MM หรือสตริงว่างหากไม่มี',
                  },
                },
                required: ['employeeId', 'fullName', 'date', 'firstTime', 'lastTime'],
              },
            },
          },
          required: ['dateRange', 'rows'],
        },
      },
    });

    const rawText = (response.text ?? '').trim();
    if (!rawText) {
      res.status(502).json({ error: 'AI ไม่สามารถอ่านข้อมูลจากไฟล์ PDF นี้ได้' });
      return;
    }

    const parsed = JSON.parse(rawText) as {
      dateRange?: string;
      rows?: OcrPdfRow[];
    };

    const rows = Array.isArray(parsed.rows)
      ? parsed.rows
          .filter((r) => r && r.employeeId && r.fullName)
          .map((r) => ({
            employeeId: String(r.employeeId).trim(),
            fullName: String(r.fullName).replace(/\s+/g, ' ').trim(),
            date: String(r.date ?? '').trim(),
            firstTime: String(r.firstTime ?? '').trim() || null,
            lastTime: String(r.lastTime ?? '').trim() || null,
          }))
      : [];

    res.json({
      dateRange: parsed.dateRange ?? '',
      rows,
    });
  } catch (err) {
    const message =
      err instanceof Error
        ? err.message
        : 'เกิดข้อผิดพลาดขณะเรียกใช้ Gemini Vision OCR';
    res.status(500).json({ error: message });
  }
});

const ALLOWED_BRIDGE_ACTIONS = new Set([
  'getFolder',
  'listFiles',
  'downloadFile',
  'uploadFile',
  'deleteFile',
  'loadSheet',
  'syncSheet',
]);

const DRIVE_ID_REGEX = /^[a-zA-Z0-9_-]{10,120}$/;

function getValidatedAppsScriptConfig(): {
  url: string;
  secret: string;
} | null {
  const rawUrl = (process.env.GOOGLE_APPS_SCRIPT_URL ?? '').trim();
  const secret = (process.env.GOOGLE_APPS_SCRIPT_SECRET ?? '').trim();
  if (!rawUrl || !secret) return null;

  try {
    const parsed = new URL(rawUrl);
    if (parsed.protocol !== 'https:') return null;
    const isAllowedHost =
      parsed.hostname === 'script.google.com' ||
      parsed.hostname === 'script.googleusercontent.com';
    const isAllowedPath =
      parsed.pathname.startsWith('/macros/s/') ||
      /^\/a\/macros\/[^/]+\/s\//.test(parsed.pathname);
    if (!isAllowedHost || !isAllowedPath) {
      return null;
    }
    return { url: parsed.toString(), secret };
  } catch {
    return null;
  }
}

function isValidOptionalDriveId(value: unknown): boolean {
  if (value === undefined || value === null || value === '') return true;
  return typeof value === 'string' && DRIVE_ID_REGEX.test(value.trim());
}

const handleBridgeStatus: express.RequestHandler = (_req, res) => {
  res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate');
  const cfg = getValidatedAppsScriptConfig();
  res.json({
    enabled: Boolean(cfg),
    hasUrl: Boolean((process.env.GOOGLE_APPS_SCRIPT_URL ?? '').trim()),
    hasSecret: Boolean((process.env.GOOGLE_APPS_SCRIPT_SECRET ?? '').trim()),
  });
};

app.get(
  [
    '/api/workspace-bridge/status',
    '/Human/api/workspace-bridge/status',
    '/-HumanNa/api/workspace-bridge/status',
  ],
  handleBridgeStatus
);

const handleBridgeRequest: express.RequestHandler = async (req, res) => {
  res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate');
  const cfg = getValidatedAppsScriptConfig();
  if (!cfg) {
    res.status(503).json({
      error:
        'ยังไม่ได้ตั้งค่าการเชื่อมตรง Google Drive / Sheets (GOOGLE_APPS_SCRIPT_URL และ GOOGLE_APPS_SCRIPT_SECRET) ใน Settings > Secrets หรือ Cloud Run Environment Variables',
    });
    return;
  }

  try {
    const body = (req.body ?? {}) as Record<string, unknown>;
    const action = typeof body.action === 'string' ? body.action.trim() : '';

    if (!ALLOWED_BRIDGE_ACTIONS.has(action)) {
      res.status(400).json({ error: 'คำสั่งเชื่อมต่อไม่ถูกต้อง' });
      return;
    }

    const idFields = [
      'folderId',
      'fileId',
      'spreadsheetId',
      'existingFileId',
      'existingSpreadsheetId',
    ] as const;

    for (const field of idFields) {
      if (!isValidOptionalDriveId(body[field])) {
        res.status(400).json({ error: `รูปแบบรหัสอ้างอิงไม่ถูกต้อง (${field})` });
        return;
      }
    }

    const sanitizedPayload: Record<string, unknown> = {
      action,
      secret: cfg.secret,
    };

    if (typeof body.folderId === 'string' && body.folderId.trim()) {
      sanitizedPayload.folderId = body.folderId.trim();
    }
    if (typeof body.fileId === 'string' && body.fileId.trim()) {
      sanitizedPayload.fileId = body.fileId.trim();
    }
    if (typeof body.spreadsheetId === 'string' && body.spreadsheetId.trim()) {
      sanitizedPayload.spreadsheetId = body.spreadsheetId.trim();
    }
    if (typeof body.existingFileId === 'string' && body.existingFileId.trim()) {
      sanitizedPayload.existingFileId = body.existingFileId.trim();
    }
    if (
      typeof body.existingSpreadsheetId === 'string' &&
      body.existingSpreadsheetId.trim()
    ) {
      sanitizedPayload.existingSpreadsheetId = body.existingSpreadsheetId.trim();
    }
    if (action === 'uploadFile') {
      if (
        typeof body.fileName !== 'string' ||
        !body.fileName.trim() ||
        body.fileName.length > 255
      ) {
        res.status(400).json({ error: 'ชื่อไฟล์ไม่ถูกต้อง' });
        return;
      }
      if (typeof body.base64Data !== 'string') {
        res.status(400).json({ error: 'ข้อมูลไฟล์ไม่ถูกต้อง' });
        return;
      }
      sanitizedPayload.fileName = body.fileName.trim();
      sanitizedPayload.mimeType =
        typeof body.mimeType === 'string'
          ? body.mimeType.slice(0, 120)
          : 'application/octet-stream';
      sanitizedPayload.base64Data = body.base64Data;
      sanitizedPayload.role =
        typeof body.role === 'string' ? body.role.slice(0, 40) : '';
    }
    if (action === 'syncSheet') {
      if (!Array.isArray(body.tabs)) {
        res.status(400).json({ error: 'ข้อมูลแผ่นงานไม่ถูกต้อง' });
        return;
      }
      sanitizedPayload.spreadsheetTitle =
        typeof body.spreadsheetTitle === 'string'
          ? body.spreadsheetTitle.trim().slice(0, 120)
          : 'ฐานข้อมูลตรวจเวลาปฏิบัติงาน';
      sanitizedPayload.tabs = body.tabs;
    }

    const upstream = await fetch(cfg.url, {
      method: 'POST',
      headers: {
        'Content-Type': 'text/plain;charset=utf-8',
      },
      body: JSON.stringify(sanitizedPayload),
      redirect: 'follow',
    });

    const rawText = await upstream.text();
    let parsed: { ok?: boolean; error?: string; [key: string]: unknown } | null =
      null;

    try {
      parsed = JSON.parse(rawText) as {
        ok?: boolean;
        error?: string;
        [key: string]: unknown;
      };
    } catch {
      const looksLikeHtml =
        rawText.trimStart().startsWith('<') ||
        (upstream.headers.get('content-type') ?? '').includes('text/html');
      if (looksLikeHtml) {
        res.status(502).json({
          error:
            'ไม่สามารถเชื่อมต่อ Apps Script ได้ — กรุณาตรวจสอบการ Deploy Web App ให้ตั้งค่า Execute as: Me และ Who has access: Anyone',
        });
        return;
      }
      res.status(502).json({
        error: `Apps Script ตอบกลับข้อมูลไม่ถูกต้อง (HTTP ${upstream.status})`,
      });
      return;
    }

    if (!upstream.ok || parsed?.ok === false) {
      const errMsg =
        typeof parsed?.error === 'string' && parsed.error.trim()
          ? parsed.error.trim()
          : `การเชื่อมต่อ Google Drive / Sheets ขัดข้อง (HTTP ${upstream.status})`;
      res.status(parsed?.error === 'Unauthorized' ? 403 : 502).json({
        error:
          parsed?.error === 'Unauthorized'
            ? 'รหัสลับ GOOGLE_APPS_SCRIPT_SECRET ไม่ตรงกับค่าใน Apps Script กรุณาตรวจสอบให้ตรงกัน'
            : errMsg,
      });
      return;
    }

    res.json(parsed);
  } catch (err) {
    const message =
      err instanceof Error
        ? err.message
        : 'เกิดข้อผิดพลาดขณะเชื่อมต่อ Google Drive / Sheets';
    res.status(502).json({ error: message });
  }
};

app.post(
  [
    '/api/workspace-bridge',
    '/Human/api/workspace-bridge',
    '/-HumanNa/api/workspace-bridge',
  ],
  handleBridgeRequest
);

const NOOP_VITE_CLIENT_JS = `
const sheetsMap = new Map();
export function updateStyle(id, content) {
  if (typeof document === 'undefined') return;
  let style = sheetsMap.get(id);
  if (!style) {
    style = document.createElement('style');
    style.setAttribute('type', 'text/css');
    style.setAttribute('data-vite-dev-id', id);
    document.head.appendChild(style);
    sheetsMap.set(id, style);
  }
  style.textContent = content;
}
export function removeStyle(id) {
  if (typeof document === 'undefined') return;
  const style = sheetsMap.get(id);
  if (style) {
    document.head.removeChild(style);
    sheetsMap.delete(id);
  }
}
export function createHotContext() {
  const data = {};
  return {
    data,
    accept() {},
    acceptExports() {},
    dispose() {},
    prune() {},
    decline() {},
    invalidate() {},
    on() {},
    off() {},
    send() {},
  };
}
export function injectQuery(url) {
  return url;
}
const BaseElement = typeof HTMLElement !== 'undefined' ? HTMLElement : class {};
export class ErrorOverlay extends BaseElement {
  constructor() { super(); }
  close() {}
}
`;

async function startServer() {
  const distPath = path.resolve(__dirname, 'dist');
  const hasBuiltDist = fs.existsSync(path.join(distPath, 'index.html'));
  const isProduction =
    process.env.NODE_ENV === 'production' ||
    (Boolean(process.env.K_SERVICE) && hasBuiltDist);

  if (!isProduction) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        ws: false,
        hmr: false,
      },
      appType: 'spa',
    });

    app.get(/\/@vite\/client$/, (_req, res) => {
      res.type('application/javascript').send(NOOP_VITE_CLIENT_JS);
    });

    app.use(vite.middlewares);
  } else {
    app.use(express.static(distPath));
    app.use('/Human', express.static(distPath));
    app.use('/-HumanNa', express.static(distPath));
    app.get(/^(?:\/(?:Human|-HumanNa))?\/(assets|api)\//, (_req, res) => {
      res.status(404).end();
    });
    app.get('*', (_req, res) => {
      res.setHeader('Cache-Control', 'no-cache');
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${PORT}`);
  });
}

void startServer();
