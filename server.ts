import 'dotenv/config';
import express from 'express';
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
  if (process.env.NODE_ENV !== 'production') {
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
    const distPath = path.resolve(__dirname, 'dist');
    app.use(express.static(distPath));
    app.use('/Human', express.static(distPath));
    app.get(/^(?:\/Human)?\/(assets|api)\//, (_req, res) => {
      res.status(404).end();
    });
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${PORT}`);
  });
}

void startServer();
