import 'dotenv/config';
import express from 'express';
import http from 'http';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI, Type } from '@google/genai';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT || 3000);
const HOST = process.env.HOST || '0.0.0.0';
const isProduction = process.env.NODE_ENV === 'production' || process.argv.includes('--prod');

async function startServer() {
  const app = express();

  app.use(express.json({ limit: '50mb' }));

  // Local offline assets routes (zero CDN/internet required at runtime)
  const pdfWorkerPath = path.resolve(__dirname, 'node_modules/pdfjs-dist/build/pdf.worker.min.mjs');
  const tesseractWorkerPath = path.resolve(__dirname, 'node_modules/tesseract.js/dist/worker.min.js');
  const tesseractCoreDir = path.resolve(__dirname, 'node_modules/tesseract.js-core');
  const engTrainedDataPath = path.resolve(
    __dirname,
    'node_modules/@tesseract.js-data/eng/4.0.0/eng.traineddata.gz'
  );
  const nepTrainedDataPath = path.resolve(
    __dirname,
    'node_modules/@tesseract.js-data/nep/4.0.0/nep.traineddata.gz'
  );

  app.get('/assets/pdf.worker.min.mjs', (_req, res) => {
    if (!fs.existsSync(pdfWorkerPath)) return res.status(404).send('PDF worker missing');
    res.type('application/javascript').sendFile(pdfWorkerPath);
  });

  app.get('/assets/tesseract-worker.min.js', (_req, res) => {
    if (!fs.existsSync(tesseractWorkerPath)) return res.status(404).send('OCR worker missing');
    res.type('application/javascript').sendFile(tesseractWorkerPath);
  });

  app.use('/assets/tesseract-core', express.static(tesseractCoreDir, { fallthrough: false }));

  app.get('/assets/tessdata/:langFile', (req, res) => {
    const file = req.params.langFile;
    if (file === 'eng.traineddata.gz' && fs.existsSync(engTrainedDataPath)) {
      res.setHeader('Content-Type', 'application/octet-stream');
      return res.sendFile(engTrainedDataPath);
    }
    if (file === 'nep.traineddata.gz' && fs.existsSync(nepTrainedDataPath)) {
      res.setHeader('Content-Type', 'application/octet-stream');
      return res.sendFile(nepTrainedDataPath);
    }
    return res.status(404).send('Requested local tessdata language pack not found.');
  });

  app.get('/api/health', (_req, res) => {
    res.json({
      status: 'ok',
      offlineAssetsReady: {
        pdfWorker: fs.existsSync(pdfWorkerPath),
        ocrWorker: fs.existsSync(tesseractWorkerPath),
        engModel: fs.existsSync(engTrainedDataPath),
        nepModel: fs.existsSync(nepTrainedDataPath),
      },
    });
  });

  /**
   * User-initiated manual AI reconstruction route.
   * Rejects any request unless privacy verification passed and the payload explicitly confirms
   * no unredacted originals are included. Never logs document contents.
   */
  app.post('/api/ai/reconstruct', async (req, res) => {
    try {
      const body = req.body as {
        userExplicitlyInitiated?: boolean;
        verificationStatus?: string;
        targetOutputFormat?: 'docx_html' | 'xlsx_csv' | 'markdown_blueprint';
        structure?: unknown;
        sanitizedPageImages?: string[];
        reconstructionPrompt?: string;
      };

      if (!body?.userExplicitlyInitiated) {
        return res.status(403).json({
          error: 'AI submission requires explicit manual user initiation after reviewing the sanitized export.',
        });
      }

      if (body.verificationStatus !== 'verified_safe') {
        return res.status(400).json({
          error: 'Submission blocked: Sanitized package has not passed Privacy Verification (Verified Safe).',
        });
      }

      if (!process.env.GEMINI_API_KEY) {
        return res.status(503).json({
          error:
            'GEMINI_API_KEY is not configured in Settings > Secrets. Download the offline AI-Ready ZIP package instead to use a local AI model.',
        });
      }

      const targetFormat = body.targetOutputFormat || 'docx_html';
      const pageImages = Array.isArray(body.sanitizedPageImages) ? body.sanitizedPageImages.slice(0, 6) : [];

      const ai = new GoogleGenAI({
        apiKey: process.env.GEMINI_API_KEY,
        httpOptions: {
          headers: {
            'User-Agent': 'aistudio-build',
          },
        },
      });

      const parts: Array<{ text: string } | { inlineData: { mimeType: string; data: string } }> = [];

      for (const dataUrl of pageImages) {
        if (typeof dataUrl === 'string' && dataUrl.startsWith('data:image/png;base64,')) {
          parts.push({
            inlineData: {
              mimeType: 'image/png',
              data: dataUrl.replace(/^data:image\/png;base64,/, ''),
            },
          });
        }
      }

      parts.push({
        text: `${body.reconstructionPrompt || ''}\n\nTarget output format: ${targetFormat}\n\nSanitized Structure JSON:\n${JSON.stringify(body.structure || {})}`,
      });

      const response = await ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: { parts },
        config: {
          systemInstruction:
            'You are a government document layout reconstruction specialist. Reconstruct the sanitized document into clean editable output matching the targetFormat. Preserve tables, rows, columns, borders, headings, and layout proportions faithfully. NEVER invent or guess text inside blanked or [REDACTED] areas — leave them blank or marked [REDACTED]. Do not use markdown fences inside JSON string fields.',
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              title: { type: Type.STRING, description: 'Document reconstruction title' },
              content: {
                type: Type.STRING,
                description:
                  'For docx_html: clean standalone semantic HTML document with inline table border CSS ready for Microsoft Word import. For xlsx_csv: valid RFC-4180 CSV grid preserving rows/columns. For markdown_blueprint: clean Markdown document.',
              },
              notes: {
                type: Type.ARRAY,
                items: { type: Type.STRING },
                description: 'Layout fidelity notes and preserved vs redacted region observations.',
              },
            },
          },
        },
      });

      const parsed = JSON.parse((response.text || '{}').trim()) as {
        title?: string;
        content?: string;
        notes?: string[];
      };

      return res.json({
        targetFormat,
        title: parsed.title || 'Reconstructed Sanitized Document',
        content: parsed.content || '',
        notes: Array.isArray(parsed.notes) ? parsed.notes : [],
        generatedAt: Date.now(),
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'AI reconstruction request failed.';
      return res.status(500).json({ error: msg });
    }
  });

  const httpServer = http.createServer(app);

  if (isProduction) {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  } else {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        allowedHosts: true,
        ws: { server: httpServer },
      },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  }

  httpServer.listen(PORT, HOST, () => {
    console.log(`CivicRedact server listening on http://${HOST}:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start CivicRedact server:', err);
  process.exit(1);
});
