import { createWorker, PSM, Worker } from 'tesseract.js';
import { BoundingBox, TextCandidate } from '../../types/document';
import { computeAreaCoverageFraction, detectTextRegionsByCV } from './cvTextDetector';

export interface OcrDetectionResult {
  candidates: TextCandidate[];
  engineUsed: 'tesseract_offline' | 'cv_fallback';
  warnings: string[];
  passLevel: number;
}

// Persistent cached workers per language pack so OCR models load once instead of on every click
const workerCache = new Map<string, Promise<Worker>>();

function getCachedOcrWorker(language: 'eng' | 'nep' | 'eng+nep'): Promise<Worker> {
  const existing = workerCache.get(language);
  if (existing) return existing;

  const origin = typeof window !== 'undefined' ? window.location.origin : '';
  const promise = (async () => {
    const worker = await createWorker(language, 1, {
      workerPath: `${origin}/assets/tesseract-worker.min.js`,
      langPath: `${origin}/assets/tessdata`,
      corePath: `${origin}/assets/tesseract-core`,
      workerBlobURL: false,
      cacheMethod: 'none',
      gzip: true,
      errorHandler: () => {
        // Promise rejection handled by caller fallback
      },
    });
    await worker.setParameters({
      tessedit_pageseg_mode: PSM.AUTO,
    });
    return worker;
  })().catch((err) => {
    workerCache.delete(language);
    throw err;
  });

  workerCache.set(language, promise);
  return promise;
}

function loadPageCanvasFromDataUrl(dataUrl: string): Promise<{
  canvas: HTMLCanvasElement;
  rgba: Uint8ClampedArray;
  width: number;
  height: number;
}> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      canvas.width = img.naturalWidth;
      canvas.height = img.naturalHeight;
      const ctx = canvas.getContext('2d');
      if (!ctx) return reject(new Error('Canvas context unavailable'));
      ctx.drawImage(img, 0, 0);
      const imageData = ctx.getImageData(0, 0, canvas.width, canvas.height);
      resolve({ canvas, rgba: imageData.data, width: canvas.width, height: canvas.height });
    };
    img.onerror = () => reject(new Error('Failed to load page image for text detection.'));
    img.src = dataUrl;
  });
}

function buildUpscaledOcrCanvas(
  sourceCanvas: HTMLCanvasElement,
  scale: number,
  mode: 'normal' | 'contrast' | 'inverted' | 'binarized' = 'normal'
): HTMLCanvasElement {
  const up = document.createElement('canvas');
  up.width = Math.max(1, Math.round(sourceCanvas.width * scale));
  up.height = Math.max(1, Math.round(sourceCanvas.height * scale));
  const ctx = up.getContext('2d');
  if (!ctx) return up;

  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(sourceCanvas, 0, 0, up.width, up.height);

  if (mode === 'normal') return up;

  const imgData = ctx.getImageData(0, 0, up.width, up.height);
  const d = imgData.data;
  const total = up.width * up.height;

  if (mode === 'contrast') {
    // Stretch contrast & sharpen slightly around midtones so faint gray text pops cleanly
    for (let i = 0; i < total * 4; i += 4) {
      const lum = (d[i] * 77 + d[i + 1] * 150 + d[i + 2] * 29) >> 8;
      // Nonlinear S-curve boost for washed-out scans & watermarks
      const boosted = lum < 238 ? Math.max(0, Math.min(255, Math.round((lum - 115) * 1.65 + 115))) : 255;
      d[i] = boosted;
      d[i + 1] = boosted;
      d[i + 2] = boosted;
    }
  } else if (mode === 'inverted') {
    // Invert colors + contrast stretch so white/pale text on dark/colored banners becomes dark-on-light
    for (let i = 0; i < total * 4; i += 4) {
      const lum = 255 - ((d[i] * 77 + d[i + 1] * 150 + d[i + 2] * 29) >> 8);
      const boosted = lum < 235 ? Math.max(0, Math.min(255, Math.round((lum - 110) * 1.6 + 110))) : 255;
      d[i] = boosted;
      d[i + 1] = boosted;
      d[i + 2] = boosted;
    }
  } else if (mode === 'binarized') {
    // Adaptive local threshold using fast horizontal+vertical mean window to catch subtle watermarks & colored text
    const gray = new Uint8Array(total);
    for (let i = 0; i < total; i++) {
      const c = i * 4;
      gray[i] = (d[c] * 77 + d[c + 1] * 150 + d[c + 2] * 29) >> 8;
    }
    const integral = new Int32Array(total);
    for (let y = 0; y < up.height; y++) {
      let rowSum = 0;
      const rOff = y * up.width;
      for (let x = 0; x < up.width; x++) {
        rowSum += gray[rOff + x];
        integral[rOff + x] = (y > 0 ? integral[(y - 1) * up.width + x] : 0) + rowSum;
      }
    }
    const winR = 14;
    for (let y = 0; y < up.height; y++) {
      const wy0 = Math.max(0, y - winR);
      const wy1 = Math.min(up.height - 1, y + winR);
      const rOff = y * up.width;
      for (let x = 0; x < up.width; x++) {
        const wx0 = Math.max(0, x - winR);
        const wx1 = Math.min(up.width - 1, x + winR);
        const area = (wx1 - wx0 + 1) * (wy1 - wy0 + 1);
        const sum =
          integral[wy1 * up.width + wx1] -
          (wy0 > 0 ? integral[(wy0 - 1) * up.width + wx1] : 0) -
          (wx0 > 0 ? integral[wy1 * up.width + (wx0 - 1)] : 0) +
          (wy0 > 0 && wx0 > 0 ? integral[(wy0 - 1) * up.width + (wx0 - 1)] : 0);
        const localMean = sum / area;
        const g = gray[rOff + x];
        const isInk = Math.abs(g - localMean) >= 8;
        const val = isInk ? 0 : 255;
        const c = (rOff + x) * 4;
        d[c] = val;
        d[c + 1] = val;
        d[c + 2] = val;
      }
    }
  }

  ctx.putImageData(imgData, 0, 0);
  return up;
}

function containsDevanagari(text: string): boolean {
  return /[\u0900-\u097F]/.test(text);
}

function extractWordsFromBlocks(
  blocks: Array<{
    paragraphs?: Array<{
      lines?: Array<{
        words?: Array<{
          text?: string;
          confidence: number;
          bbox: { x0: number; y0: number; x1: number; y1: number };
        }>;
      }>;
    }>;
  }> | null,
  pageIndex: number,
  ocrScale: number,
  width: number,
  height: number,
  startIdx: number,
  minConfidence = 8
): TextCandidate[] {
  const out: TextCandidate[] = [];
  let wordIdx = startIdx;

  for (const block of blocks || []) {
    for (const para of block.paragraphs || []) {
      for (const line of para.lines || []) {
        for (const w of line.words || []) {
          const clean = (w.text || '').trim();
          if (!clean) continue;
          if (/^[|_—\-–=+[\](){}<>\\/~·•]+$/.test(clean)) continue;
          const rawX0 = w.bbox.x0 / ocrScale;
          const rawY0 = w.bbox.y0 / ocrScale;
          const rawX1 = w.bbox.x1 / ocrScale;
          const rawY1 = w.bbox.y1 / ocrScale;
          const bw = rawX1 - rawX0;
          const bh = rawY1 - rawY0;
          if (bw <= 2 || bh <= 2) continue;
          if (bh <= 5 && bw > bh * 5) continue;
          if (bw <= 4 && bh > bw * 6) continue;
          if (bw > width * 0.88 && bh > height * 0.25) continue;
          if (w.confidence < minConfidence) continue;

          const padX = Math.max(0, Math.floor(rawX0 - 3));
          const padY = Math.max(0, Math.floor(rawY0 - 3));
          const bbox: BoundingBox = {
            x: padX,
            y: padY,
            width: Math.min(width - padX, Math.ceil(bw + 6)),
            height: Math.min(height - padY, Math.ceil(bh + 6)),
          };
          out.push({
            id: `ocr-p${pageIndex}-${wordIdx++}`,
            pageIndex,
            text: clean,
            confidence: Math.round(w.confidence) / 100,
            source: containsDevanagari(clean) ? 'ocr_nep' : 'ocr_eng',
            bbox,
            selected: true,
          });
        }
      }
    }
  }
  return out;
}

/**
 * Multi-pass escalating offline text detector (`eng` + `nep` Tesseract + CV).
 * - Pass 1: Standard upscaled AUTO + SPARSE_TEXT fallback + Standard CV.
 * - Pass 2 (Deep Residual): 2.5x contrast-stretched + inverted polarity OCR passes + Deep CV (`passLevel: 2`).
 * - Pass 3+ (Ultra-Deep Micro): Adaptive-binarized + `PSM.SPARSE_TEXT_OSD` + Ultra-Deep CV (`passLevel: 3`).
 */
export async function detectTextForPage(
  pageIndex: number,
  pageDataUrl: string,
  language: 'eng' | 'nep' | 'eng+nep' = 'eng+nep',
  passLevel: number = 1
): Promise<OcrDetectionResult> {
  const warnings: string[] = [];
  const level = Math.max(1, passLevel);
  const { canvas, rgba, width, height } = await loadPageCanvasFromDataUrl(pageDataUrl);
  const cvCandidates = detectTextRegionsByCV(rgba, width, height, pageIndex, undefined, undefined, {
    passLevel: level,
  });

  try {
    const worker = await getCachedOcrWorker(language);
    let ocrCandidates: TextCandidate[] = [];

    if (level === 1) {
      const ocrScale = width < 1500 ? 2 : 1;
      const recognizeInput: HTMLCanvasElement | string =
        ocrScale > 1 ? buildUpscaledOcrCanvas(canvas, ocrScale, 'normal') : pageDataUrl;

      await worker.setParameters({ tessedit_pageseg_mode: PSM.AUTO });
      const { data } = await worker.recognize(recognizeInput, {}, { blocks: true, text: true });
      ocrCandidates = extractWordsFromBlocks(data.blocks, pageIndex, ocrScale, width, height, 0, 8);

      if (ocrCandidates.length < 6) {
        await worker.setParameters({ tessedit_pageseg_mode: PSM.SPARSE_TEXT });
        const sparseRes = await worker.recognize(recognizeInput, {}, { blocks: true, text: true });
        const sparseWords = extractWordsFromBlocks(
          sparseRes.data.blocks,
          pageIndex,
          ocrScale,
          width,
          height,
          ocrCandidates.length,
          8
        );
        const extras = sparseWords.filter(
          (sw) => computeAreaCoverageFraction(sw.bbox, ocrCandidates) < 0.6
        );
        ocrCandidates = [...ocrCandidates, ...extras];
        await worker.setParameters({ tessedit_pageseg_mode: PSM.AUTO });
      }
    } else if (level === 2) {
      // Pass 2 Deep Residual Sweep: contrast-stretched sparse pass + inverted polarity pass
      const maxScale = Math.min(2.5, Math.max(1.25, 3000 / Math.max(width, height)));
      const deepScale = width < 1400 ? Math.max(2.2, maxScale) : maxScale;

      const contrastCanvas = buildUpscaledOcrCanvas(canvas, deepScale, 'contrast');
      await worker.setParameters({ tessedit_pageseg_mode: PSM.SPARSE_TEXT });
      const contrastRes = await worker.recognize(contrastCanvas, {}, { blocks: true, text: true });
      ocrCandidates = extractWordsFromBlocks(
        contrastRes.data.blocks,
        pageIndex,
        deepScale,
        width,
        height,
        0,
        4
      );

      // Inverted pass picks up residual light-on-dark or colored-badge text
      const invertedCanvas = buildUpscaledOcrCanvas(canvas, deepScale, 'inverted');
      const invertedRes = await worker.recognize(invertedCanvas, {}, { blocks: true, text: true });
      const invWords = extractWordsFromBlocks(
        invertedRes.data.blocks,
        pageIndex,
        deepScale,
        width,
        height,
        ocrCandidates.length,
        5
      );
      for (const iw of invWords) {
        if (computeAreaCoverageFraction(iw.bbox, ocrCandidates) < 0.55) {
          ocrCandidates.push(iw);
        }
      }
      await worker.setParameters({ tessedit_pageseg_mode: PSM.AUTO });
    } else {
      // Pass 3+ Ultra-Deep Sweep: adaptive local binarization + OSD sparse scan for rotated/watermark text
      const maxScale = Math.min(2.75, Math.max(1.3, 3200 / Math.max(width, height)));
      const deepScale = width < 1400 ? Math.max(2.4, maxScale) : maxScale;

      const binCanvas = buildUpscaledOcrCanvas(canvas, deepScale, 'binarized');
      await worker.setParameters({ tessedit_pageseg_mode: PSM.SPARSE_TEXT_OSD });
      const binRes = await worker.recognize(binCanvas, {}, { blocks: true, text: true });
      ocrCandidates = extractWordsFromBlocks(
        binRes.data.blocks,
        pageIndex,
        deepScale,
        width,
        height,
        0,
        2
      );
      await worker.setParameters({ tessedit_pageseg_mode: PSM.AUTO });
    }

    const merged = [...ocrCandidates];
    for (const cv of cvCandidates) {
      if (computeAreaCoverageFraction(cv.bbox, ocrCandidates) < 0.7) {
        merged.push(cv);
      }
    }

    return { candidates: merged, engineUsed: 'tesseract_offline', warnings, passLevel: level };
  } catch (err) {
    workerCache.delete(language);
    warnings.push(
      `Offline OCR fallback active (${err instanceof Error ? err.message : 'local worker unavailable'}). Using local CV text detection (Pass ${level}).`
    );
    return {
      candidates: cvCandidates,
      engineUsed: 'cv_fallback',
      warnings,
      passLevel: level,
    };
  }
}
