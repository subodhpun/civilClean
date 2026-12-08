import UTIF from 'utif';
import { DocumentPage, DocumentSession, SupportedDocumentFormat } from '../../types/document';

const MAX_CANVAS_DIMENSION = 4096;

function createCanvasFromRgba(rgba: Uint8ClampedArray, width: number, height: number): {
  dataUrl: string;
  width: number;
  height: number;
} {
  const scale = Math.min(1, MAX_CANVAS_DIMENSION / Math.max(width, height));
  const targetW = Math.max(1, Math.round(width * scale));
  const targetH = Math.max(1, Math.round(height * scale));

  const srcCanvas = document.createElement('canvas');
  srcCanvas.width = width;
  srcCanvas.height = height;
  const srcCtx = srcCanvas.getContext('2d');
  if (!srcCtx) throw new Error('Unable to initialize 2D canvas context.');
  const imgData = new ImageData(new Uint8ClampedArray(rgba), width, height);
  srcCtx.putImageData(imgData, 0, 0);

  if (scale === 1) {
    return { dataUrl: srcCanvas.toDataURL('image/png'), width, height };
  }

  const outCanvas = document.createElement('canvas');
  outCanvas.width = targetW;
  outCanvas.height = targetH;
  const outCtx = outCanvas.getContext('2d');
  if (!outCtx) throw new Error('Unable to initialize scaled 2D canvas context.');
  outCtx.drawImage(srcCanvas, 0, 0, targetW, targetH);
  return { dataUrl: outCanvas.toDataURL('image/png'), width: targetW, height: targetH };
}

async function decodeStandardImage(bytes: Uint8Array, mimeType: string): Promise<{
  dataUrl: string;
  width: number;
  height: number;
}> {
  const blob = new Blob([new Uint8Array(bytes)], { type: mimeType });
  const objectUrl = URL.createObjectURL(blob);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error('Image decoding failed. The file may be corrupted.'));
      el.src = objectUrl;
    });

    const scale = Math.min(1, MAX_CANVAS_DIMENSION / Math.max(img.naturalWidth, img.naturalHeight));
    const targetW = Math.max(1, Math.round(img.naturalWidth * scale));
    const targetH = Math.max(1, Math.round(img.naturalHeight * scale));

    const canvas = document.createElement('canvas');
    canvas.width = targetW;
    canvas.height = targetH;
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('Unable to initialize 2D canvas context.');
    // Fill white background before drawing in case of alpha channel on exports
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, targetW, targetH);
    ctx.drawImage(img, 0, 0, targetW, targetH);

    // Re-encoding via canvas automatically strips all EXIF, IPTC, XMP, and GPS metadata
    return {
      dataUrl: canvas.toDataURL('image/png'),
      width: targetW,
      height: targetH,
    };
  } finally {
    URL.revokeObjectURL(objectUrl);
  }
}

function parseTiffRational(val: unknown): number | null {
  if (typeof val === 'number') {
    return Number.isFinite(val) && val > 0 ? val : null;
  }
  if (Array.isArray(val) && val.length >= 2) {
    const num = Number(val[0]);
    const den = Number(val[1]);
    if (Number.isFinite(num) && Number.isFinite(den) && den > 0) {
      return num / den;
    }
  } else if (Array.isArray(val) && val.length === 1) {
    const num = Number(val[0]);
    return Number.isFinite(num) && num > 0 ? num : null;
  }
  return null;
}

function computeTiffPhysicalSizePt(
  ifd: { width: number; height: number; t282?: unknown; t283?: unknown; t296?: unknown },
  fallbackPixelWidth: number,
  fallbackPixelHeight: number
): { widthPt: number; heightPt: number } {
  const xRes = parseTiffRational(ifd.t282);
  const yRes = parseTiffRational(ifd.t283);
  const rawUnit = Array.isArray(ifd.t296) ? Number(ifd.t296[0]) : Number(ifd.t296 ?? 2);

  if (
    xRes !== null &&
    yRes !== null &&
    xRes >= 10 &&
    xRes <= 4800 &&
    yRes >= 10 &&
    yRes <= 4800 &&
    (rawUnit === 2 || rawUnit === 3)
  ) {
    const dpiX = rawUnit === 3 ? xRes * 2.54 : xRes;
    const dpiY = rawUnit === 3 ? yRes * 2.54 : yRes;
    return {
      widthPt: (ifd.width / dpiX) * 72,
      heightPt: (ifd.height / dpiY) * 72,
    };
  }

  return {
    widthPt: fallbackPixelWidth * 0.75,
    heightPt: fallbackPixelHeight * 0.75,
  };
}

export async function importImageDocument(
  fileName: string,
  format: SupportedDocumentFormat,
  mimeType: string,
  bytes: Uint8Array
): Promise<DocumentSession> {
  const pages: DocumentPage[] = [];
  const limitations: string[] = [];

  if (format === 'tiff') {
    const ifds = UTIF.decode(bytes);
    if (!ifds || ifds.length === 0) {
      throw new Error('No readable image frames found inside TIFF file.');
    }
    for (let i = 0; i < ifds.length; i++) {
      const ifd = ifds[i];
      UTIF.decodeImage(bytes, ifd);
      const rgba = UTIF.toRGBA8(ifd);
      const rendered = createCanvasFromRgba(new Uint8ClampedArray(rgba), ifd.width, ifd.height);
      const phys = computeTiffPhysicalSizePt(ifd, rendered.width, rendered.height);
      pages.push({
        index: i,
        label: `Page ${i + 1}`,
        width: rendered.width,
        height: rendered.height,
        physicalWidthPt: phys.widthPt,
        physicalHeightPt: phys.heightPt,
        isScanned: true,
        currentDataUrl: rendered.dataUrl,
        originalDataUrl: rendered.dataUrl,
        undoStack: [],
        redoStack: [],
        textCandidates: [],
        redactedRegions: [],
        removedStringsForVerification: [],
      });
    }
  } else {
    const rendered = await decodeStandardImage(bytes, mimeType);
    pages.push({
      index: 0,
      label: 'Page 1',
      width: rendered.width,
      height: rendered.height,
      physicalWidthPt: rendered.width * 0.75,
      physicalHeightPt: rendered.height * 0.75,
      isScanned: true,
      currentDataUrl: rendered.dataUrl,
      originalDataUrl: rendered.dataUrl,
      undoStack: [],
      redoStack: [],
      textCandidates: [],
      redactedRegions: [],
      removedStringsForVerification: [],
    });
  }

  limitations.push(
    'Raster image input: All edits directly modify pixel data. Original EXIF/XMP metadata is stripped automatically upon import and export.'
  );

  return {
    id: crypto.randomUUID(),
    fileName,
    format,
    category: 'image',
    importedAt: Date.now(),
    updatedAt: Date.now(),
    pages,
    hiddenFindings: [
      {
        id: 'img-meta',
        type: 'metadata',
        location: 'Image Headers (EXIF / XMP / IPTC)',
        description: 'Raster files may contain camera, author, or GPS metadata in original headers. Canvas re-encoding strips these headers on export.',
        severity: 'medium',
        purged: true,
      },
    ],
    limitations,
    purgeHiddenContentOnExport: true,
    pageCount: pages.length,
  };
}
