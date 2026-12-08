import { BoundingBox, BrushTargetMode, EraseAppearance } from '../../types/document';
import { TextOnlyMaskBundle } from './cvTextDetector';

export interface Point2D {
  x: number;
  y: number;
}

export interface BrushStrokeOptions {
  radius: number;
  appearance: EraseAppearance;
  customHex?: string;
  targetMode?: BrushTargetMode;
  textMaskBundle?: TextOnlyMaskBundle | null;
}

export function hexToRgb(hex: string): [number, number, number] {
  const clean = hex.replace('#', '').trim();
  if (clean.length === 3) {
    const r = parseInt(clean[0] + clean[0], 16);
    const g = parseInt(clean[1] + clean[1], 16);
    const b = parseInt(clean[2] + clean[2], 16);
    return [isNaN(r) ? 255 : r, isNaN(g) ? 255 : g, isNaN(b) ? 255 : b];
  }
  const num = parseInt(clean.slice(0, 6), 16);
  if (isNaN(num)) return [255, 255, 255];
  return [(num >> 16) & 255, (num >> 8) & 255, num & 255];
}

/**
 * Converts client pointer coordinates to exact document pixel coordinates
 * accounting for zoom scale and canvas bounding rect offset.
 */
export function clientToDocumentCoords(
  clientX: number,
  clientY: number,
  canvasRect: { left: number; top: number; width: number; height: number },
  docWidth: number,
  docHeight: number
): Point2D {
  if (canvasRect.width <= 0 || canvasRect.height <= 0) {
    return { x: 0, y: 0 };
  }
  const normX = (clientX - canvasRect.left) / canvasRect.width;
  const normY = (clientY - canvasRect.top) / canvasRect.height;
  return {
    x: Math.max(0, Math.min(docWidth - 1, normX * docWidth)),
    y: Math.max(0, Math.min(docHeight - 1, normY * docHeight)),
  };
}

/**
 * Samples the immediate border ring outside a circular brush footprint
 * and computes a trimmed median RGB color for optional background approximation.
 */
function samplePerimeterColor(
  data: Uint8ClampedArray,
  width: number,
  height: number,
  cx: number,
  cy: number,
  radius: number,
  excludeInkMask?: Uint8Array
): [number, number, number] {
  const rVals: number[] = [];
  const gVals: number[] = [];
  const bVals: number[] = [];
  const outerR = Math.ceil(radius + 4);
  const innerR = Math.ceil(radius + 1);

  for (let angle = 0; angle < Math.PI * 2; angle += Math.PI / 8) {
    for (const ringR of [innerR, outerR]) {
      const sx = Math.round(cx + Math.cos(angle) * ringR);
      const sy = Math.round(cy + Math.sin(angle) * ringR);
      if (sx >= 0 && sx < width && sy >= 0 && sy < height) {
        const pIdx = sy * width + sx;
        if (excludeInkMask && excludeInkMask[pIdx] === 1) continue;
        const idx = pIdx * 4;
        rVals.push(data[idx]);
        gVals.push(data[idx + 1]);
        bVals.push(data[idx + 2]);
      }
    }
  }

  if (rVals.length === 0) return [255, 255, 255];
  rVals.sort((a, b) => a - b);
  gVals.sort((a, b) => a - b);
  bVals.sort((a, b) => a - b);
  const mid = Math.floor(rVals.length / 2);
  return [rVals[mid], gVals[mid], bVals[mid]];
}

/**
 * Permanently paints a continuous, gap-free interpolated brush stroke directly
 * into a raw RGBA pixel buffer (`Uint8ClampedArray`), returning the affected bounding box.
 *
 * When `targetMode === 'text_only'` and `textMaskBundle` is supplied:
 * - Only pixels belonging to verified text regions (English/Nepali OCR, CV text lines, or native PDF/Office text)
 *   are erased, while shapes, images, stamps, seals, and structural borders under the brush remain untouched.
 */
export function applyBrushStrokeToPixels(
  data: Uint8ClampedArray,
  width: number,
  height: number,
  points: Point2D[],
  options: BrushStrokeOptions
): BoundingBox {
  if (points.length === 0) {
    return { x: 0, y: 0, width: 0, height: 0 };
  }

  const isTextOnly = options.targetMode === 'text_only' && Boolean(options.textMaskBundle);
  const maskBundle = options.textMaskBundle;

  // Choose inkMask for light/background erasure (preserves colored cell/header fills & borders!)
  // or boxMask for opaque dark/custom redaction bars over text only.
  const activeMask =
    isTextOnly && maskBundle
      ? options.appearance === 'black' || options.appearance === 'custom'
        ? maskBundle.boxMask
        : maskBundle.inkMask
      : null;

  const radius = Math.max(1, options.radius);
  const rSq = radius * radius;
  let fillRgb: [number, number, number] = [255, 255, 255];

  if (options.appearance === 'black') {
    fillRgb = [0, 0, 0];
  } else if (options.appearance === 'custom' && options.customHex) {
    fillRgb = hexToRgb(options.customHex);
  } else if (options.appearance === 'reconstruct') {
    fillRgb = samplePerimeterColor(
      data,
      width,
      height,
      points[0].x,
      points[0].y,
      radius,
      maskBundle?.inkMask
    );
  }

  let minX = width;
  let minY = height;
  let maxX = -1;
  let maxY = -1;
  let mutatedCount = 0;

  const stampCircle = (cx: number, cy: number) => {
    const x0 = Math.max(0, Math.floor(cx - radius));
    const x1 = Math.min(width - 1, Math.ceil(cx + radius));
    const y0 = Math.max(0, Math.floor(cy - radius));
    const y1 = Math.min(height - 1, Math.ceil(cy + radius));

    for (let y = y0; y <= y1; y++) {
      const dy = y - cy;
      const rowOff = y * width;
      for (let x = x0; x <= x1; x++) {
        const dx = x - cx;
        if (dx * dx + dy * dy <= rSq) {
          const pIdx = rowOff + x;
          if (activeMask) {
            if (activeMask[pIdx] === 0) continue;
            if (maskBundle?.borderMask[pIdx] === 1) continue;
          }
          const idx = pIdx * 4;
          data[idx] = fillRgb[0];
          data[idx + 1] = fillRgb[1];
          data[idx + 2] = fillRgb[2];
          data[idx + 3] = 255;

          mutatedCount++;
          if (x < minX) minX = x;
          if (y < minY) minY = y;
          if (x > maxX) maxX = x;
          if (y > maxY) maxY = y;
        }
      }
    }
  };

  if (points.length === 1) {
    stampCircle(points[0].x, points[0].y);
  } else {
    const stepSize = Math.max(1, radius * 0.25);
    for (let i = 0; i < points.length - 1; i++) {
      const p1 = points[i];
      const p2 = points[i + 1];
      const dist = Math.hypot(p2.x - p1.x, p2.y - p1.y);
      const steps = Math.max(1, Math.ceil(dist / stepSize));
      for (let s = 0; s <= steps; s++) {
        const t = s / steps;
        const ix = p1.x + (p2.x - p1.x) * t;
        const iy = p1.y + (p2.y - p1.y) * t;
        stampCircle(ix, iy);
      }
    }
  }

  if (mutatedCount === 0) {
    return { x: 0, y: 0, width: 0, height: 0 };
  }

  return {
    x: Math.max(0, minX),
    y: Math.max(0, minY),
    width: Math.max(0, maxX - minX + 1),
    height: Math.max(0, maxY - minY + 1),
  };
}

/**
 * Permanently erases a rectangular bounding box in an RGBA pixel buffer.
 */
export function eraseBoundingBoxInPixels(
  data: Uint8ClampedArray,
  width: number,
  height: number,
  bbox: BoundingBox,
  appearance: EraseAppearance,
  customHex?: string,
  borderMask?: Uint8Array
): void {
  const x0 = Math.max(0, Math.floor(bbox.x));
  const y0 = Math.max(0, Math.floor(bbox.y));
  const x1 = Math.min(width - 1, Math.ceil(bbox.x + bbox.width));
  const y1 = Math.min(height - 1, Math.ceil(bbox.y + bbox.height));

  let fillRgb: [number, number, number] = [255, 255, 255];
  if (appearance === 'black') fillRgb = [0, 0, 0];
  else if (appearance === 'custom' && customHex) fillRgb = hexToRgb(customHex);
  else if (appearance === 'reconstruct') {
    const samplesR: number[] = [];
    const samplesG: number[] = [];
    const samplesB: number[] = [];
    const sampleYTop = Math.max(0, y0 - 2);
    const sampleYBot = Math.min(height - 1, y1 + 2);
    for (let x = x0; x <= x1; x += Math.max(1, Math.floor((x1 - x0) / 12))) {
      for (const sy of [sampleYTop, sampleYBot]) {
        const idx = (sy * width + x) * 4;
        samplesR.push(data[idx]);
        samplesG.push(data[idx + 1]);
        samplesB.push(data[idx + 2]);
      }
    }
    if (samplesR.length > 0) {
      samplesR.sort((a, b) => a - b);
      samplesG.sort((a, b) => a - b);
      samplesB.sort((a, b) => a - b);
      const mid = Math.floor(samplesR.length / 2);
      fillRgb = [samplesR[mid], samplesG[mid], samplesB[mid]];
    }
  }

  for (let y = y0; y <= y1; y++) {
    const rowOff = y * width;
    for (let x = x0; x <= x1; x++) {
      const pIdx = rowOff + x;
      if (borderMask && borderMask[pIdx] === 1) continue;
      const idx = pIdx * 4;
      data[idx] = fillRgb[0];
      data[idx + 1] = fillRgb[1];
      data[idx + 2] = fillRgb[2];
      data[idx + 3] = 255;
    }
  }
}

/**
 * Permanently erases all non-text pixels (shapes, images, borders, stamps, backgrounds)
 * across the entire page while keeping detected text regions (`textMaskBundle.boxMask === 1`) intact.
 */
export function eraseAllExceptTextInPixels(
  data: Uint8ClampedArray,
  width: number,
  height: number,
  textMaskBundle: TextOnlyMaskBundle,
  appearance: EraseAppearance,
  customHex?: string
): void {
  let fillRgb: [number, number, number] = [255, 255, 255];
  if (appearance === 'black') fillRgb = [0, 0, 0];
  else if (appearance === 'custom' && customHex) fillRgb = hexToRgb(customHex);

  const { boxMask } = textMaskBundle;
  const total = width * height;
  for (let pIdx = 0; pIdx < total; pIdx++) {
    if (boxMask[pIdx] === 1) continue; // Keep text regions untouched
    const idx = pIdx * 4;
    data[idx] = fillRgb[0];
    data[idx + 1] = fillRgb[1];
    data[idx + 2] = fillRgb[2];
    data[idx + 3] = 255;
  }
}

/**
 * Restores erased pixels back to their exact original pixel values from `originalData`
 * along an interpolated circular cursor stroke, returning the dirty bounding box updated.
 */
export function restorePixelsFromOriginal(
  currentData: Uint8ClampedArray,
  originalData: Uint8ClampedArray,
  width: number,
  height: number,
  points: Point2D[],
  options: { radius: number }
): BoundingBox {
  if (points.length === 0 || originalData.length < width * height * 4) {
    return { x: 0, y: 0, width: 0, height: 0 };
  }

  const radius = Math.max(1, options.radius);
  const rSq = radius * radius;

  let minX = width;
  let minY = height;
  let maxX = -1;
  let maxY = -1;
  let mutatedCount = 0;

  const stampRestoreCircle = (cx: number, cy: number) => {
    const x0 = Math.max(0, Math.floor(cx - radius));
    const x1 = Math.min(width - 1, Math.ceil(cx + radius));
    const y0 = Math.max(0, Math.floor(cy - radius));
    const y1 = Math.min(height - 1, Math.ceil(cy + radius));

    for (let y = y0; y <= y1; y++) {
      const dy = y - cy;
      const rowOff = y * width;
      for (let x = x0; x <= x1; x++) {
        const dx = x - cx;
        if (dx * dx + dy * dy <= rSq) {
          const idx = (rowOff + x) * 4;
          const origR = originalData[idx];
          const origG = originalData[idx + 1];
          const origB = originalData[idx + 2];
          const origA = originalData[idx + 3];
          if (
            currentData[idx] !== origR ||
            currentData[idx + 1] !== origG ||
            currentData[idx + 2] !== origB ||
            currentData[idx + 3] !== origA
          ) {
            currentData[idx] = origR;
            currentData[idx + 1] = origG;
            currentData[idx + 2] = origB;
            currentData[idx + 3] = origA;
            mutatedCount++;
            if (x < minX) minX = x;
            if (y < minY) minY = y;
            if (x > maxX) maxX = x;
            if (y > maxY) maxY = y;
          }
        }
      }
    }
  };

  if (points.length === 1) {
    stampRestoreCircle(points[0].x, points[0].y);
  } else {
    const stepSize = Math.max(1, radius * 0.25);
    for (let i = 0; i < points.length - 1; i++) {
      const p1 = points[i];
      const p2 = points[i + 1];
      const dist = Math.hypot(p2.x - p1.x, p2.y - p1.y);
      const steps = Math.max(1, Math.ceil(dist / stepSize));
      for (let s = 0; s <= steps; s++) {
        const t = s / steps;
        stampRestoreCircle(p1.x + (p2.x - p1.x) * t, p1.y + (p2.y - p1.y) * t);
      }
    }
  }

  if (mutatedCount === 0) {
    return { x: 0, y: 0, width: 0, height: 0 };
  }

  return {
    x: Math.max(0, minX),
    y: Math.max(0, minY),
    width: Math.max(0, maxX - minX + 1),
    height: Math.max(0, maxY - minY + 1),
  };
}


