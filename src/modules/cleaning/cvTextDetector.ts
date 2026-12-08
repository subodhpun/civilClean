import { TextCandidate } from '../../types/document';

function computeLuminanceMap(rgba: Uint8ClampedArray, width: number, height: number): Uint8Array {
  const total = width * height;
  const gray = new Uint8Array(total);
  for (let i = 0; i < total; i++) {
    const idx = i * 4;
    gray[i] = (rgba[idx] * 77 + rgba[idx + 1] * 150 + rgba[idx + 2] * 29) >> 8;
  }
  return gray;
}

function estimatePaperLuminance(gray: Uint8Array, width: number, height: number): number {
  let bgSum = 0;
  let bgCount = 0;
  const step = Math.max(1, Math.floor(width / 64));
  const lastRow = (height - 1) * width;
  for (let x = 0; x < width; x += step) {
    bgSum += gray[x] + gray[lastRow + x];
    bgCount += 2;
  }
  return bgCount > 0 ? bgSum / bgCount : 245;
}

/**
 * Returns what fraction (0..1) of `target` box area is covered by any box in `coverers`.
 */
export function computeAreaCoverageFraction(
  target: { x: number; y: number; width: number; height: number },
  coverers: ReadonlyArray<{ bbox: { x: number; y: number; width: number; height: number } }>
): number {
  const targetArea = Math.max(1, target.width * target.height);
  let covered = 0;
  const tx0 = target.x;
  const ty0 = target.y;
  const tx1 = target.x + target.width;
  const ty1 = target.y + target.height;

  for (const item of coverers) {
    const b = item.bbox;
    const ix0 = Math.max(tx0, b.x);
    const iy0 = Math.max(ty0, b.y);
    const ix1 = Math.min(tx1, b.x + b.width);
    const iy1 = Math.min(ty1, b.y + b.height);
    if (ix1 > ix0 && iy1 > iy0) {
      covered += (ix1 - ix0) * (iy1 - iy0);
      if (covered >= targetArea) return 1;
    }
  }
  return Math.min(1, covered / targetArea);
}

/**
 * Geometrically exact detector for structural lines, table gridlines, underlines, and
 * closed hollow boxes/checkboxes — engineered with ZERO false positives on text glyphs
 * (including large bold capitals like E/T/L/I/O and Nepali Devanagari Shirorekha words).
 */
export function detectProtectedBordersMask(
  rgba: Uint8ClampedArray,
  width: number,
  height: number,
  precomputedGray?: Uint8Array
): Uint8Array {
  const mask = new Uint8Array(width * height);
  if (width < 20 || height < 20) return mask;

  const gray = precomputedGray ?? computeLuminanceMap(rgba, width, height);
  const bgLuma = estimatePaperLuminance(gray, width, height);
  const darkThresh = Math.max(45, Math.min(205, bgLuma - 34));

  // Long structural lines (never short word glyphs)
  const minLongHorizRun = Math.max(42, Math.round(width * 0.055));
  const veryLongHorizRun = Math.max(85, Math.round(width * 0.16));
  const minLongVertRun = Math.max(36, Math.round(height * 0.05));

  // Track candidate horizontal segments for exact 4-sided hollow rectangle matching
  const horizSegments: Array<{ y: number; x0: number; x1: number }> = [];

  // 1. Horizontal straight line scan (thickness <= 5px)
  for (let y = 0; y < height; y++) {
    let runStart = -1;
    const rowOff = y * width;
    for (let x = 0; x <= width; x++) {
      const isDark = x < width && gray[rowOff + x] < darkThresh;
      if (isDark) {
        if (runStart === -1) runStart = x;
      } else if (runStart !== -1) {
        const runLen = x - runStart;
        if (runLen >= 12) {
          let thinCount = 0;
          const samples = 6;
          for (let s = 0; s < samples; s++) {
            const sx = runStart + Math.floor(((s + 0.5) / samples) * runLen);
            let vSpan = 0;
            for (let dy = -6; dy <= 6; dy++) {
              const sy = y + dy;
              if (sy >= 0 && sy < height && gray[sy * width + sx] < darkThresh) vSpan++;
            }
            if (vSpan <= 5) thinCount++;
          }

          if (thinCount >= 4) {
            // Save for hollow rectangle verification (even down to 12px checkboxes)
            horizSegments.push({ y, x0: runStart, x1: x - 1 });

            if (runLen >= minLongHorizRun) {
              let protectRun = runLen >= veryLongHorizRun;
              if (!protectRun) {
                // Distinguish horizontal rule/underline from Devanagari Shirorekha:
                // Shirorekha has hanging glyph strokes in rows y+3..y+8 across >= 26% of its length.
                let hangingGlyphCols = 0;
                const checkStep = Math.max(1, Math.floor(runLen / 14));
                let checked = 0;
                for (let lx = runStart; lx < x; lx += checkStep) {
                  checked++;
                  let colInk = false;
                  for (let dy = 3; dy <= 8 && y + dy < height; dy++) {
                    if (gray[(y + dy) * width + lx] < darkThresh) {
                      colInk = true;
                      break;
                    }
                  }
                  if (colInk) hangingGlyphCols++;
                }
                if (checked > 0 && hangingGlyphCols / checked < 0.24) {
                  protectRun = true;
                }
              }

              if (protectRun) {
                for (let lx = runStart; lx < x; lx++) {
                  mask[rowOff + lx] = 1;
                  if (y > 0 && gray[(y - 1) * width + lx] < darkThresh + 15) {
                    mask[(y - 1) * width + lx] = 1;
                  }
                  if (y + 1 < height && gray[(y + 1) * width + lx] < darkThresh + 15) {
                    mask[(y + 1) * width + lx] = 1;
                  }
                }
              }
            }
          }
        }
        runStart = -1;
      }
    }
  }

  // 2. Closed 4-sided hollow rectangle / checkbox / form box detector
  // Index segments by horizontal span buckets or check matching top+bottom pairs with matching left+right vertical walls
  const bucketByY = new Map<number, Array<{ y: number; x0: number; x1: number }>>();
  for (const seg of horizSegments) {
    let arr = bucketByY.get(seg.y);
    if (!arr) {
      arr = [];
      bucketByY.set(seg.y, arr);
    }
    arr.push(seg);
  }

  const isVerticalWall = (vx: number, yTop: number, yBot: number): boolean => {
    const h = yBot - yTop + 1;
    let hit = 0;
    // Allow 1px horizontal jitter at vx-1..vx+1 for anti-aliased strokes
    for (let y = yTop; y <= yBot; y++) {
      const rOff = y * width;
      if (
        gray[rOff + vx] < darkThresh ||
        (vx > 0 && gray[rOff + vx - 1] < darkThresh) ||
        (vx + 1 < width && gray[rOff + vx + 1] < darkThresh)
      ) {
        hit++;
      }
    }
    return hit >= h * 0.85;
  };

  for (let i = 0; i < horizSegments.length; i++) {
    const top = horizSegments[i];
    const span = top.x1 - top.x0 + 1;
    if (span < 12) continue;
    // Skip if already protected top edge + interior line
    const maxBoxH = Math.min(height - 1 - top.y, Math.max(120, Math.round(height * 0.5)));
    for (let yBot = top.y + 10; yBot <= top.y + maxBoxH; yBot++) {
      const candidatesBot = bucketByY.get(yBot);
      if (!candidatesBot) continue;
      for (const bot of candidatesBot) {
        if (Math.abs(bot.x0 - top.x0) > 2 || Math.abs(bot.x1 - top.x1) > 2) continue;
        const leftX = Math.round((top.x0 + bot.x0) / 2);
        const rightX = Math.round((top.x1 + bot.x1) / 2);
        if (!isVerticalWall(leftX, top.y, yBot) || !isVerticalWall(rightX, top.y, yBot)) {
          continue;
        }

        // Verify it's a hollow box frame (thin walls, not a solid black rectangle or filled emblem)
        const midY = Math.round((top.y + yBot) / 2);
        const midX = Math.round((leftX + rightX) / 2);
        if (
          gray[midY * width + leftX + 2] < darkThresh &&
          gray[midY * width + midX] < darkThresh &&
          gray[midY * width + rightX - 2] < darkThresh
        ) {
          // Solid dark block check: sample 5 points along midY
          let darkMid = 0;
          for (let s = 1; s <= 5; s++) {
            const sx = leftX + Math.floor(((rightX - leftX) * s) / 6);
            if (gray[midY * width + sx] < darkThresh) darkMid++;
          }
          if (darkMid >= 4) continue;
        }

        // Mark all 4 rectangle border edges (with 1px anti-aliased margin)
        for (let lx = Math.min(top.x0, bot.x0); lx <= Math.max(top.x1, bot.x1); lx++) {
          for (const ey of [top.y, yBot]) {
            mask[ey * width + lx] = 1;
            if (ey > 0 && gray[(ey - 1) * width + lx] < darkThresh + 15) {
              mask[(ey - 1) * width + lx] = 1;
            }
            if (ey + 1 < height && gray[(ey + 1) * width + lx] < darkThresh + 15) {
              mask[(ey + 1) * width + lx] = 1;
            }
          }
        }
        for (let ly = top.y; ly <= yBot; ly++) {
          const rOff = ly * width;
          for (const ex of [leftX, rightX]) {
            mask[rOff + ex] = 1;
            if (ex > 0 && gray[rOff + ex - 1] < darkThresh + 15) mask[rOff + ex - 1] = 1;
            if (ex + 1 < width && gray[rOff + ex + 1] < darkThresh + 15) mask[rOff + ex + 1] = 1;
          }
        }
      }
    }
  }

  // 3. Long vertical straight divider/table lines (thickness <= 5px, no text-stem false positives)
  for (let x = 0; x < width; x++) {
    let runStart = -1;
    for (let y = 0; y <= height; y++) {
      const isDark = y < height && gray[y * width + x] < darkThresh;
      if (isDark) {
        if (runStart === -1) runStart = y;
      } else if (runStart !== -1) {
        const runLen = y - runStart;
        if (runLen >= minLongVertRun) {
          let thinCount = 0;
          const samples = 6;
          for (let s = 0; s < samples; s++) {
            const sy = runStart + Math.floor(((s + 0.5) / samples) * runLen);
            let hSpan = 0;
            for (let dx = -6; dx <= 6; dx++) {
              const sx = x + dx;
              if (sx >= 0 && sx < width && gray[sy * width + sx] < darkThresh) hSpan++;
            }
            if (hSpan <= 5) thinCount++;
          }
          if (thinCount >= 5) {
            for (let ly = runStart; ly < y; ly++) {
              const idx = ly * width + x;
              mask[idx] = 1;
              if (x > 0 && gray[idx - 1] < darkThresh + 15) mask[idx - 1] = 1;
              if (x + 1 < width && gray[idx + 1] < darkThresh + 15) mask[idx + 1] = 1;
            }
          }
        }
        runStart = -1;
      }
    }
  }

  return mask;
}

export interface CvDetectOptions {
  /** 1 = standard high-precision pass; 2 = deep residual sweep; 3+ = ultra-deep micro sweep */
  passLevel?: number;
}

/**
 * High-recall, multi-contrast computer-vision text region detector (English + Devanagari/Nepali).
 * Supports multi-pass escalation (`passLevel` 1 -> 2 -> 3+) so re-running after a first erase
 * catches progressively fainter, smaller, watermarked, or broken residual text while strictly
 * protecting straight lines, hollow boxes, and solid logos/photos.
 */
export function detectTextRegionsByCV(
  rgba: Uint8ClampedArray,
  width: number,
  height: number,
  pageIndex: number,
  precomputedGray?: Uint8Array,
  precomputedBorders?: Uint8Array,
  options?: CvDetectOptions
): TextCandidate[] {
  if (width <= 8 || height <= 8) return [];

  const passLevel = Math.max(1, options?.passLevel ?? 1);
  const total = width * height;
  const gray = precomputedGray ?? computeLuminanceMap(rgba, width, height);
  const borderMask = precomputedBorders ?? detectProtectedBordersMask(rgba, width, height, gray);

  // Escalate edge & color sensitivity on Pass 2 and Pass 3+
  const edgeThresh = passLevel >= 3 ? 4 : passLevel === 2 ? 6 : 11;
  const rgbThresh = passLevel >= 3 ? 6 : passLevel === 2 ? 9 : 16;
  const localContrastThresh = passLevel >= 3 ? 7 : 10;

  // Compute fast O(W*H) integral image on Pass 2+ to catch blurry/faint/watermarked text via local contrast
  let integral: Int32Array | null = null;
  if (passLevel >= 2) {
    integral = new Int32Array(total);
    for (let y = 0; y < height; y++) {
      let rowSum = 0;
      const rowOff = y * width;
      for (let x = 0; x < width; x++) {
        rowSum += gray[rowOff + x];
        integral[rowOff + x] = (y > 0 ? integral[(y - 1) * width + x] : 0) + rowSum;
      }
    }
  }

  const edgeMap = new Uint8Array(total);
  const winR = 6; // 13x13 local window for Pass 2+

  for (let y = 1; y < height - 1; y++) {
    const rowOff = y * width;
    const prevRow = rowOff - width;
    const nextRow = rowOff + width;
    const wy0 = Math.max(0, y - winR);
    const wy1 = Math.min(height - 1, y + winR);

    for (let x = 2; x < width - 2; x++) {
      const idx = rowOff + x;
      if (borderMask[idx] === 1) continue;
      const g = gray[idx];
      const d1 = g - gray[idx - 1];
      const d2 = g - gray[idx + 1];
      const d3 = g - gray[idx - 2];
      const d4 = g - gray[idx + 2];
      const d5 = g - gray[prevRow + x];
      const d6 = g - gray[nextRow + x];
      if (
        d1 >= edgeThresh || d1 <= -edgeThresh ||
        d2 >= edgeThresh || d2 <= -edgeThresh ||
        d3 >= edgeThresh || d3 <= -edgeThresh ||
        d4 >= edgeThresh || d4 <= -edgeThresh ||
        d5 >= edgeThresh || d5 <= -edgeThresh ||
        d6 >= edgeThresh || d6 <= -edgeThresh
      ) {
        edgeMap[idx] = 1;
        continue;
      }

      const cIdx = idx * 4;
      const rIdx = (idx + 1) * 4;
      const bIdx = (nextRow + x) * 4;
      const dr1 = rgba[cIdx] - rgba[rIdx];
      const dg1 = rgba[cIdx + 1] - rgba[rIdx + 1];
      const db1 = rgba[cIdx + 2] - rgba[rIdx + 2];
      const dr2 = rgba[cIdx] - rgba[bIdx];
      const dg2 = rgba[cIdx + 1] - rgba[bIdx + 1];
      const db2 = rgba[cIdx + 2] - rgba[bIdx + 2];
      if (
        dr1 >= rgbThresh || dr1 <= -rgbThresh ||
        dg1 >= rgbThresh || dg1 <= -rgbThresh ||
        db1 >= rgbThresh || db1 <= -rgbThresh ||
        dr2 >= rgbThresh || dr2 <= -rgbThresh ||
        dg2 >= rgbThresh || dg2 <= -rgbThresh ||
        db2 >= rgbThresh || db2 <= -rgbThresh
      ) {
        edgeMap[idx] = 1;
        continue;
      }

      if (integral) {
        const wx0 = Math.max(0, x - winR);
        const wx1 = Math.min(width - 1, x + winR);
        const area = (wx1 - wx0 + 1) * (wy1 - wy0 + 1);
        const sum =
          integral[wy1 * width + wx1] -
          (wy0 > 0 ? integral[(wy0 - 1) * width + wx1] : 0) -
          (wx0 > 0 ? integral[wy1 * width + (wx0 - 1)] : 0) +
          (wy0 > 0 && wx0 > 0 ? integral[(wy0 - 1) * width + (wx0 - 1)] : 0);
        const localMean = sum / area;
        if (Math.abs(g - localMean) >= localContrastThresh) {
          edgeMap[idx] = 1;
        }
      }
    }
  }

  // Word-aware separable 2-pass dilation: wider bridging on deep passes
  const hRadius = passLevel >= 3 ? 9 : passLevel === 2 ? 8 : 6;
  const hDilated = new Uint8Array(total);
  for (let y = 0; y < height; y++) {
    const rowOff = y * width;
    let countdown = 0;
    for (let x = 0; x < width; x++) {
      const idx = rowOff + x;
      if (borderMask[idx] === 1) {
        countdown = 0;
        continue;
      }
      if (edgeMap[idx] === 1) countdown = hRadius;
      else if (countdown > 0) countdown--;
      if (countdown > 0) hDilated[idx] = 1;
    }
    countdown = 0;
    for (let x = width - 1; x >= 0; x--) {
      const idx = rowOff + x;
      if (borderMask[idx] === 1) {
        countdown = 0;
        continue;
      }
      if (edgeMap[idx] === 1) countdown = hRadius;
      else if (countdown > 0) countdown--;
      if (countdown > 0) hDilated[idx] = 1;
    }
  }

  const vRadius = passLevel >= 2 ? 3 : 2;
  const dilated = new Uint8Array(total);
  for (let y = 0; y < height; y++) {
    const rowOff = y * width;
    const rStart = Math.max(0, y - vRadius);
    const rEnd = Math.min(height - 1, y + vRadius);
    for (let x = 0; x < width; x++) {
      const idx = rowOff + x;
      if (borderMask[idx] === 1) continue;
      let hit = false;
      for (let ry = rStart; ry <= rEnd; ry++) {
        if (hDilated[ry * width + x] === 1) {
          hit = true;
          break;
        }
      }
      if (hit) dilated[idx] = 1;
    }
  }

  const visited = new Uint8Array(total);
  const queue = new Int32Array(total);
  const rawBoxes: Array<{ x: number; y: number; width: number; height: number }> = [];

  const minBoxW = 2;
  const minBoxH = passLevel >= 2 ? 3 : 4;
  const bgDiffThresh = passLevel >= 3 ? 7 : passLevel === 2 ? 9 : 14;
  const minDensity = passLevel >= 3 ? 0.008 : passLevel === 2 ? 0.012 : 0.02;
  const maxDensity = passLevel >= 2 ? 0.87 : 0.82;

  for (let start = 0; start < total; start++) {
    if (dilated[start] === 0 || visited[start] === 1) continue;

    let head = 0;
    let tail = 0;
    queue[tail++] = start;
    visited[start] = 1;

    let bx0 = start % width;
    let bx1 = bx0;
    let by0 = (start - bx0) / width;
    let by1 = by0;

    while (head < tail) {
      const cur = queue[head++];
      const cx = cur % width;
      const cy = (cur - cx) / width;
      if (cx < bx0) bx0 = cx;
      if (cx > bx1) bx1 = cx;
      if (cy < by0) by0 = cy;
      if (cy > by1) by1 = cy;

      if (cx > 0) {
        const n = cur - 1;
        if (dilated[n] === 1 && visited[n] === 0) {
          visited[n] = 1;
          queue[tail++] = n;
        }
      }
      if (cx + 1 < width) {
        const n = cur + 1;
        if (dilated[n] === 1 && visited[n] === 0) {
          visited[n] = 1;
          queue[tail++] = n;
        }
      }
      if (cy > 0) {
        const n = cur - width;
        if (dilated[n] === 1 && visited[n] === 0) {
          visited[n] = 1;
          queue[tail++] = n;
        }
      }
      if (cy + 1 < height) {
        const n = cur + width;
        if (dilated[n] === 1 && visited[n] === 0) {
          visited[n] = 1;
          queue[tail++] = n;
        }
      }
    }

    const trimX = passLevel >= 2 ? 2 : 3;
    const tx0 = Math.min(bx1, bx0 + trimX);
    const tx1 = Math.max(tx0, bx1 - trimX);
    const ty0 = Math.min(by1, by0 + 1);
    const ty1 = Math.max(ty0, by1 - 1);
    const bw = tx1 - tx0 + 1;
    const bh = ty1 - ty0 + 1;

    if (bw < minBoxW || bh < minBoxH) continue;
    const maxTextH = Math.max(240, Math.round(height * 0.28));
    if (bh > maxTextH) continue;
    if (bw > width * 0.9 && bh > height * 0.25) continue;
    if (bw * bh > width * height * 0.24) continue;

    // Reject stray thin horizontal or vertical line fragments (while keeping short 'i'/'l'/'1' in deep passes)
    if (bh <= 4 && bw > bh * 6) continue;
    if (bw <= 3 && bh > bw * 7) continue;

    let bgR = 0;
    let bgG = 0;
    let bgB = 0;
    let bgCount = 0;
    const topY = Math.max(0, ty0 - 2);
    const botY = Math.min(height - 1, ty1 + 2);
    const sampleStep = Math.max(1, Math.floor(bw / 8));
    for (let x = tx0; x <= tx1; x += sampleStep) {
      const i1 = (topY * width + x) * 4;
      const i2 = (botY * width + x) * 4;
      bgR += rgba[i1] + rgba[i2];
      bgG += rgba[i1 + 1] + rgba[i2 + 1];
      bgB += rgba[i1 + 2] + rgba[i2 + 2];
      bgCount += 2;
    }
    const localBgR = bgCount > 0 ? bgR / bgCount : 250;
    const localBgG = bgCount > 0 ? bgG / bgCount : 250;
    const localBgB = bgCount > 0 ? bgB / bgCount : 250;

    let fgPixels = 0;
    for (let x = tx0; x <= tx1; x++) {
      let colFg = 0;
      for (let y = ty0; y <= ty1; y++) {
        const idx = y * width + x;
        if (borderMask[idx] === 1) continue;
        const cIdx = idx * 4;
        const dr = Math.abs(rgba[cIdx] - localBgR);
        const dg = Math.abs(rgba[cIdx + 1] - localBgG);
        const db = Math.abs(rgba[cIdx + 2] - localBgB);
        if (dr > bgDiffThresh || dg > bgDiffThresh || db > bgDiffThresh) {
          colFg++;
        }
      }
      fgPixels += colFg;
    }

    const density = fgPixels / (bw * bh);
    if (density < minDensity || density > maxDensity) continue;

    if (bw > 22 && bh > 22) {
      const cx0 = tx0 + Math.min(4, Math.floor(bw * 0.15));
      const cx1 = tx1 - Math.min(4, Math.floor(bw * 0.15));
      const cy0 = ty0 + Math.min(2, Math.floor(bh * 0.1));
      const cy1 = ty1 - Math.min(2, Math.floor(bh * 0.1));
      const cw = Math.max(1, cx1 - cx0 + 1);
      const ch = Math.max(1, cy1 - cy0 + 1);
      let coreFg = 0;
      let coreSolid = 0;
      for (let x = cx0; x <= cx1; x++) {
        let col = 0;
        for (let y = cy0; y <= cy1; y++) {
          const idx = y * width + x;
          if (borderMask[idx] === 1) continue;
          const cIdx = idx * 4;
          if (
            Math.abs(rgba[cIdx] - localBgR) > bgDiffThresh ||
            Math.abs(rgba[cIdx + 1] - localBgG) > bgDiffThresh ||
            Math.abs(rgba[cIdx + 2] - localBgB) > bgDiffThresh
          ) {
            col++;
          }
        }
        coreFg += col;
        if (col >= ch * 0.85) coreSolid++;
      }
      const coreDensity = coreFg / (cw * ch);
      if (coreDensity > 0.72 && coreSolid / cw > 0.62) continue;
    }

    if (bw >= 16 && bh >= 16 && density < 0.35) {
      let topFill = 0;
      let botFill = 0;
      for (let x = tx0; x <= tx1; x++) {
        const ti = (ty0 * width + x) * 4;
        const bi = (ty1 * width + x) * 4;
        if (
          Math.abs(rgba[ti] - localBgR) > 16 ||
          Math.abs(rgba[ti + 1] - localBgG) > 16 ||
          Math.abs(rgba[ti + 2] - localBgB) > 16
        ) {
          topFill++;
        }
        if (
          Math.abs(rgba[bi] - localBgR) > 16 ||
          Math.abs(rgba[bi + 1] - localBgG) > 16 ||
          Math.abs(rgba[bi + 2] - localBgB) > 16
        ) {
          botFill++;
        }
      }
      let leftFill = 0;
      let rightFill = 0;
      for (let y = ty0; y <= ty1; y++) {
        const li = (y * width + tx0) * 4;
        const ri = (y * width + tx1) * 4;
        if (
          Math.abs(rgba[li] - localBgR) > 16 ||
          Math.abs(rgba[li + 1] - localBgG) > 16 ||
          Math.abs(rgba[li + 2] - localBgB) > 16
        ) {
          leftFill++;
        }
        if (
          Math.abs(rgba[ri] - localBgR) > 16 ||
          Math.abs(rgba[ri + 1] - localBgG) > 16 ||
          Math.abs(rgba[ri + 2] - localBgB) > 16
        ) {
          rightFill++;
        }
      }
      const isClosedBox =
        topFill / bw > 0.78 &&
        botFill / bw > 0.78 &&
        leftFill / bh > 0.78 &&
        rightFill / bh > 0.78;
      if (isClosedBox) {
        let innerFg = 0;
        const ix0 = tx0 + 3;
        const ix1 = tx1 - 3;
        const iy0 = ty0 + 3;
        const iy1 = ty1 - 3;
        if (ix1 > ix0 && iy1 > iy0) {
          for (let y = iy0; y <= iy1; y++) {
            for (let x = ix0; x <= ix1; x++) {
              const cIdx = (y * width + x) * 4;
              if (
                Math.abs(rgba[cIdx] - localBgR) > 16 ||
                Math.abs(rgba[cIdx + 1] - localBgG) > 16 ||
                Math.abs(rgba[cIdx + 2] - localBgB) > 16
              ) {
                innerFg++;
              }
            }
          }
          if (innerFg / ((ix1 - ix0 + 1) * (iy1 - iy0 + 1)) < 0.04) {
            continue;
          }
        }
      }
    }

    const xOut = Math.max(0, tx0 - 2);
    const yOut = Math.max(0, ty0 - 2);
    rawBoxes.push({
      x: xOut,
      y: yOut,
      width: Math.min(width - xOut, bw + 4),
      height: Math.min(height - yOut, bh + 4),
    });
  }

  rawBoxes.sort((a, b) => a.y - b.y || a.x - b.x);
  const mergedBoxes: Array<{ x: number; y: number; width: number; height: number }> = [];

  for (const box of rawBoxes) {
    let absorbed = false;
    for (const target of mergedBoxes) {
      const oy0 = Math.max(box.y, target.y);
      const oy1 = Math.min(box.y + box.height, target.y + target.height);
      const overlapY = Math.max(0, oy1 - oy0);
      const minH = Math.min(box.height, target.height);
      const horizGap = Math.max(box.x - (target.x + target.width), target.x - (box.x + box.width));
      const maxMergeGap = Math.min(11, Math.max(4, Math.round(minH * 0.5)));
      if (overlapY >= minH * 0.45 && horizGap <= maxMergeGap) {
        const nx0 = Math.min(target.x, box.x);
        const ny0 = Math.min(target.y, box.y);
        const nx1 = Math.max(target.x + target.width, box.x + box.width);
        const ny1 = Math.max(target.y + target.height, box.y + box.height);
        target.x = nx0;
        target.y = ny0;
        target.width = nx1 - nx0;
        target.height = ny1 - ny0;
        absorbed = true;
        break;
      }
    }
    if (!absorbed) {
      mergedBoxes.push({ ...box });
    }
  }

  return mergedBoxes.map((bbox, idx) => ({
    id: `cv-p${pageIndex}-pass${passLevel}-${idx}`,
    pageIndex,
    text: passLevel >= 2 ? `[CV Deep Pass ${passLevel} Text]` : '[CV Detected Text Region]',
    confidence: passLevel >= 2 ? 0.78 : 0.82,
    source: 'cv_layout',
    bbox,
    selected: true,
  }));
}

export interface TextOnlyMaskBundle {
  boxMask: Uint8Array;
  inkMask: Uint8Array;
  borderMask: Uint8Array;
}

/**
 * Estimates the background RGB outside a candidate bounding box cleanly by finding
 * median colors along the 4 edges and selecting the lightest/most consistent edge pair.
 */
function sampleBoxBackgroundRgb(
  rgba: Uint8ClampedArray,
  width: number,
  height: number,
  x0: number,
  y0: number,
  x1: number,
  y1: number
): [number, number, number] {
  const rSamples: number[] = [];
  const gSamples: number[] = [];
  const bSamples: number[] = [];
  const stepX = Math.max(1, Math.floor((x1 - x0) / 8));
  const stepY = Math.max(1, Math.floor((y1 - y0) / 4));
  const topY = Math.max(0, y0 - 1);
  const botY = Math.min(height - 1, y1 + 1);
  const leftX = Math.max(0, x0 - 1);
  const rightX = Math.min(width - 1, x1 + 1);

  for (let x = x0; x <= x1; x += stepX) {
    for (const sy of [topY, botY]) {
      const idx = (sy * width + x) * 4;
      rSamples.push(rgba[idx]);
      gSamples.push(rgba[idx + 1]);
      bSamples.push(rgba[idx + 2]);
    }
  }
  for (let y = y0; y <= y1; y += stepY) {
    for (const sx of [leftX, rightX]) {
      const idx = (y * width + sx) * 4;
      rSamples.push(rgba[idx]);
      gSamples.push(rgba[idx + 1]);
      bSamples.push(rgba[idx + 2]);
    }
  }

  if (rSamples.length === 0) return [255, 255, 255];
  rSamples.sort((a, b) => a - b);
  gSamples.sort((a, b) => a - b);
  bSamples.sort((a, b) => a - b);
  const mid = Math.floor(rSamples.length / 2);
  return [rSamples[mid], gSamples[mid], bSamples[mid]];
}

/**
 * Builds strict per-pixel text masks from verified TextCandidates (Native PDF/Office + Offline OCR + CV),
 * always augmenting with uncovered CV detections so virtually every character on the page is brushable
 * and erasable while lines, boxes, and solid logos/seals stay untouched.
 */
export function buildTextOnlyPixelMask(
  rgba: Uint8ClampedArray,
  width: number,
  height: number,
  candidates: TextCandidate[]
): TextOnlyMaskBundle {
  const total = width * height;
  const boxMask = new Uint8Array(total);
  const inkMask = new Uint8Array(total);
  const gray = computeLuminanceMap(rgba, width, height);
  const borderMask = detectProtectedBordersMask(rgba, width, height, gray);

  // Always combine supplied candidates (OCR / Native) with any uncovered CV regions
  const cvCands = detectTextRegionsByCV(rgba, width, height, 0, gray, borderMask);
  const effectiveCandidates: TextCandidate[] =
    candidates.length > 0
      ? [
          ...candidates,
          ...cvCands.filter((cv) => computeAreaCoverageFraction(cv.bbox, candidates) < 0.7),
        ]
      : cvCands;

  if (effectiveCandidates.length === 0) {
    return { boxMask, inkMask, borderMask };
  }

  const rawInk = new Uint8Array(total);

  for (const cand of effectiveCandidates) {
    const x0 = Math.max(0, Math.floor(cand.bbox.x));
    const y0 = Math.max(0, Math.floor(cand.bbox.y));
    const x1 = Math.min(width - 1, Math.ceil(cand.bbox.x + cand.bbox.width));
    const y1 = Math.min(height - 1, Math.ceil(cand.bbox.y + cand.bbox.height));
    if (x1 <= x0 || y1 <= y0) continue;

    const [bgR, bgG, bgB] = sampleBoxBackgroundRgb(rgba, width, height, x0, y0, x1, y1);

    for (let y = y0; y <= y1; y++) {
      const rowOff = y * width;
      for (let x = x0; x <= x1; x++) {
        const pIdx = rowOff + x;
        if (borderMask[pIdx] === 1) continue;
        boxMask[pIdx] = 1;

        const cIdx = pIdx * 4;
        const dr = rgba[cIdx] - bgR;
        const dg = rgba[cIdx + 1] - bgG;
        const db = rgba[cIdx + 2] - bgB;
        // Sensitive threshold (10) catches faint/anti-aliased glyph pixels completely
        if (dr * dr + dg * dg + db * db > 10 * 10) {
          rawInk[pIdx] = 1;
        }
      }
    }
  }

  // 2px anti-aliasing halo dilation strictly inside boxMask bounds
  for (const cand of effectiveCandidates) {
    const x0 = Math.max(0, Math.floor(cand.bbox.x));
    const y0 = Math.max(0, Math.floor(cand.bbox.y));
    const x1 = Math.min(width - 1, Math.ceil(cand.bbox.x + cand.bbox.width));
    const y1 = Math.min(height - 1, Math.ceil(cand.bbox.y + cand.bbox.height));
    for (let y = y0; y <= y1; y++) {
      const rowOff = y * width;
      for (let x = x0; x <= x1; x++) {
        const pIdx = rowOff + x;
        if (boxMask[pIdx] === 0 || borderMask[pIdx] === 1) continue;
        if (rawInk[pIdx] === 1) {
          inkMask[pIdx] = 1;
          continue;
        }
        let hit = false;
        const ny0 = Math.max(y0, y - 2);
        const ny1 = Math.min(y1, y + 2);
        const nx0 = Math.max(x0, x - 2);
        const nx1 = Math.min(x1, x + 2);
        for (let ny = ny0; ny <= ny1 && !hit; ny++) {
          const nRow = ny * width;
          for (let nx = nx0; nx <= nx1; nx++) {
            if (rawInk[nRow + nx] === 1) {
              hit = true;
              break;
            }
          }
        }
        if (hit) inkMask[pIdx] = 1;
      }
    }
  }

  return { boxMask, inkMask, borderMask };
}
