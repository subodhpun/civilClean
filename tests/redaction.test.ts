import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';
import {
  applyBrushStrokeToPixels,
  clientToDocumentCoords,
  eraseAllExceptTextInPixels,
  eraseBoundingBoxInPixels,
  restorePixelsFromOriginal,
} from '../src/modules/cleaning/brushEngine';
import {
  buildTextOnlyPixelMask,
  detectTextRegionsByCV,
} from '../src/modules/cleaning/cvTextDetector';
import { classifyDocument } from '../src/modules/importers/fileClassifier';
import {
  exportSanitizedDocx,
  importDocxDocument,
} from '../src/modules/importers/docxProcessor';
import {
  exportSanitizedXlsx,
  importXlsxDocument,
  parseSheetDrawings,
} from '../src/modules/importers/xlsxProcessor';
import {
  exportSanitizedPptx,
  importPptxDocument,
} from '../src/modules/importers/pptxProcessor';
import {
  loadMultipleDocumentsFromEntries,
  removePagesFromSession,
  removeSourceFileFromSession,
} from '../src/modules/importers/documentLoader';
import {
  drawVectorShapeOnCanvas,
  extractShapeStyleFromSpPr,
  parseOoxmlChartXml,
} from '../src/modules/importers/officeShapesRenderer';
import {
  exportPagesToDocxWrapper,
  exportPagesToPptxWrapper,
  exportPagesToXlsxWrapper,
  exportSelectedPagesInFormat,
} from '../src/modules/export/officeWrapperExporter';
import {
  generateSyntheticDocx,
  generateSyntheticPdf,
  generateSyntheticPptx,
  generateSyntheticXlsx,
} from '../src/modules/samples/syntheticGenerator';
import { PDFDocument } from 'pdf-lib';
import { exportSanitizedPdf } from '../src/modules/export/pdfExporter';
import { verifyExportPrivacy } from '../src/modules/export/privacyVerifier';
import { extractSanitizedStructure } from '../src/modules/export/structureExtractor';
import { DocumentSession } from '../src/types/document';

function createSolidBuffer(w: number, h: number, r: number, g: number, b: number): Uint8ClampedArray {
  const buf = new Uint8ClampedArray(w * h * 4);
  for (let i = 0; i < w * h; i++) {
    buf[i * 4] = r;
    buf[i * 4 + 1] = g;
    buf[i * 4 + 2] = b;
    buf[i * 4 + 3] = 255;
  }
  return buf;
}

describe('Manual Brush & Coordinate Accuracy Tests', () => {
  it('maps viewport coordinates accurately under zoom and pan offsets', () => {
    const pt = clientToDocumentCoords(
      350,
      250,
      { left: 100, top: 50, width: 500, height: 400 },
      1000,
      800
    );
    expect(Math.round(pt.x)).toBe(500);
    expect(Math.round(pt.y)).toBe(400);
  });

  it('paints small, large, and fast diagonal strokes without gaps', () => {
    const w = 160;
    const h = 160;
    const buf = createSolidBuffer(w, h, 20, 30, 40);

    // Small brush at (15, 15)
    applyBrushStrokeToPixels(buf, w, h, [{ x: 15, y: 15 }], {
      radius: 2,
      appearance: 'white',
    });
    expect(buf[(15 * w + 15) * 4]).toBe(255);
    expect(buf[(15 * w + 30) * 4]).toBe(20); // Unselected neighbor untouched

    // Fast diagonal stroke from (30,30) to (130,130) with only 2 pointer samples
    applyBrushStrokeToPixels(
      buf,
      w,
      h,
      [
        { x: 30, y: 30 },
        { x: 130, y: 130 },
      ],
      { radius: 8, appearance: 'black' }
    );
    // Midpoint (80,80) must be permanently painted RGB(0,0,0)
    const midIdx = (80 * w + 80) * 4;
    expect(buf[midIdx]).toBe(0);
    expect(buf[midIdx + 1]).toBe(0);
    expect(buf[midIdx + 2]).toBe(0);
  });

  it('supports custom color fill and background reconstruction sampling', () => {
    const w = 80;
    const h = 80;
    const buf = createSolidBuffer(w, h, 240, 235, 220);
    // Put a dark text box in the center
    eraseBoundingBoxInPixels(buf, w, h, { x: 30, y: 30, width: 20, height: 20 }, 'black');
    expect(buf[(40 * w + 40) * 4]).toBe(0);

    // Reconstruct using perimeter pixels -> should approximate RGB(240, 235, 220)
    applyBrushStrokeToPixels(buf, w, h, [{ x: 40, y: 40 }], {
      radius: 14,
      appearance: 'reconstruct',
    });
    expect(buf[(40 * w + 40) * 4]).toBe(240);
    expect(buf[(40 * w + 40) * 4 + 1]).toBe(235);
    expect(buf[(40 * w + 40) * 4 + 2]).toBe(220);
  });

  it('erases only text in text_only brush mode while protecting shapes, images, and borders', () => {
    const w = 320;
    const h = 160;
    const buf = createSolidBuffer(w, h, 255, 255, 255);

    // 1. Draw a red solid emblem/shape at (30..70, 30..70)
    for (let y = 30; y <= 70; y++) {
      for (let x = 30; x <= 70; x++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 185;
        buf[idx + 1] = 28;
        buf[idx + 2] = 28;
      }
    }

    // 2. Draw a horizontal table border across y=90
    for (let x = 15; x < 305; x++) {
      const idx = (90 * w + x) * 4;
      buf[idx] = 30;
      buf[idx + 1] = 40;
      buf[idx + 2] = 60;
    }

    // 3. Draw text-like glyph strokes at (110..260, 40..54)
    for (let x = 110; x < 260; x += 6) {
      for (let y = 40; y <= 54; y++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 15;
        buf[idx + 1] = 23;
        buf[idx + 2] = 42;
      }
    }

    const candidates = detectTextRegionsByCV(buf, w, h, 0);
    const maskBundle = buildTextOnlyPixelMask(buf, w, h, candidates);

    // Sweep a wide brush straight across the red emblem, text line, AND horizontal border
    applyBrushStrokeToPixels(
      buf,
      w,
      h,
      [
        { x: 40, y: 48 },
        { x: 250, y: 48 },
      ],
      {
        radius: 50,
        appearance: 'white',
        targetMode: 'text_only',
        textMaskBundle: maskBundle,
      }
    );

    // Red shape pixel at (50, 50) MUST remain untouched!
    expect(buf[(50 * w + 50) * 4]).toBe(185);
    expect(buf[(50 * w + 50) * 4 + 1]).toBe(28);
    // Horizontal table border pixel at (180, 90) MUST remain untouched!
    expect(buf[(90 * w + 180) * 4]).toBe(30);
    // Text glyph pixel at (122, 47) MUST be erased to white!
    expect(buf[(47 * w + 122) * 4]).toBe(255);
    expect(buf[(47 * w + 122) * 4 + 1]).toBe(255);

    // Now switch to 'erase_anything' and brush over the red shape -> shape MUST be erased!
    applyBrushStrokeToPixels(buf, w, h, [{ x: 50, y: 50 }], {
      radius: 12,
      appearance: 'white',
      targetMode: 'erase_anything',
    });
    expect(buf[(50 * w + 50) * 4]).toBe(255);
    expect(buf[(50 * w + 50) * 4 + 1]).toBe(255);
  });

  it('erases undetected thin text strokes in text_only brush mode even when candidates list is empty, while keeping solid emblems and borders intact', () => {
    const w = 240;
    const h = 140;
    const buf = createSolidBuffer(w, h, 255, 255, 255);

    // 1. Solid blue emblem at (20..65, 20..65)
    for (let y = 20; y <= 65; y++) {
      for (let x = 20; x <= 65; x++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 11;
        buf[idx + 1] = 31;
        buf[idx + 2] = 58;
      }
    }

    // 2. Undetected faint thin glyph strokes at (110..170, 40..54) with candidates=[]
    for (let x = 110; x <= 170; x += 8) {
      for (let y = 40; y <= 54; y++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 40;
        buf[idx + 1] = 40;
        buf[idx + 2] = 40;
      }
    }

    const emptyCandidatesMask = buildTextOnlyPixelMask(buf, w, h, []);

    applyBrushStrokeToPixels(
      buf,
      w,
      h,
      [
        { x: 40, y: 45 },
        { x: 150, y: 45 },
      ],
      {
        radius: 30,
        appearance: 'white',
        targetMode: 'text_only',
        textMaskBundle: emptyCandidatesMask,
      }
    );

    // Solid emblem MUST remain untouched!
    expect(buf[(42 * w + 42) * 4]).toBe(11);
    expect(buf[(42 * w + 42) * 4 + 1]).toBe(31);
    // Undetected thin text stroke pixel at (118, 47) MUST be erased to white!
    expect(buf[(47 * w + 118) * 4]).toBe(255);
    expect(buf[(47 * w + 118) * 4 + 1]).toBe(255);
  });

  it('strictly preserves hollow boxes, checkboxes, and horizontal/vertical lines during text_only brushing while erasing colored text', () => {
    const w = 320;
    const h = 160;
    const buf = createSolidBuffer(w, h, 255, 255, 255);

    // 1. Hollow rectangular form box at (20..90, 25..65)
    for (let x = 20; x <= 90; x++) {
      for (const y of [25, 65]) {
        const idx = (y * w + x) * 4;
        buf[idx] = 20;
        buf[idx + 1] = 30;
        buf[idx + 2] = 50;
      }
    }
    for (let y = 25; y <= 65; y++) {
      for (const x of [20, 90]) {
        const idx = (y * w + x) * 4;
        buf[idx] = 20;
        buf[idx + 1] = 30;
        buf[idx + 2] = 50;
      }
    }

    // 2. Standalone vertical divider line at x=115, y=15..120
    for (let y = 15; y <= 120; y++) {
      const idx = (y * w + 115) * 4;
      buf[idx] = 30;
      buf[idx + 1] = 40;
      buf[idx + 2] = 60;
    }

    // 3. Faint/colored blue text strokes at (140..280, 40..54)
    for (let x = 140; x < 280; x += 6) {
      for (let y = 40; y <= 54; y++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 35;
        buf[idx + 1] = 95;
        buf[idx + 2] = 175;
      }
    }

    const candidates = detectTextRegionsByCV(buf, w, h, 0);
    const maskBundle = buildTextOnlyPixelMask(buf, w, h, candidates);

    // Brush straight across the hollow box, vertical divider line, AND colored text
    applyBrushStrokeToPixels(
      buf,
      w,
      h,
      [
        { x: 15, y: 45 },
        { x: 290, y: 45 },
      ],
      {
        radius: 35,
        appearance: 'white',
        targetMode: 'text_only',
        textMaskBundle: maskBundle,
      }
    );

    // Top, bottom, left, right borders of the hollow box MUST remain intact!
    expect(buf[(25 * w + 55) * 4]).toBe(20);
    expect(buf[(65 * w + 55) * 4]).toBe(20);
    expect(buf[(45 * w + 20) * 4]).toBe(20);
    expect(buf[(45 * w + 90) * 4]).toBe(20);
    // Vertical divider line MUST remain intact!
    expect(buf[(45 * w + 115) * 4]).toBe(30);
    // Colored text stroke MUST be erased to white!
    expect(buf[(47 * w + 152) * 4]).toBe(255);
    expect(buf[(47 * w + 152) * 4 + 2]).toBe(255);
  });

  it('detects hollow letter shapes (like O/0/E), large headings, and white-on-dark text without false border blocks', () => {
    const w = 320;
    const h = 160;
    const buf = createSolidBuffer(w, h, 255, 255, 255);

    // 1. Hollow thick "O" character (22x26px) at (30..52, 24..50)
    for (let y = 24; y <= 50; y++) {
      for (let x = 30; x <= 52; x++) {
        const dx = (x - 41) / 10;
        const dy = (y - 37) / 12;
        const d = Math.hypot(dx, dy);
        if (d >= 0.55 && d <= 1.0) {
          const idx = (y * w + x) * 4;
          buf[idx] = 15;
          buf[idx + 1] = 20;
          buf[idx + 2] = 30;
        }
      }
    }

    // 2. Dark navy header banner at (20..290, 80..135) with white text strokes inside
    for (let y = 80; y <= 135; y++) {
      for (let x = 20; x <= 290; x++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 9;
        buf[idx + 1] = 30;
        buf[idx + 2] = 58;
      }
    }
    for (let x = 50; x <= 240; x += 7) {
      for (let y = 96; y <= 116; y++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 255;
        buf[idx + 1] = 255;
        buf[idx + 2] = 255;
      }
    }

    const detected = detectTextRegionsByCV(buf, w, h, 0);
    const hitsHollowO = detected.some(
      (c) => c.bbox.x <= 41 && c.bbox.x + c.bbox.width >= 41 && c.bbox.y <= 37 && c.bbox.y + c.bbox.height >= 37
    );
    const hitsBannerText = detected.some(
      (c) => c.bbox.y <= 116 && c.bbox.y + c.bbox.height >= 96 && c.bbox.x <= 180 && c.bbox.x + c.bbox.width >= 80
    );

    expect(hitsHollowO).toBe(true);
    expect(hitsBannerText).toBe(true);
  });

  it('erases all non-text elements while preserving detected text in eraseAllExceptTextInPixels', () => {
    const w = 260;
    const h = 120;
    const buf = createSolidBuffer(w, h, 255, 255, 255);

    // Non-text red shape at (20..50, 20..50)
    for (let y = 20; y <= 50; y++) {
      for (let x = 20; x <= 50; x++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 185;
        buf[idx + 1] = 28;
        buf[idx + 2] = 28;
      }
    }

    // Text-like strokes at (100..220, 40..54)
    for (let x = 100; x < 220; x += 6) {
      for (let y = 40; y <= 54; y++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 15;
        buf[idx + 1] = 23;
        buf[idx + 2] = 42;
      }
    }

    const candidates = detectTextRegionsByCV(buf, w, h, 0);
    const maskBundle = buildTextOnlyPixelMask(buf, w, h, candidates);

    eraseAllExceptTextInPixels(buf, w, h, maskBundle, 'white');

    // Non-text red shape MUST be erased to white!
    expect(buf[(35 * w + 35) * 4]).toBe(255);
    expect(buf[(35 * w + 35) * 4 + 1]).toBe(255);
    // Text glyph pixel at (112, 47) MUST be preserved!
    expect(buf[(47 * w + 112) * 4]).toBe(15);
    expect(buf[(47 * w + 112) * 4 + 1]).toBe(23);
  });
});

describe('CV Layout & Text Preservation Tests', () => {
  it('excludes straight horizontal table borders and solid graphic seals while detecting glyph strokes', () => {
    const w = 320;
    const h = 140;
    const buf = createSolidBuffer(w, h, 250, 250, 250);

    // 1. Draw straight horizontal table border across width (y=12..13)
    for (let x = 20; x < 300; x++) {
      for (let y = 12; y <= 13; y++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 25;
        buf[idx + 1] = 25;
        buf[idx + 2] = 25;
      }
    }

    // 2. Draw simulated high-frequency glyph strokes in row y=45..58 (e.g. text line)
    for (let x = 40; x < 240; x += 6) {
      for (let y = 45; y <= 58; y++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 15;
        buf[idx + 1] = 15;
        buf[idx + 2] = 15;
      }
    }

    const detected = detectTextRegionsByCV(buf, w, h, 0);
    expect(detected.length).toBeGreaterThan(0);
    // Confirm none of the detected boxes cover the horizontal border at y=12
    const hitsBorder = detected.some((c) => c.bbox.y <= 13 && c.bbox.y + c.bbox.height >= 12);
    expect(hitsBorder).toBe(false);
  });

  it('escalates detection sensitivity from Pass 1 to Pass 2 and Pass 3 to catch faint watermarked text missed initially while protecting borders', () => {
    const w = 320;
    const h = 160;
    const buf = createSolidBuffer(w, h, 250, 250, 250);

    // Horizontal table border line across y=16 (must never be detected even on Pass 3)
    for (let x = 20; x < 300; x++) {
      const idx = (16 * w + x) * 4;
      buf[idx] = 25;
      buf[idx + 1] = 25;
      buf[idx + 2] = 25;
    }

    // Faint residual watermarked text (deltaLuma = 10: RGB 240 vs 250 bg) at (40..200, 48..62)
    for (let x = 40; x < 200; x += 6) {
      for (let y = 48; y <= 62; y++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 240;
        buf[idx + 1] = 240;
        buf[idx + 2] = 240;
      }
    }

    // Ultra-faint micro residual text (deltaLuma = 8: RGB 242 vs 250 bg) at (40..200, 96..110)
    for (let x = 40; x < 200; x += 6) {
      for (let y = 96; y <= 110; y++) {
        const idx = (y * w + x) * 4;
        buf[idx] = 242;
        buf[idx + 1] = 242;
        buf[idx + 2] = 242;
      }
    }

    const pass1 = detectTextRegionsByCV(buf, w, h, 0, undefined, undefined, { passLevel: 1 });
    expect(pass1.length).toBe(0);

    const pass2 = detectTextRegionsByCV(buf, w, h, 0, undefined, undefined, { passLevel: 2 });
    expect(pass2.some((c) => c.bbox.y <= 62 && c.bbox.y + c.bbox.height >= 48)).toBe(true);
    expect(pass2.some((c) => c.bbox.y <= 16 && c.bbox.y + c.bbox.height >= 16)).toBe(false);

    const pass3 = detectTextRegionsByCV(buf, w, h, 0, undefined, undefined, { passLevel: 3 });
    expect(pass3.some((c) => c.bbox.y <= 110 && c.bbox.y + c.bbox.height >= 96)).toBe(true);
    expect(pass3.some((c) => c.bbox.y <= 16 && c.bbox.y + c.bbox.height >= 16)).toBe(false);
  });

  it('restores erased pixels cleanly back to original pixels along cursor stroke while leaving untouched erased regions redacted', () => {
    const w = 160;
    const h = 120;
    const original = createSolidBuffer(w, h, 255, 255, 255);

    // Draw dark navy text stroke at (30..130, 50..62) in original baseline
    for (let x = 30; x <= 130; x += 5) {
      for (let y = 50; y <= 62; y++) {
        const idx = (y * w + x) * 4;
        original[idx] = 9;
        original[idx + 1] = 30;
        original[idx + 2] = 58;
      }
    }

    // Clone and white-erase the entire band
    const current = new Uint8ClampedArray(original);
    eraseBoundingBoxInPixels(current, w, h, { x: 25, y: 45, width: 110, height: 22 }, 'white');
    expect(current[(56 * w + 40) * 4]).toBe(255);
    expect(current[(56 * w + 120) * 4]).toBe(255);

    // Restore only around x=35..50 using cursor restore stroke
    const bounds = restorePixelsFromOriginal(
      current,
      original,
      w,
      h,
      [
        { x: 35, y: 56 },
        { x: 48, y: 56 },
      ],
      { radius: 12 }
    );
    expect(bounds.width).toBeGreaterThan(0);

    // Restored text pixel at (40, 56) returns to exact original RGB(9, 30, 58)
    expect(current[(56 * w + 40) * 4]).toBe(9);
    expect(current[(56 * w + 40) * 4 + 1]).toBe(30);
    expect(current[(56 * w + 40) * 4 + 2]).toBe(58);

    // Distant erased pixel at (120, 56) remains erased white
    expect(current[(56 * w + 120) * 4]).toBe(255);
  });
});

describe('File Classification & Error Handling Tests', () => {
  it('rejects empty, unsupported, or spoofed-extension binaries', () => {
    expect(() => classifyDocument('empty.pdf', new Uint8Array([]))).toThrow();
    expect(() => classifyDocument('malware.exe', new Uint8Array([0x4d, 0x5a, 0x90, 0x00]))).toThrow();
    expect(() => classifyDocument('spoofed.pdf', new Uint8Array([0x89, 0x50, 0x4e, 0x47]))).not.toThrow(); // Valid PNG signature detected safely
    expect(() => classifyDocument('corrupt.pdf', new Uint8Array([0x10, 0x20, 0x30, 0x40]))).toThrow();
  });
});

describe('Native Office Processing & Privacy Verification Tests', () => {
  it('redacts selected DOCX content, strips comments/tracked-deletions/docProps, and preserves table borders', async () => {
    const docxBytes = await generateSyntheticDocx();
    const session = await importDocxDocument('sample.docx', docxBytes);

    expect(session.hiddenFindings.some((f) => f.type === 'comments')).toBe(true);
    expect(session.hiddenFindings.some((f) => f.type === 'tracked_changes')).toBe(true);
    expect(session.pages[0].nativeTables?.[0].rows).toBe(3);

    const sanitized = await exportSanitizedDocx(docxBytes, {
      redactedParagraphIds: new Set(['docx-p-2']),
      redactedTableCellKeys: new Set(['docx-tbl-0:2:1']),
      eraseAllText: false,
      purgeHiddenContent: true,
    });

    const z = await JSZip.loadAsync(sanitized);
    const docXml = await z.file('word/document.xml')!.async('string');
    const coreXml = await z.file('docProps/core.xml')!.async('string');

    expect(z.file('word/comments.xml')).toBeNull();
    expect(docXml).not.toContain('SV-009482-DUMMY');
    expect(docXml).not.toContain('+00-555-0148-DUMMY');
    expect(docXml).not.toContain('CONFIDENTIAL_PREVIOUS_DRAFT_TOKEN_991');
    expect(coreXml).not.toContain('Internal Clerk Officer Sample');
    // Unrelated content & borders remain preserved
    expect(docXml).toContain('GRANT-2082-0041');
    expect(docXml).toContain('<w:tblBorders>');
  });

  it('scrubs redacted XLSX cells & veryHidden sheet from sharedStrings.xml while keeping SUM formula', async () => {
    const xlsxBytes = await generateSyntheticXlsx();
    const session = await importXlsxDocument('budget.xlsx', xlsxBytes);

    expect(session.hiddenFindings.some((f) => f.type === 'hidden_sheet')).toBe(true);

    const sanitized = await exportSanitizedXlsx(xlsxBytes, {
      redactedCells: new Set(['0:2:1']),
      eraseAllText: false,
      purgeHiddenContent: true,
    });

    const z = await JSZip.loadAsync(sanitized);
    const ssXml = await z.file('xl/sharedStrings.xml')!.async('string');
    const s1Xml = await z.file('xl/worksheets/sheet1.xml')!.async('string');

    expect(ssXml).not.toContain('Alex M. Dummy');
    expect(ssXml).not.toContain('SECRET_HIDDEN_SHEET_SSN_0001');
    expect(s1Xml).toContain('SUM(C3:C3)');
  });

  it('redacts selected PPTX shapes and scrubs presenter speaker notes', async () => {
    const pptxBytes = await generateSyntheticPptx();
    const session = await importPptxDocument('brief.pptx', pptxBytes);

    expect(session.hiddenFindings.some((f) => f.type === 'speaker_notes')).toBe(true);

    const sanitized = await exportSanitizedPptx(pptxBytes, {
      redactedShapeKeys: new Set(['0:sp-1']),
      eraseAllText: false,
      purgeHiddenContent: true,
    });

    const z = await JSZip.loadAsync(sanitized);
    const s1 = await z.file('ppt/slides/slide1.xml')!.async('string');
    const notes = await z.file('ppt/notesSlides/notesSlide1.xml')!.async('string');

    expect(s1).not.toContain('INS-8821-DUMMY');
    expect(notes).not.toContain('PRIVATE_SPEAKER_NOTE_SECRET_TOKEN_774');
    expect(s1).toContain('PUBLIC INFRASTRUCTURE BRIEFING');
  });

  it('blocks verification when removed tokens leak into export and passes when clean', async () => {
    const docxBytes = await generateSyntheticDocx();
    const session = await importDocxDocument('sample.docx', docxBytes);
    session.pages[0].removedStringsForVerification = ['SV-009482-DUMMY'];
    session.pages[0].nativeParagraphs![2].redacted = true;

    // 1. Passing clean DOCX + clean AI ZIP
    const cleanDocx = await exportSanitizedDocx(docxBytes, {
      redactedParagraphIds: new Set(['docx-p-2']),
      redactedTableCellKeys: new Set(),
      eraseAllText: false,
      purgeHiddenContent: true,
    });
    const cleanPkg = new JSZip();
    cleanPkg.file('structure/document_structure.json', JSON.stringify(extractSanitizedStructure(session)));
    const cleanZipBytes = await cleanPkg.generateAsync({ type: 'uint8array' });

    const passReport = await verifyExportPrivacy({
      session,
      exportedOfficeBytes: cleanDocx,
      aiPackageZipBytes: cleanZipBytes,
    });
    expect(passReport.status).toBe('verified_safe');

    // 2. Failing verification when unredacted original bytes are tested as export
    const failReport = await verifyExportPrivacy({
      session,
      exportedOfficeBytes: docxBytes,
    });
    expect(failReport.status).toBe('verification_failed');
    expect(failReport.blockedReasons.length).toBeGreaterThan(0);
  });

  it('generates valid synthetic PDF containing dummy citizen text for redaction testing', async () => {
    const pdfBytes = await generateSyntheticPdf();
    const classified = classifyDocument('permit.pdf', pdfBytes);
    expect(classified.category).toBe('pdf');
    expect(pdfBytes.byteLength).toBeGreaterThan(1000);
  });

  it('extracts nested w:sdt DOCX blocks, long XLSX cells beyond 32 chars & AA columns, PPTX grouped shapes & tables, and multi-file batches', async () => {
    // 1. DOCX with <w:sdt><w:sdtContent> wrapper and long paragraph text
    const docxZip = new JSZip();
    const longClause =
      'FULL_UNTRUNCATED_CLAUSE_TEXT_SECTION_42_MINISTRY_APPROVAL_AND_ARCHIVE_REGISTER_VERIFY_COMPLETE';
    docxZip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
       <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
         <w:body>
           <w:sdt><w:sdtContent>
             <w:p><w:r><w:t>${longClause}</w:t></w:r></w:p>
           </w:sdtContent></w:sdt>
         </w:body>
       </w:document>`
    );
    const docxBytes = await docxZip.generateAsync({ type: 'uint8array' });
    const docxSession = await importDocxDocument('sdt_full.docx', docxBytes);
    expect(docxSession.pages[0].nativeParagraphs?.some((p) => p.text === longClause)).toBe(true);

    const scrubbedDocx = await exportSanitizedDocx(docxBytes, {
      redactedParagraphIds: new Set(['docx-p-0']),
      redactedTableCellKeys: new Set(),
      eraseAllText: false,
      purgeHiddenContent: true,
    });
    const docxOutXml = await (await JSZip.loadAsync(scrubbedDocx))
      .file('word/document.xml')!
      .async('string');
    expect(docxOutXml).not.toContain(longClause);

    // 2. XLSX with >32-char string + column AA1 (index 26)
    const xlsxZip = new JSZip();
    const longExcelCell =
      'VERY_LONG_SPREADSHEET_RECORD_PAST_THIRTY_TWO_CHARS_FOR_EXACT_PRESERVATION_CHECK';
    xlsxZip.file(
      'xl/workbook.xml',
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
         <sheets><sheet name="Register" sheetId="1" r:id="rId1"/></sheets>
       </workbook>`
    );
    xlsxZip.file(
      'xl/_rels/workbook.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
         <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
       </Relationships>`
    );
    xlsxZip.file(
      'xl/sharedStrings.xml',
      `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>${longExcelCell}</t></si></sst>`
    );
    xlsxZip.file(
      'xl/worksheets/sheet1.xml',
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
         <sheetData>
           <row r="1">
             <c r="A1" t="s"><v>0</v></c>
             <c r="AA1" t="b"><v>1</v></c>
           </row>
         </sheetData>
       </worksheet>`
    );
    const xlsxBytes = await xlsxZip.generateAsync({ type: 'uint8array' });
    const xlsxSession = await importXlsxDocument('wide.xlsx', xlsxBytes);
    const tbl = xlsxSession.pages[0].nativeTables![0];
    expect(tbl.cols).toBe(27);
    expect(tbl.cells.find((c) => c.col === 0)?.text).toBe(longExcelCell);
    expect(tbl.cells.find((c) => c.col === 26)?.text).toBe('TRUE');

    // 3. PPTX with grouped shape + native slide table
    const pptxZip = new JSZip();
    pptxZip.file(
      'ppt/presentation.xml',
      `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldSz cx="9144000" cy="5143500"/></p:presentation>`
    );
    pptxZip.file(
      'ppt/slides/slide1.xml',
      `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
         <p:cSld><p:spTree>
           <p:grpSp>
             <p:sp><p:txBody><a:p><a:r><a:t>GROUPED_SECRET_LABEL</a:t></a:r></a:p></p:txBody></p:sp>
           </p:grpSp>
           <p:graphicFrame><a:graphic><a:graphicData><a:tbl>
             <a:tr><a:tc><a:txBody><a:p><a:r><a:t>SLIDE_TABLE_CELL_TOKEN</a:t></a:r></a:p></a:txBody></a:tc></a:tr>
           </a:tbl></a:graphicData></a:graphic></p:graphicFrame>
         </p:spTree></p:cSld>
       </p:sld>`
    );
    const pptxBytes = await pptxZip.generateAsync({ type: 'uint8array' });
    const pptxSession = await importPptxDocument('grouped_and_table.pptx', pptxBytes);
    expect(pptxSession.pages[0].nativeSlideShapes?.some((s) => s.kind === 'textbox')).toBe(true);
    expect(pptxSession.pages[0].nativeSlideShapes?.some((s) => s.kind === 'table')).toBe(true);

    const scrubbedPptx = await exportSanitizedPptx(pptxBytes, {
      redactedShapeKeys: new Set(['0:sp-0', '0:tbl-0']),
      eraseAllText: false,
      purgeHiddenContent: true,
    });
    const pptxOut = await (await JSZip.loadAsync(scrubbedPptx))
      .file('ppt/slides/slide1.xml')!
      .async('string');
    expect(pptxOut).not.toContain('GROUPED_SECRET_LABEL');
    expect(pptxOut).not.toContain('SLIDE_TABLE_CELL_TOKEN');

    // 4. Multi-file batch combiner combines pages sequentially with distinct indices
    const batchSession = await loadMultipleDocumentsFromEntries([
      { fileName: 'doc1.docx', bytes: docxBytes },
      { fileName: 'sheet2.xlsx', bytes: xlsxBytes },
      { fileName: 'deck3.pptx', bytes: pptxBytes },
    ]);
    expect(batchSession.pageCount).toBe(3);
    expect(batchSession.pages.map((p) => p.index)).toEqual([0, 1, 2]);
  });
});

describe('Fidelity Enhancements, File/Page Removal & Universal Multi-Format Export Tests', () => {
  const TINY_PNG_DATA_URL =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

  it('parses OOXML embedded chart XML (barChart/categories/values) and PPTX connectors + DOCX shapes cleanly', async () => {
    const chartXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <c:chart>
          <c:title><c:tx><c:rich><a:p><a:r><a:t>District Budget Allocation</a:t></a:r></a:p></c:rich></c:tx></c:title>
          <c:plotArea>
            <c:barChart>
              <c:barDir val="col"/>
              <c:ser>
                <c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>FY 2082</c:v></c:pt></c:strCache></c:strRef></c:tx>
                <c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Kathmandu</c:v></c:pt><c:pt idx="1"><c:v>Pokhara</c:v></c:pt></c:strCache></c:strRef></c:cat>
                <c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>140</c:v></c:pt><c:pt idx="1"><c:v>95</c:v></c:pt></c:numCache></c:numRef></c:val>
              </c:ser>
            </c:barChart>
          </c:plotArea>
        </c:chart>
      </c:chartSpace>`;
    const parsedChart = parseOoxmlChartXml(chartXml);
    expect(parsedChart).not.toBeNull();
    expect(parsedChart?.kind).toBe('bar');
    expect(parsedChart?.title).toBe('District Budget Allocation');
    expect(parsedChart?.categories).toEqual(['Kathmandu', 'Pokhara']);
    expect(parsedChart?.series[0].values).toEqual([140, 95]);

    // PPTX with a connector shape (<p:cxnSp>) and ellipse shape
    const pptxZip = new JSZip();
    pptxZip.file(
      'ppt/presentation.xml',
      `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldSz cx="9144000" cy="5143500"/></p:presentation>`
    );
    pptxZip.file(
      'ppt/slides/slide1.xml',
      `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
         <p:cSld><p:spTree>
           <p:sp>
             <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></p:spPr>
             <p:txBody><a:p><a:r><a:t>OVAL_NODE_SECRET</a:t></a:r></a:p></p:txBody>
           </p:sp>
           <p:cxnSp>
             <p:spPr><a:xfrm><a:off x="2743200" y="1371600"/><a:ext cx="1828800" cy="0"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="19050"><a:tailEnd type="triangle"/></a:ln></p:spPr>
           </p:cxnSp>
         </p:spTree></p:cSld>
       </p:sld>`
    );
    const pptxSession = await importPptxDocument('diagram.pptx', await pptxZip.generateAsync({ type: 'uint8array' }));
    expect(pptxSession.pages[0].nativeSlideShapes?.length).toBeGreaterThanOrEqual(2);
    expect(pptxSession.pages[0].nativeSlideShapes?.some((s) => s.kind === 'shape')).toBe(true);

    // DOCX with <mc:AlternateContent> + DrawingML textbox <wps:wsp> + VML <w:pict>
    const docxZip = new JSZip();
    docxZip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
       <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                   xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                   xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                   xmlns:v="urn:schemas-microsoft-com:vml">
         <w:body>
           <w:p>
             <w:r>
               <mc:AlternateContent>
                 <mc:Choice Requires="wps">
                   <w:drawing>
                     <wps:wsp>
                       <wps:txbx><w:txbxContent><w:p><w:r><w:t>DRAWINGML_BOX_UNIQUE</w:t></w:r></w:p></w:txbxContent></wps:txbx>
                     </wps:wsp>
                   </w:drawing>
                 </mc:Choice>
                 <mc:Fallback>
                   <w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>VML_FALLBACK_SHOULD_SKIP</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>
                 </mc:Fallback>
               </mc:AlternateContent>
             </w:r>
           </w:p>
         </w:body>
       </w:document>`
    );
    const docxSession = await importDocxDocument('shapes.docx', await docxZip.generateAsync({ type: 'uint8array' }));
    const allDocxText = (docxSession.pages[0].nativeParagraphs || []).map((p) => p.text).join(' ');
    expect(allDocxText).toContain('DRAWINGML_BOX_UNIQUE');
    expect(allDocxText).not.toContain('VML_FALLBACK_SHOULD_SKIP');
  });

  it('removes added files or specific pages cleanly while maintaining provenance and null on last item removal', async () => {
    const d1 = await generateSyntheticDocx();
    const x2 = await generateSyntheticXlsx();
    const p3 = await generateSyntheticPptx();

    const batch = await loadMultipleDocumentsFromEntries([
      { fileName: 'first.docx', bytes: d1 },
      { fileName: 'second.xlsx', bytes: x2 },
      { fileName: 'third.pptx', bytes: p3 },
    ]);
    expect(batch.pageCount).toBe(4); // 1 docx + 2 xlsx sheets + 1 pptx slide

    // Delete middle file (second.xlsx, 2 sheets) via removeSourceFileFromSession
    const secondFileId = batch.pages[1].sourceFileId!;
    const afterFileDelete = removeSourceFileFromSession(batch, secondFileId)!;
    expect(afterFileDelete).not.toBeNull();
    expect(afterFileDelete.pageCount).toBe(2);
    expect(afterFileDelete.pages.map((p) => p.sourceFileName)).toEqual([
      'first.docx',
      'third.pptx',
    ]);
    expect(afterFileDelete.pages.map((p) => p.index)).toEqual([0, 1]);

    // Delete remaining PPTX page (index 1) -> restores single-file metadata cleanly
    const afterPageDelete = removePagesFromSession(afterFileDelete, [1])!;
    expect(afterPageDelete).not.toBeNull();
    expect(afterPageDelete.pageCount).toBe(1);
    expect(afterPageDelete.fileName).toBe('first.docx');
    expect(afterPageDelete.category).toBe('docx');
    expect(afterPageDelete.originalBufferBase64).toBeTruthy();

    // Deleting the final remaining page returns null so UI returns to Dashboard
    const afterLastDelete = removePagesFromSession(afterPageDelete, [0]);
    expect(afterLastDelete).toBeNull();
  });

  it('builds valid metadata-free DOCX, XLSX, PPTX, and matching-format export bundles for selected pages', async () => {
    const docxBytes = await generateSyntheticDocx();
    const pptxBytes = await generateSyntheticPptx();
    const batch = await loadMultipleDocumentsFromEntries([
      { fileName: 'alpha.docx', bytes: docxBytes },
      { fileName: 'beta.pptx', bytes: pptxBytes },
    ]);
    // Inject minimal valid PNG dataURLs so wrapper builders operate in headless Node tests
    batch.pages.forEach((pg) => {
      pg.currentDataUrl = TINY_PNG_DATA_URL;
      pg.originalDataUrl = TINY_PNG_DATA_URL;
    });

    // 1. Standalone wrappers
    const docxWrap = await exportPagesToDocxWrapper([batch.pages[0]]);
    const zDocx = await JSZip.loadAsync(docxWrap);
    expect(zDocx.file('word/document.xml')).not.toBeNull();
    expect(zDocx.file('word/media/page_1.png')).not.toBeNull();

    const xlsxWrap = await exportPagesToXlsxWrapper(batch.pages);
    const zXlsx = await JSZip.loadAsync(xlsxWrap);
    expect(zXlsx.file('xl/workbook.xml')).not.toBeNull();
    expect(zXlsx.file('xl/worksheets/sheet2.xml')).not.toBeNull();
    expect(zXlsx.file('xl/drawings/drawing1.xml')).not.toBeNull();

    const pptxWrap = await exportPagesToPptxWrapper(batch.pages);
    const zPptx = await JSZip.loadAsync(pptxWrap);
    expect(zPptx.file('ppt/presentation.xml')).not.toBeNull();
    expect(zPptx.file('ppt/slides/slide2.xml')).not.toBeNull();

    // 2. Selective match_original when selecting ONLY alpha.docx -> direct native .docx
    const singleOriginal = await exportSelectedPagesInFormat(batch, [batch.pages[0]], 'match_original');
    expect(singleOriginal.fileName).toBe('alpha_sanitized.docx');
    expect(singleOriginal.formatLabel).toBe('DOCX');

    // 3. Multi-file match_original when selecting both alpha.docx + beta.pptx -> ZIP containing .docx + .pptx
    const multiOriginal = await exportSelectedPagesInFormat(batch, batch.pages, 'match_original');
    expect(multiOriginal.fileName.endsWith('.zip')).toBe(true);
    const multiZip = await JSZip.loadAsync(multiOriginal.bytes);
    const names = Object.keys(multiZip.files);
    expect(names.some((n) => n.endsWith('alpha_sanitized.docx'))).toBe(true);
    expect(names.some((n) => n.endsWith('beta_sanitized.pptx'))).toBe(true);

    // 4. Privacy verifier passes on generated DOCX wrapper
    const report = await verifyExportPrivacy({
      session: { ...batch, pages: [batch.pages[0]], pageCount: 1 },
      exportedOfficeBytes: docxWrap,
    });
    expect(report.status).toBe('verified_safe');
  });

  it('preserves exact paper sizes and portrait/landscape orientations across DOCX sections, PPTX slides, XLSX pageSetup, and PDF/DOCX exports', async () => {
    // 1. Multi-section DOCX: Portrait A4 -> Landscape Legal -> Landscape A4 via w:orient="landscape"
    const docxZip = new JSZip();
    docxZip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
       <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
         <w:body>
           <w:p>
             <w:pPr>
               <w:sectPr>
                 <w:pgSz w:w="11906" w:h="16838"/>
                 <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
               </w:sectPr>
             </w:pPr>
             <w:r><w:t>Section 1 Portrait A4</w:t></w:r>
           </w:p>
           <w:p>
             <w:pPr>
               <w:sectPr>
                 <w:pgSz w:w="20160" w:h="12240" w:orient="landscape"/>
                 <w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/>
               </w:sectPr>
             </w:pPr>
             <w:r><w:t>Section 2 Landscape Legal</w:t></w:r>
           </w:p>
           <w:p><w:r><w:t>Section 3 Landscape A4 Swapped</w:t></w:r></w:p>
           <w:sectPr>
             <w:pgSz w:w="11906" w:h="16838" w:orient="landscape"/>
             <w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080"/>
           </w:sectPr>
         </w:body>
       </w:document>`
    );
    const docxSession = await importDocxDocument('mixed_sizes.docx', await docxZip.generateAsync({ type: 'uint8array' }));
    expect(docxSession.pageCount).toBe(3);

    const s1 = docxSession.pages[0];
    expect(s1.physicalWidthPt).toBeCloseTo(11906 / 20, 1);
    expect(s1.physicalHeightPt).toBeCloseTo(16838 / 20, 1);
    expect(s1.width).toBeLessThan(s1.height);

    const s2 = docxSession.pages[1];
    expect(s2.physicalWidthPt).toBeCloseTo(1008, 1);
    expect(s2.physicalHeightPt).toBeCloseTo(612, 1);
    expect(s2.width).toBeGreaterThan(s2.height);

    const s3 = docxSession.pages[2];
    expect(s3.physicalWidthPt).toBeCloseTo(16838 / 20, 1);
    expect(s3.physicalHeightPt).toBeCloseTo(11906 / 20, 1);
    expect(s3.width).toBeGreaterThan(s3.height);

    // 2. Portrait PPTX (7.5in x 10in -> 540pt x 720pt)
    const pptxZip = new JSZip();
    pptxZip.file(
      'ppt/presentation.xml',
      `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldSz cx="6858000" cy="9144000"/></p:presentation>`
    );
    pptxZip.file(
      'ppt/slides/slide1.xml',
      `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
         <p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Portrait Slide</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>
       </p:sld>`
    );
    const pptxSession = await importPptxDocument('portrait.pptx', await pptxZip.generateAsync({ type: 'uint8array' }));
    expect(pptxSession.pages[0].physicalWidthPt).toBeCloseTo(540, 1);
    expect(pptxSession.pages[0].physicalHeightPt).toBeCloseTo(720, 1);
    expect(pptxSession.pages[0].width).toBeLessThan(pptxSession.pages[0].height);

    // 3. Landscape A4 Excel worksheet (<pageSetup paperSize="9" orientation="landscape"/>)
    const xlsxZip = new JSZip();
    xlsxZip.file(
      'xl/workbook.xml',
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
         <sheets><sheet name="LandscapeA4" sheetId="1" r:id="rId1"/></sheets>
       </workbook>`
    );
    xlsxZip.file(
      'xl/_rels/workbook.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
         <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
       </Relationships>`
    );
    xlsxZip.file(
      'xl/worksheets/sheet1.xml',
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
         <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>ColA</t></is></c></row></sheetData>
         <pageSetup paperSize="9" orientation="landscape"/>
       </worksheet>`
    );
    const xlsxSession = await importXlsxDocument('landscape_a4.xlsx', await xlsxZip.generateAsync({ type: 'uint8array' }));
    expect(xlsxSession.pages[0].physicalWidthPt).toBeCloseTo(841.89, 1);
    expect(xlsxSession.pages[0].physicalHeightPt).toBeCloseTo(595.28, 1);
    expect(xlsxSession.pages[0].width).toBeGreaterThan(xlsxSession.pages[0].height);

    // 4. Export mixed pages (Portrait A4 + Landscape Legal) -> DOCX wrapper & PDF preserve per-page sizes
    const exportPages = [
      { ...s1, currentDataUrl: TINY_PNG_DATA_URL, originalDataUrl: TINY_PNG_DATA_URL },
      { ...s2, currentDataUrl: TINY_PNG_DATA_URL, originalDataUrl: TINY_PNG_DATA_URL },
    ];
    const mixedDocxBytes = await exportPagesToDocxWrapper(exportPages);
    const mixedDocxXml = await (await JSZip.loadAsync(mixedDocxBytes))
      .file('word/document.xml')!
      .async('string');
    expect(mixedDocxXml).toContain('<w:pgSz w:w="11906" w:h="16838"/>');
    expect(mixedDocxXml).toContain('<w:pgSz w:w="20160" w:h="12240" w:orient="landscape"/>');

    const mixedPdfBytes = await exportSanitizedPdf(exportPages);
    const loadedPdf = await PDFDocument.load(mixedPdfBytes);
    expect(loadedPdf.getPageCount()).toBe(2);
    expect(loadedPdf.getPage(0).getWidth()).toBeCloseTo(11906 / 20, 1);
    expect(loadedPdf.getPage(0).getHeight()).toBeCloseTo(16838 / 20, 1);
    expect(loadedPdf.getPage(1).getWidth()).toBeCloseTo(1008, 1);
    expect(loadedPdf.getPage(1).getHeight()).toBeCloseTo(612, 1);
  });

  it('renders tilted straight arrows, bentConnector3 horizontal arrowheads, custGeom Beziers, and alpha fills accurately', () => {
    const createCtxRecorder = () => {
      const ops: Array<{ op: string; args: unknown[] }> = [];
      let fillStyleVal: unknown = '';
      let strokeStyleVal: unknown = '';
      const ctx = {
        get fillStyle() {
          return fillStyleVal;
        },
        set fillStyle(v: unknown) {
          fillStyleVal = v;
          ops.push({ op: 'setFillStyle', args: [v] });
        },
        get strokeStyle() {
          return strokeStyleVal;
        },
        set strokeStyle(v: unknown) {
          strokeStyleVal = v;
          ops.push({ op: 'setStrokeStyle', args: [v] });
        },
        lineWidth: 1,
        lineCap: 'butt',
        lineJoin: 'miter',
        save: () => ops.push({ op: 'save', args: [] }),
        restore: () => ops.push({ op: 'restore', args: [] }),
        translate: (x: number, y: number) => ops.push({ op: 'translate', args: [x, y] }),
        rotate: (a: number) => ops.push({ op: 'rotate', args: [a] }),
        scale: (x: number, y: number) => ops.push({ op: 'scale', args: [x, y] }),
        beginPath: () => ops.push({ op: 'beginPath', args: [] }),
        closePath: () => ops.push({ op: 'closePath', args: [] }),
        moveTo: (x: number, y: number) => ops.push({ op: 'moveTo', args: [x, y] }),
        lineTo: (x: number, y: number) => ops.push({ op: 'lineTo', args: [x, y] }),
        bezierCurveTo: (x1: number, y1: number, x2: number, y2: number, x: number, y: number) =>
          ops.push({ op: 'bezierCurveTo', args: [x1, y1, x2, y2, x, y] }),
        quadraticCurveTo: (x1: number, y1: number, x: number, y: number) =>
          ops.push({ op: 'quadraticCurveTo', args: [x1, y1, x, y] }),
        rect: (x: number, y: number, w: number, h: number) => ops.push({ op: 'rect', args: [x, y, w, h] }),
        roundRect: (x: number, y: number, w: number, h: number, r: unknown) =>
          ops.push({ op: 'roundRect', args: [x, y, w, h, r] }),
        ellipse: (...args: unknown[]) => ops.push({ op: 'ellipse', args }),
        setLineDash: (d: number[]) => ops.push({ op: 'setLineDash', args: [d] }),
        stroke: () => ops.push({ op: 'stroke', args: [] }),
        fill: () => ops.push({ op: 'fill', args: [] }),
      } as unknown as CanvasRenderingContext2D;
      return { ctx, ops };
    };

    // 1. Parse <a:spPr> with avLst, alpha, and stealth lg arrowhead
    const spPrXml = `
      <a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:xfrm rot="1800000" flipH="1"><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm>
        <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 12500"/></a:avLst></a:prstGeom>
        <a:solidFill><a:srgbClr val="1D4ED8"><a:alpha val="50000"/></a:srgbClr></a:solidFill>
        <a:ln w="25400" cap="rnd"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill><a:tailEnd type="stealth" w="lg" len="med"/></a:ln>
      </a:spPr>`;
    const spPrDoc = new DOMParser().parseFromString(spPrXml, 'application/xml');
    const parsedStyle = extractShapeStyleFromSpPr(spPrDoc.documentElement);
    expect(parsedStyle.rotDeg).toBeCloseTo(30, 3);
    expect(parsedStyle.flipH).toBe(true);
    expect(parsedStyle.adjustments?.adj).toBeCloseTo(0.125, 4);
    expect(parsedStyle.fillAlpha).toBeCloseTo(0.5, 4);
    expect(parsedStyle.strokeWidthPt).toBeCloseTo(2, 3);
    expect(parsedStyle.tailEndType).toBe('stealth');
    expect(parsedStyle.tailEndW).toBe('lg');

    // 2. Tilted shallow straight connector (bw=100, bh=2) stays diagonal (y1 != y2)
    const recShallow = createCtxRecorder();
    drawVectorShapeOnCanvas(recShallow.ctx, 10, 20, 100, 2, {
      prst: 'straightConnector1',
      strokeColor: '#0F172A',
      strokeWidthPx: 2,
      tailEndType: 'triangle',
    });
    const shallowMoves = recShallow.ops.filter((o) => o.op === 'moveTo');
    const shallowLines = recShallow.ops.filter((o) => o.op === 'lineTo');
    expect(shallowMoves[0].args[1]).toBe(20);
    expect(Number(shallowLines[0].args[1])).toBeGreaterThan(21);

    // 3. Pure horizontal connector (bh=0) stays strictly horizontal (y1 === y2)
    const recHoriz = createCtxRecorder();
    drawVectorShapeOnCanvas(recHoriz.ctx, 10, 20, 100, 0, {
      prst: 'line',
      strokeColor: '#0F172A',
      strokeWidthPx: 2,
      tailEndType: 'triangle',
    });
    expect(recHoriz.ops.find((o) => o.op === 'moveTo')?.args).toEqual([10, 20]);
    expect(recHoriz.ops.find((o) => o.op === 'lineTo')?.args[1]).toBe(20);

    // 4. bentConnector3 draws 3 orthogonal segments and horizontal arrowhead (rotate === 0)
    const recBent = createCtxRecorder();
    drawVectorShapeOnCanvas(recBent.ctx, 0, 0, 120, 80, {
      prst: 'bentConnector3',
      strokeColor: '#1D4ED8',
      strokeWidthPx: 2,
      tailEndType: 'triangle',
    });
    const bentRotates = recBent.ops.filter((o) => o.op === 'rotate');
    expect(bentRotates[0].args[0]).toBe(0);
    const bentSegs = recBent.ops.filter((o) => o.op === 'lineTo').slice(0, 3);
    expect(bentSegs[0].args).toEqual([60, 0]);
    expect(bentSegs[1].args).toEqual([60, 80]);

    // 5. custGeom cubic Bezier + alpha fill emits rgba(..., 0.500)
    const custXml = `
      <a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:custGeom><a:pathLst><a:path w="100" h="100">
          <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
          <a:cubicBezTo><a:pt x="30" y="0"/><a:pt x="70" y="100"/><a:pt x="100" y="100"/></a:cubicBezTo>
          <a:close/>
        </a:path></a:pathLst></a:custGeom>
        <a:solidFill><a:srgbClr val="1D4ED8"><a:alpha val="50000"/></a:srgbClr></a:solidFill>
      </a:spPr>`;
    const custStyle = extractShapeStyleFromSpPr(
      new DOMParser().parseFromString(custXml, 'application/xml').documentElement
    );
    const recCust = createCtxRecorder();
    drawVectorShapeOnCanvas(recCust.ctx, 10, 20, 200, 100, custStyle);
    expect(recCust.ops.some((o) => o.op === 'bezierCurveTo')).toBe(true);
    expect(recCust.ops.some((o) => o.op === 'setFillStyle' && o.args[0] === 'rgba(29, 78, 216, 0.500)')).toBe(true);
  });

  it('inherits PPTX slideLayout/slideMaster placeholder geometry & typography and preserves exact Excel sub-cell anchors and DOCX VML tilted lines', async () => {
    // 1. PPTX placeholder inheritance + horizontal (height=0) vs tilted connector + rotated group
    const pptxZip = new JSZip();
    pptxZip.file(
      'ppt/presentation.xml',
      `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldSz cx="9144000" cy="5143500"/></p:presentation>`
    );
    pptxZip.file(
      'ppt/slideMasters/slideMaster1.xml',
      `<p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
         <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
         <p:txStyles><p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4400" b="1"/></a:lvl1pPr></p:titleStyle></p:txStyles>
       </p:sldMaster>`
    );
    pptxZip.file(
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
         <Relationship Id="rIdM" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
       </Relationships>`
    );
    pptxZip.file(
      'ppt/slideLayouts/slideLayout1.xml',
      `<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
         <p:cSld><p:spTree>
           <p:sp>
             <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>
             <p:spPr><a:xfrm><a:off x="914400" y="1828800"/><a:ext cx="7315200" cy="914400"/></a:xfrm></p:spPr>
           </p:sp>
         </p:spTree></p:cSld>
       </p:sldLayout>`
    );
    pptxZip.file(
      'ppt/slides/_rels/slide1.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
         <Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
       </Relationships>`
    );
    pptxZip.file(
      'ppt/slides/slide1.xml',
      `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
         <p:cSld><p:spTree>
           <p:sp>
             <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>
             <p:txBody><a:p><a:r><a:t>INHERITED_CENTER_TITLE</a:t></a:r></a:p></p:txBody>
           </p:sp>
           <p:cxnSp>
             <p:spPr><a:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="2540000" cy="0"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="19050"><a:tailEnd type="triangle"/></a:ln></p:spPr>
           </p:cxnSp>
           <p:cxnSp>
             <p:spPr><a:xfrm><a:off x="1270000" y="2540000"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="19050"><a:tailEnd type="stealth"/></a:ln></p:spPr>
           </p:cxnSp>
         </p:spTree></p:cSld>
       </p:sld>`
    );
    const pptxSession = await importPptxDocument('layout_inherit.pptx', await pptxZip.generateAsync({ type: 'uint8array' }));
    const shapes = pptxSession.pages[0].nativeSlideShapes!;
    const titleShape = shapes[0];
    // Slide size = 720pt x 405pt, pxPerPt = 2 -> canvas 1440 x 810. Layout box = 72pt, 144pt, 576pt x 72pt
    expect(pptxSession.pages[0].width).toBe(1440);
    expect(pptxSession.pages[0].height).toBe(810);
    expect(titleShape.bbox).toEqual({ x: 144, y: 288, width: 1152, height: 144 });
    expect(titleShape.paragraphs[0].fontSizePt).toBe(44);
    expect(titleShape.paragraphs[0].align).toBe('center');
    // Horizontal connector preserves height 0; tilted connector preserves 2:1 ratio (200 x 100 px)
    expect(shapes[1].bbox.height).toBe(0);
    expect(shapes[2].bbox).toEqual({ x: 200, y: 400, width: 200, height: 100 });

    // 2. Excel sub-cell colOff/rowOff & absoluteAnchor parsing
    const xlsxZip = new JSZip();
    xlsxZip.file(
      'xl/worksheets/_rels/sheet1.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
         <Relationship Id="rIdD" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
       </Relationships>`
    );
    xlsxZip.file(
      'xl/drawings/drawing1.xml',
      `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
         <xdr:twoCellAnchor>
           <xdr:from><xdr:col>1</xdr:col><xdr:colOff>457200</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>228600</xdr:rowOff></xdr:from>
           <xdr:to><xdr:col>4</xdr:col><xdr:colOff>95250</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>190500</xdr:rowOff></xdr:to>
           <xdr:cxnSp><xdr:spPr><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="12700"><a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp>
         </xdr:twoCellAnchor>
         <xdr:absoluteAnchor>
           <xdr:pos x="952500" y="476250"/>
           <xdr:ext cx="1905000" cy="0"/>
           <xdr:cxnSp><xdr:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="12700"><a:tailEnd type="arrow"/></a:ln></xdr:spPr></xdr:cxnSp>
         </xdr:absoluteAnchor>
       </xdr:wsDr>`
    );
    const overlays = await parseSheetDrawings(xlsxZip, 'xl/worksheets/sheet1.xml', {});
    expect(overlays.length).toBe(2);
    expect(overlays[0].anchorMode).toBe('twoCell');
    expect(overlays[0].fromColOffPx).toBeCloseTo(48, 2);
    expect(overlays[0].fromRowOffPx).toBeCloseTo(24, 2);
    expect(overlays[0].toColOffPx).toBeCloseTo(10, 2);
    expect(overlays[0].toRowOffPx).toBeCloseTo(20, 2);
    expect(overlays[1].anchorMode).toBe('absolute');
    expect(overlays[1].absXPx).toBeCloseTo(100, 2);
    expect(overlays[1].absYPx).toBeCloseTo(50, 2);
    expect(overlays[1].exactZeroH).toBe(true);

    // 3. DOCX VML tilted line & narrow table preservation
    const docxZip = new JSZip();
    docxZip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
       <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                   xmlns:v="urn:schemas-microsoft-com:vml">
         <w:body>
           <w:p><w:r><w:pict><v:line from="10pt,20pt" to="110pt,70pt"><v:stroke endarrow="block"/></v:line></w:pict><w:t>VML_LINE_LABEL</w:t></w:r></w:p>
           <w:tbl><w:tblPr><w:tblW w:w="2880" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/></w:tblGrid>
             <w:tr><w:tc><w:p><w:r><w:t>Narrow1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Narrow2</w:t></w:r></w:p></w:tc></w:tr>
           </w:tbl>
         </w:body>
       </w:document>`
    );
    const docxSession = await importDocxDocument('vml_and_narrow_tbl.docx', await docxZip.generateAsync({ type: 'uint8array' }));
    expect(docxSession.pages[0].nativeParagraphs?.[0].text).toContain('VML_LINE_LABEL');
    expect(docxSession.pages[0].nativeTables?.[0].cols).toBe(2);
  });
});
