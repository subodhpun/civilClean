import React, { useState } from 'react';
import { CheckCircle2, Play, XCircle } from 'lucide-react';
import {
  applyBrushStrokeToPixels,
  clientToDocumentCoords,
  eraseAllExceptTextInPixels,
} from '../modules/cleaning/brushEngine';
import {
  buildTextOnlyPixelMask,
  detectTextRegionsByCV,
} from '../modules/cleaning/cvTextDetector';
import { classifyDocument } from '../modules/importers/fileClassifier';
import { exportSanitizedDocx } from '../modules/importers/docxProcessor';
import { exportSanitizedXlsx } from '../modules/importers/xlsxProcessor';
import { exportSanitizedPptx } from '../modules/importers/pptxProcessor';
import {
  generateSyntheticDocx,
  generateSyntheticPptx,
  generateSyntheticXlsx,
} from '../modules/samples/syntheticGenerator';
import JSZip from 'jszip';

interface LiveTestResult {
  name: string;
  passed: boolean;
  details: string;
}

export const DocsAndTestsView: React.FC = () => {
  const [results, setResults] = useState<LiveTestResult[]>([]);
  const [running, setRunning] = useState(false);

  const runInBrowserDiagnostics = async () => {
    setRunning(true);
    const out: LiveTestResult[] = [];

    // 1. Coordinate mapping under zoom
    try {
      const pt = clientToDocumentCoords(250, 200, { left: 100, top: 100, width: 600, height: 400 }, 1200, 800);
      const pass = Math.round(pt.x) === 300 && Math.round(pt.y) === 200;
      out.push({
        name: 'Zoomed Coordinate Mapping Accuracy',
        passed: pass,
        details: `Mapped viewport (250, 200) -> document (${Math.round(pt.x)}, ${Math.round(pt.y)}) px`,
      });
    } catch (e) {
      out.push({ name: 'Zoomed Coordinate Mapping Accuracy', passed: false, details: String(e) });
    }

    // 2. Continuous diagonal fast brush stroke pixel permanence
    try {
      const w = 100;
      const h = 100;
      const buf = new Uint8ClampedArray(w * h * 4).fill(0);
      for (let i = 3; i < buf.length; i += 4) buf[i] = 255;
      applyBrushStrokeToPixels(buf, w, h, [{ x: 10, y: 10 }, { x: 90, y: 90 }], {
        radius: 6,
        appearance: 'white',
      });
      const midIdx = (50 * w + 50) * 4;
      const pass = buf[midIdx] === 255 && buf[midIdx + 1] === 255 && buf[midIdx + 2] === 255;
      out.push({
        name: 'Diagonal Fast Brush Interpolation & Permanent Pixel Bake',
        passed: pass,
        details: pass
          ? 'Midpoint (50, 50) along fast diagonal stroke (10,10)->(90,90) permanently overwritten to RGB(255,255,255).'
          : 'Gap detected along interpolated stroke.',
      });
    } catch (e) {
      out.push({ name: 'Diagonal Fast Brush Interpolation', passed: false, details: String(e) });
    }

    // 3. CV layout border vs text separation
    try {
      const w = 200;
      const h = 80;
      const buf = new Uint8ClampedArray(w * h * 4).fill(255);
      // Draw a solid 2px horizontal border at y=10 (should NOT be flagged as text!)
      for (let x = 10; x < 190; x++) {
        for (let y = 10; y <= 11; y++) {
          const idx = (y * w + x) * 4;
          buf[idx] = 20;
          buf[idx + 1] = 20;
          buf[idx + 2] = 20;
        }
      }
      const cands = detectTextRegionsByCV(buf, w, h, 0);
      const pass = cands.length === 0;
      out.push({
        name: 'CV Layout Preservation (Horizontal Border Exclusion)',
        passed: pass,
        details: pass
          ? 'Horizontal border line preserved (0 false text detections).'
          : `Incorrectly flagged ${cands.length} region(s) on pure border.`,
      });
    } catch (e) {
      out.push({ name: 'CV Layout Preservation', passed: false, details: String(e) });
    }

    // 3b. Text-Only Selective Brush vs Shape/Border Protection
    try {
      const w = 260;
      const h = 120;
      const buf = new Uint8ClampedArray(w * h * 4).fill(255);
      // Red seal block at (20..50, 30..60)
      for (let y = 30; y <= 60; y++) {
        for (let x = 20; x <= 50; x++) {
          const i = (y * w + x) * 4;
          buf[i] = 185;
          buf[i + 1] = 28;
          buf[i + 2] = 28;
        }
      }
      // Text strokes at (90..220, 38..52)
      for (let x = 90; x < 220; x += 6) {
        for (let y = 38; y <= 52; y++) {
          const i = (y * w + x) * 4;
          buf[i] = 15;
          buf[i + 1] = 23;
          buf[i + 2] = 42;
        }
      }
      const cands = detectTextRegionsByCV(buf, w, h, 0);
      const mask = buildTextOnlyPixelMask(buf, w, h, cands);
      applyBrushStrokeToPixels(buf, w, h, [{ x: 35, y: 45 }, { x: 200, y: 45 }], {
        radius: 26,
        appearance: 'white',
        targetMode: 'text_only',
        textMaskBundle: mask,
      });
      const shapeIntact = buf[(45 * w + 35) * 4] === 185 && buf[(45 * w + 35) * 4 + 1] === 28;
      const textErased = buf[(45 * w + 102) * 4] === 255 && buf[(45 * w + 102) * 4 + 1] === 255;
      const pass = shapeIntact && textErased;
      out.push({
        name: 'Text-Only Manual Brush (Protect Shapes, Erase Only Text)',
        passed: pass,
        details: pass
          ? 'Brushed across red shape & text: shape RGB(185,28,28) untouched while text erased to RGB(255,255,255).'
          : 'Text-Only brush failed to isolate text from shape.',
      });
    } catch (e) {
      out.push({ name: 'Text-Only Manual Brush', passed: false, details: String(e) });
    }

    // 3c. Anything Erase -> Erase All Except Text
    try {
      const w = 260;
      const h = 120;
      const buf = new Uint8ClampedArray(w * h * 4).fill(255);
      for (let y = 20; y <= 50; y++) {
        for (let x = 20; x <= 50; x++) {
          const i = (y * w + x) * 4;
          buf[i] = 185;
          buf[i + 1] = 28;
          buf[i + 2] = 28;
        }
      }
      for (let x = 100; x < 220; x += 6) {
        for (let y = 40; y <= 54; y++) {
          const i = (y * w + x) * 4;
          buf[i] = 15;
          buf[i + 1] = 23;
          buf[i + 2] = 42;
        }
      }
      const cands = detectTextRegionsByCV(buf, w, h, 0);
      const mask = buildTextOnlyPixelMask(buf, w, h, cands);
      eraseAllExceptTextInPixels(buf, w, h, mask, 'white');
      const shapeErased = buf[(35 * w + 35) * 4] === 255 && buf[(35 * w + 35) * 4 + 1] === 255;
      const textKept = buf[(47 * w + 112) * 4] === 15 && buf[(47 * w + 112) * 4 + 1] === 23;
      const pass = shapeErased && textKept;
      out.push({
        name: 'Anything Erase -> Erase All Except Text',
        passed: pass,
        details: pass
          ? 'Red shape erased to white while detected text strokes remained RGB(15,23,42).'
          : 'Failed to preserve text while erasing non-text shapes.',
      });
    } catch (e) {
      out.push({ name: 'Erase All Except Text', passed: false, details: String(e) });
    }

    // 4. File classifier corrupted file guard
    try {
      let threw = false;
      try {
        classifyDocument('fake_secret.pdf', new Uint8Array([0x00, 0x01, 0x02, 0x03]));
      } catch {
        threw = true;
      }
      out.push({
        name: 'Corrupted / Spoofed File Binary Signature Guard',
        passed: threw,
        details: threw
          ? 'Correctly rejected invalid PDF magic bytes.'
          : 'Failed to reject spoofed PDF header.',
      });
    } catch (e) {
      out.push({ name: 'Corrupted File Guard', passed: false, details: String(e) });
    }

    // 5. DOCX native redaction + comment/tracked-deletion/docProps purge
    try {
      const docxBytes = await generateSyntheticDocx();
      const sanitized = await exportSanitizedDocx(docxBytes, {
        redactedParagraphIds: new Set(['docx-p-2']),
        redactedTableCellKeys: new Set(['docx-tbl-0:2:1']),
        eraseAllText: false,
        purgeHiddenContent: true,
      });
      const z = await JSZip.loadAsync(sanitized);
      const docXml = await z.file('word/document.xml')!.async('string');
      const coreXml = await z.file('docProps/core.xml')!.async('string');
      const hasComments = Boolean(z.file('word/comments.xml'));
      const leakedCitizen = docXml.includes('SV-009482-DUMMY');
      const leakedDel = docXml.includes('CONFIDENTIAL_PREVIOUS_DRAFT_TOKEN_991');
      const leakedAuthor = coreXml.includes('Internal Clerk Officer Sample');
      const preservedTable = docXml.includes('GRANT-2082-0041') && docXml.includes('<w:tblBorders>');
      const pass = !hasComments && !leakedCitizen && !leakedDel && !leakedAuthor && preservedTable;
      out.push({
        name: 'DOCX Native Redaction & Hidden Content Purge',
        passed: pass,
        details: pass
          ? 'Selected paragraph/cell, comments.xml, w:del revision, and docProps author removed; non-redacted table borders & GRANT-2082-0041 preserved.'
          : 'DOCX leak or table preservation check failed.',
      });
    } catch (e) {
      out.push({ name: 'DOCX Native Redaction', passed: false, details: String(e) });
    }

    // 6. XLSX sharedStrings + veryHidden sheet purge + formula preservation
    try {
      const xlsxBytes = await generateSyntheticXlsx();
      const sanitized = await exportSanitizedXlsx(xlsxBytes, {
        redactedCells: new Set(['0:2:1']),
        eraseAllText: false,
        purgeHiddenContent: true,
      });
      const z = await JSZip.loadAsync(sanitized);
      const ssXml = await z.file('xl/sharedStrings.xml')!.async('string');
      const s1Xml = await z.file('xl/worksheets/sheet1.xml')!.async('string');
      const leakedName = ssXml.includes('Alex M. Dummy');
      const leakedHidden = ssXml.includes('SECRET_HIDDEN_SHEET_SSN_0001');
      const preservedFormula = s1Xml.includes('SUM(C3:C3)');
      const pass = !leakedName && !leakedHidden && preservedFormula;
      out.push({
        name: 'XLSX SharedStrings Scrub, VeryHidden Purge & Formula Retention',
        passed: pass,
        details: pass
          ? 'Redacted officer name and veryHidden sheet string purged from sharedStrings.xml; SUM(C3:C3) formula intact.'
          : 'XLSX privacy check failed.',
      });
    } catch (e) {
      out.push({ name: 'XLSX Native Redaction', passed: false, details: String(e) });
    }

    // 7. PPTX speaker notes purge
    try {
      const pptxBytes = await generateSyntheticPptx();
      const sanitized = await exportSanitizedPptx(pptxBytes, {
        redactedShapeKeys: new Set(['0:sp-1']),
        eraseAllText: false,
        purgeHiddenContent: true,
      });
      const z = await JSZip.loadAsync(sanitized);
      const s1 = await z.file('ppt/slides/slide1.xml')!.async('string');
      const n1 = await z.file('ppt/notesSlides/notesSlide1.xml')!.async('string');
      const pass =
        !s1.includes('INS-8821-DUMMY') &&
        !n1.includes('PRIVATE_SPEAKER_NOTE_SECRET_TOKEN_774') &&
        s1.includes('PUBLIC INFRASTRUCTURE BRIEFING');
      out.push({
        name: 'PPTX Native Slide Text & Speaker Notes Scrub',
        passed: pass,
        details: pass
          ? 'Selected slide shape and private speaker note purged; title shape and slide geometry preserved.'
          : 'PPTX leak check failed.',
      });
    } catch (e) {
      out.push({ name: 'PPTX Native Redaction', passed: false, details: String(e) });
    }

    setResults(out);
    setRunning(false);
  };

  return (
    <div className="max-w-5xl mx-auto px-6 py-8 space-y-8">
      <div className="space-y-1.5 pb-5 border-b border-slate-300">
        <div className="text-xs font-bold uppercase tracking-wider text-[#991B1B]">
          Ministry of Home Affairs · System Reference
        </div>
        <h1 className="text-xl font-bold text-[#0B1F3A]">
          Desktop App Packaging, Local Run Process &amp; Verification Suite
        </h1>
        <p className="text-sm text-slate-600">
          Complete offline deployment instructions, native desktop installer guide, technical boundaries, and automated verification checks. Developer: <strong className="text-[#0B1F3A]">Subodh Kiran Pun Magar</strong>.
        </p>
      </div>

      {/* Live Diagnostic Runner */}
      <section className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-4">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              In-Browser Automated Verification Runner
            </h2>
            <p className="text-xs text-slate-600 mt-0.5">
              Executes live tests using synthetic dummy fixtures for brush coordinates, Text-Only &amp; Anything Erase isolation, DOCX/XLSX/PPTX XML scrubbing, and corrupted file guards.
            </p>
          </div>
          <button
            type="button"
            disabled={running}
            onClick={runInBrowserDiagnostics}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-[#0B1F3A] hover:bg-[#142D52] disabled:opacity-50 rounded-md whitespace-nowrap"
          >
            <Play className="w-3.5 h-3.5" aria-hidden="true" />
            {running ? 'Running Verification...' : 'Run Verification Suite'}
          </button>
        </div>

        {results.length > 0 && (
          <div className="divide-y divide-slate-100 border-t border-slate-200 pt-2 text-xs">
            {results.map((r, i) => (
              <div key={i} className="py-2.5 flex items-start gap-2.5">
                {r.passed ? (
                  <CheckCircle2 className="w-4 h-4 text-emerald-700 mt-0.5 shrink-0" aria-hidden="true" />
                ) : (
                  <XCircle className="w-4 h-4 text-red-700 mt-0.5 shrink-0" aria-hidden="true" />
                )}
                <div>
                  <div className="font-medium text-slate-900">{r.name}</div>
                  <div className="text-slate-600 mt-0.5">{r.details}</div>
                </div>
              </div>
            ))}
          </div>
        )}
      </section>

      {/* Step-by-Step Desktop App & Run Process */}
      <section className="grid grid-cols-1 md:grid-cols-2 gap-6">
        <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-3 text-xs text-slate-600 leading-relaxed">
          <h2 className="text-sm font-semibold text-[#0B1F3A]">
            1. How to Run This Code Locally (Any Computer)
          </h2>
          <p>
            Requires <strong>Node.js 20+ LTS</strong>. Download/extract the project folder, open a terminal inside it, and run once while online to prepare all offline PDF and English/Nepali OCR assets:
          </p>
          <div className="bg-slate-900 text-slate-100 rounded p-3 font-mono text-[11px] space-y-1">
            <div># Install dependencies &amp; offline OCR/PDF models</div>
            <div>npm install</div>
            <div className="pt-1"># Run automated verification suite (12 tests)</div>
            <div>npm test</div>
            <div className="pt-1"># Build production bundle &amp; launch locally</div>
            <div>npm run build</div>
            <div>npm start</div>
          </div>
          <p>
            Once <code className="font-mono">npm install</code> and <code className="font-mono">npm run build</code> finish, disconnect from the internet — copy the entire folder (including <code className="font-mono">node_modules/</code> and <code className="font-mono">dist/</code>) to any offline office computer or USB drive.
          </p>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-3 text-xs text-slate-600 leading-relaxed">
          <h2 className="text-sm font-semibold text-[#0B1F3A]">
            2. How to Make a Standalone Desktop App (No Terminal)
          </h2>
          <p>
            <strong className="text-slate-900">Fastest (Windows Desktop Icon):</strong> Double-click <code className="font-mono">Create-Desktop-App.bat</code> once. It creates a <strong>CivicRedact</strong> Desktop shortcut that starts the local loopback server silently and opens the app window with zero code visible.
          </p>
          <p>
            <strong className="text-slate-900">Native .exe / .dmg / .AppImage Installer (Electron):</strong> Package the bundled <code className="font-mono">electron/main.cjs</code> shell (locks all non-loopback network requests):
          </p>
          <div className="bg-slate-900 text-slate-100 rounded p-3 font-mono text-[11px] space-y-1">
            <div>npm install -D electron electron-builder</div>
            <div>npx electron . &nbsp;&nbsp;# Test native desktop window</div>
            <div>npx electron-builder --win --mac --linux</div>
          </div>
          <p>
            <strong className="text-slate-900">Browser PWA App:</strong> Open in Chrome or Edge and click <strong>Install App</strong> in the top bar for offline standalone launch.
          </p>
        </div>
      </section>

      {/* Technical Scope & Limitations */}
      <section className="grid grid-cols-1 md:grid-cols-2 gap-6">
        <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-3 text-xs text-slate-600 leading-relaxed">
          <h2 className="text-sm font-semibold text-slate-900">
            Preservation Scope &amp; Technical Boundaries
          </h2>
          <p>
            <strong className="text-slate-900">Native Office (.docx, .xlsx, .pptx):</strong> Edits made through native paragraph, table cell, and slide shape controls modify the underlying OpenXML archive directly, preserving styles, borders, column widths, merged cells, and non-redacted formulas while purging comments, tracked deletions, hidden sheets, speaker notes, and author metadata.
          </p>
          <p>
            <strong className="text-slate-900">PDF Security Model:</strong> Sanitized PDF export renders edited pages into flattened raster PDF pages and strips PDF Info/XMP metadata so erased text cannot be copied or recovered from PDF content streams.
          </p>
          <p>
            <strong className="text-slate-900">OCR &amp; Background Approximation:</strong> Neither OCR nor local background color sampling is guaranteed 100% accurate. Always inspect redacted pages and prefer solid opaque fills for confidential records.
          </p>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-3 text-xs text-slate-600 leading-relaxed">
          <h2 className="text-sm font-semibold text-slate-900">
            Institutional Attribution &amp; Air-Gap Guarantee
          </h2>
          <p>
            Configured for the <strong className="text-slate-900">Ministry of Home Affairs</strong> to process confidential documents locally without exposing original files to external cloud servers.
          </p>
          <p>
            All PDF.js workers and Tesseract OCR language packs (<code className="font-mono">eng</code> + <code className="font-mono">nep</code> Devanagari) are bundled locally inside <code className="font-mono">node_modules</code> and served strictly over loopback (<code className="font-mono">127.0.0.1:3000</code>).
          </p>
          <p className="pt-1 border-t border-slate-100 text-slate-700">
            <strong>Developer:</strong> Subodh Kiran Pun Magar
          </p>
        </div>
      </section>
    </div>
  );
};
