# Ministry of Home Affairs — CivicRedact (Offline Document Cleaning & AI-Assisted Reconstruction)

**Developed by:** Subodh Kiran Pun Magar  

**CivicRedact** is an offline-first document sanitization workstation configured for the **Ministry of Home Affairs** to handle sensitive or confidential files. It enables operators to remove selected information or all text while preserving original layout, borders, tables, graphics, and native Office structure as faithfully as possible—then verify privacy compliance before packaging clean material for AI-assisted reconstruction.

---

## Key Capabilities

1. **Multi-Format Document Import**
   - **Raster Images**: JPG/JPEG, PNG, TIFF (multi-page via `utif`), BMP, WebP (EXIF/XMP/IPTC stripped on re-encode).
   - **PDF (`pdfjs-dist` + `pdf-lib`)**: Distinguishes native text-layer PDFs from scanned PDFs, extracts native text bounding boxes, and exports flattened, metadata-stripped PDFs so removed text cannot be recovered.
   - **Native Office OpenXML (`jszip` + `@xmldom/xmldom`)**:
     - **Word (`.docx`)**: Preserves paragraphs, tables, borders, page dimensions, headers/footers, and embedded media; strips selected paragraphs/table cells, comments, tracked deletions (`w:del`), hidden text (`w:vanish`), and `docProps` metadata.
     - **Excel (`.xlsx`)**: Preserves worksheets, column widths, merged cells, and non-redacted formulas; clears selected cells, scrubs unreferenced `xl/sharedStrings.xml` entries, and purges `hidden`/`veryHidden` sheets, hidden rows/columns, comments, and metadata.
     - **PowerPoint (`.pptx`)**: Preserves slides, shapes, slide dimensions, and graphics; scrubs selected slide shapes, presenter speaker notes (`notesSlides`), comments, and metadata.

2. **Two Primary Cleaning Modes**
   - **Manual Brush Erase**: Continuous gap-free pixel painting (`PointerEvents` supporting mouse, touch, and stylus), accurate zoomed/panned coordinate mapping, adjustable brush size (`4px–120px`), White/Black/Custom solid fills, optional local neighborhood background approximation, per-page undo/redo, reset page, and clear all edits.
   - **ERASE ALL TEXT**: Combines native text coordinate extraction, local offline `tesseract.js` OCR (`eng` + `nep` Devanagari), and local computer-vision layout line segmentation. Detected regions open in an interactive **Review Overlay** so logos, stamps, signatures, and borders can be excluded before permanent pixel baking.

3. **Privacy Verification & AI-Ready Packaging (`PREPARE FOR AI`)**
   - Exports `CivicRedact_AI_Package.zip` containing `sanitized_pages/*.png`, `structure/document_structure.json`, `manifest.json` (with SHA-256 checksums), `AI_RECONSTRUCTION_PROMPT.md`, and `verification_report.json`.
   - Runs automated byte-level, XML-level, PDF content-stream, and ZIP containment checks reporting **Verified Safe**, **Verification Incomplete**, or **Verification Failed**.
   - **Air-Gapped Offline Lock**: Enabled by default. Optional AI reconstruction (`/api/ai/reconstruct`) can only be triggered manually after unlocking and passing **Verified Safe**.

---

## Technology Choices & Rationale

- **Frontend**: React 19 + TypeScript + Tailwind CSS v4 + HTML5 Canvas 2D (`PointerEvents` & direct `ImageData` pixel mutation). Zero external CDN runtime dependencies.
- **Offline Engines**:
  - `pdfjs-dist` + `pdf-lib` (pure JS PDF rendering and clean flattened PDF generation, zero native binary dependencies on Windows).
  - `tesseract.js` + `@tesseract.js-data/eng` + `@tesseract.js-data/nep` served locally from `/assets/tessdata/` for offline English & Nepali OCR.
  - `jszip` + `@xmldom/xmldom` for direct, lossless OpenXML inspection and redaction of `.docx`, `.xlsx`, and `.pptx`.
  - `utif` for pure JS multi-page TIFF decoding/encoding.
- **Local Server**: Express (`server.ts`) serving the bundled frontend, local offline worker/OCR assets, and optional user-initiated `/api/ai/reconstruct` route.

---

## Installation & Windows Startup

See [`docs/DEPLOYMENT.md`](docs/DEPLOYMENT.md) for full offline bundling instructions.

```bash
# Install dependencies (online staging machine)
npm install

# Run automated test suite
npm test

# Start development server on http://localhost:3000
npm run dev
```

On Windows (offline target workstation):
Double-click `start-windows.bat` or run `.\start-windows.ps1`.
