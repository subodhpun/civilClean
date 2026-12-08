# Export & Privacy Verification Specification

CivicRedact treats privacy verification as a mandatory gate prior to external AI submission.

## Verification States

- **Verified Safe**: All applicable checks passed with zero residual removed strings, zero unpurged hidden Office artifacts (when purge is enabled), and zero forbidden entries in the AI ZIP package.
- **Verification Incomplete**: Export succeeded, but zero redaction operations were recorded during the session (for example, an already-clean blank form). Operator manual review is required.
- **Verification Failed**: Automated inspection detected a removed string inside exported PDF bytes, Office XML (`word/document.xml`, `xl/sharedStrings.xml`, `ppt/slides/*.xml`), or AI package files—or detected unpurged comments/revisions/history. AI submission is blocked.

## Automated Checks Performed

1. **Pixel Permanence (Images & Flattened PDFs)**:
   - Manual brush strokes and full-text erasures mutate the underlying RGBA pixel buffer (`ImageData`) directly. No reversible overlay layer is exported.
   - Image exports re-encode via Canvas/UTIF, stripping EXIF, IPTC, XMP, and GPS metadata.
   - PDF exports flatten edited pages into clean raster PDF pages via `pdf-lib` and strip PDF Info metadata (`Title`, `Author`, `Subject`, `Creator`, `Producer`, `Keywords`).
2. **OpenXML Deep Audit (`.docx`, `.xlsx`, `.pptx`)**:
   - Scans every `.xml` and `.rels` entry inside the exported ZIP archive for any token present in `removedStringsForVerification`.
   - Verifies `xl/sharedStrings.xml` has wiped entries no longer referenced by non-redacted cells.
   - Verifies comments (`word/comments*.xml`, `xl/comments*`, `ppt/comments/*`), tracked deletions (`<w:del>`), presenter notes (`ppt/notesSlides/*`), and `docProps/core.xml` / `app.xml` fields are scrubbed.
3. **AI-Ready Package Containment Audit**:
   - Inspects every file in `AI_READY_PACKAGE.zip` to confirm zero original unredacted files, zero `originalDataUrl`, zero `originalBufferBase64`, zero `undoStack`/`redoStack` entries, and zero temporary files exist.

## Known Technical Limitations

- **Native Office Brush Sync**: Pixel brush strokes on Office previews automatically redact overlapping native text elements whose bounding boxes intersect the stroke, and always appear in flattened PDF/PNG and AI-package image exports. For arbitrary visual graphics inside `.docx`/`.xlsx`/`.pptx` where exact XML shape coordinates differ from flow preview, export as **Flattened PDF** or **PNG** for guaranteed visual pixel redaction.
- **OCR Accuracy**: Automated OCR (`eng` / `nep`) and computer-vision detection can miss stylized text or flag dense graphics. Operators must always inspect the review overlay and final sanitized preview before exporting.
