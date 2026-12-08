import * as pdfjsLib from 'pdfjs-dist';
import {
  DocumentPage,
  DocumentSession,
  HiddenArtifactFinding,
  TextCandidate,
} from '../../types/document';

let workerConfigured = false;
function ensurePdfWorker() {
  if (!workerConfigured && typeof window !== 'undefined') {
    pdfjsLib.GlobalWorkerOptions.workerSrc = '/assets/pdf.worker.min.mjs';
    workerConfigured = true;
  }
}

export async function importPdfDocument(
  fileName: string,
  bytes: Uint8Array
): Promise<DocumentSession> {
  ensurePdfWorker();

  const loadingTask = pdfjsLib.getDocument({
    data: new Uint8Array(bytes),
    useSystemFonts: true,
  });

  const pdfDoc = await loadingTask.promise;
  const numPages = pdfDoc.numPages;
  if (numPages === 0) {
    throw new Error('The PDF document contains zero pages.');
  }

  const pages: DocumentPage[] = [];
  const hiddenFindings: HiddenArtifactFinding[] = [];
  let hasAnyNativeText = false;

  // Inspect document-level PDF metadata
  try {
    const meta = await pdfDoc.getMetadata();
    const info = meta?.info as Record<string, unknown> | undefined;
    if (info && Object.keys(info).length > 0) {
      hiddenFindings.push({
        id: 'pdf-info-meta',
        type: 'metadata',
        location: 'PDF Document Info & XMP Metadata',
        description: `PDF contains metadata fields (${Object.keys(info).slice(0, 6).join(', ')}). These will be stripped in the sanitized export.`,
        severity: 'medium',
        purged: false,
      });
    }
  } catch {
    // Metadata inspection failure is non-fatal
  }

  // Render pages at 2.0x scale (144 DPI equivalent for standard 72pt PDF) for crisp visual inspection & redaction
  const renderScale = 2.0;

  for (let p = 1; p <= numPages; p++) {
    const page = await pdfDoc.getPage(p);
    const baseViewport = page.getViewport({ scale: 1.0 });
    const viewport = page.getViewport({ scale: renderScale });

    const canvas = document.createElement('canvas');
    canvas.width = Math.round(viewport.width);
    canvas.height = Math.round(viewport.height);
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error(`Failed to create canvas context for PDF page ${p}.`);

    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    await page.render({
      canvasContext: ctx,
      viewport,
      canvas,
      annotationMode: pdfjsLib.AnnotationMode?.ENABLE_FORMS ?? 2,
    }).promise;

    const textCandidates: TextCandidate[] = [];
    try {
      const textContent = await page.getTextContent();
      for (let i = 0; i < textContent.items.length; i++) {
        const item = textContent.items[i] as {
          str?: string;
          transform?: number[];
          width?: number;
          height?: number;
        };
        const rawText = (item.str || '').trim();
        if (!rawText || !item.transform) continue;

        hasAnyNativeText = true;
        // Convert PDF user-space coordinates into viewport pixel coordinates
        const tx = pdfjsLib.Util.transform(viewport.transform, item.transform);
        const fontHeight = Math.hypot(tx[2], tx[3]) || (item.height ? item.height * renderScale : 14);
        const itemWidth = Math.max(8, (item.width || rawText.length * 6) * renderScale);
        const x = Math.max(0, tx[4] - 2);
        const y = Math.max(0, tx[5] - fontHeight * 0.9);

        textCandidates.push({
          id: `pdf-p${p}-t${i}`,
          pageIndex: p - 1,
          text: rawText,
          confidence: 0.99,
          source: 'native_pdf',
          bbox: {
            x,
            y,
            width: Math.min(canvas.width - x, itemWidth + 4),
            height: Math.min(canvas.height - y, fontHeight * 1.25),
          },
          selected: true,
        });
      }
    } catch {
      // Fall back to scanned classification if text stream extraction fails
    }

    const isScanned = textCandidates.length === 0;
    const dataUrl = canvas.toDataURL('image/png');

    pages.push({
      index: p - 1,
      label: `Page ${p}`,
      width: canvas.width,
      height: canvas.height,
      physicalWidthPt: baseViewport.width,
      physicalHeightPt: baseViewport.height,
      isScanned,
      currentDataUrl: dataUrl,
      originalDataUrl: dataUrl,
      undoStack: [],
      redoStack: [],
      textCandidates,
      redactedRegions: [],
      removedStringsForVerification: [],
    });
  }

  if (hasAnyNativeText) {
    hiddenFindings.push({
      id: 'pdf-text-layer',
      type: 'pdf_text_layer',
      location: 'Embedded PDF Text Objects',
      description:
        'Native text layer detected. To guarantee zero text-layer recovery, CivicRedact exports flattened pixel-baked pages with stripped metadata and no residual text stream.',
      severity: 'high',
      purged: false,
    });
  }

  const limitations: string[] = [
    hasAnyNativeText
      ? 'Native text PDF detected: Text coordinates were extracted directly from PDF objects. Sanitized PDF export flattens pages into clean rasterized PDF pages so removed text cannot be copied or recovered from PDF content streams.'
      : 'Scanned/image-based PDF detected: Use Erase All Text (local OCR + CV layout detection) or the manual brush. Sanitized export produces a flattened PDF with metadata removed.',
  ];

  return {
    id: crypto.randomUUID(),
    fileName,
    format: 'pdf',
    category: 'pdf',
    importedAt: Date.now(),
    updatedAt: Date.now(),
    pages,
    hiddenFindings,
    limitations,
    purgeHiddenContentOnExport: true,
    pageCount: pages.length,
  };
}
