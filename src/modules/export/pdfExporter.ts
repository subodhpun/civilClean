import { PDFDocument } from 'pdf-lib';
import { DocumentPage } from '../../types/document';
import { dataUrlToBytes } from './imageExporter';

/**
 * Builds a flattened, sanitized PDF containing only baked pixel images of each page,
 * preserving physical page dimensions while stripping all PDF metadata and eliminating
 * any recoverable underlying text or object layers.
 */
export async function exportSanitizedPdf(pages: DocumentPage[]): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.create();

  // Explicitly clear all PDF Info metadata fields
  pdfDoc.setTitle('');
  pdfDoc.setAuthor('');
  pdfDoc.setSubject('');
  pdfDoc.setKeywords([]);
  pdfDoc.setProducer('Sanitized Export');
  pdfDoc.setCreator('Sanitized Export');

  for (const page of pages) {
    const pngBytes = dataUrlToBytes(page.currentDataUrl);
    const embeddedPng = await pdfDoc.embedPng(pngBytes);

    const ptWidth =
      page.physicalWidthPt && Number.isFinite(page.physicalWidthPt) && page.physicalWidthPt > 0
        ? page.physicalWidthPt
        : Math.max(1, page.width * 0.75);
    const ptHeight =
      page.physicalHeightPt && Number.isFinite(page.physicalHeightPt) && page.physicalHeightPt > 0
        ? page.physicalHeightPt
        : Math.max(1, page.height * 0.75);

    const pdfPage = pdfDoc.addPage([ptWidth, ptHeight]);
    pdfPage.drawImage(embeddedPng, {
      x: 0,
      y: 0,
      width: ptWidth,
      height: ptHeight,
    });
  }

  return pdfDoc.save({ useObjectStreams: false });
}
