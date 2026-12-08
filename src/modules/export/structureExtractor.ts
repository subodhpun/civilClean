import { DocumentSession } from '../../types/document';

export interface SanitizedDocumentStructure {
  schemaVersion: '1.0';
  documentCategory: DocumentSession['category'];
  sourceFormat: DocumentSession['format'];
  pageCount: number;
  pages: Array<{
    pageNumber: number;
    label: string;
    pixelDimensions: { width: number; height: number };
    physicalPoints?: { widthPt: number; heightPt: number };
    redactedRegions: Array<{
      x: number;
      y: number;
      width: number;
      height: number;
      method: string;
    }>;
    tables: Array<{
      id: string;
      rows: number;
      cols: number;
      bbox?: { x: number; y: number; width: number; height: number };
      cells: Array<{
        row: number;
        col: number;
        rowSpan?: number;
        colSpan?: number;
        hasBorder: boolean;
        status: 'preserved' | 'redacted';
        safeContent: string;
      }>;
    }>;
    paragraphs: Array<{
      id: string;
      align?: string;
      fontSizePt?: number;
      bold?: boolean;
      status: 'preserved' | 'redacted';
      safeContent: string;
    }>;
    slideShapes: Array<{
      id: string;
      kind: string;
      bbox: { x: number; y: number; width: number; height: number };
      status: 'preserved' | 'redacted';
      safeContent: string;
    }>;
  }>;
}

/**
 * Extracts non-sensitive structural layout metadata for AI reconstruction.
 * Any redacted cell, paragraph, shape, or region is emitted strictly as "[REDACTED]"
 * with zero reference to original unredacted strings or undo history.
 */
export function extractSanitizedStructure(session: DocumentSession): SanitizedDocumentStructure {
  return {
    schemaVersion: '1.0',
    documentCategory: session.category,
    sourceFormat: session.format,
    pageCount: session.pages.length,
    pages: session.pages.map((p, idx) => ({
      pageNumber: idx + 1,
      label: p.label,
      pixelDimensions: { width: p.width, height: p.height },
      physicalPoints:
        p.physicalWidthPt && p.physicalHeightPt
          ? { widthPt: p.physicalWidthPt, heightPt: p.physicalHeightPt }
          : undefined,
      redactedRegions: p.redactedRegions.map((r) => ({
        x: Math.round(r.bbox.x),
        y: Math.round(r.bbox.y),
        width: Math.round(r.bbox.width),
        height: Math.round(r.bbox.height),
        method: r.method,
      })),
      tables: (p.nativeTables || []).map((t) => ({
        id: t.id,
        rows: t.rows,
        cols: t.cols,
        bbox: t.bbox,
        cells: t.cells.map((c) => ({
          row: c.row,
          col: c.col,
          rowSpan: c.rowSpan,
          colSpan: c.colSpan,
          hasBorder: c.hasBorder,
          status: c.redacted ? 'redacted' : 'preserved',
          safeContent: c.redacted ? '[REDACTED]' : c.text,
        })),
      })),
      paragraphs: (p.nativeParagraphs || []).map((para) => ({
        id: para.id,
        align: para.align,
        fontSizePt: para.fontSizePt,
        bold: para.bold,
        status: para.redacted ? 'redacted' : 'preserved',
        safeContent: para.redacted ? '[REDACTED]' : para.text,
      })),
      slideShapes: (p.nativeSlideShapes || []).map((sh) => ({
        id: sh.id,
        kind: sh.kind,
        bbox: sh.bbox,
        status: sh.redacted ? 'redacted' : 'preserved',
        safeContent: sh.redacted
          ? '[REDACTED]'
          : sh.paragraphs.map((sp) => (sp.redacted ? '[REDACTED]' : sp.text)).join('\n'),
      })),
    })),
  };
}
