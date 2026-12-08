import JSZip from 'jszip';
import { DocumentPage, DocumentSession } from '../../types/document';
import { base64ToUint8Array } from '../importers/fileClassifier';
import { exportSanitizedDocx } from '../importers/docxProcessor';
import { exportSanitizedXlsx } from '../importers/xlsxProcessor';
import { exportSanitizedPptx } from '../importers/pptxProcessor';
import {
  dataUrlToBytes,
  exportSanitizedImage,
  getRasterMimeAndExt,
  mapSourceFormatToRaster,
  RasterExportFormat,
} from './imageExporter';
import { exportSanitizedPdf } from './pdfExporter';

export type ExportFormatChoice =
  | 'match_original'
  | 'pdf'
  | 'docx'
  | 'xlsx'
  | 'pptx'
  | 'png'
  | 'jpg'
  | 'tiff';

export interface ExportBundleResult {
  bytes: Uint8Array;
  fileName: string;
  mimeType: string;
  formatLabel: string;
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function safeBaseName(name: string): string {
  return (name.replace(/\.[^.]+$/, '') || 'document').replace(/[^a-zA-Z0-9._-]+/g, '_');
}

function colIndexToLetter(colIdx: number): string {
  let n = colIdx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function pageDataUrlToPngBytes(page: DocumentPage): Uint8Array {
  if (!page.currentDataUrl) return new Uint8Array(0);
  if (page.currentDataUrl.startsWith('data:image/png')) {
    return dataUrlToBytes(page.currentDataUrl);
  }
  // Fallback: raw bytes decoded from dataUrl (should already be image/png from workspace/importers)
  return dataUrlToBytes(page.currentDataUrl);
}

function resolveExactPagePt(pg: DocumentPage): { ptW: number; ptH: number } {
  const ptW =
    pg.physicalWidthPt && Number.isFinite(pg.physicalWidthPt) && pg.physicalWidthPt > 0
      ? pg.physicalWidthPt
      : Math.max(1, pg.width * 0.75);
  const ptH =
    pg.physicalHeightPt && Number.isFinite(pg.physicalHeightPt) && pg.physicalHeightPt > 0
      ? pg.physicalHeightPt
      : Math.max(1, pg.height * 0.75);
  return { ptW, ptH };
}

function matchExcelPaperAndOrientation(ptW: number, ptH: number): {
  paperSize: number;
  orientation: 'portrait' | 'landscape';
} {
  const orientation: 'portrait' | 'landscape' = ptW > ptH ? 'landscape' : 'portrait';
  const shortPt = Math.min(ptW, ptH);
  const longPt = Math.max(ptW, ptH);

  const candidates: Array<{ code: number; w: number; h: number }> = [
    { code: 1, w: 612, h: 792 }, // Letter
    { code: 3, w: 792, h: 1224 }, // Tabloid
    { code: 5, w: 612, h: 1008 }, // Legal
    { code: 8, w: 841.89, h: 1190.55 }, // A3
    { code: 9, w: 595.28, h: 841.89 }, // A4
    { code: 11, w: 419.53, h: 595.28 }, // A5
    { code: 12, w: 708.66, h: 1000.63 }, // B4
    { code: 13, w: 498.9, h: 708.66 }, // B5
  ];

  let bestCode = 9;
  let bestDist = Infinity;
  for (const c of candidates) {
    const dist = Math.hypot(c.w - shortPt, c.h - longPt);
    if (dist < bestDist) {
      bestDist = dist;
      bestCode = c.code;
    }
  }
  return { paperSize: bestCode, orientation };
}

/**
 * Builds a clean, metadata-free Word (.docx) package containing the selected sanitized pages
 * rendered pixel-for-pixel inside full-bleed section drawings so exact page size, portrait/landscape
 * orientation, shapes, seals, and redactions appear identically in Microsoft Word / LibreOffice
 * with zero leaked text.
 */
export async function exportPagesToDocxWrapper(pages: DocumentPage[]): Promise<Uint8Array> {
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`
  );

  zip.file(
    'docProps/core.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title></dc:title>
  <dc:creator></dc:creator>
  <cp:lastModifiedBy></cp:lastModifiedBy>
</cp:coreProperties>`
  );

  const relEntries: string[] = [];
  const bodyParas: string[] = [];
  let finalSectPrXml = `<w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/>
    </w:sectPr>`;

  for (let i = 0; i < pages.length; i++) {
    const pg = pages[i];
    const rId = `rImg${i + 1}`;
    const imgPath = `media/page_${i + 1}.png`;
    const pngBytes = pageDataUrlToPngBytes(pg);
    zip.file(`word/${imgPath}`, pngBytes);
    relEntries.push(
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${imgPath}"/>`
    );

    const { ptW, ptH } = resolveExactPagePt(pg);
    const cx = Math.max(12700, Math.round(ptW * 12700));
    const cy = Math.max(12700, Math.round(ptH * 12700));
    const twipW = Math.max(1440, Math.round(ptW * 20));
    const twipH = Math.max(1440, Math.round(ptH * 20));
    const orientAttr = twipW > twipH ? ' w:orient="landscape"' : '';
    const isLast = i === pages.length - 1;

    const sectPr = `<w:sectPr>${
      isLast ? '' : '<w:type w:val="nextPage"/>'
    }<w:pgSz w:w="${twipW}" w:h="${twipH}"${orientAttr}/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;

    if (isLast) {
      finalSectPrXml = sectPr;
    }

    const pPrXml = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>${
      isLast ? '' : sectPr
    }</w:pPr>`;

    bodyParas.push(`<w:p>
      ${pPrXml}
      <w:r>
        <w:drawing>
          <wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
            <wp:extent cx="${cx}" cy="${cy}"/>
            <wp:docPr id="${i + 1}" name="SanitizedPage${i + 1}"/>
            <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                  <pic:nvPicPr>
                    <pic:cNvPr id="${i + 1}" name="page_${i + 1}.png"/>
                    <pic:cNvPicPr/>
                  </pic:nvPicPr>
                  <pic:blipFill>
                    <a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
                    <a:stretch><a:fillRect/></a:stretch>
                  </pic:blipFill>
                  <pic:spPr>
                    <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  </pic:spPr>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>`);
  }

  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${relEntries.join('\n  ')}
</Relationships>`
  );

  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyParas.join('\n    ')}
    ${finalSectPrXml}
  </w:body>
</w:document>`
  );

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/**
 * Builds a clean, metadata-free PowerPoint (.pptx) presentation placing each selected
 * sanitized page full-bleed on its own slide.
 */
export async function exportPagesToPptxWrapper(pages: DocumentPage[]): Promise<Uint8Array> {
  const zip = new JSZip();

  const first = pages[0];
  const firstPt = first ? resolveExactPagePt(first) : null;
  const slideW = firstPt ? Math.max(12700, Math.round(firstPt.ptW * 12700)) : 9144000;
  const slideH = firstPt ? Math.max(12700, Math.round(firstPt.ptH * 12700)) : 5143500;

  const contentOverrides: string[] = [
    `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>`,
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`,
  ];
  const presRels: string[] = [];
  const sldIdLst: string[] = [];

  for (let i = 0; i < pages.length; i++) {
    const pg = pages[i];
    const sNum = i + 1;
    const pngBytes = pageDataUrlToPngBytes(pg);
    zip.file(`ppt/media/slide_${sNum}.png`, pngBytes);

    contentOverrides.push(
      `<Override PartName="/ppt/slides/slide${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    );
    presRels.push(
      `<Relationship Id="rId${sNum}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${sNum}.xml"/>`
    );
    sldIdLst.push(`<p:sldId id="${255 + sNum}" r:id="rId${sNum}"/>`);

    zip.file(
      `ppt/slides/_rels/slide${sNum}.xml.rels`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/slide_${sNum}.png"/>
</Relationships>`
    );

    const { ptW, ptH } = resolveExactPagePt(pg);
    const pgW = Math.max(12700, Math.round(ptW * 12700));
    const pgH = Math.max(12700, Math.round(ptH * 12700));
    const fitScale = Math.min(slideW / pgW, slideH / pgH);
    const drawW = Math.round(pgW * fitScale);
    const drawH = Math.round(pgH * fitScale);
    const offX = Math.max(0, Math.round((slideW - drawW) / 2));
    const offY = Math.max(0, Math.round((slideH - drawH) / 2));

    zip.file(
      `ppt/slides/slide${sNum}.xml`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="2" name="SanitizedSlide${sNum}"/>
          <p:cNvPicPr/>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rImg1"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${drawW}" cy="${drawH}"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
      </p:pic>
    </p:spTree>
  </p:cSld>
</p:sld>`
    );
  }

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  ${contentOverrides.join('\n  ')}
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`
  );

  zip.file(
    'docProps/core.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title></dc:title>
  <dc:creator></dc:creator>
  <cp:lastModifiedBy></cp:lastModifiedBy>
</cp:coreProperties>`
  );

  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${presRels.join('\n  ')}
</Relationships>`
  );

  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst>${sldIdLst.join('')}</p:sldIdLst>
  <p:sldSz cx="${slideW}" cy="${slideH}"/>
</p:presentation>`
  );

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/**
 * Builds a clean Excel (.xlsx) workbook with one sheet per selected page,
 * embedding the sanitized visual page render via xl/drawings/drawing*.xml AND
 * keeping non-redacted native table cells when present (redacted cells emit "[REDACTED]" or blank).
 */
export async function exportPagesToXlsxWrapper(pages: DocumentPage[]): Promise<Uint8Array> {
  const zip = new JSZip();

  const contentOverrides: string[] = [
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`,
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`,
  ];
  const wbRels: string[] = [];
  const sheetsXml: string[] = [];
  const usedSheetNames = new Set<string>();

  for (let i = 0; i < pages.length; i++) {
    const pg = pages[i];
    const sNum = i + 1;
    const rawName = (pg.label || `Sheet${sNum}`)
      .replace(/[\\/*?:[\]]/g, ' ')
      .trim()
      .slice(0, 28) || `Sheet${sNum}`;
    let sheetName = rawName;
    let suffix = 2;
    while (usedSheetNames.has(sheetName.toLowerCase())) {
      sheetName = `${rawName.slice(0, 24)}_${suffix++}`;
    }
    usedSheetNames.add(sheetName.toLowerCase());

    const pngBytes = pageDataUrlToPngBytes(pg);
    zip.file(`xl/media/page_${sNum}.png`, pngBytes);

    contentOverrides.push(
      `<Override PartName="/xl/worksheets/sheet${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    );
    contentOverrides.push(
      `<Override PartName="/xl/drawings/drawing${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
    );
    wbRels.push(
      `<Relationship Id="rId${sNum}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${sNum}.xml"/>`
    );
    sheetsXml.push(`<sheet name="${escapeXml(sheetName)}" sheetId="${sNum}" r:id="rId${sNum}"/>`);

    zip.file(
      `xl/worksheets/_rels/sheet${sNum}.xml.rels`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${sNum}.xml"/>
</Relationships>`
    );

    zip.file(
      `xl/drawings/_rels/drawing${sNum}.xml.rels`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/page_${sNum}.png"/>
</Relationships>`
    );

    const { ptW, ptH } = resolveExactPagePt(pg);
    const cx = Math.max(12700, Math.round(ptW * 12700));
    const cy = Math.max(12700, Math.round(ptH * 12700));
    const sheetSetup = matchExcelPaperAndOrientation(ptW, ptH);

    zip.file(
      `xl/drawings/drawing${sNum}.xml`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="${cx}" cy="${cy}"/>
    <xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="${sNum}" name="SanitizedPage${sNum}"/>
        <xdr:cNvPicPr/>
      </xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="rImg1"/>
        <a:stretch><a:fillRect/></a:stretch>
      </xdr:blipFill>
      <xdr:spPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      </xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
</xdr:wsDr>`
    );

    // Emit preserved non-redacted table cells below row 0 if nativeTables exist and aren't fully blanked
    const rowsXml: string[] = [];
    const firstTbl = pg.nativeTables?.[0];
    const hasFullErase = pg.redactedRegions.some((r) => r.method === 'full_text_erase');
    if (firstTbl && !hasFullErase) {
      const startRowOffset = Math.max(1, Math.ceil(pg.height / 24) + 2);
      const cellsByRow = new Map<number, typeof firstTbl.cells>();
      for (const c of firstTbl.cells) {
        const list = cellsByRow.get(c.row) || [];
        list.push(c);
        cellsByRow.set(c.row, list);
      }
      const sortedRows = Array.from(cellsByRow.keys()).sort((a, b) => a - b);
      for (const rIdx of sortedRows) {
        const rowCells = (cellsByRow.get(rIdx) || []).sort((a, b) => a.col - b.col);
        const excelRow = startRowOffset + rIdx + 1;
        const cNodes = rowCells
          .filter((c) => !c.redacted && (c.text.trim() || c.formula))
          .map((c) => {
            const ref = `${colIndexToLetter(c.col)}${excelRow}`;
            if (c.formula) {
              return `<c r="${ref}"><f>${escapeXml(c.formula)}</f></c>`;
            }
            const num = Number(c.text);
            if (c.text.trim() !== '' && !Number.isNaN(num) && /^-?\d+(\.\d+)?$/.test(c.text.trim())) {
              return `<c r="${ref}"><v>${num}</v></c>`;
            }
            return `<c r="${ref}" t="inlineStr"><is><t>${escapeXml(c.text)}</t></is></c>`;
          });
        if (cNodes.length > 0) {
          rowsXml.push(`<row r="${excelRow}">${cNodes.join('')}</row>`);
        }
      }
    }

    zip.file(
      `xl/worksheets/sheet${sNum}.xml`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>${rowsXml.join('')}</sheetData>
  <pageSetup paperSize="${sheetSetup.paperSize}" orientation="${sheetSetup.orientation}"/>
  <drawing r:id="rDraw1"/>
</worksheet>`
    );
  }

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  ${contentOverrides.join('\n  ')}
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`
  );

  zip.file(
    'docProps/core.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title></dc:title>
  <dc:creator></dc:creator>
  <cp:lastModifiedBy></cp:lastModifiedBy>
</cp:coreProperties>`
  );

  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${wbRels.join('\n  ')}
</Relationships>`
  );

  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>${sheetsXml.join('')}</sheets>
</workbook>`
  );

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export async function exportNativeScrubbedOfficeForGroup(
  pages: DocumentPage[],
  category: 'docx' | 'xlsx' | 'pptx',
  sourceBase64: string,
  purgeHiddenContent: boolean
): Promise<Uint8Array> {
  const origBytes = base64ToUint8Array(sourceBase64);
  const anyFullErase = pages.some((p) =>
    p.redactedRegions.some((r) => r.method === 'full_text_erase')
  );

  if (category === 'docx') {
    const pIds = new Set<string>();
    const cKeys = new Set<string>();
    pages.forEach((pg) => {
      pg.nativeParagraphs?.forEach((p) => {
        if (p.redacted) pIds.add(p.id);
      });
      pg.nativeTables?.forEach((t) => {
        t.cells.forEach((c) => {
          if (c.redacted) cKeys.add(`${t.id}:${c.row}:${c.col}`);
        });
      });
    });
    return exportSanitizedDocx(origBytes, {
      redactedParagraphIds: pIds,
      redactedTableCellKeys: cKeys,
      eraseAllText: anyFullErase,
      purgeHiddenContent,
    });
  }

  if (category === 'xlsx') {
    const cells = new Set<string>();
    pages.forEach((pg, idx) => {
      const sIdx = pg.nativeSheetIndex ?? pg.sourcePageIndex ?? idx;
      pg.nativeTables?.forEach((t) => {
        t.cells.forEach((c) => {
          if (c.redacted) cells.add(`${sIdx}:${c.row}:${c.col}`);
        });
      });
    });
    return exportSanitizedXlsx(origBytes, {
      redactedCells: cells,
      eraseAllText: anyFullErase,
      purgeHiddenContent,
    });
  }

  const shapeKeys = new Set<string>();
  pages.forEach((pg, idx) => {
    const sIdx = pg.sourcePageIndex ?? idx;
    pg.nativeSlideShapes?.forEach((sh) => {
      if (sh.redacted) shapeKeys.add(`${sIdx}:${sh.id}`);
    });
  });
  return exportSanitizedPptx(origBytes, {
    redactedShapeKeys: shapeKeys,
    eraseAllText: anyFullErase,
    purgeHiddenContent,
  });
}

async function exportSingleSourceGroupOriginal(
  session: DocumentSession,
  pages: DocumentPage[]
): Promise<ExportBundleResult> {
  const first = pages[0];
  const srcName = first.sourceFileName || session.fileName;
  const srcBase = safeBaseName(srcName);
  const srcCat = first.sourceCategory || session.category;
  const srcFmt = first.sourceFormat || session.format;
  const srcBuffer = first.sourceBufferBase64 ?? session.originalBufferBase64;
  const allPagesFromSource = session.pages.filter(
    (p) => (p.sourceFileId || session.id) === (first.sourceFileId || session.id)
  );
  const isFullSource = pages.length === allPagesFromSource.length;

  if (srcCat === 'image') {
    const rasterFmt: RasterExportFormat = mapSourceFormatToRaster(srcFmt);
    const { ext, mimeType } = getRasterMimeAndExt(rasterFmt);
    if (pages.length === 1) {
      const bytes = await exportSanitizedImage(pages[0].currentDataUrl, rasterFmt);
      return {
        bytes,
        fileName: `${srcBase}_sanitized.${ext}`,
        mimeType,
        formatLabel: ext.toUpperCase(),
      };
    }
    const zip = new JSZip();
    for (let i = 0; i < pages.length; i++) {
      const bytes = await exportSanitizedImage(pages[i].currentDataUrl, rasterFmt);
      zip.file(`${String(i + 1).padStart(2, '0')}_${safeBaseName(pages[i].label)}.${ext}`, bytes);
    }
    return {
      bytes: await zip.generateAsync({ type: 'uint8array' }),
      fileName: `${srcBase}_sanitized_images.zip`,
      mimeType: 'application/zip',
      formatLabel: `${ext.toUpperCase()} ZIP`,
    };
  }

  if (srcCat === 'docx') {
    const bytes =
      srcBuffer && isFullSource
        ? await exportNativeScrubbedOfficeForGroup(
            pages,
            'docx',
            srcBuffer,
            session.purgeHiddenContentOnExport
          )
        : await exportPagesToDocxWrapper(pages);
    return {
      bytes,
      fileName: `${srcBase}_sanitized.docx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      formatLabel: 'DOCX',
    };
  }

  if (srcCat === 'xlsx') {
    const bytes =
      srcBuffer && isFullSource
        ? await exportNativeScrubbedOfficeForGroup(
            pages,
            'xlsx',
            srcBuffer,
            session.purgeHiddenContentOnExport
          )
        : await exportPagesToXlsxWrapper(pages);
    return {
      bytes,
      fileName: `${srcBase}_sanitized.xlsx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      formatLabel: 'XLSX',
    };
  }

  if (srcCat === 'pptx') {
    const bytes =
      srcBuffer && isFullSource
        ? await exportNativeScrubbedOfficeForGroup(
            pages,
            'pptx',
            srcBuffer,
            session.purgeHiddenContentOnExport
          )
        : await exportPagesToPptxWrapper(pages);
    return {
      bytes,
      fileName: `${srcBase}_sanitized.pptx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      formatLabel: 'PPTX',
    };
  }

  // Default: PDF
  const pdfBytes = await exportSanitizedPdf(pages);
  return {
    bytes: pdfBytes,
    fileName: `${srcBase}_sanitized.pdf`,
    mimeType: 'application/pdf',
    formatLabel: 'PDF',
  };
}

/**
 * Exports any selected pages/files from a session in either their original inserted format(s)
 * or any user-selected target format (PDF, DOCX, XLSX, PPTX, PNG, JPG, TIFF).
 */
export async function exportSelectedPagesInFormat(
  session: DocumentSession,
  selectedPages: DocumentPage[],
  formatChoice: ExportFormatChoice
): Promise<ExportBundleResult> {
  if (selectedPages.length === 0) {
    throw new Error('Select at least one page or image to export.');
  }
  const baseName = safeBaseName(session.fileName);

  if (formatChoice === 'match_original') {
    const groups = new Map<string, DocumentPage[]>();
    for (const pg of selectedPages) {
      const gid = pg.sourceFileId || session.id;
      const list = groups.get(gid) || [];
      list.push(pg);
      groups.set(gid, list);
    }

    if (groups.size === 1) {
      return exportSingleSourceGroupOriginal(session, selectedPages);
    }

    // Multiple distinct files selected -> save each in its own inserted format inside one clean ZIP
    const bundleZip = new JSZip();
    const usedNames = new Set<string>();
    let idx = 1;
    for (const groupPages of groups.values()) {
      const itemResult = await exportSingleSourceGroupOriginal(session, groupPages);
      let entryName = `${String(idx++).padStart(2, '0')}_${itemResult.fileName}`;
      while (usedNames.has(entryName)) {
        entryName = `${idx++}_${itemResult.fileName}`;
      }
      usedNames.add(entryName);
      bundleZip.file(entryName, itemResult.bytes);
    }
    return {
      bytes: await bundleZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
      fileName: `${baseName}_sanitized_original_formats.zip`,
      mimeType: 'application/zip',
      formatLabel: 'Matching Formats ZIP',
    };
  }

  if (formatChoice === 'pdf') {
    const pdfBytes = await exportSanitizedPdf(selectedPages);
    return {
      bytes: pdfBytes,
      fileName: `${baseName}_sanitized.pdf`,
      mimeType: 'application/pdf',
      formatLabel: 'PDF',
    };
  }

  if (formatChoice === 'docx') {
    const singleGroup =
      selectedPages.every((p) => (p.sourceFileId || session.id) === (selectedPages[0].sourceFileId || session.id)) &&
      (selectedPages[0].sourceCategory || session.category) === 'docx' &&
      (selectedPages[0].sourceBufferBase64 ?? session.originalBufferBase64) &&
      selectedPages.length === session.pages.length;

    const bytes = singleGroup
      ? await exportNativeScrubbedOfficeForGroup(
          selectedPages,
          'docx',
          (selectedPages[0].sourceBufferBase64 ?? session.originalBufferBase64)!,
          session.purgeHiddenContentOnExport
        )
      : await exportPagesToDocxWrapper(selectedPages);

    return {
      bytes,
      fileName: `${baseName}_sanitized.docx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      formatLabel: 'DOCX',
    };
  }

  if (formatChoice === 'xlsx') {
    const singleGroup =
      selectedPages.every((p) => (p.sourceFileId || session.id) === (selectedPages[0].sourceFileId || session.id)) &&
      (selectedPages[0].sourceCategory || session.category) === 'xlsx' &&
      (selectedPages[0].sourceBufferBase64 ?? session.originalBufferBase64) &&
      selectedPages.length === session.pages.length;

    const bytes = singleGroup
      ? await exportNativeScrubbedOfficeForGroup(
          selectedPages,
          'xlsx',
          (selectedPages[0].sourceBufferBase64 ?? session.originalBufferBase64)!,
          session.purgeHiddenContentOnExport
        )
      : await exportPagesToXlsxWrapper(selectedPages);

    return {
      bytes,
      fileName: `${baseName}_sanitized.xlsx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      formatLabel: 'XLSX',
    };
  }

  if (formatChoice === 'pptx') {
    const singleGroup =
      selectedPages.every((p) => (p.sourceFileId || session.id) === (selectedPages[0].sourceFileId || session.id)) &&
      (selectedPages[0].sourceCategory || session.category) === 'pptx' &&
      (selectedPages[0].sourceBufferBase64 ?? session.originalBufferBase64) &&
      selectedPages.length === session.pages.length;

    const bytes = singleGroup
      ? await exportNativeScrubbedOfficeForGroup(
          selectedPages,
          'pptx',
          (selectedPages[0].sourceBufferBase64 ?? session.originalBufferBase64)!,
          session.purgeHiddenContentOnExport
        )
      : await exportPagesToPptxWrapper(selectedPages);

    return {
      bytes,
      fileName: `${baseName}_sanitized.pptx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      formatLabel: 'PPTX',
    };
  }

  // Raster format ('png' | 'jpg' | 'tiff')
  const { ext, mimeType } = getRasterMimeAndExt(formatChoice);
  if (selectedPages.length === 1) {
    const bytes = await exportSanitizedImage(selectedPages[0].currentDataUrl, formatChoice);
    return {
      bytes,
      fileName: `${safeBaseName(selectedPages[0].label)}_sanitized.${ext}`,
      mimeType,
      formatLabel: ext.toUpperCase(),
    };
  }

  const batchZip = new JSZip();
  for (let i = 0; i < selectedPages.length; i++) {
    const pg = selectedPages[i];
    const cleanBytes = await exportSanitizedImage(pg.currentDataUrl, formatChoice);
    batchZip.file(`${String(i + 1).padStart(2, '0')}_${safeBaseName(pg.label)}.${ext}`, cleanBytes);
  }
  return {
    bytes: await batchZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
    fileName: `${baseName}_sanitized_${ext}.zip`,
    mimeType: 'application/zip',
    formatLabel: `${ext.toUpperCase()} ZIP`,
  };
}
