import JSZip from 'jszip';
import {
  DOMParser,
  XMLSerializer,
  Document as XmlDocument,
  Element as XmlElement,
  Node as XmlNode,
} from '@xmldom/xmldom';
import {
  DocumentPage,
  DocumentSession,
  HiddenArtifactFinding,
  NativeTableStructure,
  TextCandidate,
} from '../../types/document';
import { arrayBufferToBase64 } from './fileClassifier';
import {
  applyLumModOff,
  drawChartOnCanvas,
  drawVectorShapeOnCanvas,
  extractColorFromElement,
  extractShapeStyleFromSpPr,
  ParsedChartSpec,
  parseOoxmlChartXml,
  parseThemeColorScheme,
  resolveOoxmlTargetPath,
  ShapeRenderStyle,
} from './officeShapesRenderer';

function colLettersToIndex(letters: string): number {
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function colIndexToLetters(index: number): string {
  let n = index + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters || 'A';
}

function parseCellRef(ref: string): { row: number; col: number } {
  const match = /^([A-Z]+)(\d+)$/i.exec(ref);
  if (!match) return { row: 0, col: 0 };
  return {
    col: colLettersToIndex(match[1].toUpperCase()),
    row: Math.max(0, Number(match[2]) - 1),
  };
}

function getElementsByLocal(
  root: XmlDocument | XmlElement | XmlNode,
  localName: string
): XmlElement[] {
  const out: XmlElement[] = [];
  const walk = (n: XmlNode) => {
    if (n.nodeType === 1) {
      const el = n as XmlElement;
      if (
        el.localName === localName ||
        el.tagName === localName ||
        el.tagName.endsWith(`:${localName}`)
      ) {
        out.push(el);
      }
    }
    for (let i = 0; i < n.childNodes.length; i++) walk(n.childNodes[i]);
  };
  walk(root);
  return out;
}

function getDirectChildren(parent: XmlElement, localName: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child.nodeType === 1) {
      const el = child as XmlElement;
      if (
        el.localName === localName ||
        el.tagName === localName ||
        el.tagName.endsWith(`:${localName}`)
      ) {
        out.push(el);
      }
    }
  }
  return out;
}

interface SheetMeta {
  name: string;
  sheetPath: string;
  state: string;
  rId: string;
}

interface XlsxCellBorder {
  top?: string;
  bottom?: string;
  left?: string;
  right?: string;
}

interface XlsxCellStyle {
  bold?: boolean;
  italic?: boolean;
  fontSizePx?: number;
  textColor?: string;
  bgColor?: string;
  align?: 'left' | 'center' | 'right';
  border?: XlsxCellBorder;
}

const THEME_IDX_TO_KEY = [
  'lt1',
  'dk1',
  'lt2',
  'dk2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
];

function resolveSpreadsheetColor(
  colorEl: XmlElement | null | undefined,
  themeColors: Record<string, string>
): string | undefined {
  if (!colorEl) return undefined;
  const rgb = colorEl.getAttribute('rgb');
  if (rgb) {
    const clean = rgb.replace(/^#/, '').trim();
    if (/^[0-9a-fA-F]{8}$/.test(clean)) {
      if (clean.slice(0, 2).toUpperCase() === '00') return undefined;
      return `#${clean.slice(2)}`;
    }
    if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean}`;
  }
  const themeAttr = colorEl.getAttribute('theme');
  if (themeAttr !== null && themeAttr !== '') {
    const key = THEME_IDX_TO_KEY[Number(themeAttr)];
    const base = key ? themeColors[key] : undefined;
    if (base) {
      const tintAttr = colorEl.getAttribute('tint');
      if (tintAttr !== null && tintAttr !== '') {
        const t = Number(tintAttr);
        if (t > 0) return applyLumModOff(base, undefined, undefined, 1 - t, undefined);
        if (t < 0) return applyLumModOff(base, undefined, undefined, undefined, 1 + t);
      }
      return base;
    }
  }
  return undefined;
}

function parseStylesXml(
  xml: string | null,
  themeColors: Record<string, string>
): XlsxCellStyle[] {
  if (!xml) return [];
  try {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const fonts: Array<{ bold?: boolean; italic?: boolean; fontSizePx?: number; color?: string }> = [];
    const fontsRoot = getElementsByLocal(doc, 'fonts')[0];
    if (fontsRoot) {
      for (const fEl of getDirectChildren(fontsRoot, 'font')) {
        const b = getElementsByLocal(fEl, 'b')[0];
        const bVal = b?.getAttribute('val');
        const bold = Boolean(b && bVal !== '0' && bVal !== 'false');
        const it = getElementsByLocal(fEl, 'i')[0];
        const italic = Boolean(it && it.getAttribute('val') !== '0');
        const szEl = getElementsByLocal(fEl, 'sz')[0];
        const szPt = szEl ? Number(szEl.getAttribute('val') || 11) : 11;
        const c = getElementsByLocal(fEl, 'color')[0];
        const color = resolveSpreadsheetColor(c, themeColors);
        fonts.push({
          bold,
          italic,
          fontSizePx: Math.max(9, Math.min(48, Math.round(szPt * (96 / 72)))),
          color,
        });
      }
    }

    const fills: Array<{ bgColor?: string }> = [];
    const fillsRoot = getElementsByLocal(doc, 'fills')[0];
    if (fillsRoot) {
      for (const fl of getDirectChildren(fillsRoot, 'fill')) {
        const pat = getElementsByLocal(fl, 'patternFill')[0];
        const pType = pat?.getAttribute('patternType') || '';
        if (pType === 'none' || pType === 'gray125') {
          fills.push({});
          continue;
        }
        const fg = pat ? getElementsByLocal(pat, 'fgColor')[0] : null;
        const bgColor = resolveSpreadsheetColor(fg, themeColors);
        fills.push({ bgColor });
      }
    }

    const borders: XlsxCellBorder[] = [];
    const bordersRoot = getElementsByLocal(doc, 'borders')[0];
    if (bordersRoot) {
      for (const br of getDirectChildren(bordersRoot, 'border')) {
        const out: XlsxCellBorder = {};
        for (const side of ['top', 'bottom', 'left', 'right'] as const) {
          const sEl = getDirectChildren(br, side)[0];
          const sStyle = sEl?.getAttribute('style');
          if (sStyle && sStyle !== 'none') {
            const cEl = getElementsByLocal(sEl, 'color')[0];
            out[side] = resolveSpreadsheetColor(cEl, themeColors) || '#334155';
          }
        }
        borders.push(out);
      }
    }

    const xfsRoot = getElementsByLocal(doc, 'cellXfs')[0];
    if (!xfsRoot) return [];
    const styles: XlsxCellStyle[] = [];
    for (const xf of getDirectChildren(xfsRoot, 'xf')) {
      const fontId = Number(xf.getAttribute('fontId') || -1);
      const fillId = Number(xf.getAttribute('fillId') || -1);
      const borderId = Number(xf.getAttribute('borderId') || -1);
      const algnEl = getElementsByLocal(xf, 'alignment')[0];
      const h = algnEl?.getAttribute('horizontal');
      const align: XlsxCellStyle['align'] =
        h === 'center' ? 'center' : h === 'right' ? 'right' : h === 'left' ? 'left' : undefined;
      styles.push({
        bold: fonts[fontId]?.bold,
        italic: fonts[fontId]?.italic,
        fontSizePx: fonts[fontId]?.fontSizePx,
        textColor: fonts[fontId]?.color,
        bgColor: fills[fillId]?.bgColor,
        align,
        border: borders[borderId],
      });
    }
    return styles;
  } catch {
    return [];
  }
}

async function resolveSheetsMeta(zip: JSZip): Promise<SheetMeta[]> {
  const parser = new DOMParser();
  const wbFile = zip.file('xl/workbook.xml');
  if (!wbFile) throw new Error('Invalid XLSX archive: missing xl/workbook.xml.');
  const wbDoc = parser.parseFromString(await wbFile.async('string'), 'application/xml');

  const relMap = new Map<string, string>();
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (relsFile) {
    const relsDoc = parser.parseFromString(await relsFile.async('string'), 'application/xml');
    for (const rel of getElementsByLocal(relsDoc, 'Relationship')) {
      const id = rel.getAttribute('Id') || '';
      const target = rel.getAttribute('Target') || '';
      if (id && target) {
        const normalized = resolveOoxmlTargetPath('xl', target);
        relMap.set(id, normalized);
      }
    }
  }

  const sheetEls = getElementsByLocal(wbDoc, 'sheet');
  return sheetEls.map((el, i) => {
    const name = el.getAttribute('name') || `Sheet ${i + 1}`;
    const state = el.getAttribute('state') || 'visible';
    const rId = el.getAttribute('r:id') || el.getAttribute('id') || '';
    const sheetPath = relMap.get(rId) || `xl/worksheets/sheet${i + 1}.xml`;
    return { name, sheetPath, state, rId };
  });
}

function parseSharedStrings(xml: string | null): string[] {
  if (!xml) return [];
  const parser = new DOMParser();
  const doc = parser.parseFromString(xml, 'application/xml');
  const sis = getElementsByLocal(doc, 'si');
  return sis.map((si) =>
    getElementsByLocal(si, 't')
      .map((t) => t.textContent || '')
      .join('')
  );
}

export interface SheetDrawingOverlay {
  kind: 'image' | 'shape' | 'chart';
  anchorMode: 'twoCell' | 'oneCell' | 'absolute';
  fromCol: number;
  fromRow: number;
  fromColOffPx: number;
  fromRowOffPx: number;
  toCol?: number;
  toRow?: number;
  toColOffPx?: number;
  toRowOffPx?: number;
  absXPx?: number;
  absYPx?: number;
  widthPx?: number;
  heightPx?: number;
  exactZeroW?: boolean;
  exactZeroH?: boolean;
  imageEl?: HTMLImageElement;
  shapeStyle?: ShapeRenderStyle;
  shapeText?: string;
  shapeTextFontPx?: number;
  shapeTextBold?: boolean;
  shapeTextAlign?: 'left' | 'center' | 'right';
  shapeTextAnchorV?: 't' | 'ctr' | 'b';
  textColor?: string;
  chartSpec?: ParsedChartSpec;
}

function getMimeFromPath(path: string): string {
  const lower = path.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  return 'image/png';
}

const EMU_PER_96PX = 9525;

export async function parseSheetDrawings(
  zip: JSZip,
  sheetPath: string,
  themeColors: Record<string, string>
): Promise<SheetDrawingOverlay[]> {
  const overlays: SheetDrawingOverlay[] = [];
  const lastSlash = sheetPath.lastIndexOf('/');
  const dir = lastSlash >= 0 ? sheetPath.slice(0, lastSlash) : 'xl/worksheets';
  const name = lastSlash >= 0 ? sheetPath.slice(lastSlash + 1) : sheetPath;
  const relsFile = zip.file(`${dir}/_rels/${name}.rels`);
  if (!relsFile) return overlays;

  const parser = new DOMParser();
  const relsDoc = parser.parseFromString(await relsFile.async('string'), 'application/xml');
  const drawingPaths: string[] = [];
  for (const rel of getElementsByLocal(relsDoc, 'Relationship')) {
    const type = rel.getAttribute('Type') || '';
    const target = rel.getAttribute('Target') || '';
    if (type.includes('/drawing') || /drawings\/drawing\d+\.xml$/i.test(target)) {
      drawingPaths.push(resolveOoxmlTargetPath(dir, target));
    }
  }

  for (const drwPath of drawingPaths) {
    const drwFile = zip.file(drwPath);
    if (!drwFile) continue;

    const dDir = drwPath.slice(0, drwPath.lastIndexOf('/'));
    const dName = drwPath.slice(drwPath.lastIndexOf('/') + 1);
    const dRelsFile = zip.file(`${dDir}/_rels/${dName}.rels`);
    const imagesByRel = new Map<string, HTMLImageElement>();
    const chartsByRel = new Map<string, ParsedChartSpec>();

    if (dRelsFile) {
      const dRelsDoc = parser.parseFromString(await dRelsFile.async('string'), 'application/xml');
      for (const rel of getElementsByLocal(dRelsDoc, 'Relationship')) {
        const id = rel.getAttribute('Id') || '';
        const type = rel.getAttribute('Type') || '';
        const target = rel.getAttribute('Target') || '';
        if (!id || !target) continue;
        const resolved = resolveOoxmlTargetPath(dDir, target);
        const zf = zip.file(resolved);
        if (!zf) continue;
        if (type.includes('/chart') || /charts\/chart\d+\.xml$/i.test(resolved)) {
          const spec = parseOoxmlChartXml(await zf.async('string'), themeColors);
          if (spec) chartsByRel.set(id, spec);
        } else if (
          typeof document !== 'undefined' &&
          typeof Image !== 'undefined' &&
          /\.(png|jpe?g|gif|webp|bmp|svg)$/i.test(resolved)
        ) {
          try {
            const buf = await zf.async('uint8array');
            const blob = new Blob([new Uint8Array(buf)], { type: getMimeFromPath(resolved) });
            const url = URL.createObjectURL(blob);
            try {
              const img = await new Promise<HTMLImageElement>((res, rej) => {
                const el = new Image();
                el.onload = () => res(el);
                el.onerror = () => rej(new Error('Image load failed'));
                el.src = url;
              });
              imagesByRel.set(id, img);
            } finally {
              URL.revokeObjectURL(url);
            }
          } catch {
            // Skip invalid image binary
          }
        }
      }
    }

    const drwDoc = parser.parseFromString(await drwFile.async('string'), 'application/xml');
    const anchorDefs: Array<{ el: XmlElement; mode: 'twoCell' | 'oneCell' | 'absolute' }> = [
      ...getElementsByLocal(drwDoc, 'twoCellAnchor').map((el) => ({ el, mode: 'twoCell' as const })),
      ...getElementsByLocal(drwDoc, 'oneCellAnchor').map((el) => ({ el, mode: 'oneCell' as const })),
      ...getElementsByLocal(drwDoc, 'absoluteAnchor').map((el) => ({ el, mode: 'absolute' as const })),
    ];

    for (const { el: anch, mode } of anchorDefs) {
      const fromEl = getDirectChildren(anch, 'from')[0];
      const toEl = getDirectChildren(anch, 'to')[0];
      const extEl = getDirectChildren(anch, 'ext')[0];
      const posEl = getDirectChildren(anch, 'pos')[0];

      if (mode !== 'absolute' && !fromEl) continue;

      const fromCol = fromEl ? Number(getElementsByLocal(fromEl, 'col')[0]?.textContent || 0) : 0;
      const fromRow = fromEl ? Number(getElementsByLocal(fromEl, 'row')[0]?.textContent || 0) : 0;
      const fromColOffPx = fromEl
        ? Number(getElementsByLocal(fromEl, 'colOff')[0]?.textContent || 0) / EMU_PER_96PX
        : 0;
      const fromRowOffPx = fromEl
        ? Number(getElementsByLocal(fromEl, 'rowOff')[0]?.textContent || 0) / EMU_PER_96PX
        : 0;

      const toCol = toEl ? Number(getElementsByLocal(toEl, 'col')[0]?.textContent || fromCol + 3) : undefined;
      const toRow = toEl ? Number(getElementsByLocal(toEl, 'row')[0]?.textContent || fromRow + 4) : undefined;
      const toColOffPx = toEl
        ? Number(getElementsByLocal(toEl, 'colOff')[0]?.textContent || 0) / EMU_PER_96PX
        : undefined;
      const toRowOffPx = toEl
        ? Number(getElementsByLocal(toEl, 'rowOff')[0]?.textContent || 0) / EMU_PER_96PX
        : undefined;

      const absXPx = posEl ? Number(posEl.getAttribute('x') || 0) / EMU_PER_96PX : undefined;
      const absYPx = posEl ? Number(posEl.getAttribute('y') || 0) / EMU_PER_96PX : undefined;

      const rawCx = extEl?.getAttribute('cx');
      const rawCy = extEl?.getAttribute('cy');
      const exactZeroW = rawCx !== null && rawCx !== '' && Number(rawCx) === 0;
      const exactZeroH = rawCy !== null && rawCy !== '' && Number(rawCy) === 0;
      const widthPx = extEl ? Number(rawCx || 0) / EMU_PER_96PX : undefined;
      const heightPx = extEl ? Number(rawCy || 0) / EMU_PER_96PX : undefined;

      const baseGeo = {
        anchorMode: mode,
        fromCol,
        fromRow,
        fromColOffPx,
        fromRowOffPx,
        toCol,
        toRow,
        toColOffPx,
        toRowOffPx,
        absXPx,
        absYPx,
        widthPx,
        heightPx,
        exactZeroW,
        exactZeroH,
      };

      const picEl = getElementsByLocal(anch, 'pic')[0];
      if (picEl) {
        const blip = getElementsByLocal(picEl, 'blip')[0];
        const rId = blip?.getAttribute('r:embed') || blip?.getAttribute('embed') || '';
        const imageEl = imagesByRel.get(rId);
        if (imageEl) {
          overlays.push({
            ...baseGeo,
            kind: 'image',
            imageEl,
          });
        }
        continue;
      }

      const gfEl = getElementsByLocal(anch, 'graphicFrame')[0];
      if (gfEl) {
        const chartRef = getElementsByLocal(gfEl, 'chart')[0];
        const rId = chartRef?.getAttribute('r:id') || chartRef?.getAttribute('id') || '';
        const spec = chartsByRel.get(rId);
        if (spec) {
          overlays.push({
            ...baseGeo,
            kind: 'chart',
            toCol: toCol ?? (mode === 'twoCell' ? fromCol + 5 : undefined),
            toRow: toRow ?? (mode === 'twoCell' ? fromRow + 10 : undefined),
            chartSpec: spec,
          });
        }
        continue;
      }

      const spEl = getElementsByLocal(anch, 'sp')[0] || getElementsByLocal(anch, 'cxnSp')[0];
      if (spEl) {
        const spPr = getDirectChildren(spEl, 'spPr')[0];
        const style = extractShapeStyleFromSpPr(spPr, themeColors);
        if (!style.prst && (spEl.localName === 'cxnSp' || spEl.tagName.endsWith(':cxnSp'))) {
          style.prst = 'line';
        }
        const txBody = getDirectChildren(spEl, 'txBody')[0];
        const bodyPr = txBody ? getDirectChildren(txBody, 'bodyPr')[0] : undefined;
        const anchorAttr = bodyPr?.getAttribute('anchor');
        const shapeTextAnchorV: 't' | 'ctr' | 'b' =
          anchorAttr === 'ctr' || anchorAttr === 'b' ? anchorAttr : 't';

        const shapeText = txBody
          ? getElementsByLocal(txBody, 'p')
              .map((p) =>
                getElementsByLocal(p, 't')
                  .map((t) => t.textContent || '')
                  .join('')
              )
              .join('\n')
              .trim()
          : '';
        const firstPPr = txBody ? getElementsByLocal(txBody, 'pPr')[0] : undefined;
        const algn = firstPPr?.getAttribute('algn');
        const shapeTextAlign: 'left' | 'center' | 'right' =
          algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left';
        const firstRPr = txBody ? getElementsByLocal(txBody, 'rPr')[0] : undefined;
        const szAttr = firstRPr?.getAttribute('sz');
        const shapeTextFontPx = szAttr && Number(szAttr) > 0 ? Math.round((Number(szAttr) / 100) * (96 / 72)) : 12;
        const shapeTextBold =
          firstRPr?.getAttribute('b') === '1' || firstRPr?.getAttribute('b') === 'true';
        const textColor = extractColorFromElement(firstRPr, themeColors) || '#0F172A';

        overlays.push({
          ...baseGeo,
          kind: 'shape',
          toCol: toCol ?? (mode === 'twoCell' ? fromCol + 3 : undefined),
          toRow: toRow ?? (mode === 'twoCell' ? fromRow + 4 : undefined),
          shapeStyle: style,
          shapeText,
          shapeTextFontPx,
          shapeTextBold,
          shapeTextAlign,
          shapeTextAnchorV,
          textColor,
        });
      }
    }
  }

  return overlays;
}

function wrapCellLines(
  ctx: CanvasRenderingContext2D,
  text: string,
  maxWidth: number
): string[] {
  const lines: string[] = [];
  for (const para of text.split('\n')) {
    if (!para) {
      lines.push('');
      continue;
    }
    const words = para.split(/(\s+)/);
    let current = '';
    for (const part of words) {
      if (!part) continue;
      const test = current + part;
      if (ctx.measureText(test).width > maxWidth && current.trim()) {
        lines.push(current.trimEnd());
        current = part.trimStart();
      } else if (ctx.measureText(part).width > maxWidth) {
        if (current.trim()) {
          lines.push(current.trimEnd());
          current = '';
        }
        let chunk = '';
        for (const ch of part) {
          if (ctx.measureText(chunk + ch).width > maxWidth && chunk) {
            lines.push(chunk);
            chunk = ch;
          } else {
            chunk += ch;
          }
        }
        current = chunk;
      } else {
        current = test;
      }
    }
    if (current || lines.length === 0) lines.push(current.trimEnd());
  }
  return lines;
}

interface ExtendedSheetCell {
  row: number;
  col: number;
  rowSpan?: number;
  colSpan?: number;
  text: string;
  formula?: string;
  redacted: boolean;
  hasBorder: boolean;
  align?: 'left' | 'center' | 'right';
  bgColor?: string;
  bold?: boolean;
  italic?: boolean;
  fontSizePx?: number;
  textColor?: string;
  border?: XlsxCellBorder;
  isNumeric?: boolean;
}

const EXCEL_PAPER_SIZE_PT: Record<number, [number, number]> = {
  1: [612, 792], // Letter
  2: [612, 792], // Letter Small
  3: [792, 1224], // Tabloid (11x17)
  4: [1224, 792], // Ledger (17x11)
  5: [612, 1008], // Legal
  6: [396, 612], // Statement
  7: [522, 756], // Executive
  8: [841.89, 1190.55], // A3
  9: [595.28, 841.89], // A4
  10: [595.28, 841.89], // A4 Small
  11: [419.53, 595.28], // A5
  12: [708.66, 1000.63], // B4
  13: [498.9, 708.66], // B5
};

function parseDimToPt(raw: string | null): number | undefined {
  if (!raw) return undefined;
  const m = /^([\d.]+)\s*(pt|in|cm|mm)?$/i.exec(raw.trim());
  if (!m) return undefined;
  const val = Number(m[1]);
  if (!(val > 0)) return undefined;
  const unit = (m[2] || 'pt').toLowerCase();
  if (unit === 'in') return val * 72;
  if (unit === 'mm') return (val * 72) / 25.4;
  if (unit === 'cm') return (val * 72) / 2.54;
  return val;
}

function parseSheetPageSetup(sheetDoc: XmlDocument): { widthPt: number; heightPt: number } | undefined {
  const ps = getElementsByLocal(sheetDoc, 'pageSetup')[0];
  if (!ps) return undefined;

  const customW = parseDimToPt(ps.getAttribute('paperWidth'));
  const customH = parseDimToPt(ps.getAttribute('paperHeight'));
  const paperCode = Number(ps.getAttribute('paperSize') || 0);
  const orient = (ps.getAttribute('orientation') || '').toLowerCase();

  let wPt: number | undefined = customW;
  let hPt: number | undefined = customH;

  if ((!wPt || !hPt) && paperCode > 0 && EXCEL_PAPER_SIZE_PT[paperCode]) {
    [wPt, hPt] = EXCEL_PAPER_SIZE_PT[paperCode];
  }

  if ((!wPt || !hPt) && (orient === 'landscape' || orient === 'portrait')) {
    [wPt, hPt] = [612, 792];
  }

  if (!wPt || !hPt) return undefined;

  if (orient === 'landscape' && wPt < hPt) {
    [wPt, hPt] = [hPt, wPt];
  } else if (orient === 'portrait' && wPt > hPt) {
    [wPt, hPt] = [hPt, wPt];
  }

  return { widthPt: wPt, heightPt: hPt };
}

function renderSheetPagesToCanvases(
  sheetIdx: number,
  sheetLabel: string,
  table: NativeTableStructure,
  styledCells: ExtendedSheetCell[],
  colWidthsPx: number[],
  explicitColIndices: Set<number>,
  defaultColWidthPx: number,
  defaultRowHeightPt: number,
  rowHeightsPt: Map<number, number>,
  drawings: SheetDrawingOverlay[],
  showGridLines: boolean,
  startPageIndex: number,
  pageSetup?: { widthPt: number; heightPt: number }
): DocumentPage[] {
  const maxDrawingCol = drawings.reduce(
    (m, d) => Math.max(m, (d.toCol ?? d.fromCol + 3) + 1),
    0
  );
  const maxDrawingRow = drawings.reduce(
    (m, d) => Math.max(m, (d.toRow ?? d.fromRow + 5) + 1),
    0
  );
  const numCols = Math.max(4, table.cols, maxDrawingCol);
  const numRows = Math.max(6, table.rows, maxDrawingRow);
  const pad = 28;
  const titleH = 26;
  const colHeaderH = 26;
  const rowNumColW = numRows >= 1000 ? 48 : numRows >= 100 ? 42 : 36;

  const computedColW = Array.from({ length: numCols }, (_, c) =>
    colWidthsPx[c] !== undefined ? colWidthsPx[c] : defaultColWidthPx
  );
  for (const cell of styledCells) {
    if ((cell.colSpan || 1) > 1 || explicitColIndices.has(cell.col)) continue;
    const val = cell.text || (cell.formula ? `=${cell.formula}` : '');
    if (!val) continue;
    const longestLine = Math.max(...val.split('\n').map((l) => l.length), 0);
    const estW = Math.min(360, Math.max(defaultColWidthPx, longestLine * 7.4 + 20));
    if (estW > computedColW[cell.col]) {
      computedColW[cell.col] = Math.round(estW);
    }
  }

  const totalColW = computedColW.reduce((a, b) => a + b, 0);
  const naturalW = totalColW + pad * 2 + rowNumColW;
  const setupMinW = pageSetup ? Math.round(pageSetup.widthPt * (96 / 72)) : 780;
  const width = Math.max(pageSetup ? setupMinW : 780, naturalW);
  const targetSetupH = pageSetup
    ? Math.round(width * (pageSetup.heightPt / Math.max(1, pageSetup.widthPt)))
    : 600;

  if (typeof document === 'undefined') {
    const outW = pageSetup ? Math.max(setupMinW, naturalW) : width;
    const outH = pageSetup ? targetSetupH : 600;
    return [
      {
        index: startPageIndex,
        label: sheetLabel,
        width: outW,
        height: outH,
        physicalWidthPt: pageSetup ? pageSetup.widthPt : outW * 0.75,
        physicalHeightPt: pageSetup ? pageSetup.heightPt : outH * 0.75,
        nativeSheetIndex: sheetIdx,
        isScanned: false,
        currentDataUrl: '',
        originalDataUrl: '',
        undoStack: [],
        redoStack: [],
        textCandidates: [],
        redactedRegions: [],
        nativeTables: [table],
        removedStringsForVerification: [],
      },
    ];
  }

  const measureCanvas = document.createElement('canvas');
  const measureCtx = measureCanvas.getContext('2d')!;
  const colX: number[] = [pad + rowNumColW];
  for (let c = 0; c < numCols; c++) {
    colX.push(colX[c] + computedColW[c]);
  }

  const rowCellsMap = new Map<number, ExtendedSheetCell[]>();
  for (const c of styledCells) {
    const arr = rowCellsMap.get(c.row) || [];
    arr.push(c);
    rowCellsMap.set(c.row, arr);
  }

  const defaultCellFontPx = 14;
  const padX = 5;
  const padY = 4;
  const wrappedByKey = new Map<string, string[]>();
  const rowHeights: number[] = Array.from({ length: numRows }, (_, r) => {
    const xmlRowPt = rowHeightsPt.get(r) ?? defaultRowHeightPt;
    const baseRowH = Math.max(16, Math.round(xmlRowPt * (96 / 72)));
    let maxNeedH = baseRowH;
    const rCells = rowCellsMap.get(r) || [];
    for (const cell of rCells) {
      const displayVal = cell.text || (cell.formula ? `=${cell.formula}` : '');
      if (!displayVal.trim()) continue;
      const fPx = cell.fontSizePx || defaultCellFontPx;
      const cLineH = Math.round(fPx * 1.24);
      measureCtx.font = `${cell.italic ? 'italic ' : ''}${cell.bold ? '600 ' : '400 '}${fPx}px "Public Sans", sans-serif`;
      const endCol = Math.min(numCols, cell.col + (cell.colSpan || 1));
      const cw = Math.max(16, colX[endCol] - colX[cell.col]);
      const lines = wrapCellLines(measureCtx, displayVal, Math.max(8, cw - padX * 2));
      wrappedByKey.set(`${cell.row}:${cell.col}`, lines);
      if ((cell.rowSpan || 1) === 1) {
        const needH = lines.length * cLineH + padY * 2;
        if (needH > maxNeedH) maxNeedH = needH;
      }
    }
    return maxNeedH;
  });

  const maxBodyFromSetup = pageSetup
    ? Math.max(500, targetSetupH - pad * 2 - titleH - colHeaderH - 20)
    : 2100;
  const MAX_CHUNK_BODY_H = maxBodyFromSetup;
  const rowChunks: Array<{ startRow: number; endRow: number; bodyH: number }> = [];
  let curStart = 0;
  let curH = 0;
  for (let r = 0; r < numRows; r++) {
    if (curH + rowHeights[r] > MAX_CHUNK_BODY_H && r > curStart) {
      rowChunks.push({ startRow: curStart, endRow: r, bodyH: curH });
      curStart = r;
      curH = rowHeights[r];
    } else {
      curH += rowHeights[r];
    }
  }
  rowChunks.push({ startRow: curStart, endRow: numRows, bodyH: curH });

  const builtPages: DocumentPage[] = [];
  const totalChunks = rowChunks.length;

  rowChunks.forEach((chunk, chunkIdx) => {
    const pageIdx = startPageIndex + chunkIdx;
    const minH = pageSetup ? targetSetupH : 520;
    const height = Math.max(minH, chunk.bodyH + pad * 2 + titleH + colHeaderH + 16);
    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d')!;
    const textCandidates: TextCandidate[] = [];

    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, width, height);

    ctx.fillStyle = '#0F172A';
    ctx.font = '600 13px "Plus Jakarta Sans", sans-serif';
    const chunkSuffix = totalChunks > 1 ? ` (Part ${chunkIdx + 1}/${totalChunks})` : '';
    ctx.fillText(`Worksheet: ${sheetLabel}${chunkSuffix}`, pad, pad + 6);

    const gridTop = pad + titleH;
    const gridLeft = pad + rowNumColW;

    ctx.fillStyle = '#F1F5F9';
    ctx.fillRect(gridLeft, gridTop, colX[numCols] - gridLeft, colHeaderH);
    ctx.fillRect(pad, gridTop, rowNumColW, colHeaderH);
    ctx.strokeStyle = '#CBD5E1';
    ctx.lineWidth = 1;
    ctx.strokeRect(pad, gridTop, rowNumColW, colHeaderH);

    for (let c = 0; c < numCols; c++) {
      const cw = colX[c + 1] - colX[c];
      ctx.strokeStyle = '#CBD5E1';
      ctx.strokeRect(colX[c], gridTop, cw, colHeaderH);
      ctx.fillStyle = '#475569';
      ctx.font = '600 11px "JetBrains Mono", monospace';
      const label = colIndexToLetters(c);
      const lw = ctx.measureText(label).width;
      ctx.fillText(label, colX[c] + Math.max(2, (cw - lw) / 2), gridTop + 17);
    }

    const dataTop = gridTop + colHeaderH;
    const rowTopY = new Map<number, number>();
    let ry = dataTop;
    for (let r = chunk.startRow; r < chunk.endRow; r++) {
      const rh = rowHeights[r];
      rowTopY.set(r, ry);

      ctx.fillStyle = '#F1F5F9';
      ctx.fillRect(pad, ry, rowNumColW, rh);
      ctx.strokeStyle = '#CBD5E1';
      ctx.strokeRect(pad, ry, rowNumColW, rh);
      ctx.fillStyle = '#475569';
      ctx.font = '500 11px "JetBrains Mono", monospace';
      ctx.fillText(String(r + 1), pad + 6, ry + 18);

      if (showGridLines) {
        for (let c = 0; c < numCols; c++) {
          ctx.strokeStyle = '#E2E8F0';
          ctx.strokeRect(colX[c], ry, colX[c + 1] - colX[c], rh);
        }
      }
      ry += rh;
    }

    if (chunkIdx === 0) {
      table.bbox = {
        x: gridLeft,
        y: dataTop,
        width: colX[numCols] - gridLeft,
        height: chunk.bodyH,
      };
    }

    for (const cell of styledCells) {
      if (cell.row < chunk.startRow || cell.row >= chunk.endRow || cell.col >= numCols) continue;
      const x = colX[cell.col];
      const y = rowTopY.get(cell.row);
      if (y === undefined) continue;
      const endCol = Math.min(numCols, cell.col + (cell.colSpan || 1));
      const w = colX[endCol] - x;
      let h = rowHeights[cell.row];
      if (cell.rowSpan && cell.rowSpan > 1) {
        let sumH = 0;
        const maxSpanRow = Math.min(chunk.endRow, cell.row + cell.rowSpan);
        for (let rr = cell.row; rr < maxSpanRow; rr++) sumH += rowHeights[rr];
        h = sumH;
      }

      if (cell.bgColor) {
        ctx.fillStyle = cell.bgColor;
        ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
      } else if ((cell.rowSpan && cell.rowSpan > 1) || (cell.colSpan && cell.colSpan > 1)) {
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
      }

      // Render explicit XML borders if present, or crisp cell box outline
      if (cell.border && (cell.border.top || cell.border.bottom || cell.border.left || cell.border.right)) {
        ctx.lineWidth = 1.4;
        if (cell.border.top) {
          ctx.strokeStyle = cell.border.top;
          ctx.beginPath();
          ctx.moveTo(x, y);
          ctx.lineTo(x + w, y);
          ctx.stroke();
        }
        if (cell.border.bottom) {
          ctx.strokeStyle = cell.border.bottom;
          ctx.beginPath();
          ctx.moveTo(x, y + h);
          ctx.lineTo(x + w, y + h);
          ctx.stroke();
        }
        if (cell.border.left) {
          ctx.strokeStyle = cell.border.left;
          ctx.beginPath();
          ctx.moveTo(x, y);
          ctx.lineTo(x, y + h);
          ctx.stroke();
        }
        if (cell.border.right) {
          ctx.strokeStyle = cell.border.right;
          ctx.beginPath();
          ctx.moveTo(x + w, y);
          ctx.lineTo(x + w, y + h);
          ctx.stroke();
        }
      } else if (showGridLines) {
        ctx.strokeStyle = '#94A3B8';
        ctx.lineWidth = 1;
        ctx.strokeRect(x, y, w, h);
      }

      const displayVal = cell.text || (cell.formula ? `=${cell.formula}` : '');
      if (displayVal.trim()) {
        const lines = wrappedByKey.get(`${cell.row}:${cell.col}`) || [displayVal];
        const fPx = cell.fontSizePx || defaultCellFontPx;
        const cLineH = Math.round(fPx * 1.24);
        ctx.fillStyle = cell.textColor || '#0F172A';
        ctx.font = `${cell.italic ? 'italic ' : ''}${cell.bold ? '600 ' : '400 '}${fPx}px ${
          cell.formula && !cell.text ? '"JetBrains Mono", monospace' : '"Public Sans", sans-serif'
        }`;

        const effectiveAlign = cell.align || (cell.isNumeric ? 'right' : 'left');
        lines.forEach((ln, li) => {
          const textW = ctx.measureText(ln).width;
          let drawX = x + padX;
          if (effectiveAlign === 'center') {
            drawX = x + Math.max(padX, (w - textW) / 2);
          } else if (effectiveAlign === 'right') {
            drawX = Math.max(x + padX, x + w - padX - textW);
          }
          const baselineY = y + padY + fPx * 0.92 + li * cLineH;
          if (baselineY <= y + h - 1) {
            ctx.fillText(ln, drawX, baselineY);
          }
        });

        textCandidates.push({
          id: `xlsx-s${sheetIdx}-r${cell.row}-c${cell.col}`,
          pageIndex: pageIdx,
          text: displayVal,
          confidence: 1.0,
          source: 'native_office',
          nativeElementId: `${sheetIdx}:${cell.row}:${cell.col}`,
          bbox: {
            x: x + 2,
            y: y + 2,
            width: Math.max(8, w - 4),
            height: Math.max(12, h - 4),
          },
          selected: true,
        });
      }
    }

    // Overlay Worksheet Drawings (images, shapes, textboxes, connectors, embedded charts)
    // using exact sub-cell colOff/rowOff offsets and absoluteAnchor coordinates
    for (let dIdx = 0; dIdx < drawings.length; dIdx++) {
      const drw = drawings[dIdx];
      let dx: number;
      let dy: number;
      let dw: number;
      let dh: number;

      let flipHOverride: boolean | undefined;
      let flipVOverride: boolean | undefined;

      if (drw.anchorMode === 'absolute') {
        if (chunkIdx > 0) continue;
        dx = gridLeft + (drw.absXPx || 0);
        dy = dataTop + (drw.absYPx || 0);
        dw = drw.exactZeroW ? 0 : drw.widthPx ?? 160;
        dh = drw.exactZeroH ? 0 : drw.heightPx ?? 100;
      } else {
        if (drw.fromRow < chunk.startRow || drw.fromRow >= chunk.endRow) continue;
        const fromC = Math.min(numCols - 1, Math.max(0, drw.fromCol));
        dx = (colX[fromC] ?? gridLeft) + drw.fromColOffPx;
        dy = (rowTopY.get(drw.fromRow) ?? dataTop) + drw.fromRowOffPx;

        if (drw.anchorMode === 'twoCell' && drw.toCol !== undefined && drw.toRow !== undefined) {
          const toC = Math.min(numCols, Math.max(0, drw.toCol));
          const endX = (colX[toC] ?? colX[numCols]) + (drw.toColOffPx ?? 0);
          const clampedToRow = Math.min(chunk.endRow - 1, Math.max(drw.fromRow, drw.toRow));
          const toRowBase = rowTopY.get(clampedToRow) ?? dataTop;
          const endY =
            drw.toRow >= chunk.endRow
              ? dataTop + chunk.bodyH
              : toRowBase + (drw.toRowOffPx ?? 0);
          if (endX < dx) flipHOverride = !drw.shapeStyle?.flipH;
          if (endY < dy) flipVOverride = !drw.shapeStyle?.flipV;
          dw = Math.abs(endX - dx);
          dh = Math.abs(endY - dy);
          dx = Math.min(dx, endX);
          dy = Math.min(dy, endY);
        } else {
          dw = drw.exactZeroW ? 0 : drw.widthPx ?? 180;
          dh = drw.exactZeroH ? 0 : drw.heightPx ?? 120;
        }
      }

      if (drw.kind === 'image' && drw.imageEl) {
        ctx.save();
        if (drw.shapeStyle?.rotDeg) {
          ctx.translate(dx + dw / 2, dy + dh / 2);
          ctx.rotate((drw.shapeStyle.rotDeg * Math.PI) / 180);
          ctx.translate(-(dx + dw / 2), -(dy + dh / 2));
        }
        ctx.drawImage(drw.imageEl, dx, dy, Math.max(2, dw), Math.max(2, dh));
        ctx.restore();
      } else if (drw.kind === 'chart' && drw.chartSpec) {
        drawChartOnCanvas(ctx, drw.chartSpec, dx, dy, Math.max(40, dw), Math.max(40, dh));
      } else if (drw.kind === 'shape' && drw.shapeStyle) {
        const effectiveStyle: ShapeRenderStyle = {
          ...drw.shapeStyle,
          ...(flipHOverride !== undefined ? { flipH: flipHOverride } : {}),
          ...(flipVOverride !== undefined ? { flipV: flipVOverride } : {}),
        };
        drawVectorShapeOnCanvas(ctx, dx, dy, dw, dh, effectiveStyle);
        if (drw.shapeText) {
          ctx.save();
          if (drw.shapeStyle.rotDeg) {
            ctx.translate(dx + dw / 2, dy + dh / 2);
            ctx.rotate((drw.shapeStyle.rotDeg * Math.PI) / 180);
            ctx.translate(-(dx + dw / 2), -(dy + dh / 2));
          }
          const fPx = drw.shapeTextFontPx || 12;
          const sLineH = Math.round(fPx * 1.25);
          ctx.fillStyle = drw.textColor || '#0F172A';
          ctx.font = `${drw.shapeTextBold ? '600' : '500'} ${fPx}px "Public Sans", sans-serif`;
          const innerW = Math.max(16, dw - 14);
          const lines = wrapCellLines(ctx, drw.shapeText, innerW);
          const totalH = lines.length * sLineH;
          let textStartY = dy + 6;
          if (drw.shapeTextAnchorV === 'ctr') {
            textStartY = dy + (dh - totalH) / 2;
          } else if (drw.shapeTextAnchorV === 'b') {
            textStartY = dy + Math.max(6, dh - 6 - totalH);
          }
          lines.forEach((ln, li) => {
            const lw = ctx.measureText(ln).width;
            let tx = dx + 7;
            if (drw.shapeTextAlign === 'center') tx = dx + 7 + (innerW - lw) / 2;
            else if (drw.shapeTextAlign === 'right') tx = dx + dw - 7 - lw;
            ctx.fillText(ln, tx, textStartY + fPx * 0.92 + li * sLineH);
          });
          ctx.restore();
          textCandidates.push({
            id: `xlsx-s${sheetIdx}-drw-${dIdx}`,
            pageIndex: pageIdx,
            text: drw.shapeText,
            confidence: 1.0,
            source: 'native_office',
            bbox: {
              x: Math.max(0, Math.round(dx)),
              y: Math.max(0, Math.round(dy)),
              width: Math.max(8, Math.round(dw)),
              height: Math.max(14, Math.round(dh)),
            },
            selected: true,
          });
        }
      }
    }

    const pageLabel =
      totalChunks > 1 ? `${sheetLabel} (Part ${chunkIdx + 1}/${totalChunks})` : sheetLabel;
    const dataUrl = canvas.toDataURL('image/png');
    builtPages.push({
      index: pageIdx,
      label: pageLabel,
      width,
      height,
      physicalWidthPt: pageSetup ? pageSetup.widthPt : width * 0.75,
      physicalHeightPt: pageSetup
        ? pageSetup.widthPt * (height / Math.max(1, width))
        : height * 0.75,
      nativeSheetIndex: sheetIdx,
      isScanned: false,
      currentDataUrl: dataUrl,
      originalDataUrl: dataUrl,
      undoStack: [],
      redoStack: [],
      textCandidates,
      redactedRegions: [],
      nativeTables: [table],
      removedStringsForVerification: [],
    });
  });

  return builtPages;
}

export async function importXlsxDocument(
  fileName: string,
  bytes: Uint8Array
): Promise<DocumentSession> {
  const zip = await JSZip.loadAsync(bytes);
  const themeColors = await parseThemeColorScheme(zip, 'xl/theme/theme1.xml');
  const sheetsMeta = await resolveSheetsMeta(zip);
  const sharedStrings = parseSharedStrings(
    zip.file('xl/sharedStrings.xml') ? await zip.file('xl/sharedStrings.xml')!.async('string') : null
  );
  const cellStyles = parseStylesXml(
    zip.file('xl/styles.xml') ? await zip.file('xl/styles.xml')!.async('string') : null,
    themeColors
  );

  const hiddenFindings: HiddenArtifactFinding[] = [];
  const pages: DocumentPage[] = [];
  const parser = new DOMParser();

  for (let sIdx = 0; sIdx < sheetsMeta.length; sIdx++) {
    const meta = sheetsMeta[sIdx];
    const sheetFile = zip.file(meta.sheetPath);
    if (!sheetFile) continue;
    const sheetDoc = parser.parseFromString(await sheetFile.async('string'), 'application/xml');
    const sheetViewEl = getElementsByLocal(sheetDoc, 'sheetView')[0];
    const showGridLines = sheetViewEl?.getAttribute('showGridLines') !== '0';
    const pageSetup = parseSheetPageSetup(sheetDoc);

    if (meta.state !== 'visible') {
      hiddenFindings.push({
        id: `xlsx-hidden-sheet-${sIdx}`,
        type: 'hidden_sheet',
        location: `${meta.name} (${meta.state})`,
        description: `Worksheet "${meta.name}" is marked "${meta.state}". Hidden sheets may contain sensitive salary, ID, or reference tables.`,
        severity: 'high',
        purged: false,
      });
    }

    const sheetFormatPr = getElementsByLocal(sheetDoc, 'sheetFormatPr')[0];
    const rawDefColW = Number(sheetFormatPr?.getAttribute('defaultColWidth') || 0);
    const rawDefRowH = Number(sheetFormatPr?.getAttribute('defaultRowHeight') || 0);
    const defaultColWidthPx = rawDefColW > 0 ? Math.max(16, Math.min(900, Math.round(rawDefColW * 7 + 5))) : 72;
    const defaultRowHeightPt = rawDefRowH > 0 ? rawDefRowH : 15;

    const colWidthsPx: number[] = [];
    const explicitColIndices = new Set<number>();
    let hiddenColsCount = 0;
    for (const colEl of getElementsByLocal(sheetDoc, 'col')) {
      const min = Number(colEl.getAttribute('min') || 1);
      const max = Number(colEl.getAttribute('max') || min);
      const wAttr = colEl.getAttribute('width');
      const w = wAttr !== null && wAttr !== '' ? Number(wAttr) : rawDefColW > 0 ? rawDefColW : 11;
      const isHidden = colEl.getAttribute('hidden') === '1' || colEl.getAttribute('hidden') === 'true';
      if (isHidden) hiddenColsCount += max - min + 1;
      for (let c = min - 1; c < max && c < 256; c++) {
        if (wAttr !== null && wAttr !== '') explicitColIndices.add(c);
        colWidthsPx[c] = isHidden
          ? 12
          : Math.max(16, Math.min(900, Math.round(w * 7 + 5)));
      }
    }

    const mergeMap = new Map<string, { rowSpan: number; colSpan: number }>();
    for (const mc of getElementsByLocal(sheetDoc, 'mergeCell')) {
      const ref = mc.getAttribute('ref') || '';
      const [startRef, endRef] = ref.split(':');
      if (startRef && endRef) {
        const s = parseCellRef(startRef);
        const e = parseCellRef(endRef);
        mergeMap.set(`${s.row}:${s.col}`, {
          rowSpan: e.row - s.row + 1,
          colSpan: e.col - s.col + 1,
        });
      }
    }

    let hiddenRowsCount = 0;
    let maxRow = 0;
    let maxCol = 0;
    const rowHeightsPt = new Map<number, number>();
    const cells: NativeTableStructure['cells'] = [];
    const styledCells: ExtendedSheetCell[] = [];

    for (const rowEl of getElementsByLocal(sheetDoc, 'row')) {
      const rNum = Number(rowEl.getAttribute('r') || 0);
      const ht = Number(rowEl.getAttribute('ht') || 0);
      if (rNum > 0 && ht > 0) {
        rowHeightsPt.set(rNum - 1, ht);
      }
      if (rowEl.getAttribute('hidden') === '1' || rowEl.getAttribute('hidden') === 'true') {
        hiddenRowsCount++;
      }

      for (const cEl of getElementsByLocal(rowEl, 'c')) {
        const rAttr = cEl.getAttribute('r') || 'A1';
        const pos = parseCellRef(rAttr);
        if (pos.row + 1 > maxRow) maxRow = pos.row + 1;
        if (pos.col + 1 > maxCol) maxCol = pos.col + 1;

        const tAttr = cEl.getAttribute('t') || 'n';
        const sAttr = cEl.getAttribute('s');
        const styleSpec = sAttr !== null ? cellStyles[Number(sAttr)] : undefined;

        const vEl = getElementsByLocal(cEl, 'v')[0];
        const fEl = getElementsByLocal(cEl, 'f')[0];
        const isEl = getElementsByLocal(cEl, 'is')[0];

        let text = '';
        let isNumeric = false;
        if (tAttr === 's' && vEl?.textContent) {
          const idx = Number(vEl.textContent);
          text = sharedStrings[idx] ?? '';
        } else if (tAttr === 'inlineStr' && isEl) {
          text = getElementsByLocal(isEl, 't')
            .map((t) => t.textContent || '')
            .join('');
        } else if (tAttr === 'b' && vEl?.textContent) {
          text = vEl.textContent === '1' || vEl.textContent.toLowerCase() === 'true' ? 'TRUE' : 'FALSE';
        } else if ((tAttr === 'str' || tAttr === 'e') && vEl?.textContent) {
          text = vEl.textContent;
        } else if (vEl?.textContent) {
          text = vEl.textContent;
          isNumeric = !Number.isNaN(Number(text));
        }

        const merge = mergeMap.get(`${pos.row}:${pos.col}`);
        const cellRecord = {
          row: pos.row,
          col: pos.col,
          rowSpan: merge?.rowSpan,
          colSpan: merge?.colSpan,
          text,
          formula: fEl?.textContent || undefined,
          redacted: false,
          hasBorder: true,
          align: styleSpec?.align,
          bgColor: styleSpec?.bgColor,
        };
        cells.push(cellRecord);
        styledCells.push({
          ...cellRecord,
          bold: styleSpec?.bold,
          italic: styleSpec?.italic,
          fontSizePx: styleSpec?.fontSizePx,
          textColor: styleSpec?.textColor,
          border: styleSpec?.border,
          isNumeric,
        });
      }
    }

    if (hiddenRowsCount > 0 || hiddenColsCount > 0) {
      hiddenFindings.push({
        id: `xlsx-hidden-rc-${sIdx}`,
        type: 'hidden_rows_cols',
        location: `${meta.name}`,
        description: `Detected ${hiddenRowsCount} hidden row(s) and ${hiddenColsCount} hidden column(s).`,
        severity: 'high',
        purged: false,
      });
    }

    const table: NativeTableStructure = {
      id: `xlsx-sheet-${sIdx}`,
      rows: Math.max(1, maxRow),
      cols: Math.max(1, maxCol),
      cells,
    };

    const drawings = await parseSheetDrawings(zip, meta.sheetPath, themeColors);
    const sheetLabel = `${meta.name}${meta.state !== 'visible' ? ` (${meta.state})` : ''}`;
    const sheetPages = renderSheetPagesToCanvases(
      sIdx,
      sheetLabel,
      table,
      styledCells,
      colWidthsPx,
      explicitColIndices,
      defaultColWidthPx,
      defaultRowHeightPt,
      rowHeightsPt,
      drawings,
      showGridLines,
      pages.length,
      pageSetup
    );
    pages.push(...sheetPages);
  }

  const commentFiles = Object.keys(zip.files).filter((f) => /xl\/(comments|threadedComments)/.test(f));
  if (commentFiles.length > 0) {
    hiddenFindings.push({
      id: 'xlsx-comments',
      type: 'comments',
      location: commentFiles.join(', '),
      description: 'Spreadsheet cell comments detected. Purge removes all comment files.',
      severity: 'high',
      purged: false,
    });
  }
  if (zip.file('docProps/core.xml') || zip.file('docProps/app.xml')) {
    hiddenFindings.push({
      id: 'xlsx-docprops',
      type: 'metadata',
      location: 'docProps/core.xml, docProps/app.xml',
      description: 'Author, last modified user, and workbook properties present.',
      severity: 'medium',
      purged: false,
    });
  }

  return {
    id: crypto.randomUUID(),
    fileName,
    format: 'xlsx',
    category: 'xlsx',
    importedAt: Date.now(),
    updatedAt: Date.now(),
    pages,
    hiddenFindings,
    limitations: [
      'Native Excel (.xlsx) processor: Renders all worksheets, theme/RGB colors, explicit cell borders, merged cells, formulas, embedded images, floating shapes/textboxes, and Excel charts across all pages.',
    ],
    originalBufferBase64: arrayBufferToBase64(bytes),
    purgeHiddenContentOnExport: true,
    pageCount: pages.length,
  };
}

export interface XlsxRedactionPlan {
  redactedCells: Set<string>;
  eraseAllText: boolean;
  purgeHiddenContent: boolean;
}

export async function exportSanitizedXlsx(
  originalBytes: Uint8Array,
  plan: XlsxRedactionPlan
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(originalBytes);
  const parser = new DOMParser();
  const serializer = new XMLSerializer();
  const sheetsMeta = await resolveSheetsMeta(zip);

  const retainedSharedIndices = new Set<number>();

  for (let sIdx = 0; sIdx < sheetsMeta.length; sIdx++) {
    const meta = sheetsMeta[sIdx];
    const sheetFile = zip.file(meta.sheetPath);
    if (!sheetFile) continue;

    const doc = parser.parseFromString(await sheetFile.async('string'), 'application/xml');
    const isHiddenSheet = meta.state !== 'visible';

    for (const rowEl of getElementsByLocal(doc, 'row')) {
      const isHiddenRow =
        rowEl.getAttribute('hidden') === '1' || rowEl.getAttribute('hidden') === 'true';
      for (const cEl of getElementsByLocal(rowEl, 'c')) {
        const pos = parseCellRef(cEl.getAttribute('r') || 'A1');
        const key = `${sIdx}:${pos.row}:${pos.col}`;
        const shouldRedact =
          plan.eraseAllText ||
          plan.redactedCells.has(key) ||
          (plan.purgeHiddenContent && (isHiddenSheet || isHiddenRow));

        const tAttr = cEl.getAttribute('t') || 'n';
        const vEl = getElementsByLocal(cEl, 'v')[0];
        const fEl = getElementsByLocal(cEl, 'f')[0];
        const isEl = getElementsByLocal(cEl, 'is')[0];

        if (shouldRedact) {
          if (vEl) cEl.removeChild(vEl);
          if (fEl) cEl.removeChild(fEl);
          if (isEl) cEl.removeChild(isEl);
          if (tAttr === 's' || tAttr === 'str' || tAttr === 'inlineStr') {
            cEl.removeAttribute('t');
          }
        } else if (tAttr === 's' && vEl?.textContent) {
          retainedSharedIndices.add(Number(vEl.textContent));
        }
      }
    }

    zip.file(meta.sheetPath, serializer.serializeToString(doc));
  }

  const ssFile = zip.file('xl/sharedStrings.xml');
  if (ssFile) {
    const ssDoc = parser.parseFromString(await ssFile.async('string'), 'application/xml');
    const sis = getElementsByLocal(ssDoc, 'si');
    sis.forEach((si, idx) => {
      if (!retainedSharedIndices.has(idx)) {
        for (const t of getElementsByLocal(si, 't')) {
          t.textContent = '';
        }
      }
    });
    zip.file('xl/sharedStrings.xml', serializer.serializeToString(ssDoc));
  }

  if (plan.purgeHiddenContent) {
    for (const path of Object.keys(zip.files)) {
      if (/^xl\/(comments|threadedComments)/.test(path)) {
        zip.remove(path);
      }
    }
    for (const propPath of ['docProps/core.xml', 'docProps/app.xml']) {
      const f = zip.file(propPath);
      if (f) {
        const d = parser.parseFromString(await f.async('string'), 'application/xml');
        for (const tag of [
          'creator',
          'lastModifiedBy',
          'title',
          'subject',
          'keywords',
          'Company',
          'Manager',
        ]) {
          for (const el of getElementsByLocal(d, tag)) {
            el.textContent = '';
          }
        }
        zip.file(propPath, serializer.serializeToString(d));
      }
    }
  }

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
