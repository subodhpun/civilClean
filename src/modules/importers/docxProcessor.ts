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
  NativeParagraphElement,
  NativeTableStructure,
  TextCandidate,
} from '../../types/document';
import { arrayBufferToBase64 } from './fileClassifier';
import {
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

const EMU_PER_TWIP = 635;
const EMU_PER_PX = 9525;

function getElementsByLocalName(
  root: XmlDocument | XmlElement | XmlNode,
  localName: string
): XmlElement[] {
  const result: XmlElement[] = [];
  const walk = (node: XmlNode) => {
    if (node.nodeType === 1) {
      const el = node as XmlElement;
      if (
        el.localName === localName ||
        el.tagName === localName ||
        el.tagName.endsWith(`:${localName}`)
      ) {
        result.push(el);
      }
    }
    const children = node.childNodes;
    if (children) {
      for (let i = 0; i < children.length; i++) {
        walk(children[i]);
      }
    }
  };
  walk(root);
  return result;
}

function getDirectChildrenByLocalName(parent: XmlElement, localName: string): XmlElement[] {
  const result: XmlElement[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child.nodeType === 1) {
      const el = child as XmlElement;
      if (
        el.localName === localName ||
        el.tagName === localName ||
        el.tagName.endsWith(`:${localName}`)
      ) {
        result.push(el);
      }
    }
  }
  return result;
}

function getAttr(el: XmlElement | null | undefined, name: string): string | null {
  if (!el) return null;
  return (
    el.getAttribute(`w:${name}`) ||
    el.getAttribute(`r:${name}`) ||
    el.getAttribute(name) ||
    null
  );
}

function normalizeHexColor(val: string | null | undefined, fallback?: string): string | undefined {
  if (!val) return fallback;
  const clean = val.replace(/^#/, '').trim();
  if (!clean || clean.toLowerCase() === 'auto' || clean.toLowerCase() === 'none') return fallback;
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean}`;
  const named: Record<string, string> = {
    black: '#000000',
    white: '#FFFFFF',
    red: '#DC2626',
    blue: '#2563EB',
    navy: '#091E3A',
    gray: '#64748B',
    silver: '#CBD5E1',
    yellow: '#EAB308',
    green: '#16A34A',
  };
  return named[clean.toLowerCase()] || fallback;
}

function getMimeFromPath(path: string): string {
  const lower = path.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.bmp')) return 'image/bmp';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  return 'image/png';
}

interface DocxRunSpec {
  text: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  fontSizePt: number;
  color: string;
  highlightBg?: string;
  pageBreakBeforeRun?: boolean;
}

interface DocxDrawingItem {
  kind: 'image' | 'shape' | 'chart';
  rId?: string;
  chartSpec?: ParsedChartSpec;
  shapeStyle?: ShapeRenderStyle;
  textboxParagraphs?: DocxParagraphDetail[];
  textboxInsetsPt?: { l: number; r: number; t: number; b: number };
  textboxAnchorV?: 't' | 'ctr' | 'b';
  widthPt: number;
  heightPt: number;
  exactZeroWidth?: boolean;
  exactZeroHeight?: boolean;
  anchored?: boolean;
  behindDoc?: boolean;
  posHRelFrom?: string;
  posVRelFrom?: string;
  anchorXPt?: number;
  anchorYPt?: number;
  relOffsetXPt?: number;
  relOffsetYPt?: number;
  alignH?: 'left' | 'center' | 'right';
}

interface DocxParagraphBorders {
  top?: { color: string; widthPx: number };
  bottom?: { color: string; widthPx: number };
  left?: { color: string; widthPx: number };
  right?: { color: string; widthPx: number };
}

interface DocxSectionGeometry {
  pageWidthPt: number;
  pageHeightPt: number;
  marginLeftPt: number;
  marginRightPt: number;
  marginTopPt: number;
  marginBottomPt: number;
  pageBorders?: DocxParagraphBorders;
  breakType?: string;
}

interface DocxParagraphDetail {
  native: NativeParagraphElement;
  runs: DocxRunSpec[];
  drawings: DocxDrawingItem[];
  pageBreakBefore: boolean;
  indentLeftPt: number;
  firstLineIndentPt: number;
  spaceBeforePt: number;
  spaceAfterPt: number;
  lineSpacingMult?: number;
  lineSpacingExactPt?: number;
  bgColor?: string;
  borders?: DocxParagraphBorders;
  isListItem: boolean;
  sectionBreakAfter?: DocxSectionGeometry;
}

interface DocxTableDetail {
  native: NativeTableStructure;
  colWidthsPt: number[];
  tblWidthPt?: number;
  align?: 'left' | 'center' | 'right';
  cellParagraphs: Map<string, DocxParagraphDetail[]>;
  cellBorders: Map<string, DocxParagraphBorders>;
}

type DocxFlowBlock =
  | { kind: 'paragraph'; detail: DocxParagraphDetail }
  | { kind: 'table'; detail: DocxTableDetail };

function extractParagraphText(pEl: XmlElement): string {
  let out = '';
  const walk = (n: XmlNode) => {
    if (n.nodeType !== 1) return;
    const el = n as XmlElement;
    const local = el.localName || el.tagName.split(':').pop();
    if (
      local === 'del' ||
      local === 'delText' ||
      local === 'instrText' ||
      local === 'txbxContent' ||
      local === 'Fallback'
    ) {
      return;
    }
    if (local === 't') {
      out += el.textContent || '';
      return;
    }
    if (local === 'tab') {
      out += '    ';
      return;
    }
    if (local === 'br') {
      const brType = getAttr(el, 'type');
      if (brType !== 'page') out += '\n';
      return;
    }
    for (let i = 0; i < el.childNodes.length; i++) {
      walk(el.childNodes[i]);
    }
  };
  walk(pEl);
  return out;
}

function parseStyleDefaults(
  stylesXml: string | null
): Map<string, { fontSizePt?: number; bold?: boolean; color?: string }> {
  const map = new Map<string, { fontSizePt?: number; bold?: boolean; color?: string }>();
  if (!stylesXml) return map;
  try {
    const doc = new DOMParser().parseFromString(stylesXml, 'application/xml');
    for (const styleEl of getElementsByLocalName(doc, 'style')) {
      const id = getAttr(styleEl, 'styleId');
      if (!id) continue;
      const rPr = getDirectChildrenByLocalName(styleEl, 'rPr')[0];
      if (!rPr) continue;
      const szEl = getElementsByLocalName(rPr, 'sz')[0];
      const sz = szEl ? Number(getAttr(szEl, 'val')) / 2 : undefined;
      const bEl = getElementsByLocalName(rPr, 'b')[0];
      const bVal = bEl ? getAttr(bEl, 'val') : null;
      const bold = bEl ? bVal !== '0' && bVal !== 'false' : undefined;
      const cEl = getElementsByLocalName(rPr, 'color')[0];
      const color = normalizeHexColor(cEl ? getAttr(cEl, 'val') : null);
      map.set(id, { fontSizePt: sz && sz > 0 ? sz : undefined, bold, color });
    }
  } catch {
    // Non-fatal fallback
  }
  return map;
}

function parseBorderEdge(el: XmlElement | undefined): { color: string; widthPx: number } | undefined {
  if (!el) return undefined;
  const val = getAttr(el, 'val');
  if (!val || val === 'none' || val === 'nil') return undefined;
  const sz = Number(getAttr(el, 'sz') || 4); // eighths of a point
  const color = normalizeHexColor(getAttr(el, 'color'), '#334155') || '#334155';
  return { color, widthPx: Math.max(0.75, Math.min(6, (sz / 8) * 1.25)) };
}

function parseBordersElement(bdrEl: XmlElement | undefined): DocxParagraphBorders | undefined {
  if (!bdrEl) return undefined;
  const top = parseBorderEdge(getDirectChildrenByLocalName(bdrEl, 'top')[0]);
  const bottom = parseBorderEdge(getDirectChildrenByLocalName(bdrEl, 'bottom')[0]);
  const left = parseBorderEdge(getDirectChildrenByLocalName(bdrEl, 'left')[0]);
  const right = parseBorderEdge(getDirectChildrenByLocalName(bdrEl, 'right')[0]);
  if (!top && !bottom && !left && !right) return undefined;
  return { top, bottom, left, right };
}

function parseSectionGeometry(sectPrEl: XmlElement | undefined): DocxSectionGeometry {
  let pageWidthPt = 612;
  let pageHeightPt = 792;
  let marginLeftPt = 54;
  let marginRightPt = 54;
  let marginTopPt = 54;
  let marginBottomPt = 54;
  let pageBorders: DocxParagraphBorders | undefined;
  let breakType: string | undefined;

  if (sectPrEl) {
    const typeEl = getDirectChildrenByLocalName(sectPrEl, 'type')[0];
    if (typeEl) {
      breakType = getAttr(typeEl, 'val') || undefined;
    }

    const pgSz = getDirectChildrenByLocalName(sectPrEl, 'pgSz')[0];
    if (pgSz) {
      const w = Number(getAttr(pgSz, 'w'));
      const h = Number(getAttr(pgSz, 'h'));
      if (w > 0) pageWidthPt = w / 20;
      if (h > 0) pageHeightPt = h / 20;
      const orient = (getAttr(pgSz, 'orient') || '').toLowerCase();
      if (orient === 'landscape' && pageWidthPt < pageHeightPt) {
        [pageWidthPt, pageHeightPt] = [pageHeightPt, pageWidthPt];
      } else if (orient === 'portrait' && pageWidthPt > pageHeightPt) {
        [pageWidthPt, pageHeightPt] = [pageHeightPt, pageWidthPt];
      }
    }

    const pgMar = getDirectChildrenByLocalName(sectPrEl, 'pgMar')[0];
    if (pgMar) {
      const mlRaw = getAttr(pgMar, 'left');
      const mrRaw = getAttr(pgMar, 'right');
      const mtRaw = getAttr(pgMar, 'top');
      const mbRaw = getAttr(pgMar, 'bottom');
      if (mlRaw !== null && Number(mlRaw) >= 0) marginLeftPt = Math.min(pageWidthPt * 0.35, Number(mlRaw) / 20);
      if (mrRaw !== null && Number(mrRaw) >= 0) marginRightPt = Math.min(pageWidthPt * 0.35, Number(mrRaw) / 20);
      if (mtRaw !== null && Number(mtRaw) >= 0) marginTopPt = Math.min(pageHeightPt * 0.35, Number(mtRaw) / 20);
      if (mbRaw !== null && Number(mbRaw) >= 0) marginBottomPt = Math.min(pageHeightPt * 0.35, Number(mbRaw) / 20);
    }

    const pgBordersEl = getDirectChildrenByLocalName(sectPrEl, 'pgBorders')[0];
    pageBorders = parseBordersElement(pgBordersEl);
  }

  return {
    pageWidthPt,
    pageHeightPt,
    marginLeftPt,
    marginRightPt,
    marginTopPt,
    marginBottomPt,
    pageBorders,
    breakType,
  };
}

function parseCssStyleMap(styleAttr: string | null): Record<string, string> {
  const out: Record<string, string> = {};
  if (!styleAttr) return out;
  for (const part of styleAttr.split(';')) {
    const idx = part.indexOf(':');
    if (idx > 0) {
      out[part.slice(0, idx).trim().toLowerCase()] = part.slice(idx + 1).trim();
    }
  }
  return out;
}

function parseCssSizeToPt(val: string | undefined, fallbackPt: number): number {
  if (!val) return fallbackPt;
  const m = /^(-?[\d.]+)(pt|px|in|cm|mm|emu)?$/i.exec(val.trim());
  if (!m) return fallbackPt;
  const num = Number(m[1]);
  const unit = (m[2] || 'pt').toLowerCase();
  if (unit === 'pt') return num;
  if (unit === 'px') return num * 0.75;
  if (unit === 'in') return num * 72;
  if (unit === 'cm') return (num * 72) / 2.54;
  if (unit === 'mm') return (num * 72) / 25.4;
  if (unit === 'emu') return num / 12700;
  return num;
}

function mapVmlArrowType(raw: string | null | undefined): ShapeRenderStyle['tailEndType'] {
  if (!raw || raw === 'none') return undefined;
  const low = raw.toLowerCase();
  if (low === 'open') return 'arrow';
  if (low === 'diamond') return 'diamond';
  if (low === 'oval') return 'oval';
  if (low === 'classic' || low === 'block') return 'triangle';
  return 'triangle';
}

function parseVmlPointPair(raw: string | null): { xPt: number; yPt: number } | null {
  if (!raw) return null;
  const parts = raw.split(',');
  if (parts.length < 2) return null;
  const xPt = parseCssSizeToPt(parts[0], NaN);
  const yPt = parseCssSizeToPt(parts[1], NaN);
  if (!Number.isFinite(xPt) || !Number.isFinite(yPt)) return null;
  return { xPt, yPt };
}

function parseVmlPictDrawings(
  pictEl: XmlElement,
  pId: string,
  styleDefaults: Map<string, { fontSizePt?: number; bold?: boolean; color?: string }>,
  themeColors: Record<string, string>,
  chartsByRelId: Map<string, ParsedChartSpec>
): DocxDrawingItem[] {
  const items: DocxDrawingItem[] = [];
  for (let i = 0; i < pictEl.childNodes.length; i++) {
    const child = pictEl.childNodes[i];
    if (child.nodeType !== 1) continue;
    const el = child as XmlElement;
    const local = (el.localName || el.tagName.split(':').pop() || '').toLowerCase();
    if (!['rect', 'roundrect', 'oval', 'line', 'shape'].includes(local)) continue;

    const css = parseCssStyleMap(el.getAttribute('style'));
    const rotDeg = css.rotation ? Number(css.rotation) : 0;
    const flipVal = (css.flip || '').toLowerCase();
    let flipH = flipVal.includes('x');
    let flipV = flipVal.includes('y');

    let widthPt = Math.max(0, parseCssSizeToPt(css.width, 135));
    let heightPt = Math.max(0, parseCssSizeToPt(css.height, local === 'line' ? 0 : 67.5));
    const anchored = css.position === 'absolute';
    let anchorXPt = css.left !== undefined ? parseCssSizeToPt(css.left, 0) : undefined;
    let anchorYPt = css.top !== undefined ? parseCssSizeToPt(css.top, 0) : undefined;
    let exactZeroWidth = false;
    let exactZeroHeight = false;

    if (local === 'line') {
      const fromPt = parseVmlPointPair(el.getAttribute('from'));
      const toPt = parseVmlPointPair(el.getAttribute('to'));
      if (fromPt && toPt) {
        const dx = toPt.xPt - fromPt.xPt;
        const dy = toPt.yPt - fromPt.yPt;
        anchorXPt = Math.min(fromPt.xPt, toPt.xPt);
        anchorYPt = Math.min(fromPt.yPt, toPt.yPt);
        widthPt = Math.abs(dx);
        heightPt = Math.abs(dy);
        exactZeroWidth = widthPt < 0.25;
        exactZeroHeight = heightPt < 0.25;
        if (dx < 0) flipH = !flipH;
        if (dy < 0) flipV = !flipV;
      } else if (heightPt < 0.25) {
        exactZeroHeight = true;
      }
    }

    const imagedata = getElementsByLocalName(el, 'imagedata')[0];
    if (imagedata) {
      const rId = getAttr(imagedata, 'id');
      if (rId) {
        items.push({
          kind: 'image',
          rId,
          widthPt: Math.max(6, widthPt),
          heightPt: Math.max(4, heightPt),
          anchored,
          posHRelFrom: anchored ? 'margin' : undefined,
          posVRelFrom: anchored ? 'paragraph' : undefined,
          anchorXPt,
          anchorYPt,
        });
        continue;
      }
    }

    const filled = el.getAttribute('filled') !== 'f' && el.getAttribute('filled') !== 'false' && local !== 'line';
    const stroked = el.getAttribute('stroked') !== 'f' && el.getAttribute('stroked') !== 'false';
    const fillColor = filled ? normalizeHexColor(el.getAttribute('fillcolor'), '#FFFFFF') : undefined;
    const strokeColor = stroked ? normalizeHexColor(el.getAttribute('strokecolor'), '#334155') : undefined;
    const strokeWidthPt = parseCssSizeToPt(el.getAttribute('strokeweight') || undefined, 1.0);

    const vStrokeEl = getElementsByLocalName(el, 'stroke')[0];
    const startArrow = mapVmlArrowType(vStrokeEl?.getAttribute('startarrow'));
    const endArrow = mapVmlArrowType(vStrokeEl?.getAttribute('endarrow'));
    const startArrowW = (vStrokeEl?.getAttribute('startarrowwidth') as ShapeRenderStyle['headEndW']) || undefined;
    const startArrowLen = (vStrokeEl?.getAttribute('startarrowlength') as ShapeRenderStyle['headEndLen']) || undefined;
    const endArrowW = (vStrokeEl?.getAttribute('endarrowwidth') as ShapeRenderStyle['tailEndW']) || undefined;
    const endArrowLen = (vStrokeEl?.getAttribute('endarrowlength') as ShapeRenderStyle['tailEndLen']) || undefined;
    const dashStyle = vStrokeEl?.getAttribute('dashstyle') || undefined;

    const prst = local === 'oval' ? 'ellipse' : local === 'roundrect' ? 'roundRect' : local === 'line' ? 'line' : 'rect';

    const txbxContent = getElementsByLocalName(el, 'txbxContent')[0];
    const textboxParagraphs = txbxContent
      ? getDirectChildrenByLocalName(txbxContent, 'p').map((tp, idx) =>
          parseParagraphDetail(tp, `${pId}-vml-${i}-p${idx}`, styleDefaults, themeColors, chartsByRelId)
        )
      : undefined;

    items.push({
      kind: 'shape',
      shapeStyle: {
        prst,
        fillColor,
        strokeColor,
        strokeWidthPt,
        strokeWidthPx: strokeWidthPt,
        dashStyle,
        headEndType: startArrow,
        headEndW: startArrowW,
        headEndLen: startArrowLen,
        tailEndType: endArrow,
        tailEndW: endArrowW,
        tailEndLen: endArrowLen,
        rotDeg: Number.isFinite(rotDeg) ? rotDeg : 0,
        flipH,
        flipV,
      },
      textboxParagraphs,
      widthPt,
      heightPt,
      exactZeroWidth,
      exactZeroHeight,
      anchored,
      posHRelFrom: anchored ? 'margin' : undefined,
      posVRelFrom: anchored ? 'paragraph' : undefined,
      anchorXPt,
      anchorYPt,
    });
  }
  return items;
}

function parseDrawingElement(
  drawingEl: XmlElement,
  pId: string,
  styleDefaults: Map<string, { fontSizePt?: number; bold?: boolean; color?: string }>,
  themeColors: Record<string, string>,
  chartsByRelId: Map<string, ParsedChartSpec>
): DocxDrawingItem[] {
  const items: DocxDrawingItem[] = [];
  const anchorEl = getDirectChildrenByLocalName(drawingEl, 'anchor')[0];
  const inlineEl = getDirectChildrenByLocalName(drawingEl, 'inline')[0];
  const container = anchorEl || inlineEl || drawingEl;

  const extent = getDirectChildrenByLocalName(container, 'extent')[0] || getElementsByLocalName(container, 'extent')[0];
  const cx = extent ? Number(extent.getAttribute('cx') || 0) : 0;
  const cy = extent ? Number(extent.getAttribute('cy') || 0) : 0;
  const widthPt = cx > 0 ? cx / 12700 : 180;
  const heightPt = cy > 0 ? cy / 12700 : 105;

  let anchored = false;
  let behindDoc = false;
  let posHRelFrom: string | undefined;
  let posVRelFrom: string | undefined;
  let anchorXPt: number | undefined;
  let anchorYPt: number | undefined;
  let alignH: DocxDrawingItem['alignH'];

  if (anchorEl) {
    anchored = true;
    behindDoc = anchorEl.getAttribute('behindDoc') === '1';
    const posH = getDirectChildrenByLocalName(anchorEl, 'positionH')[0];
    if (posH) {
      posHRelFrom = posH.getAttribute('relativeFrom') || 'column';
      const posOffset = getDirectChildrenByLocalName(posH, 'posOffset')[0];
      const alignEl = getDirectChildrenByLocalName(posH, 'align')[0];
      if (alignEl?.textContent) {
        const av = alignEl.textContent.trim();
        if (av === 'center' || av === 'right' || av === 'left') alignH = av;
      } else if (posOffset?.textContent) {
        anchorXPt = Number(posOffset.textContent) / 12700;
      }
    }
    const posV = getDirectChildrenByLocalName(anchorEl, 'positionV')[0];
    if (posV) {
      posVRelFrom = posV.getAttribute('relativeFrom') || 'paragraph';
      const posOffset = getDirectChildrenByLocalName(posV, 'posOffset')[0];
      if (posOffset?.textContent) {
        anchorYPt = Number(posOffset.textContent) / 12700;
      }
    }
  }

  // 1. Check DrawingML Chart
  const chartEl = getElementsByLocalName(container, 'chart')[0];
  if (chartEl) {
    const rId = chartEl.getAttribute('r:id') || chartEl.getAttribute('id') || '';
    const spec = chartsByRelId.get(rId);
    if (spec) {
      items.push({
        kind: 'chart',
        rId,
        chartSpec: spec,
        widthPt,
        heightPt,
        anchored,
        behindDoc,
        posHRelFrom,
        posVRelFrom,
        anchorXPt,
        anchorYPt,
        alignH,
      });
      return items;
    }
  }

  // 2. Check DrawingML Vector Shape / Textbox (<wps:wsp>) + optional group coordinate transforms
  const wspEls = getElementsByLocalName(container, 'wsp');
  if (wspEls.length > 0) {
    const wgpEl = getElementsByLocalName(container, 'wgp')[0];
    let grpChOffX = 0;
    let grpChOffY = 0;
    let grpScaleX = 1;
    let grpScaleY = 1;
    if (wgpEl) {
      const grpPr = getDirectChildrenByLocalName(wgpEl, 'grpSpPr')[0];
      const gXfrm = grpPr ? getDirectChildrenByLocalName(grpPr, 'xfrm')[0] : null;
      if (gXfrm) {
        const gExt = getDirectChildrenByLocalName(gXfrm, 'ext')[0];
        const gChOff = getDirectChildrenByLocalName(gXfrm, 'chOff')[0];
        const gChExt = getDirectChildrenByLocalName(gXfrm, 'chExt')[0];
        const gew = Number(gExt?.getAttribute('cx') || 0);
        const geh = Number(gExt?.getAttribute('cy') || 0);
        const gcew = Number(gChExt?.getAttribute('cx') || gew || 1);
        const gceh = Number(gChExt?.getAttribute('cy') || geh || 1);
        grpChOffX = Number(gChOff?.getAttribute('x') || 0);
        grpChOffY = Number(gChOff?.getAttribute('y') || 0);
        if (gew > 0 && gcew > 0) grpScaleX = gew / gcew;
        if (geh > 0 && gceh > 0) grpScaleY = geh / gceh;
      }
    }

    wspEls.forEach((wsp, idx) => {
      const spPr = getDirectChildrenByLocalName(wsp, 'spPr')[0];
      const style = extractShapeStyleFromSpPr(spPr, themeColors);
      const xfrmEl = spPr ? getDirectChildrenByLocalName(spPr, 'xfrm')[0] : null;
      const offEl = xfrmEl ? getDirectChildrenByLocalName(xfrmEl, 'off')[0] : null;
      const extEl = xfrmEl ? getDirectChildrenByLocalName(xfrmEl, 'ext')[0] : null;
      const hasExplicitCy = extEl?.getAttribute('cy') !== null && extEl?.getAttribute('cy') !== '';
      const hasExplicitCx = extEl?.getAttribute('cx') !== null && extEl?.getAttribute('cx') !== '';
      const rawCx = extEl && hasExplicitCx ? Number(extEl.getAttribute('cx')) * grpScaleX : cx;
      const rawCy = extEl && hasExplicitCy ? Number(extEl.getAttribute('cy')) * grpScaleY : cy;

      const shapeWPt = hasExplicitCx ? Math.max(0, rawCx / 12700) : widthPt;
      const shapeHPt = hasExplicitCy ? Math.max(0, rawCy / 12700) : heightPt;
      const relOffsetXPt =
        wgpEl && offEl
          ? ((Number(offEl.getAttribute('x') || 0) - grpChOffX) * grpScaleX) / 12700
          : 0;
      const relOffsetYPt =
        wgpEl && offEl
          ? ((Number(offEl.getAttribute('y') || 0) - grpChOffY) * grpScaleY) / 12700
          : 0;

      // Check <wps:style> fillRef/lnRef if no explicit solidFill in spPr
      const styleEl = getDirectChildrenByLocalName(wsp, 'style')[0];
      if (styleEl && !style.fillColor && !style.gradientStops) {
        const fillRef = getDirectChildrenByLocalName(styleEl, 'fillRef')[0];
        if (fillRef && fillRef.getAttribute('idx') !== '0') {
          style.fillColor = extractColorFromElement(fillRef, themeColors);
        }
      }
      if (styleEl && !style.strokeColor) {
        const lnRef = getDirectChildrenByLocalName(styleEl, 'lnRef')[0];
        if (lnRef && lnRef.getAttribute('idx') !== '0') {
          style.strokeColor = extractColorFromElement(lnRef, themeColors);
        }
      }

      const bodyPr = getDirectChildrenByLocalName(wsp, 'bodyPr')[0];
      const lIns = bodyPr?.getAttribute('lIns');
      const rIns = bodyPr?.getAttribute('rIns');
      const tIns = bodyPr?.getAttribute('tIns');
      const bIns = bodyPr?.getAttribute('bIns');
      const textboxInsetsPt = {
        l: lIns !== null && lIns !== undefined && lIns !== '' ? Number(lIns) / 12700 : 7.2,
        r: rIns !== null && rIns !== undefined && rIns !== '' ? Number(rIns) / 12700 : 7.2,
        t: tIns !== null && tIns !== undefined && tIns !== '' ? Number(tIns) / 12700 : 3.6,
        b: bIns !== null && bIns !== undefined && bIns !== '' ? Number(bIns) / 12700 : 3.6,
      };
      const anchorAttr = bodyPr?.getAttribute('anchor');
      const textboxAnchorV: 't' | 'ctr' | 'b' =
        anchorAttr === 'ctr' ? 'ctr' : anchorAttr === 'b' ? 'b' : 't';

      const txbxContent = getElementsByLocalName(wsp, 'txbxContent')[0];
      const textboxParagraphs = txbxContent
        ? getDirectChildrenByLocalName(txbxContent, 'p').map((tp, tIdx) =>
            parseParagraphDetail(tp, `${pId}-wsp${idx}-p${tIdx}`, styleDefaults, themeColors, chartsByRelId)
          )
        : undefined;

      items.push({
        kind: 'shape',
        shapeStyle: style,
        textboxParagraphs,
        textboxInsetsPt,
        textboxAnchorV,
        widthPt: shapeWPt,
        heightPt: shapeHPt,
        exactZeroWidth: hasExplicitCx && rawCx === 0,
        exactZeroHeight: hasExplicitCy && rawCy === 0,
        anchored,
        behindDoc,
        posHRelFrom,
        posVRelFrom,
        anchorXPt: anchorXPt !== undefined ? anchorXPt + relOffsetXPt : undefined,
        anchorYPt: anchorYPt !== undefined ? anchorYPt + relOffsetYPt : undefined,
        relOffsetXPt,
        relOffsetYPt,
        alignH,
      });
    });
    return items;
  }

  // 3. Fallback: embedded raster image (<a:blip>)
  const blip = getElementsByLocalName(container, 'blip')[0];
  const rId = blip ? getAttr(blip, 'embed') || getAttr(blip, 'link') : null;
  if (rId) {
    items.push({
      kind: 'image',
      rId,
      widthPt,
      heightPt,
      anchored,
      behindDoc,
      posHRelFrom,
      posVRelFrom,
      anchorXPt,
      anchorYPt,
      alignH,
    });
  }

  return items;
}

function parseParagraphDetail(
  pEl: XmlElement,
  pId: string,
  styleDefaults: Map<string, { fontSizePt?: number; bold?: boolean; color?: string }>,
  themeColors: Record<string, string>,
  chartsByRelId: Map<string, ParsedChartSpec>
): DocxParagraphDetail {
  const pPr = getDirectChildrenByLocalName(pEl, 'pPr')[0];
  const pStyleEl = pPr ? getElementsByLocalName(pPr, 'pStyle')[0] : null;
  const pStyleId = getAttr(pStyleEl, 'val') || undefined;
  const styleDef = pStyleId ? styleDefaults.get(pStyleId) : undefined;

  let defaultFontSizePt = styleDef?.fontSizePt || 11;
  let defaultBold = Boolean(styleDef?.bold);
  if (pStyleId && !styleDef) {
    const low = pStyleId.toLowerCase();
    if (low === 'title') {
      defaultFontSizePt = 20;
      defaultBold = true;
    } else if (low.includes('heading1') || low === 'h1') {
      defaultFontSizePt = 16;
      defaultBold = true;
    } else if (low.includes('heading2') || low === 'h2') {
      defaultFontSizePt = 13.5;
      defaultBold = true;
    } else if (low.includes('heading3') || low === 'h3') {
      defaultFontSizePt = 12;
      defaultBold = true;
    }
  }

  const jcEl = pPr ? getElementsByLocalName(pPr, 'jc')[0] : null;
  const rawAlign = getAttr(jcEl, 'val');
  const align: NativeParagraphElement['align'] =
    rawAlign === 'center' || rawAlign === 'right' || rawAlign === 'both' || rawAlign === 'justify'
      ? rawAlign === 'both'
        ? 'justify'
        : (rawAlign as NativeParagraphElement['align'])
      : 'left';

  const pageBreakBefore = Boolean(pPr && getElementsByLocalName(pPr, 'pageBreakBefore').length > 0);
  const numPr = pPr ? getElementsByLocalName(pPr, 'numPr')[0] : null;
  const ilvlEl = numPr ? getElementsByLocalName(numPr, 'ilvl')[0] : null;
  const ilvl = ilvlEl ? Number(getAttr(ilvlEl, 'val') || 0) : 0;

  const indEl = pPr ? getElementsByLocalName(pPr, 'ind')[0] : null;
  const indentTwips = indEl ? Number(getAttr(indEl, 'left') || 0) : 0;
  const firstLineTwips = indEl ? Number(getAttr(indEl, 'firstLine') || 0) : 0;
  const hangingTwips = indEl ? Number(getAttr(indEl, 'hanging') || 0) : 0;
  const indentLeftPt = (indentTwips > 0 ? indentTwips / 20 : 0) + (numPr ? (ilvl + 1) * 14 : 0);
  const firstLineIndentPt = firstLineTwips > 0 ? firstLineTwips / 20 : hangingTwips > 0 ? -(hangingTwips / 20) : 0;

  const spacingEl = pPr ? getElementsByLocalName(pPr, 'spacing')[0] : null;
  const spaceBeforePt = spacingEl ? Number(getAttr(spacingEl, 'before') || 0) / 20 : 0;
  const spaceAfterTwips = spacingEl ? getAttr(spacingEl, 'after') : null;
  const spaceAfterPt = spaceAfterTwips !== null ? Number(spaceAfterTwips) / 20 : 4;
  const lineRaw = spacingEl ? Number(getAttr(spacingEl, 'line') || 0) : 0;
  const lineRule = spacingEl ? (getAttr(spacingEl, 'lineRule') || 'auto').toLowerCase() : 'auto';
  const lineSpacingMult = lineRaw > 0 && lineRule === 'auto' ? Math.max(0.85, Math.min(3.0, lineRaw / 240)) : undefined;
  const lineSpacingExactPt = lineRaw > 0 && (lineRule === 'exact' || lineRule === 'atleast') ? lineRaw / 20 : undefined;

  const pShdEl = pPr ? getElementsByLocalName(pPr, 'shd')[0] : null;
  const bgColor = normalizeHexColor(pShdEl ? getAttr(pShdEl, 'fill') : null);
  const pBdrEl = pPr ? getDirectChildrenByLocalName(pPr, 'pBdr')[0] : undefined;
  const borders = parseBordersElement(pBdrEl);

  const runs: DocxRunSpec[] = [];
  const drawings: DocxDrawingItem[] = [];

  const collectRunElements = (container: XmlElement) => {
    for (let i = 0; i < container.childNodes.length; i++) {
      const child = container.childNodes[i];
      if (child.nodeType !== 1) continue;
      const el = child as XmlElement;
      const local = el.localName || el.tagName.split(':').pop();

      if (local === 'AlternateContent') {
        const choice = getDirectChildrenByLocalName(el, 'Choice')[0];
        const fallback = getDirectChildrenByLocalName(el, 'Fallback')[0];
        if (choice) collectRunElements(choice);
        else if (fallback) collectRunElements(fallback);
        continue;
      }

      if (local === 'drawing') {
        drawings.push(...parseDrawingElement(el, pId, styleDefaults, themeColors, chartsByRelId));
        continue;
      }

      if (local === 'pict') {
        drawings.push(...parseVmlPictDrawings(el, pId, styleDefaults, themeColors, chartsByRelId));
        continue;
      }

      if (local === 'r') {
        const rPr = getDirectChildrenByLocalName(el, 'rPr')[0];
        const vanish = rPr ? getElementsByLocalName(rPr, 'vanish')[0] : null;
        if (vanish) continue;

        const szEl = rPr ? getElementsByLocalName(rPr, 'sz')[0] : null;
        const szVal = szEl ? Number(getAttr(szEl, 'val')) : 0;
        const fontSizePt = szVal > 0 ? szVal / 2 : defaultFontSizePt;

        const bEl = rPr ? getElementsByLocalName(rPr, 'b')[0] : null;
        const bVal = bEl ? getAttr(bEl, 'val') : null;
        const bold = bEl ? bVal !== '0' && bVal !== 'false' : defaultBold;

        const iEl = rPr ? getElementsByLocalName(rPr, 'i')[0] : null;
        const iVal = iEl ? getAttr(iEl, 'val') : null;
        const italic = iEl ? iVal !== '0' && iVal !== 'false' : false;

        const uEl = rPr ? getElementsByLocalName(rPr, 'u')[0] : null;
        const uVal = uEl ? getAttr(uEl, 'val') : null;
        const underline = Boolean(uEl && uVal !== 'none');

        const sEl = rPr ? getElementsByLocalName(rPr, 'strike')[0] : null;
        const strike = Boolean(sEl && getAttr(sEl, 'val') !== '0');

        const colorEl = rPr ? getElementsByLocalName(rPr, 'color')[0] : null;
        const color =
          normalizeHexColor(colorEl ? getAttr(colorEl, 'val') : null, styleDef?.color || '#0F172A') ||
          '#0F172A';

        const rShdEl = rPr ? getElementsByLocalName(rPr, 'shd')[0] : null;
        const highlightBg = normalizeHexColor(rShdEl ? getAttr(rShdEl, 'fill') : null);

        for (let j = 0; j < el.childNodes.length; j++) {
          const rc = el.childNodes[j];
          if (rc.nodeType !== 1) continue;
          const rce = rc as XmlElement;
          const rl = rce.localName || rce.tagName.split(':').pop();
          if (rl === 'AlternateContent') {
            const choice = getDirectChildrenByLocalName(rce, 'Choice')[0];
            const fallback = getDirectChildrenByLocalName(rce, 'Fallback')[0];
            if (choice) collectRunElements(choice);
            else if (fallback) collectRunElements(fallback);
          } else if (rl === 'drawing') {
            drawings.push(...parseDrawingElement(rce, pId, styleDefaults, themeColors, chartsByRelId));
          } else if (rl === 'pict') {
            drawings.push(...parseVmlPictDrawings(rce, pId, styleDefaults, themeColors, chartsByRelId));
          } else if (rl === 't') {
            const txt = rce.textContent || '';
            if (txt) {
              runs.push({ text: txt, bold, italic, underline, strike, fontSizePt, color, highlightBg });
            }
          } else if (rl === 'tab') {
            runs.push({ text: '    ', bold, italic, underline, strike, fontSizePt, color, highlightBg });
          } else if (rl === 'br') {
            const brType = getAttr(rce, 'type');
            if (brType === 'page') {
              runs.push({
                text: '',
                bold,
                italic,
                underline,
                strike,
                fontSizePt,
                color,
                pageBreakBeforeRun: true,
              });
            } else {
              runs.push({ text: '\n', bold, italic, underline, strike, fontSizePt, color, highlightBg });
            }
          }
        }
      } else if (local === 'hyperlink' || local === 'ins' || local === 'sdt' || local === 'sdtContent') {
        collectRunElements(el);
      }
    }
  };

  collectRunElements(pEl);

  // Include textbox text cleanly in fullText so native paragraph tracking & redaction covers shape text
  const textboxTexts: string[] = [];
  for (const d of drawings) {
    d.textboxParagraphs?.forEach((tp) => {
      if (tp.native.text.trim()) textboxTexts.push(tp.native.text.trim());
    });
  }
  const outerText = extractParagraphText(pEl);
  const fullText = [outerText, ...textboxTexts].filter(Boolean).join('\n');

  const effectiveSz = runs.length > 0 ? Math.max(...runs.map((r) => r.fontSizePt)) : defaultFontSizePt;
  const anyBold = runs.some((r) => r.bold) || defaultBold;
  const sectPrEl = pPr ? getDirectChildrenByLocalName(pPr, 'sectPr')[0] : undefined;
  const sectionBreakAfter = sectPrEl ? parseSectionGeometry(sectPrEl) : undefined;

  return {
    native: {
      id: pId,
      text: fullText,
      style: pStyleId,
      align,
      fontSizePt: effectiveSz,
      bold: anyBold,
      redacted: false,
    },
    runs,
    drawings,
    pageBreakBefore,
    indentLeftPt,
    firstLineIndentPt,
    spaceBeforePt,
    spaceAfterPt,
    lineSpacingMult,
    lineSpacingExactPt,
    bgColor,
    borders,
    isListItem: Boolean(numPr),
    sectionBreakAfter,
  };
}

/**
 * Recursively walks body children including <w:sdt>/<w:sdtContent> wrappers in exact document order.
 * Both parser and exporter share this identical traversal order so docx-p-* and docx-tbl-* IDs match 100%.
 */
function collectBodyNodes(
  container: XmlElement,
  onParagraph: (pEl: XmlElement) => void,
  onTable: (tblEl: XmlElement) => void
) {
  for (let i = 0; i < container.childNodes.length; i++) {
    const child = container.childNodes[i];
    if (child.nodeType !== 1) continue;
    const el = child as XmlElement;
    const local = el.localName || el.tagName.split(':').pop();
    if (local === 'p') {
      onParagraph(el);
    } else if (local === 'tbl') {
      onTable(el);
    } else if (local === 'sdt') {
      const sdtContent = getDirectChildrenByLocalName(el, 'sdtContent')[0];
      if (sdtContent) {
        collectBodyNodes(sdtContent, onParagraph, onTable);
      }
    } else if (local === 'sdtContent') {
      collectBodyNodes(el, onParagraph, onTable);
    }
  }
}

function parseDocxDocumentXml(
  docXml: string,
  styleDefaults: Map<string, { fontSizePt?: number; bold?: boolean; color?: string }>,
  themeColors: Record<string, string>,
  chartsByRelId: Map<string, ParsedChartSpec>
): {
  pageWidthPt: number;
  pageHeightPt: number;
  marginLeftPt: number;
  marginRightPt: number;
  marginTopPt: number;
  marginBottomPt: number;
  pageBorders?: DocxParagraphBorders;
  sections: DocxSectionGeometry[];
  paragraphs: NativeParagraphElement[];
  tables: NativeTableStructure[];
  flowBlocks: DocxFlowBlock[];
  hasTrackedChanges: boolean;
  hasHiddenText: boolean;
  mediaCount: number;
} {
  const parser = new DOMParser();
  const doc = parser.parseFromString(docXml, 'application/xml');

  const body = getElementsByLocalName(doc, 'body')[0];
  const bodySectPr = body ? getDirectChildrenByLocalName(body, 'sectPr')[0] : getElementsByLocalName(doc, 'sectPr').slice(-1)[0];
  const defaultSection = parseSectionGeometry(bodySectPr);
  const paragraphs: NativeParagraphElement[] = [];
  const tables: NativeTableStructure[] = [];
  const flowBlocks: DocxFlowBlock[] = [];
  const sections: DocxSectionGeometry[] = [];

  if (body) {
    let pSeq = 0;
    let tSeq = 0;

    collectBodyNodes(
      body,
      (pEl) => {
        const pId = `docx-p-${pSeq++}`;
        const detail = parseParagraphDetail(pEl, pId, styleDefaults, themeColors, chartsByRelId);
        paragraphs.push(detail.native);
        flowBlocks.push({ kind: 'paragraph', detail });
        if (detail.sectionBreakAfter) {
          sections.push(detail.sectionBreakAfter);
        }
      },
      (tblEl) => {
        const tId = `docx-tbl-${tSeq++}`;
        const tblPr = getDirectChildrenByLocalName(tblEl, 'tblPr')[0];
        const tblWEl = tblPr ? getDirectChildrenByLocalName(tblPr, 'tblW')[0] : null;
        const tblWVal = tblWEl ? Number(getAttr(tblWEl, 'w') || 0) : 0;
        const tblWType = tblWEl ? (getAttr(tblWEl, 'type') || 'dxa').toLowerCase() : 'dxa';
        const tblWidthPt = tblWVal > 0 && tblWType === 'dxa' ? tblWVal / 20 : undefined;
        const tblJcEl = tblPr ? getDirectChildrenByLocalName(tblPr, 'jc')[0] : null;
        const tblJcRaw = tblJcEl ? getAttr(tblJcEl, 'val') : null;
        const tblAlign: 'left' | 'center' | 'right' =
          tblJcRaw === 'center' ? 'center' : tblJcRaw === 'right' ? 'right' : 'left';

        const tblBordersEl = tblPr ? getDirectChildrenByLocalName(tblPr, 'tblBorders')[0] : undefined;
        const tblDefaultBorders = parseBordersElement(tblBordersEl);

        const tblGrid = getDirectChildrenByLocalName(tblEl, 'tblGrid')[0];
        const colWidthsPt = tblGrid
          ? getDirectChildrenByLocalName(tblGrid, 'gridCol')
              .map((gc) => Number(getAttr(gc, 'w') || 0) / 20)
              .filter((w) => w > 0)
          : [];

        const trs = getDirectChildrenByLocalName(tblEl, 'tr');
        const cells: NativeTableStructure['cells'] = [];
        const cellParagraphs = new Map<string, DocxParagraphDetail[]>();
        const cellBorders = new Map<string, DocxParagraphBorders>();
        const activeVMergeMaster = new Map<number, NativeTableStructure['cells'][number]>();
        let maxCols = 0;

        trs.forEach((tr, rIdx) => {
          const tcs = getDirectChildrenByLocalName(tr, 'tc');
          let colCursor = 0;
          tcs.forEach((tc) => {
            const tcPr = getDirectChildrenByLocalName(tc, 'tcPr')[0];
            const gridSpanEl = tcPr ? getElementsByLocalName(tcPr, 'gridSpan')[0] : null;
            const colSpan = gridSpanEl ? Number(getAttr(gridSpanEl, 'val')) || 1 : 1;
            const vMergeEl = tcPr ? getElementsByLocalName(tcPr, 'vMerge')[0] : null;
            const vMergeVal = vMergeEl ? getAttr(vMergeEl, 'val') : null;
            const tcBordersEl = tcPr ? getDirectChildrenByLocalName(tcPr, 'tcBorders')[0] : undefined;
            const parsedBorders = parseBordersElement(tcBordersEl) || tblDefaultBorders;
            if (parsedBorders) {
              cellBorders.set(`${rIdx}:${colCursor}`, parsedBorders);
            }

            const shd = tcPr ? getElementsByLocalName(tcPr, 'shd')[0] : null;
            const fill = shd ? getAttr(shd, 'fill') : null;
            const cellPs = getDirectChildrenByLocalName(tc, 'p');
            const parsedCellPs = cellPs.map((cp, idx) =>
              parseParagraphDetail(
                cp,
                `${tId}-r${rIdx}-c${colCursor}-p${idx}`,
                styleDefaults,
                themeColors,
                chartsByRelId
              )
            );
            cellParagraphs.set(`${rIdx}:${colCursor}`, parsedCellPs);
            const text = cellPs.map(extractParagraphText).join('\n');

            if (vMergeEl && vMergeVal !== 'restart') {
              const master = activeVMergeMaster.get(colCursor);
              if (master) {
                master.rowSpan = (master.rowSpan || 1) + 1;
                if (text.trim()) {
                  master.text = master.text ? `${master.text}\n${text}` : text;
                }
              }
              colCursor += colSpan;
              return;
            }

            const hasExplicitNoBorders = Boolean(
              tcBordersEl &&
              ['top', 'bottom', 'left', 'right'].every((s) => {
                const edge = getDirectChildrenByLocalName(tcBordersEl, s)[0];
                const v = edge ? getAttr(edge, 'val') : null;
                return v === 'none' || v === 'nil';
              })
            );

            const cellRecord: NativeTableStructure['cells'][number] = {
              row: rIdx,
              col: colCursor,
              rowSpan: 1,
              colSpan,
              text,
              redacted: false,
              hasBorder: !hasExplicitNoBorders,
              align: parsedCellPs[0]?.native.align === 'center' || parsedCellPs[0]?.native.align === 'right' ? parsedCellPs[0].native.align : 'left',
              bgColor: normalizeHexColor(fill),
            };
            if (vMergeVal === 'restart') {
              activeVMergeMaster.set(colCursor, cellRecord);
            } else {
              activeVMergeMaster.delete(colCursor);
            }

            cells.push(cellRecord);
            colCursor += colSpan;
          });
          if (colCursor > maxCols) maxCols = colCursor;
        });

        const nativeTbl: NativeTableStructure = {
          id: tId,
          rows: trs.length,
          cols: Math.max(1, maxCols),
          cells,
        };
        tables.push(nativeTbl);
        flowBlocks.push({
          kind: 'table',
          detail: {
            native: nativeTbl,
            colWidthsPt,
            tblWidthPt,
            align: tblAlign,
            cellParagraphs,
            cellBorders,
          },
        });
      }
    );
  }

  sections.push(defaultSection);
  const firstSection = sections[0] || defaultSection;

  const hasTrackedChanges =
    getElementsByLocalName(doc, 'ins').length > 0 || getElementsByLocalName(doc, 'del').length > 0;
  const hasHiddenText = getElementsByLocalName(doc, 'vanish').length > 0;
  const mediaCount =
    getElementsByLocalName(doc, 'drawing').length + getElementsByLocalName(doc, 'pict').length;

  return {
    pageWidthPt: firstSection.pageWidthPt,
    pageHeightPt: firstSection.pageHeightPt,
    marginLeftPt: firstSection.marginLeftPt,
    marginRightPt: firstSection.marginRightPt,
    marginTopPt: firstSection.marginTopPt,
    marginBottomPt: firstSection.marginBottomPt,
    pageBorders: firstSection.pageBorders,
    sections,
    paragraphs,
    tables,
    flowBlocks,
    hasTrackedChanges,
    hasHiddenText,
    mediaCount,
  };
}

interface StyledToken {
  text: string;
  font: string;
  fontSizePx: number;
  color: string;
  underline: boolean;
  strike: boolean;
  highlightBg?: string;
  isSpace: boolean;
}

interface WrappedRunLine {
  tokens: StyledToken[];
  totalWidth: number;
  maxFontPx: number;
}

function wrapParagraphRuns(
  ctx: CanvasRenderingContext2D,
  detail: DocxParagraphDetail,
  scale: number,
  maxWidth: number
): Array<{ type: 'pageBreak' } | { type: 'line'; line: WrappedRunLine }> {
  const out: Array<{ type: 'pageBreak' } | { type: 'line'; line: WrappedRunLine }> = [];
  const rawRuns: DocxRunSpec[] =
    detail.runs.length > 0
      ? detail.runs
      : detail.native.text
        ? [
            {
              text: detail.native.text,
              bold: Boolean(detail.native.bold),
              italic: false,
              underline: false,
              strike: false,
              fontSizePt: detail.native.fontSizePt || 11,
              color: '#0F172A',
            },
          ]
        : [];

  let currentTokens: StyledToken[] = [];
  let currentWidth = 0;
  let currentMaxFont = Math.max(8, Math.round((detail.native.fontSizePt || 11) * scale));

  if (detail.isListItem && rawRuns.length > 0) {
    const bulletPx = currentMaxFont;
    const bulletFont = `600 ${bulletPx}px "Public Sans", sans-serif`;
    ctx.font = bulletFont;
    const bulletTxt = '•  ';
    const bw = ctx.measureText(bulletTxt).width;
    currentTokens.push({
      text: bulletTxt,
      font: bulletFont,
      fontSizePx: bulletPx,
      color: '#0F172A',
      underline: false,
      strike: false,
      isSpace: false,
    });
    currentWidth += bw;
  }

  const flushCurrentLine = () => {
    while (currentTokens.length > 0 && currentTokens[currentTokens.length - 1].isSpace) {
      const removed = currentTokens.pop()!;
      ctx.font = removed.font;
      currentWidth -= ctx.measureText(removed.text).width;
    }
    out.push({
      type: 'line',
      line: {
        tokens: currentTokens,
        totalWidth: Math.max(0, currentWidth),
        maxFontPx: currentMaxFont,
      },
    });
    currentTokens = [];
    currentWidth = 0;
    currentMaxFont = Math.max(8, Math.round((detail.native.fontSizePt || 11) * scale));
  };

  for (const run of rawRuns) {
    if (run.pageBreakBeforeRun) {
      if (currentTokens.length > 0) flushCurrentLine();
      out.push({ type: 'pageBreak' });
      continue;
    }

    const fontPx = Math.max(7, Math.round(run.fontSizePt * scale));
    const fontStr = `${run.italic ? 'italic ' : ''}${run.bold ? '600' : '400'} ${fontPx}px "Public Sans", sans-serif`;
    ctx.font = fontStr;

    const segments = run.text.split(/(\n|[ \t]+)/);
    for (const seg of segments) {
      if (!seg) continue;
      if (seg === '\n') {
        flushCurrentLine();
        continue;
      }

      const isSpace = /^[ \t]+$/.test(seg);
      if (isSpace && currentTokens.length === 0) continue;

      let segW = ctx.measureText(seg).width;
      if (!isSpace && currentWidth + segW > maxWidth && currentTokens.length > 0) {
        flushCurrentLine();
        ctx.font = fontStr;
      }

      if (!isSpace && segW > maxWidth && maxWidth > 30) {
        let sliceBuf = '';
        for (const ch of seg) {
          const testW = ctx.measureText(sliceBuf + ch).width;
          if (currentWidth + testW > maxWidth && sliceBuf) {
            const chunkW = ctx.measureText(sliceBuf).width;
            currentTokens.push({
              text: sliceBuf,
              font: fontStr,
              fontSizePx: fontPx,
              color: run.color,
              underline: run.underline,
              strike: run.strike,
              highlightBg: run.highlightBg,
              isSpace: false,
            });
            currentWidth += chunkW;
            currentMaxFont = Math.max(currentMaxFont, fontPx);
            flushCurrentLine();
            ctx.font = fontStr;
            sliceBuf = ch;
          } else {
            sliceBuf += ch;
          }
        }
        if (sliceBuf) {
          segW = ctx.measureText(sliceBuf).width;
          currentTokens.push({
            text: sliceBuf,
            font: fontStr,
            fontSizePx: fontPx,
            color: run.color,
            underline: run.underline,
            strike: run.strike,
            highlightBg: run.highlightBg,
            isSpace: false,
          });
          currentWidth += segW;
          currentMaxFont = Math.max(currentMaxFont, fontPx);
        }
        continue;
      }

      currentTokens.push({
        text: seg,
        font: fontStr,
        fontSizePx: fontPx,
        color: run.color,
        underline: run.underline,
        strike: run.strike,
        highlightBg: run.highlightBg,
        isSpace,
      });
      currentWidth += segW;
      currentMaxFont = Math.max(currentMaxFont, fontPx);
    }
  }

  if (currentTokens.length > 0) {
    flushCurrentLine();
  }
  return out;
}

function wrapPlainTextToLines(
  ctx: CanvasRenderingContext2D,
  text: string,
  maxWidth: number
): string[] {
  const lines: string[] = [];
  const paragraphs = text.split('\n');
  for (const para of paragraphs) {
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

async function decodeZipRelsResources(
  zip: JSZip,
  relsXml: string | null,
  baseDir: string,
  themeColors: Record<string, string>
): Promise<{
  mediaImages: Map<string, HTMLImageElement>;
  chartsByRelId: Map<string, ParsedChartSpec>;
}> {
  const mediaImages = new Map<string, HTMLImageElement>();
  const chartsByRelId = new Map<string, ParsedChartSpec>();
  if (!relsXml) return { mediaImages, chartsByRelId };

  try {
    const relsDoc = new DOMParser().parseFromString(relsXml, 'application/xml');
    for (const rel of getElementsByLocalName(relsDoc, 'Relationship')) {
      const id = rel.getAttribute('Id') || '';
      const type = rel.getAttribute('Type') || '';
      const target = rel.getAttribute('Target') || '';
      if (!id || !target) continue;
      const resolved = resolveOoxmlTargetPath(baseDir, target);
      const zipFile = zip.file(resolved);
      if (!zipFile) continue;

      if (type.includes('/chart') || /charts\/chart\d+\.xml$/i.test(resolved)) {
        const spec = parseOoxmlChartXml(await zipFile.async('string'), themeColors);
        if (spec) chartsByRelId.set(id, spec);
        continue;
      }

      if (
        typeof document !== 'undefined' &&
        typeof Image !== 'undefined' &&
        /\.(png|jpe?g|gif|webp|bmp|svg)$/i.test(resolved)
      ) {
        try {
          const buf = await zipFile.async('uint8array');
          const blob = new Blob([new Uint8Array(buf)], { type: getMimeFromPath(resolved) });
          const url = URL.createObjectURL(blob);
          try {
            const img = await new Promise<HTMLImageElement>((resolve, reject) => {
              const el = new Image();
              el.onload = () => resolve(el);
              el.onerror = () => reject(new Error('Image load failed'));
              el.src = url;
            });
            mediaImages.set(id, img);
          } finally {
            URL.revokeObjectURL(url);
          }
        } catch {
          // Ignore unsupported EMF/WMF binaries gracefully
        }
      }
    }
  } catch {
    // Non-fatal
  }

  return { mediaImages, chartsByRelId };
}

function drawDocxDrawingItem(
  ctx: CanvasRenderingContext2D,
  item: DocxDrawingItem,
  drawX: number,
  drawY: number,
  targetW: number,
  targetH: number,
  scale: number,
  mediaImages: Map<string, HTMLImageElement>,
  pageIndex: number,
  nativeElementId: string,
  textCandidates: TextCandidate[]
) {
  if (item.kind === 'image') {
    const imgEl = item.rId ? mediaImages.get(item.rId) : undefined;
    if (imgEl) {
      ctx.drawImage(imgEl, drawX, drawY, targetW, targetH);
    } else {
      ctx.fillStyle = '#F1F5F9';
      ctx.fillRect(drawX, drawY, targetW, targetH);
      ctx.strokeStyle = '#CBD5E1';
      ctx.strokeRect(drawX, drawY, targetW, targetH);
    }
    return;
  }

  if (item.kind === 'chart' && item.chartSpec) {
    drawChartOnCanvas(ctx, item.chartSpec, drawX, drawY, targetW, targetH);
    return;
  }

  if (item.kind === 'shape') {
    const st = item.shapeStyle || { prst: 'rect', strokeColor: '#334155' };
    drawVectorShapeOnCanvas(
      ctx,
      drawX,
      drawY,
      targetW,
      targetH,
      {
        ...st,
        strokeWidthPx:
          st.strokeWidthPt !== undefined
            ? Math.max(0.75, st.strokeWidthPt * scale)
            : st.strokeWidthPx
              ? st.strokeWidthPx * scale * 0.75
              : Math.max(1, 0.75 * scale),
      }
    );

    if (item.textboxParagraphs && item.textboxParagraphs.length > 0) {
      ctx.save();
      if (st.rotDeg) {
        const rcx = drawX + targetW / 2;
        const rcy = drawY + targetH / 2;
        ctx.translate(rcx, rcy);
        ctx.rotate((st.rotDeg * Math.PI) / 180);
        ctx.translate(-rcx, -rcy);
      }

      const ins = item.textboxInsetsPt || { l: 7.2, r: 7.2, t: 3.6, b: 3.6 };
      const padL = Math.round(ins.l * scale);
      const padR = Math.round(ins.r * scale);
      const padT = Math.round(ins.t * scale);
      const innerW = Math.max(12, targetW - padL - padR);

      const wrappedBlocks = item.textboxParagraphs.map((tp) => ({
        tp,
        items: tp.native.text.trim() ? wrapParagraphRuns(ctx, tp, scale, innerW) : [],
      }));
      let totalTextH = 0;
      for (const wb of wrappedBlocks) {
        if (!wb.tp.native.text.trim()) {
          totalTextH += Math.round((wb.tp.native.fontSizePt || 11) * scale);
        } else {
          for (const wi of wb.items) {
            if (wi.type === 'line') totalTextH += Math.round(wi.line.maxFontPx * 1.24);
          }
        }
      }

      let ty = drawY + padT;
      if (item.textboxAnchorV === 'ctr') {
        ty = drawY + Math.max(padT, Math.round((targetH - totalTextH) / 2));
      } else if (item.textboxAnchorV === 'b') {
        ty = drawY + Math.max(padT, targetH - Math.round(ins.b * scale) - totalTextH);
      }

      for (const { tp, items: wrapped } of wrappedBlocks) {
        if (!tp.native.text.trim()) {
          ty += Math.round((tp.native.fontSizePt || 11) * scale);
          continue;
        }
        for (const wItem of wrapped) {
          if (wItem.type === 'pageBreak') continue;
          const line = wItem.line;
          const lineH = Math.round(line.maxFontPx * 1.24);
          let lx = drawX + padL;
          if (tp.native.align === 'center') {
            lx = drawX + padL + Math.max(0, (innerW - line.totalWidth) / 2);
          } else if (tp.native.align === 'right') {
            lx = drawX + targetW - padR - line.totalWidth;
          }
          const baselineY = ty + line.maxFontPx;
          let cx = lx;
          for (const tok of line.tokens) {
            ctx.font = tok.font;
            const tw = ctx.measureText(tok.text).width;
            ctx.fillStyle = tok.color;
            ctx.fillText(tok.text, cx, baselineY);
            cx += tw;
          }
          const lTxt = line.tokens.map((t) => t.text).join('').trim();
          if (lTxt) {
            textCandidates.push({
              id: `cand-${tp.native.id}-${pageIndex}-${ty}`,
              pageIndex,
              text: lTxt,
              confidence: 1.0,
              source: 'native_office',
              nativeElementId,
              bbox: {
                x: Math.max(0, lx - 2),
                y: Math.max(0, ty),
                width: Math.min(innerW + 4, line.totalWidth + 6),
                height: lineH,
              },
              selected: true,
            });
          }
          ty += lineH;
        }
      }
      ctx.restore();
    }
  }
}

function renderDocxPagesToCanvases(
  parsed: ReturnType<typeof parseDocxDocumentXml>,
  headerText: string,
  footerText: string,
  headerDrawings: DocxDrawingItem[],
  mediaImages: Map<string, HTMLImageElement>
): DocumentPage[] {
  const scale = 1.5;

  if (typeof document === 'undefined') {
    const stubSections = parsed.sections.length > 0 ? parsed.sections : [
      {
        pageWidthPt: parsed.pageWidthPt,
        pageHeightPt: parsed.pageHeightPt,
        marginLeftPt: parsed.marginLeftPt,
        marginRightPt: parsed.marginRightPt,
        marginTopPt: parsed.marginTopPt,
        marginBottomPt: parsed.marginBottomPt,
      },
    ];
    return stubSections.map((sect, idx) => ({
      index: idx,
      label: `Page ${idx + 1}`,
      width: Math.max(120, Math.round(sect.pageWidthPt * scale)),
      height: Math.max(120, Math.round(sect.pageHeightPt * scale)),
      physicalWidthPt: sect.pageWidthPt,
      physicalHeightPt: sect.pageHeightPt,
      isScanned: false,
      currentDataUrl: '',
      originalDataUrl: '',
      undoStack: [],
      redoStack: [],
      textCandidates: [],
      redactedRegions: [],
      nativeParagraphs: idx === 0 ? parsed.paragraphs : [],
      nativeTables: idx === 0 ? parsed.tables : [],
      removedStringsForVerification: [],
    }));
  }

  interface PageState {
    index: number;
    geom: DocxSectionGeometry;
    width: number;
    height: number;
    marginLeft: number;
    marginRight: number;
    topStart: number;
    bottomLimit: number;
    contentW: number;
    canvas: HTMLCanvasElement;
    ctx: CanvasRenderingContext2D;
    cursorY: number;
    textCandidates: TextCandidate[];
    nativeParagraphs: NativeParagraphElement[];
    nativeTables: NativeTableStructure[];
  }

  const builtPages: PageState[] = [];

  const startNewPage = (geom: DocxSectionGeometry): PageState => {
    const idx = builtPages.length;
    const width = Math.max(180, Math.round(geom.pageWidthPt * scale));
    const height = Math.max(180, Math.round(geom.pageHeightPt * scale));
    const marginLeft = Math.round(geom.marginLeftPt * scale);
    const marginRight = Math.round(geom.marginRightPt * scale);
    const headerReservePt = headerText || headerDrawings.length > 0 ? Math.max(36, geom.marginTopPt) : geom.marginTopPt;
    const footerReservePt = footerText ? Math.max(28, geom.marginBottomPt) : geom.marginBottomPt;
    const topStart = Math.round(headerReservePt * scale);
    const bottomLimit = Math.max(topStart + 60, height - Math.round(footerReservePt * scale));
    const contentW = Math.max(120, width - marginLeft - marginRight);

    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, width, height);

    if (geom.pageBorders) {
      const pb = geom.pageBorders;
      const pad = Math.round(18 * scale);
      if (pb.top) {
        ctx.strokeStyle = pb.top.color;
        ctx.lineWidth = pb.top.widthPx;
        ctx.beginPath();
        ctx.moveTo(pad, pad);
        ctx.lineTo(width - pad, pad);
        ctx.stroke();
      }
      if (pb.bottom) {
        ctx.strokeStyle = pb.bottom.color;
        ctx.lineWidth = pb.bottom.widthPx;
        ctx.beginPath();
        ctx.moveTo(pad, height - pad);
        ctx.lineTo(width - pad, height - pad);
        ctx.stroke();
      }
      if (pb.left) {
        ctx.strokeStyle = pb.left.color;
        ctx.lineWidth = pb.left.widthPx;
        ctx.beginPath();
        ctx.moveTo(pad, pad);
        ctx.lineTo(pad, height - pad);
        ctx.stroke();
      }
      if (pb.right) {
        ctx.strokeStyle = pb.right.color;
        ctx.lineWidth = pb.right.widthPx;
        ctx.beginPath();
        ctx.moveTo(width - pad, pad);
        ctx.lineTo(width - pad, height - pad);
        ctx.stroke();
      }
    }

    const tempCands: TextCandidate[] = [];
    for (const hd of headerDrawings) {
      const w = Math.min(contentW, Math.round(hd.widthPt * scale));
      const imgEl = hd.rId ? mediaImages.get(hd.rId) : undefined;
      const aspect =
        imgEl && imgEl.naturalWidth > 0
          ? imgEl.naturalHeight / imgEl.naturalWidth
          : hd.heightPt / Math.max(1, hd.widthPt);
      const h = Math.min(Math.round(38 * scale), Math.max(12, Math.round(w * aspect)));
      drawDocxDrawingItem(
        ctx,
        hd,
        hd.alignH === 'right' ? width - marginRight - w : marginLeft,
        Math.round(10 * scale),
        w,
        h,
        scale,
        mediaImages,
        idx,
        'docx-header',
        tempCands
      );
    }

    if (headerText) {
      ctx.fillStyle = '#64748B';
      ctx.font = `${Math.round(9 * scale)}px "Public Sans", sans-serif`;
      ctx.fillText(headerText, marginLeft, Math.round(28 * scale), contentW);
      ctx.strokeStyle = '#E2E8F0';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(marginLeft, Math.round(35 * scale));
      ctx.lineTo(width - marginRight, Math.round(35 * scale));
      ctx.stroke();
    }

    const st: PageState = {
      index: idx,
      geom,
      width,
      height,
      marginLeft,
      marginRight,
      topStart,
      bottomLimit,
      contentW,
      canvas,
      ctx,
      cursorY: topStart,
      textCandidates: tempCands,
      nativeParagraphs: [],
      nativeTables: [],
    };
    builtPages.push(st);
    return st;
  };

  let activeSectionIdx = 0;
  let curPage = startNewPage(parsed.sections[0] || {
    pageWidthPt: parsed.pageWidthPt,
    pageHeightPt: parsed.pageHeightPt,
    marginLeftPt: parsed.marginLeftPt,
    marginRightPt: parsed.marginRightPt,
    marginTopPt: parsed.marginTopPt,
    marginBottomPt: parsed.marginBottomPt,
  });

  for (let bIdx = 0; bIdx < parsed.flowBlocks.length; bIdx++) {
    const block = parsed.flowBlocks[bIdx];
    const hasMoreBlocks = bIdx < parsed.flowBlocks.length - 1;

    if (block.kind === 'paragraph') {
      const detail = block.detail;
      if (detail.pageBreakBefore && curPage.cursorY > curPage.topStart + 4) {
        curPage = startNewPage(parsed.sections[activeSectionIdx] || curPage.geom);
      }

      curPage.cursorY += Math.round(detail.spaceBeforePt * scale);
      const indentPx = Math.round(detail.indentLeftPt * scale);
      const firstLinePx = Math.round(detail.firstLineIndentPt * scale);
      const availW = Math.max(80, curPage.contentW - indentPx);
      const paraTopY = curPage.cursorY;

      const drawSingleDocxDrawing = (drw: DocxDrawingItem) => {
        const imgEl = drw.rId ? mediaImages.get(drw.rId) : undefined;
        let targetW = drw.exactZeroWidth ? 0 : drw.widthPt * scale;
        let targetH = drw.exactZeroHeight ? 0 : drw.heightPt * scale;
        if (!drw.anchored && targetW > availW) {
          const shrink = availW / Math.max(1, targetW);
          targetW = availW;
          targetH *= shrink;
        }
        if (drw.kind === 'image' && imgEl && imgEl.naturalWidth > 0 && targetW > 0) {
          targetH = targetW * (imgEl.naturalHeight / imgEl.naturalWidth);
        }

        if (drw.anchored && (drw.anchorYPt !== undefined || drw.anchorXPt !== undefined)) {
          const hOriginPx =
            drw.posHRelFrom === 'page'
              ? 0
              : drw.posHRelFrom === 'rightMargin'
                ? curPage.width - curPage.marginRight
                : curPage.marginLeft;
          const vOriginPx =
            drw.posVRelFrom === 'page'
              ? 0
              : drw.posVRelFrom === 'margin' || drw.posVRelFrom === 'topMargin'
                ? curPage.topStart
                : paraTopY;

          const drawX =
            drw.alignH === 'center'
              ? (curPage.width - targetW) / 2
              : drw.alignH === 'right'
                ? curPage.width - curPage.marginRight - targetW
                : drw.anchorXPt !== undefined
                  ? hOriginPx + drw.anchorXPt * scale
                  : curPage.marginLeft + indentPx;
          const drawY =
            drw.anchorYPt !== undefined ? vOriginPx + drw.anchorYPt * scale : paraTopY;

          drawDocxDrawingItem(
            curPage.ctx,
            drw,
            drawX,
            drawY,
            targetW,
            targetH,
            scale,
            mediaImages,
            curPage.index,
            detail.native.id,
            curPage.textCandidates
          );
          if (!curPage.nativeParagraphs.some((p) => p.id === detail.native.id)) {
            curPage.nativeParagraphs.push(detail.native);
          }
          return;
        }

        const flowH = Math.max(2, targetH);
        if (curPage.cursorY + flowH > curPage.bottomLimit && curPage.cursorY > curPage.topStart + 4) {
          curPage = startNewPage(parsed.sections[activeSectionIdx] || curPage.geom);
        }
        const drawX =
          (drw.alignH === 'center' || detail.native.align === 'center'
            ? curPage.marginLeft + indentPx + Math.max(0, (availW - targetW) / 2)
            : drw.alignH === 'right' || detail.native.align === 'right'
              ? curPage.width - curPage.marginRight - targetW
              : curPage.marginLeft + indentPx) + (drw.relOffsetXPt || 0) * scale;
        const drawY = curPage.cursorY + (drw.relOffsetYPt || 0) * scale;

        drawDocxDrawingItem(
          curPage.ctx,
          drw,
          drawX,
          drawY,
          targetW,
          targetH,
          scale,
          mediaImages,
          curPage.index,
          detail.native.id,
          curPage.textCandidates
        );
        if (!curPage.nativeParagraphs.some((p) => p.id === detail.native.id)) {
          curPage.nativeParagraphs.push(detail.native);
        }
        if (!drw.relOffsetYPt) {
          curPage.cursorY += Math.round(flowH) + 6;
        }
      };

      // Draw behind-text anchored shapes first, then inline/in-front drawings
      for (const drw of detail.drawings.filter((d) => d.anchored && d.behindDoc)) {
        drawSingleDocxDrawing(drw);
      }
      for (const drw of detail.drawings.filter((d) => !d.anchored || !d.behindDoc)) {
        drawSingleDocxDrawing(drw);
      }

      const outerOnlyText = detail.runs.map((r) => r.text).join('').trim();
      if (!outerOnlyText) {
        if (detail.borders?.bottom) {
          curPage.ctx.strokeStyle = detail.borders.bottom.color;
          curPage.ctx.lineWidth = detail.borders.bottom.widthPx;
          curPage.ctx.beginPath();
          curPage.ctx.moveTo(curPage.marginLeft + indentPx, curPage.cursorY + 3);
          curPage.ctx.lineTo(curPage.width - curPage.marginRight, curPage.cursorY + 3);
          curPage.ctx.stroke();
        }
        if (detail.drawings.filter((d) => !d.anchored).length === 0) {
          curPage.cursorY += Math.round((detail.native.fontSizePt || 11) * scale * 0.8);
        }
        if (!curPage.nativeParagraphs.some((p) => p.id === detail.native.id)) {
          curPage.nativeParagraphs.push(detail.native);
        }

        if (detail.sectionBreakAfter) {
          activeSectionIdx = Math.min(parsed.sections.length - 1, activeSectionIdx + 1);
          if (hasMoreBlocks && detail.sectionBreakAfter.breakType !== 'continuous') {
            curPage = startNewPage(parsed.sections[activeSectionIdx] || curPage.geom);
          }
        }
        continue;
      }

      const wrapped = wrapParagraphRuns(curPage.ctx, detail, scale, availW);
      let attachedToPage = false;

      for (let lineIdx = 0; lineIdx < wrapped.length; lineIdx++) {
        const item = wrapped[lineIdx];
        if (item.type === 'pageBreak') {
          curPage = startNewPage(parsed.sections[activeSectionIdx] || curPage.geom);
          attachedToPage = false;
          continue;
        }

        const line = item.line;
        const lineHeight = detail.lineSpacingExactPt
          ? Math.max(line.maxFontPx + 2, Math.round(detail.lineSpacingExactPt * scale))
          : Math.round(line.maxFontPx * (detail.lineSpacingMult ?? 1.24));
        if (curPage.cursorY + lineHeight > curPage.bottomLimit && curPage.cursorY > curPage.topStart + 4) {
          curPage = startNewPage(parsed.sections[activeSectionIdx] || curPage.geom);
          attachedToPage = false;
        }

        if (!attachedToPage) {
          if (!curPage.nativeParagraphs.some((p) => p.id === detail.native.id)) {
            curPage.nativeParagraphs.push(detail.native);
          }
          attachedToPage = true;
        }

        const lineIndent = lineIdx === 0 ? firstLinePx : 0;
        let drawX = curPage.marginLeft + indentPx + lineIndent;
        if (detail.native.align === 'center') {
          drawX = curPage.marginLeft + indentPx + Math.max(0, (availW - line.totalWidth) / 2);
        } else if (detail.native.align === 'right') {
          drawX = curPage.width - curPage.marginRight - line.totalWidth;
        }

        if (detail.bgColor) {
          curPage.ctx.fillStyle = detail.bgColor;
          curPage.ctx.fillRect(
            curPage.marginLeft + indentPx - 2,
            curPage.cursorY - line.maxFontPx,
            availW + 4,
            lineHeight
          );
        }

        let cursorX = drawX;
        const lineTextParts: string[] = [];
        for (const tok of line.tokens) {
          curPage.ctx.font = tok.font;
          const tw = curPage.ctx.measureText(tok.text).width;
          if (tok.highlightBg) {
            curPage.ctx.fillStyle = tok.highlightBg;
            curPage.ctx.fillRect(cursorX, curPage.cursorY - tok.fontSizePx, tw, tok.fontSizePx + 4);
          }
          curPage.ctx.fillStyle = tok.color;
          curPage.ctx.fillText(tok.text, cursorX, curPage.cursorY);
          if (tok.underline && !tok.isSpace) {
            curPage.ctx.strokeStyle = tok.color;
            curPage.ctx.lineWidth = 1;
            curPage.ctx.beginPath();
            curPage.ctx.moveTo(cursorX, curPage.cursorY + 2);
            curPage.ctx.lineTo(cursorX + tw, curPage.cursorY + 2);
            curPage.ctx.stroke();
          }
          if (tok.strike && !tok.isSpace) {
            curPage.ctx.strokeStyle = tok.color;
            curPage.ctx.lineWidth = 1;
            curPage.ctx.beginPath();
            curPage.ctx.moveTo(cursorX, curPage.cursorY - tok.fontSizePx * 0.32);
            curPage.ctx.lineTo(cursorX + tw, curPage.cursorY - tok.fontSizePx * 0.32);
            curPage.ctx.stroke();
          }
          cursorX += tw;
          lineTextParts.push(tok.text);
        }

        const fullLineText = lineTextParts.join('').trim();
        if (fullLineText) {
          curPage.textCandidates.push({
            id: `cand-${detail.native.id}-p${curPage.index}-${curPage.cursorY}`,
            pageIndex: curPage.index,
            text: fullLineText,
            confidence: 1.0,
            source: 'native_office',
            nativeElementId: detail.native.id,
            bbox: {
              x: Math.max(0, drawX - 2),
              y: Math.max(0, curPage.cursorY - line.maxFontPx),
              width: Math.min(curPage.contentW, line.totalWidth + 6),
              height: line.maxFontPx + 6,
            },
            selected: true,
          });
        }

        curPage.cursorY += lineHeight;
      }

      if (detail.borders) {
        const bBottomY = curPage.cursorY - 4;
        if (detail.borders.top) {
          curPage.ctx.strokeStyle = detail.borders.top.color;
          curPage.ctx.lineWidth = detail.borders.top.widthPx;
          curPage.ctx.beginPath();
          curPage.ctx.moveTo(curPage.marginLeft + indentPx, paraTopY - 6);
          curPage.ctx.lineTo(curPage.width - curPage.marginRight, paraTopY - 6);
          curPage.ctx.stroke();
        }
        if (detail.borders.bottom) {
          curPage.ctx.strokeStyle = detail.borders.bottom.color;
          curPage.ctx.lineWidth = detail.borders.bottom.widthPx;
          curPage.ctx.beginPath();
          curPage.ctx.moveTo(curPage.marginLeft + indentPx, bBottomY);
          curPage.ctx.lineTo(curPage.width - curPage.marginRight, bBottomY);
          curPage.ctx.stroke();
        }
      }

      curPage.cursorY += Math.round(detail.spaceAfterPt * scale);

      if (detail.sectionBreakAfter) {
        activeSectionIdx = Math.min(parsed.sections.length - 1, activeSectionIdx + 1);
        if (hasMoreBlocks && detail.sectionBreakAfter.breakType !== 'continuous') {
          curPage = startNewPage(parsed.sections[activeSectionIdx] || curPage.geom);
        }
      }
    } else if (block.kind === 'table') {
      const tblDetail = block.detail;
      const tbl = tblDetail.native;
      const numCols = Math.max(1, tbl.cols);
      const gridTotalPt = tblDetail.colWidthsPt.reduce((a, b) => a + b, 0);
      const contentWPt = curPage.contentW / scale;
      let colWidthsPx: number[];
      if (tblDetail.colWidthsPt.length === numCols && gridTotalPt > 0) {
        const targetTblWPt =
          gridTotalPt > contentWPt
            ? contentWPt
            : tblDetail.tblWidthPt && tblDetail.tblWidthPt <= contentWPt
              ? Math.max(gridTotalPt, tblDetail.tblWidthPt)
              : gridTotalPt;
        const ratio = targetTblWPt / gridTotalPt;
        colWidthsPx = tblDetail.colWidthsPt.map((w) => w * ratio * scale);
      } else {
        const targetPx = tblDetail.tblWidthPt
          ? Math.min(curPage.contentW, tblDetail.tblWidthPt * scale)
          : curPage.contentW;
        colWidthsPx = Array.from({ length: numCols }, () => targetPx / numCols);
      }

      const tableTotalPx = colWidthsPx.reduce((a, b) => a + b, 0);
      const tableLeftPx =
        tblDetail.align === 'center'
          ? curPage.marginLeft + Math.max(0, (curPage.contentW - tableTotalPx) / 2)
          : tblDetail.align === 'right'
            ? curPage.width - curPage.marginRight - tableTotalPx
            : curPage.marginLeft;

      const colX: number[] = [tableLeftPx];
      for (let c = 0; c < numCols; c++) {
        colX.push(colX[c] + colWidthsPx[c]);
      }

      const cellPadX = Math.round(5 * scale);
      const cellPadY = Math.round(4 * scale);

      const rowCells: Array<typeof tbl.cells> = Array.from({ length: tbl.rows }, () => []);
      for (const cell of tbl.cells) {
        if (cell.row >= 0 && cell.row < tbl.rows) {
          rowCells[cell.row].push(cell);
        }
      }

      const wrappedByCellKey = new Map<string, string[]>();
      const cellFontByKey = new Map<string, { px: number; bold: boolean; italic: boolean; color: string; align: 'left' | 'center' | 'right' }>();
      const rowHeights: number[] = Array.from({ length: tbl.rows }, (_, r) => {
        let maxHeightNeeded = Math.round(20 * scale);
        for (const cell of rowCells[r]) {
          const endCol = Math.min(numCols, cell.col + (cell.colSpan || 1));
          const cw = Math.max(18, (colX[endCol] ?? colX[numCols]) - (colX[cell.col] ?? tableLeftPx));
          const cellPs = tblDetail.cellParagraphs.get(`${cell.row}:${cell.col}`) || [];
          const firstRun = cellPs.find((p) => p.runs.length > 0)?.runs[0];
          const fontPt = firstRun?.fontSizePt || cellPs[0]?.native.fontSizePt || 10;
          const fPx = Math.max(7, Math.round(fontPt * scale));
          const fBold = firstRun ? firstRun.bold : Boolean(cellPs[0]?.native.bold) || (r === 0 && Boolean(cell.bgColor));
          const fItalic = firstRun ? firstRun.italic : false;
          const fColor = firstRun?.color || '#0F172A';
          const fAlign: 'left' | 'center' | 'right' =
            cellPs[0]?.native.align === 'center' || cellPs[0]?.native.align === 'right'
              ? cellPs[0].native.align
              : cell.align === 'center' || cell.align === 'right'
                ? cell.align
                : 'left';
          cellFontByKey.set(`${cell.row}:${cell.col}`, { px: fPx, bold: fBold, italic: fItalic, color: fColor, align: fAlign });

          curPage.ctx.font = `${fItalic ? 'italic ' : ''}${fBold ? '600 ' : '400 '}${fPx}px "Public Sans", sans-serif`;
          const lines = cell.text.trim()
            ? wrapPlainTextToLines(curPage.ctx, cell.text, cw - cellPadX * 2)
            : [];
          wrappedByCellKey.set(`${cell.row}:${cell.col}`, lines);
          const lineH = Math.round(fPx * 1.28);
          const needed = lines.length * lineH + cellPadY * 2;
          if (needed > maxHeightNeeded && (cell.rowSpan || 1) === 1) maxHeightNeeded = needed;
        }
        return maxHeightNeeded;
      });

      const tableStartPage = curPage;
      const tableStartY = curPage.cursorY;
      let lastDrawnBottom = tableStartY;

      for (let r = 0; r < tbl.rows; r++) {
        const rh = rowHeights[r];
        if (curPage.cursorY + rh > curPage.bottomLimit && curPage.cursorY > curPage.topStart + 4) {
          curPage = startNewPage(parsed.sections[activeSectionIdx] || curPage.geom);
        }
        if (!curPage.nativeTables.some((t) => t.id === tbl.id)) {
          curPage.nativeTables.push(tbl);
        }

        const ry = curPage.cursorY;
        for (const cell of rowCells[r]) {
          const cx = colX[cell.col] ?? tableLeftPx;
          const endCol = Math.min(numCols, cell.col + (cell.colSpan || 1));
          const cw = Math.max(12, (colX[endCol] ?? colX[numCols]) - cx);
          const spanRows = Math.min(tbl.rows - r, cell.rowSpan || 1);
          let ch = 0;
          for (let sr = 0; sr < spanRows; sr++) ch += rowHeights[r + sr] || rh;

          if (cell.bgColor) {
            curPage.ctx.fillStyle = cell.bgColor;
            curPage.ctx.fillRect(cx, ry, cw, ch);
          }

          const cBdr = tblDetail.cellBorders.get(`${cell.row}:${cell.col}`);
          if (cBdr) {
            if (cBdr.top) {
              curPage.ctx.strokeStyle = cBdr.top.color;
              curPage.ctx.lineWidth = cBdr.top.widthPx;
              curPage.ctx.beginPath();
              curPage.ctx.moveTo(cx, ry);
              curPage.ctx.lineTo(cx + cw, ry);
              curPage.ctx.stroke();
            }
            if (cBdr.bottom) {
              curPage.ctx.strokeStyle = cBdr.bottom.color;
              curPage.ctx.lineWidth = cBdr.bottom.widthPx;
              curPage.ctx.beginPath();
              curPage.ctx.moveTo(cx, ry + ch);
              curPage.ctx.lineTo(cx + cw, ry + ch);
              curPage.ctx.stroke();
            }
            if (cBdr.left) {
              curPage.ctx.strokeStyle = cBdr.left.color;
              curPage.ctx.lineWidth = cBdr.left.widthPx;
              curPage.ctx.beginPath();
              curPage.ctx.moveTo(cx, ry);
              curPage.ctx.lineTo(cx, ry + ch);
              curPage.ctx.stroke();
            }
            if (cBdr.right) {
              curPage.ctx.strokeStyle = cBdr.right.color;
              curPage.ctx.lineWidth = cBdr.right.widthPx;
              curPage.ctx.beginPath();
              curPage.ctx.moveTo(cx + cw, ry);
              curPage.ctx.lineTo(cx + cw, ry + ch);
              curPage.ctx.stroke();
            }
          } else if (cell.hasBorder !== false) {
            curPage.ctx.strokeStyle = '#334155';
            curPage.ctx.lineWidth = 1;
            curPage.ctx.strokeRect(cx, ry, cw, ch);
          }

          // Render any embedded images/shapes inside the table cell at exact proportions
          const cellPs = tblDetail.cellParagraphs.get(`${cell.row}:${cell.col}`) || [];
          let imgOffsetY = 0;
          for (const cp of cellPs) {
            for (const drw of cp.drawings) {
              const tw = Math.min(cw - cellPadX * 2, drw.widthPt * scale);
              const th = Math.min(ch - 6, drw.heightPt * scale);
              drawDocxDrawingItem(
                curPage.ctx,
                drw,
                cx + cellPadX,
                ry + cellPadY + imgOffsetY,
                tw,
                th,
                scale,
                mediaImages,
                curPage.index,
                `${tbl.id}:${cell.row}:${cell.col}`,
                curPage.textCandidates
              );
              imgOffsetY += th + 4;
            }
          }

          const lines = wrappedByCellKey.get(`${cell.row}:${cell.col}`) || [];
          if (lines.length > 0) {
            const cStyle = cellFontByKey.get(`${cell.row}:${cell.col}`) || {
              px: Math.round(10 * scale),
              bold: false,
              italic: false,
              color: '#0F172A',
              align: 'left' as const,
            };
            const cellLineH = Math.round(cStyle.px * 1.28);
            curPage.ctx.font = `${cStyle.italic ? 'italic ' : ''}${cStyle.bold ? '600 ' : '400 '}${cStyle.px}px "Public Sans", sans-serif`;
            curPage.ctx.fillStyle = cStyle.color;
            lines.forEach((ln, li) => {
              const tw = curPage.ctx.measureText(ln).width;
              let textX = cx + cellPadX;
              if (cStyle.align === 'center') textX = cx + Math.max(cellPadX, (cw - tw) / 2);
              else if (cStyle.align === 'right') textX = Math.max(cx + cellPadX, cx + cw - cellPadX - tw);
              const textBaselineY = ry + cellPadY + imgOffsetY + cStyle.px + li * cellLineH;
              if (textBaselineY <= ry + ch - 2) {
                curPage.ctx.fillText(ln, textX, textBaselineY);
              }
            });

            curPage.textCandidates.push({
              id: `cand-${tbl.id}-r${cell.row}-c${cell.col}`,
              pageIndex: curPage.index,
              text: cell.text,
              confidence: 1.0,
              source: 'native_office',
              nativeElementId: `${tbl.id}:${cell.row}:${cell.col}`,
              bbox: {
                x: cx + 2,
                y: ry + 2,
                width: Math.max(10, cw - 4),
                height: ch - 4,
              },
              selected: true,
            });
          }
        }

        curPage.cursorY += rh;
        lastDrawnBottom = curPage.cursorY;
      }

      if (curPage === tableStartPage) {
        tbl.bbox = {
          x: tableLeftPx,
          y: tableStartY,
          width: tableTotalPx,
          height: Math.max(16, lastDrawnBottom - tableStartY),
        };
      }
      curPage.cursorY += Math.round(10 * scale);
    }
  }

  const totalPages = builtPages.length;
  return builtPages.map((st) => {
    const labelText = footerText
      ? `${footerText}   ·   Page ${st.index + 1} of ${totalPages}`
      : `Page ${st.index + 1} of ${totalPages}`;
    st.ctx.strokeStyle = '#E2E8F0';
    st.ctx.lineWidth = 1;
    st.ctx.beginPath();
    st.ctx.moveTo(st.marginLeft, st.height - Math.round(34 * scale));
    st.ctx.lineTo(st.width - st.marginRight, st.height - Math.round(34 * scale));
    st.ctx.stroke();
    st.ctx.fillStyle = '#64748B';
    st.ctx.font = `${Math.round(8.5 * scale)}px "Public Sans", sans-serif`;
    st.ctx.fillText(labelText, st.marginLeft, st.height - Math.round(18 * scale), st.contentW);

    const dataUrl = st.canvas.toDataURL('image/png');
    return {
      index: st.index,
      label: `Page ${st.index + 1}`,
      width: st.width,
      height: st.height,
      physicalWidthPt: st.geom.pageWidthPt,
      physicalHeightPt: st.geom.pageHeightPt,
      isScanned: false,
      currentDataUrl: dataUrl,
      originalDataUrl: dataUrl,
      undoStack: [],
      redoStack: [],
      textCandidates: st.textCandidates,
      redactedRegions: [],
      nativeParagraphs: st.nativeParagraphs,
      nativeTables: st.nativeTables,
      removedStringsForVerification: [],
    };
  });
}

export async function importDocxDocument(
  fileName: string,
  bytes: Uint8Array
): Promise<DocumentSession> {
  const zip = await JSZip.loadAsync(bytes);
  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    throw new Error('Invalid DOCX archive: missing word/document.xml.');
  }

  const themeColors = await parseThemeColorScheme(zip, 'word/theme/theme1.xml');
  const docXml = await docFile.async('string');
  const stylesXml = zip.file('word/styles.xml')
    ? await zip.file('word/styles.xml')!.async('string')
    : null;
  const styleDefaults = parseStyleDefaults(stylesXml);

  const relsXml = zip.file('word/_rels/document.xml.rels')
    ? await zip.file('word/_rels/document.xml.rels')!.async('string')
    : null;
  const { mediaImages, chartsByRelId } = await decodeZipRelsResources(zip, relsXml, 'word', themeColors);
  const parsed = parseDocxDocumentXml(docXml, styleDefaults, themeColors, chartsByRelId);

  const headerFiles = Object.keys(zip.files).filter((f) => /^word\/header\d*\.xml$/.test(f));
  const footerFiles = Object.keys(zip.files).filter((f) => /^word\/footer\d*\.xml$/.test(f));
  const commentFiles = Object.keys(zip.files).filter((f) => /^word\/comments.*\.xml$/.test(f));
  const mediaFiles = Object.keys(zip.files).filter((f) => f.startsWith('word/media/'));

  let headerText = '';
  const headerDrawings: DocxDrawingItem[] = [];
  for (const hf of headerFiles) {
    const xml = await zip.file(hf)!.async('string');
    const d = new DOMParser().parseFromString(xml, 'application/xml');
    headerText += getElementsByLocalName(d, 't')
      .map((n) => n.textContent || '')
      .join('') + ' ';
    const hfName = hf.split('/').pop() || '';
    const hRels = zip.file(`word/_rels/${hfName}.rels`)
      ? await zip.file(`word/_rels/${hfName}.rels`)!.async('string')
      : null;
    if (hRels) {
      const { mediaImages: hImgs } = await decodeZipRelsResources(zip, hRels, 'word', themeColors);
      hImgs.forEach((img, rId) => mediaImages.set(`hdr_${hfName}_${rId}`, img));
      for (const blip of getElementsByLocalName(d, 'blip')) {
        const origId = getAttr(blip, 'embed') || getAttr(blip, 'link');
        if (origId && mediaImages.has(`hdr_${hfName}_${origId}`)) {
          headerDrawings.push({
            kind: 'image',
            rId: `hdr_${hfName}_${origId}`,
            widthPt: 60,
            heightPt: 24,
          });
        }
      }
    }
  }
  headerText = headerText.trim();

  let footerText = '';
  for (const ff of footerFiles) {
    const xml = await zip.file(ff)!.async('string');
    const d = new DOMParser().parseFromString(xml, 'application/xml');
    footerText += getElementsByLocalName(d, 't')
      .map((n) => n.textContent || '')
      .join('') + ' ';
  }
  footerText = footerText.trim();

  const hiddenFindings: HiddenArtifactFinding[] = [];
  if (commentFiles.length > 0) {
    hiddenFindings.push({
      id: 'docx-comments',
      type: 'comments',
      location: commentFiles.join(', '),
      description:
        'Document contains Word review comments. Purge removes all comment XML parts and markers.',
      severity: 'high',
      purged: false,
    });
  }
  if (parsed.hasTrackedChanges) {
    hiddenFindings.push({
      id: 'docx-revisions',
      type: 'tracked_changes',
      location: 'word/document.xml (w:ins / w:del)',
      description:
        'Tracked changes (insertions/deletions) detected. Deleted revisions may still contain original confidential text.',
      severity: 'high',
      purged: false,
    });
  }
  if (parsed.hasHiddenText) {
    hiddenFindings.push({
      id: 'docx-vanish',
      type: 'hidden_text',
      location: 'word/document.xml (w:vanish)',
      description:
        'Hidden text formatting (w:vanish) found. Purge permanently removes hidden text runs.',
      severity: 'high',
      purged: false,
    });
  }
  if (zip.file('docProps/core.xml') || zip.file('docProps/app.xml')) {
    hiddenFindings.push({
      id: 'docx-docprops',
      type: 'metadata',
      location: 'docProps/core.xml, docProps/app.xml',
      description:
        'Author, modifier, organization, and revision metadata present in document properties.',
      severity: 'medium',
      purged: false,
    });
  }
  if (mediaFiles.length > 0) {
    hiddenFindings.push({
      id: 'docx-media',
      type: 'embedded_media',
      location: `${mediaFiles.length} embedded file(s) in word/media/`,
      description:
        'Embedded images/logos are rendered and preserved by default unless manually redacted or flattened.',
      severity: 'low',
      purged: false,
    });
  }

  const pages = renderDocxPagesToCanvases(parsed, headerText, footerText, headerDrawings, mediaImages);

  return {
    id: crypto.randomUUID(),
    fileName,
    format: 'docx',
    category: 'docx',
    importedAt: Date.now(),
    updatedAt: Date.now(),
    pages,
    hiddenFindings,
    limitations: [
      'Native Word (.docx) processor: Renders all paginated pages, DrawingML & VML shapes, floating/inline textboxes, embedded images & header graphics, embedded charts, paragraph & page borders, vertical/horizontal merged tables, and wrapped rich-text runs.',
      `Document EMU/Twip scale reference active (${EMU_PER_TWIP} EMU/twip).`,
    ],
    originalBufferBase64: arrayBufferToBase64(bytes),
    purgeHiddenContentOnExport: true,
    pageCount: pages.length,
  };
}

export interface DocxRedactionPlan {
  redactedParagraphIds: Set<string>;
  redactedTableCellKeys: Set<string>;
  eraseAllText: boolean;
  purgeHiddenContent: boolean;
}

/**
 * Generates a genuinely sanitized .docx archive by removing selected <w:t> text nodes
 * and purging comments, tracked deletions, hidden text, and docProps metadata.
 */
export async function exportSanitizedDocx(
  originalBytes: Uint8Array,
  plan: DocxRedactionPlan
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(originalBytes);
  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const scrubTextRuns = (rootEl: XmlElement) => {
    const tNodes = getElementsByLocalName(rootEl, 't');
    for (const t of tNodes) {
      t.textContent = '';
    }
    const delTextNodes = getElementsByLocalName(rootEl, 'delText');
    for (const dt of delTextNodes) {
      dt.textContent = '';
    }
  };

  const docXmlFile = zip.file('word/document.xml');
  if (docXmlFile) {
    const xmlStr = await docXmlFile.async('string');
    const doc = parser.parseFromString(xmlStr, 'application/xml');
    const body = getElementsByLocalName(doc, 'body')[0];

    if (body) {
      let pSeq = 0;
      let tSeq = 0;
      collectBodyNodes(
        body,
        (el) => {
          const pId = `docx-p-${pSeq++}`;
          if (plan.eraseAllText || plan.redactedParagraphIds.has(pId)) {
            scrubTextRuns(el);
          }
        },
        (el) => {
          const tId = `docx-tbl-${tSeq++}`;
          const trs = getDirectChildrenByLocalName(el, 'tr');
          trs.forEach((tr, rIdx) => {
            const tcs = getDirectChildrenByLocalName(tr, 'tc');
            let colCursor = 0;
            tcs.forEach((tc) => {
              const tcPr = getDirectChildrenByLocalName(tc, 'tcPr')[0];
              const gridSpanEl = tcPr ? getElementsByLocalName(tcPr, 'gridSpan')[0] : null;
              const colSpan = gridSpanEl ? Number(getAttr(gridSpanEl, 'val')) || 1 : 1;
              const cellKey = `${tId}:${rIdx}:${colCursor}`;
              if (plan.eraseAllText || plan.redactedTableCellKeys.has(cellKey)) {
                scrubTextRuns(tc);
              }
              colCursor += colSpan;
            });
          });
        }
      );

      if (plan.purgeHiddenContent) {
        for (const delEl of getElementsByLocalName(doc, 'del')) {
          delEl.parentNode?.removeChild(delEl);
        }
        for (const vanishEl of getElementsByLocalName(doc, 'vanish')) {
          const run = vanishEl.parentNode?.parentNode as XmlElement | null;
          if (run && (run.localName === 'r' || run.tagName.endsWith(':r'))) {
            scrubTextRuns(run);
          }
        }
        for (const tag of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
          for (const el of getElementsByLocalName(doc, tag)) {
            el.parentNode?.removeChild(el);
          }
        }
      }
    }

    zip.file('word/document.xml', serializer.serializeToString(doc));
  }

  if (plan.eraseAllText) {
    const hfFiles = Object.keys(zip.files).filter((f) => /^word\/(header|footer)\d*\.xml$/.test(f));
    for (const f of hfFiles) {
      const xml = await zip.file(f)!.async('string');
      const d = parser.parseFromString(xml, 'application/xml');
      if (d.documentElement) {
        scrubTextRuns(d.documentElement);
      }
      zip.file(f, serializer.serializeToString(d));
    }
  }

  if (plan.purgeHiddenContent) {
    for (const path of Object.keys(zip.files)) {
      if (/^word\/comments.*\.xml$/.test(path)) {
        zip.remove(path);
      }
    }
    for (const propPath of ['docProps/core.xml', 'docProps/app.xml']) {
      const f = zip.file(propPath);
      if (f) {
        const xml = await f.async('string');
        const d = parser.parseFromString(xml, 'application/xml');
        for (const tag of [
          'creator',
          'lastModifiedBy',
          'title',
          'subject',
          'description',
          'keywords',
          'Company',
          'Manager',
        ]) {
          for (const el of getElementsByLocalName(d, tag)) {
            el.textContent = '';
          }
        }
        zip.file(propPath, serializer.serializeToString(d));
      }
    }
  }

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
