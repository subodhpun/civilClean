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
  NativeSlideShape,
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

const EMU_PER_PT = 12700; // 914400 / 72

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

function getDirectChildrenByLocal(parent: XmlElement, localName: string): XmlElement[] {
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

interface PtBox {
  xPt: number;
  yPt: number;
  widthPt: number;
  heightPt: number;
  exactZeroW?: boolean;
  exactZeroH?: boolean;
}

interface GroupFrame {
  oxPt: number;
  oyPt: number;
  ewPt: number;
  ehPt: number;
  coxPt: number;
  coyPt: number;
  sx: number;
  sy: number;
  rotDeg: number;
  flipH: boolean;
  flipV: boolean;
}

interface BodyProps {
  lInsPt: number;
  rInsPt: number;
  tInsPt: number;
  bInsPt: number;
  anchorV: 't' | 'ctr' | 'b';
}

interface LevelStyleRule {
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  align?: NativeParagraphElement['align'];
  marLPt?: number;
  bulletChar?: string;
  buAutoNum?: boolean;
  buNone?: boolean;
}

interface PlaceholderTemplate {
  ptBox?: PtBox;
  rotDeg?: number;
  flipH?: boolean;
  flipV?: boolean;
  spPrStyle?: ShapeRenderStyle;
  styleFallback?: ShapeRenderStyle;
  bodyPr?: BodyProps;
  lvlStyles: Record<number, LevelStyleRule>;
}

interface PlaceholderMaps {
  byKey: Map<string, PlaceholderTemplate>;
  titleStyle: Record<number, LevelStyleRule>;
  bodyStyle: Record<number, LevelStyleRule>;
  otherStyle: Record<number, LevelStyleRule>;
}

function parseBodyPr(txBody: XmlElement | undefined, fallback?: BodyProps): BodyProps {
  const base: BodyProps = fallback || {
    lInsPt: 7.2,
    rInsPt: 7.2,
    tInsPt: 3.6,
    bInsPt: 3.6,
    anchorV: 't',
  };
  if (!txBody) return base;
  const bp = getDirectChildrenByLocal(txBody, 'bodyPr')[0];
  if (!bp) return base;

  const parseIns = (attr: string | null, fb: number) =>
    attr !== null && attr !== '' && Number.isFinite(Number(attr)) ? Number(attr) / EMU_PER_PT : fb;

  const anchorAttr = bp.getAttribute('anchor');
  const anchorV: BodyProps['anchorV'] =
    anchorAttr === 'ctr' || anchorAttr === 'b' || anchorAttr === 't' ? anchorAttr : base.anchorV;

  return {
    lInsPt: parseIns(bp.getAttribute('lIns'), base.lInsPt),
    rInsPt: parseIns(bp.getAttribute('rIns'), base.rInsPt),
    tInsPt: parseIns(bp.getAttribute('tIns'), base.tInsPt),
    bInsPt: parseIns(bp.getAttribute('bIns'), base.bInsPt),
    anchorV,
  };
}

function applyGroupFramesToBoxAndStyle(
  ptBox: PtBox,
  rotDeg: number,
  flipH: boolean,
  flipV: boolean,
  frames: GroupFrame[]
): { ptBox: PtBox; rotDeg: number; flipH: boolean; flipV: boolean } {
  let bx = ptBox.xPt;
  let by = ptBox.yPt;
  let bw = ptBox.widthPt;
  let bh = ptBox.heightPt;
  let curRot = rotDeg;
  let curFlipH = flipH;
  let curFlipV = flipV;

  for (let i = frames.length - 1; i >= 0; i--) {
    const f = frames[i];
    const gx = f.oxPt + (bx - f.coxPt) * f.sx;
    const gy = f.oyPt + (by - f.coyPt) * f.sy;
    const gw = bw * f.sx;
    const gh = bh * f.sy;

    if (f.rotDeg || f.flipH || f.flipV) {
      const grpCx = f.oxPt + f.ewPt / 2;
      const grpCy = f.oyPt + f.ehPt / 2;
      const cx = gx + gw / 2;
      const cy = gy + gh / 2;
      const dx = f.flipH ? -(cx - grpCx) : cx - grpCx;
      const dy = f.flipV ? -(cy - grpCy) : cy - grpCy;
      const rad = (f.rotDeg * Math.PI) / 180;
      const cos = Math.cos(rad);
      const sin = Math.sin(rad);
      const rcx = grpCx + dx * cos - dy * sin;
      const rcy = grpCy + dx * sin + dy * cos;
      bx = rcx - gw / 2;
      by = rcy - gh / 2;
      if (f.flipH !== f.flipV) curRot = -curRot;
      curRot += f.rotDeg;
      if (f.flipH) curFlipH = !curFlipH;
      if (f.flipV) curFlipV = !curFlipV;
    } else {
      bx = gx;
      by = gy;
    }
    bw = gw;
    bh = gh;
  }

  return {
    ptBox: {
      xPt: bx,
      yPt: by,
      widthPt: Math.abs(bw),
      heightPt: Math.abs(bh),
      exactZeroW: ptBox.exactZeroW,
      exactZeroH: ptBox.exactZeroH,
    },
    rotDeg: curRot,
    flipH: curFlipH,
    flipV: curFlipV,
  };
}

function parseShapePtBox(
  spEl: XmlElement,
  frames: GroupFrame[],
  placeholderPtBox?: PtBox
): { ptBox: PtBox; hasOwnXfrm: boolean } {
  const spPr = getDirectChildrenByLocal(spEl, 'spPr')[0] || spEl;
  const xfrm = getDirectChildrenByLocal(spPr, 'xfrm')[0] || getElementsByLocal(spEl, 'xfrm')[0];
  const off = xfrm ? getDirectChildrenByLocal(xfrm, 'off')[0] || getElementsByLocal(xfrm, 'off')[0] : undefined;
  const ext = xfrm ? getDirectChildrenByLocal(xfrm, 'ext')[0] || getElementsByLocal(xfrm, 'ext')[0] : undefined;

  if (!xfrm || (!off && !ext)) {
    if (placeholderPtBox) {
      return { ptBox: { ...placeholderPtBox }, hasOwnXfrm: false };
    }
    const base: PtBox = { xPt: 30, yPt: 30, widthPt: 240, heightPt: 60 };
    if (frames.length > 0) {
      return {
        ptBox: applyGroupFramesToBoxAndStyle(base, 0, false, false, frames).ptBox,
        hasOwnXfrm: false,
      };
    }
    return { ptBox: base, hasOwnXfrm: false };
  }

  const rawCx = ext?.getAttribute('cx');
  const rawCy = ext?.getAttribute('cy');
  const xPt = off ? Number(off.getAttribute('x') || 0) / EMU_PER_PT : 30;
  const yPt = off ? Number(off.getAttribute('y') || 0) / EMU_PER_PT : 30;
  const exactZeroW = rawCx !== null && rawCx !== '' && Number(rawCx) === 0;
  const exactZeroH = rawCy !== null && rawCy !== '' && Number(rawCy) === 0;
  const widthPt = exactZeroW ? 0 : ext ? Number(ext.getAttribute('cx') || 2400000) / EMU_PER_PT : 210;
  const heightPt = exactZeroH ? 0 : ext ? Number(ext.getAttribute('cy') || 600000) / EMU_PER_PT : 45;

  const base: PtBox = {
    xPt,
    yPt,
    widthPt: Math.abs(widthPt),
    heightPt: Math.abs(heightPt),
    exactZeroW,
    exactZeroH,
  };
  if (frames.length > 0) {
    return {
      ptBox: applyGroupFramesToBoxAndStyle(base, 0, false, false, frames).ptBox,
      hasOwnXfrm: true,
    };
  }
  return { ptBox: base, hasOwnXfrm: true };
}

function extractStyleRefsFromSp(
  el: XmlElement,
  themeColors: Record<string, string>
): { fillColor?: string; strokeColor?: string; fontColor?: string } {
  const styleEl = getDirectChildrenByLocal(el, 'style')[0];
  if (!styleEl) return {};
  const fillRef = getDirectChildrenByLocal(styleEl, 'fillRef')[0];
  const lnRef = getDirectChildrenByLocal(styleEl, 'lnRef')[0];
  const fontRef = getDirectChildrenByLocal(styleEl, 'fontRef')[0];

  const fillIdx = Number(fillRef?.getAttribute('idx') ?? 0);
  const lnIdx = Number(lnRef?.getAttribute('idx') ?? 0);

  return {
    fillColor: fillRef && fillIdx > 0 ? extractColorFromElement(fillRef, themeColors) : undefined,
    strokeColor: lnRef && lnIdx > 0 ? extractColorFromElement(lnRef, themeColors) : undefined,
    fontColor: fontRef ? extractColorFromElement(fontRef, themeColors) : undefined,
  };
}

interface SlideRunSpec {
  text: string;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  color: string;
}

interface SlideParagraphRenderSpec {
  native: NativeParagraphElement;
  runs: SlideRunSpec[];
  bulletPrefix?: string;
  marginLeftPt: number;
  lineSpacingMult: number;
  spaceBeforePt: number;
  spaceAfterPt: number;
}

interface ExtendedSlideShape extends NativeSlideShape {
  ptBox: PtBox;
  renderParagraphs?: SlideParagraphRenderSpec[];
  bodyPr?: BodyProps;
  imageRelId?: string;
  imagePartPath?: string;
  shapeStyle?: ShapeRenderStyle;
  chartSpec?: ParsedChartSpec;
  isConnector?: boolean;
  fromMasterOrLayout?: boolean;
  tableColWidthsPt?: number[];
  tableRowHeightsPt?: number[];
  tableCellStyles?: Array<{
    row: number;
    col: number;
    fontSizePt: number;
    bold: boolean;
    align: 'left' | 'center' | 'right';
    anchorV: 't' | 'ctr' | 'b';
    textColor?: string;
  }>;
}

function wrapSlideParagraphRuns(
  ctx: CanvasRenderingContext2D,
  item: SlideParagraphRenderSpec,
  pxPerPt: number,
  maxWidth: number
): Array<{
  tokens: Array<{ text: string; font: string; color: string; underline: boolean; fontPx: number; isSpace: boolean }>;
  totalWidth: number;
  maxFontPx: number;
}> {
  const runs = item.runs.length > 0
    ? item.runs
    : item.native.text
      ? [{ text: item.native.text, fontSizePt: item.native.fontSizePt || 14, bold: Boolean(item.native.bold), italic: false, underline: false, color: '#0F172A' }]
      : [];

  const lines: Array<{
    tokens: Array<{ text: string; font: string; color: string; underline: boolean; fontPx: number; isSpace: boolean }>;
    totalWidth: number;
    maxFontPx: number;
  }> = [];

  let curTokens: Array<{ text: string; font: string; color: string; underline: boolean; fontPx: number; isSpace: boolean }> = [];
  let curW = 0;
  const defaultFontPx = Math.max(4, Number(((item.native.fontSizePt || 14) * pxPerPt).toFixed(2)));
  let curMaxFont = defaultFontPx;

  if (item.bulletPrefix && runs.length > 0) {
    const bPx = Math.max(4, Number((runs[0].fontSizePt * pxPerPt).toFixed(2)));
    const bFont = `600 ${bPx}px "Public Sans", sans-serif`;
    ctx.font = bFont;
    const bTxt = `${item.bulletPrefix} `;
    const bw = ctx.measureText(bTxt).width;
    curTokens.push({ text: bTxt, font: bFont, color: runs[0].color, underline: false, fontPx: bPx, isSpace: false });
    curW += bw;
  }

  const flush = () => {
    while (curTokens.length > 0 && curTokens[curTokens.length - 1].isSpace) {
      const popped = curTokens.pop()!;
      ctx.font = popped.font;
      curW -= ctx.measureText(popped.text).width;
    }
    lines.push({ tokens: curTokens, totalWidth: Math.max(0, curW), maxFontPx: curMaxFont });
    curTokens = [];
    curW = 0;
    curMaxFont = defaultFontPx;
  };

  for (const run of runs) {
    const fontPx = Math.max(4, Number((run.fontSizePt * pxPerPt).toFixed(2)));
    const fontStr = `${run.italic ? 'italic ' : ''}${run.bold ? '600' : '400'} ${fontPx}px "Public Sans", sans-serif`;
    ctx.font = fontStr;
    const parts = run.text.split(/(\n|[ \t]+)/);

    for (const part of parts) {
      if (!part) continue;
      if (part === '\n') {
        flush();
        continue;
      }
      const isSpace = /^[ \t]+$/.test(part);
      if (isSpace && curTokens.length === 0) continue;

      let pw = ctx.measureText(part).width;
      if (!isSpace && curW + pw > maxWidth && curTokens.length > 0) {
        flush();
        ctx.font = fontStr;
      }
      if (!isSpace && pw > maxWidth && maxWidth > 20) {
        let slice = '';
        for (const ch of part) {
          if (ctx.measureText(slice + ch).width > maxWidth && slice) {
            const sw = ctx.measureText(slice).width;
            curTokens.push({ text: slice, font: fontStr, color: run.color, underline: run.underline, fontPx, isSpace: false });
            curW += sw;
            curMaxFont = Math.max(curMaxFont, fontPx);
            flush();
            ctx.font = fontStr;
            slice = ch;
          } else {
            slice += ch;
          }
        }
        if (slice) {
          pw = ctx.measureText(slice).width;
          curTokens.push({ text: slice, font: fontStr, color: run.color, underline: run.underline, fontPx, isSpace: false });
          curW += pw;
          curMaxFont = Math.max(curMaxFont, fontPx);
        }
        continue;
      }

      curTokens.push({ text: part, font: fontStr, color: run.color, underline: run.underline, fontPx, isSpace });
      curW += pw;
      curMaxFont = Math.max(curMaxFont, fontPx);
    }
  }

  if (curTokens.length > 0) flush();
  return lines;
}

function wrapTextLines(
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

interface PartRelsInfo {
  imagesByRelId: Map<string, string>; // rId -> resolved zip path
  chartsByRelId: Map<string, ParsedChartSpec>;
  layoutPath?: string;
  masterPath?: string;
}

async function resolvePartRels(
  zip: JSZip,
  partPath: string,
  themeColors: Record<string, string>
): Promise<PartRelsInfo> {
  const info: PartRelsInfo = {
    imagesByRelId: new Map(),
    chartsByRelId: new Map(),
  };
  const lastSlash = partPath.lastIndexOf('/');
  const dir = lastSlash >= 0 ? partPath.slice(0, lastSlash) : '';
  const name = lastSlash >= 0 ? partPath.slice(lastSlash + 1) : partPath;
  const relsPath = dir ? `${dir}/_rels/${name}.rels` : `_rels/${name}.rels`;
  const relsFile = zip.file(relsPath);
  if (!relsFile) return info;

  try {
    const relsDoc = new DOMParser().parseFromString(await relsFile.async('string'), 'application/xml');
    for (const rel of getElementsByLocal(relsDoc, 'Relationship')) {
      const id = rel.getAttribute('Id') || '';
      const type = rel.getAttribute('Type') || '';
      const target = rel.getAttribute('Target') || '';
      if (!id || !target) continue;
      const resolved = resolveOoxmlTargetPath(dir, target);

      if (type.includes('/slideLayout') || /slideLayout\d+\.xml$/i.test(resolved)) {
        info.layoutPath = resolved;
      } else if (type.includes('/slideMaster') || /slideMaster\d+\.xml$/i.test(resolved)) {
        info.masterPath = resolved;
      } else if (/\.(png|jpe?g|gif|webp|bmp|svg)$/i.test(resolved)) {
        info.imagesByRelId.set(id, resolved);
      } else if (type.includes('/chart') || /charts\/chart\d+\.xml$/i.test(resolved)) {
        const cf = zip.file(resolved);
        if (cf) {
          const spec = parseOoxmlChartXml(await cf.async('string'), themeColors);
          if (spec) info.chartsByRelId.set(id, spec);
        }
      }
    }
  } catch {
    // Non-fatal
  }
  return info;
}

async function loadZipImageCache(
  zip: JSZip,
  paths: Iterable<string>
): Promise<Map<string, HTMLImageElement>> {
  const cache = new Map<string, HTMLImageElement>();
  if (typeof document === 'undefined' || typeof Image === 'undefined') return cache;

  for (const resolved of new Set(paths)) {
    const zipFile = zip.file(resolved);
    if (!zipFile || !/\.(png|jpe?g|gif|webp|bmp|svg)$/i.test(resolved)) continue;
    try {
      const buf = await zipFile.async('uint8array');
      const blob = new Blob([new Uint8Array(buf)], { type: getMimeFromPath(resolved) });
      const url = URL.createObjectURL(blob);
      try {
        const img = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.onload = () => resolve(el);
          el.onerror = () => reject(new Error('Slide image load failed'));
          el.src = url;
        });
        cache.set(resolved, img);
      } finally {
        URL.revokeObjectURL(url);
      }
    } catch {
      // Skip unsupported vector binary gracefully
    }
  }
  return cache;
}

function renderSlideToCanvas(
  slideIdx: number,
  slideWidthPt: number,
  slideHeightPt: number,
  bgColor: string,
  bgGradient: ShapeRenderStyle['gradientStops'],
  bgGradAngle: number | undefined,
  shapes: ExtendedSlideShape[],
  imageCache: Map<string, HTMLImageElement>
): { dataUrl: string; width: number; height: number; textCandidates: TextCandidate[]; pxPerPt: number } {
  const safeWPt = Math.max(100, slideWidthPt);
  const safeHPt = Math.max(100, slideHeightPt);
  const maxDimPt = Math.max(safeWPt, safeHPt);
  const minDimPt = Math.min(safeWPt, safeHPt);
  let pxPerPt = 2.0; // crisp 144 DPI 1:1 point scale
  if (maxDimPt * pxPerPt > 2200) pxPerPt = 2200 / maxDimPt;
  if (minDimPt * pxPerPt < 360) pxPerPt = Math.min(3.0, 360 / minDimPt);

  const width = Math.max(240, Math.round(safeWPt * pxPerPt));
  const height = Math.max(240, Math.round(safeHPt * pxPerPt));
  const textCandidates: TextCandidate[] = [];

  for (const sh of shapes) {
    sh.bbox = {
      x: Math.round(sh.ptBox.xPt * pxPerPt),
      y: Math.round(sh.ptBox.yPt * pxPerPt),
      width: Math.max(sh.ptBox.exactZeroW ? 0 : 1, Math.round(sh.ptBox.widthPt * pxPerPt)),
      height: Math.max(sh.ptBox.exactZeroH ? 0 : 1, Math.round(sh.ptBox.heightPt * pxPerPt)),
    };
  }

  if (typeof document === 'undefined') {
    return { dataUrl: '', width, height, textCandidates, pxPerPt };
  }

  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d');
  if (!ctx) return { dataUrl: '', width, height, textCandidates, pxPerPt };

  if (bgGradient && bgGradient.length >= 2) {
    const ang = ((bgGradAngle ?? 90) * Math.PI) / 180;
    const dx = Math.cos(ang) * (width / 2);
    const dy = Math.sin(ang) * (height / 2);
    const g = ctx.createLinearGradient(width / 2 - dx, height / 2 - dy, width / 2 + dx, height / 2 + dy);
    for (const s of bgGradient) g.addColorStop(s.pos, s.color);
    ctx.fillStyle = g;
    ctx.fillRect(0, 0, width, height);
  } else {
    ctx.fillStyle = bgColor || '#FFFFFF';
    ctx.fillRect(0, 0, width, height);
  }

  for (const sh of shapes) {
    const bx = sh.ptBox.xPt * pxPerPt;
    const by = sh.ptBox.yPt * pxPerPt;
    const bwRaw = sh.ptBox.exactZeroW ? 0 : sh.ptBox.widthPt * pxPerPt;
    const bhRaw = sh.ptBox.exactZeroH ? 0 : sh.ptBox.heightPt * pxPerPt;
    const bw = sh.isConnector || sh.shapeStyle?.prst === 'line' ? bwRaw : Math.max(1, bwRaw);
    const bh = sh.isConnector || sh.shapeStyle?.prst === 'line' ? bhRaw : Math.max(1, bhRaw);

    if (sh.kind === 'image') {
      const imgEl = sh.imagePartPath ? imageCache.get(sh.imagePartPath) : undefined;
      if (imgEl) {
        ctx.save();
        if (sh.shapeStyle?.rotDeg || sh.shapeStyle?.flipH || sh.shapeStyle?.flipV) {
          ctx.translate(bx + bw / 2, by + bh / 2);
          if (sh.shapeStyle.rotDeg) ctx.rotate((sh.shapeStyle.rotDeg * Math.PI) / 180);
          if (sh.shapeStyle.flipH || sh.shapeStyle.flipV) {
            ctx.scale(sh.shapeStyle.flipH ? -1 : 1, sh.shapeStyle.flipV ? -1 : 1);
          }
          ctx.translate(-(bx + bw / 2), -(by + bh / 2));
        }
        ctx.drawImage(imgEl, bx, by, bw, bh);
        ctx.restore();
      } else {
        ctx.fillStyle = '#F1F5F9';
        ctx.fillRect(bx, by, bw, bh);
        ctx.strokeStyle = '#CBD5E1';
        ctx.strokeRect(bx, by, bw, bh);
      }
      continue;
    }

    if (sh.chartSpec) {
      drawChartOnCanvas(ctx, sh.chartSpec, bx, by, bw, bh);
      continue;
    }

    // Native PowerPoint Table rendering with exact gridCol widths & tr heights
    if (sh.kind === 'table' && sh.table) {
      const tbl = sh.table;
      const numCols = Math.max(1, tbl.cols);
      const numRows = Math.max(1, tbl.rows);

      const colWidthsPx =
        sh.tableColWidthsPt && sh.tableColWidthsPt.length === numCols
          ? (() => {
              const sum = sh.tableColWidthsPt.reduce((a, b) => a + b, 0);
              const factor = sum > 0 ? bw / sum : pxPerPt;
              return sh.tableColWidthsPt.map((cw) => cw * factor);
            })()
          : Array.from({ length: numCols }, () => bw / numCols);

      const colX: number[] = [bx];
      for (let c = 0; c < numCols; c++) colX.push(colX[c] + colWidthsPx[c]);

      const cellPadX = Math.max(3, 5 * pxPerPt);
      const cellPadY = Math.max(2, 3 * pxPerPt);

      const styleByKey = new Map<
        string,
        NonNullable<ExtendedSlideShape['tableCellStyles']>[number]
      >();
      if (sh.tableCellStyles) {
        for (const st of sh.tableCellStyles) styleByKey.set(`${st.row}:${st.col}`, st);
      }

      const rowCells: Array<typeof tbl.cells> = Array.from({ length: numRows }, () => []);
      for (const c of tbl.cells) {
        if (c.row >= 0 && c.row < numRows) rowCells[c.row].push(c);
      }

      const wrappedMap = new Map<string, string[]>();
      const rawHeights = Array.from({ length: numRows }, (_, r) => {
        const minXmlH =
          sh.tableRowHeightsPt && sh.tableRowHeightsPt[r]
            ? sh.tableRowHeightsPt[r] * pxPerPt
            : bh / numRows;
        let maxContentH = minXmlH;
        for (const c of rowCells[r]) {
          const st = styleByKey.get(`${c.row}:${c.col}`);
          const fPx = Math.max(6, (st?.fontSizePt || 11) * pxPerPt);
          const lineH = fPx * 1.24;
          ctx.font = `${st?.bold || r === 0 ? '600' : '400'} ${fPx}px "Public Sans", sans-serif`;
          const endCol = Math.min(numCols, c.col + (c.colSpan || 1));
          const cellW = Math.max(12, (colX[endCol] ?? colX[numCols]) - (colX[c.col] ?? bx));
          const lines = c.text.trim() ? wrapTextLines(ctx, c.text, Math.max(8, cellW - cellPadX * 2)) : [];
          wrappedMap.set(`${c.row}:${c.col}`, lines);
          const needH = lines.length * lineH + cellPadY * 2;
          if (needH > maxContentH) maxContentH = needH;
        }
        return maxContentH;
      });

      let curY = by;
      for (let r = 0; r < numRows; r++) {
        const rh = rawHeights[r];
        for (const c of rowCells[r]) {
          const cx = colX[c.col] ?? bx;
          const endCol = Math.min(numCols, c.col + (c.colSpan || 1));
          const cellW = Math.max(4, (colX[endCol] ?? colX[numCols]) - cx);
          if (c.bgColor) {
            ctx.fillStyle = c.bgColor;
            ctx.fillRect(cx, curY, cellW, rh);
          }
          ctx.strokeStyle = '#64748B';
          ctx.lineWidth = Math.max(0.75, 0.75 * pxPerPt);
          ctx.strokeRect(cx, curY, cellW, rh);

          const lines = wrappedMap.get(`${c.row}:${c.col}`) || [];
          if (lines.length > 0) {
            const st = styleByKey.get(`${c.row}:${c.col}`);
            const fPx = Math.max(6, (st?.fontSizePt || 11) * pxPerPt);
            const lineH = fPx * 1.24;
            ctx.fillStyle = st?.textColor || '#0F172A';
            ctx.font = `${st?.bold || r === 0 ? '600' : '400'} ${fPx}px "Public Sans", sans-serif`;
            const totalTextH = lines.length * lineH;
            let textStartY = curY + cellPadY;
            if (st?.anchorV === 'ctr') {
              textStartY = curY + Math.max(cellPadY, (rh - totalTextH) / 2);
            } else if (st?.anchorV === 'b') {
              textStartY = curY + Math.max(cellPadY, rh - cellPadY - totalTextH);
            }
            const algn = st?.align || c.align || 'left';
            lines.forEach((ln, li) => {
              const lw = ctx.measureText(ln).width;
              let tx = cx + cellPadX;
              if (algn === 'center') tx = cx + Math.max(cellPadX, (cellW - lw) / 2);
              else if (algn === 'right') tx = Math.max(cx + cellPadX, cx + cellW - cellPadX - lw);
              ctx.fillText(ln, tx, textStartY + fPx * 0.92 + li * lineH);
            });
          }
        }
        curY += rh;
      }

      const tblText = tbl.cells
        .map((c) => c.text.trim())
        .filter(Boolean)
        .join(' ');
      if (tblText && !sh.fromMasterOrLayout) {
        textCandidates.push({
          id: `pptx-s${slideIdx}-${sh.id}`,
          pageIndex: slideIdx,
          text: tblText,
          confidence: 1.0,
          source: 'native_office',
          nativeElementId: `${slideIdx}:${sh.id}`,
          bbox: {
            x: Math.round(bx),
            y: Math.round(by),
            width: Math.max(4, Math.round(bw)),
            height: Math.max(4, Math.round(Math.max(bh, curY - by))),
          },
          selected: true,
        });
      }
      continue;
    }

    // Draw actual preset or custom geometry (connectors, arrows, tilted lines, circles, callouts, etc.)
    const style: ShapeRenderStyle = sh.shapeStyle || {
      prst: sh.isConnector ? 'line' : 'rect',
      fillColor: sh.fillColor,
      strokeColor: sh.strokeColor,
    };
    const hasVisualBox = Boolean(
      style.fillColor || style.gradientStops || style.strokeColor || style.customPaths?.length || sh.isConnector
    );
    if (hasVisualBox) {
      const strokePx =
        style.strokeWidthPt !== undefined
          ? Math.max(0.75, style.strokeWidthPt * pxPerPt)
          : style.strokeWidthPx !== undefined
            ? style.strokeWidthPx * (pxPerPt / (96 / 72))
            : Math.max(1, pxPerPt);
      drawVectorShapeOnCanvas(
        ctx,
        bx,
        by,
        bw,
        bh,
        {
          ...style,
          strokeWidthPx: strokePx,
        }
      );
    }

    if (sh.paragraphs.length === 0) continue;

    // Wrapped Multi-Run Text inside shape (supports rotation + exact bodyPr insets & vertical anchor)
    ctx.save();
    if (style.rotDeg) {
      ctx.translate(bx + bw / 2, by + bh / 2);
      ctx.rotate((style.rotDeg * Math.PI) / 180);
      ctx.translate(-(bx + bw / 2), -(by + bh / 2));
    }

    const bp = sh.bodyPr || { lInsPt: 7.2, rInsPt: 7.2, tInsPt: 3.6, bInsPt: 3.6, anchorV: 't' as const };
    const padL = bp.lInsPt * pxPerPt;
    const padR = bp.rInsPt * pxPerPt;
    const padT = bp.tInsPt * pxPerPt;
    const padB = bp.bInsPt * pxPerPt;

    const renderList: SlideParagraphRenderSpec[] =
      sh.renderParagraphs ||
      sh.paragraphs.map((p) => ({
        native: p,
        runs: [
          {
            text: p.text,
            fontSizePt: p.fontSizePt || 14,
            bold: Boolean(p.bold),
            italic: false,
            underline: false,
            color: '#0F172A',
          },
        ],
        marginLeftPt: 0,
        lineSpacingMult: 1.2,
        spaceBeforePt: 0,
        spaceAfterPt: 3,
      }));

    // Pre-wrap all paragraphs so vertical alignment ('t' | 'ctr' | 'b') is exact
    interface PreparedPara {
      item: SlideParagraphRenderSpec;
      indentPx: number;
      availW: number;
      wrapped: ReturnType<typeof wrapSlideParagraphRuns>;
      beforePx: number;
      afterPx: number;
      emptyH: number;
    }
    const prepared: PreparedPara[] = [];
    let totalBlockH = 0;

    for (let idx = 0; idx < renderList.length; idx++) {
      const item = renderList[idx];
      const p = item.native;
      const beforePx = idx > 0 ? item.spaceBeforePt * pxPerPt : 0;
      const afterPx = idx < renderList.length - 1 ? item.spaceAfterPt * pxPerPt : 0;
      if (!p.text.trim()) {
        const emptyH = (p.fontSizePt || 12) * pxPerPt * 0.75;
        prepared.push({ item, indentPx: 0, availW: bw, wrapped: [], beforePx, afterPx, emptyH });
        totalBlockH += beforePx + emptyH + afterPx;
        continue;
      }
      const indentPx = item.marginLeftPt * pxPerPt;
      const availW = Math.max(12, bw - padL - padR - indentPx);
      const wrapped = wrapSlideParagraphRuns(ctx, item, pxPerPt, availW);
      prepared.push({ item, indentPx, availW, wrapped, beforePx, afterPx, emptyH: 0 });
      totalBlockH += beforePx;
      for (const ln of wrapped) totalBlockH += ln.maxFontPx * item.lineSpacingMult;
      totalBlockH += afterPx;
    }

    const innerH = Math.max(1, bh - padT - padB);
    let ty = by + padT;
    if (bp.anchorV === 'ctr') {
      ty = by + padT + (innerH - totalBlockH) / 2;
    } else if (bp.anchorV === 'b') {
      ty = by + padT + Math.max(0, innerH - totalBlockH);
    }
    const startTextY = ty;

    for (const prep of prepared) {
      const { item, indentPx, availW, wrapped, beforePx, afterPx, emptyH } = prep;
      const p = item.native;
      ty += beforePx;
      if (wrapped.length === 0) {
        ty += emptyH + afterPx;
        continue;
      }

      for (const line of wrapped) {
        const lineH = line.maxFontPx * item.lineSpacingMult;
        let drawX = bx + padL + indentPx;
        if (p.align === 'center') {
          drawX = bx + padL + indentPx + (availW - line.totalWidth) / 2;
        } else if (p.align === 'right') {
          drawX = bx + bw - padR - line.totalWidth;
        }

        let cursorX = drawX;
        const baselineY = ty + line.maxFontPx * 0.92;
        for (const tok of line.tokens) {
          ctx.font = tok.font;
          const tw = ctx.measureText(tok.text).width;
          ctx.fillStyle = tok.color;
          ctx.fillText(tok.text, cursorX, baselineY);
          if (tok.underline && !tok.isSpace) {
            ctx.strokeStyle = tok.color;
            ctx.lineWidth = Math.max(1, tok.fontPx * 0.06);
            ctx.beginPath();
            ctx.moveTo(cursorX, baselineY + 2);
            ctx.lineTo(cursorX + tw, baselineY + 2);
            ctx.stroke();
          }
          cursorX += tw;
        }
        ty += lineH;
      }
      ty += afterPx;
    }
    ctx.restore();

    const fullText = sh.paragraphs.map((p) => p.text).filter(Boolean).join('\n');
    if (fullText.trim() && !sh.fromMasterOrLayout) {
      const candTop = Math.min(by, startTextY);
      const candBot = Math.max(by + bh, ty);
      textCandidates.push({
        id: `pptx-s${slideIdx}-${sh.id}`,
        pageIndex: slideIdx,
        text: fullText,
        confidence: 1.0,
        source: 'native_office',
        nativeElementId: `${slideIdx}:${sh.id}`,
        bbox: {
          x: Math.max(0, Math.round(bx)),
          y: Math.max(0, Math.round(candTop)),
          width: Math.max(4, Math.round(bw)),
          height: Math.max(4, Math.round(candBot - candTop)),
        },
        selected: true,
      });
    }
  }

  return { dataUrl: canvas.toDataURL('image/png'), width, height, textCandidates, pxPerPt };
}

function parseLvlStyleList(
  lstStyleEl: XmlElement | undefined,
  themeColors: Record<string, string>
): Record<number, LevelStyleRule> {
  const out: Record<number, LevelStyleRule> = {};
  if (!lstStyleEl) return out;

  for (let lvl = 1; lvl <= 9; lvl++) {
    const pPr = getDirectChildrenByLocal(lstStyleEl, `lvl${lvl}pPr`)[0];
    if (!pPr) continue;
    const rule: LevelStyleRule = {};
    const algnRaw = pPr.getAttribute('algn');
    if (algnRaw === 'ctr') rule.align = 'center';
    else if (algnRaw === 'r') rule.align = 'right';
    else if (algnRaw === 'just') rule.align = 'justify';
    else if (algnRaw === 'l') rule.align = 'left';

    const marL = pPr.getAttribute('marL');
    if (marL !== null && marL !== '') rule.marLPt = Number(marL) / EMU_PER_PT;

    if (getDirectChildrenByLocal(pPr, 'buNone').length > 0) rule.buNone = true;
    const buChar = getDirectChildrenByLocal(pPr, 'buChar')[0];
    if (buChar) rule.bulletChar = buChar.getAttribute('char') || '•';
    if (getDirectChildrenByLocal(pPr, 'buAutoNum').length > 0) rule.buAutoNum = true;

    const defRPr = getDirectChildrenByLocal(pPr, 'defRPr')[0];
    if (defRPr) {
      const sz = defRPr.getAttribute('sz');
      if (sz && Number(sz) > 0) rule.fontSizePt = Number(sz) / 100;
      const b = defRPr.getAttribute('b');
      if (b !== null && b !== '') rule.bold = b === '1' || b === 'true';
      const it = defRPr.getAttribute('i');
      if (it !== null && it !== '') rule.italic = it === '1' || it === 'true';
      const col = extractColorFromElement(defRPr, themeColors);
      if (col) rule.color = col;
    }
    out[lvl - 1] = rule;
  }
  return out;
}

function extractPlaceholderTemplates(
  doc: XmlDocument,
  themeColors: Record<string, string>
): PlaceholderMaps {
  const byKey = new Map<string, PlaceholderTemplate>();
  const spTree = getElementsByLocal(doc, 'spTree')[0];
  if (spTree) {
    for (const sp of getElementsByLocal(spTree, 'sp')) {
      const nvPr = getElementsByLocal(sp, 'nvPr')[0];
      const ph = nvPr ? getDirectChildrenByLocal(nvPr, 'ph')[0] : undefined;
      if (!ph) continue;
      const phType = ph.getAttribute('type') || 'body';
      const phIdx = ph.getAttribute('idx');
      const spPr = getDirectChildrenByLocal(sp, 'spPr')[0];
      const txBody = getDirectChildrenByLocal(sp, 'txBody')[0];
      const lstStyle = txBody ? getDirectChildrenByLocal(txBody, 'lstStyle')[0] : undefined;
      const hasXfrm = Boolean(spPr && getDirectChildrenByLocal(spPr, 'xfrm')[0]);
      const ptInfo = hasXfrm ? parseShapePtBox(sp, []) : undefined;
      const spPrStyle = spPr ? extractShapeStyleFromSpPr(spPr, themeColors) : undefined;
      const refs = extractStyleRefsFromSp(sp, themeColors);

      const tpl: PlaceholderTemplate = {
        ptBox: ptInfo?.ptBox,
        rotDeg: spPrStyle?.rotDeg,
        flipH: spPrStyle?.flipH,
        flipV: spPrStyle?.flipV,
        spPrStyle,
        styleFallback: {
          fillColor: refs.fillColor,
          strokeColor: refs.strokeColor,
        },
        bodyPr: parseBodyPr(txBody),
        lvlStyles: parseLvlStyleList(lstStyle, themeColors),
      };

      if (phIdx !== null && phIdx !== '') {
        byKey.set(`idx:${phIdx}`, tpl);
      }
      if (!byKey.has(`type:${phType}`)) {
        byKey.set(`type:${phType}`, tpl);
      }
    }
  }

  const txStyles = getElementsByLocal(doc, 'txStyles')[0];
  return {
    byKey,
    titleStyle: parseLvlStyleList(
      txStyles ? getDirectChildrenByLocal(txStyles, 'titleStyle')[0] : undefined,
      themeColors
    ),
    bodyStyle: parseLvlStyleList(
      txStyles ? getDirectChildrenByLocal(txStyles, 'bodyStyle')[0] : undefined,
      themeColors
    ),
    otherStyle: parseLvlStyleList(
      txStyles ? getDirectChildrenByLocal(txStyles, 'otherStyle')[0] : undefined,
      themeColors
    ),
  };
}

function resolvePlaceholderTemplate(
  phEl: XmlElement | undefined,
  layoutMaps?: PlaceholderMaps,
  masterMaps?: PlaceholderMaps
): PlaceholderTemplate | undefined {
  if (!phEl) return undefined;
  const phType = phEl.getAttribute('type') || 'body';
  const phIdx = phEl.getAttribute('idx');

  const candidates: Array<PlaceholderTemplate | undefined> = [];
  if (phIdx !== null && phIdx !== '') {
    candidates.push(layoutMaps?.byKey.get(`idx:${phIdx}`));
    candidates.push(masterMaps?.byKey.get(`idx:${phIdx}`));
  }
  candidates.push(layoutMaps?.byKey.get(`type:${phType}`));
  candidates.push(masterMaps?.byKey.get(`type:${phType}`));
  if (phType === 'ctrTitle') {
    candidates.push(layoutMaps?.byKey.get('type:title'), masterMaps?.byKey.get('type:title'));
  } else if (phType === 'subTitle') {
    candidates.push(layoutMaps?.byKey.get('type:body'), masterMaps?.byKey.get('type:body'));
  }

  const valid = candidates.filter((c): c is PlaceholderTemplate => Boolean(c));
  if (valid.length === 0 && !masterMaps) return undefined;

  const isTitle = phType === 'title' || phType === 'ctrTitle';
  const masterTx = isTitle
    ? masterMaps?.titleStyle
    : phType === 'body' || phType === 'subTitle' || phType === 'obj'
      ? masterMaps?.bodyStyle
      : masterMaps?.otherStyle;

  const mergedLvls: Record<number, LevelStyleRule> = {};
  for (let lvl = 0; lvl < 9; lvl++) {
    const mRule = masterTx?.[lvl];
    const tplRules = valid
      .slice()
      .reverse()
      .map((v) => v.lvlStyles[lvl])
      .filter(Boolean);
    if (mRule || tplRules.length > 0) {
      mergedLvls[lvl] = Object.assign({}, mRule, ...tplRules);
    }
  }

  let ptBox: PtBox | undefined;
  let bodyPr: BodyProps | undefined;
  let spPrStyle: ShapeRenderStyle | undefined;
  let styleFallback: ShapeRenderStyle | undefined;
  for (const v of valid) {
    if (!ptBox && v.ptBox) ptBox = v.ptBox;
    if (!bodyPr && v.bodyPr) bodyPr = v.bodyPr;
    if (!spPrStyle && v.spPrStyle) spPrStyle = v.spPrStyle;
    if (!styleFallback && v.styleFallback) styleFallback = v.styleFallback;
  }

  return { ptBox, bodyPr, spPrStyle, styleFallback, lvlStyles: mergedLvls };
}

function parseShapeParagraphs(
  sp: XmlElement,
  spIdx: number,
  themeColors: Record<string, string>,
  fallbackTextColor = '#0F172A',
  phTemplate?: PlaceholderTemplate,
  phType?: string
): {
  paragraphs: NativeParagraphElement[];
  renderParagraphs: SlideParagraphRenderSpec[];
  bodyPr: BodyProps;
} {
  const txBody = getDirectChildrenByLocal(sp, 'txBody')[0] || sp;
  const bodyPr = parseBodyPr(txBody, phTemplate?.bodyPr);
  const localLstStyle = parseLvlStyleList(
    getDirectChildrenByLocal(txBody, 'lstStyle')[0],
    themeColors
  );
  const pEls = getDirectChildrenByLocal(txBody, 'p');
  const paragraphs: NativeParagraphElement[] = [];
  const renderParagraphs: SlideParagraphRenderSpec[] = [];

  const defaultPtFallback = phType === 'ctrTitle' ? 40 : phType === 'title' ? 32 : phType === 'subTitle' ? 22 : 14;

  let autoNumCounter = 1;
  pEls.forEach((p, pIdx) => {
    const pPr = getDirectChildrenByLocal(p, 'pPr')[0];
    const lvl = Number(pPr?.getAttribute('lvl') || 0);
    const inheritedLvl = {
      ...(phTemplate?.lvlStyles[lvl] || {}),
      ...(localLstStyle[lvl] || {}),
    };

    const algnRaw = pPr?.getAttribute('algn');
    const align: NativeParagraphElement['align'] =
      algnRaw === 'ctr'
        ? 'center'
        : algnRaw === 'r'
          ? 'right'
          : algnRaw === 'just'
            ? 'justify'
            : algnRaw === 'l'
              ? 'left'
              : inheritedLvl.align || 'left';

    const marLRaw = pPr?.getAttribute('marL');
    const marginLeftPt =
      marLRaw !== null && marLRaw !== ''
        ? Number(marLRaw) / EMU_PER_PT
        : inheritedLvl.marLPt ?? lvl * 18;

    let bulletPrefix: string | undefined;
    const buNone = pPr ? getDirectChildrenByLocal(pPr, 'buNone')[0] : undefined;
    const buChar = pPr ? getDirectChildrenByLocal(pPr, 'buChar')[0] : undefined;
    const buAutoNum = pPr ? getDirectChildrenByLocal(pPr, 'buAutoNum')[0] : undefined;
    if (!buNone && !(inheritedLvl.buNone && !buChar && !buAutoNum)) {
      if (buChar) bulletPrefix = buChar.getAttribute('char') || '•';
      else if (buAutoNum) bulletPrefix = `${autoNumCounter++}.`;
      else if (inheritedLvl.bulletChar) bulletPrefix = inheritedLvl.bulletChar;
      else if (inheritedLvl.buAutoNum) bulletPrefix = `${autoNumCounter++}.`;
    }

    const lnSpcEl = pPr ? getDirectChildrenByLocal(pPr, 'lnSpc')[0] : undefined;
    const spcPct = lnSpcEl ? getDirectChildrenByLocal(lnSpcEl, 'spcPct')[0] : undefined;
    const lineSpacingMult = spcPct?.getAttribute('val')
      ? Math.max(0.85, Math.min(3.0, (Number(spcPct.getAttribute('val')) / 100000) * 1.2))
      : 1.2;

    const parseSpcPt = (tag: string, fb: number) => {
      const el = pPr ? getDirectChildrenByLocal(pPr, tag)[0] : undefined;
      const ptsEl = el ? getDirectChildrenByLocal(el, 'spcPts')[0] : undefined;
      return ptsEl?.getAttribute('val') ? Number(ptsEl.getAttribute('val')) / 100 : fb;
    };
    const spaceBeforePt = parseSpcPt('spcBef', 0);
    const spaceAfterPt = parseSpcPt('spcAft', 3);

    const defRPr = pPr ? getDirectChildrenByLocal(pPr, 'defRPr')[0] : undefined;
    const defSz = defRPr?.getAttribute('sz');
    const defFontSizePt =
      defSz && Number(defSz) > 0
        ? Number(defSz) / 100
        : inheritedLvl.fontSizePt ?? defaultPtFallback;
    const defBAttr = defRPr?.getAttribute('b');
    const defBold =
      defBAttr !== null && defBAttr !== ''
        ? defBAttr === '1' || defBAttr === 'true'
        : Boolean(inheritedLvl.bold);
    const defIAttr = defRPr?.getAttribute('i');
    const defItalic =
      defIAttr !== null && defIAttr !== ''
        ? defIAttr === '1' || defIAttr === 'true'
        : Boolean(inheritedLvl.italic);
    const defColor =
      extractColorFromElement(defRPr, themeColors) || inheritedLvl.color || fallbackTextColor;

    const runs: SlideRunSpec[] = [];
    for (let c = 0; c < p.childNodes.length; c++) {
      const child = p.childNodes[c];
      if (child.nodeType !== 1) continue;
      const el = child as XmlElement;
      const local = el.localName || el.tagName.split(':').pop();
      if (local === 'r' || local === 'fld') {
        const rPr = getDirectChildrenByLocal(el, 'rPr')[0];
        const szAttr = rPr?.getAttribute('sz');
        const fontSizePt = szAttr && Number(szAttr) > 0 ? Number(szAttr) / 100 : defFontSizePt;
        const bAttr = rPr?.getAttribute('b');
        const bold = bAttr !== null && bAttr !== '' ? bAttr === '1' || bAttr === 'true' : defBold;
        const iAttr = rPr?.getAttribute('i');
        const italic = iAttr !== null && iAttr !== '' ? iAttr === '1' || iAttr === 'true' : defItalic;
        const uAttr = rPr?.getAttribute('u');
        const underline = Boolean(uAttr && uAttr !== 'none');
        const color = extractColorFromElement(rPr, themeColors) || defColor;
        const txt = getElementsByLocal(el, 't')
          .map((t) => t.textContent || '')
          .join('');
        if (txt) {
          runs.push({ text: txt, fontSizePt, bold, italic, underline, color });
        }
      } else if (local === 'br') {
        runs.push({
          text: '\n',
          fontSizePt: defFontSizePt,
          bold: defBold,
          italic: defItalic,
          underline: false,
          color: defColor,
        });
      }
    }

    const fullText = runs.map((r) => r.text).join('');
    const maxSz = runs.length > 0 ? Math.max(...runs.map((r) => r.fontSizePt)) : defFontSizePt;
    const anyBold = runs.some((r) => r.bold) || defBold;

    const native: NativeParagraphElement = {
      id: `sp${spIdx}-p${pIdx}`,
      text: fullText,
      fontSizePt: maxSz,
      bold: anyBold,
      align,
      redacted: false,
    };
    paragraphs.push(native);
    renderParagraphs.push({
      native,
      runs,
      bulletPrefix,
      marginLeftPt,
      lineSpacingMult,
      spaceBeforePt,
      spaceAfterPt,
    });
  });

  return { paragraphs, renderParagraphs, bodyPr };
}

function collectShapesFromDoc(
  doc: XmlDocument,
  rels: PartRelsInfo,
  themeColors: Record<string, string>,
  options: {
    skipPlaceholders: boolean;
    fromMasterOrLayout: boolean;
    layoutPlaceholders?: PlaceholderMaps;
    masterPlaceholders?: PlaceholderMaps;
  }
): ExtendedSlideShape[] {
  const allSpEls = getElementsByLocal(doc, 'sp');
  const spIndexMap = new Map<XmlElement, number>();
  allSpEls.forEach((sp, idx) => spIndexMap.set(sp, idx));

  const shapes: ExtendedSlideShape[] = [];
  let picCounter = 0;
  let tblCounter = 0;
  let cxnCounter = 0;
  let chartCounter = 0;

  const spTree = getElementsByLocal(doc, 'spTree')[0];
  if (!spTree) return shapes;

  const walkContainer = (container: XmlElement, frames: GroupFrame[]) => {
    for (let c = 0; c < container.childNodes.length; c++) {
      const node = container.childNodes[c];
      if (node.nodeType !== 1) continue;
      const el = node as XmlElement;
      const local = el.localName || el.tagName.split(':').pop();

      if (local === 'sp') {
        const nvPr = getElementsByLocal(el, 'nvPr')[0];
        const phEl = nvPr ? getDirectChildrenByLocal(nvPr, 'ph')[0] : undefined;
        if (options.skipPlaceholders && phEl) {
          continue;
        }
        const phTpl = resolvePlaceholderTemplate(
          phEl,
          options.layoutPlaceholders,
          options.masterPlaceholders
        );
        const idx = spIndexMap.get(el) ?? shapes.length;
        const { ptBox: rawPtBox, hasOwnXfrm } = parseShapePtBox(el, frames, phTpl?.ptBox);
        const spPr = getDirectChildrenByLocal(el, 'spPr')[0];
        const ownStyle = extractShapeStyleFromSpPr(spPr, themeColors);
        const refs = extractStyleRefsFromSp(el, themeColors);

        // Merge placeholder visual style if slide <spPr> leaves fill/stroke/geometry empty
        const baseStyle: ShapeRenderStyle = {
          ...(phTpl?.spPrStyle || {}),
          ...ownStyle,
          prst: ownStyle.prst || phTpl?.spPrStyle?.prst,
          customPaths: ownStyle.customPaths || phTpl?.spPrStyle?.customPaths,
          fillColor:
            ownStyle.fillColor ||
            (spPr && getDirectChildrenByLocal(spPr, 'noFill').length > 0
              ? undefined
              : refs.fillColor || phTpl?.spPrStyle?.fillColor || phTpl?.styleFallback?.fillColor),
          strokeColor:
            ownStyle.strokeColor ||
            refs.strokeColor ||
            phTpl?.spPrStyle?.strokeColor ||
            phTpl?.styleFallback?.strokeColor,
          rotDeg: hasOwnXfrm ? ownStyle.rotDeg || 0 : ownStyle.rotDeg || phTpl?.rotDeg || 0,
          flipH: hasOwnXfrm ? ownStyle.flipH : ownStyle.flipH ?? phTpl?.flipH,
          flipV: hasOwnXfrm ? ownStyle.flipV : ownStyle.flipV ?? phTpl?.flipV,
        };

        const transformed =
          frames.length > 0 && hasOwnXfrm
            ? applyGroupFramesToBoxAndStyle(
                // Already transformed box inside parseShapePtBox, only transform rot/flip here
                rawPtBox,
                baseStyle.rotDeg || 0,
                Boolean(baseStyle.flipH),
                Boolean(baseStyle.flipV),
                []
              )
            : null;
        void transformed;

        // Apply group rotation/flip to own shape orientation accurately
        let finalRot = baseStyle.rotDeg || 0;
        let finalFlipH = Boolean(baseStyle.flipH);
        let finalFlipV = Boolean(baseStyle.flipV);
        for (let fIdx = frames.length - 1; fIdx >= 0; fIdx--) {
          const fr = frames[fIdx];
          if (fr.flipH !== fr.flipV) finalRot = -finalRot;
          finalRot += fr.rotDeg;
          if (fr.flipH) finalFlipH = !finalFlipH;
          if (fr.flipV) finalFlipV = !finalFlipV;
        }
        const shapeStyle: ShapeRenderStyle = {
          ...baseStyle,
          rotDeg: finalRot,
          flipH: finalFlipH,
          flipV: finalFlipV,
        };

        const fillHex = shapeStyle.fillColor;
        const darkFill =
          fillHex &&
          fillHex.startsWith('#') &&
          fillHex.length >= 7 &&
          parseInt(fillHex.slice(1, 3), 16) * 0.299 +
            parseInt(fillHex.slice(3, 5), 16) * 0.587 +
            parseInt(fillHex.slice(5, 7), 16) * 0.114 <
            128;

        const { paragraphs, renderParagraphs, bodyPr } = parseShapeParagraphs(
          el,
          idx,
          themeColors,
          refs.fontColor || (darkFill ? '#FFFFFF' : '#0F172A'),
          phTpl,
          phEl?.getAttribute('type') || undefined
        );

        const shapeKind: NativeSlideShape['kind'] =
          (shapeStyle.prst && shapeStyle.prst !== 'rect' && paragraphs.every((p) => !p.text.trim())) ||
          shapeStyle.prst === 'line'
            ? 'shape'
            : 'textbox';

        shapes.push({
          id: options.fromMasterOrLayout ? `bg-sp-${idx}` : `sp-${idx}`,
          kind: shapeKind,
          bbox: {
            x: Math.round(rawPtBox.xPt),
            y: Math.round(rawPtBox.yPt),
            width: Math.max(1, Math.round(rawPtBox.widthPt)),
            height: Math.max(1, Math.round(rawPtBox.heightPt)),
          },
          ptBox: rawPtBox,
          paragraphs,
          renderParagraphs,
          bodyPr,
          fillColor: shapeStyle.fillColor,
          strokeColor: shapeStyle.strokeColor,
          shapeStyle,
          isConnector: shapeStyle.prst === 'line' || Boolean(shapeStyle.prst?.includes('Connector')),
          redacted: false,
          fromMasterOrLayout: options.fromMasterOrLayout,
        });
      } else if (local === 'cxnSp') {
        const { ptBox } = parseShapePtBox(el, frames);
        const spPr = getDirectChildrenByLocal(el, 'spPr')[0];
        const shapeStyle = extractShapeStyleFromSpPr(spPr, themeColors);
        const refs = extractStyleRefsFromSp(el, themeColors);
        if (!shapeStyle.prst) shapeStyle.prst = 'line';
        if (!shapeStyle.strokeColor) shapeStyle.strokeColor = refs.strokeColor || '#334155';

        let finalRot = shapeStyle.rotDeg || 0;
        let finalFlipH = Boolean(shapeStyle.flipH);
        let finalFlipV = Boolean(shapeStyle.flipV);
        for (let fIdx = frames.length - 1; fIdx >= 0; fIdx--) {
          const fr = frames[fIdx];
          if (fr.flipH !== fr.flipV) finalRot = -finalRot;
          finalRot += fr.rotDeg;
          if (fr.flipH) finalFlipH = !finalFlipH;
          if (fr.flipV) finalFlipV = !finalFlipV;
        }
        shapeStyle.rotDeg = finalRot;
        shapeStyle.flipH = finalFlipH;
        shapeStyle.flipV = finalFlipV;

        shapes.push({
          id: options.fromMasterOrLayout ? `bg-cxn-${cxnCounter++}` : `cxn-${cxnCounter++}`,
          kind: 'shape',
          bbox: {
            x: Math.round(ptBox.xPt),
            y: Math.round(ptBox.yPt),
            width: Math.max(ptBox.exactZeroW ? 0 : 1, Math.round(ptBox.widthPt)),
            height: Math.max(ptBox.exactZeroH ? 0 : 1, Math.round(ptBox.heightPt)),
          },
          ptBox,
          paragraphs: [],
          strokeColor: shapeStyle.strokeColor,
          shapeStyle,
          isConnector: true,
          redacted: false,
          fromMasterOrLayout: options.fromMasterOrLayout,
        });
      } else if (local === 'pic') {
        const { ptBox } = parseShapePtBox(el, frames);
        const spPr = getDirectChildrenByLocal(el, 'spPr')[0];
        const shapeStyle = extractShapeStyleFromSpPr(spPr, themeColors);
        const blip = getElementsByLocal(el, 'blip')[0];
        const rId =
          blip?.getAttribute('r:embed') ||
          blip?.getAttribute('embed') ||
          blip?.getAttribute('r:link') ||
          undefined;
        const imagePartPath = rId ? rels.imagesByRelId.get(rId) : undefined;
        shapes.push({
          id: options.fromMasterOrLayout ? `bg-pic-${picCounter++}` : `pic-${picCounter++}`,
          kind: 'image',
          bbox: {
            x: Math.round(ptBox.xPt),
            y: Math.round(ptBox.yPt),
            width: Math.max(1, Math.round(ptBox.widthPt)),
            height: Math.max(1, Math.round(ptBox.heightPt)),
          },
          ptBox,
          paragraphs: [],
          imageRelId: rId,
          imagePartPath,
          shapeStyle,
          redacted: false,
          fromMasterOrLayout: options.fromMasterOrLayout,
        });
      } else if (local === 'graphicFrame') {
        const { ptBox } = parseShapePtBox(el, frames);
        const tblEl = getElementsByLocal(el, 'tbl')[0];
        const chartRefEl = getElementsByLocal(el, 'chart')[0];

        if (tblEl) {
          const tblGrid = getDirectChildrenByLocal(tblEl, 'tblGrid')[0];
          const tableColWidthsPt = tblGrid
            ? getDirectChildrenByLocal(tblGrid, 'gridCol').map((gc) =>
                Math.max(8, Number(gc.getAttribute('w') || 127000) / EMU_PER_PT)
              )
            : undefined;
          const trs = getDirectChildrenByLocal(tblEl, 'tr');
          const tableRowHeightsPt = trs.map((tr) =>
            tr.getAttribute('h') ? Number(tr.getAttribute('h')) / EMU_PER_PT : 24
          );

          const cells: NativeTableStructure['cells'] = [];
          const tableCellStyles: NonNullable<ExtendedSlideShape['tableCellStyles']> = [];
          let maxCols = 0;
          trs.forEach((tr, rIdx) => {
            const tcs = getDirectChildrenByLocal(tr, 'tc');
            let colCursor = 0;
            tcs.forEach((tc) => {
              const gridSpan = Number(tc.getAttribute('gridSpan') || 1);
              const isHMerge = tc.getAttribute('hMerge') === '1' || tc.getAttribute('hMerge') === 'true';
              const isVMerge = tc.getAttribute('vMerge') === '1' || tc.getAttribute('vMerge') === 'true';
              const curCol = colCursor;
              colCursor += gridSpan;
              if (isHMerge || isVMerge) return;

              const tcPr = getDirectChildrenByLocal(tc, 'tcPr')[0];
              const bg = extractColorFromElement(
                tcPr ? getDirectChildrenByLocal(tcPr, 'solidFill')[0] : undefined,
                themeColors
              );
              const anchorAttr = tcPr?.getAttribute('anchor');
              const anchorV: 't' | 'ctr' | 'b' =
                anchorAttr === 'ctr' || anchorAttr === 'b' ? anchorAttr : 't';

              const firstP = getElementsByLocal(tc, 'p')[0];
              const firstPPr = firstP ? getDirectChildrenByLocal(firstP, 'pPr')[0] : undefined;
              const algn = firstPPr?.getAttribute('algn');
              const cellAlign: 'left' | 'center' | 'right' =
                algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left';
              const firstRPr = firstP ? getElementsByLocal(firstP, 'rPr')[0] : undefined;
              const sz = firstRPr?.getAttribute('sz');
              const fontSizePt = sz && Number(sz) > 0 ? Number(sz) / 100 : 11;
              const bold =
                firstRPr?.getAttribute('b') === '1' || firstRPr?.getAttribute('b') === 'true';
              const textColor = extractColorFromElement(firstRPr, themeColors);

              const cellText = getElementsByLocal(tc, 'p')
                .map((p) =>
                  getElementsByLocal(p, 't')
                    .map((t) => t.textContent || '')
                    .join('')
                )
                .join('\n');
              cells.push({
                row: rIdx,
                col: curCol,
                colSpan: gridSpan,
                text: cellText,
                redacted: false,
                hasBorder: true,
                align: cellAlign,
                bgColor: bg,
              });
              tableCellStyles.push({
                row: rIdx,
                col: curCol,
                fontSizePt,
                bold,
                align: cellAlign,
                anchorV,
                textColor,
              });
            });
            if (colCursor > maxCols) maxCols = colCursor;
          });

          const tblId = `tbl-${tblCounter++}`;
          const bbox = {
            x: Math.round(ptBox.xPt),
            y: Math.round(ptBox.yPt),
            width: Math.max(4, Math.round(ptBox.widthPt)),
            height: Math.max(4, Math.round(ptBox.heightPt)),
          };
          const table: NativeTableStructure = {
            id: tblId,
            rows: trs.length,
            cols: Math.max(1, maxCols),
            bbox,
            cells,
          };
          shapes.push({
            id: tblId,
            kind: 'table',
            bbox,
            ptBox,
            paragraphs: cells
              .filter((c) => c.text.trim())
              .map((c, pi) => ({
                id: `${tblId}-c${pi}`,
                text: c.text,
                redacted: false,
              })),
            table,
            tableColWidthsPt,
            tableRowHeightsPt,
            tableCellStyles,
            redacted: false,
            fromMasterOrLayout: options.fromMasterOrLayout,
          });
        } else if (chartRefEl) {
          const rId = chartRefEl.getAttribute('r:id') || chartRefEl.getAttribute('id') || '';
          const chartSpec = rels.chartsByRelId.get(rId);
          if (chartSpec) {
            shapes.push({
              id: `chart-${chartCounter++}`,
              kind: 'shape',
              bbox: {
                x: Math.round(ptBox.xPt),
                y: Math.round(ptBox.yPt),
                width: Math.max(4, Math.round(ptBox.widthPt)),
                height: Math.max(4, Math.round(ptBox.heightPt)),
              },
              ptBox,
              paragraphs: [],
              chartSpec,
              redacted: false,
              fromMasterOrLayout: options.fromMasterOrLayout,
            });
          }
        }
      } else if (local === 'grpSp') {
        const grpPr = getDirectChildrenByLocal(el, 'grpSpPr')[0];
        const xfrm = grpPr ? getDirectChildrenByLocal(grpPr, 'xfrm')[0] : null;
        let nextFrames = frames;
        if (xfrm) {
          const off = getDirectChildrenByLocal(xfrm, 'off')[0];
          const ext = getDirectChildrenByLocal(xfrm, 'ext')[0];
          const chOff = getDirectChildrenByLocal(xfrm, 'chOff')[0];
          const chExt = getDirectChildrenByLocal(xfrm, 'chExt')[0];
          const oxPt = Number(off?.getAttribute('x') || 0) / EMU_PER_PT;
          const oyPt = Number(off?.getAttribute('y') || 0) / EMU_PER_PT;
          const ewPt = Number(ext?.getAttribute('cx') || 12700) / EMU_PER_PT;
          const ehPt = Number(ext?.getAttribute('cy') || 12700) / EMU_PER_PT;
          const coxPt = Number(chOff?.getAttribute('x') || 0) / EMU_PER_PT;
          const coyPt = Number(chOff?.getAttribute('y') || 0) / EMU_PER_PT;
          const cewPt = Number(chExt?.getAttribute('cx') || ext?.getAttribute('cx') || 12700) / EMU_PER_PT;
          const cehPt = Number(chExt?.getAttribute('cy') || ext?.getAttribute('cy') || 12700) / EMU_PER_PT;
          const sx = Math.abs(cewPt) > 1e-6 ? ewPt / cewPt : 1;
          const sy = Math.abs(cehPt) > 1e-6 ? ehPt / cehPt : 1;
          const rotRaw = xfrm.getAttribute('rot');
          const rotDeg = rotRaw ? Number(rotRaw) / 60000 : 0;
          const flipH = xfrm.getAttribute('flipH') === '1' || xfrm.getAttribute('flipH') === 'true';
          const flipV = xfrm.getAttribute('flipV') === '1' || xfrm.getAttribute('flipV') === 'true';
          nextFrames = [
            ...frames,
            { oxPt, oyPt, ewPt, ehPt, coxPt, coyPt, sx, sy, rotDeg, flipH, flipV },
          ];
        }
        walkContainer(el, nextFrames);
      }
    }
  };

  walkContainer(spTree, []);
  return shapes;
}

function extractBackground(
  doc: XmlDocument,
  themeColors: Record<string, string>
): { color?: string; gradientStops?: ShapeRenderStyle['gradientStops']; gradientAngleDeg?: number } {
  const bgEl = getElementsByLocal(doc, 'bg')[0];
  if (!bgEl) return {};
  const bgPr = getElementsByLocal(bgEl, 'bgPr')[0];
  if (bgPr) {
    const st = extractShapeStyleFromSpPr(bgPr, themeColors);
    return {
      color: st.fillColor,
      gradientStops: st.gradientStops,
      gradientAngleDeg: st.gradientAngleDeg,
    };
  }
  const bgRef = getElementsByLocal(bgEl, 'bgRef')[0];
  if (bgRef) {
    const color = extractColorFromElement(bgRef, themeColors);
    return { color };
  }
  return {};
}

export async function importPptxDocument(
  fileName: string,
  bytes: Uint8Array
): Promise<DocumentSession> {
  const zip = await JSZip.loadAsync(bytes);
  const parser = new DOMParser();
  const themeColors = await parseThemeColorScheme(zip, 'ppt/theme/theme1.xml');

  const slidePaths = Object.keys(zip.files)
    .filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))
    .sort((a, b) => {
      const na = Number(a.match(/(\d+)/)?.[1] || 0);
      const nb = Number(b.match(/(\d+)/)?.[1] || 0);
      return na - nb;
    });

  if (slidePaths.length === 0) {
    throw new Error('Invalid PPTX archive: no slides found.');
  }

  let physicalWidthPt = 720;
  let physicalHeightPt = 405;
  const presFile = zip.file('ppt/presentation.xml');
  if (presFile) {
    const presDoc = parser.parseFromString(await presFile.async('string'), 'application/xml');
    const sldSz = getElementsByLocal(presDoc, 'sldSz')[0];
    if (sldSz) {
      const cx = Number(sldSz.getAttribute('cx') || 0);
      const cy = Number(sldSz.getAttribute('cy') || 0);
      if (cx > 0) physicalWidthPt = cx / EMU_PER_PT;
      if (cy > 0) physicalHeightPt = cy / EMU_PER_PT;
    }
  }

  const pages: DocumentPage[] = [];
  const hiddenFindings: HiddenArtifactFinding[] = [];

  for (let i = 0; i < slidePaths.length; i++) {
    const slidePath = slidePaths[i];
    const slideDoc = parser.parseFromString(await zip.file(slidePath)!.async('string'), 'application/xml');
    const slideRels = await resolvePartRels(zip, slidePath, themeColors);

    // Collect layout + master decorative shapes, background inheritance, and placeholder templates
    const combinedShapes: ExtendedSlideShape[] = [];
    const imagePathsToLoad: string[] = Array.from(slideRels.imagesByRelId.values());
    let bgInfo = extractBackground(slideDoc, themeColors);
    let layoutPlaceholders: PlaceholderMaps | undefined;
    let masterPlaceholders: PlaceholderMaps | undefined;

    if (slideRels.layoutPath && zip.file(slideRels.layoutPath)) {
      const layoutDoc = parser.parseFromString(
        await zip.file(slideRels.layoutPath)!.async('string'),
        'application/xml'
      );
      const layoutRels = await resolvePartRels(zip, slideRels.layoutPath, themeColors);
      layoutRels.imagesByRelId.forEach((p) => imagePathsToLoad.push(p));
      layoutPlaceholders = extractPlaceholderTemplates(layoutDoc, themeColors);

      if (layoutRels.masterPath && zip.file(layoutRels.masterPath)) {
        const masterDoc = parser.parseFromString(
          await zip.file(layoutRels.masterPath)!.async('string'),
          'application/xml'
        );
        const masterRels = await resolvePartRels(zip, layoutRels.masterPath, themeColors);
        masterRels.imagesByRelId.forEach((p) => imagePathsToLoad.push(p));
        masterPlaceholders = extractPlaceholderTemplates(masterDoc, themeColors);

        if (!bgInfo.color && !bgInfo.gradientStops) {
          bgInfo = extractBackground(layoutDoc, themeColors);
          if (!bgInfo.color && !bgInfo.gradientStops) {
            bgInfo = extractBackground(masterDoc, themeColors);
          }
        }
        combinedShapes.push(
          ...collectShapesFromDoc(masterDoc, masterRels, themeColors, {
            skipPlaceholders: true,
            fromMasterOrLayout: true,
          })
        );
      } else if (!bgInfo.color && !bgInfo.gradientStops) {
        bgInfo = extractBackground(layoutDoc, themeColors);
      }

      combinedShapes.push(
        ...collectShapesFromDoc(layoutDoc, layoutRels, themeColors, {
          skipPlaceholders: true,
          fromMasterOrLayout: true,
        })
      );
    }

    const slideOwnShapes = collectShapesFromDoc(slideDoc, slideRels, themeColors, {
      skipPlaceholders: false,
      fromMasterOrLayout: false,
      layoutPlaceholders,
      masterPlaceholders,
    });
    combinedShapes.push(...slideOwnShapes);

    const imageCache = await loadZipImageCache(zip, imagePathsToLoad);
    const rendered = renderSlideToCanvas(
      i,
      physicalWidthPt,
      physicalHeightPt,
      bgInfo.color || '#FFFFFF',
      bgInfo.gradientStops,
      bgInfo.gradientAngleDeg,
      combinedShapes,
      imageCache
    );

    const nativeShapes = slideOwnShapes.map(
      ({
        ptBox: _pb,
        renderParagraphs: _rp,
        bodyPr: _bp,
        imageRelId: _ir,
        imagePartPath: _ip,
        shapeStyle: _ss,
        chartSpec: _cs,
        isConnector: _ic,
        fromMasterOrLayout: _fm,
        tableColWidthsPt: _tcw,
        tableRowHeightsPt: _trh,
        tableCellStyles: _tcs,
        ...native
      }) => native
    );

    pages.push({
      index: i,
      label: `Slide ${i + 1}`,
      width: rendered.width,
      height: rendered.height,
      physicalWidthPt,
      physicalHeightPt,
      isScanned: false,
      currentDataUrl: rendered.dataUrl,
      originalDataUrl: rendered.dataUrl,
      undoStack: [],
      redoStack: [],
      textCandidates: rendered.textCandidates,
      redactedRegions: [],
      nativeSlideShapes: nativeShapes,
      removedStringsForVerification: [],
    });
  }

  const notesFiles = Object.keys(zip.files).filter((f) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(f));
  if (notesFiles.length > 0) {
    hiddenFindings.push({
      id: 'pptx-notes',
      type: 'speaker_notes',
      location: `${notesFiles.length} speaker notes slide(s)`,
      description: 'Presenter speaker notes detected. Purge clears all text inside ppt/notesSlides/.',
      severity: 'high',
      purged: false,
    });
  }
  const commentFiles = Object.keys(zip.files).filter((f) => /^ppt\/comments\//.test(f));
  if (commentFiles.length > 0) {
    hiddenFindings.push({
      id: 'pptx-comments',
      type: 'comments',
      location: commentFiles.join(', '),
      description: 'Slide review comments detected.',
      severity: 'high',
      purged: false,
    });
  }
  if (zip.file('docProps/core.xml') || zip.file('docProps/app.xml')) {
    hiddenFindings.push({
      id: 'pptx-docprops',
      type: 'metadata',
      location: 'docProps/core.xml, docProps/app.xml',
      description: 'Author and presentation metadata properties present.',
      severity: 'medium',
      purged: false,
    });
  }

  return {
    id: crypto.randomUUID(),
    fileName,
    format: 'pptx',
    category: 'pptx',
    importedAt: Date.now(),
    updatedAt: Date.now(),
    pages,
    hiddenFindings,
    limitations: [
      'Native PowerPoint (.pptx) processor: Renders all slides, master/layout backgrounds & graphics, vector shapes (circles, arrows, triangles, rounded boxes), connector lines, gradients, embedded charts, slide images, grouped shapes, native tables, bullets, and mixed run formatting.',
    ],
    originalBufferBase64: arrayBufferToBase64(bytes),
    purgeHiddenContentOnExport: true,
    pageCount: pages.length,
  };
}

export interface PptxRedactionPlan {
  redactedShapeKeys: Set<string>; // `${slideIdx}:${shapeId}`
  eraseAllText: boolean;
  purgeHiddenContent: boolean;
}

export async function exportSanitizedPptx(
  originalBytes: Uint8Array,
  plan: PptxRedactionPlan
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(originalBytes);
  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const slidePaths = Object.keys(zip.files)
    .filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))
    .sort((a, b) => Number(a.match(/(\d+)/)?.[1] || 0) - Number(b.match(/(\d+)/)?.[1] || 0));

  for (let sIdx = 0; sIdx < slidePaths.length; sIdx++) {
    const path = slidePaths[sIdx];
    const doc = parser.parseFromString(await zip.file(path)!.async('string'), 'application/xml');
    const spEls = getElementsByLocal(doc, 'sp');
    spEls.forEach((sp, idx) => {
      if (plan.eraseAllText || plan.redactedShapeKeys.has(`${sIdx}:sp-${idx}`)) {
        for (const t of getElementsByLocal(sp, 't')) {
          t.textContent = '';
        }
      }
    });
    const tblEls = getElementsByLocal(doc, 'tbl');
    tblEls.forEach((tbl, tIdx) => {
      if (plan.eraseAllText || plan.redactedShapeKeys.has(`${sIdx}:tbl-${tIdx}`)) {
        for (const t of getElementsByLocal(tbl, 't')) {
          t.textContent = '';
        }
      }
    });
    zip.file(path, serializer.serializeToString(doc));
  }

  if (plan.purgeHiddenContent) {
    for (const notesPath of Object.keys(zip.files)) {
      if (/^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(notesPath)) {
        const d = parser.parseFromString(await zip.file(notesPath)!.async('string'), 'application/xml');
        for (const t of getElementsByLocal(d, 't')) {
          t.textContent = '';
        }
        zip.file(notesPath, serializer.serializeToString(d));
      }
      if (/^ppt\/comments\//.test(notesPath)) {
        zip.remove(notesPath);
      }
    }
    for (const propPath of ['docProps/core.xml', 'docProps/app.xml']) {
      const f = zip.file(propPath);
      if (f) {
        const d = parser.parseFromString(await f.async('string'), 'application/xml');
        for (const tag of ['creator', 'lastModifiedBy', 'title', 'subject', 'keywords', 'Company']) {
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
