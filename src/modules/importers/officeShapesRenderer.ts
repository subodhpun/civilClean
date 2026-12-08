import JSZip from 'jszip';
import {
  DOMParser,
  Document as XmlDocument,
  Element as XmlElement,
  Node as XmlNode,
} from '@xmldom/xmldom';

export type ArrowEndType = 'none' | 'triangle' | 'stealth' | 'arrow' | 'diamond' | 'oval';
export type ArrowEndSize = 'sm' | 'med' | 'lg';

export type CustomPathOp =
  | { op: 'moveTo'; x: number; y: number }
  | { op: 'lnTo'; x: number; y: number }
  | { op: 'cubicBezTo'; x1: number; y1: number; x2: number; y2: number; x: number; y: number }
  | { op: 'quadBezTo'; x1: number; y1: number; x: number; y: number }
  | { op: 'close' };

export interface CustomGeomPath {
  w?: number;
  h?: number;
  fill?: string;
  stroke?: boolean;
  ops: CustomPathOp[];
}

export interface ShapeRenderStyle {
  prst?: string;
  adjustments?: Record<string, number>;
  customPaths?: CustomGeomPath[];
  fillColor?: string;
  fillAlpha?: number;
  gradientStops?: Array<{ pos: number; color: string }>;
  gradientAngleDeg?: number;
  strokeColor?: string;
  strokeAlpha?: number;
  strokeWidthPt?: number;
  strokeWidthPx?: number;
  dashStyle?: string;
  lineCap?: 'flat' | 'rnd' | 'sq';
  lineJoin?: 'round' | 'bevel' | 'miter';
  headEndType?: ArrowEndType | string;
  headEndW?: ArrowEndSize | string;
  headEndLen?: ArrowEndSize | string;
  tailEndType?: ArrowEndType | string;
  tailEndW?: ArrowEndSize | string;
  tailEndLen?: ArrowEndSize | string;
  rotDeg?: number;
  flipH?: boolean;
  flipV?: boolean;
}

export interface ParsedChartSpec {
  kind: 'bar' | 'horizontalBar' | 'line' | 'pie' | 'area';
  title?: string;
  categories: string[];
  series: Array<{
    name: string;
    values: number[];
    color: string;
  }>;
}

const DEFAULT_CHART_PALETTE = [
  '#1D4ED8',
  '#B91C1C',
  '#0F766E',
  '#D97706',
  '#6D28D9',
  '#0284C7',
  '#BE185D',
  '#334155',
];

function getLocalElements(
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

export function getDirectLocalChildren(parent: XmlElement, localName: string): XmlElement[] {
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

export const DEFAULT_OFFICE_SCHEME_MAP: Record<string, string> = {
  dk1: '#0F172A',
  tx1: '#0F172A',
  lt1: '#FFFFFF',
  bg1: '#FFFFFF',
  dk2: '#1E293B',
  tx2: '#334155',
  lt2: '#F1F5F9',
  bg2: '#F8FAFC',
  accent1: '#1D4ED8',
  accent2: '#B91C1C',
  accent3: '#15803D',
  accent4: '#7C3AED',
  accent5: '#0284C7',
  accent6: '#D97706',
  hlink: '#2563EB',
  folHlink: '#7C3AED',
};

export function applyLumModOff(
  hex: string,
  lumMod?: number,
  lumOff?: number,
  tint?: number,
  shade?: number
): string {
  const clean = hex.replace('#', '');
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return hex;
  let r = parseInt(clean.slice(0, 2), 16);
  let g = parseInt(clean.slice(2, 4), 16);
  let b = parseInt(clean.slice(4, 6), 16);

  if (tint !== undefined && tint > 0 && tint < 1) {
    r = Math.round(r * tint + 255 * (1 - tint));
    g = Math.round(g * tint + 255 * (1 - tint));
    b = Math.round(b * tint + 255 * (1 - tint));
  }
  if (shade !== undefined && shade > 0 && shade < 1) {
    r = Math.round(r * shade);
    g = Math.round(g * shade);
    b = Math.round(b * shade);
  }
  if (lumMod !== undefined || lumOff !== undefined) {
    const mod = lumMod ?? 1;
    const off = (lumOff ?? 0) * 255;
    r = Math.max(0, Math.min(255, Math.round(r * mod + off)));
    g = Math.max(0, Math.min(255, Math.round(g * mod + off)));
    b = Math.max(0, Math.min(255, Math.round(b * mod + off)));
  }

  return `#${r.toString(16).padStart(2, '0')}${g.toString(16).padStart(2, '0')}${b.toString(16).padStart(2, '0')}`;
}

export function hexWithAlpha(hex: string, alpha?: number): string {
  if (alpha === undefined || alpha >= 0.999) return hex;
  const clean = hex.replace('#', '');
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return hex;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return `rgba(${r}, ${g}, ${b}, ${Math.max(0, Math.min(1, alpha)).toFixed(3)})`;
}

function extractColorAndAlphaFromElement(
  colorContainer: XmlElement | null | undefined,
  themeColors: Record<string, string> = DEFAULT_OFFICE_SCHEME_MAP
): { color?: string; alpha?: number } {
  if (!colorContainer) return {};
  const srgb = getLocalElements(colorContainer, 'srgbClr')[0];
  if (srgb) {
    const val = srgb.getAttribute('val') || '';
    if (/^[0-9a-fA-F]{6}$/.test(val)) {
      const lumModEl = getLocalElements(srgb, 'lumMod')[0];
      const lumOffEl = getLocalElements(srgb, 'lumOff')[0];
      const tintEl = getLocalElements(srgb, 'tint')[0];
      const shadeEl = getLocalElements(srgb, 'shade')[0];
      const alphaEl = getLocalElements(srgb, 'alpha')[0];
      const alpha = alphaEl ? Number(alphaEl.getAttribute('val') || 100000) / 100000 : undefined;
      return {
        color: applyLumModOff(
          `#${val}`,
          lumModEl ? Number(lumModEl.getAttribute('val')) / 100000 : undefined,
          lumOffEl ? Number(lumOffEl.getAttribute('val')) / 100000 : undefined,
          tintEl ? Number(tintEl.getAttribute('val')) / 100000 : undefined,
          shadeEl ? Number(shadeEl.getAttribute('val')) / 100000 : undefined
        ),
        alpha,
      };
    }
  }
  const scheme = getLocalElements(colorContainer, 'schemeClr')[0];
  if (scheme) {
    const key = scheme.getAttribute('val') || '';
    const base = themeColors[key] || DEFAULT_OFFICE_SCHEME_MAP[key];
    if (base) {
      const lumModEl = getLocalElements(scheme, 'lumMod')[0];
      const lumOffEl = getLocalElements(scheme, 'lumOff')[0];
      const tintEl = getLocalElements(scheme, 'tint')[0];
      const shadeEl = getLocalElements(scheme, 'shade')[0];
      const alphaEl = getLocalElements(scheme, 'alpha')[0];
      const alpha = alphaEl ? Number(alphaEl.getAttribute('val') || 100000) / 100000 : undefined;
      return {
        color: applyLumModOff(
          base,
          lumModEl ? Number(lumModEl.getAttribute('val')) / 100000 : undefined,
          lumOffEl ? Number(lumOffEl.getAttribute('val')) / 100000 : undefined,
          tintEl ? Number(tintEl.getAttribute('val')) / 100000 : undefined,
          shadeEl ? Number(shadeEl.getAttribute('val')) / 100000 : undefined
        ),
        alpha,
      };
    }
  }
  const prstClr = getLocalElements(colorContainer, 'prstClr')[0];
  if (prstClr) {
    const pv = (prstClr.getAttribute('val') || '').toLowerCase();
    const presets: Record<string, string> = {
      black: '#000000',
      white: '#FFFFFF',
      red: '#DC2626',
      blue: '#2563EB',
      green: '#16A34A',
      navy: '#091E3A',
      gray: '#64748B',
      grey: '#64748B',
      lightgrey: '#CBD5E1',
      lightgray: '#CBD5E1',
      darkgray: '#334155',
      darkgrey: '#334155',
      yellow: '#EAB308',
      orange: '#EA580C',
    };
    if (presets[pv]) {
      const alphaEl = getLocalElements(prstClr, 'alpha')[0];
      const alpha = alphaEl ? Number(alphaEl.getAttribute('val') || 100000) / 100000 : undefined;
      return { color: presets[pv], alpha };
    }
  }
  return {};
}

export function extractColorFromElement(
  colorContainer: XmlElement | null | undefined,
  themeColors: Record<string, string> = DEFAULT_OFFICE_SCHEME_MAP
): string | undefined {
  return extractColorAndAlphaFromElement(colorContainer, themeColors).color;
}

function parseAdjustmentValues(avLstEl: XmlElement | undefined): Record<string, number> | undefined {
  if (!avLstEl) return undefined;
  const out: Record<string, number> = {};
  let count = 0;
  for (const gd of getDirectLocalChildren(avLstEl, 'gd')) {
    const name = gd.getAttribute('name');
    const fmla = gd.getAttribute('fmla') || '';
    const m = /^val\s+(-?[\d.]+)$/i.exec(fmla.trim());
    if (name && m) {
      out[name] = Number(m[1]) / 100000;
      count++;
    }
  }
  return count > 0 ? out : undefined;
}

function parsePointXY(ptEl: XmlElement | undefined): { x: number; y: number } | null {
  if (!ptEl) return null;
  const x = Number(ptEl.getAttribute('x'));
  const y = Number(ptEl.getAttribute('y'));
  if (!Number.isFinite(x) || !Number.isFinite(y)) return null;
  return { x, y };
}

function parseCustomGeomPaths(custGeomEl: XmlElement | undefined): CustomGeomPath[] | undefined {
  if (!custGeomEl) return undefined;
  const pathLst = getDirectLocalChildren(custGeomEl, 'pathLst')[0];
  if (!pathLst) return undefined;
  const paths: CustomGeomPath[] = [];

  for (const pEl of getDirectLocalChildren(pathLst, 'path')) {
    const wAttr = Number(pEl.getAttribute('w') || 0);
    const hAttr = Number(pEl.getAttribute('h') || 0);
    const fill = pEl.getAttribute('fill') || undefined;
    const strokeAttr = pEl.getAttribute('stroke');
    const stroke = strokeAttr !== '0' && strokeAttr !== 'false';
    const ops: CustomPathOp[] = [];

    for (let i = 0; i < pEl.childNodes.length; i++) {
      const node = pEl.childNodes[i];
      if (node.nodeType !== 1) continue;
      const el = node as XmlElement;
      const local = el.localName || el.tagName.split(':').pop() || '';
      if (local === 'moveTo') {
        const pt = parsePointXY(getDirectLocalChildren(el, 'pt')[0]);
        if (pt) ops.push({ op: 'moveTo', x: pt.x, y: pt.y });
      } else if (local === 'lnTo') {
        const pt = parsePointXY(getDirectLocalChildren(el, 'pt')[0]);
        if (pt) ops.push({ op: 'lnTo', x: pt.x, y: pt.y });
      } else if (local === 'cubicBezTo') {
        const pts = getDirectLocalChildren(el, 'pt').map((p) => parsePointXY(p));
        if (pts.length >= 3 && pts[0] && pts[1] && pts[2]) {
          ops.push({
            op: 'cubicBezTo',
            x1: pts[0].x,
            y1: pts[0].y,
            x2: pts[1].x,
            y2: pts[1].y,
            x: pts[2].x,
            y: pts[2].y,
          });
        }
      } else if (local === 'quadBezTo') {
        const pts = getDirectLocalChildren(el, 'pt').map((p) => parsePointXY(p));
        if (pts.length >= 2 && pts[0] && pts[1]) {
          ops.push({
            op: 'quadBezTo',
            x1: pts[0].x,
            y1: pts[0].y,
            x: pts[1].x,
            y: pts[1].y,
          });
        }
      } else if (local === 'close') {
        ops.push({ op: 'close' });
      }
    }

    if (ops.length > 0) {
      paths.push({
        w: wAttr > 0 ? wAttr : undefined,
        h: hAttr > 0 ? hAttr : undefined,
        fill,
        stroke,
        ops,
      });
    }
  }

  return paths.length > 0 ? paths : undefined;
}

export function extractShapeStyleFromSpPr(
  spPr: XmlElement | null | undefined,
  themeColors: Record<string, string> = DEFAULT_OFFICE_SCHEME_MAP
): ShapeRenderStyle {
  if (!spPr) return {};
  const prstEl = getLocalElements(spPr, 'prstGeom')[0];
  const prst = prstEl?.getAttribute('prst') || undefined;
  const avLstEl = prstEl ? getDirectLocalChildren(prstEl, 'avLst')[0] : undefined;
  const adjustments = parseAdjustmentValues(avLstEl);

  const custGeomEl = getDirectLocalChildren(spPr, 'custGeom')[0];
  const customPaths = parseCustomGeomPaths(custGeomEl);

  const xfrm = getDirectLocalChildren(spPr, 'xfrm')[0] || getLocalElements(spPr, 'xfrm')[0];
  const rotRaw = xfrm?.getAttribute('rot');
  const rotDeg = rotRaw ? Number(rotRaw) / 60000 : 0;
  const flipH = xfrm?.getAttribute('flipH') === '1' || xfrm?.getAttribute('flipH') === 'true';
  const flipV = xfrm?.getAttribute('flipV') === '1' || xfrm?.getAttribute('flipV') === 'true';

  let fillColor: string | undefined;
  let fillAlpha: number | undefined;
  let gradientStops: Array<{ pos: number; color: string }> | undefined;
  let gradientAngleDeg: number | undefined;

  const hasNoFill = getDirectLocalChildren(spPr, 'noFill').length > 0;
  if (!hasNoFill) {
    const solidFill = getDirectLocalChildren(spPr, 'solidFill')[0];
    if (solidFill) {
      const ca = extractColorAndAlphaFromElement(solidFill, themeColors);
      fillColor = ca.color;
      fillAlpha = ca.alpha;
    } else {
      const gradFill = getDirectLocalChildren(spPr, 'gradFill')[0];
      if (gradFill) {
        const gsEls = getLocalElements(gradFill, 'gs');
        const stops: Array<{ pos: number; color: string }> = [];
        for (const gs of gsEls) {
          const pos = Math.max(0, Math.min(1, Number(gs.getAttribute('pos') || 0) / 100000));
          const col = extractColorFromElement(gs, themeColors);
          if (col) stops.push({ pos, color: col });
        }
        if (stops.length > 0) {
          stops.sort((a, b) => a.pos - b.pos);
          gradientStops = stops;
          fillColor = stops[0].color;
        }
        const lin = getLocalElements(gradFill, 'lin')[0];
        if (lin?.getAttribute('ang')) {
          gradientAngleDeg = Number(lin.getAttribute('ang')) / 60000;
        }
      }
    }
  }

  let strokeColor: string | undefined;
  let strokeAlpha: number | undefined;
  let strokeWidthPt = 1.0;
  let strokeWidthPx = 1.33;
  let dashStyle: string | undefined;
  let lineCap: ShapeRenderStyle['lineCap'];
  let lineJoin: ShapeRenderStyle['lineJoin'];
  let headEndType: string | undefined;
  let headEndW: string | undefined;
  let headEndLen: string | undefined;
  let tailEndType: string | undefined;
  let tailEndW: string | undefined;
  let tailEndLen: string | undefined;

  const lnEl = getDirectLocalChildren(spPr, 'ln')[0];
  if (lnEl && getDirectLocalChildren(lnEl, 'noFill').length === 0) {
    const lnSolid = getDirectLocalChildren(lnEl, 'solidFill')[0] || lnEl;
    const ca = extractColorAndAlphaFromElement(lnSolid, themeColors);
    strokeColor = ca.color;
    strokeAlpha = ca.alpha;
    const wRaw = lnEl.getAttribute('w');
    if (wRaw && Number(wRaw) > 0) {
      strokeWidthPt = Math.max(0.5, Number(wRaw) / 12700);
      strokeWidthPx = Math.max(0.75, Math.min(18, Number(wRaw) / 9525));
    }
    const capAttr = lnEl.getAttribute('cap');
    if (capAttr === 'rnd' || capAttr === 'sq' || capAttr === 'flat') {
      lineCap = capAttr;
    }
    if (getDirectLocalChildren(lnEl, 'round').length > 0) lineJoin = 'round';
    else if (getDirectLocalChildren(lnEl, 'bevel').length > 0) lineJoin = 'bevel';
    else if (getDirectLocalChildren(lnEl, 'miter').length > 0) lineJoin = 'miter';

    const dashEl = getLocalElements(lnEl, 'prstDash')[0];
    dashStyle = dashEl?.getAttribute('val') || undefined;
    const headEnd = getLocalElements(lnEl, 'headEnd')[0];
    const tailEnd = getLocalElements(lnEl, 'tailEnd')[0];
    headEndType = headEnd?.getAttribute('type') || undefined;
    headEndW = headEnd?.getAttribute('w') || undefined;
    headEndLen = headEnd?.getAttribute('len') || undefined;
    tailEndType = tailEnd?.getAttribute('type') || undefined;
    tailEndW = tailEnd?.getAttribute('w') || undefined;
    tailEndLen = tailEnd?.getAttribute('len') || undefined;

    if (
      !strokeColor &&
      (wRaw || (headEndType && headEndType !== 'none') || (tailEndType && tailEndType !== 'none')) &&
      (headEndType || tailEndType || prst === 'line' || prst?.includes('Connector'))
    ) {
      strokeColor = '#334155';
    }
  }

  return {
    prst,
    adjustments,
    customPaths,
    fillColor,
    fillAlpha,
    gradientStops,
    gradientAngleDeg,
    strokeColor,
    strokeAlpha,
    strokeWidthPt,
    strokeWidthPx,
    dashStyle,
    lineCap,
    lineJoin,
    headEndType,
    headEndW,
    headEndLen,
    tailEndType,
    tailEndW,
    tailEndLen,
    rotDeg,
    flipH,
    flipV,
  };
}

function getArrowDimensions(
  strokeW: number,
  wSize?: string,
  lenSize?: string
): { len: number; halfW: number } {
  const base = Math.max(5.5, strokeW * 3.4);
  const lenMult = lenSize === 'sm' ? 0.72 : lenSize === 'lg' ? 1.42 : 1.0;
  const wMult = wSize === 'sm' ? 0.72 : wSize === 'lg' ? 1.42 : 1.0;
  return {
    len: base * lenMult,
    halfW: base * 0.48 * wMult,
  };
}

function drawArrowHead(
  ctx: CanvasRenderingContext2D,
  tipX: number,
  tipY: number,
  angleRad: number,
  len: number,
  halfW: number,
  color: string,
  endType: string,
  strokeW: number
) {
  if (!endType || endType === 'none') return;
  ctx.save();
  ctx.translate(tipX, tipY);
  ctx.rotate(angleRad);
  ctx.fillStyle = color;
  ctx.strokeStyle = color;

  if (endType === 'arrow') {
    // Open classic arrowhead lines
    ctx.lineWidth = Math.max(1.2, strokeW);
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(-len, -halfW);
    ctx.lineTo(0, 0);
    ctx.lineTo(-len, halfW);
    ctx.stroke();
  } else if (endType === 'stealth') {
    ctx.beginPath();
    ctx.moveTo(0, 0);
    ctx.lineTo(-len * 1.12, -halfW);
    ctx.lineTo(-len * 0.75, 0);
    ctx.lineTo(-len * 1.12, halfW);
    ctx.closePath();
    ctx.fill();
  } else if (endType === 'diamond') {
    const r = Math.max(len * 0.55, 4);
    ctx.beginPath();
    ctx.moveTo(0, 0);
    ctx.lineTo(-r, -halfW * 0.85);
    ctx.lineTo(-r * 2, 0);
    ctx.lineTo(-r, halfW * 0.85);
    ctx.closePath();
    ctx.fill();
  } else if (endType === 'oval') {
    const rx = Math.max(len * 0.45, 3.2);
    const ry = Math.max(halfW * 0.75, 3.2);
    ctx.beginPath();
    ctx.ellipse(-rx, 0, rx, ry, 0, 0, Math.PI * 2);
    ctx.fill();
  } else {
    // Default filled 'triangle'
    ctx.beginPath();
    ctx.moveTo(0, 0);
    ctx.lineTo(-len, -halfW);
    ctx.lineTo(-len, halfW);
    ctx.closePath();
    ctx.fill();
  }
  ctx.restore();
}

interface TracedPathMeta {
  kind: 'closed' | 'line';
  startPt?: { x: number; y: number };
  startAngle?: number; // pointing OUTWARD from start (tangent facing backwards along line)
  endPt?: { x: number; y: number };
  endAngle?: number; // pointing FORWARD at end
  pullbackStart?: (pull: number) => void;
}

function traceCustomPaths(
  ctx: CanvasRenderingContext2D,
  customPaths: CustomGeomPath[],
  x: number,
  y: number,
  w: number,
  h: number
): boolean {
  let anyOps = false;
  ctx.beginPath();
  for (const path of customPaths) {
    let pw = path.w || 0;
    let ph = path.h || 0;
    if (pw <= 0 || ph <= 0) {
      let maxX = 1;
      let maxY = 1;
      for (const op of path.ops) {
        if ('x' in op) maxX = Math.max(maxX, op.x);
        if ('y' in op) maxY = Math.max(maxY, op.y);
      }
      if (pw <= 0) pw = maxX;
      if (ph <= 0) ph = maxY;
    }
    const sx = w / Math.max(1e-6, pw);
    const sy = h / Math.max(1e-6, ph);

    for (const op of path.ops) {
      anyOps = true;
      if (op.op === 'moveTo') {
        ctx.moveTo(x + op.x * sx, y + op.y * sy);
      } else if (op.op === 'lnTo') {
        ctx.lineTo(x + op.x * sx, y + op.y * sy);
      } else if (op.op === 'cubicBezTo') {
        ctx.bezierCurveTo(
          x + op.x1 * sx,
          y + op.y1 * sy,
          x + op.x2 * sx,
          y + op.y2 * sy,
          x + op.x * sx,
          y + op.y * sy
        );
      } else if (op.op === 'quadBezTo') {
        ctx.quadraticCurveTo(x + op.x1 * sx, y + op.y1 * sy, x + op.x * sx, y + op.y * sy);
      } else if (op.op === 'close') {
        ctx.closePath();
      }
    }
  }
  return anyOps;
}

function tracePresetPath(
  ctx: CanvasRenderingContext2D,
  prst: string | undefined,
  x: number,
  y: number,
  w: number,
  h: number,
  adjustments?: Record<string, number>,
  headPull = 0,
  tailPull = 0
): TracedPathMeta {
  const shape = (prst || 'rect').toLowerCase();
  const adj1 = adjustments?.adj1 ?? adjustments?.adj;
  const adj2 = adjustments?.adj2;
  ctx.beginPath();

  if (shape === 'ellipse' || shape === 'oval' || shape === 'flowchartconnector') {
    ctx.ellipse(x + w / 2, y + h / 2, Math.max(0.5, w / 2), Math.max(0.5, h / 2), 0, 0, Math.PI * 2);
    return { kind: 'closed' };
  }

  if (shape === 'roundrect' || shape === 'flowchartterminator') {
    const baseR = shape === 'flowchartterminator' ? 0.5 : adj1 ?? 0.16667;
    const r = Math.max(0, Math.min(w, h) * Math.min(0.5, baseR));
    ctx.roundRect(x, y, w, h, r);
    return { kind: 'closed' };
  }

  if (shape === 'round1rect') {
    const r = Math.max(0, Math.min(w, h) * Math.min(0.5, adj1 ?? 0.16667));
    ctx.roundRect(x, y, w, h, [0, r, 0, 0]);
    return { kind: 'closed' };
  }

  if (shape === 'round2samerect') {
    const r = Math.max(0, Math.min(w, h) * Math.min(0.5, adj1 ?? 0.16667));
    ctx.roundRect(x, y, w, h, [r, r, 0, 0]);
    return { kind: 'closed' };
  }

  if (shape === 'round2diagrect') {
    const r = Math.max(0, Math.min(w, h) * Math.min(0.5, adj1 ?? 0.16667));
    ctx.roundRect(x, y, w, h, [r, 0, r, 0]);
    return { kind: 'closed' };
  }

  if (shape === 'triangle' || shape === 'isoscelestriangle') {
    const apex = x + w * (adj1 ?? 0.5);
    ctx.moveTo(apex, y);
    ctx.lineTo(x + w, y + h);
    ctx.lineTo(x, y + h);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'rttriangle') {
    ctx.moveTo(x, y);
    ctx.lineTo(x + w, y + h);
    ctx.lineTo(x, y + h);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'diamond' || shape === 'flowchartdecision') {
    ctx.moveTo(x + w / 2, y);
    ctx.lineTo(x + w, y + h / 2);
    ctx.lineTo(x + w / 2, y + h);
    ctx.lineTo(x, y + h / 2);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'parallelogram' || shape === 'flowchartinputoutput') {
    const off = Math.min(w * 0.45, Math.min(w, h) * (adj1 ?? 0.25));
    ctx.moveTo(x + off, y);
    ctx.lineTo(x + w, y);
    ctx.lineTo(x + w - off, y + h);
    ctx.lineTo(x, y + h);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'trapezoid') {
    const off = Math.min(w * 0.45, Math.min(w, h) * (adj1 ?? 0.25));
    ctx.moveTo(x + off, y);
    ctx.lineTo(x + w - off, y);
    ctx.lineTo(x + w, y + h);
    ctx.lineTo(x, y + h);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'hexagon' || shape === 'flowchartpreparation') {
    const off = Math.min(w * 0.42, Math.min(w, h) * (adj1 ?? 0.25));
    ctx.moveTo(x + off, y);
    ctx.lineTo(x + w - off, y);
    ctx.lineTo(x + w, y + h / 2);
    ctx.lineTo(x + w - off, y + h);
    ctx.lineTo(x + off, y + h);
    ctx.lineTo(x, y + h / 2);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'octagon') {
    const d = Math.min(w, h) * (adj1 ?? 0.29289);
    ctx.moveTo(x + d, y);
    ctx.lineTo(x + w - d, y);
    ctx.lineTo(x + w, y + d);
    ctx.lineTo(x + w, y + h - d);
    ctx.lineTo(x + w - d, y + h);
    ctx.lineTo(x + d, y + h);
    ctx.lineTo(x, y + h - d);
    ctx.lineTo(x, y + d);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'pentagon' || shape === 'homeplate') {
    const notch = Math.min(w * 0.45, h * 0.5);
    ctx.moveTo(x, y);
    ctx.lineTo(x + w - notch, y);
    ctx.lineTo(x + w, y + h / 2);
    ctx.lineTo(x + w - notch, y + h);
    ctx.lineTo(x, y + h);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'chevron') {
    const notch = Math.min(w * 0.35, h * 0.5);
    ctx.moveTo(x, y);
    ctx.lineTo(x + w - notch, y);
    ctx.lineTo(x + w, y + h / 2);
    ctx.lineTo(x + w - notch, y + h);
    ctx.lineTo(x, y + h);
    ctx.lineTo(x + notch, y + h / 2);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'rightarrow' || shape === 'notchedrightarrow') {
    const headW = Math.min(w * 0.75, Math.min(w, h) * (adj2 ?? 0.5));
    const bodyInset = (h * (1 - (adj1 ?? 0.5))) / 2;
    ctx.moveTo(x, y + bodyInset);
    ctx.lineTo(x + w - headW, y + bodyInset);
    ctx.lineTo(x + w - headW, y);
    ctx.lineTo(x + w, y + h / 2);
    ctx.lineTo(x + w - headW, y + h);
    ctx.lineTo(x + w - headW, y + h - bodyInset);
    ctx.lineTo(x, y + h - bodyInset);
    if (shape === 'notchedrightarrow') {
      ctx.lineTo(x + headW * 0.35, y + h / 2);
    }
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'leftarrow') {
    const headW = Math.min(w * 0.75, Math.min(w, h) * (adj2 ?? 0.5));
    const bodyInset = (h * (1 - (adj1 ?? 0.5))) / 2;
    ctx.moveTo(x + w, y + bodyInset);
    ctx.lineTo(x + headW, y + bodyInset);
    ctx.lineTo(x + headW, y);
    ctx.lineTo(x, y + h / 2);
    ctx.lineTo(x + headW, y + h);
    ctx.lineTo(x + headW, y + h - bodyInset);
    ctx.lineTo(x + w, y + h - bodyInset);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'uparrow') {
    const headH = Math.min(h * 0.75, Math.min(w, h) * (adj2 ?? 0.5));
    const bodyInset = (w * (1 - (adj1 ?? 0.5))) / 2;
    ctx.moveTo(x + bodyInset, y + h);
    ctx.lineTo(x + bodyInset, y + headH);
    ctx.lineTo(x, y + headH);
    ctx.lineTo(x + w / 2, y);
    ctx.lineTo(x + w, y + headH);
    ctx.lineTo(x + w - bodyInset, y + headH);
    ctx.lineTo(x + w - bodyInset, y + h);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'downarrow') {
    const headH = Math.min(h * 0.75, Math.min(w, h) * (adj2 ?? 0.5));
    const bodyInset = (w * (1 - (adj1 ?? 0.5))) / 2;
    ctx.moveTo(x + bodyInset, y);
    ctx.lineTo(x + bodyInset, y + h - headH);
    ctx.lineTo(x, y + h - headH);
    ctx.lineTo(x + w / 2, y + h);
    ctx.lineTo(x + w, y + h - headH);
    ctx.lineTo(x + w - bodyInset, y + h - headH);
    ctx.lineTo(x + w - bodyInset, y);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'leftrightarrow') {
    const headW = Math.min(w * 0.42, Math.min(w, h) * (adj2 ?? 0.45));
    const bodyInset = (h * (1 - (adj1 ?? 0.5))) / 2;
    ctx.moveTo(x, y + h / 2);
    ctx.lineTo(x + headW, y);
    ctx.lineTo(x + headW, y + bodyInset);
    ctx.lineTo(x + w - headW, y + bodyInset);
    ctx.lineTo(x + w - headW, y);
    ctx.lineTo(x + w, y + h / 2);
    ctx.lineTo(x + w - headW, y + h);
    ctx.lineTo(x + w - headW, y + h - bodyInset);
    ctx.lineTo(x + headW, y + h - bodyInset);
    ctx.lineTo(x + headW, y + h);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'updownarrow') {
    const headH = Math.min(h * 0.42, Math.min(w, h) * (adj2 ?? 0.45));
    const bodyInset = (w * (1 - (adj1 ?? 0.5))) / 2;
    ctx.moveTo(x + w / 2, y);
    ctx.lineTo(x + w, y + headH);
    ctx.lineTo(x + w - bodyInset, y + headH);
    ctx.lineTo(x + w - bodyInset, y + h - headH);
    ctx.lineTo(x + w, y + h - headH);
    ctx.lineTo(x + w / 2, y + h);
    ctx.lineTo(x, y + h - headH);
    ctx.lineTo(x + bodyInset, y + h - headH);
    ctx.lineTo(x + bodyInset, y + headH);
    ctx.lineTo(x, y + headH);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'plus' || shape === 'mathplus') {
    const arm = Math.min(w, h) * (adj1 ?? 0.25);
    const ix = x + arm;
    const ix2 = x + w - arm;
    const iy = y + arm;
    const iy2 = y + h - arm;
    ctx.moveTo(ix, y);
    ctx.lineTo(ix2, y);
    ctx.lineTo(ix2, iy);
    ctx.lineTo(x + w, iy);
    ctx.lineTo(x + w, iy2);
    ctx.lineTo(ix2, iy2);
    ctx.lineTo(ix2, y + h);
    ctx.lineTo(ix, y + h);
    ctx.lineTo(ix, iy2);
    ctx.lineTo(x, iy2);
    ctx.lineTo(x, iy);
    ctx.lineTo(ix, iy);
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'wedgerectcallout' || shape === 'wedgeroundrectcallout') {
    const r = shape === 'wedgeroundrectcallout' ? Math.min(w, h) * 0.14 : 0;
    const tipX = x + w * (0.5 + (adj1 ?? -0.15));
    const tipY = y + h * (0.5 + (adj2 ?? 0.65));
    ctx.roundRect(x, y, w, h, r);
    // Draw pointer tail if tip extends outside box
    if (tipY > y + h) {
      const baseLeft = Math.max(x + w * 0.2, Math.min(x + w * 0.65, x + w * 0.38));
      const baseRight = Math.min(x + w * 0.85, baseLeft + w * 0.16);
      ctx.moveTo(baseLeft, y + h - 1);
      ctx.lineTo(tipX, tipY);
      ctx.lineTo(baseRight, y + h - 1);
    }
    return { kind: 'closed' };
  }

  if (shape.startsWith('star')) {
    const points = Number(shape.replace('star', '')) || 5;
    const cx = x + w / 2;
    const cy = y + h / 2;
    const rx = w / 2;
    const ry = h / 2;
    const innerRatio = adj1 ?? (points <= 5 ? 0.382 : 0.5);
    for (let i = 0; i < points * 2; i++) {
      const ang = -Math.PI / 2 + (i * Math.PI) / points;
      const mult = i % 2 === 0 ? 1 : innerRatio;
      const px = cx + Math.cos(ang) * rx * mult;
      const py = cy + Math.sin(ang) * ry * mult;
      if (i === 0) ctx.moveTo(px, py);
      else ctx.lineTo(px, py);
    }
    ctx.closePath();
    return { kind: 'closed' };
  }

  if (shape === 'line' || shape.includes('straightconnector')) {
    const startX = h < 0.35 ? x : w < 0.35 ? x + w / 2 : x;
    const startY = h < 0.35 ? y + h / 2 : w < 0.35 ? y : y;
    const endX = h < 0.35 ? x + w : w < 0.35 ? x + w / 2 : x + w;
    const endY = h < 0.35 ? y + h / 2 : w < 0.35 ? y + h : y + h;
    const dx = endX - startX;
    const dy = endY - startY;
    const dist = Math.hypot(dx, dy);
    const ux = dist > 0.001 ? dx / dist : 1;
    const uy = dist > 0.001 ? dy / dist : 0;
    const clampedHeadPull = Math.min(dist * 0.45, headPull);
    const clampedTailPull = Math.min(dist * 0.45, tailPull);

    ctx.moveTo(startX + ux * clampedHeadPull, startY + uy * clampedHeadPull);
    ctx.lineTo(endX - ux * clampedTailPull, endY - uy * clampedTailPull);

    const endAngle = Math.atan2(dy, dx);
    return {
      kind: 'line',
      startPt: { x: startX, y: startY },
      startAngle: endAngle + Math.PI,
      endPt: { x: endX, y: endY },
      endAngle,
    };
  }

  if (shape.includes('bentconnector2')) {
    const p0 = { x, y };
    const p1 = { x: x + w, y };
    const p2 = { x: x + w, y: y + h };
    const sPull = Math.min(Math.abs(w) * 0.45, headPull);
    const ePull = Math.min(Math.abs(h) * 0.45, tailPull);
    ctx.moveTo(p0.x + (w >= 0 ? sPull : -sPull), p0.y);
    ctx.lineTo(p1.x, p1.y);
    ctx.lineTo(p2.x, p2.y - (h >= 0 ? ePull : -ePull));
    return {
      kind: 'line',
      startPt: p0,
      startAngle: w >= 0 ? Math.PI : 0,
      endPt: p2,
      endAngle: h >= 0 ? Math.PI / 2 : -Math.PI / 2,
    };
  }

  if (shape.includes('bentconnector') || shape.includes('elbowconnector')) {
    const ratio = adj1 ?? 0.5;
    const midX = x + w * ratio;
    const dir = w >= 0 ? 1 : -1;
    const sPull = Math.min(Math.abs(w * ratio) * 0.45, headPull);
    const ePull = Math.min(Math.abs(w * (1 - ratio)) * 0.45, tailPull);
    ctx.moveTo(x + dir * sPull, y);
    ctx.lineTo(midX, y);
    ctx.lineTo(midX, y + h);
    ctx.lineTo(x + w - dir * ePull, y + h);
    return {
      kind: 'line',
      startPt: { x, y },
      startAngle: w >= 0 ? Math.PI : 0,
      endPt: { x: x + w, y: y + h },
      endAngle: w >= 0 ? 0 : Math.PI,
    };
  }

  if (shape.includes('curvedconnector2')) {
    const p0 = { x, y };
    const p2 = { x: x + w, y: y + h };
    ctx.moveTo(p0.x, p0.y);
    ctx.quadraticCurveTo(x + w, y, p2.x, p2.y);
    return {
      kind: 'line',
      startPt: p0,
      startAngle: w >= 0 ? Math.PI : 0,
      endPt: p2,
      endAngle: h >= 0 ? Math.PI / 2 : -Math.PI / 2,
    };
  }

  if (shape.includes('curvedconnector')) {
    const ratio = adj1 ?? 0.5;
    const ctrlX = x + w * ratio;
    const p0 = { x, y };
    const p3 = { x: x + w, y: y + h };
    ctx.moveTo(p0.x, p0.y);
    ctx.bezierCurveTo(ctrlX, y, ctrlX, y + h, p3.x, p3.y);
    return {
      kind: 'line',
      startPt: p0,
      startAngle: w >= 0 ? Math.PI : 0,
      endPt: p3,
      endAngle: w >= 0 ? 0 : Math.PI,
    };
  }

  if (shape === 'leftbracket' || shape === 'leftbrace') {
    const d = Math.min(w, h) * 0.25;
    ctx.moveTo(x + w, y);
    ctx.quadraticCurveTo(x + w * 0.3, y, x + w * 0.3, y + d);
    ctx.lineTo(x + w * 0.3, y + h - d);
    ctx.quadraticCurveTo(x + w * 0.3, y + h, x + w, y + h);
    return { kind: 'line' };
  }

  if (shape === 'rightbracket' || shape === 'rightbrace') {
    const d = Math.min(w, h) * 0.25;
    ctx.moveTo(x, y);
    ctx.quadraticCurveTo(x + w * 0.7, y, x + w * 0.7, y + d);
    ctx.lineTo(x + w * 0.7, y + h - d);
    ctx.quadraticCurveTo(x + w * 0.7, y + h, x, y + h);
    return { kind: 'line' };
  }

  ctx.rect(x, y, w, h);
  return { kind: 'closed' };
}

export function drawVectorShapeOnCanvas(
  ctx: CanvasRenderingContext2D,
  bx: number,
  by: number,
  bw: number,
  bh: number,
  style: ShapeRenderStyle,
  fallbackStroke?: string
) {
  ctx.save();
  const cx = bx + bw / 2;
  const cy = by + bh / 2;
  if (style.rotDeg || style.flipH || style.flipV) {
    ctx.translate(cx, cy);
    if (style.rotDeg) ctx.rotate((style.rotDeg * Math.PI) / 180);
    if (style.flipH || style.flipV) ctx.scale(style.flipH ? -1 : 1, style.flipV ? -1 : 1);
    ctx.translate(-cx, -cy);
  }

  const effectiveStroke = style.strokeColor || fallbackStroke;
  const strokeW = style.strokeWidthPx ?? 1.25;

  const headType = style.headEndType || 'none';
  const tailType = style.tailEndType || 'none';
  const headDim = getArrowDimensions(strokeW, style.headEndW, style.headEndLen);
  const tailDim = getArrowDimensions(strokeW, style.tailEndW, style.tailEndLen);

  const headPull =
    headType === 'triangle' || headType === 'stealth'
      ? headDim.len * 0.72
      : headType === 'diamond' || headType === 'oval'
        ? headDim.len * 0.45
        : 0;
  const tailPull =
    tailType === 'triangle' || tailType === 'stealth'
      ? tailDim.len * 0.72
      : tailType === 'diamond' || tailType === 'oval'
        ? tailDim.len * 0.45
        : 0;

  let pathMeta: TracedPathMeta = { kind: 'closed' };
  if (style.customPaths && style.customPaths.length > 0) {
    const drewCustom = traceCustomPaths(ctx, style.customPaths, bx, by, bw, bh);
    if (!drewCustom) {
      pathMeta = tracePresetPath(ctx, style.prst, bx, by, bw, bh, style.adjustments, headPull, tailPull);
    } else {
      const hasClose = style.customPaths.some((p) => p.ops.some((op) => op.op === 'close'));
      pathMeta = { kind: hasClose ? 'closed' : 'line' };
    }
  } else {
    pathMeta = tracePresetPath(
      ctx,
      style.prst,
      bx,
      by,
      bw,
      bh,
      style.adjustments,
      headPull,
      tailPull
    );
  }

  if (pathMeta.kind === 'closed') {
    if (style.gradientStops && style.gradientStops.length >= 2) {
      const angRad = ((style.gradientAngleDeg ?? 90) * Math.PI) / 180;
      const dx = Math.cos(angRad) * (bw / 2);
      const dy = Math.sin(angRad) * (bh / 2);
      const grad = ctx.createLinearGradient(cx - dx, cy - dy, cx + dx, cy + dy);
      for (const st of style.gradientStops) {
        grad.addColorStop(st.pos, hexWithAlpha(st.color, style.fillAlpha));
      }
      ctx.fillStyle = grad;
      ctx.fill();
    } else if (style.fillColor) {
      ctx.fillStyle = hexWithAlpha(style.fillColor, style.fillAlpha);
      ctx.fill();
    }
  }

  if (effectiveStroke) {
    const strokeCol = hexWithAlpha(effectiveStroke, style.strokeAlpha);
    ctx.strokeStyle = strokeCol;
    ctx.lineWidth = strokeW;
    ctx.lineCap = style.lineCap === 'rnd' ? 'round' : style.lineCap === 'sq' ? 'square' : 'butt';
    ctx.lineJoin = style.lineJoin || 'miter';

    if (style.dashStyle === 'dash' || style.dashStyle === 'lgDash' || style.dashStyle === 'sysDash') {
      ctx.setLineDash([Math.max(5, strokeW * 3.5), Math.max(3, strokeW * 2)]);
    } else if (style.dashStyle === 'dot' || style.dashStyle === 'sysDot') {
      ctx.setLineDash([Math.max(1.5, strokeW), Math.max(2.5, strokeW * 2)]);
    } else if (style.dashStyle === 'dashDot' || style.dashStyle === 'lgDashDot') {
      ctx.setLineDash([Math.max(5, strokeW * 3.5), Math.max(2.5, strokeW * 1.8), Math.max(1.5, strokeW), Math.max(2.5, strokeW * 1.8)]);
    } else if (style.dashStyle === 'lgDashDotDot') {
      ctx.setLineDash([8, 3, 2, 3, 2, 3]);
    }
    ctx.stroke();
    ctx.setLineDash([]);

    if (pathMeta.kind === 'line' && pathMeta.endPt && pathMeta.endAngle !== undefined && tailType !== 'none') {
      drawArrowHead(
        ctx,
        pathMeta.endPt.x,
        pathMeta.endPt.y,
        pathMeta.endAngle,
        tailDim.len,
        tailDim.halfW,
        strokeCol,
        tailType,
        strokeW
      );
    }
    if (pathMeta.kind === 'line' && pathMeta.startPt && pathMeta.startAngle !== undefined && headType !== 'none') {
      drawArrowHead(
        ctx,
        pathMeta.startPt.x,
        pathMeta.startPt.y,
        pathMeta.startAngle,
        headDim.len,
        headDim.halfW,
        strokeCol,
        headType,
        strokeW
      );
    }
  }

  ctx.restore();
}

export function parseOoxmlChartXml(
  chartXml: string,
  themeColors: Record<string, string> = DEFAULT_OFFICE_SCHEME_MAP
): ParsedChartSpec | null {
  try {
    const doc = new DOMParser().parseFromString(chartXml, 'application/xml');
    const titleEl = getLocalElements(doc, 'title')[0];
    const title = titleEl
      ? getLocalElements(titleEl, 't')
          .map((t) => t.textContent || '')
          .join('')
          .trim()
      : undefined;

    let kind: ParsedChartSpec['kind'] = 'bar';
    let chartNode: XmlElement | undefined;
    const barChart = getLocalElements(doc, 'barChart')[0] || getLocalElements(doc, 'bar3DChart')[0];
    const lineChart = getLocalElements(doc, 'lineChart')[0] || getLocalElements(doc, 'line3DChart')[0];
    const pieChart =
      getLocalElements(doc, 'pieChart')[0] ||
      getLocalElements(doc, 'pie3DChart')[0] ||
      getLocalElements(doc, 'doughnutChart')[0];
    const areaChart = getLocalElements(doc, 'areaChart')[0] || getLocalElements(doc, 'area3DChart')[0];

    if (pieChart) {
      kind = 'pie';
      chartNode = pieChart;
    } else if (lineChart) {
      kind = 'line';
      chartNode = lineChart;
    } else if (areaChart) {
      kind = 'area';
      chartNode = areaChart;
    } else if (barChart) {
      const barDir = getLocalElements(barChart, 'barDir')[0]?.getAttribute('val');
      kind = barDir === 'bar' ? 'horizontalBar' : 'bar';
      chartNode = barChart;
    }

    if (!chartNode) return null;

    const serEls = getDirectLocalChildren(chartNode, 'ser');
    if (serEls.length === 0) return null;

    let categories: string[] = [];
    const series: ParsedChartSpec['series'] = [];

    serEls.forEach((ser, idx) => {
      const txEl = getDirectLocalChildren(ser, 'tx')[0];
      const serName =
        (txEl
          ? getLocalElements(txEl, 'v')[0]?.textContent ||
            getLocalElements(txEl, 't')[0]?.textContent
          : undefined) || `Series ${idx + 1}`;

      const catEl = getDirectLocalChildren(ser, 'cat')[0];
      if (catEl && categories.length === 0) {
        categories = getLocalElements(catEl, 'pt')
          .sort((a, b) => Number(a.getAttribute('idx') || 0) - Number(b.getAttribute('idx') || 0))
          .map((pt) => getLocalElements(pt, 'v')[0]?.textContent || '');
      }

      const valEl = getDirectLocalChildren(ser, 'val')[0];
      const values = valEl
        ? getLocalElements(valEl, 'pt')
            .sort((a, b) => Number(a.getAttribute('idx') || 0) - Number(b.getAttribute('idx') || 0))
            .map((pt) => Number(getLocalElements(pt, 'v')[0]?.textContent || 0))
        : [];

      const spPr = getDirectLocalChildren(ser, 'spPr')[0];
      const explicitColor = extractColorFromElement(spPr, themeColors);
      series.push({
        name: serName,
        values,
        color: explicitColor || DEFAULT_CHART_PALETTE[idx % DEFAULT_CHART_PALETTE.length],
      });
    });

    if (categories.length === 0 && series[0]) {
      categories = series[0].values.map((_, i) => `Cat ${i + 1}`);
    }

    return { kind, title: title || undefined, categories, series };
  } catch {
    return null;
  }
}

export function drawChartOnCanvas(
  ctx: CanvasRenderingContext2D,
  spec: ParsedChartSpec,
  x: number,
  y: number,
  w: number,
  h: number
) {
  ctx.save();
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(x, y, w, h);
  ctx.strokeStyle = '#CBD5E1';
  ctx.lineWidth = 1;
  ctx.strokeRect(x, y, w, h);

  let topOffset = y + 14;
  if (spec.title) {
    ctx.fillStyle = '#0F172A';
    ctx.font = '600 13px "Plus Jakarta Sans", sans-serif';
    const tw = ctx.measureText(spec.title).width;
    ctx.fillText(spec.title, x + Math.max(12, (w - tw) / 2), y + 22, w - 24);
    topOffset = y + 36;
  }

  const legendH = spec.series.length > 0 ? 22 : 0;
  const plotX = x + 46;
  const plotY = topOffset + 8;
  const plotW = Math.max(60, w - 62);
  const plotH = Math.max(50, h - (topOffset - y) - legendH - 36);

  if (spec.kind === 'pie' && spec.series[0]) {
    const vals = spec.series[0].values.map((v) => Math.max(0, v));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = x + w / 2;
    const cy = plotY + plotH / 2;
    const r = Math.max(24, Math.min(plotW, plotH) * 0.42);
    let ang = -Math.PI / 2;
    vals.forEach((v, idx) => {
      const slice = (v / total) * Math.PI * 2;
      ctx.fillStyle = DEFAULT_CHART_PALETTE[idx % DEFAULT_CHART_PALETTE.length];
      ctx.beginPath();
      ctx.moveTo(cx, cy);
      ctx.arc(cx, cy, r, ang, ang + slice);
      ctx.closePath();
      ctx.fill();
      ctx.strokeStyle = '#FFFFFF';
      ctx.lineWidth = 1.5;
      ctx.stroke();
      ang += slice;
    });
  } else {
    const allVals = spec.series.flatMap((s) => s.values);
    const maxVal = Math.max(1, ...allVals);
    const minVal = Math.min(0, ...allVals);
    const span = Math.max(1e-6, maxVal - minVal);

    // Axes & horizontal gridlines
    ctx.strokeStyle = '#E2E8F0';
    ctx.lineWidth = 1;
    for (let t = 0; t <= 4; t++) {
      const gy = plotY + (plotH * t) / 4;
      ctx.beginPath();
      ctx.moveTo(plotX, gy);
      ctx.lineTo(plotX + plotW, gy);
      ctx.stroke();

      const tickVal = Math.round(maxVal - (span * t) / 4);
      ctx.fillStyle = '#64748B';
      ctx.font = '400 10px "Public Sans", sans-serif';
      ctx.fillText(String(tickVal), x + 8, gy + 3);
    }

    ctx.strokeStyle = '#64748B';
    ctx.beginPath();
    ctx.moveTo(plotX, plotY);
    ctx.lineTo(plotX, plotY + plotH);
    ctx.lineTo(plotX + plotW, plotY + plotH);
    ctx.stroke();

    const numCats = Math.max(1, spec.categories.length);
    const catW = plotW / numCats;

    if (spec.kind === 'line' || spec.kind === 'area') {
      spec.series.forEach((ser) => {
        ctx.strokeStyle = ser.color;
        ctx.lineWidth = 2.2;
        ctx.beginPath();
        ser.values.forEach((val, idx) => {
          const px = plotX + catW * (idx + 0.5);
          const py = plotY + plotH - ((val - minVal) / span) * plotH;
          if (idx === 0) ctx.moveTo(px, py);
          else ctx.lineTo(px, py);
        });
        ctx.stroke();

        ser.values.forEach((val, idx) => {
          const px = plotX + catW * (idx + 0.5);
          const py = plotY + plotH - ((val - minVal) / span) * plotH;
          ctx.fillStyle = ser.color;
          ctx.beginPath();
          ctx.arc(px, py, 3, 0, Math.PI * 2);
          ctx.fill();
        });
      });
    } else {
      const sCount = Math.max(1, spec.series.length);
      const groupPad = Math.max(4, catW * 0.18);
      const barW = Math.max(4, (catW - groupPad * 2) / sCount);
      spec.categories.forEach((_, cIdx) => {
        spec.series.forEach((ser, sIdx) => {
          const val = ser.values[cIdx] ?? 0;
          const barH = Math.max(1, ((val - minVal) / span) * plotH);
          const bx = plotX + cIdx * catW + groupPad + sIdx * barW;
          const by = plotY + plotH - barH;
          ctx.fillStyle = ser.color;
          ctx.fillRect(bx, by, Math.max(2, barW - 2), barH);
        });
      });
    }

    // Category axis labels
    ctx.fillStyle = '#334155';
    ctx.font = '400 10px "Public Sans", sans-serif';
    spec.categories.forEach((cat, idx) => {
      const cx = plotX + catW * (idx + 0.5);
      const lw = ctx.measureText(cat).width;
      ctx.fillText(cat, cx - Math.min(catW * 0.45, lw / 2), plotY + plotH + 14, catW - 4);
    });
  }

  // Legend
  let lx = x + 16;
  const ly = y + h - 10;
  ctx.font = '500 10px "Public Sans", sans-serif';
  for (const ser of spec.series) {
    if (lx > x + w - 40) break;
    ctx.fillStyle = ser.color;
    ctx.fillRect(lx, ly - 8, 9, 9);
    ctx.fillStyle = '#334155';
    ctx.fillText(ser.name, lx + 13, ly);
    lx += 24 + ctx.measureText(ser.name).width;
  }

  ctx.restore();
}

export function resolveOoxmlTargetPath(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const stack = baseDir.split('/').filter(Boolean);
  for (const seg of target.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') {
      stack.pop();
    } else {
      stack.push(seg);
    }
  }
  return stack.join('/');
}

export async function parseThemeColorScheme(
  zip: JSZip,
  themePath = 'ppt/theme/theme1.xml'
): Promise<Record<string, string>> {
  const result = { ...DEFAULT_OFFICE_SCHEME_MAP };
  const file = zip.file(themePath);
  if (!file) return result;
  try {
    const xml = await file.async('string');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const clrScheme = getLocalElements(doc, 'clrScheme')[0];
    if (!clrScheme) return result;
    for (const key of Object.keys(DEFAULT_OFFICE_SCHEME_MAP)) {
      const el = getDirectLocalChildren(clrScheme, key)[0];
      if (!el) continue;
      const srgb = getLocalElements(el, 'srgbClr')[0];
      const sysClr = getLocalElements(el, 'sysClr')[0];
      const hex = srgb?.getAttribute('val') || sysClr?.getAttribute('lastClr');
      if (hex && /^[0-9a-fA-F]{6}$/.test(hex)) {
        result[key] = `#${hex}`;
      }
    }
  } catch {
    // Keep defaults gracefully
  }
  return result;
}
