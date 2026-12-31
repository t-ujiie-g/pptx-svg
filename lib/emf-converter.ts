/** EMF → SVG for GDI records: paths, pens/brushes, text, bitmaps, clipping (MS-EMF). */

import { bytesToBase64 } from './utils.js';

const EMR = {
  HEADER: 1, POLYBEZIER: 2, POLYGON: 3, POLYLINE: 4, POLYBEZIERTO: 5, POLYLINETO: 6,
  POLYPOLYLINE: 7, POLYPOLYGON: 8, SETWINDOWEXTEX: 9, SETWINDOWORGEX: 10,
  SETVIEWPORTEXTEX: 11, SETVIEWPORTORGEX: 12, EOF: 14, SETMAPMODE: 17, SETBKMODE: 18,
  SETPOLYFILLMODE: 19, SETTEXTALIGN: 22, SETTEXTCOLOR: 24, SETBKCOLOR: 25, MOVETOEX: 27,
  EXCLUDECLIPRECT: 29, INTERSECTCLIPRECT: 30, SAVEDC: 33, RESTOREDC: 34,
  SETWORLDTRANSFORM: 35, MODIFYWORLDTRANSFORM: 36, SELECTOBJECT: 37, CREATEPEN: 38,
  CREATEBRUSHINDIRECT: 39, DELETEOBJECT: 40, ELLIPSE: 42, RECTANGLE: 43, ROUNDRECT: 44,
  ARC: 45, CHORD: 46, PIE: 47, LINETO: 54, ARCTO: 55, SETARCDIRECTION: 57, BEGINPATH: 59,
  ENDPATH: 60, CLOSEFIGURE: 61, FILLPATH: 62, STROKEANDFILLPATH: 63, STROKEPATH: 64,
  SELECTCLIPPATH: 67, ABORTPATH: 68, EXTSELECTCLIPRGN: 75, BITBLT: 76, STRETCHBLT: 77,
  SETDIBITSTODEVICE: 80, STRETCHDIBITS: 81, EXTCREATEFONTINDIRECTW: 82, EXTTEXTOUTA: 83,
  EXTTEXTOUTW: 84, POLYBEZIER16: 85, POLYGON16: 86, POLYLINE16: 87, POLYBEZIERTO16: 88,
  POLYLINETO16: 89, POLYPOLYLINE16: 90, POLYPOLYGON16: 91, CREATEMONOBRUSH: 93,
  CREATEDIBPATTERNBRUSHPT: 94, EXTCREATEPEN: 95, ALPHABLEND: 114, TRANSPARENTBLT: 116,
} as const;

const EMF_SIGNATURE = 0x464d4520; // " EMF"
const MIN_HEADER_SIZE = 88;
const MAX_RECORDS = 1_000_000;
const MAX_ELEMENTS = 200_000;
const MAX_SAVED_STATES = 1_000;
/** Points per record: a hostile count near 2^32 would loop for billions and run out of memory. */
const MAX_POINTS_PER_RECORD = 100_000;
/** Rectangles of a clip region drawn one by one; larger regions clip to their bounds. */
const MAX_REGION_RECTS = 2_000;
/** Clip paths nested in each other; browsers resolve the chain recursively. */
const MAX_CLIP_DEPTH = 32;

/** No SETMAPMODE yet: GDI's default is MM_TEXT, but such files rely on their window. */
const MM_UNSET = 0;
const MM_ISOTROPIC = 7;
const MM_ANISOTROPIC = 8;
/** Millimetres per logical unit of the fixed map modes, MM_LOMETRIC (2) to MM_TWIPS (6). */
const MM_PER_UNIT: Record<number, number> = { 2: 0.1, 3: 0.01, 4: 0.254, 5: 0.0254, 6: 25.4 / 1440 };

const PS_STYLE_MASK = 0xf;
const PS_NULL = 5;
const PS_USERSTYLE = 7;
const PS_GEOMETRIC = 0x10000;
/** Dash patterns by pen style, in pen widths: dash, dot, dash-dot, dash-dot-dot. */
const PEN_DASHES: Record<number, number[]> = { 1: [3, 1], 2: [1, 1], 3: [3, 1, 1, 1], 4: [3, 1, 1, 1, 1, 1] };
/** Cosmetic pens dash in device pixels. */
const COSMETIC_DASH_UNIT = 3;

const RGN_AND = 1;
const RGN_COPY = 5;
const MWT = { IDENTITY: 1, LEFTMULTIPLY: 2, RIGHTMULTIPLY: 3, SET: 4 };
const AD_CLOCKWISE = 2;
const TA_UPDATECP = 1;
const TA_HORIZONTAL = { MASK: 6, RIGHT: 2, CENTER: 6 };
const TA_VERTICAL = { MASK: 24, BOTTOM: 8, BASELINE: 24 };
const ETO_OPAQUE = 0x2;
const ETO_GLYPH_INDEX = 0x10;
const ETO_PDY = 0x2000;
const BK_OPAQUE = 2;

const ROP = { PATCOPY: 0x00f00021, BLACKNESS: 0x42, WHITENESS: 0x00ff0062, SRCAND: 0x008800c6, SRCPAINT: 0x00ee0086 };

/** Arial's ascent and descent per em: the font's own metrics are not in the file. */
const FONT_ASCENT = 0.905;
const FONT_DESCENT = 0.212;
const QUARTER_TURN = Math.PI / 2;

type Point = [number, number];
/** [a, b, c, d, e, f]: x' = a·x + c·y + e, y' = b·x + d·y + f */
type Matrix = [number, number, number, number, number, number];
type Box = { l: number; t: number; r: number; b: number };

interface Pen { kind: 'pen'; style: number; width: number; color: string; dashes?: number[] }
interface Brush { kind: 'brush'; fill: string }
interface Font {
  kind: 'font'; height: number; escapement: number; weight: number;
  italic: boolean; underline: boolean; strike: boolean; face: string;
}
type GdiObject = Pen | Brush | Font;

/** Everything SAVEDC saves. Records replace its values and never change them in place. */
interface State {
  mapMode: number;
  windowOrg: Point; windowExt: Point | null;
  viewportOrg: Point | null; viewportExt: Point | null;
  world: Matrix;
  pen: Pen; brush: Brush; font: Font;
  textColor: string; bkColor: string; bkMode: number; textAlign: number;
  evenOdd: boolean; clockwise: boolean;
  /** Device-space clip: an axis-aligned box and/or a `<clipPath>` id. */
  clipBox: Box | null; clipId: string; clipDepth: number;
}

const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];
const BLACK_PEN: Pen = { kind: 'pen', style: 0, width: 0, color: '#000000' };
const DEFAULT_FONT: Font = {
  kind: 'font', height: -16, escapement: 0, weight: 400, italic: false, underline: false, strike: false, face: 'Arial',
};
/** Stock objects by index (selected as 0x80000000 + index); the rest are fonts and palettes. */
const STOCK_OBJECTS: Record<number, GdiObject> = {
  0: { kind: 'brush', fill: '#ffffff' },
  1: { kind: 'brush', fill: '#c0c0c0' },
  2: { kind: 'brush', fill: '#808080' },
  3: { kind: 'brush', fill: '#404040' },
  4: { kind: 'brush', fill: '#000000' },
  5: { kind: 'brush', fill: 'none' },
  6: { ...BLACK_PEN, color: '#ffffff' },
  7: BLACK_PEN,
  8: { ...BLACK_PEN, style: PS_NULL },
};
/** Hatch brush lines in an 8×8 tile, by hatch style (HS_HORIZONTAL … HS_DIAGCROSS). */
const HATCH_PATHS = [
  'M0 4H8', 'M4 0V8', 'M0 0L8 8', 'M0 8L8 0', 'M0 4H8M4 0V8', 'M0 0L8 8M0 8L8 0',
];

/** `m` applied first, then `n`. */
function multiply(m: Matrix, n: Matrix): Matrix {
  return [
    m[0] * n[0] + m[1] * n[2], m[0] * n[1] + m[1] * n[3],
    m[2] * n[0] + m[3] * n[2], m[2] * n[1] + m[3] * n[3],
    m[4] * n[0] + m[5] * n[2] + n[4], m[4] * n[1] + m[5] * n[3] + n[5],
  ];
}

function apply(m: Matrix, [x, y]: Point): Point {
  return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
}

/** A coordinate or length for SVG. Throws on NaN/Infinity, which skips the record. */
function num(v: number): string {
  if (!Number.isFinite(v)) throw new RangeError('not a finite number');
  return String(Math.round(v * 1000) / 1000);
}

function matrixAttr(m: Matrix): string {
  if (!m.every(Number.isFinite)) throw new RangeError('not a finite matrix');
  return ` transform="matrix(${m.map(v => Number(v.toPrecision(7))).join(' ')})"`;
}

function pt(p: Point): string {
  return `${num(p[0])} ${num(p[1])}`;
}

function escapeXml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

/** Characters XML 1.0 forbids would make the whole SVG unreadable. */
function cleanText(s: string): string {
  return s.replace(/[\u0000-\u001f\ufffe\uffff]/g, ' ')
    .replace(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '\ufffd');
}

/** COLORREF: red, green, blue bytes. */
function readColor(rec: DataView, at: number): string {
  return '#' + [0, 1, 2].map(i => rec.getUint8(at + i).toString(16).padStart(2, '0')).join('');
}

function readPoint(rec: DataView, at: number): Point {
  return [rec.getInt32(at, true), rec.getInt32(at + 4, true)];
}

function readBox(rec: DataView, at: number): Box {
  const [l, t] = readPoint(rec, at);
  const [r, b] = readPoint(rec, at + 8);
  return { l, t, r, b };
}

function readMatrix(rec: DataView, at: number): Matrix {
  return [0, 4, 8, 12, 16, 20].map(i => rec.getFloat32(at + i, true)) as Matrix;
}

function readPoints(rec: DataView, at: number, declared: number, is16: boolean): Point[] {
  const size = is16 ? 4 : 8;
  const count = Math.min(declared, Math.floor((rec.byteLength - at) / size), MAX_POINTS_PER_RECORD);
  const pts: Point[] = [];
  for (let i = 0; i < count; i++) {
    const p = at + i * size;
    pts.push(is16 ? [rec.getInt16(p, true), rec.getInt16(p + 2, true)] : readPoint(rec, p));
  }
  return pts;
}

/** The figures of a POLYPOLYLINE/POLYPOLYGON record: counts at +32, then all the points. */
function readPolyPoly(rec: DataView, is16: boolean): Point[][] {
  const nPolys = rec.getUint32(24, true);
  let at = 32 + nPolys * 4;
  if (at > rec.byteLength) return [];
  const figures: Point[][] = [];
  for (let i = 0; i < nPolys; i++) {
    const count = rec.getUint32(32 + i * 4, true);
    figures.push(readPoints(rec, at, count, is16));
    at += count * (is16 ? 4 : 8);
    if (at > rec.byteLength) break;
  }
  return figures;
}

interface Dib { href: string; width: number; height: number; bottomUp: boolean }

/** A device-independent bitmap as a data URI, or null when it doesn't fit in the record. */
function readDib(rec: DataView, offBmi: number, cbBmi: number, offBits: number, cbBits: number): Dib | null {
  if (cbBmi < 40 || cbBits === 0) return null;
  if (offBmi + cbBmi > rec.byteLength || offBits + cbBits > rec.byteLength) return null;
  const width = rec.getInt32(offBmi + 4, true);
  const rawHeight = rec.getInt32(offBmi + 8, true);
  if (width <= 0 || rawHeight === 0) return null;
  const at = (off: number, len: number) => new Uint8Array(rec.buffer, rec.byteOffset + off, len);
  const bits = at(offBits, cbBits);
  const dib = { width, height: Math.abs(rawHeight), bottomUp: rawHeight > 0 };
  const compression = rec.getUint32(offBmi + 16, true);
  if (compression === 4 || compression === 5) { // BI_JPEG, BI_PNG
    const mime = compression === 4 ? 'image/jpeg' : 'image/png';
    return { ...dib, href: `data:${mime};base64,${bytesToBase64(bits)}` };
  }
  const bmp = new Uint8Array(14 + cbBmi + cbBits);
  const head = new DataView(bmp.buffer);
  bmp[0] = 0x42; bmp[1] = 0x4d; // "BM"
  head.setUint32(2, bmp.length, true);
  head.setUint32(10, 14 + cbBmi, true);
  bmp.set(at(offBmi, cbBmi), 14);
  bmp.set(bits, 14 + cbBmi);
  return { ...dib, href: `data:image/bmp;base64,${bytesToBase64(bmp)}` };
}

/** Bézier segments along an ellipse from angle `from` over `sweep` (radians, y down). */
function arcSegments(cx: number, cy: number, rx: number, ry: number, from: number, sweep: number): { start: Point; curves: Point[] } {
  const steps = Math.max(1, Math.ceil(Math.abs(sweep) / QUARTER_TURN - 1e-9));
  const step = sweep / steps;
  const k = (4 / 3) * Math.tan(step / 4);
  const at = (a: number): Point => [cx + rx * Math.cos(a), cy + ry * Math.sin(a)];
  const curves: Point[] = [];
  for (let i = 0; i < steps; i++) {
    const a = from + i * step;
    const b = a + step;
    const [x0, y0] = at(a);
    const [x1, y1] = at(b);
    curves.push(
      [x0 - k * rx * Math.sin(a), y0 + k * ry * Math.cos(a)],
      [x1 + k * rx * Math.sin(b), y1 - k * ry * Math.cos(b)],
      [x1, y1],
    );
  }
  return { start: at(from), curves };
}

function intersect(a: Box | null, b: Box): Box {
  if (!a) return b;
  const l = Math.max(a.l, b.l);
  const t = Math.max(a.t, b.t);
  return { l, t, r: Math.max(l, Math.min(a.r, b.r)), b: Math.max(t, Math.min(a.b, b.b)) };
}

function corners({ l, t, r, b }: Box): Point[] {
  return [[l, t], [r, t], [r, b], [l, b]];
}

function boxPath({ l, t, r, b }: Box): string {
  return `M${num(l)} ${num(t)}H${num(r)}V${num(b)}H${num(l)}Z`;
}

/** Convert EMF bytes to SVG markup, or "" if they can't be parsed or draw nothing. */
export function emfToSvg(data: Uint8Array): string {
  try {
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    if (data.length < MIN_HEADER_SIZE || view.getUint32(0, true) !== EMR.HEADER) return '';
    if (view.getUint32(40, true) !== EMF_SIGNATURE) return '';
    return new EmfPlayer(view).play();
  } catch {
    return '';
  }
}

/** Plays the records, placing everything in device units; the SVG's viewBox is the frame. */
class EmfPlayer {
  private readonly frame: Box;
  private readonly pxPerMm: Point;
  private readonly objects = new Map<number, GdiObject>();
  private readonly saved: State[] = [];
  private readonly out: string[] = [];
  private readonly defs: string[] = [];
  private readonly clipIds = new Map<string, string>();
  private pos: Point = [0, 0];
  /** The path between BEGINPATH and its use, in device units. */
  private path = '';
  private inPath = false;
  /** Whether the path's open figure ends at `pos`, so that a segment can continue it. */
  private figureOpen = false;
  private s: State = {
    mapMode: MM_UNSET, windowOrg: [0, 0], windowExt: null, viewportOrg: null, viewportExt: null, world: IDENTITY,
    pen: BLACK_PEN, brush: STOCK_OBJECTS[0] as Brush, font: DEFAULT_FONT,
    textColor: '#000000', bkColor: '#ffffff', bkMode: BK_OPAQUE, textAlign: 0,
    evenOdd: true, clockwise: false, clipBox: null, clipId: '', clipDepth: 0,
  };

  constructor(private readonly view: DataView) {
    const bounds = readBox(view, 8);
    const frame = readBox(view, 24); // hundredths of a millimetre
    const [devX, devY] = readPoint(view, 72);
    const [mmX, mmY] = readPoint(view, 80);
    const known = devX > 0 && devY > 0 && mmX > 0 && mmY > 0;
    this.pxPerMm = known ? [devX / mmX, devY / mmY] : [96 / 25.4, 96 / 25.4];
    const [kx, ky] = [this.pxPerMm[0] / 100, this.pxPerMm[1] / 100];
    const box = { l: frame.l * kx, t: frame.t * ky, r: frame.r * kx, b: frame.b * ky };
    const hasBounds = bounds.r > bounds.l && bounds.b > bounds.t;
    const overlap = intersect(box, bounds);
    // Some writers leave a frame that misses the drawing: trust the bounds then.
    const useFrame = known && box.r > box.l && box.b > box.t &&
      (!hasBounds || (overlap.r > overlap.l && overlap.b > overlap.t));
    this.frame = useFrame ? box : bounds;
  }

  play(): string {
    const { l, t, r, b } = this.frame;
    if (!(r > l && b > t)) return '';
    let offset = this.view.getUint32(4, true);
    for (let n = 0; n < MAX_RECORDS && offset + 8 <= this.view.byteLength; n++) {
      const type = this.view.getUint32(offset, true);
      const size = this.view.getUint32(offset + 4, true);
      if (type === EMR.EOF || size < 8 || offset + size > this.view.byteLength) break;
      if (this.out.length + this.defs.length >= MAX_ELEMENTS) break;
      try {
        this.record(type, new DataView(this.view.buffer, this.view.byteOffset + offset, size));
      } catch {
        // A record shorter than its type needs is skipped, not the whole picture.
      }
      offset += size;
    }
    if (this.out.length === 0) return '';
    const defs = this.defs.length > 0 ? `<defs>${this.defs.join('')}</defs>` : '';
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${num(l)} ${num(t)} ${num(r - l)} ${num(b - t)}" ` +
      `width="${num(r - l)}" height="${num(b - t)}" preserveAspectRatio="none">${defs}${this.out.join('')}</svg>`;
  }

  /** Logical units to device pixels: the world transform, then window → viewport. */
  private matrix(): Matrix {
    const { mapMode, windowOrg, windowExt, viewportOrg, viewportExt, world } = this.s;
    let sx = 1;
    let sy = 1;
    let org: Point = viewportOrg ?? [0, 0];
    if (MM_PER_UNIT[mapMode]) {
      sx = MM_PER_UNIT[mapMode] * this.pxPerMm[0];
      sy = -MM_PER_UNIT[mapMode] * this.pxPerMm[1];
    } else if (windowExt && windowExt[0] !== 0 && windowExt[1] !== 0 &&
      (mapMode === MM_ISOTROPIC || mapMode === MM_ANISOTROPIC || mapMode === MM_UNSET)) {
      // Without a viewport (some writers only set the window) the window fills the picture.
      const { l, t, r, b } = this.frame;
      const ext = viewportExt ?? [r - l, b - t];
      if (!viewportExt && !viewportOrg) org = [l, t];
      sx = ext[0] / windowExt[0];
      sy = ext[1] / windowExt[1];
      if (mapMode === MM_ISOTROPIC) {
        const k = Math.min(Math.abs(sx), Math.abs(sy));
        sx = Math.sign(sx) * k;
        sy = Math.sign(sy) * k;
      }
    }
    return multiply(world, [sx, 0, 0, sy, org[0] - windowOrg[0] * sx, org[1] - windowOrg[1] * sy]);
  }

  private record(type: number, rec: DataView): void {
    const s = this.s;
    const u32 = (at: number) => rec.getUint32(at, true);
    switch (type) {
      case EMR.SETWINDOWEXTEX: s.windowExt = readPoint(rec, 8); break;
      case EMR.SETWINDOWORGEX: s.windowOrg = readPoint(rec, 8); break;
      case EMR.SETVIEWPORTEXTEX: s.viewportExt = readPoint(rec, 8); break;
      case EMR.SETVIEWPORTORGEX: s.viewportOrg = readPoint(rec, 8); break;
      case EMR.SETMAPMODE: s.mapMode = u32(8); break;
      case EMR.SETWORLDTRANSFORM: s.world = readMatrix(rec, 8); break;
      case EMR.MODIFYWORLDTRANSFORM: {
        const mode = u32(32);
        if (mode === MWT.IDENTITY) s.world = IDENTITY;
        else if (mode === MWT.LEFTMULTIPLY) s.world = multiply(readMatrix(rec, 8), s.world);
        else if (mode === MWT.RIGHTMULTIPLY) s.world = multiply(s.world, readMatrix(rec, 8));
        else if (mode === MWT.SET) s.world = readMatrix(rec, 8);
        break;
      }
      case EMR.SAVEDC:
        if (this.saved.length < MAX_SAVED_STATES) this.saved.push({ ...s });
        break;
      case EMR.RESTOREDC: {
        // Negative: that many levels back. Positive: the nth saved state.
        const n = rec.getInt32(8, true);
        const target = n < 0 ? this.saved.length + n : n - 1;
        if (target >= 0 && target < this.saved.length) {
          this.s = this.saved[target];
          this.saved.length = target;
        }
        break;
      }

      case EMR.SETBKMODE: s.bkMode = u32(8); break;
      case EMR.SETPOLYFILLMODE: s.evenOdd = u32(8) === 1; break;
      case EMR.SETTEXTALIGN: s.textAlign = u32(8); break;
      case EMR.SETTEXTCOLOR: s.textColor = readColor(rec, 8); break;
      case EMR.SETBKCOLOR: s.bkColor = readColor(rec, 8); break;
      case EMR.SETARCDIRECTION: s.clockwise = u32(8) === AD_CLOCKWISE; break;

      case EMR.CREATEPEN:
        this.objects.set(u32(8), {
          kind: 'pen', style: u32(12) | PS_GEOMETRIC, width: rec.getInt32(16, true), color: readColor(rec, 24),
        });
        break;
      case EMR.EXTCREATEPEN: {
        const style = u32(28);
        const dashes: number[] = [];
        if ((style & PS_STYLE_MASK) === PS_USERSTYLE) {
          for (let i = 0; i < Math.min(u32(48), 16); i++) dashes.push(u32(52 + i * 4));
        }
        this.objects.set(u32(8), { kind: 'pen', style, width: u32(32), color: readColor(rec, 40), dashes });
        break;
      }
      case EMR.CREATEBRUSHINDIRECT: this.objects.set(u32(8), this.createBrush(rec)); break;
      case EMR.CREATEMONOBRUSH:
      case EMR.CREATEDIBPATTERNBRUSHPT: {
        const dib = readDib(rec, u32(16), u32(20), u32(24), u32(28));
        this.objects.set(u32(8), { kind: 'brush', fill: dib ? this.patternFill(dib) : '#808080' });
        break;
      }
      case EMR.EXTCREATEFONTINDIRECTW: this.objects.set(u32(8), this.readFont(rec)); break;
      case EMR.SELECTOBJECT: {
        const handle = u32(8);
        const obj = handle >= 0x80000000 ? STOCK_OBJECTS[handle - 0x80000000] : this.objects.get(handle);
        if (obj?.kind === 'pen') s.pen = obj;
        else if (obj?.kind === 'brush') s.brush = obj;
        else if (obj?.kind === 'font') s.font = obj;
        break;
      }
      case EMR.DELETEOBJECT: this.objects.delete(u32(8)); break;

      case EMR.MOVETOEX:
        this.pos = readPoint(rec, 8);
        this.figureOpen = false;
        break;
      case EMR.LINETO: this.segments('L', [readPoint(rec, 8)]); break;
      case EMR.POLYLINETO:
      case EMR.POLYLINETO16:
        this.segments('L', readPoints(rec, 28, u32(24), type === EMR.POLYLINETO16));
        break;
      case EMR.POLYBEZIERTO:
      case EMR.POLYBEZIERTO16:
        this.segments('C', readPoints(rec, 28, u32(24), type === EMR.POLYBEZIERTO16));
        break;
      case EMR.POLYLINE:
      case EMR.POLYLINE16:
        this.figures([readPoints(rec, 28, u32(24), type === EMR.POLYLINE16)], 'L', false);
        break;
      case EMR.POLYGON:
      case EMR.POLYGON16:
        this.figures([readPoints(rec, 28, u32(24), type === EMR.POLYGON16)], 'L', true);
        break;
      case EMR.POLYBEZIER:
      case EMR.POLYBEZIER16:
        this.figures([readPoints(rec, 28, u32(24), type === EMR.POLYBEZIER16)], 'C', false);
        break;
      case EMR.POLYPOLYLINE:
      case EMR.POLYPOLYLINE16:
        this.figures(readPolyPoly(rec, type === EMR.POLYPOLYLINE16), 'L', false);
        break;
      case EMR.POLYPOLYGON:
      case EMR.POLYPOLYGON16:
        this.figures(readPolyPoly(rec, type === EMR.POLYPOLYGON16), 'L', true);
        break;

      case EMR.RECTANGLE: {
        this.figures([corners(readBox(rec, 8))], 'L', true);
        break;
      }
      case EMR.ROUNDRECT: this.roundRect(readBox(rec, 8), readPoint(rec, 24)); break;
      case EMR.ELLIPSE: {
        const { l, t, r, b } = readBox(rec, 8);
        const { start, curves } = arcSegments((l + r) / 2, (t + b) / 2, (r - l) / 2, (b - t) / 2, 0, 2 * Math.PI);
        this.figures([[start, ...curves]], 'C', true);
        break;
      }
      case EMR.ARC:
      case EMR.ARCTO:
      case EMR.CHORD:
      case EMR.PIE:
        this.arc(type, readBox(rec, 8), readPoint(rec, 24), readPoint(rec, 32));
        break;

      case EMR.BEGINPATH:
        this.path = '';
        this.inPath = true;
        this.figureOpen = false;
        break;
      case EMR.ENDPATH: this.inPath = false; break;
      case EMR.ABORTPATH:
        this.path = '';
        this.inPath = false;
        break;
      case EMR.CLOSEFIGURE:
        if (this.inPath && this.path) this.path += 'Z';
        this.figureOpen = false;
        break;
      case EMR.FILLPATH: this.usePath(true, false); break;
      case EMR.STROKEPATH: this.usePath(false, true); break;
      case EMR.STROKEANDFILLPATH: this.usePath(true, true); break;

      case EMR.SELECTCLIPPATH: {
        const mode = u32(8);
        if (mode === RGN_COPY) this.resetClip();
        // An empty path clips everything away.
        if (mode === RGN_COPY || mode === RGN_AND) this.clipTo(this.path || 'M0 0Z', s.evenOdd);
        this.path = '';
        break;
      }
      case EMR.INTERSECTCLIPRECT: this.clipToRect(readBox(rec, 8)); break;
      case EMR.EXCLUDECLIPRECT: {
        this.clipTo(boxPath(this.frame) + this.quadPath(readBox(rec, 8)), true);
        break;
      }
      case EMR.EXTSELECTCLIPRGN: this.clipToRegion(rec, u32(8), u32(12)); break;

      case EMR.EXTTEXTOUTW:
      case EMR.EXTTEXTOUTA:
        this.text(rec, type === EMR.EXTTEXTOUTW);
        break;

      case EMR.STRETCHDIBITS:
      case EMR.SETDIBITSTODEVICE: {
        const dib = readDib(rec, u32(48), u32(52), u32(56), u32(60));
        if (!dib) break;
        const src = [32, 36, 40, 44].map(at => rec.getInt32(at, true));
        // Source rows count from the bottom of a bottom-up bitmap.
        if (dib.bottomUp) src[1] = dib.height - src[1] - src[3];
        const stretched = type === EMR.STRETCHDIBITS;
        this.image(dib, readPoint(rec, 24), stretched ? readPoint(rec, 72) : [src[2], src[3]], src,
          stretched ? u32(68) : 0, 1);
        break;
      }
      case EMR.BITBLT:
      case EMR.STRETCHBLT:
      case EMR.ALPHABLEND:
      case EMR.TRANSPARENTBLT:
        this.blockTransfer(type, rec);
        break;
    }
  }

  private createBrush(rec: DataView): Brush {
    const style = rec.getUint32(12, true);
    const color = readColor(rec, 16);
    if (style === 1) return { kind: 'brush', fill: 'none' };
    const hatch = HATCH_PATHS[rec.getUint32(20, true)];
    if (style !== 2 || !hatch) return { kind: 'brush', fill: color };
    const back = this.s.bkMode === BK_OPAQUE ? `<rect width="8" height="8" fill="${this.s.bkColor}"/>` : '';
    return { kind: 'brush', fill: this.definePattern(8, 8, `${back}<path d="${hatch}" stroke="${color}"/>`) };
  }

  private patternFill(dib: Dib): string {
    return this.definePattern(dib.width, dib.height,
      `<image width="${dib.width}" height="${dib.height}" href="${dib.href}"/>`);
  }

  private definePattern(width: number, height: number, content: string): string {
    const id = `p${this.defs.length}`;
    this.defs.push(`<pattern id="${id}" width="${width}" height="${height}" patternUnits="userSpaceOnUse">${content}</pattern>`);
    return `url(#${id})`;
  }

  private readFont(rec: DataView): Font {
    let face = '';
    for (let at = 40; at < 40 + 64 && at + 2 <= rec.byteLength; at += 2) {
      const ch = rec.getUint16(at, true);
      if (ch === 0) break;
      face += String.fromCharCode(ch);
    }
    return {
      kind: 'font',
      height: rec.getInt32(12, true),
      escapement: rec.getInt32(20, true),
      weight: rec.getInt32(28, true),
      italic: rec.getUint8(32) !== 0,
      underline: rec.getUint8(33) !== 0,
      strike: rec.getUint8(34) !== 0,
      face: cleanText(face).replace(/['"\\,;]/g, '') || 'Arial',
    };
  }

  /** Lines or curves that continue from the current position. */
  private segments(command: 'L' | 'C', pts: Point[]): void {
    if (command === 'C') pts.length -= pts.length % 3;
    if (pts.length === 0) return;
    const m = this.matrix();
    const d = command + pts.map(p => pt(apply(m, p))).join(' ');
    const move = 'M' + pt(apply(m, this.pos));
    if (this.inPath) {
      this.path += this.figureOpen ? d : move + d;
      this.figureOpen = true;
    } else {
      this.paint(move + d, false, true);
    }
    this.pos = pts[pts.length - 1];
  }

  /** Whole figures, which neither use nor move the current position. */
  private figures(figures: Point[][], command: 'L' | 'C', closed: boolean): void {
    const m = this.matrix();
    let d = '';
    for (const pts of figures) {
      if (pts.length < 2) continue;
      const [first, ...rest] = pts.map(p => pt(apply(m, p)));
      if (command === 'C') rest.length -= rest.length % 3;
      d += `M${first}${command}${rest.join(' ')}${closed ? 'Z' : ''}`;
    }
    if (!d) return;
    if (this.inPath) {
      this.path += d;
      this.figureOpen = false;
    } else {
      this.paint(d, closed, true);
    }
  }

  private roundRect({ l, t, r, b }: Box, corner: Point): void {
    const rx = Math.min(Math.abs(corner[0]), Math.abs(r - l)) / 2 * Math.sign(r - l);
    const ry = Math.min(Math.abs(corner[1]), Math.abs(b - t)) / 2 * Math.sign(b - t);
    const pts: Point[] = [];
    const arcs: Array<[number, number, number]> = [
      [l + rx, t + ry, Math.PI], [r - rx, t + ry, 1.5 * Math.PI], [r - rx, b - ry, 0], [l + rx, b - ry, QUARTER_TURN],
    ];
    for (const [cx, cy, from] of arcs) {
      const { start, curves } = arcSegments(cx, cy, rx, ry, from, QUARTER_TURN);
      // A straight side, as a curve so that the figure has one kind of segment.
      if (pts.length > 0) pts.push(pts[pts.length - 1], start);
      pts.push(start, ...curves);
    }
    this.figures([pts], 'C', true);
  }

  private arc(type: number, { l, t, r, b }: Box, from: Point, to: Point): void {
    const [cx, cy, rx, ry] = [(l + r) / 2, (t + b) / 2, (r - l) / 2, (b - t) / 2];
    if (rx === 0 || ry === 0) return;
    const angle = ([x, y]: Point) => Math.atan2((y - cy) / ry, (x - cx) / rx);
    const a = angle(from);
    let sweep = angle(to) - a;
    if (this.s.clockwise) {
      if (sweep <= 0) sweep += 2 * Math.PI;
    } else if (sweep >= 0) {
      sweep -= 2 * Math.PI;
    }
    const { start, curves } = arcSegments(cx, cy, rx, ry, a, sweep);
    if (type === EMR.ARCTO) {
      this.segments('L', [start]);
      this.segments('C', curves);
    } else if (type === EMR.PIE) {
      const c: Point = [cx, cy];
      this.figures([[c, c, start, start, ...curves]], 'C', true);
    } else {
      this.figures([[start, ...curves]], 'C', type === EMR.CHORD);
    }
  }

  private usePath(fill: boolean, stroke: boolean): void {
    if (this.path) this.paint(this.path, fill, stroke);
    this.path = '';
  }

  private paint(d: string, fill: boolean, stroke: boolean): void {
    const { brush, evenOdd } = this.s;
    const fillAttr = fill && brush.fill !== 'none'
      ? ` fill="${brush.fill}"${evenOdd ? ' fill-rule="evenodd"' : ''}`
      : ' fill="none"';
    const strokeAttr = stroke ? this.strokeAttr() : '';
    if (fillAttr === ' fill="none"' && !strokeAttr) return;
    this.out.push(`<path d="${d}"${fillAttr}${strokeAttr}${this.clipAttr()}/>`);
  }

  private strokeAttr(): string {
    const { pen } = this.s;
    const style = pen.style & PS_STYLE_MASK;
    if (style === PS_NULL) return '';
    const m = this.matrix();
    const scale = Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2]));
    const width = pen.style & PS_GEOMETRIC ? Math.abs(pen.width) * scale : 1;
    const thin = width <= 1;
    // GDI draws thin lines one pixel wide at any size.
    let attr = ` stroke="${pen.color}" stroke-width="${thin ? 1 : num(width)}"`;
    if (thin) {
      attr += ' vector-effect="non-scaling-stroke"';
    } else {
      const cap = (pen.style >> 8) & 0xf;
      const join = (pen.style >> 12) & 0xf;
      if (cap !== 2) attr += ` stroke-linecap="${cap === 1 ? 'square' : 'round'}"`;
      if (join !== 2) attr += ` stroke-linejoin="${join === 1 ? 'bevel' : 'round'}"`;
    }
    const dashes = style === PS_USERSTYLE
      ? (pen.dashes ?? []).map(v => v * (pen.style & PS_GEOMETRIC ? scale : 1))
      : (PEN_DASHES[style] ?? []).map(v => v * (thin ? COSMETIC_DASH_UNIT : width));
    if (dashes.some(v => v > 0)) attr += ` stroke-dasharray="${dashes.map(num).join(' ')}"`;
    return attr;
  }

  private resetClip(): void {
    this.s.clipBox = null;
    this.s.clipId = '';
    this.s.clipDepth = 0;
  }

  /** Intersect the clip with a device-space path. */
  private clipTo(d: string, evenOdd: boolean): void {
    if (this.s.clipDepth >= MAX_CLIP_DEPTH) return;
    this.s.clipId = this.defineClip(d, evenOdd, this.s.clipId);
    this.s.clipDepth++;
  }

  private defineClip(d: string, evenOdd: boolean, parent: string): string {
    const key = `${d}|${evenOdd}|${parent}`;
    let id = this.clipIds.get(key);
    if (!id) {
      id = `c${this.clipIds.size}`;
      this.clipIds.set(key, id);
      this.defs.push(`<clipPath id="${id}"${parent ? ` clip-path="url(#${parent})"` : ''}>` +
        `<path d="${d}"${evenOdd ? ' clip-rule="evenodd"' : ''}/></clipPath>`);
    }
    return id;
  }

  /** A logical box as a device-space path: a parallelogram under a rotated world. */
  private quadPath(box: Box): string {
    const m = this.matrix();
    return `M${corners(box).map(p => pt(apply(m, p))).join('L')}Z`;
  }

  private fillBox(box: Box, fill: string): void {
    this.out.push(`<path d="${this.quadPath(box)}" fill="${fill}"${this.clipAttr()}/>`);
  }

  private clipToRect(box: Box): void {
    const m = this.matrix();
    if (m[1] === 0 && m[2] === 0) {
      const [x0, y0] = apply(m, [box.l, box.t]);
      const [x1, y1] = apply(m, [box.r, box.b]);
      this.s.clipBox = intersect(this.s.clipBox, {
        l: Math.min(x0, x1), t: Math.min(y0, y1), r: Math.max(x0, x1), b: Math.max(y0, y1),
      });
    } else {
      this.clipTo(this.quadPath(box), false);
    }
  }

  /** A region is a list of rectangles, already in device units. */
  private clipToRegion(rec: DataView, cbRgn: number, mode: number): void {
    if (mode !== RGN_COPY && mode !== RGN_AND) return;
    if (cbRgn === 0) {
      if (mode === RGN_COPY) this.resetClip();
      return;
    }
    const count = rec.getUint32(16 + 8, true);
    const bounds = readBox(rec, 16 + 16);
    const rects: Box[] = [];
    if (count > 1 && count <= MAX_REGION_RECTS) {
      for (let i = 0; i < count; i++) rects.push(readBox(rec, 48 + i * 16));
    }
    if (mode === RGN_COPY) this.resetClip();
    if (rects.length > 0) this.clipTo(rects.map(boxPath).join(''), false);
    else this.s.clipBox = intersect(this.s.clipBox, bounds);
  }

  private clipAttr(): string {
    const { clipBox, clipId } = this.s;
    const id = clipBox ? this.defineClip(boxPath(clipBox), false, clipId) : clipId;
    return id ? ` clip-path="url(#${id})"` : '';
  }

  private text(rec: DataView, wide: boolean): void {
    const s = this.s;
    const nChars = rec.getUint32(44, true);
    const offString = rec.getUint32(48, true);
    const options = rec.getUint32(52, true);
    const offDx = rec.getUint32(72, true);
    if ((options & ETO_OPAQUE) !== 0) {
      const box = readBox(rec, 56);
      if (box.r !== box.l && box.b !== box.t) this.fillBox(box, s.bkColor);
    }
    // Glyph indices only mean something to the font they were made with.
    if (nChars === 0 || (options & ETO_GLYPH_INDEX) !== 0) return;
    const charSize = wide ? 2 : 1;
    if (offString + nChars * charSize > rec.byteLength) return;
    let text = '';
    for (let i = 0; i < nChars; i++) {
      text += String.fromCharCode(wide ? rec.getUint16(offString + i * 2, true) : rec.getUint8(offString + i));
    }

    let advance = 0;
    const dxStep = options & ETO_PDY ? 8 : 4;
    if (offDx > 0 && offDx + nChars * dxStep <= rec.byteLength) {
      for (let i = 0; i < nChars; i++) advance += rec.getInt32(offDx + i * dxStep, true);
    }

    const updatesPos = (s.textAlign & TA_UPDATECP) !== 0;
    const ref = updatesPos ? this.pos : readPoint(rec, 36);
    if (updatesPos) this.pos = [ref[0] + advance, ref[1]];
    if (!text.trim() || this.inPath) return;

    const { font } = s;
    const cell = FONT_ASCENT + FONT_DESCENT;
    // A negative height is the em, a positive one the whole cell.
    const em = font.height < 0 ? -font.height : font.height > 0 ? font.height / cell : -DEFAULT_FONT.height;
    const m = this.matrix();
    const [x, y] = apply(m, ref);
    let [a, b, c, d] = m;
    // Text stays upright in map modes whose y axis points up.
    if (a * d - b * c < 0) [c, d] = [-c, -d];
    const scale = Math.sqrt(Math.abs(a * d - b * c));
    if (scale === 0) return;
    const angle = -font.escapement * Math.PI / 1800;
    const turn: Matrix = [Math.cos(angle), Math.sin(angle), -Math.sin(angle), Math.cos(angle), 0, 0];
    const place = multiply(turn, [a / scale, b / scale, c / scale, d / scale, x, y]);

    const size = em * scale;
    const width = advance * scale;
    const horizontal = s.textAlign & TA_HORIZONTAL.MASK;
    const vertical = s.textAlign & TA_VERTICAL.MASK;
    const baseline = vertical === TA_VERTICAL.BASELINE ? 0 : vertical === TA_VERTICAL.BOTTOM ? -FONT_DESCENT * size : FONT_ASCENT * size;
    const left = horizontal === TA_HORIZONTAL.CENTER ? -width / 2 : horizontal === TA_HORIZONTAL.RIGHT ? -width : 0;
    const clip = this.clipAttr();
    let content = '';
    if (s.bkMode === BK_OPAQUE && (options & ETO_OPAQUE) === 0 && width > 0) {
      content += `<rect x="${num(left)}" y="${num(baseline - FONT_ASCENT * size)}" width="${num(width)}" ` +
        `height="${num(cell * size)}" fill="${s.bkColor}"/>`;
    }
    const decoration = [font.underline && 'underline', font.strike && 'line-through'].filter(Boolean).join(' ');
    content += `<text y="${num(baseline)}" font-family="${escapeXml(`'${font.face}'`)}, sans-serif" font-size="${num(size)}"` +
      (font.weight >= 600 ? ' font-weight="bold"' : '') +
      (font.italic ? ' font-style="italic"' : '') +
      (decoration ? ` text-decoration="${decoration}"` : '') +
      (horizontal === TA_HORIZONTAL.CENTER ? ' text-anchor="middle"' : horizontal === TA_HORIZONTAL.RIGHT ? ' text-anchor="end"' : '') +
      // The advances keep the width even when the font is substituted.
      (width > 0 ? ` textLength="${num(width)}" lengthAdjust="spacingAndGlyphs"` : '') +
      ` xml:space="preserve" fill="${s.textColor}">${escapeXml(cleanText(text))}</text>`;
    // The clip is in device units, so it goes outside the text's own transform.
    const placed = `<g${matrixAttr(place)}>${content}</g>`;
    this.out.push(clip ? `<g${clip}>${placed}</g>` : placed);
  }

  private blockTransfer(type: number, rec: DataView): void {
    const u32 = (at: number) => rec.getUint32(at, true);
    const dest = readPoint(rec, 24);
    const size = readPoint(rec, 32);
    const hasRop = type === EMR.BITBLT || type === EMR.STRETCHBLT;
    const rop = hasRop ? u32(40) : 0;
    const dib = readDib(rec, u32(84), u32(88), u32(92), u32(96));
    if (!dib) {
      const fill = rop === ROP.PATCOPY ? this.s.brush.fill
        : rop === ROP.BLACKNESS ? '#000000' : rop === ROP.WHITENESS ? '#ffffff' : 'none';
      if (!hasRop || fill === 'none') return;
      const [l, t] = dest;
      this.fillBox({ l, t, r: l + size[0], b: t + size[1] }, fill);
      return;
    }
    const srcSize = type === EMR.BITBLT ? size : readPoint(rec, 100);
    const opacity = type === EMR.ALPHABLEND ? rec.getUint8(42) / 255 : 1;
    this.image(dib, dest, size, [...readPoint(rec, 44), ...srcSize], rop, opacity);
  }

  /** `src` is [x, y, width, height] in bitmap pixels from the top left. */
  private image(dib: Dib, dest: Point, size: Point, src: number[], rop: number, opacity: number): void {
    const [w, h] = size;
    if (w === 0 || h === 0) return;
    // A negative size mirrors the bitmap.
    const place = multiply([Math.sign(w), 0, 0, Math.sign(h), dest[0], dest[1]], this.matrix());
    const box = `width="${num(Math.abs(w))}" height="${num(Math.abs(h))}" preserveAspectRatio="none"`;
    const [sx, sy, sw, sh] = src;
    const whole = sx === 0 && sy === 0 && sw === dib.width && sh === dib.height;
    const inside = sx >= 0 && sy >= 0 && sw > 0 && sh > 0 && sx + sw <= dib.width && sy + sh <= dib.height;
    const content = whole || !inside
      ? `<image ${box} href="${dib.href}"/>`
      : `<svg ${box} viewBox="${sx} ${sy} ${sw} ${sh}">` +
        `<image width="${dib.width}" height="${dib.height}" href="${dib.href}"/></svg>`;
    // Mask and picture pairs (SRCAND then SRCPAINT) make a transparent picture.
    const blend = rop === ROP.SRCAND ? 'multiply' : rop === ROP.SRCPAINT ? 'screen' : '';
    this.out.push(`<g${this.clipAttr()}${blend ? ` style="mix-blend-mode:${blend}"` : ''}` +
      `${opacity < 1 ? ` opacity="${num(opacity)}"` : ''}><g${matrixAttr(place)}>${content}</g></g>`);
  }
}
