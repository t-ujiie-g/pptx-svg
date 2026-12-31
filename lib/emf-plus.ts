/** Plays the EMF+ records (MS-EMFPLUS) of an EMF that has no GDI version of its picture. */

import {
  apply, arcSegments, boxPath, cleanText, corners, escapeXml, matrixAttr, multiply, num, pt,
  FONT_ASCENT, FONT_DESCENT, HATCH_PATHS, IDENTITY, MAX_CLIP_DEPTH,
  type Box, type Matrix, type Point, type SvgSink,
} from './emf-svg.js';
import {
  mixArgb, parseObject, pathData, Reader,
  type Brush, type Font, type Image, type LineCap, type MetafileConverter, type Pen, type PlusObject,
  type RegionNode, type Stop, type StringFormat,
} from './emf-plus-objects.js';

export type { MetafileConverter } from './emf-plus-objects.js';

const PLUS = {
  HEADER: 0x4001, GETDC: 0x4004, OBJECT: 0x4008, CLEAR: 0x4009, FILLRECTS: 0x400a, DRAWRECTS: 0x400b,
  FILLPOLYGON: 0x400c, DRAWLINES: 0x400d, FILLELLIPSE: 0x400e, DRAWELLIPSE: 0x400f, FILLPIE: 0x4010,
  DRAWPIE: 0x4011, DRAWARC: 0x4012, FILLREGION: 0x4013, FILLPATH: 0x4014, DRAWPATH: 0x4015,
  FILLCLOSEDCURVE: 0x4016, DRAWCLOSEDCURVE: 0x4017, DRAWCURVE: 0x4018, DRAWBEZIERS: 0x4019,
  DRAWIMAGE: 0x401a, DRAWIMAGEPOINTS: 0x401b, DRAWSTRING: 0x401c, SAVE: 0x4025, RESTORE: 0x4026,
  BEGINCONTAINER: 0x4027, BEGINCONTAINERNOPARAMS: 0x4028, ENDCONTAINER: 0x4029,
  SETWORLDTRANSFORM: 0x402a, RESETWORLDTRANSFORM: 0x402b, MULTIPLYWORLDTRANSFORM: 0x402c,
  TRANSLATEWORLDTRANSFORM: 0x402d, SCALEWORLDTRANSFORM: 0x402e, ROTATEWORLDTRANSFORM: 0x402f,
  SETPAGETRANSFORM: 0x4030, RESETCLIP: 0x4031, SETCLIPRECT: 0x4032, SETCLIPPATH: 0x4033,
  SETCLIPREGION: 0x4034, DRAWDRIVERSTRING: 0x4036,
} as const;

const HEADER_SIZE = 12;
const HEADER_DUAL = 0x1;
const FLAG_SOLID_COLOR = 0x8000;
const FLAG_CONTINUED = 0x8000;
const FLAG_COMPRESSED = 0x4000;
/** By record: close the lines, append the matrix, or fill by winding. */
const FLAG_CLOSE = 0x2000;
const FLAG_APPEND = 0x2000;
const FLAG_WINDING = 0x2000;

const UNIT = { WORLD: 0, DISPLAY: 1, PIXEL: 2, POINT: 3, INCH: 4, DOCUMENT: 5, MILLIMETER: 6 };
const UNITS_PER_INCH: Record<number, number> = {
  [UNIT.POINT]: 72, [UNIT.INCH]: 1, [UNIT.DOCUMENT]: 300, [UNIT.MILLIMETER]: 25.4,
};
const DEFAULT_DPI = 96;

const COMBINE = { REPLACE: 0, INTERSECT: 1, UNION: 2, XOR: 3, EXCLUDE: 4, COMPLEMENT: 5 };
const WRAP = { FLIP_X: 1, FLIP_XY: 3, CLAMP: 4 };
const CAP = { SQUARE: 1, ROUND: 2, SQUARE_ANCHOR: 0x11, ROUND_ANCHOR: 0x12, DIAMOND_ANCHOR: 0x13, ARROW_ANCHOR: 0x14 };
/** Anchor caps around the line's end, in pen widths. */
const ANCHOR_PATHS: Record<number, string> = {
  [CAP.SQUARE_ANCHOR]: 'M-.7 -.7H.7V.7H-.7Z',
  [CAP.ROUND_ANCHOR]: 'M-1 0A1 1 0 0 1 1 0A1 1 0 0 1 -1 0Z',
  [CAP.DIAMOND_ANCHOR]: 'M-1 0L0 -1L1 0L0 1Z',
};
const ARROW_ANCHOR = { width: 2, length: 1.73 };
const JOIN = { BEVEL: 1, ROUND: 2 };

/** Share of the fore color in the percent hatches (HatchStyle05Percent … HatchStyle90Percent). */
const PERCENT_HATCHES = [0.05, 0.1, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7, 0.75, 0.8, 0.9];
const FIRST_PERCENT_HATCH = 6;
/** The other line hatches, as the basic style with the same direction. */
const LINE_HATCHES: Record<number, number> = {
  18: 2, 19: 3, 20: 2, 21: 3, 22: 2, 23: 3, 24: 1, 25: 0, 26: 1, 27: 0, 28: 1, 29: 0, 30: 2, 31: 3, 32: 0, 33: 1, 48: 4,
};

const DRIVER_STRING_CMAP = 0x1;
const DRIVER_STRING_REALIZED_ADVANCE = 0x4;
const LINE_SPACING = 1.15;
/** Estimated widths are rough: a line only wraps when it is clearly too long. */
const WRAP_TOLERANCE = 1.15;
const MAX_STATES = 1_000;
const EMPTY_PATH = 'M0 0Z';

/** Shapes a clip is the intersection of, in device units; none of them = no clip. */
type Clip = Array<{ d: string; evenOdd: boolean; box?: Box }>;

interface State {
  world: Matrix; pageUnit: number; pageScale: number;
  /** Page to device for the containers entered so far, and their clip. */
  base: Matrix; baseClip: Clip;
  clip: Clip;
}

/** Whether a comment's EMF+ records start a file without a GDI version of the picture. */
export function isEmfPlusOnly(records: DataView): boolean {
  return records.byteLength >= HEADER_SIZE && records.getUint16(0, true) === PLUS.HEADER &&
    (records.getUint16(2, true) & HEADER_DUAL) === 0;
}

export class EmfPlusPlayer {
  private readonly objects = new Map<number, PlusObject>();
  private readonly imageIds = new Map<Image, string>();
  private readonly saved: Array<{ index: number; state: State }> = [];
  private continued: { key: number; total: number; size: number; chunks: Uint8Array[] } | null = null;
  private dpi: Point = [DEFAULT_DPI, DEFAULT_DPI];
  private s: State = { world: IDENTITY, pageUnit: UNIT.DISPLAY, pageScale: 1, base: IDENTITY, baseClip: [], clip: [] };

  constructor(
    private readonly sink: SvgSink,
    private readonly frame: Box,
    private readonly convertMetafile: MetafileConverter,
  ) {}

  /** Play one comment's records. Returns whether the GDI records after it draw, too. */
  play(records: DataView): boolean {
    let gdiDraws = false;
    let offset = 0;
    while (offset + HEADER_SIZE <= records.byteLength && !this.sink.full) {
      const type = records.getUint16(offset, true);
      const flags = records.getUint16(offset + 2, true);
      const size = records.getUint32(offset + 4, true);
      const dataSize = records.getUint32(offset + 8, true);
      if (size < HEADER_SIZE || offset + size > records.byteLength) break;
      const data = new DataView(records.buffer, records.byteOffset + offset + HEADER_SIZE,
        Math.min(dataSize, size - HEADER_SIZE));
      gdiDraws = type === PLUS.GETDC;
      try {
        this.record(type, flags, data);
      } catch {
        // A damaged record is skipped, not the whole picture.
      }
      offset += size;
    }
    return gdiDraws;
  }

  /** World units to device pixels. */
  private matrix(): Matrix {
    const { world, pageUnit, pageScale, base } = this.s;
    const [kx, ky] = [0, 1].map(axis => this.pixels(pageUnit, axis) * pageScale);
    return multiply(multiply(world, [kx, 0, 0, ky, 0, 0]), base);
  }

  /** Device pixels per unit. */
  private pixels(unit: number, axis: number): number {
    const perInch = UNITS_PER_INCH[unit];
    return perInch ? this.dpi[axis] / perInch : 1;
  }

  private record(type: number, flags: number, data: DataView): void {
    const r = new Reader(data);
    const s = this.s;
    const id = flags & 0xff;
    const compressed = (flags & FLAG_COMPRESSED) !== 0;
    const transform = (m: Matrix) => {
      s.world = flags & FLAG_APPEND ? multiply(s.world, m) : multiply(m, s.world);
    };
    switch (type) {
      case PLUS.HEADER: {
        r.skip(8); // version, flags
        const dpi: Point = [r.u32(), r.u32()];
        if (dpi[0] > 0 && dpi[1] > 0) this.dpi = dpi;
        break;
      }
      case PLUS.OBJECT: this.object(flags, r); break;

      case PLUS.SETWORLDTRANSFORM: s.world = r.matrix(); break;
      case PLUS.RESETWORLDTRANSFORM: s.world = IDENTITY; break;
      case PLUS.MULTIPLYWORLDTRANSFORM: transform(r.matrix()); break;
      case PLUS.TRANSLATEWORLDTRANSFORM: transform([1, 0, 0, 1, r.f32(), r.f32()]); break;
      case PLUS.SCALEWORLDTRANSFORM: transform([r.f32(), 0, 0, r.f32(), 0, 0]); break;
      case PLUS.ROTATEWORLDTRANSFORM: {
        const angle = r.f32() * Math.PI / 180;
        transform([Math.cos(angle), Math.sin(angle), -Math.sin(angle), Math.cos(angle), 0, 0]);
        break;
      }
      case PLUS.SETPAGETRANSFORM:
        s.pageScale = r.f32();
        s.pageUnit = id;
        break;

      case PLUS.SAVE: this.save(r.u32()); break;
      case PLUS.RESTORE:
      case PLUS.ENDCONTAINER:
        this.restore(r.u32());
        break;
      case PLUS.BEGINCONTAINER: {
        const dest = r.rect();
        const src = r.rect();
        const [kx, ky] = [0, 1].map(axis => this.pixels(id, axis));
        const [sx, sy] = [(dest.r - dest.l) / ((src.r - src.l) * kx), (dest.b - dest.t) / ((src.b - src.t) * ky)];
        this.enterContainer(r.u32(), [sx, 0, 0, sy, dest.l - src.l * kx * sx, dest.t - src.t * ky * sy]);
        break;
      }
      case PLUS.BEGINCONTAINERNOPARAMS: this.enterContainer(r.u32(), IDENTITY); break;

      case PLUS.RESETCLIP: s.clip = s.baseClip; break;
      case PLUS.SETCLIPRECT: this.setClip(flags, { rect: r.rect() }); break;
      case PLUS.SETCLIPPATH:
      case PLUS.SETCLIPREGION: {
        const shape = this.shape(id);
        if (shape) this.setClip(flags, shape);
        break;
      }

      case PLUS.CLEAR:
        this.paint(boxPath(this.frame), { kind: 'brush', type: 'solid', argb: r.u32() }, true);
        break;
      case PLUS.FILLRECTS: {
        const brush = this.brush(flags, r.u32());
        this.paint(this.rects(r, r.u32(), compressed), brush, false);
        break;
      }
      case PLUS.DRAWRECTS: this.stroke(this.rects(r, r.u32(), compressed), id); break;
      case PLUS.FILLPOLYGON: {
        const brush = this.brush(flags, r.u32());
        this.paint(this.lines(r.points(r.u32(), flags), true), brush, true);
        break;
      }
      case PLUS.DRAWLINES:
        this.stroke(this.lines(r.points(r.u32(), flags), (flags & FLAG_CLOSE) !== 0), id);
        break;
      case PLUS.FILLELLIPSE: {
        const brush = this.brush(flags, r.u32());
        this.paint(this.arc(r.rect(compressed), 0, 360, 'chord'), brush, true);
        break;
      }
      case PLUS.DRAWELLIPSE: this.stroke(this.arc(r.rect(compressed), 0, 360, 'chord'), id); break;
      case PLUS.FILLPIE: {
        const brush = this.brush(flags, r.u32());
        const [start, sweep] = r.floats(2);
        this.paint(this.arc(r.rect(compressed), start, sweep, 'pie'), brush, true);
        break;
      }
      case PLUS.DRAWPIE:
      case PLUS.DRAWARC: {
        const [start, sweep] = r.floats(2);
        this.stroke(this.arc(r.rect(compressed), start, sweep, type === PLUS.DRAWPIE ? 'pie' : 'open'), id);
        break;
      }
      case PLUS.FILLREGION:
      case PLUS.FILLPATH: {
        const brush = this.brush(flags, r.u32());
        const shape = this.shape(id);
        if (shape) this.fillShape(shape, brush);
        break;
      }
      case PLUS.DRAWPATH: {
        const path = this.objects.get(id);
        if (path?.kind === 'path') this.stroke(pathData(path, this.matrix()), r.u32());
        break;
      }
      case PLUS.FILLCLOSEDCURVE: {
        const brush = this.brush(flags, r.u32());
        const tension = r.f32();
        this.paint(this.curve(r.points(r.u32(), flags), tension, true), brush, (flags & FLAG_WINDING) === 0);
        break;
      }
      case PLUS.DRAWCLOSEDCURVE: {
        const tension = r.f32();
        this.stroke(this.curve(r.points(r.u32(), flags), tension, true), id);
        break;
      }
      case PLUS.DRAWCURVE: {
        const tension = r.f32();
        const first = r.u32();
        const segments = r.u32();
        this.stroke(this.curve(r.points(r.u32(), flags), tension, false, first, segments), id);
        break;
      }
      case PLUS.DRAWBEZIERS: this.stroke(this.beziers(r.points(r.u32(), flags)), id); break;

      case PLUS.DRAWIMAGE:
      case PLUS.DRAWIMAGEPOINTS: {
        const image = this.objects.get(id);
        if (image?.kind !== 'image') break;
        r.skip(8); // image attributes, source unit
        const src = r.rect();
        if (type === PLUS.DRAWIMAGE) {
          const { l, t, r: right, b } = r.rect(compressed);
          this.image(image, src, [l, t], [right, t], [l, b]);
        } else {
          const [topLeft, topRight, bottomLeft] = r.points(r.u32(), flags);
          this.image(image, src, topLeft, topRight, bottomLeft);
        }
        break;
      }
      case PLUS.DRAWSTRING: {
        const brush = this.brush(flags, r.u32());
        const format = this.objects.get(r.u32());
        const length = r.u32();
        const box = r.rect();
        const font = this.objects.get(id);
        if (font?.kind === 'font') this.string(readUtf16(r, length), font, brush, box, format?.kind === 'format' ? format : null);
        break;
      }
      case PLUS.DRAWDRIVERSTRING: {
        const font = this.objects.get(id);
        if (font?.kind === 'font') this.driverString(r, font, this.brush(flags, r.u32()));
        break;
      }
    }
  }

  /** Store an object, first joining it when it is spread over several records. */
  private object(flags: number, r: Reader): void {
    const key = flags & 0x7fff;
    if (this.continued && this.continued.key !== key) this.continued = null;
    let data: DataView;
    if (flags & FLAG_CONTINUED || this.continued) {
      const total = flags & FLAG_CONTINUED ? r.u32() : 0;
      this.continued ??= { key, total, size: 0, chunks: [] };
      const { continued } = this;
      const chunk = r.bytes(r.remaining);
      continued.chunks.push(chunk);
      continued.size += chunk.length;
      if (flags & FLAG_CONTINUED && continued.size < continued.total) return;
      this.continued = null;
      const joined = new Uint8Array(continued.size);
      let at = 0;
      for (const part of continued.chunks) {
        joined.set(part, at);
        at += part.length;
      }
      data = new DataView(joined.buffer);
    } else {
      data = r.view;
    }
    const id = flags & 0xff;
    // An object that can't be read must not leave the previous one with its id in use.
    this.objects.delete(id);
    const object = parseObject((flags >> 8) & 0x7f, data, this.convertMetafile);
    if (object) this.objects.set(id, object);
  }

  private save(index: number): void {
    if (this.saved.length < MAX_STATES) this.saved.push({ index, state: { ...this.s } });
  }

  private restore(index: number): void {
    const at = this.saved.map(entry => entry.index).lastIndexOf(index);
    if (at < 0) return;
    this.s = this.saved[at].state;
    this.saved.length = at;
  }

  /** `placement` maps the container's units to the current world. */
  private enterContainer(index: number, placement: Matrix): void {
    this.save(index);
    const base = multiply(placement, this.matrix());
    this.s = { world: IDENTITY, pageUnit: UNIT.DISPLAY, pageScale: 1, base, baseClip: this.s.clip, clip: this.s.clip };
  }

  private brush(flags: number, value: number): Brush | null {
    if (flags & FLAG_SOLID_COLOR) return { kind: 'brush', type: 'solid', argb: value };
    const brush = this.objects.get(value);
    return brush?.kind === 'brush' ? brush : null;
  }

  /** The path or region object `id` as a region. */
  private shape(id: number): RegionNode | null {
    const object = this.objects.get(id);
    if (object?.kind === 'path') return { path: object };
    return object?.kind === 'region' ? object.node : null;
  }

  private setClip(flags: number, shape: RegionNode): void {
    const mode = (flags >> 8) & 0xf;
    const next = this.region(shape);
    const { s } = this;
    s.clip = mode === COMBINE.REPLACE
      ? intersectClips(s.baseClip, next)
      : this.combine(mode, s.clip, next);
  }

  private region(node: RegionNode): Clip {
    if (node === 'infinite') return [];
    if (node === 'empty') return [{ d: EMPTY_PATH, evenOdd: false }];
    if ('path' in node) return [{ d: pathData(node.path, this.matrix()) || EMPTY_PATH, evenOdd: true }];
    if ('rect' in node) {
      const points = corners(node.rect).map(p => apply(this.matrix(), p));
      const [[x0, y0], [x1, y1], [x2, y2]] = points;
      if (y0 === y1 && x1 === x2) {
        const box = { l: Math.min(x0, x1), t: Math.min(y0, y2), r: Math.max(x0, x1), b: Math.max(y0, y2) };
        return [{ d: boxPath(box), evenOdd: false, box }];
      }
      return [{ d: `M${points.map(pt).join('L')}Z`, evenOdd: false }];
    }
    return this.combine(node.op, this.region(node.left), this.region(node.right));
  }

  /** SVG only intersects clips; the other modes are exact for single shapes, else they clip less. */
  private combine(mode: number, a: Clip, b: Clip): Clip {
    const outside = (shape: Clip[number]) => ({ d: boxPath(this.frame) + shape.d, evenOdd: true });
    switch (mode) {
      case COMBINE.INTERSECT: return intersectClips(a, b);
      case COMBINE.UNION:
        return a.length === 1 && b.length === 1 ? [{ d: a[0].d + b[0].d, evenOdd: false }] : [];
      case COMBINE.XOR:
        if (a.length === 0) return this.combine(COMBINE.EXCLUDE, a, b);
        if (b.length === 0) return this.combine(COMBINE.EXCLUDE, b, a);
        return a.length === 1 && b.length === 1 ? [{ d: a[0].d + b[0].d, evenOdd: true }] : [];
      case COMBINE.EXCLUDE:
        if (b.length === 0) return [{ d: EMPTY_PATH, evenOdd: false }];
        return b.length === 1 ? [...a, outside(b[0])] : a;
      case COMBINE.COMPLEMENT: return this.combine(COMBINE.EXCLUDE, b, a);
      default: return a;
    }
  }

  private clipAttr(clip: Clip = this.s.clip): string {
    let id = '';
    for (const { d, evenOdd } of clip.slice(0, MAX_CLIP_DEPTH)) id = this.sink.defineClip(d, evenOdd, id);
    return id ? ` clip-path="url(#${id})"` : '';
  }

  private rects(r: Reader, count: number, compressed: boolean): string {
    let d = '';
    for (let i = 0; i < count; i++) d += this.lines(corners(r.rect(compressed)), true);
    return d;
  }

  private lines(points: Point[], closed: boolean): string {
    if (points.length < 2) return '';
    const m = this.matrix();
    return `M${points.map(p => pt(apply(m, p))).join('L')}${closed ? 'Z' : ''}`;
  }

  private beziers(points: Point[]): string {
    if (points.length < 4) return '';
    const m = this.matrix();
    const [first, ...rest] = points.map(p => pt(apply(m, p)));
    rest.length -= rest.length % 3;
    return `M${first}C${rest.join(' ')}`;
  }

  /** Angles are in degrees, clockwise, as seen on the ellipse. */
  private arc({ l, t, r, b }: Box, start: number, sweep: number, shape: 'open' | 'chord' | 'pie'): string {
    const [cx, cy, rx, ry] = [(l + r) / 2, (t + b) / 2, (r - l) / 2, (b - t) / 2];
    if (!Number.isFinite(start) || !Number.isFinite(sweep)) return '';
    const parametric = (degrees: number) => {
      const turns = Math.round(degrees / 360);
      const a = (degrees - turns * 360) * Math.PI / 180;
      return Math.atan2(rx * Math.sin(a), ry * Math.cos(a)) + turns * 2 * Math.PI;
    };
    const from = parametric(start);
    const full = Math.abs(sweep) >= 360;
    const arc = arcSegments(cx, cy, rx, ry, from, full ? 2 * Math.PI : parametric(start + sweep) - from);
    const m = this.matrix();
    const curves = `${pt(apply(m, arc.start))}C${arc.curves.map(p => pt(apply(m, p))).join(' ')}`;
    if (shape === 'pie' && !full) return `M${pt(apply(m, [cx, cy]))}L${curves}Z`;
    return `M${curves}${shape === 'open' && !full ? '' : 'Z'}`;
  }

  /** A cardinal spline through the points: `tension` 0 gives straight lines. */
  private curve(points: Point[], tension: number, closed: boolean, first = 0, segments = Infinity): string {
    const n = points.length;
    if (n < 2) return '';
    const at = (i: number) => points[closed ? (i + n) % n : Math.max(0, Math.min(n - 1, i))];
    const control = (i: number, sign: number): Point => {
      const [before, [x, y], after] = [at(i - 1), at(i), at(i + 1)];
      return [x + sign * tension * (after[0] - before[0]) / 3, y + sign * tension * (after[1] - before[1]) / 3];
    };
    const last = Math.min(closed ? n : n - 1, first + segments);
    if (first >= last) return '';
    const path = [at(first)];
    for (let i = first; i < last; i++) path.push(control(i, 1), control(i + 1, -1), at(i + 1));
    return this.beziers(path) + (closed ? 'Z' : '');
  }

  private fillShape(shape: RegionNode, brush: Brush | null): void {
    if (typeof shape !== 'string' && 'path' in shape) {
      this.paint(pathData(shape.path, this.matrix()), brush, true);
    } else {
      this.paint(boxPath(this.frame), brush, false, intersectClips(this.s.clip, this.region(shape)));
    }
  }

  private paint(d: string, brush: Brush | null, evenOdd: boolean, clip = this.s.clip): void {
    const fill = brush && d ? this.paintAttr('fill', brush) : '';
    if (fill) this.sink.draw(`<path d="${d}"${fill}${evenOdd ? ' fill-rule="evenodd"' : ''}${this.clipAttr(clip)}/>`);
  }

  private stroke(d: string, penId: number): void {
    const pen = this.objects.get(penId);
    if (!d || pen?.kind !== 'pen') return;
    const color = this.paintAttr('stroke', pen.brush);
    if (color) this.sink.draw(`<path d="${d}" fill="none"${color}${this.penAttr(pen)}${this.clipAttr()}/>`);
  }

  private penAttr(pen: Pen): string {
    const scale = pen.unit === UNIT.WORLD ? scaleOf(this.matrix()) : this.pixels(pen.unit, 0) * this.s.pageScale;
    const width = Math.max(1, Math.abs(pen.width) * scale);
    let attr = ` stroke-width="${num(width)}"`;
    if (width === 1) attr += ' vector-effect="non-scaling-stroke"';
    const hasDashes = pen.dashes.some(v => v > 0);
    const cap = hasDashes ? pen.dashCap : pen.start.type;
    if (cap === CAP.ROUND) attr += ' stroke-linecap="round"';
    else if (cap === CAP.SQUARE) attr += ' stroke-linecap="square"';
    if (pen.join === JOIN.BEVEL) attr += ' stroke-linejoin="bevel"';
    else if (pen.join === JOIN.ROUND) attr += ' stroke-linejoin="round"';
    else if (pen.miterLimit >= 1) attr += ` stroke-miterlimit="${num(pen.miterLimit)}"`;
    if (hasDashes) {
      attr += ` stroke-dasharray="${pen.dashes.map(v => num(Math.abs(v) * width)).join(' ')}"`;
      if (pen.dashOffset) attr += ` stroke-dashoffset="${num(pen.dashOffset * width)}"`;
    }
    return attr + this.marker('marker-start', pen.start, pen.brush) + this.marker('marker-end', pen.end, pen.brush);
  }

  private marker(name: string, cap: LineCap, brush: Brush): string {
    const arrow = cap.arrow ?? (cap.type === CAP.ARROW_ANCHOR ? ARROW_ANCHOR : null);
    let shape = cap.shape ? pathData(cap.shape, [0, -1, 1, 0, 0, 0]) : ANCHOR_PATHS[cap.type];
    const color = flatColor(brush);
    const attrs = cap.shape && !cap.isFilled ? ` fill="none"${colorAttr('stroke', color)}` : colorAttr('fill', color);
    if (arrow && arrow.width > 0) {
      // Moved forward until the arrow is as wide as the line, whose end would cover the tip.
      const tip = Math.min(1, 1 / arrow.width) * arrow.length;
      shape = `M${num(tip)} 0L${num(tip - arrow.length)} ${num(-arrow.width / 2)}V${num(arrow.width / 2)}Z`;
    }
    if (!shape) return '';
    const id = this.sink.define('m', newId => `<marker id="${newId}" orient="auto-start-reverse" overflow="visible">` +
      `<path d="${shape}"${attrs}/></marker>`);
    return ` ${name}="url(#${id})"`;
  }

  /** The attributes that paint with a brush, or "" when it is fully transparent. */
  private paintAttr(name: 'fill' | 'stroke', brush: Brush): string {
    switch (brush.type) {
      case 'solid': return brush.argb >>> 24 ? colorAttr(name, brush.argb) : '';
      case 'hatch': {
        const hatch = HATCH_PATHS[LINE_HATCHES[brush.style] ?? brush.style];
        if (!hatch) return colorAttr(name, flatColor(brush));
        return ` ${name}="${this.sink.definePattern(8, 8, `<rect width="8" height="8"${colorAttr('fill', brush.back)}/>` +
          `<path d="${hatch}"${colorAttr('stroke', brush.fore)}/>`)}"`;
      }
      case 'texture': {
        const { image, transform } = brush;
        const place = matrixAttr(multiply(transform, this.matrix()), 'patternTransform');
        return ` ${name}="${this.sink.definePattern(image.width, image.height, this.useImage(image), place)}"`;
      }
      case 'linear': {
        const { l, t, r, b } = brush.rect;
        const place = multiply(multiply([r - l, 0, 0, b - t || 1, l, t], brush.transform), this.matrix());
        const reflects = brush.wrap === WRAP.FLIP_X || brush.wrap === WRAP.FLIP_XY;
        const spread = brush.wrap === WRAP.CLAMP ? '' : ` spreadMethod="${reflects ? 'reflect' : 'repeat'}"`;
        return this.gradient(name, 'linearGradient', `x1="0" y1="0" x2="1" y2="0"${spread}`, place, brush.stops);
      }
      case 'radial': {
        const { l, t, r, b } = brush.bounds;
        const [cx, cy, rx, ry] = [(l + r) / 2, (t + b) / 2, (r - l) / 2, (b - t) / 2];
        const place = multiply(multiply([rx, 0, 0, ry, cx, cy], brush.transform), this.matrix());
        const focus = `fx="${num((brush.center[0] - cx) / rx)}" fy="${num((brush.center[1] - cy) / ry)}"`;
        return this.gradient(name, 'radialGradient', `cx="0" cy="0" r="1" ${focus}`, place, brush.stops);
      }
    }
  }

  private gradient(name: string, element: string, geometry: string, place: Matrix, stops: Stop[]): string {
    const content = stops.map(({ pos, argb }) => `<stop offset="${num(pos)}"${colorAttr('stop-color', argb, 'stop-opacity')}/>`).join('');
    const transform = matrixAttr(place, 'gradientTransform');
    const id = this.sink.define('g', newId =>
      `<${element} id="${newId}" gradientUnits="userSpaceOnUse" ${geometry}${transform}>${content}</${element}>`);
    return ` ${name}="url(#${id})"`;
  }

  /** A reference to the image, which is only written once however often it is drawn. */
  private useImage(image: Image): string {
    let id = this.imageIds.get(image);
    if (!id) {
      id = this.sink.define('i', newId => `<image id="${newId}" width="${num(image.width)}" height="${num(image.height)}" ` +
        `preserveAspectRatio="none" href="${image.href}"/>`);
      this.imageIds.set(image, id);
    }
    return `<use href="#${id}"/>`;
  }

  /** Draw the part `src` of an image into the parallelogram that three corners give. */
  private image(image: Image, src: Box, topLeft: Point, topRight: Point, bottomLeft: Point): void {
    let { l, t, r, b } = src;
    let content = this.useImage(image);
    const inside = l >= 0 && t >= 0 && r > l && b > t && r <= image.width + 1 && b <= image.height + 1;
    // A metafile's source rectangle is in its own units, and is all of it in practice.
    if (image.isMetafile || !inside) {
      [l, t, r, b] = [0, 0, image.width, image.height];
    } else if (l > 0 || t > 0 || r < image.width || b < image.height) {
      const [x, y, w, h] = [l, t, r - l, b - t].map(num);
      content = `<svg x="${x}" y="${y}" width="${w}" height="${h}" viewBox="${x} ${y} ${w} ${h}">${content}</svg>`;
    }
    const [w, h] = [r - l, b - t];
    const [ax, ay] = [(topRight[0] - topLeft[0]) / w, (topRight[1] - topLeft[1]) / w];
    const [bx, by] = [(bottomLeft[0] - topLeft[0]) / h, (bottomLeft[1] - topLeft[1]) / h];
    const place = multiply(
      [ax, ay, bx, by, topLeft[0] - l * ax - t * bx, topLeft[1] - l * ay - t * by], this.matrix());
    this.sink.draw(`<g${this.clipAttr()}><g${matrixAttr(place)}>${content}</g></g>`);
  }

  /** The em size in world units; the page's scale applies whatever the font's unit is. */
  private emSize({ size, unit }: Font): number {
    return unit === UNIT.WORLD ? size : size * this.pixels(unit, 1) / this.pixels(this.s.pageUnit, 1);
  }

  private string(text: string, font: Font, brush: Brush | null, box: Box, format: StringFormat | null): void {
    const em = this.emSize(font);
    const vertical = format?.vertical ?? false;
    let [width, height] = [box.r - box.l, box.b - box.t];
    let place: Matrix = [1, 0, 0, 1, box.l, box.t];
    if (vertical) {
      place = [0, 1, -1, 0, box.r, box.t];
      [width, height] = [height, width];
    }
    const wraps = width > 0 && !format?.noWrap;
    const lines = text.replace(/\r\n?/g, '\n').replace(/\n+$/, '').split('\n')
      .flatMap(line => (wraps ? wrapLine(line, width / em * WRAP_TOLERANCE) : [line]));

    const flip = (align: number) => (format?.rtl ? 2 - align : align);
    const align = flip(format?.align ?? 0);
    const margins = [format?.leading ?? 0, format?.trailing ?? 0].map(v => v * em);
    const x = align === 1 ? width / 2 : align === 2 ? width - margins[1] : margins[0];
    const anchor = align === 1 ? ' text-anchor="middle"' : align === 2 ? ' text-anchor="end"' : '';
    const top = (height - lines.length * LINE_SPACING * em) * (format?.lineAlign ?? 0) / 2;
    this.text(font, em, brush, multiply(place, this.matrix()), lines.map((line, i) => ({
      text: line, attrs: anchor, x: [x], y: [top + (i * LINE_SPACING + FONT_ASCENT) * em],
    })));
  }

  /** Characters placed one by one, with their baseline origins in world units. */
  private driverString(r: Reader, font: Font, brush: Brush | null): void {
    const options = r.u32();
    const hasMatrix = r.u32() !== 0;
    const count = r.u32();
    // Glyph indices only mean something to the font they were made with.
    if (count === 0 || (options & DRIVER_STRING_CMAP) === 0) return;
    const text = readUtf16(r, count);
    const points = r.points((options & DRIVER_STRING_REALIZED_ADVANCE) !== 0 ? 1 : count, 0);
    let place = this.matrix();
    let at = points;
    if (hasMatrix) {
      // The matrix turns the glyphs, not their positions.
      const [a, b, c, d] = r.matrix();
      const det = a * d - b * c;
      place = multiply([a, b, c, d, 0, 0], place);
      at = points.map(([x, y]) => [(d * x - c * y) / det, (a * y - b * x) / det]);
    }
    this.text(font, this.emSize(font), brush, place, [{ text, attrs: '', x: at.map(p => p[0]), y: at.map(p => p[1]) }]);
  }

  private text(font: Font, em: number, brush: Brush | null, m: Matrix,
    lines: Array<{ text: string; attrs: string; x: number[]; y: number[] }>): void {
    // Sizes are written in device units, since browsers don't draw very small fonts well.
    const k = scaleOf(m);
    const color = brush ? flatColor(brush) : 0;
    if (!(k > 0) || !(color >>> 24)) return;
    const decoration = [font.underline && 'underline', font.strike && 'line-through'].filter(Boolean).join(' ');
    const face = cleanText(font.face).replace(/['"\\,;]/g, '') || 'Arial';
    const fontAttrs = ` font-family="${escapeXml(`'${face}'`)}, sans-serif" font-size="${num(em * k)}"` +
      (font.bold ? ' font-weight="bold"' : '') + (font.italic ? ' font-style="italic"' : '') +
      (decoration ? ` text-decoration="${decoration}"` : '') + colorAttr('fill', color);
    const list = (values: number[]) => values.map(v => num(v * k)).join(' ');
    const content = lines.filter(line => line.text.trim()).map(line =>
      `<text x="${list(line.x)}" y="${list(line.y)}"` +
      `${line.attrs}${fontAttrs} xml:space="preserve">${escapeXml(cleanText(line.text))}</text>`).join('');
    if (!content) return;
    const [a, b, c, d, e, f] = m;
    this.sink.draw(`<g${this.clipAttr()}><g${matrixAttr([a / k, b / k, c / k, d / k, e, f])}>${content}</g></g>`);
  }
}

function intersectClips(a: Clip, b: Clip): Clip {
  const last = a[a.length - 1];
  const [first, ...rest] = b;
  if (!last?.box || !first?.box) return [...a, ...b];
  const l = Math.max(last.box.l, first.box.l);
  const t = Math.max(last.box.t, first.box.t);
  const box = { l, t, r: Math.max(l, Math.min(last.box.r, first.box.r)), b: Math.max(t, Math.min(last.box.b, first.box.b)) };
  return [...a.slice(0, -1), { d: boxPath(box), evenOdd: false, box }, ...rest];
}

function scaleOf(m: Matrix): number {
  return Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2]));
}

function colorAttr(name: string, argb: number, opacityName = `${name}-opacity`): string {
  const alpha = argb >>> 24;
  return ` ${name}="#${(argb & 0xffffff).toString(16).padStart(6, '0')}"` +
    (alpha < 255 ? ` ${opacityName}="${num(alpha / 255)}"` : '');
}

/** One color for a brush, where a gradient or pattern can't be used. */
function flatColor(brush: Brush): number {
  switch (brush.type) {
    case 'solid': return brush.argb;
    case 'hatch': return mixArgb(brush.back, brush.fore, PERCENT_HATCHES[brush.style - FIRST_PERCENT_HATCH] ?? 0.5);
    case 'texture': return 0xff808080;
    default: return mixArgb(brush.stops[0]?.argb ?? 0, brush.stops[brush.stops.length - 1]?.argb ?? 0, 0.5);
  }
}

function readUtf16(r: Reader, length: number): string {
  let text = '';
  for (let i = 0; i < length; i++) text += String.fromCharCode(r.u16());
  return text;
}

/** A character's rough advance in ems. */
function charWidth(ch: string): number {
  const code = ch.codePointAt(0)!;
  if (code >= 0x1100) return 1;
  if ("iljtfrI.,:;'!|()[] ".includes(ch)) return 0.3;
  return ch >= 'A' && ch <= 'Z' || ch === 'm' || ch === 'w' ? 0.7 : 0.53;
}

/** Break a line at spaces, or between East Asian characters, to fit `max` ems. */
function wrapLine(line: string, max: number): string[] {
  const lines: string[] = [];
  let current = '';
  let width = 0;
  for (const word of line.match(/[\u1100-\uffff]|[^\s\u1100-\uffff]+\s*|\s+/g) ?? []) {
    const visible = [...word.trimEnd()].reduce((sum, ch) => sum + charWidth(ch), 0);
    if (current && width + visible > max) {
      lines.push(current.trimEnd());
      current = '';
      width = 0;
    }
    current += word;
    width += visible + (word.length - word.trimEnd().length) * charWidth(' ');
  }
  return [...lines, current];
}
