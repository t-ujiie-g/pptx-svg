/** Geometry and SVG output shared by the EMF and EMF+ players. */

export type Point = [number, number];
/** [a, b, c, d, e, f]: x' = a·x + c·y + e, y' = b·x + d·y + f */
export type Matrix = [number, number, number, number, number, number];
export type Box = { l: number; t: number; r: number; b: number };

export const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];
export const QUARTER_TURN = Math.PI / 2;
/** Arial's ascent and descent per em: the font's own metrics are not in the file. */
export const FONT_ASCENT = 0.905;
export const FONT_DESCENT = 0.212;
const MAX_ELEMENTS = 200_000;
/** Characters of markup: a small file can draw one long path many times. */
const MAX_MARKUP = 64_000_000;
/** Clip paths nested in each other; browsers resolve the chain recursively. */
export const MAX_CLIP_DEPTH = 32;

/** Hatch brush lines in an 8×8 tile, by hatch style (HS_HORIZONTAL … HS_DIAGCROSS). */
export const HATCH_PATHS = [
  'M0 4H8', 'M4 0V8', 'M0 0L8 8', 'M0 8L8 0', 'M0 4H8M4 0V8', 'M0 0L8 8M0 8L8 0',
];

/** `m` applied first, then `n`. */
export function multiply(m: Matrix, n: Matrix): Matrix {
  return [
    m[0] * n[0] + m[1] * n[2], m[0] * n[1] + m[1] * n[3],
    m[2] * n[0] + m[3] * n[2], m[2] * n[1] + m[3] * n[3],
    m[4] * n[0] + m[5] * n[2] + n[4], m[4] * n[1] + m[5] * n[3] + n[5],
  ];
}

export function apply(m: Matrix, [x, y]: Point): Point {
  return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
}

/** A coordinate or length for SVG. Throws on NaN/Infinity, which skips the record. */
export function num(v: number): string {
  if (!Number.isFinite(v)) throw new RangeError('not a finite number');
  return String(Math.round(v * 1000) / 1000);
}

export function matrixAttr(m: Matrix, name = 'transform'): string {
  if (!m.every(Number.isFinite)) throw new RangeError('not a finite matrix');
  return ` ${name}="matrix(${m.map(v => Number(v.toPrecision(7))).join(' ')})"`;
}

export function pt(p: Point): string {
  return `${num(p[0])} ${num(p[1])}`;
}

export function escapeXml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

/** Characters XML 1.0 forbids would make the whole SVG unreadable. */
export function cleanText(s: string): string {
  return s.replace(/[\u0000-\u001f\ufffe\uffff]/g, ' ')
    .replace(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '\ufffd');
}

/** Bézier segments along an ellipse from angle `from` over `sweep` (radians, y down). */
export function arcSegments(cx: number, cy: number, rx: number, ry: number, from: number, sweep: number): { start: Point; curves: Point[] } {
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

export function corners({ l, t, r, b }: Box): Point[] {
  return [[l, t], [r, t], [r, b], [l, b]];
}

export function boxPath({ l, t, r, b }: Box): string {
  return `M${num(l)} ${num(t)}H${num(r)}V${num(b)}H${num(l)}Z`;
}

/** Collects the markup and definitions of one picture. */
export class SvgSink {
  private readonly out: string[] = [];
  private readonly defs: string[] = [];
  private readonly clipIds = new Map<string, string>();
  private markup = 0;

  get full(): boolean {
    return this.out.length + this.defs.length >= MAX_ELEMENTS || this.markup >= MAX_MARKUP;
  }

  draw(markup: string): void {
    if (this.full) return;
    this.markup += markup.length;
    this.out.push(markup);
  }

  /** Add a definition, given its new id, and return that id. */
  define(prefix: string, build: (id: string) => string): string {
    const id = `${prefix}${this.defs.length}`;
    if (this.full) return id;
    const markup = build(id);
    this.markup += markup.length;
    this.defs.push(markup);
    return id;
  }

  definePattern(width: number, height: number, content: string, transform = ''): string {
    const id = this.define('p', newId => `<pattern id="${newId}" width="${num(width)}" height="${num(height)}" ` +
      `patternUnits="userSpaceOnUse"${transform}>${content}</pattern>`);
    return `url(#${id})`;
  }

  /** A `<clipPath>` for a device-space path, inside the clip `parent` if there is one. */
  defineClip(d: string, evenOdd: boolean, parent: string): string {
    const key = `${d}|${evenOdd}|${parent}`;
    let id = this.clipIds.get(key);
    if (!id) {
      id = `c${this.clipIds.size}`;
      this.clipIds.set(key, id);
      this.define('', () => `<clipPath id="${id}"${parent ? ` clip-path="url(#${parent})"` : ''}>` +
        `<path d="${d}"${evenOdd ? ' clip-rule="evenodd"' : ''}/></clipPath>`);
    }
    return id;
  }

  /** The picture showing `frame`, or "" if nothing was drawn. */
  toSvg({ l, t, r, b }: Box): string {
    if (this.out.length === 0) return '';
    const defs = this.defs.length > 0 ? `<defs>${this.defs.join('')}</defs>` : '';
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${num(l)} ${num(t)} ${num(r - l)} ${num(b - t)}" ` +
      `width="${num(r - l)}" height="${num(b - t)}" preserveAspectRatio="none">${defs}${this.out.join('')}</svg>`;
  }
}
