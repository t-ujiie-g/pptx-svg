/** The EMF+ graphics objects that drawing records refer to by id (MS-EMFPLUS §2.2.1). */

import { apply, pt, type Box, type Matrix, type Point } from './emf-svg.js';
import { rgbaToPng } from './png.js';
import { bytesToBase64 } from './utils.js';

/** Converts a metafile embedded as an image to SVG, or "" if it can't. */
export type MetafileConverter = (data: Uint8Array, isWmf: boolean) => string;

export interface Stop { pos: number; argb: number }

export type Brush = { kind: 'brush' } & (
  | { type: 'solid'; argb: number }
  | { type: 'hatch'; style: number; fore: number; back: number }
  | { type: 'texture'; image: Image; wrap: number; transform: Matrix }
  | { type: 'linear'; rect: Box; stops: Stop[]; wrap: number; transform: Matrix }
  /** `stops` go from the center (0) to the boundary (1). */
  | { type: 'radial'; center: Point; bounds: Box; stops: Stop[]; transform: Matrix }
);

/** A line cap: a LineCapType, or a custom cap in pen widths (a path's y axis points along the line). */
export interface LineCap { type: number; arrow?: { width: number; length: number }; shape?: Path; isFilled?: boolean }

export interface Pen {
  kind: 'pen'; brush: Brush; unit: number; width: number;
  start: LineCap; end: LineCap; join: number; miterLimit: number;
  /** In pen widths. */
  dashes: number[]; dashOffset: number; dashCap: number;
}
/** `types`: 0 start, 1 line, 3 Bézier, with 0x80 on a point that closes its figure. */
export interface Path { kind: 'path'; points: Point[]; types: number[] }
export type RegionNode =
  | { op: number; left: RegionNode; right: RegionNode }
  | { rect: Box } | { path: Path } | 'empty' | 'infinite';
export interface Region { kind: 'region'; node: RegionNode }
export interface Image { kind: 'image'; href: string; width: number; height: number; isMetafile: boolean }
export interface Font {
  kind: 'font'; size: number; unit: number; bold: boolean; italic: boolean;
  underline: boolean; strike: boolean; face: string;
}
/** Margins are in ems; `align` and `lineAlign` are 0 near, 1 center, 2 far. */
export interface StringFormat {
  kind: 'format'; rtl: boolean; vertical: boolean; noWrap: boolean;
  align: number; lineAlign: number; leading: number; trailing: number;
}
export type PlusObject = Brush | Pen | Path | Region | Image | Font | StringFormat;

const OBJECT = { BRUSH: 1, PEN: 2, PATH: 3, REGION: 4, IMAGE: 5, FONT: 6, STRING_FORMAT: 7 };
const BRUSH = { SOLID: 0, HATCH: 1, TEXTURE: 2, PATH_GRADIENT: 3, LINEAR_GRADIENT: 4 };
const BRUSH_DATA = { PATH: 0x1, TRANSFORM: 0x2, PRESET_COLORS: 0x4, BLEND_H: 0x8, BLEND_V: 0x10 };
const PEN_DATA = {
  TRANSFORM: 0x1, START_CAP: 0x2, END_CAP: 0x4, JOIN: 0x8, MITER_LIMIT: 0x10, LINE_STYLE: 0x20,
  DASH_CAP: 0x40, DASH_OFFSET: 0x80, DASHES: 0x100, ALIGNMENT: 0x200, COMPOUND: 0x400,
  CUSTOM_START: 0x800, CUSTOM_END: 0x1000,
};
const REGION = { RECT: 0x10000000, PATH: 0x10000001, EMPTY: 0x10000002, INFINITE: 0x10000003 };
const FONT_STYLE = { BOLD: 1, ITALIC: 2, UNDERLINE: 4, STRIKEOUT: 8 };
const FORMAT = { RTL: 0x1, VERTICAL: 0x2, NO_WRAP: 0x1000 };
/** Dash patterns by LineStyle, in pen widths: solid, dash, dot, dash-dot, dash-dot-dot. */
const LINE_STYLES = [[], [3, 1], [1, 1], [3, 1, 1, 1], [3, 1, 1, 1, 1, 1]];

const POINTS_COMPRESSED = 0x4000;
const POINTS_RLE_TYPES = 0x1000;
const POINTS_RELATIVE = 0x0800;
const TYPE_MASK = 0x07;
const TYPE_BEZIER = 3;
const TYPE_CLOSE = 0x80;

const PIXEL = {
  INDEXED_1: 0x00030101, INDEXED_4: 0x00030402, INDEXED_8: 0x00030803, RGB555: 0x00021005, RGB565: 0x00021006,
  ARGB1555: 0x00061007, RGB24: 0x00021808, RGB32: 0x00022009, ARGB32: 0x0026200a, PARGB32: 0x000e200b,
};
const PALETTE_FORMAT = 0x00010000;
const MAX_PIXELS = 1 << 24;
/** Metafile types: 1 WMF, 2 placeable WMF, 3 to 5 EMF. */
const METAFILE_WMF_PLACEABLE = 2;
const MAX_REGION_DEPTH = 64;
/** The size of a metafile whose SVG doesn't state one. */
const DEFAULT_IMAGE_SIZE = 100;

/** Reads little-endian fields in order, and throws at the end of the data. */
export class Reader {
  private at = 0;
  constructor(readonly view: DataView) {}

  get remaining(): number { return this.view.byteLength - this.at; }

  skip(n: number): number {
    const at = this.at;
    if (n < 0 || at + n > this.view.byteLength) throw new RangeError('past the end of the record');
    this.at += n;
    return at;
  }
  u8(): number { return this.view.getUint8(this.skip(1)); }
  u16(): number { return this.view.getUint16(this.skip(2), true); }
  i16(): number { return this.view.getInt16(this.skip(2), true); }
  u32(): number { return this.view.getUint32(this.skip(4), true); }
  f32(): number { return this.view.getFloat32(this.skip(4), true); }

  bytes(n: number): Uint8Array {
    return new Uint8Array(this.view.buffer, this.view.byteOffset + this.skip(n), n);
  }
  sub(n: number): Reader {
    return new Reader(new DataView(this.view.buffer, this.view.byteOffset + this.skip(n), n));
  }
  floats(n: number): number[] {
    const at = this.skip(n * 4);
    return Array.from({ length: n }, (_, i) => this.view.getFloat32(at + i * 4, true));
  }
  argbs(n: number): number[] {
    const at = this.skip(n * 4);
    return Array.from({ length: n }, (_, i) => this.view.getUint32(at + i * 4, true));
  }
  matrix(): Matrix { return this.floats(6) as Matrix; }
  point(): Point { return [this.f32(), this.f32()]; }

  /** A rectangle stored as x, y, width, height. */
  rect(compressed = false): Box {
    const read = () => (compressed ? this.i16() : this.f32());
    const [l, t, w, h] = [read(), read(), read(), read()];
    return { l, t, r: l + w, b: t + h };
  }

  /** Points in the encoding that a record's or path's flags give. */
  points(count: number, flags: number): Point[] {
    const pts: Point[] = [];
    if (flags & POINTS_RELATIVE) {
      let [x, y] = [0, 0];
      for (let i = 0; i < count; i++) {
        x += this.packedInt();
        y += this.packedInt();
        pts.push([x, y]);
      }
    } else if (flags & POINTS_COMPRESSED) {
      for (let i = 0; i < count; i++) pts.push([this.i16(), this.i16()]);
    } else {
      for (let i = 0; i < count; i++) pts.push(this.point());
    }
    return pts;
  }

  /** EmfPlusInteger7 or EmfPlusInteger15: the top bit of the first byte tells which. */
  private packedInt(): number {
    const first = this.u8();
    return first & 0x80 ? (((first << 8) | this.u8()) << 17) >> 17 : (first << 25) >> 25;
  }
}

export function parseObject(type: number, data: DataView, convertMetafile: MetafileConverter): PlusObject | null {
  const r = new Reader(data);
  switch (type) {
    case OBJECT.BRUSH: return parseBrush(r, convertMetafile);
    case OBJECT.PEN: return parsePen(r, convertMetafile);
    case OBJECT.PATH: return parsePath(r);
    case OBJECT.REGION: {
      r.skip(8); // version, node count
      return { kind: 'region', node: parseRegionNode(r, 0) };
    }
    case OBJECT.IMAGE: return parseImage(r, convertMetafile);
    case OBJECT.FONT: return parseFont(r);
    case OBJECT.STRING_FORMAT: return parseStringFormat(r);
    default: return null;
  }
}

function parseBrush(r: Reader, convertMetafile: MetafileConverter): Brush | null {
  r.skip(4); // version
  const kind = 'brush';
  switch (r.u32()) {
    case BRUSH.SOLID: return { kind, type: 'solid', argb: r.u32() };
    case BRUSH.HATCH: return { kind, type: 'hatch', style: r.u32(), fore: r.u32(), back: r.u32() };
    case BRUSH.TEXTURE: {
      const flags = r.u32();
      const wrap = r.u32();
      const transform = parseTransform(r, flags);
      const image = parseImage(r, convertMetafile);
      return image && { kind, type: 'texture', image, wrap, transform };
    }
    case BRUSH.LINEAR_GRADIENT: {
      const flags = r.u32();
      const wrap = r.u32();
      const rect = r.rect();
      const [start, end] = r.argbs(2);
      r.skip(8); // reserved
      const transform = parseTransform(r, flags);
      return { kind, type: 'linear', rect, wrap, transform, stops: parseStops(r, flags, start, end) };
    }
    case BRUSH.PATH_GRADIENT: {
      const flags = r.u32();
      r.skip(4); // wrap mode
      const centerColor = r.u32();
      const center = r.point();
      const surrounding = r.argbs(r.u32());
      const size = r.u32();
      const boundary = flags & BRUSH_DATA.PATH ? parsePath(r.sub(size)).points : r.points(size, 0);
      const transform = parseTransform(r, flags);
      const stops = parseStops(r, flags, surrounding[0] ?? centerColor, centerColor)
        .map(({ pos, argb }) => ({ pos: 1 - pos, argb })).reverse();
      return { kind, type: 'radial', center, bounds: boundsOf(boundary), transform, stops };
    }
    default: return null;
  }
}

function parseTransform(r: Reader, flags: number): Matrix {
  return flags & BRUSH_DATA.TRANSFORM ? r.matrix() : [1, 0, 0, 1, 0, 0];
}

/** Gradient stops: preset colors, or how much of `end` is mixed into `start` at each position. */
function parseStops(r: Reader, flags: number, start: number, end: number): Stop[] {
  if (flags & BRUSH_DATA.PRESET_COLORS) {
    const positions = r.floats(r.u32());
    const colors = r.argbs(positions.length);
    return positions.map((pos, i) => ({ pos, argb: colors[i] }));
  }
  if (flags & (BRUSH_DATA.BLEND_H | BRUSH_DATA.BLEND_V)) {
    const positions = r.floats(r.u32());
    const factors = r.floats(positions.length);
    return positions.map((pos, i) => ({ pos, argb: mixArgb(start, end, factors[i]) }));
  }
  return [{ pos: 0, argb: start }, { pos: 1, argb: end }];
}

export function mixArgb(a: number, b: number, k: number): number {
  const channel = (shift: number) => {
    const from = (a >>> shift) & 0xff;
    return Math.max(0, Math.min(255, Math.round(from + (((b >>> shift) & 0xff) - from) * k))) << shift;
  };
  return (channel(24) | channel(16) | channel(8) | channel(0)) >>> 0;
}

function boundsOf(points: Point[]): Box {
  const box = { l: Infinity, t: Infinity, r: -Infinity, b: -Infinity };
  for (const [x, y] of points) {
    box.l = Math.min(box.l, x);
    box.t = Math.min(box.t, y);
    box.r = Math.max(box.r, x);
    box.b = Math.max(box.b, y);
  }
  return box;
}

function parsePen(r: Reader, convertMetafile: MetafileConverter): Pen | null {
  r.skip(8); // version, type
  const flags = r.u32();
  const has = (flag: number) => (flags & flag) !== 0;
  const unit = r.u32();
  const width = r.f32();
  if (has(PEN_DATA.TRANSFORM)) r.skip(24);
  const start: LineCap = { type: has(PEN_DATA.START_CAP) ? r.u32() : 0 };
  const end: LineCap = { type: has(PEN_DATA.END_CAP) ? r.u32() : 0 };
  const join = has(PEN_DATA.JOIN) ? r.u32() : 0;
  const miterLimit = has(PEN_DATA.MITER_LIMIT) ? r.f32() : 10;
  const style = has(PEN_DATA.LINE_STYLE) ? r.u32() : 0;
  const dashCap = has(PEN_DATA.DASH_CAP) ? r.u32() : 0;
  const dashOffset = has(PEN_DATA.DASH_OFFSET) ? r.f32() : 0;
  const dashes = has(PEN_DATA.DASHES) ? r.floats(r.u32()) : LINE_STYLES[style] ?? [];
  if (has(PEN_DATA.ALIGNMENT)) r.skip(4);
  if (has(PEN_DATA.COMPOUND)) r.floats(r.u32());
  if (has(PEN_DATA.CUSTOM_START)) Object.assign(start, parseCustomCap(r.sub(r.u32())));
  if (has(PEN_DATA.CUSTOM_END)) Object.assign(end, parseCustomCap(r.sub(r.u32())));
  const brush = parseBrush(r, convertMetafile);
  return brush && { kind: 'pen', brush, unit, width, start, end, join, miterLimit, dashes, dashOffset, dashCap };
}

function parseCustomCap(r: Reader): Partial<LineCap> {
  r.skip(4); // version
  if (r.u32() === 1) { // adjustable arrow
    const [width, length] = r.floats(2);
    r.skip(8 + 16); // middle inset, fill state, caps, join, miter limit
    const scale = r.f32();
    return { arrow: { width: width * scale, length: length * scale } };
  }
  const isFilled = (r.u32() & 1) !== 0;
  r.skip(8 + 16); // base cap and inset, caps, join, miter limit
  const scale = r.f32();
  r.skip(16); // hot spots
  const shape = parsePath(r.sub(r.u32()));
  shape.points = shape.points.map(([x, y]) => [x * scale, y * scale]);
  return { shape, isFilled };
}

function parsePath(r: Reader): Path {
  r.skip(4); // version
  const count = r.u32();
  const flags = r.u32();
  const points = r.points(count, flags);
  const types: number[] = [];
  if (flags & POINTS_RLE_TYPES) {
    while (types.length < count) {
      const run = r.u8() & 0x3f;
      const type = r.u8();
      for (let i = 0; i < run && types.length < count; i++) types.push(type);
    }
  } else {
    for (const type of r.bytes(count)) types.push(type);
  }
  return { kind: 'path', points, types };
}

/** SVG path data for a path placed by `m`. */
export function pathData({ points, types }: Path, m: Matrix): string {
  const at = (i: number) => pt(apply(m, points[i]));
  let d = '';
  for (let i = 0; i < points.length; i++) {
    const type = types[i] & TYPE_MASK;
    if (type === TYPE_BEZIER && i + 2 < points.length) {
      d += `C${at(i)} ${at(i + 1)} ${at(i + 2)}`;
      i += 2;
    } else {
      d += (type === 0 || d === '' ? 'M' : 'L') + at(i);
    }
    if (types[i] & TYPE_CLOSE) d += 'Z';
  }
  return d;
}

function parseRegionNode(r: Reader, depth: number): RegionNode {
  if (depth > MAX_REGION_DEPTH) throw new RangeError('region nested too deeply');
  const op = r.u32();
  switch (op) {
    case REGION.RECT: return { rect: r.rect() };
    case REGION.PATH: return { path: parsePath(r.sub(r.u32())) };
    case REGION.EMPTY: return 'empty';
    case REGION.INFINITE: return 'infinite';
    default: {
      const left = parseRegionNode(r, depth + 1);
      return { op, left, right: parseRegionNode(r, depth + 1) };
    }
  }
}

function parseFont(r: Reader): Font {
  r.skip(4); // version
  const size = r.f32();
  const unit = r.u32();
  const style = r.u32();
  r.skip(4); // reserved
  let face = '';
  for (let n = r.u32(); n > 0; n--) face += String.fromCharCode(r.u16());
  return {
    kind: 'font', size, unit, face,
    bold: (style & FONT_STYLE.BOLD) !== 0,
    italic: (style & FONT_STYLE.ITALIC) !== 0,
    underline: (style & FONT_STYLE.UNDERLINE) !== 0,
    strike: (style & FONT_STYLE.STRIKEOUT) !== 0,
  };
}

function parseStringFormat(r: Reader): StringFormat {
  r.skip(4); // version
  const flags = r.u32();
  r.skip(4); // language
  const align = r.u32();
  const lineAlign = r.u32();
  r.skip(16); // digit substitution and language, first tab, hotkey prefix
  return {
    kind: 'format', align, lineAlign, leading: r.f32(), trailing: r.f32(),
    rtl: (flags & FORMAT.RTL) !== 0,
    vertical: (flags & FORMAT.VERTICAL) !== 0,
    noWrap: (flags & FORMAT.NO_WRAP) !== 0,
  };
}

function parseImage(r: Reader, convertMetafile: MetafileConverter): Image | null {
  r.skip(4); // version
  const type = r.u32();
  if (type === 2) return parseMetafile(r, convertMetafile);
  if (type !== 1) return null;
  const width = r.u32();
  const height = r.u32();
  const stride = r.view.getInt32(r.skip(4), true);
  const format = r.u32();
  const isCompressed = r.u32() === 1;
  const data = r.bytes(r.remaining);
  if (isCompressed) {
    const mime = imageMime(data);
    // The size fields may be 0 for compressed data.
    const size = (mime && sizeInFile(mime, data)) || [width, height];
    if (!mime || !(size[0] > 0 && size[1] > 0)) return null;
    return { kind: 'image', href: dataUri(mime, data), width: size[0], height: size[1], isMetafile: false };
  }
  if (width * height === 0 || width * height > MAX_PIXELS) return null;
  const rgba = decodePixels(data, width, height, stride, format);
  return rgba && {
    kind: 'image', href: dataUri('image/png', rgbaToPng(rgba, width, height)), width, height, isMetafile: false,
  };
}

function parseMetafile(r: Reader, convertMetafile: MetafileConverter): Image | null {
  const type = r.u32();
  r.skip(4); // size, which leaves out a placeable header
  let data = r.bytes(r.remaining);
  if (type === METAFILE_WMF_PLACEABLE && data.length > 26 && data[24] <= 2 && data[25] === 0 && data[26] === 9) {
    // The 22-byte placeable header is padded to 24 here, which a WMF file doesn't do.
    const unpadded = new Uint8Array(data.length - 2);
    unpadded.set(data.subarray(0, 22));
    unpadded.set(data.subarray(24), 22);
    data = unpadded;
  }
  const svg = convertMetafile(data, type <= METAFILE_WMF_PLACEABLE);
  if (!svg) return null;
  const [, width, height] = svg.match(/ width="([\d.]+)" height="([\d.]+)"/) ?? [];
  return {
    kind: 'image', href: `data:image/svg+xml,${encodeURIComponent(svg)}`, isMetafile: true,
    width: Number(width) || DEFAULT_IMAGE_SIZE, height: Number(height) || DEFAULT_IMAGE_SIZE,
  };
}

function dataUri(mime: string, data: Uint8Array): string {
  return `data:${mime};base64,${bytesToBase64(data)}`;
}

function imageMime(data: Uint8Array): string {
  const magic = String.fromCharCode(...data.subarray(0, 4));
  if (magic === '\x89PNG') return 'image/png';
  if (magic.startsWith('\xff\xd8')) return 'image/jpeg';
  if (magic.startsWith('GIF8')) return 'image/gif';
  if (magic.startsWith('BM')) return 'image/bmp';
  return '';
}

/** The pixel size that a PNG or JPEG file states, or null. */
function sizeInFile(mime: string, data: Uint8Array): number[] | null {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  if (mime === 'image/png' && data.length >= 24) return [view.getUint32(16), view.getUint32(20)];
  if (mime !== 'image/jpeg') return null;
  for (let at = 2; at + 9 <= data.length && data[at] === 0xff; at += 2 + view.getUint16(at + 2)) {
    const marker = data[at + 1];
    // SOF0 … SOF15, without the tables that share their range (DHT, JPG, DAC).
    if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
      return [view.getUint16(at + 7), view.getUint16(at + 5)];
    }
  }
  return null;
}

/** Raw pixels as RGBA, or null for a format that is not supported or too little data. */
function decodePixels(data: Uint8Array, width: number, height: number, stride: number, format: number): Uint8Array | null {
  let palette: number[] = [];
  if (format & PALETTE_FORMAT) {
    const r = new Reader(new DataView(data.buffer, data.byteOffset, data.byteLength));
    r.skip(4); // palette flags
    palette = r.argbs(r.u32());
    data = data.subarray(data.length - r.remaining);
  }
  const bits = (format >> 8) & 0xff;
  const rowBytes = Math.abs(stride);
  if (rowBytes * 8 < width * bits || rowBytes * (height - 1) + Math.ceil(width * bits / 8) > data.length) return null;
  const five = (v: number) => Math.round((v & 0x1f) * 255 / 31);
  const out = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    const row = (stride < 0 ? height - 1 - y : y) * rowBytes;
    for (let x = 0; x < width; x++) {
      const at = row + ((x * bits) >> 3);
      const v = bits === 16 ? data[at] | (data[at + 1] << 8) : 0;
      let rgba: number[];
      switch (format) {
        case PIXEL.INDEXED_1:
        case PIXEL.INDEXED_4:
        case PIXEL.INDEXED_8: {
          const shift = 8 - bits - ((x * bits) & 7);
          const argb = palette[(data[at] >> shift) & ((1 << bits) - 1)] ?? 0;
          rgba = [argb >>> 16, argb >>> 8, argb, argb >>> 24];
          break;
        }
        case PIXEL.RGB555: rgba = [five(v >> 10), five(v >> 5), five(v), 255]; break;
        case PIXEL.ARGB1555: rgba = [five(v >> 10), five(v >> 5), five(v), v & 0x8000 ? 255 : 0]; break;
        case PIXEL.RGB565: rgba = [five(v >> 11), Math.round(((v >> 5) & 0x3f) * 255 / 63), five(v), 255]; break;
        case PIXEL.RGB24:
        case PIXEL.RGB32: rgba = [data[at + 2], data[at + 1], data[at], 255]; break;
        case PIXEL.ARGB32: rgba = [data[at + 2], data[at + 1], data[at], data[at + 3]]; break;
        case PIXEL.PARGB32: {
          const alpha = data[at + 3];
          const straight = (c: number) => (alpha ? Math.min(255, Math.round(c * 255 / alpha)) : 0);
          rgba = [straight(data[at + 2]), straight(data[at + 1]), straight(data[at]), alpha];
          break;
        }
        default: return null;
      }
      out.set(rgba, (y * width + x) * 4);
    }
  }
  return out;
}
