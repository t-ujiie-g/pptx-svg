import { test } from 'node:test';
import { assert, section, resetAssertions, finishAssertions } from './_helpers.mjs';

const VERSION = 0xdbc01002;
const OBJECT = { BRUSH: 1, PEN: 2, PATH: 3, REGION: 4, IMAGE: 5, FONT: 6, FORMAT: 7 };
const RED = 0xffff0000;
const SOLID = 0x8000;
const RED_RECT = [0x400a, SOLID, [RED, 1, f(10), f(10), f(20), f(10)]];
const RED_PATH = 'M10 10L30 10L30 20L10 20Z';

test('EMF+ converter', async () => {
  resetAssertions();
  const { emfToSvg } = await import('../../dist/emf-converter.js');
  const svgOf = (...records) => emfToSvg(emfPlus(0, records));
  const pathOf = (...records) => (svgOf(...records).match(/<path d="([^"]*)"(?![^>]*\/><\/clipPath>)/) || [])[1];

  section('EMF+ converter — which records draw');
  const GDI_RECT = [43, 1, 1, 9, 9];
  assert('an EMF+ only file is drawn', pathOf(RED_RECT) === RED_PATH, svgOf(RED_RECT));
  const dual = emfToSvg(emfPlus(1, [RED_RECT], GDI_RECT));
  assert('a dual file uses its GDI records', dual.includes('M1 1L9 1') && !dual.includes('#ff0000'), dual);
  const mixed = emfToSvg(emfPlus(0, [RED_RECT], GDI_RECT));
  assert('GDI records next to EMF+ ones do not draw', !mixed.includes('M1 1L9 1'), mixed);
  const afterGetDc = emfToSvg(emfPlus(0, [RED_RECT, [0x4004, 0, []]], GDI_RECT));
  assert('GDI records after GetDC draw', afterGetDc.includes('M1 1L9 1') && afterGetDc.includes(RED_PATH), afterGetDc);
  assert('GDI records are the fallback when EMF+ draws nothing', emfToSvg(emfPlus(0, [], GDI_RECT)).includes('M1 1L9 1'));

  section('EMF+ converter — transforms');
  const scale = (flags) => [0x402e, flags, [f(2), f(2)]];
  const move = [0x402d, 0, [f(5), f(0)]];
  const UNIT_RECT = [0x400a, SOLID, [RED, 1, f(0), f(0), f(1), f(1)]];
  assert('a transform is applied before the current one', pathOf(move, scale(0), UNIT_RECT) === 'M5 0L7 0L7 2L5 2Z');
  assert('the append flag applies it after', pathOf(move, scale(0x2000), UNIT_RECT) === 'M10 0L12 0L12 2L10 2Z');
  assert('page units use the header\'s resolution', pathOf([0x4030, 4, [f(0.5)]], UNIT_RECT) === 'M0 0L48 0L48 48L0 48Z');
  assert('Restore brings the saved state back', pathOf([0x4025, 0, [7]], scale(0), [0x4026, 0, [7]], RED_RECT) === RED_PATH);
  assert('a container maps its source to its destination and ends',
    pathOf([0x4027, 2, [f(10), f(10), f(20), f(20), f(0), f(0), f(1), f(1), 3]], UNIT_RECT) === 'M10 10L30 10L30 30L10 30Z');

  section('EMF+ converter — shapes');
  const packed = [0x400c, SOLID | 0x0800, [RED, 3, bytes(10, 10, 5, 0), bytes(0xff, 0xfb, 5, 0)]];
  assert('relative points accumulate, in 7 and 15 bits', pathOf(packed) === 'M10 10L15 10L10 15Z', pathOf(packed));
  const runLength = object(OBJECT.PATH, 0, [VERSION, 4, 0x4000 | 0x1000, xy(0, 0), xy(1, 2), xy(3, 4), xy(5, 6), bytes(1, 0, 0x83, 0x83)]);
  assert('path types can be run-length encoded', pathOf(runLength, [0x4014, SOLID, [RED]]) === 'M0 0C1 2 3 4 5 6Z', pathOf(runLength, [0x4014, SOLID, [RED]]));
  const pie = pathOf([0x4010, SOLID, [RED, f(0), f(90), f(0), f(0), f(40), f(20)]]);
  assert('a pie sweeps clockwise from its start angle', /^M20 10L40 10C.* 20 20Z$/.test(pie), pie);
  const straight = pathOf(object(OBJECT.PEN, 0, pen(1)), [0x4018, 0, [f(0), 1, 1, 3, f(0), f(0), f(9), f(0), f(9), f(9)]]);
  assert('a curve draws only its segments', straight === 'M9 0C9 0 9 9 9 9', straight);

  section('EMF+ converter — pens and brushes');
  const LINE = [0x400d, 0, [2, f(0), f(5), f(50), f(5)]];
  const dashed = svgOf(object(OBJECT.PEN, 0, pen(4, [[0x4, 0x14], [0x20, 1]])), LINE);
  assert('width, dashes and an arrow anchor', dashed.includes('stroke-width="4"') && dashed.includes('stroke-dasharray="12 4"') &&
    dashed.includes('marker-end="url(#m'), dashed);
  const linear = svgOf(object(OBJECT.BRUSH, 1, [VERSION, 4, 0, 4, f(10), f(0), f(20), f(20), RED, 0x800000ff, 0, 0]),
    [0x400a, 0, [1, 1, f(0), f(0), f(40), f(20)]]);
  assert('a linear gradient spans its rectangle', linear.includes('gradientTransform="matrix(20 0 0 20 10 0)"') &&
    linear.includes('stop-color="#0000ff" stop-opacity="0.502"'), linear);
  assert('a transparent color draws nothing', svgOf([0x400a, SOLID, [0x00ff0000, 1, f(0), f(0), f(9), f(9)]]) === '');

  const FILL = [0x400a, 0, [1, 1, f(0), f(0), f(40), f(20)]];
  const brush = (...words) => object(OBJECT.BRUSH, 1, [VERSION, ...words]);
  const hatch = svgOf(brush(1, 0, RED, 0xff0000ff), FILL);
  assert('a hatch brush has lines on its background', hatch.includes('<pattern') && hatch.includes('#ff0000') && hatch.includes('#0000ff'), hatch);
  const preset = svgOf(brush(4, 4, 0, f(0), f(0), f(20), f(20), RED, RED, 0, 0, 3, f(0), f(0.25), f(1), 0xff000001, 0xff000002, 0xff000003), FILL);
  assert('preset colors keep their positions', /offset="0" stop-color="#000001".*offset="0.25" stop-color="#000002".*offset="1" stop-color="#000003"/.test(preset), preset);
  const blend = svgOf(brush(4, 8, 0, f(0), f(0), f(20), f(20), 0xff000000, 0xff0000ff, 0, 0, 2, f(0), f(1), f(0), f(0.2)), FILL);
  assert('blend factors mix the two colors', blend.includes('stop-color="#000033"'), blend);
  const radial = svgOf(brush(3, 0, 0, 0xff0000ff, f(20), f(10), 1, RED, 4, f(0), f(0), f(40), f(0), f(40), f(20), f(0), f(20)), FILL);
  assert('a path gradient runs from its center color to its edge color', /<radialGradient.*offset="0" stop-color="#0000ff".*offset="1" stop-color="#ff0000"/.test(radial), radial);
  const PIXEL_IMAGE = [VERSION, 1, 1, 1, 4, 0x0026200a, 0, RED];
  const texture = svgOf(brush(2, 0, 0, ...PIXEL_IMAGE), FILL);
  assert('a texture brush repeats its image', texture.includes('<pattern') && texture.includes('data:image/png'), texture);
  const arrowCap = [VERSION, 1, f(3), f(4), f(0), 1, 0, 0, 0, f(10), f(2)];
  const arrow = svgOf(object(OBJECT.PEN, 0, pen(4, [[0x1000, [arrowCap.length * 4, ...arrowCap]]])), LINE);
  assert('a custom arrow cap is a marker', arrow.includes('marker-end="url(#m'), arrow);

  section('EMF+ converter — clipping');
  const clipRect = (mode, x) => [0x4032, mode << 8, [f(x), f(0), f(20), f(20)]];
  assert('rectangles intersect to one', svgOf(clipRect(0, 0), clipRect(1, 10), RED_RECT).includes('<path d="M10 0H20V20H10Z"/></clipPath>'));
  assert('exclude keeps the outside', svgOf(clipRect(4, 0), RED_RECT).includes('H0ZM0 0H20V20H0Z" clip-rule="evenodd"'), svgOf(clipRect(4, 0), RED_RECT));
  const region = object(OBJECT.REGION, 2, [VERSION, 2, 2, 0x10000000, f(0), f(0), f(5), f(5), 0x10000000, f(9), f(0), f(5), f(5)]);
  const united = svgOf(region, [0x4013, SOLID | 2, [RED]]);
  assert('node type 2 of a region is a union', united.includes('M0 0H5V5H0ZM9 0H14V5H9Z"/></clipPath>'), united);

  section('EMF+ converter — images');
  const bitmap = [VERSION, 1, 2, 1, 8, 0x0026200a, 0, 0xffff0000, 0x8000ff00];
  const DRAW_IMAGE = [0x401a, 5, [0, 2, f(0), f(0), f(2), f(1), f(10), f(10), f(20), f(10)]];
  const image = svgOf(object(OBJECT.IMAGE, 5, bitmap), DRAW_IMAGE, DRAW_IMAGE);
  assert('raw pixels become a PNG that is written once', (image.match(/data:image\/png;base64,/g) || []).length === 1 &&
    (image.match(/<use /g) || []).length === 2, image);
  assert('the image fills its destination', image.includes('matrix(10 0 0 10 10 10)'), image);
  const { inflateSync } = await import('node:zlib');
  const png = Buffer.from(image.match(/base64,([^"]*)/)[1], 'base64');
  const idat = png.subarray(41, 41 + png.readUInt32BE(33));
  assert('the PNG holds the RGBA pixels', inflateSync(idat).equals(Buffer.from([0, 255, 0, 0, 255, 0, 255, 0, 128])));
  const pixelsOf = (format, stride, height, ...data) => {
    const svg = svgOf(object(OBJECT.IMAGE, 5, [VERSION, 1, 2, height, stride >>> 0, format, 0, ...data]), DRAW_IMAGE);
    const file = Buffer.from(svg.match(/base64,([^"]*)/)?.[1] ?? '', 'base64');
    if (file.length === 0) return '';
    const raw = inflateSync(file.subarray(41, 41 + file.readUInt32BE(33)));
    return Array.from({ length: height }, (_, y) => raw.toString('hex', y * 9 + 1, y * 9 + 9)).join(' ');
  };
  const pixelCases = [
    ['1-bit indexed', 0x00030101, 4, [0, 2, 0xff000001, 0xff000002, bytes(0x40)], '000001ff000002ff'],
    ['4-bit indexed', 0x00030402, 4, [0, 2, 0xff000001, 0xff000002, bytes(0x10)], '000002ff000001ff'],
    ['8-bit indexed', 0x00030803, 4, [0, 2, 0xff000001, 0xff000002, bytes(1, 0)], '000002ff000001ff'],
    ['RGB555', 0x00021005, 4, [0x001f7c00], 'ff0000ff0000ffff'],
    ['RGB565', 0x00021006, 4, [0x07e0f800], 'ff0000ff00ff00ff'],
    ['ARGB1555', 0x00061007, 4, [0x7c00fc00], 'ff0000ffff000000'],
    ['RGB24', 0x00021808, 8, [bytes(3, 2, 1, 6), bytes(5, 4)], '010203ff040506ff'],
    ['RGB32', 0x00022009, 8, [0x00010203, 0x00040506], '010203ff040506ff'],
    ['premultiplied ARGB', 0x000e200b, 8, [0x80800040, 0], 'ff00808000000000'],
  ];
  for (const [name, format, stride, data, expected] of pixelCases) {
    const actual = pixelsOf(format, stride, 1, ...data);
    assert(`${name} pixels`, actual === expected, actual);
  }
  const bottomUp = pixelsOf(0x00022009, -8, 2, 1, 1, 2, 2);
  assert('a negative stride stores the last row first', bottomUp === '000002ff000002ff 000001ff000001ff', bottomUp);
  assert('too few pixels draw nothing', pixelsOf(0x00022009, 8, 2, 1, 1) === '');
  const jpeg = [bytes(0xff, 0xd8, 0xff, 0xe0), bytes(0, 4, 0, 0), bytes(0xff, 0xc0, 0, 11), bytes(8, 0, 1, 0), bytes(2, 0, 0, 0)];
  const jpegImage = svgOf(object(OBJECT.IMAGE, 5, [VERSION, 1, 0, 0, 0, 0, 1, ...jpeg]), DRAW_IMAGE);
  assert('a JPEG without a stated size uses the one in its data',
    jpegImage.includes('data:image/jpeg') && jpegImage.includes('matrix(10 0 0 10 10 10)'), jpegImage);
  const split = svgOf(
    [0x4008, 0x8000 | OBJECT.IMAGE << 8 | 5, [bitmap.length * 4, ...bitmap.slice(0, 4)]],
    [0x4008, 0x8000 | OBJECT.IMAGE << 8 | 5, [bitmap.length * 4, ...bitmap.slice(4)]], DRAW_IMAGE);
  assert('an object can be split over records', split.includes('data:image/png'), split);

  section('EMF+ converter — text');
  const font = object(OBJECT.FONT, 1, [VERSION, f(12), 3, 1, 0, 5, ...utf16('Arial')]);
  const format = object(OBJECT.FORMAT, 2, [VERSION, 0x1000, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
  const string = svgOf(font, format, [0x401c, SOLID | 1, [RED, 2, 3, f(10), f(10), f(40), f(20), ...utf16('A<b')]]);
  assert('points become pixels, bold is kept', string.includes('font-size="16"') && string.includes('font-weight="bold"'), string);
  assert('the format centers the string', string.includes('text-anchor="middle"') && string.includes('x="20"'), string);
  assert('text is escaped', string.includes('>A&lt;b</text>'));
  const driver = svgOf(font, [0x4036, SOLID | 1, [RED, 1, 0, 2, ...utf16('ab'), f(5), f(9), f(12), f(9)]]);
  assert('driver strings place every character', driver.includes('x="5 12" y="9 9"') && driver.includes('>ab</text>'), driver);
  assert('glyph indices are not drawn as text', svgOf(font, [0x4036, SOLID | 1, [RED, 0, 0, 2, ...utf16('ab'), f(5), f(9), f(12), f(9)]]) === '');

  section('EMF+ converter — damaged files');
  assert('a bad count skips the record, not the picture', pathOf([0x400c, SOLID, [RED, 0xffffffff, 0]], RED_RECT) === RED_PATH);
  const deep = object(OBJECT.REGION, 2, [VERSION, 1, ...Array(100_000).fill(1)]);
  assert('deeply nested regions are refused', pathOf(deep, [0x4013, SOLID | 2, [RED]], RED_RECT) === RED_PATH);
  assert('non-finite coordinates draw nothing', svgOf([0x400a, SOLID, [RED, 1, f(NaN), f(0), f(1), f(1)]]) === '');
  finishAssertions();
});

function f(value) {
  return new Uint32Array(new Float32Array([value]).buffer)[0];
}

function bytes(...values) {
  return values.reduce((word, v, i) => word | (v << (i * 8)), 0) >>> 0;
}

function xy(x, y) {
  return (x & 0xffff) | (y << 16);
}

function utf16(text) {
  const words = [];
  for (let i = 0; i < text.length; i += 2) words.push(text.charCodeAt(i) | ((text.charCodeAt(i + 1) || 0) << 16));
  return words;
}

function object(type, id, words) {
  return [0x4008, (type << 8) | id, words];
}

/** A red pen `width` wide; `options` are [PenData flag, value] pairs in the order of the flags. */
function pen(width, options = []) {
  const flags = options.reduce((all, [flag]) => all | flag, 0);
  return [VERSION, 0, flags, 0, f(width), ...options.flatMap(([, value]) => value), VERSION, 0, RED];
}

/** An EMF of 100×50 pixels with one comment of EMF+ records ([type, flags, words]), then GDI records. */
function emfPlus(headerFlags, records, ...gdi) {
  const plus = [[0x4001, headerFlags, [VERSION, 0, 96, 96]], ...records]
    .flatMap(([type, flags, words]) => [(type | (flags << 16)) >>> 0, 12 + words.length * 4, words.length * 4, ...words]);
  const words = [1, 88, 0, 0, 100, 50, 0, 0, 10000, 5000, 0x464d4520, 0x10000, 0, 0, 0, 0, 0, 0, 100, 50, 100, 50];
  words.push(70, 16 + plus.length * 4, 4 + plus.length * 4, 0x2b464d45, ...plus);
  for (const [type, ...fields] of [...gdi, [14, 0, 16, 20]]) words.push(type, 8 + fields.length * 4, ...fields);
  return new Uint8Array(new Uint32Array(words).buffer);
}
