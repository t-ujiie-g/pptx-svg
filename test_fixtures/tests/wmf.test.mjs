import { test } from 'node:test';
import { expect, assert, section, resetAssertions, finishAssertions } from './_helpers.mjs';

test('WMF converter', async () => {
  resetAssertions();
  const { wmfToSvg } = await import('../../dist/wmf-converter.js');

  section('WMF converter — invalid input');
  assert('empty data returns ""', wmfToSvg(new Uint8Array(0)) === '');
  assert('too small returns ""', wmfToSvg(new Uint8Array(10)) === '');
  assert('non-WMF data returns ""', wmfToSvg(new Uint8Array(100)) === '');

  section('WMF converter — minimal standard WMF (no drawings)');
  // Build: METAHEADER(18) + EOF record(6)
  const minWmf = new Uint8Array(24);
  const dv = new DataView(minWmf.buffer);
  dv.setUint16(0, 1, true);     // mtType = memory
  dv.setUint16(2, 9, true);     // mtHeaderSize = 9 words
  dv.setUint16(4, 0x0300, true); // mtVersion
  dv.setUint32(6, 12, true);    // mtSize = 12 words (24 bytes total)
  dv.setUint16(10, 0, true);    // mtNoObjects
  dv.setUint32(12, 3, true);    // mtMaxRecord = 3 words
  dv.setUint16(16, 0, true);    // mtNoParameters
  // EOF record at offset 18
  dv.setUint32(18, 3, true);    // size = 3 words
  dv.setUint16(22, 0, true);    // function = META_EOF
  assert('minimal WMF returns "" (no drawings)', wmfToSvg(minWmf) === '');

  section('WMF converter — standard WMF with rectangle');
  const rectWmf = buildTestWmfWithRect();
  const rectResult = wmfToSvg(rectWmf);
  assert('rect WMF returns non-empty SVG', rectResult.length > 0);
  assert('SVG starts with <svg', rectResult.startsWith('<svg'));
  assert('SVG ends with </svg>', rectResult.endsWith('</svg>'));
  assert('SVG contains <rect', rectResult.includes('<rect '));
  assert('SVG has viewBox', rectResult.includes('viewBox='));

  section('WMF converter — placeable WMF with polygon');
  const placeableWmf = buildTestPlaceableWmf();
  const placeableResult = wmfToSvg(placeableWmf);
  assert('placeable WMF returns non-empty SVG', placeableResult.length > 0);
  assert('SVG contains <path (polygon)', placeableResult.includes('<path '));
  assert('SVG contains fill color', placeableResult.includes('#ff0000'));
  assert('viewBox uses placeable bbox', placeableResult.includes('viewBox="0 0 200 100"'));

  section('WMF converter — records');
  const svgOf = (...records) => wmfToSvg(wmf(records));
  const PEN = [0x02fa, 0, 3, 0, 0x00ff, 0];
  const BRUSH = [0x02fc, 0, 0xff00, 0, 0];
  const select = (i) => [0x012d, i];
  const STYLE = 'fill="#00ff00" stroke="#ff0000" stroke-width="3"';
  const styled = (...records) => svgOf(PEN, BRUSH, select(0), select(1), ...records);
  const has = (name, svg, part) => assert(name, svg.includes(part), svg);
  has('MoveTo and LineTo', styled([0x0214, 5, 1], [0x0213, 7, 9]), '<line x1="1" y1="5" x2="9" y2="7" stroke="#ff0000" stroke-width="3" />');
  has('RoundRect halves its corner size', styled([0x061c, 8, 6, 40, 30, 20, 10]), `<rect x="10" y="20" width="20" height="20" rx="3" ry="4" ${STYLE} />`);
  has('Ellipse', styled([0x0418, 40, 30, 20, 10]), `<ellipse cx="20" cy="30" rx="10" ry="10" ${STYLE} />`);
  has('Polygon closes and fills evenodd', styled([0x0324, 3, 0, 0, 9, 0, 9, 9]),
    '<path d="M0 0 L9 0 L9 9 Z" fill="#00ff00" fill-rule="evenodd" stroke="#ff0000" stroke-width="3" />');
  has('winding fill has no fill rule', styled([0x0106, 2], [0x0324, 3, 0, 0, 9, 0, 9, 9]), `Z" ${STYLE} />`);
  has('Polyline stays open', styled([0x0325, 2, 0, 0, 9, 0]), '<path d="M0 0 L9 0" fill="none" stroke="#ff0000"');
  has('PolyPolygon', styled([0x0538, 2, 2, 2, 0, 0, 1, 0, 5, 5, 6, 5]), 'd="M0 0 L1 0 Z M5 5 L6 5 Z"');
  const ARC = [0, 10, 10, 20, 20, 20, 0, 0]; // from (20,10) to (10,0)
  has('Arc is not filled', styled([0x0817, ...ARC]), '<path d="M20.0 10.0 A10 10 0 1 1 10.0 0.0" fill="none"');
  has('Pie goes through the center', styled([0x081a, ...ARC]), `<path d="M10 10 L20.0 10.0 A10 10 0 1 1 10.0 0.0 Z" ${STYLE}`);
  has('Chord closes directly', styled([0x0830, ...ARC]), `<path d="M20.0 10.0 A10 10 0 1 1 10.0 0.0 Z" ${STYLE}`);
  has('null pen and hollow brush draw nothing', svgOf([0x02fa, 5, 1, 0, 0, 0], [0x02fc, 1, 0, 0, 0], select(0), select(1), [0x041b, 4, 3, 2, 1]),
    'fill="none" stroke="none"');
  has('RestoreDC brings the brush back', styled([0x001e], [0x02fc, 0, 0, 0, 0], select(2), [0x0127, 0xffff], [0x041b, 4, 3, 2, 1]), STYLE);
  has('a deleted object\'s index is reused', styled([0x01f0, 1], [0x02fc, 0, 0x0201, 3, 0], select(1), [0x041b, 4, 3, 2, 1]), 'fill="#010203"');

  for (const [name, func] of [['palette', 0x00f7], ['pattern brush', 0x01f9], ['DIB pattern brush', 0x0142], ['region', 0x06ff]]) {
    has(`a ${name} takes up an object index`, svgOf([func, 0, 0, 0, 0], BRUSH, [0x02fc, 0, 0xff, 0, 0], select(1), select(0), [0x041b, 4, 3, 2, 1]), 'fill="#00ff00"');
  }

  section('WMF converter — text and bitmaps');
  const FONT = [0x02fb, 0xfff4, 0, 0, 0, 700, 1, 0, 0, 0, ...ascii('Ari&\0')];
  const TEXT = 'x="7" y="9" font-family="Ari&amp;" font-size="12" font-weight="bold" font-style="italic" fill="#0000ff">a&lt;b</text>';
  const BLUE = [0x0209, 0, 0xff];
  has('TextOut', svgOf(FONT, select(0), BLUE, [0x0521, 3, ...ascii('a<b'), 9, 7]), TEXT);
  has('ExtTextOut', svgOf(FONT, select(0), BLUE, [0x0a32, 9, 7, 3, 0, ...ascii('a<b')]), TEXT);
  has('ExtTextOut skips its rectangle', svgOf(FONT, select(0), BLUE, [0x0a32, 9, 7, 3, 4, 1, 1, 1, 1, ...ascii('a<b')]), TEXT);
  const control = svgOf([0x02fb, 0xfff4, 0, 0, 0, 400, 0, 0, 0, 0, ...ascii('A\u0002\0')], select(0), [0x0521, 4, ...ascii('a\u0001b\t'), 9, 7]);
  assert('control characters, which XML forbids, become spaces', control.includes('font-family="A "') && control.includes('>a b </text>'), control);
  const DIB = [40, 0, 1, 0, 1, 0, 1, 24, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0x3412, 0x56];
  const DEST = [1, 1, 0, 0, 20, 30, 6, 5];
  for (const [name, record] of [['StretchDIB', [0x0f43, 0, 0, 0, ...DEST, ...DIB]], ['DIBStretchBlt', [0x0b41, 0, 0, ...DEST, ...DIB]]]) {
    const svg = svgOf(record);
    has(`${name} places the bitmap`, svg, '<image x="5" y="6" width="30" height="20" href="data:image/bmp;base64,');
    const bmp = Buffer.from(svg.match(/base64,([^"]*)/)[1], 'base64');
    assert(`${name} writes a BMP whose pixels start after the headers`,
      bmp.toString('latin1', 0, 2) === 'BM' && bmp.readUInt32LE(2) === bmp.length && bmp.readUInt32LE(10) === 54 && bmp.readUInt16LE(54) === 0x3412);
  }

  section('WMF converter — damaged records');
  const RECT = [0x041b, 4, 3, 2, 1];
  has('a polygon draws only the points it holds', styled([0x0324, 999, 0, 0, 9, 0]), 'd="M0 0 L9 0 Z"');
  assert('a polypolygon that claims too many points is skipped', !styled([0x0538, 2, 0xffff, 2, 0, 0], RECT).includes('<path'));
  assert('a bitmap header larger than its record is skipped', !svgOf([0x0f43, 0, 0, 0, ...DEST, 999, 0, ...DIB.slice(2)], RECT).includes('<image'));
  finishAssertions();
});

/** One-byte characters packed into words. */
function ascii(text) {
  const words = [];
  for (let i = 0; i < text.length; i += 2) words.push(text.charCodeAt(i) | ((text.charCodeAt(i + 1) || 0) << 8));
  return words;
}

/** A standard WMF of records given as [function, ...parameter words]. */
function wmf(records) {
  const words = [1, 9, 0x300, 0, 0, 8, 0, 0, 0];
  for (const [func, ...params] of [...records, [0]]) words.push(params.length + 3, 0, func, ...params);
  return new Uint8Array(new Uint16Array(words).buffer);
}

function buildTestWmfWithRect() {
  // METAHEADER(18) + SetWindowOrg(10) + SetWindowExt(10) +
  // CreateBrushIndirect(14) + SelectObject(8) + Rectangle(14) + EOF(6)
  // Total: 80 bytes
  const buf = new Uint8Array(80);
  const dv = new DataView(buf.buffer);
  let off = 0;

  // METAHEADER (18 bytes)
  dv.setUint16(off, 1, true);      // mtType
  dv.setUint16(off + 2, 9, true);  // mtHeaderSize
  dv.setUint16(off + 4, 0x0300, true); // mtVersion
  dv.setUint32(off + 6, 40, true); // mtSize in words (80 bytes)
  dv.setUint16(off + 10, 1, true); // mtNoObjects
  dv.setUint32(off + 12, 7, true); // mtMaxRecord
  dv.setUint16(off + 16, 0, true);
  off = 18;

  // META_SETWINDOWORG (size=5 words, func=0x020B): Y=0, X=0
  dv.setUint32(off, 5, true);
  dv.setUint16(off + 4, 0x020B, true);
  dv.setInt16(off + 6, 0, true);  // Y
  dv.setInt16(off + 8, 0, true);  // X
  off += 10;

  // META_SETWINDOWEXT (size=5 words, func=0x020C): CY=100, CX=200
  dv.setUint32(off, 5, true);
  dv.setUint16(off + 4, 0x020C, true);
  dv.setInt16(off + 6, 100, true); // CY
  dv.setInt16(off + 8, 200, true); // CX
  off += 10;

  // META_CREATEBRUSHINDIRECT (size=7 words, func=0x02FC): solid green
  dv.setUint32(off, 7, true);
  dv.setUint16(off + 4, 0x02FC, true);
  dv.setUint16(off + 6, 0, true);     // BS_SOLID
  dv.setUint8(off + 8, 0x00);         // R
  dv.setUint8(off + 9, 0xFF);         // G
  dv.setUint8(off + 10, 0x00);        // B
  dv.setUint8(off + 11, 0x00);        // reserved
  dv.setInt16(off + 12, 0, true);     // BrushHatch
  off += 14;

  // META_SELECTOBJECT (size=4 words, func=0x012D): object 0
  dv.setUint32(off, 4, true);
  dv.setUint16(off + 4, 0x012D, true);
  dv.setUint16(off + 6, 0, true);
  off += 8;

  // META_RECTANGLE (size=7 words, func=0x041B): bottom=80, right=150, top=10, left=20
  dv.setUint32(off, 7, true);
  dv.setUint16(off + 4, 0x041B, true);
  dv.setInt16(off + 6, 80, true);  // bottom
  dv.setInt16(off + 8, 150, true); // right
  dv.setInt16(off + 10, 10, true); // top
  dv.setInt16(off + 12, 20, true); // left
  off += 14;

  // META_EOF (size=3 words)
  dv.setUint32(off, 3, true);
  dv.setUint16(off + 4, 0, true);
  off += 6;

  return buf.subarray(0, off);
}

function buildTestPlaceableWmf() {
  // PlaceableHeader(22) + METAHEADER(18) +
  // CreateBrushIndirect(14) + SelectObject(8) + Polygon(14 for 3 pts) + EOF(6)
  const buf = new Uint8Array(120);
  const dv = new DataView(buf.buffer);
  let off = 0;

  // Placeable WMF header (22 bytes)
  dv.setUint32(off, 0x9AC6CDD7, true); // magic key
  dv.setUint16(off + 4, 0, true);       // HWmf
  dv.setInt16(off + 6, 0, true);        // BboxLeft
  dv.setInt16(off + 8, 0, true);        // BboxTop
  dv.setInt16(off + 10, 200, true);     // BboxRight
  dv.setInt16(off + 12, 100, true);     // BboxBottom
  dv.setUint16(off + 14, 96, true);     // Inch
  dv.setUint32(off + 16, 0, true);      // Reserved
  dv.setUint16(off + 20, 0, true);      // Checksum (ignored)
  off = 22;

  // METAHEADER (18 bytes)
  dv.setUint16(off, 1, true);
  dv.setUint16(off + 2, 9, true);
  dv.setUint16(off + 4, 0x0300, true);
  dv.setUint32(off + 6, 50, true);  // total size in words
  dv.setUint16(off + 10, 1, true);
  dv.setUint32(off + 12, 7, true);
  dv.setUint16(off + 16, 0, true);
  off += 18;

  // META_CREATEBRUSHINDIRECT: solid red
  dv.setUint32(off, 7, true);
  dv.setUint16(off + 4, 0x02FC, true);
  dv.setUint16(off + 6, 0, true);    // BS_SOLID
  dv.setUint8(off + 8, 0xFF);        // R
  dv.setUint8(off + 9, 0x00);        // G
  dv.setUint8(off + 10, 0x00);       // B
  dv.setUint8(off + 11, 0x00);
  dv.setInt16(off + 12, 0, true);
  off += 14;

  // META_SELECTOBJECT: object 0
  dv.setUint32(off, 4, true);
  dv.setUint16(off + 4, 0x012D, true);
  dv.setUint16(off + 6, 0, true);
  off += 8;

  // META_POLYGON (size = 4 + nPts*2 words): 3 points (triangle)
  // size = 4 + 3*2 = 10 words
  dv.setUint32(off, 10, true);
  dv.setUint16(off + 4, 0x0324, true);
  dv.setInt16(off + 6, 3, true);   // nPts
  // point 1: (10, 90)
  dv.setInt16(off + 8, 10, true);
  dv.setInt16(off + 10, 90, true);
  // point 2: (100, 10)
  dv.setInt16(off + 12, 100, true);
  dv.setInt16(off + 14, 10, true);
  // point 3: (190, 90)
  dv.setInt16(off + 16, 190, true);
  dv.setInt16(off + 18, 90, true);
  off += 20;

  // META_EOF
  dv.setUint32(off, 3, true);
  dv.setUint16(off + 4, 0, true);
  off += 6;

  return buf.subarray(0, off);
}
