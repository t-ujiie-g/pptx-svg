import { test } from 'node:test';
import { expect, assert, section, resetAssertions, finishAssertions } from './_helpers.mjs';

test('EMF converter', async () => {
  resetAssertions();
  const { emfToSvg } = await import('../../dist/emf-converter.js');

  section('EMF converter — invalid input');
  assert('empty data returns ""', emfToSvg(new Uint8Array(0)) === '');
  assert('too small returns ""', emfToSvg(new Uint8Array(50)) === '');
  assert('non-EMF data returns ""', emfToSvg(new Uint8Array(100)) === '');

  section('EMF converter — minimal valid EMF');
  // Build a minimal EMF: header (108 bytes) + EOF record (20 bytes)
  const minEmf = new Uint8Array(128);
  const dv = new DataView(minEmf.buffer);
  // Header record
  dv.setUint32(0, 1, true);     // type = EMR_HEADER
  dv.setUint32(4, 108, true);   // size
  // Bounds: L=0, T=0, R=100, B=50
  dv.setInt32(8, 0, true);
  dv.setInt32(12, 0, true);
  dv.setInt32(16, 100, true);
  dv.setInt32(20, 50, true);
  // Frame (unused but must be present)
  dv.setInt32(24, 0, true);
  dv.setInt32(28, 0, true);
  dv.setInt32(32, 25400, true);
  dv.setInt32(36, 12700, true);
  // Signature " EMF"
  dv.setUint32(40, 0x464D4520, true);
  // Version
  dv.setUint32(44, 0x10000, true);
  // File size, nRecords
  dv.setUint32(48, 128, true);
  dv.setUint32(52, 2, true);
  // EOF record at offset 108
  dv.setUint32(108, 0x0E, true);  // type = EMR_EOF
  dv.setUint32(112, 20, true);    // size

  const minResult = emfToSvg(minEmf);
  assert('minimal EMF returns "" (no drawing commands)', minResult === '');

  section('EMF converter — EMF with filled path');
  const pathEmf = buildTestEmfWithPath();
  const pathResult = emfToSvg(pathEmf);
  assert('path EMF returns non-empty SVG', pathResult.length > 0);
  assert('SVG starts with <svg', pathResult.startsWith('<svg'));
  assert('SVG ends with </svg>', pathResult.endsWith('</svg>'));
  assert('SVG contains <path', pathResult.includes('<path '));
  assert('SVG contains fill color', pathResult.includes('#ff0000'));
  assert('SVG has viewBox', pathResult.includes('viewBox='));

  section('EMF converter — window extent mapping');
  // A window without map mode or viewport fills the picture: (190, 90) of 200×100 → 100×50.
  const wndResult = emfToSvg(buildTestEmfWithWindowExtent());
  assert('viewBox is the picture in device units', wndResult.includes('viewBox="0 0 100 50"'), wndResult);
  assert('width/height uses device bounds', wndResult.includes('width="100"') && wndResult.includes('height="50"'));
  assert('window units are scaled to the picture', wndResult.includes('d="M5 5L95 45Z"'), wndResult);

  const pathOf = (...records) => (emfToSvg(emf(...records)).match(/<path d="([^"]*)"(?![^>]*\/><\/clipPath>)/) || [])[1];
  const RECT = [43, 10, 10, 30, 20];
  // Window 1000×500 onto a 100×50 viewport.
  const MAPPED = [[17, 8], [10, 0, 0], [9, 1000, 500], [12, 0, 0], [11, 100, 50]];

  section('EMF converter — coordinate systems');
  assert('MM_TEXT draws in pixels', pathOf([17, 1], RECT) === 'M10 10L30 10 30 20 10 20Z', pathOf([17, 1], RECT));
  assert('window and viewport scale and move', pathOf(...MAPPED, [12, 5, 5], [43, 100, 100, 300, 200]) === 'M15 15L35 15 35 25 15 25Z');
  assert('world transform applies before the window', pathOf(...MAPPED, [35, f(2), f(0), f(0), f(2), f(100), f(0)], [43, 0, 0, 100, 100]) === 'M10 0L30 0 30 20 10 20Z');
  assert('MWT_LEFTMULTIPLY applies the new transform first',
    pathOf([17, 1], [35, f(2), f(0), f(0), f(2), f(0), f(0)], [36, f(1), f(0), f(0), f(1), f(5), f(0), 2], [43, 0, 0, 10, 10]) === 'M10 0L30 0 30 20 10 20Z');
  assert('RESTOREDC brings the transform back',
    pathOf([17, 1], [33], [35, f(9), f(0), f(0), f(9), f(0), f(0)], [34, -1], RECT) === 'M10 10L30 10 30 20 10 20Z');

  section('EMF converter — shapes');
  assert('POLYPOLYGON keeps every figure',
    pathOf([17, 1], [8, 0, 0, 0, 0, 2, 6, 3, 3, 0, 0, 9, 0, 9, 9, 1, 1, 2, 1, 2, 2]) === 'M0 0L9 0 9 9ZM1 1L2 1 2 2Z');
  assert('LINETO outside a path continues from the current position',
    pathOf([17, 1], [27, 1, 2], [54, 3, 4]) === 'M1 2L3 4');
  assert('POLYBEZIERTO outside a path is drawn',
    pathOf([17, 1], [27, 0, 0], [5, 0, 0, 0, 0, 3, 1, 1, 2, 2, 3, 3]) === 'M0 0C1 1 2 2 3 3');
  assert('a quarter pie goes counterclockwise from start to end',
    /^M50 25C50 25 70 25 70 25 70 13\.954 61\.046 5 50 5Z$/.test(pathOf([17, 1], [47, 30, 5, 70, 45, 70, 25, 50, 5]) ?? ''),
    pathOf([17, 1], [47, 30, 5, 70, 45, 70, 25, 50, 5]));

  section('EMF converter — clipping');
  const clipped = emfToSvg(emf([17, 1], [33], [30, 0, 0, 40, 40], [30, 20, 10, 90, 90], RECT, [34, -1], RECT));
  assert('INTERSECTCLIPRECT narrows the clip', clipped.includes('<clipPath id="c0"><path d="M20 10H40V40H20Z"/></clipPath>'), clipped);
  assert('RESTOREDC removes the clip', (clipped.match(/clip-path="url\(#c0\)"/g) || []).length === 1);
  const deep = emfToSvg(emf([17, 1], ...Array.from({ length: 5000 }, () => [67, 1]), RECT));
  assert('clip paths nest to a limited depth', (deep.match(/<clipPath/g) || []).length <= 32);

  section('EMF converter — text');
  const text = (x, y, str, dx) => {
    const chars = [...str].map(c => c.charCodeAt(0));
    if (chars.length % 2) chars.push(0);
    const words = [];
    for (let i = 0; i < chars.length; i += 2) words.push(chars[i] | (chars[i + 1] << 16));
    return [84, 0, 0, 0, 0, 1, f(1), f(1), x, y, str.length, 76, 0, 0, 0, 0, 0, 76 + words.length * 4, ...words, ...Array(str.length).fill(dx)];
  };
  const textResult = emfToSvg(emf(...MAPPED, [18, 1], [22, 24 | 6], text(500, 200, 'A<b', 40)));
  assert('text is placed by its reference point', textResult.includes('matrix(1 0 0 1 50 20)'), textResult);
  assert('TA_CENTER centers and TA_BASELINE sits on the point', textResult.includes('text-anchor="middle"') && textResult.includes('<text y="0"'));
  assert('character advances set the width', textResult.includes('textLength="12"'), textResult);
  assert('text is escaped', textResult.includes('>A&lt;b</text>'));

  section('EMF converter — damaged files');
  assert('a truncated record is skipped, not the picture', pathOf([17, 1], [47, 1], [8, 0, 0, 0, 0, 0xffffffff], RECT) === 'M10 10L30 10 30 20 10 20Z');
  assert('non-finite transforms draw nothing', emfToSvg(emf([17, 1], [35, f(NaN), f(0), f(0), f(1), f(0), f(0)], RECT)) === '');
  finishAssertions();
});

function buildTestEmfWithPath() {
  // Header, brush, select, path (triangle), fill, EOF.
  const buf = new Uint8Array(280);
  const dv = new DataView(buf.buffer);

  // Header (108)
  dv.setUint32(0, 1, true); dv.setUint32(4, 108, true);
  dv.setInt32(8, 0, true); dv.setInt32(12, 0, true);
  dv.setInt32(16, 100, true); dv.setInt32(20, 50, true);
  dv.setInt32(24, 0, true); dv.setInt32(28, 0, true);
  dv.setInt32(32, 25400, true); dv.setInt32(36, 12700, true);
  dv.setUint32(40, 0x464D4520, true);
  dv.setUint32(44, 0x10000, true);
  dv.setUint32(48, 280, true); dv.setUint32(52, 10, true);
  let off = 108;

  // CreateBrushIndirect (type=0x27, size=24): ihBrush=0, style=0(solid), color=red
  dv.setUint32(off, 0x27, true); dv.setUint32(off + 4, 24, true);
  dv.setUint32(off + 8, 0, true);   // ihBrush
  dv.setUint32(off + 12, 0, true);  // style = BS_SOLID
  dv.setUint8(off + 16, 0xFF);      // R
  dv.setUint8(off + 17, 0x00);      // G
  dv.setUint8(off + 18, 0x00);      // B
  off += 24;

  // SelectObject (type=0x25, size=12): ihObject=0
  dv.setUint32(off, 0x25, true); dv.setUint32(off + 4, 12, true);
  dv.setUint32(off + 8, 0, true);
  off += 12;

  // BeginPath (type=0x3B, size=8)
  dv.setUint32(off, 0x3B, true); dv.setUint32(off + 4, 8, true);
  off += 8;

  // MoveToEx (type=0x1B, size=16): x=10, y=40
  dv.setUint32(off, 0x1B, true); dv.setUint32(off + 4, 16, true);
  dv.setInt32(off + 8, 10, true); dv.setInt32(off + 12, 40, true);
  off += 16;

  // PolyLineTo16 (type=0x59, size=28+nPts*4): bounds(16) + count(4) + 2 pts (8)
  // bounds: L=50,T=10,R=90,B=40, count=2, pts: (50,10), (90,40)
  const nPts = 2;
  const plySize = 28 + nPts * 4;
  dv.setUint32(off, 0x59, true); dv.setUint32(off + 4, plySize, true);
  dv.setInt32(off + 8, 10, true);   // bounds L
  dv.setInt32(off + 12, 10, true);  // bounds T
  dv.setInt32(off + 16, 90, true);  // bounds R
  dv.setInt32(off + 20, 40, true);  // bounds B
  dv.setUint32(off + 24, nPts, true);
  dv.setInt16(off + 28, 50, true); dv.setInt16(off + 30, 10, true);
  dv.setInt16(off + 32, 90, true); dv.setInt16(off + 34, 40, true);
  off += plySize;

  // CloseFigure (type=0x3D, size=8)
  dv.setUint32(off, 0x3D, true); dv.setUint32(off + 4, 8, true);
  off += 8;

  // EndPath (type=0x3C, size=8)
  dv.setUint32(off, 0x3C, true); dv.setUint32(off + 4, 8, true);
  off += 8;

  // FillPath (type=0x3E, size=24): bounds(16)
  dv.setUint32(off, 0x3E, true); dv.setUint32(off + 4, 24, true);
  dv.setInt32(off + 8, 10, true); dv.setInt32(off + 12, 10, true);
  dv.setInt32(off + 16, 90, true); dv.setInt32(off + 20, 40, true);
  off += 24;

  // EOF (type=0x0E, size=20)
  dv.setUint32(off, 0x0E, true); dv.setUint32(off + 4, 20, true);
  off += 20;

  return buf.subarray(0, off);
}

function buildTestEmfWithWindowExtent() {
  // Header + SetWindowOrgEx + SetWindowExtEx + CreateBrush + SelectObj +
  // BeginPath + MoveToEx + PolyLineTo16(1pt) + CloseFigure + EndPath + FillPath + EOF
  const buf = new Uint8Array(300);
  const dv = new DataView(buf.buffer);

  // Header (108) — device bounds: 100x50
  dv.setUint32(0, 1, true); dv.setUint32(4, 108, true);
  dv.setInt32(8, 0, true); dv.setInt32(12, 0, true);
  dv.setInt32(16, 100, true); dv.setInt32(20, 50, true);
  dv.setInt32(24, 0, true); dv.setInt32(28, 0, true);
  dv.setInt32(32, 25400, true); dv.setInt32(36, 12700, true);
  dv.setUint32(40, 0x464D4520, true);
  dv.setUint32(44, 0x10000, true);
  dv.setUint32(48, 300, true); dv.setUint32(52, 12, true);
  let off = 108;

  // SetWindowOrgEx (type=0x0A, size=16): x=0, y=0
  dv.setUint32(off, 0x0A, true); dv.setUint32(off + 4, 16, true);
  dv.setInt32(off + 8, 0, true); dv.setInt32(off + 12, 0, true);
  off += 16;

  // SetWindowExtEx (type=0x09, size=16): cx=200, cy=100
  dv.setUint32(off, 0x09, true); dv.setUint32(off + 4, 16, true);
  dv.setInt32(off + 8, 200, true); dv.setInt32(off + 12, 100, true);
  off += 16;

  // CreateBrushIndirect (type=0x27, size=24): solid blue
  dv.setUint32(off, 0x27, true); dv.setUint32(off + 4, 24, true);
  dv.setUint32(off + 8, 0, true);
  dv.setUint32(off + 12, 0, true); // BS_SOLID
  dv.setUint8(off + 16, 0x00); dv.setUint8(off + 17, 0x00); dv.setUint8(off + 18, 0xFF);
  off += 24;

  // SelectObject (type=0x25, size=12)
  dv.setUint32(off, 0x25, true); dv.setUint32(off + 4, 12, true);
  dv.setUint32(off + 8, 0, true);
  off += 12;

  // BeginPath
  dv.setUint32(off, 0x3B, true); dv.setUint32(off + 4, 8, true);
  off += 8;

  // MoveToEx: (10, 10)
  dv.setUint32(off, 0x1B, true); dv.setUint32(off + 4, 16, true);
  dv.setInt32(off + 8, 10, true); dv.setInt32(off + 12, 10, true);
  off += 16;

  // PolyLineTo16: 1 point (190, 90)
  dv.setUint32(off, 0x59, true); dv.setUint32(off + 4, 32, true);
  dv.setInt32(off + 8, 10, true); dv.setInt32(off + 12, 10, true);
  dv.setInt32(off + 16, 190, true); dv.setInt32(off + 20, 90, true);
  dv.setUint32(off + 24, 1, true);
  dv.setInt16(off + 28, 190, true); dv.setInt16(off + 30, 90, true);
  off += 32;

  // CloseFigure
  dv.setUint32(off, 0x3D, true); dv.setUint32(off + 4, 8, true);
  off += 8;

  // EndPath
  dv.setUint32(off, 0x3C, true); dv.setUint32(off + 4, 8, true);
  off += 8;

  // FillPath (24)
  dv.setUint32(off, 0x3E, true); dv.setUint32(off + 4, 24, true);
  off += 24;

  // EOF (20)
  dv.setUint32(off, 0x0E, true); dv.setUint32(off + 4, 20, true);
  off += 20;

  return buf.subarray(0, off);
}

/** A float record field, as the 32 bits that hold it. */
function f(value) {
  return new Int32Array(new Float32Array([value]).buffer)[0];
}

/** An EMF of 100×50 pixels from records given as [type, ...32-bit fields]. */
function emf(...records) {
  const header = [1, 88, 0, 0, 100, 50, 0, 0, 10000, 5000, 0x464d4520, 0x10000, 0, 0, 0, 0, 0, 0, 100, 50, 100, 50];
  const words = [...header];
  for (const [type, ...fields] of [...records, [14, 0, 16, 20]]) words.push(type, 8 + fields.length * 4, ...fields);
  return new Uint8Array(new Int32Array(words).buffer);
}
