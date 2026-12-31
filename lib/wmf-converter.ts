/** WMF (standard or placeable) → SVG for the records PowerPoint uses: paths, pens/brushes, text, bitmaps. */

import { cleanText, escapeXml } from './emf-svg.js';
import { bytesToBase64 } from './utils.js';

const META_EOF                  = 0x0000;
const META_SETPOLYFILLMODE      = 0x0106;
const META_SETTEXTCOLOR         = 0x0209;
const META_SETWINDOWORG         = 0x020B;
const META_SETWINDOWEXT         = 0x020C;
const META_MOVETO               = 0x0214;
const META_LINETO               = 0x0213;
const META_RECTANGLE            = 0x041B;
const META_ROUNDRECT            = 0x061C;
const META_ELLIPSE              = 0x0418;
const META_POLYGON              = 0x0324;
const META_POLYLINE             = 0x0325;
const META_POLYPOLYGON          = 0x0538;
const META_ARC                  = 0x0817;
const META_PIE                  = 0x081A;
const META_CHORD                = 0x0830;
const META_CREATEPENINDIRECT    = 0x02FA;
const META_CREATEBRUSHINDIRECT  = 0x02FC;
const META_CREATEFONTINDIRECT   = 0x02FB;
const META_CREATEPALETTE       = 0x00F7;
const META_CREATEPATTERNBRUSH  = 0x01F9;
const META_DIBCREATEPATTERNBRUSH = 0x0142;
const META_CREATEREGION        = 0x06FF;
const META_SELECTOBJECT         = 0x012D;
const META_DELETEOBJECT         = 0x01F0;
const META_SAVEDC               = 0x001E;
const META_RESTOREDC            = 0x0127;
const META_EXTTEXTOUT           = 0x0A32;
const META_TEXTOUT              = 0x0521;
const META_STRETCHDIB           = 0x0F43;
const META_DIBSTRETCHBLT        = 0x0B41;

// Placeable WMF magic
const PLACEABLE_KEY = 0x9AC6CDD7;
const BMP_HEADER_SIZE = 14;

interface WmfPen {
  style: number;  // 0=solid, 1=dash, 5=null
  width: number;
  color: string;
}

interface WmfBrush {
  style: number;  // 0=solid, 1=null/hollow
  color: string;
}

interface WmfFont {
  height: number;
  weight: number;
  italic: boolean;
  faceName: string;
}

/** An object that is not drawn with, but takes up an index. */
type WmfUnsupported = Record<string, never>;

type WmfObject = WmfPen | WmfBrush | WmfFont | WmfUnsupported;

interface WmfState {
  textColor: string;
  pen: WmfPen;
  brush: WmfBrush;
  font: WmfFont;
  curX: number;
  curY: number;
  fillMode: number;  // 1=alternate(evenodd), 2=winding
}

function defaultPen(): WmfPen {
  return { style: 0, width: 1, color: '#000000' };
}

function defaultBrush(): WmfBrush {
  return { style: 0, color: '#ffffff' };
}

function defaultFont(): WmfFont {
  return { height: 16, weight: 400, italic: false, faceName: 'Arial' };
}

function cloneState(s: WmfState): WmfState {
  return {
    textColor: s.textColor,
    pen: { ...s.pen },
    brush: { ...s.brush },
    font: { ...s.font },
    curX: s.curX,
    curY: s.curY,
    fillMode: s.fillMode,
  };
}

/** Read a WMF COLORREF (4 bytes: R, G, B, reserved) */
function colorFromRGB(dv: DataView, offset: number): string {
  const r = dv.getUint8(offset);
  const g = dv.getUint8(offset + 1);
  const b = dv.getUint8(offset + 2);
  return `#${hex2(r)}${hex2(g)}${hex2(b)}`;
}

function hex2(n: number): string {
  return n.toString(16).padStart(2, '0');
}

function fillAttr({ brush }: WmfState): string {
  return `fill="${brush.style === 1 ? 'none' : brush.color}"`;
}

function fillRuleAttr({ fillMode }: WmfState): string {
  return fillMode === 1 ? ' fill-rule="evenodd"' : '';
}

function strokeAttr({ pen }: WmfState): string {
  return `stroke="${pen.style === 5 ? 'none' : pen.color}" stroke-width="${pen.width}"`;
}

/** `count` points (x, y as int16) as path data, each followed by a space. */
function pointsPath(dv: DataView, at: number, count: number): string {
  let d = '';
  for (let i = 0; i < count; i++) {
    d += `${i === 0 ? 'M' : 'L'}${dv.getInt16(at + i * 4, true)} ${dv.getInt16(at + i * 4 + 2, true)} `;
  }
  return d;
}

/** Path data for an int16 count and its points, as many as the record holds. */
function countedPointsPath(dv: DataView, at: number, recEnd: number): string {
  const capacity = Math.floor((recEnd - (at + 2)) / 4);
  return pointsPath(dv, at + 2, Math.min(dv.getInt16(at, true), capacity));
}

/** The one-byte characters in [from, to), up to the first NUL. */
function readText(dv: DataView, from: number, to: number): string {
  let text = '';
  for (let i = from; i < to; i++) {
    const ch = dv.getUint8(i);
    if (ch === 0) break;
    text += String.fromCharCode(ch);
  }
  return text;
}

function textElement({ font, textColor }: WmfState, x: number, y: number, text: string): string {
  return `<text x="${x}" y="${y}" ` +
    `font-family="${escapeXml(cleanText(font.faceName))}" font-size="${font.height}" ` +
    `font-weight="${font.weight >= 700 ? 'bold' : 'normal'}" font-style="${font.italic ? 'italic' : 'normal'}" ` +
    `fill="${textColor}">${escapeXml(cleanText(text))}</text>`;
}

/** An `<image>` for the source size and origin, the destination and the DIB at `at`, or "". */
function dibElement(data: Uint8Array, dv: DataView, at: number, recEnd: number): string {
  // int16 fields: srcH, srcW, ySrc, xSrc, destH, destW, yDest, xDest. The source is not cropped.
  const h = Math.abs(dv.getInt16(at + 8, true));
  const w = Math.abs(dv.getInt16(at + 10, true));
  const y = dv.getInt16(at + 12, true);
  const x = dv.getInt16(at + 14, true);
  const dibStart = at + 16;
  const dibSize = recEnd - dibStart;
  if (dibSize <= 12 || w === 0 || h === 0) return '';

  const headerSize = dv.getUint32(dibStart, true);
  if (headerSize < 12 || headerSize > dibSize) return '';
  const bitCount = dv.getUint16(dibStart + 14, true);
  let paletteEntries = headerSize >= 36 ? dv.getUint32(dibStart + 32, true) : 0;
  if (paletteEntries === 0 && bitCount <= 8) paletteEntries = 1 << bitCount;
  const pixelOffset = headerSize + paletteEntries * 4;
  if (dibSize <= pixelOffset) return '';

  const bmp = new Uint8Array(BMP_HEADER_SIZE + dibSize);
  const bmpDv = new DataView(bmp.buffer);
  bmp[0] = 0x42; bmp[1] = 0x4D; // "BM"
  bmpDv.setUint32(2, bmp.length, true);
  bmpDv.setUint32(10, BMP_HEADER_SIZE + pixelOffset, true);
  bmp.set(data.subarray(dibStart, recEnd), BMP_HEADER_SIZE);
  return `<image x="${x}" y="${y}" width="${w}" height="${h}" href="data:image/bmp;base64,${bytesToBase64(bmp)}" />`;
}

/** Convert WMF bytes to SVG markup, or "" if they can't be parsed. */
export function wmfToSvg(data: Uint8Array): string {
  try {
    return parseWmf(data);
  } catch {
    return '';
  }
}

function parseWmf(data: Uint8Array): string {
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  if (data.length < 18) return '';

  let offset = 0;

  let bboxL = 0, bboxT = 0, bboxR = 0, bboxB = 0;
  let unitsPerInch = 96;
  let isPlaceable = false;

  if (data.length >= 22 && dv.getUint32(0, true) === PLACEABLE_KEY) {
    isPlaceable = true;
    // Placeable header (22 bytes): +4 HWmf, +6 bbox L/T/R/B (int16 each), +14 inch,
    // +16 reserved(4), +20 checksum.
    bboxL = dv.getInt16(6, true);
    bboxT = dv.getInt16(8, true);
    bboxR = dv.getInt16(10, true);
    bboxB = dv.getInt16(12, true);
    unitsPerInch = dv.getUint16(14, true);
    if (unitsPerInch === 0) unitsPerInch = 96;
    offset = 22;
  }

  if (offset + 18 > data.length) return '';
  const mtType = dv.getUint16(offset, true);          // 1=memory, 2=disk
  const mtHeaderSize = dv.getUint16(offset + 2, true); // Size in words (should be 9)
  // +4 mtVersion, +6 mtSize (total size in words) are not needed.
  const mtNoObjects = dv.getUint16(offset + 10, true);

  if ((mtType !== 1 && mtType !== 2) || mtHeaderSize < 9) return '';

  const headerBytes = mtHeaderSize * 2;
  offset += headerBytes;

  const objects = new Map<number, WmfObject>();
  let nextObjIdx = 0;
  const maxObjects = mtNoObjects || 256;

  const state: WmfState = {
    textColor: '#000000',
    pen: defaultPen(),
    brush: defaultBrush(),
    font: defaultFont(),
    curX: 0,
    curY: 0,
    fillMode: 1,
  };
  const stateStack: WmfState[] = [];

  let winOrgX = isPlaceable ? bboxL : 0;
  let winOrgY = isPlaceable ? bboxT : 0;
  let winExtCx = isPlaceable ? (bboxR - bboxL) : 0;
  let winExtCy = isPlaceable ? (bboxB - bboxT) : 0;

  const svgParts: string[] = [];

  while (offset + 6 <= data.length) {
    const recSizeWords = dv.getUint32(offset, true);
    const recFunc = dv.getUint16(offset + 4, true);
    const recSizeBytes = recSizeWords * 2;

    if (recSizeBytes < 6 || offset + recSizeBytes > data.length) break;
    if (recFunc === META_EOF) break;

    // Parameters start at offset + 6
    const p = offset + 6;

    switch (recFunc) {
      case META_SETWINDOWORG:
        // Parameters: Y(int16), X(int16) — NOTE: Y before X in WMF
        winOrgY = dv.getInt16(p, true);
        winOrgX = dv.getInt16(p + 2, true);
        break;

      case META_SETWINDOWEXT:
        winExtCy = dv.getInt16(p, true);
        winExtCx = dv.getInt16(p + 2, true);
        break;

      case META_SETTEXTCOLOR:
        state.textColor = colorFromRGB(dv, p);
        break;

      case META_SETPOLYFILLMODE:
        state.fillMode = dv.getInt16(p, true);
        break;

      case META_MOVETO:
        // Parameters: Y(int16), X(int16)
        state.curY = dv.getInt16(p, true);
        state.curX = dv.getInt16(p + 2, true);
        break;

      case META_LINETO: {
        const ly = dv.getInt16(p, true);
        const lx = dv.getInt16(p + 2, true);
        if (state.pen.style !== 5) {
          svgParts.push(
            `<line x1="${state.curX}" y1="${state.curY}" x2="${lx}" y2="${ly}" ` +
            `${strokeAttr(state)} />`
          );
        }
        state.curX = lx;
        state.curY = ly;
        break;
      }

      case META_RECTANGLE: {
        // Parameters: Bottom(int16), Right(int16), Top(int16), Left(int16)
        const rb = dv.getInt16(p, true);
        const rr = dv.getInt16(p + 2, true);
        const rt = dv.getInt16(p + 4, true);
        const rl = dv.getInt16(p + 6, true);
        svgParts.push(
          `<rect x="${rl}" y="${rt}" width="${rr - rl}" height="${rb - rt}" ` +
          `${fillAttr(state)} ${strokeAttr(state)} />`
        );
        break;
      }

      case META_ROUNDRECT: {
        // Parameters: ellipseH(int16), ellipseW(int16), Bottom, Right, Top, Left
        const ey = dv.getInt16(p, true);
        const ex = dv.getInt16(p + 2, true);
        const rb = dv.getInt16(p + 4, true);
        const rr = dv.getInt16(p + 6, true);
        const rt = dv.getInt16(p + 8, true);
        const rl = dv.getInt16(p + 10, true);
        const rx = Math.abs(ex) / 2;
        const ry = Math.abs(ey) / 2;
        svgParts.push(
          `<rect x="${rl}" y="${rt}" width="${rr - rl}" height="${rb - rt}" ` +
          `rx="${rx}" ry="${ry}" ` +
          `${fillAttr(state)} ${strokeAttr(state)} />`
        );
        break;
      }

      case META_ELLIPSE: {
        // Parameters: Bottom(int16), Right(int16), Top(int16), Left(int16)
        const eb = dv.getInt16(p, true);
        const er = dv.getInt16(p + 2, true);
        const et = dv.getInt16(p + 4, true);
        const el = dv.getInt16(p + 6, true);
        const ecx = (el + er) / 2;
        const ecy = (et + eb) / 2;
        const erx = (er - el) / 2;
        const ery = (eb - et) / 2;
        svgParts.push(
          `<ellipse cx="${ecx}" cy="${ecy}" rx="${erx}" ry="${ery}" ` +
          `${fillAttr(state)} ${strokeAttr(state)} />`
        );
        break;
      }

      case META_POLYGON: {
        // Parameters: NumberOfPoints(int16), Points[](int16 pairs)
        const d = countedPointsPath(dv, p, offset + recSizeBytes);
        if (d) {
          svgParts.push(
            `<path d="${d}Z" ${fillAttr(state)}${fillRuleAttr(state)} ${strokeAttr(state)} />`
          );
        }
        break;
      }

      case META_POLYLINE: {
        const d = countedPointsPath(dv, p, offset + recSizeBytes);
        if (d) {
          svgParts.push(
            `<path d="${d.trim()}" fill="none" ${strokeAttr(state)} />`
          );
        }
        break;
      }

      case META_POLYPOLYGON: {
        // Parameters: NumberOfPolygons(uint16), PointCounts[](uint16), Points[]
        const recEnd = offset + recSizeBytes;
        const declaredPolys = dv.getUint16(p, true);
        const polyHeaderEnd = p + 2 + declaredPolys * 2;
        // Reject if the count table itself runs past the record.
        if (polyHeaderEnd > recEnd) break;
        const counts: number[] = [];
        let off = p + 2;
        for (let i = 0; i < declaredPolys; i++) {
          counts.push(dv.getUint16(off, true));
          off += 2;
        }
        // Compute total declared points and clamp to remaining record bytes / 4.
        let totalDeclared = 0;
        for (const c of counts) totalDeclared += c;
        const capacityPoints = Math.max(0, Math.floor((recEnd - off) / 4));
        if (totalDeclared > capacityPoints) break; // malformed/malicious — skip
        let d = '';
        for (let poly = 0; poly < declaredPolys; poly++) {
          const cnt = counts[poly];
          d += pointsPath(dv, off, cnt) + 'Z ';
          off += cnt * 4;
        }
        if (d) {
          svgParts.push(
            `<path d="${d.trim()}" ${fillAttr(state)}${fillRuleAttr(state)} ${strokeAttr(state)} />`
          );
        }
        break;
      }

      case META_ARC:
      case META_PIE:
      case META_CHORD: {
        // Parameters: yEnd(16), xEnd(16), yStart(16), xStart(16),
        //             Bottom(16), Right(16), Top(16), Left(16)
        const ye = dv.getInt16(p, true);
        const xe = dv.getInt16(p + 2, true);
        const ys = dv.getInt16(p + 4, true);
        const xs = dv.getInt16(p + 6, true);
        const ab = dv.getInt16(p + 8, true);
        const ar = dv.getInt16(p + 10, true);
        const at = dv.getInt16(p + 12, true);
        const al = dv.getInt16(p + 14, true);
        const acx = (al + ar) / 2;
        const acy = (at + ab) / 2;
        const arx = (ar - al) / 2;
        const ary = (ab - at) / 2;
        if (arx > 0 && ary > 0) {
          const startAngle = Math.atan2((ys - acy) / ary, (xs - acx) / arx);
          const endAngle = Math.atan2((ye - acy) / ary, (xe - acx) / arx);
          const sx = acx + arx * Math.cos(startAngle);
          const sy = acy + ary * Math.sin(startAngle);
          const ex2 = acx + arx * Math.cos(endAngle);
          const ey2 = acy + ary * Math.sin(endAngle);
          let sweep = endAngle - startAngle;
          if (sweep < 0) sweep += Math.PI * 2;
          const largeArc = sweep > Math.PI ? 1 : 0;


          if (recFunc === META_ARC) {
            svgParts.push(
              `<path d="M${sx.toFixed(1)} ${sy.toFixed(1)} A${arx} ${ary} 0 ${largeArc} 1 ${ex2.toFixed(1)} ${ey2.toFixed(1)}" ` +
              `fill="none" ${strokeAttr(state)} />`
            );
          } else if (recFunc === META_PIE) {
            svgParts.push(
              `<path d="M${acx} ${acy} L${sx.toFixed(1)} ${sy.toFixed(1)} A${arx} ${ary} 0 ${largeArc} 1 ${ex2.toFixed(1)} ${ey2.toFixed(1)} Z" ` +
              `${fillAttr(state)} ${strokeAttr(state)} />`
            );
          } else {
            svgParts.push(
              `<path d="M${sx.toFixed(1)} ${sy.toFixed(1)} A${arx} ${ary} 0 ${largeArc} 1 ${ex2.toFixed(1)} ${ey2.toFixed(1)} Z" ` +
              `${fillAttr(state)} ${strokeAttr(state)} />`
            );
          }
        }
        break;
      }

      case META_CREATEPENINDIRECT: {
        // Parameters: PenStyle(int16), WidthX(int16), WidthY(int16), ColorRef(4)
        const penStyle = dv.getUint16(p, true);
        const penWidth = dv.getInt16(p + 2, true);
        // WidthY at p+4 ignored
        const penColor = colorFromRGB(dv, p + 6);
        const idx = allocateObject(objects, nextObjIdx, maxObjects);
        nextObjIdx = idx + 1;
        objects.set(idx, { style: penStyle & 0xf, width: Math.max(1, penWidth), color: penColor } as WmfPen);
        break;
      }

      case META_CREATEBRUSHINDIRECT: {
        // Parameters: BrushStyle(uint16), ColorRef(4), BrushHatch(int16)
        const brushStyle = dv.getUint16(p, true);
        const brushColor = colorFromRGB(dv, p + 2);
        const idx = allocateObject(objects, nextObjIdx, maxObjects);
        nextObjIdx = idx + 1;
        objects.set(idx, { style: brushStyle === 1 || brushStyle === 5 ? 1 : 0, color: brushColor } as WmfBrush);
        break;
      }

      case META_CREATEFONTINDIRECT: {
        // LOGFONT: height, width, escapement, orientation, weight (int16 each), then italic,
        // underline, strikeOut, charSet, out/clip precision, quality, pitch (1 byte each), face name.
        const fontHeight = Math.abs(dv.getInt16(p, true));
        // Width, escapement and orientation (+2..+7) are ignored.
        const fontWeight = dv.getUint16(p + 8, true);
        const fontItalic = dv.getUint8(p + 10) !== 0;
        // Underline through pitch (+11..+17) are ignored.
        const faceName = readText(dv, p + 18, offset + recSizeBytes);
        const idx = allocateObject(objects, nextObjIdx, maxObjects);
        nextObjIdx = idx + 1;
        objects.set(idx, {
          height: fontHeight || 16,
          weight: fontWeight,
          italic: fontItalic,
          faceName: faceName || 'Arial',
        } as WmfFont);
        break;
      }

      case META_CREATEPALETTE:
      case META_CREATEPATTERNBRUSH:
      case META_DIBCREATEPATTERNBRUSH:
      case META_CREATEREGION: {
        const idx = allocateObject(objects, nextObjIdx, maxObjects);
        nextObjIdx = idx + 1;
        objects.set(idx, {});
        break;
      }

      case META_SELECTOBJECT: {
        const ihObj = dv.getUint16(p, true);
        const obj = objects.get(ihObj);
        if (obj) {
          if ('style' in obj && 'width' in obj) state.pen = obj as WmfPen;
          else if ('style' in obj && !('width' in obj)) state.brush = obj as WmfBrush;
          else if ('faceName' in obj) state.font = obj as WmfFont;
        }
        break;
      }

      case META_DELETEOBJECT: {
        const ihDel = dv.getUint16(p, true);
        objects.delete(ihDel);
        if (ihDel < nextObjIdx) nextObjIdx = ihDel;
        break;
      }

      case META_SAVEDC:
        stateStack.push(cloneState(state));
        break;

      case META_RESTOREDC: {
        const nSaved = dv.getInt16(p, true);
        if (nSaved < 0) {
          // Relative: pop |nSaved| states, restore last
          const count = Math.min(Math.abs(nSaved), stateStack.length);
          let restored: WmfState | undefined;
          for (let i = 0; i < count; i++) restored = stateStack.pop();
          if (restored) Object.assign(state, restored);
        } else if (stateStack.length > 0) {
          Object.assign(state, stateStack.pop()!);
        }
        break;
      }

      case META_TEXTOUT: {
        // Parameters: StringLength(int16), String(bytes), Y(int16), X(int16)
        const nChars = dv.getInt16(p, true);
        if (nChars > 0) {
          const text = readText(dv, p + 2, p + 2 + nChars);
          // Y and X follow the string (padded to word boundary)
          const strBytes = nChars + (nChars % 2); // pad to even
          const ty = dv.getInt16(p + 2 + strBytes, true);
          const tx = dv.getInt16(p + 4 + strBytes, true);
          if (text.trim()) {
            svgParts.push(textElement(state, tx, ty, text));
          }
        }
        break;
      }

      case META_EXTTEXTOUT: {
        // Parameters: Y(int16), X(int16), StringLength(int16), fwOpts(uint16),
        //             [Rect(8 bytes if ETO_CLIPPED/ETO_OPAQUE)], String, [Dx[]]
        const ety = dv.getInt16(p, true);
        const etx = dv.getInt16(p + 2, true);
        const nChars = dv.getInt16(p + 4, true);
        const fwOpts = dv.getUint16(p + 6, true);
        const hasRect = (fwOpts & 0x06) !== 0; // ETO_CLIPPED=4, ETO_OPAQUE=2
        const strOff = p + 8 + (hasRect ? 8 : 0);

        if (nChars > 0 && strOff + nChars <= offset + recSizeBytes) {
          const text = readText(dv, strOff, strOff + nChars);
          if (text.trim()) {
            svgParts.push(textElement(state, etx, ety, text));
          }
        }
        break;
      }

      case META_STRETCHDIB:
      case META_DIBSTRETCHBLT: {
        const image = dibElement(data, dv, recFunc === META_STRETCHDIB ? p + 6 : p + 4, offset + recSizeBytes);
        if (image) svgParts.push(image);
        break;
      }
    }

    offset += recSizeBytes;
  }

  if (svgParts.length === 0) return '';

  // Compute physical dimensions from placeable header or window extent
  let vbX = winOrgX, vbY = winOrgY;
  let vbW = winExtCx, vbH = winExtCy;
  if (vbW <= 0 || vbH <= 0) {
    // Fallback if window extent was never set
    vbX = 0; vbY = 0; vbW = 1000; vbH = 1000;
  }

  // Physical size in pixels (from placeable header's inch value)
  const pxW = Math.round(vbW * 96 / unitsPerInch);
  const pxH = Math.round(vbH * 96 / unitsPerInch);

  return (
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${vbX} ${vbY} ${vbW} ${vbH}" ` +
    `width="${pxW}" height="${pxH}" preserveAspectRatio="xMidYMid meet">` +
    svgParts.join('') +
    `</svg>`
  );
}

/** Find the lowest available object table index. */
function allocateObject(objects: Map<number, WmfObject>, hint: number, max: number): number {
  for (let i = hint; i < max; i++) {
    if (!objects.has(i)) return i;
  }
  // Fallback: use hint anyway (may overwrite)
  return hint;
}
