# pptx-svg

[![npm version](https://img.shields.io/npm/v/pptx-svg.svg)](https://www.npmjs.com/package/pptx-svg)
[![npm downloads](https://img.shields.io/npm/dm/pptx-svg.svg)](https://www.npmjs.com/package/pptx-svg)
[![CI](https://github.com/t-ujiie-g/pptx-svg/actions/workflows/ci.yml/badge.svg)](https://github.com/t-ujiie-g/pptx-svg/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/npm/l/pptx-svg.svg)](LICENSE)
[![TypeScript](https://img.shields.io/npm/types/pptx-svg.svg)](https://www.typescriptlang.org/)
[![Node.js](https://img.shields.io/node/v/pptx-svg.svg)](https://nodejs.org/)

PPTX and SVG round-trip conversion library. Runs in the browser and Node.js with zero dependencies.
- [Viewer Demo (Vanilla JS)](https://t-ujiie-g.github.io/pptx-svg/)
- [Editor Demo (React)](https://t-ujiie-g.github.io/pptx-svg/react/)

[Japanese / 日本語](README.ja.md)

## Features

- **PPTX to SVG**: Convert PowerPoint slides to high-quality SVG
- **SVG to PPTX**: Edit SVG and export back to a valid .pptx file (lossless round-trip)
- **Browser & Node.js**: Runs client-side with no server (any browser with WebAssembly GC: Chrome/Edge 119+, Firefox 120+, Safari 18.2+), or server-side on Node.js 22+
- **Zero dependencies**: About 400KB Wasm binary (~145KB gzipped), no npm dependencies
- **Framework-agnostic**: Works with React, Vue, Svelte, vanilla JS, Express, or any framework

## Install

```bash
npm install pptx-svg
```

## Quick Start

```ts
import { PptxRenderer } from 'pptx-svg';

const renderer = new PptxRenderer();
await renderer.init();                        // Wasm loaded automatically

const file = await fetch('presentation.pptx');
await renderer.loadPptx(await file.arrayBuffer());

const svgString = renderer.renderSlideSvg(0); // Slide 1 as SVG
document.getElementById('viewer').innerHTML = svgString;
```

### Node.js

```ts
import { readFileSync } from 'node:fs';
import { PptxRenderer } from 'pptx-svg';

const renderer = new PptxRenderer();
const wasmBytes = readFileSync('node_modules/pptx-svg/dist/main.wasm');
await renderer.init(wasmBytes);  // Accepts Buffer / Uint8Array directly

const pptxBytes = readFileSync('presentation.pptx');
const pptxBuffer = pptxBytes.buffer.slice(
  pptxBytes.byteOffset, pptxBytes.byteOffset + pptxBytes.byteLength
);
await renderer.loadPptx(pptxBuffer);

const svgString = renderer.renderSlideSvg(0);
```

### React

```tsx
import { useEffect, useRef, useState } from 'react';
import { PptxRenderer } from 'pptx-svg';

function SlideViewer({ pptxBuffer }: { pptxBuffer: ArrayBuffer }) {
  const [svg, setSvg] = useState('');
  const rendererRef = useRef<PptxRenderer | null>(null);

  useEffect(() => {
    const renderer = new PptxRenderer();
    rendererRef.current = renderer;
    renderer.init()
      .then(() => renderer.loadPptx(pptxBuffer))
      .then(() => setSvg(renderer.renderSlideSvg(0)));
  }, [pptxBuffer]);

  return <div dangerouslySetInnerHTML={{ __html: svg }} />;
}
```

### Vanilla JS (no bundler)

```html
<script type="importmap">
{ "imports": { "pptx-svg": "https://cdn.jsdelivr.net/npm/pptx-svg/dist/index.js" } }
</script>
<script type="module">
  import { PptxRenderer } from 'pptx-svg';
  const renderer = new PptxRenderer();
  await renderer.init();
  // ...
</script>
```

See [`examples/`](examples/) for complete working examples.
- [Vanilla JS Demo](https://t-ujiie-g.github.io/pptx-svg/)
- [React Demo](https://t-ujiie-g.github.io/pptx-svg/react/)

## API Reference

### `PptxRenderer`

```ts
import { PptxRenderer } from 'pptx-svg';

const renderer = new PptxRenderer(options?);
```

**Options:**

| Option | Type | Default | Description |
|--------|------|---------|-------------|
| `measureText` | `(text, fontFace, fontSizePx) => number` | Canvas 2D | Custom text width measurement. |
| `fontFallbacks` | `Record<string, string[]>` | (built-in) | Custom font fallback mappings. Merged with built-in defaults. |
| `logLevel` | `'silent' \| 'error' \| 'warn' \| 'info' \| 'debug'` | `'error'` | Console output verbosity. |
| `currentDate` | `Date \| string \| () => Date \| string` | `toLocaleDateString()` | Value for auto-updating date placeholders (`<a:fld type="datetime1">`). Pass a fixed value for reproducible output. |

**Methods:**

| Method | Returns | Description |
|--------|---------|-------------|
| `init(wasmSource?)` | `Promise<void>` | Load the Wasm module. No arguments needed in browsers (auto-resolved). Pass URL, ArrayBuffer, or Uint8Array/Buffer (Node.js) to override. |
| `loadPptx(buffer)` | `Promise<{ slideCount }>` | Load a PPTX file from ArrayBuffer. |
| `getSlideCount()` | `number` | Number of slides. |
| `isSlideHidden(idx)` | `boolean` | Check if a slide is hidden (`show="0"`). |
| `renderSlideSvg(idx, options?)` | `string` | Render slide as SVG string (0-indexed). `{ dataAttributes: false }` leaves out the `data-ooxml-*` attributes: much smaller, for display only. |
| `updateSlideFromSvg(idx, svg)` | `string` | Update slide data from edited SVG. Returns `"OK"` or `"ERROR:..."`. |
| `getSlideOoxml(idx)` | `string` | Get OOXML XML for a slide. |
| `exportPptx()` | `Promise<ArrayBuffer>` | Export as .pptx file with modifications applied. |
| `getSlideXmlRaw(idx)` | `string` | Raw slide XML (for debugging). |
| `getEntryList()` | `string[]` | All ZIP entry paths (for debugging). |

**Shape-level Editing Methods:**

| Method | Returns | Description |
|--------|---------|-------------|
| `renderShapeSvg(slideIdx, shapeIdx)` | `string` | Render a single shape as SVG fragment. |
| `updateShapeTransform(slideIdx, shapeIdx, x, y, cx, cy, rot)` | `string` | Update position/size/rotation (EMU). Returns re-rendered SVG. |
| `updateShapesTransform(slideIdx, items)` | `string` | Atomically update several shapes' transforms (one undo step). Returns `OK:<count>`. |
| `updateShapeText(slideIdx, shapeIdx, paraIdx, runIdx, text)` | `string` | Update text content. Returns re-rendered SVG. |
| `updateShapeFill(slideIdx, shapeIdx, r, g, b)` | `string` | Update solid fill color (0-255). Returns re-rendered SVG. |
| `deleteShape(slideIdx, shapeIdx)` | `string` | Delete a shape. A child of a group has the index `(group + 1) * 1000 + child`. |
| `addShape(slideIdx, geomType, x, y, cx, cy, fillR, fillG, fillB)` | `string` | Add a shape (`rect`/`ellipse`/`roundRect`/`line`). Returns `OK:<index>`. Fill -1 = none. |
| `duplicateShape(slideIdx, shapeIdx, dxEmu?, dyEmu?)` | `string` | Duplicate a shape with offset. Returns `OK:<index>`. |
| `updateShapeGradientFill(slideIdx, shapeIdx, angle, stops)` | `string` | Apply linear gradient. `angle` in 60000ths of degree. `stops`: `[{pos,r,g,b}]`. |
| `addShapeText(slideIdx, shapeIdx, text, fontSize?, colorR?, colorG?, colorB?)` | `string` | Add a text paragraph to a shape. `fontSize` in hundredths of a point (e.g. 1800 = 18pt). Returns `OK:<paraIndex>`. |
| `updateShapeStroke(slideIdx, shapeIdx, r, g, b, widthEmu?, dash?)` | `string` | Set stroke. Color -1 = remove. `dash`: `dash`/`dot`/etc. |

**Text Editing Methods:**

| Method | Returns | Description |
|--------|---------|-------------|
| `addParagraph(slideIdx, shapeIdx, text, align?)` | `string` | Add paragraph. `align`: `l`/`ctr`/`r`/`just`/`""`. Returns `OK:<paraIndex>`. |
| `deleteParagraph(slideIdx, shapeIdx, paraIdx)` | `string` | Delete a paragraph. Returns `OK`. |
| `addRun(slideIdx, shapeIdx, paraIdx, text)` | `string` | Add a text run. Returns `OK:<runIndex>`. |
| `deleteRun(slideIdx, shapeIdx, paraIdx, runIdx)` | `string` | Delete a text run. Returns `OK`. |
| `updateTextRunStyle(slideIdx, shapeIdx, paraIdx, runIdx, bold?, italic?)` | `string` | Bold/italic (1=on, 0=off, -1=no change). Returns re-rendered SVG. |
| `updateTextRunFontSize(slideIdx, shapeIdx, paraIdx, runIdx, fontSize)` | `string` | Font size in hundredths of pt (1800=18pt, 0=inherit). Returns re-rendered SVG. |
| `updateTextRunColor(slideIdx, shapeIdx, paraIdx, runIdx, r, g, b)` | `string` | Text color (0-255, r=-1 to inherit). Returns re-rendered SVG. |
| `updateTextRunFont(slideIdx, shapeIdx, paraIdx, runIdx, fontFace?, eaFont?, csFont?)` | `string` | Font family (""=no change). Returns re-rendered SVG. |
| `updateParagraphAlign(slideIdx, shapeIdx, paraIdx, align)` | `string` | Paragraph alignment. Returns re-rendered SVG. |
| `updateTextRunDecoration(slideIdx, shapeIdx, paraIdx, runIdx, underline?, strike?, baseline?)` | `string` | Underline/strike/super-subscript. Returns re-rendered SVG. |

All `update*` methods modify the cached SlideData in-place, mark the slide as modified for export, and return the re-rendered shape SVG. See [`docs/editing-guide.md`](docs/editing-guide.md) for usage patterns.

**Slide Management:**

| Method | Returns | Description |
|--------|---------|-------------|
| `addSlide(afterIdx?, sourceSlideIdx?)` | `Promise<{ slideCount, insertedIdx }>` | Add a blank slide. `afterIdx`: insert after this index (-1 = beginning, omit = end). `sourceSlideIdx`: copy layout from this slide (default: last). |
| `deleteSlide(slideIdx)` | `Promise<{ slideCount }>` | Delete a slide (at least one must remain). |
| `reorderSlides(newOrder)` | `Promise<{ slideCount }>` | Reorder slides. `newOrder[i]` = old index for new position `i`. Must be a valid permutation. |

Slide management methods update `presentation.xml`, `.rels`, and `[Content_Types].xml` automatically. Changes are reflected in `exportPptx()`.

**Image Operations:**

| Method | Returns | Description |
|--------|---------|-------------|
| `addImage(slideIdx, imageData, mimeType, x, y, cx, cy)` | `string` | Add picture shape. Handles media/rels/content-types. Returns `OK:<shapeIdx>`. |
| `replaceImage(slideIdx, shapeIdx, imageData, mimeType)` | `string` | Replace image of existing picture shape. Returns re-rendered SVG. |
| `deleteImage(slideIdx, shapeIdx)` | `string` | Delete picture shape and clean up orphaned media. Returns `OK`. |

Supported MIME types: `image/png`, `image/jpeg`, `image/gif`, `image/bmp`, `image/tiff`, `image/svg+xml`, `image/x-emf`, `image/x-wmf`.

**Undo / Redo:**

| Method | Returns | Description |
|--------|---------|-------------|
| `undo()` | `string` | Revert the most recent edit (or batch). JSON `{ slides, slideCount }`, or `ERROR:nothing to undo`. |
| `redo()` | `string` | Re-apply the most recently undone edit. JSON `{ slides, slideCount }`, or `ERROR:nothing to redo`. |
| `canUndo()` / `canRedo()` | `boolean` | Whether an undo / redo step is available. |
| `beginBatch()` / `endBatch()` | `void` | Collapse multiple edits into one undo step (nestable). |
| `clearHistory()` | `void` | Discard all history (also cleared on `loadPptx`). |

Every mutating editing method records a checkpoint automatically. Configure depth via `new PptxRenderer({ maxHistory: 50 })`. See [docs/editing-guide.md](docs/editing-guide.md#undo--redo).

**Inline Text Editing:**

| Method | Returns | Description |
|--------|---------|-------------|
| `getTextLayout(slideIdx, shapeIdx)` | `string` | JSON text geometry (EMU): box + lines → run boxes → per-character boxes. For carets/selections. |
| `hitTestText(slideIdx, shapeIdx, xEmu, yEmu)` | `string` | JSON `{ paraIdx, runIdx, charOffset, paraOffset }` for a click point (EMU). |
| `replaceTextRange(slideIdx, shapeIdx, startPara, startChar, endPara, endChar, newText)` | `string` | Replace a text range (paragraph-level offsets), preserving boundary run formatting. `\n` splits paragraphs. Undoable. |

For double-click-to-type editing with a `contentEditable` overlay. See [docs/editing-guide.md](docs/editing-guide.md#inline-text-editing).

**Z-Order:**

| Method | Returns | Description |
|--------|---------|-------------|
| `bringToFront(slideIdx, shapeIdx)` / `sendToBack(...)` | `string` | Move a shape to the front / back of the z-order. Returns `OK:<newShapeIdx>`. |
| `bringForward(slideIdx, shapeIdx)` / `sendBackward(...)` | `string` | Move a shape one step toward the front / back (no-op at the edge). Returns `OK:<newShapeIdx>`. |

z-order is shape-array order (later = front). All four are undoable.

**Copy / Paste (cross-slide):**

| Method | Returns | Description |
|--------|---------|-------------|
| `getShapeSpec(slideIdx, shapeIdx)` | `string` | Copy a shape to a portable JSON spec (images inlined as base64). |
| `insertShapeSpec(slideIdx, spec, dxEmu?, dyEmu?)` | `string` | Paste a shape spec onto a slide (re-links media to fresh rIds). Returns `OK:<index>`. Undoable. |

Supports pasting onto a different slide/presentation. See [docs/editing-guide.md](docs/editing-guide.md#copy--paste-cross-slide).

**Table Editing:**

| Method | Returns | Description |
|--------|---------|-------------|
| `updateTableCellText(slideIdx, shapeIdx, row, col, text)` | `string` | Set a table cell's text. Returns re-rendered SVG. |
| `addTableRow(slideIdx, shapeIdx, afterRow?)` / `deleteTableRow(slideIdx, shapeIdx, row)` | `string` | Insert / delete a table row. |
| `addTableColumn(slideIdx, shapeIdx, afterCol?, widthEmu?)` / `deleteTableColumn(slideIdx, shapeIdx, col)` | `string` | Insert / delete a table column. |

All undoable; merged cells grow, shrink and move with row/column edits. See [docs/editing-guide.md](docs/editing-guide.md#table-editing).

**Notes & Comments:**

| Method | Returns | Description |
|--------|---------|-------------|
| `getSlideNotes(idx)` | `string[]` | Speaker notes as array of paragraph strings. |
| `getSlideComments(idx)` | `SlideComment[]` | Comments with text, author ID, date, and position. |
| `getCommentAuthors()` | `CommentAuthor[]` | All comment authors (id, name, initials). |

Notes and comments are automatically preserved in round-trip export.

**Unit Conversion Helpers:**

```ts
import { pxToEmu, emuToPx, ptToHundredths, hundredthsToPt, degreesToOoxml, ooxmlToDegrees } from 'pptx-svg';

pxToEmu(100)          // 952500 EMU
emuToPx(914400)       // 96 px
ptToHundredths(18)    // 1800
hundredthsToPt(1800)  // 18
degreesToOoxml(90)    // 5400000
ooxmlToDegrees(5400000) // 90
```

**SVG DOM Helpers:**

```ts
import { findShapeElement, getShapeTransform, getAllShapes, getSlideScale } from 'pptx-svg';

const shapes = getAllShapes(svgElement);           // All shape <g> elements
const g = findShapeElement(svgElement, 0);         // Shape by index
const transform = getShapeTransform(g);            // { x, y, cx, cy, rot } in EMU
const scale = getSlideScale(svgElement);           // EMU per SVG pixel
```

## Supported Features

### Fully Supported

- **Shapes**: AutoShape (rect, ellipse, roundRect, line, all 187 ECMA-376 preset geometries), custom geometry (`a:custGeom`), connectors (straight/elbow/curved)
- **Text**: Paragraphs, runs, bullets (char/auto/image), fonts (Latin/EA/CS/Symbol), bold/italic/underline/strikethrough, superscript/subscript, character spacing, kerning, capitalization, hyperlinks, tabs, RTL, justify (word-spacing distribution)
- **Text body**: Vertical alignment, margins, auto-fit, font scale, rotation, vertical text, multi-column, text warp (prstTxWarp)
- **Fill**: Solid color, gradient (linear/radial with stops), pattern (48 presets), image fill (stretch/tile/crop)
- **Stroke**: 11 dash patterns, 5 arrow types, line cap/join, compound lines, gradient/pattern stroke
- **Effects**: Outer shadow, inner shadow, preset shadow, glow, soft edge, reflection, blur, fill overlay (all via SVG filters)
- **Images**: PNG/JPEG/GIF/SVG, crop, alpha, brightness/contrast, duotone, color change
- **Tables**: Cell merge (grid span, row span), borders (including diagonal), margins, anchoring, table styles, conditional formatting (banded rows/cols, first/last row/col)
- **Charts**: Bar (clustered/stacked/percentStacked), Line, Pie, Doughnut, Scatter, Area, Radar, Bubble, Stock, Surface, OfPie (13 classic types) + Waterfall, Treemap, Sunburst, Histogram, Box & Whisker, Funnel (6 Office 2016+ cx:chart types), data labels, data points, trendlines, error bars, composite charts
- **Group shapes**: Recursive nesting with coordinate transforms
- **Accessibility**: Shape alt text (`descr`/`title`) as SVG `<title>`; shape ids and names kept on export
- **Theme**: 12 theme colors, font scheme, all color modifiers (tint, shade, saturation, luminance, etc.)
- **Master/Layout inheritance**: Placeholder inheritance, `p:clrMapOvr`
- **Background**: Solid, gradient, image, pattern backgrounds
- **3D**: Data preservation for round-trip (bevel, extrusion, contour, material, camera, lighting)
- **Placeholder auto content**: Slide number, date, footer
- **Speaker notes**: Read via `getSlideNotes()`, preserved in round-trip export
- **Comments**: Read via `getSlideComments()` / `getCommentAuthors()`, preserved in round-trip export
- **SmartArt**: Fallback shapes from `mc:AlternateContent` rendered; `mc:Choice` (DiagramML) preserved for round-trip
- **OLE / Embedded objects**: Fallback image from `p:oleObj` rendered; original XML preserved for round-trip
- **Media** (video/audio): Poster frame image rendered; original XML preserved for round-trip
- **EMF / WMF images**: Converted to SVG at runtime via built-in converter, including EMF+
- **Math equations** (OMML `m:oMath`): SVG rendering of fractions, radicals, integrals, matrices, accents, and operators; original XML preserved for round-trip

### Supported with Limitations
- **TIFF images** - binary preserved for round-trip; not supported by browser `<img>` in all browsers
- **Embedded fonts** - binary preserved for round-trip; uses system font fallback for rendering

### Data Preservation (no visual rendering)

- **Animations** (`p:timing`) - preserved in round-trip export; static rendering only
- **Transitions** (`p:transition`) - preserved in round-trip export; static rendering only
- **Hidden slides** - detected via `isSlideHidden()` API; `show="0"` preserved in round-trip export

### Out of Scope

- **Macros / VBA** - not supported for security reasons

## SVG Output Format

The generated SVG embeds `data-ooxml-*` attributes that preserve all OOXML metadata for round-trip conversion. See [`docs/svg-specification.md`](docs/svg-specification.md) for the complete attribute reference.

## Architecture

```
[Browser / Node.js 22+]
  PptxRenderer (TypeScript)
    ├── ZIP extraction (DecompressionStream)
    ├── ZIP building (CompressionStream + CRC-32)
    └── FFI ─── WebAssembly GC (MoonBit)
                  ├── XML parser
                  ├── OOXML parser (types, theme, text, shapes, charts)
                  ├── SVG renderer (shapes, text, fill, geometry, charts)
                  ├── SVG parser (data-ooxml-* → SlideData)
                  └── OOXML serializer (SlideData → XML)
```

## Development

### Prerequisites

- [MoonBit toolchain](https://moonbitlang.com/download/)
- Node.js 22+

### Build

```bash
npm run build          # Wasm + TypeScript + copy wasm to dist/
```

### Test

```bash
npm test               # All tests (MoonBit unit + Node.js integration)
npm run test:moon      # MoonBit unit tests only
npm run test:node      # Node.js integration tests only
```

### Browser Test

```bash
python3 -m http.server 8765 --directory .
# Open http://localhost:8765/web/index.html
```

## Release

Pushing a version tag runs GitHub Actions, which stages the release on npm via [trusted publishing](https://docs.npmjs.com/trusted-publishers/) (OIDC, no npm token):

```bash
# Update version in package.json, then:
git tag v0.1.0
git push origin v0.1.0
```

The trusted publisher is stage-only, so the workflow runs `npm stage publish` and nothing goes public until a maintainer approves it with 2FA — on npmjs.com (package → **Staged Packages** → Approve) or with `npm stage approve <stage-id>`. See [staged publishing](https://docs.npmjs.com/staged-publishing/).

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make changes following the existing code style
4. Add MoonBit unit tests in `src/*/..._test.mbt` and/or integration tests in `test_fixtures/`
5. Run `npm run build && npm test` to verify
6. Submit a pull request

## License

[MIT](LICENSE)
