import { test } from 'node:test';
import {
  assert, hasTag,
  loadFeatures, openFeatures, pptxExists, resetAssertions, finishAssertions,
} from './_helpers.mjs';

test("regressions (slides 96-108 and patched-fixture cases)", async () => {
  resetAssertions();
  if (!pptxExists('test_features.pptx')) {
    console.log('  SKIPPED: test_features.pptx not found');
    return;
  }
  const { textFiles } = await loadFeatures();

  {
    console.log('\n── test_features.pptx — Slide 96: regressions ──');
    const slide96 = textFiles.get('ppt/slides/slide96.xml');
    assert('slide96 exists', !!slide96);
    if (!slide96) {
      finishAssertions();
      return;
    }

    // Reference rect: must carry <p:style>/<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>
    // so the renderer's font_ref_color fallback gives white text.
    assert('slide96 has <p:style> on the reference rect', hasTag(slide96, 'p:style'));
    assert('slide96 has <a:fontRef> inside <p:style>', hasTag(slide96, 'a:fontRef'));
    assert(
      'slide96 fontRef targets lt1 (white text)',
      slide96.includes('<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>'),
    );
    assert(
      'slide96 reference run has no explicit color',
      slide96.includes('<a:r><a:t>Reference rect (prstGeom)</a:t></a:r>'),
    );

    // Empty custGeom (#39): present in the OOXML, with a path that has no commands.
    assert('slide96 has EmptyCustGeom shape', slide96.includes('EmptyCustGeom'));
    assert('slide96 EmptyCustGeom has solidFill 00B4D8', slide96.includes('00B4D8'));
    assert(
      'slide96 EmptyCustGeom path has no moveTo / lnTo / cubicBezTo',
      slide96.includes('<a:pathLst><a:path w="508000" h="508000"/></a:pathLst>'),
    );

    // Valid custGeom: control case — confirms the fix doesn't break normal
    // custGeom rendering.
    assert('slide96 has ValidCustGeom shape', slide96.includes('ValidCustGeom'));
    assert('slide96 ValidCustGeom has fill 06A77D', slide96.includes('06A77D'));
    assert('slide96 ValidCustGeom has a:moveTo', hasTag(slide96, 'a:moveTo'));
    assert('slide96 ValidCustGeom has a:lnTo', hasTag(slide96, 'a:lnTo'));
  }

  {
    console.log('\n── test_features.pptx — Slide 97: header/footer fields ──');
    const slide97 = textFiles.get('ppt/slides/slide97.xml');
    assert('slide97 exists', !!slide97);
    if (slide97) {
      // Date + slide-number fields and footer placeholder must be preserved in
      // OOXML (round-trip); the renderer fills the actual values at render time.
      assert('slide97 has date field', slide97.includes('type="datetime1"'));
      assert('slide97 has slide-number field', slide97.includes('type="slidenum"'));
      assert('slide97 has dt placeholder', slide97.includes('type="dt"'));
      assert('slide97 has ftr placeholder', slide97.includes('type="ftr"'));
      assert('slide97 has sldNum placeholder', slide97.includes('type="sldNum"'));
      assert('slide97 footer text preserved', slide97.includes('moon-pptx footer'));
    }
  }

  {
    console.log('\n── test_features.pptx — Slide 98: text decoration fidelity ──');
    const slide98 = textFiles.get('ppt/slides/slide98.xml');
    assert('slide98 exists', !!slide98);
    if (slide98) {
      assert('slide98 has u="dbl"', slide98.includes('u="dbl"'));
      assert('slide98 has u="wavy"', slide98.includes('u="wavy"'));
      assert('slide98 has u="dotted"', slide98.includes('u="dotted"'));
      assert('slide98 has underline color a:uFill', slide98.includes('<a:uFill>'));
      assert('slide98 has dblStrike', slide98.includes('strike="dblStrike"'));
    }
  }

  {
    console.log('\n── test_features.pptx — Slide 99: flipH/flipV mirroring ──');
    const slide99 = textFiles.get('ppt/slides/slide99.xml');
    assert('slide99 exists', !!slide99);
    if (slide99) {
      // OOXML round-trip: the flip attributes survive in the slide XML.
      assert('slide99 has flipH', slide99.includes('flipH="1"'));
      assert('slide99 has flipV', slide99.includes('flipV="1"'));
    }
    // Rendering: the renderer must emit a negative-scale mirror for the flips
    // (the actual issue #55 bug — flips were dropped, only rotate() was kept).
    const r = await openFeatures();
    const svg99 = r.renderSlideSvg(98); // 0-based → slide 99
    assert('slide99 SVG mirrors flipH (scale(-1,1))', svg99.includes('scale(-1,1)'));
    assert('slide99 SVG mirrors flipV (scale(1,-1))', svg99.includes('scale(1,-1)'));
    // Only the geometry is mirrored: PowerPoint keeps text readable, upside down for flipV.
    const texts = svg99.match(/<text [^>]*>/g) || [];
    assert('slide99 flipH leaves the text alone', !texts[0].includes('transform='), texts[0]);
    assert('slide99 flipV turns the text upside down', /transform="rotate\(180\.00,[^"]*\)"/.test(texts[1]), texts[1]);
    assert('slide99 flipH+flipV turns the text upside down', /transform="rotate\(180\.00,[^"]*\)"/.test(texts[2]), texts[2]);
  }

  {
    console.log('\n── test_features.pptx — Slide 100: preset geometry (issue #62) ──');
    const r = await openFeatures();
    const svg = r.renderSlideSvg(99);

    // Shape order on the slide: 12 presets, then 4 wedgeRectCallout variants.
    const presets = ['rect', 'donut', 'cloudCallout', 'star12', 'circularArrow',
      'uturnArrow', 'quadArrow', 'lightningBolt', 'sun', 'moon', 'cube',
      'flowChartDocument'];
    const pathOf = (idx) => {
      const start = svg.indexOf(`data-ooxml-shape-idx="${idx}"`);
      const end = svg.indexOf(`data-ooxml-shape-idx="${idx + 1}"`);
      const seg = svg.slice(start, end < 0 ? undefined : end);
      const m = seg.match(/<path d="([^"]+)"/);
      return start < 0 || !m ? '' : m[1];
    };
    // Parse M/L/A/C/Q/Z into commands with absolute end points.
    const parse = (d) => {
      const cmds = [];
      const re = /([MLACQZ])([^MLACQZ]*)/g;
      let m;
      while ((m = re.exec(d))) {
        const n = m[2].trim().split(/[\s,]+/).filter(Boolean).map(Number);
        cmds.push({ c: m[1], x: n[n.length - 2], y: n[n.length - 1] });
      }
      return cmds;
    };

    presets.forEach((prst, idx) => {
      if (prst === 'rect') return; // control shape: rendered as <rect>, not <path>
      const d = pathOf(idx);
      assert(`slide100 ${prst} renders a path`, d.length > 0);
      // An SVG arc whose end point equals its start point draws nothing
      // (the donut / cloudCallout blank-shape bug).
      let cx = 0, cy = 0, sx = 0, sy = 0, degenerate = 0;
      for (const k of parse(d)) {
        if (k.c === 'Z') { cx = sx; cy = sy; continue; }
        if (k.c === 'A' && Math.abs(k.x - cx) < 0.05 && Math.abs(k.y - cy) < 0.05) degenerate++;
        if (k.c === 'M') { sx = k.x; sy = k.y; }
        cx = k.x; cy = k.y;
      }
      assert(`slide100 ${prst} has no zero-length arcs`, degenerate === 0, `${degenerate} found`);
    });

    // star12: 24 vertices (M + 23 L).
    const star = parse(pathOf(3));
    assert('slide100 star12 has 24 vertices',
      star.filter((k) => k.c === 'M' || k.c === 'L').length === 24);

    // moon: every point stays inside its box, which starts at M r b.
    const moon = parse(pathOf(9));
    const [mr, mb] = [moon[0].x, moon[0].y];
    assert('slide100 moon stays within its box',
      moon.every((k) => k.c === 'Z' || (k.x <= mr + 0.5 && k.y <= mb + 0.5)));

    // wedgeRectCallout: vertex 0 = (l,t), vertex 8 = (r,b); the tip is the one
    // vertex outside the box and must sit on the edge nearest to it.
    const tipSlot = { W_below: 10, W_above: 2, W_left: 14, W_right: 6 };
    Object.entries(tipSlot).forEach(([name, slot], i) => {
      const v = parse(pathOf(presets.length + i)).filter((k) => k.c !== 'Z');
      if (v.length !== 16) {
        assert(`slide100 ${name} has 16 vertices`, false, `got ${v.length}`);
        return;
      }
      const [l, t, rr, b] = [v[0].x, v[0].y, v[8].x, v[8].y];
      const outside = v.findIndex((p) => p.x < l - 0.5 || p.x > rr + 0.5 || p.y < t - 0.5 || p.y > b + 0.5);
      assert(`slide100 ${name} tail leaves the matching edge`, outside === slot, `tip at vertex ${outside}`);
    });
  }

  {
    console.log('\n── test_features.pptx — Slide 101: generated preset geometry ──');
    const r = await openFeatures();
    const svg = r.renderSlideSvg(100);
    const shapeSvg = (idx) => {
      const start = svg.indexOf(`data-ooxml-shape-idx="${idx}"`);
      const end = svg.indexOf(`data-ooxml-shape-idx="${idx + 1}"`);
      return start < 0 ? '' : svg.slice(start, end < 0 ? undefined : end);
    };
    const presets = ['arc', 'cube', 'chartPlus', 'bentConnector3', 'actionButtonHome', 'star7'];
    presets.forEach((prst, idx) => {
      const s = shapeSvg(idx);
      // An unknown preset falls back to <rect>; every generated one is a <path>.
      assert(`slide101 ${prst} renders as a path, not the rect fallback`,
        s.includes('<path d=') && !s.includes('<rect'));
    });
    assert('slide101 arc strokes only the arc (a fill="none" path)', shapeSvg(0).includes('fill="none" stroke="rgb('));
    assert('slide101 arc wedge is filled without stroke', /fill="rgb\([^"]+\)" stroke="none"/.test(shapeSvg(0)));
    assert('slide101 cube faces are shaded', shapeSvg(1).includes('fill-opacity="0.'));
    const plus = shapeSvg(2);
    assert('slide101 chartPlus lines are drawn after the box',
      plus.lastIndexOf('fill="none"') > plus.indexOf('stroke="none"'));
    assert('slide101 bentConnector3 is stroke-only', shapeSvg(3).includes('fill="none" stroke="rgb('));
    assert('slide101 actionButtonHome icon is shaded', shapeSvg(4).includes('fill-opacity="0.'));
  }

  {
    console.log('\n── test_features.pptx — Slide 102: custGeom per-path styles ──');
    const r = await openFeatures();
    const svg = r.renderSlideSvg(101);
    const paths = [...svg.matchAll(/<path d="([^"]+)"([^>]*)\/>/g)].map((m) => ({ d: m[1], attrs: m[2] }));
    const fillOnly = paths.filter((p) => /fill="rgb\(91,155,213\)" stroke="none"/.test(p.attrs));
    const strokeOnly = paths.filter((p) => /fill="none" stroke="rgb\(255,192,0\)"/.test(p.attrs));
    const shade = paths.filter((p) => p.attrs.includes('fill-opacity="0.4"'));
    // The square, and the darken path's base fill (its overlay is separate).
    assert('slide102 fill-only paths are drawn without stroke', fillOnly.length === 2, `got ${fillOnly.length}`);
    assert('slide102 diagonal is stroke-only', strokeOnly.length === 1);
    assert('slide102 darken path gets a shade overlay', shade.length === 1);
    // The diagonal lives in a 50×50 space: it must span the whole shape (as wide
    // as the 100×100 square), not half of it as the first path's space would give.
    if (strokeOnly.length === 1 && fillOnly.length > 0) {
      const nums = (d) => d.match(/-?[\d.]+/g).map(Number);
      const sq = nums(fillOnly[0].d); // M x0 y0 L x1 y0 ...
      const dg = nums(strokeOnly[0].d);
      assert('slide102 diagonal uses its own coordinate space',
        Math.abs((dg[2] - dg[0]) - (sq[2] - sq[0])) < 1, `${strokeOnly[0].d} vs ${fillOnly[0].d}`);
    }
    // Round-trip SVG → SlideData → OOXML keeps the per-path attributes. (An
    // untouched slide exports its original XML, so go through the SVG.)
    r.updateSlideFromSvg(101, svg);
    const xml = r.getSlideOoxml(101);
    assert('slide102 export keeps fill="none"', xml.includes('<a:path w="50" h="50" fill="none">'));
    assert('slide102 export keeps fill="darken" + stroke', xml.includes('fill="darken" stroke="0"'));
    assert('slide102 export keeps stroke="0"', xml.includes('<a:path w="100" h="100" stroke="0">'));
  }

  {
    console.log('\n── test_features.pptx — layout blipFill background inheritance ──');
    // Slide 1 has no <p:bg> and uses slideLayout7; give that layout an image
    // background whose rId exists only in the layout's .rels.
    const layoutPath = 'ppt/slideLayouts/slideLayout7.xml';
    const layoutRelsPath = 'ppt/slideLayouts/_rels/slideLayout7.xml.rels';
    const layoutXml = textFiles.get(layoutPath).replace(/<p:cSld([^>]*)>/,
      '<p:cSld$1><p:bg><p:bgPr><a:blipFill><a:blip r:embed="rIdLayoutBg"/>' +
      '<a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>');
    const layoutRels = textFiles.get(layoutRelsPath).replace('</Relationships>',
      '<Relationship Id="rIdLayoutBg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" ' +
      'Target="../media/image1.png"/></Relationships>');
    assert('slide1 has no own background', !textFiles.get('ppt/slides/slide1.xml').includes('<p:bg>'));
    const r = await openFeatures(new Map([[layoutPath, layoutXml], [layoutRelsPath, layoutRels]]));
    const hasBgImage = (svg) => /<image x="0" y="0"[^>]*href="data:image\/png;base64,/.test(svg);
    assert('inherited layout image background is rendered', hasBgImage(r.renderSlideSvg(0)));
    // An edited slide renders from the SlideData cache; the background rels must survive.
    r.updateShapeFill(0, 0, 255, 0, 0);
    assert('inherited layout image background survives an edit', hasBgImage(r.renderSlideSvg(0)));
    // Export must not bake the inherited background (and the layout's rId) into the slide.
    assert('edited slide export has no <p:bg>', !r.getSlideOoxml(0).includes('<p:bg>'));
    // Undo/Redo re-parses the serialized slide XML, which re-inherits the background.
    r.undo();
    r.redo();
    assert('inherited layout image background survives undo/redo', hasBgImage(r.renderSlideSvg(0)));
    // SVG round-trip carries the inherited flag (data-ooxml-bg-inherited).
    const svg = r.renderSlideSvg(0);
    assert('SVG marks the background as inherited', svg.includes('data-ooxml-bg-inherited="1"'));
    r.updateSlideFromSvg(0, svg);
    assert('SVG round-trip export has no <p:bg>', !r.getSlideOoxml(0).includes('<p:bg>'));
  }

  {
    console.log('\n── test_features.pptx — Slides 103-105: background SVG round-trip ──');
    const r = await openFeatures();
    const bgOf = (xml) => (xml.match(/<p:bg>.*?<\/p:bg>/s) || [''])[0];
    const cases = [
      { idx: 102, name: 'gradient', attr: 'data-ooxml-bg-grad-stops="0,1F4E79;100000,9DC3E6"',
        svgMark: 'url(#grad-bg-s103)', xml: ['<a:gradFill', '1F4E79', '9DC3E6'] },
      { idx: 103, name: 'pattern', attr: 'data-ooxml-bg-patt-prst="dkDnDiag"',
        svgMark: 'patt-bg-s104', xml: ['<a:pattFill prst="dkDnDiag"', 'C00000', 'FFF2CC'] },
      { idx: 104, name: 'image', attr: 'data-ooxml-bg-blip-rid="rId',
        svgMark: 'href="data:image/png;base64,', xml: ['<a:blipFill', 'r:embed="rId'] },
    ];
    for (const c of cases) {
      const svg = r.renderSlideSvg(c.idx);
      assert(`slide${c.idx + 1} SVG carries the ${c.name} background attrs`, svg.includes(c.attr));
      assert(`slide${c.idx + 1} renders the ${c.name} background`, svg.includes(c.svgMark));
      r.updateSlideFromSvg(c.idx, svg);
      const bg = bgOf(r.getSlideOoxml(c.idx));
      for (const frag of c.xml) {
        assert(`slide${c.idx + 1} round-trip export keeps ${c.name} <p:bg> (${frag})`, bg.includes(frag), bg);
      }
      assert(`slide${c.idx + 1} re-renders the ${c.name} background after round-trip`,
        r.renderSlideSvg(c.idx).includes(c.svgMark));
    }
  }

  {
    console.log('\n── test_features.pptx — chart / OLE graphicFrame survives editing ──');
    const r = await openFeatures();
    const frameOf = (xml) => (xml.match(/<p:graphicFrame>.*?<\/p:graphicFrame>/s) || [''])[0];
    const xfrmOf = (frame) => (frame.match(/<p:xfrm[^>]*>.*?<\/p:xfrm>/s) || [''])[0];
    const chartBars = (svg) => (svg.match(/data-ooxml-shape-type="chart"[\s\S]*?<\/g><\/g>/) || [''])[0]
      .split('<rect').length - 1;

    // Slide 52: a classic chart (shape 0) next to a text box.
    const idx = 51;
    const barsBefore = chartBars(r.renderSlideSvg(idx));
    assert('slide52 chart renders bars', barsBefore > 2, `${barsBefore}`);
    // Editing only the other shape must not drop the chart.
    r.updateShapeTransform(idx, 1, 914400, 5029200, 3657600, 457200, 0);
    assert('slide52 export keeps the chart after editing another shape',
      frameOf(r.getSlideOoxml(idx)).includes('<c:chart '));
    // Moving the chart itself is written into its p:xfrm.
    r.updateShapeTransform(idx, 0, 457200, 228600, 4572000, 2743200, 0);
    const moved = xfrmOf(frameOf(r.getSlideOoxml(idx)));
    assert('slide52 moved chart exports its new offset', moved.includes('<a:off x="457200" y="228600"/>'), moved);
    assert('slide52 moved chart exports its new size', moved.includes('<a:ext cx="4572000" cy="2743200"/>'), moved);
    // Undo/Redo re-parses the serialized slide: the chart must come back with its data.
    r.undo();
    r.redo();
    assert('slide52 chart renders after undo/redo', chartBars(r.renderSlideSvg(idx)) === barsBefore);
    // SVG round-trip: the frame travels as data-ooxml-ole and the chart is re-resolved.
    r.updateSlideFromSvg(idx, r.renderSlideSvg(idx));
    assert('slide52 SVG round-trip export keeps the chart', frameOf(r.getSlideOoxml(idx)).includes('<c:chart '));
    assert('slide52 chart renders after SVG round-trip', chartBars(r.renderSlideSvg(idx)) === barsBefore);
    // Charts stay non-copyable: their chart part cannot be carried by a paste.
    assert('chart copy is refused', r.getShapeSpec(idx, 0).startsWith('ERROR'));

    // Slide 90: an Office 2016+ chart (cx:chart).
    r.renderSlideSvg(89);
    r.updateShapeTransform(89, 0, 914400, 914400, 4572000, 2743200, 0);
    assert('slide90 export keeps the ChartEx frame', r.getSlideOoxml(89).includes('<cx:chart '));

    // Slide 77: an OLE object — its move is exported too (the frame used to be written verbatim).
    r.renderSlideSvg(76);
    r.updateShapeTransform(76, 0, 1828800, 914400, 2743200, 1828800, 0);
    const ole = frameOf(r.getSlideOoxml(76));
    assert('slide77 export keeps the OLE object', ole.includes('<p:oleObj'));
    assert('slide77 moved OLE exports its new offset', xfrmOf(ole).includes('<a:off x="1828800" y="914400"/>'), xfrmOf(ole));
  }

  // ── Slide 106: shape ids, names and alt text survive editing ─────────────
  {
    console.log('\n── test_features.pptx — Slide 106: shape ids / names / alt text ──');
    const r = await openFeatures();
    const idx = 105;
    const cnvPrs = (xml) => [...xml.matchAll(/<p:cNvPr ([^>]*?)\/?>/g)].map((m) => m[1]);
    const ids = (xml) => cnvPrs(xml).map((a) => a.match(/id="(\d+)"/)[1]);
    const spid = r.getSlideOoxml(idx).match(/spid="(\d+)"/)[1];

    const svg = r.renderSlideSvg(idx);
    assert('slide106 SVG carries the alt text as <title>',
      svg.includes('<title>Quarterly revenue, up 12% &amp; rising</title>') && svg.includes('<title>Company logo</title>'));
    assert('slide106 SVG carries the shape name', svg.includes('data-ooxml-nv-name="Revenue Box"'));

    r.updateShapeFill(idx, 0, 255, 0, 0);
    const edited = r.getSlideOoxml(idx);
    const attrs = cnvPrs(edited).join(' | ');
    assert('slide106 export keeps the animation', edited.includes(`spid="${spid}"`));
    assert('slide106 export keeps the animated shape\'s id', ids(edited).includes(spid), attrs);
    assert('slide106 export keeps names and alt text',
      attrs.includes('name="Revenue Box" descr="Quarterly revenue, up 12% &amp; rising" title="Revenue"') &&
      attrs.includes('name="Logo" descr="Company logo"'), attrs);

    // A duplicate gets a fresh id; the original keeps the one the animation targets.
    r.duplicateShape(idx, 0, 91440, 91440);
    const dup = r.getSlideOoxml(idx);
    assert('slide106 ids stay unique after duplicating', new Set(ids(dup)).size === ids(dup).length, ids(dup).join(','));
    assert('slide106 original keeps its id after duplicating', cnvPrs(dup)[1].includes(`id="${spid}"`), cnvPrs(dup)[1]);

    // SVG round-trip keeps them too.
    r.updateSlideFromSvg(idx, r.renderSlideSvg(idx));
    assert('slide106 SVG round-trip keeps ids, names and alt text',
      cnvPrs(r.getSlideOoxml(idx)).join(' | ').includes(`id="${spid}" name="Revenue Box" descr=`));
  }

  // ── Slide 107: a hidden shape is kept but not drawn ──────────────────────
  {
    console.log('\n── test_features.pptx — Slide 107: hidden shape ──');
    const r = await openFeatures();
    const idx = 106;
    const gOf = (svg, name) => (svg.match(new RegExp(`<g [^>]*data-ooxml-nv-name="${name}"[^>]*>`)) || [''])[0];
    const svg = r.renderSlideSvg(idx);
    assert('slide107 hidden shape is not drawn', gOf(svg, 'Hidden').includes('display="none"'), gOf(svg, 'Hidden'));
    assert('slide107 visible shape is drawn', gOf(svg, 'Shown') !== '' && !gOf(svg, 'Shown').includes('display='));
    r.updateShapeFill(idx, 0, 255, 0, 0);
    assert('slide107 export keeps hidden="1"', /<p:cNvPr id="\d+" name="Hidden" hidden="1"\/>/.test(r.getSlideOoxml(idx)));
    r.updateSlideFromSvg(idx, r.renderSlideSvg(idx));
    assert('slide107 SVG round-trip keeps hidden="1"', /name="Hidden" hidden="1"/.test(r.getSlideOoxml(idx)));
  }

  // ── Issue #88: an astral character in presentation.xml ───────────────────
  {
    console.log('\n── test_features.pptx — astral characters in presentation.xml (issue #88) ──');
    const prs = textFiles.get('ppt/presentation.xml');
    const slideCount = (prs.match(/<p:sldId /g) || []).length;
    // Slide counting stepped one UTF-16 unit at a time and panicked on the low surrogate.
    const sections = '<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">' +
      '<p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">' +
      '<p14:section name="TypeScript 💙 ESLint" id="{6F0F2A43-6C47-4C1A-9E0C-1A2B3C4D5E6F}"><p14:sldIdLst/></p14:section>' +
      '</p14:sectionLst></p:ext></p:extLst>';
    const patched = prs.replace('</p:presentation>', `<!-- 😀 -->${sections}</p:presentation>`);
    assert('issue88 fixture patch applied', patched !== prs);
    let count = -1, error = '';
    try {
      const r = await openFeatures(new Map([['ppt/presentation.xml', patched]]));
      count = r.getSlideCount();
      r.renderSlideSvg(0);
    } catch (e) {
      error = String(e);
    }
    assert('issue88 deck with an emoji section name loads', error === '', error);
    assert('issue88 slide count is unchanged', count === slideCount, `${count} vs ${slideCount}`);
  }

  {
    console.log('\n── test_features.pptx — package-absolute image targets (issue #93) ──');
    const relsPath = 'ppt/slides/_rels/slide21.xml.rels';
    const rels = textFiles.get(relsPath);
    const patched = rels.replace(/Target="\.\.\/media\//g, 'Target="/ppt/media/');
    assert('issue93 fixture patch applied', patched !== rels);
    const relative = (await openFeatures()).renderSlideSvg(20);
    const absolute = (await openFeatures(new Map([[relsPath, patched]]))).renderSlideSvg(20);
    assert('issue93 slide21 draws its pictures', relative.includes('<image '));
    assert('issue93 absolute targets render like relative ones', absolute === relative,
      `${(absolute.match(/<image /g) || []).length} <image> elements`);
  }

  {
    console.log('\n── test_features.pptx — Slide 108: flipped text, empty autofit, fonts ──');
    const r = await openFeatures();
    const svg = r.renderSlideSvg(107);
    const shape = (name) => {
      const start = svg.indexOf(`data-ooxml-nv-name="${name}"`);
      const next = svg.indexOf('data-ooxml-nv-name="', start + 1);
      return svg.slice(start, next < 0 ? undefined : next);
    };
    const textTag = (name) => (shape(name).match(/<text [^>]*>/) || [''])[0];

    // The group mirrors its content, so the text carries a second mirror that undoes it.
    assert('slide108 text in a flipped group is mirrored back',
      /transform="translate\([^)]*\) scale\(-1,1\) translate\([^)]*\)"/.test(textTag('InGroup')), textTag('InGroup'));
    assert('slide108 rotated text in a flipped group keeps its rotation',
      /transform="rotate\(30\.00,[^)]*\) translate\([^)]*\) scale\(-1,1\)/.test(textTag('InGroupRotated')), textTag('InGroupRotated'));

    // homePlate's text rectangle stops short of the point, which flipH moves to the left.
    const px = Number((textTag('FlippedPentagon').match(/ x="(\d+)"/) || [])[1]);
    assert('slide108 flipped pentagon text sits away from its point', px > 48 + 10, `x=${px}`);

    const bar = (shape('ThinBar').match(/<rect [^>]*>/) || [''])[0];
    assert('slide108 empty autofit bar keeps its height', bar.includes('height="5"'), bar);

    const families = [...shape('Fonts').matchAll(/<tspan[^>]* font-family="([^"]*)"[^>]*data-ooxml-run-idx="(\d+)"/g)].map(m => m[1]);
    assert('slide108 Latin text uses only the Latin font', families[0] === 'Arial, sans-serif', families[0]);
    assert('slide108 Japanese text leads with the East Asian font', families[1] === 'MS Mincho, Arial, sans-serif', families[1]);
    assert('slide108 mixed text leads with the Latin font', families[2] === 'Arial, MS Mincho, sans-serif', families[2]);
    assert('slide108 a symbol leads with the symbol font', families[3] === 'Wingdings, Arial, sans-serif', families[3]);
  }

  {
    console.log('\n── test_features.pptx — showMasterSp ──');
    const layoutPath = 'ppt/slideLayouts/' + textFiles.get('ppt/slides/_rels/slide1.xml.rels').match(/slideLayout\d+\.xml/)[0];
    const masterPath = 'ppt/slideMasters/slideMaster1.xml';
    const slidePath = 'ppt/slides/slide1.xml';
    const own = (name) => `<p:sp><p:nvSpPr><p:cNvPr id="900" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>` +
      '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr></p:sp></p:spTree>';
    const hide = (xml, root) => xml.replace(`<p:${root} `, `<p:${root} showMasterSp="0" `);
    const deck = (hideLayout, hideSlide) => {
      const layout = textFiles.get(layoutPath).replace('</p:spTree>', own('LayoutBar'));
      const slide = textFiles.get(slidePath);
      return openFeatures(new Map([
        [masterPath, textFiles.get(masterPath).replace('</p:spTree>', own('MasterBar'))],
        [layoutPath, hideLayout ? hide(layout.replace(/ showMasterSp="\d"/, ''), 'sldLayout') : layout],
        [slidePath, hideSlide ? hide(slide, 'sld') : slide],
      ]));
    };
    const drawn = (r) => ['MasterBar', 'LayoutBar'].filter(n => r.renderSlideSvg(0).includes(`"${n}"`)).join();
    assert('showMasterSp default draws master and layout shapes', drawn(await deck(false, false)) === 'MasterBar,LayoutBar');
    assert('showMasterSp="0" on the layout hides the master shapes', drawn(await deck(true, false)) === 'LayoutBar');
    const r = await deck(false, true);
    assert('showMasterSp="0" on the slide hides both', drawn(r) === '');
    r.updateSlideFromSvg(0, r.renderSlideSvg(0));
    assert('showMasterSp="0" survives the SVG round-trip', /<p:sld [^>]*showMasterSp="0"/.test(r.getSlideOoxml(0)));
    assert('showMasterSp still hides both after an edit', drawn(r) === '');
  }

  {
    console.log('\n── test_features.pptx — definitions the SVG refers to (#98) ──');
    const dangling = (svg) => [...new Set([...svg.matchAll(/url\(#([^)]+)\)/g)].map(m => m[1]))]
      .filter(id => !svg.includes(` id="${id}"`));
    const r = await openFeatures();
    const missing = Array.from({ length: r.getSlideCount() }, (_, i) => dangling(r.renderSlideSvg(i))).flat();
    assert('every url(#id) of every slide is defined', missing.length === 0, missing.join());

    // One shape with every kind of definition, on the master and in a group on the slide.
    const patt = (color) => `<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="${color}"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>`;
    const effects = '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>';
    const decorated = (id) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Decorated"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>` +
      '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      `${patt('FF0000')}<a:ln w="38100">${patt('00FF00')}<a:headEnd type="oval"/><a:tailEnd type="triangle"/></a:ln>${effects}</p:spPr></p:sp>`;
    const masterPath = 'ppt/slideMasters/slideMaster1.xml';
    const slidePath = 'ppt/slides/slide108.xml';
    const patched = await openFeatures(new Map([
      [masterPath, textFiles.get(masterPath).replace('</p:spTree>', `${decorated(970)}</p:spTree>`)],
      [slidePath, textFiles.get(slidePath).replace('</p:grpSp>', `${decorated(971)}</p:grpSp>`)],
    ]));
    const svg = patched.renderSlideSvg(107);
    assert('master and group shapes are both drawn', (svg.match(/data-ooxml-nv-name="Decorated"/g) || []).length === 2);
    assert('fills, strokes, arrows and effects of master and group shapes are defined', dangling(svg).length === 0, dangling(svg).join());
    assert('both have a pattern fill, a pattern stroke and a shadow',
      (svg.match(/<pattern /g) || []).length === 4 && (svg.match(/<filter /g) || []).length === 2);
  }

  finishAssertions();
});
