///|
using @test {assert_eq}

///|
fn make_empty_slide() -> @ooxml.SlideData {
  {
    slide_size: { cx: 9144000, cy: 6858000, },
    background: @ooxml.Color::white(),
    bg_grad: @ooxml.GradientFill::none(),
    bg_blip_fill: @ooxml.BlipFill::none(),
    bg_patt_fill: @ooxml.PatternFill::none(),
    shapes: [],
    transition_xml: "",
    timing_xml: "",
    hidden: false,
    show_master_sp: true,
    bg_inherited: false,
  }
}

///|
test "render_slide_svg empty slide" {
  let slide = make_empty_slide()
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(@xml.str_starts_with(svg, "<svg"))
  assert_true(@xml.str_ends_with(svg, "</svg>"))
  let nodes = @xml.parse_xml(svg)
  assert_eq(nodes.length(), 1)
  assert_eq(@xml.get_tag(nodes[0]), "svg")
  assert_eq(@xml.get_attr(nodes[0], "data-ooxml-slide-cx"), Some("9144000"))
  assert_eq(@xml.get_attr(nodes[0], "data-ooxml-slide-cy"), Some("6858000"))
}

///|
test "render_slide_svg inherited background round-trips" {
  let slide : @ooxml.SlideData = { ..make_empty_slide(), bg_inherited: true, }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let nodes = @xml.parse_xml(svg)
  assert_eq(@xml.get_attr(nodes[0], "data-ooxml-bg-inherited"), Some("1"))
  assert_true(@svg_parser.parse_svg_to_slide(svg).bg_inherited)
  let own = @renderer.render_slide_svg(
    make_empty_slide(),
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_false(@svg_parser.parse_svg_to_slide(own).bg_inherited)
}

///|
test "render_slide_svg hidden slide" {
  let slide : @ooxml.SlideData = { ..make_empty_slide(), hidden: true, }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let nodes = @xml.parse_xml(svg)
  assert_eq(@xml.get_attr(nodes[0], "data-ooxml-hidden"), Some("1"))
}

///|
test "render_slide_svg with rect shape" {
  let shape = @ooxml.Shape::default_with(AutoShape(Rect), {
    x: 914400,
    y: 914400,
    cx: 2743200,
    cy: 1828800,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let nodes = @xml.parse_xml(svg)
  let svg_children = @xml.get_children(nodes[0])
  let mut found_shape = false
  for i in 0..<svg_children.length() {
    if @xml.get_tag(svg_children[i]) == "g" {
      let st = @xml.get_attr(svg_children[i], "data-ooxml-shape-type")
      if !(st is None) {
        found_shape = true
      }
    }
  }
  assert_true(found_shape)
}

///|
test "render_slide_svg with ellipse" {
  let shape = @ooxml.Shape::default_with(AutoShape(Ellipse), {
    x: 0,
    y: 0,
    cx: 1000000,
    cy: 1000000,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let nodes = @xml.parse_xml(svg)
  let svg_children = @xml.get_children(nodes[0])
  let mut found_ellipse = false
  for i in 0..<svg_children.length() {
    if @xml.get_tag(svg_children[i]) == "g" {
      let children = @xml.get_children(svg_children[i])
      for j in 0..<children.length() {
        if @xml.get_tag(children[j]) == "ellipse" {
          found_ellipse = true
        }
      }
    }
  }
  assert_true(found_ellipse)
}

///|
test "render_slide_svg colored background" {
  let slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    background: @ooxml.parse_hex_color("FF0000"),
  }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_eq(
    @xml.get_attr(@xml.parse_xml(svg)[0], "data-ooxml-bg"),
    Some("FF0000"),
  )
}

///|
/// A chExt far smaller than ext must not truncate children to 0 px (empty `<g>`).
test "render_group with small chExt renders children" {
  // Child in chExt-space units (4000 wide, 10000 tall)
  let child = @ooxml.Shape::default_with(AutoShape(Rect), {
    x: 0,
    y: 0,
    cx: 4000,
    cy: 10000,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
  let grp_data : @ooxml.GroupShapeData = {
    ch_off_x: 0,
    ch_off_y: 0,
    ch_ext_cx: 10000,
    ch_ext_cy: 10000,
    children: [child],
  }
  let grp = @ooxml.Shape::default_with(GroupShape(grp_data), {
    x: 3657600,
    y: 3771900,
    cx: 4876800,
    cy: 2057400,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [grp], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  // The child rect must be there, with a non-zero size.
  assert_true(svg.contains("<rect"))
  assert_true(!svg.contains("width=\"0\""))
  assert_true(!svg.contains("height=\"0\""))
}

///|
test "roundtrip empty slide" {
  let slide = make_empty_slide()
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.slide_size.cx, slide.slide_size.cx)
  assert_eq(parsed.slide_size.cy, slide.slide_size.cy)
  assert_eq(parsed.background.r, slide.background.r)
  assert_eq(parsed.background.g, slide.background.g)
  assert_eq(parsed.background.b, slide.background.b)
  assert_eq(parsed.hidden, false)
}

///|
test "roundtrip hidden slide" {
  let slide : @ooxml.SlideData = { ..make_empty_slide(), hidden: true, }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_true(parsed.hidden)
}

///|
test "roundtrip colored background" {
  let slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    background: @ooxml.parse_hex_color("3366CC"),
  }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.background.r, 0x33)
  assert_eq(parsed.background.g, 0x66)
  assert_eq(parsed.background.b, 0xCC)
}

///|
test "roundtrip shape transform" {
  let shape = @ooxml.Shape::default_with(AutoShape(Rect), {
    x: 914400,
    y: 457200,
    cx: 2743200,
    cy: 1828800,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes.length(), 1)
  assert_eq(parsed.shapes[0].transform.x, 914400)
  assert_eq(parsed.shapes[0].transform.y, 457200)
  assert_eq(parsed.shapes[0].transform.cx, 2743200)
  assert_eq(parsed.shapes[0].transform.cy, 1828800)
}

///|
test "roundtrip shape with blur effect" {
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 100000,
      y: 200000,
      cx: 500000,
      cy: 300000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    effects: { ..@ooxml.EffectList::none(), blur: { rad: 76200, }, },
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes.length(), 1)
  assert_eq(parsed.shapes[0].effects.blur.rad, 76200)
  assert_true(!parsed.shapes[0].effects.blur.is_none())
}

///|
test "roundtrip shape with outer shadow" {
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 500000,
      cy: 300000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    effects: {
      ..@ooxml.EffectList::none(),
      outer_shadow: {
        blur_rad: 152400,
        dist: 114300,
        dir: 5400000,
        color: @ooxml.parse_hex_color("000000"),
        sx: 0,
        sy: 0,
        algn: "ctr",
        rot_with_shape: false,
      },
    },
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes[0].effects.outer_shadow.blur_rad, 152400)
  assert_eq(parsed.shapes[0].effects.outer_shadow.dist, 114300)
  assert_eq(parsed.shapes[0].effects.outer_shadow.dir, 5400000)
  assert_eq(parsed.shapes[0].effects.outer_shadow.algn, "ctr")
}

///|
test "roundtrip shape with glow" {
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Ellipse), {
      x: 0,
      y: 0,
      cx: 500000,
      cy: 300000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    effects: {
      ..@ooxml.EffectList::none(),
      glow: { rad: 228600, color: @ooxml.parse_hex_color("FFC000"), },
    },
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes[0].effects.glow.rad, 228600)
  assert_eq(parsed.shapes[0].effects.glow.color.r, 0xFF)
  assert_eq(parsed.shapes[0].effects.glow.color.g, 0xC0)
}

///|
test "roundtrip shape with soft edge" {
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 500000,
      cy: 300000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    effects: { ..@ooxml.EffectList::none(), soft_edge: { rad: 63500, }, },
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes[0].effects.soft_edge.rad, 63500)
}

///|
test "roundtrip shape with solid fill" {
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 500000,
      cy: 300000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    fill: @ooxml.parse_hex_color("FF6633"),
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes[0].fill.r, 0xFF)
  assert_eq(parsed.shapes[0].fill.g, 0x66)
  assert_eq(parsed.shapes[0].fill.b, 0x33)
}

///|
test "roundtrip shape with stroke" {
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 500000,
      cy: 300000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    stroke: @ooxml.parse_hex_color("0000FF"),
    stroke_w: 25400,
    stroke_dash: "dash",
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes[0].stroke.r, 0)
  assert_eq(parsed.shapes[0].stroke.g, 0)
  assert_eq(parsed.shapes[0].stroke.b, 0xFF)
  assert_eq(parsed.shapes[0].stroke_w, 25400)
  assert_eq(parsed.shapes[0].stroke_dash, "dash")
}

///|
test "roundtrip ellipse geometry" {
  let shape = @ooxml.Shape::default_with(AutoShape(Ellipse), {
    x: 100000,
    y: 100000,
    cx: 400000,
    cy: 400000,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes.length(), 1)
  match parsed.shapes[0].kind {
    AutoShape(Ellipse) => ()
    _ => assert_true(false)
  }
}

///|
test "roundtrip shape with preset shadow" {
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 500000,
      cy: 300000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    effects: {
      ..@ooxml.EffectList::none(),
      prst_shadow: {
        prst: "shdw1",
        dist: 38100,
        dir: 2700000,
        color: @ooxml.parse_hex_color("000000"),
      },
    },
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes[0].effects.prst_shadow.prst, "shdw1")
  assert_eq(parsed.shapes[0].effects.prst_shadow.dist, 38100)
  assert_eq(parsed.shapes[0].effects.prst_shadow.dir, 2700000)
}

///|
test "roundtrip fill overlay effect" {
  let shape = @ooxml.Shape::default_with(AutoShape(Rect), {
    x: 0,
    y: 0,
    cx: 500000,
    cy: 300000,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
  let shape = {
    ..shape,
    fill: @ooxml.parse_hex_color("0000FF"),
    effects: {
      ..@ooxml.EffectList::none(),
      fill_overlay: {
        blend: "mult",
        color: @ooxml.parse_hex_color("80FF0000"),
      },
    },
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes[0].effects.fill_overlay.blend, "mult")
  assert_eq(parsed.shapes[0].effects.fill_overlay.color.r, 255)
  assert_eq(parsed.shapes[0].effects.fill_overlay.color.g, 0)
}

///|
test "roundtrip justify alignment" {
  let run : @ooxml.TextRun = {
    text: "Hello world test",
    bold: false,
    bold_explicit: false,
    italic: false,
    font_size: 1800,
    color: @ooxml.Color::none(),
    font_face: "",
    ea_font: "",
    cs_font: "",
    sym_font: "",
    underline: "",
    underline_color: @ooxml.Color::none(),
    strike: "",
    baseline: 0,
    char_spacing: 0,
    kern: 0,
    cap: "",
    hlink_rid: "",
    hlink_mouse_over_rid: "",
    effects: @ooxml.EffectList::none(),
    outline_color: @ooxml.Color::none(),
    outline_w: 0,
    text_grad_fill: @ooxml.GradientFill::none(),
    text_patt_fill: @ooxml.PatternFill::none(),
    math_xml: "",
  }
  let para : @ooxml.TextParagraph = {
    runs: [run],
    align: "just",
    level: 0,
    spc_before: 0,
    spc_after: 0,
    line_spacing: 0,
    mar_l: -1,
    indent: 0,
    bullet: "",
    bullet_auto: "",
    bullet_none: false,
    bullet_font: "",
    bullet_size: 0,
    bullet_color: @ooxml.Color::none(),
    bullet_img_rid: "",
    tab_stops: [],
    rtl: false,
    epr_font_size: 0,
    epr_color: @ooxml.Color::none(),
    epr_font_face: "",
    epr_ea_font: "",
  }
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 5000000,
      cy: 2000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    paragraphs: [para],
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("para-align=\"just\""))
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes[0].paragraphs[0].align, "just")
}

///|
test "text run gradient and pattern fill render as defs + url refs" {
  let base_run : @ooxml.TextRun = {
    text: "Grad",
    bold: false,
    bold_explicit: false,
    italic: false,
    font_size: 3600,
    color: @ooxml.Color::none(),
    font_face: "",
    ea_font: "",
    cs_font: "",
    sym_font: "",
    underline: "",
    underline_color: @ooxml.Color::none(),
    strike: "",
    baseline: 0,
    char_spacing: 0,
    kern: 0,
    cap: "",
    hlink_rid: "",
    hlink_mouse_over_rid: "",
    effects: @ooxml.EffectList::none(),
    outline_color: @ooxml.Color::none(),
    outline_w: 0,
    text_grad_fill: @ooxml.GradientFill::none(),
    text_patt_fill: @ooxml.PatternFill::none(),
    math_xml: "",
  }
  let grad_run = {
    ..base_run,
    text_grad_fill: {
      ..@ooxml.GradientFill::none(),
      stops: [
        { pos: 0, color: @ooxml.parse_hex_color("1F4E79"), },
        { pos: 100000, color: @ooxml.parse_hex_color("2C9C9C"), },
      ],
      angle: 5400000,
    },
  }
  let patt_run = {
    ..base_run,
    text: "Patt",
    text_patt_fill: {
      prst: "ltDnDiag",
      fg_color: @ooxml.parse_hex_color("1F4E79"),
      bg_color: @ooxml.parse_hex_color("FFFFFF"),
    },
  }
  let base_para : @ooxml.TextParagraph = {
    runs: [grad_run, patt_run],
    align: "",
    level: 0,
    spc_before: 0,
    spc_after: 0,
    line_spacing: 0,
    mar_l: -1,
    indent: 0,
    bullet: "",
    bullet_auto: "",
    bullet_none: false,
    bullet_font: "",
    bullet_size: 0,
    bullet_color: @ooxml.Color::none(),
    bullet_img_rid: "",
    tab_stops: [],
    rtl: false,
    epr_font_size: 0,
    epr_color: @ooxml.Color::none(),
    epr_font_face: "",
    epr_ea_font: "",
  }
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 5000000,
      cy: 2000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    paragraphs: [base_para],
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("<linearGradient id=\"tgrad-s1-0-0-0\""))
  assert_true(svg.contains("fill=\"url(#tgrad-s1-0-0-0)\""))
  assert_true(svg.contains("<pattern id=\"tpatt-s1-0-0-1\""))
  assert_true(svg.contains("fill=\"url(#tpatt-s1-0-0-1)\""))
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  let p_runs = parsed.shapes[0].paragraphs[0].runs
  assert_eq(p_runs[0].text_grad_fill.stops.length(), 2)
  assert_eq(p_runs[0].text_grad_fill.angle, 5400000)
  assert_eq(p_runs[1].text_patt_fill.prst, "ltDnDiag")
  assert_eq(p_runs[1].text_patt_fill.fg_color.to_hex(), "1F4E79")
}

///|
/// Construct a text shape with a single bulleted paragraph for indent tests.
/// marL = 457200 EMU (0.5"), bullet = "•", font_size = 1800 (18pt).
fn make_bulleted_shape(indent : Int32) -> @ooxml.Shape {
  let run : @ooxml.TextRun = {
    text: "Hello",
    bold: false,
    bold_explicit: false,
    italic: false,
    font_size: 1800,
    color: @ooxml.Color::none(),
    font_face: "",
    ea_font: "",
    cs_font: "",
    sym_font: "",
    underline: "",
    underline_color: @ooxml.Color::none(),
    strike: "",
    baseline: 0,
    char_spacing: 0,
    kern: 0,
    cap: "",
    hlink_rid: "",
    hlink_mouse_over_rid: "",
    effects: @ooxml.EffectList::none(),
    outline_color: @ooxml.Color::none(),
    outline_w: 0,
    text_grad_fill: @ooxml.GradientFill::none(),
    text_patt_fill: @ooxml.PatternFill::none(),
    math_xml: "",
  }
  let para : @ooxml.TextParagraph = {
    runs: [run],
    align: "",
    level: 0,
    spc_before: 0,
    spc_after: 0,
    line_spacing: 0,
    mar_l: 457200,
    indent,
    bullet: "•",
    bullet_auto: "",
    bullet_none: false,
    bullet_font: "",
    bullet_size: 0,
    bullet_color: @ooxml.Color::none(),
    bullet_img_rid: "",
    tab_stops: [],
    rtl: false,
    epr_font_size: 0,
    epr_color: @ooxml.Color::none(),
    epr_font_face: "",
    epr_ea_font: "",
  }
  {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 5000000,
      cy: 2000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    paragraphs: [para],
  }
}

///|
test "bullet repositioning only applies to hanging indent" {
  // Hanging indent moves the first line's text to marL; a positive indent flows after the bullet.
  let theme = @ooxml.ThemeData::default()
  let hanging_slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_bulleted_shape(-228600)],
  }
  let positive_slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_bulleted_shape(228600)],
  }
  let hanging_svg = @renderer.render_slide_svg(
    hanging_slide,
    [],
    1,
    theme,
    [],
    [],
    [],
    [],
  )
  let positive_svg = @renderer.render_slide_svg(
    positive_slide,
    [],
    1,
    theme,
    [],
    [],
    [],
    [],
  )
  assert_true(hanging_svg.contains("•"))
  assert_true(hanging_svg.contains("Hello"))
  assert_true(positive_svg.contains("•"))
  assert_true(positive_svg.contains("Hello"))
  // Only the hanging indent emits the reposition tspan, so the two must differ.
  assert_true(hanging_svg != positive_svg)
}

///|
/// A text shape with no fill or stroke, so only the text shows the rotation.
fn make_rotated_text_shape(
  rot : Int32,
  flip_h~ : Bool = false,
  flip_v~ : Bool = false,
) -> @ooxml.Shape {
  let run : @ooxml.TextRun = {
    text: "Tilted",
    bold: false,
    bold_explicit: false,
    italic: false,
    font_size: 2400,
    color: @ooxml.Color::none(),
    font_face: "",
    ea_font: "",
    cs_font: "",
    sym_font: "",
    underline: "",
    underline_color: @ooxml.Color::none(),
    strike: "",
    baseline: 0,
    char_spacing: 0,
    kern: 0,
    cap: "",
    hlink_rid: "",
    hlink_mouse_over_rid: "",
    effects: @ooxml.EffectList::none(),
    outline_color: @ooxml.Color::none(),
    outline_w: 0,
    text_grad_fill: @ooxml.GradientFill::none(),
    text_patt_fill: @ooxml.PatternFill::none(),
    math_xml: "",
  }
  let para : @ooxml.TextParagraph = {
    runs: [run],
    align: "",
    level: 0,
    spc_before: 0,
    spc_after: 0,
    line_spacing: 0,
    mar_l: -1,
    indent: 0,
    bullet: "",
    bullet_auto: "",
    bullet_none: false,
    bullet_font: "",
    bullet_size: 0,
    bullet_color: @ooxml.Color::none(),
    bullet_img_rid: "",
    tab_stops: [],
    rtl: false,
    epr_font_size: 0,
    epr_color: @ooxml.Color::none(),
    epr_font_face: "",
    epr_ea_font: "",
  }
  {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 700000,
      y: 1500000,
      cx: 1284515,
      cy: 445828,
      rot,
      flip_h,
      flip_v,
    }),
    paragraphs: [para],
  }
}

///|
test "shape xfrm rot rotates text, not only the shape rect" {
  // Shape rotation must reach the <text> even when the shape itself draws nothing.
  let theme = @ooxml.ThemeData::default()
  let rotated : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_rotated_text_shape(300000)], // 5°
  }
  let straight : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_rotated_text_shape(0)],
  }
  let rotated_svg = @renderer.render_slide_svg(
    rotated,
    [],
    1,
    theme,
    [],
    [],
    [],
    [],
  )
  let straight_svg = @renderer.render_slide_svg(
    straight,
    [],
    1,
    theme,
    [],
    [],
    [],
    [],
  )
  assert_true(rotated_svg.contains("<text"))
  assert_true(rotated_svg.contains("transform=\"rotate(5.00"))
  assert_false(straight_svg.contains("transform=\"rotate"))
}

///|
test "shape flipH/flipV mirrors shape rect and text (issue #55)" {
  // flipH/flipV mirror both the rect and its text with a negative-scale transform.
  let theme = @ooxml.ThemeData::default()

  let fh : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_rotated_text_shape(0, flip_h=true)],
  }
  let fh_svg = @renderer.render_slide_svg(fh, [], 1, theme, [], [], [], [])
  assert_true(fh_svg.contains("scale(-1,1)"))
  assert_true(fh_svg.contains("<text"))
  assert_true(fh_svg.contains("<rect"))

  let fv : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_rotated_text_shape(0, flip_v=true)],
  }
  let fv_svg = @renderer.render_slide_svg(fv, [], 1, theme, [], [], [], [])
  assert_true(fv_svg.contains("scale(1,-1)"))

  let none : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_rotated_text_shape(0)],
  }
  let none_svg = @renderer.render_slide_svg(none, [], 1, theme, [], [], [], [])
  assert_false(none_svg.contains("scale(-1,1)"))
  assert_false(none_svg.contains("scale(1,-1)"))

  // flipH + rot: both rotate() and scale(-1,1) present, in that order.
  let fhr : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_rotated_text_shape(300000, flip_h=true)],
  }
  let fhr_svg = @renderer.render_slide_svg(fhr, [], 1, theme, [], [], [], [])
  assert_true(fhr_svg.contains("rotate(5.00"))
  assert_true(fhr_svg.contains("scale(-1,1)"))
}

///|
fn make_chart_shape(chart : @ooxml.ChartData) -> @ooxml.Shape {
  @ooxml.Shape::default_with(ChartShape(chart), {
    x: 0,
    y: 0,
    cx: 9144000,
    cy: 6858000,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
}

///|
fn make_cx_chart_xml(
  layout_id : String,
  cats : String,
  vals : String,
  extra~ : String = "",
) -> String {
  let cat_dim = if cats.is_empty() {
    ""
  } else {
    "<cx:strDim type=\"cat\"><cx:lvl>" + cats + "</cx:lvl></cx:strDim>"
  }
  "<?xml version=\"1.0\"?><cx:chartSpace xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\"><cx:chartData><cx:data id=\"0\">" +
  cat_dim +
  "<cx:numDim type=\"val\"><cx:lvl>" +
  vals +
  "</cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId=\"" +
  layout_id +
  "\"><cx:dataId val=\"0\"/>" +
  extra +
  "</cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>"
}

///|
test "render waterfall chart produces rects and connectors" {
  let xml = make_cx_chart_xml(
    "waterfall",
    "<cx:pt idx=\"0\">Q1</cx:pt><cx:pt idx=\"1\">Q2</cx:pt><cx:pt idx=\"2\">Total</cx:pt>",
    "<cx:pt idx=\"0\">100</cx:pt><cx:pt idx=\"1\">-20</cx:pt><cx:pt idx=\"2\">80</cx:pt>",
    extra="<cx:layoutPr><cx:subtotals><cx:idx val=\"2\"/></cx:subtotals></cx:layoutPr>",
  )
  let chart = @ooxml.parse_chartex_xml(xml, @ooxml.ThemeData::default())
  let slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_chart_shape(chart)],
  }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("<rect"))
  assert_true(svg.contains("stroke-dasharray"))
  assert_true(svg.contains("Q1"))
  assert_true(svg.contains("Total"))
}

///|
test "render treemap chart produces labeled rects" {
  let xml = make_cx_chart_xml(
    "treemap", "<cx:pt idx=\"0\">A</cx:pt><cx:pt idx=\"1\">B</cx:pt><cx:pt idx=\"2\">C</cx:pt>",
    "<cx:pt idx=\"0\">50</cx:pt><cx:pt idx=\"1\">30</cx:pt><cx:pt idx=\"2\">20</cx:pt>",
  )
  let chart = @ooxml.parse_chartex_xml(xml, @ooxml.ThemeData::default())
  let slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_chart_shape(chart)],
  }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("<rect"))
  assert_true(svg.contains("stroke=\"white\""))
}

///|
test "render sunburst chart produces arc paths" {
  let xml = make_cx_chart_xml(
    "sunburst", "<cx:pt idx=\"0\">N</cx:pt><cx:pt idx=\"1\">S</cx:pt><cx:pt idx=\"2\">E</cx:pt>",
    "<cx:pt idx=\"0\">40</cx:pt><cx:pt idx=\"1\">30</cx:pt><cx:pt idx=\"2\">20</cx:pt>",
  )
  let chart = @ooxml.parse_chartex_xml(xml, @ooxml.ThemeData::default())
  let slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_chart_shape(chart)],
  }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("<path d=\"M"))
}

///|
/// Radar charts are polar: a closed polygon per series, gridline polygons, vertex labels
/// (not a line chart's Cartesian polyline).
test "render radar chart produces closed polygon and vertex labels" {
  let xml =
    #|<?xml version="1.0"?>
    #|<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
    #|<c:chart><c:plotArea><c:radarChart><c:ser>
    #|<c:idx val="0"/><c:order val="0"/>
    #|<c:cat><c:strRef><c:f>x</c:f><c:strCache>
    #|<c:ptCount val="5"/>
    #|<c:pt idx="0"><c:v>Speed</c:v></c:pt>
    #|<c:pt idx="1"><c:v>Power</c:v></c:pt>
    #|<c:pt idx="2"><c:v>Range</c:v></c:pt>
    #|<c:pt idx="3"><c:v>Comfort</c:v></c:pt>
    #|<c:pt idx="4"><c:v>Price</c:v></c:pt>
    #|</c:strCache></c:strRef></c:cat>
    #|<c:val><c:numRef><c:f>y</c:f><c:numCache>
    #|<c:ptCount val="5"/>
    #|<c:pt idx="0"><c:v>80</c:v></c:pt>
    #|<c:pt idx="1"><c:v>90</c:v></c:pt>
    #|<c:pt idx="2"><c:v>70</c:v></c:pt>
    #|<c:pt idx="3"><c:v>60</c:v></c:pt>
    #|<c:pt idx="4"><c:v>50</c:v></c:pt>
    #|</c:numCache></c:numRef></c:val>
    #|</c:ser></c:radarChart></c:plotArea></c:chart></c:chartSpace>
  let chart = @ooxml.parse_chart_xml(xml, @ooxml.ThemeData::default())
  let slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_chart_shape(chart)],
  }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  // Polar polygon (series) + gridline polygons — line chart would emit
  // <polyline> with `fill="none"` and no <polygon>.
  assert_true(svg.contains("<polygon"))
  // Vertex labels appear in the polar layout, not collapsed onto an x-axis.
  assert_true(svg.contains("Speed"))
  assert_true(svg.contains("Comfort"))
  assert_true(!svg.contains("<polyline"))
}

///|
test "render funnel chart produces centered rects" {
  let xml = make_cx_chart_xml(
    "funnel", "<cx:pt idx=\"0\">Prospects</cx:pt><cx:pt idx=\"1\">Qualified</cx:pt><cx:pt idx=\"2\">Closed</cx:pt>",
    "<cx:pt idx=\"0\">1000</cx:pt><cx:pt idx=\"1\">600</cx:pt><cx:pt idx=\"2\">100</cx:pt>",
  )
  let chart = @ooxml.parse_chartex_xml(xml, @ooxml.ThemeData::default())
  let slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_chart_shape(chart)],
  }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("<rect"))
  assert_true(svg.contains("Prospects"))
  assert_true(svg.contains("Closed"))
}

///|
test "render box-whisker chart produces lines and rects" {
  let xml = make_cx_chart_xml(
    "boxWhisker", "<cx:pt idx=\"0\">Data</cx:pt><cx:pt idx=\"1\">Data</cx:pt><cx:pt idx=\"2\">Data</cx:pt><cx:pt idx=\"3\">Data</cx:pt><cx:pt idx=\"4\">Data</cx:pt><cx:pt idx=\"5\">Data</cx:pt><cx:pt idx=\"6\">Data</cx:pt>",
    "<cx:pt idx=\"0\">10</cx:pt><cx:pt idx=\"1\">15</cx:pt><cx:pt idx=\"2\">20</cx:pt><cx:pt idx=\"3\">25</cx:pt><cx:pt idx=\"4\">30</cx:pt><cx:pt idx=\"5\">35</cx:pt><cx:pt idx=\"6\">40</cx:pt>",
  )
  let chart = @ooxml.parse_chartex_xml(xml, @ooxml.ThemeData::default())
  let slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_chart_shape(chart)],
  }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("fill-opacity=\"0.3\""))
  assert_true(svg.contains("<line"))
  assert_true(svg.contains("stroke-width=\"2\""))
}

///|
test "render histogram chart reuses bar renderer" {
  let xml = make_cx_chart_xml(
    "clusteredColumn", "<cx:pt idx=\"0\">0-20</cx:pt><cx:pt idx=\"1\">20-40</cx:pt><cx:pt idx=\"2\">40-60</cx:pt>",
    "<cx:pt idx=\"0\">5</cx:pt><cx:pt idx=\"1\">15</cx:pt><cx:pt idx=\"2\">25</cx:pt>",
  )
  let chart = @ooxml.parse_chartex_xml(xml, @ooxml.ThemeData::default())
  let slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [make_chart_shape(chart)],
  }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("<rect"))
}

///|
test "roundtrip multiple shapes" {
  let shape1 = @ooxml.Shape::default_with(AutoShape(Rect), {
    x: 0,
    y: 0,
    cx: 200000,
    cy: 200000,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
  let shape2 = @ooxml.Shape::default_with(AutoShape(Ellipse), {
    x: 300000,
    y: 300000,
    cx: 200000,
    cy: 200000,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
  let slide : @ooxml.SlideData = {
    ..make_empty_slide(),
    shapes: [shape1, shape2],
  }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  assert_eq(parsed.shapes.length(), 2)
  assert_eq(parsed.shapes[0].transform.x, 0)
  assert_eq(parsed.shapes[1].transform.x, 300000)
}

///|
test "sanitize_url accepts safe schemes" {
  assert_eq(
    @renderer.sanitize_url("http://example.com/x"),
    "http://example.com/x",
  )
  assert_eq(
    @renderer.sanitize_url("https://example.com"),
    "https://example.com",
  )
  assert_eq(@renderer.sanitize_url("mailto:a@b.com"), "mailto:a@b.com")
  assert_eq(@renderer.sanitize_url("tel:+8190"), "tel:+8190")
  assert_eq(@renderer.sanitize_url("ftp://host/file"), "ftp://host/file")
}

///|
test "sanitize_url accepts relative URLs and fragments" {
  assert_eq(@renderer.sanitize_url("slide2.xml"), "slide2.xml")
  assert_eq(@renderer.sanitize_url("../media/x.png"), "../media/x.png")
  assert_eq(@renderer.sanitize_url("#anchor"), "#anchor")
  assert_eq(@renderer.sanitize_url("/path/to"), "/path/to")
}

///|
test "sanitize_url accepts data:image/* only" {
  assert_eq(
    @renderer.sanitize_url("data:image/png;base64,AAAA"),
    "data:image/png;base64,AAAA",
  )
  assert_eq(
    @renderer.sanitize_url("data:text/html,<script>alert(1)</script>"),
    "",
  )
  assert_eq(@renderer.sanitize_url("data:application/javascript,alert(1)"), "")
}

///|
test "sanitize_url rejects script-execution schemes" {
  assert_eq(@renderer.sanitize_url("javascript:alert(1)"), "")
  assert_eq(@renderer.sanitize_url("vbscript:msgbox(1)"), "")
  assert_eq(@renderer.sanitize_url("file:///etc/passwd"), "")
  assert_eq(@renderer.sanitize_url("about:blank"), "")
}

///|
test "sanitize_url is case-insensitive on scheme" {
  // Browsers parse scheme case-insensitively: JaVaScRiPt: must be rejected.
  assert_eq(@renderer.sanitize_url("JaVaScRiPt:alert(1)"), "")
  assert_eq(@renderer.sanitize_url("HTTP://example.com"), "HTTP://example.com")
}

///|
test "sanitize_url strips leading whitespace and control bytes" {
  // Browsers tolerate leading whitespace/control chars in href scheme
  // parsing, so "\tjavascript:..." would still execute. We must strip them.
  assert_eq(@renderer.sanitize_url("\tjavascript:alert(1)"), "")
  assert_eq(@renderer.sanitize_url("\njavascript:alert(1)"), "")
  assert_eq(@renderer.sanitize_url(" javascript:alert(1)"), "")
  assert_eq(@renderer.sanitize_url(""), "")
}

///|
/// Helper: find first occurrence of `pat` in `s`, or -1 if not found.
fn find_substring(s : String, pat : String) -> Int32 {
  let slen = s.length()
  let plen = pat.length()
  if plen == 0 {
    return 0
  }
  if slen < plen {
    return -1
  }
  let mut i = 0
  while i + plen <= slen {
    let mut k = 0
    let mut matched = true
    while k < plen {
      if s.get_char(i + k).unwrap() != pat.get_char(k).unwrap() {
        matched = false
        break
      }
      k = k + 1
    }
    if matched {
      return i
    }
    i = i + 1
  }
  -1
}

///|
test "rendered SVG escapes malicious ph_type in data attribute" {
  // da() must XML-escape, so a `"` in ph_type cannot break out of the attribute.
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 1000000,
      cy: 500000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    ph_type: "x\" onload=\"alert(1)",
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  // The literal injection sequence must NOT appear unescaped.
  assert_eq(find_substring(svg, "\" onload=\""), -1)
  assert_true(find_substring(svg, "&quot; onload=&quot;") >= 0)
}

///|
test "rendered SVG drops javascript: hyperlink target" {
  // An unsafe-scheme target drops the <a href> wrapper entirely.
  let run : @ooxml.TextRun = {
    text: "click",
    bold: false,
    italic: false,
    font_size: 1800,
    color: @ooxml.Color::black(),
    font_face: "Arial",
    ea_font: "",
    cs_font: "",
    sym_font: "",
    underline: "",
    underline_color: @ooxml.Color::none(),
    strike: "",
    baseline: 0,
    char_spacing: 0,
    kern: 0,
    cap: "",
    hlink_rid: "rId1",
    hlink_mouse_over_rid: "",
    effects: @ooxml.EffectList::none(),
    outline_color: @ooxml.Color::none(),
    outline_w: 0,
    text_grad_fill: @ooxml.GradientFill::none(),
    text_patt_fill: @ooxml.PatternFill::none(),
    bold_explicit: false,
    math_xml: "",
  }
  let para : @ooxml.TextParagraph = {
    runs: [run],
    align: "l",
    level: 0,
    spc_before: 0,
    spc_after: 0,
    line_spacing: 0,
    mar_l: -1,
    indent: 0,
    bullet: "",
    bullet_auto: "",
    bullet_none: false,
    bullet_font: "",
    bullet_size: 0,
    bullet_color: @ooxml.Color::none(),
    bullet_img_rid: "",
    tab_stops: [],
    rtl: false,
    epr_font_size: 0,
    epr_color: @ooxml.Color::none(),
    epr_font_face: "",
    epr_ea_font: "",
  }
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 1000000,
      cy: 500000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    paragraphs: [para],
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let bad_rels : Array[@ooxml.Relationship] = [
    {
      id: "rId1",
      target: "javascript:alert(1)",
      type_: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
      target_mode: "External",
    },
  ]
  let svg = @renderer.render_slide_svg(
    slide,
    bad_rels,
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_eq(find_substring(svg, "javascript:"), -1)
  assert_eq(find_substring(svg, "<a href="), -1)
}

///|
/// roundRect must use OOXML default adj 16667 and apply it to min(w,h) — not w/20.
/// Regression: a wide-thin shape (cx >> cy) used to render as a full pill.
test "roundRect default adj uses min(w,h) * 16667 / 100000" {
  let shape = @ooxml.Shape::default_with(
    AutoShape(RoundRect(@ooxml.round_rect_default_adj)),
    {
      x: 0,
      y: 0,
      cx: 11520000, // very wide
      cy: 550000, //   very thin
      rot: 0,
      flip_h: false,
      flip_v: false,
    },
  )
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  // cy_p ≈ 28 px, so a pill would have rx ≥ 14; the right radius is ≈ 4-5 px.
  assert_true(find_substring(svg, "<rect") >= 0)
  assert_eq(find_substring(svg, "rx=\"576\""), -1)
  assert_eq(find_substring(svg, "rx=\"288\""), -1)
}

///|
fn render_and_parse(slide : @ooxml.SlideData) -> @ooxml.SlideData {
  @svg_parser.parse_svg_to_slide(
    @renderer.render_slide_svg(
      slide,
      [],
      1,
      @ooxml.ThemeData::default(),
      [],
      [],
      [],
      [],
    ),
  )
}

///|
/// A slide's own gradient / pattern / image background survives SVG → SlideData.
test "slide background fills round-trip" {
  let grad : @ooxml.GradientFill = {
    ..@ooxml.GradientFill::none(),
    stops: [
      { pos: 0, color: @ooxml.parse_hex_color("1F4E79"), },
      { pos: 100000, color: @ooxml.parse_hex_color("9DC3E6"), },
    ],
    angle: 5400000,
  }
  let g = render_and_parse({ ..make_empty_slide(), bg_grad: grad, }).bg_grad
  assert_eq(g.stops.length(), 2)
  assert_eq(g.stops[1].pos, 100000)
  assert_eq(g.stops[1].color.to_hex(), "9DC3E6")
  assert_eq(g.angle, 5400000)
  let patt : @ooxml.PatternFill = {
    prst: "dkDnDiag",
    fg_color: @ooxml.parse_hex_color("C00000"),
    bg_color: @ooxml.parse_hex_color("FFF2CC"),
  }
  let p = render_and_parse({ ..make_empty_slide(), bg_patt_fill: patt, }).bg_patt_fill
  assert_eq(p.prst, "dkDnDiag")
  assert_eq(p.fg_color.to_hex(), "C00000")
  assert_eq(p.bg_color.to_hex(), "FFF2CC")
  let blip : @ooxml.BlipFill = {
    ..@ooxml.BlipFill::none(),
    rid: "rId5",
    bright: 20000,
  }
  let b = render_and_parse({ ..make_empty_slide(), bg_blip_fill: blip, }).bg_blip_fill
  assert_eq(b.rid, "rId5")
  assert_eq(b.bright, 20000)
  // No background fills → none after the round-trip.
  let none = render_and_parse(make_empty_slide())
  assert_true(none.bg_grad.is_none())
  assert_true(none.bg_patt_fill.is_none())
  assert_true(none.bg_blip_fill.is_none())
}

///|
/// An SVG-only image fill (asvg:svgBlip, no raster r:embed) keeps its
/// reference through SVG → SlideData.
test "svg-only blip fill round-trips on a shape" {
  let shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 1000000,
      cy: 1000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    blip_fill: { ..@ooxml.BlipFill::none(), svg_rid: "rId9", },
  }
  let parsed = render_and_parse({ ..make_empty_slide(), shapes: [shape], })
  assert_eq(parsed.shapes[0].blip_fill.svg_rid, "rId9")
}

///|
/// Author-specified roundRect adj must round-trip through SVG → SlideData.
test "roundRect custom adj round-trips" {
  let shape = @ooxml.Shape::default_with(AutoShape(RoundRect(50000)), {
    x: 0,
    y: 0,
    cx: 1000000,
    cy: 1000000,
    rot: 0,
    flip_h: false,
    flip_v: false,
  })
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  match parsed.shapes[0].kind {
    AutoShape(RoundRect(adj)) => assert_eq(adj, 50000)
    _ => assert_true(false)
  }
}

///|
/// stripedRightArrow and leftRightArrowCallout draw their preset outline, not a rectangle.
test "stripedRightArrow renders as multi-segment path" {
  let shape = @ooxml.Shape::default_with(
    AutoShape(Other("stripedRightArrow", [])),
    {
      x: 0,
      y: 0,
      cx: 2000000,
      cy: 1000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    },
  )
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  // Three subpaths separated by `M` after first move.
  // Plain rect fallback would have only one subpath with 4 line segments.
  assert_true(find_substring(svg, "<path") >= 0)
  let mut count = 0
  for idx in 0..<svg.length() {
    if svg.get_char(idx).unwrap() == 'Z' {
      count = count + 1
    }
  }
  assert_true(count >= 3)
}

///|
/// leftRightArrowCallout has a 18-point closed path (callout box + two arrows).
test "leftRightArrowCallout renders as preset path" {
  let shape = @ooxml.Shape::default_with(
    AutoShape(Other("leftRightArrowCallout", [])),
    {
      x: 0,
      y: 0,
      cx: 2000000,
      cy: 1500000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    },
  )
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(find_substring(svg, "<path") >= 0)
  // A rectangle has 4 `L` commands, leftRightArrowCallout 17 (count `L` before a digit or `-`).
  let mut count = 0
  for idx in 0..<(svg.length() - 1) {
    if svg.get_char(idx).unwrap() == 'L' {
      let next = svg.get_char(idx + 1).unwrap()
      let nc = next.to_int()
      let is_digit = nc >= 48 && nc <= 57
      if is_digit || next == '-' {
        count = count + 1
      }
    }
  }
  assert_true(count > 4)
}

///|
/// Without a:buClr the bullet takes the first run's color (ECMA-376), not black.
test "bullet inherits first run color when buClr is absent" {
  let run : @ooxml.TextRun = {
    text: "hello",
    bold: false,
    bold_explicit: false,
    italic: false,
    font_size: 0,
    color: ({ r: 255, g: 255, b: 255, alpha: 255, } : @ooxml.Color), // white
    font_face: "",
    ea_font: "",
    cs_font: "",
    sym_font: "",
    underline: "",
    underline_color: @ooxml.Color::none(),
    strike: "",
    baseline: 0,
    char_spacing: 0,
    kern: 0,
    cap: "",
    hlink_rid: "",
    hlink_mouse_over_rid: "",
    effects: @ooxml.EffectList::none(),
    outline_color: @ooxml.Color::none(),
    outline_w: 0,
    text_grad_fill: @ooxml.GradientFill::none(),
    text_patt_fill: @ooxml.PatternFill::none(),
    math_xml: "",
  }
  let para : @ooxml.TextParagraph = {
    runs: [run],
    align: "",
    level: 0,
    spc_before: 0,
    spc_after: 0,
    mar_l: 342900,
    indent: -342900,
    line_spacing: 0,
    bullet: "•",
    bullet_auto: "",
    bullet_none: false,
    bullet_font: "",
    bullet_size: 0,
    bullet_color: @ooxml.Color::none(), // ← intentionally unset
    bullet_img_rid: "",
    tab_stops: [],
    rtl: false,
    epr_font_size: 0,
    epr_color: @ooxml.Color::none(),
    epr_font_face: "",
    epr_ea_font: "",
  }
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 5000000,
      cy: 1000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    paragraphs: [para],
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  // The bullet tspan must explicitly set fill to the run's white color so it
  // does not inherit black from <text fill="black">.
  assert_true(find_substring(svg, "<tspan fill=\"rgb(255,255,255)\"") >= 0)
}

///|
/// bentConnector3 with Google Slides' huge adj1 (-39687500): the bend math must not
/// overflow Int32 nor collapse in a sub-pixel-wide box.
test "bentConnector3 with extreme adj1 keeps bend outside the bbox" {
  let shape = @ooxml.Shape::default_with(
    AutoShape(Connector("bentConnector3", [-39687500])),
    {
      x: 3382695,
      y: 1829144,
      cx: 900, // sub-pixel — must not collapse the bend math
      cy: 2016900,
      rot: 5400000,
      flip_h: false,
      flip_v: false,
    },
  )
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  // Int32 overflow would put the bend at ~349; correctly it lands at ~317, outside the box.
  assert_true(find_substring(svg, "<path") >= 0)
  assert_true(
    find_substring(svg, "317") >= 0 || find_substring(svg, "318") >= 0,
  )
}

///|
/// An empty paragraph in an spAutoFit box takes its line height from endParaRPr, not 24 pt.
test "empty paragraph uses endParaRPr font size for autofit height" {
  // Empty paragraph (no runs) with epr_font_size = 800 (= 8 pt).
  let empty_para : @ooxml.TextParagraph = {
    runs: [],
    align: "",
    level: 0,
    spc_before: 0,
    spc_after: 0,
    mar_l: 0,
    indent: 0,
    line_spacing: 0,
    bullet: "",
    bullet_auto: "",
    bullet_none: false,
    bullet_font: "",
    bullet_size: 0,
    bullet_color: @ooxml.Color::none(),
    bullet_img_rid: "",
    tab_stops: [],
    rtl: false,
    epr_font_size: 800,
    epr_color: @ooxml.Color::none(),
    epr_font_face: "",
    epr_ea_font: "",
  }
  let body_props : @ooxml.BodyProps = {
    ..@ooxml.BodyProps::default(),
    auto_fit: true,
  }
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 4364608,
      cx: 4572000,
      cy: 707886, // ≈ 74 px at scale 9525
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    paragraphs: [empty_para, empty_para, empty_para, empty_para],
    body_props,
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  // The box keeps its stored 74 px height instead of growing to 4 × 28 px.
  assert_true(find_substring(svg, "height=\"74\"") >= 0)
}

///|
/// Without buSzPct/buSzPts a bullet matches the run size (ECMA-376), not the 18 pt default.
test "bullet font-size matches run when bu_size is unspecified" {
  let run : @ooxml.TextRun = {
    text: "hello",
    bold: false,
    bold_explicit: false,
    italic: false,
    font_size: 1200, // 12 pt → 16 px at scale 9525
    color: ({ r: 0, g: 0, b: 0, alpha: 255, } : @ooxml.Color),
    font_face: "",
    ea_font: "",
    cs_font: "",
    sym_font: "",
    underline: "",
    underline_color: @ooxml.Color::none(),
    strike: "",
    baseline: 0,
    char_spacing: 0,
    kern: 0,
    cap: "",
    hlink_rid: "",
    hlink_mouse_over_rid: "",
    effects: @ooxml.EffectList::none(),
    outline_color: @ooxml.Color::none(),
    outline_w: 0,
    text_grad_fill: @ooxml.GradientFill::none(),
    text_patt_fill: @ooxml.PatternFill::none(),
    math_xml: "",
  }
  let para : @ooxml.TextParagraph = {
    runs: [run],
    align: "",
    level: 0,
    spc_before: 0,
    spc_after: 0,
    mar_l: 342900,
    indent: -342900,
    line_spacing: 0,
    bullet: "•",
    bullet_auto: "",
    bullet_none: false,
    bullet_font: "",
    bullet_size: 0, // ← unspecified
    bullet_color: @ooxml.Color::none(),
    bullet_img_rid: "",
    tab_stops: [],
    rtl: false,
    epr_font_size: 0,
    epr_color: @ooxml.Color::none(),
    epr_font_face: "",
    epr_ea_font: "",
  }
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 5000000,
      cy: 1000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    paragraphs: [para],
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  // The bullet tspan must explicitly set font-size to match the run
  // (run is 12 pt → 16 px at scale 9525).
  assert_true(find_substring(svg, "<tspan font-size=\"16\"") >= 0)
}

///|
test "render_slide_svg empty custGeom hides the shape (no fallback rect)" {
  // An empty custGeom renders nothing, not a filled fallback rect (#39).
  let custom : @ooxml.CustomGeomData = {
    gdlst: "",
    paths: "", // empty pathLst — no draw commands
    path_w: 508000,
    path_h: 508000,
    rect_l: "",
    rect_t: "",
    rect_r: "",
    rect_b: "",
    cxn_lst: "",
  }
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Custom(custom)), {
      x: 3000000,
      y: 1500000,
      cx: 2000000,
      cy: 2000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    fill: @ooxml.parse_hex_color("00B4D8"),
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  // The shape color rgb(0,180,216) must not appear anywhere (path or fallback rect).
  assert_eq(find_substring(svg, "rgb(0,180,216)"), -1)
  assert_eq(find_substring(svg, "<path "), -1)
}

// The FFI stub measures text as 0 wide, so these check structure (counts, offsets);
// real widths are covered by the Node suite.

///|
fn tl_run(text : String) -> @ooxml.TextRun {
  {
    text,
    bold: false,
    bold_explicit: false,
    italic: false,
    font_size: 1800,
    color: @ooxml.Color::none(),
    font_face: "",
    ea_font: "",
    cs_font: "",
    sym_font: "",
    underline: "",
    underline_color: @ooxml.Color::none(),
    strike: "",
    baseline: 0,
    char_spacing: 0,
    kern: 0,
    cap: "",
    hlink_rid: "",
    hlink_mouse_over_rid: "",
    effects: @ooxml.EffectList::none(),
    outline_color: @ooxml.Color::none(),
    outline_w: 0,
    text_grad_fill: @ooxml.GradientFill::none(),
    text_patt_fill: @ooxml.PatternFill::none(),
    math_xml: "",
  }
}

///|
fn tl_para(runs : Array[@ooxml.TextRun]) -> @ooxml.TextParagraph {
  {
    runs,
    align: "",
    level: 0,
    spc_before: 0,
    spc_after: 0,
    line_spacing: 0,
    mar_l: -1,
    indent: 0,
    bullet: "",
    bullet_auto: "",
    bullet_none: false,
    bullet_font: "",
    bullet_size: 0,
    bullet_color: @ooxml.Color::none(),
    bullet_img_rid: "",
    tab_stops: [],
    rtl: false,
    epr_font_size: 0,
    epr_color: @ooxml.Color::none(),
    epr_font_face: "",
    epr_ea_font: "",
  }
}

///|
fn tl_transform() -> @ooxml.ShapeTransform {
  {
    x: 914400,
    y: 914400,
    cx: 5486400,
    cy: 2743200,
    rot: 0,
    flip_h: false,
    flip_v: false,
  }
}

///|
fn tl_body_props() -> @ooxml.BodyProps {
  @ooxml.Shape::default_with(AutoShape(Rect), tl_transform()).body_props
}

///|
test "build_text_layout single run one line" {
  let para = tl_para([tl_run("Hello")])
  let tl = @renderer.build_text_layout(
    [para],
    tl_transform(),
    12700,
    @ooxml.ThemeData::default(),
    tl_body_props(),
  )
  assert_eq(tl.box_x, 914400)
  assert_eq(tl.lines.length(), 1)
  let line = tl.lines[0]
  assert_eq(line.para_idx, 0)
  assert_eq(line.runs.length(), 1)
  let rb = line.runs[0]
  assert_eq(rb.run_idx, 0)
  assert_eq(rb.run_char_start, 0)
  assert_eq(rb.para_char_start, 0)
  assert_eq(rb.chars.length(), 5)
}

///|
test "build_text_layout two runs offsets" {
  let para = tl_para([tl_run("Hello"), tl_run("World!")])
  let tl = @renderer.build_text_layout(
    [para],
    tl_transform(),
    12700,
    @ooxml.ThemeData::default(),
    tl_body_props(),
  )
  assert_eq(tl.lines.length(), 1)
  let runs = tl.lines[0].runs
  assert_eq(runs.length(), 2)
  assert_eq(runs[0].para_char_start, 0)
  assert_eq(runs[0].chars.length(), 5)
  assert_eq(runs[1].run_idx, 1)
  assert_eq(runs[1].run_char_start, 0)
  assert_eq(runs[1].para_char_start, 5)
  assert_eq(runs[1].chars.length(), 6)
}

///|
test "build_text_layout two paragraphs stack vertically" {
  let p0 = tl_para([tl_run("First")])
  let p1 = tl_para([tl_run("Second")])
  let tl = @renderer.build_text_layout(
    [p0, p1],
    tl_transform(),
    12700,
    @ooxml.ThemeData::default(),
    tl_body_props(),
  )
  assert_eq(tl.lines.length(), 2)
  assert_eq(tl.lines[0].para_idx, 0)
  assert_eq(tl.lines[1].para_idx, 1)
  assert_true(tl.lines[1].y > tl.lines[0].y)
}

///|
test "build_text_layout empty paragraph yields empty line" {
  let p0 = tl_para([tl_run("Text")])
  let p1 = tl_para([])
  let tl = @renderer.build_text_layout(
    [p0, p1],
    tl_transform(),
    12700,
    @ooxml.ThemeData::default(),
    tl_body_props(),
  )
  assert_eq(tl.lines.length(), 2)
  assert_eq(tl.lines[1].para_idx, 1)
  assert_eq(tl.lines[1].runs.length(), 0)
}

///|
test "hit_test_layout selects line by vertical band" {
  let tl = @renderer.build_text_layout(
    [tl_para([tl_run("First")]), tl_para([tl_run("Second")])],
    tl_transform(),
    12700,
    @ooxml.ThemeData::default(),
    tl_body_props(),
  )
  // A point inside the second line's vertical band resolves to paragraph 1.
  let l1 = tl.lines[1]
  let (p, _, _, _) = @renderer.hit_test_layout(
    tl,
    l1.runs[0].x,
    l1.y + l1.h / 2,
  )
  assert_eq(p, 1)
  // A point above the first line clamps to paragraph 0.
  let (p0, _, _, _) = @renderer.hit_test_layout(
    tl,
    tl.box_x,
    tl.lines[0].y - 100000,
  )
  assert_eq(p0, 0)
}

///|
test "hit_test_layout on empty layout returns origin" {
  let tl = @renderer.build_text_layout(
    [],
    tl_transform(),
    12700,
    @ooxml.ThemeData::default(),
    tl_body_props(),
  )
  let (p, r, c, po) = @renderer.hit_test_layout(tl, 100000, 100000)
  assert_eq(p, 0)
  assert_eq(r, 0)
  assert_eq(c, 0)
  assert_eq(po, 0)
}

///|
/// The underline line renders and its style/color round-trip; CSS -style/-color aren't
/// emitted since browsers ignore them on SVG <text>.
test "underline style + color round-trip" {
  let run : @ooxml.TextRun = {
    text: "Underlined",
    bold: false,
    bold_explicit: false,
    italic: false,
    font_size: 1800,
    color: @ooxml.Color::none(),
    font_face: "",
    ea_font: "",
    cs_font: "",
    sym_font: "",
    underline: "wavy",
    underline_color: { r: 255, g: 0, b: 0, alpha: 255, },
    strike: "",
    baseline: 0,
    char_spacing: 0,
    kern: 0,
    cap: "",
    hlink_rid: "",
    hlink_mouse_over_rid: "",
    effects: @ooxml.EffectList::none(),
    outline_color: @ooxml.Color::none(),
    outline_w: 0,
    text_grad_fill: @ooxml.GradientFill::none(),
    text_patt_fill: @ooxml.PatternFill::none(),
    math_xml: "",
  }
  let para : @ooxml.TextParagraph = {
    runs: [run],
    align: "",
    level: 0,
    spc_before: 0,
    spc_after: 0,
    line_spacing: 0,
    mar_l: -1,
    indent: 0,
    bullet: "",
    bullet_auto: "",
    bullet_none: false,
    bullet_font: "",
    bullet_size: 0,
    bullet_color: @ooxml.Color::none(),
    bullet_img_rid: "",
    tab_stops: [],
    rtl: false,
    epr_font_size: 0,
    epr_color: @ooxml.Color::none(),
    epr_font_face: "",
    epr_ea_font: "",
  }
  let shape : @ooxml.Shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 5000000,
      cy: 2000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    paragraphs: [para],
  }
  let slide : @ooxml.SlideData = { ..make_empty_slide(), shapes: [shape], }
  let svg = @renderer.render_slide_svg(
    slide,
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("text-decoration=\"underline\""))
  // CSS style/color are intentionally not emitted (browsers ignore them on SVG).
  assert_false(svg.contains("text-decoration-style"))
  let parsed = @svg_parser.parse_svg_to_slide(svg)
  let pr = parsed.shapes[0].paragraphs[0].runs[0]
  assert_eq(pr.underline, "wavy")
  assert_eq(pr.underline_color.r, 255)
  assert_eq(pr.underline_color.g, 0)
  assert_eq(pr.underline_color.b, 0)
}

///|
/// The alt text is the shape's `<title>` and round-trips with its id and name.
test "alt text renders as <title> and round-trips" {
  let shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 1000000,
      cy: 1000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    fill: @ooxml.Color::white(),
    nv_id: 7,
    nv_name: "Box",
    nv_descr: "A & B",
  }
  let svg = @renderer.render_slide_svg(
    { ..make_empty_slide(), shapes: [shape], },
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("<title>A &amp; B</title>"))
  let back = @svg_parser.parse_svg_to_slide(svg).shapes[0]
  assert_eq(
    (back.nv_id, back.nv_name, back.nv_descr, back.nv_title),
    (7, "Box", "A & B", ""),
  )
}

///|
/// A hidden shape stays in the SVG with display="none" and round-trips its flag.
test "hidden shape is kept but not drawn" {
  let shape = {
    ..@ooxml.Shape::default_with(AutoShape(Rect), {
      x: 0,
      y: 0,
      cx: 1000000,
      cy: 1000000,
      rot: 0,
      flip_h: false,
      flip_v: false,
    }),
    fill: @ooxml.Color::white(),
    nv_hidden: true,
  }
  let svg = @renderer.render_slide_svg(
    { ..make_empty_slide(), shapes: [shape], },
    [],
    1,
    @ooxml.ThemeData::default(),
    [],
    [],
    [],
    [],
  )
  assert_true(svg.contains("display=\"none\""))
  assert_true(@svg_parser.parse_svg_to_slide(svg).shapes[0].nv_hidden)
}

///|
/// The `transform` of the only `<text>` of a triangle (its text rectangle is off-center).
fn flipped_text_transform(rot : Int32, flip_h : Bool, flip_v : Bool) -> String? {
  let shape = {
    ..@ooxml.Shape::default_with(AutoShape(Other("triangle", [])), {
      x: 0,
      y: 0,
      cx: 2540000,
      cy: 2540000,
      rot,
      flip_h,
      flip_v,
    }),
    paragraphs: [tl_para([tl_run("Up")])],
  }
  let svg = @renderer.render_shape(
    shape,
    [],
    1,
    12700,
    0,
    @ooxml.ThemeData::default(),
    [],
  )
  let g = @xml.parse_xml(svg)[0]
  let text = @xml.find_child(@xml.get_children(g), "text").unwrap()
  @xml.get_attr(text, "transform")
}

///|
test "flips never mirror text and pivot on the shape's center" {
  assert_eq(flipped_text_transform(0, false, false), None)
  assert_eq(flipped_text_transform(0, true, false), None)
  assert_eq(
    flipped_text_transform(0, false, true),
    Some("rotate(180.00,100,100)"),
  )
  assert_eq(
    flipped_text_transform(5400000, true, false),
    Some("rotate(90.00,100,100)"),
  )
  // 270° + the half turn of flipV wraps around.
  assert_eq(
    flipped_text_transform(16200000, false, true),
    Some("rotate(90.00,100,100)"),
  )
}

///|
test "roundtrip show_master_sp" {
  assert_true(render_and_parse(make_empty_slide()).show_master_sp)
  let slide = { ..make_empty_slide(), show_master_sp: false, }
  assert_false(render_and_parse(slide).show_master_sp)
}

///|
/// A group of one child, both 2540000 EMU (200 px) square at the origin.
fn flipped_group(
  child : @ooxml.ShapeKind,
  flip_h : Bool,
  flip_v : Bool,
) -> @ooxml.Shape {
  let square : @ooxml.ShapeTransform = {
    x: 0,
    y: 0,
    cx: 2540000,
    cy: 2540000,
    rot: 0,
    flip_h: false,
    flip_v: false,
  }
  let paragraphs = if child is AutoShape(_) {
    // A fraction: its bar has a width even though the test stub measures text as 0.
    let math = "<m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>"
    [tl_para([{ ..tl_run(""), math_xml: math, }])]
  } else {
    []
  }
  @ooxml.Shape::default_with(
    GroupShape({
      ch_off_x: 0,
      ch_off_y: 0,
      ch_ext_cx: 2540000,
      ch_ext_cy: 2540000,
      children: [{ ..@ooxml.Shape::default_with(child, square), paragraphs, }],
    }),
    { ..square, flip_h, flip_v, },
  )
}

///|
fn render_alone(shape : @ooxml.Shape) -> String {
  @renderer.render_shape(shape, [], 1, 12700, 0, @ooxml.ThemeData::default(), [])
}

///|
test "tables and charts in flipped groups stay upright (#99)" {
  let table : @ooxml.ShapeKind = TableShape({
    col_widths: [2540000],
    rows: [
      {
        height: 2540000,
        cells: [
          {
            ..@ooxml.TableCell::empty(),
            paragraphs: [tl_para([tl_run("Cell")])],
          },
        ],
      },
    ],
    style_id: "",
    first_row: false,
    last_row: false,
    first_col: false,
    last_col: false,
    band_row: false,
    band_col: false,
  })
  for kind in [table, ChartShape(@ooxml.ChartData::empty())] {
    // One mirror from the group, one that undoes it around the frame's center.
    assert_eq(
      count_of(render_alone(flipped_group(kind, false, false)), "scale("),
      0,
    )
    assert_eq(
      count_of(render_alone(flipped_group(kind, true, false)), mirror_h),
      2,
    )
    assert_eq(
      count_of(render_alone(flipped_group(kind, false, true)), mirror_v),
      2,
    )
    // Two flipped groups cancel out, so the frame has nothing to undo.
    let outer = flipped_group(kind, true, false)
    guard outer.kind is GroupShape(grp) else { fail("not a group") }
    let nested = {
      ..outer,
      kind: GroupShape({ ..grp, children: [flipped_group(kind, true, false)], }),
    }
    assert_eq(count_of(render_alone(nested), mirror_h), 2)
    assert_eq(count_of(render_alone(nested), "scale("), 2)
  }
}

///|
test "math in a flipped group is mirrored back (#99)" {
  let math : @ooxml.ShapeKind = AutoShape(Rect)
  assert_eq(
    count_of(render_alone(flipped_group(math, true, false)), mirror_h),
    2,
  )
  // flipV turns text by 180° instead: the group's mirror, then one across.
  let svg = render_alone(flipped_group(math, false, true))
  assert_eq(count_of(svg, mirror_v), 1)
  assert_eq(count_of(svg, mirror_h), 1)
}

///|
let mirror_h : String = "translate(100,100) scale(-1,1) translate(-100,-100)"

///|
let mirror_v : String = "translate(100,100) scale(1,-1) translate(-100,-100)"

///|
fn count_of(s : String, pat : String) -> Int32 {
  s.split(pat).count() - 1
}
