//! Text bodies of worksheet shapes, equations included.

use crate::drawing::xlsx_understands_ns;
use crate::drawing_style::parse_solid_fill;
use crate::types::*;
use ooxml_common::bullet::BulletProps;
use ooxml_common::math::{display_equations, parse_styled_omath, MathLook, MathSettings};
use ooxml_common::xml_node::{attr_flag, child as xml_child};
use roxmltree::NodeId;
use std::collections::HashSet;

/// Parse `<xdr:txBody>` into a `ShapeText`. Returns `None` if the body
/// contains no visible runs. Run formatting follows ECMA-376 §21.1.2.3.1
/// (`<a:rPr>`): `sz` is hundredths of a point, `b="1"` = bold, `i="1"`
/// = italic, `<a:solidFill>` overrides shape-level font color,
/// `<a:latin@typeface>` selects the Latin font face, and `<a:ea@typeface>` /
/// `<a:cs@typeface>` the East-Asian / complex-script faces. The renderer
/// floors the line box by whichever of these declares a tabled (Meiryo /
/// Sakkal Majalla) design line — the common Japanese encoding sets Meiryo on
/// `<a:ea>` while leaving `<a:latin>` default. Per-glyph font switching is
/// still not modeled (a larger change); only the line-box floor uses ea/cs.
/// One equation run: Excel puts its size (hundredths of a point) and colour on
/// the `a:rPr` inside `m:r`.
fn math_look_shape(node: roxmltree::Node, theme_colors: &[String]) -> MathLook {
    let properties = |n: &roxmltree::Node| n.is_element() && n.tag_name().name() == "rPr";
    let toggle = |name: &str| {
        node.children()
            .filter(properties)
            .any(|rpr| attr_flag(&rpr, name) == Some(true))
    };
    MathLook {
        size: node
            .children()
            .filter(properties)
            .find_map(|rpr| rpr.attribute("sz").and_then(|s| s.parse::<f64>().ok()))
            .map(|v| v / 100.0),
        color: node.children().filter(properties).find_map(|rpr| {
            rpr.children()
                .find(|n| n.is_element() && n.tag_name().name() == "solidFill")
                .and_then(|sf| parse_solid_fill(&sf, theme_colors))
        }),
        spacing: node
            .children()
            .filter(properties)
            .find_map(|rpr| rpr.attribute("spc").and_then(|s| s.parse::<f64>().ok()))
            .map(|v| v / 100.0),
        bold: toggle("b"),
        italic: toggle("i"),
    }
}

/// The run of one `m:oMath`. Without a size, or with no or several colours, it
/// follows the shape's text.
fn math_run_shape(
    om: roxmltree::Node,
    display: bool,
    jc: Option<String>,
    continues: bool,
    theme_colors: &[String],
) -> Option<ShapeTextRun> {
    let settings = MathSettings {
        display,
        box_breaks: true,
        ..Default::default()
    };
    let read = |node: roxmltree::Node| math_look_shape(node, theme_colors);
    let math = parse_styled_omath(om, settings, &ooxml_common::math::drawing_look(om, &read));
    (!math.nodes.is_empty()).then_some(ShapeTextRun::Math {
        nodes: math.nodes,
        display,
        jc,
        continues,
        font_size: math.size,
        color: math.color,
    })
}

/// Emit `ShapeTextRun::Math` runs from an OMML wrapper inside a `<a:p>`. Handles
/// the four shapes Excel/PowerPoint produce — bare `m:oMath`, `m:oMathPara`
/// (block), the `a14:m` wrapper (local name `m`), and `mc:AlternateContent`
/// (take the `a14` `Choice`, ignore the rasterized `Fallback`). Direct port of
/// the pptx parser's `push_math_runs` (ECMA-376 §22.1); reuses the shared
/// `ooxml_common::math` OMML→AST parser unchanged.
fn push_math_runs_shape(
    node: roxmltree::Node,
    displays: &HashSet<NodeId>,
    theme_colors: &[String],
    runs: &mut Vec<ShapeTextRun>,
) {
    match node.tag_name().name() {
        "oMath" => {
            let display = displays.contains(&node.id());
            runs.extend(math_run_shape(node, display, None, false, theme_colors));
        }
        "oMathPara" => {
            let jc = ooxml_common::math::justification(node);
            let first = runs.len();
            for om in node.children().filter(|n| n.tag_name().name() == "oMath") {
                let (display, continues) = (displays.contains(&om.id()), runs.len() > first);
                runs.extend(math_run_shape(
                    om,
                    display,
                    jc.clone(),
                    continues,
                    theme_colors,
                ));
            }
        }
        "AlternateContent" => {
            if let Some(sel) =
                ooxml_common::mce::select_alternate_content(node, &xlsx_understands_ns)
            {
                for c in sel.children().filter(|n| n.is_element()) {
                    push_math_runs_shape(c, displays, theme_colors, runs);
                }
            }
        }
        // a14:m wrapper (local name "m") holds an m:oMathPara / m:oMath.
        "m" => {
            for c in node.children().filter(|n| n.is_element()) {
                push_math_runs_shape(c, displays, theme_colors, runs);
            }
        }
        _ => {}
    }
}

/// A text run from its `<a:rPr>` (or `<a:endParaRPr>`), ECMA-376 §21.1.2.3.9,
/// over the `<a:defRPr>` of its list-style level.
fn shape_text_run(
    r_pr: Option<roxmltree::Node>,
    level: Option<roxmltree::Node>,
    text: &str,
    theme_colors: &[String],
    theme_fonts: ThemeLatinFonts<'_>,
) -> ShapeTextRun {
    let attr = |name: &str| {
        [r_pr, level]
            .into_iter()
            .flatten()
            .find_map(|r| r.attribute(name))
    };
    let hundredths = |name| {
        attr(name)
            .and_then(|v| v.parse::<f64>().ok())
            .map(|v| v / 100.0)
    };
    let child = |name: &str| {
        [r_pr, level].into_iter().flatten().find_map(|r| {
            r.children()
                .rfind(|n| n.is_element() && n.tag_name().name() == name)
        })
    };
    // `+mj-lt` and `+mn-lt` name the theme faces. An empty face, or one of the
    // theme's East Asian and complex-script faces, which are not in the model,
    // counts as unstated.
    let face = |name: &str| {
        let face = child(name)?.attribute("typeface")?;
        match face {
            "+mj-lt" => theme_fonts.0,
            "+mn-lt" => theme_fonts.1,
            "" | "+mj-ea" | "+mn-ea" | "+mj-cs" | "+mn-cs" => None,
            _ => Some(face),
        }
        .map(String::from)
    };
    ShapeTextRun::Text {
        text: text.to_owned(),
        bold: attr("b") == Some("1"),
        italic: attr("i") == Some("1"),
        size: hundredths("sz").unwrap_or(0.0),
        spacing: hundredths("spc"),
        color: child("solidFill").and_then(|n| parse_solid_fill(&n, theme_colors)),
        font_face: face("latin"),
        // `<a:latin@charset>` (§20.1.4.2.24, ST_TextCharacterSet §20.1.10.41
        // signed byte): the document's record of the face's code page, which
        // decides Excel's Far East line class (core far-east-class.ts).
        font_charset: child("latin")
            .and_then(|n| n.attribute("charset"))
            .and_then(|v| v.trim().parse::<i16>().ok()),
        // §21.1.2.3.1 `<a:ea>` / `<a:cs>`: the renderer floors the line box by
        // a tabled East Asian face (e.g. Meiryo set only on `<a:ea>`).
        font_face_ea: face("ea"),
        font_face_cs: face("cs"),
        // §21.1.2.3.10 `<a:sym>`: the face of the run's F0-shifted symbol
        // codes (Insert > Symbol).
        font_face_sym: face("sym"),
    }
}

/// The major and minor Latin face of the theme, for `+mj-lt` and `+mn-lt`.
pub(crate) type ThemeLatinFonts<'a> = (Option<&'a str>, Option<&'a str>);

pub(crate) fn parse_tx_body(
    tx_body: &roxmltree::Node,
    theme_colors: &[String],
    theme_fonts: ThemeLatinFonts<'_>,
) -> Option<ShapeText> {
    // `<a:bodyPr>` shared grammar (anchor / wrap / insets / autofit) via
    // ooxml_common::text::parse_body_pr over the bare ECMA-376 §21.1.2.1.1
    // defaults — xlsx has no theme objectDefaults / inheritance layer, so
    // BodyPrDefaults::spec() is the whole fallback (anchor `t`, wrap `square`,
    // autofit `none`, insets 91440/45720 EMU). When there is no `<a:bodyPr>` the spec defaults apply.
    let body = tx_body
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "bodyPr")
        .map(|bp| {
            ooxml_common::text::parse_body_pr(bp, &ooxml_common::text::BodyPrDefaults::spec())
        })
        .unwrap_or_else(|| {
            let d = ooxml_common::text::BodyPrDefaults::spec();
            ooxml_common::text::BodyPr {
                anchor: d.anchor,
                wrap: d.wrap,
                vert: d.vert,
                l_ins: d.l_ins,
                t_ins: d.t_ins,
                r_ins: d.r_ins,
                b_ins: d.b_ins,
                auto_fit: d.auto_fit,
                font_scale: None,
                ln_spc_reduction: None,
            }
        });
    let body_pr = tx_body
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "bodyPr");
    let body_bool = |name| body_pr.and_then(|bp| attr_flag(&bp, name)).unwrap_or(false);
    let anchor_ctr = body_bool("anchorCtr");
    let spc_first_last_para = body_bool("spcFirstLastPara");
    // ST_TextVertOverflowType (§20.1.10.84) and ST_TextHorzOverflowType
    // (§20.1.10.69) are xsd:tokens; both attributes default to `overflow`.
    let overflow = |name, values: &[&str]| {
        let value = body_pr.and_then(|bp| bp.attribute(name));
        let token = value.map(|v| v.trim_matches([' ', '\t', '\n', '\r']));
        Some(match token {
            Some(v) if values.contains(&v) => v.to_owned(),
            _ => "overflow".to_owned(),
        })
    };
    let vert_overflow = overflow("vertOverflow", &["ellipsis", "clip"]);
    let horz_overflow = overflow("horzOverflow", &["clip"]);
    let vert = body.vert;
    let anchor = body.anchor;
    let wrap = body.wrap;
    // Text insets (EMU), §21.1.2.1.1. Emitted always (spec default when the
    // attribute is absent) so the renderer stops using empirical padding.
    let l_ins = body.l_ins;
    let t_ins = body.t_ins;
    let r_ins = body.r_ins;
    let b_ins = body.b_ins;
    // Autofit (spAutoFit / normAutofit / noAutofit); normAutofit also carries the
    // stored fontScale / lnSpcReduction (1000ths of a percent → fraction).
    let auto_fit = body.auto_fit;
    let font_scale = body.font_scale;
    let ln_spc_reduction = body.ln_spc_reduction;
    let mut paragraphs: Vec<ShapeParagraph> = Vec::new();
    let mut has_text = false;
    let list_style = xml_child(*tx_body, "lstStyle");
    for c in tx_body.children().filter(|n| n.is_element()) {
        match c.tag_name().name() {
            "bodyPr" => {}
            "p" => {
                // `<a:pPr>` (ECMA-376 §21.1.2.2.7) over its level in the body's
                // `a:lstStyle` (§21.1.2.4.12), which Excel applies too.
                let own = xml_child(c, "pPr");
                let lvl = own
                    .and_then(|p| p.attribute("lvl")?.trim().parse::<u32>().ok())
                    .unwrap_or(0)
                    .min(8);
                let level =
                    list_style.and_then(|list| xml_child(list, &format!("lvl{}pPr", lvl + 1)));
                let def_r_pr = level.and_then(|p| xml_child(p, "defRPr"));
                let tiers = || [own, level].into_iter().flatten();
                let attr = |name: &str| tiers().find_map(|p| p.attribute(name));
                let element = |name: &str| tiers().find_map(|p| xml_child(p, name));
                let emu = |name: &str| attr(name).and_then(|v| v.parse::<i64>().ok());
                let align = attr("algn");
                let rtl = attr("rtl").is_some_and(|v| v == "1" || v == "true");
                // A picture marker is not in the model, so its hanging indent is
                // left out: the text then stands at `marL`, as it does behind
                // the marker.
                let picture = tiers().find_map(|p| {
                    ["buNone", "buChar", "buAutoNum", "buBlip"]
                        .into_iter()
                        .find(|name| xml_child(p, name).is_some())
                }) == Some("buBlip");
                let typeface = |face: &str| {
                    let theme = match face {
                        "+mj-lt" => theme_fonts.0,
                        "+mn-lt" => theme_fonts.1,
                        _ => None,
                    };
                    theme.unwrap_or(face).to_owned()
                };
                let bullet_of = |p_pr| {
                    ooxml_common::bullet::parse_bullet_props(
                        p_pr,
                        &|color| parse_solid_fill(&color, theme_colors),
                        &typeface,
                        &mut |_| None,
                    )
                };
                let bullet = match BulletProps::merge(&bullet_of(own), &bullet_of(level)).resolve()
                {
                    bullet @ (Bullet::Char { .. } | Bullet::AutoNum { .. }) if !picture => {
                        Some(ShapeBullet {
                            bullet,
                            lvl: (lvl > 0).then_some(lvl),
                        })
                    }
                    // The level of a paragraph without a marker decides which
                    // numbers go on after it.
                    _ => (lvl > 0).then_some(ShapeBullet {
                        bullet: Bullet::None,
                        lvl: Some(lvl),
                    }),
                };
                let indent = emu("indent").filter(|v| !picture || *v > 0);
                let tab_stops: Vec<ShapeTabStop> = element("tabLst")
                    .into_iter()
                    .flat_map(|list| {
                        list.children()
                            .filter(|n| n.is_element() && n.tag_name().name() == "tab")
                    })
                    .filter_map(|tab| {
                        Some(ShapeTabStop {
                            pos: tab.attribute("pos")?.parse().ok()?,
                            algn: tab.attribute("algn").unwrap_or("l").to_string(),
                        })
                    })
                    .collect();
                // `lnSpc`, `spcBef` and `spcAft` share CT_TextSpacing: spcPct is
                // a percentage, spcPts hundredths of a point.
                let spacing = |name| element(name).and_then(ooxml_common::text::parse_lnspc);
                let mut runs: Vec<ShapeTextRun> = Vec::new();
                let mut displays = None;
                for pc in c.children().filter(|n| n.is_element()) {
                    match pc.tag_name().name() {
                        // A field (`<a:fld>`, §21.1.2.2.4) states its text and
                        // properties as a run does.
                        "r" | "fld" => {
                            let child = |name| {
                                pc.children()
                                    .find(|n| n.is_element() && n.tag_name().name() == name)
                            };
                            let text = child("t").and_then(|t| t.text()).unwrap_or_default();
                            if !text.is_empty() {
                                runs.push(shape_text_run(
                                    child("rPr"),
                                    def_r_pr,
                                    text,
                                    theme_colors,
                                    theme_fonts,
                                ));
                            }
                        }
                        "br" => {
                            // Soft line break (`<a:br>`), with its own size.
                            runs.push(ShapeTextRun::Break {
                                font_size: xml_child(pc, "rPr")
                                    .and_then(|r| r.attribute("sz"))
                                    .or_else(|| def_r_pr?.attribute("sz"))
                                    .and_then(|v| v.parse::<f64>().ok())
                                    .map(|v| v / 100.0),
                            });
                        }
                        // OMML equations (ECMA-376 §22.1) embedded in shape text:
                        // bare `m:oMath` / `m:oMathPara`, the `a14:m` wrapper
                        // (local name "m"), or `mc:AlternateContent`.
                        "oMath" | "oMathPara" | "AlternateContent" | "m" => {
                            let displays = displays.get_or_insert_with(|| display_equations(c));
                            push_math_runs_shape(pc, displays, theme_colors, &mut runs);
                        }
                        _ => {}
                    }
                }
                // An empty paragraph is as tall as its paragraph mark's text
                // (`<a:endParaRPr>`, §21.1.2.2.3): a run without text.
                has_text |= !runs.is_empty();
                if runs.is_empty() {
                    let mark = c
                        .children()
                        .find(|n| n.is_element() && n.tag_name().name() == "endParaRPr");
                    runs.push(shape_text_run(
                        mark,
                        def_r_pr,
                        "",
                        theme_colors,
                        theme_fonts,
                    ));
                }
                paragraphs.push(ShapeParagraph {
                    // Without `algn` a right-to-left paragraph stands at
                    // the right; a stated `l` stays left (Excel's PDF).
                    align: align.unwrap_or(if rtl { "r" } else { "l" }).to_owned(),
                    rtl,
                    // Excel sets a level that states no margin half an inch
                    // further in than the one above it (its PDF).
                    mar_l: emu("marL").or((lvl > 0).then_some(i64::from(lvl) * 457_200)),
                    mar_r: emu("marR"),
                    indent,
                    def_tab_sz: emu("defTabSz"),
                    tab_stops,
                    space_line: spacing("lnSpc"),
                    space_before: spacing("spcBef"),
                    space_after: spacing("spcAft"),
                    bullet,
                    runs,
                });
            }
            _ => {}
        }
    }
    if !has_text {
        None
    } else {
        Some(ShapeText {
            vert,
            anchor_ctr,
            spc_first_last_para,
            anchor,
            wrap,
            auto_fit,
            font_scale,
            ln_spc_reduction,
            vert_overflow,
            horz_overflow,
            l_ins,
            t_ins,
            r_ins,
            b_ins,
            paragraphs,
        })
    }
}

#[cfg(test)]
mod math_tests {
    use super::*;
    use ooxml_common::math::nodes_to_text;

    const NS: &str = r#"xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
        xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#;

    /// Excel stores "Insert > Equation" as OMML inside the shared DrawingML
    /// `<xdr:txBody>` grammar — a block equation as `mc:AlternateContent` →
    /// `a14:m` → `m:oMathPara` (ECMA-376 §22.1). The Fallback (a rasterized
    /// picture) must be ignored so the equation isn't double-rendered.
    #[test]
    fn parses_block_math_from_alternatecontent() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:bodyPr/>
              <a:p>
                <mc:AlternateContent>
                  <mc:Choice Requires="a14"><a14:m>
                    <m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>
                  </a14:m></mc:Choice>
                  <mc:Fallback><a:r><a:t>fallback</a:t></a:r></mc:Fallback>
                </mc:AlternateContent>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        assert_eq!(text.paragraphs.len(), 1);
        let runs = &text.paragraphs[0].runs;
        assert_eq!(runs.len(), 1, "one math run, fallback ignored");
        match &runs[0] {
            ShapeTextRun::Math { display, nodes, .. } => {
                assert!(*display, "oMathPara → display (block) math");
                assert_eq!(nodes_to_text(nodes), "x");
            }
            other => panic!("expected Math run, got {other:?}"),
        }
    }

    /// Inline math is a bare `a14:m` (local name "m") directly under `a:p`,
    /// holding `m:oMath` (not oMathPara). Alone on its line Excel draws it as a
    /// display. It inherits size + colour from the math run's `a:rPr`.
    #[test]
    fn parses_inline_bare_a14m_with_size_and_color() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:bodyPr/>
              <a:p>
                <a14:m><m:oMath><m:r>
                  <a:rPr sz="2800" i="1"><a:solidFill><a:srgbClr val="7030A0"/></a:solidFill></a:rPr>
                  <m:t>n</m:t>
                </m:r></m:oMath></a14:m>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let runs = &text.paragraphs[0].runs;
        assert_eq!(runs.len(), 1);
        match &runs[0] {
            ShapeTextRun::Math {
                display,
                font_size,
                color,
                nodes,
                ..
            } => {
                assert!(*display, "alone on its line");
                assert_eq!(*font_size, Some(28.0), "size from math run rPr sz/100");
                assert_eq!(
                    color.as_deref(),
                    Some("#7030A0"),
                    "colour from math run rPr solidFill (xlsx #-prefixed convention)"
                );
                assert_eq!(nodes_to_text(nodes), "n");
            }
            other => panic!("expected Math run, got {other:?}"),
        }
    }

    /// Runs that differ keep their own size and colour on the nodes.
    #[test]
    fn mixed_math_runs_keep_their_own_size_and_color() {
        let xml = format!(
            r#"<xdr:txBody {NS}><a:p><a14:m><m:oMath>
              <m:r><a:rPr sz="1200"><a:solidFill><a:srgbClr val="7030A0"/></a:solidFill></a:rPr><m:t>x</m:t></m:r>
              <m:r><a:rPr sz="2400"/><m:t>y</m:t></m:r>
            </m:oMath></a14:m></a:p></xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let run = serde_json::to_value(&text.paragraphs[0].runs[0]).unwrap();
        assert_eq!(run["fontSize"], 12.0);
        assert!(run["color"].is_null());
        assert_eq!(run["nodes"][0]["__color"], "#7030A0");
        assert_eq!(run["nodes"][1]["__size"], 2.0);
        assert_eq!(run["nodes"][1]["__color"], "currentColor");
    }

    /// Excel's PDF: an equation beside text is no display, not even one in an
    /// `m:oMathPara`, and each equation of an `m:oMathPara` has its line.
    #[test]
    fn math_beside_text_is_inline() {
        let om = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
        let text = "<a:r><a:t>E=</a:t></a:r>";
        for (content, expected) in [
            (
                format!("{text}<a14:m><m:oMathPara>{om}</m:oMathPara></a14:m>"),
                vec![(false, false)],
            ),
            (
                format!("{text}<a:br/><a14:m>{om}</a14:m>"),
                vec![(true, false)],
            ),
            (
                format!("<a14:m><m:oMathPara>{om}{om}</m:oMathPara></a14:m>"),
                vec![(true, false), (true, true)],
            ),
        ] {
            let xml = format!("<xdr:txBody {NS}><a:p>{content}</a:p></xdr:txBody>");
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let body =
                parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
            let runs = body.paragraphs[0].runs.iter().filter_map(|run| match run {
                ShapeTextRun::Math {
                    display, continues, ..
                } => Some((*display, *continues)),
                _ => None,
            });
            assert_eq!(runs.collect::<Vec<_>>(), expected, "{content}");
        }
    }

    /// Text + break + math coexist in one paragraph; the run order is preserved
    /// and `<a:br>` becomes a `Break` variant.
    #[test]
    fn mixes_text_break_and_math_runs() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:r><a:rPr sz="1100"/><a:t>E=</a:t></a:r>
                <a14:m><m:oMath><m:r><m:t>mc</m:t></m:r></m:oMath></a14:m>
                <a:br/>
                <a:r><a:t>done</a:t></a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let runs = &text.paragraphs[0].runs;
        assert_eq!(runs.len(), 4, "text, math, break, text");
        assert!(matches!(runs[0], ShapeTextRun::Text { .. }));
        assert!(matches!(runs[1], ShapeTextRun::Math { display: false, .. }));
        assert!(matches!(runs[2], ShapeTextRun::Break { .. }));
        assert!(matches!(runs[3], ShapeTextRun::Text { .. }));
    }

    /// `<a:pPr rtl="1">` (ECMA-376 §21.1.2.2.7) marks the paragraph as
    /// right-to-left.
    #[test]
    fn parses_paragraph_rtl_attribute() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:pPr rtl="1"/>
                <a:r><a:t>שלום</a:t></a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        assert_eq!(text.paragraphs.len(), 1);
        assert!(text.paragraphs[0].rtl, "pPr rtl=\"1\" → rtl true");
    }

    /// Absent `@rtl` defaults to false (left-to-right).
    #[test]
    fn paragraph_rtl_defaults_false_when_absent() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:pPr algn="ctr"/>
                <a:r><a:t>hello</a:t></a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        assert_eq!(text.paragraphs.len(), 1);
        assert!(!text.paragraphs[0].rtl, "absent @rtl → rtl false");
    }

    /// `<a:pPr marL marR indent>` (ECMA-376 §21.1.2.2.7,
    /// `CT_TextParagraphProperties`) are the direct paragraph indent attributes
    /// in EMU. `indent` may be negative (hanging). They parse onto the
    /// `ShapeParagraph` as `Option<i64>` so an absent attribute stays `None`.
    #[test]
    fn parses_paragraph_indent_attributes() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:pPr marL="457200" marR="91440" indent="-228600"/>
                <a:r><a:t>indented</a:t></a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        assert_eq!(text.paragraphs.len(), 1);
        let p = &text.paragraphs[0];
        assert_eq!(p.mar_l, Some(457200), "marL parses as EMU i64");
        assert_eq!(p.mar_r, Some(91440), "marR parses as EMU i64");
        assert_eq!(
            p.indent,
            Some(-228600),
            "indent parses (negative = hanging)"
        );
    }

    /// CT_TextParagraphProperties carries explicit tab geometry to the shared
    /// DrawingML line breaker. A dropped stop would fall back to the 1-inch grid.
    #[test]
    fn parses_shape_paragraph_tab_geometry() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:pPr defTabSz="457200"><a:tabLst><a:tab pos="3200400" algn="l"/></a:tabLst></a:pPr>
                <a:r><a:t>Label&#9;Value</a:t></a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let p = &text.paragraphs[0];
        assert_eq!(p.def_tab_sz, Some(457200));
        assert_eq!(p.tab_stops.len(), 1);
        assert_eq!(p.tab_stops[0].pos, 3200400);
        assert_eq!(p.tab_stops[0].algn, "l");
    }

    /// Absent indent attributes (or absent `<a:pPr>` entirely) leave all three
    /// fields `None` so the JSON output stays byte-identical (additive).
    #[test]
    fn paragraph_indent_defaults_none_when_absent() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:r><a:t>plain</a:t></a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        assert_eq!(text.paragraphs.len(), 1);
        let p = &text.paragraphs[0];
        assert_eq!(p.mar_l, None, "absent marL → None");
        assert_eq!(p.mar_r, None, "absent marR → None");
        assert_eq!(p.indent, None, "absent indent → None");

        // None of the three keys should appear in the serialized JSON.
        let v: serde_json::Value = serde_json::to_value(p).unwrap();
        assert!(v.get("marL").is_none(), "marL omitted when None");
        assert!(v.get("marR").is_none(), "marR omitted when None");
        assert!(v.get("indent").is_none(), "indent omitted when None");
        // spaceLine is additive/omitted when absent; autoFit always present.
        assert!(p.space_line.is_none(), "absent lnSpc → None");
        assert!(v.get("spaceLine").is_none(), "spaceLine omitted when None");
        let vt: serde_json::Value = serde_json::to_value(&text).unwrap();
        assert_eq!(vt["autoFit"], "none", "no autofit child → autoFit=none");
        assert!(
            vt.get("fontScale").is_none(),
            "fontScale omitted when unset"
        );
        assert!(
            vt.get("lnSpcReduction").is_none(),
            "lnSpcReduction omitted when unset"
        );
    }

    #[test]
    fn stacked_body_preserves_direction_and_spacing() {
        for vert in ["wordArtVert", "wordArtVertRtl"] {
            let xml = format!(
                r#"<xdr:txBody {NS}>
              <a:bodyPr vert="{vert}" anchorCtr="1" spcFirstLastPara="1"/>
              <a:p><a:r><a:rPr spc="125"/><a:t>AB</a:t></a:r></a:p>
            </xdr:txBody>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let text = parse_tx_body(&doc.root_element(), &[], (None, None)).unwrap();
            let value = serde_json::to_value(text).unwrap();
            assert_eq!(value["vert"], vert);
            assert_eq!(value["anchorCtr"], true);
            assert_eq!(value["spcFirstLastPara"], true);
            assert_eq!(value["paragraphs"][0]["runs"][0]["spacing"], 1.25);
        }
    }

    /// `<a:pPr>/<a:lnSpc>` line spacing (ECMA-376 §21.1.2.2.5): spcPct → a
    /// percent SpaceLine (raw @val), spcPts → a points SpaceLine (raw hundredths
    /// of a point divided by 100). Mirrors the pptx SpaceLine JSON contract.
    #[test]
    fn parses_lnspc_pct_and_pts() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr>
                <a:r><a:t>pct</a:t></a:r>
              </a:p>
              <a:p>
                <a:pPr><a:lnSpc><a:spcPts val="1800"/></a:lnSpc>
                  <a:spcBef><a:spcPts val="1200"/></a:spcBef>
                  <a:spcAft><a:spcPct val="50000"/></a:spcAft></a:pPr>
                <a:r><a:t>pts</a:t></a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        assert_eq!(text.paragraphs.len(), 2);

        let vp0: serde_json::Value = serde_json::to_value(&text.paragraphs[0]).unwrap();
        assert_eq!(vp0["spaceLine"]["type"], "pct");
        assert_eq!(vp0["spaceLine"]["val"], 150000.0);

        let vp1: serde_json::Value = serde_json::to_value(&text.paragraphs[1]).unwrap();
        assert_eq!(vp1["spaceLine"]["type"], "pts");
        // 1800 hundredths of a point → 18 pt.
        assert_eq!(vp1["spaceLine"]["val"], 18.0);
        // spcBef / spcAft (§21.1.2.2.10 / .9) use the same CT_TextSpacing JSON.
        assert_eq!(vp1["spaceBefore"]["type"], "pts");
        assert_eq!(vp1["spaceBefore"]["val"], 12.0);
        assert_eq!(vp1["spaceAfter"]["type"], "pct");
        assert_eq!(vp1["spaceAfter"]["val"], 50000.0);
        assert!(vp0.get("spaceBefore").is_none() && vp0.get("spaceAfter").is_none());
    }

    /// `<a:bodyPr>/<a:normAutofit>` (ECMA-376 §21.1.2.1.3): autoFit="norm" plus
    /// the stored fontScale / lnSpcReduction (1000ths of a percent → fraction).
    #[test]
    fn parses_normautofit_scales() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:bodyPr><a:normAutofit fontScale="62500" lnSpcReduction="20000"/></a:bodyPr>
              <a:p><a:r><a:t>x</a:t></a:r></a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let v: serde_json::Value = serde_json::to_value(&text).unwrap();
        assert_eq!(v["autoFit"], "norm");
        assert_eq!(v["fontScale"], 0.625);
        assert_eq!(v["lnSpcReduction"], 0.2);
    }

    /// `<a:bodyPr>/<a:spAutoFit>` → autoFit="sp" (no scales); `<a:noAutofit>` →
    /// autoFit="none". Both leave rendering unchanged (renderer applies neither).
    #[test]
    fn parses_spautofit_and_noautofit() {
        let sp_xml = format!(
            r#"<xdr:txBody {NS}>
              <a:bodyPr><a:spAutoFit/></a:bodyPr>
              <a:p><a:r><a:t>x</a:t></a:r></a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&sp_xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let v: serde_json::Value = serde_json::to_value(&text).unwrap();
        assert_eq!(v["autoFit"], "sp");
        assert!(
            v.get("fontScale").is_none(),
            "spAutoFit stores no fontScale"
        );

        let no_xml = format!(
            r#"<xdr:txBody {NS}>
              <a:bodyPr><a:noAutofit/></a:bodyPr>
              <a:p><a:r><a:t>x</a:t></a:r></a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&no_xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let v: serde_json::Value = serde_json::to_value(&text).unwrap();
        assert_eq!(v["autoFit"], "none");
    }

    /// `ShapeTextRun` uses an enum-level `#[serde(tag = "type", rename_all =
    /// "camelCase")]`, which renames only the variant tags — not the fields. The
    /// `Text` variant's `font_face` and the `Math` variant's `font_size`
    /// therefore need per-variant `rename_all` to serialize as the camelCase
    /// keys the TS renderer reads (`run.fontFace` / `run.fontSize`). This locks
    /// the JSON contract so the keys never regress to snake_case (which the
    /// renderer reads as `undefined`). Same bug class as the pptx serde fix
    /// (PR #489) and the xlsx ArcTo fix (PR #491).
    #[test]
    fn serializes_text_run_font_face_as_camel_case() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:r>
                  <a:rPr sz="1400"><a:latin typeface="Calibri"/></a:rPr>
                  <a:t>hi</a:t>
                </a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let run = &text.paragraphs[0].runs[0];
        assert!(
            matches!(run, ShapeTextRun::Text { .. }),
            "expected Text run"
        );

        let v: serde_json::Value = serde_json::to_value(run).unwrap();
        assert_eq!(v["type"], "text", "tag key is `type`");
        assert_eq!(
            v["fontFace"], "Calibri",
            "font_face must serialize as camelCase `fontFace` (renderer reads run.fontFace)"
        );
        assert!(
            v.get("font_face").is_none(),
            "snake_case `font_face` must not appear"
        );
    }

    /// `<a:latin@charset>` (§20.1.10.41, a signed byte) is the document's
    /// record of the Latin face's code page; the renderer takes Excel's Far
    /// East line class from it. It serializes as camelCase `fontCharset` and
    /// is omitted when absent or malformed.
    #[test]
    fn parses_latin_charset() {
        let charset = |attrs: &str| {
            let xml = format!(
                r#"<xdr:txBody {NS}><a:p><a:r><a:rPr sz="1400">
                  <a:latin typeface="Meiryo"{attrs}/></a:rPr><a:t>x</a:t></a:r></a:p></xdr:txBody>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let text =
                parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
            let run = text.paragraphs[0].runs[0].clone();
            let value = serde_json::to_value(&run).unwrap();
            match run {
                ShapeTextRun::Text { font_charset, .. } => {
                    (font_charset, value["fontCharset"].clone())
                }
                other => panic!("expected Text run, got {other:?}"),
            }
        };
        assert_eq!(
            charset(r#" charset="-128""#),
            (Some(-128), serde_json::json!(-128))
        );
        assert_eq!(charset(r#" charset="0""#), (Some(0), serde_json::json!(0)));
        assert_eq!(charset(""), (None, serde_json::Value::Null));
        assert_eq!(charset(r#" charset="x""#), (None, serde_json::Value::Null));
    }

    /// ECMA-376 §21.1.2.3.1 `<a:ea>` (East-Asian) / `<a:cs>` (complex-script)
    /// typefaces parse onto the run alongside `<a:latin>`. The common Japanese
    /// encoding sets Meiryo on `<a:ea>` while leaving `<a:latin>` default; the
    /// renderer floors the line box by the tabled face. They serialize as
    /// camelCase `fontFaceEa` / `fontFaceCs` and are additive (omitted when
    /// absent), so shapes without ea/cs stay byte-identical.
    #[test]
    fn parses_ea_and_cs_typefaces() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:r>
                  <a:rPr sz="1400">
                    <a:ea typeface="Meiryo"/>
                    <a:cs typeface="Sakkal Majalla"/>
                  </a:rPr>
                  <a:t>あ</a:t>
                </a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let run = &text.paragraphs[0].runs[0];
        match run {
            ShapeTextRun::Text {
                font_face,
                font_face_ea,
                font_face_cs,
                ..
            } => {
                assert!(font_face.is_none(), "latin left default → font_face None");
                assert_eq!(
                    font_face_ea.as_deref(),
                    Some("Meiryo"),
                    "<a:ea> → fontFaceEa"
                );
                assert_eq!(
                    font_face_cs.as_deref(),
                    Some("Sakkal Majalla"),
                    "<a:cs> → fontFaceCs"
                );
            }
            other => panic!("expected Text run, got {other:?}"),
        }

        let v: serde_json::Value = serde_json::to_value(run).unwrap();
        assert_eq!(
            v["fontFaceEa"], "Meiryo",
            "serializes as camelCase fontFaceEa"
        );
        assert_eq!(
            v["fontFaceCs"], "Sakkal Majalla",
            "serializes as camelCase fontFaceCs"
        );
    }

    /// §21.1.2.3.10 `<a:sym>` names the face of the run's F0-shifted symbol
    /// codes, serialized as `fontFaceSym` (omitted when absent).
    #[test]
    fn parses_sym_typeface() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:r>
                  <a:rPr sz="1400"><a:sym typeface="Wingdings"/></a:rPr>
                  <a:t>&#xF0FC;</a:t>
                </a:r>
                <a:r><a:rPr sz="1400"/><a:t>x</a:t></a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let v: serde_json::Value = serde_json::to_value(&text.paragraphs[0].runs[0]).unwrap();
        assert_eq!(v["fontFaceSym"], "Wingdings");
        assert_eq!(v["text"], "\u{f0fc}");
        let plain: serde_json::Value = serde_json::to_value(&text.paragraphs[0].runs[1]).unwrap();
        assert!(plain.get("fontFaceSym").is_none());
    }

    /// Additive guarantee: a run with no `<a:ea>` / `<a:cs>` omits both keys
    /// from JSON entirely (serde `skip_serializing_if = "Option::is_none"`), so
    /// existing shape JSON stays byte-identical.
    #[test]
    fn omits_ea_and_cs_when_absent() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a:r>
                  <a:rPr sz="1400"><a:latin typeface="Calibri"/></a:rPr>
                  <a:t>hi</a:t>
                </a:r>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let run = &text.paragraphs[0].runs[0];
        let v: serde_json::Value = serde_json::to_value(run).unwrap();
        assert!(
            v.get("fontFaceEa").is_none(),
            "fontFaceEa omitted when absent"
        );
        assert!(
            v.get("fontFaceCs").is_none(),
            "fontFaceCs omitted when absent"
        );
    }

    #[test]
    fn paragraphs_keep_fields_break_sizes_and_empty_lines() {
        let read = |body: &str| {
            let xml = format!(r#"<xdr:txBody {NS}>{body}</xdr:txBody>"#);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            parse_tx_body(&doc.root_element(), &[], (None, None))
                .map(|text| serde_json::to_value(&text.paragraphs).unwrap())
        };
        // Shapes without text state a paragraph mark only.
        assert!(read(r#"<a:p><a:endParaRPr sz="2400"/></a:p>"#).is_none());
        let p = read(
            r#"<a:p><a:fld id="{0}" type="TxLink"><a:rPr sz="900" b="1"/><a:pPr/><a:t>field</a:t></a:fld>
              <a:br><a:rPr sz="3000"/></a:br><a:br/></a:p>
              <a:p><a:endParaRPr sz="2400"/></a:p><a:p/>"#,
        )
        .unwrap();
        assert_eq!(p[0]["runs"][0]["text"], "field");
        assert_eq!(p[0]["runs"][0]["size"], 9.0);
        assert_eq!(p[0]["runs"][0]["bold"], true);
        assert_eq!(p[0]["runs"][1]["fontSize"], 30.0);
        assert_eq!(p[0]["runs"][2], serde_json::json!({ "type": "break" }));
        assert_eq!(p[1]["runs"][0]["text"], "");
        assert_eq!(p[1]["runs"][0]["size"], 24.0);
        assert_eq!(p[2]["runs"][0]["size"], 0.0);
    }

    #[test]
    fn paragraph_direction_and_marker_decide_alignment_and_indent() {
        let read = |p_pr: &str| {
            let xml = format!(
                r#"<xdr:txBody {NS}><a:p>{p_pr}<a:r><a:t>x</a:t></a:r></a:p></xdr:txBody>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let p = parse_tx_body(&doc.root_element(), &[], (None, None))
                .unwrap()
                .paragraphs
                .remove(0);
            (p.align, p.indent)
        };
        assert_eq!(read("").0, "l");
        assert_eq!(read(r#"<a:pPr rtl="1"/>"#).0, "r");
        assert_eq!(read(r#"<a:pPr rtl="1" algn="l"/>"#).0, "l");
        assert_eq!(read(r#"<a:pPr marL="9" indent="-9"/>"#).1, Some(-9));
        assert_eq!(
            read(r#"<a:pPr marL="9" indent="-9"><a:buNone/></a:pPr>"#).1,
            Some(-9)
        );
        assert_eq!(
            read(r#"<a:pPr marL="9" indent="-9"><a:buChar char="x"/></a:pPr>"#).1,
            Some(-9)
        );
        // A picture marker is not drawn: its text stands at the margin.
        assert_eq!(
            read(r#"<a:pPr marL="9" indent="-9"><a:buBlip/></a:pPr>"#).1,
            None
        );
    }

    #[test]
    fn list_markers_and_defaults_come_from_the_paragraph_over_its_level() {
        let xml = format!(
            r#"<xdr:txBody {NS}><a:lstStyle>
                 <a:lvl1pPr marL="20" indent="-9"><a:buClr><a:srgbClr val="00b050"/></a:buClr><a:buFont typeface="Wingdings"/><a:buChar char="§"/><a:defRPr sz="1800" b="1"/></a:lvl1pPr>
                 <a:lvl2pPr marL="40"><a:buAutoNum type="alphaLcParenR" startAt="3"/></a:lvl2pPr>
               </a:lstStyle>
               <a:p><a:r><a:rPr b="0"/><a:t>x</a:t></a:r></a:p>
               <a:p><a:pPr marL="7"><a:buSzPts val="600"/><a:buFontTx/></a:pPr><a:r><a:t>x</a:t></a:r></a:p>
               <a:p><a:pPr lvl="1"/><a:r><a:t>x</a:t></a:r></a:p>
               <a:p><a:pPr><a:buNone/></a:pPr><a:r><a:t>x</a:t></a:r></a:p>
               <a:p><a:pPr><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r><a:t>x</a:t></a:r></a:p>
               <a:p><a:pPr><a:buBlip/></a:pPr><a:r><a:t>x</a:t></a:r></a:p>
               <a:p><a:pPr lvl="2"/><a:r><a:t>x</a:t></a:r></a:p></xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (Some("Cambria"), None)).unwrap();
        let bullets: Vec<_> = text
            .paragraphs
            .iter()
            .map(|p| serde_json::to_value(&p.bullet).unwrap())
            .collect();
        assert_eq!(
            bullets,
            [
                serde_json::json!({"type": "char", "char": "§", "color": "#00B050", "sizePct": null, "fontFamily": "Wingdings"}),
                serde_json::json!({"type": "char", "char": "§", "color": "#00B050", "sizePct": null, "sizePts": 6.0, "fontFamily": null}),
                serde_json::json!({"type": "autoNum", "numType": "alphaLcParenR", "startAt": 3, "color": null, "sizePct": null, "fontFamily": null, "lvl": 1}),
                serde_json::Value::Null,
                serde_json::json!({"type": "autoNum", "numType": "arabicPeriod", "startAt": null, "color": "#00B050", "sizePct": null, "fontFamily": "Cambria"}),
                serde_json::Value::Null,
                serde_json::json!({"type": "none", "lvl": 2}),
            ]
        );
        assert_eq!(
            text.paragraphs.iter().map(|p| p.mar_l).collect::<Vec<_>>(),
            [
                Some(20),
                Some(7),
                Some(40),
                Some(20),
                Some(20),
                Some(20),
                Some(914_400)
            ]
        );
        let ShapeTextRun::Text { size, bold, .. } = &text.paragraphs[0].runs[0] else {
            panic!("text run");
        };
        assert_eq!((*size, *bold), (18.0, false));
    }

    #[test]
    fn body_overflow_is_stated_with_its_default() {
        let read = |attrs: &str| {
            let xml = format!(
                r#"<xdr:txBody {NS}><a:bodyPr {attrs}/><a:p><a:r><a:t>x</a:t></a:r></a:p></xdr:txBody>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let text = parse_tx_body(&doc.root_element(), &[], (None, None)).unwrap();
            (text.vert_overflow.unwrap(), text.horz_overflow.unwrap())
        };
        let pair = |v: &str, h: &str| (v.to_owned(), h.to_owned());
        assert_eq!(read(""), pair("overflow", "overflow"));
        assert_eq!(
            read(r#"vertOverflow=" clip " horzOverflow="clip""#),
            pair("clip", "clip")
        );
        // ST_TextHorzOverflowType has no `ellipsis`.
        assert_eq!(
            read(r#"vertOverflow="ellipsis" horzOverflow="ellipsis""#),
            pair("ellipsis", "overflow")
        );
    }

    #[test]
    fn equation_controls_have_their_own_size_and_colour() {
        let nodes = |control: &str| {
            let xml = format!(
                r#"<xdr:txBody {NS}><a:p><a14:m><m:oMathPara><m:oMath><m:d><m:dPr>{control}</m:dPr><m:e><m:r>
                  <a:rPr sz="2000"/><m:t>n</m:t></m:r></m:e></m:d></m:oMath></m:oMathPara></a14:m></a:p></xdr:txBody>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let text = parse_tx_body(&doc.root_element(), &[], (None, None)).unwrap();
            serde_json::to_string(&text.paragraphs[0].runs[0]).unwrap()
        };
        let own = nodes(
            r#"<m:ctrlPr><a:rPr sz="1000"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr></m:ctrlPr>"#,
        );
        assert!(
            own.contains(r##""__size":0.5,"__color":"#FF0000""##),
            "{own}"
        );
        let none = nodes("");
        assert!(!none.contains("__size"), "{none}");
    }

    /// Companion to the Text-run case: the `Math` variant's `font_size` must
    /// serialize as `fontSize` (renderer reads `run.fontSize`). Without the
    /// per-variant `rename_all` the equation falls back to the inherited size.
    #[test]
    fn serializes_math_run_font_size_as_camel_case() {
        let xml = format!(
            r#"<xdr:txBody {NS}>
              <a:p>
                <a14:m><m:oMath><m:r>
                  <a:rPr sz="2800"/>
                  <m:t>n</m:t>
                </m:r></m:oMath></a14:m>
              </a:p>
            </xdr:txBody>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let text = parse_tx_body(&doc.root_element(), &[], (None, None)).expect("txBody parses");
        let run = &text.paragraphs[0].runs[0];
        assert!(
            matches!(run, ShapeTextRun::Math { .. }),
            "expected Math run"
        );

        let v: serde_json::Value = serde_json::to_value(run).unwrap();
        assert_eq!(v["type"], "math", "tag key is `type`");
        assert_eq!(
            v["fontSize"], 28.0,
            "font_size must serialize as camelCase `fontSize` (renderer reads run.fontSize)"
        );
        assert!(
            v.get("font_size").is_none(),
            "snake_case `font_size` must not appear"
        );
    }
}
