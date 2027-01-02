//! Office Math in paragraphs.
use super::*;

/// The `w:rPr` of an `m:r` or `m:ctrlPr`; that of a tracked control is in its
/// `w:ins` or `w:del`.
fn math_properties<'a, 'input>(
    node: roxmltree::Node<'a, 'input>,
) -> Option<roxmltree::Node<'a, 'input>> {
    let tracked = || child_w(node, "ins").or_else(|| child_w(node, "del"));
    child_w(node, "rPr").or_else(|| math_properties(tracked()?))
}

/// The runs of one `m:oMath`. A `w:br` in it starts a new line of the paragraph,
/// in a display and in a line of text (Word's Windows PDF).
pub(super) fn push_math(
    runs: &mut Vec<DocRun>,
    om: roxmltree::Node,
    base_run: &RunFmt,
    style_map: &StyleMap,
    theme: &ThemeColors,
    display: bool,
    jc: Option<String>,
) {
    use crate::math::{is_line_break, MathNode};
    let Some(run) = math_run(om, base_run, style_map, display, jc) else {
        return;
    };
    let DocRun::Math {
        nodes,
        font_size,
        jc,
        ..
    } = &run
    else {
        return;
    };
    let (look, items) = match nodes.as_slice() {
        [MathNode::Group { items, look }] => (Some(look), items),
        _ => (None, nodes),
    };
    if !items.iter().any(is_line_break) {
        runs.push(run);
        return;
    }
    for (index, line) in items.split(is_line_break).enumerate() {
        if index > 0 {
            runs.push(DocRun::Break {
                break_type: BreakType::Line,
                clear: None,
                font_facts: Some(line_break_font_facts(base_run, *font_size, theme)),
            });
        }
        if line.is_empty() {
            continue;
        }
        let nodes = match look {
            Some(look) => vec![MathNode::Group {
                items: line.to_vec(),
                look: look.clone(),
            }],
            None => line.to_vec(),
        };
        runs.push(DocRun::Math {
            nodes,
            display,
            font_size: *font_size,
            jc: jc.clone(),
        });
    }
}

/// One `m:oMath`. Its `m:r` and `m:ctrlPr` carry `w:rPr` (ECMA-376 §22.1.2.87,
/// §22.1.2.23), so their size and colour resolve like those of a text run. The
/// colour goes into the nodes because the model's Math run has none.
fn math_run(
    om: roxmltree::Node,
    base_run: &RunFmt,
    style_map: &StyleMap,
    display: bool,
    jc: Option<String>,
) -> Option<DocRun> {
    let settings = crate::math::MathSettings {
        display,
        box_breaks: true,
        wrap_indent: style_map.math_settings.wrap_indent.or(Some(1440)),
        ..style_map.math_settings
    };
    let look = |node: roxmltree::Node| {
        let fmt = run_formatting(math_properties(node), base_run, style_map);
        crate::math::MathLook {
            size: fmt.font_size.or(Some(DEFAULT_FONT_SIZE)),
            color: fmt.color,
            spacing: None,
            bold: fmt.bold == Some(true),
            italic: fmt.italic == Some(true),
        }
    };
    // Word draws the characters of all objects at the size of the first run or
    // object of the equation; each keeps its own colour. In its PDF, controls of
    // 12 and 24 pt are both at 12 pt, of 24 and 12 pt both at 24 pt, and one of
    // 24 pt after an object without a control is at the size of the paragraph.
    // A run before them decides instead of their controls, also in a tracked
    // insertion or deletion: controls of 10 pt after a run of 20 pt are at 20 pt.
    // In docx-024 and docx-180, 9 pt paragraphs, the fraction bar of a 12 pt
    // "x=a/b" is 0.84 pt thick, of one that starts with the fraction 0.6 pt.
    let control_size = crate::math::first_part(om).and_then(|node| look(node).size);
    let math = crate::math::parse_styled_omath(om, settings, &|node| {
        let own = look(node);
        crate::math::MathLook {
            size: match node.tag_name().name() {
                "r" => own.size,
                _ => control_size,
            },
            ..own
        }
    });
    if math.nodes.is_empty() {
        return None;
    }
    let nodes = match math.color {
        Some(color) => vec![crate::math::MathNode::Group {
            items: math.nodes,
            look: crate::math::MathLook {
                color: Some(color),
                ..Default::default()
            },
        }],
        None => math.nodes,
    };
    Some(DocRun::Math {
        nodes,
        display,
        font_size: math
            .size
            .or(base_run.font_size)
            .unwrap_or(DEFAULT_FONT_SIZE),
        jc,
    })
}

pub(super) fn omml_plain_text(node: roxmltree::Node) -> String {
    if !node.is_element() {
        return String::new();
    }
    match node.tag_name().name() {
        "t" => node.text().unwrap_or_default().to_string(),
        "r" => {
            let text: String = node.children().map(omml_plain_text).collect();
            if omml_operator_takes_spacing(text.as_str()) {
                format!(" {text} ")
            } else {
                text
            }
        }
        "rad" => {
            let radicand = node
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "e")
                .map(omml_plain_text)
                .unwrap_or_default();
            if radicand.is_empty() {
                String::new()
            } else {
                format!("√{radicand}")
            }
        }
        "oMathParaPr" | "radPr" | "ctrlPr" | "deg" => String::new(),
        _ => node.children().map(omml_plain_text).collect(),
    }
}

fn omml_operator_takes_spacing(text: &str) -> bool {
    matches!(text, "+" | "-" | "−" | "=" | "±" | "×" | "÷")
}

#[cfg(test)]
mod math_jc_tests {
    use super::*;
    use crate::xml_util::W_NS;

    const M_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    /// Build a `<w:p>` declaring both the w and m namespaces and run it through
    /// `parse_paragraph`, analogous to `parse_tbl` in tables.rs.
    fn parse_p(inner: &str) -> DocParagraph {
        let xml = format!(
            r#"<w:p xmlns:w="{w}" xmlns:m="{m}">{inner}</w:p>"#,
            w = W_NS,
            m = M_NS
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let mut field = FieldState::default();
        parse_paragraph(
            doc.root_element(),
            &style_map,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            None,
            &mut field,
        )
    }

    fn first_math_jc(p: &DocParagraph) -> Option<&Option<String>> {
        p.runs.iter().find_map(|r| match r {
            DocRun::Math { jc, .. } => Some(jc),
            _ => None,
        })
    }

    // ECMA-376 §22.1.2.88 `m:jc` — the per-instance justification on
    // `m:oMathPara/m:oMathParaPr` reaches the display Math run.
    #[test]
    fn omathpara_jc_left_sets_run_jc() {
        let p = parse_p(
            r#"<m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>
               <m:oMath><m:r><m:t>α</m:t></m:r></m:oMath></m:oMathPara>"#,
        );
        assert_eq!(first_math_jc(&p), Some(&Some("left".to_string())));
    }

    // ECMA-376 §22.1.2.88 — absent `m:oMathParaPr` ⇒ no per-instance jc; the
    // document default (`m:defJc`) resolution is left to the renderer.
    #[test]
    fn omathpara_without_jc_is_none() {
        let p = parse_p(r#"<m:oMathPara><m:oMath><m:r><m:t>α</m:t></m:r></m:oMath></m:oMathPara>"#);
        assert_eq!(first_math_jc(&p), Some(&None));
    }

    // ECMA-376 §22.1.2.77 `m:oMath` — inline math carries no oMathPara jc.
    #[test]
    fn inline_omath_jc_is_none() {
        let p = parse_p(r#"<m:oMath><m:r><m:t>α</m:t></m:r></m:oMath>"#);
        assert_eq!(first_math_jc(&p), Some(&None));
    }

    #[test]
    fn omath_alone_in_its_paragraph_is_a_display() {
        let display = |around: &str| {
            let om = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
            parse_p(&around.replace("OM", om))
                .runs
                .iter()
                .find_map(|r| match r {
                    DocRun::Math { display, .. } => Some(*display),
                    _ => None,
                })
                .unwrap()
        };
        assert!(display("OM"));
        assert!(display(
            r#"<w:pPr><w:jc w:val="left"/></w:pPr><w:bookmarkStart w:id="1" w:name="a"/>OM<w:bookmarkEnd w:id="1"/><w:r><w:rPr><w:b/></w:rPr></w:r>"#
        ));
        assert!(!display(
            r#"OM<w:r><w:t xml:space="preserve"> </w:t></w:r>"#
        ));
        assert!(!display("<w:r><w:tab/></w:r>OM"));
        assert!(display("OMOM"));
        assert!(display(r#"<w:ins w:id="2" w:author="A">OM</w:ins>"#));
        assert!(!display(r#"<w:hyperlink w:anchor="a">OM</w:hyperlink>"#));
    }

    #[test]
    fn deleted_content_beside_an_equation_shows_only_with_markup() {
        let paragraph = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:del w:id="1" w:author="A"><w:r><w:delText>gone</w:delText></w:r></w:del><m:oMath/></w:p>"#;
        let document = roxmltree::Document::parse(paragraph).unwrap();
        let equation = document.root_element().last_element_child().unwrap();
        assert!(!crate::math::is_alone_in_paragraph(equation, false));
        assert!(crate::math::is_alone_in_paragraph(equation, true));
    }

    #[test]
    fn a_line_break_in_an_equation_starts_a_line_of_the_paragraph() {
        let kinds = |inner: &str| {
            let run = |r: &DocRun| match r {
                DocRun::Math { nodes, .. } => crate::math::nodes_to_text(nodes),
                DocRun::Break {
                    break_type: BreakType::Line,
                    ..
                } => "/".to_string(),
                _ => "?".to_string(),
            };
            parse_p(inner).runs.iter().map(run).collect::<String>()
        };
        let r = |x: &str| format!("<m:r>{x}</m:r>");
        let (x, y, br) = (r("<m:t>x</m:t>"), r("<m:t>y</m:t>"), r("<w:br/>"));
        let display =
            format!("<m:oMathPara><m:oMath>{x}{br}</m:oMath><m:oMath>{y}</m:oMath></m:oMathPara>");
        assert_eq!(kinds(&display), "x/y");
        assert_eq!(
            kinds(&format!("<m:oMath>{x}{br}{br}{y}{br}</m:oMath>")),
            "x//y/"
        );
        assert_eq!(kinds(&format!("<m:oMath>{x}{y}</m:oMath>")), "xy");
    }

    #[test]
    fn normal_text_in_an_equation_takes_bold_and_italic_of_its_run() {
        let (_, nodes) = first_math(
            r#"<m:oMath><m:r><m:rPr><m:nor/></m:rPr><w:rPr><w:b/><w:i/></w:rPr><m:t>if</m:t></m:r></m:oMath>"#,
        );
        assert!(nodes.contains(r#""style":"boldItalic""#), "{nodes}");
    }

    fn first_math(inner: &str) -> (f64, String) {
        parse_p(inner)
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Math {
                    nodes, font_size, ..
                } => Some((*font_size, serde_json::to_string(nodes).unwrap())),
                _ => None,
            })
            .unwrap()
    }

    // ECMA-376 §22.1.2.87 — a math run carries the w:rPr of a text run.
    #[test]
    fn omath_takes_the_size_and_colour_of_its_runs() {
        let (size, nodes) = first_math(
            r#"<m:oMath><m:r><w:rPr><w:sz w:val="36"/><w:color w:val="808080"/></w:rPr><m:t>x</m:t></m:r></m:oMath>"#,
        );
        assert_eq!(size, 18.0);
        assert!(nodes.starts_with(r#"[{"kind":"group""#), "{nodes}");
        assert!(nodes.ends_with(r#"],"__color":"808080"}]"#), "{nodes}");

        // Plain equations keep their node list.
        let (size, nodes) = first_math(r#"<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"#);
        assert_eq!(size, DEFAULT_FONT_SIZE);
        assert_eq!(nodes, r#"[{"kind":"run","text":"x","style":"italic"}]"#);
    }

    // §22.1.2.23 — a control without a size has the paragraph's, not the runs'.
    #[test]
    fn omath_control_characters_keep_their_own_size() {
        let (size, nodes) = first_math(
            r#"<m:oMath><m:d><m:dPr><m:ctrlPr/></m:dPr><m:e><m:r><w:rPr><w:sz w:val="40"/></w:rPr><m:t>x</m:t></m:r></m:e></m:d></m:oMath>"#,
        );
        assert_eq!(size, 20.0);
        assert!(nodes.contains(r#""__size":1.0"#), "{nodes}");
        assert!(nodes.ends_with(r#""__size":0.5}]"#), "{nodes}");
    }

    #[test]
    fn omath_objects_all_have_the_size_of_the_first_control() {
        let fraction = |control: &str| {
            format!(
                r#"<m:f><m:fPr>{control}</m:fPr><m:num><m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>a</m:t></m:r></m:num><m:den/></m:f>"#
            )
        };
        let control =
            |size: u8| format!(r#"<m:ctrlPr><w:rPr><w:sz w:val="{size}"/></w:rPr></m:ctrlPr>"#);
        let nodes = |first: &str, second: &str| {
            first_math(&format!(
                "<m:oMath>{}{}</m:oMath>",
                fraction(first),
                fraction(second)
            ))
            .1
        };
        let (large, small) = (control(48), control(24));
        let mixed = nodes(&large, &small);
        assert_eq!(mixed.matches(r#""__size":2.0"#).count(), 2, "{mixed}");
        let plain = nodes(&small, &large);
        assert!(!plain.contains("__size"), "{plain}");
        // Without a control, the size of the paragraph.
        let paragraph = nodes("", &large);
        assert!(!paragraph.contains(r#""__size":2.0"#), "{paragraph}");
        // After a run, the size of that run.
        let (size, nodes) = first_math(
            r#"<m:oMath><m:r><w:rPr><w:sz w:val="40"/></w:rPr><m:t>x=</m:t></m:r><m:f><m:num><m:r><w:rPr><w:sz w:val="40"/></w:rPr><m:t>a</m:t></m:r></m:num><m:den/></m:f></m:oMath>"#,
        );
        assert_eq!(size, 20.0);
        assert!(!nodes.contains("__size"), "{nodes}");
        // Also where the object states another one, and from a tracked run.
        let run = r#"<m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>x</m:t></m:r>"#;
        for before in [
            run.to_string(),
            format!(r#"<w:ins w:id="1" w:author="A">{run}</w:ins>"#),
            format!(r#"<w:del w:id="1" w:author="A">{run}</w:del>"#),
        ] {
            let (size, nodes) =
                first_math(&format!("<m:oMath>{before}{}</m:oMath>", fraction(&large)));
            assert_eq!(size, 12.0);
            assert!(!nodes.contains("__size"), "{nodes}");
        }
    }

    #[test]
    fn omath_objects_read_a_tracked_control() {
        for (open, close) in [
            (r#"<w:ins w:id="1" w:author="A">"#, "</w:ins>"),
            (r#"<w:del w:id="1" w:author="A">"#, "</w:del>"),
        ] {
            let (size, _) = first_math(&format!(
                r#"<m:oMath><m:f><m:fPr><m:ctrlPr>{open}<w:rPr><w:sz w:val="48"/></w:rPr>{close}</m:ctrlPr></m:fPr><m:num/><m:den/></m:f></m:oMath>"#
            ));
            assert_eq!(size, 24.0);
        }
    }

    #[test]
    fn omath_objects_without_control_properties_take_the_paragraph_size() {
        let (size, nodes) = first_math(
            r#"<m:oMath><m:d><m:e><m:r><w:rPr><w:sz w:val="40"/></w:rPr><m:t>x</m:t></m:r></m:e></m:d></m:oMath>"#,
        );
        assert_eq!(size, 20.0);
        assert!(nodes.contains(r#""__size":1.0"#), "{nodes}");
        assert!(nodes.ends_with(r#""__size":0.5}]"#), "{nodes}");
        // A size of zero is none.
        let (_, zero) = first_math(
            r#"<m:oMath><m:r><w:rPr><w:sz w:val="40"/></w:rPr><m:t>x</m:t></m:r><m:r><w:rPr><w:sz w:val="0"/></w:rPr><m:t>y</m:t></m:r></m:oMath>"#,
        );
        assert!(!zero.contains("__size"), "{zero}");
        let (_, plain) =
            first_math(r#"<m:oMath><m:d><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d></m:oMath>"#);
        assert!(!plain.contains("__size"), "{plain}");
    }

    // ECMA-376 §17.13.6.2 — a `<w:bookmarkStart w:name>` at the head of a
    // paragraph is collected as an internal-link destination name.
    #[test]
    fn bookmark_start_name_collected() {
        let p = parse_p(
            r#"<w:bookmarkStart w:id="1" w:name="_Toc_intro"/><w:r><w:t>Intro</w:t></w:r><w:bookmarkEnd w:id="1"/>"#,
        );
        assert_eq!(p.bookmarks, vec!["_Toc_intro".to_string()]);
    }

    // Multiple bookmarks on one paragraph are collected in document order; a
    // bookmark nested inside a hyperlink (descendants scan) is included too.
    #[test]
    fn multiple_and_nested_bookmarks_collected() {
        let p = parse_p(
            r#"<w:bookmarkStart w:id="1" w:name="a"/><w:hyperlink w:anchor="x"><w:bookmarkStart w:id="2" w:name="b"/><w:r><w:t>t</w:t></w:r></w:hyperlink>"#,
        );
        assert_eq!(p.bookmarks, vec!["a".to_string(), "b".to_string()]);
    }

    // A paragraph with no bookmark yields an empty vec (omitted from JSON).
    #[test]
    fn no_bookmark_is_empty() {
        let p = parse_p(r#"<w:r><w:t>plain</w:t></w:r>"#);
        assert!(p.bookmarks.is_empty());
    }

    // A duplicated bookmark name within one paragraph is de-duplicated.
    #[test]
    fn duplicate_bookmark_name_deduped() {
        let p = parse_p(
            r#"<w:bookmarkStart w:id="1" w:name="dup"/><w:bookmarkStart w:id="2" w:name="dup"/>"#,
        );
        assert_eq!(p.bookmarks, vec!["dup".to_string()]);
    }

    #[test]
    fn many_bookmarks_of_one_paragraph_keep_their_order() {
        let count = 50_000;
        let starts: String = (0..count)
            .map(|n| format!(r#"<w:bookmarkStart w:id="{n}" w:name="name-{n:08}"/>"#))
            .collect();
        let p = parse_p(&starts);
        assert_eq!(p.bookmarks.len(), count);
        assert_eq!(p.bookmarks[count - 1], "name-00049999");
    }

    // ECMA-376 §17.3.1.29 + §17.3.2.26 — the paragraph mark has run properties,
    // including independent ASCII and East Asian font axes. Empty paragraphs
    // need the eastAsia axis later when an East Asian document grid measures the
    // mark line.
    #[test]
    fn paragraph_mark_default_east_asia_font_surfaces() {
        let p = parse_p(
            r#"<w:pPr><w:rPr><w:rFonts w:ascii="Century" w:hAnsi="Arial"
              w:eastAsia="ＭＳ 明朝" w:cs="Traditional Arabic" w:hint="eastAsia"/>
              <w:lang w:eastAsia="ja-JP" w:bidi="ar-SA"/>
            </w:rPr></w:pPr>"#,
        );
        assert_eq!(p.default_font_family.as_deref(), Some("Century"));
        assert_eq!(
            p.default_font_family_east_asia.as_deref(),
            Some("ＭＳ 明朝")
        );
        let facts = p
            .paragraph_mark_font_facts
            .as_ref()
            .expect("internal paragraph-mark font facts");
        assert_eq!(facts.font_family_high_ansi.as_deref(), Some("Arial"));
        assert_eq!(facts.font_family_cs.as_deref(), Some("Traditional Arabic"));
        assert_eq!(facts.font_hint.as_deref(), Some("eastAsia"));
        assert_eq!(facts.lang_east_asia.as_deref(), Some("ja-jp"));
        assert_eq!(facts.lang_bidi.as_deref(), Some("ar-sa"));
    }

    // ECMA-376 §22.1.2.30 `m:defJc` — document-wide default math justification in
    // ECMA-376 §22.1.2.62: the settings part's m:mathPr applies to every equation.
    #[test]
    fn math_properties_of_the_settings_part_reach_the_equations() {
        use std::io::{Cursor, Write};
        const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#;
        let mut bytes = Vec::new();
        let mut archive = zip::ZipWriter::new(Cursor::new(&mut bytes));
        write_test_content_types(&mut archive);
        for (path, xml) in [
            (
                "word/document.xml",
                format!(
                    r#"<w:document {NS}><w:body><w:p><m:oMathPara><m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:nary></m:oMath></m:oMathPara></w:p></w:body></w:document>"#
                ),
            ),
            (
                "word/settings.xml",
                format!(
                    r#"<w:settings {NS}><m:mathPr><m:naryLim m:val="subSup"/></m:mathPr></w:settings>"#
                ),
            ),
        ] {
            archive
                .start_file(path, zip::write::SimpleFileOptions::default())
                .unwrap();
            archive.write_all(xml.as_bytes()).unwrap();
        }
        archive.finish().unwrap();
        let document = open_zip(bytes)
            .unwrap()
            .run_operation("math-settings", parse)
            .unwrap();
        let json = serde_json::to_string(&document.body).unwrap();
        assert!(json.contains(r#""limLoc":"subSup""#), "{json}");
    }

    // `word/settings.xml` `m:mathPr` surfaces as `math_def_jc`; absent ⇒ None.
    #[test]
    fn settings_defjc_surfaces() {
        let xml = format!(
            r#"<w:settings xmlns:w="{w}" xmlns:m="{m}">
                 <m:mathPr><m:defJc m:val="centerGroup"/></m:mathPr>
               </w:settings>"#,
            w = W_NS,
            m = M_NS
        );
        let s = parse_document_settings(&xml).expect("settings present (defJc)");
        assert_eq!(s.math_def_jc.as_deref(), Some("centerGroup"));

        let empty = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#;
        assert!(parse_document_settings(empty).is_none());
    }

    #[test]
    fn preserves_numbered_float_indentation_compatibility_flags() {
        // Each fact alone must materialize settings, including explicit false.
        for (name, value) in [
            ("doNotSuppressIndentation", true),
            ("ww11IndentRules", false),
            ("doNotUseIndentAsNumberingTabStop", true),
            ("noTabHangInd", false),
        ] {
            let xml = format!(
                r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:compat><w:{name} w:val="{}"/></w:compat></w:settings>"#,
                if value { "1" } else { "0" }
            );
            let parsed = parse_document_settings(&xml).expect("explicit compatibility fact");
            assert_eq!(serde_json::to_value(parsed).unwrap()[name], value);
        }
        let absent = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#;
        assert!(parse_document_settings(absent).is_none());
    }

    // ECMA-376 §17.15.1.25: `<w:defaultTabStop>` (twips) surfaces as points; its
    // presence alone is enough to materialize DocumentSettings (sample-16 sets 360
    // twips = 18pt). Absence ⇒ None so the renderer applies the 720-twip default.
    #[test]
    fn settings_default_tab_stop_surfaces() {
        let xml = format!(
            r#"<w:settings xmlns:w="{w}"><w:defaultTabStop w:val="360"/></w:settings>"#,
            w = W_NS
        );
        let s = parse_document_settings(&xml).expect("settings present (defaultTabStop)");
        assert_eq!(s.default_tab_stop, Some(18.0));

        let empty = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#;
        assert!(parse_document_settings(empty).is_none());
    }

    // [MS-DOCX] compatibilityMode is a Word-namespace compatSetting; only a
    // well-formed integer value with the Word URI is surfaced.
    #[test]
    fn settings_compatibility_mode_surfaces() {
        let settings = |body: &str| {
            format!(
                r#"<w:settings xmlns:w="{w}"><w:compat>{body}</w:compat></w:settings>"#,
                w = W_NS
            )
        };
        let word = r#"w:uri="http://schemas.microsoft.com/office/word""#;
        let mode = |body: String| {
            parse_document_settings(&settings(&body)).and_then(|s| s.compatibility_mode)
        };
        assert_eq!(
            mode(format!(
                r#"<w:compatSetting w:name="compatibilityMode" {word} w:val="15"/>"#
            )),
            Some(15)
        );
        assert_eq!(
            mode(format!(
                r#"<w:compatSetting w:name="compatibilityMode" {word} w:val="x"/>"#
            )),
            None
        );
        assert_eq!(
            mode(
                r#"<w:compatSetting w:name="compatibilityMode" w:uri="urn:other" w:val="15"/>"#
                    .to_string()
            ),
            None,
        );
    }

    // ECMA-376 Part 1 §17.15.1.18 / §17.15.3.3 and Part 4 §14.8.3.50 — East
    // Asian compatibility settings
    // must surface to the renderer instead of being discarded at parse time.
    #[test]
    fn settings_east_asian_compat_flags_surface() {
        let xml = format!(
            r#"<w:settings xmlns:w="{w}">
                 <w:characterSpacingControl w:val="compressPunctuation"/>
                 <w:compat>
                   <w:useFELayout/>
                   <w:balanceSingleByteDoubleByteWidth w:val="0"/>
                 </w:compat>
               </w:settings>"#,
            w = W_NS
        );
        let s = parse_document_settings(&xml).expect("settings present (EA compat)");
        assert_eq!(
            s.character_spacing_control.as_deref(),
            Some("compressPunctuation")
        );
        assert_eq!(s.use_fe_layout, Some(true));
        assert_eq!(s.balance_single_byte_double_byte_width, Some(false));

        let enabled_xml = format!(
            r#"<w:settings xmlns:w="{w}"><w:compat><w:balanceSingleByteDoubleByteWidth/></w:compat></w:settings>"#,
            w = W_NS
        );
        let enabled = parse_document_settings(&enabled_xml).expect("enabled balance setting");
        assert_eq!(enabled.balance_single_byte_double_byte_width, Some(true));
    }

    // §17.15.3.8 `w:ulTrailSpace` reaches the renderer: it decides whether a
    // hanging line-end space keeps its underline.
    #[test]
    fn settings_ul_trail_space_surfaces() {
        let parse = |compat: &str| {
            parse_document_settings(&format!(
                r#"<w:settings xmlns:w="{w}"><w:compat>{compat}</w:compat></w:settings>"#,
                w = W_NS
            ))
        };
        assert_eq!(
            parse("<w:ulTrailSpace/>").unwrap().ul_trail_space,
            Some(true)
        );
        assert_eq!(
            parse(r#"<w:ulTrailSpace w:val="0"/>"#)
                .unwrap()
                .ul_trail_space,
            Some(false)
        );
        assert!(parse("").is_none());
    }

    // Part 4 §14.8.3.29 alone keeps the settings, as wpJustification does.
    #[test]
    fn settings_no_leading_surfaces() {
        let parse = |element: &str| {
            parse_document_settings(&format!(
                r#"<w:settings xmlns:w="{W_NS}"><w:compat>{element}</w:compat></w:settings>"#
            ))
        };
        assert!(parse("<w:noLeading/>").unwrap().no_leading);
        assert!(parse(r#"<w:noLeading w:val="0"/>"#).is_none());
        assert!(!parse("<w:useFELayout/>").unwrap().no_leading);
    }

    // Part 4 §14.8.3.56 alone keeps the settings; switched off it says nothing.
    #[test]
    fn settings_wp_justification_surfaces() {
        let parse = |element: &str| {
            parse_document_settings(&format!(
                r#"<w:settings xmlns:w="{W_NS}"><w:compat>{element}</w:compat></w:settings>"#
            ))
        };
        assert!(parse("<w:wpJustification/>").unwrap().wp_justification);
        assert!(parse(r#"<w:wpJustification w:val="0"/>"#).is_none());
        assert!(!parse("<w:useFELayout/>").unwrap().wp_justification);
    }

    #[test]
    fn settings_footnote_layout_like_ww8_preserves_explicit_on_off_and_absence() {
        for (element, expected) in [
            ("<w:footnoteLayoutLikeWW8/>", Some(true)),
            (r#"<w:footnoteLayoutLikeWW8 w:val="0"/>"#, Some(false)),
            ("<w:useFELayout/>", None),
        ] {
            let xml = format!(
                r#"<w:settings xmlns:w="{W_NS}"><w:compat>{element}</w:compat></w:settings>"#
            );
            let settings = parse_document_settings(&xml).expect("compat setting");
            assert_eq!(settings.footnote_layout_like_ww8, expected);
            let wire = serde_json::to_value(settings).unwrap();
            assert_eq!(
                wire.get("footnoteLayoutLikeWW8").and_then(|v| v.as_bool()),
                expected
            );
        }
    }

    #[test]
    fn settings_line_wrap_like_word6_preserves_explicit_on_off_and_absence() {
        for (xml, expected) in [
            (
                format!(
                    r#"<w:settings xmlns:w="{W_NS}"><w:compat><w:lineWrapLikeWord6/></w:compat></w:settings>"#
                ),
                Some(true),
            ),
            (
                format!(
                    r#"<w:settings xmlns:w="{W_NS}"><w:compat><w:lineWrapLikeWord6 w:val="0"/></w:compat></w:settings>"#
                ),
                Some(false),
            ),
            (
                format!(
                    r#"<w:settings xmlns:w="{W_NS}"><w:compat><w:useFELayout/></w:compat></w:settings>"#
                ),
                None,
            ),
        ] {
            assert_eq!(
                parse_document_settings(&xml)
                    .expect("compat setting")
                    .line_wrap_like_word6,
                expected,
            );
        }
    }

    #[test]
    fn settings_enable_open_type_features_preserves_explicit_on_off_and_absence() {
        for (xml, expected) in [
            (
                format!(
                    r#"<w:settings xmlns:w="{W_NS}"><w:compat><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/></w:compat></w:settings>"#
                ),
                Some(true),
            ),
            (
                format!(
                    r#"<w:settings xmlns:w="{W_NS}"><w:compat><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="0"/></w:compat></w:settings>"#
                ),
                Some(false),
            ),
            (
                format!(
                    r#"<w:settings xmlns:w="{W_NS}"><w:compat><w:useFELayout/></w:compat></w:settings>"#
                ),
                None,
            ),
            (
                format!(
                    r#"<w:settings xmlns:w="{W_NS}"><w:compat><w:useFELayout/><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="urn:other" w:val="1"/></w:compat></w:settings>"#
                ),
                None,
            ),
        ] {
            assert_eq!(
                parse_document_settings(&xml)
                    .expect("compat setting")
                    .enable_open_type_features,
                expected,
            );
        }
    }

    #[test]
    fn settings_adjust_line_height_in_table_surfaces() {
        let xml = format!(
            r#"<w:settings xmlns:w="{w}"><w:compat><w:adjustLineHeightInTable/></w:compat></w:settings>"#,
            w = W_NS,
        );
        let settings = parse_document_settings(&xml).expect("compat setting");
        assert_eq!(settings.adjust_line_height_in_table, Some(true));
    }

    #[test]
    fn settings_adjust_line_height_in_table_false_surfaces() {
        let xml = format!(
            r#"<w:settings xmlns:w="{w}"><w:compat><w:adjustLineHeightInTable w:val="0"/></w:compat></w:settings>"#,
            w = W_NS,
        );
        let settings = parse_document_settings(&xml).expect("compat setting");
        assert_eq!(settings.adjust_line_height_in_table, Some(false));
    }

    // ECMA-376 §22.1.2.88 + §17.3.1.13 `w:jc` — a display-math paragraph with no
    // explicit text alignment must keep its natural text alignment ("left" for
    // a Tabletext-styled cell). The math block's own justification is handled by
    // the renderer via `m:jc`/`m:defJc`, NOT by force-centering the paragraph.
    #[test]
    fn display_math_para_alignment_not_forced_center() {
        // No w:jc in pPr ⇒ natural default is "left"; oMathPara present.
        let p = parse_p(
            r#"<m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>
               <m:oMath><m:r><m:t>α</m:t></m:r></m:oMath></m:oMathPara>"#,
        );
        assert_eq!(p.alignment, "left");
    }
}
