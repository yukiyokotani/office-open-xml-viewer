//! The marker of a numbered paragraph and its formatting.
use super::*;

/// Project one numbering level to the marker model shared by body and text-box
/// paragraphs. ECMA-376 §17.9.24 keeps the level `rPr` separate from content
/// runs. Word additionally uses the resolved paragraph-mark run properties as
/// the marker fallback when a level property is absent; this compatibility
/// behavior is applied here once so the two WordprocessingML stories cannot
/// drift in font, color, theme-slot, or picture-bullet handling. The controlled
/// observation is catalogued as `word-numbering-marker-paragraph-mark-fallback`
/// in the renderer compatibility inventory.
pub(super) fn resolve_numbering_marker(
    num_map: &mut NumberingMap,
    num_id: u32,
    num_level: u32,
    paragraph_mark_run: &RunFmt,
    paragraph_bidi: bool,
    ppr: Option<roxmltree::Node>,
    theme: &ThemeColors,
) -> Option<NumberingInfo> {
    let (marker_level, text) = num_map.advance_label(num_id, num_level)?;
    let (
        format,
        indent_left,
        tab,
        suff,
        justification,
        font_family,
        font_family_east_asia,
        font_facts,
        color,
        color_auto,
        picture_bullet,
        marker_hidden,
        marker_position,
    ) = num_map.get_level(num_id, marker_level).map(|level| {
        let mut marker_run = paragraph_mark_run.clone();
        apply_run(&mut marker_run, &level.rpr);
        // `word-numbering-marker-bidi-size`: in a right-to-left paragraph the
        // label has the complex-script size (§17.3.2.39).
        if paragraph_bidi && marker_run.rtl.is_none() {
            marker_run.font_size = marker_run.font_size_cs.or(Some(10.0));
        }
        (
            level.format.clone(),
            level.indent_left,
            level.tab,
            level.suff.clone(),
            level.lvl_jc.clone(),
            theme.resolve_font_ref(marker_run.font_family_ascii.clone()),
            theme.resolve_font_ref(marker_run.font_family_east_asia.clone()),
            Some(resolved_run_font_facts(&marker_run, theme)),
            level.rpr.color.clone(),
            level.rpr.color_auto,
            level.pic_bullet.clone(),
            // ECMA-376 §17.9.6 applies the level rPr to the numbering symbol, so
            // §17.3.2.41 `w:vanish` there hides the marker. Only the level's own
            // rPr decides (a vanished paragraph mark is not a measured source).
            // Only the label (glyph / picture) is hidden: §17.9.28 specifies the
            // suffix separately from the level rPr, so a hidden label is a
            // zero-width label followed by the authored suffix (tab / space /
            // nothing) at the authored indents (layout: numbering-marker.ts).
            // The counter above has already advanced, so a hidden level still
            // counts. `w:specVanish` only affects the paragraph mark's joining
            // and is not read here.
            level.rpr.vanish == Some(true),
            marker_run.position.filter(|&position| position != 0.0),
        )
    })?;
    // §17.13.5.18 `w:ins` in the paragraph mark's properties: the paragraph,
    // and with it its label, is a tracked insertion.
    let inserted_by = ppr
        .and_then(|ppr| child_w(ppr, "rPr"))
        .and_then(|rpr| child_w(rpr, "ins"))
        .map(|ins| attr_w(ins, "author").unwrap_or_default());
    let font_facts = font_facts.map(|facts| RunFontFacts {
        vanish: marker_hidden.then_some(true),
        inserted_by,
        position: marker_position,
        ..facts
    });
    // §17.9.24 + §17.3.2.41: a hidden label draws nothing. With a space or
    // nothing suffix (§17.9.28) there is no stop to resolve, so it is exactly an
    // empty label (no text, no picture); the numbering object, suffix, indents and
    // font facts stay. With a tab suffix the label keeps its text and picture so
    // the suffix stop resolves as for a visible label (`RunFontFacts::vanish`
    // tells layout to skip its paint and text layer).
    let hide_label = marker_hidden && suff != "tab";
    let text = if hide_label { String::new() } else { text };
    let picture_bullet = if hide_label { None } else { picture_bullet };
    let (pic_bullet_image_path, pic_bullet_mime_type, pic_bullet_width_pt, pic_bullet_height_pt) =
        match picture_bullet {
            Some(picture) => {
                // Word sizes a picture bullet automatically from its marker run
                // (`picture_bullet::display_box`); a complex-script or
                // right-to-left marker uses its complex-script size. A picture
                // without a measured natural size keeps the VML extent, and
                // §17.9.20 defines no default when that is absent too, so layout
                // then resolves it against the marker font geometry.
                let marker_size = font_facts.as_ref().map(|facts| {
                    let complex = facts.rtl == Some(true) || facts.cs == Some(true);
                    let size = if complex {
                        facts.font_size_cs
                    } else {
                        facts.font_size
                    };
                    size.unwrap_or(10.0)
                });
                let sized = marker_size
                    .zip(picture.natural_size_pt)
                    .and_then(|(size, natural)| {
                        crate::picture_bullet::display_box(
                            size,
                            picture.width_pt,
                            picture.height_pt,
                            natural,
                        )
                    });
                let (width_pt, height_pt) = match sized {
                    Some((width, height)) => (Some(width), Some(height)),
                    None => (picture.width_pt, picture.height_pt),
                };
                (
                    Some(picture.image_path),
                    Some(picture.mime_type),
                    width_pt,
                    height_pt,
                )
            }
            None => (None, None, None, None),
        };

    Some(NumberingInfo {
        num_id,
        level: marker_level,
        format,
        text,
        indent_left,
        tab,
        suff,
        jc: justification,
        font_family,
        font_family_east_asia,
        font_facts,
        color,
        color_auto,
        pic_bullet_image_path,
        pic_bullet_mime_type,
        pic_bullet_width_pt,
        pic_bullet_height_pt,
        pic_bullet_transform: None,
        abstract_num_id: num_map.abstract_num_id(num_id),
        reference_numbers: if num_map.records_references {
            num_map.reference_numbers(num_id, marker_level)
        } else {
            Vec::new()
        },
    })
}

/// The frame cascade of a paragraph whose numbering level carries a framePr:
/// the level sits below the paragraph style for style-origin numbering and
/// above it for directly selected numbering; direct pPr is applied last. Kept
/// out of line so its `ParaFmt` temporaries stay off the paragraph parser's
/// stack frame.
#[inline(never)]
#[allow(clippy::too_many_arguments)]
pub(super) fn level_frame_cascade(
    style_map: &StyleMap,
    style_id: Option<&str>,
    paragraph_style: &ParaFmt,
    table_style_id: Option<&str>,
    cond: Option<&CondFmt>,
    level_frame: &crate::styles::FramePrFacts,
    direct_numbering: bool,
    direct_para: &ParaFmt,
) -> Option<Box<crate::styles::FramePrFacts>> {
    let level = ParaFmt::frame_only(level_frame);
    let mut cascade = if direct_numbering {
        let (mut styled, _) = style_map.resolve_para_cond(style_id, table_style_id, cond);
        apply_para(&mut styled, &level);
        styled
    } else {
        let mut lower = style_map.resolve_para_below_style(table_style_id, cond);
        apply_para(&mut lower, &level);
        apply_para(&mut lower, paragraph_style);
        lower
    };
    apply_direct_para(&mut cascade, direct_para);
    cascade.frame_pr
}

#[cfg(test)]
mod numbering_marker_font_tests {
    //! ECMA-376 §17.3.2.26 (rFonts ascii/eastAsia axes) + §17.9.6 (numbering
    //! level rPr). Models the sample-10 academic-paper heading "1 原稿の体裁":
    //! docDefaults ascii=Century, the default paragraph style ("a") sets
    //! ascii=Times New Roman, and 見出し1 (Heading1, basedOn "a") overrides only
    //! eastAsia=MS Gothic. The numbering level carries a bare
    //! `<w:rFonts w:hint="eastAsia"/>` (no explicit typeface), so the marker
    //! inherits ascii=Times (serif) and eastAsia=MS Gothic (sans).
    use super::*;

    const NS: &str = " xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    fn styles_xml() -> String {
        format!(
            r#"<w:styles{NS}>
              <w:docDefaults><w:rPrDefault><w:rPr>
                <w:rFonts w:ascii="Century" w:hAnsi="Century"/>
              </w:rPr></w:rPrDefault></w:docDefaults>
              <w:style w:type="paragraph" w:default="1" w:styleId="a">
                <w:name w:val="Normal"/>
                <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/></w:rPr>
              </w:style>
              <w:style w:type="paragraph" w:styleId="見出し1">
                <w:name w:val="heading 1"/>
                <w:basedOn w:val="a"/>
                <w:rPr><w:rFonts w:eastAsia="ＭＳ ゴシック"/></w:rPr>
              </w:style>
            </w:styles>"#
        )
    }

    fn numbering_xml() -> String {
        // Level 0: bare `<w:rFonts w:hint="eastAsia"/>` (no typeface) — the
        // marker must inherit its fonts from the paragraph/style chain.
        format!(
            r#"<w:numbering{NS}>
              <w:abstractNum w:abstractNumId="0">
                <w:lvl w:ilvl="0">
                  <w:start w:val="1"/>
                  <w:numFmt w:val="decimal"/>
                  <w:lvlText w:val="%1"/>
                  <w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            </w:numbering>"#
        )
    }

    fn parse_body_numbered_paragraph(paragraph: &str, numbering: &str) -> DocParagraph {
        let body_xml = format!(r#"<w:document{NS}><w:body>{paragraph}</w:body></w:document>"#);
        let doc = roxmltree::Document::parse(&body_xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|node| node.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse(&styles_xml());
        let mut num_map = NumberingMap::parse(numbering, &HashMap::new());
        parse_body_elements(
            body,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .into_iter()
        .find_map(|element| match element {
            BodyElement::Paragraph(para) => Some(*para),
            _ => None,
        })
        .expect("numbered body paragraph")
    }

    fn parse_textbox_numbered_paragraph(paragraph: &str, numbering: &str) -> ShapeText {
        let doc = roxmltree::Document::parse(paragraph).unwrap();
        let style_map = StyleMap::parse(&styles_xml());
        let mut num_map = NumberingMap::parse(numbering, &HashMap::new());
        extract_simple_paragraph_text(
            &style_map,
            &mut num_map,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .expect("numbered text-box paragraph")
    }

    /// #1781, ECMA-376 §17.9: a numbered text box paragraph with no content of
    /// its own still advances its list counter, so the next body item in the
    /// same list keeps Word's number. The legacy textBlocks view still omits
    /// the empty paragraph itself. Covered: a literally empty paragraph, and
    /// one whose only content is a nested text box (its story text is not
    /// this paragraph's text).
    #[test]
    fn empty_numbered_text_box_paragraph_advances_shared_counter() {
        let nested_text_box = r#"<w:r><w:drawing><wp:inline><wp:extent cx="635000" cy="317500"/><wp:docPr id="2" name="Inner"/>
            <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="317500"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr>
            <wps:txbx><w:txbxContent><w:p><w:r><w:t>IN</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>
            </a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;
        for content in ["", nested_text_box] {
            assert_counter_advances(content);
        }
    }

    fn assert_counter_advances(text_box_paragraph_content: &str) {
        let numbered = |content: &str| {
            format!(
                r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>{content}</w:p>"#
            )
        };
        let text_box = format!(
            r#"<w:p><w:r><w:drawing><wp:anchor behindDoc="0" relativeHeight="1"><wp:simplePos x="0" y="0"/>
            <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
            <wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><wp:docPr id="1" name="Box"/>
            <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr>
            <wps:txbx><w:txbxContent>{}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>
            </a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"#,
            numbered(text_box_paragraph_content)
        );
        let body_xml = format!(
            r#"<w:document{NS} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
              xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>{}{text_box}{}</w:body></w:document>"#,
            numbered("<w:r><w:t>A</w:t></w:r>"),
            numbered("<w:r><w:t>C</w:t></w:r>"),
        );
        let doc = roxmltree::Document::parse(&body_xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|node| node.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse(&styles_xml());
        let mut num_map = NumberingMap::parse(&numbering_xml(), &HashMap::new());
        let paragraphs: Vec<DocParagraph> = parse_body_elements(
            body,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .into_iter()
        .filter_map(|element| match element {
            BodyElement::Paragraph(para) => Some(*para),
            _ => None,
        })
        .collect();
        let markers: Vec<Option<&str>> = paragraphs
            .iter()
            .map(|para| para.numbering.as_ref().map(|n| n.text.as_str()))
            .collect();
        assert_eq!(markers, vec![Some("1"), None, Some("3")]);
        let shape = paragraphs[1]
            .runs
            .iter()
            .find_map(|run| match run {
                DocRun::Shape(shape) => Some(shape),
                _ => None,
            })
            .expect("text box shape");
        assert!(shape.text_blocks.is_empty(), "{:?}", shape.text_blocks);
    }

    /// Parse a body whose single paragraph is the numbered Heading1 "原稿の体裁".
    fn heading_para() -> DocParagraph {
        let body_xml = format!(
            r#"<w:document{NS}><w:body>
              <w:p>
                <w:pPr>
                  <w:pStyle w:val="見出し1"/>
                  <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
                </w:pPr>
                <w:r><w:t>原稿の体裁</w:t></w:r>
              </w:p>
            </w:body></w:document>"#
        );
        let doc = roxmltree::Document::parse(&body_xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse(&styles_xml());
        let mut num_map = NumberingMap::parse(&numbering_xml(), &std::collections::HashMap::new());
        let elems = parse_body_elements(
            body,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        elems
            .into_iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(*p),
                _ => None,
            })
            .expect("heading paragraph present")
    }

    /// §17.3.2.26 — the CJK body run carries BOTH axes: the conflated single
    /// `font_family` (ascii → Times, the fallback for non-per-char paths) AND the
    /// independent `font_family_east_asia` (MS Gothic) the renderer routes CJK
    /// glyphs to. Before the fix the eastAsia axis was dropped, so the CJK title
    /// fell back to Times' serif-mincho and rendered serif instead of gothic.
    #[test]
    fn body_run_carries_independent_east_asia_axis() {
        let para = heading_para();
        let run = para
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t),
                _ => None,
            })
            .expect("text run present");
        assert_eq!(
            run.font_family.as_deref(),
            Some("Times New Roman"),
            "conflated single font keeps ascii-first fallback"
        );
        assert_eq!(
            run.font_family_east_asia.as_deref(),
            Some("ＭＳ ゴシック"),
            "eastAsia axis (§17.3.2.26) surfaces MS Gothic for CJK glyphs"
        );
    }

    /// §17.9.6 — the marker's resolved fonts come from the level rPr (bare hint,
    /// no typeface) merged OVER the paragraph's run formatting: ascii inherits
    /// the default style's Times (a decimal "1" → serif) and eastAsia inherits
    /// 見出し1's MS Gothic. Before the fix the marker had no font and the renderer
    /// hardcoded sans-serif, drawing every number sans.
    #[test]
    fn numbering_marker_inherits_ascii_and_east_asia_fonts() {
        let para = heading_para();
        let num = para.numbering.as_ref().expect("numbered paragraph");
        assert_eq!(num.text, "1", "decimal marker resolves to \"1\"");
        assert_eq!(
            num.font_family.as_deref(),
            Some("Times New Roman"),
            "marker ascii axis inherits the default style's Times (serif number)"
        );
        assert_eq!(
            num.font_family_east_asia.as_deref(),
            Some("ＭＳ ゴシック"),
            "marker eastAsia axis inherits Heading1's MS Gothic"
        );
        let facts = num.font_facts.as_ref().expect("internal marker font facts");
        assert_eq!(facts.font_hint.as_deref(), Some("eastAsia"));
        assert_eq!(facts.font_family.as_deref(), Some("Times New Roman"));
        assert_eq!(
            facts.font_family_high_ansi.as_deref(),
            Some("Times New Roman"),
        );
        assert_eq!(
            facts.font_family_east_asia.as_deref(),
            Some("ＭＳ ゴシック")
        );
    }

    /// Word compatibility observation: when §17.9.24 leaves a marker font or
    /// color unspecified, Word uses the §17.3.1.29 paragraph-mark formatting,
    /// not a content run. Body and text-box stories must project that observation
    /// identically from the shared marker resolver.
    #[test]
    fn numbering_marker_inherits_direct_paragraph_mark_formatting_in_both_stories() {
        let paragraph = format!(
            r#"<w:p{NS}><w:pPr>
              <w:pStyle w:val="見出し1"/>
              <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
              <w:rPr><w:rFonts w:ascii="ＭＳ Ｐゴシック" w:hAnsi="ＭＳ Ｐゴシック"
                w:eastAsia="ＭＳ Ｐゴシック"/><w:color w:val="FF0000"/></w:rPr>
            </w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman"/>
              <w:color w:val="00B050"/></w:rPr><w:t>body</w:t></w:r></w:p>"#,
        );
        let numbering_part = numbering_xml();
        let body = parse_body_numbered_paragraph(&paragraph, &numbering_part);
        let textbox = parse_textbox_numbered_paragraph(&paragraph, &numbering_part);
        let body_numbering = body.numbering.as_ref().expect("body marker");
        let textbox_numbering = textbox.numbering.as_ref().expect("text-box marker");

        assert_eq!(
            body_numbering.font_family.as_deref(),
            Some("ＭＳ Ｐゴシック")
        );
        assert_eq!(
            body_numbering.font_family_east_asia.as_deref(),
            Some("ＭＳ Ｐゴシック"),
        );
        assert_eq!(body_numbering.font_family, textbox_numbering.font_family);
        assert_eq!(
            body_numbering.font_family_east_asia,
            textbox_numbering.font_family_east_asia,
        );
        assert_eq!(body.paragraph_mark_color.as_deref(), Some("ff0000"));
        assert_eq!(textbox.paragraph_mark_color.as_deref(), Some("ff0000"));
        assert_eq!(textbox.runs[0].color.as_deref(), Some("00b050"));
    }

    /// The level's own §17.9.24 properties remain authoritative over the
    /// Word-observed paragraph-mark fallback, in both WordprocessingML stories.
    #[test]
    fn numbering_level_formatting_wins_over_paragraph_mark_in_both_stories() {
        let paragraph = format!(
            r#"<w:p{NS}><w:pPr>
              <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
              <w:rPr><w:rFonts w:ascii="ＭＳ Ｐゴシック" w:hAnsi="ＭＳ Ｐゴシック"/>
                <w:color w:val="FF0000"/></w:rPr>
            </w:pPr><w:r><w:t>body</w:t></w:r></w:p>"#,
        );
        let numbering_part = format!(
            r#"<w:numbering{NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">
              <w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/>
              <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="0070C0"/></w:rPr>
            </w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/>
            </w:num></w:numbering>"#,
        );
        let body = parse_body_numbered_paragraph(&paragraph, &numbering_part);
        let textbox = parse_textbox_numbered_paragraph(&paragraph, &numbering_part);
        let body_numbering = body.numbering.as_ref().expect("body marker");
        let textbox_numbering = textbox.numbering.as_ref().expect("text-box marker");

        assert_eq!(body_numbering.font_family.as_deref(), Some("Arial"));
        assert_eq!(body_numbering.color.as_deref(), Some("0070c0"));
        assert_eq!(body_numbering.font_family, textbox_numbering.font_family);
        assert_eq!(body_numbering.color, textbox_numbering.color);
    }

    #[test]
    fn textbox_marker_retains_default_mark_ink_separately_from_content_color() {
        let paragraph = format!(
            r#"<w:p{NS}><w:pPr>
              <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
            </w:pPr><w:r><w:rPr><w:color w:val="00B050"/></w:rPr>
              <w:t>body</w:t></w:r></w:p>"#,
        );
        let textbox = parse_textbox_numbered_paragraph(&paragraph, &numbering_xml());

        assert_eq!(textbox.paragraph_mark_color, None);
        assert_eq!(
            serde_json::to_value(&textbox).unwrap()["paragraphMarkColor"],
            serde_json::Value::Null,
        );
        assert_eq!(textbox.runs[0].color.as_deref(), Some("00b050"));
    }

    #[test]
    fn numbering_marker_retains_four_slot_theme_presence_and_cs_metadata() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles{NS}><w:docDefaults><w:rPrDefault><w:rPr>
              <w:lang w:eastAsia="zh-CN" w:bidi="ar-SA"/>
              <w:rFonts w:ascii="Base ASCII" w:hAnsi="Base HANSI"
                w:eastAsia="Base EA" w:cs="Base CS"/>
            </w:rPr></w:rPrDefault></w:docDefaults></w:styles>"#,
        ));
        let numbering_xml = format!(
            r#"<w:numbering{NS}>
              <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">
                <w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>
                <w:rPr><w:rFonts w:ascii="Direct ASCII" w:asciiTheme="majorAscii"
                  w:hAnsi="Direct HANSI" w:hAnsiTheme="majorHAnsi"
                  w:eastAsia="Direct EA" w:eastAsiaTheme="majorEastAsia"
                  w:cs="Direct CS" w:cstheme="majorBidi" w:hint="eastAsia"/>
                  <w:rtl/><w:cs/><w:szCs w:val="28"/><w:bCs/><w:iCs/>
                </w:rPr>
              </w:lvl></w:abstractNum>
              <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            </w:numbering>"#,
        );
        let body_xml = format!(
            r#"<w:document{NS}><w:body><w:p><w:pPr><w:numPr>
              <w:ilvl w:val="0"/><w:numId w:val="1"/>
            </w:numPr></w:pPr><w:r><w:t>body</w:t></w:r></w:p></w:body></w:document>"#,
        );
        let doc = roxmltree::Document::parse(&body_xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let mut num_map = NumberingMap::parse(&numbering_xml, &HashMap::new());
        let para = parse_body_elements(
            body,
            &styles,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .into_iter()
        .find_map(|element| match element {
            BodyElement::Paragraph(para) => Some(para),
            _ => None,
        })
        .expect("numbered paragraph");
        let facts = para
            .numbering
            .as_ref()
            .and_then(|numbering| numbering.font_facts.as_ref())
            .expect("internal marker font facts");
        let slots = facts.font_slots.as_ref().expect("four-slot facts");
        assert_eq!(slots.direct.ascii.as_deref(), Some("Direct ASCII"));
        assert_eq!(slots.direct.high_ansi.as_deref(), Some("Direct HANSI"));
        assert_eq!(slots.direct.east_asia.as_deref(), Some("Direct EA"));
        assert_eq!(slots.direct.complex_script.as_deref(), Some("Direct CS"));
        assert!(slots.theme_present.ascii);
        assert!(slots.theme_present.high_ansi);
        assert!(slots.theme_present.east_asia);
        assert!(slots.theme_present.complex_script);
        assert_eq!(facts.font_hint.as_deref(), Some("eastAsia"));
        assert_eq!(facts.lang_east_asia.as_deref(), Some("zh-cn"));
        assert_eq!(facts.lang_bidi.as_deref(), Some("ar-sa"));
        assert_eq!(facts.rtl, Some(true));
        assert_eq!(facts.cs, Some(true));
        assert_eq!(facts.font_size_cs, Some(14.0));
        assert_eq!(facts.bold_cs, Some(true));
        assert_eq!(facts.italic_cs, Some(true));
    }

    /// No-regression: the COMMON Japanese case (eastAsia = a mincho, no Gothic
    /// override) still resolves the eastAsia axis to the mincho — identical to
    /// the ascii fallback class, so the rendered output is unchanged.
    #[test]
    fn common_mincho_case_resolves_east_asia_to_mincho() {
        let body_xml = format!(
            r#"<w:document{NS}><w:body>
              <w:p><w:r>
                <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Arial" w:eastAsia="ＭＳ 明朝"/></w:rPr>
                <w:t>本文テキスト</w:t>
              </w:r></w:p>
            </w:body></w:document>"#
        );
        let doc = roxmltree::Document::parse(&body_xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let elems = parse_body_elements(
            body,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        let para = elems
            .into_iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .unwrap();
        let run = para
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t),
                _ => None,
            })
            .unwrap();
        assert_eq!(run.font_family.as_deref(), Some("Times New Roman"));
        assert_eq!(run.font_family_high_ansi.as_deref(), Some("Arial"));
        assert_eq!(run.font_family_east_asia.as_deref(), Some("ＭＳ 明朝"));
        let slots = run
            .font_slots
            .as_ref()
            .expect("internal four-axis font slots");
        assert_eq!(slots.direct.ascii.as_deref(), Some("Times New Roman"));
        assert_eq!(slots.direct.high_ansi.as_deref(), Some("Arial"));
        assert_eq!(slots.direct.east_asia.as_deref(), Some("ＭＳ 明朝"));
    }
}

#[cfg(test)]
mod numbering_marker_color_tests {
    //! ECMA-376 §17.9.24 (Numbering Symbol Run Properties) + §17.3.1.29 (Run
    //! Properties for the Paragraph Mark). Word formats a numbering marker with
    //! the level's rPr layered over the PARAGRAPH MARK's run properties — the
    //! mark's `<w:color>` tints the bullet/number when the level rPr names no
    //! color (observed Word output; the level rPr itself "affects only the
    //! numbering text itself, not the remainder of runs in the numbered
    //! paragraph", §17.9.24). The parser therefore surfaces BOTH sources:
    //! `NumberingInfo::color` (level rPr) and
    //! `DocParagraph::paragraph_mark_color` (mark rPr, style-chain resolved).
    use super::*;

    const NS: &str = " xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    /// numbering.xml with one bullet level whose rPr is `lvl_rpr` (may be "").
    fn numbering_xml(lvl_rpr: &str) -> String {
        format!(
            r#"<w:numbering{NS}>
              <w:abstractNum w:abstractNumId="0">
                <w:lvl w:ilvl="0">
                  <w:start w:val="1"/>
                  <w:numFmt w:val="bullet"/>
                  <w:lvlText w:val="•"/>
                  {lvl_rpr}
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            </w:numbering>"#
        )
    }

    /// Parse one numbered paragraph against `numbering_xml(lvl_rpr)` and
    /// `styles_xml`. `ppr_head` sits BEFORE `<w:numPr>` (a `<w:pStyle>`) and
    /// `ppr_tail` AFTER it (the mark `<w:rPr>`), honoring the CT_PPr sequence
    /// (pStyle < numPr < rPr).
    fn bullet_para(
        lvl_rpr: &str,
        ppr_head: &str,
        ppr_tail: &str,
        styles_xml: &str,
    ) -> DocParagraph {
        let body_xml = format!(
            r#"<w:document{NS}><w:body>
              <w:p>
                <w:pPr>
                  {ppr_head}
                  <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
                  {ppr_tail}
                </w:pPr>
                <w:r><w:t>item</w:t></w:r>
              </w:p>
            </w:body></w:document>"#
        );
        let doc = roxmltree::Document::parse(&body_xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse(styles_xml);
        let mut num_map = NumberingMap::parse(&numbering_xml(lvl_rpr), &HashMap::new());
        parse_body_elements(
            body,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .into_iter()
        .find_map(|e| match e {
            BodyElement::Paragraph(p) => Some(*p),
            _ => None,
        })
        .expect("bullet paragraph present")
    }

    /// `word-numbering-marker-bidi-size`: the label of a right-to-left
    /// paragraph has the complex-script size, 10pt where none is stated.
    #[test]
    fn a_label_of_a_right_to_left_paragraph_has_the_complex_script_size() {
        let size = |lvl: &str, ppr: &str| {
            let styles = format!(
                r#"<w:styles{NS}><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="18"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>"#
            );
            let para = bullet_para(lvl, "", ppr, &styles);
            para.numbering.unwrap().font_facts.unwrap().font_size
        };
        let sized = r#"<w:rPr><w:sz w:val="40"/><w:szCs w:val="28"/></w:rPr>"#;
        assert_eq!(size("", "<w:bidi/>"), Some(10.0));
        assert_eq!(size(sized, "<w:bidi/>"), Some(14.0));
        assert_eq!(size("", ""), Some(9.0));
        assert_eq!(size(sized, r#"<w:bidi w:val="0"/>"#), Some(20.0));
    }

    /// §17.9.24 — a concrete `<w:color>` in the level rPr surfaces on
    /// `NumberingInfo::color` (hex 6, lowercased like run colors).
    #[test]
    fn lvl_rpr_color_surfaces_on_numbering_info() {
        let p = bullet_para(r#"<w:rPr><w:color w:val="FF0000"/></w:rPr>"#, "", "", "");
        let num = p.numbering.as_ref().expect("numbered paragraph");
        assert_eq!(num.color.as_deref(), Some("ff0000"));
        // No mark rPr anywhere ⇒ no paragraph-mark color.
        assert_eq!(p.paragraph_mark_color, None);
    }

    /// §17.9.6 + §17.3.2.41 — `w:vanish` in the level rPr hides the marker: the
    /// numbering info stays (counters, suffix) as a hidden empty label; an explicit
    /// `w:vanish w:val="0"` and a vanished paragraph mark alone do not hide it.
    #[test]
    fn lvl_rpr_vanish_hides_marker_text() {
        let hidden = bullet_para("<w:rPr><w:vanish/></w:rPr>", "", "", "");
        let hidden_num = hidden.numbering.as_ref().expect("numbering kept");
        // A tab suffix keeps the label text for its geometry (layout hides it).
        assert_eq!(hidden_num.text, "•");
        let vanish = |p: &DocParagraph| {
            p.numbering
                .as_ref()
                .unwrap()
                .font_facts
                .as_ref()
                .and_then(|facts| facts.vanish)
        };
        assert_eq!(vanish(&hidden), Some(true));
        // The flag lives in the private font facts: the public numbering object
        // gains no key of its own.
        let wire = serde_json::to_value(hidden_num).unwrap();
        assert!(wire.get("markerHidden").is_none());
        assert_eq!(vanish(&bullet_para("", "", "", "")), None);
        let off = bullet_para(r#"<w:rPr><w:vanish w:val="0"/></w:rPr>"#, "", "", "");
        assert_eq!(off.numbering.as_ref().unwrap().text, "•");
        assert_eq!(vanish(&off), None);
        let mark = bullet_para("", "", "<w:rPr><w:vanish/></w:rPr>", "");
        assert_eq!(mark.numbering.as_ref().unwrap().text, "•");
        assert_eq!(vanish(&mark), None);
    }

    /// §17.3.2.24 — the label takes the `w:position` of its level's rPr, else
    /// that of the paragraph mark.
    #[test]
    fn numbering_marker_carries_its_resolved_position() {
        let position = |level: &str, mark: &str| {
            let paragraph = bullet_para(level, "", mark, "");
            paragraph.numbering.unwrap().font_facts.unwrap().position
        };
        let raised = r#"<w:rPr><w:position w:val="12"/></w:rPr>"#;
        let unmoved = r#"<w:rPr><w:position w:val="0"/></w:rPr>"#;
        assert_eq!(position("", ""), None);
        assert_eq!(position("", raised), Some(6.0));
        assert_eq!(position(unmoved, raised), None);
        assert_eq!(position(raised, ""), Some(6.0));
    }

    /// §17.13.5.18 — `w:ins` in the paragraph mark's rPr makes the label part of
    /// that insertion; `w:del` and an untracked mark do not.
    #[test]
    fn inserted_paragraph_mark_names_the_label_inserter() {
        let inserted_by = |mark: &str| {
            let paragraph = bullet_para("", "", &format!("<w:rPr>{mark}</w:rPr>"), "");
            let facts = paragraph.numbering.unwrap().font_facts.unwrap();
            facts.inserted_by
        };
        let one = Some("One".to_string());
        assert_eq!(inserted_by(r#"<w:ins w:id="1" w:author="One"/>"#), one);
        assert_eq!(inserted_by(r#"<w:ins w:id="1"/>"#), Some(String::new()));
        assert_eq!(inserted_by(r#"<w:del w:id="1" w:author="One"/>"#), None);
        assert_eq!(inserted_by(""), None);
    }

    /// §17.9.6 + §17.3.2.41 + §17.9.28 — a hidden label with a space or nothing
    /// suffix is exactly an empty label (no text, no picture); one with a tab
    /// suffix (explicit or the default) keeps its text and picture for the
    /// suffix geometry. Numbering object, suffix and font facts always stay.
    #[test]
    fn hidden_label_projection_follows_the_suffix() {
        const R: &str =
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        const V: &str = "xmlns:v=\"urn:schemas-microsoft-com:vml\"";
        let media: HashMap<String, String> =
            [("rId1".to_string(), "word/media/image1.gif".to_string())]
                .into_iter()
                .collect();
        let project = |suff: &str, vanish: bool, picture: bool| {
            let numbering = format!(
                r#"<w:numbering{NS} {R} {V}>
                  <w:numPicBullet w:numPicBulletId="0"><w:pict>
                    <v:shape id="x" style="width:9pt;height:9pt"><v:imagedata r:id="rId1"/></v:shape>
                  </w:pict></w:numPicBullet>
                  <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">
                    <w:start w:val="1"/><w:numFmt w:val="bullet"/>{suff}<w:lvlText w:val="•"/>
                    {pic}{rpr}
                  </w:lvl></w:abstractNum>
                  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
                </w:numbering>"#,
                pic = if picture {
                    r#"<w:lvlPicBulletId w:val="0"/>"#
                } else {
                    ""
                },
                rpr = if vanish {
                    "<w:rPr><w:vanish/></w:rPr>"
                } else {
                    ""
                },
            );
            let body_xml = format!(
                r#"<w:document{NS}><w:body><w:p><w:pPr>
                  <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
                </w:pPr><w:r><w:t>item</w:t></w:r></w:p></w:body></w:document>"#
            );
            let doc = roxmltree::Document::parse(&body_xml).unwrap();
            let body = doc
                .root_element()
                .descendants()
                .find(|n| n.tag_name().name() == "body")
                .unwrap();
            let mut num_map = NumberingMap::parse(&numbering, &media);
            parse_body_elements(
                body,
                &StyleMap::parse(""),
                &mut num_map,
                &HashMap::new(),
                &ChartMap::default(),
                &HashMap::new(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .into_iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(*p),
                _ => None,
            })
            .unwrap()
            .numbering
            .unwrap()
        };
        for picture in [false, true] {
            for suff in [r#"<w:suff w:val="space"/>"#, r#"<w:suff w:val="nothing"/>"#] {
                let hidden = project(suff, true, picture);
                assert_eq!(hidden.text, "", "{suff} picture={picture}");
                assert!(
                    hidden.pic_bullet_image_path.is_none() && hidden.pic_bullet_mime_type.is_none()
                );
                assert!(
                    hidden.pic_bullet_width_pt.is_none() && hidden.pic_bullet_height_pt.is_none()
                );
                assert!(!hidden.suff.is_empty());
                assert_eq!(
                    hidden.font_facts.as_ref().and_then(|f| f.vanish),
                    Some(true)
                );
            }
            // A visible label is untouched; a tab suffix (explicit or default) keeps it.
            for (suff, vanish) in [
                ("", true),
                (r#"<w:suff w:val="tab"/>"#, true),
                (r#"<w:suff w:val="space"/>"#, false),
            ] {
                let kept = project(suff, vanish, picture);
                assert_eq!(kept.text, "•", "{suff} vanish={vanish} picture={picture}");
                assert_eq!(kept.pic_bullet_image_path.is_some(), picture);
            }
        }
    }

    /// §17.9.24 + ST_HexColorAuto (§17.18.39) — `val="auto"` names no concrete
    /// color (`color` stays `None`) but is NOT "unset": it surfaces as
    /// `color_auto` so the renderer can break the paragraph-mark fallback
    /// (§17.3.2.6 — an explicit auto overrides an inherited concrete color).
    /// An absent `<w:color>` is `None` WITHOUT `color_auto` (pure fallback).
    #[test]
    fn lvl_rpr_color_auto_and_absent_are_distinct() {
        let auto = bullet_para(
            r#"<w:rPr><w:color w:val="auto"/></w:rPr>"#,
            "",
            r#"<w:rPr><w:color w:val="FF0000"/></w:rPr>"#,
            "",
        );
        let num = auto.numbering.as_ref().unwrap();
        assert_eq!(num.color, None);
        assert!(num.color_auto, "explicit auto must surface");
        // The mark color still surfaces — suppressing it is the renderer's job.
        assert_eq!(auto.paragraph_mark_color.as_deref(), Some("ff0000"));

        let absent = bullet_para("", "", "", "");
        let num = absent.numbering.as_ref().unwrap();
        assert_eq!(num.color, None);
        assert!(!num.color_auto, "absent w:color is not auto");
    }

    /// §17.3.1.29 — the paragraph mark's DIRECT `pPr/rPr` color surfaces as
    /// `paragraph_mark_color` (the acceptance shape: mark rPr FF0000, level rPr
    /// without color ⇒ Word draws the bullet red). The content run's own color
    /// must NOT leak into either field (§17.9.24: marker formatting is separate
    /// from the paragraph's runs).
    #[test]
    fn paragraph_mark_direct_color_surfaces() {
        let body_xml = format!(
            r#"<w:document{NS}><w:body>
              <w:p>
                <w:pPr>
                  <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
                  <w:rPr><w:color w:val="FF0000"/></w:rPr>
                </w:pPr>
                <w:r><w:rPr><w:color w:val="00B050"/></w:rPr><w:t>item</w:t></w:r>
              </w:p>
            </w:body></w:document>"#
        );
        let doc = roxmltree::Document::parse(&body_xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::parse(&numbering_xml(""), &HashMap::new());
        let p = parse_body_elements(
            body,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .into_iter()
        .find_map(|e| match e {
            BodyElement::Paragraph(p) => Some(p),
            _ => None,
        })
        .unwrap();
        assert_eq!(p.paragraph_mark_color.as_deref(), Some("ff0000"));
        // Level rPr has no color ⇒ the lvl field stays None (the renderer falls
        // back to the mark color).
        assert_eq!(p.numbering.as_ref().unwrap().color, None);
    }

    /// Both sources present: each field carries its own value — precedence
    /// (lvl over mark) is the renderer's job.
    #[test]
    fn lvl_and_mark_colors_surface_independently() {
        let p = bullet_para(
            r#"<w:rPr><w:color w:val="00B050"/></w:rPr>"#,
            "",
            r#"<w:rPr><w:color w:val="FF0000"/></w:rPr>"#,
            "",
        );
        assert_eq!(
            p.numbering.as_ref().unwrap().color.as_deref(),
            Some("00b050")
        );
        assert_eq!(p.paragraph_mark_color.as_deref(), Some("ff0000"));
    }

    /// §17.3.1.29 resolves through the SAME style chain as the mark's other run
    /// properties (`default_font_size` et al.): a pStyle rPr color reaches
    /// `paragraph_mark_color` without any direct pPr/rPr.
    #[test]
    fn paragraph_mark_color_resolves_through_style_chain() {
        let styles = format!(
            r#"<w:styles{NS}>
              <w:style w:type="paragraph" w:styleId="RedList">
                <w:name w:val="Red List"/>
                <w:rPr><w:color w:val="C00000"/></w:rPr>
              </w:style>
            </w:styles>"#
        );
        let p = bullet_para("", r#"<w:pStyle w:val="RedList"/>"#, "", &styles);
        assert_eq!(p.paragraph_mark_color.as_deref(), Some("c00000"));
    }

    /// An explicit `<w:color w:val="auto"/>` on the mark rPr breaks a style
    /// chain color (§17.3.2.6): the mark color surfaces as None.
    #[test]
    fn paragraph_mark_color_auto_breaks_style_color() {
        let styles = format!(
            r#"<w:styles{NS}>
              <w:style w:type="paragraph" w:styleId="RedList">
                <w:name w:val="Red List"/>
                <w:rPr><w:color w:val="C00000"/></w:rPr>
              </w:style>
            </w:styles>"#
        );
        let p = bullet_para(
            "",
            r#"<w:pStyle w:val="RedList"/>"#,
            r#"<w:rPr><w:color w:val="auto"/></w:rPr>"#,
            &styles,
        );
        assert_eq!(p.paragraph_mark_color, None);
    }
}

// ===== ECMA-376 §17.9.23: <w:lvl><w:pStyle> paragraph-style ↔ level association =====
//
// End-to-end (zip → parse_from_bytes) tests for the lvl/pStyle BACKLINK: an
// abstractNum level names a paragraph style, and paragraphs of that style must
// use THAT level — even when the style's own numPr carries no <w:ilvl> (the
// authoring Word's "Define Multilevel List → Link level to style" UI emits,
// e.g. sample-28's CustomHeading1/2/3 → abstractNum 67 levels 0/1/2).
#[cfg(test)]
mod lvl_pstyle_backlink_tests {
    use super::*;
    use crate::types::BodyElement;
    use crate::xml_util::W_NS;

    /// Build a docx zip carrying document + styles + numbering parts. The rels
    /// part is empty: the production parser falls back to `word/styles.xml` /
    /// `word/numbering.xml` when the relationships omit them, so this exercises
    /// the REAL `parse` wiring (StyleMap + NumberingMap construction order and
    /// any cross-map resolution), not a test-local reimplementation.
    fn build_docx_with_parts(body_inner: &str, styles_xml: &str, numbering_xml: &str) -> Vec<u8> {
        use std::io::Write;
        use zip::write::SimpleFileOptions;
        let document = format!(
            r#"<w:document xmlns:w="{ns}"><w:body>{body_inner}</w:body></w:document>"#,
            ns = W_NS,
        );
        let rels_xml = r#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#;
        let mut buf = Vec::new();
        {
            let mut zw = zip::ZipWriter::new(std::io::Cursor::new(&mut buf));
            crate::parser::write_test_content_types(&mut zw);
            let opts = SimpleFileOptions::default();
            zw.start_file("word/document.xml", opts).unwrap();
            zw.write_all(document.as_bytes()).unwrap();
            zw.start_file("word/_rels/document.xml.rels", opts).unwrap();
            zw.write_all(rels_xml.as_bytes()).unwrap();
            zw.start_file("word/styles.xml", opts).unwrap();
            zw.write_all(styles_xml.as_bytes()).unwrap();
            zw.start_file("word/numbering.xml", opts).unwrap();
            zw.write_all(numbering_xml.as_bytes()).unwrap();
            zw.finish().unwrap();
        }
        buf
    }

    /// §17.3.1.16: hanging admission needs the resolved paragraph fact, including
    /// inherited off and a direct re-enable. Only false is serialized.
    #[test]
    fn paragraph_kinsoku_cascade_is_retained_for_hanging_admission() {
        let styles = format!(
            r#"<w:styles xmlns:w="{W_NS}">
              <w:style w:type="paragraph" w:styleId="Off"><w:pPr><w:kinsoku w:val="0"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Off"/></w:style>
            </w:styles>"#
        );
        let bytes = build_docx_with_parts(
            r#"<w:p><w:pPr><w:pStyle w:val="Child"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>
               <w:p><w:pPr><w:pStyle w:val="Child"/><w:kinsoku/></w:pPr><w:r><w:t>b</w:t></w:r></w:p>
               <w:p><w:pPr><w:kinsoku w:val="0"/></w:pPr><w:r><w:t>c</w:t></w:r></w:p>
               <w:p><w:r><w:t>d</w:t></w:r></w:p>"#,
            &styles,
            "",
        );
        let document = parse_from_bytes(&bytes).expect("synthetic paragraph styles parse");
        let values: Vec<serde_json::Value> = document
            .body
            .iter()
            .filter_map(|element| match element {
                BodyElement::Paragraph(paragraph) => {
                    Some(serde_json::to_value(paragraph).unwrap()["kinsoku"].clone())
                }
                _ => None,
            })
            .collect();
        assert_eq!(
            values,
            vec![
                false.into(),
                serde_json::Value::Null,
                false.into(),
                serde_json::Value::Null,
            ]
        );
    }

    /// Parse and collect every body paragraph's resolved (level, marker text).
    fn heading_markers(data: &[u8]) -> Vec<(u32, String)> {
        let doc = parse_from_bytes(data).expect("synthetic docx parses");
        doc.body
            .iter()
            .filter_map(|e| match e {
                BodyElement::Paragraph(p) => {
                    let n = p.numbering.as_ref().expect("heading is numbered");
                    Some((n.level, n.text.clone()))
                }
                _ => None,
            })
            .collect()
    }

    /// sample-28's authoring shape: the heading styles carry ONLY
    /// `<w:numPr><w:numId/></w:numPr>` (no <w:ilvl>), and the level ↔ style
    /// association lives in the abstractNum's `<w:lvl><w:pStyle>` (§17.9.23).
    fn styles_numid_only() -> String {
        format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="19"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="H2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="19"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="H3"><w:name w:val="heading 3"/><w:basedOn w:val="H2"/></w:style>
            </w:styles>"#,
            ns = W_NS
        )
    }

    /// abstractNum 67 shape (sample-28): every level backlinks its style via
    /// `<w:pStyle>` and composes ancestors with `%1.%2` (§17.9.11). H3 has NO
    /// numPr of its own anywhere — its numId arrives via basedOn=H2 and its
    /// LEVEL arrives purely from the backlink.
    fn numbering_with_backlinks() -> String {
        format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="67">
                <w:multiLevelType w:val="multilevel"/>
                <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H1"/><w:lvlText w:val="%1"/></w:lvl>
                <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H2"/><w:lvlText w:val="%1.%2"/></w:lvl>
                <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H3"/><w:lvlText w:val="%1.%2.%3"/></w:lvl>
              </w:abstractNum>
              <w:num w:numId="19"><w:abstractNumId w:val="67"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        )
    }

    /// §17.9.23 — the reported sample-28 failure: heading styles whose numPr has
    /// numId but NO ilvl must still land on their pStyle-linked levels. A
    /// regression flattens the outline to "1 / 2 / 3 / 4 / 5 / 6" (every heading
    /// advancing level 0) — exactly the user-visible "2, 3, 4" bug.
    #[test]
    fn lvl_pstyle_backlink_resolves_style_linked_levels() {
        let body = r#"
            <w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>B</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>C</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H3"/></w:pPr><w:r><w:t>D</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>E</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>F</w:t></w:r></w:p>"#;
        let data = build_docx_with_parts(body, &styles_numid_only(), &numbering_with_backlinks());
        assert_eq!(
            heading_markers(&data),
            vec![
                (0, "1".to_string()),
                (1, "1.1".to_string()),
                (1, "1.2".to_string()),
                (2, "1.2.1".to_string()),
                (0, "2".to_string()),
                (1, "2.1".to_string()),
            ],
            "styles with numId-only numPr must use their §17.9.23 pStyle-linked levels"
        );
    }

    /// §17.7.2 — a DIRECT `<w:ilvl>` on the paragraph itself (what Word writes
    /// when the user Tab-demotes a heading) is the most specific layer and wins
    /// over the style's §17.9.23 association.
    #[test]
    fn direct_ilvl_overrides_lvl_pstyle_backlink() {
        // An H1 paragraph (backlinked to level 0) demoted to level 1 directly.
        let body = r#"
            <w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H1"/><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr><w:r><w:t>B</w:t></w:r></w:p>"#;
        let data = build_docx_with_parts(body, &styles_numid_only(), &numbering_with_backlinks());
        assert_eq!(
            heading_markers(&data),
            vec![(0, "1".to_string()), (1, "1.1".to_string())],
            "a direct <w:ilvl> outranks the style's pStyle-linked level"
        );
    }

    /// §17.9.23 sentence 2: "any numbering level defined by the numPr element
    /// shall be ignored" — a style whose numPr carries a WRONG explicit ilvl
    /// still lands on its pStyle-linked level.
    #[test]
    fn style_explicit_ilvl_is_ignored_when_backlink_exists() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:pPr><w:numPr><w:numId w:val="19"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="H2"><w:name w:val="heading 2"/><w:pPr><w:numPr><w:ilvl w:val="5"/><w:numId w:val="19"/></w:numPr></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let body = r#"
            <w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>B</w:t></w:r></w:p>"#;
        let data = build_docx_with_parts(body, &styles, &numbering_with_backlinks());
        assert_eq!(
            heading_markers(&data),
            vec![(0, "1".to_string()), (1, "1.1".to_string())],
            "the style's own explicit ilvl is ignored in favor of the §17.9.23 association"
        );
    }
}

// ===== ECMA-376 §17.9.7: <w:lvlOverride> with a FULL <w:lvl> replacement =====
//
// Shares the zip-level harness style with `lvl_pstyle_backlink_tests` above —
// both exercise numbering-definition wiring through the production
// `parse_from_bytes` path.
#[cfg(test)]
mod lvl_override_full_lvl_tests {
    use super::*;
    use crate::types::BodyElement;
    use crate::xml_util::W_NS;

    fn build_docx_with_parts(body_inner: &str, numbering_xml: &str) -> Vec<u8> {
        use std::io::Write;
        use zip::write::SimpleFileOptions;
        let document = format!(
            r#"<w:document xmlns:w="{ns}"><w:body>{body_inner}</w:body></w:document>"#,
            ns = W_NS,
        );
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
            </w:styles>"#,
            ns = W_NS,
        );
        let rels_xml = r#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#;
        let mut buf = Vec::new();
        {
            let mut zw = zip::ZipWriter::new(std::io::Cursor::new(&mut buf));
            crate::parser::write_test_content_types(&mut zw);
            let opts = SimpleFileOptions::default();
            zw.start_file("word/document.xml", opts).unwrap();
            zw.write_all(document.as_bytes()).unwrap();
            zw.start_file("word/_rels/document.xml.rels", opts).unwrap();
            zw.write_all(rels_xml.as_bytes()).unwrap();
            zw.start_file("word/styles.xml", opts).unwrap();
            zw.write_all(styles.as_bytes()).unwrap();
            zw.start_file("word/numbering.xml", opts).unwrap();
            zw.write_all(numbering_xml.as_bytes()).unwrap();
            zw.finish().unwrap();
        }
        buf
    }

    fn markers(data: &[u8]) -> Vec<String> {
        let doc = parse_from_bytes(data).expect("synthetic docx parses");
        doc.body
            .iter()
            .filter_map(|e| match e {
                BodyElement::Paragraph(p) => {
                    Some(p.numbering.as_ref().expect("numbered").text.clone())
                }
                _ => None,
            })
            .collect()
    }

    fn p(ilvl: u32, num_id: u32) -> String {
        format!(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#
        )
    }

    /// §17.9.7 — "the numbering level formatting which shall be substituted":
    /// a full `<w:lvl>` inside `<w:lvlOverride>` REPLACES that level's
    /// definition (lvlText / numFmt / indents) for THAT numId only. sample-28's
    /// numId 76 overrides every level of an abstract whose lvlText are
    /// single-token ("%1." / "%2." / "%3.") with cross-level compositions
    /// ("%1." / "%1.%2." / "%1.%2.%3."); after four lvl-0 and two lvl-1 hidden
    /// primer paragraphs, Word renders the deliverables heading as "4.2.1."
    /// (sample-28 PDF p.12). Ignoring the override yields a flat "1.".
    #[test]
    fn full_lvl_override_replaces_level_definition() {
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="64">
                <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
                <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/></w:lvl>
                <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%3."/></w:lvl>
              </w:abstractNum>
              <w:num w:numId="76">
                <w:abstractNumId w:val="64"/>
                <w:lvlOverride w:ilvl="1"><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/></w:lvl></w:lvlOverride>
                <w:lvlOverride w:ilvl="2"><w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2.%3."/></w:lvl></w:lvlOverride>
              </w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        let body: String = [
            p(0, 76),
            p(0, 76),
            p(0, 76),
            p(0, 76),
            p(1, 76),
            p(1, 76),
            p(2, 76),
        ]
        .concat();
        let data = build_docx_with_parts(&body, &numbering);
        assert_eq!(
            markers(&data),
            vec!["1.", "2.", "3.", "4.", "4.1.", "4.2.", "4.2.1."],
            "a full <w:lvl> inside <w:lvlOverride> substitutes the level definition (§17.9.7)"
        );
    }

    /// §17.9.7 vs §17.9.27 — a full-lvl override WITHOUT `<w:startOverride>`
    /// substitutes FORMATTING only; it must NOT restart the abstract's shared
    /// running counter the way a startOverride does on first use.
    #[test]
    fn full_lvl_override_does_not_restart_shared_counter() {
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="1">
                <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
              </w:abstractNum>
              <w:num w:numId="5"><w:abstractNumId w:val="1"/></w:num>
              <w:num w:numId="6">
                <w:abstractNumId w:val="1"/>
                <w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="[%1]"/></w:lvl></w:lvlOverride>
              </w:num>
              <w:num w:numId="7">
                <w:abstractNumId w:val="1"/>
                <w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>
              </w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        let body: String = [p(0, 5), p(0, 5), p(0, 6), p(0, 7)].concat();
        let data = build_docx_with_parts(&body, &numbering);
        assert_eq!(
            markers(&data),
            vec!["1.", "2.", "[3]", "1."],
            "formatting-only override continues the shared count (its lvlText applies); \
             only startOverride restarts (§17.9.27)"
        );
    }
}
