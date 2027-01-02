//! Indents in character units and of numbered paragraphs.
use super::*;

thread_local! {
    /// §17.6.5 character-grid delta (charSpace / 4096 pt) of the section whose
    /// story is being parsed; `None` (no delta) outside any scope. Set by
    /// `with_character_grid_delta` around each main-body block and each
    /// section's header/footer stories; the notes, comments and separator
    /// stories parsed after the body take the final section's (a note in an
    /// earlier section with another character grid is not distinguished).
    static ACTIVE_CHARACTER_GRID_DELTA: std::cell::Cell<Option<f64>> =
        const { std::cell::Cell::new(None) };
}

/// The delta in effect, `None` outside any scope.
pub(super) fn active_character_grid_delta_pt() -> Option<f64> {
    ACTIVE_CHARACTER_GRID_DELTA.with(std::cell::Cell::get)
}

/// Run `parse` with `delta` as the active section's character-grid delta.
pub(super) fn with_character_grid_delta<R>(delta: f64, parse: impl FnOnce() -> R) -> R {
    let previous = ACTIVE_CHARACTER_GRID_DELTA.with(|active| active.replace(Some(delta)));
    let result = parse();
    ACTIVE_CHARACTER_GRID_DELTA.with(|active| active.set(previous));
    result
}

/// ECMA-376 §17.6.5: a `linesAndChars` or `snapToChars` grid widens (or
/// narrows) every character cell by charSpace / 4096 pt; other grid types
/// leave the character unit at the font size. Same conversion as the layout
/// context's grid pitch (layout-context.ts).
pub(super) fn character_grid_delta_pt(grid_type: Option<&str>, char_space: Option<f64>) -> f64 {
    match grid_type {
        Some("linesAndChars" | "snapToChars") => char_space
            .filter(|value| value.is_finite())
            .map_or(0.0, |value| value / 4096.0),
        _ => 0.0,
    }
}

pub(super) fn section_character_grid_delta_pt(sect_pr: Option<roxmltree::Node>) -> f64 {
    let grid = sect_pr.and_then(|node| child_w(node, "docGrid"));
    character_grid_delta_pt(
        grid.and_then(|node| attr_w(node, "type")).as_deref(),
        grid.and_then(|node| attr_w(node, "charSpace"))
            .and_then(|value| value.parse::<f64>().ok()),
    )
}

/// The size of a paragraph's first character: its first text run with text.
pub(super) fn first_character_font_size_pt(runs: &[DocRun]) -> Option<f64> {
    runs.iter().find_map(|run| match run {
        DocRun::Text(text) if !text.text.is_empty() => Some(text.font_size),
        _ => None,
    })
}

/// ECMA-376 §17.3.1.12 character-unit indents. The standard does not define
/// the character unit; MS-OI29500 (notes a and b on §17.3.1.12) says a
/// non-zero character indent anywhere in the style hierarchy overrides the
/// point indent of the same axis, and an authored zero only cancels the
/// character indent inherited before it (handled by the `ParaFmt` merge).
///
/// The unit is a §17.6.5 grid character cell: a font size plus the section's
/// character-grid delta (`character_grid_delta_pt`), as for the grid pitch.
/// Which font size is library evidence from the point companions Word writes
/// beside every character indent (`w:firstLine` beside `w:firstLineChars`),
/// over the private Word corpus (325 companions): the first-line and hanging
/// axes follow the size of the paragraph's first character, or of its mark
/// when it has no text (227 of 238; the mark alone 221, the Normal style 99;
/// where first character and mark differ, Word's own PDFs place the lines by
/// the first character), the start and end axes the Normal style's size (85
/// of 87, the grid's own pitch), and a start indent written with a hanging
/// indent stores `leftChars` cells plus the hanging width (the start edge of
/// the first line sits `leftChars` cells in; see the hanging case below).
/// The public specimen docx-034 confirms the grid case against Word for
/// Windows: `firstLineChars="100"` under `linesAndChars charSpace=-3426` with
/// 9pt text indents 8.16pt, and `leftChars="200"` 16.32pt.
pub(super) fn resolve_character_unit_indents(
    chars: &ParaFmt,
    (indent_left, indent_first, indent_right): (f64, f64, f64),
    first_character_size_pt: f64,
    style_map: &StyleMap,
) -> (f64, f64, f64) {
    let nonzero = |value: Option<f64>| value.filter(|v| *v != 0.0);
    let left_chars = nonzero(chars.indent_left_chars);
    let right_chars = nonzero(chars.indent_right_chars);
    let first_chars = nonzero(chars.indent_first_chars);
    if left_chars.is_none() && right_chars.is_none() && first_chars.is_none() {
        return (indent_left, indent_first, indent_right);
    }
    let delta = ACTIVE_CHARACTER_GRID_DELTA
        .with(|active| active.get())
        .unwrap_or(0.0);
    let normal_unit = || {
        style_map
            .resolve_normal_paragraph_style()
            .1
            .font_size
            .unwrap_or(DEFAULT_FONT_SIZE)
            + delta
    };
    let indent_first = first_chars.map_or(indent_first, |c| c * (first_character_size_pt + delta));
    // A hanging indent in character units also places the start edge, from
    // zero character units when no leftChars applies: Word stores w:left equal
    // to the hanging width beside every hangingChars without leftChars (121
    // companions in the private corpus), and the public specimen docx-039 (B)
    // shows Word ignoring a 31680-twip w:left next to hangingChars.
    let hanging_chars = first_chars.is_some_and(|c| c < 0.0);
    let indent_left = match left_chars {
        Some(c) => c * normal_unit() + (-indent_first).max(0.0),
        None if hanging_chars => -indent_first,
        None => indent_left,
    };
    let indent_right = right_chars.map_or(indent_right, |c| c * normal_unit());
    (indent_left, indent_first, indent_right)
}

/// The indents of a paragraph whose numbering is switched off (`numId` 0): its
/// own ones and, unless it has a `w:numPr` itself, those of the nearest style
/// that has one and of the styles based on it. What lies below is dropped, a
/// list or not (`word-list-style-indent-scope`).
pub(super) fn unnumbered_indents(
    direct: &ParaFmt,
    direct_numbering: bool,
    style_map: &StyleMap,
    style_id: Option<&str>,
) -> ParaFmt {
    let mut indents = if direct_numbering {
        ParaFmt::default()
    } else {
        style_map.resolve_list_style_indents(style_id)
    };
    apply_indents(&mut indents, direct);
    indents
}

/// The character-unit indents of a numbered paragraph: the level's
/// `w:ind` joins the cascade at the same layer as in
/// `resolve_numbered_indent_axes` (above the paragraph style for direct
/// numbering, below `list_style` for style-origin numbering), so its zero
/// cancels a style's character indent (MS-OI29500 note a on §17.3.1.12).
pub(super) fn numbered_character_indents(
    direct: &ParaFmt,
    list_style: &ParaFmt,
    lower_layers: &ParaFmt,
    level: &LevelDef,
    direct_numbering: bool,
) -> ParaFmt {
    let axis = |pick: fn(&ParaFmt) -> Option<f64>, level_value: Option<f64>| {
        if direct_numbering {
            pick(direct)
                .or(level_value)
                .or(pick(list_style))
                .or(pick(lower_layers))
        } else {
            pick(direct)
                .or(pick(list_style))
                .or(level_value)
                .or(pick(lower_layers))
        }
    };
    let mut chars = ParaFmt::default();
    chars.indent_left_chars = axis(|f| f.indent_left_chars, level.indent_left_chars);
    chars.indent_right_chars = axis(|f| f.indent_right_chars, level.indent_right_chars);
    chars.indent_first_chars = axis(|f| f.indent_first_chars, level.indent_first_chars);
    chars
}

/// Resolve the three paragraph-indent axes when a numbering level is active.
///
/// ECMA-376 §§17.7.2, 17.7.8.1 and 17.9.22 place style-origin numbering below
/// the paragraph style, but place directly selected numbering and its associated
/// level properties in the final direct-formatting layer. A direct `w:ind`
/// remains highest in both cases. `list_style` holds the indents of the style
/// that selects the list (`StyleMap::resolve_list_style_indents`); those of its
/// ancestors are part of `lower_layers`, below the level. Keeping this cascade
/// shared prevents the body paragraph and the stable text-box legacy projection
/// from drifting apart.
pub(super) fn resolve_numbered_indent_axes(
    direct: &ParaFmt,
    list_style: &ParaFmt,
    lower_layers: &ParaFmt,
    level: &LevelDef,
    direct_numbering: bool,
) -> (f64, f64, f64) {
    let level_left = level.indent_left_authored.then_some(level.indent_left);
    let level_first = level.indent_first_authored.then_some(level.indent_first);

    if direct_numbering {
        (
            direct
                .indent_left
                .or(level_left)
                .or(list_style.indent_left)
                .or(lower_layers.indent_left)
                .unwrap_or(level.indent_left),
            direct
                .indent_first
                .or(level_first)
                .or(list_style.indent_first)
                .or(lower_layers.indent_first)
                .unwrap_or(level.indent_first),
            direct
                .indent_right
                .or(level.indent_right)
                .or(list_style.indent_right)
                .or(lower_layers.indent_right)
                .unwrap_or(0.0),
        )
    } else {
        (
            direct
                .indent_left
                .or(list_style.indent_left)
                .or(level_left)
                .or(lower_layers.indent_left)
                .unwrap_or(level.indent_left),
            direct
                .indent_first
                .or(list_style.indent_first)
                .or(level_first)
                .or(lower_layers.indent_first)
                .unwrap_or(level.indent_first),
            direct
                .indent_right
                .or(list_style.indent_right)
                .or(level.indent_right)
                .or(lower_layers.indent_right)
                .unwrap_or(0.0),
        )
    }
}

#[cfg(test)]
mod character_unit_indent_tests {
    use std::io::{Cursor, Write};

    use super::*;
    use zip::write::SimpleFileOptions;

    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// Normal is 10pt; the "Big" paragraph style is 14pt.
    fn build(body: &str, header_body: &str) -> Vec<u8> {
        let document = format!(
            r#"<w:document xmlns:w="{W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}</w:body></w:document>"#
        );
        let styles = format!(
            r#"<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults>
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="Big"><w:name w:val="Big"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="28"/></w:rPr></w:style>
              <w:style w:type="paragraph" w:styleId="Indented"><w:name w:val="Indented"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:firstLineChars="200" w:leftChars="100"/></w:pPr></w:style>
            </w:styles>"#
        );
        let header = format!(r#"<w:hdr xmlns:w="{W}">{header_body}</w:hdr>"#);
        let numbering = format!(
            r#"<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:leftChars="0" w:left="420" w:hanging="420"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>"#
        );
        let relationships = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
          <Relationship Id="rHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
          <Relationship Id="rNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
        </Relationships>"#;
        let mut bytes = Vec::new();
        {
            let mut archive = zip::ZipWriter::new(Cursor::new(&mut bytes));
            write_test_content_types(&mut archive);
            for (path, content) in [
                ("word/document.xml", document.as_str()),
                ("word/styles.xml", styles.as_str()),
                ("word/header1.xml", header.as_str()),
                ("word/numbering.xml", numbering.as_str()),
                ("word/_rels/document.xml.rels", relationships),
            ] {
                archive
                    .start_file(path, SimpleFileOptions::default())
                    .unwrap();
                archive.write_all(content.as_bytes()).unwrap();
            }
            archive.finish().unwrap();
        }
        bytes
    }

    /// Both parsers (the whole-part one and the streamed cursor) must agree.
    fn parse_both(body: &str, header_body: &str) -> Vec<Document> {
        let data = build(body, header_body);
        [
            parse as fn(&mut Zip) -> Result<Document, String>,
            parse_streamed,
        ]
        .into_iter()
        .map(|parser| {
            let mut zip = open_zip(data.clone()).expect("test package opens");
            zip.run_operation("character-unit-indents", parser)
                .expect("parses")
        })
        .collect()
    }

    fn indents(document: &Document) -> Vec<(f64, f64, f64)> {
        document
            .body
            .iter()
            .filter_map(|element| match element {
                BodyElement::Paragraph(p) => Some((p.indent_left, p.indent_first, p.indent_right)),
                _ => None,
            })
            .collect()
    }

    fn close(actual: (f64, f64, f64), expected: (f64, f64, f64)) {
        let ok = (actual.0 - expected.0).abs() < 1e-9
            && (actual.1 - expected.1).abs() < 1e-9
            && (actual.2 - expected.2).abs() < 1e-9;
        assert!(ok, "indents {actual:?}, expected {expected:?}");
    }

    const GRID: &str =
        r#"<w:docGrid w:type="linesAndChars" w:linePitch="286" w:charSpace="-3426"/>"#;

    #[test]
    fn first_line_and_hanging_cells_follow_the_first_character_plus_the_grid_delta() {
        let delta = -3426.0 / 4096.0;
        for document in parse_both(
            &format!(
                r#"<w:p><w:pPr><w:ind w:firstLineChars="100"/><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>a</w:t></w:r></w:p>
                <w:p><w:pPr><w:pStyle w:val="Big"/><w:ind w:hangingChars="50" w:firstLineChars="300"/></w:pPr></w:p>
                <w:sectPr>{GRID}</w:sectPr>"#
            ),
            "",
        ) {
            let got = indents(&document);
            // The 9pt first character, not the 12pt mark.
            close(got[0], (0.0, 9.0 + delta, 0.0));
            // An empty paragraph: its mark (the Big style's 14pt).
            // hangingChars wins over firstLineChars and places the start edge.
            close(got[1], (0.5 * (14.0 + delta), -0.5 * (14.0 + delta), 0.0));
        }
    }

    #[test]
    fn start_and_end_cells_follow_the_normal_size_and_a_start_indent_holds_the_hanging_width() {
        for document in parse_both(
            r#"<w:p><w:pPr><w:pStyle w:val="Big"/><w:ind w:leftChars="200" w:rightChars="150"/></w:pPr></w:p>
            <w:p><w:pPr><w:pStyle w:val="Big"/><w:ind w:startChars="100" w:hangingChars="100" w:left="999" w:hanging="999"/></w:pPr></w:p>
            <w:p><w:pPr><w:ind w:leftChars="100" w:hanging="360"/></w:pPr></w:p>
            <w:sectPr/>"#,
            "",
        ) {
            let got = indents(&document);
            close(got[0], (20.0, 0.0, 15.0));
            close(got[1], (10.0 + 14.0, -14.0, 0.0));
            close(got[2], (10.0 + 18.0, -18.0, 0.0));
        }
    }

    #[test]
    fn a_zero_character_indent_cancels_the_inherited_one_and_a_nonzero_one_beats_points() {
        for document in parse_both(
            r#"<w:p><w:pPr><w:pStyle w:val="Indented"/><w:ind w:left="720" w:firstLine="0"/></w:pPr></w:p>
            <w:p><w:pPr><w:pStyle w:val="Indented"/><w:ind w:leftChars="0" w:left="720" w:firstLineChars="0" w:firstLine="240"/></w:pPr></w:p>
            <w:p><w:pPr><w:ind w:leftChars="0" w:left="360"/></w:pPr></w:p>
            <w:sectPr/>"#,
            "",
        ) {
            let got = indents(&document);
            // MS-OI29500 note b: the style's character indents beat the direct points.
            close(got[0], (10.0, 20.0, 0.0));
            // Note a: an authored zero cancels them, and the points apply.
            close(got[1], (36.0, 12.0, 0.0));
            close(got[2], (18.0, 0.0, 0.0));
        }
    }

    #[test]
    fn each_section_and_its_header_use_their_own_character_grid() {
        let delta = -3426.0 / 4096.0;
        for document in parse_both(
            &format!(
                r#"<w:p><w:pPr><w:ind w:firstLineChars="100"/></w:pPr></w:p>
                <w:p><w:pPr><w:ind w:firstLineChars="100"/><w:sectPr><w:headerReference w:type="default" r:id="rHeader"/>{GRID}</w:sectPr></w:pPr></w:p>
                <w:tbl><w:tr><w:tc><w:p><w:pPr><w:ind w:firstLineChars="100"/></w:pPr></w:p></w:tc></w:tr></w:tbl>
                <w:p><w:pPr><w:ind w:firstLineChars="100"/></w:pPr></w:p>
                <w:sectPr><w:docGrid w:type="lines" w:linePitch="360" w:charSpace="4096"/></w:sectPr>"#
            ),
            r#"<w:p><w:pPr><w:ind w:firstLineChars="100"/></w:pPr></w:p>"#,
        ) {
            let got = indents(&document);
            close(got[0], (0.0, 10.0 + delta, 0.0));
            close(got[1], (0.0, 10.0 + delta, 0.0));
            // A lines grid has no character cells: charSpace does not apply.
            close(got[2], (0.0, 10.0, 0.0));
            let cell = document.body.iter().find_map(|element| match element {
                BodyElement::Table(table) => match &table.rows[0].cells[0].content[0] {
                    CellElement::Paragraph(p) => Some(p.indent_first),
                    _ => None,
                },
                _ => None,
            });
            assert_eq!(cell, Some(10.0), "a table in the last section");
            let section_break = document.body.iter().find_map(|element| match element {
                BodyElement::SectionBreak { headers, .. } => headers.default.as_ref(),
                _ => None,
            });
            let header = section_break.expect("first section header");
            let BodyElement::Paragraph(p) = &header.body[0] else {
                panic!("header paragraph")
            };
            assert!(
                (p.indent_first - (10.0 + delta)).abs() < 1e-9,
                "{}",
                p.indent_first
            );
        }
    }

    /// The sections of a document share the parse of a header (§17.10.1), but
    /// each has its own grid and goes on with the numbers of the one before.
    #[test]
    fn a_header_that_sections_share_keeps_the_grid_and_the_numbers_of_each() {
        let delta = -3426.0 / 4096.0;
        let section = |grid: &str| {
            format!(
                r#"<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rHeader"/>{grid}</w:sectPr></w:pPr></w:p>"#
            )
        };
        let plain = r#"<w:p><w:pPr><w:ind w:firstLineChars="100"/></w:pPr></w:p>"#;
        let numbered = r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:p>"#;
        let body = format!(
            "{}{}{}<w:sectPr/>",
            section(GRID),
            section(GRID),
            section("")
        );
        for (header, numbers) in [
            (plain.to_string(), ["", "", "", ""]),
            (format!("{plain}{numbered}"), ["1.", "2.", "3.", "4."]),
        ] {
            for document in parse_both(&body, &header) {
                let headers = document
                    .body
                    .iter()
                    .filter_map(|element| match element {
                        BodyElement::SectionBreak { headers, .. } => headers.default.as_ref(),
                        _ => None,
                    })
                    .chain(document.headers.default.as_ref());
                let got: Vec<_> = headers
                    .map(|header| {
                        let paragraphs: Vec<_> = header
                            .body
                            .iter()
                            .filter_map(|element| match element {
                                BodyElement::Paragraph(p) => Some(p),
                                _ => None,
                            })
                            .collect();
                        let number = paragraphs
                            .get(1)
                            .and_then(|p| p.numbering.as_ref())
                            .map_or("", |numbering| numbering.text.as_str());
                        (paragraphs[0].indent_first, number.to_string())
                    })
                    .collect();
                let indents = [10.0 + delta, 10.0 + delta, 10.0, 10.0];
                assert_eq!(got.len(), 4);
                for (index, (indent, number)) in got.iter().enumerate() {
                    assert!((indent - indents[index]).abs() < 1e-9, "{got:?}");
                    assert_eq!(number, numbers[index]);
                }
            }
        }
    }

    #[test]
    fn a_hanging_in_character_units_places_the_start_edge_without_left_chars() {
        for document in parse_both(
            r#"<w:p><w:pPr><w:ind w:left="31680" w:hangingChars="400" w:firstLine="31680"/></w:pPr></w:p>
            <w:p><w:pPr><w:ind w:leftChars="100" w:left="31680" w:hangingChars="1100" w:firstLine="31680"/></w:pPr></w:p>
            <w:p><w:pPr><w:ind w:left="720" w:firstLineChars="100"/></w:pPr></w:p>
            <w:sectPr/>"#,
            "",
        ) {
            let got = indents(&document);
            close(got[0], (40.0, -40.0, 0.0));
            close(got[1], (10.0 + 110.0, -110.0, 0.0));
            // A first-line (not hanging) character indent leaves w:left alone.
            close(got[2], (36.0, 10.0, 0.0));
        }
    }

    #[test]
    fn a_numbering_level_cancels_the_style_character_indent_at_its_layer() {
        for document in parse_both(
            r#"<w:p><w:pPr><w:pStyle w:val="Indented"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>
            <w:sectPr/>"#,
            "",
        ) {
            // Direct numbering: the level (leftChars 0, left 21pt, hanging
            // 21pt) is above the style's leftChars 100 / firstLineChars 200
            // on the start axis; the style's first-line characters still
            // beat the level's point hanging (MS-OI29500 note b).
            let got = indents(&document);
            close(got[0], (21.0, 20.0, 0.0));
        }
    }
}
