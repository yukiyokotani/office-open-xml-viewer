//! Document settings (`word/settings.xml`, ECMA-376 §17.15).
use super::*;

/// ECMA-376 §17.10.1 `<w:evenAndOddHeaders/>` — a document-wide
/// (settings.xml) ST_OnOff toggle. When on, even-numbered pages use the
/// section's `even` header/footer reference instead of the default; when absent
/// (the common case) it is off and every page uses the default. Surfaced onto
/// `SectionProps.even_and_odd_headers`, which the renderer's `pickHeaderFooter`
/// already consumes for the even-page branch.
pub(super) fn parse_even_and_odd_headers(settings_xml: &str) -> bool {
    let Ok(doc) = parse_guarded(settings_xml) else {
        return false;
    };
    bool_prop(doc.root_element(), "evenAndOddHeaders").unwrap_or(false)
}

/// `w15:docId`, not the older `w14:docId` of the same local name.
pub(super) fn parse_doc_id(settings: roxmltree::Node) -> Option<String> {
    settings
        .children()
        .find(|node| node.has_tag_name((W15_NS, "docId")))?
        .attribute((W15_NS, "val"))
        .map(str::to_string)
}

pub(super) fn parse_page_layout_settings(
    settings_xml: &str,
) -> Option<crate::types::PageLayoutSettingsWire> {
    let doc = parse_guarded(settings_xml).ok()?;
    let root = doc.root_element();
    let result = crate::types::PageLayoutSettingsWire {
        mirror_margins: bool_prop(root, "mirrorMargins"),
        gutter_at_top: bool_prop(root, "gutterAtTop"),
        book_fold_printing: bool_prop(root, "bookFoldPrinting"),
        book_fold_rev_printing: bool_prop(root, "bookFoldRevPrinting"),
        print_two_on_one: bool_prop(root, "printTwoOnOne"),
    };
    if result.mirror_margins.is_none()
        && result.gutter_at_top.is_none()
        && result.book_fold_printing.is_none()
        && result.book_fold_rev_printing.is_none()
        && result.print_two_on_one.is_none()
    {
        None
    } else {
        Some(result)
    }
}

pub(super) fn parse_note_layout_settings(
    settings_xml: &str,
) -> (
    Option<crate::types::NoteLayoutSettingsWire>,
    SpecialNoteReferences,
) {
    let Ok(doc) = parse_guarded(settings_xml) else {
        return (None, SpecialNoteReferences::default());
    };
    let root = doc.root_element();
    let references = |properties: &str, element: &str| {
        child_w(root, properties)
            .into_iter()
            .flat_map(|node| node.children())
            .filter(|node| {
                node.is_element()
                    && is_w_ns(node.tag_name().namespace())
                    && node.tag_name().name() == element
            })
            .filter_map(|node| attr_w(node, "id").and_then(|value| note_id_value(&value)))
            .collect()
    };
    let special_references = SpecialNoteReferences {
        footnotes: references("footnotePr", "footnote"),
        endnotes: references("endnotePr", "endnote"),
    };
    let value = |properties: &str, name: &str| {
        child_w(root, properties)
            .and_then(|node| child_w(node, name))
            .and_then(|node| attr_w(node, "val"))
    };
    // word-section-note-numbering: the document-wide numFmt, numStart and
    // numRestart of settings.xml do not number notes; each section's own
    // footnotePr/endnotePr (or the defaults) does. They are not retained.
    let result = crate::types::NoteLayoutSettingsWire {
        // word-footnote-beneath-text: a document-wide footnote position in
        // settings.xml places no footnote; only a section's own does.
        footnote_position: None,
        endnote_position: value("endnotePr", "pos"),
        footnote_number_format: None,
        footnote_number_start: None,
        endnote_number_format: None,
        endnote_number_start: None,
        footnote_number_restart: None,
        endnote_number_restart: None,
        footnote_number_custom_format: None,
        endnote_number_custom_format: None,
        section_note_numbering: Vec::new(),
        footnote_separator: None,
        endnote_separator: None,
        endnote_continuation_separator: None,
        footnote_continuation_separator: None,
        note_shape_host_paragraph: None,
        note_shapes: Vec::new(),
        footnote_continuation_uses_separator: false,
        footnote_separator_story: None,
        footnote_continuation_separator_story: None,
        endnote_separator_story: None,
        endnote_continuation_separator_story: None,
        footnote_continuation_notice_story: None,
        reserved_separators: None,
    };
    if result.footnote_position.is_none()
        && result.endnote_position.is_none()
        && result.footnote_number_format.is_none()
        && result.footnote_number_start.is_none()
        && result.endnote_number_format.is_none()
        && result.endnote_number_start.is_none()
        && result.footnote_number_restart.is_none()
        && result.endnote_number_restart.is_none()
    {
        (None, special_references)
    } else {
        (Some(result), special_references)
    }
}

/// Parse the typography settings the renderer needs from `word/settings.xml`.
///
/// - §17.15.1.58 `w:kinsoku` — East-Asian line-breaking toggle (ST_OnOff;
///   absence means ON, which the renderer assumes, so we only surface an
///   explicit `Some(false)`/`Some(true)`).
/// - §17.15.1.59 `w:noLineBreaksBefore` / §17.15.1.58 `w:noLineBreaksAfter` —
///   custom 行頭/行末禁則 character sets. Each element keeps its own `w:lang`
///   and `w:val` (`kinsoku_custom_tables`); the renderer applies the one for
///   the document's East Asian language (`w:val` "specifies the set of
///   characters", so it REPLACES that language's default set). The
///   concatenated `w:val` strings stay in `no_line_breaks_before/after`.
///
/// Returns `None` when none of these elements are present, so the renderer
/// falls back to its built-in Japanese defaults with kinsoku ON.
pub(super) fn parse_document_settings(
    settings_xml: &str,
) -> Option<crate::types::DocumentSettings> {
    let doc = parse_guarded(settings_xml).ok()?;
    let root = doc.root_element();

    let kinsoku = bool_prop(root, "kinsoku");

    let collect = |tag: &str| -> Option<Vec<crate::types::KinsokuCustomTable>> {
        let tables: Vec<_> = root
            .children()
            .filter(|n| n.is_element() && n.tag_name().name() == tag)
            .map(|node| crate::types::KinsokuCustomTable {
                lang: attr_w(node, "lang").map(|lang| lang.to_string()),
                val: attr_w(node, "val")
                    .map(|val| val.to_string())
                    .unwrap_or_default(),
            })
            .collect();
        (!tables.is_empty()).then_some(tables)
    };
    let tables_before = collect("noLineBreaksBefore");
    let tables_after = collect("noLineBreaksAfter");
    let concatenated = |tables: &Option<Vec<crate::types::KinsokuCustomTable>>| {
        tables.as_ref().map(|tables| {
            tables
                .iter()
                .map(|table| table.val.as_str())
                .collect::<String>()
        })
    };
    let no_line_breaks_before = concatenated(&tables_before);
    let no_line_breaks_after = concatenated(&tables_after);
    let kinsoku_custom_tables = (tables_before.is_some() || tables_after.is_some()).then_some(
        crate::types::KinsokuCustomTables {
            no_line_breaks_before: tables_before,
            no_line_breaks_after: tables_after,
        },
    );

    // ECMA-376 §17.15.1.25 `<w:defaultTabStop w:val="…"/>` — the spacing
    // (twips) between automatic tab stops, a direct child of the settings root.
    // twips_to_pt converts to points; absence is surfaced as None so the
    // renderer falls back to the spec default of 720 twips (36pt).
    let default_tab_stop = root
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "defaultTabStop")
        .and_then(|n| attr_w(n, "val"))
        .map(|s| twips_to_pt(&s));

    // ECMA-376 §17.15.1.18 `<w:characterSpacingControl>` — document-wide
    // East Asian punctuation / character-spacing mode.
    let character_spacing_control = root
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "characterSpacingControl")
        .and_then(|n| attr_w(n, "val").map(|s| s.to_string()));

    // ECMA-376 §17.15.3.1 compatibility settings live under `<w:compat>`.
    let compat = root
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "compat");
    let compat_bool = |name: &str| -> Option<bool> { bool_prop(compat?, name) };
    let line_wrap_like_word6 = compat_bool("lineWrapLikeWord6");
    // ECMA-376 Part 4 §14.8.3.20: preserve absence and explicit false;
    // paragraph/page placement consumes the flag after canonical projection.
    let footnote_layout_like_ww8 = compat_bool("footnoteLayoutLikeWW8");
    let do_not_use_html_paragraph_auto_spacing = compat_bool("doNotUseHTMLParagraphAutoSpacing");
    // [MS-DOCX] §2.3.3: Office stores this as a named `compatSetting`, not a
    // direct `w:compat` boolean. The setting is off when absent.
    let word_compat_setting = |name: &str| -> Option<String> {
        compat
            .filter(|node| node.tag_name().namespace() == root.tag_name().namespace())
            .and_then(|compat| {
                compat.children().find(|node| {
                    node.is_element()
                        && node.tag_name().name() == "compatSetting"
                        && node.tag_name().namespace() == root.tag_name().namespace()
                        && attr_w(*node, "name").as_deref() == Some(name)
                        && attr_w(*node, "uri").as_deref()
                            == Some("http://schemas.microsoft.com/office/word")
                })
            })
            .and_then(|node| attr_w(node, "val"))
    };
    let enable_open_type_features =
        word_compat_setting("enableOpenTypeFeatures").and_then(|value| parse_on_off(&value));
    // [MS-DOCX] `compatibilityMode` names the Word version whose layout rules
    // apply. Absence is surfaced as None; the renderer owns that default.
    let compatibility_mode =
        word_compat_setting("compatibilityMode").and_then(|value| value.trim().parse::<u32>().ok());
    let use_fe_layout = compat_bool("useFELayout");
    let balance_single_byte_double_byte_width = compat_bool("balanceSingleByteDoubleByteWidth");
    let adjust_line_height_in_table = compat_bool("adjustLineHeightInTable");
    let ul_trail_space = compat_bool("ulTrailSpace");
    let do_not_expand_shift_return = compat_bool("doNotExpandShiftReturn");
    // Part4 §14.8.3.12 / independent Part1 AnnexL.1.16.2 legacy name:
    // preserve explicit true/false, not
    // inferred compatibility-mode defaults. Layout may exclude either true
    // from its separately observed legacy false-flag numbering scope.
    let do_not_suppress_indentation = compat_bool("doNotSuppressIndentation");
    let ww11_indent_rules = compat_bool("ww11IndentRules");
    let do_not_use_indent_as_numbering_tab_stop = compat_bool("doNotUseIndentAsNumberingTabStop");
    let no_tab_hang_ind = compat_bool("noTabHangInd");
    let split_pg_break_and_para_mark = compat_bool("splitPgBreakAndParaMark");
    let wp_justification = compat_bool("wpJustification") == Some(true);
    let no_leading = compat_bool("noLeading") == Some(true);

    // ECMA-376 §22.1.2.30 `m:mathPr/m:defJc@m:val` — document-wide default math
    // justification (math namespace, bare `val` fallback).
    let math_def_jc = root
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "mathPr")
        .and_then(|mp| {
            mp.children()
                .find(|n| n.is_element() && n.tag_name().name() == "defJc")
        })
        .and_then(|jc| {
            attr_ns(&jc, math::TRANSITIONAL, math::STRICT, "val").map(|s| s.to_string())
        });

    if kinsoku.is_none()
        && no_line_breaks_before.is_none()
        && no_line_breaks_after.is_none()
        && math_def_jc.is_none()
        && default_tab_stop.is_none()
        && character_spacing_control.is_none()
        && line_wrap_like_word6.is_none()
        && footnote_layout_like_ww8.is_none()
        && do_not_use_html_paragraph_auto_spacing.is_none()
        && enable_open_type_features.is_none()
        && use_fe_layout.is_none()
        && balance_single_byte_double_byte_width.is_none()
        && split_pg_break_and_para_mark.is_none()
        && adjust_line_height_in_table.is_none()
        && ul_trail_space.is_none()
        && do_not_expand_shift_return.is_none()
        && do_not_suppress_indentation.is_none()
        && ww11_indent_rules.is_none()
        && do_not_use_indent_as_numbering_tab_stop.is_none()
        && no_tab_hang_ind.is_none()
        && !wp_justification
        && !no_leading
        && compatibility_mode.is_none()
    {
        return None;
    }
    Some(crate::types::DocumentSettings {
        kinsoku,
        no_line_breaks_before,
        no_line_breaks_after,
        kinsoku_custom_tables,
        east_asia_language: None,
        math_def_jc,
        default_tab_stop,
        character_spacing_control,
        line_wrap_like_word6,
        footnote_layout_like_ww8,
        do_not_use_html_paragraph_auto_spacing,
        enable_open_type_features,
        use_fe_layout,
        balance_single_byte_double_byte_width,
        adjust_line_height_in_table,
        ul_trail_space,
        do_not_expand_shift_return,
        do_not_suppress_indentation,
        ww11_indent_rules,
        do_not_use_indent_as_numbering_tab_stop,
        no_tab_hang_ind,
        split_pg_break_and_para_mark,
        compatibility_mode,
        footnote_column_bands: false,
        whole_header_footer_stories: false,
        physical_section_parity: false,
        plain_font_line_boxes: false,
        libre_office_line_boxes: false,
        libre_office_ms_word_grid_metrics: false,
        libre_office_no_external_leading: false,
        plain_table_row_pagination: false,
        page_tables_pass_margin: false,
        east_asian_default_font: false,
        wp_justification,
        no_leading,
    })
}

/// ECMA-376 Part 4 §14.8.3.2 w:allowSpaceOfSameStyleInTable: contextualSpacing
/// "shall always be ignored for paragraphs in table cells". Word does so before
/// compatibility mode 15 and ignores the setting in that mode: Windows Word
/// exports of one document with and without it in the modes 11, 14 and 15 and
/// without a mode. A paragraph outside the table keeps its contextualSpacing
/// also towards the table.
pub(super) fn keeps_space_of_same_style_in_tables(
    settings: roxmltree::Node,
    parsed: Option<&crate::types::DocumentSettings>,
) -> bool {
    let mode = parsed.and_then(|settings| settings.compatibility_mode);
    let setting = child_w(settings, "compat")
        .and_then(|compat| bool_prop(compat, "allowSpaceOfSameStyleInTable"));
    setting == Some(true) && mode.is_none_or(|mode| mode < 15)
}

/// The style of a paragraph that names none: the document's default paragraph
/// style (w:default="1") rather than the literal "Normal" — international
/// templates often use locale-specific IDs ("a", "標準", etc.) for it, and
/// contextualSpacing needs a stable ID to group adjacent paragraphs.
pub(super) fn default_paragraph_style_id(style_map: &StyleMap) -> String {
    style_map
        .default_para_style_id()
        .unwrap_or("Normal")
        .to_string()
}

#[cfg(test)]
mod page_layout_settings_tests {
    use super::*;
    use ooxml_common::ns::wordprocessingml;

    /// §17.11.4/.5/.11/.12 numbering facts: numFmt (with a custom pattern,
    /// also inside mc:AlternateContent), numStart and numRestart.
    #[test]
    fn note_numbering_reads_format_pattern_start_and_restart() {
        let xml = r#"<w:root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
          <w:footnotePr><mc:AlternateContent><mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="001, 002, 003, ..."/></mc:Choice><mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>
            <w:numStart w:val="3"/><w:numRestart w:val="eachPage"/></w:footnotePr>
          <w:endnotePr><w:numFmt w:val="upperLetter"/><w:numRestart w:val="eachSect"/></w:endnotePr>
          <w:sectPr/></w:root>"#;
        let doc = roxmltree::Document::parse(xml).expect("fixture");
        let root = doc.root_element();
        let footnote = note_numbering_wire(child_w(root, "footnotePr").unwrap()).unwrap();
        assert_eq!(footnote.format.as_deref(), Some("custom"));
        assert_eq!(
            footnote.custom_format.as_deref(),
            Some("001, 002, 003, ...")
        );
        assert_eq!(footnote.start, Some(3));
        assert_eq!(footnote.restart.as_deref(), Some("eachPage"));
        let endnote = note_numbering_wire(child_w(root, "endnotePr").unwrap()).unwrap();
        assert_eq!(endnote.format.as_deref(), Some("upperLetter"));
        assert_eq!(endnote.custom_format, None);
        assert_eq!(endnote.restart.as_deref(), Some("eachSect"));
        let section = section_note_numbering_wire(child_w(root, "sectPr").unwrap());
        assert_eq!(section, crate::types::SectionNoteNumberingWire::default());
    }

    #[test]
    fn reads_only_direct_wordprocessingml_settings_children() {
        for namespace in [wordprocessingml::TRANSITIONAL, wordprocessingml::STRICT] {
            let xml = format!(
                r#"<w:settings xmlns:w="{namespace}" xmlns:x="urn:foreign">
                     <w:mirrorMargins/>
                     <w:gutterAtTop w:val="0"/>
                     <x:bookFoldPrinting/>
                     <w:compat><w:bookFoldRevPrinting/></w:compat>
                   </w:settings>"#,
            );

            let settings = parse_page_layout_settings(&xml).expect("authored page settings");
            assert_eq!(settings.mirror_margins, Some(true));
            assert_eq!(settings.gutter_at_top, Some(false));
            assert_eq!(settings.book_fold_printing, None);
            assert_eq!(settings.book_fold_rev_printing, None);
            assert_eq!(settings.print_two_on_one, None);
        }
    }

    #[test]
    fn ignores_foreign_settings_with_normative_local_names() {
        let xml = r#"<w:settings
                       xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                       xmlns:x="urn:foreign">
                     <x:mirrorMargins/>
                     <x:gutterAtTop x:val="1"/>
                   </w:settings>"#;

        assert!(parse_page_layout_settings(xml).is_none());
    }
}

#[cfg(test)]
mod note_layout_settings_tests {
    use super::*;
    use ooxml_common::ns::wordprocessingml;

    #[test]
    fn keeps_the_endnote_position_but_no_document_footnote_position() {
        for namespace in [wordprocessingml::TRANSITIONAL, wordprocessingml::STRICT] {
            let xml = format!(
                r#"<w:settings xmlns:w="{namespace}">
                     <w:footnotePr><w:pos w:val="beneathText"/></w:footnotePr>
                     <w:endnotePr><w:pos w:val="sectEnd"/></w:endnotePr>
                   </w:settings>"#,
            );

            let settings = parse_note_layout_settings(&xml)
                .0
                .expect("authored note settings");
            // word-footnote-beneath-text: only a section footnote position
            // places footnotes.
            assert_eq!(settings.footnote_position, None);
            assert_eq!(settings.endnote_position.as_deref(), Some("sectEnd"));
        }
    }

    #[test]
    fn does_not_retain_document_wide_note_numbering() {
        // word-section-note-numbering: settings.xml numbering does not number
        // notes, so only the position facts survive.
        let xml = r#"<w:settings
                       xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                     <w:footnotePr><w:numFmt w:val="upperLetter"/><w:numStart w:val="4"/><w:numRestart w:val="eachPage"/></w:footnotePr>
                     <w:endnotePr><w:pos w:val="sectEnd"/><w:numFmt w:val="lowerRoman"/></w:endnotePr>
                   </w:settings>"#;
        let settings = parse_note_layout_settings(xml)
            .0
            .expect("authored note position");
        assert_eq!(settings.footnote_number_format, None);
        assert_eq!(settings.footnote_number_start, None);
        assert_eq!(settings.footnote_number_restart, None);
        assert_eq!(settings.endnote_number_format, None);
        assert_eq!(settings.endnote_position.as_deref(), Some("sectEnd"));
    }

    #[test]
    fn ignores_foreign_or_nested_note_position_elements() {
        let xml = r#"<w:settings
                       xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                       xmlns:x="urn:foreign">
                     <x:footnotePr><x:pos x:val="beneathText"/></x:footnotePr>
                     <w:compat>
                       <w:endnotePr><w:pos w:val="sectEnd"/></w:endnotePr>
                     </w:compat>
                   </w:settings>"#;

        assert!(parse_note_layout_settings(xml).0.is_none());
    }
}

#[cfg(test)]
mod document_typography_settings_tests {
    use super::*;
    use crate::xml_util::W_NS;

    fn document_with_styles(styles_xml: &str) -> Vec<u8> {
        use std::io::Write;
        use zip::write::SimpleFileOptions;

        let document_xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>"#
        );
        let rels_xml = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#;
        let mut bytes = Vec::new();
        {
            let mut archive = zip::ZipWriter::new(std::io::Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut archive);
            let options = SimpleFileOptions::default();
            archive.start_file("word/document.xml", options).unwrap();
            archive.write_all(document_xml.as_bytes()).unwrap();
            archive
                .start_file("word/_rels/document.xml.rels", options)
                .unwrap();
            archive.write_all(rels_xml.as_bytes()).unwrap();
            archive.start_file("word/styles.xml", options).unwrap();
            archive.write_all(styles_xml.as_bytes()).unwrap();
            archive.finish().unwrap();
        }
        bytes
    }

    #[test]
    fn character_pitch_uses_normal_instead_of_the_default_paragraph_style() {
        let styles_xml = format!(
            r#"<w:styles xmlns:w="{W_NS}">
                 <w:style w:type="paragraph" w:styleId="BuiltIn0">
                   <w:name w:val="Normal"/>
                   <w:rPr><w:sz w:val="18"/></w:rPr>
                 </w:style>
                 <w:style w:type="paragraph" w:default="1" w:styleId="DocumentDefault">
                   <w:name w:val="Document Default"/>
                   <w:rPr><w:sz w:val="40"/></w:rPr>
                 </w:style>
               </w:styles>"#
        );

        let document = parse_from_bytes(&document_with_styles(&styles_xml)).unwrap();
        let typography = document.document_typography_settings.unwrap();

        assert_eq!(typography.normal_style_font_size_pt, 9.0);
        assert_eq!(
            typography.default_paragraph_style_id.as_deref(),
            Some("DocumentDefault")
        );
    }
}

#[cfg(test)]
mod theme_cs_tests {
    use super::*;

    #[test]
    fn empty_theme_cs_stays_unset_for_an_arabic_bidi_lang() {
        // §17.15.1.88: theme <a:cs typeface=""/> + themeFontLang bidi="ar-SA"
        // with no <a:font script="Arab">: the document names no complex-script
        // theme face, so the reference stays unresolved (no named default).
        let theme_xml = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:themeElements><a:fontScheme name="Office">
            <a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
            <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
          </a:fontScheme></a:themeElements></a:theme>"#;
        let settings = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:themeFontLang w:val="en-US" w:bidi="ar-SA"/></w:settings>"#;
        let mut theme = ThemeColors::parse(theme_xml);
        theme.apply_theme_font_langs(&parse_theme_font_langs(settings).expect("themeFontLang"));
        assert_eq!(theme.resolve_font("minorBidi"), None);
        assert_eq!(theme.resolve_font("majorBidi"), None);
        // Latin axes untouched
        assert_eq!(theme.resolve_font("minorHAnsi").as_deref(), Some("Calibri"));
    }

    #[test]
    fn theme_font_lang_east_asia_uses_japanese_script_font_when_ea_is_empty() {
        // ECMA-376 §17.15.1.88 maps minorEastAsia through the theme font element
        // for themeFontLang@eastAsia. sample-33 has <a:ea typeface=""> plus
        // <a:font script="Jpan" typeface="ＭＳ 明朝"/>, so docDefaults
        // w:eastAsiaTheme="minorEastAsia" must resolve to ＭＳ 明朝 (then the
        // renderer's name heuristic classifies it as serif).
        let theme_xml = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:themeElements><a:fontScheme name="Office">
            <a:majorFont>
              <a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>
              <a:font script="Jpan" typeface="ＭＳ ゴシック"/>
            </a:majorFont>
            <a:minorFont>
              <a:latin typeface="Century"/><a:ea typeface=""/><a:cs typeface=""/>
              <a:font script="Jpan" typeface="ＭＳ 明朝"/>
            </a:minorFont>
          </a:fontScheme></a:themeElements></a:theme>"#;
        let settings = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:themeFontLang w:val="en-US" w:eastAsia="ja-JP"/></w:settings>"#;
        let mut theme = ThemeColors::parse(theme_xml);
        assert_eq!(theme.resolve_font("minorEastAsia"), None);
        let langs = parse_theme_font_langs(settings).expect("themeFontLang");
        theme.apply_theme_font_langs(&langs);
        assert_eq!(
            theme.resolve_font("minorEastAsia").as_deref(),
            Some("ＭＳ 明朝")
        );
        assert_eq!(
            theme.resolve_font("majorEastAsia").as_deref(),
            Some("ＭＳ ゴシック")
        );
        assert_eq!(
            theme.resolve_font("minorHAnsi").as_deref(),
            Some("Century"),
            "latin theme remains the default because w:val is en-US"
        );
    }

    #[test]
    fn explicit_theme_cs_font_is_kept_for_an_arabic_bidi_lang() {
        let theme_xml = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:themeElements><a:fontScheme name="X">
            <a:minorFont><a:latin typeface="Calibri"/><a:cs typeface="Sakkal Majalla"/></a:minorFont>
          </a:fontScheme></a:themeElements></a:theme>"#;
        let settings = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:themeFontLang w:val="en-US" w:bidi="ar-SA"/></w:settings>"#;
        let mut theme = ThemeColors::parse(theme_xml);
        theme.apply_theme_font_langs(&parse_theme_font_langs(settings).expect("themeFontLang"));
        assert_eq!(
            theme.resolve_font("minorBidi").as_deref(),
            Some("Sakkal Majalla")
        );
    }

    #[test]
    fn theme_font_lang_bidi_is_extracted_from_settings() {
        let settings = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:themeFontLang w:val="en-AE" w:bidi="ar-SA"/></w:settings>"#;
        assert_eq!(
            parse_theme_font_bidi_lang(settings).as_deref(),
            Some("ar-SA")
        );
        let none = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#;
        assert_eq!(parse_theme_font_bidi_lang(none), None);
    }

    #[test]
    fn document_settings_absent_when_no_kinsoku_elements() {
        // §17.15.1.58 default kinsoku=ON ⇒ no element ⇒ None (renderer defaults).
        let xml = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:themeFontLang w:val="ja-JP"/></w:settings>"#;
        assert!(parse_document_settings(xml).is_none());
    }

    #[test]
    fn document_settings_kinsoku_off_is_surfaced() {
        // §17.15.1.58 explicit w:val="0" disables kinsoku.
        let xml = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:kinsoku w:val="0"/></w:settings>"#;
        let s = parse_document_settings(xml).expect("settings present");
        assert_eq!(s.kinsoku, Some(false));
        assert_eq!(s.no_line_breaks_before, None);
        assert_eq!(s.no_line_breaks_after, None);
    }

    #[test]
    fn document_id_is_the_one_of_word_2012() {
        let parse = |ids: &str| {
            let xml = format!(
                r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="{W15_NS}">{ids}</w:settings>"#
            );
            parse_doc_id(roxmltree::Document::parse(&xml).unwrap().root_element())
        };
        let older = r#"<w14:docId w14:val="1A2B3C4D"/>"#;
        let newer = r#"<w15:docId w15:val="{11111111-2222-4333-8444-555555555555}"/>"#;
        assert_eq!(
            parse(&format!("{older}{newer}")).as_deref(),
            Some("{11111111-2222-4333-8444-555555555555}")
        );
        assert_eq!(parse(older), None);
    }

    #[test]
    fn even_and_odd_headers_flag_from_settings() {
        // §17.10.1 — presence (ST_OnOff) turns it on; an explicit
        // w:val="false" turns it off; absence is off.
        let w = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        assert!(parse_even_and_odd_headers(&format!(
            "<w:settings {w}><w:evenAndOddHeaders/></w:settings>"
        )));
        assert!(parse_even_and_odd_headers(&format!(
            "<w:settings {w}><w:evenAndOddHeaders w:val=\"true\"/></w:settings>"
        )));
        assert!(!parse_even_and_odd_headers(&format!(
            "<w:settings {w}><w:evenAndOddHeaders w:val=\"false\"/></w:settings>"
        )));
        assert!(!parse_even_and_odd_headers(&format!("<w:settings {w}/>")));
    }

    #[test]
    fn document_settings_kinsoku_on_explicit() {
        let xml = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:kinsoku w:val="1"/></w:settings>"#;
        assert_eq!(parse_document_settings(xml).unwrap().kinsoku, Some(true));
    }

    #[test]
    fn document_settings_custom_no_line_breaks_replace_default() {
        // §17.15.1.59/.60 — custom sets surfaced verbatim (renderer replaces).
        let xml = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:noLineBreaksBefore w:lang="ja-JP" w:val="、。"/>
          <w:noLineBreaksAfter w:lang="ja-JP" w:val="（「"/></w:settings>"#;
        let s = parse_document_settings(xml).unwrap();
        let table = |lang: &str, val: &str| crate::types::KinsokuCustomTable {
            lang: Some(lang.to_string()),
            val: val.to_string(),
        };
        assert_eq!(s.no_line_breaks_before.as_deref(), Some("、。"));
        assert_eq!(s.no_line_breaks_after.as_deref(), Some("（「"));
        let tables = s.kinsoku_custom_tables.unwrap();
        assert_eq!(
            tables.no_line_breaks_before,
            Some(vec![table("ja-JP", "、。")])
        );
        assert_eq!(
            tables.no_line_breaks_after,
            Some(vec![table("ja-JP", "（「")])
        );
    }

    fn east_asia_language_package(styles_rpr: &str, settings: Option<&str>) -> Document {
        let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut bytes));
            write_test_content_types(&mut writer);
            let mut parts = vec![
                (
                    "word/styles.xml",
                    format!(
                        r#"<w:styles xmlns:w="{w}"><w:docDefaults><w:rPrDefault><w:rPr>{styles_rpr}</w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:lang w:eastAsia="ko-KR"/></w:rPr></w:style></w:styles>"#
                    ),
                ),
                (
                    "word/document.xml",
                    format!(
                        r#"<w:document xmlns:w="{w}"><w:body><w:p><w:r><w:t>a</w:t></w:r></w:p></w:body></w:document>"#
                    ),
                ),
            ];
            if let Some(settings) = settings {
                parts.push((
                    "word/settings.xml",
                    format!(r#"<w:settings xmlns:w="{w}">{settings}</w:settings>"#),
                ));
            }
            for (path, xml) in parts {
                writer
                    .start_file(path, zip::write::SimpleFileOptions::default())
                    .unwrap();
                std::io::Write::write_all(&mut writer, xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
        }
        parse_from_bytes(&bytes).expect("package parses")
    }

    /// Part 4 §14.8.3.2, by compatibility mode; outside the table nothing changes.
    #[test]
    fn allow_space_of_same_style_in_table_ends_contextual_spacing_in_cells() {
        let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let p = "<w:p><w:pPr><w:contextualSpacing/></w:pPr></w:p>";
        let nested = format!("<w:tbl><w:tr><w:tc>{p}</w:tc></w:tr></w:tbl>");
        let document = format!(
            r#"<w:document xmlns:w="{w}"><w:body>{p}<w:tbl><w:tr><w:tc>{p}{nested}{p}</w:tc></w:tr></w:tbl>{p}</w:body></w:document>"#
        );
        fn in_cells(table: &DocTable, flags: &mut Vec<bool>) {
            for element in &table.rows[0].cells[0].content {
                match element {
                    CellElement::Paragraph(paragraph) => flags.push(paragraph.contextual_spacing),
                    CellElement::Table(table) => in_cells(table, flags),
                }
            }
        }
        let mode = |mode: u32| {
            format!(
                r#"<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/>"#
            )
        };
        let on = "<w:allowSpaceOfSameStyleInTable/>";
        for (compat, expected) in [
            (String::new(), true),
            (mode(11), true),
            (
                r#"<w:allowSpaceOfSameStyleInTable w:val="0"/>"#.to_string(),
                true,
            ),
            (on.to_string(), false),
            (on.to_string() + &mode(11), false),
            (on.to_string() + &mode(14), false),
            (on.to_string() + &mode(15), true),
        ] {
            let mut bytes = Vec::new();
            let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut bytes));
            write_test_content_types(&mut writer);
            let settings =
                format!(r#"<w:settings xmlns:w="{w}"><w:compat>{compat}</w:compat></w:settings>"#);
            for (path, xml) in [
                ("word/document.xml", &document),
                ("word/settings.xml", &settings),
            ] {
                writer
                    .start_file(path, zip::write::SimpleFileOptions::default())
                    .unwrap();
                std::io::Write::write_all(&mut writer, xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
            let parsed = parse_from_bytes(&bytes).expect("package parses");
            let (mut outside, mut inside) = (Vec::new(), Vec::new());
            for element in &parsed.body {
                match element {
                    BodyElement::Paragraph(paragraph) => outside.push(paragraph.contextual_spacing),
                    BodyElement::Table(table) => in_cells(table, &mut inside),
                    _ => {}
                }
            }
            assert_eq!(outside, [true, true], "{compat}");
            assert_eq!(inside, [expected; 3], "{compat}");
        }
    }

    #[test]
    fn document_default_east_asia_language_is_surfaced_with_settings() {
        // §17.7.2 docDefaults alone, not the default paragraph style (ko-KR).
        let document =
            east_asia_language_package(r#"<w:lang w:val="en-US" w:eastAsia="zh-TW"/>"#, None);
        let settings = document.settings.expect("language makes settings present");
        assert_eq!(settings.east_asia_language.as_deref(), Some("zh-tw"));
        assert_eq!(settings.kinsoku, None);
        let document = east_asia_language_package(
            r#"<w:lang w:eastAsia="ja-JP"/>"#,
            Some(r#"<w:kinsoku w:val="0"/>"#),
        );
        let settings = document.settings.unwrap();
        assert_eq!(settings.east_asia_language.as_deref(), Some("ja-jp"));
        assert_eq!(settings.kinsoku, Some(false));
        let document = east_asia_language_package(r#"<w:lang w:val="en-US"/>"#, None);
        assert!(document.settings.is_none());
    }

    #[test]
    fn east_asian_default_font_follows_the_theme_slot_the_font_table_and_the_name() {
        let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let flag = |fonts: &str, table: &str| {
            let styles = format!(
                r#"<w:styles xmlns:w="{w}"><w:docDefaults><w:rPrDefault><w:rPr>{fonts}</w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:rFonts w:eastAsia="Zen"/></w:rPr></w:style></w:styles>"#
            );
            let table = format!(r#"<w:fonts xmlns:w="{w}">{table}</w:fonts>"#);
            let mut bytes = Vec::new();
            {
                let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut bytes));
                write_test_content_types(&mut writer);
                for (path, xml) in [
                    ("word/styles.xml", styles),
                    ("word/fontTable.xml", table),
                    (
                        "word/document.xml",
                        format!(
                            r#"<w:document xmlns:w="{w}"><w:body><w:p><w:r><w:t>a</w:t></w:r></w:p></w:body></w:document>"#
                        ),
                    ),
                ] {
                    writer
                        .start_file(path, zip::write::SimpleFileOptions::default())
                        .unwrap();
                    std::io::Write::write_all(&mut writer, xml.as_bytes()).unwrap();
                }
                writer.finish().unwrap();
            }
            parse_from_bytes(&bytes)
                .expect("package parses")
                .settings
                .is_some_and(|settings| settings.east_asian_default_font)
        };
        let named = r#"<w:rFonts w:eastAsia="Zen"/>"#;
        let record = |facts: &str| format!(r#"<w:font w:name="zen">{facts}</w:font>"#);
        // The slot of the theme, whatever name the element also carries.
        assert!(flag(
            r#"<w:rFonts w:eastAsia="Zen" w:eastAsiaTheme="minorEastAsia"/>"#,
            ""
        ));
        assert!(!flag(r#"<w:rFonts w:eastAsiaTheme="minorHAnsi"/>"#, ""));
        // The code pages of the font table entry, then its character set.
        assert!(flag(named, &record(r#"<w:sig w:csb0="00020000"/>"#)));
        assert!(!flag(
            named,
            &record(r#"<w:charset w:val="80"/><w:sig w:csb0="0000019F"/>"#)
        ));
        assert!(flag(
            named,
            &record(r#"<w:charset w:val="80"/><w:sig w:csb0="00000000"/>"#)
        ));
        assert!(flag(named, &record(r#"<w:charset w:characterSet="GBK"/>"#)));
        assert!(!flag(
            "<w:rFonts w:eastAsia=\"\u{660E}\u{671D}\"/>",
            "<w:font w:name=\"\u{660E}\u{671D}\"><w:charset w:val=\"00\"/></w:font>"
        ));
        // Without a record, the script of the name; without a font, nothing.
        assert!(flag("<w:rFonts w:eastAsia=\"\u{660E}\u{671D}\"/>", ""));
        assert!(!flag(named, ""));
        assert!(!flag("", &record(r#"<w:charset w:val="80"/>"#)));
    }

    #[test]
    fn document_settings_keep_each_language_no_line_breaks() {
        // One set per w:lang; the renderer selects the document language's.
        // The concatenated value stays for model consumers.
        let xml = r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:noLineBreaksBefore w:lang="ja-JP" w:val="、"/>
          <w:noLineBreaksBefore w:lang="zh-CN" w:val="。"/></w:settings>"#;
        let s = parse_document_settings(xml).unwrap();
        assert_eq!(s.no_line_breaks_before.as_deref(), Some("、。"));
        assert_eq!(s.no_line_breaks_after, None);
        let tables = s.kinsoku_custom_tables.unwrap();
        assert_eq!(tables.no_line_breaks_after, None);
        let langs: Vec<_> = tables
            .no_line_breaks_before
            .unwrap()
            .into_iter()
            .map(|table| (table.lang.unwrap(), table.val))
            .collect();
        assert_eq!(
            langs,
            vec![
                ("ja-JP".to_string(), "、".to_string()),
                ("zh-CN".to_string(), "。".to_string())
            ]
        );
    }
}
