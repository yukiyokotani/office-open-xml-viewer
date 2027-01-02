//! Fonts, languages and ruby of runs as typography facts.
use super::*;

pub(super) fn resolved_run_font_slots(fmt: &RunFmt, theme: &ThemeColors) -> Option<RunFontSlots> {
    let direct = RunFontAxisValues {
        ascii: fmt.font_family_ascii_direct.clone(),
        high_ansi: fmt.font_family_high_ansi_direct.clone(),
        east_asia: fmt.font_family_east_asia_direct.clone(),
        complex_script: fmt.font_family_cs_direct.clone(),
    };
    let theme_values = RunFontAxisValues {
        ascii: theme.resolve_font_ref(fmt.font_family_ascii_theme.clone()),
        high_ansi: theme.resolve_font_ref(fmt.font_family_high_ansi_theme.clone()),
        east_asia: theme.resolve_font_ref(fmt.font_family_east_asia_theme.clone()),
        complex_script: theme.resolve_font_ref(fmt.font_family_cs_theme.clone()),
    };
    let theme_present = RunFontAxisPresence {
        ascii: fmt.font_family_ascii_theme.is_some(),
        high_ansi: fmt.font_family_high_ansi_theme.is_some(),
        east_asia: fmt.font_family_east_asia_theme.is_some(),
        complex_script: fmt.font_family_cs_theme.is_some(),
    };
    let any = direct.ascii.is_some()
        || direct.high_ansi.is_some()
        || direct.east_asia.is_some()
        || direct.complex_script.is_some()
        || theme_present.ascii
        || theme_present.high_ansi
        || theme_present.east_asia
        || theme_present.complex_script;
    any.then_some(RunFontSlots {
        direct,
        theme: theme_values,
        theme_present,
    })
}

/// Whether a §17.3.2.20 axis is automatic for Canvas
/// (`TextRun::lang_east_asia_automatic`): the deepest level that names the
/// attribute names it empty (`empty`) while the per-attribute merge keeps an
/// inherited `regional` tag. An omitted attribute inherits and is not automatic.
pub(super) fn language_axis_automatic(regional: &Option<String>, empty: bool) -> bool {
    regional.is_some() && empty
}

pub(super) fn resolved_run_font_facts(fmt: &RunFmt, theme: &ThemeColors) -> RunFontFacts {
    let font_family_east_asia = theme.resolve_font_ref(fmt.font_family_east_asia.clone());
    RunFontFacts {
        vanish: None,
        inserted_by: None,
        font_family: theme
            .resolve_font_ref(fmt.font_family_ascii.clone())
            .or_else(|| font_family_east_asia.clone()),
        font_family_high_ansi: theme.resolve_font_ref(fmt.font_family_high_ansi.clone()),
        font_slots: resolved_run_font_slots(fmt, theme),
        font_family_east_asia,
        font_hint: fmt.font_hint.clone(),
        rtl: fmt.rtl,
        cs: fmt.cs_toggle,
        font_family_cs: theme.resolve_font_ref(fmt.font_family_cs.clone()),
        font_size: fmt.font_size,
        font_size_cs: fmt.complex_script_size(),
        bold: fmt.bold.unwrap_or(false),
        italic: fmt.italic.unwrap_or(false),
        bold_cs: fmt.bold_cs,
        italic_cs: fmt.italic_cs,
        lang_bidi: fmt.lang_bidi.clone(),
        lang_east_asia: fmt.lang_east_asia.clone(),
        lang: fmt.lang.clone(),
        lang_script_class: None,
        lang_east_asia_automatic: language_axis_automatic(
            &fmt.lang_east_asia,
            fmt.lang_east_asia_empty,
        ),
        lang_bidi_automatic: language_axis_automatic(&fmt.lang_bidi, fmt.lang_bidi_empty),
        kerning: fmt.kerning,
        position: None,
    }
}

/// The run font of a line break.
pub(super) fn line_break_font_facts(
    fmt: &RunFmt,
    font_size: f64,
    theme: &ThemeColors,
) -> Box<RunFontFacts> {
    let mut facts = RunFontFacts {
        lang_bidi: None,
        lang_east_asia: None,
        lang: None,
        lang_east_asia_automatic: false,
        lang_bidi_automatic: false,
        kerning: None,
        position: fmt.position.filter(|&position| position != 0.0),
        ..resolved_run_font_facts(fmt, theme)
    };
    facts.font_size.get_or_insert(font_size);
    Box::new(facts)
}

/// Keep the font of a line break only where it can matter: not when the text
/// run directly before the break, which layout reads instead, has the same
/// font. Text of a tracked change does not count, as a view may leave it out.
pub(super) fn omit_repeated_line_break_fonts(runs: &mut [DocRun]) {
    let mut before = None;
    for index in 0..runs.len() {
        let (earlier, rest) = runs.split_at_mut(index);
        match &mut rest[0] {
            DocRun::Break {
                break_type: BreakType::Line,
                font_facts,
                ..
            } => {
                if let (Some(facts), Some(DocRun::Text(text))) =
                    (&*font_facts, before.map(|at: usize| &earlier[at]))
                {
                    if line_break_repeats_text_font(facts, text) {
                        *font_facts = None;
                    }
                }
            }
            DocRun::Break {
                break_type: BreakType::RenderedPage,
                ..
            } => {}
            _ => before = Some(index),
        }
    }
}

fn line_break_repeats_text_font(facts: &RunFontFacts, text: &TextRun) -> bool {
    text.revision.is_none()
        && facts.position.is_none()
        && facts.font_size == Some(text.font_size)
        && facts.font_size_cs == text.font_size_cs
        && facts.font_family == text.font_family
        && facts.font_family_high_ansi == text.font_family_high_ansi
        && facts.font_family_east_asia == text.font_family_east_asia
        && facts.font_family_cs == text.font_family_cs
        && facts.font_slots == text.font_slots
        && facts.font_hint == text.font_hint
        && facts.bold == text.bold
        && facts.italic == text.italic
        && facts.bold_cs == text.bold_cs
        && facts.italic_cs == text.italic_cs
        && facts.rtl == text.rtl
        && facts.cs == text.cs
}

fn missing_typography_value<T>() -> TypographyValueWire<T> {
    TypographyValueWire {
        status: TypographyValueStatusWire::Missing,
        raw: None,
        value: None,
    }
}

fn parsed_typography_value<T>(raw: Option<String>, value: Option<T>) -> TypographyValueWire<T> {
    TypographyValueWire {
        status: match (&raw, value.is_some()) {
            (None, _) => TypographyValueStatusWire::Missing,
            (Some(_), true) => TypographyValueStatusWire::Valid,
            (Some(_), false) => TypographyValueStatusWire::Invalid,
        },
        raw,
        value,
    }
}

/// Preserve the complete phonetic-guide input before the stable public
/// RubyAnnotation projection flattens it. ECMA-376 §§17.3.3.11/.12/.14/.25-.28
/// make ruby alignment, base size, raise, language, and guide-run formatting
/// independent facts; [MS-OI29500] §2.1.552 additionally needs the authored
/// left/right alignment token for RTL compatibility behavior downstream.
pub(super) fn ruby_typography_wire(
    ruby: roxmltree::Node,
    base_fmt: &RunFmt,
    style_map: &StyleMap,
    theme: &ThemeColors,
) -> RubyTypographyWire {
    let ruby_pr = child_w(ruby, "rubyPr");
    let element_value = |name: &str| {
        ruby_pr
            .and_then(|properties| child_w(properties, name))
            .and_then(|element| attr_w(element, "val"))
    };
    let align_raw = element_value("rubyAlign");
    let align_value = align_raw.as_deref().and_then(|value| {
        matches!(
            value,
            "center" | "distributeLetter" | "distributeSpace" | "left" | "right" | "rightVertical"
        )
        .then(|| value.to_string())
    });
    let half_points = |name: &str| {
        let raw = element_value(name);
        let value = raw.as_deref().and_then(half_pt_to_pt);
        parsed_typography_value(raw, value)
    };
    let language_raw = element_value("lid");
    let language_value = language_raw
        .as_deref()
        .map(str::trim)
        .filter(|value| !value.is_empty())
        .map(str::to_lowercase);
    let guide_runs = child_w(ruby, "rt")
        .into_iter()
        .flat_map(|rt| {
            rt.children()
                .filter(|node| node.is_element() && node.tag_name().name() == "r")
        })
        .filter_map(|run| {
            let text = run
                .descendants()
                .filter(|node| {
                    node.is_element()
                        && is_w_ns(node.tag_name().namespace())
                        && matches!(node.tag_name().name(), "t" | "delText")
                })
                .filter_map(|node| node.text())
                .collect::<String>();
            if text.is_empty() {
                return None;
            }
            let mut fmt = base_fmt.clone();
            // The script controls that select among the guide run's rFonts
            // slots (§17.3.2.26 hint, §17.3.2.30 rtl, §17.3.2.7 cs) are the
            // guide run's own: a w:rt run is not text of the run that holds
            // the ruby, whose direction and script belong to the base.
            let mut own = RunFmt::default();
            let rpr = child_w(run, "rPr");
            if let Some(style_id) = rpr
                .and_then(|properties| child_w(properties, "rStyle"))
                .and_then(|style| attr_w(style, "val"))
            {
                let style = style_map.resolve_run_style(&style_id);
                apply_character_style(&mut fmt, &style, style_map);
                apply_run(&mut own, &style);
            }
            if let Some(properties) = rpr {
                let direct = parse_run_fmt(properties);
                apply_run(&mut fmt, &direct);
                apply_run(&mut own, &direct);
            }
            let east_asia = theme.resolve_font_ref(fmt.font_family_east_asia.clone());
            let ascii = theme.resolve_font_ref(fmt.font_family_ascii.clone());
            let fonts = RubyGuideRunFontsWire {
                ascii: ascii.clone(),
                high_ansi: theme.resolve_font_ref(fmt.font_family_high_ansi.clone()),
                east_asia: east_asia.clone(),
                complex_script: theme.resolve_font_ref(fmt.font_family_cs.clone()),
            };
            Some(RubyGuideRunTypographyWire {
                text,
                font_family: ascii.or(east_asia),
                fonts,
                font_size_pt: fmt.font_size,
                bold: fmt.bold.unwrap_or(false),
                italic: fmt.italic.unwrap_or(false),
                color: fmt.color.clone(),
                lang: fmt.lang.clone(),
                lang_east_asia: fmt.lang_east_asia.clone(),
                lang_bidi: fmt.lang_bidi.clone(),
                lang_east_asia_automatic: language_axis_automatic(
                    &fmt.lang_east_asia,
                    fmt.lang_east_asia_empty,
                ),
                lang_bidi_automatic: language_axis_automatic(&fmt.lang_bidi, fmt.lang_bidi_empty),
                font_hint: own.font_hint.clone(),
                rtl: own.rtl.unwrap_or(false),
                cs: own.cs_toggle.unwrap_or(false),
                bold_cs: fmt.bold_cs.unwrap_or(false),
                italic_cs: fmt.italic_cs.unwrap_or(false),
            })
        })
        .collect();
    let run_font_size_pt = (align_value.as_deref() == Some("rightVertical"))
        .then(|| base_fmt.font_size.unwrap_or(DEFAULT_FONT_SIZE));
    RubyTypographyWire {
        align: parsed_typography_value(align_raw, align_value),
        run_font_size_pt,
        base_font_size_pt: half_points("hpsBaseText"),
        raise_pt: half_points("hpsRaise"),
        language: parsed_typography_value(language_raw, language_value),
        guide_runs,
    }
}

pub(super) fn run_typography_wire(
    fmt: &RunFmt,
    ruby: Option<&RubyAnnotation>,
    revision: Option<&RunRevision>,
) -> RunTypographyWire {
    RunTypographyWire {
        underline: fmt.underline_typography.clone(),
        strike: fmt.strikethrough.unwrap_or(false),
        double_strike: fmt.dstrike.unwrap_or(false),
        caps: fmt.all_caps.unwrap_or(false),
        small_caps: fmt.small_caps.unwrap_or(false),
        color_auto: fmt.color_auto,
        auto_fill_shading: fmt.auto_fill_shading_surface && fmt.background_surface.is_composite(),
        vertical_align: fmt
            .vertical_align_typography
            .clone()
            .unwrap_or_else(missing_typography_value),
        position_pt: fmt
            .position_typography
            .clone()
            .unwrap_or_else(missing_typography_value),
        snap_to_grid: fmt.snap_to_grid,
        character_spacing_pt: fmt.char_spacing,
        character_scale: fmt.char_scale,
        fit_text: fmt.fit_text.as_ref().map(|fit_text| FitTextSpecWire {
            val_twips: fit_text.val,
            id: fit_text.id.clone(),
        }),
        kerning_threshold_pt: fmt.kerning,
        emphasis: fmt
            .emphasis_typography
            .clone()
            .unwrap_or_else(missing_typography_value),
        languages: TypographyLanguagesWire {
            val: fmt.lang.clone(),
            east_asia: fmt.lang_east_asia.clone(),
            bidi: fmt.lang_bidi.clone(),
        },
        east_asian_layout: EastAsianLayoutTypographyWire {
            vert: fmt.east_asian_vert,
            vert_compress: fmt.east_asian_vert_compress,
            combine: fmt.east_asian_combine,
            combine_brackets: fmt
                .combine_brackets_typography
                .clone()
                .unwrap_or_else(missing_typography_value),
        },
        border: fmt.border_typography.clone(),
        ruby: ruby.and_then(|annotation| annotation.typography.clone()),
        revision: revision.map(|revision| RevisionTypographyWire {
            kind: revision.kind.clone(),
            id: revision.typography_id.clone(),
            author: revision.author.clone(),
            date: revision.date.clone(),
            paired_move: revision.paired_move,
            inserted_by: revision.inserted_by.clone(),
        }),
    }
}

#[cfg(test)]
mod private_typography_wire_tests {
    use super::*;
    use crate::xml_util::W_NS;

    fn parse_p(inner: &str, styles: &StyleMap) -> DocParagraph {
        let xml = format!(r#"<w:p xmlns:w="{W_NS}">{inner}</w:p>"#);
        let doc = roxmltree::Document::parse(&xml).expect("paragraph XML");
        let mut num_map = NumberingMap::default();
        let media = HashMap::new();
        let relationships = HashMap::new();
        let theme = ThemeColors::default();
        let mut field = FieldState::default();
        parse_paragraph(
            doc.root_element(),
            styles,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &relationships,
            &theme,
            None,
            &mut field,
        )
    }

    fn first_run_json(paragraph: &DocParagraph, kind: &str) -> serde_json::Value {
        let run = paragraph
            .runs
            .iter()
            .find(|run| {
                matches!(
                    (kind, run),
                    ("text", DocRun::Text(_)) | ("field", DocRun::Field(_))
                )
            })
            .expect("requested run");
        serde_json::to_value(run).expect("run serializes")
    }

    #[test]
    fn the_paragraph_mark_carries_its_resolved_position() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{W_NS}">
          <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:position w:val="6"/></w:rPr></w:style>
        </w:styles>"#
        ));
        for (mark, position) in [
            ("", Some(3.0)),
            (r#"<w:position w:val="-4"/>"#, Some(-2.0)),
            (r#"<w:position w:val="0"/>"#, None),
        ] {
            let p = parse_p(&format!("<w:pPr><w:rPr>{mark}</w:rPr></w:pPr>"), &styles);
            assert_eq!(
                p.paragraph_mark_font_facts.unwrap().position,
                position,
                "{mark}"
            );
        }
    }

    #[test]
    fn top_line_punct_inherits_through_based_on_and_yields_to_explicit_off() {
        // ECMA-376 §17.3.1.43 through the §17.7.2 style hierarchy.
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{W_NS}">
          <w:style w:type="paragraph" w:styleId="Base"><w:pPr><w:topLinePunct/></w:pPr></w:style>
          <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/></w:style>
          <w:style w:type="paragraph" w:styleId="Off"><w:basedOn w:val="Base"/><w:pPr><w:topLinePunct w:val="0"/></w:pPr></w:style>
        </w:styles>"#
        ));
        for (ppr, expected) in [
            (r#"<w:pStyle w:val="Child"/>"#, true),
            (r#"<w:pStyle w:val="Off"/>"#, false),
            (
                r#"<w:pStyle w:val="Child"/><w:topLinePunct w:val="0"/>"#,
                false,
            ),
            (r#"<w:pStyle w:val="Off"/><w:topLinePunct/>"#, true),
        ] {
            let p = parse_p(
                &format!(r#"<w:pPr>{ppr}</w:pPr><w:r><w:t>a</w:t></w:r>"#),
                &styles,
            );
            assert_eq!(p.top_line_punct, expected, "{ppr}");
        }
    }

    #[test]
    fn kern_threshold_resolves_cascade_and_preserves_explicit_zero() {
        // ECMA-376 §§17.3.2.19, 17.7: resolved values, never a renderer guess.
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{W_NS}">
          <w:docDefaults><w:rPrDefault><w:rPr><w:kern w:val="16"/></w:rPr></w:rPrDefault></w:docDefaults>
          <w:style w:type="paragraph" w:styleId="Base"><w:rPr><w:kern w:val="24"/></w:rPr></w:style>
          <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/></w:style>
          <w:style w:type="character" w:styleId="Char"><w:rPr><w:kern w:val="36"/></w:rPr></w:style>
        </w:styles>"#
        ));
        for (ppr, rpr, expected) in [
            ("", "", 8.0),
            (r#"<w:pStyle w:val="Child"/>"#, "", 12.0),
            (
                r#"<w:pStyle w:val="Child"/>"#,
                r#"<w:rStyle w:val="Char"/>"#,
                18.0,
            ),
            (
                r#"<w:pStyle w:val="Child"/>"#,
                r#"<w:kern w:val="40"/>"#,
                20.0,
            ),
            (
                r#"<w:pStyle w:val="Child"/>"#,
                r#"<w:kern w:val="0"/>"#,
                0.0,
            ),
        ] {
            let p = parse_p(
                &format!(
                    r#"<w:pPr>{ppr}<w:rPr><w:kern w:val="28"/></w:rPr></w:pPr>
              <w:r><w:rPr>{rpr}<w:sz w:val="36"/></w:rPr><w:t>AV</w:t></w:r>"#
                ),
                &styles,
            );
            let wire = first_run_json(&p, "text");
            assert_eq!(wire["kerning"], expected);
            assert_eq!(
                wire["__typographyAcquisition"]["kerningThresholdPt"],
                expected
            );
            // Direct paragraph-mark rPr does not become a content default.
            assert_eq!(
                p.paragraph_mark_font_facts.as_ref().unwrap().kerning,
                Some(14.0)
            );
        }
        let p = parse_p(r#"<w:r><w:t>AV</w:t></w:r>"#, &StyleMap::default());
        assert!(first_run_json(&p, "text")["kerning"].is_null());
    }

    #[test]
    fn western_language_inherits_per_attribute_through_the_cascade() {
        // ECMA-376 §17.3.2.20 through the §17.7 cascade (docDefaults →
        // paragraph style → character style → direct formatting), merged per
        // attribute as Word does (public specimen docx-067): a level whose
        // <w:lang> omits w:val keeps the previous level's Western language;
        // a present w:val replaces it, even an empty one (no language).
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{W_NS}">
          <w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr></w:rPrDefault></w:docDefaults>
          <w:style w:type="paragraph" w:styleId="Base"><w:rPr><w:lang w:val="sr-Latn-RS"/></w:rPr></w:style>
          <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/></w:style>
          <w:style w:type="paragraph" w:styleId="Auto"><w:rPr><w:lang w:bidi="ar-SA"/></w:rPr></w:style>
          <w:style w:type="paragraph" w:styleId="AutoChild"><w:basedOn w:val="Auto"/></w:style>
          <w:style w:type="paragraph" w:styleId="Blank"><w:rPr><w:lang w:val=""/></w:rPr></w:style>
          <w:style w:type="character" w:styleId="Char"><w:rPr><w:lang w:bidi="ar-SA"/></w:rPr></w:style>
        </w:styles>"#
        ));
        for (ppr, rpr, expected, mark) in [
            ("", "", Some("en-us"), Some("en-us")),
            (
                r#"<w:pStyle w:val="Child"/>"#,
                "",
                Some("sr-latn-rs"),
                Some("sr-latn-rs"),
            ),
            // A paragraph style (and its basedOn children) naming only
            // w:bidi keeps the docDefaults w:val.
            (
                r#"<w:pStyle w:val="AutoChild"/>"#,
                "",
                Some("en-us"),
                Some("en-us"),
            ),
            // A character style naming only w:bidi keeps the paragraph
            // style's w:val for the run.
            (
                r#"<w:pStyle w:val="Child"/>"#,
                r#"<w:rStyle w:val="Char"/>"#,
                Some("sr-latn-rs"),
                Some("sr-latn-rs"),
            ),
            (
                r#"<w:pStyle w:val="Child"/>"#,
                r#"<w:lang w:val="RO-ro"/>"#,
                Some("ro-ro"),
                Some("sr-latn-rs"),
            ),
            // Direct formatting naming only w:eastAsia keeps it too.
            (
                r#"<w:pStyle w:val="Child"/>"#,
                r#"<w:lang w:eastAsia="ja-JP"/>"#,
                Some("sr-latn-rs"),
                Some("sr-latn-rs"),
            ),
            (
                r#"<w:pStyle w:val="AutoChild"/>"#,
                r#"<w:lang w:val="de-DE"/>"#,
                Some("de-de"),
                Some("en-us"),
            ),
            // A present but empty w:val names no language and replaces the
            // inherited one; a later level naming w:val again wins.
            (r#"<w:pStyle w:val="Blank"/>"#, "", None, None),
            (
                r#"<w:pStyle w:val="Blank"/>"#,
                r#"<w:lang w:bidi="ar-SA"/>"#,
                None,
                None,
            ),
            (
                r#"<w:pStyle w:val="Blank"/>"#,
                r#"<w:lang w:val="de-DE"/>"#,
                Some("de-de"),
                None,
            ),
        ] {
            let p = parse_p(
                &format!(r#"<w:pPr>{ppr}</w:pPr><w:r><w:rPr>{rpr}</w:rPr><w:t>a</w:t></w:r>"#),
                &styles,
            );
            let wire = first_run_json(&p, "text");
            match expected {
                Some(tag) => {
                    assert_eq!(wire["lang"], tag, "{ppr} {rpr}");
                    assert_eq!(wire["__typographyAcquisition"]["languages"]["val"], tag);
                }
                None => {
                    assert!(wire.get("lang").is_none(), "{ppr} {rpr}");
                    assert!(wire["__typographyAcquisition"]["languages"]
                        .get("val")
                        .is_none());
                }
            }
            assert_eq!(wire["langEastAsia"], "ja-jp", "{ppr} {rpr}");
            // The paragraph mark inherits the style chain, not the run's
            // direct formatting or character style.
            assert_eq!(
                p.paragraph_mark_font_facts
                    .as_ref()
                    .unwrap()
                    .lang
                    .as_deref(),
                mark,
                "{ppr} {rpr}"
            );
        }
        // A run whose cascade never names w:val carries no language key, so
        // its wire (and every downstream cache key) is unchanged.
        let p = parse_p(r#"<w:r><w:t>a</w:t></w:r>"#, &StyleMap::default());
        let wire = first_run_json(&p, "text");
        assert!(wire.get("lang").is_none());
        assert!(wire["__typographyAcquisition"]["languages"]
            .get("val")
            .is_none());
    }

    #[test]
    fn run_language_axes_inherit_per_attribute_like_word() {
        // Public specimen docx-067 (Word for Windows and Mac PDFs): with
        // docDefaults w:val="sr-Cyrl-RS" w:bidi="ur-PK", a run without w:lang
        // (B1) and a run with only w:val="ar-SA" (B4) both show the Urdu digit
        // forms, so B4 keeps the inherited w:bidi; runs naming w:bidi use it.
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{W_NS}">
          <w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="sr-Cyrl-RS" w:bidi="ur-PK"/></w:rPr></w:rPrDefault></w:docDefaults>
        </w:styles>"#
        ));
        for (rpr, val, bidi) in [
            ("", "sr-cyrl-rs", "ur-pk"),
            (r#"<w:lang w:val="ar-SA"/>"#, "ar-sa", "ur-pk"),
            (r#"<w:lang w:bidi="ar-SA"/>"#, "sr-cyrl-rs", "ar-sa"),
            (
                r#"<w:lang w:val="en-US" w:bidi="fa-IR"/>"#,
                "en-us",
                "fa-ir",
            ),
        ] {
            let p = parse_p(
                &format!(
                    r#"<w:r><w:rPr><w:rtl/>{rpr}</w:rPr><w:t xml:space="preserve">467</w:t></w:r>"#
                ),
                &styles,
            );
            let wire = first_run_json(&p, "text");
            assert_eq!(wire["lang"], val, "{rpr}");
            assert_eq!(wire["langBidi"], bidi, "{rpr}");
            assert!(wire.get("langBidiAutomatic").is_none(), "{rpr}");
            assert!(wire.get("langEastAsiaAutomatic").is_none(), "{rpr}");
        }
    }

    #[test]
    fn oversized_lang_val_is_not_cloned_into_inheriting_runs() {
        // The renderer admits at most 64 UTF-16 units as a Canvas language;
        // a longer style w:val names none and is not retained per run, while
        // the present attribute still replaces the inherited value and the
        // regional w:eastAsia/w:bidi inputs stay as authored.
        let oversized = format!("en-{}", "a".repeat(200));
        let bounded = format!("en-{}", "a".repeat(61));
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{W_NS}">
          <w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="de-DE"/></w:rPr></w:rPrDefault></w:docDefaults>
          <w:style w:type="paragraph" w:styleId="Big"><w:rPr><w:lang w:val="{oversized}" w:eastAsia="ja-JP" w:bidi="ar-SA"/></w:rPr></w:style>
          <w:style w:type="paragraph" w:styleId="Edge"><w:rPr><w:lang w:val="{bounded}"/></w:rPr></w:style>
        </w:styles>"#
        ));
        let runs = "<w:r><w:t>a</w:t></w:r>".repeat(50);
        let p = parse_p(
            &format!(r#"<w:pPr><w:pStyle w:val="Big"/></w:pPr>{runs}"#),
            &styles,
        );
        let mut count = 0;
        for run in &p.runs {
            let DocRun::Text(_) = run else { continue };
            count += 1;
            let wire = serde_json::to_value(run).expect("run serializes");
            assert!(wire.get("lang").is_none());
            assert!(wire["__typographyAcquisition"]["languages"]
                .get("val")
                .is_none());
            assert_eq!(wire["langEastAsia"], "ja-jp");
            assert_eq!(wire["langBidi"], "ar-sa");
        }
        assert_eq!(count, 50);
        assert!(p.paragraph_mark_font_facts.as_ref().unwrap().lang.is_none());
        // Exactly 64 units is retained.
        let p = parse_p(
            r#"<w:pPr><w:pStyle w:val="Edge"/></w:pPr><w:r><w:t>a</w:t></w:r>"#,
            &styles,
        );
        assert_eq!(first_run_json(&p, "text")["lang"], bounded);
    }

    #[test]
    fn canvas_east_asian_and_bidi_axes_inherit_per_attribute() {
        // ECMA-376 §17.3.2.20, merged per attribute as Word does: a level
        // whose <w:lang> omits w:eastAsia or w:bidi keeps the inherited tag
        // for Canvas too. Only a present but empty attribute leaves its axis
        // to automatic determination (no Canvas language) while the regional
        // value keeps the inherited tag for font selection and digit classes.
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{W_NS}">
          <w:style w:type="paragraph" w:styleId="Ja"><w:rPr><w:lang w:eastAsia="ja-JP" w:bidi="ar-SA"/></w:rPr></w:style>
        </w:styles>"#
        ));
        for (rpr, ea_automatic, bidi_automatic) in [
            ("", false, false),
            // Only w:val on the run: both other axes inherit.
            (r#"<w:lang w:val="en-US"/>"#, false, false),
            (
                r#"<w:lang w:val="en-US" w:eastAsia="ja-JP"/>"#,
                false,
                false,
            ),
            // Empty attributes mark their axis automatic.
            (r#"<w:lang w:val="en-US" w:eastAsia=""/>"#, true, false),
            (r#"<w:lang w:bidi=""/>"#, false, true),
            (r#"<w:lang w:eastAsia="" w:bidi=""/>"#, true, true),
        ] {
            let p = parse_p(
                &format!(
                    r#"<w:pPr><w:pStyle w:val="Ja"/></w:pPr><w:r><w:rPr>{rpr}</w:rPr><w:t>漢</w:t></w:r>"#
                ),
                &styles,
            );
            let wire = first_run_json(&p, "text");
            assert_eq!(wire["langEastAsia"], "ja-jp", "{rpr}");
            assert_eq!(wire["langBidi"], "ar-sa", "{rpr}");
            // The automatic axes appear on the wire only when true.
            assert_eq!(
                wire.get("langEastAsiaAutomatic").is_some(),
                ea_automatic,
                "{rpr}"
            );
            assert_eq!(
                wire.get("langBidiAutomatic").is_some(),
                bidi_automatic,
                "{rpr}"
            );
            if ea_automatic {
                assert_eq!(wire["langEastAsiaAutomatic"], true);
            }
            // The paragraph mark follows the style chain only.
            let mark = p.paragraph_mark_font_facts.as_ref().unwrap();
            assert!(!mark.lang_east_asia_automatic, "{rpr}");
            assert!(!mark.lang_bidi_automatic, "{rpr}");
        }
        // Style levels: a character style chain folded into one level keeps
        // an empty w:eastAsia mark, a character style naming only w:val keeps
        // the docDefaults axis, and a later non-empty value restores it.
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{W_NS}">
          <w:docDefaults><w:rPrDefault><w:rPr><w:lang w:eastAsia="zh-CN"/></w:rPr></w:rPrDefault></w:docDefaults>
          <w:style w:type="character" w:styleId="Val"><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:style>
          <w:style w:type="character" w:styleId="Blank"><w:rPr><w:lang w:eastAsia=""/></w:rPr></w:style>
          <w:style w:type="character" w:styleId="BlankChild"><w:basedOn w:val="Blank"/><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:style>
          <w:style w:type="character" w:styleId="Restored"><w:basedOn w:val="Blank"/><w:rPr><w:lang w:eastAsia="ko-KR"/></w:rPr></w:style>
        </w:styles>"#
        ));
        for (style, east_asia, automatic) in [
            ("Val", "zh-cn", false),
            ("BlankChild", "zh-cn", true),
            ("Restored", "ko-kr", false),
        ] {
            let p = parse_p(
                &format!(r#"<w:r><w:rPr><w:rStyle w:val="{style}"/></w:rPr><w:t>漢</w:t></w:r>"#),
                &styles,
            );
            let wire = first_run_json(&p, "text");
            assert_eq!(wire["langEastAsia"], east_asia, "{style}");
            assert_eq!(
                wire.get("langEastAsiaAutomatic").is_some(),
                automatic,
                "{style}"
            );
            assert!(wire.get("langBidiAutomatic").is_none());
        }
        // An untagged run carries neither key.
        let p = parse_p(r#"<w:r><w:t>漢</w:t></w:r>"#, &StyleMap::default());
        let wire = first_run_json(&p, "text");
        assert!(wire.get("langEastAsiaAutomatic").is_none());
        assert!(wire.get("langBidiAutomatic").is_none());
    }

    #[test]
    fn private_run_typography_is_identical_for_text_and_field_results() {
        let rpr = r#"<w:rPr>
          <w:u w:val="words" w:color="FF0000" w:themeColor="accent2" w:themeTint="20"/>
          <w:strike/><w:dstrike w:val="0"/><w:caps/><w:smallCaps w:val="0"/>
          <w:vertAlign w:val="superscript"/><w:position w:val="4"/>
          <w:color w:val="auto"/><w:snapToGrid w:val="0"/><w:spacing w:val="20"/>
          <w:w w:val="80"/><w:fitText w:val="2400" w:id="-7"/><w:kern w:val="24"/>
          <w:em w:val="dot"/><w:lang w:eastAsia="ja-JP" w:bidi="ar-SA"/>
          <w:eastAsianLayout w:vert="1" w:vertCompress="0" w:combine="1" w:combineBrackets="round"/>
          <w:bdr w:val="double" w:color="Auto" w:themeColor="accent1"
                 w:themeTint="80" w:themeShade="40" w:sz="24" w:space="2"
                 w:shadow="1" w:frame="0"/>
        </w:rPr>"#;
        let styles = StyleMap::parse("");
        let text = parse_p(&format!(r#"<w:r>{rpr}<w:t>ABC</w:t></w:r>"#), &styles);
        let field = parse_p(
            &format!(r#"<w:fldSimple w:instr="PAGE"><w:r>{rpr}<w:t>ABC</w:t></w:r></w:fldSimple>"#),
            &styles,
        );

        let text_wire = first_run_json(&text, "text")["__typographyAcquisition"].clone();
        let field_wire = first_run_json(&field, "field")["__typographyAcquisition"].clone();

        assert_eq!(
            field_wire, text_wire,
            "field results must retain every text typography axis"
        );
        assert_eq!(text_wire["underline"]["val"]["value"], "words");
        assert_eq!(text_wire["underline"]["themeTint"]["value"], "20");
        assert_eq!(text_wire["border"]["sizePt"]["value"], 3.0);
        assert_eq!(text_wire["border"]["shadow"]["value"], true);
        assert_eq!(text_wire["verticalAlign"]["value"], "super");
        assert_eq!(text_wire["positionPt"]["value"], 2.0);
        assert_eq!(text_wire["colorAuto"], true);
        assert_eq!(text_wire["snapToGrid"], false);
        assert_eq!(text_wire["characterSpacingPt"], 1.0);
        assert_eq!(text_wire["characterScale"], 0.8);
        assert_eq!(text_wire["fitText"]["valTwips"], 2400.0);
        assert_eq!(text_wire["fitText"]["id"], "-7");
        assert_eq!(text_wire["kerningThresholdPt"], 12.0);
        assert_eq!(text_wire["languages"]["eastAsia"], "ja-jp");
        assert_eq!(
            text_wire["eastAsianLayout"]["combineBrackets"]["value"],
            "round"
        );
    }

    #[test]
    fn complex_ref_result_preserves_boundaries_and_hyperlink_semantics() {
        let paragraph = parse_p(
            r#"
              <w:r><w:t>before</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText xml:space="preserve"> REF DestinationBookmark \h </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              <w:r><w:t>cached </w:t></w:r>
              <w:r><w:t>result</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="end"/></w:r>
              <w:r><w:t>after</w:t></w:r>
            "#,
            &StyleMap::parse(""),
        );

        let wire = serde_json::to_value(&paragraph).expect("paragraph serializes");
        assert_eq!(
            wire["__complexFieldBoundaries"],
            serde_json::json!([
                {
                    "occurrenceId": 0,
                    "boundary": "start",
                    "runIndex": 1,
                    "fieldType": "ref",
                    "instruction": "REF DestinationBookmark \\h",
                    "hyperlinkAnchor": "DestinationBookmark"
                },
                {
                    "occurrenceId": 0,
                    "boundary": "end",
                    "runIndex": 3,
                    "fieldType": "ref",
                    "instruction": "REF DestinationBookmark \\h",
                    "hyperlinkAnchor": "DestinationBookmark"
                }
            ]),
            "the parser must retain the exact cached-result interval without adding flow runs",
        );

        let result_runs = paragraph.runs.iter().filter_map(|run| match run {
            DocRun::Text(text) if text.text == "cached " || text.text == "result" => Some(text),
            _ => None,
        });
        for result in result_runs {
            assert!(result.is_link, "REF \\h result is a navigation link");
            assert_eq!(
                result.hyperlink_anchor.as_deref(),
                Some("DestinationBookmark"),
                "ECMA-376 §17.16.5.51 \\h targets the referenced bookmark",
            );
        }
    }

    #[test]
    fn complex_pageref_hyperlink_and_plain_ref_boundaries_are_distinct() {
        let pageref = parse_p(
            r#"
              <w:r><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText xml:space="preserve"> PAGEREF PageBookmark \h </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              <w:r><w:t>7</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="end"/></w:r>
            "#,
            &StyleMap::parse(""),
        );
        let pageref_wire = serde_json::to_value(&pageref).expect("PAGEREF serializes");
        assert_eq!(
            pageref_wire["__complexFieldBoundaries"][0]["fieldType"],
            "pageRef"
        );
        assert_eq!(
            pageref_wire["__complexFieldBoundaries"][0]["hyperlinkAnchor"],
            "PageBookmark",
        );
        let page_number = first_run_json(&pageref, "text");
        assert_eq!(page_number["isLink"], true);
        assert_eq!(page_number["hyperlinkAnchor"], "PageBookmark");

        let plain_ref = parse_p(
            r#"
              <w:r><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText xml:space="preserve"> REF PlainBookmark </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              <w:r><w:t>plain result</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="end"/></w:r>
            "#,
            &StyleMap::parse(""),
        );
        let plain_wire = serde_json::to_value(&plain_ref).expect("plain REF serializes");
        assert_eq!(
            plain_wire["__complexFieldBoundaries"][0]["fieldType"],
            "ref"
        );
        assert!(
            plain_wire["__complexFieldBoundaries"][0]
                .get("hyperlinkAnchor")
                .is_none(),
            "REF without \\h is not a hyperlink",
        );
        let result = first_run_json(&plain_ref, "text");
        assert_eq!(result["isLink"], false);
        assert!(result.get("hyperlinkAnchor").is_none());
    }

    #[test]
    fn complex_field_boundaries_follow_paragraph_break_splitting() {
        let paragraph = parse_p(
            r#"
              <w:r><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText xml:space="preserve"> REF DestinationBookmark \h </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              <w:r><w:t>before break</w:t></w:r>
              <w:r><w:br w:type="page"/></w:r>
              <w:r><w:lastRenderedPageBreak/></w:r>
              <w:r><w:t>after break</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="end"/></w:r>
            "#,
            &StyleMap::parse(""),
        );

        let pieces = split_para_on_page_breaks(paragraph, false);
        let paragraphs: Vec<&DocParagraph> = pieces
            .iter()
            .filter_map(|piece| match piece {
                ParaPiece::Para(paragraph) => Some(paragraph),
                _ => None,
            })
            .collect();
        assert_eq!(paragraphs.len(), 2);
        assert_eq!(
            paragraphs[0].complex_field_boundaries,
            vec![ComplexFieldBoundaryWire {
                occurrence_id: 0,
                boundary: "start".to_string(),
                run_index: 0,
                field_type: "ref".to_string(),
                instruction: "REF DestinationBookmark \\h".to_string(),
                hyperlink_anchor: Some("DestinationBookmark".to_string()),
                locked: false,
            }],
        );
        assert_eq!(
            paragraphs[1].complex_field_boundaries,
            vec![ComplexFieldBoundaryWire {
                occurrence_id: 0,
                boundary: "end".to_string(),
                run_index: 1,
                field_type: "ref".to_string(),
                instruction: "REF DestinationBookmark \\h".to_string(),
                hyperlink_anchor: Some("DestinationBookmark".to_string()),
                locked: false,
            }],
            "the ignored lastRenderedPageBreak must not leave a stale boundary index",
        );
    }

    #[test]
    fn complex_field_start_moves_to_visible_chunk_after_leading_page_break() {
        let paragraph = parse_p(
            r#"
              <w:r><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText xml:space="preserve"> REF DestinationBookmark \h </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              <w:r><w:br w:type="page"/></w:r>
              <w:r><w:t>cached result</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="end"/></w:r>
            "#,
            &StyleMap::parse(""),
        );

        let pieces = split_para_on_page_breaks(paragraph, false);
        assert!(matches!(pieces.first(), Some(ParaPiece::PageBreak { .. })));
        let visible = pieces
            .iter()
            .find_map(|piece| match piece {
                ParaPiece::Para(paragraph) => Some(paragraph),
                _ => None,
            })
            .expect("visible paragraph after the leading page break");
        assert_eq!(
            visible.complex_field_boundaries,
            vec![
                ComplexFieldBoundaryWire {
                    occurrence_id: 0,
                    boundary: "start".to_string(),
                    run_index: 0,
                    field_type: "ref".to_string(),
                    instruction: "REF DestinationBookmark \\h".to_string(),
                    hyperlink_anchor: Some("DestinationBookmark".to_string()),
                    locked: false,
                },
                ComplexFieldBoundaryWire {
                    occurrence_id: 0,
                    boundary: "end".to_string(),
                    run_index: 1,
                    field_type: "ref".to_string(),
                    instruction: "REF DestinationBookmark \\h".to_string(),
                    hyperlink_anchor: Some("DestinationBookmark".to_string()),
                    locked: false,
                },
            ],
            "dropping the empty leading chunk must not orphan its complex-field start",
        );
    }

    #[test]
    fn private_run_typography_inherits_complete_underline_and_border_facts() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{W_NS}">
              <w:style w:type="character" w:styleId="Typographic">
                <w:rPr>
                  <w:u w:val="wave" w:themeColor="accent3" w:themeShade="55"/>
                  <w:bdr w:val="single" w:sz="8" w:space="0" w:color="auto" w:frame="1"/>
                </w:rPr>
              </w:style>
            </w:styles>"#,
        ));
        let paragraph = parse_p(
            r#"<w:r><w:rPr><w:rStyle w:val="Typographic"/></w:rPr><w:t>x</w:t></w:r>"#,
            &styles,
        );
        let wire = &first_run_json(&paragraph, "text")["__typographyAcquisition"];

        assert_eq!(wire["underline"]["val"]["value"], "wave");
        assert_eq!(wire["underline"]["themeColor"]["value"], "accent3");
        assert_eq!(wire["border"]["val"]["value"], "single");
        assert_eq!(wire["border"]["frame"]["value"], true);
    }

    #[test]
    fn malformed_required_and_enum_values_are_not_guessed() {
        let styles = StyleMap::parse("");
        let paragraph = parse_p(
            r#"<w:ins w:author="A"><w:r><w:rPr><w:u w:val="bogus"/><w:bdr w:sz="8"/></w:rPr><w:t>x</w:t></w:r></w:ins>"#,
            &styles,
        );
        let wire = &first_run_json(&paragraph, "text")["__typographyAcquisition"];

        assert_eq!(wire["underline"]["val"]["status"], "invalid");
        assert_eq!(wire["underline"]["val"]["raw"], "bogus");
        assert!(wire["underline"]["val"]["value"].is_null());
        assert_eq!(wire["border"]["val"]["status"], "missing");
        assert_eq!(wire["revision"]["id"]["status"], "missing");
    }

    #[test]
    fn invalid_ct_border_enums_remain_diagnostic_facts() {
        let styles = StyleMap::parse("");
        let paragraph = parse_p(
            r#"<w:r><w:rPr><w:bdr w:val="notABorder" w:themeColor="notATheme"/></w:rPr><w:t>x</w:t></w:r>"#,
            &styles,
        );
        let border = &first_run_json(&paragraph, "text")["__typographyAcquisition"]["border"];

        assert_eq!(border["val"]["status"], "invalid");
        assert_eq!(border["val"]["raw"], "notABorder");
        assert!(border["val"]["value"].is_null());
        assert_eq!(border["themeColor"]["status"], "invalid");
        assert_eq!(border["themeColor"]["raw"], "notATheme");
        assert!(border["themeColor"]["value"].is_null());
    }

    #[test]
    fn ruby_base_runs_after_the_first_continue_its_cell() {
        let styles = StyleMap::parse("");
        let paragraph = parse_p(
            r#"<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/>
              <w:hpsRaise w:val="18"/><w:hpsBaseText w:val="21"/><w:lid w:val="ja-JP"/></w:rubyPr>
              <w:rt><w:r><w:t>とうきょう</w:t></w:r></w:rt>
              <w:rubyBase><w:r><w:t>東</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>京</w:t></w:r></w:rubyBase>
            </w:ruby></w:r><w:r><w:t>後</w:t></w:r>"#,
            &styles,
        );
        let runs: Vec<serde_json::Value> = paragraph
            .runs
            .iter()
            .map(|run| serde_json::to_value(run).expect("run serializes"))
            .collect();
        assert_eq!(runs.len(), 3);
        assert!(runs[0]["ruby"].is_object());
        assert!(runs[0].get("__rubyBaseContinuation").is_none());
        assert_eq!(runs[1]["__rubyBaseContinuation"], true);
        assert!(runs[2].get("__rubyBaseContinuation").is_none());
    }

    #[test]
    fn ruby_private_wire_retains_alignment_metrics_language_and_rich_guide_runs() {
        let styles = StyleMap::parse("");
        let paragraph = parse_p(
            r#"<w:r><w:ruby>
              <w:rubyPr>
                <w:rubyAlign w:val="distributeSpace"/><w:hps w:val="12"/>
                <w:hpsBaseText w:val="12pt"/><w:hpsRaise w:val="3.6mm"/><w:lid w:val="ja-JP"/>
              </w:rubyPr>
              <w:rt><w:r><w:rPr><w:rFonts w:ascii="Yu Gothic"/><w:sz w:val="12"/>
                <w:b/><w:i/><w:color w:val="112233"/><w:lang w:val="ja-JP"/></w:rPr><w:t>かん</w:t></w:r></w:rt>
              <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
            </w:ruby></w:r>"#,
            &styles,
        );
        let ruby = &first_run_json(&paragraph, "text")["__typographyAcquisition"]["ruby"];

        assert_eq!(ruby["align"]["value"], "distributeSpace");
        assert_eq!(ruby["baseFontSizePt"]["value"], 12.0);
        assert!(
            (ruby["raisePt"]["value"].as_f64().expect("raise value") - 72.0 * 3.6 / 25.4).abs()
                < 1e-9
        );
        assert_eq!(ruby["language"]["value"], "ja-jp");
        assert_eq!(ruby["guideRuns"][0]["text"], "かん");
        assert_eq!(ruby["guideRuns"][0]["fontFamily"], "Yu Gothic");
        assert_eq!(ruby["guideRuns"][0]["fonts"]["ascii"], "Yu Gothic");
        assert_eq!(ruby["guideRuns"][0]["fontSizePt"], 6.0);
        assert_eq!(ruby["guideRuns"][0]["bold"], true);
        assert_eq!(ruby["guideRuns"][0]["italic"], true);
        assert_eq!(ruby["guideRuns"][0]["color"], "112233");
        assert_eq!(ruby["guideRuns"][0]["rtl"], false);
        assert_eq!(ruby["guideRuns"][0]["cs"], false);
        assert!(ruby["guideRuns"][0]["fontHint"].is_null());
        assert_eq!(ruby["guideRuns"][0]["lang"], "ja-jp");
        assert!(ruby["guideRuns"][0].get("langEastAsia").is_none());
        assert!(ruby.get("runFontSizePt").is_none());
    }

    #[test]
    fn ruby_guide_runs_resolve_their_own_language_axes() {
        // §17.3.2.20 w:lang through the guide run's cascade: defaults, the
        // character style, then direct formatting, axis by axis. The base
        // run's language is not part of it.
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"/></w:rPr></w:rPrDefault></w:docDefaults>
              <w:style w:type="character" w:styleId="G"><w:rPr><w:lang w:val="sr-Latn-RS"/></w:rPr></w:style>
            </w:styles>"#,
        );
        let guide = |properties: &str| {
            let paragraph = parse_p(
                &format!(
                    r#"<w:r><w:ruby><w:rubyPr/>
                      <w:rt><w:r><w:rPr>{properties}</w:rPr><w:t>r</w:t></w:r></w:rt>
                      <w:rubyBase><w:r><w:rPr><w:lang w:val="fr-FR" w:eastAsia="zh-CN"/></w:rPr><w:t>漢</w:t></w:r></w:rubyBase>
                    </w:ruby></w:r>"#
                ),
                &styles,
            );
            let guide = &first_run_json(&paragraph, "text")["__typographyAcquisition"]["ruby"]
                ["guideRuns"][0];
            ["lang", "langEastAsia", "langBidi", "langEastAsiaAutomatic"]
                .map(|key| guide.get(key).cloned().unwrap_or_default())
        };
        use serde_json::{json, Value::Null};
        assert_eq!(
            guide(""),
            [json!("en-us"), json!("ja-jp"), json!("ar-sa"), Null]
        );
        assert_eq!(
            guide(r#"<w:rStyle w:val="G"/><w:lang w:eastAsia="zh-TW"/>"#),
            [json!("sr-latn-rs"), json!("zh-tw"), json!("ar-sa"), Null]
        );
        // An axis named empty is automatic (TextRun::lang_east_asia_automatic).
        assert_eq!(guide(r#"<w:lang w:eastAsia=""/>"#)[3], json!(true));
    }

    #[test]
    fn right_vertical_ruby_keeps_the_size_of_the_run_that_holds_it() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="18"/></w:rPr></w:rPrDefault></w:docDefaults>
              <w:style w:type="character" w:styleId="Mid"><w:rPr><w:sz w:val="26"/></w:rPr></w:style>
            </w:styles>"#,
        );
        for (run_properties, expected) in [
            ("", 9.0),
            (r#"<w:rPr><w:rStyle w:val="Mid"/></w:rPr>"#, 13.0),
            (r#"<w:rPr><w:sz w:val="60"/></w:rPr>"#, 30.0),
        ] {
            let paragraph = parse_p(
                &format!(
                    r#"<w:r>{run_properties}<w:ruby>
                      <w:rubyPr><w:rubyAlign w:val="rightVertical"/><w:hps w:val="20"/><w:hpsBaseText w:val="80"/></w:rubyPr>
                      <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
                      <w:rubyBase><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>漢</w:t></w:r></w:rubyBase>
                    </w:ruby></w:r>"#
                ),
                &styles,
            );
            let run = first_run_json(&paragraph, "text");
            assert_eq!(run["fontSize"], 20.0);
            assert_eq!(
                run["__typographyAcquisition"]["ruby"]["runFontSizePt"],
                expected
            );
        }
    }

    #[test]
    fn ruby_guide_runs_keep_their_own_script_controls() {
        // The run holding the ruby is right-to-left; each w:rt run has its own
        // rtl, cs and rFonts hint.
        let styles = StyleMap::parse("");
        let paragraph = parse_p(
            r#"<w:r><w:rPr><w:rtl/></w:rPr><w:ruby>
              <w:rubyPr><w:hps w:val="12"/></w:rubyPr>
              <w:rt>
                <w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr><w:t>か</w:t></w:r>
                <w:r><w:rPr><w:rtl/></w:rPr><w:t>س</w:t></w:r>
                <w:r><w:rPr><w:cs/></w:rPr><w:t>ل</w:t></w:r>
              </w:rt>
              <w:rubyBase><w:r><w:rPr><w:rtl/></w:rPr><w:t>אב</w:t></w:r></w:rubyBase>
            </w:ruby></w:r>"#,
            &styles,
        );
        let runs =
            &first_run_json(&paragraph, "text")["__typographyAcquisition"]["ruby"]["guideRuns"];
        assert_eq!(runs[0]["rtl"], false);
        assert_eq!(runs[0]["cs"], false);
        assert_eq!(runs[0]["fontHint"], "eastAsia");
        assert_eq!(runs[1]["rtl"], true);
        assert_eq!(runs[1]["cs"], false);
        assert_eq!(runs[2]["rtl"], false);
        assert_eq!(runs[2]["cs"], true);
    }

    #[test]
    fn ruby_guide_runs_carry_complex_script_bold_and_italic() {
        let styles = StyleMap::parse("");
        let paragraph = parse_p(
            r#"<w:r><w:ruby>
              <w:rubyPr><w:hps w:val="12"/></w:rubyPr>
              <w:rt>
                <w:r><w:rPr><w:bCs/><w:iCs/><w:rtl/></w:rPr><w:t>س</w:t></w:r>
                <w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>a</w:t></w:r>
              </w:rt>
              <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
            </w:ruby></w:r>"#,
            &styles,
        );
        let runs =
            &first_run_json(&paragraph, "text")["__typographyAcquisition"]["ruby"]["guideRuns"];
        assert_eq!(runs[0]["boldCs"], true);
        assert_eq!(runs[0]["italicCs"], true);
        assert_eq!(runs[0]["bold"], false);
        assert_eq!(runs[1]["boldCs"], false);
        assert_eq!(runs[1]["italicCs"], false);
        assert_eq!(runs[1]["bold"], true);
    }

    #[test]
    fn invalid_hps_measure_lexemes_remain_invalid_in_private_ruby_wire() {
        let styles = StyleMap::parse("");
        for invalid in ["-0", "-0pt", "1.5", "1e2", "+12pt"] {
            let paragraph = parse_p(
                &format!(
                    r#"<w:r><w:ruby>
                      <w:rubyPr>
                        <w:hps w:val="{invalid}"/>
                        <w:hpsBaseText w:val="{invalid}"/>
                        <w:hpsRaise w:val="{invalid}"/>
                      </w:rubyPr>
                      <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
                      <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
                    </w:ruby></w:r>"#
                ),
                &styles,
            );
            let run = first_run_json(&paragraph, "text");
            let ruby = &run["__typographyAcquisition"]["ruby"];
            for metric in ["baseFontSizePt", "raisePt"] {
                assert_eq!(
                    ruby[metric]["status"], "invalid",
                    "{invalid:?} must remain invalid for {metric}"
                );
                assert!(ruby[metric]["value"].is_null());
            }
            assert_eq!(
                run["ruby"]["fontSizePt"], 5.0,
                "{invalid:?} hps must use the established half-font-size fallback"
            );
            assert!(
                run["ruby"].get("hpsRaisePt").is_none(),
                "{invalid:?} hpsRaise must remain absent from the public projection"
            );
        }
    }

    #[test]
    fn position_public_fallback_and_private_status_survive_serialization() {
        let styles = StyleMap::parse("");
        let invalid = parse_p(
            r#"<w:r><w:rPr><w:position w:val="1e2"/></w:rPr><w:t>x</w:t></w:r>"#,
            &styles,
        );
        let invalid = first_run_json(&invalid, "text");
        assert_eq!(invalid["position"], 0.0);
        assert_eq!(
            invalid["__typographyAcquisition"]["positionPt"]["status"],
            "invalid"
        );
        assert!(invalid["__typographyAcquisition"]["positionPt"]["value"].is_null());

        let valid = parse_p(
            r#"<w:r><w:rPr><w:position w:val="-3.6mm"/></w:rPr><w:t>x</w:t></w:r>"#,
            &styles,
        );
        let valid = first_run_json(&valid, "text");
        let expected = -72.0 * 3.6 / 25.4;
        assert!((valid["position"].as_f64().expect("public position") - expected).abs() < 1e-9);
        assert!(
            (valid["__typographyAcquisition"]["positionPt"]["value"]
                .as_f64()
                .expect("private position")
                - expected)
                .abs()
                < 1e-9
        );
    }

    #[test]
    fn paragraph_private_wire_retains_bar_and_complete_ct_border_attributes() {
        let styles = StyleMap::parse("");
        let paragraph = parse_p(
            r#"<w:pPr><w:pBdr>
              <w:top w:val="single" w:sz="8"/>
              <w:between w:val="dashed" w:space="3"/>
              <w:bar w:val="double" w:color="Auto" w:themeColor="accent4"
                     w:themeTint="44" w:themeShade="22" w:sz="16" w:space="1"
                     w:shadow="1" w:frame="0"/>
            </w:pBdr></w:pPr><w:r><w:t>x</w:t></w:r>"#,
            &styles,
        );
        let json = serde_json::to_value(paragraph).expect("paragraph serializes");
        let borders = &json["__paragraphTypographyAcquisition"]["borders"];

        assert_eq!(borders["top"]["val"]["value"], "single");
        assert_eq!(borders["between"]["spacePt"]["value"], 3.0);
        assert_eq!(borders["bar"]["val"]["value"], "double");
        assert_eq!(borders["bar"]["themeTint"]["value"], "44");
        assert_eq!(borders["bar"]["themeShade"]["value"], "22");
        assert_eq!(borders["bar"]["sizePt"]["value"], 2.0);
        assert_eq!(borders["bar"]["shadow"]["value"], true);
    }
}
