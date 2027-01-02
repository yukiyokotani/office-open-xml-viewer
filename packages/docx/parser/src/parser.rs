use ooxml_common::blip::{
    blip_embed_rid, mime_from_ext, parse_blip_duotone, parse_blip_effects, parse_src_rect,
    svg_blip_rid, BlipEffect, Duotone,
};
use ooxml_common::depth::{parse_guarded, DepthGuard};
use ooxml_common::drawing::{parse_xsd_bool, DrawingGroupSpec, DrawingGroupTransform, DrawingRect};
use ooxml_common::fill::{parse_fill_rect, parse_tile};
use ooxml_common::ns::{attr_ns, is_w_ns, is_wp_ns, math, relationships, wordprocessingml};
use ooxml_common::package_session::PackageEntryStream;
use ooxml_common::rels::{
    parse_raw_targets as parse_rels, parse_rels as parse_opc_rels, relationship_part_path,
    resolve_part_name, RelTarget, TargetMode,
};
use ooxml_common::resource::OoxmlFormat;
use ooxml_common::retained_package::{
    read_zip_bytes, read_zip_string, FormatPackage, RetainedPackage,
};
use ooxml_common::xml_node::child as vml_direct_child;
use ooxml_common::xml_node::{attr_flag, parse_st_on_off as parse_on_off};
// Production parses go through `ooxml_common::depth::parse_guarded` (depth-guarded
// before retaining a DOM). The `XmlDoc` alias survives only for
// the in-module unit tests, which parse trusted, hand-written fixtures directly.
use crate::chartex_choice::{self, Verdict, CHARTEX_NS, CHARTEX_REL};
#[cfg(test)]
use roxmltree::Document as XmlDoc;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::io::BufReader;
use std::rc::Rc;
use std::sync::Arc;

use crate::break_line_source::BreakLineSource;
use crate::chart_compatibility::apply_word_classic_chart_space_frame;
use crate::document_projector::{DocumentBodyPlan, DocumentBodyProjector};
use crate::final_view::{source_element, BlockElements, BodyBlocks, RevisionView};
use crate::move_ranges::{is_paired_move, with_paired_moves, MoveRanges, PairedMoves};
use crate::numbering::{
    validate_level_definitions, validate_paragraph_ilvls, LevelDef, NumberingMap, ResolvedLabel,
    WORD_ILVL_ERROR_PREFIX,
};
use crate::ref_bookmark_flow::{
    apply_matching_leading_break, LeadingBreakCollector, RefInstructionCollector,
};
use crate::styles::{
    apply_direct_para, apply_indents, apply_para, apply_run, merge_cond_layers, merge_raw_borders,
    merge_tab_stops, merge_table_margin_layer, parse_para_fmt, parse_run_fmt, CondFmt, EdgeBorder,
    ParaFmt, RawTblBorders, RunFmt, StyleMap, UNDECLARED_FONT,
};
use crate::types::*;
use crate::xml_util::*;
use docx_model::origins::{FinalViewPlaces, OriginIndex, ParagraphOrigin, RunOrigin, SourcePart};
use docx_model::paragraph_breaks::{
    remove_rendered_page_hints, split_para_on_page_breaks, ParaPiece,
};
pub(crate) use docx_model::StreamedDocumentUnit;

#[cfg(test)]
#[path = "parser/fail_closed_tests.rs"]
mod fail_closed_tests;
#[cfg(test)]
#[path = "parser/relationship_target_tests.rs"]
mod relationship_target_tests;
#[cfg(test)]
#[path = "parser/word_ilvl_integration_tests.rs"]
mod word_ilvl_integration_tests;

mod anchors;
mod body_cursor;
mod charts;
mod diagnostics;
mod drawing;
mod drawing_color;
mod drawing_group;
mod drawing_paint;
mod font_table;
mod notes;
mod page_background;
mod page_breaks;
mod parts;
mod picture;
mod review;
mod sections;
mod settings;
mod shape;
mod shape_text;
mod story;
mod table_sequences;
mod tables;
mod theme;
mod vml_anchor;
mod vml_fill;
#[path = "parser/vml_geometry.rs"]
mod vml_geometry;
#[path = "parser/vml_group.rs"]
mod vml_group;
mod vml_image;
mod vml_picture;
mod vml_shape;
mod vml_shape_type;
mod vml_style;
mod vml_text_style;

use anchors::*;
use body_cursor::*;
use charts::*;
use diagnostics::*;
use drawing::*;
use drawing_color::*;
use drawing_group::*;
use drawing_paint::*;
use font_table::*;
use notes::*;
use page_breaks::*;
use parts::*;
use picture::*;
use review::*;
use sections::*;
use settings::*;
use shape::*;
use shape_text::*;
use story::*;
use table_sequences::*;
use tables::*;
use theme::*;
use vml_anchor::*;
use vml_picture::*;
use vml_shape::*;
use vml_shape_type::*;
use vml_style::*;

#[cfg(test)]
pub(crate) use body_cursor::parse_streamed;
pub(crate) use body_cursor::{parse_streamed_compatible, DocxViewsCursor, StreamedUnit};
pub(crate) use drawing::{docx_understands_drawing_ns, story_bounded_descendants};
pub(crate) use review::W15_NS;

const DEFAULT_FONT_SIZE: f64 = 10.0; // pt fallback

/// DOCX-local adapter over one owned, validated package session. Every public
/// call owns one explicit operation. Focused parser tests lazily receive a
/// compatibility operation while using the same bounded decoder path.
pub(crate) struct Zip {
    package: RetainedPackage,
}

impl Zip {
    #[cfg(test)]
    pub(crate) fn new(source: std::io::Cursor<Vec<u8>>) -> Result<Self, String> {
        open_zip(source.into_inner())
    }
}

impl FormatPackage for Zip {
    const FORMAT: OoxmlFormat = OoxmlFormat::Docx;
    #[cfg(test)]
    const COMPATIBILITY_OPERATION: Option<&'static str> = Some("docx-parser-compat");
    #[cfg(not(test))]
    const COMPATIBILITY_OPERATION: Option<&'static str> = None;

    fn from_retained(package: RetainedPackage) -> Self {
        Self { package }
    }

    fn retained(&self) -> &RetainedPackage {
        &self.package
    }

    fn retained_mut(&mut self) -> &mut RetainedPackage {
        &mut self.package
    }
}

fn open_document_body_blocks(
    zip: &mut Zip,
    environment: &DocumentParseEnvironment,
) -> Result<BodyBlocks<BufReader<PackageEntryStream>>, String> {
    let operation = zip.operation()?;
    let reporter = operation.limit_reporter()?;
    let stream = operation.open_entry(DOCUMENT_PART)?;
    Ok(BodyBlocks::new(
        DocumentBodyProjector::new(
            BufReader::new(stream),
            Some(reporter),
            Rc::clone(&environment.renderable_chartex_rids),
        ),
        &environment.revision_view,
    ))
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

/// Open a docx ZIP container without OPC admission.
#[cfg(test)]
pub(crate) fn open_zip(data: Vec<u8>) -> Result<Zip, String> {
    Zip::open_container(data, None, None)
}

/// Test fixtures build packages through the public admission boundary, so each
/// synthetic ZIP must carry the OPC Media Types stream.
#[cfg(test)]
pub(crate) fn write_test_content_types<W: std::io::Write + std::io::Seek>(
    writer: &mut zip::ZipWriter<W>,
) {
    use std::io::Write;
    writer
        .start_file(
            ooxml_common::opc::CONTENT_TYPES_ITEM,
            zip::write::SimpleFileOptions::default(),
        )
        .expect("test fixture writes to an in-memory ZIP");
    writer
        .write_all(
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#,
        )
        .expect("test fixture writes to an in-memory ZIP");
}

/// Parse a docx from raw archive bytes. Thin wrapper that opens a fresh
/// [`Zip`] (owning a copy of `data`) and delegates to [`parse`]. Kept so the
/// free `parse_docx` WASM entry point and the native `parse_docx_native` path
/// keep their `&[u8]` signature; the stateful `DocxArchive` handle calls
/// [`parse`] directly on its retained archive to avoid re-opening it per call.
///
/// Input that is not a WordprocessingML package is rejected by
/// [`FormatPackage::open_package`].
#[cfg(any(test, not(target_arch = "wasm32")))]
pub fn parse_from_bytes(data: &[u8]) -> Result<Document, String> {
    parse_from_bytes_with_limits(data, None, None, "parse")
}

#[cfg(any(test, not(target_arch = "wasm32")))]
pub(crate) fn parse_from_bytes_with_limits(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
    operation: &str,
) -> Result<Document, String> {
    let mut zip = Zip::open_package(
        data.to_vec(),
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        None,
        None,
    )?;
    zip.run_operation(operation, parse)
}

pub(crate) fn parse_from_bytes_streamed_with_limits(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
    operation: &str,
) -> Result<Document, String> {
    let mut zip = Zip::open_package(
        data.to_vec(),
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        None,
        None,
    )?;
    zip.run_operation(operation, parse_streamed_compatible)
}

struct DocumentParseEnvironment {
    style_references: Vec<String>,
    rels_xml: String,
    rel_map: HashMap<String, String>,
    /// `word/_rels/document.xml.rels` with TargetMode retained, for resolving
    /// the parts the main document part references.
    relationships: BTreeMap<String, RelTarget>,
    style_map: StyleMap,
    num_map: NumberingMap,
    theme: ThemeColors,
    media_map: HashMap<String, String>,
    chart_map: ChartMap,
    renderable_chartex_rids: Rc<HashSet<String>>,
    document_settings: Option<crate::types::DocumentSettings>,
    page_layout_settings: Option<crate::types::PageLayoutSettingsWire>,
    note_layout_settings: Option<crate::types::NoteLayoutSettingsWire>,
    special_note_references: SpecialNoteReferences,
    even_and_odd_headers: bool,
    /// ECMA-376 §17.15.1.26 `w:displayBackgroundShape` (CT_OnOff; absent is
    /// off): whether the §17.2.1 document background is shown.
    display_background_shape: bool,
    /// §17.15.1.20 theme colour mapping for WordprocessingML colour references.
    color_scheme_mapping: page_background::ColorSchemeMapping,
    /// The acquired §17.2.1 background, set by the document-part pass.
    page_background: Option<PageBackgroundWire>,
    word_ilvl_error: Option<String>,
    /// The view of tracked changes this parse builds (`final_view`).
    revision_view: Rc<RevisionView>,
}

/// Every referenced story uses the same paragraph number parser. Validate its
/// selected MC content before any story loader can turn a bad lexical value
/// into the level-0 fallback. A textbox is nested inside one of those parts.
///
/// The same read tells whether a header or footer has a STYLEREF field
/// (`style_references`).
fn validate_referenced_story_ilvls(
    zip: &mut Zip,
    rels_xml: &str,
    names_styles: &mut bool,
) -> Option<String> {
    let mut visited = HashSet::new();
    let mut error = None;
    for rel in parse_opc_rels(rels_xml).into_values() {
        if rel.mode != TargetMode::Internal
            || !rel
                .relationship_type
                .as_deref()
                .is_some_and(is_story_relationship_type)
        {
            continue;
        }
        let Some(path) = rel.resolve_part(DOCUMENT_PART) else {
            continue;
        };
        if !visited.insert(path.clone()) {
            continue;
        }
        let Ok(xml) = read_zip_string(zip, &path) else {
            continue;
        };
        *names_styles |= rel
            .relationship_type
            .as_deref()
            .is_some_and(|kind| kind.ends_with("/header") || kind.ends_with("/footer"))
            && crate::style_references::in_story(&xml);
        if error.is_some() || !xml.contains("ilvl") {
            continue;
        }
        error = parse_guarded(&xml)
            .ok()
            .and_then(|document| validate_paragraph_ilvls(document.root_element()).err());
    }
    error
}

/// Load document-wide package dependencies once. Both the compatibility
/// materializer and the bounded body cursor consume this exact environment, so
/// styles, numbering, theme, relationships, and settings cannot drift between
/// the two acquisition paths.
fn load_document_parse_environment(zip: &mut Zip) -> DocumentParseEnvironment {
    let rels_xml = read_zip_string(zip, "word/_rels/document.xml.rels").unwrap_or_default();
    let rel_map = parse_rels(&rels_xml);
    let relationships = parse_opc_rels(&rels_xml);

    // Styles are referenced from the document relationships (Target may be
    // "styles.xml" or "styles2.xml"). Fall back to "word/styles.xml" for old files.
    let styles_path =
        find_rel_part(&rels_xml, "styles").unwrap_or_else(|| Some("word/styles.xml".to_string()));
    let styles_xml = read_part_string(zip, styles_path.as_deref()).unwrap_or_default();
    let mut names_styles = false;
    let story_error = validate_referenced_story_ilvls(zip, &rels_xml, &mut names_styles);
    let mut style_references = Vec::new();
    let mut word_ilvl_error = parse_guarded(&styles_xml).ok().and_then(|document| {
        if names_styles {
            style_references = crate::style_references::styles(document.root_element());
        }
        validate_paragraph_ilvls(document.root_element()).err()
    });
    let mut style_map = StyleMap::parse_part(
        &styles_xml,
        styles_path.as_deref().unwrap_or("word/styles.xml"),
    );

    let numbering_path = find_rel_part(&rels_xml, "numbering")
        .unwrap_or_else(|| Some("word/numbering.xml".to_string()));
    // The numbering part has its OWN relationships (Part 2 §6.5.2.3), needed to
    // resolve `<w:numPicBullet>` image r:ids (§17.9.26). Resolve them the same
    // way headers/footers do their per-part media, so a non-default numbering
    // target (e.g. "numbering2.xml") still finds its sibling rels.
    let numbering_media_map = numbering_path
        .as_deref()
        .map(|path| load_part_media_map(zip, path))
        .unwrap_or_default();
    let numbering_xml = read_part_string(zip, numbering_path.as_deref()).unwrap_or_default();
    if word_ilvl_error.is_none() {
        word_ilvl_error = parse_guarded(&numbering_xml).ok().and_then(|document| {
            validate_level_definitions(document.root_element())
                .and_then(|()| validate_paragraph_ilvls(document.root_element()))
                .err()
        });
    }
    word_ilvl_error = word_ilvl_error.or(story_error);
    let mut num_map = NumberingMap::parse(&numbering_xml, &numbering_media_map);
    style_map.referenced = !style_references.is_empty();
    num_map.records_references = style_map.referenced;
    // Picture bullets are sized from their picture's natural size
    // (`picture_bullet`); read each distinct media part once.
    let mut natural_sizes: HashMap<String, Option<(f64, f64)>> = HashMap::new();
    num_map.resolve_picture_bullet_natural_sizes(|path| {
        *natural_sizes.entry(path.to_string()).or_insert_with(|| {
            read_zip_bytes(zip, path)
                .ok()
                .and_then(|bytes| crate::picture_bullet::natural_size_pt(&bytes))
        })
    });
    // §17.9.23 — fold each `<w:lvl><w:pStyle>` backlink into its style's
    // numbering level, now that both parts exist (see the method doc).
    style_map.resolve_numbering_level_backlinks(&num_map);

    // Theme is referenced by a relationship with Type ending in "/theme" — resolve
    // it against the main part and parse the clrScheme.
    let theme_relationship = find_rel_part(&rels_xml, "theme");
    let mut theme = match &theme_relationship {
        Some(path) => read_part_string(zip, path.as_deref())
            .map(|xml| ThemeColors::parse(&xml))
            .unwrap_or_else(|_| ThemeColors {
                format_scheme_present: true,
                ..ThemeColors::default()
            }),
        None => ThemeColors::default(),
    };
    if let Some(Some(theme_path)) = theme_relationship.as_ref() {
        let rels_path = relationship_part_path(theme_path);
        if let Ok(theme_rels_xml) = read_zip_string(zip, &rels_path) {
            theme.chart_images.insert_part_relationships(
                ooxml_common::chart::ChartImageSource::Theme,
                theme_path,
                &theme_rels_xml,
            );
        }
    }

    // §17.15.1.88 w:themeFontLang — when the theme leaves a cs typeface empty,
    // the settings' bidi language decides the actual complex-script face.
    let settings_path = find_rel_part(&rels_xml, "settings")
        .unwrap_or_else(|| Some("word/settings.xml".to_string()));
    let mut document_settings: Option<crate::types::DocumentSettings> = None;
    let mut page_layout_settings: Option<crate::types::PageLayoutSettingsWire> = None;
    let mut note_layout_settings: Option<crate::types::NoteLayoutSettingsWire> = None;
    let mut special_note_references = SpecialNoteReferences::default();
    // §17.10.1 even/odd headers is a settings.xml flag (not a sectPr property), so
    // capture it here and stamp it onto the section below.
    let mut even_and_odd_headers = false;
    let mut display_background_shape = false;
    let mut color_scheme_mapping = page_background::ColorSchemeMapping::default();
    if let Ok(settings_xml) = read_part_string(zip, settings_path.as_deref()) {
        if let Some(langs) = parse_theme_font_langs(&settings_xml) {
            theme.apply_theme_font_langs(&langs);
        }
        document_settings = parse_document_settings(&settings_xml);
        page_layout_settings = parse_page_layout_settings(&settings_xml);
        (note_layout_settings, special_note_references) = parse_note_layout_settings(&settings_xml);
        even_and_odd_headers = parse_even_and_odd_headers(&settings_xml);
        if let Ok(settings) = parse_guarded(&settings_xml) {
            let root = settings.root_element();
            display_background_shape = bool_prop(root, "displayBackgroundShape").unwrap_or(false);
            color_scheme_mapping = page_background::ColorSchemeMapping::parse(root);
            style_map.math_settings = crate::math::MathSettings::read(root);
            style_map.keeps_space_of_same_style_in_tables =
                keeps_space_of_same_style_in_tables(root, document_settings.as_ref());
        }
    }

    style_map.zero_frame_y_is_inline = document_settings
        .as_ref()
        .and_then(|settings| settings.compatibility_mode)
        .is_none_or(|mode| mode < 15);

    // §17.7.2 docDefaults East Asian language: it selects the kinsoku tables
    // the renderer applies (§17.3.1.16 names the language's default sets).
    if let Some(language) = style_map.doc_default_east_asia_language() {
        document_settings
            .get_or_insert_with(Default::default)
            .east_asia_language = Some(language.to_string());
    }

    // ECMA-376 §17.7.2 — record the document default run fonts on the theme so
    // text-box paragraphs (extract_simple_paragraph_text) can inherit them when a
    // run sets no explicit ascii/eastAsia typeface, exactly like body runs do via
    // their base_run. `resolve_para(None, None)` is the docDefaults + default
    // paragraph style ("Normal") chain — the same baseline the body resolves.
    {
        let (_def_para, def_run) = style_map.resolve_para(None, None);
        theme.set_default_run_fonts(def_run.font_family_ascii, def_run.font_family_east_asia);
    }
    let theme = theme;

    let media_map = load_media_map(zip, &relationships, DOCUMENT_PART);

    // ECMA-376 §21.2 — pre-resolve every chart part referenced from the document
    // relationships into the shared `ChartModel`, keyed by the SAME rId a
    // `<c:chart r:id>` in a `<w:drawing>` uses. Mirrors `load_media_map`: the
    // model is resolved here (needs `zip` + the theme, neither of which is
    // threaded through the run walk) and looked up by rId during drawing parse.
    let chart_map = load_chart_map(zip, &relationships, DOCUMENT_PART, &theme);

    DocumentParseEnvironment {
        rels_xml,
        rel_map,
        relationships,
        style_map,
        num_map,
        theme,
        media_map,
        renderable_chartex_rids: Rc::clone(&chart_map.renderable_chartex_rids),
        chart_map,
        document_settings,
        page_layout_settings,
        note_layout_settings,
        special_note_references,
        even_and_odd_headers,
        display_background_shape,
        color_scheme_mapping,
        page_background: None,
        style_references,
        word_ilvl_error,
        revision_view: Rc::new(RevisionView::markup()),
    }
}

impl DocumentParseEnvironment {
    /// Acquire the §17.2.1 document background from its element. Runs once,
    /// after settings, theme and document relationships are loaded.
    fn acquire_page_background(
        &mut self,
        node: roxmltree::Node,
        diagnostics: &mut Vec<ParseDiagnostic>,
    ) {
        self.page_background = page_background::parse_page_background(
            node,
            self.display_background_shape,
            page_background::PageBackgroundContext {
                mapping: &self.color_scheme_mapping,
                theme: &self.theme,
                style_map: &self.style_map,
                num_map: &mut self.num_map,
                media_map: &self.media_map,
                chart_map: &self.chart_map,
                rel_map: &self.rel_map,
            },
            diagnostics,
        );
    }
}

pub fn parse(zip: &mut Zip) -> Result<Document, String> {
    parse_markup_view(zip).map(|(document, _)| document)
}

/// The document as shown without tracked changes, for a text projection.
pub(crate) fn parse_final_view(zip: &mut Zip) -> Result<Document, String> {
    let (markup, needs_final_view) = parse_markup_view(zip)?;
    if !needs_final_view {
        return Ok(markup);
    }
    let failed = |failure: DocumentCursorFailure| failure.error;
    let mut cursor =
        DocxBodyCursor::start_final_view(zip, SourceBlocks::default()).map_err(failed)?;
    drain_cursor(zip, &mut cursor).map_err(failed)
}

/// The markup view, and whether the final view is a model of its own.
fn parse_markup_view(zip: &mut Zip) -> Result<(Document, bool), String> {
    let mut environment = load_document_parse_environment(zip);
    if let Some(error) = environment.word_ilvl_error.take() {
        return Err(error);
    }
    let rel_map = &environment.rel_map;
    let relationships = &environment.relationships;
    let style_map = &environment.style_map;
    let num_map = &mut environment.num_map;
    let theme = &environment.theme;
    let media_map = &environment.media_map;
    let chart_map = &environment.chart_map;
    let even_and_odd_headers = environment.even_and_odd_headers;

    // RB7 partial degradation: `word/document.xml` is the body part. When it
    // can't be read (missing / zip error) or parsed (malformed / a `<w:body>`
    // that isn't there), don't fail the whole `parse()` with an opaque error —
    // return a Document that still "opens" as a placeholder (empty body, the
    // theme-derived fonts we can compute without the body) carrying a part-tagged
    // `parse_error`, so the viewer shows a visible "this document is corrupt"
    // page instead of nothing. A healthy document.xml takes the normal path and
    // is byte-for-byte unchanged (`parse_error` stays `None`).
    let doc_xml = match read_zip_string(zip, "word/document.xml") {
        Ok(xml) => xml,
        Err(e) => {
            return Ok((
                degraded_document(theme, format!("word/document.xml: {e}")),
                false,
            ))
        }
    };
    // Bound lexical nesting before the recursive DOM parser. A crossing latches
    // a resource failure even for malformed XML; only in-budget content errors
    // follow the established degradation path.
    let xml_doc = match parse_guarded(&doc_xml) {
        Ok(doc) => doc,
        Err(e) => {
            return Ok((
                degraded_document(theme, format!("word/document.xml: {e}")),
                false,
            ))
        }
    };
    validate_paragraph_ilvls(xml_doc.root_element())?;
    let revision_view = Rc::clone(&environment.revision_view);
    revision_view.observe_block(
        BlockElements::of(doc_xml.as_bytes()),
        xml_doc.root_element(),
    );
    // ECMA-376 Part 3 §9.1 requires a MustUnderstand mismatch to be signaled
    // but does not mandate the mechanism. Library policy, not an Office
    // observation: a mismatch on the processed MCE path means the part cannot
    // be read as authored, so it is a parse failure of that part, listed in
    // `partFailures`. This is the one rule for every such mismatch: the
    // streamed body projector (the production path) fails `word/document.xml`
    // for any namespace, and the XLSX worksheet projector fails its sheet the
    // same way. It is not an omission warning: the renderable ChartEx set comes
    // from the package, never from a caller's chart-module opt-out. Native and
    // streamed parsing agree here rather than substituting a picture or
    // dropping the run. `run_operation` still lets a poisoned resource session
    // win.
    if let Err(error) = chartex_choice::validate_selected_chartex_must_understand(
        xml_doc.root_element(),
        &chart_map.renderable_chartex_rids,
    ) {
        return Ok((
            degraded_document(theme, format!("word/document.xml: {error}")),
            false,
        ));
    }

    let body_node = match xml_doc
        .root_element()
        .descendants()
        .find(|n| n.tag_name().name() == "body")
    {
        Some(n) => n,
        None => {
            return Ok((
                degraded_document(theme, "word/document.xml: no <w:body> element".to_string()),
                false,
            ))
        }
    };

    let sect_pr = body_node
        .children()
        .rfind(|n| n.is_element())
        .filter(|n| n.tag_name().name() == "sectPr");

    let (mut section, _body_refs) = parse_section(sect_pr, rel_map);
    // §17.10.1 — the even/odd-headers toggle lives in settings.xml,
    // not the sectPr; apply the document-wide flag captured above.
    section.even_and_odd_headers = even_and_odd_headers;

    // ECMA-376 §17.10.1 — header/footer references inherit across sections, but
    // each section keeps its OWN effective set (a "first" footer declared on the
    // title section must not be overwritten by a later section's "first" footer).
    // Resolve every section's inherited reference snapshot in document order, then
    // load each from the package. The body-level (last) sectPr's snapshot drives
    // `Document.headers/footers`; every non-final section's snapshot is stamped on
    // its `SectionBreak` marker (in `parse_body_elements`) so the renderer can pick
    // the active section's header/footer per page. (The previous single global
    // accumulation collapsed all sections into one set, dropping section 0's
    // first-page footer — e.g. sample-13's "DOI: …" line — and its titlePg flag.)
    let section_snapshots = resolve_section_refs(body_node, rel_map);
    let body_level_sect_id = sect_pr.map(|n| n.id());

    // Load each section's snapshot into a per-node resolved set. The body-level
    // sectPr's resolved set is held out for Document.headers/footers.
    let mut section_hf: HashMap<roxmltree::NodeId, ResolvedSectionHf> = HashMap::new();
    let mut body_headers = HeadersFooters::default();
    let mut body_footers = HeadersFooters::default();
    let mut story_diagnostics = Vec::new();
    for (node_id, refs, title_page) in &section_snapshots {
        let delta = section_character_grid_delta_pt(body_node.document().get_node(*node_id));
        let (headers, footers) = with_character_grid_delta(delta, || {
            let headers = load_header_footer_set(
                zip,
                relationships,
                &environment.revision_view,
                &refs.headers,
                "hdr",
                style_map,
                num_map,
                theme,
                &mut story_diagnostics,
            );
            let footers = load_header_footer_set(
                zip,
                relationships,
                &environment.revision_view,
                &refs.footers,
                "ftr",
                style_map,
                num_map,
                theme,
                &mut story_diagnostics,
            );
            (headers, footers)
        });
        if Some(*node_id) == body_level_sect_id {
            body_headers = headers;
            body_footers = footers;
        } else {
            section_hf.insert(
                *node_id,
                ResolvedSectionHf {
                    headers,
                    footers,
                    title_page: *title_page,
                },
            );
        }
    }

    // The sectPr of every body section, in body order (one scan for the
    // character grids below and the note numbering after the body).
    let body_section_properties: Vec<_> = body_children_with_cover_breaks(body_node)
        .into_iter()
        .filter_map(|(block, _)| body_block_section_properties(block))
        .collect();
    let section_character_deltas = body_section_properties
        .iter()
        .map(|sect_pr| section_character_grid_delta_pt(Some(*sect_pr)))
        .collect();
    let (body, diagnostics) = parse_body_elements_with_diagnostics(
        body_node,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        &section_hf,
        StoryFlow::MainBody {
            split_pg_break_and_para_mark: environment
                .document_settings
                .as_ref()
                .and_then(|settings| settings.split_pg_break_and_para_mark)
                == Some(true),
            lone_break_split_mark: lone_break_split_mark(environment.document_settings.as_ref()),
            white_paper: page_background_is_white_paper(
                environment.display_background_shape,
                xml_doc.root_element().children().find(|node| {
                    is_w_ns(node.tag_name().namespace()) && node.tag_name().name() == "background"
                }),
            ),
        },
        section_character_deltas,
    );
    // Match the cursor's acquisition order: section stories precede the
    // §17.2.1 background, which precedes body facts; notes are acquired in
    // finish_document after both.
    if let Some(background) = xml_doc
        .root_element()
        .children()
        .find(|node| is_w_ns(node.tag_name().namespace()) && node.tag_name().name() == "background")
    {
        environment.acquire_page_background(background, &mut story_diagnostics);
    }
    story_diagnostics.extend(diagnostics);
    let diagnostics = story_diagnostics;
    let final_section_ordinal = body
        .iter()
        .filter(|element| matches!(element, BodyElement::SectionBreak { .. }))
        .count();
    section.section_placement = Some(Box::new(section_placement_wire(
        sect_pr,
        format!("section:{final_section_ordinal}"),
    )));

    // Track-changes events live inline in the body XML; do a second pass to
    // surface them as a flat list with author/date metadata. The body parse
    // above already merged the run text transparently — this gives consumers
    // (MCP / agents) the revision metadata without disturbing rendering.
    let revisions = collect_revisions(body_node);
    let mut environment = environment;
    attach_section_note_numbering(
        &mut environment.note_layout_settings,
        body_section_properties
            .into_iter()
            .map(section_note_numbering_wire)
            .collect(),
    );

    let document = finish_document(
        zip,
        environment,
        section,
        body,
        body_headers,
        body_footers,
        revisions,
        diagnostics,
    )?;
    Ok((document, revision_view.needs_final_view()))
}

#[allow(clippy::too_many_arguments)]
fn finish_document(
    zip: &mut Zip,
    environment: DocumentParseEnvironment,
    section: SectionProps,
    body: Vec<BodyElement>,
    headers: HeadersFooters,
    footers: HeadersFooters,
    revisions: Vec<crate::types::DocxRevision>,
    diagnostics: Vec<ParseDiagnostic>,
) -> Result<Document, String> {
    // Notes, comments and separator stories are parsed here, after the body:
    // their character-unit indents (`resolve_character_unit_indents`) use the
    // final section's character grid.
    let delta = character_grid_delta_pt(
        section.doc_grid_type.as_deref(),
        section.doc_grid_char_space,
    );
    with_character_grid_delta(delta, || {
        finish_document_in_final_section(
            zip,
            environment,
            section,
            body,
            headers,
            footers,
            revisions,
            diagnostics,
        )
    })
}

#[allow(clippy::too_many_arguments)]
fn finish_document_in_final_section(
    zip: &mut Zip,
    mut environment: DocumentParseEnvironment,
    section: SectionProps,
    body: Vec<BodyElement>,
    headers: HeadersFooters,
    footers: HeadersFooters,
    revisions: Vec<crate::types::DocxRevision>,
    mut diagnostics: Vec<ParseDiagnostic>,
) -> Result<Document, String> {
    let major_font = environment.theme.theme_font("major", "latin");
    let minor_font = environment.theme.theme_font("minor", "latin");
    // ECMA-376 §17.6.5 defines the document-grid character pitch relative to
    // the Normal style's resolved run size. Capture it before the style graph
    // is consumed so layout never has to infer it from body content.
    let normal_style_font_size_pt = environment
        .style_map
        .resolve_normal_paragraph_style()
        .1
        .font_size
        .unwrap_or(DEFAULT_FONT_SIZE);
    let default_paragraph_style_id = default_paragraph_style_id(&environment.style_map);

    // ECMA-376 §17.8.3.10: font family classification from fontTable.xml.
    // Resolve via relationship (Type ending in "/fontTable"); fall back to
    // "word/fontTable.xml" for documents that omit the relationship.
    let font_table_path = find_rel_part(&environment.rels_xml, "fontTable")
        .unwrap_or_else(|| Some("word/fontTable.xml".to_string()));
    let font_table_xml = read_part_string(zip, font_table_path.as_deref()).unwrap_or_default();
    let (
        mut font_family_classes,
        font_family_pitches,
        font_family_charsets,
        mut font_family_panoses,
        font_family_code_pages,
        font_family_alt_names,
    ) = parse_font_table(&font_table_xml);
    if environment
        .style_map
        .doc_default_east_asia_font()
        .is_some_and(|font| {
            is_east_asian_font(font, &font_family_charsets, &font_family_code_pages)
        })
    {
        environment
            .document_settings
            .get_or_insert_with(Default::default)
            .east_asian_default_font = true;
    }
    // The font of undeclared slots may be missing from the font table, as the
    // document does not name it; its fallback is a serif font all the same.
    if environment.style_map.has_undeclared_font() {
        font_family_classes
            .entry(UNDECLARED_FONT.to_string())
            .or_insert_with(|| "roman".to_string());
    }
    environment
        .theme
        .fill_missing_panoses(&mut font_family_panoses);
    // ECMA-376 §17.8.3.3-.6 — embedded fonts. The `<w:embed*>` r:ids resolve
    // through the fontTable part's OWN relationships (Part 2 §6.5.2.3).
    let embedded_fonts = font_table_path
        .as_deref()
        .map(|path| {
            let font_rels_xml =
                read_zip_string(zip, &relationship_part_path(path)).unwrap_or_default();
            let mut fonts =
                parse_embedded_fonts(&font_table_xml, &parse_opc_rels(&font_rels_xml), path);
            // Like `load_media_map`, publish only parts that exist (under their
            // stored ZIP item name), so a target naming no package part and a
            // missing part yield the same model.
            fonts.retain_mut(|font| match zip.entry_name(&font.part_path) {
                Some(stored) => {
                    font.part_path = stored;
                    true
                }
                None => false,
            });
            fonts
        })
        .unwrap_or_default();

    let comments =
        find_internal_rel_target_by_types(&environment.rels_xml, COMMENTS_RELATIONSHIP_TYPES)
            .and_then(|target| resolve_part_name(DOCUMENT_PART, &target))
            .and_then(|p| read_zip_string(zip, &p).ok())
            .map(|xml| {
                // [MS-DOCX] §2.5.3.1 — reply threading and resolved state live in
                // the separate word/commentsExtended.xml part. Its relationship
                // has one Microsoft-defined exact Type. OPC external relationships
                // never identify package parts. A missing part simply leaves every
                // comment an unresolved top-level entry.
                let extended = find_internal_rel_target_by_types(
                    &environment.rels_xml,
                    COMMENTS_EXTENDED_RELATIONSHIP_TYPES,
                )
                .and_then(|target| resolve_part_name(DOCUMENT_PART, &target))
                .and_then(|p| read_zip_string(zip, &p).ok())
                .map(|extended_xml| parse_comments_extended(&extended_xml))
                .unwrap_or_default();
                parse_comments_with_extended(&xml, &extended)
            })
            .unwrap_or_default();
    let footnotes_path =
        find_internal_rel_target_by_types(&environment.rels_xml, FOOTNOTES_RELATIONSHIP_TYPES)
            .and_then(|target| resolve_part_name(DOCUMENT_PART, &target));
    let (footnotes, mut footnote_stories) = footnotes_path
        .map(|path| {
            parse_notes(
                zip,
                &path,
                "footnote",
                &environment.revision_view,
                &environment.style_map,
                &mut environment.num_map,
                &environment.theme,
                &environment.special_note_references.footnotes,
                &mut diagnostics,
            )
        })
        .unwrap_or_default();
    let endnotes_path =
        find_internal_rel_target_by_types(&environment.rels_xml, ENDNOTES_RELATIONSHIP_TYPES)
            .and_then(|target| resolve_part_name(DOCUMENT_PART, &target));
    let (endnotes, mut endnote_stories) = endnotes_path
        .map(|path| {
            parse_notes(
                zip,
                &path,
                "endnote",
                &environment.revision_view,
                &environment.style_map,
                &mut environment.num_map,
                &environment.theme,
                &environment.special_note_references.endnotes,
                &mut diagnostics,
            )
        })
        .unwrap_or_default();
    let mut note_shapes = std::mem::take(&mut footnote_stories.note_shapes);
    note_shapes.append(&mut endnote_stories.note_shapes);
    if !note_shapes.is_empty() {
        // word-note-vml-host-paragraph: one empty paragraph in the Normal
        // style at the end of the main story hosts the shapes of the
        // referenced notes, which normalization selects once the whole body
        // is known. The style is explicit, so another default paragraph
        // style does not apply.
        let style = environment
            .style_map
            .normal_paragraph_style_id()
            .map(|id| {
                format!(
                    r#"<w:pPr><w:pStyle w:val="{}"/></w:pPr>"#,
                    id.replace('&', "&amp;")
                        .replace('"', "&quot;")
                        .replace('<', "&lt;")
                )
            })
            .unwrap_or_default();
        if let Ok(doc) = parse_guarded(&format!(
            r#"<w:p xmlns:w="{}">{style}</w:p>"#,
            ooxml_common::ns::wordprocessingml::TRANSITIONAL
        )) {
            let mut host = parse_paragraph_with_diagnostics(
                doc.root_element(),
                &environment.style_map,
                &mut environment.num_map,
                &environment.media_map,
                &environment.chart_map,
                &environment.rel_map,
                &environment.theme,
                None,
                &mut FieldState::default(),
                &mut Vec::new(),
                false,
                false,
            );
            host.runs = Vec::new();
            // The moved anchor characters take the host paragraph's mark
            // formatting, not their note run's.
            let (_, mark) = environment.style_map.resolve_normal_paragraph_style();
            for group in &mut note_shapes {
                for run in &mut group.runs {
                    if let DocRun::AnchorHost(anchor) = run {
                        anchor.font_size = host.default_font_size.unwrap_or(DEFAULT_FONT_SIZE);
                        anchor.font_family = host.default_font_family.clone();
                        anchor.font_family_east_asia = None;
                        anchor.bold = mark.bold.unwrap_or(false);
                        anchor.italic = mark.italic.unwrap_or(false);
                    }
                }
            }
            let settings = environment
                .note_layout_settings
                .get_or_insert_with(Default::default);
            settings.note_shape_host_paragraph = Some(Box::new(host));
            settings.note_shapes = note_shapes;
        }
    }
    // A retained paragraph always has its mark, so marks decide presence.
    if footnote_stories.separator.is_some()
        || endnote_stories.separator.is_some()
        || footnote_stories.continuation_separator.is_some()
        || endnote_stories.continuation_separator.is_some()
    {
        let settings = environment
            .note_layout_settings
            .get_or_insert_with(Default::default);
        settings.footnote_separator = footnote_stories.separator;
        settings.endnote_separator = endnote_stories.separator;
        settings.endnote_continuation_separator = endnote_stories.continuation_separator;
        settings.footnote_continuation_separator = footnote_stories.continuation_separator;
        settings.footnote_continuation_uses_separator =
            footnote_stories.footnote_continuation_uses_separator;
        settings.footnote_separator_story = footnote_stories.separator_story;
        settings.footnote_continuation_separator_story =
            footnote_stories.continuation_separator_story;
        settings.endnote_separator_story = endnote_stories.separator_story;
        settings.endnote_continuation_separator_story =
            endnote_stories.continuation_separator_story;
    }
    // Only footnotes print a continuation notice here: the endnote flow does
    // not reserve one (an endnote notice story is not represented).
    if let Some(story) = footnote_stories.continuation_notice_story.take() {
        environment
            .note_layout_settings
            .get_or_insert_with(Default::default)
            .footnote_continuation_notice_story = Some(story);
    }

    Ok(Document {
        section,
        body,
        headers,
        footers,
        major_font,
        minor_font,
        font_family_classes,
        font_family_pitches,
        font_family_charsets,
        font_family_panoses,
        font_family_code_pages,
        font_family_alt_names,
        embedded_fonts,
        revisions,
        comments,
        footnotes,
        endnotes,
        settings: environment.document_settings,
        document_typography_settings: Some(crate::types::DocumentTypographySettingsWire {
            normal_style_font_size_pt,
            default_paragraph_style_id: Some(default_paragraph_style_id),
        }),
        page_layout_settings: environment.page_layout_settings,
        note_layout_settings: environment.note_layout_settings,
        diagnostics,
        // Healthy document: no degradation (RB7). Only `degraded_document` sets this.
        parse_error: None,
        // WordprocessingML has no physical-page anchor (a producer-only wire).
        page_objects: Vec::new(),
        page_background: environment.page_background,
        style_references: environment.style_references,
    })
}

/// RB7: a placeholder Document for the case where `word/document.xml` (the body
/// part) can't be read or parsed. Keeps the theme-derived fonts (computable
/// without the body) so a placeholder page still renders in the document's
/// typeface, and carries the part-tagged error. Everything else defaults.
fn degraded_document(theme: &ThemeColors, parse_error: String) -> Document {
    Document {
        major_font: theme.theme_font("major", "latin"),
        minor_font: theme.theme_font("minor", "latin"),
        parse_error: Some(parse_error),
        // The body (and its sectPr) is unreadable, so the placeholder page uses
        // the ECMA-376 §17.6.13/§17.6.11 defaults a section without pgSz/pgMar
        // gets. A derived default is a 0×0 page, which the error page rejects.
        section: parse_section(None, &HashMap::new()).0,
        ..Document::default()
    }
}

#[cfg(test)]
#[allow(clippy::too_many_arguments)]
fn parse_paragraph(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    table_style_id: Option<&str>,
    field: &mut FieldState,
) -> DocParagraph {
    let mut ignored_diagnostics = Vec::new();
    parse_paragraph_with_diagnostics(
        node,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        table_style_id,
        field,
        &mut ignored_diagnostics,
        true,
        true,
    )
}

#[allow(clippy::too_many_arguments)]
fn parse_paragraph_with_diagnostics(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    table_style_id: Option<&str>,
    field: &mut FieldState,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
    // The main-body story only; see `parse_paragraph_cond_at_depth_with_diagnostics`.
    auto_fill_shading_surface: bool,
    // See `parse_paragraph_cond_at_depth_with_diagnostics`.
    frame_cancellation: bool,
) -> DocParagraph {
    parse_paragraph_cond_at_depth_with_diagnostics(
        node,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        table_style_id,
        None,
        field,
        DepthGuard::root(),
        diagnostics,
        auto_fill_shading_surface,
        frame_cancellation,
    )
}

/// Parse a paragraph, optionally layering a table style's resolved conditional
/// formatting (§17.7.6, threaded from `parse_table`) as a base below the
/// paragraph/character styles and direct formatting (§17.7.2 ordering).
#[allow(clippy::too_many_arguments)]
fn parse_paragraph_cond_at_depth(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    table_style_id: Option<&str>,
    cond: Option<&CondFmt>,
    field: &mut FieldState,
    depth: DepthGuard,
) -> DocParagraph {
    let mut ignored_diagnostics = Vec::new();
    parse_paragraph_cond_at_depth_with_diagnostics(
        node,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        table_style_id,
        cond,
        field,
        depth,
        &mut ignored_diagnostics,
        false,
        false,
    )
}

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

/// Run `parse` with `delta` as the active section's character-grid delta.
fn with_character_grid_delta<R>(delta: f64, parse: impl FnOnce() -> R) -> R {
    let previous = ACTIVE_CHARACTER_GRID_DELTA.with(|active| active.replace(Some(delta)));
    let result = parse();
    ACTIVE_CHARACTER_GRID_DELTA.with(|active| active.set(previous));
    result
}

/// ECMA-376 §17.6.5: a `linesAndChars` or `snapToChars` grid widens (or
/// narrows) every character cell by charSpace / 4096 pt; other grid types
/// leave the character unit at the font size. Same conversion as the layout
/// context's grid pitch (layout-context.ts).
fn character_grid_delta_pt(grid_type: Option<&str>, char_space: Option<f64>) -> f64 {
    match grid_type {
        Some("linesAndChars" | "snapToChars") => char_space
            .filter(|value| value.is_finite())
            .map_or(0.0, |value| value / 4096.0),
        _ => 0.0,
    }
}

fn section_character_grid_delta_pt(sect_pr: Option<roxmltree::Node>) -> f64 {
    let grid = sect_pr.and_then(|node| child_w(node, "docGrid"));
    character_grid_delta_pt(
        grid.and_then(|node| attr_w(node, "type")).as_deref(),
        grid.and_then(|node| attr_w(node, "charSpace"))
            .and_then(|value| value.parse::<f64>().ok()),
    )
}

/// The size of a paragraph's first character: its first text run with text.
fn first_character_font_size_pt(runs: &[DocRun]) -> Option<f64> {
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
fn resolve_character_unit_indents(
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
fn unnumbered_indents(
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
fn numbered_character_indents(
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
fn resolve_numbered_indent_axes(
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

/// Project one numbering level to the marker model shared by body and text-box
/// paragraphs. ECMA-376 §17.9.24 keeps the level `rPr` separate from content
/// runs. Word additionally uses the resolved paragraph-mark run properties as
/// the marker fallback when a level property is absent; this compatibility
/// behavior is applied here once so the two WordprocessingML stories cannot
/// drift in font, color, theme-slot, or picture-bullet handling. The controlled
/// observation is catalogued as `word-numbering-marker-paragraph-mark-fallback`
/// in the renderer compatibility inventory.
fn resolve_numbering_marker(
    num_map: &mut NumberingMap,
    num_id: u32,
    num_level: u32,
    paragraph_mark_run: &RunFmt,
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

/// Whether the paragraph's own content holds what the topLinePunct layout
/// scope leaves out (`DocParagraph::top_line_punct_source_excluded`), wherever
/// it sits among the paragraph's runs (a field result, a hyperlink, a content
/// control, a revision):
/// - a positional tab: `w:ptab` (§17.3.3.23);
/// - field result text: a simple field (`w:fldSimple`, §17.16.19) or any part
///   of a complex field (`w:fldChar`, §17.16.18), whose cached result runs the
///   layout does not keep apart from ordinary runs.
///
/// The paragraphs of text boxes, drawings and embedded objects are not the
/// paragraph's content.
fn paragraph_source_excludes_top_line_punct(node: roxmltree::Node) -> bool {
    let mut stack: Vec<roxmltree::Node> = node.children().filter(|n| n.is_element()).collect();
    while let Some(item) = stack.pop() {
        match item.tag_name().name() {
            "ptab" | "fldSimple" | "fldChar" => return true,
            "pPr" | "rPr" | "drawing" | "pict" | "object" | "AlternateContent" | "txbxContent" => {}
            _ => stack.extend(item.children().filter(|n| n.is_element())),
        }
    }
    false
}

/// The frame cascade of a paragraph whose numbering level carries a framePr:
/// the level sits below the paragraph style for style-origin numbering and
/// above it for directly selected numbering; direct pPr is applied last. Kept
/// out of line so its `ParaFmt` temporaries stay off the paragraph parser's
/// stack frame.
#[inline(never)]
#[allow(clippy::too_many_arguments)]
fn level_frame_cascade(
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

/// Whether the paragraph ends a section (§17.6.17) and holds nothing but its
/// mark. ECMA-376 does not say that such a paragraph differs from any other
/// empty one, but Word shows nothing of it: no number or picture bullet, no
/// border and no shading, and the next paragraph of the list takes the number
/// it would have had. An empty paragraph that ends no section keeps them all.
/// Windows Word 16.0 PDF exports: number, picture bullet, box border and
/// shading, each without a page break, with pageBreakBefore and after a page
/// break (mode 15, all but the picture bullet also mode 14); continuous and
/// evenPage starts. An empty run, a run with properties only, empty text, a
/// bookmark and a layout-cache hint leave the mark alone; hidden text, a space,
/// a tab, a break and a floating picture do not. After a table, and where the
/// mark is all of its section, Word keeps the shading only; it is left out here
/// too.
fn section_end_mark_alone(paragraph: roxmltree::Node) -> bool {
    body_block_section_properties(paragraph).is_some()
        && paragraph
            .children()
            .filter(|child| child.is_element())
            .all(|child| {
                is_w_ns(child.tag_name().namespace())
                    && match child.tag_name().name() {
                        "pPr" | "bookmarkStart" | "bookmarkEnd" | "proofErr" | "permStart"
                        | "permEnd" => true,
                        "r" => child
                            .children()
                            .filter(|item| item.is_element())
                            .all(|item| {
                                is_w_ns(item.tag_name().namespace())
                                    && match item.tag_name().name() {
                                        "rPr" | "lastRenderedPageBreak" => true,
                                        "t" => item.text().is_none_or(str::is_empty),
                                        _ => false,
                                    }
                            }),
                        _ => false,
                    }
            })
}

#[allow(clippy::too_many_arguments)]
fn parse_paragraph_cond_at_depth_with_diagnostics(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    table_style_id: Option<&str>,
    cond: Option<&CondFmt>,
    field: &mut FieldState,
    depth: DepthGuard,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
    // True only for a main-body-story paragraph (not a header, footer, note,
    // table cell or text box):
    // the one context where `shading_over_auto_fill` is measured.
    auto_fill_shading_surface: bool,
    // True only for a main-body paragraph outside tables and text boxes, the
    // one context Word controls measured a frame that restores every default
    // (#2618 / #2626 C5, C9). Elsewhere, e.g. a table cell paragraph carrying
    // a row frame, the authored frame is kept as on main.
    frame_cancellation: bool,
) -> DocParagraph {
    let field_open_at_start = !field.stack.is_empty();
    // Get style ID from pPr/pStyle. When absent, resolve_para falls back to the
    // paragraph style marked w:default="1" via StyleMap::default_para_style_id.
    let ppr_node = child_w(node, "pPr");
    let explicit_style_id = ppr_node
        .and_then(|p| child_w(p, "pStyle"))
        .and_then(|s| attr_w(s, "val"));

    // Resolve base formatting from style (incl. table-style conditional rPr/pPr).
    let (mut base_para, mut base_run) =
        style_map.resolve_para_cond(explicit_style_id.as_deref(), table_style_id, cond);
    let paragraph_style = style_map.resolve_paragraph_style_layer(explicit_style_id.as_deref());
    let direct_numbering = ppr_node.and_then(|ppr| child_w(ppr, "numPr")).is_some();

    // Apply direct paragraph formatting overrides.
    //
    // ECMA-376 §17.3.1.29: a paragraph's *direct* `pPr/rPr` is the run formatting
    // of the PARAGRAPH MARK GLYPH only ("there is no run saved for the paragraph
    // mark itself"). It is NOT a run default for the paragraph's content — content
    // runs inherit their formatting from the paragraph style's rPr (§17.7.2), the
    // character style, and their own direct rPr. So we must NOT fold the direct
    // pPr/rPr into the content-inheritance `base_run`: doing so let a TOC entry's
    // paragraph-mark `<w:b w:val="0"/>` / `<w:i w:val="0"/>` strip the TOC1/TOC2
    // style's bold/italic from the visible entry text, dot leader and page number
    // (sample-11 p6 ToC, reports #5/#6).
    //
    // The mark rPr still matters for an EMPTY paragraph, whose height comes from
    // the mark glyph. We keep it in a separate `mark_run` used only for the
    // `default_font_*` (empty-paragraph) metrics below.
    let mut mark_run = base_run.clone();
    let direct_para = ppr_node.map(parse_para_fmt).unwrap_or_default();
    // Style-chain tabs before the direct layer: a numbering level's tabs enter
    // the cascade between them (see `tab_stops` below).
    if let Some(ppr) = ppr_node {
        // Layer the paragraph's DIRECT pPr over its resolved style. Reuse the
        // canonical style-cascade merge (`apply_para`) so the two paths can never
        // drift: an earlier hand-written copy here omitted para_borders / shading /
        // pageBreakBefore / contextualSpacing / keepNext / keepLines / widowControl,
        // dropping every DIRECT pBdr (sample-14's full-width references rule).
        apply_direct_para(&mut base_para, &direct_para);
        if let Some(rpr) = child_w(ppr, "rPr") {
            let direct_run = parse_run_fmt(rpr);
            apply_run(&mut mark_run, &direct_run);
        }
    }
    if section_end_mark_alone(node) {
        base_para.num_id = None;
        base_para.para_borders = None;
        base_para.shading = None;
    }

    let alignment = base_para
        .alignment
        .as_deref()
        .map(normalize_align)
        .unwrap_or("left")
        .to_string();
    let space_before = base_para.space_before.unwrap_or(0.0);
    let space_after = base_para.space_after.unwrap_or(0.0);
    let line_spacing = base_para.line_spacing_val.map(|v| LineSpacing {
        value: v,
        rule: base_para
            .line_spacing_rule
            .clone()
            .unwrap_or_else(|| "auto".to_string()),
        explicit: base_para.line_spacing_explicit.unwrap_or(false),
    });

    // Numbering — extract level data before advancing counter (avoids borrow conflict)
    let numbering = if let (Some(num_id), Some(num_level)) = (base_para.num_id, base_para.num_level)
    {
        if num_id != 0 {
            resolve_numbering_marker(num_map, num_id, num_level, &mark_run, ppr_node, theme)
                .map(Box::new)
        } else {
            None
        }
    } else {
        None
    };

    // Resolve the numbering level once; it backs all three indent axes below.
    let level = numbering
        .as_ref()
        .and_then(|num| num_map.get_level(num.num_id, num.level));
    // Boxed: ParaFmt is large, and this frame recurses.
    let list_style_indents =
        level.map(|_| Box::new(style_map.resolve_list_style_indents(explicit_style_id.as_deref())));

    // A level's framePr joins the frame cascade at the same layer as its
    // indents and tabs (§17.7.2: style-origin numbering below the paragraph
    // style, directly selected numbering above it, direct pPr last). Windows
    // Word 16.0 frames every paragraph of a level whose pPr has
    // `<w:framePr w:hAnchor="page" w:x="720"/>`, with or without its own
    // framePr (#2626 control C8). Only paragraphs of such a level re-resolve.
    if let Some(level_frame) = level.and_then(|l| l.frame_pr.as_deref()) {
        base_para.frame_pr = level_frame_cascade(
            style_map,
            explicit_style_id.as_deref(),
            &paragraph_style,
            table_style_id,
            cond,
            level_frame,
            direct_numbering,
            &direct_para,
        );
    }
    // Frame cancellation skips every numbered paragraph (a non-zero numId
    // from any layer, or a resolved marker): no Word control measured a
    // cancelling form under numbering, so such a frame is kept.
    let numbered_paragraph = frame_cancellation
        && !style_map.doc_default_frame()
        && base_para.frame_cancels()
        && (numbering.is_some() || base_para.num_id.is_some_and(|num_id| num_id != 0));

    // Indent precedence (ECMA-376 §17.7.2 style hierarchy + §§17.7.8.1,
    // 17.9.22) depends on where numPr originated. Style-origin numbering is
    // applied before the paragraph style; direct numPr and its associated level
    // properties are part of the final direct-formatting layer. Direct w:ind is
    // always last. Resolve each axis independently.
    //
    // The numbering parser retains a legacy depth fallback for levels without
    // authored w:ind. That non-normative fallback is used only after every real
    // style layer, so it cannot overwrite document/table/paragraph formatting.
    // A plain paragraph keeps its style/direct (base) ind.
    let unnumbered = (base_para.num_id == Some(0)).then(|| {
        Box::new(unnumbered_indents(
            &direct_para,
            direct_numbering,
            style_map,
            explicit_style_id.as_deref(),
        ))
    });
    let (indent_left, indent_first, indent_right) =
        if let Some((l, list_style_indents)) = level.zip(list_style_indents.as_deref()) {
            resolve_numbered_indent_axes(
                &direct_para,
                list_style_indents,
                &base_para,
                l,
                direct_numbering,
            )
        } else if let Some(unnumbered) = &unnumbered {
            // §17.9.18: numId 0 removes the numbering.
            (
                unnumbered.indent_left.unwrap_or(0.0),
                unnumbered.indent_first.unwrap_or(0.0),
                unnumbered.indent_right.unwrap_or(0.0),
            )
        } else {
            (
                base_para.indent_left.unwrap_or(0.0),
                base_para.indent_first.unwrap_or(0.0),
                base_para.indent_right.unwrap_or(0.0),
            )
        };
    // Owned before the runs are parsed: `level` borrows the numbering map.
    let numbered_chars = level
        .zip(list_style_indents.as_deref())
        .map(|(l, list_style_indents)| {
            numbered_character_indents(
                &direct_para,
                list_style_indents,
                &base_para,
                l,
                direct_numbering,
            )
        });

    // `shading_over_auto_fill` (styles.rs) paints only on the measured
    // surface: a body-story paragraph, and its runs when the paragraph itself
    // shows no shading beneath them.
    if auto_fill_shading_surface {
        base_para.shading = base_para
            .shading_surface
            .displayed(base_para.shading.as_ref());
    }
    base_run.auto_fill_shading_surface = auto_fill_shading_surface && base_para.shading.is_none();

    // Parse runs
    let mut runs = vec![];
    let mut run_revisions = vec![];
    let mut complex_field_boundaries = vec![];
    let mut comment_marks = vec![];
    let source = source_element(node);
    let mut origins = source.map(|_| Vec::new());
    parse_para_content(
        node,
        &base_run,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        &mut runs,
        &mut run_revisions,
        &mut complex_field_boundaries,
        &mut comment_marks,
        &mut origins,
        None,
        None,
        field,
        depth,
        diagnostics,
    );
    omit_repeated_line_break_fonts(&mut runs);
    // Revision-free paragraphs are the common case. Keep the aligned sidecar
    // only when at least one run actually carries §17.13.5 provenance; an
    // all-None vector would otherwise inflate JSON and force TS normalization
    // to clone every ordinary paragraph and run.
    if run_revisions.iter().all(Option::is_none) {
        run_revisions.clear();
    }

    let (indent_left, indent_first, indent_right) = resolve_character_unit_indents(
        numbered_chars
            .as_ref()
            .or(unnumbered.as_deref())
            .unwrap_or(&base_para),
        (indent_left, indent_first, indent_right),
        first_character_font_size_pt(&runs)
            .unwrap_or_else(|| mark_run.font_size.unwrap_or(DEFAULT_FONT_SIZE)),
        style_map,
    );

    // ECMA-376 §17.13.6.2 — bookmark destinations that start inside this
    // paragraph. A `<w:bookmarkStart w:name>` can sit directly under `<w:p>` or
    // be nested (inside a hyperlink / smartTag / sdt), so scan descendants. The
    // name is what a `<w:hyperlink w:anchor>` internal link points at; the TS
    // side maps each name to the page this paragraph lands on. Duplicate names
    // across a run pair (`bookmarkStart`/`bookmarkEnd`) can't occur here — only
    // `bookmarkStart` carries a name — but de-dup within the paragraph anyway so
    // a malformed doc that repeats a name doesn't bloat the list.
    let mut bookmarks: Vec<String> = Vec::new();
    let mut seen_bookmarks = HashSet::new();
    for d in node.descendants() {
        if d.tag_name().name() == "bookmarkStart" && is_w_ns(d.tag_name().namespace()) {
            if let Some(name) = attr_w(d, "name") {
                if !name.is_empty() && seen_bookmarks.insert(name.clone()) {
                    bookmarks.push(name);
                }
            }
        }
    }

    // NOTE: We do NOT force display-math paragraphs to center here. The math
    // block's justification (ECMA-376 §22.1.2.88 `m:jc` / §22.1.2.30 `m:defJc`)
    // is a concept independent of the paragraph's text `w:jc`; it is resolved by
    // the renderer from the per-instance `jc` on the Math run and the document
    // default `mathDefJc` (spec default `centerGroup`). The paragraph alignment
    // stays its natural text value (e.g. Tabletext = left).

    // A numbering level's pPr tabs (§17.9.6) take the same layer as its
    // indents (resolve_numbered_indent_axes), in the §17.7.2 order: document
    // defaults and table formatting, then style-origin numbering, then the
    // paragraph style, then directly selected numbering, then direct pPr. Each
    // layer's clears remove lower stops at their positions.
    let level_tabs = numbering
        .as_ref()
        .and_then(|num| num_map.get_level(num.num_id, num.level))
        .and_then(|l| l.tab_stops.clone());
    let tab_stops = match level_tabs.as_deref() {
        Some(level_tabs) => {
            let layer = |base: Vec<(f64, String, String)>, fmt: &ParaFmt| {
                let kept: Vec<_> = base
                    .into_iter()
                    .filter(|(pos, _, _)| fmt.tab_clears.iter().all(|c| (c - pos).abs() > 0.05))
                    .collect();
                match &fmt.tab_stops {
                    Some(stops) => merge_tab_stops(&kept, stops),
                    None => kept,
                }
            };
            let lower = style_map.resolve_para_below_style(table_style_id, cond);
            let lower_tabs = lower.tab_stops.clone().unwrap_or_default();
            let with_style_and_level = if direct_numbering {
                merge_tab_stops(&layer(lower_tabs, &paragraph_style), level_tabs)
            } else {
                layer(merge_tab_stops(&lower_tabs, level_tabs), &paragraph_style)
            };
            match &direct_para.tab_stops {
                Some(direct) => merge_tab_stops(&with_style_and_level, direct),
                None => with_style_and_level,
            }
        }
        None => base_para.tab_stops.clone().unwrap_or_default(),
    };
    let tab_stops = tab_stops
        .into_iter()
        .map(|(pos, alignment, leader)| TabStop {
            pos,
            alignment,
            leader,
        })
        .collect();

    let origin = source
        .zip(origins)
        .map(|(element, runs)| Box::new(ParagraphOrigin { element, runs }));
    DocParagraph {
        origin,
        // [MS-DOCX] §2.6.2.3 — preserve the authored identifier exactly. It is
        // part-local identity, not formatting, so style resolution does not
        // participate and an absent attribute remains absent.
        paragraph_id: attr_w14(node, "paraId"),
        alignment,
        indent_left,
        indent_right,
        indent_first,
        space_before,
        space_after,
        before_autospacing: base_para.before_autospacing,
        after_autospacing: base_para.after_autospacing,
        line_spacing,
        numbering,
        no_hanging_indent_tab: false,
        justified_compression: false,
        line_extra_above: false,
        indents_from_floats: false,
        tab_stops,
        runs,
        run_revisions,
        complex_field_boundaries,
        measured_text: false,
        break_line_spaces: false,
        heading_parts: None,
        bookmarks,
        bookmarks_before: Vec::new(),
        comment_marks,
        shading: base_para.shading.clone(),
        page_break_before: base_para.page_break_before.unwrap_or(false),
        contextual_spacing: base_para.contextual_spacing.unwrap_or(false),
        // ECMA-376 §17.3.1.15: off unless a style or the paragraph turns it on.
        // An outline level (§17.3.1.20) does not affect the layout.
        keep_next: base_para.keep_next.unwrap_or(false),
        keep_lines: base_para.keep_lines.unwrap_or(false),
        // ECMA-376 §17.3.1.29 + §17.3.2.41 — the paragraph mark's resolved
        // `w:vanish`. `mark_run` is the mark-glyph run formatting (style chain +
        // direct pPr/rPr), the same source that already feeds `default_font_size`
        // and that the run stripper reads. An inkless paragraph with a vanished
        // mark is not displayed in the normal/print view, so the renderer
        // collapses it to zero height.
        mark_vanish: mark_run.vanish.unwrap_or(false),
        mark_spec_vanish: mark_run.spec_vanish.unwrap_or(false),
        // ECMA-376 §17.3.1.44: widowControl defaults to true when absent.
        // `resolve_para_cond` has set it for a paragraph without a style.
        widow_control: base_para.widow_control.unwrap_or(true),
        // ECMA-376 §17.3.1.21: omission is explicitly equivalent to true.
        overflow_punct: base_para.overflow_punct.unwrap_or(true),
        // ECMA-376 §17.3.1.43: never specified in the hierarchy means off.
        top_line_punct: base_para.top_line_punct.unwrap_or(false),
        // A paragraph that starts inside a complex field carried over from an
        // earlier paragraph holds that field's result text too.
        top_line_punct_source_excluded: base_para.top_line_punct.unwrap_or(false)
            && (field_open_at_start || paragraph_source_excludes_top_line_punct(node)),
        // ECMA-376 §17.3.1.2-3: omission means automatic spacing is on; only a
        // resolved `false` is carried so default paragraphs serialize unchanged.
        auto_space_de: base_para.auto_space_de.filter(|enabled| !enabled),
        auto_space_dn: base_para.auto_space_dn.filter(|enabled| !enabled),
        // ECMA-376 §17.3.1.45: omission means wordWrap is on.
        word_wrap: base_para.word_wrap.filter(|enabled| !enabled),
        // §17.3.1.16: retain the resolved fact for hanging-policy admission.
        kinsoku: base_para.kinsoku.filter(|enabled| !enabled),
        ends_at_hard_break: None,
        continues_paragraph: None,
        // ECMA-376 §17.3.1.1: omission resolves through the paragraph style
        // hierarchy and ultimately defaults to true.
        adjust_right_ind: base_para.adjust_right_ind.unwrap_or(true),
        borders: base_para.para_borders.clone(),
        style_id: explicit_style_id
            .clone()
            .or_else(|| Some(default_paragraph_style_id(style_map))),
        // Empty-paragraph metrics come from the paragraph-mark glyph, whose
        // formatting is the direct `pPr/rPr` (§17.3.1.29) layered over the style
        // chain — i.e. `mark_run`, not the content `base_run`.
        default_font_size: mark_run.font_size,
        // Resolve the paragraph's default font the same way runs do (ascii
        // first, then eastAsia, through theme refs) so empty paragraphs can be
        // sized with the intended font's line metrics.
        default_font_family: theme
            .resolve_font_ref(mark_run.font_family_ascii.clone())
            .or_else(|| theme.resolve_font_ref(mark_run.font_family_east_asia.clone())),
        default_font_family_east_asia: theme
            .resolve_font_ref(mark_run.font_family_east_asia.clone()),
        paragraph_mark_font_facts: Some(RunFontFacts {
            position: mark_run.position.filter(|&position| position != 0.0),
            ..resolved_run_font_facts(&mark_run, theme)
        }),
        // §17.3.1.29 — the mark's resolved color from the SAME `mark_run`
        // chain as `default_font_size` (direct pPr/rPr → pStyle chain →
        // docDefaults; an explicit auto already collapsed to None). Word
        // layers the numbering level rPr (§17.9.24) over these mark run
        // properties, so this is the marker-color fallback when the level
        // rPr names no color.
        paragraph_mark_color: mark_run.color.clone(),
        outline_level: base_para.outline_level,
        // ECMA-376 §17.3.1.6 — RTL paragraph flag resolved through the style
        // chain + direct pPr. The renderer reads it as the paragraph base
        // direction for the UAX#9 reordering and alignment-edge passes.
        bidi: base_para.bidi,
        // ECMA-376 §17.3.1.32 — when explicitly off, the renderer skips docGrid
        // line snapping for this paragraph (e.g. footnote text).
        snap_to_grid: base_para.snap_to_grid,
        // ECMA-376 §17.3.1.11 — text-frame / drop-cap properties, resolved
        // through the style chain. Some ⇒ paragraph is part of a text frame.
        frame_pr: base_para
            .resolved_frame_pr(
                !frame_cancellation || style_map.doc_default_frame() || numbered_paragraph,
                style_map.zero_frame_y_is_inline,
            )
            .map(Box::new),
        paragraph_typography_acquisition: base_para.paragraph_typography.clone(),
    }
}

/// The paragraph a style separator (§17.3.2.36) makes of two; `head` may be
/// made of several. The specification only says that the mark does not end the
/// first one for display; which properties the one paragraph has is
/// `word-style-separator-paragraph` in the renderer compatibility inventory.
fn join_separated_paragraph(mut head: DocParagraph, rest: DocParagraph) -> DocParagraph {
    let runs = head.runs.len();
    let part = |paragraph: &DocParagraph, end| HeadingPart {
        end,
        level: paragraph.outline_level,
        paragraph_id: paragraph.paragraph_id.clone(),
    };
    let mut parts = head
        .heading_parts
        .take()
        .unwrap_or_else(|| vec![part(&head, runs)]);
    parts.push(part(&rest, runs + rest.runs.len()));
    head.heading_parts = Some(parts);
    if !(head.run_revisions.is_empty() && rest.run_revisions.is_empty()) {
        head.run_revisions.resize(runs, None);
        head.run_revisions.extend(rest.run_revisions);
        head.run_revisions.resize(runs + rest.runs.len(), None);
    }
    if let (Some(origin), Some(mut added)) = (&mut head.origin, rest.origin) {
        added.renumber(|run| Some(run + runs));
        origin.runs.append(&mut added.runs);
    }
    head.runs.extend(rest.runs);
    head.complex_field_boundaries
        .extend(rest.complex_field_boundaries.into_iter().map(|boundary| {
            ComplexFieldBoundaryWire {
                run_index: boundary.run_index + runs,
                ..boundary
            }
        }));
    head.comment_marks
        .extend(rest.comment_marks.into_iter().map(|mark| DocxCommentMark {
            run_index: mark.run_index + runs as u32,
            ..mark
        }));
    head.bookmarks.extend(rest.bookmarks);
    DocParagraph {
        line_spacing: rest.line_spacing,
        space_after: rest.space_after,
        after_autospacing: rest.after_autospacing,
        keep_next: rest.keep_next,
        mark_vanish: rest.mark_vanish,
        mark_spec_vanish: rest.mark_spec_vanish,
        default_font_size: rest.default_font_size,
        default_font_family: rest.default_font_family,
        default_font_family_east_asia: rest.default_font_family_east_asia,
        paragraph_mark_font_facts: rest.paragraph_mark_font_facts,
        top_line_punct_source_excluded: head.top_line_punct_source_excluded
            || (head.top_line_punct && rest.top_line_punct_source_excluded),
        ..head
    }
}

/// One complex-field nesting level (between a `begin` and its matching `end`
/// fldChar, §17.16.18). Fields nest — a TOC field's result contains a PAGEREF
/// field per entry — so the parser tracks a stack of these frames rather than a
/// single flat state.
#[derive(Default)]
struct FieldFrame {
    /// Stable within this field scope (body/story/table-cell). The TypeScript
    /// parser boundary scopes it by the owning container before layout sees it.
    occurrence_id: u32,
    /// Have we passed this frame's `separate` fldChar yet?
    pub(super) past_separate: bool,
    /// Accumulated instruction text for THIS frame (PAGE, TOC, PAGEREF, …).
    pub(super) instruction: String,
    /// Formatting from the first instrText run — used as the field's display format.
    pub(super) fmt: Option<RunFmt>,
    /// Formatting from the first non-empty cached-result run. ECMA-376
    /// §17.16.4.3 requires `\* MERGEFORMAT` updates to reuse this structure.
    pub(super) result_fmt: Option<RunFmt>,
    /// Enclosing hyperlink of the first non-empty cached-result run.
    pub(super) result_link: Option<HyperlinkTarget>,
    /// Fallback text captured between `separate` and `end`.
    pub(super) fallback: String,
    /// True when we recompute this field (PAGE/NUMPAGES) and swallow its cached result.
    /// False for complex fields (TOC, PAGEREF, REF, …) whose result is rendered as-is.
    pub(super) substitute: bool,
    /// True when this frame's instruction is a TOC field (§17.16.5.69).
    pub(super) is_toc: bool,
    /// Incremental first-token state for `is_toc`, so each instruction byte
    /// is examined once however many `instrText` runs the field has.
    pub(super) toc_scan: FirstTokenScan,
    /// Classified when `separate` closes the instruction region.
    field_type: String,
    /// REF/PAGEREF bookmark when the field-specific `\\h` switch is authored.
    hyperlink_anchor: Option<String>,
    /// §17.16.18 `w:fldLock`, of this field or of one around it, whose stored
    /// result includes the result of this field.
    pub(super) locked: bool,
    /// ECMA-376 §17.16.17 ffData legacy checkbox state. `checked` overrides
    /// `default`; absence means this field is not a checkbox form field.
    legacy_checkbox_checked: Option<bool>,
    /// MS-OE376 §2.1.505: Word displays no result for a FORMCHECKBOX nested
    /// inside another field, even though the standard permits the nesting.
    legacy_checkbox_nested: bool,
}

/// Library resource policy, not an ECMA-376 rule: §17.16.18 does not bound
/// complex-field nesting, and `begin` fldChars are flat run siblings, so the
/// XML depth guard does not apply. Real nesting (TOC → HYPERLINK → PAGEREF,
/// nested IF/REF) stays in single digits; unclosed `begin`s of a damaged
/// document also accumulate here. More open frames fail closed with a typed
/// resource error instead of retaining unbounded field state.
const MAX_OPEN_COMPLEX_FIELDS: usize = 256;

/// The first whitespace-delimited token of a field instruction (§17.16.5.69
/// TOC), matched ASCII case-insensitively against the accumulated text
/// without rescanning it.
#[derive(Default)]
struct FirstTokenScan {
    started: bool,
    ended: bool,
    len: usize,
    prefix: [char; 3],
}

impl FirstTokenScan {
    /// Feed the next instruction chunk; return whether the first token of the
    /// instruction so far is `TOC` (ASCII case-insensitive).
    pub(super) fn feed_is_toc(&mut self, chunk: &str) -> bool {
        for c in chunk.chars() {
            if self.ended {
                break;
            }
            if c.is_whitespace() {
                self.ended = self.started;
            } else {
                if self.len < self.prefix.len() {
                    self.prefix[self.len] = c;
                }
                self.started = true;
                self.len += 1;
            }
        }
        self.started
            && self.len == 3
            && self
                .prefix
                .iter()
                .zip(['T', 'O', 'C'])
                .all(|(c, expected)| c.eq_ignore_ascii_case(&expected))
    }
}

/// Stack of open field frames for the current paragraph content walk.
#[derive(Default)]
struct FieldState {
    pub(super) stack: Vec<FieldFrame>,
    next_occurrence_id: u32,
    /// Open frames whose instruction is a TOC field; keeps `in_toc` O(1).
    pub(super) open_toc_frames: usize,
    /// `(stack index, anchor)` of every open frame past `separate` whose
    /// rendered result is a REF/PAGEREF `\h` hyperlink, innermost last.
    result_anchors: Vec<(usize, String)>,
    /// Boundaries up to and including the last one of a field that layout
    /// computes, so `at_reference_edge` needs no search.
    reference_edge: usize,
}

impl FieldState {
    /// The innermost open field frame, if any.
    pub(super) fn top(&self) -> Option<&FieldFrame> {
        self.stack.last()
    }
    pub(super) fn top_mut(&mut self) -> Option<&mut FieldFrame> {
        self.stack.last_mut()
    }
    /// True while we are anywhere inside an open TOC field. Word generates each
    /// TOC entry (and its nested PAGEREF page number) as a hyperlink
    /// (rStyle="Hyperlink") purely for navigation, but DISPLAYS the entry with
    /// its TOC paragraph style — not the Hyperlink character style's
    /// blue/underline. Result runs use this to suppress that styling. Any frame
    /// on the stack being a TOC field counts, so the nested PAGEREF result is
    /// covered too; instruction-phase runs never reach the render path.
    pub(super) fn in_toc(&self) -> bool {
        self.open_toc_frames != 0
    }

    /// Whether the next run stands at the edge of the stored result of a
    /// PAGEREF or STYLEREF field. Layout replaces the runs of that result as a
    /// whole, so no text may join across its edge. The state outlives a
    /// paragraph and the boundaries do not: the boundary itself decides.
    pub(super) fn at_reference_edge(
        &self,
        boundaries: &[ComplexFieldBoundaryWire],
        runs: usize,
    ) -> bool {
        self.reference_edge
            .checked_sub(1)
            .and_then(|last| boundaries.get(last))
            .is_some_and(|edge| {
                edge.run_index == runs && is_reference(&edge.field_type, &edge.instruction)
            })
    }

    /// The innermost open frame past `separate`, rendering its stored result,
    /// that carries a hyperlink anchor.
    pub(super) fn result_hyperlink_anchor(&self) -> Option<String> {
        self.result_anchors.last().map(|(_, anchor)| anchor.clone())
    }

    fn pop_frame(&mut self) -> Option<FieldFrame> {
        let frame = self.stack.pop()?;
        if frame.is_toc {
            self.open_toc_frames -= 1;
        }
        if self
            .result_anchors
            .last()
            .is_some_and(|(index, _)| *index == self.stack.len())
        {
            self.result_anchors.pop();
        }
        Some(frame)
    }
}

/// §17.16.22 hyperlink target threaded to the runs inside the link:
/// `href` is the resolved external URL, `anchor` the §17.16.23 bookmark.
#[derive(Clone)]
struct HyperlinkTarget {
    pub(super) href: Option<String>,
    pub(super) anchor: Option<String>,
}

// Threads the immutable parse context (style/media/rel maps, theme) plus the
// running output buffer and revision state through the paragraph walk; grouping
// these into a context struct would only relocate the same fields.
#[allow(clippy::too_many_arguments)]
fn parse_para_content(
    node: roxmltree::Node,
    base_run: &RunFmt,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    runs: &mut Vec<DocRun>,
    run_revisions: &mut Vec<Option<RunRevision>>,
    complex_field_boundaries: &mut Vec<ComplexFieldBoundaryWire>,
    comment_marks: &mut Vec<crate::types::DocxCommentMark>,
    // Where the runs were authored, in a story that names its sources.
    origins: &mut Option<Vec<RunOrigin>>,
    revision: Option<&RunRevision>,
    // The enclosing §17.16.22 hyperlink, when this content is inside one.
    link: Option<&HyperlinkTarget>,
    // Complex-field state threaded across paragraphs. A field is delimited by
    // its fldChar begin/end (§17.16.18), NOT by paragraph boundaries — a TOC
    // field's result spans one paragraph per entry. The caller owns this so the
    // stack survives from one paragraph to the next.
    field: &mut FieldState,
    depth: DepthGuard,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) {
    for child in element_children_flat(node) {
        let before = origins.as_ref().map(|origins| {
            let text = match runs.last() {
                Some(DocRun::Text(text)) => text.text.len(),
                _ => 0,
            };
            (origins.len(), runs.len(), text)
        });
        match child.tag_name().name() {
            "r" if is_w_ns(child.tag_name().namespace()) => {
                let preserve_comment_boundary = comment_marks
                    .last()
                    .is_some_and(|mark| mark.run_index as usize == runs.len());
                let first = runs.len();
                handle_run_in_para(
                    child,
                    base_run,
                    style_map,
                    num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    runs,
                    comment_marks,
                    complex_field_boundaries,
                    field,
                    link,
                    preserve_comment_boundary,
                    revision,
                    depth,
                    diagnostics,
                );
                if style_map.referenced {
                    crate::style_references::mark_character_style(child, &mut runs[first..]);
                }
            }
            // `word-line-break-outside-run` in the renderer compatibility
            // inventory: a line break without its run (§17.3.3.1). An omitted
            // type is textWrapping.
            "br" if is_w_ns(child.tag_name().namespace())
                && matches!(
                    attr_w(child, "type").as_deref(),
                    None | Some("textWrapping")
                ) =>
            {
                runs.push(DocRun::Break {
                    break_type: BreakType::Line,
                    clear: None,
                    font_facts: Some(line_break_font_facts(
                        base_run,
                        base_run.font_size.unwrap_or(DEFAULT_FONT_SIZE),
                        theme,
                    )),
                });
            }
            "commentRangeStart" | "commentRangeEnd" if is_w_ns(child.tag_name().namespace()) => {
                // ECMA-376 §17.13.4.4 / §17.13.4.3 — the annotated range's
                // boundaries. Zero-width metadata: no run is produced, so run
                // splitting/coalescing (and therefore layout geometry) is
                // untouched whether or not a document carries comments.
                let kind = if child.tag_name().name() == "commentRangeStart" {
                    "rangeStart"
                } else {
                    "rangeEnd"
                };
                push_comment_mark(comment_marks, kind, attr_w(child, "id"), runs);
            }
            "hyperlink" if is_w_ns(child.tag_name().namespace()) => {
                // Resolve URL from r:id via relationships (§17.16.22, external).
                let href = attr_ns(
                    &child,
                    relationships::TRANSITIONAL,
                    relationships::STRICT,
                    "id",
                )
                .and_then(|rid| rel_map.get(rid).cloned());
                // ECMA-376 §17.16.23 `w:anchor` — the internal bookmark target.
                // Recorded independently of `r:id`; when both are present the
                // external URL still wins for `hyperlink` (see parse_run_inner),
                // but the anchor is threaded through so an anchor-only link (no
                // r:id) is captured as an internal target.
                let anchor = attr_w(child, "anchor");
                // EG_PContent: the link holds runs, revisions, fields, smart
                // tags and range markup alike, so its content walks the same
                // paragraph-content grammar with the link target attached.
                let target = HyperlinkTarget { href, anchor };
                parse_para_content(
                    child,
                    base_run,
                    style_map,
                    num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    runs,
                    run_revisions,
                    complex_field_boundaries,
                    comment_marks,
                    origins,
                    revision,
                    Some(&target),
                    field,
                    depth,
                    diagnostics,
                );
            }
            "ins" | "del" | "moveFrom" | "moveTo" if is_w_ns(child.tag_name().namespace()) => {
                // ECMA-376 §17.13.5 — build a RunRevision context covering
                // every descendant run so the renderer can paint tracked
                // changes inline. The inner block wins when blocks nest; a
                // deletion inside an insertion also keeps the inserter. Move
                // revisions (`w:moveFrom` §17.13.5.22 / `w:moveTo`
                // §17.13.5.25) carry the same id/author/date attributes and
                // wrap runs the same way; their range markers
                // (`w:move*RangeStart/End`) hold no content and only decide
                // whether the block is paired (`move_ranges`).
                let kind = match child.tag_name().name() {
                    "ins" => "insertion",
                    "del" => "deletion",
                    "moveFrom" => "moveFrom",
                    _ => "moveTo",
                };
                let id_raw = attr_w(child, "id");
                let id_value = id_raw.as_deref().and_then(valid_decimal_number);
                let inner = RunRevision {
                    kind: kind.to_string(),
                    id: id_value.clone(),
                    author: attr_w(child, "author"),
                    date: attr_w(child, "date"),
                    paired_move: kind.starts_with("move") && is_paired_move(id_raw.as_deref()),
                    inserted_by: revision
                        .filter(|outer| kind == "deletion" && outer.kind == "insertion")
                        .map(|outer| outer.author.clone().unwrap_or_default()),
                    typography_id: TypographyValueWire {
                        status: match (&id_raw, id_value.is_some()) {
                            (None, _) => TypographyValueStatusWire::Missing,
                            (Some(_), true) => TypographyValueStatusWire::Valid,
                            (Some(_), false) => TypographyValueStatusWire::Invalid,
                        },
                        raw: id_raw,
                        value: id_value,
                    },
                };
                parse_para_content(
                    child,
                    base_run,
                    style_map,
                    num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    runs,
                    run_revisions,
                    complex_field_boundaries,
                    comment_marks,
                    origins,
                    Some(&inner),
                    link,
                    field,
                    depth,
                    diagnostics,
                );
            }
            // §17.5.1.9 smartTag / §17.5.1.3 inline customXml: transparent
            // wrappers of paragraph content (their *Pr children hold no runs).
            "smartTag" | "customXml" if is_w_ns(child.tag_name().namespace()) => {
                parse_para_content(
                    child,
                    base_run,
                    style_map,
                    num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    runs,
                    run_revisions,
                    complex_field_boundaries,
                    comment_marks,
                    origins,
                    revision,
                    link,
                    field,
                    depth,
                    diagnostics,
                );
            }
            "fldSimple" => {
                let instr = attr_w(child, "instr").unwrap_or_default();
                // Collect formatting from the first contained run (if any)
                let mut fmt = base_run.clone();
                if let Some(r) = child
                    .children()
                    .find(|n| n.is_element() && n.tag_name().name() == "r")
                {
                    if let Some(rpr) = child_w(r, "rPr") {
                        apply_run(&mut fmt, &parse_run_fmt(rpr));
                    }
                }
                let fallback = extract_text_from_runs(child);
                let mut run = make_field_run(&instr, &fmt, &fallback, theme, revision, link);
                if let DocRun::Field(run) = &mut run {
                    let locked = field.top().is_some_and(|outer| outer.locked)
                        || on_off_attr(child, "fldLock") == Some(true);
                    run.locked =
                        locked && is_reference(&classify_complex_field(&instr).field_type, &instr);
                }
                runs.push(run);
            }
            "oMath" => {
                let display = crate::math::is_alone_in_paragraph(child, style_map.final_view);
                push_math(runs, child, base_run, style_map, theme, display, None);
            }
            "oMathPara" => {
                // A block math paragraph wraps one or more m:oMath children.
                // ECMA-376 §22.1.2.88 — `m:oMathParaPr/m:jc@m:val` (math namespace,
                // bare `val` fallback) is the per-instance justification of the
                // display equation. Document-default (`m:defJc`) resolution is the
                // renderer's job; we only surface the explicit per-instance value.
                let para_jc = crate::math::justification(child);
                for om in child
                    .children()
                    .filter(|n| n.is_element() && n.tag_name().name() == "oMath")
                {
                    let jc = para_jc.clone();
                    push_math(runs, om, base_run, style_map, theme, true, jc);
                }
            }
            _ => {}
        }
        while run_revisions.len() < runs.len() {
            run_revisions.push(revision.cloned());
        }
        if let (Some(origins), Some((recorded, first, text))) = (origins.as_mut(), before) {
            // A wrapper's content has recorded its own runs. A run element can
            // also add to the text of the run before it (`parse_run_inner`).
            if origins.len() == recorded {
                let appended = match first.checked_sub(1).map(|last| &runs[last]) {
                    Some(DocRun::Text(last)) if last.text.len() > text => {
                        Some(last.text[..text].encode_utf16().count() as u32)
                    }
                    _ => None,
                };
                let element = source_element(child);
                ParagraphOrigin::record(origins, element, appended, first, runs.len());
            }
        }
    }
}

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
fn push_math(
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

/// Record one ECMA-376 §17.13.4 comment-anchor boundary at the CURRENT run
/// position. `run_index == runs.len()` means "immediately before whatever run
/// comes next" (or the paragraph end). A following `<w:noBreakHyphen>` run stays
/// model-distinct across this semantic boundary; its internal
/// `__noBreakBefore` fact preserves §17.3.3.18 line-breaking behavior without
/// moving the boundary inside a coalesced run. An id-less mark is dropped —
/// without `@w:id` it cannot join `word/comments.xml`.
fn push_comment_mark(
    comment_marks: &mut Vec<crate::types::DocxCommentMark>,
    kind: &str,
    id: Option<String>,
    runs: &[DocRun],
) {
    let Some(id) = id.filter(|value| !value.is_empty()) else {
        return;
    };
    comment_marks.push(crate::types::DocxCommentMark {
        id,
        kind: kind.to_string(),
        run_index: runs.len() as u32,
    });
}

fn field_control_run_fmt(r_node: roxmltree::Node, base_run: &RunFmt) -> RunFmt {
    let mut fmt = base_run.clone();
    if let Some(rpr) = child_w(r_node, "rPr") {
        apply_run(&mut fmt, &parse_run_fmt(rpr));
    }
    fmt
}

/// A run's first legacy checkBox: (checked, size in points).
type LegacyCheckbox = Option<(bool, Option<f64>)>;

/// ECMA-376 §17.16.17 ffData: the run's first legacy checkBox state and size.
fn run_legacy_checkbox(r_node: roxmltree::Node) -> LegacyCheckbox {
    r_node
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == "checkBox")
        .map(|check_box| {
            let on_off = |name: &str| {
                child_w(check_box, name).map(|value| {
                    attr_w(value, "val")
                        .as_deref()
                        .and_then(parse_on_off)
                        .unwrap_or(true)
                })
            };
            let checked = on_off("checked")
                .or_else(|| on_off("default"))
                .unwrap_or(false);
            let size_pt = child_w(check_box, "size")
                .and_then(|size| attr_w(size, "val"))
                .and_then(|value| half_pt_to_pt(&value));
            (checked, size_pt)
        })
}

fn begin_complex_field(
    field: &mut FieldState,
    r_node: roxmltree::Node,
    fld_char: roxmltree::Node,
    checkbox_cache: &mut Option<LegacyCheckbox>,
    control_fmt: &mut impl FnMut() -> RunFmt,
) {
    if field.stack.len() >= MAX_OPEN_COMPLEX_FIELDS {
        // Latch the typed resource error before any per-field work; the
        // operation fails at its boundary.
        let _ = ooxml_common::resource::observe_hard_limit(
            ooxml_common::resource::HardResourceLimitKind::DocxComplexFieldDepth,
            None,
            MAX_OPEN_COMPLEX_FIELDS as u64,
            field.stack.len() as u64 + 1,
        );
        return;
    }
    let occurrence_id = field.next_occurrence_id;
    field.next_occurrence_id = field.next_occurrence_id.saturating_add(1);
    // Every `begin` in a run sees the run's first checkBox; the caller's
    // per-run cache finds it once however many `begin` markers the run has.
    let legacy_checkbox = *checkbox_cache.get_or_insert_with(|| run_legacy_checkbox(r_node));
    let legacy_checkbox_checked = legacy_checkbox.map(|(checked, _)| checked);
    let legacy_checkbox_size_pt = legacy_checkbox.and_then(|(_, size)| size);
    let legacy_checkbox_nested = legacy_checkbox.is_some() && !field.stack.is_empty();
    // Legacy form fields keep their visible control formatting on the fldChar
    // begin run. Other complex fields use the first instruction run.
    let legacy_checkbox_fmt = legacy_checkbox_checked.map(|_| {
        let mut fmt = control_fmt();
        if let Some(size_pt) = legacy_checkbox_size_pt {
            fmt.font_size = Some(size_pt);
            fmt.font_size_cs = Some(size_pt);
        }
        fmt
    });
    field.stack.push(FieldFrame {
        occurrence_id,
        fmt: legacy_checkbox_fmt,
        legacy_checkbox_checked,
        legacy_checkbox_nested,
        locked: field.top().is_some_and(|outer| outer.locked)
            || on_off_attr(fld_char, "fldLock") == Some(true),
        ..FieldFrame::default()
    });
}

fn separate_complex_field(
    field: &mut FieldState,
    runs: &[DocRun],
    complex_field_boundaries: &mut Vec<ComplexFieldBoundaryWire>,
) {
    let index = field.stack.len().wrapping_sub(1);
    if let Some(frame) = field.top_mut() {
        // §17.16.18: one `separate` divides instructions from the result. A
        // repeated marker would only re-derive the same facts and duplicate
        // the result boundary, so it is ignored.
        if frame.past_separate {
            return;
        }
        frame.past_separate = true;
        // Only locally-computed fields swallow their stored result. Other
        // complex fields render their stored result as ordinary run content.
        frame.substitute = frame.legacy_checkbox_checked.is_some()
            || classify_field(&frame.instruction) != "other";
        let semantics = classify_complex_field(&frame.instruction);
        frame.field_type = semantics.field_type;
        frame.hyperlink_anchor = semantics.hyperlink_anchor;
        let anchor = (!frame.substitute)
            .then(|| frame.hyperlink_anchor.clone())
            .flatten();
        if !frame.substitute {
            complex_field_boundaries.push(complex_field_boundary(frame, "start", runs.len()));
            if is_reference(&frame.field_type, &frame.instruction) {
                field.reference_edge = complex_field_boundaries.len();
            }
        }
        if let Some(anchor) = anchor {
            field.result_anchors.push((index, anchor));
        }
    }
}

fn end_complex_field(
    field: &mut FieldState,
    base_run: &RunFmt,
    theme: &ThemeColors,
    revision: Option<&RunRevision>,
    link: Option<&HyperlinkTarget>,
    runs: &mut Vec<DocRun>,
    complex_field_boundaries: &mut Vec<ComplexFieldBoundaryWire>,
) {
    if let Some(mut frame) = field.pop_frame() {
        // `separate` can be absent when no stored result exists. Locally
        // computed fields are still complete at `end`.
        if !frame.past_separate {
            frame.substitute = frame.legacy_checkbox_checked.is_some()
                || classify_field(&frame.instruction) != "other";
        }
        if frame.substitute && !frame.legacy_checkbox_nested {
            let fmt = if has_mergeformat_switch(&frame.instruction) {
                frame
                    .result_fmt
                    .clone()
                    .or_else(|| frame.fmt.clone())
                    .unwrap_or_else(|| base_run.clone())
            } else {
                frame.fmt.clone().unwrap_or_else(|| base_run.clone())
            };
            let fallback = frame.legacy_checkbox_checked.map_or_else(
                || frame.fallback.clone(),
                |checked| {
                    if checked {
                        "☒".to_string()
                    } else {
                        "☐".to_string()
                    }
                },
            );
            runs.push(make_field_run(
                &frame.instruction,
                &fmt,
                &fallback,
                theme,
                revision,
                if frame.result_fmt.is_some() {
                    frame.result_link.as_ref()
                } else {
                    link
                },
            ));
        } else if !frame.legacy_checkbox_nested {
            let start = complex_field_boundaries
                .iter()
                .rev()
                .find(|start| start.occurrence_id == frame.occurrence_id)
                .map(|start| start.run_index);
            if frame.past_separate {
                complex_field_boundaries.push(complex_field_boundary(&frame, "end", runs.len()));
                if is_reference(&frame.field_type, &frame.instruction) {
                    field.reference_edge = complex_field_boundaries.len();
                }
            }
            // A STYLEREF whose stored result is absent or empty still shows
            // the text of its style: a run without text holds its place.
            // In the instruction of another field it is not shown.
            if !frame.locked
                && (!frame.past_separate || start == Some(runs.len()))
                && field
                    .stack
                    .iter()
                    .all(|outer| outer.past_separate && !outer.substitute)
                && crate::style_references::is_field(&frame.instruction)
            {
                let fmt = frame.fmt.as_ref().unwrap_or(base_run);
                runs.push(make_field_run(
                    &frame.instruction,
                    fmt,
                    "",
                    theme,
                    revision,
                    link,
                ));
            }
        }
    }
}

// Same parse-context threading as parse_para_content, with the additional
// hyperlink/field state carried per run.
#[allow(clippy::too_many_arguments)]
fn handle_run_in_para(
    r_node: roxmltree::Node,
    base_run: &RunFmt,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    runs: &mut Vec<DocRun>,
    comment_marks: &mut Vec<crate::types::DocxCommentMark>,
    complex_field_boundaries: &mut Vec<ComplexFieldBoundaryWire>,
    field: &mut FieldState,
    link: Option<&HyperlinkTarget>,
    // Keep the first visible text produced by this run distinct from its
    // predecessor when a zero-width comment anchor occupies that boundary.
    preserve_comment_boundary: bool,
    revision: Option<&RunRevision>,
    depth: DepthGuard,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) {
    let link_href = link.map(|link| link.href.clone());
    let link_anchor = link.and_then(|link| link.anchor.clone());
    let preserve_comment_boundary =
        preserve_comment_boundary || field.at_reference_edge(complex_field_boundaries, runs.len());
    // ECMA-376 §17.3.2.25 allows any combination of run content, while
    // §17.16.18 gives fldChar its position in that parent run. Word may serialize
    // the complete begin/instruction/separate/result/end sequence in one CT_R,
    // so process every child in document order rather than reducing all fldChar
    // children to one value. Visible non-field children are replayed through the
    // ordinary run parser in their original position.
    let has_field_content = r_node
        .children()
        .filter(|n| n.is_element())
        .any(|child| matches!(child.tag_name().name(), "fldChar" | "instrText"));
    if has_field_content {
        // Everything derived from the run itself is computed at most once per
        // run, however many field markers or visible segments it holds.
        let run_rpr = child_w(r_node, "rPr");
        // Resolved lazily: a run whose children are all field markup never
        // needs it.
        let mut segment_fmt: Option<RunFmt> = None;
        let mut control_fmt_cache: Option<RunFmt> = None;
        let mut control_fmt = || {
            control_fmt_cache
                .get_or_insert_with(|| {
                    let mut fmt = base_run.clone();
                    if let Some(rpr) = run_rpr {
                        apply_run(&mut fmt, &parse_run_fmt(rpr));
                    }
                    fmt
                })
                .clone()
        };
        let mut checkbox_cache: Option<LegacyCheckbox> = None;
        // (first, last) visible children of the current segment.
        let mut visible: Option<(roxmltree::Node, roxmltree::Node)> = None;
        let mut preserve_segment_boundary = preserve_comment_boundary;
        let mut collect_run_diagnostics = true;

        for child in r_node.children().filter(|n| n.is_element()) {
            let child_name = child.tag_name().name();
            if child_name == "fldChar" {
                if let Some((first, last)) = visible.take() {
                    parse_run_inner(
                        r_node,
                        base_run,
                        style_map,
                        num_map,
                        media_map,
                        chart_map,
                        rel_map,
                        theme,
                        runs,
                        comment_marks,
                        link_href.clone(),
                        link_anchor.clone(),
                        preserve_segment_boundary,
                        revision,
                        field.in_toc(),
                        depth,
                        diagnostics,
                        collect_run_diagnostics,
                        Some(RunSegment {
                            first,
                            last,
                            rpr: run_rpr,
                            fmt: segment_fmt.get_or_insert_with(|| {
                                run_formatting(run_rpr, base_run, style_map)
                            }),
                        }),
                    );
                    collect_run_diagnostics = false;
                    preserve_segment_boundary = false;
                }

                match attr_w(child, "fldCharType").as_deref() {
                    Some("begin") => begin_complex_field(
                        field,
                        r_node,
                        child,
                        &mut checkbox_cache,
                        &mut control_fmt,
                    ),
                    Some("separate") => {
                        separate_complex_field(field, runs, complex_field_boundaries)
                    }
                    Some("end") => end_complex_field(
                        field,
                        base_run,
                        theme,
                        revision,
                        link,
                        runs,
                        complex_field_boundaries,
                    ),
                    _ => {}
                }
                preserve_segment_boundary |=
                    field.at_reference_edge(complex_field_boundaries, runs.len());
                continue;
            }

            if child_name == "instrText" {
                if field.top().is_some_and(|frame| !frame.past_separate) {
                    let needs_fmt = field.top().and_then(|frame| frame.fmt.as_ref()).is_none();
                    let fmt = needs_fmt.then(&mut control_fmt);
                    let mut became_toc = false;
                    if let Some(frame) = field.top_mut() {
                        let text = child.text().unwrap_or("");
                        frame.instruction.push_str(text);
                        // Classify incrementally so enclosing TOC result runs
                        // receive their display semantics before `separate`.
                        if frame.toc_scan.feed_is_toc(text) && !frame.is_toc {
                            frame.is_toc = true;
                            became_toc = true;
                        }
                        if let Some(fmt) = fmt {
                            frame.fmt = Some(fmt);
                        }
                    }
                    if became_toc {
                        field.open_toc_frames += 1;
                    }
                }
                continue;
            }

            if field.top().is_some_and(|frame| !frame.past_separate) {
                continue;
            }
            if field.top().is_some_and(|frame| frame.substitute) {
                if child_name == "t" {
                    let text = child.text().unwrap_or("");
                    if !text.is_empty() {
                        let cached_result_fmt = control_fmt();
                        if let Some(frame) = field.top_mut() {
                            frame.fallback.push_str(text);
                            if frame.result_fmt.is_none() {
                                frame.result_fmt = Some(cached_result_fmt);
                                frame.result_link = link.cloned();
                            }
                        }
                    }
                }
                continue;
            }
            if child_name != "rPr" {
                let first = visible.map_or(child, |(first, _)| first);
                visible = Some((first, child));
            }
        }

        if let Some((first, last)) = visible {
            parse_run_inner(
                r_node,
                base_run,
                style_map,
                num_map,
                media_map,
                chart_map,
                rel_map,
                theme,
                runs,
                comment_marks,
                link_href,
                link_anchor,
                preserve_segment_boundary,
                revision,
                field.in_toc(),
                depth,
                diagnostics,
                collect_run_diagnostics,
                Some(RunSegment {
                    first,
                    last,
                    rpr: run_rpr,
                    fmt: segment_fmt
                        .get_or_insert_with(|| run_formatting(run_rpr, base_run, style_map)),
                }),
            );
        }
        return;
    }

    // No field markup in this run. Existing open-field state still decides
    // whether its content is instruction data, a swallowed stored result, or
    // visible result content.
    if field.top().is_some_and(|frame| !frame.past_separate) {
        return;
    }
    if field.top().is_some_and(|frame| frame.substitute) {
        let swallowed = r_node
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "t")
            .filter_map(|node| node.text())
            .collect::<String>();
        if !swallowed.is_empty() {
            let cached_result_fmt = field_control_run_fmt(r_node, base_run);
            if let Some(frame) = field.top_mut() {
                frame.fallback.push_str(&swallowed);
                if frame.result_fmt.is_none() {
                    frame.result_fmt = Some(cached_result_fmt);
                    frame.result_link = link.cloned();
                }
            }
        }
        return;
    }
    // top frame past_separate && !substitute (or no open field) → render the result.

    // Normal run
    let in_toc = field.in_toc();
    // ECMA-376 §17.16.5.45/§17.16.5.51: PAGEREF/REF `\\h` makes the
    // cached result a link to the referenced bookmark even without an enclosing
    // `<w:hyperlink>`. An authored external hyperlink still wins downstream.
    let field_hyperlink_anchor = field.result_hyperlink_anchor();
    let link_anchor = link_anchor.or_else(|| field_hyperlink_anchor.clone());
    let link_href = if link_href.is_some() {
        link_href
    } else if field_hyperlink_anchor.is_some() {
        Some(None)
    } else {
        None
    };
    parse_run_inner(
        r_node,
        base_run,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        runs,
        comment_marks,
        link_href,
        link_anchor,
        preserve_comment_boundary,
        revision,
        in_toc,
        depth,
        diagnostics,
        true,
        None,
    );
}

struct ComplexFieldSemantics {
    pub(super) field_type: String,
    hyperlink_anchor: Option<String>,
}

/// Classify the complex-field facts needed by acquisition. REF (§17.16.5.51)
/// and PAGEREF (§17.16.5.45) both use the first field argument as a bookmark;
/// their field-specific `\\h` switch creates an internal hyperlink to it.
fn classify_complex_field(instr: &str) -> ComplexFieldSemantics {
    let tokens: Vec<&str> = instr.split_whitespace().collect();
    let token = tokens.first().copied().unwrap_or_default();
    let field_type = if token.eq_ignore_ascii_case("REF") {
        "ref"
    } else if token.eq_ignore_ascii_case("PAGEREF") {
        "pageRef"
    } else {
        "other"
    };
    let has_hyperlink_switch = tokens
        .iter()
        .skip(2)
        .any(|candidate| candidate.eq_ignore_ascii_case("\\h"));
    let hyperlink_anchor = if field_type != "other" && has_hyperlink_switch {
        tokens
            .get(1)
            .map(|target| target.trim_matches(['\'', '"']).to_string())
            .filter(|target| !target.is_empty())
    } else {
        None
    };
    ComplexFieldSemantics {
        field_type: field_type.to_string(),
        hyperlink_anchor,
    }
}

fn complex_field_boundary(
    frame: &FieldFrame,
    boundary: &str,
    run_index: usize,
) -> ComplexFieldBoundaryWire {
    ComplexFieldBoundaryWire {
        occurrence_id: frame.occurrence_id,
        boundary: boundary.to_string(),
        run_index,
        field_type: frame.field_type.clone(),
        instruction: frame.instruction.trim().to_string(),
        hyperlink_anchor: frame.hyperlink_anchor.clone(),
        locked: frame.locked && is_reference(&frame.field_type, &frame.instruction),
    }
}

/// Whether layout computes the result of a complex field.
fn is_reference(field_type: &str, instruction: &str) -> bool {
    field_type == "pageRef" || crate::style_references::is_field(instruction)
}

fn extract_text_from_runs(node: roxmltree::Node) -> String {
    let mut out = String::new();
    for n in node.descendants() {
        if n.is_element() && n.tag_name().name() == "t" {
            if let Some(t) = n.text() {
                out.push_str(t);
            }
        }
    }
    out
}

fn resolved_run_font_slots(fmt: &RunFmt, theme: &ThemeColors) -> Option<RunFontSlots> {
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

/// Record a hosting run's §17.3.2.24 position on its inline (non-anchor) object.
fn set_inline_object_position(run: &mut DocRun, position: Option<f64>) {
    match run {
        DocRun::Shape(shape) if shape.inline => shape.inline_position = position,
        DocRun::Image(image) if !image.anchor => image.inline_position = position,
        DocRun::Chart(chart) if !chart.anchor => chart.inline_position = position,
        // An unavailable inline picture or chart keeps the position its
        // resource would have.
        DocRun::UnavailableDrawing(drawing) if drawing.anchor_acquisition.is_none() => {
            drawing.inline_position = position
        }
        _ => {}
    }
}

/// Whether a §17.3.2.20 axis is automatic for Canvas
/// (`TextRun::lang_east_asia_automatic`): the deepest level that names the
/// attribute names it empty (`empty`) while the per-attribute merge keeps an
/// inherited `regional` tag. An omitted attribute inherits and is not automatic.
fn language_axis_automatic(regional: &Option<String>, empty: bool) -> bool {
    regional.is_some() && empty
}

fn resolved_run_font_facts(fmt: &RunFmt, theme: &ThemeColors) -> RunFontFacts {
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
fn line_break_font_facts(fmt: &RunFmt, font_size: f64, theme: &ThemeColors) -> Box<RunFontFacts> {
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
fn omit_repeated_line_break_fonts(runs: &mut [DocRun]) {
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
fn ruby_typography_wire(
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

fn run_typography_wire(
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

fn make_field_run(
    instr: &str,
    fmt: &RunFmt,
    fallback: &str,
    theme: &ThemeColors,
    revision: Option<&RunRevision>,
    link: Option<&HyperlinkTarget>,
) -> DocRun {
    let field_type = classify_field(instr);
    DocRun::Field(Box::new(FieldRun {
        field_type,
        instruction: instr.trim().to_string(),
        fallback_text: fallback.to_string(),
        is_link: link.is_some(),
        hyperlink: link.and_then(|target| target.href.clone()),
        hyperlink_anchor: link.and_then(|target| target.anchor.clone()),
        bold: fmt.bold.unwrap_or(false),
        italic: fmt.italic.unwrap_or(false),
        underline: fmt.underline.unwrap_or(false),
        strikethrough: fmt.strikethrough.unwrap_or(false),
        font_size: fmt.font_size.unwrap_or(DEFAULT_FONT_SIZE),
        color: fmt.color.clone(),
        font_family: theme
            .resolve_font_ref(fmt.font_family_ascii.clone())
            .or_else(|| theme.resolve_font_ref(fmt.font_family_east_asia.clone())),
        font_family_high_ansi: theme.resolve_font_ref(fmt.font_family_high_ansi.clone()),
        font_slots: resolved_run_font_slots(fmt, theme),
        font_family_east_asia: theme.resolve_font_ref(fmt.font_family_east_asia.clone()),
        font_hint: fmt.font_hint.clone(),
        rtl: fmt.rtl,
        cs: fmt.cs_toggle,
        font_family_cs: theme.resolve_font_ref(fmt.font_family_cs.clone()),
        font_size_cs: fmt.complex_script_size(),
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
        background: crate::styles::run_displayed_background(fmt),
        vert_align: fmt.script_alignment(),
        all_caps: fmt.all_caps.unwrap_or(false),
        small_caps: fmt.small_caps.unwrap_or(false),
        double_strikethrough: fmt.dstrike.unwrap_or(false),
        effects: fmt.effects.resolved(),
        highlight: fmt.highlight.clone(),
        emphasis_mark: fmt.emphasis_mark.clone(),
        typography_acquisition: Some(run_typography_wire(fmt, None, revision)),
        locked: false,
    }))
}

fn classify_field(instr: &str) -> String {
    let token = instr
        .split_whitespace()
        .next()
        .unwrap_or("")
        .to_ascii_uppercase();
    match token.as_str() {
        "PAGE" => "page".to_string(),
        "NUMPAGES" => "numPages".to_string(),
        // ECMA-376 §17.16.5.16 DATE / §17.16.5.72 TIME — display the CURRENT
        // date/time filtered through the field's `\@` date-time picture
        // (§17.16.4.1). Classified as recomputable so the fldChar `separate`
        // handler sets `substitute=true`: the authored cached result is swallowed
        // (and preserved as the run's `fallback_text`) and the renderer formats
        // the injected current time from the instruction's picture instead.
        "DATE" => "date".to_string(),
        "TIME" => "time".to_string(),
        // §17.16.17 ffData/checkBox supplies the semantic state. The parser
        // emits a stable text fallback so Canvas layout and paint retain one
        // visible inline control even when the legacy field has no cached run.
        "FORMCHECKBOX" => "checkbox".to_string(),
        _ => "other".to_string(),
    }
}

fn has_mergeformat_switch(instr: &str) -> bool {
    let mut tokens = instr.split_whitespace();
    let mut previous = tokens.next();
    for token in tokens {
        if previous == Some("\\*") && token.eq_ignore_ascii_case("MERGEFORMAT") {
            return true;
        }
        previous = Some(token);
    }
    false
}

/// The UTF-16 length of a run text that only grows, counted once for
/// all the `<w:noBreakHyphen/>` of the run.
#[derive(Default)]
struct CountedText {
    run: usize,
    bytes: usize,
    utf16: usize,
}

impl CountedText {
    fn utf16_len(&mut self, run: usize, text: &str) -> usize {
        if self.run != run {
            *self = Self {
                run,
                ..Self::default()
            };
        }
        self.utf16 += text[self.bytes..].encode_utf16().count();
        self.bytes = text.len();
        self.utf16
    }
}

/// True when `a` and `b` would render identically but for their `text`
/// content, so appending `b.text` onto `a.text` and dropping `b` changes
/// nothing visible. Used to absorb a `<w:noBreakHyphen/>`-injected "-" into a
/// visually-matching neighbour that Word happened to author as a separate
/// `<w:r>` (see the "noBreakHyphen" arm above) — the split into multiple runs
/// carries no formatting difference, so the RUN boundary itself must not
/// become a line-breaking position (§17.3.3.18).
///
/// `ruby` / `revision` / `note_ref` are excluded from the field list on
/// purpose: any run carrying one of those is semantically special (a ruby
/// base, a tracked-change span, a footnote/endnote reference marker), so we
/// require BOTH sides to have none of them rather than compare their
/// contents — merging text into (or out of) such a run would be wrong even
/// if the annotation happened to match.
fn text_runs_mergeable(a: &TextRun, b: &TextRun) -> bool {
    // A separator marker run stays its own empty run: text before or after
    // it in the same `w:r` never joins it.
    !a.note_separator_marker
        && !b.note_separator_marker
        && !a.optional_hyphen
        && !b.optional_hyphen
        && !a.symbol_character
        && !b.symbol_character
        && a.ruby.is_none()
        && b.ruby.is_none()
        && a.revision.is_none()
        && b.revision.is_none()
        && a.note_ref.is_none()
        && b.note_ref.is_none()
        && a.bold == b.bold
        && a.italic == b.italic
        && a.underline == b.underline
        && a.underline_style == b.underline_style
        && a.underline_color == b.underline_color
        && a.strikethrough == b.strikethrough
        && a.font_size == b.font_size
        && a.color == b.color
        && a.font_family == b.font_family
        && a.font_family_high_ansi == b.font_family_high_ansi
        && a.font_slots == b.font_slots
        && a.font_family_east_asia == b.font_family_east_asia
        && a.font_hint == b.font_hint
        && a.is_link == b.is_link
        && a.background == b.background
        && a.color_auto == b.color_auto
        && a.border == b.border
        && a.vert_align == b.vert_align
        && a.hyperlink == b.hyperlink
        && a.hyperlink_anchor == b.hyperlink_anchor
        && a.all_caps == b.all_caps
        && a.small_caps == b.small_caps
        && a.double_strikethrough == b.double_strikethrough
        && a.effects == b.effects
        && a.highlight == b.highlight
        && a.emphasis_mark == b.emphasis_mark
        && a.rtl == b.rtl
        && a.cs == b.cs
        && a.font_family_cs == b.font_family_cs
        && a.font_size_cs == b.font_size_cs
        && a.bold_cs == b.bold_cs
        && a.italic_cs == b.italic_cs
        && a.lang_bidi == b.lang_bidi
        && a.lang_east_asia == b.lang_east_asia
        && a.lang == b.lang
        && a.lang_east_asia_automatic == b.lang_east_asia_automatic
        && a.lang_bidi_automatic == b.lang_bidi_automatic
        && a.snap_to_grid == b.snap_to_grid
        // Character metrics change measured or painted geometry, so every one
        // must match before a noBreakHyphen run can be folded into its neighbour.
        && a.char_spacing == b.char_spacing
        && a.fit_text_val == b.fit_text_val
        && a.fit_text_id == b.fit_text_id
        && a.char_scale == b.char_scale
        && a.position == b.position
        && a.kerning == b.kerning
        && a.east_asian_vert == b.east_asian_vert
        && a.east_asian_vert_compress == b.east_asian_vert_compress
        // Public-equivalent runs can still differ in theme/shadow/frame or raw
        // diagnostic facts. Merging them would discard the second run's private
        // acquisition contract before retained layout sees it.
        && a.typography_acquisition == b.typography_acquisition
}

/// Prepend the zero-advance host-character metrics for a floating DrawingML
/// payload. The metrics belong to the enclosing WordprocessingML `<w:r>`, so a
/// group expanded into multiple drawing runs must still receive exactly one.
fn prepend_anchor_host_metrics(
    drawing_runs: &mut Vec<DocRun>,
    anchor_host_metrics: &AnchorHostMetrics,
) {
    let has_floating_drawing = drawing_runs.iter().any(|run| match run {
        DocRun::Image(image) => image.anchor,
        DocRun::Chart(chart) => chart.anchor,
        DocRun::UnavailableDrawing(drawing) => drawing.anchor_acquisition.is_some(),
        // A `wp:inline` shape (§20.4.2.8) is in the line, not floating: it has
        // no zero-advance host character (issue #2063).
        DocRun::Shape(shape) => !shape.inline,
        _ => false,
    });
    if has_floating_drawing {
        let occurrence_id = drawing_runs
            .iter()
            .find_map(|run| match run {
                DocRun::Image(image) => image.anchor_acquisition.as_ref(),
                DocRun::Chart(chart) => chart.anchor_acquisition.as_ref(),
                DocRun::UnavailableDrawing(drawing) => drawing.anchor_acquisition.as_ref(),
                DocRun::Shape(shape) => shape.anchor_acquisition.as_ref(),
                _ => None,
            })
            .map(|facts| facts.occurrence_id.clone());
        let mut host = anchor_host_metrics.clone();
        host.anchor_occurrence_id = occurrence_id;
        drawing_runs.insert(0, DocRun::AnchorHost(host));
    }
}

/// Run formatting: the paragraph-level `base_run`, then the rStyle chain
/// (§17.3.2.29), then direct rPr. ECMA-376 §17.7.2 (Style Hierarchy) applies
/// character styles ON TOP of the paragraph's run formatting (Document
/// defaults < Table < Numbering < Paragraph < Character < Direct); they must
/// not re-introduce docDefaults or the default paragraph style — those are
/// already baked into base_run.
fn run_formatting(
    rpr_node: Option<roxmltree::Node>,
    base_run: &RunFmt,
    style_map: &StyleMap,
) -> RunFmt {
    let mut fmt = base_run.clone();
    if let Some(rpr) = rpr_node {
        if let Some(rs) = child_w(rpr, "rStyle").and_then(|n| attr_w(n, "val")) {
            let style_run = style_map.resolve_run_style(&rs);
            apply_character_style(&mut fmt, &style_run, style_map);
        }
        let direct = parse_run_fmt(rpr);
        apply_run(&mut fmt, &direct);
    }
    fmt
}

/// One visible stretch of a run that also carries complex-field markup: the
/// element children from `first` to `last` (inclusive siblings) other than
/// `rPr` and `instrText`, with the run's `rPr` found once for every segment.
#[derive(Clone, Copy)]
struct RunSegment<'a, 'input, 'f> {
    pub(super) first: roxmltree::Node<'a, 'input>,
    pub(super) last: roxmltree::Node<'a, 'input>,
    pub(super) rpr: Option<roxmltree::Node<'a, 'input>>,
    /// [`run_formatting`] of the whole run, resolved once.
    pub(super) fmt: &'f RunFmt,
}

impl<'a, 'input> RunSegment<'a, 'input, '_> {
    fn children(self) -> impl Iterator<Item = roxmltree::Node<'a, 'input>> {
        let last = self.last.id();
        std::iter::successors(Some(self.first), move |node| {
            (node.id() != last).then(|| node.next_sibling()).flatten()
        })
        .filter(|node| node.is_element() && !matches!(node.tag_name().name(), "rPr" | "instrText"))
    }
}

// Same parse-context threading as handle_run_in_para.
#[allow(clippy::too_many_arguments)]
fn parse_run_inner(
    node: roxmltree::Node,
    base_run: &RunFmt,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    runs: &mut Vec<DocRun>,
    comment_marks: &mut Vec<crate::types::DocxCommentMark>,
    link_href: Option<Option<String>>,
    // §17.16.23 `w:anchor` — internal bookmark target, threaded alongside
    // `link_href`. `None` when the link has no anchor / this is not a link run.
    link_anchor: Option<String>,
    preserve_comment_boundary: bool,
    revision: Option<&RunRevision>,
    // True when this run is part of a TOC field's result (§17.16.5.69). Used to
    // suppress the Hyperlink character style's blue/underline on TOC entries.
    in_toc: bool,
    depth: DepthGuard,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
    collect_run_diagnostics: bool,
    segment: Option<RunSegment<'_, '_, '_>>,
) {
    // Merge run-level formatting. A field-bearing run resolves it once for
    // all of its visible segments.
    let (rpr_node, mut fmt) = match segment {
        // A hidden run is skipped below before any copy is needed; check the
        // shared formatting first so hidden segments cost nothing.
        Some(segment) if segment.fmt.vanish.unwrap_or(false) => return,
        Some(segment) => (segment.rpr, segment.fmt.clone()),
        None => {
            let rpr_node = child_w(node, "rPr");
            (rpr_node, run_formatting(rpr_node, base_run, style_map))
        }
    };

    // Skip hidden runs entirely
    if fmt.vanish.unwrap_or(false) {
        return;
    }
    if collect_run_diagnostics {
        collect_text_effect_diagnostic(rpr_node, diagnostics);
    }

    // Word renders TOC-field hyperlinks with the surrounding TOC paragraph style,
    // NOT the Hyperlink character style's blue/underline — the entries carry
    // rStyle="Hyperlink" only for navigation. (Word runtime behavior; ECMA-376
    // §17.16.5.69 doesn't pin field-result display.) We revert only color and
    // underline back to the paragraph base (TOC1/TOC2), so the bold/italic those
    // styles supply (PR #524) is kept. A standalone internal link OUTSIDE a TOC
    // field keeps its Hyperlink blue/underline (PR #516). Restricted to actual
    // hyperlink runs (`link_href.is_some()`) so non-link TOC runs are untouched.
    if in_toc && link_href.is_some() {
        fmt.color = base_run.color.clone();
        fmt.color_auto = base_run.color_auto;
        fmt.underline = base_run.underline;
    }

    // ECMA-376 §17.16.22 (<w:hyperlink>) defines link *structure* only — the
    // r:id / w:anchor targets and click behaviour. It carries no visual styling.
    // A link's blue/underline appearance comes entirely from the run's character
    // style (typically `rStyle="Hyperlink"`, §17.3.2.29) plus any direct rPr, which
    // are already resolved into `fmt` above. So both external (URL) and internal
    // (anchor: TOC entries, cross-references) links honour the resolved `fmt`
    // identically; we do not strip styling from internal links nor synthesize
    // blue/underline for external ones. `is_link` still records link presence so
    // the renderer can hit-test, and `hyperlink` carries the resolved href.
    let is_link = link_href.is_some();
    let hyperlink = link_href.clone().flatten();
    // §17.16.23 — internal bookmark target. Recorded independently of the
    // external URL: when a link has both, `hyperlink` (external) wins downstream
    // but the anchor is preserved here; an anchor-only link surfaces here alone.
    let hyperlink_anchor = link_anchor.clone();

    let bold = fmt.bold.unwrap_or(false);
    let italic = fmt.italic.unwrap_or(false);
    let underline = fmt.underline.unwrap_or(false);
    // §17.3.2.40 underline style / colour. Only carried when the run is actually
    // underlined (a stale inherited style behind a `w:u val="none"` must not
    // surface). `underline_style` stays raw ST_Underline (§17.18.99); the
    // renderer maps it to DrawingML §20.1.10.82 for `core::drawUnderline`.
    let underline_style = if underline {
        fmt.underline_style.clone()
    } else {
        None
    };
    let underline_color = if underline {
        fmt.underline_color.clone()
    } else {
        None
    };
    let strikethrough = fmt.strikethrough.unwrap_or(false);
    let font_size = fmt.font_size.unwrap_or(DEFAULT_FONT_SIZE);
    let color = fmt.color.clone();
    let font_family = theme
        .resolve_font_ref(fmt.font_family_ascii.clone())
        .or_else(|| theme.resolve_font_ref(fmt.font_family_east_asia.clone()));
    let font_family_high_ansi = theme.resolve_font_ref(fmt.font_family_high_ansi.clone());
    let font_slots = resolved_run_font_slots(&fmt, theme);
    // ECMA-376 §17.3.2.26 eastAsia axis, resolved INDEPENDENTLY of ascii so the
    // renderer can pick per character (CJK glyphs → eastAsia face). `font_family`
    // above keeps the conflated single-font fallback for non-per-char paths.
    let font_family_east_asia = theme.resolve_font_ref(fmt.font_family_east_asia.clone());
    // A floating drawing remains attached to an anchor character in this run.
    // ECMA-376 §20.4.2.3 defines the floating placement; Word's line formatter
    // still sizes that anchor character from the resolved §17.3.2 run
    // properties. Preserve those metrics on emitted shapes instead of dropping
    // them at the parser/model boundary.
    let anchor_host_metrics = AnchorHostMetrics {
        font_size,
        font_family: font_family.clone(),
        font_family_east_asia: font_family_east_asia.clone(),
        bold,
        italic,
        anchor_occurrence_id: None,
        list_label: None,
    };
    // ECMA-376 §17.3.2.24: the hosting run's raise/lower moves its inline
    // objects like its text (WORD_INLINE_OBJECT_POSITION).
    let inline_position = fmt
        .position
        .filter(|value| *value != 0.0 && value.is_finite());
    let attach_drawing_run_facts = |drawing_runs: &mut Vec<DocRun>| {
        // An inline drawing is one character of this resolved outer run.
        // Preserve all font slots before its text-box content starts a separate
        // story. It needs automatic leading, not a synthetic anchor character.
        let mut facts = None;
        for drawing in drawing_runs.iter_mut() {
            set_inline_object_position(drawing, inline_position);
            let target = match drawing {
                DocRun::Shape(shape) if shape.inline => Some(&mut shape.inline_object_font_facts),
                DocRun::Image(image) if !image.anchor => Some(&mut image.inline_object_font_facts),
                // An inline picture placeholder carries the picture's run facts.
                DocRun::UnavailableDrawing(drawing)
                    if drawing.anchor_acquisition.is_none()
                        && matches!(
                            drawing.resource_kind,
                            UnavailableDrawingResourceKind::Image
                        ) =>
                {
                    Some(&mut drawing.inline_object_font_facts)
                }
                _ => None,
            };
            if let Some(target) = target {
                let facts = facts.get_or_insert_with(|| {
                    let mut facts = resolved_run_font_facts(&fmt, theme);
                    facts.font_size.get_or_insert(font_size);
                    facts
                });
                *target = Some(Box::new(facts.clone()));
            }
        }
        prepend_anchor_host_metrics(drawing_runs, &anchor_host_metrics);
    };
    let vert_align = fmt.script_alignment();
    let all_caps = fmt.all_caps.unwrap_or(false);
    let small_caps = fmt.small_caps.unwrap_or(false);
    let double_strikethrough = fmt.dstrike.unwrap_or(false);
    let effects = fmt.effects.resolved();
    let highlight = fmt.highlight.clone();
    // ECMA-376 §17.3.2.12 w:em — emphasis mark (boten). Travels to the model so
    // the renderer can stamp the per-glyph mark; does not affect layout metrics.
    let emphasis_mark = fmt.emphasis_mark.clone();
    // Run-level color=auto (§17.3.2.6) and border/box (§17.3.2.4). color_auto
    // travels so the renderer can pick black/white from the effective
    // background (implementation-defined contrast; no normative algorithm); the
    // EdgeBorder is mapped to the serialized RunBorder shape.
    let color_auto = fmt.color_auto;
    let border = fmt.border.as_ref().map(|b| crate::types::RunBorder {
        style: b.style.clone(),
        color: b.color.clone(),
        width: b.width,
        space: b.space,
    });
    // RTL / complex-script properties (ECMA-376 §17.3.2.30 / §17.3.2.26 /
    // §17.3.2.39). The renderer uses `rtl` to drive complex-script shaping and
    // the UAX#9 reordering / direction-mirroring pass. The cs font goes through
    // the same theme-ref resolution as the ascii/eastAsia axes so consumers
    // receive a literal family.
    let rtl = fmt.rtl;
    let cs_toggle = fmt.cs_toggle;
    let font_family_cs = theme.resolve_font_ref(fmt.font_family_cs.clone());
    let font_size_cs = fmt.complex_script_size();
    // Complex-script bold / italic (ECMA-376 §17.3.2.3 / §17.3.2.17) and the
    // complex-script language tag (§17.3.2.20). Recorded so the renderer can
    // route cs-classified content to cs formatting and decide AN digit ordering.
    let bold_cs = fmt.bold_cs;
    let italic_cs = fmt.italic_cs;
    let lang_bidi = fmt.lang_bidi.clone();
    let lang_east_asia = fmt.lang_east_asia.clone();
    let lang = fmt.lang.clone();
    let lang_east_asia_automatic =
        language_axis_automatic(&fmt.lang_east_asia, fmt.lang_east_asia_empty);
    let lang_bidi_automatic = language_axis_automatic(&fmt.lang_bidi, fmt.lang_bidi_empty);
    let font_hint = fmt.font_hint.clone();
    let snap_to_grid = fmt.snap_to_grid;
    // Run character metrics (ECMA-376 §17.3.2.35 spacing / §17.3.2.43 w /
    // §17.3.2.24 position / §17.3.2.19 kern), resolved through the style chain
    // into `fmt`. The renderer applies char_spacing via ctx.letterSpacing,
    // char_scale as a horizontal glyph stretch, position as a baseline y-offset,
    // and kern as the ctx.fontKerning threshold (all measure==paint).
    let char_spacing = fmt.char_spacing;
    let fit_text_val = fmt.fit_text.as_ref().map(|fit_text| fit_text.val);
    let fit_text_id = fmt
        .fit_text
        .as_ref()
        .and_then(|fit_text| fit_text.id.clone());
    let char_scale = fmt.char_scale;
    let position = fmt.position;
    let kerning = fmt.kerning;
    // East Asian typography (ECMA-376 §17.3.2.10 eastAsianLayout), resolved
    // through the style chain into `fmt`. `east_asian_vert` (縦中横) drives the
    // vertical (tbRl) renderer's horizontal-in-vertical cell; `vert_compress`
    // fits it to the line height. `combine`/`combine_brackets` are carried for a
    // future two-lines-in-one implementation (parsed, not yet drawn).
    let east_asian_vert = fmt.east_asian_vert;
    let east_asian_vert_compress = fmt.east_asian_vert_compress;
    let east_asian_combine = fmt.east_asian_combine;
    let east_asian_combine_brackets = fmt.east_asian_combine_brackets.clone();
    let typography_acquisition = Some(run_typography_wire(&fmt, None, revision));

    // Set by the "noBreakHyphen" arm below when it just pushed/extended a text
    // run for a `<w:noBreakHyphen/>` — tells the VERY NEXT loop iteration's
    // "t"/"delText" arm (if any) to merge into that same run rather than
    // start a new segment, so a same-`<w:r>` `<w:noBreakHyphen/><w:t>…</w:t>`
    // pair (the 2nd/3rd runs of the §17.3.3.18 spec example) collapses to one
    // text run and carries no run-boundary line-break opportunity. Cleared at
    // the top of every iteration so it only ever bridges ONE adjacent pair.
    let mut merge_into_prev_text = false;
    // The UTF-16 length of the last text run, as far as it was counted.
    let mut counted = CountedText::default();
    // A comment boundary is zero-width but must remain at its exact position in
    // CT_R child order. It prevents only the noBreakHyphen coalescing that would
    // otherwise erase that boundary; ordinary run children retain their order.
    let mut preserve_next_comment_boundary = preserve_comment_boundary;

    let children: Box<dyn Iterator<Item = roxmltree::Node>> = match segment {
        Some(segment) => Box::new(segment.children()),
        None => Box::new(node.children().filter(|n| n.is_element())),
    };
    for child in children {
        let merge_here = merge_into_prev_text;
        merge_into_prev_text = false;
        match child.tag_name().name() {
            "t" | "delText" => {
                // ECMA-376 §17.13.5: text inside <w:del> is wrapped in
                // <w:delText> instead of <w:t>, but otherwise carries the
                // same content. Accept both and attach the revision below.
                let text = child.text().unwrap_or("").to_string();
                if !text.is_empty() {
                    let this = TextRun {
                        text,
                        character_style_id: None,
                        no_break_before: false,
                        no_break_after: false,
                        no_break_hyphen_offsets: Vec::new(),
                        optional_hyphen: false,
                        ruby_base_continuation: false,
                        symbol_character: false,
                        space_advance_pt: None,
                        list_label: None,
                        field_value: false,
                        bold,
                        italic,
                        underline,
                        underline_style: underline_style.clone(),
                        underline_color: underline_color.clone(),
                        strikethrough,
                        font_size,
                        color: color.clone(),
                        font_family: font_family.clone(),
                        font_family_high_ansi: font_family_high_ansi.clone(),
                        font_slots: font_slots.clone(),
                        font_family_east_asia: font_family_east_asia.clone(),
                        font_hint: font_hint.clone(),
                        is_link,
                        background: crate::styles::run_displayed_background(&fmt),
                        color_auto,
                        border: border.clone(),
                        vert_align: vert_align.clone(),
                        hyperlink: hyperlink.clone(),
                        hyperlink_anchor: hyperlink_anchor.clone(),
                        all_caps,
                        small_caps,
                        double_strikethrough,
                        effects,
                        highlight: highlight.clone(),
                        emphasis_mark: emphasis_mark.clone(),
                        ruby: None,
                        revision: revision.cloned(),
                        rtl,
                        cs: cs_toggle,
                        font_family_cs: font_family_cs.clone(),
                        font_size_cs,
                        bold_cs,
                        italic_cs,
                        lang_bidi: lang_bidi.clone(),
                        lang_east_asia: lang_east_asia.clone(),
                        lang: lang.clone(),
                        lang_script_class: None,
                        lang_east_asia_automatic,
                        lang_bidi_automatic,
                        snap_to_grid,
                        char_spacing,
                        fit_text_val,
                        fit_text_id: fit_text_id.clone(),
                        char_scale,
                        position,
                        kerning,
                        east_asian_vert,
                        east_asian_vert_compress,
                        east_asian_combine,
                        east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                        note_ref: None,
                        note_separator_marker: false,
                        typography_acquisition: typography_acquisition.clone(),
                    };
                    let run_index = runs.len();
                    match runs.last_mut() {
                        Some(DocRun::Text(prev))
                            if merge_here
                                && !preserve_next_comment_boundary
                                && text_runs_mergeable(prev, &this) =>
                        {
                            let base_utf16 = counted.utf16_len(run_index, &prev.text);
                            prev.text.push_str(&this.text);
                            prev.no_break_hyphen_offsets.extend(
                                this.no_break_hyphen_offsets
                                    .iter()
                                    .map(|offset| base_utf16 + offset),
                            );
                            // The protected pair is now internal to this text
                            // token; do not extend it to the token's later end.
                            prev.no_break_after = false;
                        }
                        _ => runs.push(DocRun::Text(Box::new(this))),
                    }
                }
                preserve_next_comment_boundary = false;
            }
            "separator" | "continuationSeparator"
                if is_w_ns(child.tag_name().namespace())
                    && PARSING_SEPARATOR_STORY.with(std::cell::Cell::get) =>
            {
                // §17.11.23 / §17.11.1: the separator marker of a separator
                // story, kept in place as an empty marker run with its run
                // properties (only separator stories read it).
                let kind = if child.tag_name().name() == "separator" {
                    "separator"
                } else {
                    "continuationSeparator"
                };
                let omitted = revision.is_some_and(|revision| {
                    matches!(revision.kind.as_str(), "deletion" | "moveFrom")
                });
                PARSED_SEPARATOR_MARKERS.with(|markers| markers.borrow_mut().push((kind, omitted)));
                let this = TextRun {
                    text: String::new(),
                    character_style_id: None,
                    no_break_before: false,
                    no_break_after: false,
                    no_break_hyphen_offsets: Vec::new(),
                    optional_hyphen: false,
                    space_advance_pt: None,
                    list_label: None,
                    field_value: false,
                    bold,
                    italic,
                    underline,
                    underline_style: underline_style.clone(),
                    underline_color: underline_color.clone(),
                    strikethrough,
                    font_size,
                    color: color.clone(),
                    font_family: font_family.clone(),
                    font_family_high_ansi: font_family_high_ansi.clone(),
                    font_slots: font_slots.clone(),
                    font_family_east_asia: font_family_east_asia.clone(),
                    font_hint: font_hint.clone(),
                    is_link,
                    background: crate::styles::run_displayed_background(&fmt),
                    color_auto,
                    border: border.clone(),
                    vert_align: vert_align.clone(),
                    hyperlink: hyperlink.clone(),
                    hyperlink_anchor: hyperlink_anchor.clone(),
                    all_caps,
                    small_caps,
                    double_strikethrough,
                    effects,
                    highlight: highlight.clone(),
                    emphasis_mark: emphasis_mark.clone(),
                    ruby: None,
                    ruby_base_continuation: false,
                    symbol_character: false,
                    revision: revision.cloned(),
                    rtl,
                    cs: cs_toggle,
                    font_family_cs: font_family_cs.clone(),
                    font_size_cs,
                    bold_cs,
                    italic_cs,
                    lang_bidi: lang_bidi.clone(),
                    lang_east_asia: lang_east_asia.clone(),
                    lang: lang.clone(),
                    lang_script_class: None,
                    lang_east_asia_automatic,
                    lang_bidi_automatic,
                    snap_to_grid,
                    char_spacing,
                    fit_text_val,
                    fit_text_id: fit_text_id.clone(),
                    char_scale,
                    position,
                    kerning,
                    east_asian_vert,
                    east_asian_vert_compress,
                    east_asian_combine,
                    east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                    note_ref: None,
                    note_separator_marker: true,
                    typography_acquisition: typography_acquisition.clone(),
                };
                runs.push(DocRun::Text(Box::new(this)));
                preserve_next_comment_boundary = false;
            }
            "commentReference" if is_w_ns(child.tag_name().namespace()) => {
                // §17.13.4.5 is an EG_RunInnerContent child. Process it in XML
                // order so before-text, after-text, and between-text anchors do
                // not collapse to the run's leading boundary.
                push_comment_mark(comment_marks, "reference", attr_w(child, "id"), runs);
                preserve_next_comment_boundary = true;
            }
            "sym" => {
                // ECMA-376 §17.3.3.30 <w:sym w:font=".." w:char="F0A7"/> — an
                // explicit symbol character. `w:char` is the glyph's code point in
                // the named font's own (private) encoding, written as hex and
                // commonly PUA-shifted (U+F020–U+F0FF). We emit it as a one-glyph
                // text run whose font_family is the sym's `w:font` (overriding the
                // run's ascii axis for this glyph only), so the renderer's
                // Symbol/Wingdings → Unicode normalization (the same path the body
                // text and list markers use) maps it to the intended glyph. The
                // resolved sym font goes through the same theme font-ref resolution
                // as the rFonts axes. <w:sym> may sit between other text in the run,
                // so we emit it inline to preserve order.
                let sym_char = attr_w(child, "char")
                    .and_then(|v| u32::from_str_radix(v.trim(), 16).ok())
                    .and_then(char::from_u32);
                if let Some(c) = sym_char {
                    let sym_font = theme
                        .resolve_font_ref(attr_w(child, "font"))
                        .or_else(|| font_family.clone());
                    runs.push(DocRun::Text(Box::new(TextRun {
                        text: c.to_string(),
                        character_style_id: None,
                        no_break_before: false,
                        no_break_after: false,
                        no_break_hyphen_offsets: Vec::new(),
                        optional_hyphen: false,
                        ruby_base_continuation: false,
                        symbol_character: true,
                        space_advance_pt: None,
                        list_label: None,
                        field_value: false,
                        bold,
                        italic,
                        underline,
                        underline_style: underline_style.clone(),
                        underline_color: underline_color.clone(),
                        strikethrough,
                        font_size,
                        color: color.clone(),
                        font_family: sym_font.clone(),
                        font_family_high_ansi: sym_font.clone(),
                        font_slots: None,
                        // Keep the eastAsia axis pointed at the sym font too, so a
                        // glyph that happens to classify as CJK still resolves
                        // against the symbol font rather than the run's eastAsia
                        // face. PUA sym chars route to the Latin slot, so the ascii
                        // axis (`font_family`) is what actually drives rendering.
                        font_family_east_asia: sym_font,
                        font_hint: font_hint.clone(),
                        is_link,
                        background: crate::styles::run_displayed_background(&fmt),
                        color_auto,
                        border: border.clone(),
                        vert_align: vert_align.clone(),
                        hyperlink: hyperlink.clone(),
                        hyperlink_anchor: hyperlink_anchor.clone(),
                        all_caps,
                        small_caps,
                        double_strikethrough,
                        effects,
                        highlight: highlight.clone(),
                        emphasis_mark: emphasis_mark.clone(),
                        ruby: None,
                        revision: revision.cloned(),
                        rtl,
                        cs: cs_toggle,
                        font_family_cs: font_family_cs.clone(),
                        font_size_cs,
                        bold_cs,
                        italic_cs,
                        lang_bidi: lang_bidi.clone(),
                        lang_east_asia: lang_east_asia.clone(),
                        lang: lang.clone(),
                        lang_script_class: None,
                        lang_east_asia_automatic,
                        lang_bidi_automatic,
                        snap_to_grid,
                        char_spacing,
                        fit_text_val,
                        fit_text_id: fit_text_id.clone(),
                        char_scale,
                        position,
                        kerning,
                        east_asian_vert,
                        east_asian_vert_compress,
                        east_asian_combine,
                        east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                        note_ref: None,
                        note_separator_marker: false,
                        typography_acquisition: typography_acquisition.clone(),
                    })));
                }
            }
            "tab" => {
                // w:tab emits a horizontal tab character; layout handles tab stop alignment.
                runs.push(DocRun::Text(Box::new(TextRun {
                    text: "\t".to_string(),
                    character_style_id: None,
                    no_break_before: false,
                    no_break_after: false,
                    no_break_hyphen_offsets: Vec::new(),
                    optional_hyphen: false,
                    ruby_base_continuation: false,
                    symbol_character: false,
                    space_advance_pt: None,
                    list_label: None,
                    field_value: false,
                    bold,
                    italic,
                    underline,
                    underline_style: underline_style.clone(),
                    underline_color: underline_color.clone(),
                    strikethrough,
                    font_size,
                    color: color.clone(),
                    font_family: font_family.clone(),
                    font_family_high_ansi: font_family_high_ansi.clone(),
                    font_slots: font_slots.clone(),
                    font_family_east_asia: font_family_east_asia.clone(),
                    font_hint: font_hint.clone(),
                    is_link,
                    background: crate::styles::run_displayed_background(&fmt),
                    color_auto,
                    border: border.clone(),
                    vert_align: vert_align.clone(),
                    hyperlink: hyperlink.clone(),
                    hyperlink_anchor: hyperlink_anchor.clone(),
                    all_caps,
                    small_caps,
                    double_strikethrough,
                    effects,
                    highlight: highlight.clone(),
                    emphasis_mark: emphasis_mark.clone(),
                    ruby: None,
                    revision: revision.cloned(),
                    rtl,
                    cs: cs_toggle,
                    font_family_cs: font_family_cs.clone(),
                    font_size_cs,
                    bold_cs,
                    italic_cs,
                    lang_bidi: lang_bidi.clone(),
                    lang_east_asia: lang_east_asia.clone(),
                    lang: lang.clone(),
                    lang_script_class: None,
                    lang_east_asia_automatic,
                    lang_bidi_automatic,
                    snap_to_grid,
                    char_spacing,
                    fit_text_val,
                    fit_text_id: fit_text_id.clone(),
                    char_scale,
                    position,
                    kerning,
                    east_asian_vert,
                    east_asian_vert_compress,
                    east_asian_combine,
                    east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                    note_ref: None,
                    note_separator_marker: false,
                    typography_acquisition: typography_acquisition.clone(),
                })));
            }
            "br" => {
                let break_type = attr_w(child, "type")
                    .as_deref()
                    .map(|v| match v {
                        "page" => BreakType::Page,
                        "column" => BreakType::Column,
                        _ => BreakType::Line,
                    })
                    .unwrap_or(BreakType::Line);
                // §17.3.3.1 `w:clear` (ST_BrClear, §17.18.3) only chooses where a
                // text-wrapping break restarts; page and column breaks ignore it.
                // `none`, an unknown value and an absent attribute are the
                // ordinary break.
                let clear = match break_type {
                    BreakType::Line => match attr_w(child, "clear").as_deref() {
                        Some("left") => Some(BreakClear::Left),
                        Some("right") => Some(BreakClear::Right),
                        Some("all") => Some(BreakClear::All),
                        _ => None,
                    },
                    _ => None,
                };
                let font_facts = match break_type {
                    BreakType::Line => Some(line_break_font_facts(&fmt, font_size, theme)),
                    _ => None,
                };
                runs.push(DocRun::Break {
                    break_type,
                    clear,
                    font_facts,
                });
            }
            "cr" => {
                // ECMA-376 §17.3.3.4 <w:cr> — a carriage return. The spec defines
                // its behaviour as "identical to a break character with null type
                // and clear attributes", i.e. a text-wrapping line break: end the
                // current line and continue on the next available one. So it emits
                // exactly the same model as <w:br/> (BreakType::Line). Previously
                // it fell into the `_ => {}` arm and silently vanished.
                runs.push(DocRun::Break {
                    break_type: BreakType::Line,
                    clear: None,
                    font_facts: Some(line_break_font_facts(&fmt, font_size, theme)),
                });
            }
            "noBreakHyphen" | "softHyphen" => {
                // ECMA-376 §17.3.3.18 <w:noBreakHyphen> — a non-breaking hyphen.
                // The spec: "display using the same glyph as the hyphen-minus
                // character (U+002D) … without that hyphen being a line breaking
                // position". We inject a real U+002D so it renders with the run's
                // own font (avoiding the tofu risk of U+2011 in fonts lacking that
                // glyph).
                //
                // Non-breaking is guaranteed WITHIN a single text token: the docx
                // line layout (`splitTextForLayout`) only opens break opportunities
                // at U+0020 spaces, never at hyphens, so a '-' embedded inside one
                // run's `text` is never itself a wrap point. But the spec's own
                // §17.3.3.18 example authors `<w:noBreakHyphen/>` as a SEPARATE
                // `<w:r>` from its neighbours ("999" | noBreakHyphen+"99" |
                // noBreakHyphen+"9999\", where"), and the TS line layout treats
                // every `DocRun` as its own breakable segment — so without
                // merging, the RUN BOUNDARY itself becomes an (incorrect) wrap
                // point, e.g. "999" / "-99" splitting across lines. Guard against
                // that by absorbing the hyphen into the immediately preceding run
                // when the two are visually identical but for text content (see
                // `text_runs_mergeable`) — this closes the exact case the spec
                // example exercises, where the hyphen and its predecessor differ
                // only by which `<w:r>` they were authored in. A same-`<w:r>`
                // `<w:t>` immediately following this element merges the same way
                // (see the "t" | "delText" arm above), so the whole spec example
                // collapses to one run and the boundary vanishes entirely.
                let optional = child.tag_name().name() == "softHyphen";
                let this = TextRun {
                    character_style_id: None,
                    text: if optional {
                        String::new()
                    } else {
                        "-".to_string()
                    },
                    optional_hyphen: optional,
                    ruby_base_continuation: false,
                    symbol_character: false,
                    space_advance_pt: None,
                    list_label: None,
                    field_value: false,
                    // If the hyphen cannot merge with the previous text run,
                    // this provenance closes the otherwise breakable run
                    // boundary for every formatting/revision/comment reason.
                    no_break_before: !optional,
                    no_break_after: !optional,
                    no_break_hyphen_offsets: if optional { Vec::new() } else { vec![1] },
                    bold,
                    italic,
                    underline,
                    underline_style: underline_style.clone(),
                    underline_color: underline_color.clone(),
                    strikethrough,
                    font_size,
                    color: color.clone(),
                    font_family: font_family.clone(),
                    font_family_high_ansi: font_family_high_ansi.clone(),
                    font_slots: font_slots.clone(),
                    font_family_east_asia: font_family_east_asia.clone(),
                    font_hint: font_hint.clone(),
                    is_link,
                    background: crate::styles::run_displayed_background(&fmt),
                    color_auto,
                    border: border.clone(),
                    vert_align: vert_align.clone(),
                    hyperlink: hyperlink.clone(),
                    hyperlink_anchor: hyperlink_anchor.clone(),
                    all_caps,
                    small_caps,
                    double_strikethrough,
                    effects,
                    highlight: highlight.clone(),
                    emphasis_mark: emphasis_mark.clone(),
                    ruby: None,
                    revision: revision.cloned(),
                    rtl,
                    cs: cs_toggle,
                    font_family_cs: font_family_cs.clone(),
                    font_size_cs,
                    bold_cs,
                    italic_cs,
                    lang_bidi: lang_bidi.clone(),
                    lang_east_asia: lang_east_asia.clone(),
                    lang: lang.clone(),
                    lang_script_class: None,
                    lang_east_asia_automatic,
                    lang_bidi_automatic,
                    snap_to_grid,
                    char_spacing,
                    fit_text_val,
                    fit_text_id: fit_text_id.clone(),
                    char_scale,
                    position,
                    kerning,
                    east_asian_vert,
                    east_asian_vert_compress,
                    east_asian_combine,
                    east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                    note_ref: None,
                    note_separator_marker: false,
                    typography_acquisition: typography_acquisition.clone(),
                };
                if optional {
                    // §17.3.3.29: the authored opportunity survives with its
                    // own formatting, although its unselected glyph has zero
                    // width. It can be chosen without automatic dictionary
                    // hyphenation. Never coalesce away this conditional owner.
                    runs.push(DocRun::Text(Box::new(this)));
                    merge_into_prev_text = false;
                    preserve_next_comment_boundary = false;
                    continue;
                }
                let run_index = runs.len();
                match runs.last_mut() {
                    Some(DocRun::Text(prev))
                        if !preserve_next_comment_boundary && text_runs_mergeable(prev, &this) =>
                    {
                        let base_utf16 = counted.utf16_len(run_index, &prev.text);
                        prev.text.push_str(&this.text);
                        prev.no_break_hyphen_offsets.extend(
                            this.no_break_hyphen_offsets
                                .iter()
                                .map(|offset| base_utf16 + offset),
                        );
                        prev.no_break_after = true;
                    }
                    _ => runs.push(DocRun::Text(Box::new(this))),
                }
                preserve_next_comment_boundary = false;
                // A same-`<w:r>` `<w:t>` immediately following this element
                // (the exact shape of the spec example's 2nd/3rd runs) should
                // merge into the run we just pushed/extended above.
                merge_into_prev_text = true;
            }
            "ptab" => {
                // ECMA-376 §17.3.3.23 <w:ptab> — an absolute-position tab. It reads
                // three REQUIRED attributes (CT_PTab): alignment (§17.18.71),
                // relativeTo (§17.18.73) and leader (§17.18.72). Unlike <w:tab> we
                // keep it as a dedicated PTab run so the layout can jump to the
                // resolved position rather than treating it as a plain "\t" (which
                // would advance to the next ordinary tab stop — wrong for e.g. a
                // default footer's centered/right-aligned PAGE field). Defaults
                // mirror the schema's spirit for a malformed/absent attribute:
                // left / margin / none.
                let alignment = attr_w(child, "alignment").unwrap_or_else(|| "left".to_string());
                let relative_to =
                    attr_w(child, "relativeTo").unwrap_or_else(|| "margin".to_string());
                let leader = attr_w(child, "leader").unwrap_or_else(|| "none".to_string());
                runs.push(DocRun::PTab {
                    alignment,
                    relative_to,
                    leader,
                    font_size,
                });
            }
            "lastRenderedPageBreak" => {
                // ECMA-376 §17.3.1.20: Word stores a hint at the location
                // where the previous render placed a page break. We mark
                // it as a separate `RenderedPage` break type so the
                // paragraph splitter can decide whether to honor it
                // (currently: only inside ruby-bearing paragraphs).
                runs.push(DocRun::Break {
                    break_type: BreakType::RenderedPage,
                    clear: None,
                    font_facts: None,
                });
            }
            "ruby" => {
                // ECMA-376 §17.3.3.25 w:ruby — phonetic guide (furigana).
                // The rubyBase carries the base glyph(s); the rt carries the
                // small annotation rendered above. We emit each rubyBase run
                // as a TextRun, attaching the rt text as a `ruby` annotation
                // so the renderer can draw it above the base.
                let rt_text: String = child_w(child, "rt")
                    .map(|rt| {
                        rt.descendants()
                            .filter(|n| n.is_element() && n.tag_name().name() == "t")
                            .filter_map(|n| n.text())
                            .collect::<String>()
                    })
                    .unwrap_or_default();
                let rt_size_pt: f64 = child_w(child, "rubyPr")
                    .and_then(|rp| child_w(rp, "hps"))
                    .and_then(|hps| attr_w(hps, "val"))
                    .and_then(|value| half_pt_to_pt(&value))
                    .unwrap_or_else(|| fmt.font_size.unwrap_or(DEFAULT_FONT_SIZE) / 2.0);
                let hps_raise_pt = child_w(child, "rubyPr")
                    .and_then(|rp| child_w(rp, "hpsRaise"))
                    .and_then(|hps_raise| attr_w(hps_raise, "val"))
                    .and_then(|value| half_pt_to_pt(&value));
                let ruby_typography = ruby_typography_wire(child, &fmt, style_map, theme);
                let ruby = if !rt_text.is_empty() {
                    Some(RubyAnnotation {
                        text: rt_text,
                        font_size_pt: rt_size_pt,
                        hps_raise_pt,
                        typography: Some(ruby_typography),
                    })
                } else {
                    None
                };
                if let Some(rb) = child_w(child, "rubyBase") {
                    let before = runs.len();
                    for inner in rb
                        .children()
                        .filter(|n| n.is_element() && n.tag_name().name() == "r")
                    {
                        parse_run_inner(
                            inner,
                            &fmt,
                            style_map,
                            num_map,
                            media_map,
                            chart_map,
                            rel_map,
                            theme,
                            runs,
                            comment_marks,
                            link_href.clone(),
                            link_anchor.clone(),
                            false,
                            revision,
                            in_toc,
                            depth,
                            diagnostics,
                            true,
                            None,
                        );
                    }
                    // §17.3.3.25: the annotation rides on the FIRST text run
                    // produced from rubyBase; the later base runs are marked
                    // as its continuation so layout forms one ruby cell.
                    if let Some(rb_anno) = ruby {
                        let mut first = true;
                        for r in &mut runs[before..] {
                            if let DocRun::Text(t) = r {
                                if first {
                                    t.ruby = Some(rb_anno.clone());
                                    if let Some(typography) = &mut t.typography_acquisition {
                                        typography.ruby = rb_anno.typography.clone();
                                    }
                                    first = false;
                                } else {
                                    // Every later base run joins the same ruby cell.
                                    t.ruby_base_continuation = true;
                                }
                            }
                        }
                    }
                }
            }
            "drawing" => {
                let drawing_runs = parse_inline_drawing(
                    style_map,
                    num_map,
                    child,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    depth,
                    diagnostics,
                    &attach_drawing_run_facts,
                );
                runs.extend(drawing_runs);
            }
            "footnoteReference" | "endnoteReference" | "footnoteRef" | "endnoteRef" => {
                // ECMA-376 §17.11.14 footnoteReference / §17.11.7
                // endnoteReference are the in-body marks (with `w:id`);
                // §17.11.13 footnoteRef / §17.11.6 endnoteRef are the empty
                // auto-number placeholders at the start of the note's own
                // content. Numbering and formatting are independent: the mark
                // keeps its run's effective properties, including §17.3.2.42
                // w:vertAlign from direct §17.3.2.28 rPr or a (typically
                // reference) character style; the element itself confers no
                // superscript. The DISPLAYED number is
                // the note's sequential position (resolved by the renderer from
                // the footnotes/endnotes ordering), not the raw `@w:id` — we keep
                // the id in `text` only as a fallback. The `*Ref` placeholder
                // carries no id of its own, so it is tagged with an empty id and
                // the renderer substitutes the enclosing note's number.
                let tag = child.tag_name().name();
                let kind = if tag.starts_with("footnote") {
                    "footnote"
                } else {
                    "endnote"
                };
                let id_str = attr_w(child, "id").unwrap_or_default();
                runs.push(DocRun::Text(Box::new(TextRun {
                    text: id_str.clone(),
                    character_style_id: None,
                    no_break_before: false,
                    no_break_after: false,
                    no_break_hyphen_offsets: Vec::new(),
                    optional_hyphen: false,
                    ruby_base_continuation: false,
                    symbol_character: false,
                    space_advance_pt: None,
                    list_label: None,
                    field_value: false,
                    bold,
                    italic,
                    underline,
                    underline_style: underline_style.clone(),
                    underline_color: underline_color.clone(),
                    strikethrough,
                    font_size,
                    color: color.clone(),
                    font_family: font_family.clone(),
                    font_family_high_ansi: font_family_high_ansi.clone(),
                    font_slots: font_slots.clone(),
                    font_family_east_asia: font_family_east_asia.clone(),
                    font_hint: font_hint.clone(),
                    is_link,
                    background: crate::styles::run_displayed_background(&fmt),
                    color_auto,
                    border: border.clone(),
                    // Effective §17.3.2.42 value only; absence stays absent.
                    // Consistent Office observation (Word 16.113.3, footnote
                    // controls only): an unstyled footnoteReference run without
                    // w:vertAlign prints full-size on the baseline.
                    vert_align: vert_align.clone(),
                    hyperlink: hyperlink.clone(),
                    hyperlink_anchor: hyperlink_anchor.clone(),
                    all_caps,
                    small_caps,
                    double_strikethrough,
                    effects,
                    highlight: highlight.clone(),
                    emphasis_mark: emphasis_mark.clone(),
                    ruby: None,
                    revision: revision.cloned(),
                    rtl,
                    cs: cs_toggle,
                    font_family_cs: font_family_cs.clone(),
                    font_size_cs,
                    bold_cs,
                    italic_cs,
                    lang_bidi: lang_bidi.clone(),
                    lang_east_asia: lang_east_asia.clone(),
                    lang: lang.clone(),
                    lang_script_class: None,
                    lang_east_asia_automatic,
                    lang_bidi_automatic,
                    snap_to_grid,
                    char_spacing,
                    fit_text_val,
                    fit_text_id: fit_text_id.clone(),
                    char_scale,
                    position,
                    kerning,
                    east_asian_vert,
                    east_asian_vert_compress,
                    east_asian_combine,
                    east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                    note_ref: Some(crate::types::NoteRef {
                        kind: kind.to_string(),
                        id: id_str,
                        custom_mark_follows: matches!(
                            tag,
                            "footnoteReference" | "endnoteReference"
                        ) && attr_w(child, "customMarkFollows")
                            .as_deref()
                            .and_then(parse_on_off)
                            == Some(true),
                    }),
                    note_separator_marker: false,
                    typography_acquisition: typography_acquisition.clone(),
                })));
            }
            "AlternateContent" => {
                if let Some(selected) = chartex_choice::select_native_alternate_content(
                    child,
                    &chart_map.renderable_chartex_rids,
                    &docx_understands_drawing_ns,
                    &crate::document_projector::docx_understands_namespace,
                ) {
                    let fallback = child.children().find(|node| {
                        node.is_element()
                            && node.tag_name().namespace()
                                == Some(ooxml_common::bounded_xml::MCE_NS)
                            && node.tag_name().name() == "Fallback"
                    });
                    let use_fallback = selected.tag_name().namespace()
                        == Some(ooxml_common::bounded_xml::MCE_NS)
                        && selected.tag_name().name() == "Choice"
                        && fallback.is_some_and(|fallback| {
                            chartex_choice::native_branch_must_understand(
                                fallback,
                                &crate::document_projector::docx_understands_namespace,
                            )
                        })
                        && chartex_choice::native_verdict(
                            selected,
                            &chart_map.renderable_chartex_rids,
                        ) == Verdict::Unrenderable;
                    // Resource compatibility is intentionally confined to the
                    // single-drawing ChartEx seam (see chartex_choice.rs). Later
                    // Choices never replace the selected Choice; only the authored
                    // drawing/pict fallback is eligible. General MCE stays intact.
                    let branch = if use_fallback {
                        fallback.unwrap_or(selected)
                    } else {
                        selected
                    };
                    for inner in branch.children().filter(|n| n.is_element()) {
                        if inner.tag_name().name() == "drawing"
                            && (!use_fallback || is_w_ns(inner.tag_name().namespace()))
                        {
                            let drawing_runs = parse_inline_drawing(
                                style_map,
                                num_map,
                                inner,
                                media_map,
                                chart_map,
                                rel_map,
                                theme,
                                depth,
                                diagnostics,
                                &attach_drawing_run_facts,
                            );
                            runs.extend(drawing_runs);
                        } else if use_fallback
                            && is_w_ns(inner.tag_name().namespace())
                            && inner.tag_name().name() == "pict"
                        {
                            // Same VML dispatch and host metrics as the pict arm.
                            if let Some(mut group_runs) = vml_group::parse_groups(
                                style_map,
                                num_map,
                                inner,
                                theme,
                                media_map,
                                chart_map,
                                rel_map,
                                depth,
                                diagnostics,
                            ) {
                                attach_drawing_run_facts(&mut group_runs);
                                runs.extend(group_runs);
                            } else if let Some(img) =
                                parse_vml_pict_image(inner, media_map, diagnostics)
                            {
                                let mut pict_runs = vec![DocRun::Image(Box::new(img))];
                                attach_drawing_run_facts(&mut pict_runs);
                                runs.extend(pict_runs);
                            } else if let Some(shp) = parse_vml_pict(
                                style_map, num_map, inner, theme, media_map, chart_map, rel_map,
                                depth,
                            ) {
                                let participates = shp.inline || shp.anchor_acquisition.is_some();
                                let mut pict_runs = vec![DocRun::Shape(Box::new(shp))];
                                if participates {
                                    attach_drawing_run_facts(&mut pict_runs);
                                }
                                runs.extend(pict_runs);
                            }
                        }
                    }
                }
            }
            "pict" => {
                // Legacy VML drawing (ECMA-376 Part 4 §19.1.2): a `<w:pict>`
                // wraps a `<v:shape>`/`<v:rect>`/`<v:roundrect>` carrying one of
                // several payloads. Dispatch by payload:
                //   1. `<v:imagedata r:id>` (§19.1.2.11) — a non-OLE inline VML
                //      picture. Surface it as an inline `ImageRun` through the
                //      ordinary image pipeline.
                //   2. `<v:textbox><w:txbxContent>` or a filled/stroked panel —
                //      surface the shape's fill/stroke/size and its body text as
                //      a `ShapeRun` (the existing text-box path).
                // The imagedata form is tried first so a picture pict is not
                // mistaken for an (empty) text-box panel.
                if let Some(mut group_runs) = vml_group::parse_groups(
                    style_map,
                    num_map,
                    child,
                    theme,
                    media_map,
                    chart_map,
                    rel_map,
                    depth,
                    diagnostics,
                ) {
                    attach_drawing_run_facts(&mut group_runs);
                    runs.extend(group_runs);
                } else if let Some(img) = parse_vml_pict_image(child, media_map, diagnostics) {
                    let mut pict_runs = vec![DocRun::Image(Box::new(img))];
                    attach_drawing_run_facts(&mut pict_runs);
                    runs.extend(pict_runs);
                } else if let Some(shp) = parse_vml_pict(
                    style_map, num_map, child, theme, media_map, chart_map, rel_map, depth,
                ) {
                    let participates = shp.inline || shp.anchor_acquisition.is_some();
                    let mut pict_runs = vec![DocRun::Shape(Box::new(shp))];
                    if participates {
                        attach_drawing_run_facts(&mut pict_runs);
                    }
                    runs.extend(pict_runs);
                }
            }
            "object" => {
                // Embedded OLE object (§17.3.3.19 CT_Object). The schema is
                // `sequence(drawing?, choice(control|objectLink|objectEmbed|
                // movie)?)`: the OPTIONAL first child is a modern `<w:drawing>`
                // carrying the object's DrawingML static representation, and the
                // choice names the actual embedding. Precedence:
                //   1. If a `<w:drawing>` child is present, it IS the on-page
                //      picture — delegate to the DrawingML picture path
                //      (§17.3.3.9). Word emits this in its back-compat output
                //      alongside a legacy VML fallback, so taking the drawing
                //      first also prevents a double-draw.
                //   2. Otherwise fall back to the legacy VML preview Word bakes
                //      into a `<v:shape><v:imagedata r:id>` (usually EMF/WMF,
                //      which core rasterizes), surfaced through the inline-image
                //      pipeline instead of being silently dropped.
                let drawing = child
                    .children()
                    .find(|n| n.is_element() && n.tag_name().name() == "drawing");
                if let Some(drawing) = drawing {
                    let drawing_runs = parse_inline_drawing(
                        style_map,
                        num_map,
                        drawing,
                        media_map,
                        chart_map,
                        rel_map,
                        theme,
                        depth,
                        diagnostics,
                        &attach_drawing_run_facts,
                    );
                    runs.extend(drawing_runs);
                } else if let Some(img) = parse_object_ole_image(child, media_map, diagnostics) {
                    let anchored = img.anchor;
                    let mut object_runs = vec![DocRun::Image(Box::new(img))];
                    // The static preview moves with its run's position like any
                    // inline picture, though it keeps its established leading.
                    for object in object_runs.iter_mut() {
                        set_inline_object_position(object, inline_position);
                    }
                    // Inline OLE previews retain their established allocation:
                    // outer-run leading controls cover ordinary pictures/text
                    // boxes, not an embedded object's static preview.
                    if anchored {
                        attach_drawing_run_facts(&mut object_runs);
                    }
                    runs.extend(object_runs);
                }
            }
            _ => {}
        }
    }
}

fn omml_plain_text(node: roxmltree::Node) -> String {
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

// ===== Helpers =====

fn normalize_align(s: &str) -> &str {
    match s {
        // "both" = justified with last line left-aligned (default Word justify).
        // "distribute" = justified including last line (CJK Distribute).
        // Keep them distinct so the renderer can decide whether to stretch
        // the last line. Legacy "justify" maps to the same behavior as "both".
        "both" | "justify" => "justify",
        "distribute" => "distribute",
        // ECMA-376 §17.18.44 ST_Jc — the Arabic kashida variants and the Thai
        // distribute variant are FULL-justification values the renderer handles
        // (bidi-line.ts resolveAlignEdge/jcIsFullyJustified, plus the kashida
        // U+0640 tatweel elongation path). Pass them through VERBATIM: collapsing
        // them to "left" here (the old fallback) stranded a real kashida/Thai
        // paragraph at left alignment, never reaching justification at all.
        "lowKashida" | "mediumKashida" | "highKashida" => s,
        "thaiDistribute" => "thaiDistribute",
        "right" | "end" => "right",
        "center" => "center",
        "start" | "left" => "left",
        _ => "left",
    }
}

#[cfg(test)]
mod normalize_align_tests {
    use super::normalize_align;

    #[test]
    fn justify_family_passes_through() {
        assert_eq!(normalize_align("both"), "justify");
        assert_eq!(normalize_align("justify"), "justify");
        assert_eq!(normalize_align("distribute"), "distribute");
    }

    #[test]
    fn kashida_and_thai_are_preserved_for_the_renderer() {
        // ECMA-376 §17.18.44 — these must NOT collapse to "left"; the renderer
        // resolves them (kashida => U+0640 tatweel elongation; thaiDistribute =>
        // last-line-stretching justification).
        assert_eq!(normalize_align("lowKashida"), "lowKashida");
        assert_eq!(normalize_align("mediumKashida"), "mediumKashida");
        assert_eq!(normalize_align("highKashida"), "highKashida");
        assert_eq!(normalize_align("thaiDistribute"), "thaiDistribute");
    }

    #[test]
    fn logical_and_unknown_edges() {
        assert_eq!(normalize_align("start"), "left");
        assert_eq!(normalize_align("left"), "left");
        assert_eq!(normalize_align("end"), "right");
        assert_eq!(normalize_align("right"), "right");
        assert_eq!(normalize_align("center"), "center");
        assert_eq!(normalize_align("bogus"), "left");
    }
}

/// Layer a run's character style (§17.3.2.29, `style` resolved along its own
/// `basedOn` chain) over the paragraph's run formatting. Every property merges
/// as [`apply_run`] does except the run effects, which §17.7.3 combines
/// with the levels beneath as a toggle.
fn apply_character_style(fmt: &mut RunFmt, style: &RunFmt, style_map: &StyleMap) {
    let mut effects = fmt.effects;
    apply_run(fmt, style);
    style_map.apply_character_style_effects(&mut effects, &style.effects);
    fmt.effects = effects;
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xml_util::W_NS;

    // Regression guard for the direct-rPr merge path. `apply_run` now
    // delegates to `styles::apply_run` (the single source of truth) — this test
    // pins the end-to-end direct-rPr contract so a future change to that merge
    // can't silently drop a directly-applied run property. Such a drop previously
    // lost `<w:highlight>` and (later) `<w:bdr>` / `w:color="auto"` on styleless
    // body runs, which `parse_run_fmt`-only unit tests could not catch.
    #[test]
    fn apply_run_carries_decoration_fields() {
        let mut base = RunFmt::default();
        let direct = RunFmt {
            highlight: Some("yellow".to_string()),
            emphasis_mark: Some("dot".to_string()),
            border: Some(EdgeBorder {
                width: 0.5,
                color: Some("000000".to_string()),
                style: "single".to_string(),
                space: 1.0,
            }),
            all_caps: Some(true),
            small_caps: Some(true),
            dstrike: Some(true),
            vanish: Some(true),
            ..Default::default()
        };
        apply_run(&mut base, &direct);
        assert_eq!(base.highlight.as_deref(), Some("yellow"));
        // §17.3.2.12 w:em — a directly-applied emphasis mark must survive the
        // merge (same value-property shape as highlight).
        assert_eq!(base.emphasis_mark.as_deref(), Some("dot"));
        assert!(base.border.is_some());
        assert_eq!(base.all_caps, Some(true));
        assert_eq!(base.small_caps, Some(true));
        assert_eq!(base.dstrike, Some(true));
        assert_eq!(base.vanish, Some(true));
    }

    // ECMA-376 §17.3.2.6 — a direct `w:color="auto"` breaks an inherited concrete
    // color (here a style-supplied gray) on the direct-rPr path, deferring the
    // final color to background contrast at render time (implementation-defined
    // black/white pick; no normative algorithm).
    #[test]
    fn apply_run_color_auto_breaks_inherited_color() {
        let mut base = RunFmt {
            color: Some("808080".to_string()),
            ..Default::default()
        };
        let direct = RunFmt {
            color_auto: true,
            ..Default::default()
        };
        apply_run(&mut base, &direct);
        assert_eq!(base.color, None);
        assert!(base.color_auto);
    }

    // ECMA-376 §17.3.2.12 w:em / §17.18.24 ST_Em — each enumerated value parses
    // onto the model as its literal token; `val="none"` collapses to `None`.
    #[test]
    fn emphasis_mark_each_value_parses_to_model() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        for val in ["dot", "comma", "circle", "underDot"] {
            let body = format!(r#"<w:r><w:rPr><w:em w:val="{val}"/></w:rPr><w:t>圏点</w:t></w:r>"#);
            let runs = parse_para(&body, &base, &styles);
            let t = first_text(&runs);
            assert_eq!(
                t.emphasis_mark.as_deref(),
                Some(val),
                "w:em val={val} must round-trip to the model"
            );
        }
        // val="none" means "no emphasis mark" (§17.18.24) → filters to None.
        let none_body = r#"<w:r><w:rPr><w:em w:val="none"/></w:rPr><w:t>plain</w:t></w:r>"#;
        let runs = parse_para(none_body, &base, &styles);
        assert_eq!(first_text(&runs).emphasis_mark, None);
        // No <w:em> at all → None.
        let bare = r#"<w:r><w:t>plain</w:t></w:r>"#;
        let runs = parse_para(bare, &base, &styles);
        assert_eq!(first_text(&runs).emphasis_mark, None);
    }

    // §17.3.2.12 — an emphasis mark inherited from the style chain (modeled here
    // as the paragraph base RunFmt) reaches the run when the run's direct rPr is
    // silent, exactly like other inherited value properties (highlight/color).
    #[test]
    fn emphasis_mark_inherits_from_style_chain() {
        let base = RunFmt {
            emphasis_mark: Some("circle".to_string()),
            ..Default::default()
        };
        let styles = StyleMap::parse("");
        let body = r#"<w:r><w:t>継承</w:t></w:r>"#;
        let runs = parse_para(body, &base, &styles);
        assert_eq!(first_text(&runs).emphasis_mark.as_deref(), Some("circle"));

        // A concrete direct value overrides the inherited one (set-wins).
        let body_override = r#"<w:r><w:rPr><w:em w:val="dot"/></w:rPr><w:t>上書き</w:t></w:r>"#;
        let runs = parse_para(body_override, &base, &styles);
        assert_eq!(first_text(&runs).emphasis_mark.as_deref(), Some("dot"));
    }

    // §17.3.2.12 w:em on a field run (§17.16.18 fldSimple → make_field_run).
    // Regression guard: `FieldRun` used to lack `emphasis_mark` entirely (only
    // `TextRun` carried it), so a PAGE/NUMPAGES field with `<w:em>` silently
    // dropped its boten mark despite an ordinary emphasised run rendering it
    // (asymmetric with `highlight`, which every field run already carried).
    #[test]
    fn field_run_carries_emphasis_mark() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        let body = r#"<w:fldSimple w:instr="PAGE">
            <w:r><w:rPr><w:em w:val="dot"/></w:rPr><w:t>1</w:t></w:r>
        </w:fldSimple>"#;
        let runs = parse_para(body, &base, &styles);
        let f = runs
            .iter()
            .find_map(|r| match r {
                DocRun::Field(f) => Some(f),
                _ => None,
            })
            .expect("expected a field run");
        assert_eq!(f.field_type, "page");
        assert_eq!(
            f.emphasis_mark.as_deref(),
            Some("dot"),
            "PAGE field run must carry w:em like a plain text run"
        );
    }

    #[test]
    fn field_run_carries_inherited_script_slot_metadata() {
        let base = RunFmt {
            font_family_ascii: Some("Latin Face".to_string()),
            font_family_east_asia: Some("EA Face".to_string()),
            font_hint: Some("eastAsia".to_string()),
            rtl: Some(true),
            cs_toggle: Some(true),
            font_family_cs: Some("CS Face".to_string()),
            font_size: Some(10.0),
            font_size_cs: Some(20.0),
            bold: Some(false),
            bold_cs: Some(true),
            italic_cs: Some(true),
            lang_bidi: Some("ar-sa".to_string()),
            lang_east_asia: Some("zh-cn".to_string()),
            ..Default::default()
        };
        let runs = parse_para(
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
            &base,
            &StyleMap::parse(""),
        );
        let field = runs
            .iter()
            .find_map(|run| match run {
                DocRun::Field(field) => Some(field),
                _ => None,
            })
            .expect("field run");

        assert_eq!(field.font_family.as_deref(), Some("Latin Face"));
        assert_eq!(field.font_family_east_asia.as_deref(), Some("EA Face"));
        assert_eq!(field.font_hint.as_deref(), Some("eastAsia"));
        assert_eq!(field.rtl, Some(true));
        assert_eq!(field.cs, Some(true));
        assert_eq!(field.font_family_cs.as_deref(), Some("CS Face"));
        assert_eq!(field.font_size_cs, Some(20.0));
        assert_eq!(field.bold_cs, Some(true));
        assert_eq!(field.italic_cs, Some(true));
        assert_eq!(field.lang_bidi.as_deref(), Some("ar-sa"));
        assert_eq!(field.lang_east_asia.as_deref(), Some("zh-cn"));
    }

    // ECMA-376 §17.16.5.16 DATE / §17.16.5.72 TIME — a `fldSimple` DATE/TIME
    // field classifies as `date`/`time` (recomputable) and preserves its `\@`
    // date-time picture in `instruction`; the authored text is its `fallback_text`.
    #[test]
    fn date_time_fields_classify_and_keep_picture() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        let date = parse_para(
            r#"<w:fldSimple w:instr=" DATE \@ &quot;yyyy-MM-dd&quot; ">
                <w:r><w:t>2019-01-02</w:t></w:r>
            </w:fldSimple>"#,
            &base,
            &styles,
        );
        let f = date
            .iter()
            .find_map(|r| match r {
                DocRun::Field(f) => Some(f),
                _ => None,
            })
            .expect("date field run");
        assert_eq!(f.field_type, "date");
        assert!(f.instruction.contains("yyyy-MM-dd"), "picture preserved");
        assert_eq!(
            f.fallback_text, "2019-01-02",
            "cached result kept as fallback"
        );

        let time = parse_para(
            r#"<w:fldSimple w:instr=" TIME \@ &quot;HH:mm&quot; ">
                <w:r><w:t>09:41</w:t></w:r>
            </w:fldSimple>"#,
            &base,
            &styles,
        );
        let f = time
            .iter()
            .find_map(|r| match r {
                DocRun::Field(f) => Some(f),
                _ => None,
            })
            .expect("time field run");
        assert_eq!(f.field_type, "time");
    }

    // A complex (fldChar) TIME field swallows its cached result but preserves it
    // as `fallback_text` (the sample-28 footer shape: TIME \@ "YYYY" → cached
    // "2019"). The renderer recomputes from the picture, falling back to this.
    #[test]
    fn complex_time_field_swallows_cache_into_fallback() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        let runs = parse_para(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:instrText xml:space="preserve"> TIME  \@ "YYYY"  \* MERGEFORMAT </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="separate"/></w:r>
               <w:r><w:t>2019</w:t></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            &base,
            &styles,
        );
        let f = runs
            .iter()
            .find_map(|r| match r {
                DocRun::Field(f) => Some(f),
                _ => None,
            })
            .expect("time field run");
        assert_eq!(f.field_type, "time");
        assert!(f.instruction.contains("YYYY"), "picture preserved");
        assert_eq!(f.fallback_text, "2019", "cached year kept as fallback");
        // The cached "2019" must NOT also leak as a standalone text run.
        assert!(
            !runs
                .iter()
                .any(|r| matches!(r, DocRun::Text(t) if t.text == "2019")),
            "cached result swallowed, not rendered as text"
        );
    }

    /// §17.16.4.3 MERGEFORMAT updates a field by replacing the cached result
    /// text while retaining its existing run structure and formatting. A
    /// NUMPAGES instruction run commonly has no explicit size even though its
    /// cached result does; recomputation must therefore keep the result run's
    /// size instead of falling back to the document default.
    #[test]
    fn complex_numpages_mergeformat_preserves_cached_result_run_size() {
        let runs = parse_para(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:instrText xml:space="preserve"> NUMPAGES \* MERGEFORMAT </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="separate"/></w:r>
               <w:r><w:rPr><w:sz w:val="13"/><w:szCs w:val="13"/></w:rPr><w:t>2</w:t></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let field = runs
            .iter()
            .find_map(|run| match run {
                DocRun::Field(field) => Some(field.as_ref()),
                _ => None,
            })
            .expect("NUMPAGES field run");

        assert_eq!(field.field_type, "numPages");
        assert_eq!(field.fallback_text, "2");
        assert_eq!(field.font_size, 6.5);
        assert_eq!(field.font_size_cs, Some(6.5));
    }

    /// ECMA-376 §17.3.2.25 permits any combination of run content and §17.16.18
    /// assigns every complex-field character a location in its parent run. CT_R
    /// can therefore carry the full ordered sequence; the parser must not
    /// collapse repeated fldChar children to only the final `end` marker.
    #[test]
    fn complex_page_field_is_parsed_when_all_parts_share_one_run() {
        let runs = parse_para(
            r#"<w:r>
                 <w:rPr><w:sz w:val="18"/></w:rPr>
                 <w:fldChar w:fldCharType="begin"/>
                 <w:instrText xml:space="preserve"> PAGE </w:instrText>
                 <w:fldChar w:fldCharType="separate"/>
                 <w:t>7</w:t>
                 <w:fldChar w:fldCharType="end"/>
               </w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let fields = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Field(field) => Some(field.as_ref()),
                _ => None,
            })
            .collect::<Vec<_>>();

        assert_eq!(fields.len(), 1);
        assert_eq!(fields[0].field_type, "page");
        assert_eq!(fields[0].instruction, "PAGE");
        assert_eq!(fields[0].fallback_text, "7");
        assert_eq!(fields[0].font_size, 9.0);
        assert!(
            !runs
                .iter()
                .any(|run| matches!(run, DocRun::Text(text) if text.text == "7")),
            "stored PAGE result is fallback data, not a second visible run",
        );
    }

    #[test]
    fn same_run_field_processing_preserves_surrounding_content_order() {
        let (runs, boundaries) = parse_para_with_boundaries(
            r#"<w:r>
                 <w:t>before</w:t>
                 <w:fldChar w:fldCharType="begin"/>
                 <w:instrText> REF Target </w:instrText>
                 <w:fldChar w:fldCharType="separate"/>
                 <w:t>stored result</w:t>
                 <w:fldChar w:fldCharType="end"/>
                 <w:t>after</w:t>
               </w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let text = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some(text.text.as_str()),
                _ => None,
            })
            .collect::<Vec<_>>();

        assert_eq!(text, vec!["before", "stored result", "after"]);
        assert_eq!(
            boundaries
                .iter()
                .map(|boundary| (boundary.boundary.as_str(), boundary.run_index))
                .collect::<Vec<_>>(),
            vec![("start", 1), ("end", 2)],
        );
    }

    #[test]
    fn complex_numpages_without_mergeformat_keeps_instruction_format() {
        let runs = parse_para(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:instrText>NUMPAGES</w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="separate"/></w:r>
               <w:r><w:rPr><w:sz w:val="13"/></w:rPr><w:t>2</w:t></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let field = runs
            .iter()
            .find_map(|run| match run {
                DocRun::Field(field) => Some(field.as_ref()),
                _ => None,
            })
            .expect("NUMPAGES field run");

        assert_eq!(field.font_size, 10.0);
    }

    /// ECMA-376 §17.16.18 permits a complex field to omit the result separator
    /// when no cached result is stored. Recomputable fields still have complete
    /// semantics between `begin` and `end`, so PAGE/NUMPAGES must remain visible
    /// even when there is no `separate` fldChar or fallback text.
    #[test]
    fn complex_page_fields_without_cached_results_are_retained() {
        let runs = parse_para(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:instrText> PAGE </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>
               <w:r><w:t xml:space="preserve"> / </w:t></w:r>
               <w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:instrText> NUMPAGES </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>
               <w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:instrText> REF MissingBookmark </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>
               <w:r><w:t>tail</w:t></w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let fields = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Field(field) => Some(field.as_ref()),
                _ => None,
            })
            .collect::<Vec<_>>();

        assert_eq!(fields.len(), 2);
        assert_eq!(fields[0].field_type, "page");
        assert_eq!(fields[0].instruction, "PAGE");
        assert_eq!(fields[0].fallback_text, "");
        assert_eq!(fields[0].font_size, 10.0);
        assert_eq!(fields[1].field_type, "numPages");
        assert_eq!(fields[1].instruction, "NUMPAGES");
        assert_eq!(fields[1].fallback_text, "");
        assert!(runs
            .iter()
            .any(|run| matches!(run, DocRun::Text(text) if text.text == "tail")));
    }

    #[test]
    fn legacy_form_checkbox_emits_visible_state_without_cached_result() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        let parse_checkbox = |size: &str, state: &str| {
            parse_para(
                &format!(
                    r#"<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:fldChar w:fldCharType="begin">
                          <w:ffData><w:checkBox>{size}{state}</w:checkBox></w:ffData>
                        </w:fldChar></w:r>
                        <w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r>
                        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                        <w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
                ),
                &base,
                &styles,
            )
        };
        fn field(runs: &[DocRun]) -> &FieldRun {
            runs.iter()
                .find_map(|run| match run {
                    DocRun::Field(field) => Some(field.as_ref()),
                    _ => None,
                })
                .expect("checkbox field")
        }

        let unchecked = parse_checkbox(r#"<w:sizeAuto/>"#, r#"<w:default w:val="0"/>"#);
        assert_eq!(field(&unchecked).field_type, "checkbox");
        assert_eq!(field(&unchecked).fallback_text, "☐");
        assert_eq!(field(&unchecked).font_size, 10.0);

        let checked = parse_checkbox(
            r#"<w:sizeAuto/>"#,
            r#"<w:default w:val="0"/><w:checked w:val="1"/>"#,
        );
        assert_eq!(field(&checked).fallback_text, "☒");

        let exact_size = parse_checkbox(r#"<w:size w:val="28"/>"#, "");
        assert_eq!(field(&exact_size).font_size, 14.0);
        assert_eq!(field(&exact_size).font_size_cs, Some(14.0));
    }

    #[test]
    fn nested_legacy_form_checkbox_emits_no_word_result() {
        let (runs, boundaries) = parse_para_with_boundaries(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:instrText> IF 1 = 1 </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="separate"/></w:r>
               <w:r><w:fldChar w:fldCharType="begin">
                 <w:ffData><w:checkBox><w:sizeAuto/><w:checked/></w:checkBox></w:ffData>
               </w:fldChar></w:r>
               <w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="separate"/></w:r>
               <w:r><w:t>cached checkbox result</w:t></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );

        // MS-OE376 §2.1.505: unlike a top-level FORMCHECKBOX, Word displays
        // no result when the field is nested inside another field.
        assert!(!runs.iter().any(|run| matches!(run,
            DocRun::Field(field) if field.field_type == "checkbox"
        )));
        assert!(!runs.iter().any(|run| matches!(run,
            DocRun::Text(text) if text.text.contains("checkbox result")
        )));
        assert_eq!(
            boundaries
                .iter()
                .map(|boundary| (boundary.occurrence_id, boundary.boundary.as_str()))
                .collect::<Vec<_>>(),
            vec![(0, "start"), (0, "end")],
            "suppressing a nested checkbox result must also suppress both of its boundaries",
        );
    }

    // A styles part defining a `Hyperlink` character style (blue + underline),
    // matching the calibre/Word default. Used by the TOC-field suppression tests.
    fn hyperlink_styles() -> StyleMap {
        StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="character" w:styleId="Hyperlink">
                    <w:rPr><w:color w:val="0000FF"/><w:u w:val="single"/></w:rPr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ))
    }

    fn parse_para(body: &str, base_run: &RunFmt, styles: &StyleMap) -> Vec<DocRun> {
        parse_para_with_boundaries(body, base_run, styles).0
    }

    fn parse_para_with_boundaries(
        body: &str,
        base_run: &RunFmt,
        styles: &StyleMap,
    ) -> (Vec<DocRun>, Vec<ComplexFieldBoundaryWire>) {
        let xml = format!(r#"<w:p xmlns:w="{ns}">{body}</w:p>"#, ns = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let mut runs = Vec::new();
        let mut field = FieldState::default();
        let mut num_map = NumberingMap::default();
        let mut diagnostics = Vec::new();
        let mut run_revisions = Vec::new();
        let mut complex_field_boundaries = Vec::new();
        let mut comment_marks = Vec::new();
        parse_para_content(
            doc.root_element(),
            base_run,
            styles,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            &mut runs,
            &mut run_revisions,
            &mut complex_field_boundaries,
            &mut comment_marks,
            &mut None,
            None,
            None,
            &mut field,
            DepthGuard::root(),
            &mut diagnostics,
        );
        omit_repeated_line_break_fonts(&mut runs);
        (runs, complex_field_boundaries)
    }

    fn first_text(runs: &[DocRun]) -> &TextRun {
        runs.iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t.as_ref()),
                _ => None,
            })
            .expect("expected a text run")
    }

    #[test]
    fn body_ruby_surfaces_hps_raise_and_omits_it_when_absent() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        let ruby = |ruby_pr: &str| {
            format!(
                r#"<w:r><w:ruby>
                    <w:rubyPr><w:hps w:val="15"/>{ruby_pr}</w:rubyPr>
                    <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
                    <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
                  </w:ruby></w:r>"#
            )
        };

        let with_raise = parse_para(&ruby(r#"<w:hpsRaise w:val="30"/>"#), &base, &styles);
        let annotation = first_text(&with_raise)
            .ruby
            .as_ref()
            .expect("ruby annotation");
        assert_eq!(
            annotation.font_size_pt, 7.5,
            "w:hps is stored in half-points"
        );
        assert_eq!(annotation.hps_raise_pt, Some(15.0));
        assert_eq!(
            serde_json::to_value(annotation).unwrap()["hpsRaisePt"],
            serde_json::json!(15.0),
        );

        let without_raise = parse_para(&ruby(""), &base, &styles);
        let annotation = first_text(&without_raise)
            .ruby
            .as_ref()
            .expect("ruby annotation");
        assert_eq!(annotation.hps_raise_pt, None);
        assert!(
            serde_json::to_value(annotation)
                .unwrap()
                .get("hpsRaisePt")
                .is_none(),
            "absent w:hpsRaise must remain distinguishable from zero",
        );

        let zero = parse_para(&ruby(r#"<w:hpsRaise w:val="0"/>"#), &base, &styles);
        let annotation = first_text(&zero).ruby.as_ref().expect("ruby annotation");
        assert_eq!(annotation.hps_raise_pt, Some(0.0));
        assert_eq!(
            serde_json::to_value(annotation).unwrap()["hpsRaisePt"],
            serde_json::json!(0.0),
        );

        let universal = r#"<w:r><w:ruby>
          <w:rubyPr><w:hps w:val="12pt"/><w:hpsRaise w:val="3.6mm"/></w:rubyPr>
          <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
          <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
        </w:ruby></w:r>"#;
        let universal_runs = parse_para(universal, &base, &styles);
        let annotation = first_text(&universal_runs)
            .ruby
            .as_ref()
            .expect("ruby annotation");
        assert_eq!(annotation.font_size_pt, 12.0);
        assert!(
            (annotation.hps_raise_pt.expect("universal hpsRaise") - 72.0 * 3.6 / 25.4).abs() < 1e-9
        );

        for invalid in ["-0", "-0pt", "1.5", "1e2", "+12pt"] {
            let invalid_runs = parse_para(
                &ruby(&format!(r#"<w:hpsRaise w:val="{invalid}"/>"#)),
                &base,
                &styles,
            );
            let annotation = first_text(&invalid_runs)
                .ruby
                .as_ref()
                .expect("ruby annotation");
            assert_eq!(
                annotation.hps_raise_pt, None,
                "{invalid:?} must not become a body ruby raise"
            );

            let invalid_hps = format!(
                r#"<w:r><w:ruby>
                  <w:rubyPr><w:hps w:val="{invalid}"/></w:rubyPr>
                  <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
                  <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
                </w:ruby></w:r>"#
            );
            let invalid_runs = parse_para(&invalid_hps, &base, &styles);
            let annotation = first_text(&invalid_runs)
                .ruby
                .as_ref()
                .expect("ruby annotation");
            assert_eq!(
                annotation.font_size_pt, 5.0,
                "{invalid:?} must use the body ruby size fallback"
            );
        }
    }

    // §17.16.5.69 — Word generates each TOC entry as a navigation hyperlink
    // (rStyle="Hyperlink") but DISPLAYS it with the TOC paragraph style, NOT the
    // Hyperlink character style's blue/underline. A TOC-field hyperlink result run
    // therefore reverts color/underline to the paragraph base while keeping the
    // bold/italic the TOC style supplies. (Word runtime behavior.)
    #[test]
    fn toc_field_hyperlink_suppresses_blue_underline_keeps_bold() {
        // base_run mimics a TOC1 paragraph: bold, no color, no underline.
        let base = RunFmt {
            bold: Some(true),
            ..Default::default()
        };
        // TOC field: begin / instrText "TOC ..." / separate / hyperlink entry /
        // end. The entry run carries rStyle="Hyperlink".
        let body = r#"
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:hyperlink w:anchor="_Toc1">
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Chapter One</w:t></w:r>
            </w:hyperlink>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
        "#;
        let runs = parse_para(body, &base, &hyperlink_styles());
        let t = first_text(&runs);
        assert_eq!(t.text, "Chapter One");
        // Hyperlink blue/underline suppressed → falls back to TOC paragraph base.
        assert_eq!(t.color, None, "TOC entry color must not be Hyperlink blue");
        assert!(!t.underline, "TOC entry must not be underlined");
        // Bold from the TOC paragraph style is preserved.
        assert!(t.bold, "TOC1 bold must survive the suppression");
        // Still a link for navigation hit-testing.
        assert!(t.is_link);
    }

    // The nested PAGEREF field (the page number) inside a TOC entry is also a
    // Hyperlink-styled run; it must be black too (it sits inside the open TOC
    // frame). Verifies the in_toc() predicate spans nested field frames.
    #[test]
    fn toc_nested_pageref_hyperlink_also_black() {
        let base = RunFmt {
            bold: Some(true),
            ..Default::default()
        };
        let body = r#"
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:hyperlink w:anchor="_Toc1">
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Entry</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:instrText xml:space="preserve"> PAGEREF _Toc1 \h </w:instrText></w:r>
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>7</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>
            </w:hyperlink>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
        "#;
        let runs = parse_para(body, &base, &hyperlink_styles());
        // Find the page-number run "7".
        let page_num = runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) if t.text == "7" => Some(t.as_ref()),
                _ => None,
            })
            .expect("page number run");
        assert_eq!(page_num.color, None, "TOC page number must be black");
        assert!(
            !page_num.underline,
            "TOC page number must not be underlined"
        );
    }

    // The decisive multi-paragraph case (sample-11 p6): a real TOC field opens
    // in the FIRST paragraph (which carries the TOC instrText) and each entry
    // lives in its OWN paragraph. The field state must survive across paragraph
    // boundaries, so EVERY entry's Hyperlink run is suppressed, not just the one
    // in the instrText paragraph. Driven through parse_body_elements to exercise
    // the cross-paragraph threading.
    #[test]
    fn toc_field_spans_paragraphs_all_entries_black() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="character" w:styleId="Hyperlink">
                    <w:rPr><w:color w:val="0000FF"/><w:u w:val="single"/></w:rPr>
                </w:style>
                <w:style w:type="paragraph" w:styleId="TOC1">
                    <w:rPr><w:b/></w:rPr>
                </w:style>
                <w:style w:type="paragraph" w:styleId="TOC2">
                    <w:rPr><w:i/></w:rPr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ));
        // Paragraph 1: TOC1 entry that ALSO carries the field begin/separate.
        // Paragraph 2: a second TOC2 entry, in its own <w:p>, AFTER the instrText
        //              paragraph (this is the entry that used to stay blue).
        // Paragraph 3: closes the field with the `end` fldChar.
        let body = format!(
            r#"<w:body xmlns:w="{ns}">
                <w:p>
                    <w:pPr><w:pStyle w:val="TOC1"/></w:pPr>
                    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                    <w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r>
                    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                    <w:hyperlink w:anchor="_Toc1">
                        <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>First Entry</w:t></w:r>
                    </w:hyperlink>
                </w:p>
                <w:p>
                    <w:pPr><w:pStyle w:val="TOC2"/></w:pPr>
                    <w:hyperlink w:anchor="_Toc2">
                        <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Second Entry</w:t></w:r>
                    </w:hyperlink>
                </w:p>
                <w:p>
                    <w:pPr><w:pStyle w:val="TOC2"/></w:pPr>
                    <w:r><w:fldChar w:fldCharType="end"/></w:r>
                </w:p>
            </w:body>"#,
            ns = W_NS
        );
        let doc = roxmltree::Document::parse(&body).unwrap();
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let elems = parse_body_elements(
            doc.root_element(),
            &styles,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            &HashMap::new(),
        );
        let texts: Vec<&TextRun> = elems
            .iter()
            .filter_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .flat_map(|p| {
                p.runs.iter().filter_map(|r| match r {
                    DocRun::Text(t) => Some(t.as_ref()),
                    _ => None,
                })
            })
            .collect();
        let first = texts.iter().find(|t| t.text == "First Entry").unwrap();
        let second = texts.iter().find(|t| t.text == "Second Entry").unwrap();
        // Both entries: Hyperlink blue/underline suppressed.
        assert_eq!(first.color, None, "entry 1 black");
        assert!(!first.underline, "entry 1 no underline");
        assert_eq!(second.color, None, "entry 2 (separate paragraph) black");
        assert!(!second.underline, "entry 2 no underline");
        // Paragraph-style bold/italic preserved (PR #524).
        assert!(first.bold, "TOC1 bold kept");
        assert!(second.italic, "TOC2 italic kept");
    }

    // Regression guard for PR #516: a STANDALONE internal hyperlink OUTSIDE any
    // TOC field keeps its Hyperlink blue/underline. The TOC suppression must not
    // leak to ordinary links.
    #[test]
    fn standalone_internal_hyperlink_keeps_blue_underline() {
        let base = RunFmt::default();
        let body = r#"
            <w:hyperlink w:anchor="_Paragraph_level_formatting">
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>paragraph level formatting</w:t></w:r>
            </w:hyperlink>
        "#;
        let runs = parse_para(body, &base, &hyperlink_styles());
        let t = first_text(&runs);
        assert_eq!(
            t.color.as_deref(),
            Some("0000ff"),
            "standalone link stays blue"
        );
        assert!(t.underline, "standalone link stays underlined");
        assert!(t.is_link);
    }

    // ── ECMA-376 §17.3.3 run-content elements that were previously dropped ──────
    // These four elements fell into `parse_run_inner`'s `_ => {}` arm and lost
    // their visible content; each test pins the emitted model.

    // §17.3.3.1 `w:clear` (ST_BrClear, §17.18.3) belongs to text-wrapping
    // breaks only: page and column breaks, `none` and unknown values carry none.
    #[test]
    fn br_clear_is_kept_on_text_wrapping_breaks_only() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:br w:clear="left"/><w:br w:type="textWrapping" w:clear="right"/><w:br w:clear="all"/><w:br w:clear="none"/><w:br w:clear="diagonal"/><w:br/><w:br w:type="page" w:clear="all"/><w:br w:type="column" w:clear="left"/></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let breaks: Vec<(BreakType, Option<BreakClear>)> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Break {
                    break_type, clear, ..
                } => Some((break_type.clone(), *clear)),
                _ => None,
            })
            .collect();
        assert_eq!(
            breaks,
            vec![
                (BreakType::Line, Some(BreakClear::Left)),
                (BreakType::Line, Some(BreakClear::Right)),
                (BreakType::Line, Some(BreakClear::All)),
                (BreakType::Line, None),
                (BreakType::Line, None),
                (BreakType::Line, None),
                (BreakType::Page, None),
                (BreakType::Column, None),
            ]
        );
    }

    // §17.3.3.4 <w:cr> — a carriage return is "identical to a break character with
    // null type and clear attributes", i.e. a text-wrapping line break.
    #[test]
    fn cr_emits_a_line_break() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:t>a</w:t><w:cr/><w:t>b</w:t></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let breaks: Vec<&BreakType> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Break { break_type, .. } => Some(break_type),
                _ => None,
            })
            .collect();
        assert_eq!(breaks.len(), 1, "cr yields exactly one break");
        assert_eq!(*breaks[0], BreakType::Line, "cr is a line break");
        // Surrounding text survives in order: a | <break> | b.
        let texts: Vec<&str> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(texts, vec!["a", "b"]);
    }

    // A line break carries its run's font unless the text before it has the same.
    #[test]
    fn line_break_carries_its_own_font() {
        let facts = |xml: &str| -> Vec<Option<(Option<f64>, Option<String>)>> {
            let base = RunFmt {
                font_family_ascii: Some("Base".into()),
                font_size: Some(12.0),
                ..RunFmt::default()
            };
            parse_para(xml, &base, &StyleMap::parse(""))
                .iter()
                .filter_map(|run| match run {
                    DocRun::Break { font_facts, .. } => Some(
                        font_facts
                            .as_ref()
                            .map(|facts| (facts.font_size, facts.font_family.clone())),
                    ),
                    _ => None,
                })
                .collect()
        };
        let own = |size: f64| Some((Some(size), Some("Base".to_string())));
        let big = r#"<w:rPr><w:sz w:val="48"/></w:rPr>"#;
        assert_eq!(
            facts(r#"<w:r><w:br/><w:t>a</w:t><w:br/><w:br/><w:cr/></w:r>"#),
            vec![own(12.0), None, None, None]
        );
        assert_eq!(
            facts(&format!(
                r#"<w:r><w:t>a</w:t></w:r><w:r>{big}<w:br/><w:cr/></w:r><w:r><w:br/></w:r>"#
            )),
            vec![own(24.0), own(24.0), None]
        );
        // The substitute of a break is never raised, so a raised break names
        // its font.
        assert_eq!(
            facts(
                r#"<w:r><w:rPr><w:position w:val="12"/></w:rPr><w:t>a</w:t><w:br/></w:r><w:r><w:br/></w:r>"#
            ),
            vec![own(12.0), None]
        );
        // Text of a tracked change may leave the view, and a page break
        // starts another part of the paragraph; page breaks carry no font.
        assert_eq!(
            facts(
                r#"<w:del w:id="1"><w:r><w:delText>a</w:delText></w:r></w:del><w:r><w:br/><w:t>b</w:t><w:br w:type="page"/><w:br/></w:r>"#
            ),
            vec![own(12.0), None, own(12.0)]
        );
        // Every break of a series is compared with the text before the series,
        // across runs and page hints (which carry no font).
        let pair = format!("<w:r><w:br/><w:lastRenderedPageBreak/></w:r><w:r>{big}<w:cr/></w:r>");
        assert_eq!(
            facts(&format!("<w:r><w:t>a</w:t></w:r>{}", pair.repeat(100))),
            (0..100)
                .flat_map(|_| [None, None, own(24.0)])
                .collect::<Vec<_>>()
        );
    }

    // §17.3.3.18 <w:noBreakHyphen> — displays a U+002D glyph (non-breaking).
    #[test]
    fn no_break_hyphen_emits_a_hyphen_glyph() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:t>999</w:t><w:noBreakHyphen/><w:t>99</w:t></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let joined: String = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.text.clone()),
                _ => None,
            })
            .collect();
        assert_eq!(
            joined, "999-99",
            "noBreakHyphen injects a U+002D hyphen-minus"
        );
        // It is a real hyphen-minus (U+002D), not U+2011, so it renders with the
        // run's own font rather than risking tofu.
        assert!(joined.contains('\u{002D}'));
        assert!(!joined.contains('\u{2011}'));
        let text = runs
            .iter()
            .find_map(|run| match run {
                DocRun::Text(text) => Some(text.as_ref()),
                _ => None,
            })
            .expect("text run");
        assert_eq!(text.no_break_hyphen_offsets, vec![4]);
    }

    #[test]
    fn many_hyphens_in_one_run_keep_their_offsets() {
        // Each hyphen asks for the UTF-16 length of the text before it.
        let count = 2_000;
        let runs = parse_para(
            &format!(
                "<w:r>{}</w:r>",
                "<w:t>\u{20BB7}a</w:t><w:noBreakHyphen/>".repeat(count)
            ),
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let [DocRun::Text(text)] = runs.as_slice() else {
            panic!("one text run");
        };
        let expected = (1..=count).map(|n| n * 4).collect::<Vec<_>>();
        assert_eq!(text.no_break_hyphen_offsets, expected);
    }

    // §17.3.3.29: retain the conditional glyph's own run, even when automatic
    // hyphenation is absent. Layout decides whether its authored break is used.
    #[test]
    fn soft_hyphen_retains_its_styled_conditional_owner() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:t>br</w:t></w:r><w:r><w:rPr><w:color w:val="FF0000"/><w:sz w:val="28"/></w:rPr><w:softHyphen/></w:r><w:r><w:t>eaking</w:t></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let joined: String = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.text.clone()),
                _ => None,
            })
            .collect();
        // No hyphen character appears; the word is contiguous.
        assert_eq!(joined, "breaking");
        assert!(!joined.contains('-'));
        // And it does NOT create a break run.
        assert!(!runs.iter().any(|r| matches!(r, DocRun::Break { .. })));
        let [DocRun::Text(before), DocRun::Text(marker), DocRun::Text(after)] = runs.as_slice()
        else {
            panic!("optional marker must retain its own styled run");
        };
        assert_eq!(
            (&before.text[..], &marker.text[..], &after.text[..]),
            ("br", "", "eaking")
        );
        assert_eq!(
            serde_json::to_value(marker).unwrap()["__optionalHyphen"],
            true
        );
        assert_eq!(marker.color.as_deref(), Some("ff0000"));
        assert_eq!(marker.font_size, 14.0);
    }

    // §17.3.3.23 <w:ptab> — an absolute-position tab surfaces as a PTab run
    // carrying its three attributes, NOT a plain "\t" text run.
    #[test]
    fn ptab_emits_a_ptab_run_with_attrs() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:ptab w:alignment="center" w:relativeTo="margin" w:leader="dot"/></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let ptab = runs
            .iter()
            .find_map(|r| match r {
                DocRun::PTab {
                    alignment,
                    relative_to,
                    leader,
                    ..
                } => Some((alignment.as_str(), relative_to.as_str(), leader.as_str())),
                _ => None,
            })
            .expect("expected a PTab run");
        assert_eq!(ptab, ("center", "margin", "dot"));
        // No "\t" text run was emitted for the ptab.
        assert!(!runs
            .iter()
            .any(|r| matches!(r, DocRun::Text(t) if t.text == "\t")));
    }

    // §17.3.3.23 — a right-aligned ptab relative to the indent, no leader.
    #[test]
    fn ptab_right_indent_no_leader() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:ptab w:alignment="right" w:relativeTo="indent" w:leader="none"/></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let ptab = runs.iter().find_map(|r| match r {
            DocRun::PTab {
                alignment,
                relative_to,
                leader,
                ..
            } => Some((alignment.as_str(), relative_to.as_str(), leader.as_str())),
            _ => None,
        });
        assert_eq!(ptab, Some(("right", "indent", "none")));
    }

    // §17.3.3.18 — the spec's OWN worked example: "999-99-9999" split across
    // three <w:r> at the two noBreakHyphen positions, each hyphen sharing a
    // <w:r> with the <w:t> immediately after it (the exact shape Word itself
    // produces to mark a serial number's hyphens non-breaking). Regression
    // guard for the merge in the "noBreakHyphen"/"t" arms of `parse_run_inner`:
    // without it, the RUN boundaries left three separate DocRun::Text (one
    // wrap point per boundary), silently reintroducing the very line breaks
    // the author used noBreakHyphen to forbid.
    #[test]
    fn no_break_hyphen_merges_across_run_boundaries_per_spec_example() {
        let base = RunFmt::default();
        let runs = parse_para(
            concat!(
                r#"<w:r><w:t>Number of the form &#8220;999</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/><w:t>99</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/><w:t>9999&#8221;, where</w:t></w:r>"#,
            ),
            &base,
            &StyleMap::parse(""),
        );
        // All three runs collapse into ONE DocRun::Text: the two run
        // boundaries the spec authored around the hyphens carry no formatting
        // difference, so they must not surface as separate breakable segments
        // in the TS line layout (which treats every DocRun as its own
        // segment). A single run has, by construction, zero internal wrap
        // points at the hyphens (`splitTextForLayout` only breaks on spaces).
        let texts: Vec<&str> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(
            texts,
            vec!["Number of the form \u{201C}999-99-9999\u{201D}, where"],
            "the two noBreakHyphen run boundaries must merge into the single \
             surrounding text run, not remain separate breakable segments"
        );
        let text = runs
            .iter()
            .find_map(|run| match run {
                DocRun::Text(text) => Some(text.as_ref()),
                _ => None,
            })
            .expect("merged text run");
        assert_eq!(
            text.no_break_hyphen_offsets,
            text.text
                .encode_utf16()
                .enumerate()
                .filter_map(|(index, unit)| (unit == b'-' as u16).then_some(index + 1))
                .collect::<Vec<_>>(),
            "both authored noBreakHyphen positions survive model coalescing",
        );
    }

    // Negative case: a noBreakHyphen must NOT absorb into a neighbour that
    // differs in formatting — merging would silently drop the visual
    // difference (the neighbour's bold would appear to extend over the
    // hyphen, or vice versa). `text_runs_mergeable` gates on every formatting
    // field, so a bold "999" beside a non-bold hyphen must stay two runs.
    #[test]
    fn no_break_hyphen_does_not_merge_across_a_formatting_change() {
        let base = RunFmt::default();
        let runs = parse_para(
            concat!(
                r#"<w:r><w:rPr><w:b/></w:rPr><w:t>999</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/><w:t>99</w:t></w:r>"#,
            ),
            &base,
            &StyleMap::parse(""),
        );
        let texts: Vec<(&str, bool, bool, &[usize])> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some((
                    t.text.as_str(),
                    t.bold,
                    t.no_break_before,
                    t.no_break_hyphen_offsets.as_slice(),
                )),
                _ => None,
            })
            .collect();
        assert_eq!(
            texts,
            vec![
                ("999", true, false, &[][..]),
                ("-99", false, true, &[1][..])
            ],
            "a formatting difference must block the merge — the bold \"999\" \
             and the non-bold \"-99\" stay separate runs without becoming a \
             line-break opportunity"
        );
    }

    #[test]
    fn no_break_hyphen_preserves_the_following_ct_r_boundary() {
        let runs = parse_para(
            concat!(
                r#"<w:r><w:t>ab</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/></w:r>"#,
                r#"<w:r><w:t>cd</w:t></w:r>"#,
            ),
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let text = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some((
                    text.text.as_str(),
                    text.no_break_before,
                    text.no_break_after,
                )),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(
            text,
            vec![("ab-", false, true), ("cd", false, false)],
            "a standalone noBreakHyphen protects its following run boundary",
        );
    }

    #[test]
    fn no_break_hyphen_keeps_both_sides_across_formatting_boundaries() {
        let runs = parse_para(
            concat!(
                r#"<w:r><w:rPr><w:b/></w:rPr><w:t>ab</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/></w:r>"#,
                r#"<w:r><w:rPr><w:i/></w:rPr><w:t>cd</w:t></w:r>"#,
            ),
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let text = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some((
                    text.text.as_str(),
                    text.no_break_before,
                    text.no_break_after,
                )),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(
            text,
            vec![
                ("ab", false, false),
                ("-", true, true),
                ("cd", false, false),
            ],
        );
    }

    #[test]
    fn no_break_hyphen_preserves_following_comment_and_revision_boundaries() {
        for body in [
            concat!(
                r#"<w:r><w:t>ab</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/></w:r>"#,
                r#"<w:commentRangeStart w:id="7"/>"#,
                r#"<w:r><w:t>cd</w:t></w:r>"#,
            ),
            concat!(
                r#"<w:r><w:t>ab</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/></w:r>"#,
                r#"<w:ins w:id="1" w:author="A"><w:r><w:t>cd</w:t></w:r></w:ins>"#,
            ),
        ] {
            let runs = parse_para(body, &RunFmt::default(), &StyleMap::parse(""));
            let text = runs
                .iter()
                .filter_map(|run| match run {
                    DocRun::Text(text) => Some((text.text.as_str(), text.no_break_after)),
                    _ => None,
                })
                .collect::<Vec<_>>();
            assert_eq!(text, vec![("ab-", true), ("cd", false)]);
        }
    }

    #[test]
    fn no_break_hyphen_at_paragraph_end_does_not_invent_a_following_run() {
        let runs = parse_para(
            r#"<w:r><w:t>ab</w:t></w:r><w:r><w:noBreakHyphen/></w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let text = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some((text.text.as_str(), text.no_break_after)),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(text, vec![("ab-", true)]);
    }

    #[test]
    fn no_break_hyphen_merge_gate_compares_high_ansi_and_slot_metadata() {
        let first = TextRun::default();
        let mut high_ansi = first.clone();
        high_ansi.font_family_high_ansi = Some("HANSI only".to_string());
        assert!(!text_runs_mergeable(&first, &high_ansi));

        let mut themed = first.clone();
        let mut slots = RunFontSlots::default();
        slots.direct.high_ansi = Some("Direct HANSI".to_string());
        slots.theme_present.high_ansi = true;
        themed.font_slots = Some(slots);
        assert!(!text_runs_mergeable(&first, &themed));
    }

    #[test]
    fn no_break_hyphen_does_not_merge_runs_that_differ_only_on_high_ansi() {
        let runs = parse_para(
            concat!(
                r#"<w:r><w:rPr><w:rFonts w:hAnsi="HANSI A"/></w:rPr><w:t>999</w:t></w:r>"#,
                r#"<w:r><w:rPr><w:rFonts w:hAnsi="HANSI B"/></w:rPr><w:noBreakHyphen/><w:t>99</w:t></w:r>"#,
            ),
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let text: Vec<(&str, Option<&str>, bool)> = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(run) => Some((
                    run.text.as_str(),
                    run.font_family_high_ansi.as_deref(),
                    run.no_break_before,
                )),
                _ => None,
            })
            .collect();
        assert_eq!(
            text,
            vec![
                ("999", Some("HANSI A"), false),
                ("-99", Some("HANSI B"), true),
            ]
        );
    }

    #[test]
    fn unresolved_theme_presence_suppresses_direct_faces_on_all_four_axes() {
        let fmt = RunFmt {
            font_family_ascii_direct: Some("Direct ASCII".to_string()),
            font_family_ascii_theme: Some("@theme:missingAscii".to_string()),
            font_family_high_ansi_direct: Some("Direct HANSI".to_string()),
            font_family_high_ansi_theme: Some("@theme:missingHAnsi".to_string()),
            font_family_east_asia_direct: Some("Direct EA".to_string()),
            font_family_east_asia_theme: Some("@theme:missingEA".to_string()),
            font_family_cs_direct: Some("Direct CS".to_string()),
            font_family_cs_theme: Some("@theme:missingCS".to_string()),
            ..RunFmt::default()
        };

        let slots =
            resolved_run_font_slots(&fmt, &ThemeColors::default()).expect("authored font slots");
        assert_eq!(slots.direct.ascii.as_deref(), Some("Direct ASCII"));
        assert_eq!(slots.direct.high_ansi.as_deref(), Some("Direct HANSI"));
        assert_eq!(slots.direct.east_asia.as_deref(), Some("Direct EA"));
        assert_eq!(slots.direct.complex_script.as_deref(), Some("Direct CS"));
        assert!(slots.theme_present.ascii);
        assert!(slots.theme_present.high_ansi);
        assert!(slots.theme_present.east_asia);
        assert!(slots.theme_present.complex_script);
        assert_eq!(slots.theme.ascii, None);
        assert_eq!(slots.theme.high_ansi, None);
        assert_eq!(slots.theme.east_asia, None);
        assert_eq!(slots.theme.complex_script, None);
        let wire = serde_json::to_value(&slots).expect("font slots serialize");
        assert_eq!(wire["themePresent"]["ascii"], true);
        assert_eq!(wire["themePresent"]["highAnsi"], true);
        assert_eq!(wire["themePresent"]["eastAsia"], true);
        assert_eq!(wire["themePresent"]["complexScript"], true);
    }

    // ECMA-376 §17.3.2.14: a fitText run renders at a MANUAL width, so merging
    // a plain noBreakHyphen run into it (or vice versa) would silently extend
    // the fixed-width region over glyphs that must lay out naturally. The
    // `text_runs_mergeable` gate must treat `fit_text_val`/`fit_text_id` like
    // every other formatting field.
    #[test]
    fn no_break_hyphen_does_not_merge_across_a_fit_text_change() {
        let base = RunFmt::default();
        let runs = parse_para(
            concat!(
                r#"<w:r><w:rPr><w:fitText w:val="2400" w:id="9"/></w:rPr><w:t>999</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/><w:t>99</w:t></w:r>"#,
            ),
            &base,
            &StyleMap::parse(""),
        );
        let texts: Vec<(&str, bool)> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some((t.text.as_str(), t.no_break_before)),
                _ => None,
            })
            .collect();
        assert_eq!(
            texts,
            vec![("999", false), ("-99", true)],
            "a fitText difference must block the noBreakHyphen merge — the \
             fixed-width \"999\" and the plain \"-99\" stay separate runs \
             without becoming a line-break opportunity"
        );
    }

    /// Pins the `"type"` discriminant every `DocRun` variant serializes to on
    /// the wire, so a `#[serde(rename_all = "camelCase")]` heuristic mismatch
    /// (like the `PTab` → `"pTab"` bug fixed alongside this test — serde
    /// treats a leading run of capitals, `PT`, as a single word and lowercases
    /// only the first letter) can never again silently diverge from the TS
    /// `DocRun` discriminant union (packages/docx/src/types.ts). If this test
    /// fails after adding/renaming a variant, update BOTH sides together.
    #[test]
    fn doc_run_wire_tags_match_ts_acquisition_discriminants() {
        let image = ImageRun {
            inline_object_font_facts: None,
            inline_position: None,
            inline_object_origin: None,
            inline_effect_extent: None,
            image_path: "word/media/image1.png".to_string(),
            mime_type: "image/png".to_string(),
            svg_image_path: None,
            src_rect: None,
            width_pt: 24.0,
            height_pt: 24.0,
            rotation: 0.0,
            flip_h: false,
            flip_v: false,
            anchor: false,
            anchor_x_pt: 0.0,
            anchor_y_pt: 0.0,
            anchor_x_from_margin: false,
            anchor_y_from_para: false,
            color_replace_from: None,
            duotone: None,
            blip_effects: Vec::new(),
            alpha: None,
            wrap_mode: None,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
            wrap_side: None,
            allow_overlap: true,
            anchor_x_align: None,
            anchor_y_align: None,
            anchor_x_relative_from: None,
            anchor_y_relative_from: None,
            anchor_acquisition: None,
            list_label: None,
            outline: None,
            geometry: None,
        };
        let cases: Vec<(DocRun, &str)> = vec![
            (DocRun::Text(Box::default()), "text"),
            (
                DocRun::AnchorHost(AnchorHostMetrics {
                    font_size: 11.0,
                    font_family: None,
                    font_family_east_asia: None,
                    bold: false,
                    italic: false,
                    anchor_occurrence_id: None,
                    list_label: None,
                }),
                "anchorHost",
            ),
            (DocRun::Image(Box::new(image)), "image"),
            (
                DocRun::UnavailableDrawing(Box::new(UnavailableDrawingRun {
                    inline_effect_extent: None,
                    resource_kind: UnavailableDrawingResourceKind::Image,
                    width_pt: 24.0,
                    height_pt: 24.0,
                    rotation: 0.0,
                    flip_h: false,
                    flip_v: false,
                    inline_position: None,
                    inline_object_font_facts: None,
                    anchor_acquisition: None,
                })),
                "unavailableDrawing",
            ),
            (
                DocRun::Break {
                    break_type: BreakType::Line,
                    clear: None,
                    font_facts: None,
                },
                "break",
            ),
            (DocRun::Field(Box::default()), "field"),
            (DocRun::Shape(Box::default()), "shape"),
            (
                DocRun::Math {
                    nodes: Vec::new(),
                    display: false,
                    font_size: 12.0,
                    jc: None,
                },
                "math",
            ),
            (
                DocRun::PTab {
                    alignment: "left".to_string(),
                    relative_to: "margin".to_string(),
                    leader: "none".to_string(),
                    font_size: 12.0,
                },
                "ptab",
            ),
        ];
        for (run, expected_tag) in cases {
            let value = serde_json::to_value(&run).expect("serialize DocRun");
            let actual_tag = value
                .get("type")
                .and_then(|t| t.as_str())
                .unwrap_or_else(|| panic!("missing \"type\" field: {value}"));
            assert_eq!(
                actual_tag, expected_tag,
                "DocRun wire tag mismatch — the TS public/internal acquisition \
                 boundary expects {expected_tag:?} but serde produced \
                 {actual_tag:?}; full JSON: {value}"
            );
        }
    }
}

#[cfg(test)]
mod paragraph_identity_tests {
    use super::*;
    use crate::xml_util::{W14_NS, W_NS};

    fn parse_p(attributes: &str) -> DocParagraph {
        let xml = format!(
            r#"<w:p xmlns:w="{w}" xmlns:w14="{w14}" {attributes}><w:r><w:t>text</w:t></w:r></w:p>"#,
            w = W_NS,
            w14 = W14_NS,
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let mut field = FieldState::default();
        parse_paragraph(
            doc.root_element(),
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            None,
            &mut field,
        )
    }

    #[test]
    fn paragraph_preserves_w14_para_id_for_stable_source_addressing() {
        assert_eq!(
            parse_p(r#"w14:paraId="1A2b3C4d""#).paragraph_id.as_deref(),
            Some("1A2b3C4d")
        );
        assert_eq!(parse_p("").paragraph_id, None);
    }
}

#[cfg(test)]
mod math_jc_tests {
    use super::*;
    use crate::xml_util::W_NS;

    const M_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    /// Build a `<w:p>` declaring both the w and m namespaces and run it through
    /// `parse_paragraph`, analogous to `parse_tbl` above.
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

#[cfg(test)]
mod sym_run_tests {
    use super::*;

    const M_NS: &str = math::TRANSITIONAL;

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

    fn text_runs(p: &DocParagraph) -> Vec<&TextRun> {
        p.runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.as_ref()),
                _ => None,
            })
            .collect()
    }

    // ECMA-376 §17.3.3.30 — <w:sym w:font="Wingdings" w:char="F0A7"/> emits a
    // one-glyph text run carrying the decoded PUA character (U+F0A7) and the
    // sym's font on the ascii axis, so the renderer's Symbol/Wingdings → Unicode
    // normalization can map it. The hex char is parsed as base-16.
    #[test]
    fn sym_emits_decoded_char_with_sym_font() {
        let p = parse_p(r#"<w:r><w:sym w:font="Wingdings" w:char="F0A7"/></w:r>"#);
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].text, "\u{F0A7}");
        assert_eq!(runs[0].font_family.as_deref(), Some("Wingdings"));
        assert!(runs[0].symbol_character);
        // The same code in w:t is ordinary text.
        let p = parse_p("<w:r><w:t>\u{F0A7}</w:t></w:r>");
        assert!(!text_runs(&p)[0].symbol_character);
    }

    // The sym font overrides the run's rFonts ascii axis for that glyph only:
    // surrounding <w:t> text keeps the run font, the <w:sym> takes its own.
    #[test]
    fn sym_overrides_run_font_and_preserves_order() {
        let p = parse_p(
            r#"<w:r><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr>
                 <w:t xml:space="preserve">a</w:t>
                 <w:sym w:font="Symbol" w:char="F0B7"/>
                 <w:t xml:space="preserve">b</w:t>
               </w:r>"#,
        );
        let runs = text_runs(&p);
        // Order preserved: "a", sym glyph, "b".
        assert_eq!(runs.len(), 3);
        assert_eq!(runs[0].text, "a");
        assert_eq!(runs[0].font_family.as_deref(), Some("Calibri"));
        assert_eq!(runs[1].text, "\u{F0B7}");
        assert_eq!(runs[1].font_family.as_deref(), Some("Symbol"));
        assert_eq!(runs[2].text, "b");
        assert_eq!(runs[2].font_family.as_deref(), Some("Calibri"));
    }

    // A bare (non-PUA) hex char is decoded the same way (§17.3.3.30 places no
    // restriction to the PUA): "00B7" → U+00B7 MIDDLE DOT.
    #[test]
    fn sym_decodes_bare_codepoint() {
        let p = parse_p(r#"<w:r><w:sym w:font="Symbol" w:char="00B7"/></w:r>"#);
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].text, "\u{00B7}");
    }

    // A malformed/absent w:char yields no run (no panic) rather than tofu.
    #[test]
    fn sym_with_invalid_char_is_skipped() {
        let p = parse_p(r#"<w:r><w:sym w:font="Wingdings" w:char="ZZZZ"/></w:r>"#);
        assert!(text_runs(&p).is_empty());
        let p2 = parse_p(r#"<w:r><w:sym w:font="Wingdings"/></w:r>"#);
        assert!(text_runs(&p2).is_empty());
    }
}

#[cfg(test)]
mod para_mark_rpr_tests {
    use super::*;
    use crate::xml_util::W_NS;

    #[test]
    fn vertical_alignment_baseline_cascades_in_dom_and_streamed_parsers() {
        use std::io::{Cursor, Write};

        let styles = format!(
            r#"<w:styles xmlns:w="{W_NS}">
              <w:docDefaults><w:rPrDefault><w:rPr>
                <w:vertAlign w:val="superscript"/><w:position w:val="4"/>
              </w:rPr></w:rPrDefault></w:docDefaults>
              <w:style w:type="paragraph" w:styleId="Raised"><w:rPr>
                <w:vertAlign w:val="superscript"/>
              </w:rPr></w:style>
              <w:style w:type="paragraph" w:styleId="Plain"><w:rPr>
                <w:vertAlign w:val="baseline"/>
              </w:rPr></w:style>
              <w:style w:type="character" w:styleId="Lowered"><w:rPr>
                <w:vertAlign w:val="subscript"/>
              </w:rPr></w:style>
              <w:style w:type="character" w:styleId="Reset">
                <w:basedOn w:val="Lowered"/>
                <w:rPr><w:vertAlign w:val="baseline"/></w:rPr>
              </w:style>
            </w:styles>"#
        );
        let document = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body>
              <w:p><w:pPr><w:pStyle w:val="Raised"/>
                <w:rPr><w:vertAlign w:val="baseline"/></w:rPr>
              </w:pPr>
                <w:r><w:rPr><w:vertAlign w:val="baseline"/></w:rPr><w:t>direct reset</w:t></w:r>
                <w:r><w:t>inherited despite mark reset</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Lowered"/></w:rPr><w:t>character script</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Lowered"/><w:vertAlign w:val="baseline"/></w:rPr><w:t>direct over character</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Reset"/></w:rPr><w:t>character reset</w:t></w:r>
              </w:p>
              <w:p><w:pPr><w:pStyle w:val="Plain"/></w:pPr>
                <w:r><w:t>paragraph reset</w:t></w:r>
                <w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t>direct script</w:t></w:r>
              </w:p>
            </w:body></w:document>"#
        );
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        write_test_content_types(&mut writer);
        for (path, xml) in [("word/document.xml", document), ("word/styles.xml", styles)] {
            writer
                .start_file(path, zip::write::SimpleFileOptions::default())
                .unwrap();
            writer.write_all(xml.as_bytes()).unwrap();
        }
        let bytes = writer.finish().unwrap().into_inner();
        for document in [
            parse_from_bytes(&bytes).unwrap(),
            parse_from_bytes_streamed_with_limits(&bytes, None, None, "vert-align-test").unwrap(),
        ] {
            let actual: Vec<_> = document
                .body
                .iter()
                .filter_map(|element| match element {
                    BodyElement::Paragraph(paragraph) => Some(&paragraph.runs),
                    _ => None,
                })
                .flatten()
                .filter_map(|run| match run {
                    DocRun::Text(run) => Some(run),
                    _ => None,
                })
                .map(|run| {
                    let typography = run.typography_acquisition.as_ref().unwrap();
                    assert_eq!(
                        typography.vertical_align.status,
                        TypographyValueStatusWire::Valid
                    );
                    assert_eq!(typography.vertical_align.value, run.vert_align);
                    assert_eq!(run.position, Some(2.0));
                    assert_eq!(typography.position_pt.value, Some(2.0));
                    (run.text.as_str(), run.vert_align.as_deref())
                })
                .collect();
            assert_eq!(
                actual,
                [
                    ("direct reset", None),
                    ("inherited despite mark reset", Some("super")),
                    ("character script", Some("sub")),
                    ("direct over character", None),
                    ("character reset", None),
                    ("paragraph reset", None),
                    ("direct script", Some("sub")),
                ]
            );
        }
    }

    /// Style map with a paragraph style `Bolded` (basedOn Normal) whose direct
    /// `<w:rPr>` turns bold on, and `Italicized` whose `<w:rPr>` turns italic on
    /// — mirroring sample-11's TOC1/TOC2.
    fn style_map() -> StyleMap {
        let xml = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                <w:name w:val="Normal"/>
              </w:style>
              <w:style w:type="paragraph" w:styleId="Bolded">
                <w:name w:val="Bolded"/><w:basedOn w:val="Normal"/>
                <w:rPr><w:b/></w:rPr>
              </w:style>
              <w:style w:type="paragraph" w:styleId="Italicized">
                <w:name w:val="Italicized"/><w:basedOn w:val="Normal"/>
                <w:rPr><w:i/></w:rPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        StyleMap::parse(&xml)
    }

    fn parse_p(inner: &str, sm: &StyleMap) -> DocParagraph {
        let xml = format!(r#"<w:p xmlns:w="{w}">{inner}</w:p>"#, w = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let mut field = FieldState::default();
        parse_paragraph(
            doc.root_element(),
            sm,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            None,
            &mut field,
        )
    }

    fn first_text(p: &DocParagraph) -> &TextRun {
        p.runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t.as_ref()),
                _ => None,
            })
            .expect("a text run")
    }

    // ECMA-376 §17.3.1.29 + §17.7.2: a paragraph's *direct* `pPr/rPr` formats the
    // PARAGRAPH MARK GLYPH only — it is NOT a run default for content. A content
    // run with no own bold toggle must inherit the paragraph style's `<w:b/>`,
    // even though the paragraph-mark rPr explicitly turns bold OFF. (sample-11 p6
    // TOC1 report #5: the entry text/leader/page number stay bold.)
    #[test]
    fn para_mark_bold_off_does_not_strip_style_bold_from_content() {
        let sm = style_map();
        let p = parse_p(
            r#"<w:pPr><w:pStyle w:val="Bolded"/><w:rPr><w:b w:val="0"/></w:rPr></w:pPr>
               <w:r><w:t>entry</w:t></w:r>"#,
            &sm,
        );
        assert!(first_text(&p).bold, "content inherits TOC-style bold");
    }

    // §17.3.1.29 + §17.7.2: same for italic (sample-11 p6 TOC2 report #6).
    #[test]
    fn para_mark_italic_off_does_not_strip_style_italic_from_content() {
        let sm = style_map();
        let p = parse_p(
            r#"<w:pPr><w:pStyle w:val="Italicized"/><w:rPr><w:i w:val="0"/></w:rPr></w:pPr>
               <w:r><w:t>entry</w:t></w:r>"#,
            &sm,
        );
        assert!(first_text(&p).italic, "content inherits TOC-style italic");
    }

    // §17.3.2.30 — a content run that DIRECTLY sets a toggle still wins; the
    // paragraph-mark change is irrelevant either way. Guards against a fix that
    // would instead ignore direct run rPr.
    #[test]
    fn direct_run_bold_off_still_wins_over_style() {
        let sm = style_map();
        let p = parse_p(
            r#"<w:pPr><w:pStyle w:val="Bolded"/></w:pPr>
               <w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>entry</w:t></w:r>"#,
            &sm,
        );
        assert!(
            !first_text(&p).bold,
            "a direct run b=0 overrides the paragraph style bold"
        );
    }

    // §17.3.2.44 — a webHidden run (TOC page numbers, dot-leader tabs) renders in
    // the normal/print view. It must NOT be dropped as if it were §17.3.2.41
    // vanish. Here the page-number-like run survives parsing.
    #[test]
    fn web_hidden_run_survives_in_print_layout() {
        let sm = style_map();
        let p = parse_p(
            r#"<w:pPr><w:pStyle w:val="Bolded"/></w:pPr>
               <w:r><w:rPr><w:webHidden/></w:rPr><w:t>7</w:t></w:r>"#,
            &sm,
        );
        let t = first_text(&p);
        assert_eq!(t.text, "7");
        assert!(
            t.bold,
            "the webHidden page number still inherits style bold"
        );
    }

    // ECMA-376 §17.3.1.29 + §17.3.2.41 — a `<w:vanish/>` on the paragraph-mark
    // rPr is captured on `mark_vanish`, so the renderer can collapse an inkless
    // vanished-mark paragraph to zero height in the normal/print view (issue
    // #868: a run of empty vanished ListParagraphs otherwise forced an extra
    // page). Absent ⇒ false.
    #[test]
    fn para_mark_vanish_is_captured() {
        let sm = style_map();
        let hidden = parse_p(r#"<w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>"#, &sm);
        assert!(
            hidden.mark_vanish,
            "an empty paragraph's vanished mark is recorded"
        );
        assert!(hidden.runs.is_empty(), "the paragraph is inkless");

        let visible = parse_p(r#"<w:pPr/><w:r><w:t>x</w:t></w:r>"#, &sm);
        assert!(!visible.mark_vanish, "no w:vanish on the mark ⇒ false");
    }

    // §17.3.2.44 webHidden on the paragraph mark is NOT §17.3.2.41 vanish: it
    // renders in the normal/print view, so it must NOT set `mark_vanish`.
    #[test]
    fn para_mark_web_hidden_does_not_set_vanish() {
        let sm = style_map();
        let p = parse_p(r#"<w:pPr><w:rPr><w:webHidden/></w:rPr></w:pPr>"#, &sm);
        assert!(!p.mark_vanish, "webHidden mark is not vanish");
    }
}

#[cfg(test)]
mod cs_toggle_tests {
    use super::*;

    fn run_of(body_inner: &str) -> TextRun {
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body_inner}</w:body></w:document>"#
        );
        let doc = XmlDoc::parse(&xml).unwrap();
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
        for e in elems {
            if let BodyElement::Paragraph(p) = e {
                for r in p.runs {
                    if let DocRun::Text(t) = r {
                        return *t;
                    }
                }
            }
        }
        panic!("no text run");
    }

    #[test]
    fn cs_element_sets_run_cs_toggle() {
        // §17.3.2.7 <w:cs/> — the complex-script run toggle.
        let run = run_of(r#"<w:p><w:r><w:rPr><w:cs/></w:rPr><w:t>x</w:t></w:r></w:p>"#);
        assert_eq!(run.cs, Some(true));
    }

    #[test]
    fn east_asian_layout_vert_flows_to_text_run_model() {
        // §17.3.2.10 <w:eastAsianLayout w:vert="1" w:vertCompress="1"> — the 縦中横
        // (horizontal-in-vertical) toggles survive from direct rPr onto the
        // serialized TextRun model. Mirrors sample-26's date-digit run.
        let run = run_of(
            r#"<w:p><w:r><w:rPr>
                 <w:w w:val="67"/>
                 <w:eastAsianLayout w:id="121422848" w:vert="1" w:vertCompress="1"/>
               </w:rPr><w:t>２９</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.east_asian_vert, Some(true));
        assert_eq!(run.east_asian_vert_compress, Some(true));
        assert!((run.char_scale.unwrap() - 0.67).abs() < 1e-9); // w:w still parsed
                                                                // combine/combineBrackets absent ⇒ None (parsed but not present here).
        assert_eq!(run.east_asian_combine, None);
        assert_eq!(run.east_asian_combine_brackets, None);
    }

    #[test]
    fn east_asian_layout_combine_and_off_values_parse() {
        // §17.3.2.10 combine + combineBrackets parse (two-lines-in-one; carried
        // for a future implementation). And the ST_OnOff "off"/"0"/"false"
        // vocabulary (§22.9.2.7) reads as Some(false), distinct from an absent
        // attribute (None → inherit).
        let run = run_of(
            r#"<w:p><w:r><w:rPr>
                 <w:eastAsianLayout w:combine="on" w:combineBrackets="curly" w:vert="off"/>
               </w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.east_asian_combine, Some(true));
        assert_eq!(run.east_asian_combine_brackets.as_deref(), Some("curly"));
        assert_eq!(run.east_asian_vert, Some(false)); // explicit off ≠ inherit
        assert_eq!(run.east_asian_vert_compress, None); // absent → inherit
    }

    #[test]
    fn wd4_run_char_metrics_flow_to_text_run_model() {
        // WD4: the four run character metrics (§17.3.2.35 spacing / §17.3.2.43 w
        // / §17.3.2.24 position / §17.3.2.19 kern) survive from direct rPr all the
        // way onto the serialized TextRun model in the documented units (points,
        // and a fraction for scale).
        let run = run_of(
            r#"<w:p><w:r><w:rPr>
                 <w:spacing w:val="200"/>
                 <w:w w:val="67"/>
                 <w:position w:val="-10"/>
                 <w:kern w:val="28"/>
               </w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.char_spacing, Some(10.0)); // 200 twips = 10 pt
        assert!((run.char_scale.unwrap() - 0.67).abs() < 1e-9); // 67%
        assert_eq!(run.position, Some(-5.0)); // -10 half-pt = -5 pt (lowered)
        assert_eq!(run.kerning, Some(14.0)); // 28 half-pt = 14 pt threshold
    }

    #[test]
    fn fit_text_flows_to_text_run_model() {
        // ECMA-376 §17.3.2.14: preserve twips and the signed link id all the way
        // from direct rPr to the camelCase-serialized TextRun model.
        let run = run_of(
            r#"<w:p><w:r><w:rPr>
                 <w:fitText w:val="2400" w:id="-1431456512"/>
               </w:rPr><w:t>氏名</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.fit_text_val, Some(2400.0));
        assert_eq!(run.fit_text_id.as_deref(), Some("-1431456512"));
    }

    /// §17.3.2.40 `<w:u w:val>` → ST_Underline (§17.18.99). All 18 enum values
    /// must parse: `underline` stays true for every non-"none" value; the raw
    /// value is carried through in `underline_style` EXCEPT for the plain single
    /// rule (`single`), which needs no style hint (the renderer draws single from
    /// the bool alone), and `none` (no underline at all).
    #[test]
    fn underline_val_all_st_underline_values_parse() {
        // (val, expect_underline, expect_style)
        let cases: &[(&str, bool, Option<&str>)] = &[
            ("none", false, None),
            ("single", true, None),
            ("words", true, Some("words")),
            ("double", true, Some("double")),
            ("thick", true, Some("thick")),
            ("dotted", true, Some("dotted")),
            ("dottedHeavy", true, Some("dottedHeavy")),
            ("dash", true, Some("dash")),
            ("dashedHeavy", true, Some("dashedHeavy")),
            ("dashLong", true, Some("dashLong")),
            ("dashLongHeavy", true, Some("dashLongHeavy")),
            ("dotDash", true, Some("dotDash")),
            ("dashDotHeavy", true, Some("dashDotHeavy")),
            ("dotDotDash", true, Some("dotDotDash")),
            ("dashDotDotHeavy", true, Some("dashDotDotHeavy")),
            ("wave", true, Some("wave")),
            ("wavyHeavy", true, Some("wavyHeavy")),
            ("wavyDouble", true, Some("wavyDouble")),
        ];
        for (val, exp_u, exp_s) in cases {
            let body =
                format!(r#"<w:p><w:r><w:rPr><w:u w:val="{val}"/></w:rPr><w:t>x</w:t></w:r></w:p>"#);
            let run = run_of(&body);
            assert_eq!(run.underline, *exp_u, "underline bool for val={val}");
            assert_eq!(
                run.underline_style.as_deref(),
                *exp_s,
                "underline_style for val={val}"
            );
        }
    }

    #[test]
    fn underline_val_absent_leaves_style_none() {
        // A run with no <w:u> at all: not underlined, no style.
        let run = run_of(r#"<w:p><w:r><w:t>x</w:t></w:r></w:p>"#);
        assert!(!run.underline);
        assert_eq!(run.underline_style, None);
        assert_eq!(run.underline_color, None);

        // §17.3.2.40: the element may carry color while omitting @val; @val
        // then inherits and must not manufacture a single underline.
        let color_only =
            run_of(r#"<w:p><w:r><w:rPr><w:u w:color="FF0000"/></w:rPr><w:t>x</w:t></w:r></w:p>"#);
        assert!(!color_only.underline);
        assert_eq!(color_only.underline_style, None);
        assert_eq!(color_only.underline_color, None);
    }

    #[test]
    fn underline_color_hex_and_auto_parse() {
        // §17.3.2.40 w:u@color — underline-only colour (hex 6 or literal "auto").
        // Lowercased on parse like the sibling w:color@val field, so the
        // renderer's `underlineColor !== 'auto'` sentinel check is reliable
        // regardless of the source document's attribute casing.
        let hex = run_of(
            r#"<w:p><w:r><w:rPr><w:u w:val="single" w:color="FF0000"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(hex.underline_color.as_deref(), Some("ff0000"));
        let auto = run_of(
            r#"<w:p><w:r><w:rPr><w:u w:val="wave" w:color="auto"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(auto.underline_color.as_deref(), Some("auto"));
        assert_eq!(auto.underline_style.as_deref(), Some("wave"));
    }

    #[test]
    fn underline_none_drops_inherited_style_and_color() {
        // A run that turns underline OFF must not surface any style/colour, even
        // if a style chain set one earlier (drawn-off underline carries nothing).
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="Wavy">
                <w:rPr><w:u w:val="wave" w:color="00FF00"/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="Wavy"/><w:u w:val="none"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert!(!run.underline, "explicit none turns underline off");
        assert_eq!(run.underline_style, None);
        assert_eq!(run.underline_color, None);
    }

    #[test]
    fn character_style_underline_style_propagates_to_referencing_run() {
        // §17.3.2.40 through the style chain (styles::apply_run): a character
        // style's dotted underline + colour reaches a run that references it.
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="Dotted">
                <w:rPr><w:u w:val="dotted" w:color="0000FF"/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="Dotted"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert!(run.underline);
        assert_eq!(run.underline_style.as_deref(), Some("dotted"));
        assert_eq!(run.underline_color.as_deref(), Some("0000ff"));
    }

    #[test]
    fn direct_underline_style_overrides_style_chain() {
        // A direct run rPr underline wins over the referenced character style's.
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="Dotted">
                <w:rPr><w:u w:val="dotted"/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="Dotted"/><w:u w:val="wave"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.underline_style.as_deref(), Some("wave"));
    }

    #[test]
    fn rfonts_cs_attribute_does_not_set_the_toggle() {
        // rFonts@cs is only a font SLOT (§17.3.2.26) — it must not force cs.
        let run =
            run_of(r#"<w:p><w:r><w:rPr><w:rFonts w:cs="Arial"/></w:rPr><w:t>x</w:t></w:r></w:p>"#);
        assert_eq!(run.cs, None);
        assert_eq!(run.font_family_cs.as_deref(), Some("Arial"));
    }

    #[test]
    fn run_snap_to_grid_false_surfaces() {
        let run =
            run_of(r#"<w:p><w:r><w:rPr><w:snapToGrid w:val="0"/></w:rPr><w:t>x</w:t></w:r></w:p>"#);
        assert_eq!(run.snap_to_grid, Some(false));
    }

    #[test]
    fn run_snap_to_grid_inherits_from_character_style() {
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="NoCharGrid">
                <w:rPr><w:snapToGrid w:val="0"/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="NoCharGrid"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.snap_to_grid, Some(false));
    }

    // run_of (above) covers only the DIRECT-rPr path (apply_run). The two
    // tests below exercise the STYLE-CHAIN path (styles::apply_run): a <w:cs/>
    // authored in a paragraph/character style rPr (§17.3.2.7) must survive the
    // chain merge. Before the apply_run cs_toggle arm was added it was dropped,
    // even though apply_run had it (the two were out of parity).
    fn run_of_with_styles(styles_xml: &str, body_inner: &str) -> TextRun {
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body_inner}</w:body></w:document>"#
        );
        let doc = XmlDoc::parse(&xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse(styles_xml);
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
        for e in elems {
            if let BodyElement::Paragraph(p) = e {
                for r in p.runs {
                    if let DocRun::Text(t) = r {
                        return *t;
                    }
                }
            }
        }
        panic!("no text run");
    }

    #[test]
    fn character_style_cs_element_propagates_to_referencing_run() {
        // §17.3.2.7: a <w:cs/> in a CHARACTER style rPr is applied to runs that
        // reference it via rStyle through the style chain (styles::apply_run).
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="CsChar">
                <w:rPr><w:cs/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="CsChar"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.cs, Some(true));
    }

    #[test]
    fn paragraph_style_cs_element_propagates_to_run() {
        // §17.3.2.7: a <w:cs/> in a PARAGRAPH style rPr feeds the run base
        // formatting via the style chain (styles::apply_run) and must reach a
        // styleless run in that paragraph.
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="paragraph" w:styleId="CsPara">
                <w:rPr><w:cs/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:pPr><w:pStyle w:val="CsPara"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.cs, Some(true));
    }

    // §17.3.2.13 / §17.3.2.18 / §17.3.2.23 / §17.3.2.31 are §17.7.3 toggle
    // properties: nearest value along one level's basedOn chain, XOR across the
    // table, paragraph and character levels, and direct formatting set
    // outright. With the document defaults on, Word ([MS-OI29500] §2.1.230)
    // counts the levels that are off.
    #[test]
    fn run_effects_follow_toggle_property_combination() {
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:docDefaults><w:rPrDefault><w:rPr><w:imprint/></w:rPr></w:rPrDefault></w:docDefaults>
            <w:style w:type="paragraph" w:styleId="Base">
                <w:rPr><w:outline/><w:shadow/><w:emboss/></w:rPr>
            </w:style>
            <w:style w:type="paragraph" w:styleId="Effects">
                <w:basedOn w:val="Base"/>
                <w:rPr><w:emboss w:val="0"/></w:rPr>
            </w:style>
            <w:style w:type="character" w:styleId="Toggle">
                <w:rPr><w:outline/><w:imprint/></w:rPr>
            </w:style>
            <w:style w:type="character" w:styleId="ImprintOff">
                <w:rPr><w:imprint w:val="0"/></w:rPr>
            </w:style>
        </w:styles>"#;
        let effects = |body: &str| run_of_with_styles(styles, body).effects.unwrap_or_default();
        let para =
            |run: &str| format!(r#"<w:p><w:pPr><w:pStyle w:val="Effects"/></w:pPr>{run}</w:p>"#);
        let plain = effects(&para(r#"<w:r><w:t>x</w:t></w:r>"#));
        assert_eq!(
            (plain.outline, plain.shadow, plain.emboss, plain.imprint),
            (true, true, false, true),
            "the nearest basedOn value wins within the paragraph level"
        );
        let styled = effects(&para(
            r#"<w:r><w:rPr><w:rStyle w:val="Toggle"/></w:rPr><w:t>x</w:t></w:r>"#,
        ));
        assert!(
            !styled.outline,
            "a character style toggles the paragraph style's outline off"
        );
        assert!(styled.shadow);
        assert!(
            styled.imprint,
            "a level set on leaves a default-on toggle on"
        );
        let off = effects(&para(
            r#"<w:r><w:rPr><w:rStyle w:val="ImprintOff"/></w:rPr><w:t>x</w:t></w:r>"#,
        ));
        assert!(
            !off.imprint,
            "one level set off toggles a default-on toggle off"
        );
        let direct = effects(&para(
            r#"<w:r><w:rPr><w:rStyle w:val="Toggle"/><w:outline/><w:imprint w:val="0"/></w:rPr><w:t>x</w:t></w:r>"#,
        ));
        assert!(direct.outline, "direct formatting sets the value outright");
        assert!(
            !direct.imprint,
            "direct formatting overrides even the document defaults"
        );
    }

    #[test]
    fn run_effects_toggle_across_table_and_paragraph_levels() {
        let sm = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="table" w:styleId="Grid"><w:rPr><w:shadow/><w:outline/></w:rPr></w:style>
            <w:style w:type="paragraph" w:styleId="Shadowed"><w:rPr><w:shadow/></w:rPr></w:style>
        </w:styles>"#,
        );
        let (_, run) = sm.resolve_para(Some("Shadowed"), Some("Grid"));
        assert_eq!(run.effects.shadow, Some(false), "table XOR paragraph");
        assert_eq!(run.effects.outline, Some(true));
        let (_, run) = sm.resolve_para(Some("Shadowed"), None);
        assert_eq!(run.effects.shadow, Some(true));
    }
}

#[cfg(test)]
mod rtl_tests {
    use super::*;

    /// Parse a minimal `<w:body>` document through the real body-parse path
    /// (the layer below the wasm/zip-gated `parse` entry). Mirrors how the
    /// crate builds `BodyElement`s from `word/document.xml`.
    fn body_from(body_inner: &str) -> Vec<BodyElement> {
        let xml = format!(
            r#"<w:document xmlns:w="{ns}"><w:body>{inner}</w:body></w:document>"#,
            ns = W_NS,
            inner = body_inner,
        );
        let doc = XmlDoc::parse(&xml).unwrap();
        let body_node = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let media_map: HashMap<String, String> = HashMap::new();
        let rel_map: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        parse_body_elements(
            body_node,
            &style_map,
            &mut num_map,
            &media_map,
            &ChartMap::default(),
            &rel_map,
            &theme,
            &HashMap::new(),
        )
    }

    /// ECMA-376 §17.3.1.6 w:bidi, §17.3.2.30 w:rtl, §17.3.2.26 w:rFonts@cs,
    /// §17.3.2.39 w:szCs, §17.4.1 w:bidiVisual — all surfaced on the model.
    #[test]
    fn rtl_direction_attributes_are_extracted() {
        let body = body_from(
            r#"
            <w:p>
              <w:pPr><w:bidi/></w:pPr>
              <w:r>
                <w:rPr>
                  <w:rtl/>
                  <w:rFonts w:cs="Arial"/>
                  <w:szCs w:val="28"/>
                </w:rPr>
                <w:t>שלום</w:t>
              </w:r>
            </w:p>
            <w:tbl>
              <w:tblPr><w:bidiVisual/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            "#,
        );

        // Paragraph w:bidi
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph present");
        assert_eq!(para.bidi, Some(true), "w:bidi should set paragraph.bidi");

        // Run w:rtl + w:cs + w:szCs
        let run = para
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t),
                _ => None,
            })
            .expect("text run present");
        assert_eq!(run.rtl, Some(true), "w:rtl should set run.rtl");
        assert_eq!(
            run.font_family_cs.as_deref(),
            Some("Arial"),
            "w:rFonts@cs → run.fontFamilyCs"
        );
        assert_eq!(
            run.font_size_cs,
            Some(14.0),
            "w:szCs val=28 half-pts → 14pt run.fontSizeCs"
        );

        // Table w:bidiVisual
        let tbl = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Table(t) => Some(t),
                _ => None,
            })
            .expect("table present");
        assert_eq!(
            tbl.bidi_visual,
            Some(true),
            "w:bidiVisual should set table.bidiVisual"
        );
    }

    /// On-off toggles honor an explicit `w:val="0"` (off), per §17.3.2.22, so
    /// the new flags can carry `Some(false)` distinctly from `None` (inherit).
    #[test]
    fn rtl_toggles_honor_explicit_off() {
        let body = body_from(
            r#"<w:p><w:pPr><w:bidi w:val="0"/></w:pPr><w:r><w:rPr><w:rtl w:val="false"/></w:rPr><w:t>a</w:t></w:r></w:p>"#,
        );
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .unwrap();
        assert_eq!(para.bidi, Some(false));
        let run = para
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t),
                _ => None,
            })
            .unwrap();
        assert_eq!(run.rtl, Some(false));
    }

    /// ECMA-376 §17.3.2.39: w:szCs alone sizes a complex-script run, whatever
    /// w:sz stands next to it, and is 10pt where no level declares it.
    #[test]
    fn sz_never_sizes_a_complex_script_run() {
        let size_cs = |properties: &str| {
            let body = body_from(&format!(
                r#"<w:p><w:r><w:rPr>{properties}</w:rPr><w:t>نبذة</w:t></w:r></w:p>"#
            ));
            match &body[0] {
                BodyElement::Paragraph(p) => match &p.runs[0] {
                    DocRun::Text(t) => (t.font_size, t.font_size_cs),
                    other => panic!("text run expected, got {other:?}"),
                },
                other => panic!("paragraph expected, got {other:?}"),
            }
        };
        let sz = r#"<w:sz w:val="36"/>"#;
        let both = r#"<w:sz w:val="36"/><w:szCs w:val="24"/>"#;
        assert_eq!(size_cs(sz), (18.0, None));
        assert_eq!(size_cs(both), (18.0, Some(12.0)));
        for flag in ["<w:rtl/>", "<w:cs/>"] {
            assert_eq!(size_cs(&format!("{flag}{sz}")), (18.0, Some(10.0)));
            assert_eq!(size_cs(&format!("{flag}{both}")), (18.0, Some(12.0)));
        }
    }

    /// ECMA-376 §17.3.2.3 w:bCs, §17.3.2.17 w:iCs, §17.3.2.20 w:lang/@w:bidi —
    /// complex-script bold/italic toggles and the RTL language tag (lower-cased)
    /// are surfaced on the run model for the renderer's cs-formatting path.
    #[test]
    fn complex_script_bold_italic_and_lang_bidi_are_extracted() {
        let body = body_from(
            r#"<w:p><w:r><w:rPr><w:rtl/><w:bCs/><w:iCs/>
              <w:rFonts w:ascii="Latin" w:eastAsia="EA" w:hint="eastAsia"/>
              <w:lang w:val="en-AE" w:eastAsia="ZH-cn" w:bidi="ae-AR"/></w:rPr><w:t>28-02-2026</w:t></w:r></w:p>"#,
        );
        let run = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => p.runs.iter().find_map(|r| match r {
                    DocRun::Text(t) => Some(t),
                    _ => None,
                }),
                _ => None,
            })
            .expect("text run present");
        assert_eq!(run.bold_cs, Some(true), "w:bCs → run.boldCs");
        assert_eq!(run.italic_cs, Some(true), "w:iCs → run.italicCs");
        assert_eq!(
            run.lang_bidi.as_deref(),
            Some("ae-ar"),
            "w:lang@w:bidi lower-cased → run.langBidi"
        );
        assert_eq!(run.font_hint.as_deref(), Some("eastAsia"));
        assert_eq!(run.lang_east_asia.as_deref(), Some("zh-cn"));
        assert_eq!(
            run.lang.as_deref(),
            Some("en-ae"),
            "w:lang@w:val lower-cased → run.lang"
        );
    }

    /// Legacy VML text box (ECMA-376 Part 4 §14.1): `<w:pict>` with a
    /// `<v:shape type="#_x0000_t202">` surfaces as a ShapeRun carrying the
    /// fill/stroke from the VML attributes, the size from the CSS `style`, and
    /// the `<w:txbxContent>` body text — so the renderer draws the yellow box.
    #[test]
    fn vml_pict_textbox_becomes_a_shape_run() {
        let body = body_from(
            r##"<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">
              <v:shape id="tb1" type="#_x0000_t202"
                  style="position:relative;width:300pt;height:60pt"
                  fillcolor="#fdf2d0" strokecolor="#c0a000">
                <v:textbox><w:txbxContent>
                  <w:p><w:pPr><w:bidi/><w:jc w:val="right"/></w:pPr>
                    <w:r><w:rPr><w:rtl/></w:rPr><w:t>مربع نص 2025</w:t></w:r>
                  </w:p>
                </w:txbxContent></v:textbox>
              </v:shape>
            </w:pict></w:r></w:p>"##,
        );
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph present");
        let shape = para
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Shape(s) => Some(s),
                _ => None,
            })
            .expect("VML pict should produce a ShapeRun");

        assert_eq!(shape.width_pt, 300.0, "width from CSS style");
        assert_eq!(shape.height_pt, 60.0, "height from CSS style");
        assert_eq!(shape.preset_geometry.as_deref(), Some("rect"));
        match &shape.fill {
            Some(ShapeFill::Solid { color }) => assert_eq!(color, "fdf2d0"),
            other => panic!("expected solid fdf2d0 fill, got {other:?}"),
        }
        assert_eq!(shape.stroke.as_deref(), Some("c0a000"));
        assert!(shape.stroke_width > 0.0, "stroke present ⇒ visible weight");
        assert_eq!(shape.text_blocks.len(), 1, "one body paragraph");
        assert_eq!(shape.text_blocks[0].text, "مربع نص 2025");
        assert_eq!(shape.text_blocks[0].alignment, "right");
    }

    /// ECMA-376 §17.4.* w:tcBorders with only the logical vertical edges
    /// (w:start/w:end, §17.4.66-67) must still yield left/right border specs.
    /// RTL/bidi-aware authoring tools emit start/end instead of left/right;
    /// the parser maps start→left, end→right (the renderer handles visual
    /// mirroring for bidiVisual tables).
    #[test]
    fn tc_borders_start_end_map_to_left_right() {
        let body = body_from(
            r#"
            <w:tbl>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc>
                <w:tcPr>
                  <w:tcBorders>
                    <w:start w:sz="1" w:val="single" w:color="D9D9D9"/>
                    <w:top w:sz="1" w:val="single" w:color="D9D9D9"/>
                    <w:end w:sz="1" w:val="single" w:color="D9D9D9"/>
                    <w:bottom w:sz="1" w:val="single" w:color="D9D9D9"/>
                  </w:tcBorders>
                </w:tcPr>
                <w:p><w:r><w:t>x</w:t></w:r></w:p>
              </w:tc></w:tr>
            </w:tbl>
            "#,
        );
        let tbl = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Table(t) => Some(t),
                _ => None,
            })
            .expect("table present");
        let cell = &tbl.rows[0].cells[0];
        let left = cell
            .borders
            .left
            .as_ref()
            .expect("w:start should map to cell.left");
        let right = cell
            .borders
            .right
            .as_ref()
            .expect("w:end should map to cell.right");
        assert_eq!(left.color.as_deref(), Some("d9d9d9"), "start color → left");
        assert_eq!(left.style, "single");
        assert_eq!(right.color.as_deref(), Some("d9d9d9"), "end color → right");
        assert_eq!(right.style, "single");
        // top/bottom (literal physical names) still parsed.
        assert!(cell.borders.top.is_some());
        assert!(cell.borders.bottom.is_some());
    }

    /// ECMA-376 §17.3.1.7 (pBdr), §17.3.1.31 (shd), §17.3.1.26 (pageBreakBefore),
    /// §17.3.1.15 (keepNext) — a paragraph's DIRECT pPr properties must survive the
    /// resolved-style → direct merge. Regression guard: `apply_direct_para` was an
    /// incomplete mirror of the style-cascade `apply_para` and silently dropped
    /// para_borders, shading, pageBreakBefore, contextualSpacing, keepNext/keepLines
    /// and widowControl. sample-14's full-width references rule is a directly
    /// `<w:pBdr>`-bordered EMPTY paragraph; with the border dropped it rendered as a
    /// blank line. (Style-defined borders survived because they go through
    /// `apply_para`; only DIRECT ones were lost.)
    #[test]
    fn direct_paragraph_ppr_properties_survive_merge() {
        let body = body_from(
            r#"
            <w:p>
              <w:pPr>
                <w:pBdr><w:bottom w:val="single" w:sz="12" w:space="1" w:color="000000"/></w:pBdr>
                <w:shd w:val="clear" w:fill="FFFF00"/>
                <w:pageBreakBefore/>
                <w:keepNext/>
                <w:keepLines/>
                <w:widowControl w:val="0"/>
                <w:overflowPunct w:val="0"/>
                <w:contextualSpacing/>
              </w:pPr>
            </w:p>
            "#,
        );
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph present");
        let borders = para
            .borders
            .as_ref()
            .expect("direct pBdr must survive the merge");
        let bottom = borders.bottom.as_ref().expect("bottom edge present");
        assert_eq!(bottom.style, "single");
        assert_eq!(bottom.width, 1.5, "sz=12 eighths-of-a-point → 1.5pt");
        // A pBdr that names only `bottom` leaves the other edges unset.
        assert!(borders.top.is_none(), "unspecified top edge stays None");
        assert!(borders.right.is_none(), "unspecified right edge stays None");
        assert_eq!(
            para.shading.as_deref(),
            Some("ffff00"),
            "direct shd fill must survive"
        );
        assert!(
            para.page_break_before,
            "direct pageBreakBefore must survive"
        );
        assert!(para.keep_next, "direct keepNext must survive");
        assert!(para.keep_lines, "direct keepLines must survive");
        // §17.3.1.44 widowControl defaults to true; a direct `w:val="0"` must
        // override that default to false.
        assert!(
            !para.widow_control,
            "direct widowControl=0 must override the spec default-true"
        );
        assert!(
            !para.overflow_punct,
            "direct overflowPunct=0 must override the spec default-true"
        );
        assert!(
            para.contextual_spacing,
            "direct contextualSpacing must survive"
        );
    }

    /// ECMA-376 §17.3.1.21 explicitly defines omission as true.
    #[test]
    fn overflow_punct_omission_defaults_true() {
        let body = body_from(r#"<w:p><w:r><w:t>text</w:t></w:r></w:p>"#);
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph present");
        assert!(para.overflow_punct);
    }

    /// ECMA-376 §17.3.1.43: topLinePunct is off unless the hierarchy sets it;
    /// a direct value overrides the style's.
    #[test]
    fn top_line_punct_source_excluded_reads_the_whole_paragraph() {
        let flags = |xml: &str| -> Vec<bool> {
            body_from(xml)
                .iter()
                .filter_map(|e| match e {
                    BodyElement::Paragraph(p) => Some(p.top_line_punct_source_excluded),
                    _ => None,
                })
                .collect()
        };
        assert_eq!(
            flags(
                r#"<w:p><w:pPr><w:topLinePunct/></w:pPr><w:fldSimple w:instr=" SEQ x "><w:r><w:t>1</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p>
                <w:p><w:pPr><w:topLinePunct/><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr><w:r><w:t>a</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r></w:p>
                <w:p><w:r><w:tab/></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:t xml:space="preserve">a&#9;b</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:del w:id="1" w:author="a"><w:r><w:delText xml:space="preserve">a&#9;b</w:delText></w:r></w:del></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:fldSimple w:instr=" SEQ x "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:t>b</w:t></w:r></w:p>"#
            ),
            vec![true, false, true, false, false, false, true, true, true, true, false]
        );
    }

    #[test]
    fn top_line_punct_follows_the_style_cascade() {
        let paragraphs = |xml: &str| -> Vec<bool> {
            body_from(xml)
                .iter()
                .filter_map(|e| match e {
                    BodyElement::Paragraph(p) => Some(p.top_line_punct),
                    _ => None,
                })
                .collect()
        };
        assert_eq!(
            paragraphs(
                r#"<w:p><w:r><w:t>a</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:t>b</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct w:val="0"/></w:pPr><w:r><w:t>c</w:t></w:r></w:p>"#
            ),
            vec![false, true, false]
        );
    }

    /// ECMA-376 §17.3.1.7 — a `between` border is a first-class pBdr edge: a
    /// paragraph that declares ONLY `<w:between>` (internal rules between matching
    /// adjacent paragraphs, no outer box) must keep its border set. The parser's
    /// pBdr guard previously required top/bottom/left/right and dropped a
    /// between-only border, starving the renderer which already consumes it.
    #[test]
    fn direct_between_only_paragraph_border_survives() {
        let body = body_from(
            r#"
            <w:p>
              <w:pPr>
                <w:pBdr><w:between w:val="single" w:sz="4" w:space="1" w:color="000000"/></w:pBdr>
              </w:pPr>
            </w:p>
            "#,
        );
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph present");
        let borders = para
            .borders
            .as_ref()
            .expect("a between-only pBdr must survive the guard");
        assert!(
            borders.between.is_some(),
            "between edge must be parsed and kept"
        );
        assert!(borders.bottom.is_none(), "no other edge was declared");
    }

    /// ECMA-376 §17.4.* w:tblBorders: a table-level w:start/w:end likewise
    /// maps to the physical left/right edges.
    #[test]
    fn tbl_borders_start_end_map_to_left_right() {
        let body = body_from(
            r#"
            <w:tbl>
              <w:tblPr>
                <w:tblBorders>
                  <w:start w:sz="4" w:val="single" w:color="000000"/>
                  <w:end w:sz="4" w:val="single" w:color="000000"/>
                </w:tblBorders>
              </w:tblPr>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            "#,
        );
        let tbl = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Table(t) => Some(t),
                _ => None,
            })
            .expect("table present");
        assert!(
            tbl.borders.left.is_some(),
            "w:start should map to tblBorders.left"
        );
        assert!(
            tbl.borders.right.is_some(),
            "w:end should map to tblBorders.right"
        );
    }

    /// ECMA-376 §17.3.2.4 w:bCs / §17.3.2.6 w:iCs are INDEPENDENT toggles from
    /// §17.3.2.3 w:b / §17.3.2.5 w:i: a run that sets only `w:b` (no `w:bCs`)
    /// surfaces `bold_cs == None`, and the renderer resolves the cs axis as
    /// `csBold = boldCs ?? false` — an absent bCs defaults OFF and does NOT
    /// inherit the Latin `w:b`. Adjudicated in issue #937 against Word: sample-7's
    /// `w:rtl`+`w:cs`+`w:b` (no `w:bCs`) Arabic headings render at REGULAR weight
    /// (not bold), and sample-41's cs-italic Case A/C render upright. So `None`
    /// here means "not set on the cs axis", which the renderer paints non-bold.
    #[test]
    fn complex_script_bold_is_independent_of_non_cs_bold() {
        let body = body_from(
            r#"<w:p><w:r>
                <w:rPr><w:rtl/><w:cs/><w:b/><w:szCs w:val="24"/></w:rPr>
                <w:t>28-02-2026</w:t>
            </w:r></w:p>"#,
        );
        let para = body
            .iter()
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
        // `w:b` sets the non-CS bold…
        assert!(run.bold, "w:b sets non-CS bold");
        // …and `w:bCs` is absent, so the parser leaves the CS bold axis None.
        // The renderer resolves an absent bCs as OFF (boldCs ?? false), an
        // independent toggle per the #937 adjudication; that lives in
        // line-layout.ts / renderer.ts.
        assert_eq!(
            run.bold_cs, None,
            "absent w:bCs stays None at the parser level"
        );
        assert_eq!(
            run.italic_cs, None,
            "absent w:iCs stays None at the parser level"
        );
    }

    /// An explicit `w:bCs` / `w:iCs` is surfaced on its own axis (and honors the
    /// `w:val="0"` off form, §17.3.2.22), independent of `w:b`/`w:i`.
    #[test]
    fn complex_script_bold_italic_surface_when_present() {
        let body = body_from(
            r#"<w:p><w:r>
                <w:rPr><w:rtl/><w:bCs/><w:iCs w:val="0"/></w:rPr>
                <w:t>عربي</w:t>
            </w:r></w:p>"#,
        );
        let para = body
            .iter()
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
        assert_eq!(run.bold_cs, Some(true), "w:bCs sets the CS bold axis");
        assert_eq!(
            run.italic_cs,
            Some(false),
            "w:iCs val=0 turns CS italic off"
        );
    }
}

#[cfg(test)]
mod footnote_tests {
    use super::*;
    use crate::xml_util::W_NS;

    fn first_para(body_inner: &str) -> crate::types::DocParagraph {
        first_para_with(body_inner, "", "")
    }

    /// Like `first_para`, but with a custom styles.xml / numbering.xml (empty = none),
    /// so style inheritance and numbering resolution can be exercised end-to-end.
    fn first_para_with(
        body_inner: &str,
        styles_xml: &str,
        numbering_xml: &str,
    ) -> crate::types::DocParagraph {
        let xml = format!(
            r#"<w:document xmlns:w="{ns}"><w:body>{inner}</w:body></w:document>"#,
            ns = W_NS,
            inner = body_inner,
        );
        let doc = XmlDoc::parse(&xml).unwrap();
        let body_node = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let mut style_map = StyleMap::parse(styles_xml);
        let mut num_map = if numbering_xml.is_empty() {
            NumberingMap::default()
        } else {
            NumberingMap::parse(numbering_xml, &HashMap::new())
        };
        // Mirror production `parse`: §17.9.23 backlinks resolve after both parts.
        style_map.resolve_numbering_level_backlinks(&num_map);
        let elems = parse_body_elements(
            body_node,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        for e in elems {
            if let BodyElement::Paragraph(p) = e {
                return *p;
            }
        }
        panic!("no paragraph parsed");
    }

    fn first_para_with_table_style(
        body_inner: &str,
        styles_xml: &str,
        numbering_xml: &str,
        table_style_id: &str,
    ) -> crate::types::DocParagraph {
        let xml = format!(
            r#"<w:document xmlns:w="{ns}"><w:body>{inner}</w:body></w:document>"#,
            ns = W_NS,
            inner = body_inner,
        );
        let doc = XmlDoc::parse(&xml).unwrap();
        let paragraph_node = doc
            .root_element()
            .descendants()
            .find(|node| node.tag_name().name() == "p")
            .unwrap();
        let mut style_map = StyleMap::parse(styles_xml);
        let mut num_map = NumberingMap::parse(numbering_xml, &HashMap::new());
        style_map.resolve_numbering_level_backlinks(&num_map);
        parse_paragraph(
            paragraph_node,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            Some(table_style_id),
            &mut FieldState::default(),
        )
    }

    /// Like `first_para_with`, but returns EVERY body paragraph (in order) so a
    /// numbering SEQUENCE across several paragraphs can be exercised end-to-end
    /// (the running counter lives in `NumberingMap`, so a single-paragraph helper
    /// cannot observe how level advances/resets compose).
    fn paras_with(
        body_inner: &str,
        styles_xml: &str,
        numbering_xml: &str,
    ) -> Vec<crate::types::DocParagraph> {
        let xml = format!(
            r#"<w:document xmlns:w="{ns}"><w:body>{inner}</w:body></w:document>"#,
            ns = W_NS,
            inner = body_inner,
        );
        let doc = XmlDoc::parse(&xml).unwrap();
        let body_node = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let mut style_map = StyleMap::parse(styles_xml);
        let mut num_map = if numbering_xml.is_empty() {
            NumberingMap::default()
        } else {
            NumberingMap::parse(numbering_xml, &HashMap::new())
        };
        // Mirror production `parse`: §17.9.23 backlinks resolve after both parts.
        style_map.resolve_numbering_level_backlinks(&num_map);
        parse_body_elements(
            body_node,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .into_iter()
        .filter_map(|e| match e {
            BodyElement::Paragraph(p) => Some(*p),
            _ => None,
        })
        .collect()
    }

    /// ECMA-376 §17.9.2/§17.9.22/§17.9.11 — MULTILEVEL heading numbering resolved
    /// PURELY through the paragraph-style chain, the way real templates (e.g. the
    /// MSR journal template, sample-13) author it: the heading paragraphs carry
    /// ONLY `<w:pStyle>` (no direct `<w:numPr>`), each heading style's `pPr/numPr`
    /// supplies `<w:ilvl>` + `<w:numId>` (Heading3 inherits the numId from its
    /// `basedOn` Heading2), and the shared abstractNum composes cross-level markers
    /// with `%1.%2`. The running counter must therefore: (a) pick up the ilvl from
    /// the STYLE (not default to 0 for a paragraph that lacks a direct numPr),
    /// (b) NOT advance the level-0 counter when a level-1 heading appears, and
    /// (c) reset the deeper counter when the parent advances. A regression here
    /// renders the classic "1 / 1.1 / 1.2 / 2 / 2.1" outline as a flat "1 / 2 / 3
    /// / 4 / 5".
    #[test]
    fn multilevel_headings_via_pstyle_chain_resolve_hierarchically() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="6"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="H2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="6"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="H3"><w:name w:val="heading 3"/><w:basedOn w:val="H2"/><w:pPr><w:numPr><w:ilvl w:val="2"/></w:numPr></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="20">
                <w:multiLevelType w:val="multilevel"/>
                <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H1"/><w:lvlText w:val="%1."/></w:lvl>
                <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H2"/><w:lvlText w:val="%1.%2"/></w:lvl>
                <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H3"/><w:lvlText w:val="%1.%2.%3"/></w:lvl>
              </w:abstractNum>
              <w:num w:numId="6"><w:abstractNumId w:val="20"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        // Sequence: H1, H2, H2, H3, H1, H2 — the canonical outline the user reported.
        let body = r#"
            <w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>B</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>C</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H3"/></w:pPr><w:r><w:t>D</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>E</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>F</w:t></w:r></w:p>"#;
        let paras = paras_with(body, &styles, &numbering);
        let markers: Vec<(u32, &str)> = paras
            .iter()
            .map(|p| {
                let n = p.numbering.as_ref().expect("heading is numbered");
                (n.level, n.text.as_str())
            })
            .collect();
        assert_eq!(
            markers,
            vec![
                (0, "1."),
                (1, "1.1"),
                (1, "1.2"),
                (2, "1.2.1"),
                (0, "2."),
                (1, "2.1"),
            ],
            "multilevel headings authored via the pStyle chain must resolve \
             hierarchically, not flatten to 1/2/3/4/5/6"
        );
    }

    /// ECMA-376 §17.3.1.19 — `numId=0` explicitly removes numbering, so the paragraph
    /// is not a list item and drops the indent it would otherwise inherit from a
    /// numbered-heading style's basedOn chain (List Paragraph, ind left=720). Word
    /// centres such a de-listed heading at the bare column like a plain paragraph
    /// (sample-12 "1. Introduction" — a Heading1 whose numbering is cancelled — sits at
    /// its column centre, not shifted right by the 36pt list indent). A DIRECT indent
    /// still wins.
    #[test]
    fn numid_zero_drops_inherited_list_indent() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="ListParagraph"/><w:pPr><w:numPr><w:numId w:val="4"/></w:numPr><w:jc w:val="center"/></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="21"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="21"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );

        // De-listed heading (sample-12 shape): Heading1 + numPr numId=0, no direct ind.
        let delisted = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>1. Introduction</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert_eq!(
            delisted.indent_left, 0.0,
            "numId=0 must drop the inherited List Paragraph indent"
        );

        // Control A — a numbered Heading1 (no numId override) IS a list item: it keeps
        // the numbering level's indent (720 twips = 36 pt).
        let numbered = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert!(
            (numbered.indent_left - 36.0).abs() < 0.01,
            "a numbered heading keeps the 36pt list indent, got {}",
            numbered.indent_left
        );

        // Control B — numId=0 BUT a DIRECT indent is present: the direct indent wins.
        let direct = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:left="240"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert!(
            (direct.indent_left - 12.0).abs() < 0.01,
            "a direct indent (240 twips = 12 pt) survives numId=0, got {}",
            direct.indent_left
        );

        // Control C — the de-list drop is SYMMETRIC: an inherited END (right) indent is
        // dropped too, so an RTL list item de-lists consistently. List Paragraph here
        // carries both a left and a right indent; the de-listed heading drops both.
        let styles_lr = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720" w:right="480"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="ListParagraph"/><w:pPr><w:numPr><w:numId w:val="4"/></w:numPr></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let delisted_lr = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles_lr,
            &numbering,
        );
        assert_eq!(
            delisted_lr.indent_left, 0.0,
            "de-list drops the inherited left indent"
        );
        assert_eq!(
            delisted_lr.indent_right, 0.0,
            "de-list drops the inherited right indent too (symmetric)"
        );

        // Control D — a DIRECT hanging indent survives de-list (the direct ind is
        // authoritative): no direct left ⇒ left 0; hanging 120 twips ⇒ first-line −6pt.
        let hanging = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:hanging="120"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert_eq!(hanging.indent_left, 0.0, "no direct left ⇒ 0 on de-list");
        assert!(
            (hanging.indent_first + 6.0).abs() < 0.01,
            "a direct hanging (120 twips) survives as a −6pt first-line indent, got {}",
            hanging.indent_first
        );
    }

    /// ECMA-376 §17.7.2 — paragraph-style properties are retained when the
    /// style also associates a numbering definition. A level's generic `pPr`
    /// supplies missing axes; it does not replace a style-authored hanging band.
    #[test]
    fn numbered_para_style_ind_overrides_numbering_level_per_attribute() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="BulletStyle">
                <w:name w:val="Bullet Style"/>
                <w:basedOn w:val="Normal"/>
                <w:pPr>
                  <w:numPr><w:numId w:val="4"/></w:numPr>
                  <w:ind w:left="408" w:hanging="204"/>
                </w:pPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="21">
                <w:lvl w:ilvl="0">
                  <w:start w:val="1"/>
                  <w:numFmt w:val="bullet"/>
                  <w:lvlText w:val="•"/>
                  <w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr>
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="21"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );

        let paragraph = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="BulletStyle"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );

        assert!(
            (paragraph.indent_left - 20.4).abs() < 0.01,
            "style left=408 twips must survive the level default, got {}",
            paragraph.indent_left
        );
        assert!(
            (paragraph.indent_first + 10.2).abs() < 0.01,
            "style hanging=204 twips must survive the level default, got {}",
            paragraph.indent_first
        );
    }

    /// `word-list-style-indent-scope`: the indents of the nearest style with a
    /// `w:numPr` and of the styles based on it beat those of the level, the
    /// indents of its ancestors do not, each axis by itself, and `numId` 0 drops
    /// them. Body and text box.
    #[test]
    fn only_the_style_that_states_the_list_and_its_descendants_keep_their_indents() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:docDefaults><w:pPrDefault><w:pPr><w:ind w:right="60"/></w:pPr></w:pPrDefault></w:docDefaults>
              <w:style w:type="paragraph" w:default="1" w:styleId="Base">
                <w:pPr><w:ind w:left="100" w:right="200" w:firstLine="720"/></w:pPr>
              </w:style>
              <w:style w:type="paragraph" w:styleId="List"><w:basedOn w:val="Base"/>
                <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Left"><w:basedOn w:val="Base"/>
                <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:ind w:left="400"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="LeftChild"><w:basedOn w:val="Left"/>
                <w:pPr><w:ind w:firstLine="40"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="LeftLevel"><w:basedOn w:val="Left"/>
                <w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="LeftAgain"><w:basedOn w:val="Left"/>
                <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Off"><w:basedOn w:val="LeftChild"/>
                <w:pPr><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:left="500"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="OffChild"><w:basedOn w:val="Off"/>
                <w:pPr><w:ind w:firstLine="80"/></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}"><w:abstractNum w:abstractNumId="1">
              <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/>
                <w:pPr><w:ind w:left="600" w:hanging="300"/></w:pPr></w:lvl>
              <w:lvl w:ilvl="1"><w:numFmt w:val="decimal"/><w:lvlText w:val="%2"/>
                <w:pPr><w:ind w:left="900" w:hanging="200"/></w:pPr></w:lvl>
            </w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>"#,
            ns = W_NS
        );
        // Left, first line and right in twips; no level states a right indent.
        for (ppr, expected) in [
            (r#"<w:pStyle w:val="List"/>"#, (600.0, -300.0, 200.0)),
            (r#"<w:pStyle w:val="Left"/>"#, (400.0, -300.0, 200.0)),
            (r#"<w:pStyle w:val="LeftChild"/>"#, (400.0, 40.0, 200.0)),
            (r#"<w:pStyle w:val="LeftLevel"/>"#, (900.0, -200.0, 200.0)),
            (r#"<w:pStyle w:val="LeftAgain"/>"#, (600.0, -300.0, 200.0)),
            (
                r#"<w:pStyle w:val="List"/><w:ind w:firstLine="0"/>"#,
                (600.0, 0.0, 200.0),
            ),
            (
                r#"<w:pStyle w:val="LeftChild"/><w:numPr><w:ilvl w:val="1"/></w:numPr>"#,
                (900.0, -200.0, 200.0),
            ),
            // Numbering switched off, by the style and by the paragraph.
            (r#"<w:pStyle w:val="Off"/>"#, (500.0, 0.0, 0.0)),
            (r#"<w:pStyle w:val="OffChild"/>"#, (500.0, 80.0, 0.0)),
            (
                r#"<w:pStyle w:val="OffChild"/><w:ind w:left="70"/>"#,
                (70.0, 80.0, 0.0),
            ),
            (
                r#"<w:pStyle w:val="OffChild"/><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:right="90"/>"#,
                (0.0, 0.0, 90.0),
            ),
            (
                r#"<w:numPr><w:numId w:val="0"/></w:numPr>"#,
                (0.0, 0.0, 0.0),
            ),
        ] {
            let body = format!("<w:p><w:pPr>{ppr}</w:pPr><w:r><w:t>x</w:t></w:r></w:p>");
            let paragraph = first_para_with(&body, &styles, &numbering);
            let xml = body.replacen("<w:p>", &format!(r#"<w:p xmlns:w="{W_NS}">"#), 1);
            let mut num_map = NumberingMap::parse(&numbering, &HashMap::new());
            let boxed = super::extract_simple_paragraph_text(
                &StyleMap::parse(&styles),
                &mut num_map,
                roxmltree::Document::parse(&xml).unwrap().root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .unwrap();
            for (left, first, right) in [
                (
                    paragraph.indent_left,
                    paragraph.indent_first,
                    paragraph.indent_right,
                ),
                (boxed.indent_left, boxed.indent_first, boxed.indent_right),
            ] {
                assert_eq!((left * 20.0, first * 20.0, right * 20.0), expected, "{ppr}");
            }
        }
    }

    /// ECMA-376 §17.7.2: when `numPr` is direct formatting, the numbering
    /// definition and its associated paragraph properties are applied in the
    /// final direct-formatting layer. Its level indent therefore overrides
    /// paragraph-style, table-style, and document-default indents independently
    /// for every authored axis (§17.9.22).
    #[test]
    fn direct_numbering_level_indents_override_lower_style_layers() {
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="21">
                <w:lvl w:ilvl="0">
                  <w:start w:val="1"/>
                  <w:numFmt w:val="bullet"/>
                  <w:lvlText w:val="•"/>
                  <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="21"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        let direct_numbering = r#"<w:p><w:pPr>
          <w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr>
          <w:pBdr>
            <w:top w:val="single" w:sz="4" w:space="1"/>
            <w:left w:val="single" w:sz="4" w:space="4"/>
            <w:bottom w:val="single" w:sz="4" w:space="1"/>
            <w:right w:val="single" w:sz="4" w:space="4"/>
          </w:pBdr>
          <w:ind w:leftChars="0"/>
        </w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#;
        let assert_level_indent = |paragraph: crate::types::DocParagraph, layer: &str| {
            assert!(
                (paragraph.indent_left - 36.0).abs() < 0.01,
                "direct numbering level left must override {layer}, got {}",
                paragraph.indent_left,
            );
            assert!(
                (paragraph.indent_first + 18.0).abs() < 0.01,
                "direct numbering level hanging must override {layer}, got {}",
                paragraph.indent_first,
            );
        };

        let paragraph_style = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                <w:name w:val="Normal"/>
                <w:pPr><w:ind w:left="840" w:hanging="204"/></w:pPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let bordered = first_para_with(direct_numbering, &paragraph_style, &numbering);
        assert!(
            bordered.borders.is_some(),
            "the direct paragraph border must survive the numbering cascade",
        );
        assert_level_indent(bordered, "paragraph style");

        let document_defaults = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:docDefaults><w:pPrDefault><w:pPr>
                <w:ind w:left="100" w:hanging="200"/>
              </w:pPr></w:pPrDefault></w:docDefaults>
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                <w:name w:val="Normal"/>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        assert_level_indent(
            first_para_with(direct_numbering, &document_defaults, &numbering),
            "document defaults",
        );

        let table_style = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                <w:name w:val="Normal"/>
              </w:style>
              <w:style w:type="table" w:styleId="Box">
                <w:name w:val="Box"/>
                <w:pPr><w:ind w:left="100" w:hanging="200"/></w:pPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        assert_level_indent(
            first_para_with_table_style(direct_numbering, &table_style, &numbering, "Box"),
            "table style",
        );
    }

    /// ECMA-376 §17.7.2 (property precedence) — a paragraph's own DIRECT `w:ind`
    /// overrides the numbering level's `w:ind`. Direct formatting is more specific
    /// than the paragraph style and numbering definition. The merge is
    /// per-attribute: a direct `w:left` that omits `w:hanging` keeps the level's
    /// hanging. sample-15's REFERENCES list proves it — numbering level
    /// `ind left=720 hanging=360`, but each item carries a direct `<w:ind w:left="360"/>`;
    /// Word renders the body at 18 pt (360 twips) with the "[1]" marker at the
    /// column margin (direct left wins; the level's hanging survives).
    #[test]
    fn numbered_para_direct_ind_overrides_numbering_level() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="21"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="[%1]"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="21"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );

        // A direct left=360 (18 pt) on a numbered item overrides the level's
        // left=720 (36 pt); the level's hanging=360 (first-line −18 pt) survives
        // because the direct ind omits it.
        let direct = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr><w:ind w:left="360"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert!(
            (direct.indent_left - 18.0).abs() < 0.01,
            "a direct left (360 twips = 18 pt) overrides the level's 36 pt, got {}",
            direct.indent_left
        );
        assert!(
            (direct.indent_first + 18.0).abs() < 0.01,
            "the level's hanging (−18 pt) survives when the direct ind omits it, got {}",
            direct.indent_first
        );

        // Control — no direct ind: the level's indent applies unchanged.
        let level_only = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert!(
            (level_only.indent_left - 36.0).abs() < 0.01,
            "no direct ind ⇒ the level's 36 pt applies, got {}",
            level_only.indent_left
        );
        assert!(
            (level_only.indent_first + 18.0).abs() < 0.01,
            "no direct ind ⇒ the level's −18 pt hanging applies, got {}",
            level_only.indent_first
        );

        // Control — a direct hanging overrides the level's hanging too (the merge
        // is per-attribute, not all-or-nothing on the whole `w:ind`).
        let direct_hang = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr><w:ind w:left="360" w:hanging="240"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert!(
            (direct_hang.indent_left - 18.0).abs() < 0.01,
            "direct left wins, got {}",
            direct_hang.indent_left
        );
        assert!(
            (direct_hang.indent_first + 12.0).abs() < 0.01,
            "a direct hanging (240 twips → −12 pt) overrides the level's −18, got {}",
            direct_hang.indent_first
        );
    }

    /// §17.3.1.15, §17.3.1.20: an outline level, of a style or of the
    /// paragraph, does not keep the paragraph with the next one.
    #[test]
    fn outline_level_does_not_imply_keep_next() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:keepNext/><w:outlineLvl w:val="1"/></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let keep_next = |ppr: &str| {
            let para = first_para_with(
                &format!(r#"<w:p><w:pPr>{ppr}</w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#),
                &styles,
                "",
            );
            (para.outline_level.is_some(), para.keep_next)
        };
        assert_eq!(keep_next(r#"<w:pStyle w:val="Heading1"/>"#), (true, false));
        assert_eq!(keep_next(r#"<w:outlineLvl w:val="2"/>"#), (true, false));
        assert_eq!(keep_next(r#"<w:pStyle w:val="Heading2"/>"#), (true, true));
    }

    /// A `w:br` that stands directly in the paragraph breaks the line.
    #[test]
    fn line_break_outside_a_run_breaks_the_line() {
        for attributes in ["", r#" w:type="textWrapping""#] {
            let para = first_para_with(
                &format!(
                    "<w:p><w:r><w:t>a</w:t></w:r><w:br{attributes}/><w:r><w:t>b</w:t></w:r></w:p>"
                ),
                "",
                "",
            );
            assert!(
                matches!(
                    para.runs.as_slice(),
                    [
                        DocRun::Text(_),
                        DocRun::Break {
                            break_type: BreakType::Line,
                            ..
                        },
                        DocRun::Text(_)
                    ]
                ),
                "{attributes}: {:?}",
                para.runs
            );
        }
    }

    /// §17.3.1.12: a numbering level without `w:ind` gives its paragraphs no
    /// indent, whatever its depth, and leaves that of the paragraph style.
    #[test]
    fn numbering_level_without_ind_adds_no_indent() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/><w:pPr><w:ind w:left="400" w:hanging="200"/></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="21"><w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%3."/><w:pPr><w:jc w:val="left"/></w:pPr></w:lvl></w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="21"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        let numbered = |style: &str| {
            let para = first_para_with(
                &format!(
                    r#"<w:p><w:pPr>{style}<w:numPr><w:ilvl w:val="2"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#
                ),
                &styles,
                &numbering,
            );
            (para.indent_left, para.indent_first)
        };
        assert_eq!(numbered(""), (0.0, 0.0));
        assert_eq!(numbered(r#"<w:pStyle w:val="Clause"/>"#), (20.0, -10.0));
    }

    /// ECMA-376 §17.3.1.12 — a numbering level's first-line indent keeps its SIGN:
    /// `w:firstLine` is a POSITIVE (additional) first-line indent, `w:hanging` a
    /// NEGATIVE one. A level authored with `w:firstLine` must yield a positive
    /// paragraph `indent_first`. Regression guard: the level's first-line magnitude
    /// was stored unsigned (`tab`) and always negated at use-site (`-l.tab`), which
    /// turned a `firstLine` level into a hanging one.
    #[test]
    fn numbering_level_firstline_keeps_positive_sign() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
            </w:styles>"#,
            ns = W_NS
        );

        // numId 4 → a level with a POSITIVE first-line indent (w:firstLine, not w:hanging).
        let numbering_first = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="30"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:firstLine="360"/></w:pPr></w:lvl></w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="30"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        let first = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering_first,
        );
        assert!(
            (first.indent_left - 36.0).abs() < 0.01,
            "level left=720 ⇒ 36 pt, got {}",
            first.indent_left
        );
        assert!(
            (first.indent_first - 18.0).abs() < 0.01,
            "a level w:firstLine=360 is a POSITIVE first-line indent (+18 pt), got {}",
            first.indent_first
        );

        // Control — a level authored with w:hanging stays NEGATIVE (−18 pt).
        let numbering_hang = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="30"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="30"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        let hang = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering_hang,
        );
        assert!(
            (hang.indent_first + 18.0).abs() < 0.01,
            "a level w:hanging=360 is a NEGATIVE first-line indent (−18 pt), got {}",
            hang.indent_first
        );

        // A direct firstLine on the numbered paragraph still overrides the level's
        // first-line indent, keeping its own positive sign (per-attribute merge).
        let direct_first = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr><w:ind w:firstLine="240"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering_hang,
        );
        assert!(
            (direct_first.indent_first - 12.0).abs() < 0.01,
            "a direct firstLine (240 twips → +12 pt) overrides the level's −18, got {}",
            direct_first.indent_first
        );
    }

    /// ECMA-376 §17.11.14 — a body `<w:footnoteReference>` becomes a TextRun
    /// tagged with `note_ref { kind:"footnote", id }`; its authored §17.3.2.42
    /// superscript is retained.
    #[test]
    fn footnote_reference_is_tagged_as_note_ref() {
        let p = first_para(
            r#"<w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>
                 <w:footnoteReference w:id="3"/></w:r></w:p>"#,
        );
        let run = p
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t),
                _ => None,
            })
            .expect("text run");
        let nr = run.note_ref.as_ref().expect("note_ref set");
        assert_eq!(nr.kind, "footnote");
        assert_eq!(nr.id, "3");
        // Model value is "super" (the styles.rs mapping of w:vertAlign
        // val="superscript"), NOT the raw XML token — the renderer raises
        // the baseline only for "super".
        assert_eq!(run.vert_align.as_deref(), Some("super"));
    }

    /// §17.11.14/.7 reference marks and §17.11.13/.6 placeholders take their
    /// run's effective §17.3.2.42 vertical alignment (direct §17.3.2.28 rPr or
    /// a character style); the parser synthesizes no superscript. Office
    /// evidence covers only an unstyled footnoteReference control.
    #[test]
    fn note_reference_marks_keep_effective_vertical_alignment() {
        let styles = format!(
            r#"<w:styles xmlns:w="{W_NS}"><w:style w:type="character" w:styleId="Ref"><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style></w:styles>"#
        );
        // Body marks carry `w:id`; the in-note placeholders are empty elements.
        for mark in [
            r#"<w:footnoteReference w:id="1"/>"#,
            r#"<w:endnoteReference w:id="1"/>"#,
            "<w:footnoteRef/>",
            "<w:endnoteRef/>",
        ] {
            for (r_pr, expected) in [
                ("", None),
                (r#"<w:rPr><w:rStyle w:val="Ref"/></w:rPr>"#, Some("super")),
            ] {
                let p = first_para_with(
                    &format!(r#"<w:p><w:r>{r_pr}{mark}</w:r></w:p>"#),
                    &styles,
                    "",
                );
                let run = p
                    .runs
                    .iter()
                    .find_map(|r| match r {
                        DocRun::Text(t) if t.note_ref.is_some() => Some(t),
                        _ => None,
                    })
                    .expect("note reference run");
                assert_eq!(run.vert_align.as_deref(), expected, "{mark} {r_pr}");
            }
        }
    }

    /// ECMA-376 §17.11.13 — the in-note `<w:footnoteRef>` placeholder is tagged
    /// with an empty id (the renderer substitutes the enclosing note's number).
    #[test]
    fn footnote_ref_placeholder_has_empty_id() {
        let p = first_para(r#"<w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> body</w:t></w:r></w:p>"#);
        let nr = p
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => t.note_ref.clone(),
                _ => None,
            })
            .expect("note_ref set");
        assert_eq!(nr.kind, "footnote");
        assert_eq!(nr.id, "");
    }

    /// ECMA-376 §17.11.7 — endnote references carry kind "endnote".
    #[test]
    fn endnote_reference_kind_is_endnote() {
        let p = first_para(r#"<w:p><w:r><w:endnoteReference w:id="2"/></w:r></w:p>"#);
        let nr = p
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => t.note_ref.clone(),
                _ => None,
            })
            .expect("note_ref set");
        assert_eq!(nr.kind, "endnote");
        assert_eq!(nr.id, "2");
    }

    #[test]
    fn custom_note_reference_preserves_suppression_without_consuming_its_authored_mark() {
        for tag in ["footnoteReference", "endnoteReference"] {
            for (value, expected) in [("1", true), ("true", true), ("0", false)] {
                let p = first_para(&format!(
                    r#"<w:p><w:r><w:{tag} w:id="7" w:customMarkFollows="{value}"/><w:t>*</w:t></w:r></w:p>"#
                ));
                let texts: Vec<_> = p
                    .runs
                    .iter()
                    .filter_map(|r| match r {
                        DocRun::Text(t) => Some(t),
                        _ => None,
                    })
                    .collect();
                assert_eq!(
                    texts[0].note_ref.as_ref().unwrap().custom_mark_follows,
                    expected
                );
                assert_eq!(texts[1].text, "*");
                assert!(texts[1].note_ref.is_none());
            }
        }
    }

    /// ECMA-376 §17.3.1.32 — w:snapToGrid val=0 surfaces as Some(false) so the
    /// renderer can opt the paragraph out of the docGrid.
    #[test]
    fn snap_to_grid_off_is_surfaced() {
        let p = first_para(
            r#"<w:p><w:pPr><w:snapToGrid w:val="0"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(p.snap_to_grid, Some(false));
    }

    #[test]
    fn snap_to_grid_absent_is_none() {
        let p = first_para(r#"<w:p><w:r><w:t>x</w:t></w:r></w:p>"#);
        assert_eq!(p.snap_to_grid, None);
    }

    /// ECMA-376 §17.3.1.1 — explicit false preserves the authored right indent
    /// even when a document grid is active.
    #[test]
    fn adjust_right_ind_off_is_surfaced() {
        let p = first_para(
            r#"<w:p><w:pPr><w:adjustRightInd w:val="0"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert!(!p.adjust_right_ind);
    }

    /// ECMA-376 §17.3.1.1 — omission resolves through the style hierarchy and
    /// ultimately defaults to true.
    #[test]
    fn adjust_right_ind_absent_defaults_true() {
        let p = first_para(r#"<w:p><w:r><w:t>x</w:t></w:r></w:p>"#);
        assert!(p.adjust_right_ind);
    }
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

/// Strict-conformance (ISO/IEC 29500 Strict) fixtures. These mirror ordinary
/// paragraph/run/hyperlink/math tests but declare the WordprocessingML,
/// relationships and math namespaces under the `http://purl.oclc.org/ooxml/...`
/// URIs that Office emits when a document is saved in Strict mode. They assert
/// the parser produces the SAME model it does for the Transitional equivalents —
/// proving `ooxml_common::ns` accepts both conformance classes.
///
/// The URIs are declared verbatim from the ECMA-376 5th edition Strict XML
/// Schema `targetNamespace` values. End-to-end validation against real
/// Office-authored Strict `.docx` files belongs to the QA11 public-conformance
/// corpus track; these synthetic fixtures cover the parser namespace matching.
#[cfg(test)]
mod strict_namespace_tests {
    use super::*;

    const W_STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    const R_STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const M_STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/math";

    fn text_runs(p: &DocParagraph) -> Vec<&TextRun> {
        p.runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.as_ref()),
                _ => None,
            })
            .collect()
    }

    /// Parse a `<w:p>` declared under the Strict w / r / m namespaces.
    fn parse_strict_p(inner: &str, rels: &HashMap<String, String>) -> DocParagraph {
        let xml = format!(
            r#"<w:p xmlns:w="{W_STRICT}" xmlns:r="{R_STRICT}" xmlns:m="{M_STRICT}">{inner}</w:p>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let mut field = FieldState::default();
        parse_paragraph(
            doc.root_element(),
            &style_map,
            &mut num_map,
            &media,
            &ChartMap::default(),
            rels,
            &theme,
            None,
            &mut field,
        )
    }

    // A Strict paragraph's run text and bold/italic direct formatting resolve
    // exactly as in a Transitional paragraph (element matching via `is_w_ns`,
    // attribute reads via `attr_w`).
    #[test]
    fn strict_run_bold_italic_text() {
        let p = parse_strict_p(
            r#"<w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>Hello Strict</w:t></w:r>"#,
            &HashMap::new(),
        );
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1, "one text run expected");
        assert_eq!(runs[0].text, "Hello Strict");
        assert!(runs[0].bold, "Strict <w:b/> ⇒ bold");
        assert!(runs[0].italic, "Strict <w:i/> ⇒ italic");
    }

    // A Strict `<w:hyperlink r:id>` resolves its URL through the relationships
    // map — exercising the Strict relationships namespace on the `r:id`
    // attribute (`attr_ns`).
    #[test]
    fn strict_hyperlink_rid_resolves() {
        let mut rels = HashMap::new();
        rels.insert("rId1".to_string(), "https://example.com/".to_string());
        let p = parse_strict_p(
            r#"<w:hyperlink r:id="rId1"><w:r><w:t>link</w:t></w:r></w:hyperlink>"#,
            &rels,
        );
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].text, "link");
        assert_eq!(
            runs[0].hyperlink.as_deref(),
            Some("https://example.com/"),
            "Strict r:id must resolve via relationships"
        );
        assert_eq!(
            runs[0].hyperlink_anchor, None,
            "an r:id-only link has no internal anchor"
        );
    }

    // ECMA-376 §17.16.23 — an anchor-only `<w:hyperlink w:anchor>` (internal
    // cross-reference / bookmark jump, no r:id) records the bookmark name in
    // `hyperlink_anchor` and leaves the external `hyperlink` URL unset.
    #[test]
    fn hyperlink_anchor_only_captured() {
        let p = parse_strict_p(
            r#"<w:hyperlink w:anchor="_Bookmark1"><w:r><w:t>jump</w:t></w:r></w:hyperlink>"#,
            &HashMap::new(),
        );
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].text, "jump");
        assert!(runs[0].is_link, "an anchor-only link is still a link");
        assert_eq!(
            runs[0].hyperlink, None,
            "anchor-only link carries no external URL"
        );
        assert_eq!(
            runs[0].hyperlink_anchor.as_deref(),
            Some("_Bookmark1"),
            "w:anchor must be captured as the internal target"
        );
    }

    // When a `<w:hyperlink>` carries BOTH r:id and w:anchor, the external URL
    // wins for `hyperlink` while the anchor is still recorded independently.
    #[test]
    fn hyperlink_rid_and_anchor_both_recorded() {
        let mut rels = HashMap::new();
        rels.insert("rId1".to_string(), "https://example.com/".to_string());
        let p = parse_strict_p(
            r#"<w:hyperlink r:id="rId1" w:anchor="_Bookmark1"><w:r><w:t>both</w:t></w:r></w:hyperlink>"#,
            &rels,
        );
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1);
        assert_eq!(
            runs[0].hyperlink.as_deref(),
            Some("https://example.com/"),
            "r:id (external) still wins for the URL"
        );
        assert_eq!(
            runs[0].hyperlink_anchor.as_deref(),
            Some("_Bookmark1"),
            "the anchor is recorded even when r:id is present"
        );
    }

    // A Strict display-math paragraph's per-instance justification (`m:jc`)
    // reaches the Math run — exercising the Strict math namespace on `m:val`.
    #[test]
    fn strict_omathpara_jc_reaches_run() {
        let p = parse_strict_p(
            r#"<m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>
               <m:oMath><m:r><m:t>α</m:t></m:r></m:oMath></m:oMathPara>"#,
            &HashMap::new(),
        );
        let jc = p.runs.iter().find_map(|r| match r {
            DocRun::Math { jc, .. } => Some(jc.clone()),
            _ => None,
        });
        assert_eq!(
            jc,
            Some(Some("left".to_string())),
            "Strict m:jc/@m:val must reach the Math run"
        );
    }
}

// ===== ECMA-376 §17.9.23: <w:lvl><w:pStyle> paragraph-style ↔ level association =====
//
// End-to-end (zip → parse_from_bytes) tests for the lvl/pStyle BACKLINK: an
// abstractNum level names a paragraph style, and paragraphs of that style must
// use THAT level — even when the style's own numPr carries no <w:ilvl> (the
// authoring Word's "Define Multilevel List → Link level to style" UI emits,
// e.g. sample-28's KPMGHeading1/2/3 → abstractNum 67 levels 0/1/2).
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

#[cfg(test)]
mod hyperlink_content_tests {
    use super::*;
    use crate::xml_util::W_NS;

    fn parse_p(inner: &str) -> DocParagraph {
        let xml = format!(r#"<w:p xmlns:w="{W_NS}">{inner}</w:p>"#);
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

    fn texts(paragraph: &DocParagraph) -> Vec<(String, bool, Option<String>, Option<String>)> {
        paragraph
            .runs
            .iter()
            .enumerate()
            .filter_map(|(index, run)| match run {
                DocRun::Text(text) => Some((
                    text.text.clone(),
                    text.is_link,
                    text.hyperlink_anchor.clone(),
                    paragraph
                        .run_revisions
                        .get(index)
                        .cloned()
                        .flatten()
                        .map(|revision| revision.kind),
                )),
                _ => None,
            })
            .collect()
    }

    // EG_PContent inside §17.16.22: tracked changes, smart tags and fields in
    // a hyperlink keep their runs, their revisions and the link target.
    #[test]
    fn hyperlink_keeps_nested_revisions_and_wrappers() {
        let paragraph = parse_p(
            r#"<w:hyperlink w:anchor="target"><w:ins w:id="1" w:author="A"><w:r><w:t>INSERTED</w:t></w:r></w:ins><w:r><w:t>KEPT</w:t></w:r><w:del w:id="2" w:author="A"><w:r><w:delText>GONE</w:delText></w:r></w:del><w:smartTag w:uri="u" w:element="e"><w:r><w:t>TAG</w:t></w:r></w:smartTag></w:hyperlink><w:r><w:t>PLAIN</w:t></w:r>"#,
        );
        let link = Some("target".to_string());
        assert_eq!(
            texts(&paragraph),
            vec![
                (
                    "INSERTED".into(),
                    true,
                    link.clone(),
                    Some("insertion".into())
                ),
                ("KEPT".into(), true, link.clone(), None),
                ("GONE".into(), true, link.clone(), Some("deletion".into())),
                ("TAG".into(), true, link.clone(), None),
                ("PLAIN".into(), false, None, None),
            ]
        );
    }

    #[test]
    fn hyperlink_keeps_simple_and_complex_field_results_linked() {
        let paragraph = parse_p(
            r#"<w:hyperlink w:anchor="target">
                <w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>
                <w:r><w:fldChar w:fldCharType="begin"/><w:instrText>NUMPAGES</w:instrText>
                    <w:fldChar w:fldCharType="separate"/><w:t>2</w:t><w:fldChar w:fldCharType="end"/></w:r>
            </w:hyperlink>"#,
        );
        let [DocRun::Field(page), DocRun::Field(num_pages)] = paragraph.runs.as_slice() else {
            panic!("expected two field results, got {:?}", paragraph.runs);
        };
        for (field, fallback) in [(page, "1"), (num_pages, "2")] {
            assert_eq!(field.fallback_text, fallback);
            let wire = serde_json::to_value(field).unwrap();
            assert_eq!(wire["hyperlinkAnchor"], "target");
        }
    }

    #[test]
    fn hyperlink_child_does_not_merge_across_bookmark_targets() {
        let paragraph = parse_p(
            r#"<w:hyperlink w:anchor="first"><w:r><w:t>left</w:t></w:r></w:hyperlink>
            <w:hyperlink w:anchor="second"><w:smartTag w:uri="u" w:element="e">
                <w:r><w:noBreakHyphen/><w:t>right</w:t></w:r>
            </w:smartTag></w:hyperlink>"#,
        );
        assert_eq!(
            texts(&paragraph),
            vec![
                ("left".into(), true, Some("first".into()), None),
                ("-right".into(), true, Some("second".into()), None),
            ]
        );
    }

    // §17.5.1.3 inline customXml wraps paragraph content transparently.
    #[test]
    fn inline_custom_xml_keeps_its_runs() {
        let paragraph = parse_p(
            r#"<w:customXml w:element="e"><w:customXmlPr/><w:r><w:t>INNER</w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t>NEW</w:t></w:r></w:ins></w:customXml><w:r><w:t>AFTER</w:t></w:r>"#,
        );
        assert_eq!(
            texts(&paragraph),
            vec![
                ("INNER".into(), false, None, None),
                ("NEW".into(), false, None, Some("insertion".into())),
                ("AFTER".into(), false, None, None),
            ]
        );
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
