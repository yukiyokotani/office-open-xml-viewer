//! Typed projection of already-resolved binary DOC paragraph properties.
//!
//! Runs, paragraph-mark formatting, numbering activation and source identity
//! remain owned by their acquisition layers; this module projects layout facts.

use super::{FrameGap, Properties, ShadingFill};
use docx_model::{
    DocParagraph, LineSpacing, ParagraphBorders, ParagraphTypographyBordersWire,
    ParagraphTypographyWire,
};

impl Properties {
    pub(in crate::doc) fn direct_paragraph(&self) -> DocParagraph {
        let [left, right] = self.logical_indents();
        let first = self
            .protected_list_indent
            .map_or(self.first, |(_, first)| first);
        let line_value = match self.line.1 {
            "auto" => f64::from(self.line.0) / 240.0,
            _ => f64::from(self.line.0) / 20.0,
        };
        let bidi = self.flags.get("bidi").copied();
        let borders = self.direct_borders(bidi == Some(true));
        let paragraph_typography_acquisition = self.direct_border_typography(bidi == Some(true));

        DocParagraph {
            origin: None,
            paragraph_id: None,
            alignment: self.normalized_model_alignment().to_string(),
            indent_left: f64::from(left) / 20.0,
            indent_right: f64::from(right) / 20.0,
            indent_first: f64::from(first) / 20.0,
            space_before: f64::from(self.before) / 20.0,
            space_after: f64::from(self.after) / 20.0,
            // MS-DOC 2.6.2 sprmPFDyaBeforeAuto/AfterAuto: effective true
            // supersedes stored PDya when automatic spacing is supported.
            // These are fully resolved style/PAPX/piece facts, not authored
            // presence: retain false too, including a direct inherited-true
            // clear. The immutable shared adapter owns the existing HTML
            // margin policy and the document's Copts fixed-spacing setting.
            before_autospacing: Some(self.before_auto),
            after_autospacing: Some(self.after_auto),
            // docx_model LineSpacing.explicit marks spacing authored on the
            // paragraph or a named style; DOC has no docDefaults layer, so an
            // unauthored MS-DOC default (single) is the model's absent value,
            // exactly as the DOCX parser represents a paragraph with no
            // w:spacing/@w:line anywhere in its cascade.
            line_spacing: self.line_authored.then(|| LineSpacing {
                value: line_value,
                rule: self.line.1.to_string(),
                explicit: true,
            }),
            numbering: None,
            no_hanging_indent_tab: false,
            // DOC paragraphs leave ECMA-376 topLinePunct off, as before it
            // was read for DOCX.
            top_line_punct: false,
            top_line_punct_source_excluded: false,
            justified_compression: false,
            line_extra_above: false,
            indents_from_floats: false,
            tab_stops: self.tabs.direct(),
            runs: Vec::new(),
            run_revisions: Vec::new(),
            complex_field_boundaries: Vec::new(),
            bookmarks: Vec::new(),
            bookmarks_before: Vec::new(),
            comment_marks: Vec::new(),
            shading: match &self.shading {
                Some(ShadingFill::Rgb(fill) | ShadingFill::OverAuto(fill)) => Some(fill.clone()),
                Some(ShadingFill::None) | None => None,
            },
            page_break_before: self.flag("pageBreakBefore", false),
            contextual_spacing: self.contextual_spacing,
            keep_next: self.flag("keepNext", false),
            keep_lines: self.flag("keepLines", false),
            mark_vanish: false,
            mark_spec_vanish: false,
            measured_text: false,
            break_line_spaces: false,
            heading_parts: None,
            widow_control: self.flag("widowControl", true),
            overflow_punct: self.flag("overflowPunct", true),
            adjust_right_ind: self.flag("adjustRightInd", true),
            // [MS-DOC] §2.6.2 sprmPFAutoSpaceDE/DN default to enabled.
            // The shared DOCX model represents that default by absence and
            // retains only an explicit disable for ECMA-376 autoSpaceDE/DN.
            auto_space_de: self.flags.get("autoSpaceDE").copied().filter(|v| !v),
            word_wrap: self.flags.get("wordWrap").copied().filter(|v| !v),
            // [MS-DOC] §2.6.2 sprmPFKinsoku (0x2433) has the same
            // semantics as ECMA-376 §17.3.1.16. Preserve the resolved off
            // value; absence retains the shared model's enabled default.
            kinsoku: self.flags.get("kinsoku").copied().filter(|v| !v),
            ends_at_hard_break: None,
            continues_paragraph: None,
            auto_space_dn: self.flags.get("autoSpaceDN").copied().filter(|v| !v),
            borders,
            style_id: None,
            default_font_size: None,
            default_font_family: None,
            default_font_family_east_asia: None,
            paragraph_mark_font_facts: None,
            paragraph_mark_color: None,
            outline_level: None,
            bidi,
            snap_to_grid: self.flags.get("snapToGrid").copied(),
            frame_pr: None,
            paragraph_typography_acquisition,
        }
    }

    /// MS-DOC 2.6.2 sprmPIstd: an istd of 1..=9 also specifies outline level
    /// istd - 1, and sprmPOutLvl MUST then be ignored. Otherwise sprmPOutLvl
    /// 0..=8 is the outline level and 9 (the default) is body text. This is
    /// ECMA-376 17.3.1.20 outlineLvl, where 9 likewise means body text.
    pub(in crate::doc) fn direct_outline_level(&self, istd: usize) -> Option<u32> {
        if (1..=9).contains(&istd) {
            return Some(istd as u32 - 1);
        }
        self.outline_level.filter(|level| *level < 9).map(u32::from)
    }

    /// Resolved paragraph frame, or the reason it stays fail-closed.
    pub(in crate::doc) fn direct_frame(&self) -> Result<Option<docx_model::FramePr>, FrameGap> {
        self.frame.direct()
    }

    fn flag(&self, name: &str, default: bool) -> bool {
        self.flags.get(name).copied().unwrap_or(default)
    }

    fn direct_borders(&self, bidi: bool) -> Option<ParagraphBorders> {
        let [top, logical_left, bottom, logical_right, between] = &self.borders;
        let (left, right) = if bidi {
            (logical_right, logical_left)
        } else {
            (logical_left, logical_right)
        };
        let borders = ParagraphBorders {
            top: top.as_ref().map(|edge| edge.direct_edge()),
            bottom: bottom.as_ref().map(|edge| edge.direct_edge()),
            left: left.as_ref().map(|edge| edge.direct_edge()),
            right: right.as_ref().map(|edge| edge.direct_edge()),
            between: between.as_ref().map(|edge| edge.direct_edge()),
        };
        (borders.top.is_some()
            || borders.bottom.is_some()
            || borders.left.is_some()
            || borders.right.is_some()
            || borders.between.is_some())
        .then_some(borders)
    }

    fn direct_border_typography(&self, bidi: bool) -> Option<ParagraphTypographyWire> {
        let [top, logical_left, bottom, logical_right, between] = &self.borders;
        let (left, right) = if bidi {
            (logical_right, logical_left)
        } else {
            (logical_left, logical_right)
        };
        let borders = ParagraphTypographyBordersWire {
            top: top.as_ref().map(|edge| edge.direct_typography()),
            right: right.as_ref().map(|edge| edge.direct_typography()),
            bottom: bottom.as_ref().map(|edge| edge.direct_typography()),
            left: left.as_ref().map(|edge| edge.direct_typography()),
            between: between.as_ref().map(|edge| edge.direct_typography()),
            bar: None,
        };
        (borders.top.is_some()
            || borders.right.is_some()
            || borders.bottom.is_some()
            || borders.left.is_some()
            || borders.between.is_some())
        .then_some(ParagraphTypographyWire { borders })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn projected(properties: &Properties) -> serde_json::Value {
        serde_json::to_value(properties.direct_paragraph()).unwrap()
    }

    #[test]
    fn east_asian_auto_spacing_retains_independent_explicit_disables() {
        let mut properties = Properties::default();
        assert_eq!(properties.direct_paragraph().auto_space_de, None);
        assert_eq!(properties.direct_paragraph().auto_space_dn, None);
        properties.apply(0x2437, &[0]).unwrap();
        assert_eq!(properties.direct_paragraph().auto_space_de, Some(false));
        assert_eq!(properties.direct_paragraph().auto_space_dn, None);
        properties.apply(0x2438, &[0]).unwrap();
        properties.apply(0x2437, &[1]).unwrap();
        assert_eq!(properties.direct_paragraph().auto_space_de, None);
        assert_eq!(properties.direct_paragraph().auto_space_dn, Some(false));
    }

    #[test]
    fn line_spacing_is_absent_until_a_style_or_direct_prl_authors_it() {
        let unauthored = Properties::default().direct_paragraph();
        assert!(unauthored.line_spacing.is_none());
        // An explicitly authored single spacing stays distinct from the
        // default: the docx_model marks it explicit.
        let mut single = Properties::default();
        assert!(single.apply(0x6412, &[240, 0, 1, 0]).unwrap());
        let spacing = single.direct_paragraph().line_spacing.unwrap();
        assert_eq!(
            (spacing.value, spacing.rule.as_str(), spacing.explicit),
            (1.0, "auto", true)
        );
        let mut exact = Properties::default();
        assert!(exact
            .apply(
                0x6412,
                &(-300i16)
                    .to_le_bytes()
                    .iter()
                    .chain(&[0, 0])
                    .copied()
                    .collect::<Vec<_>>()
            )
            .unwrap());
        let spacing = exact.direct_paragraph().line_spacing.unwrap();
        assert_eq!((spacing.value, spacing.rule.as_str()), (15.0, "exact"));
    }

    #[test]
    fn ignored_ptistdinfo_has_no_direct_model_effect() {
        let baseline = Properties::default();
        let baseline_direct = serde_json::to_value(baseline.direct_paragraph()).unwrap();
        for fill in [0x00, 0x55, 0xff] {
            let mut properties = baseline.clone();
            let mut operand = vec![16];
            operand.extend([fill; 16]);
            assert!(properties.apply(0xc66c, &operand).unwrap());
            assert_eq!(
                serde_json::to_value(properties.direct_paragraph()).unwrap(),
                baseline_direct
            );
        }
    }

    #[test]
    fn paragraph_revision_session_id_has_no_direct_model_effect() {
        let baseline = Properties::default();
        let baseline_direct = serde_json::to_value(baseline.direct_paragraph()).unwrap();
        for value in [0, 0x7856_3412, u32::MAX] {
            let mut properties = baseline.clone();
            assert!(properties.apply(0x6467, &value.to_le_bytes()).unwrap());
            assert_eq!(
                serde_json::to_value(properties.direct_paragraph()).unwrap(),
                baseline_direct
            );
        }
    }

    #[test]
    fn full_resolved_property_projection() {
        let mut properties = Properties::default();
        for (code, operand) in [
            (0x2405, vec![1]),
            (0x2406, vec![1]),
            (0x2407, vec![1]),
            (0x2431, vec![0]),
            (0x2435, vec![0]),
            (0x2441, vec![1]),
            (0x2447, vec![0]),
            (0x2448, vec![0]),
            (0xa413, 240u16.to_le_bytes().to_vec()),
            (0xa414, 480u16.to_le_bytes().to_vec()),
            (
                0x6412,
                [(-360i16).to_le_bytes(), 0u16.to_le_bytes()].concat(),
            ),
            (0x840f, 720i16.to_le_bytes().to_vec()),
            (0x840e, 360i16.to_le_bytes().to_vec()),
            (0x8411, (-240i16).to_le_bytes().to_vec()),
            (0x2403, vec![0]),
            (0xc60d, vec![5, 0, 1, 0xd0, 2, 9]),
            (0x6424, vec![8, 3, 2, 0]),
            (0x6425, vec![16, 1, 6, 0]),
            (0x6427, vec![24, 7, 1, 0]),
            (0x6428, vec![8, 6, 0, 0]),
        ] {
            assert!(properties.apply(code, &operand).unwrap());
        }
        let value = projected(&properties);
        // sprmPJc80 0 (left) is the logical start: right in a bidi paragraph.
        assert_eq!(value["alignment"], "right");
        assert_eq!(value["bidi"], true);
        // Physical indents: sprmPDxaLeft80 is the right side under bidi.
        assert_eq!(value["indentLeft"], 18.0);
        assert_eq!(value["indentRight"], 36.0);
        assert_eq!(value["indentFirst"], -12.0);
        assert_eq!(value["spaceBefore"], 12.0);
        assert_eq!(value["spaceAfter"], 24.0);
        assert_eq!(
            value["lineSpacing"],
            serde_json::json!({"value": 18.0, "rule": "exact", "explicit": true})
        );
        assert_eq!(
            value["tabStops"],
            serde_json::json!([{"pos": 36.0, "alignment": "center", "leader": "dot"}])
        );
        for (key, expected) in [
            ("pageBreakBefore", true),
            ("keepNext", true),
            ("keepLines", true),
            ("widowControl", false),
            ("overflowPunct", false),
            ("adjustRightInd", false),
            ("snapToGrid", false),
        ] {
            assert_eq!(value[key], expected, "{key}");
        }
        assert_eq!(
            value["borders"],
            serde_json::json!({
                "top": {"style": "double", "color": "0000ff", "width": 1.0, "space": 0.0},
                "left": {"style": "dashed", "color": "000000", "width": 3.0, "space": 0.0},
                "right": {"style": "single", "color": "ff0000", "width": 2.0, "space": 0.0},
                "between": {"style": "dotted", "color": null, "width": 1.0, "space": 0.0}
            })
        );
    }

    #[test]
    fn defaults_and_line_rule_units() {
        let default = projected(&Properties::default());
        assert_eq!(
            default,
            serde_json::json!({
                "alignment": "left", "indentLeft": 0.0, "indentRight": 0.0, "indentFirst": 0.0,
                "spaceBefore": 0.0, "spaceAfter": 0.0, "lineSpacing": null, "numbering": null,
                "beforeAutospacing": false, "afterAutospacing": false,
                "tabStops": [], "runs": [], "widowControl": true, "overflowPunct": true,
                "snapToGrid": true
            })
        );
        for ((line, multiple), expected) in [
            (
                (360i16, 1u16),
                serde_json::json!({"value": 1.5, "rule": "auto", "explicit": true}),
            ),
            (
                (360, 0),
                serde_json::json!({"value": 18.0, "rule": "atLeast", "explicit": true}),
            ),
            (
                (-360, 0),
                serde_json::json!({"value": 18.0, "rule": "exact", "explicit": true}),
            ),
        ] {
            let mut properties = Properties::default();
            properties
                .apply(
                    0x6412,
                    &[line.to_le_bytes(), multiple.to_le_bytes()].concat(),
                )
                .unwrap();
            assert_eq!(projected(&properties)["lineSpacing"], expected);
        }
    }

    #[test]
    fn model_limits_for_extended_spacing_indent_and_alignment_are_explicit() {
        let mut properties = Properties::default();
        for (code, operand) in [
            (0x4458, 120i16.to_le_bytes().to_vec()),
            (0x4459, (-20i16).to_le_bytes().to_vec()),
            (0x4455, 120u16.to_le_bytes().to_vec()),
            (0x4456, 240u16.to_le_bytes().to_vec()),
            (0x4457, 360u16.to_le_bytes().to_vec()),
            (0x4439, 2u16.to_le_bytes().to_vec()),
        ] {
            assert!(properties.apply(code, &operand).unwrap());
        }
        // DOC policy: line-unit spacing, character-unit indents,
        // and textAlignment remain outside this direct projection's admitted
        // behavior. Keep that scope explicit even when the shared DOCX model
        // acquires fields for some of these facts.
        assert_eq!(projected(&properties), projected(&Properties::default()));

        // sprmPJc (logical): 6 is reserved and keeps the default.
        for (alignment, expected) in [
            "left",
            "center",
            "right",
            "justify",
            "distribute",
            "mediumKashida",
            "left",
            "highKashida",
            "lowKashida",
            "thaiDistribute",
        ]
        .into_iter()
        .enumerate()
        {
            let mut properties = Properties::default();
            assert!(properties.apply(0x2461, &[alignment as u8]).unwrap());
            assert_eq!(projected(&properties)["alignment"], expected, "{alignment}");
        }
        // sprmPJc80 (physical): left and right swap in a bidi paragraph.
        for (alignment, ltr, rtl) in [
            (0, "left", "right"),
            (1, "center", "center"),
            (2, "right", "left"),
            (3, "justify", "justify"),
            (4, "mediumKashida", "mediumKashida"),
            (5, "highKashida", "highKashida"),
        ] {
            let mut properties = Properties::default();
            assert!(properties.apply(0x2403, &[alignment]).unwrap());
            assert_eq!(projected(&properties)["alignment"], ltr, "{alignment}");
            assert!(properties.apply(0x2441, &[1]).unwrap());
            assert_eq!(projected(&properties)["alignment"], rtl, "{alignment}");
        }
    }

    #[test]
    #[allow(clippy::field_reassign_with_default)]
    fn protected_negative_list_indent_has_existing_adapter_precedence() {
        let mut properties = Properties::default();
        properties.ilfo = -1;
        properties.first = 120;
        properties.protected_list_indent = Some((720, -360));
        let direct = properties.direct_paragraph();
        assert_eq!(direct.indent_left, 36.0);
        assert_eq!(direct.indent_first, -18.0);
    }

    #[test]
    fn border_binary_boundaries() {
        for (operand, edge, raw) in [
            (
                vec![8, 0xAB, 0xCD, 0xEF, 0, 255, 1, 31, 0],
                serde_json::json!({"style": "single", "color": "abcdef", "width": 31.875, "space": 31.0}),
                "single",
            ),
            (
                vec![8, 0, 0, 0, 0xff, 255, 1, 31, 0],
                serde_json::json!({"style": "single", "color": null, "width": 31.875, "space": 31.0}),
                "single",
            ),
            (
                vec![8, 0, 0, 0, 0, 8, 0, 0, 0],
                serde_json::json!({"style": "none", "color": null, "width": 0.0, "space": 0.0}),
                "none",
            ),
            (
                vec![8, 255, 255, 255, 255, 255, 255, 255, 255],
                serde_json::json!({"style": "none", "color": null, "width": 0.0, "space": 0.0}),
                "nil",
            ),
        ] {
            let mut properties = Properties::default();
            assert!(properties.apply(0xc64e, &operand).unwrap());
            let value = projected(&properties);
            assert_eq!(value["borders"], serde_json::json!({ "top": edge }));
            assert_eq!(
                value["__paragraphTypographyAcquisition"]["borders"]["top"]["val"]["raw"],
                raw
            );
        }
    }

    #[test]
    fn every_valid_tab_alignment_and_leader() {
        let alignments = [0u8, 1, 2, 3, 4, 6];
        let leaders = [0u8, 1, 2, 3, 4, 5, 7];
        let descriptors: Vec<_> = alignments
            .into_iter()
            .flat_map(|alignment| {
                leaders
                    .into_iter()
                    .map(move |leader| alignment | (leader << 3))
            })
            .collect();
        let positions: Vec<i16> = (0..descriptors.len())
            .map(|index| -1_000 + index as i16 * 40)
            .collect();
        let mut operand = vec![0, 0, descriptors.len() as u8];
        for position in &positions {
            operand.extend(position.to_le_bytes());
        }
        operand.extend(&descriptors);
        operand[0] = (operand.len() - 1) as u8;

        let mut properties = Properties::default();
        assert!(properties.apply(0xc60d, &operand).unwrap());
        let expected: Vec<_> = descriptors
            .iter()
            .zip(&positions)
            .map(|(descriptor, position)| {
                let alignment = ["left", "center", "right", "decimal", "bar", "", "num"]
                    [usize::from(descriptor & 7)];
                let leader = if alignment == "bar" {
                    "none"
                } else {
                    [
                        "none",
                        "dot",
                        "hyphen",
                        "underscore",
                        "underscore",
                        "middleDot",
                        "",
                        "none",
                    ][usize::from(descriptor >> 3)]
                };
                (
                    f64::from(*position) / 20.0,
                    alignment.to_owned(),
                    leader.to_owned(),
                )
            })
            .collect();
        let actual: Vec<_> = properties
            .direct_paragraph()
            .tab_stops
            .into_iter()
            .map(|tab| (tab.pos, tab.alignment, tab.leader))
            .collect();
        assert_eq!(actual, expected);
    }

    #[test]
    fn old_and_modern_border_sides_and_bidi_swaps() {
        for bidi in [false, true] {
            for side in 0u16..5 {
                for modern in [false, true] {
                    let mut properties = Properties::default();
                    if bidi {
                        assert!(properties.apply(0x2441, &[1]).unwrap());
                    }
                    let (code, operand) = if modern {
                        (0xc64e + side, vec![8, 0x12, 0x34, 0x56, 0, 255, 1, 0x7f, 0])
                    } else {
                        (0x6424 + side, vec![255, 1, 6, 0x7f])
                    };
                    assert!(properties.apply(code, &operand).unwrap());
                    let physical = if bidi {
                        ["top", "right", "bottom", "left", "between"]
                    } else {
                        ["top", "left", "bottom", "right", "between"]
                    }[usize::from(side)];
                    let color = if modern { "123456" } else { "ff0000" };
                    let value = projected(&properties);
                    assert_eq!(
                        value["borders"],
                        serde_json::json!({
                            physical: {"style": "single", "color": color, "width": 31.875, "space": 31.0}
                        }),
                        "bidi {bidi}, side {side}, modern {modern}"
                    );
                }
            }
        }
    }

    #[test]
    fn resolved_kinsoku_projects_only_a_disabled_value() {
        let encode =
            |properties: &Properties| serde_json::to_value(properties.direct_paragraph()).unwrap();
        let mut properties = Properties::default();
        assert!(encode(&properties).get("kinsoku").is_none());
        properties.apply(0x2433, &[0]).unwrap();
        assert_eq!(encode(&properties)["kinsoku"], false);
        properties.apply(0x2433, &[1]).unwrap();
        assert!(encode(&properties).get("kinsoku").is_none());
    }

    #[test]
    fn contextual_spacing_outline_level_and_shading_project_documented_semantics() {
        let mut properties = Properties::default();
        assert!(properties.apply(0x246d, &[1]).unwrap());
        assert!(properties.apply(0x2640, &[3]).unwrap());
        let mut shd = vec![10, 0, 0, 0, 0xff, 0xdd, 0xdd, 0xdd, 0];
        shd.extend(0u16.to_le_bytes());
        assert!(properties.apply(0xc64d, &shd).unwrap());
        let paragraph = properties.direct_paragraph();
        assert!(paragraph.contextual_spacing);
        assert_eq!(paragraph.shading.as_deref(), Some("dddddd"));
        // sprmPOutLvl applies to non-heading istds; 9 is body text.
        assert_eq!(properties.direct_outline_level(0), Some(3));
        assert_eq!(properties.direct_outline_level(15), Some(3));
        // An istd of 1..=9 specifies the level and sprmPOutLvl is ignored.
        assert_eq!(properties.direct_outline_level(1), Some(0));
        assert_eq!(properties.direct_outline_level(9), Some(8));
        assert!(properties.apply(0x2640, &[9]).unwrap());
        assert_eq!(properties.direct_outline_level(0), None);
        assert_eq!(Properties::default().direct_outline_level(20), None);
        assert!(Properties::default().apply(0x2640, &[10]).is_err());
        assert!(Properties::default().apply(0x246d, &[2]).is_err());

        // A later Shd80 replaces the modern value; automatic background and
        // ShdNil both mean no shading.
        assert!(properties.apply(0x442d, &0x0200u16.to_le_bytes()).unwrap());
        assert_eq!(
            properties.direct_paragraph().shading.as_deref(),
            Some("c0c0c0")
        );
        assert!(properties.apply(0x442d, &[0xff, 0xff]).unwrap());
        assert_eq!(properties.direct_paragraph().shading, None);
        // pct15 over white blends to one fill; a stripe pattern does not.
        assert!(properties.apply(0x442d, &0x9900u16.to_le_bytes()).unwrap());
        assert_eq!(
            properties.direct_paragraph().shading.as_deref(),
            Some("d9d9d9")
        );
        assert!(!properties.apply(0x442d, &0x3900u16.to_le_bytes()).unwrap());
    }

    #[test]
    fn bar_borders_have_no_effect_but_are_validated() {
        let baseline = serde_json::to_value(Properties::default().direct_paragraph()).unwrap();
        let mut properties = Properties::default();
        assert!(properties.apply(0x6629, &[0xff; 4]).unwrap());
        assert!(properties.apply(0x6629, &[8, 1, 2, 0]).unwrap());
        assert!(properties
            .apply(0xc653, &[8, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff])
            .unwrap());
        assert!(properties
            .apply(0xc653, &[8, 0, 0, 0, 0, 8, 1, 0, 0])
            .unwrap());
        assert_eq!(
            serde_json::to_value(properties.direct_paragraph()).unwrap(),
            baseline
        );
        assert!(Properties::default()
            .apply(0xc653, &[7, 0, 0, 0, 0, 8, 1, 0, 0])
            .is_err());
        assert!(Properties::default().apply(0x6629, &[8, 1, 17, 0]).is_err());
    }

    #[test]
    fn resolved_frame_properties_reach_the_paragraph_frame() {
        let mut properties = Properties::default();
        for (code, operand) in [
            (0x261b, vec![0x60]),
            (0x2423, vec![2]),
            (0x8418, (-8i16).to_le_bytes().to_vec()),
            (0x8419, 223i16.to_le_bytes().to_vec()),
            (0x842f, 180u16.to_le_bytes().to_vec()),
        ] {
            assert!(properties.apply(code, &operand).unwrap());
        }
        let frame = properties.direct_frame().unwrap().unwrap();
        assert_eq!(
            (frame.h_anchor.as_str(), frame.v_anchor.as_str()),
            ("margin", "text")
        );
        assert_eq!(
            (frame.x_align.as_deref(), frame.y),
            (Some("right"), Some(11.1))
        );
        assert_eq!((frame.wrap.as_str(), frame.h_space), ("around", 9.0));
        assert!(Properties::default().direct_frame().unwrap().is_none());
    }
}
