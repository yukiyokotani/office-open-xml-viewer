//! Shared string table (ECMA-376 §18.4) and the rich-text item (`si`) grammar.

use crate::color::parse_color;
use crate::package::XlsxZip;
use crate::styles;
use crate::styles::parse_st_on_off;
use crate::types::*;
use ooxml_common::depth::parse_guarded;
use ooxml_common::ns::is_x_ns;
use ooxml_common::retained_package::read_zip_string;

/// Read + parse `xl/sharedStrings.xml` (§18.4.9) into the dedup'd string table.
///
/// Returns the strings plus an optional **part-tagged degradation error** (#773).
/// The two failure modes are treated differently, on purpose:
///
///  - **Missing part** (`read_zip_string` fails): NOT an error. A workbook with no
///    string cells legitimately ships no `sharedStrings.xml`, so an absent part is
///    the normal empty-table case — `(Vec::new(), None)`.
///  - **Present but corrupt** (`parse_guarded` fails on a part that IS in the zip):
///    a real degradation. Before #773 this returned an empty table silently, so
///    EVERY string cell across ALL sheets rendered blank with no indication why.
///    Now it returns `(Vec::new(), Some("xl/sharedStrings.xml: <detail>"))` so the
///    caller can surface a workbook-level `parse_error`. We still return the empty
///    table (not an `Err`) so the workbook keeps opening and every sheet renders
///    its non-string content — partial degradation, just no longer silent.
pub(crate) fn read_shared_strings(
    archive: &mut XlsxZip,
    theme_colors: &[String],
) -> (Vec<SharedString>, Option<String>) {
    let Ok(xml) = read_zip_string(archive, "xl/sharedStrings.xml") else {
        // Absent part ⇒ legitimately empty table, not a degradation.
        return (Vec::new(), None);
    };
    let doc = match parse_guarded(&xml) {
        Ok(doc) => doc,
        Err(e) => {
            // Present but unparseable ⇒ surface it so the blank string cells aren't
            // a silent mystery; keep the workbook openable with an empty table.
            return (Vec::new(), Some(format!("xl/sharedStrings.xml: {e}")));
        }
    };
    let mut strings = Vec::new();
    for si in doc.descendants() {
        if si.tag_name().name() == "si" && is_x_ns(si.tag_name().namespace()) {
            strings.push(parse_si_node(&si, theme_colors));
        }
    }
    (strings, None)
}

/// Parse a `<si>` (shared) or `<is>` (inline) node into a SharedString.
/// The node may contain direct `<t>` text (plain) and/or multiple `<r>`
/// runs with per-run `<rPr>` font properties.
pub(crate) fn parse_si_node(node: &roxmltree::Node, theme_colors: &[String]) -> SharedString {
    let mut text = String::new();
    let mut runs: Vec<Run> = Vec::new();
    let mut has_runs = false;
    // ECMA-376 §18.4.6 `<rPh>` phonetic runs (furigana) and §18.4.3
    // `<phoneticPr>` display properties. Accumulated alongside the base text so
    // a String Item's reading rides with the string without polluting `text`.
    let mut phonetic_runs: Vec<PhoneticRun> = Vec::new();
    let mut phonetic_pr: Option<PhoneticProperties> = None;
    for child in node.children() {
        if !child.is_element() {
            continue;
        }
        match child.tag_name().name() {
            "t" if is_x_ns(child.tag_name().namespace()) => {
                if let Some(s) = child.text() {
                    text.push_str(s);
                }
            }
            "rPh" if is_x_ns(child.tag_name().namespace()) => {
                // §18.4.6: sb/eb are zero-based base-text character offsets
                // (sb < eb). The hint text sits in the child <t>.
                let sb: u32 = child
                    .attribute("sb")
                    .and_then(|s| s.parse().ok())
                    .unwrap_or(0);
                let eb: u32 = child
                    .attribute("eb")
                    .and_then(|s| s.parse().ok())
                    .unwrap_or(0);
                let mut rph_text = String::new();
                for rc in child.children() {
                    if rc.tag_name().name() == "t" {
                        if let Some(s) = rc.text() {
                            rph_text.push_str(s);
                        }
                    }
                }
                phonetic_runs.push(PhoneticRun {
                    sb,
                    eb,
                    text: rph_text,
                });
            }
            "phoneticPr" if is_x_ns(child.tag_name().namespace()) => {
                // §18.4.3: fontId required (0-based into styles fonts); type
                // defaults to fullwidthKatakana, alignment to left. We carry
                // the raw enum strings; the renderer applies the defaults.
                let font_id: u32 = child
                    .attribute("fontId")
                    .and_then(|s| s.parse().ok())
                    .unwrap_or(0);
                phonetic_pr = Some(PhoneticProperties {
                    font_id,
                    r#type: child.attribute("type").map(|s| s.to_string()),
                    alignment: child.attribute("alignment").map(|s| s.to_string()),
                });
            }
            "r" if is_x_ns(child.tag_name().namespace()) => {
                has_runs = true;
                let mut run_text = String::new();
                let mut run_font: Option<RunFont> = None;
                for rc in child.children() {
                    match rc.tag_name().name() {
                        "t" => {
                            if let Some(s) = rc.text() {
                                run_text.push_str(s);
                            }
                        }
                        "rPr" => {
                            let mut f = RunFont::default();
                            for rp in rc.children() {
                                match rp.tag_name().name() {
                                    "b" => f.bold = parse_st_on_off(&rp),
                                    "i" => f.italic = parse_st_on_off(&rp),
                                    "u" => {
                                        // ECMA-376 §18.4.13 ST_UnderlineValues:
                                        // single (default) | double | singleAccounting |
                                        // doubleAccounting | none.
                                        let v = rp.attribute("val").unwrap_or("single");
                                        if v != "none" {
                                            f.underline = true;
                                            if v != "single" {
                                                f.underline_style = Some(v.to_string());
                                            }
                                        }
                                    }
                                    "strike" => f.strike = parse_st_on_off(&rp),
                                    "vertAlign" => {
                                        // ECMA-376 §18.4.6 ST_VerticalAlignRun.
                                        if let Some(v) = rp.attribute("val") {
                                            if v != "baseline" {
                                                f.vert_align = Some(v.to_string());
                                            }
                                        }
                                    }
                                    "sz" => {
                                        f.size = rp.attribute("val").and_then(|s| s.parse().ok());
                                    }
                                    "color" => {
                                        f.color = parse_color(&rp, theme_colors);
                                        f.authored_color = Some(styles::authored_color_key(&rp));
                                    }
                                    "rFont" | "name" => {
                                        f.name = rp.attribute("val").map(|s| s.to_string());
                                    }
                                    // Parsed as on a style font (styles.rs).
                                    "charset" => {
                                        f.charset =
                                            rp.attribute("val").and_then(|v| v.parse::<u8>().ok());
                                    }
                                    "family" => {
                                        f.family =
                                            rp.attribute("val").and_then(|v| v.parse::<u8>().ok());
                                    }
                                    _ => {}
                                }
                            }
                            run_font = Some(f);
                        }
                        _ => {}
                    }
                }
                text.push_str(&run_text);
                runs.push(Run {
                    text: run_text,
                    font: run_font,
                });
            }
            _ => {}
        }
    }
    SharedString {
        text,
        runs: if has_runs { Some(runs) } else { None },
        phonetic_runs,
        phonetic_pr,
    }
}
/// Mark each rich-text run whose `<rPr>` color is confirmed to be authored
/// exactly like the Normal style font's color (`RunFont::normal_color`).
/// Measured in Excel: such a run takes a table style's font color, while a
/// run with any other authored color, or none (automatic), keeps it. Only a
/// confirmed match is marked: when the Normal style cannot be resolved
/// (`normal` is `None`) nothing is, so runs keep their own colors. Runs
/// without `<rPr>` are the cell's font and follow the cell's classification.
pub(crate) fn mark_run_colors(runs: Option<&mut [Run]>, normal: Option<&Option<String>>) {
    let (Some(runs), Some(normal)) = (runs, normal) else {
        return;
    };
    for font in runs.iter_mut().filter_map(|run| run.font.as_mut()) {
        // Only an authored `<color>` can confirm the match: a run without one
        // is automatic, measured against a `theme="1"` Normal; the boundary
        // where Normal also lacks `<color>` is not measured and keeps the
        // run's own (automatic) color.
        font.normal_color = font.authored_color.is_some() && &font.authored_color == normal;
    }
}

/// `mark_run_colors` for the inline rich text of worksheet rows, applied on
/// every path that hands rows to a renderer (materialized sheets and cursor
/// row batches). Shared-string runs are marked once when the table is read.
pub(crate) fn mark_rows_run_colors(rows: &mut [Row], normal: Option<&Option<String>>) {
    for cell in rows.iter_mut().flat_map(|row| row.cells.iter_mut()) {
        if let CellValue::Text { runs, .. } = &mut cell.value {
            mark_run_colors(runs.as_deref_mut(), normal);
        }
    }
}

#[cfg(test)]
mod phonetic_tests {
    use super::*;
    use crate::styles;
    use crate::worksheet::parse_worksheet;

    const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// Rich-text runs are marked `normal_color` exactly when their `<rPr>`
    /// carries a `<color>` authored like the Normal style font's (typed
    /// comparison). Runs without `<rPr>`, without `<color>` (even when Normal
    /// has none), or with another color, and every run when Normal cannot be
    /// resolved, stay unmarked and keep their own color.
    #[test]
    fn rich_runs_mark_only_colors_authored_like_normal() {
        let styles = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts><font><color theme="1"/></font></fonts><cellStyleXfs><xf fontId="0"/></cellStyleXfs><cellStyles><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#;
        let normal = styles::normal_font_color_key(&roxmltree::Document::parse(styles).unwrap());
        let xml = format!(
            r#"<si xmlns="{ns}"><r><t>a</t></r><r><rPr><color theme="1"/></rPr><t>b</t></r><r><rPr><color theme="01"/></rPr><t>c</t></r><r><rPr><sz val="11"/></rPr><t>d</t></r><r><rPr><color rgb="FF000000"/></rPr><t>e</t></r></si>"#,
            ns = NS,
        );
        let doc = roxmltree::Document::parse(&xml).expect("parse");
        let mut ss = parse_si_node(&doc.root_element(), &[]);
        mark_run_colors(ss.runs.as_deref_mut(), normal.as_ref());
        let marked: Vec<Option<bool>> = ss
            .runs
            .unwrap()
            .iter()
            .map(|run| run.font.as_ref().map(|font| font.normal_color))
            .collect();
        assert_eq!(
            marked,
            [None, Some(true), Some(true), Some(false), Some(false)]
        );

        // Without a resolvable Normal style no run is marked.
        let mut ss = parse_si_node(&doc.root_element(), &[]);
        mark_run_colors(ss.runs.as_deref_mut(), None);
        assert!(ss
            .runs
            .unwrap()
            .iter()
            .all(|run| run.font.as_ref().is_none_or(|f| !f.normal_color)));

        // Normal without <color>: a run without <color> is not confirmed.
        let bare = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts><font><sz val="11"/></font></fonts><cellStyleXfs><xf fontId="0"/></cellStyleXfs><cellStyles><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#;
        let bare_normal = styles::normal_font_color_key(&roxmltree::Document::parse(bare).unwrap());
        let mut ss = parse_si_node(&doc.root_element(), &[]);
        mark_run_colors(ss.runs.as_deref_mut(), bare_normal.as_ref());
        assert!(ss
            .runs
            .unwrap()
            .iter()
            .all(|run| run.font.as_ref().is_none_or(|f| !f.normal_color)));
    }

    /// A run's `<rPr>` records its face's `<family>` and `<charset>` like a
    /// style font, for shared and inline strings alike (one parser).
    #[test]
    fn parse_si_node_keeps_run_font_family_and_charset() {
        let xml = format!(
            r#"<si xmlns="{ns}"><r><rPr><rFont val="Courier New"/><family val="3"/><charset val="134"/></rPr><t>x</t></r></si>"#,
            ns = NS,
        );
        let doc = roxmltree::Document::parse(&xml).expect("parse");
        let ss = parse_si_node(&doc.root_element(), &[]);
        let font = ss.runs.unwrap()[0].font.clone().unwrap();
        assert_eq!((font.family, font.charset), (Some(3), Some(134)));
    }

    /// ECMA-376 §18.4.6 / §18.4.3: a `<si>` with `<rPh>` runs and a
    /// `<phoneticPr>` must parse the furigana runs (sb/eb + hint text) and the
    /// display properties, while `text` stays the base string only.
    #[test]
    fn parse_si_node_reads_rph_and_phonetic_pr() {
        let xml = format!(
            r#"<si xmlns="{ns}"><t>課長</t><rPh sb="0" eb="1"><t>カ</t></rPh><rPh sb="1" eb="2"><t>チョウ</t></rPh><phoneticPr fontId="2" type="Hiragana" alignment="center"/></si>"#,
            ns = NS,
        );
        let doc = roxmltree::Document::parse(&xml).expect("parse");
        let ss = parse_si_node(&doc.root_element(), &[]);
        assert_eq!(ss.text, "課長", "base text excludes the furigana");
        assert_eq!(ss.phonetic_runs.len(), 2, "two rPh runs");
        assert_eq!(ss.phonetic_runs[0].sb, 0);
        assert_eq!(ss.phonetic_runs[0].eb, 1);
        assert_eq!(ss.phonetic_runs[0].text, "カ");
        assert_eq!(ss.phonetic_runs[1].sb, 1);
        assert_eq!(ss.phonetic_runs[1].eb, 2);
        assert_eq!(ss.phonetic_runs[1].text, "チョウ");
        let pr = ss.phonetic_pr.expect("phoneticPr present");
        assert_eq!(pr.font_id, 2);
        assert_eq!(pr.r#type.as_deref(), Some("Hiragana"));
        assert_eq!(pr.alignment.as_deref(), Some("center"));
    }

    /// A `<phoneticPr>` with only the required `fontId` leaves `type` /
    /// `alignment` absent so the consumer applies the schema defaults
    /// (fullwidthKatakana / left) rather than a wrong hard-coded value.
    #[test]
    fn phonetic_pr_omits_optional_attrs_when_absent() {
        let xml = format!(
            r#"<si xmlns="{ns}"><t>山</t><rPh sb="0" eb="1"><t>ヤマ</t></rPh><phoneticPr fontId="1"/></si>"#,
            ns = NS,
        );
        let doc = roxmltree::Document::parse(&xml).expect("parse");
        let ss = parse_si_node(&doc.root_element(), &[]);
        let pr = ss.phonetic_pr.expect("phoneticPr present");
        assert_eq!(pr.font_id, 1);
        assert!(pr.r#type.is_none(), "type absent → consumer defaults");
        assert!(
            pr.alignment.is_none(),
            "alignment absent → consumer defaults"
        );
    }

    /// A `<si>` with NO phonetic markup yields empty phonetic_runs and no
    /// phonetic_pr, so non-Japanese workbooks stay byte-identical on the wire.
    #[test]
    fn plain_si_has_no_phonetic_data() {
        let xml = format!(r#"<si xmlns="{ns}"><t>Hello</t></si>"#, ns = NS);
        let doc = roxmltree::Document::parse(&xml).expect("parse");
        let ss = parse_si_node(&doc.root_element(), &[]);
        assert!(ss.phonetic_runs.is_empty());
        assert!(ss.phonetic_pr.is_none());
    }

    /// ECMA-376 §18.3.1.4 `<c ph="1">` sets the cell's show_phonetic flag;
    /// a cell without `ph` (or with `ph="0"`) stays false (schema default).
    #[test]
    fn cell_ph_attribute_drives_show_phonetic() {
        let xml = format!(
            r#"<worksheet xmlns="{ns}"><sheetData><row r="1">
              <c r="A1" t="s" ph="1"><v>0</v></c>
              <c r="B1" t="s" ph="0"><v>0</v></c>
              <c r="C1" t="s"><v>0</v></c>
            </row></sheetData></worksheet>"#,
            ns = NS,
        );
        let shared = vec![SharedString {
            text: "課長".to_string(),
            ..Default::default()
        }];
        let (ws, _) = parse_worksheet(&xml, &shared, &[], "Sheet1").expect("parse");
        let cells = &ws.rows[0].cells;
        assert!(cells[0].show_phonetic, "ph=1 → show");
        assert!(!cells[1].show_phonetic, "ph=0 → hide");
        assert!(
            !cells[2].show_phonetic,
            "no ph → hide (schema default false)"
        );
    }

    /// ECMA-376 §18.3.1.73 `<row ph="1">` turns on furigana display for every
    /// cell in the row, resolved as `cell/@ph ?? row/@ph ?? false`: a cell
    /// without its own `ph` inherits the row flag, while a cell that sets
    /// `ph="0"` explicitly overrides the row back to hidden.
    #[test]
    fn row_ph_attribute_drives_show_phonetic_with_cell_override() {
        let xml = format!(
            r#"<worksheet xmlns="{ns}"><sheetData><row r="1" ph="1">
              <c r="A1" t="s"><v>0</v></c>
              <c r="B1" t="s" ph="0"><v>0</v></c>
              <c r="C1" t="s" ph="1"><v>0</v></c>
            </row></sheetData></worksheet>"#,
            ns = NS,
        );
        let shared = vec![SharedString {
            text: "課長".to_string(),
            ..Default::default()
        }];
        let (ws, _) = parse_worksheet(&xml, &shared, &[], "Sheet1").expect("parse");
        let cells = &ws.rows[0].cells;
        assert!(cells[0].show_phonetic, "no cell ph → inherits row ph=1");
        assert!(
            !cells[1].show_phonetic,
            "cell ph=0 overrides row ph=1 → hide"
        );
        assert!(cells[2].show_phonetic, "cell ph=1 agrees with row ph=1");
    }

    /// A row WITHOUT `ph` keeps the schema default (false) for its cells, so a
    /// non-Japanese sheet stays byte-identical. A cell may still opt in per-cell.
    #[test]
    fn row_without_ph_leaves_cells_at_schema_default() {
        let xml = format!(
            r#"<worksheet xmlns="{ns}"><sheetData><row r="1">
              <c r="A1" t="s"><v>0</v></c>
              <c r="B1" t="s" ph="1"><v>0</v></c>
            </row></sheetData></worksheet>"#,
            ns = NS,
        );
        let shared = vec![SharedString {
            text: "課長".to_string(),
            ..Default::default()
        }];
        let (ws, _) = parse_worksheet(&xml, &shared, &[], "Sheet1").expect("parse");
        let cells = &ws.rows[0].cells;
        assert!(!cells[0].show_phonetic, "no row/cell ph → hide (default)");
        assert!(cells[1].show_phonetic, "cell ph=1 still opts in");
    }

    /// Worker-boundary contract: the RESOLVED `show_phonetic` crosses the wire
    /// as `showPhonetic` (camelCase). A row-inherited `true` serializes the field
    /// so the TS renderer gate (`cell.showPhonetic`) sees it, while a cell that
    /// resolved to `false` (the `ph="0"` override) is omitted (serde skips false)
    /// and reads back as `showPhonetic ?? false`. No new row-level field is added
    /// to the JSON — resolving at parse time keeps the boundary schema stable.
    #[test]
    fn resolved_show_phonetic_serializes_to_json_boundary() {
        let xml = format!(
            r#"<worksheet xmlns="{ns}"><sheetData><row r="1" ph="1">
              <c r="A1" t="s"><v>0</v></c>
              <c r="B1" t="s" ph="0"><v>0</v></c>
            </row></sheetData></worksheet>"#,
            ns = NS,
        );
        let shared = vec![SharedString {
            text: "課長".to_string(),
            ..Default::default()
        }];
        let (ws, _) = parse_worksheet(&xml, &shared, &[], "Sheet1").expect("parse");
        let json = serde_json::to_value(&ws.rows[0].cells).expect("serialize cells");
        assert_eq!(
            json[0].get("showPhonetic"),
            Some(&serde_json::Value::Bool(true)),
            "row-inherited cell serializes showPhonetic:true"
        );
        assert!(
            json[1].get("showPhonetic").is_none(),
            "override cell (resolved false) omits showPhonetic — reads back as ?? false"
        );
    }

    /// An inline string (`t="inlineStr"`) carries its own `<rPh>` runs straight
    /// onto the resolved `CellValue::Text` (no shared-string indirection).
    #[test]
    fn inline_string_carries_phonetic_runs() {
        let xml = format!(
            r#"<worksheet xmlns="{ns}"><sheetData><row r="1">
              <c r="A1" t="inlineStr" ph="1"><is><t>森</t><rPh sb="0" eb="1"><t>モリ</t></rPh><phoneticPr fontId="1"/></is></c>
            </row></sheetData></worksheet>"#,
            ns = NS,
        );
        let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("parse");
        let cell = &ws.rows[0].cells[0];
        assert!(cell.show_phonetic);
        match &cell.value {
            CellValue::Text {
                text,
                phonetic_runs,
                phonetic_pr,
                ..
            } => {
                assert_eq!(text, "森");
                assert_eq!(phonetic_runs.len(), 1);
                assert_eq!(phonetic_runs[0].text, "モリ");
                assert_eq!(phonetic_pr.as_ref().expect("pr").font_id, 1);
            }
            other => panic!("expected text cell, got {other:?}"),
        }
        // The TS model reads camelCase keys at the JSON boundary.
        let json = serde_json::to_value(&cell.value).expect("serialize cell value");
        assert_eq!(json["phoneticRuns"][0]["text"], "モリ");
        assert_eq!(json["phoneticPr"]["fontId"], 1);
        assert!(json.get("phonetic_runs").is_none() && json.get("phonetic_pr").is_none());
    }
}
