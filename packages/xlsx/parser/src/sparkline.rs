//! x14 sparkline groups and their cached values.

use crate::cell_ref::parse_cell_ref;
use crate::color::parse_color;
use crate::package::XlsxZip;
use crate::types::*;
#[cfg(test)]
use crate::worksheet_reference::{extract_reference_cells, MAX_REFERENCE_CELLS};
use crate::worksheet_reference::{
    resolve_worksheet_reference, ReferencedCellValue, WorksheetReferenceSession,
};
use ooxml_common::depth::parse_guarded;
use ooxml_common::xstring::decode_xstring;

/// Read a worksheet XML and extract numeric `<v>` values for the cells in
/// `range`. Returns one value per cell in row-major order across the range.
/// Empty cells, non-numeric values, and cells outside the range yield `None`.
///
/// This is intentionally lighter than `parse_row_cells`: sparklines only need
/// raw numbers, no styles, formulas, or shared strings.
/// Upper bound on the number of cells a single sparkline data range may span
/// before `extract_range_values` refuses to materialize the dense value buffer.
///
/// Rationale: a real sparkline plots a handful to a few hundred points; even a
/// generous whole-column series is 1,048,576 cells (Excel's max rows, ECMA-376
/// §18.3.1.73 — `SpreadsheetML` grid is 16384 cols × 1048576 rows). We cap at
/// exactly one million cells, which:
///   • comfortably covers any legitimate range (a full single column, or a
///     1000×1000 block), and
///   • bounds the dense `Vec<Option<f64>>` to 1e6 × 16 B = 16 MiB — trivially
///     within the 512 MiB per-entry ZIP budget (`ooxml_common::zip`), so the
///     sparkline allocation can never dominate the parse.
/// A crafted `A1:XFD1048576` reference (16384 × 1048576 ≈ 1.7e10 cells ≈ 275 GB)
/// exceeds this by four orders of magnitude and is refused: we return an empty
/// `Vec` and the sparkline is simply not drawn (the renderer iterates the value
/// slice by index, so an empty slice draws nothing — graceful degradation, not
/// a hard error).
#[cfg(test)]
const MAX_SPARKLINE_CELLS: usize = MAX_REFERENCE_CELLS;

#[cfg(test)]
pub(crate) fn extract_range_values(sheet_xml: &str, range: &CellRange) -> Vec<Option<f64>> {
    extract_reference_cells(sheet_xml, range, &[])
        .into_iter()
        .map(|value| match value {
            ReferencedCellValue::Number(number) => Some(number),
            _ => None,
        })
        .collect()
}

/// Walk the worksheet XML's `<extLst>` and produce one `SparklineGroup` per
/// `<x14:sparklineGroup>`. Resolves cross-sheet `<xm:f>` data references by
/// reading the referenced sheet from the archive (cached per call to avoid
/// re-reads). Theme colors are flattened to `#RRGGBB` via `parse_color`.
#[allow(clippy::too_many_arguments)]
pub(crate) fn load_sheet_sparklines(
    archive: &mut XlsxZip,
    sheet_xml: &str,
    materialized_rows: Option<&[Row]>,
    current_sheet_name: &str,
    sheets: &[SheetMeta],
    rels_doc: &roxmltree::Document,
    theme_colors: &[String],
    shared_strings: &[SharedString],
    reference_session: &mut WorksheetReferenceSession,
) -> Vec<SparklineGroup> {
    let Ok(doc) = parse_guarded(sheet_xml) else {
        return Vec::new();
    };
    let mut groups: Vec<SparklineGroup> = Vec::new();
    let parse_bool_attr = |n: &roxmltree::Node, key: &str, default: bool| -> bool {
        match n.attribute(key) {
            Some(v) => v == "1" || v.eq_ignore_ascii_case("true"),
            None => default,
        }
    };
    let parse_f64_attr = |n: &roxmltree::Node, key: &str| -> Option<f64> {
        n.attribute(key).and_then(|v| v.parse::<f64>().ok())
    };

    for group_node in doc
        .descendants()
        .filter(|n| n.tag_name().name() == "sparklineGroup")
    {
        let kind = match group_node.attribute("type").unwrap_or("line") {
            "column" => SparklineType::Column,
            "stacked" => SparklineType::Stem, // historical alias
            "stem" => SparklineType::Stem,
            // ECMA-376 lists `line` and a planned `stairStep`; treat unknown
            // types as line (closest visual fallback).
            _ => SparklineType::Line,
        };

        let resolve_color = |child_name: &str| -> Option<String> {
            group_node
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == child_name)
                .and_then(|n| parse_color(&n, theme_colors))
        };

        let mut sparklines: Vec<Sparkline> = Vec::new();
        // <x14:sparklines> is the wrapper; <x14:sparkline> are the children.
        for sparklines_node in group_node
            .children()
            .filter(|n| n.is_element() && n.tag_name().name() == "sparklines")
        {
            for sl in sparklines_node
                .children()
                .filter(|n| n.is_element() && n.tag_name().name() == "sparkline")
            {
                let f_text = sl
                    .children()
                    .find(|n| n.is_element() && n.tag_name().name() == "f")
                    .and_then(|n| n.text())
                    .map(decode_xstring)
                    .unwrap_or_default();
                let sqref_text = sl
                    .children()
                    .find(|n| n.is_element() && n.tag_name().name() == "sqref")
                    .and_then(|n| n.text())
                    .unwrap_or("");
                if f_text.is_empty() || sqref_text.is_empty() {
                    continue;
                }
                let (col, row) = parse_cell_ref(sqref_text.trim());
                let values = resolve_worksheet_reference(
                    archive,
                    &f_text,
                    materialized_rows,
                    current_sheet_name,
                    sheets,
                    rels_doc,
                    shared_strings,
                    reference_session,
                )
                .unwrap_or_default()
                .into_iter()
                .map(|value| match value {
                    ReferencedCellValue::Number(number) => Some(number),
                    _ => None,
                })
                .collect();

                sparklines.push(Sparkline { row, col, values });
            }
        }

        groups.push(SparklineGroup {
            kind,
            markers: parse_bool_attr(&group_node, "markers", false),
            high: parse_bool_attr(&group_node, "high", false),
            low: parse_bool_attr(&group_node, "low", false),
            first: parse_bool_attr(&group_node, "first", false),
            last: parse_bool_attr(&group_node, "last", false),
            negative: parse_bool_attr(&group_node, "negative", false),
            display_x_axis: parse_bool_attr(&group_node, "displayXAxis", false),
            display_empty_cells_as: group_node
                .attribute("displayEmptyCellsAs")
                .unwrap_or("gap")
                .to_string(),
            min_axis_type: group_node
                .attribute("minAxisType")
                .unwrap_or("individual")
                .to_string(),
            max_axis_type: group_node
                .attribute("maxAxisType")
                .unwrap_or("individual")
                .to_string(),
            manual_min: parse_f64_attr(&group_node, "manualMin"),
            manual_max: parse_f64_attr(&group_node, "manualMax"),
            line_weight: parse_f64_attr(&group_node, "lineWeight").unwrap_or(0.75),
            color_series: resolve_color("colorSeries"),
            color_negative: resolve_color("colorNegative"),
            color_axis: resolve_color("colorAxis"),
            color_markers: resolve_color("colorMarkers"),
            color_first: resolve_color("colorFirst"),
            color_last: resolve_color("colorLast"),
            color_high: resolve_color("colorHigh"),
            color_low: resolve_color("colorLow"),
            sparklines,
        });
    }
    groups
}

#[cfg(test)]
mod sparkline_range_cap_tests {
    use super::*;

    /// A malicious `<xm:f>` referencing a whole-sheet range (`A1:XFD1048576`,
    /// 16384 × 1048576 ≈ 1.7e10 cells → ~275 GB of `Vec<Option<f64>>`) must NOT
    /// attempt the dense allocation. The cap fires and `extract_range_values`
    /// returns an empty `Vec`, so the sparkline simply is not drawn (the
    /// downstream renderer iterates `values` by index, so an empty slice draws
    /// nothing — no panic, no OOM).
    #[test]
    fn oversized_full_sheet_range_returns_empty_without_allocating() {
        // parse_cell_ref("A1") = (col 1, row 1); ("XFD1048576") = (col 16384,
        // row 1048576). This is Excel's entire grid — the worst case an
        // attacker can express.
        let range = CellRange {
            top: 1,
            left: 1,
            bottom: 1_048_576,
            right: 16_384,
        };
        // Minimal well-formed worksheet with a single real value inside the
        // range. Before the fix, building `vec![None; 1.7e10]` OOMs/aborts here.
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>3.5</v></c></row></sheetData></worksheet>"#;
        let values = extract_range_values(xml, &range);
        assert!(
            values.is_empty(),
            "an over-cap sparkline range must yield an empty Vec (no dense alloc), got len {}",
            values.len()
        );
    }

    /// A normal small sparkline range (a handful of cells) must still resolve
    /// its numeric values in row-major order, unaffected by the cap.
    #[test]
    fn normal_small_range_still_resolves_values() {
        // B2:B4 — three cells in one column.
        let range = CellRange {
            top: 2,
            left: 2,
            bottom: 4,
            right: 2,
        };
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="B2"><v>10</v></c></row><row r="3"><c r="B3"><v>20</v></c></row><row r="4"><c r="B4" t="s"><v>0</v></c></row></sheetData></worksheet>"#;
        let values = extract_range_values(xml, &range);
        assert_eq!(values.len(), 3, "3-cell range must yield 3 slots");
        assert_eq!(values[0], Some(10.0));
        assert_eq!(values[1], Some(20.0));
        assert_eq!(values[2], None, "string cell (t=s) must map to None");
    }

    /// A range exactly at the cap must still allocate; one cell over must not.
    /// Guards the boundary condition of `MAX_SPARKLINE_CELLS`.
    #[test]
    fn range_at_cap_allocates_over_cap_does_not() {
        // 1000 columns × 1000 rows = 1_000_000 cells = exactly MAX_SPARKLINE_CELLS.
        let at_cap = CellRange {
            top: 1,
            left: 1,
            bottom: 1000,
            right: 1000,
        };
        let empty_xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#;
        let at = extract_range_values(empty_xml, &at_cap);
        assert_eq!(
            at.len(),
            MAX_SPARKLINE_CELLS,
            "a range exactly at the cap must allocate all slots"
        );

        // One column wider → 1001 × 1000 = 1_001_000 > cap → empty.
        let over_cap = CellRange {
            top: 1,
            left: 1,
            bottom: 1000,
            right: 1001,
        };
        assert!(
            extract_range_values(empty_xml, &over_cap).is_empty(),
            "a range one cell over the cap must yield empty"
        );
    }

    // ── #851 mirror: implicit cell/row references in sparkline data ranges ─────
    //
    // ECMA-376 marks `@r` `use="optional"` on both `CT_Cell` (§18.3.1.4) and
    // `CT_Row` (§18.3.1.73). PR #851 taught the *main* cell path
    // (`parse_worksheet` / `parse_row_cells`) to resolve omitted references by
    // ordinal document order, but `extract_range_values` (the sparkline data
    // path) still skipped any `<c>` without `@r`, so a sparkline whose source
    // worksheet uses the minimal r-less form rendered blank. These tests pin the
    // mirror resolution: r-less `<row>` = previous row + 1 (first = 1); r-less
    // `<c>` = previous cell's column + 1 within that row (first = column A); an
    // explicit `@r` on either re-anchors the running counter.

    /// A worksheet whose `<row>` and `<c>` both omit `@r` entirely must still
    /// resolve numeric values in row-major order — the counters supply A1, A2, …
    #[test]
    fn all_implicit_refs_resolve_row_major() {
        // Column A, rows 1..=3 — all implicit. Range A1:A3.
        let range = CellRange {
            top: 1,
            left: 1,
            bottom: 3,
            right: 1,
        };
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row><c><v>10</v></c></row><row><c><v>20</v></c></row><row><c><v>30</v></c></row></sheetData></worksheet>"#;
        let values = extract_range_values(xml, &range);
        assert_eq!(
            values,
            vec![Some(10.0), Some(20.0), Some(30.0)],
            "all-implicit row/cell refs must resolve to A1,A2,A3 in row-major order"
        );
    }

    /// A single implicit row with several implicit cells must fill columns
    /// A,B,C,… left-to-right off the running per-row column counter.
    #[test]
    fn implicit_cells_fill_columns_left_to_right() {
        // Row 1, columns A..=C — all implicit. Range A1:C1.
        let range = CellRange {
            top: 1,
            left: 1,
            bottom: 1,
            right: 3,
        };
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row><c><v>1</v></c><c><v>2</v></c><c><v>3</v></c></row></sheetData></worksheet>"#;
        let values = extract_range_values(xml, &range);
        assert_eq!(
            values,
            vec![Some(1.0), Some(2.0), Some(3.0)],
            "consecutive implicit cells must land in A1,B1,C1"
        );
    }

    /// An explicit `@r` on a `<c>` must re-anchor the running column so a
    /// following implicit cell continues from the explicit anchor, and an
    /// explicit `<row r>` must re-anchor the row counter for later implicit rows.
    #[test]
    fn explicit_ref_reanchors_running_counters() {
        // Range spans A1:D2. Row 1: implicit A1=5, then explicit C1=7, then
        // implicit D1=8 (continues from C). Row 2 is implicit (previous row 1 +
        // 1 = 2): implicit A2=9.
        let range = CellRange {
            top: 1,
            left: 1,
            bottom: 2,
            right: 4,
        };
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c><v>5</v></c><c r="C1"><v>7</v></c><c><v>8</v></c></row><row><c><v>9</v></c></row></sheetData></worksheet>"#;
        let values = extract_range_values(xml, &range);
        // Row-major over A1:D2, row_span = 4:
        //   idx0 A1=5, idx1 B1=None, idx2 C1=7, idx3 D1=8,
        //   idx4 A2=9, idx5..7 None
        assert_eq!(
            values,
            vec![
                Some(5.0),
                None,
                Some(7.0),
                Some(8.0),
                Some(9.0),
                None,
                None,
                None,
            ],
            "explicit @r on a cell re-anchors the column; implicit row after r=1 is row 2"
        );
    }

    /// An explicit `<row r>` re-anchors the implicit row counter: a later r-less
    /// row is the explicit row + 1, not a naive +1 off document order.
    #[test]
    fn explicit_row_ref_reanchors_row_counter() {
        // Explicit row 5, then an implicit row (→ row 6). Range A5:A6.
        let range = CellRange {
            top: 5,
            left: 1,
            bottom: 6,
            right: 1,
        };
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="5"><c><v>50</v></c></row><row><c><v>60</v></c></row></sheetData></worksheet>"#;
        let values = extract_range_values(xml, &range);
        assert_eq!(
            values,
            vec![Some(50.0), Some(60.0)],
            "implicit row after explicit r=5 must resolve to row 6"
        );
    }

    /// Implicit refs must coexist with the existing type filter: a string cell
    /// (`t="s"`) in the running sequence still maps to None while numeric
    /// neighbors resolve, and the column counter advances past it.
    #[test]
    fn implicit_cells_respect_type_filter() {
        // Row 1, A1=1 (implicit), B1 t="s" (implicit, → None), C1=3 (implicit).
        let range = CellRange {
            top: 1,
            left: 1,
            bottom: 1,
            right: 3,
        };
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row><c><v>1</v></c><c t="s"><v>0</v></c><c><v>3</v></c></row></sheetData></worksheet>"#;
        let values = extract_range_values(xml, &range);
        assert_eq!(
            values,
            vec![Some(1.0), None, Some(3.0)],
            "a t=s cell in an implicit run maps to None but still advances the column counter"
        );
    }
}

#[cfg(test)]
mod fail_closed_sparkline_tests {
    use super::*;
    use ooxml_common::retained_package::FormatPackage;
    use std::io::Cursor;

    #[test]
    fn sparkline_reference_limit_rejects_instead_of_defaulting_to_empty_data() {
        let writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let mut archive = XlsxZip::new(Cursor::new(writer.finish().unwrap().into_inner())).unwrap();
        let rels = parse_guarded("<Relationships/>").unwrap();
        let xml = r#"<worksheet><extLst><sparklineGroup><sparklines><sparkline><f>A1:A1000001</f><sqref>B1</sqref></sparkline></sparklines></sparklineGroup></extLst></worksheet>"#;
        let error = archive
            .run_operation("sparkline-test", |archive| {
                let _provisional = load_sheet_sparklines(
                    archive,
                    xml,
                    Some(&[]),
                    "Sheet1",
                    &[],
                    &rels,
                    &[],
                    &[],
                    &mut WorksheetReferenceSession::default(),
                );
                Ok(())
            })
            .unwrap_err();
        let payload: serde_json::Value =
            serde_json::from_str(error.strip_prefix("OOXML_RESOURCE_LIMIT:").expect(&error))
                .unwrap();
        assert_eq!(
            payload["details"]["violation"]["resource"],
            "worksheet-reference"
        );
        assert_eq!(payload["details"]["violation"]["limit"], 1_000_000);
        assert_eq!(payload["details"]["violation"]["observed"], 1_000_001);
    }
}
