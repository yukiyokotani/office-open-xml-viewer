use super::parse_worksheet;

const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/// ECMA-376 §18.3.1.87 `<sheetView rightToLeft="1">` mirrors the entire
/// grid (column A on the right).
#[test]
fn sheet_view_right_to_left() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    assert!(ws.right_to_left, "rightToLeft=\"1\" → right_to_left true");
}

/// Absent `@rightToLeft` defaults to false (left-to-right).
#[test]
fn sheet_view_right_to_left_defaults_false() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    assert!(
        !ws.right_to_left,
        "absent @rightToLeft → right_to_left false"
    );
}

/// ECMA-376 §22.9.2.7 `ST_Boolean` allows `true`/`false` as well as `1`/`0`.
/// LibreOffice writes `<col customWidth="true" .../>`; the parser must honor
/// the recorded width instead of skipping the `<col>` (which would leave the
/// column at `defaultColWidth`).
#[test]
fn col_custom_width_accepts_true_literal() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><cols><col customWidth="true" min="1" max="1" width="22"/></cols><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(
        ws.col_widths.get(&1).copied(),
        Some(22.0),
        "customWidth=\"true\" → width 22 recorded for column 1"
    );
}

/// `customWidth="1"` (Excel's spelling) must keep working after the helper change.
#[test]
fn col_custom_width_accepts_one_literal() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><cols><col customWidth="1" min="2" max="2" width="10"/></cols><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(ws.col_widths.get(&2).copied(), Some(10.0));
}

/// ECMA-376 §18.3.1.13 defines `customWidth` as metadata indicating that
/// the width differs from the default; it is not a condition for applying
/// an authored `width`. Excel can omit the flag on style-wide ranges.
#[test]
fn col_width_without_custom_width_is_preserved_as_a_compact_range() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><cols><col min="2" max="16384" width="10.83203125" style="44"/></cols><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");

    assert!(
        ws.col_widths.is_empty(),
        "wide ranges must not expand into 16K JSON entries"
    );
    assert_eq!(
        ws.col_width_ranges,
        vec![crate::types::ColumnWidthRange {
            min: 2,
            max: 16_384,
            width: 10.83203125,
        }],
    );
}

#[test]
fn column_style_is_preserved_without_expanding_the_range() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><cols><col min="1" max="16384" style="17"/></cols><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");

    assert_eq!(
        ws.col_style_ranges,
        vec![crate::types::ColumnStyleRange {
            min: 1,
            max: 16_384,
            style_index: 17,
        }],
    );
}

#[test]
fn explicit_zero_cell_style_remains_distinct_from_column_inheritance() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><cols><col min="1" max="1" style="17"/></cols><sheetData><row r="1"><c r="A1" s="0"/></row></sheetData></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");

    assert_eq!(ws.rows[0].cells[0].style_index, Some(0));
}

#[test]
fn cell_without_authored_style_inherits_its_column_style() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><cols><col min="1" max="2" style="17"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="C1"><v>2</v></c></row></sheetData></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");

    assert_eq!(ws.rows[0].cells[0].style_index, Some(17));
    assert_eq!(ws.rows[0].cells[1].style_index, None);
}

#[test]
fn later_compact_col_width_range_overrides_legacy_point_projection() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><cols>
                <col min="2" max="2" width="20" customWidth="1"/>
                <col min="2" max="16384" width="10"/>
            </cols><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");

    assert_eq!(ws.col_widths.get(&2).copied(), Some(10.0));
    assert_eq!(
        ws.col_width_ranges,
        vec![crate::types::ColumnWidthRange {
            min: 2,
            max: 16_384,
            width: 10.0,
        }],
    );
}

#[test]
fn later_legacy_point_col_width_overrides_compact_range() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><cols>
                <col min="2" max="16384" width="10"/>
                <col min="2" max="2" width="20" customWidth="1"/>
            </cols><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");

    assert_eq!(ws.col_widths.get(&2).copied(), Some(20.0));
    assert_eq!(ws.col_width_ranges[0].width, 10.0);
}

#[test]
fn many_overlapping_full_col_width_ranges_are_normalized_in_bounded_work() {
    let mut cols = String::new();
    for chunk in 0..64 {
        let min = chunk * 256 + 1;
        let max = min + 255;
        cols.push_str(&format!(
            r#"<col min="{min}" max="{max}" width="11" customWidth="1"/>"#
        ));
    }
    for index in 0..50_000 {
        let width = 9 + (index % 2);
        cols.push_str(&format!(r#"<col min="1" max="16384" width="{width}"/>"#));
    }
    let xml = format!(r#"<worksheet xmlns="{NS}"><cols>{cols}</cols><sheetData/></worksheet>"#);
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");

    assert_eq!(ws.col_widths.len(), 16_384);
    assert!(ws.col_widths.values().all(|width| *width == 10.0));
    assert_eq!(ws.col_width_ranges.len(), 50_000);
}

/// ECMA-376 §18.3.1.81 `zeroHeight` hides rows by default, including rows
/// not materialized in `<sheetData>`. The renderer represents that rule as
/// a zero default axis size and skips the sparse ordinal run.
#[test]
fn sheet_format_zero_height_sets_zero_default_row_height() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><sheetFormatPr defaultRowHeight="22" zeroHeight="1"/><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(ws.default_row_height, 0.0);
}

#[test]
fn sheet_format_preserves_manual_default_row_height_fact() {
    let automatic_xml = format!(
        r#"<worksheet xmlns="{NS}"><sheetFormatPr defaultRowHeight="15"/><sheetData/></worksheet>"#
    );
    let manual_xml = format!(
        r#"<worksheet xmlns="{NS}"><sheetFormatPr defaultRowHeight="30" customHeight="1"/><sheetData/></worksheet>"#
    );
    let (automatic, _) =
        parse_worksheet(&automatic_xml, &[], &[], "Automatic").expect("worksheet parses");
    let (manual, _) = parse_worksheet(&manual_xml, &[], &[], "Manual").expect("worksheet parses");

    assert!(!automatic.default_row_height_custom);
    assert!(manual.default_row_height_custom);
    assert_eq!(manual.default_row_height, 30.0);
    assert!(
        serde_json::to_value(automatic)
            .expect("serializes")
            .get("defaultRowHeightCustom")
            .is_none(),
        "the false schema default stays wire-compatible"
    );
    assert_eq!(
        serde_json::to_value(manual)
            .expect("serializes")
            .get("defaultRowHeightCustom")
            .and_then(|value| value.as_bool()),
        Some(true)
    );
}

#[test]
fn sheet_format_zero_height_preserves_explicit_visible_rows() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}">
                 <sheetFormatPr defaultRowHeight="22" zeroHeight="1"/>
                 <sheetData><row r="3" hidden="0"><c r="A3"/></row></sheetData>
               </worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(ws.default_row_height, 0.0, "unspecified rows are hidden");
    assert_eq!(ws.row_heights.get(&3).copied(), Some(22.0));
    // `row.height` remains the authored `@ht` fact on every parse path;
    // the resolved band lives in `row_heights`.
    assert_eq!(ws.rows[0].height, None);
    assert!(!ws.rows[0].hidden);
}

/// Malformed non-finite/negative dimensions never cross the parser/model
/// boundary. Keep the schema defaults rather than poisoning cumulative
/// geometry with NaN or a negative band size.
#[test]
fn malformed_sheet_and_row_dimensions_fall_back_safely() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}">
                 <sheetFormatPr defaultColWidth="NaN" defaultRowHeight="-2"/>
                 <cols><col customWidth="1" min="1" max="1" width="NaN"/></cols>
                 <sheetData><row r="1" ht="-4"/><row r="2" ht="NaN"/></sheetData>
               </worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(ws.default_col_width, 8.43);
    assert_eq!(ws.default_row_height, 15.0);
    assert_eq!(ws.col_widths.get(&1).copied(), Some(8.43));
    assert!(ws.row_heights.is_empty());
}

#[test]
fn sheet_base_width_is_retained_only_without_authored_default_width() {
    let base = format!(
        r#"<worksheet xmlns="{NS}"><sheetFormatPr baseColWidth="10" defaultRowHeight="16"/><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&base, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(ws.base_col_width, Some(10));

    let explicit = format!(
        r#"<worksheet xmlns="{NS}"><sheetFormatPr baseColWidth="10" defaultColWidth="12.5" defaultRowHeight="16"/><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&explicit, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(ws.base_col_width, None);
    assert_eq!(ws.default_col_width, 12.5);
}

#[test]
fn sheet_format_pr_omitted_base_col_width_uses_schema_default_8() {
    // CT_SheetFormatPr: baseColWidth is xsd:unsignedInt, use="optional",
    // default="8" (Strict and Transitional). defaultColWidth is optional
    // with no schema default. sheetFormatPr itself is minOccurs="0".
    const STRICT_NS: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";

    // sheetFormatPr is present, and both baseColWidth and
    // defaultColWidth are omitted. The effective base must equal an
    // explicit baseColWidth="8" under both namespaces. Explicit column
    // widths must survive alongside it.
    for ns in [NS, STRICT_NS] {
        let omitted = format!(
            r#"<worksheet xmlns="{ns}"><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="12" customWidth="1"/></cols><sheetData/></worksheet>"#
        );
        let explicit8 = format!(
            r#"<worksheet xmlns="{ns}"><sheetFormatPr baseColWidth="8" defaultRowHeight="15"/><cols><col min="1" max="1" width="12" customWidth="1"/></cols><sheetData/></worksheet>"#
        );
        let (ws_omitted, _) =
            parse_worksheet(&omitted, &[], &[], "Sheet1").expect("worksheet parses");
        let (ws_explicit, _) =
            parse_worksheet(&explicit8, &[], &[], "Sheet1").expect("worksheet parses");

        assert_eq!(
            ws_omitted.col_widths.get(&1).copied(),
            Some(12.0),
            "ns={ns}"
        );
        assert_eq!(
            ws_explicit.col_widths.get(&1).copied(),
            Some(12.0),
            "ns={ns}"
        );

        assert_eq!(ws_explicit.base_col_width, Some(8), "ns={ns}");
        assert_eq!(
            ws_omitted.base_col_width, ws_explicit.base_col_width,
            "omitted baseColWidth must equal explicit 8; ns={ns}"
        );
        assert_eq!(
            ws_omitted.default_col_width, ws_explicit.default_col_width,
            "ns={ns}"
        );
    }

    // Control: sheetFormatPr absent. The attribute default does not apply.
    let absent = format!(r#"<worksheet xmlns="{NS}"><sheetData/></worksheet>"#);
    let (ws, _) = parse_worksheet(&absent, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(ws.base_col_width, None);
    assert_eq!(ws.default_col_width, 8.43);

    // Control: authored defaultColWidth takes priority, so base stays unset.
    for default in [0.0, 12.5] {
        let authored = format!(
            r#"<worksheet xmlns="{NS}"><sheetFormatPr defaultColWidth="{default}" defaultRowHeight="15"/><sheetData/></worksheet>"#
        );
        let (ws, _) = parse_worksheet(&authored, &[], &[], "Sheet1").expect("worksheet parses");
        assert_eq!(ws.base_col_width, None);
        assert_eq!(ws.default_col_width, default);
    }

    // Control: explicit zero is a real value and must not be replaced by 8.
    let zero = format!(
        r#"<worksheet xmlns="{NS}"><sheetFormatPr baseColWidth="0" defaultRowHeight="15"/><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&zero, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(ws.base_col_width, Some(0));
}

/// XLSX1709: when `<sheetFormatPr>` is absent, the 8.43 fallback is a UI
/// character count (ECMA-376 §18.3.1.13), not a stored `<col width>`.
/// Numeric `defaultColWidth` stays 8.43. A serde-only marker
/// `defaultColWidthIsUi` (omitted when false) is set only when the element
/// is absent. The test asserts through JSON so it compiles before the field exists.
#[test]
fn absent_sheet_format_pr_marks_default_col_width_as_ui_characters() {
    const STRICT_NS: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    let ui_flag = |xml: &str| {
        let (ws, _) = parse_worksheet(xml, &[], &[], "Sheet1").expect("worksheet parses");
        let flag = serde_json::to_value(&ws)
            .expect("worksheet serializes")
            .get("defaultColWidthIsUi")
            .cloned();
        (ws, flag)
    };

    for ns in [NS, STRICT_NS] {
        // Element absent: flagged; numeric fallback and fixed widths unchanged.
        let (ws, flag) = ui_flag(&format!(
            r#"<worksheet xmlns="{ns}"><cols><col min="4" max="4" width="20" customWidth="1"/></cols><sheetData/></worksheet>"#
        ));
        assert_eq!(flag, Some(serde_json::Value::Bool(true)), "ns={ns}");
        assert_eq!(ws.default_col_width, 8.43, "ns={ns}");
        assert_eq!(ws.base_col_width, None, "ns={ns}");
        assert_eq!(ws.col_widths.get(&4).copied(), Some(20.0), "ns={ns}");

        // Authored stored defaults, including 8.43 itself, are never flagged.
        for (attr, value) in [
            ("8.43", 8.43),
            ("0", 0.0),
            ("12.5", 12.5),
            ("10.7109375", 10.7109375),
        ] {
            let (ws, flag) = ui_flag(&format!(
                r#"<worksheet xmlns="{ns}"><sheetFormatPr defaultColWidth="{attr}" defaultRowHeight="15"/><sheetData/></worksheet>"#
            ));
            assert_eq!(flag, None, "defaultColWidth={attr}; ns={ns}");
            assert_eq!(ws.default_col_width, value, "ns={ns}");
            assert_eq!(ws.base_col_width, None, "ns={ns}");
        }

        // Present element: an omitted base uses schema 8, and explicit 0/10 are kept. Never flagged.
        for (attrs, base) in [
            ("", 8),
            (r#" baseColWidth="0""#, 0),
            (r#" baseColWidth="10""#, 10),
        ] {
            let (ws, flag) = ui_flag(&format!(
                r#"<worksheet xmlns="{ns}"><sheetFormatPr{attrs} defaultRowHeight="15"/><cols><col min="4" max="4" width="20" customWidth="1"/></cols><sheetData/></worksheet>"#
            ));
            assert_eq!(flag, None, "attrs={attrs:?}; ns={ns}");
            assert_eq!(ws.base_col_width, Some(base), "ns={ns}");
            assert_eq!(ws.col_widths.get(&4).copied(), Some(20.0), "ns={ns}");
        }

        // A malformed present element keeps the old unflagged policy.
        let (ws, flag) = ui_flag(&format!(
            r#"<worksheet xmlns="{ns}"><sheetFormatPr defaultColWidth="NaN" defaultRowHeight="15"/><sheetData/></worksheet>"#
        ));
        assert_eq!(flag, None, "ns={ns}");
        assert_eq!(ws.default_col_width, 8.43, "ns={ns}");
    }
}

/// The serialized worksheet JSON is deterministic: `colWidths` keys come out
/// in ascending column order regardless of `<col>` declaration order, and
/// two serializations of the same parse are byte-identical. This is the
/// BTreeMap guarantee — with the former `HashMap` field the key order
/// followed the randomized hash seed, so identical input could serialize to
/// different byte streams across runs.
#[test]
fn worksheet_json_is_deterministic_and_key_ordered() {
    // Columns declared out of order (3, then 1, then 2).
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><cols>
                 <col customWidth="1" min="3" max="3" width="30"/>
                 <col customWidth="1" min="1" max="1" width="10"/>
                 <col customWidth="1" min="2" max="2" width="20"/>
               </cols><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");

    let json = serde_json::to_string(&ws).expect("serialize");
    // Two serializations of the same value are byte-identical.
    assert_eq!(json, serde_json::to_string(&ws).expect("serialize"));

    // colWidths keys appear in ascending column order in the JSON string.
    let widths = &json[json.find("\"colWidths\"").expect("colWidths present")..];
    let p1 = widths.find("\"1\"").expect("col 1 key");
    let p2 = widths.find("\"2\"").expect("col 2 key");
    let p3 = widths.find("\"3\"").expect("col 3 key");
    assert!(
            p1 < p2 && p2 < p3,
            "colWidths keys must serialize in ascending order (1,2,3), got positions {p1},{p2},{p3} in {widths}"
        );
}

// ── Outline grouping (ECMA-376 §18.3.1.13 / §18.3.1.61 / §18.3.1.73) ──

/// The row-outline example from §18.3.1.73 (middle + lowest level collapsed):
/// rows 6-8 are collapsed-hidden detail at levels 3/3/2, and row 9 is the
/// level-1 summary carrying `collapsed="1"`. The parser must surface each
/// row's `outlineLevel`, `collapsed`, and `hidden` flags verbatim.
#[test]
fn row_outline_levels_collapsed_and_hidden() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><sheetData>
                 <row r="6" hidden="1" outlineLevel="3"/>
                 <row r="7" hidden="1" outlineLevel="3"/>
                 <row r="8" hidden="1" outlineLevel="2"/>
                 <row r="9" hidden="1" outlineLevel="1" collapsed="1"/>
                 <row r="10" collapsed="1"/>
               </sheetData></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    let by_idx = |i: u32| ws.rows.iter().find(|r| r.index == i).expect("row present");
    assert_eq!(by_idx(6).outline_level, 3);
    assert!(by_idx(6).hidden);
    assert!(!by_idx(6).collapsed);
    assert_eq!(by_idx(8).outline_level, 2);
    assert!(by_idx(8).hidden);
    assert_eq!(by_idx(9).outline_level, 1);
    assert!(by_idx(9).hidden);
    assert!(by_idx(9).collapsed);
    // Row 10 is the top-level summary: collapsed but visible, level 0.
    assert_eq!(by_idx(10).outline_level, 0);
    assert!(!by_idx(10).hidden);
    assert!(by_idx(10).collapsed);
}

/// `outlineLevel` is clamped to the §18.3.1.73 range max of 7.
#[test]
fn row_outline_level_clamped_to_seven() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><sheetData><row r="1" outlineLevel="9"/></sheetData></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(ws.rows[0].outline_level, 7);
}

/// A grouped column at the *default* width (no `customWidth`, not hidden) must
/// still be surfaced: its outline level reaches `col_outline_levels` even
/// though no `colWidths` entry is recorded (so its rendered width stays the
/// workbook default). `collapsed` and `hidden` map likewise.
#[test]
fn col_outline_level_recorded_without_custom_width() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><cols>
                 <col min="2" max="3" outlineLevel="1"/>
                 <col min="4" max="4" outlineLevel="1" collapsed="1"/>
                 <col min="2" max="2" hidden="1" outlineLevel="1"/>
               </cols><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(ws.col_outline_levels.get(&2).copied(), Some(1));
    assert_eq!(ws.col_outline_levels.get(&3).copied(), Some(1));
    assert_eq!(ws.col_outline_levels.get(&4).copied(), Some(1));
    assert_eq!(ws.col_collapsed.get(&4).copied(), Some(true));
    // The last <col> hides column 2.
    assert_eq!(ws.col_hidden.get(&2).copied(), Some(true));
    // A default-width grouped column gets NO colWidths entry (col 3 was never
    // custom-width nor hidden), so its width stays the workbook default.
    assert_eq!(ws.col_widths.get(&3).copied(), None);
}

/// `<sheetPr><outlinePr>` flags parse with the §18.3.1.61 defaults (both
/// `true`) and honor explicit `false`.
#[test]
fn outline_pr_summary_flags() {
    let default_xml = format!(
        r#"<worksheet xmlns="{NS}"><sheetPr><outlinePr/></sheetPr><sheetData/></worksheet>"#
    );
    let (ws, _) = parse_worksheet(&default_xml, &[], &[], "Sheet1").expect("parses");
    let pr = ws.outline_pr.expect("outlinePr present");
    assert!(pr.summary_below);
    assert!(pr.summary_right);

    let above_xml = format!(
        r#"<worksheet xmlns="{NS}"><sheetPr><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr><sheetData/></worksheet>"#
    );
    let (ws2, _) = parse_worksheet(&above_xml, &[], &[], "Sheet1").expect("parses");
    let pr2 = ws2.outline_pr.expect("outlinePr present");
    assert!(!pr2.summary_below);
    assert!(!pr2.summary_right);
}

/// §18.3.1.82: an advanced filter leaves only `filterMode`, so what hid the rows is
/// not known.
#[test]
fn filter_mode_without_a_condition_leaves_the_filters_unknown() {
    let filters = |mode: &str, filter: &str| {
        let xml =
            format!(r#"<worksheet xmlns="{NS}"><sheetPr{mode}/><sheetData/>{filter}</worksheet>"#);
        let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("parses");
        ws.active_filters.map(|filters| filters.len())
    };
    let condition = r#"<autoFilter ref="A1:B9"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>"#;
    assert_eq!(filters("", ""), Some(0));
    assert_eq!(filters(r#" filterMode="1""#, ""), None);
    assert_eq!(filters(r#" filterMode="1""#, condition), Some(1));
}

/// A sheet with no outlining (no `<outlinePr>`, all `outlineLevel="0"`, as
/// LibreOffice emits) serializes byte-for-byte as before: no `outlinePr`,
/// `colOutlineLevels`, `colCollapsed`, `colHidden`, and no per-row
/// `outlineLevel` / `collapsed` / `hidden` keys.
#[test]
fn outline_free_sheet_is_wire_stable() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}">
                 <cols><col customWidth="1" min="1" max="1" width="22" outlineLevel="0" collapsed="0"/></cols>
                 <sheetData>
                   <row r="1" hidden="0" outlineLevel="0" collapsed="0"><c r="A1"/></row>
                 </sheetData>
               </worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("parses");
    let v = serde_json::to_value(&ws).unwrap();
    let obj = v.as_object().unwrap();
    assert!(!obj.contains_key("outlinePr"), "no outlinePr key");
    assert!(
        !obj.contains_key("colOutlineLevels"),
        "no colOutlineLevels key"
    );
    assert!(!obj.contains_key("colCollapsed"), "no colCollapsed key");
    assert!(!obj.contains_key("colHidden"), "no colHidden key");
    let row0 = &v["rows"][0];
    let row_obj = row0.as_object().unwrap();
    assert!(
        !row_obj.contains_key("outlineLevel"),
        "no row outlineLevel key"
    );
    assert!(!row_obj.contains_key("collapsed"), "no row collapsed key");
    assert!(!row_obj.contains_key("hidden"), "no row hidden key");
}
