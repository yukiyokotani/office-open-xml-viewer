//! Worksheet part (ECMA-376 §18.3.1.99): the row stream and the row-free shell.

use crate::cell_ref::{
    attr_bool, parse_cell_ref, parse_cell_ref_checked, parse_sqref, resolve_implicit_ordinal,
    SpreadsheetOrdinal,
};
use crate::color::parse_color;
use crate::conditional_format::{
    cf_guid, cf_ns_element, data_bar_axis, data_bar_lengths, standard_cf_link, time_period_formula,
    x14_cf_containers, x14_formula_phases, x14_formula_rule, X14DataBarFacts, X14_CF_NS, XM_CF_NS,
};
use crate::package::XlsxZip;
use crate::print_settings::parse_print_settings;
use crate::rels::parse_rels_map;
use crate::shared_formula::SharedFormulaCell;
use crate::shared_strings::parse_si_node;
use crate::sheet::{row_cell_content_utf8_bytes, WorksheetModelUsage};
use crate::types::*;
use crate::workbook::{last_column_style_by_column, WorkbookShared};
use crate::worksheet_cursor::{
    WorksheetCursorPull, WorksheetCursorTail, WORKSHEET_CURSOR_PULL_ROWS,
    WORKSHEET_CURSOR_TARGET_PROJECTED_BYTES,
};
use crate::worksheet_projector::StreamedSheetData;
use crate::{worksheet_projector, worksheet_reference};
use ooxml_common::depth::parse_guarded;
use ooxml_common::ns::{is_r_ns, is_x_ns};
use ooxml_common::resource::HardResourceLimitKind;
use ooxml_common::retained_package::{read_zip_string, FormatPackage};
use ooxml_common::xml_node::attr_flag;
use ooxml_common::xstring::{xstring, xstring_attr};
use std::collections::{BTreeMap, HashMap, HashSet};

/// Pending cell-hyperlink descriptors, awaiting rels resolution of the external
/// `r:id`. Each entry is `(col, row, rid, location, display)`:
/// - `rid`: the external relationship id (§18.3.1.47 `r:id`), if present.
/// - `location`: the inline internal target (§18.3.1.47 `location`) — a defined
///   name or cell ref like `Sheet1!A1`. No rels lookup required.
/// - `display`: the optional display text (§18.3.1.47 `display`).
///
/// A `<hyperlink>` may carry `rid`, `location`, or both, so both are optional.
pub(crate) type HyperlinkRids = Vec<(u32, u32, Option<String>, Option<String>, Option<String>)>;

/// Incrementally inflate and project one worksheet through the active package
/// operation. Rows are kept private and provisional until the projector emits
/// `Finished`; any XML, callback, or decoder failure drops the partial vector.
///
/// Decoder failures can be wrapped by quick-xml as an I/O error. Re-checking
/// the session at this trust boundary restores the canonical, latched resource
/// envelope instead of exposing quick-xml's wrapper text.
pub(crate) fn stream_sheet_data_from_archive(
    archive: &mut XlsxZip,
    part: &str,
    shared: &WorkbookShared,
    sheet_index: u32,
) -> Result<StreamedSheetData, String> {
    let policy = archive.worksheet_policy();
    let reporter = archive.operation()?.limit_reporter()?;
    let mut cursor = archive.open_worksheet_cursor(part, shared, sheet_index)?;
    let mut rows = Vec::new();
    let mut usage = WorksheetModelUsage::default();
    loop {
        match cursor.pull(
            WORKSHEET_CURSOR_PULL_ROWS,
            WORKSHEET_CURSOR_TARGET_PROJECTED_BYTES,
        ) {
            Ok(WorksheetCursorPull::Rows {
                rows: batch,
                projected_bytes,
            }) => {
                if !batch.is_empty() && projected_bytes == 0 {
                    return Err("worksheet cursor returned an unmeasured row batch".to_string());
                }
                let next_rows = usage
                    .rows
                    .checked_add(batch.len() as u64)
                    .ok_or_else(|| "worksheet row count overflow".to_string())?;
                let batch_cells = batch.iter().try_fold(0u64, |total, row| {
                    total
                        .checked_add(row.cells.len() as u64)
                        .ok_or_else(|| "worksheet cell count overflow".to_string())
                })?;
                let next_cells = usage
                    .cells
                    .checked_add(batch_cells)
                    .ok_or_else(|| "worksheet cell count overflow".to_string())?;
                let batch_strings =
                    row_cell_content_utf8_bytes(&batch, shared.shared_strings.as_ref())?;
                let next_strings = usage
                    .owned_utf8_bytes
                    .checked_add(batch_strings)
                    .ok_or_else(|| "worksheet string measurement overflow".to_string())?;
                // Per-archive adjustable limits are charged before `extend`.
                // They report configurable:true for both the default and an
                // override.
                reporter.observe_policy_limit(
                    HardResourceLimitKind::WorksheetModelRows,
                    Some(part),
                    policy.max_rows(),
                    next_rows,
                )?;
                reporter.observe_policy_limit(
                    HardResourceLimitKind::WorksheetModelCells,
                    Some(part),
                    policy.max_cells(),
                    next_cells,
                )?;
                reporter.observe_policy_limit(
                    HardResourceLimitKind::WorksheetCellContentOwnedUtf8Bytes,
                    Some(part),
                    policy.max_owned_utf8_bytes(),
                    next_strings,
                )?;
                usage.rows = next_rows;
                usage.cells = next_cells;
                usage.owned_utf8_bytes = next_strings;
                rows.extend(batch);
            }
            Ok(WorksheetCursorPull::Finished(tail)) => {
                archive.assert_healthy()?;
                return Ok(StreamedSheetData {
                    shell_xml: tail.shell_xml,
                    rows,
                    row_geometry: tail.row_geometry,
                });
            }
            Err(error) => {
                cursor.cancel();
                return Err(archive.assert_healthy().err().unwrap_or(error));
            }
        }
    }
}

#[cfg(test)]
fn parse_worksheet_with_shell(
    xml: &str,
    shared_strings: &[SharedString],
    theme_colors: &[String],
    name: &str,
) -> Result<(Worksheet, HyperlinkRids, String), String> {
    let streamed = worksheet_projector::stream_sheet_data(xml, shared_strings, theme_colors)?;
    parse_projected_worksheet(streamed, theme_colors, name)
}

pub(crate) fn parse_projected_worksheet(
    streamed: StreamedSheetData,
    theme_colors: &[String],
    name: &str,
) -> Result<(Worksheet, HyperlinkRids, String), String> {
    // Bound lexical nesting before constructing the worksheet shell DOM;
    // content errors cannot suppress a resource crossing.
    let doc = parse_guarded(&streamed.shell_xml).map_err(|e| e.to_string())?;

    let mut rows = streamed.rows;
    let mut col_widths: BTreeMap<u32, f64> = BTreeMap::new();
    // All authored width declarations in XML order. The boolean records
    // whether the declaration also needs the compact public wire form.
    let mut authored_col_widths: Vec<(crate::types::ColumnWidthRange, bool)> = Vec::new();
    let mut authored_col_styles: Vec<crate::types::ColumnStyleRange> = Vec::new();
    let worksheet_projector::AuthoredRowGeometry {
        heights: mut row_heights,
        unspecified_visible,
    } = streamed.row_geometry;
    // Outline (grouping) metadata — ECMA-376 §18.3.1.13 (col) / §18.3.1.73
    // (row) / §18.3.1.61 (outlinePr). Only non-default entries are recorded so
    // an outline-free sheet keeps empty maps / a `None` outlinePr (byte-stable
    // JSON, §CLAUDE "1px identical").
    let mut col_outline_levels: BTreeMap<u32, u8> = BTreeMap::new();
    let mut col_collapsed: BTreeMap<u32, bool> = BTreeMap::new();
    let mut col_hidden: BTreeMap<u32, bool> = BTreeMap::new();
    let mut outline_pr: Option<crate::types::OutlinePr> = None;
    let mut merge_cells: Vec<MergeCell> = Vec::new();
    let mut freeze_rows: u32 = 0;
    let mut freeze_cols: u32 = 0;
    // Fallback for an absent sheetFormatPr. 8.43 is this library's UI-width
    // choice, not a schema default: §18.3.1.81 supplies no value for an absent
    // element. A UI width counts content characters (Microsoft Support "Change
    // the column width and row height"), while a stored defaultColWidth
    // includes padding (§18.3.1.13). The number alone cannot tell them apart,
    // because an authored defaultColWidth="8.43" yields the same value. So
    // default_col_width_is_ui carries that one bit. It starts true and is
    // cleared by any recognized sheetFormatPr. The renderer encodes a flagged
    // value with the normative 5 px padding: 56/64/72 px at MDW 6/7/8, versus
    // 51/59/67 px as a stored width. This is a unit fix only. An application's
    // StandardWidth (observed 10 with Calibri 11, 65 pt native, on one Mac
    // Excel 16.113.3 install) remains a separate gap from the 54 pt (72 px at
    // MDW 8) this fix yields. It is not inferred from this file.
    let mut default_col_width = 8.43;
    let mut default_col_width_is_ui = true;
    let mut base_col_width: Option<u32> = None;
    // Policy fallback in points when sheetFormatPr is absent. §18.3.1.81
    // requires defaultRowHeight on a present element; it supplies no value
    // for an absent one. 15 pt = 20 CSS px at 96 DPI. Display uses 4/3, so
    // both this default and per-row `<row ht="…">` values share the
    // same units across the parser/renderer boundary.
    let mut default_row_height = 15.0;
    let mut default_row_height_custom = false;
    let mut rows_hidden_by_default = false;
    let mut conditional_formats: Vec<ConditionalFormat> = Vec::new();
    let mut show_zeros = true;
    let mut show_gridlines = true;
    let mut right_to_left = false;
    let mut tab_color: Option<String> = None;
    let mut auto_filter: Option<CellRange> = None;
    let mut active_filters: Vec<CellRange> = Vec::new();
    let mut filter_mode = false;
    let mut hyperlink_rids: HyperlinkRids = Vec::new();
    // ECMA-376 §18.3.1.73 (CT_Row, sml.xsd) makes `@r` on `<row>` optional with
    // no default; the spec does not spell out how an omitted value is resolved.
    // We follow the de-facto consumer convention (Excel, LibreOffice, SheetJS
    // agree; no competing interpretation exists): an r-less row is the previous
    // row's number + 1 (the first row is 1), and an explicit `@r` re-anchors
    // this counter. `prev_row_idx == 0` means "no row yet", so the first
    // implicit row lands at index 1.
    // MS-XLSX 2.6.27/2.6.30: only no-priority dataBar extensions link to
    // standard rules, whose cfvos SHOULD be ignored in favour of the linked
    // extension. Retain effective kinds/text, not equality-based precedence.
    // Library admission policy, not an Office uniqueness rule: multiple
    // standard rules referencing one extension would multiply its retained
    // body. Mark those links unsupported instead; work/storage stays linear
    // in the admitted XML and no shared formula body is copied per reference.
    let mut repeated_standard_links: HashMap<String, bool> = HashMap::new();
    for rule in doc
        .root_element()
        .children()
        .filter(|n| {
            n.is_element()
                && is_x_ns(n.tag_name().namespace())
                && n.tag_name().name() == "conditionalFormatting"
        })
        .flat_map(|n| {
            n.children().filter(|r| {
                r.is_element()
                    && is_x_ns(r.tag_name().namespace())
                    && r.tag_name().name() == "cfRule"
                    && r.attribute("type") == Some("dataBar")
            })
        })
    {
        if let (Some(id), _) = standard_cf_link(rule) {
            repeated_standard_links
                .entry(id)
                .and_modify(|repeated| *repeated = true)
                .or_insert(false);
        }
    }
    let x14_containers = x14_cf_containers(doc.root_element());
    let mut x14_data_bar_facts: HashMap<String, Option<X14DataBarFacts>> = HashMap::new();
    for x14_rule in x14_containers
        .iter()
        .flat_map(|n| n.children())
        .filter(|n| {
            cf_ns_element(*n, X14_CF_NS, "cfRule")
                && n.attribute("type") == Some("dataBar")
                && n.attribute("priority").is_none()
        })
    {
        let Some(id) = x14_rule.attribute("id").and_then(cf_guid) else {
            continue;
        };
        let mut facts = X14DataBarFacts {
            gradient: None,
            lengths: (None, None),
            axis: Default::default(),
            activity_formula: None,
            cfvos: Vec::new(),
            malformed: false,
        };
        let mut activity_count = 0;
        for formula in x14_rule
            .children()
            .filter(|n| cf_ns_element(*n, XM_CF_NS, "f"))
        {
            activity_count += 1;
            if activity_count == 1 {
                facts.activity_formula = Some(xstring(formula.text().unwrap_or("")));
            }
        }
        let mut bar_count = 0;
        for bar in x14_rule
            .children()
            .filter(|n| cf_ns_element(*n, X14_CF_NS, "dataBar"))
        {
            bar_count += 1;
            facts.gradient = bar
                .attribute("gradient")
                .map(|g| !(g == "0" || g == "false"));
            facts.lengths = data_bar_lengths(bar);
            facts.axis = data_bar_axis(bar, theme_colors);
            for cfvo in bar
                .children()
                .filter(|n| cf_ns_element(*n, X14_CF_NS, "cfvo"))
            {
                // The schema has exactly two cfvos. Do not copy unbounded
                // malformed extras; preserve rejection instead of truncating.
                if facts.cfvos.len() == 2 {
                    facts.malformed = true;
                    continue;
                }
                let mut formulas = cfvo.children().filter(|n| cf_ns_element(*n, XM_CF_NS, "f"));
                let kind = cfvo.attribute("type").unwrap_or("").to_string();
                let first_formula = formulas.next();
                // Formula thresholds are unsupported independently of their
                // text (MS-XLSX 2.7.9); retain kind/marker, never copy the body.
                let value = if kind == "formula" {
                    None
                } else {
                    first_formula.map(|f| xstring(f.text().unwrap_or("")))
                };
                if formulas.next().is_some() {
                    facts.malformed = true;
                }
                facts.cfvos.push((kind, value));
            }
        }
        facts.malformed |= bar_count != 1 || activity_count > 1 || facts.cfvos.len() != 2;
        use std::collections::hash_map::Entry;
        match x14_data_bar_facts.entry(id) {
            Entry::Vacant(e) => {
                e.insert(Some(facts));
            }
            Entry::Occupied(mut e) => {
                e.insert(None);
            }
        }
    }

    // Pre-scan worksheet-level extLst for x14:conditionalFormatting with
    // iconSet rules. Excel 2010+ stores custom icon sets (custom="1") here
    // with per-threshold `<x14:cfIcon iconSet="X" iconId="N"/>` overrides,
    // and cfvo values inside `<xm:f>` children instead of `val` attributes.
    // The sqref for x14 CF rules lives in a `<xm:sqref>` sibling.
    let mut x14_formats: Vec<ConditionalFormat> = Vec::new();
    for x14_cf in &x14_containers {
        let sqref: Vec<CellRange> = x14_cf
            .children()
            .find(|n| cf_ns_element(*n, XM_CF_NS, "sqref"))
            .and_then(|n| n.text())
            .map(parse_sqref)
            .unwrap_or_default();
        if sqref.is_empty() {
            continue;
        }
        let mut rules: Vec<CfRule> = Vec::new();
        for x14_rule in x14_cf
            .children()
            .filter(|n| cf_ns_element(*n, X14_CF_NS, "cfRule"))
        {
            // Present positive priority identifies a standalone rule; absent
            // priority extension records are represented only through a link.
            let Some(priority) = x14_rule
                .attribute("priority")
                .and_then(|s| s.parse::<i32>().ok())
                .filter(|p| *p > 0)
            else {
                continue;
            };
            let kind = x14_rule.attribute("type").unwrap_or("");
            let stop_if_true = attr_flag(&x14_rule, "stopIfTrue").unwrap_or(false);
            let phases = x14_formula_phases(x14_rule, kind);
            let icon_node = x14_rule
                .children()
                .find(|n| cf_ns_element(*n, X14_CF_NS, "iconSet"));
            if let Some(rule) =
                x14_formula_rule(x14_rule, kind, &sqref, priority, stop_if_true, theme_colors)
            {
                rules.push(rule);
                continue;
            }
            // Standalone data bars and color scales are not implemented, nor are
            // the kinds that are not a formula. Preserve only bounded formula
            // provenance; no raw formula/DXF copy, guessed formatting or false
            // stopIfTrue.
            // x14 formula thresholds have special MS-XLSX 2.7.9 semantics:
            // even a numeric literal is not a standard formula threshold.
            let unsupported_icon_threshold = icon_node.is_some_and(|icon| {
                icon.children()
                    .filter(|v| cf_ns_element(*v, X14_CF_NS, "cfvo"))
                    .any(|v| {
                        !matches!(
                            v.attribute("type"),
                            Some("min" | "max" | "num" | "percent" | "percentile")
                        )
                    })
            });
            if kind != "iconSet" || unsupported_icon_threshold || icon_node.is_none() {
                if phases != 0 || unsupported_icon_threshold {
                    rules.push(CfRule::Other {
                        kind: kind.to_string(),
                        priority,
                        stop_if_true,
                        unsupported_formula_phases: phases
                            | if unsupported_icon_threshold { 8 } else { 0 },
                    });
                }
                continue;
            }
            let icon_node = icon_node.expect("admitted iconSet child");
            let custom = attr_flag(&icon_node, "custom").unwrap_or(false);
            let icon_set_name = icon_node
                .attribute("iconSet")
                .unwrap_or(if custom { "" } else { "3TrafficLights1" })
                .to_string();
            let reverse = attr_flag(&icon_node, "reverse").unwrap_or(false);
            let mut cfvos: Vec<CfValue> = Vec::new();
            let mut custom_icons: Vec<CfIcon> = Vec::new();
            for ch in icon_node
                .children()
                .filter(|n| n.is_element() && n.tag_name().namespace() == Some(X14_CF_NS))
            {
                match ch.tag_name().name() {
                    "cfvo" => {
                        let kind = ch.attribute("type").unwrap_or("").to_string();
                        // x14:cfvo stores the value in `<xm:f>` child; attribute val fallback.
                        let value = ch
                            .children()
                            .find(|n| cf_ns_element(*n, XM_CF_NS, "f"))
                            .and_then(|n| n.text())
                            .map(xstring)
                            .or_else(|| xstring_attr(ch, "val"));
                        cfvos.push(CfValue { kind, value });
                    }
                    "cfIcon" => {
                        let set = ch.attribute("iconSet").unwrap_or("NoIcons").to_string();
                        let id = ch
                            .attribute("iconId")
                            .and_then(|s| s.parse().ok())
                            .unwrap_or(0);
                        custom_icons.push(CfIcon {
                            icon_set: set,
                            icon_id: id,
                        });
                    }
                    _ => {}
                }
            }
            rules.push(CfRule::IconSet {
                icon_set: icon_set_name,
                cfvos,
                reverse,
                priority,
                custom_icons: if custom { Some(custom_icons) } else { None },
                hide_value: attr_bool(&icon_node, "showValue") == Some(false),
                // [MS-XLSX] 2.6.27: the rule's own `xm:f` child (flagged by
                // `activePresent`) is its activity condition.
                active_formula: x14_rule
                    .children()
                    .find(|n| cf_ns_element(*n, XM_CF_NS, "f"))
                    .and_then(|n| n.text())
                    .map(xstring),
                // [MS-XLSX] x14:cfRule carries the same `stopIfTrue`.
                stop_if_true,
            });
        }
        if !rules.is_empty() {
            x14_formats.push(ConditionalFormat {
                sqref,
                rules,
                first_match: false,
            });
        }
    }

    for node in doc.descendants() {
        match node.tag_name().name() {
            "sheetFormatPr" if is_x_ns(node.tag_name().namespace()) => {
                // A present element, even with a malformed defaultColWidth,
                // means the default is stored-width (or base-derived), never
                // the UI-character fallback.
                default_col_width_is_ui = false;
                // ECMA-376 §18.3.1.81: baseColWidth describes implicit columns
                // only when the sheet does not supply defaultColWidth.
                // CT_SheetFormatPr (Strict and Transitional) declares
                // baseColWidth default="8": an omitted attribute on an existing
                // element means 8. A malformed explicit value stays None. When
                // the element itself is absent, the historical fallback above
                // stays in effect; attribute defaults do not create an element.
                if node.attribute("defaultColWidth").is_none() {
                    base_col_width = match node.attribute("baseColWidth") {
                        None => Some(8),
                        Some(s) => s.parse().ok(),
                    };
                }
                if let Some(v) = node
                    .attribute("defaultColWidth")
                    .and_then(|s| s.parse::<f64>().ok())
                    .filter(|value| value.is_finite() && *value >= 0.0)
                {
                    default_col_width = v;
                }
                // ECMA-376 §18.3.1.81 `defaultRowHeight` is the workbook
                // default row height in points. Always honor it when present
                // — `demo/sample-1` stores `defaultRowHeight="20.1"` (no
                // customHeight) and Excel uses that 20.1 pt as the default
                // for non-customized rows. `customHeight` is metadata about
                // how the height was set, not a gate on whether to honor it.
                if let Some(v) = node
                    .attribute("defaultRowHeight")
                    .and_then(|s| s.parse::<f64>().ok())
                    .filter(|value| value.is_finite() && *value >= 0.0)
                {
                    default_row_height = v;
                }
                default_row_height_custom = attr_bool(&node, "customHeight").unwrap_or(false);
                // ECMA-376 §18.3.1.81: zeroHeight makes unspecified rows hidden
                // by default. Keep this fact separate from defaultRowHeight:
                // explicit, non-hidden rows still use the authored default
                // height even when they omit @ht.
                rows_hidden_by_default = attr_bool(&node, "zeroHeight").unwrap_or(false);
            }
            "col" if is_x_ns(node.tag_name().namespace()) => {
                let custom = attr_bool(&node, "customWidth").unwrap_or(false);
                let hidden = attr_bool(&node, "hidden").unwrap_or(false);
                let authored_style = node
                    .attribute("style")
                    .and_then(|value| value.parse::<u32>().ok());
                let authored_width = node
                    .attribute("width")
                    .and_then(|s| s.parse::<f64>().ok())
                    .filter(|value| value.is_finite() && *value >= 0.0);
                // §18.3.1.13 outline metadata: `outlineLevel` (0-7) and the
                // summary-column `collapsed` flag. Recorded independently of the
                // width so a grouped column at the default width is still
                // surfaced to the gutter.
                let outline_level = node
                    .attribute("outlineLevel")
                    .and_then(|s| s.parse::<u8>().ok())
                    .unwrap_or(0)
                    .min(7);
                let collapsed = attr_bool(&node, "collapsed").unwrap_or(false);
                // ECMA-376 §18.3.1.13: `customWidth` records how the width was
                // established; it does not gate the authored `width` itself.
                // Also retain outline-only columns so their gutter metadata
                // reaches the viewer at the default width.
                let has_outline = outline_level > 0 || collapsed;
                if authored_width.is_none()
                    && authored_style.is_none()
                    && !custom
                    && !hidden
                    && !has_outline
                {
                    continue;
                }
                let min: u32 = node
                    .attribute("min")
                    .and_then(|s| s.parse().ok())
                    .unwrap_or(1)
                    .clamp(1, 16_384);
                let full_max: u32 = node
                    .attribute("max")
                    .and_then(|s| s.parse().ok())
                    .unwrap_or(min)
                    .clamp(1, 16_384);
                if full_max < min {
                    continue;
                }
                if let Some(style_index) = authored_style {
                    authored_col_styles.push(crate::types::ColumnStyleRange {
                        min,
                        max: full_max,
                        style_index,
                    });
                }
                let width: f64 = if hidden {
                    0.0
                } else {
                    authored_width.unwrap_or(default_col_width)
                };
                let point_max = full_max.min(min.saturating_add(255));
                let point_map_covers_width = (custom || hidden) && point_max == full_max;
                if hidden || authored_width.is_some() || custom {
                    authored_col_widths.push((
                        crate::types::ColumnWidthRange {
                            min,
                            max: full_max,
                            width,
                        },
                        !point_map_covers_width,
                    ));
                }
                // Keep the legacy point map for existing consumers while
                // bounding its wire size. Grid geometry applies the compact
                // full range first, then lets these point entries override it.
                let max = point_max;
                for c in min..=max {
                    // Only store a width entry when the column actually has a
                    // custom / hidden width; a default-width grouped column keeps
                    // the workbook default (no colWidths entry) so its rendered
                    // width is byte-identical to an ungrouped default column.
                    if custom || hidden {
                        col_widths.insert(c, width);
                    }
                    if outline_level > 0 {
                        col_outline_levels.insert(c, outline_level);
                    }
                    if collapsed {
                        col_collapsed.insert(c, true);
                    }
                    if hidden {
                        col_hidden.insert(c, true);
                    }
                }
            }
            "sheetView" if is_x_ns(node.tag_name().namespace()) => {
                show_zeros = attr_bool(&node, "showZeros").unwrap_or(true);
                show_gridlines = attr_bool(&node, "showGridLines").unwrap_or(true);
                // ECMA-376 §18.3.1.87 `rightToLeft` — mirrors the whole grid so
                // column A is on the right. Default false (left-to-right).
                right_to_left = attr_bool(&node, "rightToLeft").unwrap_or(false);
            }
            "outlinePr" if is_x_ns(node.tag_name().namespace()) => {
                // §18.3.1.61 `<sheetPr><outlinePr>`. Both flags default to true
                // (summary below/right of detail). `applyStyles` is out of scope.
                outline_pr = Some(crate::types::OutlinePr {
                    summary_below: attr_bool(&node, "summaryBelow").unwrap_or(true),
                    summary_right: attr_bool(&node, "summaryRight").unwrap_or(true),
                });
            }
            // §18.3.1.82: a filter is on. An advanced one leaves no other trace.
            "sheetPr" if is_x_ns(node.tag_name().namespace()) => {
                filter_mode = attr_bool(&node, "filterMode").unwrap_or(false);
            }
            "tabColor" if is_x_ns(node.tag_name().namespace()) => {
                tab_color = parse_color(&node, theme_colors);
            }
            "autoFilter" if is_x_ns(node.tag_name().namespace()) => {
                if let Some(r) = node.attribute("ref") {
                    let parts: Vec<&str> = r.split(':').collect();
                    auto_filter = if parts.len() == 2 {
                        let (left, top) = parse_cell_ref(parts[0]);
                        let (right, bottom) = parse_cell_ref(parts[1]);
                        Some(CellRange {
                            top,
                            left,
                            bottom,
                            right,
                        })
                    } else {
                        let (col, row) = parse_cell_ref(parts[0]);
                        Some(CellRange {
                            top: row,
                            left: col,
                            bottom: row,
                            right: col,
                        })
                    };
                    // Not that of a `customSheetView`.
                    if node.parent() == Some(doc.root_element())
                        && crate::table::has_condition(node)
                    {
                        active_filters.extend(auto_filter.clone());
                    }
                }
            }
            "hyperlinks" if is_x_ns(node.tag_name().namespace()) => {
                for hl in node.children() {
                    if !hl.is_element() || hl.tag_name().name() != "hyperlink" {
                        continue;
                    }
                    let Some(ref_str) = hl.attribute("ref") else {
                        continue;
                    };
                    // Only first cell of ref range
                    let ref_single = ref_str.split(':').next().unwrap_or(ref_str);
                    let (col, row) = parse_cell_ref(ref_single);
                    // §18.3.1.47: `r:id` is the external target (resolved later
                    // via rels); `location` is the inline internal target
                    // (defined name or cell ref). Either may be present — or
                    // both — so capture whichever exist and skip only when both
                    // are absent (nothing to navigate to).
                    let rid = hl
                        .attributes()
                        .find(|a| a.name() == "id" && is_r_ns(a.namespace()))
                        .map(|a| a.value().to_string());
                    let location = xstring_attr(hl, "location");
                    let display = xstring_attr(hl, "display");
                    if rid.is_some() || location.is_some() {
                        hyperlink_rids.push((col, row, rid, location, display));
                    }
                }
            }
            "pane" if is_x_ns(node.tag_name().namespace()) => {
                let state = node.attribute("state").unwrap_or("");
                if state == "frozen" || state == "frozenSplit" {
                    freeze_rows = node
                        .attribute("ySplit")
                        .and_then(|s| s.parse::<f64>().ok())
                        .map(|v| (v as u32).min(1_048_576))
                        .unwrap_or(0);
                    freeze_cols = node
                        .attribute("xSplit")
                        .and_then(|s| s.parse::<f64>().ok())
                        .map(|v| (v as u32).min(16_384))
                        .unwrap_or(0);
                }
            }
            "mergeCell" if is_x_ns(node.tag_name().namespace()) => {
                // ST_Ref (§18.3.1.55): both corners must be real grid cells
                // (A1..XFD1048576). An out-of-grid corner such as
                // `ZZZZZZ4294967295` is not a cell reference, so it is not a
                // merge; accepting it would hand renderers and the markdown
                // projection a range far outside any worksheet.
                if let Some(range) = node
                    .attribute("ref")
                    .filter(|r| r.split(':').count() == 2)
                    .and_then(worksheet_reference::parse_a1_range)
                {
                    merge_cells.push(MergeCell {
                        top: range.top,
                        left: range.left,
                        bottom: range.bottom,
                        right: range.right,
                    });
                }
            }
            "conditionalFormatting"
                if is_x_ns(node.tag_name().namespace())
                    && node.parent() == Some(doc.root_element()) =>
            {
                let sqref = node.attribute("sqref").map(parse_sqref).unwrap_or_default();
                let mut rules: Vec<CfRule> = Vec::new();
                for cf in node.children() {
                    if !cf.is_element()
                        || !is_x_ns(cf.tag_name().namespace())
                        || cf.tag_name().name() != "cfRule"
                    {
                        continue;
                    }
                    let kind = cf.attribute("type").unwrap_or("").to_string();
                    let priority: i32 = cf
                        .attribute("priority")
                        .and_then(|s| s.parse().ok())
                        .unwrap_or(0);
                    let dxf_id: Option<u32> = cf.attribute("dxfId").and_then(|s| s.parse().ok());
                    // §18.3.1.10 `stopIfTrue` (xsd:boolean, default false),
                    // kept for every rule type (see `CfRule`).
                    let stop_if_true = attr_flag(&cf, "stopIfTrue").unwrap_or(false);
                    // colorScale / dataBar / iconSet: an optional `<formula>`
                    // is the rule's activity condition (see `CfRule`).
                    let mut active_formula = cf
                        .children()
                        .find(|n| {
                            n.is_element()
                                && is_x_ns(n.tag_name().namespace())
                                && n.tag_name().name() == "formula"
                        })
                        .and_then(|n| n.text())
                        .map(xstring);
                    match kind.as_str() {
                        "cellIs" => {
                            let operator = cf.attribute("operator").unwrap_or("equal").to_string();
                            let formulas: Vec<String> = cf
                                .children()
                                .filter(|n| {
                                    n.is_element()
                                        && is_x_ns(n.tag_name().namespace())
                                        && n.tag_name().name() == "formula"
                                })
                                .filter_map(|n| n.text().map(xstring))
                                .collect();
                            rules.push(CfRule::CellIs {
                                operator,
                                formulas,
                                dxf_id,
                                dxf: None,
                                priority,
                                stop_if_true,
                            });
                        }
                        "expression" | "containsBlanks" | "notContainsBlanks" | "containsText"
                        | "notContainsText" | "beginsWith" | "endsWith" | "containsErrors"
                        | "notContainsErrors" | "timePeriod" => {
                            // For `containsBlanks`/`containsText`/`timePeriod` etc.,
                            // Excel serializes an equivalent boolean formula (e.g.
                            // `LEN(TRIM(C8))>0`) as the rule's `<formula>` child
                            // (ECMA-376 §18.3.1.10). Evaluate as an expression rule.
                            let period = cf
                                .attribute("timePeriod")
                                .filter(|_| kind == "timePeriod")
                                .and_then(|period| time_period_formula(period, &sqref));
                            let formula = period.unwrap_or_else(|| {
                                cf.children()
                                    .find(|n| {
                                        n.is_element()
                                            && is_x_ns(n.tag_name().namespace())
                                            && n.tag_name().name() == "formula"
                                    })
                                    .and_then(|n| n.text())
                                    .map(xstring)
                                    .unwrap_or_default()
                            });
                            rules.push(CfRule::Expression {
                                formula,
                                dxf_id,
                                dxf: None,
                                priority,
                                stop_if_true,
                            });
                        }
                        "colorScale" => {
                            let scale = cf.children().find(|n| {
                                n.is_element()
                                    && is_x_ns(n.tag_name().namespace())
                                    && n.tag_name().name() == "colorScale"
                            });
                            let mut stop_values: Vec<(String, Option<String>)> = Vec::new();
                            let mut stop_colors: Vec<String> = Vec::new();
                            if let Some(scale_node) = scale {
                                for child in scale_node
                                    .children()
                                    .filter(|n| n.is_element() && is_x_ns(n.tag_name().namespace()))
                                {
                                    match child.tag_name().name() {
                                        "cfvo" => {
                                            stop_values.push((
                                                child
                                                    .attribute("type")
                                                    .unwrap_or("num")
                                                    .to_string(),
                                                xstring_attr(child, "val"),
                                            ));
                                        }
                                        "color" => {
                                            stop_colors.push(
                                                parse_color(&child, theme_colors)
                                                    .unwrap_or_else(|| "#FFFFFF".to_string()),
                                            );
                                        }
                                        _ => {}
                                    }
                                }
                            }
                            let stops: Vec<CfStop> = stop_values
                                .into_iter()
                                .enumerate()
                                .map(|(i, (kind, value))| CfStop {
                                    kind,
                                    value,
                                    color: stop_colors
                                        .get(i)
                                        .cloned()
                                        .unwrap_or_else(|| "#FFFFFF".to_string()),
                                })
                                .collect();
                            rules.push(CfRule::ColorScale {
                                stops,
                                priority,
                                active_formula,
                                stop_if_true,
                            });
                        }
                        "dataBar" => {
                            let bar = cf.children().find(|n| {
                                n.is_element()
                                    && is_x_ns(n.tag_name().namespace())
                                    && n.tag_name().name() == "dataBar"
                            });
                            let mut cfvos: Vec<(String, Option<String>)> = Vec::new();
                            let mut color = "#638EC6".to_string();
                            if let Some(bar_node) = bar {
                                for child in bar_node
                                    .children()
                                    .filter(|n| n.is_element() && is_x_ns(n.tag_name().namespace()))
                                {
                                    match child.tag_name().name() {
                                        "cfvo" => {
                                            cfvos.push((
                                                child
                                                    .attribute("type")
                                                    .unwrap_or("min")
                                                    .to_string(),
                                                xstring_attr(child, "val"),
                                            ));
                                        }
                                        "color" => {
                                            if let Some(c) = parse_color(&child, theme_colors) {
                                                color = c;
                                            }
                                        }
                                        _ => {}
                                    }
                                }
                            }
                            let mut gradient = true;
                            let mut axis = None;
                            // Excel takes the lengths of the extension, else
                            // those of the rule, else 10 and 90 (Windows PDF
                            // of bars with each written and absent).
                            let mut lengths = bar.map(data_bar_lengths).unwrap_or_default();
                            let (link, multiple_ids) = standard_cf_link(cf);
                            let ambiguous_link = multiple_ids
                                || link.as_ref().is_some_and(|id| {
                                    repeated_standard_links.get(id) == Some(&true)
                                });
                            let linked_facts =
                                link.as_ref().and_then(|id| x14_data_bar_facts.get(id));
                            let mut ext_threshold_formula =
                                ambiguous_link || matches!(linked_facts, Some(None));
                            if let Some(Some(facts)) = linked_facts.filter(|_| !ambiguous_link) {
                                gradient = facts.gradient.unwrap_or(true);
                                axis = Some(facts.axis.clone());
                                lengths =
                                    (facts.lengths.0.or(lengths.0), facts.lengths.1.or(lengths.1));
                                // Effective extension facts, MS-XLSX 2.6.30;
                                // never fall back to a stale standard threshold.
                                cfvos.clone_from(&facts.cfvos);
                                active_formula.clone_from(&facts.activity_formula);
                                ext_threshold_formula |= facts.malformed
                                    || facts.cfvos.iter().any(|(kind, _)| kind == "formula");
                            }
                            if ambiguous_link
                                || matches!(linked_facts, Some(None))
                                || linked_facts
                                    .is_some_and(|f| f.as_ref().is_some_and(|v| v.malformed))
                            {
                                // Ambiguous/malformed facts cannot prove the
                                // standard activity inactive. Preserve a reached
                                // unsupported boundary, without selecting one.
                                rules.push(CfRule::Other {
                                    kind: "dataBar".into(),
                                    priority,
                                    stop_if_true,
                                    unsupported_formula_phases: 8,
                                });
                                continue;
                            }
                            let min = cfvos
                                .first()
                                .map(|(k, v)| CfValue {
                                    kind: k.clone(),
                                    value: v.clone(),
                                })
                                .unwrap_or(CfValue {
                                    kind: "min".into(),
                                    value: None,
                                });
                            let max = cfvos
                                .get(1)
                                .map(|(k, v)| CfValue {
                                    kind: k.clone(),
                                    value: v.clone(),
                                })
                                .unwrap_or(CfValue {
                                    kind: "max".into(),
                                    value: None,
                                });
                            let lengths = (lengths.0.unwrap_or(10), lengths.1.unwrap_or(90));
                            rules.push(CfRule::DataBar {
                                color,
                                min,
                                max,
                                lengths: (lengths != (0, 100)).then_some(lengths),
                                axis,
                                priority,
                                gradient,
                                hide_value: bar
                                    .is_some_and(|n| attr_bool(&n, "showValue") == Some(false)),
                                active_formula,
                                ext_threshold_formula,
                                stop_if_true,
                            });
                        }
                        "top10" => {
                            let top = !attr_flag(&cf, "bottom").unwrap_or(false);
                            let percent = attr_flag(&cf, "percent").unwrap_or(false);
                            let rank = cf
                                .attribute("rank")
                                .and_then(|s| s.parse().ok())
                                .unwrap_or(10);
                            rules.push(CfRule::Top10 {
                                top,
                                percent,
                                rank,
                                dxf_id,
                                priority,
                                stop_if_true,
                            });
                        }
                        "aboveAverage" => {
                            let above_average = cf
                                .attribute("aboveAverage")
                                .map(|v| v != "0")
                                .unwrap_or(true);
                            // ECMA-376 §18.3.1.10: `equalAverage` (default
                            // false) and `stdDev` (optional, number of
                            // standard deviations for the band threshold).
                            let equal_average = attr_flag(&cf, "equalAverage").unwrap_or(false);
                            let std_dev = cf
                                .attribute("stdDev")
                                .and_then(|v| v.parse::<u32>().ok())
                                .filter(|&n| n > 0);
                            rules.push(CfRule::AboveAverage {
                                above_average,
                                equal_average,
                                std_dev,
                                dxf_id,
                                priority,
                                stop_if_true,
                            });
                        }
                        "iconSet" => {
                            let icon_set_node = cf.children().find(|n| {
                                n.is_element()
                                    && is_x_ns(n.tag_name().namespace())
                                    && n.tag_name().name() == "iconSet"
                            });
                            let icon_set = icon_set_node
                                .and_then(|n| n.attribute("iconSet"))
                                .unwrap_or("3TrafficLights1")
                                .to_string();
                            let reverse = icon_set_node
                                .and_then(|n| attr_flag(&n, "reverse"))
                                .unwrap_or(false);
                            let cfvos: Vec<CfValue> = icon_set_node
                                .map(|n| {
                                    n.children()
                                        .filter(|c| c.is_element() && c.tag_name().name() == "cfvo")
                                        .map(|c| CfValue {
                                            kind: c
                                                .attribute("type")
                                                .unwrap_or("percent")
                                                .to_string(),
                                            value: xstring_attr(c, "val"),
                                        })
                                        .collect()
                                })
                                .unwrap_or_default();
                            rules.push(CfRule::IconSet {
                                icon_set,
                                cfvos,
                                reverse,
                                priority,
                                custom_icons: None,
                                hide_value: icon_set_node
                                    .is_some_and(|n| attr_bool(&n, "showValue") == Some(false)),
                                active_formula,
                                stop_if_true,
                            });
                        }
                        other => {
                            rules.push(CfRule::Other {
                                kind: other.to_string(),
                                // Provenance, not new rule semantics: report a
                                // directly authored formula of an unimplemented
                                // non-scale kind; no formula body copy.
                                unsupported_formula_phases: u8::from(cf.children().any(|n| {
                                    n.is_element()
                                        && is_x_ns(n.tag_name().namespace())
                                        && n.tag_name().name() == "formula"
                                })),
                                priority,
                                stop_if_true,
                            });
                        }
                    }
                }
                conditional_formats.push(ConditionalFormat {
                    sqref,
                    rules,
                    first_match: false,
                });
            }
            _ => {}
        }
    }

    // Resolve the effective width of every sheet column once, from the last
    // declaration backwards. The successor DSU skips columns already claimed
    // by a later declaration, bounding work by declarations + 16,384 columns
    // rather than declarations × range length.
    let mut resolved_widths: Vec<Option<f64>> = vec![None; 16_385];
    let mut successor: Vec<usize> = (0..=16_385).collect();
    fn find_unassigned(successor: &mut [usize], start: usize) -> usize {
        let mut root = start;
        while successor[root] != root {
            root = successor[root];
        }
        let mut index = start;
        while successor[index] != index {
            let next = successor[index];
            successor[index] = root;
            index = next;
        }
        root
    }
    for (range, _) in authored_col_widths.iter().rev() {
        let mut index = find_unassigned(&mut successor, range.min as usize);
        while index <= range.max as usize {
            resolved_widths[index] = Some(range.width);
            successor[index] = find_unassigned(&mut successor, index + 1);
            index = successor[index];
        }
    }
    // Keep the legacy point map for existing consumers, but normalize its
    // entries to the final XML document-order result. Live edits still mutate
    // these points and therefore override compact ranges in grid geometry.
    for (index, width) in &mut col_widths {
        if let Some(resolved) = resolved_widths[*index as usize] {
            *width = resolved;
        }
    }
    let col_width_ranges = authored_col_widths
        .into_iter()
        .filter_map(|(range, compact)| compact.then_some(range))
        .collect();

    // ECMA-376 §18.3.1.13: a column style is the default XF for cells in that
    // column. Resolve it onto sparse authored cells only after every `<col>`
    // declaration is known; an explicit `c/@s="0"` remains `Some(0)` and wins.
    // The last declaration covering a column wins, as before; resolving it
    // once per column keeps this linear in cells plus declarations.
    let column_styles = last_column_style_by_column(&authored_col_styles);
    for row in &mut rows {
        for cell in &mut row.cells {
            if cell.style_index.is_some() {
                continue;
            }
            cell.style_index = column_styles.get(cell.col as usize).copied().flatten();
        }
    }

    conditional_formats.extend(x14_formats);

    if rows_hidden_by_default {
        // ECMA-376 §18.3.1.81 `zeroHeight` hides only *unspecified* rows. An
        // explicit, visible `<row>` without `@ht` keeps the authored default
        // band. The bounded cursor has already emitted (and dropped) its rows
        // by the time this shell is parsed, so the band is resolved from the
        // row-geometry facts recorded while streaming, never from `rows`.
        // This keeps the full, cursor and preview paths identical regardless
        // of where `sheetFormatPr` appears. `row.height` stays the authored
        // `@ht` fact; the renderer's auto-fit already treats a `rowHeights`
        // entry as authoritative.
        let visible_default_height = default_row_height;
        for &(first, last) in &unspecified_visible {
            for index in first..=last {
                row_heights.insert(index, visible_default_height);
            }
        }
        // Unspecified rows remain hidden. The sparse grid axis represents the
        // hidden default as zero while the explicit rows above are positive
        // custom bands, so it can jump over arbitrarily large hidden spans.
        default_row_height = 0.0;
    }

    let data_validations = parse_data_validations(doc.root_element());
    let print_settings = parse_print_settings(doc.root_element());

    let worksheet = Worksheet {
        name: name.to_string(),
        is_chart_sheet: false,
        is_dialog_sheet: false,
        rows,
        col_widths,
        col_width_ranges,
        col_style_ranges: authored_col_styles,
        row_heights,
        col_outline_levels,
        col_collapsed,
        col_hidden,
        default_col_width,
        base_col_width,
        default_col_width_is_ui,
        default_row_height,
        default_row_height_custom,
        merge_cells: without_repeated_merge_ranges(merge_cells),
        freeze_rows,
        freeze_cols,
        conditional_formats,
        images: Vec::new(),
        charts: Vec::new(),
        shape_groups: Vec::new(),
        show_zeros,
        show_gridlines,
        right_to_left,
        outline_pr,
        print_settings,
        tab_color,
        auto_filter,
        active_filters: (!filter_mode || !active_filters.is_empty()).then_some(active_filters),
        formula_sheets: Vec::new(),
        hyperlinks: Vec::new(),
        comment_refs: Vec::new(),
        comments: Vec::new(),
        data_validations,
        defined_names: Vec::new(),
        tables: Vec::new(),
        slicers: Vec::new(),
        pivot_tables: Vec::new(),
        pivot_diagnostics: Vec::new(),
        sparkline_groups: Vec::new(),
        default_font_family: None,
        default_font_size: None,
        default_font_bold: None,
        default_font_italic: None,
        default_font_family_class: None,
        default_font_charset: None,
        default_font_scheme: None,
        normal_font_size: None,
        theme_japanese_major_font: None,
        theme_japanese_minor_font: None,
        // Set by `parse_sheet_with` from the workbook-level `<workbookPr
        // date1904>` (ECMA-376 §18.2.28); a bare `parse_worksheet` (tests)
        // defaults to the 1900 date system.
        date1904: false,
        // A successfully parsed sheet carries no error (RB7). Only the
        // `Worksheet::placeholder` path sets this.
        parse_error: None,
    };
    // `doc` borrows the shell. End that borrow before moving the small shell to
    // ancillary OLE/sparkline readers so they never rebuild a DOM over the
    // original, potentially huge `sheetData`.
    drop(doc);
    Ok((worksheet, hyperlink_rids, streamed.shell_xml))
}

/// Parse the terminal worksheet shell without pretending that it is a full
/// row-bearing stream product. Production cursors have already emitted and
/// dropped every row; only row-height metadata remains part of shell parsing.
pub(crate) fn parse_projected_worksheet_tail(
    tail: WorksheetCursorTail,
    theme_colors: &[String],
    name: &str,
) -> Result<(Worksheet, HyperlinkRids, String), String> {
    parse_projected_worksheet(
        StreamedSheetData {
            shell_xml: tail.shell_xml,
            rows: Vec::new(),
            row_geometry: tail.row_geometry,
        },
        theme_colors,
        name,
    )
}

#[cfg(test)]
pub(crate) fn parse_worksheet(
    xml: &str,
    shared_strings: &[SharedString],
    theme_colors: &[String],
    name: &str,
) -> Result<(Worksheet, HyperlinkRids), String> {
    parse_worksheet_with_shell(xml, shared_strings, theme_colors, name)
        .map(|(worksheet, hyperlinks, _shell)| (worksheet, hyperlinks))
}

/// §18.3.1.55 lists the merged ranges and does not define a repeated
/// `<mergeCell>`; a repeat of an identical (corner-normalized) range names no
/// new cells, so it is dropped (#1958: thousands of repeats of one large
/// range otherwise multiply every per-range consumer's work). The LAST
/// occurrence is kept, in place: consumers that key ranges by top-left cell
/// let a later range win (the renderer's anchor map), and keeping each
/// range's last position preserves which range wins and the order in which
/// distinct ranges are painted. Distinct overlapping ranges stay as authored;
/// consumers resolve them by coverage (`buildMergeCoverageIndex`, markdown
/// `clear_merge_continuation_cells`).
fn without_repeated_merge_ranges(merge_cells: Vec<MergeCell>) -> Vec<MergeCell> {
    let mut seen: HashSet<(u32, u32, u32, u32)> = HashSet::with_capacity(merge_cells.len());
    let mut kept: Vec<MergeCell> = merge_cells
        .into_iter()
        .rev()
        .filter(|m| seen.insert((m.top, m.left, m.bottom, m.right)))
        .collect();
    kept.reverse();
    kept
}

/// ECMA-376 §18.3.1.32 — extracts `<dataValidations>` rules from the sheet
/// XML root. Returns an empty vec when the element is absent.
fn parse_data_validations(ws_root: roxmltree::Node<'_, '_>) -> Vec<DataValidation> {
    let mut out: Vec<DataValidation> = Vec::new();
    let Some(dvs) = ws_root
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "dataValidations")
    else {
        return out;
    };
    for dv in dvs
        .children()
        .filter(|n| n.is_element() && n.tag_name().name() == "dataValidation")
    {
        let sqref = dv.attribute("sqref").unwrap_or("").to_string();
        if sqref.is_empty() {
            continue;
        }
        let validation_type = dv.attribute("type").map(String::from);
        let operator = dv.attribute("operator").map(String::from);
        let allow_blank = dv
            .attribute("allowBlank")
            .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
            .unwrap_or(false);
        let prompt_title = xstring_attr(dv, "promptTitle").filter(|s| !s.is_empty());
        let prompt = xstring_attr(dv, "prompt").filter(|s| !s.is_empty());
        let error_title = xstring_attr(dv, "errorTitle").filter(|s| !s.is_empty());
        let error_message = xstring_attr(dv, "error").filter(|s| !s.is_empty());

        let mut formula1: Option<String> = None;
        let mut formula2: Option<String> = None;
        for child in dv.children().filter(|n| n.is_element()) {
            match child.tag_name().name() {
                "formula1" => formula1 = child.text().map(xstring).filter(|s| !s.is_empty()),
                "formula2" => formula2 = child.text().map(xstring).filter(|s| !s.is_empty()),
                _ => {}
            }
        }

        out.push(DataValidation {
            sqref,
            validation_type,
            operator,
            formula1,
            formula2,
            allow_blank,
            prompt_title,
            prompt,
            error_title,
            error_message,
        });
    }
    out
}

/// Resolve hyperlink rIds to URLs from the sheet rels file.
pub(crate) fn load_hyperlinks(
    archive: &mut XlsxZip,
    sheet_path: &str,
    hyperlink_rids: HyperlinkRids,
) -> Vec<Hyperlink> {
    if hyperlink_rids.is_empty() {
        return Vec::new();
    }
    // Only read the sheet rels part when at least one hyperlink carries an
    // external `r:id`. A worksheet whose hyperlinks are all internal
    // (`location`-only) needs no rels lookup (§18.3.1.47).
    let needs_rels = hyperlink_rids.iter().any(|(_, _, rid, _, _)| rid.is_some());
    let rels = if needs_rels {
        match sheet_path.rsplit_once('/') {
            Some((sheet_dir, sheet_file)) => {
                let rels_path = format!("xl/{}/_rels/{}.rels", sheet_dir, sheet_file);
                read_zip_string(archive, &rels_path)
                    .ok()
                    .map(|xml| parse_rels_map(&xml))
                    .unwrap_or_default()
            }
            None => Default::default(),
        }
    } else {
        Default::default()
    };
    hyperlink_rids
        .into_iter()
        .map(|(col, row, rid, location, display)| Hyperlink {
            col,
            row,
            url: rid.as_deref().and_then(|r| rels.get(r).cloned()),
            location,
            display,
        })
        .collect()
}

pub(crate) fn parse_row_cells(
    row_node: &roxmltree::Node,
    // The resolved 1-based row number of the containing `<row>`. Used as the row
    // coordinate for any `<c>` that omits its own `@r` (optional per ECMA-376
    // §18.3.1.4 / CT_Cell in sml.xsd).
    row_index: u32,
    // ECMA-376 §18.3.1.73 `<row ph>` — the row-level furigana display toggle.
    // A cell inherits this when it does not carry its own `<c ph>` (see the
    // `show_phonetic` resolution below).
    row_ph: bool,
    // Shared-string cells now ship an `si` reference (resolved consumer-side),
    // so this table is no longer read here. Kept in the signature for symmetry
    // with `parse_worksheet`'s threading; prefixed `_` to silence the warning.
    _shared_strings: &[SharedString],
    theme_colors: &[String],
    shared_formulas: &mut Vec<SharedFormulaCell>,
    date1904: bool,
) -> Result<Vec<Cell>, String> {
    let mut cells = Vec::new();
    // ECMA-376 §18.3.1.4 (CT_Cell, sml.xsd) makes `@r` on `<c>` optional with no
    // default; the spec does not spell out how an omitted value is resolved. We
    // follow the de-facto consumer convention (Excel, LibreOffice, SheetJS
    // agree; no competing interpretation exists): an r-less cell takes the
    // column after the previous cell in this row (the first cell starts at
    // column A / 1), and an explicit `@r` re-anchors this running column so
    // subsequent omitted cells continue from it. `prev_col == 0` means "no cell
    // yet", so the first implicit cell lands at column 1.
    let mut prev_col: u32 = 0;
    for c_node in row_node.children() {
        if c_node.tag_name().name() != "c" || !is_x_ns(c_node.tag_name().namespace()) {
            continue;
        }
        // An explicit `@r` re-anchors the running column; an omitted one takes
        // the previous cell's column + 1 and inherits the row's resolved index.
        // Both cases update `prev_col` via the shared primitive so this and the
        // sparkline data path (`extract_range_values`) cannot drift.
        let (col, row) = match c_node.attribute("r") {
            Some(cell_ref) => {
                let (raw_col, raw_row) = parse_cell_ref_checked(cell_ref)?;
                let col = resolve_implicit_ordinal(
                    Some(raw_col),
                    &mut prev_col,
                    SpreadsheetOrdinal::Column,
                )?;
                let mut row_anchor = 0;
                let row = resolve_implicit_ordinal(
                    Some(raw_row),
                    &mut row_anchor,
                    SpreadsheetOrdinal::Row,
                )?;
                (col, row)
            }
            None => (
                resolve_implicit_ordinal(None, &mut prev_col, SpreadsheetOrdinal::Column)?,
                row_index,
            ),
        };
        let cell_type = c_node.attribute("t").unwrap_or("");
        let style_index: Option<u32> = c_node.attribute("s").and_then(|s| s.parse().ok());

        // Inline string: <c t="inlineStr"><is>...</is></c>
        let is_node = c_node.children().find(|n| n.tag_name().name() == "is");

        // Formula text, if any (<f>…</f>). Carried as information only; the
        // renderer never calculates it and always shows the cached <v>.
        let formula_node = c_node
            .children()
            .find(|n| n.tag_name().name() == "f" && is_x_ns(n.tag_name().namespace()));
        if let Some(shared) =
            formula_node.and_then(|node| SharedFormulaCell::read(cells.len(), node))
        {
            shared_formulas.push(shared);
        }
        let formula = formula_node
            .and_then(|n| n.text())
            .map(|s| xstring(s.trim()))
            .filter(|s| !s.is_empty());

        let v_node = c_node.children().find(|n| n.tag_name().name() == "v");

        // ECMA-376 §§18.3.1.4/.96: CT_Cell permits an absent <v>, while
        // a present string cache can contain empty ST_Xstring text. Preserve
        // that value for cached-only consumers (COUNTA/ISBLANK); never infer
        // a missing cache from <f>, including shared-formula followers.
        let value = if cell_type == "inlineStr" {
            match is_node {
                Some(is) => {
                    let ss = parse_si_node(&is, theme_colors);
                    CellValue::Text {
                        text: ss.text,
                        runs: ss.runs,
                        phonetic_runs: ss.phonetic_runs,
                        phonetic_pr: ss.phonetic_pr,
                        explicit_breaks: false,
                    }
                }
                None => CellValue::Empty,
            }
        } else {
            cached_cell_value(cell_type, v_node.map(|n| n.text().unwrap_or("")), date1904)
        };

        // Furigana display resolves as `cell/@ph ?? row/@ph ?? false`:
        // - ECMA-376 §18.3.1.4 `<c ph>` — per-cell toggle, wins when present
        //   (including an explicit `ph="0"` that overrides an enabled row).
        // - ECMA-376 §18.3.1.73 `<row ph>` — inherited when the cell omits `@ph`.
        // - otherwise the schema default (false): a cell whose String Item
        //   carries `<rPh>` runs still shows NO furigana unless opted in.
        let show_phonetic = attr_bool(&c_node, "ph").unwrap_or(row_ph);

        cells.push(Cell {
            col,
            row,
            value,
            style_index,
            formula,
            show_phonetic,
        });
    }
    Ok(cells)
}

/// Parse an ISO 8601 date or date-time (`t="d"`, ECMA-376 §18.18.11) into an
/// Excel serial date-time (§18.17.4.1), matching `utcDateToExcelSerial` for
/// whole dates and acting as the exact inverse of `excelSerialToUtcDate` in
/// `packages/core/src/excel-date.ts` (including keeping `1900-02-28` times on
/// day `59.x` rather than the phantom leap day `60.x`).
///
/// Normative ECMA-376 §18.17.4.1 writes timezone-naive `YYYY-MM-DD` and
/// `YYYY-MM-DDThh:mm[:ss[.frac]]` values (years `0001..=9999`). As a
/// compatibility policy for JS/ISO-8601 producers (e.g. `Date.toISOString()`),
/// a single trailing `Z` is also accepted as a literal wall-clock date/time.
/// Numeric timezone offsets (`+08:00`, `-05:00`), time-only values (`12:30:00`),
/// invalid calendar dates (`0000-01-01`, `1900-02-29`, `2023-02-29`),
/// out-of-range clock fields and dates before the workbook's epoch
/// intentionally return `None` so the cell falls back to literal text without
/// guessing.
fn parse_iso_date_to_excel_serial(text: &str, date1904: bool) -> Option<f64> {
    let parse_digits = |slice: &[u8]| -> Option<u32> {
        let mut value = 0u32;
        for &b in slice {
            if !b.is_ascii_digit() {
                return None;
            }
            value = value * 10 + u32::from(b - b'0');
        }
        Some(value)
    };

    // Strip at most one trailing 'Z' (UTC designator). Timezone offsets like
    // `+08:00` or `-05:00` remain in `bytes` and fail validation below.
    let bytes = text.as_bytes();
    let bytes = bytes.strip_suffix(b"Z").unwrap_or(bytes);
    if bytes.len() < 10 || bytes[4] != b'-' || bytes[7] != b'-' {
        return None;
    }

    let year = i64::from(parse_digits(&bytes[0..4])?);
    let month = parse_digits(&bytes[5..7])?;
    let day = parse_digits(&bytes[8..10])?;
    if year == 0 || !(1..=12).contains(&month) {
        return None;
    }
    let is_leap = (year % 4 == 0 && year % 100 != 0) || year % 400 == 0;
    let max_day = match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 => {
            if is_leap {
                29
            } else {
                28
            }
        }
        _ => return None,
    };
    if day < 1 || day > max_day {
        return None;
    }

    let rest = &bytes[10..];
    let time_fraction = if rest.is_empty() {
        0.0
    } else {
        if rest.len() < 6 || rest[0] != b'T' || rest[3] != b':' {
            return None;
        }
        let hour = parse_digits(&rest[1..3])?;
        let minute = parse_digits(&rest[4..6])?;
        if hour >= 24 || minute >= 60 {
            return None;
        }
        let mut second = 0u32;
        let mut nanos = 0u64;
        let tail = &rest[6..];
        if !tail.is_empty() {
            if tail.len() < 3 || tail[0] != b':' {
                return None;
            }
            second = parse_digits(&tail[1..3])?;
            if second >= 60 {
                return None;
            }
            let frac = &tail[3..];
            if !frac.is_empty() {
                if frac.len() < 2 || frac[0] != b'.' {
                    return None;
                }
                let digits = &frac[1..];
                if !digits.iter().all(u8::is_ascii_digit) {
                    return None;
                }
                let mut scale = 100_000_000u64;
                for &b in digits.iter().take(9) {
                    nanos += u64::from(b - b'0') * scale;
                    scale /= 10;
                }
            }
        }
        let total_nanos = (u64::from(hour) * 3600 + u64::from(minute) * 60 + u64::from(second))
            * 1_000_000_000
            + nanos;
        total_nanos as f64 / 86_400_000_000_000.0
    };

    // Proleptic Gregorian days since 1970-01-01 (Howard Hinnant's algorithm).
    let y = year - i64::from(month <= 2);
    let era = y.div_euclid(400);
    let yoe = y.rem_euclid(400);
    let m = i64::from(month);
    let doy = (153 * (m + if m > 2 { -3 } else { 9 }) + 2) / 5 + i64::from(day) - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    let unix_days = era * 146_097 + doe - 719_468;

    // 1900 base date: 1899-12-30 (-25569). 1904 base date: 1904-01-01 (-24107).
    const BASE_1900_UNIX_DAYS: i64 = -25_569;
    const BASE_1904_UNIX_DAYS: i64 = -24_107;

    let serial_day = if date1904 {
        unix_days - BASE_1904_UNIX_DAYS
    } else {
        // Lotus 1-2-3 leap-year bug: serial 60 is the non-existent 1900-02-29.
        // Dates on or before 1900-02-28 (raw_days <= 60) shift down by 1 so
        // 1900-01-01 -> 1 and 1900-02-28 -> 59; 1900-03-01 (raw_days == 61)
        // and later pass through unchanged, skipping serial 60.
        let raw_days = unix_days - BASE_1900_UNIX_DAYS;
        if raw_days <= 60 {
            raw_days - 1
        } else {
            raw_days
        }
    };

    // Excel has no date before serial 0; keep such a value readable as text
    // instead of a negative serial that a date format can only fill with `#`.
    if serial_day < 0 {
        return None;
    }
    Some(serial_day as f64 + time_fraction)
}

/// The cached value of a cell that is not an inline string. `value` is the
/// `<v>` text, `None` without a `<v>`. `<v>` is `ST_Xstring` whatever the cell
/// type; only text is searched for escapes, since no other value holds one.
pub(crate) fn cached_cell_value(cell_type: &str, value: Option<&str>, date1904: bool) -> CellValue {
    let text = value.unwrap_or("");
    let plain_text = || CellValue::Text {
        text: xstring(text),
        runs: None,
        phonetic_runs: Vec::new(),
        phonetic_pr: None,
        explicit_breaks: false,
    };
    if text.is_empty() && !(cell_type == "str" && value.is_some()) {
        return CellValue::Empty;
    }
    match cell_type {
        // Ship only the shared-string index; the consumer resolves
        // it against the workbook `sharedStrings` table (once per
        // workbook, not cloned per cell). Emit `Shared`
        // unconditionally — an out-of-range index resolves to empty
        // text consumer-side, matching the historical fallback.
        "s" => CellValue::Shared {
            si: text.parse().unwrap_or(0),
        },
        "str" => plain_text(),
        "b" => CellValue::Bool {
            bool: text == "1" || text == "true",
        },
        "e" => CellValue::Error {
            error: text.to_string(),
        },
        // ECMA-376 §18.18.11 `ST_CellType` `d`: ISO 8601 date stored as a
        // serial date-time number so number formats and date formulas apply.
        "d" => match parse_iso_date_to_excel_serial(text, date1904) {
            Some(number) => CellValue::Number { number },
            None => plain_text(),
        },
        _ => match text.parse::<f64>() {
            Ok(number) => CellValue::Number { number },
            Err(_) => plain_text(),
        },
    }
}

#[cfg(test)]
mod sheet_view_tests;

#[cfg(test)]
mod hyperlink_tests {
    use super::parse_worksheet;

    const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const R_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// ECMA-376 §18.3.1.47: `<hyperlink ref r:id>` is an *external* target
    /// (`r:id` resolved via the sheet rels, populating `url`), while
    /// `<hyperlink ref location>` is an *internal* target captured inline. The
    /// parse step must record the pending `r:id` for the external link and the
    /// inline `location` for the internal one. `parse_worksheet` returns the
    /// pending `(col, row, rid, location, display)` descriptors before rels
    /// resolution; both attributes must be threaded through.
    #[test]
    fn captures_external_rid_and_internal_location() {
        let xml = format!(
            r#"<worksheet xmlns="{NS}" xmlns:r="{R_NS}"><sheetData/>
                 <hyperlinks>
                   <hyperlink ref="A1" r:id="rId1" display="Anthropic"/>
                   <hyperlink ref="B2" location="Sheet2!A1" display="Go to Sheet2"/>
                 </hyperlinks>
               </worksheet>"#
        );
        let (_ws, rids) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");

        // `parse_cell_ref` yields 1-based (col, row): A1 → (1, 1), B2 → (2, 2).
        // A1 → external: rid present (resolves to url later), no location.
        let a1 = rids
            .iter()
            .find(|(c, r, ..)| *c == 1 && *r == 1)
            .expect("A1 hyperlink captured");
        assert_eq!(a1.2.as_deref(), Some("rId1"), "external r:id captured");
        assert_eq!(a1.3, None, "external hyperlink has no inline location");
        assert_eq!(a1.4.as_deref(), Some("Anthropic"), "display captured");

        // B2 → internal: location present, no rid.
        let b2 = rids
            .iter()
            .find(|(c, r, ..)| *c == 2 && *r == 2)
            .expect("B2 hyperlink captured");
        assert_eq!(b2.2, None, "internal hyperlink has no external r:id");
        assert_eq!(
            b2.3.as_deref(),
            Some("Sheet2!A1"),
            "internal location captured"
        );
        assert_eq!(b2.4.as_deref(), Some("Go to Sheet2"), "display captured");
    }

    /// A `<hyperlink>` with neither `r:id` nor `location` is not navigable and
    /// must be skipped (nothing to record).
    #[test]
    fn skips_hyperlink_without_target() {
        let xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetData/>
                 <hyperlinks><hyperlink ref="C3" display="dead"/></hyperlinks>
               </worksheet>"#
        );
        let (_ws, rids) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
        assert!(
            rids.is_empty(),
            "hyperlink with no r:id/location is skipped"
        );
    }
}

#[cfg(test)]
mod conditional_format_tests;

#[cfg(test)]
mod data_validation_tests {
    use super::parse_worksheet;
    use crate::types::DataValidation;

    const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    fn parse_dvs(dv_xml: &str) -> Vec<DataValidation> {
        let xml = format!(r#"<worksheet xmlns="{NS}"><sheetData/>{dv_xml}</worksheet>"#);
        let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
        ws.data_validations
    }

    /// ECMA-376 §18.3.1.33 — a `list` rule captures type, sqref and the
    /// `<formula1>` literal list. `allowBlank="1"` is honored.
    #[test]
    fn list_validation_captures_formula_and_sqref() {
        let dvs = parse_dvs(
            r#"<dataValidations count="1"><dataValidation sqref="B2:B5" type="list" allowBlank="1"><formula1>"Pending,Shipped,Delivered"</formula1></dataValidation></dataValidations>"#,
        );
        assert_eq!(dvs.len(), 1, "one rule parsed");
        let dv = &dvs[0];
        assert_eq!(dv.sqref, "B2:B5");
        assert_eq!(dv.validation_type.as_deref(), Some("list"));
        assert_eq!(
            dv.formula1.as_deref(),
            Some("\"Pending,Shipped,Delivered\"")
        );
        assert!(dv.allow_blank, "allowBlank=\"1\" → true");
    }

    /// A `whole`/`between` rule keeps both operands and the operator.
    #[test]
    fn whole_between_keeps_both_operands() {
        let dvs = parse_dvs(
            r#"<dataValidations count="1"><dataValidation sqref="C2:C5" type="whole" operator="between"><formula1>1</formula1><formula2>100</formula2></dataValidation></dataValidations>"#,
        );
        let dv = &dvs[0];
        assert_eq!(dv.validation_type.as_deref(), Some("whole"));
        assert_eq!(dv.operator.as_deref(), Some("between"));
        assert_eq!(dv.formula1.as_deref(), Some("1"));
        assert_eq!(dv.formula2.as_deref(), Some("100"));
        assert!(!dv.allow_blank, "absent allowBlank → false");
    }

    /// A rule without a `@sqref` is dropped (nothing to anchor it to).
    #[test]
    fn rule_without_sqref_is_skipped() {
        let dvs = parse_dvs(
            r#"<dataValidations count="1"><dataValidation type="list"><formula1>"A,B"</formula1></dataValidation></dataValidations>"#,
        );
        assert!(dvs.is_empty(), "missing sqref → rule dropped");
    }

    /// Multiple rules in one block are all captured, preserving order.
    #[test]
    fn multiple_rules_preserved() {
        let dvs = parse_dvs(
            r#"<dataValidations count="2"><dataValidation sqref="B2:B5" type="list"><formula1>"A,B"</formula1></dataValidation><dataValidation sqref="C2:C5" type="whole" operator="between"><formula1>1</formula1><formula2>9</formula2></dataValidation></dataValidations>"#,
        );
        assert_eq!(dvs.len(), 2);
        assert_eq!(dvs[0].sqref, "B2:B5");
        assert_eq!(dvs[1].sqref, "C2:C5");
    }

    /// Absent `<dataValidations>` yields an empty vec (no panic).
    #[test]
    fn absent_block_yields_empty() {
        let dvs = parse_dvs("");
        assert!(dvs.is_empty());
    }
}

/// ISO/IEC 29500 Strict-conformance fixture (`fix(xlsx): accept Strict
/// namespace URIs across the parser` routed `parse_row_cells`'s `<c>`/`<v>`
/// element matching through `is_x_ns`). Before that conversion every
/// `<row>`/`<c>`/`<v>` lookup was pinned to the Transitional `x:` URI, so a
/// Strict worksheet — `xmlns="http://purl.oclc.org/ooxml/spreadsheetml/
/// main"` — parsed to zero rows; this pins that cell values (shared-string
/// text, an inline string, and a numeric literal) and each cell's `s` style
/// index resolve identically to the Transitional case.
#[cfg(test)]
mod strict_namespace_cell_tests {
    use super::*;

    const X_NS_STRICT: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";

    #[test]
    fn strict_worksheet_resolves_cell_values_and_style_index() {
        let shared = vec![SharedString {
            text: "Shared Hello".to_string(),
            runs: None,
            ..Default::default()
        }];
        let xml = format!(
            r#"<worksheet xmlns="{ns}">
  <sheetData>
    <row r="1">
      <c r="A1" t="s" s="2"><v>0</v></c>
      <c r="B1" t="inlineStr"><is><t>Inline Hi</t></is></c>
      <c r="C1"><v>42.5</v></c>
    </row>
  </sheetData>
</worksheet>"#,
            ns = X_NS_STRICT,
        );

        let (ws, _) =
            parse_worksheet(&xml, &shared, &[], "Sheet1").expect("Strict worksheet must parse");
        assert_eq!(ws.rows.len(), 1, "Strict <row> must be found via is_x_ns");
        let cells = &ws.rows[0].cells;
        assert_eq!(cells.len(), 3, "Strict <c> must be found via is_x_ns");

        // The wire now ships an `si` reference for `t="s"`; the text
        // ("Shared Hello") resolves consumer-side from `shared[0]`.
        match &cells[0].value {
            CellValue::Shared { si } => assert_eq!(*si, 0),
            other => panic!("expected shared-string reference, got {other:?}"),
        }
        assert_eq!(
            cells[0].style_index,
            Some(2),
            "the `s` style index must round-trip"
        );

        match &cells[1].value {
            CellValue::Text { text, .. } => assert_eq!(text, "Inline Hi"),
            other => panic!("expected inline string text, got {other:?}"),
        }

        match &cells[2].value {
            CellValue::Number { number } => assert_eq!(*number, 42.5),
            other => panic!("expected a number, got {other:?}"),
        }
    }
}

/// Implicit (omitted) cell/row references — ECMA-376 §18.3.1.4 (`c`) and
/// §18.3.1.73 (`row`). Both `@r` attributes are `use="optional"` in the schema
/// (CT_Cell / CT_Row, sml.xsd) with no default; that optionality is all the
/// spec mandates — it does not spell out how an omitted reference is resolved.
/// The resolution below is the de-facto consumer convention, on which Excel,
/// LibreOffice, and SheetJS agree (no competing interpretation exists):
///
///   * `<c>` without `@r` → the next column after the previous cell in the same
///     row (the first cell in a row starts at column A / 1); an explicit `@r`
///     resets the running column so subsequent omitted cells continue from it.
///   * `<row>` without `@r` → the previous row's number + 1 (the first row is 1).
///
/// Enterprise exporters (Dynamics, SAP, Oracle, SSRS) emit this minimal form to
/// shrink files; Excel/Sheets/LibreOffice/SheetJS all accept it (#832, #833-1).
#[cfg(test)]
mod implicit_reference_tests {
    use super::*;

    const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// #832: every `<c>` omits `@r`. Columns must run A, B, C per ordinal
    /// position within each row (reset at each `<row>`), not all collapse to A1.
    #[test]
    fn cells_without_r_get_sequential_columns() {
        let xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetData>
              <row r="1"><c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="s"><v>2</v></c></row>
              <row r="2"><c t="s"><v>3</v></c><c t="n"><v>42.5</v></c><c t="n"><v>100</v></c></row>
            </sheetData></worksheet>"#
        );
        let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("parse");
        assert_eq!(ws.rows.len(), 2);

        let r1 = &ws.rows[0].cells;
        assert_eq!((r1[0].col, r1[0].row), (1, 1), "first cell of row 1 → A1");
        assert_eq!((r1[1].col, r1[1].row), (2, 1), "second cell → B1");
        assert_eq!((r1[2].col, r1[2].row), (3, 1), "third cell → C1");

        let r2 = &ws.rows[1].cells;
        assert_eq!((r2[0].col, r2[0].row), (1, 2), "first cell of row 2 → A2");
        assert_eq!((r2[1].col, r2[1].row), (2, 2), "second cell → B2");
        assert_eq!((r2[2].col, r2[2].row), (3, 2), "third cell → C2");
        match &r2[1].value {
            CellValue::Number { number } => assert_eq!(*number, 42.5),
            other => panic!("expected number 42.5 at B2, got {other:?}"),
        }
    }

    /// #833-1: every `<row>` omits `@r`. Rows must number 1, 2, 3 by document
    /// order, not all collapse to index 0.
    #[test]
    fn rows_without_r_get_sequential_indices() {
        let xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetData>
              <row><c r="A1" t="s"><v>0</v></c></row>
              <row><c r="A2" t="s"><v>1</v></c></row>
              <row><c r="A3" t="s"><v>2</v></c></row>
            </sheetData></worksheet>"#
        );
        let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("parse");
        assert_eq!(ws.rows.len(), 3);
        assert_eq!(ws.rows[0].index, 1, "first <row> → 1");
        assert_eq!(ws.rows[1].index, 2, "second <row> → 2");
        assert_eq!(ws.rows[2].index, 3, "third <row> → 3");
    }

    /// Both `<row>` and `<c>` omit `@r` simultaneously (the common enterprise
    /// export shape). Positions must fill A1:C2 exactly.
    #[test]
    fn both_row_and_cell_omit_r() {
        let xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetData>
              <row><c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="s"><v>2</v></c></row>
              <row><c t="s"><v>3</v></c><c t="n"><v>42.5</v></c><c t="n"><v>100</v></c></row>
            </sheetData></worksheet>"#
        );
        let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("parse");
        assert_eq!(ws.rows[0].index, 1);
        assert_eq!(ws.rows[1].index, 2);
        let coords: Vec<(u32, u32)> = ws
            .rows
            .iter()
            .flat_map(|r| r.cells.iter().map(|c| (c.col, c.row)))
            .collect();
        assert_eq!(
            coords,
            vec![(1, 1), (2, 1), (3, 1), (1, 2), (2, 2), (3, 2)],
            "row+cell implicit refs must fill A1:C2"
        );
    }

    /// Mixed: some cells carry an explicit `@r`, some don't. Under the de-facto
    /// convention (the spec grants only the optionality), an explicit reference
    /// re-anchors the running column, so omitted cells after it continue from
    /// that column, not from the ordinal count.
    #[test]
    fn explicit_r_reanchors_running_column() {
        // A1 (implicit) → col 1; then jump to D1 (explicit) → col 4; the next
        // implicit cell must be E1 (col 5), and the last implicit → F1 (col 6).
        let xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetData>
              <row r="1"><c t="s"><v>0</v></c><c r="D1" t="s"><v>1</v></c><c t="s"><v>2</v></c><c t="s"><v>3</v></c></row>
            </sheetData></worksheet>"#
        );
        let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("parse");
        let cols: Vec<u32> = ws.rows[0].cells.iter().map(|c| c.col).collect();
        assert_eq!(
            cols,
            vec![1, 4, 5, 6],
            "implicit → A(1); explicit D(4) re-anchors; then E(5), F(6)"
        );
    }

    /// A `<row>` with an explicit `@r` re-anchors the running row index, so a
    /// following `<row>` without `@r` is that number + 1 (not a blind counter).
    #[test]
    fn explicit_row_r_reanchors_running_index() {
        let xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetData>
              <row><c r="A1"><v>1</v></c></row>
              <row r="5"><c r="A5"><v>2</v></c></row>
              <row><c r="A6"><v>3</v></c></row>
            </sheetData></worksheet>"#
        );
        let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("parse");
        assert_eq!(ws.rows[0].index, 1, "first implicit row → 1");
        assert_eq!(ws.rows[1].index, 5, "explicit r=5 honored");
        assert_eq!(ws.rows[2].index, 6, "implicit after r=5 → 6");
    }

    #[test]
    fn spreadsheet_ordinals_reject_zero_overflow_and_implicit_past_maximum() {
        let max_xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetData><row r="1048576"><c r="XFD1048576"/></row></sheetData></worksheet>"#
        );
        let (max_sheet, _) =
            parse_worksheet(&max_xml, &[], &[], "Sheet1").expect("grid maxima are valid");
        assert_eq!(max_sheet.rows[0].index, 1_048_576);
        assert_eq!(max_sheet.rows[0].cells[0].col, 16_384);

        for (body, expected) in [
            (r#"<row r="0"/>"#, "row ordinal"),
            (r#"<row r="1048577"/>"#, "row ordinal"),
            (r#"<row r="1048576"/><row/>"#, "row ordinal"),
            (r#"<row r="1"><c r="A0"/></row>"#, "row ordinal"),
            (r#"<row r="1"><c r="XFE1"/></row>"#, "column ordinal"),
            (r#"<row r="1"><c r="XFD1"/><c/></row>"#, "column ordinal"),
        ] {
            let xml =
                format!(r#"<worksheet xmlns="{NS}"><sheetData>{body}</sheetData></worksheet>"#);
            let error = parse_worksheet(&xml, &[], &[], "Sheet1")
                .expect_err("out-of-range worksheet ordinal must be a normal parse error");
            assert!(error.contains(expected), "{error}");
        }

        let mut previous = u32::MAX;
        let error = resolve_implicit_ordinal(None, &mut previous, SpreadsheetOrdinal::Row)
            .expect_err("u32 overflow must not panic or wrap");
        assert!(error.contains("overflows u32"), "{error}");

        let huge_reference = format!("{}1", "A".repeat(128));
        assert_eq!(parse_cell_ref("A"), (1, 1));
        assert_eq!(parse_cell_ref("A1x"), (1, 1));
        assert_eq!(parse_cell_ref("Afoo"), (22_037, 1));
        assert_eq!(
            parse_cell_ref(&huge_reference),
            (0, 1),
            "lenient metadata parsing preserves its fallback without overflow"
        );
        let strict_xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetData><row r="1"><c r="{huge_reference}"/></row></sheetData></worksheet>"#
        );
        let error = parse_worksheet(&strict_xml, &[], &[], "Sheet1")
            .expect_err("strict worksheet cell references reject arithmetic overflow");
        assert!(error.contains("invalid or overflowing"), "{error}");
    }

    /// Implicit references must not disturb the other minimal-exporter
    /// constructs from #833: an inline string (`t="inlineStr"`) with rich
    /// runs and a shared-string reference resolve correctly even when `@r` is
    /// omitted on both the row and the cells.
    #[test]
    fn implicit_refs_coexist_with_inline_and_shared_strings() {
        let shared = vec![SharedString {
            text: "Shared".to_string(),
            ..Default::default()
        }];
        let xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetData>
              <row><c t="s"><v>0</v></c><c t="inlineStr"><is><r><rPr><b/></rPr><t>Bold</t></r><r><t> tail</t></r></is></c></row>
            </sheetData></worksheet>"#
        );
        let (ws, _) = parse_worksheet(&xml, &shared, &[], "Sheet1").expect("parse");
        let cells = &ws.rows[0].cells;
        assert_eq!((cells[0].col, cells[0].row), (1, 1));
        assert_eq!((cells[1].col, cells[1].row), (2, 1));
        match &cells[0].value {
            CellValue::Shared { si } => assert_eq!(*si, 0),
            other => panic!("expected shared ref, got {other:?}"),
        }
        match &cells[1].value {
            CellValue::Text { text, .. } => assert_eq!(text, "Bold tail"),
            other => panic!("expected concatenated inline rich text, got {other:?}"),
        }
    }
}

#[cfg(test)]
mod cached_empty_string_regression_tests {
    use super::*;

    #[test]
    fn shared_formula_followers_resolve_across_rows() {
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
          <row r="3"><c r="D3"><f t="shared" ref="D3:D10" si="0">WEEKNUM(A3,21)</f><v>2</v></c></row>
          <row r="10"><c r="D10"><f t="shared" si="0"/><v>2</v></c></row>
          <row r="11"><c r="D11"><f t="shared" si="0"/></c><c r="E11"><f t="shared" si="1"/></c></row>
        </sheetData></worksheet>"#;
        let (ws, _) = parse_worksheet(xml, &[], &[], "Sheet1").unwrap();
        assert_eq!(
            ws.rows[0].cells[0].formula.as_deref(),
            Some("WEEKNUM(A3,21)")
        );
        assert_eq!(
            ws.rows[1].cells[0].formula.as_deref(),
            Some("WEEKNUM(A10,21)")
        );
        assert!(matches!(
            ws.rows[1].cells[0].value,
            CellValue::Number { number: 2.0 }
        ));
        assert_eq!(ws.rows[2].cells[0].formula, None);
        assert_eq!(ws.rows[2].cells[1].formula, None);
    }

    #[test]
    fn cached_formula_empty_string_is_text_while_missing_cache_stays_empty() {
        // ECMA-376 §§18.3.1.4/.96, ST_CellType: an explicit string cache
        // may be empty; absence of a cache does not establish a result.
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">
          <c r="A1" t="str"><f>""</f><v/></c>
          <c r="B1" t="str"><f>""</f></c>
          <c r="C1" s="2"/>
          <c r="D1"><f>Z1</f><v/></c>
          <c r="E1" t="str"><f t="shared" si="0"/><v/></c>
        </row></sheetData></worksheet>"#;
        let (ws, _) = parse_worksheet(xml, &[], &[], "Sheet1").unwrap();
        let cells = &ws.rows[0].cells;
        assert!(
            matches!(&cells[0].value, CellValue::Text { text, .. } if text.is_empty()),
            "present empty cached string must preserve text ownership: {:?}",
            cells[0].value
        );
        assert!(
            matches!(cells[1].value, CellValue::Empty),
            "missing v must remain absent cache"
        );
        assert!(
            matches!(cells[2].value, CellValue::Empty),
            "style-only cell stays blank"
        );
        assert!(
            matches!(cells[3].value, CellValue::Empty),
            "untyped empty cache stays blank"
        );
        assert!(
            matches!(&cells[4].value, CellValue::Text { text, .. } if text.is_empty()),
            "shared-formula follower preserves its explicit empty string cache"
        );
    }
}

#[cfg(test)]
mod iso_date_cell_tests {
    use super::*;
    use crate::archive::XlsxArchive;
    use crate::parse_sheet_model_native;
    use std::io::{Cursor, Write};
    use zip::write::SimpleFileOptions;

    fn assert_number_close(value: &CellValue, expected: f64, label: &str) {
        match value {
            CellValue::Number { number } => {
                assert!(
                    (*number - expected).abs() < 1e-11,
                    "{label}: expected {expected}, got {number}"
                );
            }
            other => panic!("{label}: expected Number({expected}), got {other:?}"),
        }
    }

    fn minimal_workbook_bytes(
        workbook_pr: &str,
        sheet1_xml: &str,
        sheet2_xml: Option<&str>,
    ) -> Vec<u8> {
        let mut sheets_xml = r#"<sheet name="Sheet1" sheetId="1" r:id="rId1"/>"#.to_string();
        let mut rels_xml = r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>"#.to_string();
        if sheet2_xml.is_some() {
            sheets_xml.push_str(r#"<sheet name="Data" sheetId="2" r:id="rId2"/>"#);
            rels_xml.push_str(r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>"#);
        }
        let workbook_xml = format!(
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{workbook_pr}<sheets>{sheets_xml}</sheets></workbook>"#
        );
        let workbook_rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels_xml}</Relationships>"#
        );
        let mut buf = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(Cursor::new(&mut buf));
            let opts = SimpleFileOptions::default();
            for (path, body) in [
                ("xl/workbook.xml", workbook_xml.as_str()),
                ("xl/_rels/workbook.xml.rels", workbook_rels.as_str()),
                ("xl/worksheets/sheet1.xml", sheet1_xml),
            ] {
                zip.start_file(path, opts).unwrap();
                zip.write_all(body.as_bytes()).unwrap();
            }
            if let Some(sheet2) = sheet2_xml {
                zip.start_file("xl/worksheets/sheet2.xml", opts).unwrap();
                zip.write_all(sheet2.as_bytes()).unwrap();
            }
            crate::write_test_content_types(&mut zip);
            zip.finish().unwrap();
        }
        buf
    }

    #[test]
    fn iso_date_cells_parse_to_excel_serials_in_1900_system() {
        // ECMA-376 §18.18.11 `t="d"` ISO 8601 dates/datetimes in the 1900 date system.
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">
          <c r="A1" t="d"><v>2026-11-01</v></c>
          <c r="B1" t="d"><v>2026-11-01T00:00:00.000Z</v></c>
          <c r="C1" t="d"><v>2026-11-01T12:30</v></c>
          <c r="D1" t="d"><v>2026-11-01T12:30:45</v></c>
          <c r="E1" t="d"><v>2026-11-01T12:30:45.500Z</v></c>
          <c r="F1" t="d"><v>2026-11-01T00:00:00.125</v></c>
          <c r="G1" t="d"><v>2026-11-01Z</v></c>
          <c r="H1" t="d"><v>1900-01-01</v></c>
          <c r="I1" t="d"><v>1900-02-28</v></c>
          <c r="J1" t="d"><v>1900-02-28T12:00:00</v></c>
          <c r="K1" t="d"><v>1900-03-01</v></c>
          <c r="L1" t="d"><v>2024-02-29T12:00:00</v></c>
          <c r="M1" t="d"><v>2000-02-29</v></c>
          <c r="N1" t="d"><v>1899-12-31</v></c>
          <c r="O1" t="d"><v>9999-12-31</v></c>
        </row></sheetData></worksheet>"#;
        let (ws, _) = parse_worksheet(xml, &[], &[], "Sheet1").unwrap();
        let cells = &ws.rows[0].cells;
        assert_number_close(&cells[0].value, 46327.0, "YYYY-MM-DD");
        assert_number_close(&cells[1].value, 46327.0, "YYYY-MM-DDT00:00:00.000Z");
        assert_number_close(
            &cells[2].value,
            46327.0 + 45_000.0 / 86_400.0,
            "YYYY-MM-DDThh:mm",
        );
        assert_number_close(
            &cells[3].value,
            46327.0 + 45_045.0 / 86_400.0,
            "YYYY-MM-DDThh:mm:ss",
        );
        assert_number_close(
            &cells[4].value,
            46327.0 + 45_045.5 / 86_400.0,
            "YYYY-MM-DDThh:mm:ss.fffZ",
        );
        assert_number_close(
            &cells[5].value,
            46327.0 + 0.125 / 86_400.0,
            "fractional seconds",
        );
        assert_number_close(&cells[6].value, 46327.0, "YYYY-MM-DDZ");
        assert_number_close(&cells[7].value, 1.0, "1900-01-01");
        assert_number_close(&cells[8].value, 59.0, "1900-02-28 before Lotus leap gap");
        assert_number_close(
            &cells[9].value,
            59.5,
            "1900-02-28T12:00:00 before Lotus leap gap",
        );
        assert_number_close(&cells[10].value, 61.0, "1900-03-01 after Lotus leap gap");
        assert_number_close(&cells[11].value, 45351.5, "2024-02-29T12:00:00 leap day");
        assert_number_close(
            &cells[12].value,
            36585.0,
            "2000-02-29 century leap day (% 400)",
        );
        assert_number_close(&cells[13].value, 0.0, "1899-12-31 serial 0");
        assert_number_close(
            &cells[14].value,
            2_958_465.0,
            "9999-12-31 upper display bound",
        );
    }

    #[test]
    fn iso_date_cells_fall_back_to_text_for_offsets_time_only_and_invalid_values() {
        let cases = [
            "2026-11-01T00:00:00+08:00",
            "2026-11-01T00:00:00-05:00",
            "2026-11-01T00:00:00.000+08:00",
            "12:30:00",
            "0000-01-01",
            "1850-06-15",
            "1899-12-30",
            "1900-02-29",
            "2023-02-29",
            "2026-13-01",
            "2026-04-31",
            "2026-11-01T24:00:00",
            "2026-11-01T25:00",
            "2026-11-01T12:60",
            "2026-11-01T12:00:60",
            "2026-11-01T12:00:00.",
            "2026-11-01 00:00:00",
            "not-a-date",
        ];
        let mut cells_xml = String::new();
        for (i, value) in cases.iter().enumerate() {
            let col = (b'A' + i as u8) as char;
            cells_xml.push_str(&format!(r#"<c r="{col}1" t="d"><v>{value}</v></c>"#));
        }
        cells_xml.push_str(r#"<c r="Z1" t="d"><v/></c>"#);
        let xml = format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">{cells_xml}</row></sheetData></worksheet>"#
        );
        let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").unwrap();
        let cells = &ws.rows[0].cells;
        for (cell, expected) in cells.iter().zip(cases.iter()) {
            assert!(
                matches!(&cell.value, CellValue::Text { text, .. } if text == expected),
                "expected literal text fallback for {expected:?}, got {:?}",
                cell.value
            );
        }
        assert!(
            matches!(cells.last().unwrap().value, CellValue::Empty),
            "empty <v/> stays Empty"
        );
    }

    #[test]
    fn iso_date_cells_respect_workbook_date1904_across_native_cursor_and_cross_sheet_refs() {
        let data_sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">
          <c r="A1" t="d"><v>1904-01-01</v></c>
          <c r="B1" t="d"><v>2026-11-01T00:00:00.000Z</v></c>
        </row></sheetData></worksheet>"#;
        let sparkline_sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1">
          <c r="A1" t="d"><v>2026-11-01T00:00:00.000Z</v></c>
        </row></sheetData><extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Data!A1:B1</xm:f><xm:sqref>C1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst></worksheet>"#;

        for (workbook_pr, expected_a1_data, expected_b1_data) in [
            ("", 1462.0, 46327.0),
            (r#"<workbookPr date1904="1"/>"#, 0.0, 44865.0),
        ] {
            let bytes = minimal_workbook_bytes(workbook_pr, sparkline_sheet, Some(data_sheet));
            // 1. Native full parse path (`parse_sheet_model_native`)
            let ws = parse_sheet_model_native(&bytes, 0, "Sheet1").unwrap();
            assert_number_close(
                &ws.rows[0].cells[0].value,
                expected_b1_data,
                "native sheet1 A1",
            );
            // Cross-sheet sparkline reference exercises `WorksheetReferenceSession` → `PlainRowReader`.
            assert_eq!(ws.sparkline_groups.len(), 1);
            assert_eq!(
                ws.sparkline_groups[0].sparklines[0].values,
                vec![Some(expected_a1_data), Some(expected_b1_data)],
                "cross-sheet reference under {workbook_pr:?}"
            );

            // 2. Resumable cursor path (`XlsxArchive::open_sheet_cursor` / `pull_sheet_cursor_inner`)
            let mut archive = XlsxArchive::new(bytes, None, None, None).unwrap();
            archive.open_sheet_cursor(1, "Data").unwrap();
            let mut pulled_rows = Vec::new();
            for _ in 0..8 {
                let chunk = archive.pull_sheet_cursor_inner(128).unwrap();
                let value: serde_json::Value = serde_json::from_slice(&chunk).unwrap();
                match value["kind"].as_str() {
                    Some("rows") => {
                        if let Some(rows) = value["rows"].as_array() {
                            pulled_rows.extend(rows.iter().cloned());
                        }
                    }
                    Some("finished") => break,
                    _ => {}
                }
            }
            assert_eq!(pulled_rows.len(), 1);
            let a1 = &pulled_rows[0]["cells"][0]["value"];
            let b1 = &pulled_rows[0]["cells"][1]["value"];
            assert_eq!(a1["type"].as_str(), Some("number"), "cursor Data A1: {a1}");
            assert!(
                (a1["number"].as_f64().unwrap() - expected_a1_data).abs() < 1e-11,
                "cursor Data A1: {a1}"
            );
            assert_eq!(b1["type"].as_str(), Some("number"), "cursor Data B1: {b1}");
            assert!(
                (b1["number"].as_f64().unwrap() - expected_b1_data).abs() < 1e-11,
                "cursor Data B1: {b1}"
            );
        }
    }
}
