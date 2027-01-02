//! Tables: properties, grid, rows, cells and conditional formats (ECMA-376
//! §17.4).
use super::*;

/// Whether an `ST_DecimalNumber` (unbounded `xsd:integer`) is positive,
/// read lexically so values beyond any machine integer still count.
fn decimal_number_is_positive(value: &str) -> bool {
    let digits = value.trim();
    let digits = digits.strip_prefix('+').unwrap_or(digits);
    !digits.is_empty()
        && digits.bytes().all(|b| b.is_ascii_digit())
        && digits.bytes().any(|b| b != b'0')
}

// ===== Table parsing =====

// `depth` bounds the nested-table recursion (`<w:tbl>` inside a `<w:tc>`,
// §17.4.38). A hand-crafted document nesting tables thousands deep would
// otherwise overflow the fixed WASM stack via parse_table → parse_table_row →
// parse_table_cell → parse_table and trap the whole parse; past the shared limit
// the over-deep table is dropped and the rest of the document still parses. See
// `ooxml_common::depth`.
fn table_width_acquisition(node: Option<roxmltree::Node>) -> Option<TableWidthAcquisitionWire> {
    node.map(|n| TableWidthAcquisitionWire {
        kind: attr_w(n, "type"),
        value: attr_w(n, "w"),
    })
}

fn table_layout_kind_acquisition(
    node: Option<roxmltree::Node>,
) -> Option<TableLayoutKindAcquisitionWire> {
    node.map(|n| TableLayoutKindAcquisitionWire {
        kind: attr_w(n, "type"),
    })
}

fn table_margin_acquisition(node: Option<roxmltree::Node>) -> Option<TableMarginAcquisitionWire> {
    node.map(|m| table_margin_acquisition_with(&|name: &str| child_w(m, name)))
}

fn table_margin_acquisition_with<'a, 'i>(
    edge: &dyn Fn(&str) -> Option<roxmltree::Node<'a, 'i>>,
) -> TableMarginAcquisitionWire {
    TableMarginAcquisitionWire {
        top: table_width_acquisition(edge("top")),
        bottom: table_width_acquisition(edge("bottom")),
        // Keep logical and legacy physical names independently. Collapsing
        // start/end into left/right here loses the information needed to apply
        // §17.4.68 after bidi direction is known.
        start: table_width_acquisition(edge("start")),
        end: table_width_acquisition(edge("end")),
        left: table_width_acquisition(edge("left")),
        right: table_width_acquisition(edge("right")),
    }
}

fn table_property_exception_acquisition(
    node: Option<roxmltree::Node>,
) -> Option<TablePropertyExceptionAcquisitionWire> {
    node.map(|p| TablePropertyExceptionAcquisitionWire {
        preferred_width: table_width_acquisition(child_w(p, "tblW")),
        layout: table_layout_kind_acquisition(child_w(p, "tblLayout")),
        justification: child_w(p, "jc").and_then(|n| attr_w(n, "val")),
        indent: table_width_acquisition(child_w(p, "tblInd")),
        borders: child_w(p, "tblBorders").map(parse_table_borders),
        cell_margins: table_margin_acquisition(child_w(p, "tblCellMar")),
        cell_spacing: table_width_acquisition(child_w(p, "tblCellSpacing")),
    })
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(super) enum TablePositioningContext {
    Normal,
    /// [MS-OI29500] 2.1.162(b): Word ignores tblpPr for tables contained in a
    /// textbox, footnote, endnote, or comment. Current block-table parsing uses
    /// this for note stories; the context also keeps that rule explicit when
    /// richer textbox/comment block models are introduced.
    IgnoredStory,
}

impl TablePositioningContext {
    fn ignores_table_positioning(self) -> bool {
        self == Self::IgnoredStory
    }
}

/// Resolve whether an authored tblpPr participates in layout as floating table
/// positioning in Word. ECMA-376 Part 1 §17.4.57 makes tblpPr the positioning
/// payload, but Word ignores the cases in [MS-OI29500] 2.1.162(b), using the
/// Word-specific anchor defaults from (c). Clause (d) constrains Word-authored
/// integer ranges but adds no ignore case. Clause (e) means the ignore predicate
/// must inspect the saved lexical offset: a saved value of 1 remains effective
/// positioning even though Word displays that coordinate as zero after its
/// one-twip open-time adjustment. Keep this semantic result apart from the
/// payload so downstream layout never reconstructs the decision from already-
/// defaulted numeric fields.
pub(super) fn table_is_ordinary_flow(
    tblp_pr: Option<roxmltree::Node>,
    context: TablePositioningContext,
) -> bool {
    let Some(positioning) = tblp_pr else {
        return true;
    };
    if context.ignores_table_positioning() || positioning.attributes().len() == 0 {
        return true;
    }

    // Word's defaults differ from the ISO defaults: horizontal=text and
    // vertical=margin. Missing offsets take their schema default zero. An
    // invalid lexical integer does not satisfy the explicitly-zero exception.
    let offset_is_zero = |name: &str| match attr_w(positioning, name) {
        None => true,
        Some(value) => value.parse::<i64>().ok() == Some(0),
    };
    let horizontal = attr_w(positioning, "horzAnchor").unwrap_or_else(|| "text".to_string());
    let vertical = attr_w(positioning, "vertAnchor").unwrap_or_else(|| "margin".to_string());
    offset_is_zero("tblpX") && offset_is_zero("tblpY") && horizontal == "text" && vertical != "text"
}

/// What a nested table and the content of a text box count against
/// `MAX_PARSE_DEPTH` (library resource policy). The release WASM build has a
/// stack of 1 MiB, and a parse that runs past its end traps. A nested table
/// takes 22 KiB of it and a text box 100 KiB, where the limit allows 16 KiB to
/// each of its 64 levels. Up to 32 nested tables and 8 nested text boxes open;
/// `nesting-limits.test.ts` holds the WASM build to that.
pub(super) const TABLE_DEPTH_LEVELS: u32 = 2;
pub(super) const TEXT_BOX_DEPTH_LEVELS: u32 = 8;

/// Count authored `<w:tr>` rows, including those nested behind range-markup
/// wrappers, for §17.4.37 logical-table row totals.
pub(super) fn table_row_count(node: roxmltree::Node) -> usize {
    children_w_flat(node, "tr").len()
}

/// Whether a `<w:tbl>` has any `<w:tr>`. CT_Tbl allows none
/// (EG_ContentRowContent is minOccurs="0", and an empty row wrapper such as
/// `<w:sdt>` flattens to none); template engines emit one when a repeated row
/// is bound to an empty list. ECMA-376 §17.4.37 (tbl) defines a table as
/// content arranged in rows, so a table with no row has nothing to lay out:
/// it leaves no model block in any story and no logical-table sequence
/// member, exactly as if absent.
pub(super) fn table_has_rows(node: roxmltree::Node) -> bool {
    table_row_count(node) > 0
}

/// Effective ECMA-376 §17.7.4 table-style identity of a `<w:tbl>`.
///
/// An explicit `<w:tblStyle w:val>` is honored only when it resolves to a real
/// `<w:style w:type="table">`; an unresolved or non-table reference yields
/// `None` and cannot form a §17.4.37 grouping identity. When the table omits
/// `<w:tblStyle>` the implicit default table style applies, preserving the
/// existing §17.7.4 omitted-style policy owned by `default_table_style_id`.
pub(super) fn effective_table_style_id(
    node: roxmltree::Node,
    style_map: &StyleMap,
) -> Option<String> {
    let authored = child_w(node, "tblPr")
        .and_then(|properties| child_w(properties, "tblStyle"))
        .and_then(|style| attr_w(style, "val"));
    match authored {
        Some(style_id) if style_map.contains_table_style(&style_id) => Some(style_id),
        Some(_) => None,
        None => style_map.default_table_style_id().map(str::to_string),
    }
}

/// Resolve one ECMA-376 §17.4.49 `w:tblLook` on/off flag: a named attribute
/// (`w:firstRow="1"` …) wins, otherwise the legacy combined hex bitmask bit.
/// Shared so §17.4.37 sequence membership and per-table cnf agree on activation.
pub(super) fn tbl_look_flag(tbl_pr: Option<roxmltree::Node>, name: &str, bit: u32) -> bool {
    let look = tbl_pr.and_then(|p| child_w(p, "tblLook"));
    let look_val = look
        .and_then(|l| attr_w(l, "val"))
        .and_then(|v| u32::from_str_radix(v.trim(), 16).ok());
    match look.and_then(|l| attr_w(l, name)).as_deref() {
        Some("1") | Some("true") | Some("on") => true,
        Some(_) => false, // explicit "0"/"false" disables regardless of hex
        None => look_val.map(|v| v & bit != 0).unwrap_or(false),
    }
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_table(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    depth: DepthGuard,
    table_positioning_context: TablePositioningContext,
    logical_sequence: LogicalTableSequenceContext,
) -> DocTable {
    let mut ignored_diagnostics = Vec::new();
    parse_table_with_diagnostics(
        node,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        depth,
        table_positioning_context,
        logical_sequence,
        &mut ignored_diagnostics,
    )
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_table_with_diagnostics(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    depth: DepthGuard,
    table_positioning_context: TablePositioningContext,
    logical_sequence: LogicalTableSequenceContext,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) -> DocTable {
    let tbl_pr = child_w(node, "tblPr");
    let tbl_grid = child_w(node, "tblGrid");

    let grid_columns = tbl_grid
        .map(|g| {
            children_w(g, "gridCol")
                .iter()
                .map(|c| TableGridColumnAcquisitionWire {
                    width: attr_w(*c, "w"),
                })
                .collect::<Vec<_>>()
        })
        .unwrap_or_default();

    // Column widths from tblGrid. ECMA-376 §17.4.16 makes a missing `@w`
    // zero, not a conventional 1-inch column. The grid is an input to the
    // table-width algorithm and can be augmented later; do not bake a guessed
    // width into the stable compatibility field.
    let col_widths: Vec<f64> = tbl_grid
        .map(|g| {
            children_w(g, "gridCol")
                .iter()
                .map(|c| attr_w(*c, "w").map(|v| twips_to_pt(&v)).unwrap_or(0.0))
                .collect()
        })
        .unwrap_or_default();

    // Resolve the table style's cell/border formatting (shading, banding, borders,
    // vAlign) — these live in styles.xml, not inline (§17.7.6). tblLook selects which
    // conditional formats are active.
    //
    // ECMA-376 §17.7.4 + §17.4.42: when the table omits `<w:tblStyle>`, the
    // implicit association is the `<w:style w:type="table" w:default="1">`
    // (typically "TableNormal" / "Normal Table"). That style's
    // `<w:tblCellMar>` (and other tblPr defaults) MUST apply, otherwise a
    // table whose cells rely on TableNormal's 108-twip left/right padding
    // (the Word convention) renders with the wrong column geometry.
    let effective_table_style_id = effective_table_style_id(node, style_map);
    let tstyle = effective_table_style_id
        .as_deref()
        .map(|id| style_map.resolve_table_style(id))
        .unwrap_or_default();
    // ECMA-376 §17.4.49 (w:tblLook). Word writes this either with the modern
    // named on/off attributes (`w:firstRow="1"` …) or the legacy combined
    // hex bitmask in `w:val` (e.g. "05A0"). Support both: a named attribute,
    // when present, wins; otherwise fall back to the corresponding hex bit.
    // Legacy bit values (§17.4.49 / the older w:tblLook hex form):
    //   0x0020 firstRow   0x0040 lastRow   0x0080 firstColumn
    //   0x0100 lastColumn 0x0200 noHBand   0x0400 noVBand
    let look_flag = |name: &str, bit: u32| tbl_look_flag(tbl_pr, name, bit);
    let first_row = look_flag("firstRow", 0x0020);
    let last_row = look_flag("lastRow", 0x0040);
    let first_col = look_flag("firstColumn", 0x0080);
    let last_col = look_flag("lastColumn", 0x0100);
    // noHBand/noVBand SUPPRESS banding ⇒ banding active = NOT no*Band.
    let h_band = !look_flag("noHBand", 0x0200);
    let v_band = !look_flag("noVBand", 0x0400);
    // ECMA-376 §17.7.6.7 / §17.7.6.5: rows/columns per band (default 1). With a
    // band size of N, band1/band2 alternate every N rows/columns rather than
    // every single one (e.g. size 3 ⇒ band1Horz on rows 1-3, band2Horz on 4-6).
    let row_band = tstyle.row_band_size.unwrap_or(1);
    let col_band = tstyle.col_band_size.unwrap_or(1);

    // Table borders: inline tblBorders win; otherwise the table style's borders
    // (so styles like "Table Grid" show their gridlines).
    let mut borders = tbl_pr
        .and_then(|p| child_w(p, "tblBorders"))
        .map(|b| parse_table_borders(b))
        .unwrap_or_default();
    apply_style_borders(&mut borders, &tstyle.borders);

    // Cell margins. ECMA-376 §17.4.42 (Table Cell Margin Defaults) defines a
    // strict three-tier inheritance:
    //   1. Inline `<w:tblPr><w:tblCellMar>` per-edge value wins.
    //   2. Any edge omitted inline inherits from the associated table style's
    //      `<w:tblCellMar>` (flattened through basedOn in `resolve_table_style`).
    //      Per §17.7.4 a table that omits `<w:tblStyle>` is implicitly
    //      associated with the `w:default="1"` table style (e.g.
    //      "TableNormal"); we already resolved that into `tstyle` above.
    //   3. If the style hierarchy never specifies an edge, fall back to 0:
    //        - §17.4.5  (bottom) / §17.4.75 (top): 0 (normative).
    //        - §17.4.34 (start) / §17.4.11 (end) state 115 twips, but the
    //          `word-table-unspecified-horizontal-cell-margin` compatibility
    //          rule (layout/table-compatibility.ts) resolves them to 0.
    //
    // The previous implementation used a magic 3.6 pt fallback for left/right
    // with no spec basis (a value that also silently overrode TableNormal's
    // 108-twip inheritance because the code never consulted the style chain).
    // sample-3's table relies on TableNormal's 5.4 pt left/right padding; the
    // 3.6 pt default offset every tcMar-absent cell by 1.8 pt per edge.
    let inline_mar = tbl_pr.and_then(|p| child_w(p, "tblCellMar"));
    let inline_edge = |name: &str| -> Option<f64> {
        inline_mar
            .and_then(|m| child_w(m, name))
            .filter(|n| attr_w(*n, "type").map(|t| t == "dxa").unwrap_or(true))
            .and_then(|n| attr_w(n, "w"))
            .map(|v| twips_to_pt(&v))
    };
    // §17.4.34 / §17.4.35: the modern schema uses `start`/`end`; Word also
    // writes the legacy `left`/`right` aliases. Accept either at every layer.
    let cm_top = inline_edge("top").or(tstyle.cell_margin_top).unwrap_or(0.0);
    let cm_bot = inline_edge("bottom")
        .or(tstyle.cell_margin_bottom)
        .unwrap_or(0.0);
    let cm_left = inline_edge("left")
        .or_else(|| inline_edge("start"))
        .or(tstyle.cell_margin_left)
        .unwrap_or(0.0); // word-table-unspecified-horizontal-cell-margin
    let cm_right = inline_edge("right")
        .or_else(|| inline_edge("end"))
        .or(tstyle.cell_margin_right)
        .unwrap_or(0.0); // word-table-unspecified-horizontal-cell-margin

    // §17.4.7/§17.4.8 conditional-format bitmasks. Captured up front so we can
    // both (a) thread each cell's resolved conditional rPr/pPr into its content
    // as a base layer (§17.7.2) and (b) apply the conditional cell shading
    // post-hoc below. The bitmask may sit on the ROW (trPr/cnfStyle) and/or each
    // CELL (tcPr/cnfStyle); when present it is authoritative for that scope and
    // overrides the tblLook-derived geometry.
    let tr_nodes: Vec<roxmltree::Node> = children_w_flat(node, "tr");
    let row_cnf: Vec<Option<String>> = tr_nodes
        .iter()
        .map(|tr| {
            child_w(*tr, "trPr")
                .and_then(|p| child_w(p, "cnfStyle"))
                .and_then(|c| attr_w(c, "val"))
        })
        .collect();

    // Only treat row 0 as a non-banded "first row" when firstRow is enabled AND
    // the style's firstRow conditional actually carries shading; an empty
    // firstRow (like EHC) must NOT shift the banding (Word bands from row 0 →
    // 1st row = band1). NOTE: this gate uses `shd` deliberately — it governs the
    // horizontal-banding PARITY for cell shading, not whether firstRow rPr/pPr
    // applies. The conditional run/paragraph formatting (color, jc, …) is keyed
    // separately by `firstRow_has_fmt` below so a header row with only a color
    // (e.g. Calendar 3) still inherits firstRow rPr.
    let first_row_styled = first_row
        && tstyle
            .cond
            .get("firstRow")
            .map(|c| c.shd.is_some())
            .unwrap_or(false);
    // The horizontal-band PARITY ORIGIN belongs to the §17.4.37 logical table's
    // first member, not to each source table's local tblLook. A later member's
    // own firstRow flag must not re-shift the shared banding, so gate the origin
    // offset on the sequence-owned firstRow flag combined with the shared style's
    // firstRow shading (all members share one effective table style).
    let sequence_first_row_styled = logical_sequence.sequence_first_row_flag
        && tstyle
            .cond
            .get("firstRow")
            .map(|c| c.shd.is_some())
            .unwrap_or(false);
    // firstRow rPr/pPr is honored whenever firstRow is enabled and the style
    // defines ANY firstRow run/para formatting (independent of shading).
    let first_row_has_fmt = first_row
        && tstyle
            .cond
            .get("firstRow")
            .map(|c| c.run.is_some() || c.para.is_some())
            .unwrap_or(false);
    debug_assert!(
        logical_sequence.row_offset.saturating_add(tr_nodes.len()) <= logical_sequence.total_rows,
        "logical table sequence must contain every authored row"
    );

    // Resolve the ROW-LEVEL conditional keys for row `r` (firstRow/lastRow/
    // band*Horz), LOW→HIGH precedence per §17.7.6. The row's explicit
    // trPr/cnfStyle wins (§17.4.8); otherwise derive from tblLook firstRow/
    // lastRow + horizontal banding by row parity. Column/corner conditions are
    // layered on per-cell below.
    let row_conds = |r: usize| -> Vec<&'static str> {
        if let Some(cnf) = &row_cnf[r] {
            // An explicit row cnfStyle authoritatively states the row-scope
            // conditions; keep only the row-relevant keys (column/corner keys,
            // if any, are resolved at cell scope where the column is known).
            return cnf_to_conds(cnf)
                .into_iter()
                .filter(|k| matches!(*k, "firstRow" | "lastRow" | "band1Horz" | "band2Horz"))
                .collect();
        }
        let mut out: Vec<&'static str> = Vec::new();
        // §17.4.37: firstRow/lastRow and horizontal banding continue across the
        // whole logical table, so classify by the row's ordinal within the
        // shared logical sequence, not within this authored source table.
        let logical_row = logical_sequence.row_offset.saturating_add(r);
        let is_first_row = logical_row == 0 && (first_row_styled || first_row_has_fmt || first_row);
        let is_last_row = last_row && logical_row + 1 == logical_sequence.total_rows;
        // Horizontal banding applies to BODY rows — neither the (styled) first row
        // nor the last row. The banding parity offset only shifts when row 0 was
        // consumed as a SHADED first row; a first row that only carries rPr/pPr
        // (no shd) still bands from row 0 like Word.
        if !is_first_row && !is_last_row && h_band {
            let bi = if sequence_first_row_styled {
                logical_row as i64 - 1
            } else {
                logical_row as i64
            };
            // §17.7.6.7: group consecutive `row_band` body rows into one band
            // before alternating band1/band2.
            out.push(if (bi / row_band as i64) % 2 == 0 {
                "band1Horz"
            } else {
                "band2Horz"
            });
        }
        // firstRow and lastRow are INDEPENDENT conditions (§17.4.8 ST_Cnf /
        // §17.7.6) — a single-row table is BOTH, so push each on its own `if`
        // (mirroring col_conds' firstCol/lastCol). Using else-if here previously
        // dropped lastRow (and the swCell/seCell corners) on a one-row table.
        if is_first_row {
            out.push("firstRow");
        }
        if is_last_row {
            out.push("lastRow");
        }
        out
    };

    // Resolve the COLUMN-LEVEL conditional keys for grid column `c` (0-based),
    // LOW→HIGH per §17.7.6: band*Vert < firstCol/lastCol. `grid_cols` is the
    // total number of grid columns. Vertical banding parity starts after the
    // first column when firstColumn is active (Word bands the body columns).
    let grid_cols = col_widths.len();
    let col_conds = |c: usize| -> Vec<&'static str> {
        let mut out: Vec<&'static str> = Vec::new();
        let is_first = first_col && c == 0;
        let is_last = last_col && grid_cols > 0 && c + 1 == grid_cols;
        if !is_first && !is_last && v_band {
            // Parity offset by 1 when a first column is carved out, mirroring the
            // horizontal-banding offset logic.
            //
            // ASYMMETRY (intentional, documented): the row offset above gates on
            // `first_row_styled` (the firstRow conditional carries SHADING) — an
            // empty firstRow must not shift row banding (Word's EHC behavior). The
            // column offset here gates on `first_col` (the tblLook firstColumn
            // FLAG / geometry) instead, because no analogous "empty firstColumn"
            // style has been observed and gating it on first-col shading is
            // untested. If such a style surfaces (a firstColumn flag whose
            // conditional paints nothing yet still shifts vertical banding), gate
            // this on a `first_col_styled` (shd) predicate to match the row side.
            let bi = if first_col { c as i64 - 1 } else { c as i64 };
            // §17.7.6.5: group consecutive `col_band` body columns into one band
            // before alternating band1/band2.
            out.push(if (bi / col_band as i64) % 2 == 0 {
                "band1Vert"
            } else {
                "band2Vert"
            });
        }
        if is_first {
            out.push("firstCol");
        }
        if is_last {
            out.push("lastCol");
        }
        out
    };

    // Build the effective merged `CondFmt` for a cell. `cell_cnf` is the cell's
    // own tcPr/cnfStyle val. `r`/`c` are the row index and the 0-based GRID
    // column of the cell's left edge. Conditions are assembled LOW→HIGH per
    // §17.7.6 and folded with `merge_cond_layers`; corner cells (row∩column)
    // sit on top.
    //
    // §17.4.7 / §17.4.8: `cnfStyle` on `trPr` (row scope) and on `tcPr` (cell
    // scope) are INDEPENDENT producer hints, not a replacement for one another.
    // Word writes the row-membership bit (firstRow / band*Horz) on the ROW's
    // `trPr/cnfStyle` and the column/corner-membership bit (firstColumn /
    // lastColumn / nwCell …) on each CELL's `tcPr/cnfStyle`. A firstColumn cell
    // in a firstRow row therefore carries ONLY `firstColumn` on its own
    // cnfStyle while the row carries `firstRow` — the cell's effective set is the
    // UNION of both scopes (plus the tblLook-derived geometry that neither
    // states). Treating the cell's cnfStyle as the complete, authoritative set
    // dropped `firstRow` from the top-left header cell (sample-25: the
    // "Country" cell lost its blue firstRow shading and white text while the
    // "Production" cell — no cell cnfStyle — kept them). Resolving row scope from
    // `row_conds(r)` and column scope from the cell's cnfStyle unioned with
    // `col_conds(c)` gives the correct union for every cell.
    let cell_cond = |r: usize, c: usize, cell_cnf: Option<&str>| -> CondFmt {
        let own = cell_cnf.map(cnf_to_conds).unwrap_or_default();
        // Row-scope conditions: the row's cnfStyle (via `row_conds`, which prefers
        // `trPr/cnfStyle` over tblLook geometry) UNIONed with any row-membership
        // bit the cell restates on its OWN cnfStyle. Word writes the row bit on
        // `trPr`, so in practice `own` adds nothing here; the union just keeps the
        // §17.4.8 corner example (a cell listing firstRow/lastRow directly) exact
        // if a producer states row scope at cell level.
        let mut rc = row_conds(r);
        for k in &own {
            if matches!(*k, "firstRow" | "lastRow" | "band1Horz" | "band2Horz") && !rc.contains(k) {
                rc.push(*k);
            }
        }
        // Column-scope conditions: the cell's own cnfStyle column/vert-band bits
        // UNIONed with the tblLook-derived geometry. A cell that carries an
        // explicit firstColumn/lastColumn/band*Vert bit contributes it here; a
        // cell with no cnfStyle falls back entirely to `col_conds(c)`.
        let mut cc = col_conds(c);
        for k in &own {
            if matches!(*k, "firstCol" | "lastCol" | "band1Vert" | "band2Vert") && !cc.contains(k) {
                cc.push(*k);
            }
        }
        let mut keys: Vec<&'static str> = Vec::new();
        // Bands first (vertical then horizontal), then row, then column.
        keys.extend(cc.iter().filter(|k| k.ends_with("Vert")).copied());
        keys.extend(rc.iter().filter(|k| k.ends_with("Horz")).copied());
        keys.extend(rc.iter().filter(|k| !k.ends_with("Horz")).copied());
        keys.extend(cc.iter().filter(|k| !k.ends_with("Vert")).copied());
        // Corner = row-edge ∩ column-edge (highest precedence). Derived from the
        // combined membership so a corner is honored whether Word stated it via
        // an explicit corner bit on the cell or only via the separate firstRow
        // (row scope) and firstColumn (cell/geometry scope) bits.
        let is_first_row = rc.contains(&"firstRow");
        let is_last_row = rc.contains(&"lastRow");
        let is_first_col = cc.contains(&"firstCol");
        let is_last_col = cc.contains(&"lastCol");
        if is_first_row && is_first_col {
            keys.push("nwCell");
        }
        if is_first_row && is_last_col {
            keys.push("neCell");
        }
        if is_last_row && is_first_col {
            keys.push("swCell");
        }
        if is_last_row && is_last_col {
            keys.push("seCell");
        }
        let layers: Vec<&CondFmt> = keys.iter().filter_map(|k| tstyle.cond.get(*k)).collect();
        let mut merged = merge_cond_layers(&layers);
        if (is_first_row || is_last_row) && (is_first_col || is_last_col) {
            // The borders of a corner cell come from its row before its
            // column, against the order of §17.7.6. Windows Word 16.0.20625
            // controls (word-table-corner-cell-borders in the renderer compatibility
            // inventory) with the built-in Medium List 2 (tblLook 04A0 and
            // 05E0, modes 14, 15 and none): the header row, which clears its
            // side borders, has no vertical rule beside its first cell, and
            // the last row keeps its top rule over the whole width, though
            // the first and last column conditions state the opposite. The
            // other properties were not in conflict there and keep the order.
            // The left and right borders of a row condition are the ends of
            // the row (docx-179 B: a header that clears only those keeps the
            // rule of the first column beside its first cell); between its
            // cells the row speaks through insideV. Only the corner cells
            // follow this: the other cells of the row are not measured.
            for key in ["firstRow", "lastRow"] {
                if let Some(cond) = keys.contains(&key).then(|| tstyle.cond.get(key)).flatten() {
                    let mut borders = cond.borders.clone();
                    if !is_first_col {
                        borders.left = borders.inside_v.clone();
                    }
                    if !is_last_col {
                        borders.right = borders.inside_v.clone();
                    }
                    merge_raw_borders(&mut merged.borders, &borders);
                }
            }
            for key in ["nwCell", "neCell", "swCell", "seCell"] {
                if let Some(cond) = keys.contains(&key).then(|| tstyle.cond.get(key)).flatten() {
                    merge_raw_borders(&mut merged.borders, &cond.borders);
                }
            }
        }
        merged
    };

    let mut rows = vec![];
    // Per-row effective conditional formatting, computed by a SINGLE grid walk
    // (gridSpan-aware) and reused by both the content-threading pass below and
    // the shading/vAlign pass after. Indexed [row][cell] in tc order; row.cells
    // is built 1:1 from the same tc list, so the indices stay aligned.
    let mut all_cell_conds: Vec<Vec<CondFmt>> = Vec::with_capacity(tr_nodes.len());
    for (r, tr_node) in tr_nodes.iter().enumerate() {
        // Pre-compute the per-cell effective conditional formatting for this
        // row, walking the grid so each cell knows its starting grid column
        // (gridSpan-aware for lastCol/banding). §17.7.2: this merged rPr/pPr is
        // threaded into the cell content as a BASE layer (below paragraph/char
        // styles + direct formatting): firstRow → the calendar header blue,
        // firstCol/lastCol → the Sun/Sat column blue, band rows their banded
        // color, etc.
        let tc_nodes = children_w_flat(*tr_node, "tc");
        let mut grid_col = 0usize;
        let mut cell_conds: Vec<CondFmt> = Vec::with_capacity(tc_nodes.len());
        for tc in &tc_nodes {
            let span = grid_span(child_w(*tc, "tcPr")) as usize;
            let cell_cnf = child_w(*tc, "tcPr")
                .and_then(|p| child_w(p, "cnfStyle"))
                .and_then(|c| attr_w(c, "val"));
            cell_conds.push(cell_cond(r, grid_col, cell_cnf.as_deref()));
            grid_col += span.max(1);
        }
        // §17.7.6.3/.4: whole-table style spacing is the base layer and a
        // matching full-row conditional style may override it. Direct table,
        // tblPrEx, and trPr spacing remain separate higher-precedence wires.
        let mut style_cell_spacing = tstyle.cell_spacing.clone();
        let mut style_cell_margins = tstyle.cell_margins.clone();
        let mut style_tbl_header = tstyle.tbl_header;
        let mut style_cant_split = tstyle.cant_split;
        for key in row_conds(r) {
            if let Some(condition) = tstyle.cond.get(key) {
                if let Some(spacing) = condition.cell_spacing.clone() {
                    style_cell_spacing = Some(spacing);
                }
                merge_table_margin_layer(&mut style_cell_margins, &condition.cell_margins);
                if condition.tbl_header.is_some() {
                    style_tbl_header = condition.tbl_header;
                }
                if condition.cant_split.is_some() {
                    style_cant_split = condition.cant_split;
                }
            }
        }
        let row = parse_table_row(
            *tr_node,
            style_map,
            num_map,
            media_map,
            chart_map,
            rel_map,
            theme,
            // §17.7.4: the effective style id includes the
            // `w:default="1"` table style when the document omits
            // `<w:tblStyle>`. Threading the effective id (rather than the
            // raw `table_style_id`) ensures cell paragraphs resolve their
            // pPr/rPr defaults from the same style chain we already used
            // for tstyle's borders, banding and cell margins. This keeps
            // the inheritance consistent across all tstyle-derived
            // attributes.
            effective_table_style_id.as_deref(),
            &cell_conds,
            style_cell_spacing,
            style_cell_margins,
            style_tbl_header,
            style_cant_split,
            depth,
            table_positioning_context,
            diagnostics,
        );
        rows.push(row);
        all_cell_conds.push(cell_conds);
    }

    // §17.4.14/.15: offsets which conflict with an authored table grid are
    // ignored; they do not manufacture columns. Cell spans may still extend an
    // insufficient grid (§17.4.16/.17/.48), so validate gridAfter against the
    // grid after those content-driven extensions are known.
    if tbl_grid.is_some() {
        let authored_grid_count = grid_columns.len() as u32;
        for row in &mut rows {
            if row.grid_before > authored_grid_count {
                row.grid_before = 0;
            }
        }
        let content_grid_count = rows
            .iter()
            .map(|row| {
                row.grid_before.saturating_add(
                    row.cells
                        .iter()
                        .map(|cell| cell.col_span.max(1))
                        .sum::<u32>(),
                )
            })
            .max()
            .unwrap_or(0)
            .max(authored_grid_count);
        for row in &mut rows {
            let occupied = row.grid_before.saturating_add(
                row.cells
                    .iter()
                    .map(|cell| cell.col_span.max(1))
                    .sum::<u32>(),
            );
            if occupied.saturating_add(row.grid_after) > content_grid_count {
                row.grid_after = 0;
            }
        }
    }

    // Apply table-style cell shading + vAlign where the cell didn't set them
    // inline. Each cell's effective conditional shading (firstRow/firstCol/band/
    // corner, §17.7.6) wins over the whole-table cell shading. Reuse the
    // per-cell condition computed in the grid walk above instead of re-walking.
    for (row, cell_conds) in rows.iter_mut().zip(all_cell_conds.iter()) {
        for (cell, eff) in row.cells.iter_mut().zip(cell_conds.iter()) {
            let cell_shd = eff.shd.clone().or_else(|| tstyle.cell_shd.clone());
            if cell.background.is_none() {
                cell.background = cell_shd;
            }
            if cell.v_align.is_empty() {
                cell.v_align = tstyle
                    .cell_valign
                    .clone()
                    .unwrap_or_else(|| "top".to_string());
            }
            if cell.no_wrap.is_none() {
                cell.no_wrap = eff.no_wrap.or(tstyle.cell_no_wrap);
            }
        }
    }

    // ECMA-376 §17.4.28: an omitted direct jc inherits the table style's jc
    // (§17.7.6, including the implicit §17.7.4 default style); left otherwise.
    // §17.4.50 ignores tblInd for the resulting non-leading justification, so a
    // style-supplied center/right must survive alongside a style tblInd.
    let jc = tbl_pr
        .and_then(|p| child_w(p, "jc"))
        .and_then(|j| attr_w(j, "val"))
        .or_else(|| tstyle.jc.clone())
        .unwrap_or_else(|| "left".to_string());

    // ECMA-376 §17.4.50 `<w:tblInd>` — indentation added BEFORE the table's
    // LEADING edge (left in an LTR table, right in an RTL/`bidiVisual` table),
    // shifting the table into the text margin. The value is a common table
    // measurement (§17.4.87 CT_TblWidth); only `type="dxa"` is a length — `pct`
    // and `auto` are ignored per §17.4.50. `w:w` is signed twips: a NEGATIVE value
    // pulls the table OUTWARD past the leading margin toward the page edge (Word
    // writes this for a header banner that must reach the physical page edge).
    // The renderer applies it only when the resolved `jc` is left/leading
    // (§17.4.50: "if the resulting justification … is not left … this property
    // shall be ignored"). A direct `nil` or a value without `w:w` is a zero
    // indent that blocks the style (§17.18.90, §17.4.87). An omitted (or
    // pct/auto-ignored) direct value inherits the
    // associated table style's tblInd (§17.7.6, including the implicit
    // §17.7.4 default table style); None only when the whole hierarchy omits
    // it. Layout distinguishes an authored indent from an omitted one under
    // `word-table-origin-compatibility`, so the style layer must survive here.
    // §17.4.50 ignores tblInd unless the resulting justification of each
    // row (tblPrEx/jc, trPr/jc, then this table jc) is leading. Keep the
    // inherited style value with its provenance so layout can drop it per
    // row; a direct tblInd keeps its established per-class contract.
    let direct_tbl_ind = tbl_pr
        .and_then(|p| child_w(p, "tblInd"))
        .and_then(crate::styles::table_indent_pt);
    let tbl_ind_inherited = direct_tbl_ind.is_none() && tstyle.tbl_ind.is_some();
    let tbl_ind = direct_tbl_ind.or(tstyle.tbl_ind);

    // ECMA-376 §17.4.52 w:tblLayout/@w:type — "fixed" | "autofit". Absent ⇒ None
    // (renderer applies the spec default "autofit").
    let layout = tbl_pr
        .and_then(|p| child_w(p, "tblLayout"))
        .and_then(|l| attr_w(l, "type"));

    // ECMA-376 §17.4.63 w:tblW (ST_TblWidth): dxa ⇒ width_pt, pct ⇒ width_pct
    // (50ths of a percent of available width), auto/nil/0 ⇒ both None.
    let (tbl_w_pt, tbl_w_pct) = tbl_pr
        .and_then(|p| child_w(p, "tblW"))
        .map(|w| {
            let wtype = attr_w(w, "type").unwrap_or_else(|| "dxa".to_string());
            match wtype.as_str() {
                "dxa" => (
                    attr_w(w, "w").map(|v| twips_to_pt(&v)).filter(|v| *v > 0.0),
                    None,
                ),
                "pct" => (
                    None,
                    attr_w(w, "w")
                        .and_then(|v| v.parse::<f64>().ok())
                        .filter(|v| *v > 0.0),
                ),
                _ => (None, None),
            }
        })
        .unwrap_or((None, None));

    // ECMA-376 §17.4.1 w:bidiVisual — RTL (visual) column order. On-off toggle.
    // The renderer mirrors the grid (logical column 0 rightmost) and flips
    // per-cell left/right borders when this is set.
    let bidi_visual = tbl_pr.and_then(|p| bool_prop(p, "bidiVisual"));

    // ECMA-376 §17.4.57 `<w:tblpPr>` — floating-table position. Its presence
    // makes the table float (out of flow). twips_to_pt accepts a leading '-'
    // (Rust f64 parsing handles signed strings), so tblpX/tblpY (signed twips)
    // round-trip correctly.
    let tblp_pr = tbl_pr.and_then(|p| child_w(p, "tblpPr")).map(|n| TblpPr {
        left_from_text: attr_w(n, "leftFromText")
            .map(|v| twips_to_pt(&v))
            .unwrap_or(0.0),
        right_from_text: attr_w(n, "rightFromText")
            .map(|v| twips_to_pt(&v))
            .unwrap_or(0.0),
        top_from_text: attr_w(n, "topFromText")
            .map(|v| twips_to_pt(&v))
            .unwrap_or(0.0),
        bottom_from_text: attr_w(n, "bottomFromText")
            .map(|v| twips_to_pt(&v))
            .unwrap_or(0.0),
        horz_anchor: attr_w(n, "horzAnchor").unwrap_or_else(|| "page".to_string()),
        // §17.4.57: did the source give ANY horizontal positioning hint? If not,
        // the spec-literal default (page edge) and Word's actual placement (text/
        // column left) diverge; the renderer resolves that via this flag.
        horz_specified: attr_w(n, "horzAnchor").is_some()
            || attr_w(n, "tblpX").is_some()
            || attr_w(n, "tblpXSpec").is_some(),
        vert_anchor: attr_w(n, "vertAnchor").unwrap_or_else(|| "page".to_string()),
        tblp_x: attr_w(n, "tblpX").map(|v| twips_to_pt(&v)).unwrap_or(0.0),
        tblp_y: attr_w(n, "tblpY").map(|v| twips_to_pt(&v)).unwrap_or(0.0),
        tblp_x_spec: attr_w(n, "tblpXSpec"),
        tblp_y_spec: attr_w(n, "tblpYSpec"),
    });

    // ECMA-376 §17.4.56 `<w:tblOverlap w:val>` — "never" | "overlap" (default
    // "overlap"). Only meaningful when the table is floating.
    let overlap = tbl_pr
        .and_then(|p| child_w(p, "tblOverlap"))
        .and_then(|n| attr_w(n, "val"));

    let required_column_count = rows
        .iter()
        .map(|row| {
            row.grid_before
                .saturating_add(
                    row.cells
                        .iter()
                        .map(|cell| cell.col_span.max(1))
                        .sum::<u32>(),
                )
                .saturating_add(row.grid_after)
        })
        .max()
        .unwrap_or(0)
        .max(grid_columns.len() as u32);
    let table_layout = TableLayoutAcquisitionWire {
        effective_style_id: effective_table_style_id,
        cell_frame: None,
        ordinary_flow: table_is_ordinary_flow(
            tbl_pr.and_then(|p| child_w(p, "tblpPr")),
            table_positioning_context,
        ),
        logical_sequence_id: format!("table-sequence:{}", logical_sequence.sequence_id),
        logical_row_offset: logical_sequence.row_offset,
        logical_total_rows: logical_sequence.total_rows,
        grid: TableGridAcquisitionWire {
            authored: tbl_grid.is_some(),
            columns: grid_columns,
            required_column_count,
        },
        preferred_width: table_width_acquisition(tbl_pr.and_then(|p| child_w(p, "tblW"))),
        layout: table_layout_kind_acquisition(tbl_pr.and_then(|p| child_w(p, "tblLayout"))),
        cell_spacing: table_width_acquisition(tbl_pr.and_then(|p| child_w(p, "tblCellSpacing"))),
        cell_margins: table_margin_acquisition(tbl_pr.and_then(|p| child_w(p, "tblCellMar"))),
        outer_edge_indent: false,
    };

    DocTable {
        col_widths,
        rows,
        borders,
        cell_margin_top: cm_top,
        cell_margin_bottom: cm_bot,
        cell_margin_left: cm_left,
        cell_margin_right: cm_right,
        jc,
        tbl_ind,
        tbl_ind_inherited,
        layout,
        width_pt: tbl_w_pt,
        width_pct: tbl_w_pct,
        bidi_visual,
        tblp_pr,
        overlap,
        table_layout,
    }
}

#[allow(clippy::too_many_arguments)]
fn parse_table_row(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    table_style_id: Option<&str>,
    // §17.7.6 resolved conditional formatting per cell (row∩column, merged in
    // precedence order), threaded into each cell's content as a base layer below
    // paragraph/char styles. Indexed positionally against the row's `tc` nodes.
    cell_conds: &[CondFmt],
    style_cell_spacing: Option<TableWidthAcquisitionWire>,
    style_cell_margins: Option<TableMarginAcquisitionWire>,
    style_tbl_header: Option<bool>,
    style_cant_split: Option<bool>,
    // Recursion-depth guard threaded from the owning table (see `parse_table`).
    depth: DepthGuard,
    table_positioning_context: TablePositioningContext,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) -> DocTableRow {
    let tr_pr = child_w(node, "trPr");
    let tr_height_node = tr_pr.and_then(|p| child_w(p, "trHeight"));
    let row_height = tr_height_node
        .and_then(|h| attr_w(h, "val"))
        .map(|v| twips_to_pt(&v));
    // ECMA-376 §17.4.80: default hRule is "auto".
    let row_height_rule = tr_height_node
        .and_then(|h| attr_w(h, "hRule"))
        .unwrap_or_else(|| "auto".to_string());
    let table_row_layout = TableRowLayoutAcquisitionWire {
        height: tr_height_node.map(|h| {
            let authored_rule = attr_w(h, "hRule");
            TableRowHeightAcquisitionWire {
                value: attr_w(h, "val"),
                rule: authored_rule.clone().unwrap_or_else(|| "auto".to_string()),
                rule_authored: authored_rule.is_some(),
            }
        }),
        justification: tr_pr
            .and_then(|p| child_w(p, "jc"))
            .and_then(|n| attr_w(n, "val")),
        before_width: table_width_acquisition(tr_pr.and_then(|p| child_w(p, "wBefore"))),
        after_width: table_width_acquisition(tr_pr.and_then(|p| child_w(p, "wAfter"))),
        grid_skip_authored: ["gridBefore", "gridAfter"].iter().any(|name| {
            tr_pr
                .and_then(|p| child_w(p, name))
                .and_then(|n| attr_w(n, "val"))
                .is_some_and(|v| decimal_number_is_positive(&v))
        }),
        cell_spacing: table_width_acquisition(tr_pr.and_then(|p| child_w(p, "tblCellSpacing"))),
        style_cell_spacing,
        style_cell_margins,
        // §17.4.60 places tblPrEx directly under tr, not inside trPr.
        exception: table_property_exception_acquisition(child_w(node, "tblPrEx")),
    };
    let is_header = tr_pr
        .and_then(|p| bool_prop(p, "tblHeader"))
        .or(style_tbl_header)
        .unwrap_or(false);
    let cant_split = tr_pr
        .and_then(|p| bool_prop(p, "cantSplit"))
        .or(style_cant_split)
        .unwrap_or(false);
    // ECMA-376 §17.4.15 / §17.4.14 — these are structural offsets into the
    // shared tblGrid. They determine which grid columns the row's first/last
    // cells occupy; wBefore/wAfter remain preferred-width constraints for those
    // skipped columns (§17.18.87).
    let skipped = |name| {
        tr_pr
            .and_then(|p| child_w(p, name))
            .and_then(|n| attr_w(n, "val"))
            .and_then(|v| v.parse::<u32>().ok())
            .unwrap_or(0)
            .min(MAX_GRID_SPAN)
    };
    let grid_before = skipped("gridBefore");
    let grid_after = skipped("gridAfter");

    let mut cells = vec![];
    // The limit holds for the row: past it, a cell has one column.
    let mut spare_columns = MAX_GRID_SPAN - grid_before;
    for (i, tc_node) in children_w_flat(node, "tc").into_iter().enumerate() {
        let cond = cell_conds.get(i);
        let mut cell = parse_table_cell(
            tc_node,
            style_map,
            num_map,
            media_map,
            chart_map,
            rel_map,
            theme,
            table_style_id,
            cond,
            depth,
            table_positioning_context,
            diagnostics,
        );
        cell.col_span = cell.col_span.min(spare_columns.max(1));
        spare_columns = spare_columns.saturating_sub(cell.col_span);
        cells.push(cell);
    }

    DocTableRow {
        cells,
        grid_before,
        grid_after,
        row_height,
        row_height_rule,
        is_header,
        cant_split,
        cuts_in_place: false,
        table_row_layout,
    }
}

#[allow(clippy::too_many_arguments)]
fn parse_table_cell(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    table_style_id: Option<&str>,
    // §17.7.6 resolved conditional formatting for the owning row.
    cond: Option<&CondFmt>,
    // Recursion-depth guard threaded from the owning row (see `parse_table`).
    depth: DepthGuard,
    table_positioning_context: TablePositioningContext,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) -> DocTableCell {
    let tc_pr = child_w(node, "tcPr");

    let col_span = grid_span(tc_pr);

    // ECMA-376 §17.4.84: ST_Merge default is "continue", so a <w:vMerge/>
    // element with no val attribute means the cell continues the merged
    // region from the row above. Only val="restart" begins a new merge.
    let v_merge = tc_pr
        .and_then(|p| child_w(p, "vMerge"))
        .map(|m| attr_w(m, "val").map(|v| v == "restart").unwrap_or(false));

    // ECMA-376 §17.4.34 (tcBorders) + §17.7.6 (conditional formatting): a cell's
    // effective borders are its inline `w:tcBorders` layered OVER the resolved
    // conditional table-style borders (firstRow/lastRow/band*/corner). Without
    // this the header underline and the `insideH/insideV w:val="nil"` that styles
    // like Medium List 2 / Medium Shading 2 use to suppress data-row gridlines
    // are silently dropped. Inline edges win per-edge; conditional fills the rest.
    let mut borders = tc_pr
        .and_then(|p| child_w(p, "tcBorders"))
        .map(|b| parse_cell_borders(b))
        .unwrap_or_default();
    if let Some(c) = cond {
        apply_cond_cell_borders(&mut borders, &c.borders);
    }

    let background = tc_pr
        .and_then(|p| child_w(p, "shd"))
        .and_then(crate::styles::shading_fill);

    // ECMA-376 §17.4.72 cell text direction. Strict §17.18.93 names are
    // normalized to their transitional equivalents; the default lrTb and
    // unknown values are None (horizontal).
    let text_direction = tc_pr
        .and_then(|p| child_w(p, "textDirection"))
        .and_then(|v| attr_w(v, "val"))
        .and_then(|value| cell_text_direction(&value));

    // ECMA-376 §17.4.21 hideMark (CT_OnOff): ignore the end-of-cell mark when
    // calculating the row height.
    let hide_mark = tc_pr
        .and_then(|p| bool_prop(p, "hideMark"))
        .unwrap_or(false);

    // Empty = not set inline; parse_table fills it from the table style (else "top").
    let v_align = tc_pr
        .and_then(|p| child_w(p, "vAlign"))
        .and_then(|v| attr_w(v, "val"))
        .unwrap_or_default();

    // ECMA-376 §17.4.71 (w:tcW) + §17.18.90 ST_TblWidth:
    //   dxa  — twentieths of a point (1/20pt) ⇒ width_pt.
    //   pct  — 50ths of a percent of the available content width (e.g.
    //          w="2500" = 50%). Resolved in the renderer where the available
    //          width is known ⇒ width_pct.
    //   auto, nil — no width preference; both None (column falls back to grid).
    let tc_w = tc_pr.and_then(|p| child_w(p, "tcW"));
    let (width_pt, width_pct) = tc_w
        .map(|w| {
            let wtype = attr_w(w, "type").unwrap_or_else(|| "dxa".to_string());
            match wtype.as_str() {
                "dxa" => (attr_w(w, "w").map(|v| twips_to_pt(&v)), None),
                "pct" => (None, attr_w(w, "w").and_then(|v| v.parse::<f64>().ok())),
                _ => (None, None),
            }
        })
        .unwrap_or((None, None));
    // ECMA-376 17.4.29: retain explicit false so it can cancel a style's
    // noWrap; AutoFit uses only a resolved true in its width constraints.
    let no_wrap = tc_pr.and_then(|p| bool_prop(p, "noWrap"));

    // Per-cell margins (ECMA-376 §17.4.42 `<w:tcPr><w:tcMar>`). Each edge,
    // when present, overrides the table-level `<w:tblCellMar>` default; absent
    // edges stay None so the renderer falls back to the table default.
    // The schema allows one tcMar (CT_TcPrBase, maxOccurs 1). Repeated ones
    // are malformed; Word recovers them edge by edge in document order, a later
    // edge element replacing an earlier one (#2125 controls), so an empty or
    // partial element does not reset the edges another one sets.
    let tc_mars = tc_pr.map(|p| children_w(p, "tcMar")).unwrap_or_default();
    let tc_mar_edge = |name: &str| tc_mars.iter().rev().find_map(|m| child_w(*m, name));
    let edge_mar = |name: &str| {
        tc_mar_edge(name)
            .and_then(|n| attr_w(n, "w"))
            .map(|v| twips_to_pt(&v))
    };
    let margin_top = edge_mar("top");
    let margin_bottom = edge_mar("bottom");
    let margin_left = edge_mar("left");
    let margin_right = edge_mar("right");
    let table_cell_layout = TableCellLayoutAcquisitionWire {
        preferred_width: table_width_acquisition(tc_w),
        margins: (!tc_mars.is_empty()).then(|| table_margin_acquisition_with(&tc_mar_edge)),
    };

    // ECMA-376 §17.4.7: a cell may contain paragraphs AND nested tables in
    // any order. element_children_flat unwraps sdt wrappers like elsewhere.
    let mut content: Vec<CellElement> = vec![];
    // A complex field cannot cross a cell boundary in well-formed content, so a
    // cell gets its own field scope (paragraphs within the cell still share it).
    let mut field = FieldState::default();
    // §17.4.37 applies inside a cell too: nested source tables use the same
    // parser-owned membership as body-level tables.
    let cell_children = element_children_flat(node);
    let logical_table_children: Vec<_> = cell_children
        .iter()
        .copied()
        .map(|child| (child, false))
        .collect();
    let logical_table_sequences = logical_table_sequence_contexts(
        &logical_table_children,
        style_map,
        table_positioning_context,
    );
    for child in cell_children {
        match child.tag_name().name() {
            "p" => {
                let mut paragraph = parse_paragraph_cond_at_depth_with_diagnostics(
                    child,
                    style_map,
                    num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    table_style_id,
                    cond,
                    &mut field,
                    depth,
                    diagnostics,
                    false,
                    // A cell paragraph may carry its row's frame; no Word
                    // control measured cancellation there.
                    false,
                );
                if style_map.keeps_space_of_same_style_in_tables {
                    paragraph.contextual_spacing = false;
                }
                paragraph.bookmarks_before = crate::loose_bookmarks::before_cell_paragraph(child);
                content.push(CellElement::Paragraph(Box::new(paragraph)));
            }
            // A nested table resolves its OWN table style + conditional
            // formatting; the outer cell's `cond` does not propagate into it.
            //
            // Descend the depth guard here — this `<w:tbl>` inside a `<w:tc>` is
            // the one real recursion level. A crossing latches a typed hard
            // resource failure before stopping recursion; this provisional
            // table cannot be published by the package operation.
            "tbl" if table_has_rows(child) => {
                if let Some(child_depth) = depth.descend_by(TABLE_DEPTH_LEVELS) {
                    content.push(CellElement::Table(Box::new(parse_table_with_diagnostics(
                        child,
                        style_map,
                        num_map,
                        media_map,
                        chart_map,
                        rel_map,
                        theme,
                        child_depth,
                        table_positioning_context,
                        logical_table_sequences
                            .get(&child.id())
                            .copied()
                            .unwrap_or_else(|| LogicalTableSequenceContext::standalone(child)),
                        diagnostics,
                    ))));
                }
            }
            _ => {}
        }
    }

    DocTableCell {
        content,
        col_span,
        v_merge,
        borders,
        background,
        v_align,
        width_pt,
        width_pct,
        no_wrap,
        margin_top,
        margin_bottom,
        margin_left,
        margin_right,
        table_cell_layout,
        text_direction,
        hide_mark,
    }
}

/// ECMA-376 §17.18.93 ST_TextDirection for a table cell: transitional values
/// are kept, strict values map to their transitional equivalents, and the
/// default (`lrTb`/`tb`) or an unknown token is `None`.
fn cell_text_direction(value: &str) -> Option<String> {
    let transitional = match value {
        "tbRl" | "rl" => "tbRl",
        "btLr" | "lr" => "btLr",
        "lrTbV" | "tbV" => "lrTbV",
        "tbRlV" | "rlV" => "tbRlV",
        "tbLrV" | "lrV" => "tbLrV",
        _ => return None,
    };
    Some(transitional.to_string())
}

fn parse_table_borders(node: roxmltree::Node) -> TableBorders {
    // ECMA-376 §17.4.* tblBorders: the vertical edges may be given either as the
    // legacy physical names (w:left/w:right) or as the logical edges
    // (w:start/w:end, §17.4.66-67). Prefer the physical name when both are
    // present, else fall back to the logical alias. The renderer handles
    // visual mirroring for bidiVisual tables via its `mirror` flag, so at
    // parse time start→left and end→right unconditionally.
    TableBorders {
        top: child_w(node, "top").map(parse_border_spec),
        bottom: child_w(node, "bottom").map(parse_border_spec),
        left: child_w(node, "left")
            .or_else(|| child_w(node, "start"))
            .map(parse_border_spec),
        right: child_w(node, "right")
            .or_else(|| child_w(node, "end"))
            .map(parse_border_spec),
        inside_h: child_w(node, "insideH").map(parse_border_spec),
        inside_v: child_w(node, "insideV").map(parse_border_spec),
    }
}

fn parse_cell_borders(node: roxmltree::Node) -> CellBorders {
    // ECMA-376 §17.4.* tcBorders: same logical/physical edge aliasing as
    // tblBorders. w:start/w:end (§17.4.66-67) are the logical vertical edges;
    // w:left/w:right the physical names. Prefer physical, fall back to logical.
    // insideH/insideV (§17.4.34) are kept so a conditional tcBorders with
    // `insideH w:val="nil"` (banded data rows) reaches the renderer.
    CellBorders {
        top: child_w(node, "top").map(parse_border_spec),
        bottom: child_w(node, "bottom").map(parse_border_spec),
        left: child_w(node, "left")
            .or_else(|| child_w(node, "start"))
            .map(parse_border_spec),
        right: child_w(node, "right")
            .or_else(|| child_w(node, "end"))
            .map(parse_border_spec),
        inside_h: child_w(node, "insideH").map(parse_border_spec),
        inside_v: child_w(node, "insideV").map(parse_border_spec),
        // §17.4.73 / §17.4.79: the cell diagonals (CT_TcBorders only).
        tl2br: child_w(node, "tl2br").map(parse_border_spec),
        tr2bl: child_w(node, "tr2bl").map(parse_border_spec),
    }
}

/// Convert one table-style border edge ([`EdgeBorder`]) into the serialized
/// [`BorderSpec`] used by cell/table borders. `nil`/`none` styles are preserved
/// verbatim (the renderer treats both as "no border") so a conditional
/// `insideH w:val="nil"` can suppress the table-level interior gridline.
fn edge_to_border_spec(e: &EdgeBorder) -> BorderSpec {
    BorderSpec {
        width: e.width,
        color: e.color.clone(),
        style: e.style.clone(),
    }
}

/// Fold a conditional table-style block's borders (§17.7.6 `w:tblStylePr` →
/// `w:tcBorders`, already merged across the matching condition layers) UNDER a
/// cell's inline `w:tcBorders`. Inline edges win per-edge (§17.4 direct cell
/// formatting beats the style); an edge the cell did not set inline is taken
/// from the conditional block. This is how a Medium List 2 data cell picks up
/// `insideH w:val="nil"` (suppressing the banded gridline) while still letting an
/// inline tcBorders override on a specific cell. Edges absent from both stay
/// `None` so the renderer falls back to the table-level inside/outside spec.
fn apply_cond_cell_borders(dst: &mut CellBorders, src: &RawTblBorders) {
    if dst.top.is_none() {
        dst.top = src.top.as_ref().map(edge_to_border_spec);
    }
    if dst.bottom.is_none() {
        dst.bottom = src.bottom.as_ref().map(edge_to_border_spec);
    }
    if dst.left.is_none() {
        dst.left = src.left.as_ref().map(edge_to_border_spec);
    }
    if dst.right.is_none() {
        dst.right = src.right.as_ref().map(edge_to_border_spec);
    }
    if dst.inside_h.is_none() {
        dst.inside_h = src.inside_h.as_ref().map(edge_to_border_spec);
    }
    if dst.inside_v.is_none() {
        dst.inside_v = src.inside_v.as_ref().map(edge_to_border_spec);
    }
    if dst.tl2br.is_none() {
        dst.tl2br = src.tl2br.as_ref().map(edge_to_border_spec);
    }
    if dst.tr2bl.is_none() {
        dst.tr2bl = src.tr2bl.as_ref().map(edge_to_border_spec);
    }
}

/// Decode a `w:cnfStyle` bitmask (12 chars) into the set of `w:tblStylePr`
/// condition keys it selects, ordered LOW→HIGH precedence per ECMA-376 §17.7.6
/// (wholeTable < band*Vert < band*Horz < firstRow/lastRow < firstCol/lastCol <
/// corner cells). The caller folds the matching `CondFmt`s in this order.
///
/// Bit positions follow ECMA-376 Part 4 §14.11.9 ST_Cnf (12-char string, char 1
/// = leftmost = most significant). Verified against the spec's own example
/// `w:val="101000000100"` = {firstRow, firstColumn, NW Cell}:
///   0 firstRow      1 lastRow       2 firstColumn   3 lastColumn
///   4 band1Vert     5 band2Vert     6 band1Horz     7 band2Horz
///   8 neCell        9 nwCell       10 seCell       11 swCell
/// (Note the corner order in the bitmask is NE,NW,SE,SW — NOT the §17.7.6
/// precedence order; we re-order to precedence below.)
fn cnf_to_conds(cnf: &str) -> Vec<&'static str> {
    let bytes = cnf.as_bytes();
    let bit = |i: usize| bytes.get(i).copied() == Some(b'1');
    let mut out: Vec<&'static str> = Vec::new();
    // Vertical column bands (lowest of the conditional layers above wholeTable).
    if bit(4) {
        out.push("band1Vert");
    }
    if bit(5) {
        out.push("band2Vert");
    }
    // Horizontal row bands.
    if bit(6) {
        out.push("band1Horz");
    }
    if bit(7) {
        out.push("band2Horz");
    }
    // First/last row.
    if bit(0) {
        out.push("firstRow");
    }
    if bit(1) {
        out.push("lastRow");
    }
    // First/last column (override row conditions).
    if bit(2) {
        out.push("firstCol");
    }
    if bit(3) {
        out.push("lastCol");
    }
    // Corner cells (highest precedence). Bitmask order is NE,NW,SE,SW; emit in
    // the §17.7.6 corner order (NW,NE,SW,SE) — within corners only one applies
    // per cell so the relative order is immaterial, but keep it spec-aligned.
    if bit(9) {
        out.push("nwCell");
    }
    if bit(8) {
        out.push("neCell");
    }
    if bit(11) {
        out.push("swCell");
    }
    if bit(10) {
        out.push("seCell");
    }
    out
}

/// Fill table-border edges from a table style where the inline table didn't set them.
fn apply_style_borders(dst: &mut TableBorders, src: &RawTblBorders) {
    let usable = |e: &EdgeBorder| e.style != "none" && e.style != "nil";
    let conv = |e: &EdgeBorder| BorderSpec {
        width: e.width,
        color: e.color.clone(),
        style: e.style.clone(),
    };
    if dst.top.is_none() {
        if let Some(e) = &src.top {
            if usable(e) {
                dst.top = Some(conv(e));
            }
        }
    }
    if dst.bottom.is_none() {
        if let Some(e) = &src.bottom {
            if usable(e) {
                dst.bottom = Some(conv(e));
            }
        }
    }
    if dst.left.is_none() {
        if let Some(e) = &src.left {
            if usable(e) {
                dst.left = Some(conv(e));
            }
        }
    }
    if dst.right.is_none() {
        if let Some(e) = &src.right {
            if usable(e) {
                dst.right = Some(conv(e));
            }
        }
    }
    if dst.inside_h.is_none() {
        if let Some(e) = &src.inside_h {
            if usable(e) {
                dst.inside_h = Some(conv(e));
            }
        }
    }
    if dst.inside_v.is_none() {
        if let Some(e) = &src.inside_v {
            if usable(e) {
                dst.inside_v = Some(conv(e));
            }
        }
    }
}

/// Resource limit: every grid column takes memory in the layout, and a span
/// can name billions of them. Word itself makes tables of up to 63 columns.
const MAX_GRID_SPAN: u32 = 1000;

/// ECMA-376 §17.4.17 `<w:gridSpan>` of a cell with the properties `tc_pr`.
fn grid_span(tc_pr: Option<roxmltree::Node>) -> u32 {
    tc_pr
        .and_then(|p| child_w(p, "gridSpan"))
        .and_then(|g| attr_w(g, "val"))
        .and_then(|v| v.parse::<u32>().ok())
        .unwrap_or(1)
        .min(MAX_GRID_SPAN)
}

fn parse_border_spec(node: roxmltree::Node) -> BorderSpec {
    let style = attr_w(node, "val").unwrap_or_else(|| "none".to_string());
    let width = attr_w(node, "sz")
        .map(|v| {
            v.parse::<f64>().unwrap_or(4.0).max(0.0) / 8.0 // eighth-points → pt
        })
        .unwrap_or(0.5);
    let color = attr_w(node, "color")
        .filter(|c| c != "auto")
        .map(|c| c.to_lowercase());
    BorderSpec {
        width,
        color,
        style,
    }
}

#[cfg(test)]
mod decimal_number_tests {
    use super::decimal_number_is_positive;

    #[test]
    fn positivity_is_lexical_and_unbounded() {
        for value in ["1", "+2", " 07 ", "4294967296", "99999999999999999999999"] {
            assert!(decimal_number_is_positive(value), "{value}");
        }
        for value in ["0", "000", "+0", "-1", "-4294967296", "", "+", "1.5", "x"] {
            assert!(!decimal_number_is_positive(value), "{value}");
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xml_util::W_NS;

    fn parse_tbl(body: &str) -> DocTable {
        parse_tbl_in_story(body, TablePositioningContext::Normal)
    }

    fn grid_of(row: &str) -> (u32, Vec<u32>, u32) {
        let row = &parse_tbl(&format!("<w:tr>{row}</w:tr>")).rows[0];
        (
            row.grid_before,
            row.cells.iter().map(|cell| cell.col_span).collect(),
            row.grid_after,
        )
    }

    #[test]
    fn a_row_spans_a_bounded_number_of_grid_columns() {
        let skip = |before: u32, after: u32| {
            format!(
                r#"<w:trPr><w:gridBefore w:val="{before}"/><w:gridAfter w:val="{after}"/></w:trPr>"#
            )
        };
        let cell = |span: u32| {
            format!(r#"<w:tc><w:tcPr><w:gridSpan w:val="{span}"/></w:tcPr><w:p/></w:tc>"#)
        };
        let ordinary = format!("{}{}{}", skip(1, 2), cell(3), cell(1));
        assert_eq!(grid_of(&ordinary), (1, vec![3, 1], 2));
        let skipped = format!("{}{}", skip(4_000_000_000, 4_000_000_000), cell(2));
        assert_eq!(grid_of(&skipped), (1000, vec![1], 1000));
        let spanned = cell(900).repeat(4);
        assert_eq!(grid_of(&spanned), (0, vec![900, 100, 1, 1], 0));
    }

    fn parse_tbl_in_story(
        body: &str,
        table_positioning_context: TablePositioningContext,
    ) -> DocTable {
        let xml = format!(r#"<w:tbl xmlns:w="{ns}">{body}</w:tbl>"#, ns = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        parse_table(
            doc.root_element(),
            &style_map,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            DepthGuard::root(),
            table_positioning_context,
            LogicalTableSequenceContext::standalone(doc.root_element()),
        )
    }

    fn parse_tbl_with_style_map(body: &str, style_map: &StyleMap) -> DocTable {
        let xml = format!(r#"<w:tbl xmlns:w="{ns}">{body}</w:tbl>"#, ns = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        parse_table(
            doc.root_element(),
            style_map,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            DepthGuard::root(),
            TablePositioningContext::Normal,
            LogicalTableSequenceContext::standalone(doc.root_element()),
        )
    }

    #[test]
    fn table_row_preserves_grid_columns_before_and_after_cells() {
        // ECMA-376 §17.4.15 / §17.4.14: gridBefore/gridAfter are structural
        // grid offsets, not ignorable preferred-width hints. A consumer must
        // skip these columns before/after placing the row's real cells.
        let table = parse_tbl(
            r#"
            <w:tblGrid>
              <w:gridCol w:w="400"/><w:gridCol w:w="800"/><w:gridCol w:w="1200"/>
            </w:tblGrid>
            <w:tr>
              <w:trPr>
                <w:gridBefore w:val="1"/><w:wBefore w:w="400" w:type="dxa"/>
                <w:gridAfter w:val="1"/><w:wAfter w:w="1200" w:type="dxa"/>
              </w:trPr>
              <w:tc><w:tcPr><w:tcW w:w="800" w:type="dxa"/></w:tcPr><w:p/></w:tc>
            </w:tr>
            "#,
        );
        let row = serde_json::to_value(&table.rows[0]).expect("serialize table row");
        assert_eq!(row["gridBefore"], 1);
        assert_eq!(row["gridAfter"], 1);
    }

    #[test]
    fn table_layout_wire_preserves_authored_grid_width_and_style_facts() {
        // §17.4.62/§17.7.4: an explicit table style is effective only when it
        // resolves to a real `<w:style w:type="table">`. Supply that style so
        // this wire-preservation test exercises the valid-explicit-style path;
        // the unresolved/non-table case is asserted separately by
        // `unresolved_or_non_table_style_is_not_an_effective_grouping_identity`.
        let table = parse_tbl_with_style_map(
            r#"
            <w:tblPr>
              <w:tblStyle w:val="SyntheticTableStyle"/>
              <w:tblW w:w="3750" w:type="pct"/>
              <w:tblLayout w:type="fixed"/>
              <w:tblCellSpacing w:w="40" w:type="dxa"/>
            </w:tblPr>
            <w:tblGrid><w:gridCol w:w="720"/><w:gridCol/></w:tblGrid>
            <w:tr>
              <w:trPr>
                <w:jc w:val="end"/>
                <w:gridBefore w:val="1"/><w:wBefore w:w="15%" w:type="pct"/>
                <w:gridAfter w:val="1"/><w:wAfter w:w="auto" w:type="auto"/>
                <w:trHeight w:val="480"/>
                <w:tblCellSpacing w:w="20" w:type="dxa"/>
              </w:trPr>
              <w:tblPrEx>
                <w:tblW w:w="1440" w:type="dxa"/>
                <w:tblLayout w:type="autofit"/>
                <w:jc w:val="center"/>
                <w:tblInd w:w="120" w:type="dxa"/>
                <w:tblCellSpacing w:w="10" w:type="dxa"/>
                <w:tblCellMar><w:start w:w="90" w:type="dxa"/></w:tblCellMar>
                <w:tblBorders><w:top w:val="double" w:sz="8"/></w:tblBorders>
              </w:tblPrEx>
              <w:tc>
                <w:tcPr>
                  <w:gridSpan w:val="3"/>
                  <w:tcW w:w="2500" w:type="pct"/>
                  <w:tcMar>
                    <w:start w:w="100" w:type="dxa"/>
                    <w:end w:w="500" w:type="pct"/>
                  </w:tcMar>
                </w:tcPr>
                <w:p/>
              </w:tc>
            </w:tr>
            "#,
            &StyleMap::parse(&format!(
                r#"<w:styles xmlns:w="{ns}"><w:style w:type="table" w:styleId="SyntheticTableStyle"/></w:styles>"#,
                ns = W_NS,
            )),
        );

        let wire = serde_json::to_value(&table).expect("serialize table layout wire");
        assert_eq!(wire["colWidths"], serde_json::json!([36.0, 0.0]));
        assert_eq!(
            wire["__tableLayout"]["effectiveStyleId"],
            "SyntheticTableStyle"
        );
        assert_eq!(wire["__tableLayout"]["ordinaryFlow"], true);
        assert_eq!(wire["__tableLayout"]["grid"]["authored"], true);
        assert_eq!(wire["__tableLayout"]["grid"]["columns"][0]["width"], "720");
        assert_eq!(
            wire["__tableLayout"]["grid"]["columns"][1]["width"],
            serde_json::Value::Null
        );
        assert_eq!(wire["__tableLayout"]["grid"]["requiredColumnCount"], 4);
        assert_eq!(
            wire["__tableLayout"]["preferredWidth"],
            serde_json::json!({
                "kind": "pct", "value": "3750"
            })
        );
        assert_eq!(
            wire["__tableLayout"]["layout"],
            serde_json::json!({ "kind": "fixed" })
        );
        assert_eq!(
            wire["__tableLayout"]["cellSpacing"],
            serde_json::json!({
                "kind": "dxa", "value": "40"
            })
        );

        let row = &wire["rows"][0]["__tableRowLayout"];
        assert_eq!(
            row["height"],
            serde_json::json!({
                "value": "480", "rule": "auto", "ruleAuthored": false
            })
        );
        assert_eq!(row["justification"], "end");
        assert_eq!(wire["rows"][0]["gridAfter"], 0);
        assert_eq!(
            row["beforeWidth"],
            serde_json::json!({ "kind": "pct", "value": "15%" })
        );
        assert_eq!(
            row["afterWidth"],
            serde_json::json!({ "kind": "auto", "value": "auto" })
        );
        assert_eq!(
            row["cellSpacing"],
            serde_json::json!({ "kind": "dxa", "value": "20" })
        );
        assert_eq!(
            row["exception"]["layout"],
            serde_json::json!({ "kind": "autofit" })
        );
        assert_eq!(
            row["exception"]["preferredWidth"],
            serde_json::json!({
                "kind": "dxa", "value": "1440"
            })
        );
        assert_eq!(row["exception"]["justification"], "center");
        assert_eq!(
            row["exception"]["indent"],
            serde_json::json!({
                "kind": "dxa", "value": "120"
            })
        );
        assert_eq!(
            row["exception"]["cellSpacing"],
            serde_json::json!({
                "kind": "dxa", "value": "10"
            })
        );
        assert_eq!(
            row["exception"]["cellMargins"]["start"],
            serde_json::json!({
                "kind": "dxa", "value": "90"
            })
        );
        assert_eq!(row["exception"]["borders"]["top"]["style"], "double");

        let cell = &wire["rows"][0]["cells"][0]["__tableCellLayout"];
        assert_eq!(
            cell["preferredWidth"],
            serde_json::json!({
                "kind": "pct", "value": "2500"
            })
        );
        assert_eq!(
            cell["margins"]["start"],
            serde_json::json!({
                "kind": "dxa", "value": "100"
            })
        );
        assert_eq!(
            cell["margins"]["end"],
            serde_json::json!({
                "kind": "pct", "value": "500"
            })
        );
    }

    #[test]
    fn table_layout_wire_retains_word_effective_floating_status() {
        let ordinary = [
            r#"<w:tblPr/><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            r#"<w:tblPr><w:tblpPr/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            // A distance-from-text attribute prevents the "all omitted" arm,
            // but the (c) anchor defaults plus zero offset defaults still meet
            // every condition of the ignored-zero arm in (b).
            r#"<w:tblPr><w:tblpPr w:leftFromText="20"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            r#"<w:tblPr><w:tblpPr w:tblpX="0" w:tblpY="0" w:horzAnchor="text" w:vertAnchor="margin"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            r#"<w:tblPr><w:tblpPr w:tblpX="0" w:tblpY="0" w:horzAnchor="text" w:vertAnchor="page"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            // The literal (b) predicate does not exempt relative-position
            // attributes: default tblpX/tblpY remain zero in both cases.
            r#"<w:tblPr><w:tblpPr w:tblpXSpec="center"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            r#"<w:tblPr><w:tblpPr w:tblpYSpec="center"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        ];
        for body in ordinary {
            assert!(
                parse_tbl(body).table_layout.ordinary_flow,
                "[MS-OI29500] 2.1.162(b-c) ignored tblpPr must remain in ordinary flow"
            );
        }

        let floating = [
            // (e): the saved one-twip nudge avoids the lexical zero predicate;
            // Word subtracts it only when resolving the display coordinate.
            r#"<w:tblPr><w:tblpPr w:tblpX="1"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            r#"<w:tblPr><w:tblpPr w:tblpY="1"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            r#"<w:tblPr><w:tblpPr w:horzAnchor="page"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            r#"<w:tblPr><w:tblpPr w:vertAnchor="text"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        ];
        for body in floating {
            assert!(
                !parse_tbl(body).table_layout.ordinary_flow,
                "a non-ignored tblpPr must be retained as effective floating placement"
            );
        }
    }

    #[test]
    fn note_story_always_ignores_table_positioning() {
        let table = parse_tbl_in_story(
            r#"<w:tblPr><w:tblpPr w:tblpX="720" w:tblpY="720" w:horzAnchor="page" w:vertAnchor="page"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            TablePositioningContext::IgnoredStory,
        );

        assert!(table.table_layout.ordinary_flow);
    }

    #[test]
    fn table_layout_wire_distinguishes_explicit_and_omitted_height_rule() {
        let table = parse_tbl(
            r#"
            <w:tr><w:trPr><w:trHeight w:val="240"/></w:trPr><w:tc><w:p/></w:tc></w:tr>
            <w:tr><w:trPr><w:trHeight w:val="240" w:hRule="auto"/></w:trPr><w:tc><w:p/></w:tc></w:tr>
            "#,
        );
        let wire = serde_json::to_value(&table).expect("serialize table layout wire");
        assert_eq!(
            wire["rows"][0]["__tableRowLayout"]["height"]["ruleAuthored"],
            false
        );
        assert_eq!(
            wire["rows"][1]["__tableRowLayout"]["height"]["ruleAuthored"],
            true
        );
    }

    #[test]
    fn authored_grid_ignores_before_and_after_offsets_which_do_not_fit() {
        let table = parse_tbl(
            r#"
            <w:tblGrid><w:gridCol w:w="400"/><w:gridCol w:w="800"/></w:tblGrid>
            <w:tr>
              <w:trPr><w:gridBefore w:val="3"/><w:gridAfter w:val="1"/></w:trPr>
              <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc>
            </w:tr>
            "#,
        );
        let wire = serde_json::to_value(table).expect("serialize normalized table grid");
        assert_eq!(wire["rows"][0]["gridBefore"], 0);
        assert_eq!(wire["rows"][0]["gridAfter"], 0);
        assert_eq!(wire["__tableLayout"]["grid"]["requiredColumnCount"], 2);
    }

    // ── Nested-table recursion depth guard (RB2) ───────────────────────────
    //
    // A `<w:tbl>` may nest inside a `<w:tc>` (§17.4.38); the natural parser is
    // directly recursive (parse_table → row → cell → parse_table). A hand-crafted
    // document nesting tables thousands deep must NOT overflow the WASM stack and
    // trap the parse — the depth guard bounds it and drops the over-deep tail.

    /// Build `levels` tables nested one-per-cell as the *inner body* of an outer
    /// `<w:tbl>` (which `parse_tbl` supplies). The innermost cell holds one
    /// paragraph. Each `<w:tbl>` here plus the outer wrapper is one recursion.
    fn nested_table_body(levels: usize) -> String {
        // Every nested table keeps a row: a row-less table is no model block.
        let mut inner =
            String::from("<w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>");
        for _ in 0..levels {
            inner = format!("<w:tr><w:tc><w:tbl>{inner}</w:tbl></w:tc></w:tr>");
        }
        inner
    }

    /// Count nested-table depth by walking down the first cell's first table.
    fn table_nesting_depth(t: &DocTable) -> usize {
        let mut depth = 1;
        let mut cur = t;
        loop {
            let next = cur
                .rows
                .first()
                .and_then(|r| r.cells.first())
                .and_then(|c| {
                    c.content.iter().find_map(|e| match e {
                        CellElement::Table(inner) => Some(inner),
                        _ => None,
                    })
                });
            match next {
                Some(inner) => {
                    depth += 1;
                    cur = inner;
                }
                None => break,
            }
        }
        depth
    }

    /// Exercise the recursive table walker with generous native stack headroom.
    /// Trusted fixtures bypass the separate production XML depth policy.
    fn parse_tbl_deep(levels: usize) -> DocTable {
        std::thread::Builder::new()
            .stack_size(256 * 1024 * 1024)
            .spawn(move || parse_tbl(&nested_table_body(levels)))
            .unwrap()
            .join()
            .unwrap()
    }

    #[test]
    fn deeply_nested_tables_do_not_trap() {
        // ~2 000 nested tables is ~30× the depth limit; pre-guard this recurses
        // 2 000 frames and traps on the WASM stack. The guard caps the descent so
        // parsing RETURNS a (truncated) table instead of aborting.
        let table = parse_tbl_deep(2_000);
        let observed = table_nesting_depth(&table);
        // Bounded near the shared depth limit, never the full 2 000 levels.
        let limit = ooxml_common::depth::MAX_PARSE_DEPTH as usize;
        assert!(
            observed <= limit + 1,
            "nesting must be bounded by the guard, got {observed}"
        );
        assert!(observed >= 2, "at least a couple levels should survive");
    }

    #[test]
    fn shallow_nested_tables_are_fully_preserved() {
        // A modest nest (well under the limit) is parsed in full — the guard does
        // not truncate legitimate documents. 5 inner tables + the outer = depth 6.
        let table = parse_tbl_deep(5);
        assert_eq!(table_nesting_depth(&table), 6);
    }

    // ECMA-376 §17.4.71 — a cell's `<w:tcW>` preferred width (type="dxa") reaches
    // the model as `width_pt` so the renderer can size autofit columns by it.
    #[test]
    fn cell_tcw_dxa_surfaces_as_width_pt() {
        let t = parse_tbl(
            r#"<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="8306"/></w:tblGrid>
               <w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>
                 <w:p/></w:tc></w:tr>"#,
        );
        let cell = &t.rows[0].cells[0];
        // 2000 twips = 100 pt.
        assert_eq!(cell.width_pt, Some(100.0));
        assert_eq!(cell.width_pct, None);
        // tblGrid still parsed independently (8306 twips ≈ 415.3 pt).
        assert!((t.col_widths[0] - 415.3).abs() < 0.1);
    }

    // ECMA-376 §17.4.71 + §17.18.90 — type="pct" carries no twips; it surfaces as
    // `width_pct` (50ths of a percent) for the renderer to resolve.
    #[test]
    fn cell_tcw_pct_surfaces_as_width_pct() {
        let t = parse_tbl(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr>
                 <w:p/></w:tc></w:tr>"#,
        );
        let cell = &t.rows[0].cells[0];
        assert_eq!(cell.width_pt, None);
        assert_eq!(cell.width_pct, Some(2500.0));
    }

    #[test]
    fn cell_no_wrap_preserves_explicit_on_and_off_values() {
        let table = parse_tbl(
            r#"<w:tblGrid><w:gridCol w:w="2500"/></w:tblGrid>
               <w:tr><w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/><w:noWrap/></w:tcPr><w:p/></w:tc></w:tr>
               <w:tr><w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/><w:noWrap w:val="0"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );
        assert_eq!(table.rows[0].cells[0].no_wrap, Some(true));
        assert_eq!(table.rows[1].cells[0].no_wrap, Some(false));
    }

    #[test]
    fn cell_no_wrap_layers_table_style_condition_and_inline_clearing() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="table" w:styleId="Base"><w:tcPr><w:noWrap/></w:tcPr></w:style>
              <w:style w:type="table" w:styleId="Derived"><w:basedOn w:val="Base"/>
                <w:tblStylePr w:type="firstRow"><w:tcPr><w:noWrap w:val="0"/></w:tcPr></w:tblStylePr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let table = parse_tbl_with_styles(
            r#"<w:tblPr><w:tblStyle w:val="Derived"/><w:tblLook w:firstRow="1"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2500"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>
               <w:tr><w:tc><w:p/></w:tc></w:tr>
               <w:tr><w:tc><w:tcPr><w:noWrap w:val="0"/></w:tcPr><w:p/></w:tc></w:tr>"#,
            &styles,
        );
        assert_eq!(table.rows[0].cells[0].no_wrap, Some(false));
        assert_eq!(table.rows[1].cells[0].no_wrap, Some(true));
        assert_eq!(table.rows[2].cells[0].no_wrap, Some(false));
    }

    // ECMA-376 §17.4.52 — absent `<w:tblLayout>` ⇒ None (renderer default autofit).
    #[test]
    fn absent_tbl_layout_is_none() {
        let t = parse_tbl(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        );
        assert_eq!(t.layout, None);
    }

    // ECMA-376 §17.4.52 — explicit fixed layout reaches the model verbatim.
    #[test]
    fn fixed_tbl_layout_surfaces() {
        let t = parse_tbl(
            r#"<w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        );
        assert_eq!(t.layout.as_deref(), Some("fixed"));
    }

    // ECMA-376 §17.4.63 — `<w:tblW w:type="auto" w:w="0">` carries no preference.
    #[test]
    fn tbl_w_auto_zero_is_none() {
        let t = parse_tbl(
            r#"<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        );
        assert_eq!(t.width_pt, None);
        assert_eq!(t.width_pct, None);
    }

    // ECMA-376 §17.4.50 — `<w:tblInd w:type="dxa">` surfaces as signed pt.
    #[test]
    fn tbl_ind_dxa_surfaces_as_pt() {
        let t = parse_tbl(
            r#"<w:tblPr><w:tblInd w:w="1440" w:type="dxa"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        );
        assert_eq!(t.tbl_ind, Some(72.0)); // 1440 twips = 72 pt
    }

    // ECMA-376 §17.4.50 — a NEGATIVE tblInd (table pulled outward toward the page
    // edge, as sample-28's header banner uses) round-trips its sign.
    #[test]
    fn tbl_ind_negative_dxa_round_trips_sign() {
        let t = parse_tbl(
            r#"<w:tblPr><w:tblInd w:w="-1301" w:type="dxa"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        );
        assert_eq!(t.tbl_ind, Some(-65.05)); // -1301 twips = -65.05 pt
    }

    // ECMA-376 §17.4.50 — `type="pct"`/`auto` are NOT lengths and must be ignored.
    #[test]
    fn tbl_ind_pct_is_ignored() {
        let t = parse_tbl(
            r#"<w:tblPr><w:tblInd w:w="500" w:type="pct"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        );
        assert_eq!(t.tbl_ind, None);
    }

    // Omitting `<w:tblInd>` leaves the direct indent unset (None).
    #[test]
    fn tbl_ind_absent_is_none() {
        let t = parse_tbl(
            r#"<w:tblPr/>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        );
        assert_eq!(t.tbl_ind, None);
    }

    // ECMA-376 §17.4.72 cell text direction: transitional values are kept,
    // strict values normalize, and the default/unknown values stay unset.
    #[test]
    fn cell_text_direction_surfaces_transitional_values() {
        for (authored, expected) in [
            ("tbRl", Some("tbRl")),
            ("btLr", Some("btLr")),
            ("tbRlV", Some("tbRlV")),
            ("lrTbV", Some("lrTbV")),
            ("tbLrV", Some("tbLrV")),
            ("rl", Some("tbRl")),
            ("lr", Some("btLr")),
            ("rlV", Some("tbRlV")),
            ("lrTb", None),
            ("tb", None),
            ("sideways", None),
        ] {
            let t = parse_tbl(&format!(
                r#"<w:tblPr/>
                   <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                   <w:tr><w:tc><w:tcPr><w:textDirection w:val="{authored}"/></w:tcPr><w:p/></w:tc></w:tr>"#
            ));
            assert_eq!(
                t.rows[0].cells[0].text_direction.as_deref(),
                expected,
                "{authored}"
            );
        }
    }

    // ECMA-376 §17.4.21 hideMark is CT_OnOff: present means on unless its
    // w:val turns it off.
    #[test]
    fn cell_hide_mark_reads_on_off() {
        for (tc_pr, expected) in [
            ("", false),
            ("<w:hideMark/>", true),
            (r#"<w:hideMark w:val="true"/>"#, true),
            (r#"<w:hideMark w:val="0"/>"#, false),
            (r#"<w:hideMark w:val="false"/>"#, false),
        ] {
            let t = parse_tbl(&format!(
                r#"<w:tblPr/>
                   <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                   <w:tr><w:tc><w:tcPr>{tc_pr}</w:tcPr><w:p/></w:tc></w:tr>"#
            ));
            assert_eq!(t.rows[0].cells[0].hide_mark, expected, "{tc_pr}");
        }
    }

    // ===== §17.4.42 tblCellMar inheritance =====

    fn parse_tbl_with_styles(body: &str, styles_xml: &str) -> DocTable {
        let xml = format!(r#"<w:tbl xmlns:w="{ns}">{body}</w:tbl>"#, ns = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse(styles_xml);
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        parse_table(
            doc.root_element(),
            &style_map,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            DepthGuard::root(),
            TablePositioningContext::Normal,
            LogicalTableSequenceContext::standalone(doc.root_element()),
        )
    }

    #[test]
    fn table_row_on_off_pagination_properties_honor_all_ct_on_off_tokens() {
        let table = parse_tbl(
            r#"
            <w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr><w:tc><w:p/></w:tc></w:tr>
            <w:tr><w:trPr><w:tblHeader w:val="true"/><w:cantSplit w:val="1"/></w:trPr><w:tc><w:p/></w:tc></w:tr>
            <w:tr><w:trPr><w:tblHeader w:val="false"/><w:cantSplit w:val="0"/></w:trPr><w:tc><w:p/></w:tc></w:tr>
            <w:tr><w:trPr><w:tblHeader w:val="off"/><w:cantSplit w:val="off"/></w:trPr><w:tc><w:p/></w:tc></w:tr>
            "#,
        );

        let pagination = table
            .rows
            .iter()
            .map(|row| (row.is_header, row.cant_split))
            .collect::<Vec<_>>();
        assert_eq!(
            pagination,
            vec![(true, true), (true, true), (false, false), (false, false)]
        );
    }

    #[test]
    fn table_row_pagination_properties_cascade_from_style_to_direct_tr_pr() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="table" w:styleId="BaseRows">
                <w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>
              </w:style>
              <w:style w:type="table" w:styleId="DerivedRows">
                <w:basedOn w:val="BaseRows"/>
                <w:trPr><w:tblHeader w:val="0"/></w:trPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let table = parse_tbl_with_styles(
            r#"
            <w:tblPr><w:tblStyle w:val="DerivedRows"/></w:tblPr>
            <w:tr><w:tc><w:p/></w:tc></w:tr>
            <w:tr>
              <w:trPr><w:tblHeader/><w:cantSplit w:val="false"/></w:trPr>
              <w:tc><w:p/></w:tc>
            </w:tr>
            "#,
            &styles,
        );

        assert_eq!(
            table
                .rows
                .iter()
                .map(|row| (row.is_header, row.cant_split))
                .collect::<Vec<_>>(),
            vec![(false, true), (true, false)]
        );
    }

    #[test]
    fn conditional_table_style_row_properties_override_whole_table_row_properties() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="table" w:styleId="ConditionalRows">
                <w:trPr><w:tblHeader w:val="0"/><w:cantSplit w:val="0"/></w:trPr>
                <w:tblStylePr w:type="firstRow">
                  <w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>
                </w:tblStylePr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let table = parse_tbl_with_styles(
            r#"
            <w:tblPr>
              <w:tblStyle w:val="ConditionalRows"/>
              <w:tblLook w:firstRow="1"/>
            </w:tblPr>
            <w:tr><w:tc><w:p/></w:tc></w:tr>
            <w:tr><w:tc><w:p/></w:tc></w:tr>
            "#,
            &styles,
        );

        assert_eq!(
            table
                .rows
                .iter()
                .map(|row| (row.is_header, row.cant_split))
                .collect::<Vec<_>>(),
            vec![(true, true), (false, false)]
        );
    }

    #[test]
    fn table_layout_wire_retains_implicit_default_table_style_identity() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="table" w:default="1" w:styleId="DefaultTableStyle"/>
            </w:styles>"#,
            ns = W_NS
        );
        let table = parse_tbl_with_styles(r#"<w:tr><w:tc><w:p/></w:tc></w:tr>"#, &styles);
        let wire = serde_json::to_value(table).expect("serialize effective table style");
        assert_eq!(
            wire["__tableLayout"]["effectiveStyleId"],
            "DefaultTableStyle"
        );
    }

    #[test]
    fn table_layout_wire_retains_based_on_and_conditional_style_spacing() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="table" w:styleId="BaseTable">
                <w:tblPr>
                  <w:tblCellSpacing w:w="60"/>
                  <w:tblCellMar><w:start w:w="100"/><w:end w:w="140"/></w:tblCellMar>
                </w:tblPr>
              </w:style>
              <w:style w:type="table" w:styleId="DerivedTable">
                <w:basedOn w:val="BaseTable"/>
                <w:tblStylePr w:type="firstRow">
                  <w:tblPr>
                    <w:tblCellSpacing w:w="20"/>
                    <w:tblCellMar><w:end w:w="40"/></w:tblCellMar>
                  </w:tblPr>
                </w:tblStylePr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let table = parse_tbl_with_styles(
            r#"<w:tblPr>
                 <w:tblStyle w:val="DerivedTable"/>
                 <w:tblLook w:firstRow="1"/>
               </w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            &styles,
        );
        let wire = serde_json::to_value(table).expect("serialize inherited style spacing");
        assert_eq!(
            wire["rows"][0]["__tableRowLayout"]["styleCellSpacing"],
            serde_json::json!({ "kind": null, "value": "20" })
        );
        assert_eq!(
            wire["rows"][1]["__tableRowLayout"]["styleCellSpacing"],
            serde_json::json!({ "kind": null, "value": "60" })
        );
        assert_eq!(
            wire["rows"][0]["__tableRowLayout"]["styleCellMargins"]["start"],
            serde_json::json!({ "kind": null, "value": "100" })
        );
        assert_eq!(
            wire["rows"][0]["__tableRowLayout"]["styleCellMargins"]["end"],
            serde_json::json!({ "kind": null, "value": "40" })
        );
        assert_eq!(
            wire["rows"][1]["__tableRowLayout"]["styleCellMargins"]["end"],
            serde_json::json!({ "kind": null, "value": "140" })
        );
    }

    #[test]
    fn table_layout_wire_retains_default_style_logical_margins_and_spacing() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="table" w:default="1" w:styleId="DefaultTable">
                <w:tblPr>
                  <w:tblCellSpacing w:w="40"/>
                  <w:tblCellMar>
                    <w:start w:w="120"/><w:end w:w="140"/>
                  </w:tblCellMar>
                </w:tblPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let table = parse_tbl_with_styles(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            &styles,
        );
        let wire = serde_json::to_value(table).expect("serialize default style table facts");
        assert_eq!(
            wire["rows"][0]["__tableRowLayout"]["styleCellMargins"]["start"],
            serde_json::json!({ "kind": null, "value": "120" })
        );
        assert_eq!(
            wire["rows"][0]["__tableRowLayout"]["styleCellMargins"]["end"],
            serde_json::json!({ "kind": null, "value": "140" })
        );
        assert_eq!(
            wire["rows"][0]["__tableRowLayout"]["styleCellSpacing"],
            serde_json::json!({ "kind": null, "value": "40" })
        );
    }

    /// A table whose `<w:tblPr>` carries no `<w:tblCellMar>` must inherit
    /// per-edge margins from the default table
    /// style `<w:style w:type="table" w:default="1">` (typically
    /// "TableNormal"). ECMA-376 §17.4.42 explicitly says an omitted
    /// `<w:tblCellMar>` inherits from the associated table style; §17.7.4
    /// makes a `default="1"` table style the implicit association when the
    /// table omits `<w:tblStyle>`. Word/Office honor this; the previous
    /// `unwrap_or(3.6)` magic constant ignored the inheritance entirely,
    /// shifting left/right by 1.8pt per edge.
    #[test]
    fn table_inherits_cell_margins_from_default_table_style() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="table" w:default="1" w:styleId="TableNormal">
                <w:tblPr>
                  <w:tblCellMar>
                    <w:top w:w="0" w:type="dxa"/>
                    <w:left w:w="108" w:type="dxa"/>
                    <w:bottom w:w="0" w:type="dxa"/>
                    <w:right w:w="108" w:type="dxa"/>
                  </w:tblCellMar>
                </w:tblPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        // The table itself omits `<w:tblCellMar>` and `<w:tblStyle>`.
        let t = parse_tbl_with_styles(
            r#"<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            &styles,
        );
        // 108 twips = 5.4 pt — TableNormal's left/right cell padding.
        assert_eq!(t.cell_margin_top, 0.0);
        assert_eq!(t.cell_margin_bottom, 0.0);
        assert_eq!(t.cell_margin_left, 5.4);
        assert_eq!(t.cell_margin_right, 5.4);
    }

    /// Regression guard: an inline `<w:tblCellMar>` still wins over the
    /// inherited style values (§17.4.42 explicit-overrides-default).
    #[test]
    fn inline_tbl_cell_mar_overrides_style_default() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="table" w:default="1" w:styleId="TableNormal">
                <w:tblPr>
                  <w:tblCellMar>
                    <w:left w:w="108" w:type="dxa"/>
                    <w:right w:w="108" w:type="dxa"/>
                  </w:tblCellMar>
                </w:tblPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        // Inline tblCellMar with ONLY left set (200 twips = 10pt). The other
        // edges should inherit from the style chain (right=5.4pt; top/bottom
        // unset on both → 0).
        let t = parse_tbl_with_styles(
            r#"<w:tblPr>
                 <w:tblCellMar><w:left w:w="200" w:type="dxa"/></w:tblCellMar>
               </w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            &styles,
        );
        assert_eq!(t.cell_margin_left, 10.0, "inline left wins");
        assert_eq!(t.cell_margin_right, 5.4, "right inherits TableNormal");
        assert_eq!(t.cell_margin_top, 0.0);
        assert_eq!(t.cell_margin_bottom, 0.0);
    }

    /// When no table style exists at all and the table omits
    /// `<w:tblCellMar>`, top/bottom are 0 (§17.4.5 / §17.4.75) and left/right
    /// resolve to 0 under word-table-unspecified-horizontal-cell-margin
    /// (§17.4.34 / §17.4.11 state 115 twips; Windows Word lays out 0).
    #[test]
    fn no_style_no_inline_resolves_horizontal_cell_margins_to_zero() {
        let t = parse_tbl_with_styles(
            r#"<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            "", // no styles
        );
        assert_eq!(t.cell_margin_top, 0.0);
        assert_eq!(t.cell_margin_bottom, 0.0);
        assert_eq!(t.cell_margin_left, 0.0);
        assert_eq!(t.cell_margin_right, 0.0);
        // An explicit left alone leaves the right edge at the same fallback.
        let t = parse_tbl_with_styles(
            r#"<w:tblPr><w:tblCellMar><w:left w:w="200" w:type="dxa"/></w:tblCellMar></w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            "",
        );
        assert_eq!(t.cell_margin_left, 10.0);
        assert_eq!(t.cell_margin_right, 0.0);
    }

    /// §17.4.28 + §17.7.6: a table that omits `<w:jc>` inherits its style's jc
    /// through basedOn, next to the style's tblInd; a direct jc wins.
    #[test]
    fn table_jc_inherits_from_table_style_hierarchy() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="table" w:default="1" w:styleId="TableNormal">
                <w:tblPr><w:tblInd w:w="0" w:type="dxa"/></w:tblPr>
              </w:style>
              <w:style w:type="table" w:styleId="Centered">
                <w:basedOn w:val="TableNormal"/>
                <w:tblPr><w:jc w:val="center"/><w:tblInd w:w="720" w:type="dxa"/></w:tblPr>
              </w:style>
              <w:style w:type="table" w:styleId="RightChild">
                <w:basedOn w:val="Centered"/>
                <w:tblPr><w:jc w:val="right"/></w:tblPr>
              </w:style>
              <w:style w:type="table" w:styleId="CenterChild">
                <w:basedOn w:val="Centered"/>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let table = |tbl_pr: &str| {
            parse_tbl_with_styles(
                &format!(
                    r#"<w:tblPr>{tbl_pr}</w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                       <w:tr><w:tc><w:p/></w:tc></w:tr>"#
                ),
                &styles,
            )
        };
        // §17.4.50: an inherited style indent keeps its provenance so layout
        // can drop it for each non-leading row; a direct tblInd is not marked.
        let centered = table(r#"<w:tblStyle w:val="CenterChild"/>"#);
        assert_eq!(
            (
                centered.jc.as_str(),
                centered.tbl_ind,
                centered.tbl_ind_inherited
            ),
            ("center", Some(36.0), true)
        );
        assert_eq!(
            {
                let t =
                    table(r#"<w:tblStyle w:val="CenterChild"/><w:tblInd w:w="100" w:type="dxa"/>"#);
                (t.tbl_ind, t.tbl_ind_inherited)
            },
            (Some(5.0), false)
        );
        assert_eq!(
            table(r#"<w:tblStyle w:val="Centered"/><w:jc w:val="left"/>"#).tbl_ind,
            Some(36.0)
        );
        assert_eq!(table(r#"<w:tblStyle w:val="RightChild"/>"#).jc, "right");
        assert_eq!(
            table(r#"<w:tblStyle w:val="Centered"/><w:jc w:val="left"/>"#).jc,
            "left"
        );
        assert_eq!(table("").jc, "left");
    }

    /// §17.4.50 + §17.7.6: a table that omits `<w:tblInd>` inherits the
    /// indentation of its table style (through basedOn, and from the implicit
    /// §17.7.4 default table style); a direct value wins.
    #[test]
    fn tbl_ind_inherits_from_table_style_hierarchy() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="table" w:default="1" w:styleId="TableNormal">
                <w:tblPr><w:tblInd w:w="0" w:type="dxa"/></w:tblPr>
              </w:style>
              <w:style w:type="table" w:styleId="Indented">
                <w:basedOn w:val="TableNormal"/>
                <w:tblPr><w:tblInd w:w="500" w:type="dxa"/></w:tblPr>
              </w:style>
              <w:style w:type="table" w:styleId="Child">
                <w:basedOn w:val="Indented"/>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let styles = styles.as_str();
        let body = |tbl_pr: &str| {
            format!(
                r#"<w:tblPr>{tbl_pr}</w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                   <w:tr><w:tc><w:p/></w:tc></w:tr>"#
            )
        };
        assert_eq!(parse_tbl_with_styles(&body(""), styles).tbl_ind, Some(0.0));
        assert_eq!(
            parse_tbl_with_styles(&body(r#"<w:tblStyle w:val="Child"/>"#), styles).tbl_ind,
            Some(25.0)
        );
        assert_eq!(
            parse_tbl_with_styles(
                &body(r#"<w:tblStyle w:val="Indented"/><w:tblInd w:w="-300" w:type="dxa"/>"#),
                styles
            )
            .tbl_ind,
            Some(-15.0)
        );
        assert_eq!(parse_tbl_with_styles(&body(""), "").tbl_ind, None);
        // §17.18.90 nil and a §17.4.87 omitted w:w are zero lengths that
        // block the inherited style indent; pct/auto are ignored (§17.4.50).
        for direct in [
            r#"<w:tblInd w:w="720" w:type="nil"/>"#,
            r#"<w:tblInd w:type="dxa"/>"#,
            r#"<w:tblInd/>"#,
        ] {
            let tbl_pr = format!(r#"<w:tblStyle w:val="Indented"/>{direct}"#);
            assert_eq!(
                parse_tbl_with_styles(&body(&tbl_pr), styles).tbl_ind,
                Some(0.0),
                "{direct}"
            );
        }
        assert_eq!(
            parse_tbl_with_styles(
                &body(r#"<w:tblStyle w:val="Indented"/><w:tblInd w:w="500" w:type="pct"/>"#),
                styles
            )
            .tbl_ind,
            Some(25.0)
        );
        // A percentage w:w overrides the declared type (§17.4.87) and is
        // ignored for tblInd, whatever w:type says.
        for direct in [
            r#"<w:tblInd w:w="25%" w:type="dxa"/>"#,
            r#"<w:tblInd w:w="25%" w:type="nil"/>"#,
            r#"<w:tblInd w:w="25%"/>"#,
        ] {
            let tbl_pr = format!(r#"<w:tblStyle w:val="Indented"/>{direct}"#);
            assert_eq!(
                parse_tbl_with_styles(&body(&tbl_pr), styles).tbl_ind,
                Some(25.0),
                "{direct}"
            );
        }
        let pct_child = styles.replace(
            r#"<w:basedOn w:val="Indented"/>"#,
            r#"<w:basedOn w:val="Indented"/><w:tblPr><w:tblInd w:w="25%" w:type="dxa"/></w:tblPr>"#,
        );
        assert_eq!(
            parse_tbl_with_styles(&body(r#"<w:tblStyle w:val="Child"/>"#), &pct_child).tbl_ind,
            Some(25.0)
        );
        // A derived style's w:w-less or nil tblInd clears the base indent.
        for child in [r#"<w:tblInd w:type="dxa"/>"#, r#"<w:tblInd w:type="nil"/>"#] {
            let xml = styles.replace(
                r#"<w:basedOn w:val="Indented"/>"#,
                &format!(r#"<w:basedOn w:val="Indented"/><w:tblPr>{child}</w:tblPr>"#),
            );
            assert_eq!(
                parse_tbl_with_styles(&body(r#"<w:tblStyle w:val="Child"/>"#), &xml).tbl_ind,
                Some(0.0),
                "{child}"
            );
        }
    }
}

#[cfg(test)]
mod conditional_format_tests {
    use super::*;

    // ---- Table conditional formatting: ST_Cnf bit decode (§14.11.9) ----

    // ECMA-376 Part 4 §14.11.9: the spec's own example `101000000100` denotes
    // {firstRow, firstColumn, NW Cell}. This pins char1=leftmost=firstRow and the
    // corner bit positions (9=neCell, 10=nwCell, 11=seCell, 12=swCell, 1-based).
    #[test]
    fn cnf_decode_matches_spec_example() {
        // "101000000100": pos1 firstRow, pos3 firstColumn, pos10 nwCell.
        let conds = cnf_to_conds("101000000100");
        assert!(conds.contains(&"firstRow"));
        assert!(conds.contains(&"firstCol"));
        assert!(conds.contains(&"nwCell"));
        // No other conditions leaked in.
        assert_eq!(conds.len(), 3);
    }

    #[test]
    fn cnf_decode_individual_bits() {
        assert_eq!(cnf_to_conds("100000000000"), vec!["firstRow"]);
        assert_eq!(cnf_to_conds("010000000000"), vec!["lastRow"]);
        assert_eq!(cnf_to_conds("001000000000"), vec!["firstCol"]);
        assert_eq!(cnf_to_conds("000100000000"), vec!["lastCol"]);
        assert_eq!(cnf_to_conds("000010000000"), vec!["band1Vert"]);
        assert_eq!(cnf_to_conds("000001000000"), vec!["band2Vert"]);
        assert_eq!(cnf_to_conds("000000100000"), vec!["band1Horz"]);
        assert_eq!(cnf_to_conds("000000010000"), vec!["band2Horz"]);
        assert_eq!(cnf_to_conds("000000001000"), vec!["neCell"]);
        assert_eq!(cnf_to_conds("000000000100"), vec!["nwCell"]);
        assert_eq!(cnf_to_conds("000000000010"), vec!["seCell"]);
        assert_eq!(cnf_to_conds("000000000001"), vec!["swCell"]);
        assert!(cnf_to_conds("000000000000").is_empty());
    }

    // Keys come back in §17.7.6 precedence order (low→high): bands < firstRow/
    // lastRow < firstCol/lastCol < corners.
    #[test]
    fn cnf_decode_precedence_order() {
        // firstRow + firstCol + band1Horz + band1Vert + nwCell all set.
        let conds = cnf_to_conds("101010100100");
        // band* before firstRow/firstCol before nwCell.
        let idx = |k: &str| conds.iter().position(|x| *x == k).unwrap();
        assert!(idx("band1Vert") < idx("firstRow"));
        assert!(idx("band1Horz") < idx("firstRow"));
        assert!(idx("firstRow") < idx("nwCell"));
        assert!(idx("firstCol") < idx("nwCell"));
    }

    // ---- Table conditional formatting: cell-level threading (§17.7.6) ----

    // A Calendar 3-like table style: whole-table gray run color; firstRow/
    // firstCol/lastCol conditional run color blue (365F91).
    fn calendar_like_styles() -> StyleMap {
        StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                    <w:pPr/><w:rPr/>
                </w:style>
                <w:style w:type="table" w:styleId="Cal3">
                    <w:rPr><w:color w:val="7F7F7F"/></w:rPr>
                    <w:tblStylePr w:type="firstRow">
                        <w:rPr><w:color w:val="365F91"/></w:rPr>
                    </w:tblStylePr>
                    <w:tblStylePr w:type="firstCol">
                        <w:rPr><w:color w:val="365F91"/></w:rPr>
                    </w:tblStylePr>
                    <w:tblStylePr w:type="lastCol">
                        <w:rPr><w:color w:val="365F91"/></w:rPr>
                    </w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ))
    }

    fn parse_tbl_styled(body: &str, styles: &StyleMap) -> DocTable {
        let xml = format!(r#"<w:tbl xmlns:w="{ns}">{body}</w:tbl>"#, ns = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        parse_table(
            doc.root_element(),
            styles,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            DepthGuard::root(),
            TablePositioningContext::Normal,
            LogicalTableSequenceContext::standalone(doc.root_element()),
        )
    }

    #[test]
    fn table_kern_threshold_reaches_content_and_mark_with_direct_override() {
        // ECMA-376 §17.7.6 table formatting feeds the same resolved rPr facts.
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{W_NS}">
          <w:style w:type="table" w:styleId="Kern"><w:rPr><w:kern w:val="24"/></w:rPr></w:style>
        </w:styles>"#
        ));
        let table = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="Kern"/></w:tblPr>
          <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>
          <w:p><w:r><w:t>AV</w:t></w:r><w:r><w:rPr><w:kern w:val="0"/></w:rPr><w:t>To</w:t></w:r></w:p>
          </w:tc></w:tr>"#,
            &styles,
        );
        let CellElement::Paragraph(p) = &table.rows[0].cells[0].content[0] else {
            panic!("paragraph")
        };
        let DocRun::Text(first) = &p.runs[0] else {
            panic!("text")
        };
        let DocRun::Text(second) = &p.runs[1] else {
            panic!("text")
        };
        assert_eq!(first.kerning, Some(12.0));
        assert_eq!(second.kerning, Some(0.0));
        assert_eq!(
            p.paragraph_mark_font_facts.as_ref().unwrap().kerning,
            Some(12.0)
        );
    }

    fn cell_text_color(cell: &DocTableCell) -> Option<String> {
        cell.content.iter().find_map(|el| match el {
            CellElement::Paragraph(p) => p.runs.iter().find_map(|r| match r {
                DocRun::Text(t) => Some(t.color.clone()),
                _ => None,
            }),
            _ => None,
        })?
    }

    fn cell_text_bold(cell: &DocTableCell) -> Option<bool> {
        cell.content.iter().find_map(|el| match el {
            CellElement::Paragraph(p) => p.runs.iter().find_map(|r| match r {
                DocRun::Text(t) => Some(t.bold),
                _ => None,
            }),
            _ => None,
        })
    }

    // ------------------------------------------------------------------
    // ECMA-376 Part 1 §17.4.37 parser-owned logical-table membership.
    // ------------------------------------------------------------------

    fn logical_sequence_styles() -> StyleMap {
        StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
                <w:style w:type="table" w:default="1" w:styleId="Sequence">
                    <w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="AA0000"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="lastRow"><w:rPr><w:color w:val="0000BB"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="band1Horz"><w:rPr><w:color w:val="11AA11"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="band2Horz"><w:rPr><w:color w:val="BB22BB"/></w:rPr></w:tblStylePr>
                </w:style>
                <w:style w:type="table" w:styleId="Other">
                    <w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="AA0000"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="lastRow"><w:rPr><w:color w:val="0000BB"/></w:rPr></w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ))
    }

    fn parse_body_tables(body: &str, styles: &StyleMap) -> Vec<DocTable> {
        let xml = format!(r#"<w:body xmlns:w="{ns}">{body}</w:body>"#, ns = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut num_map = NumberingMap::default();
        parse_body_elements(
            doc.root_element(),
            styles,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .into_iter()
        .filter_map(|element| match element {
            BodyElement::Table(table) => Some(*table),
            _ => None,
        })
        .collect()
    }

    fn one_row_table(tbl_pr: &str, text: &str) -> String {
        format!(
            r#"<w:tbl><w:tblPr>{tbl_pr}</w:tblPr><w:tr><w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#
        )
    }

    fn first_cell_color(table: &DocTable) -> Option<String> {
        cell_text_color(&table.rows[0].cells[0])
    }

    #[test]
    fn adjacent_ordinary_tables_share_logical_outer_rows_with_effective_default_style() {
        // §17.4.37 treats adjacent ordinary-flow tables with the same effective
        // table style as one logical table. The style is deliberately implicit
        // here: both source tables inherit the default table style, so lexical
        // w:tblStyle equality is not sufficient.
        let look = r#"<w:tblLook w:firstRow="1" w:lastRow="1" w:noHBand="1"/>"#;
        let tables = parse_body_tables(
            &format!(
                "{}{}",
                one_row_table(look, "first"),
                one_row_table(&format!(r#"<w:tblStyle w:val="Sequence"/>{look}"#), "last")
            ),
            &logical_sequence_styles(),
        );

        assert_eq!(tables.len(), 2, "authored table identities are preserved");
        assert_eq!(first_cell_color(&tables[0]).as_deref(), Some("aa0000"));
        assert_eq!(first_cell_color(&tables[1]).as_deref(), Some("0000bb"));
        let first = serde_json::to_value(&tables[0].table_layout).unwrap();
        let second = serde_json::to_value(&tables[1].table_layout).unwrap();
        assert_eq!(first["logicalSequenceId"], second["logicalSequenceId"]);
        assert!(first["logicalSequenceId"]
            .as_str()
            .is_some_and(|id| !id.is_empty()));
        assert_eq!(first["logicalRowOffset"], 0);
        assert_eq!(second["logicalRowOffset"], 1);
        assert_eq!(first["logicalTotalRows"], 2);
        assert_eq!(second["logicalTotalRows"], 2);
    }

    #[test]
    fn unresolved_or_non_table_style_is_not_an_effective_grouping_identity() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:styleId="WrongType"/>
                <w:style w:type="table" w:default="1" w:styleId="DefaultTable"/>
            </w:styles>"#,
            ns = W_NS,
        ));
        for style_id in ["Missing", "WrongType"] {
            let tables = parse_body_tables(
                &format!(
                    "{}{}",
                    one_row_table(&format!(r#"<w:tblStyle w:val="{style_id}"/>"#), "a"),
                    one_row_table(&format!(r#"<w:tblStyle w:val="{style_id}"/>"#), "b"),
                ),
                &styles,
            );
            assert_eq!(tables.len(), 2);
            for table in tables {
                assert_eq!(
                    table.table_layout.effective_style_id, None,
                    "§17.4.62 requires the referenced style to exist as a table style",
                );
            }
        }
    }

    #[test]
    fn adjacent_ordinary_tables_continue_horizontal_row_banding() {
        let look = r#"<w:tblLook w:firstRow="0" w:lastRow="0"/>"#;
        let tables = parse_body_tables(
            &format!(
                "{}{}",
                one_row_table(look, "band one"),
                one_row_table(look, "band two")
            ),
            &logical_sequence_styles(),
        );

        assert_eq!(first_cell_color(&tables[0]).as_deref(), Some("11aa11"));
        assert_eq!(first_cell_color(&tables[1]).as_deref(), Some("bb22bb"));
    }

    #[test]
    fn paragraph_different_style_and_effective_float_break_logical_table_sequences() {
        let look = r#"<w:tblLook w:firstRow="1" w:lastRow="1" w:noHBand="1"/>"#;
        let cases = [
            format!(
                "{}<w:p/>{}",
                one_row_table(look, "before paragraph"),
                one_row_table(look, "after paragraph")
            ),
            format!(
                "{}{}",
                one_row_table(look, "default style"),
                one_row_table(
                    &format!(r#"<w:tblStyle w:val="Other"/>{look}"#),
                    "other style"
                )
            ),
            format!(
                "{}{}",
                one_row_table(look, "ordinary"),
                one_row_table(
                    &format!(r#"<w:tblpPr w:tblpX="1"/>{look}"#),
                    "effective float"
                )
            ),
        ];

        for body in cases {
            let tables = parse_body_tables(&body, &logical_sequence_styles());
            assert_eq!(first_cell_color(&tables[0]).as_deref(), Some("0000bb"));
            assert_eq!(first_cell_color(&tables[1]).as_deref(), Some("0000bb"));
            assert_ne!(
                tables[0].table_layout.logical_sequence_id,
                tables[1].table_layout.logical_sequence_id,
                "parser-owned membership must retain each §17.4.37 barrier",
            );
        }
    }

    #[test]
    fn ignored_tblppr_remains_ordinary_for_logical_table_sequence() {
        // [MS-OI29500] 2.1.162(b-c): this authored positioning payload is
        // ignored by Word after defaults are resolved. It therefore does not
        // break the §17.4.37 ordinary-flow sequence merely because tblpPr is
        // present lexically.
        let look = r#"<w:tblLook w:firstRow="1" w:lastRow="1" w:noHBand="1"/>"#;
        let tables = parse_body_tables(
            &format!(
                "{}{}",
                one_row_table(look, "first"),
                one_row_table(
                    &format!(
                        r#"<w:tblpPr w:tblpX="0" w:tblpY="0" w:horzAnchor="text" w:vertAnchor="margin"/>{look}"#
                    ),
                    "last"
                )
            ),
            &logical_sequence_styles(),
        );

        assert_eq!(first_cell_color(&tables[0]).as_deref(), Some("aa0000"));
        assert_eq!(first_cell_color(&tables[1]).as_deref(), Some("0000bb"));
        assert_eq!(
            tables[0].table_layout.logical_sequence_id,
            tables[1].table_layout.logical_sequence_id,
        );
    }

    #[test]
    fn non_paragraph_range_markup_does_not_intervene_in_logical_table_sequence() {
        // §17.4.37 says specifically that an intervening p separates tables;
        // range markup between two block elements is not a paragraph and must
        // not change their logical row ordinals.
        let look = r#"<w:tblLook w:firstRow="1" w:lastRow="1" w:noHBand="1"/>"#;
        let tables = parse_body_tables(
            &format!(
                r#"{}<w:bookmarkStart w:id="0" w:name="between"/>{}"#,
                one_row_table(look, "first"),
                one_row_table(look, "last")
            ),
            &logical_sequence_styles(),
        );

        assert_eq!(first_cell_color(&tables[0]).as_deref(), Some("aa0000"));
        assert_eq!(first_cell_color(&tables[1]).as_deref(), Some("0000bb"));
    }

    #[test]
    fn adjacent_nested_tables_share_logical_outer_rows() {
        let look = r#"<w:tblLook w:firstRow="1" w:lastRow="1" w:noHBand="1"/>"#;
        let outer = parse_tbl_styled(
            &format!(
                r#"<w:tr><w:tc>{}{}</w:tc></w:tr>"#,
                one_row_table(look, "nested first"),
                one_row_table(look, "nested last")
            ),
            &logical_sequence_styles(),
        );
        let nested: Vec<&DocTable> = outer.rows[0].cells[0]
            .content
            .iter()
            .filter_map(|element| match element {
                CellElement::Table(table) => Some(table.as_ref()),
                _ => None,
            })
            .collect();

        assert_eq!(
            nested.len(),
            2,
            "authored nested table identities remain distinct"
        );
        assert_eq!(first_cell_color(nested[0]).as_deref(), Some("aa0000"));
        assert_eq!(first_cell_color(nested[1]).as_deref(), Some("0000bb"));
        let first = serde_json::to_value(&nested[0].table_layout).unwrap();
        let second = serde_json::to_value(&nested[1].table_layout).unwrap();
        assert_eq!(first["logicalSequenceId"], second["logicalSequenceId"]);
        assert_eq!(first["logicalRowOffset"], 0);
        assert_eq!(second["logicalRowOffset"], 1);
        assert_eq!(first["logicalTotalRows"], 2);
        assert_eq!(second["logicalTotalRows"], 2);
    }

    // CT_Tbl allows a table with no w:tr (EG_ContentRowContent is
    // minOccurs="0"); an empty row wrapper flattens to none. Such a table has
    // nothing to lay out, so it leaves no model block in any story and no
    // §17.4.37 sequence member: its neighbours parse exactly as if adjacent.
    const ZERO_ROW_TABLES: [&str; 3] = [
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid></w:tbl>"#,
        r#"<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:tblpY="20"/></w:tblPr></w:tbl>"#,
        r#"<w:tbl><w:tblPr/><w:sdt><w:sdtContent/></w:sdt><w:bookmarkStart w:id="0" w:name="b"/><w:bookmarkEnd w:id="0"/></w:tbl>"#,
    ];

    #[test]
    fn zero_row_tables_leave_no_body_block_or_sequence_barrier() {
        let look = r#"<w:tblLook w:firstRow="1" w:lastRow="1" w:noHBand="1"/>"#;
        for zero_row in ZERO_ROW_TABLES {
            let xml = format!(
                r#"<w:body xmlns:w="{ns}"><w:p/>{zero_row}{}{zero_row}{}{zero_row}<w:p/></w:body>"#,
                one_row_table(look, "first"),
                one_row_table(look, "last"),
                ns = W_NS,
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let mut num_map = NumberingMap::default();
            let elements = parse_body_elements(
                doc.root_element(),
                &logical_sequence_styles(),
                &mut num_map,
                &HashMap::new(),
                &ChartMap::default(),
                &HashMap::new(),
                &ThemeColors::default(),
                &HashMap::new(),
            );
            let kinds: Vec<&str> = elements
                .iter()
                .map(|element| match element {
                    BodyElement::Paragraph(_) => "p",
                    BodyElement::Table(_) => "tbl",
                    _ => "other",
                })
                .collect();
            assert_eq!(kinds, ["p", "tbl", "tbl", "p"], "{zero_row}");
            let tables: Vec<&DocTable> = elements
                .iter()
                .filter_map(|element| match element {
                    BodyElement::Table(table) => Some(table.as_ref()),
                    _ => None,
                })
                .collect();
            assert_eq!(first_cell_color(tables[0]).as_deref(), Some("aa0000"));
            assert_eq!(first_cell_color(tables[1]).as_deref(), Some("0000bb"));
            let first = serde_json::to_value(&tables[0].table_layout).unwrap();
            let second = serde_json::to_value(&tables[1].table_layout).unwrap();
            assert_eq!(first["logicalSequenceId"], second["logicalSequenceId"]);
            assert_eq!(second["logicalRowOffset"], 1);
            assert_eq!(second["logicalTotalRows"], 2);
        }
    }

    #[test]
    fn zero_row_tables_never_end_a_cover_pages_block() {
        let cover = |content: &str| {
            format!(
                r#"<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
            )
        };
        for zero_row in ZERO_ROW_TABLES {
            for (body, expected) in [
                (format!("{}<w:p/>", cover(zero_row)), vec!["p"]),
                (
                    format!("{}<w:p/>", cover(&format!("<w:p/>{zero_row}"))),
                    vec!["p", "pageBreak", "p"],
                ),
            ] {
                let xml = format!(r#"<w:body xmlns:w="{ns}">{body}</w:body>"#, ns = W_NS);
                let doc = roxmltree::Document::parse(&xml).unwrap();
                let mut num_map = NumberingMap::default();
                let kinds: Vec<&str> = parse_body_elements(
                    doc.root_element(),
                    &logical_sequence_styles(),
                    &mut num_map,
                    &HashMap::new(),
                    &ChartMap::default(),
                    &HashMap::new(),
                    &ThemeColors::default(),
                    &HashMap::new(),
                )
                .iter()
                .map(|element| match element {
                    BodyElement::Paragraph(_) => "p",
                    BodyElement::PageBreak { .. } => "pageBreak",
                    _ => "other",
                })
                .collect();
                assert_eq!(kinds, expected, "{body}");
            }
        }
    }

    #[test]
    fn zero_row_tables_leave_no_cell_or_text_box_block() {
        for zero_row in ZERO_ROW_TABLES {
            let outer = parse_tbl_styled(
                &format!(r#"<w:tr><w:tc><w:p/>{zero_row}<w:p/></w:tc></w:tr>"#),
                &logical_sequence_styles(),
            );
            let cell = &outer.rows[0].cells[0].content;
            assert_eq!(cell.len(), 2, "{zero_row}");
            assert!(cell
                .iter()
                .all(|element| matches!(element, CellElement::Paragraph(_))));

            let xml = format!(
                r#"<w:txbxContent xmlns:w="{ns}"><w:p/>{zero_row}<w:p/></w:txbxContent>"#,
                ns = W_NS,
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let mut num_map = NumberingMap::default();
            let (wire, _) = parse_text_box_content(
                doc.root_element(),
                &logical_sequence_styles(),
                &mut num_map,
                &HashMap::new(),
                &ChartMap::default(),
                &HashMap::new(),
                &ThemeColors::default(),
                DepthGuard::root(),
            );
            assert_eq!(wire.len(), 2, "{zero_row}");
            assert!(wire
                .iter()
                .all(|block| matches!(block, TextBoxBlockWire::Body(BodyElement::Paragraph(_)))));
        }
    }

    #[test]
    fn absent_effective_style_identity_does_not_form_a_logical_table_sequence() {
        let body = format!(
            r#"<w:body xmlns:w="{ns}">{}{}</w:body>"#,
            one_row_table("", "first"),
            one_row_table("", "second"),
            ns = W_NS
        );
        let doc = roxmltree::Document::parse(&body).unwrap();
        let children = body_children_with_cover_breaks(doc.root_element());
        let contexts = logical_table_sequence_contexts(
            &children,
            &StyleMap::parse(""),
            TablePositioningContext::Normal,
        );

        for (table, _) in children {
            let context = contexts.get(&table.id()).expect("table context");
            assert_eq!(*context, LogicalTableSequenceContext::standalone(table));
        }
    }

    #[test]
    fn body_level_sect_pr_breaks_logical_table_sequence() {
        // §17.6.1: a section boundary between two tables prevents them from
        // becoming one §17.4.37 logical table even when style and flow match.
        let look = r#"<w:tblLook w:firstRow="1" w:lastRow="1" w:noHBand="1"/>"#;
        let tables = parse_body_tables(
            &format!(
                r#"{}<w:sectPr><w:type w:val="continuous"/></w:sectPr>{}"#,
                one_row_table(look, "before section"),
                one_row_table(look, "after section")
            ),
            &logical_sequence_styles(),
        );

        assert_eq!(tables.len(), 2);
        assert_ne!(
            tables[0].table_layout.logical_sequence_id,
            tables[1].table_layout.logical_sequence_id,
        );
    }

    #[test]
    fn direct_cell_percentage_shading_blends_like_run_shading() {
        let tables = parse_body_tables(
            r#"<w:tbl><w:tblPr/><w:tr>
                <w:tc><w:tcPr><w:shd w:val="pct15" w:color="auto" w:fill="FFFFFF"/></w:tcPr><w:p/></w:tc>
                <w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="DDDDDD"/></w:tcPr><w:p/></w:tc>
                <w:tc><w:tcPr><w:shd w:val="horzStripe" w:color="FF0000" w:fill="00FF00"/></w:tcPr><w:p/></w:tc>
            </w:tr></w:tbl>"#,
            &phase_styles(),
        );
        let cells = &tables[0].rows[0].cells;
        assert_eq!(cells[0].background.as_deref(), Some("d9d9d9"));
        assert_eq!(cells[1].background.as_deref(), Some("dddddd"));
        // Non-percentage patterns keep the fill-only projection.
        assert_eq!(cells[2].background.as_deref(), Some("00ff00"));
    }

    fn body_paragraphs(body: &str, styles: &StyleMap) -> Vec<DocParagraph> {
        let xml = format!(r#"<w:body xmlns:w="{ns}">{body}</w:body>"#, ns = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut num_map = NumberingMap::default();
        parse_body_elements(
            doc.root_element(),
            styles,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .into_iter()
        .filter_map(|element| match element {
            BodyElement::Paragraph(paragraph) => Some(*paragraph),
            _ => None,
        })
        .collect()
    }

    fn first_text_background(paragraph: &DocParagraph) -> Option<String> {
        paragraph.runs.iter().find_map(|run| match run {
            DocRun::Text(text) => Some(text.background.clone()),
            _ => None,
        })?
    }

    const AUTO_PCT50: &str = r#"<w:shd w:val="pct50" w:color="auto" w:fill="auto"/>"#;

    #[test]
    fn auto_fill_pattern_paints_only_on_the_measured_surface() {
        // docx-037 B/F: Word paints a pattern over w:fill="auto" on a body
        // run or paragraph with nothing shaded beneath it.
        let paragraphs = body_paragraphs(
            &format!(
                r#"<w:p><w:r><w:rPr>{AUTO_PCT50}</w:rPr><w:t>run</w:t></w:r></w:p>
                <w:p><w:pPr><w:shd w:val="pct15" w:color="auto" w:fill="auto"/></w:pPr>
                    <w:r><w:rPr>{AUTO_PCT50}</w:rPr><w:t>over</w:t></w:r></w:p>
                <w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/></w:pPr>
                    <w:r><w:rPr>{AUTO_PCT50}</w:rPr><w:t>over</w:t></w:r></w:p>"#
            ),
            &phase_styles(),
        );
        assert_eq!(
            first_text_background(&paragraphs[0]).as_deref(),
            Some("7f7f7f")
        );
        assert_eq!(paragraphs[0].shading, None);
        assert_eq!(paragraphs[1].shading.as_deref(), Some("d9d9d9"));
        // A run over a shaded paragraph is not measured: unpainted as before.
        assert_eq!(first_text_background(&paragraphs[1]), None);
        assert_eq!(paragraphs[2].shading.as_deref(), Some("ffff00"));
        assert_eq!(first_text_background(&paragraphs[2]), None);
    }

    fn styles_with(doc_defaults: &str, styles: &str) -> StyleMap {
        StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}"><w:docDefaults>{doc_defaults}</w:docDefaults>
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>{styles}</w:styles>"#,
            ns = W_NS
        ))
    }

    #[test]
    fn auto_fill_pattern_stays_unpainted_outside_the_main_body() {
        // Headers, footers and notes (StoryFlow::Fixed) are unmeasured.
        let xml = format!(
            r#"<w:hdr xmlns:w="{ns}"><w:p><w:pPr>{AUTO_PCT50}</w:pPr>
                <w:r><w:rPr>{AUTO_PCT50}</w:rPr><w:t>h</w:t></w:r></w:p></w:hdr>"#,
            ns = W_NS
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut num_map = NumberingMap::default();
        let paragraph = parse_body_elements_in_story(
            doc.root_element(),
            &phase_styles(),
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
            TablePositioningContext::Normal,
            None,
            StoryFlow::Fixed {
                breaks_end_lines: true,
            },
        )
        .into_iter()
        .find_map(|element| match element {
            BodyElement::Paragraph(paragraph) => Some(*paragraph),
            _ => None,
        })
        .expect("header paragraph");
        assert_eq!(paragraph.shading, None);
        assert_eq!(first_text_background(&paragraph), None);
    }

    #[test]
    fn explicit_clear_shading_cancels_an_inherited_auto_fill_pattern() {
        let styles = styles_with(
            &format!(
                "<w:rPrDefault><w:rPr>{AUTO_PCT50}</w:rPr></w:rPrDefault>\
                 <w:pPrDefault><w:pPr>{AUTO_PCT50}</w:pPr></w:pPrDefault>"
            ),
            "",
        );
        let clear = r#"<w:shd w:val="clear" w:color="auto" w:fill="auto"/>"#;
        let paragraphs = body_paragraphs(
            &format!(
                r#"<w:p><w:pPr>{clear}</w:pPr><w:r><w:rPr>{clear}</w:rPr><w:t>x</w:t></w:r></w:p>
                <w:p><w:r><w:t>y</w:t></w:r></w:p>"#
            ),
            &styles,
        );
        assert_eq!(paragraphs[0].shading, None);
        assert_eq!(first_text_background(&paragraphs[0]), None);
        // Without the override the inherited composite paints the paragraph
        // (its run then sits over shading and stays unpainted).
        assert_eq!(paragraphs[1].shading.as_deref(), Some("7f7f7f"));
        assert_eq!(first_text_background(&paragraphs[1]), None);
    }

    #[test]
    fn folded_character_style_keeps_the_later_auto_fill_pattern() {
        let styles = styles_with(
            "",
            &format!(
                r#"<w:style w:type="character" w:styleId="Red"><w:rPr>
                    <w:shd w:val="clear" w:color="auto" w:fill="FF0000"/></w:rPr></w:style>
                <w:style w:type="character" w:styleId="Gray"><w:basedOn w:val="Red"/>
                    <w:rPr>{AUTO_PCT50}</w:rPr></w:style>"#
            ),
        );
        let paragraphs = body_paragraphs(
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="Gray"/></w:rPr><w:t>x</w:t></w:r></w:p>
            <w:p><w:r><w:rPr><w:rStyle w:val="Red"/></w:rPr><w:t>y</w:t></w:r></w:p>"#,
            &styles,
        );
        assert_eq!(
            first_text_background(&paragraphs[0]).as_deref(),
            Some("7f7f7f")
        );
        assert_eq!(
            first_text_background(&paragraphs[1]).as_deref(),
            Some("ff0000")
        );
    }

    #[test]
    fn folded_character_style_clear_cancels_a_paragraph_style_auto_fill_pattern() {
        let styles = styles_with(
            "",
            &format!(
                r#"<w:style w:type="paragraph" w:styleId="Pat"><w:rPr>{AUTO_PCT50}</w:rPr></w:style>
                <w:style w:type="character" w:styleId="Clr"><w:rPr>
                    <w:shd w:val="clear" w:color="auto" w:fill="auto"/></w:rPr></w:style>"#
            ),
        );
        let paragraphs = body_paragraphs(
            r#"<w:p><w:pPr><w:pStyle w:val="Pat"/></w:pPr>
                <w:r><w:rPr><w:rStyle w:val="Clr"/></w:rPr><w:t>x</w:t></w:r>
                <w:r><w:t>y</w:t></w:r></w:p>"#,
            &styles,
        );
        let backgrounds: Vec<_> = paragraphs[0]
            .runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some(text.background.clone()),
                _ => None,
            })
            .collect();
        assert_eq!(backgrounds, vec![None, Some("7f7f7f".to_string())]);
    }

    #[test]
    fn clear_over_a_character_style_composite_falls_back_to_the_fill_beneath() {
        let styles = styles_with(
            "",
            &format!(
                r#"<w:style w:type="paragraph" w:styleId="RedRuns"><w:rPr>
                    <w:shd w:val="clear" w:color="auto" w:fill="FF0000"/></w:rPr></w:style>
                <w:style w:type="character" w:styleId="Gray"><w:rPr>{AUTO_PCT50}</w:rPr></w:style>"#
            ),
        );
        let paragraphs = body_paragraphs(
            r#"<w:p><w:pPr><w:pStyle w:val="RedRuns"/></w:pPr><w:r><w:rPr><w:rStyle w:val="Gray"/>
                <w:shd w:val="clear" w:color="auto" w:fill="auto"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
            &styles,
        );
        assert_eq!(
            first_text_background(&paragraphs[0]).as_deref(),
            Some("ff0000")
        );
    }

    #[test]
    fn style_paragraph_mark_rpr_does_not_feed_the_auto_fill_pattern_to_content() {
        let styles = styles_with(
            "",
            &format!(
                r#"<w:style w:type="paragraph" w:styleId="MarkPat"><w:pPr><w:rPr>{AUTO_PCT50}</w:rPr></w:pPr></w:style>"#
            ),
        );
        let paragraphs = body_paragraphs(
            r#"<w:p><w:pPr><w:pStyle w:val="MarkPat"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
        );
        assert_eq!(first_text_background(&paragraphs[0]), None);
    }

    #[test]
    fn style_paragraph_mark_fill_replaces_an_inherited_auto_fill_pattern() {
        let styles = styles_with(
            "",
            &format!(
                r#"<w:style w:type="paragraph" w:styleId="Pat"><w:rPr>{AUTO_PCT50}</w:rPr></w:style>
                <w:style w:type="paragraph" w:styleId="RedMark"><w:basedOn w:val="Pat"/>
                    <w:pPr><w:rPr><w:shd w:val="clear" w:color="auto" w:fill="FF0000"/></w:rPr></w:pPr></w:style>"#
            ),
        );
        let paragraphs = body_paragraphs(
            r#"<w:p><w:pPr><w:pStyle w:val="RedMark"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
        );
        assert_eq!(
            first_text_background(&paragraphs[0]).as_deref(),
            Some("ff0000")
        );
    }

    #[test]
    fn auto_fill_pattern_needs_white_paper_under_the_body() {
        let bg = |xml: &str| {
            let xml = format!(r#"<w:background xmlns:w="{ns}" {xml}/>"#, ns = W_NS);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            (
                page_background_is_white_paper(true, Some(doc.root_element())),
                page_background_is_white_paper(false, Some(doc.root_element())),
            )
        };
        assert_eq!(bg(r#"w:color="FFFFFF""#), (true, true));
        assert_eq!(bg(r#"w:color="auto""#), (true, true));
        assert_eq!(bg(r#"w:color="FFFF99""#), (false, true));
        assert_eq!(
            bg(r#"w:color="FFFFFF" w:themeColor="accent1""#),
            (false, true)
        );
        assert!(page_background_is_white_paper(true, None));
        // A non-white page keeps the body's auto-fill patterns unpainted.
        let xml = format!(
            r#"<w:body xmlns:w="{ns}"><w:p><w:r><w:rPr>{AUTO_PCT50}</w:rPr><w:t>x</w:t></w:r></w:p></w:body>"#,
            ns = W_NS
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut num_map = NumberingMap::default();
        let paragraph = parse_body_elements_in_story(
            doc.root_element(),
            &phase_styles(),
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
            TablePositioningContext::Normal,
            None,
            StoryFlow::MainBody {
                split_pg_break_and_para_mark: false,
                lone_break_split_mark: false,
                white_paper: false,
            },
        )
        .into_iter()
        .find_map(|element| match element {
            BodyElement::Paragraph(paragraph) => Some(*paragraph),
            _ => None,
        })
        .expect("body paragraph");
        assert_eq!(first_text_background(&paragraph), None);
    }

    #[test]
    fn auto_fill_pattern_stays_unpainted_in_table_cells() {
        // Cells and table-style fills are not measured: a direct pct50/auto
        // cell keeps the conditional style fill, and cell runs and paragraphs
        // paint nothing for an auto-fill pattern, as before.
        let tables = parse_body_tables(
            &format!(
                r#"<w:tbl><w:tblPr><w:tblStyle w:val="Phase"/><w:tblLook w:firstRow="1"/></w:tblPr>
                <w:tr><w:tc><w:tcPr>{AUTO_PCT50}</w:tcPr><w:p/></w:tc></w:tr>
                <w:tr><w:tc><w:tcPr>{AUTO_PCT50}</w:tcPr>
                    <w:p><w:pPr>{AUTO_PCT50}</w:pPr><w:r><w:rPr>{AUTO_PCT50}</w:rPr><w:t>x</w:t></w:r></w:p>
                </w:tc></w:tr></w:tbl>"#
            ),
            &phase_styles(),
        );
        let rows = &tables[0].rows;
        assert_eq!(rows[0].cells[0].background.as_deref(), Some("ff0000"));
        let cell = &rows[1].cells[0];
        assert_eq!(cell.background, None);
        let paragraph = cell
            .content
            .iter()
            .find_map(|element| match element {
                CellElement::Paragraph(paragraph) => Some(paragraph),
                _ => None,
            })
            .expect("cell paragraph");
        assert_eq!(paragraph.shading, None);
        assert_eq!(first_text_background(paragraph), None);
    }

    fn phase_styles() -> StyleMap {
        StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
                <w:style w:type="table" w:default="1" w:styleId="Phase">
                    <w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr></w:tblStylePr>
                    <w:tblStylePr w:type="band1Horz"><w:rPr><w:color w:val="11AA11"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="band2Horz"><w:rPr><w:color w:val="BB22BB"/></w:rPr></w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ))
    }

    fn two_row_table(tbl_pr: &str) -> String {
        let tr = "<w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>".repeat(2);
        format!(r#"<w:tbl><w:tblPr>{tbl_pr}</w:tblPr>{tr}</w:tbl>"#)
    }

    fn row_color(table: &DocTable, row: usize) -> Option<String> {
        cell_text_color(&table.rows[row].cells[0])
    }

    #[test]
    fn horizontal_band_parity_origin_is_owned_by_the_logical_sequence_first_member() {
        // The first member activates a shaded firstRow, so the logical table's
        // horizontal-band parity origins after logical row 0. The second member
        // turns firstRow OFF via its own tblLook; that LOCAL flag must not
        // re-phase the shared banding. Logical rows 0(firstRow) 1 2 3 must band
        // 1,2,1 across the seam — not restart at the second member.
        let tables = parse_body_tables(
            &format!(
                "{}{}",
                two_row_table(r#"<w:tblLook w:firstRow="1" w:lastRow="0"/>"#),
                two_row_table(r#"<w:tblLook w:firstRow="0" w:lastRow="0"/>"#)
            ),
            &phase_styles(),
        );

        assert_eq!(tables.len(), 2);
        // logical row 1 (first member body row): band1.
        assert_eq!(row_color(&tables[0], 1).as_deref(), Some("11aa11"));
        // logical rows 2 and 3 (second member) continue the sequence's parity.
        assert_eq!(row_color(&tables[1], 0).as_deref(), Some("bb22bb"));
        assert_eq!(row_color(&tables[1], 1).as_deref(), Some("11aa11"));
    }

    // A cell carrying an explicit firstCol cnfStyle (`001000000000`) on its tcPr
    // inherits the firstCol conditional run color (blue), while a plain body cell
    // keeps the whole-table gray. This is the calibre sample-11 Calendar3 Sun
    // column case: Word writes the column condition on each cell, not via tblLook.
    // tblLook is `0480` (firstColumn|noVBand — NO firstRow, NO lastColumn) so the
    // sibling Mon cell has no column/row condition and the test isolates the
    // firstCol cell-cnfStyle path.
    #[test]
    fn cell_cnfstyle_firstcol_inherits_blue() {
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="Cal3"/>
                 <w:tblLook w:val="0480"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:tcPr><w:cnfStyle w:val="001000000000"/></w:tcPr>
                   <w:p><w:r><w:t>Sun</w:t></w:r></w:p></w:tc>
                 <w:tc><w:tcPr><w:cnfStyle w:val="000000000000"/></w:tcPr>
                   <w:p><w:r><w:t>Mon</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &calendar_like_styles(),
        );
        // Sun = firstCol → blue.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("365f91")
        );
        // Mon = no condition → whole-table gray.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[1]).as_deref(),
            Some("7f7f7f")
        );
    }

    // A style whose firstRow and firstCol conditions are VISUALLY DISTINCT and
    // on DIFFERENT properties, mirroring the sample-25 header structure:
    // firstRow paints a white run color (like a Word header band) while
    // firstCol contributes no run color of its own — only bold (like a plain
    // bold-only first-column emphasis in that sample). Sharing
    // `calendar_like_styles()` (firstRow == firstCol == `365F91`) would make
    // the two conditions indistinguishable in a merged cell — a test that only
    // exercises the firstCol branch would still read back the firstRow color
    // and pass whether or not the row scope was ever unioned in. Using a
    // distinct color for firstRow and no color (only bold) for firstCol makes
    // both assertions load-bearing: a merged color of "ffffff" can only have
    // come from the row scope threading through, and a merged bold of `true`
    // can only have come from the column scope surviving alongside it.
    // Reverting the union in `cell_cond` (treating the cell's own cnfStyle as
    // its complete, authoritative condition set) makes a cell that states only
    // one scope on its own tcPr silently drop the other scope's contribution
    // instead — a real, observable regression that the old fixture (identical
    // colors on both conditions) could not detect.
    fn calendar_like_styles_distinct_row_col() -> StyleMap {
        StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                    <w:pPr/><w:rPr/>
                </w:style>
                <w:style w:type="table" w:styleId="Cal3D">
                    <w:rPr><w:color w:val="7F7F7F"/></w:rPr>
                    <w:tblStylePr w:type="firstRow">
                        <w:rPr><w:color w:val="FFFFFF"/></w:rPr>
                    </w:tblStylePr>
                    <w:tblStylePr w:type="firstCol">
                        <w:rPr><w:b w:val="1"/></w:rPr>
                    </w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ))
    }

    // §17.4.7 / §17.4.8 UNION: a firstColumn cell whose ROW carries an explicit
    // firstRow cnfStyle inherits BOTH conditions. This is the sample-25 header
    // "Country" cell: the row's trPr states firstRow, the cell's tcPr states only
    // firstColumn, and Word paints the cell with the firstRow white run color
    // (the top-left corner = firstRow ∩ firstCol). Before the union fix the
    // cell's cnfStyle was treated as its complete condition set, dropping the row
    // scope's firstRow. `calendar_like_styles_distinct_row_col`'s firstCol layer
    // sets NO color (only bold), so the white color assigned below can only have
    // come from the row scope's firstRow layer — a cell that lost the row scope
    // would fall back to the whole-table gray (7F7F7F) instead.
    #[test]
    fn cell_firstcol_in_firstrow_row_inherits_row_scope() {
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="Cal3D"/>
                 <w:tblLook w:val="0580"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr>
                 <w:trPr><w:cnfStyle w:val="100000000000"/></w:trPr>
                 <w:tc><w:tcPr><w:cnfStyle w:val="001000000000"/></w:tcPr>
                   <w:p><w:r><w:t>Country</w:t></w:r></w:p></w:tc>
                 <w:tc>
                   <w:p><w:r><w:t>Production</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &calendar_like_styles_distinct_row_col(),
        );
        // "Country" = firstRow ∩ firstCol; firstCol's own layer sets no color, so
        // white can only be present if the row scope's firstRow was unioned in.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("ffffff"),
            "firstCol cell in a firstRow row still inherits firstRow's white run color"
        );
        // "Production" (no cell cnfStyle) inherits firstRow from the row scope.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[1]).as_deref(),
            Some("ffffff"),
            "cell with no cnfStyle inherits the row's firstRow"
        );
    }

    // §17.4.8 completeness: if a producer states the ROW-scope condition on the
    // CELL's own cnfStyle (as the spec's top-right corner example does — it lists
    // firstRow on the tcPr) instead of on trPr, and neither trPr/cnfStyle nor
    // tblLook carries firstRow, the cell must STILL inherit firstRow — WITHOUT
    // losing the column scope tblLook still derives for it. Here tblLook is
    // `0080` (firstColumn only — no firstRow) and the row has no cnfStyle, so the
    // firstRow color can only come from the cell's own `100000000000` bit, while
    // the firstColumn bold can only come from tblLook's geometry (col 0).
    //
    // This is the load-bearing regression check for the union: the pre-union
    // code treated a non-empty cell cnfStyle as the cell's COMPLETE condition
    // set, so a cell stating only `firstRow` on its own tcPr would resolve
    // ONLY `firstRow` and silently drop the tblLook-derived `firstCol` bold
    // that `col_conds(0)` would otherwise contribute. The union folds the
    // cell's own row-membership bit into the row scope while still layering
    // the column scope (own column bits ∪ tblLook geometry) on top, so both
    // firstRow's white color AND firstCol's bold survive together.
    #[test]
    fn cell_cnfstyle_stating_row_scope_inherits_firstrow() {
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="Cal3D"/>
                 <w:tblLook w:val="0080"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:tcPr><w:cnfStyle w:val="100000000000"/></w:tcPr>
                   <w:p><w:r><w:t>H</w:t></w:r></w:p></w:tc>
                 <w:tc><w:tcPr><w:cnfStyle w:val="000000000000"/></w:tcPr>
                   <w:p><w:r><w:t>Plain</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &calendar_like_styles_distinct_row_col(),
        );
        // The cell that states firstRow on its own cnfStyle inherits firstRow's
        // white run color.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("ffffff"),
            "cell-scope firstRow bit is honored"
        );
        // ...AND still picks up tblLook's firstColumn bold (col 0), which the
        // pre-union code dropped once the cell's own cnfStyle was treated as its
        // complete condition set.
        assert_eq!(
            cell_text_bold(&t.rows[0].cells[0]),
            Some(true),
            "tblLook-derived firstCol bold is unioned in alongside the cell-scope firstRow"
        );
        // The sibling states an all-zero cnfStyle and has no column/tblLook
        // condition (firstColumn applies to col 0 only), so it stays whole-table
        // gray and non-bold.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[1]).as_deref(),
            Some("7f7f7f"),
            "all-zero cell cnfStyle adds no condition"
        );
        assert_eq!(
            cell_text_bold(&t.rows[0].cells[1]),
            Some(false),
            "col 1 has no firstCol condition"
        );
    }

    // lastCol via explicit cell cnfStyle (`000100000000`) likewise gets blue.
    // tblLook `0500` (lastColumn|noVBand — NO firstRow, NO firstColumn) keeps the
    // sibling Fri cell gray so the test isolates the lastCol column condition.
    #[test]
    fn cell_cnfstyle_lastcol_inherits_blue() {
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="Cal3"/>
                 <w:tblLook w:val="0500"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:tcPr><w:cnfStyle w:val="000000000000"/></w:tcPr>
                   <w:p><w:r><w:t>Fri</w:t></w:r></w:p></w:tc>
                 <w:tc><w:tcPr><w:cnfStyle w:val="000100000000"/></w:tcPr>
                   <w:p><w:r><w:t>Sat</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &calendar_like_styles(),
        );
        assert_eq!(
            cell_text_color(&t.rows[0].cells[1]).as_deref(),
            Some("365f91")
        );
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("7f7f7f")
        );
    }

    // Without per-cell cnfStyle, tblLook firstColumn/lastColumn (legacy hex
    // 05A0 = firstRow|firstColumn|lastColumn|noVBand) drives the first/last grid
    // column to blue. This exercises the geometry-derived column conditions.
    #[test]
    fn tbllook_firstlast_column_geometry_blue() {
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="Cal3"/>
                 <w:tblLook w:val="05A0"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
               </w:tr>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>E</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>F</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &calendar_like_styles(),
        );
        // Row 1 (non-first row): firstCol D and lastCol F blue, middle E gray.
        assert_eq!(
            cell_text_color(&t.rows[1].cells[0]).as_deref(),
            Some("365f91"),
            "firstCol cell"
        );
        assert_eq!(
            cell_text_color(&t.rows[1].cells[2]).as_deref(),
            Some("365f91"),
            "lastCol cell"
        );
        assert_eq!(
            cell_text_color(&t.rows[1].cells[1]).as_deref(),
            Some("7f7f7f"),
            "middle cell gray"
        );
    }

    // The corner cells take the borders of their row before those of their
    // column (cell_cond), the other properties in the order of §17.7.6.
    #[test]
    fn corner_cell_borders_come_from_the_row() {
        let borders = |names: &[(&str, &str)]| {
            names
                .iter()
                .map(|(edge, style)| format!(r#"<w:{edge} w:val="{style}" w:sz="8"/>"#))
                .collect::<String>()
        };
        let condition = |kind: &str, edges: String, color: &str| {
            format!(
                r#"<w:tblStylePr w:type="{kind}"><w:rPr><w:color w:val="{color}"/></w:rPr>
                     <w:tcPr><w:tcBorders>{edges}</w:tcBorders></w:tcPr></w:tblStylePr>"#
            )
        };
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}"><w:style w:type="table" w:styleId="List">{}{}{}</w:style></w:styles>"#,
            condition(
                "firstRow",
                borders(&[("bottom", "single"), ("insideV", "nil")]),
                "111111"
            ),
            condition(
                "lastRow",
                borders(&[("top", "single"), ("right", "nil")]),
                "111111"
            ),
            condition(
                "firstCol",
                borders(&[("top", "nil"), ("right", "single")]),
                "222222"
            ),
            ns = W_NS
        ));
        let row = "<w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr>";
        let t = parse_tbl_styled(
            &format!(
                r#"<w:tblPr><w:tblStyle w:val="List"/><w:tblLook w:val="06E0"/></w:tblPr>
                   <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{}"#,
                row.repeat(3)
            ),
            &styles,
        );
        let style = |border: &Option<BorderSpec>| border.as_ref().map(|b| b.style.clone());
        let first = |r: usize| &t.rows[r].cells[0].borders;
        assert_eq!(style(&first(0).right).as_deref(), Some("nil"));
        assert_eq!(style(&first(0).bottom).as_deref(), Some("single"));
        assert_eq!(style(&first(1).right).as_deref(), Some("single"));
        // Only the end of the last row is cleared, not the rule after its
        // first cell (docx-179 B in Word).
        assert_eq!(style(&first(2).right).as_deref(), Some("single"));
        assert_eq!(style(&first(2).top).as_deref(), Some("single"));
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("222222")
        );
    }

    // Corner = firstRow ∩ firstCol: when the style defines an nwCell condition it
    // overrides both firstRow and firstCol (highest precedence). Here nwCell sets
    // a distinct color so we can see it win.
    #[test]
    fn corner_nwcell_overrides_row_and_col() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr/></w:style>
                <w:style w:type="table" w:styleId="Cnr">
                    <w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="111111"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="firstCol"><w:rPr><w:color w:val="222222"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="nwCell"><w:rPr><w:color w:val="333333"/></w:rPr></w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ));
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="Cnr"/>
                 <w:tblLook w:firstRow="1" w:firstColumn="1"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>NW</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>NE</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &styles,
        );
        // NW corner: nwCell color wins over firstRow/firstCol.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("333333")
        );
        // NE (firstRow only here, lastColumn not enabled): firstRow color.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[1]).as_deref(),
            Some("111111")
        );
    }

    // Regression: a table whose style defines ONLY a firstRow condition (no
    // column/corner conditions) and whose tblLook enables only firstRow must be
    // unchanged by the new per-cell column logic — body cells stay uncolored,
    // the header keeps its firstRow color. Guards the #518 row-only behavior.
    #[test]
    fn row_only_table_unchanged_by_column_logic() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr/></w:style>
                <w:style w:type="table" w:styleId="RowOnly">
                    <w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="abcdef"/></w:rPr></w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ));
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="RowOnly"/>
                 <w:tblLook w:val="0020"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>H1</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>H2</w:t></w:r></w:p></w:tc>
               </w:tr>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &styles,
        );
        // Header row: firstRow color.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("abcdef")
        );
        assert_eq!(
            cell_text_color(&t.rows[0].cells[1]).as_deref(),
            Some("abcdef")
        );
        // Body cells: no condition matches (no firstCol/band/lastCol defined or
        // enabled) → no conditional color.
        assert_eq!(cell_text_color(&t.rows[1].cells[0]), None);
        assert_eq!(cell_text_color(&t.rows[1].cells[1]), None);
    }

    // A single-row table is BOTH the first and last row (§17.4.8 / §17.7.6:
    // firstRow/lastRow are independent bits). The old else-if dropped lastRow
    // here; now both apply, and lastRow (higher precedence) wins the color.
    #[test]
    fn single_row_table_gets_both_first_and_last_row() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr/></w:style>
                <w:style w:type="table" w:styleId="FL">
                    <w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="111111"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="lastRow"><w:rPr><w:color w:val="222222"/></w:rPr></w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ));
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="FL"/>
                 <w:tblLook w:firstRow="1" w:lastRow="1"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>Only</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &styles,
        );
        // lastRow layers over firstRow (§17.7.6 order) → 222222, NOT the old
        // firstRow-only 111111.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("222222")
        );
    }

    // §17.4.55: vertical banding is ON by default (noVBand absent). A style that
    // defines band1Vert/band2Vert must engage them on body columns even when the
    // tblLook does not explicitly request it. (noHBand is set here to isolate the
    // vertical axis.)
    #[test]
    fn vertical_banding_on_by_default() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr/></w:style>
                <w:style w:type="table" w:styleId="VB">
                    <w:tblStylePr w:type="band1Vert"><w:rPr><w:color w:val="aaa111"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="band2Vert"><w:rPr><w:color w:val="bbb222"/></w:rPr></w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ));
        // tblLook 0200 = noHBand only; noVBand (0x0400) absent ⇒ v_band defaults on.
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="VB"/>
                 <w:tblLook w:val="0200"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>C0</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>C1</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &styles,
        );
        // Column 0 → band1Vert, column 1 → band2Vert (default-on vertical banding).
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("aaa111")
        );
        assert_eq!(
            cell_text_color(&t.rows[0].cells[1]).as_deref(),
            Some("bbb222")
        );
    }

    // §17.7.6.5 tblStyleColBandSize: a band size >1 groups consecutive columns
    // into a single vertical band before alternating band1/band2. With
    // colBandSize=2, columns 0-1 are band1Vert and columns 2-3 are band2Vert
    // (per the spec example: "band1Vert applied to columns 1 and 2, 5 and 6").
    // noHBand isolates the vertical axis.
    #[test]
    fn vertical_band_size_groups_two_columns() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr/></w:style>
                <w:style w:type="table" w:styleId="VB2">
                    <w:tblPr><w:tblStyleColBandSize w:val="2"/></w:tblPr>
                    <w:tblStylePr w:type="band1Vert"><w:rPr><w:color w:val="aaa111"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="band2Vert"><w:rPr><w:color w:val="bbb222"/></w:rPr></w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ));
        // tblLook 0200 = noHBand only; vertical banding stays on by default.
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="VB2"/>
                 <w:tblLook w:val="0200"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>C0</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>C1</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>C2</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>C3</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &styles,
        );
        // Columns 0,1 → band1Vert; columns 2,3 → band2Vert.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("aaa111"),
            "col 0 in band1"
        );
        assert_eq!(
            cell_text_color(&t.rows[0].cells[1]).as_deref(),
            Some("aaa111"),
            "col 1 in band1"
        );
        assert_eq!(
            cell_text_color(&t.rows[0].cells[2]).as_deref(),
            Some("bbb222"),
            "col 2 in band2"
        );
        assert_eq!(
            cell_text_color(&t.rows[0].cells[3]).as_deref(),
            Some("bbb222"),
            "col 3 in band2"
        );
    }

    // §17.7.6.7 tblStyleRowBandSize: a band size >1 groups consecutive rows into
    // a single horizontal band before alternating band1/band2. With
    // rowBandSize=2, rows 0-1 are band1Horz and rows 2-3 are band2Horz. noVBand
    // isolates the horizontal axis.
    #[test]
    fn horizontal_band_size_groups_two_rows() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr/></w:style>
                <w:style w:type="table" w:styleId="HB2">
                    <w:tblPr><w:tblStyleRowBandSize w:val="2"/></w:tblPr>
                    <w:tblStylePr w:type="band1Horz"><w:rPr><w:color w:val="111aaa"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="band2Horz"><w:rPr><w:color w:val="222bbb"/></w:rPr></w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ));
        // tblLook 0400 = noVBand only; horizontal banding stays on by default.
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="HB2"/>
                 <w:tblLook w:val="0400"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr><w:tc><w:p><w:r><w:t>R0</w:t></w:r></w:p></w:tc></w:tr>
               <w:tr><w:tc><w:p><w:r><w:t>R1</w:t></w:r></w:p></w:tc></w:tr>
               <w:tr><w:tc><w:p><w:r><w:t>R2</w:t></w:r></w:p></w:tc></w:tr>
               <w:tr><w:tc><w:p><w:r><w:t>R3</w:t></w:r></w:p></w:tc></w:tr>"#,
            &styles,
        );
        // Rows 0,1 → band1Horz; rows 2,3 → band2Horz.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("111aaa"),
            "row 0 in band1"
        );
        assert_eq!(
            cell_text_color(&t.rows[1].cells[0]).as_deref(),
            Some("111aaa"),
            "row 1 in band1"
        );
        assert_eq!(
            cell_text_color(&t.rows[2].cells[0]).as_deref(),
            Some("222bbb"),
            "row 2 in band2"
        );
        assert_eq!(
            cell_text_color(&t.rows[3].cells[0]).as_deref(),
            Some("222bbb"),
            "row 3 in band2"
        );
    }

    // D-3 (V-1: Word real-app behavior NOT adjudicated). A 2x2 table whose style
    // defines firstRow and firstCol in DIFFERENT colors but NO nwCell, with
    // tblLook firstRow=1 firstColumn=1. The top-left cell is BOTH firstRow and
    // firstCol; with no nwCell to break the tie, the resolved color reflects the
    // CURRENT cell_cond layer order (firstRow then firstCol → firstCol wins).
    // If Word is later confirmed to prefer firstRow here, swap the firstCol/
    // firstRow ordering in cell_cond's `keys.extend` and update this expected
    // value. corner_nwcell_overrides_row_and_col already covers the nwCell case.
    #[test]
    fn corner_without_nwcell_uses_firstcol_then_firstrow_order() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr/></w:style>
                <w:style w:type="table" w:styleId="NoCnr">
                    <w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="111111"/></w:rPr></w:tblStylePr>
                    <w:tblStylePr w:type="firstCol"><w:rPr><w:color w:val="222222"/></w:rPr></w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ));
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="NoCnr"/>
                 <w:tblLook w:firstRow="1" w:firstColumn="1"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>NW</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>NE</w:t></w:r></w:p></w:tc>
               </w:tr>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>SW</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>SE</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
            &styles,
        );
        // Top-left (firstRow ∩ firstCol, no nwCell): firstCol layered last → wins.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[0]).as_deref(),
            Some("222222"),
            "NW = firstCol color (current layer order; V-1 unadjudicated)"
        );
        // Sanity anchors: NE is firstRow-only, SW is firstCol-only.
        assert_eq!(
            cell_text_color(&t.rows[0].cells[1]).as_deref(),
            Some("111111"),
            "NE = firstRow"
        );
        assert_eq!(
            cell_text_color(&t.rows[1].cells[0]).as_deref(),
            Some("222222"),
            "SW = firstCol"
        );
    }

    // ---- Conditional cell borders fold into cell.borders (§17.4.34 + §17.7.6) ----

    /// A Medium List 2-like table style: whole-table outer borders only (no
    /// insideH/insideV), a firstRow that underlines the header (bottom=single)
    /// AND suppresses interior gridlines (insideH/insideV=nil), and a band1Horz
    /// data condition that suppresses interior gridlines (insideH=nil). This is
    /// exactly the structure that made calibre sample-11's blue/teal data rows
    /// show phantom horizontal rules before the conditional borders were folded.
    fn banded_border_styles() -> StyleMap {
        StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr/></w:style>
                <w:style w:type="table" w:styleId="ML2">
                    <w:tblPr>
                        <w:tblBorders>
                            <w:top w:val="single" w:sz="8" w:color="4F81BD"/>
                            <w:left w:val="single" w:sz="8" w:color="4F81BD"/>
                            <w:bottom w:val="single" w:sz="8" w:color="4F81BD"/>
                            <w:right w:val="single" w:sz="8" w:color="4F81BD"/>
                        </w:tblBorders>
                    </w:tblPr>
                    <w:tblStylePr w:type="firstRow">
                        <w:tcPr><w:tcBorders>
                            <w:top w:val="nil"/>
                            <w:left w:val="nil"/>
                            <w:bottom w:val="single" w:sz="24" w:color="4F81BD"/>
                            <w:right w:val="nil"/>
                            <w:insideH w:val="nil"/>
                            <w:insideV w:val="nil"/>
                        </w:tcBorders></w:tcPr>
                    </w:tblStylePr>
                    <w:tblStylePr w:type="band1Horz">
                        <w:tcPr><w:tcBorders>
                            <w:top w:val="nil"/>
                            <w:bottom w:val="nil"/>
                            <w:insideH w:val="nil"/>
                            <w:insideV w:val="nil"/>
                        </w:tcBorders></w:tcPr>
                    </w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ))
    }

    // ECMA-376 §17.4.73 / §17.4.79: cell diagonals are read from direct
    // tcBorders and from a conditional table style's tcBorders; a direct value
    // wins per diagonal, exactly like the four edges.
    #[test]
    fn cell_diagonal_borders_fold_direct_over_conditional_style() {
        let t = parse_tbl_styled(
            r#"<w:tblPr/>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:tcPr><w:tcBorders>
                 <w:tl2br w:val="single" w:sz="4" w:space="0" w:color="auto"/>
               </w:tcBorders></w:tcPr><w:p/></w:tc></w:tr>"#,
            &StyleMap::default(),
        );
        let borders = &t.rows[0].cells[0].borders;
        let tl2br = borders.tl2br.as_ref().expect("tl2br");
        assert_eq!(tl2br.style, "single");
        assert!((tl2br.width - 0.5).abs() < 1e-9);
        assert!(borders.tr2bl.is_none());

        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr/></w:style>
                <w:style w:type="table" w:styleId="Diag">
                    <w:tblStylePr w:type="firstRow">
                        <w:tcPr><w:tcBorders>
                            <w:tl2br w:val="double" w:sz="8" w:color="FF0000"/>
                            <w:tr2bl w:val="dotted" w:sz="4" w:color="00FF00"/>
                        </w:tcBorders></w:tcPr>
                    </w:tblStylePr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ));
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="Diag"/><w:tblLook w:val="0020"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr><w:tc><w:tcPr><w:tcBorders>
                 <w:tr2bl w:val="nil"/>
               </w:tcBorders></w:tcPr><w:p/></w:tc></w:tr>"#,
            &styles,
        );
        let borders = &t.rows[0].cells[0].borders;
        let tl2br = borders.tl2br.as_ref().expect("conditional tl2br");
        assert_eq!(tl2br.style, "double");
        assert_eq!(tl2br.color.as_deref(), Some("ff0000"));
        assert_eq!(
            borders.tr2bl.as_ref().map(|b| b.style.as_str()),
            Some("nil")
        );
    }

    #[test]
    fn cond_firstrow_underline_folds_into_cell_bottom() {
        // tblLook 0020 = firstRow on (0x0020). Row 0 = header.
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="ML2"/>
                 <w:tblLook w:val="0020"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr><w:tc><w:p><w:r><w:t>Head</w:t></w:r></w:p></w:tc></w:tr>
               <w:tr><w:tc><w:p><w:r><w:t>Data</w:t></w:r></w:p></w:tc></w:tr>"#,
            &banded_border_styles(),
        );
        // Header cell: firstRow conditional bottom=single sz24 must reach cell.bottom.
        let head = &t.rows[0].cells[0].borders;
        let bottom = head.bottom.as_ref().expect("firstRow bottom folded in");
        assert_eq!(bottom.style, "single");
        assert!((bottom.width - 3.0).abs() < 1e-9, "sz=24 eighths → 3 pt");
        assert_eq!(bottom.color.as_deref(), Some("4f81bd"));
        // firstRow also sets top/left/right = nil ⇒ explicit "no border" on the cell
        // (so the renderer suppresses them rather than falling back to table.top).
        assert_eq!(head.top.as_ref().map(|b| b.style.as_str()), Some("nil"));
        // …and insideH=nil so an interior gridline inside the header span is off.
        assert_eq!(
            head.inside_h.as_ref().map(|b| b.style.as_str()),
            Some("nil")
        );
    }

    #[test]
    fn cond_band_insideh_nil_folds_into_cell_inside_h() {
        // firstRow + horizontal banding on (0x0020 firstRow, banding default-on).
        // The style's firstRow carries NO shd ⇒ first_row_styled is false ⇒ the
        // banding parity is bi=r: even body rows (r=2,4,…) are band1Horz, odd
        // body rows band2Horz. Row 2 (D2) therefore lands on band1Horz, the only
        // banded condition this style defines (mirroring Medium List 2, which
        // styles band1 rows and leaves band2 rows unbanded white).
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="ML2"/>
                 <w:tblLook w:val="0020"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr><w:tc><w:p><w:r><w:t>Head</w:t></w:r></w:p></w:tc></w:tr>
               <w:tr><w:tc><w:p><w:r><w:t>D1</w:t></w:r></w:p></w:tc></w:tr>
               <w:tr><w:tc><w:p><w:r><w:t>D2</w:t></w:r></w:p></w:tc></w:tr>"#,
            &banded_border_styles(),
        );
        // The band1Horz data row must carry insideH=nil so the renderer draws NO
        // interior horizontal gridline between data rows.
        let data = &t.rows[2].cells[0].borders;
        assert_eq!(
            data.inside_h.as_ref().map(|b| b.style.as_str()),
            Some("nil"),
            "band1Horz insideH=nil must fold into the data cell"
        );
        // top/bottom on the data cell are nil too (band1Horz top/bottom=nil).
        assert_eq!(data.top.as_ref().map(|b| b.style.as_str()), Some("nil"));
        assert_eq!(data.bottom.as_ref().map(|b| b.style.as_str()), Some("nil"));
    }

    #[test]
    fn inline_tcborders_win_over_conditional() {
        // A cell whose inline tcBorders set bottom=double must keep double even
        // though the firstRow conditional would set bottom=single (inline wins,
        // §17.4 direct cell formatting beats the style). Edges the cell did NOT
        // set inline still come from the conditional (insideH=nil here).
        let t = parse_tbl_styled(
            r#"<w:tblPr><w:tblStyle w:val="ML2"/>
                 <w:tblLook w:val="0020"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
               <w:tr><w:tc>
                 <w:tcPr><w:tcBorders><w:bottom w:val="double" w:sz="6" w:color="FF0000"/></w:tcBorders></w:tcPr>
                 <w:p><w:r><w:t>Head</w:t></w:r></w:p>
               </w:tc></w:tr>"#,
            &banded_border_styles(),
        );
        let b = &t.rows[0].cells[0].borders;
        let bottom = b.bottom.as_ref().expect("inline bottom kept");
        assert_eq!(
            bottom.style, "double",
            "inline tcBorders override conditional"
        );
        assert_eq!(bottom.color.as_deref(), Some("ff0000"));
        // The cell left no insideH inline ⇒ it comes from the firstRow condition (nil).
        assert_eq!(b.inside_h.as_ref().map(|x| x.style.as_str()), Some("nil"));
    }
}
