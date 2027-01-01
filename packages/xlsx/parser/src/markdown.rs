// Text-focused markdown projection for xlsx workbooks. Walks a parsed
// Worksheet JSON value and emits a `## SheetName` heading followed by a
// pipe table containing the cells' cached display values. Designed for AI
// agents that need to read spreadsheet content efficiently — drops
// styling, formatting (numFmt), charts, sparklines, drawings, slicers,
// conditional formatting, and the formula text (cached value only).

use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap};
use std::fmt::Write as _;

use ooxml_common::markdown::{escape_text, MarkdownWriter, TextContext, REVIEW_COMMENTS_HEADING};
use serde_json::Value;

use crate::types::SharedString;

/// Append one sheet's table to `out`. The caller reports a crossing of the
/// writer's ceiling and discards the partial output.
pub(crate) fn render_sheet(
    sheet: &Value,
    shared_strings: &[SharedString],
    out: &mut MarkdownWriter,
) {
    let name = sheet["name"].as_str().unwrap_or("(unnamed)");
    let _ = writeln!(out, "## {}\n", escape_text(name, TextContext::Heading));
    let Some(rows) = sheet["rows"].as_array() else {
        return;
    };

    // Find the populated bounding box. Rows are stored sparsely keyed by
    // 1-based row index; cells likewise carry their 1-based col. The table
    // spans [min_row..=max_row] × [min_col..=max_col], with gaps rendered as
    // empty cells. Cells are kept sparse: the bounding box of two cells at A1
    // and XFD1048576 must not allocate a dense 1048576 × 16384 grid.
    let mut min_row = u32::MAX;
    let mut max_row = 0u32;
    let mut min_col = u32::MAX;
    let mut max_col = 0u32;
    for row in rows {
        let row_idx = row["index"].as_u64().unwrap_or(0) as u32;
        let Some(cells) = row["cells"].as_array() else {
            continue;
        };
        for cell in cells {
            let s = cell_display(cell, shared_strings);
            if s.is_empty() {
                continue;
            }
            let col = cell["col"].as_u64().unwrap_or(0) as u32;
            if row_idx == 0 || col == 0 {
                continue;
            }
            min_row = min_row.min(row_idx);
            max_row = max_row.max(row_idx);
            min_col = min_col.min(col);
            max_col = max_col.max(col);
        }
    }
    if max_row == 0 || max_col == 0 {
        // Empty sheet — emit the heading only.
        return;
    }

    // Sparse grid of display strings keyed by (row, col) inside the bbox.
    // Display strings borrow from the sheet JSON and the shared-string table,
    // so repeated references to one long string cost nothing until a row is
    // written.
    let mut grid: BTreeMap<(u32, u32), Cow<'_, str>> = BTreeMap::new();
    for row in rows {
        let row_idx = row["index"].as_u64().unwrap_or(0) as u32;
        if row_idx < min_row || row_idx > max_row {
            continue;
        }
        let Some(cells) = row["cells"].as_array() else {
            continue;
        };
        for cell in cells {
            let col = cell["col"].as_u64().unwrap_or(0) as u32;
            if col < min_col || col > max_col {
                continue;
            }
            grid.insert((row_idx, col), cell_display(cell, shared_strings));
        }
    }

    // Apply merges: ECMA-376 §18.3.1.55 — the top-left cell carries the value,
    // continuation cells must render empty. We do this after grid population so
    // a value living at the top-left of a merge survives and the rest clear.
    clear_merge_continuation_cells(&sheet["mergeCells"], &mut grid);

    // Every emitted row carries all `n_cols` cells, so a few far-apart cells
    // can expand into gigabytes of empty `|  |` columns. The writer stops
    // drawing cells at its ceiling, and the row loop ends with it.
    let n_cols = (max_col - min_col + 1) as usize;
    let row_cells = |row_idx: u32| -> Vec<&str> {
        let mut cells = vec![""; n_cols];
        for ((_, col), value) in grid.range((row_idx, min_col)..=(row_idx, max_col)) {
            cells[(col - min_col) as usize] = value.as_ref();
        }
        cells
    };
    // Header row: use the first row of the bbox. Markdown tables require a
    // header — if the first row is blank we still emit empty headers so
    // downstream renderers parse the rest correctly.
    let escaped = |cell: &str| escape_text(cell, TextContext::TableCell);
    out.table_row(row_cells(min_row).into_iter().map(escaped));
    out.table_delimiter(n_cols);
    let mut written_row = min_row;
    for (&(row_idx, _), value) in &grid {
        // Skip fully-empty middle rows to keep output tight.
        if row_idx == written_row || value.is_empty() {
            continue;
        }
        written_row = row_idx;
        out.table_row(row_cells(row_idx).into_iter().map(escaped));
        if out.exceeded() {
            return;
        }
    }
    out.push('\n');
}

fn cell_display<'a>(cell: &'a Value, shared_strings: &'a [SharedString]) -> Cow<'a, str> {
    // CellValue has `rename_all = "camelCase"` so the JSON tag is lowercase
    // ("text"/"number"/...). PascalCase would silently never match — same
    // class of bug that hid pptx_extract_text earlier.
    let value = &cell["value"];
    match value["type"].as_str().unwrap_or("empty") {
        "text" => Cow::Borrowed(value["text"].as_str().unwrap_or("")),
        // A `t="s"` cell ships only an `si` index now; resolve it back to the
        // shared-string table's plain text (markdown drops runs anyway,
        // matching the `"text"` arm).
        "shared" => value["si"]
            .as_u64()
            .and_then(|i| shared_strings.get(i as usize))
            .map(|s| Cow::Borrowed(s.text.as_str()))
            .unwrap_or_default(),
        "number" => value["number"]
            .as_f64()
            .map(|n| Cow::Owned(format_number(n)))
            .unwrap_or_default(),
        "bool" => value["bool"]
            .as_bool()
            .map(|b| Cow::Borrowed(if b { "TRUE" } else { "FALSE" }))
            .unwrap_or_default(),
        "error" => Cow::Borrowed(value["error"].as_str().unwrap_or("#ERR")),
        _ => Cow::Borrowed(""),
    }
}

fn format_number(n: f64) -> String {
    // Integer-valued doubles → integer form so 2025 doesn't show as 2025.0.
    if n.is_finite() && n.fract() == 0.0 && n.abs() < 1e15 {
        return format!("{}", n as i64);
    }
    // Round to 10 significant digits to mask IEEE-754 ULP noise (702.6
    // round-trips through XML as 702.5999999999999). Trim trailing zeros so
    // 702.6 doesn't render as 702.6000000000.
    let s = format!("{n:.10}");
    let trimmed = s.trim_end_matches('0').trim_end_matches('.').to_string();
    if trimmed.is_empty() {
        "0".to_string()
    } else {
        trimmed
    }
}

/// SpreadsheetML grid maxima (ECMA-376 §18.3.1.4 / Excel's 16384 × 1048576).
const MAX_COL: u32 = 16_384;
const MAX_ROW: u32 = 1_048_576;

/// Clear every populated cell that is a continuation cell of a merged range —
/// any cell of `[top..=bottom] × [left..=right]` except that range's top-left.
///
/// A merge may cover the whole sheet, so its cells are never enumerated.
/// Instead a row sweep keeps, in a Fenwick tree over columns, how many merges
/// cover each column of the current row; a populated cell is a continuation
/// cell exactly when more merges cover it than start at it. The work is
/// O((cells + merges) · log columns) regardless of merge area.
fn clear_merge_continuation_cells(
    merge_cells: &Value,
    grid: &mut BTreeMap<(u32, u32), Cow<'_, str>>,
) {
    let Some(arr) = merge_cells.as_array() else {
        return;
    };
    // (row, column-range add): +1 at `top`, -1 after `bottom`.
    let mut events: Vec<(u32, u32, u32, i64)> = Vec::new();
    let mut starts: HashMap<(u32, u32), i64> = HashMap::new();
    for m in arr {
        let coord = |key: &str| {
            m[key]
                .as_u64()
                .and_then(|v| u32::try_from(v).ok())
                .unwrap_or(0)
        };
        let (top, left, bottom, right) =
            (coord("top"), coord("left"), coord("bottom"), coord("right"));
        if top == 0
            || left == 0
            || bottom < top
            || right < left
            || bottom > MAX_ROW
            || right > MAX_COL
        {
            continue;
        }
        events.push((top, left, right, 1));
        events.push((bottom + 1, left, right, -1));
        *starts.entry((top, left)).or_default() += 1;
    }
    if events.is_empty() {
        return;
    }
    events.sort_unstable_by_key(|event| event.0);
    let mut tree = vec![0i64; MAX_COL as usize + 2];
    // Fenwick tree over 1-based columns: an update climbs by the lowest set
    // bit (`1 << trailing_zeros`), a prefix query drops it (`i &= i - 1`).
    let add = |tree: &mut [i64], index: u32, delta: i64| {
        let mut i = index as usize;
        while i > 0 && i < tree.len() {
            tree[i] += delta;
            i += 1 << i.trailing_zeros();
        }
    };
    let covering = |tree: &[i64], index: u32| {
        let (mut i, mut sum) = (index as usize, 0i64);
        while i > 0 {
            sum += tree[i];
            i &= i - 1;
        }
        sum
    };
    let mut next = 0;
    for (&(row, col), value) in grid.iter_mut() {
        while next < events.len() && events[next].0 <= row {
            let (_, left, right, delta) = events[next];
            add(&mut tree, left, delta);
            add(&mut tree, right + 1, -delta);
            next += 1;
        }
        let starting_here = starts.get(&(row, col)).copied().unwrap_or(0);
        if covering(&tree, col) > starting_here {
            *value = Cow::Borrowed("");
        }
    }
}

/// Append one sheet's review comments to `out`, which shares the tables'
/// ceiling. The caller reports a crossing.
pub(crate) fn render_sheet_comments(
    sheet: &Value,
    out: &mut MarkdownWriter,
    has_comments: &mut bool,
) {
    let Some(comments) = sheet["comments"].as_array() else {
        return;
    };
    if comments.is_empty() {
        return;
    }
    if !*has_comments {
        out.push_str(REVIEW_COMMENTS_HEADING);
        *has_comments = true;
    }
    let sheet_name = sheet["name"].as_str().unwrap_or("(unnamed)");
    for comment in comments {
        let cell = comment["cellRef"].as_str().unwrap_or("(unknown cell)");
        let status = if comment["resolved"].as_bool() == Some(true) {
            " (resolved)"
        } else {
            ""
        };
        let _ = writeln!(
            out,
            "### {} — {}{}\n",
            escape_text(sheet_name, TextContext::Heading),
            escape_text(cell, TextContext::Heading),
            status
        );
        let text = comment["rootText"]
            .as_str()
            .or_else(|| comment["text"].as_str())
            .unwrap_or("");
        out.quoted_comment(
            1,
            comment["author"].as_str().unwrap_or("(unknown)"),
            text,
            "",
        );
        if let Some(replies) = comment["replies"].as_array() {
            for reply in replies {
                let status = if reply["resolved"].as_bool() == Some(true) {
                    " (resolved)"
                } else {
                    ""
                };
                out.quoted_comment(
                    2,
                    reply["author"].as_str().unwrap_or("(unknown)"),
                    reply["text"].as_str().unwrap_or(""),
                    status,
                );
            }
        }
        out.push('\n');
        if out.exceeded() {
            return;
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    fn rendered(sheet: &Value, shared: &[SharedString]) -> String {
        let mut out = MarkdownWriter::new(u64::MAX);
        render_sheet(sheet, shared, &mut out);
        out.into_string()
    }

    /// A `{"type":"shared","si":N}` cell must resolve to the sharedStrings
    /// table's text — the wire ships only the index, so markdown has to look
    /// it up (mirrors the runtime `t="s"` path).
    #[test]
    fn shared_cell_resolves_against_table() {
        let shared = vec![
            SharedString {
                text: "Alpha".to_string(),
                runs: None,
                ..Default::default()
            },
            SharedString {
                text: "Beta".to_string(),
                runs: None,
                ..Default::default()
            },
        ];
        let sheet = json!({
            "name": "Sheet1",
            "rows": [
                {
                    "index": 1,
                    "cells": [
                        { "col": 1, "row": 1, "value": { "type": "shared", "si": 1 } },
                        { "col": 2, "row": 1, "value": { "type": "number", "number": 3.0 } }
                    ]
                }
            ]
        });
        let out = rendered(&sheet, &shared);
        assert!(
            out.contains("Beta"),
            "si=1 must resolve to shared[1] text, got:\n{out}"
        );
    }

    /// An out-of-range `si` resolves to empty text (historical fallback),
    /// leaving no populated cell — the sheet renders as empty.
    #[test]
    fn shared_cell_out_of_range_is_empty() {
        let shared: Vec<SharedString> = Vec::new();
        let sheet = json!({
            "name": "Sheet1",
            "rows": [
                {
                    "index": 1,
                    "cells": [
                        { "col": 1, "row": 1, "value": { "type": "shared", "si": 9 } }
                    ]
                }
            ]
        });
        let out = rendered(&sheet, &shared);
        // No populated cells → only the heading is emitted (no table body).
        assert!(!out.contains('|'), "empty sheet must have no table: {out}");
    }

    #[test]
    fn review_comments_are_separated_quoted_and_threaded() {
        let sheet = json!({
            "name": "Review",
            "comments": [{
                "cellRef": "B4",
                "author": "Reviewer",
                "rootText": "Check this cell.\nKeep the formula.",
                "text": "Check this cell.\nKeep the formula.\nUpdated.",
                "resolved": true,
                "replies": [{ "author": "Editor", "text": "Updated." }]
            }]
        });
        let mut out = MarkdownWriter::new(u64::MAX);
        render_sheet_comments(&sheet, &mut out, &mut false);
        let out = out.into_string();

        assert!(out.starts_with("\n## Review comments\n"), "{out}");
        assert!(out.contains("### Review — B4 (resolved)"), "{out}");
        assert!(
            out.contains("> **Reviewer**\n>\n> Check this cell.\n> Keep the formula."),
            "{out}"
        );
        assert!(out.contains(">> **Editor**\n>>\n>> Updated."), "{out}");
    }

    /// Many comments on one sheet repeat its (possibly long) name in every
    /// heading; the ceiling they share with the tables holds while they are
    /// written.
    #[test]
    fn comments_stop_at_the_ceiling_shared_with_the_tables() {
        let comments: Vec<Value> = (1..=6000)
            .map(|row| json!({ "cellRef": format!("A{row}"), "author": "a", "text": "c" }))
            .collect();
        let sheet = json!({ "name": "n".repeat(16_384), "comments": comments });
        let limit = 1 << 20;
        let mut tables = MarkdownWriter::new(limit);
        let mut out = tables.sharing_budget();
        render_sheet(&sheet, &[], &mut tables);
        render_sheet_comments(&sheet, &mut out, &mut false);
        assert!(tables.exceeded());
        let retained = tables.into_string().len() + out.into_string().len();
        assert!(retained as u64 <= limit, "{retained}");
    }

    /// Many cells sharing one long shared string, in one row or in many, stop
    /// at the ceiling instead of being expanded first.
    #[test]
    fn repeated_shared_strings_stop_at_the_ceiling() {
        let shared = vec![SharedString {
            text: "s".repeat(32_767),
            runs: None,
            ..Default::default()
        }];
        let cell = |row: u32, col: u32| json!({ "col": col, "row": row, "value": { "type": "shared", "si": 0 } });
        let down: Vec<Value> = (1..=8192)
            .map(|row| json!({ "index": row, "cells": [cell(row, 1)] }))
            .collect();
        let across: Vec<Value> = (1..=8192).map(|col| cell(1, col)).collect();
        for rows in [json!(down), json!([{ "index": 1, "cells": across }])] {
            let mut out = MarkdownWriter::new(1 << 20);
            render_sheet(&json!({ "name": "S", "rows": rows }), &shared, &mut out);
            assert!(out.exceeded());
            assert!(out.observed() < (1 << 20) + 32_768, "{}", out.observed());
            assert!(out.into_string().len() <= 1 << 20);
        }
    }

    fn text_cell(row: u32, col: u32, text: &str) -> Value {
        json!({ "col": col, "row": row, "value": { "type": "text", "text": text } })
    }

    fn sheet_of(cells: &[(u32, u32, &str)], merges: Value) -> Value {
        let mut rows: BTreeMap<u32, Vec<Value>> = BTreeMap::new();
        for &(row, col, text) in cells {
            rows.entry(row).or_default().push(text_cell(row, col, text));
        }
        let rows: Vec<Value> = rows
            .into_iter()
            .map(|(index, cells)| json!({ "index": index, "cells": cells }))
            .collect();
        json!({ "name": "S", "rows": rows, "mergeCells": merges })
    }

    /// Continuation cells clear and top-left cells keep their value, including
    /// for duplicated and overlapping merges; gaps and empty middle rows keep
    /// their historical layout.
    #[test]
    fn merges_clear_continuation_cells_only() {
        let sheet = sheet_of(
            &[
                (1, 1, "a"),
                (1, 2, "b"),
                (2, 1, "c"),
                (2, 2, "d"),
                (4, 3, "e"),
                (6, 1, "f"),
            ],
            json!([
                { "top": 1, "left": 1, "bottom": 2, "right": 2 },
                { "top": 1, "left": 1, "bottom": 2, "right": 2 },
                { "top": 4, "left": 3, "bottom": 4, "right": 3 },
                { "top": 5, "left": 1, "bottom": 1048576, "right": 16384 }
            ]),
        );
        let out = rendered(&sheet, &[]);
        assert_eq!(
            out,
            "## S\n\n| a |  |  |\n| --- | --- | --- |\n|  |  | e |\n\n"
        );
    }

    /// Two far-apart cells span the whole grid without allocating it, and a
    /// sheet-wide merge is applied without enumerating its cells.
    #[test]
    fn far_apart_cells_and_sheet_wide_merges_stay_sparse() {
        let sheet = sheet_of(
            &[(1, 1, "a"), (1_048_576, 16_384, "z")],
            Value::Array(vec![
                json!({ "top": 1, "left": 1, "bottom": 1048576, "right": 16384 });
                1000
            ]),
        );
        let out = rendered(&sheet, &[]);
        assert_eq!(
            out.lines().count(),
            5,
            "heading, blank, header, separator, blank"
        );
        assert!(out.contains("| a |"));
        assert!(!out.contains('z'), "continuation cell must clear");

        let sheet = sheet_of(
            &(1..=64)
                .map(|row| (row, if row % 2 == 0 { 16_384 } else { 1 }, "x"))
                .collect::<Vec<_>>(),
            Value::Null,
        );
        let mut out = MarkdownWriter::new(1 << 20);
        render_sheet(&sheet, &[], &mut out);
        assert!(out.exceeded());

        // The ceiling counts the written bytes, not an estimate of them: a
        // table of exactly that size fits, one byte less fails.
        let sheet = sheet_of(&[(1, 1, "a"), (1, 16_384, "z")], Value::Null);
        let exact = rendered(&sheet, &[]).len() as u64;
        for (limit, exceeded) in [(exact, false), (exact - 1, true)] {
            let mut out = MarkdownWriter::new(limit);
            render_sheet(&sheet, &[], &mut out);
            assert_eq!(out.exceeded(), exceeded, "{limit}");
        }
    }
}
