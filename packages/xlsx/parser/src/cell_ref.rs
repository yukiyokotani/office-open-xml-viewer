//! Cell and range references, implicit ordinals and `ST_OnOff` attributes.

use crate::types::*;

/// Build a [`CellRange`] from two corner cells, normalizing so `top <= bottom`
/// and `left <= right` regardless of which corner was written first/second in
/// the source reference.
///
/// ECMA-376 does not spell out corner order for `ST_Ref`/`ST_Sqref` (§18.18.62 /
/// §18.18.76 describe the reference grammar, not a canonicalization rule), but
/// Excel itself treats `A10:A1` and `A1:A10` as the identical range — the UI
/// re-displays a reversed typed range in top-left/bottom-right order. Callers
/// throughout this module (`extract_range_values`, dimension math) assume
/// `bottom >= top` and `right >= left` and compute spans via unsigned
/// subtraction; an un-normalized reversed range (e.g. a crafted `<xm:f>` of
/// `A10:A1`) underflows that subtraction — silently wrapping in a release
/// build (`overflow-checks` off) and panicking in debug/test builds. Defensive
/// normalization here closes that off for every `parse_sqref` consumer at the
/// source, matching Excel's actual interpretation rather than merely avoiding
/// the crash.
fn cell_range_from_corners(a: &str, b: &str) -> CellRange {
    let (col_a, row_a) = parse_cell_ref(a);
    let (col_b, row_b) = parse_cell_ref(b);
    CellRange {
        top: row_a.min(row_b),
        bottom: row_a.max(row_b),
        left: col_a.min(col_b),
        right: col_a.max(col_b),
    }
}

pub(crate) fn parse_sqref(s: &str) -> Vec<CellRange> {
    s.split_whitespace()
        .map(|range_str| {
            if let Some((a, b)) = range_str.split_once(':') {
                cell_range_from_corners(a, b)
            } else {
                let (col, row) = parse_cell_ref(range_str);
                CellRange {
                    top: row,
                    left: col,
                    bottom: row,
                    right: col,
                }
            }
        })
        .collect()
}

/// Parse an `ST_Boolean` (ECMA-376 §22.9.2.7, xsd:boolean) attribute value.
/// Accepts `1`/`true`/`on` as true and `0`/`false`/`off` as false (case-insensitive).
/// Returns `None` when the attribute is absent so callers can apply their own default.
pub(crate) fn attr_bool(node: &roxmltree::Node, name: &str) -> Option<bool> {
    node.attribute(name).map(xml_bool_value)
}

/// Truth value of a decoded SpreadsheetML boolean attribute. The row
/// projector (via [`attr_bool`]) and the lexical worksheet preview both use
/// this one reader, so a lenient spelling such as `hidden="True"` cannot give
/// a provisional frame different row geometry from the completed sheet.
pub(crate) fn xml_bool_value(value: &str) -> bool {
    matches!(
        value.trim().to_ascii_lowercase().as_str(),
        "1" | "true" | "on"
    )
}

pub(crate) fn parse_cell_ref(reference: &str) -> (u32, u32) {
    // Optional metadata consumers historically split only the leading letters,
    // defaulted an unparsable suffix to row 1, and retained the parsed column.
    // Preserve that leniency while making column arithmetic overflow-safe.
    let split = reference
        .find(|character: char| !character.is_ascii_alphabetic())
        .unwrap_or(reference.len());
    let (column_text, row_text) = reference.split_at(split);
    let column = checked_column_ordinal(column_text).unwrap_or(0);
    let row = row_text.parse::<u32>().unwrap_or(1);
    (column, row)
}

pub(crate) fn parse_cell_ref_checked(reference: &str) -> Result<(u32, u32), String> {
    try_parse_cell_ref(reference).ok_or_else(|| {
        format!("worksheet cell has invalid or overflowing r reference: {reference}")
    })
}

fn try_parse_cell_ref(reference: &str) -> Option<(u32, u32)> {
    let split = reference
        .find(|character: char| !character.is_ascii_alphabetic())
        .unwrap_or(reference.len());
    let (column_text, row_text) = reference.split_at(split);
    if column_text.is_empty()
        || row_text.is_empty()
        || !row_text.chars().all(|character| character.is_ascii_digit())
    {
        return None;
    }
    let column = checked_column_ordinal(column_text)?;
    let row = row_text.parse::<u32>().ok()?;
    Some((column, row))
}

pub(crate) fn checked_column_ordinal(column_text: &str) -> Option<u32> {
    column_text.chars().try_fold(0u32, |value, character| {
        let digit = (character.to_ascii_uppercase() as u32)
            .checked_sub('A' as u32)?
            .checked_add(1)?;
        value.checked_mul(26)?.checked_add(digit)
    })
}

/// Resolve a 1-based ordinal (a `<row>`'s row number or a `<c>`'s column) that
/// may omit its explicit position, tracking the running previous value in place.
///
/// ECMA-376 marks `@r` `use="optional"` on both `CT_Row` (§18.3.1.73) and
/// `CT_Cell` (§18.3.1.4). The spec grants the optionality but does not spell out
/// how an omitted value resolves; the de-facto consumer convention (Excel,
/// LibreOffice, SheetJS all agree, and no competing interpretation exists) is
/// ordinal document order: an omitted value is the previous sibling's + 1 (the
/// first element, with `*prev == 0` meaning "none yet", lands at 1), and an
/// explicit value re-anchors the running counter for later omitted siblings.
///
/// This is the single primitive shared by worksheet row and cell sequencing.
/// It also enforces the SpreadsheetML grid maxima, so an explicit maximum
/// followed by an omitted ordinal fails instead of overflowing or creating an
/// unrenderable coordinate.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum SpreadsheetOrdinal {
    Row,
    Column,
}

impl SpreadsheetOrdinal {
    pub(crate) const fn max(self) -> u32 {
        match self {
            Self::Row => 1_048_576,
            Self::Column => 16_384,
        }
    }

    const fn name(self) -> &'static str {
        match self {
            Self::Row => "row",
            Self::Column => "column",
        }
    }
}

pub(crate) fn resolve_implicit_ordinal(
    explicit: Option<u32>,
    prev: &mut u32,
    kind: SpreadsheetOrdinal,
) -> Result<u32, String> {
    let resolved = match explicit {
        Some(value) => value,
        None => prev
            .checked_add(1)
            .ok_or_else(|| format!("worksheet {} ordinal overflows u32", kind.name()))?,
    };
    if resolved == 0 || resolved > kind.max() {
        return Err(format!(
            "worksheet {} ordinal is outside SpreadsheetML range 1..={}: {resolved}",
            kind.name(),
            kind.max()
        ));
    }
    *prev = resolved;
    Ok(resolved)
}

#[cfg(test)]
mod reversed_range_normalization_tests {
    use super::*;
    use crate::sparkline::extract_range_values;

    /// A malicious (or merely hand-typed) `<xm:f>` reversed-row range like
    /// `A10:A1` must normalize to `top=1, bottom=10` — matching Excel's own
    /// interpretation of a backwards-typed range — rather than leaving
    /// `bottom < top`. Before the fix, `parse_sqref` copied the corners
    /// verbatim and `extract_range_values`'s `bottom - top` underflowed
    /// (`u32` subtraction), wrapping silently in release and panicking
    /// (`should_panic`-worthy, exit 101) in debug/test builds.
    #[test]
    fn parse_sqref_normalizes_reversed_row_range() {
        let ranges = parse_sqref("A10:A1");
        assert_eq!(ranges.len(), 1);
        let r = &ranges[0];
        assert_eq!(r.top, 1, "top must be the smaller row");
        assert_eq!(r.bottom, 10, "bottom must be the larger row");
        assert_eq!(r.left, 1);
        assert_eq!(r.right, 1);
    }

    /// Same as above but for a reversed COLUMN range (`B1:A1`): `left`/`right`
    /// must normalize independently of `top`/`bottom`.
    #[test]
    fn parse_sqref_normalizes_reversed_column_range() {
        let ranges = parse_sqref("B1:A1");
        assert_eq!(ranges.len(), 1);
        let r = &ranges[0];
        assert_eq!(r.left, 1, "left must be the smaller column");
        assert_eq!(r.right, 2, "right must be the larger column");
        assert_eq!(r.top, 1);
        assert_eq!(r.bottom, 1);
    }

    /// A range reversed on BOTH axes (`B10:A1`) normalizes on both.
    #[test]
    fn parse_sqref_normalizes_reversed_both_axes() {
        let ranges = parse_sqref("B10:A1");
        let r = &ranges[0];
        assert_eq!((r.top, r.bottom, r.left, r.right), (1, 10, 1, 2));
    }

    /// A normal, already-ordered range is unaffected (identical to what
    /// `parse_sqref` produced before this fix).
    #[test]
    fn parse_sqref_leaves_ordered_range_unchanged() {
        let ranges = parse_sqref("A1:A10");
        let r = &ranges[0];
        assert_eq!((r.top, r.bottom, r.left, r.right), (1, 10, 1, 1));
    }

    /// End-to-end: a reversed-row sparkline data range must not panic and
    /// must resolve the SAME cell values as the equivalent ordered range —
    /// proving normalization, not just crash-avoidance. Guards against a
    /// regression to the pre-fix unsigned-subtraction underflow in
    /// `extract_range_values` (`(range.bottom - range.top + 1)`), which
    /// panics in debug/test builds (`overflow-checks` on) and silently wraps
    /// in release, in both cases producing wrong/no data instead of the
    /// correct cell set.
    #[test]
    fn reversed_range_resolves_same_values_as_ordered_range() {
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row></sheetData></worksheet>"#;

        let ordered = parse_sqref("A1:A3");
        let reversed = parse_sqref("A3:A1");
        assert_eq!(ordered.len(), 1);
        assert_eq!(reversed.len(), 1);
        assert_eq!(
            (
                ordered[0].top,
                ordered[0].bottom,
                ordered[0].left,
                ordered[0].right
            ),
            (
                reversed[0].top,
                reversed[0].bottom,
                reversed[0].left,
                reversed[0].right
            ),
            "reversed and ordered refs to the same cells must normalize identically"
        );

        let ordered_values = extract_range_values(xml, &ordered[0]);
        let reversed_values = extract_range_values(xml, &reversed[0]);
        assert_eq!(
            ordered_values,
            vec![Some(1.0), Some(2.0), Some(3.0)],
            "ordered range resolves row-major"
        );
        assert_eq!(
            reversed_values, ordered_values,
            "a reversed-row range must resolve to the identical cell values, not empty/wrong"
        );
    }

    /// A reversed column range (`B1:A1`) likewise does not panic and resolves
    /// the same values as its ordered equivalent.
    #[test]
    fn reversed_column_range_resolves_same_values_as_ordered_range() {
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>7</v></c><c r="B1"><v>8</v></c></row></sheetData></worksheet>"#;

        let ordered = parse_sqref("A1:B1");
        let reversed = parse_sqref("B1:A1");
        let ordered_values = extract_range_values(xml, &ordered[0]);
        let reversed_values = extract_range_values(xml, &reversed[0]);
        assert_eq!(ordered_values, vec![Some(7.0), Some(8.0)]);
        assert_eq!(reversed_values, ordered_values);
    }
}
