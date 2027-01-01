use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
use std::rc::Rc;

use ooxml_common::ns::is_x_ns;
use ooxml_common::resource::HardResourceLimitKind;
use ooxml_common::xstring::decode_xstring;

use crate::{
    checked_column_ordinal, worksheet_reference::parse_a1_range, CellRange, Row, SheetMeta,
    SpreadsheetOrdinal, WorksheetResourcePolicy,
};

/// Column-shaped defined names can be ambiguous in a range. ECMA-376
/// §18.17.5.1 gives those names precedence and reserves in-grid cell addresses.
#[derive(Default)]
pub(super) struct DefinedColumns {
    workbook: HashSet<u32>,
    sheets: HashMap<u32, HashSet<u32>>,
    sheet_indices: HashMap<String, u32>,
}

impl DefinedColumns {
    pub(super) fn read(doc: &roxmltree::Document<'_>, sheets: &[SheetMeta]) -> Self {
        let mut columns = Self::default();
        for node in doc.descendants().filter(|node| {
            node.tag_name().name() == "definedName" && is_x_ns(node.tag_name().namespace())
        }) {
            let Some(name) = node.attribute("name").map(decode_xstring) else {
                continue;
            };
            if name.is_empty()
                || name.len() > 3
                || !name.bytes().all(|byte| byte.is_ascii_alphabetic())
            {
                continue;
            }
            let Some(col) = checked_column_ordinal(&name)
                .filter(|&col| col <= SpreadsheetOrdinal::Column.max())
            else {
                continue;
            };
            if let Some(index) = node
                .attribute("localSheetId")
                .and_then(|value| value.parse::<u32>().ok())
            {
                if let Some(sheet) = sheets.get(index as usize) {
                    columns
                        .sheets
                        .entry(index)
                        .or_insert_with(|| {
                            columns
                                .sheet_indices
                                .insert(sheet.name.to_lowercase(), index);
                            HashSet::new()
                        })
                        .insert(col);
                }
            } else {
                columns.workbook.insert(col);
            }
        }
        columns
    }

    fn contains(&self, col: Axis, sheet: u32, qualifier: Option<&str>) -> bool {
        if col.absolute {
            return false;
        }
        let scope = match qualifier {
            Some(sheet_name) => {
                let sheet_name = sheet_name
                    .strip_prefix('\'')
                    .and_then(|name| name.strip_suffix('\''))
                    .unwrap_or(sheet_name);
                if sheet_name.starts_with('[') || sheet_name.contains(':') {
                    return false;
                }
                self.sheet_indices
                    .get(&sheet_name.replace("''", "'").to_lowercase())
                    .copied()
            }
            None => Some(sheet),
        };
        self.workbook.contains(&col.ordinal)
            || scope
                .and_then(|index| self.sheets.get(&index))
                .is_some_and(|columns| columns.contains(&col.ordinal))
    }
}

#[derive(Debug)]
pub(super) struct SharedFormulaCell {
    index: usize,
    group: u32,
    master_range: Option<CellRange>,
}

impl SharedFormulaCell {
    pub(super) fn read(index: usize, node: roxmltree::Node<'_, '_>) -> Option<Self> {
        if node.attribute("t") != Some("shared") {
            return None;
        }
        Some(Self {
            index,
            group: node.attribute("si")?.trim().parse().ok()?,
            master_range: match node.attribute("ref") {
                Some(range) => Some(parse_a1_range(range)?),
                None => None,
            },
        })
    }
}

struct Master {
    col: u32,
    row: u32,
    range: CellRange,
    text: String,
}

fn contains(range: &CellRange, col: u32, row: u32) -> bool {
    (range.left..=range.right).contains(&col) && (range.top..=range.bottom).contains(&row)
}

#[derive(Default)]
pub(super) struct SharedFormulas {
    masters: HashMap<u32, Master>,
    formula_bytes: u64,
    policy: WorksheetResourcePolicy,
    defined_columns: Rc<DefinedColumns>,
    sheet: u32,
}

pub(super) enum SharedFormulaLimit {
    RowBytes(usize),
    Worksheet {
        kind: HardResourceLimitKind,
        limit: u64,
        observed: u64,
    },
}

impl SharedFormulas {
    pub(super) fn new(
        policy: WorksheetResourcePolicy,
        defined_columns: Rc<DefinedColumns>,
        sheet: u32,
    ) -> Self {
        Self {
            policy,
            defined_columns,
            sheet,
            ..Self::default()
        }
    }

    /// ECMA-376 §18.3.1.40: the first formula in a group supplies the body.
    /// Only cells that opt in with the same index and fall inside its range
    /// inherit it. A follower's own text is ignored inside that range.
    pub(super) fn resolve_row(
        &mut self,
        row: &mut Row,
        shared_cells: Vec<SharedFormulaCell>,
        byte_limit: usize,
    ) -> Result<usize, SharedFormulaLimit> {
        let mut expanded_bytes = 0;
        for shared in shared_cells {
            let cell = &mut row.cells[shared.index];
            if let Some(master) = self.masters.get(&shared.group) {
                if contains(&master.range, cell.col, cell.row) {
                    let formula = translate(
                        &master.text,
                        cell.col as i32 - master.col as i32,
                        cell.row as i32 - master.row as i32,
                        &self.defined_columns,
                        self.sheet,
                    );
                    expanded_bytes += formula.len();
                    if expanded_bytes > byte_limit {
                        return Err(SharedFormulaLimit::RowBytes(expanded_bytes));
                    }
                    self.charge_formula_bytes(formula.len())?;
                    cell.formula = Some(formula);
                    continue;
                }
            }
            if let (Some(range), Some(text)) = (shared.master_range, &cell.formula) {
                if contains(&range, cell.col, cell.row)
                    && (range.left != range.right || range.top != range.bottom)
                    && !self.masters.contains_key(&shared.group)
                {
                    // Both master storage and generated text must fit the
                    // worksheet's existing limits, even in streaming callers
                    // that release prior rows or read cells out of order.
                    let count = self.masters.len() as u64 + 1;
                    if count > self.policy.max_cells() {
                        return Err(SharedFormulaLimit::Worksheet {
                            kind: HardResourceLimitKind::WorksheetModelCells,
                            limit: self.policy.max_cells(),
                            observed: count,
                        });
                    }
                    self.charge_formula_bytes(text.len())?;
                    self.masters.insert(
                        shared.group,
                        Master {
                            col: cell.col,
                            row: cell.row,
                            range,
                            text: text.clone(),
                        },
                    );
                }
            }
        }
        Ok(expanded_bytes)
    }

    fn charge_formula_bytes(&mut self, bytes: usize) -> Result<(), SharedFormulaLimit> {
        let observed = self.formula_bytes + bytes as u64;
        let limit = self.policy.max_owned_utf8_bytes();
        if observed > limit {
            return Err(SharedFormulaLimit::Worksheet {
                kind: HardResourceLimitKind::WorksheetCellContentOwnedUtf8Bytes,
                limit,
                observed,
            });
        }
        self.formula_bytes = observed;
        Ok(())
    }
}

#[derive(Clone, Copy)]
pub(crate) struct Axis {
    pub(crate) ordinal: u32,
    pub(crate) absolute: bool,
}

impl Axis {
    fn shift(self, delta: i32, dimension: SpreadsheetOrdinal) -> Option<u32> {
        let shifted = self
            .ordinal
            .checked_add_signed(if self.absolute { 0 } else { delta })?;
        (1..=dimension.max()).contains(&shifted).then_some(shifted)
    }
}

#[derive(Clone, Copy)]
pub(crate) struct Reference {
    pub(crate) col: Option<Axis>,
    pub(crate) row: Option<Axis>,
}

impl Reference {
    pub(crate) fn parse(token: &str) -> Option<Self> {
        let (absolute_col, column_start) = strip_dollar(token);
        let column_len = column_start
            .bytes()
            .take_while(u8::is_ascii_alphabetic)
            .count();
        let col = if column_len == 0 {
            None
        } else {
            let ordinal = checked_column_ordinal(&column_start[..column_len])?;
            if ordinal > SpreadsheetOrdinal::Column.max() {
                return None;
            }
            Some(Axis {
                ordinal,
                absolute: absolute_col,
            })
        };
        let row_start = if col.is_some() {
            &column_start[column_len..]
        } else {
            token
        };
        let row = if row_start.is_empty() {
            None
        } else {
            let (absolute, digits) = strip_dollar(row_start);
            if digits.len() > 7
                || !matches!(digits.as_bytes().first(), Some(b'1'..=b'9'))
                || !digits.bytes().all(|byte| byte.is_ascii_digit())
            {
                return None;
            }
            let ordinal = digits.parse::<u32>().ok()?;
            if !(1..=SpreadsheetOrdinal::Row.max()).contains(&ordinal) {
                return None;
            }
            Some(Axis { ordinal, absolute })
        };
        Some(Self { col, row })
    }

    fn write_shifted(self, token: &str, dc: i32, dr: i32, out: &mut String) -> bool {
        let col = self
            .col
            .and_then(|axis| axis.shift(dc, SpreadsheetOrdinal::Column));
        let row = self
            .row
            .and_then(|axis| axis.shift(dr, SpreadsheetOrdinal::Row));
        if col.is_some() != self.col.is_some() || row.is_some() != self.row.is_some() {
            return false;
        }
        let row_start = token
            .find(|c: char| c.is_ascii_digit())
            .unwrap_or(token.len());
        let row_start = row_start - usize::from(self.row.is_some_and(|axis| axis.absolute));
        if let (Some(axis), Some(col)) = (self.col, col) {
            if col == axis.ordinal {
                out.push_str(&token[..row_start]);
            } else {
                write_column(
                    out,
                    col,
                    token[..row_start]
                        .bytes()
                        .any(|byte| byte.is_ascii_uppercase()),
                );
            }
        }
        if let (Some(axis), Some(row)) = (self.row, row) {
            if row == axis.ordinal {
                out.push_str(&token[row_start..]);
            } else {
                write!(out, "{row}").expect("writing to a String cannot fail");
            }
        }
        true
    }
}

fn strip_dollar(token: &str) -> (bool, &str) {
    match token.strip_prefix('$') {
        Some(rest) => (true, rest),
        None => (false, token),
    }
}

pub(crate) fn write_column(out: &mut String, mut ordinal: u32, uppercase: bool) {
    let first = if uppercase { b'A' } else { b'a' };
    let mut letters = [0; 3]; // XFD is the last column.
    let mut start = letters.len();
    while ordinal != 0 {
        ordinal -= 1;
        start -= 1;
        letters[start] = first + (ordinal % 26) as u8;
        ordinal /= 26;
    }
    for letter in &letters[start..] {
        out.push(char::from(*letter));
    }
}

fn word_end(bytes: &[u8], start: usize) -> usize {
    start
        + bytes[start..]
            .iter()
            .take_while(|byte| {
                byte.is_ascii_alphanumeric()
                    || matches!(byte, b'_' | b'.' | b'?' | b'\\' | b'$' | 128..=255)
            })
            .count()
}

fn skip_whitespace(bytes: &[u8], start: usize) -> usize {
    start
        + bytes[start..]
            .iter()
            .take_while(|byte| byte.is_ascii_whitespace())
            .count()
}

fn quoted_end(bytes: &[u8], mut end: usize, quote: u8) -> usize {
    end += 1;
    while let Some(&byte) = bytes.get(end) {
        end += 1;
        if byte == quote {
            if bytes.get(end) != Some(&quote) {
                break;
            }
            end += 1;
        }
    }
    end
}

fn bracket_end(bytes: &[u8], mut end: usize) -> usize {
    let mut depth = 0;
    while let Some(&byte) = bytes.get(end) {
        end += 1;
        match byte {
            b'[' => depth += 1,
            b']' => {
                depth -= 1;
                if depth == 0 {
                    break;
                }
            }
            // Structured references escape special header characters with an apostrophe.
            b'\''
                if bytes
                    .get(end)
                    .is_some_and(|byte| matches!(byte, b'[' | b']' | b'#' | b'\'' | b'@')) =>
            {
                end += 1
            }
            _ => {}
        }
    }
    end
}

/// ECMA-376 §18.17.2.3.1. Shift A1 reference operands while copying other
/// formula text verbatim. This is lexical translation, with no evaluation.
fn translate(text: &str, dc: i32, dr: i32, defined_columns: &DefinedColumns, sheet: u32) -> String {
    let bytes = text.as_bytes();
    let mut out = String::with_capacity(text.len());
    let mut copied = 0;
    let mut start = 0;
    let mut qualifier = (0, None);
    while let Some(&byte) = bytes.get(start) {
        match byte {
            b'"' | b'\'' => {
                let end = quoted_end(bytes, start, byte);
                if byte == b'\'' && bytes.get(end) == Some(&b'!') {
                    qualifier = (end + 1, Some(&text[start..end]));
                    start = end + 1;
                } else {
                    start = end;
                }
                continue;
            }
            b'[' => {
                start = bracket_end(bytes, start);
                continue;
            }
            _ => {}
        }
        let end = word_end(bytes, start);
        if end == start {
            start += 1;
            continue;
        }
        let colon = skip_whitespace(bytes, end);
        let right_start = if bytes.get(colon) == Some(&b':') {
            skip_whitespace(bytes, colon + 1)
        } else {
            end
        };
        let range_end = word_end(bytes, right_start);
        let token = &text[start..end];
        let already_qualified = text[..start].trim_ascii_end().ends_with('!');
        let right_is_sheet = bytes.get(range_end) == Some(&b'!');
        // MS-XLSX §2.2.2: an unquoted 3-D sheet prefix has a tight
        // colon and one exclamation point. A range between already
        // qualified cells instead has two reference operands to shift.
        if bytes.get(end) == Some(&b'!')
            || (right_is_sheet && colon == end && right_start == colon + 1 && !already_qualified)
        {
            let sheet_prefix = if text[..start].ends_with(']') {
                "["
            } else {
                &text[start..range_end]
            };
            qualifier = (range_end + 1, Some(sheet_prefix));
            start = range_end + 1;
            continue;
        }
        // LOG10 is the built-in whose name is also a valid A1 cell.
        // Other A1-shaped callees are cell-function calls (MS-XLSX §2.2.2).
        let next = bytes.get(end);
        if next != Some(&b'[')
            && !(next == Some(&b'(') && !already_qualified && token.eq_ignore_ascii_case("LOG10"))
        {
            if let Some(first) = Reference::parse(token) {
                let is_cell = first.col.is_some() && first.row.is_some();
                if range_end > right_start && !right_is_sheet {
                    let right = &text[right_start..range_end];
                    // Structured references and cell-function calls are separate operands.
                    let right_is_cell_operand = !matches!(bytes.get(range_end), Some(b'[' | b'('));
                    if let Some(last) =
                        Reference::parse(right).filter(|_| !is_cell || right_is_cell_operand)
                    {
                        // A dollar-marked endpoint cannot be a defined name,
                        // so either absolute column makes this an A1 range.
                        let named_range = match (first.col, last.col) {
                            (Some(left), Some(right))
                                if !is_cell && !left.absolute && !right.absolute =>
                            {
                                let left_scope = if qualifier.0 == start {
                                    qualifier.1
                                } else {
                                    None
                                };
                                defined_columns.contains(left, sheet, left_scope)
                                    || defined_columns.contains(right, sheet, left_scope)
                            }
                            _ => false,
                        };
                        if first.col.is_some() == last.col.is_some()
                            && first.row.is_some() == last.row.is_some()
                            && !named_range
                        {
                            out.push_str(&text[copied..start]);
                            let range_start = out.len();
                            let valid_range = first.write_shifted(token, dc, dr, &mut out) && {
                                out.push_str(&text[end..right_start]);
                                last.write_shifted(right, dc, dr, &mut out)
                            };
                            if !valid_range {
                                // Excel replaces the entire range body when either endpoint is off-grid.
                                out.truncate(range_start);
                                out.push_str("#REF!");
                            }
                            copied = range_end;
                            start = range_end;
                            continue;
                        }
                    }
                }
                if is_cell {
                    out.push_str(&text[copied..start]);
                    if !first.write_shifted(token, dc, dr, &mut out) {
                        out.push_str("#REF!");
                    }
                    copied = end;
                }
            }
        }
        start = end;
    }
    out.push_str(&text[copied..]);
    out
}

#[cfg(test)]
mod tests {
    fn translate(text: &str, dc: i32, dr: i32) -> String {
        super::translate(text, dc, dr, &Default::default(), 0)
    }

    #[test]
    fn shared_formula_shifts_only_reference_operands() {
        let formula = r#"LOG10(A1)+SUM($B2,C$3,$D$4,A1:B2,$A : B,$1 : 2,'A1''s sheet'!B2,S1:S3!C3,[1]R2!D4,Table1[[#This Row],[A1]],A1_Name,売上A1,1E+10)&"A1 ""B2"""#;
        let expected = r#"LOG10(C4)+SUM($B5,E$3,$D$4,C4:D5,$A : D,$1 : 5,'A1''s sheet'!D5,S1:S3!E6,[1]R2!F7,Table1[[#This Row],[A1]],A1_Name,売上A1,1E+10)&"A1 ""B2"""#;
        assert_eq!(translate(formula, 2, 3), expected);
    }

    #[test]
    fn shared_formula_shifts_across_column_letters_and_checks_grid_edges() {
        assert_eq!(
            translate("Z9+XFC1048575+XFD1+A1048576", 1, 1),
            "AA10+XFD1048576+#REF!+#REF!"
        );
        assert_eq!(translate("A1+$A$1+B2", -1, -1), "#REF!+$A$1+A1");
    }

    #[test]
    fn shared_formula_replaces_an_entire_range_when_an_endpoint_leaves_the_grid() {
        assert_eq!(
            translate("Sheet2!A1:B2+A1:B2(C3)", 0, -1),
            "Sheet2!#REF!+#REF!:B1(C2)"
        );
        assert_eq!(
            translate("SUM(A1:B2,B2 : A1,A1:A1,A:B,1:2,B2:C3)", -1, -1),
            "SUM(#REF!,#REF!,#REF!,#REF!,#REF!,A1:B2)"
        );
    }

    #[test]
    fn shared_formula_uses_the_qualified_sheet_for_the_right_range_endpoint() {
        let hi = super::checked_column_ordinal("HI").unwrap();
        let defined_columns = super::DefinedColumns {
            sheets: [(1, [hi].into())].into(),
            sheet_indices: [("sheet2".to_owned(), 1)].into(),
            ..Default::default()
        };
        assert_eq!(
            super::translate("SUM(Sheet2!A:HI,Sheet1!A:HI)", 1, 0, &defined_columns, 0),
            "SUM(Sheet2!A:HI,Sheet1!B:HJ)"
        );
    }

    #[test]
    fn shared_formula_distinguishes_qualified_ranges_names_and_cell_calls() {
        assert_eq!(
            translate("SUM(Sheet2!A1:Sheet2!B2,S1 : S3!C3)+A1?Rate+$A1(B1)", 0, 1),
            "SUM(Sheet2!A2:Sheet2!B3,S2 : S3!C4)+A1?Rate+$A2(B2)"
        );
    }
}
