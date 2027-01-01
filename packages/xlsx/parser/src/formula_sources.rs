//! The cached values of other sheets that conditional-formatting formulas name.

use crate::types::*;
use crate::workbook::resolve_sheet_path;
use crate::worksheet_projector::{WorksheetProjectorItem, WorksheetRowProjector};
use crate::XlsxZip;
use ooxml_common::retained_package::FormatPackage;
use std::collections::HashSet;

/// Library resource policy: the cells of other sheets, and the bytes of their
/// texts, that a worksheet takes along: a small part of what its own model may
/// take. A sheet that does not fit is left out, which makes the formulas that
/// name it unsupported; it is no failure of the worksheet. A limit of the
/// package that reading one exceeds is one, as for every other part.
const MAX_CELLS: usize = 1 << 17;
const MAX_TEXT_BYTES: usize = 4 << 20;

fn is_name_char(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.') || !c.is_ascii()
}

/// The sheet names before a `!` of a formula or of a text in it, folded: an
/// INDIRECT may name a sheet too. One too many only costs the time to read it.
fn qualifiers(formula: &str, out: &mut HashSet<String>) {
    for (bang, _) in formula.match_indices('!') {
        let before = &formula[..bang];
        let name = match before.strip_suffix('\'') {
            // `''` is an apostrophe of a quoted name.
            Some(quoted) => {
                let mut start = quoted.len();
                while let Some(at) = quoted[..start].rfind('\'') {
                    if !quoted[..at].ends_with('\'') {
                        start = at + 1;
                        break;
                    }
                    start = at - 1;
                }
                quoted[start..].replace("''", "'")
            }
            None => before[before.rfind(|c| !is_name_char(c)).map_or(0, |at| {
                at + before[at..].chars().next().map_or(1, char::len_utf8)
            })..]
                .to_string(),
        };
        out.insert(name.to_lowercase());
    }
}

fn rule_formulas(rule: &CfRule) -> Vec<&str> {
    match rule {
        CfRule::CellIs { formulas, .. } => formulas.iter().map(String::as_str).collect(),
        CfRule::Expression { formula, .. } => vec![formula],
        CfRule::ColorScale {
            stops,
            active_formula,
            ..
        } => stops
            .iter()
            .filter_map(|stop| stop.value.as_deref())
            .chain(active_formula.as_deref())
            .collect(),
        CfRule::DataBar {
            min,
            max,
            active_formula,
            ..
        } => [min, max]
            .into_iter()
            .filter_map(|cfvo| cfvo.value.as_deref())
            .chain(active_formula.as_deref())
            .collect(),
        CfRule::IconSet {
            cfvos,
            active_formula,
            ..
        } => cfvos
            .iter()
            .filter_map(|cfvo| cfvo.value.as_deref())
            .chain(active_formula.as_deref())
            .collect(),
        _ => Vec::new(),
    }
}

/// The folded names of the sheets that the formulas of the rules name, in
/// themselves or through defined names.
fn named_sheets(formats: &[ConditionalFormat], names: &[DefinedName]) -> HashSet<String> {
    let mut sheets = HashSet::new();
    let mut pending: Vec<&str> = formats
        .iter()
        .flat_map(|format| format.rules.iter().flat_map(rule_formulas))
        .collect();
    // Without a qualified name there is nothing to look for.
    let mut names: Vec<(String, &str)> = if names.iter().any(|name| name.formula.contains('!')) {
        names
            .iter()
            .map(|name| (name.name.to_lowercase(), name.formula.as_str()))
            .collect()
    } else {
        Vec::new()
    };
    while !pending.is_empty() {
        let mut words = HashSet::new();
        for formula in std::mem::take(&mut pending) {
            qualifiers(formula, &mut sheets);
            if !names.is_empty() {
                words.extend(
                    formula
                        .split(|c| !is_name_char(c))
                        .filter(|word| !word.is_empty())
                        .map(str::to_lowercase),
                );
            }
        }
        // Each name is followed once.
        names.retain(|(name, formula)| {
            let mentioned = words.contains(name);
            if mentioned {
                pending.push(formula);
            }
            !mentioned
        });
    }
    sheets
}

/// The cells with a cached value of a worksheet part, or None for a part that
/// cannot be read or holds more than `cells` and `bytes`, which are reduced by
/// what it takes.
fn cached_values(
    archive: &mut XlsxZip,
    part: &str,
    shared_strings: &[SharedString],
    cells: &mut usize,
    bytes: &mut usize,
) -> Option<Vec<Cell>> {
    let entry = archive.operation().ok()?.open_entry(part).ok()?;
    let mut projector = WorksheetRowProjector::cached_cells(entry).ok()?;
    let mut values = Vec::new();
    let mut left = (*cells, *bytes);
    while let WorksheetProjectorItem::Row(row) = projector.next_item().ok()? {
        for cell in row.row.cells {
            let value = match cell.value {
                CellValue::Empty => continue,
                CellValue::Shared { si } => text(shared_strings.get(si)?.text.clone()),
                CellValue::Text { text: content, .. } => text(content),
                value => value,
            };
            if let CellValue::Text { text, .. } = &value {
                left.1 = left.1.checked_sub(text.len())?;
            }
            left.0 = left.0.checked_sub(1)?;
            values.push(Cell {
                col: cell.col,
                row: cell.row,
                value,
                ..Cell::default()
            });
        }
    }
    (*cells, *bytes) = left;
    Some(values)
}

fn text(text: String) -> CellValue {
    CellValue::Text {
        text,
        runs: None,
        phonetic_runs: Vec::new(),
        phonetic_pr: None,
        explicit_breaks: false,
    }
}

/// The sheets other than `own` that the rules of a worksheet name.
pub(crate) fn load_formula_sheets(
    archive: &mut XlsxZip,
    formats: &[ConditionalFormat],
    names: &[DefinedName],
    own: &str,
    sheets: &[SheetMeta],
    workbook_rels: &roxmltree::Document<'_>,
    shared_strings: &[SharedString],
) -> Vec<FormulaSheet> {
    if formats.is_empty() {
        return Vec::new();
    }
    let named = named_sheets(formats, names);
    if named.is_empty() {
        return Vec::new();
    }
    let (mut cells, mut bytes) = (MAX_CELLS, MAX_TEXT_BYTES);
    sheets
        .iter()
        .filter(|sheet| sheet.name != own && named.contains(&sheet.name.to_lowercase()))
        .filter_map(|sheet| {
            let part = format!("xl/{}", resolve_sheet_path(workbook_rels, &sheet.r_id)?);
            Some(FormulaSheet {
                name: sheet.name.clone(),
                cells: cached_values(archive, &part, shared_strings, &mut cells, &mut bytes)?,
            })
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn names_in(formula: &str) -> Vec<String> {
        let mut out = HashSet::new();
        qualifiers(formula, &mut out);
        let mut out: Vec<String> = out.into_iter().collect();
        out.sort();
        out
    }

    #[test]
    fn finds_the_sheets_a_formula_names() {
        assert_eq!(names_in("A1>Data!$B$1+Übersicht!A1"), ["data", "übersicht"]);
        assert_eq!(
            names_in("COUNTIF('It''s a list'!A:A,A1)+'''q'!A1"),
            ["'q", "it's a list"]
        );
        assert_eq!(names_in(r#"INDIRECT("'My data'!A"&ROW())"#), ["my data"]);
        assert_eq!(names_in("'a"), Vec::<String>::new());
    }

    #[test]
    fn follows_defined_names_once() {
        let name = |name: &str, formula: &str| DefinedName {
            name: name.into(),
            formula: formula.into(),
        };
        let names = [
            name("List", "OFFSET(Base,0,0)+List"),
            name("Base", "Data!$A$1"),
            name("Other", "Unused!$A$1"),
        ];
        let formats = [ConditionalFormat {
            sqref: Vec::new(),
            rules: vec![CfRule::Expression {
                formula: "COUNTIF(list,A1)".into(),
                dxf_id: None,
                dxf: None,
                priority: 1,
                stop_if_true: false,
            }],
            first_match: false,
        }];
        assert_eq!(
            named_sheets(&formats, &names),
            HashSet::from(["data".to_string()])
        );
    }
}
