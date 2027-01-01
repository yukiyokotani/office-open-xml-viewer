//! The cached values of other sheets that conditional-formatting formulas name.

use crate::shared_formula::{Axis, Reference};
use crate::types::*;
use crate::workbook::{resolve_sheet_path, WorkbookShared};
use crate::worksheet_projector::{WorksheetProjectorItem, WorksheetRowProjector};
use crate::XlsxZip;
use ooxml_common::depth::parse_guarded;
use ooxml_common::retained_package::FormatPackage;
use std::collections::HashMap;

/// Library resource policy: the cells of other sheets, and the bytes of their
/// texts, that a worksheet takes along: a small part of what its own model may
/// take. A sheet whose named cells do not fit is left out, which makes the
/// formulas that name it unsupported; neither that nor a limit of the package that
/// reading it would cross is a failure of the worksheet.
const MAX_CELLS: usize = 1 << 17;
const MAX_TEXT_BYTES: usize = 4 << 20;
/// Every cell is looked up in the areas, so they stay few: another one widens the
/// last.
const MAX_AREAS: usize = 32;
/// The last row and column of a sheet.
const LAST: (u32, u32) = (1_048_576, 16_384);
/// In place of how far the references move: to any cell of their sheet.
const ANYWHERE: (u32, u32) = (u32::MAX, 0);

/// The area that the beginning of `text` names. Its relative references stand for
/// all rows and columns from there on that `moves` reaches.
fn area(text: &str, moves: (u32, u32)) -> Option<CellRange> {
    if moves == ANYWHERE {
        return Some(CellRange {
            top: 1,
            left: 1,
            bottom: LAST.0,
            right: LAST.1,
        });
    }
    let end = text
        .find(|c: char| !c.is_ascii_alphanumeric() && c != '$' && c != ':')
        .unwrap_or(text.len());
    let (first, last) = match text[..end].split_once(':') {
        Some((first, last)) => (Reference::parse(first)?, Reference::parse(last)?),
        None => {
            let cell = Reference::parse(&text[..end])?;
            // Without a colon it is a name.
            if cell.col.is_none() || cell.row.is_none() {
                return None;
            }
            (cell, cell)
        }
    };
    let span = |a: Option<Axis>, b: Option<Axis>, by: u32, last: u32| match (a, b) {
        (Some(a), Some(b)) => {
            let end = |x: Axis| x.ordinal + if x.absolute { 0 } else { by };
            (a.ordinal.min(b.ordinal), end(a).max(end(b)).min(last))
        }
        _ => (1, last),
    };
    let (top, bottom) = span(first.row, last.row, moves.0, LAST.0);
    let (left, right) = span(first.col, last.col, moves.1, LAST.1);
    Some(CellRange {
        top,
        left,
        bottom,
        right,
    })
}

fn widen(area: &mut CellRange, by: &CellRange) {
    area.top = area.top.min(by.top);
    area.left = area.left.min(by.left);
    area.bottom = area.bottom.max(by.bottom);
    area.right = area.right.max(by.right);
}

/// The areas of the sheets `folded` that the formulas of the rules name, in
/// themselves, in a text, as INDIRECT may take one, or through defined names. One
/// too many only costs the time to read it.
fn named_areas(
    formats: &[ConditionalFormat],
    names: &[DefinedName],
    folded: &[String],
) -> Vec<Vec<CellRange>> {
    let mut out: Vec<Vec<CellRange>> = folded.iter().map(|_| Vec::new()).collect();
    // Without a qualified name there is nothing to look for. Each is followed
    // once, and once more if it then may lead anywhere.
    let mut names: HashMap<String, (String, bool)> =
        if names.iter().any(|name| name.formula.contains('!')) {
            names
                .iter()
                .map(|name| {
                    (
                        name.name.to_lowercase(),
                        (name.formula.to_lowercase(), false),
                    )
                })
                .collect()
        } else {
            HashMap::new()
        };
    // With each formula, how many rows and columns its references may move: as far as
    // the cells of the rule reach, or anywhere in a name.
    let mut pending: Vec<(String, (u32, u32))> = Vec::new();
    for format in formats {
        let Some(mut all) = format.sqref.first().cloned() else {
            continue;
        };
        for range in &format.sqref {
            widen(&mut all, range);
        }
        let moves = (all.bottom - all.top, all.right - all.left);
        for rule in &format.rules {
            let formulas = match rule {
                CfRule::CellIs { formulas, .. } => formulas.as_slice(),
                CfRule::Expression { formula, .. } => std::slice::from_ref(formula),
                _ => &[],
            };
            for formula in formulas {
                pending.push((formula.to_lowercase(), moves));
            }
        }
    }
    let sheets: HashMap<&str, usize> = folded.iter().map(String::as_str).zip(0..).collect();
    while let Some((formula, mut moves)) = pending.pop() {
        // OFFSET may lead anywhere.
        if formula.contains("offset(") {
            moves = ANYWHERE;
        }
        for word in formula.split(no_name) {
            if moves == ANYWHERE {
                pending.extend(names.remove(word).map(|(formula, _)| (formula, moves)));
            } else if let Some((formula, followed @ false)) = names.get_mut(word) {
                *followed = true;
                pending.push((formula.clone(), LAST));
            }
        }
        for (bang, _) in formula.match_indices('!') {
            let sheet = sheet_before(&formula[..bang]);
            let (Some(&sheet), Some(area)) = (
                sheets.get(sheet.as_str()),
                area(&formula[bang + 1..], moves),
            ) else {
                continue;
            };
            let areas = &mut out[sheet];
            if areas.contains(&area) {
                continue;
            }
            if areas.len() < MAX_AREAS {
                areas.push(area);
            } else {
                widen(&mut areas[MAX_AREAS - 1], &area);
            }
        }
    }
    out
}

/// Whether a character ends a name.
fn no_name(c: char) -> bool {
    c.is_ascii() && !c.is_ascii_alphanumeric() && c != '_' && c != '.'
}

/// The sheet name at the end of `text`, which stands before a `!`.
fn sheet_before(text: &str) -> String {
    let Some(mut rest) = text.strip_suffix('\'') else {
        return text[text.rfind(no_name).map_or(0, |at| at + 1)..].into();
    };
    let end = rest.len();
    // `''` is an apostrophe of the name, which has at most 31 characters.
    for _ in 0..32 {
        let Some(quote) = rest.rfind('\'') else {
            break;
        };
        rest = &rest[..quote];
        match rest.strip_suffix('\'') {
            Some(before) => rest = before,
            None => return text[quote + 1..end].replace("''", "'"),
        }
    }
    String::new()
}

/// The cells with a cached value in some areas of a worksheet part, or None for a
/// part that cannot be read or holds more than `cells` and `bytes` there, which are
/// reduced by what it takes.
fn cached_values(
    archive: &mut XlsxZip,
    part: &str,
    ranges: &[CellRange],
    shared_strings: &[SharedString],
    cells: &mut usize,
    bytes: &mut usize,
) -> Option<Vec<Cell>> {
    let (entry, size) = archive.operation().ok()?.open_optional_entry(part)?;
    let mut projector = WorksheetRowProjector::optional_cached_cells(entry, size);
    let bottom = ranges.iter().map(|range| range.bottom).max()?;
    let mut values = Vec::new();
    let mut left = (*cells, *bytes);
    while let WorksheetProjectorItem::Row(row) = projector.next_item().ok()? {
        // Rows are expected to ascend, as Excel writes them. Finding a later one
        // that does not would take reading the whole sheet.
        if row.row.index > bottom {
            break;
        }
        for cell in row.row.cells {
            if !ranges.iter().any(|range| {
                (range.top..=range.bottom).contains(&cell.row)
                    && (range.left..=range.right).contains(&cell.col)
            }) {
                continue;
            }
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

/// Adds what the rules of the finalized worksheet `own` name of other sheets.
pub(crate) fn load_formula_sheets(
    archive: &mut XlsxZip,
    shared: &WorkbookShared,
    own: &str,
    worksheet: &mut Worksheet,
) {
    let (formats, names) = (&worksheet.conditional_formats, &worksheet.defined_names);
    if formats.is_empty() {
        return;
    }
    let Ok(workbook_rels) = parse_guarded(&shared.rels_xml) else {
        return;
    };
    let shared_strings = shared.shared_strings.as_ref();
    let others: Vec<&SheetMeta> = shared
        .sheets
        .iter()
        .filter(|sheet| sheet.name != own)
        .collect();
    let folded: Vec<String> = others
        .iter()
        .map(|sheet| sheet.name.to_lowercase())
        .collect();
    let (mut cells, mut bytes) = (MAX_CELLS, MAX_TEXT_BYTES);
    let mut out = Vec::new();
    for (sheet, ranges) in others.iter().zip(named_areas(formats, names, &folded)) {
        if ranges.is_empty() {
            continue;
        }
        let cells = resolve_sheet_path(&workbook_rels, &sheet.r_id).and_then(|path| {
            let part = format!("xl/{path}");
            cached_values(
                archive,
                &part,
                &ranges,
                shared_strings,
                &mut cells,
                &mut bytes,
            )
        });
        if let Some(cells) = cells {
            out.push(FormulaSheet {
                name: sheet.name.clone(),
                ranges,
                cells,
            });
        }
    }
    worksheet.formula_sheets = out;
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rule(formula: &str) -> ConditionalFormat {
        ConditionalFormat {
            sqref: vec![CellRange {
                top: 2,
                left: 1,
                bottom: 10,
                right: 2,
            }],
            rules: vec![CfRule::Expression {
                formula: formula.into(),
                dxf_id: None,
                dxf: None,
                priority: 1,
                stop_if_true: false,
            }],
            first_match: false,
        }
    }

    fn found(formula: &str, sheet: &str, names: &[DefinedName]) -> Vec<[u32; 4]> {
        named_areas(&[rule(formula)], names, &[sheet.to_lowercase()])
            .remove(0)
            .into_iter()
            .map(|r| [r.top, r.left, r.bottom, r.right])
            .collect()
    }

    #[test]
    fn finds_the_areas_a_formula_names() {
        for (formula, sheet, expected) in [
            ("A1>Data!$B$1+data!$B$1", "Data", vec![[1, 2, 1, 2]]),
            // A relative reference moves with the cells of the rule.
            ("Übersicht!C2", "Übersicht", vec![[2, 3, 10, 4]]),
            (
                "COUNTIF('It''s a list'!$A:$B,A1)",
                "It's a list",
                vec![[1, 1, LAST.0, 2]],
            ),
            ("SUM(Data!$3:$2)", "Data", vec![[2, 1, 3, LAST.1]]),
            // The rest of the address is not known.
            (r#"INDIRECT("Data!A"&ROW())"#, "Data", vec![]),
            (
                r#"INDIRECT("'My data'!$A$1:$B$9")"#,
                "My data",
                vec![[1, 1, 9, 2]],
            ),
            (
                "'a+a!+a!Name+#REF!+a!$+a!A1B+a!A99999999999+!A1",
                "a",
                vec![],
            ),
            ("Other!A1", "Data", vec![]),
            (
                "OFFSET(Data!$A$1,1,0)",
                "Data",
                vec![[1, 1, LAST.0, LAST.1]],
            ),
        ] {
            assert_eq!(found(formula, sheet, &[]), expected, "{formula}");
        }
        let many: String = (1..100).map(|row| format!("+Data!$A${row}")).collect();
        let areas = found(&many, "Data", &[]);
        assert_eq!(areas.len(), MAX_AREAS);
        assert!((1..100).all(|row| areas.iter().any(|a| a[0] <= row && row <= a[2])));
    }

    #[test]
    fn follows_a_name_again_for_offset() {
        let names = [DefinedName {
            name: "Base".into(),
            formula: "Data!$A$1".into(),
        }];
        for rules in [["OFFSET(Base,1,0)", "Base"], ["Base", "OFFSET(Base,1,0)"]] {
            let areas = named_areas(&rules.map(rule), &names, &["data".into()]);
            assert!(areas[0].iter().any(|area| area.right == LAST.1));
        }
    }

    #[test]
    fn many_sheets_do_not_multiply_the_work() {
        let sheets: Vec<String> = (0..20_000).map(|i| format!("sheet{i}")).collect();
        let formula = "+'x'!$A$1+!$A$1".repeat(20_000);
        let start = std::time::Instant::now();
        let areas = named_areas(&[rule(&formula)], &[], &sheets);
        assert!(areas.iter().all(Vec::is_empty));
        assert!(start.elapsed().as_secs() < 5);
    }

    #[test]
    fn follows_defined_names_once() {
        let name = |name: &str, formula: &str| DefinedName {
            name: name.into(),
            formula: formula.into(),
        };
        let names = [
            name("List", "OFFSET(Base,0,0)+List"),
            name("Base", "Data!$A1"),
            name("Other", "Data!$C$1"),
        ];
        assert_eq!(
            found("COUNTIF(list,A1)", "Data", &names),
            [[1, 1, LAST.0, LAST.1]]
        );
    }
}
