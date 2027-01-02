//! The cached values of other sheets that conditional-formatting formulas name.

use crate::shared_formula::{Axis, Reference};
use crate::types::*;
use crate::workbook::{resolve_sheet_path, WorkbookShared};
use crate::worksheet_projector::{WorksheetProjectorItem, WorksheetRowProjector};
use crate::XlsxZip;
use ooxml_common::depth::parse_guarded;
use ooxml_common::retained_package::FormatPackage;
use std::collections::HashMap;

/// Every cell is looked up in the areas, so they stay few: another one widens the
/// last.
const MAX_AREAS: usize = 32;
/// The last row and column of a sheet.
const LAST: (u32, u32) = (1_048_576, 16_384);
/// In place of how far the references move: to any cell of their sheet.
const ANYWHERE: (u32, u32) = (u32::MAX, 0);

/// The rows or the columns that a reference may take while it moves: it begins
/// between `first` and `start`, ends at `last` at the latest, and has up to `size`.
struct Span {
    first: u32,
    start: u32,
    last: u32,
    size: u32,
}

/// The rows and the columns of the reference that the beginning of `text` is. Its
/// relative parts stand for all rows and columns from there on that `moves` reaches.
fn spans(text: &str, moves: (u32, u32)) -> Option<(Span, Span)> {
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
            let end = |x: Axis| (x.ordinal + if x.absolute { 0 } else { by }).min(last);
            let first = a.ordinal.min(b.ordinal);
            let end_of_all = end(a).max(end(b));
            Span {
                first,
                start: end(a).min(end(b)),
                last: end_of_all,
                size: 1 + if a.absolute == b.absolute {
                    a.ordinal.abs_diff(b.ordinal)
                } else {
                    end_of_all - first
                },
            }
        }
        _ => Span {
            first: 1,
            start: 1,
            last,
            size: last,
        },
    };
    Some((
        span(first.row, last.row, moves.0, LAST.0),
        span(first.col, last.col, moves.1, LAST.1),
    ))
}

/// The area that the beginning of `text` names.
fn area(text: &str, moves: (u32, u32)) -> Option<CellRange> {
    if moves == ANYWHERE {
        return Some(CellRange {
            top: 1,
            left: 1,
            bottom: LAST.0,
            right: LAST.1,
        });
    }
    let (rows, cols) = spans(text, moves)?;
    Some(CellRange {
        top: rows.first,
        left: cols.first,
        bottom: rows.last,
        right: cols.last,
    })
}

/// The first and the third argument of each SUMIF and AVERAGEIF that has three.
fn resized_targets(formula: &str) -> Vec<(&str, &str)> {
    struct Group<'a> {
        call: bool,
        from: usize,
        args: Vec<&'a str>,
    }
    let mut out = Vec::new();
    let mut groups: Vec<Group> = Vec::new();
    let mut quote = None;
    for (at, byte) in formula.bytes().enumerate() {
        if quote.is_some() {
            quote = quote.filter(|&open| open != byte);
            continue;
        }
        match byte {
            b'"' | b'\'' => quote = Some(byte),
            b'(' | b'[' | b'{' => groups.push(Group {
                call: byte == b'('
                    && ["sumif", "averageif"]
                        .iter()
                        .any(|name| formula[..at].ends_with(name)),
                from: at + 1,
                args: Vec::new(),
            }),
            b',' => {
                if let Some(group) = groups.last_mut().filter(|group| group.call) {
                    group.args.push(&formula[group.from..at]);
                    group.from = at + 1;
                }
            }
            b')' | b']' | b'}' => {
                if let Some(Group { call, from, args }) = groups.pop() {
                    if let (true, [range, _]) = (call, args.as_slice()) {
                        out.push((*range, &formula[from..at]));
                    }
                }
            }
            _ => {}
        }
    }
    out
}

/// A defined name: its formula, and how far its references have been followed.
struct Name {
    formula: String,
    followed: Followed,
}
#[derive(Clone, Copy, PartialEq, PartialOrd)]
enum Followed {
    No,
    Once,
    Anywhere,
}

/// The sheet and the cells of an argument that is a reference or a name for one.
fn reference<'a>(
    mut text: &'a str,
    mut moves: (u32, u32),
    names: &'a HashMap<String, Name>,
) -> Option<(&'a str, Span, Span)> {
    // A name may stand for another one.
    for _ in 0..8 {
        text = text.trim_matches(|c: char| c == '(' || c == ')' || c.is_ascii_whitespace());
        let (sheet, cells) = text.rsplit_once('!').unwrap_or(("", text));
        // Of a computed argument the cells are not resized.
        if sheet.contains('(') && !sheet.starts_with('\'') {
            return None;
        }
        if let Some((rows, cols)) = spans(cells, moves) {
            return Some((sheet, rows, cols));
        }
        text = &names.get(text)?.formula;
        moves = LAST;
    }
    None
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
    let mut names: HashMap<String, Name> = if names.iter().any(|name| name.formula.contains('!')) {
        names
            .iter()
            .map(|name| {
                let formula = name.formula.to_lowercase();
                let followed = Followed::No;
                (name.name.to_lowercase(), Name { formula, followed })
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
        let (follow, reach) = if moves == ANYWHERE {
            (Followed::Anywhere, moves)
        } else {
            (Followed::Once, LAST)
        };
        for word in formula.split(no_name) {
            if let Some(name) = names.get_mut(word).filter(|name| name.followed < follow) {
                name.followed = follow;
                pending.push((name.formula.clone(), reach));
            }
        }
        let mut add = |before: &str, area: Option<CellRange>| {
            let (Some(&sheet), Some(area)) = (sheets.get(sheet_before(before).as_str()), area)
            else {
                return;
            };
            let areas = &mut out[sheet];
            if areas.contains(&area) {
                return;
            }
            if areas.len() < MAX_AREAS {
                areas.push(area);
            } else {
                widen(&mut areas[MAX_AREAS - 1], &area);
            }
        };
        for (bang, _) in formula.match_indices('!') {
            add(&formula[..bang], area(&formula[bang + 1..], moves));
        }
        if moves == ANYWHERE {
            continue;
        }
        // ECMA-376 §18.17.7.307 and .21: the cells that are added up begin where the
        // third argument does and are as many as those of the first one.
        for (range, target) in resized_targets(&formula) {
            let (Some((_, height, width)), Some((sheet, top, left))) = (
                reference(range, moves, &names),
                reference(target, moves, &names),
            ) else {
                continue;
            };
            let resized = CellRange {
                top: top.first,
                left: left.first,
                bottom: (top.start + height.size - 1).min(LAST.0),
                right: (left.start + width.size - 1).min(LAST.1),
            };
            add(sheet, Some(resized));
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

/// Lists the areas of other sheets that the rules of the finalized worksheet `own`
/// name. Their cells are read on demand ([`read_formula_cells`]): only evaluating the
/// rules needs them, and worksheets that name the same sheet share them.
pub(crate) fn name_formula_sheets(shared: &WorkbookShared, own: &str, worksheet: &mut Worksheet) {
    let (formats, names) = (&worksheet.conditional_formats, &worksheet.defined_names);
    if formats.is_empty() {
        return;
    }
    let others = || shared.sheets.iter().filter(|sheet| sheet.name != own);
    let folded: Vec<String> = others().map(|sheet| sheet.name.to_lowercase()).collect();
    worksheet.formula_sheets = others()
        .zip(named_areas(formats, names, &folded))
        .filter(|(_, ranges)| !ranges.is_empty())
        .map(|(sheet, ranges)| FormulaSheet {
            name: sheet.name.clone(),
            ranges,
        })
        .collect();
}

/// What to read of a sheet: the cells in the areas `[top, left, bottom, right]`, up to
/// a number and a length of their texts, or all its cells if there is room for them.
pub(crate) struct FormulaCellsRequest<'a> {
    pub name: &'a str,
    pub ranges: &'a [[u32; 4]],
    pub all: bool,
    pub cells: usize,
    pub text_bytes: usize,
}

#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct FormulaCells {
    /// Absent if there is no room for the cells in the areas.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cells: Option<Vec<Cell>>,
    pub text_bytes: usize,
    pub all: bool,
}

/// The JSON of `FormulaCells` without room.
pub(crate) const NO_ROOM: &[u8] = br#"{"textBytes":0,"all":false}"#;

/// Reads the cells with a cached value of a sheet, or nothing if that is not possible,
/// which is no failure of the workbook: neither a part that cannot be read nor one that
/// would cross a limit of the package.
pub(crate) fn read_formula_cells(
    archive: &mut XlsxZip,
    shared: &WorkbookShared,
    request: &FormulaCellsRequest,
) -> Option<FormulaCells> {
    let sheet = shared.sheets.iter().find(|s| s.name == request.name)?;
    let rels = parse_guarded(&shared.rels_xml).ok()?;
    let part = format!("xl/{}", resolve_sheet_path(&rels, &sheet.r_id)?);
    cached_values(archive, &part, request, shared.shared_strings.as_ref())
}

fn cached_values(
    archive: &mut XlsxZip,
    part: &str,
    wanted: &FormulaCellsRequest,
    shared_strings: &[SharedString],
) -> Option<FormulaCells> {
    let (entry, size) = archive.operation().ok()?.open_optional_entry(part)?;
    let mut projector = WorksheetRowProjector::optional_cached_cells(entry, size);
    let named = |cell: &Cell| {
        wanted.ranges.iter().any(|&[top, left, bottom, right]| {
            (top..=bottom).contains(&cell.row) && (left..=right).contains(&cell.col)
        })
    };
    let bottom = wanted.ranges.iter().map(|range| range[2]).max()?;
    let length = |cell: &Cell| match &cell.value {
        CellValue::Text { text, .. } => text.len(),
        _ => 0,
    };
    let mut all = wanted.all;
    let mut values: Vec<Cell> = Vec::new();
    let mut text_bytes = 0;
    while let WorksheetProjectorItem::Row(row) = projector.next_item().ok()? {
        // Rows are expected to ascend, as Excel writes them. Finding a later one
        // that does not would take reading the whole sheet.
        if !all && row.row.index > bottom {
            break;
        }
        for cell in row.row.cells {
            if !all && !named(&cell) {
                continue;
            }
            let value = match cell.value {
                CellValue::Empty => continue,
                CellValue::Shared { si } => text(shared_strings.get(si)?.text.clone()),
                CellValue::Text { text: content, .. } => text(content),
                value => value,
            };
            let value = Cell {
                col: cell.col,
                row: cell.row,
                value,
                ..Cell::default()
            };
            text_bytes += length(&value);
            values.push(value);
            let too_many = |cells: usize, bytes| cells > wanted.cells || bytes > wanted.text_bytes;
            if all && too_many(values.len(), text_bytes) {
                all = false;
                values.retain(named);
                text_bytes = values.iter().map(length).sum();
            }
            if too_many(values.len(), text_bytes) {
                return Some(FormulaCells {
                    cells: None,
                    text_bytes: 0,
                    all: false,
                });
            }
        }
    }
    Some(FormulaCells {
        cells: Some(values),
        text_bytes,
        all,
    })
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
            // As many cells from there on as the first argument has.
            (
                "SUMIF(Data!$A$1:$A$9,\"(,\",Data!$B$1)",
                "Data",
                vec![[1, 1, 9, 1], [1, 2, 1, 2], [1, 2, 9, 2]],
            ),
            (
                "averageif($A:$B, 1, ('My data'!C2) )",
                "My data",
                vec![[2, 3, 10, 4], [2, 3, LAST.0, 5]],
            ),
            (
                "SUMIF($A1:$A$5,1,IF(A1,SUMIF(A1:B3,{1,2},Data!$C$1:$D$3)))",
                "Data",
                vec![[1, 3, 3, 4]],
            ),
            ("SUMIFS(Data!$B$1,$A$1:$A$9,1)", "Data", vec![[1, 2, 1, 2]]),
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
    fn resizes_the_cells_of_defined_names() {
        let name = |name: &str, formula: &str| DefinedName {
            name: name.into(),
            formula: formula.into(),
        };
        let names = [
            name("Keys", "Other!$A$1:$B$4"),
            name("Sums", "First"),
            name("First", "Data!$C$2"),
        ];
        for formulas in [
            vec!["SUMIF(Keys,1,Sums)"],
            vec!["SUMIF(Keys,1,Sums)", "OFFSET(Keys,1,0)"],
        ] {
            let formats: Vec<_> = formulas.into_iter().map(rule).collect();
            let areas = named_areas(&formats, &names, &["data".into()]).remove(0);
            assert!(areas
                .iter()
                .any(|r| [r.top, r.left, r.bottom, r.right] == [2, 3, 5, 4]));
        }
    }

    #[test]
    fn many_sheets_do_not_multiply_the_work() {
        let sheets: Vec<String> = (0..20_000).map(|i| format!("sheet{i}")).collect();
        let formula = "+'x'!$A$1+!$A$1".repeat(20_000)
            + &"sumif(".repeat(20_000)
            + &",1,x!a1)".repeat(20_000);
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
