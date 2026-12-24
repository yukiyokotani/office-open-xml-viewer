//! Workbook part: sheet list, date system, defined names, theme and the parts
//! shared by every sheet.

use crate::chart::ChartNumberFormatCache;
use crate::package::{read_zip_entry_head, XlsxZip};
use crate::rels::{find_internal_rel_target_by_type, resolve_zip_path};
use crate::shared_formula::DefinedColumns;
use crate::shared_strings::{mark_run_colors, read_shared_strings};
use crate::styles;
use crate::styles::{parse_styles, DefaultFont};
use crate::types::*;
use ooxml_common::depth::parse_guarded;
use ooxml_common::ns::{attr_ns, is_x_ns, relationships};
use ooxml_common::retained_package::{read_zip_string, FormatPackage};
use ooxml_common::spreadsheet_color::resolve_color_attrs;
use ooxml_common::xstring::{xstring, xstring_attr};
use std::rc::Rc;

pub(crate) const STYLES_PART: &str = "xl/styles.xml";
const SHARED_STRINGS_PART: &str = "xl/sharedStrings.xml";

/// The part that the workbook's `kind` relationship names (ECMA-376 §12.3). The
/// usual name serves when no relationship leads to a part, as for files that
/// omit it. `None`: no relationship and no part. A name without a part: only
/// declared.
fn workbook_part(
    archive: &XlsxZip,
    rels: &std::collections::BTreeMap<String, ooxml_common::rels::RelTarget>,
    kind: &str,
    usual_name: &str,
) -> Option<String> {
    let exists = |name: &String| archive.index_for_name(name).is_some();
    let declared: Vec<String> = rels
        .values()
        .filter(|rel| rel.mode == ooxml_common::rels::TargetMode::Internal)
        .filter(|rel| {
            rel.relationship_type
                .as_deref()
                .is_some_and(|value| is_office_relationship_type(value, kind))
        })
        .map(|rel| rel.resolve_part("xl/workbook.xml"))
        // A target that is no part name still declares the part.
        .map(|name| name.unwrap_or_else(|| usual_name.to_owned()))
        .collect();
    let usual = Some(usual_name.to_owned()).filter(exists);
    let found = declared.iter().find(|name| exists(name)).cloned();
    found.or(usual).or_else(|| declared.into_iter().next())
}

/// Workbook-level parts that every worksheet projection needs but that do NOT change
/// between sheets: the workbook.xml / workbook.xml.rels source strings, the
/// resolved sheet list, the theme palette, and the shared-string table.
///
/// Building these is the bulk of a sheet parse's fixed cost — `sharedStrings.xml`
/// in particular is decompressed and walked in full. The stateful `XlsxArchive`
/// builds them once and reuses them for every worksheet cursor.
///
/// The XML is kept as owned `String`s rather than as `roxmltree::Document`s: a
/// `Document` borrows its source, so it can't be cached across calls, but
/// re-parsing the small workbook.xml / rels strings from memory (no zip inflate)
/// is negligible next to re-decompressing + re-walking sharedStrings/theme.
pub(crate) struct WorkbookShared {
    pub(crate) workbook_xml: String,
    pub(crate) rels_xml: String,
    pub(crate) sheets: Vec<SheetMeta>,
    pub(crate) defined_columns: Rc<DefinedColumns>,
    pub(crate) theme_colors: Rc<[String]>,
    /// DrawingML `fmtScheme`, parsed once per workbook and reused by every
    /// sheet's shape tree. Keeping the complete recipes avoids the previous
    /// per-sheet theme re-inflate and width-only `lnStyleLst` projection.
    pub(crate) theme_format_scheme: Rc<ooxml_common::theme::ThemeFormatScheme>,
    pub(crate) theme_format_scheme_present: bool,
    /// Image relationships owned by the workbook theme part. Chart Style
    /// `fillRef` recipes resolve `blipFill` rIds in this scope, not in the
    /// chart or style part.
    pub(crate) theme_chart_images: Rc<ooxml_common::chart::ChartImageRelationships>,
    /// Workbook theme `(majorFont.latin, minorFont.latin)` Latin faces
    /// (§20.1.4.2). Chart-text fallback font (CH10).
    pub(crate) theme_fonts: (Option<String>, Option<String>),
    pub(crate) theme_japanese_fonts: (Option<String>, Option<String>),
    /// Lightweight style projections used while materializing sheets. Full
    /// workbook styles stay owned by the full-parse path instead of being
    /// retained and deeply cloned here.
    pub(crate) default_font: DefaultFont,
    /// The Normal cell style font's point size (row-height baseline).
    pub(crate) normal_font_size: Option<f64>,
    /// The Normal cell style font's authored color key (see
    /// `styles::normal_font_color_key`); marks rich-text runs' own colors.
    pub(crate) normal_font_color: Option<Option<String>>,
    pub(crate) chart_number_formats: ChartNumberFormatCache,
    pub(crate) shared_strings: Rc<[SharedString]>,
    /// #773: a part-tagged degradation error set when the shared string table was
    /// declared but missing, or present but corrupt (either blanks every string
    /// cell across all sheets). `None` when the part read cleanly or is
    /// legitimately absent. Surfaced onto the workbook index's `parse_error` so the loss is
    /// visible rather than silent, without taking any sheet down.
    shared_strings_error: Option<String>,
    /// Workbook date system (`<workbookPr date1904>`, ECMA-376 §18.2.28).
    /// `true` = 1904 date system. Parsed once here and denormalized onto every
    /// worksheet so the renderer/cell formatter can resolve serial dates
    /// without a back-reference to the workbook.
    pub(crate) date1904: bool,
}

#[derive(Default)]
struct XlsxThemeData {
    colors: Vec<String>,
    format_scheme: ooxml_common::theme::ThemeFormatScheme,
    format_scheme_present: bool,
    fonts: (Option<String>, Option<String>),
    japanese_fonts: (Option<String>, Option<String>),
    chart_images: ooxml_common::chart::ChartImageRelationships,
}

impl XlsxThemeData {
    fn load(archive: &mut XlsxZip, workbook_rels_xml: &str) -> Self {
        let Some(target) = find_internal_rel_target_by_type(workbook_rels_xml, "/theme") else {
            // Zero Theme parts is valid (§14.2.7). Keep declared font names
            // when no theme resolves their major/minor scheme (§18.8.35);
            // do not inject an application/locale theme. Font substitution
            // for unavailable faces (§18.8.29) remains a rendering decision.
            return Self::default();
        };
        let theme_path = resolve_zip_path("xl/workbook.xml", &target);
        let Ok(xml) = read_zip_string(archive, &theme_path) else {
            return Self {
                format_scheme_present: true,
                ..Self::default()
            };
        };
        let mut theme = Self::parse(&xml);
        let rels_path = ooxml_common::rels::relationship_part_path(&theme_path);
        if let Ok(rels_xml) = read_zip_string(archive, &rels_path) {
            theme.chart_images.insert_part_relationships(
                ooxml_common::chart::ChartImageSource::Theme,
                &theme_path,
                &rels_xml,
            );
        }
        theme
    }

    fn parse(xml: &str) -> Self {
        let colors = ooxml_common::theme::ThemeColorScheme::parse(xml)
            .slots_in_order()
            .into_iter()
            .flatten()
            .map(|hex| format!("#{}", hex.to_uppercase()))
            .collect();
        let theme_fonts = ooxml_common::theme::ThemeFonts::parse(xml);
        let japanese_fonts = (
            theme_fonts
                .major
                .typeface_for_script("Jpan")
                .map(str::to_owned),
            theme_fonts
                .minor
                .typeface_for_script("Jpan")
                .map(str::to_owned),
        );
        Self {
            colors,
            format_scheme: ooxml_common::theme::ThemeFormatScheme::parse(xml),
            format_scheme_present: true,
            fonts: (theme_fonts.major.latin, theme_fonts.minor.latin),
            japanese_fonts,
            chart_images: ooxml_common::chart::ChartImageRelationships::default(),
        }
    }
}

impl WorkbookShared {
    /// Read + parse the workbook-level shared parts from an opened archive.
    ///
    /// `workbook.xml` is mandatory (a workbook without it is unparseable), but
    /// `workbook.xml.rels` is read leniently (empty on absence): the original
    /// `parse_xlsx` tolerated a missing rels part (tab colors skipped), while
    /// worksheet projection requires it — so the mandatory-rels enforcement stays in
    /// `parse_sheet_with`, where an empty rels string fails `resolve_sheet_path`
    /// exactly as the old `?` on the rels read did.
    pub(crate) fn load(archive: &mut XlsxZip) -> Result<WorkbookShared, String> {
        let (shared, _) = Self::load_impl(archive, false)?;
        Ok(shared)
    }

    pub(crate) fn load_with_styles(
        archive: &mut XlsxZip,
    ) -> Result<(WorkbookShared, Result<Styles, String>), String> {
        let (shared, styles) = Self::load_impl(archive, true)?;
        Ok((shared, styles.expect("full style loading requested")))
    }

    fn load_impl(
        archive: &mut XlsxZip,
        include_full_styles: bool,
    ) -> Result<(WorkbookShared, Option<Result<Styles, String>>), String> {
        let workbook_xml = read_zip_string(archive, "xl/workbook.xml")?;
        let (sheets, defined_columns, date1904) = {
            let wb_doc = parse_guarded(&workbook_xml).map_err(|e| e.to_string())?;
            let sheets = parse_workbook_sheets(&wb_doc);
            let defined_columns = Rc::new(DefinedColumns::read(&wb_doc, &sheets));
            (sheets, defined_columns, parse_workbook_date1904(&wb_doc))
        };
        let rels_xml = read_zip_string(archive, "xl/_rels/workbook.xml.rels").unwrap_or_default();
        let rels = ooxml_common::rels::parse_rels(&rels_xml);
        archive.styles_part = workbook_part(archive, &rels, "styles", STYLES_PART);
        let strings_part = workbook_part(archive, &rels, "sharedStrings", SHARED_STRINGS_PART);
        let theme = XlsxThemeData::load(archive, &rels_xml);
        let theme_colors: Rc<[String]> = theme.colors.into();
        let theme_format_scheme = Rc::new(theme.format_scheme);
        let theme_format_scheme_present = theme.format_scheme_present;
        let theme_fonts = theme.fonts;
        let theme_japanese_fonts = theme.japanese_fonts;
        let theme_chart_images = Rc::new(theme.chart_images);
        let ((default_font, normal_font_size), normal_font_color, chart_number_formats, styles) =
            if include_full_styles {
                match parse_styles(archive, theme_colors.as_ref()) {
                    Ok(parsed) => (
                        (parsed.default_font, parsed.normal_font_size),
                        parsed.normal_font_color,
                        parsed.chart_number_formats,
                        Some(Ok(parsed.styles)),
                    ),
                    Err(error) => (
                        ((None, None, false, false, Default::default()), None),
                        None,
                        ChartNumberFormatCache::default(),
                        Some(Err(error)),
                    ),
                }
            } else {
                match styles::parse_style_projection(archive) {
                    Ok(parsed) => (
                        (parsed.default_font, parsed.normal_font_size),
                        parsed.normal_font_color,
                        parsed.chart_number_formats,
                        None,
                    ),
                    Err(_) => (
                        ((None, None, false, false, Default::default()), None),
                        None,
                        ChartNumberFormatCache::default(),
                        None,
                    ),
                }
            };
        let (mut shared_strings, shared_strings_error) =
            read_shared_strings(archive, strings_part.as_deref(), theme_colors.as_ref());
        for string in &mut shared_strings {
            mark_run_colors(string.runs.as_deref_mut(), normal_font_color.as_ref());
        }
        Ok((
            WorkbookShared {
                workbook_xml,
                rels_xml,
                sheets,
                defined_columns,
                theme_colors,
                theme_format_scheme,
                theme_format_scheme_present,
                theme_chart_images,
                theme_fonts,
                theme_japanese_fonts,
                default_font,
                normal_font_size,
                normal_font_color,
                chart_number_formats,
                shared_strings: shared_strings.into(),
                shared_strings_error,
                date1904,
            },
            styles,
        ))
    }
}

/// Parse one worksheet from an opened archive, reusing already-loaded
/// [`WorkbookShared`] parts. Native MCP materialization and the cursor projection
/// both use this implementation, so worksheet semantics have one source.
///
/// `wb_doc` / `rels_doc` are re-parsed here from the cached source strings (cheap
/// in-memory roxmltree parses, no zip inflate) because a `roxmltree::Document`
/// borrows its input and so can't be stored in `WorkbookShared`.
/// Effective `<col>` default style per 1-based column (index 0 unused):
/// the LAST declaration covering a column wins (ECMA-376 §18.3.1.13). Ranges
/// are painted newest-first and each column is painted once, skipping
/// already-painted spans, so the work is linear in columns plus declarations
/// however many declarations overlap. Empty when no column carries a style.
pub(crate) fn last_column_style_by_column(
    ranges: &[crate::types::ColumnStyleRange],
) -> Vec<Option<u32>> {
    const MAX_COLUMN: usize = 16_384;
    if ranges.is_empty() {
        return Vec::new();
    }
    let mut styles = vec![None; MAX_COLUMN + 1];
    // next_unpainted[c]: the first unpainted column >= c (MAX_COLUMN + 1 = none).
    let mut next_unpainted: Vec<usize> = (0..=MAX_COLUMN + 1).collect();
    fn find(next: &mut [usize], column: usize) -> usize {
        let mut root = column;
        while next[root] != root {
            root = next[root];
        }
        let mut current = column;
        while next[current] != root {
            let following = next[current];
            next[current] = root;
            current = following;
        }
        root
    }
    for range in ranges.iter().rev() {
        let max = (range.max as usize).min(MAX_COLUMN);
        let mut column = find(&mut next_unpainted, (range.min as usize).max(1));
        while column <= max {
            styles[column] = Some(range.style_index);
            next_unpainted[column] = column + 1;
            column = find(&mut next_unpainted, column + 1);
        }
    }
    styles
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum SheetPartKind {
    Worksheet,
    ChartSheet,
    DialogSheet,
}

pub(crate) fn resolve_sheet_part_kind(doc: &roxmltree::Document, r_id: &str) -> SheetPartKind {
    const PACKAGE_RELATIONSHIPS: &str =
        "http://schemas.openxmlformats.org/package/2006/relationships";
    let relationship_type = doc.descendants().find_map(|node| {
        (node.is_element()
            && node.tag_name().name() == "Relationship"
            && node.tag_name().namespace() == Some(PACKAGE_RELATIONSHIPS)
            && node.attribute("Id") == Some(r_id))
        .then(|| node.attribute("Type"))
        .flatten()
    });
    match relationship_type {
        Some(value) if is_office_relationship_type(value, "chartsheet") => {
            SheetPartKind::ChartSheet
        }
        Some(value) if is_office_relationship_type(value, "dialogsheet") => {
            SheetPartKind::DialogSheet
        }
        _ => SheetPartKind::Worksheet,
    }
}

fn is_office_relationship_type(value: &str, local_name: &str) -> bool {
    [relationships::TRANSITIONAL, relationships::STRICT]
        .into_iter()
        .any(|base| {
            value
                .strip_prefix(base)
                .and_then(|suffix| suffix.strip_prefix('/'))
                == Some(local_name)
        })
}

pub(crate) fn parse_xlsx_inner_with(
    archive: &mut XlsxZip,
    shared: &WorkbookShared,
    styles: Result<Styles, String>,
) -> Result<ParsedWorkbook, String> {
    let theme_colors = shared.theme_colors.as_ref();
    let styles = styles?;

    // Surface each sheet's tab color (`<sheetPr><tabColor>`) on the workbook
    // sheet list so the viewer can paint every tab up front. `<sheetPr>` is the
    // first child of `<worksheet>` (ECMA-376 §18.3.1.99 element order), so a
    // small head read of each sheet entry is enough — we never decompress the
    // (potentially huge) `<sheetData>` body just to read the tab color.
    let mut sheets = shared.sheets.clone();
    if let Ok(rels_doc) = parse_guarded(&shared.rels_xml) {
        for sheet in sheets.iter_mut() {
            let Some(path) = resolve_sheet_path(&rels_doc, &sheet.r_id) else {
                continue;
            };
            let Ok(head) = read_zip_entry_head(archive, &format!("xl/{}", path), 16_384) else {
                continue;
            };
            sheet.tab_color = extract_tab_color_from_head(&head, theme_colors);
        }
    }

    Ok(ParsedWorkbook {
        workbook: Workbook {
            sheets,
            date1904: shared.date1904,
            // #773: a corrupt or missing shared string table surfaces here as a
            // workbook-level, part-tagged error so the blanked string cells across
            // all sheets are visible rather than silent. Every sheet still opens.
            parse_error: shared.shared_strings_error.clone(),
        },
        styles,
        shared_strings: shared.shared_strings.as_ref().to_vec(),
    })
}

pub(crate) fn parse_xlsx_inner(data: &[u8]) -> Result<ParsedWorkbook, String> {
    parse_xlsx_inner_with_limits(data, None, None)
}

pub(crate) fn parse_xlsx_inner_with_limits(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<ParsedWorkbook, String> {
    let mut archive = XlsxZip::open_package(
        data.to_vec(),
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        None,
        None,
    )?;
    archive.run_operation("parse", |archive| {
        let (shared, styles) = WorkbookShared::load_with_styles(archive)?;
        parse_xlsx_inner_with(archive, &shared, styles)
    })
}

/// Extract the resolved tab color from the head of a worksheet XML. Locates the
/// single `<tabColor .../>` element (it lives in `<sheetPr>`, before
/// `<sheetData>`) and resolves its `rgb` / `theme`+`tint` / `indexed` attributes
/// through the same rules as cell colors. Returns `None` when no tab color is
/// declared or the tag is truncated by the head limit. A lightweight attribute
/// scan avoids any namespace-prefix assumptions in the partial document.
pub(crate) fn extract_tab_color_from_head(head: &str, theme_colors: &[String]) -> Option<String> {
    // Don't look past the data body — `tabColor` only appears in `<sheetPr>`.
    let scope = head.split("<sheetData").next().unwrap_or(head);
    let start = scope.find("tabColor")?;
    let rest = &scope[start..];
    // The element is self-closing (`<tabColor ... />`); read up to its `>`.
    let end = rest.find('>')?;
    let tag = &rest[..end];
    let attr = |name: &str| -> Option<&str> {
        let key = format!("{}=\"", name);
        let i = tag.find(&key)? + key.len();
        let j = tag[i..].find('"')? + i;
        Some(&tag[i..j])
    };
    resolve_color_attrs(
        attr("rgb"),
        attr("theme"),
        attr("tint"),
        attr("indexed"),
        theme_colors,
    )
}

/// Parse the workbook-level date system from `<workbookPr date1904>`
/// (ECMA-376 §18.2.28). The attribute is an xsd:boolean; `"1"` or `"true"`
/// select the 1904 date system. Absent attribute / element ⇒ false (the
/// default 1900 date system). See §18.17.4.1 for the date-system definitions.
fn parse_workbook_date1904(doc: &roxmltree::Document) -> bool {
    doc.descendants()
        .find(|n| n.tag_name().name() == "workbookPr" && is_x_ns(n.tag_name().namespace()))
        .and_then(|n| n.attribute("date1904"))
        .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
        .unwrap_or(false)
}

fn parse_workbook_sheets(doc: &roxmltree::Document) -> Vec<SheetMeta> {
    let mut sheets = Vec::new();
    for node in doc.descendants() {
        if node.tag_name().name() == "sheet" && is_x_ns(node.tag_name().namespace()) {
            let name = xstring_attr(node, "name").unwrap_or_else(|| "Sheet".to_string());
            let sheet_id = node
                .attribute("sheetId")
                .and_then(|v| v.parse().ok())
                .unwrap_or(1);
            let r_id = attr_ns(
                &node,
                relationships::TRANSITIONAL,
                relationships::STRICT,
                "id",
            )
            .unwrap_or("")
            .to_string();
            let visibility = match node.attribute("state") {
                Some("hidden") => SheetVisibility::Hidden,
                Some("veryHidden") => SheetVisibility::VeryHidden,
                _ => SheetVisibility::Visible,
            };
            sheets.push(SheetMeta {
                name,
                sheet_id,
                r_id,
                tab_color: None,
                visibility,
            });
        }
    }
    sheets
}

/// Collect `<definedName>` entries from `workbook.xml`. `sheet_index` selects
/// which names are in scope: workbook-global (no `localSheetId`) plus any
/// whose `localSheetId` matches the given sheet position.
///
/// Office resolves an unqualified name to the worksheet-scoped definition
/// before the workbook-scoped one, whatever their XML order (Microsoft
/// support, "Names in formulas": scope,
/// https://support.microsoft.com/en-us/excel/names-in-formulas).
/// The model carries no scope, so
/// workbook names come first and this sheet's local names last, each scope
/// in XML order; unqualified-name consumers (chart references, CF formulas,
/// internal hyperlinks) take the last match. A shadowed global is kept: it
/// belongs to the sheet's name inventory, and a workbook-qualified reference
/// still names it (qualified-name resolution is not implemented here).
pub(crate) fn parse_defined_names_for_sheet(
    doc: &roxmltree::Document,
    sheet_index: u32,
) -> Vec<DefinedName> {
    let mut globals = Vec::new();
    let mut locals = Vec::new();
    for node in doc.descendants() {
        if node.tag_name().name() != "definedName" || !is_x_ns(node.tag_name().namespace()) {
            continue;
        }
        let local: Option<u32> = node.attribute("localSheetId").and_then(|s| s.parse().ok());
        if let Some(l) = local {
            if l != sheet_index {
                continue;
            }
        }
        let Some(name) = xstring_attr(node, "name") else {
            continue;
        };
        let formula = xstring(node.text().unwrap_or(""));
        let definition = DefinedName { name, formula };
        if local.is_some() {
            locals.push(definition);
        } else {
            globals.push(definition);
        }
    }
    globals.append(&mut locals);
    globals
}

pub(crate) fn resolve_sheet_path(doc: &roxmltree::Document, r_id: &str) -> Option<String> {
    let ns = "http://schemas.openxmlformats.org/package/2006/relationships";
    for node in doc.descendants() {
        if node.tag_name().name() == "Relationship"
            && node.tag_name().namespace() == Some(ns)
            && node.attribute("Id") == Some(r_id)
        {
            let target = node.attribute("Target")?;
            // ECMA-376 / Open Packaging Conventions: Target may be a
            // package-absolute path (`/xl/worksheets/sheet1.xml`, used
            // by openpyxl and some online tools) or a path relative to
            // the .rels file's parent (`worksheets/sheet1.xml`, the
            // common Office-saved form). Callers prepend `xl/` to the
            // returned value, so strip a leading `/xl/` to convert
            // absolute paths into the relative form they expect.
            let t = target.strip_prefix('/').unwrap_or(target);
            let t = t.strip_prefix("xl/").unwrap_or(t);
            return Some(t.to_string());
        }
    }
    None
}

#[cfg(test)]
mod retained_model_limit_tests {
    use super::*;
    use crate::sheet::row_cell_content_utf8_bytes;
    use ooxml_common::json_measurement::measure_json;
    use ooxml_common::resource::{
        HardResourceLimitKind, HARD_MAX_XLSX_WORKSHEET_CELL_CONTENT_UTF8_BYTES,
    };
    use std::io::Cursor;
    use std::io::Write;

    fn cell(row: u32, value: CellValue, formula: Option<&str>) -> Cell {
        Cell {
            col: 1,
            row,
            value,
            style_index: None,
            formula: formula.map(str::to_string),
            show_phonetic: false,
        }
    }

    fn row(index: u32, cells: Vec<Cell>) -> Row {
        Row {
            index,
            height: None,
            custom_height: false,
            cells,
            outline_level: 0,
            collapsed: false,
            hidden: false,
        }
    }

    #[test]
    fn counting_writer_matches_exact_serde_json_bytes() {
        let value = serde_json::json!({
            "ascii": "quote\" slash\\ newline\n",
            "unicode": "é😀",
            "array": [null, true, -0.0, "x"]
        });
        let measured = measure_json(&value).unwrap();
        assert_eq!(
            measured.json_bytes as usize,
            serde_json::to_vec(&value).unwrap().len()
        );
    }

    #[test]
    fn counting_writer_decodes_short_and_unicode_escapes_but_excludes_keys() {
        let value = serde_json::json!({
            "ignored-key-é": "\u{0008}\t\n\u{000c}\r",
            "also-ignored": "\u{0000}\u{000b}\u{001f}",
            "unicode-key-😀": "é😀"
        });
        let measured = measure_json(&value).unwrap();
        assert_eq!(
            measured.json_bytes as usize,
            serde_json::to_vec(&value).unwrap().len()
        );
        assert_eq!(
            measured.string_value_utf8_bytes,
            5 + 3 + "é😀".len() as u64,
            "only decoded string values are retained-content bytes"
        );
    }

    #[test]
    fn cell_string_measurement_expands_every_shared_reference() {
        let shared = vec![SharedString {
            text: "é".to_string(),
            ..Default::default()
        }];
        let rows = vec![
            row(1, vec![cell(1, CellValue::Shared { si: 0 }, Some("A1"))]),
            row(2, vec![cell(2, CellValue::Shared { si: 0 }, None)]),
            row(
                3,
                vec![cell(
                    3,
                    CellValue::Error {
                        error: "#VALUE!".to_string(),
                    },
                    None,
                )],
            ),
        ];
        // Each shared cell retains the resolved `text` discriminator (4) and
        // the two-byte UTF-8 value. The first also owns its formula. Error owns
        // its discriminator and payload.
        assert_eq!(
            row_cell_content_utf8_bytes(&rows, &shared).unwrap(),
            (4 + 2 + 2) + (4 + 2) + (5 + 7)
        );
    }

    #[test]
    fn escaped_controls_reach_the_hard_cell_content_boundary_and_plus_one() {
        let payload_bytes = usize::try_from(HARD_MAX_XLSX_WORKSHEET_CELL_CONTENT_UTF8_BYTES - 4)
            .expect("hard limit fits usize");
        let mut text = "\0".repeat(payload_bytes);
        let shared: Vec<SharedString> = Vec::new();
        let exact = vec![row(
            1,
            vec![cell(
                1,
                CellValue::Text {
                    text: text.clone(),
                    runs: None,
                    phonetic_runs: Vec::new(),
                    phonetic_pr: None,
                    explicit_breaks: false,
                },
                None,
            )],
        )];
        assert_eq!(
            row_cell_content_utf8_bytes(&exact, &shared).unwrap(),
            HARD_MAX_XLSX_WORKSHEET_CELL_CONTENT_UTF8_BYTES
        );

        text.push('\0');
        let over = vec![row(
            1,
            vec![cell(
                1,
                CellValue::Text {
                    text,
                    runs: None,
                    phonetic_runs: Vec::new(),
                    phonetic_pr: None,
                    explicit_breaks: false,
                },
                None,
            )],
        )];
        assert_eq!(
            row_cell_content_utf8_bytes(&over, &shared).unwrap(),
            HARD_MAX_XLSX_WORKSHEET_CELL_CONTENT_UTF8_BYTES + 1
        );

        let mut package = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut package));
            writer
                .start_file(
                    "xl/worksheets/sheet1.xml",
                    zip::write::SimpleFileOptions::default(),
                )
                .unwrap();
            writer.write_all(b"x").unwrap();
            crate::write_test_content_types(&mut writer);
            writer.finish().unwrap();
        }
        let mut archive = XlsxZip::new(Cursor::new(package)).unwrap();
        archive.begin_operation("parse-sheet").unwrap();
        let reporter = archive.operation().unwrap().limit_reporter().unwrap();
        reporter
            .observe_hard_limit(
                HardResourceLimitKind::WorksheetCellContentOwnedUtf8Bytes,
                Some("xl/worksheets/sheet1.xml"),
                HARD_MAX_XLSX_WORKSHEET_CELL_CONTENT_UTF8_BYTES,
                HARD_MAX_XLSX_WORKSHEET_CELL_CONTENT_UTF8_BYTES,
            )
            .unwrap();
        let error = reporter
            .observe_hard_limit(
                HardResourceLimitKind::WorksheetCellContentOwnedUtf8Bytes,
                Some("xl/worksheets/sheet1.xml"),
                HARD_MAX_XLSX_WORKSHEET_CELL_CONTENT_UTF8_BYTES,
                HARD_MAX_XLSX_WORKSHEET_CELL_CONTENT_UTF8_BYTES + 1,
            )
            .unwrap_err();
        let envelope: serde_json::Value =
            serde_json::from_str(error.strip_prefix("OOXML_RESOURCE_LIMIT:").unwrap()).unwrap();
        assert_eq!(
            envelope["details"]["violation"]["resource"],
            "worksheet-cell-content"
        );
        assert_eq!(
            envelope["details"]["violation"]["observed"],
            HARD_MAX_XLSX_WORKSHEET_CELL_CONTENT_UTF8_BYTES + 1
        );
    }
}

#[cfg(test)]
mod tab_color_tests {
    use super::extract_tab_color_from_head;

    const THEME: &[&str] = &[
        "#000000", "#FFFFFF", "#44546A", "#E7E6E6", "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000",
        "#5B9BD5", "#70AD47", "#0563C1", "#954F72",
    ];

    fn theme() -> Vec<String> {
        THEME.iter().map(|s| s.to_string()).collect()
    }

    #[test]
    fn tab_color_rgb() {
        let head = r#"<?xml version="1.0"?><worksheet><sheetPr><tabColor rgb="FFFF0000"/></sheetPr><dimension ref="A1"/><sheetData>"#;
        assert_eq!(
            extract_tab_color_from_head(head, &theme()).as_deref(),
            Some("#FF0000")
        );
    }

    #[test]
    fn tab_color_theme_with_tint() {
        // theme="4" (Excel-internal accent1) resolves to #4472C4; a tint just
        // needs to produce *something* different — exact value covered by apply_tint.
        let head = r#"<worksheet><sheetPr codeName="S1"><tabColor theme="4" tint="-0.249977111117893"/></sheetPr><sheetData/></worksheet>"#;
        let got = extract_tab_color_from_head(head, &theme());
        assert!(got.is_some(), "theme tab color should resolve");
        assert_ne!(
            got.as_deref(),
            Some("#4472C4"),
            "tint should darken the base"
        );
    }

    #[test]
    fn tab_color_absent() {
        let head = r#"<worksheet><sheetPr/><dimension ref="A1"/><sheetData><row/></sheetData></worksheet>"#;
        assert_eq!(extract_tab_color_from_head(head, &theme()), None);
    }

    #[test]
    fn tab_color_not_searched_past_sheetdata() {
        // A stray "tabColor" token inside the body must not be misread.
        let head =
            r#"<worksheet><sheetPr/><sheetData><c><is><t>tabColor rgb="00FF00"</t></is></c>"#;
        assert_eq!(extract_tab_color_from_head(head, &theme()), None);
    }

    #[test]
    fn tab_color_that_is_not_a_color_is_dropped() {
        // #1957: the tab color is painted into CSS, so text after the hex
        // (here a second declaration loading a URL) must never survive.
        let head = r#"<worksheet><sheetPr><tabColor rgb="FF0000;background-image:url(http://tabcolor-beacon.invalid/pixel)"/></sheetPr><sheetData/></worksheet>"#;
        assert_eq!(extract_tab_color_from_head(head, &theme()), None);
        // The same text arriving through a theme slot.
        let theme = super::XlsxThemeData::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x">
              <a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
              <a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
              <a:accent1><a:srgbClr val="4472C4;background-image:url(http://x.invalid/p)"/></a:accent1>
            </a:clrScheme></a:themeElements></a:theme>"#,
        )
        .colors;
        let head = r#"<worksheet><sheetPr><tabColor theme="4"/></sheetPr><sheetData/></worksheet>"#;
        assert_eq!(extract_tab_color_from_head(head, &theme), None);
    }
}

#[cfg(test)]
mod sheet_visibility_tests {
    use super::*;

    #[test]
    fn sheet_state_attr_maps_to_visibility() {
        // ECMA-376 §18.2.19 ST_SheetState: visible (default) | hidden | veryHidden.
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="A" sheetId="1" r:id="rId1"/><sheet name="B" sheetId="2" r:id="rId2" state="hidden"/><sheet name="C" sheetId="3" r:id="rId3" state="veryHidden"/><sheet name="D" sheetId="4" r:id="rId4" state="visible"/></sheets></workbook>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let sheets = parse_workbook_sheets(&doc);
        assert_eq!(sheets[0].visibility, SheetVisibility::Visible); // absent ⇒ visible
        assert_eq!(sheets[1].visibility, SheetVisibility::Hidden);
        assert_eq!(sheets[2].visibility, SheetVisibility::VeryHidden);
        assert_eq!(sheets[3].visibility, SheetVisibility::Visible);
    }
}

#[cfg(test)]
mod defined_name_scope_tests {
    use super::*;

    fn projected(doc: &roxmltree::Document, sheet_index: u32) -> Vec<(String, String)> {
        parse_defined_names_for_sheet(doc, sheet_index)
            .into_iter()
            .map(|dn| (dn.name, dn.formula))
            .collect()
    }

    #[test]
    fn sheet_names_keep_workbook_globals_and_order_current_sheet_locals_last() {
        // `Rate` is global before its local twin, `Tax` after it. Both
        // globals stay in the sheet's inventory; the locals follow them.
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><definedNames><definedName name="Rate">Sheet1!$A$1</definedName><definedName name="rate" localSheetId="0">Sheet1!$B$1</definedName><definedName name="Tax" localSheetId="0">Sheet1!$C$1</definedName><definedName name="Tax">Sheet1!$D$1</definedName><definedName name="Other" localSheetId="1">Sheet2!$A$1</definedName><definedName name="Base">Sheet1!$E$1</definedName></definedNames></workbook>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let pair = |name: &str, formula: &str| (name.to_string(), formula.to_string());
        assert_eq!(
            projected(&doc, 0),
            vec![
                pair("Rate", "Sheet1!$A$1"),
                pair("Tax", "Sheet1!$D$1"),
                pair("Base", "Sheet1!$E$1"),
                pair("rate", "Sheet1!$B$1"),
                pair("Tax", "Sheet1!$C$1"),
            ]
        );
        // Another sheet's local names are out of scope; its own come last.
        assert_eq!(
            projected(&doc, 1),
            vec![
                pair("Rate", "Sheet1!$A$1"),
                pair("Tax", "Sheet1!$D$1"),
                pair("Base", "Sheet1!$E$1"),
                pair("Other", "Sheet2!$A$1"),
            ]
        );
    }
}

#[cfg(test)]
mod workbook_theme_tests {
    use super::*;
    use std::io::{Cursor, Write};

    #[test]
    fn loads_the_theme_target_declared_by_workbook_relationships_once() {
        let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="themes/custom.xml"/></Relationships>"#;
        let custom = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="custom"><a:dk1><a:srgbClr val="010203"/></a:dk1></a:clrScheme><a:fontScheme name="custom"><a:majorFont><a:latin typeface="Major Custom"/><a:font script="Jpan" typeface="Major Japanese"/></a:majorFont><a:minorFont><a:latin typeface="Minor Custom"/><a:font script="Jpan" typeface="Minor Japanese"/></a:minorFont></a:fontScheme><a:fmtScheme name="custom"><a:fillStyleLst><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></a:fillStyleLst></a:fmtScheme></a:themeElements></a:theme>"#;
        let decoy = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="decoy"><a:dk1><a:srgbClr val="FFFFFF"/></a:dk1></a:clrScheme></a:themeElements></a:theme>"#;
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            let options = zip::write::SimpleFileOptions::default();
            for (path, body) in [
                ("xl/themes/custom.xml", custom),
                ("xl/theme/theme1.xml", decoy),
            ] {
                writer.start_file(path, options).unwrap();
                writer.write_all(body.as_bytes()).unwrap();
            }
            crate::write_test_content_types(&mut writer);
            writer.finish().unwrap();
        }
        let mut archive = XlsxZip::new(Cursor::new(bytes)).unwrap();
        archive.begin_operation("theme-test").unwrap();
        let theme = XlsxThemeData::load(&mut archive, rels);

        assert_eq!(theme.colors.first().map(String::as_str), Some("#010203"));
        assert_eq!(theme.fonts.0.as_deref(), Some("Major Custom"));
        assert_eq!(theme.fonts.1.as_deref(), Some("Minor Custom"));
        assert_eq!(theme.japanese_fonts.0.as_deref(), Some("Major Japanese"));
        assert_eq!(theme.japanese_fonts.1.as_deref(), Some("Minor Japanese"));
        assert!(matches!(
            theme.format_scheme.lookup_fill_ref(1),
            ooxml_common::theme::StyleMatrixLookup::Entry(_)
        ));
    }

    #[test]
    fn external_theme_relationship_is_not_treated_as_a_package_part() {
        let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="https://example.invalid/theme.xml" TargetMode="External"/></Relationships>"#;
        assert_eq!(find_internal_rel_target_by_type(rels, "/theme"), None);
    }

    #[test]
    fn absent_theme_and_broken_theme_relationship_keep_distinct_chart_semantics() {
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            let options = zip::write::SimpleFileOptions::default();
            writer.start_file("placeholder", options).unwrap();
            writer.write_all(b"x").unwrap();
            crate::write_test_content_types(&mut writer);
            writer.finish().unwrap();
        }
        let mut archive = XlsxZip::new(Cursor::new(bytes)).unwrap();
        archive.begin_operation("theme-presence-test").unwrap();

        let absent = XlsxThemeData::load(&mut archive, "");
        assert!(!absent.format_scheme_present);

        let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="themes/missing.xml"/></Relationships>"#;
        let broken = XlsxThemeData::load(&mut archive, rels);
        assert!(broken.format_scheme_present);
        assert!(matches!(
            broken.format_scheme.lookup_fill_ref(1),
            ooxml_common::theme::StyleMatrixLookup::Missing
        ));
    }
}

#[cfg(test)]
mod date1904_tests {
    use super::*;

    fn parse(xml: &str) -> bool {
        let doc = roxmltree::Document::parse(xml).unwrap();
        parse_workbook_date1904(&doc)
    }

    #[test]
    fn workbook_pr_date1904_true() {
        // ECMA-376 §18.2.28: date1904="1" ⇒ 1904 date system.
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><workbookPr date1904="1"/></workbook>"#;
        assert!(parse(xml));
    }

    #[test]
    fn workbook_pr_date1904_true_word() {
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><workbookPr date1904="true"/></workbook>"#;
        assert!(parse(xml));
    }

    #[test]
    fn workbook_pr_date1904_false() {
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><workbookPr date1904="0"/></workbook>"#;
        assert!(!parse(xml));
    }

    #[test]
    fn workbook_pr_absent_attr_defaults_false() {
        // §18.2.28: absent attribute ⇒ 1900 date system (false).
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><workbookPr showObjects="all"/></workbook>"#;
        assert!(!parse(xml));
    }

    #[test]
    fn workbook_pr_absent_element_defaults_false() {
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/></workbook>"#;
        assert!(!parse(xml));
    }
}

#[cfg(test)]
mod date1904_wire_shape_tests {
    // Wire-parity guard for the `date1904` field on `Workbook` / `Worksheet`:
    // it must be dropped from the JSON when false (default 1900 system, keeps
    // existing snapshots byte-stable) and present when true. Mirrors the
    // `chart_model_serializes_canonical_shape` approach in ooxml-common.
    use super::*;
    use crate::worksheet::parse_worksheet;

    fn workbook(date1904: bool) -> Workbook {
        Workbook {
            date1904,
            ..Default::default()
        }
    }

    fn worksheet(date1904: bool) -> Worksheet {
        // Parse a minimal sheet so every non-date1904 field is default-populated
        // (robust to future field additions), then set the flag under test.
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#;
        let (mut ws, _) = parse_worksheet(xml, &[], &[], "Sheet1").expect("worksheet parses");
        ws.date1904 = date1904;
        ws
    }

    #[test]
    fn workbook_date1904_false_is_omitted_from_wire() {
        let v = serde_json::to_value(workbook(false)).unwrap();
        let obj = v.as_object().unwrap();
        assert!(!obj.contains_key("date1904"));
    }

    #[test]
    fn workbook_date1904_true_is_serialized() {
        let v = serde_json::to_value(workbook(true)).unwrap();
        assert_eq!(v.get("date1904").and_then(|d| d.as_bool()), Some(true));
    }

    #[test]
    fn worksheet_date1904_false_is_omitted_from_wire() {
        let v = serde_json::to_value(worksheet(false)).unwrap();
        let obj = v.as_object().unwrap();
        assert!(!obj.contains_key("date1904"));
    }

    #[test]
    fn worksheet_date1904_true_is_serialized() {
        let v = serde_json::to_value(worksheet(true)).unwrap();
        assert_eq!(v.get("date1904").and_then(|d| d.as_bool()), Some(true));
    }
}

#[cfg(test)]
mod column_style_resolution_tests {
    use super::last_column_style_by_column;
    use crate::types::ColumnStyleRange;

    #[test]
    fn last_covering_declaration_wins_for_every_column() {
        let range = |min, max, style_index| ColumnStyleRange {
            min,
            max,
            style_index,
        };
        let ranges = [
            range(1, 16_384, 1),
            range(3, 8, 2),
            range(5, 5, 3),
            range(7, 20, 4),
            range(16_384, 16_384, 5),
            range(2, 4, 6),
        ];
        let resolved = last_column_style_by_column(&ranges);
        for column in 1..=16_384u32 {
            let oracle = ranges
                .iter()
                .rev()
                .find(|range| column >= range.min && column <= range.max)
                .map(|range| range.style_index);
            assert_eq!(resolved[column as usize], oracle, "column {column}");
        }
        assert!(last_column_style_by_column(&[]).is_empty());
    }
}
