//! RB7: one corrupt sheet must not fail the whole workbook. `parse_sheet`
//! degrades a sheet whose XML can't be read/parsed into an empty placeholder
//! carrying a part-tagged `parseError`, so the other sheets stay openable.
use super::*;
use crate::package::write_test_content_types;
use crate::workbook::{parse_xlsx_inner, parse_xlsx_inner_with_limits};
use crate::worksheet::parse_worksheet;
use crate::{
    parse_sheet_model_native, parse_sheet_native, parse_workbook_model_native,
    parse_workbook_native, to_markdown_native, xlsx_markdown_limit,
};
use std::io::{Cursor, Write};

/// Build a 3-sheet workbook. `broken` (0-based) sheet gets `broken_xml` as its
/// worksheet part; pass malformed XML to simulate corruption, or `None` to
/// omit the part entirely (an unreadable sheet). Healthy sheets carry one
/// cell so a real parse is distinguishable from a placeholder.
fn build_three_sheet_workbook(broken: usize, broken_xml: Option<&str>) -> Vec<u8> {
    let good_sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="str"><v>ok</v></c></row></sheetData></worksheet>"#;
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Alpha" sheetId="1" r:id="rId1"/><sheet name="Beta" sheetId="2" r:id="rId2"/><sheet name="Gamma" sheetId="3" r:id="rId3"/></sheets></workbook>"#;
    let wb_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/></Relationships>"#;

    let mut entries: Vec<(String, String)> = vec![
        ("xl/workbook.xml".into(), workbook.into()),
        ("xl/_rels/workbook.xml.rels".into(), wb_rels.into()),
    ];
    for i in 0..3 {
        if i == broken {
            // `None` ⇒ omit the part entirely → its read fails → placeholder.
            if let Some(xml) = broken_xml {
                entries.push((format!("xl/worksheets/sheet{}.xml", i + 1), xml.into()));
            }
        } else {
            entries.push((
                format!("xl/worksheets/sheet{}.xml", i + 1),
                good_sheet.into(),
            ));
        }
    }
    let mut buf = Vec::new();
    {
        let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
        let o = zip::write::SimpleFileOptions::default();
        for (name, body) in &entries {
            w.start_file(name.as_str(), o).unwrap();
            w.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut w);
        w.finish().unwrap();
    }
    buf
}

fn parse_sheet_json(data: &[u8], idx: u32, name: &str) -> serde_json::Value {
    let json = parse_sheet_native(data, idx, name)
        .unwrap_or_else(|e| panic!("sheet {idx} ({name}) must parse or degrade, got: {e}"));
    serde_json::from_str(&json).unwrap()
}

/// NEUTRALIZATION: a workbook whose middle sheet XML is malformed still opens.
/// The healthy sheets parse; the broken one is an empty placeholder whose
/// `parseError` names the offending part (`xl/worksheets/sheet2.xml`).
#[test]
fn rb7_one_broken_sheet_degrades_rest_parse() {
    // Unterminated element → parse_worksheet fails.
    let data = build_three_sheet_workbook(1, Some("<worksheet><sheetData><row>"));

    // Healthy sheets: real cell, no parseError.
    for (idx, name) in [(0u32, "Alpha"), (2, "Gamma")] {
        let ws = parse_sheet_json(&data, idx, name);
        assert!(
            ws["parseError"].is_null(),
            "healthy sheet {name} must carry no parseError; got {ws}"
        );
        assert!(
            !ws["rows"].as_array().unwrap().is_empty(),
            "healthy sheet {name} keeps its cell data"
        );
    }

    // Broken sheet: placeholder with a part-tagged error and no rows.
    let broken = parse_sheet_json(&data, 1, "Beta");
    let err = broken["parseError"]
        .as_str()
        .expect("broken sheet carries a parseError string");
    assert!(
        err.starts_with("xl/worksheets/sheet2.xml:"),
        "error must name the offending part; got {err:?}"
    );
    assert!(
        broken["rows"].as_array().unwrap().is_empty(),
        "placeholder sheet has no rows"
    );
    // Name is preserved so the tab still shows.
    assert_eq!(broken["name"].as_str(), Some("Beta"));
}

/// A sheet whose part is entirely missing from the archive also degrades to a
/// placeholder rather than failing the whole workbook.
#[test]
fn rb7_missing_sheet_part_degrades() {
    let data = build_three_sheet_workbook(2, None); // sheet3.xml omitted
                                                    // Healthy sheets still parse.
    assert!(parse_sheet_json(&data, 0, "Alpha")["parseError"].is_null());
    // Missing sheet degrades.
    let broken = parse_sheet_json(&data, 2, "Gamma");
    let err = broken["parseError"]
        .as_str()
        .expect("missing sheet part yields a placeholder + error");
    assert!(
        err.starts_with("xl/worksheets/sheet3.xml:"),
        "error names the missing part; got {err:?}"
    );
}

#[test]
fn partial_local_sizes_with_data_descriptors_parse() {
    let main = br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="Descriptor" sheetId="1"/></sheets></workbook>"#;
    let mut writer = zip::ZipWriter::new_stream(Vec::new());
    writer
        .start_file("xl/workbook.xml", zip::write::SimpleFileOptions::default())
        .unwrap();
    writer.write_all(main).unwrap();
    writer
        .start_file("xl/styles.xml", zip::write::SimpleFileOptions::default())
        .unwrap();
    writer
        .write_all(
            br#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#,
        )
        .unwrap();
    write_test_content_types(&mut writer);
    let mut bytes = writer.finish().unwrap().into_inner();
    // Exercise the format's public admission and workbook projection too.
    bytes[22..26].copy_from_slice(&(main.len() as u32).to_le_bytes());
    let workbook = parse_workbook_model_native(&bytes).expect("partial local sizes are compatible");
    assert_eq!(workbook.sheets.len(), 1);
    assert_eq!(workbook.sheets[0].name, "Descriptor");
}

#[test]
fn reserved_local_zip64_fields_parse() {
    let main = br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="Reserved" sheetId="1"/></sheets></workbook>"#;
    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    writer
        .start_file("xl/workbook.xml", zip::write::SimpleFileOptions::default())
        .unwrap();
    writer.write_all(main).unwrap();
    writer
        .start_file("xl/styles.xml", zip::write::SimpleFileOptions::default())
        .unwrap();
    writer
        .write_all(
            br#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#,
        )
        .unwrap();
    write_test_content_types(&mut writer);
    let bytes = reserve_local_zip64_fields(&writer.finish().unwrap().into_inner());
    let workbook =
        parse_workbook_model_native(&bytes).expect("reserved ZIP64 local fields are compatible");
    assert_eq!(workbook.sheets.len(), 1);
    assert_eq!(workbook.sheets[0].name, "Reserved");
}
/// Rewrite every local header of a classic, descriptor-free ZIP as a
/// version 4.5 header with a reserved (zero) 16-byte ZIP64 field, keeping
/// the central directory with no extra field (#1976).
fn reserve_local_zip64_fields(bytes: &[u8]) -> Vec<u8> {
    let le16 = |at: usize| u16::from_le_bytes([bytes[at], bytes[at + 1]]) as usize;
    let le32 = |at: usize| u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap()) as usize;
    let eocd = bytes.len() - 22;
    let directory = le32(eocd + 16);
    let mut out = Vec::new();
    let mut offsets = Vec::new();
    let mut cursor = 0;
    while cursor < directory {
        assert_eq!(le16(cursor + 6) & (1 << 3), 0, "no data descriptors");
        let header_end = cursor + 30 + le16(cursor + 26) + le16(cursor + 28);
        let data_end = header_end + le32(cursor + 18);
        offsets.push(out.len() as u32);
        let mut header = bytes[cursor..header_end].to_vec();
        header[4..6].copy_from_slice(&45u16.to_le_bytes());
        header[28..30].copy_from_slice(&(le16(cursor + 28) as u16 + 20).to_le_bytes());
        out.extend_from_slice(&header);
        out.extend_from_slice(&[1, 0, 16, 0]);
        out.extend_from_slice(&[0; 16]);
        out.extend_from_slice(&bytes[header_end..data_end]);
        cursor = data_end;
    }
    let new_directory = out.len() as u32;
    let mut cursor = directory;
    for offset in offsets {
        assert!(le16(cursor + 6) < 45);
        let end = cursor + 46 + le16(cursor + 28) + le16(cursor + 30) + le16(cursor + 32);
        let mut header = bytes[cursor..end].to_vec();
        header[42..46].copy_from_slice(&offset.to_le_bytes());
        out.extend_from_slice(&header);
        cursor = end;
    }
    let mut footer = bytes[eocd..].to_vec();
    footer[16..20].copy_from_slice(&new_directory.to_le_bytes());
    out.extend_from_slice(&footer);
    out
}

/// Input that is not a SpreadsheetML package fails closed at every public
/// Rust boundary instead of materializing a placeholder workbook.
#[test]
fn non_ooxml_input_is_rejected_at_every_public_boundary() {
    let zip_of = |entries: &[&str]| {
        let mut buf = Vec::new();
        {
            let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
            for name in entries {
                w.start_file(*name, zip::write::SimpleFileOptions::default())
                    .unwrap();
                w.write_all(b"<x/>").unwrap();
            }
            w.finish().unwrap();
        }
        buf
    };
    let not_opc = zip_of(&["xl/workbook.xml"]);
    let missing_main = zip_of(&[ooxml_common::opc::CONTENT_TYPES_ITEM, "_rels/.rels"]);
    let cases: [(&str, &[u8], &str); 4] = [
        ("garbage", &[1, 2, 3], "not a readable ZIP package"),
        ("empty", &[], "not a readable ZIP package"),
        ("zip-not-opc", &not_opc, "[Content_Types].xml"),
        ("opc-missing-main-part", &missing_main, "xl/workbook.xml"),
    ];
    for (name, bytes, detail) in cases {
        let assert_rejected = |boundary: &str, error: String| {
            assert!(
                ooxml_common::opc::is_not_ooxml_error(&error) && error.contains(detail),
                "{name} via {boundary}: {error}"
            );
        };
        assert_rejected(
            "archive",
            XlsxZip::open_package(bytes.to_vec(), None, None, None, None)
                .err()
                .expect("archive rejects"),
        );
        assert_rejected(
            "parse",
            parse_workbook_native(bytes).expect_err("parse rejects"),
        );
        assert_rejected(
            "sheet",
            parse_sheet_native(bytes, 0, "Sheet1").expect_err("sheet rejects"),
        );
        assert_rejected(
            "markdown",
            to_markdown_native(bytes).expect_err("markdown rejects"),
        );
    }
}

// ── #832 / #833-1: implicit references through the whole-archive path ─────

fn build_single_sheet_workbook(sheet: &str) -> Vec<u8> {
    build_workbook_with_parts(
        r#"<sheet name="Sheet1" sheetId="1" r:id="rId1"/>"#,
        sheet,
        None,
        None,
    )
}

/// `sheets` may reference `rId1` (sheet1.xml, with the optional comments
/// part) and, when `second_sheet` is given, `rId2` (sheet2.xml).
fn build_workbook_with_parts(
    sheets: &str,
    sheet: &str,
    comments: Option<&str>,
    second_sheet: Option<&str>,
) -> Vec<u8> {
    let workbook = format!(
        r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>{sheets}</sheets></workbook>"#
    );
    let second_rel = if second_sheet.is_some() {
        r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>"#
    } else {
        ""
    };
    let wb_rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>{second_rel}</Relationships>"#
    );
    let wb_rels = wb_rels.as_str();
    let sheet_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>"#;
    let mut parts: Vec<(&str, &str)> = vec![
        ("xl/workbook.xml", workbook.as_str()),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sheet),
    ];
    if let Some(comments) = comments {
        parts.push(("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels));
        parts.push(("xl/comments1.xml", comments));
    }
    if let Some(second) = second_sheet {
        parts.push(("xl/worksheets/sheet2.xml", second));
    }
    let mut buf = Vec::new();
    {
        let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
        let o = zip::write::SimpleFileOptions::default();
        for (name, body) in parts {
            w.start_file(name, o).unwrap();
            w.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut w);
        w.finish().unwrap();
    }
    buf
}

/// A merge corner outside the A1..XFD1048576 grid is not an ST_Ref cell,
/// so the range is not retained; in-grid ranges are kept (normalized).
#[test]
fn merge_cells_outside_the_grid_are_not_merges() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c></row></sheetData><mergeCells count="4"><mergeCell ref="A1:ZZZZZZ4294967295"/><mergeCell ref="A1:XFD1048577"/><mergeCell ref="C3:B2"/><mergeCell ref="A1:XFD1048576"/></mergeCells></worksheet>"#;
    let json =
        parse_sheet_native(&build_single_sheet_workbook(sheet), 0, "Sheet1").expect("sheet parses");
    let sheet: serde_json::Value = serde_json::from_str(&json).expect("sheet JSON");
    let merges = sheet["mergeCells"].as_array().expect("merges");
    assert_eq!(merges.len(), 2, "{merges:?}");
    assert_eq!(
        (merges[0]["top"].as_u64(), merges[0]["left"].as_u64()),
        (Some(2), Some(2))
    );
    assert_eq!(
        (merges[0]["bottom"].as_u64(), merges[0]["right"].as_u64()),
        (Some(3), Some(3))
    );
    assert_eq!(merges[1]["bottom"], 1_048_576);
    assert_eq!(merges[1]["right"], 16_384);
}

/// Repeated identical ranges (#1958) — including the same range written
/// with swapped corners — collapse to their last occurrence, while
/// distinct overlapping ranges stay as authored, in document order. For
/// a shared top-left cell the last-authored range stays last.
#[test]
fn repeated_identical_merge_cells_collapse_to_one() {
    let mut merges = String::new();
    for _ in 0..1200 {
        merges.push_str(r#"<mergeCell ref="A1:ZZ300"/>"#);
    }
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><mergeCells count="1207">{merges}<mergeCell ref="C3:B2"/><mergeCell ref="B2:C3"/><mergeCell ref="A1:ZZ299"/><mergeCell ref="ZZ300:A1"/><mergeCell ref="E5:F5"/><mergeCell ref="E5:G5"/><mergeCell ref="E5:F5"/></mergeCells></worksheet>"#
    );
    let json = parse_sheet_native(&build_single_sheet_workbook(&sheet), 0, "Sheet1")
        .expect("sheet parses");
    let sheet: serde_json::Value = serde_json::from_str(&json).expect("sheet JSON");
    let merges: Vec<(u64, u64, u64, u64)> = sheet["mergeCells"]
        .as_array()
        .expect("merges")
        .iter()
        .map(|m| {
            let n = |k: &str| m[k].as_u64().expect("coordinate");
            (n("top"), n("left"), n("bottom"), n("right"))
        })
        .collect();
    assert_eq!(
        merges,
        vec![
            (2, 2, 3, 3),
            (1, 1, 299, 702),
            (1, 1, 300, 702),
            (5, 5, 5, 7),
            (5, 5, 5, 6),
        ]
    );
}

/// Far-apart cells project to rows of 16384 columns each; past the
/// markdown ceiling the projection fails with a typed resource error
/// instead of exhausting memory.
#[test]
fn oversized_markdown_projection_fails_with_a_typed_resource_error() {
    let rows: String = (1..=2000)
        .map(|row| {
            format!(
                r#"<row r="{row}"><c r="A{row}"><v>1</v></c><c r="XFD{row}"><v>2</v></c></row>"#
            )
        })
        .collect();
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{rows}</sheetData></worksheet>"#
    );
    let error = to_markdown_native(&build_single_sheet_workbook(&sheet))
        .expect_err("oversized markdown rejected");
    let json: serde_json::Value = serde_json::from_str(
        error
            .strip_prefix("OOXML_RESOURCE_LIMIT:")
            .unwrap_or_else(|| panic!("typed prefix: {error}")),
    )
    .expect("typed JSON");
    let violation = &json["details"]["violation"];
    assert_eq!(violation["resource"], "xlsx-markdown");
    assert_eq!(violation["metric"], "bytes");
    assert_eq!(violation["limit"], xlsx_markdown_limit());

    // Review comments are charged to the same budget as they accumulate
    // across sheets, before the final copy.
    let comment = "c".repeat(1 << 20);
    let workbook_sheets: String = (1..=70)
        .map(|i| format!(r#"<sheet name="S{i}" sheetId="{i}" r:id="rId1"/>"#))
        .collect();
    let package = build_workbook_with_parts(
        &workbook_sheets,
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#,
        Some(&format!(
            r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>a</author></authors><commentList><comment ref="A1" authorId="0"><text><t>{comment}</t></text></comment></commentList></comments>"#
        )),
        None,
    );
    let error = to_markdown_native(&package).expect_err("oversized comments rejected");
    assert!(error.contains("xlsx-markdown"), "{error}");

    // Comments retained from earlier sheets count against a later table
    // (and the final document) even when that sheet has no comments:
    // ~60 MiB of comments plus a ~10 MiB table must fail, although each
    // part alone fits.
    let wide_rows: String = (1..=200)
        .map(|row| {
            format!(
                r#"<row r="{row}"><c r="A{row}"><v>1</v></c><c r="XFD{row}"><v>2</v></c></row>"#
            )
        })
        .collect();
    let comment_sheets: String = (1..=60)
        .map(|i| format!(r#"<sheet name="C{i}" sheetId="{i}" r:id="rId1"/>"#))
        .collect();
    let package = build_workbook_with_parts(
        &format!(r#"{comment_sheets}<sheet name="Wide" sheetId="99" r:id="rId2"/>"#),
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#,
        Some(&format!(
            r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>a</author></authors><commentList><comment ref="A1" authorId="0"><text><t>{comment}</t></text></comment></commentList></comments>"#
        )),
        Some(&format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{wide_rows}</sheetData></worksheet>"#
        )),
    );
    let error = to_markdown_native(&package).expect_err("combined size rejected");
    assert!(error.contains("xlsx-markdown"), "{error}");

    let small = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="1048576"><c r="XFD1048576"><v>2</v></c></row></sheetData></worksheet>"#;
    let markdown = to_markdown_native(&build_single_sheet_workbook(small)).expect("fits");
    assert!(markdown.contains("| 1 |") && markdown.contains("| 2 |"));
}

/// Build a 1-sheet workbook that OMITS `@r` on both `<row>` and every `<c>`
/// (the minimal enterprise-exporter shape from #832 / #833-1), backed by a
/// real `sharedStrings.xml`. Exercised end-to-end through `parse_sheet_native`
/// — the same code the WASM `parse_sheet` entry runs — so this proves the fix
/// survives ZIP extraction + shared-string resolution, not just the isolated
/// `parse_worksheet` unit path.
fn build_implicit_ref_workbook() -> Vec<u8> {
    let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    // Two rows, no @r anywhere; row 1 = three shared strings, row 2 = a
    // shared string then two numbers. Positions must fill A1:C2.
    let sheet = format!(
        r#"<worksheet xmlns="{ns}"><sheetData>
              <row><c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="s"><v>2</v></c></row>
              <row><c t="s"><v>3</v></c><c t="n"><v>42.5</v></c><c t="n"><v>100</v></c></row>
            </sheetData></worksheet>"#
    );
    let shared = format!(
        r#"<sst xmlns="{ns}" count="4" uniqueCount="4"><si><t>Alpha</t></si><si><t>Beta</t></si><si><t>Gamma</t></si><si><t>Delta</t></si></sst>"#
    );
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let wb_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let styles = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>"#;
    let entries: Vec<(String, String)> = vec![
        ("xl/workbook.xml".into(), workbook.into()),
        ("xl/_rels/workbook.xml.rels".into(), wb_rels.into()),
        ("xl/worksheets/sheet1.xml".into(), sheet),
        ("xl/sharedStrings.xml".into(), shared),
        ("xl/styles.xml".into(), styles.into()),
    ];
    let mut buf = Vec::new();
    {
        let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
        let o = zip::write::SimpleFileOptions::default();
        for (name, body) in &entries {
            w.start_file(name.as_str(), o).unwrap();
            w.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut w);
        w.finish().unwrap();
    }
    buf
}

fn build_missing_sheet_workbook() -> Vec<u8> {
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/missing.xml"/></Relationships>"#;
    let mut bytes = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
        let options = zip::write::SimpleFileOptions::default();
        for (path, body) in [
            ("xl/workbook.xml", workbook),
            ("xl/_rels/workbook.xml.rels", rels),
        ] {
            writer.start_file(path, options).unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut writer);
        writer.finish().unwrap();
    }
    bytes
}

fn build_sheet_xml_workbook(sheet: &str) -> Vec<u8> {
    build_sheet_and_names_xml_workbook(sheet, "")
}

fn build_sheet_and_names_xml_workbook(sheet: &str, names: &str) -> Vec<u8> {
    let workbook = format!(
        r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>{names}</workbook>"#
    );
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let mut bytes = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        for (path, body) in [
            ("xl/worksheets/sheet1.xml", sheet),
            ("xl/workbook.xml", &workbook),
            ("xl/_rels/workbook.xml.rels", rels),
        ] {
            writer.start_file(path, options).unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut writer);
        writer.finish().unwrap();
    }
    bytes
}

fn build_forged_ancillary_workbook() -> Vec<u8> {
    let padding = "x".repeat(2 * 1024);
    let drawing = format!(
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><!--{padding}--></xdr:wsDr>"#
    );
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rDrawing"/></worksheet>"#;
    let sheet_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#;
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let workbook_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let mut bytes = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        for (path, body) in [
            ("xl/drawings/drawing1.xml", drawing.as_str()),
            ("xl/worksheets/sheet1.xml", sheet),
            ("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels),
            ("xl/workbook.xml", workbook),
            ("xl/_rels/workbook.xml.rels", workbook_rels),
        ] {
            writer.start_file(path, options).unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut writer);
        writer.finish().unwrap();
    }

    // The ancillary drawing is first. Its declared uncompressed size passes
    // metadata preflight, but reading it exceeds the per-entry limit.
    bytes[22..26].copy_from_slice(&1u32.to_le_bytes());
    let central = bytes
        .windows(4)
        .position(|window| window == 0x0201_4b50u32.to_le_bytes())
        .expect("drawing central-directory header");
    bytes[central + 24..central + 28].copy_from_slice(&1u32.to_le_bytes());
    bytes
}

fn corrupt_first_entry_crc(bytes: &mut [u8]) {
    let wrong_crc = u32::from_le_bytes(bytes[14..18].try_into().unwrap()) ^ u32::MAX;
    bytes[14..18].copy_from_slice(&wrong_crc.to_le_bytes());
    let central = bytes
        .windows(4)
        .position(|window| window == 0x0201_4b50u32.to_le_bytes())
        .unwrap();
    bytes[central + 16..central + 20].copy_from_slice(&wrong_crc.to_le_bytes());
}

fn drain_cursor_model(data: Vec<u8>) -> serde_json::Value {
    let mut archive = XlsxArchive::new(data, None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    let mut rows = Vec::new();
    loop {
        let payload = archive.pull_sheet_cursor_inner(1).unwrap();
        let mut envelope: serde_json::Value = serde_json::from_slice(&payload).unwrap();
        if envelope["kind"] == "rows" {
            rows.append(envelope["rows"].as_array_mut().unwrap());
            continue;
        }
        if envelope["kind"] == "preview" {
            continue;
        }
        let mut worksheet = envelope["worksheet"].take();
        if worksheet["parseError"].is_null() {
            worksheet["rows"] = serde_json::Value::Array(rows);
        }
        archive.acknowledge_sheet_cursor_terminal_inner().unwrap();
        return worksheet;
    }
}

fn build_chart_workbook(sheet1: &str, chart: &str, sheet2: Option<&str>) -> Vec<u8> {
    let sheets = if sheet2.is_some() {
        r#"<sheet name="Sheet1" sheetId="1" r:id="rSheet1"/><sheet name="Data" sheetId="2" r:id="rSheet2"/>"#
    } else {
        r#"<sheet name="Sheet1" sheetId="1" r:id="rSheet1"/>"#
    };
    let workbook = format!(
        r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>{sheets}</sheets></workbook>"#
    );
    let second_rel = if sheet2.is_some() {
        r#"<Relationship Id="rSheet2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>"#
    } else {
        ""
    };
    let workbook_rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rSheet1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>{second_rel}</Relationships>"#
    );
    let sheet_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#;
    let drawing = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="Chart"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#;
    let drawing_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#;
    let styles = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="165" formatCode="0.0000"/></numFmts><fonts count="1"><font><b/><i/><sz val="13"/><name val="Cursor Test Font"/><scheme val="minor"/></font></fonts><fills count="0"/><borders count="0"/><cellStyleXfs count="1"><xf fontId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0"/><xf numFmtId="165" fontId="0"/></cellXfs></styleSheet>"#;
    let mut entries = vec![
        ("xl/workbook.xml", workbook.as_str()),
        ("xl/_rels/workbook.xml.rels", workbook_rels.as_str()),
        ("xl/styles.xml", styles),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels),
        ("xl/drawings/drawing1.xml", drawing),
        ("xl/drawings/_rels/drawing1.xml.rels", drawing_rels),
        ("xl/charts/chart1.xml", chart),
    ];
    if let Some(sheet2) = sheet2 {
        entries.push(("xl/worksheets/sheet2.xml", sheet2));
    }
    let mut bytes = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
        let options = zip::write::SimpleFileOptions::default();
        for (path, body) in entries {
            writer.start_file(path, options).unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut writer);
        writer.finish().unwrap();
    }
    bytes
}

fn assert_cursor_parity(data: Vec<u8>) -> serde_json::Value {
    let legacy: serde_json::Value =
        serde_json::from_str(&parse_sheet_native(&data, 0, "Sheet1").unwrap()).unwrap();
    let streamed = drain_cursor_model(data);
    assert_eq!(streamed, legacy);
    streamed
}

/// Inline rich text reaches the viewer through cursor row batches, so its
/// runs must be marked there too, exactly as a full parse marks them.
#[test]
fn cursor_rows_mark_inline_rich_run_colors_like_a_full_parse() {
    let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let sheet = format!(
        r#"<worksheet xmlns="{ns}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><r><rPr><color theme="1"/></rPr><t>n</t></r><r><rPr><color rgb="FFFF0000"/></rPr><t>r</t></r></is></c></row></sheetData></worksheet>"#
    );
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let wb_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let styles = format!(
        r#"<styleSheet xmlns="{ns}"><fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/></font></fonts><cellStyleXfs count="1"><xf fontId="0"/></cellStyleXfs><cellXfs count="1"><xf fontId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#
    );
    let mut data = Vec::new();
    {
        let mut w = zip::ZipWriter::new(Cursor::new(&mut data));
        let o = zip::write::SimpleFileOptions::default();
        for (name, body) in [
            ("xl/workbook.xml", workbook.to_string()),
            ("xl/_rels/workbook.xml.rels", wb_rels.to_string()),
            ("xl/worksheets/sheet1.xml", sheet),
            ("xl/styles.xml", styles),
        ] {
            w.start_file(name, o).unwrap();
            w.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut w);
        w.finish().unwrap();
    }
    let streamed = assert_cursor_parity(data);
    let runs = &streamed["rows"][0]["cells"][0]["value"]["runs"];
    assert_eq!(runs[0]["font"]["normalColor"], serde_json::json!(true));
    assert!(runs[1]["font"].get("normalColor").is_none());
}

#[test]
fn wasm_cursor_commits_operation_only_after_terminal_ack() {
    let mut archive = XlsxArchive::new(build_implicit_ref_workbook(), None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    loop {
        let payload = archive.pull_sheet_cursor(1).unwrap();
        let value: serde_json::Value = serde_json::from_slice(&payload).unwrap();
        if value["kind"] == "finished" {
            assert!(archive.terminal_awaiting_ack);
            assert!(archive.archive.has_active_operation());
            assert_eq!(value["worksheet"]["rows"], serde_json::json!([]));
            let usage: serde_json::Value =
                serde_json::from_slice(&archive.sheet_cursor_resource_usage().unwrap()).unwrap();
            assert!(usage["operationInflatedBytes"].as_u64().unwrap() > 0);
            break;
        }
    }
    archive.acknowledge_sheet_cursor_terminal().unwrap();
    assert!(!archive.terminal_awaiting_ack);
    assert!(archive.active_worksheet.is_none());
    assert!(!archive.archive.has_active_operation());
    assert!(archive.sheet_cursor_resource_usage().is_ok());
    archive.close_sheet_cursor();
}

#[test]
fn cursor_preview_has_final_shell_and_implicit_scroll_bounds_before_rows() {
    let padding = "x".repeat(550_000);
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{padding}</t></is></c></row><row r="2"><c r="C2" t="inlineStr"><is><t>{padding}</t></is></c></row></sheetData></worksheet>"#
    );
    let mut archive = XlsxArchive::new(build_sheet_xml_workbook(&sheet), None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    let first: serde_json::Value =
        serde_json::from_slice(&archive.pull_sheet_cursor_inner(1).unwrap()).unwrap();
    assert_eq!(first["kind"], "preview");
    assert!(first["reason"].is_null());
    assert_eq!(first["maxRow"], 2);
    assert_eq!(first["maxCol"], 3);
    let mut terminal = loop {
        let unit: serde_json::Value =
            serde_json::from_slice(&archive.pull_sheet_cursor_inner(1).unwrap()).unwrap();
        if unit["kind"] == "finished" {
            break unit;
        }
    };
    assert_eq!(first["worksheet"], terminal["worksheet"].take());
    archive.acknowledge_sheet_cursor_terminal_inner().unwrap();
}

#[test]
fn shared_formula_spans_projection_batches_and_cursor_pulls() {
    let empty_rows = "<row/>".repeat(512);
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
            <row r="1"><c r="D1"><f t="shared" ref="D1:E515" si="7">A1+$A1+A$1</f></c></row>
            {empty_rows}
            <row r="514"><c r="D514"><f>42</f></c><c><f t="shared" si="7">99</f></c></row>
            <row r="515"><c r="D515"><f t="shared" si="7"/></c></row>
            </sheetData></worksheet>"#
    );
    let mut archive = XlsxArchive::new(build_sheet_xml_workbook(&sheet), None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    let mut formulas = Vec::new();
    loop {
        let unit: serde_json::Value =
            serde_json::from_slice(&archive.pull_sheet_cursor_inner(128).unwrap()).unwrap();
        if unit["kind"] == "finished" {
            break;
        }
        if let Some(rows) = unit["rows"].as_array() {
            for cell in rows.iter().flat_map(|row| row["cells"].as_array().unwrap()) {
                formulas.push(cell["formula"].as_str().unwrap().to_owned());
            }
        }
    }
    archive.acknowledge_sheet_cursor_terminal_inner().unwrap();
    assert_eq!(
        formulas,
        ["A1+$A1+A$1", "42", "B514+$A514+B$1", "A515+$A515+A$1"]
    );
}

#[test]
fn shared_formula_respects_defined_names_in_ranges() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
            <row><c r="D1"><f t="shared" ref="D1:E1" si="0">SUM(lo:HI,A:B,$A:HI,HI:$B,'Sheet1'!HI:LO,A1)</f></c>
            <c r="E1"><f t="shared" si="0"/></c></row></sheetData></worksheet>"#;
    let names = r#"<definedNames><definedName name="LO">Sheet1!$C$1</definedName><definedName name="HI" localSheetId="0">Sheet1!$C$4</definedName></definedNames>"#;
    let workbook = build_sheet_and_names_xml_workbook(sheet, names);
    let worksheet = parse_sheet_model_native(&workbook, 0, "Sheet1").unwrap();
    assert_eq!(
        worksheet.rows[0].cells[1].formula.as_deref(),
        Some("SUM(lo:HI,B:C,$A:HJ,HJ:$B,'Sheet1'!HI:LO,B1)")
    );
}

#[test]
fn shared_formula_expansion_respects_streamed_worksheet_budget() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
            <row><c><f t="shared" ref="A1:A2" si="1">"XY"</f></c></row>
            <row><c><f t="shared" si="1"/></c></row>
            </sheetData></worksheet>"#;
    let mut archive = XlsxArchive::new(build_sheet_xml_workbook(sheet), None, None, None).unwrap();
    archive.set_worksheet_limits(10, 10, 7, 100_000).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    archive.pull_sheet_cursor_inner(1).unwrap(); // Preview.
    archive.pull_sheet_cursor_inner(1).unwrap(); // Master.
    let error = archive.pull_sheet_cursor_inner(1).unwrap_err();
    assert!(error.starts_with("OOXML_RESOURCE_LIMIT:"));
    assert!(error.contains("\"resource\":\"worksheet-cell-content\""));
    assert!(error.contains("\"metric\":\"owned-utf8-bytes\""));
    assert!(error.contains("\"configurable\":true"));
}

#[test]
fn small_worksheet_emits_preview_before_rows() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells><conditionalFormatting sqref="A1:A3"><cfRule type="top10" rank="1" priority="1"/></conditionalFormatting></worksheet>"#;
    let mut archive = XlsxArchive::new(build_sheet_xml_workbook(sheet), None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    let first: serde_json::Value =
        serde_json::from_slice(&archive.pull_sheet_cursor_inner(1).unwrap()).unwrap();
    assert_eq!(first["kind"], "preview");
    assert!(first["reason"].is_null());
    assert!(first["worksheet"].is_object());
    assert_eq!(first["worksheet"]["mergeCells"][0]["bottom"], 2);
    assert_eq!(
        first["worksheet"]["conditionalFormats"][0]["sqref"][0]["bottom"],
        3
    );
    archive.cancel_sheet_cursor();
}

#[test]
fn encoded_row_height_preview_matches_completed_sheet() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="&#49;" ht="&#51;0"><c r="A&#49;"><v>1</v></c></row><row r="2" ht="3&amp;0"><c r="A2"><v>2</v></c></row></sheetData></worksheet>"#;
    let mut archive = XlsxArchive::new(build_sheet_xml_workbook(sheet), None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    let preview: serde_json::Value =
        serde_json::from_slice(&archive.pull_sheet_cursor_inner(1).unwrap()).unwrap();
    assert_eq!(preview["kind"], "preview");
    assert_eq!(preview["worksheet"]["rowHeights"]["1"], 30.0);
    assert!(preview["worksheet"]["rowHeights"].get("2").is_none());

    loop {
        let unit: serde_json::Value =
            serde_json::from_slice(&archive.pull_sheet_cursor_inner(1).unwrap()).unwrap();
        if unit["kind"] == "finished" {
            assert_eq!(
                unit["worksheet"]["rowHeights"],
                preview["worksheet"]["rowHeights"]
            );
            break;
        }
    }
    archive.cancel_sheet_cursor();
}

/// Pull a cursor to completion, returning the provisional preview unit and
/// the terminal worksheet with its streamed rows attached.
fn cursor_preview_and_terminal(sheet: &str) -> (serde_json::Value, serde_json::Value) {
    let mut archive = XlsxArchive::new(build_sheet_xml_workbook(sheet), None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    let preview: serde_json::Value =
        serde_json::from_slice(&archive.pull_sheet_cursor_inner(1).unwrap()).unwrap();
    assert_eq!(preview["kind"], "preview");
    let mut rows = Vec::new();
    let terminal = loop {
        let mut unit: serde_json::Value =
            serde_json::from_slice(&archive.pull_sheet_cursor_inner(128).unwrap()).unwrap();
        if unit["kind"] == "rows" {
            rows.append(unit["rows"].as_array_mut().unwrap());
            continue;
        }
        assert_eq!(unit["kind"], "finished");
        let mut worksheet = unit["worksheet"].take();
        worksheet["rows"] = serde_json::Value::Array(rows);
        break worksheet;
    };
    archive.acknowledge_sheet_cursor_terminal_inner().unwrap();
    (preview, terminal)
}

/// ECMA-376 §18.3.1.81: `zeroHeight` hides unspecified rows only. A visible
/// explicit row without `@ht` keeps the default band on the preview, the
/// bounded cursor and the full parse alike, so the first frame cannot
/// collapse a row that the completed sheet shows.
#[test]
fn zero_height_visible_rows_without_ht_keep_the_default_band_on_every_path() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr defaultRowHeight="22" zeroHeight="1"/><sheetData><row r="1" ht="30"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3" hidden="1"><c r="A3"><v>3</v></c></row><row r="4" hidden="0"><c r="A4"><v>4</v></c></row><row r="5"><c r="A5"><v>5</v></c></row></sheetData></worksheet>"#;
    let expected = serde_json::json!({"1": 30.0, "2": 22.0, "3": 0.0, "4": 22.0, "5": 22.0});
    let (preview, terminal) = cursor_preview_and_terminal(sheet);
    assert!(preview["reason"].is_null());
    assert_eq!(preview["worksheet"]["rowHeights"], expected);
    assert_eq!(preview["worksheet"]["defaultRowHeight"], 0.0);
    assert_eq!(terminal["rowHeights"], expected);
    assert_eq!(terminal["defaultRowHeight"], 0.0);

    let (full, _) = parse_worksheet(sheet, &[], &[], "Sheet1").unwrap();
    let full = serde_json::to_value(full).unwrap();
    assert_eq!(full["rowHeights"], expected);
    assert_eq!(full["rows"], terminal["rows"]);
}

/// The row projector reads booleans leniently (`attr_bool`). The lexical
/// preview must use the same reader, or a `hidden="True"` row would paint
/// at the default height first and collapse when loading completes.
#[test]
fn lenient_row_booleans_give_the_preview_the_terminal_row_geometry() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1" hidden="True"><c r="A1"><v>1</v></c></row><row r="2" hidden=" on "><c r="A2"><v>2</v></c></row><row r="3" hidden="false" ht="40"><c r="A3"><v>3</v></c></row></sheetData></worksheet>"#;
    let (preview, terminal) = cursor_preview_and_terminal(sheet);
    let expected = serde_json::json!({"1": 0.0, "2": 0.0, "3": 40.0});
    assert_eq!(preview["worksheet"]["rowHeights"], expected);
    assert_eq!(terminal["rowHeights"], expected);

    // A lenient `collapsed` spelling is still an outline, which the
    // viewer's gutter needs the complete sheet to lay out.
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1" collapsed="TRUE"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#;
    let (preview, _) = cursor_preview_and_terminal(sheet);
    assert_eq!(preview["reason"], "outline");
}

/// The lexical preview identifies elements by unprefixed name. When that
/// cannot mean SpreadsheetML, or `sheetData` is not the root child the
/// projector requires, the sheet waits for the complete model.
#[test]
fn preview_requires_the_projector_namespace_and_sheet_data_position() {
    for sheet in [
        r#"<worksheet xmlns="urn:example:other"><sheetData><row r="1" ht="30"/></sheetData></worksheet>"#,
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1" ht="30" xmlns="urn:example:other"/></sheetData></worksheet>"#,
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><sheetData/></sheetPr><sheetData><row r="1" ht="30"/></sheetData></worksheet>"#,
    ] {
        let mut archive =
            XlsxArchive::new(build_sheet_xml_workbook(sheet), None, None, None).unwrap();
        archive.open_sheet_cursor(0, "Sheet1").unwrap();
        let preview: serde_json::Value =
            serde_json::from_slice(&archive.pull_sheet_cursor_inner(1).unwrap()).unwrap();
        assert_eq!(preview["kind"], "preview", "{sheet}");
        assert_eq!(preview["reason"], "metadata-unavailable", "{sheet}");
        assert!(preview["worksheet"].is_null(), "{sheet}");
        archive.cancel_sheet_cursor();
    }
}

#[test]
fn row_outline_requires_complete_sheet_before_paint() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="200" outlineLevel="1"><c r="A200"><v>2</v></c></row></sheetData></worksheet>"#;
    let mut archive = XlsxArchive::new(build_sheet_xml_workbook(sheet), None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    let first: serde_json::Value =
        serde_json::from_slice(&archive.pull_sheet_cursor_inner(1).unwrap()).unwrap();
    assert_eq!(first["reason"], "outline");
    assert!(first["worksheet"].is_null());
    archive.cancel_sheet_cursor();
}

#[test]
fn full_parse_after_sheet_cursor_matches_fresh_styles_and_chart_formats() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Series</t></is></c></row><row r="2"><c r="A2" s="1"><v>1.25</v></c><c r="B2"><v>10</v></c></row><row r="3"><c r="A3" s="1"><v>2.5</v></c><c r="B3"><v>20</v></c></row></sheetData><drawing r:id="rDrawing"/></worksheet>"#;
    let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!A1</c:f></c:strRef></c:tx><c:cat><c:numRef><c:f>Sheet1!A2:A3</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>Sheet1!B2:B3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;
    let data = build_chart_workbook(sheet, chart, None);

    let mut fresh = XlsxArchive::new(data.clone(), None, None, None).unwrap();
    let fresh_workbook = fresh.parse().unwrap();

    let mut after_cursor = XlsxArchive::new(data, None, None, None).unwrap();
    after_cursor.open_sheet_cursor(0, "Sheet1").unwrap();
    let terminal = loop {
        let payload = after_cursor.pull_sheet_cursor(128).unwrap();
        let value: serde_json::Value = serde_json::from_slice(&payload).unwrap();
        if value["kind"] == "finished" {
            break value;
        }
    };
    assert_eq!(
        terminal["worksheet"]["defaultFontFamily"],
        "Cursor Test Font"
    );
    assert_eq!(terminal["worksheet"]["__defaultFontScheme"], "minor");
    assert_eq!(terminal["worksheet"]["defaultFontBold"], true);
    assert_eq!(terminal["worksheet"]["defaultFontItalic"], true);
    assert_eq!(
        terminal["worksheet"]["charts"][0]["chart"]["series"][0]["catFormatBuiltinId"],
        165
    );
    after_cursor.acknowledge_sheet_cursor_terminal().unwrap();

    let after_cursor_workbook = after_cursor.parse().unwrap();
    assert_eq!(after_cursor_workbook, fresh_workbook);
    let workbook: serde_json::Value = serde_json::from_slice(&after_cursor_workbook).unwrap();
    assert_eq!(workbook["styles"]["fonts"][0]["name"], "Cursor Test Font");
    assert_eq!(workbook["styles"]["numFmts"][0]["formatCode"], "0.0000");
}

#[test]
fn wasm_cursor_close_before_terminal_ack_cancels_idempotently() {
    let mut archive = XlsxArchive::new(build_implicit_ref_workbook(), None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    while !archive.sheet_cursor_pull_finished() {
        archive.pull_sheet_cursor(128).unwrap();
    }
    let usage = archive.sheet_cursor_resource_usage().unwrap();
    archive.close_sheet_cursor();
    archive.close_sheet_cursor();
    archive.cancel_sheet_cursor();
    assert!(!archive.terminal_awaiting_ack);
    assert!(archive.active_worksheet.is_none());
    assert!(!archive.archive.has_active_operation());
    assert_eq!(archive.sheet_cursor_resource_usage().unwrap(), usage);
}

#[test]
fn wasm_cursor_missing_sheet_is_a_provisional_placeholder_until_ack() {
    let mut archive = XlsxArchive::new(build_missing_sheet_workbook(), None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    let value: serde_json::Value = loop {
        let payload = archive.pull_sheet_cursor(128).unwrap();
        let value: serde_json::Value = serde_json::from_slice(&payload).unwrap();
        if value["kind"] == "finished" {
            break value;
        }
    };
    assert_eq!(value["kind"], "finished");
    assert!(value["worksheet"]["parseError"]
        .as_str()
        .unwrap()
        .starts_with("xl/worksheets/missing.xml: "));
    assert!(archive.archive.has_active_operation());
    archive.acknowledge_sheet_cursor_terminal().unwrap();
    assert!(!archive.archive.has_active_operation());
}

#[test]
fn wasm_cursor_resource_poison_never_prepares_or_allows_terminal_ack() {
    let data = super::package_streaming_integration_tests::forged_worksheet_package();
    let mut archive = XlsxArchive::new(data, Some(1024), Some(16 * 1024), None).unwrap();
    let error = archive.open_sheet_cursor_inner(0, "Sheet1").unwrap_err();
    assert!(error.starts_with("OOXML_RESOURCE_LIMIT:"), "{error}");
    assert!(!archive.sheet_cursor_pull_finished());
    assert!(!archive.terminal_awaiting_ack);
    assert!(archive.active_worksheet.is_none());
    assert!(!archive.archive.has_active_operation());
    assert!(archive.acknowledge_sheet_cursor_terminal_inner().is_err());
    archive.cancel_sheet_cursor();
    archive.close_sheet_cursor();
}

#[test]
fn wasm_cursor_ancillary_resource_poison_is_terminal_and_clears_state() {
    let mut archive = XlsxArchive::new(
        build_forged_ancillary_workbook(),
        Some(1024),
        Some(16 * 1024),
        None,
    )
    .expect("forged ancillary declaration passes metadata preflight");
    let error = archive.open_sheet_cursor_inner(0, "Sheet1").unwrap_err();
    assert!(error.starts_with("OOXML_RESOURCE_LIMIT:"), "{error}");
    assert!(!archive.sheet_cursor_pull_finished());
    assert!(!archive.terminal_awaiting_ack);
    assert!(archive.active_worksheet.is_none());
    assert!(!archive.archive.has_active_operation());
    assert!(archive.acknowledge_sheet_cursor_terminal_inner().is_err());
}

#[test]
fn wasm_cursor_malformed_tail_placeholder_matches_legacy_parse_sheet() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><broken>"#;
    let data = build_sheet_xml_workbook(sheet);
    let legacy: serde_json::Value =
        serde_json::from_str(&parse_sheet_native(&data, 0, "Sheet1").unwrap()).unwrap();
    assert_eq!(drain_cursor_model(data), legacy);
    assert!(!legacy["parseError"].is_null());
}

#[test]
fn wasm_cursor_crc_placeholder_matches_legacy_parse_sheet() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#;
    let mut data = build_sheet_xml_workbook(sheet);
    corrupt_first_entry_crc(&mut data);
    let legacy: serde_json::Value =
        serde_json::from_str(&parse_sheet_native(&data, 0, "Sheet1").unwrap()).unwrap();
    assert_eq!(drain_cursor_model(data), legacy);
    assert!(!legacy["parseError"].is_null());
}

/// The terminal product reuses the drawing, hyperlink and comment parts the
/// preview already finalized, and still equals a full parse.
#[test]
fn wasm_cursor_terminal_reuses_preview_parts_with_full_parse_parity() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData><hyperlinks><hyperlink ref="A1" r:id="rLink"/></hyperlinks><headerFooter><oddHeader>&amp;L&amp;G</oddHeader></headerFooter><drawing r:id="rDrawing"/><legacyDrawingHF r:id="rHeader"/></worksheet>"#;
    let sheet_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/><Relationship Id="rComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>"#;
    let drawing = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Note</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#;
    let comments = r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>A</author></authors><commentList><comment ref="A2" authorId="0"><text><t>Hello</t></text></comment></commentList></comments>"#;
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let workbook_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let mut data = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(Cursor::new(&mut data));
        let options = zip::write::SimpleFileOptions::default();
        for (path, body) in [
            ("xl/workbook.xml", workbook),
            ("xl/_rels/workbook.xml.rels", workbook_rels),
            ("xl/worksheets/sheet1.xml", sheet),
            ("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels),
            ("xl/drawings/drawing1.xml", drawing),
            ("xl/comments1.xml", comments),
            (
                "xl/drawings/vmlDrawing1.vml",
                r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape id="LH" style="width:60pt;height:30pt"><v:imagedata o:relid="rId1"/></v:shape></xml>"#,
            ),
            (
                "xl/drawings/_rels/vmlDrawing1.vml.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>"#,
            ),
            ("xl/media/image1.png", "picture"),
        ] {
            writer.start_file(path, options).unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut writer);
        writer.finish().unwrap();
    }

    let mut archive = XlsxArchive::new(data.clone(), None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    let parts = archive
        .active_worksheet
        .as_ref()
        .and_then(|active| active.preview_parts.as_ref())
        .expect("the preview finalized reusable parts");
    assert_eq!(parts.shape_groups.len(), 1);
    assert_eq!(parts.hyperlinks.len(), 1);
    assert_eq!(parts.comments.len(), 1);
    assert_eq!(
        parts.charts.as_ref().map(|(charts, _)| charts.len()),
        Some(0)
    );
    let preview: serde_json::Value =
        serde_json::from_slice(&archive.pull_sheet_cursor_inner(128).unwrap()).unwrap();
    assert_eq!(preview["kind"], "preview");
    loop {
        let payload = archive.pull_sheet_cursor_inner(128).unwrap();
        if archive.sheet_cursor_pull_finished() {
            let terminal: serde_json::Value = serde_json::from_slice(&payload).unwrap();
            assert_eq!(
                terminal["worksheet"]["shapeGroups"],
                preview["worksheet"]["shapeGroups"]
            );
            break;
        }
    }
    assert!(archive
        .active_worksheet
        .as_ref()
        .is_some_and(|active| active.preview_parts.is_none()));

    let model = assert_cursor_parity(data);
    assert_eq!(model["shapeGroups"].as_array().map(Vec::len), Some(1));
    assert_eq!(model["hyperlinks"].as_array().map(Vec::len), Some(1));
    assert_eq!(model["comments"].as_array().map(Vec::len), Some(1));
    assert_eq!(
        model["printSettings"]["headerFooter"]["__picturesPart"],
        "xl/drawings/vmlDrawing1.vml"
    );
    let pictures: serde_json::Value = serde_json::from_slice(
        &archive
            .read_header_footer_pictures("xl/drawings/vmlDrawing1.vml")
            .unwrap(),
    )
    .unwrap();
    assert_eq!(pictures[0][0], "LH");
    assert_eq!(pictures[0][1]["widthPt"], 60.0);
}

#[test]
fn wasm_cursor_current_sheet_cacheless_chart_matches_legacy_drain() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Sales</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>One</t></is></c><c r="B2"><v>10</v></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>Two</t></is></c><c r="B3"><v>20</v></c></row></sheetData><drawing r:id="rDrawing"/></worksheet>"#;
    let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!A1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>Sheet1!A2:A3</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!B2:B3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;
    let model = assert_cursor_parity(build_chart_workbook(sheet, chart, None));
    assert_eq!(
        model["charts"][0]["chart"]["series"][0]["values"],
        serde_json::json!([10.0, 20.0])
    );
}

#[test]
fn wasm_cursor_cross_sheet_cacheless_chart_matches_legacy_drain() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><drawing r:id="rDrawing"/></worksheet>"#;
    let data = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Sales</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>One</t></is></c><c r="B2"><v>30</v></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>Two</t></is></c><c r="B3"><v>40</v></c></row></sheetData></worksheet>"#;
    let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!A1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>Data!A2:A3</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Data!B2:B3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;
    let model = assert_cursor_parity(build_chart_workbook(sheet, chart, Some(data)));
    assert_eq!(
        model["charts"][0]["chart"]["series"][0]["values"],
        serde_json::json!([30.0, 40.0])
    );
}

/// #2138: the cursor's preview and terminal both build the sheet's
/// charts. The terminal reuses the preview's index of another source
/// sheet instead of parsing that part again, with the same model: the
/// hidden source row still reaches the cached series.
#[test]
fn wasm_cursor_terminal_reuses_the_preview_source_index() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><drawing r:id="rDrawing"/></worksheet>"#;
    let data = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2" s="1"><v>2</v></c></row><row r="3"><c r="A3" s="1"><v>3</v></c></row></sheetData></worksheet>"#;
    let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Data!$A$1:$A$3</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:pt idx="2"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:numFmt formatCode="General" sourceLinked="1"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>"#;
    let data_bytes = build_chart_workbook(sheet, chart, Some(data));
    let before = crate::worksheet_reference::package_index_parses();
    let streamed = drain_cursor_model(data_bytes.clone());
    assert_eq!(
        crate::worksheet_reference::package_index_parses(),
        before + 1
    );
    let legacy: serde_json::Value =
        serde_json::from_str(&parse_sheet_native(&data_bytes, 0, "Sheet1").unwrap()).unwrap();
    assert_eq!(streamed, legacy);
    let series = &streamed["charts"][0]["chart"]["series"][0];
    assert_eq!(
        series["sourceHidden"],
        serde_json::json!([false, true, false])
    );
}

/// The terminal keeps the preview's charts only while none of them looked
/// at the current sheet, whose cells the preview does not have. Kept charts
/// still count against the cells a worksheet's references may resolve.
#[test]
fn wasm_cursor_terminal_keeps_charts_of_other_sheets() {
    let sheet = |sparkline: &str| {
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData><drawing r:id="rDrawing"/><extLst><ext uri="spark"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>{sparkline}</xm:f><xm:sqref>C1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst></worksheet>"#
        )
    };
    let data = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData></worksheet>"#;
    let chart = |values: &str| {
        let series: String = values
            .split(',')
            .map(|formula| {
                format!("<c:ser><c:val><c:numRef><c:f>{formula}</c:f></c:numRef></c:val></c:ser>")
            })
            .collect();
        format!(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>{series}</c:barChart></c:plotArea></c:chart></c:chartSpace>"#
        )
    };
    for (formulas, kept) in [("Data!A1", true), ("Data!A1,Sheet1!A1", false)] {
        let bytes = build_chart_workbook(&sheet("Sheet1!A1"), &chart(formulas), Some(data));
        let mut archive = XlsxArchive::new(bytes.clone(), None, None, None).unwrap();
        archive.open_sheet_cursor(0, "Sheet1").unwrap();
        let parts = archive.active_worksheet.as_ref().unwrap();
        let parts = parts.preview_parts.as_ref().unwrap();
        assert_eq!(parts.charts.is_some(), kept, "{formulas}");
        let model = assert_cursor_parity(bytes);
        let series = &model["charts"][0]["chart"]["series"];
        assert_eq!(series[0]["values"], serde_json::json!([7.0]));
        if !kept {
            assert_eq!(series[1]["values"], serde_json::json!([5.0]));
        }
    }

    // 600 000 chart cells leave no room for as many sparkline cells.
    let bytes = build_chart_workbook(
        &sheet("Sheet1!A1:A600000"),
        &chart("Data!A1:A600000"),
        Some(data),
    );
    assert!(parse_sheet_native(&bytes, 0, "Sheet1").is_err());
    let mut archive = XlsxArchive::new(bytes, None, None, None).unwrap();
    archive.open_sheet_cursor(0, "Sheet1").unwrap();
    let error = loop {
        match archive.pull_sheet_cursor_inner(128) {
            Ok(_) => assert!(!archive.sheet_cursor_pull_finished()),
            Err(error) => break error,
        }
    };
    assert!(error.starts_with("OOXML_RESOURCE_LIMIT:"), "{error}");
}

#[test]
fn wasm_cursor_authored_chart_cache_precedence_matches_legacy_drain() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rDrawing"/></worksheet>"#;
    let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Sheet1!A1</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>99</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;
    let model = assert_cursor_parity(build_chart_workbook(sheet, chart, None));
    assert_eq!(
        model["charts"][0]["chart"]["series"][0]["values"],
        serde_json::json!([99.0])
    );
}

#[test]
fn unresolved_oversized_sparkline_keeps_empty_data_on_native_and_cursor_paths() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData/><extLst><ext uri="spark"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Missing!A1:A1000001</xm:f><xm:sqref>B1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst></worksheet>"#;
    let model = assert_cursor_parity(build_sheet_xml_workbook(sheet));
    assert_eq!(
        model["sparklineGroups"][0]["sparklines"][0]["values"],
        serde_json::json!([]),
    );
}

#[test]
fn wasm_cursor_current_sheet_sparkline_matches_legacy_drain() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1"><c r="A1"><v>5</v></c></row><row r="2"><c r="A2"><v>7</v></c></row></sheetData><extLst><ext uri="spark"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Sheet1!A1:A2</xm:f><xm:sqref>C1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst></worksheet>"#;
    let model = assert_cursor_parity(build_sheet_xml_workbook(sheet));
    assert_eq!(
        model["sparklineGroups"][0]["sparklines"][0]["values"],
        serde_json::json!([5.0, 7.0])
    );
}

#[test]
fn conditional_formatting_takes_the_cached_values_of_the_sheets_it_names() {
    let sheet_xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>99</v></c></row></sheetData><autoFilter ref="A1:B9"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>COUNTIF(FORMULA,A1)</formula></cfRule></conditionalFormatting><drawing r:id="rDrawing"/></worksheet>"#;
    let data = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>1+10</f><v>11</v></c><c r="B1" s="0"/></row><row r="3"><c r="B3" t="b"><v>1</v></c><c r="C3" t="e"><v>#N/A</v></c><c r="D3" t="inlineStr"><is><t>x</t></is></c></row></sheetData></worksheet>"#;
    let chart =
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#;
    let parse = |range: &str| {
        assert_cursor_parity(build_chart_workbook(
            &sheet_xml.replace("FORMULA", range),
            chart,
            Some(data),
        ))
    };
    // The worksheet lists only the areas.
    let model = parse("data!A:D");
    assert_eq!(
        model["formulaSheets"],
        serde_json::json!([{"name": "Data", "ranges": [{"top": 1, "left": 1, "bottom": 1_048_576, "right": 4}]}])
    );
    assert_eq!(model["activeFilters"][0]["bottom"], 9);
    let model = parse("Data!$B$1:$C$3");
    assert_eq!(model["formulaSheets"][0]["ranges"][0]["bottom"], 3);
    // The sheet itself and an unknown one are not listed.
    for range in ["Sheet1!A:A", "Missing!A:A", "A:A"] {
        assert!(parse(range).get("formulaSheets").is_none());
    }

    let open = |data: &str, total: Option<u64>| {
        let bytes = build_chart_workbook(sheet_xml, chart, Some(data));
        XlsxArchive::new(bytes, None, total, None).unwrap()
    };
    let read =
        |archive: &mut XlsxArchive, area: [u32; 4], all: bool, cells: usize, text_bytes: usize| {
            let answer = archive.formula_cells("Data", &area, all, cells, text_bytes);
            serde_json::from_slice::<serde_json::Value>(&answer.unwrap()).unwrap()
        };
    let columns = [1, 1, 1_048_576, 4];
    let mut archive = open(data, None);
    let answer = read(&mut archive, columns, false, 9, 9);
    let declared = archive.archive.usage().declared_inflated_bytes;
    assert_eq!(
        (&answer["textBytes"], &answer["all"]),
        (&1.into(), &false.into())
    );
    let cells = answer["cells"].as_array().unwrap();
    let places: Vec<_> = cells
        .iter()
        .map(|cell| (cell["row"].as_u64(), cell["col"].as_u64()))
        .collect();
    // Without the empty B1.
    assert_eq!(
        places,
        [(1, 1), (3, 2), (3, 3), (3, 4)].map(|(r, c)| (Some(r), Some(c)))
    );
    assert_eq!(cells[0]["value"]["number"], 11.0);
    assert!(cells[0].get("formula").is_none());
    assert_eq!(cells[1]["value"]["bool"], true);
    assert_eq!(cells[2]["value"]["error"], "#N/A");
    assert_eq!(cells[3]["value"]["text"], "x");
    // Only the cells of the areas, or all of them if there is room.
    let named = [1, 2, 3, 3];
    for (all, cells, bytes, expected, got_all) in [
        (false, 2, 0, 2, false),
        (true, 4, 1, 4, true),
        (true, 3, 1, 2, false),
        (true, 4, 0, 2, false),
    ] {
        let answer = read(&mut archive, named, all, cells, bytes);
        assert_eq!(answer["cells"].as_array().unwrap().len(), expected);
        assert_eq!(answer["all"], got_all);
    }
    for (all, cells, bytes, ranges) in [
        (false, 1, 0, named),
        (true, 1, 9, named),
        (true, 9, 0, columns),
    ] {
        let answer = read(&mut archive, ranges, all, cells, bytes);
        assert!(answer.is_object() && answer.get("cells").is_none());
    }
    // While a worksheet is read it counts towards that operation.
    archive.open_sheet_cursor_inner(0, "Sheet1").unwrap();
    assert_eq!(
        read(&mut archive, named, false, 2, 0)["cells"]
            .as_array()
            .unwrap()
            .len(),
        2
    );
    archive.cancel_sheet_cursor();
    // A sheet that the package has no room for is not read, and nothing fails.
    assert!(read(&mut open(data, Some(declared)), columns, false, 9, 9).is_object());
    let mut archive = open(data, Some(declared - 1));
    assert!(read(&mut archive, columns, false, 9, 9).is_null());
    archive.archive.assert_healthy().unwrap();
    // Nothing far behind the last named row is read.
    let more: String = (4..5000)
        .map(|row| format!("<row r=\"{row}\"><c r=\"A{row}\"><v>1</v></c></row>"))
        .collect();
    let broken = data.replace("</sheetData>", &format!("{more}</wrong>"));
    let mut archive = open(&broken, None);
    assert!(read(&mut archive, [1, 1, 3, 2], false, 9, 9).is_object());
    for (ranges, all) in [([1, 1, 5000, 2], false), ([1, 1, 3, 2], true)] {
        assert!(read(&mut archive, ranges, all, 9999, 9).is_null());
    }
}

#[test]
fn wasm_cursor_cross_sheet_sparkline_with_nonempty_current_matches_legacy_drain() {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1"><c r="A1"><v>99</v></c></row></sheetData><drawing r:id="rDrawing"/><extLst><ext uri="spark"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Data!A1:A2</xm:f><xm:sqref>C1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst></worksheet>"#;
    let data = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>11</v></c></row><row r="2"><c r="A2"><v>22</v></c></row></sheetData></worksheet>"#;
    let chart =
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#;
    let model = assert_cursor_parity(build_chart_workbook(sheet, chart, Some(data)));
    assert_eq!(
        model["sparklineGroups"][0]["sparklines"][0]["values"],
        serde_json::json!([11.0, 22.0])
    );
}

/// End-to-end: an implicit-reference workbook parses to a full 2×3 grid —
/// not a single A1 cell. Cell coordinates (col/row) and the shared-string
/// `si` indices survive ZIP extraction + the shared-string load. (The `si`
/// index → text mapping is resolved consumer-side and covered elsewhere;
/// here `<v>0..3</v>` map to si 0..3 by insertion order.) This is the #832
/// reproduction driven through the real archive path (== the WASM entry).
#[test]
fn implicit_refs_resolve_full_grid_through_archive() {
    let data = build_implicit_ref_workbook();
    let ws = parse_sheet_json(&data, 0, "Sheet1");
    assert!(
        ws["parseError"].is_null(),
        "healthy implicit-ref sheet must carry no parseError; got {ws}"
    );
    let rows = ws["rows"].as_array().expect("rows array");
    assert_eq!(rows.len(), 2, "two rows must materialize");
    assert_eq!(rows[0]["index"].as_u64(), Some(1), "first <row> → 1");
    assert_eq!(rows[1]["index"].as_u64(), Some(2), "second <row> → 2");

    let cell_at = |r: usize, c: usize| -> &serde_json::Value { &ws["rows"][r]["cells"][c] };

    // CellValue is internally tagged (`tag = "type"`): a shared reference
    // serializes as { "type": "shared", "si": N }, a number as
    // { "type": "number", "number": X }.
    // Row 1: three shared strings at columns A, B, C (si 0, 1, 2).
    for (i, col) in [1u64, 2, 3].iter().enumerate() {
        let cell = cell_at(0, i);
        assert_eq!(cell["col"].as_u64(), Some(*col), "row1 cell {i} col");
        assert_eq!(cell["row"].as_u64(), Some(1), "row1 cell {i} row");
        assert_eq!(cell["value"]["type"].as_str(), Some("shared"));
        assert_eq!(
            cell["value"]["si"].as_u64(),
            Some(i as u64),
            "row1 cell {i} shared si"
        );
    }

    // Row 2: A2 = shared si 3, B2 = 42.5, C2 = 100.
    let a2 = cell_at(1, 0);
    assert_eq!((a2["col"].as_u64(), a2["row"].as_u64()), (Some(1), Some(2)));
    assert_eq!(a2["value"]["si"].as_u64(), Some(3));
    let b2 = cell_at(1, 1);
    assert_eq!((b2["col"].as_u64(), b2["row"].as_u64()), (Some(2), Some(2)));
    assert_eq!(b2["value"]["number"].as_f64(), Some(42.5));
    let c2 = cell_at(1, 2);
    assert_eq!((c2["col"].as_u64(), c2["row"].as_u64()), (Some(3), Some(2)));
    assert_eq!(c2["value"]["number"].as_f64(), Some(100.0));
}

// ── Optional workbook parts ──────────────────────────────────────────────

/// A one-sheet workbook whose cell, row and column name style 5, with the
/// given styles part and additional workbook relationships. It has no
/// theme and no sharedStrings part, though B1 names a shared string.
fn build_workbook_with_styles_part(styles: Option<&str>, relationships: &str) -> Vec<u8> {
    let styles = styles.map(|styles| ("xl/styles.xml", styles.to_owned()));
    build_workbook(relationships, styles.as_slice())
}

fn build_workbook(relationships: &str, parts: &[(&str, String)]) -> Vec<u8> {
    const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let mut entries = vec![
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{NS}" xmlns:r="{OFFICE}"><sheets><sheet name="Alpha" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{OFFICE}/worksheet" Target="worksheets/sheet1.xml"/>{relationships}</Relationships>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(
                r#"<worksheet xmlns="{NS}"><cols><col min="3" max="3" width="9" style="5"/></cols><sheetData><row r="1" s="5" customFormat="1"><c r="A1" s="5"><v>7</v></c><c r="B1" t="s"><v>0</v></c></row></sheetData></worksheet>"#
            ),
        ),
    ];
    entries.extend(parts.iter().cloned());
    let mut buf = Vec::new();
    {
        let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
        for (name, body) in &entries {
            w.start_file(*name, zip::write::SimpleFileOptions::default())
                .unwrap();
            w.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut w);
        w.finish().unwrap();
    }
    buf
}

const STYLES_RELATIONSHIP: &str = r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#;

fn workbook_json(data: &[u8]) -> Result<serde_json::Value, String> {
    parse_xlsx_inner(data).map(|parsed| serde_json::to_value(&parsed).unwrap())
}

/// ECMA-376 §12.3.20 allows "no more than one Styles part": without one the
/// workbook opens as with an empty style sheet, and its style indexes stay.
#[test]
fn workbook_without_a_styles_part_has_an_empty_style_sheet() {
    let empty =
        r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#;
    let empty = build_workbook_with_styles_part(Some(empty), STYLES_RELATIONSHIP);
    let missing = build_workbook_with_styles_part(None, "");
    let workbook = workbook_json(&missing).expect("a workbook without styles opens");
    assert_eq!(workbook, workbook_json(&empty).unwrap());
    assert_eq!(workbook["styles"]["cellXfs"], serde_json::json!([]));
    assert!(workbook["workbook"]["parseError"].is_null());

    let sheet = parse_sheet_json(&missing, 0, "Alpha");
    assert_eq!(sheet, parse_sheet_json(&empty, 0, "Alpha"));
    assert!(sheet["parseError"].is_null());
    assert_eq!(sheet["rows"][0]["cells"][0]["styleIndex"], 5);
    assert_eq!(sheet["rows"][0]["cells"][0]["value"]["number"], 7.0);
}

/// Only the absence of the part is a valid empty style sheet.
#[test]
fn declared_broken_or_oversized_styles_parts_still_fail() {
    let declared = build_workbook_with_styles_part(None, STYLES_RELATIONSHIP);
    assert_eq!(
        workbook_json(&declared).unwrap_err(),
        "entry not found: xl/styles.xml"
    );
    for relationship in ["", STYLES_RELATIONSHIP] {
        let broken = build_workbook_with_styles_part(Some("<styleSheet"), relationship);
        assert!(workbook_json(&broken).is_err());
    }
    let large = format!(
        r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><!--{}--></styleSheet>"#,
        "x".repeat(8192)
    );
    let large = build_workbook_with_styles_part(Some(&large), "");
    let Err(error) = parse_xlsx_inner_with_limits(&large, Some(4096), None) else {
        panic!("an oversized styles part must fail");
    };
    assert!(error.starts_with("OOXML_RESOURCE_LIMIT:"), "{error}");
}

const TRANSITIONAL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";

fn relationship(kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{kind}" Type="{kind}" Target="{target}"/>"#)
}

fn style_sheet(font: &str) -> String {
    format!(
        r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts><font><name val="{font}"/></font></fonts></styleSheet>"#
    )
}

fn string_table(text: &str) -> String {
    format!(
        r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>{text}</t></si></sst>"#
    )
}

/// The font, the shared string and the reported failure of a workbook.
type StylesAndStrings = (Option<String>, Option<String>, Option<String>);

/// Opens a workbook with these parts and additional relationships.
fn styles_and_strings(
    relationships: &str,
    parts: &[(&str, String)],
) -> Result<StylesAndStrings, String> {
    let workbook = workbook_json(&build_workbook(relationships, parts))?;
    let text = |value: &serde_json::Value| value.as_str().map(str::to_owned);
    Ok((
        text(&workbook["styles"]["fonts"][0]["name"]),
        text(&workbook["sharedStrings"][0]["text"]),
        text(&workbook["workbook"]["parseError"]),
    ))
}

/// ECMA-376 §12.3.15 and §12.3.20: the parts are the targets of implicit
/// relationships of the workbook, whatever their names are.
#[test]
fn styles_and_shared_strings_are_found_by_their_relationships() {
    for (base, styles, strings, styles_target, strings_target) in [
        (
            TRANSITIONAL,
            "xl/formats.xml",
            "xl/texts.xml",
            "formats.xml",
            "texts.xml",
        ),
        (
            STRICT,
            "xl/formats.xml",
            "xl/texts.xml",
            "formats.xml",
            "texts.xml",
        ),
        (
            TRANSITIONAL,
            "xl/a/styles.xml",
            "xl/a/sharedStrings.xml",
            "a/styles.xml",
            "a/sharedStrings.xml",
        ),
        (
            TRANSITIONAL,
            "book/s.xml",
            "book/t.xml",
            "/book/s.xml",
            "../book/t.xml",
        ),
        (
            TRANSITIONAL,
            "xl/Formats.xml",
            "xl/TEXTS.XML",
            "formats.xml",
            "texts.xml",
        ),
        (
            TRANSITIONAL,
            "xl/Styles.xml",
            "xl/SharedStrings.xml",
            "styles.xml",
            "/XL/sharedstrings.xml",
        ),
    ] {
        let relationships = relationship(&format!("{base}/styles"), styles_target)
            + &relationship(&format!("{base}/sharedStrings"), strings_target);
        // Unrelated parts under the usual names are not the workbook's.
        let mut parts = vec![
            (styles, style_sheet("Declared")),
            (strings, string_table("declared")),
        ];
        let expected = Ok((Some("Declared".into()), Some("declared".into()), None));
        assert_eq!(
            styles_and_strings(&relationships, &parts),
            expected,
            "{styles}"
        );
        if styles.eq_ignore_ascii_case("xl/styles.xml") {
            continue;
        }
        parts.push(("xl/styles.xml", style_sheet("Other")));
        parts.push(("xl/sharedStrings.xml", string_table("other")));
        assert_eq!(
            styles_and_strings(&relationships, &parts),
            expected,
            "{styles}"
        );
    }
}

/// Workbooks that opened by the usual names alone still do.
#[test]
fn usual_names_serve_without_a_usable_relationship() {
    let parts = [
        ("xl/styles.xml", style_sheet("Usual")),
        ("xl/sharedStrings.xml", string_table("usual")),
    ];
    let expected = Ok((Some("Usual".into()), Some("usual".into()), None));
    assert_eq!(styles_and_strings("", &parts), expected);
    for (styles, strings) in [
        ("missing.xml", "missing.xml"),
        ("http://example.com/styles.xml", "//host/texts.xml"),
    ] {
        let relationships = relationship(&format!("{TRANSITIONAL}/styles"), styles)
            + &relationship(&format!("{TRANSITIONAL}/sharedStrings"), strings);
        assert_eq!(
            styles_and_strings(&relationships, &parts),
            expected,
            "{styles}"
        );
        let external = relationships.replace("/>", r#" TargetMode="External"/>"#);
        assert_eq!(styles_and_strings(&external, &parts), expected, "{styles}");
    }
    // Another relationship type does not name the part.
    let foreign = relationship("http://example.com/styles", "worksheets/sheet1.xml")
        + &relationship("http://example.com/sharedStrings", "worksheets/sheet1.xml");
    assert_eq!(styles_and_strings(&foreign, &parts), expected);
}

/// A declared string table that is not there loses text, as a broken one
/// does: the workbook opens and reports it.
#[test]
fn a_missing_declared_shared_string_table_is_reported() {
    let relationships = relationship(&format!("{TRANSITIONAL}/sharedStrings"), "texts.xml");
    assert_eq!(
        styles_and_strings(&relationships, &[]),
        Ok((
            None,
            None,
            Some("xl/texts.xml: entry not found: xl/texts.xml".into())
        ))
    );
    assert_eq!(styles_and_strings("", &[]), Ok((None, None, None)));
    // So does a target that is no part name, without a part to fall back to.
    let invalid = relationship(&format!("{TRANSITIONAL}/sharedStrings"), "//host/texts.xml");
    let (_, _, reported) = styles_and_strings(&invalid, &[]).unwrap();
    assert!(reported.is_some_and(|error| error.contains("entry not found")));
    let invalid = relationship(&format!("{TRANSITIONAL}/styles"), "//host/styles.xml");
    assert!(styles_and_strings(&invalid, &[]).is_err());
}

// ── #773: corrupt sharedStrings surfaces (not silent) ────────────────────

/// Build a 1-sheet workbook whose one string cell (`A1`, `t="s"`) references
/// shared-string index 0. `shared_strings_xml` becomes `xl/sharedStrings.xml`
/// verbatim; pass malformed XML to simulate corruption, or `None` to omit it.
fn build_workbook_with_shared_strings(shared_strings_xml: Option<&str>) -> Vec<u8> {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>"#;
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Alpha" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let wb_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let styles = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>"#;
    let mut entries: Vec<(String, String)> = vec![
        ("xl/workbook.xml".into(), workbook.into()),
        ("xl/_rels/workbook.xml.rels".into(), wb_rels.into()),
        ("xl/worksheets/sheet1.xml".into(), sheet.into()),
        ("xl/styles.xml".into(), styles.into()),
    ];
    if let Some(ss) = shared_strings_xml {
        entries.push(("xl/sharedStrings.xml".into(), ss.into()));
    }
    let mut buf = Vec::new();
    {
        let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
        let o = zip::write::SimpleFileOptions::default();
        for (name, body) in &entries {
            w.start_file(name.as_str(), o).unwrap();
            w.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut w);
        w.finish().unwrap();
    }
    buf
}

/// Build a synthetic workbook whose one shared string ("課長") carries a
/// `<phoneticPr>` + two `<rPh>` runs, and whose sheet has an A1 cell with
/// `ph="1"` (opts into the furigana) and a B1 cell with the same string but
/// no `ph` (furigana off). Mirrors the ph=true/ph=false split of the
/// private fixtures. Styles include a small phonetic font at index 2.
fn build_phonetic_workbook() -> Vec<u8> {
    let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let sheet = format!(
        r#"<worksheet xmlns="{ns}"><sheetData><row r="1"><c r="A1" t="s" ph="1"><v>0</v></c><c r="B1" t="s"><v>0</v></c></row></sheetData></worksheet>"#
    );
    let ss = format!(
        r#"<sst xmlns="{ns}" count="2" uniqueCount="1"><si><t>課長</t><rPh sb="0" eb="1"><t>カ</t></rPh><rPh sb="1" eb="2"><t>チョウ</t></rPh><phoneticPr fontId="2" alignment="center"/></si></sst>"#
    );
    let workbook = format!(
        r#"<workbook xmlns="{ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Alpha" sheetId="1" r:id="rId1"/></sheets></workbook>"#
    );
    let wb_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let styles = format!(
        r#"<styleSheet xmlns="{ns}"><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><sz val="11"/><name val="Calibri"/></font><font><sz val="6"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>"#
    );
    let entries: Vec<(String, String)> = vec![
        ("xl/workbook.xml".into(), workbook),
        ("xl/_rels/workbook.xml.rels".into(), wb_rels.into()),
        ("xl/worksheets/sheet1.xml".into(), sheet),
        ("xl/styles.xml".into(), styles),
        ("xl/sharedStrings.xml".into(), ss),
    ];
    let mut buf = Vec::new();
    {
        let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
        let o = zip::write::SimpleFileOptions::default();
        for (name, body) in &entries {
            w.start_file(name.as_str(), o).unwrap();
            w.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut w);
        w.finish().unwrap();
    }
    buf
}

/// End-to-end (real zip → JSON): a `<si>` with `<rPh>`/`<phoneticPr>` surfaces
/// on the shared-string table, and the cell `ph` attribute flows onto the
/// per-cell `showPhonetic` flag. B1 (no `ph`) stays false even though it
/// references the SAME phonetic string — the reading is display-off there,
/// exactly like the private fixtures (rPh present, no cell opts in).
#[test]
fn phonetic_workbook_round_trips_rph_and_cell_ph() {
    let data = build_phonetic_workbook();
    // The full `ParsedWorkbook` (what `parse_xlsx` ships to TS) carries the
    // phonetic shared string in its `sharedStrings` table.
    let parsed = parse_xlsx_inner(&data).expect("workbook opens");
    let wb_json = serde_json::to_string(&parsed).unwrap();
    let wb: serde_json::Value = serde_json::from_str(&wb_json).unwrap();
    let si0 = &wb["sharedStrings"][0];
    assert_eq!(si0["text"].as_str(), Some("課長"), "base text only");
    let rph = si0["phoneticRuns"]
        .as_array()
        .expect("phoneticRuns present");
    assert_eq!(rph.len(), 2);
    assert_eq!(rph[0]["sb"].as_u64(), Some(0));
    assert_eq!(rph[0]["eb"].as_u64(), Some(1));
    assert_eq!(rph[0]["text"].as_str(), Some("カ"));
    assert_eq!(si0["phoneticPr"]["fontId"].as_u64(), Some(2));
    assert_eq!(si0["phoneticPr"]["alignment"].as_str(), Some("center"));
    // type absent → the consumer applies the fullwidthKatakana default.
    assert!(si0["phoneticPr"].get("type").is_none());

    // The sheet's A1 opts in (ph=1); B1 does not (schema default false).
    let ws = parse_sheet_json(&data, 0, "Alpha");
    let cells = ws["rows"][0]["cells"].as_array().unwrap();
    let a1 = cells.iter().find(|c| c["col"].as_u64() == Some(1)).unwrap();
    let b1 = cells.iter().find(|c| c["col"].as_u64() == Some(2)).unwrap();
    assert_eq!(a1["showPhonetic"].as_bool(), Some(true), "A1 ph=1 → show");
    assert!(
        b1.get("showPhonetic").is_none() || b1["showPhonetic"].as_bool() == Some(false),
        "B1 has no ph → showPhonetic omitted/false; got {b1}"
    );
}

mod lexical_depth_cases {
    include!("../../../../ooxml-common/tests/support/lexical_depth_cases.rs");
}

#[test]
fn optional_shared_strings_distinguish_lexical_depth_from_shallow_content_errors() {
    let baseline = build_workbook_with_shared_strings(Some("<broken"));
    let expected_sheet = parse_sheet_native(&baseline, 0, "Alpha").unwrap();
    for (name, xml, crossing) in lexical_depth_cases::lexical_depth_cases() {
        let bytes = build_workbook_with_shared_strings(Some(&xml));
        let workbook = parse_workbook_native(&bytes);
        let sheet = parse_sheet_native(&bytes, 0, "Alpha");
        if crossing {
            for error in [workbook.unwrap_err(), sheet.unwrap_err()] {
                let payload: serde_json::Value = serde_json::from_str(
                    error.strip_prefix("OOXML_RESOURCE_LIMIT:").expect(&error),
                )
                .unwrap();
                assert_eq!(payload["details"]["violation"]["metric"], "depth", "{name}");
            }
        } else {
            let result: serde_json::Value = serde_json::from_str(&workbook.expect(name)).unwrap();
            // The established tolerant path publishes the workbook with the
            // DOM error attributed to sharedStrings, and a usable sheet.
            let dom_error = roxmltree::Document::parse(&xml).unwrap_err().to_string();
            assert_eq!(
                result["parseError"],
                format!("xl/sharedStrings.xml: {dom_error}"),
                "{name}"
            );
            assert_eq!(sheet.expect(name), expected_sheet, "{name}");
        }
    }
}

/// #773: a PRESENT-but-corrupt `xl/sharedStrings.xml` (§18.4.9) silently
/// blanked every string cell before this fix. Now the workbook still opens (no
/// sheet is taken down) but the loss is SURFACED as a workbook-level,
/// part-tagged `parseError` — no longer silent.
#[test]
fn corrupt_shared_strings_surfaces_workbook_error() {
    // Unterminated element → parse_guarded fails on a part that IS present.
    let data = build_workbook_with_shared_strings(Some("<sst><si><t>hi"));
    let wb_json = parse_workbook_native(&data).expect("workbook still opens");
    let wb: serde_json::Value = serde_json::from_str(&wb_json).unwrap();
    let err = wb["parseError"]
        .as_str()
        .expect("corrupt sharedStrings surfaces a workbook-level parseError");
    assert!(
        err.starts_with("xl/sharedStrings.xml:"),
        "error names the offending part; got {err:?}"
    );
    // The sheet itself is NOT taken down — it still opens as a real sheet
    // (no per-sheet parseError), only its string cell is blank.
    let ws = parse_sheet_json(&data, 0, "Alpha");
    assert!(
        ws["parseError"].is_null(),
        "the sheet must still open (partial degradation, not a placeholder)"
    );
}

/// A HEALTHY sharedStrings.xml leaves NO workbook-level `parseError` (the
/// silent-degradation surfacing is inert for valid files — wire-unchanged).
#[test]
fn healthy_shared_strings_no_workbook_error() {
    let data = build_workbook_with_shared_strings(Some(
        r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>hi</t></si></sst>"#,
    ));
    let wb_json = parse_workbook_native(&data).expect("workbook opens");
    let wb: serde_json::Value = serde_json::from_str(&wb_json).unwrap();
    assert!(
        wb["parseError"].is_null(),
        "a healthy sharedStrings must not surface any parseError; got {wb}"
    );
    assert!(
        !wb_json.contains("parseError"),
        "healthy workbook JSON must not carry a parseError key"
    );
}

/// An ABSENT sharedStrings.xml is legitimate (a workbook with no string cells)
/// and must NOT surface a `parseError` — only a present-but-corrupt part does.
#[test]
fn absent_shared_strings_no_workbook_error() {
    let data = build_workbook_with_shared_strings(None);
    let wb_json = parse_workbook_native(&data).expect("workbook opens");
    let wb: serde_json::Value = serde_json::from_str(&wb_json).unwrap();
    assert!(
        wb["parseError"].is_null(),
        "an absent sharedStrings is normal, not a degradation; got {wb}"
    );
}
