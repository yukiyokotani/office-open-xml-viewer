use super::{
    merge_sheet_comments, parse_comments_xml, parse_threaded_comments_xml, XlsxCommentKind,
};
use crate::{parse_sheet_native, to_markdown_native};
use std::collections::HashMap;
use std::io::{Cursor, Write};

const TC_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

fn persons() -> HashMap<String, String> {
    let mut m = HashMap::new();
    m.insert("{p1}".to_string(), "Reviewer".to_string());
    m.insert("{p2}".to_string(), "Ops Team".to_string());
    m
}

fn workbook_with_threaded_comment(
    person_relationship: &str,
    person_parts: &[(&str, &str)],
) -> Vec<u8> {
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rSheet1"/></sheets></workbook>"#;
    let workbook_rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rSheet1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>{person_relationship}</Relationships>"#,
    );
    let worksheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#;
    let worksheet_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rThread" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>"#;
    let threaded_comments = format!(
        r#"<ThreadedComments xmlns="{TC_NS}"><threadedComment ref="A1" personId="{{p1}}" id="thread-1"><text>Review this.</text></threadedComment></ThreadedComments>"#,
    );

    let mut bytes = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
        let options = zip::write::SimpleFileOptions::default();
        for (path, body) in [
            ("xl/workbook.xml", workbook),
            ("xl/_rels/workbook.xml.rels", workbook_rels.as_str()),
            ("xl/worksheets/sheet1.xml", worksheet),
            ("xl/worksheets/_rels/sheet1.xml.rels", worksheet_rels),
            (
                "xl/threadedComments/threadedComment1.xml",
                threaded_comments.as_str(),
            ),
        ] {
            writer.start_file(path, options).unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        for (path, body) in person_parts {
            writer.start_file(path, options).unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut writer);
        writer.finish().unwrap();
    }
    bytes
}

fn parsed_thread_author(package: &[u8]) -> Option<String> {
    let json = parse_sheet_native(package, 0, "Sheet1").expect("sheet parses");
    let sheet: serde_json::Value = serde_json::from_str(&json).expect("sheet JSON");
    sheet["comments"][0]["author"].as_str().map(str::to_owned)
}

#[test]
fn resolves_persons_from_unconventional_workbook_relationship_target() {
    let package = workbook_with_threaded_comment(
        r#"<Relationship Id="rPersons" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="reviewers/custom-person-list.xml"/>"#,
        &[(
            "xl/reviewers/custom-person-list.xml",
            r#"<personList><person id="{p1}" displayName="Referenced Reviewer"/></personList>"#,
        )],
    );

    assert_eq!(
        parsed_thread_author(&package).as_deref(),
        Some("Referenced Reviewer")
    );
}

#[test]
fn markdown_collects_cell_comments_after_all_sheet_data() {
    let package = workbook_with_threaded_comment(
        r#"<Relationship Id="rPersons" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="reviewers/custom-person-list.xml"/>"#,
        &[(
            "xl/reviewers/custom-person-list.xml",
            r#"<personList><person id="{p1}" displayName="Referenced Reviewer"/></personList>"#,
        )],
    );

    let markdown = to_markdown_native(&package).expect("markdown projects");

    assert!(
        markdown.find("## Sheet1").unwrap() < markdown.find("## Review comments").unwrap(),
        "{markdown}"
    );
    assert!(markdown.contains("### Sheet1 — A1"), "{markdown}");
    assert!(
        markdown.contains("> **Referenced Reviewer**\n>\n> Review this."),
        "{markdown}"
    );
}

/// Sheet names, cell values and review comments are document text. The
/// output, parsed as GFM (tables, strikethrough, extended autolinks), may
/// contain only the converter's own heading, table and quote structure:
/// the document text forms no extra table, link, autolink, heading, list,
/// strikethrough, code or HTML node, and a lone CR cannot end the quote.
#[test]
fn markdown_sheet_names_cells_and_comments_form_no_markdown_structure() {
    const INLINE: &str = "&lt;img src=x onerror=alert(1)&gt; [x](javascript:alert(1)) https://evil.example/ www.evil.example a@evil.example ~~del~~ &amp;copy; `c`";
    const INLINE_TEXT: &str = "<img src=x onerror=alert(1)> [x](javascript:alert(1)) https://evil.example/ www.evil.example a@evil.example ~~del~~ &copy; `c`";
    const LINES: &str = "alpha&#13;&#13;```&#13;| a | b |&#13;| :-- | --: |&#13;forged | row&#13;# h&#13;&#160;# nbsp&#13;&#xFEFF;# bom&#13;&gt; q&#13;- item&#13;1. item&#13;===&#13;    Cost: 50% &amp; tax&#13;&#9;Tabbed: 2&#13;&#160;&#160;Kept nbsp&#13;&#x3000;Kept ideographic&#13;&#x2003;# Kept em";
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="&lt;b&gt;_x_ # www.evil.example" sheetId="1" r:id="rSheet1"/></sheets></workbook>"#;
    let workbook_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rSheet1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rPersons" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/></Relationships>"#;
    let cell = |reference: &str, text: &str| {
        format!(
            r#"<c r="{reference}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>"#
        )
    };
    let worksheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">{}{}{}</row><row r="2">{}{}{}</row></sheetData></worksheet>"#,
        cell("A1", INLINE),
        cell("B1", "a|b&#13;# c&#10;d, 50% done"),
        cell("C1", "&#160;# nbsp"),
        cell("A2", "| :-- | --: |"),
        cell("B2", "- item"),
        cell("C2", "#DIV/0!"),
    );
    let worksheet_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rThread" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>"#;
    let threaded_comments = format!(
        r#"<ThreadedComments xmlns="{TC_NS}"><threadedComment ref="A1" personId="{{p1}}" id="thread-1"><text>{INLINE}&#13;{LINES}</text></threadedComment></ThreadedComments>"#,
    );
    let persons = r#"<personList><person id="{p1}" displayName="[a](javascript:alert(1)) a@evil.example"/></personList>"#;

    let mut bytes = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
        let options = zip::write::SimpleFileOptions::default();
        for (path, body) in [
            ("xl/workbook.xml", workbook),
            ("xl/_rels/workbook.xml.rels", workbook_rels),
            ("xl/worksheets/sheet1.xml", worksheet.as_str()),
            ("xl/worksheets/_rels/sheet1.xml.rels", worksheet_rels),
            (
                "xl/threadedComments/threadedComment1.xml",
                threaded_comments.as_str(),
            ),
            ("xl/persons/person.xml", persons),
        ] {
            writer.start_file(path, options).unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut writer);
        writer.finish().unwrap();
    }

    let markdown = to_markdown_native(&bytes).expect("markdown projects");
    let gfm = ooxml_common::markdown::gfm_check::summarize(&markdown);

    assert_eq!(
        gfm.headings,
        [
            "<b>_x_ # www.evil.example",
            "Review comments",
            "<b>_x_ # www.evil.example — A1",
        ],
        "{markdown}"
    );
    assert_eq!(gfm.tables, 1, "{markdown}");
    assert_eq!(
        gfm.table_cells,
        [
            INLINE_TEXT,
            "a|b# cd, 50% done",
            "\u{a0}# nbsp",
            "| :-- | --: |",
            "- item",
            "#DIV/0!",
        ],
        "{markdown}"
    );
    assert_eq!(gfm.block_quotes, 1, "{markdown}");
    assert_eq!(
        (gfm.links, gfm.images, gfm.html, gfm.strikethrough, gfm.code),
        (0, 0, 0, 0, 0),
        "{markdown}"
    );
    assert_eq!((gfm.list_items, gfm.thematic_breaks), (0, 0), "{markdown}");
    for literal in [
        INLINE_TEXT,
        "[a](javascript:alert(1)) a@evil.example",
        "```",
        "| a | b |",
        "forged | row",
        "# h",
        "# bom",
        "> q",
        "1. item",
        "===",
        "Cost: 50% & tax",
        "Tabbed: 2",
        "\u{a0}\u{a0}Kept nbsp",
        "\u{3000}Kept ideographic",
        "\u{2003}# Kept em",
    ] {
        assert!(gfm.text.contains(literal), "{literal:?} in {markdown}");
    }
    // The lone CRs in the comment keep every line inside the quote.
    assert!(
        markdown.contains("> alpha\n> \n> \\`\\`\\`\n"),
        "{markdown}"
    );
}

#[test]
fn ignores_unreferenced_conventional_persons_part_poison() {
    let package = workbook_with_threaded_comment(
        r#"<Relationship Id="rPersons" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="reviewers/custom-person-list.xml"/>"#,
        &[
            (
                "xl/reviewers/custom-person-list.xml",
                r#"<personList><person id="{p1}" displayName="Referenced Reviewer"/></personList>"#,
            ),
            (
                "xl/persons/person.xml",
                r#"<personList><person id="{p1}" displayName="Unreferenced Poison"/></personList>"#,
            ),
        ],
    );

    assert_eq!(
        parsed_thread_author(&package).as_deref(),
        Some("Referenced Reviewer")
    );
}

#[test]
fn external_person_relationship_is_not_treated_as_a_package_part() {
    let package = workbook_with_threaded_comment(
        r#"<Relationship Id="rPersons" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="https://example.invalid/person-list.xml" TargetMode="External"/>"#,
        &[(
            "xl/persons/person.xml",
            r#"<personList><person id="{p1}" displayName="Unreferenced Poison"/></personList>"#,
        )],
    );

    assert_eq!(parsed_thread_author(&package), None);
}

/// MS-XLSX top-level comments retain their source identity and metadata.
#[test]
fn resolves_ref_person_and_text() {
    let xml = format!(
        r#"<ThreadedComments xmlns="{TC_NS}"><threadedComment ref="B1" personId="{{p1}}" id="a"><text>Set the status.</text></threadedComment><threadedComment ref="C3" personId="{{p2}}" id="b"><text>Verify qty.</text></threadedComment></ThreadedComments>"#
    );
    let cs = parse_threaded_comments_xml(&xml, &persons());
    assert_eq!(cs.len(), 2);
    assert!(matches!(cs[0].kind, XlsxCommentKind::Thread));
    assert_eq!(cs[0].cell_ref, "B1");
    assert_eq!(cs[0].id.as_deref(), Some("a"));
    assert_eq!(cs[0].person_id.as_deref(), Some("{p1}"));
    assert_eq!(cs[0].author.as_deref(), Some("Reviewer"));
    assert_eq!(cs[0].text, "Set the status.");
    assert_eq!(cs[1].author.as_deref(), Some("Ops Team"));
}

/// Structured records are additive: the historical flattened `text` wire
/// field remains available while `root_text` and `replies` preserve identity.
#[test]
fn replies_remain_structured_in_one_thread() {
    let xml = format!(
        r#"<ThreadedComments xmlns="{TC_NS}"><threadedComment ref="A1" personId="{{p1}}" id="a" dT="2026-08-20T09:00:00Z" done="1"><text>Question?</text></threadedComment><threadedComment personId="{{p2}}" id="b" parentId="a" dT="2026-08-20T09:01:00Z"><text>Answer.</text></threadedComment></ThreadedComments>"#
    );
    let cs = parse_threaded_comments_xml(&xml, &persons());
    assert_eq!(cs.len(), 1, "one comment per cell");
    assert_eq!(cs[0].cell_ref, "A1");
    assert_eq!(
        cs[0].author.as_deref(),
        Some("Reviewer"),
        "first author kept"
    );
    assert_eq!(cs[0].root_text.as_deref(), Some("Question?"));
    assert_eq!(cs[0].text, "Question?\nAnswer.");
    assert_eq!(cs[0].date.as_deref(), Some("2026-08-20T09:00:00Z"));
    assert_eq!(cs[0].resolved, Some(true));
    assert_eq!(cs[0].replies.len(), 1);
    assert_eq!(cs[0].replies[0].id, "b");
    assert_eq!(cs[0].replies[0].parent_id, "a");
    assert_eq!(cs[0].replies[0].author.as_deref(), Some("Ops Team"));
    assert_eq!(cs[0].replies[0].text, "Answer.");
}

/// An unknown `personId` leaves the author as None (no persons part).
#[test]
fn unknown_person_is_none() {
    let xml = format!(
        r#"<ThreadedComments xmlns="{TC_NS}"><threadedComment ref="A1" personId="{{zzz}}" id="a"><text>hi</text></threadedComment></ThreadedComments>"#
    );
    let cs = parse_threaded_comments_xml(&xml, &HashMap::new());
    assert_eq!(cs[0].author, None);
    assert_eq!(cs[0].text, "hi");
}

/// Invalid identity graphs are not repaired by document-order guesses.
/// A valid independent thread remains available.
#[test]
fn ambiguous_or_cyclic_threads_fail_closed() {
    let xml = format!(
        r#"<ThreadedComments xmlns="{TC_NS}"><threadedComment ref="A1" personId="{{p1}}" id="duplicate"><text>first</text></threadedComment><threadedComment ref="B1" personId="{{p2}}" id="duplicate"><text>second</text></threadedComment><threadedComment personId="{{p1}}" id="cycle-a" parentId="cycle-b"><text>a</text></threadedComment><threadedComment personId="{{p2}}" id="cycle-b" parentId="cycle-a"><text>b</text></threadedComment><threadedComment ref="C1" personId="{{p1}}" id="valid"><text>kept</text></threadedComment><threadedComment personId="{{p2}}" id="reply" parentId="valid"><text>reply</text></threadedComment></ThreadedComments>"#
    );
    let cs = parse_threaded_comments_xml(&xml, &persons());
    assert_eq!(cs.len(), 1);
    assert_eq!(cs[0].id.as_deref(), Some("valid"));
    assert_eq!(cs[0].replies.len(), 1);
    assert_eq!(cs[0].replies[0].id, "reply");
}

/// A compatibility note for a threaded cell is suppressed, while an
/// independent classic note on the same worksheet remains available.
#[test]
fn threaded_and_classic_comments_reconcile_by_authored_identity() {
    const ID: &str = "{01234567-89AB-CDEF-0123-456789ABCDEF}";
    let threaded_xml = format!(
        r#"<ThreadedComments xmlns="{TC_NS}"><threadedComment ref="Z9" personId="{{p1}}" id="{ID}"><text>structured</text></threadedComment></ThreadedComments>"#
    );
    let classic_xml = format!(
        r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"><authors><author>tc={ID}</author><author>Legacy</author></authors><commentList><comment ref="A1" authorId="0" x15ac:uid="{ID}"><text><t>compatibility copy</t></text></comment><comment ref="B2" authorId="1"><text><t>real note</t></text></comment></commentList></comments>"#
    );
    let comments = merge_sheet_comments(
        Some(parse_threaded_comments_xml(&threaded_xml, &persons())),
        parse_comments_xml(&classic_xml),
    );
    assert_eq!(comments.len(), 2);
    assert!(matches!(comments[0].kind, XlsxCommentKind::Thread));
    assert_eq!(comments[0].cell_ref, "A1");
    assert!(matches!(comments[1].kind, XlsxCommentKind::Note));
    assert_eq!(comments[1].cell_ref, "B2");
}

#[test]
fn copied_placeholders_create_occurrences_and_orphans_stay_hidden() {
    const ID: &str = "{01234567-89AB-CDEF-0123-456789ABCDEF}";
    const ORPHAN: &str = "{11111111-2222-3333-4444-555555555555}";
    let threaded_xml = format!(
        r#"<ThreadedComments xmlns="{TC_NS}"><threadedComment ref="Z9" personId="{{p1}}" id="{ID}"><text>structured</text></threadedComment></ThreadedComments>"#
    );
    let classic_xml = format!(
        r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"><authors><author>tc={ID}</author><author>tc={ORPHAN}</author><author>ordinary</author></authors><commentList><comment ref="A1" authorId="0" x15ac:uid="{ID}"><text><t>copy one</t></text></comment><comment ref="C3" authorId="0" x15ac:uid="{ID}"><text><t>copy two</t></text></comment><comment ref="D4" authorId="1" x15ac:uid="{ORPHAN}"><text><t>orphan</t></text></comment><comment ref="E5" authorId="2" x15ac:uid="{ID}"><text><t>same uid, not a placeholder</t></text></comment></commentList></comments>"#
    );

    let comments = merge_sheet_comments(
        Some(parse_threaded_comments_xml(&threaded_xml, &persons())),
        parse_comments_xml(&classic_xml),
    );
    assert_eq!(
        comments
            .iter()
            .map(|comment| comment.cell_ref.as_str())
            .collect::<Vec<_>>(),
        vec!["A1", "C3", "E5"]
    );
    assert!(matches!(comments[0].kind, XlsxCommentKind::Thread));
    assert!(matches!(comments[1].kind, XlsxCommentKind::Thread));
    assert!(matches!(comments[2].kind, XlsxCommentKind::Note));
}

#[test]
fn empty_threaded_part_hides_only_compatibility_placeholders() {
    const ORPHAN: &str = "{11111111-2222-3333-4444-555555555555}";
    let classic_xml = format!(
        r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"><authors><author>tc={ORPHAN}</author><author>ordinary</author></authors><commentList><comment ref="A1" authorId="0" x15ac:uid="{ORPHAN}"><text><t>orphan compatibility record</t></text></comment><comment ref="B2" authorId="1"><text><t>real note</t></text></comment></commentList></comments>"#
    );

    let comments = merge_sheet_comments(Some(Vec::new()), parse_comments_xml(&classic_xml));
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].cell_ref, "B2");
    assert_eq!(comments[0].text, "real note");
}

#[test]
fn invalid_threaded_records_still_hide_compatibility_placeholders() {
    const ORPHAN: &str = "{11111111-2222-3333-4444-555555555555}";
    let threaded_xml = format!(
        r#"<ThreadedComments xmlns="{TC_NS}"><threadedComment ref="A1" personId="{{p1}}"><text>missing identity</text></threadedComment></ThreadedComments>"#
    );
    let classic_xml = format!(
        r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"><authors><author>tc={ORPHAN}</author><author>ordinary</author></authors><commentList><comment ref="A1" authorId="0" x15ac:uid="{ORPHAN}"><text><t>orphan compatibility record</t></text></comment><comment ref="B2" authorId="1"><text><t>real note</t></text></comment></commentList></comments>"#
    );

    let parsed = parse_threaded_comments_xml(&threaded_xml, &persons());
    assert!(parsed.is_empty());
    let comments = merge_sheet_comments(Some(parsed), parse_comments_xml(&classic_xml));
    assert_eq!(
        comments
            .iter()
            .map(|comment| comment.cell_ref.as_str())
            .collect::<Vec<_>>(),
        vec!["B2"]
    );
}

#[test]
fn classic_only_sheet_does_not_apply_threaded_placeholder_rules() {
    const ID: &str = "{01234567-89AB-CDEF-0123-456789ABCDEF}";
    let classic_xml = format!(
        r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"><authors><author>tc={ID}</author></authors><commentList><comment ref="A1" authorId="0" x15ac:uid="{ID}"><text><t>classic-only authored record</t></text></comment></commentList></comments>"#
    );

    let comments = merge_sheet_comments(None, parse_comments_xml(&classic_xml));
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].cell_ref, "A1");
    assert_eq!(comments[0].text, "classic-only authored record");
}
