//! Workbook-level tests of the spreadsheet reader over synthetic packages.

use super::*;
use crate::package::tests::{manifest, package_bytes};
use crate::package::PackageLimits;
use ooxml_common::resource::OoxmlFormat;

const ODS: &str = "application/vnd.oasis.opendocument.spreadsheet";
const NS: &str = concat!(
    r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
    r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "#,
    r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
    r#"xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" "#,
    r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" "#,
    r#"xmlns:xlink="http://www.w3.org/1999/xlink" "#,
    r#"xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" "#,
    r#"xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" "#,
    r#"xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0""#,
);

fn content(automatic: &str, body: &str) -> String {
    format!(
        r#"<office:document-content {NS} office:version="1.3"><office:automatic-styles>{automatic}</office:automatic-styles><office:body><office:spreadsheet>{body}</office:spreadsheet></office:body></office:document-content>"#
    )
}

fn styles(common: &str) -> String {
    format!(
        r#"<office:document-styles {NS} office:version="1.3"><office:styles><style:style style:name="Default" style:family="table-cell"/>{common}</office:styles></office:document-styles>"#
    )
}

/// Read a package of `files` (manifest and mimetype added).
fn read_files(files: &[(&str, &[u8])]) -> Result<OdsWorkbook, String> {
    let manifest = manifest(ODS, "");
    let mut all: Vec<(&str, &[u8])> = vec![("META-INF/manifest.xml", manifest.as_bytes())];
    all.extend_from_slice(files);
    let package = OdfPackage::open(
        package_bytes(ODS, &all),
        OoxmlFormat::Xlsx,
        PackageLimits::default(),
        &MEDIA_TYPES,
    )?;
    read(&package)
}

/// Read `content` and `styles` holding at most `limit` bytes: the workbook
/// (or its rejection), the bytes held at the peak and the steps taken.
fn read_measured_text(
    content: &str,
    styles: &str,
    limit: usize,
) -> (Result<OdsWorkbook, String>, usize, u64) {
    let manifest = manifest(ODS, "");
    let files: Vec<(&str, &[u8])> = vec![
        ("META-INF/manifest.xml", manifest.as_bytes()),
        ("content.xml", content.as_bytes()),
        ("styles.xml", styles.as_bytes()),
    ];
    let package = OdfPackage::open(
        package_bytes(ODS, &files),
        OoxmlFormat::Xlsx,
        PackageLimits::default(),
        &MEDIA_TYPES,
    )
    .unwrap();
    read_measured(&package, limit)
}

/// A styles part whose `Default` cell style uses font face `F`, declared
/// with a `family_len`-byte family name.
fn styles_with_default_family(family_len: usize, common: &str) -> String {
    format!(
        r#"<office:document-styles {NS} office:version="1.3"><office:font-face-decls><style:font-face style:name="F" svg:font-family="{}"/></office:font-face-decls><office:styles><style:style style:name="Default" style:family="table-cell"><style:text-properties style:font-name="F"/></style:style>{common}</office:styles></office:document-styles>"#,
        "f".repeat(family_len)
    )
}

fn read_text(content: &str, styles: Option<&str>) -> Result<OdsWorkbook, String> {
    let mut files: Vec<(&str, &[u8])> = vec![("content.xml", content.as_bytes())];
    if let Some(styles) = styles {
        files.push(("styles.xml", styles.as_bytes()));
    }
    read_files(&files)
}

fn table(rows: &str) -> String {
    format!(r#"<table:table table:name="Sheet1">{rows}</table:table>"#)
}

#[test]
fn a_package_without_styles_xml_reads() {
    let workbook = read_text(
        &content(
            "",
            &table(r#"<table:table-row><table:table-cell office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell></table:table-row>"#),
        ),
        None,
    )
    .unwrap();
    let cell = &workbook.sheets[0].rows[0].cells[0];
    assert!(matches!(cell.value, xlsx_model::CellValue::Number { number } if number == 7.0));
}

#[test]
fn xf_zero_is_the_default_cell_style() {
    let workbook = read_text(
        &content(
            r##"<style:style style:name="red" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#ff0000"/></style:style>"##,
            &table(r#"<table:table-row><table:table-cell table:style-name="red" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell></table:table-row>"#),
        ),
        Some(&styles("")),
    )
    .unwrap();
    let styles = workbook.styles.as_ref().unwrap();
    // xf 0 paints no fill; the red cell has its own xf.
    assert_eq!(
        styles.fills[styles.cell_xfs[0].fill_id as usize].pattern_type,
        "none"
    );
    let cells = &workbook.sheets[0].rows[0].cells;
    assert_ne!(cells[0].style_index, Some(0));
    assert_eq!(cells[1].style_index, Some(0));
}

#[test]
fn repeated_links_cover_every_cell_and_are_bounded() {
    let linked = |url: &str, cols: u32, rows: u32| {
        content(
            "",
            &table(&format!(
                r#"<table:table-row table:number-rows-repeated="{rows}"><table:table-cell table:number-columns-repeated="{cols}" office:value-type="string"><text:p><text:a xlink:href="{url}">x</text:a></text:p></table:table-cell></table:table-row>"#
            )),
        )
    };
    let workbook = read_text(&linked("https://example.test/", 300, 2), Some(&styles(""))).unwrap();
    // Every repeated cell carries the link: nothing is cut at 256.
    assert_eq!(workbook.sheets[0].worksheet.hyperlinks.len(), 600);
    // 256 × 256 copies of a 100 kB URL exceed the model budget.
    let url = format!("https://example.test/{}", "a".repeat(100_000));
    let error = read_text(&linked(&url, 256, 256), Some(&styles("")))
        .err()
        .unwrap();
    assert_eq!(error, resource("model size"));
}

#[test]
fn package_references_resolve_as_iris() {
    let png = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\0\x01\0\0\0\x01\x08\x06\0\0\0\x1f\x15\xc4\x89";
    let chart_content = format!(
        r#"<office:document-content {NS} office:version="1.3"><office:body><office:chart><chart:chart chart:class="chart:line"/></office:chart></office:body></office:document-content>"#
    );
    let body = table(concat!(
        r#"<table:table-row><table:table-cell>"#,
        r#"<draw:frame svg:width="2cm" svg:height="1cm"><draw:image xlink:href="Pictures/a%20b.png"/></draw:frame>"#,
        r#"<draw:frame svg:width="4cm" svg:height="3cm"><draw:object xlink:href="./Object%201"/></draw:frame>"#,
        r#"</table:table-cell></table:table-row>"#
    ));
    let content = content("", &body);
    let styles = styles("");
    let workbook = read_files(&[
        ("content.xml", content.as_bytes()),
        ("styles.xml", styles.as_bytes()),
        ("Pictures/a b.png", png),
        ("Object 1/content.xml", chart_content.as_bytes()),
    ])
    .unwrap();
    let worksheet = &workbook.sheets[0].worksheet;
    assert_eq!(worksheet.images.len(), 1);
    assert_eq!(worksheet.images[0].image_path, "Pictures/a b.png");
    assert_eq!(worksheet.charts.len(), 1);
    assert!(worksheet.charts[0].chart.chart_type.starts_with("line"));
}

#[test]
fn standard_cell_style_conditions_apply() {
    let automatic = concat!(
        r#"<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Default">"#,
        r#"<style:map style:condition="cell-content()&gt;0" style:apply-style-name="Good" style:base-cell-address="Sheet1.B2"/>"#,
        r#"<style:map style:condition="is-true-formula(of:[.A1]&gt;5)" style:apply-style-name="Good" style:base-cell-address="Sheet1.A1"/>"#,
        r#"</style:style>"#
    );
    let common = r##"<style:style style:name="Good" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#00ff00"/></style:style>"##;
    let body = table(concat!(
        r#"<table:table-row><table:table-cell/></table:table-row>"#,
        r#"<table:table-row table:number-rows-repeated="2"><table:table-cell/><table:table-cell table:style-name="ce1" office:value-type="float" office:value="3"><text:p>3</text:p></table:table-cell></table:table-row>"#
    ));
    let workbook = read_text(&content(automatic, &body), Some(&styles(common))).unwrap();
    let formats = &workbook.sheets[0].worksheet.conditional_formats;
    assert_eq!(formats.len(), 1);
    let format = &formats[0];
    assert_eq!(
        (
            format.sqref[0].top,
            format.sqref[0].left,
            format.sqref[0].bottom,
            format.sqref[0].right
        ),
        (2, 2, 3, 2)
    );
    match &format.rules[0] {
        xlsx_model::CfRule::CellIs {
            operator,
            formulas,
            dxf_id,
            ..
        } => {
            assert_eq!(
                (operator.as_str(), formulas.as_slice()),
                ("greaterThan", &["0".to_string()][..])
            );
            let styles = workbook.styles.as_ref().unwrap();
            let dxf = &styles.dxfs[dxf_id.unwrap() as usize];
            assert_eq!(
                dxf.fill.as_ref().unwrap().fg_color.as_deref(),
                Some("00FF00")
            );
        }
        other => panic!("{other:?}"),
    }
    // The formula is restated from its base cell A1 to the range's B2.
    match &format.rules[1] {
        xlsx_model::CfRule::Expression { formula, .. } => assert_eq!(formula, "B2>5"),
        other => panic!("{other:?}"),
    }
}

#[test]
fn calcext_conditions_supersede_style_maps() {
    let automatic = r#"<style:style style:name="ce1" style:family="table-cell"><style:map style:condition="cell-content()&gt;0" style:apply-style-name="Good"/></style:style>"#;
    let common = r##"<style:style style:name="Good" style:family="table-cell"><style:table-cell-properties fo:background-color="#00ff00"/></style:style>"##;
    let body = r#"<table:table table:name="Sheet1"><table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="3"/></table:table-row><calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Sheet1.A1:Sheet1.A1"><calcext:condition calcext:apply-style-name="Good" calcext:value="&lt;0" calcext:base-cell-address="Sheet1.A1"/></calcext:conditional-format></calcext:conditional-formats></table:table>"#;
    let workbook = read_text(&content(automatic, body), Some(&styles(common))).unwrap();
    let formats = &workbook.sheets[0].worksheet.conditional_formats;
    assert_eq!(formats.len(), 1);
    assert!(
        matches!(&formats[0].rules[0], xlsx_model::CfRule::CellIs { operator, .. } if operator == "lessThan")
    );
}

/// `calcext:show-value="false"` leaves the bar or the icon alone in the cell.
#[test]
fn bars_and_icon_sets_can_hide_the_value() {
    let entry = r#"<calcext:formatting-entry calcext:type="percent" calcext:value="0"/>"#;
    let hidden = |show: &str| {
        let rules = format!(
            r#"<calcext:data-bar {show}>{entry}{entry}</calcext:data-bar><calcext:icon-set calcext:icon-set-type="3Arrows" {show}>{entry}{entry}{entry}</calcext:icon-set>"#
        );
        let body = format!(
            r#"<table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="float" office:value="3"/></table:table-row><calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Sheet1.A1:Sheet1.A1">{rules}</calcext:conditional-format></calcext:conditional-formats></table:table>"#
        );
        let workbook = read_text(&content("", &body), Some(&styles(""))).unwrap();
        let formats = &workbook.sheets[0].worksheet.conditional_formats;
        let rules = formats.iter().flat_map(|format| &format.rules);
        rules
            .map(|rule| match rule {
                xlsx_model::CfRule::DataBar { hide_value, .. }
                | xlsx_model::CfRule::IconSet { hide_value, .. } => *hide_value,
                other => panic!("{other:?}"),
            })
            .collect::<Vec<_>>()
    };
    assert_eq!(hidden(r#"calcext:show-value="false""#), [true, true]);
    assert_eq!(hidden(""), [false, false]);
}

/// The bars of LibreOffice run from an axis, whose attributes are `calcext`.
#[test]
fn data_bars_have_an_axis() {
    let body = r##"<table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="float" office:value="3"/></table:table-row><calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Sheet1.A1:Sheet1.A1"><calcext:data-bar calcext:axis-position="middle" calcext:axis-color="#010203" calcext:negative-color="#ff0000"/></calcext:conditional-format></calcext:conditional-formats></table:table>"##;
    let workbook = read_text(&content("", body), Some(&styles(""))).unwrap();
    let rule = &workbook.sheets[0].worksheet.conditional_formats[0].rules[0];
    let xlsx_model::CfRule::DataBar {
        axis: Some(axis), ..
    } = rule
    else {
        panic!("{rule:?}");
    };
    assert_eq!(axis.position.as_deref(), Some("middle"));
    assert_eq!(axis.color.as_deref(), Some("010203"));
    assert_eq!(axis.negative_color.as_deref(), Some("FF0000"));
}

/// LibreOffice names the style of a conditional format by its display name;
/// the style element carries the encoded name.
#[test]
fn a_conditional_format_finds_its_style_by_display_name() {
    let common = r##"<style:style style:name="Mark_5f_1" style:display-name="Mark_1" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#00ff00"/></style:style>"##;
    let body = r#"<table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="float" office:value="3"/></table:table-row><calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Sheet1.A1:Sheet1.A1"><calcext:condition calcext:apply-style-name="Mark_1" calcext:value="&gt;0" calcext:base-cell-address="Sheet1.A1"/></calcext:conditional-format></calcext:conditional-formats></table:table>"#;
    let workbook = read_text(&content("", body), Some(&styles(common))).unwrap();
    let fill = workbook.styles.as_ref().unwrap().dxfs[0]
        .fill
        .as_ref()
        .unwrap();
    assert!(format!("{fill:?}").to_lowercase().contains("00ff00"));
    // Its encoded name names nothing.
    let encoded = body.replace(r#""Mark_1""#, r#""Mark_5f_1""#);
    let workbook = read_text(&content("", &encoded), Some(&styles(common))).unwrap();
    assert!(workbook.styles.as_ref().unwrap().dxfs[0].fill.is_none());
}

/// `style:map` names a style by its encoded name, which LibreOffice writes, or
/// by its display name (LibreOffice's PDF of these five). A `calcext`
/// condition of another table names it by the display name only.
#[test]
fn a_style_map_finds_its_style_by_either_name() {
    let style = |name: &str, colour: &str| {
        format!(
            r##"<style:style style:name={name} style:family="table-cell"><style:table-cell-properties fo:background-color="#{colour}"/></style:style>"##
        )
    };
    let common = [
        style(r#""Good""#, "ff0000"),
        style(r#""My_20_Style" style:display-name="My Style""#, "00ff00"),
        style(r#""Plain""#, "0000ff"),
        style(r#""Other" style:display-name="Shown""#, "ffff00"),
    ]
    .concat();
    let cases = [
        ("Good", "ff0000"),
        ("My_20_Style", "00ff00"),
        ("My Style", "00ff00"),
        ("Plain", "0000ff"),
        ("Other", "ffff00"),
    ];
    let (mut automatic, mut cells) = (String::new(), String::new());
    for (index, (name, _)) in cases.iter().enumerate() {
        automatic += &format!(
            r#"<style:style style:name="ce{index}" style:family="table-cell"><style:map style:condition="cell-content()&gt;0" style:apply-style-name="{name}"/></style:style>"#
        );
        cells += &format!(
            r#"<table:table-cell table:style-name="ce{index}" office:value-type="float" office:value="3"/>"#
        );
    }
    let body = format!(
        r#"<table:table table:name="A"><table:table-row>{cells}</table:table-row></table:table><table:table table:name="B"><table:table-row><table:table-cell office:value-type="float" office:value="3"/></table:table-row><calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="B.A1:B.A1"><calcext:condition calcext:apply-style-name="Other" calcext:value="&gt;0" calcext:base-cell-address="B.A1"/></calcext:conditional-format></calcext:conditional-formats></table:table>"#
    );
    let workbook = read_text(&content(&automatic, &body), Some(&styles(&common))).unwrap();
    let dxfs = &workbook.styles.as_ref().unwrap().dxfs;
    let fill = |sheet: usize, format: usize| {
        let rule = &workbook.sheets[sheet].worksheet.conditional_formats[format].rules[0];
        let xlsx_model::CfRule::CellIs { dxf_id, .. } = rule else {
            panic!("{rule:?}");
        };
        let fill = &dxfs[dxf_id.unwrap() as usize].fill;
        fill.as_ref().map(|fill| format!("{fill:?}").to_lowercase())
    };
    for (index, (name, colour)) in cases.iter().enumerate() {
        assert!(fill(0, index).unwrap().contains(colour), "{name}");
    }
    assert_eq!(fill(1, 0), None);
}

/// `drawooo:display="none"`: LibreOffice draws the object, or the whole
/// group, nowhere.
#[test]
fn hidden_drawings_are_left_out() {
    let rect = r#"svg:x="0cm" svg:y="0cm" svg:width="2cm" svg:height="2cm"/>"#;
    let body = format!(
        r#"<table:table xmlns:drawooo="http://openoffice.org/2010/draw" table:name="Sheet1"><table:shapes><draw:rect drawooo:display="none" {rect}<draw:g drawooo:display="none"><draw:rect {rect}</draw:g><draw:rect drawooo:display="screen" {rect}</table:shapes><table:table-row><table:table-cell/></table:table-row></table:table>"#
    );
    let workbook = read_text(&content("", &body), Some(&styles(""))).unwrap();
    assert_eq!(workbook.sheets[0].worksheet.shape_groups.len(), 1);
}

/// A conditional formula of the model is relative to the top row and left
/// column of all its ranges, whichever range is written first.
#[test]
fn conditional_formulas_are_restated_to_the_corner_of_all_ranges() {
    let common = r##"<style:style style:name="Good" style:family="table-cell"><style:table-cell-properties fo:background-color="#00ff00"/></style:style>"##;
    let body = r#"<table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="float" office:value="3"/></table:table-row><calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Sheet1.B5:Sheet1.B6 Sheet1.C2:Sheet1.C3"><calcext:condition calcext:apply-style-name="Good" calcext:value="formula-is([.E5]&gt;1)" calcext:base-cell-address="Sheet1.B5"/></calcext:conditional-format></calcext:conditional-formats></table:table>"#;
    let workbook = read_text(&content("", body), Some(&styles(common))).unwrap();
    match &workbook.sheets[0].worksheet.conditional_formats[0].rules[0] {
        xlsx_model::CfRule::Expression { formula, .. } => assert_eq!(formula, "E2>1"),
        other => panic!("{other:?}"),
    }
}

#[test]
fn draw_path_reads_its_svg_path_data() {
    let body = r#"<table:table table:name="Sheet1"><table:shapes><draw:path svg:x="0cm" svg:y="0cm" svg:width="2cm" svg:height="2cm" svg:viewBox="0 0 100 100" svg:d="M0 0 L100 0 L50 100 Z"/><draw:polygon svg:x="0cm" svg:y="0cm" svg:width="2cm" svg:height="2cm" svg:viewBox="0 0 10 10" draw:points="0,0 10,0 5,10"/></table:shapes><table:table-row><table:table-cell/></table:table-row></table:table>"#;
    let workbook = read_text(&content("", body), Some(&styles(""))).unwrap();
    let groups = &workbook.sheets[0].worksheet.shape_groups;
    assert_eq!(groups.len(), 2);
    for group in groups {
        match &group.shapes[0].geom {
            xlsx_model::ShapeGeom::Custom { paths } => {
                assert!(matches!(
                    paths[0].commands.last(),
                    Some(xlsx_model::PathCmd::Close)
                ));
            }
            other => panic!("{other:?}"),
        }
    }
}

#[test]
fn unbounded_inputs_reject() {
    // A `text:s` run larger than the model: rejected while it is written,
    // in a cell, a note and a text box alike.
    for holder in [
        r#"<table:table-cell office:value-type="string"><text:p><text:s text:c="18446744073709551615"/></text:p></table:table-cell>"#,
        r#"<table:table-cell><office:annotation><text:p><text:s text:c="4000000000"/></text:p></office:annotation></table:table-cell>"#,
        r#"<table:table-cell><draw:frame svg:width="2cm" svg:height="1cm"><draw:text-box><text:p><text:s text:c="4000000000"/></text:p></draw:text-box></draw:frame></table:table-cell>"#,
    ] {
        let spaces = content(
            "",
            &table(&format!("<table:table-row>{holder}</table:table-row>")),
        );
        assert_eq!(
            read_measured_text(&spaces, &styles(""), 8 << 20).0.err(),
            Some(resource("model size")),
            "{holder}"
        );
    }
    // A count beyond the platform's integers rejects; it is not one space.
    let huge = content(
        "",
        &table(
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p>a<text:s text:c="99999999999999999999999"/>b</text:p></table:table-cell></table:table-row>"#,
        ),
    );
    assert_eq!(
        read_text(&huge, Some(&styles(""))).err(),
        Some(resource("text space"))
    );
    // A parent chain past the style bound, and a cycle.
    let chain: String = (0..80)
        .map(|i| {
            let parent = if i == 0 { "Default".to_string() } else { format!("s{}", i - 1) };
            format!(r#"<style:style style:name="s{i}" style:family="table-cell" style:parent-style-name="{parent}"/>"#)
        })
        .collect();
    let plain = content(
        "",
        &table("<table:table-row><table:table-cell/></table:table-row>"),
    );
    assert_eq!(
        read_text(&plain, Some(&styles(&chain))).err(),
        Some(crate::error::resource("style inheritance depth"))
    );
    let cycle = r#"<style:style style:name="a" style:family="table-cell" style:parent-style-name="b"/><style:style style:name="b" style:family="table-cell" style:parent-style-name="a"/>"#;
    assert!(read_text(&plain, Some(&styles(cycle)))
        .err()
        .is_some_and(|e| crate::error::is_invalid(&e)));
    // A sparkline over a range past its bound.
    let sparkline = content(
        "",
        r#"<table:table table:name="Sheet1"><table:table-row><table:table-cell/></table:table-row><calcext:sparkline-groups><calcext:sparkline-group><calcext:sparklines><calcext:sparkline calcext:cell-address="Sheet1.A1" calcext:data-range="Sheet1.A1:Sheet1.Z100000"/></calcext:sparklines></calcext:sparkline-group></calcext:sparkline-groups></table:table>"#,
    );
    assert_eq!(
        read_text(&sparkline, Some(&styles(""))).err(),
        Some(resource("sparkline range"))
    );
}

#[test]
fn repeated_notes_hold_their_expanded_text() {
    // A note of 1 MiB of `text:s` spaces repeated across 1024 columns holds
    // 1 GiB of text: the copies are counted as they are made.
    let note = |cols: u32| {
        content(
            "",
            &table(&format!(
                r#"<table:table-row><table:table-cell table:number-columns-repeated="{cols}"><office:annotation><text:p><text:s text:c="1048576"/></text:p></office:annotation></table:table-cell></table:table-row>"#
            )),
        )
    };
    let workbook = read_text(&note(2), Some(&styles(""))).unwrap();
    let comments = &workbook.sheets[0].worksheet.comments;
    assert_eq!(comments.len(), 2);
    assert_eq!(comments[1].cell_ref, "B1");
    assert_eq!(comments[1].text.len(), 1024 * 1024);
    assert_eq!(
        read_text(&note(1024), Some(&styles(""))).err(),
        Some(resource("model size"))
    );
}

#[test]
fn repeated_rich_text_holds_its_run_fonts() {
    // A one-character span whose font family is 1 KiB (the bound), repeated
    // over 16 × 16 cells: every copy holds the family name.
    let rich_with = |family: &str, rows: u32, cols: u32| {
        content(
            &format!(
                r#"<style:style style:name="T1" style:family="text"><style:text-properties fo:font-family="{family}"/></style:style>"#
            ),
            &table(&format!(
                r#"<table:table-row table:number-rows-repeated="{rows}"><table:table-cell table:number-columns-repeated="{cols}" office:value-type="string"><text:p><text:span text:style-name="T1">x</text:span></text:p></table:table-cell></table:table-row>"#
            )),
        )
    };
    let family = "F".repeat(FAMILY);
    let automatic = format!(
        r#"<style:style style:name="T1" style:family="text"><style:text-properties fo:font-family="{family}"/></style:style>"#
    );
    let rich = |rows: u32, cols: u32| {
        content(
            &automatic,
            &table(&format!(
                r#"<table:table-row table:number-rows-repeated="{rows}"><table:table-cell table:number-columns-repeated="{cols}" office:value-type="string"><text:p><text:span text:style-name="T1">x</text:span></text:p></table:table-cell></table:table-row>"#
            )),
        )
    };
    let workbook = read_text(&rich(2, 2), Some(&styles(""))).unwrap();
    let cell = &workbook.sheets[0].rows[1].cells[1];
    match &cell.value {
        xlsx_model::CellValue::Text {
            runs: Some(runs), ..
        } => {
            assert_eq!(
                runs[0].font.as_ref().and_then(|f| f.name.as_deref()),
                Some(family.as_str())
            );
        }
        other => panic!("{other:?}"),
    }
    // Nothing estimates sizes: the allocator sees every copy of the family
    // the 4096 cells hold.
    let held = |family: &str| {
        let (workbook, peak, _) =
            read_measured_text(&rich_with(family, 64, 64), &styles(""), MAX_MODEL_BYTES);
        workbook.unwrap();
        peak
    };
    let (long, short) = (held(&family), held("F"));
    assert!(long - short >= 4096 * (FAMILY - 1), "{long} - {short}");
}

#[test]
fn repeat_counts_past_the_bound_reject() {
    for row in [
        r#"<table:table-row table:number-rows-repeated="4294967296"><table:table-cell/></table:table-row>"#,
        r#"<table:table-row><table:table-cell table:number-columns-repeated="99999999999"/></table:table-row>"#,
        r#"<table:table-row><table:table-cell table:number-columns-spanned="4294967296"/></table:table-row>"#,
    ] {
        let body = content("", &table(row));
        assert_eq!(
            read_text(&body, Some(&styles(""))).err(),
            Some(crate::error::resource("repeat count")),
            "{row}"
        );
    }
    let columns = content(
        "",
        r#"<table:table table:name="Sheet1"><table:table-column table:number-columns-repeated="4294967296"/><table:table-row><table:table-cell/></table:table-row></table:table>"#,
    );
    assert_eq!(
        read_text(&columns, Some(&styles(""))).err(),
        Some(crate::error::resource("repeat count"))
    );
}

#[test]
fn style_map_conditions_resolve_their_namespace_prefix() {
    // §19.472: `of:` bound to OpenFormula is the default namespace written
    // out; a condition in another namespace is ignored.
    let automatic = concat!(
        r#"<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Default" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:x="urn:other">"#,
        r#"<style:map style:condition="of:cell-content()&gt;0" style:apply-style-name="Good" style:base-cell-address="Sheet1.A1"/>"#,
        r#"<style:map style:condition="x:cell-content()&lt;0" style:apply-style-name="Good" style:base-cell-address="Sheet1.A1"/>"#,
        r#"</style:style>"#
    );
    let common = r##"<style:style style:name="Good" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#00ff00"/></style:style>"##;
    let body = table(
        r#"<table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="3"><text:p>3</text:p></table:table-cell></table:table-row>"#,
    );
    let workbook = read_text(&content(automatic, &body), Some(&styles(common))).unwrap();
    let formats = &workbook.sheets[0].worksheet.conditional_formats;
    assert_eq!(formats.len(), 1);
    assert_eq!(formats[0].rules.len(), 1);
    assert!(
        matches!(&formats[0].rules[0], xlsx_model::CfRule::CellIs { operator, .. } if operator == "greaterThan")
    );
}

fn empty_tables(sheets: usize, columns: &str) -> String {
    (0..sheets)
        .map(|i| format!(r#"<table:table table:name="S{i}">{columns}<table:table-row><table:table-cell/></table:table-row></table:table>"#))
        .collect()
}

const FAMILY: usize = crate::odf_text::MAX_STYLE_VALUE_BYTES;

#[test]
fn style_values_past_the_bound_reject() {
    let body = content("", &empty_tables(1, ""));
    let workbook = read_text(&body, Some(&styles_with_default_family(FAMILY + 1, "")));
    assert_eq!(workbook.err(), Some(crate::error::resource("style value")));
    // A shared picture-fill path, a style reference and an extension
    // property set are bounded alike.
    let long = "p".repeat(FAMILY + 1);
    for common in [
        format!(r#"<draw:fill-image draw:name="I" xlink:href="Pictures/{long}.png"/>"#),
        format!(
            r#"<style:style style:name="g" style:family="graphic"><loext:graphic-properties xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" svg:stroke-width="{long}"/></style:style>"#
        ),
    ] {
        let workbook = read_text(&body, Some(&styles_with_default_family(1, &common)));
        assert_eq!(workbook.err(), Some(crate::error::resource("style value")));
    }
    let reference = content(
        "",
        &table(&format!(
            r#"<table:table-row><table:table-cell table:style-name="{long}"/></table:table-row>"#
        )),
    );
    let workbook = read_text(&reference, Some(&styles("")));
    assert_eq!(workbook.err(), Some(crate::error::resource("style value")));
}

#[test]
fn default_style_conditions_reach_columns_past_the_declared_runs() {
    // Only column A is declared; the `Default` style carries a condition,
    // so both unstyled blank cells are covered by it.
    let styles = format!(
        r##"<office:document-styles {NS} office:version="1.3"><office:styles><style:style style:name="Default" style:family="table-cell"><style:map style:condition="is-true-formula(1)" style:apply-style-name="Hit"/></style:style><style:style style:name="Hit" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#ff0000"/></style:style></office:styles></office:document-styles>"##
    );
    let body = content(
        "",
        r#"<table:table table:name="S"><table:table-column/><table:table-row><table:table-cell/><table:table-cell/></table:table-row></table:table>"#,
    );
    let workbook = read_text(&body, Some(&styles)).unwrap();
    let formats = &workbook.sheets[0].worksheet.conditional_formats;
    let covered: Vec<(u32, u32)> = formats
        .iter()
        .flat_map(|f| f.sqref.iter().map(|r| (r.left, r.right)))
        .collect();
    assert!(
        covered.iter().any(|(l, r)| *l <= 1 && 1 <= *r),
        "{covered:?}"
    );
    assert!(
        covered.iter().any(|(l, r)| *l <= 2 && 2 <= *r),
        "{covered:?}"
    );
}

#[test]
fn a_styled_cell_does_not_take_its_column_default_properties() {
    // A1's own style sets only bold: as LibreOffice reads it (and the
    // files it writes rely on), the column's default cell style does not
    // fill in what the cell's style leaves unset.
    let automatic = r##"<style:style style:name="bold" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="yellow" style:family="table-cell"><style:table-cell-properties fo:background-color="#ffff00"/></style:style>"##;
    let body = content(
        automatic,
        r#"<table:table table:name="S"><table:table-column table:default-cell-style-name="yellow"/><table:table-row><table:table-cell table:style-name="bold" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row></table:table>"#,
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let styles = workbook.styles.as_ref().unwrap();
    let xf = &styles.cell_xfs[workbook.sheets[0].rows[0].cells[0].style_index.unwrap() as usize];
    assert!(styles.fonts[xf.font_id as usize].bold);
    assert_eq!(styles.fills[xf.fill_id as usize].fg_color, None);
}

#[test]
fn nested_spans_inherit_the_outer_span_formatting() {
    // §16.2: the inner span sets only italic; bold comes from the outer.
    let automatic = r#"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="I" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>"#;
    let body = content(
        automatic,
        &table(
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p>a<text:span text:style-name="B">b<text:span text:style-name="I">c</text:span></text:span></text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let xlsx_model::CellValue::Text {
        runs: Some(runs), ..
    } = &workbook.sheets[0].rows[0].cells[0].value
    else {
        panic!("no runs");
    };
    let fonts: Vec<(&str, bool, bool)> = runs
        .iter()
        .map(|r| {
            let font = r.font.as_ref().unwrap();
            (r.text.as_str(), font.bold, font.italic)
        })
        .collect();
    assert_eq!(
        fonts,
        [("a", false, false), ("b", true, false), ("c", true, true)]
    );
}

#[test]
fn paragraph_styles_format_cell_text_under_the_text_default() {
    // The paragraph's bold applies; the text family default (normal
    // weight) does not override what the cell and paragraph set.
    let automatic = r#"<style:style style:name="P" style:family="paragraph"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="I" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>"#;
    let common = r#"<style:default-style style:family="text"><style:text-properties fo:font-weight="normal"/></style:default-style>"#;
    let body = content(
        automatic,
        &table(
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p text:style-name="P">a<text:span text:style-name="I">b</text:span></text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(common))).unwrap();
    let xlsx_model::CellValue::Text {
        runs: Some(runs), ..
    } = &workbook.sheets[0].rows[0].cells[0].value
    else {
        panic!("no runs");
    };
    let fonts: Vec<(&str, bool, bool)> = runs
        .iter()
        .map(|r| {
            let font = r.font.as_ref().unwrap();
            (r.text.as_str(), font.bold, font.italic)
        })
        .collect();
    assert_eq!(fonts, [("a", true, false), ("b", true, true)]);
}

#[test]
fn calcext_formats_supersede_style_maps_only_on_their_own_table() {
    let automatic = r#"<style:style style:name="ce1" style:family="table-cell"><style:map style:condition="is-true-formula(1)" style:apply-style-name="Good"/></style:style>"#;
    let common = r##"<style:style style:name="Good" style:family="table-cell"><style:table-cell-properties fo:background-color="#00ff00"/></style:style>"##;
    let body = r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="ce1"/></table:table-row></table:table><table:table table:name="T"><table:table-row><table:table-cell/></table:table-row><calcext:conditional-formats/></table:table>"#;
    let workbook = read_text(&content(automatic, body), Some(&styles(common))).unwrap();
    assert_eq!(workbook.sheets[0].worksheet.conditional_formats.len(), 1);
}

/// (text, bold, italic, size, colour) of one run.
type RunFacts = (String, bool, bool, Option<f64>, Option<String>);

/// The facts of each run of a cell.
fn run_fonts(cell: &xlsx_model::Cell) -> Vec<RunFacts> {
    let xlsx_model::CellValue::Text {
        runs: Some(runs), ..
    } = &cell.value
    else {
        panic!("no runs: {:?}", cell.value);
    };
    runs.iter()
        .map(|r| {
            let font = r.font.as_ref().unwrap();
            (
                r.text.clone(),
                font.bold,
                font.italic,
                font.size,
                font.color.clone(),
            )
        })
        .collect()
}

#[test]
fn the_text_family_default_is_the_last_fallback_of_a_span() {
    let common = r##"<style:default-style style:family="text"><style:text-properties fo:color="#ff0000"/></style:default-style>"##;
    let automatic = r#"<style:style style:name="I" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>"#;
    let body = content(
        automatic,
        &table(
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p><text:span text:style-name="I">x</text:span></text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(common))).unwrap();
    let runs = run_fonts(&workbook.sheets[0].rows[0].cells[0]);
    assert_eq!(runs[0].4.as_deref(), Some("FF0000"));
    assert!(runs[0].2);
}

#[test]
fn repeated_rich_text_takes_each_column_default() {
    let automatic = r#"<style:style style:name="bold" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="plain" style:family="table-cell"><style:text-properties fo:font-weight="normal"/></style:style><style:style style:name="I" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>"#;
    let body = content(
        automatic,
        r#"<table:table table:name="S"><table:table-column table:default-cell-style-name="bold"/><table:table-column table:default-cell-style-name="plain"/><table:table-row><table:table-cell table:number-columns-repeated="2" office:value-type="string"><text:p><text:span text:style-name="I">x</text:span></text:p></table:table-cell></table:table-row></table:table>"#,
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let cells = &workbook.sheets[0].rows[0].cells;
    let a = run_fonts(&cells[0]);
    let b = run_fonts(&cells[1]);
    assert!(a[0].1 && a[0].2, "{a:?}");
    assert!(!b[0].1 && b[0].2, "{b:?}");
}

#[test]
fn percentage_font_sizes_scale_the_parent_style() {
    // §20.190: 150% of the parent style's 20pt is 30pt, whatever the cell.
    let common = r#"<style:style style:name="Base" style:family="paragraph"><style:text-properties fo:font-size="20pt"/></style:style><style:style style:name="Relative" style:family="paragraph" style:parent-style-name="Base"><style:text-properties fo:font-size="150%"/></style:style>"#;
    let body = content(
        "",
        &table(
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p text:style-name="Relative">x</text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(common))).unwrap();
    let runs = run_fonts(&workbook.sheets[0].rows[0].cells[0]);
    assert_eq!(runs[0].3, Some(30.0));
}

#[test]
fn a_cell_paragraph_falls_back_to_the_paragraph_family_default() {
    // §16.2: the initial family of `<text:p text:style-name="P">` is
    // paragraph, so its default (red) applies, not the text default.
    let common = r##"<style:default-style style:family="paragraph"><style:text-properties fo:color="#ff0000"/></style:default-style><style:default-style style:family="text"><style:text-properties fo:color="#0000ff"/></style:default-style>"##;
    let automatic = r#"<style:style style:name="P" style:family="paragraph"><style:text-properties fo:font-style="italic"/></style:style>"#;
    let body = content(
        automatic,
        &table(
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p text:style-name="P">x</text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(common))).unwrap();
    let runs = run_fonts(&workbook.sheets[0].rows[0].cells[0]);
    assert_eq!(runs[0].4.as_deref(), Some("FF0000"));
}

#[test]
fn shape_text_defaults_come_after_the_graphic_and_paragraph_styles() {
    // The graphic style's green beats the paragraph default's red; a span
    // setting only italic keeps the paragraph's bold over the text
    // default's normal weight, and an unset colour still reaches the
    // text default where nothing else sets one.
    let common = r##"<style:default-style style:family="paragraph"><style:text-properties fo:color="#ff0000"/></style:default-style><style:default-style style:family="text"><style:text-properties fo:font-weight="normal"/></style:default-style>"##;
    let automatic = r##"<style:style style:name="gr1" style:family="graphic"><style:text-properties fo:color="#00ff00"/></style:style><style:style style:name="P" style:family="paragraph"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="I" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>"##;
    let body = content(
        automatic,
        &table(
            r#"<table:table-row><table:table-cell><draw:frame draw:style-name="gr1" svg:width="2cm" svg:height="1cm"><draw:text-box><text:p text:style-name="P">a<text:span text:style-name="I">b</text:span></text:p></draw:text-box></draw:frame></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(common))).unwrap();
    let shape = &workbook.sheets[0].worksheet.shape_groups[0].shapes[0];
    let runs: Vec<(String, bool, bool, Option<String>)> = shape.text.as_ref().unwrap().paragraphs
        [0]
    .runs
    .iter()
    .filter_map(|run| match run {
        xlsx_model::ShapeTextRun::Text {
            text,
            bold,
            italic,
            color,
            ..
        } => Some((text.clone(), *bold, *italic, color.clone())),
        _ => None,
    })
    .collect();
    assert_eq!(
        runs,
        [
            ("a".to_string(), true, false, Some("#00FF00".to_string())),
            ("b".to_string(), true, true, Some("#00FF00".to_string())),
        ]
    );
}

#[test]
fn a_cell_percentage_keeps_its_basis_inside_a_paragraph_context() {
    // 150% of the table-cell default's 10pt is 15pt in the cell's font and
    // in its paragraph's runs alike, whatever the paragraph default says.
    let common = r#"<style:default-style style:family="table-cell"><style:text-properties fo:font-size="10pt"/></style:default-style><style:default-style style:family="paragraph"><style:text-properties fo:font-size="20pt"/></style:default-style><style:style style:name="S" style:family="table-cell"><style:text-properties fo:font-size="150%"/></style:style><style:style style:name="P" style:family="paragraph"><style:text-properties fo:font-style="italic"/></style:style>"#;
    let body = content(
        "",
        &table(
            r#"<table:table-row><table:table-cell table:style-name="S" office:value-type="string"><text:p text:style-name="P">x</text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(common))).unwrap();
    let cell = &workbook.sheets[0].rows[0].cells[0];
    let styles = workbook.styles.as_ref().unwrap();
    let xf = &styles.cell_xfs[cell.style_index.unwrap() as usize];
    assert_eq!(styles.fonts[xf.font_id as usize].size, 15.0);
    assert_eq!(run_fonts(cell)[0].3, Some(15.0));
}

#[test]
fn the_family_default_gives_a_cell_only_its_text_properties() {
    // What LibreOffice shows for such a file; the wrap is in every file it writes.
    let common = r##"<style:default-style style:family="table-cell"><style:table-cell-properties fo:wrap-option="wrap" fo:background-color="#ffff00" fo:border="0.05cm solid #ff0000" style:vertical-align="top"/><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-size="13pt"/></style:default-style><style:style style:name="W" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:wrap-option="wrap"/></style:style>"##;
    let body = content(
        "",
        &table(
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p>a</text:p></table:table-cell><table:table-cell table:style-name="W" office:value-type="string"><text:p>b</text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(common))).unwrap();
    let styles = workbook.styles.as_ref().unwrap();
    let cells = &workbook.sheets[0].rows[0].cells;
    let xf = |i: usize| &styles.cell_xfs[cells[i].style_index.unwrap_or(0) as usize];
    assert!(!xf(0).wrap_text);
    assert!(xf(1).wrap_text);
    for i in 0..2 {
        assert_eq!(xf(i).align_h, None);
        assert_ne!(xf(i).align_v.as_deref(), Some("top"));
        assert_eq!(styles.fonts[xf(i).font_id as usize].size, 13.0);
        assert!(styles.borders[xf(i).border_id as usize].left.is_none());
        assert!(styles.fills[xf(i).fill_id as usize].fg_color.is_none());
    }
}

#[test]
fn window_colour_off_inherits_the_parent_colour() {
    // §20.395: `false` selects fo:color, inherited from the parent here.
    let common = r##"<style:style style:name="Red" style:family="table-cell"><style:text-properties fo:color="#ff0000"/></style:style><style:style style:name="Child" style:family="table-cell" style:parent-style-name="Red"><style:text-properties style:use-window-font-color="false"/></style:style>"##;
    let body = content(
        "",
        &table(
            r#"<table:table-row><table:table-cell table:style-name="Child" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(common))).unwrap();
    let styles = workbook.styles.as_ref().unwrap();
    let xf = &styles.cell_xfs[workbook.sheets[0].rows[0].cells[0].style_index.unwrap() as usize];
    assert_eq!(
        styles.fonts[xf.font_id as usize].color.as_deref(),
        Some("FF0000")
    );
}

/// The format code of a cell's xf (`General` for the built-in id 0).
fn format_code(workbook: &OdsWorkbook, cell: &xlsx_model::Cell) -> String {
    let styles = workbook.styles.as_ref().unwrap();
    let id = styles.cell_xfs[cell.style_index.unwrap() as usize].num_fmt_id;
    styles
        .num_fmts
        .iter()
        .find(|f| f.num_fmt_id == id)
        .map_or_else(|| "General".to_string(), |f| f.format_code.clone())
}

#[test]
fn blank_repeats_walk_their_xml_not_their_grid() {
    // 16,384 single-column runs and 4,096 rows of one blank cell repeated
    // over all of them (67 million grid cells): nothing is materialized and
    // the work follows the XML, whether or not the cell could span.
    let columns: String = (0..16_384).map(|_| "<table:table-column/>").collect();
    let rows: String = (0..4_096)
        .map(|_| r#"<table:table-row><table:table-cell table:number-columns-repeated="16384"/></table:table-row>"#)
        .collect();
    let body = content(
        "",
        &format!(r#"<table:table table:name="S">{columns}{rows}</table:table>"#),
    );
    let (workbook, _, work) = read_measured_text(&body, &styles(""), MAX_MODEL_BYTES);
    assert!(workbook.unwrap().sheets[0].rows.is_empty());
    assert!(work < 400_000, "{work}");
}

#[test]
fn repeated_spanned_cells_merge_once_per_cell() {
    let body = content(
        "",
        &table(
            r#"<table:table-row table:number-rows-repeated="2"><table:table-cell table:number-columns-repeated="3" table:number-columns-spanned="2" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let merges = &workbook.sheets[0].worksheet.merge_cells;
    assert_eq!(merges.len(), 6);
    assert_eq!(
        (
            merges[5].top,
            merges[5].left,
            merges[5].bottom,
            merges[5].right
        ),
        (2, 3, 2, 4)
    );
}

#[test]
fn rich_text_is_bounded_while_its_spans_are_read() {
    // Sibling spans that each resolve a 1 KiB family: the read stops at
    // its limit while it walks them, not after collecting them all.
    let family = "F".repeat(FAMILY);
    let spans: String = (0..40_000)
        .map(|_| r#"<text:span text:style-name="T1">x</text:span>y"#)
        .collect();
    let body = content(
        &format!(
            r#"<style:style style:name="T1" style:family="text"><style:text-properties fo:font-family="{family}"/></style:style>"#
        ),
        &table(&format!(
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p>{spans}</text:p></table:table-cell></table:table-row>"#
        )),
    );
    let (workbook, peak, _) = read_measured_text(&body, &styles(""), 4 << 20);
    assert_eq!(workbook.err(), Some(resource("model size")));
    // 40,000 contexts would hold 40 MiB of family copies.
    assert!(peak < 6 << 20, "{peak}");
}

#[test]
fn a_grid_of_repeated_content_rejects() {
    // One value repeated over the whole grid: 17 billion cells.
    let body = content(
        "",
        &table(
            r#"<table:table-row table:number-rows-repeated="1048576"><table:table-cell table:number-columns-repeated="16384" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let (workbook, peak, _) = read_measured_text(&body, &styles(""), 16 << 20);
    assert_eq!(workbook.err(), Some(resource("model size")));
    assert!(peak < 24 << 20, "{peak}");
}

#[test]
fn early_dates_use_the_serials_the_renderer_displays() {
    let body = content(
        "",
        &table(concat!(
            r#"<table:table-row>"#,
            r#"<table:table-cell office:value-type="date" office:date-value="1900-01-01"><text:p>x</text:p></table:table-cell>"#,
            r#"<table:table-cell office:value-type="date" office:date-value="1900-02-28"><text:p>x</text:p></table:table-cell>"#,
            r#"<table:table-cell office:value-type="date" office:date-value="1900-03-01"><text:p>x</text:p></table:table-cell>"#,
            r#"</table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let serials: Vec<f64> = workbook.sheets[0].rows[0]
        .cells
        .iter()
        .map(|cell| match cell.value {
            xlsx_model::CellValue::Number { number } => number,
            _ => f64::NAN,
        })
        .collect();
    // The renderer shows serial 1 as 1900-01-01 and 59 as 1900-02-28.
    assert_eq!(serials, [1.0, 59.0, 61.0]);
}

#[test]
fn a_formula_zero_shown_as_nothing_stays_a_number() {
    let body = content(
        "",
        &table(concat!(
            r#"<table:table-row>"#,
            // An empty-cell result: LibreOffice displays nothing.
            r#"<table:table-cell table:formula="of:=VLOOKUP(1;[.X1:.Y2];2)" office:value-type="float" office:value="0"><text:p/></table:table-cell>"#,
            // A zero LibreOffice displays.
            r#"<table:table-cell table:formula="of:=1-1" office:value-type="float" office:value="0"><text:p>0</text:p></table:table-cell>"#,
            // A constant zero keeps its own format.
            r#"<table:table-cell office:value-type="float" office:value="0"><text:p/></table:table-cell>"#,
            r#"</table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let cells = &workbook.sheets[0].rows[0].cells;
    for cell in cells {
        assert!(
            matches!(cell.value, xlsx_model::CellValue::Number { number } if number == 0.0),
            "{:?}",
            cell.value
        );
    }
    assert_eq!(format_code(&workbook, &cells[0]), "0;-0;;@");
    assert_eq!(format_code(&workbook, &cells[1]), "General");
    assert_eq!(format_code(&workbook, &cells[2]), "General");
}

#[test]
fn charts_take_the_workbook_date_system() {
    let chart_content = format!(
        r#"<office:document-content {NS} office:version="1.3"><office:body><office:chart><chart:chart chart:class="chart:line"/></office:chart></office:body></office:document-content>"#
    );
    let body = content(
        "",
        &format!(
            r#"<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>{}"#,
            table(
                r#"<table:table-row><table:table-cell><draw:frame svg:width="4cm" svg:height="3cm"><draw:object xlink:href="./Object 1"/></draw:frame></table:table-cell></table:table-row>"#
            )
        ),
    );
    let styles = styles("");
    let workbook = read_files(&[
        ("content.xml", body.as_bytes()),
        ("styles.xml", styles.as_bytes()),
        ("Object 1/content.xml", chart_content.as_bytes()),
    ])
    .unwrap();
    assert!(workbook.date1904);
    assert!(workbook.sheets[0].worksheet.charts[0].chart.date1904);
}

/// The members of a group stack at the place of the group by their own
/// z-index, else in document order: a text box after a chart lies on it.
#[test]
fn the_members_of_a_group_stack_within_it() {
    let chart_content = format!(
        r#"<office:document-content {NS} office:version="1.3"><office:body><office:chart><chart:chart chart:class="chart:line"/></office:chart></office:body></office:document-content>"#
    );
    let place = r#"svg:x="0cm" svg:y="0cm" svg:width="4cm" svg:height="3cm""#;
    let body = content(
        "",
        &format!(
            r#"<table:table table:name="S"><table:shapes><draw:rect draw:z-index="1" {place}/><draw:g draw:z-index="0"><draw:frame {place}><draw:object xlink:href="./Object 1"/></draw:frame><draw:rect {place}/></draw:g></table:shapes><table:table-row><table:table-cell/></table:table-row></table:table>"#
        ),
    );
    let styles = styles("");
    let read = |body: &str| {
        read_files(&[
            ("content.xml", body.as_bytes()),
            ("styles.xml", styles.as_bytes()),
            ("Object 1/content.xml", chart_content.as_bytes()),
        ])
        .unwrap()
    };
    let workbook = read(&body);
    let sheet = &workbook.sheets[0].worksheet;
    let (above, member) = (
        sheet.shape_groups[0].shapes[0].z_order,
        sheet.shape_groups[1].shapes[0].z_order,
    );
    let chart = sheet.charts[0].z_order;
    assert!(chart < member && member < above, "{chart} {member} {above}");
    let raised = body.replace("<draw:frame ", r#"<draw:frame draw:z-index="1" "#);
    let raised = raised.replace(
        "</draw:frame><draw:rect ",
        r#"</draw:frame><draw:rect draw:z-index="0" "#,
    );
    let workbook = read(&raised);
    let sheet = &workbook.sheets[0].worksheet;
    let (chart, member) = (
        sheet.charts[0].z_order,
        sheet.shape_groups[1].shapes[0].z_order,
    );
    assert!(member < chart && chart < above, "{member} {chart} {above}");
}

#[test]
fn attribute_strings_keep_the_formatting_of_matching_paragraphs() {
    let body = content(
        r#"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>"#,
        &table(concat!(
            r#"<table:table-row>"#,
            r#"<table:table-cell office:value-type="string" office:string-value="North"><text:p><text:span text:style-name="B">North</text:span></text:p></table:table-cell>"#,
            r#"<table:table-cell office:value-type="string" office:string-value="North"><text:p><text:span text:style-name="B">shown</text:span></text:p></table:table-cell>"#,
            r#"<table:table-cell office:value-type="string" office:string-value="North"/>"#,
            r#"</table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let cells = &workbook.sheets[0].rows[0].cells;
    let read = |cell: &xlsx_model::Cell| match &cell.value {
        xlsx_model::CellValue::Text { text, runs, .. } => (
            text.clone(),
            runs.as_ref()
                .map(|runs| runs.iter().any(|r| r.font.as_ref().is_some_and(|f| f.bold))),
        ),
        other => panic!("{other:?}"),
    };
    assert_eq!(read(&cells[0]), ("North".to_string(), Some(true)));
    // The attribute is the value where the paragraphs spell something else.
    assert_eq!(read(&cells[1]), ("North".to_string(), None));
    assert_eq!(read(&cells[2]), ("North".to_string(), None));
}

#[test]
fn names_are_restated_from_their_base_cell() {
    // §19.590: `[.A1]` written from B2 is "one up, one left"; a defined
    // name is relative to A1, where that reference is off the grid, while
    // `[.C3]` from B2 is B2 from A1.
    let body = content(
        "",
        concat!(
            r#"<table:table table:name="Sheet1"><table:table-row><table:table-cell/></table:table-row></table:table>"#,
            r#"<table:named-expressions>"#,
            r#"<table:named-expression table:name="Next" table:base-cell-address="$Sheet1.$B$2" table:expression="of:=[.C3]+[.$A$1]"/>"#,
            r#"<table:named-expression table:name="Before" table:base-cell-address="$Sheet1.$B$2" table:expression="of:=[.A1]"/>"#,
            r#"<table:named-range table:name="Block" table:base-cell-address="$Sheet1.$B$2" table:cell-range-address="$Sheet1.$A$1:.$B$2"/>"#,
            r#"<table:named-range table:name="Near" table:base-cell-address="$Sheet1.$B$2" table:cell-range-address="Sheet1.B2:Sheet1.C2"/>"#,
            r#"</table:named-expressions>"#
        ),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let formula = |name: &str| {
        workbook
            .defined_names
            .iter()
            .find(|(n, _, _)| n == name)
            .map(|(_, _, formula)| formula.as_str())
    };
    assert_eq!(formula("Next"), Some("B2+$A$1"));
    assert_eq!(formula("Before"), Some("#REF!"));
    assert_eq!(formula("Block"), Some("Sheet1!$A$1:$B$2"));
    assert_eq!(formula("Near"), Some("Sheet1!A1:B1"));
}

#[test]
fn a_condition_can_restore_the_general_format() {
    let automatic = concat!(
        r#"<number:number-style xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" style:name="N2"><number:number number:decimal-places="2" number:min-integer-digits="1"/></number:number-style>"#,
        r#"<number:number-style xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" style:name="N0"><number:number number:min-integer-digits="1"/></number:number-style>"#,
        r#"<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N2">"#,
        r#"<style:map style:condition="cell-content()&gt;0" style:apply-style-name="Plain"/><style:map style:condition="cell-content()&lt;0" style:apply-style-name="Bold"/></style:style>"#,
        r#"<style:style style:name="Plain" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N0"/>"#,
        r#"<style:style style:name="Bold" style:family="table-cell" style:parent-style-name="Default"><style:text-properties fo:font-weight="bold"/></style:style>"#,
    );
    let body = content(
        automatic,
        &table(
            r#"<table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="3"><text:p>3</text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let dxfs = &workbook.styles.as_ref().unwrap().dxfs;
    // The style naming the General data style overrides the number format
    // with General; the one naming none leaves it alone.
    assert_eq!(
        dxfs[0].num_fmt.as_ref().map(|f| f.format_code.as_str()),
        Some("General")
    );
    assert!(dxfs[1].num_fmt.is_none());
}

#[test]
fn shape_text_takes_the_shape_paragraph_style() {
    let automatic = concat!(
        r##"<style:style style:name="P1" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:color="#ff0000" fo:font-size="20pt"/></style:style>"##,
        r##"<style:style style:name="P2" style:family="paragraph"><style:text-properties fo:font-size="8pt"/></style:style>"##,
    );
    let body = content(
        automatic,
        &table(concat!(
            r#"<table:table-row><table:table-cell>"#,
            r#"<draw:rect draw:text-style-name="P1" svg:width="2cm" svg:height="1cm"><text:p>a</text:p><text:p text:style-name="P2">b</text:p></draw:rect>"#,
            r#"<draw:frame draw:text-style-name="P1" svg:width="2cm" svg:height="1cm"><draw:text-box><text:p>c</text:p></draw:text-box></draw:frame>"#,
            r#"</table:table-cell></table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let groups = &workbook.sheets[0].worksheet.shape_groups;
    let run = |group: usize, paragraph: usize| {
        let text = groups[group].shapes[0].text.as_ref().unwrap();
        let p = &text.paragraphs[paragraph];
        match &p.runs[0] {
            xlsx_model::ShapeTextRun::Text { size, color, .. } => {
                (p.align.clone(), *size, color.clone())
            }
            other => panic!("{other:?}"),
        }
    };
    assert_eq!(run(0, 0), ("ctr".into(), 20.0, Some("#FF0000".into())));
    // The paragraph's own style sets its size over the shape's.
    assert_eq!(run(0, 1), ("ctr".into(), 8.0, Some("#FF0000".into())));
    assert_eq!(run(1, 0), ("ctr".into(), 20.0, Some("#FF0000".into())));
}

#[test]
fn a_scaled_shape_takes_its_scaled_size() {
    let body = content(
        "",
        &table(concat!(
            r#"<table:table-row><table:table-cell>"#,
            r#"<draw:rect draw:transform="scale(2)" svg:width="1in" svg:height="0.5in"/>"#,
            r#"<draw:rect draw:transform="rotate (0.5)" svg:width="1in" svg:height="1in"/>"#,
            r#"</table:table-cell></table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let groups = &workbook.sheets[0].worksheet.shape_groups;
    assert_eq!(
        (groups[0].native_ext_cx, groups[0].native_ext_cy),
        (2 * 914_400, 914_400)
    );
    // A rotation without a translation is still a rotation.
    assert!((groups[1].shapes[0].rot + 0.5f64.to_degrees()).abs() < 1e-9);
}

#[test]
fn a_child_border_shorthand_overrides_its_parent_sides() {
    let common = concat!(
        r##"<style:style style:name="Boxed" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:border-left="0.75pt solid #ff0000" fo:border="0.75pt solid #000000"/></style:style>"##,
        r##"<style:style style:name="Cleared" style:family="table-cell" style:parent-style-name="Boxed"><style:table-cell-properties fo:border="none" fo:border-top="0.75pt solid #0000ff"/></style:style>"##,
    );
    let body = content(
        "",
        &table(
            r#"<table:table-row><table:table-cell table:style-name="Boxed" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell><table:table-cell table:style-name="Cleared" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row>"#,
        ),
    );
    let workbook = read_text(&body, Some(&styles(common))).unwrap();
    let styles = workbook.styles.as_ref().unwrap();
    let border = |cell: usize| {
        let xf = workbook.sheets[0].rows[0].cells[cell].style_index.unwrap();
        &styles.borders[styles.cell_xfs[xf as usize].border_id as usize]
    };
    let color = |edge: &Option<xlsx_model::BorderEdge>| edge.as_ref().and_then(|e| e.color.clone());
    assert_eq!(color(&border(0).left).as_deref(), Some("FF0000"));
    assert_eq!(color(&border(0).right).as_deref(), Some("000000"));
    // The child clears every side its shorthand covers and sets its top.
    assert!(border(1).left.is_none() && border(1).right.is_none());
    assert_eq!(color(&border(1).top).as_deref(), Some("0000FF"));
}

#[test]
fn a_custom_shape_draws_its_enhanced_path_and_mirror() {
    // A recognized type whose path was changed (as when a handle is moved)
    // is drawn from its path, mirrored as its geometry says.
    let shape = |geometry: &str| {
        format!(
            r#"<draw:custom-shape svg:width="2cm" svg:height="1cm"><draw:enhanced-geometry svg:viewBox="0 0 100 100" draw:type="right-arrow" {geometry}/></draw:custom-shape>"#
        )
    };
    let body = content(
        "",
        &table(&format!(
            "<table:table-row><table:table-cell>{}{}</table:table-cell></table:table-row>",
            shape(r#"draw:mirror-horizontal="true" draw:enhanced-path="M 0 0 L 100 50 0 100 Z N""#),
            shape("")
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let groups = &workbook.sheets[0].worksheet.shape_groups;
    assert!(matches!(
        &groups[0].shapes[0].geom,
        xlsx_model::ShapeGeom::Custom { paths } if !paths.is_empty()
    ));
    assert!(groups[0].shapes[0].flip_h && !groups[0].shapes[0].flip_v);
    // Without a path the type's preset is what can be drawn.
    assert!(matches!(
        &groups[1].shapes[0].geom,
        xlsx_model::ShapeGeom::Preset { name, .. } if name == "rightArrow"
    ));
}

#[test]
fn an_empty_view_box_leaves_the_path_in_the_shape_size() {
    // LibreOffice writes `svg:viewBox="0 0 0 0"` for shapes imported from
    // OOXML; their paths are in 1/100 mm of the shape (`logwidth`).
    let body = content(
        "",
        &table(concat!(
            r#"<table:table-row><table:table-cell>"#,
            r#"<draw:custom-shape svg:width="2cm" svg:height="1cm"><draw:enhanced-geometry svg:viewBox="0 0 0 0" draw:type="ooxml-rect" draw:enhanced-path="M 0 0 L ?f0 0 ?f0 ?f1 0 ?f1 Z N">"#,
            r#"<draw:equation draw:name="f0" draw:formula="logwidth"/><draw:equation draw:name="f1" draw:formula="logheight"/>"#,
            r#"</draw:enhanced-geometry></draw:custom-shape>"#,
            r#"</table:table-cell></table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    match &workbook.sheets[0].worksheet.shape_groups[0].shapes[0].geom {
        xlsx_model::ShapeGeom::Custom { paths } => {
            assert!((paths[0].w - 2000.0).abs() < 1.0 && (paths[0].h - 1000.0).abs() < 1.0);
            assert!(paths[0].commands.iter().any(|c| matches!(
                c,
                xlsx_model::PathCmd::LineTo { x, y } if (*x - 2000.0).abs() < 1.0 && (*y - 1000.0).abs() < 1.0
            )));
        }
        other => panic!("{other:?}"),
    }
}

#[test]
fn connectors_follow_their_path_and_straight_lines_keep_their_ends() {
    let body = content(
        "",
        &table(concat!(
            r#"<table:table-row><table:table-cell>"#,
            // What LibreOffice writes for a standard connector from
            // (14cm, 1cm) to (9cm, 4cm): sheet coordinates in 1/100 mm.
            r#"<draw:connector svg:x1="14cm" svg:y1="1cm" svg:x2="9cm" svg:y2="4cm" svg:d="M14000 1000h-2500v3000h-2500" svg:viewBox="0 0 5001 3001"/>"#,
            r#"<draw:connector draw:type="line" svg:x1="2cm" svg:y1="18cm" svg:x2="7cm" svg:y2="18cm" svg:d="M2000 18000h5000" svg:viewBox="0 0 5001 1"/>"#,
            r#"</table:table-cell></table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let groups = &workbook.sheets[0].worksheet.shape_groups;
    let bent = &groups[0].shapes[0];
    let xlsx_model::ShapeGeom::Custom { paths } = &bent.geom else {
        panic!("{:?}", bent.geom)
    };
    assert_eq!((paths[0].w, paths[0].h), (5000.0, 3000.0));
    assert!(
        matches!(paths[0].commands[0], xlsx_model::PathCmd::MoveTo { x, y } if (x, y) == (5000.0, 0.0))
    );
    assert!(
        matches!(paths[0].commands[3], xlsx_model::PathCmd::LineTo { x, y } if (x, y) == (0.0, 3000.0))
    );
    assert!(!bent.flip_h && !bent.flip_v);
    // 5 cm wide, from 9 cm.
    assert_eq!(groups[0].native_ext_cx, 1_800_000);
    // A straight connector is the line between its ends: a box without
    // height, which the renderer strokes.
    assert!(
        matches!(&groups[1].shapes[0].geom, xlsx_model::ShapeGeom::Preset { name, .. } if name == "line")
    );
    assert_eq!(
        (groups[1].native_ext_cx, groups[1].native_ext_cy),
        (1_800_000, 0)
    );
}

#[test]
fn connectors_keep_their_ends_over_the_end_cell_libreoffice_writes() {
    // LibreOffice anchors every connector converted from SpreadsheetML in
    // A1 with the end `A1` + 0.1 cm, and draws it at its ends: a straight
    // connector of zero height or width is still a line from x1/y1 to
    // x2/y2. A line or another shape follows its end cell (also in
    // LibreOffice).
    let end = r#"table:end-cell-address="Sheet1.A1" table:end-x="0.1cm" table:end-y="0.1cm""#;
    let body = content(
        "",
        &table(&format!(
            concat!(
                r#"<table:table-row><table:table-cell>"#,
                r#"<draw:connector {end} draw:type="line" svg:x1="0.529cm" svg:y1="0.529cm" svg:x2="3.619cm" svg:y2="0.529cm" svg:d="M529 529h3090" svg:viewBox="0 0 3091 1"/>"#,
                r#"<draw:connector {end} draw:type="line" svg:x1="12.932cm" svg:y1="0.529cm" svg:x2="12.932cm" svg:y2="4.497cm" svg:d="M12932 529v3968" svg:viewBox="0 0 1 3969"/>"#,
                r#"<draw:connector {end} draw:type="line" svg:x1="3.619cm" svg:y1="2cm" svg:x2="0.529cm" svg:y2="2cm"/>"#,
                r#"<draw:line table:end-cell-address="Sheet1.C3" table:end-x="0cm" table:end-y="0cm" svg:x1="0cm" svg:y1="0cm" svg:x2="1cm" svg:y2="0cm"/>"#,
                r#"</table:table-cell></table:table-row>"#
            ),
            end = end
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let groups = &workbook.sheets[0].worksheet.shape_groups;
    assert_eq!(groups.len(), 4);
    let anchor = |i: usize| {
        let g = &groups[i];
        (
            (g.from_col, g.from_col_off, g.from_row, g.from_row_off),
            (g.to_col, g.to_col_off, g.to_row, g.to_row_off),
        )
    };
    type Corner = (u32, i64, u32, i64);
    let after = |(f, t): (Corner, Corner)| (t.0, t.1) >= (f.0, f.1) && (t.2, t.3) >= (f.2, f.3);
    // Horizontal: one row, from its start to its end.
    let (from, to) = anchor(0);
    assert!(after((from, to)));
    assert_eq!((from.2, from.3), (to.2, to.3));
    assert!((to.0, to.1) > (from.0, from.1));
    assert_eq!(
        (groups[0].native_ext_cx, groups[0].native_ext_cy),
        (1_112_400, 0)
    );
    // Vertical: one column.
    let (from, to) = anchor(1);
    assert!(after((from, to)));
    assert_eq!((from.0, from.1), (to.0, to.1));
    assert!((to.2, to.3) > (from.2, from.3));
    // Right to left: the box from its left end, mirrored.
    let (from, to) = anchor(2);
    assert!(after((from, to)) && (to.0, to.1) > (from.0, from.1));
    assert!(groups[2].shapes[0].flip_h && !groups[2].shapes[0].flip_v);
    // A line still ends at its end cell (C3's top-left corner).
    let (_, to) = anchor(3);
    assert_eq!(to, (2, 0, 2, 0));
}

#[test]
fn callouts_and_ellipse_parts_are_drawn() {
    let automatic = concat!(
        r#"<style:style style:name="c0" style:family="graphic"><style:graphic-properties draw:stroke="solid"/></style:style>"#,
        r#"<style:style style:name="c1" style:family="graphic"><style:graphic-properties draw:stroke="solid" draw:caption-type="straight-line"/></style:style>"#,
    );
    let body = content(
        automatic,
        &table(concat!(
            r#"<table:table-row><table:table-cell>"#,
            r#"<draw:caption draw:style-name="c0" svg:x="3cm" svg:y="3cm" svg:width="3cm" svg:height="1cm" draw:caption-point-x="-2cm" draw:caption-point-y="2cm"><text:p>Note</text:p></draw:caption>"#,
            r#"<draw:caption draw:style-name="c1" svg:x="10cm" svg:y="3cm" svg:width="3cm" svg:height="1cm" draw:caption-point-x="4.5cm" draw:caption-point-y="1cm"><text:p>Side</text:p></draw:caption>"#,
            r#"<draw:ellipse draw:style-name="c0" draw:kind="section" draw:start-angle="0" draw:end-angle="90" svg:x="1cm" svg:y="8cm" svg:width="4cm" svg:height="2cm"/>"#,
            r#"<draw:ellipse draw:style-name="c0" draw:kind="arc" draw:start-angle="0" draw:end-angle="90" svg:x="1cm" svg:y="12cm" svg:width="4cm" svg:height="2cm"/>"#,
            r#"</table:table-cell></table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let groups = &workbook.sheets[0].worksheet.shape_groups;
    let close = |a: f64, b: f64| (a - b).abs() < 1e-6;
    let cm = 72.0 / 2.54;
    // The angled line: from the middle of the left edge, half the way out,
    // then to the point (2 cm left, 2 cm below the box's top).
    let xlsx_model::ShapeGeom::Custom { paths } = &groups[0].shapes[0].geom else {
        panic!("{:?}", groups[0].shapes[0].geom)
    };
    assert!(close(paths[0].w, 2.0 * cm) && close(paths[0].h, 1.5 * cm));
    let at = |i: usize| match paths[0].commands[i] {
        xlsx_model::PathCmd::MoveTo { x, y } | xlsx_model::PathCmd::LineTo { x, y } => (x, y),
        ref other => panic!("{other:?}"),
    };
    assert!(close(at(0).0, 2.0 * cm) && close(at(0).1, 0.0));
    assert!(close(at(1).0, 1.0 * cm) && close(at(1).1, 0.0));
    assert!(close(at(2).0, 0.0) && close(at(2).1, 1.5 * cm));
    assert!(groups[0].shapes[0].text.is_none());
    // The box follows its line, with the text.
    assert!(groups[1].shapes[0].text.is_some());
    // A straight line beside the box: a horizontal line 1.5 cm long.
    assert!(
        matches!(&groups[2].shapes[0].geom, xlsx_model::ShapeGeom::Preset { name, .. } if name == "line")
    );
    assert_eq!(
        (groups[2].native_ext_cx, groups[2].native_ext_cy),
        (540_000, 0)
    );
    // §19.188: a quarter section is closed through the centre; an arc is
    // an open line without a fill.
    let part = |group: usize| match &groups[group].shapes[0].geom {
        xlsx_model::ShapeGeom::Custom { paths } => paths[0].clone(),
        other => panic!("{other:?}"),
    };
    let section = part(4);
    assert!(
        matches!(section.commands[0], xlsx_model::PathCmd::MoveTo { x, y } if close(x, 2.0 * cm) && close(y, cm))
    );
    assert!(
        matches!(section.commands[1], xlsx_model::PathCmd::LineTo { x, y } if close(x, 4.0 * cm) && close(y, cm))
    );
    assert!(matches!(
        section.commands.last(),
        Some(xlsx_model::PathCmd::Close)
    ));
    let arc = part(5);
    assert_eq!(arc.fill.as_deref(), Some("none"));
    assert!(
        matches!(arc.commands.last(), Some(xlsx_model::PathCmd::LineTo { x, y }) if close(*x, 2.0 * cm) && close(*y, 0.0))
    );
}

#[test]
fn dashes_markers_and_validation_bases() {
    let named = concat!(
        r##"<draw:stroke-dash draw:name="Dots" draw:style="round" draw:dots1="1" draw:dots1-length="100%" draw:distance="100%"/>"##,
        r##"<draw:marker draw:name="m1" svg:viewBox="0 0 10 10" svg:d="M5 0c3 0 5 2 5 5s-2 5-5 5-5-2-5-5 2-5 5-5z"/>"##,
        r##"<draw:marker draw:name="m2" svg:viewBox="0 0 20 30" svg:d="M10 0l10 30-10-8-10 8z"/>"##,
    );
    let automatic = r##"<style:style style:name="gr1" style:family="graphic"><style:graphic-properties draw:stroke="dash" draw:stroke-dash="Dots" draw:marker-start="m1" draw:marker-end="m2"/></style:style>"##;
    let body = content(
        automatic,
        concat!(
            r#"<table:content-validations><table:content-validation table:name="val1" table:condition="of:cell-content-is-in-list([.A1:.A2])" table:base-cell-address="Sheet1.B1"/></table:content-validations>"#,
            r#"<table:table table:name="Sheet1"><table:table-row><table:table-cell/><table:table-cell/>"#,
            r#"<table:table-cell table:content-validation-name="val1"><draw:line draw:style-name="gr1" svg:x1="0cm" svg:y1="0cm" svg:x2="2cm" svg:y2="1cm"/></table:table-cell>"#,
            r#"</table:table-row></table:table>"#
        ),
    );
    let workbook = read_text(&body, Some(&styles(named))).unwrap();
    let sheet = &workbook.sheets[0].worksheet;
    let shape = &sheet.shape_groups[0].shapes[0];
    // §20.168: the named dash; a line end by its marker's geometry, not
    // its name.
    assert_eq!(shape.stroke_dash_style.as_deref(), Some("sysDot"));
    assert_eq!(shape.stroke_head_end.as_ref().unwrap().r#type, "oval");
    assert_eq!(shape.stroke_tail_end.as_ref().unwrap().r#type, "stealth");
    // Without a width the marker is 0.3 cm (8.5 pt): over 3.87 times the
    // 2 pt base of a thin line, the large step; m2 is half again as long.
    let tail = shape.stroke_tail_end.as_ref().unwrap();
    assert_eq!((tail.w.as_str(), tail.len.as_str()), ("lg", "lg"));
    // §19.590: `[.A1:.A2]` written from B1 is B1:B2 from C1, where the
    // validation applies.
    let validation = &sheet.data_validations[0];
    assert_eq!(validation.sqref, "C1");
    assert_eq!(validation.formula1.as_deref(), Some("B1:B2"));
}

#[test]
fn line_ends_take_their_size_from_the_marker_width() {
    // What LibreOffice writes for SpreadsheetML line ends: `w=sm len=lg`
    // and `w=lg len=sm` triangles on a 0.75 pt line, and an open `med`
    // arrow on a 4.5 pt line.
    let named = concat!(
        r##"<draw:marker draw:name="t3" svg:viewBox="0 0 200 500" svg:d="M100 0l100 500h-200z"/>"##,
        r##"<draw:marker draw:name="t7" svg:viewBox="0 0 500 200" svg:d="M250 0l250 200h-500z"/>"##,
        r##"<draw:marker draw:name="o5" svg:viewBox="0 0 350 350" svg:d="M175 0l175 275-75 75-50-75v75h-100v-75l-50 75-75-75z"/>"##,
    );
    let automatic = concat!(
        r##"<style:style style:name="g1" style:family="graphic"><style:graphic-properties draw:stroke="solid" svg:stroke-width="0.026cm" draw:marker-start="t3" draw:marker-start-width="0.14cm" draw:marker-end="t7" draw:marker-end-width="0.35cm"/></style:style>"##,
        r##"<style:style style:name="g2" style:family="graphic"><style:graphic-properties draw:stroke="solid" svg:stroke-width="0.159cm" draw:marker-end="o5" draw:marker-end-width="0.556cm"/></style:style>"##,
    );
    let body = content(
        automatic,
        &table(concat!(
            r#"<table:table-row><table:table-cell>"#,
            r#"<draw:line draw:style-name="g1" svg:x1="0cm" svg:y1="0cm" svg:x2="2cm" svg:y2="0cm"/>"#,
            r#"<draw:line draw:style-name="g2" svg:x1="0cm" svg:y1="1cm" svg:x2="2cm" svg:y2="1cm"/>"#,
            r#"</table:table-cell></table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(named))).unwrap();
    let groups = &workbook.sheets[0].worksheet.shape_groups;
    let end = |e: &Option<xlsx_model::ShapeLineEnd>| {
        let e = e.as_ref().unwrap();
        (e.r#type.clone(), e.w.clone(), e.len.clone())
    };
    let triple = |a: &str, b: &str, c: &str| (a.to_string(), b.to_string(), c.to_string());
    let line = &groups[0].shapes[0];
    assert_eq!(end(&line.stroke_head_end), triple("triangle", "sm", "lg"));
    assert_eq!(end(&line.stroke_tail_end), triple("triangle", "lg", "sm"));
    let thick = &groups[1].shapes[0];
    assert_eq!(end(&thick.stroke_tail_end), triple("arrow", "med", "med"));
}

#[test]
fn a_shape_keeps_the_line_join_its_style_states() {
    let style = |name: &str, join: &str| {
        format!(
            r##"<style:style style:name="{name}" style:family="graphic"><style:graphic-properties draw:stroke="solid" svg:stroke-width="0.2cm"{join}/></style:style>"##
        )
    };
    let automatic = style("g1", r#" draw:stroke-linejoin="miter""#)
        + &style("g2", "")
        + &style("g3", r#" draw:stroke-linejoin="none""#);
    let shape = |name: &str| {
        format!(r#"<draw:rect draw:style-name="{name}" svg:width="2cm" svg:height="1cm"/>"#)
    };
    let body = content(
        &automatic,
        &table(&format!(
            "<table:table-row><table:table-cell>{}{}{}</table:table-cell></table:table-row>",
            shape("g1"),
            shape("g2"),
            shape("g3")
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let joins: Vec<_> = workbook.sheets[0]
        .worksheet
        .shape_groups
        .iter()
        .map(|group| group.shapes[0].stroke_line_join.as_deref())
        .collect();
    assert_eq!(joins, [Some("miter"), None, Some("bevel")]);
}

#[test]
fn white_space_is_read_as_libreoffice_reads_it() {
    let automatic = r#"<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>"#;
    let body = content(
        automatic,
        &table(concat!(
            "<table:table-row>",
            // Calc keeps a cell's character data as written.
            "<table:table-cell office:value-type=\"string\"><text:p>  a \n\t b <text:span text:style-name=\"T1\"> c </text:span> <text:s text:c=\"2\"/> d  </text:p></table:table-cell>",
            "<table:table-cell office:value-type=\"string\"><text:p>   </text:p>",
            // Shape text and comments collapse: leading spaces go, runs
            // are one space, and the space that ends the paragraph stays.
            "<draw:rect svg:width=\"2cm\" svg:height=\"1cm\"><text:p>\n  in   <text:span text:style-name=\"T1\"> a </text:span> shape <text:s/> x \n</text:p></draw:rect>",
            "<office:annotation><text:p>  a   note </text:p><text:p> more</text:p></office:annotation>",
            "</table:table-cell>",
            "</table:table-row>"
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let sheet = &workbook.sheets[0].worksheet;
    let text = |col: usize| {
        let cell = &workbook.sheets[0].rows[0].cells[col];
        match &cell.value {
            xlsx_model::CellValue::Text { text, .. } => text.clone(),
            other => panic!("{other:?}"),
        }
    };
    assert_eq!(text(0), "  a \n\t b  c     d  ");
    assert_eq!(text(1), "   ");
    let shape = sheet.shape_groups[0].shapes[0].text.as_ref().unwrap();
    let shown: String = shape.paragraphs[0]
        .runs
        .iter()
        .map(|run| match run {
            xlsx_model::ShapeTextRun::Text { text, .. } => text.as_str(),
            _ => "|",
        })
        .collect();
    assert_eq!(shown, "in a shape   x ");
    assert_eq!(sheet.comments[0].text, "a note \nmore");
}

#[test]
fn scanning_text_is_work_even_when_it_collapses_to_nothing() {
    let scope = crate::budget::Scope::enter(1 << 20);
    let before = crate::budget::work();
    let mut out = String::new();
    crate::odf_text::Collapse::default()
        .text(&" ".repeat(64_000), &mut out)
        .unwrap();
    assert!(out.is_empty());
    assert!(crate::budget::work() - before >= 1000);
    scope.finish().unwrap();
}

#[test]
fn a_callout_with_a_negative_size_has_no_line() {
    let body = content(
        "",
        &table(concat!(
            r#"<table:table-row><table:table-cell>"#,
            r#"<draw:caption svg:width="3cm" svg:height="-1pt" draw:caption-point-x="-2cm" draw:caption-point-y="2cm"><text:p>Note</text:p></draw:caption>"#,
            r#"<draw:caption svg:width="-3cm" svg:height="1cm" draw:caption-point-x="-2cm" draw:caption-point-y="2cm"><text:p>Note</text:p></draw:caption>"#,
            r#"</table:table-cell></table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    // Only the two text boxes.
    assert_eq!(workbook.sheets[0].worksheet.shape_groups.len(), 2);
}

#[test]
fn fills_and_lines_keep_their_opacity() {
    let automatic = r##"<style:style style:name="gr1" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#ff0000" draw:opacity="50%" draw:stroke="solid" svg:stroke-color="#0000ff" svg:stroke-opacity="25%"/></style:style>"##;
    let body = content(
        automatic,
        &table(concat!(
            r#"<table:table-row><table:table-cell>"#,
            r#"<draw:rect draw:style-name="gr1" svg:width="2cm" svg:height="1cm"/>"#,
            r#"</table:table-cell></table:table-row>"#
        )),
    );
    let workbook = read_text(&body, Some(&styles(""))).unwrap();
    let shape = &workbook.sheets[0].worksheet.shape_groups[0].shapes[0];
    // §20.152 / §20.165: the alpha of the colours (`#RRGGBBAA`).
    assert_eq!(shape.fill_color.as_deref(), Some("#FF000080"));
    assert_eq!(shape.stroke_color.as_deref(), Some("#0000FF40"));
}

#[test]
fn a_mirror_reverses_the_turn_of_a_custom_shape() {
    for (mirror, degrees) in [
        ("", 30.0),
        (r#"draw:mirror-horizontal="true""#, -30.0),
        (r#"draw:mirror-vertical="true""#, -30.0),
        (
            r#"draw:mirror-horizontal="true" draw:mirror-vertical="true""#,
            30.0,
        ),
    ] {
        let shape = format!(
            r#"<draw:custom-shape svg:width="2cm" svg:height="1cm" draw:transform="rotate(-0.5235988) translate(3cm 3cm)"><draw:enhanced-geometry svg:viewBox="0 0 100 100" {mirror} draw:enhanced-path="M 0 0 L 100 50 0 100 Z N"/></draw:custom-shape>"#
        );
        let body = content(
            "",
            &table(&format!(
                "<table:table-row><table:table-cell>{shape}</table:table-cell></table:table-row>"
            )),
        );
        let workbook = read_text(&body, Some(&styles(""))).unwrap();
        let rot = workbook.sheets[0].worksheet.shape_groups[0].shapes[0].rot;
        let difference = (rot - degrees).rem_euclid(360.0);
        assert!(!(0.01..359.99).contains(&difference), "{mirror}: {rot}");
    }
}

#[test]
fn automatic_text_contrasts_with_the_fill_of_its_shape() {
    let named = concat!(
        r##"<draw:gradient draw:name="G" draw:style="linear" draw:start-color="#000000" draw:end-color="#a0a0a0"/>"##,
        r##"<draw:hatch draw:name="H" draw:style="single" draw:color="#ffff00" draw:distance="0.1cm"/>"##,
    );
    let color = |fill: &str, text: &str| {
        let automatic = format!(
            r#"<style:style style:name="g" style:family="graphic"><style:graphic-properties {fill}/><style:text-properties {text}/></style:style>"#
        );
        let body = content(
            &automatic,
            r#"<table:table table:name="Sheet1"><table:shapes><draw:rect draw:style-name="g" svg:x="0cm" svg:y="0cm" svg:width="4cm" svg:height="2cm"><text:p>Text</text:p></draw:rect></table:shapes></table:table>"#,
        );
        let workbook = read_text(&body, Some(&styles(named))).unwrap();
        let text = workbook.sheets[0].worksheet.shape_groups[0].shapes[0]
            .text
            .clone();
        match &text.unwrap().paragraphs[0].runs[0] {
            xlsx_model::ShapeTextRun::Text { color, .. } => color.clone(),
            other => panic!("{other:?}"),
        }
    };
    let window = r#"style:use-window-font-color="true""#;
    let white = Some("#FFFFFF".to_string());
    // As LibreOffice paints them.
    for (fill, expected) in [
        (r##"draw:fill="none" draw:fill-color="#000000""##, None),
        (
            r##"draw:fill="solid" draw:fill-color="#0070c0""##,
            white.clone(),
        ),
        (r##"draw:fill="solid" draw:fill-color="#a0a0a0""##, None),
        (
            r##"draw:fill="solid" draw:fill-color="#000000" draw:opacity="50%""##,
            white.clone(),
        ),
        (
            r##"draw:fill="solid" draw:fill-color="#000000" draw:opacity="30%""##,
            None,
        ),
        (
            r##"draw:fill="gradient" draw:fill-gradient-name="G""##,
            white.clone(),
        ),
        (
            r##"draw:fill="hatch" draw:fill-color="#000000" draw:fill-hatch-name="H""##,
            None,
        ),
        (
            r##"draw:fill="hatch" draw:fill-color="#000000" draw:fill-hatch-name="H" draw:fill-hatch-solid="true""##,
            white.clone(),
        ),
    ] {
        assert_eq!(color(fill, window), expected, "{fill}");
        assert_eq!(color(fill, ""), expected, "{fill}, no colour");
    }
    assert_eq!(
        color(
            r##"draw:fill="solid" draw:fill-color="#000000""##,
            r##"fo:color="#ff0000""##
        ),
        Some("#FF0000".into())
    );
}
