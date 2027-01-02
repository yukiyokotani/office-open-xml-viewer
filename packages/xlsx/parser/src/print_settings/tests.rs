use crate::types::{
    HeaderFooter, PageBreak, PageMargins, PageOrder, PageOrientation, PageSetup, PrintOptions,
    PrintSettings,
};
use crate::worksheet::parse_worksheet;

const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";

fn settings_in(namespace: &str, before: &str, after: &str) -> Option<PrintSettings> {
    let xml = format!(
        r#"<worksheet xmlns="{namespace}">{before}<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>{after}</worksheet>"#
    );
    let (sheet, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    sheet.print_settings
}

fn settings(before: &str, after: &str) -> Option<PrintSettings> {
    settings_in(NS, before, after)
}

fn page_setup(attributes: &str) -> PageSetup {
    settings("", &format!("<pageSetup {attributes}/>"))
        .and_then(|settings| settings.page_setup)
        .expect("a present pageSetup stays present")
}

#[test]
fn every_element_is_read_in_both_namespaces() {
    let before = r#"<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>"#;
    let after = r#"<printOptions horizontalCentered="1" verticalCentered="true" headings="1" gridLines="1"/><pageMargins left="0.7" right="0.5" top="0.75" bottom="1" header="0.3" footer="0"/><pageSetup paperSize="9" paperWidth="210mm" paperHeight="11.5in" scale="85" firstPageNumber="3" fitToWidth="2" fitToHeight="0" pageOrder="overThenDown" orientation="landscape" useFirstPageNumber="1"/><headerFooter differentOddEven="1" differentFirst="true" scaleWithDoc="0" alignWithMargins="false"><oddHeader>&amp;L&amp;"Arial,Bold"A&amp;Cb_x000A_c&amp;R&amp;P/&amp;N</oddHeader><oddFooter>of</oddFooter><evenHeader>eh</evenHeader><evenFooter>ef</evenFooter><firstHeader>fh</firstHeader><firstFooter>ff</firstFooter></headerFooter><rowBreaks count="2" manualBreakCount="1"><brk id="10" max="16383" man="1"/><brk id="20" min="1" max="5"/></rowBreaks><colBreaks count="1"><brk id="4" max="1048575" man="1"/></colBreaks>"#;
    let text = |value: &str| Some(value.to_string());
    let expected = PrintSettings {
        fit_to_page: Some(true),
        print_options: Some(PrintOptions {
            grid_lines: Some(true),
            headings: Some(true),
            horizontal_centered: Some(true),
            vertical_centered: Some(true),
        }),
        page_margins: Some(PageMargins {
            left: Some(0.7),
            right: Some(0.5),
            top: Some(0.75),
            bottom: Some(1.0),
            header: Some(0.3),
            footer: Some(0.0),
        }),
        page_setup: Some(PageSetup {
            paper_size: Some(9),
            paper_width: text("210mm"),
            paper_height: text("11.5in"),
            orientation: Some(PageOrientation::Landscape),
            scale: Some(85),
            fit_to_width: Some(2),
            fit_to_height: Some(0),
            page_order: Some(PageOrder::OverThenDown),
            first_page_number: Some(3),
            use_first_page_number: Some(true),
        }),
        header_footer: Some(HeaderFooter {
            odd_header: text("&L&\"Arial,Bold\"A&Cb\nc&R&P/&N"),
            odd_footer: text("of"),
            even_header: text("eh"),
            even_footer: text("ef"),
            first_header: text("fh"),
            first_footer: text("ff"),
            different_first: Some(true),
            different_odd_even: Some(true),
            scale_with_doc: Some(false),
            align_with_margins: Some(false),
        }),
        row_breaks: vec![
            PageBreak {
                id: 10,
                min: None,
                max: Some(16_383),
                man: Some(true),
            },
            PageBreak {
                id: 20,
                min: Some(1),
                max: Some(5),
                man: None,
            },
        ],
        col_breaks: vec![PageBreak {
            id: 4,
            min: None,
            max: Some(1_048_575),
            man: Some(true),
        }],
    };
    assert_eq!(settings(before, after), Some(expected.clone()));
    assert_eq!(settings_in(STRICT, before, after), Some(expected));
}

/// The two print on different paper, so the model keeps them apart.
#[test]
fn a_page_setup_without_a_paper_size_is_not_an_absent_one() {
    let margins = r#"<pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/>"#;
    assert_eq!(settings("", margins).unwrap().page_setup, None);
    assert_eq!(page_setup(""), PageSetup::default());
}

#[test]
fn a_sheet_without_the_elements_has_no_settings() {
    let xml = format!(
        r#"<worksheet xmlns="{NS}"><sheetPr><outlinePr/><pageSetUpPr autoPageBreaks="0"/></sheetPr><sheetData/><rowBreaks count="0"/></worksheet>"#
    );
    let (sheet, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    assert_eq!(sheet.print_settings, None);
    let json = serde_json::to_value(&sheet).expect("the model serializes");
    assert!(!json.as_object().unwrap().contains_key("printSettings"));
}

/// A custom view keeps print settings of its own in elements of the same names.
#[test]
fn the_settings_of_a_custom_view_or_another_namespace_are_not_those_of_the_sheet() {
    let view = r#"<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}"><rowBreaks count="1"><brk id="7" man="1"/></rowBreaks><pageMargins left="9" right="9" top="9" bottom="9" header="9" footer="9"/><printOptions gridLines="1"/><pageSetup paperSize="5"/><headerFooter><oddHeader>view</oddHeader></headerFooter></customSheetView></customSheetViews>"#;
    assert_eq!(settings("", view), None);
    assert_eq!(
        settings("", r#"<x:pageSetup xmlns:x="urn:other" paperSize="5"/>"#),
        None
    );
}

#[test]
fn malformed_and_out_of_range_values_are_absent() {
    for attributes in [
        r#"paperSize="A4" scale="100%" fitToWidth="1.5" fitToHeight="-1""#,
        r#"paperSize="" scale="9" fitToWidth="4294967296" firstPageNumber="x""#,
        r#"scale="401" orientation="Landscape" pageOrder="down" useFirstPageNumber="yes""#,
        r#"paperWidth="210" paperHeight="-1mm""#,
        r#"paperWidth="0.0mm" paperHeight=".5in""#,
        r#"paperWidth="1.mm" paperHeight="1 in""#,
    ] {
        assert_eq!(page_setup(attributes), PageSetup::default(), "{attributes}");
    }
    // The bounds themselves, and white space that XML Schema collapses.
    assert_eq!(page_setup(r#"scale="10""#).scale, Some(10));
    assert_eq!(page_setup(r#"scale=" 400 ""#).scale, Some(400));

    let sheet = settings(
        r#"<sheetPr><pageSetUpPr fitToPage="maybe"/></sheetPr>"#,
        r#"<printOptions gridLines="on"/><pageMargins left="NaN" right="INF" top="-0.1" bottom="1e400" header="a" footer="2.5E-1"/><headerFooter differentFirst="2"/>"#,
    )
    .expect("print settings are present");
    assert_eq!(
        sheet,
        PrintSettings {
            print_options: Some(PrintOptions::default()),
            page_margins: Some(PageMargins {
                footer: Some(0.25),
                ..PageMargins::default()
            }),
            header_footer: Some(HeaderFooter::default()),
            ..PrintSettings::default()
        }
    );
}

/// ECMA-376 §18.3.1.70: `gridLines` prints nothing unless `gridLinesSet`, true
/// by default, is set too.
#[test]
fn grid_lines_need_both_flags() {
    let grid_lines = |attributes: &str| {
        settings("", &format!("<printOptions {attributes}/>"))
            .and_then(|settings| settings.print_options)
            .and_then(|options| options.grid_lines)
    };
    assert_eq!(grid_lines(r#"gridLines="1""#), Some(true));
    assert_eq!(grid_lines(r#"gridLines="1" gridLinesSet="1""#), Some(true));
    assert_eq!(grid_lines(r#"gridLines="1" gridLinesSet="0""#), Some(false));
    assert_eq!(grid_lines(r#"headings="1""#), None);
}

#[test]
fn breaks_outside_the_grid_are_left_out_and_the_list_is_bounded() {
    let sheet = settings(
        "",
        r#"<rowBreaks><brk/><brk id="0"/><brk id="x" max="3"/><brk id="1048576"/><brk id="1048575" min="x" max="16384" man="?"/></rowBreaks><colBreaks><brk id="16384"/><brk id="16383" max="1048575"/></colBreaks>"#,
    )
    .expect("print settings are present");
    let ids = |breaks: &[PageBreak]| breaks.iter().map(|entry| entry.id).collect::<Vec<_>>();
    assert_eq!(ids(&sheet.row_breaks), [1_048_575]);
    assert_eq!(
        sheet.row_breaks[0],
        PageBreak {
            id: 1_048_575,
            ..PageBreak::default()
        }
    );
    assert_eq!(ids(&sheet.col_breaks), [16_383]);

    let many = format!(
        "<colBreaks>{}</colBreaks>",
        r#"<brk id="1"/>"#.repeat(16_400)
    );
    assert_eq!(settings("", &many).unwrap().col_breaks.len(), 16_383);
}

#[test]
fn the_wire_names_are_those_of_the_schema() {
    let sheet = settings(
        "",
        r#"<pageSetup orientation="default" pageOrder="downThenOver" useFirstPageNumber="0"/><colBreaks><brk id="2" man="1"/></colBreaks>"#,
    );
    assert_eq!(
        serde_json::to_value(sheet).unwrap(),
        serde_json::json!({
            "pageSetup": {
                "orientation": "default",
                "pageOrder": "downThenOver",
                "useFirstPageNumber": false
            },
            "colBreaks": [{ "id": 2, "man": true }]
        })
    );
}

#[test]
fn each_element_alone_makes_settings() {
    for element in [
        "<printOptions/>",
        "<pageMargins/>",
        "<pageSetup/>",
        "<headerFooter/>",
        r#"<rowBreaks><brk id="1"/></rowBreaks>"#,
        r#"<colBreaks><brk id="1"/></colBreaks>"#,
    ] {
        assert!(settings("", element).is_some(), "{element}");
    }
    let fit = r#"<sheetPr><pageSetUpPr fitToPage="0"/></sheetPr>"#;
    assert!(settings(fit, "").is_some());
}

#[test]
fn a_custom_paper_keeps_its_unit() {
    for width in ["210mm", "21cm", "8.5in", "595pt", "49.6pc", "49.6pi"] {
        assert_eq!(
            page_setup(&format!(r#"paperWidth="{width}""#))
                .paper_width
                .as_deref(),
            Some(width)
        );
    }
}
