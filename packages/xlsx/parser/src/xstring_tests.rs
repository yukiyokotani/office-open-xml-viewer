//! Every string the parser reads is decoded exactly when its schema type is
//! `ST_Xstring` (ooxml_common::xstring): a field that is read somewhere new,
//! or by a second reader, must not show `_x0041_` where Excel shows `A`, and
//! a DrawingML `xsd:string` must keep it.

use std::io::Write;

use crate::{parse_sheet_native, parse_xlsx_inner, to_markdown_native};

const X: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM: &str = "http://schemas.microsoft.com/office/excel/2006/main";
const C: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

fn package(parts: &[(&str, String)]) -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut zip = zip::ZipWriter::new(std::io::Cursor::new(&mut bytes));
    for (name, xml) in parts {
        zip.start_file(*name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(xml.as_bytes()).unwrap();
    }
    zip.finish().unwrap();
    bytes
}

fn rels(entries: &[(&str, &str, &str)]) -> String {
    let body: String = entries
        .iter()
        .map(|(id, kind, target)| {
            let kind = if kind.contains(':') {
                kind.to_string()
            } else {
                format!("{R}/{kind}")
            };
            format!(r#"<Relationship Id="{id}" Type="{kind}" Target="{target}"/>"#)
        })
        .collect();
    format!(r#"<Relationships xmlns="{REL}">{body}</Relationships>"#)
}

fn workbook() -> Vec<u8> {
    let anchor = |row: u32, body: &str| {
        format!(
            "<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{body}<xdr:clientData/></xdr:twoCellAnchor>",
            row + 9
        )
    };
    package(&[
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#.into()),
        ("_rels/.rels", rels(&[("rId1", "officeDocument", "xl/workbook.xml")])),
        ("xl/workbook.xml", format!(
            r#"<workbook xmlns="{X}" xmlns:r="{R}"><sheets><sheet name="sheet-name_x0041_" sheetId="1" r:id="rId1"/><sheet name="Data" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="defined-name_x0041_">"defined-formula_x0041_"</definedName></definedNames></workbook>"#
        )),
        ("xl/_rels/workbook.xml.rels", rels(&[
            ("rId1", "worksheet", "worksheets/sheet1.xml"),
            ("rId2", "worksheet", "worksheets/sheet2.xml"),
            ("rId3", "styles", "styles.xml"),
            ("rId4", "sharedStrings", "sharedStrings.xml"),
            ("rId5", "http://schemas.microsoft.com/office/2017/10/relationships/person", "persons/person.xml"),
        ])),
        ("xl/styles.xml", format!(
            r#"<styleSheet xmlns="{X}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0&quot;num-fmt_x0041_&quot;"/></numFmts><fonts count="1"><font><sz val="11"/><name val="cell-font_x0041_"/></font></fonts><cellXfs count="1"><xf numFmtId="164" fontId="0"/></cellXfs><dxfs count="1"><dxf><font><name val="dxf-font_x0041_"/></font><numFmt numFmtId="165" formatCode="0&quot;dxf-num-fmt_x0041_&quot;"/></dxf></dxfs></styleSheet>"#
        )),
        ("xl/sharedStrings.xml", format!(
            r#"<sst xmlns="{X}"><si><t>shared_x0041_</t><rPh sb="0" eb="1"><t>phonetic_x0041_</t></rPh></si><si><r><rPr><rFont val="run-font_x0041_"/></rPr><t>rich_x0041_</t></r><r><t>split_x00</t></r><r><t>41_</t></r></si></sst>"#
        )),
        ("xl/worksheets/sheet1.xml", format!(
            r#"<worksheet xmlns="{X}" xmlns:r="{R}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="inlineStr"><is><t>inline_x0041_</t></is></c><c r="D1" t="str"><f>"cell-formula_x0041_"</f><v>cached_x0041_</v></c><c r="E1"><v>1</v></c></row></sheetData>
<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1" dxfId="0"><formula>A1="cf-expression_x0041_"</formula></cfRule><cfRule type="cellIs" operator="equal" priority="2" dxfId="0"><formula>"cf-cell-is_x0041_"</formula></cfRule><cfRule type="colorScale" priority="3"><formula>"cf-active_x0041_"</formula><colorScale><cfvo type="formula" val="&quot;cfvo-scale_x0041_&quot;"/><color rgb="FFFFFFFF"/></colorScale></cfRule><cfRule type="iconSet" priority="4"><iconSet><cfvo type="formula" val="&quot;cfvo-icon_x0041_&quot;"/></iconSet></cfRule></conditionalFormatting>
<dataValidations count="1"><dataValidation type="list" sqref="A2" promptTitle="dv-prompt-title_x0041_" prompt="dv-prompt_x000D_&#10;_x0041_" errorTitle="dv-error-title_x0041_" error="dv-error_x0041_"><formula1>"dv-first_x0041_"</formula1><formula2>"dv-second_x0041_"</formula2></dataValidation></dataValidations>
<hyperlinks><hyperlink ref="A1" location="link-location_x0041_" display="link-display_x0041_"/></hyperlinks><drawing r:id="rId1"/><legacyDrawing r:id="rId9"/>
<extLst><ext uri="cf" xmlns:x14="{X14}" xmlns:xm="{XM}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="iconSet" priority="5" activePresent="1"><xm:f>"x14-active_x0041_"</xm:f><x14:iconSet custom="1"><x14:cfvo type="num"><xm:f>"x14-cfvo_x0041_"</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>"#
        )),
        ("xl/worksheets/_rels/sheet1.xml.rels", rels(&[
            ("rId1", "drawing", "../drawings/drawing1.xml"),
            ("rId2", "comments", "../comments1.xml"),
            ("rId3", "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment", "../threadedComments/threadedComment1.xml"),
            ("rId4", "table", "../tables/table1.xml"),
            ("rId5", "pivotTable", "../pivotTables/pivotTable1.xml"),
            ("rId6", "http://schemas.microsoft.com/office/2007/relationships/slicer", "../slicers/slicer1.xml"),
        ])),
        ("xl/worksheets/sheet2.xml", format!(
            r#"<worksheet xmlns="{X}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>plain-inline_x0041_</t></is></c><c r="B1" t="str"><v>plain-cached_x0041_</v></c></row></sheetData></worksheet>"#
        )),
        ("xl/comments1.xml", format!(
            r#"<comments xmlns="{X}"><authors><author>note-author_x0041_</author></authors><commentList><comment ref="A1" authorId="0"><text><t>note_x0041_</t></text></comment></commentList></comments>"#
        )),
        ("xl/persons/person.xml", r#"<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="person_x0041_" id="{P}"/></personList>"#.into()),
        ("xl/threadedComments/threadedComment1.xml", r#"<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="B1" personId="{P}" id="{T}"><text>threaded_x0041_</text></threadedComment></ThreadedComments>"#.into()),
        ("xl/tables/table1.xml", format!(
            r#"<table xmlns="{X}" id="1" name="T" displayName="T" ref="G1:G2"><tableColumns count="1"><tableColumn id="1" name="h"/></tableColumns><tableStyleInfo name="table-style_x0041_"/></table>"#
        )),
        ("xl/pivotTables/pivotTable1.xml", format!(
            r#"<pivotTableDefinition xmlns="{X}" name="pivot_x0041_" cacheId="1" dataCaption="Values"><location ref="J1:K4" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pageFields count="1"><pageField fld="0" name="pivot-page_x0041_"/></pageFields><dataFields count="1"><dataField name="pivot-data_x0041_" fld="0"/></dataFields></pivotTableDefinition>"#
        )),
        ("xl/pivotTables/_rels/pivotTable1.xml.rels", rels(&[("rId1", "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml")])),
        ("xl/pivotCache/pivotCacheDefinition1.xml", format!(
            r#"<pivotCacheDefinition xmlns="{X}"><cacheSource type="worksheet"><worksheetSource sheet="pivot-sheet_x0041_" name="pivot-source_x0041_"/></cacheSource><cacheFields count="1"><cacheField name="field_x0041_"><sharedItems><s v="slicer-item_x0041_"/></sharedItems></cacheField></cacheFields></pivotCacheDefinition>"#
        )),
        ("xl/slicerCaches/slicerCache1.xml", format!(
            r#"<slicerCacheDefinition xmlns="{X14}" name="cache_x0041_" sourceName="fieldA"><data><tabular pivotCacheId="1"><items count="1"><i x="0" s="1"/></items></tabular></data></slicerCacheDefinition>"#
        )),
        ("xl/slicers/slicer1.xml", format!(
            r#"<slicers xmlns="{X14}"><slicer name="slicer_x0041_" cache="cacheA" caption="slicer-caption_x0041_" rowHeight="241300"/></slicers>"#
        )),
        ("xl/drawings/drawing1.xml", format!(
            r#"<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}">{}{}{}</xdr:wsDr>"#,
            anchor(2, &format!(r#"<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="{C}"><c:chart xmlns:c="{C}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>"#)),
            anchor(12, r#"<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Text"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm><a:prstGeom prst="rect"/></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>raw-shape_x0041_</a:t></a:r></a:p></xdr:txBody></xdr:sp>"#),
            anchor(22, &format!(r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14" xmlns:x14="{X14}"><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="slicerA"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><x14:slicer name="slicerA"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice></mc:AlternateContent>"#)),
        )),
        ("xl/drawings/_rels/drawing1.xml.rels", rels(&[("rId1", "chart", "../charts/chart1.xml")])),
        ("xl/charts/chart1.xml", format!(
            r#"<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>raw-title_x0041_</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>[1]S!A1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>series_x0041_</c:v></c:pt></c:strCache></c:strRef></c:tx><c:dLbls><c:numFmt formatCode="0&quot;label-fmt_x0041_&quot;" sourceLinked="0"/><c:showVal val="1"/><c:separator>raw-separator_x0041_</c:separator></c:dLbls><c:trendline><c:name>raw-trendline_x0041_</c:name><c:trendlineType val="linear"/><c:trendlineLbl><c:numFmt formatCode="0&quot;trend-fmt_x0041_&quot;"/></c:trendlineLbl></c:trendline><c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>category_x0041_</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:formatCode>0"cache-fmt_x0041_"</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser><c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>series-literal_x0041_</c:v></c:tx><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>4</c:v></c:pt></c:numLit></c:val></c:ser><c:ser><c:idx val="2"/><c:order val="2"/><c:tx><c:strRef><c:f>Data!$A$1</c:f></c:strRef></c:tx><c:val><c:numRef><c:f>Data!$C$1</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart><c:catAx><c:axId val="1"/><c:title><c:tx><c:strRef><c:f>[1]S!A2</c:f><c:strCache><c:pt idx="0"><c:v>axis-title_x0041_</c:v></c:pt></c:strCache></c:strRef></c:tx></c:title><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:numFmt formatCode="0&quot;axis-fmt_x0041_&quot;" sourceLinked="0"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>"#
        )),
    ])
}

/// The third series takes its name from the other sheet through the narrow row
/// reader (worksheet_plain_rows.rs), which reads the same cells a second time.
#[test]
fn decodes_exactly_the_xstring_fields() {
    let bytes = workbook();
    let mut model = serde_json::to_string(&parse_xlsx_inner(&bytes).unwrap()).unwrap();
    // The caller passes the name the workbook index gave it.
    model += &parse_sheet_native(&bytes, 0, "sheet-nameA").unwrap();
    model += &parse_sheet_native(&bytes, 1, "Data").unwrap();
    model += &to_markdown_native(&bytes).unwrap();
    let wrong: Vec<&str> = [
        "sheet-name",
        "defined-name",
        "defined-formula",
        "num-fmt",
        "cell-font",
        "dxf-font",
        "dxf-num-fmt",
        "shared",
        "phonetic",
        "run-font",
        "rich",
        "inline",
        "cell-formula",
        "cached",
        "cf-expression",
        "cf-cell-is",
        "cf-active",
        "cfvo-scale",
        "cfvo-icon",
        "x14-active",
        "x14-cfvo",
        "dv-prompt-title",
        "dv-error-title",
        "dv-error",
        "dv-first",
        "dv-second",
        "link-location",
        "link-display",
        "note-author",
        "note",
        "person",
        "threaded",
        "table-style",
        "pivot",
        "pivot-page",
        "pivot-data",
        "pivot-sheet",
        "pivot-source",
        "slicer-caption",
        "slicer-item",
        "series",
        "series-literal",
        "category",
        "axis-title",
        "label-fmt",
        "trend-fmt",
        "cache-fmt",
        "axis-fmt",
        "plain-inline",
        "plain-cached",
    ]
    .into_iter()
    .filter(|field| {
        !model.contains(&format!("{field}A")) || model.contains(&format!("{field}_x0041_"))
    })
    .collect();
    assert!(wrong.is_empty(), "not decoded everywhere: {wrong:?}");
    assert!(model.contains(r"dv-prompt\r\nA"));
    // One `<t>` is one Xstring: runs do not join into an escape.
    assert!(model.contains("split_x0041_"));
    for field in ["raw-shape", "raw-title", "raw-separator", "raw-trendline"] {
        assert!(
            model.contains(&format!("{field}_x0041_")),
            "{field} is xsd:string"
        );
    }
}
