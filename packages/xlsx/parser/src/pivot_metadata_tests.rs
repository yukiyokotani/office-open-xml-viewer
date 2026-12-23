use super::parse_sheet_native;
use serde_json::Value;
use std::io::{Cursor, Write};

fn workbook_with_pivot(
    pivot_xml: &str,
    pivot_rels: Option<&str>,
    cache_xml: Option<&str>,
) -> Vec<u8> {
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Report" sheetId="1" r:id="rIdSheet"/></sheets></workbook>"#;
    let workbook_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdSheet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let worksheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="3"><v>42</v></c></row></sheetData></worksheet>"#;
    let worksheet_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPivot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>"#;

    let mut entries = vec![
        ("xl/workbook.xml", workbook),
        ("xl/_rels/workbook.xml.rels", workbook_rels),
        ("xl/worksheets/sheet1.xml", worksheet),
        ("xl/worksheets/_rels/sheet1.xml.rels", worksheet_rels),
        ("xl/pivotTables/pivotTable1.xml", pivot_xml),
    ];
    if let Some(rels) = pivot_rels {
        entries.push(("xl/pivotTables/_rels/pivotTable1.xml.rels", rels));
    }
    if let Some(cache) = cache_xml {
        entries.push(("xl/pivotCache/pivotCacheDefinition7.xml", cache));
    }

    let mut bytes = Vec::new();
    {
        let mut zip = zip::ZipWriter::new(Cursor::new(&mut bytes));
        let options = zip::write::SimpleFileOptions::default();
        for (path, xml) in entries {
            zip.start_file(path, options).unwrap();
            zip.write_all(xml.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut zip);
        zip.finish().unwrap();
    }
    bytes
}

fn workbook_with_worksheet_rels(worksheet_rels: &[u8]) -> Vec<u8> {
    workbook_with_relationship_parts(worksheet_rels, PIVOT_RELS.as_bytes())
}

fn workbook_with_relationship_parts(worksheet_rels: &[u8], pivot_rels: &[u8]) -> Vec<u8> {
    let entries: [(&str, &[u8]); 7] = [
            (
                "xl/workbook.xml",
                br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Report" sheetId="1" r:id="rIdSheet"/></sheets></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdSheet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
            ),
            (
                "xl/worksheets/sheet1.xml",
                br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData></worksheet>"#,
            ),
            ("xl/worksheets/_rels/sheet1.xml.rels", worksheet_rels),
            ("xl/pivotTables/pivotTable1.xml", COMPLETE_PIVOT.as_bytes()),
            (
                "xl/pivotTables/_rels/pivotTable1.xml.rels",
                pivot_rels,
            ),
            (
                "xl/pivotCache/pivotCacheDefinition7.xml",
                COMPLETE_CACHE.as_bytes(),
            ),
        ];
    let mut bytes = Vec::new();
    {
        let mut zip = zip::ZipWriter::new(Cursor::new(&mut bytes));
        let options = zip::write::SimpleFileOptions::default();
        for (path, content) in entries {
            zip.start_file(path, options).unwrap();
            zip.write_all(content).unwrap();
        }
        crate::write_test_content_types(&mut zip);
        zip.finish().unwrap();
    }
    bytes
}

fn parse(data: &[u8]) -> Value {
    serde_json::from_str(&parse_sheet_native(data, 0, "Report").unwrap()).unwrap()
}

const COMPLETE_PIVOT: &str = r#"<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="SalesPivot" cacheId="99" dataCaption="Values"><location ref="A1:D8" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/><rowFields count="2"><field x="-2"/><field x="0"/></rowFields><colFields count="1"><field x="1"/></colFields><pageFields count="1"><pageField fld="-1" item="4" name="Region"/></pageFields><dataFields count="1"><dataField name="Sum of Sales" fld="3"/></dataFields><extLst><ext uri="urn:example:future-pivot-feature"/></extLst></pivotTableDefinition>"#;
const PIVOT_RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdCache" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition7.xml"/></Relationships>"#;
const COMPLETE_CACHE: &str = r#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" refreshOnLoad="1"><cacheSource type="worksheet"><worksheetSource ref="A1:D20" sheet="Data"/></cacheSource><cacheFields count="4"><cacheField name="Category"/><cacheField name="Month"/><cacheField name="Region"/><cacheField name="Sales"/></cacheFields></pivotCacheDefinition>"#;

#[test]
fn preserves_saved_cells_and_attaches_complete_pivot_facts() {
    let sheet = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));

    // Characterization: saved worksheet values and styles are authoritative.
    assert_eq!(
        sheet["rows"][0]["cells"][0]["value"]["number"].as_f64(),
        Some(42.0)
    );
    assert_eq!(sheet["rows"][0]["cells"][0]["styleIndex"], 3);

    let pivot = &sheet["pivotTables"][0];
    assert_eq!(pivot["name"], "SalesPivot");
    assert_eq!(pivot["cacheId"], 99);
    assert_eq!(pivot["location"]["top"], 1);
    assert_eq!(pivot["location"]["right"], 4);
    // ECMA-376 §18.10 CT_Field@x and CT_PageField@fld are signed; retain sentinels.
    assert_eq!(pivot["rowFields"], serde_json::json!([-2, 0]));
    assert_eq!(pivot["columnFields"], serde_json::json!([1]));
    assert_eq!(pivot["pageFields"][0]["field"], -1);
    assert_eq!(pivot["dataFields"][0]["field"], 3);
    assert_eq!(pivot["dataFields"][0]["subtotal"], "sum");
    assert_eq!(pivot["refreshOnLoad"], true);
    assert_eq!(pivot["cacheSource"]["kind"], "worksheet");
    assert_eq!(pivot["cacheSource"]["sheet"], "Data");
    assert_eq!(pivot["status"]["state"], "complete");
    assert_eq!(
        pivot["extensionUris"],
        serde_json::json!(["urn:example:future-pivot-feature"])
    );
}

#[test]
fn missing_cache_relationship_is_partial() {
    let sheet = parse(&workbook_with_pivot(COMPLETE_PIVOT, None, None));
    assert_eq!(sheet["pivotTables"][0]["status"]["state"], "partial");
    assert!(sheet["pivotTables"][0].get("refreshOnLoad").is_none());
    assert!(sheet["pivotTables"][0].get("cacheDefinitionPart").is_none());
    assert_eq!(
        sheet["pivotTables"][0]["status"]["reasons"][0]["kind"],
        "missingCacheRelationship"
    );
}

#[test]
fn resolved_cache_exposes_schema_default_refresh_as_known_false() {
    let cache = COMPLETE_CACHE.replace(" refreshOnLoad=\"1\"", "");
    let sheet = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(PIVOT_RELS),
        Some(&cache),
    ));
    assert_eq!(sheet["pivotTables"][0]["refreshOnLoad"], false);
    assert_eq!(
        sheet["pivotTables"][0]["cacheDefinitionPart"],
        "xl/pivotCache/pivotCacheDefinition7.xml"
    );
}

#[test]
fn rejects_extension_namespace_elements_as_core_pivot_identity_or_location() {
    let pivot = r#"<pivotTableDefinition xmlns="urn:not-spreadsheetml" name="Fake" cacheId="7"><location ref="A1:B2" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>"#;
    let sheet = parse(&workbook_with_pivot(
        pivot,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    assert_eq!(
        sheet["pivotDiagnostics"][0]["reason"]["kind"],
        "malformedXml"
    );
}

#[test]
fn malformed_field_fact_is_partial_instead_of_silently_omitted() {
    let pivot = COMPLETE_PIVOT.replace("<field x=\"0\"/>", "<field x=\"not-an-int\"/>");
    let sheet = parse(&workbook_with_pivot(
        &pivot,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    let reasons = sheet["pivotTables"][0]["status"]["reasons"]
        .as_array()
        .unwrap();
    assert!(reasons.iter().any(|r| r["kind"] == "malformedField"));

    let bad_item = COMPLETE_PIVOT.replace("item=\"4\"", "item=\"not-unsigned\"");
    let sheet = parse(&workbook_with_pivot(
        &bad_item,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    let reasons = sheet["pivotTables"][0]["status"]["reasons"]
        .as_array()
        .unwrap();
    assert!(reasons.iter().any(|r| r["field"] == "pageFields"));
}

#[test]
fn ambiguous_cache_relationship_is_partial_and_does_not_choose_a_target() {
    let rels = PIVOT_RELS.replace(
            "</Relationships>",
            r#"<Relationship Id="rIdCache2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition8.xml"/></Relationships>"#,
        );
    let sheet = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(&rels),
        Some(COMPLETE_CACHE),
    ));
    let pivot = &sheet["pivotTables"][0];
    assert!(pivot.get("cacheDefinitionPart").is_none());
    assert_eq!(
        pivot["status"]["reasons"][0]["kind"],
        "ambiguousCacheRelationship"
    );
}

#[test]
fn invalid_refresh_boolean_is_unknown_and_partial() {
    let cache = COMPLETE_CACHE.replace("refreshOnLoad=\"1\"", "refreshOnLoad=\"TRUE\"");
    let sheet = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(PIVOT_RELS),
        Some(&cache),
    ));
    let pivot = &sheet["pivotTables"][0];
    assert!(pivot.get("refreshOnLoad").is_none());
    assert_eq!(pivot["status"]["reasons"][0]["kind"], "malformedField");
}

#[test]
fn resolved_cache_part_is_retained_when_the_part_is_malformed() {
    let sheet = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(PIVOT_RELS),
        Some("<bad"),
    ));
    assert_eq!(
        sheet["pivotTables"][0]["cacheDefinitionPart"],
        "xl/pivotCache/pivotCacheDefinition7.xml"
    );
    assert_eq!(
        sheet["pivotTables"][0]["status"]["reasons"][0]["kind"],
        "malformedCacheDefinition"
    );
}

#[test]
fn presentation_formats_stay_complete_but_cache_field_group_is_partial() {
    let formatted = COMPLETE_PIVOT.replace(
            "<extLst>",
            "<formats count=\"0\"/><conditionalFormats count=\"0\"/><chartFormats count=\"0\"/><extLst>",
        );
    let complete = parse(&workbook_with_pivot(
        &formatted,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    assert_eq!(complete["pivotTables"][0]["status"]["state"], "complete");

    let grouped_cache = COMPLETE_CACHE.replace(
        "<cacheField name=\"Category\"/>",
        "<cacheField name=\"Category\"><fieldGroup/></cacheField>",
    );
    let partial = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(PIVOT_RELS),
        Some(&grouped_cache),
    ));
    let reasons = partial["pivotTables"][0]["status"]["reasons"]
        .as_array()
        .unwrap();
    assert!(reasons.iter().any(|r| r["feature"] == "fieldGroup"));
}

#[test]
fn recognized_unsupported_core_feature_is_partial_but_unknown_extension_is_not() {
    let pivot = COMPLETE_PIVOT.replace(
        "<extLst>",
        "<filters count=\"1\"><filter fld=\"0\" type=\"captionEqual\"/></filters><extLst>",
    );
    let sheet = parse(&workbook_with_pivot(
        &pivot,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    assert_eq!(sheet["pivotTables"][0]["status"]["state"], "partial");
    assert_eq!(
        sheet["pivotTables"][0]["status"]["reasons"][0]["kind"],
        "unsupportedSemanticFeature"
    );
    assert_eq!(
        sheet["pivotTables"][0]["status"]["reasons"][0]["feature"],
        "filters"
    );
}

#[test]
fn malformed_identity_or_location_skips_only_that_pivot_with_typed_diagnostic() {
    for (pivot, reason) in [
        ("<pivotTableDefinition", "malformedXml"),
        (
            r#"<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" cacheId="7"><location ref="A1:B2" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>"#,
            "missingIdentity",
        ),
        (
            r#"<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Bad" cacheId="7" dataCaption="Values"><location ref="not-a-range" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>"#,
            "invalidLocation",
        ),
    ] {
        let sheet = parse(&workbook_with_pivot(
            pivot,
            Some(PIVOT_RELS),
            Some(COMPLETE_CACHE),
        ));
        assert!(sheet.get("pivotTables").is_none());
        assert_eq!(sheet["pivotDiagnostics"][0]["reason"]["kind"], reason);
        assert_eq!(
            sheet["rows"][0]["cells"][0]["value"]["number"].as_f64(),
            Some(42.0)
        );
    }
}

#[test]
fn unsupported_cache_source_reason_serializes_camel_case_payload() {
    for source_type in ["external", "consolidation", "futureSource"] {
        let cache =
            COMPLETE_CACHE.replace("type=\"worksheet\"", &format!("type=\"{source_type}\""));
        let sheet = parse(&workbook_with_pivot(
            COMPLETE_PIVOT,
            Some(PIVOT_RELS),
            Some(&cache),
        ));
        let reason = sheet["pivotTables"][0]["status"]["reasons"]
            .as_array()
            .unwrap()
            .iter()
            .find(|reason| reason["kind"] == "unsupportedCacheSource")
            .unwrap();
        assert_eq!(reason["sourceType"], source_type);
        assert!(reason.get("source_type").is_none());
    }
}

#[test]
fn missing_required_cache_source_is_partial() {
    let cache = COMPLETE_CACHE.replace(
            r#"<cacheSource type="worksheet"><worksheetSource ref="A1:D20" sheet="Data"/></cacheSource>"#,
            "",
        );
    let sheet = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(PIVOT_RELS),
        Some(&cache),
    ));
    assert_eq!(sheet["pivotTables"][0]["status"]["state"], "partial");
    assert!(sheet["pivotTables"][0]["status"]["reasons"]
        .as_array()
        .unwrap()
        .iter()
        .any(|reason| reason["kind"] == "malformedCacheDefinition"));
}

#[test]
fn worksheet_source_relationship_is_exposed_and_partial_until_resolved() {
    let cache = COMPLETE_CACHE.replace(
            r#"<worksheetSource ref="A1:D20" sheet="Data"/>"#,
            r#"<worksheetSource xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdExternalSheet"/>"#,
        );
    let sheet = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(PIVOT_RELS),
        Some(&cache),
    ));
    let pivot = &sheet["pivotTables"][0];
    assert_eq!(pivot["cacheSource"]["relationshipId"], "rIdExternalSheet");
    assert!(pivot["status"]["reasons"]
        .as_array()
        .unwrap()
        .iter()
        .any(|reason| reason["kind"] == "unresolvedWorksheetSourceRelationship"));
}

#[test]
fn empty_worksheet_source_is_not_complete() {
    for replacement in ["", "<worksheetSource/>"] {
        let cache = COMPLETE_CACHE.replace(
            r#"<worksheetSource ref="A1:D20" sheet="Data"/>"#,
            replacement,
        );
        let sheet = parse(&workbook_with_pivot(
            COMPLETE_PIVOT,
            Some(PIVOT_RELS),
            Some(&cache),
        ));
        assert_eq!(sheet["pivotTables"][0]["status"]["state"], "partial");
    }
}

#[test]
fn malformed_pivot_relationships_are_not_reported_as_missing() {
    for rels in [
        "<Relationships",
        r#"<Relationships xmlns="urn:not-package-relationships"><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition7.xml"/></Relationships>"#,
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition7.xml"/></Relationships>"#,
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><NotRelationship Id="rIdCache" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition7.xml"/></Relationships>"#,
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdCache" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target=""/></Relationships>"#,
    ] {
        let sheet = parse(&workbook_with_pivot(COMPLETE_PIVOT, Some(rels), None));
        assert!(sheet["pivotTables"][0].get("cacheDefinitionPart").is_none());
        assert_eq!(
            sheet["pivotTables"][0]["status"]["reasons"][0]["kind"],
            "malformedCacheRelationships"
        );
    }
}

#[test]
fn location_rejects_out_of_bounds_and_misplaced_dollar_markers() {
    for bad_ref in ["XFE1", "A1048577", "A$1$", "$$A1", "$A1$"] {
        let pivot = COMPLETE_PIVOT.replace("A1:D8", bad_ref);
        let sheet = parse(&workbook_with_pivot(
            &pivot,
            Some(PIVOT_RELS),
            Some(COMPLETE_CACHE),
        ));
        assert_eq!(
            sheet["pivotDiagnostics"][0]["reason"]["kind"],
            "invalidLocation"
        );
    }
    for valid_ref in ["XFD1048576", "$A$1:$D$8"] {
        let pivot = COMPLETE_PIVOT.replace("A1:D8", valid_ref);
        let sheet = parse(&workbook_with_pivot(
            &pivot,
            Some(PIVOT_RELS),
            Some(COMPLETE_CACHE),
        ));
        assert_eq!(sheet["pivotTables"][0]["name"], "SalesPivot");
    }
}

#[test]
fn external_cache_relationship_is_partial_without_package_path() {
    let rels = PIVOT_RELS.replace("Target=", "TargetMode=\"External\" Target=");
    let sheet = parse(&workbook_with_pivot(COMPLETE_PIVOT, Some(&rels), None));
    let pivot = &sheet["pivotTables"][0];
    assert!(pivot.get("cacheDefinitionPart").is_none());
    assert_eq!(
        pivot["status"]["reasons"][0]["kind"],
        "externalCacheRelationship"
    );
}

#[test]
fn extension_uri_collection_ignores_non_spreadsheetml_ext_elements() {
    let pivot = COMPLETE_PIVOT.replace(
        "</extLst>",
        r#"<foreign:ext xmlns:foreign="urn:foreign" uri="urn:foreign:extension"/></extLst>"#,
    );
    let sheet = parse(&workbook_with_pivot(
        &pivot,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    assert_eq!(
        sheet["pivotTables"][0]["extensionUris"],
        serde_json::json!(["urn:example:future-pivot-feature"])
    );
}

#[test]
fn non_default_data_field_show_data_as_is_partial() {
    let pivot = COMPLETE_PIVOT.replace("fld=\"3\"", "fld=\"3\" showDataAs=\"percentOfTotal\"");
    let sheet = parse(&workbook_with_pivot(
        &pivot,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    assert!(sheet["pivotTables"][0]["status"]["reasons"]
        .as_array()
        .unwrap()
        .iter()
        .any(|reason| reason["feature"] == "dataField.showDataAs"));
}

#[test]
fn cache_invalid_fact_is_known_only_after_valid_cache_parse() {
    for (attribute, expected) in [("", false), (" invalid=\"1\"", true)] {
        let cache = COMPLETE_CACHE.replace(
            " refreshOnLoad=\"1\"",
            &format!("{attribute} refreshOnLoad=\"1\""),
        );
        let sheet = parse(&workbook_with_pivot(
            COMPLETE_PIVOT,
            Some(PIVOT_RELS),
            Some(&cache),
        ));
        assert_eq!(sheet["pivotTables"][0]["cacheInvalid"], expected);
    }
    let malformed = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(PIVOT_RELS),
        Some("<bad"),
    ));
    assert!(malformed["pivotTables"][0].get("cacheInvalid").is_none());
}

#[test]
fn missing_required_data_caption_skips_pivot_and_cache_fields_make_partial() {
    let no_caption = COMPLETE_PIVOT.replace(" dataCaption=\"Values\"", "");
    let sheet = parse(&workbook_with_pivot(
        &no_caption,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    assert_eq!(
        sheet["pivotDiagnostics"][0]["reason"]["kind"],
        "missingIdentity"
    );

    let no_fields = COMPLETE_CACHE.replace(
            r#"<cacheFields count="4"><cacheField name="Category"/><cacheField name="Month"/><cacheField name="Region"/><cacheField name="Sales"/></cacheFields>"#,
            "",
        );
    let sheet = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(PIVOT_RELS),
        Some(&no_fields),
    ));
    assert!(sheet["pivotTables"][0]["status"]["reasons"]
        .as_array()
        .unwrap()
        .iter()
        .any(|reason| reason["kind"] == "malformedCacheDefinition"));
}

#[test]
fn invalid_data_subtotal_is_raw_unknown_and_partial() {
    let pivot = COMPLETE_PIVOT.replace("fld=\"3\"", "fld=\"3\" subtotal=\"notAFunction\"");
    let sheet = parse(&workbook_with_pivot(
        &pivot,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    let field = &sheet["pivotTables"][0]["dataFields"][0];
    assert!(field.get("subtotal").is_none());
    assert_eq!(field["rawSubtotal"], "notAFunction");
    assert!(sheet["pivotTables"][0]["status"]["reasons"]
        .as_array()
        .unwrap()
        .iter()
        .any(|reason| reason["field"] == "dataFields.subtotal"));

    let bad_field = COMPLETE_PIVOT.replace("fld=\"3\"", "fld=\"not-unsigned\"");
    let sheet = parse(&workbook_with_pivot(
        &bad_field,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    assert!(sheet["pivotTables"][0]["status"]["reasons"]
        .as_array()
        .unwrap()
        .iter()
        .any(|reason| reason["field"] == "dataFields.field"));
}

#[test]
fn missing_required_cache_source_type_is_malformed_not_unsupported() {
    let cache = COMPLETE_CACHE.replace(" type=\"worksheet\"", "");
    let sheet = parse(&workbook_with_pivot(
        COMPLETE_PIVOT,
        Some(PIVOT_RELS),
        Some(&cache),
    ));
    let reasons = sheet["pivotTables"][0]["status"]["reasons"]
        .as_array()
        .unwrap();
    assert!(reasons
        .iter()
        .any(|reason| reason["kind"] == "malformedCacheDefinition"));
    assert!(!reasons
        .iter()
        .any(|reason| reason["kind"] == "unsupportedCacheSource"));
}

#[test]
fn omitted_saved_pivot_state_structures_are_named_partial_features() {
    let pivot = COMPLETE_PIVOT.replace(
            "<rowFields",
            r#"<pivotFields count="1"><pivotField><items count="1"><item x="0"/></items></pivotField></pivotFields><rowItems count="1"><i/></rowItems><colItems count="1"><i/></colItems><rowFields"#,
        );
    let sheet = parse(&workbook_with_pivot(
        &pivot,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    let features: Vec<_> = sheet["pivotTables"][0]["status"]["reasons"]
        .as_array()
        .unwrap()
        .iter()
        .filter_map(|reason| reason["feature"].as_str())
        .collect();
    assert!(features.contains(&"pivotFields"));
    assert!(features.contains(&"rowItems"));
    assert!(features.contains(&"colItems"));
}

#[test]
fn worksheet_relationship_failures_are_diagnostic_and_keep_saved_cells() {
    for (rels, reason) in [
        (
            b"<Relationships".as_slice(),
            "malformedWorksheetRelationships",
        ),
        (&[0xff][..], "unreadableWorksheetRelationships"),
    ] {
        let sheet = parse(&workbook_with_worksheet_rels(rels));
        assert_eq!(sheet["pivotDiagnostics"][0]["reason"]["kind"], reason);
        assert_eq!(
            sheet["rows"][0]["cells"][0]["value"]["number"].as_f64(),
            Some(42.0)
        );
    }
}

#[test]
fn bad_worksheet_pivot_relationship_does_not_suppress_valid_sibling() {
    let valid = r#"<Relationship Id="rIdValid" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>"#;
    for bad in [
        r#"<Relationship Id="rIdBad" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable"/>"#,
        r#"<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/ignored.xml"/>"#,
        r#"<Relationship Id="rIdBad" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" TargetMode="Bogus" Target="../pivotTables/ignored.xml"/>"#,
    ] {
        let rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{bad}{valid}</Relationships>"#
        );
        let sheet = parse(&workbook_with_worksheet_rels(rels.as_bytes()));
        assert_eq!(sheet["pivotTables"].as_array().unwrap().len(), 1);
        assert_eq!(
            sheet["pivotDiagnostics"][0]["reason"]["kind"],
            "malformedPivotRelationship"
        );
    }

    let rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdExternal" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" TargetMode="External" Target="https://example.invalid/pivot.xml"/>{valid}</Relationships>"#
    );
    let sheet = parse(&workbook_with_worksheet_rels(rels.as_bytes()));
    assert_eq!(sheet["pivotTables"].as_array().unwrap().len(), 1);
    assert_eq!(
        sheet["pivotDiagnostics"][0]["reason"]["kind"],
        "externalPivotRelationship"
    );

    let rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdMalformed" Target="ignored.xml"/>{valid}</Relationships>"#
    );
    let sheet = parse(&workbook_with_worksheet_rels(rels.as_bytes()));
    assert_eq!(sheet["pivotTables"].as_array().unwrap().len(), 1);
    assert_eq!(
        sheet["pivotDiagnostics"][0]["reason"]["kind"],
        "malformedWorksheetRelationships"
    );
}

#[test]
fn exact_strict_pivot_relationship_types_resolve_and_suffix_impostors_do_not() {
    let strict_sheet_rels = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPivot" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>"#;
    let data = workbook_with_worksheet_rels(strict_sheet_rels);
    let sheet = parse(&data);
    assert_eq!(sheet["pivotTables"].as_array().unwrap().len(), 1);

    let impostor = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPivot" Type="urn:foreign/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>"#;
    let sheet = parse(&workbook_with_worksheet_rels(impostor));
    assert!(sheet.get("pivotTables").is_none());

    let strict_cache_rels = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdCache" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition7.xml"/></Relationships>"#;
    let sheet = parse(&workbook_with_relationship_parts(
        strict_sheet_rels,
        strict_cache_rels,
    ));
    assert_eq!(sheet["pivotTables"][0]["status"]["state"], "complete");

    let impostor_cache_rels = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdCache" Type="urn:foreign/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition7.xml"/></Relationships>"#;
    let sheet = parse(&workbook_with_relationship_parts(
        strict_sheet_rels,
        impostor_cache_rels,
    ));
    assert_eq!(
        sheet["pivotTables"][0]["status"]["reasons"][0]["kind"],
        "missingCacheRelationship"
    );
}

#[test]
fn worksheet_source_ref_uses_bounded_a1_range_grammar() {
    for valid_ref in ["$A$1:$XFD$1048576", "A1:D20"] {
        let cache = COMPLETE_CACHE.replace("A1:D20", valid_ref);
        let sheet = parse(&workbook_with_pivot(
            COMPLETE_PIVOT,
            Some(PIVOT_RELS),
            Some(&cache),
        ));
        assert_eq!(
            sheet["pivotTables"][0]["cacheSource"]["reference"],
            valid_ref
        );
    }
    for invalid_ref in ["XFE1", "A1048577", "A$1$", "D20:A1"] {
        let cache = COMPLETE_CACHE.replace("A1:D20", invalid_ref);
        let sheet = parse(&workbook_with_pivot(
            COMPLETE_PIVOT,
            Some(PIVOT_RELS),
            Some(&cache),
        ));
        let pivot = &sheet["pivotTables"][0];
        assert!(pivot["cacheSource"].get("reference").is_none());
        assert!(pivot["status"]["reasons"]
            .as_array()
            .unwrap()
            .iter()
            .any(|reason| reason["field"] == "cacheSource.worksheetSource.ref"));
    }
}

fn workbook_with_pivot_and_styles(pivot_xml: &str, styles_xml: &str) -> Vec<u8> {
    let base = workbook_with_pivot(pivot_xml, Some(PIVOT_RELS), Some(COMPLETE_CACHE));
    let mut archive = zip::ZipArchive::new(Cursor::new(base)).unwrap();
    let mut bytes = Vec::new();
    {
        let mut zip = zip::ZipWriter::new(Cursor::new(&mut bytes));
        let options = zip::write::SimpleFileOptions::default();
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index).unwrap();
            let mut content = Vec::new();
            std::io::Read::read_to_end(&mut entry, &mut content).unwrap();
            zip.start_file(entry.name().unwrap(), options).unwrap();
            zip.write_all(&content).unwrap();
        }
        zip.start_file("xl/styles.xml", options).unwrap();
        zip.write_all(styles_xml.as_bytes()).unwrap();
        zip.finish().unwrap();
    }
    bytes
}

#[test]
fn unusable_pivot_style_and_overflowing_axis_items_are_reported_not_dropped() {
    let styled = COMPLETE_PIVOT.replace(
            "<extLst>",
            r#"<rowItems count="1"><i r="4294967295"><x/></i></rowItems><pivotTableStyleInfo name="Custom" showRowHeaders="1"/><extLst>"#,
        );
    let styles = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dxfs count="1"><dxf/></dxfs><tableStyles><tableStyle name="Custom" pivot="1"><tableStyleElement type="wholeTable" dxfId="0"/><tableStyleElement type="headerRow" dxfId="7"/></tableStyle></tableStyles></styleSheet>"#;
    let sheet = parse(&workbook_with_pivot_and_styles(&styled, styles));
    let pivot = &sheet["pivotTables"][0];
    assert_eq!(pivot["status"]["state"], "partial");
    let fields: Vec<_> = pivot["status"]["reasons"]
        .as_array()
        .unwrap()
        .iter()
        .filter(|reason| reason["kind"] == "malformedField")
        .map(|reason| reason["field"].as_str().unwrap().to_string())
        .collect();
    assert!(
        fields.contains(&"tableStyleElement.dxfId".to_string()),
        "{fields:?}"
    );
    assert!(fields.contains(&"rowItems.i".to_string()), "{fields:?}");
    assert!(pivot.get("style").is_none());
    assert!(pivot.get("rowItems").is_none());
}

#[test]
fn pivot_axis_data_placement_semantics_are_never_silently_complete() {
    for attributes in [" dataOnRows=\"true\"", " dataPosition=\"2\""] {
        let pivot = COMPLETE_PIVOT.replace(
            " dataCaption=\"Values\"",
            &format!(" dataCaption=\"Values\"{attributes}"),
        );
        let sheet = parse(&workbook_with_pivot(
            &pivot,
            Some(PIVOT_RELS),
            Some(COMPLETE_CACHE),
        ));
        assert!(sheet["pivotTables"][0]["status"]["reasons"]
            .as_array()
            .unwrap()
            .iter()
            .any(|reason| reason["feature"] == "pivotTable.dataPlacement"));
    }
    let pivot = COMPLETE_PIVOT.replace(
        " dataCaption=\"Values\"",
        " dataCaption=\"Values\" dataOnRows=\"false\"",
    );
    let sheet = parse(&workbook_with_pivot(
        &pivot,
        Some(PIVOT_RELS),
        Some(COMPLETE_CACHE),
    ));
    assert_eq!(sheet["pivotTables"][0]["status"]["state"], "complete");
}
