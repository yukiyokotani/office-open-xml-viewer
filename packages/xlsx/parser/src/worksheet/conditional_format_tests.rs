use super::parse_worksheet;
use crate::types::CfRule;

const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

fn parse_cf_rules(cf_xml: &str) -> Vec<CfRule> {
    let xml = format!(r#"<worksheet xmlns="{NS}"><sheetData/>{cf_xml}</worksheet>"#);
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    ws.conditional_formats
        .into_iter()
        .flat_map(|cf| cf.rules)
        .collect()
}

/// ECMA-376 §18.3.1.10: an `aboveAverage` rule with no extra attributes
/// defaults to `aboveAverage=true`, `equalAverage=false`, no `stdDev`.
#[test]
fn above_average_defaults() {
    let rules = parse_cf_rules(
        r#"<conditionalFormatting sqref="A1:A5"><cfRule type="aboveAverage" dxfId="0" priority="1"/></conditionalFormatting>"#,
    );
    match &rules[..] {
        [CfRule::AboveAverage {
            above_average,
            equal_average,
            std_dev,
            ..
        }] => {
            assert!(*above_average, "aboveAverage defaults to true");
            assert!(!*equal_average, "equalAverage defaults to false");
            assert_eq!(*std_dev, None, "no stdDev by default");
        }
        other => panic!("expected one AboveAverage rule, got {other:?}"),
    }
}

/// `aboveAverage="0"` flips to below-average; `equalAverage="1"` is honored.
#[test]
fn below_average_with_equal_average() {
    let rules = parse_cf_rules(
        r#"<conditionalFormatting sqref="A1:A5"><cfRule type="aboveAverage" aboveAverage="0" equalAverage="1" dxfId="0" priority="1"/></conditionalFormatting>"#,
    );
    match &rules[..] {
        [CfRule::AboveAverage {
            above_average,
            equal_average,
            ..
        }] => {
            assert!(!*above_average, "aboveAverage=\"0\" → false");
            assert!(*equal_average, "equalAverage=\"1\" → true");
        }
        other => panic!("expected one AboveAverage rule, got {other:?}"),
    }
}

/// `stdDev="2"` is captured as a band multiplier (ECMA-376 §18.3.1.10).
#[test]
fn above_average_std_dev() {
    let rules = parse_cf_rules(
        r#"<conditionalFormatting sqref="A1:A5"><cfRule type="aboveAverage" stdDev="2" dxfId="0" priority="1"/></conditionalFormatting>"#,
    );
    match &rules[..] {
        [CfRule::AboveAverage { std_dev, .. }] => {
            assert_eq!(*std_dev, Some(2), "stdDev=\"2\" captured");
        }
        other => panic!("expected one AboveAverage rule, got {other:?}"),
    }
}

/// §18.3.1.10 `stopIfTrue` survives on every rule type (see `CfRule`).
#[test]
fn stop_if_true_kept_for_every_rule_type() {
    let rule = |attrs: &str, body: &str| {
        format!(r#"<cfRule {attrs} dxfId="0" priority="1" stopIfTrue="1">{body}</cfRule>"#)
    };
    let f = "<formula>TRUE</formula>";
    let cf = [
            rule(r#"type="cellIs" operator="greaterThan""#, "<formula>0</formula>"),
            rule(r#"type="expression""#, f),
            rule(r#"type="containsText" operator="containsText" text="a""#, f),
            rule(r#"type="notContainsBlanks""#, f),
            rule(r#"type="containsErrors""#, f),
            rule(r#"type="top10" rank="3""#, ""),
            rule(r#"type="aboveAverage""#, ""),
            rule(r#"type="duplicateValues""#, ""),
            rule(r#"type="uniqueValues""#, ""),
            rule(r#"type="timePeriod" timePeriod="today""#, f),
            rule(
                r#"type="colorScale""#,
                r#"<colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale>"#,
            ),
            rule(
                r#"type="dataBar""#,
                r#"<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>"#,
            ),
            rule(
                r#"type="iconSet""#,
                r#"<iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>"#,
            ),
        ]
        .concat();
    let rules = parse_cf_rules(&format!(
        r#"<conditionalFormatting sqref="A1:A5">{cf}</conditionalFormatting>"#
    ));
    let json = serde_json::to_value(&rules).expect("rules serialize");
    let flags: Vec<(String, Option<bool>)> = json
        .as_array()
        .expect("array")
        .iter()
        .map(|r| {
            let kind = r["kind"].as_str().or(r["type"].as_str()).unwrap_or("");
            (kind.to_string(), r["stopIfTrue"].as_bool())
        })
        .collect();
    let expected_on = [
        "cellIs",
        "expression",
        "expression",
        "expression",
        "expression",
        "top10",
        "aboveAverage",
        "duplicateValues",
        "uniqueValues",
        "expression",
        "colorScale",
        "dataBar",
        "iconSet",
    ];
    assert_eq!(flags.len(), expected_on.len());
    for (i, kind) in expected_on.iter().enumerate() {
        assert_eq!(flags[i], (kind.to_string(), Some(true)), "rule {i}");
    }
}

/// The activity formula of a scale rule is kept from the SpreadsheetML
/// `<formula>` child and from the x14 rule's own `xm:f` (not the cfvo
/// `xm:f`s), and is absent when the rule has none.
#[test]
fn scale_rule_activity_formula() {
    let x14 = r#"<extLst><ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="iconSet" priority="1" stopIfTrue="1" activePresent="1"><xm:f>0</xm:f><x14:iconSet iconSet="3Arrows"><x14:cfvo type="num"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>3</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>7</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#;
    let xml = format!(
        r#"<worksheet xmlns="{NS}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData/><conditionalFormatting sqref="A2"><cfRule type="colorScale" priority="2"><formula>$B$1&gt;0</formula><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule><cfRule type="dataBar" priority="3"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>{x14}</worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    let json = serde_json::to_value(&ws.conditional_formats).expect("serialize");
    let formulas: Vec<(String, Option<String>)> = json
        .as_array()
        .expect("array")
        .iter()
        .flat_map(|cf| cf["rules"].as_array().expect("rules").clone())
        .map(|r| {
            (
                r["type"].as_str().unwrap_or("").to_string(),
                r["activeFormula"].as_str().map(str::to_string),
            )
        })
        .collect();
    assert!(formulas.contains(&("colorScale".into(), Some("$B$1>0".into()))));
    assert!(formulas.contains(&("dataBar".into(), None)));
    assert!(formulas.contains(&("iconSet".into(), Some("0".into()))));
}

/// An absent or false `stopIfTrue` is omitted from the wire on the
/// variants that serialize it only when set.
#[test]
fn stop_if_true_defaults_off() {
    let rules = parse_cf_rules(
        r#"<conditionalFormatting sqref="A1"><cfRule type="cellIs" operator="equal" dxfId="0" priority="1"><formula>1</formula></cfRule><cfRule type="top10" rank="1" dxfId="0" priority="2" stopIfTrue="0"/></conditionalFormatting>"#,
    );
    let json = serde_json::to_value(&rules).expect("rules serialize");
    assert!(json[0].get("stopIfTrue").is_none());
    assert!(json[1].get("stopIfTrue").is_none());
}

const X14_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM_NS: &str = "http://schemas.microsoft.com/office/excel/2006/main";

const LINK_GUID: &str = "{12345678-1234-1234-1234-123456789ABC}";

fn extension_rules(xml_body: &str) -> serde_json::Value {
    let xml = format!(
        r#"<worksheet xmlns="{NS}" xmlns:x14="{X14_NS}" xmlns:xm="{XM_NS}" xmlns:bad="urn:not-x14"><sheetData/>{xml_body}</worksheet>"#
    );
    let (ws, _) = parse_worksheet(&xml, &[], &[], "Sheet1").expect("worksheet parses");
    serde_json::to_value(&ws.conditional_formats).expect("serialize")
}

fn linked_data_bar(x14_rule_body: &str) -> serde_json::Value {
    let body = format!(
        r#"<conditionalFormatting sqref="A1:A3"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="link"><x14:id>{LINK_GUID}</x14:id></ext></extLst></cfRule></conditionalFormatting><extLst><ext uri="x14"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{LINK_GUID}">{x14_rule_body}</x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#
    );
    extension_rules(&body)[0]["rules"][0].clone()
}

/// Windows Excel PDF: bars run between 10 % and 90 % of the cell without
/// lengths, and an extension without them keeps those of the rule.
#[test]
fn data_bar_lengths_are_of_the_extension_else_of_the_rule() {
    let lengths = |classic: &str, x14: Option<&str>| {
        let link = x14.map_or(String::new(), |_| {
            format!(r#"<extLst><ext uri="link"><x14:id>{LINK_GUID}</x14:id></ext></extLst>"#)
        });
        let facts = x14.map_or(String::new(), |x14| {
            format!(
                r#"<extLst><ext uri="x14"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{LINK_GUID}"><x14:dataBar{x14}><x14:cfvo type="min"/><x14:cfvo type="max"/></x14:dataBar></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#
            )
        });
        let body = format!(
            r#"<conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1"><dataBar{classic}><cfvo type="min"/><cfvo type="max"/></dataBar>{link}</cfRule></conditionalFormatting>{facts}"#
        );
        extension_rules(&body)[0]["rules"][0]
            .get("lengths")
            .map(serde_json::Value::to_string)
    };
    let full = r#" minLength="0" maxLength="100""#;
    assert_eq!(lengths("", None).as_deref(), Some("[10,90]"));
    assert_eq!(lengths(full, None), None);
    assert_eq!(
        lengths(r#" minLength="20" maxLength="50""#, None).as_deref(),
        Some("[20,50]")
    );
    assert_eq!(lengths("", Some("")).as_deref(), Some("[10,90]"));
    assert_eq!(lengths("", Some(full)), None);
    assert_eq!(lengths(full, Some("")), None);
}

#[test]
fn data_bar_axis_is_of_the_extension() {
    let axis = |attributes: &str| {
        linked_data_bar(&format!(
            r#"<x14:dataBar {attributes}><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF000001"/><x14:negativeFillColor rgb="FF000002"/><x14:negativeBorderColor rgb="FF000003"/><x14:axisColor rgb="FF000004"/></x14:dataBar>"#
        ))["axis"]
            .clone()
    };
    assert_eq!(
        axis(""),
        serde_json::json!({ "color": "#000004", "negativeColor": "#000002" })
    );
    assert_eq!(
        axis(
            r#"border="1" negativeBarBorderColorSameAsPositive="0" axisPosition="middle" direction="rightToLeft""#
        ),
        serde_json::json!({
            "position": "middle", "color": "#000004", "negativeColor": "#000002",
            "border": "#000001", "negativeBorder": "#000003", "direction": "rightToLeft",
        })
    );
    assert_eq!(
        axis(r#"border="1" negativeBarColorSameAsPositive="1""#),
        serde_json::json!({ "color": "#000004", "border": "#000001" })
    );
}

#[test]
fn linked_x14_thresholds_are_effective_not_string_comparisons() {
    let control = linked_data_bar(
        r#"<x14:dataBar><x14:cfvo type="num"><xm:f>4</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>10</xm:f></x14:cfvo></x14:dataBar>"#,
    );
    assert_eq!(control["min"]["kind"], "num");
    assert_eq!(control["min"]["value"], "4");
    assert_eq!(control["max"]["value"], "10");
    assert!(control.get("extThresholdFormula").is_none());
    let automatic = linked_data_bar(
        r#"<x14:dataBar><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar>"#,
    );
    assert_eq!(automatic["min"]["kind"], "autoMin");
    assert_eq!(automatic["max"]["kind"], "autoMax");
    let formula = linked_data_bar(
        r#"<xm:f>$B$1&gt;0</xm:f><x14:dataBar gradient="0"><x14:cfvo type="formula"><xm:f>4</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>10</xm:f></x14:cfvo></x14:dataBar>"#,
    );
    assert_eq!(formula["extThresholdFormula"], true);
    assert_eq!(formula["min"]["kind"], "formula");
    assert!(formula["min"]["value"].is_null());
    assert_eq!(formula["activeFormula"], "$B$1>0");
    assert_eq!(formula["gradient"], false);
}

#[test]
fn standalone_x14_formula_rules_keep_their_order_formulas_and_own_format() {
    let json = extension_rules(
        r#"<extLst><ext uri="x14"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="8" stopIfTrue="1"><xm:f>Data!A1&gt;1</xm:f><x14:dxf><font><b/><color rgb="FFFF0000"/></font><fill><patternFill><bgColor rgb="FF00FF00"/></patternFill></fill></x14:dxf></x14:cfRule><x14:cfRule type="cellIs" priority="2" operator="between"><xm:f>1</xm:f><xm:f>Data!$B$1</xm:f></x14:cfRule><x14:cfRule type="dataBar" priority="3"><xm:f>1</xm:f><x14:dataBar><x14:cfvo type="formula"><xm:f>A1</xm:f></x14:cfvo><x14:cfvo type="max"/></x14:dataBar></x14:cfRule><x14:cfRule type="timePeriod" priority="4"/><x14:cfRule type="timePeriod" priority="5"><xm:f>TODAY()</xm:f></x14:cfRule><x14:cfRule type="containsText" priority="6" operator="containsText"><xm:f>NOT(ISERROR(SEARCH(Data!$A$1,A1)))</xm:f><xm:f>Data!$A$1</xm:f></x14:cfRule><x14:cfRule type="top10" priority="7"><xm:f>1</xm:f></x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#,
    );
    let rules = json[0]["rules"].as_array().unwrap();
    assert_eq!(rules.len(), 6);
    assert_eq!(rules[0]["type"], "expression");
    assert_eq!(rules[0]["formula"], "Data!A1>1");
    assert_eq!(rules[0]["priority"], 8);
    assert_eq!(rules[0]["stopIfTrue"], true);
    assert_eq!(rules[0]["dxf"]["font"]["bold"], true);
    assert_eq!(rules[0]["dxf"]["fill"]["fgColor"], "#00FF00");
    assert_eq!(rules[1]["type"], "cellIs");
    assert_eq!(rules[1]["operator"], "between");
    assert_eq!(rules[1]["formulas"], serde_json::json!(["1", "Data!$B$1"]));
    assert!(rules[1].get("dxf").is_none());
    assert_eq!(rules[2]["unsupportedFormulaPhases"], 12);
    assert_eq!(rules[3]["formula"], "TODAY()");
    assert_eq!(rules[4]["formula"], "NOT(ISERROR(SEARCH(Data!$A$1,A1)))");
    assert_eq!(rules[5]["type"], "other");
    assert_eq!(json[0]["sqref"][0]["bottom"], 3);
}

#[test]
fn x14_namespace_container_sqref_and_positive_priority_bound_the_inlet() {
    let json = extension_rules(
        r#"<bad:conditionalFormatting><bad:cfRule type="expression" priority="1"><xm:f>1</xm:f></bad:cfRule><xm:sqref>A1</xm:sqref></bad:conditionalFormatting><x14:conditionalFormatting><x14:cfRule type="expression" priority="1"><xm:f>1</xm:f></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting><extLst><ext uri="x14"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="0"><xm:f>1</xm:f></x14:cfRule><x14:cfRule type="expression" priority="-1"><xm:f>1</xm:f></x14:cfRule><x14:cfRule type="expression"><xm:f>1</xm:f></x14:cfRule><bad:cfRule type="expression" priority="1"><xm:f>1</xm:f></bad:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting><x14:conditionalFormatting><x14:cfRule type="expression" priority="1"><xm:f>1</xm:f></x14:cfRule></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#,
    );
    assert_eq!(json, serde_json::json!([]));
}

#[test]
fn x14_icon_numeric_values_survive_but_formula_literals_do_not_masquerade_as_numeric() {
    let json = extension_rules(
        r#"<extLst><ext uri="x14"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="iconSet" priority="1" id="ignored"><x14:iconSet iconSet="3Arrows"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>4</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>9</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><x14:cfRule type="iconSet" priority="2"><x14:iconSet><x14:cfvo type="formula"><xm:f>4</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#,
    );
    assert_eq!(json[0]["rules"][0]["type"], "iconSet");
    assert_eq!(json[0]["rules"][0]["cfvos"][1]["value"], "4");
    assert_eq!(json[0]["rules"][1]["type"], "other");
    assert_eq!(json[0]["rules"][1]["unsupportedFormulaPhases"], 8);
}

#[test]
fn malformed_actual_id_elements_refuse_instead_of_becoming_absent_links() {
    for ids in [
        "<x14:id>not-a-guid</x14:id>".to_string(),
        "<x14:id/>".to_string(),
        format!("<x14:id>{LINK_GUID}</x14:id><x14:id>not-a-guid</x14:id>"),
        format!("<x14:id>{LINK_GUID}</x14:id><x14:id/>"),
        format!("<x14:id>{LINK_GUID}</x14:id><x14:id>{LINK_GUID}</x14:id>"),
    ] {
        let xml = format!(
            r#"<conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/></dataBar><extLst><ext uri="link">{ids}</ext></extLst></cfRule></conditionalFormatting>"#
        );
        let json = extension_rules(&xml);
        assert_eq!(json[0]["rules"][0]["type"], "other", "{ids}");
        assert_eq!(json[0]["rules"][0]["unsupportedFormulaPhases"], 8);
    }
    // Foreign ids and unmatched extension records are not owned links;
    // this malformed-standard policy must not warn on ignored extensions.
    let json = extension_rules(
        r#"<conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/></dataBar><extLst><ext uri="link"><bad:id>not-a-guid</bad:id></ext></extLst></cfRule></conditionalFormatting><extLst><ext uri="x14"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="not-a-guid"><xm:f>1</xm:f><x14:dataBar/></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#,
    );
    assert_eq!(json.as_array().unwrap().len(), 1);
    assert_eq!(json[0]["rules"][0]["type"], "dataBar");
    assert!(json[0]["rules"][0]
        .get("unsupportedFormulaPhases")
        .is_none());
}

#[test]
fn repeated_standard_links_do_not_multiply_extension_payload() {
    let rule = format!(
        r#"<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/></dataBar><extLst><ext uri="link"><x14:id>{LINK_GUID}</x14:id></ext></extLst></cfRule>"#
    );
    let xml = format!(
        r#"<conditionalFormatting sqref="A1:A3">{rule}{rule}</conditionalFormatting><extLst><ext uri="x14"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{LINK_GUID}"><xm:f>$B$1</xm:f><x14:dataBar><x14:cfvo type="num"><xm:f>4</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>10</xm:f></x14:cfvo></x14:dataBar></x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#
    );
    let json = extension_rules(&xml);
    for rule in json[0]["rules"].as_array().unwrap() {
        assert_eq!(rule["type"], "other");
        assert_eq!(rule["unsupportedFormulaPhases"], 8);
        assert!(rule.get("activeFormula").is_none());
        assert!(rule.get("min").is_none());
    }
    let standard = parse_cf_rules(
        r#"<conditionalFormatting sqref="A1"><cfRule type="timePeriod" priority="1"><formula>FLOOR(A1,1)=TODAY()</formula></cfRule><cfRule type="futureRule" priority="2"><formula>TRUE</formula></cfRule></conditionalFormatting>"#,
    );
    let rules = serde_json::to_value(standard).unwrap();
    // Excel writes the date comparison of a timePeriod rule as its formula.
    assert_eq!(rules[0]["type"], "expression");
    assert_eq!(rules[0]["formula"], "FLOOR(A1,1)=TODAY()");
    assert_eq!(rules[1]["unsupportedFormulaPhases"], 1);
    // Excel goes by the attribute, whatever the formula says.
    let period = |attributes: &str| {
        let rules = parse_cf_rules(&format!(
            r#"<conditionalFormatting sqref="AB6:AB8 C3:D5"><cfRule type="timePeriod" priority="1" {attributes}><formula>TRUE</formula></cfRule></conditionalFormatting>"#
        ));
        serde_json::to_value(rules).unwrap()[0]["formula"].clone()
    };
    assert_eq!(
        period(r#"timePeriod="thisMonth""#),
        "AND(MONTH(C3)=MONTH(TODAY()),YEAR(C3)=YEAR(TODAY()))"
    );
    assert_eq!(period(r#"timePeriod="someday""#), "TRUE");
}

#[test]
fn duplicate_link_guid_and_malformed_thresholds_fail_closed() {
    let json = linked_data_bar(
        r#"<x14:dataBar><x14:cfvo type="num"/><x14:cfvo type="num"/><x14:cfvo type="num"/></x14:dataBar>"#,
    );
    assert_eq!(json["type"], "other");
    assert_eq!(json["unsupportedFormulaPhases"], 8);
    let standard = format!(
        r#"<conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="link"><x14:id>{LINK_GUID}</x14:id></ext></extLst></cfRule></conditionalFormatting>"#
    );
    let bar = r#"<x14:dataBar gradient="0"><x14:cfvo type="num"><xm:f>4</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>10</xm:f></x14:cfvo></x14:dataBar>"#;
    let duplicate = format!(
        r#"{standard}<extLst><ext uri="x14"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{LINK_GUID}">{bar}</x14:cfRule><x14:cfRule type="dataBar" id="{LINK_GUID}">{bar}</x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#
    );
    let json = extension_rules(&duplicate);
    assert_eq!(json[0]["rules"][0]["type"], "other");
    assert_eq!(json[0]["rules"][0]["unsupportedFormulaPhases"], 8);
    let standalone = format!(
        r#"{standard}<extLst><ext uri="x14"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" priority="2" id="{LINK_GUID}">{bar}</x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#
    );
    assert_eq!(
        extension_rules(&standalone)[0]["rules"][0]["min"]["kind"],
        "min"
    );
}

/// ECMA-376 §18.3.1.28 and §18.3.1.49 `showValue`, on in its absence.
#[test]
fn show_value_off_hides_the_value_of_bars_and_icon_sets() {
    let cfvos = r#"<cfvo type="min"/><cfvo type="max"/>"#;
    let json = extension_rules(&format!(
        r#"<conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1"><dataBar showValue="0">{cfvos}<color rgb="FF638EC6"/></dataBar></cfRule><cfRule type="dataBar" priority="2"><dataBar>{cfvos}<color rgb="FF638EC6"/></dataBar></cfRule><cfRule type="iconSet" priority="3"><iconSet showValue="0">{cfvos}</iconSet></cfRule><cfRule type="iconSet" priority="4"><iconSet showValue="1">{cfvos}</iconSet></cfRule></conditionalFormatting><extLst><ext uri="x14"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="iconSet" priority="5"><x14:iconSet iconSet="3Stars" showValue="0"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#
    ));
    let hidden = |block: usize, rule: usize| json[block]["rules"][rule]["hideValue"].clone();
    assert_eq!(hidden(0, 0), true);
    assert!(hidden(0, 1).is_null());
    assert_eq!(hidden(0, 2), true);
    assert!(hidden(0, 3).is_null());
    assert_eq!(hidden(1, 0), true);
}
