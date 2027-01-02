//! Links between standard conditional-format rules and their x14 extension.

use crate::cell_ref::attr_bool;
use crate::color::parse_color;
use crate::shared_formula;
use crate::styles::parse_dxf;
use crate::types::*;
use ooxml_common::ns::is_x_ns;
use ooxml_common::xstring::xstring;

pub(crate) const X14_CF_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
pub(crate) const XM_CF_NS: &str = "http://schemas.microsoft.com/office/excel/2006/main";

pub(crate) fn cf_ns_element(node: roxmltree::Node<'_, '_>, ns: &str, name: &str) -> bool {
    node.is_element() && node.tag_name().namespace() == Some(ns) && node.tag_name().name() == name
}

/// MS-XLSX 2.6.27: no-priority dataBar extensions link by GUID; a priority
/// rule is standalone and its id is ignored. A malformed/duplicate GUID never
/// selects arbitrary extension decoration (bounded fail-closed library policy).
pub(crate) fn cf_guid(text: &str) -> Option<String> {
    let text = text.trim();
    let bytes = text.as_bytes();
    if bytes.len() != 38 || bytes[0] != b'{' || bytes[37] != b'}' {
        return None;
    }
    for (i, &ch) in bytes[1..37].iter().enumerate() {
        if [8, 13, 18, 23].contains(&i) {
            if ch != b'-' {
                return None;
            }
        } else if !ch.is_ascii_hexdigit() {
            return None;
        }
    }
    Some(text.to_ascii_lowercase())
}

/// Return at most two actual standard-rule link identities; retaining any
/// larger list is unnecessary because multiple links are already ambiguous.
pub(crate) fn standard_cf_link(rule: roxmltree::Node<'_, '_>) -> (Option<String>, bool) {
    let mut ids = rule
        .children()
        .filter(|n| {
            n.is_element() && is_x_ns(n.tag_name().namespace()) && n.tag_name().name() == "extLst"
        })
        .flat_map(|n| {
            n.children().filter(|e| {
                e.is_element() && is_x_ns(e.tag_name().namespace()) && e.tag_name().name() == "ext"
            })
        })
        .flat_map(|n| n.children().filter(|e| cf_ns_element(*e, X14_CF_NS, "id")));
    // Count actual QName elements BEFORE GUID decoding. Filtering invalid
    // text first would turn valid+invalid into a single link, or invalid-only
    // into absent linkage and silently apply stale standard thresholds.
    // Refusal is library admission policy, not an Office linkage rule.
    let first = ids.next();
    let multiple = ids.next().is_some();
    let link = first.and_then(|n| n.text().and_then(cf_guid));
    let refused = multiple || (first.is_some() && link.is_none());
    (link, refused)
}

/// Only the worksheet extension container owns x14 CF facts; an unrelated
/// namespace or same-named nested element is not another formula ingress.
pub(crate) fn x14_cf_containers<'a, 'input>(
    root: roxmltree::Node<'a, 'input>,
) -> Vec<roxmltree::Node<'a, 'input>> {
    root.children()
        .filter(|n| {
            n.is_element() && is_x_ns(n.tag_name().namespace()) && n.tag_name().name() == "extLst"
        })
        .flat_map(|n| {
            n.children().filter(|e| {
                e.is_element() && is_x_ns(e.tag_name().namespace()) && e.tag_name().name() == "ext"
            })
        })
        .flat_map(|n| {
            n.children()
                .filter(|e| cf_ns_element(*e, X14_CF_NS, "conditionalFormattings"))
        })
        .flat_map(|n| {
            n.children()
                .filter(|e| cf_ns_element(*e, X14_CF_NS, "conditionalFormatting"))
        })
        .collect()
}

pub(crate) struct X14DataBarFacts {
    pub(crate) gradient: Option<bool>,
    pub(crate) lengths: (Option<u8>, Option<u8>),
    pub(crate) axis: xlsx_model::DataBarAxis,
    pub(crate) activity_formula: Option<String>,
    pub(crate) cfvos: Vec<(String, Option<String>)>,
    pub(crate) malformed: bool,
}

/// `minLength` and `maxLength` of a data bar, in percent.
pub(crate) fn data_bar_lengths(bar: roxmltree::Node<'_, '_>) -> (Option<u8>, Option<u8>) {
    let percent = |name| {
        bar.attribute(name)?
            .parse::<u8>()
            .ok()
            .filter(|v| *v <= 100)
    };
    (percent("minLength"), percent("maxLength"))
}

/// The axis, border and direction of an x14 data bar.
pub(crate) fn data_bar_axis(
    bar: roxmltree::Node<'_, '_>,
    theme_colors: &[String],
) -> xlsx_model::DataBarAxis {
    let color = |name| {
        let node = bar
            .children()
            .find(|n| cf_ns_element(*n, X14_CF_NS, name))?;
        parse_color(&node, theme_colors)
    };
    let flag = |name, default| attr_bool(&bar, name).unwrap_or(default);
    let border = flag("border", false);
    xlsx_model::DataBarAxis {
        position: bar
            .attribute("axisPosition")
            .filter(|p| matches!(*p, "middle" | "none"))
            .map(str::to_string),
        color: color("axisColor"),
        negative_color: color("negativeFillColor")
            .filter(|_| !flag("negativeBarColorSameAsPositive", false)),
        border: color("borderColor").filter(|_| border),
        negative_border: color("negativeBorderColor")
            .filter(|_| border && !flag("negativeBarBorderColorSameAsPositive", true)),
        direction: bar
            .attribute("direction")
            .filter(|d| matches!(*d, "leftToRight" | "rightToLeft"))
            .map(str::to_string),
    }
}

/// An x14 rule whose condition is a formula ([MS-XLSX] 2.6.27): Excel writes the
/// rules in this form that refer to another sheet. Its formulas are `xm:f`
/// children, of which a text rule's first is the condition, and its differential
/// format is its own `x14:dxf`. None for another kind, or without a formula.
pub(crate) fn x14_formula_rule(
    rule: roxmltree::Node<'_, '_>,
    kind: &str,
    sqref: &[CellRange],
    priority: i32,
    stop_if_true: bool,
    theme_colors: &[String],
) -> Option<CfRule> {
    let mut formulas = rule
        .children()
        .filter(|n| cf_ns_element(*n, XM_CF_NS, "f"))
        .map(|n| xstring(n.text().unwrap_or("")));
    let dxf = || {
        rule.children()
            .find(|n| cf_ns_element(*n, X14_CF_NS, "dxf"))
            .map(|n| Box::new(parse_dxf(n, theme_colors)))
    };
    match kind {
        "cellIs" => {
            // No operator takes more than two.
            let formulas: Vec<String> = formulas.by_ref().take(2).collect();
            (!formulas.is_empty()).then(|| CfRule::CellIs {
                operator: rule.attribute("operator").unwrap_or("equal").to_string(),
                formulas,
                dxf_id: None,
                dxf: dxf(),
                priority,
                stop_if_true,
            })
        }
        "expression" | "containsBlanks" | "notContainsBlanks" | "containsText"
        | "notContainsText" | "beginsWith" | "endsWith" | "containsErrors"
        | "notContainsErrors" | "timePeriod" => {
            let formula = rule
                .attribute("timePeriod")
                .filter(|_| kind == "timePeriod")
                .and_then(|period| time_period_formula(period, sqref))
                .or_else(|| formulas.next())?;
            Some(CfRule::Expression {
                formula,
                dxf_id: None,
                dxf: dxf(),
                priority,
                stop_if_true,
            })
        }
        _ => None,
    }
}

pub(crate) fn x14_formula_phases(rule: roxmltree::Node<'_, '_>, kind: &str) -> u8 {
    let direct_formula = rule.children().any(|n| cf_ns_element(n, XM_CF_NS, "f"));
    let threshold = rule
        .children()
        .filter(|n| {
            cf_ns_element(*n, X14_CF_NS, "dataBar")
                || cf_ns_element(*n, X14_CF_NS, "colorScale")
                || cf_ns_element(*n, X14_CF_NS, "iconSet")
        })
        .flat_map(|n| {
            n.children()
                .filter(|v| cf_ns_element(*v, X14_CF_NS, "cfvo"))
        })
        .any(|v| {
            v.attribute("type") == Some("formula")
                || v.children().any(|f| cf_ns_element(f, XM_CF_NS, "f"))
        });
    let direct = if direct_formula {
        match kind {
            "expression" => 1,
            "cellIs" => 2,
            "colorScale" | "dataBar" | "iconSet" => 4,
            // Location provenance only: a direct formula of another
            // unimplemented non-scale kind is reported, never evaluated.
            _ => 1,
        }
    } else {
        0
    };
    direct | if threshold { 8 } else { 0 }
}

/// The formula Excel writes for a date-occurring rule (§18.18.82
/// ST_TimePeriod) on the ranges `sqref`, or None for an unknown period. Excel
/// goes by the `timePeriod` attribute and ignores the rule's own formula where
/// the two disagree (observed in a PDF export). Relative references are
/// anchored at the top-left of all ranges together.
pub(crate) fn time_period_formula(period: &str, sqref: &[CellRange]) -> Option<String> {
    let template = match period {
        "today" => "FLOOR(#,1)=TODAY()",
        "yesterday" => "FLOOR(#,1)=TODAY()-1",
        "tomorrow" => "FLOOR(#,1)=TODAY()+1",
        "last7Days" => "AND(TODAY()-FLOOR(#,1)<=6,FLOOR(#,1)<=TODAY())",
        "lastWeek" => "AND(TODAY()-ROUNDDOWN(#,0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(#,0)<(WEEKDAY(TODAY())+7))",
        "thisWeek" => "AND(TODAY()-ROUNDDOWN(#,0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(#,0)-TODAY()<=7-WEEKDAY(TODAY()))",
        "nextWeek" => "AND(ROUNDDOWN(#,0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(#,0)-TODAY()<(15-WEEKDAY(TODAY())))",
        "lastMonth" => "AND(MONTH(#)=MONTH(EDATE(TODAY(),0-1)),YEAR(#)=YEAR(EDATE(TODAY(),0-1)))",
        "thisMonth" => "AND(MONTH(#)=MONTH(TODAY()),YEAR(#)=YEAR(TODAY()))",
        "nextMonth" => "AND(MONTH(#)=MONTH(EDATE(TODAY(),0+1)),YEAR(#)=YEAR(EDATE(TODAY(),0+1)))",
        _ => return None,
    };
    let mut cell = String::new();
    shared_formula::write_column(&mut cell, sqref.iter().map(|r| r.left).min()?, true);
    cell.push_str(&sqref.iter().map(|r| r.top).min()?.to_string());
    Some(template.replace('#', &cell))
}
