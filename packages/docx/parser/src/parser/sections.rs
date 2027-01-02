//! Sections: page geometry, columns, borders, line numbers, and header and
//! footer references (ECMA-376 §17.6).
use super::*;

/// The references of one section to its headers, or to its footers: the type
/// ("default" | "first" | "even") and the `r:id` of the document relationship
/// naming the part. The part is resolved from that relationship (TargetMode
/// and all) when the story is loaded.
///
/// They are in the order in which their lists are numbered, where one list
/// runs through several of them: the inherited references, then the section's
/// own in document order. ECMA-376 §17.9 and §17.10 state no order, and
/// Word's has not been measured.
#[derive(Default, Clone)]
pub(super) struct StoryRefs(Vec<(String, String)>);

impl StoryRefs {
    fn set(&mut self, kind: String, rid: String) {
        self.0.retain(|(known, _)| *known != kind);
        self.0.push((kind, rid));
    }

    pub(super) fn iter(&self) -> impl Iterator<Item = (&str, &str)> {
        self.0.iter().map(|(kind, rid)| (&**kind, &**rid))
    }

    #[cfg(test)]
    fn get(&self, kind: &str) -> Option<&String> {
        self.0
            .iter()
            .find_map(|(known, rid)| (known == kind).then_some(rid))
    }
}

/// Section-level header/footer references collected from sectPr.
#[derive(Default, Clone)]
pub(super) struct SectionRefs {
    pub(super) headers: StoryRefs,
    pub(super) footers: StoryRefs,
}

/// A section's effective header/footer set + its own `<w:titlePg>` flag, ready to
/// stamp on the `SectionBreak` marker that ends that section. Loaded from the
/// package zip after `resolve_section_refs` computes each section's inherited
/// reference snapshot (ECMA-376 §17.10.1).
#[derive(Default, Clone)]
pub(super) struct ResolvedSectionHf {
    pub(super) headers: HeadersFooters,
    pub(super) footers: HeadersFooters,
    pub(super) title_page: bool,
}

/// ECMA-376 §17.10.1 — resolve each section's EFFECTIVE header/footer references
/// with inheritance preserved. Walks every `<w:sectPr>` in `body_node` in
/// document order (mid-body sectPrs in pPr / loose, then the body-level one last),
/// maintaining a running `SectionRefs`: for each section it merges THAT section's
/// own references onto the running state (so a section that omits a reference of a
/// given type inherits the previous section's — e.g. sample-12's running header
/// declared only on the first section), then SNAPSHOTS the running state as that
/// section's effective set.
///
/// `<w:titlePg>` (§17.10.6) is NOT inherited: each snapshot carries its own
/// sectPr's flag (only the header/footer references inherit, §17.10.1).
///
/// Returns one `(NodeId, SectionRefs, title_page)` per sectPr, keyed by the sectPr
/// node id so `parse_body_elements` can attach the resolved set to the matching
/// `SectionBreak` marker (and `parse()` resolve the body-level one for
/// `Document.headers/footers`).
pub(super) fn resolve_section_refs(
    body_node: roxmltree::Node,
    rel_map: &HashMap<String, String>,
) -> Vec<(roxmltree::NodeId, SectionRefs, bool)> {
    let mut running = SectionRefs::default();
    let mut out = Vec::new();
    for sp in body_node
        .descendants()
        .filter(|n| n.is_element() && n.tag_name().name() == "sectPr")
    {
        merge_section_refs(sp, rel_map, &mut running);
        let title_page = bool_prop(sp, "titlePg").unwrap_or(false);
        out.push((sp.id(), running.clone(), title_page));
    }
    out
}

/// [MS-DOCX] `w15:footnoteColumns` of one `w:sectPr`, after Markup
/// Compatibility processing as the body projector applies it: the selected
/// branch of each `mc:AlternateContent` (Part 3 §9.3), nested ones too, and
/// the content of an ignorable element named by `mc:ProcessContent` (§9.2).
pub(super) fn section_footnote_columns<'a, 'input>(
    sect_pr: roxmltree::Node<'a, 'input>,
) -> Option<roxmltree::Node<'a, 'input>> {
    use ooxml_common::bounded_xml::{MceScope, MCE_NS};
    use ooxml_common::mce::derive_scope;
    use std::rc::Rc;

    let understood = |namespace: &str| {
        crate::document_projector::docx_understands_namespace(namespace) || namespace == W15_NS
    };
    fn find<'a, 'input>(
        parent: roxmltree::Node<'a, 'input>,
        scope: &Rc<MceScope>,
        understood: &dyn Fn(&str) -> bool,
    ) -> Option<roxmltree::Node<'a, 'input>> {
        parent
            .children()
            .filter(|node| node.is_element())
            .find_map(|node| {
                let scope = derive_scope(node, scope);
                let namespace = node.tag_name().namespace();
                let local_name = node.tag_name().name();
                if namespace == Some(W15_NS) && local_name == "footnoteColumns" {
                    return Some(node);
                }
                if namespace == Some(MCE_NS) && local_name == "AlternateContent" {
                    let branch = ooxml_common::mce::select_alternate_content(node, understood)?;
                    return find(branch, &derive_scope(branch, &scope), understood);
                }
                let namespace = namespace?;
                (scope.is_ignorable(namespace)
                    && !crate::document_projector::docx_understands_namespace(namespace)
                    && scope.processes_content(namespace, local_name))
                .then(|| find(node, &scope, understood))
                .flatten()
            })
    }
    let mut ancestors: Vec<_> = sect_pr
        .ancestors()
        .filter(|node| node.is_element())
        .collect();
    ancestors.reverse();
    let scope = ancestors
        .into_iter()
        .fold(MceScope::root(), |scope, node| derive_scope(node, &scope));
    find(sect_pr, &scope, &understood)
}

/// §17.6.17–18: inspect one logical body block, in the same order as
/// SectionBreak emission. Only the paragraph mark or a top-level sectPr
/// owns section-wide note numbering.
pub(super) fn body_block_section_properties<'a, 'input>(
    block: roxmltree::Node<'a, 'input>,
) -> Option<roxmltree::Node<'a, 'input>> {
    if !is_w_ns(block.tag_name().namespace()) {
        return None;
    }
    match block.tag_name().name() {
        "p" => child_w(block, "pPr").and_then(|properties| child_w(properties, "sectPr")),
        "sectPr" => Some(block),
        _ => None,
    }
}

/// Read `<w:type w:val>` from a sectPr node, normalized to the ECMA-376
/// ST_SectionMark values ("continuous" | "nextPage" | "oddPage" | "evenPage" |
/// "nextColumn"). `None` if the element is absent (default = "nextPage").
pub(super) fn read_section_break_type(sect_pr: roxmltree::Node) -> Option<String> {
    sect_pr
        .children()
        .filter(|n| n.is_element() && n.tag_name().name() == "type")
        .find_map(|n| attr_w(n, "val"))
}

/// ECMA-376 §17.6.20 `<w:textDirection w:val>` — read a sectPr's flow direction.
/// Word writes the TRANSITIONAL ST_TextDirection enum (Part 4 §14.11.7):
/// `lrTb`|`tbRl`|`btLr`|`lrTbV`|`tbLrV`|`tbRlV` — NOT the Part 1 §17.18.93
/// Strict set (`tb`|`rl`|`lr`|…). The default "lrTb" (horizontal, left→right /
/// top→bottom) is dropped to `None` so horizontal documents serialize exactly
/// as before (both carriers are `skip_serializing_if = "Option::is_none"`);
/// any other value (most commonly "tbRl" for vertical Japanese) is carried
/// through verbatim so the renderer decides which are vertical (see
/// `isVerticalSection`). A value of neither set is dropped, hence horizontal:
/// the layout rejects one. Single extraction source for BOTH the body-level
/// `SectionProps.text_direction` and the per-terminating-section
/// `SectionBreak.text_direction` (issue #1000).
fn read_text_direction(sect_pr: roxmltree::Node) -> Option<String> {
    child_w(sect_pr, "textDirection")
        .and_then(|n| attr_w(n, "val"))
        .filter(|td| {
            matches!(
                td.as_str(),
                "tbRl"
                    | "btLr"
                    | "lrTbV"
                    | "tbLrV"
                    | "tbRlV"
                    | "tb"
                    | "rl"
                    | "lr"
                    | "tbV"
                    | "rlV"
                    | "lrV"
            )
        })
}

/// ECMA-376 §17.6.12 `<w:pgNumType>` — parse a section's page-numbering settings.
/// Returns `None` when the sectPr has no `<w:pgNumType>` OR the element carries
/// neither `@w:start` nor `@w:fmt` (only chapter attributes, which are out of
/// scope) — a `None` result means "numbering continues; decimal", identical to an
/// absent element, so the renderer's per-page counter is unaffected. `@w:start`
/// is ST_DecimalNumber (signed; Word writes `start="0"`); a non-integer value is
/// dropped. `@w:fmt` is ST_NumberFormat (§17.18.59), carried verbatim for the TS
/// `formatOrdinalNumber` kernel to map.
fn parse_pgnum_type(sect_pr: roxmltree::Node) -> Option<PageNumType> {
    let pg = child_w(sect_pr, "pgNumType")?;
    let start = attr_w(pg, "start").and_then(|s| s.trim().parse::<i64>().ok());
    let fmt = attr_w(pg, "fmt").map(|s| s.trim().to_string());
    if start.is_none() && fmt.is_none() {
        return None;
    }
    Some(PageNumType { start, fmt })
}

/// ECMA-376 §17.6.10 `<w:pgBorders>` — parse the page borders of one sectPr.
/// Returns `None` when the element is absent OR carries no drawable edge (all four
/// edges missing / `nil`), so a document with no page border stays byte-identical.
/// Each edge is a `CT_Border` (§17.18.4). For a page border, `@w:space` is a POINT
/// measure (ST_PointMeasure §17.18.68), NOT twips — read it directly; `@w:sz` is
/// eighths of a point like every other CT_Border width.
fn parse_page_borders(sect_pr: roxmltree::Node) -> Option<PageBorders> {
    let pgb = child_w(sect_pr, "pgBorders")?;
    // §17.18.63 offsetFrom default = "text"; §17.18.62 display default = "allPages";
    // §17.18.64 zOrder default = "front".
    let offset_from = attr_w(pgb, "offsetFrom").unwrap_or_else(|| "text".to_string());
    let display = attr_w(pgb, "display").unwrap_or_else(|| "allPages".to_string());
    let z_order = attr_w(pgb, "zOrder").unwrap_or_else(|| "front".to_string());

    let top = child_w(pgb, "top").and_then(parse_page_border_edge);
    let bottom = child_w(pgb, "bottom").and_then(parse_page_border_edge);
    let left = child_w(pgb, "left").and_then(parse_page_border_edge);
    let right = child_w(pgb, "right").and_then(parse_page_border_edge);
    if top.is_none() && bottom.is_none() && left.is_none() && right.is_none() {
        return None;
    }
    Some(PageBorders {
        offset_from,
        display,
        z_order,
        top,
        bottom,
        left,
        right,
    })
}

/// Parse one edge of `<w:pgBorders>` (a `CT_Border`, §17.18.4). Returns `None` for
/// an edge whose `@w:val` is absent or resolves to "none"/"nil" (no ink). `@w:sz`
/// is eighths of a point (÷ 8 ⇒ pt), matching `parse_border_spec`; `@w:space` is a
/// direct POINT measure for page borders (§17.18.68).
fn parse_page_border_edge(node: roxmltree::Node) -> Option<PageBorderEdge> {
    let style = attr_w(node, "val")?;
    if style == "none" || style == "nil" {
        return None;
    }
    // §17.18.4: sz is eighths of a point; default matches parse_border_spec (0.5pt
    // when absent). space is a plain point count (0–31) for page borders.
    let width = attr_w(node, "sz")
        .and_then(|v| v.trim().parse::<f64>().ok())
        .map(|v| v.max(0.0) / 8.0)
        .unwrap_or(0.5);
    let space = attr_w(node, "space")
        .and_then(|v| v.trim().parse::<f64>().ok())
        .unwrap_or(0.0);
    let color = attr_w(node, "color")
        .filter(|c| c != "auto")
        .map(|c| c.to_lowercase());
    Some(PageBorderEdge {
        style,
        color,
        width,
        space,
    })
}

/// ECMA-376 §17.6.8 `<w:lnNumType>` — parse a section's line numbering. Returns
/// `None` when the element is absent OR `@w:countBy` is missing (the spec: "If
/// this attribute is missing, no line numbering shall be applied to the section").
/// `@w:countBy="0"` is `None` too: only multiples of it are numbered, and no line
/// is a multiple of 0. Word numbers no line then (#3243).
/// `@w:start` defaults to 1; `@w:distance` is twips ⇒ pt; `@w:restart` defaults to
/// "newPage" (§17.18.47).
fn parse_line_numbering(sect_pr: roxmltree::Node) -> Option<LineNumbering> {
    let ln = child_w(sect_pr, "lnNumType")?;
    let count_by = attr_w(ln, "countBy")
        .and_then(|v| v.trim().parse::<i64>().ok())
        .filter(|v| *v != 0)?;
    let start = attr_w(ln, "start")
        .and_then(|v| v.trim().parse::<i64>().ok())
        .unwrap_or(1);
    let distance = attr_w(ln, "distance").map(|v| twips_to_pt(&v));
    let restart = attr_w(ln, "restart").unwrap_or_else(|| "newPage".to_string());
    Some(LineNumbering {
        count_by,
        start,
        distance,
        restart,
    })
}

/// ECMA-376 §17.6.13 `<w:pgSz>` + §17.6.11 `<w:pgMar>` spec defaults for a
/// section's page geometry: US Letter portrait (612×792 pt), 1" margins (72 pt),
/// 0.5" header/footer distance (36 pt). This is the ONE place these defaults
/// live — `section_geom` seeds absent sub-attributes from it, and `parse_section`
/// falls back to it when a sectPr declares neither `<w:pgSz>` nor `<w:pgMar>`, so
/// a SectionBreak's geometry and `Document.section` agree for a fully-inherited
/// section. (Deliberately NOT `SectionGeom::default()`: a derived default is
/// all-zeros, which is a 0×0 page — a footgun, not the spec default.)
fn spec_default_geom() -> SectionGeom {
    SectionGeom {
        page_width: 612.0,
        page_height: 792.0,
        margin_top: 72.0,
        margin_right: 72.0,
        margin_bottom: 72.0,
        margin_left: 72.0,
        header_distance: 36.0,
        footer_distance: 36.0,
    }
}

/// A page width or height of `<w:pgSz>` in points. One that is not positive
/// counts as absent: no page can be laid out on it.
fn page_extent(pg_sz: roxmltree::Node, name: &str) -> Option<f64> {
    attr_w(pg_sz, name)
        .map(|value| twips_to_pt(&value))
        .filter(|extent| *extent > 0.0)
}

/// ECMA-376 §17.6.13 `<w:pgSz>` + §17.6.11 `<w:pgMar>` — extract a section's page
/// geometry from its `<w:sectPr>` into a `SectionGeom`. Returns `None` when the
/// sectPr declares NEITHER `<w:pgSz>` NOR `<w:pgMar>` (a section that inherits both
/// from the body — the renderer then uses the body-level geometry). When either is
/// present, absent sub-attributes fall back to the spec defaults (US Letter portrait,
/// 1" margins, 0.5" header/footer) — the SAME defaults `parse_section` uses so a
/// SectionBreak's geometry and `Document.section` agree for a fully-inherited section.
fn section_geom(sect_pr: roxmltree::Node) -> Option<SectionGeom> {
    let pg_sz = child_w(sect_pr, "pgSz");
    let pg_mar = child_w(sect_pr, "pgMar");
    if pg_sz.is_none() && pg_mar.is_none() {
        return None;
    }
    // Spec defaults (identical to parse_section's fallback).
    let mut geom = spec_default_geom();
    if let Some(pg_sz) = pg_sz {
        if let Some(w) = page_extent(pg_sz, "w") {
            geom.page_width = w;
        }
        if let Some(h) = page_extent(pg_sz, "h") {
            geom.page_height = h;
        }
    }
    if let Some(pg_mar) = pg_mar {
        if let Some(v) = attr_w(pg_mar, "top") {
            geom.margin_top = twips_to_pt(&v);
        }
        if let Some(v) = attr_w(pg_mar, "right") {
            geom.margin_right = twips_to_pt(&v);
        }
        if let Some(v) = attr_w(pg_mar, "bottom") {
            geom.margin_bottom = twips_to_pt(&v);
        }
        if let Some(v) = attr_w(pg_mar, "left") {
            geom.margin_left = twips_to_pt(&v);
        }
        if let Some(v) = attr_w(pg_mar, "header") {
            geom.header_distance = twips_to_pt(&v);
        }
        if let Some(v) = attr_w(pg_mar, "footer") {
            geom.footer_distance = twips_to_pt(&v);
        }
    }
    Some(geom)
}

fn section_page_geometry_wire(sect_pr: roxmltree::Node) -> Option<SectionPageGeometryWire> {
    let page_size = child_w(sect_pr, "pgSz");
    let margins = child_w(sect_pr, "pgMar");
    if page_size.is_none() && margins.is_none() {
        return None;
    }
    Some(SectionPageGeometryWire {
        page_width: page_size.and_then(|node| page_extent(node, "w")),
        page_height: page_size.and_then(|node| page_extent(node, "h")),
        margin_top: margins
            .and_then(|node| attr_w(node, "top"))
            .map(|value| twips_to_pt(&value)),
        margin_right: margins
            .and_then(|node| attr_w(node, "right"))
            .map(|value| twips_to_pt(&value)),
        margin_bottom: margins
            .and_then(|node| attr_w(node, "bottom"))
            .map(|value| twips_to_pt(&value)),
        margin_left: margins
            .and_then(|node| attr_w(node, "left"))
            .map(|value| twips_to_pt(&value)),
        header_distance: margins
            .and_then(|node| attr_w(node, "header"))
            .map(|value| twips_to_pt(&value)),
        footer_distance: margins
            .and_then(|node| attr_w(node, "footer"))
            .map(|value| twips_to_pt(&value)),
    })
}

pub(super) fn section_placement_wire(
    sect_pr: Option<roxmltree::Node>,
    section_id: String,
) -> SectionPlacementWire {
    let Some(sect_pr) = sect_pr else {
        return SectionPlacementWire {
            section_id,
            origin: 0,
            section_bidi: false,
            v_align: None,
            line_numbering: None,
            doc_grid_type: None,
            doc_grid_line_pitch: None,
            doc_grid_char_space: None,
            gutter_pt: None,
            rtl_gutter: None,
            section_flow: None,
            page_borders_authored: None,
            page_borders: None,
            page_geometry: None,
            page_orient: None,
            ending_mark_alone: false,
        };
    };
    SectionPlacementWire {
        section_id,
        origin: source_element(sect_pr).unwrap_or_default(),
        section_bidi: child_w(sect_pr, "bidi").is_some_and(|node| {
            attr_w(node, "val")
                .as_deref()
                .and_then(parse_on_off)
                .unwrap_or(true)
        }),
        v_align: child_w(sect_pr, "vAlign")
            .and_then(|node| attr_w(node, "val"))
            .filter(|value| value != "top"),
        line_numbering: parse_line_numbering(sect_pr),
        doc_grid_type: child_w(sect_pr, "docGrid").and_then(|node| attr_w(node, "type")),
        doc_grid_line_pitch: child_w(sect_pr, "docGrid")
            .and_then(|node| attr_w(node, "linePitch"))
            .map(|value| twips_to_pt(&value)),
        doc_grid_char_space: child_w(sect_pr, "docGrid")
            .and_then(|node| attr_w(node, "charSpace"))
            .and_then(|value| value.parse::<f64>().ok()),
        gutter_pt: child_w(sect_pr, "pgMar")
            .and_then(|node| attr_w(node, "gutter"))
            .map(|value| twips_to_pt(&value)),
        rtl_gutter: child_w(sect_pr, "rtlGutter").map(|node| {
            attr_w(node, "val")
                .as_deref()
                .and_then(parse_on_off)
                .unwrap_or(true)
        }),
        // No Transitional token selects the counter-clockwise frame.
        ending_mark_alone: false,
        section_flow: None,
        page_borders_authored: child_w(sect_pr, "pgBorders").map(|_| true),
        page_borders: parse_page_borders(sect_pr),
        page_geometry: section_page_geometry_wire(sect_pr).map(Box::new),
        page_orient: child_w(sect_pr, "pgSz").map(|node| {
            match attr_w(node, "orient").as_deref() {
                Some("landscape") => "landscape",
                _ => "portrait",
            }
            .to_string()
        }),
    }
}

/// Build a `BodyElement::SectionBreak` for a sectPr that ENDS a section
/// (ECMA-376 §17.6.x). Carries the section's `<w:cols>` (§17.6.4, via
/// `parse_columns` ⇒ `None` for a single column) and its ST_SectionMark kind
/// (§17.18.79), normalized: an absent/unknown `<w:type>` ⇒ "nextPage" (the spec
/// default). `nextColumn` remains distinct because §17.18.77 starts the incoming
/// section in the following physical column on the current page.
pub(super) fn section_break_element(
    sect_pr: roxmltree::Node,
    section_hf: &HashMap<roxmltree::NodeId, ResolvedSectionHf>,
    section_id: String,
) -> BodyElement {
    let kind = match read_section_break_type(sect_pr).as_deref() {
        Some("continuous") => "continuous",
        Some("nextColumn") => "nextColumn",
        Some("oddPage") => "oddPage",
        Some("evenPage") => "evenPage",
        _ => "nextPage",
    }
    .to_string();
    // ECMA-376 §17.10.1 — the resolved (inherited) header/footer set for this
    // ending section + its own titlePg flag, pre-loaded in `parse()`. Empty when
    // unavailable (e.g. the `body_from` test harness has no package to load from).
    let resolved = section_hf.get(&sect_pr.id()).cloned().unwrap_or_default();
    BodyElement::SectionBreak {
        kind,
        columns: parse_columns(sect_pr),
        headers: Box::new(resolved.headers),
        footers: Box::new(resolved.footers),
        title_page: resolved.title_page,
        // ECMA-376 §17.6.13 / §17.6.11 — this ending section's page geometry.
        geom: section_geom(sect_pr).map(Box::new),
        // ECMA-376 §17.6.12 — this ending section's page-numbering restart/format.
        page_num_type: parse_pgnum_type(sect_pr),
        // ECMA-376 §17.6.20 — this ending section's flow direction (issue #1000
        // per-section mixing); lrTb/absent ⇒ None, others verbatim.
        text_direction: read_text_direction(sect_pr),
        section_placement: Box::new(section_placement_wire(Some(sect_pr), section_id)),
        break_line: None,
    }
}

/// Resource limit: every column takes memory in the layout. CT_Columns
/// (§17.6.4) has up to 45 `<w:col>` children, and Word takes up to 45 columns.
const MAX_SECTION_COLUMNS: usize = 45;

/// ECMA-376 §17.6.4 `<w:cols>` (child of `<w:sectPr>`). Returns a `ColumnsSpec`
/// only for genuine multi-column sections; `None` when `<w:cols>` is absent or
/// resolves to a single column (so single-column sections keep the unchanged
/// full-width path).
///
/// Attributes (§17.6.4):
/// - `@w:num` — column count. Default 1.
/// - `@w:space` — inter-column gap for equal-width columns. Default 720 twips
///   (36 pt).
/// - `@w:equalWidth` — when true (the default), all columns share one width and
///   `@w:space`. When false, the `<w:col>` children (§17.6.3) give each column
///   an explicit width + space.
/// - `@w:sep` — draw separator rules between columns.
///
/// Per the spec, `equalWidth` defaults to true; explicit per-column geometry is
/// taken from the `<w:col>` children only when `equalWidth` is false. If
/// `equalWidth` is false but no `<w:col>` children are present we fall back to
/// equal widths (there is nothing else to honor).
fn parse_columns(sp: roxmltree::Node) -> Option<ColumnsSpec> {
    let cols_el = child_w(sp, "cols")?;

    let num = attr_w(cols_el, "num")
        .and_then(|s| s.parse::<usize>().ok())
        .unwrap_or(1)
        .min(MAX_SECTION_COLUMNS);

    // §17.6.4: @w:space default is 720 twips (36 pt).
    let space_pt = attr_w(cols_el, "space")
        .map(|s| twips_to_pt(&s))
        .unwrap_or(36.0);

    // ST_OnOff toggle, default true when the attribute is omitted.
    let equal_width = attr_w(cols_el, "equalWidth")
        .map(|v| !matches!(v.as_str(), "0" | "false" | "off"))
        .unwrap_or(true);

    let sep = attr_w(cols_el, "sep")
        .map(|v| matches!(v.as_str(), "1" | "true" | "on"))
        .unwrap_or(false);

    let col_children: Vec<ColSpec> = children_w(cols_el, "col")
        .into_iter()
        .filter_map(|c| {
            let width_pt = attr_w(c, "w").map(|s| twips_to_pt(&s))?;
            let col_space = attr_w(c, "space").map(|s| twips_to_pt(&s)).unwrap_or(0.0);
            Some(ColSpec {
                width_pt,
                space_pt: col_space,
            })
        })
        .collect();

    let use_explicit = !equal_width && !col_children.is_empty();

    // Effective column count: explicit columns count their entries; otherwise
    // @w:num. A single resulting column is not multi-column → None.
    let count = if use_explicit {
        col_children.len()
    } else {
        num
    };
    if count < 2 {
        return None;
    }

    Some(ColumnsSpec {
        count,
        space_pt,
        equal_width: !use_explicit,
        sep,
        cols: if use_explicit {
            col_children
        } else {
            Vec::new()
        },
    })
}

pub(super) fn parse_section(
    sect_pr: Option<roxmltree::Node>,
    rel_map: &HashMap<String, String>,
) -> (SectionProps, SectionRefs) {
    // Geometry (pgSz/pgMar) defaults live in ONE place — `spec_default_geom`.
    let default_geom = spec_default_geom();
    let default = SectionProps {
        page_width: default_geom.page_width,
        page_height: default_geom.page_height,
        margin_top: default_geom.margin_top,
        margin_right: default_geom.margin_right,
        margin_bottom: default_geom.margin_bottom,
        margin_left: default_geom.margin_left,
        header_distance: default_geom.header_distance,
        footer_distance: default_geom.footer_distance,
        title_page: false,
        even_and_odd_headers: false,
        section_start: None,
        text_direction: None,
        doc_grid_type: None,
        doc_grid_line_pitch: None,
        doc_grid_char_space: None,
        columns: None,
        page_num_type: None,
        page_borders: None,
        line_numbering: None,
        v_align: None,
        section_placement: None,
    };

    let Some(sp) = sect_pr else {
        return (default, SectionRefs::default());
    };

    let mut props = default;
    // ECMA-376 §17.6.13 `<w:pgSz>` + §17.6.11 `<w:pgMar>` — reuse `section_geom`
    // as the single extraction source. When the sectPr declares neither element
    // it returns `None`, so we fall back to the same spec defaults `default` was
    // seeded with (behavior-preserving); when either is present, the extraction
    // is identical to reading the attributes here.
    let geom = section_geom(sp).unwrap_or_else(spec_default_geom);
    props.page_width = geom.page_width;
    props.page_height = geom.page_height;
    props.margin_top = geom.margin_top;
    props.margin_right = geom.margin_right;
    props.margin_bottom = geom.margin_bottom;
    props.margin_left = geom.margin_left;
    props.header_distance = geom.header_distance;
    props.footer_distance = geom.footer_distance;
    // ECMA-376 17.10.6: an explicit false uses the ordinary page header;
    // only a present element with an omitted val defaults to true.
    props.title_page = bool_prop(sp, "titlePg").unwrap_or(false);
    // ECMA-376 §17.6.22 — the body (final) section's start type. Non-final
    // sections carry their start type on their own SectionBreak marker; the
    // paginator needs the final section's here to resolve the boundary INTO it.
    props.section_start = read_section_break_type(sp);

    // ECMA-376 §17.6.20 `<w:textDirection w:val>` — shared extraction (see
    // `read_text_direction`); also carried per-terminating-section on the
    // `SectionBreak` marker (issue #1000 per-section mixing).
    props.text_direction = read_text_direction(sp);

    // ECMA-376 §17.6.5 w:docGrid. When @type=lines|linesAndChars with a
    // linePitch, Word renders each line of text at intervals of linePitch
    // rather than at the font's natural line height. For auto line rule the
    // multiplier applies against linePitch, not the font — which is what
    // makes a 56pt heading with lineRule=auto value=1040 (4.33×) render at
    // ~18pt × 4.33 = 78pt rather than 56pt × 1.25 × 4.33 = 303pt.
    if let Some(dg) = child_w(sp, "docGrid") {
        if let Some(t) = attr_w(dg, "type") {
            props.doc_grid_type = Some(t);
        }
        if let Some(lp) = attr_w(dg, "linePitch") {
            // linePitch is in twentieths of a point (twips), same as other
            // w: unit attributes. twips_to_pt divides by 20.
            props.doc_grid_line_pitch = Some(twips_to_pt(&lp));
        }
        // charSpace is ST_DecimalNumber — a raw SIGNED integer in 1/4096ths of a
        // POINT (NOT twips, NOT an em fraction). The renderer divides by 4096 to
        // obtain the flat-point character-pitch adjustment. For
        // linesAndChars, §17.6.5 applies that pitch to every character;
        // snapToChars has separate grid-unit allocation semantics. Keep the raw
        // value here so the /4096 conversion lives in one place. parse::<f64>
        // tolerates a leading '-' (the common, tightening case).
        if let Some(cs) = attr_w(dg, "charSpace") {
            if let Ok(v) = cs.parse::<f64>() {
                props.doc_grid_char_space = Some(v);
            }
        }
    }

    // ECMA-376 §17.6.4 w:cols — newspaper-style multi-column layout. We only
    // emit a ColumnsSpec for genuine multi-column sections (num >= 2); a single
    // column leaves `columns` None so the renderer keeps its full-width column
    // (unchanged behavior).
    props.columns = parse_columns(sp);

    // ECMA-376 §17.6.12 w:pgNumType — page-numbering restart (@w:start) + format
    // (@w:fmt). `None` when absent (numbering continues; decimal). The renderer
    // resolves the displayed page number per physical page from this.
    props.page_num_type = parse_pgnum_type(sp);

    // ECMA-376 §17.6.10 w:pgBorders — page borders (top/left/bottom/right edges +
    // placement globals). `None` when absent (no page border).
    props.page_borders = parse_page_borders(sp);

    // ECMA-376 §17.6.8 w:lnNumType — line numbering. `None` when absent OR when
    // `@w:countBy` is missing or 0 (no line numbering).
    props.line_numbering = parse_line_numbering(sp);

    // ECMA-376 §17.6.23 w:vAlign — body vertical alignment. Default "top" is
    // dropped to `None` so top-aligned (the common case) stays byte-identical.
    if let Some(va) = child_w(sp, "vAlign").and_then(|n| attr_w(n, "val")) {
        if va != "top" {
            props.v_align = Some(va);
        }
    }

    // Collect header/footer references from THIS sectPr.
    let mut refs = SectionRefs::default();
    merge_section_refs(sp, rel_map, &mut refs);

    (props, refs)
}

/// Merge the `<w:headerReference>` / `<w:footerReference>` entries of one sectPr
/// into `refs`, per ECMA-376 §17.10.1. Each type ("default" | "first" | "even")
/// overwrites any prior value — so calling this over every sectPr in document
/// order accumulates the inheritance (a section that omits a reference of a type
/// keeps the previous section's), and the body (final) section wins for the
/// types it specifies. This is why a header declared only on the FIRST section's
/// sectPr (the common journal-template layout) still applies to the whole
/// document even though the body-level sectPr carries no reference.
pub(super) fn merge_section_refs(
    sp: roxmltree::Node,
    rel_map: &HashMap<String, String>,
    refs: &mut SectionRefs,
) {
    for child in sp.children().filter(|n| n.is_element()) {
        let local = child.tag_name().name();
        if local != "headerReference" && local != "footerReference" {
            continue;
        }
        let kind = attr_w(child, "type").unwrap_or_else(|| "default".to_string());
        let rid = attr_ns(
            &child,
            relationships::TRANSITIONAL,
            relationships::STRICT,
            "id",
        )
        .map(|s| s.to_string());
        let Some(rid) = rid else { continue };
        if !rel_map.contains_key(&rid) {
            continue;
        }
        if local == "headerReference" {
            refs.headers.set(kind, rid);
        } else {
            refs.footers.set(kind, rid);
        }
    }
}

// ===== ECMA-376 §17.6.4 w:cols — multi-column sections =====
#[cfg(test)]
mod column_tests {
    use super::*;
    use crate::xml_util::W_NS;

    /// Parse a `<w:cols .../>` fragment (inside a sectPr) through `parse_columns`.
    fn parse_cols(cols_xml: &str) -> Option<ColumnsSpec> {
        let xml = format!(
            r#"<w:sectPr xmlns:w="{ns}">{cols_xml}</w:sectPr>"#,
            ns = W_NS
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        parse_columns(doc.root_element())
    }

    /// Word takes 1 to 45 columns ([MS-OI29500] on §17.6.4).
    #[test]
    fn a_column_count_past_the_limit_is_the_limit() {
        for (num, count) in [("45", 45), ("46", 45), ("4294967295", 45)] {
            let columns = parse_cols(&format!(r#"<w:cols w:num="{num}"/>"#)).unwrap();
            assert_eq!(columns.count, count);
        }
    }

    #[test]
    fn section_placement_retains_bidi_column_population_direction() {
        let parse = |sect: &str| {
            let xml = format!(r#"<w:sectPr xmlns:w="{ns}">{sect}</w:sectPr>"#, ns = W_NS,);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            section_placement_wire(Some(doc.root_element()), "section:test".to_string())
        };

        assert!(parse(r#"<w:bidi/>"#).section_bidi);
        assert!(!parse(r#"<w:bidi w:val="0"/>"#).section_bidi);
        assert!(!parse(r#"<w:cols w:num="2"/>"#).section_bidi);
    }

    /// Parse a minimal `<w:body>` document through the real body-parse path so we
    /// can assert how `<w:br w:type="column"/>` is hoisted to BodyElements.
    fn body_from(body_inner: &str) -> Vec<BodyElement> {
        let xml = format!(
            r#"<w:document xmlns:w="{ns}"><w:body>{inner}</w:body></w:document>"#,
            ns = W_NS,
            inner = body_inner,
        );
        let doc = XmlDoc::parse(&xml).unwrap();
        let body_node = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let media_map: HashMap<String, String> = HashMap::new();
        let rel_map: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        parse_body_elements(
            body_node,
            &style_map,
            &mut num_map,
            &media_map,
            &ChartMap::default(),
            &rel_map,
            &theme,
            &HashMap::new(),
        )
    }

    #[test]
    fn cols_num2_equal_width_with_space() {
        // sample-10's <w:cols w:num="2" w:space="309"/>: 309 twips = 15.45 pt.
        let c = parse_cols(r#"<w:cols w:num="2" w:space="309"/>"#).expect("num=2 ⇒ multi-column");
        assert_eq!(c.count, 2);
        assert!(
            (c.space_pt - 15.45).abs() < 1e-9,
            "space_pt = {}",
            c.space_pt
        );
        assert!(c.equal_width);
        assert!(!c.sep);
        assert!(c.cols.is_empty());
    }

    #[test]
    fn cols_space_defaults_to_720_twips() {
        // §17.6.4: @w:space default = 720 twips = 36 pt.
        let c = parse_cols(r#"<w:cols w:num="3"/>"#).expect("num=3 ⇒ multi-column");
        assert_eq!(c.count, 3);
        assert!(
            (c.space_pt - 36.0).abs() < 1e-9,
            "space_pt = {}",
            c.space_pt
        );
        assert!(c.equal_width);
    }

    #[test]
    fn cols_num1_or_absent_is_none() {
        // num<=1 ⇒ single column ⇒ None (unchanged full-width behavior).
        assert!(parse_cols(r#"<w:cols w:num="1"/>"#).is_none());
        assert!(parse_cols(r#"<w:cols/>"#).is_none());
        // No <w:cols> at all.
        let xml = format!(r#"<w:sectPr xmlns:w="{ns}"/>"#, ns = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        assert!(parse_columns(doc.root_element()).is_none());
    }

    #[test]
    fn cols_explicit_unequal_widths_used_verbatim() {
        // equalWidth=0 with explicit <w:col> children ⇒ per-column geometry.
        // 4320 twips = 216 pt, 360 twips = 18 pt, 5040 twips = 252 pt.
        let c = parse_cols(
            r#"<w:cols w:num="2" w:equalWidth="0">
                 <w:col w:w="4320" w:space="360"/>
                 <w:col w:w="5040"/>
               </w:cols>"#,
        )
        .expect("explicit cols ⇒ multi-column");
        assert_eq!(c.count, 2);
        assert!(!c.equal_width);
        assert_eq!(c.cols.len(), 2);
        assert!((c.cols[0].width_pt - 216.0).abs() < 1e-9);
        assert!((c.cols[0].space_pt - 18.0).abs() < 1e-9);
        assert!((c.cols[1].width_pt - 252.0).abs() < 1e-9);
        assert!((c.cols[1].space_pt - 0.0).abs() < 1e-9);
    }

    #[test]
    fn cols_count_from_explicit_children_when_num_mismatches() {
        // count follows the number of <w:col> children when explicit.
        let c = parse_cols(
            r#"<w:cols w:num="2" w:equalWidth="false">
                 <w:col w:w="2000"/>
                 <w:col w:w="2000"/>
                 <w:col w:w="2000"/>
               </w:cols>"#,
        )
        .expect("3 explicit cols");
        assert_eq!(c.count, 3);
        assert_eq!(c.cols.len(), 3);
    }

    #[test]
    fn cols_equalwidth_false_but_no_children_falls_back_to_equal() {
        // equalWidth=0 with no <w:col> children ⇒ nothing to honor ⇒ equal.
        let c =
            parse_cols(r#"<w:cols w:num="2" w:equalWidth="0"/>"#).expect("num=2 ⇒ multi-column");
        assert_eq!(c.count, 2);
        assert!(c.equal_width);
        assert!(c.cols.is_empty());
    }

    #[test]
    fn cols_sep_flag_parsed() {
        let c = parse_cols(r#"<w:cols w:num="2" w:sep="1"/>"#).unwrap();
        assert!(c.sep);
        let c = parse_cols(r#"<w:cols w:num="2" w:sep="0"/>"#).unwrap();
        assert!(!c.sep);
    }

    /// `parse_columns` is wired into `parse_section` ⇒ SectionProps.columns.
    #[test]
    fn section_props_carries_columns() {
        let xml = format!(
            r#"<w:sectPr xmlns:w="{ns}"><w:cols w:num="2" w:space="309"/></w:sectPr>"#,
            ns = W_NS
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let rel_map: HashMap<String, String> = HashMap::new();
        let (props, _) = parse_section(Some(doc.root_element()), &rel_map);
        let cols = props.columns.expect("columns surfaced on SectionProps");
        assert_eq!(cols.count, 2);
    }

    /// ECMA-376 §17.6.12 `<w:pgNumType>` — `@w:start` (restart) and `@w:fmt`
    /// (format) surface on SectionProps.page_num_type so the renderer can compute
    /// the displayed page number per section. Absent element / chapter-only
    /// element ⇒ None (numbering continues; decimal).
    #[test]
    fn section_props_carries_pgnum_type() {
        let parse = |sect: &str| {
            let xml = format!(r#"<w:sectPr xmlns:w="{ns}">{sect}</w:sectPr>"#, ns = W_NS);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let rel_map: HashMap<String, String> = HashMap::new();
            parse_section(Some(doc.root_element()), &rel_map).0
        };
        // start only (the common restart case; Word writes start="0" too).
        let p = parse(r#"<w:pgNumType w:start="25"/>"#)
            .page_num_type
            .unwrap();
        assert_eq!(p.start, Some(25));
        assert_eq!(p.fmt, None);
        let p0 = parse(r#"<w:pgNumType w:start="0"/>"#)
            .page_num_type
            .unwrap();
        assert_eq!(p0.start, Some(0));
        // fmt only (numbering continues, but re-formatted).
        let pf = parse(r#"<w:pgNumType w:fmt="lowerRoman"/>"#)
            .page_num_type
            .unwrap();
        assert_eq!(pf.start, None);
        assert_eq!(pf.fmt, Some("lowerRoman".to_string()));
        // both.
        let pb = parse(r#"<w:pgNumType w:start="1" w:fmt="upperRoman"/>"#)
            .page_num_type
            .unwrap();
        assert_eq!(pb.start, Some(1));
        assert_eq!(pb.fmt, Some("upperRoman".to_string()));
        // absent element ⇒ None.
        assert!(parse(r#"<w:cols w:num="2"/>"#).page_num_type.is_none());
        // chapter-only element (start/fmt absent) ⇒ None (out-of-scope attrs).
        assert!(parse(r#"<w:pgNumType w:chapStyle="1" w:chapSep="colon"/>"#)
            .page_num_type
            .is_none());
    }

    /// ECMA-376 §17.6.10 `<w:pgBorders>` — the four edges + placement globals
    /// (offsetFrom / display / zOrder, with their spec defaults) surface on
    /// SectionProps.page_borders. Absent element ⇒ None; an all-`nil`/`none`
    /// pgBorders ⇒ None (no drawable edge).
    #[test]
    fn section_props_carries_page_borders() {
        let parse = |sect: &str| {
            let xml = format!(r#"<w:sectPr xmlns:w="{ns}">{sect}</w:sectPr>"#, ns = W_NS);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let rel_map: HashMap<String, String> = HashMap::new();
            parse_section(Some(doc.root_element()), &rel_map).0
        };
        // Spec example (§17.6.10): dashed box, offsetFrom="page", sz=4 (0.5pt),
        // space=24 (points), color auto ⇒ None.
        let pb = parse(
            r#"<w:pgBorders w:offsetFrom="page">
                 <w:top w:val="dashed" w:sz="4" w:space="24" w:color="auto"/>
                 <w:left w:val="dashed" w:sz="4" w:space="24" w:color="auto"/>
                 <w:bottom w:val="dashed" w:sz="4" w:space="24" w:color="auto"/>
                 <w:right w:val="dashed" w:sz="4" w:space="24" w:color="auto"/>
               </w:pgBorders>"#,
        )
        .page_borders
        .expect("page_borders surfaced");
        assert_eq!(pb.offset_from, "page");
        assert_eq!(pb.display, "allPages"); // §17.18.62 default
        assert_eq!(pb.z_order, "front"); // §17.18.64 default
        let top = pb.top.expect("top edge");
        assert_eq!(top.style, "dashed");
        assert!((top.width - 0.5).abs() < 1e-9); // sz 4 / 8 = 0.5pt
        assert!((top.space - 24.0).abs() < 1e-9); // page-border space is POINTS, not twips
        assert_eq!(top.color, None); // auto ⇒ None
        assert!(pb.left.is_some() && pb.bottom.is_some() && pb.right.is_some());

        // offsetFrom defaults to "text" (§17.18.63) when omitted; explicit color +
        // display + zOrder carried.
        let pb2 = parse(
            r#"<w:pgBorders w:display="firstPage" w:zOrder="back">
                 <w:top w:val="single" w:sz="24" w:space="1" w:color="FF0000"/>
               </w:pgBorders>"#,
        )
        .page_borders
        .expect("page_borders surfaced");
        assert_eq!(pb2.offset_from, "text");
        assert_eq!(pb2.display, "firstPage");
        assert_eq!(pb2.z_order, "back");
        let t2 = pb2.top.expect("top edge");
        assert!((t2.width - 3.0).abs() < 1e-9); // sz 24 / 8 = 3pt
        assert_eq!(t2.color, Some("ff0000".to_string())); // lowercased
        assert!(pb2.bottom.is_none());

        // Absent element ⇒ None.
        assert!(parse(r#"<w:cols w:num="2"/>"#).page_borders.is_none());
        // All edges nil/none ⇒ None (nothing to draw).
        assert!(parse(
            r#"<w:pgBorders><w:top w:val="nil"/><w:bottom w:val="none"/></w:pgBorders>"#
        )
        .page_borders
        .is_none());
    }

    /// ECMA-376 §17.6.8 `<w:lnNumType>` — line numbering surfaces on
    /// SectionProps.line_numbering. `@w:countBy` is REQUIRED (absent ⇒ no line
    /// numbering ⇒ None) and 0 numbers no line either; start defaults to 1,
    /// restart to "newPage", distance is twips ⇒ pt.
    #[test]
    fn section_props_carries_line_numbering() {
        let parse = |sect: &str| {
            let xml = format!(r#"<w:sectPr xmlns:w="{ns}">{sect}</w:sectPr>"#, ns = W_NS);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let rel_map: HashMap<String, String> = HashMap::new();
            parse_section(Some(doc.root_element()), &rel_map).0
        };
        // Minimal: countBy only ⇒ start=1, restart=newPage, distance=None.
        let ln = parse(r#"<w:lnNumType w:countBy="1"/>"#)
            .line_numbering
            .expect("line_numbering surfaced");
        assert_eq!(ln.count_by, 1);
        assert_eq!(ln.start, 1); // §17.6.8 default
        assert_eq!(ln.restart, "newPage"); // §17.18.47 default
        assert_eq!(ln.distance, None);

        // Full: countBy=5, start=3, distance=720 twips (36pt), restart=continuous.
        let ln2 = parse(
            r#"<w:lnNumType w:countBy="5" w:start="3" w:distance="720" w:restart="continuous"/>"#,
        )
        .line_numbering
        .expect("line_numbering surfaced");
        assert_eq!(ln2.count_by, 5);
        assert_eq!(ln2.start, 3);
        assert_eq!(ln2.restart, "continuous");
        assert!((ln2.distance.unwrap() - 36.0).abs() < 1e-9);

        // Absent element ⇒ None.
        assert!(parse(r#"<w:cols w:num="2"/>"#).line_numbering.is_none());
        // countBy missing (spec: no line numbering) ⇒ None.
        assert!(parse(r#"<w:lnNumType w:start="1"/>"#)
            .line_numbering
            .is_none());
        // countBy=0 ⇒ None, whatever stands beside it, in both section records.
        for rest in [
            "",
            r#" w:restart="newSection""#,
            r#" w:start="3" w:distance="720" w:restart="continuous""#,
        ] {
            let ln = format!(r#"<w:lnNumType w:countBy="0"{rest}/>"#);
            assert!(parse(&ln).line_numbering.is_none(), "{ln}");
            let xml = format!(r#"<w:sectPr xmlns:w="{W_NS}">{ln}</w:sectPr>"#);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let wire = section_placement_wire(Some(doc.root_element()), "section:0".into());
            assert!(wire.line_numbering.is_none(), "{ln}");
        }
    }

    /// ECMA-376 §17.6.23 `<w:vAlign w:val>` — body vertical alignment surfaces on
    /// SectionProps.v_align. The default "top" is dropped to None (byte-identical
    /// top-aligned rendering); center/both/bottom are carried verbatim.
    #[test]
    fn section_props_carries_v_align() {
        let parse = |sect: &str| {
            let xml = format!(r#"<w:sectPr xmlns:w="{ns}">{sect}</w:sectPr>"#, ns = W_NS);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let rel_map: HashMap<String, String> = HashMap::new();
            parse_section(Some(doc.root_element()), &rel_map).0
        };
        assert_eq!(
            parse(r#"<w:vAlign w:val="center"/>"#).v_align,
            Some("center".to_string())
        );
        assert_eq!(
            parse(r#"<w:vAlign w:val="bottom"/>"#).v_align,
            Some("bottom".to_string())
        );
        assert_eq!(
            parse(r#"<w:vAlign w:val="both"/>"#).v_align,
            Some("both".to_string())
        );
        // Default "top" ⇒ None (unchanged rendering).
        assert_eq!(parse(r#"<w:vAlign w:val="top"/>"#).v_align, None);
        // Absent ⇒ None.
        assert_eq!(parse(r#"<w:cols w:num="2"/>"#).v_align, None);
    }

    /// ECMA-376 §17.6.22 — the body (final) section's `<w:type>` start type is
    /// surfaced on SectionProps so the paginator can resolve the boundary INTO the
    /// final section (a "continuous" body section must not page-break). Absent ⇒
    /// None (the renderer defaults to the spec's "nextPage").
    #[test]
    fn section_props_carries_section_start() {
        let parse = |sect: &str| {
            let xml = format!(r#"<w:sectPr xmlns:w="{ns}">{sect}</w:sectPr>"#, ns = W_NS);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let rel_map: HashMap<String, String> = HashMap::new();
            parse_section(Some(doc.root_element()), &rel_map).0
        };
        assert_eq!(
            parse(r#"<w:type w:val="continuous"/><w:cols w:num="2"/>"#).section_start,
            Some("continuous".to_string())
        );
        // Absent <w:type> ⇒ None (paginator falls back to "nextPage").
        assert_eq!(parse(r#"<w:cols w:num="2"/>"#).section_start, None);
    }

    /// ECMA-376 §17.6.20 `<w:textDirection w:val>` (TRANSITIONAL ST_TextDirection,
    /// Part 4 §14.11.7 — the enum Word writes) is surfaced on SectionProps so the
    /// renderer can rotate the page for vertical Japanese. The default "lrTb" is
    /// dropped to None so horizontal documents keep byte-identical rendering; any
    /// other value (most commonly "tbRl") is carried through verbatim.
    #[test]
    fn section_props_carries_text_direction() {
        let parse = |sect: &str| {
            let xml = format!(r#"<w:sectPr xmlns:w="{ns}">{sect}</w:sectPr>"#, ns = W_NS);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let rel_map: HashMap<String, String> = HashMap::new();
            parse_section(Some(doc.root_element()), &rel_map).0
        };
        // sample-26's vertical newspaper: tbRl carried through verbatim.
        assert_eq!(
            parse(r#"<w:textDirection w:val="tbRl"/>"#).text_direction,
            Some("tbRl".to_string())
        );
        // Other transitional values (§14.11.7) are carried verbatim too — the
        // renderer, not the parser, decides which flow vertically.
        assert_eq!(
            parse(r#"<w:textDirection w:val="tbLrV"/>"#).text_direction,
            Some("tbLrV".to_string())
        );
        assert_eq!(
            parse(r#"<w:textDirection w:val="btLr"/>"#).text_direction,
            Some("btLr".to_string())
        );
        // The default horizontal value is dropped so lrTb documents don't emit
        // the field (byte-identical serialization to the pre-vertical parser).
        assert_eq!(
            parse(r#"<w:textDirection w:val="lrTb"/>"#).text_direction,
            None
        );
        // Absent <w:textDirection> ⇒ None (horizontal).
        assert_eq!(parse(r#"<w:cols w:num="2"/>"#).text_direction, None);
    }

    /// ECMA-376 §17.10.1 — header/footer references inherit across sections.
    /// `merge_section_refs` accumulates per type with later sectPrs overriding,
    /// so a reference declared only on the FIRST section's sectPr survives even
    /// when a later (body) sectPr carries none. This is sample-12's running
    /// "Journal of …" header, declared on section 0 but not on the body sectPr.
    #[test]
    fn header_refs_inherit_from_an_earlier_section() {
        let xml = r#"<w:root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <w:first><w:sectPr><w:headerReference w:type="default" r:id="rH"/><w:footerReference w:type="default" r:id="rF"/></w:sectPr></w:first>
              <w:bodylevel><w:sectPr><w:cols w:num="2"/></w:sectPr></w:bodylevel>
            </w:root>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let rel_map: HashMap<String, String> = [
            ("rH".to_string(), "header1.xml".to_string()),
            ("rF".to_string(), "footer1.xml".to_string()),
        ]
        .into_iter()
        .collect();
        let mut refs = SectionRefs::default();
        for sp in doc
            .root_element()
            .descendants()
            .filter(|n| n.is_element() && n.tag_name().name() == "sectPr")
        {
            merge_section_refs(sp, &rel_map, &mut refs);
        }
        // The first section's default header/footer survive the body sectPr that
        // declares none.
        assert_eq!(refs.headers.get("default").map(String::as_str), Some("rH"));
        assert_eq!(refs.footers.get("default").map(String::as_str), Some("rF"));
    }

    /// ECMA-376 §17.6.5 `<w:docGrid w:charSpace>` surfaces on SectionProps as a
    /// raw signed integer (1/4096ths of an em), threaded into the renderer's
    /// character-grid cell width.
    #[test]
    fn section_props_carries_doc_grid_char_space() {
        let parse = |grid: &str| {
            let xml = format!(r#"<w:sectPr xmlns:w="{ns}">{grid}</w:sectPr>"#, ns = W_NS);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let rel_map: HashMap<String, String> = HashMap::new();
            parse_section(Some(doc.root_element()), &rel_map).0
        };

        // Negative charSpace (the common, tightening case) — sample-10's value.
        let p =
            parse(r#"<w:docGrid w:type="linesAndChars" w:charSpace="-1161" w:linePitch="280"/>"#);
        assert_eq!(p.doc_grid_char_space, Some(-1161.0));
        assert_eq!(p.doc_grid_type.as_deref(), Some("linesAndChars"));
        assert_eq!(p.doc_grid_line_pitch, Some(14.0)); // 280 twips / 20

        // Positive charSpace (loosening) is preserved as-is.
        let p = parse(r#"<w:docGrid w:type="snapToChars" w:charSpace="200"/>"#);
        assert_eq!(p.doc_grid_char_space, Some(200.0));

        // Absent attribute ⇒ None (renderer leaves EA glyphs at natural advance).
        let p = parse(r#"<w:docGrid w:type="lines" w:linePitch="360"/>"#);
        assert_eq!(p.doc_grid_char_space, None);

        // No docGrid element at all ⇒ None.
        let p = parse(r#"<w:pgSz w:w="11906" w:h="16838"/>"#);
        assert_eq!(p.doc_grid_char_space, None);
    }

    /// ECMA-376 §17.3.1.20 `<w:br w:type="column"/>` is hoisted to a body-level
    /// BodyElement::ColumnBreak (mirroring page breaks), so the paginator can act
    /// on it without inspecting runs mid-paragraph.
    #[test]
    fn column_break_only_paragraph_becomes_body_column_break() {
        let body = body_from(r#"<w:p><w:r><w:br w:type="column"/></w:r></w:p>"#);
        // The break, then the paragraph mark's empty line at the top of the
        // next column (WORD_COLUMN_BREAK_MARK_NEXT_COLUMN).
        assert_eq!(body.len(), 2);
        assert!(matches!(body[0], BodyElement::ColumnBreak { .. }));
        assert!(matches!(&body[1], BodyElement::Paragraph(p) if p.runs.is_empty()));
    }

    #[test]
    fn page_break_before_column_break_paragraph_turns_the_page_first() {
        let body = body_from(
            r#"<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:br w:type="column"/></w:r></w:p>"#,
        );
        // The paragraph's own idempotent transition, not a hard page break: at
        // an empty page start it adds no page.
        assert_eq!(body.len(), 3);
        assert!(matches!(
            body[0],
            BodyElement::PageBreak {
                page_break_before: Some(true),
                ..
            }
        ));
        assert!(matches!(body[1], BodyElement::ColumnBreak { .. }));
        assert!(
            matches!(&body[2], BodyElement::Paragraph(p) if p.runs.is_empty() && !p.page_break_before)
        );
    }

    #[test]
    fn break_only_mark_keeps_a_field_end_begun_in_an_earlier_paragraph() {
        for hint in ["", r#"<w:r><w:lastRenderedPageBreak/></w:r>"#] {
            let body = body_from(&format!(
                r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF target </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>result</w:t></w:r></w:p><w:p>{hint}<w:r><w:br w:type="column"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#
            ));
            let BodyElement::Paragraph(first) = &body[0] else {
                panic!("expected the field paragraph first, got {body:?}");
            };
            let BodyElement::Paragraph(mark) = body.last().expect("mark paragraph") else {
                panic!("expected the mark paragraph last, got {body:?}");
            };
            let start = first
                .complex_field_boundaries
                .iter()
                .find(|boundary| boundary.boundary == "start")
                .expect("field start in the first paragraph");
            let end = mark
                .complex_field_boundaries
                .iter()
                .find(|boundary| boundary.boundary == "end")
                .unwrap_or_else(|| panic!("field end kept on the mark ({hint:?}): {mark:?}"));
            assert_eq!(end.occurrence_id, start.occurrence_id, "{hint}");
            assert_eq!(end.run_index, 0, "{hint}");
        }
    }

    #[test]
    fn column_break_paragraph_mark_survives_rendered_page_hints_and_keeps_indices() {
        for xml in [
            r#"<w:p><w:r><w:lastRenderedPageBreak/><w:br w:type="column"/></w:r></w:p>"#,
            r#"<w:p><w:r><w:br w:type="column"/></w:r><w:r><w:lastRenderedPageBreak/></w:r></w:p>"#,
            r#"<w:p><w:commentRangeStart w:id="0"/><w:r><w:br w:type="column"/></w:r><w:commentRangeEnd w:id="0"/></w:p>"#,
        ] {
            let body = body_from(xml);
            assert!(matches!(body[0], BodyElement::ColumnBreak { .. }), "{xml}");
            let BodyElement::Paragraph(mark) = &body[1] else {
                panic!("mark paragraph expected for {xml}");
            };
            assert!(mark.runs.is_empty(), "{xml}");
            assert!(
                mark.comment_marks
                    .iter()
                    .all(|entry| entry.run_index as usize <= mark.runs.len()),
                "{xml}"
            );
            assert!(mark.run_revisions.len() <= mark.runs.len(), "{xml}");
        }
    }

    /// A complex field whose cached result is only the column break leaves no
    /// run-relative fact pointing past the empty mark.
    #[test]
    fn column_break_field_result_collapses_onto_the_mark() {
        let body = body_from(
            r#"<w:p><w:commentRangeStart w:id="1"/><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF target </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:br w:type="column"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:commentRangeEnd w:id="1"/></w:p>"#,
        );
        let BodyElement::Paragraph(mark) = body.last().expect("mark paragraph") else {
            panic!("expected the mark paragraph last, got {body:?}");
        };
        assert!(mark.runs.is_empty());
        assert!(mark.run_revisions.is_empty());
        // Both result boundaries survive, collapsed onto the empty mark.
        let kinds: Vec<_> = mark
            .complex_field_boundaries
            .iter()
            .map(|boundary| (boundary.boundary.as_str(), boundary.run_index))
            .collect();
        assert_eq!(kinds, [("start", 0), ("end", 0)]);
        assert!(mark
            .comment_marks
            .iter()
            .all(|comment| comment.run_index as usize <= mark.runs.len()));
        assert!(matches!(
            body[body.len() - 2],
            BodyElement::ColumnBreak { .. }
        ));
    }

    #[test]
    fn terminal_column_break_moves_the_mark_to_the_next_column() {
        let body = body_from(
            r#"<w:p><w:r><w:t>before</w:t></w:r><w:r><w:br w:type="column"/></w:r></w:p>"#,
        );
        assert_eq!(body.len(), 3);
        assert!(matches!(&body[0], BodyElement::Paragraph(p) if !p.runs.is_empty()));
        assert!(matches!(body[1], BodyElement::ColumnBreak { .. }));
        assert!(matches!(&body[2], BodyElement::Paragraph(p) if p.runs.is_empty()));
    }

    #[test]
    fn mid_paragraph_column_break_splits_into_para_columnbreak_para() {
        let body = body_from(
            r#"<w:p>
                 <w:r><w:t>before</w:t></w:r>
                 <w:r><w:br w:type="column"/></w:r>
                 <w:r><w:t>after</w:t></w:r>
               </w:p>"#,
        );
        // Para("before"), ColumnBreak, Para("after").
        assert_eq!(body.len(), 3);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(body[1], BodyElement::ColumnBreak { .. }));
        assert!(matches!(body[2], BodyElement::Paragraph(_)));
    }

    #[test]
    fn mixed_page_and_column_breaks_keep_their_kinds() {
        let body = body_from(
            r#"<w:p>
                 <w:r><w:t>a</w:t></w:r>
                 <w:r><w:br w:type="page"/></w:r>
                 <w:r><w:t>b</w:t></w:r>
                 <w:r><w:br w:type="column"/></w:r>
                 <w:r><w:t>c</w:t></w:r>
               </w:p>"#,
        );
        // Para(a), PageBreak, Para(b), ColumnBreak, Para(c).
        assert_eq!(body.len(), 5);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(
            body[1],
            BodyElement::PageBreak {
                same_paragraph_as_previous: Some(true),
                ..
            }
        ));
        let wire = serde_json::to_value(&body[1]).expect("page break serializes");
        assert_eq!(wire["sameParagraphAsPrevious"], true);
        assert!(wire.get("same_paragraph_as_previous").is_none());
        assert!(matches!(body[2], BodyElement::Paragraph(_)));
        assert!(matches!(body[3], BodyElement::ColumnBreak { .. }));
        assert!(matches!(body[4], BodyElement::Paragraph(_)));
    }

    /// ECMA-376 §17.3.1.20 — a `<w:br w:type="page"/>` that is the FIRST run of a
    /// paragraph (before any visible content) means "this paragraph begins on a new
    /// page". The leading empty chunk (nothing precedes the break) must NOT swallow
    /// the break: the body must be PageBreak, Para("annex"), so the paragraph is
    /// pushed to the next page. Regression from private/sample-28 p.15, where an
    /// "Annex 4" heading that starts with a page break — followed by a page-anchored
    /// floating table — was drawn on the SAME page as the preceding list, letting the
    /// list text overprint the table.
    #[test]
    fn leading_page_break_in_paragraph_still_advances_page() {
        let body = body_from(
            r#"<w:p><w:r><w:t>before</w:t></w:r></w:p>
               <w:p>
                 <w:r><w:br w:type="page"/></w:r>
                 <w:r><w:t>annex</w:t></w:r>
               </w:p>"#,
        );
        // Para(before), PageBreak, Para(annex).
        assert_eq!(body.len(), 3);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(
            body[1],
            BodyElement::PageBreak {
                same_paragraph_as_previous: None,
                ..
            }
        ));
        assert!(matches!(body[2], BodyElement::Paragraph(_)));
    }

    /// ECMA-376 §17.3.1.20 — a hard page break at the END of a paragraph still
    /// advances the following paragraph. sample-33 has a visible anchored shape
    /// followed by `<w:br w:type="page"/>`; the trailing empty chunk must be
    /// dropped without dropping the break itself.
    #[test]
    fn trailing_page_break_after_visible_run_still_advances_page() {
        let body = body_from(
            r#"<w:p>
                 <w:r><w:t>shape-anchor</w:t></w:r>
                 <w:r><w:br w:type="page"/></w:r>
               </w:p>
               <w:p><w:r><w:t>after</w:t></w:r></w:p>"#,
        );
        // Para(shape-anchor), PageBreak, Para(after).
        assert_eq!(body.len(), 3);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(
            body[1],
            BodyElement::PageBreak {
                same_paragraph_as_previous: Some(true),
                ..
            }
        ));
        assert!(matches!(body[2], BodyElement::Paragraph(_)));
    }

    /// What is drawn beside a page or column break (§17.3.3.1) stays, also
    /// where no letter stands with it, and blank runs alone still do not make
    /// a paragraph.
    #[test]
    fn a_chunk_beside_a_break_stays_where_something_is_drawn_in_it() {
        const MATH: &str = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#;
        const DRAWING: &str = r#"<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="900000" cy="400000"/><wp:docPr id="1" name="c"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="missing"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;
        let run = |properties: &str, content: &str| {
            format!("<w:r><w:rPr>{properties}</w:rPr>{content}</w:r>")
        };
        let ptab = |leader: &str| {
            run(
                "",
                &format!(
                    r#"<w:ptab w:alignment="right" w:relativeTo="margin" w:leader="{leader}"/>"#
                ),
            )
        };
        let underline = r#"<w:u w:val="single"/>"#;
        let leader = r#"<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="4000"/></w:tabs>"#;
        let cases = [
            ("inline equation", "", MATH.to_string(), true),
            (
                "display equation",
                "",
                format!(
                    r#"<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">{MATH}</m:oMathPara>"#
                ),
                true,
            ),
            ("chart without its part", "", DRAWING.to_string(), true),
            ("underlined tab", "", run(underline, "<w:tab/>"), true),
            (
                "underlined no-break space",
                "",
                run(underline, "<w:t>\u{a0}</w:t>"),
                true,
            ),
            ("tab with a leader", leader, run("", "<w:tab/>"), true),
            ("absolute tab with a leader", "", ptab("dot"), true),
            (
                "ruby on a space",
                "",
                run(
                    "",
                    r#"<w:ruby><w:rubyPr><w:hps w:val="10"/></w:rubyPr><w:rt><w:r><w:t>r</w:t></w:r></w:rt><w:rubyBase><w:r><w:t xml:space="preserve"> </w:t></w:r></w:rubyBase></w:ruby>"#,
                ),
                true,
            ),
            ("tab", "", run("", "<w:tab/>"), false),
            ("absolute tab", "", ptab("none"), false),
            (
                "space",
                "",
                run(underline, r#"<w:t xml:space="preserve"> </w:t>"#),
                false,
            ),
            ("line break", "", run("", "<w:br/>"), false),
        ];
        for (name, properties, content, stays) in cases {
            for kind in ["page", "column"] {
                let hard_break = format!(r#"<w:r><w:br w:type="{kind}"/></w:r>"#);
                let shape = |inner: String| -> String {
                    body_from(&format!("<w:p><w:pPr>{properties}</w:pPr>{inner}</w:p>"))
                        .iter()
                        .map(|element| match element {
                            BodyElement::Paragraph(paragraph) if paragraph.runs.is_empty() => '-',
                            BodyElement::Paragraph(_) => 'P',
                            _ => '|',
                        })
                        .collect()
                };
                let text = "<w:r><w:t>text</w:t></w:r>";
                let before = shape(format!("{content}{hard_break}{text}"));
                assert_eq!(
                    before,
                    if stays { "P|P" } else { "|P" },
                    "{name} before a {kind} break"
                );
                let after = shape(format!("{text}{hard_break}{content}"));
                assert_eq!(
                    after,
                    if stays { "P|P" } else { "P|" },
                    "{name} after a {kind} break"
                );
            }
        }
    }

    /// A plain leading column break preserves its own font for the depth
    /// of the outgoing column and keeps the following text in its own piece.
    #[test]
    fn leading_column_break_in_paragraph_emits_column_break() {
        let body = body_from(
            r#"<w:p>
                 <w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:pPr>
                 <w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:br w:type="column"/></w:r>
                 <w:r><w:t>next-col</w:t></w:r>
               </w:p>"#,
        );
        assert_eq!(body.len(), 2);
        assert!(
            matches!(&body[0], BodyElement::ColumnBreak { leading_line: Some(line) }
            if line.runs.is_empty() && line.default_font_size == Some(20.0))
        );
        assert!(matches!(&body[1], BodyElement::Paragraph(paragraph)
            if paragraph.default_font_size == Some(10.0)));
    }

    /// A leading `<w:lastRenderedPageBreak/>` (Word's ignored layout hint, not a hard
    /// break) must still be stripped WITHOUT injecting a body-level break — only a
    /// hard `<w:br w:type="page"/>` advances the page. Guards the leading-break fix
    /// against re-honoring the hint (package AGENTS.md: never mix honoring/ignoring
    /// `<w:lastRenderedPageBreak/>`).
    #[test]
    fn leading_rendered_page_break_hint_does_not_advance_page() {
        let body = body_from(
            r#"<w:p><w:r><w:t>before</w:t></w:r></w:p>
               <w:p>
                 <w:r><w:lastRenderedPageBreak/><w:t>heading</w:t></w:r>
               </w:p>"#,
        );
        // Para(before), Para(heading) — the rendered-page hint is dropped, no break.
        assert_eq!(body.len(), 2);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(body[1], BodyElement::Paragraph(_)));
    }

    /// ECMA-376 §17.5.2 — a "Cover Pages" building block (sdt with
    /// `<w:docPartObj>/<w:docPartGallery w:val="Cover Pages"/>`) occupies its own
    /// page in Word: the following content starts on the next page. The parser
    /// unwraps the sdt (its content flows inline) AND emits a `PageBreak` after
    /// the cover's LAST content child so the paginator reproduces the page-fill.
    /// Without this a "continuous" body section after the cover (sample-5) flows
    /// up onto the cover page.
    #[test]
    fn cover_pages_building_block_emits_pagebreak_after_its_content() {
        let body = body_from(
            r#"<w:sdt>
                 <w:sdtPr>
                   <w:docPartObj>
                     <w:docPartGallery w:val="Cover Pages"/>
                     <w:docPartUnique/>
                   </w:docPartObj>
                 </w:sdtPr>
                 <w:sdtContent>
                   <w:p><w:r><w:t>cover-1</w:t></w:r></w:p>
                   <w:p><w:r><w:t>cover-2</w:t></w:r></w:p>
                 </w:sdtContent>
               </w:sdt>
               <w:p><w:r><w:t>body</w:t></w:r></w:p>"#,
        );
        // Para(cover-1), Para(cover-2), PageBreak, Para(body) — the break lands
        // AFTER the cover's last child, not between the two cover paragraphs.
        assert_eq!(body.len(), 4);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(body[1], BodyElement::Paragraph(_)));
        assert!(matches!(body[2], BodyElement::PageBreak { .. }));
        assert_eq!(
            serde_json::to_value(&body[2]).unwrap()["origin"],
            "coverPageSynthetic"
        );
        assert!(matches!(body[3], BodyElement::Paragraph(_)));
    }

    /// A non-cover sdt (no docPartObj, or a different gallery) is still unwrapped
    /// transparently but must NOT inject a page break — only the "Cover Pages"
    /// gallery gets the standalone-page treatment.
    #[test]
    fn non_cover_sdt_is_unwrapped_without_pagebreak() {
        let body = body_from(
            r#"<w:sdt>
                 <w:sdtPr>
                   <w:docPartObj>
                     <w:docPartGallery w:val="Quick Parts"/>
                   </w:docPartObj>
                 </w:sdtPr>
                 <w:sdtContent>
                   <w:p><w:r><w:t>inside</w:t></w:r></w:p>
                 </w:sdtContent>
               </w:sdt>
               <w:p><w:r><w:t>after</w:t></w:r></w:p>"#,
        );
        // Para(inside), Para(after) — no synthetic break.
        assert_eq!(body.len(), 2);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(body[1], BodyElement::Paragraph(_)));
    }

    /// The synthetic cover break must NOT add a second page advance when the cover
    /// is already followed by a hard `<w:br w:type="page"/>`: that would leave a
    /// spurious blank page (the renderer pushes both pages unconditionally). The
    /// cover stands alone via the explicit break; the synthetic one is dropped.
    #[test]
    fn cover_followed_by_hard_pagebreak_does_not_double_break() {
        let body = body_from(
            r#"<w:sdt>
                 <w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr>
                 <w:sdtContent><w:p><w:r><w:t>cover</w:t></w:r></w:p></w:sdtContent>
               </w:sdt>
               <w:p><w:r><w:br w:type="page"/></w:r></w:p>
               <w:p><w:r><w:t>body</w:t></w:r></w:p>"#,
        );
        // Para(cover), PageBreak (the explicit one only), Para(body) — exactly ONE
        // page break, not two.
        assert_eq!(body.len(), 3);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(body[1], BodyElement::PageBreak { .. }));
        assert_eq!(
            serde_json::to_value(&body[1]).unwrap()["origin"],
            "authored"
        );
        assert!(matches!(body[2], BodyElement::Paragraph(_)));
    }

    /// A hard page break authored as the cover building block's LAST child also
    /// makes the following body start on a new page. The synthetic cover break
    /// must therefore be removed just as it is when the hard-break paragraph is
    /// the next sibling outside the building block.
    #[test]
    fn cover_ending_in_hard_pagebreak_does_not_double_break() {
        let body = body_from(
            r#"<w:sdt>
                 <w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr>
                 <w:sdtContent>
                   <w:p><w:r><w:t>cover</w:t></w:r></w:p>
                   <w:p><w:r><w:br w:type="page"/></w:r></w:p>
                 </w:sdtContent>
               </w:sdt>
               <w:p><w:r><w:t>body</w:t></w:r></w:p>"#,
        );
        // Para(cover), PageBreak (the authored one only), Para(body).
        assert_eq!(body.len(), 3);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(body[1], BodyElement::PageBreak { .. }));
        assert!(matches!(body[2], BodyElement::Paragraph(_)));
    }

    /// Likewise when the cover is immediately followed by a section boundary: the
    /// section break advances the page, so the synthetic cover break is dropped to
    /// avoid a blank page between the cover and the next section.
    #[test]
    fn cover_followed_by_section_break_does_not_double_break() {
        let body = body_from(
            r#"<w:sdt>
                 <w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr>
                 <w:sdtContent><w:p><w:r><w:t>cover</w:t></w:r></w:p></w:sdtContent>
               </w:sdt>
               <w:sectPr><w:type w:val="nextPage"/></w:sectPr>
               <w:p><w:r><w:t>body</w:t></w:r></w:p>"#,
        );
        // Para(cover), SectionBreak (the loose sectPr), Para(body) — no synthetic
        // page break between the cover and the section boundary.
        assert_eq!(body.len(), 3);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(body[1], BodyElement::SectionBreak { .. }));
        assert!(matches!(body[2], BodyElement::Paragraph(_)));
    }

    /// When the cover's LAST content child is a lone column break, the standalone
    /// page break is still required (the fall-through `match` reaches the
    /// `cover_break_after` push). Unlike a hard page break, a column break alone
    /// does not guarantee that the following body starts on a new physical page.
    #[test]
    fn cover_ending_in_lone_break_still_emits_standalone_pagebreak() {
        let body = body_from(
            r#"<w:sdt>
                 <w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr>
                 <w:sdtContent>
                   <w:p><w:r><w:t>cover</w:t></w:r></w:p>
                   <w:p><w:r><w:br w:type="column"/></w:r></w:p>
                 </w:sdtContent>
               </w:sdt>
               <w:p><w:r><w:t>body</w:t></w:r></w:p>"#,
        );
        // Para(cover), ColumnBreak, the column-break paragraph's mark line,
        // PageBreak (synthetic, kept), Para(body).
        assert_eq!(body.len(), 5);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        assert!(matches!(body[1], BodyElement::ColumnBreak { .. }));
        assert!(matches!(&body[2], BodyElement::Paragraph(p) if p.runs.is_empty()));
        assert!(matches!(body[3], BodyElement::PageBreak { .. }));
        assert!(matches!(body[4], BodyElement::Paragraph(_)));
    }

    /// ECMA-376 §17.6.x — a `<w:sectPr>` carried in a paragraph's `pPr` defines
    /// the section that ENDS at that paragraph. It must emit a
    /// `BodyElement::SectionBreak` carrying (a) that section's `<w:cols>`
    /// (§17.6.4) and (b) its ST_SectionMark kind — NOT a column-less PageBreak.
    /// This is the per-section-columns fix: previously the columns were dropped
    /// here and every section inherited the body-level section's columns.
    #[test]
    fn ppr_section_break_emits_sectionbreak_with_columns_and_kind() {
        let body = body_from(
            r#"<w:p>
                 <w:pPr>
                   <w:sectPr>
                     <w:type w:val="continuous"/>
                     <w:cols w:num="3" w:space="425"/>
                   </w:sectPr>
                 </w:pPr>
                 <w:r><w:t>sec1 last para</w:t></w:r>
               </w:p>"#,
        );
        // Para("sec1 last para"), SectionBreak { kind: "continuous", cols(3) }.
        assert_eq!(body.len(), 2);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        match &body[1] {
            BodyElement::SectionBreak { kind, columns, .. } => {
                assert_eq!(kind, "continuous");
                let c = columns.as_ref().expect("num=3 ⇒ multi-column");
                assert_eq!(c.count, 3);
            }
            other => panic!("expected SectionBreak, got {other:?}"),
        }
    }

    /// ECMA-376 §17.6.17 `sectPr` in a paragraph's properties terminates the
    /// section at that paragraph. A paragraph containing only a hard page break
    /// is normally collapsed to `BodyElement::PageBreak`, but that normalization
    /// must not discard the paragraph-owned section properties. When the section
    /// mark itself is page-advancing (the absent `w:type` defaults to nextPage),
    /// retain the single section boundary rather than emitting two page advances.
    #[test]
    fn lone_page_break_paragraph_preserves_its_page_advancing_section_mark() {
        let body = body_from(
            r#"<w:p>
                 <w:pPr>
                   <w:sectPr>
                     <w:pgSz w:w="11906" w:h="16838"/>
                     <w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"
                              w:header="708" w:footer="708"/>
                   </w:sectPr>
                 </w:pPr>
                 <w:r><w:br w:type="page"/></w:r>
               </w:p>"#,
        );

        assert_eq!(
            body.len(),
            1,
            "the redundant hard break must not add a page"
        );
        match &body[0] {
            BodyElement::SectionBreak { kind, geom, .. } => {
                assert_eq!(kind, "nextPage");
                let geometry = geom.as_ref().expect("authored page geometry");
                assert_eq!(geometry.margin_top, 36.0);
                assert_eq!(geometry.margin_left, 36.0);
            }
            other => panic!("expected the paragraph-owned SectionBreak, got {other:?}"),
        }
    }

    /// The streamed main body (the only path that gives break lines and the
    /// successor fact), with the namespaces the cases use declared on the
    /// document element.
    fn streamed_body(body_inner: &str) -> Vec<BodyElement> {
        use std::io::Write;
        use zip::write::SimpleFileOptions;
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:x" mc:Ignorable="w14 x"><w:body>{body_inner}</w:body></w:document>"#
        );
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut writer);
            writer
                .start_file("word/document.xml", SimpleFileOptions::default())
                .unwrap();
            writer.write_all(xml.as_bytes()).unwrap();
            writer.finish().unwrap();
        }
        parse_from_bytes_streamed_with_limits(&bytes, None, None, "test")
            .unwrap()
            .body
    }

    /// word-page-break-line-occupancy: a paragraph holding only a page break
    /// gives the break the line it shares with its shown mark.
    #[test]
    fn lone_page_break_carries_the_line_of_its_shown_mark() {
        let line_of = |element: &BodyElement| match element {
            BodyElement::PageBreak { break_line, .. }
            | BodyElement::SectionBreak { break_line, .. } => break_line.clone(),
            _ => None,
        };
        let body = streamed_body(
            r#"<w:p><w:pPr><w:spacing w:before="120" w:after="140" w:line="480" w:lineRule="auto"/>
                 <w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="000000"/></w:pBdr>
                 <w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/><w:keepNext/>
                 <w:rPr><w:sz w:val="40"/></w:rPr></w:pPr>
                 <w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:br w:type="page"/></w:r></w:p>"#,
        );
        assert_eq!(body.len(), 1);
        let line = line_of(&body[0]).expect("break line");
        assert!(line.runs.is_empty() && line.bookmarks.is_empty());
        assert_eq!((line.space_before, line.space_after), (0.0, 0.0));
        assert!(line.borders.is_none() && line.shading.is_none() && !line.keep_next);
        let spacing = line.line_spacing.as_ref().expect("line spacing");
        assert_eq!((spacing.value, spacing.rule.as_str()), (1.0, "auto"));
        // The mark's run properties size the line, not the break run.
        assert_eq!(line.default_font_size, Some(20.0));

        for mark in [
            "<w:vanish/>",
            r#"<w:del w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"/>"#,
        ] {
            let body = streamed_body(&format!(
                r#"<w:p><w:pPr><w:rPr>{mark}</w:rPr></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>"#
            ));
            assert!(
                body.iter().all(|element| line_of(element).is_none()),
                "{mark}"
            );
        }
        let body = streamed_body(r#"<w:p><w:r><w:br w:type="page"/><w:t>after</w:t></w:r></w:p>"#);
        assert!(body.iter().all(|element| line_of(element).is_none()));

        // A break or mark under any revision keeps the earlier path; the
        // elements stay those of main (the break is still emitted).
        let revision = r#"w:id="9" w:author="a" w:date="2026-01-01T00:00:00Z""#;
        for tag in ["del", "ins", "moveFrom", "moveTo"] {
            let body = streamed_body(&format!(
                r#"<w:p><w:{tag} {revision}><w:r><w:br w:type="page"/></w:r></w:{tag}></w:p>"#
            ));
            assert!(
                body.iter().all(|element| line_of(element).is_none()),
                "{tag}"
            );
        }
        for mark in ["ins", "moveTo", "moveFrom"] {
            let body = streamed_body(&format!(
                r#"<w:p><w:pPr><w:rPr><w:{mark} {revision}/></w:rPr></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>"#
            ));
            assert!(
                body.iter().all(|element| line_of(element).is_none()),
                "{mark}"
            );
        }
        for xml in [
            format!(
                r#"<w:p><w:pPr><w:rPr><w:rPrChange {revision}><w:rPr/></w:rPrChange></w:rPr></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>"#
            ),
            format!(
                r#"<w:p><w:r><w:rPr><w:rPrChange {revision}><w:rPr/></w:rPrChange></w:rPr><w:br w:type="page"/></w:r></w:p>"#
            ),
            format!(
                r#"<w:p><w:pPr><w:pPrChange {revision}><w:pPr/></w:pPrChange></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>"#
            ),
            // Revision ranges, custom XML revision ranges and a range that
            // only ends here, a container around the break, an unknown
            // element: outside the measured content.
            format!(
                r#"<w:p><w:customXmlInsRangeStart {revision}/><w:r><w:br w:type="page"/></w:r><w:customXmlInsRangeEnd w:id="9"/></w:p>"#
            ),
            r#"<w:p><w:r><w:br w:type="page"/></w:r><w:customXmlDelRangeEnd w:id="9"/></w:p>"#.to_string(),
            r#"<w:p><w:r><w:br w:type="page"/></w:r><w:moveFromRangeEnd w:id="9"/></w:p>"#.to_string(),
            r#"<w:p><w:r><w:br w:type="page"/></w:r><w:moveToRangeEnd w:id="9"/></w:p>"#.to_string(),
            r#"<w:p><w:hyperlink w:anchor="a"><w:r><w:br w:type="page"/></w:r></w:hyperlink></w:p>"#.to_string(),
            r#"<w:p><w:r><w:br w:type="page"/></w:r><w:unknownMark/></w:p>"#.to_string(),
            // Bookmarks, comment ranges and proofing marks are unmeasured
            // in a break paragraph (#2505 r10 measured them only before it).
            r#"<w:p><w:bookmarkStart w:id="0" w:name="b"/><w:r><w:br w:type="page"/></w:r><w:bookmarkEnd w:id="0"/></w:p>"#.to_string(),
            r#"<w:p><w:proofErr w:type="spellStart"/><w:r><w:br w:type="page"/></w:r></w:p>"#.to_string(),
            r#"<w:p><w:commentRangeStart w:id="0"/><w:r><w:br w:type="page"/></w:r><w:commentRangeEnd w:id="0"/></w:p>"#.to_string(),
            r#"<w:p><w:r><w:rPr><x:unknown/></w:rPr><w:br w:type="page"/></w:r></w:p>"#.to_string(),
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/><w:ins w:id="9" w:author="a"/></w:numPr></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>"#.to_string(),
        ] {
            let body = streamed_body(&xml);
            assert!(
                body.iter().all(|element| line_of(element).is_none()),
                "{xml}"
            );
        }
        // The measured content keeps its line: properties and hints.
        let body = streamed_body(
            r#"<w:p><w:pPr><w:pStyle w:val="Normal"/><w:spacing w:after="0"/><w:rPr><w:rFonts w:ascii="A"/><w:sz w:val="20"/><w:lang w:val="en-US"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:lastRenderedPageBreak/><w:br w:type="page"/></w:r></w:p>"#,
        );
        assert!(body.iter().any(|element| line_of(element).is_some()));

        // A break that is a field result keeps the earlier path, whatever
        // the field state at the paragraph start.
        let body = streamed_body(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> QUOTE "x" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
        );
        assert!(body
            .iter()
            .any(|element| matches!(element, BodyElement::PageBreak { .. })));
        assert!(body.iter().all(|element| line_of(element).is_none()));

        // pageBreakBefore travels with the line, so layout applies both or
        // neither; no transition of its own.
        let body = streamed_body(
            r#"<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>"#,
        );
        assert_eq!(body.len(), 1);
        assert!(line_of(&body[0]).expect("break line").page_break_before);

        // Word's layout cache does not make the paragraph hold more than the
        // break.
        let body = streamed_body(
            r#"<w:p w14:paraId="1A2B3C4D"><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr><w:r><w:lastRenderedPageBreak/><w:br w:type="page"/></w:r></w:p>"#,
        );
        assert_eq!(body.len(), 1);
        let line = line_of(&body[0]).expect("break line");
        // Only what measures the line is kept.
        assert!(line.paragraph_id.is_none() && line.tab_stops.is_empty());

        // A section start that stands for the break carries its line.
        let body = streamed_body(
            r#"<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>"#,
        );
        assert_eq!(body.len(), 1);
        assert!(matches!(body[0], BodyElement::SectionBreak { .. }));
        assert!(line_of(&body[0]).is_some());
    }

    #[test]
    fn preserved_spaces_measure_the_mark_without_retaining_a_body_paragraph() {
        let spaces = r#"<w:t xml:space="preserve">    </w:t>"#;
        let br = r#"<w:br w:type="page"/>"#;
        let next = "<w:p><w:r><w:t>NEXT</w:t></w:r></w:p>";
        for props in [
            r#"<w:spacing w:line="430" w:lineRule="auto"/>"#,
            r#"<w:spacing w:before="240"/>"#,
            r#"<w:rPr><w:sz w:val="48"/></w:rPr>"#,
            r#"<w:ind w:left="271" w:right="10156"/>"#,
        ] {
            let body = streamed_body(&format!(
                r#"<w:p><w:pPr>{props}</w:pPr><w:r><w:rPr><w:sz w:val="48"/></w:rPr>{spaces}{br}</w:r></w:p>{next}"#
            ));
            assert!(
                matches!(body.as_slice(), [
                BodyElement::PageBreak { break_line: Some(line), .. },
                BodyElement::Paragraph(p)
            ] if line.runs.is_empty() && p.measured_text),
                "{props}"
            );
        }
        let section = r#"<w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr>"#;
        let cover = r#"<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:t>COVER</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
        for prefix in ["", spaces] {
            let body = streamed_body(&format!(
                "<w:p>{section}<w:r>{prefix}{br}</w:r></w:p>{next}"
            ));
            assert!(
                matches!(&body[body.len()-2..], [BodyElement::SectionBreak { .. }, BodyElement::Paragraph(p)] if p.measured_text)
            );
            if prefix.is_empty() {
                assert_eq!(body.len(), 2);
            } else {
                assert_eq!(body.len(), 3);
                assert!(matches!(
                    body[0],
                    BodyElement::PageBreak {
                        break_line: Some(_),
                        ..
                    }
                ));
            }
            let body = streamed_body(&format!("{cover}<w:p><w:r>{prefix}{br}</w:r></w:p>{next}"));
            assert!(matches!(
                body.as_slice(),
                [
                    BodyElement::Paragraph(_),
                    BodyElement::PageBreak {
                        origin: Some(PageBreakOrigin::Authored),
                        break_line: Some(_),
                        ..
                    },
                    BodyElement::Paragraph(_)
                ]
            ));
        }
        for prefix in [
            "<w:r><w:t>    </w:t></w:r>",
            r#"<w:r><w:t xml:space="preserve"/></w:r>"#,
            r#"<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">    </w:t></w:r>"#,
            r#"<w:del w:id="1" w:author="a"><w:r><w:delText xml:space="preserve">    </w:delText></w:r></w:del>"#,
            r#"<w:r><w:t xml:space="preserve">&#32;</w:t></w:r>"#,
            r#"<w:r><w:t xml:space="preserve"><![CDATA[ ]]></w:t></w:r>"#,
            r#"<w:r><w:t xml:space="preserve"> </w:t></w:r>"#,
            r#"<w:r><w:t xml:space="preserve">　</w:t></w:r>"#,
            "<w:r><w:tab/></w:r>",
        ] {
            let body = streamed_body(&format!("<w:p>{prefix}<w:r>{br}</w:r></w:p>{next}"));
            assert!(
                matches!(
                    body.as_slice(),
                    [
                        BodyElement::PageBreak {
                            break_line: None,
                            ..
                        },
                        BodyElement::Paragraph(_)
                    ]
                ),
                "{prefix}"
            );
        }
    }

    #[test]
    fn body_paragraphs_record_whether_they_are_measured_text() {
        const BREAK: &str = r#"<w:p><w:r><w:br w:type="page"/></w:r></w:p>"#;
        let measured = |xml: &str| -> Vec<bool> {
            streamed_body(xml)
                .iter()
                .filter_map(|element| match element {
                    BodyElement::Paragraph(paragraph) => Some(paragraph.measured_text),
                    _ => None,
                })
                .collect()
        };
        for xml in [
            r#"<w:p><w:r><w:t>plain</w:t></w:r></w:p>"#,
            r#"<w:p/>"#,
            r#"<w:p><w:pPr><w:keepNext/><w:rPr><w:sz w:val="20"/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:lastRenderedPageBreak/><w:t>a</w:t><w:t>b</w:t></w:r></w:p>"#,
        ] {
            assert_eq!(measured(&format!("{BREAK}{xml}")), [true], "{xml}");
            // Only the block after a break paragraph carries the fact.
            assert_eq!(measured(xml), [false], "{xml}");
        }
        // A cached complex result, a field without a result, simple fields,
        // a tab, a note reference, a symbol, ruby, a hyperlink, a revision,
        // an extension element in run properties, a bookmark.
        for xml in [
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> QUOTE "q" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>q</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>a</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> QUOTE "q" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
            r#"<w:p><w:fldSimple w:instr=" QUOTE &quot;q&quot; "><w:r><w:t>q</w:t></w:r></w:fldSimple></w:p>"#,
            r#"<w:p><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r></w:p>"#,
            r#"<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>a</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#,
            r#"<w:p><w:r><w:sym w:font="Symbol" w:char="F020"/></w:r></w:p>"#,
            r#"<w:p><w:r><w:ruby><w:rt><w:r><w:t>r</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>b</w:t></w:r></w:rubyBase></w:ruby></w:r></w:p>"#,
            r#"<w:p><w:hyperlink w:anchor="a"><w:r><w:t>a</w:t></w:r></w:hyperlink></w:p>"#,
            r#"<w:p><w:ins w:id="9" w:author="a"><w:r><w:t>a</w:t></w:r></w:ins></w:p>"#,
            r#"<w:p><w:r><w:rPr><w14:ligatures w14:val="standard"/></w:rPr><w:t>a</w:t></w:r></w:p>"#,
            r#"<w:p><w:bookmarkStart w:id="1" w:name="b"/><w:r><w:t>a</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#,
        ] {
            assert_eq!(measured(&format!("{BREAK}{xml}")), [false], "{xml}");
        }
        // A field result that spans the break: the paragraph after it is
        // inside the field.
        assert_eq!(
            measured(&format!(
                r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> QUOTE "q" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>a</w:t></w:r></w:p>
                   {BREAK}
                   <w:p><w:r><w:t>middle</w:t></w:r></w:p>
                   <w:p><w:r><w:t>b</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#
            )),
            [false, false, false]
        );
    }

    #[test]
    fn lone_page_break_before_continuous_section_retains_both_transitions() {
        let body = body_from(
            r#"<w:p>
                 <w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr>
                 <w:r><w:br w:type="page"/></w:r>
               </w:p>"#,
        );

        assert_eq!(body.len(), 2);
        assert!(matches!(body[0], BodyElement::PageBreak { .. }));
        assert!(matches!(
            &body[1],
            BodyElement::SectionBreak { kind, .. } if kind == "continuous"
        ));
    }

    #[test]
    fn section_break_preserves_next_column_start_type() {
        let body = body_from(
            r#"<w:p><w:pPr><w:sectPr><w:type w:val="nextColumn"/></w:sectPr></w:pPr></w:p>"#,
        );
        match body
            .iter()
            .find(|element| matches!(element, BodyElement::SectionBreak { .. }))
            .expect("section break")
        {
            BodyElement::SectionBreak { kind, .. } => assert_eq!(kind, "nextColumn"),
            other => panic!("expected SectionBreak, got {other:?}"),
        }
    }

    #[test]
    fn non_final_section_break_emits_private_flow_placement_wire() {
        let body = body_from(
            r#"<w:p>
                 <w:pPr><w:sectPr>
                   <w:type w:val="continuous"/>
                   <w:vAlign w:val="center"/>
                   <w:lnNumType w:countBy="2" w:start="7" w:distance="240" w:restart="newSection"/>
                 </w:sectPr></w:pPr>
                 <w:r><w:t>section one</w:t></w:r>
               </w:p>"#,
        );
        let wire = serde_json::to_value(&body[1]).expect("section break serializes");
        assert_eq!(wire["__sectionPlacement"]["sectionId"], "section:0");
        assert_eq!(wire["__sectionPlacement"]["vAlign"], "center");
        assert_eq!(wire["__sectionPlacement"]["lineNumbering"]["countBy"], 2);
        assert_eq!(wire["__sectionPlacement"]["lineNumbering"]["start"], 7);
        assert_eq!(
            wire["__sectionPlacement"]["lineNumbering"]["distance"],
            12.0
        );
        assert_eq!(
            wire["__sectionPlacement"]["lineNumbering"]["restart"],
            "newSection"
        );
    }

    #[test]
    fn section_rtl_gutter_retains_explicit_off() {
        let body =
            body_from(r#"<w:p><w:pPr><w:sectPr><w:rtlGutter w:val="0"/></w:sectPr></w:pPr></w:p>"#);
        let wire = serde_json::to_value(&body[1]).expect("section break serializes");
        assert_eq!(wire["__sectionPlacement"]["rtlGutter"], false);
    }

    /// ECMA-376 §17.6.13 `pgSz/@orient` reaches layout as the sheet orientation
    /// that two-page imposition needs; an authored pgSz without it is the
    /// ST_PageOrientation default (`portrait`), and no pgSz emits nothing.
    #[test]
    fn section_placement_carries_page_orientation() {
        let orient = |sect_pr: &str| {
            let body = body_from(&format!(
                r#"<w:p><w:pPr><w:sectPr>{sect_pr}</w:sectPr></w:pPr></w:p>"#
            ));
            serde_json::to_value(&body[1]).expect("section break serializes")["__sectionPlacement"]
                ["pageOrient"]
                .clone()
        };
        assert_eq!(
            orient(r#"<w:pgSz w:w="10080" w:h="12240" w:orient="landscape"/>"#),
            "landscape"
        );
        assert_eq!(orient(r#"<w:pgSz w:w="15840" w:h="12240"/>"#), "portrait");
        assert!(orient(r#"<w:pgMar w:gutter="360"/>"#).is_null());
    }

    /// ECMA-376 §17.6.13 `<w:pgSz>` / §17.6.11 `<w:pgMar>` — a mid-body section
    /// break carries its ENDING section's page geometry on `geom`. The final
    /// (body-level) section's geometry stays on `Document.section` (unchanged);
    /// this closes the hole where mid-body sections dropped pgSz/pgMar entirely,
    /// so an earlier landscape section had no page size at all (rendered at the
    /// body width). Values are twips → pt (twips_to_pt divides by 20): 15840 twips
    /// = 792 pt (11"), 12240 twips = 612 pt (8.5"), 1440 twips = 72 pt (1").
    #[test]
    fn section_break_carries_page_geometry() {
        // A landscape first section (w=15840, h=12240) ended by a nextPage break,
        // followed by a portrait body section. Parsed through parse_body_elements
        // (via `body_from`) so the pPr-nested sectPr becomes a SectionBreak marker.
        let body = body_from(
            r#"
            <w:p>
              <w:pPr>
                <w:sectPr>
                  <w:pgSz w:w="15840" w:h="12240"/>
                  <w:pgMar w:top="1701" w:right="1080" w:bottom="1985" w:left="1080" w:header="851" w:footer="992"/>
                  <w:type w:val="nextPage"/>
                </w:sectPr>
              </w:pPr>
            </w:p>
            <w:p><w:r><w:t>body</w:t></w:r></w:p>
            "#,
        );
        let sb = body
            .iter()
            .find_map(|e| match e {
                BodyElement::SectionBreak { geom, .. } => Some(geom.clone()),
                _ => None,
            })
            .expect("a SectionBreak marker");
        let g = sb.expect("SectionBreak carries page geometry");
        assert_eq!(g.page_width, 792.0);
        assert_eq!(g.page_height, 612.0);
        // Non-default pgMar values (twips ÷ 20) so a dropped attribute would be
        // caught — 1440/720 would collapse onto the spec defaults (72/36) and
        // silently pass.
        assert_eq!(g.margin_top, 85.05);
        assert_eq!(g.margin_right, 54.0);
        assert_eq!(g.margin_bottom, 99.25);
        assert_eq!(g.margin_left, 54.0);
        assert_eq!(g.header_distance, 42.55);
        assert_eq!(g.footer_distance, 49.6);
    }

    /// ECMA-376 §17.6.13 — a sectPr with `<w:pgSz>` but NO `<w:pgMar>` still
    /// carries `geom` (page size present ⇒ Some), and the absent pgMar
    /// sub-attributes resolve to the SPEC defaults (72/72/72/72 margins, 36/36
    /// header/footer) — NOT zeros. This pins the contract a later per-section
    /// geometry task depends on: a partially-declared section inherits the spec
    /// defaults, not an all-zeros box.
    #[test]
    fn section_break_pgsz_only_uses_spec_default_margins() {
        let body = body_from(
            r#"
            <w:p>
              <w:pPr>
                <w:sectPr>
                  <w:pgSz w:w="12240" w:h="15840"/>
                  <w:type w:val="nextPage"/>
                </w:sectPr>
              </w:pPr>
            </w:p>
            <w:p><w:r><w:t>body</w:t></w:r></w:p>
            "#,
        );
        let sb = body
            .iter()
            .find_map(|e| match e {
                BodyElement::SectionBreak { geom, .. } => Some(geom.clone()),
                _ => None,
            })
            .expect("a SectionBreak marker");
        let g = sb.expect("pgSz present ⇒ geom is Some");
        assert_eq!(g.page_width, 612.0);
        assert_eq!(g.page_height, 792.0);
        // pgMar absent ⇒ spec defaults, not zeros.
        assert_eq!(g.margin_top, 72.0);
        assert_eq!(g.margin_right, 72.0);
        assert_eq!(g.margin_bottom, 72.0);
        assert_eq!(g.margin_left, 72.0);
        assert_eq!(g.header_distance, 36.0);
        assert_eq!(g.footer_distance, 36.0);
    }

    /// ECMA-376 §17.6.20 `<w:textDirection w:val>` — a mid-body section break
    /// carries its ENDING section's text direction on `text_direction`, exactly
    /// like `columns`/`page_num_type` (issue #1000 per-section mixing: a
    /// vertical non-final section beside a horizontal final section). Same
    /// TRANSITIONAL ST_TextDirection handling as the body-level SectionProps
    /// parse: the default "lrTb" (and an absent element) collapse to `None`;
    /// any other token is carried verbatim so the renderer decides which flow
    /// vertically.
    #[test]
    fn section_break_carries_text_direction() {
        // Extract the SectionBreak's text_direction from a body whose FIRST
        // section ends with `sect_pr_xml` inside a pPr-owned sectPr.
        let td_of = |sect_pr_xml: &str| -> Option<String> {
            let body = body_from(&format!(
                r#"
                <w:p>
                  <w:pPr>
                    <w:sectPr>
                      <w:type w:val="nextPage"/>
                      {sect_pr_xml}
                    </w:sectPr>
                  </w:pPr>
                </w:p>
                <w:p><w:r><w:t>body</w:t></w:r></w:p>
                "#,
            ));
            body.iter()
                .find_map(|e| match e {
                    BodyElement::SectionBreak { text_direction, .. } => {
                        Some(text_direction.clone())
                    }
                    _ => None,
                })
                .expect("a SectionBreak marker")
        };
        // Vertical tokens are carried verbatim (§17.6.20 / Part 4 §14.11.7).
        assert_eq!(
            td_of(r#"<w:textDirection w:val="tbRl"/>"#).as_deref(),
            Some("tbRl"),
        );
        assert_eq!(
            td_of(r#"<w:textDirection w:val="btLr"/>"#).as_deref(),
            Some("btLr"),
        );
        // The default "lrTb" collapses to None (horizontal serialization
        // unchanged), as does an absent <w:textDirection>.
        assert_eq!(td_of(r#"<w:textDirection w:val="lrTb"/>"#), None);
        assert_eq!(td_of(""), None);

        // A LOOSE mid-body sectPr (not pPr-owned) carries it too.
        let body = body_from(
            r#"
            <w:p><w:r><w:t>sec1</w:t></w:r></w:p>
            <w:sectPr><w:type w:val="nextPage"/><w:textDirection w:val="tbRl"/></w:sectPr>
            <w:p><w:r><w:t>body</w:t></w:r></w:p>
            "#,
        );
        let td = body
            .iter()
            .find_map(|e| match e {
                BodyElement::SectionBreak { text_direction, .. } => Some(text_direction.clone()),
                _ => None,
            })
            .expect("a SectionBreak marker");
        assert_eq!(td.as_deref(), Some("tbRl"));
    }

    /// ECMA-376 §17.6.11 — `w:top` / `w:bottom` are ST_SignedTwipsMeasure and MAY
    /// be negative (a header/footer that overlaps the body text region). The sign
    /// must be preserved: `w:top="-1440"` ⇒ `margin_top == -72.0`.
    #[test]
    fn section_break_negative_top_margin_keeps_sign() {
        let body = body_from(
            r#"
            <w:p>
              <w:pPr>
                <w:sectPr>
                  <w:pgMar w:top="-1440" w:right="1080" w:bottom="1440" w:left="1080" w:header="720" w:footer="720"/>
                  <w:type w:val="nextPage"/>
                </w:sectPr>
              </w:pPr>
            </w:p>
            <w:p><w:r><w:t>body</w:t></w:r></w:p>
            "#,
        );
        let sb = body
            .iter()
            .find_map(|e| match e {
                BodyElement::SectionBreak { geom, .. } => Some(geom.clone()),
                _ => None,
            })
            .expect("a SectionBreak marker");
        let g = sb.expect("pgMar present ⇒ geom is Some");
        assert_eq!(g.margin_top, -72.0, "negative signed top margin keeps sign");
    }

    /// A single-column ending section (`<w:cols>` with no `@w:num` ⇒ §17.6.4
    /// default of 1 column) carries `columns: None`, and the default break type
    /// (absent `<w:type>`) normalizes to "nextPage". This is exactly sample-5's
    /// section 1 → only the FINAL (body-level) section is 2-column.
    #[test]
    fn single_column_section_break_has_none_columns_and_nextpage_kind() {
        let body = body_from(
            r#"<w:p>
                 <w:pPr><w:sectPr><w:cols w:space="425"/></w:sectPr></w:pPr>
                 <w:r><w:t>a</w:t></w:r>
               </w:p>
               <w:p><w:r><w:t>final section content</w:t></w:r></w:p>
               <w:sectPr><w:cols w:num="2" w:space="425"/></w:sectPr>"#,
        );
        // Para(a), SectionBreak { kind: nextPage, cols None }, Para(final).
        // The body-level (2-col) sectPr is the FINAL section, surfaced on
        // Document.section — NOT emitted as a body element here.
        assert_eq!(body.len(), 3);
        assert!(matches!(body[0], BodyElement::Paragraph(_)));
        match &body[1] {
            BodyElement::SectionBreak {
                kind,
                columns,
                geom,
                ..
            } => {
                assert_eq!(kind, "nextPage");
                assert!(columns.is_none(), "single-column ⇒ None");
                assert!(geom.is_none(), "sectPr without pgSz/pgMar carries no geom");
            }
            other => panic!("expected SectionBreak, got {other:?}"),
        }
        assert!(matches!(body[2], BodyElement::Paragraph(_)));
    }

    /// A loose mid-body `<w:sectPr>` (not nested in a pPr) is also a section
    /// boundary and emits a `SectionBreak` carrying its columns + kind.
    #[test]
    fn loose_mid_body_sectpr_emits_sectionbreak() {
        let body = body_from(
            r#"<w:p><w:r><w:t>a</w:t></w:r></w:p>
               <w:sectPr><w:type w:val="oddPage"/><w:cols w:space="425"/></w:sectPr>
               <w:p><w:r><w:t>b</w:t></w:r></w:p>
               <w:sectPr><w:cols w:num="2"/></w:sectPr>"#,
        );
        // Para(a), SectionBreak{ oddPage, None }, Para(b); final body-level
        // sectPr skipped.
        assert_eq!(body.len(), 3);
        match &body[1] {
            BodyElement::SectionBreak { kind, columns, .. } => {
                assert_eq!(kind, "oddPage");
                assert!(columns.is_none());
            }
            other => panic!("expected SectionBreak, got {other:?}"),
        }
    }

    /// ECMA-376 §17.10.1 — per-section header/footer references resolve with
    /// INHERITANCE preserved: a section that omits a reference of a given type
    /// keeps the previous section's, but a section that DECLARES its own value
    /// overwrites only that type (and must not leak into the earlier section's
    /// snapshot). `<w:titlePg>` is NOT inherited — each snapshot carries its own
    /// sectPr's flag. This is the model that lets sample-13's title section keep
    /// its `first` footer (the DOI line) while a later masthead section declares a
    /// different `first` footer.
    #[test]
    fn resolve_section_refs_preserves_per_section_inheritance() {
        // Section 0: first=footerA, default=footerD, titlePg.
        // Section 1: first=footerB only (default inherits footerD; no titlePg).
        let xml = format!(
            r#"<w:document xmlns:w="{w}" xmlns:r="{r}"><w:body>
                 <w:p><w:pPr><w:sectPr>
                   <w:footerReference w:type="first" r:id="ridA"/>
                   <w:footerReference w:type="default" r:id="ridD"/>
                   <w:titlePg/>
                 </w:sectPr></w:pPr></w:p>
                 <w:p><w:r><w:t>body</w:t></w:r></w:p>
                 <w:sectPr>
                   <w:footerReference w:type="first" r:id="ridB"/>
                 </w:sectPr>
               </w:body></w:document>"#,
            w = W_NS,
            r = R_NS,
        );
        let doc = XmlDoc::parse(&xml).unwrap();
        let body_node = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let rel_map: HashMap<String, String> = [
            ("ridA".to_string(), "footerA.xml".to_string()),
            ("ridB".to_string(), "footerB.xml".to_string()),
            ("ridD".to_string(), "footerD.xml".to_string()),
        ]
        .into_iter()
        .collect();

        let snaps = resolve_section_refs(body_node, &rel_map);
        assert_eq!(snaps.len(), 2, "two sections");

        // Section 0 snapshot: first=footerA, default=footerD, titlePg=true.
        let (_id0, refs0, tp0) = &snaps[0];
        assert!(tp0, "section 0 declares <w:titlePg>");
        assert_eq!(refs0.footers.get("first").map(String::as_str), Some("ridA"));
        assert_eq!(
            refs0.footers.get("default").map(String::as_str),
            Some("ridD")
        );

        // Section 1 (body-level) snapshot: first OVERWRITTEN to footerB; default
        // INHERITED from section 0 (footerD); titlePg NOT inherited (false).
        let (_id1, refs1, tp1) = &snaps[1];
        assert!(!tp1, "section 1 has no <w:titlePg> — not inherited");
        assert_eq!(
            refs1.footers.get("first").map(String::as_str),
            Some("ridB"),
            "section 1's own first reference wins"
        );
        assert_eq!(
            refs1.footers.get("default").map(String::as_str),
            Some("ridD"),
            "section 1 inherits section 0's default footer (§17.10.1)"
        );

        // Inheritance must not retroactively mutate section 0's snapshot.
        assert_eq!(
            refs0.footers.get("first").map(String::as_str),
            Some("ridA"),
            "section 0 keeps its own first footer (snapshot is independent)"
        );
    }
}
