//! Content of a paragraph: runs, hyperlinks, fields, comment marks and
//! containers.
use super::*;

/// §17.16.22 hyperlink target threaded to the runs inside the link:
/// `href` is the resolved external URL, `anchor` the §17.16.23 bookmark.
#[derive(Clone)]
pub(super) struct HyperlinkTarget {
    pub(super) href: Option<String>,
    pub(super) anchor: Option<String>,
}

// Threads the immutable parse context (style/media/rel maps, theme) plus the
// running output buffer and revision state through the paragraph walk; grouping
// these into a context struct would only relocate the same fields.
#[allow(clippy::too_many_arguments)]
pub(super) fn parse_para_content(
    node: roxmltree::Node,
    base_run: &RunFmt,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    runs: &mut Vec<DocRun>,
    run_revisions: &mut Vec<Option<RunRevision>>,
    complex_field_boundaries: &mut Vec<ComplexFieldBoundaryWire>,
    comment_marks: &mut Vec<crate::types::DocxCommentMark>,
    // Where the runs were authored, in a story that names its sources.
    origins: &mut Option<Vec<RunOrigin>>,
    revision: Option<&RunRevision>,
    // The enclosing §17.16.22 hyperlink, when this content is inside one.
    link: Option<&HyperlinkTarget>,
    // Complex-field state threaded across paragraphs. A field is delimited by
    // its fldChar begin/end (§17.16.18), NOT by paragraph boundaries — a TOC
    // field's result spans one paragraph per entry. The caller owns this so the
    // stack survives from one paragraph to the next.
    field: &mut FieldState,
    depth: DepthGuard,
    // The nesting of links, revisions and smart tags inside one paragraph, which
    // has a limit of its own as math does: it says nothing about containers.
    inline_depth: DepthGuard,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) {
    for child in element_children_flat(node) {
        let before = origins.as_ref().map(|origins| {
            let text = match runs.last() {
                Some(DocRun::Text(text)) => text.text.len(),
                _ => 0,
            };
            (origins.len(), runs.len(), text)
        });
        match child.tag_name().name() {
            "r" if is_w_ns(child.tag_name().namespace()) => {
                let preserve_comment_boundary = comment_marks
                    .last()
                    .is_some_and(|mark| mark.run_index as usize == runs.len());
                let first = runs.len();
                handle_run_in_para(
                    child,
                    base_run,
                    style_map,
                    num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    runs,
                    comment_marks,
                    complex_field_boundaries,
                    field,
                    link,
                    preserve_comment_boundary,
                    revision,
                    depth,
                    diagnostics,
                );
                if style_map.referenced {
                    crate::style_references::mark_character_style(child, &mut runs[first..]);
                }
            }
            // `word-line-break-outside-run` in the renderer compatibility
            // inventory: a line break without its run (§17.3.3.1). An omitted
            // type is textWrapping.
            "br" if is_w_ns(child.tag_name().namespace())
                && matches!(
                    attr_w(child, "type").as_deref(),
                    None | Some("textWrapping")
                ) =>
            {
                runs.push(DocRun::Break {
                    break_type: BreakType::Line,
                    clear: None,
                    font_facts: Some(line_break_font_facts(
                        base_run,
                        base_run.font_size.unwrap_or(DEFAULT_FONT_SIZE),
                        theme,
                    )),
                });
            }
            "commentRangeStart" | "commentRangeEnd" if is_w_ns(child.tag_name().namespace()) => {
                // ECMA-376 §17.13.4.4 / §17.13.4.3 — the annotated range's
                // boundaries. Zero-width metadata: no run is produced, so run
                // splitting/coalescing (and therefore layout geometry) is
                // untouched whether or not a document carries comments.
                let kind = if child.tag_name().name() == "commentRangeStart" {
                    "rangeStart"
                } else {
                    "rangeEnd"
                };
                push_comment_mark(comment_marks, kind, attr_w(child, "id"), runs);
            }
            "hyperlink" if is_w_ns(child.tag_name().namespace()) => {
                // Resolve URL from r:id via relationships (§17.16.22, external).
                let href = attr_ns(
                    &child,
                    relationships::TRANSITIONAL,
                    relationships::STRICT,
                    "id",
                )
                .and_then(|rid| rel_map.get(rid).cloned());
                // ECMA-376 §17.16.23 `w:anchor` — the internal bookmark target.
                // Recorded independently of `r:id`; when both are present the
                // external URL still wins for `hyperlink` (see parse_run_inner),
                // but the anchor is threaded through so an anchor-only link (no
                // r:id) is captured as an internal target.
                let anchor = attr_w(child, "anchor");
                // EG_PContent: the link holds runs, revisions, fields, smart
                // tags and range markup alike, so its content walks the same
                // paragraph-content grammar with the link target attached.
                let target = HyperlinkTarget { href, anchor };
                let Some(inline_depth) = inline_depth.descend() else {
                    return;
                };
                parse_para_content(
                    child,
                    base_run,
                    style_map,
                    num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    runs,
                    run_revisions,
                    complex_field_boundaries,
                    comment_marks,
                    origins,
                    revision,
                    Some(&target),
                    field,
                    depth,
                    inline_depth,
                    diagnostics,
                );
            }
            "ins" | "del" | "moveFrom" | "moveTo" if is_w_ns(child.tag_name().namespace()) => {
                // ECMA-376 §17.13.5 — build a RunRevision context covering
                // every descendant run so the renderer can paint tracked
                // changes inline. The inner block wins when blocks nest; a
                // deletion inside an insertion also keeps the inserter. Move
                // revisions (`w:moveFrom` §17.13.5.22 / `w:moveTo`
                // §17.13.5.25) carry the same id/author/date attributes and
                // wrap runs the same way; their range markers
                // (`w:move*RangeStart/End`) hold no content and only decide
                // whether the block is paired (`move_ranges`).
                let kind = match child.tag_name().name() {
                    "ins" => "insertion",
                    "del" => "deletion",
                    "moveFrom" => "moveFrom",
                    _ => "moveTo",
                };
                let id_raw = attr_w(child, "id");
                let id_value = id_raw.as_deref().and_then(valid_decimal_number);
                let inner = RunRevision {
                    kind: kind.to_string(),
                    id: id_value.clone(),
                    author: attr_w(child, "author"),
                    date: attr_w(child, "date"),
                    paired_move: kind.starts_with("move") && is_paired_move(id_raw.as_deref()),
                    inserted_by: revision
                        .filter(|outer| kind == "deletion" && outer.kind == "insertion")
                        .map(|outer| outer.author.clone().unwrap_or_default()),
                    typography_id: TypographyValueWire {
                        status: match (&id_raw, id_value.is_some()) {
                            (None, _) => TypographyValueStatusWire::Missing,
                            (Some(_), true) => TypographyValueStatusWire::Valid,
                            (Some(_), false) => TypographyValueStatusWire::Invalid,
                        },
                        raw: id_raw,
                        value: id_value,
                    },
                };
                let Some(inline_depth) = inline_depth.descend() else {
                    return;
                };
                parse_para_content(
                    child,
                    base_run,
                    style_map,
                    num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    runs,
                    run_revisions,
                    complex_field_boundaries,
                    comment_marks,
                    origins,
                    Some(&inner),
                    link,
                    field,
                    depth,
                    inline_depth,
                    diagnostics,
                );
            }
            // §17.5.1.9 smartTag / §17.5.1.3 inline customXml: transparent
            // wrappers of paragraph content (their *Pr children hold no runs).
            "smartTag" | "customXml" if is_w_ns(child.tag_name().namespace()) => {
                let Some(inline_depth) = inline_depth.descend() else {
                    return;
                };
                parse_para_content(
                    child,
                    base_run,
                    style_map,
                    num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    runs,
                    run_revisions,
                    complex_field_boundaries,
                    comment_marks,
                    origins,
                    revision,
                    link,
                    field,
                    depth,
                    inline_depth,
                    diagnostics,
                );
            }
            "fldSimple" => {
                let instr = attr_w(child, "instr").unwrap_or_default();
                // Collect formatting from the first contained run (if any)
                let mut fmt = base_run.clone();
                if let Some(r) = child
                    .children()
                    .find(|n| n.is_element() && n.tag_name().name() == "r")
                {
                    if let Some(rpr) = child_w(r, "rPr") {
                        apply_run(&mut fmt, &parse_run_fmt(rpr));
                    }
                }
                let fallback = extract_text_from_runs(child);
                let mut run = make_field_run(&instr, &fmt, &fallback, theme, revision, link);
                if let DocRun::Field(run) = &mut run {
                    let locked = field.top().is_some_and(|outer| outer.locked)
                        || on_off_attr(child, "fldLock") == Some(true);
                    run.locked =
                        locked && is_reference(&classify_complex_field(&instr).field_type, &instr);
                }
                runs.push(run);
            }
            "oMath" => {
                let display = crate::math::is_alone_in_paragraph(child, style_map.final_view);
                push_math(runs, child, base_run, style_map, theme, display, None);
            }
            "oMathPara" => {
                // A block math paragraph wraps one or more m:oMath children.
                // ECMA-376 §22.1.2.88 — `m:oMathParaPr/m:jc@m:val` (math namespace,
                // bare `val` fallback) is the per-instance justification of the
                // display equation. Document-default (`m:defJc`) resolution is the
                // renderer's job; we only surface the explicit per-instance value.
                let para_jc = crate::math::justification(child);
                for om in child
                    .children()
                    .filter(|n| n.is_element() && n.tag_name().name() == "oMath")
                {
                    let jc = para_jc.clone();
                    push_math(runs, om, base_run, style_map, theme, true, jc);
                }
            }
            _ => {}
        }
        while run_revisions.len() < runs.len() {
            run_revisions.push(revision.cloned());
        }
        if let (Some(origins), Some((recorded, first, text))) = (origins.as_mut(), before) {
            // A wrapper's content has recorded its own runs. A run element can
            // also add to the text of the run before it (`parse_run_inner`).
            if origins.len() == recorded {
                let appended = match first.checked_sub(1).map(|last| &runs[last]) {
                    Some(DocRun::Text(last)) if last.text.len() > text => {
                        Some(last.text[..text].encode_utf16().count() as u32)
                    }
                    _ => None,
                };
                let element = source_element(child);
                ParagraphOrigin::record(origins, element, appended, first, runs.len());
            }
        }
    }
}

/// Record one ECMA-376 §17.13.4 comment-anchor boundary at the CURRENT run
/// position. `run_index == runs.len()` means "immediately before whatever run
/// comes next" (or the paragraph end). A following `<w:noBreakHyphen>` run stays
/// model-distinct across this semantic boundary; its internal
/// `__noBreakBefore` fact preserves §17.3.3.18 line-breaking behavior without
/// moving the boundary inside a coalesced run. An id-less mark is dropped —
/// without `@w:id` it cannot join `word/comments.xml`.
pub(super) fn push_comment_mark(
    comment_marks: &mut Vec<crate::types::DocxCommentMark>,
    kind: &str,
    id: Option<String>,
    runs: &[DocRun],
) {
    let Some(id) = id.filter(|value| !value.is_empty()) else {
        return;
    };
    comment_marks.push(crate::types::DocxCommentMark {
        id,
        kind: kind.to_string(),
        run_index: runs.len() as u32,
    });
}

// Same parse-context threading as parse_para_content, with the additional
// hyperlink/field state carried per run.
#[allow(clippy::too_many_arguments)]
fn handle_run_in_para(
    r_node: roxmltree::Node,
    base_run: &RunFmt,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    runs: &mut Vec<DocRun>,
    comment_marks: &mut Vec<crate::types::DocxCommentMark>,
    complex_field_boundaries: &mut Vec<ComplexFieldBoundaryWire>,
    field: &mut FieldState,
    link: Option<&HyperlinkTarget>,
    // Keep the first visible text produced by this run distinct from its
    // predecessor when a zero-width comment anchor occupies that boundary.
    preserve_comment_boundary: bool,
    revision: Option<&RunRevision>,
    depth: DepthGuard,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) {
    let link_href = link.map(|link| link.href.clone());
    let link_anchor = link.and_then(|link| link.anchor.clone());
    let preserve_comment_boundary =
        preserve_comment_boundary || field.at_reference_edge(complex_field_boundaries, runs.len());
    // ECMA-376 §17.3.2.25 allows any combination of run content, while
    // §17.16.18 gives fldChar its position in that parent run. Word may serialize
    // the complete begin/instruction/separate/result/end sequence in one CT_R,
    // so process every child in document order rather than reducing all fldChar
    // children to one value. Visible non-field children are replayed through the
    // ordinary run parser in their original position.
    let has_field_content = r_node
        .children()
        .filter(|n| n.is_element())
        .any(|child| matches!(child.tag_name().name(), "fldChar" | "instrText"));
    if has_field_content {
        // Everything derived from the run itself is computed at most once per
        // run, however many field markers or visible segments it holds.
        let run_rpr = child_w(r_node, "rPr");
        // Resolved lazily: a run whose children are all field markup never
        // needs it.
        let mut segment_fmt: Option<RunFmt> = None;
        let mut control_fmt_cache: Option<RunFmt> = None;
        let mut control_fmt = || {
            control_fmt_cache
                .get_or_insert_with(|| {
                    let mut fmt = base_run.clone();
                    if let Some(rpr) = run_rpr {
                        apply_run(&mut fmt, &parse_run_fmt(rpr));
                    }
                    fmt
                })
                .clone()
        };
        let mut checkbox_cache: Option<LegacyCheckbox> = None;
        // (first, last) visible children of the current segment.
        let mut visible: Option<(roxmltree::Node, roxmltree::Node)> = None;
        let mut preserve_segment_boundary = preserve_comment_boundary;
        let mut collect_run_diagnostics = true;

        for child in r_node.children().filter(|n| n.is_element()) {
            let child_name = child.tag_name().name();
            if child_name == "fldChar" {
                if let Some((first, last)) = visible.take() {
                    parse_run_inner(
                        r_node,
                        base_run,
                        style_map,
                        num_map,
                        media_map,
                        chart_map,
                        rel_map,
                        theme,
                        runs,
                        comment_marks,
                        link_href.clone(),
                        link_anchor.clone(),
                        preserve_segment_boundary,
                        revision,
                        field.in_toc(),
                        depth,
                        diagnostics,
                        collect_run_diagnostics,
                        Some(RunSegment {
                            first,
                            last,
                            rpr: run_rpr,
                            fmt: segment_fmt.get_or_insert_with(|| {
                                run_formatting(run_rpr, base_run, style_map)
                            }),
                        }),
                    );
                    collect_run_diagnostics = false;
                    preserve_segment_boundary = false;
                }

                match attr_w(child, "fldCharType").as_deref() {
                    Some("begin") => begin_complex_field(
                        field,
                        r_node,
                        child,
                        &mut checkbox_cache,
                        &mut control_fmt,
                    ),
                    Some("separate") => {
                        separate_complex_field(field, runs, complex_field_boundaries)
                    }
                    Some("end") => end_complex_field(
                        field,
                        base_run,
                        theme,
                        revision,
                        link,
                        runs,
                        complex_field_boundaries,
                    ),
                    _ => {}
                }
                preserve_segment_boundary |=
                    field.at_reference_edge(complex_field_boundaries, runs.len());
                continue;
            }

            if child_name == "instrText" {
                if field.top().is_some_and(|frame| !frame.past_separate) {
                    let needs_fmt = field.top().and_then(|frame| frame.fmt.as_ref()).is_none();
                    let fmt = needs_fmt.then(&mut control_fmt);
                    let mut became_toc = false;
                    if let Some(frame) = field.top_mut() {
                        let text = child.text().unwrap_or("");
                        frame.instruction.push_str(text);
                        // Classify incrementally so enclosing TOC result runs
                        // receive their display semantics before `separate`.
                        if frame.toc_scan.feed_is_toc(text) && !frame.is_toc {
                            frame.is_toc = true;
                            became_toc = true;
                        }
                        if let Some(fmt) = fmt {
                            frame.fmt = Some(fmt);
                        }
                    }
                    if became_toc {
                        field.open_toc_frames += 1;
                    }
                }
                continue;
            }

            if field.top().is_some_and(|frame| !frame.past_separate) {
                continue;
            }
            if field.top().is_some_and(|frame| frame.substitute) {
                if child_name == "t" {
                    let text = child.text().unwrap_or("");
                    if !text.is_empty() {
                        let cached_result_fmt = control_fmt();
                        if let Some(frame) = field.top_mut() {
                            frame.fallback.push_str(text);
                            if frame.result_fmt.is_none() {
                                frame.result_fmt = Some(cached_result_fmt);
                                frame.result_link = link.cloned();
                            }
                        }
                    }
                }
                continue;
            }
            if child_name != "rPr" {
                let first = visible.map_or(child, |(first, _)| first);
                visible = Some((first, child));
            }
        }

        if let Some((first, last)) = visible {
            parse_run_inner(
                r_node,
                base_run,
                style_map,
                num_map,
                media_map,
                chart_map,
                rel_map,
                theme,
                runs,
                comment_marks,
                link_href,
                link_anchor,
                preserve_segment_boundary,
                revision,
                field.in_toc(),
                depth,
                diagnostics,
                collect_run_diagnostics,
                Some(RunSegment {
                    first,
                    last,
                    rpr: run_rpr,
                    fmt: segment_fmt
                        .get_or_insert_with(|| run_formatting(run_rpr, base_run, style_map)),
                }),
            );
        }
        return;
    }

    // No field markup in this run. Existing open-field state still decides
    // whether its content is instruction data, a swallowed stored result, or
    // visible result content.
    if field.top().is_some_and(|frame| !frame.past_separate) {
        return;
    }
    if field.top().is_some_and(|frame| frame.substitute) {
        let swallowed = r_node
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "t")
            .filter_map(|node| node.text())
            .collect::<String>();
        if !swallowed.is_empty() {
            let cached_result_fmt = field_control_run_fmt(r_node, base_run);
            if let Some(frame) = field.top_mut() {
                frame.fallback.push_str(&swallowed);
                if frame.result_fmt.is_none() {
                    frame.result_fmt = Some(cached_result_fmt);
                    frame.result_link = link.cloned();
                }
            }
        }
        return;
    }
    // top frame past_separate && !substitute (or no open field) → render the result.

    // Normal run
    let in_toc = field.in_toc();
    // ECMA-376 §17.16.5.45/§17.16.5.51: PAGEREF/REF `\\h` makes the
    // cached result a link to the referenced bookmark even without an enclosing
    // `<w:hyperlink>`. An authored external hyperlink still wins downstream.
    let field_hyperlink_anchor = field.result_hyperlink_anchor();
    let link_anchor = link_anchor.or_else(|| field_hyperlink_anchor.clone());
    let link_href = if link_href.is_some() {
        link_href
    } else if field_hyperlink_anchor.is_some() {
        Some(None)
    } else {
        None
    };
    parse_run_inner(
        r_node,
        base_run,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        runs,
        comment_marks,
        link_href,
        link_anchor,
        preserve_comment_boundary,
        revision,
        in_toc,
        depth,
        diagnostics,
        true,
        None,
    );
}

fn extract_text_from_runs(node: roxmltree::Node) -> String {
    let mut out = String::new();
    for n in node.descendants() {
        if n.is_element() && n.tag_name().name() == "t" {
            if let Some(t) = n.text() {
                out.push_str(t);
            }
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xml_util::W_NS;

    // Regression guard for the direct-rPr merge path. `apply_run` now
    // delegates to `styles::apply_run` (the single source of truth) — this test
    // pins the end-to-end direct-rPr contract so a future change to that merge
    // can't silently drop a directly-applied run property. Such a drop previously
    // lost `<w:highlight>` and (later) `<w:bdr>` / `w:color="auto"` on styleless
    // body runs, which `parse_run_fmt`-only unit tests could not catch.
    #[test]
    fn apply_run_carries_decoration_fields() {
        let mut base = RunFmt::default();
        let direct = RunFmt {
            highlight: Some("yellow".to_string()),
            emphasis_mark: Some("dot".to_string()),
            border: Some(EdgeBorder {
                width: 0.5,
                color: Some("000000".to_string()),
                style: "single".to_string(),
                space: 1.0,
            }),
            all_caps: Some(true),
            small_caps: Some(true),
            dstrike: Some(true),
            vanish: Some(true),
            ..Default::default()
        };
        apply_run(&mut base, &direct);
        assert_eq!(base.highlight.as_deref(), Some("yellow"));
        // §17.3.2.12 w:em — a directly-applied emphasis mark must survive the
        // merge (same value-property shape as highlight).
        assert_eq!(base.emphasis_mark.as_deref(), Some("dot"));
        assert!(base.border.is_some());
        assert_eq!(base.all_caps, Some(true));
        assert_eq!(base.small_caps, Some(true));
        assert_eq!(base.dstrike, Some(true));
        assert_eq!(base.vanish, Some(true));
    }

    // ECMA-376 §17.3.2.6 — a direct `w:color="auto"` breaks an inherited concrete
    // color (here a style-supplied gray) on the direct-rPr path, deferring the
    // final color to background contrast at render time (implementation-defined
    // black/white pick; no normative algorithm).
    #[test]
    fn apply_run_color_auto_breaks_inherited_color() {
        let mut base = RunFmt {
            color: Some("808080".to_string()),
            ..Default::default()
        };
        let direct = RunFmt {
            color_auto: true,
            ..Default::default()
        };
        apply_run(&mut base, &direct);
        assert_eq!(base.color, None);
        assert!(base.color_auto);
    }

    // ECMA-376 §17.3.2.12 w:em / §17.18.24 ST_Em — each enumerated value parses
    // onto the model as its literal token; `val="none"` collapses to `None`.
    #[test]
    fn emphasis_mark_each_value_parses_to_model() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        for val in ["dot", "comma", "circle", "underDot"] {
            let body = format!(r#"<w:r><w:rPr><w:em w:val="{val}"/></w:rPr><w:t>圏点</w:t></w:r>"#);
            let runs = parse_para(&body, &base, &styles);
            let t = first_text(&runs);
            assert_eq!(
                t.emphasis_mark.as_deref(),
                Some(val),
                "w:em val={val} must round-trip to the model"
            );
        }
        // val="none" means "no emphasis mark" (§17.18.24) → filters to None.
        let none_body = r#"<w:r><w:rPr><w:em w:val="none"/></w:rPr><w:t>plain</w:t></w:r>"#;
        let runs = parse_para(none_body, &base, &styles);
        assert_eq!(first_text(&runs).emphasis_mark, None);
        // No <w:em> at all → None.
        let bare = r#"<w:r><w:t>plain</w:t></w:r>"#;
        let runs = parse_para(bare, &base, &styles);
        assert_eq!(first_text(&runs).emphasis_mark, None);
    }

    // §17.3.2.12 — an emphasis mark inherited from the style chain (modeled here
    // as the paragraph base RunFmt) reaches the run when the run's direct rPr is
    // silent, exactly like other inherited value properties (highlight/color).
    #[test]
    fn emphasis_mark_inherits_from_style_chain() {
        let base = RunFmt {
            emphasis_mark: Some("circle".to_string()),
            ..Default::default()
        };
        let styles = StyleMap::parse("");
        let body = r#"<w:r><w:t>継承</w:t></w:r>"#;
        let runs = parse_para(body, &base, &styles);
        assert_eq!(first_text(&runs).emphasis_mark.as_deref(), Some("circle"));

        // A concrete direct value overrides the inherited one (set-wins).
        let body_override = r#"<w:r><w:rPr><w:em w:val="dot"/></w:rPr><w:t>上書き</w:t></w:r>"#;
        let runs = parse_para(body_override, &base, &styles);
        assert_eq!(first_text(&runs).emphasis_mark.as_deref(), Some("dot"));
    }

    // §17.3.2.12 w:em on a field run (§17.16.18 fldSimple → make_field_run).
    // Regression guard: `FieldRun` used to lack `emphasis_mark` entirely (only
    // `TextRun` carried it), so a PAGE/NUMPAGES field with `<w:em>` silently
    // dropped its boten mark despite an ordinary emphasised run rendering it
    // (asymmetric with `highlight`, which every field run already carried).
    #[test]
    fn field_run_carries_emphasis_mark() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        let body = r#"<w:fldSimple w:instr="PAGE">
            <w:r><w:rPr><w:em w:val="dot"/></w:rPr><w:t>1</w:t></w:r>
        </w:fldSimple>"#;
        let runs = parse_para(body, &base, &styles);
        let f = runs
            .iter()
            .find_map(|r| match r {
                DocRun::Field(f) => Some(f),
                _ => None,
            })
            .expect("expected a field run");
        assert_eq!(f.field_type, "page");
        assert_eq!(
            f.emphasis_mark.as_deref(),
            Some("dot"),
            "PAGE field run must carry w:em like a plain text run"
        );
    }

    #[test]
    fn field_run_carries_inherited_script_slot_metadata() {
        let base = RunFmt {
            font_family_ascii: Some("Latin Face".to_string()),
            font_family_east_asia: Some("EA Face".to_string()),
            font_hint: Some("eastAsia".to_string()),
            rtl: Some(true),
            cs_toggle: Some(true),
            font_family_cs: Some("CS Face".to_string()),
            font_size: Some(10.0),
            font_size_cs: Some(20.0),
            bold: Some(false),
            bold_cs: Some(true),
            italic_cs: Some(true),
            lang_bidi: Some("ar-sa".to_string()),
            lang_east_asia: Some("zh-cn".to_string()),
            ..Default::default()
        };
        let runs = parse_para(
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
            &base,
            &StyleMap::parse(""),
        );
        let field = runs
            .iter()
            .find_map(|run| match run {
                DocRun::Field(field) => Some(field),
                _ => None,
            })
            .expect("field run");

        assert_eq!(field.font_family.as_deref(), Some("Latin Face"));
        assert_eq!(field.font_family_east_asia.as_deref(), Some("EA Face"));
        assert_eq!(field.font_hint.as_deref(), Some("eastAsia"));
        assert_eq!(field.rtl, Some(true));
        assert_eq!(field.cs, Some(true));
        assert_eq!(field.font_family_cs.as_deref(), Some("CS Face"));
        assert_eq!(field.font_size_cs, Some(20.0));
        assert_eq!(field.bold_cs, Some(true));
        assert_eq!(field.italic_cs, Some(true));
        assert_eq!(field.lang_bidi.as_deref(), Some("ar-sa"));
        assert_eq!(field.lang_east_asia.as_deref(), Some("zh-cn"));
    }

    // ECMA-376 §17.16.5.16 DATE / §17.16.5.72 TIME — a `fldSimple` DATE/TIME
    // field classifies as `date`/`time` (recomputable) and preserves its `\@`
    // date-time picture in `instruction`; the authored text is its `fallback_text`.
    #[test]
    fn date_time_fields_classify_and_keep_picture() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        let date = parse_para(
            r#"<w:fldSimple w:instr=" DATE \@ &quot;yyyy-MM-dd&quot; ">
                <w:r><w:t>2019-01-02</w:t></w:r>
            </w:fldSimple>"#,
            &base,
            &styles,
        );
        let f = date
            .iter()
            .find_map(|r| match r {
                DocRun::Field(f) => Some(f),
                _ => None,
            })
            .expect("date field run");
        assert_eq!(f.field_type, "date");
        assert!(f.instruction.contains("yyyy-MM-dd"), "picture preserved");
        assert_eq!(
            f.fallback_text, "2019-01-02",
            "cached result kept as fallback"
        );

        let time = parse_para(
            r#"<w:fldSimple w:instr=" TIME \@ &quot;HH:mm&quot; ">
                <w:r><w:t>09:41</w:t></w:r>
            </w:fldSimple>"#,
            &base,
            &styles,
        );
        let f = time
            .iter()
            .find_map(|r| match r {
                DocRun::Field(f) => Some(f),
                _ => None,
            })
            .expect("time field run");
        assert_eq!(f.field_type, "time");
    }

    // A complex (fldChar) TIME field swallows its cached result but preserves it
    // as `fallback_text` (the sample-28 footer shape: TIME \@ "YYYY" → cached
    // "2019"). The renderer recomputes from the picture, falling back to this.
    #[test]
    fn complex_time_field_swallows_cache_into_fallback() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        let runs = parse_para(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:instrText xml:space="preserve"> TIME  \@ "YYYY"  \* MERGEFORMAT </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="separate"/></w:r>
               <w:r><w:t>2019</w:t></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            &base,
            &styles,
        );
        let f = runs
            .iter()
            .find_map(|r| match r {
                DocRun::Field(f) => Some(f),
                _ => None,
            })
            .expect("time field run");
        assert_eq!(f.field_type, "time");
        assert!(f.instruction.contains("YYYY"), "picture preserved");
        assert_eq!(f.fallback_text, "2019", "cached year kept as fallback");
        // The cached "2019" must NOT also leak as a standalone text run.
        assert!(
            !runs
                .iter()
                .any(|r| matches!(r, DocRun::Text(t) if t.text == "2019")),
            "cached result swallowed, not rendered as text"
        );
    }

    /// §17.16.4.3 MERGEFORMAT updates a field by replacing the cached result
    /// text while retaining its existing run structure and formatting. A
    /// NUMPAGES instruction run commonly has no explicit size even though its
    /// cached result does; recomputation must therefore keep the result run's
    /// size instead of falling back to the document default.
    #[test]
    fn complex_numpages_mergeformat_preserves_cached_result_run_size() {
        let runs = parse_para(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:instrText xml:space="preserve"> NUMPAGES \* MERGEFORMAT </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="separate"/></w:r>
               <w:r><w:rPr><w:sz w:val="13"/><w:szCs w:val="13"/></w:rPr><w:t>2</w:t></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let field = runs
            .iter()
            .find_map(|run| match run {
                DocRun::Field(field) => Some(field.as_ref()),
                _ => None,
            })
            .expect("NUMPAGES field run");

        assert_eq!(field.field_type, "numPages");
        assert_eq!(field.fallback_text, "2");
        assert_eq!(field.font_size, 6.5);
        assert_eq!(field.font_size_cs, Some(6.5));
    }

    /// ECMA-376 §17.3.2.25 permits any combination of run content and §17.16.18
    /// assigns every complex-field character a location in its parent run. CT_R
    /// can therefore carry the full ordered sequence; the parser must not
    /// collapse repeated fldChar children to only the final `end` marker.
    #[test]
    fn complex_page_field_is_parsed_when_all_parts_share_one_run() {
        let runs = parse_para(
            r#"<w:r>
                 <w:rPr><w:sz w:val="18"/></w:rPr>
                 <w:fldChar w:fldCharType="begin"/>
                 <w:instrText xml:space="preserve"> PAGE </w:instrText>
                 <w:fldChar w:fldCharType="separate"/>
                 <w:t>7</w:t>
                 <w:fldChar w:fldCharType="end"/>
               </w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let fields = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Field(field) => Some(field.as_ref()),
                _ => None,
            })
            .collect::<Vec<_>>();

        assert_eq!(fields.len(), 1);
        assert_eq!(fields[0].field_type, "page");
        assert_eq!(fields[0].instruction, "PAGE");
        assert_eq!(fields[0].fallback_text, "7");
        assert_eq!(fields[0].font_size, 9.0);
        assert!(
            !runs
                .iter()
                .any(|run| matches!(run, DocRun::Text(text) if text.text == "7")),
            "stored PAGE result is fallback data, not a second visible run",
        );
    }

    #[test]
    fn same_run_field_processing_preserves_surrounding_content_order() {
        let (runs, boundaries) = parse_para_with_boundaries(
            r#"<w:r>
                 <w:t>before</w:t>
                 <w:fldChar w:fldCharType="begin"/>
                 <w:instrText> REF Target </w:instrText>
                 <w:fldChar w:fldCharType="separate"/>
                 <w:t>stored result</w:t>
                 <w:fldChar w:fldCharType="end"/>
                 <w:t>after</w:t>
               </w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let text = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some(text.text.as_str()),
                _ => None,
            })
            .collect::<Vec<_>>();

        assert_eq!(text, vec!["before", "stored result", "after"]);
        assert_eq!(
            boundaries
                .iter()
                .map(|boundary| (boundary.boundary.as_str(), boundary.run_index))
                .collect::<Vec<_>>(),
            vec![("start", 1), ("end", 2)],
        );
    }

    #[test]
    fn complex_numpages_without_mergeformat_keeps_instruction_format() {
        let runs = parse_para(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:instrText>NUMPAGES</w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="separate"/></w:r>
               <w:r><w:rPr><w:sz w:val="13"/></w:rPr><w:t>2</w:t></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let field = runs
            .iter()
            .find_map(|run| match run {
                DocRun::Field(field) => Some(field.as_ref()),
                _ => None,
            })
            .expect("NUMPAGES field run");

        assert_eq!(field.font_size, 10.0);
    }

    /// ECMA-376 §17.16.18 permits a complex field to omit the result separator
    /// when no cached result is stored. Recomputable fields still have complete
    /// semantics between `begin` and `end`, so PAGE/NUMPAGES must remain visible
    /// even when there is no `separate` fldChar or fallback text.
    #[test]
    fn complex_page_fields_without_cached_results_are_retained() {
        let runs = parse_para(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:instrText> PAGE </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>
               <w:r><w:t xml:space="preserve"> / </w:t></w:r>
               <w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:instrText> NUMPAGES </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>
               <w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:instrText> REF MissingBookmark </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>
               <w:r><w:t>tail</w:t></w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let fields = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Field(field) => Some(field.as_ref()),
                _ => None,
            })
            .collect::<Vec<_>>();

        assert_eq!(fields.len(), 2);
        assert_eq!(fields[0].field_type, "page");
        assert_eq!(fields[0].instruction, "PAGE");
        assert_eq!(fields[0].fallback_text, "");
        assert_eq!(fields[0].font_size, 10.0);
        assert_eq!(fields[1].field_type, "numPages");
        assert_eq!(fields[1].instruction, "NUMPAGES");
        assert_eq!(fields[1].fallback_text, "");
        assert!(runs
            .iter()
            .any(|run| matches!(run, DocRun::Text(text) if text.text == "tail")));
    }

    #[test]
    fn legacy_form_checkbox_emits_visible_state_without_cached_result() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        let parse_checkbox = |size: &str, state: &str| {
            parse_para(
                &format!(
                    r#"<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:fldChar w:fldCharType="begin">
                          <w:ffData><w:checkBox>{size}{state}</w:checkBox></w:ffData>
                        </w:fldChar></w:r>
                        <w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r>
                        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                        <w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
                ),
                &base,
                &styles,
            )
        };
        fn field(runs: &[DocRun]) -> &FieldRun {
            runs.iter()
                .find_map(|run| match run {
                    DocRun::Field(field) => Some(field.as_ref()),
                    _ => None,
                })
                .expect("checkbox field")
        }

        let unchecked = parse_checkbox(r#"<w:sizeAuto/>"#, r#"<w:default w:val="0"/>"#);
        assert_eq!(field(&unchecked).field_type, "checkbox");
        assert_eq!(field(&unchecked).fallback_text, "☐");
        assert_eq!(field(&unchecked).font_size, 10.0);

        let checked = parse_checkbox(
            r#"<w:sizeAuto/>"#,
            r#"<w:default w:val="0"/><w:checked w:val="1"/>"#,
        );
        assert_eq!(field(&checked).fallback_text, "☒");

        let exact_size = parse_checkbox(r#"<w:size w:val="28"/>"#, "");
        assert_eq!(field(&exact_size).font_size, 14.0);
        assert_eq!(field(&exact_size).font_size_cs, Some(14.0));
    }

    #[test]
    fn nested_legacy_form_checkbox_emits_no_word_result() {
        let (runs, boundaries) = parse_para_with_boundaries(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
               <w:r><w:instrText> IF 1 = 1 </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="separate"/></w:r>
               <w:r><w:fldChar w:fldCharType="begin">
                 <w:ffData><w:checkBox><w:sizeAuto/><w:checked/></w:checkBox></w:ffData>
               </w:fldChar></w:r>
               <w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r>
               <w:r><w:fldChar w:fldCharType="separate"/></w:r>
               <w:r><w:t>cached checkbox result</w:t></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>
               <w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );

        // MS-OE376 §2.1.505: unlike a top-level FORMCHECKBOX, Word displays
        // no result when the field is nested inside another field.
        assert!(!runs.iter().any(|run| matches!(run,
            DocRun::Field(field) if field.field_type == "checkbox"
        )));
        assert!(!runs.iter().any(|run| matches!(run,
            DocRun::Text(text) if text.text.contains("checkbox result")
        )));
        assert_eq!(
            boundaries
                .iter()
                .map(|boundary| (boundary.occurrence_id, boundary.boundary.as_str()))
                .collect::<Vec<_>>(),
            vec![(0, "start"), (0, "end")],
            "suppressing a nested checkbox result must also suppress both of its boundaries",
        );
    }

    // A styles part defining a `Hyperlink` character style (blue + underline),
    // matching the calibre/Word default. Used by the TOC-field suppression tests.
    fn hyperlink_styles() -> StyleMap {
        StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="character" w:styleId="Hyperlink">
                    <w:rPr><w:color w:val="0000FF"/><w:u w:val="single"/></w:rPr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ))
    }

    fn parse_para(body: &str, base_run: &RunFmt, styles: &StyleMap) -> Vec<DocRun> {
        parse_para_with_boundaries(body, base_run, styles).0
    }

    fn parse_para_with_boundaries(
        body: &str,
        base_run: &RunFmt,
        styles: &StyleMap,
    ) -> (Vec<DocRun>, Vec<ComplexFieldBoundaryWire>) {
        let xml = format!(r#"<w:p xmlns:w="{ns}">{body}</w:p>"#, ns = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let mut runs = Vec::new();
        let mut field = FieldState::default();
        let mut num_map = NumberingMap::default();
        let mut diagnostics = Vec::new();
        let mut run_revisions = Vec::new();
        let mut complex_field_boundaries = Vec::new();
        let mut comment_marks = Vec::new();
        parse_para_content(
            doc.root_element(),
            base_run,
            styles,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            &mut runs,
            &mut run_revisions,
            &mut complex_field_boundaries,
            &mut comment_marks,
            &mut None,
            None,
            None,
            &mut field,
            DepthGuard::root(),
            DepthGuard::root(),
            &mut diagnostics,
        );
        omit_repeated_line_break_fonts(&mut runs);
        (runs, complex_field_boundaries)
    }

    fn first_text(runs: &[DocRun]) -> &TextRun {
        runs.iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t.as_ref()),
                _ => None,
            })
            .expect("expected a text run")
    }

    #[test]
    fn body_ruby_surfaces_hps_raise_and_omits_it_when_absent() {
        let base = RunFmt::default();
        let styles = StyleMap::parse("");
        let ruby = |ruby_pr: &str| {
            format!(
                r#"<w:r><w:ruby>
                    <w:rubyPr><w:hps w:val="15"/>{ruby_pr}</w:rubyPr>
                    <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
                    <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
                  </w:ruby></w:r>"#
            )
        };

        let with_raise = parse_para(&ruby(r#"<w:hpsRaise w:val="30"/>"#), &base, &styles);
        let annotation = first_text(&with_raise)
            .ruby
            .as_ref()
            .expect("ruby annotation");
        assert_eq!(
            annotation.font_size_pt, 7.5,
            "w:hps is stored in half-points"
        );
        assert_eq!(annotation.hps_raise_pt, Some(15.0));
        assert_eq!(
            serde_json::to_value(annotation).unwrap()["hpsRaisePt"],
            serde_json::json!(15.0),
        );

        let without_raise = parse_para(&ruby(""), &base, &styles);
        let annotation = first_text(&without_raise)
            .ruby
            .as_ref()
            .expect("ruby annotation");
        assert_eq!(annotation.hps_raise_pt, None);
        assert!(
            serde_json::to_value(annotation)
                .unwrap()
                .get("hpsRaisePt")
                .is_none(),
            "absent w:hpsRaise must remain distinguishable from zero",
        );

        let zero = parse_para(&ruby(r#"<w:hpsRaise w:val="0"/>"#), &base, &styles);
        let annotation = first_text(&zero).ruby.as_ref().expect("ruby annotation");
        assert_eq!(annotation.hps_raise_pt, Some(0.0));
        assert_eq!(
            serde_json::to_value(annotation).unwrap()["hpsRaisePt"],
            serde_json::json!(0.0),
        );

        let universal = r#"<w:r><w:ruby>
          <w:rubyPr><w:hps w:val="12pt"/><w:hpsRaise w:val="3.6mm"/></w:rubyPr>
          <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
          <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
        </w:ruby></w:r>"#;
        let universal_runs = parse_para(universal, &base, &styles);
        let annotation = first_text(&universal_runs)
            .ruby
            .as_ref()
            .expect("ruby annotation");
        assert_eq!(annotation.font_size_pt, 12.0);
        assert!(
            (annotation.hps_raise_pt.expect("universal hpsRaise") - 72.0 * 3.6 / 25.4).abs() < 1e-9
        );

        for invalid in ["-0", "-0pt", "1.5", "1e2", "+12pt"] {
            let invalid_runs = parse_para(
                &ruby(&format!(r#"<w:hpsRaise w:val="{invalid}"/>"#)),
                &base,
                &styles,
            );
            let annotation = first_text(&invalid_runs)
                .ruby
                .as_ref()
                .expect("ruby annotation");
            assert_eq!(
                annotation.hps_raise_pt, None,
                "{invalid:?} must not become a body ruby raise"
            );

            let invalid_hps = format!(
                r#"<w:r><w:ruby>
                  <w:rubyPr><w:hps w:val="{invalid}"/></w:rubyPr>
                  <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
                  <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
                </w:ruby></w:r>"#
            );
            let invalid_runs = parse_para(&invalid_hps, &base, &styles);
            let annotation = first_text(&invalid_runs)
                .ruby
                .as_ref()
                .expect("ruby annotation");
            assert_eq!(
                annotation.font_size_pt, 5.0,
                "{invalid:?} must use the body ruby size fallback"
            );
        }
    }

    // §17.16.5.69 — Word generates each TOC entry as a navigation hyperlink
    // (rStyle="Hyperlink") but DISPLAYS it with the TOC paragraph style, NOT the
    // Hyperlink character style's blue/underline. A TOC-field hyperlink result run
    // therefore reverts color/underline to the paragraph base while keeping the
    // bold/italic the TOC style supplies. (Word runtime behavior.)
    #[test]
    fn toc_field_hyperlink_suppresses_blue_underline_keeps_bold() {
        // base_run mimics a TOC1 paragraph: bold, no color, no underline.
        let base = RunFmt {
            bold: Some(true),
            ..Default::default()
        };
        // TOC field: begin / instrText "TOC ..." / separate / hyperlink entry /
        // end. The entry run carries rStyle="Hyperlink".
        let body = r#"
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:hyperlink w:anchor="_Toc1">
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Chapter One</w:t></w:r>
            </w:hyperlink>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
        "#;
        let runs = parse_para(body, &base, &hyperlink_styles());
        let t = first_text(&runs);
        assert_eq!(t.text, "Chapter One");
        // Hyperlink blue/underline suppressed → falls back to TOC paragraph base.
        assert_eq!(t.color, None, "TOC entry color must not be Hyperlink blue");
        assert!(!t.underline, "TOC entry must not be underlined");
        // Bold from the TOC paragraph style is preserved.
        assert!(t.bold, "TOC1 bold must survive the suppression");
        // Still a link for navigation hit-testing.
        assert!(t.is_link);
    }

    // The nested PAGEREF field (the page number) inside a TOC entry is also a
    // Hyperlink-styled run; it must be black too (it sits inside the open TOC
    // frame). Verifies the in_toc() predicate spans nested field frames.
    #[test]
    fn toc_nested_pageref_hyperlink_also_black() {
        let base = RunFmt {
            bold: Some(true),
            ..Default::default()
        };
        let body = r#"
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:hyperlink w:anchor="_Toc1">
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Entry</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:instrText xml:space="preserve"> PAGEREF _Toc1 \h </w:instrText></w:r>
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>7</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>
            </w:hyperlink>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
        "#;
        let runs = parse_para(body, &base, &hyperlink_styles());
        // Find the page-number run "7".
        let page_num = runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) if t.text == "7" => Some(t.as_ref()),
                _ => None,
            })
            .expect("page number run");
        assert_eq!(page_num.color, None, "TOC page number must be black");
        assert!(
            !page_num.underline,
            "TOC page number must not be underlined"
        );
    }

    // The decisive multi-paragraph case (sample-11 p6): a real TOC field opens
    // in the FIRST paragraph (which carries the TOC instrText) and each entry
    // lives in its OWN paragraph. The field state must survive across paragraph
    // boundaries, so EVERY entry's Hyperlink run is suppressed, not just the one
    // in the instrText paragraph. Driven through parse_body_elements to exercise
    // the cross-paragraph threading.
    #[test]
    fn toc_field_spans_paragraphs_all_entries_black() {
        let styles = StyleMap::parse(&format!(
            r#"<w:styles xmlns:w="{ns}">
                <w:style w:type="character" w:styleId="Hyperlink">
                    <w:rPr><w:color w:val="0000FF"/><w:u w:val="single"/></w:rPr>
                </w:style>
                <w:style w:type="paragraph" w:styleId="TOC1">
                    <w:rPr><w:b/></w:rPr>
                </w:style>
                <w:style w:type="paragraph" w:styleId="TOC2">
                    <w:rPr><w:i/></w:rPr>
                </w:style>
            </w:styles>"#,
            ns = W_NS
        ));
        // Paragraph 1: TOC1 entry that ALSO carries the field begin/separate.
        // Paragraph 2: a second TOC2 entry, in its own <w:p>, AFTER the instrText
        //              paragraph (this is the entry that used to stay blue).
        // Paragraph 3: closes the field with the `end` fldChar.
        let body = format!(
            r#"<w:body xmlns:w="{ns}">
                <w:p>
                    <w:pPr><w:pStyle w:val="TOC1"/></w:pPr>
                    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                    <w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r>
                    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                    <w:hyperlink w:anchor="_Toc1">
                        <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>First Entry</w:t></w:r>
                    </w:hyperlink>
                </w:p>
                <w:p>
                    <w:pPr><w:pStyle w:val="TOC2"/></w:pPr>
                    <w:hyperlink w:anchor="_Toc2">
                        <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Second Entry</w:t></w:r>
                    </w:hyperlink>
                </w:p>
                <w:p>
                    <w:pPr><w:pStyle w:val="TOC2"/></w:pPr>
                    <w:r><w:fldChar w:fldCharType="end"/></w:r>
                </w:p>
            </w:body>"#,
            ns = W_NS
        );
        let doc = roxmltree::Document::parse(&body).unwrap();
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let elems = parse_body_elements(
            doc.root_element(),
            &styles,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            &HashMap::new(),
        );
        let texts: Vec<&TextRun> = elems
            .iter()
            .filter_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .flat_map(|p| {
                p.runs.iter().filter_map(|r| match r {
                    DocRun::Text(t) => Some(t.as_ref()),
                    _ => None,
                })
            })
            .collect();
        let first = texts.iter().find(|t| t.text == "First Entry").unwrap();
        let second = texts.iter().find(|t| t.text == "Second Entry").unwrap();
        // Both entries: Hyperlink blue/underline suppressed.
        assert_eq!(first.color, None, "entry 1 black");
        assert!(!first.underline, "entry 1 no underline");
        assert_eq!(second.color, None, "entry 2 (separate paragraph) black");
        assert!(!second.underline, "entry 2 no underline");
        // Paragraph-style bold/italic preserved (PR #524).
        assert!(first.bold, "TOC1 bold kept");
        assert!(second.italic, "TOC2 italic kept");
    }

    // Regression guard for PR #516: a STANDALONE internal hyperlink OUTSIDE any
    // TOC field keeps its Hyperlink blue/underline. The TOC suppression must not
    // leak to ordinary links.
    #[test]
    fn standalone_internal_hyperlink_keeps_blue_underline() {
        let base = RunFmt::default();
        let body = r#"
            <w:hyperlink w:anchor="_Paragraph_level_formatting">
                <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>paragraph level formatting</w:t></w:r>
            </w:hyperlink>
        "#;
        let runs = parse_para(body, &base, &hyperlink_styles());
        let t = first_text(&runs);
        assert_eq!(
            t.color.as_deref(),
            Some("0000ff"),
            "standalone link stays blue"
        );
        assert!(t.underline, "standalone link stays underlined");
        assert!(t.is_link);
    }

    // ── ECMA-376 §17.3.3 run-content elements that were previously dropped ──────
    // These four elements fell into `parse_run_inner`'s `_ => {}` arm and lost
    // their visible content; each test pins the emitted model.

    // §17.3.3.1 `w:clear` (ST_BrClear, §17.18.3) belongs to text-wrapping
    // breaks only: page and column breaks, `none` and unknown values carry none.
    #[test]
    fn br_clear_is_kept_on_text_wrapping_breaks_only() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:br w:clear="left"/><w:br w:type="textWrapping" w:clear="right"/><w:br w:clear="all"/><w:br w:clear="none"/><w:br w:clear="diagonal"/><w:br/><w:br w:type="page" w:clear="all"/><w:br w:type="column" w:clear="left"/></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let breaks: Vec<(BreakType, Option<BreakClear>)> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Break {
                    break_type, clear, ..
                } => Some((break_type.clone(), *clear)),
                _ => None,
            })
            .collect();
        assert_eq!(
            breaks,
            vec![
                (BreakType::Line, Some(BreakClear::Left)),
                (BreakType::Line, Some(BreakClear::Right)),
                (BreakType::Line, Some(BreakClear::All)),
                (BreakType::Line, None),
                (BreakType::Line, None),
                (BreakType::Line, None),
                (BreakType::Page, None),
                (BreakType::Column, None),
            ]
        );
    }

    // §17.3.3.4 <w:cr> — a carriage return is "identical to a break character with
    // null type and clear attributes", i.e. a text-wrapping line break.
    #[test]
    fn cr_emits_a_line_break() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:t>a</w:t><w:cr/><w:t>b</w:t></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let breaks: Vec<&BreakType> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Break { break_type, .. } => Some(break_type),
                _ => None,
            })
            .collect();
        assert_eq!(breaks.len(), 1, "cr yields exactly one break");
        assert_eq!(*breaks[0], BreakType::Line, "cr is a line break");
        // Surrounding text survives in order: a | <break> | b.
        let texts: Vec<&str> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(texts, vec!["a", "b"]);
    }

    // A line break carries its run's font unless the text before it has the same.
    #[test]
    fn line_break_carries_its_own_font() {
        let facts = |xml: &str| -> Vec<Option<(Option<f64>, Option<String>)>> {
            let base = RunFmt {
                font_family_ascii: Some("Base".into()),
                font_size: Some(12.0),
                ..RunFmt::default()
            };
            parse_para(xml, &base, &StyleMap::parse(""))
                .iter()
                .filter_map(|run| match run {
                    DocRun::Break { font_facts, .. } => Some(
                        font_facts
                            .as_ref()
                            .map(|facts| (facts.font_size, facts.font_family.clone())),
                    ),
                    _ => None,
                })
                .collect()
        };
        let own = |size: f64| Some((Some(size), Some("Base".to_string())));
        let big = r#"<w:rPr><w:sz w:val="48"/></w:rPr>"#;
        assert_eq!(
            facts(r#"<w:r><w:br/><w:t>a</w:t><w:br/><w:br/><w:cr/></w:r>"#),
            vec![own(12.0), None, None, None]
        );
        assert_eq!(
            facts(&format!(
                r#"<w:r><w:t>a</w:t></w:r><w:r>{big}<w:br/><w:cr/></w:r><w:r><w:br/></w:r>"#
            )),
            vec![own(24.0), own(24.0), None]
        );
        // The substitute of a break is never raised, so a raised break names
        // its font.
        assert_eq!(
            facts(
                r#"<w:r><w:rPr><w:position w:val="12"/></w:rPr><w:t>a</w:t><w:br/></w:r><w:r><w:br/></w:r>"#
            ),
            vec![own(12.0), None]
        );
        // Text of a tracked change may leave the view, and a page break
        // starts another part of the paragraph; page breaks carry no font.
        assert_eq!(
            facts(
                r#"<w:del w:id="1"><w:r><w:delText>a</w:delText></w:r></w:del><w:r><w:br/><w:t>b</w:t><w:br w:type="page"/><w:br/></w:r>"#
            ),
            vec![own(12.0), None, own(12.0)]
        );
        // Every break of a series is compared with the text before the series,
        // across runs and page hints (which carry no font).
        let pair = format!("<w:r><w:br/><w:lastRenderedPageBreak/></w:r><w:r>{big}<w:cr/></w:r>");
        assert_eq!(
            facts(&format!("<w:r><w:t>a</w:t></w:r>{}", pair.repeat(100))),
            (0..100)
                .flat_map(|_| [None, None, own(24.0)])
                .collect::<Vec<_>>()
        );
    }

    // §17.3.3.18 <w:noBreakHyphen> — displays a U+002D glyph (non-breaking).
    #[test]
    fn no_break_hyphen_emits_a_hyphen_glyph() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:t>999</w:t><w:noBreakHyphen/><w:t>99</w:t></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let joined: String = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.text.clone()),
                _ => None,
            })
            .collect();
        assert_eq!(
            joined, "999-99",
            "noBreakHyphen injects a U+002D hyphen-minus"
        );
        // It is a real hyphen-minus (U+002D), not U+2011, so it renders with the
        // run's own font rather than risking tofu.
        assert!(joined.contains('\u{002D}'));
        assert!(!joined.contains('\u{2011}'));
        let text = runs
            .iter()
            .find_map(|run| match run {
                DocRun::Text(text) => Some(text.as_ref()),
                _ => None,
            })
            .expect("text run");
        assert_eq!(text.no_break_hyphen_offsets, vec![4]);
    }

    #[test]
    fn many_hyphens_in_one_run_keep_their_offsets() {
        // Each hyphen asks for the UTF-16 length of the text before it.
        let count = 2_000;
        let runs = parse_para(
            &format!(
                "<w:r>{}</w:r>",
                "<w:t>\u{20BB7}a</w:t><w:noBreakHyphen/>".repeat(count)
            ),
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let [DocRun::Text(text)] = runs.as_slice() else {
            panic!("one text run");
        };
        let expected = (1..=count).map(|n| n * 4).collect::<Vec<_>>();
        assert_eq!(text.no_break_hyphen_offsets, expected);
    }

    // §17.3.3.29: retain the conditional glyph's own run, even when automatic
    // hyphenation is absent. Layout decides whether its authored break is used.
    #[test]
    fn soft_hyphen_retains_its_styled_conditional_owner() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:t>br</w:t></w:r><w:r><w:rPr><w:color w:val="FF0000"/><w:sz w:val="28"/></w:rPr><w:softHyphen/></w:r><w:r><w:t>eaking</w:t></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let joined: String = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.text.clone()),
                _ => None,
            })
            .collect();
        // No hyphen character appears; the word is contiguous.
        assert_eq!(joined, "breaking");
        assert!(!joined.contains('-'));
        // And it does NOT create a break run.
        assert!(!runs.iter().any(|r| matches!(r, DocRun::Break { .. })));
        let [DocRun::Text(before), DocRun::Text(marker), DocRun::Text(after)] = runs.as_slice()
        else {
            panic!("optional marker must retain its own styled run");
        };
        assert_eq!(
            (&before.text[..], &marker.text[..], &after.text[..]),
            ("br", "", "eaking")
        );
        assert_eq!(
            serde_json::to_value(marker).unwrap()["__optionalHyphen"],
            true
        );
        assert_eq!(marker.color.as_deref(), Some("ff0000"));
        assert_eq!(marker.font_size, 14.0);
    }

    // §17.3.3.23 <w:ptab> — an absolute-position tab surfaces as a PTab run
    // carrying its three attributes, NOT a plain "\t" text run.
    #[test]
    fn ptab_emits_a_ptab_run_with_attrs() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:ptab w:alignment="center" w:relativeTo="margin" w:leader="dot"/></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let ptab = runs
            .iter()
            .find_map(|r| match r {
                DocRun::PTab {
                    alignment,
                    relative_to,
                    leader,
                    ..
                } => Some((alignment.as_str(), relative_to.as_str(), leader.as_str())),
                _ => None,
            })
            .expect("expected a PTab run");
        assert_eq!(ptab, ("center", "margin", "dot"));
        // No "\t" text run was emitted for the ptab.
        assert!(!runs
            .iter()
            .any(|r| matches!(r, DocRun::Text(t) if t.text == "\t")));
    }

    // §17.3.3.23 — a right-aligned ptab relative to the indent, no leader.
    #[test]
    fn ptab_right_indent_no_leader() {
        let base = RunFmt::default();
        let runs = parse_para(
            r#"<w:r><w:ptab w:alignment="right" w:relativeTo="indent" w:leader="none"/></w:r>"#,
            &base,
            &StyleMap::parse(""),
        );
        let ptab = runs.iter().find_map(|r| match r {
            DocRun::PTab {
                alignment,
                relative_to,
                leader,
                ..
            } => Some((alignment.as_str(), relative_to.as_str(), leader.as_str())),
            _ => None,
        });
        assert_eq!(ptab, Some(("right", "indent", "none")));
    }

    // §17.3.3.18 — the spec's OWN worked example: "999-99-9999" split across
    // three <w:r> at the two noBreakHyphen positions, each hyphen sharing a
    // <w:r> with the <w:t> immediately after it (the exact shape Word itself
    // produces to mark a serial number's hyphens non-breaking). Regression
    // guard for the merge in the "noBreakHyphen"/"t" arms of `parse_run_inner`:
    // without it, the RUN boundaries left three separate DocRun::Text (one
    // wrap point per boundary), silently reintroducing the very line breaks
    // the author used noBreakHyphen to forbid.
    #[test]
    fn no_break_hyphen_merges_across_run_boundaries_per_spec_example() {
        let base = RunFmt::default();
        let runs = parse_para(
            concat!(
                r#"<w:r><w:t>Number of the form &#8220;999</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/><w:t>99</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/><w:t>9999&#8221;, where</w:t></w:r>"#,
            ),
            &base,
            &StyleMap::parse(""),
        );
        // All three runs collapse into ONE DocRun::Text: the two run
        // boundaries the spec authored around the hyphens carry no formatting
        // difference, so they must not surface as separate breakable segments
        // in the TS line layout (which treats every DocRun as its own
        // segment). A single run has, by construction, zero internal wrap
        // points at the hyphens (`splitTextForLayout` only breaks on spaces).
        let texts: Vec<&str> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(
            texts,
            vec!["Number of the form \u{201C}999-99-9999\u{201D}, where"],
            "the two noBreakHyphen run boundaries must merge into the single \
             surrounding text run, not remain separate breakable segments"
        );
        let text = runs
            .iter()
            .find_map(|run| match run {
                DocRun::Text(text) => Some(text.as_ref()),
                _ => None,
            })
            .expect("merged text run");
        assert_eq!(
            text.no_break_hyphen_offsets,
            text.text
                .encode_utf16()
                .enumerate()
                .filter_map(|(index, unit)| (unit == b'-' as u16).then_some(index + 1))
                .collect::<Vec<_>>(),
            "both authored noBreakHyphen positions survive model coalescing",
        );
    }

    // Negative case: a noBreakHyphen must NOT absorb into a neighbour that
    // differs in formatting — merging would silently drop the visual
    // difference (the neighbour's bold would appear to extend over the
    // hyphen, or vice versa). `text_runs_mergeable` gates on every formatting
    // field, so a bold "999" beside a non-bold hyphen must stay two runs.
    #[test]
    fn no_break_hyphen_does_not_merge_across_a_formatting_change() {
        let base = RunFmt::default();
        let runs = parse_para(
            concat!(
                r#"<w:r><w:rPr><w:b/></w:rPr><w:t>999</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/><w:t>99</w:t></w:r>"#,
            ),
            &base,
            &StyleMap::parse(""),
        );
        let texts: Vec<(&str, bool, bool, &[usize])> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some((
                    t.text.as_str(),
                    t.bold,
                    t.no_break_before,
                    t.no_break_hyphen_offsets.as_slice(),
                )),
                _ => None,
            })
            .collect();
        assert_eq!(
            texts,
            vec![
                ("999", true, false, &[][..]),
                ("-99", false, true, &[1][..])
            ],
            "a formatting difference must block the merge — the bold \"999\" \
             and the non-bold \"-99\" stay separate runs without becoming a \
             line-break opportunity"
        );
    }

    #[test]
    fn no_break_hyphen_preserves_the_following_ct_r_boundary() {
        let runs = parse_para(
            concat!(
                r#"<w:r><w:t>ab</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/></w:r>"#,
                r#"<w:r><w:t>cd</w:t></w:r>"#,
            ),
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let text = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some((
                    text.text.as_str(),
                    text.no_break_before,
                    text.no_break_after,
                )),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(
            text,
            vec![("ab-", false, true), ("cd", false, false)],
            "a standalone noBreakHyphen protects its following run boundary",
        );
    }

    #[test]
    fn no_break_hyphen_keeps_both_sides_across_formatting_boundaries() {
        let runs = parse_para(
            concat!(
                r#"<w:r><w:rPr><w:b/></w:rPr><w:t>ab</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/></w:r>"#,
                r#"<w:r><w:rPr><w:i/></w:rPr><w:t>cd</w:t></w:r>"#,
            ),
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let text = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some((
                    text.text.as_str(),
                    text.no_break_before,
                    text.no_break_after,
                )),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(
            text,
            vec![
                ("ab", false, false),
                ("-", true, true),
                ("cd", false, false),
            ],
        );
    }

    #[test]
    fn no_break_hyphen_preserves_following_comment_and_revision_boundaries() {
        for body in [
            concat!(
                r#"<w:r><w:t>ab</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/></w:r>"#,
                r#"<w:commentRangeStart w:id="7"/>"#,
                r#"<w:r><w:t>cd</w:t></w:r>"#,
            ),
            concat!(
                r#"<w:r><w:t>ab</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/></w:r>"#,
                r#"<w:ins w:id="1" w:author="A"><w:r><w:t>cd</w:t></w:r></w:ins>"#,
            ),
        ] {
            let runs = parse_para(body, &RunFmt::default(), &StyleMap::parse(""));
            let text = runs
                .iter()
                .filter_map(|run| match run {
                    DocRun::Text(text) => Some((text.text.as_str(), text.no_break_after)),
                    _ => None,
                })
                .collect::<Vec<_>>();
            assert_eq!(text, vec![("ab-", true), ("cd", false)]);
        }
    }

    #[test]
    fn no_break_hyphen_at_paragraph_end_does_not_invent_a_following_run() {
        let runs = parse_para(
            r#"<w:r><w:t>ab</w:t></w:r><w:r><w:noBreakHyphen/></w:r>"#,
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let text = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some((text.text.as_str(), text.no_break_after)),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(text, vec![("ab-", true)]);
    }

    #[test]
    fn no_break_hyphen_merge_gate_compares_high_ansi_and_slot_metadata() {
        let first = TextRun::default();
        let mut high_ansi = first.clone();
        high_ansi.font_family_high_ansi = Some("HANSI only".to_string());
        assert!(!text_runs_mergeable(&first, &high_ansi));

        let mut themed = first.clone();
        let mut slots = RunFontSlots::default();
        slots.direct.high_ansi = Some("Direct HANSI".to_string());
        slots.theme_present.high_ansi = true;
        themed.font_slots = Some(slots);
        assert!(!text_runs_mergeable(&first, &themed));
    }

    #[test]
    fn no_break_hyphen_does_not_merge_runs_that_differ_only_on_high_ansi() {
        let runs = parse_para(
            concat!(
                r#"<w:r><w:rPr><w:rFonts w:hAnsi="HANSI A"/></w:rPr><w:t>999</w:t></w:r>"#,
                r#"<w:r><w:rPr><w:rFonts w:hAnsi="HANSI B"/></w:rPr><w:noBreakHyphen/><w:t>99</w:t></w:r>"#,
            ),
            &RunFmt::default(),
            &StyleMap::parse(""),
        );
        let text: Vec<(&str, Option<&str>, bool)> = runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(run) => Some((
                    run.text.as_str(),
                    run.font_family_high_ansi.as_deref(),
                    run.no_break_before,
                )),
                _ => None,
            })
            .collect();
        assert_eq!(
            text,
            vec![
                ("999", Some("HANSI A"), false),
                ("-99", Some("HANSI B"), true),
            ]
        );
    }

    #[test]
    fn unresolved_theme_presence_suppresses_direct_faces_on_all_four_axes() {
        let fmt = RunFmt {
            font_family_ascii_direct: Some("Direct ASCII".to_string()),
            font_family_ascii_theme: Some("@theme:missingAscii".to_string()),
            font_family_high_ansi_direct: Some("Direct HANSI".to_string()),
            font_family_high_ansi_theme: Some("@theme:missingHAnsi".to_string()),
            font_family_east_asia_direct: Some("Direct EA".to_string()),
            font_family_east_asia_theme: Some("@theme:missingEA".to_string()),
            font_family_cs_direct: Some("Direct CS".to_string()),
            font_family_cs_theme: Some("@theme:missingCS".to_string()),
            ..RunFmt::default()
        };

        let slots =
            resolved_run_font_slots(&fmt, &ThemeColors::default()).expect("authored font slots");
        assert_eq!(slots.direct.ascii.as_deref(), Some("Direct ASCII"));
        assert_eq!(slots.direct.high_ansi.as_deref(), Some("Direct HANSI"));
        assert_eq!(slots.direct.east_asia.as_deref(), Some("Direct EA"));
        assert_eq!(slots.direct.complex_script.as_deref(), Some("Direct CS"));
        assert!(slots.theme_present.ascii);
        assert!(slots.theme_present.high_ansi);
        assert!(slots.theme_present.east_asia);
        assert!(slots.theme_present.complex_script);
        assert_eq!(slots.theme.ascii, None);
        assert_eq!(slots.theme.high_ansi, None);
        assert_eq!(slots.theme.east_asia, None);
        assert_eq!(slots.theme.complex_script, None);
        let wire = serde_json::to_value(&slots).expect("font slots serialize");
        assert_eq!(wire["themePresent"]["ascii"], true);
        assert_eq!(wire["themePresent"]["highAnsi"], true);
        assert_eq!(wire["themePresent"]["eastAsia"], true);
        assert_eq!(wire["themePresent"]["complexScript"], true);
    }

    // ECMA-376 §17.3.2.14: a fitText run renders at a MANUAL width, so merging
    // a plain noBreakHyphen run into it (or vice versa) would silently extend
    // the fixed-width region over glyphs that must lay out naturally. The
    // `text_runs_mergeable` gate must treat `fit_text_val`/`fit_text_id` like
    // every other formatting field.
    #[test]
    fn no_break_hyphen_does_not_merge_across_a_fit_text_change() {
        let base = RunFmt::default();
        let runs = parse_para(
            concat!(
                r#"<w:r><w:rPr><w:fitText w:val="2400" w:id="9"/></w:rPr><w:t>999</w:t></w:r>"#,
                r#"<w:r><w:noBreakHyphen/><w:t>99</w:t></w:r>"#,
            ),
            &base,
            &StyleMap::parse(""),
        );
        let texts: Vec<(&str, bool)> = runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some((t.text.as_str(), t.no_break_before)),
                _ => None,
            })
            .collect();
        assert_eq!(
            texts,
            vec![("999", false), ("-99", true)],
            "a fitText difference must block the noBreakHyphen merge — the \
             fixed-width \"999\" and the plain \"-99\" stay separate runs \
             without becoming a line-break opportunity"
        );
    }

    /// Pins the `"type"` discriminant every `DocRun` variant serializes to on
    /// the wire, so a `#[serde(rename_all = "camelCase")]` heuristic mismatch
    /// (like the `PTab` → `"pTab"` bug fixed alongside this test — serde
    /// treats a leading run of capitals, `PT`, as a single word and lowercases
    /// only the first letter) can never again silently diverge from the TS
    /// `DocRun` discriminant union (packages/docx/src/types.ts). If this test
    /// fails after adding/renaming a variant, update BOTH sides together.
    #[test]
    fn doc_run_wire_tags_match_ts_acquisition_discriminants() {
        let image = ImageRun {
            inline_object_font_facts: None,
            inline_position: None,
            inline_object_origin: None,
            inline_effect_extent: None,
            image_path: "word/media/image1.png".to_string(),
            mime_type: "image/png".to_string(),
            svg_image_path: None,
            src_rect: None,
            width_pt: 24.0,
            height_pt: 24.0,
            rotation: 0.0,
            flip_h: false,
            flip_v: false,
            anchor: false,
            anchor_x_pt: 0.0,
            anchor_y_pt: 0.0,
            anchor_x_from_margin: false,
            anchor_y_from_para: false,
            color_replace_from: None,
            duotone: None,
            blip_effects: Vec::new(),
            alpha: None,
            wrap_mode: None,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
            wrap_side: None,
            allow_overlap: true,
            anchor_x_align: None,
            anchor_y_align: None,
            anchor_x_relative_from: None,
            anchor_y_relative_from: None,
            anchor_acquisition: None,
            list_label: None,
            outline: None,
            geometry: None,
        };
        let cases: Vec<(DocRun, &str)> = vec![
            (DocRun::Text(Box::default()), "text"),
            (
                DocRun::AnchorHost(AnchorHostMetrics {
                    font_size: 11.0,
                    font_family: None,
                    font_family_east_asia: None,
                    bold: false,
                    italic: false,
                    anchor_occurrence_id: None,
                    list_label: None,
                }),
                "anchorHost",
            ),
            (DocRun::Image(Box::new(image)), "image"),
            (
                DocRun::UnavailableDrawing(Box::new(UnavailableDrawingRun {
                    inline_effect_extent: None,
                    resource_kind: UnavailableDrawingResourceKind::Image,
                    width_pt: 24.0,
                    height_pt: 24.0,
                    rotation: 0.0,
                    flip_h: false,
                    flip_v: false,
                    inline_position: None,
                    inline_object_font_facts: None,
                    anchor_acquisition: None,
                })),
                "unavailableDrawing",
            ),
            (
                DocRun::Break {
                    break_type: BreakType::Line,
                    clear: None,
                    font_facts: None,
                },
                "break",
            ),
            (DocRun::Field(Box::default()), "field"),
            (DocRun::Shape(Box::default()), "shape"),
            (
                DocRun::Math {
                    nodes: Vec::new(),
                    display: false,
                    font_size: 12.0,
                    jc: None,
                },
                "math",
            ),
            (
                DocRun::PTab {
                    alignment: "left".to_string(),
                    relative_to: "margin".to_string(),
                    leader: "none".to_string(),
                    font_size: 12.0,
                },
                "ptab",
            ),
        ];
        for (run, expected_tag) in cases {
            let value = serde_json::to_value(&run).expect("serialize DocRun");
            let actual_tag = value
                .get("type")
                .and_then(|t| t.as_str())
                .unwrap_or_else(|| panic!("missing \"type\" field: {value}"));
            assert_eq!(
                actual_tag, expected_tag,
                "DocRun wire tag mismatch — the TS public/internal acquisition \
                 boundary expects {expected_tag:?} but serde produced \
                 {actual_tag:?}; full JSON: {value}"
            );
        }
    }
}

/// Strict-conformance (ISO/IEC 29500 Strict) fixtures. These mirror ordinary
/// paragraph/run/hyperlink/math tests but declare the WordprocessingML,
/// relationships and math namespaces under the `http://purl.oclc.org/ooxml/...`
/// URIs that Office emits when a document is saved in Strict mode. They assert
/// the parser produces the SAME model it does for the Transitional equivalents —
/// proving `ooxml_common::ns` accepts both conformance classes.
///
/// The URIs are declared verbatim from the ECMA-376 5th edition Strict XML
/// Schema `targetNamespace` values. End-to-end validation against real
/// Office-authored Strict `.docx` files belongs to the QA11 public-conformance
/// corpus track; these synthetic fixtures cover the parser namespace matching.
#[cfg(test)]
mod strict_namespace_tests {
    use super::*;

    const W_STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    const R_STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const M_STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/math";

    fn text_runs(p: &DocParagraph) -> Vec<&TextRun> {
        p.runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.as_ref()),
                _ => None,
            })
            .collect()
    }

    /// Parse a `<w:p>` declared under the Strict w / r / m namespaces.
    fn parse_strict_p(inner: &str, rels: &HashMap<String, String>) -> DocParagraph {
        let xml = format!(
            r#"<w:p xmlns:w="{W_STRICT}" xmlns:r="{R_STRICT}" xmlns:m="{M_STRICT}">{inner}</w:p>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let mut field = FieldState::default();
        parse_paragraph(
            doc.root_element(),
            &style_map,
            &mut num_map,
            &media,
            &ChartMap::default(),
            rels,
            &theme,
            None,
            &mut field,
        )
    }

    // A Strict paragraph's run text and bold/italic direct formatting resolve
    // exactly as in a Transitional paragraph (element matching via `is_w_ns`,
    // attribute reads via `attr_w`).
    #[test]
    fn strict_run_bold_italic_text() {
        let p = parse_strict_p(
            r#"<w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>Hello Strict</w:t></w:r>"#,
            &HashMap::new(),
        );
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1, "one text run expected");
        assert_eq!(runs[0].text, "Hello Strict");
        assert!(runs[0].bold, "Strict <w:b/> ⇒ bold");
        assert!(runs[0].italic, "Strict <w:i/> ⇒ italic");
    }

    // A Strict `<w:hyperlink r:id>` resolves its URL through the relationships
    // map — exercising the Strict relationships namespace on the `r:id`
    // attribute (`attr_ns`).
    #[test]
    fn strict_hyperlink_rid_resolves() {
        let mut rels = HashMap::new();
        rels.insert("rId1".to_string(), "https://example.com/".to_string());
        let p = parse_strict_p(
            r#"<w:hyperlink r:id="rId1"><w:r><w:t>link</w:t></w:r></w:hyperlink>"#,
            &rels,
        );
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].text, "link");
        assert_eq!(
            runs[0].hyperlink.as_deref(),
            Some("https://example.com/"),
            "Strict r:id must resolve via relationships"
        );
        assert_eq!(
            runs[0].hyperlink_anchor, None,
            "an r:id-only link has no internal anchor"
        );
    }

    // ECMA-376 §17.16.23 — an anchor-only `<w:hyperlink w:anchor>` (internal
    // cross-reference / bookmark jump, no r:id) records the bookmark name in
    // `hyperlink_anchor` and leaves the external `hyperlink` URL unset.
    #[test]
    fn hyperlink_anchor_only_captured() {
        let p = parse_strict_p(
            r#"<w:hyperlink w:anchor="_Bookmark1"><w:r><w:t>jump</w:t></w:r></w:hyperlink>"#,
            &HashMap::new(),
        );
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].text, "jump");
        assert!(runs[0].is_link, "an anchor-only link is still a link");
        assert_eq!(
            runs[0].hyperlink, None,
            "anchor-only link carries no external URL"
        );
        assert_eq!(
            runs[0].hyperlink_anchor.as_deref(),
            Some("_Bookmark1"),
            "w:anchor must be captured as the internal target"
        );
    }

    // When a `<w:hyperlink>` carries BOTH r:id and w:anchor, the external URL
    // wins for `hyperlink` while the anchor is still recorded independently.
    #[test]
    fn hyperlink_rid_and_anchor_both_recorded() {
        let mut rels = HashMap::new();
        rels.insert("rId1".to_string(), "https://example.com/".to_string());
        let p = parse_strict_p(
            r#"<w:hyperlink r:id="rId1" w:anchor="_Bookmark1"><w:r><w:t>both</w:t></w:r></w:hyperlink>"#,
            &rels,
        );
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1);
        assert_eq!(
            runs[0].hyperlink.as_deref(),
            Some("https://example.com/"),
            "r:id (external) still wins for the URL"
        );
        assert_eq!(
            runs[0].hyperlink_anchor.as_deref(),
            Some("_Bookmark1"),
            "the anchor is recorded even when r:id is present"
        );
    }

    // A Strict display-math paragraph's per-instance justification (`m:jc`)
    // reaches the Math run — exercising the Strict math namespace on `m:val`.
    #[test]
    fn strict_omathpara_jc_reaches_run() {
        let p = parse_strict_p(
            r#"<m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>
               <m:oMath><m:r><m:t>α</m:t></m:r></m:oMath></m:oMathPara>"#,
            &HashMap::new(),
        );
        let jc = p.runs.iter().find_map(|r| match r {
            DocRun::Math { jc, .. } => Some(jc.clone()),
            _ => None,
        });
        assert_eq!(
            jc,
            Some(Some("left".to_string())),
            "Strict m:jc/@m:val must reach the Math run"
        );
    }
}

#[cfg(test)]
mod hyperlink_content_tests {
    use super::*;
    use crate::xml_util::W_NS;

    fn parse_p(inner: &str) -> DocParagraph {
        let xml = format!(r#"<w:p xmlns:w="{W_NS}">{inner}</w:p>"#);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let mut field = FieldState::default();
        parse_paragraph(
            doc.root_element(),
            &style_map,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            None,
            &mut field,
        )
    }

    fn texts(paragraph: &DocParagraph) -> Vec<(String, bool, Option<String>, Option<String>)> {
        paragraph
            .runs
            .iter()
            .enumerate()
            .filter_map(|(index, run)| match run {
                DocRun::Text(text) => Some((
                    text.text.clone(),
                    text.is_link,
                    text.hyperlink_anchor.clone(),
                    paragraph
                        .run_revisions
                        .get(index)
                        .cloned()
                        .flatten()
                        .map(|revision| revision.kind),
                )),
                _ => None,
            })
            .collect()
    }

    // EG_PContent inside §17.16.22: tracked changes, smart tags and fields in
    // a hyperlink keep their runs, their revisions and the link target.
    #[test]
    fn hyperlink_keeps_nested_revisions_and_wrappers() {
        let paragraph = parse_p(
            r#"<w:hyperlink w:anchor="target"><w:ins w:id="1" w:author="A"><w:r><w:t>INSERTED</w:t></w:r></w:ins><w:r><w:t>KEPT</w:t></w:r><w:del w:id="2" w:author="A"><w:r><w:delText>GONE</w:delText></w:r></w:del><w:smartTag w:uri="u" w:element="e"><w:r><w:t>TAG</w:t></w:r></w:smartTag></w:hyperlink><w:r><w:t>PLAIN</w:t></w:r>"#,
        );
        let link = Some("target".to_string());
        assert_eq!(
            texts(&paragraph),
            vec![
                (
                    "INSERTED".into(),
                    true,
                    link.clone(),
                    Some("insertion".into())
                ),
                ("KEPT".into(), true, link.clone(), None),
                ("GONE".into(), true, link.clone(), Some("deletion".into())),
                ("TAG".into(), true, link.clone(), None),
                ("PLAIN".into(), false, None, None),
            ]
        );
    }

    #[test]
    fn hyperlink_keeps_simple_and_complex_field_results_linked() {
        let paragraph = parse_p(
            r#"<w:hyperlink w:anchor="target">
                <w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>
                <w:r><w:fldChar w:fldCharType="begin"/><w:instrText>NUMPAGES</w:instrText>
                    <w:fldChar w:fldCharType="separate"/><w:t>2</w:t><w:fldChar w:fldCharType="end"/></w:r>
            </w:hyperlink>"#,
        );
        let [DocRun::Field(page), DocRun::Field(num_pages)] = paragraph.runs.as_slice() else {
            panic!("expected two field results, got {:?}", paragraph.runs);
        };
        for (field, fallback) in [(page, "1"), (num_pages, "2")] {
            assert_eq!(field.fallback_text, fallback);
            let wire = serde_json::to_value(field).unwrap();
            assert_eq!(wire["hyperlinkAnchor"], "target");
        }
    }

    #[test]
    fn hyperlink_child_does_not_merge_across_bookmark_targets() {
        let paragraph = parse_p(
            r#"<w:hyperlink w:anchor="first"><w:r><w:t>left</w:t></w:r></w:hyperlink>
            <w:hyperlink w:anchor="second"><w:smartTag w:uri="u" w:element="e">
                <w:r><w:noBreakHyphen/><w:t>right</w:t></w:r>
            </w:smartTag></w:hyperlink>"#,
        );
        assert_eq!(
            texts(&paragraph),
            vec![
                ("left".into(), true, Some("first".into()), None),
                ("-right".into(), true, Some("second".into()), None),
            ]
        );
    }

    // §17.5.1.3 inline customXml wraps paragraph content transparently.
    #[test]
    fn inline_custom_xml_keeps_its_runs() {
        let paragraph = parse_p(
            r#"<w:customXml w:element="e"><w:customXmlPr/><w:r><w:t>INNER</w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t>NEW</w:t></w:r></w:ins></w:customXml><w:r><w:t>AFTER</w:t></w:r>"#,
        );
        assert_eq!(
            texts(&paragraph),
            vec![
                ("INNER".into(), false, None, None),
                ("NEW".into(), false, None, Some("insertion".into())),
                ("AFTER".into(), false, None, None),
            ]
        );
    }
}
