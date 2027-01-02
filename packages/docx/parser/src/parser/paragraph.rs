//! Paragraph properties and the assembly of a paragraph.
use super::*;

#[cfg(test)]
#[allow(clippy::too_many_arguments)]
pub(super) fn parse_paragraph(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    table_style_id: Option<&str>,
    field: &mut FieldState,
) -> DocParagraph {
    let mut ignored_diagnostics = Vec::new();
    parse_paragraph_with_diagnostics(
        node,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        table_style_id,
        field,
        &mut ignored_diagnostics,
        true,
        true,
    )
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_paragraph_with_diagnostics(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    table_style_id: Option<&str>,
    field: &mut FieldState,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
    // The main-body story only; see `parse_paragraph_cond_at_depth_with_diagnostics`.
    auto_fill_shading_surface: bool,
    // See `parse_paragraph_cond_at_depth_with_diagnostics`.
    frame_cancellation: bool,
) -> DocParagraph {
    parse_paragraph_cond_at_depth_with_diagnostics(
        node,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        table_style_id,
        None,
        field,
        DepthGuard::root(),
        diagnostics,
        auto_fill_shading_surface,
        frame_cancellation,
    )
}

/// Parse a paragraph, optionally layering a table style's resolved conditional
/// formatting (§17.7.6, threaded from `parse_table`) as a base below the
/// paragraph/character styles and direct formatting (§17.7.2 ordering).
#[allow(clippy::too_many_arguments)]
pub(super) fn parse_paragraph_cond_at_depth(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    table_style_id: Option<&str>,
    cond: Option<&CondFmt>,
    field: &mut FieldState,
    depth: DepthGuard,
) -> DocParagraph {
    let mut ignored_diagnostics = Vec::new();
    parse_paragraph_cond_at_depth_with_diagnostics(
        node,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        table_style_id,
        cond,
        field,
        depth,
        &mut ignored_diagnostics,
        false,
        false,
    )
}

/// Whether the paragraph's own content holds what the topLinePunct layout
/// scope leaves out (`DocParagraph::top_line_punct_source_excluded`), wherever
/// it sits among the paragraph's runs (a field result, a hyperlink, a content
/// control, a revision):
/// - a positional tab: `w:ptab` (§17.3.3.23);
/// - field result text: a simple field (`w:fldSimple`, §17.16.19) or any part
///   of a complex field (`w:fldChar`, §17.16.18), whose cached result runs the
///   layout does not keep apart from ordinary runs.
///
/// The paragraphs of text boxes, drawings and embedded objects are not the
/// paragraph's content.
fn paragraph_source_excludes_top_line_punct(node: roxmltree::Node) -> bool {
    let mut stack: Vec<roxmltree::Node> = node.children().filter(|n| n.is_element()).collect();
    while let Some(item) = stack.pop() {
        match item.tag_name().name() {
            "ptab" | "fldSimple" | "fldChar" => return true,
            "pPr" | "rPr" | "drawing" | "pict" | "object" | "AlternateContent" | "txbxContent" => {}
            _ => stack.extend(item.children().filter(|n| n.is_element())),
        }
    }
    false
}

/// Whether the paragraph ends a section (§17.6.17) and holds nothing but its
/// mark. ECMA-376 does not say that such a paragraph differs from any other
/// empty one, but Word shows nothing of it: no number or picture bullet, no
/// border and no shading, and the next paragraph of the list takes the number
/// it would have had. An empty paragraph that ends no section keeps them all.
/// Windows Word 16.0 PDF exports: number, picture bullet, box border and
/// shading, each without a page break, with pageBreakBefore and after a page
/// break (mode 15, all but the picture bullet also mode 14); continuous and
/// evenPage starts. An empty run, a run with properties only, empty text, a
/// bookmark and a layout-cache hint leave the mark alone; hidden text, a space,
/// a tab, a break and a floating picture do not. After a table, and where the
/// mark is all of its section, Word keeps the shading only; it is left out here
/// too.
fn section_end_mark_alone(paragraph: roxmltree::Node) -> bool {
    body_block_section_properties(paragraph).is_some()
        && paragraph
            .children()
            .filter(|child| child.is_element())
            .all(|child| {
                is_w_ns(child.tag_name().namespace())
                    && match child.tag_name().name() {
                        "pPr" | "bookmarkStart" | "bookmarkEnd" | "proofErr" | "permStart"
                        | "permEnd" => true,
                        "r" => child
                            .children()
                            .filter(|item| item.is_element())
                            .all(|item| {
                                is_w_ns(item.tag_name().namespace())
                                    && match item.tag_name().name() {
                                        "rPr" | "lastRenderedPageBreak" => true,
                                        "t" => item.text().is_none_or(str::is_empty),
                                        _ => false,
                                    }
                            }),
                        _ => false,
                    }
            })
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_paragraph_cond_at_depth_with_diagnostics(
    node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    table_style_id: Option<&str>,
    cond: Option<&CondFmt>,
    field: &mut FieldState,
    depth: DepthGuard,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
    // True only for a main-body-story paragraph (not a header, footer, note,
    // table cell or text box):
    // the one context where `shading_over_auto_fill` is measured.
    auto_fill_shading_surface: bool,
    // True only for a main-body paragraph outside tables and text boxes, the
    // one context Word controls measured a frame that restores every default
    // (#2618 / #2626 C5, C9). Elsewhere, e.g. a table cell paragraph carrying
    // a row frame, the authored frame is kept as on main.
    frame_cancellation: bool,
) -> DocParagraph {
    let field_open_at_start = !field.stack.is_empty();
    // Get style ID from pPr/pStyle. When absent, resolve_para falls back to the
    // paragraph style marked w:default="1" via StyleMap::default_para_style_id.
    let ppr_node = child_w(node, "pPr");
    let explicit_style_id = ppr_node
        .and_then(|p| child_w(p, "pStyle"))
        .and_then(|s| attr_w(s, "val"));

    // Resolve base formatting from style (incl. table-style conditional rPr/pPr).
    let (mut base_para, mut base_run) =
        style_map.resolve_para_cond(explicit_style_id.as_deref(), table_style_id, cond);
    let paragraph_style = style_map.resolve_paragraph_style_layer(explicit_style_id.as_deref());
    let direct_numbering = ppr_node.and_then(|ppr| child_w(ppr, "numPr")).is_some();

    // Apply direct paragraph formatting overrides.
    //
    // ECMA-376 §17.3.1.29: a paragraph's *direct* `pPr/rPr` is the run formatting
    // of the PARAGRAPH MARK GLYPH only ("there is no run saved for the paragraph
    // mark itself"). It is NOT a run default for the paragraph's content — content
    // runs inherit their formatting from the paragraph style's rPr (§17.7.2), the
    // character style, and their own direct rPr. So we must NOT fold the direct
    // pPr/rPr into the content-inheritance `base_run`: doing so let a TOC entry's
    // paragraph-mark `<w:b w:val="0"/>` / `<w:i w:val="0"/>` strip the TOC1/TOC2
    // style's bold/italic from the visible entry text, dot leader and page number
    // (sample-11 p6 ToC, reports #5/#6).
    //
    // The mark rPr still matters for an EMPTY paragraph, whose height comes from
    // the mark glyph. We keep it in a separate `mark_run` used only for the
    // `default_font_*` (empty-paragraph) metrics below.
    let mut mark_run = base_run.clone();
    let direct_para = ppr_node.map(parse_para_fmt).unwrap_or_default();
    // Style-chain tabs before the direct layer: a numbering level's tabs enter
    // the cascade between them (see `tab_stops` below).
    if let Some(ppr) = ppr_node {
        // Layer the paragraph's DIRECT pPr over its resolved style. Reuse the
        // canonical style-cascade merge (`apply_para`) so the two paths can never
        // drift: an earlier hand-written copy here omitted para_borders / shading /
        // pageBreakBefore / contextualSpacing / keepNext / keepLines / widowControl,
        // dropping every DIRECT pBdr (sample-14's full-width references rule).
        apply_direct_para(&mut base_para, &direct_para);
        if let Some(rpr) = child_w(ppr, "rPr") {
            let direct_run = parse_run_fmt(rpr);
            apply_run(&mut mark_run, &direct_run);
        }
    }
    if section_end_mark_alone(node) {
        base_para.num_id = None;
        base_para.para_borders = None;
        base_para.shading = None;
    }

    let alignment = base_para
        .alignment
        .as_deref()
        .map(normalize_align)
        .unwrap_or("left")
        .to_string();
    let space_before = base_para.space_before.unwrap_or(0.0);
    let space_after = base_para.space_after.unwrap_or(0.0);
    let line_spacing = base_para.line_spacing_val.map(|v| LineSpacing {
        value: v,
        rule: base_para
            .line_spacing_rule
            .clone()
            .unwrap_or_else(|| "auto".to_string()),
        explicit: base_para.line_spacing_explicit.unwrap_or(false),
    });

    // Numbering — extract level data before advancing counter (avoids borrow conflict)
    let numbering = if let (Some(num_id), Some(num_level)) = (base_para.num_id, base_para.num_level)
    {
        if num_id != 0 {
            resolve_numbering_marker(
                num_map,
                num_id,
                num_level,
                &mark_run,
                base_para.bidi == Some(true),
                ppr_node,
                theme,
            )
            .map(Box::new)
        } else {
            None
        }
    } else {
        None
    };

    // Resolve the numbering level once; it backs all three indent axes below.
    let level = numbering
        .as_ref()
        .and_then(|num| num_map.get_level(num.num_id, num.level));
    // Boxed: ParaFmt is large, and this frame recurses.
    let list_style_indents =
        level.map(|_| Box::new(style_map.resolve_list_style_indents(explicit_style_id.as_deref())));

    // A level's framePr joins the frame cascade at the same layer as its
    // indents and tabs (§17.7.2: style-origin numbering below the paragraph
    // style, directly selected numbering above it, direct pPr last). Windows
    // Word 16.0 frames every paragraph of a level whose pPr has
    // `<w:framePr w:hAnchor="page" w:x="720"/>`, with or without its own
    // framePr (#2626 control C8). Only paragraphs of such a level re-resolve.
    if let Some(level_frame) = level.and_then(|l| l.frame_pr.as_deref()) {
        base_para.frame_pr = level_frame_cascade(
            style_map,
            explicit_style_id.as_deref(),
            &paragraph_style,
            table_style_id,
            cond,
            level_frame,
            direct_numbering,
            &direct_para,
        );
    }
    // Frame cancellation skips every numbered paragraph (a non-zero numId
    // from any layer, or a resolved marker): no Word control measured a
    // cancelling form under numbering, so such a frame is kept.
    let numbered_paragraph = frame_cancellation
        && !style_map.doc_default_frame()
        && base_para.frame_cancels()
        && (numbering.is_some() || base_para.num_id.is_some_and(|num_id| num_id != 0));

    // Indent precedence (ECMA-376 §17.7.2 style hierarchy + §§17.7.8.1,
    // 17.9.22) depends on where numPr originated. Style-origin numbering is
    // applied before the paragraph style; direct numPr and its associated level
    // properties are part of the final direct-formatting layer. Direct w:ind is
    // always last. Resolve each axis independently.
    //
    // The numbering parser retains a legacy depth fallback for levels without
    // authored w:ind. That non-normative fallback is used only after every real
    // style layer, so it cannot overwrite document/table/paragraph formatting.
    // A plain paragraph keeps its style/direct (base) ind.
    let unnumbered = (base_para.num_id == Some(0)).then(|| {
        Box::new(unnumbered_indents(
            &direct_para,
            direct_numbering,
            style_map,
            explicit_style_id.as_deref(),
        ))
    });
    let (indent_left, indent_first, indent_right) =
        if let Some((l, list_style_indents)) = level.zip(list_style_indents.as_deref()) {
            resolve_numbered_indent_axes(
                &direct_para,
                list_style_indents,
                &base_para,
                l,
                direct_numbering,
            )
        } else if let Some(unnumbered) = &unnumbered {
            // §17.9.18: numId 0 removes the numbering.
            (
                unnumbered.indent_left.unwrap_or(0.0),
                unnumbered.indent_first.unwrap_or(0.0),
                unnumbered.indent_right.unwrap_or(0.0),
            )
        } else {
            (
                base_para.indent_left.unwrap_or(0.0),
                base_para.indent_first.unwrap_or(0.0),
                base_para.indent_right.unwrap_or(0.0),
            )
        };
    // Owned before the runs are parsed: `level` borrows the numbering map.
    let numbered_chars = level
        .zip(list_style_indents.as_deref())
        .map(|(l, list_style_indents)| {
            numbered_character_indents(
                &direct_para,
                list_style_indents,
                &base_para,
                l,
                direct_numbering,
            )
        });

    // `shading_over_auto_fill` (styles.rs) paints only on the measured
    // surface: a body-story paragraph, and its runs when the paragraph itself
    // shows no shading beneath them.
    if auto_fill_shading_surface {
        base_para.shading = base_para
            .shading_surface
            .displayed(base_para.shading.as_ref());
    }
    base_run.auto_fill_shading_surface = auto_fill_shading_surface && base_para.shading.is_none();

    // Parse runs
    let mut runs = vec![];
    let mut run_revisions = vec![];
    let mut complex_field_boundaries = vec![];
    let mut comment_marks = vec![];
    let source = source_element(node);
    let mut origins = source.map(|_| Vec::new());
    parse_para_content(
        node,
        &base_run,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        &mut runs,
        &mut run_revisions,
        &mut complex_field_boundaries,
        &mut comment_marks,
        &mut origins,
        None,
        None,
        field,
        depth,
        DepthGuard::root(),
        diagnostics,
    );
    omit_repeated_line_break_fonts(&mut runs);
    // Revision-free paragraphs are the common case. Keep the aligned sidecar
    // only when at least one run actually carries §17.13.5 provenance; an
    // all-None vector would otherwise inflate JSON and force TS normalization
    // to clone every ordinary paragraph and run.
    if run_revisions.iter().all(Option::is_none) {
        run_revisions.clear();
    }

    let (indent_left, indent_first, indent_right) = resolve_character_unit_indents(
        numbered_chars
            .as_ref()
            .or(unnumbered.as_deref())
            .unwrap_or(&base_para),
        (indent_left, indent_first, indent_right),
        first_character_font_size_pt(&runs)
            .unwrap_or_else(|| mark_run.font_size.unwrap_or(DEFAULT_FONT_SIZE)),
        style_map,
    );

    // ECMA-376 §17.13.6.2 — bookmark destinations that start inside this
    // paragraph. A `<w:bookmarkStart w:name>` can sit directly under `<w:p>` or
    // be nested (inside a hyperlink / smartTag / sdt), so scan descendants. The
    // name is what a `<w:hyperlink w:anchor>` internal link points at; the TS
    // side maps each name to the page this paragraph lands on. Duplicate names
    // across a run pair (`bookmarkStart`/`bookmarkEnd`) can't occur here — only
    // `bookmarkStart` carries a name — but de-dup within the paragraph anyway so
    // a malformed doc that repeats a name doesn't bloat the list.
    let mut bookmarks: Vec<String> = Vec::new();
    let mut seen_bookmarks = HashSet::new();
    for d in node.descendants() {
        if d.tag_name().name() == "bookmarkStart" && is_w_ns(d.tag_name().namespace()) {
            if let Some(name) = attr_w(d, "name") {
                if !name.is_empty() && seen_bookmarks.insert(name.clone()) {
                    bookmarks.push(name);
                }
            }
        }
    }

    // NOTE: We do NOT force display-math paragraphs to center here. The math
    // block's justification (ECMA-376 §22.1.2.88 `m:jc` / §22.1.2.30 `m:defJc`)
    // is a concept independent of the paragraph's text `w:jc`; it is resolved by
    // the renderer from the per-instance `jc` on the Math run and the document
    // default `mathDefJc` (spec default `centerGroup`). The paragraph alignment
    // stays its natural text value (e.g. Tabletext = left).

    // A numbering level's pPr tabs (§17.9.6) take the same layer as its
    // indents (resolve_numbered_indent_axes), in the §17.7.2 order: document
    // defaults and table formatting, then style-origin numbering, then the
    // paragraph style, then directly selected numbering, then direct pPr. Each
    // layer's clears remove lower stops at their positions.
    let level_tabs = numbering
        .as_ref()
        .and_then(|num| num_map.get_level(num.num_id, num.level))
        .and_then(|l| l.tab_stops.clone());
    let tab_stops = match level_tabs.as_deref() {
        Some(level_tabs) => {
            let layer = |base: Vec<(f64, String, String)>, fmt: &ParaFmt| {
                let kept: Vec<_> = base
                    .into_iter()
                    .filter(|(pos, _, _)| fmt.tab_clears.iter().all(|c| (c - pos).abs() > 0.05))
                    .collect();
                match &fmt.tab_stops {
                    Some(stops) => merge_tab_stops(&kept, stops),
                    None => kept,
                }
            };
            let lower = style_map.resolve_para_below_style(table_style_id, cond);
            let lower_tabs = lower.tab_stops.clone().unwrap_or_default();
            let with_style_and_level = if direct_numbering {
                merge_tab_stops(&layer(lower_tabs, &paragraph_style), level_tabs)
            } else {
                layer(merge_tab_stops(&lower_tabs, level_tabs), &paragraph_style)
            };
            match &direct_para.tab_stops {
                Some(direct) => merge_tab_stops(&with_style_and_level, direct),
                None => with_style_and_level,
            }
        }
        None => base_para.tab_stops.clone().unwrap_or_default(),
    };
    let tab_stops = tab_stops
        .into_iter()
        .map(|(pos, alignment, leader)| TabStop {
            pos,
            alignment,
            leader,
        })
        .collect();

    let origin = source
        .zip(origins)
        .map(|(element, runs)| Box::new(ParagraphOrigin { element, runs }));
    DocParagraph {
        origin,
        // [MS-DOCX] §2.6.2.3 — preserve the authored identifier exactly. It is
        // part-local identity, not formatting, so style resolution does not
        // participate and an absent attribute remains absent.
        paragraph_id: attr_w14(node, "paraId"),
        alignment,
        indent_left,
        indent_right,
        indent_first,
        space_before,
        space_after,
        before_autospacing: base_para.before_autospacing,
        after_autospacing: base_para.after_autospacing,
        line_spacing,
        numbering,
        no_hanging_indent_tab: false,
        justified_compression: false,
        line_extra_above: false,
        indents_from_floats: false,
        tab_stops,
        runs,
        run_revisions,
        complex_field_boundaries,
        measured_text: false,
        break_line_spaces: false,
        heading_parts: None,
        bookmarks,
        bookmarks_before: Vec::new(),
        comment_marks,
        shading: base_para.shading.clone(),
        page_break_before: base_para.page_break_before.unwrap_or(false),
        contextual_spacing: base_para.contextual_spacing.unwrap_or(false),
        // ECMA-376 §17.3.1.15: off unless a style or the paragraph turns it on.
        // An outline level (§17.3.1.20) does not affect the layout.
        keep_next: base_para.keep_next.unwrap_or(false),
        keep_lines: base_para.keep_lines.unwrap_or(false),
        // ECMA-376 §17.3.1.29 + §17.3.2.41 — the paragraph mark's resolved
        // `w:vanish`. `mark_run` is the mark-glyph run formatting (style chain +
        // direct pPr/rPr), the same source that already feeds `default_font_size`
        // and that the run stripper reads. An inkless paragraph with a vanished
        // mark is not displayed in the normal/print view, so the renderer
        // collapses it to zero height.
        mark_vanish: mark_run.vanish.unwrap_or(false),
        mark_spec_vanish: mark_run.spec_vanish.unwrap_or(false),
        // ECMA-376 §17.3.1.44: widowControl defaults to true when absent.
        // `resolve_para_cond` has set it for a paragraph without a style.
        widow_control: base_para.widow_control.unwrap_or(true),
        // ECMA-376 §17.3.1.21: omission is explicitly equivalent to true.
        overflow_punct: base_para.overflow_punct.unwrap_or(true),
        // ECMA-376 §17.3.1.43: never specified in the hierarchy means off.
        top_line_punct: base_para.top_line_punct.unwrap_or(false),
        // A paragraph that starts inside a complex field carried over from an
        // earlier paragraph holds that field's result text too.
        top_line_punct_source_excluded: base_para.top_line_punct.unwrap_or(false)
            && (field_open_at_start || paragraph_source_excludes_top_line_punct(node)),
        // ECMA-376 §17.3.1.2-3: omission means automatic spacing is on; only a
        // resolved `false` is carried so default paragraphs serialize unchanged.
        auto_space_de: base_para.auto_space_de.filter(|enabled| !enabled),
        auto_space_dn: base_para.auto_space_dn.filter(|enabled| !enabled),
        // ECMA-376 §17.3.1.45: omission means wordWrap is on.
        word_wrap: base_para.word_wrap.filter(|enabled| !enabled),
        // §17.3.1.16: retain the resolved fact for hanging-policy admission.
        kinsoku: base_para.kinsoku.filter(|enabled| !enabled),
        ends_at_hard_break: None,
        continues_paragraph: None,
        // ECMA-376 §17.3.1.1: omission resolves through the paragraph style
        // hierarchy and ultimately defaults to true.
        adjust_right_ind: base_para.adjust_right_ind.unwrap_or(true),
        borders: base_para.para_borders.clone(),
        style_id: explicit_style_id
            .clone()
            .or_else(|| Some(default_paragraph_style_id(style_map))),
        // Empty-paragraph metrics come from the paragraph-mark glyph, whose
        // formatting is the direct `pPr/rPr` (§17.3.1.29) layered over the style
        // chain — i.e. `mark_run`, not the content `base_run`.
        default_font_size: mark_run.font_size,
        // Resolve the paragraph's default font the same way runs do (ascii
        // first, then eastAsia, through theme refs) so empty paragraphs can be
        // sized with the intended font's line metrics.
        default_font_family: theme
            .resolve_font_ref(mark_run.font_family_ascii.clone())
            .or_else(|| theme.resolve_font_ref(mark_run.font_family_east_asia.clone())),
        default_font_family_east_asia: theme
            .resolve_font_ref(mark_run.font_family_east_asia.clone()),
        paragraph_mark_font_facts: Some(RunFontFacts {
            position: mark_run.position.filter(|&position| position != 0.0),
            ..resolved_run_font_facts(&mark_run, theme)
        }),
        // §17.3.1.29 — the mark's resolved color from the SAME `mark_run`
        // chain as `default_font_size` (direct pPr/rPr → pStyle chain →
        // docDefaults; an explicit auto already collapsed to None). Word
        // layers the numbering level rPr (§17.9.24) over these mark run
        // properties, so this is the marker-color fallback when the level
        // rPr names no color.
        paragraph_mark_color: mark_run.color.clone(),
        outline_level: base_para.outline_level,
        // ECMA-376 §17.3.1.6 — RTL paragraph flag resolved through the style
        // chain + direct pPr. The renderer reads it as the paragraph base
        // direction for the UAX#9 reordering and alignment-edge passes.
        bidi: base_para.bidi,
        // ECMA-376 §17.3.1.32 — when explicitly off, the renderer skips docGrid
        // line snapping for this paragraph (e.g. footnote text).
        snap_to_grid: base_para.snap_to_grid,
        // ECMA-376 §17.3.1.11 — text-frame / drop-cap properties, resolved
        // through the style chain. Some ⇒ paragraph is part of a text frame.
        frame_pr: base_para
            .resolved_frame_pr(
                !frame_cancellation || style_map.doc_default_frame() || numbered_paragraph,
                style_map.zero_frame_y_is_inline,
            )
            .map(Box::new),
        paragraph_typography_acquisition: base_para.paragraph_typography.clone(),
    }
}

/// The paragraph a style separator (§17.3.2.36) makes of two; `head` may be
/// made of several. The specification only says that the mark does not end the
/// first one for display; which properties the one paragraph has is
/// `word-style-separator-paragraph` in the renderer compatibility inventory.
pub(super) fn join_separated_paragraph(mut head: DocParagraph, rest: DocParagraph) -> DocParagraph {
    let runs = head.runs.len();
    let part = |paragraph: &DocParagraph, end| HeadingPart {
        end,
        level: paragraph.outline_level,
        paragraph_id: paragraph.paragraph_id.clone(),
    };
    let mut parts = head
        .heading_parts
        .take()
        .unwrap_or_else(|| vec![part(&head, runs)]);
    parts.push(part(&rest, runs + rest.runs.len()));
    head.heading_parts = Some(parts);
    if !(head.run_revisions.is_empty() && rest.run_revisions.is_empty()) {
        head.run_revisions.resize(runs, None);
        head.run_revisions.extend(rest.run_revisions);
        head.run_revisions.resize(runs + rest.runs.len(), None);
    }
    if let (Some(origin), Some(mut added)) = (&mut head.origin, rest.origin) {
        added.renumber(|run| Some(run + runs));
        origin.runs.append(&mut added.runs);
    }
    head.runs.extend(rest.runs);
    head.complex_field_boundaries
        .extend(rest.complex_field_boundaries.into_iter().map(|boundary| {
            ComplexFieldBoundaryWire {
                run_index: boundary.run_index + runs,
                ..boundary
            }
        }));
    head.comment_marks
        .extend(rest.comment_marks.into_iter().map(|mark| DocxCommentMark {
            run_index: mark.run_index + runs as u32,
            ..mark
        }));
    head.bookmarks.extend(rest.bookmarks);
    DocParagraph {
        line_spacing: rest.line_spacing,
        space_after: rest.space_after,
        after_autospacing: rest.after_autospacing,
        keep_next: rest.keep_next,
        mark_vanish: rest.mark_vanish,
        mark_spec_vanish: rest.mark_spec_vanish,
        default_font_size: rest.default_font_size,
        default_font_family: rest.default_font_family,
        default_font_family_east_asia: rest.default_font_family_east_asia,
        paragraph_mark_font_facts: rest.paragraph_mark_font_facts,
        top_line_punct_source_excluded: head.top_line_punct_source_excluded
            || (head.top_line_punct && rest.top_line_punct_source_excluded),
        ..head
    }
}

// ===== Helpers =====

pub(super) fn normalize_align(s: &str) -> &str {
    match s {
        // "both" = justified with last line left-aligned (default Word justify).
        // "distribute" = justified including last line (CJK Distribute).
        // Keep them distinct so the renderer can decide whether to stretch
        // the last line. Legacy "justify" maps to the same behavior as "both".
        "both" | "justify" => "justify",
        "distribute" => "distribute",
        // ECMA-376 §17.18.44 ST_Jc — the Arabic kashida variants and the Thai
        // distribute variant are FULL-justification values the renderer handles
        // (bidi-line.ts resolveAlignEdge/jcIsFullyJustified, plus the kashida
        // U+0640 tatweel elongation path). Pass them through VERBATIM: collapsing
        // them to "left" here (the old fallback) stranded a real kashida/Thai
        // paragraph at left alignment, never reaching justification at all.
        "lowKashida" | "mediumKashida" | "highKashida" => s,
        "thaiDistribute" => "thaiDistribute",
        "right" | "end" => "right",
        "center" => "center",
        "start" | "left" => "left",
        _ => "left",
    }
}

#[cfg(test)]
mod normalize_align_tests {
    use super::normalize_align;

    #[test]
    fn justify_family_passes_through() {
        assert_eq!(normalize_align("both"), "justify");
        assert_eq!(normalize_align("justify"), "justify");
        assert_eq!(normalize_align("distribute"), "distribute");
    }

    #[test]
    fn kashida_and_thai_are_preserved_for_the_renderer() {
        // ECMA-376 §17.18.44 — these must NOT collapse to "left"; the renderer
        // resolves them (kashida => U+0640 tatweel elongation; thaiDistribute =>
        // last-line-stretching justification).
        assert_eq!(normalize_align("lowKashida"), "lowKashida");
        assert_eq!(normalize_align("mediumKashida"), "mediumKashida");
        assert_eq!(normalize_align("highKashida"), "highKashida");
        assert_eq!(normalize_align("thaiDistribute"), "thaiDistribute");
    }

    #[test]
    fn logical_and_unknown_edges() {
        assert_eq!(normalize_align("start"), "left");
        assert_eq!(normalize_align("left"), "left");
        assert_eq!(normalize_align("end"), "right");
        assert_eq!(normalize_align("right"), "right");
        assert_eq!(normalize_align("center"), "center");
        assert_eq!(normalize_align("bogus"), "left");
    }
}

#[cfg(test)]
mod paragraph_identity_tests {
    use super::*;
    use crate::xml_util::{W14_NS, W_NS};

    fn parse_p(attributes: &str) -> DocParagraph {
        let xml = format!(
            r#"<w:p xmlns:w="{w}" xmlns:w14="{w14}" {attributes}><w:r><w:t>text</w:t></w:r></w:p>"#,
            w = W_NS,
            w14 = W14_NS,
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let mut field = FieldState::default();
        parse_paragraph(
            doc.root_element(),
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            None,
            &mut field,
        )
    }

    #[test]
    fn paragraph_preserves_w14_para_id_for_stable_source_addressing() {
        assert_eq!(
            parse_p(r#"w14:paraId="1A2b3C4d""#).paragraph_id.as_deref(),
            Some("1A2b3C4d")
        );
        assert_eq!(parse_p("").paragraph_id, None);
    }
}

#[cfg(test)]
mod para_mark_rpr_tests {
    use super::*;
    use crate::xml_util::W_NS;

    #[test]
    fn vertical_alignment_baseline_cascades_in_dom_and_streamed_parsers() {
        use std::io::{Cursor, Write};

        let styles = format!(
            r#"<w:styles xmlns:w="{W_NS}">
              <w:docDefaults><w:rPrDefault><w:rPr>
                <w:vertAlign w:val="superscript"/><w:position w:val="4"/>
              </w:rPr></w:rPrDefault></w:docDefaults>
              <w:style w:type="paragraph" w:styleId="Raised"><w:rPr>
                <w:vertAlign w:val="superscript"/>
              </w:rPr></w:style>
              <w:style w:type="paragraph" w:styleId="Plain"><w:rPr>
                <w:vertAlign w:val="baseline"/>
              </w:rPr></w:style>
              <w:style w:type="character" w:styleId="Lowered"><w:rPr>
                <w:vertAlign w:val="subscript"/>
              </w:rPr></w:style>
              <w:style w:type="character" w:styleId="Reset">
                <w:basedOn w:val="Lowered"/>
                <w:rPr><w:vertAlign w:val="baseline"/></w:rPr>
              </w:style>
            </w:styles>"#
        );
        let document = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body>
              <w:p><w:pPr><w:pStyle w:val="Raised"/>
                <w:rPr><w:vertAlign w:val="baseline"/></w:rPr>
              </w:pPr>
                <w:r><w:rPr><w:vertAlign w:val="baseline"/></w:rPr><w:t>direct reset</w:t></w:r>
                <w:r><w:t>inherited despite mark reset</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Lowered"/></w:rPr><w:t>character script</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Lowered"/><w:vertAlign w:val="baseline"/></w:rPr><w:t>direct over character</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Reset"/></w:rPr><w:t>character reset</w:t></w:r>
              </w:p>
              <w:p><w:pPr><w:pStyle w:val="Plain"/></w:pPr>
                <w:r><w:t>paragraph reset</w:t></w:r>
                <w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t>direct script</w:t></w:r>
              </w:p>
            </w:body></w:document>"#
        );
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        write_test_content_types(&mut writer);
        for (path, xml) in [("word/document.xml", document), ("word/styles.xml", styles)] {
            writer
                .start_file(path, zip::write::SimpleFileOptions::default())
                .unwrap();
            writer.write_all(xml.as_bytes()).unwrap();
        }
        let bytes = writer.finish().unwrap().into_inner();
        for document in [
            parse_from_bytes(&bytes).unwrap(),
            parse_from_bytes_streamed_with_limits(&bytes, None, None, "vert-align-test").unwrap(),
        ] {
            let actual: Vec<_> = document
                .body
                .iter()
                .filter_map(|element| match element {
                    BodyElement::Paragraph(paragraph) => Some(&paragraph.runs),
                    _ => None,
                })
                .flatten()
                .filter_map(|run| match run {
                    DocRun::Text(run) => Some(run),
                    _ => None,
                })
                .map(|run| {
                    let typography = run.typography_acquisition.as_ref().unwrap();
                    assert_eq!(
                        typography.vertical_align.status,
                        TypographyValueStatusWire::Valid
                    );
                    assert_eq!(typography.vertical_align.value, run.vert_align);
                    assert_eq!(run.position, Some(2.0));
                    assert_eq!(typography.position_pt.value, Some(2.0));
                    (run.text.as_str(), run.vert_align.as_deref())
                })
                .collect();
            assert_eq!(
                actual,
                [
                    ("direct reset", None),
                    ("inherited despite mark reset", Some("super")),
                    ("character script", Some("sub")),
                    ("direct over character", None),
                    ("character reset", None),
                    ("paragraph reset", None),
                    ("direct script", Some("sub")),
                ]
            );
        }
    }

    /// Style map with a paragraph style `Bolded` (basedOn Normal) whose direct
    /// `<w:rPr>` turns bold on, and `Italicized` whose `<w:rPr>` turns italic on
    /// — mirroring sample-11's TOC1/TOC2.
    fn style_map() -> StyleMap {
        let xml = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                <w:name w:val="Normal"/>
              </w:style>
              <w:style w:type="paragraph" w:styleId="Bolded">
                <w:name w:val="Bolded"/><w:basedOn w:val="Normal"/>
                <w:rPr><w:b/></w:rPr>
              </w:style>
              <w:style w:type="paragraph" w:styleId="Italicized">
                <w:name w:val="Italicized"/><w:basedOn w:val="Normal"/>
                <w:rPr><w:i/></w:rPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        StyleMap::parse(&xml)
    }

    fn parse_p(inner: &str, sm: &StyleMap) -> DocParagraph {
        let xml = format!(r#"<w:p xmlns:w="{w}">{inner}</w:p>"#, w = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let mut field = FieldState::default();
        parse_paragraph(
            doc.root_element(),
            sm,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            None,
            &mut field,
        )
    }

    fn first_text(p: &DocParagraph) -> &TextRun {
        p.runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t.as_ref()),
                _ => None,
            })
            .expect("a text run")
    }

    // ECMA-376 §17.3.1.29 + §17.7.2: a paragraph's *direct* `pPr/rPr` formats the
    // PARAGRAPH MARK GLYPH only — it is NOT a run default for content. A content
    // run with no own bold toggle must inherit the paragraph style's `<w:b/>`,
    // even though the paragraph-mark rPr explicitly turns bold OFF. (sample-11 p6
    // TOC1 report #5: the entry text/leader/page number stay bold.)
    #[test]
    fn para_mark_bold_off_does_not_strip_style_bold_from_content() {
        let sm = style_map();
        let p = parse_p(
            r#"<w:pPr><w:pStyle w:val="Bolded"/><w:rPr><w:b w:val="0"/></w:rPr></w:pPr>
               <w:r><w:t>entry</w:t></w:r>"#,
            &sm,
        );
        assert!(first_text(&p).bold, "content inherits TOC-style bold");
    }

    // §17.3.1.29 + §17.7.2: same for italic (sample-11 p6 TOC2 report #6).
    #[test]
    fn para_mark_italic_off_does_not_strip_style_italic_from_content() {
        let sm = style_map();
        let p = parse_p(
            r#"<w:pPr><w:pStyle w:val="Italicized"/><w:rPr><w:i w:val="0"/></w:rPr></w:pPr>
               <w:r><w:t>entry</w:t></w:r>"#,
            &sm,
        );
        assert!(first_text(&p).italic, "content inherits TOC-style italic");
    }

    // §17.3.2.30 — a content run that DIRECTLY sets a toggle still wins; the
    // paragraph-mark change is irrelevant either way. Guards against a fix that
    // would instead ignore direct run rPr.
    #[test]
    fn direct_run_bold_off_still_wins_over_style() {
        let sm = style_map();
        let p = parse_p(
            r#"<w:pPr><w:pStyle w:val="Bolded"/></w:pPr>
               <w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>entry</w:t></w:r>"#,
            &sm,
        );
        assert!(
            !first_text(&p).bold,
            "a direct run b=0 overrides the paragraph style bold"
        );
    }

    // §17.3.2.44 — a webHidden run (TOC page numbers, dot-leader tabs) renders in
    // the normal/print view. It must NOT be dropped as if it were §17.3.2.41
    // vanish. Here the page-number-like run survives parsing.
    #[test]
    fn web_hidden_run_survives_in_print_layout() {
        let sm = style_map();
        let p = parse_p(
            r#"<w:pPr><w:pStyle w:val="Bolded"/></w:pPr>
               <w:r><w:rPr><w:webHidden/></w:rPr><w:t>7</w:t></w:r>"#,
            &sm,
        );
        let t = first_text(&p);
        assert_eq!(t.text, "7");
        assert!(
            t.bold,
            "the webHidden page number still inherits style bold"
        );
    }

    // ECMA-376 §17.3.1.29 + §17.3.2.41 — a `<w:vanish/>` on the paragraph-mark
    // rPr is captured on `mark_vanish`, so the renderer can collapse an inkless
    // vanished-mark paragraph to zero height in the normal/print view (issue
    // #868: a run of empty vanished ListParagraphs otherwise forced an extra
    // page). Absent ⇒ false.
    #[test]
    fn para_mark_vanish_is_captured() {
        let sm = style_map();
        let hidden = parse_p(r#"<w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>"#, &sm);
        assert!(
            hidden.mark_vanish,
            "an empty paragraph's vanished mark is recorded"
        );
        assert!(hidden.runs.is_empty(), "the paragraph is inkless");

        let visible = parse_p(r#"<w:pPr/><w:r><w:t>x</w:t></w:r>"#, &sm);
        assert!(!visible.mark_vanish, "no w:vanish on the mark ⇒ false");
    }

    // §17.3.2.44 webHidden on the paragraph mark is NOT §17.3.2.41 vanish: it
    // renders in the normal/print view, so it must NOT set `mark_vanish`.
    #[test]
    fn para_mark_web_hidden_does_not_set_vanish() {
        let sm = style_map();
        let p = parse_p(r#"<w:pPr><w:rPr><w:webHidden/></w:rPr></w:pPr>"#, &sm);
        assert!(!p.mark_vanish, "webHidden mark is not vanish");
    }
}

#[cfg(test)]
mod rtl_tests {
    use super::*;

    /// Parse a minimal `<w:body>` document through the real body-parse path
    /// (the layer below the wasm/zip-gated `parse` entry). Mirrors how the
    /// crate builds `BodyElement`s from `word/document.xml`.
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

    /// ECMA-376 §17.3.1.6 w:bidi, §17.3.2.30 w:rtl, §17.3.2.26 w:rFonts@cs,
    /// §17.3.2.39 w:szCs, §17.4.1 w:bidiVisual — all surfaced on the model.
    #[test]
    fn rtl_direction_attributes_are_extracted() {
        let body = body_from(
            r#"
            <w:p>
              <w:pPr><w:bidi/></w:pPr>
              <w:r>
                <w:rPr>
                  <w:rtl/>
                  <w:rFonts w:cs="Arial"/>
                  <w:szCs w:val="28"/>
                </w:rPr>
                <w:t>שלום</w:t>
              </w:r>
            </w:p>
            <w:tbl>
              <w:tblPr><w:bidiVisual/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            "#,
        );

        // Paragraph w:bidi
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph present");
        assert_eq!(para.bidi, Some(true), "w:bidi should set paragraph.bidi");

        // Run w:rtl + w:cs + w:szCs
        let run = para
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t),
                _ => None,
            })
            .expect("text run present");
        assert_eq!(run.rtl, Some(true), "w:rtl should set run.rtl");
        assert_eq!(
            run.font_family_cs.as_deref(),
            Some("Arial"),
            "w:rFonts@cs → run.fontFamilyCs"
        );
        assert_eq!(
            run.font_size_cs,
            Some(14.0),
            "w:szCs val=28 half-pts → 14pt run.fontSizeCs"
        );

        // Table w:bidiVisual
        let tbl = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Table(t) => Some(t),
                _ => None,
            })
            .expect("table present");
        assert_eq!(
            tbl.bidi_visual,
            Some(true),
            "w:bidiVisual should set table.bidiVisual"
        );
    }

    /// On-off toggles honor an explicit `w:val="0"` (off), per §17.3.2.22, so
    /// the new flags can carry `Some(false)` distinctly from `None` (inherit).
    #[test]
    fn rtl_toggles_honor_explicit_off() {
        let body = body_from(
            r#"<w:p><w:pPr><w:bidi w:val="0"/></w:pPr><w:r><w:rPr><w:rtl w:val="false"/></w:rPr><w:t>a</w:t></w:r></w:p>"#,
        );
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .unwrap();
        assert_eq!(para.bidi, Some(false));
        let run = para
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t),
                _ => None,
            })
            .unwrap();
        assert_eq!(run.rtl, Some(false));
    }

    /// ECMA-376 §17.3.2.39: w:szCs alone sizes a complex-script run, whatever
    /// w:sz stands next to it, and is 10pt where no level declares it.
    #[test]
    fn sz_never_sizes_a_complex_script_run() {
        let size_cs = |properties: &str| {
            let body = body_from(&format!(
                r#"<w:p><w:r><w:rPr>{properties}</w:rPr><w:t>نبذة</w:t></w:r></w:p>"#
            ));
            match &body[0] {
                BodyElement::Paragraph(p) => match &p.runs[0] {
                    DocRun::Text(t) => (t.font_size, t.font_size_cs),
                    other => panic!("text run expected, got {other:?}"),
                },
                other => panic!("paragraph expected, got {other:?}"),
            }
        };
        let sz = r#"<w:sz w:val="36"/>"#;
        let both = r#"<w:sz w:val="36"/><w:szCs w:val="24"/>"#;
        assert_eq!(size_cs(sz), (18.0, None));
        assert_eq!(size_cs(both), (18.0, Some(12.0)));
        for flag in ["<w:rtl/>", "<w:cs/>"] {
            assert_eq!(size_cs(&format!("{flag}{sz}")), (18.0, Some(10.0)));
            assert_eq!(size_cs(&format!("{flag}{both}")), (18.0, Some(12.0)));
        }
    }

    /// ECMA-376 §17.3.2.3 w:bCs, §17.3.2.17 w:iCs, §17.3.2.20 w:lang/@w:bidi —
    /// complex-script bold/italic toggles and the RTL language tag (lower-cased)
    /// are surfaced on the run model for the renderer's cs-formatting path.
    #[test]
    fn complex_script_bold_italic_and_lang_bidi_are_extracted() {
        let body = body_from(
            r#"<w:p><w:r><w:rPr><w:rtl/><w:bCs/><w:iCs/>
              <w:rFonts w:ascii="Latin" w:eastAsia="EA" w:hint="eastAsia"/>
              <w:lang w:val="en-AE" w:eastAsia="ZH-cn" w:bidi="ae-AR"/></w:rPr><w:t>28-02-2026</w:t></w:r></w:p>"#,
        );
        let run = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => p.runs.iter().find_map(|r| match r {
                    DocRun::Text(t) => Some(t),
                    _ => None,
                }),
                _ => None,
            })
            .expect("text run present");
        assert_eq!(run.bold_cs, Some(true), "w:bCs → run.boldCs");
        assert_eq!(run.italic_cs, Some(true), "w:iCs → run.italicCs");
        assert_eq!(
            run.lang_bidi.as_deref(),
            Some("ae-ar"),
            "w:lang@w:bidi lower-cased → run.langBidi"
        );
        assert_eq!(run.font_hint.as_deref(), Some("eastAsia"));
        assert_eq!(run.lang_east_asia.as_deref(), Some("zh-cn"));
        assert_eq!(
            run.lang.as_deref(),
            Some("en-ae"),
            "w:lang@w:val lower-cased → run.lang"
        );
    }

    /// Legacy VML text box (ECMA-376 Part 4 §14.1): `<w:pict>` with a
    /// `<v:shape type="#_x0000_t202">` surfaces as a ShapeRun carrying the
    /// fill/stroke from the VML attributes, the size from the CSS `style`, and
    /// the `<w:txbxContent>` body text — so the renderer draws the yellow box.
    #[test]
    fn vml_pict_textbox_becomes_a_shape_run() {
        let body = body_from(
            r##"<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">
              <v:shape id="tb1" type="#_x0000_t202"
                  style="position:relative;width:300pt;height:60pt"
                  fillcolor="#fdf2d0" strokecolor="#c0a000">
                <v:textbox><w:txbxContent>
                  <w:p><w:pPr><w:bidi/><w:jc w:val="right"/></w:pPr>
                    <w:r><w:rPr><w:rtl/></w:rPr><w:t>مربع نص 2025</w:t></w:r>
                  </w:p>
                </w:txbxContent></v:textbox>
              </v:shape>
            </w:pict></w:r></w:p>"##,
        );
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph present");
        let shape = para
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Shape(s) => Some(s),
                _ => None,
            })
            .expect("VML pict should produce a ShapeRun");

        assert_eq!(shape.width_pt, 300.0, "width from CSS style");
        assert_eq!(shape.height_pt, 60.0, "height from CSS style");
        assert_eq!(shape.preset_geometry.as_deref(), Some("rect"));
        match &shape.fill {
            Some(ShapeFill::Solid { color }) => assert_eq!(color, "fdf2d0"),
            other => panic!("expected solid fdf2d0 fill, got {other:?}"),
        }
        assert_eq!(shape.stroke.as_deref(), Some("c0a000"));
        assert!(shape.stroke_width > 0.0, "stroke present ⇒ visible weight");
        assert_eq!(shape.text_blocks.len(), 1, "one body paragraph");
        assert_eq!(shape.text_blocks[0].text, "مربع نص 2025");
        assert_eq!(shape.text_blocks[0].alignment, "right");
    }

    /// ECMA-376 §17.4.* w:tcBorders with only the logical vertical edges
    /// (w:start/w:end, §17.4.66-67) must still yield left/right border specs.
    /// RTL/bidi-aware authoring tools emit start/end instead of left/right;
    /// the parser maps start→left, end→right (the renderer handles visual
    /// mirroring for bidiVisual tables).
    #[test]
    fn tc_borders_start_end_map_to_left_right() {
        let body = body_from(
            r#"
            <w:tbl>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc>
                <w:tcPr>
                  <w:tcBorders>
                    <w:start w:sz="1" w:val="single" w:color="D9D9D9"/>
                    <w:top w:sz="1" w:val="single" w:color="D9D9D9"/>
                    <w:end w:sz="1" w:val="single" w:color="D9D9D9"/>
                    <w:bottom w:sz="1" w:val="single" w:color="D9D9D9"/>
                  </w:tcBorders>
                </w:tcPr>
                <w:p><w:r><w:t>x</w:t></w:r></w:p>
              </w:tc></w:tr>
            </w:tbl>
            "#,
        );
        let tbl = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Table(t) => Some(t),
                _ => None,
            })
            .expect("table present");
        let cell = &tbl.rows[0].cells[0];
        let left = cell
            .borders
            .left
            .as_ref()
            .expect("w:start should map to cell.left");
        let right = cell
            .borders
            .right
            .as_ref()
            .expect("w:end should map to cell.right");
        assert_eq!(left.color.as_deref(), Some("d9d9d9"), "start color → left");
        assert_eq!(left.style, "single");
        assert_eq!(right.color.as_deref(), Some("d9d9d9"), "end color → right");
        assert_eq!(right.style, "single");
        // top/bottom (literal physical names) still parsed.
        assert!(cell.borders.top.is_some());
        assert!(cell.borders.bottom.is_some());
    }

    /// ECMA-376 §17.3.1.7 (pBdr), §17.3.1.31 (shd), §17.3.1.26 (pageBreakBefore),
    /// §17.3.1.15 (keepNext) — a paragraph's DIRECT pPr properties must survive the
    /// resolved-style → direct merge. Regression guard: `apply_direct_para` was an
    /// incomplete mirror of the style-cascade `apply_para` and silently dropped
    /// para_borders, shading, pageBreakBefore, contextualSpacing, keepNext/keepLines
    /// and widowControl. sample-14's full-width references rule is a directly
    /// `<w:pBdr>`-bordered EMPTY paragraph; with the border dropped it rendered as a
    /// blank line. (Style-defined borders survived because they go through
    /// `apply_para`; only DIRECT ones were lost.)
    #[test]
    fn direct_paragraph_ppr_properties_survive_merge() {
        let body = body_from(
            r#"
            <w:p>
              <w:pPr>
                <w:pBdr><w:bottom w:val="single" w:sz="12" w:space="1" w:color="000000"/></w:pBdr>
                <w:shd w:val="clear" w:fill="FFFF00"/>
                <w:pageBreakBefore/>
                <w:keepNext/>
                <w:keepLines/>
                <w:widowControl w:val="0"/>
                <w:overflowPunct w:val="0"/>
                <w:contextualSpacing/>
              </w:pPr>
            </w:p>
            "#,
        );
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph present");
        let borders = para
            .borders
            .as_ref()
            .expect("direct pBdr must survive the merge");
        let bottom = borders.bottom.as_ref().expect("bottom edge present");
        assert_eq!(bottom.style, "single");
        assert_eq!(bottom.width, 1.5, "sz=12 eighths-of-a-point → 1.5pt");
        // A pBdr that names only `bottom` leaves the other edges unset.
        assert!(borders.top.is_none(), "unspecified top edge stays None");
        assert!(borders.right.is_none(), "unspecified right edge stays None");
        assert_eq!(
            para.shading.as_deref(),
            Some("ffff00"),
            "direct shd fill must survive"
        );
        assert!(
            para.page_break_before,
            "direct pageBreakBefore must survive"
        );
        assert!(para.keep_next, "direct keepNext must survive");
        assert!(para.keep_lines, "direct keepLines must survive");
        // §17.3.1.44 widowControl defaults to true; a direct `w:val="0"` must
        // override that default to false.
        assert!(
            !para.widow_control,
            "direct widowControl=0 must override the spec default-true"
        );
        assert!(
            !para.overflow_punct,
            "direct overflowPunct=0 must override the spec default-true"
        );
        assert!(
            para.contextual_spacing,
            "direct contextualSpacing must survive"
        );
    }

    /// ECMA-376 §17.3.1.21 explicitly defines omission as true.
    #[test]
    fn overflow_punct_omission_defaults_true() {
        let body = body_from(r#"<w:p><w:r><w:t>text</w:t></w:r></w:p>"#);
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph present");
        assert!(para.overflow_punct);
    }

    /// ECMA-376 §17.3.1.43: topLinePunct is off unless the hierarchy sets it;
    /// a direct value overrides the style's.
    #[test]
    fn top_line_punct_source_excluded_reads_the_whole_paragraph() {
        let flags = |xml: &str| -> Vec<bool> {
            body_from(xml)
                .iter()
                .filter_map(|e| match e {
                    BodyElement::Paragraph(p) => Some(p.top_line_punct_source_excluded),
                    _ => None,
                })
                .collect()
        };
        assert_eq!(
            flags(
                r#"<w:p><w:pPr><w:topLinePunct/></w:pPr><w:fldSimple w:instr=" SEQ x "><w:r><w:t>1</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p>
                <w:p><w:pPr><w:topLinePunct/><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr><w:r><w:t>a</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r></w:p>
                <w:p><w:r><w:tab/></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:t xml:space="preserve">a&#9;b</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:del w:id="1" w:author="a"><w:r><w:delText xml:space="preserve">a&#9;b</w:delText></w:r></w:del></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:fldSimple w:instr=" SEQ x "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:t>b</w:t></w:r></w:p>"#
            ),
            vec![true, false, true, false, false, false, true, true, true, true, false]
        );
    }

    #[test]
    fn top_line_punct_follows_the_style_cascade() {
        let paragraphs = |xml: &str| -> Vec<bool> {
            body_from(xml)
                .iter()
                .filter_map(|e| match e {
                    BodyElement::Paragraph(p) => Some(p.top_line_punct),
                    _ => None,
                })
                .collect()
        };
        assert_eq!(
            paragraphs(
                r#"<w:p><w:r><w:t>a</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct/></w:pPr><w:r><w:t>b</w:t></w:r></w:p>
                <w:p><w:pPr><w:topLinePunct w:val="0"/></w:pPr><w:r><w:t>c</w:t></w:r></w:p>"#
            ),
            vec![false, true, false]
        );
    }

    /// ECMA-376 §17.3.1.7 — a `between` border is a first-class pBdr edge: a
    /// paragraph that declares ONLY `<w:between>` (internal rules between matching
    /// adjacent paragraphs, no outer box) must keep its border set. The parser's
    /// pBdr guard previously required top/bottom/left/right and dropped a
    /// between-only border, starving the renderer which already consumes it.
    #[test]
    fn direct_between_only_paragraph_border_survives() {
        let body = body_from(
            r#"
            <w:p>
              <w:pPr>
                <w:pBdr><w:between w:val="single" w:sz="4" w:space="1" w:color="000000"/></w:pBdr>
              </w:pPr>
            </w:p>
            "#,
        );
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph present");
        let borders = para
            .borders
            .as_ref()
            .expect("a between-only pBdr must survive the guard");
        assert!(
            borders.between.is_some(),
            "between edge must be parsed and kept"
        );
        assert!(borders.bottom.is_none(), "no other edge was declared");
    }

    /// ECMA-376 §17.4.* w:tblBorders: a table-level w:start/w:end likewise
    /// maps to the physical left/right edges.
    #[test]
    fn tbl_borders_start_end_map_to_left_right() {
        let body = body_from(
            r#"
            <w:tbl>
              <w:tblPr>
                <w:tblBorders>
                  <w:start w:sz="4" w:val="single" w:color="000000"/>
                  <w:end w:sz="4" w:val="single" w:color="000000"/>
                </w:tblBorders>
              </w:tblPr>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            "#,
        );
        let tbl = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Table(t) => Some(t),
                _ => None,
            })
            .expect("table present");
        assert!(
            tbl.borders.left.is_some(),
            "w:start should map to tblBorders.left"
        );
        assert!(
            tbl.borders.right.is_some(),
            "w:end should map to tblBorders.right"
        );
    }

    /// ECMA-376 §17.3.2.4 w:bCs / §17.3.2.6 w:iCs are INDEPENDENT toggles from
    /// §17.3.2.3 w:b / §17.3.2.5 w:i: a run that sets only `w:b` (no `w:bCs`)
    /// surfaces `bold_cs == None`, and the renderer resolves the cs axis as
    /// `csBold = boldCs ?? false` — an absent bCs defaults OFF and does NOT
    /// inherit the Latin `w:b`. Adjudicated in issue #937 against Word: sample-7's
    /// `w:rtl`+`w:cs`+`w:b` (no `w:bCs`) Arabic headings render at REGULAR weight
    /// (not bold), and sample-41's cs-italic Case A/C render upright. So `None`
    /// here means "not set on the cs axis", which the renderer paints non-bold.
    #[test]
    fn complex_script_bold_is_independent_of_non_cs_bold() {
        let body = body_from(
            r#"<w:p><w:r>
                <w:rPr><w:rtl/><w:cs/><w:b/><w:szCs w:val="24"/></w:rPr>
                <w:t>28-02-2026</w:t>
            </w:r></w:p>"#,
        );
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .unwrap();
        let run = para
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t),
                _ => None,
            })
            .unwrap();
        // `w:b` sets the non-CS bold…
        assert!(run.bold, "w:b sets non-CS bold");
        // …and `w:bCs` is absent, so the parser leaves the CS bold axis None.
        // The renderer resolves an absent bCs as OFF (boldCs ?? false), an
        // independent toggle per the #937 adjudication; that lives in
        // line-layout.ts / renderer.ts.
        assert_eq!(
            run.bold_cs, None,
            "absent w:bCs stays None at the parser level"
        );
        assert_eq!(
            run.italic_cs, None,
            "absent w:iCs stays None at the parser level"
        );
    }

    /// An explicit `w:bCs` / `w:iCs` is surfaced on its own axis (and honors the
    /// `w:val="0"` off form, §17.3.2.22), independent of `w:b`/`w:i`.
    #[test]
    fn complex_script_bold_italic_surface_when_present() {
        let body = body_from(
            r#"<w:p><w:r>
                <w:rPr><w:rtl/><w:bCs/><w:iCs w:val="0"/></w:rPr>
                <w:t>عربي</w:t>
            </w:r></w:p>"#,
        );
        let para = body
            .iter()
            .find_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .unwrap();
        let run = para
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t),
                _ => None,
            })
            .unwrap();
        assert_eq!(run.bold_cs, Some(true), "w:bCs sets the CS bold axis");
        assert_eq!(
            run.italic_cs,
            Some(false),
            "w:iCs val=0 turns CS italic off"
        );
    }
}

#[cfg(test)]
mod footnote_tests {
    use super::*;
    use crate::xml_util::W_NS;

    fn first_para(body_inner: &str) -> crate::types::DocParagraph {
        first_para_with(body_inner, "", "")
    }

    /// Like `first_para`, but with a custom styles.xml / numbering.xml (empty = none),
    /// so style inheritance and numbering resolution can be exercised end-to-end.
    fn first_para_with(
        body_inner: &str,
        styles_xml: &str,
        numbering_xml: &str,
    ) -> crate::types::DocParagraph {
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
        let mut style_map = StyleMap::parse(styles_xml);
        let mut num_map = if numbering_xml.is_empty() {
            NumberingMap::default()
        } else {
            NumberingMap::parse(numbering_xml, &HashMap::new())
        };
        // Mirror production `parse`: §17.9.23 backlinks resolve after both parts.
        style_map.resolve_numbering_level_backlinks(&num_map);
        let elems = parse_body_elements(
            body_node,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        for e in elems {
            if let BodyElement::Paragraph(p) = e {
                return *p;
            }
        }
        panic!("no paragraph parsed");
    }

    fn first_para_with_table_style(
        body_inner: &str,
        styles_xml: &str,
        numbering_xml: &str,
        table_style_id: &str,
    ) -> crate::types::DocParagraph {
        let xml = format!(
            r#"<w:document xmlns:w="{ns}"><w:body>{inner}</w:body></w:document>"#,
            ns = W_NS,
            inner = body_inner,
        );
        let doc = XmlDoc::parse(&xml).unwrap();
        let paragraph_node = doc
            .root_element()
            .descendants()
            .find(|node| node.tag_name().name() == "p")
            .unwrap();
        let mut style_map = StyleMap::parse(styles_xml);
        let mut num_map = NumberingMap::parse(numbering_xml, &HashMap::new());
        style_map.resolve_numbering_level_backlinks(&num_map);
        parse_paragraph(
            paragraph_node,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            Some(table_style_id),
            &mut FieldState::default(),
        )
    }

    /// Like `first_para_with`, but returns EVERY body paragraph (in order) so a
    /// numbering SEQUENCE across several paragraphs can be exercised end-to-end
    /// (the running counter lives in `NumberingMap`, so a single-paragraph helper
    /// cannot observe how level advances/resets compose).
    fn paras_with(
        body_inner: &str,
        styles_xml: &str,
        numbering_xml: &str,
    ) -> Vec<crate::types::DocParagraph> {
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
        let mut style_map = StyleMap::parse(styles_xml);
        let mut num_map = if numbering_xml.is_empty() {
            NumberingMap::default()
        } else {
            NumberingMap::parse(numbering_xml, &HashMap::new())
        };
        // Mirror production `parse`: §17.9.23 backlinks resolve after both parts.
        style_map.resolve_numbering_level_backlinks(&num_map);
        parse_body_elements(
            body_node,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .into_iter()
        .filter_map(|e| match e {
            BodyElement::Paragraph(p) => Some(*p),
            _ => None,
        })
        .collect()
    }

    /// ECMA-376 §17.9.2/§17.9.22/§17.9.11 — MULTILEVEL heading numbering resolved
    /// PURELY through the paragraph-style chain, the way real templates (e.g. the
    /// MSR journal template, sample-13) author it: the heading paragraphs carry
    /// ONLY `<w:pStyle>` (no direct `<w:numPr>`), each heading style's `pPr/numPr`
    /// supplies `<w:ilvl>` + `<w:numId>` (Heading3 inherits the numId from its
    /// `basedOn` Heading2), and the shared abstractNum composes cross-level markers
    /// with `%1.%2`. The running counter must therefore: (a) pick up the ilvl from
    /// the STYLE (not default to 0 for a paragraph that lacks a direct numPr),
    /// (b) NOT advance the level-0 counter when a level-1 heading appears, and
    /// (c) reset the deeper counter when the parent advances. A regression here
    /// renders the classic "1 / 1.1 / 1.2 / 2 / 2.1" outline as a flat "1 / 2 / 3
    /// / 4 / 5".
    #[test]
    fn multilevel_headings_via_pstyle_chain_resolve_hierarchically() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="6"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="H2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="6"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="H3"><w:name w:val="heading 3"/><w:basedOn w:val="H2"/><w:pPr><w:numPr><w:ilvl w:val="2"/></w:numPr></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="20">
                <w:multiLevelType w:val="multilevel"/>
                <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H1"/><w:lvlText w:val="%1."/></w:lvl>
                <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H2"/><w:lvlText w:val="%1.%2"/></w:lvl>
                <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H3"/><w:lvlText w:val="%1.%2.%3"/></w:lvl>
              </w:abstractNum>
              <w:num w:numId="6"><w:abstractNumId w:val="20"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        // Sequence: H1, H2, H2, H3, H1, H2 — the canonical outline the user reported.
        let body = r#"
            <w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>B</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>C</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H3"/></w:pPr><w:r><w:t>D</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>E</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>F</w:t></w:r></w:p>"#;
        let paras = paras_with(body, &styles, &numbering);
        let markers: Vec<(u32, &str)> = paras
            .iter()
            .map(|p| {
                let n = p.numbering.as_ref().expect("heading is numbered");
                (n.level, n.text.as_str())
            })
            .collect();
        assert_eq!(
            markers,
            vec![
                (0, "1."),
                (1, "1.1"),
                (1, "1.2"),
                (2, "1.2.1"),
                (0, "2."),
                (1, "2.1"),
            ],
            "multilevel headings authored via the pStyle chain must resolve \
             hierarchically, not flatten to 1/2/3/4/5/6"
        );
    }

    /// ECMA-376 §17.3.1.19 — `numId=0` explicitly removes numbering, so the paragraph
    /// is not a list item and drops the indent it would otherwise inherit from a
    /// numbered-heading style's basedOn chain (List Paragraph, ind left=720). Word
    /// centres such a de-listed heading at the bare column like a plain paragraph
    /// (sample-12 "1. Introduction" — a Heading1 whose numbering is cancelled — sits at
    /// its column centre, not shifted right by the 36pt list indent). A DIRECT indent
    /// still wins.
    #[test]
    fn numid_zero_drops_inherited_list_indent() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="ListParagraph"/><w:pPr><w:numPr><w:numId w:val="4"/></w:numPr><w:jc w:val="center"/></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="21"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="21"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );

        // De-listed heading (sample-12 shape): Heading1 + numPr numId=0, no direct ind.
        let delisted = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>1. Introduction</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert_eq!(
            delisted.indent_left, 0.0,
            "numId=0 must drop the inherited List Paragraph indent"
        );

        // Control A — a numbered Heading1 (no numId override) IS a list item: it keeps
        // the numbering level's indent (720 twips = 36 pt).
        let numbered = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert!(
            (numbered.indent_left - 36.0).abs() < 0.01,
            "a numbered heading keeps the 36pt list indent, got {}",
            numbered.indent_left
        );

        // Control B — numId=0 BUT a DIRECT indent is present: the direct indent wins.
        let direct = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:left="240"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert!(
            (direct.indent_left - 12.0).abs() < 0.01,
            "a direct indent (240 twips = 12 pt) survives numId=0, got {}",
            direct.indent_left
        );

        // Control C — the de-list drop is SYMMETRIC: an inherited END (right) indent is
        // dropped too, so an RTL list item de-lists consistently. List Paragraph here
        // carries both a left and a right indent; the de-listed heading drops both.
        let styles_lr = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720" w:right="480"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="ListParagraph"/><w:pPr><w:numPr><w:numId w:val="4"/></w:numPr></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let delisted_lr = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles_lr,
            &numbering,
        );
        assert_eq!(
            delisted_lr.indent_left, 0.0,
            "de-list drops the inherited left indent"
        );
        assert_eq!(
            delisted_lr.indent_right, 0.0,
            "de-list drops the inherited right indent too (symmetric)"
        );

        // Control D — a DIRECT hanging indent survives de-list (the direct ind is
        // authoritative): no direct left ⇒ left 0; hanging 120 twips ⇒ first-line −6pt.
        let hanging = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:hanging="120"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert_eq!(hanging.indent_left, 0.0, "no direct left ⇒ 0 on de-list");
        assert!(
            (hanging.indent_first + 6.0).abs() < 0.01,
            "a direct hanging (120 twips) survives as a −6pt first-line indent, got {}",
            hanging.indent_first
        );
    }

    /// ECMA-376 §17.7.2 — paragraph-style properties are retained when the
    /// style also associates a numbering definition. A level's generic `pPr`
    /// supplies missing axes; it does not replace a style-authored hanging band.
    #[test]
    fn numbered_para_style_ind_overrides_numbering_level_per_attribute() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="BulletStyle">
                <w:name w:val="Bullet Style"/>
                <w:basedOn w:val="Normal"/>
                <w:pPr>
                  <w:numPr><w:numId w:val="4"/></w:numPr>
                  <w:ind w:left="408" w:hanging="204"/>
                </w:pPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="21">
                <w:lvl w:ilvl="0">
                  <w:start w:val="1"/>
                  <w:numFmt w:val="bullet"/>
                  <w:lvlText w:val="•"/>
                  <w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr>
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="21"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );

        let paragraph = first_para_with(
            r#"<w:p><w:pPr><w:pStyle w:val="BulletStyle"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );

        assert!(
            (paragraph.indent_left - 20.4).abs() < 0.01,
            "style left=408 twips must survive the level default, got {}",
            paragraph.indent_left
        );
        assert!(
            (paragraph.indent_first + 10.2).abs() < 0.01,
            "style hanging=204 twips must survive the level default, got {}",
            paragraph.indent_first
        );
    }

    /// `word-list-style-indent-scope`: the indents of the nearest style with a
    /// `w:numPr` and of the styles based on it beat those of the level, the
    /// indents of its ancestors do not, each axis by itself, and `numId` 0 drops
    /// them. Body and text box.
    #[test]
    fn only_the_style_that_states_the_list_and_its_descendants_keep_their_indents() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:docDefaults><w:pPrDefault><w:pPr><w:ind w:right="60"/></w:pPr></w:pPrDefault></w:docDefaults>
              <w:style w:type="paragraph" w:default="1" w:styleId="Base">
                <w:pPr><w:ind w:left="100" w:right="200" w:firstLine="720"/></w:pPr>
              </w:style>
              <w:style w:type="paragraph" w:styleId="List"><w:basedOn w:val="Base"/>
                <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Left"><w:basedOn w:val="Base"/>
                <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:ind w:left="400"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="LeftChild"><w:basedOn w:val="Left"/>
                <w:pPr><w:ind w:firstLine="40"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="LeftLevel"><w:basedOn w:val="Left"/>
                <w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="LeftAgain"><w:basedOn w:val="Left"/>
                <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Off"><w:basedOn w:val="LeftChild"/>
                <w:pPr><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:left="500"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="OffChild"><w:basedOn w:val="Off"/>
                <w:pPr><w:ind w:firstLine="80"/></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}"><w:abstractNum w:abstractNumId="1">
              <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/>
                <w:pPr><w:ind w:left="600" w:hanging="300"/></w:pPr></w:lvl>
              <w:lvl w:ilvl="1"><w:numFmt w:val="decimal"/><w:lvlText w:val="%2"/>
                <w:pPr><w:ind w:left="900" w:hanging="200"/></w:pPr></w:lvl>
            </w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>"#,
            ns = W_NS
        );
        // Left, first line and right in twips; no level states a right indent.
        for (ppr, expected) in [
            (r#"<w:pStyle w:val="List"/>"#, (600.0, -300.0, 200.0)),
            (r#"<w:pStyle w:val="Left"/>"#, (400.0, -300.0, 200.0)),
            (r#"<w:pStyle w:val="LeftChild"/>"#, (400.0, 40.0, 200.0)),
            (r#"<w:pStyle w:val="LeftLevel"/>"#, (900.0, -200.0, 200.0)),
            (r#"<w:pStyle w:val="LeftAgain"/>"#, (600.0, -300.0, 200.0)),
            (
                r#"<w:pStyle w:val="List"/><w:ind w:firstLine="0"/>"#,
                (600.0, 0.0, 200.0),
            ),
            (
                r#"<w:pStyle w:val="LeftChild"/><w:numPr><w:ilvl w:val="1"/></w:numPr>"#,
                (900.0, -200.0, 200.0),
            ),
            // Numbering switched off, by the style and by the paragraph.
            (r#"<w:pStyle w:val="Off"/>"#, (500.0, 0.0, 0.0)),
            (r#"<w:pStyle w:val="OffChild"/>"#, (500.0, 80.0, 0.0)),
            (
                r#"<w:pStyle w:val="OffChild"/><w:ind w:left="70"/>"#,
                (70.0, 80.0, 0.0),
            ),
            (
                r#"<w:pStyle w:val="OffChild"/><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:right="90"/>"#,
                (0.0, 0.0, 90.0),
            ),
            (
                r#"<w:numPr><w:numId w:val="0"/></w:numPr>"#,
                (0.0, 0.0, 0.0),
            ),
        ] {
            let body = format!("<w:p><w:pPr>{ppr}</w:pPr><w:r><w:t>x</w:t></w:r></w:p>");
            let paragraph = first_para_with(&body, &styles, &numbering);
            let xml = body.replacen("<w:p>", &format!(r#"<w:p xmlns:w="{W_NS}">"#), 1);
            let mut num_map = NumberingMap::parse(&numbering, &HashMap::new());
            let boxed = super::extract_simple_paragraph_text(
                &StyleMap::parse(&styles),
                &mut num_map,
                roxmltree::Document::parse(&xml).unwrap().root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .unwrap();
            for (left, first, right) in [
                (
                    paragraph.indent_left,
                    paragraph.indent_first,
                    paragraph.indent_right,
                ),
                (boxed.indent_left, boxed.indent_first, boxed.indent_right),
            ] {
                assert_eq!((left * 20.0, first * 20.0, right * 20.0), expected, "{ppr}");
            }
        }
    }

    /// ECMA-376 §17.7.2: when `numPr` is direct formatting, the numbering
    /// definition and its associated paragraph properties are applied in the
    /// final direct-formatting layer. Its level indent therefore overrides
    /// paragraph-style, table-style, and document-default indents independently
    /// for every authored axis (§17.9.22).
    #[test]
    fn direct_numbering_level_indents_override_lower_style_layers() {
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="21">
                <w:lvl w:ilvl="0">
                  <w:start w:val="1"/>
                  <w:numFmt w:val="bullet"/>
                  <w:lvlText w:val="•"/>
                  <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="21"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        let direct_numbering = r#"<w:p><w:pPr>
          <w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr>
          <w:pBdr>
            <w:top w:val="single" w:sz="4" w:space="1"/>
            <w:left w:val="single" w:sz="4" w:space="4"/>
            <w:bottom w:val="single" w:sz="4" w:space="1"/>
            <w:right w:val="single" w:sz="4" w:space="4"/>
          </w:pBdr>
          <w:ind w:leftChars="0"/>
        </w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#;
        let assert_level_indent = |paragraph: crate::types::DocParagraph, layer: &str| {
            assert!(
                (paragraph.indent_left - 36.0).abs() < 0.01,
                "direct numbering level left must override {layer}, got {}",
                paragraph.indent_left,
            );
            assert!(
                (paragraph.indent_first + 18.0).abs() < 0.01,
                "direct numbering level hanging must override {layer}, got {}",
                paragraph.indent_first,
            );
        };

        let paragraph_style = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                <w:name w:val="Normal"/>
                <w:pPr><w:ind w:left="840" w:hanging="204"/></w:pPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let bordered = first_para_with(direct_numbering, &paragraph_style, &numbering);
        assert!(
            bordered.borders.is_some(),
            "the direct paragraph border must survive the numbering cascade",
        );
        assert_level_indent(bordered, "paragraph style");

        let document_defaults = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:docDefaults><w:pPrDefault><w:pPr>
                <w:ind w:left="100" w:hanging="200"/>
              </w:pPr></w:pPrDefault></w:docDefaults>
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                <w:name w:val="Normal"/>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        assert_level_indent(
            first_para_with(direct_numbering, &document_defaults, &numbering),
            "document defaults",
        );

        let table_style = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                <w:name w:val="Normal"/>
              </w:style>
              <w:style w:type="table" w:styleId="Box">
                <w:name w:val="Box"/>
                <w:pPr><w:ind w:left="100" w:hanging="200"/></w:pPr>
              </w:style>
            </w:styles>"#,
            ns = W_NS
        );
        assert_level_indent(
            first_para_with_table_style(direct_numbering, &table_style, &numbering, "Box"),
            "table style",
        );
    }

    /// ECMA-376 §17.7.2 (property precedence) — a paragraph's own DIRECT `w:ind`
    /// overrides the numbering level's `w:ind`. Direct formatting is more specific
    /// than the paragraph style and numbering definition. The merge is
    /// per-attribute: a direct `w:left` that omits `w:hanging` keeps the level's
    /// hanging. sample-15's REFERENCES list proves it — numbering level
    /// `ind left=720 hanging=360`, but each item carries a direct `<w:ind w:left="360"/>`;
    /// Word renders the body at 18 pt (360 twips) with the "[1]" marker at the
    /// column margin (direct left wins; the level's hanging survives).
    #[test]
    fn numbered_para_direct_ind_overrides_numbering_level() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="21"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="[%1]"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="21"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );

        // A direct left=360 (18 pt) on a numbered item overrides the level's
        // left=720 (36 pt); the level's hanging=360 (first-line −18 pt) survives
        // because the direct ind omits it.
        let direct = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr><w:ind w:left="360"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert!(
            (direct.indent_left - 18.0).abs() < 0.01,
            "a direct left (360 twips = 18 pt) overrides the level's 36 pt, got {}",
            direct.indent_left
        );
        assert!(
            (direct.indent_first + 18.0).abs() < 0.01,
            "the level's hanging (−18 pt) survives when the direct ind omits it, got {}",
            direct.indent_first
        );

        // Control — no direct ind: the level's indent applies unchanged.
        let level_only = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert!(
            (level_only.indent_left - 36.0).abs() < 0.01,
            "no direct ind ⇒ the level's 36 pt applies, got {}",
            level_only.indent_left
        );
        assert!(
            (level_only.indent_first + 18.0).abs() < 0.01,
            "no direct ind ⇒ the level's −18 pt hanging applies, got {}",
            level_only.indent_first
        );

        // Control — a direct hanging overrides the level's hanging too (the merge
        // is per-attribute, not all-or-nothing on the whole `w:ind`).
        let direct_hang = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr><w:ind w:left="360" w:hanging="240"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering,
        );
        assert!(
            (direct_hang.indent_left - 18.0).abs() < 0.01,
            "direct left wins, got {}",
            direct_hang.indent_left
        );
        assert!(
            (direct_hang.indent_first + 12.0).abs() < 0.01,
            "a direct hanging (240 twips → −12 pt) overrides the level's −18, got {}",
            direct_hang.indent_first
        );
    }

    /// §17.3.1.15, §17.3.1.20: an outline level, of a style or of the
    /// paragraph, does not keep the paragraph with the next one.
    #[test]
    fn outline_level_does_not_imply_keep_next() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
              <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:keepNext/><w:outlineLvl w:val="1"/></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let keep_next = |ppr: &str| {
            let para = first_para_with(
                &format!(r#"<w:p><w:pPr>{ppr}</w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#),
                &styles,
                "",
            );
            (para.outline_level.is_some(), para.keep_next)
        };
        assert_eq!(keep_next(r#"<w:pStyle w:val="Heading1"/>"#), (true, false));
        assert_eq!(keep_next(r#"<w:outlineLvl w:val="2"/>"#), (true, false));
        assert_eq!(keep_next(r#"<w:pStyle w:val="Heading2"/>"#), (true, true));
    }

    /// A `w:br` that stands directly in the paragraph breaks the line.
    #[test]
    fn line_break_outside_a_run_breaks_the_line() {
        for attributes in ["", r#" w:type="textWrapping""#] {
            let para = first_para_with(
                &format!(
                    "<w:p><w:r><w:t>a</w:t></w:r><w:br{attributes}/><w:r><w:t>b</w:t></w:r></w:p>"
                ),
                "",
                "",
            );
            assert!(
                matches!(
                    para.runs.as_slice(),
                    [
                        DocRun::Text(_),
                        DocRun::Break {
                            break_type: BreakType::Line,
                            ..
                        },
                        DocRun::Text(_)
                    ]
                ),
                "{attributes}: {:?}",
                para.runs
            );
        }
    }

    /// §17.3.1.12: a numbering level without `w:ind` gives its paragraphs no
    /// indent, whatever its depth, and leaves that of the paragraph style.
    #[test]
    fn numbering_level_without_ind_adds_no_indent() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
              <w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/><w:pPr><w:ind w:left="400" w:hanging="200"/></w:pPr></w:style>
            </w:styles>"#,
            ns = W_NS
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="21"><w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%3."/><w:pPr><w:jc w:val="left"/></w:pPr></w:lvl></w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="21"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        let numbered = |style: &str| {
            let para = first_para_with(
                &format!(
                    r#"<w:p><w:pPr>{style}<w:numPr><w:ilvl w:val="2"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#
                ),
                &styles,
                &numbering,
            );
            (para.indent_left, para.indent_first)
        };
        assert_eq!(numbered(""), (0.0, 0.0));
        assert_eq!(numbered(r#"<w:pStyle w:val="Clause"/>"#), (20.0, -10.0));
    }

    /// ECMA-376 §17.3.1.12 — a numbering level's first-line indent keeps its SIGN:
    /// `w:firstLine` is a POSITIVE (additional) first-line indent, `w:hanging` a
    /// NEGATIVE one. A level authored with `w:firstLine` must yield a positive
    /// paragraph `indent_first`. Regression guard: the level's first-line magnitude
    /// was stored unsigned (`tab`) and always negated at use-site (`-l.tab`), which
    /// turned a `firstLine` level into a hanging one.
    #[test]
    fn numbering_level_firstline_keeps_positive_sign() {
        let styles = format!(
            r#"<w:styles xmlns:w="{ns}">
              <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
            </w:styles>"#,
            ns = W_NS
        );

        // numId 4 → a level with a POSITIVE first-line indent (w:firstLine, not w:hanging).
        let numbering_first = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="30"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:firstLine="360"/></w:pPr></w:lvl></w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="30"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        let first = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering_first,
        );
        assert!(
            (first.indent_left - 36.0).abs() < 0.01,
            "level left=720 ⇒ 36 pt, got {}",
            first.indent_left
        );
        assert!(
            (first.indent_first - 18.0).abs() < 0.01,
            "a level w:firstLine=360 is a POSITIVE first-line indent (+18 pt), got {}",
            first.indent_first
        );

        // Control — a level authored with w:hanging stays NEGATIVE (−18 pt).
        let numbering_hang = format!(
            r#"<w:numbering xmlns:w="{ns}">
              <w:abstractNum w:abstractNumId="30"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>
              <w:num w:numId="4"><w:abstractNumId w:val="30"/></w:num>
            </w:numbering>"#,
            ns = W_NS
        );
        let hang = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering_hang,
        );
        assert!(
            (hang.indent_first + 18.0).abs() < 0.01,
            "a level w:hanging=360 is a NEGATIVE first-line indent (−18 pt), got {}",
            hang.indent_first
        );

        // A direct firstLine on the numbered paragraph still overrides the level's
        // first-line indent, keeping its own positive sign (per-attribute merge).
        let direct_first = first_para_with(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr><w:ind w:firstLine="240"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
            &styles,
            &numbering_hang,
        );
        assert!(
            (direct_first.indent_first - 12.0).abs() < 0.01,
            "a direct firstLine (240 twips → +12 pt) overrides the level's −18, got {}",
            direct_first.indent_first
        );
    }

    /// ECMA-376 §17.11.14 — a body `<w:footnoteReference>` becomes a TextRun
    /// tagged with `note_ref { kind:"footnote", id }`; its authored §17.3.2.42
    /// superscript is retained.
    #[test]
    fn footnote_reference_is_tagged_as_note_ref() {
        let p = first_para(
            r#"<w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>
                 <w:footnoteReference w:id="3"/></w:r></w:p>"#,
        );
        let run = p
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => Some(t),
                _ => None,
            })
            .expect("text run");
        let nr = run.note_ref.as_ref().expect("note_ref set");
        assert_eq!(nr.kind, "footnote");
        assert_eq!(nr.id, "3");
        // Model value is "super" (the styles.rs mapping of w:vertAlign
        // val="superscript"), NOT the raw XML token — the renderer raises
        // the baseline only for "super".
        assert_eq!(run.vert_align.as_deref(), Some("super"));
    }

    /// §17.11.14/.7 reference marks and §17.11.13/.6 placeholders take their
    /// run's effective §17.3.2.42 vertical alignment (direct §17.3.2.28 rPr or
    /// a character style); the parser synthesizes no superscript. Office
    /// evidence covers only an unstyled footnoteReference control.
    #[test]
    fn note_reference_marks_keep_effective_vertical_alignment() {
        let styles = format!(
            r#"<w:styles xmlns:w="{W_NS}"><w:style w:type="character" w:styleId="Ref"><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style></w:styles>"#
        );
        // Body marks carry `w:id`; the in-note placeholders are empty elements.
        for mark in [
            r#"<w:footnoteReference w:id="1"/>"#,
            r#"<w:endnoteReference w:id="1"/>"#,
            "<w:footnoteRef/>",
            "<w:endnoteRef/>",
        ] {
            for (r_pr, expected) in [
                ("", None),
                (r#"<w:rPr><w:rStyle w:val="Ref"/></w:rPr>"#, Some("super")),
            ] {
                let p = first_para_with(
                    &format!(r#"<w:p><w:r>{r_pr}{mark}</w:r></w:p>"#),
                    &styles,
                    "",
                );
                let run = p
                    .runs
                    .iter()
                    .find_map(|r| match r {
                        DocRun::Text(t) if t.note_ref.is_some() => Some(t),
                        _ => None,
                    })
                    .expect("note reference run");
                assert_eq!(run.vert_align.as_deref(), expected, "{mark} {r_pr}");
            }
        }
    }

    /// ECMA-376 §17.11.13 — the in-note `<w:footnoteRef>` placeholder is tagged
    /// with an empty id (the renderer substitutes the enclosing note's number).
    #[test]
    fn footnote_ref_placeholder_has_empty_id() {
        let p = first_para(r#"<w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> body</w:t></w:r></w:p>"#);
        let nr = p
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => t.note_ref.clone(),
                _ => None,
            })
            .expect("note_ref set");
        assert_eq!(nr.kind, "footnote");
        assert_eq!(nr.id, "");
    }

    /// ECMA-376 §17.11.7 — endnote references carry kind "endnote".
    #[test]
    fn endnote_reference_kind_is_endnote() {
        let p = first_para(r#"<w:p><w:r><w:endnoteReference w:id="2"/></w:r></w:p>"#);
        let nr = p
            .runs
            .iter()
            .find_map(|r| match r {
                DocRun::Text(t) => t.note_ref.clone(),
                _ => None,
            })
            .expect("note_ref set");
        assert_eq!(nr.kind, "endnote");
        assert_eq!(nr.id, "2");
    }

    #[test]
    fn custom_note_reference_preserves_suppression_without_consuming_its_authored_mark() {
        for tag in ["footnoteReference", "endnoteReference"] {
            for (value, expected) in [("1", true), ("true", true), ("0", false)] {
                let p = first_para(&format!(
                    r#"<w:p><w:r><w:{tag} w:id="7" w:customMarkFollows="{value}"/><w:t>*</w:t></w:r></w:p>"#
                ));
                let texts: Vec<_> = p
                    .runs
                    .iter()
                    .filter_map(|r| match r {
                        DocRun::Text(t) => Some(t),
                        _ => None,
                    })
                    .collect();
                assert_eq!(
                    texts[0].note_ref.as_ref().unwrap().custom_mark_follows,
                    expected
                );
                assert_eq!(texts[1].text, "*");
                assert!(texts[1].note_ref.is_none());
            }
        }
    }

    /// ECMA-376 §17.3.1.32 — w:snapToGrid val=0 surfaces as Some(false) so the
    /// renderer can opt the paragraph out of the docGrid.
    #[test]
    fn snap_to_grid_off_is_surfaced() {
        let p = first_para(
            r#"<w:p><w:pPr><w:snapToGrid w:val="0"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(p.snap_to_grid, Some(false));
    }

    #[test]
    fn snap_to_grid_absent_is_none() {
        let p = first_para(r#"<w:p><w:r><w:t>x</w:t></w:r></w:p>"#);
        assert_eq!(p.snap_to_grid, None);
    }

    /// ECMA-376 §17.3.1.1 — explicit false preserves the authored right indent
    /// even when a document grid is active.
    #[test]
    fn adjust_right_ind_off_is_surfaced() {
        let p = first_para(
            r#"<w:p><w:pPr><w:adjustRightInd w:val="0"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert!(!p.adjust_right_ind);
    }

    /// ECMA-376 §17.3.1.1 — omission resolves through the style hierarchy and
    /// ultimately defaults to true.
    #[test]
    fn adjust_right_ind_absent_defaults_true() {
        let p = first_para(r#"<w:p><w:r><w:t>x</w:t></w:r></w:p>"#);
        assert!(p.adjust_right_ind);
    }
}
