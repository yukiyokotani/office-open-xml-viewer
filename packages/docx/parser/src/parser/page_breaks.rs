//! Page and column breaks inside paragraphs, and the break after a cover page.
use super::*;

/// Whether a paragraph holding only a page break keeps its mark as a
/// paragraph of its own: Part 4 §14.8.3.38 splitPgBreakAndParaMark, which
/// Windows Word ignores for such a paragraph in compatibility mode 15 (#2505
/// r9 controls: a break paragraph after a fitting table row gives the same
/// pages with and without the setting in mode 15, and puts the mark on its
/// own line at the top of the next page without compatibilityMode).
pub(super) fn lone_break_split_mark(settings: Option<&crate::types::DocumentSettings>) -> bool {
    settings.is_some_and(|settings| {
        settings.split_pg_break_and_para_mark == Some(true)
            && settings.compatibility_mode != Some(15)
    })
}

/// word-page-break-line-occupancy (layout/body-pagination-compatibility.ts):
/// measure the mark as an empty paragraph. Keep space before only for
/// preserved spaces, and normalize auto spacing to single. The
/// paragraph's pageBreakBefore is kept. None where the mark is not shown on
/// that line: hidden (§17.3.2.41), which joins the paragraph to the next one,
/// in a frame (§17.3.1.11, unmeasured, possibly from the style), and with a
/// picture-bullet marker (any marker that is not text; unmeasured). The
/// caller gives a line only to a paragraph the raw source scan found to hold
/// only measured source (`break_line_source`), so a deleted mark
/// (§17.13.5.15), any other revision, container or unknown markup never
/// reaches here.
pub(super) fn page_break_line(paragraph: &DocParagraph, spaces: bool) -> Option<DocParagraph> {
    // A frame may come from the paragraph style, which the source scan does
    // not see.
    // A resolved right-to-left paragraph (§17.3.1.6) is unmeasured: its mark
    // may take the complex-script size, and no control measured one.
    if paragraph.mark_vanish
        || paragraph.mark_spec_vanish
        || paragraph.frame_pr.is_some()
        || paragraph.bidi == Some(true)
    {
        return None;
    }
    // A picture-bullet marker (§17.9.9/§17.9.20) is not text: unmeasured,
    // as for the successor (parser-model.ts measuredText).
    if paragraph
        .numbering
        .as_ref()
        .is_some_and(|numbering| numbering.pic_bullet_image_path.is_some())
    {
        return None;
    }
    // Copy the paragraph without the content and identity the line does not
    // measure, including any space runs.
    let mut line = DocParagraph {
        runs: Vec::new(),
        run_revisions: Default::default(),
        complex_field_boundaries: Vec::new(),
        bookmarks: Vec::new(),
        comment_marks: Default::default(),
        tab_stops: Default::default(),
        numbering: None,
        borders: None,
        paragraph_id: None,
        ..paragraph.clone()
    };
    line.ends_at_hard_break = None;
    line.continues_paragraph = None;
    line.break_line_spaces = spaces;
    // The line carries no numbering, so automatic spacing cannot see the
    // same-list neighbour that suppresses it; a numbered paragraph keeps the
    // mark-only charge (none) there.
    let numbered_auto_before =
        paragraph.numbering.is_some() && paragraph.before_autospacing == Some(true);
    if !spaces || numbered_auto_before {
        line.space_before = 0.0;
        line.before_autospacing = None;
    }
    if !spaces {
        line.contextual_spacing = false;
    }
    line.space_after = 0.0;
    line.after_autospacing = None;
    line.shading = None;
    // page_break_before stays: §17.3.1.23 starts a page for the paragraph
    // before its line is placed (#2505 r12), applied by layout together with
    // the line.
    line.keep_next = false;
    line.keep_lines = false;
    if let Some(spacing) = line.line_spacing.as_mut() {
        if spacing.rule == "auto" {
            spacing.value = 1.0;
        }
    }
    Some(line)
}

/// Acquire the ordinary leading column-break case from its direct run.
/// The authored break font controls this line independently of pPr/rPr.
pub(super) fn leading_column_break_line(
    node: roxmltree::Node,
    paragraph: &DocParagraph,
    style_map: &StyleMap,
    theme: &ThemeColors,
) -> Option<DocParagraph> {
    if paragraph.page_break_before
        || paragraph.keep_next
        || paragraph.keep_lines
        || paragraph.mark_vanish
        || paragraph.frame_pr.is_some()
        || paragraph.numbering.is_some()
        || paragraph.borders.is_some()
        || paragraph.shading.is_some()
        || paragraph.space_before != 0.0
        || paragraph.space_after != 0.0
        || paragraph.before_autospacing == Some(true)
        || paragraph.after_autospacing == Some(true)
    {
        return None;
    }
    let [DocRun::Break {
        break_type: BreakType::Column,
        ..
    }, DocRun::Text(text), ..] = paragraph.runs.as_slice()
    else {
        return None;
    };
    if text.text.trim().is_empty() {
        return None;
    }
    // The retained break token identifies its kind, but not which run
    // authored it. Only the verified leading direct-run form is admitted.
    let run = node
        .children()
        .filter(roxmltree::Node::is_element)
        .find(|child| {
            !matches!(
                child.tag_name().name(),
                "pPr" | "bookmarkStart" | "bookmarkEnd"
            )
        })?;
    if !is_w_ns(run.tag_name().namespace()) || run.tag_name().name() != "r" {
        return None;
    }
    let first = run
        .children()
        .filter(roxmltree::Node::is_element)
        .find(|child| child.tag_name().name() != "rPr")?;
    if !is_w_ns(first.tag_name().namespace())
        || first.tag_name().name() != "br"
        || attr_w(first, "type").as_deref() != Some("column")
    {
        return None;
    }
    let style_id = child_w(node, "pPr")
        .and_then(|ppr| child_w(ppr, "pStyle"))
        .and_then(|style| attr_w(style, "val"));
    let (_, base_run) = style_map.resolve_para_cond(style_id.as_deref(), None, None);
    let fmt = run_formatting(child_w(run, "rPr"), &base_run, style_map);
    if fmt.vanish == Some(true) {
        return None;
    }
    let fonts = resolved_run_font_facts(&fmt, theme);
    Some(DocParagraph {
        alignment: paragraph.alignment.clone(),
        default_font_size: fonts.font_size,
        default_font_family: fonts.font_family.clone(),
        default_font_family_east_asia: fonts.font_family_east_asia.clone(),
        paragraph_mark_font_facts: Some(fonts),
        line_spacing: paragraph.line_spacing.clone(),
        ..DocParagraph::default()
    })
}

/// Drop a cover's synthetic page break (emitted at `cover_break_positions` by the
/// `parse_body_elements` walk) when the cover's content ALREADY ends in a hard
/// `<w:br w:type="page"/>`, or is immediately followed by a page-advancing
/// construct — a PageBreak or section boundary. In either case the cover stands
/// alone via that construct, and the extra page break would leave a spurious BLANK page
/// between the cover and the body (the renderer's pageBreak / page-advancing
/// sectionBreak handlers push a page unconditionally — only `newPage()` coalesces
/// an empty page). The common case (cover followed by a content paragraph, e.g.
/// sample-5) keeps its break. Real consecutive hard page breaks are untouched:
/// only the synthetic cover breaks are candidates here.
///
/// Dropping before a SectionBreak assumes that boundary is page-advancing. Under
/// the §17.6.22 upcoming-section reading a `continuous` next section would NOT
/// advance, so in the (Word-never-emits) shape `cover sdt → loose body-level
/// <w:sectPr> → continuous section` the cover would lose its standalone page.
/// Word always carries a section-ending sectPr inside the last paragraph's pPr,
/// which puts a Paragraph between the cover and the SectionBreak (the sample-5
/// shape) — so `pos + 1` is that paragraph and the break is kept. Unreachable
/// from Word output; accepted for hand-authored input.
pub(super) fn apply_cover_page_breaks(
    body: Vec<BodyElement>,
    cover_break_positions: Vec<usize>,
    diagnostics: Option<&mut Vec<ParseDiagnostic>>,
) -> Vec<BodyElement> {
    if cover_break_positions.is_empty() {
        return body;
    }
    let drop: Vec<usize> = cover_break_positions
        .into_iter()
        .filter(|&pos| {
            let cover_ends_with_hard_break = pos
                .checked_sub(1)
                .and_then(|index| body.get(index))
                .is_some_and(|element| matches!(element, BodyElement::PageBreak { .. }));
            cover_ends_with_hard_break
                || matches!(
                    body.get(pos + 1),
                    Some(BodyElement::PageBreak { .. }) | Some(BodyElement::SectionBreak { .. })
                )
        })
        .collect();
    if drop.is_empty() {
        return body;
    }
    if let Some(diagnostics) = diagnostics {
        for diagnostic in diagnostics {
            let Some(source_index) = diagnostic.path.first_mut() else {
                continue;
            };
            let removed_before = drop
                .iter()
                .filter(|&&removed| removed < *source_index)
                .count();
            *source_index = source_index.saturating_sub(removed_before);
        }
    }
    body.into_iter()
        .enumerate()
        .filter(|(i, _)| !drop.contains(i))
        .map(|(_, e)| e)
        .collect()
}

// Short-lived intermediate consumed immediately by the caller into BodyElement;
// boxing the Para variant would add a heap allocation per paragraph on the hot
// parse path with no real memory benefit for a transient `Vec<ParaPiece>`.
#[allow(clippy::large_enum_variant)]
#[cfg(test)]
enum OldParaPiece {
    Para(DocParagraph),
    PageBreak { same_paragraph_as_previous: bool },
    ColumnBreak,
}

/// Split a parsed paragraph at every internal page-break OR column-break run.
/// The split pieces all share the source paragraph's pPr, so layout (alignment,
/// indents, line spacing, …) is preserved across the boundary. The break run
/// itself is consumed; downstream code emits BodyElement::PageBreak /
/// BodyElement::ColumnBreak instead.
///
/// Three break flavors are recognized:
///   - `BreakType::Page`         — hard `<w:br w:type="page"/>`, always honored.
///   - `BreakType::Column`       — `<w:br w:type="column"/>` (ECMA-376
///     §17.3.1.20), force the next newspaper column. Always honored.
///   - `BreakType::RenderedPage` — Word's `<w:lastRenderedPageBreak/>` hint
///     (ECMA-376 §17.3.1.20), a layout cache that is NOT authoritative. We
///     paginate ourselves, so it is ignored uniformly and stripped (never
///     mixed with self-pagination per the package AGENTS.md). Verified
///     behavior-invariant on the ruby sample that used to need it.
///
/// `<w:lastRenderedPageBreak/>` is often emitted by Word at the very
/// start of a paragraph too (echoing the page break that produced the
/// preceding paragraph break). To avoid emitting two consecutive page
/// breaks we drop chunks that contain no visible text.
///
/// Pure-page-break paragraphs are handled upstream as
/// BodyElement::PageBreak before this function ever sees them.
#[cfg(test)]
fn old_split_para_on_page_breaks(para: DocParagraph) -> Vec<OldParaPiece> {
    use OldParaPiece as ParaPiece;
    // `<w:lastRenderedPageBreak/>` (BreakType::RenderedPage) is Word's layout
    // cache, not an authoritative break (ECMA-376 §17.3.1.20). We paginate the
    // body ourselves (computePages, TS side), so these hints are ignored
    // uniformly and stripped here — only a hard `<w:br w:type="page"/>` splits a
    // paragraph. Per the package AGENTS.md, honoring vs ignoring the hint must
    // not be mixed. (It was previously honored only inside ruby paragraphs as a
    // stopgap for a ruby line-height drift that the docGrid-aware line metrics
    // have since absorbed: with this gate gone, private/sample-5 — 66 ruby runs,
    // 5 lastRenderedPageBreak hints, 7 pages — is byte-identical and still
    // matches its Word export.)
    let is_break_run = |r: &DocRun| {
        matches!(
            r,
            DocRun::Break {
                break_type: BreakType::Page | BreakType::Column,
                ..
            }
        )
    };
    let has_break = para.runs.iter().any(is_break_run);
    if !has_break {
        // Strip the (ignored) RenderedPage runs so they don't pollute layout.
        let mut p = para;
        for boundary in &mut p.complex_field_boundaries {
            boundary.run_index = p
                .runs
                .iter()
                .take(boundary.run_index)
                .filter(|run| {
                    !matches!(
                        run,
                        DocRun::Break {
                            break_type: BreakType::RenderedPage,
                            ..
                        }
                    )
                })
                .count();
        }
        p.runs.retain(|r| {
            !matches!(
                r,
                DocRun::Break {
                    break_type: BreakType::RenderedPage,
                    ..
                }
            )
        });
        return vec![ParaPiece::Para(p)];
    }

    // Split run chunks on hard page / column breaks; RenderedPage runs are
    // dropped. `seps` records the break kind that separates chunk[i] from
    // chunk[i+1] so we can interleave the matching ParaPiece below.
    let mut chunks: Vec<Vec<DocRun>> = vec![Vec::new()];
    let mut boundary_chunks: Vec<Vec<ComplexFieldBoundaryWire>> = vec![Vec::new()];
    let mut seps: Vec<ParaPiece> = Vec::new();
    for (original_index, run) in para.runs.iter().cloned().enumerate() {
        for boundary in para
            .complex_field_boundaries
            .iter()
            .filter(|boundary| boundary.run_index == original_index)
        {
            let mut boundary = boundary.clone();
            boundary.run_index = chunks.last().map(Vec::len).unwrap_or(0);
            // Seeded and pushed in lock-step with `chunks`.
            // ast-grep-ignore: no-unwrap-in-parser-production
            boundary_chunks.last_mut().unwrap().push(boundary);
        }
        match &run {
            DocRun::Break {
                break_type: BreakType::Page,
                ..
            } => {
                chunks.push(Vec::new());
                boundary_chunks.push(Vec::new());
                seps.push(ParaPiece::PageBreak {
                    same_paragraph_as_previous: false,
                });
            }
            DocRun::Break {
                break_type: BreakType::Column,
                ..
            } => {
                chunks.push(Vec::new());
                boundary_chunks.push(Vec::new());
                seps.push(ParaPiece::ColumnBreak);
            }
            DocRun::Break {
                break_type: BreakType::RenderedPage,
                ..
            } => { /* ignored hint */ }
            // `chunks` is seeded with one Vec and only ever pushed to, so
            // `last_mut()` is always Some.
            // ast-grep-ignore: no-unwrap-in-parser-production
            _ => chunks.last_mut().unwrap().push(run),
        }
    }
    for boundary in para
        .complex_field_boundaries
        .iter()
        .filter(|boundary| boundary.run_index == para.runs.len())
    {
        let mut boundary = boundary.clone();
        boundary.run_index = chunks.last().map(Vec::len).unwrap_or(0);
        // Seeded and pushed in lock-step with `chunks`.
        // ast-grep-ignore: no-unwrap-in-parser-production
        boundary_chunks.last_mut().unwrap().push(boundary);
    }

    let has_visible = |runs: &Vec<DocRun>| {
        runs.iter().any(|r| {
            matches!(r,
            DocRun::Text(t) if !t.text.trim().is_empty())
                || matches!(
                    r,
                    DocRun::Field(_) | DocRun::Image(_) | DocRun::Chart(_) | DocRun::Shape(_)
                )
        })
    };

    // Drop trailing chunks that carry no visible content too — this
    // happens when the paragraph ends with `<w:br w:type="page"/>`
    // (Word's anchored shapes paragraph at the cover commonly does this
    // to force the cover onto its own page; the trailing empty chunk
    // would otherwise emit an extra blank paragraph + page break).
    type SplitParagraphChunks = (
        Vec<Vec<DocRun>>,
        Vec<Vec<ComplexFieldBoundaryWire>>,
        Vec<ParaPiece>,
        Vec<ParaPiece>,
    );
    let (chunks, mut boundary_chunks, seps, trailing_seps): SplitParagraphChunks = {
        let mut c = chunks;
        let mut b = boundary_chunks;
        let mut s = seps;
        let mut trailing = Vec::new();
        while c.last().map(|r| !has_visible(r)).unwrap_or(false) && c.len() > 1 {
            c.pop();
            let removed_boundaries = b.pop().unwrap_or_default();
            if let Some(previous) = b.last_mut() {
                let end_index = c.last().map(Vec::len).unwrap_or(0);
                previous.extend(removed_boundaries.into_iter().map(|mut boundary| {
                    boundary.run_index = end_index;
                    boundary
                }));
            }
            // Each pop removes the empty chunk produced AFTER a hard break at
            // the paragraph end, but the break itself remains authoritative:
            // Para(visible), PageBreak is exactly how Word authors anchored
            // cover/photo callouts. Preserve the separator and emit it after the
            // last visible chunk below.
            if let Some(sep) = s.pop() {
                trailing.push(sep);
            }
        }
        (c, b, s, trailing)
    };

    // A complex-field result may start immediately before a hard break. In
    // that case the first chunk has no visible runs and is intentionally
    // omitted below, but its start event still owns the cached result in the
    // following chunk (ECMA-376 §17.16). Move every structural event from that
    // discarded chunk to the first retained run boundary, preserving event
    // order ahead of boundaries authored in the following chunk itself.
    if chunks
        .first()
        .map(|runs| !has_visible(runs))
        .unwrap_or(false)
        && boundary_chunks.len() > 1
    {
        let mut migrated = std::mem::take(&mut boundary_chunks[0]);
        for boundary in &mut migrated {
            boundary.run_index = 0;
        }
        let following = std::mem::take(&mut boundary_chunks[1]);
        migrated.extend(following);
        boundary_chunks[1] = migrated;
    }

    let chunk_visibility: Vec<bool> = chunks.iter().map(has_visible).collect();
    let mut out: Vec<ParaPiece> = Vec::new();
    for (i, runs) in chunks.into_iter().enumerate() {
        // Drop the leading chunk when it carries no visible content — this
        // happens when the paragraph starts with <w:lastRenderedPageBreak/>
        // (Word's hint duplicating a paragraph-level break that the
        // surrounding section break already covers), OR with a HARD
        // `<w:br w:type="page"/>` (ECMA-376 §17.3.1.20): "this paragraph begins
        // on a new page". The empty chunk carries no runs, but its trailing
        // separator (seps[0], emitted below for chunk 1) is the hard break that
        // MUST still advance the page — dropping it silently would let the
        // paragraph's text overprint whatever ends this page (private/sample-28
        // p.15: an "Annex 4" heading that opens with a page break, followed by a
        // page-anchored floating table, was drawn on the preceding list's page).
        // RenderedPage hints never reach `seps` (they are filtered above), so this
        // never re-honors the ignored hint.
        if i == 0 && !has_visible(&runs) {
            continue;
        }
        // seps[i-1] separates chunk[i-1] from chunk[i]; emit its kind (page vs
        // column) so the boundary type is preserved. Every chunk after the first
        // is preceded by a real hard break — including chunk 1 when chunk 0 was an
        // empty leading chunk (a paragraph that opens with a hard break).
        if i > 0 {
            out.push(match seps.get(i - 1) {
                Some(ParaPiece::ColumnBreak) => ParaPiece::ColumnBreak,
                _ => ParaPiece::PageBreak {
                    same_paragraph_as_previous: chunk_visibility
                        .get(i - 1)
                        .copied()
                        .unwrap_or(false),
                },
            });
        }
        let mut chunk = para.clone();
        chunk.runs = runs;
        chunk.complex_field_boundaries = boundary_chunks.get(i).cloned().unwrap_or_default();
        out.push(ParaPiece::Para(chunk));
    }
    for sep in trailing_seps.into_iter().rev() {
        out.push(match sep {
            ParaPiece::ColumnBreak => ParaPiece::ColumnBreak,
            _ => ParaPiece::PageBreak {
                same_paragraph_as_previous: true,
            },
        });
    }
    if out.is_empty() {
        out.push(ParaPiece::Para(para));
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn piece_shape(piece: ParaPiece) -> String {
        match piece {
            ParaPiece::Para(para) => format!("p:{}", serde_json::to_string(&para).unwrap()),
            ParaPiece::PageBreak {
                same_paragraph_as_previous,
            } => {
                format!("page:{same_paragraph_as_previous}")
            }
            ParaPiece::PageBreakBefore => "pageBreakBefore".into(),
            ParaPiece::ColumnBreak => "column".into(),
        }
    }

    fn old_piece_shape(piece: OldParaPiece) -> String {
        match piece {
            OldParaPiece::Para(para) => format!("p:{}", serde_json::to_string(&para).unwrap()),
            OldParaPiece::PageBreak {
                same_paragraph_as_previous,
            } => {
                format!("page:{same_paragraph_as_previous}")
            }
            OldParaPiece::ColumnBreak => "column".into(),
        }
    }

    #[test]
    fn shared_paragraph_break_normalizer_matches_previous_short_sequence_matrix() {
        let run = |kind| match kind {
            0 => DocRun::Text(Box::new(TextRun {
                text: "x".into(),
                ..Default::default()
            })),
            1 => DocRun::Text(Box::new(TextRun {
                text: " \t".into(),
                ..Default::default()
            })),
            2 => DocRun::Break {
                break_type: BreakType::Line,
                clear: None,
                font_facts: None,
            },
            3 => DocRun::Break {
                break_type: BreakType::Page,
                clear: None,
                font_facts: None,
            },
            4 => DocRun::Break {
                break_type: BreakType::Column,
                clear: None,
                font_facts: None,
            },
            5 => DocRun::Break {
                break_type: BreakType::RenderedPage,
                clear: None,
                font_facts: None,
            },
            _ => unreachable!(),
        };
        for length in 0..=4 {
            for encoded in 0..6usize.pow(length) {
                let mut value = encoded;
                let mut para = DocParagraph::default();
                for _ in 0..length {
                    para.runs.push(run(value % 6));
                    value /= 6;
                }
                for (occurrence_id, run_index) in [para.runs.len(), 0, para.runs.len() + 3, 1]
                    .into_iter()
                    .enumerate()
                {
                    para.complex_field_boundaries
                        .push(ComplexFieldBoundaryWire {
                            occurrence_id: occurrence_id as u32,
                            boundary: "start".into(),
                            run_index,
                            field_type: "other".into(),
                            instruction: String::new(),
                            hyperlink_anchor: None,
                            locked: false,
                        });
                }
                // The previous normalizer plus `endsAtHardBreak` on every
                // paragraph piece that a page or column break follows.
                // A terminal column break now also retains the paragraph mark
                // (WORD_COLUMN_BREAK_MARK_NEXT_COLUMN).
                let terminal_column = matches!(
                    para.runs.iter().rev().find(|run| !matches!(
                        run,
                        DocRun::Break {
                            break_type: BreakType::RenderedPage,
                            ..
                        }
                    )),
                    Some(DocRun::Break {
                        break_type: BreakType::Column,
                        ..
                    })
                );
                let old = old_split_para_on_page_breaks(para.clone());
                let followed: Vec<bool> = (0..old.len())
                    .map(|index| {
                        matches!(
                            old.get(index + 1),
                            Some(OldParaPiece::PageBreak { .. } | OldParaPiece::ColumnBreak)
                        )
                    })
                    .collect();
                // ...and `continuesParagraph` on every piece after the first.
                let mut seen_paragraph = false;
                let mut expected: Vec<_> = old
                    .into_iter()
                    .zip(followed)
                    .map(|(piece, followed)| match piece {
                        OldParaPiece::Para(mut para) => {
                            if followed {
                                para.ends_at_hard_break = Some(true);
                            }
                            if seen_paragraph {
                                para.continues_paragraph = Some(true);
                            }
                            seen_paragraph = true;
                            old_piece_shape(OldParaPiece::Para(para))
                        }
                        piece => old_piece_shape(piece),
                    })
                    .collect();
                if terminal_column {
                    // With no content piece the mark keeps every in-range
                    // field boundary, collapsed onto its start.
                    let mut mark = DocParagraph::default();
                    if !expected.iter().any(|piece| piece.starts_with("p:")) {
                        let mut kept: Vec<_> = para
                            .complex_field_boundaries
                            .iter()
                            .filter(|boundary| boundary.run_index <= para.runs.len())
                            .cloned()
                            .collect();
                        kept.sort_by_key(|boundary| boundary.run_index);
                        for boundary in &mut kept {
                            boundary.run_index = 0;
                        }
                        mark.complex_field_boundaries = kept;
                    } else {
                        mark.continues_paragraph = Some(true);
                    }
                    expected.push(format!("p:{}", serde_json::to_string(&mark).unwrap()));
                }
                let actual: Vec<_> = split_para_on_page_breaks(para, false)
                    .into_iter()
                    .map(piece_shape)
                    .collect();
                assert_eq!(actual, expected, "length={length} encoded={encoded}");
            }
        }
    }
}

#[cfg(test)]
mod split_page_break_mark_tests {
    use super::*;

    #[test]
    fn retained_mark_does_not_create_another_list_item_or_decoration_owner() {
        let numbering = format!(
            r#"<w:numbering xmlns:w="{W_NS}"><w:abstractNum w:abstractNumId="0">
            <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>
            <w:lvlText w:val="%1."/></w:lvl></w:abstractNum>
            <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
        );
        // Without text there is no earlier paragraph piece to own the marker,
        // decorations, or anchors: the retained mark must keep them exactly once.
        for text in ["item", ""] {
            let xml = format!(
                r#"<w:document xmlns:w="{W_NS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
                <w:body><w:p w14:paraId="12345678"><w:pPr>
                <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
                <w:pageBreakBefore/><w:outlineLvl w:val="0"/>
                <w:pBdr><w:bottom w:val="single" w:sz="8"/></w:pBdr><w:shd w:fill="EEEEEE"/>
                <w:framePr w:w="1440" w:h="720"/>
                <w:spacing w:after="140"/><w:ind w:left="240"/><w:rPr><w:sz w:val="36"/></w:rPr>
                </w:pPr><w:bookmarkStart w:id="0" w:name="target"/><w:commentRangeStart w:id="1"/>
                <w:ins w:id="2" w:author="Editor"><w:r><w:t>{text}</w:t><w:br w:type="page"/></w:r></w:ins>
                <w:commentRangeEnd w:id="1"/><w:bookmarkEnd w:id="0"/></w:p>
                <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
                <w:r><w:t>next</w:t></w:r></w:p></w:body></w:document>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let mut num_map = NumberingMap::parse(&numbering, &HashMap::new());
            let elements = parse_body_elements_in_story(
                child_w(doc.root_element(), "body").unwrap(),
                &StyleMap::parse(""),
                &mut num_map,
                &HashMap::new(),
                &ChartMap::default(),
                &HashMap::new(),
                &ThemeColors::default(),
                &HashMap::new(),
                TablePositioningContext::Normal,
                None,
                StoryFlow::MainBody {
                    split_pg_break_and_para_mark: true,
                    lone_break_split_mark: true,
                    white_paper: true,
                },
            );
            let paragraphs: Vec<_> = elements
                .iter()
                .filter_map(|element| match element {
                    BodyElement::Paragraph(p) => Some(p.as_ref()),
                    _ => None,
                })
                .collect();
            let has_text = !text.is_empty();
            assert_eq!(paragraphs.len(), if has_text { 3 } else { 2 });
            assert_eq!(
                paragraphs
                    .iter()
                    .map(|p| p.numbering.as_ref().map(|n| n.text.as_str()))
                    .collect::<Vec<_>>(),
                if has_text {
                    vec![Some("1."), None, Some("2.")]
                } else {
                    vec![Some("1."), Some("2.")]
                }
            );
            let owner = paragraphs[0];
            assert_eq!(owner.paragraph_id.as_deref(), Some("12345678"));
            assert_eq!(owner.bookmarks, ["target"]);
            assert_eq!(owner.comment_marks.len(), 2);
            assert!(owner.borders.is_some() && owner.shading.is_some() && owner.frame_pr.is_some());
            assert!(owner.paragraph_typography_acquisition.is_some());
            assert!(owner.page_break_before);
            assert_eq!(owner.outline_level, Some(0));
            let mark = paragraphs[usize::from(has_text)];
            assert!(mark.runs.is_empty());
            assert_eq!(mark.default_font_size, Some(18.0));
            assert_eq!(mark.space_after, 7.0);
            assert_eq!(mark.indent_left, 12.0);
            if has_text {
                assert!(!owner.run_revisions.is_empty());
                assert!(
                    mark.paragraph_id.is_none()
                        && mark.bookmarks.is_empty()
                        && mark.comment_marks.is_empty()
                );
                assert!(mark.run_revisions.is_empty());
                assert!(
                    mark.borders.is_none() && mark.shading.is_none() && mark.frame_pr.is_none()
                );
                assert!(mark.paragraph_typography_acquisition.is_none());
                assert!(!mark.page_break_before);
                assert!(mark.outline_level.is_none());
            }
        }
    }

    #[test]
    fn split_page_break_paragraph_mark_uses_document_settings() {
        use std::io::{Cursor, Write};
        for (setting, tail, section, expected) in [
            ("<w:splitPgBreakAndParaMark/>", "", "", 3),
            ("<w:splitPgBreakAndParaMark w:val=\"0\"/>", "", "", 2),
            ("", "", "", 2),
            ("<w:splitPgBreakAndParaMark/>", "<w:t>after</w:t>", "", 3),
            // The section start stands for the break only without a split mark
            // (word-section-mark-page-break).
            ("", "", "<w:sectPr/>", 2),
            ("<w:splitPgBreakAndParaMark/>", "", "<w:sectPr/>", 4),
            // Mode 15 keeps the mark in the model too; the break line flags
            // it for layout, which drops it only where it places the line.
            (
                r#"<w:splitPgBreakAndParaMark/><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>"#,
                "",
                "",
                3,
            ),
            (
                r#"<w:splitPgBreakAndParaMark/><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>"#,
                "<w:t>after</w:t>",
                "",
                3,
            ),
        ] {
            for prefix in ["", "<w:t>before</w:t>"] {
                if !section.is_empty() && !prefix.is_empty() {
                    continue;
                }
                let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
                write_test_content_types(&mut writer);
                for (path, xml) in [
                    (
                        "word/document.xml",
                        format!(
                            r#"<w:document xmlns:w="{W_NS}"><w:body><w:p><w:pPr>{section}<w:spacing w:after="140"/><w:ind w:left="240"/><w:rPr><w:sz w:val="36"/></w:rPr></w:pPr><w:r>{prefix}<w:br w:type="page"/>{tail}</w:r></w:p><w:p><w:r><w:t>next</w:t></w:r></w:p></w:body></w:document>"#
                        ),
                    ),
                    (
                        "word/settings.xml",
                        format!(
                            r#"<w:settings xmlns:w="{W_NS}"><w:compat>{setting}</w:compat></w:settings>"#
                        ),
                    ),
                ] {
                    writer
                        .start_file(path, zip::write::SimpleFileOptions::default())
                        .unwrap();
                    writer.write_all(xml.as_bytes()).unwrap();
                }
                let bytes = writer.finish().unwrap().into_inner();
                let document = parse_from_bytes(&bytes).unwrap();
                let streamed =
                    parse_from_bytes_streamed_with_limits(&bytes, None, None, "split-mark-test")
                        .unwrap();
                // word-page-break-line-occupancy facts come from the raw
                // source scan of the streamed body only; the elements agree.
                fn without_break_line_facts(value: &mut serde_json::Value) {
                    match value {
                        serde_json::Value::Object(map) => {
                            for key in ["__breakLine", "__breakLineSplitMark", "__measuredText"] {
                                map.remove(key);
                            }
                            map.values_mut().for_each(without_break_line_facts);
                        }
                        serde_json::Value::Array(items) => {
                            items.iter_mut().for_each(without_break_line_facts)
                        }
                        _ => {}
                    }
                }
                let mut streamed_json = serde_json::to_value(&streamed).unwrap();
                without_break_line_facts(&mut streamed_json);
                assert_eq!(streamed_json, serde_json::to_value(&document).unwrap());
                // The layout path, which carries the facts.
                let document = streamed;
                let offset = usize::from(!prefix.is_empty());
                assert_eq!(
                    document.body.len(),
                    expected + offset,
                    "{setting} / {prefix} / {tail}"
                );
                if !section.is_empty() {
                    assert!(matches!(
                        document.body[expected - 2],
                        BodyElement::SectionBreak { .. }
                    ));
                    continue;
                }
                assert!(matches!(
                    document.body[offset],
                    BodyElement::PageBreak { .. }
                ));
                if let BodyElement::PageBreak {
                    break_line,
                    break_line_split_mark,
                    ..
                } = &document.body[offset]
                {
                    // Only a paragraph holding just the break gets a line,
                    // and in mode 15 only (pre-15 the mark takes the line).
                    let lone_mode_15 = setting.contains("compatibilityMode")
                        && prefix.is_empty()
                        && tail.is_empty();
                    assert_eq!(
                        break_line.is_some(),
                        lone_mode_15
                            || (setting.is_empty() || setting.contains("w:val=\"0\""))
                                && prefix.is_empty()
                                && tail.is_empty(),
                        "{setting} / {prefix} / {tail}"
                    );
                    assert_eq!(*break_line_split_mark == Some(true), lone_mode_15);
                }
                if expected == 3 {
                    let BodyElement::Paragraph(mark) = &document.body[offset + 1] else {
                        panic!("paragraph after break")
                    };
                    assert_eq!(mark.runs.is_empty(), tail.is_empty());
                    assert_eq!(mark.default_font_size, Some(18.0));
                    assert_eq!(mark.space_after, 7.0);
                    assert_eq!(mark.indent_left, 12.0);
                }
            }
        }
    }
}
