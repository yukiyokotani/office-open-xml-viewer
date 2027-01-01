//! Shared paragraph hard-break normalization policy. Authoritative page and
//! column breaks become body-level pieces; rendered-page cache hints are
//! removed. A chunk in which nothing is drawn is not a visible paragraph.
//! Leading empty chunks are omitted, while trailing hard breaks are retained
//! and marked as belonging to the source paragraph. splitPgBreakAndParaMark
//! additionally retains the final paragraph mark after a terminal page break;
//! a terminal column break always retains it.

use std::cmp::Ordering;

use crate::origins::{ParagraphOrigin, RunOrigin};
use crate::{
    BreakType, ComplexFieldBoundaryWire, DocParagraph, DocRun, DocxCommentMark, RunRevision,
};

#[cfg(test)]
thread_local! {
    static WORK: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[inline]
fn work(units: usize) {
    #[cfg(test)]
    WORK.with(|value| value.set(value.get() + units));
    #[cfg(not(test))]
    let _ = units;
}

#[allow(clippy::large_enum_variant)]
pub enum ParaPiece {
    Para(DocParagraph),
    PageBreak {
        same_paragraph_as_previous: bool,
    },
    /// §17.3.1.23 pageBreakBefore of a paragraph whose first content is a
    /// column break: the page transition precedes that break and, like the
    /// paragraph property, is satisfied by an empty page start.
    PageBreakBefore,
    ColumnBreak,
}

/// Normalize hard page and column breaks into body-level pieces. Rendered-page
/// hints are removed. Run payloads and field boundaries move once; only the
/// paragraph metadata, with its owning vectors emptied, is cloned per chunk.
pub fn split_para_on_page_breaks(
    para: DocParagraph,
    split_pg_break_and_para_mark: bool,
) -> Vec<ParaPiece> {
    let mut pieces = Vec::new();
    let result = visit_para_on_page_breaks(para, split_pg_break_and_para_mark, |piece| {
        pieces.push(piece);
        Ok::<(), std::convert::Infallible>(())
    });
    match result {
        Ok(()) => pieces,
        Err(never) => match never {},
    }
}

/// Remove rendered-page cache hints (§17.3.3.13 lastRenderedPageBreak) from a
/// paragraph, remapping complex-field boundaries, comment marks and heading
/// parts onto the retained runs.
/// Authored page and column breaks stay in place as runs.
pub fn remove_rendered_page_hints(para: &mut DocParagraph) {
    if !para.complex_field_boundaries.is_empty()
        || !para.comment_marks.is_empty()
        || para.heading_parts.is_some()
    {
        let mut retained_prefix = Vec::with_capacity(para.runs.len() + 1);
        retained_prefix.push(0);
        for run in &para.runs {
            work(1);
            let retained = !matches!(
                run,
                DocRun::Break {
                    break_type: BreakType::RenderedPage,
                    ..
                }
            );
            retained_prefix
                .push(retained_prefix.last().copied().unwrap_or(0) + usize::from(retained));
        }
        for boundary in &mut para.complex_field_boundaries {
            work(1);
            boundary.run_index = retained_prefix[boundary.run_index.min(para.runs.len())];
        }
        for mark in &mut para.comment_marks {
            work(1);
            mark.run_index = retained_prefix[(mark.run_index as usize).min(para.runs.len())] as u32;
        }
        for part in para.heading_parts.iter_mut().flatten() {
            work(1);
            part.end = retained_prefix[part.end.min(para.runs.len())];
        }
    }
    if !para.run_revisions.is_empty() {
        let mut runs = para.runs.iter();
        para.run_revisions.retain(|_| {
            !matches!(
                runs.next(),
                Some(DocRun::Break {
                    break_type: BreakType::RenderedPage,
                    ..
                })
            )
        });
        clear_absent_revisions(&mut para.run_revisions);
    }
    if let Some(origin) = &mut para.origin {
        let mut retained = 0;
        let index = para.runs.iter().map(|run| {
            let hint = matches!(
                run,
                DocRun::Break {
                    break_type: BreakType::RenderedPage,
                    ..
                }
            );
            retained += usize::from(!hint);
            (!hint).then(|| retained - 1)
        });
        let index = index.collect::<Vec<_>>();
        origin.renumber(|run| index[run]);
    }
    para.runs.retain(|run| {
        !matches!(
            run,
            DocRun::Break {
                break_type: BreakType::RenderedPage,
                ..
            }
        )
    });
}

/// A paragraph keeps the run-aligned §17.13.5 sidecar only while one of its
/// runs is a revision.
fn clear_absent_revisions(revisions: &mut Vec<Option<RunRevision>>) {
    if revisions.iter().all(Option::is_none) {
        *revisions = Vec::new();
    }
}

/// A drawing out of the text flow (§20.4.2.3 anchor).
fn is_floating_object(run: &DocRun) -> bool {
    match run {
        DocRun::Image(image) => image.anchor,
        DocRun::Chart(chart) => chart.anchor,
        DocRun::Shape(shape) => !shape.inline,
        _ => false,
    }
}

pub fn visit_para_on_page_breaks<E>(
    mut para: DocParagraph,
    split_pg_break_and_para_mark: bool,
    mut emit: impl FnMut(ParaPiece) -> Result<(), E>,
) -> Result<(), E> {
    let is_hard_break = |run: &DocRun| {
        matches!(
            run,
            DocRun::Break {
                break_type: BreakType::Page | BreakType::Column,
                ..
            }
        )
    };
    if !para.runs.iter().any(is_hard_break) {
        remove_rendered_page_hints(&mut para);
        emit(ParaPiece::Para(para))?;
        return Ok(());
    }

    // ECMA-376 Part 4 §14.8.3.38: only a terminal page break moves the
    // paragraph mark to a new line on the next page. Keep that final empty
    // paragraph with the source paragraph's mark formatting and properties. Word
    // 16 mode 11 also lets this line displace a following near-page-height
    // table; ordinary empty-paragraph layout supplies that behavior unchanged.
    // Rendered-page hints are ignored throughout normalization, not content.
    // A terminal column break always retains the paragraph mark
    // (WORD_COLUMN_BREAK_MARK_NEXT_COLUMN).
    let terminal_break = para.runs.iter().rev().find_map(|run| match run {
        DocRun::Break {
            break_type: BreakType::RenderedPage,
            ..
        } => None,
        DocRun::Break { break_type, .. } => Some(Some(break_type.clone())),
        _ => Some(None),
    });
    let retain_mark = match terminal_break.flatten() {
        Some(BreakType::Page) => split_pg_break_and_para_mark,
        Some(BreakType::Column) => true,
        _ => false,
    };
    let runs = std::mem::take(&mut para.runs);
    let boundaries = std::mem::take(&mut para.complex_field_boundaries);
    // The §17.13.5 sidecar is aligned with the runs, so each piece takes the
    // entries of its own runs; a break's entry goes with the break.
    let mut revisions = std::mem::take(&mut para.run_revisions).into_iter();
    let has_revisions = revisions.len() != 0;
    // The origins of the runs, with the index of each run in its chunk.
    let origin = para.origin.take();
    let mut origins = origin.iter().flat_map(|origin| &origin.runs).peekable();
    let mut origin_chunks: Vec<Vec<RunOrigin>> = vec![Vec::new()];
    let run_count = runs.len();
    let mut boundaries_at =
        (!boundaries.is_empty()).then(|| (0..=run_count).map(|_| Vec::new()).collect::<Vec<_>>());
    for boundary in boundaries {
        work(1);
        if let Some(slot) = boundaries_at
            .as_mut()
            .and_then(|values| values.get_mut(boundary.run_index))
        {
            slot.push(boundary);
        }
    }

    // Each comment mark (§17.13.4), with its chunk: like a field boundary it
    // stands in one piece only, before the run that it stood before.
    let mut comment_marks = std::mem::take(&mut para.comment_marks)
        .into_iter()
        .peekable();
    let mut placed_marks: Vec<(usize, DocxCommentMark)> = Vec::new();

    // Each piece carries every paragraph of a line with style separators
    // (§17.3.2.36), with the end of its runs in that piece: the rest of a
    // heading behind a break is found under the same entry.
    let heading_parts = para.heading_parts.take();
    let mut heading_ends = heading_parts
        .iter()
        .flatten()
        .map(|part| part.end)
        .peekable();
    // The chunk in which each of those paragraphs ends, with its place there.
    let mut placed_heading_ends: Vec<(usize, usize)> = Vec::new();

    let mut chunks: Vec<Vec<DocRun>> = vec![Vec::new()];
    let mut boundary_chunks: Vec<Vec<ComplexFieldBoundaryWire>> = vec![Vec::new()];
    let mut revision_chunks: Vec<Vec<Option<RunRevision>>> = vec![Vec::new()];
    let mut seps = Vec::new();
    for (index, run) in runs.into_iter().enumerate() {
        work(1);
        let local_index = chunks.last().map(Vec::len).unwrap_or(0);
        while let Some(mut mark) = comment_marks.next_if(|mark| mark.run_index as usize <= index) {
            work(1);
            mark.run_index = local_index as u32;
            placed_marks.push((chunks.len() - 1, mark));
        }
        while heading_ends.next_if(|end| *end <= index).is_some() {
            work(1);
            placed_heading_ends.push((chunks.len() - 1, local_index));
        }
        if let Some(boundaries_at) = &mut boundaries_at {
            for mut boundary in std::mem::take(&mut boundaries_at[index]) {
                boundary.run_index = local_index;
                boundary_chunks
                    .last_mut()
                    .expect("seeded with chunks")
                    .push(boundary);
            }
        }
        let revision = revisions.next().flatten();
        let has_place = !matches!(
            run,
            DocRun::Break {
                break_type: BreakType::RenderedPage,
                ..
            }
        ) && !is_hard_break(&run);
        while let Some(origin) = origins.next_if(|origin| origin.run as usize == index) {
            if has_place {
                origin_chunks.last_mut().expect("seeded").push(RunOrigin {
                    run: local_index as u32,
                    ..*origin
                });
            }
        }
        match run {
            DocRun::Break {
                break_type: BreakType::Page,
                ..
            } => {
                chunks.push(Vec::new());
                boundary_chunks.push(Vec::new());
                revision_chunks.push(Vec::new());
                origin_chunks.push(Vec::new());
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
                revision_chunks.push(Vec::new());
                origin_chunks.push(Vec::new());
                seps.push(ParaPiece::ColumnBreak);
            }
            DocRun::Break {
                break_type: BreakType::RenderedPage,
                ..
            } => {}
            run => {
                chunks.last_mut().expect("seeded").push(run);
                if has_revisions {
                    revision_chunks.last_mut().expect("seeded").push(revision);
                }
            }
        }
    }
    // Floating objects alone after the last page break do not take the
    // paragraph mark to the next page (word-anchor-after-terminal-page-break
    // in the renderer compatibility inventory): they stand before the break.
    if !split_pg_break_and_para_mark
        && matches!(seps.last(), Some(ParaPiece::PageBreak { .. }))
        && chunks.last().is_some_and(|runs| {
            runs.iter().any(is_floating_object)
                && runs
                    .iter()
                    .all(|run| is_floating_object(run) || matches!(run, DocRun::AnchorHost(_)))
        })
    {
        let before = chunks.len() - 2;
        let first = chunks[before].len() as u32;
        for (chunk, end) in &mut placed_heading_ends {
            if *chunk == before + 1 {
                (*chunk, *end) = (before, first as usize + *end);
            }
        }
        let objects = std::mem::take(&mut origin_chunks[before + 1]);
        origin_chunks[before].extend(objects.into_iter().map(|origin| RunOrigin {
            run: first + origin.run,
            ..origin
        }));
        let objects = std::mem::take(&mut chunks[before + 1]);
        chunks[before].extend(objects);
        let objects = std::mem::take(&mut revision_chunks[before + 1]);
        revision_chunks[before].extend(objects);
    }
    let local_index = chunks.last().map(Vec::len).unwrap_or(0);
    placed_marks.extend(comment_marks.map(|mut mark| {
        work(1);
        mark.run_index = local_index as u32;
        (chunks.len() - 1, mark)
    }));
    placed_heading_ends.extend(heading_ends.map(|_| (chunks.len() - 1, local_index)));
    if let Some(boundaries_at) = &mut boundaries_at {
        for mut boundary in std::mem::take(&mut boundaries_at[run_count]) {
            boundary.run_index = local_index;
            boundary_chunks.last_mut().expect("seeded").push(boundary);
        }
    }

    // Of blank text, a line to fill in (an underlined tab or no-break space, a
    // tab with a leader) and a ruby are drawn.
    let tab_leader = para.tab_stops.iter().any(|stop| stop.leader != "none");
    let has_visible = |runs: &[DocRun]| {
        runs.iter().any(|run| match run {
            DocRun::Text(text) => {
                !text.text.trim().is_empty()
                    || text.ruby.is_some()
                    || (text.underline && text.text.contains(['\t', '\u{a0}']))
                    || (tab_leader && text.text.contains('\t'))
            }
            DocRun::PTab { leader, .. } => leader != "none",
            DocRun::Field(_)
            | DocRun::Image(_)
            | DocRun::UnavailableDrawing(_)
            | DocRun::Chart(_)
            | DocRun::Shape(_)
            | DocRun::Math { .. } => true,
            DocRun::AnchorHost(_) | DocRun::Break { .. } => false,
        })
    };
    let mut retained_chunks = chunks.len();
    while retained_chunks > 1 && !has_visible(&chunks[retained_chunks - 1]) {
        work(1);
        retained_chunks -= 1;
    }
    let trailing = seps.split_off(retained_chunks - 1);
    let removed_boundaries = boundary_chunks.split_off(retained_chunks);
    chunks.truncate(retained_chunks);
    let end = chunks.last().map(Vec::len).unwrap_or(0);
    let previous = boundary_chunks.last_mut().expect("seeded with chunks");
    for mut boundary in removed_boundaries.into_iter().flatten() {
        work(1);
        boundary.run_index = end;
        previous.push(boundary);
    }
    if chunks.first().is_some_and(|runs| !has_visible(runs)) && boundary_chunks.len() > 1 {
        let mut migrated = std::mem::take(&mut boundary_chunks[0]);
        for boundary in &mut migrated {
            boundary.run_index = 0;
        }
        migrated.extend(std::mem::take(&mut boundary_chunks[1]));
        boundary_chunks[1] = migrated;
    }

    let visibility: Vec<bool> = chunks.iter().map(|runs| has_visible(runs)).collect();
    // The marks of a chunk that is not kept move to the nearest place that is.
    for (chunk, mark) in &mut placed_marks {
        if *chunk >= retained_chunks {
            (*chunk, mark.run_index) = (retained_chunks - 1, end as u32);
        }
        if *chunk == 0 && !visibility[0] {
            (*chunk, mark.run_index) = (1, 0);
        }
    }
    let mut placed_marks = placed_marks.into_iter().peekable();
    let mut emitted = false;
    let mut emitted_paragraph = false;
    // §17.3.1.23 pageBreakBefore starts the paragraph on a new page; when its
    // first content is a column break, that page transition precedes the
    // break, so no later piece may reapply it after the column break.
    let leads_with_column_break = !visibility.first().copied().unwrap_or(false)
        && matches!(
            seps.first().or(trailing.first()),
            Some(ParaPiece::ColumnBreak)
        );
    if para.page_break_before && leads_with_column_break {
        emit(ParaPiece::PageBreakBefore)?;
        para.page_break_before = false;
    }
    for (index, runs) in chunks.into_iter().enumerate() {
        if index == 0 && !has_visible(&runs) {
            continue;
        }
        if index > 0 {
            emit(match seps.get(index - 1) {
                Some(ParaPiece::ColumnBreak) => ParaPiece::ColumnBreak,
                _ => ParaPiece::PageBreak {
                    same_paragraph_as_previous: visibility.get(index - 1).copied().unwrap_or(false),
                },
            })?;
        }
        let mut chunk = para.clone();
        chunk.heading_parts = heading_parts.as_ref().map(|parts| {
            let mut parts = parts.clone();
            for (part, (at, end)) in parts.iter_mut().zip(&placed_heading_ends) {
                work(1);
                part.end = match at.cmp(&index) {
                    Ordering::Less => 0,
                    Ordering::Equal => *end,
                    Ordering::Greater => runs.len(),
                };
            }
            parts
        });
        chunk.runs = runs;
        chunk.run_revisions = std::mem::take(&mut revision_chunks[index]);
        clear_absent_revisions(&mut chunk.run_revisions);
        chunk.origin = origin.as_ref().map(|origin| {
            Box::new(ParagraphOrigin {
                element: origin.element,
                runs: std::mem::take(&mut origin_chunks[index]),
            })
        });
        if emitted_paragraph {
            chunk.continues_paragraph = Some(true);
        }
        chunk.complex_field_boundaries = std::mem::take(&mut boundary_chunks[index]);
        while let Some((_, mark)) = placed_marks.next_if(|(chunk, _)| *chunk == index) {
            chunk.comment_marks.push(mark);
        }
        // A break follows this piece: an interior separator, or a trailing one
        // after the last retained chunk.
        if index < seps.len() || (index + 1 == retained_chunks && !trailing.is_empty()) {
            chunk.ends_at_hard_break = Some(true);
        }
        emit(ParaPiece::Para(chunk))?;
        emitted = true;
        emitted_paragraph = true;
    }
    for sep in trailing {
        emit(match sep {
            ParaPiece::ColumnBreak => ParaPiece::ColumnBreak,
            _ => ParaPiece::PageBreak {
                same_paragraph_as_previous: true,
            },
        })?;
        emitted = true;
    }
    if retain_mark || !emitted {
        if retain_mark && emitted_paragraph {
            // ECMA-376 Part 4 §14.8.3.38 moves the existing paragraph's
            // mark; it does not introduce another list item (§17.9) or source
            // paragraph. Normalization policy: the content piece owns its
            // marker, decorations, frame, outline entry, and source anchors
            // (§17.13.4/§17.13.6, MS-DOCX §2.6.2.3). The synthetic mark line
            // retains font/line metrics, indents, and spacing, but must not
            // repaint those owners or reapply pageBreakBefore. Clear both
            // border projections so typography acquisition cannot restore ink.
            // With no content piece, this is the only paragraph and keeps its
            // ownership metadata; the page-break pieces do not own it.
            para.numbering = None;
            para.paragraph_id = None;
            para.bookmarks.clear();
            para.borders = None;
            para.paragraph_typography_acquisition = None;
            para.shading = None;
            para.frame_pr = None;
            para.outline_level = None;
            para.page_break_before = false;
        } else {
            para.heading_parts = heading_parts.map(|mut parts| {
                parts.iter_mut().for_each(|part| part.end = 0);
                parts
            });
        }
        // The comment marks that no emitted piece took stay with the mark, at
        // the start of its empty paragraph.
        para.comment_marks = placed_marks.map(|(_, mark)| mark).collect();
        para.origin = origin.as_ref().map(|origin| {
            Box::new(ParagraphOrigin {
                element: origin.element,
                runs: Vec::new(),
            })
        });
        if emitted_paragraph {
            para.continues_paragraph = Some(true);
        }
        // Field boundaries (§17.16) that no emitted piece took, such as the end
        // of a field that began in an earlier paragraph, stay with the mark.
        if !emitted_paragraph {
            para.complex_field_boundaries = boundary_chunks
                .iter_mut()
                .flat_map(std::mem::take)
                .map(|mut boundary| {
                    boundary.run_index = 0;
                    boundary
                })
                .collect();
        }
        emit(ParaPiece::Para(para))?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn measured<T>(operation: impl FnOnce() -> T) -> (T, usize) {
        WORK.with(|value| value.set(0));
        let result = operation();
        let work = WORK.with(|value| value.get());
        (result, work)
    }

    #[test]
    fn floating_objects_after_a_terminal_page_break_stay_before_it() {
        let shape = |inline| {
            DocRun::Shape(Box::new(crate::ShapeRun {
                inline,
                ..Default::default()
            }))
        };
        let pieces = |tail: Vec<DocRun>, split| {
            let mut runs = vec![DocRun::Break {
                break_type: BreakType::Page,
                clear: None,
                font_facts: None,
            }];
            runs.extend(tail);
            split_para_on_page_breaks(
                DocParagraph {
                    runs,
                    ..Default::default()
                },
                split,
            )
            .into_iter()
            .map(|piece| match piece {
                ParaPiece::Para(para) => format!("P{}", para.runs.len()),
                _ => "|".into(),
            })
            .collect::<String>()
        };
        assert_eq!(pieces(vec![shape(false)], false), "P1|");
        // Content in the line opens the next page, with the objects beside it.
        assert_eq!(pieces(vec![shape(true)], false), "|P1");
        assert_eq!(pieces(vec![shape(false), shape(true)], false), "|P2");
        // splitPgBreakAndParaMark (Part 4 §14.8.3.38) moves the mark.
        assert_eq!(pieces(vec![shape(false)], true), "|P1");
    }

    #[test]
    fn split_mark_follows_the_last_page_or_column_break() {
        for (last, paragraph_count) in [(BreakType::Page, 1), (BreakType::Column, 1)] {
            let pieces = split_para_on_page_breaks(
                DocParagraph {
                    runs: vec![
                        DocRun::Break {
                            break_type: BreakType::Page,
                            clear: None,
                            font_facts: None,
                        },
                        DocRun::Break {
                            break_type: last.clone(),
                            clear: None,
                            font_facts: None,
                        },
                    ],
                    ..Default::default()
                },
                true,
            );
            assert_eq!(pieces.len(), 2 + paragraph_count);
            assert!(matches!(pieces[0], ParaPiece::PageBreak { .. }));
            match last {
                BreakType::Column => assert!(matches!(pieces[1], ParaPiece::ColumnBreak)),
                _ => assert!(matches!(pieces[1], ParaPiece::PageBreak { .. })),
            }
            assert!(matches!(&pieces[2], ParaPiece::Para(p) if p.runs.is_empty()));
        }
    }

    #[test]
    fn terminal_column_break_keeps_its_mark_beside_rendered_page_hints() {
        // A w:lastRenderedPageBreak cache hint on either side of the break must
        // not hide the terminal column break (WORD_COLUMN_BREAK_MARK_NEXT_COLUMN).
        let hint = || DocRun::Break {
            break_type: BreakType::RenderedPage,
            clear: None,
            font_facts: None,
        };
        let column = || DocRun::Break {
            break_type: BreakType::Column,
            clear: None,
            font_facts: None,
        };
        for runs in [vec![hint(), column()], vec![column(), hint()]] {
            let pieces = split_para_on_page_breaks(
                DocParagraph {
                    runs,
                    ..Default::default()
                },
                false,
            );
            assert_eq!(pieces.len(), 2);
            assert!(matches!(pieces[0], ParaPiece::ColumnBreak));
            assert!(matches!(&pieces[1], ParaPiece::Para(p) if p.runs.is_empty()));
        }
    }

    #[test]
    fn terminal_column_break_keeps_its_mark_whatever_split_pg_break_and_para_mark() {
        // §14.8.3.38 governs page-break marks only: a column-break mark moves to
        // the next column with the setting absent or present
        // (WORD_COLUMN_BREAK_MARK_NEXT_COLUMN).
        for split in [false, true] {
            let pieces = split_para_on_page_breaks(
                DocParagraph {
                    runs: vec![
                        DocRun::Text(Box::new(crate::TextRun {
                            text: "A".into(),
                            ..Default::default()
                        })),
                        DocRun::Break {
                            break_type: BreakType::Column,
                            clear: None,
                            font_facts: None,
                        },
                    ],
                    ..Default::default()
                },
                split,
            );
            assert_eq!(pieces.len(), 3, "split={split}");
            assert!(matches!(&pieces[0], ParaPiece::Para(p) if p.runs.len() == 1));
            assert!(matches!(pieces[1], ParaPiece::ColumnBreak));
            assert!(matches!(&pieces[2], ParaPiece::Para(p) if p.runs.is_empty()));
        }
    }

    #[test]
    fn page_break_before_precedes_a_leading_column_break() {
        let pieces = split_para_on_page_breaks(
            DocParagraph {
                page_break_before: true,
                runs: vec![
                    DocRun::Break {
                        break_type: BreakType::RenderedPage,
                        clear: None,
                        font_facts: None,
                    },
                    DocRun::Break {
                        break_type: BreakType::Column,
                        clear: None,
                        font_facts: None,
                    },
                ],
                ..Default::default()
            },
            false,
        );
        // The paragraph's own transition, satisfied by an empty page start,
        // not an unconditional page break.
        assert_eq!(pieces.len(), 3);
        assert!(matches!(pieces[0], ParaPiece::PageBreakBefore));
        assert!(matches!(pieces[1], ParaPiece::ColumnBreak));
        assert!(matches!(&pieces[2], ParaPiece::Para(p) if !p.page_break_before));
    }

    #[test]
    fn break_only_mark_keeps_the_end_of_a_field_from_an_earlier_paragraph() {
        // A field begun in an earlier paragraph ends after this paragraph's
        // column break (a rendered-page hint before the break routes it
        // through the splitter): the end boundary stays with the mark.
        let boundary = |run_index| crate::ComplexFieldBoundaryWire {
            occurrence_id: 7,
            boundary: "end".into(),
            run_index,
            field_type: "other".into(),
            instruction: "PAGE".into(),
            hyperlink_anchor: None,
            locked: false,
        };
        for runs in [
            vec![
                DocRun::Break {
                    break_type: BreakType::RenderedPage,
                    clear: None,
                    font_facts: None,
                },
                DocRun::Break {
                    break_type: BreakType::Column,
                    clear: None,
                    font_facts: None,
                },
            ],
            vec![DocRun::Break {
                break_type: BreakType::Column,
                clear: None,
                font_facts: None,
            }],
        ] {
            let end = runs.len();
            let pieces = split_para_on_page_breaks(
                DocParagraph {
                    runs,
                    complex_field_boundaries: vec![boundary(end)],
                    ..Default::default()
                },
                false,
            );
            let ParaPiece::Para(mark) = pieces.last().unwrap() else {
                panic!("the mark paragraph is last");
            };
            assert_eq!(mark.complex_field_boundaries.len(), 1);
            let kept = &mark.complex_field_boundaries[0];
            assert_eq!(
                (kept.occurrence_id, kept.boundary.as_str(), kept.run_index),
                (7, "end", 0)
            );
        }
    }

    /// ECMA-376 §17.13.5: the revision sidecar names its runs by position, so
    /// a removed page hint or a split must not move a deletion onto kept text.
    #[test]
    fn run_revisions_stay_with_their_runs() {
        let text = |value: &str| {
            DocRun::Text(Box::new(crate::TextRun {
                text: value.into(),
                ..Default::default()
            }))
        };
        let stop = |break_type| DocRun::Break {
            break_type,
            clear: None,
            font_facts: None,
        };
        let deletion = || {
            Some(crate::RunRevision {
                kind: "deletion".into(),
                id: None,
                author: None,
                date: None,
                typography_id: Default::default(),
                paired_move: false,
                inserted_by: None,
            })
        };
        let pieces = |break_type| {
            split_para_on_page_breaks(
                DocParagraph {
                    runs: vec![
                        text("deleted"),
                        stop(break_type),
                        text("kept"),
                        text("deleted too"),
                        text("kept"),
                    ],
                    run_revisions: vec![deletion(), None, None, deletion(), None],
                    ..Default::default()
                },
                false,
            )
            .into_iter()
            .filter_map(|piece| match piece {
                ParaPiece::Para(para) => Some(
                    para.run_revisions
                        .iter()
                        .map(Option::is_some)
                        .collect::<Vec<_>>(),
                ),
                _ => None,
            })
            .collect::<Vec<_>>()
        };
        assert_eq!(
            pieces(BreakType::RenderedPage),
            [[true, false, true, false]]
        );
        for hard in [BreakType::Page, BreakType::Column] {
            assert_eq!(pieces(hard), [vec![true], vec![false, true, false]]);
        }
    }

    /// §17.13.4: a comment mark stands once, before the run it was written
    /// before, whichever breaks and page hints stand around it.
    #[test]
    fn comment_marks_stay_with_their_runs() {
        // A letter is a text run, ' ' a blank one, '|' the break, '~' a
        // rendered-page hint; '[', ']' and '^' are the marks of a comment.
        let split = |written: &str, hard: BreakType| {
            let mut para = DocParagraph::default();
            for character in written.chars() {
                let kind = match character {
                    '[' => "rangeStart",
                    ']' => "rangeEnd",
                    '^' => "reference",
                    _ => {
                        let stop = match character {
                            '|' => Some(hard.clone()),
                            '~' => Some(BreakType::RenderedPage),
                            _ => None,
                        };
                        para.runs.push(match stop {
                            Some(break_type) => DocRun::Break {
                                break_type,
                                clear: None,
                                font_facts: None,
                            },
                            None => DocRun::Text(Box::new(crate::TextRun {
                                text: character.into(),
                                ..Default::default()
                            })),
                        });
                        continue;
                    }
                };
                para.comment_marks.push(DocxCommentMark {
                    id: "0".into(),
                    kind: kind.into(),
                    run_index: para.runs.len() as u32,
                });
            }
            let mut shown = String::new();
            for piece in split_para_on_page_breaks(para, false) {
                let ParaPiece::Para(para) = piece else {
                    shown.push('|');
                    continue;
                };
                for index in 0..=para.runs.len() {
                    for mark in &para.comment_marks {
                        if mark.run_index as usize == index {
                            shown.push(match mark.kind.as_str() {
                                "rangeStart" => '[',
                                "rangeEnd" => ']',
                                _ => '^',
                            });
                        }
                    }
                    if let Some(DocRun::Text(text)) = para.runs.get(index) {
                        shown.push_str(&text.text);
                    }
                }
            }
            shown
        };
        for hard in [BreakType::Page, BreakType::Column] {
            for (written, expected) in [
                ("a[x]^b", "a[x]^b"),
                ("a~b[x]^c", "ab[x]^c"),
                ("a[x~y]^~b", "a[xy]^b"),
                ("a[x]^|b", "a[x]^|b"),
                ("a|b[x]^c", "a|b[x]^c"),
                ("a|[x]^", "a|[x]^"),
                ("|[x]^b", "|[x]^b"),
                ("a[x|y]^b", "a[x|y]^b"),
                ("a[x]|^b", "a[x]|^b"),
                ("a|b[x]^c|d", "a|b[x]^c|d"),
                ("a[x|y|z]^b", "a[x|y|z]^b"),
                ("a|b|c[x]^", "a|b|c[x]^"),
                ("~a~|~b[~x]^c", "a|b[x]^c"),
                // The part before the first or after the last break goes
                // where nothing is drawn in it.
                ("[ |x]^b", "|[x]^b"),
                ("a[x| ]^", "a[x]^|"),
                ("a[x||]^", "a[x]^||"),
            ] {
                assert_eq!(split(written, hard.clone()), expected, "{written}");
            }
        }
    }

    /// The paragraphs that style separators join (§17.3.2.36) keep their runs
    /// in every piece, whichever breaks and page hints stand in the line.
    #[test]
    fn heading_parts_keep_their_runs() {
        // A letter is a text run, '|' the break, '~' a rendered-page hint and
        // '/' the end of a paragraph that a style separator joins to the next.
        let split = |written: &str| {
            let mut para = DocParagraph::default();
            let mut parts = Vec::new();
            for character in written.chars() {
                let stop = match character {
                    '/' => {
                        parts.push(para.runs.len());
                        continue;
                    }
                    '|' => Some(BreakType::Page),
                    '~' => Some(BreakType::RenderedPage),
                    _ => None,
                };
                para.runs.push(match stop {
                    Some(break_type) => DocRun::Break {
                        break_type,
                        clear: None,
                        font_facts: None,
                    },
                    None => DocRun::Text(Box::new(crate::TextRun {
                        text: character.into(),
                        ..Default::default()
                    })),
                });
            }
            parts.push(para.runs.len());
            para.heading_parts = Some(
                parts
                    .into_iter()
                    .map(|end| crate::HeadingPart {
                        end,
                        ..Default::default()
                    })
                    .collect(),
            );
            let mut shown = String::new();
            for piece in split_para_on_page_breaks(para, false) {
                let ParaPiece::Para(para) = piece else {
                    shown.push('|');
                    continue;
                };
                let mut start = 0;
                for part in para.heading_parts.expect("every piece has the parts") {
                    for run in &para.runs[start..part.end] {
                        if let DocRun::Text(text) = run {
                            shown.push_str(&text.text);
                        }
                    }
                    start = part.end;
                    shown.push('/');
                }
                assert_eq!(start, para.runs.len(), "{written}");
            }
            shown
        };
        for (written, expected) in [
            ("a/b", "a/b/"),
            ("~a/b", "a/b/"),
            ("a~/~b/~c~", "a/b/c/"),
            ("|a/b", "|a/b/"),
            ("a|b/c", "a//|b/c/"),
            ("a/|b", "a//|/b/"),
            ("a|/b", "a//|/b/"),
            ("~a|~b/c~d/e", "a///|b/cd/e/"),
            ("a/b|", "a/b/|"),
        ] {
            assert_eq!(split(written), expected, "{written}");
        }
    }

    #[test]
    fn retained_mark_keeps_run_indexed_metadata_in_range() {
        let pieces = split_para_on_page_breaks(
            DocParagraph {
                runs: vec![
                    DocRun::Break {
                        break_type: BreakType::RenderedPage,
                        clear: None,
                        font_facts: None,
                    },
                    DocRun::Break {
                        break_type: BreakType::Column,
                        clear: None,
                        font_facts: None,
                    },
                ],
                run_revisions: vec![None, None],
                comment_marks: vec![crate::DocxCommentMark {
                    id: "0".into(),
                    kind: "rangeEnd".into(),
                    run_index: 2,
                }],
                ..Default::default()
            },
            false,
        );
        let ParaPiece::Para(mark) = pieces.last().unwrap() else {
            panic!("the mark paragraph is last");
        };
        assert!(mark.runs.is_empty());
        assert!(mark.run_revisions.is_empty());
        assert!(mark
            .comment_marks
            .iter()
            .all(|entry| entry.run_index as usize <= mark.runs.len()));
    }

    #[test]
    fn sink_error_stops_before_later_paragraph_emission() {
        let para = DocParagraph {
            runs: vec![
                DocRun::Text(Box::new(crate::TextRun {
                    text: "a".into(),
                    ..Default::default()
                })),
                DocRun::Break {
                    break_type: BreakType::Page,
                    clear: None,
                    font_facts: None,
                },
                DocRun::Text(Box::new(crate::TextRun {
                    text: "b".into(),
                    ..Default::default()
                })),
            ],
            ..Default::default()
        };
        let mut calls = 0;
        let result = visit_para_on_page_breaks(para, false, |_| {
            calls += 1;
            Err("stop")
        });
        assert_eq!(result, Err("stop"));
        assert_eq!(calls, 1);
    }

    #[test]
    fn top_line_punct_source_excluded_reaches_every_piece() {
        let text = |text: &str| {
            DocRun::Text(Box::new(crate::TextRun {
                text: text.into(),
                ..Default::default()
            }))
        };
        let pieces = |source_tab: bool| {
            let para = DocParagraph {
                top_line_punct: true,
                top_line_punct_source_excluded: source_tab,
                runs: vec![
                    text("a"),
                    DocRun::Break {
                        break_type: BreakType::Page,
                        clear: None,
                        font_facts: None,
                    },
                    text("b"),
                ],
                ..Default::default()
            };
            let mut flags = Vec::new();
            visit_para_on_page_breaks::<()>(para, false, |piece| {
                if let ParaPiece::Para(p) = piece {
                    flags.push(p.top_line_punct_source_excluded);
                }
                Ok(())
            })
            .unwrap();
            flags
        };
        assert_eq!(pieces(true), vec![true, true]);
        assert_eq!(pieces(false), vec![false, false]);
    }

    #[test]
    fn fragmented_runs_are_processed_without_quadratic_boundary_scans() {
        let mut para = DocParagraph::default();
        for index in 0..20_000 {
            para.runs.push(if index % 2 == 0 {
                DocRun::Text(Box::new(crate::TextRun {
                    text: "x".into(),
                    ..Default::default()
                }))
            } else {
                DocRun::Break {
                    break_type: BreakType::Page,
                    clear: None,
                    font_facts: None,
                }
            });
            para.complex_field_boundaries
                .push(ComplexFieldBoundaryWire {
                    occurrence_id: index as u32,
                    boundary: "start".into(),
                    run_index: index,
                    field_type: "other".into(),
                    instruction: String::new(),
                    hyperlink_anchor: None,
                    locked: false,
                });
        }
        let mut count = 0;
        let (_, work) = measured(|| {
            visit_para_on_page_breaks(para, false, |_| {
                count += 1;
                Ok::<(), ()>(())
            })
            .unwrap()
        });
        assert_eq!(count, 20_000);
        assert!(work <= 60_000, "work={work}");
    }

    #[test]
    fn no_hard_break_prefix_remap_is_linear_in_runs_and_boundaries() {
        let mut para = DocParagraph::default();
        for index in 0..20_000 {
            para.runs.push(if index % 2 == 0 {
                DocRun::Break {
                    break_type: BreakType::RenderedPage,
                    clear: None,
                    font_facts: None,
                }
            } else {
                DocRun::Text(Box::new(crate::TextRun {
                    text: "x".into(),
                    ..Default::default()
                }))
            });
            para.complex_field_boundaries
                .push(ComplexFieldBoundaryWire {
                    occurrence_id: index as u32,
                    boundary: "start".into(),
                    run_index: index,
                    field_type: "other".into(),
                    instruction: String::new(),
                    hyperlink_anchor: None,
                    locked: false,
                });
        }
        let (_, work) = measured(|| split_para_on_page_breaks(para, false));
        assert_eq!(work, 40_000);
    }

    #[test]
    fn trailing_boundary_relocation_moves_each_boundary_once() {
        let mut para = DocParagraph::default();
        for index in 0..20_000 {
            para.runs.push(DocRun::Break {
                break_type: BreakType::Page,
                clear: None,
                font_facts: None,
            });
            para.complex_field_boundaries
                .push(ComplexFieldBoundaryWire {
                    occurrence_id: index as u32,
                    boundary: "start".into(),
                    run_index: index,
                    field_type: "other".into(),
                    instruction: String::new(),
                    hyperlink_anchor: None,
                    locked: false,
                });
        }
        let (_, work) = measured(|| split_para_on_page_breaks(para, false));
        assert!(work <= 80_000, "work={work}");
    }
}
