//! Tables that continue each other count as one table for conditional formats.
use super::*;

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(super) struct LogicalTableSequenceContext {
    /// Parser-owned identity for one §17.4.37 logical table. The source byte
    /// offset is deterministic within the XML part and survives serde/worker
    /// boundaries without exposing parser-node objects.
    pub(super) sequence_id: usize,
    /// Zero-based authored-row ordinal within the logical table formed by
    /// adjacent source `<w:tbl>` elements.
    ///
    /// Only the row axis is shared here. §17.4.37 does not define how distinct
    /// tblGrid, justification, or bidiVisual values on adjacent source tables
    /// are reconciled, while §17.4.8 defines column membership against the
    /// parent table's grid. Keep each source grid authoritative rather than
    /// making a parser-time physical-grid compatibility guess.
    pub(super) row_offset: usize,
    pub(super) total_rows: usize,
    /// Whether the logical table's FIRST member activates `w:tblLook@firstRow`.
    /// §17.7.6.7 horizontal-band parity origins from the logical table's own
    /// first row, so the band offset is owned by the sequence, not by each
    /// member's local tblLook. `is_first_row`/`lastRow` and each member's
    /// `noHBand` gate remain local because those are per-source-table facts.
    pub(super) sequence_first_row_flag: bool,
}

impl LogicalTableSequenceContext {
    pub(super) fn standalone(node: roxmltree::Node) -> Self {
        Self {
            sequence_id: node.range().start,
            row_offset: 0,
            total_rows: table_row_count(node),
            sequence_first_row_flag: tbl_look_flag(child_w(node, "tblPr"), "firstRow", 0x0020),
        }
    }
}

#[derive(Clone)]
pub(super) struct LogicalTableSequenceFact {
    pub(super) source_offset: usize,
    pub(super) effective_style_id: Option<String>,
    pub(super) row_count: usize,
    pub(super) first_row_flag: bool,
    pub(super) ordinary_flow: bool,
}

#[derive(Clone)]
pub(super) enum LogicalBodySequenceFact {
    Paragraph,
    Table(LogicalTableSequenceFact),
    Section,
    Transparent,
}

/// Resolve §17.4.37 adjacency from parser-independent facts. Both the full DOM
/// adapter and the bounded two-pass cursor use this function, so streaming does
/// not invent a second table-grouping interpretation.
pub(super) fn resolve_logical_table_sequence_facts(
    facts: &[LogicalBodySequenceFact],
    cover_break_after: &[bool],
) -> Vec<Option<LogicalTableSequenceContext>> {
    let mut contexts = vec![None; facts.len()];
    let mut group: Vec<(usize, &LogicalTableSequenceFact)> = Vec::new();
    let flush_group = |group: &mut Vec<(usize, &LogicalTableSequenceFact)>,
                       contexts: &mut [Option<LogicalTableSequenceContext>]| {
        let total_rows = group
            .iter()
            .map(|(_, fact)| fact.row_count)
            .fold(0usize, usize::saturating_add);
        let sequence_id = group.first().map_or(0, |(_, fact)| fact.source_offset);
        let sequence_first_row_flag = group.first().is_some_and(|(_, fact)| fact.first_row_flag);
        let mut row_offset = 0usize;
        for (index, fact) in group.drain(..) {
            contexts[index] = Some(LogicalTableSequenceContext {
                sequence_id,
                row_offset,
                total_rows,
                sequence_first_row_flag,
            });
            row_offset = row_offset.saturating_add(fact.row_count);
        }
    };

    for (index, fact) in facts.iter().enumerate() {
        match fact {
            LogicalBodySequenceFact::Paragraph | LogicalBodySequenceFact::Section => {
                flush_group(&mut group, &mut contexts)
            }
            LogicalBodySequenceFact::Table(fact) => {
                if fact.ordinary_flow {
                    if let Some(effective_style_id) = fact.effective_style_id.as_ref() {
                        if group.first().is_some_and(|(_, first)| {
                            first.effective_style_id.as_ref() != Some(effective_style_id)
                        }) {
                            flush_group(&mut group, &mut contexts);
                        }
                        group.push((index, fact));
                    } else {
                        flush_group(&mut group, &mut contexts);
                        contexts[index] = Some(LogicalTableSequenceContext {
                            sequence_id: fact.source_offset,
                            row_offset: 0,
                            total_rows: fact.row_count,
                            sequence_first_row_flag: fact.first_row_flag,
                        });
                    }
                } else {
                    flush_group(&mut group, &mut contexts);
                    contexts[index] = Some(LogicalTableSequenceContext {
                        sequence_id: fact.source_offset,
                        row_offset: 0,
                        total_rows: fact.row_count,
                        sequence_first_row_flag: fact.first_row_flag,
                    });
                }
            }
            LogicalBodySequenceFact::Transparent => {}
        }
        if cover_break_after.get(index).copied().unwrap_or(false) {
            flush_group(&mut group, &mut contexts);
        }
    }
    flush_group(&mut group, &mut contexts);
    contexts
}

/// Resolve ECMA-376 Part 1 §17.4.37 logical-table membership before parsing
/// individual source tables. Conditional table formatting is defined over the
/// resulting logical row sequence, but authored table/row identity remains
/// intact in the parser model; consequently this prepass supplies ordinals to
/// `parse_table` rather than manufacturing a merged table or a runtime stamp.
pub(super) fn logical_table_sequence_contexts(
    children: &[(roxmltree::Node, bool)],
    style_map: &StyleMap,
    positioning_context: TablePositioningContext,
) -> HashMap<roxmltree::NodeId, LogicalTableSequenceContext> {
    let facts = children
        .iter()
        .map(|(node, _)| match node.tag_name().name() {
            "p" => LogicalBodySequenceFact::Paragraph,
            "tbl" if table_has_rows(*node) => {
                let tbl_pr = child_w(*node, "tblPr");
                LogicalBodySequenceFact::Table(LogicalTableSequenceFact {
                    source_offset: node.range().start,
                    effective_style_id: effective_table_style_id(*node, style_map),
                    row_count: table_row_count(*node),
                    first_row_flag: tbl_look_flag(tbl_pr, "firstRow", 0x0020),
                    ordinary_flow: table_is_ordinary_flow(
                        tbl_pr.and_then(|properties| child_w(properties, "tblpPr")),
                        positioning_context,
                    ),
                })
            }
            "sectPr" => LogicalBodySequenceFact::Section,
            _ => LogicalBodySequenceFact::Transparent,
        })
        .collect::<Vec<_>>();
    resolve_logical_table_sequence_facts(
        &facts,
        &children
            .iter()
            .map(|(_, cover_break_after)| *cover_break_after)
            .collect::<Vec<_>>(),
    )
    .into_iter()
    .enumerate()
    .filter_map(|(index, context)| context.map(|context| (children[index].0.id(), context)))
    .collect()
}
