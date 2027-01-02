//! Streaming cursors over the main document body.
use super::*;

#[derive(Clone)]
struct StreamedSectionFact {
    refs: SectionRefs,
    title_page: bool,
    /// `section_character_grid_delta_pt` of this sectPr, for its stories.
    character_grid_delta: f64,
}

struct DocumentBodyPreflight {
    plan: DocumentBodyPlan,
    table_sequences: Vec<Option<LogicalTableSequenceContext>>,
    sections: Vec<StreamedSectionFact>,
    /// §17.11.5/.11 numbering of every body section, in body order.
    section_note_numbering: Vec<crate::types::SectionNoteNumberingWire>,
    /// `section_character_grid_delta_pt` of every body section, in body order.
    section_character_deltas: Vec<f64>,
    final_body_block_ordinal: Option<usize>,
    section: SectionProps,
    ref_leading_breaks: HashMap<String, String>,
    ref_budget_exceeded: bool,
    /// Move containers of the body that are half of a move (`move_ranges`).
    paired_moves: PairedMoves,
    /// By source block, `SourceBlocks::sequence_facts` for the final view.
    source_sequence_facts: Vec<Option<LogicalBodySequenceFact>>,
    /// Projected §17.2.1 `w:background` element, when authored.
    background_xml: Option<Vec<u8>>,
}

/// First pass over `word/document.xml`. Only cross-block facts survive this
/// pass; every temporary `roxmltree` arena is scoped to one logical body block.
/// This preserves WordprocessingML's story-order semantics without retaining a
/// DOM proportional to the complete uncompressed part.
fn preflight_document_body(
    zip: &mut Zip,
    environment: &DocumentParseEnvironment,
    source: &SourceBlocks,
) -> Result<DocumentBodyPreflight, String> {
    let mut blocks = open_document_body_blocks(zip, environment)?;
    let mut sequence_facts = Vec::new();
    let mut source_sequence_facts = Vec::new();
    let mut sections = Vec::new();
    let mut section_note_numbering = Vec::new();
    let mut section_character_deltas = Vec::new();
    let mut running_refs = SectionRefs::default();
    let mut final_candidate: Option<(usize, SectionProps, SectionPlacementWire)> = None;
    let mut emitted_section_break_candidates = 0usize;
    let mut ref_instructions = RefInstructionCollector::default();

    while let Some(block) = blocks.next_block(&environment.style_map)? {
        for section in blocks.take_dropped_sections() {
            if let Ok(document) = parse_guarded(&section) {
                merge_section_refs(
                    document.root_element(),
                    &environment.rel_map,
                    &mut running_refs,
                );
            }
        }
        // A block that no deletion touches gives the markup view's fact.
        let known = block
            .source_ordinal
            .and_then(|ordinal| source.sequence_facts.get(ordinal));
        if let Some(Some(fact)) = known {
            sequence_facts.push(fact.clone());
            final_candidate = None;
            continue;
        }
        let xml = std::str::from_utf8(&block.xml)
            .map_err(|error| format!("{DOCUMENT_PART}: projected block is not UTF-8: {error}"))?;
        let document = parse_guarded(xml)
            .map_err(|error| format!("{DOCUMENT_PART}: projected block: {error}"))?;
        let root = document.root_element();
        validate_paragraph_ilvls(root)?;
        environment
            .revision_view
            .observe_block(block.elements, root);
        // Skip field checks for the common no-field block. A begin and its
        // instrText may occur in different projected blocks.
        let possible_field = block.elements.hold(BlockElements::COMPLEX_FIELD);
        let possible_move = block.elements.hold(BlockElements::MOVE);
        if let Some(sect_pr) = body_block_section_properties(root) {
            emitted_section_break_candidates = emitted_section_break_candidates.saturating_add(1);
            section_note_numbering.push(section_note_numbering_wire(sect_pr));
            section_character_deltas.push(section_character_grid_delta_pt(Some(sect_pr)));
        }

        sequence_facts.push(match block.local_name.as_str() {
            "p" => LogicalBodySequenceFact::Paragraph,
            "tbl" if table_has_rows(root) => {
                let tbl_pr = child_w(root, "tblPr");
                LogicalBodySequenceFact::Table(LogicalTableSequenceFact {
                    source_offset: block.source_offset,
                    effective_style_id: effective_table_style_id(root, &environment.style_map),
                    row_count: table_row_count(root),
                    first_row_flag: tbl_look_flag(tbl_pr, "firstRow", 0x0020),
                    ordinary_flow: table_is_ordinary_flow(
                        tbl_pr.and_then(|properties| child_w(properties, "tblpPr")),
                        TablePositioningContext::Normal,
                    ),
                })
            }
            "sectPr" => LogicalBodySequenceFact::Section,
            _ => LogicalBodySequenceFact::Transparent,
        });

        if !environment.revision_view.is_final() {
            let only_fact =
                !possible_field && !possible_move && !block.elements.hold(BlockElements::SECTION);
            source_sequence_facts.push(sequence_facts.last().filter(|_| only_fact).cloned());
        }

        if possible_move {
            blocks.projector.move_ranges.observe_story(root);
        }
        for node in root.descendants().filter(roxmltree::Node::is_element) {
            if possible_field {
                ref_instructions.observe_node(node);
            }
            if is_w_ns(node.tag_name().namespace()) && node.tag_name().name() == "sectPr" {
                merge_section_refs(node, &environment.rel_map, &mut running_refs);
                sections.push(StreamedSectionFact {
                    refs: running_refs.clone(),
                    title_page: bool_prop(node, "titlePg").unwrap_or(false),
                    character_grid_delta: section_character_grid_delta_pt(Some(node)),
                });
            }
        }

        final_candidate = (block.local_name == "sectPr").then(|| {
            let (section, _) = parse_section(Some(root), &environment.rel_map);
            let placement = section_placement_wire(Some(root), String::new());
            (block.ordinal, section, placement)
        });
    }

    let plan = blocks.plan()?;
    let paired_moves = blocks.projector.move_ranges.paired();
    let background_xml = blocks.projector.background_xml().map(<[u8]>::to_vec);
    if sequence_facts.len() != plan.cover_break_after.len() {
        return Err("document body projection produced inconsistent block facts".to_string());
    }
    let table_sequences =
        resolve_logical_table_sequence_facts(&sequence_facts, &plan.cover_break_after);
    let final_body_block_ordinal = final_candidate.as_ref().map(|(ordinal, _, _)| *ordinal);
    let (mut section, mut placement) = final_candidate
        .map(|(_, section, placement)| (section, placement))
        .unwrap_or_else(|| {
            let (section, _) = parse_section(None, &environment.rel_map);
            (section, section_placement_wire(None, String::new()))
        });
    let final_section_ordinal = emitted_section_break_candidates
        .saturating_sub(usize::from(final_body_block_ordinal.is_some()));
    placement.section_id = format!("section:{final_section_ordinal}");
    section.section_placement = Some(Box::new(placement));

    // Only REF documents pay for a third bounded scan. The first pass retains
    // requested bookmark names, not document runs or whole-block XML; this pass
    // projects one block at a time and retains at most 1 MiB of matching text.
    let mut ref_leading_breaks = HashMap::new();
    let mut ref_budget_exceeded = ref_instructions.budget_exceeded;
    if !ref_instructions.targets.is_empty() {
        drop(blocks);
        let mut blocks = open_document_body_blocks(zip, environment)?;
        let mut collector = LeadingBreakCollector::new(&ref_instructions.targets);
        while let Some(block) = blocks.next_block(&environment.style_map)? {
            if block.local_name != "p" {
                collector.observe_other_block();
                continue;
            }
            let xml = std::str::from_utf8(&block.xml).map_err(|error| {
                format!("{DOCUMENT_PART}: projected block is not UTF-8: {error}")
            })?;
            let document = parse_guarded(xml)
                .map_err(|error| format!("{DOCUMENT_PART}: projected block: {error}"))?;
            collector.observe(document.root_element());
        }
        if blocks.plan()? != plan {
            return Err("document body changed between bounded passes".to_string());
        }
        ref_budget_exceeded |= collector.budget_exceeded;
        ref_leading_breaks = collector.finish();
    }

    Ok(DocumentBodyPreflight {
        plan,
        table_sequences,
        sections,
        section_note_numbering,
        section_character_deltas,
        final_body_block_ordinal,
        section,
        ref_leading_breaks,
        ref_budget_exceeded,
        paired_moves,
        source_sequence_facts,
        background_xml,
    })
}

/// Persistent semantic cursor for the second document pass. It owns exactly
/// one temporary projected-block arena, the compact preflight facts, and the
/// cross-block field/section state. Completed body units can therefore cross a
/// pull boundary without a whole `Document` or monolithic JSON value existing.
pub(crate) struct DocxBodyCursor {
    environment: Option<DocumentParseEnvironment>,
    plan: DocumentBodyPlan,
    table_sequences: Vec<Option<LogicalTableSequenceContext>>,
    final_body_block_ordinal: Option<usize>,
    final_section: Option<SectionProps>,
    resolved_sections: Vec<Option<ResolvedSectionHf>>,
    body_headers: HeadersFooters,
    body_footers: HeadersFooters,
    blocks: BodyBlocks<BufReader<PackageEntryStream>>,
    revision_view: Rc<RevisionView>,
    semantic: BodyParseCursor,
    diagnostics: Vec<ParseDiagnostic>,
    revisions: Vec<crate::types::DocxRevision>,
    section_cursor: usize,
    emitted_body_len: usize,
    pending_cover_break: bool,
    body_finished: bool,
    terminal_emitted: bool,
    degraded_theme: ThemeColors,
    /// Shape types defined by the body blocks pulled so far (the body streams
    /// block by block, while Word defines a shape type once per part).
    vml_shape_types: VmlShapeTypeIndex,
    /// Written by the markup view's cursor, read by the final view's.
    source: SourceBlocks,
}

/// What the markup view's passes found about the body's source blocks. The
/// final view takes it over for the blocks that no deletion touches; without
/// it (the default) every block is parsed again.
#[derive(Default)]
pub(crate) struct SourceBlocks {
    /// Joined paragraphs come after the range markers that stand between the
    /// source blocks, so the final view cannot pair the moves itself.
    paired_moves: PairedMoves,
    /// By source block: all that the first pass learns from it, `None` where
    /// that is more than this fact (a field, a move, a section).
    sequence_facts: Vec<Option<LogicalBodySequenceFact>>,
    parsed: Vec<ParsedSourceBlock>,
    /// The body has a deletion that gives the final view other blocks, so both
    /// views name the source of theirs (`docx_model::origins`).
    names_sources: bool,
}

/// One source block of the markup view: where its elements are and all state
/// from outside the block that its parse depended on.
struct ParsedSourceBlock {
    start: usize,
    count: usize,
    state: BlockParseState,
    labels: Vec<ResolvedLabel>,
    leaves_bare_break: bool,
}

/// State before a block, compared between the views. A block with fields,
/// sections, text boxes or VML shape types has more (`depends_on_story`).
#[derive(PartialEq)]
struct BlockParseState {
    in_field: bool,
    after_bare_break: bool,
    character_delta: Option<f64>,
    table_sequence: Option<LogicalTableSequenceContext>,
    /// A cover page's break stands before or after the block.
    cover_break: bool,
}

/// Whether the parse of a block reads or changes story state that
/// `BlockParseState` and the recorded labels do not cover: open fields and
/// REF results, sections, counters of a text box, VML shape types. A shape
/// whose type stands in a dropped row keeps the type it has in the markup view.
fn depends_on_story(elements: BlockElements) -> bool {
    elements.hold(
        BlockElements::COMPLEX_FIELD
            .union(BlockElements::SIMPLE_FIELD)
            .union(BlockElements::SECTION)
            .union(BlockElements::TEXT_BOX)
            .union(BlockElements::SHAPE_TYPE),
    )
}

pub(crate) struct DocumentCursorFailure {
    pub(super) error: String,
    theme: Box<ThemeColors>,
}

impl DocumentCursorFailure {
    pub(crate) fn word_ilvl_error(&self) -> Option<&str> {
        self.error
            .starts_with(WORD_ILVL_ERROR_PREFIX)
            .then_some(&self.error)
    }

    #[cfg(test)]
    pub(crate) fn into_error(self) -> String {
        self.error
    }

    pub(crate) fn into_degraded_document(self) -> Document {
        let tagged = if self.error.starts_with("word/document.xml:") {
            self.error
        } else {
            format!("word/document.xml: {}", self.error)
        };
        degraded_document(&self.theme, tagged)
    }
}

impl DocxBodyCursor {
    pub(crate) fn start(zip: &mut Zip) -> Result<Self, DocumentCursorFailure> {
        Self::start_view(zip, false, SourceBlocks::default())
    }

    /// Whether the finished markup parse met a deletion that makes the final
    /// view a model of its own.
    pub(crate) fn needs_final_view(&self) -> bool {
        self.revision_view.needs_final_view()
    }

    /// A second pass over the package that builds the final view (see
    /// `final_view`), with what the first found.
    pub(crate) fn start_final_view(
        zip: &mut Zip,
        source: SourceBlocks,
    ) -> Result<Self, DocumentCursorFailure> {
        Self::start_view(zip, true, source)
    }

    fn start_view(
        zip: &mut Zip,
        final_view: bool,
        mut source: SourceBlocks,
    ) -> Result<Self, DocumentCursorFailure> {
        let mut environment = load_document_parse_environment(zip);
        if final_view {
            environment.revision_view = Rc::new(RevisionView::Final {
                page_break_styles: environment.style_map.page_break_styles(),
            });
            environment.style_map.add_final_view_cell_end_style();
            environment.style_map.final_view = true;
        }
        let revision_view = Rc::clone(&environment.revision_view);
        if let Some(error) = environment.word_ilvl_error.take() {
            return Err(DocumentCursorFailure {
                error,
                theme: Box::new(environment.theme.clone()),
            });
        }
        let preflight = preflight_document_body(zip, &environment, &source).map_err(|error| {
            DocumentCursorFailure {
                error,
                theme: Box::new(environment.theme.clone()),
            }
        })?;
        if !final_view {
            source.names_sources = revision_view.needs_final_view();
            source.paired_moves = preflight.paired_moves;
            source.sequence_facts = preflight.source_sequence_facts;
        }
        let degraded_theme = environment.theme.clone();
        attach_section_note_numbering(
            &mut environment.note_layout_settings,
            preflight.section_note_numbering.clone(),
        );

        let final_section_fact = preflight
            .final_body_block_ordinal
            .and_then(|_| preflight.sections.len().checked_sub(1));
        let mut resolved_sections = Vec::with_capacity(preflight.sections.len());
        let mut body_headers = HeadersFooters::default();
        let mut body_footers = HeadersFooters::default();
        let mut story_diagnostics = Vec::new();
        let mut parsed_parts = HeaderFooterParts::default();
        for (index, fact) in preflight.sections.iter().enumerate() {
            let (headers, footers) = with_character_grid_delta(fact.character_grid_delta, || {
                let headers = load_header_footer_set(
                    zip,
                    &environment.relationships,
                    &environment.revision_view,
                    &fact.refs.headers,
                    "hdr",
                    &environment.style_map,
                    &mut environment.num_map,
                    &environment.theme,
                    &mut parsed_parts,
                    &mut story_diagnostics,
                );
                let footers = load_header_footer_set(
                    zip,
                    &environment.relationships,
                    &environment.revision_view,
                    &fact.refs.footers,
                    "ftr",
                    &environment.style_map,
                    &mut environment.num_map,
                    &environment.theme,
                    &mut parsed_parts,
                    &mut story_diagnostics,
                );
                (headers, footers)
            });
            if Some(index) == final_section_fact {
                body_headers = headers;
                body_footers = footers;
                resolved_sections.push(None);
            } else {
                resolved_sections.push(Some(ResolvedSectionHf {
                    headers,
                    footers,
                    title_page: fact.title_page,
                }));
            }
        }

        let mut white_paper = true;
        if let Some(xml) = preflight.background_xml.as_deref() {
            let xml = std::str::from_utf8(xml).map_err(|error| DocumentCursorFailure {
                error: format!("{DOCUMENT_PART}: projected background is not UTF-8: {error}"),
                theme: Box::new(degraded_theme.clone()),
            })?;
            let document = parse_guarded(xml).map_err(|error| DocumentCursorFailure {
                error: format!("{DOCUMENT_PART}: projected background: {error}"),
                theme: Box::new(degraded_theme.clone()),
            })?;
            environment.acquire_page_background(document.root_element(), &mut story_diagnostics);
            white_paper = page_background_is_white_paper(
                environment.display_background_shape,
                Some(document.root_element()),
            );
        }

        let mut blocks = open_document_body_blocks(zip, &environment)
            .map_err(|error| DocumentCursorFailure {
                error,
                theme: Box::new(degraded_theme.clone()),
            })?
            .with_break_line_classification();
        if source.names_sources {
            blocks = blocks.with_source_names();
        }
        let split_pg_break_and_para_mark = environment
            .document_settings
            .as_ref()
            .and_then(|settings| settings.split_pg_break_and_para_mark)
            == Some(true);
        let lone_break_split_mark = lone_break_split_mark(environment.document_settings.as_ref());
        Ok(Self {
            environment: Some(environment),
            plan: preflight.plan,
            table_sequences: preflight.table_sequences,
            final_body_block_ordinal: preflight.final_body_block_ordinal,
            final_section: Some(preflight.section),
            resolved_sections,
            body_headers,
            body_footers,
            blocks,
            revision_view,
            semantic: BodyParseCursor {
                flow: StoryFlow::MainBody {
                    split_pg_break_and_para_mark,
                    lone_break_split_mark,
                    white_paper,
                },
                ref_leading_breaks: preflight.ref_leading_breaks,
                section_character_deltas: preflight.section_character_deltas,
                ..BodyParseCursor::default()
            },
            diagnostics: {
                if preflight.ref_budget_exceeded {
                    story_diagnostics.push(ParseDiagnostic {
                        code: PARSE_DIAGNOSTIC_CODE_REF_BOOKMARK_RESOURCE_LIMIT.to_string(),
                        severity: PARSE_DIAGNOSTIC_SEVERITY_REF_BOOKMARK_RESOURCE_LIMIT,
                        part: DOCUMENT_PART.to_string(),
                        path: Vec::new(),
                    });
                }
                story_diagnostics
            },
            revisions: Vec::new(),
            section_cursor: 0,
            emitted_body_len: 0,
            pending_cover_break: false,
            body_finished: false,
            terminal_emitted: false,
            degraded_theme,
            vml_shape_types: VmlShapeTypeIndex::default(),
            source,
        })
    }

    fn failure(&self, error: String) -> DocumentCursorFailure {
        DocumentCursorFailure {
            error,
            theme: Box::new(self.degraded_theme.clone()),
        }
    }

    pub(crate) fn next_unit(&mut self, zip: &mut Zip) -> Result<StreamedDocumentUnit, String> {
        if self.terminal_emitted {
            return Err("document body cursor is complete".to_string());
        }

        loop {
            if self.body_finished {
                self.terminal_emitted = true;
                let environment = self
                    .environment
                    .take()
                    .ok_or_else(|| "document body cursor environment is unavailable".to_string())?;
                let mut section = self
                    .final_section
                    .take()
                    .ok_or_else(|| "document body cursor section is unavailable".to_string())?;
                section.even_and_odd_headers = environment.even_and_odd_headers;
                let document = finish_document(
                    zip,
                    environment,
                    section,
                    Vec::new(),
                    std::mem::take(&mut self.body_headers),
                    std::mem::take(&mut self.body_footers),
                    std::mem::take(&mut self.revisions),
                    std::mem::take(&mut self.diagnostics),
                )?;
                return Ok(StreamedDocumentUnit::Complete {
                    document: Box::new(document),
                });
            }

            let environment = self
                .environment
                .as_ref()
                .ok_or_else(|| "document body cursor environment is unavailable".to_string())?;
            let Some(block) = self.blocks.next_block(&environment.style_map)? else {
                if self.blocks.plan()? != self.plan {
                    return Err("document body changed between bounded passes".to_string());
                }
                if self.section_cursor != self.resolved_sections.len() {
                    return Err(
                        "document body section facts changed between bounded passes".to_string()
                    );
                }
                self.body_finished = true;
                if self.pending_cover_break {
                    self.pending_cover_break = false;
                    self.emitted_body_len = self.emitted_body_len.saturating_add(1);
                    return Ok(StreamedDocumentUnit::Body {
                        body: vec![BodyElement::PageBreak {
                            origin: Some(PageBreakOrigin::CoverPageSynthetic),
                            parity: None,
                            same_paragraph_as_previous: None,
                            page_break_before: None,
                            break_line: None,
                            break_line_split_mark: None,
                        }],
                    });
                }
                continue;
            };
            if block.ordinal >= self.table_sequences.len() {
                return Err("document body changed between bounded passes".to_string());
            }
            let xml = std::str::from_utf8(&block.xml).map_err(|error| {
                format!("{DOCUMENT_PART}: projected block is not UTF-8: {error}")
            })?;
            let cover_break_after = self.plan.cover_break_after.get(block.ordinal) == Some(&true);
            let table_sequence = self.table_sequences[block.ordinal];
            let state = BlockParseState {
                in_field: self.semantic.field.top().is_some(),
                after_bare_break: self.semantic.after_bare_break,
                character_delta: self
                    .semantic
                    .section_character_deltas
                    .get(self.semantic.section_ordinal)
                    .copied(),
                table_sequence,
                cover_break: self.pending_cover_break || cover_break_after,
            };
            let environment = self
                .environment
                .as_mut()
                .ok_or_else(|| "document body cursor environment is unavailable".to_string())?;
            // The final view of a block that no deletion touches is the markup
            // view's, unless something before it left another state.
            if let Some(source) = block
                .source_ordinal
                .filter(|_| self.revision_view.is_final())
                .and_then(|ordinal| self.source.parsed.get(ordinal))
                .filter(|source| {
                    !state.in_field
                        && !state.cover_break
                        && source.state == state
                        && !depends_on_story(block.elements)
                        && environment.num_map.repeat_labels(&source.labels)
                })
            {
                self.semantic.after_bare_break = source.leaves_bare_break;
                if source.count == 0 {
                    continue;
                }
                self.emitted_body_len = self.emitted_body_len.saturating_add(source.count);
                return Ok(StreamedDocumentUnit::FinalViewUnchanged {
                    start: source.start,
                    count: source.count,
                });
            }
            let document = parse_guarded(xml)
                .map_err(|error| format!("{DOCUMENT_PART}: projected block: {error}"))?;
            let root = document.root_element();
            let is_final_body_sect_pr = self.final_body_block_ordinal == Some(block.ordinal)
                && block.local_name == "sectPr";

            let mut section_hf = HashMap::new();
            for sect_pr in root.descendants().filter(|node| {
                node.is_element()
                    && is_w_ns(node.tag_name().namespace())
                    && node.tag_name().name() == "sectPr"
            }) {
                let resolved =
                    self.resolved_sections
                        .get(self.section_cursor)
                        .ok_or_else(|| {
                            "document body section facts changed between bounded passes".to_string()
                        })?;
                if let Some(resolved) = resolved {
                    section_hf.insert(sect_pr.id(), resolved.clone());
                }
                self.section_cursor = self.section_cursor.saturating_add(1);
            }

            let diagnostics_start = self.diagnostics.len();
            let semantic = &mut self.semantic;
            semantic.break_line_source = block.break_line_source;
            semantic.bare_tail = block.bare_tail;
            semantic.loose_bookmarks.extend(block.loose_bookmarks);
            let diagnostics = &mut self.diagnostics;
            let emitted_body_len = self.emitted_body_len;
            let vml_shape_types = &mut self.vml_shape_types;
            let (mut body, labels) = environment.num_map.record_labels(|num_map| {
                with_paired_moves(Rc::clone(&self.source.paired_moves), || {
                    with_vml_shape_types(vml_shape_types, root, || {
                        semantic.parse_block(
                            root,
                            is_final_body_sect_pr,
                            &environment.style_map,
                            num_map,
                            &environment.media_map,
                            &environment.chart_map,
                            &environment.rel_map,
                            &environment.theme,
                            &section_hf,
                            TablePositioningContext::Normal,
                            table_sequence,
                            emitted_body_len,
                            Some(diagnostics),
                        )
                    })
                })
            });
            if !self.revision_view.is_final() {
                self.revisions.extend(collect_revisions(root));
                self.source.parsed.push(ParsedSourceBlock {
                    start: emitted_body_len,
                    count: body.len(),
                    state,
                    labels,
                    leaves_bare_break: self.semantic.after_bare_break,
                });
            }

            if self.pending_cover_break && !body.is_empty() {
                self.pending_cover_break = false;
                if !matches!(
                    body.first(),
                    Some(BodyElement::PageBreak { .. } | BodyElement::SectionBreak { .. })
                ) {
                    body.insert(
                        0,
                        BodyElement::PageBreak {
                            origin: Some(PageBreakOrigin::CoverPageSynthetic),
                            parity: None,
                            same_paragraph_as_previous: None,
                            page_break_before: None,
                            break_line: None,
                            break_line_split_mark: None,
                        },
                    );
                    for diagnostic in &mut self.diagnostics[diagnostics_start..] {
                        if let Some(index) = diagnostic.path.first_mut() {
                            *index = index.saturating_add(1);
                        }
                    }
                }
            }

            if cover_break_after && !matches!(body.last(), Some(BodyElement::PageBreak { .. })) {
                self.pending_cover_break = true;
            }
            if body.is_empty() {
                continue;
            }
            self.emitted_body_len = self.emitted_body_len.saturating_add(body.len());
            return Ok(StreamedDocumentUnit::Body { body });
        }
    }
}

/// Both views of one document as one stream of units: the markup view's body,
/// then, only when a tracked deletion removes a paragraph mark, a row or a
/// break (`final_view`), the final view's body and document, and last the
/// markup view's document. A final view's block that is the markup view's own
/// is sent as a reference to it. The final view still reads the body twice, as
/// every view does, because its sections and table sequences are known only at
/// the end and no pass keeps the text of the blocks.
///
/// Library policy: the final view never keeps a document from opening. Where
/// its model does not fit the hard ceilings beside the markup view's, or its
/// parse fails, its document is not sent. The receiver then ignores the blocks
/// it has, and both views lay out the markup view's blocks.
/// Only a package limit that the archive has latched still ends the load.
pub(crate) struct DocxViewsCursor {
    markup: DocxBodyCursor,
    /// The markup view's document, serialized, while the final view is sent
    /// before it.
    markup_document: Option<StreamedUnit>,
    final_view: Option<DocxBodyCursor>,
    /// A unit read while a run of unchanged blocks was collected.
    next_final_view_unit: Option<StreamedDocumentUnit>,
    /// Where the markup view's content is and, of the final view, the number
    /// of blocks read and what stands elsewhere in it. Nothing is recorded for
    /// a document without a final view of its own.
    origins: OriginIndex,
    markup_blocks: usize,
    final_blocks: usize,
    places: FinalViewPlaces,
}

/// A unit, with its JSON where the cursor had to know its size.
pub(crate) enum StreamedUnit {
    Unit(StreamedDocumentUnit),
    Serialized { json: Vec<u8>, complete: bool },
}

impl DocxViewsCursor {
    pub(crate) fn start(zip: &mut Zip) -> Result<Self, DocumentCursorFailure> {
        Ok(Self {
            markup: DocxBodyCursor::start(zip)?,
            markup_document: None,
            final_view: None,
            next_final_view_unit: None,
            origins: OriginIndex::default(),
            markup_blocks: 0,
            final_blocks: 0,
            places: FinalViewPlaces::default(),
        })
    }

    /// `room`: the JSON bytes the retained model may still grow by.
    pub(crate) fn next_unit(&mut self, zip: &mut Zip, room: u64) -> Result<StreamedUnit, String> {
        if self.markup_document.is_none() {
            let unit = self.markup.next_unit(zip)?;
            if self.markup.needs_final_view() {
                match &unit {
                    StreamedDocumentUnit::Body { body } => {
                        self.origins.read_body(body, self.markup_blocks);
                        self.markup_blocks += body.len();
                    }
                    StreamedDocumentUnit::Complete { document } => {
                        self.origins.read_document(document);
                    }
                    _ => {}
                }
            }
            if !matches!(unit, StreamedDocumentUnit::Complete { .. })
                || !self.markup.needs_final_view()
            {
                return Ok(StreamedUnit::Unit(unit));
            }
            let reporter = zip.operation()?.limit_reporter()?;
            let json = crate::serialize_document_unit(&unit, &reporter)?;
            let complete = true;
            self.markup_document = Some(StreamedUnit::Serialized { json, complete });
            self.final_view =
                DocxBodyCursor::start_final_view(zip, std::mem::take(&mut self.markup.source)).ok();
        }
        if self.final_view.is_some() {
            let reserved = match &self.markup_document {
                Some(StreamedUnit::Serialized { json, .. }) => json.len() as u64,
                _ => 0,
            };
            let reporter = zip.operation()?.limit_reporter()?;
            let json = self
                .next_final_view_unit(zip)
                .and_then(|unit| crate::serialize_optional_document_unit(&unit, &reporter))
                .filter(|json| json.len() as u64 <= room.saturating_sub(reserved));
            if let Some(json) = json {
                let complete = false;
                return Ok(StreamedUnit::Serialized { json, complete });
            }
            self.final_view = None;
        }
        zip.assert_healthy()?;
        self.markup_document
            .take()
            .ok_or_else(|| "document body cursor is complete".to_string())
    }

    /// The final view's next unit; nothing after its document or a failure.
    fn next_final_view_unit(&mut self, zip: &mut Zip) -> Option<StreamedDocumentUnit> {
        let mut unchanged: Option<(usize, usize)> = None;
        loop {
            let unit = match self.next_final_view_unit.take() {
                Some(unit) => unit,
                None => self.final_view.as_mut()?.next_unit(zip).ok()?,
            };
            match (unit, unchanged) {
                (StreamedDocumentUnit::FinalViewUnchanged { start, count }, None) => {
                    unchanged = Some((start, count));
                }
                (
                    StreamedDocumentUnit::FinalViewUnchanged { start, count },
                    Some((first, known)),
                ) if first + known == start => {
                    unchanged = Some((first, known + count));
                }
                (unit, Some((start, count))) => {
                    self.next_final_view_unit = Some(unit);
                    self.final_blocks += count;
                    return Some(StreamedDocumentUnit::FinalViewUnchanged { start, count });
                }
                (StreamedDocumentUnit::Body { body }, None) => {
                    let (first, places) = (self.final_blocks, &mut self.places);
                    self.origins.locate_body(&body, first, places);
                    self.final_blocks += body.len();
                    return Some(StreamedDocumentUnit::FinalViewBody { body });
                }
                (StreamedDocumentUnit::Complete { mut document }, None) => {
                    self.final_view = None;
                    // Revisions and diagnostics describe the source; the
                    // markup view's document reports them.
                    document.revisions = Vec::new();
                    document.diagnostics = Vec::new();
                    let mut places = std::mem::take(&mut self.places);
                    self.origins.locate_document(&document, &mut places);
                    return Some(StreamedDocumentUnit::FinalViewComplete { document, places });
                }
                (_, None) => return None,
            }
        }
    }
}

/// Compatibility materializer over the canonical bounded cursor. It is allowed
/// to retain the complete public body, but it no longer has a separate parser or
/// whole-part XML path.
#[cfg(test)]
pub(crate) fn parse_streamed(zip: &mut Zip) -> Result<Document, String> {
    parse_streamed_with_diagnostic(zip).map_err(DocumentCursorFailure::into_error)
}

fn parse_streamed_with_diagnostic(zip: &mut Zip) -> Result<Document, DocumentCursorFailure> {
    let mut cursor = DocxBodyCursor::start(zip)?;
    drain_cursor(zip, &mut cursor)
}

pub(super) fn drain_cursor(
    zip: &mut Zip,
    cursor: &mut DocxBodyCursor,
) -> Result<Document, DocumentCursorFailure> {
    let mut body = Vec::new();
    loop {
        let unit = cursor
            .next_unit(zip)
            .map_err(|error| cursor.failure(error))?;
        match unit {
            StreamedDocumentUnit::Body { body: elements } => body.extend(elements),
            StreamedDocumentUnit::Complete { mut document } => {
                document.body = body;
                return Ok(*document);
            }
            StreamedDocumentUnit::FinalViewBody { .. }
            | StreamedDocumentUnit::FinalViewUnchanged { .. }
            | StreamedDocumentUnit::FinalViewComplete { .. } => {
                unreachable!("one view's cursor yields that view's own units")
            }
        }
    }
}

/// Materializing compatibility facade over the bounded cursor. A required-part
/// failure is fatal to the transaction (no provisional body survives) but keeps
/// the historical `parseError` document route. A poisoned resource session
/// always wins and remains a typed rejection.
pub(crate) fn parse_streamed_compatible(zip: &mut Zip) -> Result<Document, String> {
    match parse_streamed_with_diagnostic(zip) {
        Ok(document) => Ok(document),
        Err(failure) => match zip.assert_healthy() {
            Err(resource_error) => Err(resource_error),
            Ok(()) if failure.error.starts_with(WORD_ILVL_ERROR_PREFIX) => Err(failure.error),
            Ok(()) => Ok(failure.into_degraded_document()),
        },
    }
}

#[cfg(test)]
mod streamed_body_equivalence_tests {
    use std::io::{Cursor, Write};

    use super::*;
    use zip::write::SimpleFileOptions;

    fn build_docx(document_xml: &str) -> Vec<u8> {
        let relationships = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
          <Relationship Id="rFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
        </Relationships>"#;
        let header = r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:hdr>"#;
        let footer = r#"<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Footer</w:t></w:r></w:p></w:ftr>"#;
        let mut bytes = Vec::new();
        {
            let mut archive = zip::ZipWriter::new(Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut archive);
            let options = SimpleFileOptions::default();
            for (path, content) in [
                ("word/document.xml", document_xml),
                ("word/_rels/document.xml.rels", relationships),
                ("word/header1.xml", header),
                ("word/footer1.xml", footer),
            ] {
                archive.start_file(path, options).unwrap();
                archive.write_all(content.as_bytes()).unwrap();
            }
            archive.finish().unwrap();
        }
        bytes
    }

    fn parse_with(data: &[u8], parser: fn(&mut Zip) -> Result<Document, String>) -> Document {
        let mut zip = open_zip(data.to_vec()).expect("test package opens");
        zip.run_operation("equivalence", parser)
            .expect("test document parses")
    }

    #[test]
    fn note_numbering_follows_emitted_body_sections() {
        let xml = format!(
            r#"<w:document xmlns:w="{}" xmlns:mc="{}" xmlns:x="urn:unsupported"><w:body>
                <w:tbl><w:tr><w:tc><w:p><w:pPr><w:sectPr/></w:pPr></w:p></w:tc></w:tr></w:tbl>
                <mc:AlternateContent>
                    <mc:Choice Requires="x"><w:p><w:pPr><w:sectPr/></w:pPr></w:p></mc:Choice>
                    <mc:Fallback><w:p/></mc:Fallback>
                </mc:AlternateContent>
                <w:p><w:pPr><w:sectPr/></w:pPr></w:p>
                <w:p/>
                <w:sectPr><w:footnotePr><w:numFmt w:val="lowerLetter"/><w:numRestart w:val="eachSect"/></w:footnotePr></w:sectPr>
            </w:body></w:document>"#,
            wordprocessingml::TRANSITIONAL,
            ooxml_common::bounded_xml::MCE_NS,
        );
        let data = build_docx(&xml);
        for parser in [parse, parse_streamed] {
            let document = parse_with(&data, parser);
            let numbering = document
                .note_layout_settings
                .unwrap()
                .section_note_numbering;
            let [first, final_section] = numbering.as_slice() else {
                panic!("expected two body sections, got {numbering:?}");
            };
            assert!(first.footnote.is_none());
            let final_footnote = final_section.footnote.as_ref().unwrap();
            assert_eq!(final_footnote.format.as_deref(), Some("lowerLetter"));
            assert_eq!(final_footnote.restart.as_deref(), Some("eachSect"));
        }
    }

    #[test]
    fn mce_projection_keeps_the_section_footnote_columns() {
        // w15 is not a namespace the parser understands in general, so both
        // an Ignorable w15 element and a Choice requiring w15 would be dropped
        // by MCE processing without the section-property exception. Part 3
        // §9.3 selects one branch of each AlternateContent, nested ones too,
        // and §9.2 keeps the content of a ProcessContent element.
        let w15 = "http://schemas.microsoft.com/office/word/2012/wordml";
        let choice = r#"<mc:AlternateContent><mc:Choice Requires="w15"><w15:footnoteColumns w:val="1"/></mc:Choice><mc:Fallback/></mc:AlternateContent>"#;
        let nested_choice = r#"<mc:AlternateContent><mc:Choice Requires="w"><mc:AlternateContent><mc:Choice Requires="w15"><w15:footnoteColumns w:val="3"/></mc:Choice><mc:Fallback/></mc:AlternateContent></mc:Choice><mc:Fallback/></mc:AlternateContent>"#;
        let nested_fallback = r#"<mc:AlternateContent><mc:Choice Requires="x"><w15:footnoteColumns w:val="9"/></mc:Choice><mc:Fallback><mc:AlternateContent><mc:Choice Requires="w15"><w15:footnoteColumns w:val="4"/></mc:Choice><mc:Fallback/></mc:AlternateContent></mc:Fallback></mc:AlternateContent>"#;
        let process_content = r#"<x:wrap><w15:footnoteColumns w:val="5"/></x:wrap>"#;
        let process_content_choice = r#"<x:wrap><mc:AlternateContent><mc:Choice Requires="w15"><w15:footnoteColumns w:val="6"/></mc:Choice><mc:Fallback/></mc:AlternateContent></x:wrap>"#;
        let unselected = r#"<mc:AlternateContent><mc:Choice Requires="w"><w:cols w:num="2"/></mc:Choice><mc:Fallback><w15:footnoteColumns w:val="7"/></mc:Fallback></mc:AlternateContent>"#;
        let ignored_wrapper = r#"<y:wrap><w15:footnoteColumns w:val="8"/></y:wrap>"#;
        let section =
            |inner: &str| format!(r#"<w:p><w:pPr><w:sectPr>{inner}</w:sectPr></w:pPr></w:p>"#);
        let xml = format!(
            r#"<w:document xmlns:w="{}" xmlns:mc="{}" xmlns:w15="{w15}" xmlns:x="urn:example:x" xmlns:y="urn:example:y" mc:Ignorable="w15 x y" mc:ProcessContent="x:wrap"><w:body>
                <w:p><w:pPr><w:sectPr><w:cols w:num="2"/><w15:footnoteColumns w:val="2"/></w:sectPr></w:pPr></w:p>
                {}{}{}{}{}{}{}
                <w:p><w:pPr><w:sectPr><w:cols w:num="2"/></w:sectPr></w:pPr></w:p>
                <w:p/>
                <w:sectPr>{choice}</w:sectPr>
            </w:body></w:document>"#,
            wordprocessingml::TRANSITIONAL,
            ooxml_common::bounded_xml::MCE_NS,
            section(choice),
            section(nested_choice),
            section(nested_fallback),
            section(process_content),
            section(process_content_choice),
            section(unselected),
            section(ignored_wrapper),
        );
        let data = build_docx(&xml);
        for parser in [parse, parse_streamed] {
            let document = parse_with(&data, parser);
            let columns: Vec<_> = document
                .note_layout_settings
                .unwrap()
                .section_note_numbering
                .into_iter()
                .map(|section| section.footnote_columns)
                .collect();
            let some = |value: &str| Some(value.to_string());
            assert_eq!(
                columns,
                [
                    some("2"),
                    some("1"),
                    some("3"),
                    some("4"),
                    some("5"),
                    some("6"),
                    None,
                    None,
                    None,
                    some("1")
                ]
            );
        }
    }

    #[test]
    fn mce_projection_keeps_paragraph_ids_of_an_ignorable_w14() {
        // Word declares w14 Ignorable in the documents it saves. The paragraph
        // identity survives, while a Choice requiring w14 still takes its
        // Fallback and the w14:anchorId of a VML shape stays dropped.
        let w14 = crate::xml_util::W14_NS;
        let xml = format!(
            r#"<w:document xmlns:w="{}" xmlns:mc="{}" xmlns:w14="{w14}" xmlns:v="urn:schemas-microsoft-com:vml" mc:Ignorable="w14"><w:body>
                <w:p w14:paraId="1A2B3C4D"><w:r><w:t>Body</w:t></w:r></w:p>
                <w:tbl><w:tr><w:tc><w:p w14:paraId="2B3C4D5E"><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                <w:p><mc:AlternateContent><mc:Choice Requires="w14"><w:r><w:t>Choice</w:t></w:r></mc:Choice><mc:Fallback><w:r><w:t>Fallback</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p>
                <w:p><w:r><w:pict><v:rect w14:anchorId="3C4D5E6F" style="width:72pt;height:36pt"/></w:pict></w:r></w:p>
                <w:sectPr/>
            </w:body></w:document>"#,
            wordprocessingml::TRANSITIONAL,
            ooxml_common::bounded_xml::MCE_NS,
        );
        let document = parse_with(&build_docx(&xml), parse_streamed);
        let body = serde_json::to_value(document.body).unwrap();
        assert_eq!(body[0]["paragraphId"], "1A2B3C4D");
        assert_eq!(
            body[1]["rows"][0]["cells"][0]["content"][0]["paragraphId"],
            "2B3C4D5E"
        );
        assert_eq!(body[2]["runs"][0]["text"], "Fallback");
        assert!(!body[3].to_string().contains("unsupportedTextBoxBlock"));
    }

    #[test]
    fn two_pass_body_matches_compatibility_model_for_cross_block_state() {
        let w = wordprocessingml::TRANSITIONAL;
        let r = relationships::TRANSITIONAL;
        let document = format!(
            r#"<w:document xmlns:w="{w}" xmlns:r="{r}"><w:body>
              <w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr>
                <w:sdtContent><w:p><w:r><w:t>Cover</w:t></w:r></w:p></w:sdtContent>
              </w:sdt>
              <w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> PAGE </w:instrText></w:r></w:p>
              <w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rHeader"/><w:titlePg/></w:sectPr></w:pPr>
                <w:r><w:t>1</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>
              <w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
              <w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
              <w:sectPr><w:footerReference w:type="default" r:id="rFooter"/></w:sectPr>
            </w:body></w:document>"#,
        );
        let data = build_docx(&document);
        let compatibility = parse_with(&data, parse);
        let streamed = parse_with(&data, parse_streamed);
        assert_eq!(
            serde_json::to_value(streamed).unwrap(),
            serde_json::to_value(compatibility).unwrap()
        );
    }

    #[test]
    fn title_page_honors_boolean_values_in_final_and_streamed_sections() {
        // ECMA-376 17.10.6 / 17.17.4: absence is false; an empty
        // titlePg is true, but explicit false is NOT element presence.
        for w in [wordprocessingml::TRANSITIONAL, wordprocessingml::STRICT] {
            for (toggle, expected) in [
                ("", false),
                ("<w:titlePg/>", true),
                ("<w:titlePg w:val=\"1\"/>", true),
                ("<w:titlePg w:val=\"true\"/>", true),
                ("<w:titlePg w:val=\"on\"/>", true),
                ("<w:titlePg w:val=\"0\"/>", false),
                ("<w:titlePg w:val=\"false\"/>", false),
                ("<w:titlePg w:val=\"off\"/>", false),
            ] {
                let xml = format!(
                    r#"<w:document xmlns:w="{w}"><w:body>
                  <w:p><w:pPr><w:sectPr>{toggle}</w:sectPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p>
                  <w:p><w:r><w:t>B</w:t></w:r></w:p><w:sectPr>{toggle}</w:sectPr>
                </w:body></w:document>"#
                );
                let data = build_docx(&xml);
                for parser in [parse, parse_streamed] {
                    let document = parse_with(&data, parser);
                    assert_eq!(document.section.title_page, expected, "{toggle}");
                    let flags: Vec<_> = document
                        .body
                        .iter()
                        .filter_map(|element| match element {
                            BodyElement::SectionBreak { title_page, .. } => Some(*title_page),
                            _ => None,
                        })
                        .collect();
                    assert_eq!(flags, [expected], "{toggle}");
                }
            }
        }
    }

    #[test]
    fn streamed_required_document_part_fails_deterministically() {
        let data = build_docx(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>"#,
        );
        let mut zip = open_zip(data).unwrap();
        let error = zip
            .run_operation("streamed-malformed", parse_streamed)
            .unwrap_err();
        assert!(error.contains("word/document.xml"), "{error}");
    }
}
