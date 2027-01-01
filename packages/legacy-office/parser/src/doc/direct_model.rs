//! Internal direct DOC body producer. This is intentionally not a public route:
//! unsupported body owners fail closed while incremental model coverage lands.

use super::{unsupported, AcquiredDoc, Fields};
use docx_model::paragraph_breaks::ParaPiece;
use docx_model::{
    BodyElement, CellElement, DocRun, Document, DocumentSettings, DocumentTypographySettingsWire,
    HeadersFooters, PageLayoutSettingsWire, ParseDiagnostic,
    PARSE_DIAGNOSTIC_CODE_NESTED_CELL_FRAME_FLOW, PARSE_DIAGNOSTIC_PART_NESTED_CELL_FRAME_FLOW,
    PARSE_DIAGNOSTIC_SEVERITY_NESTED_CELL_FRAME_FLOW,
};

#[cfg(test)]
mod automatic_spacing_tests;
mod equation;
pub(in crate::doc) mod fields;
pub(in crate::doc) mod final_view;
mod headers;
mod notes;
mod payload;
mod story;
#[cfg(test)]
mod table_tests;
mod tables;

#[derive(Debug)]
pub(crate) struct DirectDocResult {
    pub(crate) document: Document,
    pub(crate) resources: Vec<super::pictures::DirectPictureResource>,
    /// The DOC's own revision-markup display settings. Kept beside the model:
    /// the DOCX model and its OOXML default view are unchanged by them.
    pub(crate) revision_markup: super::settings::RevisionMarkup,
    /// The view without markup, where a tracked deletion gives it blocks of
    /// its own (see `final_view`). `document` is the markup view.
    pub(crate) final_view: Option<Box<Document>>,
    /// Whether the document has such a deletion.
    pub(crate) structural_deletion: bool,
    /// What the model budget has left.
    pub(crate) unused_model_bytes: usize,
}

pub(super) fn build(
    mut facts: AcquiredDoc<'_>,
    max_bytes: usize,
) -> Result<DirectDocResult, String> {
    if max_bytes == 0 {
        return Err("OUTPUT_TOO_LARGE".into());
    }
    if facts.formatting.missing_tables {
        return Err(unsupported(
            "direct DOC model requires complete formatting tables",
        ));
    }

    let even_and_odd = facts
        .document_settings
        .as_ref()
        .is_some_and(|settings| settings.even_and_odd_headers);
    let source_sections = join_deleted_sections(&mut facts)?;
    let section = match facts.sections.last() {
        Some(section) => section.project_final(facts.sections.len() - 1, even_and_odd)?,
        None => {
            return Err(unsupported(
                "direct DOC model requires resolved section facts",
            ));
        }
    };
    // Word opens every Word 97-2003 binary document in compatibility mode 11
    // (WdCompatibilityMode.wdWord2003, Document.CompatibilityMode); a .doc
    // file has no w:compatSetting of its own, and the mode does not depend on
    // the DOP, so a recovered document without one keeps it too.
    let settings = Some(match facts.document_settings.as_ref() {
        Some(settings) => DocumentSettings {
            default_tab_stop: Some(f64::from(settings.default_tab_twips) / 20.0),
            adjust_line_height_in_table: Some(settings.adjust_line_height_in_table),
            split_pg_break_and_para_mark: settings.split_pg_break_and_para_mark,
            footnote_layout_like_ww8: settings.footnote_layout_like_ww8,
            do_not_use_html_paragraph_auto_spacing: settings.do_not_use_html_paragraph_auto_spacing,
            do_not_use_indent_as_numbering_tab_stop: settings
                .do_not_use_indent_as_numbering_tab_stop,
            balance_single_byte_double_byte_width: Some(
                settings.balance_single_byte_double_byte_width,
            ),
            no_leading: settings.no_leading,
            do_not_expand_shift_return: Some(settings.do_not_expand_shift_return),
            character_spacing_control: settings.character_spacing_control.map(str::to_string),
            compatibility_mode: Some(11),
            east_asian_default_font: facts.formatting.east_asian_default_font,
            ..DocumentSettings::default()
        },
        None => DocumentSettings {
            compatibility_mode: Some(11),
            east_asian_default_font: facts.formatting.east_asian_default_font,
            ..DocumentSettings::default()
        },
    });
    let document_typography_settings = Some(DocumentTypographySettingsWire {
        normal_style_font_size_pt: facts.formatting.direct_normal_style_font_size_pt()?,
        default_paragraph_style_id: None,
    });

    let mut budget = ModelBudget::new(max_bytes);
    budget.charge(std::mem::size_of::<DirectDocResult>())?;
    budget.charge(payload::section(&section)?)?;
    if facts
        .story
        .text
        .bytes()
        .filter(|byte| *byte < 32)
        .take(super::MAX_STORY_CONTROLS + 1)
        .count()
        > super::MAX_STORY_CONTROLS
    {
        return Err(crate::rejection::resource(
            "Word story structure budget exceeded",
        ));
    }
    let mut note_layout_settings = notes::validate(
        &facts.note_stories,
        &mut facts.note_references,
        facts.effective_nfib,
        facts.document_settings.as_ref(),
        &facts.sections,
        facts.headers.as_ref(),
        &mut facts.formatting,
        &mut budget,
    )?;
    let main_fields = match &facts.main_fields {
        Ok(table) => fields::StoryFields::analyze(&facts.story.text, table, &[])?,
        Err(error) => return Err(error.clone()),
    };
    // Header drawings and textbox stories are resolved only by this model;
    // malformed tables fail closed before any output is retained.
    facts.floating.load_direct_parts()?;
    // Word stores TIFF data in PNG BLIPs and reads it back as TIFF: its own
    // DOCX of a corpus document writes that BLIP as media/*.tiff. It also
    // displays GIF data stored in a PNG BLIP: Word's PDF of such a DOC shows
    // the GIF and Word's DOCX of it writes the BLIP as a .gif part. Painting
    // TIFF needs the caller's optional TIFF decoder.
    facts.pictures.raster = crate::officeart::raster::Raster::TiffAndGifAware;
    facts.floating.raster = crate::officeart::raster::Raster::TiffAndGifAware;
    let mut body = Vec::new();
    let mut header_resolver = headers::Resolver::new(facts.headers.as_ref())?;
    let mut final_headers = None;
    let mut final_footers = None;
    let chunks = super::sections::split_story(&facts.story.text, &facts.sections)?;
    let mut fields = Fields::default();
    let mut table_sequence = 0;
    let mut numbering = super::numbering::direct::Store::default();
    numbering.begin_story()?;
    let mut placed_note_references = 0;
    for (section_index, chunk) in chunks.iter().enumerate() {
        let ending = (section_index + 1 < chunks.len())
            .then(|| facts.sections[section_index].project_ending(section_index))
            .transpose()?;
        let base_cp = if section_index == 0 {
            0
        } else {
            facts.sections[section_index - 1].end
        };
        let mut paragraphs = super::tokenize_with_fields(
            chunk,
            &mut fields,
            base_cp,
            section_index + 1 == chunks.len(),
        );
        main_fields.apply(base_cp, &mut paragraphs)?;
        notes::restore_references(
            &facts.note_references,
            &mut paragraphs,
            &mut placed_note_references,
        )?;
        if section_index + 1 < chunks.len() {
            // split_story consumed the section-break form feed. The paragraph
            // mark formatting remains owned by the preceding physical CP.
            paragraphs.last_mut().expect("opening paragraph").end_cp =
                facts.sections[section_index].end - 1;
        }

        let vertical_flow = match &ending {
            Some(ending) => ending.text_direction.as_deref(),
            None => section.text_direction.as_deref(),
        } == Some("tbRl");
        let section_start = body.len();
        story::project(
            &facts.story,
            paragraphs,
            &mut facts.formatting,
            &mut numbering,
            &mut facts.pictures,
            Some((&mut facts.floating, super::floating::Part::Main)),
            &mut budget,
            &mut body,
            ending.as_ref().map(|ending| ending.kind.as_str()),
            settings
                .as_ref()
                .and_then(|settings| settings.split_pg_break_and_para_mark)
                == Some(true),
            &mut table_sequence,
            final_view::Kind::Main,
        )?;
        if !super::paragraph::keep_left_frames_on_page(
            &mut body[section_start..],
            facts.sections[section_index].single_column_text_start_pt()?,
        ) {
            facts.formatting.unsupported_paragraph_properties = true;
        }
        if super::character::Properties::unrenderable_east_asian_vertical(
            &body[section_start..],
            vertical_flow,
        ) {
            facts.formatting.unsupported_character_properties = true;
        }

        let (section_headers, section_footers) = header_resolver.project_section(
            headers::Section {
                source: source_sections[section_index].clone(),
                title_page: ending
                    .as_ref()
                    .map_or(section.title_page, |ending| ending.title_page),
                even_and_odd: section.even_and_odd_headers,
            },
            &mut facts.formatting,
            &mut facts.pictures,
            &mut facts.floating,
            &mut budget,
            &mut table_sequence,
        )?;

        if let Some(mut ending) = ending {
            if facts.formatting.names_sources {
                ending.placement.origin = facts.sections[section_index].end as u64;
            }
            budget.charge(payload::ending_section(
                &ending.kind,
                ending.columns.as_ref(),
                ending.page_num_type.as_ref(),
                &ending.text_direction,
                ending.geom.as_ref(),
                ending.placement.as_ref(),
            )?)?;
            budget.push(
                &mut body,
                BodyElement::SectionBreak {
                    kind: ending.kind,
                    columns: ending.columns,
                    headers: Box::new(section_headers),
                    footers: Box::new(section_footers),
                    title_page: ending.title_page,
                    geom: Some(ending.geom),
                    page_num_type: ending.page_num_type,
                    text_direction: ending.text_direction,
                    section_placement: ending.placement,
                    break_line: None,
                },
            )?;
        } else {
            final_headers = Some(section_headers);
            final_footers = Some(section_footers);
        }
    }

    notes::check_all_references_placed(&facts.note_references, placed_note_references)?;
    let (mut footnotes, mut endnotes) = (Vec::new(), Vec::new());
    for story in facts.note_stories.iter().flatten() {
        let (fields, output) = match story.kind {
            super::notes::Kind::Footnote => (&facts.note_fields[0], &mut footnotes),
            super::notes::Kind::Endnote => (&facts.note_fields[1], &mut endnotes),
        };
        let fields = fields.as_ref().map_err(Clone::clone)?;
        notes::project(
            story,
            &facts.note_references,
            fields,
            &mut facts.formatting,
            &mut facts.pictures,
            &mut budget,
            &mut table_sequence,
            output,
        )?;
    }

    if let Some(settings) = note_layout_settings
        .as_mut()
        .filter(|_| !footnotes.is_empty())
    {
        settings.footnote_continuation_notice_story = header_resolver
            .footnote_continuation_notice(
                &mut facts.formatting,
                &mut facts.pictures,
                &mut facts.floating,
                &mut budget,
                &mut table_sequence,
            )?;
    }

    if facts.formatting.unsupported_character_properties
        || facts.formatting.unsupported_paragraph_properties
        || facts.formatting.unsupported_piece_properties
        || facts.formatting.unsupported_table_properties
    {
        // The property was left out where it was met; the text is complete.
        crate::rejection::skipped("direct DOC model encountered unsupported formatting");
    }
    if facts.floating.omitted {
        // The other drawings and the text do not depend on the missing one.
        crate::rejection::skipped("direct DOC model encountered omitted drawing content");
    }

    let mut document = Document {
        section,
        body,
        headers: final_headers.unwrap_or_default(),
        footers: final_footers.unwrap_or_default(),
        settings,
        document_typography_settings,
        footnotes,
        endnotes,
        note_layout_settings,
        page_layout_settings: facts
            .document_settings
            .as_ref()
            .filter(|settings| settings.mirror_margins)
            .map(|_| PageLayoutSettingsWire {
                mirror_margins: Some(true),
                ..PageLayoutSettingsWire::default()
            }),
        ..Document::default()
    };
    let font_records = std::mem::take(&mut facts.formatting.font_records);
    budget.charge(font_records.byte_len())?;
    font_records.store(&mut document);
    report_nested_cell_frame_flow(&mut document, &mut budget)?;
    let mut revision_markup = facts
        .document_settings
        .as_ref()
        .map(|settings| settings.revision_markup)
        .unwrap_or_default();
    // A deleted mark or break has no run in the model that carries it.
    revision_markup.has_marks = facts.formatting.structural_deletion
        || document_has_revision_marks(&document, &mut budget)?;
    if revision_markup.has_marks {
        document.revisions = body_revisions(&document.body, &mut budget)?;
    }
    let mut resources = Vec::new();
    if facts.pictures.has_selected_direct_resources()
        || facts.floating.has_selected_direct_resources()
    {
        let references = direct_picture_references(&document, &mut budget)?;
        resources = facts
            .pictures
            .finish_referenced_direct_resources(&references, &mut budget.remaining_bytes)?;
        facts.floating.append_referenced_direct_resources(
            &mut resources,
            &references,
            &mut budget.remaining_bytes,
        )?;
    }
    Ok(DirectDocResult {
        document,
        resources,
        revision_markup,
        final_view: None,
        structural_deletion: facts.formatting.structural_deletion,
        unused_model_bytes: budget.remaining_bytes,
    })
}

/// Takes the deleted section ends out of the final view (see
/// `Formatting::final_view`), where Word shows one section with the properties
/// of the following one: the text after the deleted end goes on in the same
/// line, and the page, columns and start are those of the following section.
/// The form feed stays in the text of the joined section as a deleted page
/// break, which the view leaves out.
///
/// Returns the sections of the file that each remaining one is made of.
fn join_deleted_sections(
    facts: &mut super::AcquiredDoc<'_>,
) -> Result<Vec<std::ops::RangeInclusive<usize>>, String> {
    let last = facts.sections.len().saturating_sub(1);
    let mut source = Vec::with_capacity(facts.sections.len());
    let mut kept = Vec::with_capacity(facts.sections.len());
    let mut first = 0;
    for (index, section) in std::mem::take(&mut facts.sections).into_iter().enumerate() {
        if index < last {
            let mark = section
                .end
                .checked_sub(1)
                .and_then(|cp| facts.story.position(cp));
            if let Some((_, fc, piece)) = mark {
                let revision =
                    facts
                        .formatting
                        .direct_revision(0, None, fc, piece.prm, &facts.story.prcs)?;
                if revision.is_some_and(|revision| revision.kind == "deletion") {
                    facts.formatting.structural_deletion = true;
                    if facts.formatting.final_view {
                        continue;
                    }
                }
            }
        }
        source.push(first..=index);
        first = index + 1;
        kept.push(section);
    }
    facts.sections = kept;
    Ok(source)
}

/// Report the bounded native-cell projection from `story::project`, not a
/// native Word positioning rule. Homogeneous first-block grids with an acquired
/// cell frame now have a placement consumer; other retained nested-cell frames
/// still lack established ownership. Mirror frames are consumed by TAP positioning,
/// and all other unsupported owners have failed before this final-body pass.
///
/// Scan only retained main-story tables after merge-continuation replacement:
/// one fixed fact per final root body index avoids stale source coordinates
/// and per-paragraph fan-out. O(retained table blocks), no text/run traversal
/// or recursion. The reused borrowed stack and all diagnostic allocations are
/// charged to the cumulative model budget; failure aborts the entire model,
/// never an unreported fallback. A proven native placement consumer must
/// deliberately update this limitation alongside the admission policy.
fn report_nested_cell_frame_flow(
    document: &mut Document,
    budget: &mut ModelBudget,
) -> Result<(), String> {
    fn fixed_string(value: &str, budget: &mut ModelBudget) -> Result<String, String> {
        budget.charge(value.len())?;
        let mut result = String::new();
        result
            .try_reserve_exact(value.len())
            .map_err(|_| "OUTPUT_TOO_LARGE".to_string())?;
        budget.charge(result.capacity().saturating_sub(value.len()))?;
        result.push_str(value);
        Ok(result)
    }

    let Document {
        body, diagnostics, ..
    } = document;
    let mut pending = Vec::new();
    for (index, block) in body.iter().enumerate() {
        let BodyElement::Table(root) = block else {
            continue;
        };
        pending.clear();
        budget.push(&mut pending, (root.as_ref(), false))?;
        let mut has_frame = false;
        'walk: while let Some((table, nested)) = pending.pop() {
            for row in &table.rows {
                for cell in &row.cells {
                    for block in &cell.content {
                        match block {
                            CellElement::Paragraph(paragraph)
                                if nested
                                    && table.table_layout.cell_frame.is_none()
                                    && paragraph.frame_pr.is_some() =>
                            {
                                has_frame = true;
                                break 'walk;
                            }
                            CellElement::Table(child) => {
                                budget.push(&mut pending, (child.as_ref(), true))?;
                            }
                            _ => {}
                        }
                    }
                }
            }
        }
        if has_frame {
            let code = fixed_string(PARSE_DIAGNOSTIC_CODE_NESTED_CELL_FRAME_FLOW, budget)?;
            let part = fixed_string(PARSE_DIAGNOSTIC_PART_NESTED_CELL_FRAME_FLOW, budget)?;
            let mut path = Vec::new();
            budget.push(&mut path, index)?;
            budget.push(
                diagnostics,
                ParseDiagnostic {
                    code,
                    severity: PARSE_DIAGNOSTIC_SEVERITY_NESTED_CELL_FRAME_FLOW,
                    part,
                    path,
                },
            )?;
        }
    }
    Ok(())
}

/// MS-DOC §2.7.2 fRMPrint applies to markup anywhere in the document,
/// including note and textbox stories and the typography of field results.
/// Inspect the final retained model so discarded table continuations cannot
/// select a view. The shared iterative walk also bounds its temporary storage.
fn document_has_revision_marks(
    document: &Document,
    budget: &mut ModelBudget,
) -> Result<bool, String> {
    visit_retained_paragraphs(document, budget, |paragraph, _| {
        // The label of an inserted paragraph is drawn as inserted, also where
        // the paragraph has no other mark.
        let label = paragraph
            .numbering
            .as_ref()
            .and_then(|numbering| numbering.font_facts.as_ref());
        Ok(label.is_some_and(|facts| facts.inserted_by.is_some())
            || paragraph.run_revisions.iter().any(Option::is_some)
            || paragraph.runs.iter().any(|run| match run {
                DocRun::Text(text) => text.revision.is_some(),
                DocRun::Field(field) => field
                    .typography_acquisition
                    .as_ref()
                    .is_some_and(|wire| wire.revision.is_some()),
                _ => false,
            }))
    })
}

#[derive(Clone, Copy)]
enum RetainedBlock<'a> {
    Body(&'a BodyElement),
    Cell(&'a CellElement),
}

/// Visit paragraphs in every retained story, including nested tables and
/// textboxes. This is O(retained nodes) with no Rust recursion. Charge the
/// O(retained nodes) worst-case stack to the cumulative model budget, including
/// temporary capacity, and permit consumers to stop after finding a fact.
fn visit_retained_paragraphs<'a>(
    document: &'a Document,
    budget: &mut ModelBudget,
    mut visit: impl FnMut(&'a docx_model::DocParagraph, &mut ModelBudget) -> Result<bool, String>,
) -> Result<bool, String> {
    fn push_headers<'a>(
        headers: &'a HeadersFooters,
        pending: &mut Vec<RetainedBlock<'a>>,
        budget: &mut ModelBudget,
    ) -> Result<(), String> {
        for header in [&headers.default, &headers.first, &headers.even]
            .into_iter()
            .flatten()
        {
            for block in &header.body {
                budget.push(pending, RetainedBlock::Body(block))?;
            }
        }
        Ok(())
    }
    let mut pending = Vec::new();
    for block in &document.body {
        budget.push(&mut pending, RetainedBlock::Body(block))?;
    }
    push_headers(&document.headers, &mut pending, budget)?;
    push_headers(&document.footers, &mut pending, budget)?;
    for note in document.footnotes.iter().chain(&document.endnotes) {
        for block in &note.content {
            budget.push(&mut pending, RetainedBlock::Body(block))?;
        }
    }
    while let Some(block) = pending.pop() {
        match block {
            RetainedBlock::Body(BodyElement::Paragraph(value))
            | RetainedBlock::Cell(CellElement::Paragraph(value)) => {
                if visit(value, budget)? {
                    return Ok(true);
                }
                for run in &value.runs {
                    if let DocRun::Shape(shape) = run {
                        for block in &shape.text_box_content {
                            match block {
                                docx_model::TextBoxBlockWire::Body(block) => {
                                    budget.push(&mut pending, RetainedBlock::Body(block))?
                                }
                                docx_model::TextBoxBlockWire::Unsupported { .. } => {
                                    return Err(unsupported(
                                        "unexpected unsupported direct DOC textbox block",
                                    ))
                                }
                            }
                        }
                    }
                }
            }
            RetainedBlock::Body(BodyElement::Table(value))
            | RetainedBlock::Cell(CellElement::Table(value)) => {
                for row in &value.rows {
                    for cell in &row.cells {
                        for block in &cell.content {
                            budget.push(&mut pending, RetainedBlock::Cell(block))?;
                        }
                    }
                }
            }
            RetainedBlock::Body(BodyElement::SectionBreak {
                headers, footers, ..
            }) => {
                push_headers(headers, &mut pending, budget)?;
                push_headers(footers, &mut pending, budget)?;
            }
            RetainedBlock::Body(
                BodyElement::PageBreak { .. } | BodyElement::ColumnBreak { .. },
            ) => {}
        }
    }
    Ok(false)
}

/// The document's revision list (`Document::revisions`), which the DOCX parser
/// builds from the `w:ins` and `w:del` wrappers of the body in document order.
/// MS-DOC marks characters instead: adjacent runs of a paragraph with the same
/// revision form one entry. Its text is, as in a DOCX, that of the runs
/// themselves: neither tabs nor note marks. Two differences remain: the DOCX
/// list also has an entry without text per revised paragraph mark and row,
/// and one more for the insertion around a deletion.
fn body_revisions(
    body: &[BodyElement],
    budget: &mut ModelBudget,
) -> Result<Vec<docx_model::DocxRevision>, String> {
    let mut revisions: Vec<docx_model::DocxRevision> = Vec::new();
    // Children are pushed in reverse, so the walk visits document order.
    let mut pending = Vec::new();
    for block in body.iter().rev() {
        budget.push(&mut pending, RetainedBlock::Body(block))?;
    }
    while let Some(block) = pending.pop() {
        match block {
            RetainedBlock::Body(BodyElement::Paragraph(value))
            | RetainedBlock::Cell(CellElement::Paragraph(value)) => {
                let mut open: Option<&docx_model::RunRevision> = None;
                for (run, revision) in value.runs.iter().zip(&value.run_revisions) {
                    let Some(revision) = revision else {
                        open = None;
                        continue;
                    };
                    let same = open.is_some_and(|open| {
                        (&open.kind, &open.author, &open.date, &open.inserted_by)
                            == (
                                &revision.kind,
                                &revision.author,
                                &revision.date,
                                &revision.inserted_by,
                            )
                    });
                    if !same {
                        let entry = docx_model::DocxRevision {
                            kind: revision.kind.clone(),
                            id: None,
                            author: revision.author.clone(),
                            date: revision.date.clone(),
                            text: String::new(),
                        };
                        budget.charge(
                            entry.kind.capacity()
                                + entry.author.as_ref().map_or(0, String::capacity)
                                + entry.date.as_ref().map_or(0, String::capacity),
                        )?;
                        budget.push(&mut revisions, entry)?;
                        open = Some(revision);
                    }
                    let text = match run {
                        DocRun::Text(run) if run.note_ref.is_none() && run.text != "\t" => {
                            &run.text
                        }
                        DocRun::Field(field) => &field.fallback_text,
                        _ => continue,
                    };
                    let entry = revisions.last_mut().expect("an open entry");
                    let capacity = entry.text.capacity();
                    entry.text.push_str(text);
                    budget.charge(entry.text.capacity() - capacity)?;
                }
                for run in value.runs.iter().rev() {
                    if let DocRun::Shape(shape) = run {
                        for block in shape.text_box_content.iter().rev() {
                            if let docx_model::TextBoxBlockWire::Body(block) = block {
                                budget.push(&mut pending, RetainedBlock::Body(block))?;
                            }
                        }
                    }
                }
            }
            RetainedBlock::Body(BodyElement::Table(value))
            | RetainedBlock::Cell(CellElement::Table(value)) => {
                for cell in value
                    .rows
                    .iter()
                    .rev()
                    .flat_map(|row| row.cells.iter().rev())
                {
                    for block in cell.content.iter().rev() {
                        budget.push(&mut pending, RetainedBlock::Cell(block))?;
                    }
                }
            }
            RetainedBlock::Body(
                BodyElement::SectionBreak { .. }
                | BodyElement::PageBreak { .. }
                | BodyElement::ColumnBreak { .. },
            ) => {}
        }
    }
    Ok(revisions)
}

/// Collect direct-DOC picture references after table merge projection discards
/// continuation content. The common retained-story walk bounds its stack; the
/// O(references) vector is charged to the same cumulative model budget. Sorting
/// costs O(references log references). No selected pictures bypass this pass.
fn direct_picture_references<'a>(
    document: &'a Document,
    budget: &mut ModelBudget,
) -> Result<Vec<&'a str>, String> {
    fn push_key<'a>(
        key: &'a str,
        references: &mut Vec<&'a str>,
        budget: &mut ModelBudget,
    ) -> Result<(), String> {
        if !key.starts_with("legacy-doc/") {
            return Ok(());
        }
        if !(key.starts_with("legacy-doc/image/")
            || key.starts_with("legacy-doc/bullet/")
            || key.starts_with("legacy-doc/float/"))
        {
            return Err(unsupported("unknown direct DOC picture resource namespace"));
        }
        budget.push(references, key)
    }
    let mut references = Vec::new();
    visit_retained_paragraphs(document, budget, |paragraph, budget| {
        if let Some(numbering) = &paragraph.numbering {
            if let Some(key) = &numbering.pic_bullet_image_path {
                push_key(key, &mut references, budget)?;
            }
        }
        for run in &paragraph.runs {
            match run {
                DocRun::Image(image) => {
                    push_key(&image.image_path, &mut references, budget)?;
                    if let Some(key) = &image.svg_image_path {
                        push_key(key, &mut references, budget)?;
                    }
                }
                DocRun::Shape(shape) => {
                    if let Some(docx_model::ShapeFill::Image { image_path, .. }) = &shape.fill {
                        push_key(image_path, &mut references, budget)?;
                    }
                }
                _ => {}
            }
        }
        Ok(false)
    })?;
    references.sort_unstable();
    references.dedup();
    Ok(references)
}

/// Cumulative admitted model storage, not serialized size or an RSS estimate.
/// Count struct storage, owned dynamic payload and vector capacity growth.
/// Temporary paragraph templates are charged without refunds. Acquisition and
/// tokenization retain their separate input/structure limits; this budget stops
/// CHPX fragmentation from multiplying retained model allocations unchecked.
struct ModelBudget {
    remaining_bytes: usize,
}

impl ModelBudget {
    fn new(remaining_bytes: usize) -> Self {
        Self { remaining_bytes }
    }

    fn charge(&mut self, required: usize) -> Result<(), String> {
        self.remaining_bytes = self
            .remaining_bytes
            .checked_sub(required)
            .ok_or_else(|| "OUTPUT_TOO_LARGE".to_string())?;
        Ok(())
    }

    fn paragraph(&mut self, paragraph: &docx_model::DocParagraph) -> Result<(), String> {
        self.charge(std::mem::size_of::<docx_model::DocParagraph>())?;
        self.charge(payload::paragraph(paragraph)?)
    }

    fn normalized_paragraph(&mut self, paragraph: &docx_model::DocParagraph) -> Result<(), String> {
        self.charge(std::mem::size_of::<docx_model::DocParagraph>())?;
        self.charge(payload::paragraph_metadata(paragraph)?)?;
        self.charge(
            paragraph
                .runs
                .capacity()
                .checked_mul(std::mem::size_of::<DocRun>())
                .ok_or("OUTPUT_TOO_LARGE")?,
        )
    }

    fn push<T>(&mut self, values: &mut Vec<T>, value: T) -> Result<(), String> {
        if values.len() == values.capacity() {
            let old = values.capacity();
            let growth = old.max(1);
            self.charge(
                growth
                    .checked_mul(std::mem::size_of::<T>())
                    .ok_or("OUTPUT_TOO_LARGE")?,
            )?;
            values
                .try_reserve_exact(growth)
                .map_err(|_| "OUTPUT_TOO_LARGE".to_string())?;
            // Allocators may reserve more than requested. Charge that excess
            // before retaining another value; failures drop the whole model.
            let expected = old.checked_add(growth).ok_or("OUTPUT_TOO_LARGE")?;
            self.charge(
                values
                    .capacity()
                    .saturating_sub(expected)
                    .checked_mul(std::mem::size_of::<T>())
                    .ok_or("OUTPUT_TOO_LARGE")?,
            )?;
        }
        values.push(value);
        Ok(())
    }

    fn text(
        &mut self,
        runs: &mut Vec<DocRun>,
        run: &mut docx_model::TextRun,
        text: &str,
    ) -> Result<(), String> {
        self.charge(std::mem::size_of::<docx_model::TextRun>())?;
        self.charge(payload::text_run(run)?)?;
        self.charge(text.len())?;
        run.text
            .try_reserve_exact(text.len())
            .map_err(|_| "OUTPUT_TOO_LARGE".to_string())?;
        self.charge(run.text.capacity().saturating_sub(text.len()))?;
        run.text.push_str(text);
        self.push(runs, DocRun::Text(Box::new(std::mem::take(run))))
    }
}

/// Project one story without fields, notes or drawings exactly as the main
/// document projects a single-section body, for unit tests of the shared
/// piece-table and formatting machinery.
#[cfg(test)]
pub(in crate::doc) fn project_story_for_test(
    story: &super::Story<'_>,
    formatting: &mut super::formatting::Formatting<'_>,
) -> Result<Vec<BodyElement>, String> {
    formatting.configure_table_styles(0x00c1, true);
    let paragraphs = super::tokenize_with_fields(&story.text, &mut Fields::default(), 0, true);
    let mut numbering = super::numbering::direct::Store::default();
    numbering.begin_story()?;
    let mut pictures = super::pictures::Store::new(&[]);
    let mut budget = ModelBudget::new(64 * 1024 * 1024);
    let mut body = Vec::new();
    story::project(
        story,
        paragraphs,
        formatting,
        &mut numbering,
        &mut pictures,
        None,
        &mut budget,
        &mut body,
        None,
        false,
        &mut 0,
        final_view::Kind::Main,
    )?;
    Ok(body)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::cfb::{test_support::build_scoped_cfb, CompoundFile};

    fn source(text: &str) -> Vec<u8> {
        let units: Vec<u16> = text.encode_utf16().collect();
        source_with_sections_and_header(text, &[(units.len(), 2, 12240, 15840, 1, 720)], None)
    }

    fn source_with_sections(text: &str, sections: &[(usize, u8, u16, u16, u16, u16)]) -> Vec<u8> {
        source_with_sections_and_header(text, sections, None)
    }

    fn source_with_sections_and_header(
        text: &str,
        sections: &[(usize, u8, u16, u16, u16, u16)],
        authored_blank_header: Option<bool>,
    ) -> Vec<u8> {
        source_with_typography(text, sections, authored_blank_header, None, None, None)
    }

    pub(super) fn source_with_typography(
        text: &str,
        sections: &[(usize, u8, u16, u16, u16, u16)],
        authored_blank_header: Option<bool>,
        normal_hps: Option<u16>,
        body_hps: Option<u16>,
        header_slots: Option<&[Option<&str>]>,
    ) -> Vec<u8> {
        source_with_stories(
            text,
            sections,
            authored_blank_header,
            normal_hps,
            body_hps,
            header_slots,
            None,
        )
    }

    /// Footnote document for `source_with_stories`: note texts (each ending
    /// with its paragraph mark), their main-story reference CPs and FRD
    /// automatic flags, the six separator stories (each including its guard)
    /// and an optional raw DOP.
    pub(super) struct NotesFixture<'a> {
        pub(super) notes: &'a [&'a str],
        pub(super) references: &'a [(u32, bool)],
        pub(super) separators: [&'a str; 6],
        pub(super) dop: Option<Vec<u8>>,
    }

    /// Dop97-sized DOP with Word's default note properties: bottom-of-page
    /// footnotes, continuous numbering from 1, end-of-document endnotes and
    /// Arabic footnote/endnote formats.
    pub(super) fn default_note_dop() -> Vec<u8> {
        let mut dop = vec![0u8; 500];
        dop[0] = 1 << 5;
        dop[2..4].copy_from_slice(&(1u16 << 2).to_le_bytes());
        dop[10..12].copy_from_slice(&720u16.to_le_bytes());
        dop[52..54].copy_from_slice(&(1u16 << 2).to_le_bytes());
        dop[54] = 3;
        dop
    }

    pub(super) fn source_with_stories(
        text: &str,
        sections: &[(usize, u8, u16, u16, u16, u16)],
        authored_blank_header: Option<bool>,
        normal_hps: Option<u16>,
        body_hps: Option<u16>,
        header_slots: Option<&[Option<&str>]>,
        notes: Option<&NotesFixture<'_>>,
    ) -> Vec<u8> {
        let main_units = text.encode_utf16().count();
        let footnote_text = notes
            .map(|fixture| format!("{}\r", fixture.notes.concat()))
            .unwrap_or_default();
        let (header, header_cps) = if let Some(slots) = header_slots {
            assert_eq!(slots.len(), sections.len() * 6);
            let (mut header, mut cps) = if let Some(fixture) = notes {
                let mut cps = vec![0u32];
                for separator in fixture.separators {
                    cps.push(cps.last().unwrap() + separator.encode_utf16().count() as u32);
                }
                (fixture.separators.concat(), cps)
            } else {
                (String::from("\r"), vec![0u32, 1, 1, 1, 1, 1, 1])
            };
            let mut cp = *cps.last().unwrap();
            for slot in slots {
                if let Some(content) = slot {
                    assert!(content.ends_with('\r'));
                    header.push_str(content);
                    header.push('\r');
                    cp += content.encode_utf16().count() as u32 + 1;
                }
                cps.push(cp);
            }
            header.push('\r');
            (header, Some(cps))
        } else {
            (
                match authored_blank_header {
                    None => String::new(),
                    Some(false) => "\r\r".into(),
                    Some(true) => "\r\r\r\r".into(),
                },
                None,
            )
        };
        let units: Vec<u16> = text
            .encode_utf16()
            .chain(footnote_text.encode_utf16())
            .chain(header.encode_utf16())
            .collect();
        let text_offset = 0x400usize;
        let mut word = vec![0u8; text_offset + units.len() * 2];
        super::super::write_minimal_word97_test_header(&mut word);
        word[6..8].copy_from_slice(&1033u16.to_le_bytes());
        word[0x4c..0x50].copy_from_slice(&(main_units as u32).to_le_bytes());
        word[0x50..0x54]
            .copy_from_slice(&(footnote_text.encode_utf16().count() as u32).to_le_bytes());
        word[0x54..0x58].copy_from_slice(&(header.encode_utf16().count() as u32).to_le_bytes());
        word[0x1a2..0x1a6].copy_from_slice(&0u32.to_le_bytes());
        word[0x1a6..0x1aa].copy_from_slice(&21u32.to_le_bytes());
        for (index, unit) in units.iter().enumerate() {
            word[text_offset + index * 2..text_offset + index * 2 + 2]
                .copy_from_slice(&unit.to_le_bytes());
        }
        let mut table = vec![0x02];
        table.extend_from_slice(&16u32.to_le_bytes());
        table.extend_from_slice(&0u32.to_le_bytes());
        table.extend_from_slice(&(units.len() as u32).to_le_bytes());
        table.extend_from_slice(&0u16.to_le_bytes());
        table.extend_from_slice(&(text_offset as u32).to_le_bytes());
        table.extend_from_slice(&0u16.to_le_bytes());
        let section_table_offset = table.len();
        let mut sepx_offsets = Vec::new();
        for &(_, kind, width, height, columns, spacing) in sections {
            let mut sepx = Vec::new();
            sepx.extend([0x09, 0x30, kind]);
            for (code, value) in [
                (0x9023u16, 1440u16),
                (0x9024, 1440),
                (0xb021, 1440),
                (0xb022, 1440),
                (0xb01f, width),
                (0xb020, height),
                (0x500b, columns - 1),
                (0x900c, spacing),
            ] {
                sepx.extend(code.to_le_bytes());
                sepx.extend(value.to_le_bytes());
            }
            sepx_offsets.push(word.len());
            word.extend((sepx.len() as u16).to_le_bytes());
            word.extend(sepx);
        }
        let section_table_size = 4 + sections.len() * 16;
        let mut section_table = vec![0; section_table_size];
        for (index, &(end, ..)) in sections.iter().enumerate() {
            section_table[(index + 1) * 4..(index + 2) * 4]
                .copy_from_slice(&(end as u32).to_le_bytes());
            let sed = (sections.len() + 1) * 4 + index * 12;
            section_table[sed + 2..sed + 6]
                .copy_from_slice(&(sepx_offsets[index] as u32).to_le_bytes());
        }
        table.extend(section_table);
        word[0xca..0xce].copy_from_slice(&(section_table_offset as u32).to_le_bytes());
        word[0xce..0xd2].copy_from_slice(&(section_table_size as u32).to_le_bytes());

        if let Some(cps) = header_cps {
            let mut hdd = Vec::new();
            for cp in cps {
                hdd.extend(cp.to_le_bytes());
            }
            hdd.extend(u32::MAX.to_le_bytes());
            append_table_part(&mut word, &mut table, 0xf2, &hdd);
        } else if let Some(authored) = authored_blank_header {
            let mut hdd = Vec::new();
            for index in 0..14 {
                let cp: u32 = match index {
                    0 | 13 => 0,
                    1..=6 => 1,
                    _ if authored => 3,
                    _ => 1,
                };
                hdd.extend(cp.to_le_bytes());
            }
            append_table_part(&mut word, &mut table, 0xf2, &hdd);
        }
        if let Some(fixture) = notes {
            let mut references = Vec::new();
            for (cp, _) in fixture.references {
                references.extend(cp.to_le_bytes());
            }
            references.extend((main_units as u32).to_le_bytes());
            for (_, automatic) in fixture.references {
                references.extend(u16::from(*automatic).to_le_bytes());
            }
            append_table_part(&mut word, &mut table, 0xaa, &references);
            let mut boundaries = Vec::new();
            let mut cp = 0u32;
            for note in fixture.notes {
                boundaries.extend(cp.to_le_bytes());
                cp += note.encode_utf16().count() as u32;
            }
            boundaries.extend(cp.to_le_bytes());
            boundaries.extend((cp + 1).to_le_bytes());
            append_table_part(&mut word, &mut table, 0xb2, &boundaries);
            if let Some(dop) = &fixture.dop {
                append_table_part(&mut word, &mut table, 0x192, dop);
            }
        }
        for (story, fib_offset) in [
            (text, 0x11a),
            (header.as_str(), 0x122),
            (footnote_text.as_str(), 0x12a),
        ] {
            if let Some(field_table) = field_plc(story) {
                append_table_part(&mut word, &mut table, fib_offset, &field_table);
            }
        }

        let mut font_table = vec![1, 0, 0, 0];
        let mut font = vec![0; 39];
        for unit in "Test Font\0".encode_utf16() {
            font.extend(unit.to_le_bytes());
        }
        font_table.push(font.len() as u8);
        font_table.extend(font);
        append_table_part(&mut word, &mut table, 0x112, &font_table);

        let mut style_header = vec![0; 18];
        style_header[0..2].copy_from_slice(&15u16.to_le_bytes());
        style_header[2..4].copy_from_slice(&10u16.to_le_bytes());
        for offset in [12usize, 14, 16] {
            style_header[offset..offset + 2].copy_from_slice(&0u16.to_le_bytes());
        }
        let mut stylesheet = Vec::new();
        stylesheet.extend(18u16.to_le_bytes());
        stylesheet.extend(style_header);
        let mut normal = vec![0; 14];
        normal[2..4].copy_from_slice(&0xfff1u16.to_le_bytes());
        if let Some(size) = normal_hps {
            normal[4..6].copy_from_slice(&2u16.to_le_bytes());
            normal.extend([2, 0, 0, 0]);
            normal.extend([4, 0, 0x43, 0x4a]);
            normal.extend(size.to_le_bytes());
        }
        stylesheet.extend((normal.len() as u16).to_le_bytes());
        stylesheet.append(&mut normal);
        for _ in 1..15 {
            stylesheet.extend(0u16.to_le_bytes());
        }
        append_table_part(&mut word, &mut table, 0xa2, &stylesheet);

        for fib_offset in [0xfausize, 0x102] {
            while !word.len().is_multiple_of(512) {
                word.push(0);
            }
            let page_number = word.len() / 512;
            let mut page = vec![0; 512];
            page[0..4].copy_from_slice(&(text_offset as u32).to_le_bytes());
            page[4..8].copy_from_slice(&((text_offset + units.len() * 2) as u32).to_le_bytes());
            if fib_offset == 0xfa {
                if let Some(size) = body_hps {
                    page[8] = 32;
                    page[64..69].copy_from_slice(&[4, 0x43, 0x4a, size as u8, (size >> 8) as u8]);
                }
            }
            page[511] = 1;
            word.extend(page);
            let mut bte = Vec::new();
            bte.extend((text_offset as u32).to_le_bytes());
            bte.extend(((text_offset + units.len() * 2) as u32).to_le_bytes());
            bte.extend((page_number as u32).to_le_bytes());
            append_table_part(&mut word, &mut table, fib_offset, &bte);
        }
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    /// MS-DOC 2.8.25 Plcfld for every field character in `story`: flt from
    /// the instruction keyword and grffldEnd fHasSep/fNested from structure.
    pub(super) fn field_plc(story: &str) -> Option<Vec<u8>> {
        let units: Vec<u16> = story.encode_utf16().collect();
        let mut entries: Vec<(u32, u8, u8)> = Vec::new();
        let mut open: Vec<(usize, bool)> = Vec::new();
        for (cp, unit) in units.iter().enumerate() {
            match unit {
                0x13 => {
                    let keyword: String = char::decode_utf16(units[cp + 1..].iter().copied())
                        .map(|value| value.unwrap_or(' '))
                        .skip_while(|value| *value == ' ')
                        .take_while(|value| value.is_ascii_alphabetic())
                        .collect();
                    let flt = match keyword.to_ascii_uppercase().as_str() {
                        "PAGE" => 0x21,
                        "NUMPAGES" => 0x1a,
                        "DATE" => 0x1f,
                        "TIME" => 0x20,
                        "REF" => 0x03,
                        "IF" => 0x07,
                        _ => 0x01,
                    };
                    open.push((entries.len(), false));
                    entries.push((cp as u32, 0x13, flt));
                }
                0x14 => {
                    open.last_mut().unwrap().1 = true;
                    entries.push((cp as u32, 0x14, 0));
                }
                0x15 => {
                    let (_, separator) = open.pop().unwrap();
                    let flags =
                        if separator { 0x80 } else { 0 } | if open.is_empty() { 0 } else { 0x40 };
                    entries.push((cp as u32, 0x15, flags));
                }
                _ => {}
            }
        }
        if entries.is_empty() {
            return None;
        }
        let mut plc = Vec::new();
        for (cp, ..) in &entries {
            plc.extend(cp.to_le_bytes());
        }
        plc.extend((units.len() as u32).to_le_bytes());
        for (_, marker, grffld) in entries {
            plc.extend([marker, grffld]);
        }
        Some(plc)
    }

    fn append_table_part(word: &mut [u8], table: &mut Vec<u8>, fib_offset: usize, part: &[u8]) {
        word[fib_offset..fib_offset + 4].copy_from_slice(&(table.len() as u32).to_le_bytes());
        word[fib_offset + 4..fib_offset + 8].copy_from_slice(&(part.len() as u32).to_le_bytes());
        table.extend(part);
    }

    fn numbered_source(text: &str) -> Vec<u8> {
        with_numbering(&source(text))
    }

    pub(super) fn with_numbering(source: &[u8]) -> Vec<u8> {
        with_numbering_level_chpx(source, &[])
    }

    /// `with_numbering` whose level carries `chpx` as its grpprlChpx. Other
    /// streams (such as Data) are kept.
    fn with_numbering_level_chpx(source: &[u8], chpx: &[u8]) -> Vec<u8> {
        let cfb = CompoundFile::open(source).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        let data = cfb.stream("Data").ok();

        // One simple decimal LST/LVL. LVLF.rgbxchNums points at the first
        // UTF-16 unit; the unit value is the referenced zero-based level.
        let list_start = table.len();
        let mut list = vec![0; 28];
        list[..4].copy_from_slice(&42i32.to_le_bytes());
        for style in list[8..26].as_chunks_mut::<2>().0 {
            style.copy_from_slice(&0x0fffu16.to_le_bytes());
        }
        list[26] = 1;
        table.extend(1u16.to_le_bytes());
        table.extend(list);
        word[0x2e2..0x2e6].copy_from_slice(&(list_start as u32).to_le_bytes());
        word[0x2e6..0x2ea].copy_from_slice(&30u32.to_le_bytes());
        let mut level = vec![0; 28];
        level[0] = 1;
        level[6] = 1;
        level[24] = chpx.len() as u8;
        level.extend(chpx);
        level.extend([2, 0, 0, 0, b'.', 0]);
        table.extend(level);

        let lfo_start = table.len();
        table.extend(1u32.to_le_bytes());
        let mut lfo = vec![0; 16];
        lfo[..4].copy_from_slice(&42i32.to_le_bytes());
        table.extend(lfo);
        table.extend([0xff; 4]);
        word[0x2ea..0x2ee].copy_from_slice(&(lfo_start as u32).to_le_bytes());
        word[0x2ee..0x2f2].copy_from_slice(&24u32.to_le_bytes());

        // Apply sprmPIlvl=0 and sprmPIlfo=1 to the existing single PAPX run.
        let bte = u32::from_le_bytes(word[0x102..0x106].try_into().unwrap()) as usize;
        let page_number = u32::from_le_bytes(table[bte + 8..bte + 12].try_into().unwrap()) as usize;
        let page = &mut word[page_number * 512..(page_number + 1) * 512];
        page[8] = 32;
        page[64] = 5;
        page[65..74].copy_from_slice(&[0, 0, 0x0a, 0x26, 0, 0x0b, 0x46, 1, 0]);
        let mut streams = vec![("WordDocument", word), ("0Table", table)];
        streams.extend(data.map(|data| ("Data", data)));
        build_scoped_cfb(&streams)
    }

    /// Append SttbfBkmk/Plcfbkf/Plcfbkl ([MS-DOC] 2.9.279, 2.8.10, 2.8.12)
    /// for `(name, start, limit)` bookmarks, keeping every other stream.
    fn with_bookmarks(source: &[u8], bookmarks: &[(&str, u32, u32)]) -> Vec<u8> {
        let cfb = CompoundFile::open(source).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        let data = cfb.stream("Data").ok();
        let count = bookmarks.len() as u16;
        let mut names = [0xffffu16, count, 0]
            .into_iter()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>();
        for (name, _, _) in bookmarks {
            names.extend((name.encode_utf16().count() as u16).to_le_bytes());
            names.extend(name.encode_utf16().flat_map(u16::to_le_bytes));
        }
        let mut starts = Vec::new();
        let mut limits = Vec::new();
        for (_, start, limit) in bookmarks {
            starts.extend(start.to_le_bytes());
            limits.extend(limit.to_le_bytes());
        }
        starts.extend(u32::MAX.to_le_bytes());
        limits.extend(u32::MAX.to_le_bytes());
        for index in 0..count {
            starts.extend(index.to_le_bytes());
            starts.extend(0u16.to_le_bytes());
        }
        for (field, part) in [(0x142, names), (0x14a, starts), (0x152, limits)] {
            word[field..field + 4].copy_from_slice(&(table.len() as u32).to_le_bytes());
            word[field + 4..field + 8].copy_from_slice(&(part.len() as u32).to_le_bytes());
            table.extend(part);
        }
        let mut streams = vec![("WordDocument", word), ("0Table", table)];
        streams.extend(data.map(|data| ("Data", data)));
        build_scoped_cfb(&streams)
    }

    fn hide_first_utf16_unit(bytes: &[u8]) -> Vec<u8> {
        let cfb = CompoundFile::open(bytes).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let table = cfb.stream("0Table").unwrap();
        let bte = u32::from_le_bytes(word[0xfa..0xfe].try_into().unwrap()) as usize;
        let page_number = u32::from_le_bytes(table[bte + 8..bte + 12].try_into().unwrap()) as usize;
        let page = &mut word[page_number * 512..(page_number + 1) * 512];
        let end = u32::from_le_bytes(page[4..8].try_into().unwrap());
        page[0..4].copy_from_slice(&0x400u32.to_le_bytes());
        page[4..8].copy_from_slice(&0x402u32.to_le_bytes());
        page[8..12].copy_from_slice(&end.to_le_bytes());
        page[12] = 32;
        page[13] = 0;
        page[64..68].copy_from_slice(&[3, 0x3c, 0x08, 1]);
        page[511] = 2;
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    fn picture_record(kind: u16, options: u16, body: &[u8]) -> Vec<u8> {
        [
            options.to_le_bytes().as_slice(),
            &kind.to_le_bytes(),
            &(body.len() as u32).to_le_bytes(),
            body,
        ]
        .concat()
    }

    fn picture_source(text: &str, vanish: bool) -> Vec<u8> {
        with_picture_data(&source(text), vanish)
    }

    fn source_with_proofing(text: &str, no_proof: bool) -> Vec<u8> {
        let mut chpx = vec![0x35, 0x08, 1];
        if no_proof {
            chpx.extend([0x75, 0x08, 1]);
        }
        source_with_direct_chpx(text, &chpx)
    }

    fn source_with_direct_chpx(text: &str, chpx: &[u8]) -> Vec<u8> {
        let source = source(text);
        let cfb = CompoundFile::open(&source).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let table = cfb.stream("0Table").unwrap();
        let bte = u32::from_le_bytes(word[0xfa..0xfe].try_into().unwrap()) as usize;
        let page_number = u32::from_le_bytes(table[bte + 8..bte + 12].try_into().unwrap()) as usize;
        let page = &mut word[page_number * 512..(page_number + 1) * 512];
        page[8] = 32;
        page[64] = chpx.len() as u8;
        page[65..65 + chpx.len()].copy_from_slice(chpx);
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    /// Isolate a one-CP control's CHPX from both neighboring Unicode text
    /// spans. This prevents a text run or paragraph mark from validating the
    /// control's operand on its behalf.
    fn source_with_control_chpx(text: &str, cp: usize, chpx: &[u8]) -> Vec<u8> {
        let source = source(text);
        let cfb = CompoundFile::open(&source).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let table = cfb.stream("0Table").unwrap();
        let bte = u32::from_le_bytes(word[0xfa..0xfe].try_into().unwrap()) as usize;
        let page_number = u32::from_le_bytes(table[bte + 8..bte + 12].try_into().unwrap()) as usize;
        let page = &mut word[page_number * 512..(page_number + 1) * 512];
        page.fill(0);
        for (index, boundary) in [0, cp, cp + 1, text.encode_utf16().count()]
            .into_iter()
            .enumerate()
        {
            page[index * 4..index * 4 + 4]
                .copy_from_slice(&((0x400 + boundary * 2) as u32).to_le_bytes());
        }
        page[17] = 32;
        page[64] = chpx.len() as u8;
        page[65..65 + chpx.len()].copy_from_slice(chpx);
        page[511] = 3;
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    pub(super) fn with_picture_data(source: &[u8], vanish: bool) -> Vec<u8> {
        let cfb = CompoundFile::open(source).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let table = cfb.stream("0Table").unwrap();
        let bte = u32::from_le_bytes(word[0xfa..0xfe].try_into().unwrap()) as usize;
        let page_number = u32::from_le_bytes(table[bte + 8..bte + 12].try_into().unwrap()) as usize;
        let page = &mut word[page_number * 512..(page_number + 1) * 512];
        let mut sprms = vec![0x55, 0x08, 1, 0x03, 0x6a, 0, 0, 0, 0];
        if vanish {
            sprms.extend([0x3c, 0x08, 1]);
        }
        page[8] = 32;
        page[64] = sprms.len() as u8;
        page[65..65 + sprms.len()].copy_from_slice(&sprms);

        let png = {
            let mut bytes = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
            bytes.extend_from_slice(&2u32.to_be_bytes());
            bytes.extend_from_slice(&3u32.to_be_bytes());
            bytes.extend_from_slice(&[8, 2, 0, 0, 0, 0, 0, 0, 0]);
            bytes
        };
        let raster = picture_record(0xf01e, 0x6e0 << 4, &[vec![0; 17], png].concat());
        let mut options = Vec::new();
        for (key, value) in [
            (0x0104u16, 1u32),
            (0x0100, 8192),
            (0x0101, 16384),
            (0x0102, 24576),
            (0x0103, 32768),
            (4, 90 * 65536),
        ] {
            options.extend(key.to_le_bytes());
            options.extend(value.to_le_bytes());
        }
        let mut shape = picture_record(0xf00a, (75 << 4) | 2, &[1, 0, 0, 0, 0x40, 8, 0, 0]);
        shape.extend(picture_record(0xf00b, (6 << 4) | 3, &options));
        let mut data = vec![0u8; 68];
        data[4..6].copy_from_slice(&68u16.to_le_bytes());
        data[6..8].copy_from_slice(&100u16.to_le_bytes());
        data[28..30].copy_from_slice(&1440u16.to_le_bytes());
        data[30..32].copy_from_slice(&720u16.to_le_bytes());
        data[32..34].copy_from_slice(&500u16.to_le_bytes());
        data[34..36].copy_from_slice(&2000u16.to_le_bytes());
        data.extend(picture_record(0xf004, 15, &shape));
        data.extend(raster);
        let length = data.len() as u32;
        data[..4].copy_from_slice(&length.to_le_bytes());
        data[88..92].copy_from_slice(&0xc0u32.to_le_bytes());
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table), ("Data", data)])
    }

    fn floating_picture_source(text: &str, vanish: bool) -> Vec<u8> {
        let source = source(text);
        let cfb = CompoundFile::open(&source).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        let bte = u32::from_le_bytes(word[0xfa..0xfe].try_into().unwrap()) as usize;
        let page_number = u32::from_le_bytes(table[bte + 8..bte + 12].try_into().unwrap()) as usize;
        let page = &mut word[page_number * 512..(page_number + 1) * 512];
        let mut chpx = vec![0x55, 0x08, 1];
        if vanish {
            chpx.extend([0x3c, 0x08, 1]);
        }
        page[8] = 32;
        page[64] = chpx.len() as u8;
        page[65..65 + chpx.len()].copy_from_slice(&chpx);

        let main_units = text.encode_utf16().count();
        let anchor_offset = table.len();
        let flags = (1u16 << 1) | (2 << 3) | (2 << 5) | (2 << 9) | (1 << 15);
        let mut anchors = [
            1u32.to_le_bytes().as_slice(),
            &(main_units as u32).to_le_bytes(),
            &1027u32.to_le_bytes(),
            &(-100i32).to_le_bytes(),
            &200i32.to_le_bytes(),
            &300i32.to_le_bytes(),
            &500i32.to_le_bytes(),
            &flags.to_le_bytes(),
            &[0; 4],
        ]
        .concat();
        word[0x1da..0x1de].copy_from_slice(&(anchor_offset as u32).to_le_bytes());
        word[0x1de..0x1e2].copy_from_slice(&(anchors.len() as u32).to_le_bytes());
        table.append(&mut anchors);

        let mut png = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
        png.extend(2u32.to_be_bytes());
        png.extend(3u32.to_be_bytes());
        png.extend([8, 2, 0, 0, 0, 0, 0, 0, 0]);
        let blip = picture_record(0xf01e, 0x6e0 << 4, &[vec![0; 17], png].concat());
        let delayed = word.len();
        word.extend(&blip);
        let mut bse = vec![0; 36];
        bse[0] = 6;
        bse[1] = 6;
        bse[20..24].copy_from_slice(&(blip.len() as u32).to_le_bytes());
        bse[24] = 1;
        bse[28..32].copy_from_slice(&(delayed as u32).to_le_bytes());
        let group = picture_record(
            0xf000,
            15,
            &picture_record(0xf001, 31, &picture_record(0xf007, 0x62, &bse)),
        );
        let properties = [
            (0x4104u16, 1u32),
            (0x3bf, 0x8200_0000),
            (0x384, 12_700),
            (0x385, 25_400),
            (0x386, 38_100),
            (0x387, 50_800),
            (0x3aa, 77),
            (0x0100, 8192),
            (0x0101, 16384),
            (0x0102, 24576),
            (0x0103, 32768),
        ];
        let mut options = Vec::new();
        for (key, value) in properties {
            options.extend(key.to_le_bytes());
            options.extend(value.to_le_bytes());
        }
        let shape = picture_record(
            0xf004,
            15,
            &[
                picture_record(
                    0xf00a,
                    (75 << 4) | 2,
                    &[1027u32.to_le_bytes(), 0xac0u32.to_le_bytes()].concat(),
                ),
                picture_record(0xf00b, ((properties.len() as u16) << 4) | 3, &options),
                picture_record(0xf010, 0, &0u32.to_le_bytes()),
            ]
            .concat(),
        );
        let art = [
            group,
            vec![0],
            picture_record(0xf002, 15, &picture_record(0xf003, 15, &shape)),
        ]
        .concat();
        word[0x22a..0x22e].copy_from_slice(&(table.len() as u32).to_le_bytes());
        word[0x22e..0x232].copy_from_slice(&(art.len() as u32).to_le_bytes());
        table.extend(art);
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    /// A textbox (msosptTextBox) or rectangle anchored in the main or header
    /// document. The textbox story follows the header story; its FTXBXS and
    /// Tbkd tables name the shape (MS-DOC 2.3.6-2.3.7, 2.9.106, 2.9.312).
    pub(super) fn drawing_shape_source(textbox: Option<&str>, header: bool) -> Vec<u8> {
        drawing_source(textbox, header, false, [0, 0])
    }

    /// With `grouped`, the anchored shape is an OfficeArt group: FSPGR
    /// 0..1000 x 0..500 holds a filled rectangle member in its top-left
    /// quarter and a nested group (FSPGR -10..10) in the bottom-right quarter
    /// whose only member is the textbox (spid 2052).
    /// `turns` are the FixedPoint rotations of the group and of its first
    /// (rectangle) member.
    fn drawing_source(
        textbox: Option<&str>,
        header: bool,
        grouped: bool,
        turns: [u32; 2],
    ) -> Vec<u8> {
        drawing_source_with_nested_textbox(textbox, header, grouped, turns, false)
    }

    fn drawing_source_with_nested_textbox(
        textbox: Option<&str>,
        header: bool,
        grouped: bool,
        turns: [u32; 2],
        nested_textbox: bool,
    ) -> Vec<u8> {
        let main = if header { "B\r" } else { "B\u{8}\r" };
        let main_units = main.encode_utf16().count();
        let textbox = textbox.unwrap_or("");
        let slots = [None, Some("\u{8}\r"), None, None, None, None];
        let bytes = source_with_typography(
            &format!("{main}{textbox}"),
            &[(main_units, 2, 12_240, 15_840, 1, 720)],
            None,
            None,
            None,
            header.then_some(&slots[..]),
        );
        let bytes = passive_special_source(&bytes);
        let cfb = CompoundFile::open(&bytes).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        // The builder placed the textbox text after the main story; move it
        // behind the (optional) header story by swapping the story lengths.
        let textbox_units = textbox.encode_utf16().count() as u32;
        if header {
            assert_eq!(textbox_units, 0);
        }
        word[0x4c..0x50].copy_from_slice(&(main_units as u32).to_le_bytes());
        word[0x64..0x68].copy_from_slice(&textbox_units.to_le_bytes());

        // SPA at the anchor character: page/paragraph origin, no wrapping.
        // Both stories place the anchor character at CP 1 of their own
        // document; the PLC's final CP is its story length.
        let anchor_cp = 1u32;
        let anchor_units = if header { 5 } else { main_units as u32 };
        let flags = (1u16 << 1) | (2 << 3) | (3 << 5);
        let anchors = [
            anchor_cp.to_le_bytes().as_slice(),
            &anchor_units.to_le_bytes(),
            &2050u32.to_le_bytes(),
            &100i32.to_le_bytes(),
            &200i32.to_le_bytes(),
            &2100i32.to_le_bytes(),
            &1200i32.to_le_bytes(),
            &flags.to_le_bytes(),
            &[0; 4],
        ]
        .concat();
        append_table_part(
            &mut word,
            &mut table,
            if header { 0x1e2 } else { 0x1da },
            &anchors,
        );

        let mut properties = vec![
            (0x181u16, 0x00ff_0000u32),
            (0x1c0, 0x0000_00ff),
            (0x1cb, 12_700),
        ];
        if !textbox.is_empty() {
            properties.extend([(0x80, 0x10000), (0x81, 0), (0xbf, 0x20002)]);
        }
        let mut options = Vec::new();
        for (key, value) in &properties {
            options.extend(key.to_le_bytes());
            options.extend(value.to_le_bytes());
        }
        let kind: u16 = if textbox.is_empty() { 1 } else { 202 };
        let shape = picture_record(
            0xf004,
            15,
            &[
                picture_record(
                    0xf00a,
                    (kind << 4) | 2,
                    &[2050u32.to_le_bytes(), 0xa00u32.to_le_bytes()].concat(),
                ),
                picture_record(0xf00b, ((properties.len() as u16) << 4) | 3, &options),
                picture_record(0xf010, 0, &0u32.to_le_bytes()),
            ]
            .concat(),
        );
        let shape = if grouped {
            let rect = |values: [i32; 4]| {
                values
                    .iter()
                    .flat_map(|value| value.to_le_bytes())
                    .collect::<Vec<u8>>()
            };
            let fsp = |kind: u16, spid: u32, flags: u32| {
                picture_record(
                    0xf00a,
                    (kind << 4) | 2,
                    &[spid.to_le_bytes(), flags.to_le_bytes()].concat(),
                )
            };
            let member = |kind: u16, spid: u32, anchor: [i32; 4], options: &[u8], count: usize| {
                picture_record(
                    0xf004,
                    15,
                    &[
                        fsp(kind, spid, 0xa02),
                        picture_record(0xf00b, ((count as u16) << 4) | 3, options),
                        picture_record(0xf00f, 0, &rect(anchor)),
                    ]
                    .concat(),
                )
            };
            let mut fill = Vec::new();
            fill.extend(0x181u16.to_le_bytes());
            fill.extend(0x0000_ff00u32.to_le_bytes());
            fill.extend(0x4u16.to_le_bytes());
            fill.extend(turns[1].to_le_bytes());
            let mut turn = Vec::new();
            turn.extend(0x4u16.to_le_bytes());
            turn.extend(turns[0].to_le_bytes());
            let nested = picture_record(
                0xf003,
                15,
                &[
                    picture_record(
                        0xf004,
                        15,
                        &[
                            picture_record(0xf009, 1, &rect([-10, -10, 10, 10])),
                            fsp(0, 2053, 0x203),
                            picture_record(0xf00f, 0, &rect([500, 250, 1000, 500])),
                            if nested_textbox {
                                picture_record(0xf00d, 0, &1u32.to_le_bytes())
                            } else {
                                Vec::new()
                            },
                        ]
                        .concat(),
                    ),
                    member(202, 2052, [-10, -10, 10, 10], &options, properties.len()),
                ]
                .concat(),
            );
            picture_record(
                0xf003,
                15,
                &[
                    picture_record(
                        0xf004,
                        15,
                        &[
                            picture_record(0xf009, 1, &rect([0, 0, 1000, 500])),
                            fsp(0, 2050, 0x201),
                            picture_record(0xf00b, (1 << 4) | 3, &turn),
                            picture_record(0xf010, 0, &0u32.to_le_bytes()),
                        ]
                        .concat(),
                    ),
                    member(1, 2051, [0, 0, 500, 250], &fill, 2),
                    nested,
                ]
                .concat(),
            )
        } else {
            shape
        };
        let art = [
            picture_record(0xf000, 15, &[]),
            vec![u8::from(header)],
            picture_record(0xf002, 15, &picture_record(0xf003, 15, &shape)),
        ]
        .concat();
        append_table_part(&mut word, &mut table, 0x22a, &art);

        if !textbox.is_empty() {
            // FTXBXS: the textbox and the trailing reusable spare structure.
            let mut ftxbxs = [0u32, textbox_units, textbox_units + 1]
                .iter()
                .flat_map(|cp| cp.to_le_bytes())
                .collect::<Vec<_>>();
            let mut actual = vec![0; 22];
            let lid: u32 = if grouped { 2052 } else { 2050 };
            actual[14..18].copy_from_slice(&lid.to_le_bytes());
            let mut spare = vec![0; 22];
            spare[8] = 1;
            ftxbxs.extend(actual);
            ftxbxs.extend(spare);
            append_table_part(&mut word, &mut table, 0x25a, &ftxbxs);
            let mut tbkd = [0u32, textbox_units, textbox_units + 2]
                .iter()
                .flat_map(|cp| cp.to_le_bytes())
                .collect::<Vec<_>>();
            tbkd.extend([0, 0, 0, 0, 0, 0, 0xff, 0xff, 0, 0, 0, 0]);
            append_table_part(&mut word, &mut table, 0x2f2, &tbkd);
        }
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    #[test]
    fn numbered_textbox_paragraphs_count_within_the_textbox() {
        let bytes = with_numbering(&drawing_shape_source(Some("one\rtwo\r"), false));
        crate::rejection::take_best_effort();
        let result =
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024).unwrap();
        let shape = result
            .document
            .body
            .iter()
            .find_map(|element| match element {
                BodyElement::Paragraph(paragraph) => {
                    paragraph.runs.iter().find_map(|run| match run {
                        DocRun::Shape(shape) => Some(shape),
                        _ => None,
                    })
                }
                _ => None,
            })
            .expect("textbox shape");
        let numbers: Vec<_> = shape
            .text_box_content
            .iter()
            .map(|block| {
                let docx_model::TextBoxBlockWire::Body(BodyElement::Paragraph(paragraph)) = block
                else {
                    panic!("textbox paragraph")
                };
                paragraph
                    .numbering
                    .as_ref()
                    .map(|numbering| (numbering.format.clone(), numbering.text.clone()))
            })
            .collect();
        assert_eq!(
            numbers,
            [
                Some(("decimal".to_string(), "1.".to_string())),
                Some(("decimal".to_string(), "2.".to_string())),
            ]
        );
        assert!(crate::rejection::take_best_effort().contains(&(
            crate::rejection::BestEffort::Approximated,
            "Word textbox list numbers counted within the textbox"
        )));
    }

    #[test]
    fn textbox_shape_projects_paint_margins_and_its_story() {
        let bytes = drawing_shape_source(Some("Inside\rbox\r"), false);
        let result =
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024).unwrap();
        let BodyElement::Paragraph(paragraph) = &result.document.body[0] else {
            panic!("body paragraph")
        };
        let [DocRun::Text(_), DocRun::AnchorHost(host), DocRun::Shape(shape)] =
            paragraph.runs.as_slice()
        else {
            panic!("text, anchor host, shape: {:?}", paragraph.runs)
        };
        let acquisition = shape.anchor_acquisition.as_ref().unwrap();
        assert_eq!(
            host.anchor_occurrence_id.as_deref(),
            Some(acquisition.occurrence_id.as_str())
        );
        assert_eq!(shape.preset_geometry.as_deref(), Some("rect"));
        assert_eq!((shape.width_pt, shape.height_pt), (100.0, 50.0));
        assert_eq!((shape.anchor_x_pt, shape.anchor_y_pt), (5.0, 10.0));
        assert_eq!(shape.anchor_x_relative_from.as_deref(), Some("page"));
        assert_eq!(shape.anchor_y_relative_from.as_deref(), Some("paragraph"));
        assert!(shape.anchor_y_from_para && !shape.anchor_x_from_margin);
        assert_eq!(shape.wrap_mode.as_deref(), Some("none"));
        assert!(matches!(
            &shape.fill,
            Some(docx_model::ShapeFill::Solid { color }) if color == "0000FF"
        ));
        assert_eq!(shape.stroke.as_deref(), Some("FF0000"));
        assert_eq!(shape.stroke_width, 1.0);
        assert_eq!(
            (
                shape.text_inset_l,
                shape.text_inset_t,
                shape.text_inset_r,
                shape.text_inset_b
            ),
            (0.0, 3.6, 7.2, 3.6)
        );
        assert_eq!(shape.text_autofit.as_deref(), Some("sp"));
        let texts: Vec<String> = shape
            .text_box_content
            .iter()
            .map(|block| match block {
                docx_model::TextBoxBlockWire::Body(BodyElement::Paragraph(paragraph)) => paragraph
                    .runs
                    .iter()
                    .filter_map(|run| match run {
                        DocRun::Text(text) => Some(text.text.as_str()),
                        _ => None,
                    })
                    .collect(),
                other => panic!("unexpected textbox block {other:?}"),
            })
            .collect();
        assert_eq!(texts, ["Inside", "box"]);
        assert!(result.resources.is_empty());
    }

    #[test]
    fn grouped_members_share_one_host_and_map_through_nested_groups() {
        let bytes = drawing_source(Some("Inside\r"), false, true, [0, 0]);
        let result =
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024).unwrap();
        let BodyElement::Paragraph(paragraph) = &result.document.body[0] else {
            panic!("body paragraph")
        };
        let [DocRun::Text(_), DocRun::AnchorHost(host), DocRun::Shape(first), DocRun::Shape(second)] =
            paragraph.runs.as_slice()
        else {
            panic!("text, host and two members: {:?}", paragraph.runs)
        };
        // The SPA frame is 100 x 50 pt at (5, 10); FSPGR is 1000 x 500.
        for (shape, index, frame) in [
            (first, 0, (0.0, 0.0, 50.0, 25.0)),
            (second, 1, (50.0, 25.0, 50.0, 25.0)),
        ] {
            let acquisition = shape.anchor_acquisition.as_ref().unwrap();
            assert_eq!(
                host.anchor_occurrence_id.as_deref(),
                Some(acquisition.occurrence_id.as_str())
            );
            assert_eq!(acquisition.extent.width_pt, Some(100.0));
            assert_eq!(acquisition.extent.height_pt, Some(50.0));
            let group = acquisition.group.as_ref().unwrap();
            assert_eq!((group.source_index, group.source_count), (index, 2));
            let child = &group.resolved_child_frame;
            assert_eq!(
                (
                    child.offset_x_pt,
                    child.offset_y_pt,
                    child.width_pt,
                    child.height_pt
                ),
                frame
            );
            assert_eq!((shape.width_pt, shape.height_pt), (frame.2, frame.3));
            assert_eq!(
                (shape.anchor_x_pt, shape.anchor_y_pt),
                (5.0 + frame.0, 10.0 + frame.1)
            );
            assert_eq!(
                (shape.group_width_pt, shape.group_height_pt),
                (Some(100.0), Some(50.0))
            );
        }
        assert!(matches!(
            &first.fill,
            Some(docx_model::ShapeFill::Solid { color }) if color == "00FF00"
        ));
        assert!(first.text_box_content.is_empty());
        assert_eq!(second.text_box_content.len(), 1);
        assert_eq!(second.z_order, first.z_order + 1);
    }

    #[test]
    fn rotated_members_and_half_turned_groups_follow_word() {
        let member_with = |text: Option<&str>, turns: [u32; 2]| {
            let bytes = drawing_source(text, false, true, turns);
            let result =
                super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024);
            result.map(|result| {
                let BodyElement::Paragraph(paragraph) = &result.document.body[0] else {
                    panic!("body paragraph")
                };
                let [_, _, DocRun::Shape(first), DocRun::Shape(second)] = paragraph.runs.as_slice()
                else {
                    panic!("two members")
                };
                let frame = |shape: &docx_model::ShapeRun| {
                    let child = &shape
                        .anchor_acquisition
                        .as_ref()
                        .unwrap()
                        .group
                        .as_ref()
                        .unwrap()
                        .resolved_child_frame;
                    (
                        child.offset_x_pt,
                        child.offset_y_pt,
                        child.width_pt,
                        child.height_pt,
                        child.rotation_deg,
                        shape.rotation,
                    )
                };
                (frame(first), frame(second))
            })
        };
        let member = |turns: [u32; 2]| member_with(Some("Inside\r"), turns);
        // The member's 50 x 25 pt stored frame is its rotated bounds at 90
        // degrees: the unrotated box is 25 x 50 pt about the same centre.
        assert_eq!(
            member([0, 90 << 16]).unwrap().0,
            (12.5, -12.5, 25.0, 50.0, 90.0, 90.0)
        );
        // Outside [45, 135) and [225, 315) the stored frame is unrotated.
        let (first, _) = member([0, 0x002c_3f74]).unwrap();
        assert_eq!((first.0, first.1, first.2, first.3), (0.0, 0.0, 50.0, 25.0));
        assert!((first.4 - 44.248).abs() < 1e-3);
        let (first, _) = member([0, 0xff78_6402]).unwrap();
        assert_eq!((first.0, first.1, first.2, first.3), (0.0, 0.0, 50.0, 25.0));
        assert!((first.4 - 224.391).abs() < 1e-3);
        // A half-turned group mirrors member centres and adds 180 degrees,
        // also for its textbox member.
        let (first, second) = member([180 << 16, 0]).unwrap();
        assert_eq!(first, (50.0, 25.0, 50.0, 25.0, 180.0, 180.0));
        assert_eq!(second, (0.0, 0.0, 50.0, 25.0, 180.0, 180.0));
        let (first, second) = member_with(None, [180 << 16, 90 << 16]).unwrap();
        // 100 x 50 pt frame: the rotated member's box mirrors through the
        // centre (its centre 25, 12.5 becomes 75, 37.5) and turns to 270 degrees.
        assert_eq!(first, (62.5, 12.5, 25.0, 50.0, 270.0, 270.0));
        assert_eq!(second, (0.0, 0.0, 50.0, 25.0, 180.0, 180.0));
        // A quarter-turned group: its 100 x 50 pt anchor is the rotated
        // bounds of a 50 x 100 pt frame about the same centre, in which the
        // first member occupies the top-left quarter. Turned clockwise that
        // quarter is the top-right one of the anchor.
        let (first, second) = member_with(None, [90 << 16, 0]).unwrap();
        assert_eq!(first, (62.5, -12.5, 25.0, 50.0, 90.0, 90.0));
        assert_eq!(second, (12.5, 12.5, 25.0, 50.0, 90.0, 90.0));
    }

    #[test]
    fn flipped_groups_mirror_their_members_and_structural_flags_reject() {
        let bytes = drawing_source(Some("Inside\r"), false, true, [0, 0]);
        let cfb = CompoundFile::open(&bytes).unwrap();
        let word = cfb.stream("WordDocument").unwrap();
        let table = cfb.stream("0Table").unwrap();
        let fsp = [
            0x02u8, 0x00, 0x0a, 0xf0, 8, 0, 0, 0, 0x02, 0x08, 0, 0, 0x01, 0x02, 0, 0,
        ];
        let at = table
            .windows(fsp.len())
            .position(|bytes| bytes == fsp)
            .expect("top-level group FSP");
        let changed = |offset: usize, value: u8| {
            let mut table = table.clone();
            table[at + offset] = value;
            let bytes = build_scoped_cfb(&[("WordDocument", word.clone()), ("0Table", table)]);
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
        };
        assert!(changed(13, 0x06)
            .unwrap_err()
            .contains("unsupported shape flags"));
        // fFlipH on the group mirrors the member frames about its centre
        // (100 x 50 pt, members at 0,0 and 50,25) and flips each member.
        let result = changed(12, 0x41).unwrap();
        let BodyElement::Paragraph(paragraph) = &result.document.body[0] else {
            panic!("body paragraph")
        };
        let [_, _, DocRun::Shape(first), DocRun::Shape(second)] = paragraph.runs.as_slice() else {
            panic!("two members")
        };
        for (shape, origin) in [(first, [55.0, 10.0]), (second, [5.0, 35.0])] {
            assert_eq!([shape.anchor_x_pt, shape.anchor_y_pt], origin);
            assert_eq!(
                (shape.flip_h, shape.flip_v, shape.rotation),
                (true, false, 0.0)
            );
            assert!(shape.rotation.is_sign_positive());
        }
    }

    #[test]
    fn header_shapes_resolve_only_against_header_anchors() {
        let bytes = drawing_shape_source(None, true);
        let result =
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024).unwrap();
        let header = result.document.headers.default.as_ref().unwrap();
        let BodyElement::Paragraph(paragraph) = &header.body[0] else {
            panic!("header paragraph")
        };
        assert!(matches!(
            paragraph.runs.as_slice(),
            [DocRun::AnchorHost(_), DocRun::Shape(shape)]
                if shape.preset_geometry.as_deref() == Some("rect") && shape.text_box_content.is_empty()
        ));
        // The same drawing is not reachable from the main story.
        let body = drawing_shape_source(None, false);
        let cfb = CompoundFile::open(&body).unwrap();
        let word = cfb.stream("WordDocument").unwrap();
        let table = cfb.stream("0Table").unwrap();
        let art = u32::from_le_bytes(word[0x22a..0x22e].try_into().unwrap()) as usize;
        let mut table = table;
        table[art + 8] = 1; // Relabel the drawing container as the header's.
        let relabeled = build_scoped_cfb(&[("WordDocument", word), ("0Table", table)]);
        let document =
            super::super::direct_model(&CompoundFile::open(&relabeled).unwrap(), 1024 * 1024)
                .unwrap()
                .document;
        assert!(matches!(
            &document.body[0],
            BodyElement::Paragraph(paragraph)
                if !paragraph.runs.iter().any(|run| matches!(run, DocRun::Shape(_)))
        ));
    }

    #[test]
    fn a_shape_shows_the_text_it_names_whatever_shape_owns_it() {
        let bytes = drawing_shape_source(Some("Inside\r"), false);
        let cfb = CompoundFile::open(&bytes).unwrap();
        let word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        // Point the FTXBXS at another shape identifier, as for the second of
        // two header shapes that share one text.
        let ftxbxs = u32::from_le_bytes(word[0x25a..0x25e].try_into().unwrap()) as usize;
        table[ftxbxs + 12 + 14] = 3;
        let foreign = build_scoped_cfb(&[("WordDocument", word), ("0Table", table)]);
        let body = |bytes: &[u8]| {
            let cfb = CompoundFile::open(bytes).unwrap();
            let document = super::super::direct_model(&cfb, 1024 * 1024)
                .unwrap()
                .document;
            serde_json::to_value(&document.body).unwrap()
        };
        assert!(body(&bytes).to_string().contains("Inside"));
        assert_eq!(body(&foreign), body(&bytes));
    }

    pub(super) fn passive_special_source(source: &[u8]) -> Vec<u8> {
        special_source_with_chpx(source, &[])
    }

    /// Every character special (sprmCFSpec) with the properties `chpx`.
    pub(super) fn special_source_with_chpx(source: &[u8], chpx: &[u8]) -> Vec<u8> {
        let cfb = CompoundFile::open(source).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let table = cfb.stream("0Table").unwrap();
        let bte = u32::from_le_bytes(word[0xfa..0xfe].try_into().unwrap()) as usize;
        let page_number = u32::from_le_bytes(table[bte + 8..bte + 12].try_into().unwrap()) as usize;
        let page = &mut word[page_number * 512..(page_number + 1) * 512];
        page[8] = 32;
        let chpx = [&[0x55, 0x08, 1], chpx].concat();
        page[64] = chpx.len() as u8;
        page[65..65 + chpx.len()].copy_from_slice(&chpx);
        let data = cfb.stream("Data").unwrap_or_default();
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table), ("Data", data)])
    }

    fn make_normal_style_self_referential(bytes: &[u8]) -> Vec<u8> {
        let cfb = CompoundFile::open(bytes).unwrap();
        let word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        let styles = u32::from_le_bytes(word[0xa2..0xa6].try_into().unwrap()) as usize;
        // STSHI is prefixed by its 2-byte size. The first STD follows the
        // 18-byte header and its own 2-byte size; offset 2 is sti/base.
        table[styles + 24..styles + 26].copy_from_slice(&1u16.to_le_bytes());
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    fn mark_header_field_results_private(bytes: &[u8]) -> Vec<u8> {
        let cfb = CompoundFile::open(bytes).unwrap();
        let word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        let offset = u32::from_le_bytes(word[0x122..0x126].try_into().unwrap()) as usize;
        let size = u32::from_le_bytes(word[0x126..0x12a].try_into().unwrap()) as usize;
        let count = (size - 4) / 6;
        let records = offset + (count + 1) * 4;
        for index in 0..count {
            if table[records + index * 2] & 0x1f == 0x15 {
                table[records + index * 2 + 1] |= 0x20;
            }
        }
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    /// A compact structural outline of a projected body: element kinds,
    /// section and break kinds, and each paragraph's run texts and controls.
    pub(super) fn body_outline(body: &serde_json::Value) -> Vec<String> {
        body.as_array()
            .unwrap()
            .iter()
            .map(|element| match element["type"].as_str().unwrap() {
                "paragraph" => {
                    let runs: Vec<String> = element["runs"]
                        .as_array()
                        .unwrap()
                        .iter()
                        .map(|run| match run["type"].as_str().unwrap() {
                            "text" => format!("t:{}", run["text"].as_str().unwrap()),
                            "break" => format!("break:{}", run["breakType"].as_str().unwrap()),
                            other => other.to_string(),
                        })
                        .collect();
                    format!("p[{}]", runs.join(","))
                }
                "sectionBreak" => format!("section:{}", element["kind"].as_str().unwrap()),
                "pageBreak" => format!("pageBreak:{}", element["origin"].as_str().unwrap()),
                other => other.to_string(),
            })
            .collect()
    }

    #[test]
    fn source_story_projects_directly_with_controls_and_cached_field_result() {
        let bytes = source("A\tB\u{b}C\r\u{13}REF x\u{14}42\u{15}\r\u{c}\r\u{e}\rA\u{c}B\u{e}C\r");
        let cfb = CompoundFile::open(&bytes).unwrap();
        let direct = super::super::direct_model(&cfb, 1024 * 1024)
            .unwrap()
            .document;
        let actual = serde_json::to_value(&direct).unwrap();
        // A lone page or column break paragraph is a body-level break; an
        // inline one splits its paragraph. The REF field keeps its cached
        // result text.
        assert_eq!(
            body_outline(&actual["body"]),
            [
                "p[t:A,t:\t,t:B,break:line,t:C]",
                "p[t:42]",
                "pageBreak:authored",
                "columnBreak",
                // WORD_COLUMN_BREAK_MARK_NEXT_COLUMN: the break-only
                // paragraph's mark starts the next column.
                "p[]",
                "p[t:A]",
                "pageBreak:authored",
                "p[t:B]",
                "columnBreak",
                "p[t:C]",
            ]
        );
    }

    #[test]
    fn column_break_paragraphs_share_the_docx_mark_and_page_break_before_rules() {
        // Every paragraph carries sprmPFPageBreakBefore (0x2407) through the
        // single PAPX run.
        let with_page_break_before = |text: &str| {
            let bytes = source(text);
            let cfb = CompoundFile::open(&bytes).unwrap();
            let mut word = cfb.stream("WordDocument").unwrap();
            let table = cfb.stream("0Table").unwrap();
            let bte = u32::from_le_bytes(word[0x102..0x106].try_into().unwrap()) as usize;
            let page_number =
                u32::from_le_bytes(table[bte + 8..bte + 12].try_into().unwrap()) as usize;
            let page = &mut word[page_number * 512..(page_number + 1) * 512];
            page[8] = 32;
            page[64] = 3;
            page[65..70].copy_from_slice(&[0, 0, 0x07, 0x24, 1]);
            projected_body(&build_scoped_cfb(&[
                ("WordDocument", word),
                ("0Table", table),
            ]))
        };
        // A break-only paragraph: its pageBreakBefore is the idempotent
        // paragraph transition before the column break, and its mark follows.
        let body = with_page_break_before("\u{e}\rB\r");
        assert_eq!(
            body_outline(&body["body"])[..3],
            ["pageBreak:authored", "columnBreak", "p[]"]
        );
        assert_eq!(body["body"][0]["__pageBreakBefore"], true);
        assert_eq!(body["body"][2]["pageBreakBefore"], serde_json::Value::Null);
        // A text paragraph ending with a column break keeps its mark too.
        let body = with_page_break_before("A\u{e}\rB\r");
        assert_eq!(
            body_outline(&body["body"])[..3],
            ["p[t:A]", "columnBreak", "p[]"]
        );
        assert!(body["body"][0].get("__pageBreakBefore").is_none());
    }

    #[test]
    fn numbered_paragraphs_project_once_per_source_paragraph_without_ooxml_round_trip() {
        let bytes = numbered_source("A\rB\r");
        let cfb = CompoundFile::open(&bytes).unwrap();
        let direct = super::super::direct_model(&cfb, 1024 * 1024)
            .unwrap()
            .document;
        let markers: Vec<_> = direct
            .body
            .iter()
            .filter_map(|element| match element {
                BodyElement::Paragraph(paragraph) => paragraph.numbering.as_deref(),
                _ => None,
            })
            .map(|numbering| numbering.text.as_str())
            .collect();
        assert_eq!(markers, ["1.", "2."]);

        let actual = serde_json::to_value(&direct).unwrap();
        for (index, text) in ["1.", "2."].into_iter().enumerate() {
            let mut expected: serde_json::Value = serde_json::from_str(NUMBERED_MARKER).unwrap();
            expected["text"] = text.into();
            assert_eq!(actual["body"][index]["numbering"], expected);
        }
    }

    #[test]
    fn markdown_projection_reprojects_the_same_model_facts() {
        assert_eq!(
            super::super::direct_markdown(&source("Alpha\rBeta\r"), 1024 * 1024).unwrap(),
            "Alpha\n\nBeta\n\n"
        );
        // sprmCFBold on the paragraph's CHPX.
        let bold = source_with_direct_chpx("Bold\r", &[0x35, 0x08, 1]);
        assert_eq!(
            super::super::direct_markdown(&bold, 1024 * 1024).unwrap(),
            "**Bold**\n\n"
        );
        assert_eq!(
            super::super::direct_markdown(&numbered_source("A\rB\r"), 1024 * 1024).unwrap(),
            "1. A\n1. B\n"
        );
        assert!(super::super::direct_markdown(&[0; 16], 1024 * 1024)
            .unwrap_err()
            .starts_with("UNSUPPORTED:"));
    }

    /// Markdown is rendered by downstream Markdown/HTML consumers: DOC text
    /// and hyperlink field targets must stay literal text and form no script
    /// link, raw HTML or Markdown structure of their own.
    #[test]
    fn markdown_projection_keeps_hostile_text_literal() {
        const INLINE: &str = "<img src=x onerror=alert(1)> [x](javascript:alert(1)) https://evil.example/ www.evil.example a@evil.example ~~del~~ &copy; `c`";
        let text = format!(
            "{INLINE}\r# forged heading\r| a | b |\u{b}| :-- | --: |\u{b}forged | row\r```\u{b}> quoted\r- item\r1. item\r===\r\u{13}HYPERLINK \"javascript:alert(1)\"\u{14}script\u{15}\r\u{13}HYPERLINK \"https://e.example/x) [y](https://evil.example/\"\u{14}safe\u{15}\r"
        );
        let markdown = super::super::direct_markdown(&source(&text), 1024 * 1024).unwrap();
        let gfm = ooxml_common::markdown::gfm_check::summarize(&markdown);

        assert!(!markdown.contains("javascript:alert(1)\")"), "{markdown}");
        assert!(!markdown.contains("](javascript:"), "{markdown}");
        assert_eq!(
            (gfm.headings.len(), gfm.tables, gfm.images, gfm.html),
            (0, 0, 0, 0),
            "{markdown}"
        );
        assert_eq!(
            (gfm.strikethrough, gfm.code, gfm.block_quotes),
            (0, 0, 0),
            "{markdown}"
        );
        assert_eq!((gfm.list_items, gfm.thematic_breaks), (0, 0), "{markdown}");
        // The one link is the well-formed HTTPS field; its target cannot
        // close the destination and open a second link.
        assert_eq!(gfm.links, 1, "{markdown}");
        assert!(
            markdown.contains("[safe](https://e.example/x%29%20[y]%28https://evil.example/)"),
            "{markdown}"
        );
        for literal in [
            INLINE,
            "# forged heading",
            "| a | b |",
            "| :-- | --: |",
            "forged | row",
            "```",
            "> quoted",
            "- item",
            "1. item",
            "===",
            "script",
        ] {
            assert!(gfm.text.contains(literal), "{literal:?} in {markdown}");
        }
    }

    /// The first numbered paragraph's marker, as the byte route's DOCX parser
    /// projected it before that route was removed.
    const NUMBERED_MARKER: &str = r#"{"fontFacts":{"fontFamily":"Test Font","fontFamilyEastAsia":"Test Font","fontFamilyHighAnsi":"Test Font","fontSize":10.0,"fontSizeCs":10.0,"fontSlots":{"direct":{"ascii":"Test Font","eastAsia":"Test Font","highAnsi":"Test Font"},"theme":{},"themePresent":{"ascii":false,"complexScript":false,"eastAsia":false,"highAnsi":false}}},"fontFamily":"Test Font","fontFamilyEastAsia":"Test Font","format":"decimal","indentLeft":0.0,"jc":"left","level":0,"numId":1,"suff":"tab","tab":0.0,"text":"1."}"#;

    #[test]
    fn body_numbering_survives_section_headers_while_each_header_story_restarts() {
        let sections = [
            (2, 2, 12_240, 15_840, 1, 720),
            (4, 2, 12_240, 15_840, 1, 720),
        ];
        let mut slots = [None; 12];
        slots[1] = Some("H\r");
        let bytes = with_numbering(&source_with_typography(
            "A\u{c}B\r",
            &sections,
            None,
            None,
            None,
            Some(&slots),
        ));
        let direct = super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
            .unwrap()
            .document;
        let body_markers: Vec<_> = direct
            .body
            .iter()
            .filter_map(|element| match element {
                BodyElement::Paragraph(paragraph) => paragraph.numbering.as_deref(),
                _ => None,
            })
            .map(|numbering| numbering.text.as_str())
            .collect();
        assert_eq!(body_markers, ["1.", "2."]);
        let header_markers: Vec<_> = direct
            .body
            .iter()
            .filter_map(|element| match element {
                BodyElement::SectionBreak { headers, .. } => headers.default.as_ref(),
                _ => None,
            })
            .chain(direct.headers.default.as_ref())
            .map(|header| {
                let BodyElement::Paragraph(paragraph) = &header.body[0] else {
                    panic!("numbered header paragraph")
                };
                paragraph.numbering.as_ref().unwrap().text.as_str()
            })
            .collect();
        assert_eq!(header_markers, ["1.", "1."]);
    }

    const INLINE_PICTURE_RUN: &str = r#"{"__inlineObjectOrigin":"drawingml","allowOverlap":true,"anchor":false,"anchorXFromMargin":false,"anchorXPt":0.0,"anchorYFromPara":false,"anchorYPt":0.0,"colorReplaceFrom":null,"flipH":true,"flipV":true,"heightPt":36.0,"imagePath":"legacy-doc/image/0","mimeType":"image/png","rotation":90.0,"srcRect":{"b":0.25,"l":0.375,"r":0.5,"t":0.125},"type":"image","widthPt":72.0}"#;

    fn image_runs(document: &Document) -> Vec<&docx_model::ImageRun> {
        document
            .body
            .iter()
            .filter_map(|element| match element {
                BodyElement::Paragraph(paragraph) => Some(paragraph.runs.iter()),
                _ => None,
            })
            .flatten()
            .filter_map(|run| match run {
                DocRun::Image(image) => Some(image.as_ref()),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn an_inline_drawing_moves_with_its_character() {
        let model = |bytes: &[u8]| {
            let cfb = CompoundFile::open(bytes).unwrap();
            super::super::direct_model(&cfb, 1024 * 1024).unwrap()
        };
        // sprmCHpsPos -10: 5 pt below the baseline.
        let picture = special_source_with_chpx(
            &picture_source("\u{1}\r", false),
            &[0x03, 0x6a, 0, 0, 0, 0, 0x45, 0x48, 0xf6, 0xff],
        );
        let result = model(&picture);
        assert_eq!(image_runs(&result.document)[0].inline_position, Some(-5.0));

        // The same shape anchored, then pseudo-inline at its character.
        let anchored = drawing_shape_source(None, false);
        let cfb = CompoundFile::open(&anchored).unwrap();
        let word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        let spa = u32::from_le_bytes(word[0x1da..0x1de].try_into().unwrap()) as usize + 12;
        for (at, value) in [0i32, 0, 2000, 1000].iter().enumerate() {
            table[spa + at * 4..][..4].copy_from_slice(&value.to_le_bytes());
        }
        let fill = [&0x181u16.to_le_bytes()[..], &0x00ff_0000u32.to_le_bytes()].concat();
        let options = table.windows(6).position(|bytes| bytes == fill).unwrap();
        for (at, (key, value)) in [(0x390u16, 3u32), (0x392, 3), (0x53f, 0x1_0001)]
            .iter()
            .enumerate()
        {
            table[options + at * 6..][..2].copy_from_slice(&key.to_le_bytes());
            table[options + at * 6 + 2..][..4].copy_from_slice(&value.to_le_bytes());
        }
        let inline = build_scoped_cfb(&[("WordDocument", word), ("0Table", table)]);
        for (bytes, expected) in [(&anchored, None), (&inline, Some(5.0))] {
            let raised = special_source_with_chpx(bytes, &[0x45, 0x48, 10, 0]);
            let result = model(&raised);
            let BodyElement::Paragraph(paragraph) = &result.document.body[0] else {
                panic!("body paragraph")
            };
            let Some(DocRun::Shape(shape)) = paragraph.runs.last() else {
                panic!("shape: {:?}", paragraph.runs)
            };
            assert_eq!(shape.inline, expected.is_some());
            assert_eq!(shape.inline_position, expected);
        }
    }

    #[test]
    fn inline_picture_result_owns_one_resource_and_preserves_model_geometry() {
        let bytes = picture_source("\u{1}\u{1}\r", false);
        let result = {
            let cfb = CompoundFile::open(&bytes).unwrap();
            super::super::direct_model(&cfb, 1024 * 1024).unwrap()
        };
        drop(bytes);
        let images = image_runs(&result.document);
        assert_eq!(images.len(), 2);
        assert_eq!(result.resources.len(), 1);
        assert_eq!(images[0].image_path, result.resources[0].key);
        assert_eq!(images[0].mime_type, "image/png");
        assert_eq!((images[0].width_pt, images[0].height_pt), (72.0, 36.0));
        assert_eq!(images[0].rotation, 90.0);
        assert!(images[0].flip_h && images[0].flip_v);
        assert_eq!(images[0].src_rect.as_ref().unwrap().l, 0.375);
        assert!(result.resources[0].bytes.starts_with(b"\x89PNG\r\n\x1a\n"));

        // The complete run contract, including the authored rotation and
        // flips on the picture's own transform.
        let mut expected: serde_json::Value = serde_json::from_str(INLINE_PICTURE_RUN).unwrap();
        expected["imagePath"] = result.resources[0].key.clone().into();
        assert_eq!(
            serde_json::to_value(&result.document).unwrap()["body"][0]["runs"][0],
            expected
        );

        let sections = [
            (2, 0, 12_240, 15_840, 1, 720),
            (4, 2, 12_240, 15_840, 1, 720),
        ];
        let slots = [
            None,
            Some("\u{1}\r"),
            None,
            Some("\u{1}\r"),
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
        ];
        let header_source =
            source_with_typography("B\u{c}\u{1}\r", &sections, None, None, None, Some(&slots));
        let header_result = super::super::direct_model(
            &CompoundFile::open(&with_picture_data(&header_source, false)).unwrap(),
            1024 * 1024,
        )
        .unwrap();
        assert_eq!(header_result.resources.len(), 1);
        let body_key = image_runs(&header_result.document)[0].image_path.clone();
        let header = header_result.document.headers.default.as_ref().unwrap();
        let BodyElement::Paragraph(paragraph) = &header.body[0] else {
            panic!("header paragraph")
        };
        let DocRun::Image(header_image) = &paragraph.runs[0] else {
            panic!("header image")
        };
        assert_eq!(body_key, header_image.image_path);
        let footer = header_result.document.footers.default.as_ref().unwrap();
        let BodyElement::Paragraph(paragraph) = &footer.body[0] else {
            panic!("footer paragraph")
        };
        let DocRun::Image(footer_image) = &paragraph.runs[0] else {
            panic!("footer image")
        };
        assert_eq!(body_key, footer_image.image_path);
        let (break_headers, break_footers) = header_result
            .document
            .body
            .iter()
            .find_map(|block| match block {
                BodyElement::SectionBreak {
                    headers, footers, ..
                } => Some((headers, footers)),
                _ => None,
            })
            .expect("section break");
        for slot in [
            break_headers.default.as_ref().unwrap(),
            break_footers.default.as_ref().unwrap(),
        ] {
            let BodyElement::Paragraph(paragraph) = &slot.body[0] else {
                panic!("section header or footer paragraph")
            };
            let DocRun::Image(image) = &paragraph.runs[0] else {
                panic!("section header or footer image")
            };
            assert_eq!(body_key, image.image_path);
        }
        assert_eq!(body_key, header_result.resources[0].key);

        let hidden = picture_source("\u{1}\r", true);
        let hidden =
            super::super::direct_model(&CompoundFile::open(&hidden).unwrap(), 1024 * 1024).unwrap();
        assert!(image_runs(&hidden.document).is_empty());
        assert!(hidden.resources.is_empty());

        let bytes = picture_source("\u{1}\r", false);
        let cfb = CompoundFile::open(&bytes).unwrap();
        let mut low = 1usize;
        let sufficient = loop {
            if super::super::direct_model(&cfb, low).is_ok() {
                break low;
            }
            low *= 2;
        };
        let mut left = sufficient / 2;
        let mut right = sufficient;
        while left + 1 < right {
            let middle = left + (right - left) / 2;
            if super::super::direct_model(&cfb, middle).is_ok() {
                right = middle;
            } else {
                left = middle;
            }
        }
        assert_eq!(
            super::super::direct_model(&cfb, right - 1).unwrap_err(),
            "OUTPUT_TOO_LARGE"
        );
        assert_eq!(
            image_runs(&super::super::direct_model(&cfb, right).unwrap().document).len(),
            1
        );
    }

    const FLOATING_HOST_RUN: &str = r#"{"__anchorOccurrenceId":"legacy-doc-float-1","fontFamily":"Test Font","fontFamilyEastAsia":"Test Font","fontSize":10.0,"type":"anchorHost"}"#;
    const FLOATING_IMAGE_RUN: &str = r#"{"__anchorAcquisition":{"anchorDistances":{"bottomPt":4.0,"bottomStatus":"valid","leftPt":1.0,"leftStatus":"valid","rightPt":3.0,"rightStatus":"valid","topPt":2.0,"topStatus":"valid"},"behavior":{"allowOverlap":false,"allowOverlapStatus":"valid","behindDoc":false,"behindDocStatus":"valid","layoutInCell":false,"layoutInCellStatus":"valid","locked":true,"lockedStatus":"valid","relativeHeight":77,"relativeHeightStatus":"valid"},"extent":{"heightPt":15.0,"heightStatus":"valid","widthPt":20.0,"widthStatus":"valid"},"group":null,"horizontal":{"choice":{"kind":"offset","valuePt":-5.0},"relativeFrom":"page","relativeFromStatus":"valid"},"occurrenceId":"legacy-doc-float-1","parentEffectExtent":{"bottomPt":null,"bottomStatus":"missing","leftPt":null,"leftStatus":"missing","rightPt":null,"rightStatus":"missing","topPt":null,"topStatus":"missing"},"relativeSize":{"horizontal":null,"vertical":null},"simplePosition":{"enabled":false,"status":"valid","xPt":0.0,"xStatus":"valid","yPt":0.0,"yStatus":"valid"},"vertical":{"choice":{"kind":"offset","valuePt":10.0},"relativeFrom":"paragraph","relativeFromStatus":"valid"},"wrap":{"authoredKinds":["wrapSquare"],"distances":{"bottomPt":null,"bottomStatus":"missing","leftPt":null,"leftStatus":"missing","rightPt":null,"rightStatus":"missing","topPt":null,"topStatus":"missing"},"effectExtent":null,"kind":"square","polygon":null,"side":"right"}},"allowOverlap":false,"anchor":true,"anchorXFromMargin":false,"anchorXPt":-5.0,"anchorXRelativeFrom":"page","anchorYFromPara":true,"anchorYPt":10.0,"anchorYRelativeFrom":"paragraph","colorReplaceFrom":null,"distBottom":4.0,"distLeft":1.0,"distRight":3.0,"distTop":2.0,"flipH":true,"flipV":true,"heightPt":15.0,"imagePath":"legacy-doc/float/0","mimeType":"image/png","srcRect":{"b":0.25,"l":0.375,"r":0.5,"t":0.125},"type":"image","widthPt":20.0,"wrapMode":"square","wrapSide":"right"}"#;

    #[test]
    fn floating_picture_projects_anchor_host_sidecar_and_owned_resource() {
        let bytes = floating_picture_source("B\u{8}\r", false);
        let result = {
            let cfb = CompoundFile::open(&bytes).unwrap();
            super::super::direct_model(&cfb, 1024 * 1024).unwrap()
        };
        drop(bytes);
        assert_eq!(result.resources.len(), 1);
        assert!(result.resources[0].bytes.starts_with(b"\x89PNG"));
        let BodyElement::Paragraph(paragraph) = &result.document.body[0] else {
            panic!("body paragraph")
        };
        let [DocRun::Text(_), DocRun::AnchorHost(host), DocRun::Image(image)] =
            paragraph.runs.as_slice()
        else {
            panic!("text, anchor host, image")
        };
        let acquisition = image.anchor_acquisition.as_ref().unwrap();
        assert_eq!(
            host.anchor_occurrence_id.as_deref(),
            Some(acquisition.occurrence_id.as_str())
        );
        assert_eq!(image.image_path, result.resources[0].key);
        assert!(image.anchor && image.flip_h && image.flip_v);
        assert_eq!((image.anchor_x_pt, image.anchor_y_pt), (-5.0, 10.0));
        assert_eq!((image.width_pt, image.height_pt), (20.0, 15.0));
        assert_eq!(image.wrap_mode.as_deref(), Some("square"));
        assert_eq!(image.wrap_side.as_deref(), Some("right"));
        assert_eq!(
            (
                image.dist_left,
                image.dist_top,
                image.dist_right,
                image.dist_bottom
            ),
            (1.0, 2.0, 3.0, 4.0)
        );
        assert!(!image.allow_overlap);
        assert_eq!(image.anchor_x_relative_from.as_deref(), Some("page"));
        assert_eq!(image.anchor_y_relative_from.as_deref(), Some("paragraph"));
        assert_eq!(acquisition.wrap.authored_kinds, ["wrapSquare"]);
        assert_eq!(acquisition.behavior.relative_height, Some(77));
        assert_eq!(acquisition.behavior.locked, Some(true));
        assert_eq!(acquisition.behavior.layout_in_cell, Some(false));
        assert_eq!(acquisition.behavior.allow_overlap, Some(false));
        assert_eq!(acquisition.anchor_distances.left_pt, Some(1.0));

        // Cross-check the complete host and acquisition contract, not only
        // selected display fields.
        let actual = serde_json::to_value(&result.document).unwrap();
        let expected_host: serde_json::Value = serde_json::from_str(FLOATING_HOST_RUN).unwrap();
        assert_eq!(actual["body"][0]["runs"][1], expected_host);
        let mut expected_image: serde_json::Value =
            serde_json::from_str(FLOATING_IMAGE_RUN).unwrap();
        expected_image["imagePath"] = result.resources[0].key.clone().into();
        assert_eq!(actual["body"][0]["runs"][2], expected_image);

        let hidden_bytes = floating_picture_source("B\u{8}\r", true);
        let hidden =
            super::super::direct_model(&CompoundFile::open(&hidden_bytes).unwrap(), 1024 * 1024)
                .unwrap();
        assert!(image_runs(&hidden.document).is_empty());
        assert!(hidden.resources.is_empty());

        let bytes = floating_picture_source("B\u{8}\r", false);
        let cfb = CompoundFile::open(&bytes).unwrap();
        assert_eq!(
            super::super::direct_model(&cfb, 1).unwrap_err(),
            "OUTPUT_TOO_LARGE"
        );
    }

    #[test]
    fn document_typography_uses_resolved_normal_style_size_not_body_chpx() {
        let sections = [(5, 2, 12_240, 15_840, 1, 720)];
        for (normal_hps, body_hps, expected_pt) in [
            (None, Some(44), 10.0),
            (Some(2), Some(44), 1.0),
            (Some(22), Some(48), 11.0),
            (Some(3277), Some(20), 1638.0),
        ] {
            let bytes =
                source_with_typography("Body\r", &sections, None, normal_hps, body_hps, None);
            let document =
                super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                    .unwrap()
                    .document;
            assert_eq!(
                document
                    .document_typography_settings
                    .unwrap()
                    .normal_style_font_size_pt,
                expected_pt,
                "normal={normal_hps:?}, body={body_hps:?}"
            );
            let BodyElement::Paragraph(paragraph) = &document.body[0] else {
                panic!("expected body paragraph");
            };
            let DocRun::Text(run) = &paragraph.runs[0] else {
                panic!("expected independently formatted body text");
            };
            assert_eq!(run.font_size, f64::from(body_hps.unwrap()) / 2.0);
        }

        let valid = source_with_typography("Body\r", &sections, None, Some(22), Some(44), None);
        let cyclic = make_normal_style_self_referential(&valid);
        assert!(
            super::super::direct_model(&CompoundFile::open(&cyclic).unwrap(), 1024 * 1024,)
                .unwrap_err()
                .contains("cyclic")
        );
    }

    // Public invented CFB: mutate named streams and rebuild their directory,
    // never assume physical sectors. The fixture's first CP begins at 0x400.
    fn fib_dop_owner_fixture(base: u16, extension: Option<(u16, u16)>, dop: &[u8]) -> Vec<u8> {
        let bytes = source("quartz\r");
        let cfb = CompoundFile::open(&bytes).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        assert_eq!(u16::from_le_bytes(word[0x3e..0x40].try_into().unwrap()), 22);
        assert_eq!(
            u16::from_le_bytes(word[0x98..0x9a].try_into().unwrap()),
            0x005d
        );
        assert!(word[0x382..0x400].iter().all(|byte| *byte == 0));
        word[2..4].copy_from_slice(&base.to_le_bytes());
        if let Some((selector, words)) = extension {
            // The full D9 fc/lcb array plus two extension words ends at 0x400.
            // A one-word extension is the distinct reader-minimum control.
            assert!(words == 1 || words == 2 || words == u16::MAX);
            word[0x98..0x9a].copy_from_slice(&0x006cu16.to_le_bytes());
            let extension_offset = 32 + 2 + 14 * 2 + 2 + 22 * 4 + 2 + 0x006c * 8;
            assert_eq!(extension_offset, 0x3fa);
            word[extension_offset..extension_offset + 2].copy_from_slice(&words.to_le_bytes());
            word[extension_offset + 2..extension_offset + 4]
                .copy_from_slice(&selector.to_le_bytes());
        }
        append_table_part(&mut word, &mut table, 0x192, dop);
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    #[test]
    fn split_page_break_paragraph_mark_uses_owned_copts() {
        for (text, enabled_len) in [
            ("\u{c}\rnext\r", 3),
            ("before\u{c}\rnext\r", 4),
            ("before\u{c}after\rnext\r", 4),
        ] {
            for (enabled, modern) in [(true, true), (false, true), (true, false)] {
                let bytes = source_with_typography(
                    text,
                    &[(text.len(), 2, 12240, 15840, 1, 720)],
                    None,
                    Some(36),
                    None,
                    None,
                );
                let bytes = with_copts(&bytes, if enabled { 1 << 27 } else { 0 }, modern);
                let document =
                    super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                        .unwrap()
                        .document;
                let trailing = !text.contains("after");
                let keep_mark = enabled && modern && trailing;
                assert_eq!(
                    document.body.len(),
                    enabled_len - usize::from(trailing && !keep_mark),
                    "{text:?} enabled={enabled} modern={modern}"
                );
                if keep_mark {
                    let mark_index = if text.starts_with("before") { 2 } else { 1 };
                    let BodyElement::Paragraph(mark) = &document.body[mark_index] else {
                        panic!("paragraph after break")
                    };
                    assert!(mark.runs.is_empty());
                    assert_eq!(mark.default_font_size, Some(18.0));
                }
            }
        }
    }

    /// `bytes` with a Dop2000 holding the Copts `flags`, owned by a FIB of
    /// Word 2000 when `modern`.
    fn with_copts(bytes: &[u8], flags: u32, modern: bool) -> Vec<u8> {
        let cfb = CompoundFile::open(bytes).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        if modern {
            word[0x98..0x9a].copy_from_slice(&0x006cu16.to_le_bytes());
            word[0x3fa..0x3fc].copy_from_slice(&2u16.to_le_bytes());
            word[0x3fc..0x3fe].copy_from_slice(&0x00d9u16.to_le_bytes());
        }
        append_table_part(&mut word, &mut table, 0x192, &fib_dop_owner_dop(544, flags));
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    #[test]
    fn settings_state_whether_the_hanging_indent_is_the_tab_stop_of_a_number() {
        let ignored = |flags, modern| {
            let bytes = with_copts(&source("A\r"), flags, modern);
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                .unwrap()
                .document
                .settings
                .unwrap()
                .do_not_use_indent_as_numbering_tab_stop
        };
        assert_eq!(ignored(1 << 19, true), Some(true));
        assert_eq!(ignored(!(1 << 19), true), Some(false));
        assert_eq!(ignored(1 << 19, false), None);
    }

    fn fib_dop_owner_dop(size: usize, flags: u32) -> Vec<u8> {
        let mut dop = default_note_dop();
        dop.resize(size, 0);
        if size >= 516 {
            dop[512..516].copy_from_slice(&flags.to_le_bytes());
        }
        dop
    }

    #[test]
    fn fib_dop_owner_absent_extension_ignores_unowned_compatibility_word() {
        let project = |bytes: &[u8]| {
            super::super::direct_model(&CompoundFile::open(bytes).unwrap(), 1024 * 1024)
                .map(|result| serde_json::to_value(result.document).unwrap())
        };
        let canonical = fib_dop_owner_fixture(0x00c1, None, &fib_dop_owner_dop(500, 0));
        let expected = project(&canonical).unwrap();
        assert_eq!(body_outline(&expected["body"]), ["p[t:quartz]"]);
        for base in [0x00c1, 0x0101] {
            // A higher recognized base remains Dop97 when cswNew is zero (2.7.1).
            // This is the reader's existing tolerated input, not producer conformance.
            let bytes =
                fib_dop_owner_fixture(base, None, &fib_dop_owner_dop(544, (1 << 2) | (1 << 3)));
            assert_eq!(project(&bytes).unwrap(), expected);
        }
    }

    #[test]
    fn fib_dop_owner_present_extension_projects_flags_and_preserves_atomic_refusal() {
        let project = |bytes: &[u8], budget| {
            super::super::direct_model(&CompoundFile::open(bytes).unwrap(), budget)
                .map(|result| result.document)
        };
        let canonical =
            fib_dop_owner_fixture(0x00c1, Some((0x00d9, 2)), &fib_dop_owner_dop(544, 0));
        let normal = project(&canonical, 1024 * 1024).unwrap();
        assert_eq!(
            body_outline(&serde_json::to_value(&normal).unwrap()["body"]),
            ["p[t:quartz]"]
        );
        let mut flagged = project(&canonical, 1024 * 1024).unwrap();
        let settings = flagged.settings.as_mut().unwrap();
        assert_eq!(settings.adjust_line_height_in_table, Some(true));
        assert_eq!(settings.do_not_use_html_paragraph_auto_spacing, Some(false));
        settings.adjust_line_height_in_table = Some(false);
        settings.do_not_use_html_paragraph_auto_spacing = Some(true);
        let expected = serde_json::to_value(flagged).unwrap();
        for words in [1, 2] {
            let bytes = fib_dop_owner_fixture(
                0x00c1,
                Some((0x00d9, words)),
                &fib_dop_owner_dop(544, (1 << 2) | (1 << 3)),
            );
            assert_eq!(
                serde_json::to_value(project(&bytes, 1024 * 1024).unwrap()).unwrap(),
                expected
            );
        }
        let unknown = fib_dop_owner_fixture(0x00c1, Some((0xfeee, 2)), &fib_dop_owner_dop(544, 0));
        assert!(project(&unknown, 1024 * 1024)
            .unwrap_err()
            .contains("unsupported Word FIB version"));
        let truncated =
            fib_dop_owner_fixture(0x00c1, Some((0x00d9, u16::MAX)), &fib_dop_owner_dop(544, 0));
        assert!(project(&truncated, 1024 * 1024)
            .unwrap_err()
            .contains("truncated Word FIB extension"));
        let mut zero_interval = fib_dop_owner_dop(544, 0);
        zero_interval[10..12].fill(0);
        let bytes = fib_dop_owner_fixture(0x00c1, Some((0x00d9, 2)), &zero_interval);
        assert!(project(&bytes, 1024 * 1024)
            .unwrap_err()
            .contains("zero Word default tab interval"));
        assert_eq!(project(&canonical, 0).unwrap_err(), "OUTPUT_TOO_LARGE");
        // No missing DOP semantic word is zero-filled: preserve current absence.
        let short = fib_dop_owner_fixture(0x00c1, Some((0x00d9, 1)), &fib_dop_owner_dop(500, 0));
        let doc = project(&short, 1024 * 1024).unwrap();
        let settings = doc.settings.as_ref().unwrap();
        assert_eq!(settings.adjust_line_height_in_table, Some(true));
        assert_eq!(settings.do_not_use_html_paragraph_auto_spacing, None);
    }

    #[test]
    fn documented_word97_base_aliases_preserve_complete_document_projection() {
        let bytes = source("quartz\r");
        let cfb = CompoundFile::open(&bytes).unwrap();
        let original_word = cfb.stream("WordDocument").unwrap();
        let table = cfb.stream("0Table").unwrap();
        assert_eq!(&original_word[2..4], &0x00c1u16.to_le_bytes());
        let project = |word: Vec<u8>| {
            // Mutate the named stream, not an assumed physical CFB sector.
            let bytes = build_scoped_cfb(&[("WordDocument", word), ("0Table", table.clone())]);
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                .map(|result| serde_json::to_value(result.document).unwrap())
        };
        let expected = project(original_word.clone()).unwrap();
        assert_eq!(body_outline(&expected["body"]), ["p[t:quartz]"]);
        for base in [0x00c0u16, 0x00c2] {
            let mut word = original_word.clone();
            word[2..4].copy_from_slice(&base.to_le_bytes());
            assert_eq!(project(word).unwrap(), expected);
        }
        // An aliasable base cannot override the authoritative first extension
        // word, including when that word names another base-only alias.
        for extension in [0x00c0u16, 0x00c1, 0x00c2, 0x0120] {
            let mut word = original_word.clone();
            word[2..4].copy_from_slice(&0x00c0u16.to_le_bytes());
            word[0x382..0x384].copy_from_slice(&2u16.to_le_bytes());
            word[0x384..0x386].copy_from_slice(&extension.to_le_bytes());
            assert!(project(word)
                .unwrap_err()
                .contains("unsupported Word FIB version"));
        }
        // A Word 97 base and back-version naming a Word 97 selector in the
        // extension project as the Word 97 document itself.
        crate::rejection::take_best_effort();
        for extension in [0x00c0u16, 0x00c1, 0x00c2] {
            let mut word = original_word.clone();
            word[0x382..0x384].copy_from_slice(&2u16.to_le_bytes());
            word[0x384..0x386].copy_from_slice(&extension.to_le_bytes());
            assert_eq!(project(word).unwrap(), expected);
            assert_eq!(
                crate::rejection::take_best_effort(),
                [(
                    crate::rejection::BestEffort::Approximated,
                    "unsupported Word FIB version"
                )]
            );
        }
        let mut word = original_word.clone();
        word[2..4].copy_from_slice(&0x00c0u16.to_le_bytes());
        word[0x382..0x384].copy_from_slice(&u16::MAX.to_le_bytes());
        assert!(project(word)
            .unwrap_err()
            .contains("truncated Word FIB extension"));
        let mut word = original_word.clone();
        word[2..4].copy_from_slice(&0x00c0u16.to_le_bytes());
        word[32..34].copy_from_slice(&15u16.to_le_bytes());
        assert!(project(word)
            .unwrap_err()
            .contains("noncanonical Word FIB fixed prefix"));
        let mut word = original_word;
        word[2..4].copy_from_slice(&0x0120u16.to_le_bytes());
        assert!(project(word)
            .unwrap_err()
            .contains("unsupported Word FIB version"));
    }

    #[test]
    fn a_clearing_line_break_keeps_its_side() {
        fn break_clear(value: &serde_json::Value) -> Option<Option<serde_json::Value>> {
            match value {
                serde_json::Value::Object(map)
                    if map.get("type").and_then(|t| t.as_str()) == Some("break") =>
                {
                    Some(map.get("clear").cloned())
                }
                serde_json::Value::Object(map) => map.values().find_map(break_clear),
                serde_json::Value::Array(items) => items.iter().find_map(break_clear),
                _ => None,
            }
        }
        let best_effort = || -> Vec<&'static str> {
            crate::rejection::take_best_effort()
                .into_iter()
                .map(|(_, site)| site)
                .collect()
        };
        // An RTL paragraph (sprmPFBiDi) must not turn the logical sides into
        // physical ones either.
        let project = |chpx: &[u8], rtl: bool| {
            let text = "A\u{b}B\r";
            let mut bytes = source_with_control_chpx(text, 1, chpx);
            if rtl {
                bytes = super::table_tests::with_papx(
                    &bytes,
                    &[(0, text.encode_utf16().count(), vec![0x41, 0x24, 1])],
                );
            }
            let document =
                super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                    .map(|result| serde_json::to_value(result.document).unwrap())
                    .unwrap();
            if rtl {
                assert!(document.to_string().contains("\"bidi\":true"));
            }
            break_clear(&document).expect("the line break is projected")
        };
        for rtl in [false, true] {
            for (lbc, clear) in [(1u8, "left"), (2, "right"), (3, "all")] {
                best_effort();
                assert_eq!(
                    project(&[0x79, 0x28, lbc], rtl),
                    Some(serde_json::json!(clear))
                );
                assert!(best_effort().is_empty());
            }
            // lbrNone is an ordinary break.
            best_effort();
            assert_eq!(project(&[0x79, 0x28, 0], rtl), None);
            assert!(best_effort().is_empty());
        }
    }

    #[test]
    fn optional_hyphen_preserves_its_own_style_and_reads_its_hresi() {
        // The astral character places the isolated marker at UTF-16 CP 3,
        // rather than scalar index 2. Its formatting is absent from A/emoji/B
        // and the paragraph mark, so only marker-owner acquisition can refuse
        // a malformed Hresi operand.
        let project = |chpx: &[u8]| {
            let chpx = [&[0x42, 0x2a, 6, 0x43, 0x4a, 28, 0][..], chpx].concat();
            let bytes = source_with_control_chpx("A\u{1f600}\u{1f}B\r", 3, &chpx);
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
        };
        for chpx in [&[][..], &[0x4e, 0x48, 1, 0][..]] {
            let document = serde_json::to_value(project(chpx).unwrap().document).unwrap();
            let runs = document["body"][0]["runs"].as_array().unwrap();
            assert_eq!(runs.len(), 3);
            assert_eq!(runs[0]["text"], "A😀");
            assert_eq!(runs[1]["text"], "");
            assert_eq!(runs[1]["__optionalHyphen"], true);
            assert_eq!(runs[1]["color"], "ff0000");
            assert_eq!(runs[1]["fontSize"], 14.0);
            assert_eq!(runs[2]["text"], "B");
        }
        // Out-of-range and custom methods break as hresNormal does.
        let expected = serde_json::to_value(project(&[]).unwrap().document).unwrap();
        for chpx in [
            &[0x4e, 0x48, 0, 0][..],
            &[0x4e, 0x48, 0, 2, 0x4e, 0x48, 1, 0][..],
            &[0x4e, 0x48, 2, b'q'][..],
        ] {
            assert_eq!(
                serde_json::to_value(project(chpx).unwrap().document).unwrap(),
                expected
            );
        }
        // A misframed operand is corrupt.
        assert!(project(&[0x4e, 0x48, 1]).is_err());
        // A vanished marker contributes neither a conditional glyph nor a
        // break opportunity, after its properties have been validated.
        let hidden = project(&[0x3c, 0x08, 1, 0x4e, 0x48, 1, 0]).unwrap();
        let hidden = serde_json::to_value(hidden.document).unwrap();
        assert_eq!(body_outline(&hidden["body"]), ["p[t:A😀,t:B]"]);
    }

    #[test]
    fn every_hresi_owner_projects_standard_breaking() {
        let project = |chpx: &[u8]| {
            let bytes = source_with_direct_chpx("quartz\r", chpx);
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                .map(|result| serde_json::to_value(result.document).unwrap())
        };
        let expected = project(&[0x4e, 0x48, 1, 0]).unwrap();
        assert_eq!(body_outline(&expected["body"]), ["p[t:quartz]"]);
        for chpx in [
            &[0x4e, 0x48, 2, b'q', 0x4e, 0x48, 1, 0][..],
            &[0x4e, 0x48, 2, b'q', 0x33, 0x2a, 0][..],
            &[0x4e, 0x48, 0, 1][..],
            &[0x4e, 0x48, 2, b'q', 0x4e, 0x48, 0, 1][..],
            &[0x4e, 0x48, 2, b'q'][..],
            &[0x4e, 0x48, 1, 0, 0x4e, 0x48, 2, b'q'][..],
            &[0x86, 0x2a, 2, 0x4e, 0x48, 2, b'q', 0x4e, 0x48, 1, 0][..],
            &[0x4e, 0x48, 0, 0][..],
            &[0x4e, 0x48, 0, 2][..],
            &[0x4e, 0x48, 0, b'Z', 0x4e, 0x48, 1, 0][..],
            &[0x4e, 0x48, 7, b'Z', 0x4e, 0x48, 1, 0][..],
        ] {
            assert_eq!(project(chpx).unwrap(), expected, "{chpx:?}");
        }
        // Misframed operands stay corrupt.
        for chpx in [
            &[0x4e, 0x48, 2][..],
            &[0x33, 0x2a, 1, 0x4e, 0x48, 1, 0][..],
            &[0x4e, 0x48, 1, 0, 0x33, 0x2a, 1][..],
        ] {
            assert!(project(chpx).is_err());
        }

        // MS-DOC 2.4.6.2: PRM1 character properties follow physical CHPX.
        let project_piece = |direct: &[u8], piece: &[u8]| {
            let bytes = source_with_direct_chpx("quartz\r", direct);
            let bytes = super::table_tests::with_piece_prc(&bytes, piece, &[]);
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                .map(|result| serde_json::to_value(result.document).unwrap())
        };
        for (direct, piece) in [
            (&[0x4e, 0x48, 2, b'q'][..], &[0x4e, 0x48, 1, 0][..]),
            (&[][..], &[0x4e, 0x48, 2, b'q', 0x4e, 0x48, 1, 0][..]),
            (&[0x4e, 0x48, 1, 0][..], &[0x4e, 0x48, 2, b'q'][..]),
            (&[0x4e, 0x48, 0, b'Z'][..], &[0x4e, 0x48, 1, 0][..]),
        ] {
            assert_eq!(project_piece(direct, piece).unwrap(), expected);
        }

        // The final list-level marker owner keeps its numbering.
        let project_level = |chpx: &[u8]| {
            let bytes = with_numbering_level_chpx(&source("quartz\r"), chpx);
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                .map(|result| serde_json::to_value(result.document).unwrap())
        };
        let expected = project_level(&[0x4e, 0x48, 1, 0]).unwrap();
        for chpx in [
            &[0x4e, 0x48, 2, b'q', 0x4e, 0x48, 1, 0][..],
            &[0x4e, 0x48, 2, b'q'][..],
            &[0x4e, 0x48, 1, 0, 0x4e, 0x48, 2, b'q'][..],
        ] {
            assert_eq!(project_level(chpx).unwrap(), expected);
        }
    }

    #[test]
    fn default_font_fixup_chpx_reaches_the_native_document_without_losing_text() {
        let project = |chpx: &[u8]| {
            let bytes = source_with_direct_chpx("عربي x\r", chpx);
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                .map(|result| serde_json::to_value(result.document).unwrap())
        };
        let baseline = project(&[0x35, 0x08, 1]).unwrap();
        assert_eq!(body_outline(&baseline["body"]), ["p[t:عربي x]"]);
        for value in [0, 1] {
            assert_eq!(
                project(&[0x35, 0x08, 1, 0x86, 0x2a, value]).unwrap(),
                baseline
            );
        }
        // The language and UI-font methods, and an out-of-range value, use
        // the same default font route.
        let plain = project(&[]).unwrap();
        crate::rejection::take_best_effort();
        for (value, note) in [
            (
                2,
                (
                    crate::rejection::BestEffort::Approximated,
                    "Word font fixup method requires a consumer",
                ),
            ),
            (
                4,
                (
                    crate::rejection::BestEffort::Approximated,
                    "Word font fixup method requires a consumer",
                ),
            ),
            (
                0x80,
                (
                    crate::rejection::BestEffort::IgnoredValue,
                    "invalid Word font fixup method",
                ),
            ),
        ] {
            assert_eq!(project(&[0x86, 0x2a, value]).unwrap(), plain);
            assert!(crate::rejection::take_best_effort().contains(&note));
        }
        // A misframed operand is corrupt.
        assert!(project(&[0x86, 0x2a]).is_err());
    }

    #[test]
    fn proofing_only_chpx_reaches_the_native_document_without_display_state() {
        let bytes = source_with_proofing("Proof\r", true);
        let document =
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                .unwrap()
                .document;
        let BodyElement::Paragraph(paragraph) = &document.body[0] else {
            panic!("expected body paragraph");
        };
        let DocRun::Text(run) = &paragraph.runs[0] else {
            panic!("expected text run");
        };
        assert_eq!(run.text, "Proof");
        assert!(run.bold);

        let baseline_bytes = source_with_proofing("Proof\r", false);
        let baseline =
            super::super::direct_model(&CompoundFile::open(&baseline_bytes).unwrap(), 1024 * 1024)
                .unwrap()
                .document;
        let BodyElement::Paragraph(baseline_paragraph) = &baseline.body[0] else {
            panic!("expected baseline paragraph");
        };
        let DocRun::Text(baseline_run) = &baseline_paragraph.runs[0] else {
            panic!("expected baseline text run");
        };
        assert_eq!(
            serde_json::to_value(run.as_ref()).unwrap(),
            serde_json::to_value(baseline_run.as_ref()).unwrap()
        );
    }

    #[test]
    fn separator_only_header_document_is_not_an_authored_page_header() {
        let section = [(5, 2, 12_240, 15_840, 1, 720)];
        let plain = source("Body\r");
        let separators = source_with_sections_and_header("Body\r", &section, Some(false));
        let blank_header = source_with_sections_and_header("Body\r", &section, Some(true));
        let expected =
            super::super::direct_model(&CompoundFile::open(&plain).unwrap(), 1024 * 1024)
                .unwrap()
                .document;
        let actual =
            super::super::direct_model(&CompoundFile::open(&separators).unwrap(), 1024 * 1024)
                .unwrap()
                .document;
        assert_eq!(
            serde_json::to_value(actual).unwrap(),
            serde_json::to_value(expected).unwrap()
        );
        let blank = document_with_page_kinds(&blank_header, &[]);
        let authored = blank.headers.even.as_ref().expect("authored even header");
        assert_eq!(authored.body.len(), 1);
        let BodyElement::Paragraph(paragraph) = &authored.body[0] else {
            panic!("authored blank header remains an empty paragraph")
        };
        assert!(paragraph.runs.is_empty());
    }

    /// The model of `bytes` with fFacingPages set and sprmSFTitlePage set for
    /// `title_sections`.
    fn document_with_page_kinds(bytes: &[u8], title_sections: &[usize]) -> Document {
        let mut dop = default_note_dop();
        dop[0] |= 1;
        super::super::with_acquired_doc(&CompoundFile::open(bytes).unwrap(), |mut facts| {
            facts.document_settings = super::super::settings::from_dop(&dop)?;
            for &section in title_sections {
                facts.sections[section].show_first_page_stories();
            }
            super::build(facts, 1024 * 1024)
        })
        .unwrap()
        .document
    }

    fn header_text(value: &docx_model::HeaderFooter) -> String {
        value
            .body
            .iter()
            .filter_map(|element| match element {
                BodyElement::Paragraph(paragraph) => Some(
                    paragraph
                        .runs
                        .iter()
                        .filter_map(|run| match run {
                            DocRun::Text(text) => Some(text.text.as_str()),
                            _ => None,
                        })
                        .collect::<String>(),
                ),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn all_six_slots_inherit_and_authored_blank_clears_only_its_slot() {
        let sections = [
            (2, 0, 12_240, 15_840, 1, 720),
            (4, 2, 12_240, 15_840, 1, 720),
            (6, 2, 12_240, 15_840, 1, 720),
        ];
        let slots = [
            Some("HE😀\r"),
            Some("HD\r"),
            Some("FE\r"),
            Some("FD\r"),
            Some("HF\r"),
            Some("FF\r"),
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            Some("\r"),
            None,
            None,
            None,
            None,
        ];
        let bytes =
            source_with_typography("A\u{c}B\u{c}C\r", &sections, None, None, None, Some(&slots));
        let document = document_with_page_kinds(&bytes, &[0, 1, 2]);
        let breaks: Vec<_> = document
            .body
            .iter()
            .filter_map(|element| match element {
                BodyElement::SectionBreak {
                    headers, footers, ..
                } => Some((headers.as_ref(), footers.as_ref())),
                _ => None,
            })
            .collect();
        assert_eq!(breaks.len(), 2);
        for (headers, footers) in &breaks {
            assert_eq!(header_text(headers.even.as_ref().unwrap()), "HE😀");
            assert_eq!(header_text(headers.default.as_ref().unwrap()), "HD");
            assert_eq!(header_text(headers.first.as_ref().unwrap()), "HF");
            assert_eq!(header_text(footers.even.as_ref().unwrap()), "FE");
            assert_eq!(header_text(footers.default.as_ref().unwrap()), "FD");
            assert_eq!(header_text(footers.first.as_ref().unwrap()), "FF");
        }
        assert_eq!(header_text(document.headers.even.as_ref().unwrap()), "HE😀");
        assert_eq!(header_text(document.headers.first.as_ref().unwrap()), "HF");
        assert!(document
            .headers
            .default
            .as_ref()
            .is_some_and(|header| header_text(header).is_empty()));
        assert_eq!(header_text(document.footers.even.as_ref().unwrap()), "FE");
        assert_eq!(
            header_text(document.footers.default.as_ref().unwrap()),
            "FD"
        );
        assert_eq!(header_text(document.footers.first.as_ref().unwrap()), "FF");
    }

    #[test]
    fn stories_no_page_shows_are_not_projected() {
        let sections = [
            (2, 0, 12_240, 15_840, 1, 720),
            (4, 2, 12_240, 15_840, 1, 720),
        ];
        let mut slots = [None; 12];
        slots[..6].copy_from_slice(&[
            Some("HE\r"),
            Some("HD\r"),
            Some("FE\r"),
            Some("FD\r"),
            Some("HF\r"),
            Some("FF\r"),
        ]);
        let bytes = source_with_typography("A\u{c}B\r", &sections, None, None, None, Some(&slots));
        let shown = |stories: &docx_model::HeadersFooters| {
            [&stories.even, &stories.default, &stories.first].map(Option::is_some)
        };
        let outline = |document: &Document| {
            let ending = document
                .body
                .iter()
                .find_map(|element| match element {
                    BodyElement::SectionBreak {
                        headers, footers, ..
                    } => Some([shown(headers), shown(footers)]),
                    _ => None,
                })
                .unwrap();
            [ending, [shown(&document.headers), shown(&document.footers)]]
        };
        let plain = super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
            .unwrap()
            .document;
        assert_eq!(outline(&plain), [[[false, true, false]; 2]; 2]);
        // Only the second section has a title page. It inherits the story the
        // first section defines but never shows.
        let document = document_with_page_kinds(&bytes, &[1]);
        assert_eq!(
            outline(&document),
            [[[true, true, false]; 2], [[true, true, true]; 2]]
        );
        assert_eq!(header_text(document.headers.first.as_ref().unwrap()), "HF");
    }

    #[test]
    fn unsupported_content_refuses_only_where_a_page_shows_it() {
        let sections = [(5, 2, 12_240, 15_840, 1, 720)];
        let load = |slot: usize| {
            let mut slots = [None; 6];
            slots[slot] = Some("\u{13} MACROBUTTON x Click \u{15}\r");
            let bytes = source_with_typography("Body\r", &sections, None, None, None, Some(&slots));
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
        };
        // Even and first-page slots of a document that has neither page kind.
        for slot in [0, 2, 4, 5] {
            assert!(load(slot).is_ok(), "slot {slot}");
        }
        for slot in [1, 3] {
            let error = load(slot).err().unwrap();
            assert!(error.contains("MACROBUTTON"), "slot {slot}: {error}");
        }
    }

    #[test]
    fn header_page_fields_project_renderer_evaluated_field_runs() {
        let sections = [(5, 2, 12_240, 15_840, 1, 720)];
        let slots = [
            None,
            Some("P\u{13} PAGE \\* roman \u{14}42\u{15}/\u{13}NUMPAGES\u{15}\r"),
            None,
            None,
            None,
            None,
        ];
        let bytes = source_with_typography("Body\r", &sections, None, None, None, Some(&slots));
        let document =
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                .unwrap()
                .document;
        let header = document.headers.default.as_ref().unwrap();
        let BodyElement::Paragraph(paragraph) = &header.body[0] else {
            panic!("header paragraph");
        };
        let runs: Vec<_> = paragraph
            .runs
            .iter()
            .map(|run| match run {
                DocRun::Text(text) => format!("text:{}", text.text),
                DocRun::Field(field) => format!(
                    "{}:{}:{}",
                    field.field_type, field.instruction, field.fallback_text
                ),
                _ => "other".into(),
            })
            .collect();
        assert_eq!(
            runs,
            [
                "text:P",
                "page:PAGE \\* roman:42",
                "text:/",
                "numPages:NUMPAGES:"
            ]
        );
    }

    #[test]
    fn private_field_results_are_not_displayed() {
        let sections = [(5, 2, 12_240, 15_840, 1, 720)];
        let slots = [
            None,
            Some("\u{13}IF\u{14}x\u{15}\r"),
            None,
            None,
            None,
            None,
        ];
        let header_text = |bytes: &[u8]| -> Vec<String> {
            let result =
                super::super::direct_model(&CompoundFile::open(bytes).unwrap(), 1024 * 1024)
                    .unwrap();
            let header = result.document.headers.default.expect("default header");
            let [BodyElement::Paragraph(paragraph)] = header.body.as_slice() else {
                panic!("one header paragraph");
            };
            paragraph
                .runs
                .iter()
                .map(|run| match run {
                    DocRun::Text(run) => run.text.clone(),
                    other => panic!("{other:?}"),
                })
                .collect()
        };
        let bytes = source_with_typography("Body\r", &sections, None, None, None, Some(&slots));
        assert_eq!(header_text(&bytes), ["x"]);
        // MS-DOC 2.9.110 fPrivateResult: the result "is not intended to be
        // visible to the user".
        let bytes = mark_header_field_results_private(&bytes);
        assert!(header_text(&bytes).is_empty());
    }

    #[test]
    fn inherited_hidden_header_work_is_cumulatively_bounded_before_retokenization() {
        let section_count = 8usize;
        let mut story = String::new();
        let mut sections = Vec::new();
        for section in 0..section_count {
            story.push(if section + 1 == section_count {
                '\r'
            } else {
                '\u{c}'
            });
            sections.push((section + 1, 2, 12_240, 15_840, 1, 720));
        }
        let hidden = format!("\u{13}IF {}\u{15}\r", "x".repeat(16 * 1024));
        let mut slots = vec![None; section_count * 6];
        slots[1] = Some(hidden.as_str());
        let bytes = source_with_typography(&story, &sections, None, None, None, Some(&slots));
        let projected =
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 1024 * 1024)
                .unwrap()
                .document;
        assert!(projected
            .headers
            .default
            .as_ref()
            .is_some_and(|header| header_text(header).is_empty()));
        assert_eq!(
            super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), 192 * 1024)
                .unwrap_err(),
            "OUTPUT_TOO_LARGE"
        );
    }

    #[test]
    #[allow(clippy::single_element_loop)]
    fn output_budget_and_unimplemented_body_owners_fail_without_a_document() {
        let bytes = source("visible\r");
        let cfb = CompoundFile::open(&bytes).unwrap();
        assert_eq!(
            super::super::direct_model(&cfb, 1).unwrap_err(),
            "OUTPUT_TOO_LARGE"
        );
        for text in ["cell\u{7}"] {
            let bytes = source(text);
            let cfb = CompoundFile::open(&bytes).unwrap();
            assert!(super::super::direct_model(&cfb, 1024 * 1024)
                .unwrap_err()
                .starts_with("UNSUPPORTED:"));
        }
        let missing_location = source("\u{1}\r");
        assert!(super::super::direct_model(
            &CompoundFile::open(&missing_location).unwrap(),
            1024 * 1024,
        )
        .unwrap_err()
        .contains("no inline location"));
        let non_passive_float = source("\u{8}\r");
        assert!(super::super::direct_model(
            &CompoundFile::open(&non_passive_float).unwrap(),
            1024 * 1024,
        )
        .unwrap_err()
        .contains("not passive-special"));
        let sections = [(2, 2, 12_240, 15_840, 1, 720)];
        let slots = [None, Some("\u{8}\r"), None, None, None, None];
        let header_float = source_with_typography("B\r", &sections, None, None, None, Some(&slots));
        let header_float = passive_special_source(&header_float);
        // A float character without its anchor leaves only the drawing out.
        assert!(super::super::direct_model(
            &CompoundFile::open(&header_float).unwrap(),
            1024 * 1024,
        )
        .is_ok());
        let bytes = source(&format!("{}\r", "x".repeat(100)));
        let cfb = CompoundFile::open(&bytes).unwrap();
        assert!(super::super::direct_model(&cfb, 64 * 1024).is_ok());
    }

    #[test]
    fn vector_growth_is_amortized_and_rejected_before_retaining_a_value() {
        let mut budget = ModelBudget::new(4 * std::mem::size_of::<u64>());
        let mut values = Vec::new();
        for value in 0..4 {
            budget.push(&mut values, value as u64).unwrap();
        }
        assert_eq!(budget.remaining_bytes, 0);
        assert_eq!(values.capacity(), 4);
        assert_eq!(budget.push(&mut values, 4).unwrap_err(), "OUTPUT_TOO_LARGE");
        assert_eq!(values, [0, 1, 2, 3]);
    }

    #[test]
    fn actual_run_fragmentation_consumes_budget_not_source_character_count() {
        let mut budget = ModelBudget::new(64 * 1024);
        let mut runs = Vec::new();
        budget
            .text(
                &mut runs,
                &mut docx_model::TextRun::default(),
                &"x".repeat(8192),
            )
            .unwrap();
        assert_eq!(runs.len(), 1);

        let mut budget = ModelBudget::new(64 * 1024);
        let mut runs = Vec::new();
        let mut rejected = false;
        for _ in 0..8192 {
            let before = runs.len();
            if budget
                .text(&mut runs, &mut docx_model::TextRun::default(), "x")
                .is_err()
            {
                assert_eq!(runs.len(), before);
                rejected = true;
                break;
            }
        }
        assert!(rejected);
    }

    #[test]
    fn language_strings_are_charged_to_the_retained_model_budget() {
        // `TextRun.lang` and `typography.languages.val` are separate
        // allocations: the budget charges their capacity, at its edge too.
        // (A clone drops spare capacity, so each run is built afresh.)
        let tag = || {
            let mut value = String::with_capacity(40);
            value.push_str("en-us");
            value
        };
        let lang_run = || docx_model::TextRun {
            lang: Some(tag()),
            ..docx_model::TextRun::default()
        };
        let typed_run = |lang: Option<String>| docx_model::TextRun {
            typography_acquisition: Some(docx_model::RunTypographyWire {
                languages: docx_model::TypographyLanguagesWire {
                    val: lang,
                    ..Default::default()
                },
                ..docx_model::RunTypographyWire::default()
            }),
            ..docx_model::TextRun::default()
        };
        let cost = |mut run: docx_model::TextRun| {
            let mut spent = ModelBudget::new(usize::MAX);
            spent.text(&mut Vec::new(), &mut run, "x").unwrap();
            usize::MAX - spent.remaining_bytes
        };
        let plain = cost(docx_model::TextRun::default());
        let with_lang = cost(lang_run());
        assert_eq!(with_lang - plain, 40);
        assert_eq!(cost(typed_run(Some(tag()))) - cost(typed_run(None)), 40);
        // The edge: exactly the cost is admitted, one byte less is refused.
        ModelBudget::new(with_lang)
            .text(&mut Vec::new(), &mut lang_run(), "x")
            .unwrap();
        assert_eq!(
            ModelBudget::new(with_lang - 1)
                .text(&mut Vec::new(), &mut lang_run(), "x")
                .unwrap_err(),
            "OUTPUT_TOO_LARGE"
        );
        // Field runs and font facts charge `lang` as well.
        let field = |lang| docx_model::FieldRun {
            lang,
            ..docx_model::FieldRun::default()
        };
        assert_eq!(
            payload::field_run(&field(Some(tag()))).unwrap()
                - payload::field_run(&field(None)).unwrap(),
            40
        );
        let charge = |lang| {
            let paragraph = docx_model::DocParagraph {
                paragraph_mark_font_facts: Some(docx_model::RunFontFacts {
                    lang,
                    ..docx_model::RunFontFacts::default()
                }),
                ..Default::default()
            };
            payload::paragraph_metadata(&paragraph).unwrap()
        };
        assert_eq!(charge(Some(tag())) - charge(None), 40);
    }

    #[test]
    fn complete_document_has_a_deterministic_admission_boundary() {
        let bytes = source("First\u{c}second\u{e}third\r");
        let cfb = CompoundFile::open(&bytes).unwrap();
        let (mut low, mut high) = (0, 1024 * 1024);
        while low + 1 < high {
            let middle = low + (high - low) / 2;
            match super::super::direct_model(&cfb, middle) {
                Ok(_) => high = middle,
                Err(error) => {
                    assert_eq!(error, "OUTPUT_TOO_LARGE");
                    low = middle;
                }
            }
        }
        assert!(super::super::direct_model(&cfb, high).is_ok());
        assert_eq!(
            super::super::direct_model(&cfb, high - 1).unwrap_err(),
            "OUTPUT_TOO_LARGE"
        );
    }

    #[test]
    fn incomplete_acquisition_never_returns_a_successful_partial_document() {
        let bytes = source("Visible\r");
        let cfb = CompoundFile::open(&bytes).unwrap();
        for case in 0..3 {
            let result = super::super::with_acquired_doc(&cfb, |mut facts| {
                match case {
                    0 => facts.sections.clear(),
                    1 => facts
                        .sections
                        .push(super::super::sections::Section::for_test(8, 0)),
                    2 => facts.formatting.missing_tables = true,
                    _ => unreachable!(),
                }
                build(facts, 1024 * 1024)
            });
            assert!(
                result.unwrap_err().starts_with("UNSUPPORTED:"),
                "case {case}"
            );
        }
    }

    fn projected_body(bytes: &[u8]) -> serde_json::Value {
        let cfb = CompoundFile::open(bytes).unwrap();
        let direct = super::super::direct_model(&cfb, 1024 * 1024)
            .unwrap()
            .document;
        serde_json::to_value(&direct).unwrap()
    }

    const SECTION_KINDS: [&str; 5] = [
        "continuous",
        "nextColumn",
        "nextPage",
        "evenPage",
        "oddPage",
    ];

    #[test]
    fn multiple_sections_preserve_utf16_boundaries_geometry_columns_and_break_kinds() {
        // First section ends after A (1 CP), supplementary 😀 (2 CP), and the
        // consumed section-break form feed (1 CP).
        let bytes = source_with_sections(
            "A😀\u{c}B\r",
            &[
                (4, 0, 11_906, 16_838, 2, 360),
                (6, 4, 15_840, 12_240, 1, 720),
            ],
        );
        let actual = projected_body(&bytes);
        assert_eq!(
            body_outline(&actual["body"]),
            ["p[t:A😀]", "section:continuous", "p[t:B]"]
        );
        assert_eq!(actual["body"][1]["columns"]["count"], 2);
        assert_eq!(actual["body"][1]["geom"]["pageWidth"], 595.3);
        assert_eq!(actual["body"][1]["geom"]["pageHeight"], 841.9);
        assert_eq!(actual["section"]["sectionStart"], "oddPage");
        assert_eq!(actual["section"]["pageWidth"], 792.0);
        assert_eq!(actual["section"]["pageHeight"], 612.0);
    }

    #[test]
    fn lone_page_break_at_section_boundary_matches_section_kind_normalization() {
        for (kind, name) in SECTION_KINDS.into_iter().enumerate() {
            // The first form feed is an authored page break. The second is the
            // section mark consumed by split_story. A page-starting section
            // subsumes the lone break; continuous and column sections keep it.
            let bytes = source_with_sections(
                "\u{c}\u{c}B\r",
                &[
                    (2, kind as u8, 12_240, 15_840, 1, 720),
                    (4, 2, 12_240, 15_840, 1, 720),
                ],
            );
            let section = format!("section:{name}");
            let expected: Vec<&str> = if kind < 2 {
                vec!["pageBreak:authored", &section, "p[t:B]"]
            } else {
                vec![&section, "p[t:B]"]
            };
            assert_eq!(
                body_outline(&projected_body(&bytes)["body"]),
                expected,
                "section kind {kind}"
            );
        }
    }

    #[test]
    fn standalone_page_break_before_section_ending_paragraph_is_never_suppressed() {
        for (kind, name) in SECTION_KINDS.into_iter().enumerate() {
            // The first form feed belongs to its own paragraph. Only the later
            // form feed terminates the section containing paragraph "A".
            let bytes = source_with_sections(
                "\u{c}\rA\u{c}B\r",
                &[
                    (4, kind as u8, 12_240, 15_840, 1, 720),
                    (6, 2, 12_240, 15_840, 1, 720),
                ],
            );
            let section = format!("section:{name}");
            assert_eq!(
                body_outline(&projected_body(&bytes)["body"]),
                ["pageBreak:authored", "p[t:A]", &section, "p[t:B]"],
                "section kind {kind}"
            );
        }
    }

    #[test]
    fn empty_paragraph_before_a_section_mark_owns_the_section_break() {
        let bytes = source_with_sections(
            "A\r\u{c}B\r",
            &[
                (3, 2, 12_240, 15_840, 1, 720),
                (5, 2, 12_240, 15_840, 1, 720),
            ],
        );
        assert_eq!(
            body_outline(&projected_body(&bytes)["body"]),
            ["p[t:A]", "p[]", "section:nextPage", "p[t:B]"]
        );
    }

    #[test]
    fn section_marks_add_no_page_breaks_beside_authored_breaks() {
        let bytes = source_with_sections(
            "A\u{c}B\u{c}\u{e}C\r",
            &[
                (2, 2, 12_240, 15_840, 1, 720),
                (7, 2, 12_240, 15_840, 1, 720),
            ],
        );
        assert_eq!(
            body_outline(&projected_body(&bytes)["body"]),
            [
                "p[t:A]",
                "section:nextPage",
                "p[t:B]",
                "pageBreak:authored",
                "p[]",
                "columnBreak",
                "p[t:C]"
            ]
        );
    }

    #[test]
    fn field_instructions_remain_hidden_across_section_boundaries() {
        let bytes = source_with_sections(
            "\u{13}X\u{c}Y\u{14}OK\u{15}\r",
            &[
                (3, 2, 12_240, 15_840, 1, 720),
                (9, 2, 12_240, 15_840, 1, 720),
            ],
        );
        assert_eq!(
            body_outline(&projected_body(&bytes)["body"]),
            ["p[]", "section:nextPage", "p[t:OK]"]
        );
    }

    #[test]
    fn word_97_unicode_main_story_projects_its_paragraphs() {
        let bytes = source("Hello 日本語\rSecond paragraph\r");
        assert_eq!(
            body_outline(&projected_body(&bytes)["body"]),
            ["p[t:Hello 日本語]", "p[t:Second paragraph]"]
        );
    }

    #[test]
    fn other_cfb_families_and_encrypted_documents_are_rejected() {
        let workbook = build_scoped_cfb(&[("Workbook", vec![0; 16])]);
        let error = super::super::direct_model(&CompoundFile::open(&workbook).unwrap(), 1024)
            .err()
            .unwrap();
        assert!(error.starts_with("UNSUPPORTED:"), "{error}");

        let mut word = vec![0u8; 900];
        crate::doc::write_minimal_word97_test_header(&mut word);
        word[0x0a..0x0c].copy_from_slice(&0x0100u16.to_le_bytes());
        let encrypted = build_scoped_cfb(&[("WordDocument", word)]);
        let error = super::super::direct_model(&CompoundFile::open(&encrypted).unwrap(), 1024)
            .err()
            .unwrap();
        assert!(error.contains("encrypted"), "{error}");
    }

    #[test]
    fn story_control_count_is_bounded_before_tokenization() {
        let text = format!("{}\r", "\t".repeat(crate::doc::MAX_STORY_CONTROLS));
        let bytes = source(&text);
        let error = super::super::direct_model(&CompoundFile::open(&bytes).unwrap(), usize::MAX)
            .err()
            .unwrap();
        assert!(error.contains("structure budget"), "{error}");
    }

    #[test]
    fn section_break_subsumes_only_the_sole_projected_page_break() {
        for (kind, name) in SECTION_KINDS.into_iter().enumerate() {
            let source = source_with_sections(
                "X\u{c}\u{c}B\r",
                &[
                    (3, kind as u8, 12_240, 15_840, 1, 720),
                    (5, 2, 12_240, 15_840, 1, 720),
                ],
            );
            // The hidden "X" leaves the page break as the only projected content.
            let bytes = hide_first_utf16_unit(&source);
            let section = format!("section:{name}");
            let expected: Vec<&str> = if kind < 2 {
                vec!["pageBreak:authored", &section, "p[t:B]"]
            } else {
                vec![&section, "p[t:B]"]
            };
            assert_eq!(
                body_outline(&projected_body(&bytes)["body"]),
                expected,
                "section kind {kind}"
            );
        }

        for (text, expected) in [
            (
                "X\u{c}\u{c}B\r",
                &["p[t:X]", "pageBreak:authored", "section:nextPage", "p[t:B]"][..],
            ),
            (
                "\u{c}\u{c}\u{c}B\r",
                &[
                    "pageBreak:authored",
                    "pageBreak:authored",
                    "section:nextPage",
                    "p[t:B]",
                ][..],
            ),
            (
                "\u{b}\u{c}\u{c}B\r",
                &["pageBreak:authored", "section:nextPage", "p[t:B]"][..],
            ),
        ] {
            let first_end = text[..text.len() - "B\r".len()].encode_utf16().count();
            let total = text.encode_utf16().count();
            let bytes = source_with_sections(
                text,
                &[
                    (first_end, 2, 12_240, 15_840, 1, 720),
                    (total, 2, 12_240, 15_840, 1, 720),
                ],
            );
            assert_eq!(
                body_outline(&projected_body(&bytes)["body"]),
                expected,
                "source {text:?}"
            );
        }
    }

    /// sprmCPbiIBullet `relative_cp` and sprmCPbiGrf `flags` as list-level
    /// grpprlChpx.
    fn picture_bullet_level(relative_cp: u32, flags: u8) -> Vec<u8> {
        [
            &[0x87u8, 0x68][..],
            &relative_cp.to_le_bytes(),
            &[0x88, 0x48, flags, 0],
        ]
        .concat()
    }

    /// One hidden picture character (PICF at Data offset 0, FSP `shape`)
    /// in a numbered paragraph whose level carries `level_chpx`.
    fn picture_bullet_source(
        level_chpx: &[u8],
        bookmarks: &[(&str, u32, u32)],
        shape: u16,
    ) -> Vec<u8> {
        picture_bullet_source_with(level_chpx, bookmarks, shape, false)
    }

    /// `picture_bullet_source`, optionally keeping the shared picture
    /// fixture's rotation and flips.
    fn picture_bullet_source_with(
        level_chpx: &[u8],
        bookmarks: &[(&str, u32, u32)],
        shape: u16,
        transformed: bool,
    ) -> Vec<u8> {
        let source = picture_source("\u{1}\r", true);
        let cfb = CompoundFile::open(&source).unwrap();
        let mut data = cfb.stream("Data").unwrap();
        // PICF (68) + OfficeArtSpContainer header (8): the FSP record options.
        data[76..78].copy_from_slice(&((shape << 4) | 2).to_le_bytes());
        if !transformed {
            // Clear the shared fixture's FSP fFlipH/fFlipV and its 90-degree
            // rotation property (opid 4).
            data[88..92].copy_from_slice(&0x800u32.to_le_bytes());
            let rotation = [&4u16.to_le_bytes()[..], &(90u32 * 65536).to_le_bytes()].concat();
            let at = data
                .windows(rotation.len())
                .position(|window| window == rotation)
                .unwrap();
            data[at + 2..at + 6].fill(0);
        }
        let source = build_scoped_cfb(&[
            ("WordDocument", cfb.stream("WordDocument").unwrap()),
            ("0Table", cfb.stream("0Table").unwrap()),
            ("Data", data),
        ]);
        with_bookmarks(&with_numbering_level_chpx(&source, level_chpx), bookmarks)
    }

    fn picture_bullet_result(bytes: &[u8]) -> Result<DirectDocResult, String> {
        super::super::direct_model(&CompoundFile::open(bytes).unwrap(), 1024 * 1024)
    }

    #[test]
    fn disabled_picture_bullets_keep_the_text_bullet_without_resolving_the_bookmark() {
        // Disabled flags never resolve the Bullet Pictures document, even when
        // its bookmark tables are malformed or point past the main story.
        for bookmarks in [
            &[("_PictureBullets", 0, 1)][..],
            &[("_PictureBullets", 7, 9)][..],
            &[][..],
        ] {
            let bytes = picture_bullet_source(&picture_bullet_level(0, 0x02), bookmarks, 75);
            let result = picture_bullet_result(&bytes).unwrap();
            let BodyElement::Paragraph(paragraph) = &result.document.body[0] else {
                panic!("paragraph")
            };
            let numbering = paragraph.numbering.as_ref().expect("text bullet");
            assert_eq!(numbering.pic_bullet_image_path, None);
            assert!(result.resources.is_empty());
        }
    }

    #[test]
    fn enabled_picture_bullets_resolve_their_source_and_display_at_their_box() {
        let projected = |level_chpx: &[u8]| {
            let bytes = picture_bullet_source(level_chpx, &[("_PictureBullets", 0, 1)], 100);
            picture_bullet_result(&bytes).map(|result| {
                let BodyElement::Paragraph(paragraph) = &result.document.body[0] else {
                    panic!("paragraph")
                };
                let numbering = paragraph.numbering.as_ref().unwrap();
                assert_eq!(
                    numbering.pic_bullet_image_path.as_deref(),
                    Some("legacy-doc/bullet/0")
                );
                assert_eq!(numbering.pic_bullet_mime_type.as_deref(), Some("image/png"));
                let transform = numbering.pic_bullet_transform.as_ref().unwrap();
                assert!(transform.src_rect.is_none());
                assert_eq!(result.resources.len(), 1);
                assert_eq!(result.resources[0].key, "legacy-doc/bullet/0");
                [
                    numbering.pic_bullet_width_pt.unwrap(),
                    numbering.pic_bullet_height_pt.unwrap(),
                ]
            })
        };
        let sized = |flags: u8, half_points: u16| {
            [
                picture_bullet_level(0, flags),
                vec![0x43, 0x4a],
                half_points.to_le_bytes().to_vec(),
            ]
            .concat()
        };
        // FIXED displays the BLIP at dxaGoal x dyaGoal (1440 x 720 twips),
        // without the fixture's 5% x 20% PICMID scale or its OfficeArt crop,
        // whatever the marker size.
        assert_eq!(
            projected(&picture_bullet_level(0, 0x03)).unwrap(),
            [72.0, 36.0]
        );
        assert_eq!(projected(&sized(0x03, 6)).unwrap(), [72.0, 36.0]);
        // AUTO (fNoAutoSize 0, also with fUnused bits) is the marker size
        // minus 2 pt high with the goal's 2:1 aspect, whatever the PICMID
        // scale: the fixture's 10 pt default marker and a 72 pt level marker.
        for flags in [0x01, 0xfd] {
            assert_eq!(
                projected(&picture_bullet_level(0, flags)).unwrap(),
                [16.0, 8.0]
            );
            assert_eq!(projected(&sized(flags, 144)).unwrap(), [140.0, 70.0]);
        }
        // Never less than 2 pt high, and no dimension above 32767 twips.
        assert_eq!(projected(&sized(0x01, 2)).unwrap(), [4.0, 2.0]);
        assert_eq!(projected(&sized(0x01, 3276)).unwrap(), [1638.35, 1636.0]);
        // A complex-script marker uses its sprmCHpsBi size (24 pt), not
        // sprmCHps (12 pt).
        let complex = [
            sized(0x01, 24),
            vec![0x82, 0x08, 1, 0x61, 0x4a],
            48u16.to_le_bytes().to_vec(),
        ]
        .concat();
        assert_eq!(projected(&complex).unwrap(), [44.0, 22.0]);
        // Without any sprmCHpsBi, a complex-script marker is 10 pt (MS-DOC's
        // 20 half-point default), whatever its 24 pt sprmCHps.
        let complex_default = [sized(0x01, 48), vec![0x82, 0x08, 1]].concat();
        assert_eq!(projected(&complex_default).unwrap(), [16.0, 8.0]);
        // A rotation does not apply; both flips mirror the bullet in its box.
        let bytes = picture_bullet_source_with(
            &picture_bullet_level(0, 0x03),
            &[("_PictureBullets", 0, 1)],
            100,
            true,
        );
        let result = picture_bullet_result(&bytes).unwrap();
        let BodyElement::Paragraph(paragraph) = &result.document.body[0] else {
            panic!("paragraph")
        };
        let numbering = paragraph.numbering.as_ref().unwrap();
        let transform = numbering.pic_bullet_transform.as_ref().unwrap();
        assert_eq!(transform.rotation, 0.0);
        assert!(transform.flip_h && transform.flip_v);
        assert!(transform.src_rect.is_none());
        assert_eq!(
            [
                numbering.pic_bullet_width_pt,
                numbering.pic_bullet_height_pt
            ],
            [Some(72.0), Some(36.0)]
        );
        // Without the `_PictureBullets` bookmark there is no picture: Word
        // draws the level's text bullet (Word control).
        for bookmarks in [&[][..], &[("_PictureBullet", 0, 1)][..]] {
            let bytes = picture_bullet_source(&picture_bullet_level(0, 1), bookmarks, 75);
            crate::rejection::take_best_effort();
            let result = picture_bullet_result(&bytes).unwrap();
            let BodyElement::Paragraph(paragraph) = &result.document.body[0] else {
                panic!("paragraph")
            };
            let numbering = paragraph.numbering.as_ref().unwrap();
            assert_eq!(numbering.pic_bullet_width_pt, None);
            assert!(numbering.pic_bullet_transform.is_none());
            assert!(result.resources.is_empty());
            assert!(crate::rejection::take_best_effort().contains(&(
                crate::rejection::BestEffort::Approximated,
                "Word picture bullet without its picture shown as the text bullet"
            )));
        }
        for (bookmarks, relative_cp, expected) in [
            (&[("_PictureBullets", 0, 1)][..], 1, "outside its bookmark"),
            (
                &[("_PictureBullets", 1, 2)][..],
                0,
                "not a picture character",
            ),
            (
                &[("_PictureBullets", 0, 9)][..],
                0,
                "outside the main story",
            ),
            (
                &[("_PictureBullets", 0, 1), ("_PictureBullets", 0, 1)][..],
                0,
                "duplicate Word picture bullet bookmark",
            ),
        ] {
            let bytes = picture_bullet_source(&picture_bullet_level(relative_cp, 1), bookmarks, 75);
            let error = picture_bullet_result(&bytes).unwrap_err();
            assert!(error.contains(expected), "{expected}: {error}");
        }
        // An enabled flag without sprmCPbiIBullet is not a text fallback.
        let bytes = picture_bullet_source(&[0x88, 0x48, 1, 0], &[("_PictureBullets", 0, 1)], 75);
        assert!(picture_bullet_result(&bytes)
            .unwrap_err()
            .contains("lacks its picture position"));
    }

    #[test]
    fn picture_bullet_projection_keeps_occurrence_geometry_and_owned_resources() {
        let bytes = picture_bullet_source(
            &picture_bullet_level(0, 1),
            &[("_PictureBullets", 0, 1)],
            100,
        );
        let cfb = CompoundFile::open(&bytes).unwrap();
        let (document, resources) = crate::doc::with_acquired_doc(&cfb, |mut facts| {
            // This positive ownership/geometry fixture retains two complete
            // paragraph/numbering allocations plus body, reference and media
            // storage. Quota rejection is exercised by the separate guards.
            let mut model_budget = ModelBudget::new(16 * 1024);
            let mut key = String::new();
            let mut document = Document::default();
            // Invented display boxes are supplied by the occurrence consumer.
            // Neither sizing mode may reinterpret PICMID as the display box.
            for (no_auto_size, display_box) in [(false, [8.0, 5.0]), (true, [12.0, 7.0])] {
                let bullet = crate::doc::character::EnabledPictureBullet {
                    relative_cp: 0,
                    flags: crate::doc::character::PbiGrf {
                        picture: true,
                        no_auto_size,
                    },
                };
                let projected = facts.pictures.direct_picture_bullet(
                    &mut facts.formatting,
                    bullet,
                    display_box,
                    &mut model_budget.remaining_bytes,
                )?;
                assert_eq!(projected.no_auto_size, no_auto_size);
                assert_eq!(
                    [projected.picture.width_pt, projected.picture.height_pt],
                    display_box
                );
                // The authored crop does not apply to a picture bullet.
                assert_eq!(projected.picture.crop, None);
                if key.is_empty() {
                    key = projected.picture.resource_key.clone();
                } else {
                    assert_eq!(key, projected.picture.resource_key);
                }
                let mut numbering = docx_model::NumberingInfo {
                    num_id: 1,
                    abstract_num_id: None,
                    reference_numbers: Vec::new(),
                    level: 0,
                    format: "bullet".into(),
                    text: "•".into(),
                    indent_left: 18.0,
                    tab: 18.0,
                    suff: "tab".into(),
                    jc: "left".into(),
                    font_family: Some("Invented marker family".into()),
                    font_family_east_asia: None,
                    font_facts: None,
                    color: None,
                    color_auto: false,
                    pic_bullet_image_path: None,
                    pic_bullet_mime_type: None,
                    pic_bullet_width_pt: None,
                    pic_bullet_height_pt: None,
                    pic_bullet_transform: None,
                };
                projected.install(&mut numbering, &mut model_budget.remaining_bytes)?;
                assert_eq!(
                    numbering.font_family.as_deref(),
                    Some("Invented marker family")
                );
                assert_eq!(numbering.pic_bullet_width_pt, Some(display_box[0]));
                assert_eq!(numbering.pic_bullet_height_pt, Some(display_box[1]));
                let transform = numbering.pic_bullet_transform.as_ref().unwrap();
                assert_eq!(transform.rotation, 0.0);
                assert!(!transform.flip_h && !transform.flip_v);
                let paragraph = docx_model::DocParagraph {
                    numbering: Some(Box::new(numbering)),
                    ..docx_model::DocParagraph::default()
                };
                model_budget.paragraph(&paragraph)?;
                model_budget.push(
                    &mut document.body,
                    BodyElement::Paragraph(Box::new(paragraph)),
                )?;
            }
            assert!(facts.pictures.has_selected_direct_resources());
            let references = direct_picture_references(&document, &mut model_budget)?;
            let resources = facts.pictures.finish_referenced_direct_resources(
                &references,
                &mut model_budget.remaining_bytes,
            )?;
            Ok((document, resources))
        })
        .unwrap();
        drop(cfb);
        drop(bytes);
        assert_eq!(document.body.len(), 2);
        for (paragraph, display_box) in document.body.iter().zip([[8.0, 5.0], [12.0, 7.0]]) {
            let BodyElement::Paragraph(paragraph) = paragraph else {
                panic!("paragraph occurrence")
            };
            let numbering = paragraph.numbering.as_ref().unwrap();
            assert_eq!(
                numbering.pic_bullet_image_path.as_deref(),
                Some("legacy-doc/bullet/0")
            );
            assert_eq!(numbering.pic_bullet_width_pt, Some(display_box[0]));
            assert_eq!(numbering.pic_bullet_height_pt, Some(display_box[1]));
        }
        assert_eq!(resources.len(), 1);
        assert_eq!(resources[0].key, "legacy-doc/bullet/0");
        assert_eq!(resources[0].mime_type, "image/png");
        assert!(resources[0].bytes.starts_with(b"\x89PNG\r\n\x1a\n"));
    }

    #[test]
    fn picture_bullet_projection_rejects_invalid_boxes_without_selection() {
        let bytes = picture_bullet_source(
            &picture_bullet_level(0, 1),
            &[("_PictureBullets", 0, 1)],
            100,
        );
        let cfb = CompoundFile::open(&bytes).unwrap();
        crate::doc::with_acquired_doc(&cfb, |mut facts| {
            let bullet = crate::doc::character::EnabledPictureBullet {
                relative_cp: 0,
                flags: crate::doc::character::PbiGrf {
                    picture: true,
                    no_auto_size: false,
                },
            };
            let mut budget = 8192;
            for display_box in [
                [0.0, 5.0],
                [8.0, -1.0],
                [f64::NAN, 5.0],
                [8.0, f64::INFINITY],
            ] {
                let error = facts
                    .pictures
                    .direct_picture_bullet(&mut facts.formatting, bullet, display_box, &mut budget)
                    .unwrap_err();
                assert!(error.contains("display box"), "{error}");
                assert_eq!(budget, 8192);
                assert!(!facts.pictures.has_selected_direct_resources());
            }
            let error = facts
                .pictures
                .direct_picture_bullet(&mut facts.formatting, bullet, [8.0, 5.0], &mut 0)
                .unwrap_err();
            assert_eq!(error, "OUTPUT_TOO_LARGE");
            assert!(!facts.pictures.has_selected_direct_resources());
            facts.pictures.direct_picture_bullet(
                &mut facts.formatting,
                bullet,
                [8.0, 5.0],
                &mut budget,
            )?;
            // A resource selected by an occurrence that was later trimmed must
            // not survive final retained-reference selection.
            assert!(facts
                .pictures
                .finish_referenced_direct_resources(&[], &mut budget)?
                .is_empty());
            Ok(())
        })
        .unwrap();
    }

    #[test]
    fn picture_bullet_frames_are_store_owned_deduplicated_and_not_inline_admitted() {
        let bytes = picture_bullet_source(
            &picture_bullet_level(0, 1),
            &[("_PictureBullets", 0, 1)],
            100,
        );
        let cfb = CompoundFile::open(&bytes).unwrap();
        crate::doc::with_acquired_doc(&cfb, |mut facts| {
            let bullet = crate::doc::character::EnabledPictureBullet {
                relative_cp: 0,
                flags: crate::doc::character::PbiGrf {
                    picture: true,
                    no_auto_size: false,
                },
            };
            let before = facts.pictures.remaining_media_bytes();
            let first = facts
                .pictures
                .acquire_picture_bullet(&mut facts.formatting, bullet)?;
            assert_eq!(
                (first.offset, first.shape, first.goal, first.scale),
                (0, Some(100), [1440, 720], [500, 2000])
            );
            assert_eq!(first.image.extension, "png");
            let charged = before - facts.pictures.remaining_media_bytes();
            assert!(charged > 0);
            facts
                .pictures
                .acquire_picture_bullet(&mut facts.formatting, bullet)?;
            assert_eq!(before - facts.pictures.remaining_media_bytes(), charged);
            // Shape 100 stays outside the inline picture-frame class.
            let mut model_budget = 1024;
            crate::rejection::take_best_effort();
            assert_eq!(facts.pictures.direct_inline(0, &mut model_budget)?, None);
            assert_eq!(crate::rejection::take_best_effort().len(), 1);
            assert!(!facts.pictures.has_selected_direct_resources());

            // A failed acquisition commits neither budget nor a cache entry.
            facts.pictures.set_remaining_media_bytes(1);
            facts.pictures.clear_picture_bullets();
            let error = facts
                .pictures
                .acquire_picture_bullet(&mut facts.formatting, bullet)
                .err()
                .expect("retained media budget");
            assert!(error.contains("budget"), "{error}");
            assert_eq!(facts.pictures.picture_bullet_count(), 0);
            assert_eq!(facts.pictures.remaining_media_bytes(), 1);
            Ok(())
        })
        .unwrap();
    }
}

#[cfg(test)]
mod revision_mark_tests {
    use super::*;
    use docx_model::{DocParagraph, DocTable, DocTableCell, DocTableRow, HeaderFooter, TextRun};

    fn marked_paragraph(marked: bool) -> DocParagraph {
        DocParagraph {
            runs: vec![DocRun::Text(Box::new(TextRun {
                revision: marked.then(|| docx_model::RunRevision {
                    kind: "insertion".into(),
                    id: None,
                    author: None,
                    date: None,
                    typography_id: Default::default(),
                    paired_move: false,
                    inserted_by: None,
                }),
                ..TextRun::default()
            }))],
            ..DocParagraph::default()
        }
    }

    #[test]
    #[allow(clippy::field_reassign_with_default)]
    fn revision_marks_are_found_in_body_tables_and_page_stories() {
        let mut document = Document::default();
        document.body = vec![BodyElement::Paragraph(Box::new(marked_paragraph(false)))];
        assert!(
            !document_has_revision_marks(&document, &mut ModelBudget::new(1024 * 1024)).unwrap()
        );
        let table = DocTable {
            rows: vec![DocTableRow {
                cells: vec![DocTableCell {
                    content: vec![CellElement::Paragraph(Box::new(marked_paragraph(true)))],
                    ..DocTableCell::default()
                }],
                ..DocTableRow::default()
            }],
            ..DocTable::default()
        };
        document.body.push(BodyElement::Table(Box::new(table)));
        assert!(
            document_has_revision_marks(&document, &mut ModelBudget::new(1024 * 1024)).unwrap()
        );
        let mut header_only = Document::default();
        header_only.footers.default = Some(HeaderFooter {
            body: vec![BodyElement::Paragraph(Box::new(marked_paragraph(true)))],
        });
        assert!(
            document_has_revision_marks(&header_only, &mut ModelBudget::new(1024 * 1024)).unwrap()
        );
    }
    #[test]
    fn revision_scan_obeys_the_cumulative_model_budget() {
        let document = Document {
            body: (0..16)
                .map(|_| BodyElement::Paragraph(Box::new(marked_paragraph(false))))
                .collect(),
            ..Default::default()
        };
        assert_eq!(
            document_has_revision_marks(&document, &mut ModelBudget::new(32)).unwrap_err(),
            "OUTPUT_TOO_LARGE"
        );
    }

    #[test]
    fn revision_marks_are_found_in_notes_and_textboxes() {
        for endnote in [false, true] {
            let mut document = Document::default();
            let note = docx_model::DocxNote {
                id: "1".into(),
                content: vec![BodyElement::Paragraph(Box::new(marked_paragraph(true)))],
            };
            if endnote {
                document.endnotes.push(note);
            } else {
                document.footnotes.push(note);
            }
            assert!(
                document_has_revision_marks(&document, &mut ModelBudget::new(1024 * 1024)).unwrap(),
                "endnote={endnote}"
            );
        }
        let document = Document {
            body: vec![BodyElement::Paragraph(Box::new(DocParagraph {
                runs: vec![DocRun::Shape(Box::new(docx_model::ShapeRun {
                    text_box_content: vec![docx_model::TextBoxBlockWire::Body(
                        BodyElement::Paragraph(Box::new(marked_paragraph(true))),
                    )],
                    ..Default::default()
                }))],
                ..Default::default()
            }))],
            ..Default::default()
        };
        assert!(
            document_has_revision_marks(&document, &mut ModelBudget::new(1024 * 1024)).unwrap()
        );
    }
}

#[cfg(test)]
mod field_revision_tests {
    use super::*;
    use crate::cfb::{test_support::build_scoped_cfb, CompoundFile};

    /// A one-section DOC whose text is `segments`, each with its own CHPX,
    /// and whose SttbfRMark names Unknown, Reviewer and Editor.
    fn marked_source(segments: &[(&str, &[u8])]) -> Vec<u8> {
        let total_cp = segments
            .iter()
            .map(|(text, _)| text.encode_utf16().count())
            .sum();
        marked_sections(segments, &[(total_cp, 2, 12240, 15840, 1, 720)], None)
    }

    /// `marked_source` with `sections` and the header stories of each.
    fn marked_sections(
        segments: &[(&str, &[u8])],
        sections: &[(usize, u8, u16, u16, u16, u16)],
        headers: Option<&[Option<&str>]>,
    ) -> Vec<u8> {
        let text: String = segments.iter().map(|(text, _)| *text).collect();
        let source =
            super::tests::source_with_typography(&text, sections, None, None, None, headers);
        // The header story follows with one run: a paragraph mark, each slot
        // with its closing mark, and a last mark.
        let story: String = headers.map_or_else(String::new, |slots| {
            let slots = slots.iter().flatten();
            format!(
                "\r{}\r",
                slots.map(|text| format!("{text}\r")).collect::<String>()
            )
        });
        let mut segments = segments.to_vec();
        if !story.is_empty() {
            segments.push((&story, &[]));
        }
        let cfb = CompoundFile::open(&source).unwrap();
        let mut word = cfb.stream("WordDocument").unwrap();
        let mut table = cfb.stream("0Table").unwrap();
        let bte = u32::from_le_bytes(word[0xfa..0xfe].try_into().unwrap()) as usize;
        let page_number = u32::from_le_bytes(table[bte + 8..bte + 12].try_into().unwrap()) as usize;
        let page = &mut word[page_number * 512..(page_number + 1) * 512];
        page.fill(0);
        let mut fc = 0x400u32;
        let mut end = 510;
        page[..4].copy_from_slice(&fc.to_le_bytes());
        for (index, (text, chpx)) in segments.iter().enumerate() {
            fc += text.encode_utf16().count() as u32 * 2;
            page[index * 4 + 4..index * 4 + 8].copy_from_slice(&fc.to_le_bytes());
            if !chpx.is_empty() {
                end = (end - chpx.len() - 1) & !1;
                page[end] = chpx.len() as u8;
                page[end + 1..][..chpx.len()].copy_from_slice(chpx);
                page[(segments.len() + 1) * 4 + index] = (end / 2) as u8;
            }
        }
        page[511] = segments.len() as u8;
        let mut authors = vec![0xff, 0xff, 3, 0, 0, 0];
        for author in ["Unknown", "Reviewer", "Editor"] {
            authors.extend((author.len() as u16).to_le_bytes());
            for unit in author.encode_utf16() {
                authors.extend(unit.to_le_bytes());
            }
        }
        word[0x232..0x236].copy_from_slice(&(table.len() as u32).to_le_bytes());
        word[0x236..0x23a].copy_from_slice(&(authors.len() as u32).to_le_bytes());
        table.extend(authors);
        build_scoped_cfb(&[("WordDocument", word), ("0Table", table)])
    }

    #[test]
    fn phonetic_guide_runs_keep_their_own_languages() {
        // sprmCRgLid0 (Western) and sprmCRgLid1 (East Asian): German and
        // Japanese on the guide, French on its base.
        let source = marked_source(&[
            ("\u{13}EQ \\* jc2 \\* hps16 \\o\\ad(\\s\\up 14(", &[]),
            (
                "\u{3042}",
                &[0x73, 0x48, 0x07, 0x04, 0x74, 0x48, 0x11, 0x04],
            ),
            ("),", &[]),
            ("\u{4e0a}", &[0x73, 0x48, 0x0c, 0x04]),
            (")\u{15}\r", &[]),
        ]);
        let cfb = CompoundFile::open(&source).unwrap();
        let result = super::super::direct_model(&cfb, 1024 * 1024).unwrap();
        let run = paragraphs(&result)[0]
            .runs
            .iter()
            .find_map(|run| match run {
                docx_model::DocRun::Text(run) if run.ruby.is_some() => Some(run),
                _ => None,
            })
            .unwrap();
        assert_eq!(run.lang.as_deref(), Some("fr-fr"));
        let guides = &run
            .typography_acquisition
            .as_ref()
            .unwrap()
            .ruby
            .as_ref()
            .unwrap()
            .guide_runs;
        assert_eq!(
            guides
                .iter()
                .map(|guide| (guide.lang.as_deref(), guide.lang_east_asia.as_deref()))
                .collect::<Vec<_>>(),
            [(Some("de-de"), Some("ja-jp"))]
        );
    }

    /// sprmCFRMarkIns with author 1; sprmCFRMarkDel with author 2, and dated.
    const INSERTED: &[u8] = &[0x01, 0x08, 1, 0x04, 0x48, 1, 0];
    const DELETED: &[u8] = &[
        0x00, 0x08, 1, 0x63, 0x48, 2, 0, 0x64, 0x68, 0x2e, 0x2d, 0xa1, 0x86,
    ];

    fn paragraphs(result: &DirectDocResult) -> Vec<&docx_model::DocParagraph> {
        result
            .document
            .body
            .iter()
            .filter_map(|block| match block {
                BodyElement::Paragraph(paragraph) => Some(paragraph.as_ref()),
                _ => None,
            })
            .collect()
    }

    fn kinds(paragraph: &docx_model::DocParagraph) -> Vec<Option<&str>> {
        paragraph
            .run_revisions
            .iter()
            .map(|revision| revision.as_ref().map(|revision| revision.kind.as_str()))
            .collect()
    }

    #[test]
    fn deletions_reach_every_run_with_their_author_and_date() {
        let both = [INSERTED, DELETED].concat();
        let source = marked_source(&[
            ("kept", &[]),
            ("gone", DELETED),
            ("\u{b}", DELETED),
            ("\u{c}", &[]),
            ("after", &[]),
            ("both", &both),
            ("tail\r", &[]),
            ("whole\r", DELETED),
            ("last\r", &[]),
        ]);
        let result =
            crate::doc::direct_model(&CompoundFile::open(&source).unwrap(), 1024 * 1024).unwrap();
        let paragraphs = paragraphs(&result);
        // The sidecar follows its runs through the hard page break; the
        // paragraph of a deleted mark stays in this view, as in a DOCX.
        assert_eq!(
            paragraphs.iter().map(|p| kinds(p)).collect::<Vec<_>>(),
            [
                vec![None, Some("deletion"), Some("deletion")],
                vec![None, Some("deletion"), None],
                vec![Some("deletion")],
                vec![],
            ]
        );
        let DocRun::Text(gone) = &paragraphs[0].runs[1] else {
            panic!("deleted text");
        };
        let revision = gone.revision.as_ref().unwrap();
        assert_eq!(revision.author.as_deref(), Some("Editor"));
        assert_eq!(revision.date.as_deref(), Some("2006-01-05T20:46:00Z"));
        assert_eq!(revision.inserted_by, None);
        // Text inserted and then deleted names both authors.
        let DocRun::Text(both) = &paragraphs[1].runs[1] else {
            panic!("inserted and deleted text");
        };
        let wire = both.typography_acquisition.as_ref().unwrap();
        let wire = wire.revision.as_ref().unwrap();
        assert_eq!(
            (
                wire.kind.as_str(),
                wire.author.as_deref(),
                wire.inserted_by.as_deref()
            ),
            ("deletion", Some("Editor"), Some("Reviewer"))
        );
        assert!(result.revision_markup.has_marks);
        assert_eq!(
            result
                .document
                .revisions
                .iter()
                .map(|entry| (entry.kind.as_str(), entry.text.as_str()))
                .collect::<Vec<_>>(),
            [
                ("deletion", "gone"),
                ("deletion", "both"),
                ("deletion", "whole")
            ]
        );
    }

    /// The text of each block; a deleted run in brackets, properties that
    /// tell the paragraphs apart after it.
    fn outline(document: &Document) -> Vec<String> {
        fn paragraph(p: &docx_model::DocParagraph) -> String {
            assert!(p.run_revisions.len() <= p.runs.len());
            let mut out = String::new();
            for (index, run) in p.runs.iter().enumerate() {
                let DocRun::Text(text) = run else {
                    out.push('?');
                    continue;
                };
                let revision = p.run_revisions.get(index).and_then(Option::as_ref);
                if revision.is_some_and(|revision| revision.kind == "deletion") {
                    out.push_str(&format!("[{}]", text.text));
                } else {
                    out.push_str(&text.text);
                }
            }
            if p.space_after != 0.0 {
                out.push_str(&format!(" after {}", p.space_after));
            }
            if p.page_break_before {
                out.push_str(" new page");
            }
            out
        }
        fn cell(content: &[docx_model::CellElement]) -> String {
            let blocks = content.iter().map(|block| match block {
                docx_model::CellElement::Paragraph(p) => paragraph(p),
                docx_model::CellElement::Table(_) => "table".into(),
            });
            blocks.collect::<Vec<_>>().join("/")
        }
        let blocks = document.body.iter().map(|block| match block {
            BodyElement::Paragraph(p) => paragraph(p),
            BodyElement::PageBreak { .. } => "page break".into(),
            BodyElement::ColumnBreak { .. } => "column break".into(),
            BodyElement::SectionBreak { geom, headers, .. } => format!(
                "section {} {}",
                geom.as_ref().unwrap().page_width,
                headers.default.is_some()
            ),
            BodyElement::Table(table) => {
                let rows = table.rows.iter().map(|row| {
                    let cells = row.cells.iter().map(|value| cell(&value.content));
                    cells.collect::<Vec<_>>().join("|")
                });
                let rows = rows.collect::<Vec<_>>().join(" ");
                match table.jc.as_str() {
                    "left" => format!("({rows})"),
                    jc => format!("({jc}: {rows})"),
                }
            }
        });
        blocks.collect()
    }

    /// The outlines of the markup view, and of the final view where the
    /// document has one of its own.
    fn views(source: &[u8]) -> (Vec<String>, Option<Vec<String>>) {
        let cfb = CompoundFile::open(source).unwrap();
        let result = crate::doc::direct_model(&cfb, 1024 * 1024).unwrap();
        assert_eq!(result.structural_deletion, result.final_view.is_some());
        assert!(!result.structural_deletion || result.revision_markup.has_marks);
        (
            outline(&result.document),
            result.final_view.as_deref().map(outline),
        )
    }

    #[test]
    fn a_deleted_break_stays_in_the_markup_view_only() {
        for (character, block) in [("\u{c}", "page break"), ("\u{e}", "column break")] {
            let blocks =
                |text: &str, chpx| views(&marked_source(&[(text, chpx), ("after\r", &[])]));
            for live in [&[][..], INSERTED] {
                let (markup, last) = blocks(character, live);
                assert_eq!((markup[0].as_str(), last), (block, None));
            }
            let (markup, last) = blocks(character, DELETED);
            assert_eq!((markup[0].as_str(), markup[1].as_str()), (block, "after"));
            assert_eq!(last.unwrap(), ["after"]);
        }
        // Beside deleted text, of which nothing moves.
        let (_, last) = views(&marked_source(&[("a\u{c}", DELETED), ("after\r", &[])]));
        assert_eq!(last.unwrap(), ["[a]after"]);
    }

    /// Word's PDF of such a document without markup joins the sections. With
    /// markup the section end stays.
    #[test]
    fn a_deleted_section_end_joins_the_sections_of_the_final_view() {
        let segments: [(&str, &[u8]); 5] = [
            ("one", &[]),
            ("\u{c}", DELETED),
            ("two\r", &[]),
            ("\u{c}", &[]),
            ("end\r", &[]),
        ];
        let sections = [
            (4, 2, 12240, 15840, 1, 720),
            (9, 2, 10000, 15840, 2, 720),
            (13, 0, 12240, 15840, 1, 720),
        ];
        // The even, default and first headers and footers of each section.
        let mut headers = [None; 18];
        headers[1] = Some("first header\r");
        headers[13] = Some("last header\r");
        let (markup, last) = views(&marked_sections(&segments, &sections, Some(&headers)));
        assert_eq!(
            markup,
            [
                "one",
                "section 612 true",
                "two",
                "",
                "section 500 true",
                "end"
            ]
        );
        assert_eq!(last.unwrap(), ["onetwo", "", "section 500 true", "end"]);
    }

    /// A paragraph whose mark is deleted joins the next one. One that shows
    /// nothing leaves only the place of its deletion, and a story keeps a
    /// paragraph.
    #[test]
    fn a_deleted_paragraph_mark_joins_the_next_paragraph_in_the_final_view() {
        let joined = |segments: &[(&str, &[u8])]| views(&marked_source(segments));
        let (markup, last) = joined(&[
            ("one", &[]),
            ("\r", DELETED),
            ("gone\r", DELETED),
            ("two\r", &[]),
            ("end\r", &[]),
        ]);
        assert_eq!(markup, ["one", "[gone]", "two", "end"]);
        assert_eq!(last.unwrap(), ["one[g]two", "end"]);
        let (_, last) = joined(&[("kept\r", &[]), ("gone\r", DELETED)]);
        assert_eq!(last.unwrap(), ["kept[g]"]);
        let (_, last) = joined(&[("live\r", &[]), ("kept", &[]), ("\r", DELETED)]);
        assert_eq!(last.unwrap(), ["live", "kept"]);
        let (_, last) = joined(&[("gone\r", DELETED), ("gone\r", DELETED)]);
        assert_eq!(last.unwrap(), ["[g][g]"]);
        // An inserted mark ends its paragraph in both views.
        let (_, last) = joined(&[("one\r", INSERTED), ("two\r", &[])]);
        assert_eq!(last, None);
    }

    /// Each paragraph as its text, its mark, its PAPX and whether the text and
    /// the mark are deleted.
    fn marked_paragraphs(paragraphs: &[(&str, &str, Vec<u8>, bool, bool)]) -> Vec<u8> {
        let mut segments: Vec<(&str, &[u8])> = Vec::new();
        let mut runs = Vec::new();
        let mut cp = 0;
        for (text, mark, papx, text_deleted, mark_deleted) in paragraphs {
            for (part, deleted) in [(text, text_deleted), (mark, mark_deleted)] {
                if !part.is_empty() {
                    segments.push((part, if *deleted { DELETED } else { &[] }));
                }
            }
            let start = cp;
            cp += text.len() + mark.len();
            runs.push((start, cp, papx.clone()));
        }
        super::table_tests::with_papx(&marked_source(&segments), &runs)
    }

    /// PAPX: in a table, with a space after, and the end of a row of two cells.
    fn cell(points: u8) -> Vec<u8> {
        vec![0x16, 0x24, 1, 0x14, 0xa4, points * 20, 0]
    }
    fn row_end() -> Vec<u8> {
        [
            &[0x16, 0x24, 1, 0x17, 0x24, 1][..],
            &[0x21, 0x76, 0, 2, 0xe8, 3],
            &[0x16, 0x24, 1],
        ]
        .concat()
    }

    /// The rules at the edges of a table, as Word's PDFs of DOC files with
    /// such deletions show them.
    #[test]
    fn deleted_rows_and_cell_ends_follow_word_in_the_final_view() {
        const C: &str = "\u{7}";
        let after = |points: u8| vec![0x16, 0x24, 0, 0x14, 0xa4, points * 20, 0];
        let (markup, last) = views(&marked_paragraphs(&[
            ("kept", "\r", after(5), false, true),
            // The end of the first cell is deleted, and a row, and the end of
            // the last cell.
            ("a", C, cell(1), false, true),
            ("b", C, cell(2), false, false),
            ("", C, row_end(), false, false),
            ("x", C, cell(3), true, true),
            ("y", C, cell(3), true, true),
            ("", C, row_end(), false, true),
            ("c", C, cell(3), false, false),
            ("d", C, cell(4), false, true),
            ("", C, row_end(), false, false),
            ("tail", "\r", after(6), false, false),
        ]));
        assert_eq!(
            markup,
            [
                "kept after 5",
                "(a after 1|b after 2 [x] after 3|[y] after 3 c after 3|d after 4)",
                "tail after 6"
            ]
        );
        assert_eq!(
            last.unwrap(),
            [
                "kept",
                "(a after 2|b after 2 c after 3|d)",
                "[x][y]tail after 6"
            ]
        );
        // Two tables stay two when the paragraph between them is gone.
        let centered = [&row_end()[..], &[0x00, 0x54, 1, 0]].concat();
        let (_, last) = views(&marked_paragraphs(&[
            ("a", C, cell(1), false, false),
            ("b", C, cell(1), false, false),
            ("", C, row_end(), false, false),
            ("x", "\r", after(5), true, true),
            ("c", C, cell(1), false, false),
            ("d", C, cell(1), false, false),
            ("", C, centered, false, false),
            ("tail", "\r", after(6), false, false),
        ]));
        assert_eq!(
            last.unwrap(),
            [
                "(a after 1|b after 1)",
                "(center: c after 1|d after 1)",
                "[x]tail after 6"
            ]
        );
        // A table without a remaining row is gone.
        let (_, last) = views(&marked_paragraphs(&[
            ("one", "\r", after(5), false, true),
            ("x", C, cell(3), true, true),
            ("y", C, cell(3), true, true),
            ("", C, row_end(), false, true),
            ("two", "\r", after(6), false, false),
        ]));
        assert_eq!(last.unwrap(), ["one[x][y]two after 6"]);
    }

    /// The places of the final view in the markup view, not what they say:
    /// the text repeats itself.
    #[test]
    fn the_final_view_says_where_its_content_was_authored() {
        use docx_model::origins::{FinalViewPlaces, OriginIndex};
        let places = |source: &[u8]| {
            let cfb = CompoundFile::open(source).unwrap();
            let result = crate::doc::direct_model(&cfb, 1024 * 1024).unwrap();
            let mut index = OriginIndex::default();
            index.read_body(&result.document.body, 0);
            index.read_document(&result.document);
            let mut places = FinalViewPlaces::default();
            let last = result.final_view.unwrap();
            index.locate_body(&last.body, 0, &mut places);
            index.locate_document(&last, &mut places);
            serde_json::to_string(&places).unwrap()
        };
        let body = |paragraphs: &str| {
            format!(
                r#"{{"sections":[],"stories":[{{"story":"body","storyInstance":"body","paragraphs":[{paragraphs}]}}]}}"#
            )
        };
        let joined = marked_source(&[
            ("x", &[]),
            ("\r", DELETED),
            ("x\r", &[]),
            ("x\r", DELETED),
            ("x\r", &[]),
        ]);
        // Two joined runs; then the placeholder of the deleted paragraph,
        // before the run of the one after it.
        assert_eq!(
            places(&joined),
            body("[[0],[1],[[0,0,[[0],0]],[1,0,[[1],0]]]],[[1],[3],[[0,0,[[2],0]],[1,0,[[3],0]]]]")
        );
        const C: &str = "\u{7}";
        let row = |gone| {
            [
                ("x", C, cell(1), gone, gone),
                ("x", C, cell(1), gone, gone),
                ("", C, row_end(), false, gone),
            ]
        };
        let end = [("x", "\r", vec![0x16, 0x24, 0], false, false)];
        let table = marked_paragraphs(&[&row(false)[..], &row(true), &row(false), &end].concat());
        // The row before the deleted one keeps its place. The paragraph after
        // the table starts with the deleted text of the row.
        assert_eq!(
            places(&table),
            body(concat!(
                "[[0,1,0,0],[0,2,0,0],[[0,0,[[0,2,0,0],0]]]],",
                "[[0,1,1,0],[0,2,1,0],[[0,0,[[0,2,1,0],0]]]],",
                "[[1],[1],[[0,0,[[0,1,0,0],0]],[1,0,[[0,1,1,0],0]],[2,0,[[1],0]]]]"
            ))
        );
        // A section after a deleted one follows its own break.
        let segments: [(&str, &[u8]); 5] = [
            ("x", &[]),
            ("\u{c}", DELETED),
            ("x\r", &[]),
            ("\u{c}", &[]),
            ("x\r", &[]),
        ];
        let sections = [
            (2, 2, 12240, 15840, 1, 720),
            (5, 2, 10000, 15840, 2, 720),
            (7, 0, 12240, 15840, 1, 720),
        ];
        assert!(places(&marked_sections(&segments, &sections, None))
            .starts_with(r#"{"sections":[[2,4]],"#));
    }

    /// Kept text stays on the page before a paragraph that starts one.
    #[test]
    fn text_before_a_page_starting_paragraph_stays_on_its_page_in_the_final_view() {
        let starts_page = || vec![0x07, 0x24, 1, 0x14, 0xa4, 120, 0];
        let final_view = |deleted| {
            let source = marked_paragraphs(&[
                ("one", "\r", Vec::new(), deleted, true),
                ("two", "\r", starts_page(), false, false),
            ]);
            views(&source).1.unwrap()
        };
        assert_eq!(final_view(false), ["one after 6", "two after 6 new page"]);
        assert_eq!(final_view(true), ["[o]two after 6 new page"]);
    }

    /// The final view never keeps a document from opening.
    #[test]
    fn a_document_without_room_for_its_final_view_opens_with_one_model() {
        let source = marked_source(&[("one", &[]), ("\r", DELETED), ("two\r", &[])]);
        let cfb = CompoundFile::open(&source).unwrap();
        let open = |budget| crate::doc::direct_model(&cfb, budget);
        let used = 1024 * 1024 - {
            let markup = super::super::with_acquired_doc(&cfb, |f| super::build(f, 1024 * 1024));
            markup.unwrap().unused_model_bytes
        };
        assert!(open(used - 1).is_err());
        let result = open(used).unwrap();
        assert!(result.structural_deletion && result.final_view.is_none());
        assert_eq!(outline(&result.document), ["one", "two"]);
    }

    /// The label of a paragraph whose mark alone is inserted is a mark of the
    /// document, which selects the view of a document that prints them.
    #[test]
    fn an_inserted_list_label_is_a_revision_mark() {
        for (mark, expected) in [(&[][..], false), (INSERTED, true)] {
            let source =
                super::tests::with_numbering(&marked_source(&[("item", &[]), ("\r", mark)]));
            let result =
                crate::doc::direct_model(&CompoundFile::open(&source).unwrap(), 1024 * 1024)
                    .unwrap();
            assert!(paragraphs(&result)[0].numbering.is_some());
            assert_eq!(result.revision_markup.has_marks, expected);
        }
    }

    /// The formatting of a stored result is resolved per run, not per
    /// character: 1,000 fields with 1,000 characters each would need five
    /// million of the four million operations a document may use.
    #[test]
    fn a_long_field_result_resolves_its_formatting_once() {
        let field = format!("\u{13}DATE\u{14}{}\u{15}", "9".repeat(1_000));
        let text = field.repeat(1_000) + "\r";
        // Bold, italic, size and two toggles that are off.
        let chpx = [
            0x35, 0x08, 1, 0x36, 0x08, 1, 0x43, 0x4a, 24, 0, 0x37, 0x08, 0, 0x38, 0x08, 0,
        ];
        let source = marked_source(&[(&text, &chpx)]);
        let result =
            crate::doc::direct_model(&CompoundFile::open(&source).unwrap(), 256 << 20).unwrap();
        let runs = &paragraphs(&result)[0].runs;
        assert_eq!(runs.len(), 1_000);
        assert!(matches!(&runs[999], DocRun::Field(field) if field.fallback_text.len() == 1_000));
    }

    #[test]
    fn deleted_link_text_keeps_its_deletion() {
        let source = marked_source(&[
            ("\u{13}HYPERLINK \"https://example.com/\"\u{14}", &[]),
            ("link", DELETED),
            ("\u{15}\r", &[]),
        ]);
        let result =
            crate::doc::direct_model(&CompoundFile::open(&source).unwrap(), 1024 * 1024).unwrap();
        let paragraph = paragraphs(&result)[0];
        assert!(matches!(&paragraph.runs[0], DocRun::Text(run)
            if run.is_link && run.text == "link" && run.revision.is_some()));
        assert_eq!(kinds(paragraph), [Some("deletion")]);
    }

    /// Word updates a field under tracked changes inside its result: the old
    /// value is deleted, the new one inserted and the field itself stays.
    #[test]
    fn a_field_with_a_revised_result_stays_and_shows_the_new_one() {
        let bold_deleted = [&[0x35, 0x08, 1], DELETED].concat();
        for instruction in ["PAGE", "PAGE \\* MERGEFORMAT"] {
            let source = marked_source(&[
                (&format!("\u{13}{instruction}\u{14}"), &[]),
                ("1", &bold_deleted),
                ("2", INSERTED),
                ("\u{15}\r", &[]),
            ]);
            let result =
                crate::doc::direct_model(&CompoundFile::open(&source).unwrap(), 1024 * 1024)
                    .unwrap();
            let paragraph = paragraphs(&result)[0];
            let [DocRun::Field(field)] = &paragraph.runs[..] else {
                panic!("expected one field");
            };
            assert_eq!((field.fallback_text.as_str(), field.bold), ("2", false));
            assert_eq!(
                field.typography_acquisition.as_ref().unwrap().revision,
                None
            );
            assert!(paragraph.run_revisions.is_empty());
        }
        // A field deleted as a whole has the mark on every character.
        let source = marked_source(&[
            ("\u{13}PAGE \\* MERGEFORMAT\u{14}1\u{15}", DELETED),
            ("\r", &[]),
        ]);
        let result =
            crate::doc::direct_model(&CompoundFile::open(&source).unwrap(), 1024 * 1024).unwrap();
        assert_eq!(kinds(paragraphs(&result)[0]), [Some("deletion")]);
        let [deleted] = &result.document.revisions[..] else {
            panic!("expected one revision");
        };
        assert_eq!(
            (deleted.kind.as_str(), deleted.text.as_str()),
            ("deletion", "1")
        );
        // Hidden code: the deleted result still formats and shows the field.
        let hidden = [&[0x3c, 0x08, 1], DELETED].concat();
        let source = marked_source(&[
            ("\u{13}PAGE\u{14}", &hidden),
            ("1", DELETED),
            ("\u{15}", &hidden),
            ("\r", &[]),
        ]);
        let result =
            crate::doc::direct_model(&CompoundFile::open(&source).unwrap(), 1024 * 1024).unwrap();
        assert_eq!(kinds(paragraphs(&result)[0]), [Some("deletion")]);
    }

    /// The inserting author of deleted text is one more owned name per copy.
    #[test]
    fn the_model_budget_counts_both_authors_of_a_run() {
        let accepts = |chpx: &[u8], budget| {
            let source = marked_source(&[("x", chpx), ("\r", &[])]);
            crate::doc::direct_model(&CompoundFile::open(&source).unwrap(), budget).is_ok()
        };
        let smallest = |chpx: &[u8]| {
            let (mut low, mut high) = (0, 1 << 20);
            while low + 1 < high {
                let middle = (low + high) / 2;
                if accepts(chpx, middle) {
                    high = middle;
                } else {
                    low = middle;
                }
            }
            high
        };
        // At least the run, its typography and the paragraph's sidecar.
        let growth = smallest(&[INSERTED, DELETED].concat()) - smallest(DELETED);
        assert!(growth >= 3 * "Reviewer".len(), "{growth}");
    }

    #[test]
    fn inserted_page_field_retains_renderer_visible_revision() {
        // Cover sidecar alignment before and after hard-break normalization.
        for prefix in ["", "x", "x\u{c}"] {
            let text = format!("{prefix}\u{13}PAGE\u{14}1\u{15}\r");
            let bold_insertion = [&[0x55, 0x08, 1], INSERTED].concat();
            let source = if prefix.is_empty() {
                marked_source(&[(&text[..8], &bold_insertion), (&text[8..], &[])])
            } else {
                marked_source(&[
                    (prefix, &[]),
                    (&text[prefix.len()..prefix.len() + 8], &bold_insertion),
                    (&text[prefix.len() + 8..], &[]),
                ])
            };
            let result =
                crate::doc::direct_model(&CompoundFile::open(&source).unwrap(), 1024 * 1024)
                    .unwrap();
            let (p, run_index, f) = result
                .document
                .body
                .iter()
                .find_map(|block| {
                    let BodyElement::Paragraph(p) = block else {
                        return None;
                    };
                    p.runs.iter().enumerate().find_map(|(index, run)| {
                        let DocRun::Field(f) = run else {
                            return None;
                        };
                        Some((p, index, f))
                    })
                })
                .expect("retained PAGE field");
            assert!(f
                .typography_acquisition
                .as_ref()
                .unwrap()
                .revision
                .is_some());
            let revision = p
                .run_revisions
                .get(run_index)
                .and_then(Option::as_ref)
                .expect("field insertion must reach the renderer");
            assert_eq!(p.run_revisions.len(), p.runs.len());
            assert!(p.run_revisions[..run_index].iter().all(Option::is_none));
            assert_eq!(revision.kind, "insertion");
            assert_eq!(revision.author.as_deref(), Some("Reviewer"));
            assert!(result.revision_markup.has_marks);
        }
    }
}
