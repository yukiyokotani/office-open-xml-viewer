//! Block content of a story: paragraphs, tables and breaks in document order.
use super::*;

/// Body children with `<w:sdt>` wrappers unwrapped (identical node sequence to
/// `element_children_flat`), each paired with a flag marking the LAST flattened
/// child of a **"Cover Pages" building block** (ECMA-376 §17.5.2:
/// `<w:sdt>/<w:sdtPr>/<w:docPartObj>/<w:docPartGallery w:val="Cover Pages"/>`).
///
/// Word treats a Cover Page building block as a standalone page at the document
/// start: the following content begins on the NEXT page, even across a
/// "continuous" section break. The cover's own text flow is typically empty —
/// the visible page is filled by page-/margin-anchored cover graphics that do
/// not advance the text cursor — so the paginator cannot infer the page-fill
/// from content height. `parse_body_elements` models Word's behavior by emitting
/// a `PageBreak` after the cover's content (where the flag is `true`). Without
/// this, a `continuous` body section after the cover (governed by the upcoming
/// section's start type, §17.6.22) would flow up onto the cover page.
pub(super) fn body_children_with_cover_breaks<'a, 'input>(
    node: roxmltree::Node<'a, 'input>,
) -> Vec<(roxmltree::Node<'a, 'input>, bool)> {
    let mut out: Vec<(roxmltree::Node, bool)> = Vec::new();
    for child in story_block_children(node, false) {
        let tn = child.tag_name();
        if is_w_ns(tn.namespace()) && tn.name() == "sdt" {
            let is_cover = child_w(child, "sdtPr")
                .and_then(|pr| child_w(pr, "docPartObj"))
                .and_then(|obj| child_w(obj, "docPartGallery"))
                .and_then(|g| attr_w(g, "val"))
                .as_deref()
                == Some("Cover Pages");
            if let Some(content) = child_w(child, "sdtContent") {
                let inner = story_block_children(content, true);
                let last = inner.len();
                for (idx, c) in inner.into_iter().enumerate() {
                    out.push((c, is_cover && idx + 1 == last));
                }
            }
        } else {
            out.push((child, false));
        }
    }
    out
}

/// A story's block-level children after markup compatibility and transparent
/// wrappers, in document order (a top-level block content control is
/// returned as is for its Cover Pages handling; inside one, nested controls
/// are flattened). ECMA-376 Part 3 §9.3 selects the branch of an
/// `mc:AlternateContent`. An unsupported wrapper contributes its children
/// when named by a valid `mc:ProcessContent` declaration (§§7.3, 9.2); a block-level
/// `w:customXml` (§17.5.1.6) holds blocks. A row-less table is no block (see
/// `table_has_rows`): skipping it here, as the streamed projector does, keeps
/// it out of the Cover Pages tail, the §17.4.37 sequence and the REF passes.
fn story_block_children<'a, 'input>(
    node: roxmltree::Node<'a, 'input>,
    // Inside a content control: nested controls are flattened too.
    nested: bool,
) -> Vec<roxmltree::Node<'a, 'input>> {
    fn walk<'a, 'input>(
        node: roxmltree::Node<'a, 'input>,
        nested: bool,
        out: &mut Vec<roxmltree::Node<'a, 'input>>,
    ) {
        for child in node.children().filter(|n| n.is_element()) {
            let namespace = child.tag_name().namespace();
            let local = child.tag_name().name();
            if namespace == Some(ooxml_common::bounded_xml::MCE_NS) {
                if local == "AlternateContent" {
                    if let Some(branch) = ooxml_common::mce::select_alternate_content(
                        child,
                        &crate::document_projector::docx_understands_namespace,
                    ) {
                        walk(branch, nested, out);
                    }
                }
                continue;
            }
            if namespace.is_some_and(|namespace| {
                !crate::document_projector::docx_understands_namespace(namespace)
            }) {
                if mce_processes_content(child) {
                    walk(child, nested, out);
                }
                continue;
            }
            if is_w_ns(namespace) {
                match local {
                    "customXml" => {
                        walk(child, nested, out);
                        continue;
                    }
                    "customXmlPr" => continue,
                    "sdt" if nested => {
                        if let Some(content) = child_w(child, "sdtContent") {
                            walk(content, nested, out);
                        }
                        continue;
                    }
                    "tbl" if !table_has_rows(child) => continue,
                    _ => {}
                }
            }
            out.push(child);
        }
    }
    let mut out = Vec::new();
    walk(node, nested, &mut out);
    out
}

/// Part 3 §§7.3, 9.2: a ProcessContent name pair must refer to a namespace
/// declared ignorable at the declaration itself or an ancestor.
fn mce_processes_content(node: roxmltree::Node<'_, '_>) -> bool {
    let (Some(namespace), local) = (node.tag_name().namespace(), node.tag_name().name()) else {
        return false;
    };
    node.ancestors()
        .filter(|ancestor| ancestor.is_element())
        .find(|ancestor| {
            ancestor
                .attribute((ooxml_common::bounded_xml::MCE_NS, "ProcessContent"))
                .into_iter()
                .flat_map(str::split_whitespace)
                .any(|name| {
                    name.split_once(':').is_some_and(|(prefix, name_local)| {
                        ancestor.lookup_namespace_uri(Some(prefix)) == Some(namespace)
                            && (name_local == "*" || name_local == local)
                    })
                })
        })
        .is_some_and(|declaration| {
            declaration
                .ancestors()
                .filter(roxmltree::Node::is_element)
                .any(|ancestor| {
                    ancestor
                        .attribute((ooxml_common::bounded_xml::MCE_NS, "Ignorable"))
                        .into_iter()
                        .flat_map(str::split_whitespace)
                        .any(|prefix| {
                            ancestor.lookup_namespace_uri(Some(prefix)) == Some(namespace)
                        })
                })
        })
}

#[allow(clippy::too_many_arguments)]
#[cfg(test)]
pub(super) fn parse_body_elements(
    body_node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    section_hf: &HashMap<roxmltree::NodeId, ResolvedSectionHf>,
) -> Vec<BodyElement> {
    parse_body_elements_in_story(
        body_node,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        section_hf,
        TablePositioningContext::Normal,
        None,
        StoryFlow::default(),
    )
}

// Preserve every header/footer/note acquisition diagnostic, including failures
// before a retained node exists (e.g. unacquired VML root groups). The current
// wire contract uses DOCUMENT_PART for these document-level facts; story-local
// block indices cannot name main-body blocks. Clear the path rather than
// falsely attributing an omission or resource limit to a body paragraph.
pub(super) fn commit_story_diagnostics(
    local: Vec<ParseDiagnostic>,
    document: &mut Vec<ParseDiagnostic>,
) {
    document.extend(local.into_iter().map(|mut diagnostic| {
        diagnostic.path.clear();
        diagnostic
    }));
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_body_elements_with_diagnostics(
    body_node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    section_hf: &HashMap<roxmltree::NodeId, ResolvedSectionHf>,
    flow: StoryFlow,
    section_character_deltas: Vec<f64>,
) -> (Vec<BodyElement>, Vec<ParseDiagnostic>) {
    let mut diagnostics = Vec::new();
    let parse = || {
        parse_story_body_elements(
            body_node,
            style_map,
            num_map,
            media_map,
            chart_map,
            rel_map,
            theme,
            section_hf,
            TablePositioningContext::Normal,
            Some(&mut diagnostics),
            flow,
            section_character_deltas,
        )
    };
    let body = if vml_shape_types_active() {
        parse()
    } else {
        with_story_facts(body_node, parse)
    };
    (body, diagnostics)
}

/// Whether a story takes part in the main document's page flow.
///
/// ECMA-376 §17.18.4 (ST_BrType) defines `page` as restarting text on the next
/// page and `column` as restarting it in the next column, or on the next page
/// after the last column; §17.6.18 sectPr and the Cover Pages building block
/// (§17.5.2) likewise begin new pages or sections. Only the main document
/// story's content decides where its pages and columns change. A header or
/// footer story (§17.10) is laid out in a page's header/footer region, and a
/// footnote or endnote story (§17.11) in a note area placed by its reference,
/// which may continue the note on a later page but is never started by it;
/// none of these transitions can be honoured there, and a layout story root
/// admits only paragraphs and tables.
/// The standard does not say what such a break means in those stories; its
/// one rule for a break that cannot start a page is that page breaks "shall be
/// ignored when present in frames" (§17.18.4). Library policy, inferred from
/// that rule and not from observed Word output: a fixed story keeps the break
/// as an inline run of its unsplit paragraph, which layout treats as it
/// already treats a page or column break in a table cell or a text box (an
/// ignored character, see the line breaker's segment builder). A stray sectPr
/// or Cover Pages gallery in such a story starts nothing either. Word ends the
/// line at such a break in a header or footnote paragraph (measured, see
/// `Fixed`); footers, endnotes and other containers stay unmeasured.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(super) enum StoryFlow {
    /// The main document body. splitPgBreakAndParaMark (Part 4 §14.8.3.38)
    /// is body-only normalization.
    MainBody {
        split_pg_break_and_para_mark: bool,
        /// Whether a paragraph holding only a page break keeps its mark as a
        /// paragraph of its own (Part 4 §14.8.3.38): splitPgBreakAndParaMark
        /// outside compatibility mode 15, which ignores it for such a
        /// paragraph (word-page-break-line-occupancy, #2505 r9 controls:
        /// mode 15 gives the same pages with and without the setting).
        lone_break_split_mark: bool,
        /// Whether the page under the body is white paper, the only ground
        /// `shading_over_auto_fill` (styles.rs) is measured on; see
        /// `page_background_is_white_paper`.
        white_paper: bool,
    },
    /// A header, footer, footnote or endnote story. `breaks_end_lines` is set
    /// for header and footnote stories (WORD_STORY_BREAK_LINE_ADVANCE in
    /// layout/line-compatibility.ts): a page or column break in one of their
    /// own unframed paragraphs becomes a textWrapping break.
    Fixed { breaks_end_lines: bool },
}

/// Whether the §17.2.1 page background leaves white paper under the body:
/// not shown (§17.15.1.26 `w:displayBackgroundShape` off), absent, or a
/// plain automatic or #FFFFFF `w:color` with no theme color, fill or drawing.
/// Word's docx-037 auto-fill pattern composites were measured only there.
pub(super) fn page_background_is_white_paper(
    display: bool,
    background: Option<roxmltree::Node>,
) -> bool {
    let Some(background) = background.filter(|_| display) else {
        return true;
    };
    !background.children().any(|child| child.is_element())
        && attr_w(background, "themeColor").is_none()
        && attr_w(background, "color").is_none_or(|color| {
            color.eq_ignore_ascii_case("auto") || color.eq_ignore_ascii_case("ffffff")
        })
}

impl Default for StoryFlow {
    fn default() -> Self {
        Self::MainBody {
            split_pg_break_and_para_mark: false,
            lone_break_split_mark: false,
            white_paper: true,
        }
    }
}

/// Cross-block semantic state for one WordprocessingML story. Complex fields
/// can span paragraphs (§17.16.18), and section ordinals are assigned in story
/// order, so neither belongs to a temporary per-block DOM arena.
#[derive(Default)]
pub(super) struct BodyParseCursor {
    pub(super) flow: StoryFlow,
    pub(super) field: FieldState,
    pub(super) section_ordinal: usize,
    pub(super) ref_leading_breaks: HashMap<String, String>,
    /// The main body's §17.6.5 character-grid delta of each section, indexed
    /// by `section_ordinal` (`section_character_grid_delta_pt`). Empty for a
    /// nested or fixed story, which keeps its host's scope.
    pub(super) section_character_deltas: Vec<f64>,
    /// word-page-break-line-occupancy: the raw source verdict of the block
    /// being parsed (`ProjectedBodyBlock::break_line_source`). Only the
    /// streamed main body sets it; elsewhere it stays `Unmeasured`, so no
    /// break line and no successor fact is given.
    pub(super) break_line_source: BreakLineSource,
    /// word-section-mark-page-break: `ProjectedBodyBlock::bare_tail` of the
    /// block being parsed, and whether the block before it ended in a page
    /// break that only its mark follows. False outside the streamed main body.
    pub(super) bare_tail: bool,
    pub(super) after_bare_break: bool,
    /// Bookmarks between the blocks, for the next paragraph
    /// (`DocParagraph::bookmarks_before`).
    pub(super) loose_bookmarks: Vec<String>,
}

impl BodyParseCursor {
    #[allow(clippy::too_many_arguments)]
    pub(super) fn parse_block(
        &mut self,
        child: roxmltree::Node,
        is_final_body_sect_pr: bool,
        style_map: &StyleMap,
        num_map: &mut NumberingMap,
        media_map: &HashMap<String, String>,
        chart_map: &ChartMap,
        rel_map: &HashMap<String, String>,
        theme: &ThemeColors,
        section_hf: &HashMap<roxmltree::NodeId, ResolvedSectionHf>,
        table_positioning_context: TablePositioningContext,
        table_sequence: Option<LogicalTableSequenceContext>,
        source_body_index: usize,
        diagnostics: Option<&mut Vec<ParseDiagnostic>>,
    ) -> Vec<BodyElement> {
        // A block belongs to the section its own or a later sectPr ends.
        let delta = self
            .section_character_deltas
            .get(self.section_ordinal)
            .copied();
        let parse = || {
            self.parse_section_block(
                child,
                is_final_body_sect_pr,
                style_map,
                num_map,
                media_map,
                chart_map,
                rel_map,
                theme,
                section_hf,
                table_positioning_context,
                table_sequence,
                source_body_index,
                diagnostics,
            )
        };
        match delta {
            Some(delta) => with_character_grid_delta(delta, parse),
            None => parse(),
        }
    }

    #[allow(clippy::too_many_arguments)]
    fn parse_section_block(
        &mut self,
        child: roxmltree::Node,
        is_final_body_sect_pr: bool,
        style_map: &StyleMap,
        num_map: &mut NumberingMap,
        media_map: &HashMap<String, String>,
        chart_map: &ChartMap,
        rel_map: &HashMap<String, String>,
        theme: &ThemeColors,
        section_hf: &HashMap<roxmltree::NodeId, ResolvedSectionHf>,
        table_positioning_context: TablePositioningContext,
        table_sequence: Option<LogicalTableSequenceContext>,
        source_body_index: usize,
        diagnostics: Option<&mut Vec<ParseDiagnostic>>,
    ) -> Vec<BodyElement> {
        let after_bare_break = std::mem::take(&mut self.after_bare_break);
        let mut output = Vec::new();
        let mut child_diagnostics = Vec::new();
        // Blocks are WordprocessingML elements by expanded name: a foreign
        // element with the same local name is none.
        let block_name = if is_w_ns(child.tag_name().namespace()) {
            child.tag_name().name()
        } else {
            ""
        };
        match block_name {
            "p" => {
                let starts_in_field = self.field.top().is_some();
                let mut parse = |paragraph| {
                    parse_paragraph_with_diagnostics(
                        paragraph,
                        style_map,
                        num_map,
                        media_map,
                        chart_map,
                        rel_map,
                        theme,
                        None,
                        &mut self.field,
                        &mut child_diagnostics,
                        // Headers, footers and notes are unmeasured for the
                        // auto-fill composite; only the main body paints it.
                        matches!(
                            self.flow,
                            StoryFlow::MainBody {
                                white_paper: true,
                                ..
                            }
                        ),
                        // Frame cancellation was measured on main-body
                        // paragraphs only (#2618 / #2626 C5, C9).
                        matches!(self.flow, StoryFlow::MainBody { .. }),
                    )
                };
                let mut result = parse(child);
                // The body blocks put the paragraphs after a style separator here.
                for rest in children_w(child, "p") {
                    result = join_separated_paragraph(result, parse(rest));
                }
                // Only breaks authored in this paragraph end lines, before
                // REF synthesis copies a bookmarked break into a field result.
                // Unmeasured containers keep the ignored break: a framed
                // paragraph (§17.18.4 ignores page breaks in frames), table
                // cells and text boxes, which are not parsed through this path.
                if self.flow
                    == (StoryFlow::Fixed {
                        breaks_end_lines: true,
                    })
                    && result.frame_pr.is_none()
                {
                    for run in &mut result.runs {
                        if let DocRun::Break { break_type, .. } = run {
                            if matches!(break_type, BreakType::Page | BreakType::Column) {
                                *break_type = BreakType::Line;
                            }
                        }
                    }
                }
                apply_matching_leading_break(&mut result, &self.ref_leading_breaks);
                let (split_pg_break_and_para_mark, lone_break_split_mark) = match self.flow {
                    StoryFlow::MainBody {
                        split_pg_break_and_para_mark,
                        lone_break_split_mark,
                        ..
                    } => (split_pg_break_and_para_mark, lone_break_split_mark),
                    // See StoryFlow: the paragraph stays whole, its page and
                    // column breaks inline, and a paragraph sectPr is ignored.
                    StoryFlow::Fixed { .. } => {
                        remove_rendered_page_hints(&mut result);
                        output.push(BodyElement::Paragraph(Box::new(result)));
                        return Self::commit_block(
                            output,
                            child_diagnostics,
                            source_body_index,
                            diagnostics,
                        );
                    }
                };
                // word-page-break-line-occupancy: whether this body paragraph
                // is a text paragraph measured after a break line: the raw
                // source scan found the successor of a break paragraph
                // holding only measured source, and no field (§17.16) is open
                // around it.
                result.measured_text = self.break_line_source == BreakLineSource::Successor
                    && !result.mark_vanish
                    && !result.mark_spec_vanish
                    && result.bidi != Some(true)
                    && !starts_in_field
                    && self.field.top().is_none();
                let break_source = self.break_line_source == BreakLineSource::BreakParagraph;
                // word-page-break-line-occupancy: a page break inside a field
                // result is unmeasured and keeps the earlier path. The field
                // state at the break itself counts: open when the paragraph
                // starts, opened or closed within it, or still open after it.
                let break_in_field = starts_in_field
                    || self.field.top().is_some()
                    || !result.complex_field_boundaries.is_empty();
                let lone_break = if result.runs.len() == 1 {
                    match &result.runs[0] {
                        DocRun::Break {
                            break_type: BreakType::Page,
                            ..
                        } => Some(BreakType::Page),
                        _ => None,
                    }
                } else {
                    None
                };
                let paragraph_sect_pr = body_block_section_properties(child);
                // The raw scan restricts text to preserved spaces. Require
                // surviving text too: run formatting can hide all of it.
                let spaces = self.break_line_source == BreakLineSource::SpaceBreakParagraph
                    && result
                        .runs
                        .iter()
                        .any(|run| matches!(run, DocRun::Text(t) if !t.text.is_empty()))
                    && matches!(
                        paragraph_sect_pr
                            .and_then(read_section_break_type)
                            .as_deref(),
                        None | Some("nextPage")
                    );
                // Keep the splitter's elements for spaces and layout-cache
                // hints (§17.3.1.20), including any trailing split mark.
                let mut break_line = if (break_source || spaces)
                    && !break_in_field
                    && !lone_break_split_mark
                    && result.runs.iter().any(|run| {
                        matches!(
                            run,
                            DocRun::Break {
                                break_type: BreakType::Page,
                                ..
                            }
                        )
                    }) {
                    page_break_line(&result, spaces).map(Box::new)
                } else {
                    None
                };
                // word-section-mark-page-break; a mark inside a field result
                // is unmeasured.
                let bare_tail = self.bare_tail && self.field.top().is_none();
                let mut push_section_break =
                    |output: &mut Vec<BodyElement>, line: Option<Box<DocParagraph>>| {
                        if let Some(sect_pr) = paragraph_sect_pr {
                            let mut element = section_break_element(
                                sect_pr,
                                section_hf,
                                format!("section:{}", self.section_ordinal),
                            );
                            if let BodyElement::SectionBreak {
                                break_line,
                                section_placement,
                                ..
                            } = &mut element
                            {
                                *break_line = line;
                                section_placement.ending_mark_alone = bare_tail
                                    && match output.as_slice() {
                                        [.., BodyElement::PageBreak { .. }] => true,
                                        [BodyElement::Paragraph(mark)] => {
                                            (after_bare_break || mark.page_break_before)
                                                && mark.frame_pr.is_none()
                                        }
                                        _ => false,
                                    };
                            }
                            output.push(element);
                            self.section_ordinal += 1;
                        }
                    };
                match lone_break {
                    Some(BreakType::Page) => {
                        // §17.6.17 + §17.18.77: sectPr on this paragraph is
                        // still the section terminator even when the paragraph's
                        // only run is normalized away as a hard break. A
                        // page-advancing section mark already provides the same
                        // physical transition, so retaining both would create a
                        // spurious blank page. `continuous` and `nextColumn` do
                        // not subsume the authored page break and therefore keep
                        // both events in source order, and so does a break
                        // whose own mark stands on the new page
                        // (word-section-mark-page-break).
                        let section_subsumes_page_break = !lone_break_split_mark
                            && paragraph_sect_pr.is_some_and(|sect_pr| {
                                !matches!(
                                    read_section_break_type(sect_pr).as_deref(),
                                    Some("continuous" | "nextColumn")
                                )
                            });
                        // word-page-break-line-occupancy: the break shares
                        // its line with its own paragraph mark, unless the
                        // mark is not shown (hidden or deleted: the paragraph
                        // joins the next one) or goes to a paragraph of its
                        // own (§14.8.3.38 before mode 15). Unmeasured and
                        // kept as before: a frame, and a break inside a field.
                        // The elements stay as before; the line is a fact
                        // layout may decline (it then keeps the earlier path).
                        if !section_subsumes_page_break {
                            // Mode 15 retains the split mark in the model;
                            // layout drops it only where it places the line.
                            let break_line_split_mark = (split_pg_break_and_para_mark
                                && break_line.is_some())
                            .then_some(true);
                            output.push(BodyElement::PageBreak {
                                origin: Some(PageBreakOrigin::Authored),
                                parity: None,
                                same_paragraph_as_previous: None,
                                page_break_before: None,
                                break_line: break_line.take(),
                                break_line_split_mark,
                            });
                            // §14.8.3.38: retain the mark only when the page
                            // break is not subsumed by the section transition.
                            if split_pg_break_and_para_mark {
                                result.runs.clear();
                                output.push(BodyElement::Paragraph(Box::new(result)));
                            }
                        }
                        // A subsumed break keeps its line on the section
                        // start that stands for it.
                        push_section_break(&mut output, break_line);
                    }
                    _ => {
                        let mut leading_line = if starts_in_field {
                            None
                        } else {
                            leading_column_break_line(child, &result, style_map, theme)
                                .map(Box::new)
                        };
                        // WORD_COLUMN_BREAK_MARK_NEXT_COLUMN: the shared splitter
                        // and the outgoing line preserve separate line ownership.
                        // Floating objects behind the last break:
                        // word-anchor-after-terminal-page-break.
                        let pieces =
                            split_para_on_page_breaks(result, split_pg_break_and_para_mark);
                        if let Some(line) = break_line.as_mut() {
                            // pageBreakBefore keeps its own transition here.
                            if pieces
                                .iter()
                                .any(|piece| matches!(piece, ParaPiece::PageBreakBefore))
                            {
                                line.page_break_before = false;
                            }
                        }
                        let mut pieces = pieces.into_iter().peekable();
                        while let Some(piece) = pieces.next() {
                            match piece {
                                ParaPiece::Para(paragraph) => {
                                    output.push(BodyElement::Paragraph(Box::new(paragraph)))
                                }
                                ParaPiece::PageBreak {
                                    same_paragraph_as_previous,
                                } => {
                                    let break_line = break_line.take();
                                    let break_line_split_mark = (break_line.is_some()
                                        && matches!(pieces.peek(), Some(ParaPiece::Para(_))))
                                    .then_some(true);
                                    output.push(BodyElement::PageBreak {
                                        origin: Some(PageBreakOrigin::Authored),
                                        parity: None,
                                        same_paragraph_as_previous: same_paragraph_as_previous
                                            .then_some(true),
                                        page_break_before: None,
                                        break_line,
                                        break_line_split_mark,
                                    })
                                }
                                ParaPiece::PageBreakBefore => output.push(BodyElement::PageBreak {
                                    origin: Some(PageBreakOrigin::Authored),
                                    parity: None,
                                    same_paragraph_as_previous: None,
                                    page_break_before: Some(true),
                                    break_line: None,
                                    break_line_split_mark: None,
                                }),
                                ParaPiece::ColumnBreak => output.push(BodyElement::ColumnBreak {
                                    leading_line: leading_line.take(),
                                }),
                            }
                        }
                        push_section_break(&mut output, None);
                    }
                }
                self.after_bare_break =
                    bare_tail && matches!(output.last(), Some(BodyElement::PageBreak { .. }));
            }
            "tbl" if table_has_rows(child) => {
                let table = parse_table_with_diagnostics(
                    child,
                    style_map,
                    num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    DepthGuard::root(),
                    table_positioning_context,
                    table_sequence
                        .unwrap_or_else(|| LogicalTableSequenceContext::standalone(child)),
                    &mut child_diagnostics,
                );
                output.push(BodyElement::Table(Box::new(table)));
            }
            "sectPr" if !is_final_body_sect_pr && !matches!(self.flow, StoryFlow::Fixed { .. }) => {
                output.push(section_break_element(
                    child,
                    section_hf,
                    format!("section:{}", self.section_ordinal),
                ));
                self.section_ordinal += 1;
            }
            "bookmarkStart" => self.loose_bookmarks.extend(attr_w(child, "name")),
            _ => {}
        }
        crate::loose_bookmarks::attach(&mut self.loose_bookmarks, &mut output);
        Self::commit_block(output, child_diagnostics, source_body_index, diagnostics)
    }

    fn commit_block(
        output: Vec<BodyElement>,
        child_diagnostics: Vec<PendingParseDiagnostic>,
        source_body_index: usize,
        diagnostics: Option<&mut Vec<ParseDiagnostic>>,
    ) -> Vec<BodyElement> {
        if !output.is_empty() {
            if let Some(diagnostics) = diagnostics {
                commit_pending_parse_diagnostics(
                    child_diagnostics,
                    &[source_body_index],
                    diagnostics,
                );
            }
        }
        output
    }
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_body_elements_in_story(
    body_node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    section_hf: &HashMap<roxmltree::NodeId, ResolvedSectionHf>,
    table_positioning_context: TablePositioningContext,
    diagnostics: Option<&mut Vec<ParseDiagnostic>>,
    flow: StoryFlow,
) -> Vec<BodyElement> {
    // A story nested in another (a text box, a table cell's content) shares
    // its host's shape types; an outermost story indexes its own.
    let parse = || {
        parse_story_body_elements(
            body_node,
            style_map,
            num_map,
            media_map,
            chart_map,
            rel_map,
            theme,
            section_hf,
            table_positioning_context,
            diagnostics,
            flow,
            Vec::new(),
        )
    };
    if vml_shape_types_active() {
        parse()
    } else {
        with_story_facts(body_node, parse)
    }
}

#[allow(clippy::too_many_arguments)]
fn parse_story_body_elements(
    body_node: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    section_hf: &HashMap<roxmltree::NodeId, ResolvedSectionHf>,
    table_positioning_context: TablePositioningContext,
    mut diagnostics: Option<&mut Vec<ParseDiagnostic>>,
    flow: StoryFlow,
    section_character_deltas: Vec<f64>,
) -> Vec<BodyElement> {
    let mut body: Vec<BodyElement> = Vec::new();
    let mut cursor = BodyParseCursor {
        flow,
        section_character_deltas,
        ..BodyParseCursor::default()
    };
    // The body-level sectPr (the last element) defines the final section and
    // is not a page break. Mid-body sectPrs (nested in pPr) DO imply a page break.
    // The walk also flags the end of any "Cover Pages" building block so the
    // cover gets its own page (see body_children_with_cover_breaks).
    let body_children = body_children_with_cover_breaks(body_node);
    let body_level_sect_pr = body_children
        .iter()
        .last()
        .map(|(n, _)| *n)
        .filter(|n| n.tag_name().name() == "sectPr");
    let body_level_sect_id = body_level_sect_pr.map(|n| n.id());

    // Positions in `body` of the synthetic page breaks emitted for Cover Pages
    // building blocks (§17.5.2), so a redundant one can be dropped post-pass (see
    // below) when the cover is already followed by a page-advancing construct.
    let mut cover_break_positions: Vec<usize> = Vec::new();

    // The monolithic API and pull cursor apply the same bounded REF rule.
    // Only requested target text survives this scan, never bookmarked run trees.
    let mut ref_instructions = RefInstructionCollector::default();
    for (child, _) in &body_children {
        ref_instructions.observe(*child);
    }
    let mut ref_budget_exceeded = ref_instructions.budget_exceeded;
    if !ref_instructions.targets.is_empty() {
        let mut collector = LeadingBreakCollector::new(&ref_instructions.targets);
        for (child, _) in &body_children {
            collector.observe(*child);
        }
        ref_budget_exceeded |= collector.budget_exceeded;
        cursor.ref_leading_breaks = collector.finish();
    }
    if ref_budget_exceeded {
        if let Some(diagnostics) = diagnostics.as_deref_mut() {
            push_parse_diagnostic(
                diagnostics,
                PARSE_DIAGNOSTIC_CODE_REF_BOOKMARK_RESOURCE_LIMIT,
                PARSE_DIAGNOSTIC_SEVERITY_REF_BOOKMARK_RESOURCE_LIMIT,
                &[],
            );
        }
    }

    let logical_table_sequences =
        logical_table_sequence_contexts(&body_children, style_map, table_positioning_context);

    for (child, cover_break_after) in body_children {
        let source_body_index = body.len();
        body.extend(cursor.parse_block(
            child,
            Some(child.id()) == body_level_sect_id,
            style_map,
            num_map,
            media_map,
            chart_map,
            rel_map,
            theme,
            section_hf,
            table_positioning_context,
            logical_table_sequences.get(&child.id()).copied(),
            source_body_index,
            diagnostics.as_deref_mut(),
        ));
        // ECMA-376 §17.5.2: a "Cover Pages" building block occupies its own page
        // in Word — the following content (even a "continuous" section) starts on
        // the next page. Emit the page break after the cover's content.
        // Fixed stories start no page (see StoryFlow).
        if cover_break_after && !matches!(cursor.flow, StoryFlow::Fixed { .. }) {
            cover_break_positions.push(body.len());
            body.push(BodyElement::PageBreak {
                origin: Some(PageBreakOrigin::CoverPageSynthetic),
                parity: None,
                same_paragraph_as_previous: None,
                page_break_before: None,
                break_line: None,
                break_line_split_mark: None,
            });
        }
    }

    apply_cover_page_breaks(body, cover_break_positions, diagnostics)
}
