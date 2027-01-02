//! Footnotes, endnotes, their separators and their numbering (ECMA-376 §17.11).
use super::*;

/// ECMA-376 §17.11.3/.9: document-wide lists select special endnote/footnote
/// stories. Keep the ID spaces separate and parser-local.
#[derive(Default)]
pub(super) struct SpecialNoteReferences {
    pub(super) footnotes: HashSet<String>,
    pub(super) endnotes: HashSet<String>,
}

/// Parse word/footnotes.xml or word/endnotes.xml into a list of notes, each
/// carrying its full block-level content (ECMA-376 §17.11.2 / §17.11.10).
/// Retains the selected separator and continuation separator separately
/// from numbered notes, excluding all selected or typed special notes.
/// Note content is parsed with the document's styles + numbering so the
/// FootnoteText/EndnoteText style and the `<w:footnoteRef/>` auto-number marker
/// resolve correctly; the note part's own relationships supply media.
#[allow(clippy::too_many_arguments)]
pub(super) fn parse_notes(
    zip: &mut Zip,
    path: &str,
    element_name: &str,
    revision_view: &RevisionView,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    theme: &ThemeColors,
    special_references: &HashSet<String>,
    diagnostics: &mut Vec<ParseDiagnostic>,
) -> (Vec<crate::types::DocxNote>, SelectedNoteSeparators) {
    let Ok(xml) = read_zip_string(zip, path) else {
        return Default::default();
    };
    // The two notes parts are told apart by their stories.
    let xml = revision_view.story_part(xml, 1);

    // Per-part rels for media (e.g. an image inside a footnote). The part lives
    // at e.g. word/footnotes.xml, so its rels are word/_rels/footnotes.xml.rels
    // and their targets resolve against the note part (Part 2 §6.5.2.3).
    let rels_xml = read_zip_string(zip, &relationship_part_path(path)).unwrap_or_default();
    let local_rel_map = parse_rels(&rels_xml);
    let local_relationships = parse_opc_rels(&rels_xml);
    let local_media_map = load_media_map(zip, &local_relationships, path);
    let local_chart_map = load_chart_map(zip, &local_relationships, path, theme);

    let Ok(doc) = parse_guarded(&xml) else {
        return Default::default();
    };
    let mut out = Vec::new();
    let mut selected_stories = SelectedNoteSeparators::default();
    let (mut separator, mut continuation_separator) = (None, None);
    // §17.18.33 continuationNotice (footnotes only): the story of that type
    // listed in the note properties (§17.11.3/.9), else the typed story with
    // the conventional id 1. Whether Word prints an unlisted one, as it does
    // no unlisted separator, is not measured.
    let mut continuation_notice: Option<(roxmltree::Node<'_, '_>, bool)> = None;
    for n in doc.descendants().filter(|n| {
        n.is_element() && is_w_ns(n.tag_name().namespace()) && n.tag_name().name() == element_name
    }) {
        let id = attr_w(n, "id").unwrap_or_default();
        // ECMA-376 §17.11.18 ST_FtnEdn — skip reserved special notes. They are
        // tagged `w:type` (separator / continuationSeparator / continuationNotice)
        // and conventionally use ids -1 / 0.
        let note_type = attr_w(n, "type");
        let is_special = matches!(
            note_type.as_deref(),
            Some("separator") | Some("continuationSeparator") | Some("continuationNotice")
        );
        let role = match note_type.as_deref() {
            Some("separator") => Some(&mut separator),
            Some("continuationSeparator") => Some(&mut continuation_separator),
            None if id == "-1" => Some(&mut separator),
            _ => None,
        };
        if element_name == "footnote" && note_type.as_deref() == Some("continuationNotice") {
            let value = note_id_value(&id);
            let listed = value.is_some_and(|value| special_references.contains(&value));
            let implicit = id == "1";
            if (listed || implicit)
                && continuation_notice.is_none_or(|(_, kept_listed)| listed && !kept_listed)
            {
                continuation_notice = Some((n, listed));
            }
        }
        let mut selected = false;
        if let Some(slot) = role {
            // ECMA-376 §17.11.3/.9 lists special stories by ID; another one is
            // not used (word-note-separator-geometry).
            if note_id_value(&id).is_some_and(|value| special_references.contains(&value)) {
                selected = true;
                *slot = Some(n);
            }
        }
        // §17.18.33: a normal note may use any ID, including 0 (§17.11.10).
        if id.is_empty() || is_special || selected {
            continue;
        }
        // Footnote/endnote bodies carry no nested sections; pass an empty map.
        let mut local_diagnostics = Vec::new();
        let content = parse_body_elements_in_story(
            n,
            style_map,
            num_map,
            &local_media_map,
            &local_chart_map,
            &local_rel_map,
            theme,
            &HashMap::new(),
            TablePositioningContext::IgnoredStory,
            Some(&mut local_diagnostics),
            StoryFlow::Fixed {
                breaks_end_lines: element_name == "footnote",
            },
        );
        commit_story_diagnostics(local_diagnostics, diagnostics);
        let mut content = content;
        let mut taken = Vec::new();
        take_note_vml_shapes(&mut content, element_name, &mut taken);
        if !taken.is_empty() {
            let origins = taken.iter().map(|(_, _, own)| *own).collect();
            let (runs, revisions): (Vec<_>, Vec<_>) = taken
                .into_iter()
                .map(|(run, revision, _)| (run, revision))
                .unzip();
            let run_revisions = if revisions.iter().any(Option::is_some) {
                revisions
            } else {
                Vec::new()
            };
            selected_stories
                .note_shapes
                .push(crate::types::NoteShapeGroupWire {
                    kind: element_name.to_string(),
                    id: id.clone(),
                    runs,
                    run_revisions,
                    origins,
                });
        }
        out.push(crate::types::DocxNote { id, content });
    }
    // A missing or unlisted role takes a Normal-style default line, without Normal's
    // space after. A continuation without a selected story takes the full mark.
    let mut story = |node: Option<roxmltree::Node<'_, '_>>, default_mark: &str| {
        let xml;
        let doc;
        let synthesized = node.is_none();
        let node = if let Some(node) = node {
            node
        } else {
            xml = format!(
                r#"<w:{element_name} xmlns:w="{}"><w:p><w:pPr><w:spacing w:after="0" w:afterAutospacing="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:{default_mark}/></w:r></w:p></w:{element_name}>"#,
                ooxml_common::ns::wordprocessingml::TRANSITIONAL
            );
            let Ok(parsed) = parse_guarded(&xml) else {
                return (None, None);
            };
            doc = parsed;
            doc.root_element()
        };
        selected_note_separator_story(
            node,
            style_map,
            num_map,
            &local_media_map,
            &local_chart_map,
            &local_rel_map,
            theme,
            synthesized,
        )
        .map_or_else(
            || {
                let mark = (!synthesized)
                    .then(|| {
                        reserved_note_separator_mark(node)
                            .or_else(|| authored_note_separator_mark(node))
                    })
                    .flatten();
                (mark, None)
            },
            |(mark, paragraphs)| (Some(mark), Some(paragraphs)),
        )
    };
    (selected_stories.separator, selected_stories.separator_story) = story(separator, "separator");
    (
        selected_stories.continuation_separator,
        selected_stories.continuation_separator_story,
    ) = story(continuation_separator, "continuationSeparator");
    // word-note-separator-geometry: Word uses the ordinary separator for
    // continued footnotes with an unlisted role or a bare continuation mark.
    // The listed Windows control with a plain caption after the mark also
    // uses the ordinary story. Richer listed stories keep their own role.
    // The notice is a note body like any other: its paragraphs keep their
    // style cascade and content. Block content other than paragraphs is not
    // represented (no notice is printed then).
    selected_stories.continuation_notice_story = continuation_notice.and_then(|(node, _)| {
        let content = num_map.with_isolated_counters(|num_map| {
            parse_body_elements_in_story(
                node,
                style_map,
                num_map,
                &local_media_map,
                &local_chart_map,
                &local_rel_map,
                theme,
                &HashMap::new(),
                TablePositioningContext::IgnoredStory,
                None,
                StoryFlow::Fixed {
                    breaks_end_lines: false,
                },
            )
        });
        let paragraphs: Option<Vec<DocParagraph>> = content
            .into_iter()
            .map(|element| match element {
                BodyElement::Paragraph(paragraph) => Some(*paragraph),
                _ => None,
            })
            .collect();
        paragraphs.filter(|paragraphs| !paragraphs.is_empty())
    });
    selected_stories.footnote_continuation_uses_separator = element_name == "footnote"
        && continuation_separator.is_none_or(is_plain_footnote_continuation_story);
    (out, selected_stories)
}

fn is_plain_footnote_continuation_story(node: roxmltree::Node<'_, '_>) -> bool {
    let named = |node: roxmltree::Node<'_, '_>, name| {
        is_w_ns(node.tag_name().namespace()) && node.tag_name().name() == name
    };
    let mut blocks = node.children().filter(roxmltree::Node::is_element);
    let Some(paragraph) = blocks.next() else {
        return false;
    };
    if !named(paragraph, "p") || blocks.next().is_some() {
        return false;
    }
    let mut runs = paragraph.children().filter(roxmltree::Node::is_element);
    let Some(marker_run) = runs.next() else {
        return false;
    };
    let mut marker = marker_run.children().filter(roxmltree::Node::is_element);
    named(marker_run, "r")
        && marker
            .next()
            .is_some_and(|node| named(node, "continuationSeparator"))
        && marker.next().is_none()
        && runs.all(|run| {
            named(run, "r")
                && run
                    .children()
                    .filter(roxmltree::Node::is_element)
                    .all(|child| named(child, "t"))
        })
}

/// Whether a run is an absolutely positioned VML drawing (shape, picture or
/// group): its anchor acquisition comes from the VML style.
fn is_absolute_vml_drawing(run: &DocRun) -> bool {
    let acquisition = match run {
        DocRun::Shape(shape) if !shape.inline => shape.anchor_acquisition.as_ref(),
        DocRun::Image(image) if image.anchor => image.anchor_acquisition.as_ref(),
        _ => None,
    };
    acquisition.is_some_and(|facts| facts.occurrence_id.starts_with("vml-anchor-"))
}

/// A run moved out of a note, its revision and where it was authored, in a
/// part that names its sources.
type TakenRun = (DocRun, Option<RunRevision>, Option<Option<SourcePart>>);

/// word-note-vml-host-paragraph: move every absolutely positioned VML
/// drawing of a note (with the anchor host character emitted before it) out
/// of the note's paragraphs, table cells included. The moved occurrence ids
/// name the note part, so shapes at the same offset of the footnote and
/// endnote parts stay distinct in their one host paragraph.
fn take_note_vml_shapes(content: &mut [BodyElement], part: &str, taken: &mut Vec<TakenRun>) {
    fn part_id(id: &str, part: &str) -> String {
        match id.strip_prefix("vml-anchor-") {
            Some(rest) => format!("vml-anchor-{part}-{rest}"),
            None => id.to_string(),
        }
    }
    fn rename(run: &mut DocRun, part: &str) {
        match run {
            DocRun::Shape(shape) => {
                if let Some(acquisition) = shape.anchor_acquisition.as_mut() {
                    acquisition.occurrence_id = part_id(&acquisition.occurrence_id, part);
                }
            }
            DocRun::Image(image) => {
                if let Some(acquisition) = image.anchor_acquisition.as_mut() {
                    acquisition.occurrence_id = part_id(&acquisition.occurrence_id, part);
                }
            }
            DocRun::AnchorHost(host) => {
                if let Some(id) = host.anchor_occurrence_id.as_mut() {
                    *id = part_id(id, part);
                }
            }
            _ => {}
        }
    }
    /// Moves the paragraph's absolute VML drawings (with the anchor host
    /// character right before each) into `taken`, with their run revisions,
    /// and re-indexes the run-indexed ranges left behind (comment marks,
    /// complex-field boundaries, run revisions) onto the remaining runs.
    fn take_runs(paragraph: &mut DocParagraph, part: &str, taken: &mut Vec<TakenRun>) {
        if !paragraph.runs.iter().any(is_absolute_vml_drawing) {
            return;
        }
        let runs = std::mem::take(&mut paragraph.runs);
        let mut moved = vec![false; runs.len()];
        for (index, run) in runs.iter().enumerate() {
            if is_absolute_vml_drawing(run) {
                moved[index] = true;
                if index > 0 && matches!(runs[index - 1], DocRun::AnchorHost(_)) {
                    moved[index - 1] = true;
                }
            }
        }
        // kept_before[p]: the remaining runs before old run position p.
        let mut kept_before = Vec::with_capacity(runs.len() + 1);
        let mut count = 0usize;
        for flag in &moved {
            kept_before.push(count);
            if !flag {
                count += 1;
            }
        }
        kept_before.push(count);
        let revisions = std::mem::take(&mut paragraph.run_revisions);
        let had_revisions = !revisions.is_empty();
        let mut kept_revisions = Vec::new();
        for (index, run) in runs.into_iter().enumerate() {
            let revision = revisions.get(index).cloned().flatten();
            if moved[index] {
                let mut run = run;
                if let DocRun::AnchorHost(host) = &mut run {
                    // The host paragraph's line is its Normal mark's: the
                    // moved anchor character keeps no East Asian face.
                    host.font_family_east_asia = None;
                }
                rename(&mut run, part);
                let own = paragraph.origin.as_ref().map(|origin| {
                    let mut own = origin.runs.iter().filter(|own| own.run as usize == index);
                    own.next().and_then(|own| own.source)
                });
                taken.push((run, revision, own));
            } else {
                paragraph.runs.push(run);
                kept_revisions.push(revision);
            }
        }
        if had_revisions {
            paragraph.run_revisions = kept_revisions;
        }
        if let Some(origin) = &mut paragraph.origin {
            origin.renumber(|run| (!moved[run]).then(|| kept_before[run]));
        }
        let remap = |index: usize| kept_before[index.min(kept_before.len() - 1)];
        for mark in &mut paragraph.comment_marks {
            mark.run_index = remap(mark.run_index as usize) as u32;
        }
        for boundary in &mut paragraph.complex_field_boundaries {
            boundary.run_index = remap(boundary.run_index);
        }
    }
    fn take_cells(table: &mut DocTable, part: &str, taken: &mut Vec<TakenRun>) {
        for row in &mut table.rows {
            for cell in &mut row.cells {
                for element in &mut cell.content {
                    match element {
                        CellElement::Paragraph(paragraph) => take_runs(paragraph, part, taken),
                        CellElement::Table(table) => take_cells(table, part, taken),
                    }
                }
            }
        }
    }
    for element in content {
        match element {
            BodyElement::Paragraph(paragraph) => take_runs(paragraph, part, taken),
            BodyElement::Table(table) => take_cells(table, part, taken),
            _ => {}
        }
    }
}

/// Selected separator stories and extracted shape groups of one note part.
/// Supported separator paragraphs retain their effective properties.
#[derive(Default)]
pub(super) struct SelectedNoteSeparators {
    /// word-note-vml-host-paragraph: absolutely positioned VML shapes taken
    /// out of the part's notes, with their anchor host characters.
    pub(super) note_shapes: Vec<crate::types::NoteShapeGroupWire>,
    pub(super) separator: Option<crate::types::NoteSeparatorMark>,
    pub(super) continuation_separator: Option<crate::types::NoteSeparatorMark>,
    pub(super) separator_story: Option<Vec<DocParagraph>>,
    pub(super) continuation_separator_story: Option<Vec<DocParagraph>>,
    /// The `continuationNotice` story's paragraphs (§17.18.33).
    pub(super) continuation_notice_story: Option<Vec<DocParagraph>>,
    pub(super) footnote_continuation_uses_separator: bool,
}

/// Keeps the runs `keep` accepts and re-indexes the paragraph's run-indexed
/// ranges (run revisions, comment marks, complex-field boundaries) onto them.
fn retain_paragraph_runs(
    paragraph: &mut DocParagraph,
    keep: impl Fn(&DocRun, Option<&RunRevision>) -> bool,
) {
    let runs = std::mem::take(&mut paragraph.runs);
    let revisions = std::mem::take(&mut paragraph.run_revisions);
    let had_revisions = !revisions.is_empty();
    let mut kept_before = Vec::with_capacity(runs.len() + 1);
    let mut kept_revisions = Vec::new();
    for (index, run) in runs.into_iter().enumerate() {
        kept_before.push(paragraph.runs.len());
        let revision = revisions.get(index).cloned().flatten();
        if keep(&run, revision.as_ref()) {
            paragraph.runs.push(run);
            kept_revisions.push(revision);
        }
    }
    kept_before.push(paragraph.runs.len());
    if had_revisions {
        paragraph.run_revisions = kept_revisions;
    }
    let remap = |index: usize| kept_before[index.min(kept_before.len() - 1)];
    for mark in &mut paragraph.comment_marks {
        mark.run_index = remap(mark.run_index as usize) as u32;
    }
    for boundary in &mut paragraph.complex_field_boundaries {
        boundary.run_index = remap(boundary.run_index);
    }
}

thread_local! {
    /// Set while a listed separator story is parsed: only there does a
    /// §17.11.23/§17.11.1 marker become a marker run.
    pub(super) static PARSING_SEPARATOR_STORY: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
    /// The marker runs parsed for the current separator story, in order: the
    /// marker kind (`separator` or `continuationSeparator`) and whether its
    /// run is a deletion or move away (§17.13.5), which leaves the story.
    pub(super) static PARSED_SEPARATOR_MARKERS: std::cell::RefCell<Vec<(&'static str, bool)>> =
        const { std::cell::RefCell::new(Vec::new()) };
}

/// A listed separator story (§17.11.3/.9), parsed like any note body: the
/// story parser unwraps content controls, selects markup-compatibility
/// choices, applies revisions and hidden text and skips range markup, and its
/// §17.11.23/§17.11.1 marker becomes an empty marker run
/// (`note_separator_marker`) in place. Representability is then decided on
/// the parsed paragraphs: each keeps its effective properties (style cascade,
/// §17.3.1.33 spacing, line rule, borders and shading) so layout measures the
/// band from them. Kept: text, fields, line breaks and inline pictures, with
/// at most one surviving marker (a story without one draws no rule, mark
/// None); an empty paragraph whose mark is hidden is skipped. Not represented
/// (the story stays absent and the default rule applies): tables and other
/// block content, numbered or framed paragraphs, and other run content.
#[allow(clippy::too_many_arguments)]
fn selected_note_separator_story(
    note: roxmltree::Node<'_, '_>,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    // The default story is the application's own paragraph: Normal's
    // paragraph ink, numbering and frame do not apply to it.
    synthesized: bool,
) -> Option<(crate::types::NoteSeparatorMark, Vec<DocParagraph>)> {
    use crate::types::NoteSeparatorMark;
    // Scratch list counters: a story that falls back must not advance the
    // lists the notes share (a supported one holds no numbered paragraph).
    PARSED_SEPARATOR_MARKERS.with(|markers| markers.borrow_mut().clear());
    PARSING_SEPARATOR_STORY.with(|flag| flag.set(true));
    let content = num_map.with_isolated_counters(|num_map| {
        parse_body_elements_in_story(
            note,
            style_map,
            num_map,
            media_map,
            chart_map,
            rel_map,
            theme,
            &HashMap::new(),
            TablePositioningContext::IgnoredStory,
            None,
            StoryFlow::Fixed {
                breaks_end_lines: false,
            },
        )
    });
    PARSING_SEPARATOR_STORY.with(|flag| flag.set(false));
    let kinds: Vec<&'static str> = PARSED_SEPARATOR_MARKERS
        .with(|markers| std::mem::take(&mut *markers.borrow_mut()))
        .into_iter()
        .filter(|(_, omitted)| !omitted)
        .map(|(kind, _)| kind)
        .collect();
    if kinds.len() > 1 {
        return None;
    }
    let mut paragraphs = Vec::with_capacity(content.len());
    for element in content {
        let BodyElement::Paragraph(parsed) = element else {
            return None;
        };
        let mut parsed = *parsed;
        // §17.3.1.20: a saved page-break hint is no content of the story,
        // and the story shows its final text: deleted and moved-away runs
        // (§17.13.5) leave it.
        retain_paragraph_runs(&mut parsed, |run, revision| {
            !matches!(
                run,
                DocRun::Break {
                    break_type: BreakType::RenderedPage,
                    ..
                }
            ) && !revision
                .is_some_and(|revision| matches!(revision.kind.as_str(), "deletion" | "moveFrom"))
        });
        if synthesized {
            parsed.numbering = None;
            parsed.frame_pr = None;
            parsed.borders = None;
            parsed.shading = None;
        }
        let representable = parsed.runs.iter().all(|run| {
            matches!(
                run,
                DocRun::Text(_)
                    | DocRun::Field(_)
                    | DocRun::Break {
                        break_type: BreakType::Line,
                        ..
                    }
            ) || matches!(run, DocRun::Image(image) if !image.anchor)
                // An inline VML picture.
                || matches!(run, DocRun::Shape(shape) if shape.inline
                    && shape.vml_picture.is_some()
                    && shape.text_blocks.is_empty()
                    && shape.text_box_content.is_empty())
        });
        // A hidden mark (§17.3.2.41 on the paragraph mark) hides only the
        // mark: visible runs keep their line. An empty paragraph whose mark
        // is hidden shows nothing and is skipped.
        if parsed.mark_vanish && parsed.runs.is_empty() {
            continue;
        }
        if !representable || parsed.numbering.is_some() || parsed.frame_pr.is_some() {
            return None;
        }
        paragraphs.push(parsed);
    }
    if paragraphs.is_empty() {
        return None;
    }
    let marked = paragraphs
        .iter()
        .flat_map(|paragraph| &paragraph.runs)
        .filter(|run| matches!(run, DocRun::Text(text) if text.note_separator_marker))
        .count();
    // Every surviving marker is one marker run of the parsed story.
    if marked != kinds.len() {
        return None;
    }
    let mark = match kinds.first() {
        Some(&"separator") => NoteSeparatorMark::Short,
        Some(_) => NoteSeparatorMark::Full,
        None => NoteSeparatorMark::None,
    };
    Some((mark, paragraphs))
}

fn is_empty_note_separator(note: roxmltree::Node<'_, '_>) -> bool {
    let mut content = note.children().filter(|child| child.is_element());
    matches!(content.next(), Some(paragraph)
        if is_w_ns(paragraph.tag_name().namespace())
            && paragraph.tag_name().name() == "p"
            && !paragraph.children().any(|child| child.is_element()))
        && content.next().is_none()
}

/// ECMA-376 §17.11.1/.23 define full/partial-width reserved marks. Preserve
/// only a bare paragraph or a single marker run; authored text, borders,
/// multiple paragraphs and formatting require retained separator-story layout
/// rather than guessing its geometry. `none` is the same bare-empty Office
/// observation already used for ordinary separator stories.
/// These are WordprocessingML expanded names: foreign elements with the same
/// local name cannot define a special story or suppress the default rule.
fn reserved_note_separator_mark(
    note: roxmltree::Node<'_, '_>,
) -> Option<crate::types::NoteSeparatorMark> {
    use crate::types::NoteSeparatorMark;
    if is_empty_note_separator(note) {
        return Some(NoteSeparatorMark::None);
    }
    let mut blocks = note.children().filter(|child| child.is_element());
    let paragraph = blocks.next()?;
    if !is_w_ns(paragraph.tag_name().namespace())
        || paragraph.tag_name().name() != "p"
        || blocks.next().is_some()
    {
        return None;
    }
    let mut runs = paragraph.children().filter(|child| child.is_element());
    let run = runs.next()?;
    if !is_w_ns(run.tag_name().namespace()) || run.tag_name().name() != "r" || runs.next().is_some()
    {
        return None;
    }
    let mut marks = run.children().filter(|child| child.is_element());
    let mark = marks.next()?;
    if !is_w_ns(mark.tag_name().namespace()) || marks.next().is_some() {
        return None;
    }
    match mark.tag_name().name() {
        "separator" => Some(NoteSeparatorMark::Short),
        "continuationSeparator" => Some(NoteSeparatorMark::Full),
        _ => None,
    }
}

/// The marker kind of a listed story this projection cannot otherwise
/// represent (authored text, borders, several runs): its one
/// WordprocessingML `w:separator` or `w:continuationSeparator` element
/// (§17.11.23 / §17.11.1), so the rule keeps its authored width.
fn authored_note_separator_mark(
    note: roxmltree::Node<'_, '_>,
) -> Option<crate::types::NoteSeparatorMark> {
    use crate::types::NoteSeparatorMark;
    let is_w = |node: Option<roxmltree::Node<'_, '_>>, name: &str| {
        node.is_some_and(|node| {
            is_w_ns(node.tag_name().namespace()) && node.tag_name().name() == name
        })
    };
    // Only a marker of a run of one of the story's own paragraphs counts.
    let mut marks = note.descendants().filter(|node| {
        let run = node.parent();
        let paragraph = run.and_then(|run| run.parent());
        node.is_element()
            && is_w_ns(node.tag_name().namespace())
            && matches!(
                node.tag_name().name(),
                "separator" | "continuationSeparator"
            )
            && is_w(run, "r")
            && is_w(paragraph, "p")
            && paragraph.and_then(|paragraph| paragraph.parent()) == Some(note)
    });
    let mark = marks.next()?;
    if marks.next().is_some() {
        return None;
    }
    Some(if mark.tag_name().name() == "separator" {
        NoteSeparatorMark::Short
    } else {
        NoteSeparatorMark::Full
    })
}

/// IDs have ST_DecimalNumber value semantics, including signed/zero-padded
/// lexical forms. Reuse its lexical validation without imposing a machine
/// integer limit on XML Schema's unbounded integer identifier space.
pub(super) fn note_id_value(value: &str) -> Option<String> {
    let lexical = valid_decimal_number(value)?;
    let digits = lexical
        .trim_start_matches(['-', '+'])
        .trim_start_matches('0');
    Some(if digits.is_empty() {
        "0".to_string()
    } else if lexical.starts_with('-') {
        format!("-{digits}")
    } else {
        digits.to_string()
    })
}

/// Numbering facts of a footnote or endnote properties element (§17.11.4/.5/
/// .11/.12): numFmt (§17.11.17/.18, with its `format` pattern when `custom`),
/// numStart (§17.11.20, an unparsable value is absent) and numRestart
/// (§17.11.19). A numFmt inside `mc:AlternateContent` takes the branch a
/// consumer that understands WordprocessingML 2010 selects (Part 3 §10.2).
pub(super) fn note_numbering_wire(
    properties: roxmltree::Node,
) -> Option<crate::types::NoteNumberingWire> {
    let understood = |namespace: &str| {
        crate::document_projector::docx_understands_namespace(namespace)
            || namespace == crate::xml_util::W14_NS
    };
    let num_fmt = properties
        .children()
        .filter(|node| node.is_element())
        .find_map(|node| {
            if is_w_ns(node.tag_name().namespace()) && node.tag_name().name() == "numFmt" {
                return Some(node);
            }
            if node.tag_name().namespace() == Some(ooxml_common::bounded_xml::MCE_NS)
                && node.tag_name().name() == "AlternateContent"
            {
                return ooxml_common::mce::select_alternate_content(node, &understood)
                    .and_then(|branch| child_w(branch, "numFmt"));
            }
            None
        });
    let format = num_fmt.and_then(|node| attr_w(node, "val"));
    let custom_format = num_fmt
        .filter(|_| format.as_deref() == Some("custom"))
        .and_then(|node| attr_w(node, "format"));
    let start = child_w(properties, "numStart")
        .and_then(|node| attr_w(node, "val"))
        .and_then(|value| value.trim().parse::<i64>().ok());
    let restart = child_w(properties, "numRestart").and_then(|node| attr_w(node, "val"));
    let wire = crate::types::NoteNumberingWire {
        format,
        custom_format,
        start,
        restart,
    };
    (wire != crate::types::NoteNumberingWire::default()).then_some(wire)
}

/// Retain section-wide note numbering only when a section overrides it.
pub(super) fn attach_section_note_numbering(
    settings: &mut Option<crate::types::NoteLayoutSettingsWire>,
    list: Vec<crate::types::SectionNoteNumberingWire>,
) {
    if list
        .iter()
        .all(|entry| *entry == crate::types::SectionNoteNumberingWire::default())
    {
        return;
    }
    settings
        .get_or_insert_with(Default::default)
        .section_note_numbering = list;
}

/// §17.11.5 / §17.11.11 section-wide note numbering of one `w:sectPr`.
pub(super) fn section_note_numbering_wire(
    sect_pr: roxmltree::Node,
) -> crate::types::SectionNoteNumberingWire {
    crate::types::SectionNoteNumberingWire {
        footnote: child_w(sect_pr, "footnotePr").and_then(note_numbering_wire),
        endnote: child_w(sect_pr, "endnotePr").and_then(note_numbering_wire),
        footnote_position: child_w(sect_pr, "footnotePr")
            .and_then(|properties| child_w(properties, "pos"))
            .and_then(|node| attr_w(node, "val")),
        footnote_columns: section_footnote_columns(sect_pr)
            .map(|node| attr_w(node, "val").unwrap_or_default()),
    }
}

#[cfg(test)]
mod note_separator_tests {
    use super::*;
    use std::io::{Cursor, Write};
    use zip::write::SimpleFileOptions;

    #[test]
    fn only_explicit_bare_paragraph_suppresses_default_separator() {
        for (body, expected) in [
            ("<w:p/>", true),
            ("<w:p><w:r><w:separator/></w:r></w:p>", false),
            ("<w:p><w:pPr/></w:p>", false),
            ("<w:p/><w:p/>", false),
        ] {
            let xml = format!("<w:footnote xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{body}</w:footnote>");
            let doc = roxmltree::Document::parse(&xml).unwrap();
            assert_eq!(
                is_empty_note_separator(doc.root_element()),
                expected,
                "{body}"
            );
        }
    }

    fn selected_note_package(
        properties: Option<&str>,
        namespace: &str,
        special_id: &str,
        special_story: Option<&str>,
    ) -> Document {
        let default_story = format!(
            r#"<w:footnote w:type="separator" w:id="{special_id}"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>"#
        );
        let special_story = special_story.unwrap_or(&default_story);
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            write_test_content_types(&mut writer);
            let mut parts = vec![
                ("word/styles.xml", format!(r#"<w:styles xmlns:w="{namespace}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>"#)),
                ("word/document.xml", format!(r#"<w:document xmlns:w="{namespace}"><w:body><w:p><w:r><w:footnoteReference w:id="1"/><w:endnoteReference w:id="1"/></w:r></w:p></w:body></w:document>"#)),
                ("word/_rels/document.xml.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="f" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/><Relationship Id="e" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/></Relationships>"#.to_string()),
                ("word/footnotes.xml", format!(r#"<w:footnotes xmlns:w="{namespace}" xmlns:x="urn:foreign">{special_story}<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:t>footnote</w:t></w:r></w:p></w:footnote></w:footnotes>"#)),
                ("word/endnotes.xml", format!(r#"<w:endnotes xmlns:w="{namespace}"><w:endnote w:type="separator" w:id="{special_id}"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote><w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:endnote><w:endnote w:id="1"><w:p><w:r><w:t>endnote</w:t></w:r></w:p></w:endnote></w:endnotes>"#)),
            ];
            if let Some(properties) = properties {
                parts.push(("word/settings.xml", format!(r#"<w:settings xmlns:w="{namespace}" xmlns:x="urn:foreign">{properties}</w:settings>"#)));
            }
            for (path, xml) in parts {
                writer
                    .start_file(path, SimpleFileOptions::default())
                    .unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
        }
        parse_from_bytes(&bytes).expect("note package parses")
    }

    #[test]
    fn moved_note_shapes_keep_revisions_and_remap_ranges() {
        let rect = r#"<w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;margin-left:300pt;margin-top:0;width:40pt;height:20pt;mso-position-horizontal-relative:text;mso-position-vertical-relative:text" fillcolor="black" stroked="f"/></w:pict></w:r>"#;
        let story = format!(
            r#"<w:footnote w:type="separator" w:id="42"><w:p><w:r><w:separator/></w:r></w:p><w:p/></w:footnote>
               <w:footnote w:id="2"><w:p>
                 <w:del w:id="9" w:author="a">{rect}</w:del>
                 <w:commentRangeStart w:id="5"/>
                 <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                 <w:r><w:instrText xml:space="preserve"> REF Destination \h </w:instrText></w:r>
                 <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                 <w:r><w:t>After</w:t></w:r>
                 <w:r><w:fldChar w:fldCharType="end"/></w:r>
                 <w:commentRangeEnd w:id="5"/>
               </w:p></w:footnote>"#
        );
        let document = selected_note_package(
            Some(r#"<w:footnotePr><w:footnote w:id="42"/></w:footnotePr>"#),
            crate::xml_util::W_NS,
            "42",
            Some(&story),
        );
        let note = document
            .footnotes
            .iter()
            .find(|note| note.id == "2")
            .expect("note 2");
        let BodyElement::Paragraph(paragraph) = &note.content[0] else {
            panic!("note paragraph");
        };
        assert!(matches!(
            paragraph.runs.as_slice(),
            [DocRun::Text(text)] if text.text == "After"
                && text.is_link && text.hyperlink_anchor.as_deref() == Some("Destination")
        ));
        let boundaries: Vec<_> = paragraph
            .complex_field_boundaries
            .iter()
            .map(|boundary| (boundary.run_index, boundary.hyperlink_anchor.as_deref()))
            .collect();
        assert_eq!(
            boundaries,
            [(0, Some("Destination")), (1, Some("Destination"))]
        );
        // The remaining run keeps no revision of the moved shape.
        assert!(paragraph.run_revisions.iter().all(Option::is_none));
        let marks: Vec<_> = paragraph
            .comment_marks
            .iter()
            .map(|mark| (mark.kind.as_str(), mark.run_index))
            .collect();
        assert_eq!(marks, [("rangeStart", 0), ("rangeEnd", 1)]);
        let settings = document.note_layout_settings.unwrap();
        assert_eq!(
            settings.footnote_separator,
            Some(crate::types::NoteSeparatorMark::Short)
        );
        assert_eq!(settings.footnote_separator_story.unwrap().len(), 2);
        let group = settings
            .note_shapes
            .iter()
            .find(|group| group.id == "2")
            .expect("moved shapes");
        assert_eq!(group.run_revisions.len(), group.runs.len());
        assert!(
            group.run_revisions.iter().any(Option::is_some),
            "the deletion moves with the shape"
        );
    }

    #[test]
    fn projects_listed_special_stories_without_losing_numbered_notes() {
        use crate::types::NoteSeparatorMark::{Full, Short};
        // An unlisted story leaves its role at the default, whatever its ID.
        for (properties, foot, continuation, end, end_continuation) in [
            (None, Short, Full, Short, Full),
            (
                Some(
                    r#"<w:footnotePr><w:footnote w:id="42"/><w:footnote w:id="0"/></w:footnotePr>"#,
                ),
                Short,
                Full,
                Short,
                Full,
            ),
            (
                Some(r#"<w:endnotePr><w:endnote w:id="42"/></w:endnotePr>"#),
                Short,
                Full,
                Full,
                Full,
            ),
            (
                Some(
                    r#"<w:footnotePr><x:footnote w:id="42"/><w:compat><w:footnote w:id="0"/></w:compat></w:footnotePr><w:compat><w:endnotePr><w:endnote w:id="42"/></w:endnotePr></w:compat>"#,
                ),
                Short,
                Full,
                Short,
                Full,
            ),
        ] {
            let document = selected_note_package(properties, crate::xml_util::W_NS, "42", None);
            assert_eq!(document.footnotes.len(), 1);
            assert_eq!(document.endnotes.len(), 1);
            assert_eq!(document.footnotes[0].id, "1");
            assert_eq!(document.endnotes[0].id, "1");
            let settings = document.note_layout_settings.unwrap_or_default();
            assert_eq!(settings.footnote_separator, Some(foot), "{properties:?}");
            assert_eq!(
                settings.footnote_continuation_separator,
                Some(continuation),
                "{properties:?}"
            );
            assert_eq!(settings.endnote_separator, Some(end), "{properties:?}");
            assert_eq!(
                settings.endnote_continuation_separator,
                Some(end_continuation),
                "{properties:?}"
            );
            assert!(settings.footnote_separator_story.is_some());
            assert!(settings.endnote_separator_story.is_some());
            if properties.is_none() {
                assert!(settings.footnote_continuation_uses_separator);
                // Word's default story is single-spaced with no space after,
                // over the package's exact 12pt default line.
                for paragraph in [
                    &settings.footnote_separator_story.as_deref().unwrap()[0],
                    &settings.endnote_separator_story.as_deref().unwrap()[0],
                ] {
                    assert_eq!(paragraph.space_after, 0.0);
                    let spacing = paragraph.line_spacing.as_ref().unwrap();
                    assert_eq!((spacing.rule.as_str(), spacing.value), ("auto", 1.0));
                }
            }
        }
    }

    #[test]
    fn only_a_listed_separator_is_used() {
        use crate::types::NoteSeparatorMark::Full;
        let unlisted = r#"<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>"#;
        let listed = r#"<w:footnote w:type="separator" w:id="42"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>"#;
        for stories in [format!("{unlisted}{listed}"), format!("{listed}{unlisted}")] {
            let document = selected_note_package(
                Some(r#"<w:footnotePr><w:footnote w:id="42"/></w:footnotePr>"#),
                crate::xml_util::W_NS,
                "42",
                Some(&stories),
            );
            assert_eq!(
                document.note_layout_settings.unwrap().footnote_separator,
                Some(Full)
            );
        }
    }

    #[test]
    fn rejecting_a_numbered_separator_preserves_live_list_counters() {
        let namespace = crate::xml_util::W_NS;
        let numbering = format!(
            r#"<w:numbering xmlns:w="{namespace}">
                <w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>
                <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
            </w:numbering>"#
        );
        let media = HashMap::new();
        let mut numbers = NumberingMap::parse(&numbering, &media);
        assert_eq!(numbers.advance(1, 0), 1);
        let separator = format!(
            r#"<w:footnote xmlns:w="{namespace}" w:type="separator" w:id="-1">
                <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
                    <w:r><w:separator/></w:r>
                </w:p>
            </w:footnote>"#
        );
        let separator = roxmltree::Document::parse(&separator).unwrap();
        assert!(selected_note_separator_story(
            separator.root_element(),
            &StyleMap::parse(""),
            &mut numbers,
            &media,
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            false,
        )
        .is_none());
        assert_eq!(numbers.advance(1, 0), 2);
    }

    #[test]
    fn selected_formatted_footnote_stories_retain_their_effective_paragraph() {
        use crate::types::NoteSeparatorMark::{Full, Short};
        const ARIAL_10: &str = r#"<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/>"#;
        let story = |kind: &str, id: &str, paragraph: &str| {
            format!(r#"<w:footnote w:type="{kind}" w:id="{id}">{paragraph}</w:footnote>"#)
        };
        let formatted = |marker: &str, line: &str, mark_rpr: &str, run_rpr: &str| {
            format!(
                r#"<w:p><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="{line}" w:lineRule="exact"/>{mark_rpr}</w:pPr><w:r>{run_rpr}<w:{marker}/></w:r></w:p>"#
            )
        };
        let arial = format!("<w:rPr>{ARIAL_10}</w:rPr>");
        // The public A24 control shape: one exact 480-twip paragraph whose mark
        // run and marker run author the same rPr, for each listed role.
        let stories = [
            story(
                "separator",
                "42",
                &formatted("separator", "480", &arial, &arial),
            ),
            story(
                "continuationSeparator",
                "43",
                &formatted("separator", "120", "", ""),
            ),
        ]
        .concat();
        let document = selected_note_package(
            Some(r#"<w:footnotePr><w:footnote w:id="42"/><w:footnote w:id="43"/></w:footnotePr>"#),
            crate::xml_util::W_NS,
            "42",
            Some(&stories),
        );
        assert_eq!(document.footnotes.len(), 1);
        let settings = document.note_layout_settings.unwrap();
        assert_eq!(settings.footnote_separator, Some(Short));
        // Mark kind still wins over role (§17.11.1/.23).
        assert_eq!(settings.footnote_continuation_separator, Some(Short));
        assert!(!settings.footnote_continuation_uses_separator);
        let separator = settings
            .footnote_separator_story
            .expect("A24 paragraph")
            .remove(0);
        let line = separator
            .line_spacing
            .as_ref()
            .expect("authored exact line");
        assert_eq!((line.value, line.rule.as_str()), (24.0, "exact"));
        assert_eq!((separator.space_before, separator.space_after), (0.0, 0.0));
        // The marker stays one empty marker run, laid out in place.
        assert!(
            matches!(separator.runs.as_slice(), [DocRun::Text(marker)]
                if marker.note_separator_marker && marker.text.is_empty()),
            "the marker is one empty marker run"
        );
        assert_eq!(separator.default_font_size, Some(10.0));
        let continuation = settings
            .footnote_continuation_separator_story
            .expect("formatted continuation paragraph")
            .remove(0);
        assert_eq!(continuation.line_spacing.as_ref().unwrap().value, 6.0);

        let continued_endnotes = selected_note_package(
            Some(r#"<w:endnotePr><w:endnote w:id="0"/></w:endnotePr>"#),
            crate::xml_util::W_NS,
            "42",
            None,
        )
        .note_layout_settings
        .unwrap();
        assert_eq!(
            continued_endnotes.endnote_continuation_separator,
            Some(Short)
        );
        assert_eq!(
            continued_endnotes
                .endnote_continuation_separator_story
                .unwrap()
                .remove(0)
                .line_spacing
                .unwrap()
                .value,
            12.0
        );

        // Bare stories inherit their paragraph metrics. Formatting this boundary
        // does not represent (differing marker rPr, paragraph ink, authored text)
        // stays the existing unsupported class: no mark and no paragraph.
        let bare = selected_note_package(
            Some(r#"<w:footnotePr><w:footnote w:id="42"/><w:footnote w:id="0"/></w:footnotePr>"#),
            crate::xml_util::W_NS,
            "42",
            None,
        )
        .note_layout_settings
        .unwrap();
        assert_eq!(
            (
                bare.footnote_separator,
                bare.footnote_continuation_separator
            ),
            (Some(Short), Some(Full))
        );
        for story in [
            bare.footnote_separator_story,
            bare.footnote_continuation_separator_story,
        ] {
            let paragraph = story
                .expect("bare selected story retains inherited paragraph metrics")
                .remove(0);
            assert_eq!(paragraph.line_spacing.as_ref().unwrap().value, 12.0);
            assert!(
                matches!(paragraph.runs.as_slice(), [DocRun::Text(marker)] if marker.note_separator_marker)
            );
        }
        let empty = selected_note_package(
            Some(r#"<w:footnotePr><w:footnote w:id="42"/></w:footnotePr><w:endnotePr><w:endnote w:id="42"/></w:endnotePr>"#),
            crate::xml_util::W_NS, "42",
            Some(r#"<w:footnote w:type="separator" w:id="42"><w:p/></w:footnote>"#),
        ).note_layout_settings.unwrap();
        assert_eq!(
            empty.footnote_separator,
            Some(crate::types::NoteSeparatorMark::None)
        );
        assert_eq!(
            empty
                .footnote_separator_story
                .unwrap()
                .remove(0)
                .line_spacing
                .unwrap()
                .value,
            12.0
        );
        assert_eq!(
            empty
                .endnote_separator_story
                .unwrap()
                .remove(0)
                .line_spacing
                .unwrap()
                .value,
            12.0
        );
        for paragraph in [
            formatted("separator", "480", "", &arial),
            formatted(
                "separator",
                "480",
                &arial,
                "<w:rPr><w:sz w:val=\"40\"/></w:rPr>",
            ),
            formatted("separator", "480", "", "").replace(
                "<w:widowControl w:val=\"0\"/>",
                "<w:pBdr><w:top w:val=\"single\" w:sz=\"4\"/></w:pBdr>",
            ),
            formatted("separator", "480", "", "").replace(
                "<w:pPr>",
                "<w:pPr><w:shd w:val=\"clear\" w:fill=\"FF0000\"/>",
            ),
            formatted(
                "separator",
                "480",
                "<w:rPr><w:vanish/></w:rPr>",
                "<w:rPr><w:vanish/></w:rPr>",
            ),
            formatted("separator", "480", "", "")
                .replace("</w:r>", "</w:r><w:r><w:t>x</w:t></w:r>"),
            formatted("separator", "480", "", "")
                .replace("<w:separator/>", "<w:separator/><w:t>x</w:t>"),
        ] {
            let settings = selected_note_package(
                Some(r#"<w:footnotePr><w:footnote w:id="42"/></w:footnotePr>"#),
                crate::xml_util::W_NS,
                "42",
                Some(&story("separator", "42", &paragraph)),
            )
            .note_layout_settings
            .unwrap_or_default();
            // The authored Short mark survives in every case.
            assert_eq!(
                settings.footnote_separator,
                Some(crate::types::NoteSeparatorMark::Short),
                "{paragraph}"
            );
            let marker = settings.footnote_separator_story.as_ref().map(|story| {
                story[0]
                    .runs
                    .iter()
                    .any(|run| matches!(run, DocRun::Text(text) if text.note_separator_marker))
            });
            // A marker run formatted unlike its mark, beside a text run or
            // with text inside it, is retained in place, as are paragraph
            // borders and shading; a hidden mark is not represented.
            let represented = !paragraph.contains("vanish");
            assert_eq!(marker, represented.then_some(true), "{paragraph}");
            if paragraph.contains("<w:separator/><w:t>") {
                // The marker is split from the text of its run.
                let runs = &settings.footnote_separator_story.as_ref().unwrap()[0].runs;
                let texts: Vec<_> = runs
                    .iter()
                    .filter_map(|run| match run {
                        DocRun::Text(text) => {
                            Some((text.text.as_str(), text.note_separator_marker))
                        }
                        _ => None,
                    })
                    .collect();
                assert_eq!(texts, [("", true), ("x", false)], "{paragraph}");
            }
        }
    }

    #[test]
    fn keeps_a_normal_note_with_id_zero() {
        // §17.18.33: w:type marks a special story, not its id (§17.11.10).
        let document = selected_note_package(
            None,
            crate::xml_util::W_NS,
            "42",
            Some(r#"<w:footnote w:id="0"><w:p><w:r><w:t>ZERO</w:t></w:r></w:p></w:footnote>"#),
        );
        let ids: Vec<_> = document
            .footnotes
            .iter()
            .map(|note| note.id.as_str())
            .collect();
        assert_eq!(ids, ["0", "1"]);
    }

    #[test]
    fn fixed_story_process_content_requires_an_ignorable_namespace() {
        let story = r#"<w:footnote w:id="2" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:y="urn:foreign">
            <x:wrapper mc:ProcessContent="x:*"><w:p><w:r><w:t>Hidden</w:t></w:r></w:p></x:wrapper>
            <w:customXml mc:Ignorable="y" mc:ProcessContent="y:wrapper">
                <x:wrapper><w:p><w:r><w:t>Visible</w:t></w:r></w:p></x:wrapper>
            </w:customXml>
        </w:footnote>"#;
        let document = selected_note_package(None, crate::xml_util::W_NS, "42", Some(story));
        let note = document
            .footnotes
            .iter()
            .find(|note| note.id == "2")
            .unwrap();
        let [BodyElement::Paragraph(paragraph)] = note.content.as_slice() else {
            panic!(
                "expected only the exposed paragraph, got {:?}",
                note.content
            );
        };
        assert!(
            matches!(paragraph.runs.as_slice(), [DocRun::Text(text)] if text.text == "Visible")
        );
    }

    #[test]
    fn reads_the_section_footnote_columns() {
        let read = |inner: &str| {
            let xml = format!(
                r#"<w:sectPr xmlns:w="{}" xmlns:w15="{}">{inner}</w:sectPr>"#,
                crate::xml_util::W_NS,
                W15_NS
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            section_note_numbering_wire(doc.root_element()).footnote_columns
        };
        assert_eq!(
            read(r#"<w15:footnoteColumns w:val="1"/>"#).as_deref(),
            Some("1")
        );
        assert_eq!(read("<w15:footnoteColumns/>").as_deref(), Some(""));
        assert_eq!(read(r#"<w:cols w:num="2"/>"#), None);
    }

    #[test]
    fn reads_the_section_footnote_position() {
        let xml = format!(
            r#"<w:sectPr xmlns:w="{}"><w:footnotePr><w:pos w:val="beneathText"/></w:footnotePr></w:sectPr>"#,
            crate::xml_util::W_NS
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        assert_eq!(
            section_note_numbering_wire(doc.root_element())
                .footnote_position
                .as_deref(),
            Some("beneathText")
        );
    }

    #[test]
    fn listed_separator_stories_keep_their_whole_content() {
        use crate::types::NoteSeparatorMark::{None as NoRule, Short};
        let listed = Some(r#"<w:footnotePr><w:footnote w:id="42"/></w:footnotePr>"#);
        let parse = |content: &str| {
            let story =
                format!(r#"<w:footnote w:type="separator" w:id="42">{content}</w:footnote>"#);
            let settings = selected_note_package(listed, crate::xml_util::W_NS, "42", Some(&story))
                .note_layout_settings
                .unwrap_or_default();
            let texts: Vec<Vec<(String, bool)>> = settings
                .footnote_separator_story
                .unwrap_or_default()
                .iter()
                .map(|paragraph| {
                    paragraph
                        .runs
                        .iter()
                        .filter_map(|run| match run {
                            DocRun::Text(text) => {
                                Some((text.text.clone(), text.note_separator_marker))
                            }
                            _ => None,
                        })
                        .collect()
                })
                .collect();
            (settings.footnote_separator, texts)
        };
        let text = |value: &str| (value.to_string(), false);
        let marker = (String::new(), true);
        // A story without a marker keeps its text and draws no rule.
        assert_eq!(
            parse("<w:p><w:r><w:t>NOTES</w:t></w:r></w:p>"),
            (Some(NoRule), vec![vec![text("NOTES")]])
        );
        // Text in another paragraph than the marker is kept.
        assert_eq!(
            parse("<w:p><w:r><w:t>NOTES</w:t></w:r></w:p><w:p><w:r><w:t>A</w:t></w:r><w:r><w:separator/></w:r></w:p>"),
            (Some(Short), vec![vec![text("NOTES")], vec![text("A"), marker.clone()]])
        );
        // A second prefix bound to WordprocessingML reads the same runs.
        assert_eq!(
            parse(&format!(
                r#"<w:p xmlns:a="{}"><w:r><w:t>W1</w:t><w:separator/><w:t>W2</w:t></w:r><a:r><a:t>A1</a:t></a:r></w:p>"#,
                crate::xml_util::W_NS
            )),
            (
                Some(Short),
                vec![vec![text("W1"), marker.clone(), text("W2"), text("A1")]]
            )
        );
        // Inline containers hold story text: a hyperlink, a content control,
        // a smart tag, an insertion; a deletion leaves the final story.
        assert_eq!(
            parse(
                r#"<w:p><w:r><w:separator/></w:r></w:p><w:p><w:hyperlink w:anchor="src"><w:r><w:t>Return to source</w:t></w:r></w:hyperlink><w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>S</w:t></w:r></w:sdtContent></w:sdt><w:smartTag w:uri="u" w:element="e"><w:r><w:t>T</w:t></w:r></w:smartTag><w:ins w:id="1" w:author="a"><w:r><w:t>I</w:t></w:r></w:ins><w:del w:id="2" w:author="a"><w:r><w:delText>D</w:delText></w:r></w:del></w:p>"#
            ),
            (
                Some(Short),
                vec![
                    vec![marker.clone()],
                    vec![text("Return to source"), text("S"), text("T"), text("I")]
                ]
            )
        );
        // Range markup around the marker run is zero-width.
        assert_eq!(
            parse(
                r#"<w:p><w:proofErr w:type="spellStart"/><w:bookmarkStart w:id="1" w:name="s"/><w:r><w:t>Sources</w:t><w:lastRenderedPageBreak/><w:separator/></w:r><w:bookmarkEnd w:id="1"/></w:p>"#
            ),
            (Some(Short), vec![vec![text("Sources"), marker.clone()]])
        );
        // Authored U+FFFC and U+200B stay text; only the marker is flagged.
        assert_eq!(
            parse("<w:p><w:r><w:t>\u{fffc}</w:t></w:r><w:r><w:t>\u{200b}</w:t></w:r><w:r><w:separator/></w:r><w:r><w:t>AFTER</w:t></w:r></w:p>"),
            (Some(Short), vec![vec![text("\u{fffc}"), text("\u{200b}"), marker, text("AFTER")]])
        );
    }

    #[test]
    fn strict_special_lists_match_decimal_id_values_without_machine_integer_limits() {
        use crate::types::NoteSeparatorMark::{Full, Short};
        let id = "99999999999999999999999999999999999999999999";
        let properties = format!(
            r#"<w:footnotePr><w:footnote w:id=" +000{id} "/><w:footnote w:id="-0"/></w:footnotePr><w:endnotePr><w:endnote w:id="{id}"/></w:endnotePr>"#
        );
        let document = selected_note_package(Some(&properties), wordprocessingml::STRICT, id, None);
        let settings = document.note_layout_settings.unwrap();
        assert_eq!(settings.footnote_separator, Some(Short));
        assert_eq!(settings.footnote_continuation_separator, Some(Full));
        assert_eq!(settings.endnote_separator, Some(Full));
    }

    #[test]
    fn stories_select_mce_branches_skip_ignorable_blocks_and_unwrap_custom_xml() {
        use crate::types::NoteSeparatorMark::Short;
        const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        let marker_paragraph =
            r#"<w:p><w:r><w:t>Sources</w:t></w:r><w:r><w:separator/></w:r></w:p>"#;
        let texts = |content: &[BodyElement]| -> Vec<String> {
            content
                .iter()
                .filter_map(|element| match element {
                    BodyElement::Paragraph(paragraph) => Some(paragraph),
                    _ => None,
                })
                .flat_map(|paragraph| paragraph.runs.iter())
                .filter_map(|run| match run {
                    DocRun::Text(text) if !text.text.is_empty() => Some(text.text.clone()),
                    _ => None,
                })
                .collect()
        };
        for (label, body) in [
            (
                "unsupported choice",
                format!(
                    r#"<mc:AlternateContent><mc:Choice Requires="u"><w:p><w:r><w:t>Choice</w:t></w:r></w:p></mc:Choice><mc:Fallback>{marker_paragraph}</mc:Fallback></mc:AlternateContent>"#
                ),
            ),
            (
                "ignorable foreign block",
                format!(
                    r#"<vendor:p><w:r><w:t>Extension metadata</w:t><w:separator/></w:r></vendor:p>{marker_paragraph}"#
                ),
            ),
            (
                "block custom XML",
                format!(
                    r#"<w:customXml w:element="separator"><w:customXmlPr/>{marker_paragraph}</w:customXml>"#
                ),
            ),
            (
                "hidden empty paragraph",
                format!(
                    r#"<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>{marker_paragraph}"#
                ),
            ),
        ] {
            let scope = format!(
                r#"xmlns:mc="{MC}" xmlns:vendor="urn:vendor" xmlns:u="urn:unsupported" mc:Ignorable="vendor""#
            );
            let stories = format!(
                r#"<w:footnote w:type="separator" w:id="42" {scope}>{body}</w:footnote><w:footnote w:id="7" {scope}>{body}</w:footnote>"#
            );
            let document = selected_note_package(
                Some(r#"<w:footnotePr><w:footnote w:id="42"/></w:footnotePr>"#),
                crate::xml_util::W_NS,
                "42",
                Some(&stories),
            );
            let settings = document.note_layout_settings.unwrap_or_default();
            assert_eq!(settings.footnote_separator, Some(Short), "{label}");
            let story = settings.footnote_separator_story.expect(label);
            let story_blocks: Vec<BodyElement> = story
                .into_iter()
                .map(|paragraph| BodyElement::Paragraph(Box::new(paragraph)))
                .collect();
            assert_eq!(texts(&story_blocks), vec!["Sources".to_string()], "{label}");
            // A note body takes the same branch, skips the same blocks and
            // unwraps the same wrapper.
            let note = document
                .footnotes
                .iter()
                .find(|note| note.id == "7")
                .expect(label);
            let body_texts = texts(&note.content);
            assert!(
                body_texts.contains(&"Sources".to_string()),
                "{label}: {body_texts:?}"
            );
            assert!(
                !body_texts
                    .iter()
                    .any(|text| text == "Choice" || text == "Extension metadata"),
                "{label}: {body_texts:?}"
            );
        }
    }

    #[test]
    fn foreign_elements_cannot_define_selected_separator_stories() {
        for story in [
            r#"<x:footnote w:type="separator" w:id="42"><w:p><w:r><w:separator/></w:r></w:p></x:footnote>"#,
            r#"<w:footnote w:type="separator" w:id="42"><x:p/></w:footnote>"#,
            r#"<w:footnote w:type="separator" w:id="42"><x:p><w:r><w:separator/></w:r></x:p></w:footnote>"#,
            r#"<w:footnote w:type="separator" w:id="42"><w:p><x:r><w:separator/></x:r></w:p></w:footnote>"#,
            r#"<w:footnote w:type="separator" w:id="42"><w:p><w:r><x:separator/></w:r></w:p></w:footnote>"#,
            r#"<w:footnote w:type="separator" w:id="42"><w:p><w:r><x:continuationSeparator/></w:r></w:p></w:footnote>"#,
        ] {
            let document = selected_note_package(
                Some(r#"<w:footnotePr><w:footnote w:id="42"/></w:footnotePr>"#),
                crate::xml_util::W_NS,
                "42",
                Some(story),
            );
            assert_eq!(document.footnotes.len(), 1);
            assert_eq!(document.footnotes[0].id, "1");
            // A foreign element is no listed story: Word's default applies.
            // Foreign content inside a listed story is read as the story
            // parser reads it everywhere.
            // A foreign block is no paragraph (a story without one stays
            // unrepresented); a foreign run or marker leaves an empty
            // paragraph without a marker.
            let expected = if story.starts_with("<x:footnote") {
                Some(crate::types::NoteSeparatorMark::Short)
            } else if story.contains("<x:p") {
                None
            } else {
                Some(crate::types::NoteSeparatorMark::None)
            };
            assert_eq!(
                document
                    .note_layout_settings
                    .unwrap_or_default()
                    .footnote_separator,
                expected,
                "{story}"
            );
        }
    }

    #[test]
    fn package_projects_separator_marks_without_dropping_real_notes() {
        for (ordinary, expected) in [
            ("<w:p/>", crate::types::NoteSeparatorMark::None),
            (
                "<w:p><w:r><w:separator/></w:r></w:p>",
                crate::types::NoteSeparatorMark::Short,
            ),
        ] {
            let mut bytes = Vec::new();
            {
                let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
                write_test_content_types(&mut writer);
                for (path, xml) in [
                    (
                        "word/document.xml",
                        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p></w:body></w:document>"#,
                    ),
                    (
                        "word/_rels/document.xml.rels",
                        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>"#,
                    ),
                    (
                        "word/settings.xml",
                        r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr></w:settings>"#,
                    ),
                    (
                        "word/footnotes.xml",
                        &format!(
                            r#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:type="separator" w:id="-1">{ordinary}</w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote></w:footnotes>"#
                        ),
                    ),
                ] {
                    writer
                        .start_file(path, SimpleFileOptions::default())
                        .unwrap();
                    writer.write_all(xml.as_bytes()).unwrap();
                }
                writer.finish().unwrap();
            }
            let document = parse_from_bytes(&bytes).expect("DOCX package parses");
            assert_eq!(document.footnotes.len(), 1);
            let settings = document.note_layout_settings.unwrap();
            assert_eq!(settings.footnote_separator, Some(expected));
            assert_eq!(
                settings.footnote_continuation_separator,
                Some(crate::types::NoteSeparatorMark::Short)
            );
        }
    }
}
