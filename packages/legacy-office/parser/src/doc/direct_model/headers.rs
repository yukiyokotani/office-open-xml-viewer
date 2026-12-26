//! Direct projection of authored header/footer stories.
//!
//! MS-DOC 2.3.3 and 2.8.22 encode six slots per section after six separator
//! stories. A zero-width slot inherits its prior entry; an authored blank range
//! is a real replacement and therefore projects to an empty paragraph.

use super::{fields::StoryFields, final_view, story, ModelBudget};
use crate::doc::{
    floating, formatting, headers, numbering, pictures, tokenize_with_fields, Fields,
};
use docx_model::{BodyElement, HeaderFooter, HeadersFooters};

pub(super) struct Resolver<'a, 'h> {
    source: Option<&'h headers::Headers<'a>>,
    fields: Option<StoryFields>,
    inherited: [Option<&'h headers::Entry>; 6],
}

/// The section to project and which page kinds it has besides the default.
pub(super) struct Section {
    /// The sections of the file it is made of, whose stories follow in order.
    pub(super) source: std::ops::RangeInclusive<usize>,
    pub(super) title_page: bool,
    pub(super) even_and_odd: bool,
}

impl<'a, 'h> Resolver<'a, 'h> {
    pub(super) fn new(source: Option<&'h headers::Headers<'a>>) -> Result<Self, String> {
        // Validate the aggregate header document once. Every projected story
        // is an independent part, so no field may cross an entry boundary.
        let fields = source
            .map(|source| {
                let mut partitions = Vec::with_capacity(source.entries.len() * 2);
                for entry in &source.entries {
                    let length = source.entry_text(entry).encode_utf16().count();
                    partitions.push(entry.cp);
                    // The entry excludes its guard paragraph mark.
                    partitions.push(entry.cp + length + 1);
                }
                partitions.sort_unstable();
                StoryFields::analyze(&source.story.text, source.fields(), &partitions)
            })
            .transpose()?;
        Ok(Self {
            source,
            fields,
            inherited: [None; 6],
        })
    }

    /// Advance to one section, retaining source-entry identity rather than
    /// cloning already-projected model trees. Each required retained instance is
    /// projected under the document's single output budget.
    pub(super) fn project_section(
        &mut self,
        section: Section,
        formatting: &mut formatting::Formatting<'a>,
        pictures: &mut pictures::Store<'a>,
        drawings: &mut floating::Store<'a>,
        budget: &mut ModelBudget,
        table_sequence: &mut usize,
    ) -> Result<(HeadersFooters, HeadersFooters), String> {
        if let Some(source) = self.source {
            for index in section.source {
                for (slot, inherited) in self.inherited.iter_mut().enumerate() {
                    if let Some(entry) = source.entry(index * 6 + slot) {
                        *inherited = Some(entry);
                    }
                }
            }
        }

        // A story no page shows is not projected, so what the model cannot
        // hold in it does not refuse the document: the first-page slots need
        // sprmSFTitlePage and the even slots fFacingPages (ECMA-376 17.10.6
        // and 17.10.1). Word's PDF of a file with unsupported table rows in
        // such a first-page header shows the document without that story.
        let drawn = [
            section.even_and_odd,
            true,
            section.even_and_odd,
            true,
            section.title_page,
            section.title_page,
        ];
        let mut projected = Vec::with_capacity(6);
        for (entry, drawn) in self.inherited.into_iter().zip(drawn) {
            projected.push(
                entry
                    .filter(|_| drawn)
                    .map(|entry| {
                        self.project_entry(
                            entry,
                            formatting,
                            pictures,
                            drawings,
                            budget,
                            table_sequence,
                        )
                    })
                    .transpose()?,
            );
        }
        Ok((
            HeadersFooters {
                even: projected[0].take(),
                default: projected[1].take(),
                first: projected[4].take(),
            },
            HeadersFooters {
                even: projected[2].take(),
                default: projected[3].take(),
                first: projected[5].take(),
            },
        ))
    }

    fn project_entry(
        &self,
        entry: &headers::Entry,
        formatting: &mut formatting::Formatting<'a>,
        pictures: &mut pictures::Store<'a>,
        drawings: &mut floating::Store<'a>,
        budget: &mut ModelBudget,
        table_sequence: &mut usize,
    ) -> Result<HeaderFooter, String> {
        let source = self.source.expect("entry belongs to a header source");
        let body = self.project_story(
            source.entry_text(entry),
            entry.cp,
            formatting,
            pictures,
            drawings,
            budget,
            table_sequence,
        )?;
        Ok(HeaderFooter { body })
    }

    /// The paragraphs of the footnote continuation notice (MS-DOC 2.3.3), or
    /// `None` when the document states no text there.
    pub(super) fn footnote_continuation_notice(
        &self,
        formatting: &mut formatting::Formatting<'a>,
        pictures: &mut pictures::Store<'a>,
        drawings: &mut floating::Store<'a>,
        budget: &mut ModelBudget,
        table_sequence: &mut usize,
    ) -> Result<Option<Vec<docx_model::DocParagraph>>, String> {
        let Some(notice) = self.source.map(|source| source.separator(2)) else {
            return Ok(None);
        };
        if notice.content.trim_end_matches('\r').is_empty() {
            return Ok(None);
        }
        let body = self.project_story(
            notice.content,
            notice.content_cp.start,
            formatting,
            pictures,
            drawings,
            budget,
            table_sequence,
        )?;
        let paragraphs: Option<Vec<_>> = body
            .into_iter()
            .map(|element| match element {
                BodyElement::Paragraph(paragraph) => Some(*paragraph),
                _ => None,
            })
            .collect();
        if paragraphs.is_none() {
            // As in the DOCX parser, only paragraphs are a notice.
            crate::rejection::skipped("Word footnote continuation notice with a table");
        }
        Ok(paragraphs)
    }

    #[allow(clippy::too_many_arguments)]
    fn project_story(
        &self,
        text: &str,
        cp: usize,
        formatting: &mut formatting::Formatting<'a>,
        pictures: &mut pictures::Store<'a>,
        drawings: &mut floating::Store<'a>,
        budget: &mut ModelBudget,
        table_sequence: &mut usize,
    ) -> Result<Vec<BodyElement>, String> {
        let source = self.source.expect("story belongs to a header source");
        // Inherited entries are intentionally re-projected so no infallible
        // deep clone can allocate before admission. Charge their source bytes as
        // cumulative scratch work before each tokenization as well: a long
        // hidden-only header otherwise has tiny retained output but can multiply
        // scanning and temporary allocation by the section count.
        budget.charge(text.len())?;
        let mut paragraphs = tokenize_with_fields(text, &mut Fields::default(), cp, true);
        self.fields
            .as_ref()
            .expect("header fields accompany their source")
            .apply(cp, &mut paragraphs)?;
        let mut body = Vec::new();
        let mut numbering = numbering::direct::Store::default();
        numbering.begin_story()?;
        story::project(
            &source.story,
            paragraphs,
            formatting,
            &mut numbering,
            pictures,
            // Header anchors address the header document (PlcSpaHdr).
            Some((drawings, floating::Part::Header)),
            budget,
            &mut body,
            None,
            false, // Page-story breaks do not advance body pages.
            table_sequence,
            final_view::Kind::Page,
        )?;
        if body.iter().any(|element| {
            matches!(element, BodyElement::Paragraph(paragraph)
                if paragraph.frame_pr.as_deref().is_some_and(|frame| !story_positions_frame(frame)))
        }) {
            // The DOCX renderer positions header/footer frames anchored to the
            // text, page or margin, but not drop caps, which would silently
            // fall back to ordinary flow.
            formatting.unsupported_paragraph_properties = true;
        }
        // Header and footer stories are laid out horizontally.
        if crate::doc::character::Properties::unrenderable_east_asian_vertical(&body, false) {
            formatting.unsupported_character_properties = true;
        }
        Ok(body)
    }
}

/// Header/footer frames the DOCX renderer positions (ECMA-376 17.3.1.11:
/// every vertical anchor; drop caps stay in flow there).
fn story_positions_frame(frame: &docx_model::FramePr) -> bool {
    frame.drop_cap == "none"
}

#[cfg(test)]
mod frame_tests {
    use super::story_positions_frame;

    #[test]
    fn only_non_drop_cap_story_frames_are_admitted() {
        let frame = |v_anchor: &str, drop_cap: &str| docx_model::FramePr {
            v_anchor: v_anchor.into(),
            drop_cap: drop_cap.into(),
            ..Default::default()
        };
        assert!(story_positions_frame(&frame("text", "none")));
        assert!(story_positions_frame(&frame("page", "none")));
        assert!(story_positions_frame(&frame("margin", "none")));
        assert!(!story_positions_frame(&frame("page", "drop")));
        assert!(!story_positions_frame(&frame("text", "drop")));
    }
}
