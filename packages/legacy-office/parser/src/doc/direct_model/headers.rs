//! Direct projection of authored header/footer stories.
//!
//! MS-DOC 2.3.3 and 2.8.22 encode six slots per section after six separator
//! stories. A zero-width slot inherits its prior entry; an authored blank range
//! is a real replacement and therefore projects to an empty paragraph.

use super::{fields::StoryFields, story, ModelBudget};
use crate::doc::{
    floating, formatting, headers, numbering, pictures, tokenize_with_fields, Fields,
};
use docx_model::{BodyElement, HeaderFooter, HeadersFooters};

pub(super) struct Resolver<'a, 'h> {
    source: Option<&'h headers::Headers<'a>>,
    fields: Option<StoryFields>,
    inherited: [Option<&'h headers::Entry>; 6],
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
        section: usize,
        formatting: &mut formatting::Formatting<'a>,
        pictures: &mut pictures::Store<'a>,
        drawings: &mut floating::Store<'a>,
        budget: &mut ModelBudget,
        table_sequence: &mut usize,
    ) -> Result<(HeadersFooters, HeadersFooters), String> {
        if let Some(source) = self.source {
            for (slot, inherited) in self.inherited.iter_mut().enumerate() {
                if let Some(entry) = source.entry(section * 6 + slot) {
                    *inherited = Some(entry);
                }
            }
        }

        let mut projected = Vec::with_capacity(6);
        for (slot, entry) in self.inherited.into_iter().enumerate() {
            // Slots 0, 1 and 4 are the even, default and first headers.
            let header = matches!(slot, 0 | 1 | 4);
            projected.push(
                entry
                    .map(|entry| {
                        self.project_entry(
                            entry,
                            header,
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
        header: bool,
        formatting: &mut formatting::Formatting<'a>,
        pictures: &mut pictures::Store<'a>,
        drawings: &mut floating::Store<'a>,
        budget: &mut ModelBudget,
        table_sequence: &mut usize,
    ) -> Result<HeaderFooter, String> {
        let source = self.source.expect("entry belongs to a header source");
        let text = source.entry_text(entry);
        // Inherited entries are intentionally re-projected so no infallible
        // deep clone can allocate before admission. Charge their source bytes as
        // cumulative scratch work before each tokenization as well: a long
        // hidden-only header otherwise has tiny retained output but can multiply
        // scanning and temporary allocation by the section count.
        budget.charge(text.len())?;
        let mut paragraphs = tokenize_with_fields(text, &mut Fields::default(), entry.cp, true);
        self.fields
            .as_ref()
            .expect("header fields accompany their source")
            .apply(entry.cp, &mut paragraphs)?;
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
        )?;
        if body.iter().any(|element| {
            matches!(element, BodyElement::Paragraph(paragraph)
                if paragraph.frame_pr.as_deref().is_some_and(|frame| !story_positions_frame(frame, header)))
        }) {
            // The DOCX renderer positions text-anchored frames in headers and
            // footers and page/margin-anchored frames in headers only; drop
            // caps and footer page/margin frames would silently fall back to
            // ordinary flow.
            formatting.unsupported_paragraph_properties = true;
        }
        // Header and footer stories are laid out horizontally.
        if crate::doc::character::Properties::unrenderable_east_asian_vertical(&body, false) {
            formatting.unsupported_character_properties = true;
        }
        Ok(HeaderFooter { body })
    }
}

/// Header/footer frames the DOCX renderer positions (ECMA-376 17.3.1.11):
/// vAnchor="text" in both stories, page/margin anchors in headers only;
/// drop caps stay in flow there.
fn story_positions_frame(frame: &docx_model::FramePr, header: bool) -> bool {
    frame.drop_cap == "none" && (header || frame.v_anchor == "text")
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
        for header in [true, false] {
            assert!(story_positions_frame(&frame("text", "none"), header));
            assert!(!story_positions_frame(&frame("page", "drop"), header));
            assert!(!story_positions_frame(&frame("text", "drop"), header));
        }
        assert!(story_positions_frame(&frame("page", "none"), true));
        assert!(story_positions_frame(&frame("margin", "none"), true));
        assert!(!story_positions_frame(&frame("page", "none"), false));
        assert!(!story_positions_frame(&frame("margin", "none"), false));
    }
}
