//! Direct model assembly from the resolved DOC formatting cascade. Numbering
//! remains deferred to its owner.

use super::{numbering, Formatting, Properties, TableFormattingKey};
use crate::doc::direct_model::final_view::Place;
use docx_model::AnchorHostMetrics;
use docx_model::{DocParagraph, NumberingInfo, TextRun};

pub(in crate::doc) struct DirectResolvedParagraph {
    pub(in crate::doc) paragraph: DocParagraph,
    pub(in crate::doc) numbering: Option<(numbering::Reference, Properties)>,
    /// The paragraph carries frame properties that `frame_pr` cannot
    /// represent. The caller decides: outside tables this is unsupported; a
    /// table paragraph may instead repeat its table's position.
    pub(in crate::doc) frame_gap: Option<crate::doc::paragraph::FrameGap>,
    pub(in crate::doc) native_frame: Option<crate::doc::paragraph::NativeFrameFacts>,
}

pub(in crate::doc) struct DirectInlinePictureFacts {
    pub(in crate::doc) location: Option<usize>,
    pub(in crate::doc) vanish: bool,
    /// The raise (+) or lowering (-) of the picture with its character.
    pub(in crate::doc) position: Option<f64>,
}

/// Effective semantics and visual formatting of a native rule control. The
/// producer still decides whether its reserved-story formatting is supported;
/// this fact does not replace U+0003/U+0004 with a text glyph or allocate media.
pub(in crate::doc) struct DirectRuleControlFacts {
    pub(in crate::doc) picture: crate::doc::character::Picture,
    pub(in crate::doc) run: Option<TextRun>,
    pub(in crate::doc) insertion: bool,
    pub(in crate::doc) deletion: bool,
}

/// A revision in the typography facts of its run.
pub(in crate::doc) fn revision_wire(
    revision: &docx_model::RunRevision,
) -> docx_model::RevisionTypographyWire {
    docx_model::RevisionTypographyWire {
        kind: revision.kind.clone(),
        id: docx_model::TypographyValueWire::default(),
        author: revision.author.clone(),
        date: revision.date.clone(),
        paired_move: false,
        inserted_by: revision.inserted_by.clone(),
    }
}

impl Formatting<'_> {
    pub(in crate::doc) fn direct_rule_control(
        &mut self,
        paragraph_style: usize,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<DirectRuleControlFacts, String> {
        let properties = self.run_properties_with_table(paragraph_style, None, fc, prm, prcs)?;
        Ok(DirectRuleControlFacts {
            picture: properties.picture,
            run: properties.direct_text_run(String::new(), &self.fonts)?,
            insertion: properties.direct_insertion().is_some(),
            deletion: properties.direct_deletion().is_some(),
        })
    }

    pub(in crate::doc) fn direct_numbering(
        &mut self,
        store: &mut numbering::direct::Store,
        reference: numbering::Reference,
        marker: &Properties,
        paragraph: &DocParagraph,
    ) -> Result<NumberingInfo, String> {
        let mut numbering =
            store.activate(&self.numbering, reference, marker, paragraph, &self.fonts)?;
        // The label of an inserted paragraph is part of the insertion, as the
        // DOCX parser reads `w:ins` in the mark's properties (ECMA-376
        // 17.13.5.16). It gives the label of a deleted mark no revision.
        if let (Some(facts), Some((author, _))) =
            (&mut numbering.font_facts, marker.direct_insertion())
        {
            facts.inserted_by = Some(self.revision_author(author)?.unwrap_or_default());
        }
        Ok(numbering)
    }

    pub(in crate::doc) fn direct_anchor_host_metrics(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<Option<AnchorHostMetrics>, String> {
        let properties =
            self.run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?;
        if !properties.picture.passive_special() {
            return Err(super::super::unsupported(
                "floating picture character is not passive-special",
            ));
        }
        if properties.direct_vanish() {
            return Ok(None);
        }
        let facts = properties.direct_font_facts(&self.fonts)?;
        Ok(Some(AnchorHostMetrics {
            font_size: facts.font_size.ok_or_else(|| {
                super::super::unsupported("floating picture host has no resolved font size")
            })?,
            font_family: facts.font_family,
            font_family_east_asia: facts.font_family_east_asia,
            bold: facts.bold,
            italic: facts.italic,
            anchor_occurrence_id: None,
            list_label: None,
        }))
    }

    pub(in crate::doc) fn direct_normal_style_font_size_pt(&mut self) -> Result<f64, String> {
        // MS-DOC 2.6.4 sprmSDxtCharSpace is relative to the Normal style,
        // not the paragraph mark or any visible body run's direct formatting.
        let normal = self.paragraph_base(0)?;
        normal.direct_font_size_pt()
    }

    pub(in crate::doc) fn direct_paragraph(
        &mut self,
        style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<DirectResolvedParagraph, String> {
        let resolved = self.resolve_paragraph_with_table(style, table_style, fc, prm, prcs)?;
        self.finish_direct_paragraph(resolved, style, style, table_style, fc, prm, prcs)
    }

    /// A paragraph of the final view with the properties of another one
    /// (`direct_model::final_view`), and the style of its runs. `from`: the
    /// character and piece modifier of that one's mark; `mark`: of its own.
    pub(in crate::doc) fn borrowed_paragraph(
        &mut self,
        place: Place,
        table_style: Option<TableFormattingKey>,
        from: Option<(usize, u16)>,
        mark: (usize, u16),
        prcs: &[&[u8]],
    ) -> Result<(DirectResolvedParagraph, usize), String> {
        // A paragraph without a source has the document defaults at the end of
        // a row, and its runs those of the default paragraph style, istd 0.
        let (style, run_style, (fc, prm)) = match from {
            Some(from) => {
                let style = self.paragraph_style(from.0)?;
                (style, style, from)
            }
            // No PAPX covers this position: no direct properties.
            None if place == Place::CellEnd => (super::STI_NIL, 0, (usize::MAX, 0)),
            None => (0, 0, (usize::MAX, 0)),
        };
        let resolved =
            self.resolve_paragraph_cascade(style, table_style, fc, prm, prcs, super::List::None)?;
        let mark = if place == Place::CellEnd || from.is_none() {
            mark
        } else {
            (fc, prm)
        };
        let mut direct = self.finish_direct_paragraph(
            resolved,
            style,
            run_style,
            table_style,
            mark.0,
            mark.1,
            prcs,
        )?;
        let paragraph = &mut direct.paragraph;
        match place {
            Place::BeforeTable | Place::StoryEnd => {
                paragraph.space_after = 0.0;
                paragraph.after_autospacing = None;
            }
            Place::BeforePageBreak => paragraph.page_break_before = false,
            Place::CellEnd => {}
        }
        if place == Place::BeforeTable {
            // It stands outside the table and so outside the table's frame.
            paragraph.frame_pr = None;
            direct.frame_gap = None;
            direct.native_frame = None;
        }
        Ok((direct, run_style))
    }

    #[allow(clippy::too_many_arguments)]
    fn finish_direct_paragraph(
        &mut self,
        mut resolved: super::ResolvedParagraph,
        style: usize,
        mark_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<DirectResolvedParagraph, String> {
        // Numbered resolution already acquired the unmodified paragraph mark;
        // plain paragraphs acquire it once here through the same run cascade.
        let mark = match resolved.paragraph_mark.take() {
            Some(mark) => mark,
            None => self.run_properties_with_table(mark_style, table_style, fc, prm, prcs)?,
        };
        let mut paragraph = resolved.properties.direct_paragraph();
        paragraph.outline_level = resolved.properties.direct_outline_level(style);
        // ECMA-376 17.3.1.9 compares paragraph styles; the DOCX renderer does
        // so through `style_id`. The DOC paragraph istd is that identity.
        paragraph.style_id = Some(style.to_string());
        let frame_gap = match resolved.properties.direct_frame() {
            Ok(frame) => {
                paragraph.frame_pr = frame.map(Box::new);
                None
            }
            Err(gap) => Some(gap),
        };
        let native_frame = resolved.properties.native_frame();
        if mark.direct_deletion().is_some() {
            // The view without markup joins the paragraph or leaves out the
            // row (`direct_model::final_view`).
            self.structural_deletion = true;
        } else if mark.direct_insertion().is_some() {
            // An inserted paragraph mark (ECMA-376 17.13.5.16 in the mark's
            // w:rPr) has no DOCX-model run to carry the revision, and the
            // DOCX reader does not show it either.
            crate::rejection::approximated("Word paragraph mark insertion", ());
        }
        paragraph.mark_vanish = mark.direct_vanish();
        let mark_facts = mark.direct_font_facts(&self.fonts)?;
        paragraph.default_font_size = mark_facts.font_size;
        paragraph.default_font_family = mark_facts.font_family.clone();
        paragraph.default_font_family_east_asia = mark_facts.font_family_east_asia.clone();
        paragraph.paragraph_mark_font_facts = Some(mark_facts);
        paragraph.paragraph_mark_color = mark.direct_color();
        Ok(DirectResolvedParagraph {
            paragraph,
            numbering: resolved.numbering,
            frame_gap,
            native_frame,
        })
    }

    /// Whether the font table gives `name` the symbol character set
    /// (MS-DOC 2.9.82 FFN chs).
    pub(in crate::doc) fn is_symbol_font(&self, name: &str) -> bool {
        self.symbol_fonts
            .iter()
            .any(|font| font.eq_ignore_ascii_case(name))
    }

    pub(in crate::doc) fn direct_text_run(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
        text: String,
    ) -> Result<Option<TextRun>, String> {
        let properties =
            self.run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?;
        let Some(mut run) = properties.direct_text_run(text, &self.fonts)? else {
            return Ok(None);
        };
        self.attach_revision(&properties, &mut run)?;
        Ok(Some(run))
    }

    /// A visible phonetic-guide run and its resolved default language, the
    /// language a DOCX `w:rt` run states in `w:lang/@w:val` (ECMA-376
    /// 17.3.2.20) and the only place the DOCX model carries that axis.
    pub(in crate::doc) fn direct_ruby_guide_run(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<Option<(TextRun, Option<&'static str>)>, String> {
        let Some(run) =
            self.direct_text_run(paragraph_style, table_style, fc, prm, prcs, String::new())?
        else {
            return Ok(None);
        };
        let languages = self
            .run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?
            .resolved_languages()?;
        Ok(Some((run, languages.default)))
    }

    fn attach_revision(&self, properties: &Properties, run: &mut TextRun) -> Result<(), String> {
        let Some(revision) = self.revision_of(properties)? else {
            return Ok(());
        };
        if let Some(wire) = run.typography_acquisition.as_mut() {
            wire.revision = Some(revision_wire(&revision));
        }
        run.revision = Some(revision);
        Ok(())
    }

    /// The revision of one character. Every inline character can carry one,
    /// not only text (a picture, a break, a drawing anchor).
    pub(in crate::doc) fn direct_revision(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<Option<docx_model::RunRevision>, String> {
        let properties =
            self.run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?;
        self.revision_of(&properties)
    }

    /// MS-DOC 2.6.1 sprmCFRMarkIns/sprmCFRMarkDel with their author index and
    /// DTTM (2.9.65) as the ECMA-376 17.13.5.18 `w:ins` / 17.13.5.14 `w:del`
    /// provenance the DOCX model carries. Text with both marks is the DOCX
    /// `w:del` inside a `w:ins`: a deletion that names the inserting author.
    /// MS-DOC has no revision identifier, so `id` stays absent, and no move
    /// marks: Word stores a move as a deletion and an insertion.
    fn revision_of(
        &self,
        properties: &Properties,
    ) -> Result<Option<docx_model::RunRevision>, String> {
        let insertion = properties.direct_insertion();
        let (kind, (author, date), inserted_by) = match (properties.direct_deletion(), insertion) {
            (Some(deletion), Some((author, _))) => (
                "deletion",
                deletion,
                Some(self.revision_author(author)?.unwrap_or_default()),
            ),
            (Some(deletion), None) => ("deletion", deletion, None),
            (None, Some(insertion)) => ("insertion", insertion, None),
            (None, None) => return Ok(None),
        };
        Ok(Some(docx_model::RunRevision {
            kind: kind.into(),
            id: None,
            author: self.revision_author(author)?,
            date: date.and_then(dttm),
            typography_id: docx_model::TypographyValueWire::default(),
            paired_move: false,
            inserted_by,
        }))
    }

    /// The SttbfRMark (2.9.290) name of a revision. "By default, this index
    /// is zero, which is the index of the 'Unknown' author": an index outside
    /// the table takes that default too. An empty table names nobody.
    fn revision_author(&self, index: Option<u16>) -> Result<Option<String>, String> {
        let authors = self.revision_authors.names()?;
        let mut index = usize::from(index.unwrap_or(0));
        if index >= authors.len() {
            index =
                crate::rejection::spec_default("Word revision author index outside SttbfRMark", 0);
        }
        Ok(authors.get(index).cloned())
    }

    /// MS-DOC 2.6.1 sprmCLbcCRJ on a U+000B line break (see
    /// `Properties::direct_line_break_lbc`).
    pub(in crate::doc) fn direct_line_break_lbc(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<crate::doc::character::LineBreakClear, String> {
        Ok(self
            .run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?
            .direct_line_break_lbc())
    }

    /// Resolve the CHPX cascade of a page or column break control. MS-DOC
    /// 1.3.1 treats these controls as characters, so they carry character
    /// formatting resolved through the 2.6.1 cascade like any other character.
    /// Only acquisition is performed: the existing atomic gate (unsupported
    /// character properties) applies even when that formatting is confined to
    /// the break. No visibility behavior is inferred for the break.
    pub(in crate::doc) fn direct_break_control(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<(), String> {
        self.run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?;
        Ok(())
    }

    /// Resolve the CHPX cascade once for an inline-picture character. Visibility
    /// is a run property just as it is for text; picture acquisition must not
    /// create a resource for a vanished run.
    pub(in crate::doc) fn direct_inline_picture_facts(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<DirectInlinePictureFacts, String> {
        let properties =
            self.run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?;
        Ok(DirectInlinePictureFacts {
            location: properties.picture.inline_location()?,
            vanish: properties.direct_vanish(),
            position: properties.direct_position_pt()?,
        })
    }

    /// The raise (+) or lowering (-) of a character, in points.
    pub(in crate::doc) fn direct_position_pt(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<Option<f64>, String> {
        self.run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?
            .direct_position_pt()
    }
}

impl<'a> Formatting<'a> {
    /// A link run (see `direct_model::fields::Link`). Inside a TOC result the
    /// DOCX parser replaces the run's color and underline state with the
    /// paragraph-level (style and table style) character properties.
    /// The run of a character whose properties are needed although it is
    /// hidden text: the zero-width host of a hidden note reference.
    pub(in crate::doc) fn direct_shown_text_run(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<Option<TextRun>, String> {
        let properties = self
            .run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?
            .shown();
        let mut run = properties.direct_text_run(String::new(), &self.fonts)?;
        if let Some(run) = &mut run {
            self.attach_revision(&properties, run)?;
        }
        Ok(run)
    }

    pub(in crate::doc) fn direct_link_text_run(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
        in_toc: bool,
    ) -> Result<Option<TextRun>, String> {
        let mut properties =
            self.run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?;
        if in_toc {
            let base = self.paragraph_base_with_table(paragraph_style, table_style)?;
            properties.take_link_display_from(&base);
        }
        let mut run = properties.direct_text_run(String::new(), &self.fonts)?;
        if let Some(run) = &mut run {
            self.attach_revision(&properties, run)?;
        }
        Ok(run)
    }

    /// MS-DOC 2.6.1 sprmCFSpec + sprmCFData + sprmCPicLocation and 2.9.158
    /// NilPICFAndBinData: the binData of a binary-data character (a form
    /// field, hyperlink or add-in field payload), bounded by its lcb.
    pub(in crate::doc) fn direct_binary_data(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<&'a [u8], String> {
        let invalid = || super::super::unsupported("invalid Word binary-data character");
        let picture = self
            .run_properties_with_table(paragraph_style, table_style, fc, prm, prcs)?
            .picture;
        if !picture.special || !picture.data || picture.ole || picture.object {
            return Err(invalid());
        }
        let offset = picture
            .location
            .and_then(|location| usize::try_from(location).ok())
            .ok_or_else(invalid)?;
        let data = self.data;
        let header = data.get(offset..offset + 6).ok_or_else(invalid)?;
        let length = i32::from_le_bytes([header[0], header[1], header[2], header[3]]);
        if u16::from_le_bytes([header[4], header[5]]) != 0x44 {
            return Err(invalid());
        }
        usize::try_from(length)
            .ok()
            .filter(|length| *length >= 0x44)
            .and_then(|length| data.get(offset + 0x44..offset + length))
            .ok_or_else(invalid)
    }
}

/// The SttbfRMark bytes, `None` outside the table stream, and their names
/// once a revision has needed them.
pub(super) struct RevisionAuthors<'a> {
    bytes: Option<&'a [u8]>,
    names: std::cell::OnceCell<Vec<String>>,
}

impl<'a> From<Option<&'a [u8]>> for RevisionAuthors<'a> {
    fn from(bytes: Option<&'a [u8]>) -> Self {
        Self {
            bytes,
            names: std::cell::OnceCell::new(),
        }
    }
}

impl RevisionAuthors<'_> {
    fn names(&self) -> Result<&[String], String> {
        if let Some(names) = self.names.get() {
            return Ok(names);
        }
        let bytes = self.bytes.ok_or_else(|| {
            crate::rejection::corrupt("Word revision author table outside table stream")
        })?;
        let names = revision_authors(bytes)?;
        Ok(self.names.get_or_init(|| names))
    }
}

/// MS-DOC 2.9.290 SttbfRMark: an extended (UTF-16) STTB without extra data.
fn revision_authors(bytes: &[u8]) -> Result<Vec<String>, String> {
    use super::super::{u16_at, unsupported};
    if bytes.is_empty() {
        return Ok(Vec::new());
    }
    if u16_at(bytes, 0)? != 0xffff || u16_at(bytes, 4)? != 0 {
        return Err(unsupported("invalid Word revision author table"));
    }
    let count = usize::from(u16_at(bytes, 2)?);
    let mut offset = 6;
    let mut authors = Vec::with_capacity(count.min(bytes.len() / 2));
    for _ in 0..count {
        let length = usize::from(u16_at(bytes, offset)?);
        offset += 2;
        let units = bytes
            .get(offset..offset + length * 2)
            .ok_or_else(|| unsupported("truncated Word revision author name"))?
            .as_chunks::<2>()
            .0
            .iter()
            .map(|pair| u16::from_le_bytes(*pair))
            .collect::<Vec<_>>();
        authors.push(
            String::from_utf16(&units)
                .map_err(|_| unsupported("invalid Word revision author name"))?,
        );
        offset += length * 2;
    }
    Ok(authors)
}

/// MS-DOC 2.9.65 DTTM as an ECMA-376 `w:date` xsd:dateTime. A DTTM whose day
/// or month is zero "MUST be ignored"; any other field outside its range
/// leaves the revision without a date as well.
fn dttm(value: u32) -> Option<String> {
    let minute = value & 0x3f;
    let hour = (value >> 6) & 0x1f;
    let day = (value >> 11) & 0x1f;
    let month = (value >> 16) & 0x0f;
    let year = 1900 + ((value >> 20) & 0x1ff);
    if day == 0 || month == 0 {
        return None;
    }
    if minute > 59 || hour > 23 || month > 12 {
        crate::rejection::ignored_value("invalid Word revision date");
        return None;
    }
    Some(format!(
        "{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:00Z"
    ))
}

#[cfg(test)]
mod revision_tests {
    use super::*;

    #[test]
    fn revision_author_table_and_dttm_decode_per_ms_doc() {
        let mut table = vec![0xff, 0xff, 2, 0, 0, 0];
        for name in ["Unknown", "Jim"] {
            table.extend((name.len() as u16).to_le_bytes());
            for unit in name.encode_utf16() {
                table.extend(unit.to_le_bytes());
            }
        }
        assert_eq!(revision_authors(&table).unwrap(), ["Unknown", "Jim"]);
        assert!(revision_authors(&table[..table.len() - 1]).is_err());
        assert!(revision_authors(&[0, 0, 0, 0, 0, 0]).is_err());
        assert!(revision_authors(&[]).unwrap().is_empty());
        // 0x86A12D2E: 2006-01-05 20:46 (Thursday).
        assert_eq!(dttm(0x86a1_2d2e).as_deref(), Some("2006-01-05T20:46:00Z"));
        assert_eq!(dttm(0), None);
        // Hour 24, and month 13.
        assert_eq!(dttm(0x86a1_2e00), None);
        assert_eq!(dttm(0x86ad_2d2e), None);
    }
}
