//! MS-DOC 2.3.3 / 2.8.22: six separators then six stories per section.
//! Empty header/footer CP ranges inherit; reserved separator slots never inherit.
use super::{
    header_fields, read_story_range, sections, u32_at, unsupported, Story, MAX_STORY_CONTROLS,
};
use std::ops::Range;

pub(super) struct Headers<'a> {
    pub story: Story<'a>,
    pub entries: Vec<Entry>,
    fields: header_fields::Table,
    separators: [SeparatorRange; 6],
}

struct SeparatorRange {
    cp: Range<usize>,
    text: Range<usize>,
}

/// One reserved story in the aggregate header document, before any rendering
/// policy. MS-DOC 2.3.3/2.8.22: equal CPs are empty without a guard; otherwise
/// only the final CR is the guard. A preceding content CR is not removed.
pub(in crate::doc) struct SeparatorStory<'a> {
    pub(in crate::doc) cp: Range<usize>,
    pub(in crate::doc) content_cp: Range<usize>,
    pub(in crate::doc) guard_cp: Option<usize>,
    pub(in crate::doc) content: &'a str,
}

pub(super) struct Entry {
    pub index: usize,
    pub cp: usize,
    pub text: Range<usize>,
}

impl Headers<'_> {
    pub fn attach_references(&self, sections: &mut [sections::Section]) -> Result<(), String> {
        attach_entries(&self.entries, sections)
    }

    pub(in crate::doc) fn entry(&self, index: usize) -> Option<&Entry> {
        self.entries
            .binary_search_by_key(&index, |entry| entry.index)
            .ok()
            .map(|position| &self.entries[position])
    }

    pub(in crate::doc) fn entry_text<'a>(&'a self, entry: &Entry) -> &'a str {
        &self.story.text[entry.text.clone()]
    }

    /// The raw text of separator story `index` (0-2 footnote separator,
    /// continuation separator and continuation notice; 3-5 the endnote ones).
    pub(in crate::doc) fn separator_text(&self, index: usize) -> &str {
        &self.story.text[self.separators[index].text.clone()]
    }

    pub(in crate::doc) fn separator(&self, index: usize) -> SeparatorStory<'_> {
        let range = &self.separators[index];
        let guard_cp = (range.cp.start != range.cp.end).then(|| range.cp.end - 1);
        let content_end = range.text.end - usize::from(guard_cp.is_some());
        SeparatorStory {
            cp: range.cp.clone(),
            content_cp: range.cp.start..guard_cp.unwrap_or(range.cp.end),
            guard_cp,
            content: &self.story.text[range.text.start..content_end],
        }
    }

    /// MS-DOC 2.8.25 PlcfFldHdr, with CPs relative to the header document.
    pub(in crate::doc) fn fields(&self) -> &header_fields::Table {
        &self.fields
    }
}

fn attach_entries(entries: &[Entry], sections: &mut [sections::Section]) -> Result<(), String> {
    for entry in entries {
        sections
            .get_mut(entry.section())
            .ok_or_else(|| unsupported("Word header references an absent section"))?
            .attach_header_footer_reference(entry.section_reference())?;
    }
    Ok(())
}

impl Entry {
    fn section_reference(&self) -> sections::HeaderFooterReference {
        sections::HeaderFooterReference {
            kind: if matches!(self.index % 6, 0 | 1 | 4) {
                sections::HeaderFooterKind::Header
            } else {
                sections::HeaderFooterKind::Footer
            },
            variant: match self.index % 6 {
                0 | 2 => sections::HeaderFooterVariant::Even,
                1 | 3 => sections::HeaderFooterVariant::Default,
                _ => sections::HeaderFooterVariant::First,
            },
            index: self.index,
        }
    }
    pub fn section(&self) -> usize {
        self.index / 6
    }
    #[cfg(test)]
    pub fn variant(&self) -> sections::HeaderFooterVariant {
        self.section_reference().variant
    }
}

pub(super) fn read<'a>(
    word: &[u8],
    table: &[u8],
    clx: &'a [u8],
    sections: usize,
) -> Result<Option<Headers<'a>>, String> {
    let length = u32_at(word, 0x54)? as usize; // FibRgLw97.ccpHdd
    let size = u32_at(word, 0xf6)? as usize; // FibRgFcLcb97.lcbPlcfHdd
    if length == 0 && size == 0 {
        return Ok(None);
    }
    if size == 0 || sections == 0 || sections > 16384 {
        return Err(unsupported("inconsistent Word header document"));
    }
    // CP-only PLC: story starts, final story end, and one undefined CP.
    let count = 6 + sections * 6;
    let offset = u32_at(word, 0xf2)? as usize;
    let plc = |size: usize| {
        table
            .get(offset..)
            .and_then(|b| b.get(..size))
            .ok_or_else(|| unsupported("Word header table outside its stream"))
    };
    if length == 0 {
        // An empty header document whose writer still stored the table: every
        // story is empty (all CPs 0), with or without the trailing undefined
        // CP. That is the same document as one with no PlcfHdd.
        if size != (count + 1) * 4 && size != (count + 2) * 4 {
            return Err(unsupported("inconsistent Word header document"));
        }
        if plc(size)?.iter().any(|byte| *byte != 0) {
            return Err(unsupported("inconsistent Word header document"));
        }
        return Ok(None);
    }
    if size != (count + 2) * 4 {
        return Err(unsupported("invalid Word header table length"));
    }
    let plc = plc(size)?;
    let mut cps = Vec::with_capacity(count + 1);
    for i in 0..=count {
        let cp = u32_at(plc, i * 4)? as usize;
        if cp >= length || cps.last().is_some_and(|previous| cp < *previous) {
            return Err(unsupported("invalid Word header character range"));
        }
        cps.push(cp);
    }
    if cps[0] != 0 || cps[count] != length - 1 {
        return Err(unsupported("Word header story coverage mismatch"));
    }
    let main = u32_at(word, 0x4c)? as usize;
    let footnotes = u32_at(word, 0x50)? as usize;
    if main > i32::MAX as usize || footnotes > i32::MAX as usize {
        return Err(unsupported("negative Word story length"));
    }
    let start = main
        .checked_add(footnotes)
        .ok_or_else(|| unsupported("Word header range overflow"))?;
    let story = read_story_range(word, clx, start, length)?;
    if story
        .text
        .bytes()
        .filter(|b| *b < 32)
        .take(MAX_STORY_CONTROLS + 1)
        .count()
        > MAX_STORY_CONTROLS
    {
        return Err(crate::rejection::resource(
            "Word header structure budget exceeded",
        ));
    }
    let (entries, separators) = split(&story.text, &cps)?;
    let fields = header_fields::Table::read(word, table, length)?;
    Ok(Some(Headers {
        story,
        entries,
        fields,
        separators,
    }))
}

fn split(text: &str, cps: &[usize]) -> Result<(Vec<Entry>, [SeparatorRange; 6]), String> {
    // One forward UTF-16/UTF-8 translation for the aggregate header document:
    // no per-header scanning/cloning of the whole piece/property table.
    let mut chars = text.char_indices();
    let (mut cp, mut byte) = (0, 0);
    let mut offsets = Vec::with_capacity(cps.len());
    for target in cps {
        while cp < *target {
            let (at, ch) = chars
                .next()
                .ok_or_else(|| unsupported("truncated Word header text"))?;
            cp += ch.len_utf16();
            byte = at + ch.len_utf8();
        }
        if cp != *target {
            return Err(unsupported(
                "Word header boundary splits a Unicode character",
            ));
        }
        offsets.push(byte);
    }
    let separators = std::array::from_fn(|i| SeparatorRange {
        cp: cps[i]..cps[i + 1],
        text: offsets[i]..offsets[i + 1],
    });
    let mut entries = Vec::new();
    for i in 0..cps.len() - 1 {
        if cps[i] == cps[i + 1] {
            continue;
        }
        let content = &text[offsets[i]..offsets[i + 1]];
        if !content.ends_with('\r')
            || (i >= 6 && !content.ends_with("\r\r") && !content.ends_with("\u{7}\r"))
        {
            return Err(unsupported(
                "Word header story lacks its paragraph/guard mark",
            ));
        }
        if i >= 6 {
            // Resource policy: parts and per-part relationships are retained
            // until packaging, independently of the compressed byte ceiling.
            if entries.len() >= 4096 {
                return Err(crate::rejection::resource(
                    "Word header part budget exceeded",
                ));
            }
            entries.push(Entry {
                index: i - 6,
                cp: cps[i],
                text: offsets[i]..offsets[i + 1] - 1,
            });
        }
    }
    Ok((entries, separators))
}

#[cfg(test)]
mod tests {
    use super::*;
    fn fixture() -> (Vec<u8>, Vec<u8>, Vec<u8>) {
        let text = "BODY\rFTN\rA\r\r\r";
        let mut word = vec![0; 1024];
        word[0x4c..0x50].copy_from_slice(&5u32.to_le_bytes());
        word[0x50..0x54].copy_from_slice(&4u32.to_le_bytes());
        word[0x54..0x58].copy_from_slice(&4u32.to_le_bytes());
        word[0xf6..0xfa].copy_from_slice(&56u32.to_le_bytes());
        for (i, unit) in text.encode_utf16().enumerate() {
            word[512 + i * 2..514 + i * 2].copy_from_slice(&unit.to_le_bytes());
        }
        let mut table = vec![0; 32];
        for _ in 0..5 {
            table.extend(3u32.to_le_bytes());
        }
        table.extend(u32::MAX.to_le_bytes());
        let mut clx = vec![2];
        clx.extend(16u32.to_le_bytes());
        clx.extend(0u32.to_le_bytes());
        clx.extend((text.len() as u32).to_le_bytes());
        clx.extend([0, 0]);
        clx.extend(512u32.to_le_bytes());
        clx.extend([0, 0]);
        (word, table, clx)
    }

    #[test]
    fn reads_header_after_footnotes_and_ignores_undefined_final_cp() {
        let (word, table, clx) = fixture();
        let headers = read(&word, &table, &clx, 1).unwrap().unwrap();
        assert_eq!(headers.story.text, "A\r\r\r");
        assert_eq!(headers.entries.len(), 1);
        assert_eq!(headers.entries[0].index, 1);
        assert_eq!(headers.story.position(0).unwrap().1, 530);
        assert_eq!(&headers.story.text[headers.entries[0].text.clone()], "A\r");
    }

    #[test]
    fn separator_stories_preserve_cp_and_remove_only_the_guard() {
        let slots = ["\u{3}\r\r", "", "\r", "\r\r", "\u{4}\r\r", "😀\r\r"];
        let header = format!("{}\r", slots.concat());
        let text = format!("BODY\rFTN\r{header}");
        let (mut word, mut table, mut clx) = fixture();
        word[0x54..0x58].copy_from_slice(&(header.encode_utf16().count() as u32).to_le_bytes());
        for (i, unit) in text.encode_utf16().enumerate() {
            word[512 + i * 2..514 + i * 2].copy_from_slice(&unit.to_le_bytes());
        }
        clx[9..13].copy_from_slice(&(text.encode_utf16().count() as u32).to_le_bytes());
        table.clear();
        table.extend(0u32.to_le_bytes());
        let mut end = 0u32;
        for slot in slots {
            end += slot.encode_utf16().count() as u32;
            table.extend(end.to_le_bytes());
        }
        for _ in 0..6 {
            table.extend(end.to_le_bytes());
        }
        table.extend(u32::MAX.to_le_bytes());
        let headers = read(&word, &table, &clx, 1).unwrap().unwrap();
        let expected = [
            (0..3, 0..2, Some(2), "\u{3}\r"),
            (3..3, 3..3, None, ""),
            (3..4, 3..3, Some(3), ""),
            (4..6, 4..5, Some(5), "\r"),
            (6..9, 6..8, Some(8), "\u{4}\r"),
            (9..13, 9..12, Some(12), "😀\r"),
        ];
        for (index, (cp, content_cp, guard_cp, content)) in expected.into_iter().enumerate() {
            let separator = headers.separator(index);
            assert_eq!(separator.cp, cp);
            assert_eq!(separator.content_cp, content_cp);
            assert_eq!(separator.guard_cp, guard_cp);
            assert_eq!(separator.content, content);
            // The separator CP is relative to the header document; its piece
            // lookup still reaches the physical stream after main + notes.
            if let Some(guard) = guard_cp {
                assert_eq!(headers.story.position(guard).unwrap().1, 530 + guard * 2);
            }
        }
    }

    #[test]
    fn rejects_inconsistent_or_unbounded_header_metadata() {
        for (offset, value) in [
            (0x54, 0),
            (0x54, 3),
            (0xf6, 0),
            (0xf6, 55),
            (0xf2, u32::MAX),
            (0x50, u32::MAX),
            (0x54, 64 * 1024 * 1024 + 1),
        ] {
            let (mut word, table, clx) = fixture();
            word[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
            assert!(read(&word, &table, &clx, 1).is_err());
        }
        let (mut word, table, clx) = fixture();
        assert!(read(&word, &table, &clx, 0).is_err());
        assert!(read(&word, &table, &clx, 2).is_err());
        word[0x54..0x58].fill(0);
        word[0xf6..0xfa].fill(0);
        word[0xf2..0xf6].fill(255);
        assert!(read(&word, &[], &clx, 0).unwrap().is_none());
        let text = "\r\r".repeat(4097);
        let mut cps = vec![0; 7];
        cps.extend((1..=4097).map(|n| n * 2));
        assert!(split(&text, &cps).is_err());
    }
    #[test]
    fn an_all_empty_table_without_header_text_is_no_header_document() {
        // ccpHdd = 0 with every story CP at 0, stored with or without the
        // trailing undefined CP.
        for cps in [13, 14] {
            let (mut word, _, clx) = fixture();
            word[0x54..0x58].fill(0);
            word[0xf6..0xfa].copy_from_slice(&(cps * 4u32).to_le_bytes());
            let table = vec![0; 32 + 56];
            assert!(read(&word, &table, &clx, 1).unwrap().is_none(), "{cps}");
            // A non-empty story, another length, or a table outside its
            // stream stays inconsistent.
            let mut nonempty = table.clone();
            nonempty[4] = 1;
            assert!(read(&word, &nonempty, &clx, 1).is_err());
            assert!(read(&word, &table[..cps as usize * 4 - 1], &clx, 1).is_err());
        }
        let (mut word, _, clx) = fixture();
        word[0x54..0x58].fill(0);
        word[0xf6..0xfa].copy_from_slice(&60u32.to_le_bytes());
        assert!(read(&word, &[0; 64], &clx, 1).is_err());
    }

    #[test]
    fn distinguishes_inherited_and_explicit_blank_across_sections() {
        // Skip six separators; first default header is text, second is inherited,
        // third is an explicit empty paragraph. An astral scalar counts as 2 CPs.
        let text = "A😀\r\r\r\r\r";
        let mut cps = vec![0; 7];
        cps.extend([0, 5, 5, 5, 5, 5]);
        cps.extend([5; 6]);
        cps.extend([5, 7, 7, 7, 7, 7]);
        let entries = split(text, &cps).unwrap().0;
        assert_eq!(entries.len(), 2);
        assert_eq!(entries[0].section(), 0);
        assert_eq!(&text[entries[0].text.clone()], "A😀\r");
        assert_eq!(entries[1].section(), 2);
        assert_eq!(&text[entries[1].text.clone()], "\r");
        assert_eq!(entries[1].variant(), sections::HeaderFooterVariant::Default);
        let mut sections = [
            sections::Section::for_test(1, 2),
            sections::Section::for_test(2, 2),
            sections::Section::for_test(3, 2),
        ];
        attach_entries(&entries, &mut sections).unwrap();
        assert_eq!(sections[0].header_footer_references()[1].unwrap().index, 1);
        assert!(sections[1]
            .header_footer_references()
            .iter()
            .all(Option::is_none));
        assert_eq!(sections[2].header_footer_references()[1].unwrap().index, 13);
    }

    #[test]
    fn attaches_all_six_typed_slots_in_section_order() {
        let entries: Vec<_> = (0..12)
            .map(|index| Entry {
                index,
                cp: 0,
                text: 0..0,
            })
            .collect();
        let mut sections = [
            sections::Section::for_test(1, 2),
            sections::Section::for_test(2, 2),
        ];
        attach_entries(&entries, &mut sections).unwrap();
        use sections::{
            HeaderFooterKind::{Footer, Header},
            HeaderFooterVariant::{Default, Even, First},
        };
        let expected = [
            (Header, Even),
            (Header, Default),
            (Footer, Even),
            (Footer, Default),
            (Header, First),
            (Footer, First),
        ];
        for (section_index, section) in sections.iter().enumerate() {
            for (slot, reference) in section.header_footer_references().iter().enumerate() {
                assert_eq!(reference.unwrap().index, section_index * 6 + slot);
                assert_eq!(
                    (reference.unwrap().kind, reference.unwrap().variant),
                    expected[slot]
                );
            }
        }
        let before = *sections[0].header_footer_references();
        assert!(attach_entries(&entries[..1], &mut sections).is_err());
        assert_eq!(*sections[0].header_footer_references(), before);
        assert!(attach_entries(&entries[6..7], &mut sections[..1]).is_err());
    }
    #[test]
    fn rejects_broken_guards_unicode_boundaries_and_short_text() {
        for (text, end) in [("A\r", 2), ("😀\r\r", 1), ("A\r\r", 5)] {
            let mut cps = vec![0; 7];
            cps.push(end);
            assert!(split(text, &cps).is_err());
        }
    }
}
