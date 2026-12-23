//! What an FFN (MS-DOC 2.9.82) records about its font besides the name, in
//! the terms of the WordprocessingML font table (ECMA-376 §17.8.3), so a DOC
//! and a DOCX that name the same font give the renderer the same facts: the
//! fallback of a font the host lacks comes from them, never from its name.

use docx_model::Document;
use std::collections::BTreeMap;

/// Bound on one retained alternate name, in UTF-8 bytes, that of the DOCX
/// parser (`MAX_FONT_ALT_NAME_BYTES`). A font family name has at most 31
/// UTF-16 code units in a GDI LOGFONT.
const MAX_ALTERNATE_NAME_BYTES: usize = 128;

/// Font name to each recorded fact. The first FFN of a name owns it.
#[derive(Debug, Default, PartialEq, Eq)]
pub(in crate::doc) struct FontRecords {
    /// §17.8.3.10 w:family.
    classes: BTreeMap<String, String>,
    /// §17.8.3.14 w:pitch.
    pitches: BTreeMap<String, String>,
    /// §17.8.3.2 w:charset.
    charsets: BTreeMap<String, String>,
    /// §17.8.3.13 w:panose1.
    panoses: BTreeMap<String, String>,
    /// §17.8.3.20 w:sig csb0.
    code_pages: BTreeMap<String, String>,
    /// §17.8.3.1 w:altName.
    alternates: BTreeMap<String, Vec<String>>,
}

impl FontRecords {
    /// Adds the font `name` of an FFN record, given without its size byte and
    /// at least 39 bytes long: FFID, wWeight, chs, ixchSzAlt, panose (offset
    /// 5), fs (offset 15: fsUsb, 16 bytes, then fsCsb0) and the names.
    pub(super) fn add(&mut self, name: &str, ffn: &[u8]) {
        if name.is_empty() || self.charsets.contains_key(name) {
            return;
        }
        let record = |facts: &mut BTreeMap<String, String>, value: String| {
            facts.insert(name.to_string(), value);
        };
        // MS-DOC 2.9.80 FFID: prq in bits 0-1, ff in bits 4-6.
        if let Some(pitch) = ["default", "fixed", "variable"].get(usize::from(ffn[0] & 3)) {
            record(&mut self.pitches, (*pitch).to_string());
        }
        if let Some(class) = ["auto", "roman", "swiss", "modern", "script", "decorative"]
            .get(usize::from(ffn[0] >> 4 & 7))
        {
            record(&mut self.classes, (*class).to_string());
        }
        record(&mut self.charsets, format!("{:02X}", ffn[3]));
        // PANOSE "Any" records nothing. A signature without code pages does:
        // the producer had no such font (`documentFamilyLineClasses` in
        // packages/docx/src/layout/production-services.ts).
        let panose = &ffn[5..15];
        if panose.iter().any(|byte| *byte != 0) {
            let digits = panose.iter().map(|byte| format!("{byte:02X}")).collect();
            record(&mut self.panoses, digits);
        }
        let code_pages = u32::from_le_bytes([ffn[31], ffn[32], ffn[33], ffn[34]]);
        record(&mut self.code_pages, format!("{code_pages:08X}"));
        // An unusable alternate name leaves the font without one.
        let alternate = match ffn[4] {
            0 => None,
            start => super::ffn_string(&ffn[39..], start.into())
                .and_then(|units| String::from_utf16(&units).ok()),
        };
        if let Some(alternate) = alternate.filter(|other| {
            !other.trim().is_empty()
                && other.len() <= MAX_ALTERNATE_NAME_BYTES
                && other.trim().to_lowercase() != name.trim().to_lowercase()
        }) {
            self.alternates.insert(name.to_string(), vec![alternate]);
        }
    }

    /// Gives every alternate name without a record of its own the record of
    /// its font, as the DOCX parser does: it is the same font. Called once,
    /// after the last `add`.
    pub(super) fn share_with_alternates(&mut self) {
        let shared: Vec<_> = self
            .alternates
            .iter()
            .flat_map(|(name, others)| others.iter().map(move |other| (name, other)))
            .filter(|(_, other)| !self.charsets.contains_key(*other))
            .map(|(name, other)| (name.clone(), other.clone()))
            .collect();
        for (name, other) in shared {
            for facts in [
                &mut self.classes,
                &mut self.pitches,
                &mut self.charsets,
                &mut self.panoses,
                &mut self.code_pages,
            ] {
                if let Some(value) = facts.get(&name).cloned() {
                    facts.entry(other.clone()).or_insert(value);
                }
            }
        }
    }

    /// The text the records add to the model, in bytes.
    pub(in crate::doc) fn byte_len(&self) -> usize {
        let facts = [
            &self.classes,
            &self.pitches,
            &self.charsets,
            &self.panoses,
            &self.code_pages,
        ];
        let facts = facts
            .into_iter()
            .flatten()
            .map(|(name, value)| name.len() + value.len());
        let alternates = self
            .alternates
            .iter()
            .map(|(name, others)| name.len() + others.iter().map(String::len).sum::<usize>());
        facts.chain(alternates).sum()
    }

    /// Moves the records into the document's font table facts.
    pub(in crate::doc) fn store(self, document: &mut Document) {
        document.font_family_classes = self.classes;
        document.font_family_pitches = self.pitches;
        document.font_family_charsets = self.charsets;
        document.font_family_panoses = self.panoses;
        document.font_family_code_pages = self.code_pages;
        document.font_family_alt_names = self.alternates;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// An FFN without its size byte. `names` holds its own NULs.
    fn ffn(ffid: u8, chs: u8, alt: u8, panose: [u8; 10], csb0: u32, names: &str) -> Vec<u8> {
        let mut font = vec![0; 39];
        font[0] = ffid;
        font[3] = chs;
        font[4] = alt;
        font[5..15].copy_from_slice(&panose);
        font[31..35].copy_from_slice(&csb0.to_le_bytes());
        font.extend(names.encode_utf16().flat_map(u16::to_le_bytes));
        font
    }

    #[test]
    fn records_what_the_ffn_states_in_font_table_terms() {
        let mut records = FontRecords::default();
        let panose = [2, 2, 4, 0, 0, 0, 0, 0, 0, 0];
        // Fixed pitch, TrueType, roman; Japanese character set and code page.
        let font = ffn(0x15, 0x80, 5, panose, 0x0002_0009, "Font\0Alternate\0");
        records.add("Font", &font);
        let mut document = Document::default();
        records.store(&mut document);
        assert_eq!(document.font_family_classes["Font"], "roman");
        assert_eq!(document.font_family_pitches["Font"], "fixed");
        assert_eq!(document.font_family_charsets["Font"], "80");
        assert_eq!(document.font_family_panoses["Font"], "02020400000000000000");
        assert_eq!(document.font_family_code_pages["Font"], "00020009");
        assert_eq!(document.font_family_alt_names["Font"], ["Alternate"]);
    }

    #[test]
    fn a_zero_panose_and_reserved_values_record_nothing() {
        let mut records = FontRecords::default();
        records.add("Font", &ffn(0x73, 0, 0, [0; 10], 0, "Font\0"));
        let expected = FontRecords {
            charsets: BTreeMap::from([("Font".to_string(), "00".to_string())]),
            code_pages: BTreeMap::from([("Font".to_string(), "00000000".to_string())]),
            ..FontRecords::default()
        };
        assert_eq!(records, expected);
        assert_eq!(records.byte_len(), 6 + 12);
    }

    #[test]
    fn an_unusable_alternate_name_is_left_out() {
        let long = format!("Font\0{}\0", "a".repeat(129));
        for (alt, names) in [
            (5, "Font\0Al"),
            (200, "Font\0"),
            (5, "Font\0\0"),
            (5, "Font\0 \0"),
            (5, "Font\0FONT\0"),
            (5, long.as_str()),
        ] {
            let mut records = FontRecords::default();
            records.add("Font", &ffn(0, 0, alt, [0; 10], 0, names));
            assert!(records.alternates.is_empty(), "{alt} {names:?}");
        }
    }

    #[test]
    fn an_alternate_name_without_a_record_takes_that_of_its_font() {
        let mut records = FontRecords::default();
        records.add(
            "Font",
            &ffn(0x11, 0x80, 5, [0; 10], 0x20000, "Font\0Alias\0"),
        );
        records.add("Other", &ffn(0x22, 0x80, 6, [0; 10], 0, "Other\0Own\0"));
        records.add("Own", &ffn(3, 0, 0, [0; 10], 1, "Own\0"));
        records.share_with_alternates();
        assert_eq!(records.classes["Alias"], "roman");
        assert_eq!(records.pitches["Alias"], "fixed");
        assert_eq!(records.charsets["Alias"], "80");
        assert_eq!(records.code_pages["Alias"], "00020000");
        assert_eq!(records.classes["Own"], "auto");
        assert!(!records.pitches.contains_key("Own"));
        assert_eq!(records.charsets["Own"], "00");
        assert_eq!(records.code_pages["Own"], "00000001");
    }

    #[test]
    fn the_first_record_of_a_name_owns_it_and_an_empty_slot_records_nothing() {
        let mut records = FontRecords::default();
        records.add("", &ffn(0x12, 0, 0, [0; 10], 0, "\0"));
        assert_eq!(records, FontRecords::default());
        records.add("Font", &ffn(0x12, 0, 0, [0; 10], 0, "Font\0"));
        records.add("Font", &ffn(0x22, 0xee, 0, [2; 10], 2, "Font\0"));
        assert_eq!(records.classes["Font"], "roman");
        assert_eq!(records.charsets["Font"], "00");
        assert_eq!(records.code_pages["Font"], "00000000");
        assert!(records.panoses.is_empty());
    }
}
