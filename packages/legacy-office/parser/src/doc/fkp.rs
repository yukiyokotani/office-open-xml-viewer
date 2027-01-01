//! Physical text offsets, not logical piece order, select FKP properties.
//! [MS-DOC] 2.4.6.1/2, ChpxFkp, PapxFkp, PapxInFkp and PlcBteChpx/Papx.

use super::sprm::{Budget, Sprms};
use super::{u16_at, u32_at, unsupported};

#[derive(Clone, Copy)]
pub enum Kind {
    Character,
    Paragraph,
}

pub struct Run<'a> {
    pub start: usize,
    pub end: usize,
    pub properties: &'a [u8],
}

#[derive(Default)]
pub struct Index<'a>(Vec<Run<'a>>);

impl<'a> Index<'a> {
    pub fn read(word: &'a [u8], table: &[u8], kind: Kind) -> Result<Self, String> {
        let offset = match kind {
            Kind::Character => 0xfa,
            Kind::Paragraph => 0x102,
        };
        let plc = table_part(word, table, offset)?;
        if plc.is_empty() {
            return Ok(Self::default());
        }
        if plc.len() < 4 || (plc.len() - 4) % 8 != 0 {
            return Err(unsupported("invalid Word formatting page table"));
        }
        let count = (plc.len() - 4) / 8;
        // Resource policy, not a file-format limit. Borrow properties instead
        // of copying each overlapping FKP payload into every run.
        if count > 65_536 {
            return Err(crate::rejection::resource(
                "Word formatting page budget exceeded",
            ));
        }
        let mut runs = Vec::new();
        let mut paragraph_sprm_budget = Budget::default();
        for i in 0..count {
            let lower = u32_at(plc, i * 4)? as usize;
            let upper = u32_at(plc, i * 4 + 4)? as usize;
            if lower >= upper {
                return Err(unsupported("unordered Word formatting page ranges"));
            }
            let pn = u32_at(plc, (count + 1) * 4 + i * 4)? & 0x003f_ffff;
            let start = pn as usize * 512;
            let page = word
                .get(start..start + 512)
                .ok_or_else(|| unsupported("Word formatting page outside WordDocument"))?;
            let n = page[511] as usize;
            let (maximum, stride) = match kind {
                Kind::Character => (101, 1),
                Kind::Paragraph => (29, 13),
            };
            if runs.len() + n > 1_000_000 {
                return Err(crate::rejection::resource(
                    "Word formatting run retention budget exceeded",
                ));
            }
            if n == 0 || n > maximum {
                return Err(unsupported(
                    "invalid or excessive Word formatting run count",
                ));
            }
            let pointers = (n + 1) * 4;
            let payload_start = pointers + n * stride;
            for j in 0..n {
                let start = u32_at(page, j * 4)? as usize;
                let end = u32_at(page, j * 4 + 4)? as usize;
                if start >= end || start < lower || end > upper {
                    return Err(unsupported("invalid Word formatting run range"));
                }
                let p = page[pointers + j * stride] as usize * 2;
                let properties = if p == 0 {
                    &[][..]
                } else {
                    if p < payload_start || p >= 511 {
                        return Err(unsupported("Word formatting payload overlaps its index"));
                    }
                    let cb = page[p] as usize;
                    let (begin, size) = match kind {
                        Kind::Character => (p + 1, cb),
                        Kind::Paragraph if cb != 0 => (p + 1, cb * 2 - 1),
                        Kind::Paragraph => {
                            let size = *page.get(p + 1).filter(|v| **v != 0).ok_or_else(|| {
                                unsupported("invalid extended Word paragraph payload")
                            })?;
                            (p + 2, size as usize * 2)
                        }
                    };
                    let bytes = page
                        .get(begin..begin + size)
                        .filter(|_| begin + size <= 511)
                        .ok_or_else(|| unsupported("Word formatting payload exceeds its page"))?;
                    if matches!(kind, Kind::Paragraph) && bytes.len() < 2 {
                        return Err(unsupported("missing Word paragraph style index"));
                    }
                    if matches!(kind, Kind::Paragraph) {
                        let length =
                            validate_paragraph_owner(bytes, cb == 0, &mut paragraph_sprm_budget)?;
                        &bytes[..length]
                    } else {
                        bytes
                    }
                };
                runs.push(Run {
                    start,
                    end,
                    properties,
                });
            }
        }
        Ok(Self(runs))
    }

    pub fn at(&self, fc: usize) -> Option<(usize, &Run<'a>)> {
        let i = self
            .0
            .partition_point(|run| run.start <= fc)
            .checked_sub(1)?;
        let run = &self.0[i];
        (fc < run.end).then_some((i, run))
    }

    /// The FC just past the last range.
    pub fn end(&self) -> Option<usize> {
        self.0.last().map(|run| run.end)
    }

    pub fn is_empty(&self) -> bool {
        self.0.is_empty()
    }
}

/// [MS-DOC] 2.6.2: an FKP GrpPrlAndIstd containing sprmPHugePapx
/// owns no other Prl and uses istd zero. Data-stream PrcData arrays are not
/// GrpPrlAndIstd and retain their separate first-only processing rules.
///
/// Returns the length of the istd and its whole Prls. [MS-DOC] 2.9.175 sizes
/// the extended form (`cb` 0) in words, 2×cb' bytes, so a grpprl of odd
/// length ends in one byte that Word writes as padding. One byte cannot be a
/// Prl (its Sprm alone takes two), so it is dropped there. The short form
/// (2×cb−1 bytes) has no such byte, and anything else left is truncation.
fn validate_paragraph_owner(
    bytes: &[u8],
    word_sized: bool,
    budget: &mut Budget,
) -> Result<usize, String> {
    let istd = u16_at(bytes, 0)?;
    let mut sprms = Sprms::new(&bytes[2..]);
    let mut count = 0usize;
    let mut has_huge_papx = false;
    while !(word_sized && sprms.remaining() == 1) {
        let Some((code, _)) = sprms.next(budget)? else {
            break;
        };
        count += 1;
        has_huge_papx |= code == 0x6646;
    }
    if has_huge_papx && (istd != 0 || count != 1) {
        return Err(unsupported("invalid Word FKP huge paragraph ownership"));
    }
    Ok(bytes.len() - sprms.remaining())
}

pub fn table_part<'a>(word: &[u8], table: &'a [u8], field: usize) -> Result<&'a [u8], String> {
    let length = u32_at(word, field + 4)? as usize;
    if length == 0 {
        return Ok(&[]);
    }
    let start = u32_at(word, field)? as usize;
    let end = start
        .checked_add(length)
        .ok_or_else(|| unsupported("Word table range overflow"))?;
    table
        .get(start..end)
        .ok_or_else(|| unsupported("Word formatting table outside table stream"))
}

#[cfg(test)]
pub fn paragraph_style(index: &Index<'_>, fc: usize) -> Result<usize, String> {
    Ok(paragraph_styles(index, fc)?.0)
}

/// The istd of the paragraph's PAPX and the operand of the last top-level
/// sprmPIstd (0x4600) of its grpprl, if any. MS-DOC 2.6.2: sprmPIstd
/// "specifies the style of the paragraph" and resets the paragraph
/// properties to that style. Word writes it for a paragraph whose style
/// changed while revisions were tracked: the PAPX istd is then the earlier
/// style.
pub fn paragraph_styles(index: &Index<'_>, fc: usize) -> Result<(usize, Option<usize>), String> {
    let bytes = match index.at(fc).map(|(_, run)| run.properties) {
        None | Some([]) => return Ok((0, None)),
        Some(bytes) => bytes,
    };
    let istd = u16_at(bytes, 0)? as usize;
    let grpprl = &bytes[2..];
    // Most paragraphs carry no sprmPIstd: look for its opcode bytes first.
    if !grpprl.windows(2).any(|pair| pair == [0x00, 0x46]) {
        return Ok((istd, None));
    }
    let mut applied = None;
    let mut sprms = super::sprm::Sprms::new(grpprl);
    let mut budget = super::sprm::Budget::default();
    while let Some((code, operand)) = sprms.next(&mut budget)? {
        if code == 0x4600 {
            applied = Some(u16_at(operand, 0)? as usize);
        }
    }
    Ok((istd, applied))
}

#[cfg(test)]
pub(in crate::doc) mod tests {
    use super::*;

    /// One run of FCs 100..110 (a character or paragraph FKP).
    pub(in crate::doc) fn fixture(kind: Kind) -> (Vec<u8>, Vec<u8>) {
        let mut word = vec![0; 1024];
        let field = if matches!(kind, Kind::Character) {
            0xfa
        } else {
            0x102
        };
        word[field + 4..field + 8].copy_from_slice(&12u32.to_le_bytes());
        let mut table = Vec::new();
        for value in [100u32, 110, 1] {
            table.extend(value.to_le_bytes());
        }
        word[512..516].copy_from_slice(&100u32.to_le_bytes());
        word[516..520].copy_from_slice(&110u32.to_le_bytes());
        word[520] = 20;
        word[1023] = 1;
        (word, table)
    }

    #[test]
    fn character_lookup_uses_half_open_physical_ranges() {
        let (mut word, table) = fixture(Kind::Character);
        word[552..556].copy_from_slice(&[3, 0x35, 8, 1]);
        let index = Index::read(&word, &table, Kind::Character).unwrap();
        assert!(index.at(99).is_none());
        assert_eq!(index.at(100).unwrap().1.properties, [0x35, 8, 1]);
        assert!(index.at(109).is_some());
        assert!(index.at(110).is_none());
        assert_eq!(index.end(), Some(110));
    }

    #[test]
    fn supports_both_paragraph_payload_length_encodings() {
        let (mut word, table) = fixture(Kind::Paragraph);
        // A non-extended payload is odd-sized. Include one complete Bool8 PRL
        // after istd rather than leaving an unframed padding byte.
        word[552..558].copy_from_slice(&[3, 7, 0, 0x16, 0x24, 0]);
        assert_eq!(
            paragraph_style(&Index::read(&word, &table, Kind::Paragraph).unwrap(), 109).unwrap(),
            7
        );
        word[552..556].copy_from_slice(&[0, 1, 9, 0]);
        assert_eq!(
            paragraph_style(&Index::read(&word, &table, Kind::Paragraph).unwrap(), 109).unwrap(),
            9
        );
    }

    #[test]
    fn the_last_sprm_p_istd_of_a_papx_is_reported_beside_its_istd() {
        let (mut word, table) = fixture(Kind::Paragraph);
        // istd 7, then sprmPIstd 3 and sprmPIstd 5.
        word[552..564].copy_from_slice(&[0, 5, 7, 0, 0x00, 0x46, 3, 0, 0x00, 0x46, 5, 0]);
        let index = Index::read(&word, &table, Kind::Paragraph).unwrap();
        assert_eq!(paragraph_styles(&index, 109).unwrap(), (7, Some(5)));
        // The opcode bytes inside an operand are not a sprmPIstd.
        word[552..560].copy_from_slice(&[0, 3, 7, 0, 0x0b, 0x46, 0x00, 0x46]);
        let index = Index::read(&word, &table, Kind::Paragraph).unwrap();
        assert_eq!(paragraph_styles(&index, 109).unwrap(), (7, None));
    }

    fn extended_paragraph_payload(word: &mut [u8], properties: &[u8]) {
        assert_eq!(properties.len() % 2, 0);
        word[552] = 0;
        word[553] = u8::try_from(properties.len() / 2).unwrap();
        word[554..554 + properties.len()].copy_from_slice(properties);
    }

    #[test]
    fn paragraph_fkp_accepts_only_zero_style_first_only_huge_papx() {
        let (mut word, table) = fixture(Kind::Paragraph);
        let properties = [0, 0, 0x46, 0x66, 0, 0, 0, 0];
        extended_paragraph_payload(&mut word, &properties);

        let index = Index::read(&word, &table, Kind::Paragraph).unwrap();
        assert_eq!(index.at(109).unwrap().1.properties, properties);
    }

    #[test]
    fn an_extended_payload_drops_the_padding_byte_after_its_last_prl() {
        // istd 3, then sprmPFKeep (two-byte Sprm, one-byte operand): five
        // bytes in a payload of three words leave one padding byte, whatever
        // its value.
        for pad in [0, 0x46] {
            let (mut word, table) = fixture(Kind::Paragraph);
            extended_paragraph_payload(&mut word, &[3, 0, 0x05, 0x24, 1, pad]);
            let index = Index::read(&word, &table, Kind::Paragraph).unwrap();
            assert_eq!(index.at(109).unwrap().1.properties, [3, 0, 0x05, 0x24, 1]);
            assert_eq!(paragraph_style(&index, 109).unwrap(), 3);
        }
        // A grpprl that fills the payload keeps every byte.
        let (mut word, table) = fixture(Kind::Paragraph);
        let whole = [3, 0, 0x05, 0x24, 1, 0x05, 0x24, 0];
        extended_paragraph_payload(&mut word, &whole);
        let index = Index::read(&word, &table, Kind::Paragraph).unwrap();
        assert_eq!(index.at(109).unwrap().1.properties, whole);
        // The short form is 2×cb−1 bytes: a lone byte left there is not
        // padding.
        let (mut word, table) = fixture(Kind::Paragraph);
        word[552..560].copy_from_slice(&[4, 7, 0, 0x00, 0x46, 1, 0, 0]);
        assert!(Index::read(&word, &table, Kind::Paragraph).is_err());
    }

    #[test]
    fn paragraph_fkp_rejects_huge_papx_owned_by_style_or_sibling_prls() {
        let fixed_paragraph_prl = [0, 0x46, 0, 0];
        let huge_papx = [0x46, 0x66, 0, 0, 0, 0];
        for properties in [
            [[1, 0].as_slice(), &huge_papx].concat(),
            [[0, 0].as_slice(), &fixed_paragraph_prl, &huge_papx].concat(),
            [[0, 0].as_slice(), &huge_papx, &fixed_paragraph_prl].concat(),
        ] {
            let (mut word, table) = fixture(Kind::Paragraph);
            extended_paragraph_payload(&mut word, &properties);
            assert!(Index::read(&word, &table, Kind::Paragraph).is_err());
        }
    }

    #[test]
    fn rejects_overlapping_indices_and_truncated_pages() {
        let (mut word, table) = fixture(Kind::Character);
        word[520] = 1;
        assert!(Index::read(&word, &table, Kind::Character).is_err());
        word[520] = 20;
        word.truncate(1023);
        assert!(Index::read(&word, &table, Kind::Character).is_err());
    }
}
