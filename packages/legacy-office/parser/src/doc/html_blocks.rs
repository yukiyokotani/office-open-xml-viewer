//! HTML block properties of paragraphs and table rows (MS-DOC 2.9.187
//! PGPArray). sprmPIpgp and sprmTIpgp put a paragraph or a row in the block a
//! PGPInfo describes: an HTML `<DIV>`, `<BLOCKQUOTE>` or `<BODY>` with its own
//! margins and borders, which the DOCX model has no counterpart for.

use super::{fkp, u16_at};

/// FibRgFcLcb2002 fcPlcfPgp/lcbPlcfPgp: pair 109 of the counted fc/lcb pairs
/// that start after cbRgFcLcb.
const FIB_COUNT: usize = 0x98;
const PAIR: usize = 109;

/// Whether every block of the document has the default margins (0) and
/// borders (none), so belonging to one adds nothing that is drawn. It still
/// separates tables (2.4.3). It also separates paragraph borders: 2.6.2
/// (sprmPBrcTop80 and its siblings) joins equal borders only within one
/// block. The DOCX model cannot say that, so adjacent paragraphs with equal
/// borders in two plain blocks are drawn in one box, without the lines
/// between them. An array that is absent or does not read as a
/// PGPArray does not show that.
pub(super) fn are_plain(word: &[u8], table: &[u8]) -> bool {
    if u16_at(word, FIB_COUNT).is_ok_and(|count| usize::from(count) <= PAIR) {
        return false;
    }
    fkp::table_part(word, table, FIB_COUNT + 2 + PAIR * 8)
        .ok()
        .and_then(plain)
        .unwrap_or(false)
}

/// 2.9.188 PGPInfo: ipgpSelf, ipgpParent, itap, grfElements, then the
/// 2.9.189 PGPOptions grfElements names: cbOption, four margins of 4 bytes,
/// four Brc borders of 8 and the HTML element type.
fn plain(array: &[u8]) -> Option<bool> {
    let (count, mut entries) = array.split_first_chunk::<2>()?;
    let count = u16::from_le_bytes(*count);
    for _ in 0..count {
        let (info, rest) = entries.split_first_chunk::<14>()?;
        entries = rest;
        let elements = u16::from_le_bytes([info[12], info[13]]);
        if elements == 0 {
            continue;
        }
        let (size, rest) = entries.split_first_chunk::<2>()?;
        let (options, rest) = rest.split_at_checked(u16::from_le_bytes(*size).into())?;
        entries = rest;
        let drawn = 4 * (elements & 0x000f).count_ones() + 8 * (elements & 0x00f0).count_ones();
        if options.get(..drawn as usize)?.iter().any(|&byte| byte != 0) {
            return Some(false);
        }
    }
    Some(count != 0 && entries.is_empty())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_blocks_without_margins_and_borders_are_plain() {
        let info = |elements: u16, options: &[u8]| {
            let mut data = vec![1, 0];
            data.extend(0x0662_11d9u32.to_le_bytes());
            data.extend([0; 8]);
            data.extend(elements.to_le_bytes());
            if elements != 0 {
                data.extend((options.len() as u16).to_le_bytes());
                data.extend(options);
            }
            data
        };
        // No option; the BODY type alone; a stated zero margin.
        assert_eq!(plain(&info(0, &[])), Some(true));
        assert_eq!(plain(&info(0x100, &[2, 0])), Some(true));
        assert_eq!(plain(&info(0x101, &[0, 0, 0, 0, 1, 0])), Some(true));
        // A left margin; a top border.
        assert_eq!(plain(&info(0x001, &720u32.to_le_bytes())), Some(false));
        assert_eq!(plain(&info(0x040, &[0, 0, 0, 0, 4, 1, 0, 0])), Some(false));
        // Not a PGPArray: no entry, cut short, or longer than its count.
        assert_eq!(plain(&[0, 0]), Some(false));
        assert_eq!(plain(&info(0x100, &[2, 0])[..17]), None);
        assert_eq!(plain(&[info(0, &[]), vec![0]].concat()), Some(false));
        // Fewer option bytes than grfElements names.
        assert_eq!(plain(&info(0x001, &[0, 0])), None);
    }

    #[test]
    fn the_array_is_read_from_its_fib_pair() {
        // [MS-DOC] FibRgFcLcb2002: fcPlcfPgp follows the 93 pairs of
        // FibRgFcLcb97, the 15 of FibRgFcLcb2000 and one unused pair.
        let table = [vec![0xff; 4], vec![1, 0], vec![0; 14]].concat();
        let mut word = vec![0; 0x9a + 136 * 8];
        word[0x98] = 136;
        let at = 0x9a + (93 + 15 + 1) * 8;
        word[at] = 4;
        word[at + 4] = 16;
        assert!(are_plain(&word, &table));
        // A Word 2000 file ends before the pair.
        word[0x98] = 108;
        assert!(!are_plain(&word, &table));
    }
}
