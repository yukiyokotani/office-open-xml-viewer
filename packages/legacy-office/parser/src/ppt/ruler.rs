//! Local text-body custom stops: MS-PPT 2.9.23-24, 2.9.29-30, 2.13.32.
//! Keep the ruler origin; do not apply TextPFException's conditional origin.
use super::*;

/// MS-PPT 2.13.32 TextTabTypeEnum as ECMA-376 20.1.10.68 ST_TextTabAlignType.
pub(super) const ALIGNMENTS: [&str; 4] = ["l", "ctr", "r", "dec"];

#[derive(Clone, Copy)]
pub(super) struct Tabs<'a> {
    entries: &'a [u8],
}

#[derive(Clone, Copy)]
#[allow(dead_code)] // Retained fields are consumed by the next inheritance-wiring unit.
pub(super) struct Ruler<'a> {
    pub c_levels: Option<i16>,
    pub default_tab_size: Option<i16>,
    pub tabs: Option<Tabs<'a>>,
    pub margins: [Option<i16>; 5],
    pub indents: [Option<i16>; 5],
}

pub(super) fn read_full<'a>(atom: Record<'a>, budget: &mut usize) -> Result<Ruler<'a>, String> {
    if atom.kind != 4006 || atom.version != 0 || atom.instance != 0 {
        return Err(unsupported("invalid PowerPoint text ruler header"));
    }
    decode(atom.payload, budget).map(|(_, ruler)| ruler)
}

/// Decode the mandatory complete ruler stored by DocumentTextInfoContainer.
#[allow(dead_code)] // The document-default retention call site follows separately.
pub(super) fn read_default<'a>(atom: Record<'a>, budget: &mut usize) -> Result<Ruler<'a>, String> {
    if atom.kind != 4011 || atom.version != 0 || atom.instance != 0 {
        return Err(unsupported("invalid PowerPoint default ruler header"));
    }
    let (flags, ruler) = decode(atom.payload, budget)?;
    if flags & 0x1fff != 0x1fff {
        return Err(unsupported("incomplete PowerPoint default ruler"));
    }
    Ok(ruler)
}

fn decode<'a>(data: &'a [u8], budget: &mut usize) -> Result<(u32, Ruler<'a>), String> {
    let flags = u32_at(data, 0)?;
    // Presence bits differ from serialization order. Reserved bits are ignored.
    let mut pos = 4;
    let c_levels = read_optional_i16(data, &mut pos, flags, 2)?;
    let default_tab_size = read_optional_i16(data, &mut pos, flags, 1)?;
    let tabs = if flags & 4 != 0 {
        let count = usize::from(u16_at(data, pos)?);
        pos += 2;
        let end = pos + count * 4; // u16 count: arithmetic is bounded.
        let entries = data
            .get(pos..end)
            .ok_or_else(|| unsupported("truncated PowerPoint ruler tabs"))?;
        *budget = budget.checked_sub(count).ok_or_else(|| {
            crate::rejection::resource("PowerPoint ruler tab work budget exceeded")
        })?;
        for entry in entries.as_chunks::<4>().0 {
            if u16_at(entry, 2)? > 3 {
                return Err(unsupported("invalid PowerPoint ruler tab alignment"));
            }
        }
        pos = end;
        Some(Tabs { entries })
    } else {
        None
    };
    let mut margins = [None; 5];
    let mut indents = [None; 5];
    for level in 0..5 {
        margins[level] = read_optional_i16(data, &mut pos, flags, 8 << level)?;
        indents[level] = read_optional_i16(data, &mut pos, flags, 256 << level)?;
    }
    if pos != data.len() {
        return Err(unsupported("unexpected PowerPoint text ruler tail"));
    }
    Ok((
        flags,
        Ruler {
            c_levels,
            default_tab_size,
            tabs,
            margins,
            indents,
        },
    ))
}

fn read_optional_i16(
    data: &[u8],
    pos: &mut usize,
    flags: u32,
    bit: u32,
) -> Result<Option<i16>, String> {
    if flags & bit == 0 {
        return Ok(None);
    }
    let value = i16::from_le_bytes(
        data.get(*pos..*pos + 2)
            .ok_or_else(|| unsupported("truncated PowerPoint text ruler"))?
            .try_into()
            .expect("two-byte ruler field"),
    );
    *pos += 2;
    Ok(Some(value))
}

impl<'a> Tabs<'a> {
    /// Semantic tab positions for the direct model. The validated record owns
    /// order, duplicates and the signed ruler origin.
    ///
    /// ECMA-376 21.1.2.2.13-14. Office roundtrip of the controlled baseline
    /// maps a local ruler's 1152 units to pos=1828800, and keeps that stop
    /// fixed when paragraph marL changes. No offset correction, sorting or
    /// duplicate-position policy is invented.
    pub(super) fn positions(self) -> impl ExactSizeIterator<Item = (i64, &'static str)> + 'a {
        self.entries.as_chunks::<4>().0.iter().map(|entry| {
            let position = master_to_emu(i64::from(i16::from_le_bytes([entry[0], entry[1]])));
            let alignment = ALIGNMENTS[usize::from(entry[2])];
            (position, alignment)
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn read<'a>(atom: Record<'a>, budget: &mut usize) -> Result<Option<Tabs<'a>>, String> {
        Ok(read_full(atom, budget)?.tabs)
    }
    #[test]
    fn absent_empty_signed_and_all_alignment_tabs_keep_binary_order() {
        assert!(read(atom(&0u32.to_le_bytes()), &mut 100).unwrap().is_none());
        let mut data = [4u32.to_le_bytes().as_slice(), &4u16.to_le_bytes()].concat();
        for (position, alignment) in [(1152i16, 3u16), (-576, 0), (0, 1), (0, 2)] {
            data.extend(position.to_le_bytes());
            data.extend(alignment.to_le_bytes());
        }
        let tabs = read(atom(&data), &mut 100).unwrap().unwrap();
        assert_eq!(tabs.positions().len(), 4);
        assert_eq!(
            tabs.positions().collect::<Vec<_>>(),
            vec![(1828800, "dec"), (-914400, "l"), (0, "ctr"), (0, "r"),]
        );
        let empty = read(atom(&[4, 0, 0, 0, 0, 0]), &mut 0).unwrap().unwrap();
        assert_eq!(empty.positions().len(), 0);
    }

    fn atom(payload: &[u8]) -> Record<'_> {
        Record {
            kind: 4006,
            version: 0,
            instance: 0,
            payload,
        }
    }
    fn default_atom(payload: &[u8]) -> Record<'_> {
        Record {
            kind: 4011,
            version: 0,
            instance: 0,
            payload,
        }
    }
    #[test]
    fn every_presence_mask_consumes_fields_in_order_and_ignores_reserved_bits() {
        for flags in 0u32..8192 {
            let mut data = (flags | 0xffffe000).to_le_bytes().to_vec();
            for bit in [2, 1, 4, 8, 256, 16, 512, 32, 1024, 64, 2048, 128, 4096] {
                if flags & bit != 0 {
                    data.extend(0u16.to_le_bytes());
                }
            }
            let ruler = read_full(atom(&data), &mut 100).unwrap();
            assert_eq!(ruler.c_levels, (flags & 2 != 0).then_some(0));
            assert_eq!(ruler.default_tab_size, (flags & 1 != 0).then_some(0));
            assert_eq!(ruler.tabs.is_some(), flags & 4 != 0);
            for level in 0..5 {
                assert_eq!(
                    ruler.margins[level],
                    (flags & (8 << level) != 0).then_some(0)
                );
                assert_eq!(
                    ruler.indents[level],
                    (flags & (256 << level) != 0).then_some(0)
                );
            }
            for end in 0..data.len() {
                assert!(read(atom(&data[..end]), &mut 100).is_err());
            }
            data.push(0);
            assert!(read(atom(&data), &mut 100).is_err());
        }
    }
    #[test]
    fn full_ruler_retains_signed_fields_and_distinguishes_absence_from_zero() {
        let flags: u32 = 2 | 1 | 8 | 256 | 16 | 512 | 32 | 1024 | 64 | 2048 | 128 | 4096;
        let mut data = flags.to_le_bytes().to_vec();
        data.extend(i16::MIN.to_le_bytes());
        data.extend(i16::MAX.to_le_bytes());
        for (margin, indent) in [
            (i16::MIN, i16::MAX),
            (-1, 1),
            (0, 0),
            (1234, -1234),
            (i16::MAX, i16::MIN),
        ] {
            data.extend(margin.to_le_bytes());
            data.extend(indent.to_le_bytes());
        }
        let ruler = read_full(atom(&data), &mut 0).unwrap();
        assert_eq!(ruler.c_levels, Some(i16::MIN));
        assert_eq!(ruler.default_tab_size, Some(i16::MAX));
        assert!(ruler.tabs.is_none());
        assert_eq!(
            ruler.margins,
            [
                Some(i16::MIN),
                Some(-1),
                Some(0),
                Some(1234),
                Some(i16::MAX)
            ]
        );
        assert_eq!(
            ruler.indents,
            [
                Some(i16::MAX),
                Some(1),
                Some(0),
                Some(-1234),
                Some(i16::MIN)
            ]
        );
        let absent_data = 0u32.to_le_bytes();
        let absent = read_full(atom(&absent_data), &mut 0).unwrap();
        assert_eq!(absent.c_levels, None);
        assert_eq!(absent.default_tab_size, None);
        assert_eq!(absent.margins, [None; 5]);
        assert_eq!(absent.indents, [None; 5]);
    }

    #[test]
    fn default_ruler_requires_its_thirteen_presence_bits() {
        let mut complete = 0x1fffu32.to_le_bytes().to_vec();
        // cLevels, defaultTabSize, empty TabStops, then five margin/indent pairs.
        complete.extend([0u8; 26]);
        let ruler = read_default(default_atom(&complete), &mut 0).unwrap();
        assert_eq!(ruler.c_levels, Some(0));
        assert_eq!(ruler.default_tab_size, Some(0));
        assert!(ruler.tabs.is_some_and(|tabs| tabs.positions().len() == 0));
        assert_eq!(ruler.margins, [Some(0); 5]);
        assert_eq!(ruler.indents, [Some(0); 5]);

        for missing in 0..13 {
            let flags = 0x1fffu32 & !(1 << missing);
            let mut data = flags.to_le_bytes().to_vec();
            for bit in [2, 1, 4, 8, 256, 16, 512, 32, 1024, 64, 2048, 128, 4096] {
                if flags & bit != 0 {
                    data.extend(0u16.to_le_bytes());
                }
            }
            assert!(read_default(default_atom(&data), &mut 0).is_err());
        }
        assert!(read_default(atom(&complete), &mut 0).is_err());
        assert!(read_full(default_atom(&complete), &mut 0).is_err());
    }
    #[test]
    fn maximum_tab_count_is_budgeted() {
        let count = usize::from(u16::MAX);
        let mut data = [4u32.to_le_bytes().as_slice(), &u16::MAX.to_le_bytes()].concat();
        data.resize(6 + count * 4, 0);
        assert!(read(atom(&data), &mut (count - 1)).is_err());
        let mut read_work = count;
        let tabs = read(atom(&data), &mut read_work).unwrap().unwrap();
        assert_eq!(read_work, 0);
        assert_eq!(tabs.positions().len(), count);
    }
    #[test]
    fn malformed_headers_alignment_and_budgets_fail_closed() {
        let data = [
            4u32.to_le_bytes().as_slice(),
            &1u16.to_le_bytes(),
            &576i16.to_le_bytes(),
            &0u16.to_le_bytes(),
        ]
        .concat();
        for bad in [
            Record {
                version: 1,
                ..atom(&data)
            },
            Record {
                instance: 1,
                ..atom(&data)
            },
            Record {
                kind: 4011,
                ..atom(&data)
            },
        ] {
            assert!(read(bad, &mut 100).is_err());
        }
        assert!(read(atom(&data), &mut 0).is_err());
        assert!(read(atom(&data), &mut 1).unwrap().is_some());
        for value in [4u16, 255, 256, 65535] {
            let mut invalid = data.clone();
            invalid[8..10].copy_from_slice(&value.to_le_bytes());
            assert!(read(atom(&invalid), &mut 100).is_err());
        }
    }
}
