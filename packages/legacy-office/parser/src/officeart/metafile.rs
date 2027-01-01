//! Passive EMF/WMF extraction. MS-ODRAW 2.2.24-25/31.
use super::inflate::{inflate_exact, InflateError};
use super::raster::DecodedBytes;
use super::{unsupported, Record};
#[cfg(test)]
use std::borrow::Cow;

// Resource policy, not a format limit. Charged by produced bytes (see
// `decode_payload`); never checked against declared or compressed sizes.
const MAX_METAFILE_BYTES: usize = 32 * 1024 * 1024;

#[cfg(test)]
pub(super) fn read<'a>(
    record: Record<'a>,
    budget: &mut usize,
    remaining: usize,
) -> Result<Option<Cow<'a, [u8]>>, String> {
    Ok(decode(record, budget, remaining)?.map(|bytes| match bytes {
        DecodedBytes::Source(range) => Cow::Borrowed(&record.payload[range]),
        DecodedBytes::Owned(bytes) => Cow::Owned(bytes),
    }))
}

#[cfg(test)]
pub(super) fn decode(
    record: Record<'_>,
    budget: &mut usize,
    remaining: usize,
) -> Result<Option<DecodedBytes>, String> {
    decode_with(record, budget, remaining, false)
}

/// `gdiplus_end` admits the end-of-file layout GDI+ writes (see
/// `validate_emf`); only hosts with Office evidence opt in. This Excel mode
/// also preserves exact WMF extent admission: PowerPoint trailer/mtSize
/// controls do not establish Excel compatibility.
pub(super) fn decode_with(
    record: Record<'_>,
    budget: &mut usize,
    remaining: usize,
    gdiplus_end: bool,
) -> Result<Option<DecodedBytes>, String> {
    let (start, format) = match (record.kind, record.version, record.instance) {
        (0xf01a, 0, 0x3d4) => (16, Format::Emf),
        (0xf01a, 0, 0x3d5) => (32, Format::Emf),
        (0xf01b, 0, 0x216) => (16, Format::Wmf),
        (0xf01b, 0, 0x217) => (32, Format::Wmf),
        _ => return Err(unsupported("invalid OfficeArt metafile BLIP header")),
    };
    let bytes = decode_payload(record, start, remaining)?;
    // Preserve only the record's declared metafile encoding; never interpret it.
    let viewed = bytes.view(record.payload);
    match format {
        Format::Emf => {
            if viewed.len() < 44 || number(viewed, 0) != 1 || number(viewed, 40) != 0x464d4520 {
                return Ok(None);
            }
            validate_emf(viewed, budget, gdiplus_end)?;
        }
        Format::Wmf => {
            if !validate_wmf(viewed, budget, gdiplus_end)? {
                return Ok(None);
            }
        }
    }
    Ok(Some(bytes))
}

/// MS-ODRAW 2.2.26/31: carry a PICT as an opaque unavailable-picture resource,
/// never as a decoded image. This validates the bounded OfficeArt envelope and
/// exact DEFLATE stream; QuickDraw commands are neither interpreted nor claimed
/// valid. Only PPT's media cache opts in; its projector admits picture-frame
/// placeholders and still rejects PICT fills. DOC/XLS do not opt in.
/// PowerPoint 16.113 on macOS retains such a resource but displays an unavailable
/// image in both the PPT and its PDF. The renderer labels this capability gap.
pub(super) fn pict_placeholder(
    record: Record<'_>,
    remaining: usize,
) -> Result<DecodedBytes, String> {
    let start = match (record.kind, record.version, record.instance) {
        (0xf01c, 0, 0x542) => 16,
        (0xf01c, 0, 0x543) => 32,
        _ => return Err(unsupported("invalid OfficeArt PICT BLIP header")),
    };
    // No platform/browser image decoder receives these opaque bytes. Invalid
    // sizes, filters, compression or decompression still fail instead of being
    // converted into successful recovery. Inner QuickDraw validation would
    // require a decoder; the placeholder makes no assertion about that syntax.
    decode_payload(record, start, remaining)
}

/// Common OfficeArtMetafileHeader envelope. Keep one inflation/size policy for
/// opaque PICT resources and validated EMF/WMF resources.
fn decode_payload(
    record: Record<'_>,
    start: usize,
    remaining: usize,
) -> Result<DecodedBytes, String> {
    let header = record
        .payload
        .get(start..start + 34)
        .ok_or_else(|| unsupported("truncated OfficeArt metafile header"))?;
    let expanded = number(header, 0) as usize;
    let stored = number(header, 28) as usize;
    let source_range = start + 34..record.payload.len();
    let bytes = &record.payload[source_range.clone()];
    // cbSave is "the compressed size, in bytes, of the metafile" (MS-ODRAW
    // 2.2.31). A record may hold more bytes than that after a compressed
    // metafile: the stream ends itself, and `inflate_exact` accepts it only
    // when it uses exactly cbSave bytes and produces cbSize.
    let raw = header[32] == 0xfe;
    if bytes.len() < stored || (raw && bytes.len() != stored) || header[33] != 0xfe {
        return Err(unsupported("invalid OfficeArt metafile size or filter"));
    }
    // The cap is charged by produced bytes only: the bytes present for an
    // uncompressed payload, or the bytes the inflater actually emits.
    let cap = MAX_METAFILE_BYTES.min(remaining);
    let over_budget = || crate::rejection::resource("OfficeArt metafile byte budget exceeded");
    let bytes = match header[32] {
        0xfe if stored == expanded => {
            if stored > cap {
                return Err(over_budget());
            }
            DecodedBytes::Source(source_range)
        }
        0 => DecodedBytes::Owned(
            inflate_exact(&bytes[..stored], expanded, stored, cap).map_err(
                |error| match error {
                    InflateError::Invalid => unsupported("invalid compressed OfficeArt metafile"),
                    InflateError::SizeMismatch => {
                        unsupported("OfficeArt metafile decompression size mismatch")
                    }
                    InflateError::OverBudget => over_budget(),
                },
            )?,
        ),
        _ => return Err(unsupported("unsupported OfficeArt metafile compression")),
    };
    Ok(bytes)
}

#[derive(Clone, Copy)]
enum Format {
    Emf,
    Wmf,
}

fn number(bytes: &[u8], offset: usize) -> u32 {
    u32::from_le_bytes(bytes[offset..offset + 4].try_into().unwrap())
}

/// With `gdiplus_end`, the layout GDI+ writes when it records EMF+ content is
/// also admitted: a 16-byte EMR_EOF (Type, Size, nPalEntries = 0,
/// offPalEntries; MS-EMF 2.3.4.1 requires SizeLast too, i.e. 20 bytes) whose
/// header nRecords does not count that EOF. Evidence: Excel's PDF exports of
/// workbooks whose pictures are such GDI+ metafiles show the pictures. Both
/// deviations must appear together, and only in a metafile that starts with an
/// EMF+ header comment, so other malformed files stay rejected.
fn validate_emf(bytes: &[u8], budget: &mut usize, gdiplus_end: bool) -> Result<(), String> {
    // MS-EMF 2.2.9/2.3: validate the envelope and bounded record walk only.
    // Ordinary OOXML image handling remains responsible for drawing support.
    if bytes.len() < 88 || number(bytes, 48) as usize != bytes.len() {
        return Err(unsupported("invalid EMF header size"));
    }
    let (mut position, mut count, mut eof) = (0, 0, false);
    while position < bytes.len() {
        *budget = budget
            .checked_sub(1)
            .ok_or_else(|| crate::rejection::resource("EMF record work budget exceeded"))?;
        let tail = &bytes[position..];
        if tail.len() < 8 || eof {
            return Err(unsupported("invalid EMF record tail"));
        }
        let kind = number(tail, 0);
        let size = number(tail, 4) as usize;
        if size < 8
            || !size.is_multiple_of(4)
            || size > tail.len()
            || (position == 0 && size < 88)
            || (position != 0 && kind == 1)
        {
            return Err(unsupported("invalid EMF record size"));
        }
        eof = kind == 14;
        if eof && size < 20 {
            let gdiplus = gdiplus_end
                && size == 16
                && number(tail, 8) == 0
                && starts_with_emf_plus_header(bytes);
            if !gdiplus {
                return Err(unsupported("truncated EMF end record"));
            }
        }
        position += size;
        count += 1;
    }
    // nRecords is input; a GDI+ short end adds one record to it, which a
    // maximal count cannot hold. LibreOffice (26.8) writes nRecords one short
    // of the records it writes, with a complete EMR_EOF; the record walk above
    // is what playback uses, so one uncounted record is admitted after either
    // end. A larger difference stays rejected.
    let declared = number(bytes, 52);
    if !eof || (count != declared && declared.checked_add(1) != Some(count)) {
        return Err(unsupported("EMF record count or end mismatch"));
    }
    Ok(())
}

/// The record after EMR_HEADER is an EMR_COMMENT whose first EMF+ record is
/// an EmfPlusHeader (MS-EMFPLUS 2.3.3.3): the signature of a GDI+ recording.
fn starts_with_emf_plus_header(bytes: &[u8]) -> bool {
    let header = number(bytes, 4) as usize;
    let Some(comment) = bytes.get(header..header.saturating_add(20)) else {
        return false;
    };
    number(comment, 0) == 70
        && number(comment, 12) == 0x2b46_4d45
        && u16::from_le_bytes([comment[16], comment[17]]) == 0x4001
}

fn validate_wmf(bytes: &[u8], budget: &mut usize, exact_extent: bool) -> Result<bool, String> {
    // MS-WMF 2.3.2.2-3/2.3: a placeable header is optional; META_HEADER
    // states a file size, followed by bounded records and a META_EOF.
    let start = if bytes.starts_with(&0x9ac6cdd7u32.to_le_bytes()) {
        let placeable = bytes
            .get(..22)
            .ok_or_else(|| unsupported("truncated placeable WMF header"))?;
        let checksum = (0..10).fold(0u16, |sum, i| {
            sum ^ u16::from_le_bytes(placeable[i * 2..i * 2 + 2].try_into().unwrap())
        });
        if placeable[16..20] != [0, 0, 0, 0]
            || checksum != u16::from_le_bytes(placeable[20..22].try_into().unwrap())
        {
            return Err(unsupported("invalid placeable WMF header"));
        }
        22
    } else {
        0
    };
    let header = bytes
        .get(start..start + 18)
        .ok_or_else(|| unsupported("truncated WMF header"))?;
    let word = |o| u16::from_le_bytes(header[o..o + 2].try_into().unwrap());
    let dword = |o| u32::from_le_bytes(header[o..o + 4].try_into().unwrap());
    // PowerPoint 16 PDF controls with zero, nonzero and four-byte trailers,
    // and with mtSize one word short through ten words long, all display the
    // same metafile. Validate the declaration as a bounded WMF word count,
    // but use physically bounded record envelopes and META_EOF for replay;
    // Office does not use mtSize as an exact byte-length assertion.
    let declared_words = dword(6) as usize;
    if exact_extent && declared_words.checked_mul(2) != Some(bytes.len() - start) {
        return Err(unsupported("invalid WMF header"));
    }
    if !matches!(word(0), 1 | 2)
        || word(2) != 9
        || !matches!(word(4), 0x100 | 0x300)
        || declared_words < 9
        || dword(12) < 3
    {
        return Err(unsupported("invalid WMF header"));
    }
    // The declaration is syntax; its upper byte ceiling is reader resource
    // policy, even when this host does not require an exact physical extent.
    if declared_words > MAX_METAFILE_BYTES / 2 {
        return Err(crate::rejection::resource(
            "WMF declared size budget exceeded",
        ));
    }
    if start != 0 && word(0) == 2 && bytes[4..6] != [0, 0] {
        return Err(unsupported("invalid disk WMF handle"));
    }
    let mut position = start + 18;
    while position < bytes.len() {
        *budget = budget
            .checked_sub(1)
            .ok_or_else(|| crate::rejection::resource("WMF record work budget exceeded"))?;
        let tail = &bytes[position..];
        if tail.len() < 6 {
            return Err(unsupported("invalid WMF record tail"));
        }
        let words = u32::from_le_bytes(tail[..4].try_into().unwrap()) as usize;
        let size = words
            .checked_mul(2)
            .ok_or_else(|| unsupported("invalid WMF record size"))?;
        if words < 3 || size > tail.len() {
            return Err(unsupported("invalid WMF record size"));
        }
        let eof = u16::from_le_bytes(tail[4..6].try_into().unwrap()) == 0;
        if eof && words != 3 {
            return Err(unsupported("invalid WMF end record"));
        }
        position += size;
        if eof {
            // MS-WMF 2.3.2.1 ends replay at META_EOF. PowerPoint's PDF is
            // unchanged by the tested trailers; retain original bytes for
            // the renderer, which also stops at META_EOF, without treating
            // later bytes as another WMF record.
            // XLS retains the saved subset until Excel controls justify
            // admitting bytes after EOF. This is library policy, not a claim
            // that such padding cannot be a valid WMF.
            return Ok(!exact_extent || position == bytes.len());
        }
    }
    Err(unsupported("missing WMF end record"))
}

#[cfg(test)]
pub(super) mod tests {
    use super::*;

    #[test]
    fn gdiplus_short_end_record_is_admitted_only_for_opted_in_emf_plus_files() {
        let u32b = |v: u32| v.to_le_bytes();
        let build = |plus: bool, end_size: u32, declared: u32| {
            let mut header = vec![0u8; 88];
            header[0..4].copy_from_slice(&u32b(1));
            header[4..8].copy_from_slice(&u32b(88));
            header[40..44].copy_from_slice(&u32b(0x464d4520));
            let mut comment = Vec::new();
            comment.extend(u32b(70));
            comment.extend(u32b(32));
            comment.extend(u32b(20));
            comment.extend(u32b(if plus { 0x2b46_4d45 } else { 0 }));
            comment.extend(0x4001u16.to_le_bytes());
            comment.extend(1u16.to_le_bytes());
            comment.extend(u32b(12));
            comment.extend(u32b(0));
            comment.extend(u32b(0)); // pad to the declared record size
            let mut end = Vec::new();
            end.extend(u32b(14));
            end.extend(u32b(end_size));
            end.extend(vec![0u8; end_size as usize - 8]);
            if end_size >= 20 {
                // SizeLast repeats the record size (MS-EMF 2.3.4.1).
                let at = end.len() - 4;
                end[at..].copy_from_slice(&u32b(end_size));
            }
            let mut bytes = [header, comment, end].concat();
            let len = bytes.len() as u32;
            bytes[48..52].copy_from_slice(&u32b(len));
            bytes[52..56].copy_from_slice(&u32b(declared));
            bytes
        };
        // GDI+ layout: 16-byte EMR_EOF, nRecords not counting it.
        let gdiplus = build(true, 16, 2);
        assert!(validate_emf(&gdiplus, &mut 100, true).is_ok());
        assert!(validate_emf(&gdiplus, &mut 100, false)
            .unwrap_err()
            .contains("truncated EMF end record"));
        // Without the EMF+ header signature, or with a wrong count, it stays
        // malformed.
        assert!(validate_emf(&build(false, 16, 2), &mut 100, true).is_err());
        assert!(validate_emf(&build(true, 16, 1), &mut 100, true).is_err());
        // An ordinary 20-byte end record: the exact count, or LibreOffice's
        // count of one less; nothing further off.
        for plus in [false, true] {
            assert!(validate_emf(&build(plus, 20, 3), &mut 100, false).is_ok());
            assert!(validate_emf(&build(plus, 20, 2), &mut 100, false).is_ok());
            assert!(validate_emf(&build(plus, 20, 1), &mut 100, false).is_err());
            assert!(validate_emf(&build(plus, 20, 4), &mut 100, false).is_err());
        }
        // A maximal record count is a mismatch, not an arithmetic overflow.
        assert!(validate_emf(&build(true, 16, u32::MAX), &mut 100, true)
            .unwrap_err()
            .contains("record count"));
    }

    fn emf() -> Vec<u8> {
        let mut data = vec![0; 108];
        for (offset, value) in [
            (0, 1u32),
            (4, 88),
            (40, 0x464d4520),
            (44, 0x10000),
            (48, 108),
            (52, 2),
            (56, 1),
            (88, 14),
            (92, 20),
            (104, 20),
        ] {
            data[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
        }
        data
    }
    fn payload(data: &[u8], two: bool) -> Vec<u8> {
        let mut result = vec![0; if two { 66 } else { 50 }];
        let start = if two { 32 } else { 16 };
        result[start..start + 4].copy_from_slice(&(data.len() as u32).to_le_bytes());
        result[start + 28..start + 32].copy_from_slice(&(data.len() as u32).to_le_bytes());
        result[start + 32] = 0xfe;
        result[start + 33] = 0xfe;
        result.extend_from_slice(data);
        result
    }
    fn parse<'a>(
        data: &'a [u8],
        two: bool,
        budget: &mut usize,
        remaining: usize,
    ) -> Result<Option<Cow<'a, [u8]>>, String> {
        read(
            Record {
                kind: 0xf01a,
                instance: if two { 0x3d5 } else { 0x3d4 },
                version: 0,
                payload: data,
            },
            budget,
            remaining,
        )
    }
    fn wmf() -> Vec<u8> {
        let mut data = vec![0; 24];
        data[0..2].copy_from_slice(&1u16.to_le_bytes());
        data[2..4].copy_from_slice(&9u16.to_le_bytes());
        data[4..6].copy_from_slice(&0x300u16.to_le_bytes());
        data[6..10].copy_from_slice(&12u32.to_le_bytes());
        data[12..16].copy_from_slice(&3u32.to_le_bytes());
        data[18..22].copy_from_slice(&3u32.to_le_bytes());
        data
    }
    fn placeable_wmf() -> Vec<u8> {
        let mut prefix = vec![0; 22];
        prefix[..4].copy_from_slice(&0x9ac6cdd7u32.to_le_bytes());
        prefix[14..16].copy_from_slice(&1440u16.to_le_bytes());
        let checksum = (0..10).fold(0u16, |sum, i| {
            sum ^ u16::from_le_bytes(prefix[i * 2..i * 2 + 2].try_into().unwrap())
        });
        prefix[20..22].copy_from_slice(&checksum.to_le_bytes());
        prefix.extend(wmf());
        prefix
    }
    fn parse_wmf<'a>(
        data: &'a [u8],
        two: bool,
        budget: &mut usize,
        remaining: usize,
    ) -> Result<Option<Cow<'a, [u8]>>, String> {
        read(
            Record {
                kind: 0xf01b,
                instance: if two { 0x217 } else { 0x216 },
                version: 0,
                payload: data,
            },
            budget,
            remaining,
        )
    }
    #[test]
    fn retains_raw_and_compressed_wmf_with_one_or_two_uids() {
        for two in [false, true] {
            let source = wmf();
            let raw = payload(&source, two);
            assert_eq!(
                parse_wmf(&raw, two, &mut 1, source.len())
                    .unwrap()
                    .unwrap()
                    .as_ref(),
                source
            );
            let zipped = compressed(&source, two);
            assert_eq!(
                parse_wmf(&zipped, two, &mut 1, source.len())
                    .unwrap()
                    .unwrap()
                    .as_ref(),
                source
            );
            assert!(parse_wmf(&raw, two, &mut 0, source.len()).is_err());
            assert!(parse_wmf(&raw, two, &mut 10, source.len() - 1).is_err());
        }
    }

    #[test]
    fn rejects_malformed_wmf_framing_and_end_records() {
        let source = wmf();
        for (offset, value) in [(2, 8u16), (4, 0x200), (18, 2)] {
            let mut bad = source.clone();
            bad[offset..offset + 2].copy_from_slice(&value.to_le_bytes());
            assert!(parse_wmf(&payload(&bad, false), false, &mut 10, usize::MAX).is_err());
        }
        let mut bad = source.clone();
        bad[6..10].copy_from_slice(&0u32.to_le_bytes());
        assert!(parse_wmf(&payload(&bad, false), false, &mut 10, usize::MAX).is_err());
        bad[6..10].copy_from_slice(&((MAX_METAFILE_BYTES / 2 + 1) as u32).to_le_bytes());
        assert!(parse_wmf(&payload(&bad, false), false, &mut 10, usize::MAX).is_err());
        let mut bad = source;
        bad[22..24].copy_from_slice(&1u16.to_le_bytes());
        assert!(parse_wmf(&payload(&bad, false), false, &mut 10, usize::MAX).is_err());
        let placeable = placeable_wmf();
        assert_eq!(
            parse_wmf(&payload(&placeable, false), false, &mut 10, usize::MAX)
                .unwrap()
                .unwrap()
                .as_ref(),
            placeable
        );
        for offset in [16, 20] {
            let mut bad = placeable.clone();
            bad[offset] ^= 1;
            assert!(parse_wmf(&payload(&bad, false), false, &mut 10, usize::MAX).is_err());
        }
        let mut memory_handle = placeable.clone();
        memory_handle[4..6].copy_from_slice(&7u16.to_le_bytes());
        let checksum = (0..10).fold(0u16, |sum, i| {
            sum ^ u16::from_le_bytes(memory_handle[i * 2..i * 2 + 2].try_into().unwrap())
        });
        memory_handle[20..22].copy_from_slice(&checksum.to_le_bytes());
        assert!(parse_wmf(&payload(&memory_handle, false), false, &mut 10, usize::MAX).is_ok());
        let mut disk_handle = memory_handle;
        disk_handle[22..24].copy_from_slice(&2u16.to_le_bytes());
        assert!(parse_wmf(&payload(&disk_handle, false), false, &mut 10, usize::MAX).is_err());
        let mut members = wmf();
        members[16..18].copy_from_slice(&9u16.to_le_bytes()); // SHOULD be zero, not MUST.
        assert!(parse_wmf(&payload(&members, false), false, &mut 10, usize::MAX).is_ok());
    }
    #[test]
    fn wmf_rejects_bad_officeart_headers_truncation_and_zlib_framing() {
        let source = wmf();
        for length in 0..18 {
            assert!(parse_wmf(
                &payload(&source[..length], false),
                false,
                &mut 10,
                usize::MAX
            )
            .is_err());
        }
        for (version, instance) in [(1, 0x216), (0, 0x215), (0, 0x218)] {
            let data = payload(&source, false);
            assert!(read(
                Record {
                    kind: 0xf01b,
                    instance,
                    version,
                    payload: &data
                },
                &mut 10,
                usize::MAX
            )
            .is_err());
        }
        // An uncompressed metafile has exactly the stored bytes.
        let mut raw = payload(&source, false);
        raw.push(0);
        assert!(parse_wmf(&raw, false, &mut 10, usize::MAX).is_err());
        let mut zipped = compressed(&source, false);
        zipped[16..20].copy_from_slice(&((source.len() + 1) as u32).to_le_bytes());
        assert!(parse_wmf(&zipped, false, &mut 10, usize::MAX).is_err());
        let mut zipped = compressed(&source, false);
        *zipped.last_mut().unwrap() ^= 1;
        assert!(parse_wmf(&zipped, false, &mut 10, usize::MAX).is_err());
        let mut zipped = compressed(&source, false);
        zipped.push(0);
        let stored = (zipped.len() - 50) as u32;
        zipped[44..48].copy_from_slice(&stored.to_le_bytes());
        assert!(parse_wmf(&zipped, false, &mut 10, usize::MAX).is_err());
    }

    #[test]
    fn wmf_preserves_unknown_records_but_requires_one_terminal_eof() {
        let mut source = wmf();
        source.splice(18..18, [4, 0, 0, 0, 0x34, 0x12, 0xaa, 0xbb]);
        source[6..10].copy_from_slice(&16u32.to_le_bytes());
        source[12..16].copy_from_slice(&4u32.to_le_bytes());
        assert_eq!(
            parse_wmf(&payload(&source, false), false, &mut 2, usize::MAX)
                .unwrap()
                .unwrap()
                .as_ref(),
            source
        );
        let mut after_eof = wmf();
        after_eof.extend_from_slice(&[3, 0, 0, 0, 1, 0]);
        after_eof[6..10].copy_from_slice(&15u32.to_le_bytes());
        assert_eq!(
            parse_wmf(&payload(&after_eof, false), false, &mut 10, usize::MAX)
                .unwrap()
                .unwrap()
                .as_ref(),
            after_eof
        );
        let mut overflow = wmf();
        overflow[18..22].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(parse_wmf(&payload(&overflow, false), false, &mut 10, usize::MAX).is_err());
        let mut no_eof = wmf();
        no_eof[22..24].copy_from_slice(&1u16.to_le_bytes());
        assert!(parse_wmf(&payload(&no_eof, false), false, &mut 10, usize::MAX).is_err());
        let mut v100 = wmf();
        v100[4..6].copy_from_slice(&0x100u16.to_le_bytes());
        assert!(parse_wmf(&payload(&v100, false), false, &mut 10, usize::MAX).is_ok());
        let mut disk = placeable_wmf();
        disk[22..24].copy_from_slice(&2u16.to_le_bytes());
        assert!(parse_wmf(&payload(&disk, false), false, &mut 10, usize::MAX).is_ok());
    }
    #[test]
    fn wmf_declared_size_ceiling_is_distinct_from_invalid_headers() {
        let mut source = wmf();
        for words in [8, MAX_METAFILE_BYTES / 2, MAX_METAFILE_BYTES / 2 + 1] {
            source[6..10].copy_from_slice(&(words as u32).to_le_bytes());
            let result = validate_wmf(&source, &mut 10, false);
            if words == MAX_METAFILE_BYTES / 2 {
                assert!(result.unwrap());
            } else {
                let prefix = if words == 8 {
                    "UNSUPPORTED:"
                } else {
                    "LEGACY_RESOURCE_LIMIT:"
                };
                assert!(result.unwrap_err().starts_with(prefix));
            }
        }
    }

    #[test]
    fn wmf_stops_at_eof_and_keeps_the_bounded_original_payload() {
        for mut source in [wmf(), placeable_wmf()] {
            let start = if source.len() == 24 { 0 } else { 22 };
            let original_length = source.len();
            for length in [2, 4, 6, 8, 64] {
                for value in [0, 0xa5] {
                    source.truncate(original_length);
                    source.resize(original_length + length, value);
                    let words = ((source.len() - start) / 2) as u32;
                    source[start + 6..start + 10].copy_from_slice(&words.to_le_bytes());
                    for two in [false, true] {
                        for bytes in [payload(&source, two), compressed(&source, two)] {
                            assert_eq!(
                                parse_wmf(&bytes, two, &mut 1, source.len())
                                    .unwrap()
                                    .unwrap()
                                    .as_ref(),
                                source
                            );
                        }
                    }
                }
            }
        }
        let mut stated_short = wmf();
        stated_short[6..10].copy_from_slice(&11u32.to_le_bytes());
        assert!(parse_wmf(
            &payload(&stated_short, false),
            false,
            &mut 1,
            stated_short.len()
        )
        .unwrap()
        .is_some());
        let mut stated_long = wmf();
        stated_long[6..10].copy_from_slice(&22u32.to_le_bytes());
        assert!(parse_wmf(
            &payload(&stated_long, false),
            false,
            &mut 1,
            stated_long.len()
        )
        .unwrap()
        .is_some());
    }
    #[test]
    fn retains_uncompressed_emf_bytes_and_charges_record_work() {
        for two in [false, true] {
            let source = emf();
            let data = payload(&source, two);
            let mut budget = 2;
            let output = parse(&data, two, &mut budget, source.len())
                .unwrap()
                .unwrap();
            assert_eq!(output.as_ref(), source);
            assert!(matches!(output, Cow::Borrowed(_)));
            assert_eq!(budget, 0);
            assert!(parse(&data, two, &mut 1, source.len()).is_err());
            assert!(parse(&data, two, &mut 100, source.len() - 1).is_err());
        }
    }

    fn compressed(source: &[u8], two: bool) -> Vec<u8> {
        use std::io::Write;
        let mut compressor =
            flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
        compressor.write_all(source).unwrap();
        let compressed = compressor.finish().unwrap();
        let mut result = payload(&compressed, two);
        let start = if two { 32 } else { 16 };
        result[start..start + 4].copy_from_slice(&(source.len() as u32).to_le_bytes());
        result[start + 32] = 0;
        result
    }

    #[test]
    fn opaque_pict_recovery_still_rejects_corrupt_envelopes_and_expansion_limits() {
        let source = [0, 0, 0, 0, 0, 0, 0, 20, 0, 30, 0, 17, 2, 255, 0, 255];
        for two in [false, true] {
            let start = if two { 32 } else { 16 };
            let instance = if two { 0x543 } else { 0x542 };
            let read = |data: &[u8], remaining| {
                pict_placeholder(
                    Record {
                        kind: 0xf01c,
                        version: 0,
                        instance,
                        payload: data,
                    },
                    remaining,
                )
            };
            for data in [payload(&source, two), compressed(&source, two)] {
                assert_eq!(read(&data, source.len()).unwrap().view(&data), source);
                let mut invalid = data.clone();
                invalid[start + 33] = 0;
                assert!(read(&invalid, source.len()).is_err());
                assert!(read(&data[..data.len() - 1], source.len()).is_err());
                // Output beyond the retention budget is a resource limit.
                assert!(read(&data, source.len() - 1)
                    .err()
                    .unwrap()
                    .contains("byte budget exceeded"));
                // A declaration above the cap over a small payload is a
                // framing mismatch, not admission by declared size.
                invalid = data.clone();
                invalid[start..start + 4]
                    .copy_from_slice(&((MAX_METAFILE_BYTES + 1) as u32).to_le_bytes());
                let error = read(&invalid, usize::MAX).err().unwrap();
                assert!(error.starts_with("UNSUPPORTED:"), "{error}");
            }
            let mut damaged = compressed(&source, two);
            damaged[start + 34] ^= 0xff; // Damage the zlib header, not its declaration.
            assert!(read(&damaged, source.len()).is_err());
            let mut trailing = compressed(&source, two);
            trailing.push(0);
            let stored = (trailing.len() - start - 34) as u32;
            trailing[start + 28..start + 32].copy_from_slice(&stored.to_le_bytes());
            assert!(read(&trailing, source.len()).is_err());
            let valid = compressed(&source, two);
            for (version, instance) in [(1, instance), (0, 0x544)] {
                assert!(pict_placeholder(
                    Record {
                        kind: 0xf01c,
                        version,
                        instance,
                        payload: &valid
                    },
                    usize::MAX
                )
                .err()
                .unwrap()
                .contains("invalid OfficeArt PICT BLIP header"));
            }
        }
    }
    pub(crate) fn emf_test_blip() -> (Vec<u8>, Vec<u8>) {
        let source = emf();
        let payload = compressed(&source, false);
        let record = [
            0x3d40u16.to_le_bytes().to_vec(),
            0xf01au16.to_le_bytes().to_vec(),
            (payload.len() as u32).to_le_bytes().to_vec(),
            payload,
        ]
        .concat();
        (source, record)
    }
    pub(crate) fn wmf_test_blip() -> (Vec<u8>, Vec<u8>) {
        let source = wmf();
        let payload = compressed(&source, false);
        let record = [
            0x2160u16.to_le_bytes().to_vec(),
            0xf01bu16.to_le_bytes().to_vec(),
            (payload.len() as u32).to_le_bytes().to_vec(),
            payload,
        ]
        .concat();
        (source, record)
    }
    #[test]
    fn inflates_exactly_one_zlib_stream_without_rewriting_emf() {
        for two in [false, true] {
            let source = emf();
            let data = compressed(&source, two);
            let output = parse(&data, two, &mut 2, source.len()).unwrap().unwrap();
            assert_eq!(output.as_ref(), source);
            assert!(matches!(output, Cow::Owned(_)));
            let start = if two { 32 } else { 16 };
            for declared in [
                0,
                source.len() - 1,
                source.len() + 1,
                MAX_METAFILE_BYTES + 1,
            ] {
                let mut bad = data.clone();
                bad[start..start + 4].copy_from_slice(&(declared as u32).to_le_bytes());
                assert!(parse(&bad, two, &mut 100, usize::MAX).is_err());
            }
            let mut bad = data.clone();
            *bad.last_mut().unwrap() ^= 1; // RFC 1950 checksum is validated.
            assert!(parse(&bad, two, &mut 100, usize::MAX).is_err());
            let mut bad = data.clone();
            bad.push(0);
            let stored = (bad.len() - start - 34) as u32;
            bad[start + 28..start + 32].copy_from_slice(&stored.to_le_bytes());
            assert!(parse(&bad, two, &mut 100, usize::MAX).is_err());
            // Bytes past cbSave are not part of the metafile, but only a
            // compressed stream proves where it ends.
            let mut longer = data.clone();
            longer.extend([0x43, 5]);
            let output = parse(&longer, two, &mut 2, source.len()).unwrap().unwrap();
            assert_eq!(output.as_ref(), source);
            let mut raw = payload(&source, two);
            raw.push(0);
            assert!(parse(&raw, two, &mut 2, source.len() + 1).is_err());
        }
    }
    #[test]
    fn rejects_truncation_reserved_encodings_and_malformed_record_envelopes() {
        let source = emf();
        let data = payload(&source, false);
        for length in 0..data.len() {
            assert!(parse(&data[..length], false, &mut 100, usize::MAX).is_err());
        }
        for (offset, value) in [(48, 1u8), (49, 0)] {
            // compression/filter
            let mut bad = data.clone();
            bad[offset] = value;
            assert!(parse(&bad, false, &mut 100, usize::MAX).is_err());
        }
        for (offset, value) in [
            (4, 84u32),
            (4, 89),
            (48, 107),
            (52, 3),
            (88, 1),
            (88, 99),
            (92, 0),
            (92, 16),
            (92, 24),
            (92, u32::MAX),
        ] {
            let mut bad = source.clone();
            bad[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
            assert!(parse(&payload(&bad, false), false, &mut 100, usize::MAX).is_err());
        }
        let mut wrong = source;
        wrong[40..44].fill(0);
        assert!(parse(&payload(&wrong, false), false, &mut 100, usize::MAX)
            .unwrap()
            .is_none());
    }
}
