//! Borrowed OfficeArt property-table framing (MS-ODRAW 2.2.7-9).
//! Interpretation, duplicate policy and inheritance belong to the host format.
use std::ops::Range;

use super::{unsupported, Record};
#[cfg(any(test, feature = "direct-ppt"))]
use super::{ByteSpan, RecordSpan};

#[cfg(any(test, feature = "direct-doc", feature = "direct-xls"))]
pub(crate) struct Property<'a> {
    /// Full encoded property ID, including fBid and fComplex.
    pub opid: u16,
    pub value: u32,
    pub complex: Option<&'a [u8]>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg(any(test, feature = "direct-ppt"))]
pub(crate) struct PropertySpan {
    /// Full encoded property ID, including fBid and fComplex.
    pub opid: u16,
    pub value: u32,
    pub complex: Option<ByteSpan>,
}

/// Walk every entry and validate the complete complex-data tail without
/// allocating or decoding strings/actions. Callers must discard partial state
/// on error, including an error discovered after the final callback.
#[cfg(any(test, feature = "direct-doc", feature = "direct-xls"))]
pub(crate) fn visit<'a>(
    record: Record<'a>,
    budget: &mut usize,
    visitor: impl FnMut(Property<'a>) -> Result<(), String>,
) -> Result<(), String> {
    visit_kind(record, 0xf00b, budget, visitor)
}

/// Walk a shape-owned OfficeArtTertiaryFOPT table (MS-ODRAW 2.2.11).
/// Interpretation remains host-scoped; callers must explicitly select the
/// small property subset they support from tertiary options.
#[cfg(any(test, feature = "direct-doc", feature = "direct-xls"))]
pub(crate) fn visit_tertiary<'a>(
    record: Record<'a>,
    budget: &mut usize,
    visitor: impl FnMut(Property<'a>) -> Result<(), String>,
) -> Result<(), String> {
    visit_kind(record, 0xf122, budget, visitor)
}

#[cfg(any(test, feature = "direct-ppt"))]
pub(crate) fn visit_span(
    record: &RecordSpan,
    backing: &[u8],
    budget: &mut usize,
    visitor: impl FnMut(PropertySpan) -> Result<(), String>,
) -> Result<(), String> {
    visit_span_kind(record, backing, 0xf00b, budget, visitor)
}

#[cfg(any(test, feature = "direct-ppt"))]
pub(crate) fn visit_tertiary_span(
    record: &RecordSpan,
    backing: &[u8],
    budget: &mut usize,
    visitor: impl FnMut(PropertySpan) -> Result<(), String>,
) -> Result<(), String> {
    visit_span_kind(record, backing, 0xf122, budget, visitor)
}

#[cfg(any(test, feature = "direct-doc", feature = "direct-xls"))]
fn visit_kind<'a>(
    record: Record<'a>,
    expected_kind: u16,
    budget: &mut usize,
    mut visitor: impl FnMut(Property<'a>) -> Result<(), String>,
) -> Result<(), String> {
    decode_fopte(record, expected_kind, budget, |opid, value, complex| {
        visitor(Property {
            opid,
            value,
            complex: complex.map(|range| &record.payload[range]),
        })
    })
}

#[cfg(any(test, feature = "direct-ppt"))]
fn visit_span_kind(
    record: &RecordSpan,
    backing: &[u8],
    expected_kind: u16,
    budget: &mut usize,
    mut visitor: impl FnMut(PropertySpan) -> Result<(), String>,
) -> Result<(), String> {
    let viewed = record.view(backing)?;
    decode_fopte(viewed, expected_kind, budget, |opid, value, complex| {
        visitor(PropertySpan {
            opid,
            value,
            complex: complex
                .map(|range| {
                    record
                        .payload_span()
                        .checked_subrange(range, "OfficeArt complex shape property")
                })
                .transpose()?,
        })
    })
}

fn decode_fopte(
    record: Record<'_>,
    expected_kind: u16,
    budget: &mut usize,
    mut visitor: impl FnMut(u16, u32, Option<Range<usize>>) -> Result<(), String>,
) -> Result<(), String> {
    if record.kind != expected_kind || record.version != 3 {
        return Err(unsupported("invalid OfficeArt property table"));
    }
    let count = usize::from(record.instance);
    *budget = budget
        .checked_sub(count)
        .ok_or_else(|| crate::rejection::resource("OfficeArt property work budget exceeded"))?;
    let length = count * 6;
    let entries = record
        .payload
        .get(..length)
        .ok_or_else(|| unsupported("truncated OfficeArt properties"))?;
    let mut end = length;
    for entry in entries.as_chunks::<6>().0 {
        let opid = u16::from_le_bytes(entry[..2].try_into().unwrap());
        let value = u32::from_le_bytes(entry[2..].try_into().unwrap());
        let complex = if opid & 0x8000 != 0 {
            let start = end;
            let size = headerless_array_size(opid, value, &record.payload[start..])
                .unwrap_or(value as usize);
            end = end
                .checked_add(size)
                .filter(|n| *n <= record.payload.len())
                .ok_or_else(|| unsupported("truncated OfficeArt complex shape property"))?;
            Some(start..end)
        } else {
            None
        };
        visitor(opid, value, complex)?;
    }
    if end != record.payload.len() {
        return Err(unsupported("unexpected OfficeArt property data"));
    }
    Ok(())
}

/// The element encoding an IMsoArray-valued complex property (MS-ODRAW
/// 2.2.51 and each property's definition) permits: its `cbElem` values and
/// the element counts the property allows.
type ArrayShape = (&'static [u16], fn(u16) -> bool);

fn array_shape(property: u16) -> Option<ArrayShape> {
    // POINT (2.2.55), SG (2.2.58) and MSOSHADECOLOR (2.2.61) are 8-byte
    // elements, which 2.2.51 also allows truncated to their low four bytes
    // (0xFFF0).
    const EIGHT: &[u16] = &[8, 0xfff0];
    let any: fn(u16) -> bool = |_| true;
    Some(match property {
        // pVertices, pConnectionSites, pWrapPolygonVertices: POINT;
        // fillShadeColors: MSOSHADECOLOR.
        0x0145 | 0x0151 | 0x0383 | 0x0197 => (EIGHT, any),
        // pSegmentInfo: MSOPATHINFO (2.2.53).
        0x0146 => (&[2], any),
        // pConnectionSitesDir: FixedPoint; tableRowProperties and the five
        // dash styles: 32-bit integers.
        0x0152 | 0x03a0 | 0x01cf | 0x054f | 0x058f | 0x05cf | 0x060f => (&[4], any),
        // pAdjustHandles: ADJH (2.2.57).
        0x0155 => (&[36], any),
        // pGuides: SG. 2.3.6.27 allows 128; LibreOffice writes 137 for a block
        // arc.
        0x0156 => (EIGHT, any),
        // pInscribe: 0, 1, 2, 3 or 6 RECT (2.2.56, 2.3.6.29).
        0x0157 => (&[16], |n| matches!(n, 0..=3 | 6)),
        // pRelationTbl: three ULONGs per element (2.3.17.4).
        0x0504 => (&[12], any),
        // dgmConstrainBounds: exactly four 32-bit integers (2.3.17.9).
        0x0508 => (&[4], |n| n == 4),
        _ => return None,
    })
}

/// MS-ODRAW 2.2.8 defines a complex `op` as the size of the complex data,
/// which for an IMsoArray includes its 6-byte header. Some writers (LibreOffice's
/// escher export among them) store only the element bytes, `nElems * cbElem`,
/// while still writing the header into the complex data; Office reads those
/// files. When an array property's `op` equals exactly the element bytes of a
/// header that is valid for that property, the data spans header plus
/// elements. A header-inclusive `op` can never equal that product, so a
/// conforming table is read unchanged; anything else falls through to the
/// declared size and the usual consistency checks.
fn headerless_array_size(opid: u16, value: u32, data: &[u8]) -> Option<usize> {
    let (widths, counts) = array_shape(opid & 0x3fff)?;
    if value == 0 {
        return None;
    }
    let header = data.get(..6)?;
    let count = u16::from_le_bytes([header[0], header[1]]);
    let allocated = u16::from_le_bytes([header[2], header[3]]);
    let encoded = u16::from_le_bytes([header[4], header[5]]);
    if allocated < count || !widths.contains(&encoded) || !counts(count) {
        return None;
    }
    let width = if encoded == 0xfff0 {
        4
    } else {
        u32::from(encoded)
    };
    (u32::from(count) * width == value).then(|| value as usize + 6)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::officeart::{record_span_with_end, record_span_with_end_in};
    fn record(payload: &[u8], count: u16) -> Record<'_> {
        Record {
            kind: 0xf00b,
            version: 3,
            instance: count,
            payload,
        }
    }
    fn entry(opid: u16, value: u32) -> Vec<u8> {
        [opid.to_le_bytes().to_vec(), value.to_le_bytes().to_vec()].concat()
    }
    fn encoded_record(kind: u16, count: u16, payload: &[u8]) -> Vec<u8> {
        let options = (count << 4) | 3;
        [
            options.to_le_bytes().as_slice(),
            kind.to_le_bytes().as_slice(),
            (payload.len() as u32).to_le_bytes().as_slice(),
            payload,
        ]
        .concat()
    }
    fn array(count: u16, allocated: u16, width: u16, data: &[u8]) -> Vec<u8> {
        [
            count.to_le_bytes().as_slice(),
            allocated.to_le_bytes().as_slice(),
            width.to_le_bytes().as_slice(),
            data,
        ]
        .concat()
    }
    type Complexes = Vec<(u16, Vec<u8>)>;
    /// The complex data both visitors report, for either record kind.
    fn complexes(kind: u16, payload: &[u8], count: u16) -> [Result<Complexes, String>; 2] {
        let mut values = Vec::new();
        let mut work = usize::from(count);
        let table = Record {
            kind,
            ..record(payload, count)
        };
        let borrowed = visit_kind(table, kind, &mut work, |p| {
            values.push((p.opid, p.complex.unwrap_or_default().to_vec()));
            Ok(())
        })
        .map(|()| values);
        let mut spans = Vec::new();
        let encoded = encoded_record(kind, count, payload);
        let (span, _) = record_span_with_end(&encoded, 0, &mut 1, "property").unwrap();
        let mut work = usize::from(count);
        let owned = visit_span_kind(&span, &encoded, kind, &mut work, |p| {
            spans.push((
                p.opid,
                p.complex
                    .map_or_else(Vec::new, |c| encoded[c.range()].to_vec()),
            ));
            Ok(())
        })
        .map(|()| spans);
        [borrowed, owned]
    }
    #[test]
    fn reads_array_sizes_declared_without_their_header() {
        let vertices = array(2, 2, 8, &[1; 16]);
        let segments = array(3, 3, 2, &[2; 6]);
        let shades = array(2, 4, 0xfff0, &[3; 8]);
        let dashes = array(2, 2, 4, &[5; 8]);
        // Headerless `op` for five arrays, header-inclusive for ADJH,
        // with an ordinary scalar between them.
        let payload = [
            entry(0xc145, 16),
            entry(0x4104, 7),
            entry(0xc146, 6),
            entry(0x8197, 8),
            entry(0x81cf, 8),
            entry(0xc155, 42),
            entry(0xc156, 8),
            vertices.clone(),
            segments.clone(),
            shades.clone(),
            dashes.clone(),
            array(1, 1, 36, &[4; 36]),
            array(2, 2, 0xfff0, &[7; 8]),
        ]
        .concat();
        for values in complexes(0xf00b, &payload, 7) {
            let values = values.unwrap();
            assert_eq!(values[0], (0xc145, vertices.clone()));
            assert_eq!(values[2], (0xc146, segments.clone()));
            assert_eq!(values[3], (0x8197, shades.clone()));
            assert_eq!(values[4], (0x81cf, dashes.clone()));
            assert_eq!(values[5], (0xc155, array(1, 1, 36, &[4; 36])));
            assert_eq!(values[6], (0xc156, array(2, 2, 0xfff0, &[7; 8])));
        }
        let bounds = array(4, 4, 4, &[6; 16]);
        let tertiary = [entry(0x8508, 16), bounds.clone()].concat();
        for values in complexes(0xf122, &tertiary, 1) {
            assert_eq!(values.unwrap(), vec![(0x8508, bounds.clone())]);
        }
    }
    #[test]
    fn header_correction_never_admits_malformed_tables() {
        let cases = [
            // Element bytes declared, but the header is missing from the data.
            [entry(0xc145, 16), vec![2, 0, 2, 0, 8, 0], vec![1; 10]].concat(),
            // nElemsAlloc below nElems keeps the declared size.
            [entry(0xc145, 16), array(2, 1, 8, &[1; 16])].concat(),
            // Element bytes disagree with the declared size.
            [entry(0xc145, 12), array(2, 2, 8, &[1; 16])].concat(),
            // An element width the property does not define (POINT is 8).
            [entry(0xc145, 8), array(2, 2, 4, &[1; 8])].concat(),
            // 0xFFF0 marks truncated 8-byte elements; dash styles are 32-bit.
            [entry(0x81cf, 8), array(2, 2, 0xfff0, &[1; 8])].concat(),
            // A complex property that is not an IMsoArray is never widened.
            [entry(0xc380, 16), array(2, 2, 8, &[1; 16])].concat(),
            // A zero-length array property owns no data.
            [entry(0xc145, 0), array(0, 0, 8, &[])].concat(),
            // A header whose elements run past the table.
            [entry(0xc145, 8), array(1, 1, 8, &[])].concat(),
        ];
        for payload in cases {
            for result in complexes(0xf00b, &payload, 1) {
                assert!(result.unwrap_err().contains("OfficeArt"));
            }
        }
        // A count the property does not allow: four pInscribe rectangles.
        let inscribe = array(4, 4, 16, &[1; 64]);
        let payload = [entry(0xc157, 64), inscribe].concat();
        for result in complexes(0xf00b, &payload, 1) {
            assert!(result.unwrap_err().contains("OfficeArt"));
        }
        // LibreOffice writes more guides than the 128 pGuides allows.
        let guides = array(137, 137, 8, &[1; 137 * 8]);
        let payload = [entry(0xc156, 137 * 8), guides.clone()].concat();
        for result in complexes(0xf00b, &payload, 1) {
            assert_eq!(result.unwrap(), [(0xc156, guides.clone())]);
        }
        // dgmConstrainBounds holds exactly four elements.
        let tertiary = [entry(0x8508, 4), array(1, 1, 4, &[6; 4])].concat();
        for result in complexes(0xf122, &tertiary, 1) {
            assert!(result.unwrap_err().contains("OfficeArt"));
        }
    }
    #[test]
    fn preserves_bid_complex_bits_and_borrowed_data_without_reinterpreting_it() {
        let payload = [
            entry(0x4104, 7),
            entry(0xc105, 3),
            entry(0x8001, 0),
            vec![1, 2, 3],
        ]
        .concat();
        let mut values = Vec::new();
        let mut work = 3;
        visit(record(&payload, 3), &mut work, |p| {
            values.push((p.opid, p.value, p.complex));
            Ok(())
        })
        .unwrap();
        assert_eq!(
            values,
            vec![
                (0x4104, 7, None),
                (0xc105, 3, Some(&payload[18..21])),
                (0x8001, 0, Some(&payload[21..21]))
            ]
        );
        assert_eq!(work, 0);
        assert!(visit(record(&payload, 3), &mut 2, |_| Ok(())).is_err());
    }
    #[test]
    fn rejects_all_truncations_trailing_bytes_and_callback_failure() {
        let payload = [entry(0x8001, 3), vec![1, 2, 3]].concat();
        for length in 0..payload.len() {
            assert!(visit(record(&payload[..length], 1), &mut 10, |_| Ok(())).is_err());
        }
        assert!(visit(record(&[payload, vec![0]].concat(), 1), &mut 10, |_| Ok(())).is_err());
        assert!(visit(record(&entry(0x8001, u32::MAX), 1), &mut 10, |_| Ok(())).is_err());
        assert_eq!(
            visit(record(&entry(1, 2), 1), &mut 10, |_| Err("callback".into())),
            Err("callback".into())
        );
        let mut bad = record(&[], 0);
        bad.kind = 0xf122;
        assert!(visit(bad, &mut 10, |_| Ok(())).is_err());
        bad.kind = 0xf00b;
        bad.version = 15;
        assert!(visit(bad, &mut 10, |_| Ok(())).is_err());
    }

    #[test]
    fn tertiary_reuses_bounded_fopte_framing_without_weakening_primary_visit() {
        let payload = entry(0x01bf, 0x00600060);
        let tertiary = Record {
            kind: 0xf122,
            version: 3,
            instance: 1,
            payload: &payload,
        };
        let mut values = Vec::new();
        visit_tertiary(tertiary, &mut 1, |property| {
            values.push((property.opid, property.value));
            Ok(())
        })
        .unwrap();
        assert_eq!(values, [(0x01bf, 0x00600060)]);
        assert!(visit(tertiary, &mut 1, |_| Ok(())).is_err());
        assert!(visit_tertiary(tertiary, &mut 0, |_| Ok(())).is_err());

        let truncated = Record {
            payload: &payload[..5],
            ..tertiary
        };
        assert!(visit_tertiary(truncated, &mut 1, |_| Ok(())).is_err());
    }

    #[test]
    fn owned_visitation_matches_borrowed_payloads_and_budget_after_backing_moves() {
        let payload = [
            entry(0x4104, 7),
            entry(0xc105, 3),
            entry(0x8001, 0),
            vec![1, 2, 3],
        ]
        .concat();
        let mut bytes = vec![0xaa, 0xbb];
        bytes.extend(encoded_record(0xf00b, 3, &payload));
        let (span, _) = record_span_with_end(&bytes, 2, &mut 1, "property").unwrap();

        let mut borrowed = Vec::new();
        let mut borrowed_budget = 3;
        visit(
            span.view(&bytes).unwrap(),
            &mut borrowed_budget,
            |property| {
                borrowed.push((
                    property.opid,
                    property.value,
                    property.complex.map(<[u8]>::to_vec),
                ));
                Ok(())
            },
        )
        .unwrap();

        let moved = bytes;
        let mut owned = Vec::new();
        let mut span_budget = 3;
        visit_span(&span, &moved, &mut span_budget, |property| {
            owned.push((
                property.opid,
                property.value,
                property
                    .complex
                    .map(|complex| complex.view(&moved).map(<[u8]>::to_vec))
                    .transpose()?,
            ));
            Ok(())
        })
        .unwrap();
        assert_eq!(owned, borrowed);
        assert_eq!(span_budget, borrowed_budget);
        assert_eq!(owned[0].2, None);
        assert_eq!(owned[2].2, Some(Vec::new()));
    }

    #[test]
    fn owned_and_borrowed_visitors_match_all_truncation_and_callback_errors() {
        let payload = [entry(0x8001, 3), vec![1, 2, 3]].concat();
        for length in 0..payload.len() {
            let truncated = &payload[..length];
            let bytes = encoded_record(0xf00b, 1, truncated);
            let (span, _) = record_span_with_end(&bytes, 0, &mut 1, "property").unwrap();
            let mut borrowed_budget = 10;
            let borrowed = visit(span.view(&bytes).unwrap(), &mut borrowed_budget, |_| Ok(()));
            let mut span_budget = 10;
            let owned = visit_span(&span, &bytes, &mut span_budget, |_| Ok(()));
            assert_eq!(owned, borrowed, "payload length {length}");
            assert_eq!(span_budget, borrowed_budget, "payload length {length}");
        }

        let bytes = encoded_record(0xf00b, 1, &entry(1, 2));
        let (span, _) = record_span_with_end(&bytes, 0, &mut 1, "property").unwrap();
        assert_eq!(
            visit_span(&span, &bytes, &mut 10, |_| Err("callback".into())),
            Err("callback".into())
        );

        let mut borrowed_budget = 0;
        let borrowed = visit(span.view(&bytes).unwrap(), &mut borrowed_budget, |_| Ok(()));
        let mut span_budget = 0;
        let owned = visit_span(&span, &bytes, &mut span_budget, |_| Ok(()));
        assert_eq!(owned, borrowed);
        assert_eq!(span_budget, borrowed_budget);

        let trailing_bytes = encoded_record(0xf00b, 1, &[entry(1, 2), vec![9]].concat());
        let (trailing, _) = record_span_with_end(&trailing_bytes, 0, &mut 1, "property").unwrap();
        let mut callback_count = 0;
        assert!(visit_span(&trailing, &trailing_bytes, &mut 1, |_| {
            callback_count += 1;
            Ok(())
        })
        .is_err());
        assert_eq!(callback_count, 1);
    }

    #[test]
    fn owned_visitation_honors_record_kind_backing_and_parent_bounds() {
        let payload = entry(0x01bf, 0x00600060);
        let primary_bytes = encoded_record(0xf00b, 1, &payload);
        let (primary, _) = record_span_with_end(&primary_bytes, 0, &mut 1, "property").unwrap();
        assert!(visit_tertiary_span(&primary, &primary_bytes, &mut 1, |_| Ok(())).is_err());

        let tertiary_bytes = encoded_record(0xf122, 1, &payload);
        let (tertiary, _) = record_span_with_end(&tertiary_bytes, 0, &mut 1, "property").unwrap();
        assert!(visit_span(&tertiary, &tertiary_bytes, &mut 1, |_| Ok(())).is_err());
        visit_tertiary_span(&tertiary, &tertiary_bytes, &mut 1, |_| Ok(())).unwrap();
        assert!(visit_tertiary_span(
            &tertiary,
            &tertiary_bytes[..tertiary_bytes.len() - 1],
            &mut 1,
            |_| Ok(())
        )
        .is_err());

        let mut adjacent = primary_bytes.clone();
        adjacent.extend([9, 9, 9]);
        let short_parent =
            ByteSpan::new(0..primary_bytes.len() - 1, adjacent.len(), "parent").unwrap();
        assert!(record_span_with_end_in(&adjacent, &short_parent, 0, &mut 1, "property").is_err());
    }
}
