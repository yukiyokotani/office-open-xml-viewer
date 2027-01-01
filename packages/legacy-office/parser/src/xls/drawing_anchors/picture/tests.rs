use super::*;

fn object() -> Vec<u8> {
    let mut bytes = vec![0; 38];
    for (at, value) in [
        (0, 0x15u16),
        (2, 0x12),
        (4, 8),
        (6, 7),
        (8, 0x11),
        (22, 7),
        (24, 2),
        (26, 0xffff),
        (28, 8),
        (30, 2),
    ] {
        bytes[at..at + 2].copy_from_slice(&value.to_le_bytes());
    }
    bytes
}
fn table(entries: &[(u16, u32)]) -> Vec<u8> {
    entries
        .iter()
        .flat_map(|(id, value)| [id.to_le_bytes().to_vec(), value.to_le_bytes().to_vec()].concat())
        .collect()
}
fn parse(entries: &[(u16, u32)]) -> Result<Properties, String> {
    let bytes = table(entries);
    let mut props = Properties::default();
    props.read(
        ArtRecord {
            kind: 0xf00b,
            version: 3,
            instance: entries.len() as u16,
            payload: &bytes,
        },
        &mut 100,
    )?;
    Ok(props)
}

#[test]
fn keeps_local_index_signed_crop_and_rotation_without_layout_guesses() {
    let props = parse(&[
        (0x4104, 7),
        (4, (-45i32 * 65536) as u32),
        (0x100, i32::MIN as u32),
        (0x101, 65536),
        (0x102, 0),
        (0x103, i32::MAX as u32),
    ])
    .unwrap();
    assert_eq!(
        props.reference(0x200, Some(&object())).unwrap(),
        Some(PictureReference {
            store_index: 7,
            crop: [i32::MIN, 65536, 0, i32::MAX],
            rotation: -45 * 65536,
            clipboard_format: 0xffff,
            auto_picture: false,
        })
    );
    assert!(parse(&[(0x4104, 0)])
        .unwrap()
        .reference(0x200, Some(&object()))
        .unwrap()
        .is_none());
    assert!(props.reference(0x200, None).unwrap().is_none());
    for flag in [1, 4, 8, 1024] {
        assert!(props
            .reference(0x200 | flag, Some(&object()))
            .unwrap()
            .is_none());
    }
    for cf in [2u16, 9, 0xffff] {
        let mut data = object();
        data[26..28].copy_from_slice(&cf.to_le_bytes());
        assert!(passive_object(&data).unwrap());
    }
}

#[test]
fn an_ole_shape_shows_its_stored_presentation_picture() {
    let props = parse(&[(0x4104, 3)]).unwrap();
    // An embedded object, one shown as an icon and an ActiveX control, each
    // with an FtPictFmla behind the ordinary fields.
    for (flags, site) in [
        (0x0001u16, "XLS OLE object drawn from its stored picture"),
        (0x0009, "XLS OLE object drawn as its stored icon"),
        (0x0031, "XLS ActiveX control drawn from its stored picture"),
    ] {
        let mut data = object();
        data[32..34].copy_from_slice(&flags.to_le_bytes());
        data.extend([9, 0, 4, 0, 0, 0, 0, 0]);
        crate::rejection::take_best_effort();
        let reference = props.reference(0x200 | 16, Some(&data)).unwrap().unwrap();
        assert_eq!(reference.store_index, 3);
        assert!(crate::rejection::take_best_effort()
            .iter()
            .any(|(_, recorded)| *recorded == site));
        // The same object outside an OLE shape stays a non-plain picture.
        assert!(props.reference(0x200, Some(&data)).unwrap().is_none());
    }
    // Without a stored picture, or with malformed fields, nothing is shown.
    assert!(parse(&[(0x4104, 0)])
        .unwrap()
        .reference(0x200 | 16, Some(&object()))
        .unwrap()
        .is_none());
    let mut bad = object();
    bad[22] = 6;
    assert!(props.reference(0x200 | 16, Some(&bad)).unwrap().is_none());
    let mut both = object();
    both[32..34].copy_from_slice(&0x12u16.to_le_bytes());
    assert!(props.reference(0x200 | 16, Some(&both)).unwrap().is_none());
}

#[test]
fn distinguishes_undefined_bits_from_dde_control_camera_or_dynamic_pictures() {
    for bit in [1, 2, 3, 4, 5, 7, 8, 9] {
        let mut bytes = object();
        bytes[32..34].copy_from_slice(&(1u16 << bit).to_le_bytes());
        assert!(!passive_object(&bytes).unwrap());
    }
    let mut bytes = object();
    bytes[32..34].copy_from_slice(&0xfc41u16.to_le_bytes());
    bytes[34..].fill(255); // reserved values MUST be ignored.
    assert!(passive_object(&bytes).unwrap());
    bytes[32..34].copy_from_slice(&0x12u16.to_le_bytes());
    assert!(passive_object(&bytes).is_err());
    let mut bytes = object();
    bytes[8] |= 4;
    assert!(!passive_object(&bytes).unwrap());
    for extra in [vec![4, 0, 0, 0], vec![9, 0, 4, 0, 1, 2, 3, 4]] {
        assert!(!passive_object(&[object(), extra].concat()).unwrap());
    }
}

#[test]
fn rejects_truncated_or_misowned_picture_fields_instead_of_scanning_for_them() {
    let bytes = object();
    for length in 6..bytes.len() {
        assert!(passive_object(&bytes[..length]).is_err());
    }
    for at in [22, 24, 26, 28, 30] {
        let mut bad = bytes.clone();
        bad[at] = 99;
        assert!(passive_object(&bad).is_err());
    }
    let mut chart = bytes;
    chart[4] = 5;
    assert!(!passive_object(&chart).unwrap());
}

#[test]
fn does_not_turn_complex_linked_hidden_or_script_properties_into_indices() {
    for value in [1, 2, 4, 8, 10, 12, u32::MAX] {
        assert!(parse(&[(0x4104, 7), (0x106, value)])
            .unwrap()
            .reference(0x200, Some(&object()))
            .unwrap()
            .is_none());
    }
    for bit in [1, 7] {
        assert!(
            parse(&[(0x4104, 7), (0x3bf, (1 << bit) | (1 << (bit + 16)))])
                .unwrap()
                .reference(0x200, Some(&object()))
                .unwrap()
                .is_none()
        );
        assert!(parse(&[(0x4104, 7), (0x3bf, 1 << bit)])
            .unwrap()
            .reference(0x200, Some(&object()))
            .unwrap()
            .is_some());
    }
    let complex = [table(&[(0xc104, 3)]), vec![1, 2, 3]].concat();
    let mut props = Properties::default();
    props
        .read(
            ArtRecord {
                kind: 0xf00b,
                version: 3,
                instance: 1,
                payload: &complex,
            },
            &mut 10,
        )
        .unwrap();
    assert!(props.reference(0x200, Some(&object())).unwrap().is_none());
    for entries in [
        vec![(0x104, 7)],
        vec![(0x4104, 7), (0x4104, 8)],
        vec![(0x4106, 0)],
        vec![(0x4104, 7), (0x4100, 0)],
    ] {
        assert!(parse(&entries).is_err());
    }
    let mut props = parse(&[(0x4104, 7)]).unwrap();
    assert!(props
        .read(
            ArtRecord {
                kind: 0xf00b,
                version: 3,
                instance: 0,
                payload: &[]
            },
            &mut 10
        )
        .is_err());
}

#[test]
fn a_picture_object_with_only_ftcmo_is_a_plain_picture() {
    // FtCmo then FtEnd, with no FtCf/FtPioGrbit: Excel draws the picture.
    let mut bare = object()[..26].to_vec();
    bare[22..].fill(0);
    let props = parse(&[(0x4104, 3)]).unwrap();
    assert_eq!(
        props.reference(0x200, Some(&bare)).unwrap(),
        Some(PictureReference {
            store_index: 3,
            crop: [0; 4],
            rotation: 0,
            clipboard_format: 0xffff,
            auto_picture: false,
        })
    );
    // Anything else after FtCmo is still read as FtCf/FtPioGrbit.
    let mut other = bare.clone();
    other[22] = 1;
    assert!(props.reference(0x200, Some(&other)).is_err());
    let mut longer = bare.clone();
    longer.extend([0; 4]);
    assert!(props.reference(0x200, Some(&longer)).is_err());
    // A default-size object goes through the full-form check, which rejects
    // the missing fields.
    let mut default_size = bare.clone();
    default_size[8] |= 4;
    assert!(props.reference(0x200, Some(&default_size)).is_err());
    // An OLE shape keeps its own form check.
    assert!(props.reference(0x210, Some(&bare)).unwrap().is_none());
}
