use super::super::drawing_anchors::GroupFrame;
use super::*;

fn font(twips: u16, flags: u16, icv: u16, weight: u16, underline: u8, name: &str) -> Vec<u8> {
    let mut data = Vec::new();
    for value in [twips, flags, icv, weight, 0] {
        data.extend_from_slice(&value.to_le_bytes());
    }
    data.extend_from_slice(&[underline, 0, 0, 0, name.len() as u8, 0]);
    data.extend_from_slice(name.as_bytes());
    data
}

fn txo(grbit: u16, characters: u16, run_bytes: u16) -> Vec<u8> {
    let mut data = vec![0; 18];
    data[..2].copy_from_slice(&grbit.to_le_bytes());
    data[10..12].copy_from_slice(&characters.to_le_bytes());
    data[12..14].copy_from_slice(&run_bytes.to_le_bytes());
    data
}

fn runs(runs: &[(u16, u16)], characters: u16) -> Vec<u8> {
    let mut data = Vec::new();
    for &(at, font) in runs.iter().chain([(characters, 0)].iter()) {
        data.extend_from_slice(&at.to_le_bytes());
        data.extend_from_slice(&font.to_le_bytes());
        data.extend_from_slice(&[0; 4]);
    }
    data
}

fn compressed(text: &str) -> Vec<u8> {
    [vec![0], text.as_bytes().to_vec()].concat()
}

fn records(data: &[(u16, Vec<u8>)]) -> Vec<Record<'_>> {
    let mut offset = 0;
    data.iter()
        .map(|(kind, data)| {
            let record = Record {
                kind: *kind,
                offset,
                data,
            };
            offset += 4 + data.len();
            record
        })
        .collect()
}

/// Two fonts (FontIndex 0: 12 pt bold white Meiryo UI, 1: 25 pt black) and
/// one text box: TxO, its text and its runs.
fn workbook(
    grbit: u16,
    text: &[u8],
    characters: u16,
    text_runs: &[(u16, u16)],
) -> Vec<(u16, Vec<u8>)> {
    let run_data = runs(text_runs, characters);
    vec![
        (0x0031, font(240, 1, 9, 700, 0, "Meiryo UI")),
        (0x0031, font(500, 1, 8, 400, 0, "Meiryo UI")),
        (0x01b6, txo(grbit, characters, run_data.len() as u16)),
        (0x003c, text.to_vec()),
        (0x003c, run_data),
    ]
}

const TXO: usize = 2;

fn source(owned: &[(u16, Vec<u8>)], kind: u16, properties: &[(u16, u32)]) -> ShapeSource {
    ShapeSource {
        kind,
        properties: properties.to_vec(),
        complex: Vec::new(),
        text: Some(records(owned)[TXO].offset),
    }
}

fn leaf(flags: u32) -> Leaf {
    Leaf {
        flags,
        child: false,
        order: 3,
    }
}

fn project(
    owned: &[(u16, Vec<u8>)],
    defaults: &Table,
    shape: &ShapeSource,
    flags: u32,
) -> Result<Option<xlsx_model::ShapeInfo>, String> {
    let records = records(owned);
    let styles = styles::Styles::parse(&records).unwrap();
    let mut budget = usize::MAX;
    leaf(flags)
        .project(
            &records,
            &styles,
            defaults,
            shape,
            &mut budget,
            &mut MAX_ALTERNATIVE_WORK.clone(),
        )
        .map(|leaf| leaf.map(|projected| projected.info))
}

#[test]
fn newline_expansion_is_admitted_against_the_workbook_shape_budget() {
    let owned = workbook(
        0x0212,
        &compressed("\n".repeat(100).as_str()),
        100,
        &[(0, 0)],
    );
    let shape = source(&owned, 202, &[(0x01bf, 0x0010_0000), (0x01ff, 0x0008_0000)]);
    let records = records(&owned);
    let styles = styles::Styles::parse(&records).unwrap();
    // The encoded text fits; its 101 paragraph/run objects do not.
    let mut budget = 1024usize;
    let result = project_limited(&records, &styles, &shape, &mut budget);
    assert!(result.unwrap_err().contains("shape model retention budget"));
}

fn project_limited(
    records: &[Record<'_>],
    styles: &styles::Styles<'_>,
    shape: &ShapeSource,
    budget: &mut usize,
) -> Result<Option<(xlsx_model::ShapeInfo, i32)>, String> {
    leaf(0xa00)
        .project(
            records,
            styles,
            &excel_defaults(),
            shape,
            budget,
            &mut MAX_ALTERNATIVE_WORK.clone(),
        )
        .map(|leaf| leaf.map(|projected| (projected.info, projected.rotation)))
}

/// Excel's own drawing defaults in every corpus workbook (MS-ODRAW 2.2.12):
/// fAutoTextMargin, fill scheme color 0x41 and line scheme color 0x40.
fn excel_defaults() -> Table {
    let mut table = Table::default();
    for (id, value) in [
        (0x00bf, 0x0008_0008),
        (0x0181, 0x0800_0041),
        (0x01c0, 0x0800_0040),
    ] {
        table.add(id, value).unwrap();
    }
    table
}

/// The sample rectangle: fill #1B79AD, no line, flipped horizontally, with
/// centred white 12 pt bold text (Excel's XLSX writes the same `sp`).
const RECTANGLE: [(u16, u32); 6] = [
    (0x0087, 1),
    (0x0181, 0x00ad_791b),
    (0x01bf, 0x0010_0010),
    (0x01cb, 12_700),
    (0x01ff, 0x0008_0000),
    (0x03bf, 0x0002_0000),
];

#[test]
fn every_defined_wrap_mode_projects_square_or_none() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    for (mode, expected) in [
        (0, "square"),
        (1, "square"),
        (2, "none"),
        (3, "square"),
        (4, "square"),
    ] {
        let mut properties = RECTANGLE.to_vec();
        properties.push((0x0085, mode));
        let shape = source(&owned, 1, &properties);
        let info = project(&owned, &excel_defaults(), &shape, 0xa40)
            .unwrap()
            .unwrap();
        assert_eq!(info.text.unwrap().wrap, expected, "mode {mode}");
    }
    // An ignored mode is absent: the drawing-wide default still applies,
    // and it agrees with any other table of the same shape.
    let mut defaults = excel_defaults();
    defaults.add(0x0085, 2).unwrap();
    for mode in [3, 4] {
        let mut properties = RECTANGLE.to_vec();
        properties.push((0x0085, mode));
        let shape = source(&owned, 1, &properties);
        let info = project(&owned, &defaults, &shape, 0xa40).unwrap().unwrap();
        assert_eq!(info.text.unwrap().wrap, "none", "mode {mode}");
        let mut table = Table::default();
        table.add(0x0085, mode).unwrap();
        table.add(0x0085, 2).unwrap();
        assert_eq!(table.values.get(&0x0085), Some(&2));
    }
}

#[test]
fn rectangle_and_text_match_excels_xlsx_counterpart() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let shape = source(&owned, 1, &RECTANGLE);
    let info = project(&owned, &excel_defaults(), &shape, 0xa40)
        .unwrap()
        .unwrap();
    assert_eq!(info.z_order, 3);
    assert_eq!(info.fill_color.as_deref(), Some("#1B79AD"));
    assert!(info.stroke_color.is_none());
    assert_eq!(info.stroke_width, 0);
    assert!(
        matches!(&info.geom, xlsx_model::ShapeGeom::Preset { name, adj } if name == "rect" && adj.is_empty())
    );
    let text = info.text.unwrap();
    assert_eq!(
        (text.anchor.as_str(), text.wrap.as_str()),
        ("ctr", "square")
    );
    // fAutoTextMargin from the drawing defaults: DrawingML default insets.
    assert_eq!(
        [text.l_ins, text.t_ins, text.r_ins, text.b_ins],
        [91_440, 45_720, 91_440, 45_720]
    );
    assert_eq!(text.paragraphs.len(), 1);
    assert_eq!(text.paragraphs[0].align, "ctr");
    let xlsx_model::ShapeTextRun::Text {
        text,
        bold,
        italic,
        size,
        color,
        font_face,
        font_face_ea,
        ..
    } = &text.paragraphs[0].runs[0]
    else {
        panic!("text run expected");
    };
    assert_eq!(text, "2018");
    assert!(*bold && !*italic);
    assert_eq!(*size, 12.0);
    assert_eq!(color.as_deref(), Some("#FFFFFF"));
    assert_eq!(font_face.as_deref(), Some("Meiryo UI"));
    assert_eq!(font_face_ea.as_deref(), Some("Meiryo UI"));
}

#[test]
fn text_splits_paragraphs_at_line_feeds_and_runs_at_font_changes() {
    let text = "ab\n\ncd";
    let owned = workbook(0x0212, &compressed(text), 6, &[(0, 0), (1, 1), (5, 0)]);
    let shape = source(&owned, 202, &[(0x01bf, 0x0010_0000), (0x01ff, 0x0008_0000)]);
    let info = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap();
    assert!(info.fill.is_none() && info.stroke_color.is_none());
    let text = info.text.unwrap();
    assert_eq!(text.anchor, "t");
    let words: Vec<Vec<(String, f64)>> = text
        .paragraphs
        .iter()
        .map(|paragraph| {
            assert_eq!(paragraph.align, "l");
            paragraph
                .runs
                .iter()
                .map(|run| match run {
                    xlsx_model::ShapeTextRun::Text { text, size, .. } => (text.clone(), *size),
                    _ => panic!("text run expected"),
                })
                .collect()
        })
        .collect();
    assert_eq!(
        words,
        vec![
            vec![("a".into(), 12.0), ("b".into(), 25.0)],
            // An empty line keeps the height of the font at its position.
            vec![(String::new(), 25.0)],
            vec![("c".into(), 25.0), ("d".into(), 12.0)],
        ]
    );
    // High-byte text fragments decode as UTF-16.
    let wide: Vec<u8> = [
        vec![1],
        "予算".encode_utf16().flat_map(u16::to_le_bytes).collect(),
    ]
    .concat();
    let owned = workbook(0x0212, &wide, 2, &[(0, 0)]);
    let shape = source(&owned, 202, &[(0x01bf, 0x0010_0000), (0x01ff, 0x0008_0000)]);
    let info = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap();
    let xlsx_model::ShapeTextRun::Text { text, .. } = &info.text.unwrap().paragraphs[0].runs[0]
    else {
        panic!("text run expected");
    };
    assert_eq!(text, "予算");
}

#[test]
fn explicit_margins_apply_only_without_automatic_margins() {
    let owned = workbook(0x0212, &compressed("x"), 1, &[(0, 0)]);
    let explicit = [
        (0x0081, 0),
        (0x0082, 12_700),
        (0x00bf, 0x0008_0000),
        (0x01bf, 0x0010_0000),
        (0x01ff, 0x0008_0000),
    ];
    let shape = source(&owned, 202, &explicit);
    let text = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap()
        .text
        .unwrap();
    assert_eq!([text.l_ins, text.t_ins], [0, 12_700]);
    let mut automatic = explicit;
    automatic[2] = (0x00bf, 0x0008_0008);
    let shape = source(&owned, 202, &automatic);
    let text = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap()
        .text
        .unwrap();
    assert_eq!([text.l_ins, text.t_ins], [91_440, 45_720]);
    // The automatic margins of the drawing defaults do not replace margins
    // the shape states.
    let shape = source(&owned, 202, &[explicit[0], explicit[1], (0x00bf, 0)]);
    let text = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap()
        .text
        .unwrap();
    assert_eq!([text.l_ins, text.t_ins], [0, 12_700]);
}

#[test]
fn solid_lines_use_their_explicit_color_width_and_dash() {
    let owned = workbook(0x0212, &compressed("x"), 1, &[(0, 0)]);
    let shape = source(
        &owned,
        1,
        &[
            (0x0181, 0x0000_ff00),
            (0x01c0, 0x0000_00ff),
            (0x01cb, 19_050),
            (0x01ce, 6),
            (0x01ff, 0x0008_0008),
        ],
    );
    let info = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap();
    assert_eq!(info.fill_color.as_deref(), Some("#00FF00"));
    assert_eq!(info.stroke_color.as_deref(), Some("#FF0000"));
    assert_eq!(info.stroke_width, 19_050);
    assert_eq!(info.stroke_dash_style.as_deref(), Some("dash"));
    assert_eq!(info.stroke_line_join.as_deref(), Some("miter"));
    assert_eq!(info.stroke_miter_limit, Some(8.0));
    // Translucent paint: the XLSX counterpart's `a:alpha 50000` line is
    // saved as lineOpacity 0x8080, the same alpha byte.
    let shape = source(
        &owned,
        1,
        &[
            (0x0181, 0xff),
            (0x0182, 0x4000),
            (0x01c0, 0xccff),
            (0x01c1, 0x8080),
            (0x01ff, 0x0008_0008),
        ],
    );
    let info = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap();
    assert_eq!(info.fill_color.as_deref(), Some("#FF000040"));
    assert_eq!(info.stroke_color.as_deref(), Some("#FFCC0080"));
}

#[test]
fn editing_only_shape_booleans_are_accepted() {
    // fLockShapeType (Excel writes it explicitly false) and its siblings.
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let mut properties = RECTANGLE.to_vec();
    properties.push((0x033f, 0x0008_0000));
    let shape = source(&owned, 1, &properties);
    assert!(project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .is_some());
}

#[test]
fn hidden_shapes_are_not_drawn() {
    let owned = workbook(0x0212, &compressed("x"), 1, &[(0, 0)]);
    let mut properties = RECTANGLE.to_vec();
    properties[5] = (0x03bf, 0x0002_0002);
    let shape = source(&owned, 1, &properties);
    assert!(project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .is_none());
}

use crate::rejection::{take_best_effort, BestEffort};

/// The rectangle with these properties replacing its own values of them.
fn rectangle_with(owned: &[(u16, Vec<u8>)], kind: u16, properties: &[(u16, u32)]) -> ShapeSource {
    let mut all = RECTANGLE.to_vec();
    all.retain(|(id, _)| properties.iter().all(|(other, _)| other & 0x3fff != *id));
    all.extend_from_slice(properties);
    source(owned, kind, &all)
}

#[test]
fn shape_facts_without_a_projection_still_reject() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let reject = |properties: &[(u16, u32)], kind: u16, flags: u32, expected: &str| {
        let shape = rectangle_with(&owned, kind, properties);
        let error = project(&owned, &excel_defaults(), &shape, flags)
            .err()
            .unwrap_or_else(|| panic!("{expected} accepted"));
        assert!(error.contains(expected), "{expected}: {error}");
    };
    // OLE, master-linked and background shapes, and a shape without its
    // anchor or type flags.
    reject(&[], 1, 0xa10, "shape flags");
    reject(&[], 1, 0xa20, "shape flags");
    reject(&[], 1, 0xe00, "shape flags");
    reject(&[], 1, 0x200, "shape flags");
    // Shade-shape, title and background fills, a fill in its own
    // rectangle, and patterned lines.
    reject(&[(0x0180, 6)], 1, 0xa00, "non-solid");
    reject(&[(0x0180, 8)], 1, 0xa00, "non-solid");
    reject(&[(0x01bf, 0x0012_0012)], 1, 0xa00, "non-solid");
    reject(
        &[(0x01c4, 1), (0x01ff, 0x0008_0008)],
        1,
        0xa00,
        "non-solid XLS shape lines",
    );
    reject(&[(0x0085, 5)], 1, 0xa00, "invalid XLS text wrapping");
    // Rotated fonts.
    reject(&[(0x0089, 1)], 1, 0xa00, "property 0x0089");
    reject(&[(0x033f, 0x0001_0001)], 1, 0xa00, "background");
    reject(&[(0x033f, 0x0020_0020)], 1, 0xa00, "OLE icon");
    reject(&[(0x033f, 0x0080_0000)], 1, 0xa00, "flip overrides");
    // A picture fill names its picture.
    reject(&[(0x0180, 3)], 1, 0xa00, "without its picture");
    // Primary and tertiary tables that disagree have no precedence.
    let mut conflicting = RECTANGLE.to_vec();
    conflicting.push((0x0181, 0x0800_0041));
    let shape = source(&owned, 1, &conflicting);
    assert!(project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap_err()
        .contains("conflicting"));

    let text_error = |owned: &[(u16, Vec<u8>)]| {
        let shape = source(owned, 1, &RECTANGLE);
        project(owned, &excel_defaults(), &shape, 0xa00).unwrap_err()
    };
    // Text linked to a cell draws the text Excel stored for it. ObjFmla
    // (2.5.187): cbFmla 12 = ObjectParsedFormula (cce 5, unused, PtgRef
    // B2) plus one padding byte, ending the record.
    let mut formula = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let with = |size: u8, bytes: &[u8]| {
        let mut owned = formula.clone();
        owned[TXO].1[16] = size;
        owned[TXO].1.extend(bytes);
        owned
    };
    let valid = [5, 0, 0, 0, 0, 0, 0x24, 1, 0, 1, 0, 0];
    for (size, bytes) in [
        // cbFmla past the record.
        (12, vec![]),
        // Odd cbFmla, otherwise a valid formula.
        (11, valid[..11].to_vec()),
        // Bytes after the ObjFmla.
        (12, [valid.as_slice(), &[0, 0]].concat()),
        // Tokens that do not fit, none, a truncated PtgRef, a second Ptg
        // and a Ptg the structure does not allow (PtgInt).
        (2, vec![1, 0]),
        (6, vec![1, 0, 0, 0, 0, 0]),
        (8, vec![0, 0, 0, 0, 0, 0, 0, 0]),
        (8, vec![1, 0, 0, 0, 0, 0, 0x24, 0]),
        (14, vec![6, 0, 0, 0, 0, 0, 0x24, 1, 0, 1, 0, 0x1c, 0, 0]),
        (10, vec![3, 0, 0, 0, 0, 0, 0x1e, 1, 0, 0]),
    ] {
        assert!(
            text_error(&with(size, &bytes)).contains("truncated BIFF TxO formula"),
            "{size} {bytes:?}"
        );
    }
    // Without the optional unused bytes (cce, PtgRef B2, one padding byte),
    // and with the reserved bit 7 of the Ptg set.
    for linked in [
        with(8, &[5, 0, 0x24, 1, 0, 1, 0, 0]),
        with(8, &[5, 0, 0xa4, 1, 0, 1, 0, 0]),
        with(12, &[5, 0, 0, 0, 0, 0, 0xa4, 1, 0, 1, 0, 0]),
    ] {
        let shape = source(&linked, 1, &RECTANGLE);
        let text = project(&linked, &excel_defaults(), &shape, 0xa00)
            .unwrap()
            .and_then(|info| info.text)
            .expect("linked text");
        assert!(matches!(
            &text.paragraphs[0].runs[0],
            xlsx_model::ShapeTextRun::Text { text, .. } if text == "2018"
        ));
    }
    formula[TXO].1[16] = 12;
    formula[TXO].1.extend(valid);
    crate::rejection::take_best_effort();
    let shape = source(&formula, 1, &RECTANGLE);
    let linked = project(&formula, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .and_then(|info| info.text)
        .expect("linked text");
    assert!(matches!(
        &linked.paragraphs[0].runs[0],
        xlsx_model::ShapeTextRun::Text { text, .. } if text == "2018"
    ));
    assert_eq!(
        crate::rejection::take_best_effort(),
        [(
            crate::rejection::BestEffort::Skipped,
            "XLS shape text linked to a formula is not projected"
        )]
    );
    assert!(text_error(&workbook(0x0224, &compressed("2018"), 4, &[(1, 0)])).contains("runs"));
    assert!(text_error(&workbook(0x0224, &compressed("20189"), 4, &[(0, 0)])).contains("longer"));
}

#[test]
fn shape_types_are_the_presets_office_converts_them_to() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let styles_records = records(&owned);
    let styles = styles::Styles::parse(&styles_records).unwrap();
    let projected = |kind: u16, properties: &[(u16, u32)], flags: u32| {
        let shape = rectangle_with(&owned, kind, properties);
        let mut budget = usize::MAX;
        leaf(flags)
            .project(
                &styles_records,
                &styles,
                &excel_defaults(),
                &shape,
                &mut budget,
                &mut MAX_ALTERNATIVE_WORK.clone(),
            )
            .unwrap()
            .unwrap()
    };
    let name = |projected: &Projected| match &projected.info.geom {
        xlsx_model::ShapeGeom::Preset { name, adj } => {
            assert!(adj.is_empty());
            name.clone()
        }
        _ => panic!("preset expected"),
    };
    take_best_effort();
    for (kind, expected) in [
        (2, "roundRect"),
        (3, "ellipse"),
        (5, "triangle"),
        (13, "rightArrow"),
        (61, "wedgeRectCallout"),
        (202, "rect"),
    ] {
        let shape = projected(kind, &[], 0xa00);
        assert_eq!(name(&shape), expected);
        assert_eq!(shape.preset, Some((kind, [None; 10])));
    }
    // A line and a connector carry fConnector.
    assert_eq!(name(&projected(20, &[], 0xb00)), "line");
    assert_eq!(name(&projected(34, &[], 0xb00)), "bentConnector3");
    assert!(take_best_effort().is_empty());
    // Adjust values wait for the shape's extent: a right arrow whose head
    // starts at 17280/21600 of a 2:1 shape.
    let arrow = projected(13, &[(0x0147, 17_280)], 0xa00);
    assert_eq!(
        arrow.preset,
        Some((13, {
            let mut adjust = [None; 10];
            adjust[0] = Some(17_280);
            adjust
        }))
    );
    let (kind, legacy) = arrow.preset.unwrap();
    assert_eq!(
        preset_adjustments(kind, &legacy, 2_000_000.0, 1_000_000.0),
        [None, Some(40_000.0)]
    );
    assert!(take_best_effort().is_empty());
    // The head of a striped arrow is measured without an adjust value.
    assert_eq!(
        preset_adjustments(93, &[None; 10], 2_000_000.0, 1_000_000.0),
        [None, Some(50_000.0)]
    );
    // Adjust values without an established conversion keep the preset's
    // default proportions.
    let mut unknown = [None; 10];
    unknown[0] = Some(1);
    assert!(preset_adjustments(96, &unknown, 100.0, 100.0).is_empty());
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::Approximated,
            "XLS drawing shape type is not projected"
        )]
    );
    // A shape type without a preset is its bounding rectangle.
    assert_eq!(name(&projected(250, &[], 0xa00)), "rect");
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::Approximated,
            "XLS drawing shape type is not projected"
        )]
    );
}

#[test]
fn a_typed_shape_with_its_own_path_is_drawn_from_the_path() {
    // The closed triangle of `freeform_polygons_become_custom_geometry` on
    // a shape of type 100, with text and a pInscribe rectangle.
    let vertices = [
        vec![3, 0, 3, 0, 8, 0],
        [0i32, 0, 100, 0, 50, 50]
            .iter()
            .flat_map(|v| v.to_le_bytes())
            .collect(),
    ]
    .concat();
    let segments = [
        vec![4, 0, 4, 0, 2, 0],
        [0x4000u16, 0x0002, 0x6001, 0x8000]
            .iter()
            .flat_map(|v| v.to_le_bytes())
            .collect::<Vec<u8>>(),
    ]
    .concat();
    let owned = workbook(0x0212, &compressed("x"), 1, &[(0, 0)]);
    let mut shape = source(
        &owned,
        100,
        &[
            (0x0142, 100),
            (0x0143, 50),
            (0xc145, vertices.len() as u32),
            (0xc146, segments.len() as u32),
            (0xc157, 22),
            (0x0181, 0xff),
            (0x01c0, 0),
            (0x01ff, 0x0008_0008),
        ],
    );
    shape.complex = vec![(0x145, vertices), (0x146, segments), (0x157, vec![0; 22])];
    take_best_effort();
    let info = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap();
    let xlsx_model::ShapeGeom::Custom { paths } = &info.geom else {
        panic!("custom geometry expected");
    };
    assert_eq!(
        (paths[0].w, paths[0].h, paths[0].commands.len()),
        (100.0, 50.0, 4)
    );
    // The text is laid out in the shape's bounds.
    assert_eq!(info.text.unwrap().paragraphs.len(), 1);
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::Approximated,
            "XLS freeform text rectangles are not projected"
        )]
    );
}

#[test]
fn lines_carry_their_ends_and_compound_style() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    take_best_effort();
    // Diamond start, large wide arrow end, a double line of 6 pt.
    let shape = rectangle_with(
        &owned,
        20,
        &[
            (0x01bf, 0x0010_0000),
            (0x01c0, 0x0082_6015),
            (0x01cb, 76_200),
            (0x01cc, 0x0008_0000),
            (0x01cd, 1),
            (0x01d0, 3),
            (0x01d1, 5),
            (0x01d4, 2),
            (0x01d5, 2),
            (0x01ff, 0x0008_0008),
        ],
    );
    let info = project(&owned, &excel_defaults(), &shape, 0xb00)
        .unwrap()
        .unwrap();
    assert!(info.fill.is_none() && info.fill_color.is_none());
    assert_eq!(info.stroke_color.as_deref(), Some("#156082"));
    assert_eq!(info.stroke_width, 76_200);
    assert_eq!(info.stroke_cmpd.as_deref(), Some("dbl"));
    let end = |end: &Option<xlsx_model::ShapeLineEnd>| {
        end.as_ref()
            .map(|end| (end.r#type.clone(), end.w.clone(), end.len.clone()))
    };
    assert_eq!(
        end(&info.stroke_head_end),
        Some(("diamond".into(), "med".into(), "med".into()))
    );
    assert_eq!(
        end(&info.stroke_tail_end),
        Some(("arrow".into(), "lg".into(), "lg".into()))
    );
    assert!(take_best_effort().is_empty());
    // A line style outside MSOLINESTYLE is the simple line.
    let shape = rectangle_with(&owned, 1, &[(0x01cd, 9), (0x01ff, 0x0008_0008)]);
    let info = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap();
    assert!(info.stroke_cmpd.is_none());
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::IgnoredValue,
            "XLS drawing shape property is not projected"
        )]
    );
}

#[test]
fn scheme_colors_come_from_the_workbook_color_table() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    take_best_effort();
    // A fill and line left to Excel's drawing defaults: the window
    // background (Icv 0x41) and the window text color (0x40).
    let shape = source(&owned, 1, &[(0x01ff, 0x0008_0008)]);
    let info = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap();
    assert_eq!(info.fill_color.as_deref(), Some("#FFFFFF"));
    assert_eq!(info.stroke_color.as_deref(), Some("#000000"));
    // Icv 0x0A is red in the built-in palette.
    let shape = rectangle_with(&owned, 1, &[(0x0181, 0x0800_000a)]);
    let info = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap();
    assert_eq!(info.fill_color.as_deref(), Some("#FF0000"));
    assert!(take_best_effort().is_empty());
    // A system-indexed color, a palette index and an Icv outside the table
    // state no color: the fill is the white and the line the black MS-ODRAW
    // gives them.
    for (fill, line) in [
        (0x1000_0005, 0x1000_0008),
        (0x0100_0002, 0x0100_0003),
        (0x0800_0045, 0x0800_0046),
    ] {
        let shape = rectangle_with(
            &owned,
            1,
            &[(0x0181, fill), (0x01c0, line), (0x01ff, 0x0008_0008)],
        );
        let info = project(&owned, &excel_defaults(), &shape, 0xa00)
            .unwrap()
            .unwrap();
        assert_eq!(info.fill_color.as_deref(), Some("#FFFFFF"));
        assert_eq!(info.stroke_color.as_deref(), Some("#000000"));
        assert_eq!(
            take_best_effort(),
            [(
                BestEffort::IgnoredValue,
                "XLS drawing palette or scheme colors are not projected"
            ); 2]
        );
    }
}

#[test]
fn shadows_and_properties_without_a_counterpart_are_not_drawn() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let plain = project(
        &owned,
        &excel_defaults(),
        &source(&owned, 1, &RECTANGLE),
        0xa00,
    )
    .unwrap()
    .unwrap();
    take_best_effort();
    for (properties, expected) in [
        // fShadow with its color and offsets.
        (
            vec![(0x0201, 0), (0x0205, 76_200), (0x023f, 0x0003_0002)],
            "XLS drawing shadows are not projected",
        ),
        // A 3-D property, a complex one and a BLIP reference other than
        // the fill's.
        (
            vec![(0x0281, 5)],
            "XLS drawing shape property is not projected",
        ),
        (
            vec![(0xc0c0, 4)],
            "XLS drawing shape complex property is not projected",
        ),
        (
            vec![(0x41c5, 1)],
            "XLS drawing shape BLIP property is not projected",
        ),
    ] {
        let shape = rectangle_with(&owned, 1, &properties);
        let info = project(&owned, &excel_defaults(), &shape, 0xa00)
            .unwrap()
            .unwrap();
        assert_eq!(
            serde_json::to_value(&info).unwrap(),
            serde_json::to_value(&plain).unwrap()
        );
        assert_eq!(take_best_effort(), [(BestEffort::Skipped, expected)]);
    }
    // A shadow that is switched off needs no decision.
    let shape = rectangle_with(&owned, 1, &[(0x0201, 0), (0x023f, 0x0002_0000)]);
    project(&owned, &excel_defaults(), &shape, 0xa00).unwrap();
    assert!(take_best_effort().is_empty());
}

/// fillShadeColors: an IMsoArray of (color, 16.16 position).
fn shade_colors(stops: &[(u32, u32)]) -> Vec<u8> {
    let mut data = Vec::new();
    for value in [stops.len() as u16, stops.len() as u16, 8] {
        data.extend(value.to_le_bytes());
    }
    for (color, position) in stops {
        data.extend(color.to_le_bytes());
        data.extend(position.to_le_bytes());
    }
    data
}

#[test]
fn shaded_fills_are_gradients() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let fill = |properties: &[(u16, u32)], colors: Option<Vec<u8>>| {
        let mut shape = rectangle_with(&owned, 1, properties);
        if let Some(colors) = colors {
            shape.properties.push((0xc197, colors.len() as u32));
            shape.complex.push((0x197, colors));
        }
        let info = project(&owned, &excel_defaults(), &shape, 0xa00)
            .unwrap()
            .unwrap();
        (
            serde_json::to_value(&info.fill).unwrap(),
            info.fill_color.clone(),
        )
    };
    take_best_effort();
    // Excel's two-color vertical gradient: red (fill) at the top, blue
    // (back) at the bottom, with the fill 40% opaque.
    let (linear, fallback) = fill(
        &[
            (0x0180, 7),
            (0x0181, 0x0000_00ff),
            (0x0182, 0x6666),
            (0x0183, 0x00ff_0000),
            (0x018c, 100),
        ],
        None,
    );
    assert_eq!(
        linear,
        serde_json::json!({
            "fillType": "gradient",
            "stops": [
                {"position": 0.0, "color": "FF000066"},
                {"position": 1.0, "color": "0000FF"}
            ],
            "angle": 90.0,
            "gradType": "linear",
            "scaled": true,
            "rotWithShape": false
        })
    );
    assert_eq!(fallback.as_deref(), Some("#0000FF"));
    // msofillShade at 225 degrees with authored stops.
    let (stops, _) = fill(
        &[(0x0180, 4), (0x018b, 225 << 16), (0x018c, 100)],
        Some(shade_colors(&[
            (0x0000_00ff, 0),
            (0x0000_c800, 0x8000),
            (0x00ff_ffff, 0x1_0000),
        ])),
    );
    assert_eq!(stops["angle"], 225.0);
    assert_eq!(stops["scaled"], false);
    assert_eq!(
        stops["stops"],
        serde_json::json!([
            {"position": 0.0, "color": "FF0000"},
            {"position": 0.5, "color": "00C800"},
            {"position": 1.0, "color": "FFFFFF"}
        ])
    );
    // msofillShadeCenter: from the fillTo rectangle to the bounds. Excel
    // writes 0.5 four times for "from center" and nothing for "from corner".
    let (center, _) = fill(
        &[
            (0x0180, 5),
            (0x0181, 0x00e6_aa78),
            (0x018c, 100),
            (0x018d, 0x8000),
            (0x018e, 0x8000),
            (0x018f, 0x8000),
            (0x0190, 0x8000),
        ],
        None,
    );
    assert_eq!(
        center,
        serde_json::json!({
            "fillType": "gradient",
            "stops": [
                {"position": 0.0, "color": "78AAE6"},
                {"position": 1.0, "color": "FFFFFF"}
            ],
            "angle": 0.0,
            "gradType": "radial",
            "path": "rect",
            "fillToRect": {"l": 0.5, "t": 0.5, "r": 0.5, "b": 0.5},
            "rotWithShape": false
        })
    );
    let (corner, _) = fill(&[(0x0180, 5), (0x0181, 0x00e6_aa78), (0x018c, 100)], None);
    assert_eq!(
        corner["fillToRect"],
        serde_json::json!({"r": 1.0, "b": 1.0})
    );
    assert!(take_best_effort().is_empty());
}

#[test]
fn picture_fills_wait_for_their_media() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let styles_records = records(&owned);
    let styles = styles::Styles::parse(&styles_records).unwrap();
    let projected = |properties: &[(u16, u32)]| {
        let shape = rectangle_with(&owned, 1, properties);
        let mut budget = usize::MAX;
        leaf(0xa00)
            .project(
                &styles_records,
                &styles,
                &excel_defaults(),
                &shape,
                &mut budget,
                &mut MAX_ALTERNATIVE_WORK.clone(),
            )
            .unwrap()
            .unwrap()
    };
    take_best_effort();
    // A texture repeats and a picture is stretched; fillOpacity applies.
    let texture = projected(&[(0x0180, 2), (0x4186, 3)]);
    assert_eq!(texture.blip.as_ref().map(|blip| blip.store), Some(3));
    assert_eq!(
        serde_json::to_value(&texture.info.fill).unwrap(),
        serde_json::json!({
            "fillType": "image",
            "imagePath": "legacy-xls/image/3",
            "mimeType": "",
            "layout": "tile",
            "align": [0.0, 0.0],
            "offset": [0.0, 0.0]
        })
    );
    assert!(texture.info.fill_color.is_none());
    let picture = projected(&[(0x0180, 3), (0x0182, 0x8000), (0x4186, 4)]);
    let fill = serde_json::to_value(&picture.info.fill).unwrap();
    assert_eq!(
        (&fill["layout"], &fill["alpha"]),
        (&"stretch".into(), &0.5.into())
    );
    assert!(take_best_effort().is_empty());
    // A texture with an authored tile size is drawn at the picture's size.
    projected(&[(0x0180, 2), (0x0189, 914_400), (0x4186, 3)]);
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::Approximated,
            "non-solid XLS shape fills are not projected"
        )]
    );
    // A pattern takes its colors now and its preset from the bitmap.
    let pattern = projected(&[(0x0180, 1), (0x0181, 0), (0x0183, 0x0000_ffff), (0x4186, 1)]);
    assert_eq!(pattern.blip.as_ref().map(|blip| blip.store), Some(1));
    assert_eq!(
        serde_json::to_value(&pattern.info.fill).unwrap(),
        serde_json::json!({"fillType": "pattern", "fg": "000000", "bg": "FFFF00", "preset": ""})
    );
    assert_eq!(pattern.info.fill_color.as_deref(), Some("#000000"));
    let bitmap = pattern::tests::png(pattern::tests::DARK_DOWN);
    assert_eq!(fill::pattern_preset(&bitmap, "png"), "dkDnDiag");
    assert!(take_best_effort().is_empty());
    // A bitmap this reader does not decode is an even mix of both colors.
    assert_eq!(fill::pattern_preset(b"BM", "bmp"), "pct50");
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::Approximated,
            "non-solid XLS shape fills are not projected"
        )]
    );
}

#[test]
fn text_direction_and_fonts_follow_the_shape_model() {
    let hebrew = |text: &str| -> Vec<u8> {
        [
            vec![1],
            text.encode_utf16().flat_map(u16::to_le_bytes).collect(),
        ]
        .concat()
    };
    let paragraphs = |owned: &[(u16, Vec<u8>)], direction: u32| {
        let shape = rectangle_with(owned, 1, &[(0x0087, 0), (0x008b, direction)]);
        let info = project(owned, &excel_defaults(), &shape, 0xa00)
            .unwrap()
            .unwrap();
        info.text
            .unwrap()
            .paragraphs
            .iter()
            .map(|paragraph| (paragraph.rtl, paragraph.align.clone()))
            .collect::<Vec<_>>()
    };
    take_best_effort();
    // txdir from the context: each paragraph follows its first strong
    // character; the TxO alignment stays as stored.
    let mixed = workbook(
        0x0212,
        &hebrew("1 \u{05d0}b\nab \u{05d0}\n12"),
        12,
        &[(0, 0)],
    );
    assert_eq!(
        paragraphs(&mixed, 2),
        [
            (true, "l".to_string()),
            (false, "l".into()),
            (false, "l".into())
        ]
    );
    assert_eq!(paragraphs(&mixed, 0), vec![(false, "l".to_string()); 3]);
    assert_eq!(paragraphs(&mixed, 1), vec![(true, "l".to_string()); 3]);
    assert!(take_best_effort().is_empty());

    let run = |owned: &[(u16, Vec<u8>)]| {
        let shape = source(owned, 1, &RECTANGLE);
        let info = project(owned, &excel_defaults(), &shape, 0xa00)
            .unwrap()
            .unwrap();
        let xlsx_model::ShapeTextRun::Text { bold, color, .. } =
            info.text.unwrap().paragraphs.remove(0).runs.remove(0)
        else {
            panic!("text run expected");
        };
        (bold, color)
    };
    // Underline: the run is drawn without it.
    let mut underlined = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    underlined[0].1 = font(240, 1, 9, 700, 1, "Meiryo UI");
    assert_eq!(run(&underlined), (true, Some("#FFFFFF".into())));
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::Approximated,
            "XLS shape text underline, strikethrough or font effects are not projected"
        )]
    );
    // A weight between normal and bold is the nearer of the two.
    for (weight, bold) in [(600, true), (500, false)] {
        let mut owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
        owned[0].1 = font(240, 1, 9, weight, 0, "Meiryo UI");
        assert_eq!(run(&owned).0, bold);
        assert_eq!(
            take_best_effort(),
            [(
                BestEffort::Approximated,
                "XLS shape text font weight is not projected"
            )]
        );
    }
    // The automatic font color is the window text color.
    let mut automatic = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    automatic[0].1 = font(240, 1, 0x7fff, 700, 0, "Meiryo UI");
    assert_eq!(run(&automatic), (true, Some("#000000".into())));
    assert!(take_best_effort().is_empty());
    // An Icv outside the color table states no color.
    let mut unknown = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    unknown[0].1 = font(240, 1, 0x48, 700, 0, "Meiryo UI");
    assert_eq!(run(&unknown), (true, Some("#000000".into())));
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::IgnoredValue,
            "XLS shape text system colors are not projected"
        )]
    );
}

#[test]
fn drawing_group_hidden_and_property_checks() {
    let defaults = excel_defaults();
    let group = |properties: &[(u16, u32)]| ShapeSource {
        kind: 0,
        properties: properties.to_vec(),
        complex: Vec::new(),
        text: None,
    };
    assert!(!group_hidden(&defaults, &group(&[(0x0004, 0), (0x03bf, 0x0002_0000)])).unwrap());
    assert!(group_hidden(&defaults, &group(&[(0x03bf, 0x0002_0002)])).unwrap());
    // Rotation belongs to the group frame and is composed with the members.
    assert!(!group_hidden(&defaults, &group(&[(0x0004, 1)])).unwrap());
    // An editor's identifier, and a position only Word reads.
    assert!(!group_hidden(&defaults, &group(&[(0x0388, 1), (0x0391, 2)])).unwrap());
    assert!(group_hidden(&defaults, &group(&[(0x0200, 1)])).is_err());
}

fn placement(
    groups: Vec<GroupFrame>,
    anchor: Option<[i32; 4]>,
    rotation: i32,
    flips: (bool, bool),
) -> Placement {
    Placement {
        groups,
        anchor,
        rotation,
        flip_h: flips.0,
        flip_v: flips.1,
    }
}

fn close(actual: f64, expected: f64) -> bool {
    (actual - expected).abs() < 1e-6
}

#[test]
fn placement_follows_the_office_rotation_and_flip_rules() {
    // A flipped shape filling its anchor keeps its box and flips.
    let flipped = placement(Vec::new(), None, 0, (true, false)).resolve(200.0, 100.0);
    assert!(close(flipped.width, 200.0) && flipped.flip_h && !flipped.flip_v);
    // 90 degrees: the stored anchor holds the rotated bounds (swap about the
    // centre); one flip negates the angle.
    let swapped = placement(Vec::new(), None, 90 * 65_536, (false, true)).resolve(200.0, 100.0);
    assert!(close(swapped.x, 50.0) && close(swapped.y, -50.0));
    assert!(close(swapped.width, 100.0) && close(swapped.height, 200.0));
    assert!(close(swapped.rotation_degrees, -90.0));
    // -45 degrees (315) is outside the half-open swap intervals: Excel's XLSX
    // of the sample keeps that freeform's child anchor unswapped.
    let diagonal = placement(Vec::new(), None, -45 * 65_536, (false, false)).resolve(200.0, 100.0);
    assert!(close(diagonal.width, 200.0) && close(diagonal.rotation_degrees, -45.0));
}

#[test]
fn a_shape_without_a_width_or_height_is_the_line_of_its_outline() {
    let resolved = |to: (u16, u16), edit: fn(&mut PreparedLeaf)| {
        let mut sheet = SheetData::default();
        for (kind, data) in [(0x0225, [0, 0, 44, 1].as_slice()), (0x0099, &[0, 10])] {
            sheet
                .geometry
                .read(&Record {
                    kind,
                    offset: 0,
                    data,
                })
                .unwrap();
        }
        let owned = workbook(0x0212, &compressed("a"), 1, &[(0, 0)]);
        let shape = source(&owned, 1, &[]);
        let mut leaf = PreparedLeaf {
            info: project(&owned, &Table::default(), &shape, 0xa00)
                .unwrap()
                .unwrap(),
            placement: placement(Vec::new(), None, 0, (false, false)),
            preset: Some((1, [None; 10])),
            blip: None,
        };
        edit(&mut leaf);
        let corner = |(column, row)| CellCorner {
            column,
            row,
            dx: 0,
            dy: 0,
        };
        let shapes = Shapes {
            sheets: BTreeMap::from([(
                0,
                vec![Prepared {
                    from: corner((1, 1)),
                    to: corner(to),
                    behavior: 2,
                    leaves: vec![leaf],
                }],
            )]),
            images: Default::default(),
        };
        let mut warnings = Vec::new();
        let anchors = shapes.resolve(&[("S".into(), sheet)], 7.0, &mut warnings);
        let boxes: Vec<_> = anchors
            .values()
            .flatten()
            .map(|a| {
                let leaf = &a.shapes[0];
                assert!(leaf.text.is_none());
                let (cx, cy) = (a.native_ext_cx as f64, a.native_ext_cy as f64);
                // The leaf in EMU from the anchor's corner, and its turn.
                let (x, y) = (leaf.x * cx, leaf.y * cy);
                let size = [x, y, leaf.w * cx, leaf.h * cy].map(f64::round);
                (size, leaf.rot, leaf.flip_h)
            })
            .collect();
        (boxes, warnings.is_empty())
    };
    // Two columns are WIDTH wide, two rows HEIGHT high.
    const WIDTH: f64 = 2.0 * 666_750.0;
    const HEIGHT: f64 = 2.0 * 190_500.0;
    let line = |rect: [f64; 4], rot| (vec![(rect, rot, false)], true);
    let upright = line([0.0, 0.0, 0.0, HEIGHT], 0.0);
    let level = line([0.0, 0.0, WIDTH, 0.0], 0.0);
    assert!(resolved((1, 3), |leaf| assert!(leaf.info.text.is_some())).1);
    assert_eq!(resolved((1, 3), |_| ()), upright);
    assert_eq!(resolved((3, 1), |_| ()), level);
    assert_eq!(resolved((1, 1), |_| ()), (vec![], true));
    // A turned line still covers its anchor, as in Excel's PDF: its own box
    // lies across the anchor, about the same centre.
    let quarter: fn(&mut PreparedLeaf) = |leaf| leaf.placement.rotation = 90 * 65_536;
    let middle = |length: f64| (length / 2.0).round();
    assert_eq!(
        resolved((1, 3), quarter),
        line([-middle(HEIGHT), middle(HEIGHT), HEIGHT, 0.0], 90.0)
    );
    assert_eq!(
        resolved((3, 1), quarter),
        line([middle(WIDTH), -middle(WIDTH), 0.0, WIDTH], 90.0)
    );
    // The second half of a group without a height, and of a turned one.
    fn grouped(leaf: &mut PreparedLeaf, rect: [i32; 4], rotation: i32, member: [i32; 4]) {
        leaf.placement.groups = vec![GroupFrame {
            anchor: None,
            rect,
            rotation,
            flip_h: false,
            flip_v: false,
        }];
        leaf.placement.anchor = Some(member);
    }
    assert_eq!(
        resolved((3, 1), |leaf| grouped(
            leaf,
            [0, 0, 20, 0],
            0,
            [10, 0, 20, 0]
        )),
        line([middle(WIDTH), 0.0, middle(WIDTH), 0.0], 0.0)
    );
    let (boxes, accepted) = resolved((3, 1), |leaf| {
        grouped(leaf, [0, 0, 0, 20], 90 * 65_536, [0, 10, 0, 20])
    });
    // The lower half is on the left once it is turned.
    assert!(accepted);
    assert_eq!(boxes[0].0[2..], [0.0, middle(WIDTH)]);
    assert_eq!(boxes[0].0[0], (WIDTH / 4.0).round());
    assert_eq!(boxes[0].1, 90.0);
    // An adjusted outline collapses to the same line.
    assert_eq!(
        resolved((1, 3), |leaf| leaf.preset = Some((13, [Some(1); 10]))),
        upright
    );
    // The end before the start is not a box.
    assert!(!resolved((0, 3), |_| ()).1);
}

#[test]
fn placement_composes_group_frames_in_true_proportions() {
    let frame = |anchor, rect, rotation| GroupFrame {
        anchor,
        rect,
        rotation,
        flip_h: false,
        flip_v: false,
    };
    // A member in the right half of a 180-degree rotated group lands in the
    // left half, turned 180 degrees.
    let groups = vec![frame(None, [0, 0, 200, 100], 180 * 65_536)];
    let rect = placement(groups, Some([100, 0, 200, 100]), 0, (false, false)).resolve(400.0, 100.0);
    assert!(close(rect.x, 0.0) && close(rect.width, 200.0));
    assert!(close(rect.rotation_degrees, 180.0));
    // A nested group scales its own coordinates into its child anchor.
    let groups = vec![
        frame(None, [0, 0, 100, 100], 0),
        frame(Some([50, 0, 100, 50]), [0, 0, 10, 10], 0),
    ];
    let rect = placement(groups, Some([0, 0, 5, 10]), 0, (false, false)).resolve(100.0, 100.0);
    assert!(close(rect.x, 50.0) && close(rect.width, 25.0) && close(rect.height, 50.0));
}

#[test]
fn freeform_polygons_become_custom_geometry() {
    // A closed triangle in a 100x50 path space (MS-ODRAW 2.3.6.7/9 arrays).
    let vertices = [
        vec![3, 0, 3, 0, 8, 0],
        [0i32, 0, 100, 0, 50, 50]
            .iter()
            .flat_map(|v| v.to_le_bytes())
            .collect(),
    ]
    .concat();
    let segments = [
        vec![4, 0, 4, 0, 2, 0],
        [0x4000u16, 0x0002, 0x6001, 0x8000]
            .iter()
            .flat_map(|v| v.to_le_bytes())
            .collect::<Vec<u8>>(),
    ]
    .concat();
    let owned = workbook(0x0212, &compressed("x"), 1, &[(0, 0)]);
    let mut shape = source(
        &owned,
        0,
        &[
            (0x0142, 100),
            (0x0143, 50),
            (0xc145, vertices.len() as u32),
            (0xc146, segments.len() as u32),
            (0x0181, 0xff),
            (0x01c0, 0),
            (0x01ff, 0x0008_0008),
        ],
    );
    shape.text = None;
    shape.complex = vec![(0x145, vertices), (0x146, segments)];
    let info = project(&owned, &excel_defaults(), &shape, 0xa00)
        .unwrap()
        .unwrap();
    let xlsx_model::ShapeGeom::Custom { paths } = &info.geom else {
        panic!("custom geometry expected");
    };
    assert_eq!(paths.len(), 1);
    assert_eq!((paths[0].w, paths[0].h), (100.0, 50.0));
    assert!(matches!(
        paths[0].commands.last(),
        Some(xlsx_model::PathCmd::Close)
    ));
    assert_eq!(paths[0].commands.len(), 4);
}

#[test]
fn libreoffice_freeforms_are_measured_in_emu_and_keep_their_text() {
    let array = |size: u8, words: &[i32]| {
        let count = (words.len() * 4 / usize::from(size)) as u8;
        let mut bytes = vec![count, 0, count, 0, size, 0];
        bytes.extend(words.iter().flat_map(|v| v.to_le_bytes()));
        bytes
    };
    let guide = i32::MIN;
    let owned = workbook(0x0212, &compressed("x"), 1, &[(0, 0)]);
    let shape = |kind: u16, points: &[i32], inscribe: &[i32]| {
        let mut shape = source(
            &owned,
            kind,
            &[
                (0x0142, 0),
                (0x0143, 0),
                (0x0144, 1),
                (0xc145, 30),
                (0xc157, 22),
                (0x0181, 0xff),
                (0x01c0, 0),
            ],
        );
        shape.complex = vec![(0x145, array(8, points)), (0x157, array(16, inscribe))];
        project(&owned, &excel_defaults(), &shape, 0xa00)
            .unwrap()
            .unwrap()
    };
    let literal = [0, 0, 900, 0, 0, 600];
    let guided = [0, 0, guide, 0, 0, 600];
    let info = shape(4095, &guided, &[0, 0, guide, guide + 1]);
    assert!(matches!(&info.geom, xlsx_model::ShapeGeom::Custom { paths } if paths.is_empty()));
    // Excel hides this text; it is kept on purpose.
    assert!(info.text.is_some());
    let mut info = shape(4095, &literal, &[0, 0, 900, 600]);
    measure_emu_paths(&mut info.geom, 900.0, 1200.0);
    assert!(matches!(&info.geom, xlsx_model::ShapeGeom::Custom { paths }
        if paths.len() == 1 && paths[0].fill.is_none() && (paths[0].w, paths[0].h) == (900.0, 1200.0)));
    assert!(info.text.is_some());
    // A shape with a type keeps its box and its text.
    let info = shape(1, &guided, &[0, 0, guide, guide + 1]);
    assert!(matches!(&info.geom, xlsx_model::ShapeGeom::Preset { name, .. } if name == "rect"));
    assert!(info.text.is_some());
}

#[test]
fn grouped_pictures_reference_their_store_media_with_the_picture_crop() {
    let picture = drawing_anchors::PictureReference {
        store_index: 7,
        crop: [0x4000, 0, 0x8000, 0],
        rotation: 0,
        clipboard_format: 0,
        auto_picture: false,
    };
    let info = picture_leaf(9, &picture);
    assert_eq!(info.z_order, 9);
    let xlsx_model::ShapeGeom::Image {
        image_path,
        src_rect,
        ..
    } = &info.geom
    else {
        panic!("image leaf expected");
    };
    assert_eq!(image_path, "legacy-xls/image/7");
    let crop = src_rect.as_ref().unwrap();
    assert_eq!((crop.t, crop.b, crop.l, crop.r), (0.25, 0.0, 0.5, 0.0));
    assert!(info.fill.is_none() && info.stroke_color.is_none() && info.text.is_none());
}

#[test]
fn open_freeform_paths_are_projected_only_without_a_shape_fill() {
    // An open two-segment line in a 100x50 path space.
    let vertices = [
        vec![3, 0, 3, 0, 8, 0],
        [0i32, 0, 100, 0, 50, 50]
            .iter()
            .flat_map(|v| v.to_le_bytes())
            .collect(),
    ]
    .concat();
    let segments = [
        vec![3, 0, 3, 0, 2, 0],
        [0x4000u16, 0x0002, 0x8000]
            .iter()
            .flat_map(|v| v.to_le_bytes())
            .collect::<Vec<u8>>(),
    ]
    .concat();
    let owned = workbook(0x0212, &compressed("x"), 1, &[(0, 0)]);
    let shape = |fill: u32| {
        let mut shape = source(
            &owned,
            0,
            &[
                (0x0142, 100),
                (0x0143, 50),
                (0xc145, vertices.len() as u32),
                (0xc146, segments.len() as u32),
                (0x0181, 0xff),
                (0x01bf, fill),
                (0x01c0, 0),
                (0x01ff, 0x0008_0008),
            ],
        );
        shape.text = None;
        shape.complex = vec![(0x145, vertices.clone()), (0x146, segments.clone())];
        shape
    };
    // Whether Excel fills an open path of a filled shape is not established.
    assert!(
        project(&owned, &excel_defaults(), &shape(0x0010_0010), 0xa00)
            .unwrap_err()
            .contains("open paths")
    );
    let info = project(&owned, &excel_defaults(), &shape(0x0010_0000), 0xa00)
        .unwrap()
        .unwrap();
    assert!(info.fill.is_none());
    assert!(matches!(&info.geom, xlsx_model::ShapeGeom::Custom { paths } if paths[0].stroke));
}

#[test]
fn txo_rot_is_the_body_direction_excel_draws_whatever_the_flow() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let vert = |flow: Option<u32>, rot: u8| {
        let mut owned = owned.clone();
        owned[TXO].1[2] = rot;
        let mut properties = RECTANGLE.to_vec();
        properties.extend(flow.map(|flow| (0x0088, flow)));
        let shape = source(&owned, 1, &properties);
        project(&owned, &excel_defaults(), &shape, 0xa00)
            .unwrap()
            .and_then(|info| info.text)
            .expect("shape text")
            .vert
    };
    take_best_effort();
    // Excel 16.0 controls: no flow and every MSOTXFL value draw by rot.
    for flow in [
        None,
        Some(0),
        Some(1),
        Some(2),
        Some(3),
        Some(4),
        Some(5),
        Some(6),
    ] {
        for (rot, expected) in [
            (0, "horz"),
            (1, "wordArtVertRtl"),
            (2, "vert270"),
            (3, "vert"),
        ] {
            assert_eq!(vert(flow, rot), expected, "flow {flow:?} rot {rot}");
        }
    }
    assert!(take_best_effort().is_empty());
    assert_eq!(vert(None, 4), "horz");
    assert_eq!(
        take_best_effort(),
        [(BestEffort::IgnoredValue, "XLS TxO orientation outside rot")]
    );
}

/// An alternative DrawingML package as Excel stores it in metroBlob.
fn alternative(body_pr: &str) -> Vec<u8> {
    alternative_in("twoCellAnchor", body_pr)
}

/// `alternative` with the shape under the anchor element `wrapper`.
fn alternative_in(wrapper: &str, body_pr: &str) -> Vec<u8> {
    padded_alternative(wrapper, body_pr, 0)
}

/// `alternative_in`, its shape part padded with `padding` spaces.
fn padded_alternative(wrapper: &str, body_pr: &str, padding: usize) -> Vec<u8> {
    let pad = " ".repeat(padding);
    const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const PR: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    const MS: &str = "http://schemas.microsoft.com/office/2006/relationships";
    super::super::embedded_opc::test_zip(&[
        (
            "[Content_Types].xml",
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>".into(),
        ),
        (
            "_rels/.rels",
            format!(
                "<Relationships xmlns=\"{PR}\"><Relationship Id=\"rId2\" Type=\"{MS}/downRev\" Target=\"drs/downrev.xml\"/>\
                 <Relationship Id=\"rId1\" Type=\"{MS}/shapeXml\" Target=\"drs/shapexml.xml\"/></Relationships>"
            ),
        ),
        (
            "drs/shapexml.xml",
            format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
                 <xdr:anchor xmlns:xdr=\"{XDR}\" xmlns:a=\"{A}\">{pad}<xdr:{wrapper}>\
                 <xdr:from><xdr:col>0</xdr:col><xdr:colOff>254000</xdr:colOff></xdr:from><xdr:sp macro=\"\" textlink=\"\">\
                 <xdr:txBody>{body_pr}<a:p><a:r><a:t>AB &amp; 縦書き</a:t></a:r></a:p></xdr:txBody></xdr:sp>\
                 <xdr:clientData/></xdr:{wrapper}></xdr:anchor>"
            ),
        ),
        ("drs/downrev.xml", format!("<a:downRevStg xmlns:a=\"{A}\"/>")),
    ])
}

#[test]
fn alternative_drawingml_states_the_direction_excel_draws() {
    let owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let project_with = |rot: u8, blob: Vec<u8>| {
        let mut owned = owned.clone();
        owned[TXO].1[2] = rot;
        let mut properties = RECTANGLE.to_vec();
        properties.push((0x0088, 5));
        let mut shape = source(&owned, 1, &properties);
        shape.complex.push((0x3a9, blob));
        project(&owned, &excel_defaults(), &shape, 0xa00)
            .unwrap()
            .and_then(|info| info.text)
            .expect("shape text")
            .vert
    };
    let stating = |vert: &str| alternative(&format!("<a:bodyPr vert=\"{vert}\"/>"));
    take_best_effort();
    // The rot Excel saves for each direction (Excel 16.0 controls).
    for (rot, vert) in [
        (1, "eaVert"),
        (1, "wordArtVertRtl"),
        (1, "wordArtVert"),
        (0, "mongolianVert"),
        (2, "vert270"),
        (3, "vert"),
    ] {
        assert_eq!(project_with(rot, stating(vert)), vert);
    }
    // An omitted vert is the default horz.
    assert_eq!(project_with(0, alternative("<a:bodyPr/>")), "horz");
    // An alternative that disagrees with rot is not drawn (Excel controls:
    // eaVert over rot 3, mongolianVert over rot 2, vert270 over rot 0).
    assert_eq!(project_with(3, stating("eaVert")), "vert");
    assert_eq!(project_with(2, stating("mongolianVert")), "vert270");
    assert_eq!(project_with(0, stating("vert270")), "horz");
    assert_eq!(project_with(3, alternative("<a:bodyPr/>")), "vert");
    // An alternative without a text body states nothing, nor does a shape
    // under an element other than the three spreadsheet anchors.
    assert_eq!(project_with(2, alternative("")), "vert270");
    let grouped = alternative_in("grpSp", "<a:bodyPr vert=\"eaVert\"/>");
    assert_eq!(project_with(1, grouped), "wordArtVertRtl");
    assert!(take_best_effort().is_empty());
    // An orientation outside rot agrees with no direction, rot 0's included.
    assert_eq!(project_with(9, stating("mongolianVert")), "horz");
    assert_eq!(
        take_best_effort(),
        [(BestEffort::IgnoredValue, "XLS TxO orientation outside rot")]
    );
    // A value outside ST_TextVerticalType states nothing.
    assert_eq!(project_with(3, stating("diagonal")), "vert");
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::IgnoredValue,
            "XLS shape XML text direction outside ST_TextVerticalType"
        )]
    );
    // An unreadable alternative keeps the binary direction.
    assert_eq!(project_with(2, b"not a package".to_vec()), "vert270");
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::Approximated,
            "unreadable XLS shape XML alternative"
        )]
    );
    // So does one with an encrypted entry, even one it does not read: the
    // optional alternative does not classify the workbook.
    let mut encrypted = stating("eaVert");
    for (signature, flag, length, header) in
        [(b"PK\x03\x04", 6, 26, 30), (b"PK\x01\x02", 8, 28, 46)]
    {
        let name = b"drs/downrev.xml";
        let at = encrypted
            .windows(4)
            .enumerate()
            .position(|(at, sig)| {
                sig == signature
                    && encrypted.get(at + header..at + header + name.len()) == Some(&name[..])
                    && encrypted.get(at + length..at + length + 2)
                        == Some(&(name.len() as u16).to_le_bytes()[..])
            })
            .unwrap();
        encrypted[at + flag] |= 1;
    }
    assert_eq!(project_with(1, encrypted), "wordArtVertRtl");
    assert_eq!(
        take_best_effort(),
        [(
            BestEffort::Approximated,
            "unreadable XLS shape XML alternative"
        )]
    );
}

#[test]
fn alternatives_share_one_workbook_budget() {
    let mut owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    owned[TXO].1[2] = 1;
    let mut shape = source(&owned, 1, &RECTANGLE);
    shape
        .complex
        .push((0x3a9, alternative("<a:bodyPr vert=\"eaVert\"/>")));
    let records = records(&owned);
    let styles = styles::Styles::parse(&records).unwrap();
    let vert = |work: &mut usize| {
        let mut budget = usize::MAX;
        leaf(0xa00)
            .project(
                &records,
                &styles,
                &excel_defaults(),
                &shape,
                &mut budget,
                work,
            )
            .unwrap()
            .unwrap()
            .info
            .text
            .unwrap()
            .vert
    };
    take_best_effort();
    let mut work = MAX_ALTERNATIVE_WORK;
    assert_eq!(vert(&mut work), "eaVert");
    let spent = MAX_ALTERNATIVE_WORK - work;
    assert!(spent > 0);
    // What is left after one read pays for one more, and no further: the
    // shape then keeps its binary direction, silently.
    let mut work = spent + spent / 2;
    assert_eq!(vert(&mut work), "eaVert");
    assert_eq!(vert(&mut work), "wordArtVertRtl");
    assert_eq!(vert(&mut work), "wordArtVertRtl");
    assert!(take_best_effort().is_empty());
}

#[test]
fn a_package_over_its_own_limit_leaves_the_workbook_allowance() {
    let mut owned = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    owned[TXO].1[2] = 1;
    let records = records(&owned);
    let styles = styles::Styles::parse(&records).unwrap();
    let vert = |blob: Vec<u8>, work: &mut usize| {
        let mut shape = source(&owned, 1, &RECTANGLE);
        shape.complex.push((0x3a9, blob));
        let mut budget = usize::MAX;
        leaf(0xa00)
            .project(
                &records,
                &styles,
                &excel_defaults(),
                &shape,
                &mut budget,
                work,
            )
            .unwrap()
            .unwrap()
            .info
            .text
            .unwrap()
            .vert
    };
    // An unused entry larger than a part may be: that package only is
    // skipped, before it costs any work.
    let oversized = super::super::embedded_opc::test_zip(&[
        ("[Content_Types].xml", "<Types/>".into()),
        ("big.bin", "a".repeat(300 * 1024)),
    ]);
    take_best_effort();
    let mut work = MAX_ALTERNATIVE_WORK;
    assert_eq!(vert(oversized, &mut work), "wordArtVertRtl");
    assert_eq!(work, MAX_ALTERNATIVE_WORK);
    assert_eq!(
        vert(alternative("<a:bodyPr vert=\"eaVert\"/>"), &mut work),
        "eaVert"
    );
    assert!(take_best_effort().is_empty());
}

/// Every body Excel 16.0 saved in the alignment control (5 directions,
/// anchors t, ctr and b, paragraph alignments l, ctr, r, just and dist) with
/// the TxO rot and alignments it wrote, read back to the same body.
#[test]
fn every_measured_excel_alignment_reads_back() {
    const ANCHORS: [&str; 3] = ["t", "ctr", "b"];
    const ALIGNS: [&str; 5] = ["l", "ctr", "r", "just", "dist"];
    // (direction, rot, the saved value of each anchor, of each alignment,
    // whether the anchor is on the horizontal alignment).
    type Saved = (&'static str, u8, [u16; 3], [u16; 5], bool);
    let measured: [Saved; 5] = [
        ("vert270", 2, [1, 2, 3], [3, 2, 1, 4, 7], true),
        ("vert", 3, [3, 2, 1], [1, 2, 3, 4, 7], true),
        ("mongolianVert", 0, [1, 2, 3], [1, 2, 3, 4, 7], false),
        ("wordArtVertRtl", 1, [3, 2, 1], [1, 2, 3, 4, 7], true),
        ("eaVert", 1, [3, 2, 1], [1, 2, 3, 4, 7], true),
    ];
    for (vert, rot, anchors, aligns, anchor_on_horizontal) in measured {
        for (anchor, saved_anchor) in ANCHORS.iter().zip(anchors) {
            for (align, saved_align) in ALIGNS.iter().zip(aligns) {
                let (horizontal, vertical) = if anchor_on_horizontal {
                    (saved_anchor, saved_align)
                } else {
                    (saved_align, saved_anchor)
                };
                let mut owned = workbook(
                    (horizontal << 1) | (vertical << 4),
                    &compressed("2018"),
                    4,
                    &[(0, 0)],
                );
                owned[TXO].1[2] = rot;
                let properties: Vec<_> = RECTANGLE
                    .iter()
                    .copied()
                    .filter(|(id, _)| *id != 0x0087)
                    .collect();
                let mut shape = source(&owned, 1, &properties);
                shape
                    .complex
                    .push((0x3a9, alternative(&format!("<a:bodyPr vert=\"{vert}\"/>"))));
                let text = project(&owned, &excel_defaults(), &shape, 0xa00)
                    .unwrap()
                    .and_then(|info| info.text)
                    .expect("shape text");
                assert_eq!(
                    (
                        text.vert.as_str(),
                        text.anchor.as_str(),
                        text.paragraphs[0].align.as_str()
                    ),
                    (vert, *anchor, *align),
                    "{vert} {anchor} {align}"
                );
            }
        }
    }
}

#[test]
fn page_alignment_becomes_the_vertical_body_anchor_and_paragraph_alignment() {
    // TxO grbit: horizontal alignment in bits 1-3, vertical in bits 4-6.
    let grbit = |horizontal: u16, vertical: u16| (horizontal << 1) | (vertical << 4);
    let place = |rot: u8, horizontal: u16, vertical: u16, stated: Option<&str>| {
        let mut owned = workbook(
            grbit(horizontal, vertical),
            &compressed("2018"),
            4,
            &[(0, 0)],
        );
        owned[TXO].1[2] = rot;
        // Without anchorText, which Excel writes for none of these.
        let properties: Vec<_> = RECTANGLE
            .iter()
            .copied()
            .filter(|(id, _)| *id != 0x0087)
            .collect();
        let mut shape = source(&owned, 1, &properties);
        if let Some(vert) = stated {
            shape
                .complex
                .push((0x3a9, alternative(&format!("<a:bodyPr vert=\"{vert}\"/>"))));
        }
        project(&owned, &excel_defaults(), &shape, 0xa00).map(|info| {
            let text = info.and_then(|info| info.text).expect("shape text");
            (text.vert, text.anchor, text.paragraphs[0].align.clone())
        })
    };
    let at = |vert: &str, anchor: &str, align: &str| {
        Ok((vert.to_owned(), anchor.to_owned(), align.to_owned()))
    };
    // Horizontal left 1, centre 2, right 3, justify 4, distributed 7;
    // vertical top 1, middle 2, bottom 3, justify 4, distributed 7.
    // Excel's own saves (75 Excel 16.0 controls): vert270 anchor t, algn l =
    // left, bottom; vert, eaVert and wordArtVertRtl anchor t, algn l =
    // right, top; wordArtVert anchor t, algn l = left, top; a mongolianVert
    // body (rot 0) keeps the frame's axes: algn on the horizontal, anchor on
    // the vertical.
    assert_eq!(place(2, 1, 3, None), at("vert270", "t", "l"));
    assert_eq!(place(3, 3, 1, None), at("vert", "t", "l"));
    assert_eq!(place(1, 3, 1, Some("eaVert")), at("eaVert", "t", "l"));
    assert_eq!(
        place(0, 1, 1, Some("mongolianVert")),
        at("mongolianVert", "t", "l")
    );
    assert_eq!(
        place(0, 1, 2, Some("mongolianVert")),
        at("mongolianVert", "ctr", "l")
    );
    assert_eq!(
        place(0, 2, 1, Some("mongolianVert")),
        at("mongolianVert", "t", "ctr")
    );
    assert_eq!(
        place(0, 4, 3, Some("mongolianVert")),
        at("mongolianVert", "b", "just")
    );
    assert_eq!(
        place(1, 1, 1, Some("wordArtVert")),
        at("wordArtVert", "t", "l")
    );
    assert_eq!(
        place(1, 3, 3, Some("wordArtVert")),
        at("wordArtVert", "b", "r")
    );
    // The opposite page sides.
    assert_eq!(place(2, 3, 1, None), at("vert270", "b", "r"));
    assert_eq!(place(3, 1, 3, None), at("vert", "b", "r"));
    assert_eq!(place(1, 1, 3, None), at("wordArtVertRtl", "b", "r"));
    assert_eq!(
        place(0, 3, 3, Some("mongolianVert")),
        at("mongolianVert", "b", "r")
    );
    // Centres, and a justified or distributed line axis.
    assert_eq!(place(3, 2, 2, None), at("vert", "ctr", "ctr"));
    assert_eq!(place(3, 3, 4, None), at("vert", "t", "just"));
    assert_eq!(place(2, 1, 7, None), at("vert270", "t", "dist"));
    // Horizontal text keeps the page axes.
    assert_eq!(place(0, 3, 2, None), at("horz", "ctr", "r"));
    // An orientation outside rot is placed as unrotated text.
    assert_eq!(place(9, 3, 3, None), at("horz", "b", "r"));
    // Justified and distributed across the lines are the ST_TextAnchoringType
    // anchors just and dist, in either direction.
    assert_eq!(place(3, 4, 1, None), at("vert", "just", "l"));
    assert_eq!(place(2, 7, 1, None), at("vert270", "dist", "r"));
    assert_eq!(place(0, 1, 4, None), at("horz", "just", "l"));
    assert_eq!(
        place(0, 1, 7, Some("mongolianVert")),
        at("mongolianVert", "dist", "l")
    );
}

/// A workbook whose worksheets' drawings hold one text rectangle per
/// alternative, each TxO at rot 1.
fn workbook_with_alternatives(sheets: &[&[Vec<u8>]]) -> Vec<(u16, Vec<u8>)> {
    let text = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let mut data = vec![(0x0809, vec![0, 6, 5, 0]), text[0].clone(), text[1].clone()];
    for _ in sheets {
        data.push((0x0085, vec![0, 0, 0, 0, 0, 0, 1, 0, b'A']));
    }
    data.push((0x000a, vec![]));
    let mut id = 1025;
    for (tab, blobs) in sheets.iter().enumerate() {
        let start = data.iter().map(|(_, d)| d.len() + 4).sum::<usize>() as u32;
        data[3 + tab].1[..4].copy_from_slice(&start.to_le_bytes());
        data.extend(sheet_with_alternatives(blobs, &mut id));
    }
    data
}

fn sheet_with_alternatives(blobs: &[Vec<u8>], id: &mut u32) -> Vec<(u16, Vec<u8>)> {
    fn art(kind: u16, options: u16, data: &[u8]) -> Vec<u8> {
        [
            options.to_le_bytes().as_slice(),
            &kind.to_le_bytes(),
            &(data.len() as u32).to_le_bytes(),
            data,
        ]
        .concat()
    }
    let anchor: Vec<u8> = [3u16, 1, 0, 1, 0, 3, 0, 5, 0]
        .into_iter()
        .flat_map(u16::to_le_bytes)
        .collect();
    let mut shapes = Vec::new();
    let mut cuts = Vec::new();
    let mut at = 16; // Past the f002 and first f004 headers.
    for (i, blob) in blobs.iter().enumerate() {
        let mut fopt = Vec::new();
        for (id, value) in RECTANGLE {
            fopt.extend_from_slice(&id.to_le_bytes());
            fopt.extend_from_slice(&value.to_le_bytes());
        }
        fopt.extend_from_slice(&(0x8000u16 | 0x3a9).to_le_bytes());
        fopt.extend_from_slice(&(blob.len() as u32).to_le_bytes());
        fopt.extend_from_slice(blob);
        let before = [
            art(
                0xf00a,
                (1 << 4) | 2,
                &[(*id + i as u32).to_le_bytes(), 0xa00u32.to_le_bytes()].concat(),
            ),
            art(0xf00b, ((RECTANGLE.len() as u16 + 1) << 4) | 3, &fopt),
            art(0xf010, 0, &anchor),
            art(0xf011, 0, &[]),
        ]
        .concat();
        cuts.push(at + before.len());
        cuts.push(at + before.len() + 8);
        at += before.len() + 8 + 8;
        shapes.push(art(0xf004, 15, &[before, art(0xf00d, 0, &[])].concat()));
    }
    *id += blobs.len() as u32;
    let whole = art(0xf002, 15, &shapes.concat());
    let text = workbook(0x0224, &compressed("2018"), 4, &[(0, 0)]);
    let mut txo = text[TXO].1.clone();
    txo[2] = 1;
    let mut data = vec![(0x0809, vec![0, 6, 0x10, 0])];
    let mut from = 0;
    for (i, pair) in cuts.chunks(2).enumerate() {
        let mut cmo = vec![0; 22];
        cmo[..10].copy_from_slice(&[0x15, 0, 0x12, 0, 2, 0, i as u8 + 1, 0, 0x11, 0]);
        data.push((0xec, whole[from..pair[0]].to_vec()));
        data.push((0x5d, cmo));
        data.push((0xec, whole[pair[0]..pair[1]].to_vec()));
        data.push((0x1b6, txo.clone()));
        data.push(text[3].clone());
        data.push(text[4].clone());
        from = pair[1];
    }
    data.push((0x000a, vec![]));
    data
}

#[test]
fn one_workbook_allowance_spans_every_shape() {
    let directions = |sheets: &[&[Vec<u8>]]| {
        let owned = workbook_with_alternatives(sheets);
        let records = records(&owned);
        let styles = styles::Styles::parse(&records).unwrap();
        let tabs: Vec<usize> = (0..sheets.len()).collect();
        let shapes = Shapes::prepare(&records, &tabs, &styles).unwrap();
        (0..sheets.len())
            .map(|sheet| {
                shapes.sheets[&sheet]
                    .iter()
                    .map(|shape| shape.leaves[0].info.text.as_ref().unwrap().vert.clone())
                    .collect::<Vec<_>>()
            })
            .collect::<Vec<_>>()
    };
    let stated = alternative("<a:bodyPr vert=\"eaVert\"/>");
    assert_eq!(directions(&[std::slice::from_ref(&stated)]), [["eaVert"]]);
    // Shape parts that inflate to 200 KiB each: the first sheet's thirty
    // spend most of the workbook's allowance, the second sheet's first ones
    // the rest; every later shape is still drawn, in its binary direction.
    let heavy = padded_alternative("twoCellAnchor", "<a:bodyPr vert=\"eaVert\"/>", 200 * 1024);
    take_best_effort();
    let first = vec![heavy.clone(); 30];
    let second = vec![heavy; 15];
    let drawn = directions(&[&first, &second]);
    assert_eq!((drawn[0].len(), drawn[1].len()), (30, 15));
    assert!(drawn[0].iter().all(|vert| vert == "eaVert"));
    let read = drawn[1].iter().take_while(|vert| *vert == "eaVert").count();
    assert!((1..15).contains(&read), "{read}");
    assert!(drawn[1][read..].iter().all(|vert| vert == "wordArtVertRtl"));
    assert!(take_best_effort().is_empty());
}
