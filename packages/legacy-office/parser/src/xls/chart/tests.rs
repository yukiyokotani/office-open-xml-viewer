use super::super::Record;
use super::checksum;
use super::project::{project, Palette};
use super::reader::Cached;

fn read(records: &[Record<'_>]) -> Result<super::reader::RawChart, String> {
    super::reader::read(records, &std::cell::Cell::new(usize::MAX))
}

fn record(kind: u16, data: Vec<u8>) -> (u16, Vec<u8>) {
    (kind, data)
}

fn u16s(values: &[u16]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

fn short_text(text: &str) -> Vec<u8> {
    let mut bytes = vec![0, 0, text.len() as u8, 0];
    bytes.extend(text.bytes());
    bytes
}

fn area3d(xti: u16, rows: (u16, u16), column: u16) -> Vec<u8> {
    let mut rgce = vec![0x3b];
    rgce.extend(u16s(&[xti, rows.0, rows.1, column, column]));
    rgce
}

fn brai(id: u8, rgce: Option<Vec<u8>>) -> Vec<u8> {
    let mut bytes = vec![id, if rgce.is_some() { 2 } else { 1 }, 0, 0, 0, 0];
    let rgce = rgce.unwrap_or_default();
    bytes.extend(u16s(&[rgce.len() as u16]));
    bytes.extend(rgce);
    bytes
}

fn line_format(pattern: u16, flags: u16, icv: u16) -> Vec<u8> {
    let mut bytes = vec![0, 0, 0, 0];
    bytes.extend(u16s(&[pattern, 0xffff, flags, icv]));
    bytes
}

fn area_format(flags: u16, icv: u16) -> Vec<u8> {
    let mut bytes = vec![0x11, 0x22, 0x33, 0, 0xff, 0xff, 0xff, 0];
    bytes.extend(u16s(&[1, flags, icv, 0x4d]));
    bytes
}

fn shape_props(context: u16, checksum: u32, xml: &str) -> Vec<u8> {
    let mut bytes = u16s(&[0x08a4, 0, 0, 0, 0, 0, context, 0]);
    bytes.extend(checksum.to_le_bytes());
    bytes.extend((xml.len() as u32).to_le_bytes());
    bytes.extend(xml.bytes());
    bytes
}

/// A one-series horizontal bar chart. `cache` adds a data cache; the series
/// format is a palette-indexed fill with optional ShapePropsStream XML.
fn bar_chart(cache: bool, shape: Option<(u32, &str)>) -> Vec<(u16, Vec<u8>)> {
    let line = line_format(0, 0, 8);
    let area = area_format(0, 10);
    let mut format = vec![
        record(0x1006, u16s(&[0xffff, 0, 0, 0])),
        record(0x1033, vec![]),
        record(0x1007, line),
        record(0x100a, area),
    ];
    if let Some((stored, xml)) = shape {
        format.push(record(0x08a4, shape_props(0, stored, xml)));
    }
    format.push(record(0x1034, vec![]));
    let mut records = vec![
        record(0x0809, u16s(&[0x0600, 0x0020, 0, 0])),
        record(0x1002, vec![0; 16]),
        record(0x1033, vec![]),
        record(0x1003, u16s(&[3, 1, 2, 2, 1, 0])),
        record(0x1033, vec![]),
        record(0x1051, brai(0, None)),
        record(0x100d, short_text("Sales")),
        record(0x1051, brai(1, Some(area3d(0, (1, 2), 1)))),
        record(0x1051, brai(2, Some(area3d(0, (1, 2), 0)))),
    ];
    records.extend(format);
    records.extend([
        record(0x1045, u16s(&[0])),
        record(0x1034, vec![]),
        record(0x1041, vec![0; 18]),
        record(0x1033, vec![]),
        record(0x1014, [vec![0; 16], u16s(&[0, 0])].concat()),
        record(0x1033, vec![]),
        record(0x1017, u16s(&[0, 150, 1])),
        record(0x1034, vec![]),
        record(0x1034, vec![]),
        record(0x1034, vec![]),
    ]);
    if cache {
        let number = |point: u16, value: f64| {
            let mut data = u16s(&[point, 0, 0]);
            data.extend(value.to_le_bytes());
            record(0x0203, data)
        };
        let label = |point: u16, text: &str| {
            let mut data = u16s(&[point, 0, 0, text.len() as u16]);
            data.push(0);
            data.extend(text.bytes());
            record(0x0204, data)
        };
        records.extend([
            record(0x1065, u16s(&[1])),
            number(0, 4.0),
            number(1, 7.5),
            record(0x1065, u16s(&[2])),
            label(0, "North"),
            label(1, "South"),
        ]);
    }
    records.push(record(0x000a, vec![]));
    records
}

fn as_records(owned: &[(u16, Vec<u8>)]) -> Vec<Record<'_>> {
    owned
        .iter()
        .map(|(kind, data)| Record {
            kind: *kind,
            offset: 0,
            data,
        })
        .collect()
}

fn palette_color(icv: u16) -> Option<String> {
    (icv == 10).then(|| "#FF0000".into())
}

fn no_font(_: u16) -> Option<super::super::styles::ChartFont> {
    None
}

fn no_decode(_: &[u8]) -> Option<super::super::styles::ChartFont> {
    None
}

fn palette() -> Palette<'static> {
    Palette {
        date1904: false,
        format_record: &|ifmt| (ifmt == 164).then(|| "0.0\"x\"".into()),
        source_format: &|_| None,
        point_formats: &|_, _| Vec::new(),
        hides: &|_, _, _| false,
        global_font: &no_font,
        decode_font: &no_decode,
        global_font_count: 0,
        icv: &palette_color,
        theme: std::array::from_fn(|index| (index == 4).then(|| "4472C4".into())),
    }
}

/// Axis records are scoped by their AxisParent and Begin/End blocks. The
/// expected tick/label names are the shared renderer's DrawingML contract,
/// independently specified by MS-XLS 2.4.327, not a captured parser model.
#[test]
fn primary_axis_ticks_and_label_positions_survive_biff_projection() {
    let mut owned = bar_chart(true, None);
    let at = owned.iter().position(|r| r.0 == 0x1014).unwrap();
    let axis = |kind, major, minor, labels| {
        let mut tick = vec![0; 30];
        tick[..3].copy_from_slice(&[major, minor, labels]);
        vec![
            record(0x101d, [u16s(&[kind]), vec![0; 16]].concat()),
            record(0x1033, vec![]),
            record(0x101e, tick),
            record(0x1034, vec![]),
        ]
    };
    owned.splice(at..at, [axis(0, 0, 1, 2), axis(1, 3, 2, 0)].concat());
    let chart_end = owned.iter().position(|r| r.0 == 0x1065).unwrap() - 1;
    let mut secondary = vec![
        record(0x1041, [u16s(&[1]), vec![0; 16]].concat()),
        record(0x1033, vec![]),
    ];
    secondary.extend(axis(1, 1, 3, 1));
    secondary.push(record(0x1034, vec![]));
    owned.splice(chart_end..chart_end, secondary);
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &palette(), &|_| None).unwrap();
    assert_eq!(model.cat_axis_major_tick_mark, "none");
    assert_eq!(model.cat_axis_minor_tick_mark.as_deref(), Some("in"));
    assert_eq!(model.cat_axis_tick_label_pos.as_deref(), Some("high"));
    assert_eq!(model.val_axis_major_tick_mark, "cross");
    assert_eq!(model.val_axis_minor_tick_mark.as_deref(), Some("out"));
    assert_eq!(model.val_axis_tick_label_pos.as_deref(), Some("none"));
}

#[test]
fn malformed_axis_tick_enumerations_fail_closed() {
    let mut owned = bar_chart(true, None);
    let at = owned.iter().position(|r| r.0 == 0x1014).unwrap();
    let mut tick = vec![0; 30];
    tick[..3].copy_from_slice(&[4, 0, 3]);
    owned.splice(
        at..at,
        [
            record(0x101d, vec![0; 18]),
            record(0x1033, vec![]),
            record(0x101e, tick),
            record(0x1034, vec![]),
        ],
    );
    assert!(read(&as_records(&owned)).is_err());
}

#[test]
fn value_axis_units_and_direction_respect_biff_automatic_flags() {
    let project_range = |flags: u16| {
        let mut owned = bar_chart(true, None);
        let at = owned.iter().position(|r| r.0 == 0x1014).unwrap();
        let mut range: Vec<u8> = [0.0f64, 10.0, 2.0, 0.5, 0.0]
            .into_iter()
            .flat_map(f64::to_le_bytes)
            .collect();
        range.extend(flags.to_le_bytes());
        owned.splice(
            at..at,
            [
                record(0x101d, [u16s(&[1]), vec![0; 16]].concat()),
                record(0x1033, vec![]),
                record(0x101f, range),
                record(0x1034, vec![]),
            ],
        );
        let raw = read(&as_records(&owned)).unwrap();
        project(&raw, &palette(), &|_| None).unwrap()
    };
    let explicit = project_range(0x40);
    assert_eq!(explicit.val_axis_major_unit, Some(2.0));
    assert_eq!(explicit.val_axis_minor_unit, Some(0.5));
    assert_eq!(explicit.val_axis_orientation.as_deref(), Some("maxMin"));
    let automatic = project_range(4 | 8);
    assert_eq!(automatic.val_axis_major_unit, None);
    assert_eq!(automatic.val_axis_minor_unit, None);
    assert_eq!(automatic.val_axis_orientation, None);
    let mixed = project_range(4);
    assert_eq!(mixed.val_axis_major_unit, None);
    assert_eq!(mixed.val_axis_minor_unit, Some(0.5));
}

#[test]
fn percent_value_axis_uses_canonical_ratio_units_for_all_percent_families() {
    // BIFF Bar/Line/Area f100 uses percentage-point axis values. The canonical
    // OOXML model is fractional: a 50-point interval is 0.5 (50%). Exercise
    // production reading/projection and retain the ordinary-axis boundary.
    for (kind, data, expected_type, percent) in [
        (0x1017, u16s(&[0, 150, 6]), "stackedBarPct", true),
        (0x1017, u16s(&[0, 150, 7]), "stackedBarHPct", true),
        (0x1018, u16s(&[3]), "stackedLinePct", true),
        (0x101a, u16s(&[3]), "stackedAreaPct", true),
        (0x1017, u16s(&[0, 150, 2]), "stackedBar", false),
    ] {
        let mut owned = bar_chart(true, None);
        let group = owned.iter_mut().find(|r| r.0 == 0x1017).unwrap();
        *group = record(kind, data);
        let at = owned.iter().position(|r| r.0 == 0x1014).unwrap();
        let mut range: Vec<u8> = [-100.0f64, 100.0, 50.0, 10.0, 0.0]
            .into_iter()
            .flat_map(f64::to_le_bytes)
            .collect();
        range.extend(0u16.to_le_bytes());
        owned.splice(
            at..at,
            [
                record(0x101d, [u16s(&[1]), vec![0; 16]].concat()),
                record(0x1033, vec![]),
                record(0x101f, range),
                record(0x1034, vec![]),
            ],
        );
        let model = project(&read(&as_records(&owned)).unwrap(), &palette(), &|_| None).unwrap();
        assert_eq!(model.chart_type, expected_type);
        let factor = if percent { 0.01 } else { 1.0 };
        assert_eq!(model.val_min, Some(-100.0 * factor), "{expected_type}");
        assert_eq!(model.val_max, Some(100.0 * factor), "{expected_type}");
        assert_eq!(
            model.val_axis_major_unit,
            Some(50.0 * factor),
            "{expected_type}"
        );
        assert_eq!(
            model.val_axis_minor_unit,
            Some(10.0 * factor),
            "{expected_type}"
        );
    }
}

#[test]
fn explicit_axis_units_reject_invalid_xnum_and_interval_domains() {
    let read_units = |major: f64, minor: f64, flags: u16| {
        let mut owned = bar_chart(true, None);
        let at = owned.iter().position(|r| r.0 == 0x1014).unwrap();
        let mut range: Vec<u8> = [0.0f64, 10.0, major, minor, 0.0]
            .into_iter()
            .flat_map(f64::to_le_bytes)
            .collect();
        range.extend(flags.to_le_bytes());
        owned.splice(
            at..at,
            [
                record(0x101d, [u16s(&[1]), vec![0; 16]].concat()),
                record(0x1033, vec![]),
                record(0x101f, range),
                record(0x1034, vec![]),
            ],
        );
        read(&as_records(&owned))
    };
    for (major, minor) in [
        (2.0, -0.5),
        (0.5, 2.0),
        (f64::NAN, 0.5),
        (2.0, f64::INFINITY),
        (2.0, -0.0),
        (2.0, f64::from_bits(1)),
    ] {
        assert!(read_units(major, minor, 0).is_err(), "{major:?}, {minor:?}");
    }
    assert!(read_units(0.0, 0.0, 0).is_ok());
    assert!(read_units(f64::NAN, -0.5, 4 | 8).is_ok());
    assert!(read_units(f64::NAN, 0.5, 4).is_ok());
}

#[test]
fn chart_cache_drives_the_series_and_palette_formats_color_it() {
    let owned = bar_chart(true, None);
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &palette(), &|_| panic!("the cache is authoritative")).unwrap();
    assert_eq!(model.chart_type, "clusteredBarH");
    assert_eq!(model.categories, ["North", "South"]);
    let series = &model.series[0];
    assert_eq!(series.name, "Sales");
    assert_eq!(series.values, [Some(4.0), Some(7.5)]);
    assert_eq!(series.series_type.as_deref(), Some("bar"));
    // AreaFormat rgbFore (112233) is ignored by Excel; icvFore selects the color.
    assert_eq!(series.color.as_deref(), Some("FF0000"));
}

#[test]
fn empty_cache_reads_the_referenced_worksheet_cells() {
    let owned = bar_chart(false, None);
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &palette(), &|rgce| {
        Some(match rgce[7] {
            1 => vec![Some(Cached::Number(3.0)), None],
            _ => vec![Some(Cached::Text("A".into())), Some(Cached::Number(2.0))],
        })
    })
    .unwrap();
    assert_eq!(model.series[0].values, [Some(3.0), None]);
    assert_eq!(model.categories, ["A", "2"]);
}

#[test]
fn shape_xml_is_used_only_when_its_checksum_matches_the_biff_formats() {
    let xml = r#"<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:spPr>"#;
    let mut data = checksum::line_properties(&line_format(0, 0, 8))
        .unwrap()
        .to_vec();
    let area = area_format(0, 10);
    data.extend(checksum::interior_properties(&area, &area).unwrap());
    let valid = checksum::crc(&data);
    let deep = xml.replace(
        "</a:spPr>",
        &format!("{}{}</a:spPr>", "<a:x>".repeat(300), "</a:x>".repeat(300)),
    );
    // A verified empty stream is an empty spPr: automatic formatting, which
    // takes the theme accent instead of the explicit BIFF palette color.
    for (stored, xml, expected) in [
        (valid, xml, "4472C4"),
        (valid ^ 1, xml, "FF0000"),
        (valid, "", "4472C4"),
        // XML nested past the depth limit is not read.
        (valid, &deep, "FF0000"),
    ] {
        let owned = bar_chart(true, Some((stored, xml)));
        let raw = read(&as_records(&owned)).unwrap();
        let model = project(&raw, &palette(), &|_| None).unwrap();
        assert_eq!(model.series[0].color.as_deref(), Some(expected));
    }
}

#[test]
fn an_automatic_series_color_follows_the_number_in_its_data_format() {
    let mut data = checksum::line_properties(&line_format(0, 0, 8))
        .unwrap()
        .to_vec();
    let area = area_format(0, 10);
    data.extend(checksum::interior_properties(&area, &area).unwrap());
    let mut owned = bar_chart(true, Some((checksum::crc(&data), "")));
    let at = owned.iter().position(|r| r.0 == 0x1006).unwrap();
    // The first series of the file has the color of the second one (iss 1).
    owned[at] = record(0x1006, u16s(&[0xffff, 0, 1, 0]));
    let raw = read(&as_records(&owned)).unwrap();
    let palette = Palette {
        theme: std::array::from_fn(|index| Some(format!("00000{}", index % 10))),
        ..palette()
    };
    let model = project(&raw, &palette, &|_| None).unwrap();
    assert_eq!(model.series[0].color.as_deref(), Some("000005"));
}

#[test]
fn automatic_series_colors_vary_by_the_number_of_series() {
    let mut data = checksum::line_properties(&line_format(0, 0, 8))
        .unwrap()
        .to_vec();
    let area = area_format(0, 10);
    data.extend(checksum::interior_properties(&area, &area).unwrap());
    let owned = bar_chart(true, Some((checksum::crc(&data), "")));
    let mut raw = read(&as_records(&owned)).unwrap();
    let series = raw.series[0].clone();
    // An Excel export of 8 series: 24 % darker, then 23 % lighter.
    for (count, first, last) in [(5, "4472C4", None), (7, "3B64AD", Some("8FA2D4"))] {
        raw.series = vec![series.clone(); count];
        for (number, series) in raw.series.iter_mut().enumerate() {
            series.color_index = Some(number as u16);
        }
        let model = project(&raw, &palette(), &|_| None).unwrap();
        assert_eq!(model.series[0].color.as_deref(), Some(first));
        assert_eq!(model.series[count - 1].color.as_deref(), last);
    }
    // The stored number counts, not the number of series.
    raw.series = vec![series.clone()];
    raw.series[0].color_index = Some(6);
    let model = project(&raw, &palette(), &|_| None).unwrap();
    assert_eq!(model.series[0].color.as_deref(), Some("8FA2D4"));
    // Varied points belong to the only series of a group.
    raw.groups[0].varied_colors = true;
    for (count, varied) in [(1, Some(true)), (2, None)] {
        raw.series = vec![series.clone(); count];
        let model = project(&raw, &palette(), &|_| None).unwrap();
        assert_eq!(model.vary_colors, varied);
        assert_eq!(
            model.series[0].data_point_colors.is_some(),
            varied.is_some()
        );
        assert_eq!(model.series[0].color.is_none(), varied.is_some());
    }
}

#[test]
fn a_maximal_shape_xml_length_leaves_the_biff_formats() {
    let mut data = checksum::line_properties(&line_format(0, 0, 8))
        .unwrap()
        .to_vec();
    let area = area_format(0, 10);
    data.extend(checksum::interior_properties(&area, &area).unwrap());
    // With its stated length the verified empty stream would win (4472C4).
    let mut owned = bar_chart(true, Some((checksum::crc(&data), "")));
    let shape = owned
        .iter_mut()
        .find(|(kind, _)| *kind == 0x08a4)
        .expect("ShapePropsStream");
    shape.1[20..24].copy_from_slice(&u32::MAX.to_le_bytes());
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &palette(), &|_| None).unwrap();
    assert_eq!(model.series[0].color.as_deref(), Some("FF0000"));
}

#[test]
fn a_chart_without_series_records_is_an_authored_empty_chart() {
    let owned = vec![
        record(0x0809, u16s(&[0x0600, 0x0020, 0, 0])),
        record(0x1002, vec![0; 16]),
        record(0x1033, vec![]),
        record(0x1041, vec![0; 18]),
        record(0x1033, vec![]),
        record(0x1014, [vec![0; 16], u16s(&[0, 0])].concat()),
        record(0x1033, vec![]),
        record(0x1017, u16s(&[0, 150, 1])),
        record(0x1034, vec![]),
        record(0x1034, vec![]),
        record(0x1034, vec![]),
        record(0x000a, vec![]),
    ];
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &palette(), &|_| None).unwrap();
    assert!(model.authored_without_series);
    assert!(model.series.is_empty());
    let budget = std::cell::Cell::new(1usize);
    assert!(
        super::project::project_bounded(&raw, &palette(), &|_| Ok(None), &budget)
            .unwrap_err()
            .contains("chart model retention budget")
    );
    // A chart with a Series record is never marked authored-empty.
    let with_series = read(&as_records(&bar_chart(true, None))).unwrap();
    assert!(
        !project(&with_series, &palette(), &|_| None)
            .unwrap()
            .authored_without_series
    );
}

#[test]
fn an_automatic_chart_area_takes_the_biff_outline_excel_writes_for_it() {
    let line = line_format(0, 0, 10);
    let area = area_format(0, 10);
    let mut data = checksum::line_properties(&line).unwrap().to_vec();
    data.extend(checksum::interior_properties(&area, &area).unwrap());
    let valid = checksum::crc(&data);
    let chart = |xml: &str| {
        let mut owned = bar_chart(true, None);
        let at = owned.iter().position(|(kind, _)| *kind == 0x1002).unwrap() + 2;
        owned.splice(
            at..at,
            [
                record(0x1032, u16s(&[0, 2])),
                record(0x1033, vec![]),
                record(0x1007, line.clone()),
                record(0x100a, area.clone()),
                record(0x08a4, shape_props(0, valid, xml)),
                record(0x1034, vec![]),
            ],
        );
        let raw = read(&as_records(&owned)).unwrap();
        project(&raw, &palette(), &|_| None).unwrap()
    };
    // Empty stream: the BIFF outline and fill.
    let empty = chart("");
    assert_eq!(empty.chart_border_color.as_deref(), Some("FF0000"));
    assert_eq!(empty.chart_bg.as_deref(), Some("FF0000"));
    // A stream with DrawingML still supersedes the BIFF records.
    let xml = r#"<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ln><a:noFill/></a:ln></a:spPr>"#;
    let styled = chart(xml);
    assert_eq!(styled.chart_border_color, None);
    assert_eq!(styled.chart_border_hidden, Some(true));
}

#[test]
fn referenced_shared_text_is_charged_before_every_copy() {
    let budget = std::cell::Cell::new(std::mem::size_of::<Cached>() + 4);
    let cells = super::Cells {
        sheets_by_xti: Vec::new(),
        sheets: &[],
        shared: &[],
        budget: &budget,
        budget_exceeded: std::cell::Cell::new(false),
    };
    assert!(cells.copy_text("same").is_some());
    assert!(cells.copy_text("same").is_none());
    assert!(cells.budget_exceeded.get());
}

#[test]
fn chart_context_propagates_invalid_theme_instead_of_default_colors() {
    let styles = super::super::styles::Styles::parse(&[]).unwrap();
    let records = [Record {
        kind: 0x0896,
        offset: 0,
        data: &[0; 16],
    }];
    let budget = std::cell::Cell::new(1024);
    assert!(super::with_context(&records, &[], &styles, &[], &[], &budget, |_, _| ()).is_err());
}

#[test]
fn numeric_chart_expansion_stops_at_aggregate_typed_slot_admission() {
    let owned = bar_chart(false, None);
    let raw = read(&as_records(&owned)).unwrap();
    let calls = std::cell::Cell::new(0);
    let references = |_: &[u8]| {
        calls.set(calls.get() + 1);
        Ok(Some(vec![Some(Cached::Number(0.0)); 100]))
    };
    let budget = std::cell::Cell::new(1);
    assert!(
        super::project::project_bounded(&raw, &palette(), &references, &budget)
            .unwrap_err()
            .contains("budget")
    );
    assert_eq!(calls.get(), 1); // no category/bubble expansion after failure
}

/// Pie (MS-XLS 2.4.198): anStart and pcDonut. A 3-D pie turns with its Chart3d.
#[test]
fn a_pie_starts_and_opens_as_its_record_states() {
    let model = |data: [u16; 3], view: bool| {
        let mut owned = bar_chart(true, None);
        let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
        owned[at] = record(0x1019, u16s(&data));
        if view {
            let view = u16s(&[20, 15, 30, 125, 100, 150, 0]);
            owned.insert(at + 1, record(0x103a, view));
        }
        let model = project_formats(&owned, &|_| None);
        (model.first_slice_angle, model.hole_size)
    };
    assert_eq!(model([300, 0, 2], false), (Some(300), None));
    assert_eq!(model([0, 60, 0], false), (Some(0), Some(60)));
    assert_eq!(model([20, 0, 2], true), (None, None));
}

/// Chart3d is the BIFF view/group contract, not a different canonical family.
/// Exercise the record -> shared-model boundary used by both native XLS hosts.
#[test]
fn chart3d_projects_camera_and_bar_depth_grouping() {
    for (bar_flags, view_flags, expected_grouping, height) in [
        (0, 0x17, "clustered", None),
        (0, 0x10, "standard", Some(125.0)),
        (2, 0x11, "stacked", Some(125.0)),
        (6, 0x11, "percentStacked", Some(125.0)),
    ] {
        let mut owned = bar_chart(true, None);
        let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
        owned[at].1 = u16s(&[0, 150, bar_flags]);
        owned.insert(
            at + 1,
            record(
                0x103a,
                u16s(&[270, (-25i16) as u16, 45, 125, 240, 80, view_flags]),
            ),
        );
        let raw = read(&as_records(&owned)).unwrap();
        let model = project(&raw, &palette(), &|_| None).unwrap();
        let view = model.three_d.expect("Chart3d must reach the renderer");
        assert_eq!(view.rotation_x, Some(-25));
        assert_eq!(view.rotation_y, Some(270));
        assert_eq!(view.perspective, Some(45));
        assert_eq!(view.right_angle_axes, Some(view_flags & 1 == 0));
        assert_eq!(view.depth_percent, Some(240.0));
        assert_eq!(view.gap_depth_percent, Some(80.0));
        assert_eq!(view.height_percent, height);
        assert_eq!(view.height_percent_authored, Some(height.is_some()));
        assert_eq!(view.bar_grouping.as_deref(), Some(expected_grouping));
    }
}

/// Excel writes a c:overlap of -20 as a pcOverlap of 20, and the 100 of stacked
/// bars as -100.
#[test]
fn bars_take_the_gap_and_the_overlap_of_their_record() {
    let model = |overlap: i16, flags: u16| {
        let mut owned = bar_chart(true, None);
        let bars = owned.iter_mut().find(|r| r.0 == 0x1017).unwrap();
        bars.1 = u16s(&[overlap as u16, 40, flags]);
        let model = project_formats(&owned, &|_| None);
        (model.bar_gap_width, model.bar_overlap)
    };
    assert_eq!(model(20, 1), (Some(40), Some(-20)));
    assert_eq!(model(-100, 2), (Some(40), Some(100)));
}

#[test]
fn horizontal_chart3d_bars_take_the_view_chart3d_cannot_hold() {
    // CrtMlFrt with xmltkParent 0x0037, as Excel writes it: right-angle axes
    // off, field of view, both rotations and the automatic height.
    let tokens: [&[u16]; 5] = [
        &[2, 0x50, 1],
        &[4, 0x4d, 60, 0],
        &[4, 0x4f, 200, 0],
        &[4, 0x4e, (-30i16) as u16, 0xffff],
        &[3, 0x65, 0, 0, 0, 0, 0x4073],
    ];
    let view = |parent: u16, tokens: &[&[u16]]| {
        let mut chain = u16s(&[0, parent]);
        tokens.iter().for_each(|token| chain.extend(u16s(token)));
        chain.extend(u16s(&[0, 0]));
        let mut data = u16s(&[0x089e, 0, 0, 0, 0, 0]);
        data.extend((chain.len() as u32).to_le_bytes());
        data.extend(chain);
        let mut owned = bar_chart(true, None);
        let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
        owned[at].1 = u16s(&[0, 150, 1]);
        owned.insert(
            at + 1,
            record(0x103a, u16s(&[20, 15, 30, 305, 100, 150, 0x16])),
        );
        owned.insert(at + 2, record(0x089e, data));
        let raw = read(&as_records(&owned)).unwrap();
        let model = project(&raw, &palette(), &|_| None).unwrap();
        assert_eq!(model.chart_type, "clusteredBarH");
        let view = model.three_d.unwrap();
        assert_eq!(view.height_percent, None);
        (
            view.right_angle_axes.unwrap(),
            view.perspective.unwrap(),
            view.rotation_x.unwrap(),
            view.rotation_y.unwrap(),
        )
    };
    assert_eq!(view(0x37, &tokens[..1]), (false, 30, 15, 20));
    assert_eq!(view(0x37, &tokens), (false, 60, -30, 200));
    assert_eq!(view(0x37, &tokens[4..]), (true, 30, 15, 20));
    // The chain of another chart element.
    assert_eq!(view(0x04, &tokens), (true, 30, 15, 20));
}

/// Excel outlines the columns that AreaFormat.fInvertNeg fills with white, but
/// keeps the line of a series that has one.
#[test]
fn inverted_columns_of_an_automatic_line_have_a_black_outline() {
    let model = |automatic: u16| {
        let mut owned = bar_chart(true, None);
        for (kind, data) in owned.iter_mut() {
            match *kind {
                0x1007 => *data = line_format(0, automatic, 10),
                0x100a => *data = area_format(2, 10),
                _ => {}
            }
        }
        let series = project_formats(&owned, &|_| None).series.remove(0);
        assert_eq!(series.invert_if_negative, Some(true));
        (series.inverted_line_color, series.inverted_line_width_emu)
    };
    assert_eq!(model(1), (Some("000000".into()), Some(9525)));
    assert_eq!(model(0), (None, None));
}

#[test]
fn chart3d_bar_shapes_follow_series_format_and_ignore_2d_shapes() {
    for (riser, taper, expected) in [
        (0, 0, "box"),
        (1, 0, "cylinder"),
        (1, 1, "cone"),
        (1, 2, "coneToMax"),
        (0, 1, "pyramid"),
        (0, 2, "pyramidToMax"),
    ] {
        let mut owned = bar_chart(true, None);
        let format_at = owned.iter().position(|r| r.0 == 0x1006).unwrap() + 2;
        owned.insert(format_at, record(0x105f, vec![riser, taper]));
        let raw = read(&as_records(&owned)).unwrap();
        let flat = project(&raw, &palette(), &|_| None).unwrap();
        assert!(flat.three_d.is_none());
        assert!(flat.series[0].three_d_shape.is_none());
        let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
        owned.insert(
            at + 1,
            record(0x103a, u16s(&[20, 15, 30, 100, 100, 150, 0x17])),
        );
        let raw = read(&as_records(&owned)).unwrap();
        let model = project(&raw, &palette(), &|_| None).unwrap();
        assert_eq!(model.series[0].three_d_shape.as_deref(), Some(expected));
    }
}

#[test]
fn malformed_chart3d_is_rejected_instead_of_silently_flattened() {
    let mut owned = bar_chart(true, None);
    let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
    owned.insert(at + 1, record(0x103a, vec![0; 12]));
    assert!(read(&as_records(&owned)).is_err());
}

#[test]
fn chart3d_line_area_pie_and_surface_keep_their_family_and_view() {
    for (record_kind, data, flags, expected_type) in [
        (0x1018, u16s(&[0]), 0x11, "line"),
        (0x101a, u16s(&[0]), 0x11, "area"),
        (0x1019, u16s(&[0, 0, 0]), 0, "pie"),
        (0x103f, u16s(&[0]), 0x11, "surface"),
    ] {
        let mut owned = bar_chart(true, None);
        let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
        owned[at] = record(record_kind, data);
        owned.insert(
            at + 1,
            record(0x103a, u16s(&[20, 15, 30, 125, 100, 150, flags])),
        );
        let raw = read(&as_records(&owned)).unwrap();
        let model = project(&raw, &palette(), &|_| None).unwrap();
        assert_eq!(model.chart_type, expected_type);
        let view = model.three_d.unwrap();
        assert_eq!(view.rotation_x, Some(15));
        if expected_type == "pie" {
            // BIFF pcHeight is pie thickness, not the OOXML hPercent multiplier.
            assert!(view.height_percent.is_none());
        }
        if expected_type == "surface" {
            assert_eq!(model.surface_wireframe, Some(true));
        }
    }
}

/// The series axis of a standard 3-D chart with the given records at its end.
fn chart3d_series_axis(records: &[(u16, Vec<u8>)]) -> ooxml_common::chart::ChartThreeDSeriesAxis {
    let mut owned = bar_chart(true, None);
    let at = owned.iter().position(|r| r.0 == 0x1014).unwrap();
    let mut ticks = vec![0; 30];
    ticks[..3].copy_from_slice(&[1, 0, 2]);
    owned.splice(
        at..at,
        [
            record(0x101d, [u16s(&[2]), vec![0; 16]].concat()),
            record(0x1033, vec![]),
            record(0x1020, u16s(&[0, 2, 3, 4])),
            record(0x101e, ticks),
            record(0x1034, vec![]),
            record(0x1025, vec![0; 32]),
            record(0x1033, vec![]),
            record(0x1027, u16s(&[7, 0, 0])),
            record(0x100d, short_text("Series")),
            record(0x1034, vec![]),
        ],
    );
    let at = owned.iter().position(|r| r.0 == 0x101e).unwrap() + 1;
    owned.splice(at..at, records.iter().cloned());
    let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
    owned[at].1 = u16s(&[0, 150, 0]);
    owned.insert(
        at + 1,
        record(0x103a, u16s(&[20, 15, 30, 125, 100, 150, 0x15])),
    );
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &palette(), &|_| None).unwrap();
    model.three_d.unwrap().series_axis.unwrap()
}

#[test]
fn standard_chart3d_keeps_series_axis_ticks_title_direction_and_skips() {
    let axis = chart3d_series_axis(&[]);
    assert_eq!(axis.major_tick_mark, "in");
    assert_eq!(axis.tick_label_pos.as_deref(), Some("high"));
    assert_eq!(axis.title.as_deref(), Some("Series"));
    assert_eq!(axis.orientation.as_deref(), Some("maxMin"));
    assert_eq!(axis.tick_label_skip, Some(2));
    assert_eq!(axis.tick_mark_skip, Some(3));
}

/// Excel keeps the title of a deleted axis, but no line, ticks or labels.
#[test]
fn a_deleted_series_axis_keeps_its_title_only() {
    let axis = chart3d_series_axis(&axis_line(0, 5, 0, 0x4d));
    assert_eq!(axis.title.as_deref(), Some("Series"));
    assert!(!axis.hidden);
    assert!(axis.line_hidden);
    assert_eq!(axis.major_tick_mark, "none");
    assert_eq!(axis.minor_tick_mark, None);
    assert_eq!(axis.tick_label_pos.as_deref(), Some("none"));
}

#[test]
fn bubble_3d_effect_is_series_scoped_and_ignored_for_other_families() {
    for bubbles in [false, true] {
        let mut owned = bar_chart(true, None);
        let at = owned.iter().position(|r| r.0 == 0x1006).unwrap() + 2;
        owned.insert(at, record(0x105d, u16s(&[2])));
        if bubbles {
            let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
            owned[at] = record(0x101b, u16s(&[100, 1, 1]));
        }
        let raw = read(&as_records(&owned)).unwrap();
        let model = project(&raw, &palette(), &|_| None).unwrap();
        assert_eq!(model.series[0].bubble_3d, bubbles.then_some(true));
        assert!(model.three_d.is_none());
    }
}

#[test]
fn chart3d_group_shape_supplies_only_missing_series_shapes() {
    for override_shape in [None, Some(vec![1, 0])] {
        let mut owned = bar_chart(true, None);
        if let Some(shape) = override_shape.as_ref() {
            let at = owned.iter().position(|r| r.0 == 0x1006).unwrap() + 2;
            owned.insert(at, record(0x105f, shape.clone()));
        }
        let at = owned.iter().position(|r| r.0 == 0x1017).unwrap() + 1;
        owned.splice(
            at..at,
            [
                record(0x103a, u16s(&[20, 15, 30, 100, 100, 150, 0x17])),
                record(0x1006, u16s(&[0xffff, 0, 0, 0])),
                record(0x1033, vec![]),
                record(0x105f, vec![0, 1]),
                record(0x1034, vec![]),
            ],
        );
        let raw = read(&as_records(&owned)).unwrap();
        let model = project(&raw, &palette(), &|_| None).unwrap();
        let view = model.three_d.unwrap();
        assert_eq!(view.shape.as_deref(), Some("pyramid"));
        assert_eq!(
            model.series[0].three_d_shape.as_deref(),
            override_shape.map(|_| "cylinder")
        );
    }
}

#[test]
fn chart_depth_ceiling_is_resource_policy() {
    let mut records = vec![record(0x0809, u16s(&[0x0600, 0x0020]))];
    records.extend((0..33).map(|_| record(0x1033, vec![])));
    assert!(read(&as_records(&records))
        .err()
        .unwrap()
        .starts_with("LEGACY_RESOURCE_LIMIT:"));
}

#[test]
fn chart_cache_index_ceilings_keep_resource_classification() {
    for (point, series) in [(32_000, 0), (0, 255)] {
        let records = vec![
            record(0x0809, u16s(&[0x0600, 0x0020])),
            record(0x1065, u16s(&[1])),
            record(0x0203, u16s(&[point, series])),
        ];
        assert!(read(&as_records(&records))
            .err()
            .unwrap()
            .starts_with("LEGACY_RESOURCE_LIMIT:"));
    }
}

#[test]
fn first_over_limit_reference_without_cache_rejects_the_chart() {
    let mut owned = bar_chart(false, None);
    for (kind, data) in &mut owned {
        if *kind == 0x1051 && data.first() == Some(&1) {
            *data = brai(
                1,
                Some(area3d(0, (0, super::MAX_REFERENCED_CELLS as u16), 0)),
            );
        }
    }
    let sheets = vec![("Sheet".into(), super::super::SheetData::default())];
    let budget = std::cell::Cell::new(usize::MAX);
    let cells = super::Cells {
        sheets_by_xti: vec![Some(0)],
        sheets: &sheets,
        shared: &[],
        budget: &budget,
        budget_exceeded: std::cell::Cell::new(false),
    };
    // The last admissible reference succeeds; the next one must not become
    // unresolved content (empty values or generated category labels).
    assert_eq!(
        cells
            .resolve(&area3d(0, (0, super::MAX_REFERENCED_CELLS as u16 - 1), 0))
            .unwrap()
            .unwrap()
            .len(),
        super::MAX_REFERENCED_CELLS
    );
    let error = super::parse(
        &as_records(&owned),
        &palette(),
        &|rgce| cells.resolve(rgce),
        &budget,
    )
    .unwrap_err();
    assert!(error.starts_with("LEGACY_RESOURCE_LIMIT:"), "{error}");
    assert!(error.contains("XLS chart reference retention budget exceeded"));
    assert!(cells.resolve(&area3d(0, (0, 0), 0)).is_err());
}

#[test]
fn chart_fonts_beyond_512_are_retained_in_authored_order() {
    let mut owned = bar_chart(true, None);
    let font = |size: u16| {
        let mut data = vec![0; 16];
        data[..2].copy_from_slice(&size.to_le_bytes());
        data[6..8].copy_from_slice(&400u16.to_le_bytes());
        data[14] = 1;
        data.push(b'F');
        record(0x0031, data)
    };
    owned.splice(
        1..1,
        (0..513).map(|i| font(if i == 512 { 360 } else { 200 })),
    );
    // MS-XLS FontX addresses the 513th local font for the chart title.
    owned.splice(
        516..516,
        [
            record(0x1025, vec![]),
            record(0x1033, vec![]),
            record(0x1026, u16s(&[513])),
            record(0x1027, u16s(&[1])),
            record(0x1034, vec![]),
        ],
    );
    let styles = super::super::styles::Styles::parse(&[]).unwrap();
    let decode = |bytes: &[u8]| styles.chart_font(bytes);
    let mut colors = palette();
    colors.decode_font = &decode;
    let model = project(&read(&as_records(&owned)).unwrap(), &colors, &|_| None).unwrap();
    assert_eq!(model.title_font_size_hpt, Some(1800)); // 360 twips = 18 pt
    assert_eq!(model.title_font_face.as_deref(), Some("F"));
}

#[test]
fn font_retention_exhaustion_rejects_instead_of_dropping_the_font() {
    let mut owned = bar_chart(true, None);
    owned.splice(1..1, (0..513).map(|_| record(0x0031, vec![0; 20])));
    let budget = std::cell::Cell::new(512 * (20 + std::mem::size_of::<Vec<u8>>()));
    let error = super::reader::read(&as_records(&owned), &budget).unwrap_err();
    assert_eq!(
        error,
        "LEGACY_RESOURCE_LIMIT:XLS chart font retention budget exceeded"
    );
}

/// One OfficeArt record (MS-ODRAW 2.2.1).
fn art(kind: u16, options: u16, data: &[u8]) -> Vec<u8> {
    [
        options.to_le_bytes().to_vec(),
        kind.to_le_bytes().to_vec(),
        (data.len() as u32).to_le_bytes().to_vec(),
        data.to_vec(),
    ]
    .concat()
}

/// A chart sheet whose own chart area is 400 x 200 pt, with `objects` chart
/// objects (Obj ot 5 and their chart substreams) anchored at
/// (1000, 2000)-(3000, 4000) SPRC.
fn chart_sheet_records(objects: usize) -> Vec<(u16, Vec<u8>)> {
    let mut own = bar_chart(true, None);
    let mut area = vec![0u8; 8];
    area.extend((400u32 << 16).to_le_bytes());
    area.extend((200u32 << 16).to_le_bytes());
    own[1].1 = area;
    let mut anchor = vec![0u8, 0];
    for value in [1000i32, 2000, 3000, 4000] {
        anchor.extend(value.to_le_bytes());
    }
    let mut records = vec![own.remove(0)];
    records.extend(chart_objects(objects, &anchor));
    records.extend(own);
    records
}

/// `objects` chart objects (Obj ot 5 and their chart substreams) of one
/// sheet, each with the client anchor data `anchor`.
fn chart_objects(objects: usize, anchor: &[u8]) -> Vec<(u16, Vec<u8>)> {
    let mut records = Vec::new();
    for object in 0..objects {
        let mut shape = art(
            0xf00a,
            0x0c92,
            &[
                u32::to_le_bytes(1025 + object as u32),
                0x0a00u32.to_le_bytes(),
            ]
            .concat(),
        );
        shape.extend(art(0xf010, 0, anchor));
        shape.extend(art(0xf011, 0, &[]));
        let shape = art(0xf004, 0x000f, &shape);
        let drawing = if object == 0 {
            let mut patriarch = art(0xf009, 0x0001, &[0; 16]);
            patriarch.extend(art(
                0xf00a,
                0x0002,
                &[1024u32.to_le_bytes(), 5u32.to_le_bytes()].concat(),
            ));
            let mut group = art(0xf004, 0x000f, &patriarch);
            group.extend(&shape);
            // The containers span every object's shape container.
            let mut group = art(0xf003, 0x000f, &group);
            let extra = shape.len() * (objects - 1);
            let length = u32::from_le_bytes(group[4..8].try_into().unwrap()) + extra as u32;
            group[4..8].copy_from_slice(&length.to_le_bytes());
            let mut root = art(0xf008, 0x0010, &[0; 8]);
            root.extend(group);
            let mut root = art(0xf002, 0x000f, &root);
            let length = u32::from_le_bytes(root[4..8].try_into().unwrap()) + extra as u32;
            root[4..8].copy_from_slice(&length.to_le_bytes());
            root
        } else {
            shape
        };
        records.push(record(0x00ec, drawing));
        let mut object_record = u16s(&[0x15, 0x12, 5, 1 + object as u16, 0x4011]);
        object_record.extend([0u8; 16]);
        records.push(record(0x005d, object_record));
        records.extend(bar_chart(true, None));
    }
    records
}

fn stream(records: &[(u16, Vec<u8>)]) -> Vec<u8> {
    let mut bytes = Vec::new();
    for (kind, data) in records {
        bytes.extend(kind.to_le_bytes());
        bytes.extend((data.len() as u16).to_le_bytes());
        bytes.extend(data);
    }
    bytes
}

/// The substream of a chart sheet with one chart object over its own chart.
pub(in crate::xls) fn chart_sheet_stream() -> Vec<u8> {
    stream(&chart_sheet_records(1))
}

/// The substream of a worksheet with one chart object over B2:C3.
pub(in crate::xls) fn worksheet_chart_stream() -> Vec<u8> {
    let mut records = vec![
        record(0x0809, u16s(&[0x0600, 0x0010, 0, 0])),
        record(0x0225, u16s(&[0, 300])),
        record(0x0055, u16s(&[8])),
    ];
    // MS-XLS 2.5.193 OfficeArtClientAnchorSheet.
    records.extend(chart_objects(1, &u16s(&[0, 1, 0, 1, 0, 3, 0, 3, 0])));
    records.push(record(0x023e, [u16s(&[0x00b6]), vec![0; 16]].concat()));
    records.push(record(0x000a, vec![]));
    stream(&records)
}

/// The substream of a worksheet whose chart reads its dates from A2:A3 (the
/// number and its XF, or no records in that row) and its values from B2:B3
/// (XF 2) through EXTERNSHEET entry 0. As Excel writes a chart with default
/// axes, its axes carry no IFmtRecord. `stored` is the ifmt of both BRAI.
pub(in crate::xls) fn worksheet_date_chart_stream(
    dates: [Option<(f64, u16)>; 2],
    stored: u16,
) -> Vec<u8> {
    let mut records = vec![
        record(0x0809, u16s(&[0x0600, 0x0010, 0, 0])),
        record(0x0225, u16s(&[0, 300])),
        record(0x0055, u16s(&[8])),
    ];
    for (row, date) in [1u16, 2].into_iter().zip(dates) {
        let Some((date, xf)) = date else { continue };
        for (column, value, xf) in [(0u16, date, xf), (1, 0.25, 2)] {
            let mut data = u16s(&[row, column, xf]);
            data.extend(value.to_le_bytes());
            records.push(record(0x0203, data));
        }
    }
    let mut objects = chart_objects(1, &u16s(&[0, 1, 0, 1, 0, 3, 0, 3, 0]));
    // Without its data cache the chart reads the referenced cells.
    objects.retain(|(kind, _)| !matches!(kind, 0x1065 | 0x0203 | 0x0204));
    insert_axes(&mut objects, [None, None]);
    for part in [1, 2] {
        set_part_format(&mut objects, part, false, stored);
    }
    records.extend(objects);
    records.push(record(0x023e, [u16s(&[0x00b6]), vec![0; 16]].concat()));
    records.push(record(0x000a, vec![]));
    stream(&records)
}

/// The chart sheet of `chart_sheet_records(objects)`: its chart area and
/// own chart, then each embedded chart's rectangle and chart, as JSON (a
/// chart model is large, so none is kept on the caller's stack).
#[inline(never)]
fn projected_chart_sheet(
    owned: &[(u16, Vec<u8>)],
) -> Result<Vec<([i64; 4], serde_json::Value)>, String> {
    let styles = super::super::styles::Styles::parse(&[]).unwrap();
    let records: Vec<_> = owned
        .iter()
        .enumerate()
        .map(|(offset, (kind, data))| Record {
            kind: *kind,
            offset,
            data,
        })
        .collect();
    let budget = std::cell::Cell::new(1 << 20);
    let sheet = super::chart_sheet(&records, 0, &[], &styles, &[], &[], &budget)?;
    let mut output = vec![(
        [sheet.x_emu, sheet.y_emu, sheet.width_emu, sheet.height_emu],
        serde_json::to_value(sheet.model.as_ref()).unwrap(),
    )];
    for embedded in &sheet.embedded {
        output.push((
            [
                embedded.x_emu,
                embedded.y_emu,
                embedded.width_emu,
                embedded.height_emu,
            ],
            serde_json::to_value(embedded.model.as_ref()).unwrap(),
        ));
    }
    Ok(output)
}

#[test]
fn chart_objects_of_a_chart_sheet_are_drawn_over_its_chart() {
    let plain = projected_chart_sheet(&chart_sheet_records(0)).unwrap();
    assert_eq!(plain.len(), 1);
    assert_eq!(plain[0].0, [0, 0, 400 * 12_700, 200 * 12_700]);
    assert_eq!(plain[0].1["chartType"], "clusteredBarH");
    for objects in [1, 2] {
        let with = projected_chart_sheet(&chart_sheet_records(objects)).unwrap();
        // The sheet's own chart is the records outside the chart objects.
        assert_eq!(with[0], plain[0]);
        assert_eq!(with.len(), 1 + objects);
        for embedded in &with[1..] {
            // 1/4000 of the 400 x 200 pt chart area.
            assert_eq!(
                embedded.0,
                [100 * 12_700, 100 * 12_700, 200 * 12_700, 100 * 12_700]
            );
            assert_eq!(embedded.1, plain[0].1);
        }
    }
    // The chart substream must follow a chart object's Obj record.
    let mut owned = chart_sheet_records(1);
    let object = owned.iter().position(|(kind, _)| *kind == 0x005d).unwrap();
    owned[object].1[4] = 2;
    assert!(projected_chart_sheet(&owned)
        .expect_err("rejected")
        .contains("invalid BIFF drawing object owner"));
    let mut owned = chart_sheet_records(1);
    owned[object].1.truncate(22);
    assert!(projected_chart_sheet(&owned)
        .expect_err("rejected")
        .contains("invalid BIFF drawing object owner"));
    // A substream no chart object owns is not a chart sheet's structure.
    let mut owned = chart_sheet_records(0);
    owned.splice(1..1, bar_chart(true, None));
    assert!(projected_chart_sheet(&owned)
        .expect_err("rejected")
        .contains("nested BIFF substream inside a chart"));
}

/// Give the chart one axis of each kind, whose IFmtRecord is
/// `axis_formats[kind]` when given.
fn insert_axes(owned: &mut Vec<(u16, Vec<u8>)>, axis_formats: [Option<u16>; 2]) {
    let at = owned.iter().position(|r| r.0 == 0x1014).unwrap();
    let axes = axis_formats.iter().enumerate().flat_map(|(kind, ifmt)| {
        let mut axis = vec![
            record(0x101d, [u16s(&[kind as u16]), vec![0; 16]].concat()),
            record(0x1033, vec![]),
        ];
        axis.extend(ifmt.map(|ifmt| record(0x104e, u16s(&[ifmt]))));
        axis.push(record(0x1034, vec![]));
        axis
    });
    owned.splice(at..at, axes.collect::<Vec<_>>());
}

/// `bar_chart` with numeric category values and the axes of `insert_axes`.
fn formatted_chart(axis_formats: [Option<u16>; 2]) -> Vec<(u16, Vec<u8>)> {
    let mut owned = bar_chart(true, None);
    for (point, label) in owned
        .iter_mut()
        .filter(|(kind, _)| *kind == 0x0204)
        .enumerate()
    {
        let mut data = u16s(&[point as u16, 0, 0]);
        data.extend((45_000.0 + point as f64).to_le_bytes());
        *label = record(0x0203, data);
    }
    insert_axes(&mut owned, axis_formats);
    owned
}

#[test]
fn radar_keeps_the_gridlines_and_the_value_axis_line() {
    let model = |group: u16, line: Vec<u8>, grid: bool| {
        let mut owned = formatted_chart([None, None]);
        for record in owned.iter_mut().filter(|r| r.0 == 0x1017) {
            *record = (group, u16s(&[0, 0, 0]));
        }
        let axes: Vec<usize> = (0..owned.len()).filter(|i| owned[*i].0 == 0x101d).collect();
        let mut value = vec![record(0x1021, u16s(&[0])), record(0x1007, line)];
        if grid {
            value.extend([
                record(0x1021, u16s(&[1])),
                record(0x1007, line_format(0, 0, 8)),
            ]);
        }
        owned.splice(axes[1] + 2..axes[1] + 2, value);
        let spokes = [
            record(0x1021, u16s(&[1])),
            record(0x1007, line_format(0, 0, 8)),
        ];
        owned.splice(axes[0] + 2..axes[0] + 2, spokes);
        let model = project_formats(&owned, &|_| None);
        (
            model.cat_axis_major_gridlines,
            model.val_axis_major_gridlines,
            model.val_axis_line_color,
            model.val_axis_line_hidden,
        )
    };
    let black = || Some("000000".to_string());
    for group in [0x103e, 0x1040] {
        let red = model(group, line_format(0, 4, 10), false);
        assert_eq!(red, (Some(true), Some(false), Some("FF0000".into()), false));
        // An automatic line is drawn black, on every spoke.
        let automatic = model(group, line_format(0, 5, 8), true);
        assert_eq!(automatic, (Some(true), Some(true), black(), false));
        assert!(model(group, line_format(5, 0, 8), false).3);
    }
    let bar = model(0x1017, line_format(0, 4, 10), true);
    assert_eq!(bar, (Some(true), Some(true), Some("FF0000".into()), false));
}

/// In Excel's PDFs an empty shape stream is the text color at 75 %, as wide as
/// the weight in LineFormat says, and a line that states its paint keeps it.
#[test]
fn the_primary_axes_have_the_lines_that_their_records_state() {
    let black = || Palette {
        theme: std::array::from_fn(|index| (index == 0).then(|| "000000".into())),
        ..palette()
    };
    let model = |line: Vec<u8>, xml: Option<&str>| {
        let mut owned = formatted_chart([None, None]);
        let axes: Vec<usize> = (0..owned.len()).filter(|i| owned[*i].0 == 0x101d).collect();
        let mut records = vec![record(0x1021, u16s(&[0])), record(0x1007, line.clone())];
        if let Some(xml) = xml {
            let valid = checksum::crc(&checksum::line_properties(&line).unwrap());
            records.push(record(0x08a4, shape_props(0, valid, xml)));
        }
        for at in [axes[1], axes[0]] {
            owned.splice(at + 2..at + 2, records.iter().cloned());
        }
        let raw = read(&as_records(&owned)).unwrap();
        let model = project(&raw, &black(), &|_| None).unwrap();
        let value = (
            model.val_axis_line_color,
            model.val_axis_line_width_emu,
            model.val_axis_line_hidden,
        );
        let category = (
            model.cat_axis_line_color,
            model.cat_axis_line_width_emu,
            model.cat_axis_line_hidden,
        );
        assert_eq!(value, category);
        value
    };
    let line = |color: &str, width| (Some(color.to_string()), width, false);
    let narrow = || {
        let mut line = line_format(0, 4, 8);
        line[6..8].fill(0);
        line
    };
    let hairline = || line_format(0, 4, 8);
    assert_eq!(model(hairline(), Some("")), line("898989", Some(9525)));
    assert_eq!(model(narrow(), Some("")), line("898989", Some(12700)));
    assert_eq!(model(line_format(0, 5, 8), None), line("000000", None));
    let xml = |line: &str| {
        format!(
            r#"<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{line}</a:spPr>"#
        )
    };
    let red = r#"<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>"#;
    let stated = xml(&format!(r#"<a:ln w="3175">{red}"#));
    assert_eq!(model(narrow(), Some(&stated)), line("FF0000", Some(3175)));
    let unmeasured = xml(&format!("<a:ln>{red}"));
    assert_eq!(
        model(narrow(), Some(&unmeasured)),
        line("FF0000", Some(12700))
    );
    let none = xml("<a:ln><a:noFill/></a:ln>");
    assert!(model(line_format(5, 12, 8), Some(&none)).2);
}

#[test]
fn an_axis_has_the_gridlines_that_its_records_state() {
    // The records of the two axes, `None` for no gridlines.
    let model = |category: Option<Vec<(u16, Vec<u8>)>>, value: Option<Vec<(u16, Vec<u8>)>>| {
        let mut owned = formatted_chart([None, None]);
        let axes: Vec<usize> = (0..owned.len()).filter(|i| owned[*i].0 == 0x101d).collect();
        for (at, lines) in [(axes[1], value), (axes[0], category)] {
            owned.splice(at + 2..at + 2, lines.into_iter().flatten());
        }
        project_formats(&owned, &|_| None)
    };
    let line = |id: u16, format: Vec<u8>| [record(0x1021, u16s(&[id])), record(0x1007, format)];
    let none = model(None, None);
    assert_eq!(none.cat_axis_major_gridlines, Some(false));
    assert_eq!(none.val_axis_major_gridlines, Some(false));

    // LineFormat alone: color and dash. Shape XML: these and the width.
    let dashed = line_format(1, 0, 10);
    let valid = checksum::crc(&checksum::line_properties(&dashed).unwrap());
    let xml = r#"<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ln w="9525"><a:solidFill><a:srgbClr val="CCCCCC"/></a:solidFill><a:prstDash val="sysDot"/></a:ln></a:spPr>"#;
    let styled = |xml: &str| {
        let mut lines = line(1, dashed.clone()).to_vec();
        lines.push(record(0x08a4, shape_props(1, valid, xml)));
        lines
    };
    let both = [
        line(1, line_format(0, 0, 10)),
        line(2, line_format(2, 0, 10)),
    ]
    .concat();
    let drawn = model(Some(styled(xml)), Some(both));
    let text = |value: &str| Some(value.to_string());
    assert_eq!(drawn.cat_axis_major_gridlines, Some(true));
    assert_eq!(drawn.cat_axis_minor_gridlines, Some(false));
    assert_eq!(drawn.cat_axis_gridline_color, text("CCCCCC"));
    assert_eq!(drawn.cat_axis_gridline_width_emu, Some(9525));
    assert_eq!(drawn.cat_axis_gridline_dash, text("sysDot"));
    assert_eq!(drawn.val_axis_major_gridlines, Some(true));
    assert_eq!(drawn.val_axis_gridline_color, text("FF0000"));
    assert_eq!(drawn.val_axis_gridline_dash, None);
    assert_eq!(drawn.val_axis_minor_gridlines, Some(true));
    assert_eq!(drawn.val_axis_minor_gridline_dash, text("dot"));

    let both = [
        line(1, line_format(3, 0, 10)),
        line(2, line_format(4, 0, 10)),
    ]
    .concat();
    let drawn = model(None, Some(both));
    assert_eq!(drawn.val_axis_gridline_dash, text("dashDot"));
    assert_eq!(drawn.val_axis_minor_gridline_dash, text("lgDashDotDot"));

    // An empty stream is an automatic line: LineFormat has its color, but the
    // dash is not taken.
    let automatic = model(Some(styled("")), None);
    let recorded = model(Some(line(1, dashed.clone()).to_vec()), None);
    assert_eq!(automatic.cat_axis_major_gridlines, Some(true));
    assert!(recorded.cat_axis_gridline_color.is_some());
    assert_eq!(
        automatic.cat_axis_gridline_color,
        recorded.cat_axis_gridline_color
    );
    assert_eq!(automatic.cat_axis_gridline_dash, None);
    // A line without paint is not drawn.
    let hidden = model(Some(line(1, line_format(5, 0, 8)).to_vec()), None);
    assert_eq!(hidden.cat_axis_major_gridlines, Some(false));
}

/// Set fUnlinkedIfmt and ifmt of the series' BRAI for `part`.
fn set_part_format(owned: &mut [(u16, Vec<u8>)], part: u8, unlinked: bool, ifmt: u16) {
    let brai = owned
        .iter_mut()
        .find(|(kind, data)| *kind == 0x1051 && data[0] == part)
        .unwrap();
    brai.1[2] = unlinked.into();
    brai.1[4..6].copy_from_slice(&ifmt.to_le_bytes());
}

fn project_formats(
    owned: &[(u16, Vec<u8>)],
    source: &dyn Fn(&[u8]) -> Option<u16>,
) -> ooxml_common::chart::ChartModel {
    let mut resources = palette();
    resources.source_format = source;
    project(&read(&as_records(owned)).unwrap(), &resources, &|_| None).unwrap()
}

#[test]
fn linked_axes_and_series_take_the_format_of_the_source_cells() {
    // The rgce column tells the values (1) from the categories (0).
    let source = |rgce: &[u8]| Some(if rgce[7] == 1 { 10 } else { 14 });
    let mut owned = formatted_chart([None, None]);
    // A linked part's stored ifmt is stale: Excel leaves undefined ids there.
    set_part_format(&mut owned, 2, false, 0x0169);
    let model = project_formats(&owned, &source);
    assert_eq!(model.categories, ["45000", "45001"]);
    assert_eq!(model.cat_axis_format_code.as_deref(), Some("m/d/yy"));
    assert_eq!(model.val_axis_format_code.as_deref(), Some("0.00%"));
    let linked = model.cat_axis_number_format.unwrap();
    assert_eq!(linked.source_linked, Some(true));
    let series = &model.series[0];
    assert_eq!(series.cat_format_code.as_deref(), Some("m/d/yy"));
    assert_eq!(series.cat_format_builtin_id, Some(14));
    assert_eq!(series.val_format_code.as_deref(), Some("0.00%"));
    // Without the source cells the stored ids are used, if anything defines them.
    let model = project_formats(&owned, &|_| None);
    assert_eq!(model.cat_axis_format_code, None);
    set_part_format(&mut owned, 2, false, 164);
    let model = project_formats(&owned, &|_| None);
    assert_eq!(model.cat_axis_format_code.as_deref(), Some("0.0\"x\""));
}

/// A cached point whose cell holds another number is not that cell's point.
#[test]
fn cached_categories_take_the_format_of_cells_that_hold_them() {
    let owned = formatted_chart([None, None]);
    let codes = |cells: &super::project::PointFormats<'_>| {
        let mut resources = palette();
        resources.source_format = &|_| Some(14);
        resources.point_formats = cells;
        let model = project(&read(&as_records(&owned)).unwrap(), &resources, &|_| None).unwrap();
        assert_eq!(model.categories, ["45000", "45001"]);
        model.series[0].cat_format_codes.clone()
    };
    let own = codes(&|_, _| vec![Some((45_000.0, 14)), Some((45_001.0, 9))]);
    assert_eq!(own, Some(vec![None, Some("0%".to_string())]));
    // The cell between the two dates is in a hidden row.
    let shifted = codes(&|_, _| vec![Some((45_000.0, 14)), Some((7.0, 0))]);
    assert_eq!(shifted, None);
}

#[test]
fn unlinked_formats_win_over_the_source_cells() {
    let source = |_: &[u8]| Some(10);
    let mut owned = formatted_chart([Some(17), Some(0)]);
    set_part_format(&mut owned, 1, true, 164);
    let model = project_formats(&owned, &source);
    // The IFmtRecord of an axis, General included, is the axis' own format.
    assert_eq!(model.cat_axis_format_code.as_deref(), Some("mmm-yy"));
    assert_eq!(model.val_axis_format_code, None);
    let authored = model.val_axis_number_format.unwrap();
    assert_eq!(authored.authored_code, "General");
    assert_eq!(authored.source_linked, Some(false));
    let series = &model.series[0];
    assert_eq!(series.val_format_code.as_deref(), Some("0.0\"x\""));
    assert_eq!(series.cat_format_code.as_deref(), Some("0.00%"));
}

#[test]
fn number_formats_leave_text_categories_and_percent_axes_alone() {
    let source = |_: &[u8]| Some(3);
    let mut owned = formatted_chart([None, None]);
    owned.iter_mut().find(|r| r.0 == 0x1017).unwrap().1 = u16s(&[0, 150, 6]);
    let model = project_formats(&owned, &source);
    assert_eq!(model.chart_type, "stackedBarPct");
    assert_eq!(model.val_axis_format_code, None);
    assert_eq!(model.series[0].val_format_code.as_deref(), Some("#,##0"));

    // "North" and "South" of `bar_chart`, in cells with a number format.
    let mut owned = formatted_chart([Some(3), None]);
    owned.retain(|(kind, _)| *kind != 0x0203);
    let labels = bar_chart(true, None);
    let labels = labels.into_iter().filter(|(kind, _)| *kind == 0x0204);
    let at = owned.len() - 1;
    owned.splice(at..at, labels);
    let model = project_formats(&owned, &source);
    assert_eq!(model.categories, ["North", "South"]);
    assert_eq!(model.cat_axis_format_code, None);
    assert_eq!(model.series[0].cat_format_code, None);
}

/// A data label Text with the BRAI format `(unlinked, ifmt)`, linked to
/// series 0 and `point`.
fn label_text(point: u16, (unlinked, ifmt): (bool, u16)) -> Vec<(u16, Vec<u8>)> {
    let mut number_format = brai(0, None);
    number_format[2] = unlinked.into();
    number_format[4..6].copy_from_slice(&ifmt.to_le_bytes());
    vec![
        record(0x1025, vec![0; 32]),
        record(0x1033, vec![]),
        record(0x1051, number_format),
        record(0x1027, u16s(&[4, 0, point])),
        record(0x1034, vec![]),
    ]
}

#[test]
fn data_labels_take_the_format_of_their_text() {
    // The values are in column 1; the bubble sizes have no source cells.
    let source = |rgce: &[u8]| (rgce[7] == 1).then_some(4);
    // (AttachedLabel flags, chart group default, series text, point 1 text)
    // -> series code, point 1 override.
    type Format = Option<(bool, u16)>;
    let case = |flags: u16, default: Format, series: Format, point: Format| {
        let mut owned = formatted_chart([None, None]);
        let at = owned.iter().position(|r| r.0 == 0x1007).unwrap();
        owned.insert(at, record(0x100c, u16s(&[flags])));
        let mut sizes = brai(3, None);
        (sizes[2], sizes[4]) = (1, 3);
        let at = owned.iter().position(|r| r.0 == 0x1006).unwrap();
        owned.insert(at, record(0x1051, sizes));
        if let Some(format) = default {
            // Inside the chart group; id 0 formats other labels than id 1.
            let at = owned.iter().position(|r| r.0 == 0x1017).unwrap() + 1;
            let mut texts = Vec::new();
            for (id, format) in [(0, (true, 1)), (1, format)] {
                texts.push(record(0x1024, u16s(&[id])));
                // Excel links these texts to series 0, point 0.
                texts.extend(label_text(0, format));
            }
            owned.splice(at..at, texts);
        }
        // Before the End of the Chart block.
        let at = owned.iter().position(|r| r.0 == 0x1065).unwrap() - 1;
        let mut texts = Vec::new();
        if let Some(format) = series {
            texts.extend(label_text(u16::MAX, format));
        }
        if let Some(format) = point {
            texts.extend(label_text(1, format));
        }
        owned.splice(at..at, texts);
        let model = project_formats(&owned, &source);
        let series = &model.series[0];
        let point = series.data_label_overrides.as_ref().map(|overrides| {
            assert_eq!(overrides.len(), 1);
            assert_eq!(overrides[0].idx, 1);
            overrides[0].format_code.clone().unwrap()
        });
        let code = series.series_data_labels.clone().unwrap().format_code;
        (code, point)
    };
    let code = |text: &str| Some(text.to_owned());
    let (value, percent) = (1, 2);
    let (linked, custom) = (Some((false, 0)), Some((true, 164)));
    let general = Some((true, 0));
    // A label of the bubble size alone has the format of the sizes.
    assert_eq!(case(0x20, None, linked, None), (code("#,##0"), None));
    // Linked: the values' format, and the renderer's 0% for percentages.
    assert_eq!(case(value, None, None, None), (code("#,##0.00"), None));
    assert_eq!(case(value, None, linked, linked), (code("#,##0.00"), None));
    assert_eq!(case(percent, None, linked, None), (None, None));
    // A label of a value and a percentage has one code for both.
    assert_eq!(
        case(value | percent, None, custom, linked),
        (code("0.0\"x\""), None)
    );
    // The series text wins over the group default, the point over both.
    assert_eq!(case(value, linked, custom, None), (code("0.0\"x\""), None));
    assert_eq!(case(value, custom, None, None), (code("0.0\"x\""), None));
    assert_eq!(case(value, custom, linked, None), (code("#,##0.00"), None));
    assert_eq!(
        case(value, None, custom, linked),
        (code("0.0\"x\""), code("#,##0.00"))
    );
    assert_eq!(
        case(value, None, linked, general),
        (code("#,##0.00"), code("General"))
    );
    assert_eq!(
        case(percent, None, Some((true, 10)), linked),
        (code("0.00%"), code("0%"))
    );
}

#[test]
fn data_labels_take_the_position_of_their_text() {
    // Text.dlp of (series, point 1) -> position of the series, of point 1.
    let case = |series: u8, point: Option<u8>| {
        let mut owned = formatted_chart([None, None]);
        let at = owned.iter().position(|r| r.0 == 0x1007).unwrap();
        owned.insert(at, record(0x100c, u16s(&[0x11])));
        let at = owned.iter().position(|r| r.0 == 0x1065).unwrap() - 1;
        let text = |target, dlp: u8| {
            let mut text = label_text(target, (false, 0));
            // The rest of the field is unused3 and iReadingOrder.
            text[0].1[28] = 0x20 | dlp;
            text[0].1[29] = 0x40;
            text
        };
        let mut texts = text(u16::MAX, series);
        texts.extend(point.into_iter().flat_map(|dlp| text(1, dlp)));
        owned.splice(at..at, texts);
        let model = project_formats(&owned, &|_| None);
        let series = &model.series[0];
        let point = series.data_label_overrides.as_ref().map(|overrides| {
            assert_eq!((overrides.len(), overrides[0].idx), (1, 1));
            assert_eq!(overrides[0].format_code, None);
            overrides[0].position.clone().unwrap()
        });
        (series.series_data_labels.clone().unwrap().position, point)
    };
    let places = [
        "outEnd", "inEnd", "ctr", "inBase", "t", "b", "l", "r", "bestFit",
    ];
    for (dlp, place) in (1..).zip(places) {
        assert_eq!(case(dlp, None), (Some(place.into()), None));
        assert_eq!(case(0, Some(dlp)), (None, Some(place.into())));
    }
    // Automatic, and moved by the user from the automatic place.
    assert_eq!(case(0, None), (None, None));
    assert_eq!(case(0xa, None), (None, None));
    // Only a point whose place differs from its series' has its own.
    assert_eq!(case(1, Some(1)), (Some("outEnd".into()), None));
    assert_eq!(
        case(1, Some(3)),
        (Some("outEnd".into()), Some("ctr".into()))
    );
}

#[test]
fn data_labels_take_the_font_of_their_text() {
    let mut owned = formatted_chart([None, None]);
    let at = owned.iter().position(|r| r.0 == 0x1007).unwrap();
    owned.insert(at, record(0x100c, u16s(&[1])));
    let at = owned.iter().position(|r| r.0 == 0x1065).unwrap() - 1;
    let text = |target, font: u16| {
        let mut text = label_text(target, (false, 0));
        text.insert(2, record(0x1026, u16s(&[font])));
        text
    };
    // Point 1 has the font of its series.
    let texts = [text(u16::MAX, 1), text(1, 1), text(2, 2)].concat();
    owned.splice(at..at, texts);
    let fonts = |index: u16| {
        Some(super::super::styles::ChartFont {
            name: format!("Face {index}"),
            size_twips: 200 + 20 * index,
            bold: index == 1,
            italic: index == 2,
            color: (index == 1).then(|| "#ffffff".into()),
        })
    };
    let resources = Palette {
        global_font: &fonts,
        global_font_count: 2,
        ..palette()
    };
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &resources, &|_| None).unwrap();
    let series = &model.series[0];
    let labels = series.series_data_labels.as_ref().unwrap();
    assert_eq!(labels.font_face.as_deref(), Some("Face 1"));
    assert_eq!(labels.font_size_hpt, Some(1100));
    assert_eq!(labels.font_color.as_deref(), Some("FFFFFF"));
    assert_eq!(
        (labels.font_bold, labels.font_italic),
        (Some(true), Some(false))
    );
    let overrides = series.data_label_overrides.as_ref().unwrap();
    assert_eq!((overrides.len(), overrides[0].idx), (1, 2));
    assert_eq!(overrides[0].font_face.as_deref(), Some("Face 2"));
    assert_eq!(overrides[0].font_size_hpt, Some(1200));
    assert_eq!(overrides[0].font_color, None);
    assert_eq!(
        (overrides[0].font_bold, overrides[0].font_italic),
        (Some(false), Some(true))
    );
}

#[test]
fn markers_are_stroked_with_one_point() {
    let mut owned = formatted_chart([None, None]);
    let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
    owned[at] = record(0x1018, u16s(&[0]));
    let at = owned.iter().position(|r| r.0 == 0x1007).unwrap();
    let mut marker = vec![0; 20];
    marker[8] = 4;
    owned.insert(at, record(0x1009, marker));
    let model = project_formats(&owned, &|_| None);
    assert_eq!(model.series[0].marker_symbol.as_deref(), Some("x"));
    assert_eq!(model.series[0].marker_line_width_emu, Some(12_700));
}

/// MarkerFormat (2.4.160) belongs to line, radar and scatter groups. Excel
/// writes one of type "none" for every bubble series and paints the bubbles.
#[test]
fn bubble_series_ignore_their_marker_format() {
    let model = |bubbles: u16| {
        let mut owned = formatted_chart([None, None]);
        let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
        owned[at] = record(0x101b, u16s(&[100, 1, bubbles]));
        let at = owned.iter().position(|r| r.0 == 0x1007).unwrap();
        owned.insert(at, record(0x1009, vec![0; 20]));
        project_formats(&owned, &|_| None)
    };
    let scatter = &model(0).series[0];
    assert_eq!(scatter.marker_symbol.as_deref(), Some("none"));
    assert_eq!(scatter.show_marker, Some(false));
    let bubbles = &model(1).series[0];
    assert_eq!(bubbles.marker_symbol, None);
    assert_eq!(bubbles.show_marker, None);
}

/// Scatter (2.4.243): pcBubbleSizeRatio, wBubbleSize and fShowNegBubbles.
#[test]
fn bubble_groups_take_their_size_settings() {
    let settings = |data: [u16; 3]| {
        let mut owned = formatted_chart([None, None]);
        let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
        owned[at] = record(0x101b, u16s(&data));
        let model = project_formats(&owned, &|_| None);
        (
            model.bubble_scale,
            model.bubble_size_represents,
            model.show_negative_bubbles,
        )
    };
    let named = |name: &str| Some(name.to_owned());
    assert_eq!(settings([40, 1, 1]), (Some(40), named("area"), Some(false)));
    assert_eq!(settings([300, 2, 3]), (Some(300), named("w"), Some(true)));
    // Out of range: the renderer's defaults.
    assert_eq!(settings([301, 0, 1]), (None, None, Some(false)));
    // No bubbles: the fields are ignored.
    assert_eq!(settings([40, 2, 2]), (None, None, None));
}

/// The renderer reads "no flag" of a lone bubble series as varied, so the
/// group states it, as for the bubbleChart of an XLSX.
#[test]
fn bubble_groups_state_whether_their_colors_vary() {
    let group = |varied: u8, bubbles: u16| {
        let mut owned = formatted_chart([None, None]);
        let at = owned.iter().position(|r| r.0 == 0x1014).unwrap();
        owned[at].1[16] = varied;
        let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
        owned[at] = record(0x101b, u16s(&[100, 1, bubbles]));
        let groups = project_formats(&owned, &|_| None).plot_groups?;
        assert_eq!(groups.len(), 1);
        Some((groups[0].kind.clone(), groups[0].vary_colors))
    };
    assert_eq!(group(0, 1), Some(("bubble".into(), Some(false))));
    assert_eq!(group(1, 1), Some(("bubble".into(), Some(true))));
    assert_eq!(group(0, 0), None);
}

/// Series (2.4.252) sdtX: a lone bubble series over text lists its points.
#[test]
fn bubble_series_state_whether_their_horizontal_values_are_text() {
    let text = |data_type: u8, bubbles: u16| {
        let mut owned = formatted_chart([None, None]);
        let at = owned.iter().position(|r| r.0 == 0x1003).unwrap();
        owned[at].1[0] = data_type;
        let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
        owned[at] = record(0x101b, u16s(&[100, 1, bubbles]));
        project_formats(&owned, &|_| None).series[0].bubble_x_source_is_string
    };
    assert_eq!(text(3, 1), Some(true));
    assert_eq!(text(1, 1), Some(false));
    assert_eq!(text(3, 0), None);
}

/// DataLabExtContents (2.4.76) rgchSep of the label's Text.
#[test]
fn data_labels_take_the_separator_of_their_text() {
    let model = |series: Option<&str>, point: Option<&str>| {
        let mut owned = formatted_chart([None, None]);
        let at = owned.iter().position(|r| r.0 == 0x1007).unwrap();
        owned.insert(at, record(0x100c, u16s(&[0x11])));
        let text = |target, separator: &str| {
            let mut data = u16s(&[0x086b, 0, 0, 0, 0, 0, 6]);
            let units: Vec<u16> = separator.encode_utf16().collect();
            data.extend((units.len() as u16).to_le_bytes());
            // No flag byte follows an empty string (XLUnicodeStringMin2).
            if !units.is_empty() {
                data.push(1);
                data.extend(u16s(&units));
            }
            let mut text = label_text(target, (false, 0));
            text.insert(4, record(0x086b, data));
            text
        };
        let mut texts = Vec::new();
        texts.extend(series.into_iter().flat_map(|s| text(u16::MAX, s)));
        texts.extend(point.into_iter().flat_map(|s| text(1, s)));
        let at = owned.iter().position(|r| r.0 == 0x1065).unwrap() - 1;
        owned.splice(at..at, texts);
        let model = project_formats(&owned, &|_| None);
        let series = &model.series[0];
        let point = series.data_label_overrides.as_ref().map(|overrides| {
            assert_eq!((overrides.len(), overrides[0].idx), (1, 1));
            overrides[0].separator.clone().unwrap()
        });
        let labels = series.series_data_labels.as_ref().unwrap();
        (labels.separator.clone(), point)
    };
    let text = |text: &str| Some(text.to_owned());
    assert_eq!(model(Some("\n"), None), (text("\n"), None));
    assert_eq!(model(Some("\u{3001}"), None), (text("\u{3001}"), None));
    // Empty is automatic.
    assert_eq!(model(Some(""), None), (None, None));
    assert_eq!(model(None, None), (None, None));
    assert_eq!(model(Some("\n"), Some("\n")), (text("\n"), None));
    assert_eq!(model(Some("\n"), Some("; ")), (text("\n"), text("; ")));
}

/// The separator is only additional: one that cannot be read is automatic.
#[test]
fn unreadable_label_separators_are_automatic() {
    let separator = |data: Vec<u8>| {
        let mut owned = formatted_chart([None, None]);
        let at = owned.iter().position(|r| r.0 == 0x1007).unwrap();
        owned.insert(at, record(0x100c, u16s(&[0x11])));
        let mut text = label_text(u16::MAX, (false, 0));
        text.insert(4, record(0x086b, data));
        let at = owned.iter().position(|r| r.0 == 0x1065).unwrap() - 1;
        owned.splice(at..at, text);
        let labels = &project_formats(&owned, &|_| None).series[0].series_data_labels;
        labels.as_ref().unwrap().separator.clone()
    };
    let mut full = u16s(&[0x086b, 0, 0, 0, 0, 0, 6, 2]);
    full.extend(*b"\0; ");
    assert_eq!(separator(full.clone()).as_deref(), Some("; "));
    let mut long = full.clone();
    long[14] = 3;
    assert_eq!(separator(long), None);
    // Without characters, the flag byte, a whole cch, or any of the string.
    for length in [18, 17, 16, 15, 14, 0] {
        assert_eq!(separator(full[..length].to_vec()), None, "{length}");
    }
}

/// The labels of 64 points name one FORMAT record of 64 KiB. The copies count
/// against the budget one by one, not when all of them are made.
#[test]
fn data_label_formats_are_charged_as_they_are_copied() {
    let mut owned = formatted_chart([None, None]);
    let at = owned.iter().position(|r| r.0 == 0x1007).unwrap();
    owned.insert(at, record(0x100c, u16s(&[1])));
    let at = owned.iter().position(|r| r.0 == 0x1065).unwrap() - 1;
    let texts: Vec<_> = (0..64)
        .flat_map(|point| label_text(point, (true, 164)))
        .collect();
    owned.splice(at..at, texts);
    let copies = std::cell::Cell::new(0);
    let format_record = |ifmt: u16| {
        copies.set(copies.get() + usize::from(ifmt == 164));
        (ifmt == 164).then(|| "0".repeat(64 * 1024))
    };
    let palette = Palette {
        format_record: &format_record,
        ..palette()
    };
    let error = super::project::project_bounded(
        &read(&as_records(&owned)).unwrap(),
        &palette,
        &|_| Ok(None),
        &std::cell::Cell::new(1024 * 1024),
    )
    .unwrap_err();
    assert!(error.starts_with("LEGACY_RESOURCE_LIMIT:"), "{error}");
    assert!(copies.get() <= 16, "{} copies", copies.get());
}

/// `formatted_chart` whose category axis holds `records`.
fn category_axis_model(records: &[(u16, Vec<u8>)]) -> ooxml_common::chart::ChartModel {
    let mut owned = formatted_chart([Some(14), None]);
    let begin = owned.iter().position(|r| r.0 == 0x101d).unwrap() + 2;
    owned.splice(begin..begin, records.iter().cloned());
    project_formats(&owned, &|_| None)
}

/// AxcExt with catMajor `months` and the given flags.
fn axc_ext(months: u16, flags: u16) -> (u16, Vec<u8>) {
    record(0x1062, u16s(&[0, 0, months, 1, 1, 0, 0, 0, flags]))
}

fn cat_lab(auto: u16) -> (u16, Vec<u8>) {
    record(0x0856, u16s(&[0x0856, 0, 100, 2, auto, 0]))
}

#[test]
fn category_axis_takes_the_intervals_of_its_labels_and_ticks() {
    let range = |label, mark| record(0x1020, u16s(&[1, label, mark, 1]));
    let skips = |records: &[(u16, Vec<u8>)]| {
        let model = category_axis_model(records);
        assert_eq!(model.cat_axis_is_date, None);
        (
            model.cat_axis_tick_label_skip,
            model.cat_axis_tick_mark_skip,
        )
    };
    assert_eq!(skips(&[]), (None, None));
    assert_eq!(skips(&[range(2, 3)]), (Some(2), Some(3)));
    // Automatic everything but fDateAxis: still a category axis.
    let category = axc_ext(1, 0xef);
    assert_eq!(
        skips(&[range(2, 3), category.clone(), cat_lab(0)]),
        (Some(2), Some(3))
    );
    // cAutoCatLabelReal: catLabel is not the author's interval.
    assert_eq!(skips(&[range(2, 3), category, cat_lab(1)]), (None, Some(3)));
    // An unusable interval is left out; it does not cost the chart.
    assert_eq!(skips(&[range(0, 32_000)]), (None, None));
    assert_eq!(skips(&[record(0x1020, vec![1, 0, 2])]), (None, None));
}

#[test]
fn category_axis_takes_its_direction_and_the_side_of_the_value_axis() {
    let project_flags = |flags: u16, more: &[(u16, Vec<u8>)]| {
        let range = record(0x1020, u16s(&[1, 1, 1, flags]));
        let model = category_axis_model(&[&[range], more].concat());
        // The value axis keeps its own direction.
        assert_eq!(model.val_axis_orientation, None);
        assert_eq!(model.cat_axis_crosses, None);
        (model.cat_axis_orientation, model.val_axis_crosses)
    };
    let max_min = || Some("maxMin".to_string());
    let max = || Some("max".to_string());
    assert_eq!(project_flags(1, &[]), (None, None));
    assert_eq!(project_flags(1 | 4, &[]), (max_min(), None));
    assert_eq!(project_flags(1 | 2, &[]), (None, max()));
    assert_eq!(project_flags(1 | 2 | 4, &[]), (max_min(), max()));
    // A date axis has the same record.
    let date = [axc_ext(2, 0xff)];
    assert_eq!(project_flags(1 | 4, &date), (max_min(), None));
}

/// The CrtMlFrt that Excel writes after AxcExt: a token for each automatic
/// unit, in between the format of the labels (tag 0x64).
fn date_tokens(major: bool, minor: bool, base: bool) -> (u16, Vec<u8>) {
    let double = |tag: u16| [u16s(&[3, tag, 0, 0]), 1f64.to_le_bytes().to_vec()].concat();
    let mut chain = u16s(&[0, 4]);
    for (tag, _) in [(0x53, major), (0x54, minor)].iter().filter(|(_, on)| *on) {
        chain.extend(double(*tag));
    }
    if base {
        chain.extend(u16s(&[6, 0x5f, 0x60]));
    }
    chain.extend(u16s(&[5, 0x64, 2, 0, 0x6d, 0x6d]));
    if major {
        chain.extend(u16s(&[6, 0x6a, 0x60]));
    }
    chain.extend(u16s(&[0, 0]));
    let mut data = u16s(&[0x089e, 0, 0, 0, 0, 0]);
    data.extend((chain.len() as u32).to_le_bytes());
    data.extend(chain);
    record(0x089e, data)
}

#[test]
fn scatter_x_axis_takes_its_direction_and_the_side_of_the_y_axis() {
    for bubbles in [0, 1] {
        for (flags, reversed, max) in [(0, false, false), (0x40, true, false), (0xc0, true, true)] {
            let mut range = vec![0; 40];
            range.extend(u16s(&[0x011f | flags]));
            let mut owned = bar_chart(true, None);
            let at = owned.iter().position(|r| r.0 == 0x1017).unwrap();
            owned[at] = record(0x101b, u16s(&[100, 1, bubbles]));
            let at = owned.iter().position(|r| r.0 == 0x1014).unwrap();
            let x_axis = [
                record(0x101d, vec![0; 18]),
                record(0x1033, vec![]),
                record(0x101f, range),
                record(0x1034, vec![]),
            ];
            owned.splice(at..at, x_axis);
            let model =
                project(&read(&as_records(&owned)).unwrap(), &palette(), &|_| None).unwrap();
            assert_eq!(
                model.cat_axis_orientation,
                reversed.then(|| "maxMin".into())
            );
            assert_eq!(model.val_axis_crosses, max.then(|| "max".into()));
            assert_eq!(model.val_axis_orientation, None);
        }
    }
}

#[test]
fn a_date_axis_has_the_units_that_are_not_automatic() {
    // catMin, catMax, catMajor, duMajor, catMinor, duMinor, duBase.
    let ext = |fields: [u16; 7], flags: u16| {
        record(0x1062, u16s(&[&fields[..], &[43_851, flags]].concat()))
    };
    let range = record(0x1020, u16s(&[1, 2, 3, 1]));
    let units = |records: &[(u16, Vec<u8>)]| {
        let model = category_axis_model(&[std::slice::from_ref(&range), records].concat());
        assert_eq!(model.cat_axis_is_date, Some(true));
        assert_eq!(model.cat_axis_tick_label_skip, None);
        assert_eq!(model.cat_axis_tick_mark_skip, None);
        assert_eq!(model.categories, ["45000", "45001"]);
        (
            model
                .cat_axis_major_unit
                .zip(model.cat_axis_major_time_unit),
            model
                .cat_axis_minor_unit
                .zip(model.cat_axis_minor_time_unit),
            model.cat_axis_base_time_unit,
            (model.cat_axis_min, model.cat_axis_max),
        )
    };
    let step = |count, unit: &str| Some((count, unit.to_string()));
    let none = (None, None);
    // Excel writes the same AxcExt for an automatic interval of 7 days and for
    // a fixed one; the tokens differ.
    let weekly = [43_851, 43_950, 7, 0, 1, 0, 0];
    let automatic = units(&[ext(weekly, 0xd3), date_tokens(true, true, true)]);
    assert_eq!(automatic, (None, None, None, none));
    let fixed = units(&[ext(weekly, 0xd3), date_tokens(false, true, true)]);
    assert_eq!(fixed, (step(7.0, "days"), None, None, none));
    // The flags count where a writer sets them.
    assert_eq!(units(&[ext(weekly, 0xff)]), (None, None, None, none));
    let both = units(&[ext([0, 0, 1, 1, 7, 0, 0], 0xd3)]);
    let days = Some("days".to_string());
    assert_eq!(both, (step(1.0, "months"), step(7.0, "days"), days, none));

    // Fixed bounds count the base unit, days or months.
    let tokens = date_tokens(true, true, true);
    let bounds = (Some(43_862.0), Some(43_921.0));
    let axis = units(&[ext([43_862, 43_921, 7, 0, 1, 0, 0], 0xd0), tokens]);
    assert_eq!(axis, (None, None, None, bounds));
    let tokens = date_tokens(true, true, false);
    let bounds = (Some(43_831.0), Some(43_922.0));
    let axis = units(&[ext([1440, 1443, 1, 1, 1, 1, 1], 0xd0), tokens]);
    assert_eq!(axis, (None, None, Some("months".to_string()), bounds));
}

/// Office gives every label of a date axis the format of the source, and the
/// labels of an axis of automatic type too if all categories are dates.
#[test]
fn date_axis_has_no_formats_of_single_categories() {
    let project_flags = |flags| {
        let mut owned = formatted_chart([None, None]);
        let begin = owned.iter().position(|r| r.0 == 0x101d).unwrap() + 2;
        owned.splice(begin..begin, [axc_ext(1, flags)]);
        let mut resources = palette();
        resources.source_format = &|_| Some(14);
        resources.point_formats = &|_, _| vec![Some((45_000.0, 14)), Some((45_001.0, 17))];
        let model = project(&read(&as_records(&owned)).unwrap(), &resources, &|_| None).unwrap();
        assert_eq!(model.cat_axis_format_code.as_deref(), Some("m/d/yy"));
        (
            model.series[0].cat_format_codes.is_some(),
            model.cat_axis_auto_type,
        )
    };
    assert_eq!(project_flags(0x6f), (true, None));
    assert_eq!(project_flags(0x7f), (false, None));
    assert_eq!(project_flags(0xff), (false, None));
    assert_eq!(project_flags(0xef), (true, Some(true)));
    // A source in General keeps the formats of its cells.
    let mut owned = formatted_chart([None, None]);
    let begin = owned.iter().position(|r| r.0 == 0x101d).unwrap() + 2;
    owned.splice(begin..begin, [axc_ext(1, 0xff)]);
    let mut resources = palette();
    resources.source_format = &|_| Some(0);
    resources.point_formats = &|_, _| vec![Some((45_000.0, 0)), Some((45_001.0, 17))];
    let model = project(&read(&as_records(&owned)).unwrap(), &resources, &|_| None).unwrap();
    assert_eq!(
        model.series[0].cat_format_codes,
        Some(vec![None, Some("mmm-yy".to_string())])
    );
}

#[test]
fn secondary_category_axis_does_not_set_the_primary_intervals() {
    let axis = |axis_group, date_axis| super::reader::Axis {
        axis_group,
        date_axis,
        tick_label_skip: Some(2),
        tick_mark_skip: Some(3),
        reversed: axis_group == 1,
        max_cross: axis_group == 1,
        ..Default::default()
    };
    let owned = formatted_chart([None, None]);
    let mut raw = read(&as_records(&owned)).unwrap();
    raw.axes = vec![axis(0, true), axis(1, false)];
    let model = project(&raw, &palette(), &|_| None).unwrap();
    assert_eq!(model.cat_axis_tick_label_skip, None);
    assert_eq!(model.cat_axis_tick_mark_skip, None);
    assert_eq!(model.cat_axis_orientation, None);
    assert_eq!(model.val_axis_crosses, None);
}

fn leveled_chart(
    cache: bool,
    categories: ((u16, u16), (u16, u16)),
    values: ((u16, u16), (u16, u16)),
    cell: fn(u16, u16) -> Option<Cached>,
    single_level: Option<u8>,
) -> ooxml_common::chart::ChartModel {
    leveled_chart_with(cache, categories, values, cell, single_level, &palette())
}

/// A bar chart whose categories cover the cells `rows` x `columns` of sheet 0,
/// with values in `values`, read against these cells (row, column).
fn leveled_chart_with(
    cache: bool,
    (rows, columns): ((u16, u16), (u16, u16)),
    values: ((u16, u16), (u16, u16)),
    cell: fn(u16, u16) -> Option<Cached>,
    single_level: Option<u8>,
    palette: &Palette<'_>,
) -> ooxml_common::chart::ChartModel {
    let area = |rows: (u16, u16), columns: (u16, u16)| {
        let ends = [columns.0 | 0xc000, columns.1 | 0xc000];
        [vec![0x3b], u16s(&[0, rows.0, rows.1, ends[0], ends[1]])].concat()
    };
    let mut owned = bar_chart(cache, None);
    for record in owned.iter_mut().filter(|r| r.0 == 0x1051) {
        match record.1[0] {
            1 => record.1 = brai(1, Some(area(values.0, values.1))),
            2 => record.1 = brai(2, Some(area(rows, columns))),
            _ => {}
        }
    }
    // As in Excel's cache: the texts of a point, the innermost first, joined.
    // The unit stands for the number format of the cells.
    let labels = owned.iter_mut().filter(|r| r.0 == 0x0204);
    for (point, label) in (0u16..).zip(labels) {
        let texts = (columns.0..=columns.1).rev();
        let texts = texts.filter_map(|column| {
            Some(match cell(rows.0 + point, column)? {
                Cached::Text(text) => text,
                Cached::Number(number) => format!("{number} kg"),
            })
        });
        let text = texts.collect::<Vec<_>>().join("\n");
        label.1 = u16s(&[point, 0, 0, text.len() as u16]);
        label.1.push(0);
        label.1.extend(text.bytes());
    }
    insert_axes(&mut owned, [None, None]);
    // ShtProps.fPlotVisOnly, as in every chart of Excel by default.
    let begin = owned.iter().position(|r| r.0 == 0x1033).unwrap();
    owned.insert(begin + 1, record(0x1044, u16s(&[2, 0])));
    if let Some(on) = single_level {
        // CrtMlFrt: FrtHeader, cb, xmltkParent 4, XmlTkNoMultiLvlLbl.
        let mut data = u16s(&[0x089e, 0, 0, 0, 0, 0, 10, 0, 0, 4, 2, 0x2e]);
        data.extend([on, 0, 0, 0, 0, 0]);
        let axis = owned.iter().position(|r| r.0 == 0x101d).unwrap() + 2;
        owned.insert(axis, record(0x089e, data));
    }
    let references = move |rgce: &[u8]| {
        let (_, rows, columns, _) = super::reference_token(rgce)?;
        let cells = (rows.0..=rows.1).flat_map(|r| (columns.0..=columns.1).map(move |c| (r, c)));
        Some(cells.map(|(r, c)| cell(r, c)).collect())
    };
    let raw = read(&as_records(&owned)).unwrap();
    project(&raw, palette, &references).unwrap()
}

/// Smoker, Male, 25; (empty), Female, 24; Non-smoker, Male, 23; (empty), Female, 22.
fn leveled_cell(point: u16, level: u16) -> Option<Cached> {
    let text = match (point, level) {
        (0, 0) => "Smoker",
        (2, 0) => "Non-smoker",
        (0 | 2, 1) => "Male",
        (1 | 3, 1) => "Female",
        (_, 2) => return Some(Cached::Number(f64::from(25 - point))),
        _ => return None,
    };
    Some(Cached::Text(text.into()))
}

#[test]
fn a_category_range_of_several_columns_or_rows_gives_levels() {
    let inner = ["Male", "Female", "Male", "Female"].map(String::from);
    let outer = ["Smoker", "", "Non-smoker", ""].map(String::from);
    let columns = (((0, 3), (0, 1)), ((0, 3), (2, 2)));
    let in_columns = leveled_chart(false, columns.0, columns.1, leveled_cell, Some(0));
    let turned = |row, column| leveled_cell(column, row);
    let in_rows = leveled_chart(false, ((0, 1), (0, 3)), ((2, 2), (0, 3)), turned, None);
    for model in [in_columns, in_rows] {
        assert_eq!(model.categories, inner);
        assert_eq!(
            model.category_levels,
            Some(vec![inner.to_vec(), outer.to_vec()])
        );
        assert_eq!(
            model.series[0].category_outer_levels,
            Some(vec![outer.to_vec()])
        );
        assert_eq!(model.series[0].values, [25.0, 24.0, 23.0, 22.0].map(Some));
        assert_eq!(model.cat_axis_no_multi_level_labels, None);
    }
    let single = leveled_chart(false, columns.0, columns.1, leveled_cell, Some(1));
    assert_eq!(single.cat_axis_no_multi_level_labels, Some(true));
}

#[test]
fn levels_come_from_the_cells_and_not_from_the_joined_texts_of_the_cache() {
    let area = ((0, 1), (0, 1));
    let model = leveled_chart(true, area, ((0, 1), (2, 2)), leveled_cell, None);
    assert_eq!(model.categories, ["Male", "Female"]);
    assert_eq!(model.category_levels.unwrap()[1], ["Smoker", ""]);
}

/// Excel's PDF of the control `xls-attack-r2`: hidden rows and columns are not
/// in the cache, and the outer text that stands in one covers no other cell.
#[test]
fn hidden_cells_have_no_place_in_the_levels() {
    let turned = |row, column| leveled_cell(column, row);
    let charts = |cache, hidden: [u16; 2]| {
        let rows = Palette {
            hides: &|_, row, index| row && hidden.contains(&index),
            ..palette()
        };
        let columns = Palette {
            hides: &|_, row, index| !row && hidden.contains(&index),
            ..palette()
        };
        let down = (((0, 3), (0, 1)), ((0, 3), (2, 2)));
        let across = (((0, 1), (0, 3)), ((2, 2), (0, 3)));
        [
            leveled_chart_with(cache, down.0, down.1, leveled_cell, None, &rows),
            leveled_chart_with(cache, across.0, across.1, turned, None, &columns),
        ]
    };
    for (hidden, inner, outer) in [
        ([1, 3], ["Male", "Male"], ["Smoker", "Non-smoker"]),
        ([0, 3], ["Female", "Male"], ["", "Non-smoker"]),
    ] {
        for model in charts(true, hidden) {
            assert_eq!(model.categories, inner);
            assert_eq!(model.category_levels.unwrap()[1], outer);
        }
        // Without a cache the values come from all cells, so the names do too.
        for model in charts(false, hidden) {
            assert_eq!(model.series[0].values.len(), 4);
            assert_eq!(model.categories.len(), 4);
        }
    }
}

/// A range can go on to the end of the sheet; only the cells of points count.
#[test]
fn levels_of_whole_columns_are_read_up_to_the_last_point() {
    let whole = (0, u16::MAX);
    let model = leveled_chart(true, (whole, (0, 1)), (whole, (2, 2)), leveled_cell, None);
    assert_eq!(model.categories, ["Male", "Female"]);
    assert_eq!(model.category_levels.unwrap()[1], ["Smoker", ""]);
}

#[test]
fn a_number_in_a_level_has_the_text_of_the_cache() {
    let chart = |single| {
        let area = ((0, 1), (1, 2));
        leveled_chart(true, area, ((0, 1), (2, 2)), leveled_cell, Some(single))
    };
    let model = chart(0);
    assert_eq!(model.categories, ["25 kg", "24 kg"]);
    assert_eq!(model.category_levels.unwrap()[1], ["Male", "Female"]);
    // Without levels Excel writes the joined texts, a line for each.
    let model = chart(1);
    assert_eq!(model.categories, ["25 kg\nMale", "24 kg\nFemale"]);
    assert_eq!(model.category_levels, None);
}

#[test]
fn a_range_outside_the_workbook_keeps_its_cached_texts() {
    let mut owned = bar_chart(true, None);
    let source = owned.iter_mut().filter(|r| r.0 == 0x1051).nth(2).unwrap();
    source.1 = brai(2, Some([vec![0x3b], u16s(&[0, 1, 2, 0, 1])].concat()));
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &palette(), &|_| None).unwrap();
    assert_eq!(model.categories, ["North", "South"]);
    assert_eq!(model.category_levels, None);
}

/// The records of a line group with bars and lines, as Excel writes them for a
/// stock chart: up bars, down bars, then `lines` (CrtLine.id and LineFormat).
fn stock_chart(lines: &[(u16, Vec<u8>)]) -> super::reader::RawChart {
    let bar = |[red, green, blue]: [u8; 3], icv: u16| {
        // OfficeArtFOPT with fillType 0 (solid) and fillColor, flag fPaletteRGB.
        let mut gel = vec![0x23, 0, 0x0b, 0xf0, 12, 0, 0, 0, 0x80, 1, 0, 0, 0, 0];
        gel.extend([0x81, 1, red, green, blue, 2]);
        [
            record(0x103d, u16s(&[120])),
            record(0x1033, vec![]),
            record(0x1007, [vec![0; 6], u16s(&[0, 0, 10])].concat()),
            record(0x100a, area_format(0, icv)),
            record(0x1066, gel),
            record(0x1034, vec![]),
        ]
    };
    let mut owned = bar_chart(true, None);
    let group = owned.iter().position(|r| r.0 == 0x1017).unwrap();
    owned[group] = record(0x1018, u16s(&[0]));
    let mut records = [bar([0xf9; 3], 10), bar([0x3f; 3], 10)].concat();
    for (id, format) in lines {
        records.extend([record(0x101c, u16s(&[*id])), record(0x1007, format.clone())]);
    }
    owned.splice(group + 1..group + 1, records);
    read(&as_records(&owned)).unwrap()
}

#[test]
fn a_stock_chart_has_its_high_low_lines_and_its_up_and_down_bars() {
    // Drop lines (id 0) come first in the group.
    let high_low = line_format(0, 0, 10);
    let raw = stock_chart(&[(0, line_format(0, 0, 8)), (1, high_low)]);
    let model = project(&raw, &palette(), &|_| None).unwrap();
    assert_eq!(model.series[0].line_group_index, Some(0));
    let decorations = model.line_group_decorations.unwrap();
    assert_eq!(decorations.len(), 1);
    let lines = decorations[0].hi_low_lines.as_ref().unwrap();
    assert_eq!(lines.color.as_deref(), Some("FF0000"));
    assert_eq!(lines.width_emu, Some(9525));
    let bars = decorations[0].up_down_bars.as_ref().unwrap();
    assert_eq!(bars.gap_width_percent, 120.0);
    assert_eq!(bars.up.fill_color.as_deref(), Some("F9F9F9"));
    assert_eq!(bars.down.fill_color.as_deref(), Some("3F3F3F"));
    assert_eq!(bars.up.line_color.as_deref(), Some("FF0000"));
    assert_eq!(bars.up.line_width_emu, Some(12700));

    // Drop lines alone are no high-low lines, and a group of bars has neither.
    let raw = stock_chart(&[(0, line_format(0, 0, 8))]);
    let model = project(&raw, &palette(), &|_| None).unwrap();
    assert_eq!(model.line_group_decorations.unwrap()[0].hi_low_lines, None);
    let raw = read(&as_records(&bar_chart(true, None))).unwrap();
    let model = project(&raw, &palette(), &|_| None).unwrap();
    assert_eq!(model.line_group_decorations, None);
}

/// A legend as Excel writes it: Legend with the byte 7, Pos with the size in
/// points, Frame, and CrtLayout12 with the docking type and the modes.
fn legend_chart(kind: u8, modes: u16, stale: bool) -> ooxml_common::chart::ChartModel {
    let (x, y, width, height) = (1866u32, 74u32, 267u32, 13u32);
    let place: Vec<u8> = [x, y, width, height]
        .iter()
        .flat_map(|v| v.to_le_bytes())
        .collect();
    let mut layout = u16s(&[0x089d, 0, 0, 0, 0, 0]);
    let checksum = x ^ y ^ width ^ height ^ u32::from(stale);
    layout.extend(checksum.to_le_bytes());
    layout.extend(u16s(&[u16::from(kind) << 1, modes, modes, modes, modes]));
    layout.extend(
        [0.25, 0.125, 0.75, 0.25]
            .iter()
            .flat_map(|v: &f64| v.to_le_bytes()),
    );
    layout.extend([0, 0]);
    let mut owned = bar_chart(true, None);
    let group = owned.iter().position(|r| r.0 == 0x1017).unwrap();
    let records = [
        record(0x1015, [place.clone(), vec![7, 1, 2, 0]].concat()),
        record(0x1033, vec![]),
        record(0x104f, [u16s(&[5, 1]), place].concat()),
        record(0x1032, u16s(&[0, 2])),
        record(0x1033, vec![]),
        record(0x1034, vec![]),
        record(0x089d, layout),
        record(0x1034, vec![]),
    ];
    owned.splice(group + 1..group + 1, records);
    let raw = read(&as_records(&owned)).unwrap();
    project(&raw, &palette(), &|_| None).unwrap()
}

#[test]
fn a_legend_stands_on_the_side_of_crt_layout12() {
    for (kind, side) in [(0, "b"), (1, "tr"), (2, "t"), (3, "r"), (4, "l")] {
        let docked = legend_chart(kind, 0, false);
        assert_eq!(docked.legend_pos.as_deref(), Some(side));
    }
    // A moved legend keeps its side; one in the corner takes no room at the top.
    for (kind, side) in [(0, "b"), (1, "r"), (4, "l")] {
        let moved = legend_chart(kind, 2, false);
        assert_eq!(moved.legend_pos.as_deref(), Some(side));
        let layout = moved.legend_manual_layout.unwrap();
        assert_eq!((layout.x, layout.y), (0.25, 0.125));
        assert_eq!((layout.w, layout.h), (Some(0.75), Some(0.25)));
        assert_eq!(layout.w_mode, "edge");
    }

    // With a wrong checksum the record is not valid.
    let stale = legend_chart(0, 2, true);
    assert_eq!(stale.legend_pos.as_deref(), Some("r"));
    assert_eq!(stale.legend_manual_layout, None);
}

/// ValueRange with the given flags: bounds, intervals and numCross.
fn value_range(values: [f64; 4], flags: u16) -> (u16, Vec<u8>) {
    let mut data: Vec<u8> = values.iter().flat_map(|v| v.to_le_bytes()).collect();
    data.extend([0; 8]);
    data.extend(u16s(&[flags]));
    record(0x101f, data)
}

/// The line of an axis or its gridlines: AxisLine and LineFormat.
fn axis_line(id: u16, lns: u16, flags: u16, icv: u16) -> [(u16, Vec<u8>); 2] {
    [
        record(0x1021, u16s(&[id])),
        record(0x1007, line_format(lns, flags, icv)),
    ]
}

/// `bar_chart` whose series hangs from a second axis group of lines with the
/// given records in its category axis and in its value axis.
fn second_axes_chart(
    categories: &[(u16, Vec<u8>)],
    values: &[(u16, Vec<u8>)],
) -> ooxml_common::chart::ChartModel {
    let mut owned = bar_chart(true, None);
    let title = |link: u16, text| {
        [
            record(0x1025, vec![0; 32]),
            record(0x1033, vec![]),
            record(0x1027, u16s(&[link, 0, 0])),
            record(0x100d, short_text(text)),
            record(0x1034, vec![]),
        ]
    };
    let axis = |kind: u16, records: &[(u16, Vec<u8>)]| {
        let mut axis = vec![
            record(0x101d, [u16s(&[kind]), vec![0; 16]].concat()),
            record(0x1033, vec![]),
        ];
        axis.extend(records.iter().cloned());
        axis.push(record(0x1034, vec![]));
        axis
    };
    let first = [axis(0, &[]), axis(1, &[]), title(2, "First").to_vec()].concat();
    let group = owned.iter().position(|r| r.0 == 0x1014).unwrap();
    owned.splice(group..group, first);
    let format = owned.iter().position(|r| r.0 == 0x1045).unwrap();
    owned[format].1 = u16s(&[1]);
    // Behind the group and the first AxisParent.
    let group = owned.iter().position(|r| r.0 == 0x1017).unwrap();
    let mut second = vec![record(0x1041, u16s(&[1; 9])), record(0x1033, vec![])];
    second.extend(axis(0, categories));
    second.extend(axis(1, values));
    second.extend(title(2, "Second"));
    second.extend([
        record(0x1014, [vec![0; 16], u16s(&[0, 1])].concat()),
        record(0x1033, vec![]),
        record(0x1018, u16s(&[0])),
        record(0x1034, vec![]),
        record(0x1034, vec![]),
    ]);
    owned.splice(group + 3..group + 3, second);
    project_formats(&owned, &|_| None)
}

#[test]
fn the_second_axis_group_has_axes_of_its_own() {
    let mut ticks = vec![0; 30];
    ticks[..3].copy_from_slice(&[1, 0, 2]);
    let categories = [
        &[record(0x1020, u16s(&[1, 1, 1, 1 | 2]))],
        &axis_line(0, 5, 0, 0x4d)[..],
    ]
    .concat();
    let values = [
        &[
            // An automatic maximum and minor interval, reversed, fMaxCross.
            value_range([2.0, 9.0, 4.0, 1.0], 2 | 8 | 0x10 | 0x40 | 0x80),
            record(0x104e, u16s(&[164])),
            record(0x101e, ticks),
        ],
        &axis_line(0, 0, 4, 10)[..],
        &axis_line(1, 1, 0, 10)[..],
    ]
    .concat();
    let model = second_axes_chart(&categories, &values);
    assert_eq!(model.series[0].use_secondary_axis, Some(true));

    let axis = model.secondary_val_axis.unwrap();
    assert_eq!((axis.min, axis.max), (Some(2.0), None));
    assert_eq!((axis.major_unit, axis.minor_unit), (Some(4.0), None));
    assert_eq!(axis.orientation.as_deref(), Some("maxMin"));
    // It stands at the last category.
    assert_eq!(axis.crosses.as_deref(), Some("max"));
    assert_eq!(axis.title.as_deref(), Some("Second"));
    assert_eq!(axis.format_code.as_deref(), Some("0.0\"x\""));
    assert_eq!(axis.major_tick_mark, "in");
    assert_eq!(axis.tick_label_pos.as_deref(), Some("high"));
    assert_eq!(axis.line_color.as_deref(), Some("FF0000"));
    assert!(axis.major_gridlines && !axis.minor_gridlines);
    assert_eq!(axis.major_gridline_dash.as_deref(), Some("dash"));
    assert!(!axis.hidden);

    let axis = model.secondary_cat_axis.unwrap();
    assert!(axis.hidden);
    assert_eq!(axis.crosses.as_deref(), Some("max"));
    assert_eq!(axis.title, None);

    // The first group keeps what its own records say.
    assert_eq!(model.val_axis_title.as_deref(), Some("First"));
    assert_eq!((model.val_min, model.val_axis_major_unit), (None, None));
    assert_eq!(model.val_axis_orientation, None);
    assert_eq!(model.val_axis_crosses, None);
    assert_eq!(model.val_axis_major_gridlines, Some(false));
    assert!(!model.val_axis_hidden && !model.cat_axis_hidden);
}

/// Excel's columns hang from the maximum where only the category axis is
/// deleted, and stand on the bottom where the value axis is deleted too.
#[test]
fn a_deleted_second_value_axis_states_no_crossing() {
    let deleted = axis_line(0, 5, 0, 0x4d);
    let crosses = |values: &[(u16, Vec<u8>)]| {
        let values = [&[value_range([0.0; 4], 0x1f | 0x80)], values].concat();
        let model = second_axes_chart(&deleted, &values);
        model.secondary_cat_axis.unwrap().crosses
    };
    assert_eq!(crosses(&[]).as_deref(), Some("max"));
    assert_eq!(crosses(&deleted), None);
}

#[test]
fn a_chart_with_one_axis_group_has_no_second_axes() {
    let model = category_axis_model(&[]);
    assert_eq!(model.secondary_val_axis, None);
    assert_eq!(model.secondary_cat_axis, None);
}

#[test]
fn an_axis_whose_line_is_not_displayed_is_deleted() {
    let hidden = |lns, flags| category_axis_model(&axis_line(0, lns, flags, 0x4d)).cat_axis_hidden;
    assert!(hidden(5, 0));
    // An axis without a line, and one with a line.
    assert!(!hidden(5, 4));
    assert!(!hidden(0, 0));
    assert!(!category_axis_model(&axis_line(1, 5, 0, 0x4d)).cat_axis_hidden);
}

#[test]
fn an_up_bar_with_only_a_fill_stated_keeps_the_automatic_outline() {
    let up = |properties: &str| {
        let mut raw = stock_chart(&[]);
        let format = &mut raw.groups[0].drop_bars[0].1;
        let xml = format!(
            r#"<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{properties}</a:spPr>"#
        );
        format.shape_xml.insert(0, xml);
        let model = project(&raw, &palette(), &|_| None).unwrap();
        let bars = model.line_group_decorations.unwrap().remove(0).up_down_bars;
        bars.unwrap().up
    };
    let fill = r#"<a:solidFill><a:srgbClr val="70AD47"/></a:solidFill>"#;
    let bar = up(fill);
    assert_eq!(bar.fill_color.as_deref(), Some("70AD47"));
    assert_eq!(bar.line_color.as_deref(), Some("FF0000"));
    assert_eq!(bar.line_width_emu, Some(12700));
    let bar = up("<a:noFill/>");
    assert_eq!((bar.fill_color, bar.fill_hidden), (None, Some(true)));
    assert_eq!(bar.line_color.as_deref(), Some("FF0000"));
    let bar = up(&format!("{fill}<a:ln><a:noFill/></a:ln>"));
    assert_eq!((bar.line_color, bar.line_hidden), (None, Some(true)));
}

/// `bar_chart` with ShtProps `flags` and the CrtLayout12A of Excel.
fn plot_layout(
    flags: u16,
    checksum: u32,
    target: u16,
    modes: [u16; 4],
) -> Option<ooxml_common::chart::ChartManualLayout> {
    let mut layout = u16s(&[0x08a7, 0, 0, 0, 0, 0]);
    layout.extend(checksum.to_le_bytes());
    layout.extend(u16s(&[target, 400, 800, 3000, 2000]));
    layout.extend(u16s(&modes));
    let values = [0.1, 0.2, 0.75, 0.5];
    layout.extend(values.iter().flat_map(|v: &f64| v.to_le_bytes()));
    layout.extend([0, 0]);
    let mut owned = bar_chart(true, None);
    let at = owned.iter().position(|r| r.0 == 0x1041).unwrap();
    owned.insert(at, record(0x1044, u16s(&[flags, 0])));
    let end = owned.len() - 2;
    owned.insert(end, record(0x08a7, layout));
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &palette(), &|_| None).unwrap();
    model.plot_area_manual_layout
}

#[test]
fn a_plot_area_takes_the_rectangle_of_crt_layout12a() {
    let layout = plot_layout(0x1b, 1, 1, [2, 2, 1, 1]).unwrap();
    assert_eq!(layout.layout_target.as_deref(), Some("inner"));
    assert_eq!((layout.x, layout.y), (0.1, 0.2));
    assert_eq!((layout.w, layout.h), (Some(0.75), Some(0.5)));
    assert_eq!([layout.x_mode, layout.w_mode], ["edge", "factor"]);
    let layout = plot_layout(0x1b, 1, 0, [2, 2, 0, 0]).unwrap();
    assert_eq!(layout.layout_target.as_deref(), Some("outer"));
    assert_eq!((layout.w, layout.h), (None, None));

    // Automatic, and a checksum that is wrong for the flags of ShtProps.
    assert_eq!(plot_layout(0x1b, 1, 1, [0; 4]), None);
    assert_eq!(plot_layout(0x1b, 0, 1, [2, 2, 1, 1]), None);
    assert!(plot_layout(0x0b, 0, 1, [2, 2, 1, 1]).is_some());
}

#[test]
fn a_moved_title_takes_the_place_of_crt_layout12() {
    let title = |modes: u16, dlp: u8, moved: u32| {
        // Pos holds the distance from the automatic place.
        let place = [-952i32, -19, 137, 21];
        let mut layout = u16s(&[0x089d, 0, 0, 0, 0, 0]);
        let checksum = (place[0] ^ place[1]) as u32 ^ moved;
        layout.extend(checksum.to_le_bytes());
        layout.extend(u16s(&[0, modes, modes, 0, 0]));
        layout.extend(
            [0.125f64, 0.25, 0.0, 0.0]
                .iter()
                .flat_map(|v| v.to_le_bytes()),
        );
        layout.extend([0, 0]);
        let place = place.iter().flat_map(|v| v.to_le_bytes()).collect();
        let mut text = vec![0; 32];
        text[28] = dlp;
        let mut owned = bar_chart(true, None);
        let at = owned.iter().position(|r| r.0 == 0x1041).unwrap();
        let records = [
            record(0x1025, text),
            record(0x1033, vec![]),
            record(0x104f, [u16s(&[2, 2]), place].concat()),
            record(0x1027, u16s(&[1, 0, 0])),
            record(0x100d, short_text("Title")),
            record(0x089d, layout),
            record(0x1034, vec![]),
        ];
        owned.splice(at..at, records);
        let model = project_formats(&owned, &|_| None);
        assert_eq!(model.title.as_deref(), Some("Title"));
        model.title_manual_layout
    };
    let layout = title(2, 0x0a, 1).unwrap();
    assert_eq!((layout.x, layout.y), (0.125, 0.25));
    assert_eq!([layout.x_mode, layout.y_mode], ["edge", "edge"]);
    assert_eq!((layout.w, layout.h), (None, None));
    assert_eq!(title(0, 0x0a, 1), None);
    // The checksum holds 1 only for dlp 0xA.
    assert_eq!(title(2, 0x0a, 0), None);
    assert_eq!(title(2, 0, 1), None);
    assert!(title(2, 0, 0).is_some());
}

/// Text.trot counts counterclockwise up to 90 and clockwise from 91.
#[test]
fn axis_titles_take_their_place_and_turn() {
    let model = |turn: u16| {
        let mut layout = u16s(&[0x089d, 0, 0, 0, 0, 0]);
        layout.extend((3u32 ^ 5 ^ 1).to_le_bytes());
        layout.extend(u16s(&[0, 2, 2, 0, 0]));
        let values = [0.125f64, 0.25, 0.0, 0.0];
        layout.extend(values.iter().flat_map(|v| v.to_le_bytes()));
        layout.extend([0, 0]);
        let place: Vec<u8> = [3i32, 5, 0, 0]
            .iter()
            .flat_map(|v| v.to_le_bytes())
            .collect();
        let mut text = vec![0; 32];
        text[28] = 0x0a;
        text[30..].copy_from_slice(&turn.to_le_bytes());
        let mut owned = formatted_chart([None, None]);
        let at = owned.iter().position(|r| r.0 == 0x1014).unwrap();
        let records = [
            record(0x1025, text),
            record(0x1033, vec![]),
            record(0x104f, [u16s(&[2, 2]), place].concat()),
            record(0x1027, u16s(&[3, 0, 0])),
            record(0x100d, short_text("Title")),
            record(0x089d, layout),
            record(0x1034, vec![]),
        ];
        owned.splice(at..at, records);
        let model = project_formats(&owned, &|_| None);
        assert_eq!(model.val_axis_title_rotation, None);
        assert!(model.val_axis_title_manual_layout.is_none());
        let layout = model.cat_axis_title_manual_layout.unwrap();
        assert_eq!((layout.x, layout.y), (0.125, 0.25));
        model.cat_axis_title_rotation
    };
    assert_eq!(model(0), Some(0));
    assert_eq!(model(90), Some(-5_400_000));
    assert_eq!(model(110), Some(1_200_000));
    assert_eq!(model(180), Some(5_400_000));
    assert_eq!(model(255), None);
}

/// Two workbook fonts: the first bold and red, the second italic.
fn two_fonts(index: u16) -> Option<super::super::styles::ChartFont> {
    Some(super::super::styles::ChartFont {
        name: format!("Face {index}"),
        size_twips: 200 + 20 * index,
        bold: index == 1,
        italic: index == 2,
        color: (index == 1).then(|| "#ff0000".into()),
    })
}

/// Excel draws the title of an axis in the FontX of its Text, and a title in
/// the Frame of its Text.
#[test]
fn titles_take_the_font_and_the_frame_of_their_text() {
    let mut owned = formatted_chart([None, None]);
    let at = owned.iter().position(|r| r.0 == 0x1065).unwrap() - 1;
    let text = |link: u16, font: u16, area: Option<Vec<u8>>| {
        let mut records = vec![
            record(0x1025, vec![0; 32]),
            record(0x1033, vec![]),
            record(0x1026, u16s(&[font])),
            record(0x1027, u16s(&[link, 0, 0])),
            record(0x100d, short_text("Text")),
        ];
        if let Some(area) = area {
            records.extend([
                record(0x1032, u16s(&[0, 0])),
                record(0x1033, vec![]),
                record(0x1007, line_format(0, 0, 10)),
                record(0x100a, area),
                record(0x1034, vec![]),
            ]);
        }
        records.push(record(0x1034, vec![]));
        records
    };
    let mut automatic = area_format(1, 10);
    automatic[8..10].copy_from_slice(&u16s(&[1]));
    owned.splice(
        at..at,
        [
            text(1, 2, Some(area_format(0, 10))),
            text(2, 1, None),
            text(3, 2, Some(automatic)),
        ]
        .concat(),
    );
    let resources = Palette {
        global_font: &two_fonts,
        global_font_count: 2,
        ..palette()
    };
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &resources, &|_| None).unwrap();
    assert_eq!(model.title_font_italic, Some(true));
    let frame = model.title_style.unwrap();
    assert_eq!(frame.fill_colors, Some(vec![Some("FF0000".into())]));
    assert_eq!(frame.line_colors, Some(vec![Some("FF0000".into())]));
    assert_eq!(model.val_axis_title_font_face.as_deref(), Some("Face 1"));
    assert_eq!(model.val_axis_title_font_bold, Some(true));
    assert_eq!(model.val_axis_title_font_size_hpt, Some(1100));
    assert_eq!(model.val_axis_title_font_color.as_deref(), Some("FF0000"));
    assert_eq!(model.val_axis_title_style, None);
    assert_eq!(model.cat_axis_title_font_italic, Some(true));
    assert_eq!(model.cat_axis_title_font_size_hpt, Some(1200));
}

/// A series area without a pattern is not painted in the automatic colour.
#[test]
fn a_series_without_a_fill_pattern_is_not_filled() {
    let mut owned = bar_chart(true, None);
    let at = owned.iter().position(|r| r.0 == 0x100a).unwrap();
    owned[at].1[8..10].copy_from_slice(&u16s(&[0]));
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &palette(), &|_| None).unwrap();
    let style = model.series[0].chartex_style.as_ref().unwrap();
    assert_eq!(style.fill_hidden, Some(true));
}

/// The text shapes on a chart: an anchor in 1/4000 of the chart area, the text
/// and its runs, a paragraph for each line.
#[test]
fn text_shapes_on_a_chart_are_its_text_boxes() {
    let mut owned = bar_chart(true, None);
    let mut anchor = u16s(&[0]);
    // The left edge is outside of the chart.
    for value in [-400i32, 1000, 1600, 2000] {
        anchor.extend(value.to_le_bytes());
    }
    // dxTextLeft 0 and WrapText none.
    let mut properties = u16s(&[0x81, 0, 0, 0x85, 2, 0]);
    let shape = [
        art(0xf00a, 0x0ca2, &[0; 8]),
        art(0xf00b, 0x0023, &std::mem::take(&mut properties)),
        art(0xf010, 0, &anchor),
        art(0xf011, 0, &[]),
    ]
    .concat();
    // Centred, at the bottom; nine characters and three runs.
    let text = u16s(&[2 << 1 | 3 << 4, 0, 0, 0, 0, 9, 24, 0, 0]);
    let runs = u16s(&[0, 1, 0, 0, 2, 2, 0, 0, 9, 0, 0, 0]);
    owned.splice(
        2..2,
        [
            record(0x00ec, art(0xf004, 0x000f, &shape)),
            record(0x005d, vec![0; 26]),
            record(0x00ec, art(0xf00d, 0, &[])),
            record(0x01b6, text),
            record(0x003c, b"\0Ab cd\nefg"[..10].to_vec()),
            record(0x003c, runs),
        ],
    );
    let resources = Palette {
        global_font: &two_fonts,
        global_font_count: 2,
        ..palette()
    };
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &resources, &|_| None).unwrap();
    let boxes = model.chart_text_boxes.unwrap();
    assert_eq!(boxes.len(), 1);
    let shape = &boxes[0];
    assert_eq!(
        (shape.x, shape.y, shape.w, shape.h),
        (-0.1, 0.25, 0.5, 0.25)
    );
    assert_eq!((shape.l_ins, shape.t_ins), (0, 45_720));
    assert_eq!(shape.wrap.as_deref(), Some("none"));
    assert_eq!(shape.vertical_anchor.as_deref(), Some("b"));
    let lines: Vec<Vec<_>> = shape
        .paragraphs
        .iter()
        .map(|line| {
            let runs = line.runs.iter();
            runs.map(|run| (run.text.as_str(), run.italic)).collect()
        })
        .collect();
    assert_eq!(
        lines,
        [
            vec![("Ab", Some(false)), (" cd", Some(true))],
            vec![("efg", Some(true))]
        ]
    );
    assert_eq!(shape.paragraphs[0].align.as_deref(), Some("ctr"));
    assert_eq!(shape.paragraphs[0].runs[0].color.as_deref(), Some("FF0000"));
}

/// A title of several formats has the font of its first run, not of FontX.
#[test]
fn a_title_with_formatting_runs_takes_the_font_of_the_first() {
    let mut owned = formatted_chart([None, None]);
    let at = owned.iter().position(|r| r.0 == 0x1065).unwrap() - 1;
    owned.splice(
        at..at,
        [
            record(0x1025, vec![0; 32]),
            record(0x1033, vec![]),
            record(0x1026, u16s(&[2])),
            record(0x1050, u16s(&[2, 0, 1, 2, 2])),
            record(0x1027, u16s(&[2, 0, 0])),
            record(0x100d, short_text("Text")),
            record(0x1034, vec![]),
        ],
    );
    let resources = Palette {
        global_font: &two_fonts,
        global_font_count: 2,
        ..palette()
    };
    let raw = read(&as_records(&owned)).unwrap();
    let model = project(&raw, &resources, &|_| None).unwrap();
    assert_eq!(model.val_axis_title_font_face.as_deref(), Some("Face 1"));
}

/// The model of a title in the given formatting runs.
fn titled(text: &str, runs: &[u16]) -> ooxml_common::chart::ChartModel {
    let mut owned = formatted_chart([None, None]);
    let at = owned.iter().position(|r| r.0 == 0x1065).unwrap() - 1;
    let count = (runs.len() / 2) as u16;
    owned.splice(
        at..at,
        [
            record(0x1025, vec![0; 32]),
            record(0x1033, vec![]),
            record(0x1026, u16s(&[2])),
            record(0x1050, u16s(&[&[count], runs].concat())),
            record(0x1027, u16s(&[1, 0, 0])),
            record(0x100d, short_text(text)),
            record(0x1034, vec![]),
        ],
    );
    let resources = Palette {
        global_font: &two_fonts,
        global_font_count: 2,
        ..palette()
    };
    let raw = read(&as_records(&owned)).unwrap();
    project(&raw, &resources, &|_| None).unwrap()
}

/// Excel draws a chart title in the font of each of its runs.
#[test]
fn a_chart_title_keeps_the_fonts_of_its_runs() {
    // The last run stands at the end of the text.
    let model = titled("One\nTwo", &[0, 1, 4, 2, 7, 0]);
    assert_eq!(model.title.as_deref(), Some("One\nTwo"));
    let runs = model.title_rich_runs.unwrap();
    let texts: Vec<_> = runs.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(texts, ["One", "\n", "Two"]);
    assert_eq!((runs[0].bold, runs[2].bold), (Some(true), Some(false)));
    assert_eq!(
        (runs[0].font_size_hpt, runs[2].font_size_hpt),
        (Some(1100), Some(1200))
    );
    // One font needs no runs.
    assert_eq!(titled("One", &[0, 1, 3, 0]).title_rich_runs, None);
}

/// A point whose area has no pattern shows its outline alone.
#[test]
fn a_point_without_a_fill_pattern_is_not_filled() {
    let mut owned = formatted_chart([None, None]);
    let first = owned.iter().position(|r| r.0 == 0x1006).unwrap();
    owned.splice(
        first..first,
        [
            record(0x1006, u16s(&[1, 0, 0, 0])),
            record(0x1033, vec![]),
            record(0x1007, line_format(0, 0, 10)),
            record(0x100a, area_format(0, 10)),
            record(0x1034, vec![]),
        ],
    );
    let points = |pattern: u16| {
        let mut owned = owned.clone();
        owned[first + 3].1[8..10].copy_from_slice(&u16s(&[pattern]));
        let model = project_formats(&owned, &|_| None);
        let series = model.series.into_iter().next().unwrap();
        (series.data_point_overrides, series.data_point_colors)
    };
    let (filled, colors) = points(1);
    assert!(filled.is_none() && colors.is_some());
    let (empty, colors) = points(0);
    let empty = empty.unwrap();
    assert_eq!((empty.len(), empty[0].idx), (1, 1));
    assert_eq!(empty[0].fill_hidden, Some(true));
    assert_eq!(empty[0].line_color.as_deref(), Some("FF0000"));
    assert!(colors.is_none());
}
