use super::*;
use ooxml_common::blip::SrcRect;
use std::collections::BTreeMap;
use std::io::{Cursor, Write};

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn relationships(list: &[(&str, &str, &str)]) -> String {
    let list: String = list
        .iter()
        .map(|(id, kind, target)| {
            format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
        })
        .collect();
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{list}</Relationships>"#
    )
}

type Pictures = BTreeMap<String, HeaderFooterPicture>;

/// The settings of a sheet with this odd header, and the pictures of these VML shapes.
fn load(header: &str, shapes: &str) -> (HeaderFooter, Pictures) {
    load_without(header, shapes, "", None)
}

/// In place of a missing part: the VML declares a hundred bytes.
const FALSE_SIZE: &str = "false size";

/// As [`load`], from an archive without the part `missing`, and with this limit for the
/// inflated bytes of a part.
fn load_without(
    header: &str,
    shapes: &str,
    missing: &str,
    limit: Option<u64>,
) -> (HeaderFooter, Pictures) {
    let vml = format!(
        r#"<xml xmlns:v="{VML_NS}" xmlns:o="urn:schemas-microsoft-com:office:office">{shapes}</xml>"#
    );
    let sheet_rels = relationships(&[("rId7", "vmlDrawing", "../drawings/vmlDrawing2.vml")]);
    let vml_rels = relationships(&[
        ("rId1", "image", "../media/image1.png"),
        ("rId2", "image", "../media/missing.png"),
        ("rId3", "oleObject", "../embeddings/object1.bin"),
    ]);
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (path, text) in [
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels.as_str()),
        ("xl/drawings/vmlDrawing2.vml", vml.as_str()),
        ("xl/drawings/_rels/vmlDrawing2.vml.rels", vml_rels.as_str()),
        ("xl/media/image1.png", "picture"),
        ("xl/embeddings/object1.bin", "object"),
    ]
    .into_iter()
    .filter(|(path, _)| *path != missing)
    {
        writer
            .start_file(path, zip::write::SimpleFileOptions::default())
            .expect("archive in memory");
        writer
            .write_all(text.as_bytes())
            .expect("archive in memory");
    }
    let mut data = writer.finish().expect("archive in memory").into_inner();
    if missing == FALSE_SIZE {
        let size = (vml.len() as u32).to_le_bytes();
        for at in 0..data.len() - 4 {
            if data[at..at + 4] == size {
                data[at..at + 4].copy_from_slice(&100u32.to_le_bytes());
            }
        }
    }
    let mut archive = XlsxZip::open_container(data, limit, None).expect("archive in memory");
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{REL}"><sheetData/><legacyDrawingHF r:id="rId7"/></worksheet>"#
    );
    let mut settings = HeaderFooter {
        odd_header: Some(header.to_string()),
        ..HeaderFooter::default()
    };
    let theme = ["#000000", "#FFFFFF", "#1F497D", "#EEECE1", "#4F81BD"].map(String::from);
    load_header_footer_resources(
        &mut archive,
        "worksheets/sheet1.xml",
        &sheet,
        &theme,
        &mut settings,
    );
    let pictures = settings
        .pictures_part
        .as_deref()
        .map(|part| header_footer_pictures(&mut archive, part))
        .unwrap_or_default();
    // Nothing of this may fail the rest of the package.
    archive.assert_healthy().expect("no limit is crossed");
    (settings, pictures.into_iter().collect())
}

fn shape(id: &str, style: &str, data: &str) -> String {
    format!(r#"<v:shape id="{id}" style="{style}"><v:imagedata {data}/></v:shape>"#)
}

const SIZE: &str = "position:absolute;width:60pt;height:0.5in";

#[test]
fn theme_codes_give_colours() {
    let colors: BTreeMap<_, _> = load("&L&K01+000a&k04-050b&K00FF00c&K99+000d&K04+0é0&K04", "")
        .0
        .theme_colors
        .into_iter()
        .collect();
    // Theme 1 is the dark text colour, as in a cell.
    assert_eq!(colors.get("01+000").map(String::as_str), Some("#000000"));
    assert!(colors.contains_key("04-050"));
    // Half as light, as the same tint gives a cell.
    let half = resolve_color(
        SpreadsheetColor::Argb([255, 0x4F, 0x81, 0xBD]),
        Some(-0.5),
        &[],
    );
    assert_eq!(colors.get("04-050"), half.as_ref());
    assert_eq!(colors.len(), 2);
    // A code that comes again adds nothing.
    assert_eq!(load("&L&K01+000a&C&K01+000b", "").0.theme_colors.len(), 1);
}

#[test]
fn shapes_of_the_sections_give_pictures() {
    let shapes = [
        shape(
            "LH",
            SIZE,
            r#"o:relid="rId1" cropleft="16384f" gain="19661f" blacklevel="22938f""#,
        ),
        shape("CFEVEN", SIZE, r#"o:relid="rId1" grayscale="t""#),
        shape(
            "RHFIRST",
            SIZE,
            r#"o:relid="rId1" gain="19661f" bilevel="t""#,
        ),
        // No section, no size, no part, no picture part.
        shape("_x0000_s1025", SIZE, r#"o:relid="rId1""#),
        shape("CH", "width:10pt", r#"o:relid="rId1""#),
        shape("LF", SIZE, r#"o:relid="rId2""#),
        shape("RF", SIZE, r#"o:relid="rId3""#),
    ]
    .concat();
    let (_, pictures) = load("&L&G", &shapes);
    assert_eq!(
        pictures.keys().collect::<Vec<_>>(),
        ["CFEVEN", "LH", "RHFIRST"]
    );
    let left = &pictures["LH"];
    assert_eq!(left.image_path, "xl/media/image1.png");
    assert_eq!(left.mime_type, "image/png");
    assert_eq!((left.width_pt, left.height_pt), (60.0, 36.0));
    assert_eq!(
        left.src_rect,
        Some(SrcRect {
            l: 0.25,
            ..SrcRect::default()
        })
    );
    assert!(matches!(
        left.blip_effects[..],
        [BlipEffect::Luminance { bright, contrast }]
            if (bright - 0.7).abs() < 1e-3 && (contrast + 0.7).abs() < 1e-3
    ));
    assert_eq!(pictures["CFEVEN"].blip_effects, [BlipEffect::Grayscale]);
    assert_eq!(pictures["RHFIRST"].blip_effects, []);
}

#[test]
fn only_a_text_with_the_code_names_the_part() {
    let shape = shape("LH", SIZE, r#"o:relid="rId1""#);
    assert_eq!(load("&LA &&G", &shape).0.pictures_part, None);
    assert_eq!(
        load("&LA &g", &shape).0.pictures_part.as_deref(),
        Some("xl/drawings/vmlDrawing2.vml")
    );
}

#[test]
fn a_part_that_cannot_be_read_gives_no_picture() {
    let picture = shape("LH", SIZE, r#"o:relid="rId1""#);
    assert_eq!(load("&L&G", &picture).1.len(), 1);
    for missing in [
        "xl/worksheets/_rels/sheet1.xml.rels",
        "xl/drawings/vmlDrawing2.vml",
        "xl/drawings/_rels/vmlDrawing2.vml.rels",
        "xl/media/image1.png",
    ] {
        let (settings, pictures) = load_without("&L&G&K01+000", &picture, missing, None);
        assert!(pictures.is_empty(), "{missing}");
        assert_eq!(settings.theme_colors.len(), 1);
    }
    assert!(load("&L&G", "<broken").1.is_empty());
}

/// [`load_without`] asserts that the package can still be read.
#[test]
fn a_part_beyond_a_limit_gives_no_picture() {
    let picture = shape("LH", SIZE, r#"o:relid="rId1""#);
    let count = |more: &str, limit| {
        let (_, pictures) = load_without("&L&G", &format!("{picture}{more}"), "", limit);
        pictures.len()
    };
    let deep = |levels| format!("{}{}", "<a>".repeat(levels), "</a>".repeat(levels));
    assert_eq!(count(&deep(255), None), 1);
    assert_eq!(count(&deep(256), None), 0);
    let blanks = " ".repeat(100_000);
    assert_eq!(count(&blanks, Some(200_000)), 1);
    assert_eq!(count(&blanks, Some(100_000)), 0);
    let bomb = format!("{picture}{}", " ".repeat(300_000));
    assert!(load_without("&L&G", &bomb, FALSE_SIZE, Some(200_000))
        .1
        .is_empty());
    assert_eq!(count(&" ".repeat(MAX_PICTURES_BYTES as usize), None), 0);
    assert_eq!(count(&"<a/>".repeat(MAX_PICTURES_NODES as usize), None), 0);
}
