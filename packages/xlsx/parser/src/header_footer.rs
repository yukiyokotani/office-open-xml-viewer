//! What the codes of a header or footer take from other parts: theme colours
//! and the pictures of `legacyDrawingHF` (ECMA-376 §18.3.1.46, §18.3.1.56).

use crate::types::{BlipEffect, HeaderFooter, HeaderFooterPicture};
use crate::{read_zip_string, resolve_zip_path, XlsxZip};
use ooxml_common::blip::mime_from_ext;
use ooxml_common::depth::parse_guarded;
use ooxml_common::ns::{attr_ns, is_x_ns, relationships};
use ooxml_common::rels::{parse_rels, TargetMode};
use ooxml_common::retained_package::FormatPackage;
use ooxml_common::spreadsheet_color::{resolve_color, SpreadsheetColor};
use ooxml_common::vml::{
    css_value, imagedata_crop, imagedata_image_part, length_pt, parse_vml_fraction,
    picture_luminance,
};
use std::collections::BTreeMap;

const VML_NS: &str = "urn:schemas-microsoft-com:vml";

/// Fill the colours and pictures that the texts name. Nothing is read for texts
/// without such codes, and a part that cannot be read gives no picture.
pub(crate) fn load_header_footer_resources(
    archive: &mut XlsxZip,
    sheet_path: &str, // e.g. "worksheets/sheet1.xml"
    sheet_xml: &str,
    theme_colors: &[String],
    settings: &mut HeaderFooter,
) {
    let texts = [
        &settings.odd_header,
        &settings.odd_footer,
        &settings.even_header,
        &settings.even_footer,
        &settings.first_header,
        &settings.first_footer,
    ];
    let codes = || {
        texts
            .iter()
            .filter_map(|text| text.as_deref())
            // `&&` is an ampersand and begins no code.
            .flat_map(|text| text.split("&&").flat_map(|part| part.split('&').skip(1)))
    };
    settings.theme_colors = codes()
        .filter_map(|code| theme_color(code, theme_colors))
        .collect();
    if codes().any(|code| code.starts_with(['G', 'g'])) {
        settings.pictures = pictures(archive, sheet_path, sheet_xml).unwrap_or_default();
    }
}

/// `KTTSNNN`: two digits of the theme colour, the sign of the tint and three
/// digits of it, read as hundredths (preliminary).
fn theme_color(code: &str, theme_colors: &[String]) -> Option<(String, String)> {
    let value = code.strip_prefix(['K', 'k'])?.get(..6)?;
    let (theme, tint) = value.split_at_checked(2)?;
    let digits = tint.strip_prefix(['+', '-'])?;
    if !theme
        .bytes()
        .chain(digits.bytes())
        .all(|b| b.is_ascii_digit())
    {
        return None;
    }
    let color = resolve_color(
        SpreadsheetColor::Theme(theme.parse().ok()?),
        Some(tint.parse::<f64>().ok()? / 100.0),
        theme_colors,
    )?;
    Some((value.to_string(), color))
}

fn pictures(
    archive: &mut XlsxZip,
    sheet_path: &str,
    sheet_xml: &str,
) -> Option<BTreeMap<String, HeaderFooterPicture>> {
    let sheet = parse_guarded(sheet_xml).ok()?;
    let legacy = sheet.root_element().children().find(|node| {
        node.tag_name().name() == "legacyDrawingHF" && is_x_ns(node.tag_name().namespace())
    })?;
    let id = attr_ns(
        &legacy,
        relationships::TRANSITIONAL,
        relationships::STRICT,
        "id",
    )?;
    let sheet_part = format!("xl/{sheet_path}");
    let rels = parse_rels(&read_zip_string(archive, &rels_part(&sheet_part)?).ok()?);
    let target = rels
        .get(id)
        .filter(|rel| rel.mode == TargetMode::Internal)?;
    let vml_part = resolve_zip_path(&sheet_part, &target.target);
    let vml_xml = read_zip_string(archive, &vml_part).ok()?;
    let vml = parse_guarded(&vml_xml).ok()?;
    let vml_rels = parse_rels(&read_zip_string(archive, &rels_part(&vml_part)?).ok()?);
    let mut pictures = BTreeMap::new();
    for shape in vml
        .descendants()
        .filter(|node| node.has_tag_name((VML_NS, "shape")))
    {
        let Some(id) = shape
            .attribute("id")
            .map(str::to_ascii_uppercase)
            .filter(|id| is_section(id))
        else {
            continue;
        };
        let Some(data) = shape
            .children()
            .find(|node| node.has_tag_name((VML_NS, "imagedata")))
        else {
            continue;
        };
        let style = shape.attribute("style").unwrap_or_default();
        let size = |name| {
            css_value(style, name)
                .and_then(length_pt)
                .filter(|size| size.is_finite() && *size > 0.0)
        };
        let (Some(width_pt), Some(height_pt), Some(image_path)) = (
            size("width"),
            size("height"),
            imagedata_image_part(data, &vml_rels, &vml_part),
        ) else {
            continue;
        };
        let mime_type = mime_from_ext(&image_path);
        if !mime_type.starts_with("image/") || archive.index_for_name(&image_path).is_none() {
            continue;
        }
        pictures.insert(
            id,
            HeaderFooterPicture {
                mime_type: mime_type.to_string(),
                image_path,
                width_pt,
                height_pt,
                src_rect: imagedata_crop(data),
                blip_effects: effects(data),
            },
        );
    }
    Some(pictures)
}

/// `worksheets/_rels/sheet1.xml.rels` of `worksheets/sheet1.xml`.
fn rels_part(part: &str) -> Option<String> {
    let (folder, file) = part.rsplit_once('/')?;
    Some(format!("{folder}/_rels/{file}.rels"))
}

fn is_section(id: &str) -> bool {
    let Some(rest) = id.strip_prefix(['L', 'C', 'R']) else {
        return false;
    };
    let Some(pages) = rest.strip_prefix(['H', 'F']) else {
        return false;
    };
    matches!(pages, "" | "EVEN" | "FIRST")
}

/// The effects whose rule is known, as in a DOCX: `gamma`, `bilevel` and
/// `chromakey` are not painted, and as the order of the effects is unknown,
/// luminance counts only without any other.
fn effects(data: roxmltree::Node) -> Vec<BlipEffect> {
    if matches!(
        data.attribute("grayscale"),
        Some("t" | "true" | "1" | "True" | "T")
    ) {
        return vec![BlipEffect::Grayscale];
    }
    if ["gamma", "bilevel", "chromakey"]
        .iter()
        .any(|name| data.has_attribute(*name))
    {
        return Vec::new();
    }
    let fraction = |name, default| {
        data.attribute(name)
            .map_or(Some(default), parse_vml_fraction)
            .filter(|value| value.is_finite())
    };
    fraction("gain", 1.0)
        .zip(fraction("blacklevel", 0.0))
        .and_then(|(gain, blacklevel)| picture_luminance(gain, blacklevel))
        .into_iter()
        .collect()
}

#[cfg(test)]
mod tests;
