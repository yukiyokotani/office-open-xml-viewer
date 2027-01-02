//! What the codes of a header or footer take from other parts: theme colours
//! and the pictures of `legacyDrawingHF` (ECMA-376 §18.3.1.46, §18.3.1.56).

use crate::ole_object::{legacy_vml_part, part_rels};
use crate::types::{BlipEffect, HeaderFooter, SrcRect};
use crate::{resolve_zip_path, XlsxZip};
use ooxml_common::blip::mime_from_ext;
use ooxml_common::depth::{parse_guarded, parse_optional};
use ooxml_common::rels::{parse_rels_document, TargetMode};
use ooxml_common::retained_package::FormatPackage;
use ooxml_common::spreadsheet_color::{resolve_color, SpreadsheetColor};
use ooxml_common::vml::{
    css_value, imagedata_crop, imagedata_rel_id, length_pt, parse_vml_fraction, picture_luminance,
};
use serde::Serialize;

const VML_NS: &str = "urn:schemas-microsoft-com:vml";
/// Limits of a part with pictures, which holds at most 18 shapes that count.
const MAX_PICTURES_BYTES: u64 = 16 * 1024 * 1024;
const MAX_PICTURES_NODES: u32 = 1 << 20;

/// A picture of a header or footer. Its place follows from the text, not from its
/// shape.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct HeaderFooterPicture {
    image_path: String,
    mime_type: String,
    width_pt: f64,
    height_pt: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    src_rect: Option<SrcRect>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    blip_effects: Vec<BlipEffect>,
}

/// Fill the colours that the texts name, and the part of their pictures. That part is
/// not read here: most workbooks are never printed, and sheets may share a large one.
pub(crate) fn load_header_footer_resources(
    archive: &mut XlsxZip,
    sheet_path: &str, // e.g. "worksheets/sheet1.xml"
    sheet_xml: &str,
    theme_colors: &[String],
    settings: &mut HeaderFooter,
) {
    let mut wants_pictures = false;
    for text in [
        &settings.odd_header,
        &settings.odd_footer,
        &settings.even_header,
        &settings.even_footer,
        &settings.first_header,
        &settings.first_footer,
    ]
    .into_iter()
    .flatten()
    {
        // `&&` is an ampersand and begins no code.
        for part in text.split("&&") {
            for code in part.split('&').skip(1) {
                wants_pictures |= code.starts_with(['G', 'g']);
                if let Some(color) = theme_color(code, theme_colors) {
                    if !settings.theme_colors.contains(&color) {
                        settings.theme_colors.push(color);
                    }
                }
            }
        }
    }
    if wants_pictures {
        let sheet_part = format!("xl/{sheet_path}");
        let sheet_rels = part_rels(archive, &sheet_part);
        settings.pictures_part = parse_guarded(sheet_xml)
            .ok()
            .and_then(|sheet| legacy_vml_part(&sheet, "legacyDrawingHF", &sheet_rels, &sheet_part));
    }
}

/// `KTTSNNN` (§18.3.1.46): two digits of the theme colour, the sign of the tint and
/// three digits of it, in per cent.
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

/// The pictures of a `legacyDrawingHF` part (§18.3.1.56) by the id of their shape: `L`,
/// `C` or `R` for the section, `H` or `F` for header or footer, and nothing, `EVEN` or
/// `FIRST`. Whatever keeps the part from being read, the limits of the package
/// included, gives no picture and no error.
pub(crate) fn header_footer_pictures(
    archive: &mut XlsxZip,
    vml_part: &str,
) -> Vec<(String, HeaderFooterPicture)> {
    pictures(archive, vml_part).unwrap_or_default()
}

/// The text of a part, unless it crosses a limit: then no limit is reported, as that
/// would fail the whole package. No more is read than the size that the part declares.
fn optional_part(archive: &mut XlsxZip, path: &str) -> Option<String> {
    let operation = archive.operation().ok()?;
    let (_, size) = operation.open_optional_entry(path)?;
    if size > MAX_PICTURES_BYTES {
        return None;
    }
    String::from_utf8(operation.read_head(path, size as usize).ok()?).ok()
}

fn pictures(archive: &mut XlsxZip, vml_part: &str) -> Option<Vec<(String, HeaderFooterPicture)>> {
    let (folder, file) = vml_part.rsplit_once('/')?;
    let rels_xml = optional_part(archive, &format!("{folder}/_rels/{file}.rels"))?;
    let rels = parse_optional(&rels_xml, MAX_PICTURES_NODES)?;
    let vml_rels = parse_rels_document(&rels);
    let vml_xml = optional_part(archive, vml_part)?;
    let vml = parse_optional(&vml_xml, MAX_PICTURES_NODES)?;
    let mut pictures = Vec::new();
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
        let (Some(width_pt), Some(height_pt), Some(target)) = (
            size("width"),
            size("height"),
            imagedata_rel_id(data)
                .and_then(|id| vml_rels.get(id))
                .filter(|rel| rel.mode == TargetMode::Internal),
        ) else {
            continue;
        };
        let image_path = resolve_zip_path(vml_part, &target.target);
        let mime_type = mime_from_ext(&image_path);
        if !mime_type.starts_with("image/") || archive.index_for_name(&image_path).is_none() {
            continue;
        }
        // Ids are unique, so the first shape of a section counts.
        if pictures.iter().any(|(other, _)| *other == id) {
            continue;
        }
        pictures.push((
            id,
            HeaderFooterPicture {
                mime_type: mime_type.to_string(),
                image_path,
                width_pt,
                height_pt,
                src_rect: imagedata_crop(data),
                blip_effects: effects(data),
            },
        ));
    }
    Some(pictures)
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

/// The effects that are painted: grayscale or luminance. `gamma`, `bilevel` and
/// `chromakey` are not, and as the order of the effects is unknown, luminance
/// counts only without them.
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
