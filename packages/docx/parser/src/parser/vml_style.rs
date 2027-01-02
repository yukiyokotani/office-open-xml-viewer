//! Values of VML attributes and of the VML `style` list: lengths, colours,
//! strokes, fills, insets and text paths.
use super::*;

pub(super) fn vml_decoration_attr<'a>(
    shape: roxmltree::Node<'a, '_>,
    definition: Option<roxmltree::Node<'a, '_>>,
    element: &str,
    name: &str,
) -> Option<&'a str> {
    vml_direct_child(shape, element)
        .and_then(|n| n.attributes().find(|a| a.name() == name).map(|a| a.value()))
        .or_else(|| {
            definition
                .and_then(|n| vml_direct_child(n, element))
                .and_then(|n| n.attributes().find(|a| a.name() == name).map(|a| a.value()))
        })
}

pub(super) struct ResolvedVmlStroke {
    pub(super) color: Option<String>,
    pub(super) width_pt: f64,
    pub(super) dash: Option<String>,
    pub(super) cap: Option<String>,
    pub(super) head_end: Option<LineEnd>,
    pub(super) tail_end: Option<LineEnd>,
}

pub(super) struct ResolvedVmlFill {
    pub(super) fill: Option<ShapeFill>,
    pub(super) opacity: Option<f64>,
    pub(super) incomplete: bool,
}

/// Resolve the Part 4 §19.1.2.19/§19.1.2.21 stroke cascade as one cohesive
/// value. Instance properties override the referenced shapetype; within either
/// layer a direct `<v:stroke>` child overrides the element attributes.
pub(super) fn resolve_vml_stroke(
    shape: roxmltree::Node,
    shape_type: Option<roxmltree::Node>,
) -> ResolvedVmlStroke {
    let shape_stroke = vml_direct_child(shape, "stroke");
    let type_stroke = shape_type.and_then(|node| vml_direct_child(node, "stroke"));
    let type_enabled = type_stroke
        .and_then(|node| node.attribute("on"))
        .and_then(parse_vml_true_false)
        .or_else(|| {
            shape_type
                .and_then(|node| node.attribute("stroked"))
                .and_then(parse_vml_true_false)
        })
        .unwrap_or(true);
    let enabled = shape_stroke
        .and_then(|node| node.attribute("on"))
        .and_then(parse_vml_true_false)
        .or_else(|| shape.attribute("stroked").and_then(parse_vml_true_false))
        .unwrap_or(type_enabled);

    let color = enabled.then(|| {
        shape_stroke
            .and_then(|node| node.attribute("color"))
            .and_then(vml_color_hex6)
            .or_else(|| shape.attribute("strokecolor").and_then(vml_color_hex6))
            .or_else(|| {
                type_stroke
                    .and_then(|node| node.attribute("color"))
                    .and_then(vml_color_hex6)
            })
            .or_else(|| {
                shape_type
                    .and_then(|node| node.attribute("strokecolor"))
                    .and_then(vml_color_hex6)
            })
            .unwrap_or_else(|| "000000".to_string())
    });
    let width_pt = if enabled {
        shape_stroke
            .and_then(|node| node.attribute("weight"))
            .and_then(parse_vml_stroke_weight_pt)
            .or_else(|| {
                shape
                    .attribute("strokeweight")
                    .and_then(parse_vml_stroke_weight_pt)
            })
            .or_else(|| {
                type_stroke
                    .and_then(|node| node.attribute("weight"))
                    .and_then(parse_vml_stroke_weight_pt)
            })
            .or_else(|| {
                shape_type
                    .and_then(|node| node.attribute("strokeweight"))
                    .and_then(parse_vml_stroke_weight_pt)
            })
            .unwrap_or(1.0)
    } else {
        0.0
    };
    let dash = enabled
        .then(|| {
            shape_stroke
                .and_then(|node| node.attribute("dashstyle"))
                .or_else(|| type_stroke.and_then(|node| node.attribute("dashstyle")))
                .and_then(normalize_vml_dashstyle)
        })
        .flatten();
    let cap = enabled
        .then(|| {
            shape_stroke
                .and_then(|node| node.attribute("endcap"))
                .or_else(|| type_stroke.and_then(|node| node.attribute("endcap")))
                .and_then(|value| match value.to_ascii_lowercase().as_str() {
                    "round" => Some("round".to_string()),
                    "square" => Some("square".to_string()),
                    "flat" => Some("butt".to_string()),
                    _ => None,
                })
        })
        .flatten();
    let head_end = parse_vml_line_end(
        shape,
        shape_type,
        "startarrow",
        "startarrowwidth",
        "startarrowlength",
    );
    let tail_end = parse_vml_line_end(
        shape,
        shape_type,
        "endarrow",
        "endarrowwidth",
        "endarrowlength",
    );

    // Part 4 §19.1.2.21: opacity is independent of fill opacity. Retain
    // RRGGBBAA, the shared color contract used by layout, strokes and arrows.
    let opacity = shape_stroke
        .and_then(|n| n.attribute("opacity"))
        .or_else(|| type_stroke.and_then(|n| n.attribute("opacity")))
        .and_then(parse_vml_opacity);
    let color = color.map(|color| vml_color_alpha(color, opacity));
    ResolvedVmlStroke {
        color,
        width_pt,
        dash,
        cap,
        head_end,
        tail_end,
    }
}

pub(super) fn vml_color_alpha(color: String, opacity: Option<f64>) -> String {
    match opacity.filter(|a| a.is_finite() && *a < 1.0) {
        Some(a) => format!("{color}{:02x}", (a.clamp(0.0, 1.0) * 255.0).round() as u8),
        None => color,
    }
}

/// VML ST_TrueFalse accepts the long, short, and numeric spellings.
pub(super) fn parse_vml_true_false(raw: &str) -> Option<bool> {
    match raw.trim().to_ascii_lowercase().as_str() {
        "t" | "true" | "1" => Some(true),
        "f" | "false" | "0" => Some(false),
        _ => None,
    }
}

/// Part 4 §19.1.2.19 `strokeweight`: explicit CSS units convert normally, but
/// a bare number is EMU (not points). The caller supplies the specified 1pt
/// default when no valid value is present.
pub(super) fn parse_vml_stroke_weight_pt(raw: &str) -> Option<f64> {
    let value = raw.trim().to_ascii_lowercase();
    let has_unit = ["pt", "in", "cm", "mm", "pc", "px"]
        .iter()
        .any(|unit| value.ends_with(unit));
    if has_unit {
        parse_vml_length_pt(&value)
    } else {
        value.parse::<f64>().ok().map(|emu| emu / 12700.0)
    }
}

/// Normalize Part 4 §19.1.2.21 VML symbolic dash names onto the shared
/// DrawingML preset vocabulary. Numeric custom patterns remain textual and are
/// interpreted by core's shape-stroke resolver, which applies the Part 4
/// pair/discard grammar.
pub(super) fn normalize_vml_dashstyle(raw: &str) -> Option<String> {
    let value = raw.trim();
    if value.is_empty() || value.eq_ignore_ascii_case("solid") {
        return None;
    }
    let preset = match value.to_ascii_lowercase().as_str() {
        "shortdash" => "sysDash",
        "shortdot" => "sysDot",
        "shortdashdot" => "sysDashDot",
        "shortdashdotdot" => "sysDashDotDot",
        "dot" => "dot",
        "dash" => "dash",
        "longdash" => "lgDash",
        "dashdot" => "dashDot",
        "longdashdot" => "lgDashDot",
        "longdashdotdot" => "lgDashDotDot",
        _ => return Some(value.to_string()),
    };
    Some(preset.to_string())
}

/// Convert one VML length to points. VML coordinates commonly use points and
/// inches in the same document (`from="…pt"`, `to="6in"`), while a bare number
/// in a WordprocessingML `<w:pict>` is interpreted as points.
pub(super) fn parse_vml_length_pt(value: &str) -> Option<f64> {
    VmlStyleCoordinates::Points.length(value)
}

// ECMA-376 Part 4 §§19.1.2.7/.19 define the parent coordinate space.
// Documented Office behavior, MS-OE376 §2.1.1692(fff), incorporated by
// §§2.1.1698/.1707/.1710: ignore unit suffixes on grouped left/top,
// margin-left/margin-top and width/height. Only these six CSS properties use
// this context; root/standalone boxes and physical decoration lengths retain
// point conversion. Combine offsets before the parent transform scales them.
#[derive(Clone, Copy)]
pub(super) enum VmlStyleCoordinates {
    Points,
    Parent,
}

impl VmlStyleCoordinates {
    pub(super) fn for_node(node: roxmltree::Node) -> Self {
        if node
            .parent()
            .is_some_and(|parent| parent.has_tag_name(("urn:schemas-microsoft-com:vml", "group")))
        {
            Self::Parent
        } else {
            Self::Points
        }
    }

    pub(super) fn css_length(self, style: &str, property: &str) -> Option<f64> {
        vml_css_str(style, property).and_then(|value| self.length(value))
    }

    pub(super) fn offset(self, style: &str, leading_property: &str, margin_property: &str) -> f64 {
        self.css_length(style, leading_property).unwrap_or(0.0)
            + self.css_length(style, margin_property).unwrap_or(0.0)
    }

    fn length(self, value: &str) -> Option<f64> {
        let value = value.trim().to_ascii_lowercase();
        let (number, scale) = if let Some(number) = value.strip_suffix("pt") {
            (number, 1.0)
        } else if let Some(number) = value.strip_suffix("in") {
            (number, 72.0)
        } else if let Some(number) = value.strip_suffix("cm") {
            (number, 72.0 / 2.54)
        } else if let Some(number) = value.strip_suffix("mm") {
            (number, 72.0 / 25.4)
        } else if let Some(number) = value.strip_suffix("pc") {
            (number, 12.0)
        } else if let Some(number) = value.strip_suffix("px") {
            (number, 72.0 / 96.0)
        } else if matches!(self, Self::Parent) {
            // CSS relative length units are also ignored inside a group;
            // resolving em/ex against a font would invent a physical scale.
            (
                value
                    .strip_suffix("em")
                    .or_else(|| value.strip_suffix("ex"))
                    .unwrap_or(&value),
                1.0,
            )
        } else {
            (value.as_str(), 1.0)
        };
        let scale = match self {
            Self::Points => scale,
            Self::Parent => 1.0,
        };
        number.trim().parse::<f64>().ok().map(|n| n * scale)
    }
}

fn parse_vml_textbox_inset(raw: &str, defaults: [f64; 4]) -> Option<[f64; 4]> {
    fn push_value(result: &mut [f64; 4], index: &mut usize, part: &str) -> Option<()> {
        if *index >= result.len() {
            return None;
        }
        result[*index] = parse_vml_length_pt(part).filter(|value| value.is_finite())?;
        *index += 1;
        Some(())
    }

    let mut result = defaults;
    let mut index = 0;

    if raw.contains(',') {
        for comma_part in raw.split(',') {
            let mut found_value = false;
            for part in comma_part.split_ascii_whitespace() {
                found_value = true;
                push_value(&mut result, &mut index, part)?;
            }
            if !found_value {
                if index >= result.len() {
                    return None;
                }
                index += 1;
            }
        }
    } else {
        for part in raw.split_ascii_whitespace() {
            push_value(&mut result, &mut index, part)?;
        }
    }
    Some(result)
}

/// ECMA-376 Part 4 §19.1.2.22 `v:textbox@inset` names the physical left,
/// top, right, and bottom text margins. Values may be comma- or space-separated;
/// omitted components retain their normative 0.1in/0.05in defaults.
/// [MS-OE376] §2.1.1713(f),(i) records that Word always uses the authored
/// `inset` and does not support `insetmode`, so the DOCX parser deliberately
/// ignores `o:insetmode` instead of inventing auto-calculated margins.
pub(super) fn vml_textbox_insets(text_box: Option<roxmltree::Node>) -> [f64; 4] {
    const DEFAULTS: [f64; 4] = [7.2, 3.6, 7.2, 3.6];
    let Some(text_box) = text_box else {
        return DEFAULTS;
    };
    let Some(raw) = text_box
        .attributes()
        .find(|attribute| attribute.name() == "inset")
        .map(|attribute| attribute.value())
    else {
        return DEFAULTS;
    };
    parse_vml_textbox_inset(raw, DEFAULTS).unwrap_or(DEFAULTS)
}

/// ECMA-376 Part 4 §19.1.2.22 defines the legacy VML textbox
/// `style:layout-flow` vocabulary. Normalize its vertical values to the
/// DrawingML `bodyPr@vert` vocabulary already consumed by the DOCX layout
/// pipeline. Word writes `layout-flow:vertical` in the VML fallback paired
/// with `<wps:bodyPr vert="vert">`, so these two representations must produce
/// the same all-glyphs-rotated text layout. The ideographic value has the
/// corresponding `eaVert` semantics; horizontal values retain the default.
pub(super) fn vml_textbox_text_vert(text_box: Option<roxmltree::Node>) -> Option<String> {
    let style = text_box?.attribute("style")?;
    let layout_flow = vml_css_str(style, "layout-flow")?;
    if layout_flow.eq_ignore_ascii_case("vertical") {
        Some("vert".to_string())
    } else if layout_flow.eq_ignore_ascii_case("vertical-ideographic") {
        Some("eaVert".to_string())
    } else {
        None
    }
}

/// Parse VML's `x,y` point-pair grammar used by `<v:line from/to>`.
pub(super) fn parse_vml_point_pt(value: &str) -> Option<(f64, f64)> {
    let mut parts = value.split(',');
    let x = parse_vml_length_pt(parts.next()?)?;
    let y = parse_vml_length_pt(parts.next()?)?;
    if parts.next().is_some() {
        return None;
    }
    Some((x, y))
}

/// Convert VML `<v:stroke startarrow/endarrow>` to the DrawingML-compatible
/// line-end contract used by the shared renderer.
fn parse_vml_line_end(
    shape: roxmltree::Node,
    definition: Option<roxmltree::Node>,
    type_attr: &str,
    width_attr: &str,
    length_attr: &str,
) -> Option<LineEnd> {
    // All three arrow properties cascade independently, including a local
    // width/length override when the arrow type belongs to the shapetype.
    let property = |name| vml_decoration_attr(shape, definition, "stroke", name);
    let r#type = match property(type_attr)?.trim().to_ascii_lowercase().as_str() {
        "none" => return None,
        "block" => "triangle",
        "classic" => "stealth",
        "diamond" => "diamond",
        "oval" => "oval",
        "open" => "arrow",
        _ => return None,
    };
    let w = match property(width_attr).unwrap_or("medium").trim() {
        "narrow" | "sm" => "sm",
        "wide" | "lg" => "lg",
        _ => "med",
    };
    let len = match property(length_attr).unwrap_or("medium").trim() {
        "short" | "sm" => "sm",
        "long" | "lg" => "lg",
        _ => "med",
    };
    Some(LineEnd {
        r#type: r#type.to_string(),
        w: w.to_string(),
        len: len.to_string(),
    })
}

/// Read a length from a VML CSS `style` string (ECMA-376 Part 4 §19.1.2.19
/// "style" — a semicolon-delimited `name:value` list) and convert it to points.
/// Property match is case-insensitive per the CSS2 grammar.
pub(super) fn vml_css_length_pt(style: &str, prop: &str) -> Option<f64> {
    vml_css_str(style, prop).and_then(parse_vml_length_pt)
}

/// The style property `rotation` in degrees clockwise, 0 when absent
/// (§19.1.2.19). Word writes a turn that is not a whole number of degrees
/// with the suffix `fd`, in 1/65536 degree.
pub(super) fn vml_css_rotation_deg(style: &str) -> f64 {
    let Some(raw) = vml_css_str(style, "rotation") else {
        return 0.0;
    };
    match raw.strip_suffix("fd") {
        Some(fixed) => fixed.trim().parse::<f64>().map_or(0.0, |n| n / 65536.0),
        None => parse_vml_length_pt(raw).unwrap_or(0.0),
    }
}

/// Return the last authored declaration for a VML style property. VML uses a
/// CSS declaration list, and Word follows the CSS cascade for duplicates:
/// MS-OE376 §2.1.1692(eee) ignores every declaration except the last one.
pub(super) fn vml_css_str<'a>(style: &'a str, prop: &str) -> Option<&'a str> {
    for decl in style.split(';').rev() {
        let mut kv = decl.splitn(2, ':');
        let k = kv.next()?.trim();
        let v = match kv.next() {
            Some(v) => v.trim(),
            None => continue,
        };
        if k.eq_ignore_ascii_case(prop) {
            return Some(v);
        }
    }
    None
}

/// Resolve a VML color value (ECMA-376 Part 4 §19.1.2 — `fillcolor` /
/// `strokecolor`, or a CSS color word) to the renderer's 6-hex form WITHOUT a
/// leading `#`. Accepts `#rrggbb` / `rrggbb` hex, the forms Office adds in
/// MS-OI29500 §2.1.1893 — `#rgb` (d), `rgb(r,g,b)` (b) and the system palette
/// entries (a) — and the CSS/VML named colors (`silver`, `black`, `red`, …)
/// resolved through the shared `ooxml_common::theme::preset_color` table.
/// `None` for an unrecognized value.
///
/// Part 4 §20.1.2.3 ST_ColorType: "An optional index can be stored in square
/// brackets following the color and a space" (Word writes e.g.
/// `#4f81bd [3204]`). The index is application palette metadata; the colour
/// before it is the value.
pub(super) fn vml_color_hex6(c: &str) -> Option<String> {
    let c = match c.trim().rsplit_once(' ') {
        Some((color, index)) if index.starts_with('[') && index.ends_with(']') => color,
        _ => c,
    };
    let c = c.trim();
    let is_hex = |s: &str| s.chars().all(|ch| ch.is_ascii_hexdigit());
    if let Some(short) = c.strip_prefix('#').filter(|s| s.len() == 3 && is_hex(s)) {
        return Some(
            short
                .chars()
                .flat_map(|digit| [digit.to_ascii_lowercase(); 2])
                .collect(),
        );
    }
    let s = c.trim_start_matches('#').trim();
    if s.len() == 6 && is_hex(s) {
        return Some(s.to_ascii_lowercase());
    }
    let lower = s.to_ascii_lowercase();
    if let Some(channels) = lower
        .strip_prefix("rgb(")
        .and_then(|rest| rest.strip_suffix(')'))
    {
        let channels = channels
            .split(',')
            .map(|channel| channel.trim().parse::<u8>().ok())
            .collect::<Option<Vec<_>>>()?;
        let [red, green, blue] = channels[..] else {
            return None;
        };
        return Some(format!("{red:02x}{green:02x}{blue:02x}"));
    }
    // Colour names are matched without regard to case.
    vml_system_color(&lower)
        .map(str::to_string)
        .or_else(|| ooxml_common::theme::preset_color(s))
        .or_else(|| ooxml_common::theme::preset_color(&lower))
        .map(|hex| hex.to_ascii_lowercase())
}

/// The palette entries of MS-OI29500 §2.1.1893(a), by lower-case name. The
/// value belongs to the desktop of whoever opens the file; these are the
/// defaults of Windows 10 and 11.
fn vml_system_color(name: &str) -> Option<&'static str> {
    Some(match name {
        "window" | "highlighttext" | "buttonhighlight" | "threedhighlight" => "ffffff",
        "windowtext"
        | "captiontext"
        | "inactivecaptiontext"
        | "buttontext"
        | "infotext"
        | "menutext"
        | "background" => "000000",
        "buttonface" | "threedface" | "menu" => "f0f0f0",
        "buttonshadow" | "threedshadow" => "a0a0a0",
        "threedlightshadow" => "e3e3e3",
        "threeddarkshadow" => "696969",
        "infobackground" => "ffffe1",
        "highlight" => "0078d7",
        "graytext" => "6d6d6d",
        "activecaption" => "99b4d1",
        "inactivecaption" => "bfcddb",
        "activeborder" => "b4b4b4",
        "inactiveborder" => "f4f7fc",
        "appworkspace" => "ababab",
        "scrollbar" => "c8c8c8",
        "windowframe" => "646464",
        _ => return None,
    })
}

/// Parse a VML `<v:fill opacity>` value (§19.1.2.5). The opacity is a number in
/// [0.0, 1.0] (default 1.0). Per the spec it may ALSO be written in 1/65536-ths
/// with a trailing `f` (e.g. `52429f` = 52429/65536 ≈ 0.8). Returns the decoded
/// fraction, or `None` when unparseable.
pub(super) fn parse_vml_opacity(raw: &str) -> Option<f64> {
    let raw = raw.trim();
    if let Some(num) = raw.strip_suffix('%') {
        return num.trim().parse::<f64>().ok().map(|n| n / 100.0);
    }
    if let Some(num) = raw.strip_suffix('f') {
        return num.trim().parse::<f64>().ok().map(|n| n / 65536.0);
    }
    raw.parse::<f64>().ok()
}

/// Resolve `<v:textpath>` text and controls (Part 4 §19.1.2.23), including
/// effective CSS font declarations from the instance and its shapetype.
pub(super) fn parse_vml_textpath(
    textpath: roxmltree::Node,
    inherited: Option<roxmltree::Node>,
    text_path_ok: Option<bool>,
) -> Option<TextPath> {
    let string = textpath
        .attribute("string")
        .or_else(|| inherited.and_then(|n| n.attribute("string")))
        .unwrap_or("")
        .to_string();
    let style = textpath.attribute("style").unwrap_or("");
    let inherited_style = inherited
        .and_then(|node| node.attribute("style"))
        .unwrap_or("");

    let font = vml_text_style::resolve(style, inherited_style);

    Some(TextPath {
        string,
        font_family: font.family.map(str::to_string),
        bold: font.bold.unwrap_or(false),
        italic: font.italic.unwrap_or(false),
        vml: VmlTextPathFacts {
            text_path_ok: Some(text_path_ok.unwrap_or(false)),
            on: Some(resolved_vml_textpath_bool(textpath, inherited, "on").unwrap_or(false)),
            fit_shape: Some(
                resolved_vml_textpath_bool(textpath, inherited, "fitshape").unwrap_or(false),
            ),
            fit_path: Some(
                resolved_vml_textpath_bool(textpath, inherited, "fitpath").unwrap_or(false),
            ),
            trim: Some(resolved_vml_textpath_bool(textpath, inherited, "trim").unwrap_or(false)),
            x_scale: Some(
                resolved_vml_textpath_bool(textpath, inherited, "xscale").unwrap_or(false),
            ),
            font_size_pt: font.size_pt,
        },
    })
}

fn resolved_vml_textpath_bool(
    textpath: roxmltree::Node,
    inherited: Option<roxmltree::Node>,
    attribute: &str,
) -> Option<bool> {
    textpath
        .attribute(attribute)
        .and_then(parse_vml_true_false)
        .or_else(|| {
            inherited
                .and_then(|node| node.attribute(attribute))
                .and_then(parse_vml_true_false)
        })
}
