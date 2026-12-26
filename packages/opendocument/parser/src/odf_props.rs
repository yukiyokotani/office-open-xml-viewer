//! A flat ODF style store for the spreadsheet and chart readers (ODF Part 3
//! §16.2): every `style:style` and `style:default-style` of any family, its
//! parent, its data style and its property groups, attribute by attribute.
//! Lookups cascade through the parent chain and then the family's default
//! style, per attribute (§16.2).
//!
//! The text reader keeps its own admission-checking store (`style.rs`);
//! this one admits everything, because the spreadsheet and chart readers
//! render every property they understand and ignore the rest.

use crate::xml::{self, NS_STYLE};
use std::collections::HashMap;

/// Implementation bound on a parent chain (the style itself included): a
/// longer chain rejects the document and a cycle is a structural error
/// (`StyleStore::check_chains`).
const MAX_PARENT_DEPTH: usize = 64;
/// The canonical prefix of a namespace, for property keys.
pub fn prefix(namespace: Option<&str>) -> &'static str {
    match namespace {
        Some(crate::xml::NS_FO) => "fo",
        Some(crate::xml::NS_STYLE) => "style",
        Some(crate::xml::NS_TABLE) => "table",
        Some(crate::xml::NS_DRAW) => "draw",
        Some(crate::xml::NS_SVG) => "svg",
        Some(crate::xml::NS_LOEXT) => "loext",
        Some(crate::xml::NS_TEXT) => "text",
        Some(NS_CHART) => "chart",
        Some(NS_CHARTOOO) => "chartooo",
        Some(NS_CALCEXT) => "calcext",
        Some(crate::xml::NS_XLINK) => "xlink",
        Some("urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0") => "number",
        _ => "other",
    }
}

/// The angle a custom shape is turned by, from the one of its `draw:transform`.
/// LibreOffice mirrors the turned shape (`draw:mirror-horizontal` and
/// `draw:mirror-vertical`), which reverses its angle once per mirrored axis.
/// The drawing models turn the mirrored shape.
pub fn turned_angle(angle: f64, flip_h: bool, flip_v: bool) -> f64 {
    if flip_h != flip_v {
        0.0 - angle
    } else {
        angle
    }
}

pub const NS_CHART: &str = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
/// OpenFormula (ODF 1.3 Part 4), the default namespace of `style:map`
/// conditions (§19.472).
pub const NS_OF: &str = "urn:oasis:names:tc:opendocument:xmlns:of:1.2";
pub const NS_CHARTOOO: &str = "http://openoffice.org/2010/chart";
pub const NS_CALCEXT: &str = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";

/// A property group's short name in keys: `cell`, `par`, `text`, ….
fn group_name(node: roxmltree::Node<'_, '_>) -> Option<&'static str> {
    let ns = node.tag_name().namespace();
    Some(match (ns, node.tag_name().name()) {
        (Some(NS_STYLE), "table-cell-properties") => "cell",
        (Some(NS_STYLE), "paragraph-properties") => "par",
        (Some(NS_STYLE), "text-properties") => "text",
        (Some(NS_STYLE), "table-column-properties") => "col",
        (Some(NS_STYLE), "table-row-properties") => "row",
        (Some(NS_STYLE), "table-properties") => "table",
        (Some(NS_STYLE), "graphic-properties") => "graphic",
        (Some(NS_STYLE), "chart-properties") => "chart",
        (Some(NS_STYLE), "drawing-page-properties") => "page",
        (Some(crate::xml::NS_LOEXT), "graphic-properties") => "graphic",
        _ => return None,
    })
}

/// A `style:map` (§16.3).
#[derive(Clone, Debug)]
pub struct StyleMap {
    pub condition: String,
    pub apply_style_name: String,
    pub base_cell_address: Option<String>,
}

#[derive(Clone, Debug, Default)]
pub struct Style {
    pub name: String,
    pub family: String,
    pub parent: Option<String>,
    pub data_style: Option<String>,
    /// `style:percentage-data-style-name` (§19.511), of chart styles.
    pub percentage_data_style: Option<String>,
    pub display_name: Option<String>,
    /// `style:master-page-name` and the other style-element attributes.
    pub attributes: HashMap<String, String>,
    /// `group:prefix:local` → value.
    pub properties: HashMap<String, String>,
    /// Element-valued properties by `group:prefix:local`: the element's
    /// attributes (`style:background-image`, `chart:label-separator` text).
    pub elements: HashMap<String, HashMap<String, String>>,
    pub maps: Vec<StyleMap>,
}

/// A style of the store, by position: a cheap identity that a reader
/// resolves once from a `*:style-name` and keeps (a column's or row's
/// default cell style), so nothing hashes a style name per cell.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct StyleId(u32);

/// Styles of one family by name.
type ByName = HashMap<String, StyleId>;

#[derive(Default)]
pub struct StyleStore {
    all: Vec<Style>,
    /// Family → name → style; lookups borrow both keys.
    common: HashMap<String, ByName>,
    automatic: HashMap<String, ByName>,
    /// Common styles by `style:display-name`.
    displayed: HashMap<String, ByName>,
    defaults: HashMap<String, StyleId>,
}

impl StyleStore {
    /// Read `style:style` / `style:default-style` children of `parent`
    /// (`office:styles`, or `office:automatic-styles` with `automatic`).
    pub fn add(&mut self, parent: roxmltree::Node<'_, '_>, automatic: bool) -> Result<(), String> {
        for node in parent.children().filter(|n| n.is_element()) {
            let default = xml::is(node, NS_STYLE, "default-style");
            if !default && !xml::is(node, NS_STYLE, "style") {
                continue;
            }
            crate::budget::tick(1)?;
            let style = read_style(node)?;
            let id = StyleId(
                u32::try_from(self.all.len()).map_err(|_| crate::error::resource("style count"))?,
            );
            if default {
                self.defaults.insert(style.family.clone(), id);
            } else {
                if let Some(shown) = style.display_name.as_ref().filter(|_| !automatic) {
                    self.displayed
                        .entry(style.family.clone())
                        .or_default()
                        .insert(shown.clone(), id);
                }
                let families = if automatic {
                    &mut self.automatic
                } else {
                    &mut self.common
                };
                match families.get_mut(style.family.as_str()) {
                    Some(names) => {
                        names.insert(style.name.clone(), id);
                    }
                    None => {
                        families.insert(
                            style.family.clone(),
                            HashMap::from([(style.name.clone(), id)]),
                        );
                    }
                }
            }
            self.all.push(style);
        }
        Ok(())
    }

    fn common(&self, family: &str, name: &str) -> Option<&Style> {
        let id = self.common.get(family)?.get(name)?;
        self.all.get(id.0 as usize)
    }

    fn parent_of(&self, style: &Style) -> Option<&Style> {
        self.common(&style.family, style.parent.as_deref()?)
    }

    /// Check every parent chain once all styles are read: a chain longer
    /// than [`MAX_PARENT_DEPTH`] rejects the document (a resource limit), a
    /// cycle is a structural error. [`chain`](Self::chain) then never stops
    /// early on a valid document.
    pub fn check_chains(&self) -> Result<(), String> {
        // Chain length (the style itself included) of each common ancestor.
        let mut depth_of: HashMap<*const Style, usize> = HashMap::new();
        for start in &self.all {
            crate::budget::tick(1)?;
            let mut path: Vec<&Style> = Vec::new();
            let mut base = 0usize;
            let mut next = self.parent_of(start);
            while let Some(parent) = next {
                if let Some(depth) = depth_of.get(&(parent as *const Style)) {
                    base = *depth;
                    break;
                }
                if path.iter().any(|s| std::ptr::eq(*s, parent)) {
                    return Err(crate::error::invalid("a style inherits from itself"));
                }
                path.push(parent);
                if path.len() + 1 > MAX_PARENT_DEPTH {
                    return Err(crate::error::resource("style inheritance depth"));
                }
                next = self.parent_of(parent);
            }
            if base + path.len() + 1 > MAX_PARENT_DEPTH {
                return Err(crate::error::resource("style inheritance depth"));
            }
            for (index, member) in path.iter().enumerate() {
                depth_of.insert(*member as *const Style, base + path.len() - index);
            }
        }
        Ok(())
    }

    /// The identity of the style a `*:style-name` names: automatic first,
    /// then common.
    pub fn id(&self, family: &str, name: &str) -> Option<StyleId> {
        self.automatic
            .get(family)
            .and_then(|names| names.get(name))
            .or_else(|| self.common.get(family).and_then(|names| names.get(name)))
            .copied()
    }

    /// The style a `style:map` names (§16.3): by its `style:name`, else, as
    /// LibreOffice also reads it, by its display name.
    pub fn named_or_shown(&self, family: &str, name: &str) -> Option<&Style> {
        self.find(family, name)
            .or_else(|| self.shown_as(family, name))
    }

    /// The style a `calcext` condition names, by its display name: LibreOffice
    /// does not find the encoded `style:name` of a style that has another one.
    pub fn shown_as(&self, family: &str, name: &str) -> Option<&Style> {
        let shown = self.displayed.get(family).and_then(|names| names.get(name));
        shown.map(|id| self.style(*id)).or_else(|| {
            self.find(family, name)
                .filter(|style| style.display_name.is_none())
        })
    }

    pub fn style(&self, id: StyleId) -> &Style {
        &self.all[id.0 as usize]
    }

    /// The style a `*:style-name` names: automatic first, then common.
    pub fn find(&self, family: &str, name: &str) -> Option<&Style> {
        self.id(family, name).map(|id| self.style(id))
    }

    pub fn default_style(&self, family: &str) -> Option<&Style> {
        self.defaults.get(family).map(|id| self.style(*id))
    }

    /// `style` with its parents (common styles), nearest first, then the
    /// family's default style: the search order of a property (§16.2).
    pub fn chain_of<'s>(&'s self, family: &str, style: Option<&'s Style>) -> Vec<&'s Style> {
        let mut chain: Vec<&Style> = Vec::new();
        let mut current = style;
        while let Some(style) = current {
            if chain.len() >= MAX_PARENT_DEPTH || chain.iter().any(|s| std::ptr::eq(*s, style)) {
                break;
            }
            chain.push(style);
            current = self.parent_of(style);
        }
        if let Some(default) = self.default_style(family) {
            chain.push(default);
        }
        chain
    }

    /// The style and its parents (common styles), nearest first, without
    /// the family's default style: a context nested in another (a span in a
    /// paragraph in a cell) inherits what its own chain leaves unset.
    pub fn chain_own<'s>(&'s self, family: &str, name: &str) -> Vec<&'s Style> {
        self.chain_own_of(family, self.find(family, name))
    }

    /// [`chain_own`](Self::chain_own) of a resolved style.
    pub fn chain_own_of<'s>(&'s self, family: &str, style: Option<&'s Style>) -> Vec<&'s Style> {
        let mut chain = self.chain_of(family, style);
        if self.default_style(family).is_some() {
            chain.pop();
        }
        chain
    }

    /// The style and its parents (common styles), nearest first, then the
    /// family's default style.
    pub fn chain<'s>(&'s self, family: &str, name: Option<&str>) -> Vec<&'s Style> {
        self.chain_of(family, name.and_then(|n| self.find(family, n)))
    }
}

/// Nearest value of `key` in a resolved chain.
pub fn get<'a>(chain: &[&'a Style], key: &str) -> Option<&'a str> {
    chain
        .iter()
        .find_map(|style| style.properties.get(key).map(String::as_str))
}

pub fn get_element<'a>(chain: &[&'a Style], key: &str) -> Option<&'a HashMap<String, String>> {
    chain.iter().find_map(|style| style.elements.get(key))
}

fn qualified(node: &roxmltree::Attribute<'_, '_>) -> String {
    format!("{}:{}", prefix(node.namespace()), node.name())
}

fn read_style(node: roxmltree::Node<'_, '_>) -> Result<Style, String> {
    let mut style = Style {
        name: node.attribute((NS_STYLE, "name")).unwrap_or("").to_string(),
        family: node
            .attribute((NS_STYLE, "family"))
            .unwrap_or("")
            .to_string(),
        parent: node
            .attribute((NS_STYLE, "parent-style-name"))
            .map(str::to_string),
        data_style: node
            .attribute((NS_STYLE, "data-style-name"))
            .map(str::to_string),
        percentage_data_style: node
            .attribute((NS_STYLE, "percentage-data-style-name"))
            .map(str::to_string),
        display_name: node
            .attribute((NS_STYLE, "display-name"))
            .map(str::to_string),
        ..Style::default()
    };
    for attribute in node.attributes() {
        style
            .attributes
            .insert(qualified(&attribute), attribute.value().to_string());
    }
    for child in node.children().filter(|n| n.is_element()) {
        crate::budget::tick(1)?;
        if xml::is(child, NS_STYLE, "map") {
            if let (Some(condition), Some(apply)) = (
                child
                    .attribute((NS_STYLE, "condition"))
                    .and_then(|c| of_condition(child, c)),
                child.attribute((NS_STYLE, "apply-style-name")),
            ) {
                style.maps.push(StyleMap {
                    condition: condition.to_string(),
                    apply_style_name: apply.to_string(),
                    base_cell_address: child
                        .attribute((NS_STYLE, "base-cell-address"))
                        .map(str::to_string),
                });
            }
            continue;
        }
        let Some(group) = group_name(child) else {
            continue;
        };
        for attribute in child.attributes() {
            style.properties.insert(
                format!("{group}:{}", qualified(&attribute)),
                attribute.value().to_string(),
            );
        }
        for element in child.children().filter(|n| n.is_element()) {
            crate::budget::tick(1)?;
            let mut attributes: HashMap<String, String> = element
                .attributes()
                .map(|a| (qualified(&a), a.value().to_string()))
                .collect();
            let text: String = element
                .descendants()
                .filter(|n| n.is_text())
                .filter_map(|n| n.text())
                .collect();
            if !text.is_empty() {
                attributes.insert("#text".into(), text);
            }
            style.elements.insert(
                format!(
                    "{group}:{}:{}",
                    prefix(element.tag_name().namespace()),
                    element.tag_name().name()
                ),
                attributes,
            );
        }
    }
    Ok(style)
}

/// A length in points (§18.3.18): `cm`, `mm`, `in`, `pt`, `pc`, `px`.
pub fn length_pt(value: &str) -> Option<f64> {
    let value = value.trim();
    let split = value
        .find(|c: char| c.is_ascii_alphabetic() || c == '%')
        .unwrap_or(value.len());
    let number: f64 = value[..split].trim().parse().ok()?;
    if !number.is_finite() {
        return None;
    }
    let factor = match &value[split..] {
        "pt" => 1.0,
        "cm" => 72.0 / 2.54,
        "mm" => 72.0 / 25.4,
        "in" | "inch" => 72.0,
        "pc" => 12.0,
        "px" => 0.75,
        "" if number == 0.0 => 1.0,
        _ => return None,
    };
    Some(number * factor)
}

/// `#rrggbb` → `RRGGBB`; `None` for `transparent` or a malformed value.
pub fn hex_color(value: &str) -> Option<String> {
    let hex = value.trim().strip_prefix('#')?;
    if hex.len() == 6 && hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        Some(hex.to_ascii_uppercase())
    } else if hex.len() == 3 && hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        Some(
            hex.chars()
                .flat_map(|c| [c, c])
                .collect::<String>()
                .to_ascii_uppercase(),
        )
    } else {
        None
    }
}

/// A `percent` (§18.3.23) as a fraction: `"50%"` → 0.5; `None` unless
/// finite.
pub fn percent(value: &str) -> Option<f64> {
    let number: f64 = value.trim().strip_suffix('%')?.trim().parse().ok()?;
    number.is_finite().then_some(number / 100.0)
}

/// `svg:font-family` without the CSS quotes (§19.528).
pub fn unquote_family(value: &str) -> String {
    let value = value.trim();
    let first = value.split(',').next().unwrap_or(value).trim();
    first.trim_matches(|c| c == '\'' || c == '"').to_string()
}

/// `style:font-face` names → family (§16.23).
pub fn font_faces(
    root: roxmltree::Node<'_, '_>,
    faces: &mut HashMap<String, String>,
) -> Result<(), String> {
    for decls in root
        .children()
        .filter(|n| xml::is(*n, crate::xml::NS_OFFICE, "font-face-decls"))
    {
        for face in decls
            .children()
            .filter(|n| xml::is(*n, NS_STYLE, "font-face"))
        {
            crate::budget::tick(1)?;
            if let Some(name) = face.attribute((NS_STYLE, "name")) {
                let family = face
                    .attribute((crate::xml::NS_SVG, "font-family"))
                    .map(unquote_family)
                    .unwrap_or_else(|| name.to_string());
                faces.insert(name.to_string(), family);
            }
        }
    }
    Ok(())
}

/// A `style:map` condition (§19.472) in the OpenFormula namespace, without
/// its namespace prefix. The prefix is resolved through the bindings in
/// scope where the map is written; a missing prefix defaults to
/// OpenFormula. A condition in any other (or an unbound) namespace is not
/// recognized: `None`, and its map is ignored, as §19.472 requires.
pub fn of_condition<'a>(node: roxmltree::Node<'_, '_>, value: &'a str) -> Option<&'a str> {
    let value = value.trim();
    match value.split_once(':') {
        Some((prefix, rest)) if is_ncname(prefix) => {
            (node.lookup_namespace_uri(Some(prefix)) == Some(NS_OF)).then_some(rest.trim())
        }
        _ => Some(value),
    }
}

/// An XML NCName (a namespace prefix): a letter or `_`, then letters,
/// digits, `-`, `_` or `.`.
fn is_ncname(text: &str) -> bool {
    let mut chars = text.chars();
    chars.next().is_some_and(|c| c.is_alphabetic() || c == '_')
        && chars.all(|c| c.is_alphanumeric() || matches!(c, '-' | '_' | '.'))
}

// ---------------------------------------------------------------------------
// Values the text, spreadsheet and presentation readers read alike. Each was
// settled once, against LibreOffice 26.8's PDF export of synthetic documents
// that vary one parameter at a time (Writer, Calc, Impress and Draw), so the
// three readers cannot drift apart again.
// ---------------------------------------------------------------------------

/// The width in points of a border-width keyword in `fo:border` (§20.183,
/// XSL 1.1 §7.8.21 `border-*-width`), or `None` for a token that is not one.
///
/// XSL leaves the keyword widths to the implementation (only thin ≤ medium ≤
/// thick). These are LibreOffice's named widths, measured in a Writer
/// paragraph, a Calc cell and an Impress table cell alike: a keyword border
/// exports the same stroke as the explicit width (`thin` as `0.05pt`, its
/// hairline; `middle` as `1pt`; `thick` as `2.5pt`), and LibreOffice saves
/// them back as `0.06pt`, `0.99pt` and `2.49pt` (its internal units,
/// rounded). So `thin` is 0.05 pt (one twip), `middle` 1 pt and `thick`
/// 2.5 pt. LibreOffice does not know XSL's `medium` (it spells the
/// middle width `middle`) and drops a border that names it; `medium` is a valid
/// XSL keyword, so it is read as LibreOffice's middle width rather than
/// dropped. (An Impress table then strokes 1 pt and 2.5 pt borders at 1.75 pt
/// and 4.4 pt, explicit widths and keywords alike: that is its table
/// painter, not the keyword.)
pub fn border_width_keyword(token: &str) -> Option<f64> {
    match token {
        "thin" => Some(0.05),
        "medium" | "middle" => Some(1.0),
        "thick" => Some(2.5),
        _ => None,
    }
}

/// The canvas line cap of `svg:stroke-linecap` (§20.171: `butt`, `round`,
/// `square`), in the vocabulary both the DOCX and PPTX models carry
/// (`butt` / `round` / `square`, not DrawingML's `flat` / `rnd` / `sq`). An
/// unknown token reads as the attribute's default, `butt`.
pub fn stroke_line_cap(value: &str) -> &'static str {
    match value {
        "round" => "round",
        "square" => "square",
        _ => "butt",
    }
}

/// The shear factor of `skewX (a)` / `skewY (a)` in `draw:transform`
/// (§19.228): `skewX (a)` maps (x, y) to (x + k·y, y) and `skewY (a)` maps it
/// to (x, y + k·x), in page coordinates (y down), with `a` in radians.
///
/// The specification only names the transforms. LibreOffice shears against
/// the SVG sense: a 4 cm × 2 cm rectangle written `skewX (0.5)` keeps its top
/// edge and moves its bottom edge 2 cm · tan 0.5 to the left, `skewX (-0.5)`
/// to the right, and `skewY (0.5)` moves its right edge up (Draw and Calc,
/// measured identically). So k = −tan a.
pub fn skew_shear(angle: f64) -> f64 {
    -angle.tan()
}

/// One unsigned number of the enhanced-geometry grammar (§19.171
/// `draw:formula`: `integer`, `fractional-constant exponent?` or `integer
/// exponent`, the exponent `('e' | 'E') sign? integer`), read from `at`;
/// `None` (with `at` unmoved) when no number starts there. An `e` not followed
/// by an exponent's digits is not consumed.
///
/// The same grammar is read in `draw:enhanced-path` parameters. LibreOffice
/// reads exponents of either case in path parameters, and an upper-case `E`
/// in formulas, but treats a formula spelling a lower-case `e` (`4e2`) as
/// invalid (the formula evaluates to 0). The readers follow the grammar,
/// which allows both.
pub fn scan_number(bytes: &[u8], at: &mut usize) -> Option<f64> {
    let digits = |from: usize| {
        bytes[from.min(bytes.len())..]
            .iter()
            .take_while(|b| b.is_ascii_digit())
            .count()
    };
    let start = *at;
    let mut end = start + digits(start);
    let mut any = end > start;
    if bytes.get(end) == Some(&b'.') {
        let fraction = digits(end + 1);
        if any || fraction > 0 {
            end += 1 + fraction;
            any = true;
        }
    }
    if !any {
        return None;
    }
    if matches!(bytes.get(end), Some(b'e' | b'E')) {
        let mut exponent = end + 1;
        if matches!(bytes.get(exponent), Some(b'+' | b'-')) {
            exponent += 1;
        }
        let count = digits(exponent);
        if count > 0 {
            end = exponent + count;
        }
    }
    let value = std::str::from_utf8(&bytes[start..end])
        .ok()?
        .parse::<f64>()
        .ok()
        .filter(|v| v.is_finite())?;
    *at = end;
    Some(value)
}

/// The parametric start angle and sweep (radians, clockwise on the page,
/// y down) of an enhanced-path `G` arc (ODF 1.4 Part 3 Table 10
/// `arcangleto`: radii `wR` `hR`, start angle `st` and swing `sw` in degrees;
/// the ellipse is placed so that the current point is the arc's start).
///
/// `st` and `sw` are angles at the ellipse's centre (`sw` is "the central
/// angle"), not parameters: the start is where the ray at `st` meets the
/// ellipse, parameter atan2(wR·sin st, hR·cos st). Measured in LibreOffice:
/// `G 400 200 -45 90` from (100, 500) ends 357.8 units below its start, the
/// ray intersections (the parameter reading gives 282.8); `sw = -90` turns
/// counter-clockwise, and `sw = 450` draws the whole ellipse and then the
/// arc of `sw = 90` again. A positive `sw` turns clockwise. The angles are
/// central in the path's own units: `G 400 400 -45 90` in a square view box
/// stretched over a 2:1 shape ends where the circle's arc ends, so `rx` and
/// `ry` are the radii before the view box is scaled to the shape.
///
/// The parametric sweep is the one within half a turn of `sw`: the parameter
/// and the central angle of a point differ by less than a quarter turn, so
/// that choice is unique and keeps whole extra turns: every turn is drawn,
/// so a dashed outline keeps its dash phase. Only past [`MAX_ARC_TURNS`]
/// whole turns (an implementation bound on the curves one arc draws) are
/// pairs of turns taken off; that keeps the outline and the even-odd fill
/// (`N`) parity, but not the dash phase of such a stroke.
pub fn arc_angle_to(rx: f64, ry: f64, start_deg: f64, swing_deg: f64) -> (f64, f64) {
    // Whole turns past the bound come off in pairs (two turns, 720°, keep
    // the parity), in degrees and before any trigonometry: the remainder of
    // a float is exact, so the end angle survives any swing. The start is
    // taken modulo a turn likewise.
    let limit = (MAX_ARC_TURNS + 1.0) * 360.0;
    let swing_deg = if swing_deg.abs() > limit {
        let rest = swing_deg % 720.0;
        rest + swing_deg.signum() * ((limit - rest.abs()) / 720.0).floor() * 720.0
    } else {
        swing_deg
    };
    let start_deg = start_deg % 360.0;
    let parameter = |angle: f64| (rx * angle.sin()).atan2(ry * angle.cos());
    let (start, swing) = (start_deg.to_radians(), swing_deg.to_radians());
    let t0 = parameter(start);
    let delta = parameter(start + swing) - t0;
    let tau = std::f64::consts::TAU;
    (t0, delta + ((swing - delta) / tau).round() * tau)
}

/// Implementation bound: the whole turns one `G` arc draws (its sweep stays
/// within `MAX_ARC_TURNS + 1` turns and half a turn). The readers size their
/// arc flattening for it.
pub const MAX_ARC_TURNS: f64 = 16.0;

/// The natural size in points of a Windows metafile, which `fo:clip`
/// (§20.172) lengths are measured on: an EMF's header frame (`rclFrame`,
/// hundredths of a millimetre; [MS-EMF] 2.2.9) or a placeable WMF's bounding
/// box in its units per inch ([MS-WMF] 2.3.2.3 META_PLACEABLE). `None` for a
/// WMF without the placeable header (it states no size) or anything else.
///
/// Measured in LibreOffice (Writer): a picture whose frame is 1 in × 0.5 in
/// (EMF `rclFrame`, with device bounds of a different size) or whose
/// placeable bounding box is 1440 × 720 at 1440 per inch, clipped by
/// `rect(0in, 0.25in, 0in, 0in)` in a 2 in frame, shows its left three
/// quarters: the clip is a quarter of a 1 in natural width.
pub fn metafile_size_pt(bytes: &[u8]) -> Option<(f64, f64)> {
    let i32_at = |at: usize| -> Option<f64> {
        Some(f64::from(i32::from_le_bytes(
            bytes.get(at..at + 4)?.try_into().ok()?,
        )))
    };
    let i16_at = |at: usize| -> Option<f64> {
        Some(f64::from(i16::from_le_bytes(
            bytes.get(at..at + 2)?.try_into().ok()?,
        )))
    };
    let size = if bytes.get(0..4) == Some(&[1, 0, 0, 0]) && bytes.get(40..44) == Some(b" EMF") {
        let (l, t, r, b) = (i32_at(24)?, i32_at(28)?, i32_at(32)?, i32_at(36)?);
        ((r - l) * 72.0 / 2540.0, (b - t) * 72.0 / 2540.0)
    } else if bytes.starts_with(&[0xD7, 0xCD, 0xC6, 0x9A]) {
        let (l, t, r, b) = (i16_at(6)?, i16_at(8)?, i16_at(10)?, i16_at(12)?);
        let inch = f64::from(u16::from_le_bytes(bytes.get(14..16)?.try_into().ok()?));
        if inch <= 0.0 {
            return None;
        }
        ((r - l).abs() * 72.0 / inch, (b - t).abs() * 72.0 / inch)
    } else {
        return None;
    };
    (size.0 > 0.0 && size.1 > 0.0).then_some(size)
}

/// `svg:viewBox` numbers: x, y, width, height.
pub type ViewBox = (f64, f64, f64, f64);

/// Whether an outline is curved, whether it is closed, and its corners.
type Outline = (bool, bool, Vec<(f64, f64)>);

/// The corners of a marker outline (§16.42.8 `draw:marker` `svg:d`, SVG
/// path data): whether it holds a curve or an arc, whether it is closed, and
/// the end points of its moves and straight segments (a point repeating the
/// first or the previous one is named once). `Ok(None)` when the data
/// cannot be read; an error past [`MAX_MARKER_COMMANDS`] commands or the
/// read's work budget.
fn marker_outline(d: &str) -> Result<Option<Outline>, String> {
    let bytes = d.as_bytes();
    let mut at = 0;
    let skip = |at: &mut usize| {
        while *at < bytes.len() && (bytes[*at].is_ascii_whitespace() || bytes[*at] == b',') {
            *at += 1;
        }
    };
    let number = |at: &mut usize| -> Option<f64> {
        skip(at);
        let negative = match bytes.get(*at) {
            Some(b'-') => {
                *at += 1;
                true
            }
            Some(b'+') => {
                *at += 1;
                false
            }
            _ => false,
        };
        let value = scan_number(bytes, at)?;
        Some(if negative { -value } else { value })
    };
    // A flag of an arc (`0` or `1`), which may abut what follows it.
    let flag = |at: &mut usize| -> Option<bool> {
        skip(at);
        let value = match bytes.get(*at) {
            Some(b'0') => false,
            Some(b'1') => true,
            _ => return None,
        };
        *at += 1;
        Some(value)
    };
    let (mut curved, mut closed) = (false, false);
    let mut commands = 0usize;
    let mut corners: Vec<(f64, f64)> = Vec::new();
    let (mut x, mut y, mut start) = (0.0f64, 0.0f64, (0.0f64, 0.0f64));
    let mut command = 0u8;
    loop {
        skip(&mut at);
        let Some(&byte) = bytes.get(at) else {
            break;
        };
        commands += 1;
        if commands > MAX_MARKER_COMMANDS {
            return Err(crate::error::resource("marker geometry"));
        }
        crate::budget::tick(1)?;
        if byte.is_ascii_alphabetic() {
            command = byte;
            at += 1;
            if matches!(command, b'Z' | b'z') {
                closed = true;
                (x, y) = start;
                continue;
            }
        } else if command == 0 || matches!(command, b'Z' | b'z') {
            return Ok(None);
        }
        let relative = command.is_ascii_lowercase();
        let (bx, by) = if relative { (x, y) } else { (0.0, 0.0) };
        match command.to_ascii_uppercase() {
            b'M' | b'L' => {
                let (Some(dx), Some(dy)) = (number(&mut at), number(&mut at)) else {
                    return Ok(None);
                };
                let (nx, ny) = (bx + dx, by + dy);
                (x, y) = (nx, ny);
                if command.eq_ignore_ascii_case(&b'M') {
                    start = (x, y);
                    // Further pairs after a move are lines.
                    command = if relative { b'l' } else { b'L' };
                }
            }
            b'H' => match number(&mut at) {
                Some(v) => x = bx + v,
                None => return Ok(None),
            },
            b'V' => match number(&mut at) {
                Some(v) => y = by + v,
                None => return Ok(None),
            },
            b'A' => {
                // SVG 1.1 F.6.2: an arc with a zero radius is a straight
                // line to its end; one ending where it starts is omitted.
                // Any other arc is flattened (F.6.5) to its corners, so an
                // outline with arcs is classified by its shape.
                let arc = (|| {
                    let (rx, ry, phi) = (number(&mut at)?, number(&mut at)?, number(&mut at)?);
                    let (large, sweep) = (flag(&mut at)?, flag(&mut at)?);
                    Some((
                        rx,
                        ry,
                        phi,
                        large,
                        sweep,
                        number(&mut at)?,
                        number(&mut at)?,
                    ))
                })();
                let Some((rx, ry, phi, large, sweep, ex, ey)) = arc else {
                    return Ok(None);
                };
                let (nx, ny) = (bx + ex, by + ey);
                if (nx, ny) == (x, y) {
                    continue;
                }
                let points = svg_arc(x, y, rx, ry, phi, large, sweep, nx, ny);
                crate::budget::tick(points.len())?;
                for point in points {
                    if corners.first() != Some(&point) && corners.last() != Some(&point) {
                        corners.push(point);
                    }
                }
                (x, y) = (nx, ny);
                continue;
            }
            other => {
                // Curves and arcs: the outline is curved.
                let count = match other {
                    b'C' => 6,
                    b'S' | b'Q' => 4,
                    b'T' => 2,
                    _ => return Ok(None),
                };
                curved = true;
                let mut last = (0.0, 0.0);
                for i in 0..count {
                    let Some(v) = number(&mut at) else {
                        return Ok(None);
                    };
                    if i == count - 2 {
                        last.0 = v;
                    } else if i == count - 1 {
                        last.1 = v;
                    }
                }
                (x, y) = (bx + last.0, by + last.1);
                continue;
            }
        }
        if corners.first() != Some(&(x, y)) && corners.last() != Some(&(x, y)) {
            corners.push((x, y));
        }
    }
    Ok((!corners.is_empty() || curved).then_some((curved, closed, corners)))
}

/// The largest angle (degrees) one flattened step of an arc spans.
pub const SVG_ARC_STEP_DEGREES: f64 = 5.0;

/// The points after the start of an SVG elliptical arc (SVG 1.1 §F.6.5
/// endpoint-to-centre conversion, §F.6.6 radius correction), flattened in
/// steps of at most [`SVG_ARC_STEP_DEGREES`].
#[allow(clippy::too_many_arguments)]
pub fn svg_arc(
    x1: f64,
    y1: f64,
    rx: f64,
    ry: f64,
    rotation: f64,
    large: bool,
    sweep: bool,
    x2: f64,
    y2: f64,
) -> Vec<(f64, f64)> {
    let (mut rx, mut ry) = (rx.abs(), ry.abs());
    if (x1 == x2 && y1 == y2) || rx == 0.0 || ry == 0.0 {
        // §F.6.2: a zero radius is a straight line; equal ends draw nothing.
        return if x1 == x2 && y1 == y2 {
            Vec::new()
        } else {
            vec![(x2, y2)]
        };
    }
    let phi = rotation.to_radians();
    let (sin_phi, cos_phi) = phi.sin_cos();
    // Halves first, so neither the difference nor the midpoint overflows.
    let dx = x1 / 2.0 - x2 / 2.0;
    let dy = y1 / 2.0 - y2 / 2.0;
    let (mx, my) = (x1 / 2.0 + x2 / 2.0, y1 / 2.0 + y2 / 2.0);
    let x1p = cos_phi * dx + sin_phi * dy;
    let y1p = -sin_phi * dx + cos_phi * dy;
    // §F.6.5 in the unit-circle frame of the ellipse (`u`, `v` = x1', y1'
    // over the radii), with lengths taken by `hypot`: no square or product
    // of coordinates over- or underflows.
    let (mut u, mut v) = (x1p / rx, y1p / ry);
    let mut reach = u.hypot(v);
    if reach > 1.0 {
        // §F.6.6: radii too small for the ends grow until they fit.
        rx *= reach;
        ry *= reach;
        u /= reach;
        v /= reach;
        reach = 1.0;
    }
    // The centre in the frame is ±√(1−r²)·(v, −u)/r, r = |(u, v)|.
    let mut lift = ((1.0 - reach) * (1.0 + reach)).max(0.0).sqrt();
    if large == sweep {
        lift = -lift;
    }
    let (cu, cv) = (lift * (v / reach), -lift * (u / reach));
    let (cxp, cyp) = (cu * rx, cv * ry);
    let cx = cos_phi * cxp - sin_phi * cyp + mx;
    let cy = sin_phi * cxp + cos_phi * cyp + my;
    let angle = |ux: f64, uy: f64, vx: f64, vy: f64| (ux * vy - uy * vx).atan2(ux * vx + uy * vy);
    let theta1 = angle(1.0, 0.0, u - cu, v - cv);
    let mut delta = angle(u - cu, v - cv, -u - cu, -v - cv);
    if !sweep && delta > 0.0 {
        delta -= std::f64::consts::TAU;
    } else if sweep && delta < 0.0 {
        delta += std::f64::consts::TAU;
    }
    if ![cx, cy, rx, ry, theta1, delta]
        .iter()
        .all(|v| v.is_finite())
    {
        // Beyond the range of the arithmetic: the chord.
        return vec![(x2, y2)];
    }
    let steps = ((delta.abs().to_degrees() / SVG_ARC_STEP_DEGREES).ceil() as usize).max(1);
    let points: Vec<(f64, f64)> = (1..=steps)
        .map(|i| {
            if i == steps {
                return (x2, y2);
            }
            let t = theta1 + delta * i as f64 / steps as f64;
            let (sin_t, cos_t) = t.sin_cos();
            (
                cx + rx * cos_phi * cos_t - ry * sin_phi * sin_t,
                cy + rx * sin_phi * cos_t + ry * cos_phi * sin_t,
            )
        })
        .collect();
    if points.iter().all(|(x, y)| x.is_finite() && y.is_finite()) {
        points
    } else {
        // A point beyond the range of the arithmetic: the chord.
        vec![(x2, y2)]
    }
}

/// A `draw:stroke-dash` (§16.41): dot runs and distance relative to the
/// line width, matched to the DrawingML preset with the same pattern
/// (ECMA-376 §20.1.10.48). `line_width_pt` turns absolute lengths into
/// relative ones.
pub fn dash_preset(node: roxmltree::Node<'_, '_>, line_width_pt: f64) -> &'static str {
    let length = |key: &str| -> f64 {
        node.attribute((xml::NS_DRAW, key))
            .and_then(|v| percent(v).or_else(|| length_pt(v).map(|pt| pt / line_width_pt)))
            .unwrap_or(1.0)
    };
    let count = |key: &str| -> u32 {
        node.attribute((xml::NS_DRAW, key))
            .and_then(|v| v.parse().ok())
            .unwrap_or(0)
    };
    let (d1, l1, d2, l2) = (
        count("dots1"),
        length("dots1-length"),
        count("dots2"),
        length("dots2-length"),
    );
    // The presets leave one or three line widths between two runs. A pattern
    // for round caps adds the width of a cap to that: "Dot (Rounded)" and "Long
    // Dot (Rounded)" of LibreOffice have 1.99 and 3.99.
    let close = length("distance") < 2.0;
    match (d1, d2) {
        (_, 0) | (0, _) => {
            let dash = if d1 > 0 { l1 } else { l2 };
            if dash <= 1.5 {
                if close {
                    "sysDot"
                } else {
                    "dot"
                }
            } else if dash >= 6.0 {
                "lgDash"
            } else if close {
                "sysDash"
            } else {
                "dash"
            }
        }
        (_, n) => {
            let long = l1.max(l2);
            match (long >= 6.0, n >= 2 || d1 >= 2) {
                (true, true) => "lgDashDotDot",
                (true, false) => "lgDashDot",
                (false, true) => "sysDashDotDot",
                (false, false) => {
                    if close {
                        "sysDashDot"
                    } else {
                        "dashDot"
                    }
                }
            }
        }
    }
}

/// The most commands a marker outline is read for (the bound of the
/// spreadsheet reader's shape paths).
const MAX_MARKER_COMMANDS: usize = 200_000;

/// The DrawingML line end (ST_LineEndType) a marker's geometry (§16.42.8
/// `svg:d`) is nearest to, whatever the marker is named: a curved outline
/// is an oval; a closed outline of three corners a triangle; of four
/// corners a stealth arrow when one corner lies inside the outline's box
/// (the notch), else a diamond; a convex outline of many corners (a
/// polygonal circle) an oval; an open path, or a many-cornered outline
/// that is not convex (LibreOffice's `msArrowOpenEnd`, a chevron with a
/// stub of the line), an open arrow. Data that cannot be read is a
/// triangle, LibreOffice's plain arrow.
pub fn marker_kind(d: &str) -> Result<&'static str, String> {
    let Some((curved, closed, corners)) = marker_outline(d)? else {
        return Ok("triangle");
    };
    if curved {
        return Ok("oval");
    }
    let bounds = |pick: fn(&(f64, f64)) -> f64| {
        corners
            .iter()
            .map(pick)
            .fold((f64::INFINITY, f64::NEG_INFINITY), |(lo, hi), v| {
                (lo.min(v), hi.max(v))
            })
    };
    let ((left, right), (top, bottom)) = (bounds(|p| p.0), bounds(|p| p.1));
    let notched = corners
        .iter()
        .any(|&(x, y)| x > left && x < right && y > top && y < bottom);
    // A convex outline: every turn has the same sense.
    let convex = {
        let n = corners.len();
        let mut sense = 0.0f64;
        (0..n).all(|i| {
            let (a, b, c) = (corners[i], corners[(i + 1) % n], corners[(i + 2) % n]);
            let cross = (b.0 - a.0) * (c.1 - b.1) - (b.1 - a.1) * (c.0 - b.0);
            if cross == 0.0 || sense == 0.0 || cross.signum() == sense {
                if cross != 0.0 {
                    sense = cross.signum();
                }
                true
            } else {
                false
            }
        })
    };
    Ok(if corners.len() > 8 && convex {
        "oval"
    } else if !closed || corners.len() > 8 {
        "arrow"
    } else {
        match corners.len() {
            4 if notched => "stealth",
            4 => "diamond",
            _ => "triangle",
        }
    })
}

/// The width of a line end whose style names a marker but no
/// `draw:marker-start-width` / `-end-width`: 0.3 cm, as the presentation
/// reader paints it.
pub const DEFAULT_MARKER_WIDTH_PT: f64 = 0.3 * 72.0 / 2.54;

/// The DrawingML size steps (ST_LineEndWidth, ST_LineEndLength: `sm`,
/// `med`, `lg`) nearest to a marker's size, for the renderer that draws a
/// line end of kind `kind` as {2, 3, 5} × `e` across (`w`) and along
/// (`len`) the line, with `e` the line width, at least 2 pt.
///
/// A marker is drawn `width` across (§20.161 `draw:marker-end-width`) and,
/// keeping its view box's proportions, `width × height / width` of its
/// view box along the line. LibreOffice converts a DrawingML line end to
/// exactly that: across {2, 3, 5} × `e`, along by the view box (100 units
/// per step), with `e` the line width, at least 0.07 cm (measured: a
/// 0.75 pt line's `sm`/`med`/`lg` ends are 0.14/0.21/0.35 cm, a 4.5 pt
/// line's 0.318/0.477/0.795 cm, and a `w=sm len=lg` triangle's view box is
/// 200 × 500). Its open arrow is half a step larger each way (`sm` is
/// 2.5 `e` across, view box 250 wide), which the renderer's open arrow
/// includes. Each size is the nearest step on a log scale, so a converted
/// line end maps back to its own steps; other markers get the nearest the
/// steps can draw.
pub fn line_end_size(
    kind: &str,
    marker_width_pt: f64,
    view_box: Option<ViewBox>,
    line_width_pt: f64,
) -> (&'static str, &'static str) {
    let e = if line_width_pt.is_finite() {
        line_width_pt.max(2.0)
    } else {
        2.0
    };
    let aspect = view_box
        .filter(|v| v.2 > 0.0 && v.3 > 0.0 && (v.3 / v.2).is_finite())
        .map_or(1.0, |v| v.3 / v.2);
    let open = if kind == "arrow" { 0.5 } else { 0.0 };
    let step = |size: f64| {
        if !(size.is_finite() && size > 0.0) {
            return "med";
        }
        // A marker smaller than the smallest step is that step.
        let ratio = size / e - open;
        if ratio < 6f64.sqrt() {
            "sm"
        } else if ratio < 15f64.sqrt() {
            "med"
        } else {
            "lg"
        }
    };
    (step(marker_width_pt), step(marker_width_pt * aspect))
}

/// `svg:viewBox` (§19.581): four numbers.
pub fn view_box(value: &str) -> Option<ViewBox> {
    let mut parts = value
        .split(|c: char| c == ',' || c.is_whitespace())
        .filter(|s| !s.is_empty())
        .map(|s| s.parse::<f64>().ok().filter(|v| v.is_finite()));
    let v = (
        parts.next()??,
        parts.next()??,
        parts.next()??,
        parts.next()??,
    );
    parts.next().is_none().then_some(v)
}

/// The blend of two `RRGGBB` colours, `t` of the way from `a` to `b`.
pub fn mix_colour(a: &str, b: &str, t: f64) -> String {
    let channel = |at: usize| {
        let of = |hex: &str| {
            hex.get(at..at + 2)
                .and_then(|v| u8::from_str_radix(v, 16).ok())
                .unwrap_or(0) as f64
        };
        (of(a) + (of(b) - of(a)) * t).round().clamp(0.0, 255.0) as u8
    };
    format!("{:02X}{:02X}{:02X}", channel(0), channel(2), channel(4))
}

/// Whether LibreOffice paints automatic text white over an opaque
/// `background` (hex rrggbb), else black: `Color::IsDark()`
/// (tools/source/generic/color.cxx, LibreOffice 25.2 to 26.8), the WCAG
/// relative luminance scaled to 255 and truncated, at most 87;
/// LibreOffice's default shape fill #729fcf instead uses the integer
/// luminance (76 R + 151 G + 29 B) >> 8, at most 62. Measured identical on
/// 953 backgrounds.
pub fn is_dark(background: &str) -> bool {
    let channel = |at: usize| {
        background
            .get(at..at + 2)
            .and_then(|hex| u8::from_str_radix(hex, 16).ok())
            .unwrap_or(255)
    };
    let (r, g, b) = (channel(0), channel(2), channel(4));
    if (r, g, b) == (0x72, 0x9f, 0xcf) {
        return (29 * u32::from(b) + 151 * u32::from(g) + 76 * u32::from(r)) >> 8 <= 62;
    }
    let linear = |c: u8| {
        let v = f64::from(c) / 255.0;
        if v < 0.04045 {
            v / 12.92
        } else {
            ((v + 0.055) / 1.055).powf(2.4)
        }
    };
    let luminance = linear(r) * 0.2126 + linear(g) * 0.7152 + linear(b) * 0.0722;
    (luminance * 255.0) as u8 <= 87
}

/// The colour LibreOffice takes an area for when it chooses the automatic
/// colour of the text on it: a gradient is the mean of its two colours, a
/// hatch the mean of its lines and the area colour (white without one), and
/// a transparent area lies on white, whatever is behind it. `property` reads
/// the `draw:` properties of the area; `gradient` and `hatch` the colours of
/// a named definition. None without a fill, and for a picture, whose pixels
/// are not read here.
#[cfg(feature = "odf-chart")]
pub fn text_ground<'a>(
    property: impl Fn(&str) -> Option<&'a str>,
    gradient: impl Fn(&str) -> Option<(String, String)>,
    hatch: impl Fn(&str) -> Option<String>,
) -> Option<String> {
    let white = || "FFFFFF".to_string();
    let area = || property("fill-color").and_then(hex_color);
    let color = match property("fill")? {
        "solid" => area()?,
        "gradient" => {
            let (start, end) = gradient(property("fill-gradient-name")?)?;
            mix_colour(&start, &end, 0.5)
        }
        "hatch" => {
            let solid = property("fill-hatch-solid") == Some("true");
            let under = solid.then(area).flatten().unwrap_or_else(white);
            mix_colour(&hatch(property("fill-hatch-name")?)?, &under, 0.5)
        }
        _ => return None,
    };
    let share = property("opacity").and_then(percent).unwrap_or(1.0);
    Some(mix_colour(&white(), &color, share.clamp(0.0, 1.0)))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The dashes of LibreOffice's own list, with the period of the preset.
    #[test]
    fn dashes_take_the_preset_of_the_same_pattern() {
        for (dash, dot, distance, preset) in [
            (100, 0, 100, "sysDot"),
            (1, 0, 199, "sysDot"),
            (100, 0, 300, "dot"),
            (1, 0, 399, "dot"),
            (300, 0, 100, "sysDash"),
            (201, 0, 199, "sysDash"),
            (400, 0, 300, "dash"),
            (800, 0, 300, "lgDash"),
            (201, 1, 199, "sysDashDot"),
            (400, 100, 300, "dashDot"),
        ] {
            let dots = if dot > 0 {
                format!(r#"draw:dots2="1" draw:dots2-length="{dot}%""#)
            } else {
                String::new()
            };
            let xml = format!(
                r#"<draw:stroke-dash xmlns:draw="{}" draw:dots1="1" draw:dots1-length="{dash}%" {dots} draw:distance="{distance}%"/>"#,
                xml::NS_DRAW
            );
            let document = roxmltree::Document::parse(&xml).unwrap();
            assert_eq!(dash_preset(document.root_element(), 1.0), preset, "{xml}");
        }
    }

    #[test]
    fn absolute_dash_lengths_are_relative_to_the_line() {
        let xml = format!(
            r#"<draw:stroke-dash xmlns:draw="{}" draw:dots1="1" draw:dots1-length="3pt" draw:distance="3pt"/>"#,
            xml::NS_DRAW
        );
        let document = roxmltree::Document::parse(&xml).unwrap();
        let preset = |width| dash_preset(document.root_element(), width);
        assert_eq!(
            [preset(0.5), preset(1.0), preset(3.0)],
            ["lgDash", "dash", "sysDot"]
        );
    }

    #[test]
    fn lengths_and_colors() {
        assert_eq!(length_pt("1in"), Some(72.0));
        assert!((length_pt("2.54cm").unwrap() - 72.0).abs() < 1e-9);
        assert_eq!(length_pt("0"), Some(0.0));
        assert_eq!(length_pt("1em"), None);
        assert_eq!(hex_color("#a1b2c3").as_deref(), Some("A1B2C3"));
        assert_eq!(hex_color("transparent"), None);
        assert_eq!(
            unquote_family("'Liberation Sans', Arial"),
            "Liberation Sans"
        );
    }

    #[test]
    fn cascade_follows_parents_then_the_default_style() {
        let xml = format!(
            r##"<r xmlns:style="{NS_STYLE}" xmlns:fo="{}"><style:default-style style:family="table-cell"><style:text-properties fo:font-size="10pt" fo:color="#000000"/></style:default-style><style:style style:name="Default" style:family="table-cell"><style:text-properties fo:font-size="11pt"/></style:style><style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Default"><style:text-properties fo:font-weight="bold"/></style:style></r>"##,
            crate::xml::NS_FO
        );
        let document = roxmltree::Document::parse(&xml).unwrap();
        let mut store = StyleStore::default();
        store.add(document.root_element(), false).unwrap();
        store.check_chains().unwrap();
        let chain = store.chain("table-cell", Some("ce1"));
        assert_eq!(get(&chain, "text:fo:font-weight"), Some("bold"));
        assert_eq!(get(&chain, "text:fo:font-size"), Some("11pt"));
        assert_eq!(get(&chain, "text:fo:color"), Some("#000000"));
    }

    #[test]
    fn numbers_follow_the_formula_grammar() {
        let read = |text: &str| {
            let mut at = 0;
            scan_number(text.as_bytes(), &mut at).map(|v| (v, at))
        };
        assert_eq!(read("4e2"), Some((400.0, 3)));
        assert_eq!(read("4E-1*"), Some((0.4, 4)));
        assert_eq!(read("1.5e+1"), Some((15.0, 6)));
        assert_eq!(read(".5"), Some((0.5, 2)));
        assert_eq!(read("3."), Some((3.0, 2)));
        // An `e` without exponent digits ends the number.
        assert_eq!(read("2e"), Some((2.0, 1)));
        assert_eq!(read("2e-x"), Some((2.0, 1)));
        assert_eq!(read("."), None);
        assert_eq!(read("-1"), None);
        assert_eq!(read("1e999"), None);
    }

    #[test]
    fn arc_angle_to_reads_central_angles() {
        let degrees = |(t0, sweep): (f64, f64)| (t0.to_degrees(), sweep.to_degrees());
        let close = |(a, b): (f64, f64), (x, y): (f64, f64)| {
            assert!(
                (a - x).abs() < 1e-9 && (b - y).abs() < 1e-9,
                "{a} {b} vs {x} {y}"
            );
        };
        let t = 63.434_948_822_922_01; // atan(2): the ray at 45° on a 2:1 ellipse.
        close(
            degrees(arc_angle_to(400.0, 200.0, -45.0, 90.0)),
            (-t, 2.0 * t),
        );
        close(
            degrees(arc_angle_to(400.0, 200.0, -45.0, -90.0)),
            (-t, -(180.0 - 2.0 * t)),
        );
        close(
            degrees(arc_angle_to(400.0, 200.0, -45.0, 450.0)),
            (-t, 360.0 + 2.0 * t),
        );
        close(
            degrees(arc_angle_to(400.0, 200.0, -45.0, 360.0)),
            (-t, 360.0),
        );
        // Whole turns are kept up to the bound; past it, pairs come off.
        close(
            degrees(arc_angle_to(400.0, 200.0, -45.0, 2610.0)),
            (-t, 2520.0 + 2.0 * t),
        );
        close(
            degrees(arc_angle_to(400.0, 200.0, -45.0, -1440.0)),
            (-t, -1440.0),
        );
        close(
            degrees(arc_angle_to(5.0, 5.0, 0.0, 16.0 * 360.0 + 90.0)),
            (0.0, 16.0 * 360.0 + 90.0),
        );
        close(
            degrees(arc_angle_to(5.0, 5.0, 0.0, 17.0 * 360.0 + 90.0)),
            (0.0, 15.0 * 360.0 + 90.0),
        );
        close(
            degrees(arc_angle_to(5.0, 5.0, 0.0, -(18.0 * 360.0 + 90.0))),
            (0.0, -(16.0 * 360.0 + 90.0)),
        );
        // A huge swing keeps its end angle (1e20 ≡ 280° modulo 360°, and an
        // odd number of turns modulo 720°) and its turn parity.
        let (t0, sweep) = degrees(arc_angle_to(5.0, 5.0, 0.0, 1e20));
        assert_eq!((t0, 1e20f64 % 720.0), (0.0, 640.0));
        assert!((sweep - (15.0 * 360.0 + 280.0)).abs() < 1e-6, "{sweep}");
        // A huge start is taken modulo a turn.
        close(degrees(arc_angle_to(5.0, 5.0, 1e20, 90.0)), (-80.0, 90.0));
        assert_eq!(arc_angle_to(400.0, 200.0, 30.0, 0.0).1, 0.0);
        // Across the atan2 branch cut (170° + 800° = 970° ≡ -110°): two
        // whole turns and 80° stay, in either direction.
        for (start, swing, kept) in [
            (170.0, 800.0, 800.0),
            (-170.0, -800.0, -800.0),
            (170.0, 1160.0, 1160.0),
            (170.0, -1160.0, -1160.0),
        ] {
            close(
                degrees(arc_angle_to(400.0, 400.0, start, swing)),
                (start, kept),
            );
        }
        // A circle's parameter is its central angle.
        close(
            degrees(arc_angle_to(5.0, 5.0, 10.0, -200.0)),
            (10.0, -200.0),
        );
    }

    #[test]
    fn metafile_natural_sizes() {
        let mut emf = vec![0u8; 88];
        emf[0] = 1;
        emf[40..44].copy_from_slice(b" EMF");
        for (at, value) in [(24, 100i32), (28, 0), (32, 2640), (36, 1270)] {
            emf[at..at + 4].copy_from_slice(&value.to_le_bytes());
        }
        assert_eq!(metafile_size_pt(&emf), Some((72.0, 36.0)));
        let mut wmf = vec![0xD7, 0xCD, 0xC6, 0x9A, 0, 0];
        for value in [0i16, 0, 1440, 720] {
            wmf.extend_from_slice(&value.to_le_bytes());
        }
        wmf.extend_from_slice(&1440u16.to_le_bytes());
        assert_eq!(metafile_size_pt(&wmf), Some((72.0, 36.0)));
        // A standard WMF header states no size.
        assert_eq!(metafile_size_pt(&[1, 0, 9, 0, 0, 3]), None);
    }

    #[test]
    fn shared_keyword_widths_and_skew() {
        assert_eq!(border_width_keyword("thin"), Some(0.05));
        assert_eq!(border_width_keyword("medium"), Some(1.0));
        assert_eq!(border_width_keyword("middle"), Some(1.0));
        assert_eq!(border_width_keyword("thick"), Some(2.5));
        assert_eq!(border_width_keyword("solid"), None);
        assert!((skew_shear(0.5) + 0.5f64.tan()).abs() < 1e-12);
    }

    #[test]
    fn markers_map_to_the_nearest_line_end() {
        // The outlines LibreOffice writes for the DrawingML line ends.
        for (d, kind) in [
            ("M150 0l150 300h-300z", "triangle"),
            ("M150 0l150 300-150-120-150 120z", "stealth"),
            ("M150 0l150 150-150 150-150-150z", "diamond"),
            (
                "M150 0l75 21 54 54 21 75-21 75-54 54-75 21-75-21-54-54-21-75 21-75 54-54z",
                "oval",
            ),
            (
                "M175 0l175 275-75 75-50-75v75h-100v-75l-50 75-75-75z",
                "arrow",
            ),
            (
                "M275 0l275 493-57 57-181-342v342h-75v-342l-181 342-56-57z",
                "arrow",
            ),
            // LibreOffice's own markers (its `standard.soe` palette): Arrow,
            // Circle, Square 45.
            ("M10 0l-10 30h20z", "triangle"),
            ("M462 1118l-102-29-102-51-93-72-72-93-51-102-29-102-13-105 13-102 29-106 51-102 72-89 93-72 102-50 102-34 106-9 101 9 106 34 98 50 93 72 72 89 51 102 29 106 13 102-13 105-29 102-51 102-72 93-93 72-98 51-106 29-101 13z", "oval"),
            ("M0 564l564 567 567-567-567-564z", "diamond"),
            ("M 0,20 10,0 20,20 Z", "triangle"),
            ("M0 0c10 0 20 10 20 20s-10 20-20 20z", "oval"),
            ("M0 0a5 5 0 1 1 10 0z", "oval"),
            // Arc flags may abut each other and the end point.
            ("M0 0a5 5 0 1110 0z", "oval"),
            ("M0 0a5 5 0 11 10 0z", "oval"),
            // A zero radius is a straight line; an arc to its start is
            // omitted.
            ("M0 0L10 0A0 5 0 0 0 10 10L0 10z", "diamond"),
            ("M0 0L10 0a5 5 0 0 0 0 0L5 10z", "triangle"),
            // An arc is classified by its shape: a shallow arc on an open
            // arrow's edge keeps it an arrow; two half circles are an oval.
            (
                "M175 0a10000 10000 0 0 1 175 275l-75 75-50-75v75h-100v-75l-50 75-75-75z",
                "arrow",
            ),
            ("M0 5a5 5 0 0 1 10 0a5 5 0 0 1-10 0z", "oval"),
            ("M0 0A10 10 0 0 1 10 0A10 10 0 0 1 0 0Z", "oval"),
            ("M0 0l10 20 20-20", "arrow"),
            ("", "triangle"),
            ("M0", "triangle"),
            ("garbage", "triangle"),
        ] {
            assert_eq!(marker_kind(d).unwrap(), kind, "{d}");
        }
    }

    #[test]
    fn marker_outlines_are_bounded() {
        let long = format!("M0 0{}z", "l1 1".repeat(MAX_MARKER_COMMANDS));
        assert!(marker_kind(&long).is_err());
    }

    #[test]
    fn line_end_sizes_map_back_to_their_steps() {
        let cm = 72.0 / 2.54;
        // What LibreOffice writes for a 0.75 pt line (0.026 cm): every
        // w × len, closed ends and open arrows.
        for (w, width) in [("sm", 0.14), ("med", 0.21), ("lg", 0.35)] {
            for (len, units) in [("sm", 200.0), ("med", 300.0), ("lg", 500.0)] {
                let across = 100.0 * (width / 0.07);
                let view = Some((0.0, 0.0, across, units));
                assert_eq!(line_end_size("triangle", width * cm, view, 0.75), (w, len));
                let open = Some((0.0, 0.0, across + 50.0, units + 50.0));
                assert_eq!(
                    line_end_size("arrow", (width + 0.035) * cm, open, 0.75),
                    (w, len)
                );
            }
        }
        // A 4.5 pt line (0.159 cm): steps of the line width; LibreOffice
        // writes the open `sm`-wide arrow's view box 10 % longer.
        let lw = 0.159 * cm;
        assert_eq!(
            line_end_size("oval", 0.795 * cm, Some((0.0, 0.0, 500.0, 200.0)), lw),
            ("lg", "sm")
        );
        assert_eq!(
            line_end_size("arrow", 0.397 * cm, Some((0.0, 0.0, 250.0, 605.0)), lw),
            ("sm", "lg")
        );
        assert_eq!(
            line_end_size("arrow", 0.397 * cm, Some((0.0, 0.0, 250.0, 275.0)), lw),
            ("sm", "sm")
        );
        // Another marker: the nearest step (0.4 cm on a 0.1 cm line is 4 e).
        assert_eq!(
            line_end_size("triangle", 0.4 * cm, Some((0.0, 0.0, 20.0, 30.0)), 0.1 * cm),
            ("lg", "lg")
        );
        // A marker below the smallest step is that step.
        assert_eq!(line_end_size("arrow", 0.1, None, 0.5), ("sm", "sm"));
        assert_eq!(line_end_size("triangle", 0.1, None, 0.5), ("sm", "sm"));
        // Unusable sizes are the middle step.
        assert_eq!(line_end_size("triangle", 0.0, None, 1.0), ("med", "med"));
        assert_eq!(
            line_end_size("triangle", f64::NAN, Some((0.0, 0.0, 0.0, 1.0)), f64::NAN),
            ("med", "med")
        );
        assert_eq!(view_box("0 0 200 300"), Some((0.0, 0.0, 200.0, 300.0)));
        assert_eq!(view_box("0 0 200"), None);
        assert_eq!(view_box("0 0 200 300 4"), None);
    }
}
