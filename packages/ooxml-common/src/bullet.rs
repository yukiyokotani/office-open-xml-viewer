//! List markers of DrawingML paragraphs (ECMA-376 §21.1.2.4): the serialized
//! marker and the parsing of its four property groups, shared by the PPTX and
//! XLSX parsers. Each caller supplies its theme lookups and its style cascade.

use roxmltree::Node;
use serde::{Deserialize, Serialize};

use crate::blip::mime_from_ext;
use crate::ns::is_r_ns;
use crate::xml_node::{attr, child};

/// Bullet / list-item marker for a paragraph
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(tag = "type", rename_all = "camelCase")]
pub enum Bullet {
    /// Explicitly no bullet (buNone)
    None,
    /// No bullet element present – inherit from layout/master
    Inherit,
    /// Character bullet (buChar)
    #[serde(rename_all = "camelCase")]
    Char {
        #[serde(rename = "char")]
        ch: String,
        color: Option<String>,
        /// Size as % of text size (100.0 = same size)
        size_pct: Option<f64>,
        /// `<a:buSzPts>` (ECMA-376 §21.1.2.4.10) — an ABSOLUTE marker size in
        /// points (18.0 = 18pt), independent of the run size. Mutually exclusive
        /// with `size_pct` (both are the one `EG_TextBulletSize` choice). Omitted
        /// from the JSON when absent (serde skip), so existing bullets that carry
        /// no `buSzPts` serialize byte-identically.
        #[serde(skip_serializing_if = "Option::is_none")]
        #[serde(default)]
        size_pts: Option<f64>,
        font_family: Option<String>,
    },
    /// Auto-numbered bullet (buAutoNum)
    #[serde(rename_all = "camelCase")]
    AutoNum {
        num_type: String,
        start_at: Option<u32>,
        /// `<a:buClr>` (ECMA-376 §21.1.2.4.4) — the marker colour. `None` means
        /// no explicit buClr, so the renderer falls back to the buClrTx default
        /// (§21.1.2.4.5 — the first run's colour). Always serialized (like the
        /// `Char` variant's `color`) so the TS side sees a stable `color` key.
        color: Option<String>,
        /// `<a:buSzPct>` as a percentage of the first run's text size.
        size_pct: Option<f64>,
        /// `<a:buSzPts>` as an absolute marker size in points.
        #[serde(skip_serializing_if = "Option::is_none")]
        #[serde(default)]
        size_pts: Option<f64>,
        /// Explicit `<a:buFont typeface>`; None means follow the first run.
        font_family: Option<String>,
    },
    /// Picture bullet (buBlip) — ECMA-376 §21.1.2.4.2 `<a:buBlip><a:blip
    /// r:embed="rIdN"/></a:buBlip>`. The `r:embed` is resolved to the blip's
    /// embedded **zip path** (e.g. "ppt/media/image1.png") + mime at parse time,
    /// exactly like `Fill::Image`; the renderer fetches the bytes lazily by path.
    /// `size_pct` carries `<a:buSzPct>` (§21.1.2.4.9) as a fraction of 100 (e.g.
    /// 80.0 = 80% of the text size); None means the spec default of 100%.
    #[serde(rename_all = "camelCase")]
    Blip {
        /// Embedded zip path of the bullet image (e.g. "ppt/media/image1.png").
        image_path: String,
        /// MIME type of the blip at `image_path` (e.g. `image/png`).
        mime_type: String,
        /// `<a:buSzPct val>` as a percentage (100.0 = same size as text). None
        /// when no explicit `<a:buSzPct>` is present (renderer uses 100%).
        size_pct: Option<f64>,
        /// `<a:buSzPts val>` (ECMA-376 §21.1.2.4.10) — an ABSOLUTE marker size in
        /// points, independent of the text size. Mutually exclusive with
        /// `size_pct`. Omitted from the JSON when absent (serde skip).
        #[serde(skip_serializing_if = "Option::is_none")]
        #[serde(default)]
        size_pts: Option<f64>,
    },
}

/// The marker choice of a bullet (ECMA-376 §21.1.2.4 EG_TextBullet:
/// `buNone`/`buAutoNum`/`buChar`/`buBlip`). Separate from the three decoration
/// groups (colour/size/typeface) so each inherits independently across the
/// style cascade — see [`BulletProps`].
#[derive(Clone, Debug, PartialEq, Serialize)]
pub enum BuMarker {
    /// `<a:buNone>` — explicitly no marker (§21.1.2.4.8).
    None,
    /// `<a:buChar char="…">` (§21.1.2.4.3).
    Char(String),
    /// `<a:buAutoNum type startAt>` (§21.1.2.4.1).
    AutoNum {
        num_type: String,
        start_at: Option<u32>,
    },
    /// `<a:buBlip>` resolved to an embedded zip path + mime (§21.1.2.4.2).
    Blip {
        image_path: String,
        mime_type: String,
    },
}

/// Bullet colour group (ECMA-376 §21.1.2.4 EG_TextBulletColor): an explicit
/// `<a:buClr>` colour or `<a:buClrTx>` "follow the run's text colour". Absence
/// is modelled by the enclosing `Option` (inherit from a lower style tier).
#[derive(Clone, Debug, PartialEq, Serialize)]
pub enum BuColor {
    /// `<a:buClrTx>` (§21.1.2.4.5) — follow the text run's colour.
    FollowText,
    /// `<a:buClr>` (§21.1.2.4.4) — explicit resolved colour (hex, no '#').
    Color(String),
}

/// Bullet typeface group (EG_TextBulletTypeface): `<a:buFont>` explicit or
/// `<a:buFontTx>` follow-text. Absence = inherit (enclosing `Option`).
#[derive(Clone, Debug, PartialEq, Serialize)]
pub enum BuFont {
    /// `<a:buFontTx>` (§21.1.2.4.7) — follow the text run's font.
    FollowText,
    /// `<a:buFont typeface>` (§21.1.2.4.6) — explicit resolved typeface.
    Font(String),
}

/// Bullet size group (EG_TextBulletSize): `<a:buSzTx>` follow-text,
/// `<a:buSzPct>` percent-of-text, or `<a:buSzPts>` absolute point size. Absence =
/// inherit (enclosing `Option`). The three are members of one `xsd:choice`, so at
/// most one is present at a level; whichever is present BLOCKS a lower-tier size.
///
/// `Pct` and `Pts` are separate variants (never both) because they collapse to
/// distinct resolved fields — `sizePct` (percent of the run size, resolved at
/// draw time) and `sizePts` (absolute points, run-independent) — on the [`Bullet`]
/// contract. Keeping them apart lets the renderer honour absolute-point bullets
/// (§21.1.2.4.10) while the cascade still treats the whole size group uniformly.
#[derive(Clone, Debug, PartialEq, Serialize)]
pub enum BuSize {
    /// `<a:buSzTx>` (§21.1.2.4.11) — follow the text run's size.
    FollowText,
    /// `<a:buSzPct val>` (§21.1.2.4.9) — percentage of text size (100.0 = 100%).
    Pct(f64),
    /// `<a:buSzPts val>` (§21.1.2.4.10) — absolute size in points (18.0 = 18pt).
    Pts(f64),
}

/// A paragraph's bullet as FOUR independent choice groups (ECMA-376 §21.1.2.4:
/// `CT_TextParagraphProperties` carries EG_TextBulletColor, EG_TextBulletSize,
/// EG_TextBulletTypeface and EG_TextBullet as separate optional children). Each
/// group inherits per-property across the master → layout → txBody-lstStyle →
/// paragraph-pPr cascade, so a decoration declared in one tier survives onto a
/// marker declared in another (PowerPoint resolves each group independently).
/// `None` on a field means "not specified here — inherit from a lower tier";
/// this is the state that whole-`Bullet` merging could not represent, which is
/// why cross-tier splits (e.g. master `buAutoNum` + slide `buClr`) lost the
/// higher-priority colour/size/font. Collapsed into the serialized [`Bullet`]
/// contract at the leaf via [`BulletProps::resolve`].
#[derive(Clone, Debug, Default, PartialEq, Serialize)]
pub struct BulletProps {
    pub marker: Option<BuMarker>,
    pub color: Option<BuColor>,
    pub font: Option<BuFont>,
    pub size: Option<BuSize>,
}

impl BulletProps {
    /// True when no group is specified (all inherit). A level with only a
    /// decoration (e.g. `buClr` but no marker) is NOT inherit — it must survive
    /// the cascade to reach an inherited marker.
    pub fn is_inherit(&self) -> bool {
        self.marker.is_none() && self.color.is_none() && self.font.is_none() && self.size.is_none()
    }

    /// Field-wise merge: for each group `primary` wins when it specifies that
    /// group, else `fallback` supplies it. An explicit `*Tx` (follow-text) value
    /// counts as "specified" and therefore BLOCKS a lower tier — that is the
    /// whole point of e.g. `buClrTx` over an inherited `buClr`.
    pub fn merge(primary: &BulletProps, fallback: &BulletProps) -> BulletProps {
        BulletProps {
            marker: primary.marker.clone().or_else(|| fallback.marker.clone()),
            color: primary.color.clone().or_else(|| fallback.color.clone()),
            font: primary.font.clone().or_else(|| fallback.font.clone()),
            size: primary.size.clone().or_else(|| fallback.size.clone()),
        }
    }

    /// Collapse the resolved groups into the serialized [`Bullet`] the renderer
    /// consumes. Collapsing happens ONLY at the leaf (never mid-cascade), so the
    /// follow-text-vs-inherit distinction is preserved while merging:
    /// - colour: `Color(c)` → `Some(c)`; `FollowText`/inherit → `None` (the
    ///   renderer already treats `None` as "follow the run's colour");
    /// - size: `Pct(p)` → `size_pct = Some(p)`; `Pts(p)` → `size_pts = Some(p)`
    ///   (§21.1.2.4.10, absolute points); `FollowText`/inherit → both `None`. The
    ///   two size fields are mutually exclusive (one `xsd:choice`);
    /// - font: `Font(f)` → `Some(f)`; `FollowText`/inherit → `None`.
    ///   Auto-number markers retain both font and size because their glyph
    ///   metrics determine whether multi-digit labels fit the hanging gutter.
    ///   Picture markers retain size but have no applicable font.
    pub fn resolve(&self) -> Bullet {
        let color = match &self.color {
            Some(BuColor::Color(c)) => Some(c.clone()),
            _ => None,
        };
        let size_pct = match &self.size {
            Some(BuSize::Pct(v)) => Some(*v),
            _ => None,
        };
        // Absolute-point size (§21.1.2.4.10). Exclusive with `size_pct` above (one
        // `xsd:choice`), so at most one of the two is `Some` on a resolved bullet.
        let size_pts = match &self.size {
            Some(BuSize::Pts(v)) => Some(*v),
            _ => None,
        };
        let font_family = match &self.font {
            Some(BuFont::Font(f)) => Some(f.clone()),
            _ => None,
        };
        match &self.marker {
            None => Bullet::Inherit,
            Some(BuMarker::None) => Bullet::None,
            Some(BuMarker::Char(ch)) => Bullet::Char {
                ch: ch.clone(),
                color,
                size_pct,
                size_pts,
                font_family,
            },
            Some(BuMarker::AutoNum { num_type, start_at }) => Bullet::AutoNum {
                num_type: num_type.clone(),
                start_at: *start_at,
                color,
                size_pct,
                size_pts,
                font_family,
            },
            Some(BuMarker::Blip {
                image_path,
                mime_type,
            }) => Bullet::Blip {
                image_path: image_path.clone(),
                mime_type: mime_type.clone(),
                size_pct,
                size_pts,
            },
        }
    }
}

/// Parse the marker choice group (ECMA-376 §21.1.2.4 EG_TextBullet) from a pPr /
/// lvlNpPr node. The four members are an `xsd:choice`; PowerPoint files carry at
/// most one, but we keep the historical precedence `buNone > buBlip > buChar >
/// buAutoNum` for robustness against malformed inputs.
///
/// `resolve_blip` maps a `<a:buBlip><a:blip r:embed>` rId to the bullet image's
/// embedded **zip path** (§21.1.2.4.2), using the rels + part directory of
/// whichever tier this node belongs to (slide paragraph / txBody lstStyle /
/// layout / master), mirroring how `parse_blip_fill` resolves image fills. A
/// `buBlip` whose embed can't be resolved (dangling rId) yields `None` (no
/// marker) so a lower style tier can still supply one.
fn parse_bullet_marker<F: FnMut(&str) -> Option<String>>(
    p_pr: Node<'_, '_>,
    resolve_blip: &mut F,
) -> Option<BuMarker> {
    // Explicit "no bullet"
    if child(p_pr, "buNone").is_some() {
        return Some(BuMarker::None);
    }

    // Picture bullet (buBlip) — only a resolvable embed emits a marker.
    if let Some(bu_blip) = child(p_pr, "buBlip") {
        if let Some(image_path) = child(bu_blip, "blip")
            .and_then(|b| {
                b.attributes()
                    .find(|a| a.name() == "embed" && is_r_ns(a.namespace()))
            })
            .and_then(|rid| resolve_blip(rid.value()))
        {
            let mime_type = mime_from_ext(&image_path).to_owned();
            return Some(BuMarker::Blip {
                image_path,
                mime_type,
            });
        }
        // Dangling embed: fall through so a lower tier's marker can supply one.
    }

    // Character bullet
    if let Some(bu_char) = child(p_pr, "buChar") {
        // CT_TextCharBullet's attribute is schema-typed as a string. Flattened
        // SmartArt caches can nevertheless repeat one marker (for example
        // `••`) even though PowerPoint paints it once. Collapse only that
        // duplicate-marker form; preserve genuinely multi-character values.
        let ch = attr(&bu_char, "char")
            .map(|value| {
                let mut chars = value.chars();
                let first = chars.next();
                match first {
                    Some(marker) if chars.clone().count() > 0 && chars.all(|ch| ch == marker) => {
                        marker.to_string()
                    }
                    _ => value,
                }
            })
            .unwrap_or_else(|| "\u{2022}".into()); // •
        return Some(BuMarker::Char(ch));
    }

    // Auto-numbered bullet
    if let Some(bu_auto) = child(p_pr, "buAutoNum") {
        let num_type = attr(&bu_auto, "type").unwrap_or_else(|| "arabicPeriod".into());
        // ST_TextBulletStartAtNum (dml-main.xsd) is 1..=32767. An
        // out-of-range value is schema-invalid and is treated as absent
        // (default 1); keeping it would let the renderer build a roman
        // numeral millions of characters long per paragraph.
        let start_at = attr(&bu_auto, "startAt")
            .and_then(|v| v.parse::<u32>().ok())
            .filter(|v| (1..=32_767).contains(v));
        return Some(BuMarker::AutoNum { num_type, start_at });
    }

    None
}

/// Parse a `<a:buSzPct val>` value into a percentage of the text size (100.0 =
/// 100%). ECMA-376's `ST_TextBulletSizePercent` has two lexical forms: the
/// Transitional integer in thousandths of a percent (`"100000"` = 100%, what
/// PowerPoint writes) and the Strict percentage string (`"111%"`, as in the
/// spec's own example, §21.1.2.4.9). Accept both; a trailing `%` selects the
/// direct-percentage reading.
pub fn parse_bu_sz_pct(val: &str) -> Option<f64> {
    let v = val.trim();
    match v.strip_suffix('%') {
        Some(pct) => pct.trim().parse::<f64>().ok(),
        None => v.parse::<f64>().ok().map(|n| n / 1000.0),
    }
}

/// Parse a `<a:buSzPts val>` value into an absolute size in points. ECMA-376's
/// attribute type is `ST_TextFontSize` (§21.1.2.4.10 CT_TextBulletSizePoint):
/// an integer in hundredths of a point (`"1800"` = 18pt), exactly like the run
/// `<a:rPr sz>` the parser already divides by 100 elsewhere.
pub fn parse_bu_sz_pts(val: &str) -> Option<f64> {
    val.trim().parse::<f64>().ok().map(|n| n / 100.0)
}

/// Parse a paragraph's four bullet choice groups (ECMA-376 §21.1.2.4) from a
/// `<a:pPr>` / `<a:lvlNpPr>` node into a [`BulletProps`]. Each group is read
/// independently so the cascade can merge them per-property:
/// - colour (EG_TextBulletColor): `<a:buClrTx>` (follow text) or `<a:buClr>`;
/// - size (EG_TextBulletSize): `<a:buSzTx>` (follow text), `<a:buSzPct>` (percent
///   of text) or `<a:buSzPts>` (absolute points, §21.1.2.4.10) — see [`BuSize`];
/// - typeface (EG_TextBulletTypeface): `<a:buFontTx>` (follow text) or `<a:buFont>`;
/// - marker (EG_TextBullet): see [`parse_bullet_marker`].
///
/// A `None` node (no `<a:pPr>`) yields all-inherit. Each group defaults to `None`
/// (inherit) when its elements are absent, so a lower style tier supplies it.
pub fn parse_bullet_props<F: FnMut(&str) -> Option<String>>(
    p_pr: Option<Node<'_, '_>>,
    color: &dyn Fn(Node<'_, '_>) -> Option<String>,
    typeface: &dyn Fn(&str) -> String,
    resolve_blip: &mut F,
) -> BulletProps {
    let p_pr = match p_pr {
        Some(n) => n,
        None => return BulletProps::default(),
    };

    // Colour group (EG_TextBulletColor): buClrTx (§21.1.2.4.5) breaks inheritance
    // and follows the run colour; buClr (§21.1.2.4.4) is explicit.
    let bu_color = if child(p_pr, "buClrTx").is_some() {
        Some(BuColor::FollowText)
    } else {
        child(p_pr, "buClr").and_then(color).map(BuColor::Color)
    };

    // Size group (EG_TextBulletSize xsd:choice): buSzTx (§21.1.2.4.11) follow-text;
    // buSzPct (§21.1.2.4.9) percent-of-text; buSzPts (§21.1.2.4.10) absolute points.
    // At most one is present; check them in schema order so a well-formed level
    // reads deterministically (a stray second element is ignored).
    let size = if child(p_pr, "buSzTx").is_some() {
        Some(BuSize::FollowText)
    } else if let Some(pct) = child(p_pr, "buSzPct")
        .and_then(|n| attr(&n, "val"))
        .and_then(|v| parse_bu_sz_pct(&v))
    {
        Some(BuSize::Pct(pct))
    } else {
        child(p_pr, "buSzPts")
            .and_then(|n| attr(&n, "val"))
            .and_then(|v| parse_bu_sz_pts(&v))
            .map(BuSize::Pts)
    };

    // Typeface group (EG_TextBulletTypeface): buFontTx (§21.1.2.4.7) follow-text;
    // buFont (§21.1.2.4.6) explicit typeface.
    let font = if child(p_pr, "buFontTx").is_some() {
        Some(BuFont::FollowText)
    } else {
        child(p_pr, "buFont")
            .and_then(|n| attr(&n, "typeface"))
            .map(|tf| BuFont::Font(typeface(&tf)))
    };

    let marker = parse_bullet_marker(p_pr, resolve_blip);

    BulletProps {
        marker,
        color: bu_color,
        font,
        size,
    }
}
