use crate::document_projector::{
    docx_is_application_defined_extension_element, docx_understands_namespace,
};
use crate::styles::{parse_run_fmt, RunFmt};
use crate::xml_util::*;
use ooxml_common::blip::mime_from_ext;
use ooxml_common::bounded_xml::MCE_NS;
use ooxml_common::depth::parse_guarded;
use ooxml_common::mce::select_alternate_content;
use ooxml_common::ns::{attr_ns, is_w_ns, relationships};
use ooxml_common::numbering::format_counter;
use ooxml_common::numbering::{CounterEngine, CounterIdentity, LevelFacts};
use std::collections::{BTreeMap, HashMap, HashSet};
use std::rc::Rc;

#[cfg(test)]
#[path = "numbering/restart_tests.rs"]
mod restart_tests;

#[cfg(test)]
#[path = "numbering/legal_tests.rs"]
mod legal_tests;

#[cfg(test)]
#[path = "numbering/counter_instance_tests.rs"]
mod counter_instance_tests;

#[cfg(test)]
#[path = "numbering/word_ilvl_tests.rs"]
pub(crate) mod word_ilvl_tests;

/// Word's paragraph level byte (DOCX `w:ilvl` after its lexical narrowing;
/// see the DOCX adapter) mapped to the level that paints the marker and the
/// level whose counter advances. Separate the formatting source from the
/// advancing counter. ECMA-376 Part 1
/// §17.9 defines only the reference/definition relationship; MS-OI29500
/// §2.1.277 documents Word's 0..255 authoring limit, not its malformed-value
/// rendering. These branches are observations from Word 16.113 controls:
/// every byte 0..255; signed, leading-zero, plus, 2^31 and 2^32 boundaries;
/// a two-level definition; a level-8 replacement; and style-origin numPr.
/// Each control placed levels 0, 1, and 8 before/after the target and checked
/// its marker and subsequent counters. Values 16..255 repeat every 16 bytes;
/// 9..15 have the special first-block behavior encoded below. The fixed `9`
/// is a fresh fallback marker value, even when level 8 has startOverride=20.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct WordLevelUse {
    pub marker_level: Option<u32>,
    pub counter_level: Option<u32>,
    /// `Some(0)` or `Some(9)` uses a display value independent of any counter.
    pub fixed_counter: Option<u32>,
}

pub(crate) fn word_level_use(ilvl: u8) -> WordLevelUse {
    let (marker_level, counter_level, fixed_counter) = match ilvl {
        0..=8 => (Some(u32::from(ilvl)), Some(u32::from(ilvl)), None),
        9..=12 => (None, None, None),
        13..=14 => (Some(8), None, Some(9)),
        15 => (Some(0), Some(0), None),
        _ => match ilvl % 16 {
            level @ 0..=7 => (Some(8), Some(u32::from(level)), Some(0)),
            8 => (Some(8), Some(8), None),
            _ => (Some(8), None, Some(9)),
        },
    };
    WordLevelUse {
        marker_level,
        counter_level,
        fixed_counter,
    }
}

/// Word 16.113's display of a counter reset by an ilvl byte in 16..255.
/// Forty-three supported number formats were measured with level-8 `%9` and
/// `ilvl=16`; multi-placeholder controls checked zero formatting on `%1`..`%8`.
/// The ordinary format_counter(0) intentionally keeps its existing library
/// semantics for unrelated start=0 documents.
fn format_word_synthetic_zero(format: &str) -> String {
    match format {
        "lowerRoman" | "upperRoman" | "lowerLetter" | "upperLetter" | "arabicAlpha"
        | "arabicAbjad" | "russianLower" | "russianUpper" | "thaiLetters" | "hindiVowels"
        | "hindiConsonants" | "hebrew1" | "hebrew2" | "none" | "bullet" => String::new(),
        "decimalZero" => "00".to_string(),
        "numberInDash" => "- 0 -".to_string(),
        "decimalFullWidth" => "０".to_string(),
        "thaiNumbers" => "๐".to_string(),
        "hindiNumbers" => "०".to_string(),
        "ideographDigital"
        | "japaneseDigitalTenThousand"
        | "japaneseCounting"
        | "chineseCountingThousand"
        | "japaneseLegal" => "〇".to_string(),
        "koreanDigital" | "koreanCounting" => "영".to_string(),
        "koreanDigital2" => "零".to_string(),
        "taiwaneseDigital" | "chineseCounting" | "taiwaneseCounting" => "○".to_string(),
        "taiwaneseCountingThousand" | "chineseLegalSimplified" | "ideographLegalTraditional" => {
            "零".to_string()
        }
        _ => format_counter(0, format),
    }
}

/// The authored paragraph reference is an XML Schema integer (ECMA-376 Part 1
/// §17.9.3). Word 16.113's measured display path first narrows its decimal
/// value to a byte, even for negative and >32-bit values. The lexical parser
/// reduces each digit before the next one, so an arbitrarily long attribute
/// cannot overflow or allocate in proportion to its numeric value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum WordIlvlLexicalError {
    Whitespace,
    NonDecimal,
}

pub(crate) fn parse_word_ilvl(raw: &str) -> Result<u8, WordIlvlLexicalError> {
    if raw.is_empty() {
        // Four normal-open controls, including a clean-state retry of the
        // identical file that once showed an open error, select level 0.
        return Ok(0);
    }
    if raw.bytes().any(|byte| byte.is_ascii_whitespace()) {
        return Err(WordIlvlLexicalError::Whitespace);
    }
    let (negative, digits) = match raw.as_bytes().first() {
        Some(b'+') => (false, &raw[1..]),
        Some(b'-') => (true, &raw[1..]),
        _ => (false, raw),
    };
    if digits.is_empty() || !digits.bytes().all(|byte| byte.is_ascii_digit()) {
        return Err(WordIlvlLexicalError::NonDecimal);
    }
    let mut residue: u16 = 0;
    for byte in digits.bytes() {
        residue = residue
            .checked_mul(10)
            .and_then(|value| value.checked_add(u16::from(byte - b'0')))
            .ok_or(WordIlvlLexicalError::NonDecimal)?
            % 256;
    }
    let residue = if negative {
        (256 - residue) % 256
    } else {
        residue
    };
    Ok(residue as u8)
}

/// A stable parser envelope. The browser and Node adapters reconstruct this as
/// a typed DOCX load error; it must bypass the ordinary degraded-document path.
pub(crate) const WORD_ILVL_ERROR_PREFIX: &str = "OOXML_DOCX_ILVL:";

/// Word 16.113 showed an open-error dialog for tested `" 8 "` and `"abc"`.
/// Empty values reopened normally in four controls and select level 0; the
/// initial open error for one identical file is retained in the local evidence
/// as an unstable opening observation, not a universal input rule. Reject other
/// whitespace/non-decimal lexical forms as a deterministic library policy; no
/// normal-open control establishes their marker or counter behavior.
#[derive(Clone, Default)]
struct IlvlMceScope {
    ignorable: HashSet<String>,
    process_content: HashSet<(String, String)>,
}

/// ECMA-376 Part 3 §9.3: inspect only the branch this DOCX consumer selects.
/// `mc:Ignorable` suppresses unknown subtrees unless `mc:ProcessContent`
/// requests their children, and application-defined extension lists are opaque.
/// The same visitor guards native and streamed loading, including other stories.
fn visit_effective_word_nodes(
    root: roxmltree::Node,
    mut visit: impl FnMut(roxmltree::Node) -> Result<(), String>,
) -> Result<(), String> {
    let mut stack = vec![(root, Rc::new(IlvlMceScope::default()))];
    while let Some((node, inherited)) = stack.pop() {
        if !node.is_element() {
            continue;
        }
        let mut scope = inherited;
        let ignorable = node.attribute((MCE_NS, "Ignorable"));
        let process_content = node.attribute((MCE_NS, "ProcessContent"));
        if ignorable.is_some() || process_content.is_some() {
            let mut next = (*scope).clone();
            for prefix in ignorable.unwrap_or_default().split_whitespace() {
                if let Some(uri) = node.lookup_namespace_uri(Some(prefix)) {
                    next.ignorable.insert(uri.to_string());
                }
            }
            for qname in process_content.unwrap_or_default().split_whitespace() {
                if let Some((prefix, local)) = qname.split_once(':') {
                    if let Some(uri) = node.lookup_namespace_uri(Some(prefix)) {
                        next.process_content
                            .insert((uri.to_string(), local.to_string()));
                    }
                }
            }
            scope = Rc::new(next);
        }
        let namespace = node.tag_name().namespace();
        let local = node.tag_name().name();
        if namespace == Some(MCE_NS) && local == "AlternateContent" {
            if let Some(selected) = select_alternate_content(node, &docx_understands_namespace) {
                stack.push((selected, scope));
            }
            continue;
        }
        if docx_is_application_defined_extension_element(namespace, local) {
            continue;
        }
        if let Some(uri) = namespace {
            if scope.ignorable.contains(uri)
                && !docx_understands_namespace(uri)
                && !scope
                    .process_content
                    .contains(&(uri.to_string(), local.to_string()))
                && !scope
                    .process_content
                    .contains(&(uri.to_string(), "*".to_string()))
            {
                continue;
            }
        }
        visit(node)?;
        for child in node.children().rev() {
            stack.push((child, Rc::clone(&scope)));
        }
    }
    Ok(())
}

pub(crate) fn validate_paragraph_ilvls(root: roxmltree::Node) -> Result<(), String> {
    visit_effective_word_nodes(root, |node| {
        if !is_w_ns(node.tag_name().namespace()) || node.tag_name().name() != "ilvl" {
            return Ok(());
        }
        let Some(raw) = attr_w(node, "val") else {
            // A present ilvl without its required val was not a measured class;
            // retain the parser's pre-existing level-0 fallback for this case.
            return Ok(());
        };
        if let Err(reason) = parse_word_ilvl(&raw) {
            let kind = match reason {
                WordIlvlLexicalError::Whitespace => "whitespace",
                WordIlvlLexicalError::NonDecimal => "non-decimal",
            };
            return Err(format!("{WORD_ILVL_ERROR_PREFIX}cannot-open:{kind}"));
        }
        Ok(())
    })
}

pub(crate) fn validate_level_definitions(root: roxmltree::Node) -> Result<(), String> {
    // MS-OI29500 §2.1.280(a): Word does not load a numbering-level definition
    // with ilvl outside 0..8. A lvlOverride may contain a complete w:lvl, so
    // check both abstract definitions and instance replacements. The measured
    // level-9 replacement invokes Word's Open and Repair prompt.
    visit_effective_word_nodes(root, |node| {
        if !is_w_ns(node.tag_name().namespace()) || node.tag_name().name() != "lvl" {
            return Ok(());
        }
        if let Some(raw) = attr_w(node, "ilvl") {
            if !raw.parse::<u8>().is_ok_and(|level| level <= 8) {
                return Err(format!(
                    "{WORD_ILVL_ERROR_PREFIX}repair-required:level-definition"
                ));
            }
        }
        Ok(())
    })
}

/// Parse a single VML CSS length (e.g. `width:9pt`) from a `style` attribute
/// into pt. Supports the units Word emits for picture-bullet shapes: `pt`
/// (1pt), `in` (72pt), `pc`/`pi` (12pt), `cm` (28.3465pt), `mm` (2.83465pt). A
/// bare number with no unit is treated as pt (VML's default user unit for
/// shapes is the point). Returns `None` when the property is absent or
/// unparseable.
fn vml_style_len(style: &str, prop: &str) -> Option<f64> {
    for decl in style.split(';') {
        let (k, v) = decl.split_once(':')?;
        if k.trim() != prop {
            continue;
        }
        return parse_measure_to_pt(v, 1.0);
    }
    None
}

#[derive(Debug, Clone)]
pub struct LevelDef {
    pub format: String,   // "decimal" | "bullet" | etc.
    pub text: String,     // lvlText val, e.g. "%1." or "•"
    pub indent_left: f64, // pt — w:ind@left ≡ logical START indent (§17.3.1.12)
    /// Whether `indent_left` came from this level's authored `w:ind@left`.
    /// Otherwise it is 0 and the lower style layers supply the indent.
    pub indent_left_authored: bool,
    /// pt — w:ind@right ≡ logical END indent (Part 4 §14.11.2). RTL list levels
    /// carry their indent here (the renderer maps it to the physical left side).
    pub indent_right: Option<f64>,
    /// pt — SIGNED first-line indent (§17.3.1.12): `w:hanging` ⇒ negative (the
    /// marker hangs left of the body), `w:firstLine` ⇒ positive (an additional
    /// first-line indent). Mirrors how `styles.rs` stores a direct `w:ind`.
    pub indent_first: f64,
    /// §17.3.1.12 character-unit indents of the level's `w:ind` (character
    /// units; signed first line), as `ParaFmt` stores them. They join the
    /// paragraph's character-indent cascade at the level's layer
    /// (parser/paragraph_indents.rs `numbered_character_indents`).
    pub indent_left_chars: Option<f64>,
    pub indent_right_chars: Option<f64>,
    pub indent_first_chars: Option<f64>,
    /// §17.9.6 level pPr `w:tabs`: custom stops the level contributes to the
    /// paragraph cascade at the level's layer (see parser/paragraph.rs). Windows Word
    /// 16.0 uses them for a list item's suffix tab (#1883 controls B6/B8).
    pub tab_stops: Option<Vec<(f64, String, String)>>,
    /// Whether `indent_first` came from authored `w:hanging` / `w:firstLine`.
    pub indent_first_authored: bool,
    /// pt — POSITIVE magnitude of the first-line indent (= `indent_first.abs()`).
    /// Distinct from `indent_first` because the renderer uses it as the marker's
    /// tab-advance distance (§17.9.6 + §17.3.1.38, suff=tab), which is unsigned.
    pub tab: f64,
    /// ECMA-376 §17.9.28 `<w:suff>` — what follows the number text: "tab"
    /// (default), "space", or "nothing". Controls where the body text starts
    /// relative to the marker on the first line.
    pub suff: String,
    /// ECMA-376 §17.9.8 `<w:lvlJc>` — marker justification at its reference
    /// position: "left" (default, marker LEFT edge at the hanging-indent
    /// position), "right" (marker RIGHT edge there — period-aligned roman/decimal
    /// numerals), or "center". `<w:start>` is unrelated.
    pub lvl_jc: String,
    pub start: u32,
    /// ECMA-376 17.9.10: one-based last ancestor that resets this level.
    /// Zero means never; absence (or an invalid index) uses the previous level.
    restart: Option<u32>,
    /// ECMA-376 17.9.4: use decimal for every placeholder in this level's
    /// marker, without changing the referenced levels' own number formats.
    legal: bool,
    /// ECMA-376 §17.9.6 `<w:lvl><w:rPr>` — the level's run (character) properties
    /// for the number/bullet glyph itself. Merged OVER the paragraph's resolved
    /// run formatting at use-site so the marker's font axes (ascii/eastAsia)
    /// resolve through the same chain a body run uses. Often only carries a bare
    /// `<w:rFonts w:hint="eastAsia"/>` (no explicit typeface), in which case every
    /// axis is `None` and the marker simply inherits the paragraph's fonts.
    pub rpr: RunFmt,
    /// ECMA-376 §17.9.9 `<w:lvlPicBulletId w:val="N"/>` — when present, the
    /// level's marker is the image defined by the `<w:numPicBullet>` whose
    /// `numPicBulletId` is N (§17.9.20), drawn in place of `text`. Resolved at
    /// parse time to the bullet image's zip path (+ MIME + pt size from the
    /// `<v:shape style>`). `None` ⇒ ordinary text/glyph marker.
    pub pic_bullet: Option<PicBullet>,
    /// ECMA-376 §17.9.23 `<w:lvl><w:pStyle w:val>` — the styleId of the
    /// paragraph style ASSOCIATED with this level. Paragraphs of that style
    /// "shall automatically utilize this numbering level", and the ilvl carried
    /// by the STYLE's own `numPr` "shall be ignored" in its favor. Resolved via
    /// [`NumberingMap::level_for_style`] into each style's numbering level after
    /// both parts are parsed (see `StyleMap::resolve_numbering_level_backlinks`).
    /// `None` ⇒ no style association on this level.
    pub p_style: Option<String>,
    /// §17.9.6 level pPr `w:framePr` (§17.3.1.11). It joins the paragraph's
    /// frame cascade at the level's layer (`level_frame_cascade` in
    /// parser/numbering_marker.rs), like the level's indents and tabs.
    pub frame_pr: Option<Box<crate::styles::FramePrFacts>>,
}

/// ECMA-376 §17.9.20 `<w:numPicBullet>` — an image used as a list marker. The
/// image is defined by a VML `<w:pict><v:shape><v:imagedata r:id="…"/>` whose
/// `r:id` resolves through `word/_rels/numbering.xml.rels` to a media part, and
/// whose `<v:shape style="width:..;height:..">` carries the marker size.
#[derive(Debug, Clone)]
pub struct PicBullet {
    /// Zip path of the bullet image (e.g. `word/media/image1.gif`), resolved
    /// from the `<v:imagedata r:id>` via the numbering part's relationships.
    pub image_path: String,
    /// MIME type derived from the part extension (e.g. `image/gif`).
    pub mime_type: String,
    /// Marker width in pt, from the `<v:shape style="width:..">`. `None` when the
    /// shape style omits a width — ECMA-376 §17.9.20 derives the picture-bullet
    /// size from the drawing's own extent and defines no fallback dimension, so we
    /// surface the absence and let the renderer fall back to the resolved marker
    /// font size (its single source of truth) rather than inventing a magic pt.
    pub width_pt: Option<f64>,
    /// Marker height in pt, from the `<v:shape style="height:..">`. `None` ⇒ see
    /// {@link PicBullet::width_pt}.
    pub height_pt: Option<f64>,
    /// The picture's natural size in points (`picture_bullet::natural_size_pt`),
    /// resolved from the media part after parsing; `None` when unmeasured.
    pub natural_size_pt: Option<(f64, f64)>,
}

#[derive(Default, Clone)]
pub struct NumberingMap {
    /// Each label also gives its `reference_numbers`.
    pub(crate) records_references: bool,
    /// abstractNumId → declared `w:ilvl` → level. Keyed by the declared ilvl
    /// (§17.9.6), not by the `<w:lvl>` element's position: an abstractNum may
    /// list its levels in any order or leave some out. Ordered by ilvl so walks
    /// over levels (picture-bullet reads) stay deterministic.
    abstract_nums: HashMap<u32, BTreeMap<u32, LevelDef>>,
    /// numId → abstractNumId
    num_to_abstract: HashMap<u32, u32>,
    /// numId → level override starts
    num_overrides: HashMap<u32, HashMap<u32, u32>>,
    /// ECMA-376 §17.9.7 — numId → per-level FULL `<w:lvl>` replacements from
    /// `<w:num><w:lvlOverride><w:lvl>`: "the numbering level formatting which
    /// shall be substituted for the given numbering level of the abstract
    /// definition". A replacement alone does not immediately restart a live
    /// counter (`startOverride`, tracked in `num_overrides`, does that). Its
    /// `lvlRestart` still controls later ancestor-triggered resets. Consulted
    /// before the abstract's levels in `get_level`,
    /// so lvlText/numFmt/indents/rPr/pStyle all substitute per-numId.
    num_level_overrides: HashMap<u32, BTreeMap<u32, LevelDef>>,
    /// Per-**abstractNumId** per-level counter. ECMA-376 §17.9.1 and §17.9.15
    /// define abstract numbering definitions and concrete numbering instances;
    /// they do not by themselves establish this runtime counter-store policy.
    /// The §17.9.26 `startOverride` example establishes shared restart behavior:
    /// numIds 5, 5, 6, 5 on one abstractNum produce 1, 2, 1, 2. The wider alias
    /// and full-level-replacement policy is bounded native-Word compatibility
    /// evidence (see `counter_instance_tests`). The shared engine uses disjoint
    /// `CounterIdentity` variants so an unresolved numId gets a disjoint counter
    /// instead of colliding with an abstractNumId. It also owns the (numId,
    /// level) pairs already advanced at
    /// least once. A numId carrying a
    /// `<w:lvlOverride><w:startOverride>` restarts the shared abstract counter
    /// only on its FIRST appearance at that level. ECMA-376 §17.9.26 defines
    /// `startOverride` and demonstrates its reset propagating across numIds on
    /// one abstractNum; applying it only once per numId follows measured
    /// native-Word compatibility behavior.
    counters: CounterEngine<u32, u32, u32>,
    /// The labels resolved since `record_labels`, `None` when not recording.
    labels: Option<Vec<ResolvedLabel>>,
}

/// One counted paragraph: its numbering reference and the label text, `None`
/// where the reference shows no label.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct ResolvedLabel {
    pub(crate) num_id: u32,
    pub(crate) level: u32,
    pub(crate) text: Option<String>,
}

/// Parse one `<w:lvl>` element (ECMA-376 §17.9.6) into a [`LevelDef`].
///
/// Shared by the two places a level definition may appear: inside
/// `<w:abstractNum>` (§17.9.1) and as the FULL replacement inside a
/// `<w:num><w:lvlOverride>` (§17.9.7 — "the numbering level formatting which
/// shall be substituted for the given numbering level").
fn parse_level_def(lvl_node: roxmltree::Node, pic_bullets: &HashMap<u32, PicBullet>) -> LevelDef {
    let start = child_w(lvl_node, "start")
        .and_then(|n| attr_w(n, "val"))
        .and_then(|v| v.parse().ok())
        .unwrap_or(1);
    // ECMA-376 17.9.10 also applies to complete level replacements (17.9.5).
    // MS-OE376 2.1.285(b) records Word ignoring this property in replacements;
    // keep the normative OOXML behavior instead of adding an Office heuristic.
    let restart = child_w(lvl_node, "lvlRestart")
        .and_then(|n| attr_w(n, "val"))
        .and_then(|v| v.parse::<u32>().ok());
    let legal = bool_prop(lvl_node, "isLgl").unwrap_or(false);
    let format = child_w(lvl_node, "numFmt")
        .and_then(|n| attr_w(n, "val"))
        .unwrap_or_else(|| "decimal".to_string());
    let text = child_w(lvl_node, "lvlText")
        .and_then(|n| attr_w(n, "val"))
        .unwrap_or_else(|| "%1.".to_string());
    let ind_node = child_w(lvl_node, "pPr").and_then(|p| child_w(p, "ind"));
    // §17.3.1.12: an indent that no layer defines is zero. A level without
    // @left (an RTL level carries its indent in @right ≡ end instead) or
    // without w:ind adds no start indent; §17.9.6 names no default by depth.
    let indent_left_authored = ind_node.and_then(|i| attr_w(i, "left")).is_some();
    let indent_left = ind_node
        .and_then(|i| attr_w(i, "left"))
        .map(|v| twips_to_pt(&v))
        .unwrap_or(0.0);
    let indent_right = ind_node
        .and_then(|i| attr_w(i, "right"))
        .map(|v| twips_to_pt(&v));
    // §17.3.1.12: a first-line indent is EITHER `w:hanging` (negative —
    // the marker hangs left of the body) OR `w:firstLine` (positive — an
    // additional first-line indent); `hanging` wins when both appear, the
    // same precedence `styles.rs` applies to a direct `w:ind`. Keep the
    // SIGN in `indent_first`; `tab` keeps the positive magnitude for the
    // marker's tab-advance.
    let indent_first_authored = ind_node
        .is_some_and(|i| attr_w(i, "hanging").is_some() || attr_w(i, "firstLine").is_some());
    let indent_first = ind_node
        .and_then(|i| {
            attr_w(i, "hanging")
                .map(|v| -twips_to_pt(&v))
                .or_else(|| attr_w(i, "firstLine").map(|v| twips_to_pt(&v)))
        })
        // §17.3.1.12: a level without hanging/firstLine has a zero first-line
        // indent and its marker stands at @left (#1883 control A7).
        .unwrap_or(0.0);
    let tab = indent_first.abs();
    // §17.9.28: absent <w:suff> means "tab".
    let suff = child_w(lvl_node, "suff")
        .and_then(|n| attr_w(n, "val"))
        .unwrap_or_else(|| "tab".to_string());
    // §17.9.8 `<w:lvlJc>` — marker justification; absent ⇒ "left".
    let lvl_jc = child_w(lvl_node, "lvlJc")
        .and_then(|n| attr_w(n, "val"))
        .unwrap_or_else(|| "left".to_string());
    // §17.9.6 — the level's run properties for the marker glyph.
    // Parsed with the SAME `parse_run_fmt` body runs use; theme refs
    // stay as "@theme:<ref>" markers and are resolved at use-site once
    // merged over the paragraph's run formatting.
    let rpr = child_w(lvl_node, "rPr")
        .map(parse_run_fmt)
        .unwrap_or_default();
    // §17.9.9 — resolve the level's picture bullet (if any) against
    // the `<w:numPicBullet>` definitions collected by the caller.
    let pic_bullet = child_w(lvl_node, "lvlPicBulletId")
        .and_then(|n| attr_w(n, "val"))
        .and_then(|v| v.parse::<u32>().ok())
        .and_then(|id| pic_bullets.get(&id).cloned());
    // §17.9.23 — the paragraph style this level is associated with.
    let p_style = child_w(lvl_node, "pStyle").and_then(|n| attr_w(n, "val"));
    let mut level_para = child_w(lvl_node, "pPr")
        .map(crate::styles::parse_para_fmt)
        .unwrap_or_default();
    let frame_pr = level_para.frame_pr.take();
    LevelDef {
        format,
        text,
        indent_left,
        indent_left_authored,
        indent_right,
        indent_first,
        indent_left_chars: level_para.indent_left_chars,
        indent_right_chars: level_para.indent_right_chars,
        indent_first_chars: level_para.indent_first_chars,
        tab_stops: level_para.tab_stops,
        indent_first_authored,
        tab,
        suff,
        lvl_jc,
        start,
        restart,
        legal,
        rpr,
        pic_bullet,
        p_style,
        frame_pr,
    }
}

/// Stands for a text that is not the one of a level: every counter in it, the
/// one of the paragraph's own level too, is then read live.
const MARKED_LEVEL: u32 = 9;

/// The placeholder of each level as `reference_numbers` marks it.
const MARKED_PLACEHOLDERS: [&str; 9] = [
    "\x01%1\0", "\x02%2\0", "\x03%3\0", "\x04%4\0", "\x05%5\0", "\x06%6\0", "\x07%7\0", "\x08%8\0",
    "\x09%9\0",
];

impl NumberingMap {
    /// Count one paragraph and give the level that shows its label with the
    /// label's text. The counters influence a paragraph through this only.
    pub(crate) fn advance_label(&mut self, num_id: u32, level: u32) -> Option<(u32, String)> {
        let action = word_level_use(u8::try_from(level).unwrap_or((level % 256) as u8));
        // Counter mutation is independent of marker availability. A two-level
        // definition still advances its level-0 counter for ilvl=16 while showing
        // no marker, because no level-8 definition supplies the fallback paint.
        let running_counter = action
            .counter_level
            .map(|counter_level| self.advance(num_id, counter_level));
        let label = action
            .marker_level
            .filter(|marker_level| self.get_level(num_id, *marker_level).is_some())
            .map(|marker_level| {
                let text = if action.fixed_counter == Some(0) {
                    self.resolve_text_word_zero(num_id, marker_level)
                } else {
                    let counter = action.fixed_counter.or(running_counter).unwrap_or(0);
                    self.resolve_text(num_id, marker_level, counter)
                };
                (marker_level, text)
            });
        if let Some(labels) = self.labels.as_mut() {
            labels.push(ResolvedLabel {
                num_id,
                level,
                text: label.as_ref().map(|(_, text)| text.clone()),
            });
        }
        label
    }

    /// Record the labels that `resolve` resolves on these counters.
    pub(crate) fn record_labels<T>(
        &mut self,
        resolve: impl FnOnce(&mut Self) -> T,
    ) -> (T, Vec<ResolvedLabel>) {
        self.labels = Some(Vec::new());
        let result = resolve(self);
        (result, self.labels.take().unwrap_or_default())
    }

    /// Count the paragraphs of `labels` again. Where a label comes out
    /// different the counters stay as they were, and the answer is false.
    pub(crate) fn repeat_labels(&mut self, labels: &[ResolvedLabel]) -> bool {
        let mut saved = Vec::with_capacity(labels.len());
        for label in labels {
            let action =
                word_level_use(u8::try_from(label.level).unwrap_or((label.level % 256) as u8));
            if let Some(level) = action.counter_level {
                let identity = counter_identity(&self.num_to_abstract, label.num_id);
                saved.push(self.counters.save(identity, label.num_id, level));
            }
            let text = self
                .advance_label(label.num_id, label.level)
                .map(|(_, text)| text);
            if text != label.text {
                for counter in saved.into_iter().rev() {
                    self.counters.restore(counter);
                }
                return false;
            }
        }
        true
    }

    /// Resolve formatting for separator candidates without advancing a
    /// numbered story's counters, even if a candidate is rejected.
    pub(crate) fn with_isolated_counters<T>(&mut self, resolve: impl FnOnce(&mut Self) -> T) -> T {
        let counters = std::mem::take(&mut self.counters);
        let result = resolve(self);
        self.counters = counters;
        result
    }

    /// Resolve every picture bullet's natural size from its media part.
    pub fn resolve_picture_bullet_natural_sizes(
        &mut self,
        mut natural: impl FnMut(&str) -> Option<(f64, f64)>,
    ) {
        let levels = self
            .abstract_nums
            .values_mut()
            .flat_map(|levels| levels.values_mut())
            .chain(
                self.num_level_overrides
                    .values_mut()
                    .flat_map(|levels| levels.values_mut()),
            );
        for level in levels {
            if let Some(picture) = level.pic_bullet.as_mut() {
                picture.natural_size_pt = natural(&picture.image_path);
            }
        }
    }

    /// Parse `word/numbering.xml`. `media_map` is the numbering part's own
    /// relationship table (rId → zip media path, built from
    /// `word/_rels/numbering.xml.rels`); it is required to resolve the
    /// `<w:numPicBullet>` images (§17.9.20) — an empty map simply yields no
    /// picture bullets, leaving levels on their text/glyph markers.
    pub fn parse(xml: &str, media_map: &HashMap<String, String>) -> Self {
        let mut map = NumberingMap::default();
        let doc = match parse_guarded(xml) {
            Ok(d) => d,
            Err(_) => return map,
        };
        let root = doc.root_element();

        // ECMA-376 §17.9.20 — collect `<w:numPicBullet>` definitions first so
        // each level's `<w:lvlPicBulletId>` (§17.9.9) can resolve against them.
        // The bullet image is a VML `<v:shape><v:imagedata r:id>`; the r:id maps
        // to a media part through the numbering part's rels (`media_map`), and
        // the `<v:shape style="width:..;height:..">` carries the marker size.
        let mut pic_bullets: HashMap<u32, PicBullet> = HashMap::new();
        for pb_node in children_w(root, "numPicBullet") {
            let Some(id) = attr_w(pb_node, "numPicBulletId").and_then(|v| v.parse::<u32>().ok())
            else {
                continue;
            };
            let Some(imagedata) = pb_node
                .descendants()
                .find(|n| n.tag_name().name() == "imagedata")
            else {
                continue;
            };
            // `r:id` lives in the relationships namespace (Transitional or
            // Strict); fall back to the unqualified attribute for defensiveness.
            let Some(rid) = attr_ns(
                &imagedata,
                relationships::TRANSITIONAL,
                relationships::STRICT,
                "id",
            ) else {
                continue;
            };
            let Some(image_path) = media_map.get(rid).cloned() else {
                continue;
            };
            // `<v:shape style="width:9pt;height:9pt">` — VML CSS lengths. The
            // dimension is left as `None` when the style omits it: §17.9.20 has no
            // default picture-bullet size, so the renderer (not the parser)
            // resolves the absence against the marker font size.
            let shape_style = pb_node
                .descendants()
                .find(|n| n.tag_name().name() == "shape")
                .and_then(|n| n.attribute("style"))
                .unwrap_or("");
            let width_pt = vml_style_len(shape_style, "width");
            let height_pt = vml_style_len(shape_style, "height");
            let mime_type = mime_from_ext(&image_path).to_string();
            pic_bullets.insert(
                id,
                PicBullet {
                    image_path,
                    mime_type,
                    width_pt,
                    height_pt,
                    natural_size_pt: None,
                },
            );
        }

        // Parse abstractNum definitions
        let mut style_definitions = HashMap::new();
        let mut style_references = Vec::new();
        for abs_node in children_w(root, "abstractNum") {
            let Some(abs_id_s) = attr_w(abs_node, "abstractNumId") else {
                continue;
            };
            let abs_id: u32 = abs_id_s.parse().unwrap_or(0);
            // §17.9.6 — each `<w:lvl>` names its level with the required
            // `w:ilvl`; the element order carries no meaning.
            let mut levels = BTreeMap::new();
            for lvl_node in children_w(abs_node, "lvl") {
                let Some(ilvl) = attr_w(lvl_node, "ilvl").and_then(|v| v.parse::<u32>().ok())
                else {
                    continue;
                };
                levels.insert(ilvl, parse_level_def(lvl_node, &pic_bullets));
            }
            map.abstract_nums.insert(abs_id, levels);
            if let Some(style) = child_w(abs_node, "styleLink").and_then(|n| attr_w(n, "val")) {
                style_definitions.entry(style).or_insert(abs_id);
            } else if let Some(style) =
                child_w(abs_node, "numStyleLink").and_then(|n| attr_w(n, "val"))
            {
                style_references.push((abs_id, style));
            }
        }
        // §17.9.21 — a definition that only names a numbering style takes the
        // levels of the one that defines the style (§17.9.27). It stays a list
        // of its own, with its own counters.
        for (abs_id, style) in style_references {
            let levels = style_definitions
                .get(&style)
                .and_then(|definition| map.abstract_nums.get(definition))
                .cloned();
            if let Some(levels) = levels {
                map.abstract_nums.insert(abs_id, levels);
            }
        }

        // Parse num → abstractNum
        for num_node in children_w(root, "num") {
            let Some(num_id_s) = attr_w(num_node, "numId") else {
                continue;
            };
            let num_id: u32 = num_id_s.parse().unwrap_or(0);
            if let Some(abs_ref) = child_w(num_node, "abstractNumId").and_then(|n| attr_w(n, "val"))
            {
                let abs_id: u32 = abs_ref.parse().unwrap_or(0);
                map.num_to_abstract.insert(num_id, abs_id);
            }
            // Level overrides
            let mut overrides = HashMap::new();
            let mut level_overrides = BTreeMap::new();
            for lvl_ov in children_w(num_node, "lvlOverride") {
                let ilvl: u32 = attr_w(lvl_ov, "ilvl")
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(0);
                if let Some(start_ov) =
                    child_w(lvl_ov, "startOverride").and_then(|n| attr_w(n, "val"))
                {
                    overrides.insert(ilvl, start_ov.parse().unwrap_or(1));
                }
                // §17.9.7 — a FULL <w:lvl> child substitutes the level's
                // definition for this numId, without an immediate restart.
                if let Some(lvl_node) = child_w(lvl_ov, "lvl") {
                    level_overrides.insert(ilvl, parse_level_def(lvl_node, &pic_bullets));
                }
            }
            if !overrides.is_empty() {
                map.num_overrides.insert(num_id, overrides);
            }
            if !level_overrides.is_empty() {
                map.num_level_overrides.insert(num_id, level_overrides);
            }
        }

        map
    }

    /// ECMA-376 §17.9.15: the abstract numbering definition `num_id`
    /// references, if any.
    pub fn abstract_num_id(&self, num_id: u32) -> Option<u32> {
        self.num_to_abstract.get(&num_id).copied()
    }

    /// The EFFECTIVE level definition for (numId, level): the numId's own
    /// `<w:lvlOverride><w:lvl>` substitution when present (§17.9.7), else the
    /// abstract definition's level (§17.9.6).
    pub fn get_level(&self, num_id: u32, level: u32) -> Option<&LevelDef> {
        if let Some(ov) = self
            .num_level_overrides
            .get(&num_id)
            .and_then(|m| m.get(&level))
        {
            return Some(ov);
        }
        let abs_id = self.num_to_abstract.get(&num_id)?;
        self.abstract_nums.get(abs_id)?.get(&level)
    }

    /// ECMA-376 §17.9.23 — the numbering level ASSOCIATED with a paragraph
    /// style inside the numbering definition that `num_id` references: the
    /// first level whose `<w:pStyle w:val>` equals `style_id`. Paragraphs of
    /// that style "shall automatically utilize this numbering level"; the ilvl
    /// in the STYLE's own `numPr` "shall be ignored" in its favor. Goes through
    /// [`Self::get_level`] so a backlink carried by a per-numId `<w:lvlOverride>`
    /// substitution (§17.9.7) participates too. `None` ⇒ the list has no
    /// association for this style (or the numId dangles). WordprocessingML caps
    /// This model supports nine levels, matching CT_AbstractNum's maximum of
    /// nine lvl children (§A.1); ilvl itself uses ST_DecimalNumber (§17.9.3).
    pub fn level_for_style(&self, num_id: u32, style_id: &str) -> Option<u32> {
        (0..9).find(|&l| {
            self.get_level(num_id, l)
                .is_some_and(|def| def.p_style.as_deref() == Some(style_id))
        })
    }

    /// Advance the counter for (numId, level), resetting deeper levels.
    ///
    /// The counter is keyed by the numId's **abstractNumId**, so all numIds that
    /// share an abstract definition advance one running count. This storage
    /// policy follows measured native-Word behavior; see the `counters` field
    /// doc and `counter_instance_tests`. Each level stores its CURRENT value (not
    /// the next): a level's first appearance shows its `start`, each later
    /// advance adds one. Advancing a level resets descendants whose effective
    /// `lvlRestart` includes that ancestor (17.9.10); by default this means all
    /// deeper levels. Shallower levels are seeded to their `start` so an
    /// ancestor that only prefixes the marker (e.g. `%1.%2`) still resolves when
    /// it is never advanced on its own.
    ///
    /// A numId whose `<w:lvlOverride>` carries a `<w:startOverride>` for this
    /// level RESTARTS the shared abstract counter to the override value on its
    /// first appearance at that level, then increments normally. ECMA-376
    /// §17.9.26 defines `startOverride` and demonstrates the shared reset with
    /// numIds 5, 5, 6, 5 producing 1, 2, 1, 2. The once-per-numId application is
    /// measured native-Word compatibility behavior. Returns the value to display.
    pub fn advance(&mut self, num_id: u32, level: u32) -> u32 {
        let identity = counter_identity(&self.num_to_abstract, num_id);
        let specific = self.specific_levels(num_id);
        let start_override = self
            .num_overrides
            .get(&num_id)
            .and_then(|levels| levels.get(&level))
            .copied();
        let abstract_nums = &self.abstract_nums;
        let level_overrides = &self.num_level_overrides;
        let num_overrides = &self.num_overrides;
        let aliases = &self.num_to_abstract;
        self.counters.advance(
            identity,
            num_id,
            level,
            start_override,
            &specific,
            |index| {
                start_for(
                    num_overrides,
                    abstract_nums,
                    level_overrides,
                    aliases,
                    num_id,
                    index,
                )
            },
            |index| level_facts(abstract_nums, level_overrides, aliases, num_id, index),
        )
    }

    pub fn get_start(&self, num_id: u32, level: u32) -> u32 {
        start_for(
            &self.num_overrides,
            &self.abstract_nums,
            &self.num_level_overrides,
            &self.num_to_abstract,
            num_id,
            level,
        )
    }

    /// Levels with their own definition or `startOverride` for this numId:
    /// the only levels whose start or restart can differ from the defaults.
    fn specific_levels(&self, num_id: u32) -> Vec<u32> {
        let mut levels: Vec<u32> = self
            .num_to_abstract
            .get(&num_id)
            .and_then(|abs| self.abstract_nums.get(abs))
            .map_or_else(Vec::new, |defined| defined.keys().copied().collect());
        if let Some(starts) = self.num_overrides.get(&num_id) {
            levels.extend(starts.keys());
        }
        if let Some(replacements) = self.num_level_overrides.get(&num_id) {
            levels.extend(replacements.keys());
        }
        levels.sort_unstable();
        levels.dedup();
        levels
    }

    /// Resolve the display text for a counter value in the given level.
    ///
    /// ECMA-376 §17.9.11 (`<w:lvlText>`): each `%N` placeholder is the counter
    /// of level `N-1`, formatted with THAT level's own `<w:numFmt>`. A
    /// multi-level marker such as `%1.%2` therefore needs every ancestor
    /// counter, not just the current level's. The current level uses `counter`
    /// (the value `advance` just returned); ancestor levels read their live
    /// counter from `self.counters` — `advance` seeds every shallower level to
    /// its start, so an ancestor that is never itself advanced (e.g. a list
    /// whose level 0 only exists to prefix subsection numbers with a fixed
    /// `start`) still resolves to its start value.
    pub fn resolve_text(&self, num_id: u32, level: u32, counter: u32) -> String {
        self.resolve_text_with_zero_mode(num_id, level, counter, false, None)
    }

    /// Word's malformed paragraph reference can display level 8 with a
    /// synthetic zero while advancing another level. This is a display-only
    /// value, not a live counter. Every supported format and `%1`..`%9` in
    /// level-8 text were measured with Word 16.113; a reset placeholder also
    /// displays its format's synthetic zero until its counter becomes live.
    pub(crate) fn resolve_text_word_zero(&self, num_id: u32, level: u32) -> String {
        self.resolve_text_with_zero_mode(num_id, level, 0, true, None)
    }

    /// `NumberingInfo::reference_numbers` of the paragraph just counted.
    pub(crate) fn reference_numbers(&self, num_id: u32, level: u32) -> Vec<String> {
        let mut numbers = Vec::new();
        for index in 0..=level {
            let own = self.get_level(num_id, index);
            let Some(own) = own.filter(|own| own.format != "bullet") else {
                numbers.push(String::new());
                continue;
            };
            let mut text = own.text.clone();
            for marked in MARKED_PLACEHOLDERS.iter().take(index as usize + 1) {
                text = text.replace(&marked[1..3], marked);
            }
            let marked = LevelFacts {
                start: 0,
                restart: None,
                format: "",
                text: &text,
                legal: own.legal,
            };
            let number =
                self.resolve_text_with_zero_mode(num_id, MARKED_LEVEL, 0, false, Some(marked));
            numbers.push(number);
        }
        numbers
    }

    fn resolve_text_with_zero_mode(
        &self,
        num_id: u32,
        level: u32,
        counter: u32,
        word_zero: bool,
        marked: Option<LevelFacts>,
    ) -> String {
        let identity = counter_identity(&self.num_to_abstract, num_id);
        let start_at = |index| self.get_start(num_id, index);
        let facts = |index| {
            marked.filter(|_| index == level).or_else(|| {
                level_facts(
                    &self.abstract_nums,
                    &self.num_level_overrides,
                    &self.num_to_abstract,
                    num_id,
                    index,
                )
            })
        };
        self.counters.resolve_text_with_formatter(
            identity,
            level,
            counter,
            facts,
            |index, live, format| {
                if word_zero && (index == level || live.is_none()) {
                    Some(format_word_synthetic_zero(format))
                } else {
                    ooxml_common::numbering::format_counter_within(
                        live.unwrap_or_else(|| start_at(index)),
                        format,
                        ooxml_common::numbering::MAX_MARKER_BYTES,
                    )
                }
            },
        )
    }
}

fn counter_identity(aliases: &HashMap<u32, u32>, num_id: u32) -> CounterIdentity<u32, u32> {
    aliases
        .get(&num_id)
        .copied()
        .map_or(CounterIdentity::Orphan(num_id), CounterIdentity::Shared)
}

/// The start of (numId, level): the numId's `startOverride`, else the
/// effective level definition's start, else 1.
fn start_for(
    num_overrides: &HashMap<u32, HashMap<u32, u32>>,
    abstracts: &HashMap<u32, BTreeMap<u32, LevelDef>>,
    overrides: &HashMap<u32, BTreeMap<u32, LevelDef>>,
    aliases: &HashMap<u32, u32>,
    num_id: u32,
    level: u32,
) -> u32 {
    num_overrides
        .get(&num_id)
        .and_then(|levels| levels.get(&level))
        .copied()
        .or_else(|| level_facts(abstracts, overrides, aliases, num_id, level).map(|f| f.start))
        .unwrap_or(1)
}

fn level_facts<'a>(
    abstracts: &'a HashMap<u32, BTreeMap<u32, LevelDef>>,
    overrides: &'a HashMap<u32, BTreeMap<u32, LevelDef>>,
    aliases: &HashMap<u32, u32>,
    num_id: u32,
    level: u32,
) -> Option<LevelFacts<'a>> {
    let definition = overrides
        .get(&num_id)
        .and_then(|levels| levels.get(&level))
        .or_else(|| {
            aliases
                .get(&num_id)
                .and_then(|id| abstracts.get(id))
                .and_then(|levels| levels.get(&level))
        })?;
    Some(LevelFacts {
        start: definition.start,
        restart: definition.restart,
        format: &definition.format,
        text: &definition.text,
        legal: definition.legal,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    const W: &str = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    fn map(body: &str) -> NumberingMap {
        NumberingMap::parse(
            &format!("<w:numbering {W}>{body}</w:numbering>"),
            &HashMap::new(),
        )
    }

    /// §17.9.21, §17.9.27: a definition with only a numbering style takes the
    /// levels of the definition of that style, before or after it.
    #[test]
    fn a_numbering_style_reference_takes_the_levels_of_its_definition() {
        let mut map = map(r#"
            <w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="Clauses"/></w:abstractNum>
            <w:abstractNum w:abstractNumId="2"><w:styleLink w:val="Clauses"/>
              <w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="(%1)"/></w:lvl></w:abstractNum>
            <w:abstractNum w:abstractNumId="4"><w:numStyleLink w:val="Missing"/></w:abstractNum>
            <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
            <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
            <w:num w:numId="4"><w:abstractNumId w:val="4"/></w:num>"#);
        assert_eq!(map.advance_label(1, 0), Some((0, "(3)".to_string())));
        assert_eq!(map.advance_label(1, 0), Some((0, "(4)".to_string())));
        assert_eq!(map.advance_label(2, 0), Some((0, "(3)".to_string())));
        assert!(map.get_level(4, 0).is_none());
    }

    #[test]
    fn labels_that_differ_leave_every_counter_as_it_was() {
        let level = |n: u32| {
            format!(
                r#"<w:lvl w:ilvl="{n}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%{}."/></w:lvl>"#,
                n + 1
            )
        };
        let list = |id: u32| {
            format!(
                r#"<w:abstractNum w:abstractNumId="{id}">{}{}</w:abstractNum>"#,
                level(0),
                level(1)
            )
        };
        let num = |id: u32, of: u32, more: &str| {
            format!(r#"<w:num w:numId="{id}"><w:abstractNumId w:val="{of}"/>{more}</w:num>"#)
        };
        let body = [
            list(1),
            list(2),
            num(1, 1, ""),
            num(
                2,
                1,
                r#"<w:lvlOverride w:ilvl="0"><w:startOverride w:val="7"/></w:lvlOverride>"#,
            ),
            num(3, 2, ""),
        ]
        .concat();
        let block = [(1, 1), (2, 0), (3, 0), (2, 0), (1, 1)];
        let count = |map: &mut NumberingMap| {
            map.record_labels(|map| {
                for (num_id, level) in block {
                    map.advance_label(num_id, level);
                }
            })
            .1
        };
        let start = || {
            let mut map = map(&body);
            map.advance_label(1, 0);
            map
        };
        let labels = count(&mut start());
        let text: Vec<_> = labels
            .iter()
            .map(|label| label.text.as_deref().unwrap())
            .collect();
        assert_eq!(text, ["1.", "7.", "1.", "8.", "1."]);

        // The same labels count; the next ones go on from there.
        let mut same = start();
        assert!(same.repeat_labels(&labels));
        assert_eq!(same.advance_label(2, 0).unwrap().1, "9.");

        // The last label differs: nothing has been counted.
        let mut wrong = count(&mut start());
        wrong[4].text = Some("5.".to_string());
        let mut other = start();
        assert!(!other.repeat_labels(&wrong));
        let again = count(&mut other);
        assert!(again.iter().zip(&labels).all(|(a, b)| a.text == b.text));
    }

    /// §17.9.20 / §17.9.9 — a `<w:numPicBullet>` image resolves through the
    /// numbering part's rels (`media_map`), and the level's `<w:lvlPicBulletId>`
    /// picks it up with the `<v:shape style>` size (here width:9pt;height:9pt).
    #[test]
    fn picture_bullet_resolves_image_path_and_size() {
        const R: &str =
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        const V: &str = "xmlns:v=\"urn:schemas-microsoft-com:vml\"";
        const O: &str = "xmlns:o=\"urn:schemas-microsoft-com:office:office\"";
        let media: HashMap<String, String> =
            [("rId1".to_string(), "word/media/image1.gif".to_string())]
                .into_iter()
                .collect();
        let xml = format!(
            r#"<w:numbering {W} {R} {V} {O}>
                 <w:numPicBullet w:numPicBulletId="0">
                   <w:pict>
                     <v:shape id="x" style="width:9pt;height:9pt" o:bullet="t">
                       <v:imagedata r:id="rId1" o:title="BD"/>
                     </v:shape>
                   </w:pict>
                 </w:numPicBullet>
                 <w:abstractNum w:abstractNumId="8">
                   <w:lvl w:ilvl="0">
                     <w:numFmt w:val="bullet"/><w:lvlText w:val=""/>
                     <w:lvlPicBulletId w:val="0"/>
                   </w:lvl>
                 </w:abstractNum>
                 <w:num w:numId="3"><w:abstractNumId w:val="8"/></w:num>
               </w:numbering>"#
        );
        let m = NumberingMap::parse(&xml, &media);
        let lvl = m.get_level(3, 0).expect("level 0");
        let pb = lvl.pic_bullet.as_ref().expect("picture bullet resolved");
        assert_eq!(pb.image_path, "word/media/image1.gif");
        assert_eq!(pb.mime_type, "image/gif");
        assert!((pb.width_pt.expect("width from style") - 9.0).abs() < 1e-6);
        assert!((pb.height_pt.expect("height from style") - 9.0).abs() < 1e-6);
    }

    /// §17.9.20 — when the `<v:shape>` style omits width/height, the size is left
    /// as `None` (no magic 9pt default in the parser). The renderer falls back to
    /// the resolved marker font size, so the parser must NOT invent a dimension.
    #[test]
    fn picture_bullet_without_shape_size_is_none() {
        const R: &str =
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        const V: &str = "xmlns:v=\"urn:schemas-microsoft-com:vml\"";
        let media: HashMap<String, String> =
            [("rId1".to_string(), "word/media/image1.png".to_string())]
                .into_iter()
                .collect();
        let xml = format!(
            r#"<w:numbering {W} {R} {V}>
                 <w:numPicBullet w:numPicBulletId="0">
                   <w:pict><v:shape id="x">
                     <v:imagedata r:id="rId1"/>
                   </v:shape></w:pict>
                 </w:numPicBullet>
                 <w:abstractNum w:abstractNumId="8">
                   <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val=""/>
                     <w:lvlPicBulletId w:val="0"/></w:lvl>
                 </w:abstractNum>
                 <w:num w:numId="3"><w:abstractNumId w:val="8"/></w:num>
               </w:numbering>"#
        );
        let m = NumberingMap::parse(&xml, &media);
        let pb = m
            .get_level(3, 0)
            .unwrap()
            .pic_bullet
            .as_ref()
            .expect("picture bullet resolved");
        assert_eq!(pb.image_path, "word/media/image1.png");
        assert_eq!(pb.mime_type, "image/png");
        assert_eq!(
            pb.width_pt, None,
            "no shape width ⇒ None (no magic default)"
        );
        assert_eq!(pb.height_pt, None);
    }

    /// §17.9.20 → §17.9.9 end-to-end resolution chain: a `<w:numPicBullet>` (id N)
    /// whose `<v:imagedata r:id>` resolves through the numbering part's rels, then
    /// a level's `<w:lvlPicBulletId w:val="N"/>` picks that bullet up. Confirms the
    /// id wiring (not just a single happy-path size): a DIFFERENT id is rejected
    /// and the matching id surfaces the right media path + size.
    #[test]
    fn lvl_pic_bullet_id_resolves_matching_num_pic_bullet() {
        const R: &str =
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        const V: &str = "xmlns:v=\"urn:schemas-microsoft-com:vml\"";
        let media: HashMap<String, String> = [
            ("rId7".to_string(), "word/media/bullet-a.png".to_string()),
            ("rId8".to_string(), "word/media/bullet-b.gif".to_string()),
        ]
        .into_iter()
        .collect();
        let xml = format!(
            r#"<w:numbering {W} {R} {V}>
                 <w:numPicBullet w:numPicBulletId="1">
                   <w:pict><v:shape style="width:12pt;height:6pt">
                     <v:imagedata r:id="rId7"/></v:shape></w:pict>
                 </w:numPicBullet>
                 <w:numPicBullet w:numPicBulletId="2">
                   <w:pict><v:shape style="width:8pt;height:8pt">
                     <v:imagedata r:id="rId8"/></v:shape></w:pict>
                 </w:numPicBullet>
                 <w:abstractNum w:abstractNumId="4">
                   <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val=""/>
                     <w:lvlPicBulletId w:val="2"/></w:lvl>
                 </w:abstractNum>
                 <w:num w:numId="9"><w:abstractNumId w:val="4"/></w:num>
               </w:numbering>"#
        );
        let m = NumberingMap::parse(&xml, &media);
        let pb = m
            .get_level(9, 0)
            .unwrap()
            .pic_bullet
            .as_ref()
            .expect("lvlPicBulletId=2 resolves to numPicBulletId=2");
        // The level referenced id=2, so it must surface bullet-b (NOT bullet-a).
        assert_eq!(pb.image_path, "word/media/bullet-b.gif");
        assert_eq!(pb.mime_type, "image/gif");
        assert!((pb.width_pt.unwrap() - 8.0).abs() < 1e-6);
        assert!((pb.height_pt.unwrap() - 8.0).abs() < 1e-6);
    }

    /// An unresolvable `r:id` (no matching rel) yields no picture bullet — the
    /// level falls back to its ordinary text marker.
    #[test]
    fn picture_bullet_missing_rel_falls_back() {
        const R: &str =
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        const V: &str = "xmlns:v=\"urn:schemas-microsoft-com:vml\"";
        let xml = format!(
            r#"<w:numbering {W} {R} {V}>
                 <w:numPicBullet w:numPicBulletId="0">
                   <w:pict><v:shape style="width:9pt;height:9pt">
                     <v:imagedata r:id="rIdX"/>
                   </v:shape></w:pict>
                 </w:numPicBullet>
                 <w:abstractNum w:abstractNumId="8">
                   <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/>
                     <w:lvlPicBulletId w:val="0"/></w:lvl>
                 </w:abstractNum>
                 <w:num w:numId="3"><w:abstractNumId w:val="8"/></w:num>
               </w:numbering>"#
        );
        let m = NumberingMap::parse(&xml, &HashMap::new());
        assert!(m.get_level(3, 0).unwrap().pic_bullet.is_none());
    }

    /// §17.9.11 — a subsection list (`%1.%2`) whose level 0 is never advanced
    /// but starts at 3 must render "3.1", "3.2", … (the bug: only the current
    /// level's placeholder was substituted, leaving a literal "%1").
    #[test]
    fn multilevel_parent_placeholder_uses_level_start_when_not_advanced() {
        let mut m = map(r#"<w:abstractNum w:abstractNumId="5">
                 <w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl>
                 <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>
               </w:abstractNum>
               <w:num w:numId="5"><w:abstractNumId w:val="5"/></w:num>"#);
        let c1 = m.advance(5, 1);
        assert_eq!(m.resolve_text(5, 1, c1), "3.1");
        let c2 = m.advance(5, 1);
        assert_eq!(m.resolve_text(5, 1, c2), "3.2");
        let c3 = m.advance(5, 1);
        assert_eq!(m.resolve_text(5, 1, c3), "3.3");
    }

    /// Parent counter is tracked live and resets deeper levels: 1, 1.1, 1.2,
    /// 2, 2.1.
    #[test]
    fn multilevel_parent_counter_increments_and_resets() {
        let mut m = map(r#"<w:abstractNum w:abstractNumId="0">
                 <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
                 <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>
               </w:abstractNum>
               <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#);
        let a = m.advance(1, 0);
        assert_eq!(m.resolve_text(1, 0, a), "1.");
        let b = m.advance(1, 1);
        assert_eq!(m.resolve_text(1, 1, b), "1.1");
        let c = m.advance(1, 1);
        assert_eq!(m.resolve_text(1, 1, c), "1.2");
        let d = m.advance(1, 0);
        assert_eq!(m.resolve_text(1, 0, d), "2.");
        let e = m.advance(1, 1);
        assert_eq!(m.resolve_text(1, 1, e), "2.1"); // deeper level reset on parent advance
    }

    /// Each level's `%N` is formatted with its OWN numFmt (§17.9.11): an
    /// upper-letter parent with a decimal child renders "A.1".
    /// §17.9.6: a level is the `<w:lvl>` that declares that `w:ilvl`, not the
    /// one at that position. Levels here are listed 2, 0 with level 1 absent;
    /// the num's `<w:lvlOverride w:ilvl="1">` supplies level 1 by its own ilvl.
    #[test]
    fn levels_resolve_by_declared_ilvl_not_element_order() {
        let mut m = map(r#"<w:abstractNum w:abstractNumId="1">
                 <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%1.%2.%3"/><w:pPr><w:ind w:left="2160" w:hanging="360"/></w:pPr></w:lvl>
                 <w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
               </w:abstractNum>
               <w:num w:numId="1"><w:abstractNumId w:val="1"/>
                 <w:lvlOverride w:ilvl="1"><w:lvl w:ilvl="1"><w:start w:val="4"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1-%2"/></w:lvl></w:lvlOverride>
               </w:num>
               <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>"#);
        let level0 = m.get_level(1, 0).expect("declared ilvl 0");
        assert_eq!(level0.format, "upperLetter");
        assert_eq!(level0.indent_left, 36.0);
        let level2 = m.get_level(1, 2).expect("declared ilvl 2");
        assert_eq!(level2.format, "lowerRoman");
        assert_eq!(level2.indent_left, 108.0);
        assert_eq!(m.get_level(1, 1).expect("override").format, "decimal");
        assert!(m.get_level(2, 1).is_none());

        let a = m.advance(1, 0);
        assert_eq!(m.resolve_text(1, 0, a), "C.");
        let b = m.advance(1, 1);
        assert_eq!(m.resolve_text(1, 1, b), "C-4");
        let c = m.advance(1, 2);
        assert_eq!(m.resolve_text(1, 2, c), "C.4.i");
    }

    #[test]
    fn multilevel_per_level_format() {
        let mut m = map(r#"<w:abstractNum w:abstractNumId="2">
                 <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1"/></w:lvl>
                 <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>
               </w:abstractNum>
               <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>"#);
        m.advance(2, 0);
        let c = m.advance(2, 1);
        assert_eq!(m.resolve_text(2, 1, c), "A.1");
    }

    /// ECMA-376 §17.9.26 demonstrates that two numIds referencing one abstractNum
    /// share a restart: the sequence 5, 5, 6, 5 produces 1, 2, 1, 2 when numId 6
    /// has startOverride=1. This test exercises the same specified transition.
    #[test]
    fn shared_abstract_counter_restarts_on_start_override() {
        let mut m = map(r#"<w:abstractNum w:abstractNumId="20">
                 <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
               </w:abstractNum>
               <w:num w:numId="6"><w:abstractNumId w:val="20"/></w:num>
               <w:num w:numId="30"><w:abstractNumId w:val="20"/>
                 <w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>
               </w:num>"#);
        // Article body (numId=6): 1, 2, 3, 4.
        for expected in ["1.", "2.", "3.", "4."] {
            let c = m.advance(6, 0);
            assert_eq!(m.resolve_text(6, 0, c), expected);
        }
        // Masthead heading restarts the shared abstract counter to 1 (numId=30).
        let c = m.advance(30, 0);
        assert_eq!(m.resolve_text(30, 0, c), "1.");
        // Body resumes with numId=6 — continues the restarted count: 2, 3, 4.
        for expected in ["2.", "3.", "4."] {
            let c = m.advance(6, 0);
            assert_eq!(m.resolve_text(6, 0, c), expected);
        }
    }

    /// A bare `<w:num>` with no override but sharing an abstract with another
    /// num continues the shared count (no accidental per-numId restart).
    #[test]
    fn shared_abstract_counter_continues_across_numids() {
        let mut m = map(r#"<w:abstractNum w:abstractNumId="7">
                 <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
               </w:abstractNum>
               <w:num w:numId="1"><w:abstractNumId w:val="7"/></w:num>
               <w:num w:numId="2"><w:abstractNumId w:val="7"/></w:num>"#);
        let a = m.advance(1, 0);
        assert_eq!(m.resolve_text(1, 0, a), "1.");
        let b = m.advance(2, 0); // different numId, same abstract ⇒ continues
        assert_eq!(m.resolve_text(2, 0, b), "2.");
        let c = m.advance(1, 0);
        assert_eq!(m.resolve_text(1, 0, c), "3.");
    }

    /// A dangling numId (no `<w:num>`) whose value equals a live abstractNumId
    /// must NOT hijack that abstract's running counter — numId and abstractNumId
    /// are independent ID spaces (§17.9.2 / §17.9.5). Here abstractNumId 4 is
    /// referenced by numId 5; a paragraph then references the unmapped numId 4.
    #[test]
    fn orphan_numid_equal_to_abstract_id_keeps_disjoint_counter() {
        let mut m = map(r#"<w:abstractNum w:abstractNumId="4">
                 <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
               </w:abstractNum>
               <w:num w:numId="5"><w:abstractNumId w:val="4"/></w:num>"#);
        let a = m.advance(5, 0);
        assert_eq!(m.resolve_text(5, 0, a), "1.");
        // numId 4 has no <w:num>; it must start its own count at 1, not read
        // abstractNumId 4's counter (which would yield 2).
        let b = m.advance(4, 0);
        assert_eq!(m.resolve_text(4, 0, b), "1.");
    }

    /// ECMA-376 §17.18.59 — the Rust `format_counter` MUST match the core TS
    /// `formatOrdinalNumber` byte-for-byte (list markers resolve here at parse
    /// time). These expected values are the SAME rows as
    /// packages/core/src/text/number-format.test.ts — keep the two in sync.
    #[test]
    fn format_counter_international_matches_core_ts() {
        let cases: &[(&str, &[(u32, &str)])] = &[
            // Latin repeat-letter (beyond 26 now repeats — previously Rust only
            // handled 1–26, a bug this parity pass fixes).
            (
                "upperLetter",
                &[(1, "A"), (26, "Z"), (27, "AA"), (54, "BBB")],
            ),
            (
                "lowerLetter",
                &[(1, "a"), (26, "z"), (27, "aa"), (53, "aaa")],
            ),
            (
                "upperRoman",
                &[(4, "IV"), (123, "CXXIII"), (3999, "MMMCMXCIX")],
            ),
            ("lowerRoman", &[(1, "i"), (123, "cxxiii")]),
            // Positional digit substitution.
            ("decimalFullWidth", &[(1, "１"), (123, "１２３")]),
            ("thaiNumbers", &[(1, "๑"), (123, "๑๒๓")]),
            ("hindiNumbers", &[(1, "१"), (123, "१२३")]),
            (
                "ideographDigital",
                &[(10, "一〇"), (100, "一〇〇"), (2024, "二〇二四")],
            ),
            ("koreanDigital", &[(10, "일영"), (100, "일영영")]),
            // 十-prefix positional.
            (
                "chineseCounting",
                &[
                    (10, "十"),
                    (20, "二十"),
                    (99, "九十九"),
                    (100, "一〇〇"),
                    (101, "一〇一"),
                ],
            ),
            // Grouped counting / legal.
            (
                "japaneseCounting",
                &[
                    (10, "十"),
                    (11, "十一"),
                    (100, "百"),
                    (111, "百十一"),
                    (2024, "二千二十四"),
                    (10005, "一万五"),
                    (12345, "一万二千三百四十五"),
                ],
            ),
            (
                "chineseCountingThousand",
                &[
                    (10, "一十"),
                    (100, "一百"),
                    (1001, "一千零一"),
                    (2024, "二千零二十四"),
                    (10005, "一万零五"),
                ],
            ),
            (
                "chineseLegalSimplified",
                &[
                    (1, "壹"),
                    (10, "壹拾"),
                    (123, "壹佰贰拾叁"),
                    (1001, "壹仟零壹"),
                ],
            ),
            (
                "ideographLegalTraditional",
                &[(10, "壹拾"), (123, "壹佰貳拾參")],
            ),
            (
                "japaneseLegal",
                &[(10, "壱拾"), (2024, "弐阡弐拾四"), (10000, "壱萬")],
            ),
            (
                "koreanCounting",
                &[(10, "십"), (11, "십일"), (2024, "이천이십사")],
            ),
            (
                "koreanLegal",
                &[
                    (1, "하나"),
                    (10, "열"),
                    (11, "열하나"),
                    (21, "스물하나"),
                    (99, "아흔아홉"),
                    (100, "100"),
                ],
            ),
            // Repeat-letter non-Latin alphabets.
            ("arabicAlpha", &[(1, "أ"), (12, "س"), (28, "ي"), (29, "أأ")]),
            ("arabicAbjad", &[(1, "أ"), (12, "ل"), (28, "ظ"), (29, "أأ")]),
            ("russianLower", &[(1, "а"), (29, "я"), (30, "аа")]),
            ("thaiLetters", &[(1, "ก"), (41, "ฮ"), (42, "กก")]),
            ("chosung", &[(1, "ㄱ"), (14, "ㅎ"), (15, "ㄱ")]),
            ("ganada", &[(1, "가"), (14, "하"), (15, "가")]),
            ("hindiVowels", &[(1, "क"), (37, "ह"), (38, "कक")]),
            (
                "hindiConsonants",
                &[(1, "अ"), (16, "औ"), (17, "अं"), (18, "अः")],
            ),
            // Hebrew: positional gematria / alphabet-with-ת-suffix.
            (
                "hebrew1",
                &[
                    (1, "א"),
                    (15, "טו"),
                    (16, "טז"),
                    (17, "יז"),
                    (123, "קכג"),
                    (500, "ך"),
                ],
            ),
            // hebrew2: result glyph once + ת per 22 subtracted (§17.18.59 steps;
            // §17.16.4.3.1 example 123 → מ + 5×ת). NOT the repeat scheme.
            (
                "hebrew2",
                &[
                    (1, "א"),
                    (22, "ת"),
                    (23, "את"),
                    (24, "בת"),
                    (44, "תת"),
                    (45, "אתת"),
                    (123, "מתתתתת"),
                ],
            ),
            // Other algorithmic systems.
            (
                "hex",
                &[(1, "1"), (10, "A"), (16, "10"), (31, "1F"), (255, "FF")],
            ),
            (
                "numberInDash",
                &[(1, "- 1 -"), (10, "- 10 -"), (123, "- 123 -")],
            ),
            (
                "decimalZero",
                &[(1, "01"), (9, "09"), (10, "10"), (100, "100")],
            ),
            // Enclosed decimals + katakana a-i-u-e-o sequences (§17.18.59).
            // decimalEnclosedCircle: 1–20 tabled (①..⑳); 21+ falls back to
            // decimal per the spec example "…, ⑲, ⑳, 21, …". Boundary 20/21.
            (
                "decimalEnclosedCircle",
                &[(1, "①"), (20, "⑳"), (21, "21"), (100, "100")],
            ),
            // aiueoFullWidth: 48-entry enumerated set incl. archaic ヰ/ヱ, so wo/n
            // sit at 47/48; repeat past 48.
            (
                "aiueoFullWidth",
                &[
                    (1, "ア"),
                    (44, "ワ"),
                    (45, "ヰ"),
                    (46, "ヱ"),
                    (47, "ヲ"),
                    (48, "ン"),
                    (49, "アア"),
                    (97, "アアア"),
                ],
            ),
            // aiueo: half-width katakana, 46-entry set (no archaic forms), wo/n at
            // 45/46; restart at 1 past 46.
            (
                "aiueo",
                &[(1, "ｱ"), (44, "ﾜ"), (45, "ｦ"), (46, "ﾝ"), (47, "ｱ")],
            ),
            // Documented residual / spell-outs fall back to decimal.
            ("cardinalText", &[(5, "5")]),
            ("thaiCounting", &[(5, "5")]),
            ("none", &[(0, ""), (1, ""), (5, "")]),
        ];
        for (fmt, rows) in cases {
            for (input, expected) in *rows {
                assert_eq!(
                    format_counter(*input, fmt),
                    *expected,
                    "format_counter({input}, {fmt:?})"
                );
            }
        }
    }

    /// A numbered list whose level uses an international `<w:numFmt>` resolves the
    /// marker through `format_counter` — the end-to-end list path (§17.9.17).
    #[test]
    fn list_marker_uses_international_numfmt() {
        let mut m = map(r#"<w:abstractNum w:abstractNumId="9">
                 <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="ideographDigital"/><w:lvlText w:val="%1."/></w:lvl>
               </w:abstractNum>
               <w:num w:numId="9"><w:abstractNumId w:val="9"/></w:num>"#);
        let a = m.advance(9, 0);
        assert_eq!(m.resolve_text(9, 0, a), "一."); // 1 → 一
        let b = m.advance(9, 0);
        assert_eq!(m.resolve_text(9, 0, b), "二."); // 2 → 二
    }

    #[test]
    fn undefined_levels_keep_seeded_counters_without_per_level_work() {
        let mut m = map(r#"<w:abstractNum w:abstractNumId="1">
                 <w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
               </w:abstractNum>
               <w:num w:numId="1"><w:abstractNumId w:val="1"/>
                 <w:lvlOverride w:ilvl="4000000000"><w:lvl w:ilvl="4000000000"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1.%3999999999.%4000000001"/></w:lvl></w:lvlOverride>
               </w:num>"#);
        assert_eq!(m.advance(1, 12), 1);
        assert_eq!(m.resolve_text(1, 12, 1), "1.");
        // Level 10 was seeded by level 12, so it continues; level 12 resets.
        assert_eq!(m.advance(1, 10), 2);
        assert_eq!(m.advance(1, 12), 1);
        assert_eq!(m.advance(1, u32::MAX), 1);
        assert_eq!(m.advance(1, u32::MAX - 1), 2);
        // Level 0 was seeded to its start; level 3999999998 was seeded to 1.
        assert_eq!(m.advance(1, 0), 4);
        let c = m.advance(1, 4_000_000_000);
        assert_eq!(c, 1);
        assert_eq!(m.resolve_text(1, 4_000_000_000, c), "4.a.a");
    }
}
