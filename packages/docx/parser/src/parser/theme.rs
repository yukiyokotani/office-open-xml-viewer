//! Theme colours and fonts (`word/theme/theme1.xml`).
use super::*;

/// Resolve scheme color names (accent1..6, dk1, dk2, lt1, lt2, hlink, folHlink)
/// to hex strings parsed from word/theme/themeN.xml clrScheme.
#[derive(Debug, Default, Clone)]
pub struct ThemeColors {
    pub(super) map: HashMap<String, String>,
    /// ECMA-376 §20.1.4.1.14 fontScheme: theme-referenced typefaces used via
    /// rFonts @asciiTheme / @hAnsiTheme / @eastAsiaTheme / @cstheme.
    /// Keys: "minor" + "major" crossed with "latin"/"ea"/"cs".
    pub(super) fonts: HashMap<String, String>,
    /// CT_TextFont PANOSE by typeface. Conflicting records yield no evidence.
    pub(super) panoses: BTreeMap<String, Option<String>>,
    /// Supplemental language/script-specific theme fonts from
    /// `<a:majorFont|minorFont><a:font script="Jpan" typeface="…"/>`.
    /// Keys: "minor/Jpan", "major/Arab", etc. ECMA-376 §17.15.1.88 maps
    /// w:themeFontLang languages to these script fonts for major/minor theme
    /// references before falling back to the generic latin/ea/cs elements.
    pub(super) script_fonts: HashMap<String, String>,
    /// Lossless DrawingML style matrix used by WPS `lnRef`. Unlike the legacy
    /// width-only lookup this retains the complete CT_LineProperties recipe so
    /// each omitted local line property can inherit independently (ECMA-376
    /// §20.1.4.1.30 and §20.1.2.2.24).
    pub(super) format_scheme: ooxml_common::theme::ThemeFormatScheme,
    /// Distinguishes an absent optional theme part from a present theme whose
    /// style matrix is empty or malformed. Numeric chart styles may use host
    /// semantic defaults only in the former case.
    pub(super) format_scheme_present: bool,
    /// Image relationships owned by the theme part. Chart Style `fillRef`
    /// recipes resolve `blipFill` rIds in this OPC scope.
    pub(super) chart_images: ooxml_common::chart::ChartImageRelationships,
    /// ECMA-376 §17.7.2 `docDefaults`/`rPrDefault` (folded with the default
    /// paragraph style) — the document's default run fonts, kept as RAW refs
    /// (may be `@theme:…`, resolved via [`resolve_font_ref`]). Threaded onto the
    /// theme so text-box paragraphs (`extract_simple_paragraph_text`) can inherit
    /// them when a run sets no explicit ascii/eastAsia typeface — the SAME default
    /// chain the body resolves, instead of falling back to None (→ sans-serif).
    pub(super) default_ascii_font: Option<String>,
    pub(super) default_east_asia_font: Option<String>,
}

impl ThemeColors {
    // Match normalizeFontMetricFamily. A differently cased theme entry
    // must never invalidate an authoritative w:panose1 on the same face.
    pub(super) fn fill_missing_panoses(&self, table: &mut BTreeMap<String, String>) {
        if self.panoses.is_empty() {
            return;
        }
        let known: HashSet<_> = table.keys().map(|key| key.trim().to_lowercase()).collect();
        for (family, panose) in &self.panoses {
            if let Some(value) = panose {
                if !known.contains(family) {
                    table.insert(family.clone(), value.clone());
                }
            }
        }
    }

    pub(super) fn parse(xml: &str) -> Self {
        let mut map: HashMap<String, String> = HashMap::new();
        let mut fonts: HashMap<String, String> = HashMap::new();
        let mut script_fonts: HashMap<String, String> = HashMap::new();
        let mut panoses = BTreeMap::new();
        let format_scheme = ooxml_common::theme::ThemeFormatScheme::parse(xml);

        // Color slots: shared clrScheme parse; docx uppercases each hex and keys
        // by slot name. prstClr now resolves through the shared preset table
        // (previously dropped), so a preset scheme slot contributes its color.
        for (slot, hex) in ooxml_common::theme::ThemeColorScheme::parse(xml).iter() {
            map.insert(slot.to_string(), hex.to_uppercase());
        }

        // Font scheme: shared parse mapped onto docx's "{group}/{axis}" keys
        // (e.g. "minor/latin"). Empty typefaces are already dropped by the
        // shared parser.
        let theme_fonts = ooxml_common::theme::ThemeFonts::parse(xml);
        for (group, prefix) in [(&theme_fonts.major, "major"), (&theme_fonts.minor, "minor")] {
            for (face, axis) in [
                (&group.latin, "latin"),
                (&group.ea, "ea"),
                (&group.cs, "cs"),
            ] {
                if let Some(typeface) = face {
                    fonts.insert(format!("{prefix}/{axis}"), typeface.clone());
                }
            }
        }

        if let Ok(doc) = parse_guarded(xml) {
            for (group_name, prefix) in [("majorFont", "major"), ("minorFont", "minor")] {
                if let Some(group) = doc
                    .descendants()
                    .find(|n| n.is_element() && n.tag_name().name() == "fontScheme")
                    .and_then(|scheme| {
                        scheme
                            .children()
                            .find(|n| n.is_element() && n.tag_name().name() == group_name)
                    })
                {
                    // §21.1.2.3.1/.3/.7: the theme's cs, ea and latin
                    // axes carry the same ST_Panose as w:panose1. Keep
                    // only the selected typeface, never a sibling axis's
                    // data for a supplemental script font.
                    for axis in ["latin", "ea", "cs"] {
                        let Some(family) = fonts.get(&format!("{prefix}/{axis}")) else {
                            continue;
                        };
                        let Some(value) = group
                            .children()
                            .find(|n| {
                                n.is_element()
                                    && n.tag_name().name() == axis
                                    && ooxml_common::ns::is_a_ns(n.tag_name().namespace())
                                    && n.attribute("typeface") == Some(family.as_str())
                            })
                            .and_then(|n| n.attribute("panose"))
                            .filter(|v| v.len() == 20 && v.bytes().all(|b| b.is_ascii_hexdigit()))
                        else {
                            continue;
                        };
                        let value = value.to_ascii_uppercase();
                        panoses
                            .entry(family.trim().to_lowercase())
                            .and_modify(|prior: &mut Option<String>| {
                                if prior.as_ref() != Some(&value) {
                                    *prior = None;
                                }
                            })
                            .or_insert(Some(value));
                    }
                    for font in group
                        .children()
                        .filter(|n| n.is_element() && n.tag_name().name() == "font")
                    {
                        let Some(script) = font.attribute("script").filter(|s| !s.is_empty())
                        else {
                            continue;
                        };
                        let Some(typeface) = font.attribute("typeface").filter(|s| !s.is_empty())
                        else {
                            continue;
                        };
                        script_fonts.insert(format!("{prefix}/{script}"), typeface.to_string());
                    }
                }
            }
        }

        Self {
            map,
            fonts,
            panoses,
            script_fonts,
            format_scheme,
            format_scheme_present: true,
            ..Default::default()
        }
    }

    pub(super) fn resolve(&self, scheme_name: &str) -> Option<String> {
        // "bg1"/"bg2"/"tx1"/"tx2" map onto lt1/lt2/dk1/dk2 per spec
        let key = match scheme_name {
            "bg1" => "lt1",
            "bg2" => "lt2",
            "tx1" => "dk1",
            "tx2" => "dk2",
            other => other,
        };
        self.map.get(key).cloned()
    }

    /// Resolve a string that may be either a literal typeface (e.g. "Georgia")
    /// or an internal "@theme:<ref>" marker produced at rFonts-parse time.
    /// Theme refs that fail to resolve fall back to None so the renderer can
    /// use its own default; literal typefaces pass through unchanged.
    pub fn resolve_font_ref(&self, v: Option<String>) -> Option<String> {
        let s = v?;
        if let Some(r) = s.strip_prefix("@theme:") {
            return self.resolve_font(r);
        }
        Some(s)
    }

    /// Record the document's default run fonts (ECMA-376 §17.7.2 docDefaults
    /// folded with the default paragraph style), kept RAW (may be `@theme:…`).
    /// Threaded onto the theme by the document loader so text-box paragraphs can
    /// inherit them via [`default_ascii_font_ref`] / [`default_east_asia_font_ref`].
    pub fn set_default_run_fonts(&mut self, ascii: Option<String>, east_asia: Option<String>) {
        self.default_ascii_font = ascii;
        self.default_east_asia_font = east_asia;
    }

    /// The document default ascii (Latin) run font, RESOLVED through any theme
    /// reference. `None` when docDefaults set no ascii/hAnsi typeface.
    pub fn default_ascii_font_ref(&self) -> Option<String> {
        self.resolve_font_ref(self.default_ascii_font.clone())
    }

    /// The document default East Asian run font, RESOLVED through any theme
    /// reference. `None` when docDefaults set no eastAsia typeface.
    pub fn default_east_asia_font_ref(&self) -> Option<String> {
        self.resolve_font_ref(self.default_east_asia_font.clone())
    }

    /// Read a theme typeface directly by group ("major" / "minor") and axis
    /// ("latin" / "ea" / "cs"). Used by the document loader to expose the
    /// heading / body fonts to TS callers (e.g. for font-source demand).
    pub fn theme_font(&self, group: &str, axis: &str) -> Option<String> {
        self.fonts.get(&format!("{group}/{axis}")).cloned()
    }

    /// Apply §17.15.1.88 `w:themeFontLang`: a theme reference such as
    /// `minorEastAsia` uses the theme `<a:font script="…">` matching the
    /// configured East Asian language before falling back to `<a:ea>`.
    pub fn apply_theme_font_langs(&mut self, langs: &ThemeFontLangs) {
        if let Some(script) = langs.latin.as_deref().and_then(theme_script_for_lang) {
            self.apply_script_font_to_axis(script, "latin");
        }
        if let Some(script) = langs.east_asia.as_deref().and_then(theme_script_for_lang) {
            self.apply_script_font_to_axis(script, "ea");
        }
        // A bidi language whose script the theme names no face for leaves an
        // empty `<a:cs>` unset: the theme reference then resolves to nothing
        // and the run's own fonts apply. Word draws such text in an
        // application default face that the document does not record, so the
        // library names none.
        if let Some(script) = langs.bidi.as_deref().and_then(theme_script_for_lang) {
            self.apply_script_font_to_axis(script, "cs");
        }
    }

    fn apply_script_font_to_axis(&mut self, script: &str, axis: &str) {
        for group in ["minor", "major"] {
            if let Some(typeface) = self.script_fonts.get(&format!("{group}/{script}")) {
                self.fonts
                    .insert(format!("{group}/{axis}"), typeface.clone());
            }
        }
    }

    /// Resolve an rFonts theme reference (e.g. "minorHAnsi" → minor.latin,
    /// "minorEastAsia" → minor.ea, "majorHAnsi" → major.latin). Returns None
    /// when the reference is unknown or the theme has no matching typeface.
    pub fn resolve_font(&self, theme_ref: &str) -> Option<String> {
        let (group, axis) = match theme_ref {
            "minorHAnsi" | "minorAscii" => ("minor", "latin"),
            "minorBidi" => ("minor", "cs"),
            "minorEastAsia" => ("minor", "ea"),
            "majorHAnsi" | "majorAscii" => ("major", "latin"),
            "majorBidi" => ("major", "cs"),
            "majorEastAsia" => ("major", "ea"),
            _ => return None,
        };
        self.fonts.get(&format!("{group}/{axis}")).cloned()
    }
}

#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub struct ThemeFontLangs {
    latin: Option<String>,
    east_asia: Option<String>,
    bidi: Option<String>,
}

/// Extract `<w:themeFontLang …/>` from word/settings.xml (§17.15.1.88).
pub(super) fn parse_theme_font_langs(settings_xml: &str) -> Option<ThemeFontLangs> {
    let doc = parse_guarded(settings_xml).ok()?;
    let node = doc
        .root_element()
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "themeFontLang")?;
    Some(ThemeFontLangs {
        latin: attr_w(node, "val").filter(|s| !s.is_empty()),
        east_asia: attr_w(node, "eastAsia").filter(|s| !s.is_empty()),
        bidi: attr_w(node, "bidi").filter(|s| !s.is_empty()),
    })
}

/// Back-compat helper for older parser tests that only care about bidi.
#[cfg(test)]
pub(super) fn parse_theme_font_bidi_lang(settings_xml: &str) -> Option<String> {
    parse_theme_font_langs(settings_xml).and_then(|langs| langs.bidi)
}

fn theme_script_for_lang(lang: &str) -> Option<&'static str> {
    let lower = lang.to_ascii_lowercase();
    let primary = lower.split('-').next().unwrap_or("");
    match primary {
        "ja" => Some("Jpan"),
        "ko" => Some("Hang"),
        "zh" => {
            let is_traditional = lower.contains("-hant")
                || lower.ends_with("-tw")
                || lower.ends_with("-hk")
                || lower.ends_with("-mo");
            Some(if is_traditional { "Hant" } else { "Hans" })
        }
        "ar" => Some("Arab"),
        "he" => Some("Hebr"),
        "th" => Some("Thai"),
        "hi" | "mr" | "ne" | "sa" => Some("Deva"),
        "bn" | "as" => Some("Beng"),
        "gu" => Some("Gujr"),
        "kn" => Some("Knda"),
        "pa" => Some("Guru"),
        "ta" => Some("Taml"),
        "te" => Some("Telu"),
        "ml" => Some("Mlym"),
        "or" => Some("Orya"),
        "km" => Some("Khmr"),
        "lo" => Some("Laoo"),
        "si" => Some("Sinh"),
        "bo" => Some("Tibt"),
        "mn" => Some("Mong"),
        "ug" => Some("Uigh"),
        "vi" => Some("Viet"),
        _ => None,
    }
}

#[cfg(test)]
mod theme_package_presence_tests {
    use super::*;
    use std::io::{Cursor, Write};

    fn package_with_document_rels(rels: &str) -> Vec<u8> {
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut writer);
            let options = zip::write::SimpleFileOptions::default();
            writer
                .start_file("word/_rels/document.xml.rels", options)
                .unwrap();
            writer.write_all(rels.as_bytes()).unwrap();
            writer.finish().unwrap();
        }
        bytes
    }

    #[test]
    fn absent_theme_and_broken_theme_relationship_keep_distinct_chart_semantics() {
        let mut absent_zip = open_zip(package_with_document_rels(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#,
        ))
        .unwrap();
        let absent = load_document_parse_environment(&mut absent_zip);
        assert!(
            ooxml_common::chart::ColorResolver::theme_format_scheme(&DocxColorResolver {
                theme: &absent.theme,
            })
            .is_none()
        );

        let mut broken_zip = open_zip(package_with_document_rels(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/missing.xml"/></Relationships>"#,
        ))
        .unwrap();
        let broken = load_document_parse_environment(&mut broken_zip);
        let broken_resolver = DocxColorResolver {
            theme: &broken.theme,
        };
        let scheme = ooxml_common::chart::ColorResolver::theme_format_scheme(&broken_resolver)
            .expect("a declared but unreadable theme must fail closed");
        assert!(matches!(
            scheme.lookup_fill_ref(1),
            ooxml_common::theme::StyleMatrixLookup::Missing
        ));
    }
}
