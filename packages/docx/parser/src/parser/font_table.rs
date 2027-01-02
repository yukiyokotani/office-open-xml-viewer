//! Font table: declared faces, alternate names and embedded fonts (ECMA-376
//! §17.8).
use super::*;

/// Parse `word/fontTable.xml` and build maps from font name to family class and pitch.
///
/// ECMA-376 §17.8.3.10 defines `<w:font w:name="…"><w:family w:val="…"/></w:font>`
/// where val is one of: `roman` (serif), `swiss` (sans-serif), `modern`
/// (monospace), `script`, `decorative`, `auto` (no info). The renderer uses
/// this map as the source of serif/sans-serif classification; a font absent
/// from the table or classified `auto` takes the default generic.
///
/// ECMA-376 §17.8.3.14 defines `<w:pitch w:val="…"/>`, whose ST_Pitch value
/// (§17.18.66) is `fixed` (Fixed Width), `variable` (Proportional Width), or
/// `default` (no pitch information). An omitted `<w:pitch>` is assumed to be
/// `default`, so only explicitly declared pitch values are added to the map.
///
/// ECMA-376 §17.8.3.1 defines `<w:altName>` as a comma-delimited list of names
/// used to locate the same font when its primary name is unavailable. Each
/// alternate therefore receives the primary entry's substitution metadata.
/// Explicit `<w:font w:name>` entries are inserted first and win over an alias
/// collision, so document-authored metadata is never replaced by another font's
/// alternate name.
///
/// ECMA-376 §17.8.3.2 `<w:charset>` records the character set either as the
/// transitional hexadecimal `w:val` byte or as the IANA name in
/// `w:characterSet` (Strict). Both are kept as the hexadecimal byte; an IANA
/// name with no Windows charset byte is dropped. An absent element means
/// ISO-8859-1 (§17.8.3.2), which is no East Asian evidence, so nothing is
/// recorded for it.
///
/// ECMA-376 §17.8.3.13 `<w:panose1 w:val>` (ST_Panose, §22.9.2.8) is the
/// font's own PANOSE-1 classification; it is kept so the generic class can
/// come from it when `<w:family>` is absent or `auto`.
///
/// ECMA-376 §17.8.3.20 `<w:sig w:csb0>` is the font's own OS/2
/// `ulCodePageRange1` (eight hex digits). It is kept as authored so the
/// renderer can tell, from the document's own data, which code pages the
/// authored face supports (the East Asian line rule keys on that).
/// Resource bound on the §17.8.3.1 alternate names kept per font. The
/// standard sets no limit; producers write one or two. Every family list
/// built for the font repeats its alternates, so an unbounded list would let
/// one font-table entry multiply the work of each list.
const MAX_FONT_ALT_NAMES: usize = 8;

/// Resource bound on one retained alternate name, in UTF-8 bytes; a longer
/// name is skipped. A font family name is at most 31 UTF-16 code units in
/// the font table of a Word binary file and in a GDI LOGFONT.
const MAX_FONT_ALT_NAME_BYTES: usize = 128;

/// The renderer's font name key: lower-cased after ECMAScript
/// `String.prototype.trim`, which removes U+FEFF and keeps U+0085.
fn font_name_key(name: &str) -> String {
    name.trim_matches(|c: char| (c.is_whitespace() && c != '\u{85}') || c == '\u{feff}')
        .to_lowercase()
}

#[allow(clippy::type_complexity)]
pub(super) fn parse_font_table(
    xml: &str,
) -> (
    BTreeMap<String, String>,
    BTreeMap<String, String>,
    BTreeMap<String, String>,
    BTreeMap<String, String>,
    BTreeMap<String, String>,
    BTreeMap<String, Vec<String>>,
) {
    let mut classes = BTreeMap::new();
    let mut pitches = BTreeMap::new();
    let mut charsets = BTreeMap::new();
    let mut panoses = BTreeMap::new();
    let mut code_pages = BTreeMap::new();
    let mut alternates: BTreeMap<String, Vec<String>> = BTreeMap::new();
    let mut alternate_owners: HashSet<String> = HashSet::new();
    let Ok(doc) = parse_guarded(xml) else {
        return (classes, pitches, charsets, panoses, code_pages, alternates);
    };
    let fonts = doc.root_element().descendants().filter(|n| {
        n.is_element() && n.tag_name().name() == "font" && is_w_ns(n.tag_name().namespace())
    });
    let mut records = Vec::new();
    for font in fonts {
        let Some(name) = attr_ns(
            &font,
            wordprocessingml::TRANSITIONAL,
            wordprocessingml::STRICT,
            "name",
        ) else {
            continue;
        };
        let family = font
            .children()
            .find(|n| {
                n.is_element()
                    && n.tag_name().name() == "family"
                    && is_w_ns(n.tag_name().namespace())
            })
            .and_then(|n| {
                attr_ns(
                    &n,
                    wordprocessingml::TRANSITIONAL,
                    wordprocessingml::STRICT,
                    "val",
                )
            });
        let pitch = font
            .children()
            .find(|n| {
                n.is_element()
                    && n.tag_name().name() == "pitch"
                    && is_w_ns(n.tag_name().namespace())
            })
            .and_then(|n| {
                attr_ns(
                    &n,
                    wordprocessingml::TRANSITIONAL,
                    wordprocessingml::STRICT,
                    "val",
                )
            });
        let charset_element = font.children().find(|n| {
            n.is_element() && n.tag_name().name() == "charset" && is_w_ns(n.tag_name().namespace())
        });
        let charset = charset_element.and_then(|n| {
            attr_ns(
                &n,
                wordprocessingml::TRANSITIONAL,
                wordprocessingml::STRICT,
                "val",
            )
            .map(|value| value.to_uppercase())
            .or_else(|| {
                attr_ns(
                    &n,
                    wordprocessingml::TRANSITIONAL,
                    wordprocessingml::STRICT,
                    "characterSet",
                )
                .and_then(windows_charset_for_iana_name)
                .map(str::to_string)
            })
        });
        let panose = font
            .children()
            .find(|n| {
                n.is_element()
                    && n.tag_name().name() == "panose1"
                    && is_w_ns(n.tag_name().namespace())
            })
            .and_then(|n| {
                attr_ns(
                    &n,
                    wordprocessingml::TRANSITIONAL,
                    wordprocessingml::STRICT,
                    "val",
                )
            })
            .filter(|value| value.len() == 20 && value.bytes().all(|b| b.is_ascii_hexdigit()))
            .map(str::to_uppercase);
        let code_page = font
            .children()
            .find(|n| {
                n.is_element() && n.tag_name().name() == "sig" && is_w_ns(n.tag_name().namespace())
            })
            .and_then(|n| {
                attr_ns(
                    &n,
                    wordprocessingml::TRANSITIONAL,
                    wordprocessingml::STRICT,
                    "csb0",
                )
            })
            .filter(|value| {
                !value.is_empty()
                    && value.len() <= 8
                    && value.bytes().all(|b| b.is_ascii_hexdigit())
            })
            .map(str::to_uppercase);
        let alternate_names = font
            .children()
            .find(|n| {
                n.is_element()
                    && n.tag_name().name() == "altName"
                    && is_w_ns(n.tag_name().namespace())
            })
            .and_then(|n| {
                attr_ns(
                    &n,
                    wordprocessingml::TRANSITIONAL,
                    wordprocessingml::STRICT,
                    "val",
                )
            })
            .map(|value| {
                value
                    .split(',')
                    .map(str::trim)
                    .filter(|name| !name.is_empty())
                    .map(str::to_string)
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default();
        records.push((
            name.to_string(),
            family.map(str::to_string),
            pitch.map(str::to_string),
            charset,
            panose,
            code_page,
            alternate_names,
        ));
    }
    let primary_names = records
        .iter()
        .map(|(name, _, _, _, _, _, _)| name.as_str())
        .collect::<HashSet<_>>();
    for (name, family, pitch, charset, panose, code_page, _) in &records {
        if let Some(value) = code_page {
            code_pages.insert(name.clone(), value.clone());
        }
        if let Some(value) = family {
            classes.insert(name.clone(), value.clone());
        }
        if let Some(value) = pitch {
            pitches.insert(name.clone(), value.clone());
        }
        if let Some(value) = charset {
            charsets.insert(name.clone(), value.clone());
        }
        if let Some(value) = panose {
            panoses.insert(name.clone(), value.clone());
        }
    }
    for (name, family, pitch, charset, panose, code_page, alternate_names) in &records {
        // The §17.8.3.1 list in authored order, for locating the font when
        // its primary name is unavailable. The first declaration of a
        // primary name owns its list; a name repeated in the list, or equal
        // to the primary name, locates nothing new.
        // Font names match without regard to case, so ownership is by the
        // lower-cased name in document order, also when the first
        // declaration has no alternates. At most MAX_FONT_ALT_NAMES are
        // kept: every family list of the font repeats them.
        // Ownership, the primary name and repeats are compared by the
        // renderer's key (trimmed, lower-cased); the first authored
        // spelling is emitted.
        let key = font_name_key(name);
        if alternate_owners.insert(key.clone()) {
            let mut seen: HashSet<String> = HashSet::new();
            let mut names: Vec<String> = Vec::new();
            for alternate_name in alternate_names {
                if names.len() == MAX_FONT_ALT_NAMES {
                    break;
                }
                if alternate_name.len() > MAX_FONT_ALT_NAME_BYTES {
                    continue;
                }
                let alternate_key = font_name_key(alternate_name);
                if alternate_key != key && seen.insert(alternate_key) {
                    names.push(alternate_name.clone());
                }
            }
            if !names.is_empty() {
                alternates.insert(name.clone(), names);
            }
        }
        for alternate_name in alternate_names {
            // A primary font declaration owns its name as a whole. Protect it
            // even when it omits an individual metadata field; otherwise an
            // unrelated font's altName could partially reclassify it.
            if primary_names.contains(alternate_name.as_str()) {
                continue;
            }
            if let Some(value) = family {
                classes
                    .entry(alternate_name.clone())
                    .or_insert_with(|| value.clone());
            }
            if let Some(value) = pitch {
                pitches
                    .entry(alternate_name.clone())
                    .or_insert_with(|| value.clone());
            }
            if let Some(value) = charset {
                charsets
                    .entry(alternate_name.clone())
                    .or_insert_with(|| value.clone());
            }
            if let Some(value) = panose {
                panoses
                    .entry(alternate_name.clone())
                    .or_insert_with(|| value.clone());
            }
            if let Some(value) = code_page {
                code_pages
                    .entry(alternate_name.clone())
                    .or_insert_with(|| value.clone());
            }
        }
    }
    (classes, pitches, charsets, panoses, code_pages, alternates)
}

/// Whether the East Asian font of a `w:rFonts` (a name, or the `@theme:`
/// reference it was parsed to) is an East Asian font, from the document's own
/// data: the East Asian slots of the theme are and its other slots are not. A
/// named font is by its font table entry, with the Far East class of
/// core/src/fonts/far-east-class.ts (§17.8.3.20 `csb0`, else §17.8.3.2), and
/// without a record there by the script the name is written in.
pub(super) fn is_east_asian_font(
    font: &str,
    charsets: &BTreeMap<String, String>,
    code_pages: &BTreeMap<String, String>,
) -> bool {
    const FAR_EAST_CODE_PAGES: u32 = 0x001E_0000;
    if let Some(slot) = font.strip_prefix("@theme:") {
        return matches!(slot, "minorEastAsia" | "majorEastAsia");
    }
    let key = font_name_key(font);
    let recorded = |facts: &BTreeMap<String, String>| {
        let (_, value) = facts.iter().find(|(name, _)| font_name_key(name) == key)?;
        u32::from_str_radix(value.trim(), 16).ok()
    };
    if let Some(pages) = recorded(code_pages).filter(|pages| *pages != 0) {
        return pages & FAR_EAST_CODE_PAGES != 0;
    }
    if let Some(charset) = recorded(charsets) {
        return matches!(charset, 0x80 | 0x81 | 0x86 | 0x88);
    }
    font.chars().any(|c| {
        matches!(c, '\u{2E80}'..='\u{9FFF}' | '\u{AC00}'..='\u{D7A3}' | '\u{F900}'..='\u{FAFF}' | '\u{FF00}'..='\u{FFEF}')
    })
}

/// The Windows charset byte (as the transitional hexadecimal `w:val`) for an
/// IANA character-set name or alias (§17.8.3.2 `w:characterSet`). Only the
/// sets with a Windows charset byte are listed; the names are the IANA
/// registry's, compared case-insensitively.
fn windows_charset_for_iana_name(name: &str) -> Option<&'static str> {
    let name = name.trim().to_ascii_lowercase();
    Some(match name.as_str() {
        "iso-8859-1" | "iso_8859-1" | "latin1" | "l1" | "cp819" | "ibm819" | "csisolatin1"
        | "windows-1252" => "00",
        "shift_jis" | "ms_kanji" | "csshiftjis" | "windows-31j" | "cswindows31j" => "80",
        "ks_c_5601-1987" | "ks_c_5601-1989" | "ksc_5601" | "korean" | "iso-ir-149"
        | "csksc56011987" | "euc-kr" | "cseuckr" => "81",
        "gbk" | "cp936" | "ms936" | "windows-936" | "csgbk" | "gb2312" | "csgb2312" => "86",
        "big5" | "csbig5" => "88",
        "windows-1253" => "A1",
        "windows-1254" => "A2",
        "windows-1258" => "A3",
        "windows-1255" => "B1",
        "windows-1256" => "B2",
        "windows-1257" => "BA",
        "windows-1251" => "CC",
        "tis-620" | "cstis620" | "iso-8859-11" => "DE",
        "windows-1250" => "EE",
        _ => return None,
    })
}

/// Parse the embedded-font references from `word/fontTable.xml` (ECMA-376
/// §17.8.3.3-.6 `<w:embedRegular>` / `<w:embedBold>` / `<w:embedItalic>` /
/// `<w:embedBoldItalic>`), resolving each `r:id` through the fontTable's OWN
/// relationships (`rels`, rId → raw Target) to a canonical zip part path.
///
/// `base_dir` is the fontTable part's directory (e.g. `word/`); each Target is
/// resolved against it via the shared OPC resolver (root-absolute + `..`
/// normalization), so `fonts/font1.odttf` becomes `word/fonts/font1.odttf`.
///
/// Each `<w:embed*>` also carries a `w:fontKey` GUID (§17.8.1) needed to
/// de-obfuscate the `.odttf` bytes. A slot is skipped when its `r:id` is
/// missing / unresolvable or its `w:fontKey` is absent — an embedded face
/// cannot be registered without both the part and its key.
pub(super) fn parse_embedded_fonts(
    font_table_xml: &str,
    rels: &BTreeMap<String, RelTarget>,
    font_table_part: &str,
) -> Vec<crate::types::EmbeddedFont> {
    let mut out = Vec::new();
    let Ok(doc) = parse_guarded(font_table_xml) else {
        return out;
    };
    for font in doc.root_element().descendants().filter(|n| {
        n.is_element() && n.tag_name().name() == "font" && is_w_ns(n.tag_name().namespace())
    }) {
        let Some(name) = attr_ns(
            &font,
            wordprocessingml::TRANSITIONAL,
            wordprocessingml::STRICT,
            "name",
        ) else {
            continue;
        };
        for child in font.children().filter(|n| n.is_element()) {
            let style = match child.tag_name().name() {
                "embedRegular" => "regular",
                "embedBold" => "bold",
                "embedItalic" => "italic",
                "embedBoldItalic" => "boldItalic",
                _ => continue,
            };
            let Some(rid) = attr_ns(
                &child,
                relationships::TRANSITIONAL,
                relationships::STRICT,
                "id",
            ) else {
                continue;
            };
            let Some(font_key) = attr_ns(
                &child,
                wordprocessingml::TRANSITIONAL,
                wordprocessingml::STRICT,
                "fontKey",
            ) else {
                continue;
            };
            let Some(part_path) = rels
                .get(rid)
                .and_then(|relationship| relationship.resolve_part(font_table_part))
            else {
                continue;
            };
            out.push(crate::types::EmbeddedFont {
                font_name: name.to_string(),
                style: style.to_string(),
                part_path,
                font_key: font_key.to_string(),
            });
        }
    }
    out
}

#[cfg(test)]
mod font_table_tests {
    use super::*;
    use crate::xml_util::W_NS;

    #[test]
    fn parses_declared_family_and_pitch_without_synthesizing_omitted_pitch() {
        let xml = format!(
            r#"<w:fonts xmlns:w="{W_NS}">
                 <w:font w:name="Meiryo UI">
                   <w:family w:val="modern"/>
                   <w:pitch w:val="variable"/>
                   <w:charset w:val="86"/>
                 </w:font>
                 <w:font w:name="No Pitch">
                   <w:family w:val="modern"/>
                 </w:font>
               </w:fonts>"#,
        );

        let (classes, pitches, charsets, _, _, _) = parse_font_table(&xml);

        assert_eq!(classes.get("Meiryo UI").map(String::as_str), Some("modern"));
        assert_eq!(
            pitches.get("Meiryo UI").map(String::as_str),
            Some("variable")
        );
        assert!(!pitches.contains_key("No Pitch"));
        assert_eq!(charsets.get("Meiryo UI").map(String::as_str), Some("86"));
    }

    #[test]
    fn lists_alternate_font_names_in_authored_order() {
        let xml = format!(
            r#"<w:fonts xmlns:w="{W_NS}">
                 <w:font w:name="Primary A">
                   <w:altName w:val="Second A,, Primary A , Third A,Second A"/>
                 </w:font>
                 <w:font w:name="Primary B"/>
                 <w:font w:name="PRIMARY A">
                   <w:altName w:val="Ignored"/>
                 </w:font>
                 <w:font w:name=" Primary B "/>
                 <w:font w:name="primary b">
                   <w:altName w:val="Ignored"/>
                 </w:font>
                 <w:font w:name="Primary D">
                   <w:altName w:val="Absent,ABSENT,primary d,Kept"/>
                 </w:font>
                 <w:font w:name="Primary C">
                   <w:altName w:val="1,2,3,4,5,6,7,8,9,10"/>
                 </w:font>
               </w:fonts>"#,
        );

        let (_, _, _, _, _, alternates) = parse_font_table(&xml);

        assert_eq!(
            alternates.get("Primary A"),
            Some(&vec!["Second A".to_string(), "Third A".to_string()])
        );
        // The first declaration of a case-insensitive name owns the list,
        // also when it declares none; the list is bounded.
        assert_eq!(
            alternates.keys().collect::<Vec<_>>(),
            ["Primary A", "Primary C", "Primary D"]
        );
        assert_eq!(alternates["Primary D"], ["Absent", "Kept"]);
        assert_eq!(alternates["Primary C"].len(), MAX_FONT_ALT_NAMES);
    }

    #[test]
    fn maps_alternate_font_names_to_primary_metadata_without_overwriting_explicit_fonts() {
        let xml = format!(
            r#"<w:fonts xmlns:w="{W_NS}">
                 <w:font w:name="ＭＳ 明朝">
                   <w:altName w:val="MS Mincho,,,, Legacy Mincho"/>
                   <w:family w:val="roman"/>
                   <w:pitch w:val="fixed"/>
                   <w:charset w:val="80"/>
                 </w:font>
                 <w:font w:name="Legacy Mincho">
                   <w:family w:val="swiss"/>
                   <w:pitch w:val="variable"/>
                   <w:charset w:val="00"/>
                 </w:font>
               </w:fonts>"#,
        );

        let (classes, pitches, charsets, _, _, _) = parse_font_table(&xml);

        assert_eq!(classes.get("MS Mincho").map(String::as_str), Some("roman"));
        assert_eq!(pitches.get("MS Mincho").map(String::as_str), Some("fixed"));
        assert_eq!(charsets.get("MS Mincho").map(String::as_str), Some("80"));
        assert_eq!(
            classes.get("Legacy Mincho").map(String::as_str),
            Some("swiss")
        );
        assert_eq!(
            pitches.get("Legacy Mincho").map(String::as_str),
            Some("variable")
        );
        assert_eq!(
            charsets.get("Legacy Mincho").map(String::as_str),
            Some("00")
        );
    }

    #[test]
    fn alternate_name_never_fills_missing_metadata_on_an_explicit_font() {
        let xml = format!(
            r#"<w:fonts xmlns:w="{W_NS}">
                 <w:font w:name="Primary">
                   <w:altName w:val="Explicit Partial"/>
                   <w:family w:val="roman"/>
                   <w:pitch w:val="fixed"/>
                   <w:charset w:val="80"/>
                 </w:font>
                 <w:font w:name="Explicit Partial">
                   <w:pitch w:val="variable"/>
                 </w:font>
               </w:fonts>"#,
        );

        let (classes, pitches, charsets, _, _, _) = parse_font_table(&xml);

        assert!(!classes.contains_key("Explicit Partial"));
        assert_eq!(
            pitches.get("Explicit Partial").map(String::as_str),
            Some("variable")
        );
        assert!(!charsets.contains_key("Explicit Partial"));
    }

    #[test]
    fn theme_panose_follows_the_face_across_axes() {
        let theme = super::ThemeColors::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:themeElements><a:fontScheme name="Test">
            <a:majorFont><a:latin typeface="Book" panose="02020600000000000000"/>
              <a:ea typeface="Conflict" panose="020B0600000000000000"/>
              <a:cs typeface="Bad" panose="invalid"/></a:majorFont>
            <a:minorFont><a:latin typeface="CONFLICT" panose="02020600000000000000"/>
              <a:ea typeface=""/><a:cs typeface="Book" panose="02020600000000000000"/>
              <a:font script="Jpan" typeface="Other"/></a:minorFont>
          </a:fontScheme></a:themeElements></a:theme>"#,
        );
        assert_eq!(
            theme.panoses["book"].as_deref(),
            Some("02020600000000000000")
        );
        assert_eq!(theme.panoses["conflict"], None);
        assert_eq!(theme.panoses.len(), 2);
        let mut table = std::collections::BTreeMap::from([(
            " Book ".to_owned(),
            "020B0600000000000000".to_owned(),
        )]);
        theme.fill_missing_panoses(&mut table);
        assert_eq!(table.len(), 1);
        assert_eq!(table[" Book "], "020B0600000000000000");
        table.clear();
        theme.fill_missing_panoses(&mut table);
        assert_eq!(table["book"], "02020600000000000000");
    }

    #[test]
    fn keeps_strict_iana_charsets_and_panose() {
        let xml = format!(
            r#"<w:fonts xmlns:w="{W_NS}">
                 <w:font w:name="Strict GBK">
                   <w:charset w:characterSet="GBK"/>
                   <w:panose1 w:val="02010600030101010101"/>
                 </w:font>
                 <w:font w:name="Strict JIS">
                   <w:charset w:characterSet="Shift_JIS"/>
                 </w:font>
                 <w:font w:name="Both">
                   <w:charset w:val="88" w:characterSet="Shift_JIS"/>
                 </w:font>
                 <w:font w:name="Unknown Set">
                   <w:charset w:characterSet="x-unregistered"/>
                   <w:panose1 w:val="not-hex"/>
                 </w:font>
                 <w:font w:name="No Charset"/>
               </w:fonts>"#,
        );

        let (_, _, charsets, panoses, _, _) = parse_font_table(&xml);

        assert_eq!(charsets.get("Strict GBK").map(String::as_str), Some("86"));
        assert_eq!(charsets.get("Strict JIS").map(String::as_str), Some("80"));
        assert_eq!(charsets.get("Both").map(String::as_str), Some("88"));
        assert!(!charsets.contains_key("Unknown Set"));
        assert!(!charsets.contains_key("No Charset"));
        assert_eq!(
            panoses.get("Strict GBK").map(String::as_str),
            Some("02010600030101010101")
        );
        assert!(!panoses.contains_key("Unknown Set"));
    }

    #[test]
    fn keeps_signature_code_pages_with_alternate_names() {
        let xml = format!(
            r#"<w:fonts xmlns:w="{W_NS}">
                 <w:font w:name="Face A">
                   <w:altName w:val="Alias A"/>
                   <w:sig w:usb0="00000003" w:csb0="0002009f" w:csb1="00000000"/>
                 </w:font>
                 <w:font w:name="Face B">
                   <w:sig w:csb0="not-hex"/>
                 </w:font>
                 <w:font w:name="Face C"/>
               </w:fonts>"#,
        );

        let (_, _, _, _, code_pages, _) = parse_font_table(&xml);

        assert_eq!(
            code_pages.get("Face A").map(String::as_str),
            Some("0002009F")
        );
        assert_eq!(
            code_pages.get("Alias A").map(String::as_str),
            Some("0002009F")
        );
        assert!(!code_pages.contains_key("Face B"));
        assert!(!code_pages.contains_key("Face C"));
    }
}

/// ECMA-376 §17.8.3.3-.6 — embedded-font references (`<w:embed*>`) from
/// `word/fontTable.xml`, resolved through the fontTable's own relationships.
#[cfg(test)]
mod embedded_font_tests {
    use super::*;
    use crate::xml_util::{R_NS, W_NS};

    fn font_table(inner: &str) -> String {
        format!(
            r#"<w:fonts xmlns:w="{w}" xmlns:r="{r}">{inner}</w:fonts>"#,
            w = W_NS,
            r = R_NS,
        )
    }

    fn internal_rel(target: &str) -> RelTarget {
        RelTarget {
            target: target.to_string(),
            relationship_type: None,
            mode: TargetMode::Internal,
        }
    }

    /// A font declaring both `<w:embedRegular>` and `<w:embedBold>` yields two
    /// `EmbeddedFont` entries, each carrying the family name, the style slot, the
    /// resolved part path (Target resolved against `word/`), and the fontKey.
    #[test]
    fn regular_and_bold_slots_resolve() {
        let xml = font_table(
            r#"<w:font w:name="Ubuntu">
                 <w:embedRegular r:id="rId1" w:fontKey="{KEY-REG}"/>
                 <w:embedBold r:id="rId2" w:fontKey="{KEY-BOLD}"/>
               </w:font>"#,
        );
        let mut rels = BTreeMap::new();
        rels.insert("rId1".to_string(), internal_rel("fonts/font1.odttf"));
        rels.insert("rId2".to_string(), internal_rel("fonts/font2.odttf"));

        let fonts = parse_embedded_fonts(&xml, &rels, "word/fontTable.xml");
        assert_eq!(fonts.len(), 2, "two embed slots ⇒ two entries");

        let reg = fonts.iter().find(|f| f.style == "regular").unwrap();
        assert_eq!(reg.font_name, "Ubuntu");
        assert_eq!(reg.part_path, "word/fonts/font1.odttf");
        assert_eq!(reg.font_key, "{KEY-REG}");

        let bold = fonts.iter().find(|f| f.style == "bold").unwrap();
        assert_eq!(bold.font_name, "Ubuntu");
        assert_eq!(bold.part_path, "word/fonts/font2.odttf");
        assert_eq!(bold.font_key, "{KEY-BOLD}");
    }

    /// All four `<w:embed*>` element names map to their style slot tokens.
    #[test]
    fn all_four_style_slots() {
        let xml = font_table(
            r#"<w:font w:name="Tahoma">
                 <w:embedRegular r:id="rId1" w:fontKey="{K1}"/>
                 <w:embedBold r:id="rId2" w:fontKey="{K2}"/>
                 <w:embedItalic r:id="rId3" w:fontKey="{K3}"/>
                 <w:embedBoldItalic r:id="rId4" w:fontKey="{K4}"/>
               </w:font>"#,
        );
        let mut rels = BTreeMap::new();
        for n in 1..=4 {
            rels.insert(
                format!("rId{n}"),
                internal_rel(&format!("fonts/font{n}.odttf")),
            );
        }
        let fonts = parse_embedded_fonts(&xml, &rels, "word/fontTable.xml");
        let mut styles: Vec<&str> = fonts.iter().map(|f| f.style.as_str()).collect();
        styles.sort_unstable();
        assert_eq!(styles, ["bold", "boldItalic", "italic", "regular"]);
    }

    /// A slot whose `r:id` has no entry in the rels map is skipped (the part
    /// cannot be located, so it cannot be registered).
    #[test]
    fn slot_with_unresolvable_rid_is_skipped() {
        let xml = font_table(
            r#"<w:font w:name="Ubuntu">
                 <w:embedRegular r:id="rId1" w:fontKey="{K1}"/>
                 <w:embedBold r:id="rIdMissing" w:fontKey="{K2}"/>
               </w:font>"#,
        );
        let mut rels = BTreeMap::new();
        rels.insert("rId1".to_string(), internal_rel("fonts/font1.odttf"));
        // rIdMissing deliberately absent.

        let fonts = parse_embedded_fonts(&xml, &rels, "word/fontTable.xml");
        assert_eq!(fonts.len(), 1, "only the resolvable slot survives");
        assert_eq!(fonts[0].style, "regular");
    }

    /// A slot missing its `w:fontKey` is skipped — §17.8.1 de-obfuscation is
    /// impossible without the key.
    #[test]
    fn slot_without_font_key_is_skipped() {
        let xml = font_table(
            r#"<w:font w:name="Ubuntu">
                 <w:embedRegular r:id="rId1"/>
               </w:font>"#,
        );
        let mut rels = BTreeMap::new();
        rels.insert("rId1".to_string(), internal_rel("fonts/font1.odttf"));

        let fonts = parse_embedded_fonts(&xml, &rels, "word/fontTable.xml");
        assert!(fonts.is_empty(), "no fontKey ⇒ slot dropped");
    }

    /// A font with a `<w:family>` classification but NO `<w:embed*>` children
    /// contributes nothing to the embedded-font list.
    #[test]
    fn font_without_embeds_yields_nothing() {
        let xml = font_table(r#"<w:font w:name="Calibri"><w:family w:val="swiss"/></w:font>"#);
        let fonts = parse_embedded_fonts(&xml, &BTreeMap::new(), "word/fontTable.xml");
        assert!(fonts.is_empty(), "no <w:embed*> ⇒ no embedded fonts");
    }

    /// A root-absolute Target (leading `/`) resolves from the package root,
    /// ignoring `base_dir` (ECMA-376 Part 2 §9.3).
    #[test]
    fn root_absolute_target_resolves_from_package_root() {
        let xml = font_table(
            r#"<w:font w:name="Ubuntu">
                 <w:embedRegular r:id="rId1" w:fontKey="{K1}"/>
               </w:font>"#,
        );
        let mut rels = BTreeMap::new();
        rels.insert("rId1".to_string(), internal_rel("/word/fonts/font1.odttf"));

        let fonts = parse_embedded_fonts(&xml, &rels, "word/fontTable.xml");
        assert_eq!(fonts.len(), 1);
        assert_eq!(fonts[0].part_path, "word/fonts/font1.odttf");
    }

    // ===== RB7: whole-document partial degradation =====

    /// Build a docx whose `word/document.xml` is exactly `document_xml` (pass raw
    /// bytes to simulate corruption). A minimal healthy rels part is included.
    fn build_docx_with_raw_document(document_xml: &[u8]) -> Vec<u8> {
        use zip::write::SimpleFileOptions;
        let rels_xml = r#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#;
        let mut buf = Vec::new();
        {
            let mut zw = zip::ZipWriter::new(std::io::Cursor::new(&mut buf));
            crate::parser::write_test_content_types(&mut zw);
            let opts = SimpleFileOptions::default();
            use std::io::Write;
            zw.start_file("word/document.xml", opts).unwrap();
            zw.write_all(document_xml).unwrap();
            zw.start_file("word/_rels/document.xml.rels", opts).unwrap();
            zw.write_all(rels_xml.as_bytes()).unwrap();
            zw.finish().unwrap();
        }
        buf
    }

    /// NEUTRALIZATION: a docx whose `word/document.xml` is malformed still opens
    /// (rather than throwing an opaque error) as a placeholder — empty body with a
    /// part-tagged `parse_error`. A healthy body is unaffected (no parse_error).
    #[test]
    fn rb7_corrupt_document_xml_degrades_to_placeholder() {
        // Healthy control: a normal body has no parse_error and keeps its content.
        let ok = parse_from_bytes(&build_docx_with_raw_document(
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>hi</w:t></w:r></w:p></w:body></w:document>"#,
        ))
        .expect("healthy docx parses");
        assert!(
            ok.parse_error.is_none(),
            "healthy doc carries no parse_error"
        );
        assert!(!ok.body.is_empty(), "healthy doc keeps its body");

        // Corrupt: unterminated <w:body> → parse_guarded fails.
        let data = build_docx_with_raw_document(
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>"#,
        );
        let doc = parse_from_bytes(&data)
            .expect("a corrupt document.xml must still open as a placeholder, not error out");
        let err = doc
            .parse_error
            .as_deref()
            .expect("degraded doc carries a parse_error");
        assert!(
            err.starts_with("word/document.xml:"),
            "error names the offending part; got {err:?}"
        );
        assert!(
            doc.body.is_empty(),
            "placeholder document has an empty body"
        );
    }

    /// A document.xml with no `<w:body>` element also degrades to a placeholder.
    #[test]
    fn rb7_missing_body_element_degrades() {
        let data = build_docx_with_raw_document(
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:document>"#,
        );
        let doc = parse_from_bytes(&data).expect("no-body docx must open as a placeholder");
        let err = doc.parse_error.as_deref().expect("carries a parse_error");
        assert!(
            err.contains("no <w:body>"),
            "error explains the cause; got {err:?}"
        );
        assert!(doc.body.is_empty());
    }
}
