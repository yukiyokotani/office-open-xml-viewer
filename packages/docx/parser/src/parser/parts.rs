//! Package parts of the main document: relationships, media, headers and
//! footers.
use super::*;

/// ECMA-376 Part 2 §9.3 relationship types identify actual DOCX stories.
/// Matching the complete URI matters: a vendor relationship ending in
/// `/comments` is not a Word comments part and must not reject the package.
const HEADER_RELATIONSHIP_TYPES: &[&str] = &[
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/header",
];

const FOOTER_RELATIONSHIP_TYPES: &[&str] = &[
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/footer",
];

pub(super) const FOOTNOTES_RELATIONSHIP_TYPES: &[&str] = &[
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/footnotes",
];

pub(super) const ENDNOTES_RELATIONSHIP_TYPES: &[&str] = &[
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/endnotes",
];

pub(super) fn is_story_relationship_type(kind: &str) -> bool {
    [
        HEADER_RELATIONSHIP_TYPES,
        FOOTER_RELATIONSHIP_TYPES,
        FOOTNOTES_RELATIONSHIP_TYPES,
        ENDNOTES_RELATIONSHIP_TYPES,
        COMMENTS_RELATIONSHIP_TYPES,
    ]
    .iter()
    .any(|types| types.contains(&kind))
}

/// Find the first main-document relationship whose Type ends in
/// `/<type_suffix>` and resolve it to the part it names.
///
/// - `None`: there is no such relationship (callers may apply their
///   conventional-part fallback).
/// - `Some(None)`: the relationship exists but names no package part — it is
///   External (Part 2 §6.5.3.4) or its target does not resolve to a part name
///   (see [`resolve_part_name`]). Callers treat this exactly like a
///   relationship whose target part is missing.
/// - `Some(Some(path))`: the resolved ZIP part name.
pub(super) fn find_rel_part(rels_xml: &str, type_suffix: &str) -> Option<Option<String>> {
    if rels_xml.is_empty() {
        return None;
    }
    let doc = parse_guarded(rels_xml).ok()?;
    let suffix = format!("/{type_suffix}");
    doc.root_element()
        .children()
        .filter(|n| n.tag_name().name() == "Relationship")
        .find_map(|rel| {
            let target = rel.attribute("Target")?;
            rel.attribute("Type")?.ends_with(&suffix).then_some(())?;
            let external = rel
                .attribute("TargetMode")
                .is_some_and(|mode| mode.eq_ignore_ascii_case("External"));
            Some(
                (!external)
                    .then(|| resolve_part_name(DOCUMENT_PART, target))
                    .flatten(),
            )
        })
}

/// Read a part located by [`find_rel_part`]; an unresolvable relationship
/// reads exactly like an absent part.
pub(super) fn read_part_string(zip: &mut Zip, path: Option<&str>) -> Result<String, String> {
    match path {
        Some(path) => read_zip_string(zip, path),
        None => Err("relationship names no package part".to_string()),
    }
}

pub(super) const COMMENTS_RELATIONSHIP_TYPES: &[&str] = &[
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/comments",
];

pub(super) const COMMENTS_EXTENDED_RELATIONSHIP_TYPES: &[&str] =
    &["http://schemas.microsoft.com/office/2011/relationships/commentsExtended"];

/// Resolve a package-owned relationship only when its Type is one of the exact
/// format-defined URIs. ECMA-376 Part 2 §9.3 makes TargetMode part of relationship
/// semantics; absent TargetMode defaults to Internal, while External targets do
/// not name package parts.
pub(super) fn find_internal_rel_target_by_types(
    rels_xml: &str,
    relationship_types: &[&str],
) -> Option<String> {
    if rels_xml.is_empty() {
        return None;
    }
    let doc = parse_guarded(rels_xml).ok()?;
    ooxml_common::rels::find_internal_rel_target_by_types(&doc, relationship_types)
}

/// Media map for a part's OWN relationships (`<dir>/_rels/<name>.rels`,
/// ECMA-376 Part 2 §6.5.2.3), resolved against that part.
pub(super) fn load_part_media_map(zip: &mut Zip, source_part: &str) -> HashMap<String, String> {
    let rels_xml = read_zip_string(zip, &relationship_part_path(source_part)).unwrap_or_default();
    load_media_map(zip, &parse_opc_rels(&rels_xml), source_part)
}

/// Build a map of rId → embedded **zip path** (e.g. `word/media/image1.png`) for
/// every relationship targeting a media/image part. The bytes are NOT read here:
/// images are fetched lazily by path at render time (via the `extract_image`
/// worker message), so parse only resolves and validates the path. An entry is
/// emitted only when the part actually exists in the archive, preserving the
/// previous "drop unresolvable blips" behavior.
pub(super) fn load_media_map(
    zip: &mut Zip,
    relationships: &BTreeMap<String, RelTarget>,
    source_part: &str,
) -> HashMap<String, String> {
    let mut media_map: HashMap<String, String> = HashMap::new();
    // Private acquisition context for VML src URIs, which are relative to the
    // owning story part (Part 4 §19.1.2.10/.11), not necessarily document.xml.
    // NUL cannot occur in an XML relationship ID. No media bytes are acquired.
    media_map.insert("\0vml-source-part".into(), source_part.into());
    for (rid, relationship) in relationships {
        // The media filter compares the Target's part-name equivalence key, so
        // `Media/Image1.png` and `%6Dedia/...` spell the same kind of target.
        let target = ooxml_common::rels::part_name_equivalence_key(&relationship.target);
        if target.contains("media/") || target.contains("image") {
            // Resolve the Target against the source part via the shared OPC
            // resolver (ECMA-376 Part 2 §6.4/§6.5.2.3, RFC 3986 §5): this
            // handles root-absolute (`/word/media/...`), `./` and `../`
            // Targets, so a chart/footnote media ref like `../media/image.png`
            // (source `word/charts/chart1.xml`) resolves to
            // `word/media/image.png`. External targets and references that
            // name no package part are dropped like a missing part.
            let Some(path) = relationship.resolve_part(source_part) else {
                continue;
            };
            // Confirm the part exists before mapping the rId (keeps the lazy
            // pipeline honest: a path in the map is always extractable), and
            // publish its stored ZIP item name so equivalent spellings of one
            // part share one model path. `entry_name` consults only the
            // central directory — no inflate.
            if let Some(stored) = zip.entry_name(&path) {
                media_map.insert(
                    format!(
                        "\0vml-part:{}",
                        ooxml_common::rels::part_name_equivalence_key(&stored)
                    ),
                    stored.clone(),
                );
                media_map.insert(rid.clone(), stored);
            }
        }
    }
    media_map
}

/// The header and footer parts parsed so far. Every section holds the parts that
/// it names or inherits (ECMA-376 Part 1 §17.10.1), and the parse of a part
/// depends on its section only through the character grid and the list counters
/// that the stories before it left. A part that many sections use is parsed once
/// for each of these and copied for the others.
#[derive(Default)]
pub(super) struct HeaderFooterParts(
    HashMap<(String, &'static str, Option<u64>), ParsedHeaderFooter>,
);

struct ParsedHeaderFooter {
    body: Vec<BodyElement>,
    diagnostics: Vec<ParseDiagnostic>,
    /// The labels it took from the document's counters, which it advances anew
    /// in each section.
    labels: Vec<ResolvedLabel>,
}

/// A text box counts on a copy of the counters, which records no labels.
fn holds_text_box(root: roxmltree::Node) -> bool {
    root.descendants()
        .any(|node| node.tag_name().name() == "txbxContent")
}

#[allow(clippy::too_many_arguments)]
pub(super) fn load_header_footer_set(
    zip: &mut Zip,
    relationships: &BTreeMap<String, RelTarget>,
    revision_view: &RevisionView,
    references: &StoryRefs,
    root_tag: &'static str,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    theme: &ThemeColors,
    parsed: &mut HeaderFooterParts,
    diagnostics: &mut Vec<ParseDiagnostic>,
) -> HeadersFooters {
    let mut out = HeadersFooters::default();
    for (kind, rid) in references.iter() {
        let mut publish = |body| {
            let hf = Some(HeaderFooter { body });
            match kind {
                "first" => out.first = hf,
                "even" => out.even = hf,
                _ => out.default = hf,
            }
        };
        let key = (
            rid.to_string(),
            root_tag,
            active_character_grid_delta_pt().map(f64::to_bits),
        );
        if let Some(part) = parsed
            .0
            .get(&key)
            .filter(|part| num_map.repeat_labels(&part.labels))
        {
            commit_story_diagnostics(part.diagnostics.clone(), diagnostics);
            publish(part.body.clone());
            continue;
        }
        let number = relationships.range(..rid.to_string()).count() as u32 + 1;
        // ECMA-376 Part 2 §6.5.2.3: the header/footer part is the document
        // relationship's target resolved against `word/document.xml`. A
        // relationship naming no package part is skipped like a missing part.
        let Some(path) = relationships
            .get(rid)
            .and_then(|relationship| relationship.resolve_part(DOCUMENT_PART))
        else {
            continue;
        };
        let xml = match read_zip_string(zip, &path) {
            Ok(s) => revision_view.story_part(s, number),
            Err(_) => continue,
        };

        // Per-part rels for image/chart resolution, resolved against this part.
        let rels_xml = read_zip_string(zip, &relationship_part_path(&path)).unwrap_or_default();
        let local_rel_map = parse_rels(&rels_xml);
        let local_relationships = parse_opc_rels(&rels_xml);
        let local_media_map = load_media_map(zip, &local_relationships, &path);
        let local_chart_map = load_chart_map(zip, &local_relationships, &path, theme);

        let xml_doc = match parse_guarded(&xml) {
            Ok(d) => d,
            // Corrupt optional stories may degrade; depth failures have already
            // poisoned the operation and cannot publish missing headers/footers.
            Err(_) => continue,
        };
        let Some(root) = xml_doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == root_tag)
        else {
            continue;
        };

        // Header/footer bodies carry no nested sections, so pass an empty
        // section-resolution map (any stray sectPr would only produce an empty
        // resolved set, never recursing into header loading).
        let ((body, local_diagnostics), labels) = num_map.record_labels(|num_map| {
            parse_body_elements_with_diagnostics(
                root,
                style_map,
                num_map,
                &local_media_map,
                &local_chart_map,
                &local_rel_map,
                theme,
                &HashMap::new(),
                StoryFlow::Fixed {
                    breaks_end_lines: root_tag == "hdr",
                },
                Vec::new(),
            )
        });
        commit_story_diagnostics(local_diagnostics.clone(), diagnostics);
        // A reference number names counters that the label may not show.
        let counted_apart = num_map.records_references && !labels.is_empty();
        if !counted_apart && !holds_text_box(root) {
            parsed.0.insert(
                key,
                ParsedHeaderFooter {
                    body: body.clone(),
                    diagnostics: local_diagnostics,
                    labels,
                },
            );
        }
        publish(body);
    }
    out
}

#[cfg(test)]
mod story_reference_order_tests {
    use std::io::{Cursor, Write};

    use super::*;
    use zip::write::SimpleFileOptions;

    /// One list runs through the headers and footers of two sections. Its
    /// numbers follow the references, whatever their types.
    #[test]
    fn a_list_through_several_headers_is_numbered_in_the_order_of_the_references() {
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let reference = |story: &str, kind: &str, id: &str| {
            format!(r#"<w:{story}Reference w:type="{kind}" r:id="{id}"/>"#)
        };
        let document = format!(
            r#"<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body><w:p><w:pPr><w:sectPr>{}{}{}{}{}{}</w:sectPr></w:pPr></w:p><w:sectPr>{}</w:sectPr></w:body></w:document>"#,
            reference("header", "even", "h1"),
            reference("footer", "first", "f1"),
            reference("header", "default", "h2"),
            reference("footer", "even", "f2"),
            reference("header", "first", "h3"),
            reference("footer", "default", "f3"),
            reference("header", "even", "h4"),
        );
        let numbering = format!(
            r#"<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>"#
        );
        let mut relationships = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="n" Type="{R}/numbering" Target="numbering.xml"/>"#
        );
        let mut parts = vec![
            ("word/document.xml".to_string(), document),
            ("word/numbering.xml".to_string(), numbering),
        ];
        for (id, story, root) in [
            ("h1", "header", "hdr"),
            ("h2", "header", "hdr"),
            ("h3", "header", "hdr"),
            ("h4", "header", "hdr"),
            ("f1", "footer", "ftr"),
            ("f2", "footer", "ftr"),
            ("f3", "footer", "ftr"),
        ] {
            relationships.push_str(&format!(
                r#"<Relationship Id="{id}" Type="{R}/{story}" Target="{id}.xml"/>"#
            ));
            parts.push((
                format!("word/{id}.xml"),
                format!(
                    r#"<w:{root} xmlns:w="{W}"><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:p></w:{root}>"#
                ),
            ));
        }
        relationships.push_str("</Relationships>");
        parts.push(("word/_rels/document.xml.rels".to_string(), relationships));
        let mut bytes = Vec::new();
        let mut archive = zip::ZipWriter::new(Cursor::new(&mut bytes));
        write_test_content_types(&mut archive);
        for (path, content) in &parts {
            archive
                .start_file(path.as_str(), SimpleFileOptions::default())
                .unwrap();
            archive.write_all(content.as_bytes()).unwrap();
        }
        archive.finish().unwrap();

        let numbers = |set: &HeadersFooters| {
            [&set.first, &set.even, &set.default].map(|story| {
                match story.as_ref().and_then(|story| story.body.first()) {
                    Some(BodyElement::Paragraph(p)) => p.numbering.as_ref().unwrap().text.clone(),
                    _ => panic!("the story has its paragraph"),
                }
            })
        };
        for parser in [
            parse as fn(&mut Zip) -> Result<Document, String>,
            parse_streamed,
        ] {
            let mut zip = open_zip(bytes.clone()).expect("test package opens");
            let parsed = zip
                .run_operation("story-reference-order", parser)
                .expect("parses");
            let Some(BodyElement::SectionBreak {
                headers, footers, ..
            }) = parsed
                .body
                .iter()
                .find(|element| matches!(element, BodyElement::SectionBreak { .. }))
            else {
                panic!("the first section ends");
            };
            // First, even, default.
            assert_eq!(numbers(headers), ["3", "1", "2"]);
            assert_eq!(numbers(footers), ["4", "5", "6"]);
            // The second section replaces its even header alone.
            assert_eq!(numbers(&parsed.headers), ["8", "9", "7"]);
            assert_eq!(numbers(&parsed.footers), ["10", "11", "12"]);
        }
    }
}
