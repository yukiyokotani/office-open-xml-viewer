//! Tracked changes and comments (ECMA-376 §17.13).
use super::*;

/// Validate the lexical space of ECMA-376 `ST_DecimalNumber` (`xsd:integer`).
/// Only XML Schema whitespace is collapsed; Rust `str::trim` would also accept
/// NBSP and other Unicode separators that are not part of that lexical space.
pub(super) fn valid_decimal_number(value: &str) -> Option<String> {
    let collapsed =
        value.trim_matches(|character| matches!(character, '\u{9}' | '\u{a}' | '\u{d}' | ' '));
    let digits = collapsed.strip_prefix(['-', '+']).unwrap_or(collapsed);
    (!digits.is_empty() && digits.chars().all(|character| character.is_ascii_digit()))
        .then(|| collapsed.to_string())
}

/// Walks the body revision wrappers and returns one `DocxRevision` per event.
/// Insertions and move destinations use descendant `<w:t>`; deletions use
/// `<w:delText>`; move sources accept either representation because both occur
/// in producer output while the wrapper supplies the final-state semantics.
pub(super) fn collect_revisions(body: roxmltree::Node) -> Vec<crate::types::DocxRevision> {
    let mut out = Vec::new();
    for node in body
        .descendants()
        .filter(|n| n.is_element() && is_w_ns(n.tag_name().namespace()))
    {
        let kind = match node.tag_name().name() {
            "ins" => "insertion",
            "del" => "deletion",
            "moveFrom" => "moveFrom",
            "moveTo" => "moveTo",
            _ => continue,
        };
        let author = node
            .attributes()
            .find(|a| a.name() == "author")
            .map(|a| a.value().to_string())
            .filter(|s| !s.is_empty());
        let date = node
            .attributes()
            .find(|a| a.name() == "date")
            .map(|a| a.value().to_string())
            .filter(|s| !s.is_empty());
        let id = attr_w(node, "id").and_then(|value| valid_decimal_number(&value));
        let mut text = String::new();
        for t in node
            .descendants()
            .filter(|n| n.is_element() && is_w_ns(n.tag_name().namespace()))
        {
            let tag = t.tag_name().name();
            let is_text = matches!(kind, "insertion" | "moveTo") && tag == "t"
                || kind == "deletion" && tag == "delText"
                || kind == "moveFrom" && matches!(tag, "t" | "delText");
            if is_text {
                if let Some(s) = t.text() {
                    text.push_str(s);
                }
            }
        }
        out.push(crate::types::DocxRevision {
            kind: kind.to_string(),
            id,
            author,
            date,
            text,
        });
    }
    out
}

/// One `w15:commentEx` entry from word/commentsExtended.xml ([MS-DOCX]
/// §2.5.3.1), keyed externally by its `w15:paraId`.
#[derive(Default)]
pub(super) struct CommentExtendedInfo {
    /// `w15:done` — the thread is marked resolved.
    done: bool,
    /// `w15:paraIdParent` — the parent comment's LAST body paragraph
    /// `w14:paraId`; present on replies only.
    parent_para_id: Option<String>,
}

pub(crate) const W15_NS: &str = "http://schemas.microsoft.com/office/word/2012/wordml";

fn collapse_xml_schema_whitespace(value: &str) -> String {
    value
        .split(['\u{9}', '\u{a}', '\u{d}', ' '])
        .filter(|part| !part.is_empty())
        .collect::<Vec<_>>()
        .join(" ")
}

fn canonical_long_hex_number(value: &str) -> Option<String> {
    let collapsed = collapse_xml_schema_whitespace(value);
    (collapsed.len() == 8 && collapsed.bytes().all(|byte| byte.is_ascii_hexdigit()))
        .then(|| collapsed.to_ascii_uppercase())
}

fn parse_w12_on_off(value: &str) -> Option<bool> {
    parse_on_off(&collapse_xml_schema_whitespace(value))
}

/// Parse word/commentsExtended.xml into a `paraId → info` map. Attribute
/// lookup is by local name (the part authors them in the w15 namespace).
pub(super) fn parse_comments_extended(xml: &str) -> HashMap<String, CommentExtendedInfo> {
    let Ok(doc) = parse_guarded(xml) else {
        return HashMap::new();
    };
    let mut out = HashMap::new();
    for entry in doc.descendants().filter(|n| {
        n.is_element()
            && n.tag_name().name() == "commentEx"
            && n.tag_name().namespace() == Some(W15_NS)
    }) {
        let Some(para_id) = entry
            .attribute((W15_NS, "paraId"))
            .and_then(canonical_long_hex_number)
        else {
            continue;
        };
        let done = match entry.attribute((W15_NS, "done")) {
            Some(value) => {
                let Some(done) = parse_w12_on_off(value) else {
                    continue;
                };
                done
            }
            None => false,
        };
        let parent_para_id = match entry.attribute((W15_NS, "paraIdParent")) {
            Some(value) => {
                let Some(parent) = canonical_long_hex_number(value) else {
                    continue;
                };
                Some(parent)
            }
            None => None,
        };
        out.insert(
            para_id,
            CommentExtendedInfo {
                done,
                parent_para_id,
            },
        );
    }
    out
}

/// Parse word/comments.xml, joining [MS-DOCX] §2.5.3.1 commentsExtended
/// threading facts when present. The join key is the `w14:paraId` of each
/// comment's LAST body paragraph (that is what `w15:commentEx@paraId` and
/// `@paraIdParent` reference). An empty `extended` map (no
/// word/commentsExtended.xml) leaves every comment an unresolved top-level
/// entry with `parent_id`/`resolved` absent — the pre-threading shape.
pub(super) fn parse_comments_with_extended(
    xml: &str,
    extended: &HashMap<String, CommentExtendedInfo>,
) -> Vec<crate::types::DocxComment> {
    let Ok(doc) = parse_guarded(xml) else {
        return Vec::new();
    };
    // Pass 1: the flat entries plus each comment's last-paragraph paraId.
    let mut entries: Vec<(crate::types::DocxComment, Option<String>)> = Vec::new();
    for c in doc.descendants().filter(|n| {
        n.is_element() && n.tag_name().name() == "comment" && is_w_ns(n.tag_name().namespace())
    }) {
        let id = attr_w(c, "id").unwrap_or_default();
        if id.is_empty() {
            continue;
        }
        let author = attr_w(c, "author").filter(|s| !s.is_empty());
        let initials = attr_w(c, "initials").filter(|s| !s.is_empty());
        let date = attr_w(c, "date").filter(|s| !s.is_empty());
        let mut text = String::new();
        for t in c.descendants().filter(|n| {
            n.is_element() && n.tag_name().name() == "t" && is_w_ns(n.tag_name().namespace())
        }) {
            if let Some(s) = t.text() {
                text.push_str(s);
            }
        }
        // Per-paragraph projection for balloon rendering (one entry per
        // `<w:p>`, empty string for an empty paragraph) and the threading join
        // key: the LAST paragraph's `w14:paraId`.
        let mut paragraphs: Vec<String> = Vec::new();
        let mut last_para_id: Option<String> = None;
        for p in c.descendants().filter(|n| {
            n.is_element() && n.tag_name().name() == "p" && is_w_ns(n.tag_name().namespace())
        }) {
            let mut para_text = String::new();
            for t in p.descendants().filter(|n| {
                n.is_element() && n.tag_name().name() == "t" && is_w_ns(n.tag_name().namespace())
            }) {
                if let Some(s) = t.text() {
                    para_text.push_str(s);
                }
            }
            paragraphs.push(para_text);
            last_para_id =
                attr_w14(p, "paraId").and_then(|value| canonical_long_hex_number(&value));
        }
        entries.push((
            crate::types::DocxComment {
                id,
                author,
                initials,
                date,
                text,
                parent_id: None,
                resolved: None,
                paragraphs,
            },
            last_para_id,
        ));
    }

    // Pass 2: resolve paraIdParent → the parent comment's w:id, and surface
    // the done flag.
    let para_id_to_comment_id: HashMap<&str, &str> = entries
        .iter()
        .filter_map(|(comment, last_para_id)| {
            last_para_id
                .as_deref()
                .map(|para_id| (para_id, comment.id.as_str()))
        })
        .collect();
    let parents_and_resolved: Vec<(Option<String>, Option<bool>)> = entries
        .iter()
        .map(|(_, last_para_id)| {
            let Some(info) = last_para_id.as_deref().and_then(|pid| extended.get(pid)) else {
                return (None, None);
            };
            let parent_id = info
                .parent_para_id
                .as_deref()
                .and_then(|pid| para_id_to_comment_id.get(pid))
                .map(|id| id.to_string());
            (parent_id, Some(info.done))
        })
        .collect();
    entries
        .into_iter()
        .zip(parents_and_resolved)
        .map(|((mut comment, _), (parent_id, resolved))| {
            comment.parent_id = parent_id;
            comment.resolved = resolved;
            comment
        })
        .collect()
}

// ===== ECMA-376 §17.13.5.22 / §17.13.5.25: <w:moveFrom> / <w:moveTo> move revisions =====
//
// End-to-end (zip → parse) tests for tracked-change moves: descendant runs are
// tagged with a RunRevision (like w:ins/w:del), the flat revision data includes
// all four event kinds, and content projections follow final-state semantics.
#[cfg(test)]
mod tracked_change_move_tests {
    use super::*;
    use crate::types::{BodyElement, DocRun, Document};
    use std::io::{Cursor, Write};
    use zip::write::SimpleFileOptions;

    fn build_docx(document_xml: &str) -> Vec<u8> {
        let mut bytes = Vec::new();
        {
            let mut archive = zip::ZipWriter::new(Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut archive);
            let options = SimpleFileOptions::default();
            archive.start_file("word/document.xml", options).unwrap();
            archive.write_all(document_xml.as_bytes()).unwrap();
            archive.finish().unwrap();
        }
        bytes
    }

    fn parse_doc(document_xml: &str) -> Document {
        let mut zip = open_zip(build_docx(document_xml)).expect("test package opens");
        zip.run_operation("move-tests", parse)
            .expect("test document parses")
    }

    fn moved_doc() -> Document {
        parse_doc(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
              <w:p>
                <w:r><w:t xml:space="preserve">Keep </w:t></w:r>
                <w:ins w:id="1" w:author="Alice" w:date="2024-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins>
                <w:moveFromRangeStart w:id="20" w:name="move1" w:author="Bob" w:date="2024-01-02T00:00:00Z"/>
                <w:moveFrom w:id="2" w:author="Bob" w:date="2024-01-02T00:00:00Z"><w:r><w:t>moved away</w:t></w:r></w:moveFrom>
                <w:moveFromRangeEnd w:id="20"/>
                <w:moveToRangeStart w:id="30" w:name="move1" w:author="Bob" w:date="2024-01-02T00:00:00Z"/>
                <w:moveTo w:id="3" w:author="Bob" w:date="2024-01-02T00:00:00Z"><w:r><w:t>moved here</w:t></w:r></w:moveTo>
                <w:moveToRangeEnd w:id="30"/>
                <w:del w:id="4" w:author="Alice" w:date="2024-01-03T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del>
              </w:p>
            </w:body></w:document>"#,
        )
    }

    #[test]
    fn revision_ids_follow_the_st_decimal_number_lexical_space() {
        let doc = parse_doc(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
              <w:p>
                <w:ins w:id=" +01 " w:author="Alice"><w:r><w:t>valid</w:t></w:r></w:ins>
                <w:del w:id="&#xA0;2&#xA0;" w:author="Alice"><w:r><w:delText>invalid</w:delText></w:r></w:del>
              </w:p>
            </w:body></w:document>"#,
        );
        assert_eq!(doc.revisions[0].id.as_deref(), Some("+01"));
        assert_eq!(doc.revisions[1].id, None);
        let BodyElement::Paragraph(paragraph) = &doc.body[0] else {
            panic!("expected paragraph");
        };
        let ids = paragraph
            .runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some(
                    text.revision
                        .as_ref()
                        .and_then(|revision| revision.id.as_deref()),
                ),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(ids, vec![Some("+01"), None]);
    }

    fn paragraph_text_revisions(doc: &Document) -> Vec<(String, Option<String>, Option<String>)> {
        let BodyElement::Paragraph(p) = doc
            .body
            .iter()
            .find(|el| matches!(el, BodyElement::Paragraph(_)))
            .expect("one paragraph")
        else {
            unreachable!()
        };
        p.runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some((
                    t.text.clone(),
                    t.revision.as_ref().map(|rev| rev.kind.clone()),
                    t.revision.as_ref().and_then(|rev| rev.author.clone()),
                )),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn move_wrappers_tag_descendant_runs_with_kind_author_and_date() {
        let doc = moved_doc();
        assert_eq!(
            paragraph_text_revisions(&doc),
            vec![
                ("Keep ".to_string(), None, None),
                (
                    "added".to_string(),
                    Some("insertion".to_string()),
                    Some("Alice".to_string()),
                ),
                (
                    "moved away".to_string(),
                    Some("moveFrom".to_string()),
                    Some("Bob".to_string()),
                ),
                (
                    "moved here".to_string(),
                    Some("moveTo".to_string()),
                    Some("Bob".to_string()),
                ),
                (
                    "removed".to_string(),
                    Some("deletion".to_string()),
                    Some("Alice".to_string()),
                ),
            ],
        );
    }

    #[test]
    fn flat_revisions_list_includes_move_source_and_destination() {
        let doc = moved_doc();
        assert_eq!(
            doc.revisions
                .iter()
                .map(|rev| (rev.kind.as_str(), rev.text.as_str()))
                .collect::<Vec<_>>(),
            vec![
                ("insertion", "added"),
                ("moveFrom", "moved away"),
                ("moveTo", "moved here"),
                ("deletion", "removed"),
            ],
        );
        assert_eq!(
            doc.revisions
                .iter()
                .map(|revision| revision.id.as_deref())
                .collect::<Vec<_>>(),
            vec![Some("1"), Some("2"), Some("3"), Some("4")],
        );
        let BodyElement::Paragraph(paragraph) = &doc.body[0] else {
            unreachable!()
        };
        assert_eq!(
            paragraph
                .runs
                .iter()
                .filter_map(|run| match run {
                    DocRun::Text(text) => text
                        .revision
                        .as_ref()
                        .and_then(|revision| revision.id.as_deref()),
                    _ => None,
                })
                .collect::<Vec<_>>(),
            vec!["1", "2", "3", "4"],
        );
    }

    #[test]
    fn flat_revisions_ignore_drawingml_move_to_homonyms() {
        let doc = parse_doc(
            r#"<w:document
              xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body>
              <w:p>
                <w:r><w:drawing><a:custGeom><a:pathLst><a:path>
                  <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
                </a:path></a:pathLst></a:custGeom></w:drawing></w:r>
                <w:moveTo w:id="3" w:author="Bob"><w:r><w:t>kept move</w:t></w:r></w:moveTo>
              </w:p>
            </w:body></w:document>"#,
        );
        assert_eq!(
            doc.revisions
                .iter()
                .map(|revision| (revision.kind.as_str(), revision.text.as_str()))
                .collect::<Vec<_>>(),
            vec![("moveTo", "kept move")],
            "only WordprocessingML revision wrappers belong to §17.13.5",
        );
    }

    #[test]
    fn revision_free_paragraph_omits_the_private_sidecar() {
        let doc = parse_doc(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
              <w:p><w:r><w:t>ordinary</w:t></w:r><w:r><w:br/></w:r></w:p>
            </w:body></w:document>"#,
        );
        let BodyElement::Paragraph(paragraph) = &doc.body[0] else {
            panic!("expected paragraph");
        };
        assert!(paragraph.run_revisions.is_empty());
        let wire = serde_json::to_value(paragraph).expect("paragraph serializes");
        assert!(
            wire.get("__runRevisions").is_none(),
            "revision-free paragraphs must preserve the zero-sidecar fast path",
        );
    }

    #[test]
    fn markdown_projection_emits_the_final_revision_state() {
        // A content export follows the final document state: insertions and
        // move destinations are visible; deletions and move sources are not.
        let doc = moved_doc();
        assert_eq!(
            docx_model::markdown::render_document(&doc),
            "Keep addedmoved here\n\n",
        );
    }

    #[test]
    fn deletion_provenance_and_markdown_projection_cover_non_text_runs() {
        let doc = parse_doc(
            r#"<w:document
              xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>
              <w:p>
                <w:del w:id="1" w:author="Alice" w:date="2024-01-01T00:00:00Z">
                  <w:r><w:br/></w:r>
                  <w:fldSimple w:instr=" PAGE "><w:r><w:delText>7</w:delText></w:r></w:fldSimple>
                  <m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>
                  <w:r><w:ptab w:alignment="left" w:relativeTo="margin" w:leader="none"/></w:r>
                </w:del>
                <w:r><w:t>kept</w:t></w:r>
              </w:p>
            </w:body></w:document>"#,
        );
        let BodyElement::Paragraph(paragraph) = &doc.body[0] else {
            panic!("expected paragraph");
        };
        assert_eq!(paragraph.runs.len(), paragraph.run_revisions.len());
        assert_eq!(
            paragraph
                .run_revisions
                .iter()
                .map(|revision| revision.as_ref().map(|value| value.kind.as_str()))
                .collect::<Vec<_>>(),
            vec![
                Some("deletion"),
                Some("deletion"),
                Some("deletion"),
                Some("deletion"),
                None
            ],
        );
        assert_eq!(docx_model::markdown::render_document(&doc), "kept\n\n");
    }

    #[test]
    fn text_box_projections_show_final_text_and_tag_rich_runs() {
        let xml = r#"<wps:wsp
              xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
              xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <wps:txbx><w:txbxContent><w:p>
                <w:ins w:id="1" w:author="Alice"><w:r><w:t>Inserted</w:t></w:r></w:ins>
                <w:moveTo w:id="2" w:author="Bob"><w:r><w:t> and moved in</w:t></w:r></w:moveTo>
                <w:del w:id="3" w:author="Alice"><w:r><w:delText>gone</w:delText></w:r></w:del>
                <w:moveFrom w:id="4" w:author="Bob"><w:r><w:t>also gone</w:t></w:r></w:moveFrom>
              </w:p></w:txbxContent></wps:txbx>
            </wps:wsp>"#;
        let document = roxmltree::Document::parse(xml).expect("WPS fixture");
        let mut num_map = NumberingMap::default();
        let body = parse_shape_text_body(
            &StyleMap::default(),
            &mut num_map,
            document.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::root(),
        );

        // Legacy ShapeText projection is built at parse time, so it fixes
        // final-view semantics: w:ins / w:moveTo flatten in, w:del /
        // w:moveFrom stay invisible (§17.13.5.14 / §17.13.5.22).
        assert_eq!(
            body.legacy_blocks
                .iter()
                .map(|block| block.text.as_str())
                .collect::<Vec<_>>(),
            ["Inserted and moved in"],
        );

        // The rich wire goes through the body paragraph parser, so its runs
        // carry the full revision tags for variant-aware layout.
        let TextBoxBlockWire::Body(BodyElement::Paragraph(p)) = &body.content[0] else {
            panic!("expected a paragraph block");
        };
        assert_eq!(
            p.runs
                .iter()
                .filter_map(|r| match r {
                    DocRun::Text(t) => Some((
                        t.text.as_str(),
                        t.revision.as_ref().map(|rev| rev.kind.as_str()),
                    )),
                    _ => None,
                })
                .collect::<Vec<_>>(),
            vec![
                ("Inserted", Some("insertion")),
                (" and moved in", Some("moveTo")),
                ("gone", Some("deletion")),
                ("also gone", Some("moveFrom")),
            ],
        );
    }
}

// ===== ECMA-376 §17.13.4: comment anchors + [MS-DOCX] §2.5.3.1 commentsExtended threading =====
//
// End-to-end (zip → parse) tests: commentRangeStart/End and commentReference
// become zero-width paragraph-level boundary marks (no run is painted and
// layout width is unchanged; the parser may preserve an addressable run
// boundary); word/comments.xml gains a per-paragraph body
// projection; word/commentsExtended.xml supplies reply threading (paraIdParent
// joined via each comment's LAST body-paragraph w14:paraId) and the resolved
// flag. A document without comments serializes byte-identically (serde-skip).
#[cfg(test)]
mod comment_anchor_tests {
    use super::*;
    use crate::types::{BodyElement, DocRun, Document};
    use std::io::{Cursor, Write};
    use zip::write::SimpleFileOptions;

    fn build_docx(parts: &[(&str, &str)]) -> Vec<u8> {
        let mut bytes = Vec::new();
        {
            let mut archive = zip::ZipWriter::new(Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut archive);
            let options = SimpleFileOptions::default();
            for (path, content) in parts {
                archive.start_file(*path, options).unwrap();
                archive.write_all(content.as_bytes()).unwrap();
            }
            archive.finish().unwrap();
        }
        bytes
    }

    fn parse_parts(parts: &[(&str, &str)]) -> Document {
        let mut zip = open_zip(build_docx(parts)).expect("test package opens");
        zip.run_operation("comment-tests", parse)
            .expect("test document parses")
    }

    fn paragraphs(doc: &Document) -> Vec<&crate::types::DocParagraph> {
        doc.body
            .iter()
            .filter_map(|el| match el {
                BodyElement::Paragraph(p) => Some(p.as_ref()),
                _ => None,
            })
            .collect()
    }

    fn marks(p: &crate::types::DocParagraph) -> Vec<(&str, &str, u32)> {
        p.comment_marks
            .iter()
            .map(|m| (m.id.as_str(), m.kind.as_str(), m.run_index))
            .collect()
    }

    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
    const W15: &str = "http://schemas.microsoft.com/office/word/2012/wordml";

    #[test]
    fn range_and_reference_marks_record_run_boundaries_without_producing_runs() {
        let doc = parse_parts(&[(
            "word/document.xml",
            &format!(
                r#"<w:document xmlns:w="{W}"><w:body>
                  <w:p>
                    <w:r><w:t>before </w:t></w:r>
                    <w:commentRangeStart w:id="3"/>
                    <w:r><w:rPr><w:b/></w:rPr><w:t>annotated</w:t></w:r>
                    <w:commentRangeEnd w:id="3"/>
                    <w:r><w:commentReference w:id="3"/></w:r>
                    <w:r><w:t> after</w:t></w:r>
                  </w:p>
                </w:body></w:document>"#
            ),
        )]);
        let paras = paragraphs(&doc);
        let p = paras[0];
        // The reference-only run produces no output run: text runs are exactly
        // the authored visible text, so geometry is untouched.
        assert_eq!(
            p.runs
                .iter()
                .filter_map(|r| match r {
                    DocRun::Text(t) => Some(t.text.as_str()),
                    _ => None,
                })
                .collect::<Vec<_>>(),
            ["before ", "annotated", " after"],
        );
        assert_eq!(
            marks(p),
            vec![
                ("3", "rangeStart", 1),
                ("3", "rangeEnd", 2),
                ("3", "reference", 2),
            ],
        );
    }

    #[test]
    fn cross_paragraph_range_splits_marks_across_paragraphs() {
        let doc = parse_parts(&[(
            "word/document.xml",
            &format!(
                r#"<w:document xmlns:w="{W}"><w:body>
                  <w:p>
                    <w:r><w:t>one </w:t></w:r>
                    <w:commentRangeStart w:id="9"/>
                    <w:r><w:t>two</w:t></w:r>
                  </w:p>
                  <w:p>
                    <w:r><w:t>three</w:t></w:r>
                    <w:commentRangeEnd w:id="9"/>
                    <w:r><w:commentReference w:id="9"/></w:r>
                  </w:p>
                </w:body></w:document>"#
            ),
        )]);
        let paras = paragraphs(&doc);
        assert_eq!(marks(paras[0]), vec![("9", "rangeStart", 1)]);
        assert_eq!(
            marks(paras[1]),
            vec![("9", "rangeEnd", 1), ("9", "reference", 1)],
        );
    }

    #[test]
    fn comment_reference_keeps_its_ct_r_child_order() {
        let doc = parse_parts(&[(
            "word/document.xml",
            &format!(
                r#"<w:document xmlns:w="{W}"><w:body><w:p>
                  <w:r><w:commentReference w:id="1"/><w:t>A</w:t></w:r>
                  <w:r><w:t>B</w:t><w:commentReference w:id="2"/></w:r>
                  <w:r><w:t>C</w:t><w:commentReference w:id="3"/><w:t>D</w:t></w:r>
                </w:p></w:body></w:document>"#
            ),
        )]);
        let paragraph = paragraphs(&doc)[0];
        assert_eq!(
            paragraph
                .runs
                .iter()
                .filter_map(|run| match run {
                    DocRun::Text(text) => Some(text.text.as_str()),
                    _ => None,
                })
                .collect::<Vec<_>>(),
            ["A", "B", "C", "D"],
        );
        assert_eq!(
            marks(paragraph),
            vec![
                ("1", "reference", 0),
                ("2", "reference", 2),
                ("3", "reference", 3),
            ],
        );
    }

    #[test]
    fn no_break_hyphen_preserves_comment_boundary_without_a_break_opportunity() {
        // §17.3.3.18: a run opening with <w:noBreakHyphen/> normally merges into
        // a format-identical predecessor. A comment anchor is an addressable
        // semantic boundary, so keep the runs distinct and retain the authored
        // no-break constraint as an internal layout fact on the following run.
        let doc = parse_parts(&[(
            "word/document.xml",
            &format!(
                r#"<w:document xmlns:w="{W}"><w:body>
                  <w:p>
                    <w:r><w:t>ab</w:t></w:r>
                    <w:commentRangeStart w:id="7"/>
                    <w:r><w:noBreakHyphen/><w:t>cd</w:t></w:r>
                    <w:commentRangeEnd w:id="7"/>
                  </w:p>
                </w:body></w:document>"#
            ),
        )]);
        let paras = paragraphs(&doc);
        let p = paras[0];
        assert_eq!(
            p.runs
                .iter()
                .filter_map(|r| match r {
                    DocRun::Text(t) => Some(t.text.as_str()),
                    _ => None,
                })
                .collect::<Vec<_>>(),
            ["ab", "-cd"],
            "the comment boundary must remain a run boundary",
        );
        let second = p.runs.get(1).and_then(|run| match run {
            DocRun::Text(text) => Some(text.as_ref()),
            _ => None,
        });
        assert_eq!(second.map(|text| text.no_break_before), Some(true));
        assert_eq!(marks(p), vec![("7", "rangeStart", 1), ("7", "rangeEnd", 2)],);
    }

    #[test]
    fn comment_less_paragraph_serializes_without_comment_marks_key() {
        let doc = parse_parts(&[(
            "word/document.xml",
            &format!(
                r#"<w:document xmlns:w="{W}"><w:body>
                  <w:p><w:r><w:t>plain</w:t></w:r></w:p>
                </w:body></w:document>"#
            ),
        )]);
        let json = serde_json::to_value(paragraphs(&doc)[0]).unwrap();
        assert!(
            json.get("commentMarks").is_none(),
            "empty comment_marks must be serde-skipped so existing snapshots stay byte-identical",
        );
    }

    fn comment_parts<'a>(with_extended: bool) -> Vec<(&'a str, String)> {
        let rels_extended = if with_extended {
            r#"<Relationship Id="rExt" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>"#
        } else {
            ""
        };
        let mut parts = vec![
            (
                "word/document.xml",
                format!(
                    r#"<w:document xmlns:w="{W}"><w:body>
                      <w:p>
                        <w:commentRangeStart w:id="1"/>
                        <w:r><w:t>threaded</w:t></w:r>
                        <w:commentRangeEnd w:id="1"/>
                        <w:r><w:commentReference w:id="1"/></w:r>
                      </w:p>
                    </w:body></w:document>"#
                ),
            ),
            (
                "word/_rels/document.xml.rels",
                format!(
                    r#"<?xml version="1.0"?>
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="rCom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
                      {rels_extended}
                    </Relationships>"#
                ),
            ),
            (
                "word/comments.xml",
                format!(
                    r#"<w:comments xmlns:w="{W}" xmlns:w14="{W14}">
                      <w:comment w:id="1" w:author="Alice" w:initials="A" w:date="2024-03-01T10:00:00Z">
                        <w:p w14:paraId="AAAA1111"><w:r><w:t>Root first para</w:t></w:r></w:p>
                        <w:p w14:paraId="AAAA2222"><w:r><w:t>Root last para</w:t></w:r></w:p>
                      </w:comment>
                      <w:comment w:id="2" w:author="Bob">
                        <w:p w14:paraId="BBBB1111"><w:r><w:t>A reply</w:t></w:r></w:p>
                      </w:comment>
                      <w:comment w:id="3" w:author="Carol">
                        <w:p w14:paraId="CCCC1111"><w:r><w:t>Resolved thread</w:t></w:r></w:p>
                      </w:comment>
                    </w:comments>"#
                ),
            ),
        ];
        if with_extended {
            parts.push((
                "word/commentsExtended.xml",
                format!(
                    r#"<w15:commentsEx xmlns:w15="{W15}">
                      <w15:commentEx w15:paraId="AAAA2222" w15:done="0"/>
                      <w15:commentEx w15:paraId="BBBB1111" w15:paraIdParent="AAAA2222" w15:done="0"/>
                      <w15:commentEx w15:paraId="CCCC1111" w15:done="1"/>
                    </w15:commentsEx>"#
                ),
            ));
        }
        parts
    }

    #[test]
    fn comments_extended_joins_replies_and_resolved_state_via_last_paragraph_para_id() {
        let parts = comment_parts(true);
        let borrowed: Vec<(&str, &str)> = parts
            .iter()
            .map(|(path, content)| (*path, content.as_str()))
            .collect();
        let doc = parse_parts(&borrowed);
        let by_id = |id: &str| {
            doc.comments
                .iter()
                .find(|c| c.id == id)
                .unwrap_or_else(|| panic!("comment {id}"))
        };

        let root = by_id("1");
        assert_eq!(
            root.paragraphs,
            vec!["Root first para".to_string(), "Root last para".to_string()],
        );
        assert_eq!(
            root.text, "Root first paraRoot last para",
            "flattened join unchanged"
        );
        assert_eq!(root.parent_id, None);
        assert_eq!(root.resolved, Some(false));

        let reply = by_id("2");
        assert_eq!(
            reply.parent_id.as_deref(),
            Some("1"),
            "paraIdParent AAAA2222 is comment 1's LAST paragraph",
        );
        assert_eq!(reply.resolved, Some(false));

        let resolved = by_id("3");
        assert_eq!(resolved.resolved, Some(true));
        assert_eq!(resolved.parent_id, None);
    }

    #[test]
    fn markdown_collects_review_threads_after_the_document_body() {
        let parts = comment_parts(true);
        let borrowed: Vec<(&str, &str)> = parts
            .iter()
            .map(|(path, content)| (*path, content.as_str()))
            .collect();
        let doc = parse_parts(&borrowed);

        let markdown = docx_model::markdown::render_document(&doc);

        assert!(
            markdown.find("threaded").unwrap() < markdown.find("## Review comments").unwrap(),
            "{markdown}"
        );
        assert!(markdown.contains("### Comment 1"), "{markdown}");
        assert!(
            markdown.contains("> **Alice**\n>\n> Root first paraRoot last para"),
            "{markdown}"
        );
        assert!(
            markdown.contains(">> **Bob**\n>>\n>> A reply"),
            "{markdown}"
        );
        assert!(markdown.contains("### Comment 3 (resolved)"), "{markdown}");
    }

    #[test]
    fn comment_relationship_targets_are_opc_normalized() {
        let mut parts = comment_parts(true);
        parts[1].1 = parts[1]
            .1
            .replace(
                "Target=\"comments.xml\"",
                "Target=\"./review/../comments.xml\"",
            )
            .replace(
                "Target=\"commentsExtended.xml\"",
                "Target=\"./metadata/../commentsExtended.xml\"",
            );
        let borrowed: Vec<(&str, &str)> = parts
            .iter()
            .map(|(path, content)| (*path, content.as_str()))
            .collect();

        let doc = parse_parts(&borrowed);

        assert_eq!(doc.comments.len(), 3);
        assert_eq!(doc.comments[1].parent_id.as_deref(), Some("1"));
        assert_eq!(doc.comments[2].resolved, Some(true));
    }

    #[test]
    fn comment_relationships_require_exact_internal_types() {
        let mut parts = comment_parts(true);
        parts[1].1 = parts[1]
            .1
            .replace(
                r#"<Relationship Id="rCom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>"#,
                r#"<Relationship Id="rExternalComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml" TargetMode="External"/>
                      <Relationship Id="rPoisonComments" Type="urn:example/relationships/comments" Target="comments.xml"/>
                      <Relationship Id="rCom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="review/actual-comments.xml"/>"#,
            )
            .replace(
                r#"<Relationship Id="rExt" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>"#,
                r#"<Relationship Id="rExternalExtended" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml" TargetMode="External"/>
                      <Relationship Id="rPoisonExtended" Type="urn:example/relationships/commentsExtended" Target="commentsExtended.xml"/>
                      <Relationship Id="rExt" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="review/actual-comments-extended.xml"/>"#,
            );
        parts[2].0 = "word/review/actual-comments.xml";
        parts[3].0 = "word/review/actual-comments-extended.xml";
        parts.push((
            "word/comments.xml",
            format!(
                r#"<w:comments xmlns:w="{W}"><w:comment w:id="99" w:author="Poison"><w:p><w:r><w:t>Unreferenced poison</w:t></w:r></w:p></w:comment></w:comments>"#,
            ),
        ));
        parts.push((
            "word/commentsExtended.xml",
            format!(
                r#"<w15:commentsEx xmlns:w15="{W15}"><w15:commentEx w15:paraId="AAAA2222" w15:done="1"/></w15:commentsEx>"#,
            ),
        ));
        let borrowed: Vec<(&str, &str)> = parts
            .iter()
            .map(|(path, content)| (*path, content.as_str()))
            .collect();

        let doc = parse_parts(&borrowed);

        assert_eq!(
            doc.comments
                .iter()
                .map(|comment| comment.id.as_str())
                .collect::<Vec<_>>(),
            ["1", "2", "3"],
        );
        assert_eq!(doc.comments[0].resolved, Some(false));
        assert_eq!(doc.comments[1].parent_id.as_deref(), Some("1"));
        assert_eq!(doc.comments[2].resolved, Some(true));
    }

    #[test]
    fn strict_comment_relationship_type_is_allowlisted() {
        let mut parts = comment_parts(false);
        parts[1].1 = parts[1].1.replace(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
            "http://purl.oclc.org/ooxml/officeDocument/relationships/comments",
        );
        let borrowed: Vec<(&str, &str)> = parts
            .iter()
            .map(|(path, content)| (*path, content.as_str()))
            .collect();

        let doc = parse_parts(&borrowed);

        assert_eq!(doc.comments.len(), 3);
    }

    #[test]
    fn missing_comments_extended_part_leaves_flat_unresolved_comments() {
        let parts = comment_parts(false);
        let borrowed: Vec<(&str, &str)> = parts
            .iter()
            .map(|(path, content)| (*path, content.as_str()))
            .collect();
        let doc = parse_parts(&borrowed);
        assert_eq!(doc.comments.len(), 3);
        for comment in &doc.comments {
            assert_eq!(comment.parent_id, None);
            assert_eq!(comment.resolved, None);
        }
        // The additive fields are serde-skipped when absent, so the JSON shape
        // for extended-less documents matches the pre-threading serialization
        // apart from the new paragraphs projection.
        let json = serde_json::to_value(&doc.comments[0]).unwrap();
        assert!(json.get("parentId").is_none());
        assert!(json.get("resolved").is_none());
    }

    #[test]
    fn comment_metadata_ignores_foreign_elements_text_and_attributes() {
        let xml = format!(
            r#"<w:comments xmlns:w="{W}" xmlns:w14="{W14}"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:f="urn:foreign">
              <f:comment f:id="9"><f:p><f:t>foreign comment</f:t></f:p></f:comment>
              <w:comment f:id="8"><w:p><w:r><w:t>missing WML id</w:t></w:r></w:p></w:comment>
              <w:comment w:id="1" f:id="7" w:author="Alice" f:author="Mallory">
                <w:p w14:paraId="AAAA1111">
                  <w:r><w:t>kept</w:t></w:r>
                  <a:p><a:t>drawing text</a:t></a:p>
                  <f:p><f:t>foreign text</f:t></f:p>
                </w:p>
              </w:comment>
            </w:comments>"#
        );
        let comments = parse_comments_with_extended(&xml, &HashMap::new());
        assert_eq!(comments.len(), 1);
        assert_eq!(comments[0].id, "1");
        assert_eq!(comments[0].author.as_deref(), Some("Alice"));
        assert_eq!(comments[0].text, "kept");
        assert_eq!(comments[0].paragraphs, vec!["kept".to_string()]);
    }

    #[test]
    fn comments_extended_requires_the_w15_element_and_attributes() {
        let xml = format!(
            r#"<w15:commentsEx xmlns:w15="{W15}" xmlns:f="urn:foreign">
              <f:commentEx f:paraId="FOREIGN" f:done="1"/>
              <w15:commentEx f:paraId="MISSING" f:done="1"/>
              <w15:commentEx w15:paraId="A1B2C3D4" w15:done="0" f:done="1"
                 w15:paraIdParent="11223344" f:paraIdParent="WRONG"/>
            </w15:commentsEx>"#
        );
        let extended = parse_comments_extended(&xml);
        assert_eq!(extended.len(), 1);
        let real = extended.get("A1B2C3D4").expect("real w15 entry");
        assert!(!real.done);
        assert_eq!(real.parent_para_id.as_deref(), Some("11223344"));
    }
}
