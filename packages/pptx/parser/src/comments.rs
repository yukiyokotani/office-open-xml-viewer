//! Classic and modern comments and their authors.

use crate::limits::note_comment_authors_load;
use crate::package::{parse_preflighted_pptx_xml, read_zip_str, PptxZip};
use crate::rels::resolve_path;
use crate::types::*;
use ooxml_common::xml_node::attr;
use std::collections::HashMap;

pub(crate) const CLASSIC_COMMENT_AUTHOR_RELATIONSHIP_TYPES: &[&str] = &[
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/commentAuthors",
];
pub(crate) const MODERN_COMMENT_AUTHOR_RELATIONSHIP_TYPES: &[&str] =
    &["http://schemas.microsoft.com/office/2018/10/relationships/authors"];

const MODERN_POWERPOINT_NS: &str = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";

fn comment_text_body(node: roxmltree::Node<'_, '_>) -> String {
    let Some(body) = node
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "txBody")
    else {
        return String::new();
    };
    let mut paragraphs = Vec::new();
    for paragraph in body
        .children()
        .filter(|child| child.is_element() && child.tag_name().name() == "p")
    {
        let text = paragraph
            .descendants()
            .filter(|child| child.is_element() && child.tag_name().name() == "t")
            .filter_map(|child| child.text())
            .collect::<String>();
        paragraphs.push(text);
    }
    paragraphs.join("\n")
}

fn modern_comment_status(node: roxmltree::Node<'_, '_>) -> Option<String> {
    match node.attribute("status").unwrap_or("active") {
        status @ ("active" | "resolved" | "closed") => Some(status.to_string()),
        _ => None,
    }
}

fn modern_comment_anchor_element(
    list: roxmltree::Node<'_, '_>,
) -> (Option<String>, Option<String>) {
    // [MS-ODRAWXML] §2.29.3.20: the last drawing-element moniker in the
    // list identifies the target; earlier monikers describe its container
    // path (document/slide/group).
    list.descendants()
        .rfind(|node| {
            node.is_element()
                && matches!(
                    node.tag_name().name(),
                    "spMk" | "grpSpMk" | "graphicFrameMk" | "cxnSpMk" | "picMk" | "inkMk"
                )
        })
        .map(|node| {
            (
                node.attribute("id").map(String::from),
                node.attribute("creationId").map(String::from),
            )
        })
        .unwrap_or((None, None))
}

fn parse_modern_comment_anchors(comment: roxmltree::Node<'_, '_>) -> Vec<PptxCommentAnchor> {
    let mut anchors = Vec::new();
    for list in comment.children().filter(|node| node.is_element()) {
        match list.tag_name().name() {
            "sldMkLst" => anchors.push(PptxCommentAnchor::Slide),
            "deMkLst" => {
                let (element_id, creation_id) = modern_comment_anchor_element(list);
                anchors.push(PptxCommentAnchor::DrawingElement {
                    element_id,
                    creation_id,
                });
            }
            "txMkLst" => {
                let (element_id, _) = modern_comment_anchor_element(list);
                let range = list
                    .descendants()
                    .find(|node| node.is_element() && node.tag_name().name() == "txMk");
                anchors.push(PptxCommentAnchor::TextRange {
                    element_id,
                    start: range
                        .and_then(|node| node.attribute("cp"))
                        .and_then(|value| value.parse::<i32>().ok()),
                    length: range
                        .and_then(|node| node.attribute("len"))
                        .and_then(|value| value.parse::<i32>().ok()),
                });
            }
            "unknownAnchor" => anchors.push(PptxCommentAnchor::Unknown),
            _ => {}
        }
    }
    anchors
}

/// Resolve and parse the slide's classic or modern comments relationship.
/// Classic comments are ECMA-376 §19.4 `<p:cmLst>` parts. Modern comments use
/// the 2018 PowerPoint namespace and relationship defined by [MS-PPTX] §2.1.5.
pub(crate) fn load_pptx_comments(
    zip: &mut PptxZip,
    slide_part: &str,
    rels_xml: &str,
    legacy_authors: &mut Option<HashMap<String, String>>,
    legacy_authors_path: Option<&str>,
    modern_authors: &mut Option<HashMap<String, String>>,
    modern_authors_path: Option<&str>,
) -> Vec<PptxComment> {
    let (classic_target, modern_target) = comment_relationship_targets(rels_xml);
    let mut comments = Vec::new();
    // Fixed order makes classic/modern coexistence independent of relationship
    // XML order and HashMap iteration. Each relationship identifies its part;
    // no target-directory or filename convention is inferred.
    for target in [classic_target, modern_target].into_iter().flatten() {
        let path = resolve_path(slide_part, &target);
        let Ok(xml) = read_zip_str(zip, &path) else {
            continue;
        };
        comments.extend(parse_pptx_comments_part(
            zip,
            &xml,
            legacy_authors,
            legacy_authors_path,
            modern_authors,
            modern_authors_path,
        ));
    }
    comments
}

fn comment_relationship_targets(rels_xml: &str) -> (Option<String>, Option<String>) {
    const CLASSIC: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
    const STRICT_CLASSIC: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/comments";
    const MODERN: &str = "http://schemas.microsoft.com/office/2018/10/relationships/comments";
    let Ok(doc) = parse_preflighted_pptx_xml(rels_xml) else {
        return (None, None);
    };
    let mut classic = None;
    let mut modern = None;
    for rel in doc
        .root_element()
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == "Relationship")
    {
        if !matches!(attr(&rel, "TargetMode").as_deref(), None | Some("Internal")) {
            continue;
        }
        let Some(rel_type) = attr(&rel, "Type") else {
            continue;
        };
        let Some(target) = attr(&rel, "Target") else {
            continue;
        };
        match rel_type.as_str() {
            CLASSIC | STRICT_CLASSIC if classic.is_none() => classic = Some(target),
            MODERN if modern.is_none() => modern = Some(target),
            _ => {}
        }
    }
    (classic, modern)
}

fn parse_pptx_comments_part(
    zip: &mut PptxZip,
    xml: &str,
    legacy_authors: &mut Option<HashMap<String, String>>,
    legacy_authors_path: Option<&str>,
    modern_authors: &mut Option<HashMap<String, String>>,
    modern_authors_path: Option<&str>,
) -> Vec<PptxComment> {
    let Ok(doc) = parse_preflighted_pptx_xml(xml) else {
        return Vec::new();
    };

    let is_modern = doc.root_element().tag_name().namespace() == Some(MODERN_POWERPOINT_NS);

    if is_modern {
        if modern_authors.is_none() {
            note_comment_authors_load();
            let author_xml = modern_authors_path.and_then(|path| read_zip_str(zip, path).ok());
            *modern_authors = Some(parse_comment_authors(author_xml.as_deref()));
        }
        let empty_authors = HashMap::new();
        let authors = modern_authors.as_ref().unwrap_or(&empty_authors);
        return doc
            .root_element()
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "cm")
            .map(|cm| {
                let author_id = cm.attribute("authorId").map(String::from);
                let author = author_id.as_ref().and_then(|id| authors.get(id)).cloned();
                let position = cm
                    .children()
                    .find(|node| node.is_element() && node.tag_name().name() == "pos");
                let replies = cm
                    .children()
                    .find(|node| node.is_element() && node.tag_name().name() == "replyLst")
                    .into_iter()
                    .flat_map(|list| list.children())
                    .filter(|node| node.is_element() && node.tag_name().name() == "reply")
                    .map(|reply| {
                        let reply_author_id = reply.attribute("authorId").map(String::from);
                        PptxCommentReply {
                            id: reply.attribute("id").map(String::from),
                            author: reply_author_id
                                .as_ref()
                                .and_then(|id| authors.get(id))
                                .cloned(),
                            author_id: reply_author_id,
                            date: reply.attribute("created").map(String::from),
                            status: modern_comment_status(reply),
                            text: comment_text_body(reply),
                        }
                    })
                    .collect();
                PptxComment {
                    author_id: None,
                    modern_author_id: author_id,
                    id: cm.attribute("id").map(String::from),
                    index: None,
                    author,
                    date: cm.attribute("created").map(String::from),
                    x: position
                        .and_then(|node| node.attribute("x"))
                        .and_then(|value| value.parse::<i64>().ok()),
                    y: position
                        .and_then(|node| node.attribute("y"))
                        .and_then(|value| value.parse::<i64>().ok()),
                    anchors: parse_modern_comment_anchors(cm),
                    status: modern_comment_status(cm),
                    text: comment_text_body(cm),
                    replies,
                }
            })
            .collect();
    }

    // Preserve the legacy observation point: commentAuthors.xml is irrelevant
    // until a referenced comments part has itself been read and parsed. Cache
    // the owned id → name map after that point so later commented slides reuse
    // it without retaining a roxmltree Document.
    if legacy_authors.is_none() {
        note_comment_authors_load();
        let author_xml = legacy_authors_path.and_then(|path| read_zip_str(zip, path).ok());
        *legacy_authors = Some(parse_comment_authors(author_xml.as_deref()));
    }
    let empty_authors = HashMap::new();
    let authors = legacy_authors.as_ref().unwrap_or(&empty_authors);

    let mut out = Vec::new();
    for cm in doc
        .descendants()
        .filter(|n| n.is_element() && n.tag_name().name() == "cm")
    {
        let author_id = cm.attribute("authorId").unwrap_or("");
        let author = authors.get(author_id).cloned();
        let parsed_author_id = author_id.parse::<u32>().ok();
        let index = cm
            .attribute("idx")
            .and_then(|value| value.parse::<u32>().ok());
        let date = cm
            .attribute("dt")
            .map(String::from)
            .filter(|s| !s.is_empty());
        let position = cm
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "pos");
        let x = position
            .and_then(|node| node.attribute("x"))
            .and_then(|value| value.parse::<i64>().ok());
        let y = position
            .and_then(|node| node.attribute("y"))
            .and_then(|value| value.parse::<i64>().ok());
        let text = cm
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "text")
            .and_then(|n| n.text().map(String::from))
            .unwrap_or_default();
        out.push(PptxComment {
            author_id: parsed_author_id,
            modern_author_id: None,
            id: None,
            index,
            author,
            date,
            x,
            y,
            anchors: Vec::new(),
            status: None,
            text,
            replies: Vec::new(),
        });
    }
    out
}

fn parse_comment_authors(author_xml: Option<&str>) -> HashMap<String, String> {
    let mut authors: HashMap<String, String> = HashMap::new();
    if let Some(ax) = author_xml {
        if let Ok(adoc) = parse_preflighted_pptx_xml(ax) {
            for a in adoc
                .descendants()
                .filter(|n| n.is_element() && matches!(n.tag_name().name(), "cmAuthor" | "author"))
            {
                let id = a.attribute("id").unwrap_or("").to_string();
                let name = a.attribute("name").unwrap_or("").to_string();
                if !id.is_empty() && !name.is_empty() {
                    authors.insert(id, name);
                }
            }
        }
    }
    authors
}
