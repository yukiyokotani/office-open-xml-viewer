//! Legacy and threaded comments and the persons part.

use crate::package::XlsxZip;
use crate::rels::{find_internal_rel_target_by_type, resolve_zip_path};
use crate::types::*;
use ooxml_common::depth::parse_guarded;
use ooxml_common::retained_package::read_zip_string;
use ooxml_common::xstring::{decode_xstring, xstring, xstring_attr};
use std::collections::{HashMap, HashSet};

/// Parse xl/comments{N}.xml referenced from the sheet's rels and collect the
/// list of A1-style cell refs that have a `<comment>` associated. The
/// renderer draws a small red triangle in each cell's top-right corner to
/// indicate the presence of a comment (ECMA-376 §18.7.3 commentList).
/// Reads xl/commentsN.xml for the given sheet and returns each `<comment>` as
/// a structured `XlsxComment` (cell ref, resolved author name, plain text).
/// Callers can derive `comment_refs: Vec<String>` from `c.cell_ref`.
pub(crate) fn load_sheet_comments(
    archive: &mut XlsxZip,
    sheet_path: &str,
    workbook_rels_xml: &str,
) -> Vec<XlsxComment> {
    let Some((sheet_dir, sheet_file)) = sheet_path.rsplit_once('/') else {
        return Vec::new();
    };
    let sheet_rels_path = format!("xl/{}/_rels/{}.rels", sheet_dir, sheet_file);
    let Ok(rels_xml) = read_zip_string(archive, &sheet_rels_path) else {
        return Vec::new();
    };
    let Ok(rels_doc) = parse_guarded(&rels_xml) else {
        return Vec::new();
    };

    // A sheet may carry classic notes (`/comments`, ECMA-376 §18.7) and/or
    // Office-365 threaded comments (`/threadedComment`, MS extension). Excel
    // also writes legacy placeholders in `xl/commentsN.xml` for threaded roots.
    // Parse both parts, then apply the explicit MS-XLSX §2.3.7.3 reconciliation
    // identity so unrelated classic notes remain visible.
    let mut classic_target: Option<String> = None;
    let mut threaded_target: Option<String> = None;
    for rel in rels_doc
        .root_element()
        .children()
        .filter(|n| n.is_element())
    {
        let rel_type = rel.attribute("Type").unwrap_or("");
        let Some(t) = rel.attribute("Target") else {
            continue;
        };
        if rel_type.ends_with("/comments") {
            classic_target.get_or_insert_with(|| t.to_string());
        } else if rel_type.ends_with("/threadedComment") {
            threaded_target.get_or_insert_with(|| t.to_string());
        }
    }

    let threaded_comments = if let Some(target) = threaded_target {
        let tc_path = resolve_zip_path(&format!("xl/{sheet_path}"), &target);
        let comments = if let Ok(tc_xml) = read_zip_string(archive, &tc_path) {
            let persons = load_persons(archive, workbook_rels_xml);
            parse_threaded_comments_xml(&tc_xml, &persons)
        } else {
            Vec::new()
        };
        Some(comments)
    } else {
        None
    };

    let mut classic_comments = Vec::new();
    if let Some(target) = classic_target {
        let comments_path = resolve_zip_path(&format!("xl/{sheet_path}"), &target);
        if let Ok(comments_xml) = read_zip_string(archive, &comments_path) {
            classic_comments = parse_comments_xml(&comments_xml);
        }
    }

    merge_sheet_comments(threaded_comments, classic_comments)
}

/// Reconcile modern threads with the legacy placeholders required by MS-XLSX
/// §2.3.7.3/.3.1, while retaining unrelated ECMA-376 §18.7 notes. A recognized
/// placeholder is metadata for a thread, not a second user-visible note. `None`
/// means the worksheet has no threaded-comment relationship; `Some(empty)`
/// preserves the fact that a declared part yielded no valid thread records.
fn merge_sheet_comments(
    threaded_part: Option<Vec<XlsxComment>>,
    classic: Vec<XlsxComment>,
) -> Vec<XlsxComment> {
    let Some(threaded) = threaded_part else {
        return classic;
    };

    fn guid_key(value: &str) -> Option<String> {
        let value = value.trim().trim_start_matches('{').trim_end_matches('}');
        if value.len() != 36
            || !value.bytes().enumerate().all(|(index, byte)| {
                if matches!(index, 8 | 13 | 18 | 23) {
                    byte == b'-'
                } else {
                    byte.is_ascii_hexdigit()
                }
            })
        {
            return None;
        }
        Some(value.to_ascii_lowercase())
    }

    fn placeholder_key(comment: &XlsxComment) -> Option<String> {
        let uid = guid_key(comment.id.as_deref()?)?;
        let author = comment.author.as_deref()?;
        let marker = author.find("tc=")?;
        let candidate: String = author[marker + 3..]
            .chars()
            .take_while(|character| {
                character.is_ascii_hexdigit() || matches!(character, '-' | '{' | '}')
            })
            .collect();
        (guid_key(&candidate).as_deref() == Some(uid.as_str())).then_some(uid)
    }

    let thread_ids: HashSet<String> = threaded
        .iter()
        .filter_map(|comment| comment.id.as_deref().and_then(guid_key))
        .collect();
    let mut placeholders: HashMap<String, Vec<XlsxComment>> = HashMap::new();
    let mut notes = Vec::new();
    for comment in classic {
        let Some(key) = placeholder_key(&comment) else {
            notes.push(comment);
            continue;
        };
        // MS-XLSX §2.3.7.3.1 removes an orphan placeholder instead of showing
        // it as a note. A matching placeholder supplies the displayed ref.
        if thread_ids.contains(&key) {
            placeholders.entry(key).or_default().push(comment);
        }
    }

    let mut merged = Vec::with_capacity(threaded.len() + notes.len());
    for comment in threaded {
        let key = comment.id.as_deref().and_then(guid_key);
        let matching = key.as_ref().and_then(|id| placeholders.remove(id));
        match matching {
            Some(occurrences) => {
                // Reconciliation may copy one logical thread to multiple
                // placeholder locations. Preserve the source id while giving
                // each read-only occurrence its authored cell reference.
                for placeholder in occurrences {
                    let mut occurrence = comment.clone();
                    occurrence.cell_ref = placeholder.cell_ref;
                    merged.push(occurrence);
                }
            }
            None => merged.push(comment),
        }
    }
    merged.extend(notes);
    merged
}

/// Load the `personId` → display-name map from the Persons part targeted by the
/// workbook's implicit relationship ([MS-XLSX] §2.1.18, relationship Type
/// `http://schemas.microsoft.com/office/2017/10/relationships/person`). The
/// package part name is relationship-owned; `xl/persons/` is only a convention
/// and unreferenced entries there must not be observed. `<person displayName id/>`.
/// Returns an empty map when no internal Persons relationship or readable part exists.
fn load_persons(archive: &mut XlsxZip, workbook_rels_xml: &str) -> HashMap<String, String> {
    const PERSON_RELATIONSHIP_TYPE: &str =
        "http://schemas.microsoft.com/office/2017/10/relationships/person";
    let mut out: HashMap<String, String> = HashMap::new();
    let Some(target) =
        find_internal_rel_target_by_type(workbook_rels_xml, PERSON_RELATIONSHIP_TYPE)
    else {
        return out;
    };
    let path = resolve_zip_path("xl/workbook.xml", &target);
    let Ok(xml) = read_zip_string(archive, &path) else {
        return out;
    };
    let Ok(doc) = parse_guarded(&xml) else {
        return out;
    };
    for p in doc
        .descendants()
        .filter(|n| n.is_element() && n.tag_name().name() == "person")
    {
        if let (Some(id), Some(name)) = (p.attribute("id"), xstring_attr(p, "displayName")) {
            out.insert(id.to_string(), name);
        }
    }
    out
}

/// Parse MS-XLSX CT_ThreadedComment records without flattening their reply
/// identities. Parentage follows `@parentId` only; malformed orphan/cyclic
/// records are not guessed into a thread.
fn parse_threaded_comments_xml(
    tc_xml: &str,
    persons: &HashMap<String, String>,
) -> Vec<XlsxComment> {
    let Ok(doc) = parse_guarded(tc_xml) else {
        return Vec::new();
    };
    struct RawThreadedComment {
        cell_ref: Option<String>,
        id: String,
        parent_id: Option<String>,
        person_id: String,
        author: Option<String>,
        date: Option<String>,
        text: String,
        resolved: Option<bool>,
    }

    fn xml_bool(value: Option<&str>) -> Option<bool> {
        match value?.trim().to_ascii_lowercase().as_str() {
            "1" | "true" => Some(true),
            "0" | "false" => Some(false),
            _ => None,
        }
    }

    let mut records: Vec<RawThreadedComment> = Vec::new();
    for node in doc
        .descendants()
        .filter(|n| n.is_element() && n.tag_name().name() == "threadedComment")
    {
        let Some(id) = node.attribute("id") else {
            continue;
        };
        let Some(person_id) = node.attribute("personId") else {
            continue;
        };
        let author = persons.get(person_id).cloned().filter(|s| !s.is_empty());
        let text = node
            .children()
            .find(|c| c.is_element() && c.tag_name().name() == "text")
            .and_then(|t| t.text())
            .map(xstring)
            .unwrap_or_default();
        records.push(RawThreadedComment {
            cell_ref: node.attribute("ref").map(str::to_owned),
            id: id.to_string(),
            parent_id: node.attribute("parentId").map(str::to_owned),
            person_id: person_id.to_string(),
            author,
            date: node.attribute("dT").map(str::to_owned),
            text,
            resolved: xml_bool(node.attribute("done")),
        });
    }

    // `@id` is the only authored identity. A duplicate is ambiguous, so do not
    // attach replies to whichever duplicate happened to be visited last.
    let mut by_id: HashMap<&str, usize> = HashMap::new();
    let mut duplicate_ids: HashSet<&str> = HashSet::new();
    for (index, record) in records.iter().enumerate() {
        if by_id.insert(record.id.as_str(), index).is_some() {
            duplicate_ids.insert(record.id.as_str());
        }
    }
    for id in &duplicate_ids {
        by_id.remove(id);
    }

    #[derive(Clone, Copy)]
    enum RootResolution {
        Unknown,
        Resolving,
        Resolved(Option<usize>),
    }

    fn resolve_root(
        start: usize,
        records: &[RawThreadedComment],
        by_id: &HashMap<&str, usize>,
        states: &mut [RootResolution],
    ) -> Option<usize> {
        let mut current = start;
        let mut path = Vec::new();
        let root = loop {
            match states[current] {
                RootResolution::Resolved(root) => break root,
                RootResolution::Resolving => break None,
                RootResolution::Unknown => {}
            }
            states[current] = RootResolution::Resolving;
            path.push(current);
            let Some(parent_id) = records[current].parent_id.as_deref() else {
                break Some(current);
            };
            let Some(parent) = by_id.get(parent_id).copied() else {
                break None;
            };
            current = parent;
        };
        for index in path {
            states[index] = RootResolution::Resolved(root);
        }
        root
    }

    let mut states = vec![RootResolution::Unknown; records.len()];
    let mut replies_by_root: HashMap<usize, Vec<XlsxCommentReply>> = HashMap::new();
    for (index, reply) in records.iter().enumerate() {
        if reply.parent_id.is_none() || duplicate_ids.contains(reply.id.as_str()) {
            continue;
        }
        let Some(root_index) = resolve_root(index, &records, &by_id, &mut states) else {
            continue;
        };
        let Some(parent_id) = reply.parent_id.clone() else {
            continue;
        };
        replies_by_root
            .entry(root_index)
            .or_default()
            .push(XlsxCommentReply {
                id: reply.id.clone(),
                parent_id,
                person_id: reply.person_id.clone(),
                author: reply.author.clone(),
                date: reply.date.clone(),
                text: reply.text.clone(),
                resolved: reply.resolved,
            });
    }

    records
        .iter()
        .enumerate()
        .filter(|(_, record)| {
            record.parent_id.is_none()
                && record.cell_ref.is_some()
                && !duplicate_ids.contains(record.id.as_str())
        })
        .map(|(root_index, root)| XlsxComment {
            root_text: Some(root.text.clone()),
            kind: XlsxCommentKind::Thread,
            cell_ref: root.cell_ref.clone().unwrap_or_default(),
            id: Some(root.id.clone()),
            person_id: Some(root.person_id.clone()),
            author: root.author.clone(),
            date: root.date.clone(),
            text: std::iter::once(root.text.as_str())
                .chain(
                    replies_by_root
                        .get(&root_index)
                        .into_iter()
                        .flatten()
                        .map(|reply| reply.text.as_str()),
                )
                .collect::<Vec<_>>()
                .join("\n"),
            resolved: root.resolved,
            replies: replies_by_root.remove(&root_index).unwrap_or_default(),
        })
        .collect()
}

/// Parse a `xl/commentsN.xml` document (ECMA-376 §18.7) into structured
/// `XlsxComment`s. Resolves `@authorId` against the `<authors>` block and joins
/// every `<text>/<r>/<t>` run into plain text (rich-text formatting dropped).
/// Returns an empty vec on malformed XML. Split out from `load_sheet_comments`
/// so the parse path is unit-testable without a ZIP archive.
fn parse_comments_xml(comments_xml: &str) -> Vec<XlsxComment> {
    let Ok(comments_doc) = parse_guarded(comments_xml) else {
        return Vec::new();
    };

    // Resolve <authors><author>…</author></authors> — `authorId` indexes here.
    let authors: Vec<String> = comments_doc
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "authors")
        .map(|n| {
            n.children()
                .filter(|c| c.is_element() && c.tag_name().name() == "author")
                .map(|c| xstring(c.text().unwrap_or("")))
                .collect()
        })
        .unwrap_or_default();

    let mut comments: Vec<XlsxComment> = Vec::new();
    for node in comments_doc.descendants() {
        if node.tag_name().name() != "comment" || !node.is_element() {
            continue;
        }
        let Some(cell_ref) = node.attribute("ref") else {
            continue;
        };
        let author = node
            .attribute("authorId")
            .and_then(|s| s.parse::<usize>().ok())
            .and_then(|i| authors.get(i).cloned())
            .filter(|s| !s.is_empty());
        let mut text = String::new();
        if let Some(t_node) = node
            .children()
            .find(|c| c.is_element() && c.tag_name().name() == "text")
        {
            for r in t_node.descendants() {
                if r.is_element() && r.tag_name().name() == "t" {
                    if let Some(s) = r.text() {
                        text.push_str(&decode_xstring(s));
                    }
                }
            }
        }
        comments.push(XlsxComment {
            root_text: None,
            kind: XlsxCommentKind::Note,
            cell_ref: cell_ref.to_string(),
            id: node
                .attributes()
                .find(|attribute| attribute.name() == "uid")
                .map(|attribute| attribute.value().to_string()),
            person_id: None,
            author,
            date: None,
            text,
            resolved: None,
            replies: Vec::new(),
        });
    }
    comments
}

#[cfg(test)]
mod comment_tests {
    use super::{parse_comments_xml, XlsxCommentKind};

    const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// ECMA-376 §18.7 — each `<comment>` yields its cell ref, the author
    /// resolved from `@authorId`, and the joined `<t>` text.
    #[test]
    fn resolves_ref_author_and_text() {
        let xml = format!(
            r#"<comments xmlns="{NS}"><authors><author>Reviewer</author><author>Ops Team</author></authors><commentList><comment ref="B1" authorId="0"><text><t>Set the order status.</t></text></comment><comment ref="C3" authorId="1"><text><t>Verify qty.</t></text></comment></commentList></comments>"#
        );
        let cs = parse_comments_xml(&xml);
        assert_eq!(cs.len(), 2);
        assert!(matches!(cs[0].kind, XlsxCommentKind::Note));
        assert_eq!(cs[0].cell_ref, "B1");
        assert_eq!(cs[0].author.as_deref(), Some("Reviewer"));
        assert_eq!(cs[0].text, "Set the order status.");
        assert_eq!(cs[1].cell_ref, "C3");
        assert_eq!(cs[1].author.as_deref(), Some("Ops Team"));
    }

    /// Multiple `<r><t>` runs in one comment are concatenated into plain text.
    #[test]
    fn joins_multiple_runs() {
        let xml = format!(
            r#"<comments xmlns="{NS}"><authors><author>A</author></authors><commentList><comment ref="A1" authorId="0"><text><r><t>Hello </t></r><r><t>world</t></r></text></comment></commentList></comments>"#
        );
        let cs = parse_comments_xml(&xml);
        assert_eq!(cs[0].text, "Hello world");
    }

    /// An out-of-range or absent `@authorId` leaves the author as None.
    #[test]
    fn missing_author_is_none() {
        let xml = format!(
            r#"<comments xmlns="{NS}"><authors><author>A</author></authors><commentList><comment ref="A1" authorId="9"><text><t>orphan</t></text></comment></commentList></comments>"#
        );
        let cs = parse_comments_xml(&xml);
        assert_eq!(cs.len(), 1);
        assert_eq!(cs[0].author, None, "authorId out of range → None");
        assert_eq!(cs[0].text, "orphan");
    }

    /// Malformed XML returns an empty vec instead of panicking.
    #[test]
    fn malformed_xml_yields_empty() {
        assert!(parse_comments_xml("<comments><not closed").is_empty());
    }
}

#[cfg(test)]
mod threaded_comment_tests;
