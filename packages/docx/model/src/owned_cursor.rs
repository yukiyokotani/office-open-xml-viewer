//! Owned document cursor for DOCX model sources (feature `owned-source-cursor`).
//!
//! Model sources that build a complete DOCX [`Document`] up front (rather than
//! streaming it from an OOXML package) share this implementation of the DOCX
//! archive's document-cursor wire contract. The OOXML parser does not enable it.

use crate::origins::{hash_origins, FinalViewPlaces, OriginIndex};
use crate::{BodyElement, Document, StreamedDocumentUnit};
use std::collections::HashMap;
use std::hash::{DefaultHasher, Hasher};

use ooxml_common::{
    json_measurement::{serialize_json, serialize_json_with_limit},
    pull::insufficient_credit_error,
    resource::{
        HardResourceLimitKind, HARD_MAX_DOCX_BODY_CHUNK_JSON_BYTES,
        HARD_MAX_DOCX_BOOTSTRAP_JSON_BYTES, HARD_MAX_DOCX_RETAINED_MODEL_JSON_BYTES,
    },
};

/// One image (or other binary) resource a document's runs reference by key.
pub struct OwnedDocumentResource {
    pub key: String,
    pub mime_type: String,
    pub bytes: Vec<u8>,
}

struct Active {
    operation_id: u32,
    generation: u32,
    next_sequence: u32,
    accepted_json_bytes: u64,
    body: std::vec::IntoIter<BodyElement>,
    metadata: Option<Document>,
    final_view: Option<FinalView>,
    /// The document's own terminal unit, serialized, while the final view is
    /// sent before it.
    terminal: Option<Vec<u8>>,
}

/// The view without markup where tracked deletions give it blocks of its own.
struct FinalView {
    blocks: std::vec::IntoIter<FinalBlocks>,
    /// Without its body, and what stands elsewhere in the markup view; taken
    /// when they are sent.
    terminal: Option<(Document, FinalViewPlaces)>,
}

enum FinalBlocks {
    Own(BodyElement),
    /// `count` blocks of the document's body from `start` on.
    Unchanged {
        start: usize,
        count: usize,
    },
}

impl FinalView {
    /// Pairs the blocks of `document` with equal ones of `markup` that were
    /// authored at the same place, so that a block both views show is sent and
    /// retained once.
    fn new(mut document: Document, markup_document: &Document) -> Self {
        let markup = &markup_document.body;
        let mut origins = OriginIndex::default();
        origins.read_body(markup, 0);
        origins.read_document(markup_document);
        let mut places = FinalViewPlaces::default();
        let mut known: HashMap<(u64, u64), Vec<usize>> = HashMap::new();
        for (index, block) in markup.iter().enumerate() {
            if let Some(digest) = digest(block) {
                known.entry(digest).or_default().push(index);
            }
        }
        let mut blocks = Vec::new();
        // Of several equal breaks, which have no place of their own, the one
        // that continues the run, or the nearest one after it, keeps the runs
        // long.
        let mut next = 0;
        let body = std::mem::take(&mut document.body);
        for (at, block) in body.into_iter().enumerate() {
            let equal = digest(&block).and_then(|digest| known.get(&digest));
            let index = equal.and_then(|equal| {
                let after = equal.partition_point(|index| *index < next);
                equal.get(after).or(equal.last()).copied()
            });
            let Some(index) = index else {
                origins.locate_body(std::slice::from_ref(&block), at, &mut places);
                blocks.push(FinalBlocks::Own(block));
                continue;
            };
            match blocks.last_mut() {
                Some(FinalBlocks::Unchanged { start, count }) if *start + *count == index => {
                    *count += 1;
                }
                _ => blocks.push(FinalBlocks::Unchanged {
                    start: index,
                    count: 1,
                }),
            }
            next = index + 1;
        }
        // Revisions and diagnostics describe the source; the document itself
        // reports them.
        document.revisions = Vec::new();
        document.diagnostics = Vec::new();
        origins.locate_document(&document, &mut places);
        Self {
            blocks: blocks.into_iter(),
            terminal: Some((document, places)),
        }
    }

    fn next_unit(&mut self) -> Option<StreamedDocumentUnit> {
        Some(match self.blocks.next() {
            Some(FinalBlocks::Own(block)) => {
                StreamedDocumentUnit::FinalViewBody { body: vec![block] }
            }
            Some(FinalBlocks::Unchanged { start, count }) => {
                StreamedDocumentUnit::FinalViewUnchanged { start, count }
            }
            None => {
                let (document, places) = self.terminal.take()?;
                StreamedDocumentUnit::FinalViewComplete {
                    document: Box::new(document),
                    places,
                }
            }
        })
    }
}

/// Length and hash of a block's JSON, which is all a receiver sees of it, and
/// of its place. The block is serialized to a buffer, through the crate's one
/// serializer: a
/// writer of its own would compile the serialization of the whole model again
/// (`ooxml_common::json_measurement`).
fn digest(block: &BodyElement) -> Option<(u64, u64)> {
    let bytes = serialize_json(block).ok()?;
    let mut hash = DefaultHasher::new();
    hash.write(&bytes);
    hash_origins(block, &mut hash);
    Some((bytes.len() as u64, hash.finish()))
}

struct Prepared {
    operation_id: u32,
    generation: u32,
    sequence: u32,
    bytes: Option<Vec<u8>>,
    byte_length: usize,
    done: bool,
    accepted_json_bytes_after: u64,
}

/// Owning pull/acknowledge cursor over one complete, already admitted DOCX
/// `Document` and its image resources: the DOCX model-source archive's
/// document-cursor contract (`open_document_cursor`, `pull_document_chunk`,
/// `document_chunk_done`, `acknowledge_document_chunk`,
/// `cancel_document_cursor`, `close_document_session`, `assert_healthy`,
/// `extract_image`, `image_mime_type`). Each body element is one unit, the
/// bodyless document the terminal unit, serialized once under the shared DOCX
/// JSON hard limits; credit retries reuse the prepared buffer until delivery.
/// A serialization or ceiling failure is fatal for the cursor. Resources
/// outlive the document cursor so lazy image reads keep working after close.
pub struct OwnedDocumentCursor {
    pending: Option<Document>,
    pending_final_view: Option<Document>,
    active: Option<Active>,
    prepared: Option<Prepared>,
    resources: Option<Vec<OwnedDocumentResource>>,
    opened: bool,
    limits: JsonLimits,
    failure: Option<String>,
}

#[derive(Clone, Copy)]
struct JsonLimits {
    body: u64,
    bootstrap: u64,
    retained: u64,
}

impl OwnedDocumentCursor {
    pub fn new(
        document: Document,
        mut resources: Vec<OwnedDocumentResource>,
    ) -> Result<Self, String> {
        resources.sort_unstable_by(|a, b| a.key.cmp(&b.key));
        if resources.windows(2).any(|pair| pair[0].key == pair[1].key) {
            return Err("duplicate document source resource key".into());
        }
        Ok(Self {
            pending: Some(document),
            pending_final_view: None,
            active: None,
            prepared: None,
            resources: Some(resources),
            opened: false,
            limits: JsonLimits {
                body: HARD_MAX_DOCX_BODY_CHUNK_JSON_BYTES,
                bootstrap: HARD_MAX_DOCX_BOOTSTRAP_JSON_BYTES,
                retained: HARD_MAX_DOCX_RETAINED_MODEL_JSON_BYTES,
            },
            failure: None,
        })
    }

    /// The view of the document without markup, where a tracked deletion
    /// removes a paragraph mark, a row or a break and so gives that view other
    /// blocks. It is sent between the document's body and its terminal unit.
    ///
    /// Library policy, as for the OOXML parser's own cursor: the final view
    /// never keeps a document from opening. Where it does not fit the limits
    /// beside the document, its terminal unit is not sent, and the receiver
    /// shows the document's blocks in both views.
    pub fn set_final_view(&mut self, document: Option<Document>) {
        self.pending_final_view = document;
    }

    pub fn open_document_cursor(
        &mut self,
        operation_id: u32,
        generation: u32,
    ) -> Result<(), String> {
        self.healthy()?;
        if operation_id == 0 || generation == 0 {
            return Err("operation id and generation must be positive".into());
        }
        if self.opened {
            return Err("document cursor cannot be reopened".into());
        }
        let mut document = self.pending.take().ok_or("document model is unavailable")?;
        let final_view = self
            .pending_final_view
            .take()
            .map(|view| FinalView::new(view, &document));
        let body = std::mem::take(&mut document.body);
        self.active = Some(Active {
            operation_id,
            generation,
            next_sequence: 0,
            accepted_json_bytes: 0,
            body: body.into_iter(),
            metadata: Some(document),
            final_view,
            terminal: None,
        });
        self.opened = true;
        Ok(())
    }

    pub fn pull_document_chunk(
        &mut self,
        sequence: u32,
        operation_id: u32,
        generation: u32,
        byte_credit: usize,
    ) -> Result<Vec<u8>, String> {
        self.healthy()?;
        if operation_id == 0 || generation == 0 || byte_credit == 0 {
            return Err("operation id, generation, and byte credit must be positive".into());
        }
        if self.prepared.is_none() {
            let identity = self
                .active
                .as_ref()
                .map(|active| (active.next_sequence, active.operation_id, active.generation))
                .ok_or("document cursor is not active")?;
            if identity != (sequence, operation_id, generation) {
                return Err("document cursor identity or sequence is stale".into());
            }
            match self.prepare(sequence, operation_id, generation) {
                Ok(prepared) => self.prepared = Some(prepared),
                Err(error) => {
                    self.active.take();
                    self.failure = Some(error.clone());
                    return Err(error);
                }
            }
        }
        let prepared = self.prepared.as_mut().expect("prepared above");
        if (
            prepared.sequence,
            prepared.operation_id,
            prepared.generation,
        ) != (sequence, operation_id, generation)
        {
            return Err("another document unit is awaiting acknowledgement".into());
        }
        if prepared.bytes.is_none() {
            return Err("document unit must be acknowledged before another pull".into());
        }
        if prepared.byte_length > byte_credit {
            return Err(insufficient_credit_error(prepared.byte_length, byte_credit));
        }
        Ok(prepared.bytes.take().expect("prepared bytes checked"))
    }

    pub fn document_chunk_done(&self) -> Result<bool, String> {
        self.prepared
            .as_ref()
            .map(|p| p.done)
            .ok_or_else(|| "no document unit is awaiting acknowledgement".into())
    }

    pub fn acknowledge_document_chunk(
        &mut self,
        sequence: u32,
        operation_id: u32,
        generation: u32,
    ) -> Result<(), String> {
        self.healthy()?;
        let p = self
            .prepared
            .as_ref()
            .ok_or("no document unit is awaiting acknowledgement")?;
        if (p.sequence, p.operation_id, p.generation) != (sequence, operation_id, generation) {
            return Err("document acknowledgement identity is stale or invalid".into());
        }
        if p.bytes.is_some() {
            return Err("document unit cannot be acknowledged before delivery".into());
        }
        let done = p.done;
        let accepted = p.accepted_json_bytes_after;
        self.prepared.take();
        if done {
            self.active.take();
        } else if let Some(active) = self.active.as_mut() {
            active.next_sequence = active
                .next_sequence
                .checked_add(1)
                .ok_or("document sequence overflow")?;
            active.accepted_json_bytes = accepted;
        }
        Ok(())
    }

    pub fn cancel_document_cursor(&mut self) -> Result<(), String> {
        self.healthy()?;
        self.prepared.take();
        self.active.take();
        self.pending.take();
        self.pending_final_view.take();
        self.opened = true;
        Ok(())
    }

    pub fn close_document_session(&mut self) {
        // Matches DocxArchive: close the destructive document operation while
        // retaining admitted media for the viewer's later lazy image reads.
        self.prepared.take();
        self.active.take();
        self.pending.take();
        self.pending_final_view.take();
        self.opened = true;
    }

    pub fn assert_healthy(&self) -> Result<(), String> {
        self.healthy()
    }

    pub fn extract_image(&self, key: &str) -> Result<Vec<u8>, String> {
        let source = &self.resource(key)?.bytes;
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(source.len())
            .map_err(|_| "document source resource allocation failed".to_string())?;
        bytes.extend_from_slice(source);
        Ok(bytes)
    }

    pub fn resource_mime_type(&self, key: &str) -> Result<&str, String> {
        Ok(self.resource(key)?.mime_type.as_str())
    }

    fn resource(&self, key: &str) -> Result<&OwnedDocumentResource, String> {
        self.healthy()?;
        let resources = self
            .resources
            .as_ref()
            .ok_or("document source cursor is closed")?;
        resources
            .binary_search_by(|r| r.key.as_str().cmp(key))
            .ok()
            .map(|index| &resources[index])
            .ok_or_else(|| "unknown document source resource key".into())
    }

    fn healthy(&self) -> Result<(), String> {
        self.failure.clone().map_or(Ok(()), Err)
    }

    fn prepare(
        &mut self,
        sequence: u32,
        operation_id: u32,
        generation: u32,
    ) -> Result<Prepared, String> {
        let active = self
            .active
            .as_mut()
            .expect("active identity checked by caller");
        let (bytes, done) = if let Some(element) = active.body.next() {
            let unit = StreamedDocumentUnit::Body {
                body: vec![element],
            };
            (serialize(&unit, self.limits, active, 0)?, false)
        } else {
            let terminal = match active.terminal.take() {
                Some(terminal) => terminal,
                None => {
                    let unit = StreamedDocumentUnit::Complete {
                        document: Box::new(
                            active
                                .metadata
                                .take()
                                .ok_or("document terminal is unavailable")?,
                        ),
                    };
                    serialize(&unit, self.limits, active, 0)?
                }
            };
            let reserved = terminal.len() as u64;
            let unit = active.final_view.as_mut().and_then(FinalView::next_unit);
            let unit = unit.and_then(|unit| serialize(&unit, self.limits, active, reserved).ok());
            if let Some(bytes) = unit {
                active.terminal = Some(terminal);
                (bytes, false)
            } else {
                active.final_view = None;
                (terminal, true)
            }
        };
        let accepted = active
            .accepted_json_bytes
            .checked_add(bytes.len() as u64)
            .ok_or("document retained model JSON size overflow")?;
        Ok(Prepared {
            operation_id,
            generation,
            sequence,
            byte_length: bytes.len(),
            bytes: Some(bytes),
            done,
            accepted_json_bytes_after: accepted,
        })
    }
}

/// Resource policy shared with ordinary OOXML and the other sources: cap the
/// unit and remaining retained bytes while serializing once. Credit retries
/// keep this one prepared buffer until delivery/ack. `reserved`: the bytes of
/// a unit already serialized but not accepted yet.
fn serialize(
    unit: &StreamedDocumentUnit,
    limits: JsonLimits,
    active: &Active,
    reserved: u64,
) -> Result<Vec<u8>, String> {
    let is_document = matches!(
        unit,
        StreamedDocumentUnit::Complete { .. } | StreamedDocumentUnit::FinalViewComplete { .. }
    );
    let (unit_limit, unit_kind) = if is_document {
        (
            limits.bootstrap,
            HardResourceLimitKind::DocxBootstrapJsonBytes,
        )
    } else {
        (limits.body, HardResourceLimitKind::DocxBodyChunkJsonBytes)
    };
    let remaining = limits
        .retained
        .checked_sub(active.accepted_json_bytes)
        .and_then(|remaining| remaining.checked_sub(reserved))
        .ok_or("document retained model JSON size overflow")?;
    let (kind, prefix) = if remaining < unit_limit {
        (
            HardResourceLimitKind::DocxRetainedModelJsonBytes,
            "document retained model JSON exceeds its hard ceiling",
        )
    } else {
        (unit_kind, "document cursor JSON exceeds its hard ceiling")
    };
    serialize_json_with_limit(unit, None, kind, None, unit_limit.min(remaining), prefix)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{HeaderFooter, HeadersFooters};

    fn cursor(body: Vec<BodyElement>) -> OwnedDocumentCursor {
        let (document, resources) = parts(body);
        OwnedDocumentCursor::new(document, resources).unwrap()
    }

    #[allow(clippy::field_reassign_with_default)]
    fn parts(body: Vec<BodyElement>) -> (Document, Vec<OwnedDocumentResource>) {
        let mut document = Document::default();
        document.body = body;
        document.headers = HeadersFooters {
            default: Some(HeaderFooter {
                body: vec![BodyElement::Paragraph(Box::default())],
            }),
            ..HeadersFooters::default()
        };
        (
            document,
            vec![OwnedDocumentResource {
                key: "image/7".into(),
                mime_type: "image/png".into(),
                bytes: vec![1, 2, 3],
            }],
        )
    }

    fn pull(cursor: &mut OwnedDocumentCursor, sequence: u32, credit: usize) -> Vec<u8> {
        cursor.pull_document_chunk(sequence, 7, 9, credit).unwrap()
    }

    #[test]
    fn streams_one_owned_body_element_then_bodyless_metadata() {
        let mut cursor = cursor(vec![
            BodyElement::Table(Box::default()),
            BodyElement::Paragraph(Box::default()),
        ]);
        cursor.open_document_cursor(7, 9).unwrap();
        for sequence in 0..2 {
            let value: serde_json::Value =
                serde_json::from_slice(&pull(&mut cursor, sequence, usize::MAX)).unwrap();
            assert_eq!(value["kind"], "body");
            assert_eq!(value["body"].as_array().unwrap().len(), 1);
            cursor.acknowledge_document_chunk(sequence, 7, 9).unwrap();
        }
        let value: serde_json::Value =
            serde_json::from_slice(&pull(&mut cursor, 2, usize::MAX)).unwrap();
        assert_eq!(value["kind"], "complete");
        assert_eq!(value["document"]["body"], serde_json::json!([]));
        assert!(value["document"]["headers"]["default"].is_object());
        assert!(cursor.document_chunk_done().unwrap());
        cursor.acknowledge_document_chunk(2, 7, 9).unwrap();
    }

    #[test]
    fn validates_identity_credit_delivery_and_destructive_lifecycle() {
        let mut cursor = cursor(vec![BodyElement::Paragraph(Box::default())]);
        assert!(cursor.open_document_cursor(0, 1).is_err());
        cursor.open_document_cursor(7, 9).unwrap();
        assert!(cursor.pull_document_chunk(1, 7, 9, 1).is_err());
        let error = cursor.pull_document_chunk(0, 7, 9, 1).unwrap_err();
        assert!(error.starts_with("OOXML_INSUFFICIENT_CREDIT:"));
        assert!(cursor.acknowledge_document_chunk(0, 7, 9).is_err());
        let envelope: serde_json::Value =
            serde_json::from_str(error.split_once(':').unwrap().1).unwrap();
        let exact = envelope["requiredBytes"].as_u64().unwrap() as usize;
        let bytes = pull(&mut cursor, 0, exact);
        assert_eq!(bytes.len(), exact);
        assert!(cursor.pull_document_chunk(0, 7, 9, exact).is_err());
        assert!(cursor.acknowledge_document_chunk(0, 7, 8).is_err());
        cursor.acknowledge_document_chunk(0, 7, 9).unwrap();
        cursor.cancel_document_cursor().unwrap();
        assert!(cursor.open_document_cursor(8, 10).is_err());
    }

    #[test]
    fn empty_document_and_retained_json_ceiling_are_enforced() {
        let mut empty = cursor(vec![]);
        empty.open_document_cursor(7, 9).unwrap();
        let value: serde_json::Value =
            serde_json::from_slice(&pull(&mut empty, 0, usize::MAX)).unwrap();
        assert_eq!(value["kind"], "complete");

        let mut limited = cursor(vec![BodyElement::Paragraph(Box::default())]);
        limited.limits.retained = 1;
        limited.open_document_cursor(7, 9).unwrap();
        assert!(limited
            .pull_document_chunk(0, 7, 9, usize::MAX)
            .unwrap_err()
            .contains("retained model JSON"));
        let fatal = limited.assert_healthy().unwrap_err();
        assert_eq!(
            limited
                .pull_document_chunk(0, 7, 9, usize::MAX)
                .unwrap_err(),
            fatal
        );
    }

    #[test]
    fn retained_json_credit_includes_acknowledged_body_and_terminal_metadata() {
        let mut reference = cursor(vec![BodyElement::Paragraph(Box::default())]);
        reference.open_document_cursor(7, 9).unwrap();
        let body_bytes = pull(&mut reference, 0, usize::MAX).len() as u64;
        reference.acknowledge_document_chunk(0, 7, 9).unwrap();
        let terminal_bytes = pull(&mut reference, 1, usize::MAX).len() as u64;
        for (limit, admitted) in [
            (body_bytes + terminal_bytes, true),
            (body_bytes + terminal_bytes - 1, false),
        ] {
            let mut cursor = cursor(vec![BodyElement::Paragraph(Box::default())]);
            cursor.limits.retained = limit;
            cursor.open_document_cursor(7, 9).unwrap();
            pull(&mut cursor, 0, usize::MAX);
            cursor.acknowledge_document_chunk(0, 7, 9).unwrap();
            let terminal = cursor.pull_document_chunk(1, 7, 9, usize::MAX);
            if admitted {
                assert_eq!(terminal.unwrap().len() as u64, terminal_bytes);
                cursor.acknowledge_document_chunk(1, 7, 9).unwrap();
                cursor.assert_healthy().unwrap();
            } else {
                let error = terminal.unwrap_err();
                assert!(error.contains("retained model JSON"));
                assert_eq!(cursor.assert_healthy().unwrap_err(), error);
            }
        }
    }

    #[test]
    fn body_and_terminal_ceiling_failures_are_fatal_without_skipping() {
        let mut body = cursor(vec![
            BodyElement::Paragraph(Box::default()),
            BodyElement::Table(Box::default()),
        ]);
        body.limits.body = 1;
        body.open_document_cursor(7, 9).unwrap();
        let error = body.pull_document_chunk(0, 7, 9, usize::MAX).unwrap_err();
        assert!(error.contains("JSON exceeds"));
        assert_eq!(
            body.pull_document_chunk(0, 7, 9, usize::MAX).unwrap_err(),
            error
        );
        assert!(body.active.is_none());
        assert!(body.prepared.is_none());

        let mut terminal = cursor(vec![]);
        terminal.limits.bootstrap = 1;
        terminal.open_document_cursor(7, 9).unwrap();
        let error = terminal
            .pull_document_chunk(0, 7, 9, usize::MAX)
            .unwrap_err();
        assert!(error.contains("JSON exceeds"));
        assert_eq!(terminal.assert_healthy().unwrap_err(), error);
        terminal.close_document_session();
        assert_eq!(terminal.assert_healthy().unwrap_err(), error);
    }

    #[test]
    fn resources_survive_ack_cancel_and_document_close() {
        let mut cursor = cursor(vec![]);
        assert_eq!(cursor.resource_mime_type("image/7").unwrap(), "image/png");
        cursor.open_document_cursor(7, 9).unwrap();
        pull(&mut cursor, 0, usize::MAX);
        cursor.acknowledge_document_chunk(0, 7, 9).unwrap();
        cursor.close_document_session();
        cursor.close_document_session();
        assert_eq!(cursor.extract_image("image/7").unwrap(), [1, 2, 3]);
        assert!(cursor.extract_image("image/8").is_err());
        assert!(cursor.open_document_cursor(7, 9).is_err());
    }

    #[test]
    fn a_final_view_is_sent_after_the_body_with_references_to_shared_blocks() {
        let text = |id: &str| {
            BodyElement::Paragraph(Box::new(crate::DocParagraph {
                style_id: Some(id.into()),
                ..Default::default()
            }))
        };
        let units = |retained: Option<u64>| {
            let mut cursor = cursor(["a", "b", "c", "d", "a"].map(text).to_vec());
            cursor.set_final_view(Some(Document {
                body: ["a", "bc", "d", "a"].map(text).to_vec(),
                ..Document::default()
            }));
            if let Some(retained) = retained {
                cursor.limits.retained = retained;
            }
            cursor.open_document_cursor(7, 9).unwrap();
            let mut units = Vec::new();
            loop {
                let sequence = units.len() as u32;
                let bytes = pull(&mut cursor, sequence, usize::MAX);
                units.push((
                    serde_json::from_slice::<serde_json::Value>(&bytes).unwrap(),
                    bytes.len() as u64,
                ));
                let done = cursor.document_chunk_done().unwrap();
                cursor.acknowledge_document_chunk(sequence, 7, 9).unwrap();
                if done {
                    cursor.assert_healthy().unwrap();
                    return units;
                }
            }
        };
        let kinds = |units: &[(serde_json::Value, u64)]| {
            let kinds = units
                .iter()
                .skip(5)
                .map(|(unit, _)| unit["kind"].to_string());
            kinds.collect::<Vec<_>>().join(" ")
        };
        let all = units(None);
        assert_eq!(
            kinds(&all),
            r#""finalViewUnchanged" "finalViewBody" "finalViewUnchanged" "finalViewComplete" "complete""#
        );
        assert_eq!(all[5].0["start"], 0);
        assert_eq!(all[5].0["count"], 1);
        assert_eq!(all[6].0["body"][0]["styleId"], "bc");
        assert_eq!(all[7].0["start"], 3);
        assert_eq!(all[7].0["count"], 2);
        // A final view that does not fit beside the document is left out, and
        // the document still opens.
        let own = all[..5].iter().map(|(_, bytes)| bytes).sum::<u64>() + all[9].1;
        let limited = units(Some(own + all[5].1));
        assert_eq!(kinds(&limited), r#""finalViewUnchanged" "complete""#);
    }

    #[test]
    fn duplicate_resource_keys_are_rejected() {
        let (document, mut resources) = parts(vec![]);
        resources.push(OwnedDocumentResource {
            key: "image/7".into(),
            mime_type: "image/jpeg".into(),
            bytes: vec![],
        });
        assert!(OwnedDocumentCursor::new(document, resources)
            .err()
            .unwrap()
            .contains("duplicate"));
    }
}
