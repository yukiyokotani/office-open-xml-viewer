//! word-page-break-line-occupancy (packages/docx/src/layout/
//! body-pagination-compatibility.ts): which body paragraphs hold only the
//! source admitted for line measurement, decided from the
//! raw reader events of `word/document.xml`.
//!
//! The decision is made before any Markup Compatibility (Part 3) processing,
//! AlternateContent selection, ProcessContent unwrapping or content-control
//! flattening, so nothing the projector later discards can hide from it. An
//! element of any namespace other than WordprocessingML declines the
//! paragraph (mc:AlternateContent, w14 content and the like), as do text
//! outside `w:t`, a comment and a processing instruction. Paragraph and run
//! children are a short positive list; paragraph, run and section properties
//! admit their WordprocessingML subtrees except the elements named below
//! (frames, tracked changes, specVanish). Only break type and xml:space are
//! checked among attributes. The paragraph must also be a direct child of
//! `w:body`: a paragraph inside a content control, custom XML,
//! AlternateContent or any other wrapper declines.
//!
//! Two shapes are admitted, the ones the controls measured with more than
//! one control each:
//! - a break paragraph: its runs hold exactly one authored page break
//!   (`w:br w:type="page"`) optionally preceded by preserved U+0020
//!   spaces, with lastRenderedPageBreak hints allowed;
//! - its successor, the paragraph right after it: runs of text only, no
//!   break of any kind, and no section properties (a successor that ends a
//!   section was measured by one control only).
//!
//! A table, a hidden paragraph passed over, a content-control wrapper and a
//! section-ending successor were each measured by one control or none and
//! are not admitted. Every body paragraph is scanned until its first event
//! outside the break-paragraph list (for ordinary text, its first non-space);
//! successor rules run only for the paragraph after a break paragraph.

use ooxml_common::bounded_xml::NamespaceContext;
use ooxml_common::ns::is_w_ns;
use quick_xml::events::BytesStart;

/// The parser-facing verdict for one projected body block.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) enum BreakLineSource {
    /// Not classified, or outside the measured source.
    #[default]
    Unmeasured,
    /// A paragraph of measured source whose runs hold exactly one authored
    /// page break and lastRenderedPageBreak hints.
    BreakParagraph,
    /// Only preserved w:t before the break. The semantic pass checks for
    /// nonempty text after hidden runs have been removed.
    SpaceBreakParagraph,
    /// The paragraph right after a break paragraph, of measured text source.
    Successor,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Ctx {
    Paragraph,
    PPr,
    MarkRPr,
    RPr,
    SectPr,
    /// Inside a property element: any WordprocessingML subtree.
    Props,
    Run,
    Text,
}

/// The context an element opens under `parent`, or None where it declines.
fn child(parent: Ctx, local: &[u8]) -> Option<Ctx> {
    Some(match (parent, local) {
        (Ctx::Paragraph, b"pPr") => Ctx::PPr,
        (Ctx::Paragraph, b"r") => Ctx::Run,
        (Ctx::Paragraph | Ctx::Text, _) => return None,
        (Ctx::Run, b"rPr") => Ctx::RPr,
        (Ctx::Run, b"t") => Ctx::Text,
        (Ctx::Run, b"br" | b"lastRenderedPageBreak") => Ctx::Props,
        (Ctx::Run, _) => return None,
        // Property subtrees without tracked changes (§17.13.5) at any depth.
        (
            _,
            b"ins" | b"del" | b"moveFrom" | b"moveTo" | b"pPrChange" | b"rPrChange"
            | b"sectPrChange" | b"numberingChange",
        ) => return None,
        // §17.3.1.26 CT_PPr without framePr.
        (Ctx::PPr, b"rPr") => Ctx::MarkRPr,
        (Ctx::PPr, b"sectPr") => Ctx::SectPr,
        (Ctx::PPr, b"framePr") => return None,
        // §17.3.2.28 / §17.3.2.27 without specVanish. A paragraph mark takes
        // no rStyle: the mark's character-style chain is not resolved for its
        // visibility, so such a mark is unmeasured.
        (Ctx::MarkRPr, b"rStyle") | (Ctx::MarkRPr | Ctx::RPr, b"specVanish") => return None,
        (Ctx::PPr | Ctx::MarkRPr | Ctx::RPr | Ctx::SectPr | Ctx::Props, _) => Ctx::Props,
    })
}

/// The deepest open context the list admits: paragraph, pPr, sectPr,
/// pgBorders / cols / footnotePr, and a leaf written with an end tag.
const MAX_DEPTH: usize = 5;

/// word-section-mark-page-break: whether anything but the paragraph mark
/// stands after the last page break of a paragraph, or in all of it where it
/// has none. Only the elements named here carry nothing; whatever else the
/// source holds, known or not and shown or not, counts as content.
struct Tail {
    /// Open elements below the paragraph; `run`: the outermost is a run.
    depth: usize,
    run: bool,
    bare: bool,
}

impl Tail {
    fn element(&mut self, local: Option<&[u8]>, page_break: impl FnOnce() -> bool, empty: bool) {
        match (self.depth, local) {
            (0, Some(b"r")) => self.run = true,
            (0, local) => {
                self.run = false;
                self.bare &= matches!(
                    local,
                    Some(
                        b"pPr"
                            | b"bookmarkStart"
                            | b"bookmarkEnd"
                            | b"proofErr"
                            | b"permStart"
                            | b"permEnd"
                    )
                );
            }
            (1, Some(b"rPr" | b"lastRenderedPageBreak")) if self.run => {}
            (1, Some(b"br")) if self.run => self.bare = page_break(),
            (1, _) if self.run => self.bare = false,
            // Properties, or inside an element that already counts.
            _ => {}
        }
        self.depth += usize::from(!empty);
    }
}

/// Raw scan of one body paragraph.
pub(crate) struct BreakLineSourceScan {
    /// Open contexts, `stack[..depth]`, inline: no allocation per paragraph.
    stack: [Ctx; MAX_DEPTH],
    depth: usize,
    break_ok: bool,
    text_ok: bool,
    page_breaks: usize,
    preserved_text: bool,
    tail: Tail,
}

impl BreakLineSourceScan {
    /// Start the scan at a body block's root start tag. `direct_body_child`:
    /// its parent element is `w:body`. `successor`: the previous block was a
    /// break paragraph.
    pub(crate) fn start(
        namespace: Option<&str>,
        root: &BytesStart<'_>,
        direct_body_child: bool,
        successor: bool,
    ) -> Self {
        let paragraph = is_w_ns(namespace) && root.local_name().as_ref() == b"p";
        Self {
            stack: [Ctx::Paragraph; MAX_DEPTH],
            depth: 1,
            break_ok: direct_body_child && paragraph,
            text_ok: direct_body_child && paragraph && successor,
            page_breaks: 0,
            preserved_text: false,
            tail: Tail {
                depth: 0,
                run: false,
                bare: paragraph,
            },
        }
    }

    fn dead(&self) -> bool {
        !self.break_ok && !self.text_ok
    }

    fn decline(&mut self) {
        self.break_ok = false;
        self.text_ok = false;
    }

    /// A start (`empty == false`) or empty-element tag inside the paragraph.
    pub(crate) fn element(
        &mut self,
        namespace: Option<&str>,
        start: &BytesStart<'_>,
        context: &NamespaceContext,
        empty: bool,
    ) {
        let local = start.local_name();
        let local = local.as_ref();
        let is_page_break = || w_attribute(start, context, b"type").as_deref() == Some("page");
        self.tail
            .element(is_w_ns(namespace).then_some(local), is_page_break, empty);
        if self.dead() {
            return;
        }
        let Some(parent) = self.top() else {
            self.decline();
            return;
        };
        let found = if is_w_ns(namespace) {
            child(parent, local)
        } else {
            None
        };
        let Some(ctx) = found else {
            self.decline();
            return;
        };
        match ctx {
            // A successor that ends a section is not admitted.
            Ctx::SectPr => self.text_ok = false,
            Ctx::Text if self.break_ok => {
                self.preserved_text = true;
                self.break_ok = self.page_breaks == 0
                    && start
                        .attributes()
                        .flatten()
                        .any(|a| a.key.as_ref() == b"xml:space" && a.value.as_ref() == b"preserve");
            }
            _ => {}
        }
        if parent == Ctx::Run && local == b"br" {
            // No break of any kind in a successor; exactly one authored page
            // break, and no other break, in a break paragraph.
            self.text_ok = false;
            if is_page_break() {
                self.page_breaks += 1;
            } else {
                self.break_ok = false;
            }
        }
        if !empty {
            if self.depth == MAX_DEPTH {
                self.decline();
                return;
            }
            self.stack[self.depth] = ctx;
            self.depth += 1;
        }
    }

    fn top(&self) -> Option<Ctx> {
        self.depth.checked_sub(1).map(|index| self.stack[index])
    }

    /// Whether only the paragraph mark follows the last page break, or the
    /// paragraph is only its mark.
    pub(crate) fn tail_is_bare(&self) -> bool {
        self.tail.bare
    }

    pub(crate) fn end(&mut self) {
        self.tail.depth = self.tail.depth.saturating_sub(1);
        if !self.dead() {
            self.depth = self.depth.saturating_sub(1);
        }
    }

    /// Character data inside the paragraph: text of `w:t`, or whitespace.
    /// Whitespace-only character data between elements (inside `w:r`,
    /// `w:pPr` or anywhere else in the paragraph) is XML formatting, not run
    /// content: WordprocessingML text lives only in `w:t` (and `w:delText`
    /// or `w:instrText`, which are outside the list). Pretty-printed
    /// documents carry it everywhere, so admitting it keeps the verdict
    /// independent of serialization style. Any non-whitespace character
    /// data outside `w:t` declines.
    pub(crate) fn text(&mut self, bytes: &[u8]) {
        if self.dead() {
            return;
        }
        if self.top() == Some(Ctx::Text) {
            self.break_ok = self.break_ok && bytes.iter().all(|&byte| byte == b' ');
        } else if !bytes.iter().all(u8::is_ascii_whitespace) {
            self.decline();
        }
    }

    /// CDATA or an entity reference: text only inside `w:t`.
    pub(crate) fn cdata(&mut self) {
        self.break_ok = false;
        if self.top() != Some(Ctx::Text) {
            self.decline();
        }
    }

    /// A comment, processing instruction or other event: unmeasured.
    pub(crate) fn other(&mut self) {
        self.decline();
    }

    /// The verdict; a break paragraph makes the next block a successor.
    pub(crate) fn finish(self) -> BreakLineSource {
        if self.break_ok && self.page_breaks == 1 {
            if self.preserved_text {
                BreakLineSource::SpaceBreakParagraph
            } else {
                BreakLineSource::BreakParagraph
            }
        } else if self.text_ok {
            BreakLineSource::Successor
        } else {
            BreakLineSource::Unmeasured
        }
    }
}

/// The value of the WordprocessingML attribute `local` of `start`.
fn w_attribute(start: &BytesStart<'_>, context: &NamespaceContext, local: &[u8]) -> Option<String> {
    start.attributes().flatten().find_map(|attribute| {
        let key = attribute.key.as_ref();
        let colon = key.iter().position(|&byte| byte == b':')?;
        let prefix = std::str::from_utf8(&key[..colon]).ok()?;
        (&key[colon + 1..] == local && is_w_ns(context.namespace_for_prefix(prefix)))
            .then(|| String::from_utf8_lossy(&attribute.value).into_owned())
    })
}
