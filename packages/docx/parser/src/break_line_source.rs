//! word-page-break-line-occupancy (packages/docx/src/layout/
//! body-pagination-compatibility.ts): which body paragraphs hold only the
//! source the #2505 r8-r12 Windows Word controls measured, decided from the
//! raw reader events of `word/document.xml`.
//!
//! The decision is made before any Markup Compatibility (Part 3) processing,
//! AlternateContent selection, ProcessContent unwrapping, attribute filtering
//! or content-control flattening, so nothing the projector later discards can
//! hide from it. Every start tag must be on a positive list of element names
//! for its parent, and every attribute on the list of expanded attribute names
//! for that element in that parent; there is no prefix matching and no list
//! shared across contexts. A namespace declaration, an element or attribute
//! of any other namespace, text outside `w:t`, a comment or a processing
//! instruction declines the paragraph. Unknown means decline. The paragraph
//! must also be a direct child of `w:body`: a paragraph inside a content
//! control, custom XML, AlternateContent or any other wrapper declines.
//!
//! Two shapes are admitted, the ones the controls measured with more than
//! one control each:
//! - a break paragraph: its runs hold exactly one authored page break
//!   (`w:br w:type="page"`) and lastRenderedPageBreak hints, nothing else;
//! - its successor, the paragraph right after it: runs of text only, no
//!   break of any kind, and no section properties (a successor that ends a
//!   section was measured by one control only).
//!
//! A table, a hidden paragraph passed over, a content-control wrapper and a
//! section-ending successor were each measured by one control or none and
//! are not admitted. Every body paragraph is scanned until its first event
//! outside the break-paragraph list (for ordinary text, its first `w:t`);
//! successor rules run only for the paragraph after a break paragraph.

use ooxml_common::bounded_xml::NamespaceContext;
use ooxml_common::ns::is_w_ns;
use quick_xml::events::BytesStart;

const W14_NS: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const R_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const XML_NS: &str = "http://www.w3.org/XML/1998/namespace";

/// The parser-facing verdict for one projected body block.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) enum BreakLineSource {
    /// Not classified, or outside the measured source.
    #[default]
    Unmeasured,
    /// A paragraph of measured source whose runs hold exactly one authored
    /// page break and lastRenderedPageBreak hints.
    BreakParagraph,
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
    NotePr,
    PgBorders,
    Cols,
    NumPr,
    PBdr,
    Tabs,
    Run,
    Text,
    Leaf,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Ns {
    W,
    W14,
    R,
    Xml,
}

type Attributes = &'static [(Ns, &'static [u8])];

const NONE: Attributes = &[];
const VAL: Attributes = &[(Ns::W, b"val")];
const PARAGRAPH: Attributes = &[
    (Ns::W, b"rsidR"),
    (Ns::W, b"rsidRPr"),
    (Ns::W, b"rsidRDefault"),
    (Ns::W, b"rsidP"),
    (Ns::W, b"rsidDel"),
    (Ns::W14, b"paraId"),
    (Ns::W14, b"textId"),
];
const RUN: Attributes = &[(Ns::W, b"rsidR"), (Ns::W, b"rsidRPr"), (Ns::W, b"rsidDel")];
const SECT_PR: Attributes = &[
    (Ns::W, b"rsidR"),
    (Ns::W, b"rsidRPr"),
    (Ns::W, b"rsidDel"),
    (Ns::W, b"rsidSect"),
];
/// §17.18.2 CT_Border.
const BORDER: Attributes = &[
    (Ns::W, b"val"),
    (Ns::W, b"color"),
    (Ns::W, b"themeColor"),
    (Ns::W, b"themeTint"),
    (Ns::W, b"themeShade"),
    (Ns::W, b"sz"),
    (Ns::W, b"space"),
    (Ns::W, b"shadow"),
    (Ns::W, b"frame"),
];
/// §17.3.5 CT_Shd.
const SHD: Attributes = &[
    (Ns::W, b"val"),
    (Ns::W, b"color"),
    (Ns::W, b"themeColor"),
    (Ns::W, b"themeTint"),
    (Ns::W, b"themeShade"),
    (Ns::W, b"fill"),
    (Ns::W, b"themeFill"),
    (Ns::W, b"themeFillTint"),
    (Ns::W, b"themeFillShade"),
];
/// §17.3.1.33 CT_Spacing (paragraph).
const PARAGRAPH_SPACING: Attributes = &[
    (Ns::W, b"before"),
    (Ns::W, b"beforeLines"),
    (Ns::W, b"beforeAutospacing"),
    (Ns::W, b"after"),
    (Ns::W, b"afterLines"),
    (Ns::W, b"afterAutospacing"),
    (Ns::W, b"line"),
    (Ns::W, b"lineRule"),
];
/// §17.3.1.12 CT_Ind.
const IND: Attributes = &[
    (Ns::W, b"start"),
    (Ns::W, b"startChars"),
    (Ns::W, b"end"),
    (Ns::W, b"endChars"),
    (Ns::W, b"left"),
    (Ns::W, b"leftChars"),
    (Ns::W, b"right"),
    (Ns::W, b"rightChars"),
    (Ns::W, b"hanging"),
    (Ns::W, b"hangingChars"),
    (Ns::W, b"firstLine"),
    (Ns::W, b"firstLineChars"),
];
const TAB: Attributes = &[(Ns::W, b"val"), (Ns::W, b"leader"), (Ns::W, b"pos")];
/// §17.3.1.8 CT_Cnf.
const CNF_STYLE: Attributes = &[
    (Ns::W, b"val"),
    (Ns::W, b"firstRow"),
    (Ns::W, b"lastRow"),
    (Ns::W, b"firstColumn"),
    (Ns::W, b"lastColumn"),
    (Ns::W, b"oddVBand"),
    (Ns::W, b"evenVBand"),
    (Ns::W, b"oddHBand"),
    (Ns::W, b"evenHBand"),
    (Ns::W, b"firstRowFirstColumn"),
    (Ns::W, b"firstRowLastColumn"),
    (Ns::W, b"lastRowFirstColumn"),
    (Ns::W, b"lastRowLastColumn"),
];
/// §17.3.2.26 CT_Fonts.
const R_FONTS: Attributes = &[
    (Ns::W, b"ascii"),
    (Ns::W, b"hAnsi"),
    (Ns::W, b"eastAsia"),
    (Ns::W, b"cs"),
    (Ns::W, b"hint"),
    (Ns::W, b"asciiTheme"),
    (Ns::W, b"hAnsiTheme"),
    (Ns::W, b"eastAsiaTheme"),
    (Ns::W, b"cstheme"),
];
const COLOR: Attributes = &[
    (Ns::W, b"val"),
    (Ns::W, b"themeColor"),
    (Ns::W, b"themeTint"),
    (Ns::W, b"themeShade"),
];
const UNDERLINE: Attributes = &[
    (Ns::W, b"val"),
    (Ns::W, b"color"),
    (Ns::W, b"themeColor"),
    (Ns::W, b"themeTint"),
    (Ns::W, b"themeShade"),
];
const LANG: Attributes = &[(Ns::W, b"val"), (Ns::W, b"eastAsia"), (Ns::W, b"bidi")];
const FIT_TEXT: Attributes = &[(Ns::W, b"val"), (Ns::W, b"id")];
const EAST_ASIAN_LAYOUT: Attributes = &[
    (Ns::W, b"id"),
    (Ns::W, b"combine"),
    (Ns::W, b"combineBrackets"),
    (Ns::W, b"vert"),
    (Ns::W, b"vertCompress"),
];
const NUM_FMT: Attributes = &[(Ns::W, b"val"), (Ns::W, b"format")];
const PG_BORDERS: Attributes = &[
    (Ns::W, b"zOrder"),
    (Ns::W, b"display"),
    (Ns::W, b"offsetFrom"),
];
const COLS: Attributes = &[
    (Ns::W, b"equalWidth"),
    (Ns::W, b"space"),
    (Ns::W, b"num"),
    (Ns::W, b"sep"),
];
const COL: Attributes = &[(Ns::W, b"w"), (Ns::W, b"space")];
const HEADER_FOOTER_REFERENCE: Attributes = &[(Ns::W, b"type"), (Ns::R, b"id")];
const PG_SZ: Attributes = &[
    (Ns::W, b"w"),
    (Ns::W, b"h"),
    (Ns::W, b"orient"),
    (Ns::W, b"code"),
];
const PG_MAR: Attributes = &[
    (Ns::W, b"top"),
    (Ns::W, b"right"),
    (Ns::W, b"bottom"),
    (Ns::W, b"left"),
    (Ns::W, b"header"),
    (Ns::W, b"footer"),
    (Ns::W, b"gutter"),
];
const PAPER_SRC: Attributes = &[(Ns::W, b"first"), (Ns::W, b"other")];
const LN_NUM_TYPE: Attributes = &[
    (Ns::W, b"countBy"),
    (Ns::W, b"start"),
    (Ns::W, b"distance"),
    (Ns::W, b"restart"),
];
const PG_NUM_TYPE: Attributes = &[
    (Ns::W, b"fmt"),
    (Ns::W, b"start"),
    (Ns::W, b"chapStyle"),
    (Ns::W, b"chapSep"),
];
const DOC_GRID: Attributes = &[
    (Ns::W, b"type"),
    (Ns::W, b"linePitch"),
    (Ns::W, b"charSpace"),
];
const PRINTER_SETTINGS: Attributes = &[(Ns::R, b"id")];
const TEXT: Attributes = &[(Ns::Xml, b"space")];
const BR: Attributes = &[(Ns::W, b"type"), (Ns::W, b"clear")];

/// The context an element opens under `parent` and the attributes it may
/// carry there, or None outside the list.
fn child(parent: Ctx, local: &[u8]) -> Option<(Ctx, Attributes)> {
    use Ctx::Leaf;
    Some(match parent {
        Ctx::Paragraph => match local {
            b"pPr" => (Ctx::PPr, NONE),
            b"r" => (Ctx::Run, RUN),
            _ => return None,
        },
        // §17.3.1.26 CT_PPr without framePr, pPrChange and the rest.
        Ctx::PPr => match local {
            b"rPr" => (Ctx::MarkRPr, NONE),
            b"sectPr" => (Ctx::SectPr, SECT_PR),
            b"numPr" => (Ctx::NumPr, NONE),
            b"pBdr" => (Ctx::PBdr, NONE),
            b"tabs" => (Ctx::Tabs, NONE),
            b"shd" => (Leaf, SHD),
            b"spacing" => (Leaf, PARAGRAPH_SPACING),
            b"ind" => (Leaf, IND),
            b"cnfStyle" => (Leaf, CNF_STYLE),
            b"pStyle"
            | b"keepNext"
            | b"keepLines"
            | b"pageBreakBefore"
            | b"widowControl"
            | b"suppressLineNumbers"
            | b"suppressAutoHyphens"
            | b"kinsoku"
            | b"wordWrap"
            | b"overflowPunct"
            | b"topLinePunct"
            | b"autoSpaceDE"
            | b"autoSpaceDN"
            | b"bidi"
            | b"adjustRightInd"
            | b"snapToGrid"
            | b"contextualSpacing"
            | b"mirrorIndents"
            | b"suppressOverlap"
            | b"jc"
            | b"textDirection"
            | b"textAlignment"
            | b"textboxTightWrap"
            | b"outlineLvl"
            | b"divId" => (Leaf, VAL),
            _ => return None,
        },
        // §17.3.2.28 / §17.3.2.27 run properties: formatting leaves only (no
        // ins, del, moveFrom, moveTo or rPrChange).
        // A paragraph mark takes no rStyle: the mark's character-style chain
        // is not resolved for its visibility (vanish, specVanish), so a mark
        // naming a character style is unmeasured.
        Ctx::MarkRPr | Ctx::RPr if !(parent == Ctx::MarkRPr && local == b"rStyle") => match local {
            b"rFonts" => (Leaf, R_FONTS),
            b"color" => (Leaf, COLOR),
            b"u" => (Leaf, UNDERLINE),
            b"bdr" => (Leaf, BORDER),
            b"shd" => (Leaf, SHD),
            b"fitText" => (Leaf, FIT_TEXT),
            b"lang" => (Leaf, LANG),
            b"eastAsianLayout" => (Leaf, EAST_ASIAN_LAYOUT),
            b"rStyle" | b"b" | b"bCs" | b"i" | b"iCs" | b"caps" | b"smallCaps" | b"strike"
            | b"dstrike" | b"outline" | b"shadow" | b"emboss" | b"imprint" | b"noProof"
            | b"snapToGrid" | b"vanish" | b"webHidden" | b"spacing" | b"w" | b"kern"
            | b"position" | b"sz" | b"szCs" | b"highlight" | b"effect" | b"vertAlign" | b"rtl"
            | b"cs" | b"em" | b"oMath" => (Leaf, VAL),
            _ => return None,
        },
        // §17.6.17 CT_SectPr without sectPrChange.
        Ctx::SectPr => match local {
            b"footnotePr" | b"endnotePr" => (Ctx::NotePr, NONE),
            b"pgBorders" => (Ctx::PgBorders, PG_BORDERS),
            b"cols" => (Ctx::Cols, COLS),
            b"headerReference" | b"footerReference" => (Leaf, HEADER_FOOTER_REFERENCE),
            b"pgSz" => (Leaf, PG_SZ),
            b"pgMar" => (Leaf, PG_MAR),
            b"paperSrc" => (Leaf, PAPER_SRC),
            b"lnNumType" => (Leaf, LN_NUM_TYPE),
            b"pgNumType" => (Leaf, PG_NUM_TYPE),
            b"docGrid" => (Leaf, DOC_GRID),
            b"printerSettings" => (Leaf, PRINTER_SETTINGS),
            b"type" | b"formProt" | b"vAlign" | b"noEndnote" | b"titlePg" | b"textDirection"
            | b"bidi" | b"rtlGutter" => (Leaf, VAL),
            _ => return None,
        },
        Ctx::NotePr => match local {
            b"numFmt" => (Leaf, NUM_FMT),
            b"pos" | b"numStart" | b"numRestart" => (Leaf, VAL),
            _ => return None,
        },
        Ctx::PgBorders => match local {
            b"top" | b"left" | b"bottom" | b"right" => (Leaf, BORDER),
            _ => return None,
        },
        Ctx::Cols => match local {
            b"col" => (Leaf, COL),
            _ => return None,
        },
        Ctx::NumPr => match local {
            b"ilvl" | b"numId" => (Leaf, VAL),
            _ => return None,
        },
        Ctx::PBdr => match local {
            b"top" | b"left" | b"bottom" | b"right" | b"between" | b"bar" => (Leaf, BORDER),
            _ => return None,
        },
        Ctx::Tabs => match local {
            b"tab" => (Leaf, TAB),
            _ => return None,
        },
        Ctx::Run => match local {
            b"rPr" => (Ctx::RPr, NONE),
            b"t" => (Ctx::Text, TEXT),
            b"br" => (Leaf, BR),
            b"lastRenderedPageBreak" => (Leaf, NONE),
            _ => return None,
        },
        Ctx::MarkRPr | Ctx::RPr | Ctx::Text | Ctx::Leaf => return None,
    })
}

/// The deepest open context the list admits: paragraph, pPr, sectPr,
/// pgBorders / cols / footnotePr, and a leaf written with an end tag.
const MAX_DEPTH: usize = 5;

/// Raw scan of one body paragraph.
pub(crate) struct BreakLineSourceScan {
    /// Open contexts, `stack[..depth]`, inline: no allocation per paragraph.
    stack: [Ctx; MAX_DEPTH],
    depth: usize,
    break_ok: bool,
    text_ok: bool,
    page_breaks: usize,
}

impl BreakLineSourceScan {
    /// Start the scan at a body block's root start tag. `direct_body_child`:
    /// its parent element is `w:body`. `successor`: the previous block was a
    /// break paragraph.
    pub(crate) fn start(
        namespace: Option<&str>,
        root: &BytesStart<'_>,
        context: &NamespaceContext,
        direct_body_child: bool,
        successor: bool,
    ) -> Self {
        let paragraph = is_w_ns(namespace) && root.local_name().as_ref() == b"p";
        let mut scan = Self {
            stack: [Ctx::Paragraph; MAX_DEPTH],
            depth: 1,
            break_ok: direct_body_child && paragraph,
            text_ok: direct_body_child && paragraph && successor,
            page_breaks: 0,
        };
        if !scan.dead() && !attributes_allowed(PARAGRAPH, root, context) {
            scan.decline();
        }
        scan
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
        if self.dead() {
            return;
        }
        let local = start.local_name();
        let local = local.as_ref();
        let Some(parent) = self.top() else {
            self.decline();
            return;
        };
        let found = if is_w_ns(namespace) {
            child(parent, local)
        } else {
            None
        };
        let Some((ctx, attributes)) = found else {
            self.decline();
            return;
        };
        if !attributes_allowed(attributes, start, context) {
            self.decline();
            return;
        }
        match ctx {
            // A successor that ends a section is not admitted.
            Ctx::SectPr => self.text_ok = false,
            Ctx::Text => self.break_ok = false,
            _ => {}
        }
        if parent == Ctx::Run && local == b"br" {
            // No break of any kind in a successor; exactly one authored page
            // break, and no other break, in a break paragraph.
            self.text_ok = false;
            if w_attribute(start, context, b"type").as_deref() == Some("page") {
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

    pub(crate) fn end(&mut self) {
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
        if self.top() != Some(Ctx::Text) && !bytes.iter().all(u8::is_ascii_whitespace) {
            self.decline();
        }
    }

    /// CDATA or an entity reference: text only inside `w:t`.
    pub(crate) fn cdata(&mut self) {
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
            BreakLineSource::BreakParagraph
        } else if self.text_ok {
            BreakLineSource::Successor
        } else {
            BreakLineSource::Unmeasured
        }
    }
}

/// Every attribute of `start` is one of `allowed` (expanded names); no
/// namespace declaration.
fn attributes_allowed(
    allowed: Attributes,
    start: &BytesStart<'_>,
    context: &NamespaceContext,
) -> bool {
    start.attributes().all(|attribute| {
        let Ok(attribute) = attribute else {
            return false;
        };
        let key = attribute.key.as_ref();
        let Some(colon) = key.iter().position(|&byte| byte == b':') else {
            return false;
        };
        let (prefix, local) = (&key[..colon], &key[colon + 1..]);
        if prefix == b"xmlns" {
            return false;
        }
        let namespace = if prefix == b"xml" {
            Some(Ns::Xml)
        } else {
            match std::str::from_utf8(prefix)
                .ok()
                .and_then(|prefix| context.namespace_for_prefix(prefix))
            {
                Some(namespace) if is_w_ns(Some(namespace)) => Some(Ns::W),
                Some(W14_NS) => Some(Ns::W14),
                Some(R_NS) => Some(Ns::R),
                Some(XML_NS) => Some(Ns::Xml),
                _ => None,
            }
        };
        namespace.is_some_and(|namespace| allowed.contains(&(namespace, local)))
    })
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
