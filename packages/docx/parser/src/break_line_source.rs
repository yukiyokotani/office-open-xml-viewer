//! word-page-break-line-occupancy (packages/docx/src/layout/
//! body-pagination-compatibility.ts): which body blocks hold only the source
//! the #2505 r8-r12 Windows Word controls measured, decided from the raw
//! reader events of `word/document.xml`.
//!
//! The decision is made before any Markup Compatibility (Part 3) processing,
//! AlternateContent selection, ProcessContent unwrapping, attribute filtering
//! or content-control flattening, so nothing the projector later discards can
//! hide from it. Every start tag and every attribute must be on a positive list
//! of (element, attribute) expanded names; a namespace declaration, an element
//! or attribute of any other namespace, text outside `w:t`, a comment or a
//! processing instruction declines the block. Unknown means decline. The block
//! must also be a direct child of `w:body`: a block inside a custom XML
//! element, AlternateContent or any other wrapper declines. One wrapper was
//! measured (#2505 r10 br-sdt: Word gives the line to a break paragraph that
//! is the content of a block-level content control whose properties hold only
//! its id), so the projector admits a break paragraph there
//! (`RawSdtWrapper`); a successor inside any content control declines.
//!
//! Only two blocks are classified: a paragraph that may hold only a page break
//! (every body paragraph is scanned until its first event outside that list,
//! which for ordinary text is its first `w:t`), and the block that follows
//! such a paragraph (`successor` mode), which may be a text paragraph or a
//! table of text paragraphs. A hidden-mark text paragraph or a table passes
//! the successor mode on to the next block, because layout passes over a
//! hidden paragraph and groups adjacent tables (§17.4.37).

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
    /// A paragraph of measured source whose runs hold breaks and
    /// lastRenderedPageBreak hints only, with at least one break.
    BreakParagraph,
    /// The block after a break paragraph (or after a passed-over successor):
    /// a paragraph of text, line breaks and hints, or a table whose cells
    /// hold only such paragraphs.
    Successor,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Ctx {
    Paragraph { cell: bool },
    PPr { cell: bool },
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
    Tbl,
    TblPr,
    TblBorders,
    CellMargins,
    TblGrid,
    Tr,
    TrPr,
    Tc,
    TcPr,
    TcBorders,
}

/// Raw scan of one body block.
pub(crate) struct BreakLineSourceScan {
    stack: Vec<Ctx>,
    table: bool,
    break_ok: bool,
    text_ok: bool,
    has_break: bool,
    mark_hidden: bool,
}

impl BreakLineSourceScan {
    /// Start the scan at the block's root start tag. `break_eligible`: the
    /// block may be a break paragraph (a direct child of `w:body`, or the
    /// measured content-control wrapper). `successor_eligible`: the previous
    /// block passed the successor mode on and this block is a direct child of
    /// `w:body`.
    pub(crate) fn start(
        namespace: Option<&str>,
        root: &BytesStart<'_>,
        context: &NamespaceContext,
        break_eligible: bool,
        successor_eligible: bool,
    ) -> Self {
        let local = root.local_name();
        let local = local.as_ref();
        let paragraph = is_w_ns(namespace) && local == b"p";
        let table = is_w_ns(namespace) && local == b"tbl";
        let mut scan = Self {
            stack: Vec::new(),
            table,
            break_ok: break_eligible && paragraph,
            text_ok: successor_eligible && (paragraph || table),
            has_break: false,
            mark_hidden: false,
        };
        if !scan.dead() {
            let ctx = if table {
                Ctx::Tbl
            } else {
                Ctx::Paragraph { cell: false }
            };
            if !attributes_allowed(local, root, context) {
                scan.decline();
            }
            scan.stack.push(ctx);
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

    /// A start (`empty == false`) or empty-element tag inside the block.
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
        let Some(parent) = self.stack.last().copied() else {
            self.decline();
            return;
        };
        let child = if is_w_ns(namespace) {
            child_context(parent, local)
        } else {
            None
        };
        let Some(child) = child else {
            self.decline();
            return;
        };
        if !attributes_allowed(local, start, context) {
            self.decline();
            return;
        }
        match (parent, local) {
            (Ctx::Run, b"t") => self.break_ok = false,
            (Ctx::Run, b"br") => {
                self.has_break = true;
                let text_wrapping = match attribute_value(start, context, b"type") {
                    Some(value) => value == "textWrapping",
                    None => true,
                };
                if !text_wrapping {
                    self.text_ok = false;
                }
            }
            (Ctx::MarkRPr, b"vanish") => self.mark_hidden = true,
            _ => {}
        }
        if !empty {
            self.stack.push(child);
        }
    }

    pub(crate) fn end(&mut self) {
        if !self.dead() {
            self.stack.pop();
        }
    }

    /// Character data inside the block: text of `w:t`, or whitespace.
    pub(crate) fn text(&mut self, bytes: &[u8]) {
        if self.dead() {
            return;
        }
        if self.stack.last() != Some(&Ctx::Text) && !bytes.iter().all(u8::is_ascii_whitespace) {
            self.decline();
        }
    }

    /// CDATA: text only inside `w:t`.
    pub(crate) fn cdata(&mut self) {
        if self.stack.last() != Some(&Ctx::Text) {
            self.decline();
        }
    }

    /// A comment, processing instruction or other event: unmeasured.
    pub(crate) fn other(&mut self) {
        self.decline();
    }

    /// The verdict, and whether the next block is a successor too.
    pub(crate) fn finish(self) -> (BreakLineSource, bool) {
        if self.table {
            return if self.text_ok {
                (BreakLineSource::Successor, true)
            } else {
                (BreakLineSource::Unmeasured, false)
            };
        }
        if self.break_ok && self.has_break {
            (BreakLineSource::BreakParagraph, true)
        } else if self.text_ok {
            (BreakLineSource::Successor, self.mark_hidden)
        } else {
            (BreakLineSource::Unmeasured, false)
        }
    }
}

/// The context an element opens under `parent`, or None outside the list.
fn child_context(parent: Ctx, local: &[u8]) -> Option<Ctx> {
    Some(match parent {
        Ctx::Paragraph { cell } => match local {
            b"pPr" => Ctx::PPr { cell },
            b"r" => Ctx::Run,
            _ => return None,
        },
        // §17.3.1.26 CT_PPr without framePr, pPrChange and the rest.
        Ctx::PPr { cell } => match local {
            b"rPr" => Ctx::MarkRPr,
            b"sectPr" if !cell => Ctx::SectPr,
            b"numPr" => Ctx::NumPr,
            b"pBdr" => Ctx::PBdr,
            b"tabs" => Ctx::Tabs,
            b"pStyle"
            | b"keepNext"
            | b"keepLines"
            | b"pageBreakBefore"
            | b"widowControl"
            | b"suppressLineNumbers"
            | b"shd"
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
            | b"spacing"
            | b"ind"
            | b"contextualSpacing"
            | b"mirrorIndents"
            | b"suppressOverlap"
            | b"jc"
            | b"textDirection"
            | b"textAlignment"
            | b"textboxTightWrap"
            | b"outlineLvl"
            | b"divId"
            | b"cnfStyle" => Ctx::Leaf,
            _ => return None,
        },
        // §17.3.2.28 / §17.3.2.27 run properties: formatting leaves only (no
        // ins, del, moveFrom, moveTo or rPrChange).
        Ctx::MarkRPr | Ctx::RPr => match local {
            b"rStyle" | b"rFonts" | b"b" | b"bCs" | b"i" | b"iCs" | b"caps" | b"smallCaps"
            | b"strike" | b"dstrike" | b"outline" | b"shadow" | b"emboss" | b"imprint"
            | b"noProof" | b"snapToGrid" | b"vanish" | b"webHidden" | b"color" | b"spacing"
            | b"w" | b"kern" | b"position" | b"sz" | b"szCs" | b"highlight" | b"u" | b"effect"
            | b"bdr" | b"shd" | b"fitText" | b"vertAlign" | b"rtl" | b"cs" | b"em" | b"lang"
            | b"eastAsianLayout" | b"specVanish" | b"oMath" => Ctx::Leaf,
            _ => return None,
        },
        // §17.6.17 CT_SectPr without sectPrChange.
        Ctx::SectPr => match local {
            b"footnotePr" | b"endnotePr" => Ctx::NotePr,
            b"pgBorders" => Ctx::PgBorders,
            b"cols" => Ctx::Cols,
            b"headerReference" | b"footerReference" | b"type" | b"pgSz" | b"pgMar"
            | b"paperSrc" | b"lnNumType" | b"pgNumType" | b"formProt" | b"vAlign"
            | b"noEndnote" | b"titlePg" | b"textDirection" | b"bidi" | b"rtlGutter"
            | b"docGrid" | b"printerSettings" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::NotePr => match local {
            b"pos" | b"numFmt" | b"numStart" | b"numRestart" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::PgBorders => match local {
            b"top" | b"left" | b"bottom" | b"right" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::Cols => match local {
            b"col" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::NumPr => match local {
            b"ilvl" | b"numId" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::PBdr => match local {
            b"top" | b"left" | b"bottom" | b"right" | b"between" | b"bar" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::Tabs => match local {
            b"tab" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::Run => match local {
            b"rPr" => Ctx::RPr,
            b"t" => Ctx::Text,
            b"br" | b"lastRenderedPageBreak" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::Text | Ctx::Leaf => return None,
        // §17.4.38 CT_Tbl without tblPrEx, tblpPr, tblOverlap, tblPrChange,
        // custom XML, content controls, nested tables and the rest.
        Ctx::Tbl => match local {
            b"tblPr" => Ctx::TblPr,
            b"tblGrid" => Ctx::TblGrid,
            b"tr" => Ctx::Tr,
            _ => return None,
        },
        Ctx::TblPr => match local {
            b"tblBorders" => Ctx::TblBorders,
            b"tblCellMar" => Ctx::CellMargins,
            b"tblStyle"
            | b"tblW"
            | b"jc"
            | b"tblInd"
            | b"tblLayout"
            | b"tblCellSpacing"
            | b"tblLook"
            | b"tblStyleRowBandSize"
            | b"tblStyleColBandSize"
            | b"shd"
            | b"bidiVisual"
            | b"tblCaption"
            | b"tblDescription" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::TblBorders => match local {
            b"top" | b"left" | b"bottom" | b"right" | b"start" | b"end" | b"insideH"
            | b"insideV" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::CellMargins => match local {
            b"top" | b"left" | b"bottom" | b"right" | b"start" | b"end" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::TblGrid => match local {
            b"gridCol" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::Tr => match local {
            b"trPr" => Ctx::TrPr,
            b"tc" => Ctx::Tc,
            _ => return None,
        },
        Ctx::TrPr => match local {
            b"trHeight" | b"cantSplit" | b"tblHeader" | b"jc" | b"cnfStyle" | b"gridBefore"
            | b"gridAfter" | b"wBefore" | b"wAfter" | b"tblCellSpacing" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::Tc => match local {
            b"tcPr" => Ctx::TcPr,
            b"p" => Ctx::Paragraph { cell: true },
            _ => return None,
        },
        Ctx::TcPr => match local {
            b"tcBorders" => Ctx::TcBorders,
            b"tcMar" => Ctx::CellMargins,
            b"tcW" | b"gridSpan" | b"vMerge" | b"hMerge" | b"shd" | b"noWrap"
            | b"textDirection" | b"tcFitText" | b"vAlign" | b"hideMark" | b"cnfStyle" => Ctx::Leaf,
            _ => return None,
        },
        Ctx::TcBorders => match local {
            b"top" | b"left" | b"bottom" | b"right" | b"start" | b"end" | b"insideH"
            | b"insideV" | b"tl2br" | b"tr2bl" => Ctx::Leaf,
            _ => return None,
        },
    })
}

/// §17.18.2 border attributes, with the §17.18.87 measure of a cell margin
/// of the same local name (top, start, ...).
const BORDER_OR_MARGIN: &[&[u8]] = &[
    b"val",
    b"color",
    b"themeColor",
    b"themeTint",
    b"themeShade",
    b"sz",
    b"space",
    b"shadow",
    b"frame",
    b"w",
    b"type",
];
const COLOR: &[&[u8]] = &[b"val", b"themeColor", b"themeTint", b"themeShade"];
const MEASURE: &[&[u8]] = &[b"w", b"type"];
const CNF_STYLE: &[&[u8]] = &[
    b"val",
    b"firstRow",
    b"lastRow",
    b"firstColumn",
    b"lastColumn",
    b"oddVBand",
    b"evenVBand",
    b"oddHBand",
    b"evenHBand",
    b"firstRowFirstColumn",
    b"firstRowLastColumn",
    b"lastRowFirstColumn",
    b"lastRowLastColumn",
];

/// WordprocessingML attributes an element of the list may carry (by local
/// name; an element of the same name in two contexts takes the union).
fn w_attributes(element: &[u8]) -> &'static [&'static [u8]] {
    match element {
        b"p"
        | b"r"
        | b"sectPr"
        | b"tr"
        | b"tbl"
        | b"tc"
        | b"pPr"
        | b"rPr"
        | b"tblPr"
        | b"tblGrid"
        | b"trPr"
        | b"tcPr"
        | b"numPr"
        | b"pBdr"
        | b"tabs"
        | b"tblBorders"
        | b"tblCellMar"
        | b"tcBorders"
        | b"tcMar"
        | b"pgBorders"
        | b"footnotePr"
        | b"endnotePr"
        | b"lastRenderedPageBreak"
        | b"t" => &[],
        b"top" | b"left" | b"bottom" | b"right" | b"start" | b"end" | b"between" | b"bar"
        | b"insideH" | b"insideV" | b"tl2br" | b"tr2bl" | b"bdr" => BORDER_OR_MARGIN,
        b"rFonts" => &[
            b"ascii",
            b"hAnsi",
            b"eastAsia",
            b"cs",
            b"hint",
            b"asciiTheme",
            b"hAnsiTheme",
            b"eastAsiaTheme",
            b"cstheme",
        ],
        b"color" => COLOR,
        b"u" => &[b"val", b"color", b"themeColor", b"themeTint", b"themeShade"],
        b"lang" => &[b"val", b"eastAsia", b"bidi"],
        b"shd" => &[
            b"val",
            b"color",
            b"themeColor",
            b"themeTint",
            b"themeShade",
            b"fill",
            b"themeFill",
            b"themeFillTint",
            b"themeFillShade",
        ],
        b"spacing" => &[
            b"val",
            b"before",
            b"beforeLines",
            b"beforeAutospacing",
            b"after",
            b"afterLines",
            b"afterAutospacing",
            b"line",
            b"lineRule",
        ],
        b"ind" => &[
            b"start",
            b"startChars",
            b"end",
            b"endChars",
            b"left",
            b"leftChars",
            b"right",
            b"rightChars",
            b"hanging",
            b"hangingChars",
            b"firstLine",
            b"firstLineChars",
        ],
        b"tab" => &[b"val", b"leader", b"pos"],
        b"fitText" => &[b"val", b"id"],
        b"eastAsianLayout" => &[
            b"id",
            b"combine",
            b"combineBrackets",
            b"vert",
            b"vertCompress",
        ],
        b"cnfStyle" => CNF_STYLE,
        b"headerReference" | b"footerReference" => &[b"type"],
        b"pgSz" => &[b"w", b"h", b"orient", b"code"],
        b"pgMar" => &[
            b"top", b"right", b"bottom", b"left", b"header", b"footer", b"gutter",
        ],
        b"paperSrc" => &[b"first", b"other"],
        b"lnNumType" => &[b"countBy", b"start", b"distance", b"restart"],
        b"pgNumType" => &[b"fmt", b"start", b"chapStyle", b"chapSep"],
        b"cols" => &[b"equalWidth", b"space", b"num", b"sep"],
        b"col" => &[b"w", b"space"],
        b"docGrid" => &[b"type", b"linePitch", b"charSpace"],
        b"numFmt" => &[b"val", b"format"],
        b"br" => &[b"type", b"clear"],
        b"tblW" | b"tblInd" | b"tblCellSpacing" | b"tcW" | b"wBefore" | b"wAfter" => MEASURE,
        b"tblLayout" => &[b"type"],
        b"tblLook" => &[
            b"val",
            b"firstRow",
            b"lastRow",
            b"firstColumn",
            b"lastColumn",
            b"noHBand",
            b"noVBand",
        ],
        b"gridCol" => &[b"w"],
        b"trHeight" => &[b"val", b"hRule"],
        _ => &[b"val"],
    }
}

/// Every attribute of `start` is on the list: no namespace declaration, and
/// each attribute's expanded name admitted for the element.
fn attributes_allowed(element: &[u8], start: &BytesStart<'_>, context: &NamespaceContext) -> bool {
    for attribute in start.attributes() {
        let Ok(attribute) = attribute else {
            return false;
        };
        let key = attribute.key.as_ref();
        if key == b"xmlns" || key.starts_with(b"xmlns:") {
            return false;
        }
        let Some(colon) = key.iter().position(|&byte| byte == b':') else {
            return false;
        };
        let (prefix, local) = (&key[..colon], &key[colon + 1..]);
        let namespace = if prefix == b"xml" {
            Some(XML_NS)
        } else {
            std::str::from_utf8(prefix)
                .ok()
                .and_then(|prefix| context.namespace_for_prefix(prefix))
        };
        let admitted = match namespace {
            Some(namespace) if is_w_ns(Some(namespace)) => {
                w_attributes(element).contains(&local)
                    || (local.starts_with(b"rsid")
                        && matches!(element, b"p" | b"r" | b"sectPr" | b"tr"))
            }
            Some(W14_NS) => {
                matches!(element, b"p" | b"tr") && matches!(local, b"paraId" | b"textId")
            }
            Some(R_NS) => {
                matches!(
                    element,
                    b"headerReference" | b"footerReference" | b"printerSettings"
                ) && local == b"id"
            }
            Some(XML_NS) => element == b"t" && local == b"space",
            _ => false,
        };
        if !admitted {
            return false;
        }
    }
    true
}

/// The value of the WordprocessingML attribute `local` of `start`.
fn attribute_value(
    start: &BytesStart<'_>,
    context: &NamespaceContext,
    local: &[u8],
) -> Option<String> {
    start.attributes().flatten().find_map(|attribute| {
        let key = attribute.key.as_ref();
        let colon = key.iter().position(|&byte| byte == b':')?;
        let prefix = std::str::from_utf8(&key[..colon]).ok()?;
        (&key[colon + 1..] == local && is_w_ns(context.namespace_for_prefix(prefix)))
            .then(|| String::from_utf8_lossy(&attribute.value).into_owned())
    })
}

/// The measured content-control wrapper of a break paragraph (#2505 r10
/// br-sdt): a block-level `w:sdt` directly in `w:body`, without attributes,
/// whose `w:sdtPr` holds only `w:id` (with `w:val`) and whose `w:sdtContent`
/// begins with the paragraph. Anything else in it, or a later block in it,
/// is outside the measured wrapper.
pub(crate) struct RawSdtWrapper {
    sdt_depth: usize,
    properties_depth: Option<usize>,
    content_depth: Option<usize>,
    ok: bool,
}

impl RawSdtWrapper {
    pub(crate) fn start(start: &BytesStart<'_>, sdt_depth: usize) -> Self {
        Self {
            sdt_depth,
            properties_depth: None,
            content_depth: None,
            ok: start.attributes().next().is_none(),
        }
    }

    pub(crate) fn depth(&self) -> usize {
        self.sdt_depth
    }

    /// A start or empty tag at `depth` inside the wrapper, outside any block.
    pub(crate) fn element(
        &mut self,
        namespace: Option<&str>,
        start: &BytesStart<'_>,
        context: &NamespaceContext,
        depth: usize,
        empty: bool,
    ) {
        if !self.ok {
            return;
        }
        let local = start.local_name();
        let local = local.as_ref();
        let no_attributes = start.attributes().next().is_none();
        let w = is_w_ns(namespace);
        if depth == self.sdt_depth + 1 && w && no_attributes && self.content_depth.is_none() {
            match local {
                b"sdtPr" if self.properties_depth.is_none() && !empty => {
                    self.properties_depth = Some(depth);
                    return;
                }
                b"sdtContent" if !empty => {
                    self.content_depth = Some(depth);
                    return;
                }
                _ => {}
            }
        } else if self.properties_depth == Some(depth.saturating_sub(1))
            && w
            && empty
            && local == b"id"
            && attributes_allowed(b"id", start, context)
        {
            return;
        }
        self.ok = false;
    }

    /// The end of the element at `depth` inside the wrapper.
    pub(crate) fn end(&mut self, depth: usize) {
        if self.properties_depth == Some(depth) {
            self.properties_depth = None;
        }
    }

    /// Whether a block at `depth` is the measured content of the wrapper;
    /// any later block is not.
    pub(crate) fn admits_block(&mut self, depth: usize) -> bool {
        let admitted = self.ok
            && self
                .content_depth
                .is_some_and(|content| depth == content + 1);
        self.ok = false;
        admitted
    }
}
