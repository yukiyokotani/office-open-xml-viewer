//! The body direction stated by a drawing shape's alternative DrawingML
//! (`metroBlob`, MS-ODRAW 2.3.4.41, opid 0x3A9).
//!
//! Excel 2007 and later store, per shape, an OPC package whose shapeXml part
//! holds the shape as SpreadsheetML DrawingML. The binary text direction
//! cannot express every `a:bodyPr@vert` value. Excel 16.0 controls (Windows,
//! build 20625; shapes set to each TextFrame2.Orientation, saved as .xls and
//! read back):
//! - eaVert and wordArtVertRtl are both saved as TxO rot 1 (with txflTextFlow
//!   VertN); mongolianVert as rot 0 with no flow. Excel reads all three back
//!   exactly and draws them as eaVert, stacked right to left and
//!   mongolianVert respectively, so the direction it draws comes from this
//!   part.
//! - Shapes without the part (an .xls written by another producer, its
//!   txflTextFlow and rot patched) draw from TxO rot alone (the shape
//!   module's `text`).
//!
//! Only the direction is read here; every other text and shape property
//! keeps its binary projection.
use super::super::embedded_opc::{self, xml};

/// The package's name in diagnostics.
const WHAT: &str = "XLS shape XML";
const SHAPE_XML: &str = "http://schemas.microsoft.com/office/2006/relationships/shapeXml";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

/// ECMA-376 20.1.10.83 ST_TextVerticalType.
const VERTS: [&str; 7] = [
    "horz",
    "vert",
    "vert270",
    "wordArtVert",
    "eaVert",
    "mongolianVert",
    "wordArtVertRtl",
];

/// The `a:bodyPr@vert` of the alternative's text body, `horz` when the body
/// omits it (its default). `None` when the part holds no shape text body
/// (a picture, connector or group alternative, or a shape without text) or
/// states a value outside ST_TextVerticalType.
pub(super) fn text_vert(
    blob: &[u8],
    work_budget: &mut usize,
) -> Result<Option<&'static str>, String> {
    let mut archive = embedded_opc::open(blob, WHAT)?;
    let root = xml::parse_skipping_text(&embedded_opc::part(
        &mut archive,
        "_rels/.rels",
        work_budget,
        WHAT,
    )?)?;
    let target = embedded_opc::relationship(&root, "", |typ| typ == SHAPE_XML, WHAT)?;
    let shape = xml::parse_skipping_text(&embedded_opc::part(
        &mut archive,
        &target,
        work_budget,
        WHAT,
    )?)?;
    // xdr:anchor > xdr:twoCellAnchor | xdr:oneCellAnchor | xdr:absoluteAnchor > xdr:sp.
    if shape.ns != XDR || shape.name != "anchor" {
        return Ok(None);
    }
    let mut anchors = shape.children.iter().filter(|child| child.ns == XDR);
    let (Some(anchor), None) = (anchors.next(), anchors.next()) else {
        return Ok(None);
    };
    let Some(sp) = sole(anchor, XDR, "sp") else {
        return Ok(None);
    };
    let Some(body) = sole(sp, XDR, "txBody").and_then(|body| sole(body, A, "bodyPr")) else {
        return Ok(None);
    };
    Ok(match body.attrs.get("vert") {
        None => Some("horz"),
        Some(value) => match VERTS.iter().find(|vert| **vert == value.as_str()) {
            Some(vert) => Some(vert),
            None => {
                crate::rejection::ignored_value(
                    "XLS shape XML text direction outside ST_TextVerticalType",
                );
                None
            }
        },
    })
}

/// The one child of `node` named `ns:name`.
fn sole<'a>(node: &'a xml::Node, ns: &str, name: &str) -> Option<&'a xml::Node> {
    let mut matches = node
        .children
        .iter()
        .filter(|child| child.ns == ns && child.name == name);
    match (matches.next(), matches.next()) {
        (Some(found), None) => Some(found),
        _ => None,
    }
}
