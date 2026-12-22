//! The PPTX package: one validated session, its operation and its bounded XML reads.

use crate::limits::{pptx_internal_limits, pptx_slide_xml_limit};
use crate::shape::VmlOlePreviewCache;
use ooxml_common::depth::{
    parse_guarded_with_node_limit, xml_dom_complexity_exceeds, GuardedParseError,
};
use ooxml_common::resource::{
    observe_clamped_limit, HardResourceLimitKind, OoxmlFormat, HARD_MAX_EMBEDDED_FONT_BYTES,
    MAX_WASM_LIMIT_WITH_PROBE,
};
use ooxml_common::retained_package::{FormatPackage, RetainedPackage};
#[cfg(test)]
use std::io::Cursor;
use std::io::Read;

/// Defense-in-depth DOM parse for PPTX XML that has already passed the typed,
/// attributable lexical complexity preflight in [`read_bounded_pptx_xml`].
/// Keeping this wrapper PPTX-local prevents an uncalibrated node ceiling from
/// changing DOCX/XLSX's shared `parse_guarded` compatibility behavior.
pub(crate) fn parse_preflighted_pptx_xml(
    xml: &str,
) -> Result<roxmltree::Document<'_>, GuardedParseError> {
    parse_preflighted_pptx_xml_with_limit(
        xml,
        HardResourceLimitKind::XmlDomComplexity.limit(pptx_internal_limits().xml_dom_complexity),
    )
}

pub(crate) fn parse_preflighted_pptx_xml_with_limit(
    xml: &str,
    complexity_limit: u64,
) -> Result<roxmltree::Document<'_>, GuardedParseError> {
    let nodes_limit = u32::try_from(complexity_limit).unwrap_or(u32::MAX);
    parse_guarded_with_node_limit(xml, nodes_limit)
}

// ===========================
//  ZIP helpers
// ===========================

/// PPTX-local adapter over one owned, validated package session. All reads in a
/// public call share one explicit operation; focused parser tests lazily receive
/// a compatibility operation while using the same bounded reader path.
pub(crate) struct PptxZip {
    package: RetainedPackage,
    /// spid-only OLE previews: one filtered index per distinct VML drawing
    /// part read in this operation (shared by every host part that uses it),
    /// plus the current host's VML part. Cleared at every operation start, so
    /// a later operation never reuses an earlier one's reads or failures.
    pub(crate) ole_vml_previews: VmlOlePreviewCache,
}

impl FormatPackage for PptxZip {
    const FORMAT: OoxmlFormat = OoxmlFormat::Pptx;
    #[cfg(test)]
    const COMPATIBILITY_OPERATION: Option<&'static str> = Some("pptx-parser-compat");
    #[cfg(not(test))]
    const COMPATIBILITY_OPERATION: Option<&'static str> = None;

    fn from_retained(package: RetainedPackage) -> Self {
        Self {
            package,
            ole_vml_previews: VmlOlePreviewCache::default(),
        }
    }

    fn retained(&self) -> &RetainedPackage {
        &self.package
    }

    fn retained_mut(&mut self) -> &mut RetainedPackage {
        &mut self.package
    }

    fn operation_starting(&mut self) {
        self.ole_vml_previews.clear();
    }
}

impl PptxZip {
    #[cfg(test)]
    pub(crate) fn new(source: Cursor<Vec<u8>>) -> Result<Self, String> {
        Self::open_container(source.into_inner(), None, None)
    }

    /// Raw package parts are independent of the retained slide cursor. Give
    /// each read its own package operation so rendering slide N may overlap the
    /// acknowledged pull lifecycle for slide N+1 without sharing ownership or
    /// accounting state.
    pub(crate) fn read_part_in_independent_operation(
        &self,
        operation_name: &str,
        path: &str,
    ) -> Result<Vec<u8>, String> {
        self.package
            .session()
            .run_operation(operation_name, |operation| operation.read_bytes(path))
    }

    pub(crate) fn read_font_part(&self, path: &str) -> Result<Vec<u8>, String> {
        let limit = HardResourceLimitKind::EmbeddedFontBytes.effective(
            HARD_MAX_EMBEDDED_FONT_BYTES,
            self.package.session().internal_limit_scale(),
        );
        self.read_font_part_with_limit(path, limit.min(MAX_WASM_LIMIT_WITH_PROBE))
    }

    pub(crate) fn read_font_part_with_limit(
        &self,
        path: &str,
        max_bytes: u64,
    ) -> Result<Vec<u8>, String> {
        let max_bytes = usize::try_from(max_bytes)
            .map_err(|_| "embedded-font byte limit does not fit this target".to_string())?;
        self.package
            .session()
            .run_operation("extract-font", |operation| {
                operation.read_bytes_bounded(path, max_bytes)
            })
    }
}

pub(crate) fn read_zip_str(
    zip: &mut PptxZip,
    path: &str,
) -> Result<String, Box<dyn std::error::Error>> {
    read_pptx_dependency_xml(zip, path)
}

/// Inflate one XML part through a fixed-scratch, limit+1 buffer. At exactly the
/// ceiling the final one-byte read is an EOF/CRC probe, so a corrupt stored part
/// does not bypass validation. The returned allocation never intentionally
/// retains more than limit+1 payload bytes (allocator rounding is not counted).
fn read_bounded_pptx_xml(
    zip: &mut PptxZip,
    path: &str,
    limit_u64: u64,
    kind: HardResourceLimitKind,
    complexity_limit: u64,
) -> Result<String, String> {
    const SCRATCH_BYTES: usize = 8 * 1024;
    let operation = zip.operation()?;
    let mut stream = operation.open_entry(path)?;
    let reporter = stream.limit_reporter()?;
    // Leave room for the EOF probe in a wasm32 Vec allocation.
    let limit_u64 = reporter
        .limit(kind, limit_u64)
        .min(MAX_WASM_LIMIT_WITH_PROBE);
    let complexity_limit =
        reporter.limit(HardResourceLimitKind::XmlDomComplexity, complexity_limit);
    let limit = usize::try_from(limit_u64)
        .map_err(|_| "PPTX XML ceiling does not fit this target".to_string())?;
    let retained_cap = limit
        .checked_add(1)
        .ok_or_else(|| "PPTX XML ceiling overflow".to_string())?;
    let mut bytes = Vec::with_capacity(retained_cap.min(SCRATCH_BYTES));
    let mut scratch = [0u8; SCRATCH_BYTES];
    while bytes.len() < retained_cap {
        let wanted = (retained_cap - bytes.len()).min(scratch.len());
        let count = stream
            .read(&mut scratch[..wanted])
            .map_err(|error| error.to_string())?;
        if count == 0 {
            break;
        }
        let required = bytes.len() + count;
        if required > bytes.capacity() {
            let doubled = bytes.capacity().saturating_mul(2).max(SCRATCH_BYTES);
            let next_capacity = required.max(doubled).min(retained_cap);
            bytes.reserve_exact(next_capacity - bytes.len());
        }
        // Requested capacity grows geometrically and retained payload is clamped
        // to limit+1 (the allocator may round capacity). At exactly `limit`, the
        // next loop iteration requests one byte, validating decoder EOF/CRC.
        bytes.extend_from_slice(&scratch[..count]);
    }
    if bytes.len() > limit {
        observe_clamped_limit(
            Some(&reporter),
            kind,
            Some(path),
            limit_u64,
            limit_u64 + 1,
            MAX_WASM_LIMIT_WITH_PROBE,
        )?;
        unreachable!("crossing a hard resource limit poisons and returns an error");
    }
    let xml = String::from_utf8(bytes)
        .map_err(|error| format!("ZIP entry is not valid UTF-8 ({path}): {error}"))?;
    if xml_dom_complexity_exceeds(&xml, complexity_limit) {
        reporter.observe_hard_limit(
            HardResourceLimitKind::XmlDomComplexity,
            Some(path),
            complexity_limit,
            complexity_limit.saturating_add(1),
        )?;
        unreachable!("crossing a hard resource limit poisons and returns an error");
    }
    Ok(xml)
}

/// Primary slide input is independently bounded because it is the indivisible
/// random-access producer unit.
pub(crate) fn read_primary_slide_xml(zip: &mut PptxZip, path: &str) -> Result<String, String> {
    read_bounded_pptx_xml(
        zip,
        path,
        pptx_slide_xml_limit(),
        HardResourceLimitKind::PptxSlideXmlBytes,
        pptx_internal_limits().slide_xml_dom_complexity,
    )
}

/// Presentation, relationship, theme, master, layout and comment-author XML
/// can be retained directly or amplified into shared parsed models. Bound them
/// before UTF-8, DOM and model allocation. The 16 MiB candidate is intentionally
/// conservative and awaits corpus calibration in M7; it is not a heap estimate.
fn read_pptx_dependency_xml(
    zip: &mut PptxZip,
    path: &str,
) -> Result<String, Box<dyn std::error::Error>> {
    read_bounded_pptx_xml(
        zip,
        path,
        pptx_internal_limits().shared_dependency_xml_bytes,
        HardResourceLimitKind::PptxSharedDependencyXmlBytes,
        pptx_internal_limits().xml_dom_complexity,
    )
    .map_err(Into::into)
}

pub(crate) fn read_zip_head(
    zip: &mut PptxZip,
    path: &str,
    max_bytes: usize,
) -> Result<Vec<u8>, String> {
    zip.operation()?.read_head(path, max_bytes)
}

// ===========================
//  Presentation parser
// ===========================

/// Test fixtures build packages through the public admission boundary, so each
/// synthetic ZIP must carry the OPC Media Types stream.
#[cfg(test)]
pub(crate) fn write_test_content_types<W: std::io::Write + std::io::Seek>(
    writer: &mut zip::ZipWriter<W>,
) {
    use std::io::Write;
    writer
        .start_file(
            ooxml_common::opc::CONTENT_TYPES_ITEM,
            zip::write::SimpleFileOptions::default(),
        )
        .expect("test fixture writes to an in-memory ZIP");
    writer
        .write_all(
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#,
        )
        .expect("test fixture writes to an in-memory ZIP");
}
