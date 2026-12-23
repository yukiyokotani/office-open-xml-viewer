//! The XLSX package: one validated session, its operation and its worksheet policy.

use crate::workbook::STYLES_PART;
use crate::worksheet_resource_policy::WorksheetResourcePolicy;
use ooxml_common::resource::OoxmlFormat;
use ooxml_common::retained_package::{FormatPackage, RetainedPackage};
#[cfg(test)]
use std::io::Cursor;

/// XLSX-owned adapter over one validated package session.
///
/// All reads belonging to one public parser call share the same logical
/// [`PackageOperation`]. This keeps operation accounting stable across workbook
/// dependencies, worksheet pulls, ancillary parts, and repeat reads. Focused
/// parser tests that call a low-level helper directly receive a lazily-created
/// compatibility operation with the same bounded reader semantics.
pub(crate) struct XlsxZip {
    package: RetainedPackage,
    /// Per-archive worksheet policy. It starts as the default and is never
    /// module-global.
    worksheet_policy: WorksheetResourcePolicy,
    /// Set when the policy is configured or when the first operation is
    /// attempted. After that, the policy is immutable.
    worksheet_policy_locked: bool,
    /// The workbook's Styles part, set when the workbook is read. `None` for a
    /// workbook without one.
    pub(crate) styles_part: Option<String>,
}

impl FormatPackage for XlsxZip {
    const FORMAT: OoxmlFormat = OoxmlFormat::Xlsx;
    #[cfg(test)]
    const COMPATIBILITY_OPERATION: Option<&'static str> = Some("xlsx-parser-compat");
    #[cfg(not(test))]
    const COMPATIBILITY_OPERATION: Option<&'static str> = None;

    fn from_retained(package: RetainedPackage) -> Self {
        Self {
            package,
            worksheet_policy: WorksheetResourcePolicy::default(),
            worksheet_policy_locked: false,
            styles_part: Some(STYLES_PART.to_owned()),
        }
    }

    fn retained(&self) -> &RetainedPackage {
        &self.package
    }

    fn retained_mut(&mut self) -> &mut RetainedPackage {
        &mut self.package
    }

    fn operation_starting(&mut self) {
        // The first attempted operation freezes the worksheet policy, even if
        // the operation itself then fails to start.
        self.worksheet_policy_locked = true;
    }
}

impl XlsxZip {
    #[cfg(test)]
    pub(crate) fn new(source: Cursor<Vec<u8>>) -> Result<Self, String> {
        open_zip(source.into_inner())
    }

    /// Configure the worksheet policy once, after admission and before any
    /// operation. Later calls are refused, including attempts to reconfigure.
    /// Operations are still allowed after configuration.
    pub(crate) fn configure_worksheet_policy(
        &mut self,
        policy: WorksheetResourcePolicy,
    ) -> Result<(), String> {
        if self.worksheet_policy_locked {
            return Err(
                "worksheet resource policy is immutable: it was already configured or an archive operation has started"
                    .to_string(),
            );
        }
        self.worksheet_policy = policy;
        self.worksheet_policy_locked = true;
        Ok(())
    }

    pub(crate) fn worksheet_policy(&self) -> WorksheetResourcePolicy {
        self.worksheet_policy
    }

    pub(crate) fn entry_paths(&self) -> Vec<String> {
        self.package.session().entry_paths()
    }
}

pub(crate) fn read_zip_string_head(
    archive: &mut XlsxZip,
    path: &str,
    max_bytes: usize,
) -> Result<String, String> {
    let mut bytes = archive.operation()?.read_head(path, max_bytes)?;
    match std::str::from_utf8(&bytes) {
        Ok(text) => Ok(text.to_owned()),
        Err(error) if error.error_len().is_none() => {
            bytes.truncate(error.valid_up_to());
            Ok(String::from_utf8(bytes).expect("validated UTF-8 prefix"))
        }
        Err(error) => Err(format!("ZIP entry is not valid UTF-8 ({path}): {error}")),
    }
}

/// Open a ZIP container without admitting it as an OPC package.
#[cfg(test)]
pub(crate) fn open_zip(data: Vec<u8>) -> Result<XlsxZip, String> {
    XlsxZip::open_container(data, None, None)
}

/// Test fixtures reach the public admission boundary, so each synthetic ZIP
/// must carry the OPC Media Types stream.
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

/// Read only the first `max_bytes` of a ZIP entry as text. Used to probe the
/// top of a worksheet (its `<sheetPr>`) without inflating the whole sheet.
/// Lossy UTF-8 keeps a multibyte character split at the cut from erroring; the
/// region we care about (`<sheetPr><tabColor>`) is pure ASCII near the start.
pub(crate) fn read_zip_entry_head(
    archive: &mut XlsxZip,
    name: &str,
    max_bytes: u64,
) -> Result<String, String> {
    let max_bytes = usize::try_from(max_bytes).unwrap_or(usize::MAX);
    read_zip_string_head(archive, name, max_bytes)
}
