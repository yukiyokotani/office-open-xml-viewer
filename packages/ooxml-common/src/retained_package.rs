//! The package archive each format parser retains across its public calls.
//!
//! DOCX, XLSX and PPTX wrap one validated [`PackageSessionHandle`] and one
//! [`RetainedPackageOperation`] in the same way: open under a resource policy,
//! admit as an OOXML package, run a read or parse as one accounted operation,
//! and settle it. [`FormatPackage`] holds that protocol. A format adds its own
//! state (a cache, a worksheet policy) to the struct implementing the trait and
//! names only what differs: the format, the test compatibility operation, and
//! what happens when an operation starts.

use crate::opc;
use crate::package_session::{PackageOperation, PackageSessionHandle, RetainedPackageOperation};
use crate::resource::{OoxmlFormat, ResourceGovernor, ResourceUsage};

/// One owned, validated package session and its active operation, if any.
pub struct RetainedPackage {
    session: PackageSessionHandle,
    operation: RetainedPackageOperation,
}

impl RetainedPackage {
    pub fn session(&self) -> &PackageSessionHandle {
        &self.session
    }
}

/// DOCX, XLSX or PPTX adapter over one [`RetainedPackage`].
pub trait FormatPackage: Sized {
    const FORMAT: OoxmlFormat;

    /// Operation begun lazily by a read outside an explicit operation. Format
    /// crates set it only under their own `cfg(test)`, for focused parser tests
    /// that call a low-level helper directly; production reads without an
    /// operation are errors.
    const COMPATIBILITY_OPERATION: Option<&'static str>;

    fn from_retained(package: RetainedPackage) -> Self;
    fn retained(&self) -> &RetainedPackage;
    fn retained_mut(&mut self) -> &mut RetainedPackage;

    /// Called before every explicit operation is begun, even one that then
    /// fails to begin.
    fn operation_starting(&mut self) {}

    /// Open a ZIP container without OPC admission, tagging a failure with the
    /// container part name. Public document entry points use
    /// [`Self::open_package`] instead.
    fn open_container(
        data: Vec<u8>,
        max_archive_entry_bytes: Option<u64>,
        max_total_inflated_bytes: Option<u64>,
    ) -> Result<Self, String> {
        open_container_with_policy(
            data,
            max_archive_entry_bytes,
            max_total_inflated_bytes,
            None,
            None,
        )
    }

    /// Admit a public-boundary input as an OOXML package of this format.
    ///
    /// Fails closed with the [`opc`] not-OOXML envelope when the bytes are not
    /// a readable ZIP, the ZIP is not an OPC package, or the package lacks the
    /// format's main part. No placeholder model is produced for such input;
    /// damage inside an admitted package degrades per part in the parser.
    fn open_package(
        data: Vec<u8>,
        max_archive_entry_bytes: Option<u64>,
        max_total_inflated_bytes: Option<u64>,
        max_archive_entries: Option<u64>,
        internal_limit_scale: Option<u32>,
    ) -> Result<Self, String> {
        let package: Self = open_container_with_policy(
            data,
            max_archive_entry_bytes,
            max_total_inflated_bytes,
            max_archive_entries,
            internal_limit_scale,
        )
        .map_err(opc::container_open_error)?;
        opc::require_ooxml_package(package.retained().session(), Self::FORMAT)?;
        Ok(package)
    }

    /// Read one part of a container in a single operation named `operation`.
    fn extract_entry(
        data: &[u8],
        path: &str,
        max_archive_entry_bytes: Option<u64>,
        max_total_inflated_bytes: Option<u64>,
        operation: &str,
    ) -> Result<Vec<u8>, String> {
        let mut package = Self::open_container(
            data.to_vec(),
            max_archive_entry_bytes,
            max_total_inflated_bytes,
        )?;
        package.run_operation(operation, |package| read_zip_bytes(package, path))
    }

    fn begin_operation(&mut self, name: &str) -> Result<(), String> {
        self.operation_starting();
        let package = self.retained_mut();
        package.operation.begin(&package.session, name)
    }

    /// The active operation, or in tests [`Self::COMPATIBILITY_OPERATION`].
    fn operation(&mut self) -> Result<&PackageOperation, String> {
        let package = self.retained_mut();
        package
            .operation
            .operation(&package.session, Self::COMPATIBILITY_OPERATION)
    }

    /// The explicitly begun operation. Unlike [`Self::operation`], this never
    /// creates a compatibility operation.
    fn active_operation(&self) -> Result<&PackageOperation, String> {
        self.retained().operation.active()
    }

    fn has_active_operation(&self) -> bool {
        self.retained().operation.is_active()
    }

    fn operation_usage(&self) -> Option<ResourceUsage> {
        self.retained().operation.usage()
    }

    fn usage(&self) -> ResourceUsage {
        self.retained().session.usage()
    }

    fn finish_operation(&mut self) -> Result<(), String> {
        self.retained_mut().operation.finish()
    }

    fn cancel_operation(&mut self) {
        self.retained_mut().operation.cancel();
    }

    /// Commit or cancel the active operation according to `result`. A
    /// package-wide resource failure takes precedence over `result`.
    fn settle_operation<T>(&mut self, result: Result<T, String>) -> Result<T, String> {
        let package = self.retained_mut();
        package.operation.settle(&package.session, result)
    }

    /// Begin, run and settle one operation.
    fn run_operation<T>(
        &mut self,
        name: &str,
        run: impl FnOnce(&mut Self) -> Result<T, String>,
    ) -> Result<T, String> {
        self.begin_operation(name)?;
        let _resource_scope = self.operation()?.resource_scope()?;
        let result = run(self);
        self.settle_operation(result)
    }

    fn assert_healthy(&self) -> Result<(), String> {
        self.retained().session.assert_healthy()
    }

    /// Whether the package has a part equivalent to `path`. Consults only the
    /// central directory; nothing is inflated.
    fn index_for_name(&self, path: &str) -> Option<()> {
        self.retained().session.contains_entry(path).then_some(())
    }

    /// Stored ZIP item name of the part equivalent to `path` (ECMA-376 Part 2
    /// §6.2.2.3: ASCII case folding and percent-encoded unreserved
    /// characters), i.e. the entry's identity independent of name spelling.
    /// Consults only the central directory; nothing is inflated.
    fn entry_name(&self, path: &str) -> Option<String> {
        self.retained().session.entry_name(path)
    }
}

/// Format name in the operation-state error texts.
fn format_name(format: OoxmlFormat) -> &'static str {
    match format {
        OoxmlFormat::Docx => "docx",
        OoxmlFormat::Xlsx => "xlsx",
        OoxmlFormat::Pptx => "pptx",
    }
}

fn open_container_with_policy<P: FormatPackage>(
    data: Vec<u8>,
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
    max_archive_entries: Option<u64>,
    internal_limit_scale: Option<u32>,
) -> Result<P, String> {
    PackageSessionHandle::open_with_governor(
        data,
        ResourceGovernor::from_wasm_with_scale(
            P::FORMAT,
            max_archive_entry_bytes,
            max_total_inflated_bytes,
            max_archive_entries,
            internal_limit_scale,
        ),
    )
    .map(|session| {
        P::from_retained(RetainedPackage {
            session,
            operation: RetainedPackageOperation::new(format_name(P::FORMAT)),
        })
    })
    .map_err(crate::zip::tag_container_error)
}

pub fn read_zip_string<P: FormatPackage>(package: &mut P, path: &str) -> Result<String, String> {
    package.operation()?.read_string(path)
}

pub fn read_zip_bytes<P: FormatPackage>(package: &mut P, path: &str) -> Result<Vec<u8>, String> {
    package.operation()?.read_bytes(path)
}
