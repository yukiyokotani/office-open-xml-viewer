//! Persistent, format-neutral resource policy and accounting for one OOXML
//! package session. ZIP readers report observations here; they do not interpret
//! public options or own poisoning/error serialization.

use serde::Serialize;
use std::cell::RefCell;
use std::collections::HashMap;
use std::rc::Rc;

// The generated hard central-directory ceiling is a conservative browser-safety
// budget for footer/index input plus retained filename bytes; it is deliberately
// not an exact accounting of allocator heap use.
include!("resource-policy.generated.rs");

#[derive(Clone, Copy, Debug, Serialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "lowercase")]
pub enum OoxmlFormat {
    Docx,
    Xlsx,
    Pptx,
}

#[derive(Clone)]
pub struct ResourceGovernor(Rc<RefCell<GovernorState>>);

#[derive(Clone, Copy)]
struct ResourcePolicy {
    public_entry: Option<u64>,
    public_total: Option<u64>,
    public_entries: Option<u64>,
    internal_limit_scale: u32,
}

struct GovernorState {
    format: OoxmlFormat,
    policy: ResourcePolicy,
    operation: String,
    scoped_operation_id: Option<u64>,
    usage: ResourceUsage,
    // Central-directory identity, not a display path: duplicate ZIP names must
    // not accidentally share accounting state.
    max_actual_by_part: HashMap<usize, u64>,
    next_operation_id: u64,
    operations: HashMap<u64, LogicalOperationState>,
    hard_limit_totals: HashMap<HardResourceLimitKind, u64>,
    retained_instance_bytes: HashMap<(HardResourceLimitKind, String, String), u64>,
    /// Repeatable parser work charged to the outermost active scope of this
    /// governor (see [`charge_scope_work`]). Nested scopes keep accumulating.
    scope_work: HashMap<HardResourceLimitKind, u64>,
    first_error: Option<String>,
}

struct LogicalOperationState {
    name: String,
    inflated_bytes: u64,
    /// Work ledger kept across every bounded pull of this logical operation.
    scope_work: HashMap<HardResourceLimitKind, u64>,
}

/// Opaque identity for a logical operation whose accounting survives multiple
/// bounded protocol pulls.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct ResourceOperation(u64);

#[derive(Clone, Copy, Debug, Default, Serialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct ResourceUsage {
    pub archive_entry_count: u64,
    pub declared_inflated_bytes: u64,
    pub largest_inflated_entry_bytes: u64,
    pub distinct_inflated_bytes: u64,
    pub operation_inflated_bytes: u64,
}

/// Closed vocabulary for non-configurable parser/model safety ceilings.
/// Format parsers choose a semantic kind; this shared layer owns its stable
/// wire discriminants so stage/resource/metric strings cannot drift.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum HardResourceLimitKind {
    ArchiveEntryDeclaredBytes,
    ArchiveEntryInflatedBytes,
    ArchiveTotalInflatedBytes,
    ArchiveEntries,
    ArchiveCentralDirectoryBytes,
    XmlEventBytes,
    XmlContextBytes,
    XmlNamespaceDeclarations,
    XmlNestingDepth,
    DocxBodyBlockXmlBytes,
    DocxBodyChunkJsonBytes,
    DocxBootstrapJsonBytes,
    DocxRetainedModelJsonBytes,
    DocxMarkdownBytes,
    PptxSlideXmlBytes,
    PptxSlideJsonBytes,
    PptxSharedDependencyXmlBytes,
    XmlDomComplexity,
    ImageEffectWork,
    EmbeddedFontBytes,
    ActivePackageOperations,
    ActiveEntryReaders,
    FinalizedPackageOperations,
    ChartexAllocationElements,
    ChartexAllocationBytes,
    ChartexRepresentationBytes,
    ChartCachePoints,
    NumberingMarkerBytes,
    XlsxMarkdownBytes,
    ChartStyleFormats,
    ChartCustomNumberFormats,
    ChartNumberFormatBytes,
    PptxSharedDependencyProjectionBytes,
    PptxSharedCacheEntries,
    PptxSharedCacheProjectionBytes,
    PptxBootstrapSlides,
    PptxBootstrapProjectionBytes,
    PptxBootstrapJsonBytes,
    PptxMarkdownBytes,
    PptxMaterializedSlideJsonBytes,
    WorksheetRowProjectionBytes,
    WorksheetShellProjectionBytes,
    WorksheetModelRows,
    WorksheetModelCells,
    WorksheetCellContentOwnedUtf8Bytes,
    WorksheetJsonBytes,
    WorksheetCacheRows,
    WorksheetCacheCells,
    WorksheetReferenceCells,
    WorksheetReferenceRepresentationCells,
    WorksheetReferenceStringBytes,
    WorksheetReferenceIndexCells,
    WorksheetReferenceIndexStringBytes,
    ThemeStyleReparseBytes,
    DocxStyleInheritanceDepth,
    DocxComplexFieldDepth,
}

impl HardResourceLimitKind {
    const fn wire_fields(self) -> (&'static str, &'static str, &'static str, bool) {
        match self {
            Self::ArchiveEntryDeclaredBytes => (
                "container",
                "archive-entry",
                "declared-inflated-bytes",
                true,
            ),
            Self::ArchiveEntryInflatedBytes => (
                "decompression",
                "archive-entry",
                "actual-inflated-bytes",
                true,
            ),
            Self::ArchiveTotalInflatedBytes => {
                ("decompression", "archive", "distinct-inflated-bytes", true)
            }
            Self::ArchiveEntries => ("container", "archive", "entry-count", true),
            Self::ArchiveCentralDirectoryBytes => {
                ("container", "archive", "central-directory-bytes", true)
            }
            Self::XmlEventBytes => ("parsing", "xml-event", "bytes", true),
            Self::XmlContextBytes => ("parsing", "xml-context", "bytes", true),
            Self::XmlNamespaceDeclarations => ("parsing", "xml-context", "declarations", true),
            Self::XmlNestingDepth => ("parsing", "xml-tree", "depth", false),
            Self::WorksheetReferenceCells => ("parsing", "worksheet-reference", "cells", true),
            Self::WorksheetReferenceRepresentationCells => {
                ("parsing", "worksheet-reference", "cells", false)
            }
            Self::WorksheetReferenceStringBytes => {
                ("parsing", "worksheet-reference", "bytes", true)
            }
            Self::WorksheetReferenceIndexCells => {
                ("parsing", "worksheet-reference-index", "cells", true)
            }
            Self::WorksheetReferenceIndexStringBytes => {
                ("parsing", "worksheet-reference-index", "bytes", true)
            }
            Self::DocxBodyBlockXmlBytes => ("parsing", "docx-body-block-xml", "bytes", true),
            Self::DocxBodyChunkJsonBytes => {
                ("serialization", "docx-body-chunk-json", "bytes", true)
            }
            Self::DocxBootstrapJsonBytes => ("serialization", "docx-bootstrap-json", "bytes", true),
            Self::DocxRetainedModelJsonBytes => {
                ("serialization", "docx-retained-model-json", "bytes", true)
            }
            Self::DocxMarkdownBytes => ("serialization", "docx-markdown", "bytes", true),
            Self::PptxSlideXmlBytes => ("parsing", "pptx-slide-xml", "bytes", true),
            Self::PptxSlideJsonBytes => ("serialization", "pptx-slide-json", "bytes", true),
            Self::PptxSharedDependencyXmlBytes => {
                ("parsing", "pptx-shared-dependency-xml", "bytes", true)
            }
            Self::ChartexAllocationElements => ("parsing", "chartex-allocation", "elements", true),
            Self::ChartexAllocationBytes => ("parsing", "chartex-allocation", "bytes", true),
            Self::ChartexRepresentationBytes => ("parsing", "chartex-allocation", "bytes", false),
            Self::ChartCachePoints => ("parsing", "chart-cache", "points", true),
            Self::NumberingMarkerBytes => ("parsing", "numbering-marker", "bytes", true),
            Self::XlsxMarkdownBytes => ("serialization", "xlsx-markdown", "bytes", true),
            Self::ChartStyleFormats => ("parsing", "chart-style-formats", "entries", true),
            Self::ChartCustomNumberFormats => {
                ("parsing", "chart-custom-number-formats", "entries", true)
            }
            Self::ChartNumberFormatBytes => ("parsing", "chart-number-format-bytes", "bytes", true),
            Self::XmlDomComplexity => ("parsing", "xml-dom", "complexity-units", true),
            Self::EmbeddedFontBytes => ("parsing", "embedded-font", "bytes", true),
            Self::ActivePackageOperations => ("parsing", "package-session", "operations", true),
            Self::ActiveEntryReaders => ("parsing", "package-session", "entry-readers", true),
            Self::FinalizedPackageOperations => {
                ("parsing", "package-session", "retained-operations", true)
            }
            Self::ImageEffectWork => ("parsing", "image-effect", "work", true),
            Self::PptxSharedDependencyProjectionBytes => {
                ("parsing", "pptx-shared-dependency", "projected-bytes", true)
            }
            Self::PptxSharedCacheEntries => ("parsing", "pptx-shared-cache", "entries", true),
            Self::PptxSharedCacheProjectionBytes => {
                ("parsing", "pptx-shared-cache", "projected-bytes", true)
            }
            Self::PptxBootstrapSlides => ("parsing", "pptx-bootstrap", "slides", true),
            Self::PptxBootstrapProjectionBytes => {
                ("parsing", "pptx-bootstrap", "projected-bytes", true)
            }
            Self::PptxBootstrapJsonBytes => ("serialization", "pptx-bootstrap-json", "bytes", true),
            Self::PptxMarkdownBytes => ("serialization", "pptx-markdown", "bytes", true),
            Self::PptxMaterializedSlideJsonBytes => (
                "serialization",
                "pptx-materialized-slides",
                "projected-json-bytes",
                true,
            ),
            Self::WorksheetRowProjectionBytes => {
                ("parsing", "worksheet-row", "projected-bytes", true)
            }
            Self::WorksheetShellProjectionBytes => {
                ("parsing", "worksheet-shell", "projected-bytes", true)
            }
            Self::WorksheetModelRows => ("parsing", "worksheet-model", "rows", false),
            Self::WorksheetModelCells => ("parsing", "worksheet-model", "cells", false),
            Self::WorksheetCellContentOwnedUtf8Bytes => (
                "parsing",
                "worksheet-cell-content",
                "owned-utf8-bytes",
                false,
            ),
            Self::WorksheetJsonBytes => ("serialization", "worksheet-json", "bytes", true),
            Self::WorksheetCacheRows => ("parsing", "worksheet-cache", "rows", false),
            Self::WorksheetCacheCells => ("parsing", "worksheet-cache", "cells", false),
            Self::ThemeStyleReparseBytes => ("parsing", "theme-style-reparse", "bytes", true),
            Self::DocxStyleInheritanceDepth => ("parsing", "style-inheritance", "depth", false),
            Self::DocxComplexFieldDepth => ("parsing", "complex-field", "depth", false),
        }
    }
}

/// Keep limits representable by both wasm32 and the JavaScript wire format.
pub(crate) const MAX_SCALED_INTERNAL_LIMIT: u64 = u32::MAX as u64;

/// A wasm32 Vec/String capacity with one byte left for a crossing probe.
pub const MAX_WASM_LIMIT_WITH_PROBE: u64 = i32::MAX as u64 - 1;

fn scale_internal_limit(base: u64, scale: u32) -> u64 {
    base.saturating_mul(u64::from(scale))
        .min(MAX_SCALED_INTERNAL_LIMIT)
}

impl HardResourceLimitKind {
    pub fn effective(self, base: u64, scale: u32) -> u64 {
        if self.wire_fields().3 {
            scale_internal_limit(base, scale)
        } else {
            base
        }
    }

    /// Resolve a ceiling inside a synchronous parser operation. Pure native
    /// helpers outside a package scope use the standard policy.
    pub fn limit_usize(self, base: usize) -> usize {
        // Vec/String byte counts require isize capacity. Keep room for any
        // limit-plus-one read used to prove a crossing on wasm32.
        self.limit(base as u64).min(MAX_WASM_LIMIT_WITH_PROBE) as usize
    }

    pub fn limit(self, base: u64) -> u64 {
        self.effective(base, active_internal_limit_scale())
    }
}

pub fn active_internal_limit_scale() -> u32 {
    ACTIVE_GOVERNOR.with(|active| {
        active
            .borrow()
            .as_ref()
            .map_or(1, ResourceGovernor::internal_limit_scale)
    })
}

impl ResourceUsage {
    fn for_wire(self) -> Self {
        const JS_MAX_SAFE_INTEGER: u64 = 9_007_199_254_740_991;
        Self {
            archive_entry_count: self.archive_entry_count.min(JS_MAX_SAFE_INTEGER),
            declared_inflated_bytes: self.declared_inflated_bytes.min(JS_MAX_SAFE_INTEGER),
            largest_inflated_entry_bytes: self
                .largest_inflated_entry_bytes
                .min(JS_MAX_SAFE_INTEGER),
            distinct_inflated_bytes: self.distinct_inflated_bytes.min(JS_MAX_SAFE_INTEGER),
            operation_inflated_bytes: self.operation_inflated_bytes.min(JS_MAX_SAFE_INTEGER),
        }
    }
}

#[derive(Serialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
struct ResourceLimitEnvelope<'a> {
    code: &'static str,
    details: ResourceLimitDetails<'a>,
}

#[derive(Serialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
struct ResourceLimitDetails<'a> {
    stage: &'static str,
    violation: ResourceViolation<'a>,
}

#[derive(Serialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
struct ResourceViolation<'a> {
    format: OoxmlFormat,
    operation: &'a str,
    resource: &'static str,
    metric: &'static str,
    #[serde(skip_serializing_if = "Option::is_none")]
    part: Option<&'a str>,
    limit: u64,
    observed: u64,
    configurable: bool,
    scalable: bool,
    usage: ResourceUsage,
}

struct LimitCrossing<'a> {
    stage: &'static str,
    resource: &'static str,
    metric: &'static str,
    part: Option<&'a str>,
    limit: u64,
    observed: u64,
    configurable: bool,
    scalable: bool,
}

thread_local! {
    static ACTIVE_GOVERNOR: RefCell<Option<ResourceGovernor>> = const { RefCell::new(None) };
}

/// Dynamic routing scope for legacy ZIP helper call sites. The durable state is
/// owned by [`ResourceGovernor`], not this thread-local slot.
#[must_use = "binding the scope keeps the package governor active"]
pub struct ResourceScope {
    governor: ResourceGovernor,
    previous_active: Option<ResourceGovernor>,
    previous_operation: String,
    previous_logical_operation_id: Option<u64>,
    previous_operation_bytes: u64,
    restore_parent_operation: bool,
    logical_operation_id: Option<u64>,
    /// Outer scope's work ledger, restored when this outermost scope ends.
    previous_scope_work: Option<HashMap<HardResourceLimitKind, u64>>,
}

impl Drop for ResourceScope {
    fn drop(&mut self) {
        {
            let mut state = self.governor.0.borrow_mut();
            if let Some(id) = self.logical_operation_id {
                let inflated_bytes = state.usage.operation_inflated_bytes;
                let work = state.scope_work.clone();
                if let Some(operation) = state.operations.get_mut(&id) {
                    operation.inflated_bytes = inflated_bytes;
                    operation.scope_work = work;
                }
            }
            if self.restore_parent_operation {
                state.operation = std::mem::take(&mut self.previous_operation);
                // A nested entry read may have charged the same logical
                // operation. Restore its latest ledger, never a stale snapshot.
                state.usage.operation_inflated_bytes = self
                    .previous_logical_operation_id
                    .and_then(|id| state.operations.get(&id).map(|op| op.inflated_bytes))
                    .unwrap_or(self.previous_operation_bytes);
            }
            state.scoped_operation_id = self.previous_logical_operation_id;
            if let Some(previous) = self.previous_scope_work.take() {
                // Resume the enclosing logical operation's latest ledger, never
                // a stale snapshot; otherwise restore the enclosing plain one.
                state.scope_work = self
                    .previous_logical_operation_id
                    .and_then(|id| state.operations.get(&id))
                    .map(|operation| operation.scope_work.clone())
                    .unwrap_or(previous);
            }
        }
        ACTIVE_GOVERNOR.with(|active| {
            *active.borrow_mut() = self.previous_active.take();
        });
    }
}

impl ResourceScope {
    pub fn resource_limit_error(&self) -> Option<String> {
        self.governor.first_error()
    }
}

impl ResourceGovernor {
    /// Construct a browser policy from the normalized WASM scalar ABI.
    ///
    /// `None` means an older/native caller omitted the value and receives the
    /// standard default. `Some(0)` is the explicit public `null` sentinel and
    /// disables that configurable limit while retaining hard safety ceilings.
    pub fn from_wasm(
        format: OoxmlFormat,
        max_archive_entry_bytes: Option<u64>,
        max_total_inflated_bytes: Option<u64>,
        max_archive_entries: Option<u64>,
    ) -> Self {
        Self::from_wasm_with_scale(
            format,
            max_archive_entry_bytes,
            max_total_inflated_bytes,
            max_archive_entries,
            None,
        )
    }

    pub fn from_wasm_with_scale(
        format: OoxmlFormat,
        max_archive_entry_bytes: Option<u64>,
        max_total_inflated_bytes: Option<u64>,
        max_archive_entries: Option<u64>,
        internal_limit_scale: Option<u32>,
    ) -> Self {
        fn decode(value: Option<u64>, standard: u64) -> Option<u64> {
            match value {
                None => Some(standard),
                Some(0) => None,
                Some(value) => Some(value),
            }
        }
        Self(Rc::new(RefCell::new(GovernorState {
            format,
            policy: ResourcePolicy {
                public_entry: decode(max_archive_entry_bytes, STANDARD_MAX_ARCHIVE_ENTRY_BYTES),
                public_total: decode(max_total_inflated_bytes, STANDARD_MAX_TOTAL_INFLATED_BYTES),
                public_entries: decode(max_archive_entries, STANDARD_MAX_ARCHIVE_ENTRIES),
                internal_limit_scale: internal_limit_scale.unwrap_or(1).clamp(1, 1024),
            },
            operation: "open".to_string(),
            scoped_operation_id: None,
            usage: ResourceUsage::default(),
            max_actual_by_part: HashMap::new(),
            next_operation_id: 1,
            operations: HashMap::new(),
            hard_limit_totals: HashMap::new(),
            retained_instance_bytes: HashMap::new(),
            scope_work: HashMap::new(),
            first_error: None,
        })))
    }

    pub fn internal_limit_scale(&self) -> u32 {
        self.0.borrow().policy.internal_limit_scale
    }

    pub fn scope(&self, operation: impl Into<String>) -> ResourceScope {
        self.enter_scope(operation.into(), 0, None)
    }

    pub fn begin_operation(&self, name: impl Into<String>) -> ResourceOperation {
        let mut state = self.0.borrow_mut();
        let id = state.next_operation_id;
        state.next_operation_id = state.next_operation_id.saturating_add(1);
        state.operations.insert(
            id,
            LogicalOperationState {
                name: name.into(),
                inflated_bytes: 0,
                scope_work: HashMap::new(),
            },
        );
        ResourceOperation(id)
    }

    pub fn scope_operation(&self, operation: ResourceOperation) -> Result<ResourceScope, String> {
        let state = self.0.borrow();
        let logical = state
            .operations
            .get(&operation.0)
            .ok_or_else(|| "resource operation does not belong to this governor".to_string())?;
        let name = logical.name.clone();
        let inflated_bytes = if state.scoped_operation_id == Some(operation.0) {
            state.usage.operation_inflated_bytes
        } else {
            logical.inflated_bytes
        };
        drop(state);
        Ok(self.enter_scope(name, inflated_bytes, Some(operation.0)))
    }

    fn enter_scope(
        &self,
        operation: String,
        operation_inflated_bytes: u64,
        logical_operation_id: Option<u64>,
    ) -> ResourceScope {
        let mut state = self.0.borrow_mut();
        if let Some(id) = state.scoped_operation_id {
            let bytes = state.usage.operation_inflated_bytes;
            let work = state.scope_work.clone();
            if let Some(parent) = state.operations.get_mut(&id) {
                parent.inflated_bytes = bytes;
                parent.scope_work = work;
            }
        }
        let previous_logical_operation_id =
            std::mem::replace(&mut state.scoped_operation_id, logical_operation_id);
        let previous_operation = std::mem::replace(&mut state.operation, operation);
        let previous_operation_bytes = state.usage.operation_inflated_bytes;
        state.usage.operation_inflated_bytes = operation_inflated_bytes;
        drop(state);
        let previous_active =
            ACTIVE_GOVERNOR.with(|active| active.borrow_mut().replace(self.clone()));
        let restore_parent_operation = previous_active
            .as_ref()
            .is_some_and(|active| Rc::ptr_eq(&active.0, &self.0));
        // A logical operation resumes its own ledger across bounded pulls. A
        // nested plain scope (e.g. an entry read) keeps charging the enclosing
        // ledger; only an outermost plain scope starts a fresh one.
        let previous_scope_work = {
            let mut state = self.0.borrow_mut();
            let next = match logical_operation_id {
                Some(id) => Some(
                    state
                        .operations
                        .get(&id)
                        .map(|operation| operation.scope_work.clone())
                        .unwrap_or_default(),
                ),
                None if restore_parent_operation => None,
                None => Some(HashMap::new()),
            };
            next.map(|next| std::mem::replace(&mut state.scope_work, next))
        };
        ResourceScope {
            previous_scope_work,
            governor: self.clone(),
            previous_active,
            previous_operation,
            previous_logical_operation_id,
            previous_operation_bytes,
            restore_parent_operation,
            logical_operation_id,
        }
    }

    pub fn usage_for_operation(&self, operation: ResourceOperation) -> Option<ResourceUsage> {
        let state = self.0.borrow();
        let operation = state.operations.get(&operation.0)?;
        let mut usage = state.usage;
        usage.operation_inflated_bytes = operation.inflated_bytes;
        Some(usage)
    }

    /// Remove a completed logical operation from the live governor ledger.
    /// Callers that need a final checkpoint must capture it first.
    pub fn end_operation(&self, operation: ResourceOperation) {
        self.0.borrow_mut().operations.remove(&operation.0);
    }

    pub fn clear_operations(&self) {
        self.0.borrow_mut().operations.clear();
    }

    pub fn first_error(&self) -> Option<String> {
        self.0.borrow().first_error.clone()
    }

    pub fn usage(&self) -> ResourceUsage {
        self.0.borrow().usage
    }
}

pub(crate) fn active_governor() -> Option<ResourceGovernor> {
    ACTIVE_GOVERNOR.with(|active| active.borrow().clone())
}

fn effective_limit(public: Option<u64>, hard: u64) -> (u64, bool) {
    match public {
        Some(limit) if limit <= hard => (limit, true),
        _ => (hard, false),
    }
}

fn safe_part(path: &str) -> &str {
    let bytes = path.as_bytes();
    let windows_drive = bytes.len() >= 2 && bytes[0].is_ascii_alphabetic() && bytes[1] == b':';
    let safe = !path.is_empty()
        && path.len() <= 1024
        && !path.starts_with('/')
        && !path.starts_with('\\')
        && !path.contains('\\')
        && !path.contains('?')
        && !path.contains('#')
        && !path.contains("://")
        && !windows_drive
        && !path
            .split('/')
            .any(|segment| segment.is_empty() || segment == "." || segment == "..")
        && !path.chars().any(char::is_control);
    if safe {
        path
    } else {
        // Keep the required part discriminator without reflecting an unsafe
        // attacker-controlled address. This token satisfies the shared wire
        // contract's relative OPC-address grammar.
        "untrusted-archive-entry"
    }
}

impl GovernorState {
    fn fail(&mut self, crossing: LimitCrossing<'_>) -> String {
        if let Some(error) = &self.first_error {
            return error.clone();
        }
        let part = crossing.part.map(safe_part);
        let operation = self.operation.clone();
        let envelope = ResourceLimitEnvelope {
            code: "ooxml-resource-limit",
            details: ResourceLimitDetails {
                stage: crossing.stage,
                violation: ResourceViolation {
                    format: self.format,
                    operation: &operation,
                    resource: crossing.resource,
                    metric: crossing.metric,
                    part,
                    limit: crossing.limit,
                    // Keep every wire number exactly representable in JS and
                    // freeze known crossings at the first byte beyond the cap.
                    observed: crossing.observed.min(crossing.limit.saturating_add(1)),
                    configurable: crossing.configurable,
                    scalable: crossing.scalable && crossing.limit < MAX_SCALED_INTERNAL_LIMIT,
                    usage: self.usage.for_wire(),
                },
            },
        };
        let error = format!(
            "OOXML_RESOURCE_LIMIT:{}",
            crate::json_measurement::serialize_json_string(&envelope)
                .expect("resource-limit details serialize")
        );
        self.first_error = Some(error.clone());
        error
    }

    fn assert_healthy(&self) -> Result<(), String> {
        match &self.first_error {
            Some(error) => Err(error.clone()),
            None => Ok(()),
        }
    }
}

pub(crate) fn assert_healthy() -> Result<(), String> {
    let Some(governor) = active_governor() else {
        return Ok(());
    };
    let result = governor.0.borrow().assert_healthy();
    result
}

/// Retain archive metadata observations only for a selected ZIP candidate.
/// The inspection closure may use the archive metadata observers below,
/// which update usage and can latch a limit error.
pub(crate) fn try_archive_candidate<T>(
    inspect: impl FnOnce() -> Result<Option<T>, String>,
) -> Result<Option<T>, String> {
    let Some(governor) = active_governor() else {
        return inspect();
    };
    let (usage, first_error) = {
        let state = governor.0.borrow();
        (state.usage, state.first_error.clone())
    };
    let result = inspect();
    if !matches!(result, Ok(Some(_))) {
        let mut state = governor.0.borrow_mut();
        state.usage = usage;
        state.first_error = first_error;
    }
    result
}

pub(crate) fn observe_archive_metadata(
    entry_count: u64,
    declared_inflated_bytes: u64,
) -> Result<(), String> {
    let Some(governor) = active_governor() else {
        return Ok(());
    };
    let mut state = governor.0.borrow_mut();
    state.assert_healthy()?;
    state.usage.archive_entry_count = state.usage.archive_entry_count.max(entry_count);
    state.usage.declared_inflated_bytes = declared_inflated_bytes;
    if let Some(limit) = state.policy.public_entries {
        if entry_count > limit {
            return Err(state.fail(LimitCrossing {
                stage: "container",
                resource: "archive",
                metric: "entry-count",
                part: None,
                limit,
                observed: entry_count,
                configurable: true,
                scalable: false,
            }));
        }
    }
    let limit = HardResourceLimitKind::ArchiveEntries
        .effective(HARD_MAX_ARCHIVE_ENTRIES, state.policy.internal_limit_scale);
    if entry_count > limit {
        return Err(state.fail(LimitCrossing {
            stage: "container",
            resource: "archive",
            metric: "entry-count",
            part: None,
            limit,
            observed: entry_count,
            configurable: false,
            scalable: true,
        }));
    }
    Ok(())
}

/// Enforce the non-configurable aggregate ZIP-index metadata ceiling.
pub(crate) fn observe_archive_central_directory_bytes(observed: u64) -> Result<(), String> {
    let Some(governor) = active_governor() else {
        return Ok(());
    };
    let mut state = governor.0.borrow_mut();
    state.assert_healthy()?;
    let limit = HardResourceLimitKind::ArchiveCentralDirectoryBytes.effective(
        HARD_MAX_CENTRAL_DIRECTORY_BYTES,
        state.policy.internal_limit_scale,
    );
    if observed > limit {
        return Err(state.fail(LimitCrossing {
            stage: "container",
            resource: "archive",
            metric: "central-directory-bytes",
            part: None,
            limit,
            observed,
            configurable: false,
            scalable: true,
        }));
    }
    Ok(())
}

/// Latch a proven non-configurable parser/model ceiling crossing. Without an
/// active package scope this remains a no-op so pure native parser helpers can
/// still return their local structured error.
pub fn observe_hard_limit(
    kind: HardResourceLimitKind,
    part: Option<&str>,
    limit: u64,
    observed: u64,
) -> Result<(), String> {
    observe_limit(kind, part, limit, observed, LimitBehavior::Internal)
}

/// Latch a crossing of a finite public (caller-configurable) policy limit.
/// Identical lifecycle to `observe_hard_limit`; only the wire `configurable`
/// flag differs, telling callers that raising the public option can admit the
/// input. Callers must only use this when the public limit is the binding one
/// (i.e. not shadowed by a lower hard/representation ceiling).
pub fn observe_policy_limit(
    kind: HardResourceLimitKind,
    part: Option<&str>,
    limit: u64,
    observed: u64,
) -> Result<(), String> {
    observe_limit(kind, part, limit, observed, LimitBehavior::Public)
}

/// The binding ceiling determines what a caller can change. Representation
/// bounds remain fixed even when they share a metric with a scalable budget.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum LimitBehavior {
    Internal,
    Public,
    Representation,
}

impl LimitBehavior {
    fn for_internal_limit(limit: u64, representation_limit: u64) -> Self {
        if limit >= representation_limit {
            Self::Representation
        } else {
            Self::Internal
        }
    }
}

/// Report an already-clamped internal limit. At a tie the representation
/// ceiling binds too, so raising the policy scale cannot admit more.
pub fn observe_clamped_limit(
    reporter: Option<&crate::package_session::PackageLimitReporter>,
    kind: HardResourceLimitKind,
    part: Option<&str>,
    limit: u64,
    observed: u64,
    representation_limit: u64,
) -> Result<(), String> {
    let behavior = LimitBehavior::for_internal_limit(limit, representation_limit);
    if let Some(reporter) = reporter {
        reporter.observe_limit(kind, part, limit, observed, behavior)
    } else {
        observe_limit(kind, part, limit, observed, behavior)
    }
}

pub(crate) fn observe_limit(
    kind: HardResourceLimitKind,
    part: Option<&str>,
    limit: u64,
    observed: u64,
    behavior: LimitBehavior,
) -> Result<(), String> {
    if observed <= limit {
        return Ok(());
    }
    let Some(governor) = active_governor() else {
        return Ok(());
    };
    let mut state = governor.0.borrow_mut();
    state.assert_healthy()?;
    let (stage, resource, metric, scalable) = kind.wire_fields();
    Err(state.fail(LimitCrossing {
        stage,
        resource,
        metric,
        part,
        limit,
        observed,
        configurable: behavior == LimitBehavior::Public,
        scalable: scalable && behavior == LimitBehavior::Internal,
    }))
}

/// Charge actual parser work across a package session before allocating a
/// referenced effect recipe. Repeated pictures must not amplify a small XML
/// definition into unbounded model copies. The caller supplies the existing
/// image-effect work ceiling; this is resource policy, not an OOXML restriction.
pub(crate) fn charge_image_effect_work(units: u64, limit: u64) -> Result<(), String> {
    let Some(governor) = active_governor() else {
        return Ok(());
    };
    let mut state = governor.0.borrow_mut();
    state.assert_healthy()?;
    let kind = HardResourceLimitKind::ImageEffectWork;
    let limit = kind.effective(limit, state.policy.internal_limit_scale);
    let total = state.hard_limit_totals.entry(kind).or_default();
    *total = total.saturating_add(units);
    let observed = *total;
    if observed <= limit {
        return Ok(());
    }
    let (stage, resource, metric, scalable) = kind.wire_fields();
    Err(state.fail(LimitCrossing {
        stage,
        resource,
        metric,
        part: None,
        limit,
        observed,
        configurable: false,
        scalable,
    }))
}

/// Charge repeatable, non-retained parser work (for example re-parsing a
/// theme style-matrix entry for every reference) to the outermost active
/// scope. The budget bounds CPU for one operation; it is not an input-size
/// admission rule. Without an active scope this is a no-op.
pub fn charge_scope_work(
    kind: HardResourceLimitKind,
    limit: u64,
    amount: u64,
) -> Result<(), String> {
    let Some(governor) = active_governor() else {
        return Ok(());
    };
    let mut state = governor.0.borrow_mut();
    state.assert_healthy()?;
    let limit = kind.effective(limit, state.policy.internal_limit_scale);
    let total = state
        .scope_work
        .get(&kind)
        .copied()
        .unwrap_or(0)
        .saturating_add(amount);
    state.scope_work.insert(kind, total);
    if total <= limit {
        return Ok(());
    }
    let (stage, resource, metric, scalable) = kind.wire_fields();
    Err(state.fail(LimitCrossing {
        stage,
        resource,
        metric,
        part: None,
        limit,
        observed: total,
        configurable: false,
        scalable,
    }))
}

/// Retain one independently owned model instance for the package lifetime.
///
/// The key names both the source part and the concrete retention site. Repeated
/// parsing of the same site (for example XLSX cursor preview and final
/// materialization) observes only growth, while a second drawing that owns an
/// equal model has a distinct site and is charged independently.
pub fn retain_instance(
    kind: HardResourceLimitKind,
    source_part: &str,
    site: &str,
    limit: u64,
    bytes: u64,
) -> Result<(), String> {
    let Some(governor) = active_governor() else {
        return Ok(());
    };
    let mut state = governor.0.borrow_mut();
    state.assert_healthy()?;
    let limit = kind.effective(limit, state.policy.internal_limit_scale);
    // Raw package identifiers stay internal. Public ChartEx violations omit
    // them so filenames and relationship ids never cross the wire boundary.
    let key = (kind, source_part.to_owned(), site.to_owned());
    let old = state
        .retained_instance_bytes
        .get(&key)
        .copied()
        .unwrap_or(0);
    let retained = old.max(bytes);
    let total = state
        .hard_limit_totals
        .get(&kind)
        .copied()
        .unwrap_or(0)
        .saturating_add(retained.saturating_sub(old));
    state.retained_instance_bytes.insert(key, retained);
    state.hard_limit_totals.insert(kind, total);
    if total <= limit {
        return Ok(());
    }
    let (stage, resource, metric, scalable) = kind.wire_fields();
    Err(state.fail(LimitCrossing {
        stage,
        resource,
        metric,
        part: None,
        limit,
        observed: total,
        configurable: false,
        scalable,
    }))
}

/// Whether an entry of `declared` bytes, and then every entry of the package, can be
/// read without crossing a limit on inflated bytes. Valid entries have the size they
/// declare.
pub(crate) fn can_read_all(governor: &ResourceGovernor, declared: u64) -> bool {
    let state = governor.0.borrow();
    let (total, _) = effective_limit(
        state.policy.public_total,
        HardResourceLimitKind::ArchiveTotalInflatedBytes.effective(
            HARD_MAX_TOTAL_INFLATED_BYTES,
            state.policy.internal_limit_scale,
        ),
    );
    declared <= archive_entry_ceiling(state.policy).0
        && state.usage.declared_inflated_bytes <= total
}

fn archive_entry_ceiling(policy: ResourcePolicy) -> (u64, bool, bool) {
    let scaled = HardResourceLimitKind::ArchiveEntryDeclaredBytes
        .effective(HARD_MAX_ARCHIVE_ENTRY_BYTES, policy.internal_limit_scale);
    let (limit, configurable) =
        effective_limit(policy.public_entry, scaled.min(MAX_WASM_LIMIT_WITH_PROBE));
    (
        limit,
        configurable,
        !configurable
            && LimitBehavior::for_internal_limit(limit, MAX_WASM_LIMIT_WITH_PROBE)
                == LimitBehavior::Internal,
    )
}

pub(crate) fn read_allowance(
    part_id: usize,
    path: &str,
    declared_size: u64,
) -> Result<u64, String> {
    let Some(governor) = active_governor() else {
        return Ok(HARD_MAX_ARCHIVE_ENTRY_BYTES);
    };
    let mut state = governor.0.borrow_mut();
    state.assert_healthy()?;
    let (entry_limit, entry_configurable, entry_scalable) = archive_entry_ceiling(state.policy);
    if declared_size > entry_limit {
        return Err(state.fail(LimitCrossing {
            stage: "container",
            resource: "archive-entry",
            metric: "declared-inflated-bytes",
            part: Some(path),
            limit: entry_limit,
            observed: declared_size,
            configurable: entry_configurable,
            scalable: entry_scalable,
        }));
    }
    let old = state.max_actual_by_part.get(&part_id).copied().unwrap_or(0);
    let (total_limit, _) = effective_limit(
        state.policy.public_total,
        HardResourceLimitKind::ArchiveTotalInflatedBytes.effective(
            HARD_MAX_TOTAL_INFLATED_BYTES,
            state.policy.internal_limit_scale,
        ),
    );
    let total_allowance =
        old.saturating_add(total_limit.saturating_sub(state.usage.distinct_inflated_bytes));
    Ok(entry_limit.min(total_allowance))
}

pub(crate) fn observe_inflated(
    part_id: usize,
    path: &str,
    cumulative_for_read: u64,
    delivered_increment: u64,
) -> Result<(), String> {
    let Some(governor) = active_governor() else {
        return Ok(());
    };
    let mut state = governor.0.borrow_mut();
    state.assert_healthy()?;
    state.usage.operation_inflated_bytes = state
        .usage
        .operation_inflated_bytes
        .saturating_add(delivered_increment);

    let old = state.max_actual_by_part.get(&part_id).copied().unwrap_or(0);
    let next = old.max(cumulative_for_read);
    state.usage.largest_inflated_entry_bytes = state
        .usage
        .largest_inflated_entry_bytes
        .max(cumulative_for_read);
    let next_total = state
        .usage
        .distinct_inflated_bytes
        .saturating_add(next.saturating_sub(old));
    state.max_actual_by_part.insert(part_id, next);
    state.usage.distinct_inflated_bytes = next_total;

    let (entry_limit, entry_configurable, entry_scalable) = archive_entry_ceiling(state.policy);
    if cumulative_for_read > entry_limit {
        return Err(state.fail(LimitCrossing {
            stage: "decompression",
            resource: "archive-entry",
            metric: "actual-inflated-bytes",
            part: Some(path),
            limit: entry_limit,
            observed: cumulative_for_read,
            configurable: entry_configurable,
            scalable: entry_scalable,
        }));
    }
    let (total_limit, total_configurable) = effective_limit(
        state.policy.public_total,
        HardResourceLimitKind::ArchiveTotalInflatedBytes.effective(
            HARD_MAX_TOTAL_INFLATED_BYTES,
            state.policy.internal_limit_scale,
        ),
    );
    if next_total > total_limit {
        return Err(state.fail(LimitCrossing {
            stage: "decompression",
            resource: "archive",
            metric: "distinct-inflated-bytes",
            part: Some(path),
            limit: total_limit,
            observed: next_total,
            configurable: total_configurable,
            scalable: !total_configurable,
        }));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn internal_limit_scale_saturates_before_clamping() {
        assert_eq!(scale_internal_limit(u64::MAX, 1024), u32::MAX as u64);
    }

    #[test]
    fn saturated_archive_total_is_not_scalable() {
        let governor = ResourceGovernor::from_wasm_with_scale(
            OoxmlFormat::Docx,
            Some(0),
            Some(0),
            None,
            Some(4),
        );
        let _scope = governor.scope("open");
        // Simulate observed bytes from four distinct entries without allocating them.
        let entry_bytes = 1 << 30;
        for id in 0..3 {
            observe_inflated(id, "word/part.xml", entry_bytes, entry_bytes).unwrap();
        }
        let error = observe_inflated(3, "word/last.xml", entry_bytes, entry_bytes).unwrap_err();
        let envelope: serde_json::Value =
            serde_json::from_str(error.strip_prefix("OOXML_RESOURCE_LIMIT:").unwrap()).unwrap();
        let violation = &envelope["details"]["violation"];
        assert_eq!(violation["metric"], "distinct-inflated-bytes");
        assert_eq!(violation["limit"], u32::MAX);
        assert_eq!(violation["configurable"], false);
        assert_eq!(violation["scalable"], false);
    }

    #[test]
    fn generic_limit_is_scalable_only_below_the_representation_ceiling() {
        let kind = HardResourceLimitKind::XmlDomComplexity;
        for (scale, expected_limit, scalable) in [(3, 3 << 30, true), (4, u32::MAX as u64, false)] {
            let governor = ResourceGovernor::from_wasm_with_scale(
                OoxmlFormat::Docx,
                None,
                None,
                None,
                Some(scale),
            );
            let _scope = governor.scope("parse");
            let limit = kind.limit(1 << 30);
            let error = observe_hard_limit(kind, None, limit, limit + 1).unwrap_err();
            let envelope: serde_json::Value =
                serde_json::from_str(error.strip_prefix("OOXML_RESOURCE_LIMIT:").unwrap()).unwrap();
            let violation = &envelope["details"]["violation"];
            assert_eq!(violation["limit"], expected_limit);
            assert_eq!(violation["configurable"], false);
            assert_eq!(violation["scalable"], scalable);
        }
    }

    #[test]
    fn image_effect_work_accumulates_before_repeated_recipe_allocation() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Pptx, None, None, None);
        let _scope = governor.scope("parse");
        charge_image_effect_work(6, 10).unwrap();
        let error = charge_image_effect_work(5, 10).unwrap_err();
        let envelope: serde_json::Value =
            serde_json::from_str(error.strip_prefix("OOXML_RESOURCE_LIMIT:").unwrap()).unwrap();
        let violation = &envelope["details"]["violation"];
        assert_eq!(envelope["details"]["stage"], "parsing");
        assert_eq!(violation["resource"], "image-effect");
        assert_eq!(violation["metric"], "work");
        assert_eq!(violation["limit"], 10);
        assert_eq!(violation["observed"], 11);
        assert_eq!(violation["configurable"], false);
        assert!(charge_image_effect_work(0, 10).is_err());
    }

    #[test]
    fn zero_wire_value_disables_only_the_public_limit() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Docx, Some(0), Some(0), None);
        let state = governor.0.borrow();
        assert_eq!(state.policy.public_entry, None);
        assert_eq!(state.policy.public_total, None);
        assert_eq!(
            state.policy.public_entries,
            Some(STANDARD_MAX_ARCHIVE_ENTRIES)
        );
        assert_eq!(effective_limit(state.policy.public_entry, 10), (10, false));
    }

    #[test]
    fn entry_count_public_limit_is_typed_configurable_and_inclusive() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Docx, Some(0), Some(0), Some(2));
        let _scope = governor.scope("open");
        observe_archive_metadata(2, 0).unwrap();
        let error = observe_archive_metadata(3, 0).unwrap_err();
        let envelope: serde_json::Value =
            serde_json::from_str(error.strip_prefix("OOXML_RESOURCE_LIMIT:").unwrap()).unwrap();
        let violation = &envelope["details"]["violation"];
        assert_eq!(violation["metric"], "entry-count");
        assert_eq!(violation["limit"], 2);
        assert_eq!(violation["observed"], 3);
        assert_eq!(violation["configurable"], true);
        assert!(violation.get("part").is_none());
    }

    #[test]
    fn entry_count_reports_the_public_policy_before_the_hard_ceiling() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Docx, Some(0), Some(0), Some(2));
        let _scope = governor.scope("open");
        let error = observe_archive_metadata(HARD_MAX_ARCHIVE_ENTRIES + 1, 0).unwrap_err();
        let envelope: serde_json::Value =
            serde_json::from_str(error.strip_prefix("OOXML_RESOURCE_LIMIT:").unwrap()).unwrap();
        let violation = &envelope["details"]["violation"];
        assert_eq!(violation["limit"], 2);
        assert_eq!(violation["configurable"], true);
    }

    #[test]
    fn zero_wire_entry_count_disables_only_public_limit() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Xlsx, Some(0), Some(0), Some(0));
        let _scope = governor.scope("open");
        observe_archive_metadata(STANDARD_MAX_ARCHIVE_ENTRIES + 1, 0).unwrap();
        assert_eq!(governor.0.borrow().policy.public_entries, None);
    }

    #[test]
    fn nested_logical_scopes_preserve_charges_and_limit_error_usage() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Docx, None, None, None);
        let operation = governor.begin_operation("parse");
        {
            let _outer = governor.scope_operation(operation).unwrap();
            observe_inflated(0, "document.xml", 4, 4).unwrap();
            {
                let _entry = governor.scope_operation(operation).unwrap();
                observe_inflated(1, "styles.xml", 3, 3).unwrap();
            }
            let error =
                observe_hard_limit(HardResourceLimitKind::XmlNestingDepth, None, 1, 2).unwrap_err();
            let payload: serde_json::Value =
                serde_json::from_str(error.strip_prefix("OOXML_RESOURCE_LIMIT:").unwrap()).unwrap();
            assert_eq!(
                payload["details"]["violation"]["usage"]["operationInflatedBytes"],
                7
            );
        }
        assert_eq!(
            governor
                .usage_for_operation(operation)
                .unwrap()
                .operation_inflated_bytes,
            7
        );
    }

    #[test]
    fn scope_restores_outer_operation_but_retains_session_usage() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Xlsx, Some(100), Some(100), None);
        {
            let _outer = governor.scope("parse");
            observe_inflated(0, "xl/a.xml", 4, 4).unwrap();
            {
                let _inner = governor.scope("parse-sheet");
                observe_inflated(1, "xl/b.xml", 4, 4).unwrap();
            }
            assert_eq!(governor.0.borrow().operation, "parse");
        }
        assert_eq!(governor.usage().distinct_inflated_bytes, 8);
        assert_eq!(governor.usage().largest_inflated_entry_bytes, 4);
        assert_eq!(governor.usage().operation_inflated_bytes, 4);
    }

    #[test]
    fn completed_top_level_scope_retains_its_operation_usage() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Docx, Some(100), Some(100), None);
        {
            let _scope = governor.scope("parse");
            observe_inflated(0, "word/document.xml", 7, 7).unwrap();
        }
        assert_eq!(governor.0.borrow().operation, "parse");
        assert_eq!(governor.usage().operation_inflated_bytes, 7);

        {
            let _scope = governor.scope("markdown");
            observe_inflated(0, "word/document.xml", 7, 7).unwrap();
        }
        assert_eq!(governor.0.borrow().operation, "markdown");
        assert_eq!(governor.usage().operation_inflated_bytes, 7);
    }

    #[test]
    fn first_violation_poison_is_stable() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Pptx, Some(4), Some(20), None);
        let _scope = governor.scope("extract-image");
        let first = observe_inflated(0, "ppt/media/a.png", 5, 5).unwrap_err();
        let later = read_allowance(1, "ppt/media/b.png", 1).unwrap_err();
        assert_eq!(later, first);
        assert!(first.starts_with("OOXML_RESOURCE_LIMIT:"));
    }

    #[test]
    fn unsafe_part_names_use_the_wire_safe_redaction_token() {
        for unsafe_path in [
            "",
            "/word/document.xml",
            "../word/document.xml",
            "word/../document.xml",
            "word/./document.xml",
            "word//document.xml",
            "word\\document.xml",
            "C:/word/document.xml",
            "https://example.invalid/document.xml",
            "word/document.xml?query",
            "word/document.xml#fragment",
            "word/document.xml\nsecret",
        ] {
            assert_eq!(safe_part(unsafe_path), "untrusted-archive-entry");
        }
        let oversized = "a".repeat(1025);
        assert_eq!(safe_part(&oversized), "untrusted-archive-entry");
        assert_eq!(safe_part("word/document.xml"), "word/document.xml");

        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Docx, Some(4), Some(20), None);
        let _scope = governor.scope("parse");
        let first = observe_inflated(0, "../../private/document.xml", 5, 5).unwrap_err();
        let replay = read_allowance(1, "word/document.xml", 1).unwrap_err();
        assert_eq!(replay, first);
        let envelope: serde_json::Value =
            serde_json::from_str(first.strip_prefix("OOXML_RESOURCE_LIMIT:").unwrap()).unwrap();
        assert_eq!(
            envelope["details"]["violation"]["part"],
            "untrusted-archive-entry"
        );
    }

    #[test]
    fn hard_parser_limit_uses_closed_wire_discriminants_and_poisons() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Xlsx, None, None, None);
        let _scope = governor.scope("parse-sheet");
        observe_hard_limit(
            HardResourceLimitKind::WorksheetRowProjectionBytes,
            Some("xl/worksheets/sheet1.xml"),
            8,
            8,
        )
        .unwrap();
        let error = observe_hard_limit(
            HardResourceLimitKind::WorksheetRowProjectionBytes,
            Some("xl/worksheets/sheet1.xml"),
            8,
            9,
        )
        .unwrap_err();
        let json: serde_json::Value = serde_json::from_str(
            error
                .strip_prefix("OOXML_RESOURCE_LIMIT:")
                .expect("typed envelope prefix"),
        )
        .unwrap();
        let violation = &json["details"]["violation"];
        assert_eq!(json["details"]["stage"], "parsing");
        assert_eq!(violation["resource"], "worksheet-row");
        assert_eq!(violation["metric"], "projected-bytes");
        assert_eq!(violation["part"], "xl/worksheets/sheet1.xml");
        assert_eq!(violation["configurable"], false);
        assert_eq!(
            observe_hard_limit(HardResourceLimitKind::XmlEventBytes, None, 1, 2).unwrap_err(),
            error
        );
    }

    #[test]
    fn worksheet_json_limit_is_inclusive_and_crosses_at_plus_one() {
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Xlsx, Some(0), Some(0), None);
        let _scope = governor.scope("parse-sheet");
        observe_hard_limit(
            HardResourceLimitKind::WorksheetJsonBytes,
            Some("xl/worksheets/sheet1.xml"),
            64,
            64,
        )
        .unwrap();
        let error = observe_hard_limit(
            HardResourceLimitKind::WorksheetJsonBytes,
            Some("xl/worksheets/sheet1.xml"),
            64,
            65,
        )
        .unwrap_err();
        let envelope: serde_json::Value =
            serde_json::from_str(error.strip_prefix("OOXML_RESOURCE_LIMIT:").unwrap()).unwrap();
        assert_eq!(envelope["details"]["stage"], "serialization");
        assert_eq!(
            envelope["details"]["violation"]["resource"],
            "worksheet-json"
        );
        assert_eq!(envelope["details"]["violation"]["observed"], 65);
        assert_eq!(envelope["details"]["violation"]["configurable"], false);
    }
}
