//! Small OPC packages embedded in BIFF records: the workbook theme (MS-XLS
//! 2.4.326) and a drawing shape's alternative DrawingML (MS-ODRAW 2.3.4.41
//! metroBlob). `what` names the package in every diagnostic.
use super::{u16_at, u32_at, unsupported};
use std::collections::BTreeSet;
pub(super) mod xml;

const R: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
// Resource policy, independent of the BIFF/OPC format limits.
pub(super) const MAX_ZIP_BYTES: usize = 4 * 1024 * 1024;
pub(super) const MAX_ENTRIES: usize = 64;
pub(super) const MAX_PART_BYTES: usize = 256 * 1024;
const MAX_EXPANDED_BYTES: u64 = 2 * 1024 * 1024;

pub(super) type Archive<'a> = zip::ZipArchive<ooxml_common::zip::PackageReader<&'a [u8]>>;

/// Open a validated embedded package: one EOCD-terminated directory with no
/// prefix, safe and unique part names, bounded entry sizes.
pub(super) fn open<'a>(bytes: &'a [u8], what: &str) -> Result<Archive<'a>, String> {
    let (entries, end) = preflight(bytes, what)?;
    // Preflight proved the directory ends at its EOCD with no prefix, so
    // open at offset 0 rather than letting the reader scan for signatures.
    let config = zip::read::Config {
        archive_offset: zip::read::ArchiveOffset::Known(0),
    };
    // Index through the validated footer and directory only (shared
    // `IndexView` rules), then read entries from the real bytes.
    let directory_start = u32_at(bytes, end + 16)? as usize;
    let view =
        ooxml_common::zip::IndexView::for_validated_directory(bytes, directory_start, end, &[]);
    let (reader, indexing) = ooxml_common::zip::PackageReader::with_view(bytes, view);
    let mut archive = zip::ZipArchive::with_config(config, reader)
        .map_err(|_| unsupported(format!("invalid {what} ZIP")))?;
    indexing.set(false);
    let mut names = BTreeSet::new();
    let mut total = 0u64;
    // Preflight excludes ZIP64/split declarations and caps the entry
    // count before ZIP allocation. Only directory consistency remains.
    if archive.len() != entries {
        return Err(unsupported(format!("ambiguous {what} ZIP entry table")));
    }
    for i in 0..archive.len() {
        let entry = archive
            .by_index_raw(i)
            .map_err(|_| unsupported(format!("invalid {what} ZIP entry")))?;
        if entry.is_dir() {
            continue;
        }
        total = total
            .checked_add(entry.size())
            .ok_or_else(|| crate::rejection::resource(format!("{what} size overflow")))?;
        if total > MAX_EXPANDED_BYTES || entry.size() > MAX_PART_BYTES as u64 {
            return Err(crate::rejection::resource(format!(
                "{what} ZIP retention budget exceeded"
            )));
        }
        if entry.encrypted() {
            return Err(crate::rejection::encryption(format!(
                "encrypted {what} ZIP entry"
            )));
        }
        let name = entry
            .name()
            .map_err(|_| unsupported(format!("invalid {what} ZIP entry")))?;
        if entry.is_symlink()
            || !names.insert(ooxml_common::rels::part_name_equivalence_key(&name))
            || (name != "[Content_Types].xml"
                && ooxml_common::rels::part_name_equivalence_key(&normalize("", &name, what)?)
                    != ooxml_common::rels::part_name_equivalence_key(&name))
        {
            return Err(unsupported(format!("unsafe or oversized {what} ZIP entry")));
        }
    }
    Ok(archive)
}

pub(super) fn part(
    archive: &mut Archive<'_>,
    name: &str,
    work_budget: &mut usize,
    what: &str,
) -> Result<Vec<u8>, String> {
    read_part(archive, name, work_budget, false, what)
}

/// `part`, also charging `work_budget` with the bytes the part inflates to,
/// before inflating it: a read that fails midway has paid for its output.
pub(super) fn charged_part(
    archive: &mut Archive<'_>,
    name: &str,
    work_budget: &mut usize,
    what: &str,
) -> Result<Vec<u8>, String> {
    read_part(archive, name, work_budget, true, what)
}

fn read_part(
    archive: &mut Archive<'_>,
    name: &str,
    work_budget: &mut usize,
    charge_output: bool,
    what: &str,
) -> Result<Vec<u8>, String> {
    let index = if name == "[Content_Types].xml" {
        archive.index_for_name(name)
    } else {
        crate::opc_part::entry_index(archive, name)
    }
    .ok_or_else(|| unsupported(format!("missing {what} part")))?;
    let mut entry = crate::opc_part::Entry::open(archive, index)?;
    let declared = entry.size();
    if declared > MAX_PART_BYTES as u64 {
        return Err(crate::rejection::resource(format!(
            "{what} part byte budget exceeded"
        )));
    }
    if charge_output {
        *work_budget = work_budget
            .checked_sub(declared as usize)
            .ok_or_else(|| crate::rejection::resource(format!("{what} work budget exceeded")))?;
    }
    let bytes = entry.read_to_end(work_budget, declared)?;
    if bytes.len() as u64 != declared {
        return Err(unsupported(format!("{what} inflated size mismatch")));
    }
    Ok(bytes)
}

/// The one internal target of the relationships in `root` whose type
/// `accepts`, resolved against `source`.
pub(super) fn relationship(
    root: &xml::Node,
    source: &str,
    accepts: impl Fn(&str) -> bool,
    what: &str,
) -> Result<String, String> {
    if root.ns != R || root.name != "Relationships" {
        return Err(unsupported(format!("invalid {what} relationships")));
    }
    let mut target = None;
    let mut ids = BTreeSet::new();
    for item in &root.children {
        if item.ns != R || item.name != "Relationship" {
            continue;
        }
        let id = item
            .attrs
            .get("Id")
            .ok_or_else(|| unsupported(format!("missing {what} relationship id")))?;
        if id.is_empty() || !ids.insert(id) {
            return Err(unsupported(format!("duplicate {what} relationship id")));
        }
        let typ = item.attrs.get("Type").map(String::as_str).unwrap_or("");
        if !accepts(typ) {
            continue;
        }
        if target.is_some()
            || item
                .attrs
                .get("TargetMode")
                .is_some_and(|m| m != "Internal")
        {
            return Err(unsupported(format!(
                "ambiguous or external {what} relationship"
            )));
        }
        target = Some(normalize(
            source,
            item.attrs
                .get("Target")
                .ok_or_else(|| unsupported(format!("missing {what} relationship target")))?,
            what,
        )?);
    }
    target.ok_or_else(|| unsupported(format!("missing {what} relationship")))
}

pub(super) fn normalize(source: &str, target: &str, what: &str) -> Result<String, String> {
    // Embedded packages are OPC packages. Apply the same source-part
    // resolution as ordinary OOXML relationships.
    ooxml_common::rels::resolve_part_name(source, target)
        .ok_or_else(|| unsupported(format!("unsupported {what} part URI")))
}

/// Validate the embedded package's footer and directory; returns the entry
/// count and the EOCD offset.
pub(super) fn preflight(bytes: &[u8], what: &str) -> Result<(usize, usize), String> {
    if bytes.len() > MAX_ZIP_BYTES {
        return Err(crate::rejection::resource(format!(
            "{what} ZIP byte budget exceeded"
        )));
    }
    if bytes.len() < 22 {
        return Err(unsupported(format!("truncated {what} ZIP")));
    }
    // Bound entry-table allocation before invoking the ZIP reader. ZIP64,
    // split archives and trailing data are outside this small embedded subset.
    let end = (bytes.len().saturating_sub(65557)..=bytes.len() - 22)
        .rev()
        .find(|&i| {
            bytes[i..].starts_with(b"PK\x05\x06")
                && u16_at(bytes, i + 20).is_ok_and(|n| i + 22 + usize::from(n) == bytes.len())
        })
        .ok_or_else(|| unsupported(format!("missing {what} ZIP directory")))?;
    let count = usize::from(u16_at(bytes, end + 10)?);
    if count > MAX_ENTRIES {
        return Err(crate::rejection::resource(format!(
            "{what} ZIP entry budget exceeded"
        )));
    }
    if u16_at(bytes, end + 4)? != 0
        || u16_at(bytes, end + 6)? != 0
        || usize::from(u16_at(bytes, end + 8)?) != count
        || u32_at(bytes, end + 12)? as u64 + u32_at(bytes, end + 16)? as u64 != end as u64
    {
        return Err(unsupported(format!("unsupported {what} ZIP directory")));
    }
    Ok((count, end))
}

/// Test fixture: a deflated ZIP of the given parts, as Office stores an
/// embedded package.
#[cfg(test)]
pub(super) fn test_zip(parts: &[(&str, String)]) -> Vec<u8> {
    use std::io::Write;
    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated)
        .unix_permissions(0o644);
    for (name, body) in parts {
        writer.start_file(*name, options).unwrap();
        writer.write_all(body.as_bytes()).unwrap();
    }
    writer.finish().unwrap().into_inner()
}
