//! Package-level admission of an OOXML document (ECMA-376 Part 2, OPC).
//!
//! A byte stream is an OOXML document only when all of the following hold:
//!
//! 1. it is a readable ZIP archive (Part 2 §7.3, ZIP physical mapping);
//! 2. the ZIP carries the Media Types stream `[Content_Types].xml`
//!    (Part 2 §7.2.3.1 requires it for every non-MIME physical format, and
//!    §7.3.7 fixes its ZIP item name);
//! 3. the format's main part (the `officeDocument` relationship target) is
//!    present.
//!
//! Failing any of these is a whole-input rejection, not a degraded document:
//! such input is not an OOXML package, so there is no document to degrade, and
//! a placeholder would fabricate page/sheet/slide geometry that the input never
//! declared (library policy). Damage *inside* an admitted package
//! (a malformed part, a broken slide) is a different class and stays the
//! caller's per-part degradation concern.
//!
//! The format parsers address the main part by its conventional name
//! ([`main_part_name`]). OPC does not reserve that name: the package
//! relationship of type `officeDocument` identifies the part, and producers do
//! write other names (`word/document2.xml`). When no part has the conventional
//! name, admission resolves the relationship from `/_rels/.rels` and lets the
//! conventional names of the main part and of its relationships part stand for
//! the ones it finds, so every by-path read reaches them.
//!
//! Library policy: the target must have an XML media type, so that a binary
//! workbook (`xl/workbook.bin`) is still not an OOXML document, and must be in
//! the conventional folder, since the parsers resolve the main part's relative
//! targets against its conventional name (§6.5.3.4 resolves them against the
//! source part). Any other package is rejected instead of producing an empty
//! document. A package that has a part with the conventional name does not read
//! `/_rels/.rels`.
//!
//! The main part is matched under part-name equivalence (§6.2.2.3), as every
//! part read is; the Media Types stream is a ZIP item, not a part, so it is
//! matched by its exact §7.3.7 item name. The interleaved Media Types
//! form (`[Content_Types].xml/[n].piece`, §7.3.7) is not readable by any
//! parser and is likewise rejected.
//!
//! The rejection crosses the WASM boundary as a string with
//! [`NOT_OOXML_PREFIX`]; the TypeScript layer reconstructs it as
//! `OoxmlError('not-ooxml')`. Resource-limit envelopes are never rewritten.

use crate::content_types::PackageContentTypes;
use crate::package_session::PackageSessionHandle;
use crate::rels::{
    find_internal_rel_target_by_types, part_name_equivalence_key, relationship_part_path,
    resolve_part_name,
};
use crate::resource::OoxmlFormat;

/// Machine-readable envelope for a package that is not an OOXML document.
/// Must stay in sync with `NOT_OOXML_PREFIX` in `packages/core/src/worker/error-wire.ts`.
pub const NOT_OOXML_PREFIX: &str = "OOXML_NOT_OOXML:";

const RESOURCE_LIMIT_PREFIX: &str = "OOXML_RESOURCE_LIMIT:";

/// OPC Media Types stream item name (ECMA-376 Part 2 §7.3.7).
pub const CONTENT_TYPES_ITEM: &str = "[Content_Types].xml";

/// Package relationships part (ECMA-376 Part 2 §6.5.2.2).
const PACKAGE_RELATIONSHIPS_PART: &str = "_rels/.rels";

/// Relationship type of the main part (ECMA-376 Part 1 §11.3.10, §12.3.23 and
/// §13.3.6), in the Transitional and Strict (ISO/IEC 29500) forms.
const OFFICE_DOCUMENT_RELATIONSHIP_TYPES: &[&str] = &[
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
];

/// Conventional main part read by each format parser.
pub fn main_part_name(format: OoxmlFormat) -> &'static str {
    match format {
        OoxmlFormat::Docx => "word/document.xml",
        OoxmlFormat::Xlsx => "xl/workbook.xml",
        OoxmlFormat::Pptx => "ppt/presentation.xml",
    }
}

fn not_ooxml(detail: impl std::fmt::Display) -> String {
    format!("{NOT_OOXML_PREFIX}{detail}")
}

/// Whether `error` is the [`NOT_OOXML_PREFIX`] envelope.
pub fn is_not_ooxml_error(error: &str) -> bool {
    error.starts_with(NOT_OOXML_PREFIX)
}

/// Map a ZIP container open failure to the not-OOXML envelope. A resource-limit
/// envelope is a policy decision about a possibly valid package and passes
/// through unchanged.
pub fn container_open_error(error: String) -> String {
    if error.starts_with(RESOURCE_LIMIT_PREFIX) || is_not_ooxml_error(&error) {
        error
    } else {
        not_ooxml(format!("the input is not a readable ZIP package: {error}"))
    }
}

/// Require an opened ZIP to be an OPC package containing the format's main part.
pub fn require_ooxml_package(
    package: &PackageSessionHandle,
    format: OoxmlFormat,
) -> Result<(), String> {
    if !package.contains_exact_entry(CONTENT_TYPES_ITEM) {
        return Err(not_ooxml(format!(
            "the ZIP archive is not an OPC package (missing {CONTENT_TYPES_ITEM})"
        )));
    }
    let main_part = main_part_name(format);
    if !package.contains_entry(main_part) {
        let Some(target) = related_main_part(package, main_part)? else {
            return Err(not_ooxml(format!(
                "the OPC package has no main document part ({main_part})"
            )));
        };
        package.alias_entry(main_part, &target);
        package.alias_entry(
            &relationship_part_path(main_part),
            &relationship_part_path(&target),
        );
    }
    Ok(())
}

/// The part the package relationship of type `officeDocument` names, when the
/// package has it in the folder of `main_part` with an XML media type. A
/// package relationships part or Media Types stream that is absent or
/// unreadable names no main part; only a resource failure is an error.
fn related_main_part(
    package: &PackageSessionHandle,
    main_part: &str,
) -> Result<Option<String>, String> {
    if !package.contains_entry(PACKAGE_RELATIONSHIPS_PART) {
        return Ok(None);
    }
    let items = package.run_operation("package-relationships", |operation| {
        Ok((
            operation.read_string(PACKAGE_RELATIONSHIPS_PART)?,
            operation.read_string(CONTENT_TYPES_ITEM)?,
        ))
    });
    package.assert_healthy()?;
    let Ok((rels_xml, content_types_xml)) = items else {
        return Ok(None);
    };
    let folder = |name: &str| {
        let key = part_name_equivalence_key(name);
        key.rsplit_once('/').map(|(folder, _)| folder.to_string())
    };
    let is_xml = |name: &str| {
        PackageContentTypes::parse(&content_types_xml)
            .and_then(|types| types.for_part(name).map(|media| media.ends_with("+xml")))
            .unwrap_or(false)
    };
    Ok(crate::depth::parse_guarded(&rels_xml)
        .ok()
        .and_then(|rels| {
            find_internal_rel_target_by_types(&rels, OFFICE_DOCUMENT_RELATIONSHIP_TYPES)
        })
        // The source of a package relationship is the package root.
        .and_then(|target| resolve_part_name("/", &target))
        .filter(|target| {
            folder(target) == folder(main_part) && package.contains_entry(target) && is_xml(target)
        }))
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    fn zip_with(entries: &[&str]) -> Vec<u8> {
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for name in entries {
            writer
                .start_file(*name, zip::write::SimpleFileOptions::default())
                .unwrap();
            writer.write_all(b"<x/>").unwrap();
        }
        writer.finish().unwrap().into_inner()
    }

    fn admit(entries: &[&str], format: OoxmlFormat) -> Result<(), String> {
        let package =
            PackageSessionHandle::open(zip_with(entries), format, None, None, None).unwrap();
        require_ooxml_package(&package, format)
    }

    #[test]
    fn admits_each_format_main_part_and_rejects_the_rest() {
        for format in [OoxmlFormat::Docx, OoxmlFormat::Xlsx, OoxmlFormat::Pptx] {
            let main = main_part_name(format);
            assert_eq!(admit(&[CONTENT_TYPES_ITEM, main], format), Ok(()));
            let missing_main = admit(&[CONTENT_TYPES_ITEM, "_rels/.rels"], format).unwrap_err();
            assert!(is_not_ooxml_error(&missing_main), "{missing_main}");
            assert!(missing_main.contains(main), "{missing_main}");
            let not_opc = admit(&[main], format).unwrap_err();
            assert!(is_not_ooxml_error(&not_opc), "{not_opc}");
            assert!(not_opc.contains(CONTENT_TYPES_ITEM), "{not_opc}");
        }
    }

    #[test]
    fn main_part_uses_part_name_equivalence_but_media_types_stream_is_exact() {
        assert_eq!(
            admit(
                &[CONTENT_TYPES_ITEM, "Word/Document.XML"],
                OoxmlFormat::Docx
            ),
            Ok(())
        );
        let lowercase_types = admit(
            &["[content_types].xml", "word/document.xml"],
            OoxmlFormat::Docx,
        )
        .unwrap_err();
        assert!(is_not_ooxml_error(&lowercase_types), "{lowercase_types}");
    }

    /// A package whose root relationships part holds `relationship`, with one
    /// part per name; every part's content is its own name.
    fn related_package(relationship: &str, parts: &[&str]) -> PackageSessionHandle {
        let rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationship}</Relationships>"#
        );
        let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
            <Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>
        </Types>"#;
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default();
        for (name, content) in [
            (CONTENT_TYPES_ITEM, types),
            (PACKAGE_RELATIONSHIPS_PART, &rels),
        ]
        .into_iter()
        .chain(parts.iter().map(|name| (*name, *name)))
        {
            writer.start_file(name, options).unwrap();
            writer.write_all(content.as_bytes()).unwrap();
        }
        let bytes = writer.finish().unwrap().into_inner();
        PackageSessionHandle::open(bytes, OoxmlFormat::Docx, None, None, None).unwrap()
    }

    fn main_part_relationship(relationship_type: &str, target: &str) -> String {
        format!(r#"<Relationship Id="rId1" Type="{relationship_type}" Target="{target}"/>"#)
    }

    /// Part 2 §6.5: the `officeDocument` package relationship names the main
    /// part, whatever its part name.
    #[test]
    fn main_part_with_another_name_is_read_through_the_package_relationship() {
        for relationship_type in OFFICE_DOCUMENT_RELATIONSHIP_TYPES {
            for target in ["word/document2.xml", "/word/document2.xml"] {
                let package = related_package(
                    &main_part_relationship(relationship_type, target),
                    &["word/document2.xml", "word/_rels/document2.xml.rels"],
                );
                require_ooxml_package(&package, OoxmlFormat::Docx).unwrap();
                let read = |path: &str| {
                    package
                        .run_operation("test", |operation| operation.read_string(path))
                        .unwrap()
                };
                assert_eq!(read("word/document.xml"), "word/document2.xml");
                assert_eq!(
                    read("word/_rels/document.xml.rels"),
                    "word/_rels/document2.xml.rels"
                );
            }
        }
    }

    #[test]
    fn package_without_a_readable_main_part_relationship_is_rejected() {
        let [transitional, _] = OFFICE_DOCUMENT_RELATIONSHIP_TYPES else {
            unreachable!()
        };
        for (relationship, part) in [
            // The relationship names no part of the package.
            (
                main_part_relationship(transitional, "word/missing.xml"),
                "word/document2.xml",
            ),
            // Relative targets would resolve against the wrong folder.
            (
                main_part_relationship(transitional, "other/document.xml"),
                "other/document.xml",
            ),
            // The main part of a binary package is not XML.
            (
                main_part_relationship(transitional, "word/document2.bin"),
                "word/document2.bin",
            ),
            // Another relationship type does not name the main part.
            (
                main_part_relationship("urn:other", "word/document2.xml"),
                "word/document2.xml",
            ),
            ("<malformed".to_string(), "word/document2.xml"),
        ] {
            let package = related_package(&relationship, &[part]);
            let error = require_ooxml_package(&package, OoxmlFormat::Docx).unwrap_err();
            assert!(is_not_ooxml_error(&error), "{relationship}: {error}");
        }
    }

    #[test]
    fn container_errors_preserve_resource_envelopes() {
        let resource = format!("{RESOURCE_LIMIT_PREFIX}{{}}");
        assert_eq!(container_open_error(resource.clone()), resource);
        assert!(is_not_ooxml_error(&container_open_error(
            "(zip container): bad".to_string()
        )));
    }
}
