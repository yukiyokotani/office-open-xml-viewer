//! Bounded passive metadata XML. No DTDs, PIs, entities or external resolution.
use crate::xls::unsupported;
use quick_xml::{
    events::Event,
    name::{PrefixDeclaration, ResolveResult},
    NsReader, XmlVersion,
};
use std::collections::BTreeMap;

pub(in crate::xls) struct Node {
    pub ns: String,
    pub name: String,
    pub attrs: BTreeMap<String, String>,
    pub children: Vec<Node>,
}

fn xml_character(c: char) -> bool {
    matches!(c as u32, 9 | 10 | 13 | 0x20..=0xd7ff | 0xe000..=0xfffd | 0x10000..=0x10ffff)
}

/// Retained strings one part may hold. An inherited namespace URI can be
/// copied into many nodes even in a small input. Bound retained strings
/// before copying; event limits bound node and collection overhead
/// separately. This is resource policy, not XML syntax.
const MAX_RETAINED_STRINGS: usize = 2 * 1024 * 1024;

fn charge(remaining: &mut usize, size: usize, what: &str) -> Result<(), String> {
    *remaining = remaining.checked_sub(size).ok_or_else(|| {
        crate::rejection::resource(format!("{what} XML retained string budget exceeded"))
    })?;
    Ok(())
}

/// Element tree of a theme part, whose elements carry no text.
pub(in crate::xls) fn parse(bytes: &[u8]) -> Result<Node, String> {
    parse_with(
        bytes,
        false,
        false,
        "BIFF theme",
        &mut MAX_RETAINED_STRINGS.clone(),
    )
}

/// Element tree of a part whose elements carry no text, `what` naming it in
/// diagnostics; retained strings and name resolution are charged to the
/// caller's `strings` (`parse_with`).
pub(in crate::xls) fn parse_labelled(
    bytes: &[u8],
    what: &str,
    strings: &mut usize,
) -> Result<Node, String> {
    parse_with(bytes, false, true, what, strings)
}

/// Element tree of a part whose element text is not read (a shape's
/// alternative DrawingML): character data, CDATA and the predefined or
/// character references in it are checked and skipped, not retained.
/// Retained strings and name resolution are charged to `strings`, which the
/// caller shares between parts.
pub(in crate::xls) fn parse_skipping_text(
    bytes: &[u8],
    what: &str,
    strings: &mut usize,
) -> Result<Node, String> {
    parse_with(bytes, true, true, what, strings)
}

fn parse_with(
    bytes: &[u8],
    skip_text: bool,
    metered: bool,
    what: &str,
    string_budget: &mut usize,
) -> Result<Node, String> {
    if bytes.len() > super::MAX_PART_BYTES {
        return Err(crate::rejection::resource(format!(
            "{what} XML byte budget exceeded"
        )));
    }
    let text =
        std::str::from_utf8(bytes).map_err(|_| unsupported(format!("{what} XML must be UTF-8")))?;
    if !text.chars().all(xml_character) {
        return Err(unsupported(format!("invalid {what} XML character")));
    }
    let mut reader = NsReader::from_reader(bytes);
    reader.config_mut().expand_empty_elements = true;
    reader.config_mut().check_end_names = true;
    let mut stack = Vec::<Node>::new();
    let mut root = None;
    let mut declaration = false;
    // Namespace declarations of each open element, weighed by their prefix
    // bytes plus one, and their sum: the bindings in scope, whose prefixes the
    // reader scans and compares to resolve each name. Where the caller shares
    // `string_budget` between parts (`metered`), each element, attribute and
    // end tag resolved is charged to it at that cost.
    let mut scopes = Vec::<usize>::new();
    let mut bindings = 0usize;
    // Resource policy: cap parser work and retained metadata tree, not just ZIP size.
    for _ in 0..20_000 {
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|_| unsupported(format!("invalid {what} XML")))?;
        if matches!(ns, ResolveResult::Unknown(_)) {
            return Err(unsupported(format!("unbound {what} XML prefix")));
        }
        match event {
            Event::Start(element) => {
                if metered {
                    let declared = element
                        .attributes()
                        .with_checks(false)
                        .flatten()
                        .filter_map(|a| match a.key.as_namespace_binding()? {
                            PrefixDeclaration::Default => Some(1),
                            PrefixDeclaration::Named(prefix) => Some(prefix.len() + 1),
                        })
                        .sum::<usize>();
                    scopes.push(declared);
                    bindings += declared;
                    charge(string_budget, bindings.max(1), what)?;
                }
                // Implementation tree ceiling, independent of XML well-formedness.
                if stack.len() >= 32 {
                    return Err(crate::rejection::resource(format!(
                        "{what} XML depth budget exceeded"
                    )));
                }
                if stack.is_empty() && root.is_some() {
                    return Err(unsupported(format!("{what} XML root violation")));
                }
                let uri = match ns {
                    ResolveResult::Bound(n) => {
                        charge(string_budget, n.as_ref().len(), what)?;
                        String::from_utf8_lossy(n.as_ref()).into_owned()
                    }
                    _ => String::new(),
                };
                let mut attrs = BTreeMap::new();
                for (i, attribute) in element.attributes().enumerate() {
                    if i >= 64 {
                        return Err(crate::rejection::resource(format!(
                            "{what} XML attribute budget exceeded"
                        )));
                    }
                    let attribute = attribute
                        .map_err(|_| unsupported(format!("invalid {what} XML attribute")))?;
                    // Only unqualified attributes are meaningful to this projection.
                    if metered {
                        charge(string_budget, bindings.max(1), what)?;
                    }
                    let (attribute_ns, local) = reader.resolver().resolve_attribute(attribute.key);
                    if matches!(attribute_ns, ResolveResult::Unknown(_)) {
                        return Err(unsupported(format!("unbound {what} attribute prefix")));
                    }
                    let value = attribute
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                        .map_err(|_| unsupported(format!("invalid {what} XML attribute value")))?;
                    if !value.chars().all(xml_character) {
                        return Err(unsupported(format!(
                            "invalid {what} XML character reference"
                        )));
                    }
                    if !matches!(attribute_ns, ResolveResult::Unbound) {
                        continue;
                    }
                    charge(string_budget, local.as_ref().len(), what)?;
                    charge(string_budget, value.len(), what)?;
                    attrs.insert(
                        String::from_utf8_lossy(local.as_ref()).into_owned(),
                        value.into_owned(),
                    );
                }
                charge(string_budget, element.local_name().as_ref().len(), what)?;
                stack.push(Node {
                    ns: uri,
                    name: String::from_utf8_lossy(element.local_name().as_ref()).into_owned(),
                    attrs,
                    children: vec![],
                });
            }
            Event::End(_) => {
                if metered {
                    charge(string_budget, bindings.max(1), what)?;
                    bindings -= scopes.pop().unwrap_or(0);
                }
                let node = stack
                    .pop()
                    .ok_or_else(|| unsupported(format!("unmatched {what} XML end")))?;
                if let Some(parent) = stack.last_mut() {
                    parent.children.push(node);
                } else {
                    root = Some(node);
                }
            }
            Event::Text(t) if t.iter().all(u8::is_ascii_whitespace) => {}
            // XML 1.0 2.4: character data never contains "]]>".
            Event::Text(t)
                if skip_text && !stack.is_empty() && !t.windows(3).any(|w| w == b"]]>") => {}
            Event::CData(_) if skip_text && !stack.is_empty() => {}
            Event::GeneralRef(r)
                if skip_text
                    && !stack.is_empty()
                    && (matches!(&*r as &[u8], b"amp" | b"lt" | b"gt" | b"quot" | b"apos")
                        || r.resolve_char_ref()
                            .is_ok_and(|c| c.is_some_and(xml_character))) => {}
            Event::Comment(_) => {}
            Event::Decl(d) if !declaration && stack.is_empty() && root.is_none() => {
                declaration = true;
                if d.version()
                    .map_err(|_| unsupported(format!("invalid {what} XML declaration")))?
                    .as_ref()
                    != b"1.0"
                    || d.encoding()
                        .transpose()
                        .map_err(|_| unsupported(format!("invalid {what} encoding")))?
                        .is_some_and(|e| !e.eq_ignore_ascii_case(b"UTF-8"))
                {
                    return Err(unsupported(format!("unsupported {what} XML declaration")));
                }
            }
            Event::Eof if stack.is_empty() => {
                return root.ok_or_else(|| unsupported(format!("empty {what} XML")))
            }
            _ => {
                return Err(unsupported(format!(
                    "unsupported or incomplete {what} XML content"
                )))
            }
        }
    }
    Err(crate::rejection::resource(format!(
        "{what} XML event budget exceeded"
    )))
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn rejects_active_entities_malformed_roots_and_namespace_spoofing() {
        for xml in [
            "<!DOCTYPE x [<!ENTITY y SYSTEM 'file:///private'>]><x/>",
            "<?execute test?><x/>",
            "<x>&unknown;</x>",
            "<x/><y/>",
            "<x>",
            "<x a='1' a='2'/>",
            "<x p:a='1'/>",
            "<p:x/>",
            "<x>content</x>",
            "<x a='&#1;'/>",
            "<x>\u{0001}</x>",
        ] {
            assert!(parse(xml.as_bytes()).is_err(), "{xml}");
        }
        let normal =
            parse(b"<p:x xmlns:p='urn:test' a='A&amp;B' xmlns:q='urn:q' q:a='ignored'/>").unwrap();
        assert_eq!(normal.attrs.get("a").unwrap(), "A&B");
    }
    #[test]
    fn charges_each_shared_resolution_at_the_declarations_in_scope() {
        let cost = |declarations: usize, attributes: usize| {
            let xmlns: String = (0..declarations)
                .map(|i| format!(" xmlns:p{i}=\"urn:{i}\""))
                .collect();
            let attrs: String = (0..attributes).map(|i| format!(" a{i}=\"\"")).collect();
            let xml = format!("<x{xmlns}><y{attrs}/></x>");
            let mut budget = usize::MAX;
            parse_skipping_text(xml.as_bytes(), "test", &mut budget).unwrap();
            usize::MAX - budget
        };
        // Resolving the attributes costs the declarations in scope each.
        assert!(cost(60, 60) - cost(60, 0) >= 60 * 60);
        assert!(cost(1, 60) - cost(1, 0) < 60 * 60);
        // Longer prefixes cost more to compare.
        let long = |length: usize| {
            let xmlns: String = (0..20)
                .map(|i| format!(" xmlns:{}{i}=\"urn:{i}\"", "p".repeat(length)))
                .collect();
            let attrs: String = (0..60).map(|i| format!(" a{i}=\"\"")).collect();
            let mut budget = usize::MAX;
            parse_skipping_text(
                format!("<x{xmlns}><y{attrs}/></x>").as_bytes(),
                "test",
                &mut budget,
            )
            .unwrap();
            usize::MAX - budget
        };
        assert!(long(200) - long(1) >= 60 * 20 * 199);
        // A declaration leaves scope with its element: siblings that each
        // declare one cost a few units apiece, not the declarations so far.
        let siblings: String = (0..3000)
            .map(|i| format!("<y xmlns:p{i}=\"urn:{i}\"/>"))
            .collect();
        let mut budget = usize::MAX;
        parse_skipping_text(format!("<x>{siblings}</x>").as_bytes(), "test", &mut budget).unwrap();
        assert!(usize::MAX - budget < 3000 * 32);
        // End tags are charged too, and the strict metered path (relationship
        // parts) is charged as the shape path is.
        let nested = |depth: usize| {
            let xmlns: String = (0..30)
                .map(|i| format!(" xmlns:p{i}=\"urn:{i}\""))
                .collect();
            format!(
                "<x{xmlns}>{}{}</x>",
                "<y>".repeat(depth),
                "</y>".repeat(depth)
            )
        };
        let strict = |xml: String| {
            let mut budget = usize::MAX;
            parse_labelled(xml.as_bytes(), "test", &mut budget).unwrap();
            usize::MAX - budget
        };
        assert!(strict(nested(20)) - strict(nested(0)) >= 2 * 20 * 30);
        let mut budget = 100;
        assert!(parse_skipping_text(
            format!(
                "<x{}/>",
                (0..60)
                    .map(|i| format!(" xmlns:p{i}=\"u\""))
                    .collect::<String>()
            )
            .as_bytes(),
            "test",
            &mut budget,
        )
        .err()
        .is_some_and(|e| e.starts_with("LEGACY_RESOURCE_LIMIT:")));
    }

    #[test]
    fn skips_element_text_only_where_asked() {
        let xml = "<x a='1'><y>t&amp;&#x41;<![CDATA[c]]></y> <z/></x>";
        assert!(parse(xml.as_bytes()).is_err());
        let tree = parse_skipping_text(xml.as_bytes(), "test", &mut usize::MAX.clone()).unwrap();
        assert_eq!(tree.children.len(), 2);
        assert!(tree.children[0].children.is_empty());
        // Skipping text admits nothing else.
        for xml in [
            "<x>&unknown;</x>",
            "<x>&#1;</x>",
            "<!DOCTYPE x [<!ENTITY y 'z'>]><x>&y;</x>",
            "<?execute test?><x/>",
            "text<x/>",
            "<x/>text",
            "<x>",
            "<x>a]]>b</x>",
        ] {
            assert!(
                parse_skipping_text(xml.as_bytes(), "test", &mut usize::MAX.clone()).is_err(),
                "{xml}"
            );
        }
    }

    #[test]
    fn bounds_depth_attributes_and_event_fanout() {
        assert!(
            parse(format!("{}{}", "<x>".repeat(33), "</x>".repeat(33)).as_bytes())
                .err()
                .unwrap()
                .starts_with("LEGACY_RESOURCE_LIMIT:")
        );
        assert!(parse(
            format!(
                "<x {}/>",
                (0..65)
                    .map(|i| format!("a{i}='x'"))
                    .collect::<Vec<_>>()
                    .join(" ")
            )
            .as_bytes()
        )
        .is_err());
        assert!(parse(format!("<x>{}</x>", "<y/>".repeat(10_000)).as_bytes()).is_err());
    }

    #[test]
    fn bounds_expansion_of_inherited_namespace_strings() {
        let xml = format!(
            "<x xmlns='urn:{}'>{}</x>",
            "n".repeat(32_000),
            "<y/>".repeat(100)
        );
        assert!(xml.len() < super::super::MAX_PART_BYTES);
        assert!(parse(xml.as_bytes()).is_err());
    }
}
