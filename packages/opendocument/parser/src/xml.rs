//! XML access shared by the readers. Parts are parsed with roxmltree (no DTD,
//! no entity expansion; a bounded node count). Elements and attributes are
//! matched by namespace URI, never by prefix.

pub const NS_MANIFEST: &str = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
pub const NS_OFFICE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
pub const NS_STYLE: &str = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
pub const NS_TEXT: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
pub const NS_FO: &str = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
pub const NS_SVG: &str = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
pub const NS_TABLE: &str = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
pub const NS_DRAW: &str = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
pub const NS_XLINK: &str = "http://www.w3.org/1999/xlink";
pub const NS_XML: &str = "http://www.w3.org/XML/1998/namespace";
pub const NS_LOEXT: &str = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
pub const NS_OFFICEOOO: &str = "http://openoffice.org/2009/office";
pub const NS_DRAWOOO: &str = "http://openoffice.org/2010/draw";
pub const NS_CONFIG: &str = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";
/// LibreOffice's Word-interop fieldmarks (`field:fieldmark-start` et al.).
pub const NS_FIELD: &str = "urn:openoffice:names:experimental:ooo-ms-interop:xmlns:field:1.0";

/// Implementation bound on the nodes of one parsed part; the part's inflated
/// size is already bounded by the package governors.
pub const MAX_NODES_PER_PART: u32 = 8_000_000;

/// Implementation bound on the attributes (namespace declarations included)
/// of one element.
pub const MAX_ATTRIBUTES_PER_ELEMENT: usize = 256;
/// Implementation bound on the namespace declarations in scope at an element.
pub const MAX_NAMESPACES_IN_SCOPE: usize = 256;
/// Implementation bound on element nesting.
pub const MAX_XML_DEPTH: usize = 1024;
/// Implementation bounds on identifier lengths: a qualified element or
/// attribute name, and a declared namespace URI. The parser compares these
/// strings byte by byte, so their lengths weight its work.
pub const MAX_NAME_BYTES: usize = 1024;
pub const MAX_NAMESPACE_URI_BYTES: usize = 4096;
/// Implementation bound on one part's parsing work, in units of the DOM
/// parser's own costs: every attribute is checked against the element's
/// other attributes (a² per element), every element and attribute name is
/// resolved against (and declarations deduplicated with) the namespaces in
/// scope, and character data merged across adjacent CDATA sections is copied
/// again at each section. The name and namespace operations compare strings,
/// so they are weighted by one unit per 64 bytes of the longest qualified
/// name in the element plus the longest namespace binding declared so far.
/// An element that declares namespaces also checks each inherited binding
/// against those in scope ((n + 1)² per such element).
pub const MAX_XML_WORK: usize = 512 * 1024 * 1024;
/// Implementation bound on the DOM parser's up-front reservation: it reserves
/// one node per `<` byte and one attribute per `=` byte of the whole part.
pub const MAX_XML_RESERVATION_BYTES: usize = 256 * 1024 * 1024;
/// Upper estimate of the parser's per-node and per-attribute records.
const XML_RECORD_BYTES: usize = 64;

const XML_LIMIT: &str = "OpenDocument part exceeds the XML parsing limits";

/// Bound the DOM parser's work before it runs: one linear pass over the part
/// counting each start tag's attributes, namespace declarations and depth,
/// and the text merged across CDATA sections. Malformed markup is left to the
/// parser, which rejects it.
fn preflight(text: &str) -> Result<(), String> {
    let bytes = text.as_bytes();
    let records = bytes.iter().filter(|&&b| b == b'<' || b == b'=').count();
    if records.saturating_mul(XML_RECORD_BYTES) > MAX_XML_RESERVATION_BYTES {
        return Err(XML_LIMIT.to_string());
    }
    let mut work = 0usize;
    let mut charge = |units: usize| -> Result<(), String> {
        work = work.saturating_add(units);
        if work > MAX_XML_WORK {
            Err(XML_LIMIT.to_string())
        } else {
            Ok(())
        }
    };
    // Namespace declarations per open element, and their running total.
    let mut scopes: Vec<usize> = Vec::new();
    let mut in_scope = 0usize;
    // The longest namespace binding (prefix and URI) declared so far.
    let mut binding_max = 0usize;
    // Where the current run of character data (text and CDATA) began.
    let mut text_start = 0usize;
    let mut i = 0usize;
    let find = |from: usize, needle: &[u8]| -> usize {
        bytes[from..]
            .windows(needle.len())
            .position(|w| w == needle)
            .map_or(bytes.len(), |at| from + at + needle.len())
    };
    while let Some(offset) = bytes[i..].iter().position(|&b| b == b'<') {
        i += offset + 1;
        match bytes.get(i) {
            Some(b'?') => {
                i = find(i, b"?>");
                text_start = i;
            }
            Some(b'!') if bytes[i..].starts_with(b"!--") => {
                // The search starts past `<!--`, as in the parser.
                i = find(i + 3, b"-->");
                text_start = i;
            }
            Some(b'!') if bytes[i..].starts_with(b"![CDATA[") => {
                // The section's data is appended to the text merged so far.
                charge(i - text_start)?;
                i = find(i, b"]]>");
            }
            // DOCTYPE and other declarations: the parser rejects them.
            Some(b'!') => return Ok(()),
            Some(b'/') => {
                in_scope -= scopes.pop().unwrap_or(0);
                i = find(i, b">");
                text_start = i;
            }
            Some(_) => {
                let (mut attributes, mut declarations) = (0usize, 0usize);
                let mut quote: Option<u8> = None;
                // The name token being read, and the last completed one
                // (XML allows white space between a name and `=`).
                let mut token: Option<usize> = Some(i);
                let mut last: (usize, usize) = (i, i);
                let mut self_closing = false;
                let mut closed = false;
                let mut name_max = 0usize;
                // A declaration's prefix length while its value is pending,
                // and where its quoted value started.
                let mut binding: Option<usize> = None;
                let mut value_start = 0usize;
                while let Some(&b) = bytes.get(i) {
                    match quote {
                        Some(q) if b == q => {
                            quote = None;
                            if let Some(prefix) = binding.take() {
                                let uri = i - value_start;
                                if uri > MAX_NAMESPACE_URI_BYTES {
                                    return Err(XML_LIMIT.to_string());
                                }
                                binding_max = binding_max.max(prefix + uri);
                            }
                        }
                        Some(_) => {}
                        None => match b {
                            b'"' | b'\'' => {
                                quote = Some(b);
                                value_start = i + 1;
                            }
                            b'=' => {
                                if let Some(start) = token.take() {
                                    last = (start, i);
                                }
                                attributes += 1;
                                let name = &bytes[last.0..last.1];
                                if name == b"xmlns" || name.starts_with(b"xmlns:") {
                                    declarations += 1;
                                    binding = Some(name.len());
                                }
                                last = (i, i);
                            }
                            b'>' => {
                                closed = true;
                                break;
                            }
                            b'/' => self_closing = true,
                            b if b.is_ascii_whitespace() => {
                                if let Some(start) = token.take() {
                                    last = (start, i);
                                    name_max = name_max.max(i - start);
                                }
                            }
                            _ => {
                                self_closing = false;
                                if token.is_none() {
                                    token = Some(i);
                                }
                            }
                        },
                    }
                    if let Some(start) = token {
                        if i + 1 - start > MAX_NAME_BYTES {
                            return Err(XML_LIMIT.to_string());
                        }
                        name_max = name_max.max(i + 1 - start);
                    }
                    i += 1;
                }
                if !closed {
                    // An unterminated tag: the parser rejects the part.
                    return Ok(());
                }
                i += 1;
                text_start = i;
                in_scope += declarations;
                if attributes > MAX_ATTRIBUTES_PER_ELEMENT
                    || in_scope > MAX_NAMESPACES_IN_SCOPE
                    || scopes.len() >= MAX_XML_DEPTH
                {
                    return Err(XML_LIMIT.to_string());
                }
                let weight = 1 + (name_max + binding_max) / 64;
                // An element that declares namespaces also copies each
                // inherited binding after checking it against every binding
                // in scope (n² prefix comparisons).
                let inherited = if declarations > 0 {
                    (in_scope + 1) * (in_scope + 1)
                } else {
                    0
                };
                charge(
                    (attributes * attributes + (attributes + 1) * (in_scope + 1) + inherited)
                        .saturating_mul(weight),
                )?;
                if self_closing {
                    in_scope -= declarations;
                } else {
                    scopes.push(declarations);
                }
            }
            None => break,
        }
    }
    Ok(())
}

pub fn parse(text: &str) -> Result<roxmltree::Document<'_>, String> {
    preflight(text)?;
    roxmltree::Document::parse_with_options(
        text,
        roxmltree::ParsingOptions {
            allow_dtd: false,
            nodes_limit: MAX_NODES_PER_PART,
        },
    )
    .map_err(|error| match error {
        roxmltree::Error::NodesLimitReached => {
            "OpenDocument part exceeds the XML node limit".to_string()
        }
        _ => crate::error::invalid("a part is not well-formed XML"),
    })
}

/// The path of a `draw:enhanced-geometry` (§19.145). LibreOffice writes one
/// with `G` arcs or shades (`H` to `K`) twice: without them in the attribute of
/// ODF, whole in its extension.
pub fn enhanced_path<'a>(geometry: roxmltree::Node<'a, '_>) -> Option<&'a str> {
    [NS_DRAWOOO, NS_DRAW]
        .into_iter()
        .filter_map(|ns| geometry.attribute((ns, "enhanced-path")))
        .find(|path| !path.trim().is_empty())
}

pub fn is(node: roxmltree::Node<'_, '_>, namespace: &str, name: &str) -> bool {
    node.is_element()
        && node.tag_name().namespace() == Some(namespace)
        && node.tag_name().name() == name
}

/// Whether a drawing object is shown neither on the screen nor in
/// LibreOffice's PDF: LibreOffice writes `drawooo:display` on an object
/// (ODF's `draw:display`, Part 3 §19.132, belongs to layers; its importer
/// accepts that spelling on an object too) and leaves out `none` and
/// `printer`, alone or on a group, in text, spreadsheet and presentation
/// documents alike. `screen` is shown.
pub fn hidden_drawing(node: roxmltree::Node<'_, '_>) -> bool {
    [NS_DRAWOOO, NS_DRAW].iter().any(|ns| {
        matches!(
            node.attribute((*ns, "display")),
            Some("none") | Some("printer")
        )
    })
}

/// A non-negative integer written in a file (a count, a number of digits):
/// `None` when absent or not an unsigned integer, the value when it is at
/// most `max`, and the resource-limit rejection `what` beyond `max`,
/// however long its digits are. A count is never clipped, wrapped or
/// replaced by a default because it is large.
pub fn bounded_count(value: Option<&str>, max: u64, what: &str) -> Result<Option<u64>, String> {
    let Some(value) = value.map(str::trim) else {
        return Ok(None);
    };
    let digits = value.strip_prefix('+').unwrap_or(value);
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return Ok(None);
    }
    match digits.parse::<u64>() {
        Ok(count) if count <= max => Ok(Some(count)),
        _ => Err(crate::error::resource(what)),
    }
}

/// A positive-integer count attribute (`xsd:positiveInteger`: table
/// repeats and spans §19.675 / §19.676 / §19.680 / §19.681, chart point
/// repeats §19.21). Absent or not a positive integer is the default 1. A
/// positive integer beyond the `u32` implementation bound rejects as a
/// resource limit: it never wraps or falls back to 1, which would shift the
/// data that follows.
pub fn count_attribute(
    node: roxmltree::Node<'_, '_>,
    namespace: &str,
    name: &str,
) -> Result<u32, String> {
    let count = bounded_count(
        node.attribute((namespace, name)),
        u64::from(u32::MAX),
        "repeat count",
    )?;
    Ok(count.map_or(1, |count| (count as u32).max(1)))
}

/// Stepped walks: the only way the text reader visits XML nodes. Each node
/// an iterator yields takes one step of the running [`crate::budget`]
/// scope, so no search or scan over nodes is free, however it is written.
/// The step is counted here and checked at the walker's next
/// `budget::tick(..)?` and at the end of the read: an iterator cannot
/// return the rejection itself.
pub trait Stepped<'a, 'i: 'a>: Sized {
    /// The child nodes, a step each.
    fn kids(self) -> impl DoubleEndedIterator<Item = roxmltree::Node<'a, 'i>>;
    /// The node and its descendants, a step each.
    fn subtree(self) -> impl Iterator<Item = roxmltree::Node<'a, 'i>>;
}

impl<'a, 'i: 'a> Stepped<'a, 'i> for roxmltree::Node<'a, 'i> {
    fn kids(self) -> impl DoubleEndedIterator<Item = roxmltree::Node<'a, 'i>> {
        self.children().inspect(|_| {
            let _ = crate::budget::tick(1);
        })
    }
    fn subtree(self) -> impl Iterator<Item = roxmltree::Node<'a, 'i>> {
        self.descendants().inspect(|_| {
            let _ = crate::budget::tick(1);
        })
    }
}

/// The shape a drawing object is: the one a hyperlink (`draw:a`) wraps,
/// else the object itself.
pub fn wrapped_shape<'a>(node: roxmltree::Node<'a, 'a>) -> roxmltree::Node<'a, 'a> {
    if is(node, NS_DRAW, "a") {
        node.children().find(|c| c.is_element()).unwrap_or(node)
    } else {
        node
    }
}

/// Drawing objects in stacking order (§19.231 `draw:z-index`, ascending
/// from back to front; document order where it is absent or equal). An
/// object without a z-index stays right after the object before it.
pub fn stacking_order<'a>(nodes: Vec<roxmltree::Node<'a, 'a>>) -> Vec<roxmltree::Node<'a, 'a>> {
    // A hyperlink (`draw:a`) stacks as the shape it wraps.
    let z_index = |node: roxmltree::Node<'a, 'a>| -> Option<u64> {
        wrapped_shape(node)
            .attribute((NS_DRAW, "z-index"))
            .and_then(|v| v.trim().parse::<u64>().ok())
    };
    let mut previous = 0u64;
    let mut keyed: Vec<(u64, usize, roxmltree::Node<'a, 'a>)> = nodes
        .into_iter()
        .enumerate()
        .map(|(i, node)| {
            let key = z_index(node).unwrap_or(previous);
            previous = key;
            (key, i, node)
        })
        .collect();
    keyed.sort_by_key(|(key, i, _)| (*key, *i));
    keyed.into_iter().map(|(_, _, node)| node).collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn count_attributes_reject_values_beyond_the_bound() {
        let doc = roxmltree::Document::parse(
            r#"<r xmlns:t="urn:t" t:a="4294967296" t:b="+7" t:c="0" t:d="x" t:e="4294967295"/>"#,
        )
        .unwrap();
        let root = doc.root_element();
        assert!(count_attribute(root, "urn:t", "a").is_err());
        assert_eq!(count_attribute(root, "urn:t", "b"), Ok(7));
        assert_eq!(count_attribute(root, "urn:t", "c"), Ok(1));
        assert_eq!(count_attribute(root, "urn:t", "d"), Ok(1));
        assert_eq!(count_attribute(root, "urn:t", "e"), Ok(u32::MAX));
        assert_eq!(count_attribute(root, "urn:t", "missing"), Ok(1));
    }

    #[test]
    fn preflight_bounds_attributes_namespaces_and_depth() {
        let attrs = |n: usize| {
            format!(
                "<r {}/>",
                (0..n)
                    .map(|i| format!(r#"a{i}="1""#))
                    .collect::<Vec<_>>()
                    .join(" ")
            )
        };
        assert!(parse(&attrs(MAX_ATTRIBUTES_PER_ELEMENT)).is_ok());
        assert_eq!(
            parse(&attrs(MAX_ATTRIBUTES_PER_ELEMENT + 1)).unwrap_err(),
            XML_LIMIT
        );
        // Quoted '=', '>' and '/' are attribute data, not markup.
        assert!(preflight(r#"<r a="x=y>/"><!-- <a b=1> --><![CDATA[<x y=1>]]></r>"#).is_ok());
        let namespaces = |n: usize| {
            let open: String = (0..n)
                .map(|i| format!(r#"<e xmlns:p{i}="urn:{i}">"#))
                .collect();
            format!("{open}{}", "</e>".repeat(n))
        };
        assert!(parse(&namespaces(MAX_NAMESPACES_IN_SCOPE)).is_ok());
        assert_eq!(
            parse(&namespaces(MAX_NAMESPACES_IN_SCOPE + 1)).unwrap_err(),
            XML_LIMIT
        );
        // White space around `=` does not hide a declaration.
        for spacing in [" = ", "\t=\n", "\r\n=  "] {
            let spaced = namespaces(MAX_NAMESPACES_IN_SCOPE + 1)
                .replace("=\"urn", &format!("{spacing}\"urn"));
            assert_eq!(parse(&spaced).unwrap_err(), XML_LIMIT, "{spacing:?}");
        }
        // The parser's reservation counts every `<` and `=` byte, text included.
        let equals = format!(
            "<r>{}</r>",
            "=".repeat(MAX_XML_RESERVATION_BYTES / XML_RECORD_BYTES + 1)
        );
        assert_eq!(parse(&equals).unwrap_err(), XML_LIMIT);
        // Text merged across adjacent CDATA sections is charged per section.
        let cdata = format!("<r>{}</r>", "<![CDATA[xxxxxxxx]]>".repeat(40_000));
        assert_eq!(preflight(&cdata).unwrap_err(), XML_LIMIT);
        assert!(preflight(&format!("<r>{}</r>", "<![CDATA[x]]><e/>".repeat(40_000))).is_ok());
        // Truncated markup is left to the parser and rejects without a panic.
        for truncated in [
            "<manifest",
            "<r a=\"1",
            "<r a='1' ",
            "<r><![CDATA[x",
            "<r><!-- x",
            "<",
            "<r/><",
        ] {
            assert!(parse(truncated).is_err(), "{truncated}");
        }
        // Identifier lengths are bounded and weight the comparisons.
        let long_name = format!("<r {}=\"1\"/>", "a".repeat(MAX_NAME_BYTES + 1));
        assert_eq!(parse(&long_name).unwrap_err(), XML_LIMIT);
        let long_uri = format!(
            "<r xmlns:p=\"{}\"/>",
            "u".repeat(MAX_NAMESPACE_URI_BYTES + 1)
        );
        assert_eq!(parse(&long_uri).unwrap_err(), XML_LIMIT);
        let uri = "u".repeat(MAX_NAMESPACE_URI_BYTES);
        let element = format!(
            "<e {}/>",
            (0..64)
                .map(|i| format!(r#"p:a{i}="1""#))
                .collect::<Vec<_>>()
                .join(" ")
        );
        let weighted = format!(r#"<r xmlns:p="{uri}">{}</r>"#, element.repeat(2000));
        assert_eq!(preflight(&weighted).unwrap_err(), XML_LIMIT);
        let short = format!(r#"<r xmlns:p="urn:p">{}</r>"#, element.repeat(2000));
        assert!(preflight(&short).is_ok());
        // Elements redeclaring under many inherited bindings.
        let bindings: String = (0..128)
            .map(|i| format!(r#" xmlns:{}{i}="urn:{i}""#, "p".repeat(1000)))
            .collect();
        let redeclaring = format!(
            r#"<r{bindings}>{}</r>"#,
            r#"<e xmlns:q="urn:q"/>"#.repeat(4000)
        );
        assert_eq!(preflight(&redeclaring).unwrap_err(), XML_LIMIT);
        // No prefix of a document makes the scan panic.
        let sample = r#"<?xml version="1.0"?><r xmlns:p = 'urn:p' a="x=y>/"><!-- c --><p:e b='1'/><![CDATA[d]]>t</r>"#;
        for end in 0..=sample.len() {
            let _ = parse(&sample[..end]);
        }
        // Siblings release their declarations.
        let siblings: String = (0..1000)
            .map(|i| format!(r#"<e xmlns:p="urn:{i}"/>"#))
            .collect();
        assert!(parse(&format!("<r>{siblings}</r>")).is_ok());
        let deep = format!(
            "{}{}",
            "<e>".repeat(MAX_XML_DEPTH + 1),
            "</e>".repeat(MAX_XML_DEPTH + 1)
        );
        assert_eq!(parse(&deep).unwrap_err(), XML_LIMIT);
        // A short comment does not hide what follows it.
        for comment in ["<!-->", "<!--->"] {
            let hidden = format!("<r>{comment}<![CDATA[-->{deep}<!--]]>--></r>");
            assert_eq!(preflight(&hidden).unwrap_err(), XML_LIMIT);
        }
        // Aggregate work: many elements at the per-element cap.
        let heavy = format!("<r>{}</r>", attrs(MAX_ATTRIBUTES_PER_ELEMENT).repeat(9000));
        assert_eq!(preflight(&heavy).unwrap_err(), XML_LIMIT);
    }
}
