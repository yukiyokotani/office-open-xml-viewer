//! `ST_Xstring` (ECMA-376 Part 1 §22.9.2.19): a string that may hold a
//! character as the escape `_xHHHH_`, four hexadecimal digits of either case.
//!
//! The type of the attribute or element decides whether a string is decoded,
//! never its content: SpreadsheetML types most of its strings `ST_Xstring`
//! (`ST_Formula` restricts it), and DrawingML charts the cached and literal
//! `c:v` strings and every `formatCode`. DrawingML text (`a:t`), chart
//! formulas (`c:f`) and separators, and all of ChartEx ([MS-ODRAWXML] 2.24.3)
//! are `xsd:string`, where `_x0041_` is seven ordinary characters.

use std::borrow::Cow;

/// Length of one escape: `_xHHHH_`.
const ESCAPE_LEN: usize = 7;

/// The string an `ST_Xstring` stands for.
///
/// Escapes are read from left to right and never overlap, so in
/// `_x005F_x000D_` the first one is the underscore and `x000D_` stays, which
/// is how a producer writes the text `_x000D_`. Anything that is not exactly
/// an escape is ordinary text. Two escaped surrogate halves in a row are one
/// character; a half without its partner is U+FFFD, since Rust strings and
/// the JSON model hold Unicode scalar values only.
///
/// Text without an underscore, which is nearly all text, costs one search.
pub fn decode_xstring(text: &str) -> Cow<'_, str> {
    let Some(first) = next_escape(text, 0) else {
        return Cow::Borrowed(text);
    };
    let mut out = String::with_capacity(text.len());
    let mut copied = 0;
    let mut next = Some(first);
    while let Some((at, unit)) = next {
        out.push_str(&text[copied..at]);
        copied = at + ESCAPE_LEN;
        next = next_escape(text, copied);
        if let (0xD800..=0xDBFF, Some((low_at, low))) = (unit, next) {
            if low_at == copied {
                if let Some(Ok(character)) = char::decode_utf16([unit, low]).next() {
                    out.push(character);
                    copied += ESCAPE_LEN;
                    next = next_escape(text, copied);
                    continue;
                }
            }
        }
        out.push(char::from_u32(u32::from(unit)).unwrap_or(char::REPLACEMENT_CHARACTER));
    }
    out.push_str(&text[copied..]);
    Cow::Owned(out)
}

/// [`decode_xstring`] as an owned string.
pub fn xstring(text: &str) -> String {
    decode_xstring(text).into_owned()
}

/// The decoded value of the unqualified `ST_Xstring` attribute `local`.
pub fn xstring_attr(node: roxmltree::Node<'_, '_>, local: &str) -> Option<String> {
    node.attribute(local).map(xstring)
}

/// The first escape at or after byte `from`: its position and code unit.
fn next_escape(text: &str, mut from: usize) -> Option<(usize, u16)> {
    loop {
        let at = from + text.get(from..)?.find('_')?;
        if let Some(unit) = escape_at(text.as_bytes(), at) {
            return Some((at, unit));
        }
        from = at + 1;
    }
}

fn escape_at(bytes: &[u8], at: usize) -> Option<u16> {
    let escape = bytes.get(at..at + ESCAPE_LEN)?;
    if escape[1] != b'x' || escape[6] != b'_' {
        return None;
    }
    escape[2..6].iter().try_fold(0, |value, &digit| {
        Some(value << 4 | char::from(digit).to_digit(16)? as u16)
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn decodes_escapes_left_to_right() {
        for (authored, text) in [
            ("first_x000D_\nsecond", "first\r\nsecond"),
            ("tab_x0009_here", "tab\there"),
            ("a_x000d_b_x00E9_c_x00e9_", "a\rb\u{E9}c\u{E9}"),
            ("_x65E5__x672C_", "日本"),
            // The escaped underscore, alone and before text like an escape.
            ("a_x005F_b", "a_b"),
            ("keep_x005F_x000D_", "keep_x000D_"),
            ("a_x005F_x005F_x0041_b", "a_x005FAb"),
            // An underscore belongs to one escape only.
            ("a_x0041_x0042_b", "aAx0042_b"),
            ("__x0041__", "_A_"),
            // Surrogate halves.
            ("a_xD842__xDFB7_b", "a\u{20BB7}b"),
            ("_xD842_ _xDFB7_", "\u{FFFD} \u{FFFD}"),
            ("_xDFB7__xD842__xDFB7_", "\u{FFFD}\u{20BB7}"),
            ("_xD842__xD842__xDFB7_", "\u{FFFD}\u{20BB7}"),
        ] {
            assert_eq!(decode_xstring(authored), text, "{authored}");
        }
    }

    #[test]
    fn leaves_other_text_borrowed() {
        for text in [
            "",
            "_",
            "plain",
            "snake_case_x",
            "a_x000_b",
            "a_x0000D_b",
            "a_x000D",
            "a_x000G_b",
            "a_X000D_b",
            "a_x+00D_b",
            "日本_x65_語",
            "_xlfn.UNICODE(_x)",
            "_x00é_",
        ] {
            assert!(
                matches!(decode_xstring(text), Cow::Borrowed(same) if same == text),
                "{text}"
            );
        }
    }
}
