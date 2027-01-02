//! DrawingML colours resolved against the document theme.
use super::*;

/// Resolve a color container (e.g. <a:solidFill>, <a:gs>) into a hex string by
/// inspecting its child: <a:srgbClr>, <a:schemeClr>, or <a:sysClr>, applying
/// any lumMod/lumOff/alpha modifiers declared on the inner color element.
pub(super) fn resolve_color_element(
    container: roxmltree::Node,
    theme: &ThemeColors,
) -> Option<String> {
    resolve_color_element_with_phclr(container, theme, None)
}

/// Resolves a `<a:schemeClr val>` name to its base theme hex the Word way, for
/// the shared [`ooxml_common::color::parse_color_node`]. Carries the resolved
/// placeholder color: when the scheme name is `phClr` (from a
/// wps:style/fillRef recipe), that concrete color is returned instead. The
/// color grammar (srgbClr/sysClr/prstClr + transforms) is shared; only this
/// theme-slot lookup + phClr substitution is docx-specific.
pub(super) struct DocxSchemeResolver<'a> {
    pub(super) theme: &'a ThemeColors,
    pub(super) placeholder_color: Option<&'a str>,
}

impl ooxml_common::color::ThemeResolver for DocxSchemeResolver<'_> {
    fn resolve_scheme_color(&self, name: &str) -> Option<String> {
        if name == "phClr" {
            self.placeholder_color.map(str::to_owned)
        } else {
            self.theme.resolve(name)
        }
    }
}

/// Like `resolve_color_element` but, when an inner `<a:schemeClr val="phClr"/>`
/// is encountered, substitutes `placeholder_color` (the resolved
/// `EG_ColorChoice` child of the wps:style/fillRef that triggered theme lookup).
/// Pass `None` to disable the substitution.
///
/// Thin wrapper over the shared [`ooxml_common::color::parse_color_node`] with
/// `TintMode::WordLiteral` (the spec-literal `tint = val·input + (1-val)·white`
/// — see `ooxml-common/src/color.rs` for why this differs from PowerPoint's
/// linear-sRGB tint). The grammar + transforms live there; [`DocxSchemeResolver`]
/// supplies Word's theme-slot lookup and the phClr substitution. docx now also
/// resolves `<a:prstClr>` preset names (previously dropped). Output is unchanged
/// (uppercase hex, no `#`).
fn resolve_color_element_with_phclr(
    container: roxmltree::Node,
    theme: &ThemeColors,
    placeholder_color: Option<&str>,
) -> Option<String> {
    ooxml_common::color::parse_color_node(
        container,
        &DocxSchemeResolver {
            theme,
            placeholder_color,
        },
        ooxml_common::color::TintMode::WordLiteral,
    )
}
