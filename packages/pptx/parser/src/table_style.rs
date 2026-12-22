//! Table style data model (ECMA-376 §21.1.3.11, §20.1.4.2).

use crate::types::*;

// ===========================
//  Table style data model
// ===========================

/// Text component of one DrawingML `CT_TablePartStyle` (§21.1.3.11).
#[derive(Debug, Clone, Default)]
pub(crate) struct TableTextStyle {
    pub(crate) color: Option<String>,
    pub(crate) bold: Option<bool>,
    pub(crate) italic: Option<bool>,
    /// `tcTxStyle` font choice (EG_ThemeableFontStyles), unresolved; resolved
    /// per slide theme.
    pub(crate) font: Option<TableStyleFont>,
}

/// The font choice of a `tcTxStyle` (EG_ThemeableFontStyles, §20.1.4.2.10).
/// A fontRef names a theme collection; `<a:font>` authors its own faces, and
/// an authored theme token there is an ordinary token (issue #1627 review:
/// the two differ when the named collection's Latin face is empty).
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum TableStyleFont {
    /// `fontRef idx="major"` / `"minor"`: `+mj` / `+mn`.
    Collection(&'static str),
    /// `<a:font>`: the authored latin / ea / cs typefaces.
    Faces {
        latin: Option<String>,
        ea: Option<String>,
        cs: Option<String>,
    },
}

impl TableTextStyle {
    pub(crate) fn overlay(&mut self, role: &Self) {
        if role.font.is_some() {
            self.font = role.font.clone();
        }
        if role.color.is_some() {
            self.color = role.color.clone();
        }
        if role.bold.is_some() {
            self.bold = role.bold;
        }
        if role.italic.is_some() {
            self.italic = role.italic;
        }
    }
}

/// Presence-preserving table-style line. `NoLine` is an authored
/// `<a:ln><a:noFill/></a:ln>` or `<a:lnRef idx="0">`; it must clear a lower
/// precedence role, while `Unspecified` inherits it.
#[derive(Debug, Clone, Default)]
pub(crate) enum TableLineStyle {
    #[default]
    Unspecified,
    NoLine,
    Stroke(Box<Stroke>),
}

impl TableLineStyle {
    pub(crate) fn from_stroke(stroke: Option<Stroke>) -> Self {
        stroke.map(Box::new).map(Self::Stroke).unwrap_or_default()
    }

    pub(crate) fn overlay(&mut self, role: &Self) {
        if !matches!(role, Self::Unspecified) {
            *self = role.clone();
        }
    }

    pub(crate) fn apply_to(&self, target: &mut Option<Stroke>) {
        match self {
            Self::Unspecified => {}
            Self::NoLine => *target = None,
            Self::Stroke(stroke) => *target = Some((**stroke).clone()),
        }
    }
}

/// ECMA-376 `CT_TableCellBorderStyle` (§20.1.4.2.4): all six orthogonal and
/// both diagonal members are retained on every one of the thirteen roles.
#[derive(Debug, Clone, Default)]
pub(crate) struct TableCellBorderStyle {
    pub(crate) left: TableLineStyle,
    pub(crate) right: TableLineStyle,
    pub(crate) top: TableLineStyle,
    pub(crate) bottom: TableLineStyle,
    pub(crate) inside_h: TableLineStyle,
    pub(crate) inside_v: TableLineStyle,
    pub(crate) diagonal_tl: TableLineStyle,
    pub(crate) diagonal_tr: TableLineStyle,
}

/// One of the thirteen `CT_TablePartStyle` roles in `CT_TableStyle`. Keeping
/// fill, text, and borders together prevents vertical bands and corner roles
/// from silently supporting only text while row roles support paint.
#[derive(Debug, Clone, Default)]
pub(crate) struct TablePartStyle {
    pub(crate) fill: Option<Fill>,
    pub(crate) text: TableTextStyle,
    pub(crate) borders: TableCellBorderStyle,
}

#[derive(Debug, Clone, Default)]
pub(crate) struct TableStyleDef {
    pub(crate) background: Option<Fill>,
    pub(crate) whole_tbl: TablePartStyle,
    pub(crate) band1_h: TablePartStyle,
    pub(crate) band2_h: TablePartStyle,
    pub(crate) band1_v: TablePartStyle,
    pub(crate) band2_v: TablePartStyle,
    pub(crate) first_row: TablePartStyle,
    pub(crate) last_row: TablePartStyle,
    pub(crate) first_col: TablePartStyle,
    pub(crate) last_col: TablePartStyle,
    pub(crate) nw_cell: TablePartStyle,
    pub(crate) ne_cell: TablePartStyle,
    pub(crate) sw_cell: TablePartStyle,
    pub(crate) se_cell: TablePartStyle,
}

#[derive(Debug, Clone, Copy, Default)]
pub(crate) struct TableStyleFlags {
    pub(crate) first_row: bool,
    pub(crate) last_row: bool,
    pub(crate) first_col: bool,
    pub(crate) last_col: bool,
    pub(crate) band_row: bool,
    pub(crate) band_col: bool,
}

#[derive(Debug, Clone, Default)]
pub(crate) struct ResolvedTableCellStyle {
    pub(crate) fill: Option<Fill>,
    pub(crate) text: TableTextStyle,
    pub(crate) border_l: TableLineStyle,
    pub(crate) border_r: TableLineStyle,
    pub(crate) border_t: TableLineStyle,
    pub(crate) border_b: TableLineStyle,
    pub(crate) diagonal_tl: TableLineStyle,
    pub(crate) diagonal_tr: TableLineStyle,
}
