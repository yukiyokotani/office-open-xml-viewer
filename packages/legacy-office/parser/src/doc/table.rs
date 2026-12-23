//! Binary table properties, [MS-DOC] 2.4.3, 2.6.3, TDefTableOperand/TC80.
//! A row's definition belongs to its TTP mark, not its first text paragraph.
use super::{border::Border, u16_at, u32_at, unsupported};
mod margin;
pub(in crate::doc) use margin::Patch as MarginPatch;
mod shading;
pub(in crate::doc) use shading::Shading;
mod position;
pub(in crate::doc) use position::Position;
mod geometry;
mod native_admission;
pub(in crate::doc) use geometry::{NativeGeometry, NativeGeometryApply};
pub(in crate::doc) use native_admission::{
    cell_text_flow, NativeAdmission, NativeAdmissionApply, PreferredIndent,
};
mod width;
pub(crate) use width::PreferredWidth;

/// Cell shading prepared for the table-style-aware cascade. This stays
/// separate from the compatibility projection in `Cell::shading` until the
/// table style has been resolved.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(in crate::doc) enum PreparedCellShading {
    StyleDeferred,
    Explicit(Shading),
    /// A modern compatibility ShdAuto entry retained for an explicit Raw
    /// ShdNil cell. Whether current Word lets it override a filled table
    /// style is unverified, so it resolves only when the style gives the
    /// cell no fill, where either precedence yields no fill.
    CompatibilityAuto,
    Unsupported,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::doc) struct TableShadingPolicy {
    pub effective_nfib: u16,
    pub interpret_table_styles: bool,
}

impl TableShadingPolicy {
    pub(in crate::doc) fn enabled(self) -> bool {
        self.effective_nfib > 0x00d9 && self.interpret_table_styles
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::doc) enum StyleAwareShadingApply {
    Unhandled,
    Handled,
    HandledUnsupported,
}

/// A border operand retained without decoded `String` payload until
/// the native table-style cascade is known. Keeping this separate from
/// `Cell::borders` preserves the TC80 definition layer across sprmTIstd.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::doc) enum PreparedBorder {
    Old([u8; 4]),
    Modern([u8; 8]),
}

impl PreparedBorder {
    pub(in crate::doc) fn read(bytes: &[u8], old: bool) -> Result<Self, String> {
        let size = if old { 4 } else { 8 };
        let bytes = bytes
            .get(..size)
            .ok_or_else(|| unsupported("short Word prepared border"))?;
        // Validate now so malformed input fails during acquisition rather than
        // after the row has entered the prepared story.
        let _ = Border::read(bytes, old)?;
        Ok(if old {
            Self::Old(bytes.try_into().expect("four-byte slice"))
        } else {
            Self::Modern(bytes.try_into().expect("eight-byte slice"))
        })
    }

    // [MS-DOC] 2.9.20 distinguishes exact Nil from ordinary Brc before
    // interpreting fields; 2.9.22 lists brcType 0xFF without a drawing.
    // Observed Windows Word (16.0) print of a direct modern sprmTSetBrc cell
    // assignment of type 0xFF, measured by pixel-identical PDFs in a table
    // without borders and under a table style with single borders:
    // - cv 0xFFFFFFFF prints exactly as the exact NilBrc for every tested
    //   width and trailing field, so it is that NilBrc.
    // - Any other cv prints a solid rule of the authored colour whose
    //   thickness follows dptLineWidth in eighth-points, as a single border
    //   does: explicit black, red, green and white at widths 1 and 8 match
    //   the same edge of type single, and width 255 prints a 32-point band.
    //   The nearest model border is therefore a single border with the
    //   authored colour, width and flags. dptLineWidth is read in the unit of
    //   that single border, so the 1-point art-border range of 2.9.16 does
    //   not apply to it.
    // Generic readers, TC80, row arrays and old assignments are unchanged.
    fn read_cell_assignment(bytes: &[u8], old: bool) -> Result<Self, String> {
        if old {
            return Self::read(bytes, true);
        }
        let mut bytes: [u8; 8] = bytes
            .get(..8)
            .ok_or_else(|| unsupported("short Word prepared border"))?
            .try_into()
            .expect("eight-byte slice");
        if bytes[4..] != [0xff; 4] && bytes[5] == 0xff {
            if bytes[..4] == [0xff; 4] {
                return Ok(Self::Modern([0xff; 8]));
            }
            bytes[5] = crate::rejection::approximated(
                "unsupported Word border type 0xFF ignore semantics",
                1,
            );
        }
        Self::read(&bytes, false)
    }

    pub(in crate::doc) fn decode(self) -> Result<Border, String> {
        match self {
            Self::Old(bytes) => Border::read(&bytes, true),
            Self::Modern(bytes) => Border::read(&bytes, false),
        }
    }

    pub(in crate::doc) fn is_old(self) -> bool {
        matches!(self, Self::Old(_))
    }

    pub(in crate::doc) fn is_nil(self) -> bool {
        match self {
            Self::Old(bytes) => bytes == [0xff; 4],
            Self::Modern(bytes) => bytes[4..] == [0xff; 4],
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::doc) enum StyleAwareBorderApply {
    Unhandled,
    Handled,
    HandledUnsupported,
}

/// TCGRF horzMerge, the two low bits of the cell flags. [MS-DOC] 2.9.317
/// states 1 for a continued cell and 2 for the first cell. Word acts the other
/// way round: it draws a row with [1, 2, 2, 2] (tdf106799) and one with
/// [1, 2, 2] (tdf106291) as one cell over the full width, and where it wrote
/// sprmTMerge for the cells 2 to 4, whose first cell is the primary one
/// (2.6.3), it stored [0, 0, 1, 2] (fdo68967).
pub(super) const HORZ_MERGE_FIRST: u16 = 1;
pub(super) const HORZ_MERGE_CONTINUED: u16 = 2;

/// No measured file holds 3; it keeps the meaning 2.9.317 gives it, a first cell.
pub(super) fn starts_horizontal_merge(flags: u16) -> bool {
    matches!(flags & 3, HORZ_MERGE_FIRST | 3)
}

pub(super) fn continues_horizontal_merge(flags: u16) -> bool {
    flags & 3 == HORZ_MERGE_CONTINUED
}

#[derive(Clone, Default)]
pub struct Cell {
    pub shading: Option<Shading>,
    pub(in crate::doc) prepared_shading: Option<PreparedCellShading>,
    pub(in crate::doc) compatibility_shading: Option<PreparedCellShading>,
    pub(in crate::doc) raw_nil_authored: bool,
    pub width: i32,
    pub flags: u16,
    pub preferred: Option<PreferredWidth>,
    pub margins: [Option<u16>; 4],
    pub(in crate::doc) margin_nil: u8,
    pub borders: [Option<Border>; 6],
    pub(in crate::doc) prepared_borders: [Option<PreparedBorder>; 6],
    /// [MS-DOC] 2.9.28 fNoWrap from sprmTFCellNoWrap (native acquisition).
    pub(in crate::doc) no_wrap: bool,
    /// [MS-DOC] 2.9.26 bArg from sprmTCellFHideMark (native acquisition).
    pub(in crate::doc) hide_mark: bool,
}

pub struct Properties<R = Row> {
    pub in_table: bool,
    depth: Option<i32>,
    pub row_end: bool,
    pub inner_cell: bool,
    pub inner_row: bool,
    pub row: R,
}

impl Default for Properties {
    fn default() -> Self {
        Self {
            in_table: false,
            depth: None,
            row_end: false,
            inner_cell: false,
            inner_row: false,
            row: Row::default(),
        }
    }
}

#[derive(Clone)]
pub struct Row {
    pub position: Position,
    pub shading: Option<Shading>,
    pub identity: std::collections::BTreeMap<u16, Vec<u8>>,
    /// Last directly selected table style. Resolution against STSH is deferred
    /// until the row-owning TTP is known ([MS-DOC] 2.4.6.6 Part 1, step 6).
    pub table_style: Option<usize>,
    /// Live optional-style flags from the last sprmTTlp on this row. The TLP
    /// itl field is historical auto-format metadata and is not live formatting.
    pub table_style_options: Option<u16>,
    pub cells: Vec<Cell>,
    pub left: i32,
    pub gap: i32,
    left_is_edge: bool,
    pub height: i32,
    pub margins: [u16; 4],
    margin_authored: u8,
    margin_nil: u8,
    pub autofit: bool,
    pub header: bool,
    pub cant_split: bool,
    pub bidi: bool,
    bidi_560b: bool,
    bidi_5664: bool,
    pub alignment: (u16, bool),
    pub borders: [Option<Border>; 6],
    pub(in crate::doc) prepared_borders: [Option<PreparedBorder>; 6],
    pub(in crate::doc) border_tistd_count: u8,
    pub preferred_width: Option<PreferredWidth>,
    /// Last sprmTWidthIndent, sprmTWidthBefore and sprmTWidthAfter preference
    /// (native acquisition only). The outer `None` means not authored; the
    /// inner `None` of a table-part width is MS-DOC ftsNil.
    pub(in crate::doc) preferred_indent: Option<PreferredIndent>,
    pub(in crate::doc) preferred_before: Option<Option<PreferredWidth>>,
    pub(in crate::doc) preferred_after: Option<Option<PreferredWidth>>,
}

impl Default for Row {
    fn default() -> Self {
        Self {
            position: Position::default(),
            shading: None,
            identity: Default::default(),
            table_style: None,
            table_style_options: None,
            cells: vec![],
            left: 0,
            gap: 0,
            left_is_edge: false,
            height: 0,
            margins: margin::DEFAULTS,
            margin_authored: 0,
            margin_nil: 0,
            autofit: false,
            header: false,
            cant_split: false,
            bidi: false,
            bidi_560b: false,
            bidi_5664: false,
            alignment: (0, false),
            borders: Default::default(),
            prepared_borders: [None; 6],
            border_tistd_count: 0,
            preferred_width: None,
            preferred_indent: None,
            preferred_before: None,
            preferred_after: None,
        }
    }
}

fn signed(b: &[u8]) -> Result<i32, String> {
    Ok(u16_at(b, 0)? as i16 as i32)
}
fn nonnegative(b: &[u8]) -> Result<i32, String> {
    let value = signed(b)?;
    if !(0..=31680).contains(&value) {
        return Err(unsupported("invalid Word table width"));
    }
    Ok(value)
}
fn boolean(b: u8) -> Result<bool, String> {
    match b {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(unsupported("invalid Word table boolean")),
    }
}
fn range(bytes: &[u8], len: usize) -> Result<std::ops::Range<usize>, String> {
    let first = *bytes
        .first()
        .ok_or_else(|| unsupported("short Word cell range"))? as usize;
    let last = *bytes
        .get(1)
        .ok_or_else(|| unsupported("short Word cell range"))? as usize;
    if first > last || last > len {
        return Err(unsupported("Word cell range outside row"));
    }
    Ok(first..last)
}

pub fn prm0(prm: u16) -> Option<[u8; 3]> {
    let code: u16 = match (prm >> 1) & 127 {
        0x18 => 0x2416,
        0x19 => 0x2417,
        _ => return None,
    };
    let [a, b] = code.to_le_bytes();
    Some([a, b, (prm >> 8) as u8])
}

impl<R> Properties<R> {
    pub fn depth(&self) -> Result<usize, String> {
        let n = self.depth.unwrap_or(i32::from(self.in_table));
        // Resource policy independent of the file's representable table depth.
        if !(0..=32).contains(&n) {
            return Err(crate::rejection::resource(
                "Word table nesting budget exceeded",
            ));
        }
        Ok(n as usize)
    }
}

impl Properties {
    pub(super) fn borrowed(&self) -> Properties<&Row> {
        Properties {
            in_table: self.in_table,
            depth: self.depth,
            row_end: self.row_end,
            inner_cell: self.inner_cell,
            inner_row: self.inner_row,
            row: &self.row,
        }
    }

    pub(in crate::doc) fn retained_heap_bytes(&self) -> Result<usize, String> {
        let mut bytes = self
            .row
            .cells
            .capacity()
            .checked_mul(std::mem::size_of::<Cell>())
            .ok_or("OUTPUT_TOO_LARGE")?;
        // BTreeMap exposes neither node layout nor allocation capacity. Charge
        // the retained key/value payload and each owned operand's capacity.
        // Allocator-internal node overhead is not exact byte-accounted; the
        // entry count is bounded by the fixed identity-code set in Row::apply.
        let identity_entry = std::mem::size_of::<(u16, Vec<u8>)>();
        bytes = bytes
            .checked_add(
                self.row
                    .identity
                    .len()
                    .checked_mul(identity_entry)
                    .ok_or("OUTPUT_TOO_LARGE")?,
            )
            .ok_or("OUTPUT_TOO_LARGE")?;
        for operand in self.row.identity.values() {
            bytes = bytes
                .checked_add(operand.capacity())
                .ok_or("OUTPUT_TOO_LARGE")?;
        }
        for border in self
            .row
            .borders
            .iter()
            .chain(self.row.cells.iter().flat_map(|cell| cell.borders.iter()))
            .flatten()
        {
            bytes = bytes
                .checked_add(border.retained_bytes()?)
                .ok_or("OUTPUT_TOO_LARGE")?;
        }
        Ok(bytes)
    }

    pub fn apply(&mut self, code: u16, b: &[u8]) -> Result<bool, String> {
        match code {
            0x2416 => self.in_table = boolean(b[0])?,
            0x2417 => self.row_end = boolean(b[0])?,
            0x244b => self.inner_cell = boolean(b[0])?,
            0x244c => self.inner_row = boolean(b[0])?,
            0x6649 => self.depth = Some(u32_at(b, 0)? as i32),
            0x664a => {
                self.depth = Some(
                    self.depth
                        .unwrap_or(0)
                        .checked_add(u32_at(b, 0)? as i32)
                        .ok_or_else(|| unsupported("Word table depth overflow"))?,
                )
            }
            _ => return self.row.apply(code, b),
        }
        Ok(true)
    }
}

impl Row {
    /// The position this row takes from its first paragraph's frame in a
    /// header or footer, if it states none itself (`Position::from_row_frame`).
    /// Nested, right-to-left and aligned rows were not observed.
    #[cfg(feature = "direct-doc")]
    pub(in crate::doc) fn frame_position(
        &self,
        depth: usize,
        frame: super::table_structure::FrameKey,
    ) -> Option<Position> {
        (depth == 1
            && !self.position.specifies_nondefault_placement()
            && self.position.direct().0.is_none()
            && !self.bidi
            && self.alignment.0 == 0)
            .then(|| Position::from_row_frame(frame))
            .flatten()
    }

    /// Resets the independently authored row properties for which native Word
    /// controls establish sprmTIstd replacement. Positioning and table/cell
    /// geometry remain separate preserved semantic properties ([MS-DOC] 2.6.3).
    pub(in crate::doc) fn reset_row_properties_at_tistd(&mut self, code: u16) {
        if code == 0x563a {
            self.alignment = (0, false);
            self.header = false;
            self.cant_split = false;
            self.position.reset_no_overlap_at_tistd();
            self.identity.remove(&0x3465);
            // Not from a control: 2.6.3 does not list sprmTIpgp among what
            // sprmTIstd preserves.
            self.identity.remove(&0x7469);
        }
    }

    /// Applies the cant-split records using the current-Word native policy.
    ///
    /// [MS-DOC] 2.6.3 notes 150/152/153 describe reader-version behavior:
    /// current Word ignores the legacy sprmTFCantSplit90 and evaluates the
    /// modern sprmTFCantSplit. This policy is selected by the native reader;
    /// it is not inferred from the document's FIB version.
    pub(in crate::doc) fn apply_native_cant_split(
        &mut self,
        code: u16,
        b: &[u8],
    ) -> Result<bool, String> {
        if !matches!(code, 0x3403 | 0x3466) {
            return Ok(false);
        }
        let value = boolean(
            *b.first()
                .ok_or_else(|| unsupported("short Word table boolean"))?,
        )?;
        if code == 0x3466 {
            self.cant_split = value;
        }
        Ok(true)
    }

    pub fn origin(&self) -> i32 {
        // TDefTable boundaries already include all outer cell spacing. TDxaLeft
        // instead defines the origin before TDxaGapHalf is subtracted.
        if self.left_is_edge {
            self.left
        } else {
            self.left - self.gap
        }
    }

    /// Retains native D632/D634 authored state until the selected table style
    /// is known. Nil is distinct from omission and resolves to zero in the
    /// bounded Office controls. A later TIstd discards these non-preserved
    /// table properties without disturbing cell geometry ([MS-DOC] 2.6.3).
    pub(in crate::doc) fn apply_style_aware_margins(
        &mut self,
        code: u16,
        bytes: &[u8],
    ) -> Result<bool, String> {
        if code == 0x563a {
            self.margins = margin::DEFAULTS;
            self.margin_authored = 0;
            self.margin_nil = 0;
            for cell in &mut self.cells {
                cell.margins = [None; 4];
                cell.margin_nil = 0;
            }
            return Ok(false);
        }
        if !matches!(code, 0xd632 | 0xd634) {
            return Ok(false);
        }
        let cssa = margin::read(bytes)?;
        if code == 0xd634 {
            if (cssa.first, cssa.limit) != (0, 1) {
                return Err(unsupported("invalid Word default margin range"));
            }
            for side in 0..4 {
                let bit = 1 << side;
                if cssa.sides & bit == 0 {
                    continue;
                }
                self.margin_authored |= bit;
                match cssa.value {
                    margin::Value::Nil => {
                        self.margin_nil |= bit;
                        self.margins[side] = 0;
                    }
                    margin::Value::Dxa(value) => {
                        self.margin_nil &= !bit;
                        self.margins[side] = value;
                    }
                }
            }
        } else {
            let cells = range(&bytes[1..], self.cells.len())?;
            for cell in &mut self.cells[cells] {
                for side in 0..4 {
                    let bit = 1 << side;
                    if cssa.sides & bit == 0 {
                        continue;
                    }
                    match cssa.value {
                        margin::Value::Nil => {
                            cell.margin_nil |= bit;
                            cell.margins[side] = None;
                        }
                        margin::Value::Dxa(value) => {
                            cell.margin_nil &= !bit;
                            cell.margins[side] = Some(value);
                        }
                    }
                }
            }
        }
        Ok(true)
    }

    // The direct model resolves margins per cell through
    // `resolve_style_aware_margins_by_cell`; this row-wide form serves tests.
    #[cfg(test)]
    pub(in crate::doc) fn resolve_style_aware_margins(
        &mut self,
        style_defaults: MarginPatch,
        style_cells: MarginPatch,
    ) {
        self.resolve_style_aware_margins_with(style_defaults, |_| style_cells);
    }

    pub(in crate::doc) fn resolve_style_aware_margins_by_cell(
        &mut self,
        style_defaults: MarginPatch,
        style_cells: &[MarginPatch],
    ) -> Result<(), String> {
        if style_cells.len() != self.cells.len() {
            return Err(unsupported("Word style margin cell count mismatch"));
        }
        self.resolve_style_aware_margins_with(style_defaults, |cell| style_cells[cell]);
        Ok(())
    }

    fn resolve_style_aware_margins_with(
        &mut self,
        style_defaults: MarginPatch,
        mut style_cells: impl FnMut(usize) -> MarginPatch,
    ) {
        for side in 0..4 {
            let bit = 1 << side;
            let default = if self.margin_authored & bit != 0 {
                if self.margin_nil & bit != 0 {
                    0
                } else {
                    self.margins[side]
                }
            } else {
                style_defaults
                    .get(side)
                    .map_or(margin::DEFAULTS[side], margin::Value::resolved)
            };
            self.margins[side] = default;
            for (cell_index, cell) in self.cells.iter_mut().enumerate() {
                cell.margins[side] = Some(if cell.margin_nil & bit != 0 {
                    0
                } else if let Some(value) = cell.margins[side] {
                    value
                } else {
                    style_cells(cell_index)
                        .get(side)
                        .map_or(default, margin::Value::resolved)
                });
            }
        }
    }

    /// Retains resettable direct table/cell border operands separately from
    /// TC80 cell-definition borders. [MS-DOC] 2.6.3 does not list borders
    /// among the properties preserved when sprmTIstd applies.
    pub(in crate::doc) fn apply_style_aware_borders(
        &mut self,
        code: u16,
        bytes: &[u8],
    ) -> Result<StyleAwareBorderApply, String> {
        if code == 0x563a {
            self.prepared_borders = [None; 6];
            for cell in &mut self.cells {
                cell.prepared_borders = [None; 6];
            }
            self.border_tistd_count = self.border_tistd_count.saturating_add(1);
            return Ok(StyleAwareBorderApply::Unhandled);
        }
        if matches!(code, 0xd605 | 0xd613) {
            let old = code == 0xd605;
            let size = if old { 4 } else { 8 };
            if bytes.len() != 1 + 6 * size || usize::from(bytes[0]) != 6 * size {
                return Err(unsupported("invalid Word table border array"));
            }
            let mut values = [None; 6];
            for (side, slot) in values.iter_mut().enumerate() {
                *slot = Some(PreparedBorder::read(&bytes[1 + side * size..], old)?);
            }
            self.prepared_borders = values;
            return Ok(StyleAwareBorderApply::Handled);
        }
        if matches!(code, 0xd620 | 0xd62f) {
            let old = code == 0xd620;
            let cb = if old { 7 } else { 11 };
            if bytes.len() != cb + 1 || usize::from(bytes[0]) != cb {
                return Err(unsupported("invalid Word cell border operand length"));
            }
            let sides = bytes[3];
            // [MS-DOC] 2.9.305 TableBrcOperand allows 0x01-0x20 (edges plus
            // the tl-br 0x10 and tr-bl 0x20 diagonals); 2.9.304
            // TableBrc80Operand allows only the four edges. Word nevertheless
            // writes the tl-br bit 0x10 in sprmTSetBrc80: a Word-saved DOC
            // row carries sprmTSetBrc80 sides 0x10 (single, 4/8 pt, auto) for
            // a cell that its DOCX pair gives `w:tl2br w:val="single" w:sz="4"
            // w:color="auto"`, followed by an equal sprmTSetBrc 0x10. Bit 0x10
            // of the 80 operand is therefore read with the same diagonal
            // meaning; 0x20 and higher bits have no evidence and stay gated.
            if sides & !if old { 0x1f } else { 0x3f } != 0 {
                return Ok(StyleAwareBorderApply::HandledUnsupported);
            }
            let cells = range(&bytes[1..], self.cells.len())?;
            let value = PreparedBorder::read_cell_assignment(&bytes[4..], old)?;
            for cell in &mut self.cells[cells] {
                for (side, slot) in cell.prepared_borders.iter_mut().enumerate().take(6) {
                    if sides & (1 << side) != 0 {
                        *slot = Some(value);
                    }
                }
            }
            return Ok(StyleAwareBorderApply::Handled);
        }
        Ok(StyleAwareBorderApply::Unhandled)
    }

    /// Applies the shading Sprms whose meaning changes when table styles are
    /// interpreted. [MS-DOC] 2.6.3 and 2.9.53 require nFib > 0x00D9 readers
    /// that interpret table styles to ignore the compatibility arrays and use
    /// the Raw arrays. Raw ShdNil and omitted entries defer to the style;
    /// ShdAuto is an explicit no-fill value. The bounded current-Word fallback
    /// retains clear RGB modern arrays as the fallback for explicit Raw ShdNil,
    /// including when a later compatibility replacement changes that fallback.
    /// A clear automatic-background entry there is admitted only where the
    /// style also gives the cell no fill (see [`PreparedCellShading`]).
    pub(in crate::doc) fn apply_style_aware_shading(
        &mut self,
        code: u16,
        b: &[u8],
        policy: TableShadingPolicy,
    ) -> Result<StyleAwareShadingApply, String> {
        if !policy.enabled() {
            return Ok(StyleAwareShadingApply::Unhandled);
        }
        match code {
            // Current Word ignores the old two-byte representation. A later
            // D609 also leaves an authored modern compatibility array intact.
            0xd609 => Ok(StyleAwareShadingApply::Handled),
            // Despite the normative style-capable ignore rule, current Word
            // retains post-TIstd modern arrays as a fallback for explicit Raw
            // ShdNil. Native controls cover replacement and all three segment
            // boundaries; keep this fallback separate from the Raw value.
            // Without a table style the array is still read, but only as that
            // fallback: the Raw arrays decide every other cell, and the
            // controls establish no explicit-fill fallback without a style
            // (see `no_style`, below).
            0xd612 | 0xd616 | 0xd60c => {
                let no_style = self.table_style.is_none();
                let start = match code {
                    0xd616 => 22,
                    0xd60c => 44,
                    _ => 0,
                };
                let max = if code == 0xd60c { 19 } else { 22 };
                if no_style && b.is_empty() {
                    return Ok(StyleAwareShadingApply::HandledUnsupported);
                }
                let cb = usize::from(
                    *b.first()
                        .ok_or_else(|| unsupported("short Word compatibility shading array"))?,
                );
                if b.len() != cb + 1
                    || cb % 10 != 0
                    || cb / 10 > max
                    || (cb > 0 && start + cb / 10 > self.cells.len())
                {
                    // A malformed styleless array keeps the formatting-gate
                    // rejection it had before styleless arrays were read.
                    if no_style {
                        return Ok(StyleAwareShadingApply::HandledUnsupported);
                    }
                    return Err(unsupported("invalid Word compatibility cell shading array"));
                }
                let end = (start + max).min(self.cells.len());
                for cell in &mut self.cells[start.min(end)..end] {
                    cell.compatibility_shading = None;
                    if cell.raw_nil_authored {
                        cell.prepared_shading = Some(PreparedCellShading::StyleDeferred);
                    }
                }
                if cb > 0 {
                    for (cell, bytes) in self.cells[start..start + cb / 10]
                        .iter_mut()
                        .zip(b[1..].as_chunks::<10>().0)
                    {
                        cell.compatibility_shading = match Shading::read(bytes, false)? {
                            Some(value) if value.direct_facts().pattern == "nil" => {
                                // [MS-DOC] 2.6.3 ignores these modern arrays
                                // when table styles are understood. Nil has no
                                // RGB fallback under the observed clear-RGB
                                // exception above: Raw ShdNil still delegates
                                // to style (2.9.247), never to a guessed fill.
                                None
                            }
                            // [MS-DOC] 2.6.3 has the reader ignore this array,
                            // and the clear-RGB fallback is evidenced only
                            // after TIstd. A styleless Raw ShdNil cell that
                            // would fall back to an RGB fill stays gated.
                            Some(value) if value.is_clear_rgb_background() && no_style => {
                                Some(PreparedCellShading::Unsupported)
                            }
                            Some(value) if value.is_clear_rgb_background() => {
                                Some(PreparedCellShading::Explicit(value))
                            }
                            // [MS-DOC] 2.6.3 writes ShdAuto for non-shaded
                            // cells of these arrays. Its fallback only agrees
                            // with a style that gives the cell no fill.
                            Some(value) if value.is_clear_auto_background() => {
                                Some(PreparedCellShading::CompatibilityAuto)
                            }
                            // Any other entry is a fallback without a
                            // verified use: it gates the document only when
                            // a Raw ShdNil cell falls back to it.
                            Some(_) | None => Some(PreparedCellShading::Unsupported),
                        };
                        if cell.raw_nil_authored {
                            cell.prepared_shading = Some(
                                cell.compatibility_shading
                                    .clone()
                                    .unwrap_or(PreparedCellShading::StyleDeferred),
                            );
                        }
                    }
                }
                Ok(StyleAwareShadingApply::Handled)
            }
            0xd62d | 0xd62e => Ok(StyleAwareShadingApply::HandledUnsupported),
            // TIstd followed by D660 is not admitted. The native control trio
            // produced no verified fill oracle, so do not project a guessed
            // result for any D660 pattern or table-style state.
            0xd670..=0xd672 => {
                let start = match code {
                    0xd671 => 22,
                    0xd672 => 44,
                    _ => 0,
                };
                let max = if code == 0xd672 { 19 } else { 22 };
                let cb = usize::from(
                    *b.first()
                        .ok_or_else(|| unsupported("short Word raw shading array"))?,
                );
                if b.len() != cb + 1
                    || cb % 10 != 0
                    || cb / 10 > max
                    || (cb > 0 && start + cb / 10 > self.cells.len())
                {
                    return Err(unsupported("invalid Word raw cell shading array"));
                }

                let mut values = Vec::with_capacity(cb / 10);
                let mut supported = true;
                for (index, bytes) in b[1..].as_chunks::<10>().0.iter().enumerate() {
                    let shd_nil = Shading::is_shd_nil(bytes);
                    let value = match Shading::read(bytes, false)? {
                        Some(_) if shd_nil => self.cells[start + index]
                            .compatibility_shading
                            .clone()
                            .unwrap_or(PreparedCellShading::StyleDeferred),
                        Some(value) => PreparedCellShading::Explicit(value),
                        None => {
                            supported = false;
                            PreparedCellShading::Unsupported
                        }
                    };
                    values.push((value, shd_nil));
                }

                // The omitted tail has the Raw-array default: table-style
                // shading. This is a replacement, not a sparse update.
                let end = (start + max).min(self.cells.len());
                for cell in &mut self.cells[start.min(end)..end] {
                    cell.prepared_shading = Some(PreparedCellShading::StyleDeferred);
                    cell.raw_nil_authored = false;
                }
                if !values.is_empty() {
                    for (cell, (value, raw_nil)) in self.cells[start..start + values.len()]
                        .iter_mut()
                        .zip(values)
                    {
                        cell.prepared_shading = Some(value);
                        cell.raw_nil_authored = raw_nil;
                    }
                }
                Ok(if supported {
                    StyleAwareShadingApply::Handled
                } else {
                    StyleAwareShadingApply::HandledUnsupported
                })
            }
            _ => Ok(StyleAwareShadingApply::Unhandled),
        }
    }

    pub fn apply(&mut self, code: u16, b: &[u8]) -> Result<bool, String> {
        if matches!(
            code,
            0x7469 | 0x563a | 0x360d | 0x940e | 0x940f | 0x9410 | 0x9411 | 0x941e | 0x941f
        ) {
            self.identity.insert(
                code,
                if code == 0x360d {
                    vec![b[0] & 0xf0]
                } else {
                    b.to_vec()
                },
            );
        }
        match code {
            0x563a => {
                // [MS-DOC] 2.6.3 sprmTIstd: each application selects a table
                // style and resets the previous selection. Retain last-wins
                // state here. Returning false leaves the selection to
                // table::NativeAdmission, which admits it.
                let table_style = usize::from(u16_at(b, 0)?);
                // sprmTIstd replaces table properties except for the explicit
                // preserved list in [MS-DOC] 2.6.3. Prepared direct cell
                // shading is not on that list; geometry remains independent.
                // Clean current-Word controls with varied D635 Dxa widths show
                // a visible merged-width effect whether D635 is before or after
                // TIstd. They do not resolve the broader interaction with
                // TDefTable/TC80 geometry, so retain only this bounded state.
                for cell in &mut self.cells {
                    cell.prepared_shading = None;
                    cell.compatibility_shading = None;
                    cell.raw_nil_authored = false;
                }
                self.shading = None;
                self.table_style = Some(table_style);
                return Ok(false);
            }
            0x740a => {
                // MS-DOC 2.9.326 TLP: ignore the historical itl and retain
                // only the live grfatl options. Returning false leaves TTlp to
                // table::NativeAdmission.
                if b.len() != 4 {
                    return Err(unsupported("invalid Word table style options"));
                }
                let _ = u16_at(b, 0)? as i16;
                self.table_style_options = Some(u16_at(b, 2)?);
                return Ok(false);
            }
            0x3465 => {
                let value = boolean(
                    *b.first()
                        .ok_or_else(|| unsupported("short Word table boolean"))?,
                )?;
                self.position.apply(code, b)?;
                // [MS-DOC] 2.4.3 groups rows by nondefault positioning and
                // wrapping properties. Explicit false has the default overlap
                // semantics from 2.6.3 and therefore has the same row identity
                // as omission.
                if value {
                    self.identity.insert(code, vec![1]);
                } else {
                    self.identity.remove(&code);
                }
                return Ok(true);
            }
            0x360d | 0x940e | 0x940f | 0x9410 | 0x9411 | 0x941e | 0x941f => {
                return self.position.apply(code, b);
            }
            // MS-DOC 2.6.3: use the compatibility shading arrays while table
            // style interpretation is unsupported. Do not apply ShdRaw as a
            // second layer: its ShdNil requires the unresolved table style.
            0xd609 | 0xd612 | 0xd616 | 0xd60c => {
                let old = code == 0xd609;
                let size = if old { 2 } else { 10 };
                let start = match code {
                    0xd616 => 22,
                    0xd60c => 44,
                    _ => 0,
                };
                let max = match code {
                    0xd609 => 63,
                    0xd60c => 19,
                    _ => 22,
                };
                let cb = usize::from(
                    *b.first()
                        .ok_or_else(|| unsupported("short Word shading array"))?,
                );
                if b.len() != cb + 1
                    || cb % size != 0
                    || cb / size > max
                    || (cb > 0 && start + cb / size > self.cells.len())
                {
                    return Err(unsupported("invalid Word cell shading array"));
                }
                // MS-DOC 2.9.53: omitted trailing entries are non-shaded, not
                // a sparse update retaining colors from an earlier array.
                if !old {
                    let end = (start + max).min(self.cells.len());
                    for cell in &mut self.cells[start.min(end)..end] {
                        cell.shading = None;
                    }
                }
                if cb == 0 {
                    return Ok(true);
                }
                let mut supported = true;
                for (cell, bytes) in self.cells[start..start + cb / size]
                    .iter_mut()
                    .zip(b[1..].chunks_exact(size))
                {
                    cell.shading = Shading::read(bytes, old)?;
                    supported &= cell.shading.is_some();
                }
                return Ok(supported);
            }
            0xd62d | 0xd62e => {
                if b.len() != 13 || b[0] != 12 {
                    return Err(unsupported("invalid Word cell shading range length"));
                }
                let cells = range(&b[1..], self.cells.len())?;
                let value = Shading::read(&b[3..], false)?;
                let supported = value.is_some();
                for index in cells.step_by(if code == 0xd62e { 2 } else { 1 }) {
                    self.cells[index].shading = value.clone();
                }
                return Ok(supported);
            }
            0xd660 => {
                if b.len() != 11 || b[0] != 10 {
                    return Err(unsupported("invalid Word table shading length"));
                }
                // The shading of the table itself: Word paints it only
                // between spaced cells, never in a cell (the native controls
                // of a table style followed by this property produced no
                // fill). The model has no table-level shading.
                self.shading = Shading::read(&b[1..], false)?;
                return Ok(true);
            }
            0xd608 => {
                let n = *b
                    .get(2)
                    .ok_or_else(|| unsupported("short Word table definition"))?
                    as usize;
                if n > 63 {
                    return Err(unsupported("too many Word table cells"));
                }
                let end = 3 + (n + 1) * 2;
                let boundaries = b
                    .get(3..end)
                    .ok_or_else(|| unsupported("short Word table boundaries"))?;
                // [MS-DOC] 2.9.321 defines rgTc80 as an array of complete
                // 20-byte TC80 structures. Whole entries may be omitted or
                // exceed NumberOfColumns, but a partial entry is malformed.
                if !b[end..].len().is_multiple_of(20) {
                    return Err(unsupported("partial Word TC80 table definition"));
                }
                self.left = signed(boundaries)?;
                self.left_is_edge = true;
                let mut cells = Vec::with_capacity(n);
                for i in 0..n {
                    let width = signed(&boundaries[(i + 1) * 2..])? - signed(&boundaries[i * 2..])?;
                    if width < 0 {
                        return Err(unsupported("unordered Word table boundaries"));
                    }
                    let mut cell = Cell {
                        width,
                        ..Cell::default()
                    };
                    if let Some(tc) = b.get(end + i * 20..end + (i + 1) * 20) {
                        cell.flags = u16_at(tc, 0)?;
                        // [MS-DOC] 2.9.317/2.9.342: TCGRF.vertMerge is a
                        // VerticalMergeFlag; its 2-bit value 2 is reserved.
                        if (cell.flags >> 5) & 3 == 2 {
                            return Err(unsupported("reserved Word TC80 vertical merge"));
                        }
                        cell.preferred = PreferredWidth::tc80(cell.flags, u16_at(tc, 2)?)?;
                        for s in 0..4 {
                            let value = &tc[4 + s * 4..8 + s * 4];
                            // Zero leaves the edge to the table's borders. Word
                            // writes NilBrc for an edge without a border and
                            // zero for one it takes from the table: Bug47958
                            // holds NilBrc next to the no-border color of
                            // sprmTBrc*Cv, tdf106291 and Bug50936 hold zero
                            // next to cvAuto, all of them over the same table
                            // borders, which Word draws for tdf106291.
                            if value != [0; 4] {
                                cell.borders[s] = Some(Border::read(value, true)?);
                            }
                        }
                    }
                    cells.push(cell);
                }
                self.cells = cells;
            }
            0xf614 => self.preferred_width = PreferredWidth::table(b)?,
            0xd635 => {
                if b.len() != 6 || b[0] != 5 {
                    return Err(unsupported("invalid Word cell width operand length"));
                }
                let cells = range(&b[1..], self.cells.len())?;
                let preferred = PreferredWidth::part(&b[3..])?;
                for cell in &mut self.cells[cells] {
                    cell.preferred = preferred;
                }
            }
            0x7621 => {
                let first = b[0] as usize;
                let count = b[1] as usize;
                let width = nonnegative(&b[2..])?;
                if count == 0
                    || first > self.cells.len()
                    || self.cells.len() + count > 63
                    || self.cells.iter().map(|c| c.width).sum::<i32>() + width * count as i32
                        > 31680
                {
                    return Err(unsupported("invalid Word cell insertion"));
                }
                self.cells.splice(
                    first..first,
                    (0..count).map(|_| Cell {
                        width,
                        ..Cell::default()
                    }),
                );
            }
            0x5622 => {
                let r = range(b, self.cells.len())?;
                if r.len() == self.cells.len() {
                    return Err(unsupported("Word row cannot delete every cell"));
                }
                self.cells.drain(r);
            }
            0x7623 => {
                let r = range(b, self.cells.len())?;
                let width = nonnegative(&b[2..])?;
                for c in &mut self.cells[r] {
                    c.width = width;
                }
            }
            0x5624 | 0x5625 => {
                let r = range(b, self.cells.len())?;
                for (i, c) in self.cells[r].iter_mut().enumerate() {
                    let merge = if code == 0x5625 {
                        0
                    } else if i == 0 {
                        HORZ_MERGE_FIRST
                    } else {
                        HORZ_MERGE_CONTINUED
                    };
                    c.flags = (c.flags & !3) | merge;
                }
            }
            0xd62b if b[0] == 2 => {
                if ![0, 1, 3].contains(&b[2]) {
                    return Err(unsupported("invalid Word vertical merge"));
                }
                let cell = self
                    .cells
                    .get_mut(b[1] as usize)
                    .ok_or_else(|| unsupported("Word vertical merge outside row"))?;
                cell.flags = (cell.flags & !(3 << 5)) | ((b[2] as u16) << 5);
            }
            0xd62c if b[0] == 3 => {
                if b[3] > 2 {
                    return Err(unsupported("invalid Word cell alignment"));
                }
                let r = range(&b[1..], self.cells.len())?;
                for c in &mut self.cells[r] {
                    c.flags = (c.flags & !(3 << 7)) | ((b[3] as u16) << 7);
                }
            }
            0x9601 => {
                self.left = signed(b)?;
                self.left_is_edge = false;
            }
            0xd605 | 0xd613 => {
                let old = code == 0xd605;
                let size = if old { 4 } else { 8 };
                if b[0] as usize != 6 * size {
                    return Err(unsupported("invalid Word table border array"));
                }
                for s in 0..6 {
                    self.borders[s] = Some(Border::read(&b[1 + s * size..], old)?);
                }
            }
            0xd620 | 0xd62f => {
                let old = code == 0xd620;
                if b[0] != if old { 7 } else { 11 } {
                    return Err(unsupported("invalid Word cell border operand length"));
                }
                // An unknown optional border-side flag has no inferred meaning.
                // Omit this property with the caller's unsupported-property warning.
                if b[3] & !if old { 15 } else { 63 } != 0 {
                    return Ok(false);
                }
                let r = range(&b[1..], self.cells.len())?;
                let border = Border::read(&b[4..], old)?;
                for c in &mut self.cells[r] {
                    for (s, slot) in c.borders.iter_mut().enumerate().take(6) {
                        if b[3] & (1 << s) != 0 {
                            *slot = Some(border.clone());
                        }
                    }
                }
            }
            // [MS-DOC] 2.6.3 sprmTBrcTopCv/LeftCv/BottomCv/RightCv and
            // 2.9.19 BrcCvOperand: one COLORREF per cell of the row (cb MUST
            // be 4 * cell count) giving the 24-bit color of that cell's top,
            // logical-left, bottom or logical-right border. Brc80 carries
            // only an Ico palette index, so these refine the color of the
            // current cell border (TC80 or an earlier cell assignment) while
            // keeping its type and width; a later assignment replaces the
            // whole border, color included. 0xFFFFFFFF "specifies that there
            // is no corresponding border": it agrees with an explicitly
            // cleared cell border and is then inert. A side the cell leaves
            // to sprmTTableBorders or a table style has no border of the cell
            // to color; Word writes cvAuto there. The no-border value clears
            // it like the NilBrc Word writes with it (see TC80). MS-DOC
            // documents no precedence for the remaining cases, which keep the
            // row an unsupported table property: a side whose current value
            // is a style-aware assignment not yet resolved, and the no-border
            // value over a visible border.
            0xd61a..=0xd61d => {
                let side = match code {
                    0xd61a => 0,
                    0xd61b => 1,
                    0xd61c => 2,
                    _ => 3,
                };
                let cb = usize::from(
                    *b.first()
                        .ok_or_else(|| unsupported("short Word border color array"))?,
                );
                if b.len() != cb + 1 || cb % 4 != 0 || cb / 4 != self.cells.len() {
                    return Err(unsupported("invalid Word border color array"));
                }
                let colors = b[1..]
                    .as_chunks::<4>()
                    .0
                    .iter()
                    // Outer None: the no-border value; inner None: cvAuto.
                    .map(|cv| {
                        (u32_at(cv, 0)? != u32::MAX)
                            .then(|| super::colorref::read(cv))
                            .transpose()
                    })
                    .collect::<Result<Vec<_>, String>>()?;
                let resolvable = self.cells.iter().zip(&colors).all(|(cell, color)| {
                    cell.prepared_borders[side].is_none()
                        && (color.is_some()
                            || cell.borders[side].as_ref().is_none_or(Border::is_cleared))
                });
                if !resolvable {
                    return Ok(false);
                }
                for (cell, color) in self.cells.iter_mut().zip(colors) {
                    match (&mut cell.borders[side], color) {
                        (Some(border), Some(color)) => border.refine_color(color),
                        (None, None) => cell.borders[side] = Some(Border::read(&[0xff; 4], true)?),
                        (Some(_), None) | (None, Some(None)) => {}
                        (None, Some(Some(_))) => {
                            crate::rejection::ignored_value("color of an inherited cell border")
                        }
                    }
                }
            }
            0x9602 => self.gap = nonnegative(b)?,
            0x9407 => self.height = signed(b)?,
            0x3404 => self.header = boolean(b[0])?,
            0x3403 | 0x3466 => self.cant_split = boolean(b[0])?,
            0x3615 => self.autofit = boolean(b[0])?,
            0xf636 => {
                // MS-DOC 2.6.3 sprmTFitText: CellRangeFitText (itcFirst,
                // itcLim, fFitText) sets TCGRF.fFitText of its cells.
                if b.len() != 3 {
                    return Err(crate::rejection::corrupt(
                        "invalid Word cell fit-text operand length",
                    ));
                }
                let cells = range(b, self.cells.len())?;
                let fit = boolean(b[2])?;
                for cell in &mut self.cells[cells] {
                    cell.flags = (cell.flags & !(1 << 12)) | (u16::from(fit) << 12);
                }
            }
            0x560b | 0x5664 => {
                let value = u16_at(b, 0)?;
                if value > 1 {
                    return Err(unsupported("invalid Word table direction"));
                }
                if code == 0x560b {
                    self.bidi_560b = value != 0;
                } else {
                    self.bidi_5664 = value != 0;
                }
                self.bidi = self.bidi_560b || self.bidi_5664;
            }
            0x5400 | 0x548a => {
                let value = u16_at(b, 0)?;
                if value > 2 {
                    return Err(unsupported("invalid Word table alignment"));
                }
                self.alignment = (value, code == 0x5400);
            }
            0xd632 | 0xd634 if b[0] == 6 => {
                if b[3] & !15 != 0 || ![0, 3].contains(&b[4]) {
                    return Err(unsupported("invalid Word cell margin"));
                }
                let width = nonnegative(&b[5..])? as u16;
                if b[4] == 0 && width != 0 {
                    return Err(unsupported("nonzero Word nil cell margin"));
                }
                if code == 0xd634 {
                    if b[1..3] != [0, 1] {
                        return Err(unsupported("invalid Word default margin range"));
                    }
                    for (i, slot) in self.margins.iter_mut().enumerate().take(4) {
                        if b[3] & (1 << i) != 0 {
                            *slot = width;
                        }
                    }
                } else {
                    let r = range(&b[1..], self.cells.len())?;
                    for c in &mut self.cells[r] {
                        for (i, slot) in c.margins.iter_mut().enumerate().take(4) {
                            if b[3] & (1 << i) != 0 {
                                *slot = Some(width);
                            }
                        }
                    }
                }
            }
            // [MS-DOC] 2.6.3 sprmTCellSpacingDefault: the default is no cell
            // spacing, so a well-formed whole-row CSSAOperand of width 0
            // changes nothing. A nonzero spacing has no projection and stays
            // behind the formatting gate, as any malformed operand does.
            0xd633 => {
                return Ok(b.len() == 7
                    && b[..4] == [6, 0, 1, 0x0f]
                    && [0x00, 0x03, 0x13].contains(&b[4])
                    && b[5..7] == [0, 0]);
            }
            _ => return Ok(super::sprm_catalog::skip_undefined(code)),
        }
        Ok(true)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn public_cell_border_none_nil_and_ignored_type_stay_distinct() {
        // Public [MS-DOC] 2.9.16/20/22/157 cases, invented independently:
        // none width is in eighth-points; exact Nil bypasses Brc fields;
        // FF prints as a single rule of its authored colour and width.
        crate::rejection::take_best_effort();
        let none =
            PreparedBorder::read_cell_assignment(&[0x21, 0x43, 0x65, 0, 255, 0, 0, 0], false)
                .unwrap();
        assert!(!none.is_nil());
        assert_eq!(none.decode().unwrap().direct_spec().style, "none");
        let nil =
            PreparedBorder::read_cell_assignment(&[0x21, 0x43, 0x65, 0, 255, 255, 255, 255], false)
                .unwrap();
        assert!(nil.is_nil());
        assert_eq!(nil.decode().unwrap().direct_spec().style, "nil");
        assert!(crate::rejection::take_best_effort().is_empty());
        // cv 0xFFFFFFFF with FF is Word's exact NilBrc whatever the width and
        // the trailing fields.
        for width in [0, 32, 255] {
            for tail in [[0xe0, 0xff], [0x7f, 0x00]] {
                let nil = PreparedBorder::read_cell_assignment(
                    &[0xff, 0xff, 0xff, 0xff, width, 255, tail[0], tail[1]],
                    false,
                )
                .unwrap();
                assert!(nil.is_nil());
                assert_eq!(nil.decode().unwrap().direct_spec().style, "nil");
            }
        }
        assert!(crate::rejection::take_best_effort().is_empty());
        // Any other colour, cvAuto included, is a single border of that
        // colour, width and flags, whatever dptLineWidth.
        for (bytes, color, width) in [
            ([0x21, 0x43, 0x65, 0, 31, 255, 0, 0], Some("214365"), 31),
            ([0xff, 0, 0, 0, 8, 255, 0, 0], Some("ff0000"), 8),
            ([0xff, 0, 0, 0, 255, 255, 0, 0], Some("ff0000"), 255),
            ([0, 0, 0, 0xff, 8, 255, 0, 0], None, 8),
            ([0, 0, 0, 0xff, 32, 255, 0x7f, 0], None, 32),
        ] {
            let ignored = PreparedBorder::read_cell_assignment(&bytes, false).unwrap();
            assert!(!ignored.is_nil());
            let spec = ignored.decode().unwrap().direct_spec();
            assert_eq!(spec.style, "single");
            assert_eq!(spec.color.as_deref(), color);
            assert_eq!(spec.width, f64::from(width) / 8.0);
            assert_eq!(
                crate::rejection::take_best_effort(),
                [(
                    crate::rejection::BestEffort::Approximated,
                    "unsupported Word border type 0xFF ignore semantics"
                )]
            );
        }
    }

    /// The projected table position and overlap of a row.
    fn position(row: &Row) -> serde_json::Value {
        let (position, overlap) = row.position.direct();
        serde_json::json!([position, overlap])
    }

    #[test]
    fn table_identity_ignores_position_padding_but_retains_anchor_changes() {
        let mut a = Row::default();
        let mut b = Row::default();
        a.apply(0x360d, &[0x20]).unwrap();
        b.apply(0x360d, &[0x2f]).unwrap();
        assert_eq!(a.identity, b.identity);
        assert_eq!(position(&a), position(&b));
        b.apply(0x360d, &[0x60]).unwrap();
        assert_ne!(a.identity, b.identity);
    }

    #[test]
    fn no_overlap_identity_uses_semantic_default_and_invalid_values_are_atomic() {
        let omitted = Row::default();
        let mut explicit_false = Row::default();
        explicit_false.apply(0x3465, &[0]).unwrap();
        assert_eq!(explicit_false.identity, omitted.identity);
        assert_eq!(position(&explicit_false), position(&omitted));

        let mut row = Row::default();
        row.apply(0x3465, &[1]).unwrap();
        assert_eq!(row.identity[&0x3465], vec![1]);
        assert_eq!(position(&row)[1], "never");
        let before = row.identity.clone();
        let before_position = position(&row);
        assert!(row.apply(0x3465, &[2]).is_err());
        assert!(row.apply(0x3465, &[]).is_err());
        assert_eq!(row.identity, before);
        assert_eq!(position(&row), before_position);

        row.apply(0x3465, &[0]).unwrap();
        assert_eq!(row.identity, omitted.identity);
        assert_eq!(position(&row), position(&omitted));
    }

    #[test]
    fn native_current_word_ignores_legacy_cant_split_and_orders_modern_records() {
        let mut row = Row::default();
        assert!(!row.apply_native_cant_split(0x3404, &[1]).unwrap());
        assert!(row.apply_native_cant_split(0x3403, &[1]).unwrap());
        assert!(!row.cant_split);

        assert!(row.apply_native_cant_split(0x3466, &[1]).unwrap());
        assert!(row.cant_split);
        assert!(row.apply_native_cant_split(0x3403, &[0]).unwrap());
        assert!(row.cant_split);
        assert!(row.apply_native_cant_split(0x3466, &[0]).unwrap());
        assert!(!row.cant_split);

        row.apply_native_cant_split(0x3466, &[1]).unwrap();
        assert!(row.apply_native_cant_split(0x3403, &[2]).is_err());
        assert!(row.apply_native_cant_split(0x3466, &[]).is_err());
        assert!(row.cant_split);
        row.reset_row_properties_at_tistd(0x563a);
        assert!(!row.cant_split);
    }

    #[test]
    fn tistd_retains_the_last_selected_table_style_without_claiming_projection() {
        let mut row = Row::default();
        row.cells.push(Cell {
            prepared_shading: Some(PreparedCellShading::Unsupported),
            width: 720,
            ..Cell::default()
        });
        assert_eq!(row.table_style, None);
        assert!(!row.apply(0x563a, &7u16.to_le_bytes()).unwrap());
        assert_eq!(row.table_style, Some(7));
        assert_eq!(row.cells[0].prepared_shading, None);
        assert_eq!(row.cells[0].width, 720);
        row.cells[0].prepared_shading = Some(PreparedCellShading::Unsupported);
        assert!(!row.apply(0x563a, &8u16.to_le_bytes()).unwrap());
        assert_eq!(row.table_style, Some(8));
        assert_eq!(row.cells[0].prepared_shading, None);
        assert_eq!(row.cells[0].width, 720);
        assert_eq!(row.identity[&0x563a], 8u16.to_le_bytes());
    }

    fn margin_cssa(first: u8, limit: u8, sides: u8, unit: u8, width: u16) -> [u8; 7] {
        let [lo, hi] = width.to_le_bytes();
        [6, first, limit, sides, unit, lo, hi]
    }

    fn modern_border(color: [u8; 3], width: u8) -> [u8; 8] {
        [color[0], color[1], color[2], 0, width, 1, 0, 0]
    }

    fn modern_table_borders(color: [u8; 3], width: u8) -> Vec<u8> {
        let mut operand = vec![48];
        for _ in 0..6 {
            operand.extend(modern_border(color, width));
        }
        operand
    }

    fn modern_cell_border(first: u8, limit: u8, sides: u8, color: [u8; 3], width: u8) -> Vec<u8> {
        let mut operand = vec![11, first, limit, sides];
        operand.extend(modern_border(color, width));
        operand
    }

    #[test]
    fn native_tistd_resets_preceding_direct_borders_but_keeps_tc80_layer() {
        let mut definition = vec![26, 0, 1, 0, 0, 0xe8, 3, 0, 0, 0, 0];
        for _ in 0..4 {
            definition.extend([8, 1, 6, 0]);
        }
        let mut row = Row::default();
        row.apply(0xd608, &definition).unwrap();
        assert!(row.cells[0].borders[0].is_some());

        assert_eq!(
            row.apply_style_aware_borders(0xd613, &modern_table_borders([0xff, 0x00, 0xff], 32),)
                .unwrap(),
            StyleAwareBorderApply::Handled
        );
        assert_eq!(
            row.apply_style_aware_borders(
                0xd62f,
                &modern_cell_border(0, 1, 0x0f, [0xff, 0x80, 0x00], 24),
            )
            .unwrap(),
            StyleAwareBorderApply::Handled
        );
        assert!(row.prepared_borders.iter().all(Option::is_some));
        assert!(row.cells[0].prepared_borders[..4]
            .iter()
            .all(Option::is_some));

        assert_eq!(
            row.apply_style_aware_borders(0x563a, &1u16.to_le_bytes())
                .unwrap(),
            StyleAwareBorderApply::Unhandled
        );
        row.apply(0x563a, &1u16.to_le_bytes()).unwrap();
        assert!(row.prepared_borders.iter().all(Option::is_none));
        assert!(row.cells[0].prepared_borders.iter().all(Option::is_none));
        assert!(
            row.cells[0].borders[0].is_some(),
            "TC80 survives separately"
        );
        assert_eq!(row.border_tistd_count, 1);

        row.apply_style_aware_borders(
            0xd62f,
            &modern_cell_border(0, 1, 0x0f, [0x00, 0xff, 0xff], 16),
        )
        .unwrap();
        assert!(row.cells[0].prepared_borders[..4]
            .iter()
            .all(Option::is_some));
    }

    #[test]
    fn prepared_cell_borders_follow_source_cell_edits_and_redefinition() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 3, 100, 0]).unwrap();
        row.apply_style_aware_borders(
            0xd62f,
            &modern_cell_border(1, 2, 0x0f, [0xff, 0x00, 0xff], 32),
        )
        .unwrap();
        row.apply(0x7621, &[0, 1, 100, 0]).unwrap();
        assert!(row.cells[2].prepared_borders[0].is_some());
        assert!(row.cells[0].prepared_borders[0].is_none());
        row.apply(0x5622, &[1, 2]).unwrap();
        assert!(row.cells[1].prepared_borders[0].is_some());

        row.apply(0xd608, &[6, 0, 1, 0, 0, 100, 0]).unwrap();
        assert_eq!(row.cells.len(), 1);
        assert!(row.cells[0].prepared_borders.iter().all(Option::is_none));
    }

    #[test]
    fn native_nil_diagonal_and_malformed_borders_retain_prior_unstyled_semantics() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 1, 100, 0]).unwrap();
        let mut nil = modern_cell_border(0, 1, 0x0f, [0, 0, 0], 8);
        nil[4..].fill(0xff);
        assert_eq!(
            row.apply_style_aware_borders(0xd62f, &nil).unwrap(),
            StyleAwareBorderApply::Handled
        );
        assert!(row.cells[0].prepared_borders[..4]
            .iter()
            .flatten()
            .copied()
            .all(PreparedBorder::is_nil));
        assert_eq!(
            row.apply_style_aware_borders(
                0xd62f,
                &modern_cell_border(0, 1, 0x10, [0xff, 0, 0], 8),
            )
            .unwrap(),
            StyleAwareBorderApply::Handled
        );
        assert!(row.cells[0].prepared_borders[4].is_some());
        assert!(row.apply_style_aware_borders(0xd613, &[48, 0]).is_err());
        assert!(row
            .apply_style_aware_borders(0xd62f, &modern_cell_border(0, 2, 0x0f, [0xff, 0, 0], 8),)
            .is_err());
    }

    #[test]
    fn native_margins_keep_nil_dxa_and_omission_distinct_until_resolution() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 3, 100, 0]).unwrap();
        assert!(row
            .apply_style_aware_margins(0xd634, &margin_cssa(0, 1, 0x0f, 0, 0))
            .unwrap());
        assert!(row
            .apply_style_aware_margins(0xd632, &margin_cssa(0, 1, 0x02, 0, 0))
            .unwrap());
        assert!(row
            .apply_style_aware_margins(0xd632, &margin_cssa(1, 2, 0x02, 3, 720))
            .unwrap());
        assert_eq!(row.margin_authored, 0x0f);
        assert_eq!(row.margin_nil, 0x0f);
        assert_eq!(row.cells[0].margins[1], None);
        assert_eq!(row.cells[0].margin_nil, 0x02);
        assert_eq!(row.cells[1].margins[1], Some(720));
        assert_eq!(row.cells[1].margin_nil, 0);
        assert_eq!(row.cells[2].margins[1], None);
        assert_eq!(row.cells[2].margin_nil, 0);

        let mut defaults = MarginPatch::default();
        defaults
            .apply_style(0xd634, &margin_cssa(0, 1, 0x02, 3, 360))
            .unwrap();
        let mut cells = MarginPatch::default();
        cells
            .apply_style(0xd63e, &margin_cssa(0, 1, 0x02, 3, 180))
            .unwrap();
        row.resolve_style_aware_margins(defaults, cells);
        assert_eq!(row.margins, [0; 4]);
        assert_eq!(row.cells[0].margins, [Some(0); 4]);
        assert_eq!(row.cells[1].margins[1], Some(720));
        assert_eq!(row.cells[2].margins[1], Some(180));
    }

    #[test]
    fn native_style_d634_nil_masks_inherited_dxa_and_resolves_zero() {
        let mut defaults = MarginPatch::default();
        defaults
            .apply_style(0xd634, &margin_cssa(0, 1, 0x02, 3, 720))
            .unwrap();
        defaults
            .apply_style(0xd634, &margin_cssa(0, 1, 0x02, 0, 0))
            .unwrap();
        let mut row = Row::default();
        row.apply(0x7621, &[0, 1, 100, 0]).unwrap();
        row.resolve_style_aware_margins(defaults, MarginPatch::default());
        assert_eq!(row.margins[1], 0);
        assert_eq!(row.cells[0].margins[1], Some(0));
    }

    #[test]
    fn native_tistd_resets_only_prepared_margins_and_preserves_geometry() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 1, 0xd0, 2]).unwrap();
        row.apply_style_aware_margins(0xd634, &margin_cssa(0, 1, 0x02, 3, 360))
            .unwrap();
        row.apply_style_aware_margins(0xd632, &margin_cssa(0, 1, 0x02, 3, 540))
            .unwrap();
        assert!(!row
            .apply_style_aware_margins(0x563a, &7u16.to_le_bytes())
            .unwrap());
        row.apply(0x563a, &7u16.to_le_bytes()).unwrap();
        assert_eq!(row.cells.len(), 1);
        assert_eq!(row.cells[0].width, 720);
        assert_eq!(row.margins, margin::DEFAULTS);
        assert_eq!(row.margin_authored, 0);
        assert_eq!(row.margin_nil, 0);
        assert_eq!(row.cells[0].margins, [None; 4]);
        assert_eq!(row.cells[0].margin_nil, 0);
    }

    #[test]
    fn prepared_cell_margins_follow_insert_delete_and_definition_ownership() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 3, 100, 0]).unwrap();
        for (cell, value) in [(0, 100), (1, 200), (2, 300)] {
            row.apply_style_aware_margins(0xd632, &margin_cssa(cell, cell + 1, 0x02, 3, value))
                .unwrap();
        }
        row.apply(0x7621, &[1, 1, 100, 0]).unwrap();
        assert_eq!(
            row.cells
                .iter()
                .map(|cell| cell.margins[1])
                .collect::<Vec<_>>(),
            [Some(100), None, Some(200), Some(300)]
        );
        row.apply(0x5622, &[0, 2]).unwrap();
        assert_eq!(
            row.cells
                .iter()
                .map(|cell| cell.margins[1])
                .collect::<Vec<_>>(),
            [Some(200), Some(300)]
        );
        row.apply(0xd608, &[6, 0, 1, 0, 0, 100, 0]).unwrap();
        assert_eq!(row.cells.len(), 1);
        assert_eq!(row.cells[0].margins, [None; 4]);
        assert_eq!(row.cells[0].margin_nil, 0);
    }

    #[test]
    fn native_margin_ranges_and_last_authored_state_are_checked() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 1, 100, 0]).unwrap();
        assert!(row
            .apply_style_aware_margins(0xd632, &margin_cssa(0, 2, 0x02, 3, 10))
            .is_err());
        assert!(row
            .apply_style_aware_margins(0xd634, &margin_cssa(0, 2, 0x02, 3, 10))
            .is_err());
        row.apply_style_aware_margins(0xd632, &margin_cssa(0, 1, 0x02, 3, 10))
            .unwrap();
        row.apply_style_aware_margins(0xd632, &margin_cssa(0, 1, 0x02, 0, 0))
            .unwrap();
        assert_eq!(row.cells[0].margins[1], None);
        assert_eq!(row.cells[0].margin_nil, 0x02);
        row.apply_style_aware_margins(0xd632, &margin_cssa(0, 1, 0x02, 3, 20))
            .unwrap();
        assert_eq!(row.cells[0].margins[1], Some(20));
        assert_eq!(row.cells[0].margin_nil, 0);
    }

    #[test]
    fn ttlp_retains_only_live_options_and_stays_behind_the_table_gate() {
        let mut row = Row::default();
        assert_eq!(row.table_style_options, None);
        assert!(!row.apply(0x740a, &[7, 0, 0x20, 0x03]).unwrap());
        assert_eq!(row.table_style_options, Some(0x0320));

        // TTlp is row-local and absent from the exhaustive adjacent-row table
        // identity in MS-DOC 2.4.3. Neither its historical itl nor its live
        // grfatl splits the logical table used for row/column conditions.
        let mut other = Row::default();
        other.apply(0x740a, &[0xff, 0xff, 0x40, 0]).unwrap();
        assert_eq!(row.identity, other.identity);
        assert!(!row.apply(0x740a, &[0xff, 0xff, 0x20, 0x03]).unwrap());
        assert!(row.apply(0x740a, &[0, 0, 0]).is_err());
        assert!(row.apply(0x740a, &[0, 0, 0, 0, 0]).is_err());
    }

    #[test]
    fn table_direction_components_follow_their_own_last_boolean_values() {
        let mut row = Row::default();
        row.apply(0x560b, &1u16.to_le_bytes()).unwrap();
        row.apply(0x560b, &0u16.to_le_bytes()).unwrap();
        assert!(!row.bidi);

        row.apply(0x5664, &1u16.to_le_bytes()).unwrap();
        row.apply(0x5664, &0u16.to_le_bytes()).unwrap();
        assert!(!row.bidi);

        row.apply(0x560b, &1u16.to_le_bytes()).unwrap();
        row.apply(0x5664, &0u16.to_le_bytes()).unwrap();
        assert!(row.bidi);
        row.apply(0x5664, &1u16.to_le_bytes()).unwrap();
        row.apply(0x560b, &0u16.to_le_bytes()).unwrap();
        assert!(row.bidi);
        row.apply(0x5664, &0u16.to_le_bytes()).unwrap();
        assert!(!row.bidi);
    }

    fn shade(pattern: u16) -> Vec<u8> {
        let mut b = vec![10, 0, 0, 0, 255, 0x12, 0x34, 0x56, 0];
        b.extend(pattern.to_le_bytes());
        b
    }
    fn raw_shade(pattern: u16) -> [u8; 10] {
        shade(pattern)[1..].try_into().unwrap()
    }
    fn raw_array(value: [u8; 10], count: usize) -> Vec<u8> {
        let mut operand = Vec::with_capacity(1 + count * 10);
        operand.push((count * 10) as u8);
        for _ in 0..count {
            operand.extend(value);
        }
        operand
    }
    fn style_aware_policy() -> TableShadingPolicy {
        TableShadingPolicy {
            effective_nfib: 0x00da,
            interpret_table_styles: true,
        }
    }

    #[test]
    fn empty_raw_segments_are_safe_on_short_rows_and_reset_only_their_cells() {
        for size in [0, 1, 21, 22, 23, 43, 44, 45, 63] {
            for (code, start, max) in [(0xd670, 0, 22), (0xd671, 22, 22), (0xd672, 44, 19)] {
                let mut row = Row {
                    cells: vec![
                        Cell {
                            prepared_shading: Some(PreparedCellShading::Unsupported),
                            ..Cell::default()
                        };
                        size
                    ],
                    ..Row::default()
                };
                assert_eq!(
                    row.apply_style_aware_shading(code, &[0], style_aware_policy())
                        .unwrap(),
                    StyleAwareShadingApply::Handled
                );
                for (index, cell) in row.cells.iter().enumerate() {
                    assert_eq!(
                        cell.prepared_shading,
                        Some(if (start..start + max).contains(&index) {
                            PreparedCellShading::StyleDeferred
                        } else {
                            PreparedCellShading::Unsupported
                        }),
                        "size {size}, code {code:#x}, cell {index}"
                    );
                }
            }
        }
    }

    #[test]
    fn prepared_shading_follows_source_cells_across_insert_delete_and_redefinition() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 3, 100, 0]).unwrap();
        let mut operand = vec![30];
        for pattern in [0, 1, 2] {
            operand.extend(raw_shade(pattern));
        }
        row.apply_style_aware_shading(0xd670, &operand, style_aware_policy())
            .unwrap();
        let original: Vec<_> = row
            .cells
            .iter()
            .map(|cell| cell.prepared_shading.clone())
            .collect();
        row.apply(0x7621, &[1, 1, 100, 0]).unwrap();
        assert_eq!(row.cells.len(), 4);
        assert_eq!(row.cells[0].prepared_shading, original[0]);
        assert_eq!(row.cells[1].prepared_shading, None);
        assert_eq!(row.cells[2].prepared_shading, original[1]);
        assert_eq!(row.cells[3].prepared_shading, original[2]);
        row.apply(0x5622, &[0, 2]).unwrap();
        assert_eq!(
            row.cells
                .iter()
                .map(|cell| cell.prepared_shading.clone())
                .collect::<Vec<_>>(),
            original[1..]
        );
        row.apply(0xd608, &[6, 0, 1, 0, 0, 100, 0]).unwrap();
        assert_eq!(row.cells.len(), 1);
        assert_eq!(row.cells[0].prepared_shading, None);
    }

    #[test]
    fn compatibility_shading_follows_source_cells_across_edits() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 3, 100, 0]).unwrap();
        row.apply(0x563a, &1u16.to_le_bytes()).unwrap();
        row.apply_style_aware_shading(0xd612, &raw_array(raw_shade(0), 3), style_aware_policy())
            .unwrap();
        let original: Vec<_> = row
            .cells
            .iter()
            .map(|cell| cell.compatibility_shading.clone())
            .collect();
        row.apply(0x7621, &[1, 1, 100, 0]).unwrap();
        assert_eq!(row.cells[0].compatibility_shading, original[0]);
        assert_eq!(row.cells[1].compatibility_shading, None);
        assert_eq!(row.cells[2].compatibility_shading, original[1]);
        assert_eq!(row.cells[3].compatibility_shading, original[2]);
        row.apply(0x5622, &[0, 2]).unwrap();
        assert_eq!(
            row.cells
                .iter()
                .map(|cell| cell.compatibility_shading.clone())
                .collect::<Vec<_>>(),
            original[1..]
        );
        row.apply(0xd608, &[6, 0, 1, 0, 0, 100, 0]).unwrap();
        assert_eq!(row.cells.len(), 1);
        assert_eq!(row.cells[0].compatibility_shading, None);
    }

    #[test]
    fn style_aware_raw_arrays_cover_all_three_bounded_segments() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 63, 1, 0]).unwrap();
        for (code, start, count) in [(0xd670, 0, 22), (0xd671, 22, 22), (0xd672, 44, 19)] {
            assert_eq!(
                row.apply_style_aware_shading(
                    code,
                    &raw_array(raw_shade(0), count),
                    style_aware_policy(),
                )
                .unwrap(),
                StyleAwareShadingApply::Handled
            );
            assert!(row.cells[start..start + count].iter().all(|cell| {
                matches!(
                    &cell.prepared_shading,
                    Some(PreparedCellShading::Explicit(shading))
                        if shading.direct_background().as_deref() == Some("123456")
                )
            }));
        }
    }

    #[test]
    fn style_aware_raw_nil_and_omitted_entries_defer_but_auto_clears() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 24, 1, 0]).unwrap();
        row.apply_style_aware_shading(0xd670, &raw_array(raw_shade(0), 22), style_aware_policy())
            .unwrap();
        row.apply_style_aware_shading(0xd671, &raw_array(raw_shade(0), 2), style_aware_policy())
            .unwrap();

        let nil = [255, 255, 255, 255, 255, 255, 255, 255, 0, 0];
        assert_eq!(
            row.apply_style_aware_shading(0xd670, &raw_array(nil, 1), style_aware_policy(),)
                .unwrap(),
            StyleAwareShadingApply::Handled
        );
        assert!(row.cells[..22].iter().all(|cell| matches!(
            cell.prepared_shading,
            Some(PreparedCellShading::StyleDeferred)
        )));
        assert!(matches!(
            row.cells[22].prepared_shading,
            Some(PreparedCellShading::Explicit(_))
        ));

        let auto = [0, 0, 0, 255, 0, 0, 0, 255, 0, 0];
        row.apply_style_aware_shading(0xd671, &raw_array(auto, 1), style_aware_policy())
            .unwrap();
        let Some(PreparedCellShading::Explicit(auto)) = &row.cells[22].prepared_shading else {
            panic!("ShdAuto must remain an explicit cell value");
        };
        assert_eq!(
            auto.direct_facts(),
            shading::DirectShadingFacts {
                pattern: "clear",
                foreground: shading::Color::Auto,
                background: shading::Color::Auto,
            }
        );
        assert!(matches!(
            row.cells[23].prepared_shading,
            Some(PreparedCellShading::StyleDeferred)
        ));
    }

    #[test]
    fn style_aware_shading_ignores_compatibility_ranges_and_preserves_raw_order() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 2, 1, 0]).unwrap();
        let mut direct = vec![12, 0, 1];
        direct.extend(raw_shade(0));

        row.apply_style_aware_shading(0xd670, &raw_array(raw_shade(0), 1), style_aware_policy())
            .unwrap();
        assert_eq!(
            row.apply_style_aware_shading(0xd62d, &direct, style_aware_policy())
                .unwrap(),
            StyleAwareShadingApply::HandledUnsupported
        );
        assert!(matches!(
            &row.cells[0].prepared_shading,
            Some(PreparedCellShading::Explicit(shading))
                if shading.direct_background().as_deref() == Some("123456")
        ));

        row.apply_style_aware_shading(
            0xd670,
            &raw_array([255, 255, 255, 255, 255, 255, 255, 255, 0, 0], 1),
            style_aware_policy(),
        )
        .unwrap();
        assert!(row.cells.iter().all(|cell| matches!(
            cell.prepared_shading,
            Some(PreparedCellShading::StyleDeferred)
        )));
    }

    #[test]
    fn style_aware_policy_is_explicit_and_leaves_legacy_application_unchanged() {
        for policy in [
            TableShadingPolicy {
                effective_nfib: 0x00d9,
                interpret_table_styles: true,
            },
            TableShadingPolicy {
                effective_nfib: 0x00da,
                interpret_table_styles: false,
            },
        ] {
            let mut row = Row::default();
            row.apply(0x7621, &[0, 1, 1, 0]).unwrap();
            assert_eq!(
                row.apply_style_aware_shading(0xd612, &shade(0), policy)
                    .unwrap(),
                StyleAwareShadingApply::Unhandled
            );
            assert!(row.apply(0xd612, &shade(0)).unwrap());
            assert!(row.cells[0].shading.is_some());
            assert!(row.cells[0].prepared_shading.is_none());
        }

        let mut enabled = Row::default();
        enabled.apply(0x7621, &[0, 1, 1, 0]).unwrap();
        assert_eq!(
            enabled
                .apply_style_aware_shading(0xd612, &[1, 0], style_aware_policy())
                .unwrap(),
            StyleAwareShadingApply::HandledUnsupported
        );
        assert!(enabled.cells[0].shading.is_none());
    }

    #[test]
    fn only_zero_default_cell_spacing_is_admitted() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 1, 100, 0]).unwrap();
        for fts in [0x00, 0x03, 0x13] {
            assert!(row.apply(0xd633, &[6, 0, 1, 0x0f, fts, 0, 0]).unwrap());
        }
        for operand in [
            &[6, 0, 1, 0x0f, 0x03, 1, 0][..],
            &[6, 0, 1, 0x0f, 0x01, 0, 0],
            &[6, 0, 1, 0x01, 0x03, 0, 0],
            &[6, 1, 2, 0x0f, 0x03, 0, 0],
            &[5, 0, 1, 0x0f, 0x03, 0, 0],
            &[6, 0, 1, 0x0f, 0x03, 0],
        ] {
            assert!(!row.apply(0xd633, operand).unwrap(), "{operand:02x?}");
        }
    }

    #[test]
    fn modern_compatibility_shading_supplies_raw_nil_fallback_only_under_a_style() {
        let nil = [255, 255, 255, 255, 255, 255, 255, 255, 0, 0];
        // Without a style the Raw array decides an explicit cell, and the
        // modern array is ignored there in either order.
        for modern_first in [true, false] {
            let mut no_style = Row::default();
            no_style.apply(0x7621, &[0, 2, 100, 0]).unwrap();
            assert_eq!(no_style.table_style, None);
            let mut raw = raw_array(raw_shade(1), 1);
            raw[0] = 20;
            raw.extend(nil);
            let steps: [(u16, Vec<u8>); 2] = [(0xd612, raw_array(raw_shade(0), 2)), (0xd670, raw)];
            let order: Vec<_> = if modern_first {
                steps.iter().collect()
            } else {
                steps.iter().rev().collect()
            };
            for (code, operand) in order {
                assert_eq!(
                    no_style
                        .apply_style_aware_shading(*code, operand, style_aware_policy())
                        .unwrap(),
                    StyleAwareShadingApply::Handled
                );
            }
            assert!(matches!(
                no_style.cells[0].prepared_shading,
                Some(PreparedCellShading::Explicit(ref shading))
                    if shading.direct_facts().pattern != "clear"
            ));
            // A styleless Raw ShdNil has no evidenced RGB fallback.
            assert_eq!(
                no_style.cells[1].prepared_shading,
                Some(PreparedCellShading::Unsupported),
                "modern first: {modern_first}"
            );
        }
        // A styleless modern array alone leaves no prepared cell shading.
        let mut alone = Row::default();
        alone.apply(0x7621, &[0, 1, 1, 0]).unwrap();
        assert_eq!(
            alone
                .apply_style_aware_shading(0xd612, &shade(0), style_aware_policy())
                .unwrap(),
            StyleAwareShadingApply::Handled
        );
        assert_eq!(alone.cells[0].prepared_shading, None);

        let mut raw_nil = Row::default();
        raw_nil.apply(0x7621, &[0, 1, 1, 0]).unwrap();
        raw_nil.apply(0x563a, &1u16.to_le_bytes()).unwrap();
        assert_eq!(
            raw_nil
                .apply_style_aware_shading(0xd612, &shade(0), style_aware_policy())
                .unwrap(),
            StyleAwareShadingApply::Handled
        );
        assert_eq!(
            raw_nil
                .apply_style_aware_shading(0xd670, &raw_array(nil, 1), style_aware_policy())
                .unwrap(),
            StyleAwareShadingApply::Handled
        );
        assert!(matches!(
            raw_nil.cells[0].prepared_shading,
            Some(PreparedCellShading::Explicit(ref shading))
                if shading.direct_background().as_deref() == Some("123456")
        ));
    }

    #[test]
    fn modern_compatibility_clear_auto_shading_is_a_style_checked_fallback() {
        // [MS-DOC] 2.6.3 writes ShdAuto (clear pattern, cvAuto colors) for
        // non-shaded cells of the compatibility arrays. It is admitted as a
        // Raw ShdNil fallback that the story resolves against the style fill
        // instead of failing the whole document.
        let auto = [0, 0, 0, 255, 0, 0, 0, 255, 0, 0];
        let nil = [255, 255, 255, 255, 255, 255, 255, 255, 0, 0];
        for compat in [0xd612, 0xd616, 0xd60c] {
            let mut row = Row::default();
            row.apply(0x7621, &[0, 46, 1, 0]).unwrap();
            row.apply(0x563a, &1u16.to_le_bytes()).unwrap();
            assert_eq!(
                row.apply_style_aware_shading(compat, &raw_array(auto, 1), style_aware_policy())
                    .unwrap(),
                StyleAwareShadingApply::Handled
            );
            let raw = match compat {
                0xd616 => 0xd671,
                0xd60c => 0xd672,
                _ => 0xd670,
            };
            assert_eq!(
                row.apply_style_aware_shading(raw, &raw_array(nil, 1), style_aware_policy())
                    .unwrap(),
                StyleAwareShadingApply::Handled
            );
            let start = match compat {
                0xd616 => 22,
                0xd60c => 44,
                _ => 0,
            };
            assert_eq!(
                row.cells[start].prepared_shading,
                Some(PreparedCellShading::CompatibilityAuto)
            );
        }
    }

    #[test]
    fn modern_compatibility_shading_replaces_segments_and_raw_values_override_it() {
        let new_row = || {
            let mut row = Row::default();
            row.apply(0x7621, &[0, 46, 1, 0]).unwrap();
            row.apply(0x563a, &1u16.to_le_bytes()).unwrap();
            row
        };
        let nil = [255, 255, 255, 255, 255, 255, 255, 255, 0, 0];
        let auto = [0, 0, 0, 255, 0, 0, 0, 255, 0, 0];

        for (compat, raw, start) in [
            (0xd612, 0xd670, 0),
            (0xd616, 0xd671, 22),
            (0xd60c, 0xd672, 44),
        ] {
            let mut row = new_row();
            row.apply_style_aware_shading(
                compat,
                &raw_array(raw_shade(0), 2),
                style_aware_policy(),
            )
            .unwrap();
            row.apply_style_aware_shading(raw, &raw_array(nil, 2), style_aware_policy())
                .unwrap();
            assert!(row.cells[start..start + 2].iter().all(|cell| matches!(
                &cell.prepared_shading,
                Some(PreparedCellShading::Explicit(shading)) if shading.direct_background().as_deref() == Some("123456")
            )));
            let mut empty = new_row();
            empty
                .apply_style_aware_shading(
                    compat,
                    &raw_array(raw_shade(0), 2),
                    style_aware_policy(),
                )
                .unwrap();
            empty
                .apply_style_aware_shading(compat, &[0], style_aware_policy())
                .unwrap();
            empty
                .apply_style_aware_shading(raw, &raw_array(nil, 2), style_aware_policy())
                .unwrap();
            assert!(empty.cells[start..start + 2].iter().all(|cell| matches!(
                cell.prepared_shading,
                Some(PreparedCellShading::StyleDeferred)
            )));
            let mut override_row = new_row();
            override_row
                .apply_style_aware_shading(
                    compat,
                    &raw_array(raw_shade(0), 2),
                    style_aware_policy(),
                )
                .unwrap();
            override_row
                .apply_style_aware_shading(raw, &raw_array(auto, 1), style_aware_policy())
                .unwrap();
            assert!(matches!(
                override_row.cells[start].prepared_shading,
                Some(PreparedCellShading::Explicit(_))
            ));
            assert!(matches!(
                override_row.cells[start + 1].prepared_shading,
                Some(PreparedCellShading::StyleDeferred)
            ));
        }

        let mut row = new_row();
        row.apply_style_aware_shading(0xd612, &raw_array(raw_shade(0), 1), style_aware_policy())
            .unwrap();
        row.apply(0x563a, &2u16.to_le_bytes()).unwrap();
        row.apply_style_aware_shading(0xd670, &raw_array(nil, 1), style_aware_policy())
            .unwrap();
        assert!(matches!(
            row.cells[0].prepared_shading,
            Some(PreparedCellShading::StyleDeferred)
        ));

        let mut reverse = Row::default();
        reverse.apply(0x7621, &[0, 1, 1, 0]).unwrap();
        reverse.apply(0x563a, &1u16.to_le_bytes()).unwrap();
        reverse
            .apply_style_aware_shading(0xd670, &raw_array(nil, 1), style_aware_policy())
            .unwrap();
        assert_eq!(
            reverse
                .apply_style_aware_shading(
                    0xd612,
                    &raw_array(raw_shade(0), 1),
                    style_aware_policy(),
                )
                .unwrap(),
            StyleAwareShadingApply::Handled
        );
        assert!(matches!(
            &reverse.cells[0].prepared_shading,
            Some(PreparedCellShading::Explicit(shading))
                if shading.direct_background().as_deref() == Some("123456")
        ));

        let mut reverse_tail = Row::default();
        reverse_tail.apply(0x7621, &[0, 3, 1, 0]).unwrap();
        reverse_tail.apply(0x563a, &1u16.to_le_bytes()).unwrap();
        reverse_tail
            .apply_style_aware_shading(0xd670, &raw_array(nil, 3), style_aware_policy())
            .unwrap();
        reverse_tail
            .apply_style_aware_shading(0xd612, &raw_array(raw_shade(0), 3), style_aware_policy())
            .unwrap();
        reverse_tail
            .apply_style_aware_shading(0xd612, &raw_array(raw_shade(0), 1), style_aware_policy())
            .unwrap();
        assert!(matches!(
            reverse_tail.cells[0].prepared_shading,
            Some(PreparedCellShading::Explicit(_))
        ));
        assert!(reverse_tail.cells[1..3].iter().all(|cell| matches!(
            cell.prepared_shading,
            Some(PreparedCellShading::StyleDeferred)
        )));
        reverse_tail
            .apply_style_aware_shading(0xd612, &[0], style_aware_policy())
            .unwrap();
        assert!(reverse_tail.cells.iter().all(|cell| matches!(
            cell.prepared_shading,
            Some(PreparedCellShading::StyleDeferred)
        )));

        for (size, code) in [(0, 0xd616), (1, 0xd616), (22, 0xd616), (44, 0xd60c)] {
            let mut short = Row::default();
            if size > 0 {
                short.apply(0x7621, &[0, size as u8, 1, 0]).unwrap();
            }
            short.apply(0x563a, &1u16.to_le_bytes()).unwrap();
            assert_eq!(
                short
                    .apply_style_aware_shading(code, &[0], style_aware_policy())
                    .unwrap(),
                StyleAwareShadingApply::Handled
            );
            assert!(short
                .apply_style_aware_shading(
                    code,
                    &[10, 0, 0, 0, 255, 1, 2, 3, 0, 0, 0],
                    style_aware_policy()
                )
                .is_err());
        }
    }

    #[test]
    fn native_tistd_resets_preceding_whole_table_shading_and_keeps_a_later_one() {
        let whole = shade(0);

        let mut before = Row::default();
        assert_eq!(
            before
                .apply_style_aware_shading(0xd660, &whole, style_aware_policy())
                .unwrap(),
            StyleAwareShadingApply::Unhandled
        );
        assert!(before.apply(0xd660, &whole).unwrap());
        assert!(before.shading.is_some());
        before.apply(0x563a, &1u16.to_le_bytes()).unwrap();
        assert!(before.shading.is_none());

        let mut after = Row::default();
        after.apply(0x563a, &1u16.to_le_bytes()).unwrap();
        // After a table style the property is read like any other: Word
        // paints table-level shading only between spaced cells.
        assert_eq!(
            after
                .apply_style_aware_shading(0xd660, &whole, style_aware_policy())
                .unwrap(),
            StyleAwareShadingApply::Unhandled
        );
        assert!(after.apply(0xd660, &whole).unwrap());
        assert!(after.shading.is_some());

        let mut no_style = Row::default();
        assert_eq!(
            no_style
                .apply_style_aware_shading(0xd660, &whole, style_aware_policy())
                .unwrap(),
            StyleAwareShadingApply::Unhandled
        );
        assert!(no_style.apply(0xd660, &whole).unwrap());
        assert!(no_style.shading.is_some());
    }

    #[test]
    fn style_aware_raw_arrays_reject_malformed_and_bound_unsupported_patterns() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 63, 1, 0]).unwrap();
        for code in [0xd670, 0xd671, 0xd672] {
            assert!(row
                .apply_style_aware_shading(code, &[], style_aware_policy())
                .is_err());
            assert!(row
                .apply_style_aware_shading(code, &[1, 0], style_aware_policy())
                .is_err());
        }
        assert!(row
            .apply_style_aware_shading(0xd670, &raw_array(raw_shade(0), 23), style_aware_policy(),)
            .is_err());
        assert!(row
            .apply_style_aware_shading(0xd672, &raw_array(raw_shade(0), 20), style_aware_policy(),)
            .is_err());

        assert_eq!(
            row.apply_style_aware_shading(
                0xd670,
                &raw_array(raw_shade(0x23), 1),
                style_aware_policy(),
            )
            .unwrap(),
            StyleAwareShadingApply::HandledUnsupported
        );
        assert!(matches!(
            row.cells[0].prepared_shading,
            Some(PreparedCellShading::Unsupported)
        ));
        assert_eq!(
            row.apply_style_aware_shading(
                0xd670,
                &raw_array(raw_shade(0xffff), 1),
                style_aware_policy(),
            )
            .unwrap(),
            StyleAwareShadingApply::Handled
        );
        assert!(matches!(
            row.cells[0].prepared_shading,
            Some(PreparedCellShading::Explicit(_))
        ));
        assert!(
            row.apply_style_aware_shading(
                0xd670,
                &raw_array(raw_shade(0x3e), 1),
                style_aware_policy(),
            )
            .is_err()
        );

        let mut one = Row::default();
        one.apply(0x7621, &[0, 1, 1, 0]).unwrap();
        assert!(one
            .apply_style_aware_shading(0xd671, &raw_array(raw_shade(0), 1), style_aware_policy(),)
            .is_err());
    }
    #[test]
    fn shading_arrays_cover_three_segments_and_clear_omitted_segment_tails() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 63, 1, 0]).unwrap();
        for (code, index) in [(0xd612, 0), (0xd616, 22), (0xd60c, 44)] {
            assert!(row.apply(code, &shade(0)).unwrap());
            assert!(row.cells[index]
                .shading
                .as_ref()
                .unwrap()
                .direct_background()
                .is_some_and(|fill| fill == "123456"));
            assert!(row.cells[index + 1].shading.is_none());
        }
        assert!(row.apply(0xd609, &[2, 0xe0, 0]).unwrap()); // Ico yellow background.
        assert!(row.cells[0]
            .shading
            .as_ref()
            .unwrap()
            .direct_background()
            .is_some_and(|fill| fill == "ffff00"));
        assert!(row.cells[22].shading.is_some());
        assert!(row.cells[44].shading.is_some());
        assert!(row.apply(0xd612, &[0]).unwrap());
        assert!(row.cells[0].shading.is_none());
        assert!(row.cells[22].shading.is_some());
        assert!(row.cells[44].shading.is_some());
        let mut longer = vec![20];
        longer.extend(&shade(0)[1..]);
        longer.extend(&shade(0)[1..]);
        assert!(row.apply(0xd612, &longer).unwrap());
        assert!(row.cells[1].shading.is_some());
        assert!(row.apply(0xd612, &shade(0)).unwrap());
        assert!(row.cells[0].shading.is_some());
        assert!(row.cells[1].shading.is_none());
        let mut empty = Row::default();
        assert!(empty.apply(0xd616, &[0]).unwrap());
        assert!(empty.apply(0xd60c, &[0]).unwrap());
    }
    #[test]
    fn shading_ranges_start_alternation_at_the_first_selected_cell() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 6, 1, 0]).unwrap();
        let mut b = vec![12, 1, 6];
        b.extend(&shade(0)[1..]);
        assert!(row.apply(0xd62e, &b).unwrap());
        assert_eq!(
            row.cells
                .iter()
                .map(|c| c.shading.is_some())
                .collect::<Vec<_>>(),
            [false, true, false, true, false, true]
        );
        b[1] = 0;
        b[2] = 6;
        assert!(row.apply(0xd62d, &b).unwrap());
        assert!(row.cells.iter().all(|c| c.shading.is_some()));
        // Defined but unmappable patterns clear the stale value and warn.
        b[11] = 0x23;
        assert!(!row.apply(0xd62d, &b).unwrap());
        assert!(row.cells.iter().all(|c| c.shading.is_none()));
    }
    #[test]
    fn shading_bad_lengths_and_out_of_range_cells_reject() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 63, 1, 0]).unwrap();
        for code in [0xd609, 0xd612, 0xd616, 0xd60c, 0xd660, 0xd62d, 0xd62e] {
            assert!(row.apply(code, &[]).is_err());
            assert!(row.apply(code, &[1, 0]).is_err());
        }
        let mut b = vec![200];
        b.resize(201, 0);
        assert!(row.apply(0xd60c, &b).is_err());
        let mut few = Row::default();
        few.apply(0x7621, &[0, 1, 1, 0]).unwrap();
        assert!(few.apply(0xd616, &shade(0)).is_err());
        let mut b = vec![12, 1, 2];
        b.extend(&shade(0)[1..]);
        assert!(few.apply(0xd62d, &b).is_err());
        assert!(!few.apply(0xd670, &shade(0)).unwrap()); // No guessed raw/style cascade.
    }
    #[test]
    fn definition_edges_do_not_subtract_the_origin_gap_twice() {
        let mut row = Row::default();
        // One column with outer edges at 100 and 1100, no explicit TC80.
        row.apply(0xd608, &[6, 0, 1, 100, 0, 0x4c, 4]).unwrap();
        row.apply(0x9602, &[108, 0]).unwrap();
        assert_eq!(row.origin(), 100);
        assert_eq!(row.cells[0].width, 1000);
        row.apply(0x9601, &[208, 0]).unwrap();
        assert_eq!(row.origin(), 100);
    }
    #[test]
    fn unknown_old_border_sides_are_warned_not_reinterpreted_as_modern_diagonals() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 1, 100, 0]).unwrap();
        assert!(!row.apply(0xd620, &[7, 0, 1, 16, 8, 1, 0, 0]).unwrap());
        assert!(row.cells[0].borders.iter().all(Option::is_none));
        assert!(row
            .apply(0xd62f, &[11, 0, 1, 16, 0, 0, 0, 0, 8, 1, 0, 0])
            .unwrap());
        assert!(row.cells[0].borders[4].is_some());
    }
    #[test]
    fn cell_edits_preserve_widths_and_merge_primary() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 3, 0xa0, 5]).unwrap();
        row.apply(0x7623, &[1, 2, 0xd0, 2]).unwrap();
        row.apply(0x5624, &[0, 2]).unwrap();
        assert_eq!(
            row.cells.iter().map(|c| c.width).collect::<Vec<_>>(),
            [1440, 720, 1440]
        );
        assert_eq!(
            row.cells.iter().map(|c| c.flags & 3).collect::<Vec<_>>(),
            [HORZ_MERGE_FIRST, HORZ_MERGE_CONTINUED, 0]
        );
        assert!(row.apply(0x5622, &[0, 3]).is_err());
        assert!(row.apply(0x7621, &[0, 64, 1, 0]).is_err());
    }
    #[test]
    fn preferred_widths_follow_prl_order_without_changing_physical_edges() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 3, 0xa0, 5]).unwrap();
        let physical = row.cells.iter().map(|c| c.width).collect::<Vec<_>>();
        row.apply(0xf614, &[2, 0xc4, 9]).unwrap(); // 50% table width.
        row.apply(0xd635, &[5, 0, 2, 3, 0xd0, 2]).unwrap();
        assert_eq!(row.preferred_width, Some(PreferredWidth::Percent(2500)));
        assert_eq!(
            row.cells.iter().map(|c| c.preferred).collect::<Vec<_>>(),
            [
                Some(PreferredWidth::Dxa(720)),
                Some(PreferredWidth::Dxa(720)),
                None
            ]
        );
        assert_eq!(
            row.cells.iter().map(|c| c.width).collect::<Vec<_>>(),
            physical
        );

        // A later insertion carries no preference; delete/range operations address
        // the then-current cells, and a later TDefTable replaces earlier facts.
        row.apply(0x7621, &[1, 1, 100, 0]).unwrap();
        assert_eq!(row.cells[1].preferred, None);
        row.apply(0xd635, &[5, 1, 3, 2, 0x88, 0x13]).unwrap();
        assert_eq!(row.cells[1].preferred, Some(PreferredWidth::Percent(5000)));
        assert_eq!(row.cells[2].preferred, Some(PreferredWidth::Percent(5000)));
        row.apply(0x5622, &[1, 3]).unwrap();
        assert_eq!(row.cells.len(), 2);
        row.apply(0xd608, &[6, 0, 1, 0, 0, 0xe8, 3]).unwrap();
        assert_eq!(row.cells[0].preferred, None);
    }

    #[test]
    fn cell_width_operand_rejects_bad_lengths_ranges_and_units_atomically() {
        let mut row = Row::default();
        row.apply(0x7621, &[0, 2, 100, 0]).unwrap();
        for operand in [
            &[4, 0, 1, 3, 100][..],
            &[5, 0, 3, 3, 100, 0],
            &[5, 1, 0, 3, 100, 0],
            &[5, 0, 1, 2, 0x89, 0x13],
            &[5, 0, 1, 1, 1, 0],
        ] {
            assert!(row.apply(0xd635, operand).is_err());
            assert!(row.cells.iter().all(|c| c.preferred.is_none()));
        }
        // TablePart nil ignores its payload and clears a prior preference.
        row.apply(0xd635, &[5, 0, 2, 3, 100, 0]).unwrap();
        row.apply(0xd635, &[5, 0, 2, 0, 0xff, 0xff]).unwrap();
        assert!(row.cells.iter().all(|c| c.preferred.is_none()));
    }

    #[test]
    fn tc80_width_unit_is_typed_independently_of_grid_width() {
        // One physical 1000-twip cell and a TC80 dxa preference above the
        // tighter 31,680-twip FtsWWidth_TablePart maximum.
        let mut operand = vec![26, 0, 1, 0, 0, 0xe8, 3];
        operand.extend((3u16 << 9).to_le_bytes());
        operand.extend((i16::MAX as u16).to_le_bytes());
        operand.resize(27, 0);
        let mut row = Row::default();
        row.apply(0xd608, &operand).unwrap();
        assert_eq!(row.cells[0].width, 1000);
        assert_eq!(
            row.cells[0].preferred,
            Some(PreferredWidth::Dxa(i16::MAX as u16))
        );
    }
    #[test]
    fn tc80_rejects_reserved_vertical_merge_only_for_used_descriptors() {
        fn definition(flags: &[u16]) -> Vec<u8> {
            let mut operand = vec![0, 0, 1, 0, 0, 0xe8, 3];
            for flags in flags {
                operand.extend(flags.to_le_bytes());
                operand.resize(operand.len() + 18, 0);
            }
            let cb = (operand.len() - 1) as u16;
            operand[..2].copy_from_slice(&cb.to_le_bytes());
            operand
        }

        for vertical_merge in [0, 1, 3] {
            let mut row = Row::default();
            row.apply(0xd608, &definition(&[vertical_merge << 5]))
                .unwrap();
            assert_eq!((row.cells[0].flags >> 5) & 3, vertical_merge);
        }
        assert!(Row::default()
            .apply(0xd608, &definition(&[2 << 5]))
            .is_err());

        // [MS-DOC] 2.9.321 ignores TC80 entries beyond NumberOfColumns.
        let mut excess = Row::default();
        excess.apply(0xd608, &definition(&[0, 2 << 5])).unwrap();
        assert_eq!(excess.cells.len(), 1);

        // A wholly omitted rgTc80 uses the default TC80 formatting.
        let mut omitted = Row::default();
        omitted.apply(0xd608, &definition(&[])).unwrap();
        assert_eq!(omitted.cells[0].flags, 0);
        assert_eq!(omitted.cells[0].preferred, None);

        // rgTc80 is an array of complete 20-byte TC80 structures. A partial
        // descriptor for a used column is malformed rather than omitted.
        for partial in 1..20 {
            let mut definition = definition(&[]);
            definition.resize(definition.len() + partial, 0);
            let cb = (definition.len() - 1) as u16;
            definition[..2].copy_from_slice(&cb.to_le_bytes());
            assert!(Row::default().apply(0xd608, &definition).is_err());
        }
    }
    #[test]
    fn depth_is_direct_and_bounded() {
        let mut p = Properties::default();
        p.apply(0x2416, &[1]).unwrap();
        assert_eq!(p.depth().unwrap(), 1);
        p.apply(0x6649, &2u32.to_le_bytes()).unwrap();
        p.apply(0x664a, &(-1i32).to_le_bytes()).unwrap();
        assert_eq!(p.depth().unwrap(), 1);
        p.apply(0x6649, &u32::MAX.to_le_bytes()).unwrap();
        assert!(p.depth().is_err());
    }

    #[test]
    fn border_color_arrays_refine_tc80_borders_per_cell_and_side() {
        // Two cells: cell 0 has single red-ico top and nil left borders,
        // cell 1 has none (type 0) top and nil left.
        let mut definition = vec![50, 0, 2, 0, 0, 0xe8, 3, 0xd0, 7];
        definition.extend([
            0, 0, 0, 0, 8, 1, 6, 0, 255, 255, 255, 255, 8, 1, 6, 0, 8, 1, 6, 0,
        ]);
        definition.extend([
            0, 0, 0, 0, 8, 0, 0, 0, 255, 255, 255, 255, 8, 1, 6, 0, 8, 1, 6, 0,
        ]);
        let color = |cell: &Cell, side: usize| cell.borders[side].as_ref().unwrap().direct_spec();
        let cv = |values: [[u8; 4]; 2]| {
            let mut operand = vec![8];
            values.iter().for_each(|value| operand.extend(value));
            operand
        };
        let mut row = Row::default();
        row.apply(0xd608, &definition).unwrap();
        assert_eq!(color(&row.cells[0], 0).color.as_deref(), Some("ff0000"));

        // sprmTBrcTopCv: RGB replaces the Ico color, keeping type and width;
        // a color for a cleared border and the no-border value over a
        // cleared border are inert.
        assert!(row
            .apply(0xd61a, &cv([[0x12, 0x34, 0x56, 0], [0, 0, 0, 0]]))
            .unwrap());
        let top = color(&row.cells[0], 0);
        assert_eq!(
            (top.color.as_deref(), top.style.as_str(), top.width),
            (Some("123456"), "single", 1.0)
        );
        assert_eq!(color(&row.cells[1], 0).style, "none");
        // cvAuto is an automatic color, not black.
        assert!(row.apply(0xd61a, &cv([[0, 0, 0, 0xff], [255; 4]])).unwrap());
        assert_eq!(color(&row.cells[0], 0).color, None);
        assert_eq!(color(&row.cells[1], 0).style, "none");
        // sprmTBrcLeftCv addresses the logical-left side only.
        assert!(row.apply(0xd61b, &cv([[255; 4], [255; 4]])).unwrap());
        assert_eq!(color(&row.cells[0], 1).style, "nil");
        // sprmTBrcRightCv / BottomCv address their own sides.
        assert!(row
            .apply(0xd61d, &cv([[0, 0xff, 0, 0], [0, 0, 0xff, 0]]))
            .unwrap());
        assert_eq!(color(&row.cells[0], 3).color.as_deref(), Some("00ff00"));
        assert_eq!(color(&row.cells[1], 3).color.as_deref(), Some("0000ff"));
        assert_eq!(color(&row.cells[0], 2).color.as_deref(), Some("ff0000"));

        // The no-border value over a visible border has no documented
        // precedence: the row stays unsupported without partial changes.
        assert!(!row.apply(0xd61c, &cv([[1, 2, 3, 0], [255; 4]])).unwrap());
        assert_eq!(color(&row.cells[0], 2).color.as_deref(), Some("ff0000"));
        // A style-aware cell assignment is resolved later; refining the TC80
        // layer beneath it would be silently lost.
        let assignment = [11, 0, 1, 0x01, 0, 0, 0, 0, 8, 1, 0, 0];
        assert_eq!(
            row.apply_style_aware_borders(0xd62f, &assignment).unwrap(),
            StyleAwareBorderApply::Handled
        );
        assert!(!row
            .apply(0xd61a, &cv([[1, 2, 3, 0], [1, 2, 3, 0]]))
            .unwrap());
        // The array must cover exactly the row's cells with valid COLORREFs.
        for operand in [
            vec![4, 0, 0, 0, 0],
            vec![12; 13],
            vec![8, 0, 0, 0, 1, 0, 0, 0, 0],
            vec![],
        ] {
            assert!(row.apply(0xd61a, &operand).is_err());
        }
    }
    #[test]
    fn a_zero_tc80_edge_and_its_color_leave_the_border_to_the_table() {
        let mut definition = vec![26, 0, 1, 0, 0, 0xe8, 3, 0, 0, 0, 0];
        definition.extend([0, 0, 0, 0, 255, 255, 255, 255, 0, 0, 0, 0, 0, 0, 0, 0]);
        let mut row = Row::default();
        row.apply(0xd608, &definition).unwrap();
        assert!(row.cells[0].borders[0].is_none());
        assert!(row.cells[0].borders[1].as_ref().unwrap().is_cleared());
        // cvAuto and a color have no border of the cell to change; the
        // no-border value is a cleared edge above the table's border.
        for color in [[0, 0, 0, 0xff], [1, 2, 3, 0]] {
            let operand = [&[4][..], &color].concat();
            assert!(row.apply(0xd61a, &operand).unwrap());
            assert!(row.cells[0].borders[0].is_none());
        }
        assert!(row.apply(0xd61c, &[4, 255, 255, 255, 255]).unwrap());
        assert!(row.cells[0].borders[2].as_ref().unwrap().is_cleared());
    }
}
