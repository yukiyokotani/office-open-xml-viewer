//! Bounded DOC table-style character and paragraph formatting. [MS-DOC]
//! 2.4.6.6 and 2.9.41 define conditional order and CNFOperand framing;
//! 2.9.340 requires sprmTIstd inside UpxTapx to be ignored.

use super::{cnf, tapx};
use super::{Formatting, Properties, Sprms, MAX_TABLE_AWARE_CACHE_ENTRIES};
use crate::doc::{paragraph, sprm, table, u16_at, unsupported};
use std::collections::{BTreeMap, BTreeSet};
use std::rc::Rc;

#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub(in crate::doc) struct TableFormattingKey {
    pub(super) selected_style: usize,
    pub(super) matches: [Option<u16>; 5],
}

impl TableFormattingKey {
    #[cfg(test)]
    pub(super) fn unconditional(selected_style: usize) -> Self {
        Self {
            selected_style,
            matches: [None; 5],
        }
    }
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(super) struct Bands {
    pub(super) horizontal: Option<u8>,
    pub(super) vertical: Option<u8>,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(in crate::doc) struct ConditionalTableBorders {
    /// Fixed slots in [MS-DOC] 2.4.6.6 application order: first column,
    /// last column, first row, last row. Keeping these inline makes the table
    /// style cache independent of the number and serialization order of TCnf
    /// records.
    pub(in crate::doc) sides: [[Option<table::PreparedBorder>; 6]; 4],
    pub(in crate::doc) present: u8,
}

fn conditional_border_index(condition: u16) -> Option<usize> {
    match condition {
        crate::doc::table_style_condition::FIRST_COLUMN => Some(0),
        crate::doc::table_style_condition::LAST_COLUMN => Some(1),
        crate::doc::table_style_condition::FIRST_ROW => Some(2),
        crate::doc::table_style_condition::LAST_ROW => Some(3),
        _ => None,
    }
}

#[derive(Clone)]
enum TableStyleShading {
    /// Authored ShdNil is retained as property presence even though its value
    /// is ignored when the selected style is finally applied.
    Nil,
    Value(table::Shading),
}

#[derive(Clone)]
pub(super) struct Profile {
    unconditional: Properties,
    conditional: BTreeMap<u16, Properties>,
    pub(super) conditional_paragraph_alignment: BTreeMap<u16, paragraph::AlignmentPatch>,
    condition_presence: u16,
    bands: Bands,
    pub(super) paragraph_alignment: Option<paragraph::AlignmentPatch>,
    // [MS-DOC] 2.6.2 sprmPDyaBefore/After: table-style spacing is the base
    // for paragraph-style and direct PAPX overrides (2.4.6.6 Part 1).
    pub(super) paragraph_before: Option<u16>,
    pub(super) paragraph_after: Option<u16>,
    table_shading: Option<TableStyleShading>,
    table_default_margins: table::MarginPatch,
    table_style_margins: table::MarginPatch,
    conditional_first_row_margins: Option<table::MarginPatch>,
    table_borders: [Option<table::PreparedBorder>; 6],
    conditional_table_borders: ConditionalTableBorders,
    conditional_table_shading: BTreeMap<u16, table::Shading>,
    conditional_table_shading_nil: BTreeSet<u16>,
    /// Last unconditional sprmTWidthIndent and sprmTWidthBefore in
    /// base-to-child order.
    preferred_indent: Option<table::PreferredIndent>,
    preferred_before: Option<Option<table::PreferredWidth>>,
    unsupported_character: bool,
    unsupported_paragraph: bool,
    unsupported_table: bool,
}

impl Default for Profile {
    fn default() -> Self {
        Self {
            unconditional: Properties::sparse(),
            conditional: BTreeMap::new(),
            conditional_paragraph_alignment: BTreeMap::new(),
            condition_presence: 0,
            bands: Bands::default(),
            paragraph_alignment: None,
            paragraph_before: None,
            paragraph_after: None,
            table_shading: None,
            table_default_margins: table::MarginPatch::default(),
            table_style_margins: table::MarginPatch::default(),
            conditional_first_row_margins: None,
            table_borders: [None; 6],
            conditional_table_borders: ConditionalTableBorders::default(),
            conditional_table_shading: BTreeMap::new(),
            conditional_table_shading_nil: BTreeSet::new(),
            preferred_indent: None,
            preferred_before: None,
            unsupported_character: false,
            unsupported_paragraph: false,
            unsupported_table: false,
        }
    }
}

impl Formatting<'_> {
    pub(in crate::doc) fn table_style_selector_profile(
        &mut self,
        selected_style: Option<usize>,
    ) -> Result<(Option<u8>, Option<u8>, u16), String> {
        let Some(selected_style) = selected_style else {
            return Ok((None, None, 0));
        };
        let profile = self.table_style_profile(selected_style)?;
        Ok((
            profile.bands.horizontal,
            profile.bands.vertical,
            profile.condition_presence,
        ))
    }

    pub(in crate::doc) fn table_formatting_key(
        &mut self,
        selected_style: Option<usize>,
        table_style_options: Option<u16>,
        matches: [Option<u16>; 5],
    ) -> Result<Option<TableFormattingKey>, String> {
        let Some(selected_style) = selected_style else {
            return Ok(None);
        };
        let _ = self.table_style_profile(selected_style)?;
        if table_style_options.is_none() && matches.iter().any(Option::is_some) {
            return Err(unsupported(
                "Word table style conditions selected without sprmTTlp",
            ));
        }
        for condition in matches.into_iter().flatten() {
            if !cnf::CONDITIONS.contains(&condition) {
                return Err(unsupported("invalid Word table style condition key"));
            }
        }
        Ok(Some(TableFormattingKey {
            selected_style,
            matches,
        }))
    }

    pub(super) fn apply_table_character_style(
        &mut self,
        props: &mut Properties,
        key: Option<TableFormattingKey>,
    ) -> Result<(), String> {
        let Some(key) = key else {
            return Ok(());
        };
        let profile = self.table_style_profile(key.selected_style)?;
        props.overlay_visible(&profile.unconditional);
        for condition in key.matches.into_iter().flatten() {
            if let Some(patch) = profile.conditional.get(&condition) {
                props.overlay_visible(patch);
            }
        }
        Ok(())
    }

    pub(in crate::doc) fn table_cell_shading(
        &mut self,
        key: Option<TableFormattingKey>,
    ) -> Result<Option<table::Shading>, String> {
        let Some(key) = key else {
            return Ok(None);
        };
        let profile = self.table_style_profile(key.selected_style)?;
        let mut shading = match &profile.table_shading {
            Some(TableStyleShading::Value(value)) => Some(value.clone()),
            Some(TableStyleShading::Nil) | None => None,
        };
        for condition in key.matches.into_iter().flatten() {
            if profile.conditional_table_shading_nil.contains(&condition) {
                // [MS-DOC] 2.9.247: a selected conditional ShdNil is
                // present, but does not affect the current shading value.
                continue;
            }
            if let Some(patch) = profile.conditional_table_shading.get(&condition) {
                shading = Some(patch.clone());
            }
        }
        Ok(shading)
    }

    // The direct model uses `table_cell_margins_for_key`; this
    // unconditional form serves tests.
    #[cfg(test)]
    pub(in crate::doc) fn table_cell_margins(
        &mut self,
        selected_style: Option<usize>,
    ) -> Result<(table::MarginPatch, table::MarginPatch), String> {
        let Some(selected_style) = selected_style else {
            return Ok(Default::default());
        };
        let profile = self.table_style_profile(selected_style)?;
        Ok((profile.table_default_margins, profile.table_style_margins))
    }

    pub(in crate::doc) fn table_cell_margins_for_key(
        &mut self,
        key: Option<TableFormattingKey>,
    ) -> Result<(table::MarginPatch, table::MarginPatch), String> {
        let Some(key) = key else {
            return Ok(Default::default());
        };
        let profile = self.table_style_profile(key.selected_style)?;
        let mut cells = profile.table_style_margins;
        for condition in key.matches.into_iter().flatten() {
            if condition == crate::doc::table_style_condition::FIRST_ROW {
                if let Some(patch) = profile.conditional_first_row_margins {
                    cells.overlay(patch);
                }
            }
        }
        Ok((profile.table_default_margins, cells))
    }

    pub(in crate::doc) fn has_conditional_first_row_margins(
        &mut self,
        selected_style: Option<usize>,
    ) -> Result<bool, String> {
        let Some(selected_style) = selected_style else {
            return Ok(false);
        };
        Ok(self
            .table_style_profile(selected_style)?
            .conditional_first_row_margins
            .is_some())
    }

    pub(in crate::doc) fn table_borders(
        &mut self,
        selected_style: Option<usize>,
    ) -> Result<[Option<table::PreparedBorder>; 6], String> {
        let Some(selected_style) = selected_style else {
            return Ok([None; 6]);
        };
        Ok(self.table_style_profile(selected_style)?.table_borders)
    }

    pub(in crate::doc) fn conditional_table_borders(
        &mut self,
        selected_style: Option<usize>,
    ) -> Result<Option<(ConditionalTableBorders, u16)>, String> {
        let Some(selected_style) = selected_style else {
            return Ok(None);
        };
        let profile = self.table_style_profile(selected_style)?;
        Ok((profile.conditional_table_borders.present != 0).then_some((
            profile.conditional_table_borders,
            profile.condition_presence,
        )))
    }

    /// The selected style's inherited sprmTWidthIndent and sprmTWidthBefore.
    pub(in crate::doc) fn table_row_preferences(
        &mut self,
        selected_style: Option<usize>,
    ) -> Result<
        (
            Option<table::PreferredIndent>,
            Option<Option<table::PreferredWidth>>,
        ),
        String,
    > {
        let Some(selected_style) = selected_style else {
            return Ok((None, None));
        };
        let profile = self.table_style_profile(selected_style)?;
        Ok((profile.preferred_indent, profile.preferred_before))
    }

    pub(super) fn table_style_profile(&mut self, id: usize) -> Result<Rc<Profile>, String> {
        let profile = if let Some(profile) = self.table_style_cache.get(&id) {
            Rc::clone(profile)
        } else {
            let profile = Rc::new(self.build_table_style_profile(id)?);
            if self.table_style_cache.len() >= MAX_TABLE_AWARE_CACHE_ENTRIES {
                self.table_style_cache.clear();
            }
            self.table_style_cache.insert(id, Rc::clone(&profile));
            profile
        };
        self.unsupported_character_properties |= profile.unsupported_character;
        self.unsupported_paragraph_properties |= profile.unsupported_paragraph;
        self.unsupported_table_properties |= profile.unsupported_table;
        Ok(profile)
    }

    fn build_table_style_profile(&mut self, id: usize) -> Result<Profile, String> {
        if self
            .styles
            .get(id)
            .and_then(Option::as_ref)
            .filter(|style| style.kind == 3)
            .is_none()
        {
            // Callers reach here only with ids that resolve_table_style_id
            // already validated or mapped to istd 0x000B (MS-DOC 2.6.3
            // sprmTIstd). A stylesheet that does not define even that slot
            // leaves Table Normal itself undefined: Word opens such
            // documents and applies no table style (on DOCX save the tables
            // carry no w:tblStyle), so project an empty profile instead of
            // refusing the document. Only an empty or nonexistent slot is
            // covered by that observation: a 0x000B slot defined with another
            // style type, and an unresolved non-fallback id, stay refused.
            let undefined_default =
                id == 0x000b && self.styles.get(id).and_then(Option::as_ref).is_none();
            return Ok(Profile {
                unsupported_table: !undefined_default,
                ..Profile::default()
            });
        }

        let chain = self.chain(id, 3)?;
        let inherited = chain.len() > 1;
        let mut profile = Profile::default();
        let mut horizontal_source = None;
        let mut vertical_source = None;
        let mut has_inherited_conditional_shading = false;
        let mut conditional_border_rejected = false;
        let mut pending_diagonal_none_conditions = 0u16;
        let mut default_margin_sides = 0u8;
        let mut style_margin_sides = 0u8;
        let mut conditional_margin_sides = 0u8;
        let interpret_table_styles = self.interpret_table_styles;
        for style_id in chain {
            let sets = *self.styles[style_id]
                .as_ref()
                .expect("validated style")
                .table
                .as_ref()
                .expect("validated table style");

            let report = tapx::validate(
                style_id,
                sets.tapx,
                &mut self.budget,
                |scope, code, operand, _| {
                    match code {
                        0xd47f | 0xd680 | 0xd681 | 0xd682 | 0xd683 | 0xd684 => {
                            let tapx::Scope::Conditional(condition) = scope else {
                                return Ok(false);
                            };
                            if operand.len() != 9 || operand[0] != 8 {
                                return Err(unsupported(
                                    "invalid Word conditional table-style border",
                                ));
                            }
                            let value = table::PreparedBorder::read(&operand[1..], false)?;
                            if value.is_nil()
                                || !matches!(
                                    condition,
                                    crate::doc::table_style_condition::FIRST_ROW
                                        | crate::doc::table_style_condition::LAST_ROW
                                        | crate::doc::table_style_condition::FIRST_COLUMN
                                        | crate::doc::table_style_condition::LAST_COLUMN
                                )
                            {
                                conditional_border_rejected = true;
                                profile.conditional_table_borders =
                                    ConditionalTableBorders::default();
                                return Ok(false);
                            }
                            let side = match code {
                                0xd47f => 0,
                                0xd680 => 2,
                                0xd681 => 1,
                                0xd682 => 3,
                                0xd683 => 4,
                                0xd684 => 5,
                                _ => unreachable!(),
                            };
                            if conditional_border_rejected {
                                return Ok(false);
                            }
                            let slot = conditional_border_index(condition)
                                .expect("validated edge condition");
                            // The chain runs base to child, so a later style
                            // replaces only the sides it writes. Word-saved DOC
                            // controls establish this per-side replacement for
                            // all four edge conditions: a child writing only
                            // one side of a base's first/last row or column
                            // keeps the base's other sides.
                            profile.conditional_table_borders.sides[slot][side] = Some(value);
                            profile.conditional_table_borders.present |= 1 << slot;
                            profile.condition_presence |= condition;
                            Ok(interpret_table_styles)
                        }
                        0xd685 | 0xd686 => {
                            let tapx::Scope::Conditional(condition) = scope else {
                                return Ok(false);
                            };
                            if operand.len() != 9 || operand[0] != 8 {
                                return Err(unsupported(
                                    "invalid Word conditional table-style diagonal border",
                                ));
                            }
                            // Validate even with interpretation disabled, as for
                            // other conditional borders; malformed/FF decoding
                            // errors remain refusals rather than normalization.
                            let value = table::PreparedBorder::read(&operand[1..], false)?;
                            // MS-DOC 2.6.3 defaults both cell diagonals to absent;
                            // 2.9.21/2.9.22 specify the BrcOperand and type-zero
                            // NONE. Normalize only that validated redundant value.
                            // Nil and visible diagonals remain unsupported, and a
                            // later NONE cannot erase an earlier refusal.
                            if value.is_nil() || !value.decode()?.is_cleared() {
                                return Ok(false);
                            }
                            // Authored condition presence changes region selection
                            // (including band exclusions). Do not invent presence
                            // from NONE: require another supported property after
                            // the complete TAPX/CHPX/PAPX inheritance chain below.
                            pending_diagonal_none_conditions |= condition;
                            Ok(interpret_table_styles)
                        }
                        0xd613 => {
                            if scope != tapx::Scope::Unconditional {
                                return Ok(false);
                            }
                            if operand.len() != 49 || operand[0] != 48 {
                                return Err(unsupported("invalid Word table-style border array"));
                            }
                            let mut borders = [None; 6];
                            for (side, slot) in borders.iter_mut().enumerate() {
                                *slot = Some(table::PreparedBorder::read(
                                    &operand[1 + side * 8..],
                                    false,
                                )?);
                            }
                            if borders
                                .iter()
                                .flatten()
                                .copied()
                                .any(table::PreparedBorder::is_nil)
                            {
                                // NilBrc has not been established for the
                                // inherited native table-border cascade.
                                return Ok(false);
                            }
                            profile.table_borders = borders;
                            Ok(interpret_table_styles)
                        }
                        0xd634 | 0xd63e => {
                            if let tapx::Scope::Conditional(condition) = scope {
                                if code != 0xd63e
                                    || condition != crate::doc::table_style_condition::FIRST_ROW
                                    || inherited
                                    || profile.conditional_first_row_margins.is_some()
                                {
                                    profile.unsupported_table = true;
                                    return Ok(false);
                                }
                                let mut patch = table::MarginPatch::default();
                                let sides = patch.apply_style(code, operand)?;
                                conditional_margin_sides = sides;
                                if sides == 0 {
                                    return Ok(false);
                                }
                                profile.conditional_first_row_margins = Some(patch);
                                profile.condition_presence |= condition;
                                return Ok(interpret_table_styles);
                            }
                            if scope != tapx::Scope::Unconditional {
                                return Ok(false);
                            }
                            let (patch, own_sides, other_sides) = if code == 0xd634 {
                                (
                                    &mut profile.table_default_margins,
                                    &mut default_margin_sides,
                                    style_margin_sides,
                                )
                            } else {
                                (
                                    &mut profile.table_style_margins,
                                    &mut style_margin_sides,
                                    default_margin_sides,
                                )
                            };
                            let sides = patch.apply_style(code, operand)?;
                            // [MS-DOC] 2.6.3 defines D63E as the selected table
                            // style's margin and D634 as its fallback. Native
                            // controls establish that precedence in both record
                            // orders for a non-inherited style. Cross-property
                            // composition through basedOn remains unestablished.
                            if inherited && sides & other_sides != 0 {
                                profile.unsupported_table = true;
                            }
                            *own_sides |= sides;
                            Ok(interpret_table_styles)
                        }
                        0xd687 => {
                            if operand.len() != 11 || operand[0] != 10 {
                                return Err(unsupported(
                                    "invalid Word table-style shading operand",
                                ));
                            }
                            let bytes = &operand[1..];
                            if table::Shading::is_shd_nil(bytes) {
                                match scope {
                                    tapx::Scope::Unconditional => {
                                        // [MS-DOC] 2.9.247 ignores ShdNil when
                                        // the selected style is applied. Keep
                                        // its authored presence distinct from
                                        // an omitted property: Word controls
                                        // show that an inherited child Nil does
                                        // not behave like an empty child.
                                        profile.table_shading = Some(TableStyleShading::Nil);

                                        return Ok(interpret_table_styles);
                                    }
                                    tapx::Scope::Conditional(condition) => {
                                        // A conditional ShdNil is an authored
                                        // property which applies as a no-op. It
                                        // replaces an inherited patch for the
                                        // same condition without clearing the
                                        // unconditional or earlier condition.
                                        profile.condition_presence |= condition;
                                        profile.conditional_table_shading.remove(&condition);
                                        profile.conditional_table_shading_nil.insert(condition);
                                        has_inherited_conditional_shading = true;
                                        return Ok(interpret_table_styles);
                                    }
                                }
                            }
                            let Some(shading) = table::Shading::read(bytes, false)? else {
                                return Ok(false);
                            };
                            match scope {
                                tapx::Scope::Unconditional => {
                                    // Read only by the direct model's cell
                                    // shading resolution.
                                    profile.table_shading = Some(TableStyleShading::Value(shading));
                                }
                                tapx::Scope::Conditional(condition) => {
                                    has_inherited_conditional_shading = true;
                                    profile.condition_presence |= condition;
                                    profile.conditional_table_shading_nil.remove(&condition);
                                    profile.conditional_table_shading.insert(condition, shading);
                                }
                            }
                            // Retain the exact facts; the property is admitted
                            // only when table styles are interpreted, which the
                            // direct model's cell shading resolution requires.
                            Ok(interpret_table_styles)
                        }
                        0x3488 | 0x3489 => {
                            if scope != tapx::Scope::Unconditional {
                                return Ok(false);
                            }
                            let value = *operand
                                .first()
                                .ok_or_else(|| unsupported("short Word table style band size"))?;
                            if !(1..=3).contains(&value) {
                                return Err(unsupported("invalid Word table style band size"));
                            }
                            let (slot, source) = if code == 0x3488 {
                                (&mut profile.bands.horizontal, &mut horizontal_source)
                            } else {
                                (&mut profile.bands.vertical, &mut vertical_source)
                            };
                            if slot.is_some_and(|prior| prior != value)
                                && source.is_some_and(|prior| prior != style_id)
                            {
                                // UpxTapx inheritance order is not inferred from
                                // unconditional CHPX evidence.
                                profile.unsupported_table = true;
                            }
                            *slot = Some(value);
                            *source = Some(style_id);
                            Ok(true)
                        }
                        // The validator permits only the required zero dxa value
                        // in default style 0x000B. The direct model retains it as
                        // the row's inherited preference, checked against the
                        // physical leading grid at projection.
                        0xf617 if scope == tapx::Scope::Unconditional => {
                            profile.preferred_before = Some(table::PreferredWidth::part(operand)?);

                            Ok(true)
                        }
                        // A style's preferred indent is a preference like the
                        // direct one: the physical row origin positions the
                        // table (see table::PreferredIndent for the evidence and
                        // its RTL limit, enforced at projection).
                        0xf661 if scope == tapx::Scope::Unconditional => {
                            profile.preferred_indent = Some(table::PreferredIndent::read(operand)?);
                            Ok(interpret_table_styles)
                        }
                        _ => Ok(false),
                    }
                },
            )?;
            profile.unsupported_table |= report.unsupported;

            let mut chpx = Sprms::new(sets.chpx);
            while let Some((code, operand)) = chpx.next(&mut self.budget)? {
                match code {
                    // sprmCHps MUST be 2..=3276. What Word does outside this
                    // range is known only outside table styles.
                    0x4a43 if !(2..=3276).contains(&u16_at(operand, 0)?) => {
                        return Err(crate::rejection::corrupt("invalid Word character size"));
                    }
                    0x2a42 | 0x4a43 | 0x4a4f | 0x4a51 | 0x6870 => {
                        let baseline = profile.unconditional.clone();
                        profile.unconditional.apply(code, operand, &baseline)?;
                    }
                    // CIcoBi is inert for the current-Word target. Share its
                    // operand validation; unknown encodings remain gated.
                    0x4a60 => {
                        profile.unsupported_character |=
                            !profile
                                .unconditional
                                .apply(code, operand, &Properties::sparse())?;
                    }
                    // The existing sprmCLidBi decoder treats 0x0400 as
                    // absence of an authored complex-script language (see
                    // character::Properties::apply and its Word evidence).
                    // This unconditional table-style value changes no axis.
                    // Other languages and conditional writes still need a
                    // table-language cascade consumer and remain gated.
                    0x485f if operand == [0, 4] => {}
                    0xca85 => {
                        parse_conditional(&mut profile, operand, &mut self.budget)?;
                    }
                    _ => profile.unsupported_character = true,
                }
            }

            if !sets.papx.is_empty() {
                let embedded_style = usize::from(u16_at(sets.papx, 0)?);
                if embedded_style != style_id {
                    // MS-DOC 2.9.338 UpxPapx requires this optional istd,
                    // when present, to equal the current style.
                    return Err(unsupported(
                        "Word table style PAPX has mismatched style index",
                    ));
                }
                let mut physical_alignment = None;
                sprm::paragraph_properties(
                    &sets.papx[2..],
                    self.data,
                    &mut self.budget,
                    sprm::TopLevelFilter::All,
                    |code, operand, budget| {
                        if code == 0x2461 {
                            let alignment = paragraph::AlignmentPatch::from_sprm(code, operand)?
                                .expect("logical alignment code");
                            profile.paragraph_alignment = Some(alignment);
                            // MS-DOC 2.2.5: a later Prl for the same property
                            // supersedes the older compatibility encoding.
                            // Normalize only equal center/low-compression
                            // justify values in this unconditional PAPX: they
                            // mean the same thing in PJc80 and PJc regardless
                            // of direction. Value 4 differs between encodings.
                            // Other physical alignment remains gated; this
                            // does not widen table-style inheritance or CNF.
                            if physical_alignment == Some(operand[0]) && matches!(operand[0], 1 | 3)
                            {
                                physical_alignment = None;
                            }
                        } else if code == 0x2403 {
                            let _ = paragraph::AlignmentPatch::from_sprm(code, operand)?;
                            // Office 16.112.4 table-style controls ignore
                            // physical PJc80. Keep direct paragraph PJc80
                            // behavior independent and retain admission gating.
                            physical_alignment = Some(operand[0]);
                        } else if matches!(code, 0xa413 | 0xa414) {
                            // Validate the ordinary twip-spacing operand before
                            // retaining property presence; authored zero clears
                            // the inherited value rather than omitting it.
                            let mut validated = paragraph::Properties::default();
                            validated.apply(code, operand)?;
                            let value = u16_at(operand, 0)?;
                            if code == 0xa413 {
                                profile.paragraph_before = Some(value);
                            } else {
                                profile.paragraph_after = Some(value);
                            }
                        } else if code == 0xc666 {
                            parse_conditional_paragraph(&mut profile, operand, budget)?;
                        } else {
                            profile.unsupported_paragraph = true;
                        }
                        Ok(())
                    },
                )?;
                profile.unsupported_paragraph |= physical_alignment.is_some();
            }
        }
        if pending_diagonal_none_conditions & !profile.condition_presence != 0 {
            profile.unsupported_table = true;
        }
        if conditional_margin_sides != 0
            && (conditional_margin_sides & default_margin_sides != 0
                || conditional_margin_sides & style_margin_sides != conditional_margin_sides)
        {
            // D63E-over-D63E is the only established baseline. Evaluate this
            // after the whole TAPX so serialization order cannot bypass it.
            profile.unsupported_table = true;
            profile.conditional_first_row_margins = None;
        }
        // Native Word controls establish field-wise base-to-child composition
        // for supported conditional color, absolute CHps and logical PJc,
        // including empty and nonmatching children and direct overrides. The
        // selected conditions still apply after unconditional properties. This
        // evidence does not cover conditional fonts, PJc80 or other properties.
        if inherited && has_inherited_conditional_shading {
            // Native controls have not yet established inherited conditional
            // shading composition. Conditional borders are composed per side
            // by the fixed slots above and have separate Word controls.
            profile.unsupported_table = true;
            profile.conditional_table_borders = ConditionalTableBorders::default();
        }
        Ok(profile)
    }
}

fn parse_conditional_paragraph(
    profile: &mut Profile,
    operand: &[u8],
    budget: &mut super::Budget,
) -> Result<(), String> {
    let operand = cnf::parse(operand)?;
    let condition = operand.condition;
    let mut patch = profile
        .conditional_paragraph_alignment
        .get(&condition)
        .copied();
    let mut has_supported_alignment = false;
    let mut nested = Sprms::new(operand.grpprl);
    while let Some((code, value)) = nested.next(budget)? {
        if code == 0x2461 {
            patch = paragraph::AlignmentPatch::from_sprm(code, value)?;
            has_supported_alignment = true;
        } else {
            // This includes PJc80 and nested CNF records. The bounded Office
            // evidence establishes conditional PJc only; unsupported records
            // do not contribute condition presence.
            if code == 0x2403 {
                let _ = paragraph::AlignmentPatch::from_sprm(code, value)?;
            }
            profile.unsupported_paragraph = true;
        }
    }
    if has_supported_alignment {
        profile.condition_presence |= condition;
        profile
            .conditional_paragraph_alignment
            .insert(condition, patch.expect("supported alignment"));
    }
    Ok(())
}

fn parse_conditional(
    profile: &mut Profile,
    operand: &[u8],
    budget: &mut super::Budget,
) -> Result<(), String> {
    let operand = cnf::parse(operand)?;
    let condition = operand.condition;
    let mut patch = profile
        .conditional
        .get(&condition)
        .cloned()
        .unwrap_or_else(Properties::sparse);
    let mut has_supported_character = false;
    let mut nested = Sprms::new(operand.grpprl);
    while let Some((code, value)) = nested.next(budget)? {
        // [MS-DOC] 2.6.1 and 2.9.327: literal 00/01 sets the named
        // Latin or complex-script Boolean axis. Preserve authored false in
        // the sparse patch so a child or later selected condition can clear
        // inherited true. Relative 80/81 needs the current text-style
        // baseline, not this evolving conditional patch, and remains gated.
        let literal_toggle =
            matches!(code, 0x0835 | 0x0836 | 0x085c | 0x085d) && matches!(value, [0] | [1]);
        if matches!(code, 0x2a42 | 0x4a43 | 0x6870) || literal_toggle {
            let baseline = patch.clone();
            patch.apply(code, value, &baseline)?;
            has_supported_character = true;
        } else if code == 0x4a60 {
            // See character::Properties::apply for the current-Word policy
            // and bounded CIcoBi encoding. Validation adds no character
            // patch and therefore cannot establish conditional presence.
            profile.unsupported_character |= !patch.apply(code, value, &Properties::sparse())?;
        } else if matches!(code, 0x4a4f | 0x4a50 | 0x4a51 | 0x4a5e) {
            // Word 16.112.4 controls with seven reordered FFN records leave
            // conditional font markers fixed while unconditional CRgFtc values
            // follow the reordered records. That rules out treating these as a
            // simple local font-table index, but does not establish a remap.
            profile.unsupported_character = true;
        } else {
            // This includes nested CNF records. They are parsed only as one
            // bounded operand and are never recursively expanded.
            profile.unsupported_character = true;
        }
    }
    if has_supported_character {
        // [MS-DOC] 2.4.6.6 applies authored literal Boolean modifications
        // in matching CCnf scopes, including false. Office 16.112.4 controls
        // separately establish empty CCnf versus supported color/size
        // presence. Unsupported families remain gated and do not broaden it.
        profile.condition_presence |= condition;
        profile.conditional.insert(condition, patch);
    }
    Ok(())
}

#[cfg(test)]
#[path = "table_style_margin_tests.rs"]
mod margin_tests;
