//! Direct projection of binary PowerPoint text into the shared PPTX model.
//!
//! The binary semantics come from MS-PPT 2.9.14, 2.9.20, 2.9.41 and
//! 2.9.44-46. This deliberately shares the existing binary run decoding and
//! inheritance; it does not serialize or parse DrawingML as an intermediate.
//!
//! Limits: unresolved paragraph origins need further model admission support,
//! and baseline information discarded by the native decoder cannot be
//! recovered here.

use super::*;
use ooxml_common::text::SpaceLine;
use pptx_model::{
    Bullet as ModelBullet, Paragraph as ModelParagraph, TabStop, TextRun, TextRunData,
};
use std::collections::BTreeMap;

/// `paragraphs_with_axes` without ruler, document or ambiguity axes.
#[cfg(test)]
pub(in crate::ppt) fn paragraphs(
    text: &str,
    style: &[u8],
    context: Context<'_>,
    work_budget: &mut usize,
    model_budget: &mut usize,
) -> Result<Vec<ModelParagraph>, String> {
    paragraphs_with_axes(
        text,
        style,
        context,
        DirectAxes::default(),
        work_budget,
        model_budget,
    )
}

#[derive(Clone, Copy, Default)]
pub(in crate::ppt) struct DirectAxes<'a> {
    pub ruler: Option<ruler::Ruler<'a>>,
    pub document: Option<DocumentAxes>,
    /// Per-level fields whose master inheritance order is ambiguous
    /// (see `master_chain`); inheriting one of them is rejected.
    pub ambiguous: Option<&'a [u32; 5]>,
}

/// Build the receiving presentation model directly from a TextCharsAtom (or
/// decoded TextBytesAtom), StyleTextPropAtom and its resolved master context.
/// `model_budget` bounds requested output backing storage and owned string bytes;
/// allocator bookkeeping, input bytes and decoder temporaries are not included.
pub(in crate::ppt) fn paragraphs_with_axes(
    text: &str,
    style: &[u8],
    context: Context<'_>,
    axes: DirectAxes<'_>,
    work_budget: &mut usize,
    model_budget: &mut usize,
) -> Result<Vec<ModelParagraph>, String> {
    charge_units(
        work_budget,
        text.len(),
        "PowerPoint direct text work budget exceeded",
    )?;
    if context.slide_numbers.windows(2).any(|v| v[0] >= v[1]) {
        return Err(unsupported(
            "duplicate or unordered PowerPoint slide-number positions",
        ));
    }
    let Runs {
        paragraphs: pf,
        characters: cf,
    } = read_runs(text, style, work_budget)?;
    let groups = context
        .style9
        .map(|bytes| auto_number::bind(bytes, &cf, work_budget))
        .transpose()?
        .unwrap_or_default();
    let mut numbers = context.slide_numbers.iter().peekable();
    let slide_number = context.slide_number.to_string();
    let mut number_group = 0;
    let (mut pi, mut ci, mut cp) = (0, 0, 0);
    let paragraph_count = text.matches('\r').count().saturating_add(1);
    model_charge::<ModelParagraph>(model_budget, paragraph_count)?;
    let mut result = Vec::new();
    result.try_reserve_exact(paragraph_count).map_err(|_| {
        crate::rejection::resource("PowerPoint direct text model allocation failed")
    })?;

    for paragraph in text.split('\r') {
        charge(work_budget, "PowerPoint direct text work budget exceeded")?;
        while pf[pi].0 <= cp {
            pi += 1;
        }
        let para_end = cp + paragraph.encode_utf16().count() + 1;
        if pf[pi].0 < para_end {
            return Err(unsupported("PowerPoint paragraph style splits a paragraph"));
        }
        let base = context
            .levels
            .and_then(|levels| levels.get(usize::from(pf[pi].1.level)));
        let mut properties = pf[pi].1.inherit(base.map(|v| &v.paragraph));
        // [MS-PPT] 2.9.20-22 stores fHasBullet and bulletChar independently.
        // In a PowerPoint PDF control, three level-1 paragraphs with omitted
        // fHasBullet display the resolved master's dash; explicit on displays
        // the same dash and explicit off removes it. Only activate a character
        // obtained from the master: a local glyph without an enabled value
        // remains unresolved by this observation.
        if pf[pi].1.bullet.enabled.is_none()
            && pf[pi].1.bullet.character.is_none()
            && base.is_some_and(|level| {
                level.paragraph.bullet.enabled.is_none()
                    && level.paragraph.bullet.character.is_some()
            })
        {
            properties.bullet.enabled = Some(true);
        }
        // MS-PPT 2.9.30 supplies independent local ruler origins for the
        // paragraph's active level. Office-rendered binary counterfactuals
        // establish the document type-4 origin for ordinary level-0 freeform
        // text, including independent fallback beneath partial local axes.
        // The same record's own level entries (2.9.35 lstLvl2-5) supply the
        // higher levels: Office-saved decks whose level-1 local rulers omit
        // the indent render the first line at the document level-1 indent,
        // matching their authored OOXML, and not at the main master's
        // Tx_TYPE_OTHER value, which differs from it by one master unit.
        // A level missing from the document record stays unresolved; no
        // other level is substituted. Callers gate the freeform context.
        if let Some(ruler) = axes.ruler {
            let level = usize::from(properties.level);
            if let Some(margin) = ruler.margins[level] {
                properties.margin = Some(margin);
            }
            if let Some(indent) = ruler.indents[level] {
                properties.indent = Some(indent);
            }
            // MS-PPT 2.9.30: the text body's local ruler supplies its explicit
            // default tab size independently of the per-level origin arrays.
            properties.default_tab = ruler.default_tab_size.or(properties.default_tab);
        }
        if let Some(document) = axes.document {
            let document = document[usize::from(properties.level)];
            properties.margin = properties.margin.or(document.margin);
            properties.indent = properties.indent.or(document.indent);
        }
        let ambiguous = axes
            .ambiguous
            .map_or(0, |fields| fields[usize::from(properties.level)]);
        let mut supplied = pf[pi].1.present();
        if let Some(ruler) = axes.ruler {
            let level = usize::from(properties.level);
            if ruler.margins[level].is_some() {
                supplied |= master_chain::MARGIN;
            }
            if ruler.indents[level].is_some() {
                supplied |= master_chain::INDENT;
            }
            if ruler.default_tab_size.is_some() {
                supplied |= master_chain::DEFAULT_TAB;
            }
        }
        if ambiguous & master_chain::PARAGRAPH & !supplied != 0 {
            return Err(unsupported(
                "ambiguous PowerPoint master paragraph style inheritance order",
            ));
        }
        let inherit_character = |character: &Character| -> Result<Character, String> {
            if ambiguous & master_chain::CHARACTER & !character.present() != 0 {
                return Err(unsupported(
                    "ambiguous PowerPoint master character style inheritance order",
                ));
            }
            Ok(character.inherit(base.map(|v| &v.character)))
        };
        let number = auto_number::paragraph(&groups, &mut number_group, cp, para_end);
        let mut runs = Vec::new();
        let mut start = 0;
        let mut iter = paragraph.char_indices().peekable();
        while let Some((offset, c)) = iter.next() {
            while cf[ci].0 <= cp {
                ci += 1;
            }
            let run = ci;
            if numbers.peek().is_some_and(|&&p| (p as usize) < cp) {
                return Err(unsupported(
                    "invalid PowerPoint slide-number character boundary",
                ));
            }
            if numbers.peek().is_some_and(|&&p| p as usize == cp) {
                push_text_runs(
                    &paragraph[start..offset],
                    &inherit_character(&cf[run].1)?,
                    context,
                    &mut runs,
                    work_budget,
                    model_budget,
                )?;
                push_text_runs(
                    &slide_number,
                    &inherit_character(&cf[run].1)?,
                    context,
                    &mut runs,
                    work_budget,
                    model_budget,
                )?;
                start = offset + c.len_utf8();
                numbers.next();
            }
            cp += c.len_utf16();
            if cp > cf[run].0 {
                return Err(unsupported(
                    "PowerPoint character style splits a surrogate pair",
                ));
            }
            if cp == cf[run].0 || iter.peek().is_none() {
                let end = offset + c.len_utf8();
                push_text_runs(
                    &paragraph[start..end],
                    &inherit_character(&cf[run].1)?,
                    context,
                    &mut runs,
                    work_budget,
                    model_budget,
                )?;
                start = end;
            }
        }
        while cf[ci].0 <= cp {
            ci += 1;
        }
        let end_character = inherit_character(&cf[ci].1)?;
        result.push(model_paragraph(
            &properties,
            number,
            context,
            runs,
            &end_character,
            work_budget,
            model_budget,
        )?);
        cp += 1;
    }
    if numbers.next().is_some() {
        return Err(unsupported("PowerPoint slide-number position outside text"));
    }
    Ok(result)
}

fn charge(budget: &mut usize, message: &str) -> Result<(), String> {
    *budget = budget
        .checked_sub(1)
        .ok_or_else(|| crate::rejection::resource(message))?;
    Ok(())
}

fn charge_units(budget: &mut usize, units: usize, message: &str) -> Result<(), String> {
    *budget = budget
        .checked_sub(units)
        .ok_or_else(|| crate::rejection::resource(message))?;
    Ok(())
}

fn model_charge<T>(budget: &mut usize, count: usize) -> Result<(), String> {
    let bytes = std::mem::size_of::<T>()
        .checked_mul(count)
        .ok_or_else(|| crate::rejection::resource("PowerPoint direct text model size overflow"))?;
    charge_units(
        budget,
        bytes,
        "PowerPoint direct text model budget exceeded",
    )
}

fn push_text_runs(
    text: &str,
    character: &Character,
    context: Context<'_>,
    output: &mut Vec<TextRun>,
    budget: &mut usize,
    model_budget: &mut usize,
) -> Result<(), String> {
    for (index, part) in text.split(['\u{b}', '\n', '\u{2028}']).enumerate() {
        if index != 0 {
            charge(budget, "PowerPoint direct text work budget exceeded")?;
            reserve_run_slot(output, model_budget)?;
            output.push(line_break(Some(&model_run(
                "",
                character,
                context,
                model_budget,
            )?)));
        }
        if !part.is_empty() {
            charge(budget, "PowerPoint direct text work budget exceeded")?;
            reserve_run_slot(output, model_budget)?;
            output.push(TextRun::Text(model_run(
                part,
                character,
                context,
                model_budget,
            )?));
        }
    }
    Ok(())
}

/// Charge backing storage before growing it. Capacity follows actual emitted
/// runs, not character count; uniform text stays a single run. Geometric
/// growth avoids quadratic copying for heavily styled input.
pub(in crate::ppt) fn reserve_run_slot(
    output: &mut Vec<TextRun>,
    budget: &mut usize,
) -> Result<(), String> {
    if output.len() < output.capacity() {
        return Ok(());
    }
    let capacity =
        output.capacity().max(1).checked_mul(2).ok_or_else(|| {
            crate::rejection::resource("PowerPoint direct text model size overflow")
        })?;
    model_charge::<TextRun>(budget, capacity - output.capacity())?;
    output
        .try_reserve_exact(capacity - output.len())
        .map_err(|_| crate::rejection::resource("PowerPoint direct text model allocation failed"))
}

/// Preserve the known line-box formatting when projecting a break. Binary
/// TextCFException applies across the break's UTF-16 position (MS-PPT §2.9.14);
/// adopted DrawingML a:br retains its own rPr (ECMA-376 §21.1.2.2.1).
pub(in crate::ppt) fn line_break(data: Option<&TextRunData>) -> TextRun {
    TextRun::Break {
        font_size: data.and_then(|run| run.font_size),
        font_family: data.and_then(|run| run.font_family.clone()),
        bold: data.and_then(|run| run.bold),
        italic: data.and_then(|run| run.italic),
        character_attributes: data
            .map(|run| run.character_attributes.clone())
            .unwrap_or_default(),
        character_child_attributes: data
            .map(|run| run.character_child_attributes.clone())
            .unwrap_or_default(),
    }
}

fn model_run(
    text: &str,
    character: &Character,
    context: Context<'_>,
    model_budget: &mut usize,
) -> Result<TextRunData, String> {
    charge_units(
        model_budget,
        text.len(),
        "PowerPoint direct text model budget exceeded",
    )?;
    // MS-PPT 2.9.16 CFStyle records only the visible shadow bit, not its
    // geometry. PowerPoint 16 saved runs on both the original and binary-only
    // control with black 43.137% outer shadow, 38100-EMU blur/distance and
    // 45-degree direction. An adopted alternative keeps its own run effect;
    // this supplies the binary fallback when no alternative is adopted.
    let shadow = if character.mask & 0x10 != 0 && character.style & 0x10 != 0 {
        charge_units(
            model_budget,
            80,
            "PowerPoint direct text model budget exceeded",
        )?;
        Some(ooxml_common::effect::Shadow {
            color: "000000".to_owned(),
            alpha: 0.43137,
            blur: 38100,
            dist: 38100,
            dir: 45.0,
            sx: None,
            sy: None,
            kx: None,
            ky: None,
            algn: Some("tl".to_owned()),
            rot_with_shape: None,
        })
    } else {
        None
    };
    if character.mask & 0x200 != 0 && character.style & 0x200 != 0 {
        match context.deferred_effect {
            Some(deferred) => deferred.set(Some("emboss")),
            None => crate::rejection::skipped("PowerPoint text emboss effect is not projected"),
        }
    }
    let color = model_color(character.color, context.scheme, model_budget)?;
    let mut character_child_attributes = BTreeMap::new();
    let mut font = |id: Option<u16>, slot: Option<&str>| -> Result<Option<String>, String> {
        let Some(value) = id.and_then(|n| context.fonts.get(usize::from(n))) else {
            return Ok(None);
        };
        charge_units(
            model_budget,
            value.name.len(),
            "PowerPoint direct text model budget exceeded",
        )?;
        if let Some(slot) = slot.filter(|_| !value.attributes.is_empty()) {
            let attributes: BTreeMap<_, _> = [("typeface", value.name.clone())]
                .into_iter()
                .chain(value.attributes.iter().cloned())
                .map(|(key, value)| (key.to_owned(), value))
                .collect();
            let text = attributes
                .iter()
                .map(|(key, value)| key.len() + value.len());
            charge_units(
                model_budget,
                slot.len() + text.sum::<usize>(),
                "PowerPoint direct text model budget exceeded",
            )?;
            character_child_attributes.insert(slot.to_owned(), attributes);
        }
        Ok(Some(value.name.clone()))
    };
    let font_family = font(character.font, Some("latin"))?;
    let font_family_ea = font(character.ea, Some("ea"))?;
    let font_family_sym = font(character.symbol, None)?;
    Ok(TextRunData {
        text: text.to_owned(),
        bold: (character.mask & 1 != 0).then_some(character.style & 1 != 0),
        italic: (character.mask & 2 != 0).then_some(character.style & 2 != 0),
        underline: character.mask & 4 != 0 && character.style & 4 != 0,
        underline_style: None,
        underline_color: None,
        // DrawingML-only properties absent from the binary CF record stay
        // unassigned. An adopted alternative retains its complete model.
        underline_fill: None,
        underline_line: None,
        underline_line_no_fill: false,
        strikethrough: false,
        strike_double: false,
        font_size: (character.mask & 0x20000 != 0).then_some(f64::from(character.size)),
        color,
        font_family,
        font_family_ea,
        font_family_cs: None,
        lang: None,
        alt_lang: None,
        glyph_fill: None,
        pattern_fill: None,
        no_fill: false,
        font_family_sym,
        // PowerPoint stores an `a:rPr/@baseline` (ECMA-376 21.1.2.3.9) in
        // whole percent.
        baseline: (character.position != 0).then_some(i32::from(character.position) * 1000),
        caps: None,
        letter_spacing: None,
        field_type: None,
        hyperlink: None,
        hyperlink_action: None,
        hyperlink_uses_text_fill: false,
        hyperlink_mouse_over: None,
        hyperlink_mouse_over_action: None,
        shadow,
        reflection: None,
        outline: None,
        highlight: None,
        character_attributes: Default::default(),
        character_child_attributes,
    })
}

fn model_paragraph(
    paragraph: &Paragraph,
    number: Option<auto_number::Number>,
    context: Context<'_>,
    runs: Vec<TextRun>,
    end_character: &Character,
    budget: &mut usize,
    model_budget: &mut usize,
) -> Result<ModelParagraph, String> {
    let rtl = paragraph.rtl.unwrap_or(false);
    let alignment = match paragraph.align {
        Some(value) => *["l", "ctr", "r", "just", "dist", "thaiDist", "justLow"]
            .get(usize::from(value))
            .ok_or_else(|| unsupported("invalid PowerPoint text alignment"))?,
        None if rtl => "r",
        None => "l",
    };
    charge_units(
        model_budget,
        alignment.len(),
        "PowerPoint direct text model budget exceeded",
    )?;
    let bullet = model_bullet(&paragraph.bullet, number, context, model_budget)?;
    let mar_l = paragraph
        .margin
        .map(|v| master_to_emu(i64::from(v)))
        .ok_or_else(|| {
            unsupported(
                "implicit binary PowerPoint paragraph margin requires model admission context",
            )
        })?;
    let indent = paragraph
        .indent
        .map(|v| master_to_emu(i64::from(v)) - mar_l)
        .ok_or_else(|| {
            unsupported(
                "implicit binary PowerPoint paragraph indent requires model admission context",
            )
        })?;
    // MS-PPT 2.2.20 ParaSpacing: 0..=13200 is a percentage of the text line
    // height; a negative value is an absolute size in master units (1/8
    // point). The percentage keeps its own model field: DrawingML
    // spcBef/spcAft spcPct (ECMA-376 §21.1.2.2.9-.10, §21.1.2.3.11) uses the
    // same line-relative unit, thousandths of a percent.
    let spacing = |value: Option<i16>| -> Result<(Option<i64>, Option<f64>), String> {
        match value {
            None => Ok((None, None)),
            Some(0) => Ok((Some(0), None)),
            Some(v @ 1..=13200) => Ok((None, Some(f64::from(v) * 1000.0))),
            Some(13201..) => Err(unsupported(
                "invalid PowerPoint percentage before/after spacing",
            )),
            Some(v) => {
                let raw = (-i32::from(v) * 100 + 4) / 8;
                Ok((Some(i64::from(raw)), None))
            }
        }
    };
    let (space_before, space_before_pct) = spacing(paragraph.spacing[1])?;
    let (space_after, space_after_pct) = spacing(paragraph.spacing[2])?;
    let space_line = match paragraph.spacing[0] {
        None => None,
        Some(v @ 0..=13200) => Some(SpaceLine::Pct {
            val: f64::from(v) * 1000.0,
        }),
        Some(13201..) => return Err(unsupported("invalid PowerPoint percentage line spacing")),
        // MS-PPT 2.2.20: absolute master units (1/8 point). The shared
        // floating-point model preserves these exactly; do not quantize via
        // DrawingML's hundredths-of-a-point serialization unit.
        Some(v) => Some(SpaceLine::Pts {
            val: -f64::from(v) / 8.0,
        }),
    };
    // The ruler of the text body wins over the stops of the text style.
    let positions: Option<Vec<(i64, &'static str)>> = match (context.ruler_tabs, &paragraph.tabs) {
        (Some(tabs), _) => Some(tabs.positions().collect()),
        (None, Some(stops)) => Some(
            stops
                .iter()
                .map(|&(position, alignment)| {
                    (
                        master_to_emu(i64::from(position)),
                        ruler::ALIGNMENTS[usize::from(alignment)],
                    )
                })
                .collect(),
        ),
        (None, None) => None,
    };
    let tab_stops = if let Some(positions) = positions {
        let count = positions.len();
        *budget = budget.checked_sub(count).ok_or_else(|| {
            crate::rejection::resource("PowerPoint ruler tab work budget exceeded")
        })?;
        model_charge::<TabStop>(model_budget, count)?;
        let mut result = Vec::new();
        result.try_reserve_exact(count).map_err(|_| {
            crate::rejection::resource("PowerPoint direct text model allocation failed")
        })?;
        for (pos, algn) in positions {
            charge_units(
                model_budget,
                algn.len(),
                "PowerPoint direct text model budget exceeded",
            )?;
            result.push(TabStop {
                pos,
                algn: algn.to_owned(),
            });
        }
        result
    } else {
        Vec::new()
    };
    // MS-PPT 2.9.41 adds a terminal CR and 2.9.44/46 styles that position.
    // `end_character` was read at this paragraph's actual CR, independently
    // of the last visible run. Carry that fact to the receiving insertion
    // point (ECMA-376 21.1.2.2.2); do not infer it from visible text or a break.
    model_charge::<TextRunData>(model_budget, 1)?;
    // No glyph is painted for the CR. Preserve representable formatting,
    // but a paint effect the model cannot express must not reject empty text
    // or mark the visible runs as needing an alternative merely for the CR.
    let insertion_effect = std::cell::Cell::new(None);
    let insertion_context = Context {
        deferred_effect: Some(&insertion_effect),
        ..context
    };
    let end_run_properties = Some(Box::new(model_run(
        "",
        end_character,
        insertion_context,
        model_budget,
    )?));
    let empty = !runs.iter().any(|run| matches!(run, TextRun::Text(_)));
    Ok(ModelParagraph {
        math_fallbacks: Vec::new(),
        alignment: alignment.to_owned(),
        mar_l,
        mar_r: 0,
        indent,
        space_before,
        space_after,
        space_before_pct,
        space_after_pct,
        space_line,
        lvl: u32::from(paragraph.level),
        bullet,
        def_font_size: (empty && end_character.mask & 0x20000 != 0)
            .then_some(f64::from(end_character.size)),
        def_color: None,
        def_bold: None,
        def_italic: None,
        def_font_family: None,
        tab_stops,
        def_tab_sz: paragraph.default_tab.map(|v| master_to_emu(i64::from(v))),
        rtl,
        ea_ln_brk: true,
        // No binary paragraph fontAlgn fact is available here.
        font_algn: None,
        end_run_properties,
        runs,
    })
}

fn model_bullet(
    bullet: &bullet::Bullet,
    number: Option<auto_number::Number>,
    context: Context<'_>,
    model_budget: &mut usize,
) -> Result<ModelBullet, String> {
    if bullet.enabled == Some(false) {
        return Ok(ModelBullet::None);
    }
    if bullet.enabled != Some(true) {
        return Ok(ModelBullet::Inherit);
    }
    let character = bullet
        .character
        .and_then(|v| char::from_u32(u32::from(v)))
        .filter(|c| !c.is_control() && !matches!(*c, '\u{fffe}' | '\u{ffff}'));
    if character.is_none() && number.is_none() {
        return Ok(ModelBullet::None);
    }
    let color = if bullet.has_color == Some(true) {
        model_color(bullet.color, context.scheme, model_budget)?
    } else {
        None
    };
    let (size_pct, size_pts) = if bullet.has_size == Some(true) {
        match bullet.size {
            Some(v @ 25..=400) => (Some(f64::from(v)), None),
            Some(v @ -4000..=-1) => (None, Some(f64::from(-v))),
            _ => (None, None),
        }
    } else {
        (None, None)
    };
    let font_family = if bullet.has_font == Some(true) {
        let value = bullet
            .font
            .and_then(|id| context.fonts.get(usize::from(id)));
        if let Some(value) = value {
            charge_units(
                model_budget,
                value.name.len(),
                "PowerPoint direct text model budget exceeded",
            )?;
        }
        value.map(|value| value.name.clone())
    } else {
        None
    };
    if let Some(number) = number {
        charge_units(
            model_budget,
            number.scheme.len(),
            "PowerPoint direct text model budget exceeded",
        )?;
        Ok(ModelBullet::AutoNum {
            num_type: number.scheme.to_owned(),
            start_at: Some(u32::from(number.start)),
            color,
            size_pct,
            size_pts,
            font_family,
        })
    } else {
        let ch = character.expect("validated above");
        charge_units(
            model_budget,
            ch.len_utf8(),
            "PowerPoint direct text model budget exceeded",
        )?;
        Ok(ModelBullet::Char {
            ch: ch.to_string(),
            color,
            size_pct,
            size_pts,
            font_family,
        })
    }
}

fn model_color(
    value: Option<u32>,
    scheme: Option<&scheme::Scheme>,
    model_budget: &mut usize,
) -> Result<Option<String>, String> {
    let Some(rgb) = value.and_then(|value| scheme::text(value, scheme)) else {
        return Ok(None);
    };
    charge_units(
        model_budget,
        6,
        "PowerPoint direct text model budget exceeded",
    )?;
    Ok(Some(format!(
        "{:02X}{:02X}{:02X}",
        rgb & 255,
        (rgb >> 8) & 255,
        (rgb >> 16) & 255
    )))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn plain_style(level: u16) -> Vec<u8> {
        [u32s(2), u16s(level), u32s(0), u32s(2), u32s(0)].concat()
    }

    fn ruler_with_axes(
        margins: [Option<i16>; 5],
        indents: [Option<i16>; 5],
    ) -> ruler::Ruler<'static> {
        ruler::Ruler {
            c_levels: None,
            default_tab_size: None,
            tabs: None,
            margins,
            indents,
        }
    }

    fn document_level0(margin: Option<i16>, indent: Option<i16>) -> DocumentAxes {
        let mut axes = [ParagraphAxes::default(); 5];
        axes[0] = ParagraphAxes { margin, indent };
        axes
    }

    #[test]
    fn text_shadow_uses_the_measured_binary_fallback_and_emboss_is_left_out() {
        let mut base = Level::empty(0);
        base.paragraph.margin = Some(0);
        base.paragraph.indent = Some(0);
        let levels = [base];
        let context = Context {
            levels: Some(&levels),
            ..Context::default()
        };
        for (bit, name) in [(0x10u32, "shadow"), (0x200, "emboss")] {
            let effect = [
                u32s(2),
                u16s(0),
                u32s(0),
                u32s(2),
                u32s(bit),
                u16s(bit as u16),
            ]
            .concat();
            if name == "shadow" {
                let projected = paragraphs("X", &effect, context, &mut 100, &mut 100_000).unwrap();
                let TextRun::Text(run) = &projected[0].runs[0] else {
                    panic!("expected a visible text run");
                };
                let shadow = run.shadow.as_ref().unwrap();
                assert_eq!(shadow.color, "000000");
                assert_eq!(
                    (shadow.alpha, shadow.blur, shadow.dist, shadow.dir),
                    (0.43137, 38100, 38100, 45.0)
                );
            } else {
                crate::rejection::take_best_effort();
                let projected = paragraphs("X", &effect, context, &mut 100, &mut 100_000).unwrap();
                assert!(matches!(&projected[0].runs[0], TextRun::Text(run) if run.text == "X"));
                let [(_, site)] = crate::rejection::take_best_effort()[..] else {
                    panic!("one effect left out")
                };
                assert!(site.contains(name), "{site}");
            }
            // A cleared effect bit and effect-only empty text stay admitted.
            let cleared = [u32s(2), u16s(0), u32s(0), u32s(2), u32s(bit), u16s(0)].concat();
            assert!(paragraphs("X", &cleared, context, &mut 100, &mut 100_000).is_ok());
            let empty = [
                u32s(1),
                u16s(0),
                u32s(0),
                u32s(1),
                u32s(bit),
                u16s(bit as u16),
            ]
            .concat();
            assert!(paragraphs("", &empty, context, &mut 100, &mut 100_000).is_ok());
        }
    }

    #[test]
    fn ambiguous_master_fields_reject_only_when_inherited() {
        let mut base = Level::empty(0);
        base.paragraph.margin = Some(0);
        base.paragraph.indent = Some(0);
        let levels = [base];
        let project = |style: &[u8], ambiguous: [u32; 5]| {
            paragraphs_with_axes(
                "X",
                style,
                Context {
                    levels: Some(&levels),
                    ..Context::default()
                },
                DirectAxes {
                    ruler: None,
                    document: None,
                    ambiguous: Some(&ambiguous),
                },
                &mut 100,
                &mut 100_000,
            )
        };
        let mut ambiguous = [0; 5];
        ambiguous[0] = master_chain::ALIGN;
        let error = project(&plain_style(0), ambiguous).unwrap_err();
        assert!(error.contains("ambiguous PowerPoint master paragraph"));
        // A direct alignment supplies the field itself.
        let aligned = [u32s(2), u16s(0), u32s(0x800), u16s(1), u32s(2), u32s(0)].concat();
        assert_eq!(project(&aligned, ambiguous).unwrap()[0].alignment, "ctr");
        // Other levels' ambiguity does not affect this paragraph.
        let mut elsewhere = [0; 5];
        elsewhere[1] = master_chain::ALIGN | master_chain::CHARACTER;
        assert!(project(&plain_style(0), elsewhere).is_ok());
        let mut character = [0; 5];
        character[0] = master_chain::CHARACTER;
        let error = project(&plain_style(0), character).unwrap_err();
        assert!(error.contains("ambiguous PowerPoint master character"));
    }

    #[test]
    fn direct_origins_resolve_local_level_then_document_type4_level0_by_field() {
        let document = document_level0(Some(180), Some(90));
        let project = |level, ruler, levels: Option<&[Level]>| {
            paragraphs_with_axes(
                "X",
                &plain_style(level),
                Context {
                    levels,
                    ..Context::default()
                },
                DirectAxes {
                    ruler,
                    document: Some(document),
                    ambiguous: None,
                },
                &mut 100,
                &mut 100_000,
            )
        };

        let model = project(0, None, None).unwrap();
        assert_eq!(model[0].mar_l, master_to_emu(180));
        assert_eq!(model[0].indent, master_to_emu(-90));

        let ruler = ruler_with_axes(
            [Some(144), None, None, None, None],
            [Some(144), None, None, None, None],
        );
        let model = project(0, Some(ruler), None).unwrap();
        assert_eq!(model[0].mar_l, master_to_emu(144));
        assert_eq!(model[0].indent, 0);

        let ruler = ruler_with_axes([Some(288), None, None, None, None], [None; 5]);
        let model = project(0, Some(ruler), None).unwrap();
        assert_eq!(model[0].mar_l, master_to_emu(288));
        assert_eq!(model[0].indent, master_to_emu(90 - 288));

        for local_indent in [-144, 144] {
            let ruler = ruler_with_axes([None; 5], [Some(local_indent), None, None, None, None]);
            let model = project(0, Some(ruler), None).unwrap();
            assert_eq!(model[0].mar_l, master_to_emu(180));
            assert_eq!(
                model[0].indent,
                master_to_emu(i64::from(local_indent) - 180)
            );
        }

        let mut inherited = Level::empty(0);
        inherited.paragraph.margin = Some(500);
        inherited.paragraph.indent = Some(400);
        let ruler = ruler_with_axes(
            [Some(0), None, None, None, None],
            [Some(0), None, None, None, None],
        );
        let model = project(0, Some(ruler), Some(std::slice::from_ref(&inherited))).unwrap();
        assert_eq!(model[0].mar_l, 0);
        assert_eq!(model[0].indent, 0);

        let vt_style = [u32s(4), u16s(0), u32s(0), u32s(4), u32s(0)].concat();
        let model = paragraphs_with_axes(
            "A\u{b}B",
            &vt_style,
            Context::default(),
            DirectAxes {
                ruler: None,
                document: Some(document),
                ambiguous: None,
            },
            &mut 100,
            &mut 100_000,
        )
        .unwrap();
        assert_eq!(model.len(), 1);
        assert_eq!(model[0].mar_l, master_to_emu(180));
        assert_eq!(model[0].indent, master_to_emu(-90));
    }

    #[test]
    fn document_origin_fills_each_level_from_its_own_entry_only() {
        let mut document = document_level0(Some(180), Some(90));
        document[1] = ParagraphAxes {
            margin: Some(288),
            indent: Some(288),
        };
        document[2] = ParagraphAxes {
            margin: Some(576),
            indent: None,
        };
        let axes = DirectAxes {
            ruler: None,
            document: Some(document),
            ambiguous: None,
        };
        let project = |level, axes| {
            paragraphs_with_axes(
                "X",
                &plain_style(level),
                Context::default(),
                axes,
                &mut 100,
                &mut 100_000,
            )
        };
        let model = project(1, axes).unwrap();
        assert_eq!((model[0].mar_l, model[0].indent), (master_to_emu(288), 0));

        // A level-1 local margin keeps the document level-1 first-line origin.
        let ruler = ruler_with_axes([None, Some(612), None, None, None], [None; 5]);
        let model = project(
            1,
            DirectAxes {
                ruler: Some(ruler),
                document: Some(document),
                ambiguous: None,
            },
        )
        .unwrap();
        assert_eq!(model[0].mar_l, master_to_emu(612));
        assert_eq!(model[0].indent, master_to_emu(288 - 612));

        // Neither level 0 nor another level stands in for an absent field.
        assert!(project(2, axes)
            .unwrap_err()
            .contains("indent requires model admission context"));
        assert!(project(3, axes)
            .unwrap_err()
            .contains("margin requires model admission context"));

        let ruler = ruler_with_axes(
            [None, None, Some(0), None, None],
            [None, None, Some(0), None, None],
        );
        let model = project(
            2,
            DirectAxes {
                ruler: Some(ruler),
                document: Some(document),
                ambiguous: None,
            },
        )
        .unwrap();
        assert_eq!((model[0].mar_l, model[0].indent), (0, 0));

        assert!(paragraphs(
            "X",
            &plain_style(0),
            Context::default(),
            &mut 100,
            &mut 100_000
        )
        .unwrap_err()
        .contains("margin requires model admission context"));
    }

    #[test]
    fn missing_font_size_stays_absent_instead_of_using_decoder_storage_default() {
        let mut base = Level::empty(0);
        base.paragraph.margin = Some(0);
        base.paragraph.indent = Some(0);
        let run = model_run("A", &base.character, Context::default(), &mut 100).unwrap();
        assert_eq!(run.font_size, None);
        let paragraph = model_paragraph(
            &base.paragraph,
            None,
            Context::default(),
            vec![],
            &base.character,
            &mut 10_000,
            &mut 10_000,
        )
        .unwrap();
        assert_eq!(paragraph.def_font_size, None);
        base.character.mask |= 0x20000;
        base.character.size = 24;
        let run = model_run("A", &base.character, Context::default(), &mut 100).unwrap();
        assert_eq!(run.font_size, Some(24.0));
    }

    #[test]
    fn direct_text_work_quota_keeps_resource_classification() {
        assert!(paragraphs("A", &[], Context::default(), &mut 0, &mut 100)
            .unwrap_err()
            .starts_with("LEGACY_RESOURCE_LIMIT:"));
    }

    #[test]
    fn uniform_text_storage_tracks_runs_not_character_count() {
        let text = "A".repeat(2048);
        let length = u32::try_from(text.len() + 1).unwrap();
        let style = [u32s(length), u16s(0), u32s(0), u32s(length), u32s(0)].concat();
        let mut base = Level::empty(0);
        base.paragraph.margin = Some(0);
        base.paragraph.indent = Some(0);
        let context = Context {
            levels: Some(std::slice::from_ref(&base)),
            ..Context::default()
        };
        let required = std::mem::size_of::<ModelParagraph>()
            + 2 * std::mem::size_of::<TextRun>()
            + text.len()
            + std::mem::size_of::<TextRunData>()
            + 1;
        let mut available = required;
        let result = paragraphs(&text, &style, context, &mut 10_000, &mut available).unwrap();
        assert_eq!(result[0].runs.len(), 1);
        assert_eq!(result[0].runs.capacity(), 2);
        assert_eq!(available, 0);
        assert!(
            paragraphs(&text, &style, context, &mut 10_000, &mut (required - 1))
                .unwrap_err()
                .starts_with("LEGACY_RESOURCE_LIMIT:")
        );
    }

    #[test]
    fn run_capacity_growth_is_charged_before_reserving() {
        let mut runs = Vec::new();
        let mut budget = 4 * std::mem::size_of::<TextRun>();
        for _ in 0..4 {
            reserve_run_slot(&mut runs, &mut budget).unwrap();
            runs.push(line_break(None));
        }
        assert_eq!(budget, 0);
        assert_eq!(runs.capacity(), 4);
        assert!(reserve_run_slot(&mut runs, &mut budget).is_err());
        assert_eq!(runs.len(), 4);
        assert_eq!(runs.capacity(), 4);
    }

    #[test]
    fn tab_storage_counts_structs_and_owned_alignment_strings() {
        let data = [
            4u32.to_le_bytes().as_slice(),
            &2u16.to_le_bytes(),
            &0i16.to_le_bytes(),
            &0u16.to_le_bytes(),
            &576i16.to_le_bytes(),
            &3u16.to_le_bytes(),
        ]
        .concat();
        let tabs = ruler::read_full(
            Record {
                kind: 4006,
                version: 0,
                instance: 0,
                payload: &data,
            },
            &mut 100,
        )
        .unwrap()
        .tabs
        .unwrap();
        let mut base = Level::empty(0);
        base.paragraph.margin = Some(0);
        base.paragraph.indent = Some(0);
        let context = Context {
            ruler_tabs: Some(tabs),
            ..Context::default()
        };
        let required =
            1 + 2 * std::mem::size_of::<TabStop>() + 1 + 3 + std::mem::size_of::<TextRunData>();
        let mut budget = required;
        let result = model_paragraph(
            &base.paragraph,
            None,
            context,
            vec![],
            &base.character,
            &mut 100,
            &mut budget,
        )
        .unwrap();
        assert_eq!(budget, 0);
        assert_eq!(result.tab_stops.len(), 2);
        assert_eq!(result.tab_stops[1].pos, 914400);
        assert!(model_paragraph(
            &base.paragraph,
            None,
            context,
            vec![],
            &base.character,
            &mut 100,
            &mut (required - 1)
        )
        .is_err());
    }

    fn u16s(value: u16) -> Vec<u8> {
        value.to_le_bytes().to_vec()
    }
    fn u32s(value: u32) -> Vec<u8> {
        value.to_le_bytes().to_vec()
    }

    fn explicit_origin() -> Level {
        let mut level = Level::empty(0);
        level.paragraph.margin = Some(0);
        level.paragraph.indent = Some(0);
        level
    }

    fn topology_style(total: u32, character_counts: &[u32]) -> Vec<u8> {
        let mut style = [u32s(total), u16s(0), u32s(0)].concat();
        for &count in character_counts {
            style.extend(u32s(count));
            style.extend(u32s(0));
        }
        style
    }

    #[test]
    fn paragraph_end_uses_the_cf_record_at_each_cr_not_the_last_visible_run() {
        // MS-PPT 2.9.41/44/46: explicit and implicit CRs are styled characters.
        let base = explicit_origin();
        let mut style = [u32s(4), u16s(0), u32s(0)].concat();
        for size in [24, 18, 36, 48] {
            style.extend([u32s(1), u32s(0x20000), u16s(size)].concat());
        }
        let model = paragraphs(
            "A\rB",
            &style,
            Context {
                levels: Some(std::slice::from_ref(&base)),
                ..Context::default()
            },
            &mut 100,
            &mut 100_000,
        )
        .unwrap();
        assert_eq!(
            model[0]
                .end_run_properties
                .as_ref()
                .and_then(|v| v.font_size),
            Some(18.0)
        );
        assert_eq!(
            model[1]
                .end_run_properties
                .as_ref()
                .and_then(|v| v.font_size),
            Some(48.0)
        );
        assert!(matches!(&model[0].runs[0], TextRun::Text(v) if v.font_size == Some(24.0)));
        assert!(matches!(&model[1].runs[0], TextRun::Text(v) if v.font_size == Some(36.0)));
    }

    #[test]
    fn cr_only_emboss_does_not_poison_visible_text_or_the_callers_effect_gate() {
        let mut base = explicit_origin();
        base.character.mask = 0x30000;
        base.character.size = 32;
        base.character.font = Some(0);
        let style = [
            u32s(2),
            u16s(0),
            u32s(0),
            u32s(1),
            u32s(0x20000),
            u16s(24),
            u32s(1),
            u32s(0x200),
            u16s(0x200),
        ]
        .concat();
        let gate = std::cell::Cell::new(None);
        let fonts = ["Arial".into()];
        let model = paragraphs(
            "X",
            &style,
            Context {
                fonts: &fonts,
                levels: Some(std::slice::from_ref(&base)),
                deferred_effect: Some(&gate),
                ..Context::default()
            },
            &mut 100,
            &mut 100_000,
        )
        .unwrap();
        assert_eq!(gate.get(), None);
        let end = model[0].end_run_properties.as_ref().unwrap();
        assert_eq!(
            (end.font_size, end.font_family.as_deref()),
            (Some(32.0), Some("Arial"))
        );
        assert!(matches!(&model[0].runs[0], TextRun::Text(v) if v.font_size == Some(24.0)));
        // The pre-existing visible emboss case stays rejected (the test above).
    }

    #[test]
    fn preserves_empty_leading_and_trailing_classic_paragraphs() {
        // MS-PPT 2.9.41 adds one implicit terminal CR outside TextBytesAtom.
        // A controlled Office roundtrip retained CR + "AB" + CR as three
        // paragraphs while one PF run covered all five UTF-16 positions and
        // the CF runs covered 1/2/2 positions.
        let base = explicit_origin();
        let style = topology_style(5, &[1, 2, 2]);
        let model = paragraphs(
            "\rAB\r",
            &style,
            Context {
                levels: Some(std::slice::from_ref(&base)),
                ..Context::default()
            },
            &mut 100,
            &mut 100_000,
        )
        .unwrap();
        assert_eq!(model.len(), 3);
        assert!(model[0].runs.is_empty());
        assert!(model[2].runs.is_empty());
        assert!(matches!(
            model[1].runs.as_slice(),
            [TextRun::Text(run)] if run.text == "AB"
        ));
    }

    #[test]
    fn preserves_classic_vertical_tab_as_an_explicit_line_break() {
        // The controlled Office protocol retained U+000B inside one classic
        // paragraph and roundtripped it as DrawingML a:br.
        let base = explicit_origin();
        let model = paragraphs(
            "AB\u{b}CD",
            &topology_style(6, &[6]),
            Context {
                levels: Some(std::slice::from_ref(&base)),
                ..Context::default()
            },
            &mut 100,
            &mut 100_000,
        )
        .unwrap();
        assert_eq!(model.len(), 1);
        assert!(matches!(
            model[0].runs.as_slice(),
            [TextRun::Text(first), TextRun::Break { .. }, TextRun::Text(last)]
                if first.text == "AB" && last.text == "CD"
        ));
    }

    #[test]
    fn accepts_a_valid_character_run_spanning_a_supplementary_scalar() {
        // Style run counts use UTF-16 positions. The scalar occupies two units;
        // the controlled classic file retained one run across all four text
        // units without splitting its surrogate pair.
        let base = explicit_origin();
        let model = paragraphs(
            "A😀B",
            &topology_style(5, &[5]),
            Context {
                levels: Some(std::slice::from_ref(&base)),
                ..Context::default()
            },
            &mut 100,
            &mut 100_000,
        )
        .unwrap();
        assert_eq!(model.len(), 1);
        assert!(matches!(
            model[0].runs.as_slice(),
            [TextRun::Text(run)] if run.text == "A😀B"
        ));
    }

    #[test]
    fn applies_one_body_ruler_tab_to_each_classic_paragraph() {
        // The controlled Office protocol retained one TextRulerAtom for a text
        // body containing multiple CR-delimited paragraphs, not paragraph-local
        // ruler arrays.
        let ruler_data = [
            4u32.to_le_bytes().as_slice(),
            &1u16.to_le_bytes(),
            &1152i16.to_le_bytes(),
            &0u16.to_le_bytes(),
        ]
        .concat();
        let tabs = ruler::read_full(
            Record {
                kind: 4006,
                version: 0,
                instance: 0,
                payload: &ruler_data,
            },
            &mut 100,
        )
        .unwrap()
        .tabs
        .unwrap();
        let base = explicit_origin();
        let model = paragraphs(
            "A\rB",
            &topology_style(4, &[4]),
            Context {
                levels: Some(std::slice::from_ref(&base)),
                ruler_tabs: Some(tabs),
                ..Context::default()
            },
            &mut 100,
            &mut 100_000,
        )
        .unwrap();
        assert_eq!(model.len(), 2);
        for paragraph in model {
            assert!(matches!(
                paragraph.tab_stops.as_slice(),
                [TabStop { pos: 1_828_800, algn }] if algn == "l"
            ));
        }
    }

    #[test]
    fn local_ruler_default_tab_overrides_inherited_paragraph_default_exactly() {
        let mut base = explicit_origin();
        base.paragraph.default_tab = Some(576);
        let project = |local_default_tab| {
            let ruler = ruler::Ruler {
                c_levels: None,
                default_tab_size: local_default_tab,
                tabs: None,
                margins: [None; 5],
                indents: [None; 5],
            };
            paragraphs_with_axes(
                "X",
                &plain_style(0),
                Context {
                    levels: Some(std::slice::from_ref(&base)),
                    ..Context::default()
                },
                DirectAxes {
                    ruler: Some(ruler),
                    document: None,
                    ambiguous: None,
                },
                &mut 100,
                &mut 100_000,
            )
            .unwrap()[0]
                .def_tab_sz
        };

        assert_eq!(project(None), Some(master_to_emu(576)));
        for value in [i16::MIN, -1, 0, 1, 288, 574, 577, 1152, i16::MAX] {
            assert_eq!(project(Some(value)), Some(master_to_emu(i64::from(value))));
        }
    }

    #[test]
    fn local_ruler_default_tab_applies_across_cr_paragraphs_and_vt_lines() {
        let mut base = explicit_origin();
        base.paragraph.default_tab = Some(576);
        let ruler = ruler::Ruler {
            c_levels: None,
            default_tab_size: Some(1152),
            tabs: None,
            margins: [None; 5],
            indents: [None; 5],
        };
        let model = paragraphs_with_axes(
            "A\u{b}B\rC",
            &topology_style(6, &[6]),
            Context {
                levels: Some(std::slice::from_ref(&base)),
                ..Context::default()
            },
            DirectAxes {
                ruler: Some(ruler),
                document: None,
                ambiguous: None,
            },
            &mut 100,
            &mut 100_000,
        )
        .unwrap();

        assert_eq!(model.len(), 2);
        assert!(model
            .iter()
            .all(|paragraph| paragraph.def_tab_sz == Some(master_to_emu(1152))));
        assert!(matches!(
            model[0].runs.as_slice(),
            [TextRun::Text(_), TextRun::Break { .. }, TextRun::Text(_)]
        ));
    }

    #[test]
    fn tab_stops_of_the_style_count_from_a_margin_beside_them() {
        let stops = |margin: u16| {
            let tabs = [u16s(2), u16s(576), u16s(0), u16s(1152), u16s(2)].concat();
            // leftMargin and indent, then the stops.
            let pf = [u32s(0x100500), u16s(margin), u16s(0), tabs].concat();
            let style = [u32s(2), u16s(0), pf, u32s(2), u32s(0)].concat();
            let model =
                paragraphs("x", &style, Context::default(), &mut 100, &mut 100_000).unwrap();
            model[0]
                .tab_stops
                .iter()
                .map(|tab| (tab.pos, tab.algn.clone()))
                .collect::<Vec<_>>()
        };
        assert_eq!(stops(0), [(914_400, "l".into()), (1_828_800, "r".into())]);
        assert_eq!(
            stops(288),
            [(1_371_600, "l".into()), (2_286_000, "r".into())]
        );
    }

    #[test]
    fn projects_inherited_binary_styles_breaks_and_signed_geometry() {
        let base = Level {
            paragraph: Paragraph {
                level: 0,
                rtl: Some(true),
                align: None,
                spacing: [Some(150), Some(-16), Some(-24)],
                bullet: bullet::Bullet {
                    enabled: Some(true),
                    character: Some(0x2022),
                    ..Default::default()
                },
                margin: Some(-10),
                indent: Some(20),
                default_tab: Some(576),
                tabs: None,
            },
            character: Character {
                mask: 0x20003,
                style: 1,
                size: 24,
                font: Some(0),
                ea: None,
                symbol: None,
                color: Some(0xfe33_2211),
                position: 0,
            },
        };
        // One paragraph run and one character run, both covering "A\nB" + CR.
        let style = [u32s(4), u16s(0), u32s(0), u32s(4), u32s(0)].concat();
        let fonts = ["Example".into()];
        let model = paragraphs(
            "A\nB",
            &style,
            Context {
                fonts: &fonts,
                levels: Some(&[base]),
                ..Context::default()
            },
            &mut 100,
            &mut 100_000,
        )
        .unwrap();
        assert_eq!(model[0].alignment, "r");
        assert!(model[0].mar_l < 0);
        assert_eq!(model[0].indent, master_to_emu(30));
        assert_eq!(model[0].space_before, Some(200));
        assert_eq!(model[0].space_after, Some(300));
        assert!(matches!(model[0].space_line, Some(SpaceLine::Pct { val }) if val == 150_000.0));
        assert_eq!(model[0].def_tab_sz, Some(914_400));
        assert!(matches!(
            model[0].runs.as_slice(),
            [TextRun::Text(_), TextRun::Break { .. }, TextRun::Text(_)]
        ));
        let TextRun::Text(run) = &model[0].runs[0] else {
            panic!()
        };
        assert_eq!(run.font_family.as_deref(), Some("Example"));
        assert_eq!(run.color.as_deref(), Some("112233"));
        assert_eq!(run.bold, Some(true));
        assert_eq!(run.italic, Some(false));
        assert_eq!(run.font_size, Some(24.0));
    }

    #[test]
    fn substitutes_slide_numbers_at_utf16_positions_and_bounds_output_work() {
        let style = [u32s(4), u16s(0), u32s(0), u32s(4), u32s(0)].concat();
        let mut base = Level::empty(0);
        base.paragraph.margin = Some(0);
        base.paragraph.indent = Some(0);
        let context = Context {
            slide_numbers: &[1],
            slide_number: 27,
            levels: Some(std::slice::from_ref(&base)),
            ..Context::default()
        };
        let model = paragraphs("A*B", &style, context, &mut 100, &mut 100_000).unwrap();
        let texts: Vec<_> = model[0]
            .runs
            .iter()
            .filter_map(|run| match run {
                TextRun::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(texts, ["A", "27", "B"]);
        assert!(paragraphs("A*B", &style, context, &mut 2, &mut 100_000).is_err());
        assert!(paragraphs("A*B", &style, context, &mut 100, &mut 1).is_err());
    }

    #[test]
    fn line_spacing_preserves_every_valid_native_value_without_xml_quantization() {
        let mut base = Level::empty(0);
        base.paragraph.margin = Some(0);
        base.paragraph.indent = Some(0);
        // MS-PPT 2.2.20: negative master units or percentages in 0..=13200.
        // One master unit is 1/576 inch = 1/8 point, exactly representable here.
        for value in i16::MIN..=i16::MAX {
            base.paragraph.spacing[0] = Some(value);
            let result = model_paragraph(
                &base.paragraph,
                None,
                Context::default(),
                vec![],
                &base.character,
                &mut 10_000,
                &mut 10_000,
            );
            if value > 13200 {
                assert!(result.unwrap_err().contains("percentage line spacing"));
            } else {
                let expected = if value < 0 {
                    SpaceLine::Pts {
                        val: -f64::from(value) / 8.0,
                    }
                } else {
                    SpaceLine::Pct {
                        val: f64::from(value) * 1000.0,
                    }
                };
                assert_eq!(result.unwrap().space_line, Some(expected), "{value}");
            }
        }
    }

    #[test]
    fn before_after_spacing_keeps_percentages_and_points_distinct() {
        let character = Level::empty(0).character;
        let project = |before, after| {
            let paragraph = Paragraph {
                spacing: [None, before, after],
                margin: Some(0),
                indent: Some(0),
                ..Level::empty(0).paragraph
            };
            model_paragraph(
                &paragraph,
                None,
                Context::default(),
                vec![],
                &character,
                &mut 10,
                &mut 10_000,
            )
            .unwrap()
        };
        // MS-PPT 2.2.20: 1..=13200 is a percentage of the line height.
        for value in [1, 20, 100, 13_200] {
            let model = project(Some(value), Some(value));
            let expected = Some(f64::from(value) * 1000.0);
            assert_eq!(
                (model.space_before, model.space_before_pct),
                (None, expected)
            );
            assert_eq!((model.space_after, model.space_after_pct), (None, expected));
        }
        // Zero and negative master units stay absolute points.
        let model = project(Some(0), Some(-80));
        assert_eq!(
            (model.space_before, model.space_before_pct),
            (Some(0), None)
        );
        assert_eq!(
            (model.space_after, model.space_after_pct),
            (Some(1000), None)
        );
        let model = project(None, None);
        assert_eq!((model.space_before, model.space_before_pct), (None, None));
        assert_eq!((model.space_after, model.space_after_pct), (None, None));
    }

    #[test]
    fn spacing_boundaries_and_unresolved_geometry_fail_closed() {
        let character = Level::empty(0).character;
        for (spacing, expected) in [
            (
                [Some(13_200), Some(13_201), None],
                "invalid PowerPoint percentage before/after",
            ),
            (
                [None, None, Some(i16::MAX)],
                "invalid PowerPoint percentage before/after",
            ),
            (
                [Some(13_201), None, None],
                "invalid PowerPoint percentage line",
            ),
        ] {
            let paragraph = Paragraph {
                spacing,
                margin: Some(0),
                indent: Some(0),
                ..Level::empty(0).paragraph
            };
            assert!(model_paragraph(
                &paragraph,
                None,
                Context::default(),
                vec![],
                &character,
                &mut 10,
                &mut 10_000,
            )
            .unwrap_err()
            .contains(expected));
        }
        let unresolved = Level::empty(0);
        assert!(model_paragraph(
            &unresolved.paragraph,
            None,
            Context::default(),
            vec![],
            &unresolved.character,
            &mut 10,
            &mut 10_000,
        )
        .unwrap_err()
        .contains("margin requires model admission context"));
    }

    #[test]
    fn rejects_surrogate_splits_before_allocating_model_runs() {
        // Paragraph covers the scalar plus CR; character runs illegally split
        // the UTF-16 surrogate pair after its first code unit.
        let style = [
            u32s(3),
            u16s(0),
            u32s(0),
            u32s(1),
            u32s(0),
            u32s(2),
            u32s(0),
        ]
        .concat();
        assert!(
            paragraphs("😀", &style, Context::default(), &mut 100, &mut 10_000)
                .unwrap_err()
                .contains("surrogate pair")
        );
    }

    fn read_bullet(mask: u32, bytes: &[u8]) -> bullet::Bullet {
        bullet::Bullet::read(
            &mut Reader {
                bytes,
                pos: 0,
                budget: &mut 100,
            },
            mask,
        )
        .unwrap()
    }

    fn full_bullet() -> bullet::Bullet {
        bullet::Bullet {
            enabled: Some(true),
            has_color: Some(true),
            has_font: Some(true),
            has_size: Some(true),
            character: Some(0x2022),
            font: Some(0),
            size: Some(75),
            color: Some(0x01000000),
        }
    }

    #[test]
    fn bullet_flags_and_values_inherit_independently() {
        // Only the enabled bit is valid; zero bits for the other flags in this
        // same word must not override inherited font/color/size flags.
        let direct = read_bullet(1, &[1, 0]);
        let fonts = ["Arial".into()];
        let scheme = [0x123456; 8];
        let context = Context {
            fonts: &fonts,
            scheme: Some(&scheme),
            ..Context::default()
        };
        let project =
            |bullet: &bullet::Bullet| model_bullet(bullet, None, context, &mut 1000).unwrap();
        let inherited = direct.inherit(&full_bullet());
        assert!(matches!(
            project(&inherited),
            ModelBullet::Char { ref ch, ref color, size_pct: Some(75.0), size_pts: None, ref font_family }
                if ch == "\u{2022}" && color.as_deref() == Some("563412")
                    && font_family.as_deref() == Some("Arial")
        ));
        let disabled = read_bullet(1, &[0, 0]).inherit(&inherited);
        assert!(matches!(project(&disabled), ModelBullet::None));
        // Explicit false flags follow the text instead of the inherited values.
        let follow = read_bullet(14, &[0, 0]).inherit(&inherited);
        assert!(matches!(
            project(&follow),
            ModelBullet::Char { ref ch, color: None, size_pct: None, size_pts: None, font_family: None }
                if ch == "\u{2022}"
        ));
        let changed = read_bullet(0x40, &50u16.to_le_bytes()).inherit(&inherited);
        assert!(matches!(
            project(&changed),
            ModelBullet::Char {
                size_pct: Some(50.0),
                ..
            }
        ));
        // A glyph without a valid enabled flag must not invent a list.
        assert!(matches!(
            project(&read_bullet(0x80, &0x2022u16.to_le_bytes())),
            ModelBullet::Inherit
        ));
    }

    #[test]
    fn omitted_enabled_bit_uses_a_resolved_master_bullet_character() {
        let mut level = Level::empty(1);
        level.paragraph.margin = Some(0);
        level.paragraph.indent = Some(0);
        level.paragraph.bullet.character = Some(0x2013);
        let levels = [Level::empty(0), level];
        let context = Context {
            levels: Some(&levels),
            ..Context::default()
        };
        let omitted = paragraphs("A", &plain_style(1), context, &mut 100, &mut 100_000).unwrap();
        assert!(matches!(
            omitted[0].bullet,
            ModelBullet::Char { ref ch, .. } if ch == "\u{2013}"
        ));
        let disabled_style = [u32s(2), u16s(1), u32s(1), u16s(0), u32s(2), u32s(0)].concat();
        let disabled = paragraphs("A", &disabled_style, context, &mut 100, &mut 100_000).unwrap();
        assert!(matches!(disabled[0].bullet, ModelBullet::None));
    }

    #[test]
    fn bullet_size_boundaries_and_unsupported_glyphs_never_get_clamped() {
        let project = |bullet: &bullet::Bullet| {
            model_bullet(bullet, None, Context::default(), &mut 1000).unwrap()
        };
        for (size, pct, pts) in [
            (25, Some(25.0), None),
            (400, Some(400.0), None),
            (-1, None, Some(1.0)),
            (-4000, None, Some(4000.0)),
            (i16::MIN, None, None),
            (-4001, None, None),
            (0, None, None),
            (24, None, None),
            (401, None, None),
            (i16::MAX, None, None),
        ] {
            let bullet = bullet::Bullet {
                size: Some(size),
                ..full_bullet()
            };
            assert!(
                matches!(project(&bullet), ModelBullet::Char { size_pct, size_pts, .. }
                    if size_pct == pct && size_pts == pts),
                "{size}"
            );
        }
        for character in [0, 9, 10, 13, 0xd800, 0xdfff, 0xfffe, 0xffff] {
            let bullet = bullet::Bullet {
                character: Some(character),
                ..full_bullet()
            };
            assert!(matches!(project(&bullet), ModelBullet::None));
        }
        let bullet = bullet::Bullet {
            character: Some('"' as u16),
            font: Some(u16::MAX),
            ..full_bullet()
        };
        // No font index or scheme colour is guessed.
        assert!(matches!(
            project(&bullet),
            ModelBullet::Char { ref ch, color: None, font_family: None, .. } if ch == "\""
        ));
        for bytes in [vec![], vec![0], vec![1, 0, 0]] {
            assert!(bullet::Bullet::read(
                &mut Reader {
                    bytes: &bytes,
                    pos: 0,
                    budget: &mut 100
                },
                0xff
            )
            .is_err());
        }
    }
}
