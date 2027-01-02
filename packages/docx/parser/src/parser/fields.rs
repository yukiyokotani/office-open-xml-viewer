//! Complex and simple fields (ECMA-376 §17.16).
use super::*;

/// One complex-field nesting level (between a `begin` and its matching `end`
/// fldChar, §17.16.18). Fields nest — a TOC field's result contains a PAGEREF
/// field per entry — so the parser tracks a stack of these frames rather than a
/// single flat state.
#[derive(Default)]
pub(super) struct FieldFrame {
    /// Stable within this field scope (body/story/table-cell). The TypeScript
    /// parser boundary scopes it by the owning container before layout sees it.
    occurrence_id: u32,
    /// Have we passed this frame's `separate` fldChar yet?
    pub(super) past_separate: bool,
    /// Accumulated instruction text for THIS frame (PAGE, TOC, PAGEREF, …).
    pub(super) instruction: String,
    /// Formatting from the first instrText run — used as the field's display format.
    pub(super) fmt: Option<RunFmt>,
    /// Formatting from the first non-empty cached-result run. ECMA-376
    /// §17.16.4.3 requires `\* MERGEFORMAT` updates to reuse this structure.
    pub(super) result_fmt: Option<RunFmt>,
    /// Enclosing hyperlink of the first non-empty cached-result run.
    pub(super) result_link: Option<HyperlinkTarget>,
    /// Fallback text captured between `separate` and `end`.
    pub(super) fallback: String,
    /// True when we recompute this field (PAGE/NUMPAGES) and swallow its cached result.
    /// False for complex fields (TOC, PAGEREF, REF, …) whose result is rendered as-is.
    pub(super) substitute: bool,
    /// True when this frame's instruction is a TOC field (§17.16.5.69).
    pub(super) is_toc: bool,
    /// Incremental first-token state for `is_toc`, so each instruction byte
    /// is examined once however many `instrText` runs the field has.
    pub(super) toc_scan: FirstTokenScan,
    /// Classified when `separate` closes the instruction region.
    field_type: String,
    /// REF/PAGEREF bookmark when the field-specific `\\h` switch is authored.
    hyperlink_anchor: Option<String>,
    /// §17.16.18 `w:fldLock`, of this field or of one around it, whose stored
    /// result includes the result of this field.
    pub(super) locked: bool,
    /// ECMA-376 §17.16.17 ffData legacy checkbox state. `checked` overrides
    /// `default`; absence means this field is not a checkbox form field.
    legacy_checkbox_checked: Option<bool>,
    /// MS-OE376 §2.1.505: Word displays no result for a FORMCHECKBOX nested
    /// inside another field, even though the standard permits the nesting.
    legacy_checkbox_nested: bool,
}

/// Library resource policy, not an ECMA-376 rule: §17.16.18 does not bound
/// complex-field nesting, and `begin` fldChars are flat run siblings, so the
/// XML depth guard does not apply. Real nesting (TOC → HYPERLINK → PAGEREF,
/// nested IF/REF) stays in single digits; unclosed `begin`s of a damaged
/// document also accumulate here. More open frames fail closed with a typed
/// resource error instead of retaining unbounded field state.
pub(super) const MAX_OPEN_COMPLEX_FIELDS: usize = 256;

/// The first whitespace-delimited token of a field instruction (§17.16.5.69
/// TOC), matched ASCII case-insensitively against the accumulated text
/// without rescanning it.
#[derive(Default)]
pub(super) struct FirstTokenScan {
    started: bool,
    ended: bool,
    len: usize,
    prefix: [char; 3],
}

impl FirstTokenScan {
    /// Feed the next instruction chunk; return whether the first token of the
    /// instruction so far is `TOC` (ASCII case-insensitive).
    pub(super) fn feed_is_toc(&mut self, chunk: &str) -> bool {
        for c in chunk.chars() {
            if self.ended {
                break;
            }
            if c.is_whitespace() {
                self.ended = self.started;
            } else {
                if self.len < self.prefix.len() {
                    self.prefix[self.len] = c;
                }
                self.started = true;
                self.len += 1;
            }
        }
        self.started
            && self.len == 3
            && self
                .prefix
                .iter()
                .zip(['T', 'O', 'C'])
                .all(|(c, expected)| c.eq_ignore_ascii_case(&expected))
    }
}

/// Stack of open field frames for the current paragraph content walk.
#[derive(Default)]
pub(super) struct FieldState {
    pub(super) stack: Vec<FieldFrame>,
    next_occurrence_id: u32,
    /// Open frames whose instruction is a TOC field; keeps `in_toc` O(1).
    pub(super) open_toc_frames: usize,
    /// `(stack index, anchor)` of every open frame past `separate` whose
    /// rendered result is a REF/PAGEREF `\h` hyperlink, innermost last.
    result_anchors: Vec<(usize, String)>,
    /// Boundaries up to and including the last one of a field that layout
    /// computes, so `at_reference_edge` needs no search.
    reference_edge: usize,
}

impl FieldState {
    /// The innermost open field frame, if any.
    pub(super) fn top(&self) -> Option<&FieldFrame> {
        self.stack.last()
    }
    pub(super) fn top_mut(&mut self) -> Option<&mut FieldFrame> {
        self.stack.last_mut()
    }
    /// True while we are anywhere inside an open TOC field. Word generates each
    /// TOC entry (and its nested PAGEREF page number) as a hyperlink
    /// (rStyle="Hyperlink") purely for navigation, but DISPLAYS the entry with
    /// its TOC paragraph style — not the Hyperlink character style's
    /// blue/underline. Result runs use this to suppress that styling. Any frame
    /// on the stack being a TOC field counts, so the nested PAGEREF result is
    /// covered too; instruction-phase runs never reach the render path.
    pub(super) fn in_toc(&self) -> bool {
        self.open_toc_frames != 0
    }

    /// Whether the next run stands at the edge of the stored result of a
    /// PAGEREF or STYLEREF field. Layout replaces the runs of that result as a
    /// whole, so no text may join across its edge. The state outlives a
    /// paragraph and the boundaries do not: the boundary itself decides.
    pub(super) fn at_reference_edge(
        &self,
        boundaries: &[ComplexFieldBoundaryWire],
        runs: usize,
    ) -> bool {
        self.reference_edge
            .checked_sub(1)
            .and_then(|last| boundaries.get(last))
            .is_some_and(|edge| {
                edge.run_index == runs && is_reference(&edge.field_type, &edge.instruction)
            })
    }

    /// The innermost open frame past `separate`, rendering its stored result,
    /// that carries a hyperlink anchor.
    pub(super) fn result_hyperlink_anchor(&self) -> Option<String> {
        self.result_anchors.last().map(|(_, anchor)| anchor.clone())
    }

    fn pop_frame(&mut self) -> Option<FieldFrame> {
        let frame = self.stack.pop()?;
        if frame.is_toc {
            self.open_toc_frames -= 1;
        }
        if self
            .result_anchors
            .last()
            .is_some_and(|(index, _)| *index == self.stack.len())
        {
            self.result_anchors.pop();
        }
        Some(frame)
    }
}

pub(super) fn field_control_run_fmt(r_node: roxmltree::Node, base_run: &RunFmt) -> RunFmt {
    let mut fmt = base_run.clone();
    if let Some(rpr) = child_w(r_node, "rPr") {
        apply_run(&mut fmt, &parse_run_fmt(rpr));
    }
    fmt
}

/// A run's first legacy checkBox: (checked, size in points).
pub(super) type LegacyCheckbox = Option<(bool, Option<f64>)>;

/// ECMA-376 §17.16.17 ffData: the run's first legacy checkBox state and size.
fn run_legacy_checkbox(r_node: roxmltree::Node) -> LegacyCheckbox {
    r_node
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == "checkBox")
        .map(|check_box| {
            let on_off = |name: &str| {
                child_w(check_box, name).map(|value| {
                    attr_w(value, "val")
                        .as_deref()
                        .and_then(parse_on_off)
                        .unwrap_or(true)
                })
            };
            let checked = on_off("checked")
                .or_else(|| on_off("default"))
                .unwrap_or(false);
            let size_pt = child_w(check_box, "size")
                .and_then(|size| attr_w(size, "val"))
                .and_then(|value| half_pt_to_pt(&value));
            (checked, size_pt)
        })
}

pub(super) fn begin_complex_field(
    field: &mut FieldState,
    r_node: roxmltree::Node,
    fld_char: roxmltree::Node,
    checkbox_cache: &mut Option<LegacyCheckbox>,
    control_fmt: &mut impl FnMut() -> RunFmt,
) {
    if field.stack.len() >= MAX_OPEN_COMPLEX_FIELDS {
        // Latch the typed resource error before any per-field work; the
        // operation fails at its boundary.
        let _ = ooxml_common::resource::observe_hard_limit(
            ooxml_common::resource::HardResourceLimitKind::DocxComplexFieldDepth,
            None,
            MAX_OPEN_COMPLEX_FIELDS as u64,
            field.stack.len() as u64 + 1,
        );
        return;
    }
    let occurrence_id = field.next_occurrence_id;
    field.next_occurrence_id = field.next_occurrence_id.saturating_add(1);
    // Every `begin` in a run sees the run's first checkBox; the caller's
    // per-run cache finds it once however many `begin` markers the run has.
    let legacy_checkbox = *checkbox_cache.get_or_insert_with(|| run_legacy_checkbox(r_node));
    let legacy_checkbox_checked = legacy_checkbox.map(|(checked, _)| checked);
    let legacy_checkbox_size_pt = legacy_checkbox.and_then(|(_, size)| size);
    let legacy_checkbox_nested = legacy_checkbox.is_some() && !field.stack.is_empty();
    // Legacy form fields keep their visible control formatting on the fldChar
    // begin run. Other complex fields use the first instruction run.
    let legacy_checkbox_fmt = legacy_checkbox_checked.map(|_| {
        let mut fmt = control_fmt();
        if let Some(size_pt) = legacy_checkbox_size_pt {
            fmt.font_size = Some(size_pt);
            fmt.font_size_cs = Some(size_pt);
        }
        fmt
    });
    field.stack.push(FieldFrame {
        occurrence_id,
        fmt: legacy_checkbox_fmt,
        legacy_checkbox_checked,
        legacy_checkbox_nested,
        locked: field.top().is_some_and(|outer| outer.locked)
            || on_off_attr(fld_char, "fldLock") == Some(true),
        ..FieldFrame::default()
    });
}

pub(super) fn separate_complex_field(
    field: &mut FieldState,
    runs: &[DocRun],
    complex_field_boundaries: &mut Vec<ComplexFieldBoundaryWire>,
) {
    let index = field.stack.len().wrapping_sub(1);
    if let Some(frame) = field.top_mut() {
        // §17.16.18: one `separate` divides instructions from the result. A
        // repeated marker would only re-derive the same facts and duplicate
        // the result boundary, so it is ignored.
        if frame.past_separate {
            return;
        }
        frame.past_separate = true;
        // Only locally-computed fields swallow their stored result. Other
        // complex fields render their stored result as ordinary run content.
        frame.substitute = frame.legacy_checkbox_checked.is_some()
            || classify_field(&frame.instruction) != "other";
        let semantics = classify_complex_field(&frame.instruction);
        frame.field_type = semantics.field_type;
        frame.hyperlink_anchor = semantics.hyperlink_anchor;
        let anchor = (!frame.substitute)
            .then(|| frame.hyperlink_anchor.clone())
            .flatten();
        if !frame.substitute {
            complex_field_boundaries.push(complex_field_boundary(frame, "start", runs.len()));
            if is_reference(&frame.field_type, &frame.instruction) {
                field.reference_edge = complex_field_boundaries.len();
            }
        }
        if let Some(anchor) = anchor {
            field.result_anchors.push((index, anchor));
        }
    }
}

pub(super) fn end_complex_field(
    field: &mut FieldState,
    base_run: &RunFmt,
    theme: &ThemeColors,
    revision: Option<&RunRevision>,
    link: Option<&HyperlinkTarget>,
    runs: &mut Vec<DocRun>,
    complex_field_boundaries: &mut Vec<ComplexFieldBoundaryWire>,
) {
    if let Some(mut frame) = field.pop_frame() {
        // `separate` can be absent when no stored result exists. Locally
        // computed fields are still complete at `end`.
        if !frame.past_separate {
            frame.substitute = frame.legacy_checkbox_checked.is_some()
                || classify_field(&frame.instruction) != "other";
        }
        if frame.substitute && !frame.legacy_checkbox_nested {
            let fmt = if has_mergeformat_switch(&frame.instruction) {
                frame
                    .result_fmt
                    .clone()
                    .or_else(|| frame.fmt.clone())
                    .unwrap_or_else(|| base_run.clone())
            } else {
                frame.fmt.clone().unwrap_or_else(|| base_run.clone())
            };
            let fallback = frame.legacy_checkbox_checked.map_or_else(
                || frame.fallback.clone(),
                |checked| {
                    if checked {
                        "☒".to_string()
                    } else {
                        "☐".to_string()
                    }
                },
            );
            runs.push(make_field_run(
                &frame.instruction,
                &fmt,
                &fallback,
                theme,
                revision,
                if frame.result_fmt.is_some() {
                    frame.result_link.as_ref()
                } else {
                    link
                },
            ));
        } else if !frame.legacy_checkbox_nested {
            let start = complex_field_boundaries
                .iter()
                .rev()
                .find(|start| start.occurrence_id == frame.occurrence_id)
                .map(|start| start.run_index);
            if frame.past_separate {
                complex_field_boundaries.push(complex_field_boundary(&frame, "end", runs.len()));
                if is_reference(&frame.field_type, &frame.instruction) {
                    field.reference_edge = complex_field_boundaries.len();
                }
            }
            // A STYLEREF whose stored result is absent or empty still shows
            // the text of its style: a run without text holds its place.
            // In the instruction of another field it is not shown.
            if !frame.locked
                && (!frame.past_separate || start == Some(runs.len()))
                && field
                    .stack
                    .iter()
                    .all(|outer| outer.past_separate && !outer.substitute)
                && crate::style_references::is_field(&frame.instruction)
            {
                let fmt = frame.fmt.as_ref().unwrap_or(base_run);
                runs.push(make_field_run(
                    &frame.instruction,
                    fmt,
                    "",
                    theme,
                    revision,
                    link,
                ));
            }
        }
    }
}

pub(super) struct ComplexFieldSemantics {
    pub(super) field_type: String,
    hyperlink_anchor: Option<String>,
}

/// Classify the complex-field facts needed by acquisition. REF (§17.16.5.51)
/// and PAGEREF (§17.16.5.45) both use the first field argument as a bookmark;
/// their field-specific `\\h` switch creates an internal hyperlink to it.
pub(super) fn classify_complex_field(instr: &str) -> ComplexFieldSemantics {
    let tokens: Vec<&str> = instr.split_whitespace().collect();
    let token = tokens.first().copied().unwrap_or_default();
    let field_type = if token.eq_ignore_ascii_case("REF") {
        "ref"
    } else if token.eq_ignore_ascii_case("PAGEREF") {
        "pageRef"
    } else {
        "other"
    };
    let has_hyperlink_switch = tokens
        .iter()
        .skip(2)
        .any(|candidate| candidate.eq_ignore_ascii_case("\\h"));
    let hyperlink_anchor = if field_type != "other" && has_hyperlink_switch {
        tokens
            .get(1)
            .map(|target| target.trim_matches(['\'', '"']).to_string())
            .filter(|target| !target.is_empty())
    } else {
        None
    };
    ComplexFieldSemantics {
        field_type: field_type.to_string(),
        hyperlink_anchor,
    }
}

fn complex_field_boundary(
    frame: &FieldFrame,
    boundary: &str,
    run_index: usize,
) -> ComplexFieldBoundaryWire {
    ComplexFieldBoundaryWire {
        occurrence_id: frame.occurrence_id,
        boundary: boundary.to_string(),
        run_index,
        field_type: frame.field_type.clone(),
        instruction: frame.instruction.trim().to_string(),
        hyperlink_anchor: frame.hyperlink_anchor.clone(),
        locked: frame.locked && is_reference(&frame.field_type, &frame.instruction),
    }
}

/// Whether layout computes the result of a complex field.
pub(super) fn is_reference(field_type: &str, instruction: &str) -> bool {
    field_type == "pageRef" || crate::style_references::is_field(instruction)
}

pub(super) fn make_field_run(
    instr: &str,
    fmt: &RunFmt,
    fallback: &str,
    theme: &ThemeColors,
    revision: Option<&RunRevision>,
    link: Option<&HyperlinkTarget>,
) -> DocRun {
    let field_type = classify_field(instr);
    DocRun::Field(Box::new(FieldRun {
        field_type,
        instruction: instr.trim().to_string(),
        fallback_text: fallback.to_string(),
        is_link: link.is_some(),
        hyperlink: link.and_then(|target| target.href.clone()),
        hyperlink_anchor: link.and_then(|target| target.anchor.clone()),
        bold: fmt.bold.unwrap_or(false),
        italic: fmt.italic.unwrap_or(false),
        underline: fmt.underline.unwrap_or(false),
        strikethrough: fmt.strikethrough.unwrap_or(false),
        font_size: fmt.font_size.unwrap_or(DEFAULT_FONT_SIZE),
        color: fmt.color.clone(),
        font_family: theme
            .resolve_font_ref(fmt.font_family_ascii.clone())
            .or_else(|| theme.resolve_font_ref(fmt.font_family_east_asia.clone())),
        font_family_high_ansi: theme.resolve_font_ref(fmt.font_family_high_ansi.clone()),
        font_slots: resolved_run_font_slots(fmt, theme),
        font_family_east_asia: theme.resolve_font_ref(fmt.font_family_east_asia.clone()),
        font_hint: fmt.font_hint.clone(),
        rtl: fmt.rtl,
        cs: fmt.cs_toggle,
        font_family_cs: theme.resolve_font_ref(fmt.font_family_cs.clone()),
        font_size_cs: fmt.complex_script_size(),
        bold_cs: fmt.bold_cs,
        italic_cs: fmt.italic_cs,
        lang_bidi: fmt.lang_bidi.clone(),
        lang_east_asia: fmt.lang_east_asia.clone(),
        lang: fmt.lang.clone(),
        lang_script_class: None,
        lang_east_asia_automatic: language_axis_automatic(
            &fmt.lang_east_asia,
            fmt.lang_east_asia_empty,
        ),
        lang_bidi_automatic: language_axis_automatic(&fmt.lang_bidi, fmt.lang_bidi_empty),
        background: crate::styles::run_displayed_background(fmt),
        vert_align: fmt.script_alignment(),
        all_caps: fmt.all_caps.unwrap_or(false),
        small_caps: fmt.small_caps.unwrap_or(false),
        double_strikethrough: fmt.dstrike.unwrap_or(false),
        effects: fmt.effects.resolved(),
        highlight: fmt.highlight.clone(),
        emphasis_mark: fmt.emphasis_mark.clone(),
        typography_acquisition: Some(run_typography_wire(fmt, None, revision)),
        locked: false,
    }))
}

fn classify_field(instr: &str) -> String {
    let token = instr
        .split_whitespace()
        .next()
        .unwrap_or("")
        .to_ascii_uppercase();
    match token.as_str() {
        "PAGE" => "page".to_string(),
        "NUMPAGES" => "numPages".to_string(),
        // ECMA-376 §17.16.5.16 DATE / §17.16.5.72 TIME — display the CURRENT
        // date/time filtered through the field's `\@` date-time picture
        // (§17.16.4.1). Classified as recomputable so the fldChar `separate`
        // handler sets `substitute=true`: the authored cached result is swallowed
        // (and preserved as the run's `fallback_text`) and the renderer formats
        // the injected current time from the instruction's picture instead.
        "DATE" => "date".to_string(),
        "TIME" => "time".to_string(),
        // §17.16.17 ffData/checkBox supplies the semantic state. The parser
        // emits a stable text fallback so Canvas layout and paint retain one
        // visible inline control even when the legacy field has no cached run.
        "FORMCHECKBOX" => "checkbox".to_string(),
        _ => "other".to_string(),
    }
}

fn has_mergeformat_switch(instr: &str) -> bool {
    let mut tokens = instr.split_whitespace();
    let mut previous = tokens.next();
    for token in tokens {
        if previous == Some("\\*") && token.eq_ignore_ascii_case("MERGEFORMAT") {
            return true;
        }
        previous = Some(token);
    }
    false
}
