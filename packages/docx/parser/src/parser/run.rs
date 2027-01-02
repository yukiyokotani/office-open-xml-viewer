//! Runs: formatting, segments and the content of `w:r`.
use super::*;

/// Record a hosting run's §17.3.2.24 position on its inline (non-anchor) object.
fn set_inline_object_position(run: &mut DocRun, position: Option<f64>) {
    match run {
        DocRun::Shape(shape) if shape.inline => shape.inline_position = position,
        DocRun::Image(image) if !image.anchor => image.inline_position = position,
        DocRun::Chart(chart) if !chart.anchor => chart.inline_position = position,
        // An unavailable inline picture or chart keeps the position its
        // resource would have.
        DocRun::UnavailableDrawing(drawing) if drawing.anchor_acquisition.is_none() => {
            drawing.inline_position = position
        }
        _ => {}
    }
}

/// The UTF-16 length of a run text that only grows, counted once for
/// all the `<w:noBreakHyphen/>` of the run.
#[derive(Default)]
struct CountedText {
    run: usize,
    bytes: usize,
    utf16: usize,
}

impl CountedText {
    fn utf16_len(&mut self, run: usize, text: &str) -> usize {
        if self.run != run {
            *self = Self {
                run,
                ..Self::default()
            };
        }
        self.utf16 += text[self.bytes..].encode_utf16().count();
        self.bytes = text.len();
        self.utf16
    }
}

/// True when `a` and `b` would render identically but for their `text`
/// content, so appending `b.text` onto `a.text` and dropping `b` changes
/// nothing visible. Used to absorb a `<w:noBreakHyphen/>`-injected "-" into a
/// visually-matching neighbour that Word happened to author as a separate
/// `<w:r>` (see the "noBreakHyphen" arm above) — the split into multiple runs
/// carries no formatting difference, so the RUN boundary itself must not
/// become a line-breaking position (§17.3.3.18).
///
/// `ruby` / `revision` / `note_ref` are excluded from the field list on
/// purpose: any run carrying one of those is semantically special (a ruby
/// base, a tracked-change span, a footnote/endnote reference marker), so we
/// require BOTH sides to have none of them rather than compare their
/// contents — merging text into (or out of) such a run would be wrong even
/// if the annotation happened to match.
pub(super) fn text_runs_mergeable(a: &TextRun, b: &TextRun) -> bool {
    // A separator marker run stays its own empty run: text before or after
    // it in the same `w:r` never joins it.
    !a.note_separator_marker
        && !b.note_separator_marker
        && !a.optional_hyphen
        && !b.optional_hyphen
        && !a.symbol_character
        && !b.symbol_character
        && a.ruby.is_none()
        && b.ruby.is_none()
        && a.revision.is_none()
        && b.revision.is_none()
        && a.note_ref.is_none()
        && b.note_ref.is_none()
        && a.bold == b.bold
        && a.italic == b.italic
        && a.underline == b.underline
        && a.underline_style == b.underline_style
        && a.underline_color == b.underline_color
        && a.strikethrough == b.strikethrough
        && a.font_size == b.font_size
        && a.color == b.color
        && a.font_family == b.font_family
        && a.font_family_high_ansi == b.font_family_high_ansi
        && a.font_slots == b.font_slots
        && a.font_family_east_asia == b.font_family_east_asia
        && a.font_hint == b.font_hint
        && a.is_link == b.is_link
        && a.background == b.background
        && a.color_auto == b.color_auto
        && a.border == b.border
        && a.vert_align == b.vert_align
        && a.hyperlink == b.hyperlink
        && a.hyperlink_anchor == b.hyperlink_anchor
        && a.all_caps == b.all_caps
        && a.small_caps == b.small_caps
        && a.double_strikethrough == b.double_strikethrough
        && a.effects == b.effects
        && a.highlight == b.highlight
        && a.emphasis_mark == b.emphasis_mark
        && a.rtl == b.rtl
        && a.cs == b.cs
        && a.font_family_cs == b.font_family_cs
        && a.font_size_cs == b.font_size_cs
        && a.bold_cs == b.bold_cs
        && a.italic_cs == b.italic_cs
        && a.lang_bidi == b.lang_bidi
        && a.lang_east_asia == b.lang_east_asia
        && a.lang == b.lang
        && a.lang_east_asia_automatic == b.lang_east_asia_automatic
        && a.lang_bidi_automatic == b.lang_bidi_automatic
        && a.snap_to_grid == b.snap_to_grid
        // Character metrics change measured or painted geometry, so every one
        // must match before a noBreakHyphen run can be folded into its neighbour.
        && a.char_spacing == b.char_spacing
        && a.fit_text_val == b.fit_text_val
        && a.fit_text_id == b.fit_text_id
        && a.char_scale == b.char_scale
        && a.position == b.position
        && a.kerning == b.kerning
        && a.east_asian_vert == b.east_asian_vert
        && a.east_asian_vert_compress == b.east_asian_vert_compress
        // Public-equivalent runs can still differ in theme/shadow/frame or raw
        // diagnostic facts. Merging them would discard the second run's private
        // acquisition contract before retained layout sees it.
        && a.typography_acquisition == b.typography_acquisition
}

/// Prepend the zero-advance host-character metrics for a floating DrawingML
/// payload. The metrics belong to the enclosing WordprocessingML `<w:r>`, so a
/// group expanded into multiple drawing runs must still receive exactly one.
pub(super) fn prepend_anchor_host_metrics(
    drawing_runs: &mut Vec<DocRun>,
    anchor_host_metrics: &AnchorHostMetrics,
) {
    let has_floating_drawing = drawing_runs.iter().any(|run| match run {
        DocRun::Image(image) => image.anchor,
        DocRun::Chart(chart) => chart.anchor,
        DocRun::UnavailableDrawing(drawing) => drawing.anchor_acquisition.is_some(),
        // A `wp:inline` shape (§20.4.2.8) is in the line, not floating: it has
        // no zero-advance host character (issue #2063).
        DocRun::Shape(shape) => !shape.inline,
        _ => false,
    });
    if has_floating_drawing {
        let occurrence_id = drawing_runs
            .iter()
            .find_map(|run| match run {
                DocRun::Image(image) => image.anchor_acquisition.as_ref(),
                DocRun::Chart(chart) => chart.anchor_acquisition.as_ref(),
                DocRun::UnavailableDrawing(drawing) => drawing.anchor_acquisition.as_ref(),
                DocRun::Shape(shape) => shape.anchor_acquisition.as_ref(),
                _ => None,
            })
            .map(|facts| facts.occurrence_id.clone());
        let mut host = anchor_host_metrics.clone();
        host.anchor_occurrence_id = occurrence_id;
        drawing_runs.insert(0, DocRun::AnchorHost(host));
    }
}

/// Run formatting: the paragraph-level `base_run`, then the rStyle chain
/// (§17.3.2.29), then direct rPr. ECMA-376 §17.7.2 (Style Hierarchy) applies
/// character styles ON TOP of the paragraph's run formatting (Document
/// defaults < Table < Numbering < Paragraph < Character < Direct); they must
/// not re-introduce docDefaults or the default paragraph style — those are
/// already baked into base_run.
pub(super) fn run_formatting(
    rpr_node: Option<roxmltree::Node>,
    base_run: &RunFmt,
    style_map: &StyleMap,
) -> RunFmt {
    let mut fmt = base_run.clone();
    if let Some(rpr) = rpr_node {
        if let Some(rs) = child_w(rpr, "rStyle").and_then(|n| attr_w(n, "val")) {
            let style_run = style_map.resolve_run_style(&rs);
            apply_character_style(&mut fmt, &style_run, style_map);
        }
        let direct = parse_run_fmt(rpr);
        apply_run(&mut fmt, &direct);
    }
    fmt
}

/// One visible stretch of a run that also carries complex-field markup: the
/// element children from `first` to `last` (inclusive siblings) other than
/// `rPr` and `instrText`, with the run's `rPr` found once for every segment.
#[derive(Clone, Copy)]
pub(super) struct RunSegment<'a, 'input, 'f> {
    pub(super) first: roxmltree::Node<'a, 'input>,
    pub(super) last: roxmltree::Node<'a, 'input>,
    pub(super) rpr: Option<roxmltree::Node<'a, 'input>>,
    /// [`run_formatting`] of the whole run, resolved once.
    pub(super) fmt: &'f RunFmt,
}

impl<'a, 'input> RunSegment<'a, 'input, '_> {
    fn children(self) -> impl Iterator<Item = roxmltree::Node<'a, 'input>> {
        let last = self.last.id();
        std::iter::successors(Some(self.first), move |node| {
            (node.id() != last).then(|| node.next_sibling()).flatten()
        })
        .filter(|node| node.is_element() && !matches!(node.tag_name().name(), "rPr" | "instrText"))
    }
}

// Same parse-context threading as handle_run_in_para.
#[allow(clippy::too_many_arguments)]
pub(super) fn parse_run_inner(
    node: roxmltree::Node,
    base_run: &RunFmt,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    runs: &mut Vec<DocRun>,
    comment_marks: &mut Vec<crate::types::DocxCommentMark>,
    link_href: Option<Option<String>>,
    // §17.16.23 `w:anchor` — internal bookmark target, threaded alongside
    // `link_href`. `None` when the link has no anchor / this is not a link run.
    link_anchor: Option<String>,
    preserve_comment_boundary: bool,
    revision: Option<&RunRevision>,
    // True when this run is part of a TOC field's result (§17.16.5.69). Used to
    // suppress the Hyperlink character style's blue/underline on TOC entries.
    in_toc: bool,
    depth: DepthGuard,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
    collect_run_diagnostics: bool,
    segment: Option<RunSegment<'_, '_, '_>>,
) {
    // Merge run-level formatting. A field-bearing run resolves it once for
    // all of its visible segments.
    let (rpr_node, mut fmt) = match segment {
        // A hidden run is skipped below before any copy is needed; check the
        // shared formatting first so hidden segments cost nothing.
        Some(segment) if segment.fmt.vanish.unwrap_or(false) => return,
        Some(segment) => (segment.rpr, segment.fmt.clone()),
        None => {
            let rpr_node = child_w(node, "rPr");
            (rpr_node, run_formatting(rpr_node, base_run, style_map))
        }
    };

    // Skip hidden runs entirely
    if fmt.vanish.unwrap_or(false) {
        return;
    }
    if collect_run_diagnostics {
        collect_text_effect_diagnostic(rpr_node, diagnostics);
    }

    // Word renders TOC-field hyperlinks with the surrounding TOC paragraph style,
    // NOT the Hyperlink character style's blue/underline — the entries carry
    // rStyle="Hyperlink" only for navigation. (Word runtime behavior; ECMA-376
    // §17.16.5.69 doesn't pin field-result display.) We revert only color and
    // underline back to the paragraph base (TOC1/TOC2), so the bold/italic those
    // styles supply (PR #524) is kept. A standalone internal link OUTSIDE a TOC
    // field keeps its Hyperlink blue/underline (PR #516). Restricted to actual
    // hyperlink runs (`link_href.is_some()`) so non-link TOC runs are untouched.
    if in_toc && link_href.is_some() {
        fmt.color = base_run.color.clone();
        fmt.color_auto = base_run.color_auto;
        fmt.underline = base_run.underline;
    }

    // ECMA-376 §17.16.22 (<w:hyperlink>) defines link *structure* only — the
    // r:id / w:anchor targets and click behaviour. It carries no visual styling.
    // A link's blue/underline appearance comes entirely from the run's character
    // style (typically `rStyle="Hyperlink"`, §17.3.2.29) plus any direct rPr, which
    // are already resolved into `fmt` above. So both external (URL) and internal
    // (anchor: TOC entries, cross-references) links honour the resolved `fmt`
    // identically; we do not strip styling from internal links nor synthesize
    // blue/underline for external ones. `is_link` still records link presence so
    // the renderer can hit-test, and `hyperlink` carries the resolved href.
    let is_link = link_href.is_some();
    let hyperlink = link_href.clone().flatten();
    // §17.16.23 — internal bookmark target. Recorded independently of the
    // external URL: when a link has both, `hyperlink` (external) wins downstream
    // but the anchor is preserved here; an anchor-only link surfaces here alone.
    let hyperlink_anchor = link_anchor.clone();

    let bold = fmt.bold.unwrap_or(false);
    let italic = fmt.italic.unwrap_or(false);
    let underline = fmt.underline.unwrap_or(false);
    // §17.3.2.40 underline style / colour. Only carried when the run is actually
    // underlined (a stale inherited style behind a `w:u val="none"` must not
    // surface). `underline_style` stays raw ST_Underline (§17.18.99); the
    // renderer maps it to DrawingML §20.1.10.82 for `core::drawUnderline`.
    let underline_style = if underline {
        fmt.underline_style.clone()
    } else {
        None
    };
    let underline_color = if underline {
        fmt.underline_color.clone()
    } else {
        None
    };
    let strikethrough = fmt.strikethrough.unwrap_or(false);
    let font_size = fmt.font_size.unwrap_or(DEFAULT_FONT_SIZE);
    let color = fmt.color.clone();
    let font_family = theme
        .resolve_font_ref(fmt.font_family_ascii.clone())
        .or_else(|| theme.resolve_font_ref(fmt.font_family_east_asia.clone()));
    let font_family_high_ansi = theme.resolve_font_ref(fmt.font_family_high_ansi.clone());
    let font_slots = resolved_run_font_slots(&fmt, theme);
    // ECMA-376 §17.3.2.26 eastAsia axis, resolved INDEPENDENTLY of ascii so the
    // renderer can pick per character (CJK glyphs → eastAsia face). `font_family`
    // above keeps the conflated single-font fallback for non-per-char paths.
    let font_family_east_asia = theme.resolve_font_ref(fmt.font_family_east_asia.clone());
    // A floating drawing remains attached to an anchor character in this run.
    // ECMA-376 §20.4.2.3 defines the floating placement; Word's line formatter
    // still sizes that anchor character from the resolved §17.3.2 run
    // properties. Preserve those metrics on emitted shapes instead of dropping
    // them at the parser/model boundary.
    let anchor_host_metrics = AnchorHostMetrics {
        font_size,
        font_family: font_family.clone(),
        font_family_east_asia: font_family_east_asia.clone(),
        bold,
        italic,
        anchor_occurrence_id: None,
        list_label: None,
    };
    // ECMA-376 §17.3.2.24: the hosting run's raise/lower moves its inline
    // objects like its text (WORD_INLINE_OBJECT_POSITION).
    let inline_position = fmt
        .position
        .filter(|value| *value != 0.0 && value.is_finite());
    let attach_drawing_run_facts = |drawing_runs: &mut Vec<DocRun>| {
        // An inline drawing is one character of this resolved outer run.
        // Preserve all font slots before its text-box content starts a separate
        // story. It needs automatic leading, not a synthetic anchor character.
        let mut facts = None;
        for drawing in drawing_runs.iter_mut() {
            set_inline_object_position(drawing, inline_position);
            let target = match drawing {
                DocRun::Shape(shape) if shape.inline => Some(&mut shape.inline_object_font_facts),
                DocRun::Image(image) if !image.anchor => Some(&mut image.inline_object_font_facts),
                // An inline picture placeholder carries the picture's run facts.
                DocRun::UnavailableDrawing(drawing)
                    if drawing.anchor_acquisition.is_none()
                        && matches!(
                            drawing.resource_kind,
                            UnavailableDrawingResourceKind::Image
                        ) =>
                {
                    Some(&mut drawing.inline_object_font_facts)
                }
                _ => None,
            };
            if let Some(target) = target {
                let facts = facts.get_or_insert_with(|| {
                    let mut facts = resolved_run_font_facts(&fmt, theme);
                    facts.font_size.get_or_insert(font_size);
                    facts
                });
                *target = Some(Box::new(facts.clone()));
            }
        }
        prepend_anchor_host_metrics(drawing_runs, &anchor_host_metrics);
    };
    let vert_align = fmt.script_alignment();
    let all_caps = fmt.all_caps.unwrap_or(false);
    let small_caps = fmt.small_caps.unwrap_or(false);
    let double_strikethrough = fmt.dstrike.unwrap_or(false);
    let effects = fmt.effects.resolved();
    let highlight = fmt.highlight.clone();
    // ECMA-376 §17.3.2.12 w:em — emphasis mark (boten). Travels to the model so
    // the renderer can stamp the per-glyph mark; does not affect layout metrics.
    let emphasis_mark = fmt.emphasis_mark.clone();
    // Run-level color=auto (§17.3.2.6) and border/box (§17.3.2.4). color_auto
    // travels so the renderer can pick black/white from the effective
    // background (implementation-defined contrast; no normative algorithm); the
    // EdgeBorder is mapped to the serialized RunBorder shape.
    let color_auto = fmt.color_auto;
    let border = fmt.border.as_ref().map(|b| crate::types::RunBorder {
        style: b.style.clone(),
        color: b.color.clone(),
        width: b.width,
        space: b.space,
    });
    // RTL / complex-script properties (ECMA-376 §17.3.2.30 / §17.3.2.26 /
    // §17.3.2.39). The renderer uses `rtl` to drive complex-script shaping and
    // the UAX#9 reordering / direction-mirroring pass. The cs font goes through
    // the same theme-ref resolution as the ascii/eastAsia axes so consumers
    // receive a literal family.
    let rtl = fmt.rtl;
    let cs_toggle = fmt.cs_toggle;
    let font_family_cs = theme.resolve_font_ref(fmt.font_family_cs.clone());
    let font_size_cs = fmt.complex_script_size();
    // Complex-script bold / italic (ECMA-376 §17.3.2.3 / §17.3.2.17) and the
    // complex-script language tag (§17.3.2.20). Recorded so the renderer can
    // route cs-classified content to cs formatting and decide AN digit ordering.
    let bold_cs = fmt.bold_cs;
    let italic_cs = fmt.italic_cs;
    let lang_bidi = fmt.lang_bidi.clone();
    let lang_east_asia = fmt.lang_east_asia.clone();
    let lang = fmt.lang.clone();
    let lang_east_asia_automatic =
        language_axis_automatic(&fmt.lang_east_asia, fmt.lang_east_asia_empty);
    let lang_bidi_automatic = language_axis_automatic(&fmt.lang_bidi, fmt.lang_bidi_empty);
    let font_hint = fmt.font_hint.clone();
    let snap_to_grid = fmt.snap_to_grid;
    // Run character metrics (ECMA-376 §17.3.2.35 spacing / §17.3.2.43 w /
    // §17.3.2.24 position / §17.3.2.19 kern), resolved through the style chain
    // into `fmt`. The renderer applies char_spacing via ctx.letterSpacing,
    // char_scale as a horizontal glyph stretch, position as a baseline y-offset,
    // and kern as the ctx.fontKerning threshold (all measure==paint).
    let char_spacing = fmt.char_spacing;
    let fit_text_val = fmt.fit_text.as_ref().map(|fit_text| fit_text.val);
    let fit_text_id = fmt
        .fit_text
        .as_ref()
        .and_then(|fit_text| fit_text.id.clone());
    let char_scale = fmt.char_scale;
    let position = fmt.position;
    let kerning = fmt.kerning;
    // East Asian typography (ECMA-376 §17.3.2.10 eastAsianLayout), resolved
    // through the style chain into `fmt`. `east_asian_vert` (縦中横) drives the
    // vertical (tbRl) renderer's horizontal-in-vertical cell; `vert_compress`
    // fits it to the line height. `combine`/`combine_brackets` are carried for a
    // future two-lines-in-one implementation (parsed, not yet drawn).
    let east_asian_vert = fmt.east_asian_vert;
    let east_asian_vert_compress = fmt.east_asian_vert_compress;
    let east_asian_combine = fmt.east_asian_combine;
    let east_asian_combine_brackets = fmt.east_asian_combine_brackets.clone();
    let typography_acquisition = Some(run_typography_wire(&fmt, None, revision));

    // Set by the "noBreakHyphen" arm below when it just pushed/extended a text
    // run for a `<w:noBreakHyphen/>` — tells the VERY NEXT loop iteration's
    // "t"/"delText" arm (if any) to merge into that same run rather than
    // start a new segment, so a same-`<w:r>` `<w:noBreakHyphen/><w:t>…</w:t>`
    // pair (the 2nd/3rd runs of the §17.3.3.18 spec example) collapses to one
    // text run and carries no run-boundary line-break opportunity. Cleared at
    // the top of every iteration so it only ever bridges ONE adjacent pair.
    let mut merge_into_prev_text = false;
    // The UTF-16 length of the last text run, as far as it was counted.
    let mut counted = CountedText::default();
    // A comment boundary is zero-width but must remain at its exact position in
    // CT_R child order. It prevents only the noBreakHyphen coalescing that would
    // otherwise erase that boundary; ordinary run children retain their order.
    let mut preserve_next_comment_boundary = preserve_comment_boundary;

    let children: Box<dyn Iterator<Item = roxmltree::Node>> = match segment {
        Some(segment) => Box::new(segment.children()),
        None => Box::new(node.children().filter(|n| n.is_element())),
    };
    for child in children {
        let merge_here = merge_into_prev_text;
        merge_into_prev_text = false;
        match child.tag_name().name() {
            "t" | "delText" => {
                // ECMA-376 §17.13.5: text inside <w:del> is wrapped in
                // <w:delText> instead of <w:t>, but otherwise carries the
                // same content. Accept both and attach the revision below.
                let text = child.text().unwrap_or("").to_string();
                if !text.is_empty() {
                    let this = TextRun {
                        text,
                        character_style_id: None,
                        no_break_before: false,
                        no_break_after: false,
                        no_break_hyphen_offsets: Vec::new(),
                        optional_hyphen: false,
                        ruby_base_continuation: false,
                        symbol_character: false,
                        space_advance_pt: None,
                        list_label: None,
                        field_value: false,
                        bold,
                        italic,
                        underline,
                        underline_style: underline_style.clone(),
                        underline_color: underline_color.clone(),
                        strikethrough,
                        font_size,
                        color: color.clone(),
                        font_family: font_family.clone(),
                        font_family_high_ansi: font_family_high_ansi.clone(),
                        font_slots: font_slots.clone(),
                        font_family_east_asia: font_family_east_asia.clone(),
                        font_hint: font_hint.clone(),
                        is_link,
                        background: crate::styles::run_displayed_background(&fmt),
                        color_auto,
                        border: border.clone(),
                        vert_align: vert_align.clone(),
                        hyperlink: hyperlink.clone(),
                        hyperlink_anchor: hyperlink_anchor.clone(),
                        all_caps,
                        small_caps,
                        double_strikethrough,
                        effects,
                        highlight: highlight.clone(),
                        emphasis_mark: emphasis_mark.clone(),
                        ruby: None,
                        revision: revision.cloned(),
                        rtl,
                        cs: cs_toggle,
                        font_family_cs: font_family_cs.clone(),
                        font_size_cs,
                        bold_cs,
                        italic_cs,
                        lang_bidi: lang_bidi.clone(),
                        lang_east_asia: lang_east_asia.clone(),
                        lang: lang.clone(),
                        lang_script_class: None,
                        lang_east_asia_automatic,
                        lang_bidi_automatic,
                        snap_to_grid,
                        char_spacing,
                        fit_text_val,
                        fit_text_id: fit_text_id.clone(),
                        char_scale,
                        position,
                        kerning,
                        east_asian_vert,
                        east_asian_vert_compress,
                        east_asian_combine,
                        east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                        note_ref: None,
                        note_separator_marker: false,
                        typography_acquisition: typography_acquisition.clone(),
                    };
                    let run_index = runs.len();
                    match runs.last_mut() {
                        Some(DocRun::Text(prev))
                            if merge_here
                                && !preserve_next_comment_boundary
                                && text_runs_mergeable(prev, &this) =>
                        {
                            let base_utf16 = counted.utf16_len(run_index, &prev.text);
                            prev.text.push_str(&this.text);
                            prev.no_break_hyphen_offsets.extend(
                                this.no_break_hyphen_offsets
                                    .iter()
                                    .map(|offset| base_utf16 + offset),
                            );
                            // The protected pair is now internal to this text
                            // token; do not extend it to the token's later end.
                            prev.no_break_after = false;
                        }
                        _ => runs.push(DocRun::Text(Box::new(this))),
                    }
                }
                preserve_next_comment_boundary = false;
            }
            "separator" | "continuationSeparator"
                if is_w_ns(child.tag_name().namespace())
                    && PARSING_SEPARATOR_STORY.with(std::cell::Cell::get) =>
            {
                // §17.11.23 / §17.11.1: the separator marker of a separator
                // story, kept in place as an empty marker run with its run
                // properties (only separator stories read it).
                let kind = if child.tag_name().name() == "separator" {
                    "separator"
                } else {
                    "continuationSeparator"
                };
                let omitted = revision.is_some_and(|revision| {
                    matches!(revision.kind.as_str(), "deletion" | "moveFrom")
                });
                PARSED_SEPARATOR_MARKERS.with(|markers| markers.borrow_mut().push((kind, omitted)));
                let this = TextRun {
                    text: String::new(),
                    character_style_id: None,
                    no_break_before: false,
                    no_break_after: false,
                    no_break_hyphen_offsets: Vec::new(),
                    optional_hyphen: false,
                    space_advance_pt: None,
                    list_label: None,
                    field_value: false,
                    bold,
                    italic,
                    underline,
                    underline_style: underline_style.clone(),
                    underline_color: underline_color.clone(),
                    strikethrough,
                    font_size,
                    color: color.clone(),
                    font_family: font_family.clone(),
                    font_family_high_ansi: font_family_high_ansi.clone(),
                    font_slots: font_slots.clone(),
                    font_family_east_asia: font_family_east_asia.clone(),
                    font_hint: font_hint.clone(),
                    is_link,
                    background: crate::styles::run_displayed_background(&fmt),
                    color_auto,
                    border: border.clone(),
                    vert_align: vert_align.clone(),
                    hyperlink: hyperlink.clone(),
                    hyperlink_anchor: hyperlink_anchor.clone(),
                    all_caps,
                    small_caps,
                    double_strikethrough,
                    effects,
                    highlight: highlight.clone(),
                    emphasis_mark: emphasis_mark.clone(),
                    ruby: None,
                    ruby_base_continuation: false,
                    symbol_character: false,
                    revision: revision.cloned(),
                    rtl,
                    cs: cs_toggle,
                    font_family_cs: font_family_cs.clone(),
                    font_size_cs,
                    bold_cs,
                    italic_cs,
                    lang_bidi: lang_bidi.clone(),
                    lang_east_asia: lang_east_asia.clone(),
                    lang: lang.clone(),
                    lang_script_class: None,
                    lang_east_asia_automatic,
                    lang_bidi_automatic,
                    snap_to_grid,
                    char_spacing,
                    fit_text_val,
                    fit_text_id: fit_text_id.clone(),
                    char_scale,
                    position,
                    kerning,
                    east_asian_vert,
                    east_asian_vert_compress,
                    east_asian_combine,
                    east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                    note_ref: None,
                    note_separator_marker: true,
                    typography_acquisition: typography_acquisition.clone(),
                };
                runs.push(DocRun::Text(Box::new(this)));
                preserve_next_comment_boundary = false;
            }
            "commentReference" if is_w_ns(child.tag_name().namespace()) => {
                // §17.13.4.5 is an EG_RunInnerContent child. Process it in XML
                // order so before-text, after-text, and between-text anchors do
                // not collapse to the run's leading boundary.
                push_comment_mark(comment_marks, "reference", attr_w(child, "id"), runs);
                preserve_next_comment_boundary = true;
            }
            "sym" => {
                // ECMA-376 §17.3.3.30 <w:sym w:font=".." w:char="F0A7"/> — an
                // explicit symbol character. `w:char` is the glyph's code point in
                // the named font's own (private) encoding, written as hex and
                // commonly PUA-shifted (U+F020–U+F0FF). We emit it as a one-glyph
                // text run whose font_family is the sym's `w:font` (overriding the
                // run's ascii axis for this glyph only), so the renderer's
                // Symbol/Wingdings → Unicode normalization (the same path the body
                // text and list markers use) maps it to the intended glyph. The
                // resolved sym font goes through the same theme font-ref resolution
                // as the rFonts axes. <w:sym> may sit between other text in the run,
                // so we emit it inline to preserve order.
                let sym_char = attr_w(child, "char")
                    .and_then(|v| u32::from_str_radix(v.trim(), 16).ok())
                    .and_then(char::from_u32);
                if let Some(c) = sym_char {
                    let sym_font = theme
                        .resolve_font_ref(attr_w(child, "font"))
                        .or_else(|| font_family.clone());
                    runs.push(DocRun::Text(Box::new(TextRun {
                        text: c.to_string(),
                        character_style_id: None,
                        no_break_before: false,
                        no_break_after: false,
                        no_break_hyphen_offsets: Vec::new(),
                        optional_hyphen: false,
                        ruby_base_continuation: false,
                        symbol_character: true,
                        space_advance_pt: None,
                        list_label: None,
                        field_value: false,
                        bold,
                        italic,
                        underline,
                        underline_style: underline_style.clone(),
                        underline_color: underline_color.clone(),
                        strikethrough,
                        font_size,
                        color: color.clone(),
                        font_family: sym_font.clone(),
                        font_family_high_ansi: sym_font.clone(),
                        font_slots: None,
                        // Keep the eastAsia axis pointed at the sym font too, so a
                        // glyph that happens to classify as CJK still resolves
                        // against the symbol font rather than the run's eastAsia
                        // face. PUA sym chars route to the Latin slot, so the ascii
                        // axis (`font_family`) is what actually drives rendering.
                        font_family_east_asia: sym_font,
                        font_hint: font_hint.clone(),
                        is_link,
                        background: crate::styles::run_displayed_background(&fmt),
                        color_auto,
                        border: border.clone(),
                        vert_align: vert_align.clone(),
                        hyperlink: hyperlink.clone(),
                        hyperlink_anchor: hyperlink_anchor.clone(),
                        all_caps,
                        small_caps,
                        double_strikethrough,
                        effects,
                        highlight: highlight.clone(),
                        emphasis_mark: emphasis_mark.clone(),
                        ruby: None,
                        revision: revision.cloned(),
                        rtl,
                        cs: cs_toggle,
                        font_family_cs: font_family_cs.clone(),
                        font_size_cs,
                        bold_cs,
                        italic_cs,
                        lang_bidi: lang_bidi.clone(),
                        lang_east_asia: lang_east_asia.clone(),
                        lang: lang.clone(),
                        lang_script_class: None,
                        lang_east_asia_automatic,
                        lang_bidi_automatic,
                        snap_to_grid,
                        char_spacing,
                        fit_text_val,
                        fit_text_id: fit_text_id.clone(),
                        char_scale,
                        position,
                        kerning,
                        east_asian_vert,
                        east_asian_vert_compress,
                        east_asian_combine,
                        east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                        note_ref: None,
                        note_separator_marker: false,
                        typography_acquisition: typography_acquisition.clone(),
                    })));
                }
            }
            "tab" => {
                // w:tab emits a horizontal tab character; layout handles tab stop alignment.
                runs.push(DocRun::Text(Box::new(TextRun {
                    text: "\t".to_string(),
                    character_style_id: None,
                    no_break_before: false,
                    no_break_after: false,
                    no_break_hyphen_offsets: Vec::new(),
                    optional_hyphen: false,
                    ruby_base_continuation: false,
                    symbol_character: false,
                    space_advance_pt: None,
                    list_label: None,
                    field_value: false,
                    bold,
                    italic,
                    underline,
                    underline_style: underline_style.clone(),
                    underline_color: underline_color.clone(),
                    strikethrough,
                    font_size,
                    color: color.clone(),
                    font_family: font_family.clone(),
                    font_family_high_ansi: font_family_high_ansi.clone(),
                    font_slots: font_slots.clone(),
                    font_family_east_asia: font_family_east_asia.clone(),
                    font_hint: font_hint.clone(),
                    is_link,
                    background: crate::styles::run_displayed_background(&fmt),
                    color_auto,
                    border: border.clone(),
                    vert_align: vert_align.clone(),
                    hyperlink: hyperlink.clone(),
                    hyperlink_anchor: hyperlink_anchor.clone(),
                    all_caps,
                    small_caps,
                    double_strikethrough,
                    effects,
                    highlight: highlight.clone(),
                    emphasis_mark: emphasis_mark.clone(),
                    ruby: None,
                    revision: revision.cloned(),
                    rtl,
                    cs: cs_toggle,
                    font_family_cs: font_family_cs.clone(),
                    font_size_cs,
                    bold_cs,
                    italic_cs,
                    lang_bidi: lang_bidi.clone(),
                    lang_east_asia: lang_east_asia.clone(),
                    lang: lang.clone(),
                    lang_script_class: None,
                    lang_east_asia_automatic,
                    lang_bidi_automatic,
                    snap_to_grid,
                    char_spacing,
                    fit_text_val,
                    fit_text_id: fit_text_id.clone(),
                    char_scale,
                    position,
                    kerning,
                    east_asian_vert,
                    east_asian_vert_compress,
                    east_asian_combine,
                    east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                    note_ref: None,
                    note_separator_marker: false,
                    typography_acquisition: typography_acquisition.clone(),
                })));
            }
            "br" => {
                let break_type = attr_w(child, "type")
                    .as_deref()
                    .map(|v| match v {
                        "page" => BreakType::Page,
                        "column" => BreakType::Column,
                        _ => BreakType::Line,
                    })
                    .unwrap_or(BreakType::Line);
                // §17.3.3.1 `w:clear` (ST_BrClear, §17.18.3) only chooses where a
                // text-wrapping break restarts; page and column breaks ignore it.
                // `none`, an unknown value and an absent attribute are the
                // ordinary break.
                let clear = match break_type {
                    BreakType::Line => match attr_w(child, "clear").as_deref() {
                        Some("left") => Some(BreakClear::Left),
                        Some("right") => Some(BreakClear::Right),
                        Some("all") => Some(BreakClear::All),
                        _ => None,
                    },
                    _ => None,
                };
                let font_facts = match break_type {
                    BreakType::Line => Some(line_break_font_facts(&fmt, font_size, theme)),
                    _ => None,
                };
                runs.push(DocRun::Break {
                    break_type,
                    clear,
                    font_facts,
                });
            }
            "cr" => {
                // ECMA-376 §17.3.3.4 <w:cr> — a carriage return. The spec defines
                // its behaviour as "identical to a break character with null type
                // and clear attributes", i.e. a text-wrapping line break: end the
                // current line and continue on the next available one. So it emits
                // exactly the same model as <w:br/> (BreakType::Line). Previously
                // it fell into the `_ => {}` arm and silently vanished.
                runs.push(DocRun::Break {
                    break_type: BreakType::Line,
                    clear: None,
                    font_facts: Some(line_break_font_facts(&fmt, font_size, theme)),
                });
            }
            "noBreakHyphen" | "softHyphen" => {
                // ECMA-376 §17.3.3.18 <w:noBreakHyphen> — a non-breaking hyphen.
                // The spec: "display using the same glyph as the hyphen-minus
                // character (U+002D) … without that hyphen being a line breaking
                // position". We inject a real U+002D so it renders with the run's
                // own font (avoiding the tofu risk of U+2011 in fonts lacking that
                // glyph).
                //
                // Non-breaking is guaranteed WITHIN a single text token: the docx
                // line layout (`splitTextForLayout`) only opens break opportunities
                // at U+0020 spaces, never at hyphens, so a '-' embedded inside one
                // run's `text` is never itself a wrap point. But the spec's own
                // §17.3.3.18 example authors `<w:noBreakHyphen/>` as a SEPARATE
                // `<w:r>` from its neighbours ("999" | noBreakHyphen+"99" |
                // noBreakHyphen+"9999\", where"), and the TS line layout treats
                // every `DocRun` as its own breakable segment — so without
                // merging, the RUN BOUNDARY itself becomes an (incorrect) wrap
                // point, e.g. "999" / "-99" splitting across lines. Guard against
                // that by absorbing the hyphen into the immediately preceding run
                // when the two are visually identical but for text content (see
                // `text_runs_mergeable`) — this closes the exact case the spec
                // example exercises, where the hyphen and its predecessor differ
                // only by which `<w:r>` they were authored in. A same-`<w:r>`
                // `<w:t>` immediately following this element merges the same way
                // (see the "t" | "delText" arm above), so the whole spec example
                // collapses to one run and the boundary vanishes entirely.
                let optional = child.tag_name().name() == "softHyphen";
                let this = TextRun {
                    character_style_id: None,
                    text: if optional {
                        String::new()
                    } else {
                        "-".to_string()
                    },
                    optional_hyphen: optional,
                    ruby_base_continuation: false,
                    symbol_character: false,
                    space_advance_pt: None,
                    list_label: None,
                    field_value: false,
                    // If the hyphen cannot merge with the previous text run,
                    // this provenance closes the otherwise breakable run
                    // boundary for every formatting/revision/comment reason.
                    no_break_before: !optional,
                    no_break_after: !optional,
                    no_break_hyphen_offsets: if optional { Vec::new() } else { vec![1] },
                    bold,
                    italic,
                    underline,
                    underline_style: underline_style.clone(),
                    underline_color: underline_color.clone(),
                    strikethrough,
                    font_size,
                    color: color.clone(),
                    font_family: font_family.clone(),
                    font_family_high_ansi: font_family_high_ansi.clone(),
                    font_slots: font_slots.clone(),
                    font_family_east_asia: font_family_east_asia.clone(),
                    font_hint: font_hint.clone(),
                    is_link,
                    background: crate::styles::run_displayed_background(&fmt),
                    color_auto,
                    border: border.clone(),
                    vert_align: vert_align.clone(),
                    hyperlink: hyperlink.clone(),
                    hyperlink_anchor: hyperlink_anchor.clone(),
                    all_caps,
                    small_caps,
                    double_strikethrough,
                    effects,
                    highlight: highlight.clone(),
                    emphasis_mark: emphasis_mark.clone(),
                    ruby: None,
                    revision: revision.cloned(),
                    rtl,
                    cs: cs_toggle,
                    font_family_cs: font_family_cs.clone(),
                    font_size_cs,
                    bold_cs,
                    italic_cs,
                    lang_bidi: lang_bidi.clone(),
                    lang_east_asia: lang_east_asia.clone(),
                    lang: lang.clone(),
                    lang_script_class: None,
                    lang_east_asia_automatic,
                    lang_bidi_automatic,
                    snap_to_grid,
                    char_spacing,
                    fit_text_val,
                    fit_text_id: fit_text_id.clone(),
                    char_scale,
                    position,
                    kerning,
                    east_asian_vert,
                    east_asian_vert_compress,
                    east_asian_combine,
                    east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                    note_ref: None,
                    note_separator_marker: false,
                    typography_acquisition: typography_acquisition.clone(),
                };
                if optional {
                    // §17.3.3.29: the authored opportunity survives with its
                    // own formatting, although its unselected glyph has zero
                    // width. It can be chosen without automatic dictionary
                    // hyphenation. Never coalesce away this conditional owner.
                    runs.push(DocRun::Text(Box::new(this)));
                    merge_into_prev_text = false;
                    preserve_next_comment_boundary = false;
                    continue;
                }
                let run_index = runs.len();
                match runs.last_mut() {
                    Some(DocRun::Text(prev))
                        if !preserve_next_comment_boundary && text_runs_mergeable(prev, &this) =>
                    {
                        let base_utf16 = counted.utf16_len(run_index, &prev.text);
                        prev.text.push_str(&this.text);
                        prev.no_break_hyphen_offsets.extend(
                            this.no_break_hyphen_offsets
                                .iter()
                                .map(|offset| base_utf16 + offset),
                        );
                        prev.no_break_after = true;
                    }
                    _ => runs.push(DocRun::Text(Box::new(this))),
                }
                preserve_next_comment_boundary = false;
                // A same-`<w:r>` `<w:t>` immediately following this element
                // (the exact shape of the spec example's 2nd/3rd runs) should
                // merge into the run we just pushed/extended above.
                merge_into_prev_text = true;
            }
            "ptab" => {
                // ECMA-376 §17.3.3.23 <w:ptab> — an absolute-position tab. It reads
                // three REQUIRED attributes (CT_PTab): alignment (§17.18.71),
                // relativeTo (§17.18.73) and leader (§17.18.72). Unlike <w:tab> we
                // keep it as a dedicated PTab run so the layout can jump to the
                // resolved position rather than treating it as a plain "\t" (which
                // would advance to the next ordinary tab stop — wrong for e.g. a
                // default footer's centered/right-aligned PAGE field). Defaults
                // mirror the schema's spirit for a malformed/absent attribute:
                // left / margin / none.
                let alignment = attr_w(child, "alignment").unwrap_or_else(|| "left".to_string());
                let relative_to =
                    attr_w(child, "relativeTo").unwrap_or_else(|| "margin".to_string());
                let leader = attr_w(child, "leader").unwrap_or_else(|| "none".to_string());
                runs.push(DocRun::PTab {
                    alignment,
                    relative_to,
                    leader,
                    font_size,
                });
            }
            "lastRenderedPageBreak" => {
                // ECMA-376 §17.3.1.20: Word stores a hint at the location
                // where the previous render placed a page break. We mark
                // it as a separate `RenderedPage` break type so the
                // paragraph splitter can decide whether to honor it
                // (currently: only inside ruby-bearing paragraphs).
                runs.push(DocRun::Break {
                    break_type: BreakType::RenderedPage,
                    clear: None,
                    font_facts: None,
                });
            }
            "ruby" => {
                // ECMA-376 §17.3.3.25 w:ruby — phonetic guide (furigana).
                // The rubyBase carries the base glyph(s); the rt carries the
                // small annotation rendered above. We emit each rubyBase run
                // as a TextRun, attaching the rt text as a `ruby` annotation
                // so the renderer can draw it above the base.
                let rt_text: String = child_w(child, "rt")
                    .map(|rt| {
                        rt.descendants()
                            .filter(|n| n.is_element() && n.tag_name().name() == "t")
                            .filter_map(|n| n.text())
                            .collect::<String>()
                    })
                    .unwrap_or_default();
                let rt_size_pt: f64 = child_w(child, "rubyPr")
                    .and_then(|rp| child_w(rp, "hps"))
                    .and_then(|hps| attr_w(hps, "val"))
                    .and_then(|value| half_pt_to_pt(&value))
                    .unwrap_or_else(|| fmt.font_size.unwrap_or(DEFAULT_FONT_SIZE) / 2.0);
                let hps_raise_pt = child_w(child, "rubyPr")
                    .and_then(|rp| child_w(rp, "hpsRaise"))
                    .and_then(|hps_raise| attr_w(hps_raise, "val"))
                    .and_then(|value| half_pt_to_pt(&value));
                let ruby_typography = ruby_typography_wire(child, &fmt, style_map, theme);
                let ruby = if !rt_text.is_empty() {
                    Some(RubyAnnotation {
                        text: rt_text,
                        font_size_pt: rt_size_pt,
                        hps_raise_pt,
                        typography: Some(ruby_typography),
                    })
                } else {
                    None
                };
                if let Some(rb) = child_w(child, "rubyBase") {
                    let before = runs.len();
                    for inner in rb
                        .children()
                        .filter(|n| n.is_element() && n.tag_name().name() == "r")
                    {
                        parse_run_inner(
                            inner,
                            &fmt,
                            style_map,
                            num_map,
                            media_map,
                            chart_map,
                            rel_map,
                            theme,
                            runs,
                            comment_marks,
                            link_href.clone(),
                            link_anchor.clone(),
                            false,
                            revision,
                            in_toc,
                            depth,
                            diagnostics,
                            true,
                            None,
                        );
                    }
                    // §17.3.3.25: the annotation rides on the FIRST text run
                    // produced from rubyBase; the later base runs are marked
                    // as its continuation so layout forms one ruby cell.
                    if let Some(rb_anno) = ruby {
                        let mut first = true;
                        for r in &mut runs[before..] {
                            if let DocRun::Text(t) = r {
                                if first {
                                    t.ruby = Some(rb_anno.clone());
                                    if let Some(typography) = &mut t.typography_acquisition {
                                        typography.ruby = rb_anno.typography.clone();
                                    }
                                    first = false;
                                } else {
                                    // Every later base run joins the same ruby cell.
                                    t.ruby_base_continuation = true;
                                }
                            }
                        }
                    }
                }
            }
            "drawing" => {
                let drawing_runs = parse_inline_drawing(
                    style_map,
                    num_map,
                    child,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    depth,
                    diagnostics,
                    &attach_drawing_run_facts,
                );
                runs.extend(drawing_runs);
            }
            "footnoteReference" | "endnoteReference" | "footnoteRef" | "endnoteRef" => {
                // ECMA-376 §17.11.14 footnoteReference / §17.11.7
                // endnoteReference are the in-body marks (with `w:id`);
                // §17.11.13 footnoteRef / §17.11.6 endnoteRef are the empty
                // auto-number placeholders at the start of the note's own
                // content. Numbering and formatting are independent: the mark
                // keeps its run's effective properties, including §17.3.2.42
                // w:vertAlign from direct §17.3.2.28 rPr or a (typically
                // reference) character style; the element itself confers no
                // superscript. The DISPLAYED number is
                // the note's sequential position (resolved by the renderer from
                // the footnotes/endnotes ordering), not the raw `@w:id` — we keep
                // the id in `text` only as a fallback. The `*Ref` placeholder
                // carries no id of its own, so it is tagged with an empty id and
                // the renderer substitutes the enclosing note's number.
                let tag = child.tag_name().name();
                let kind = if tag.starts_with("footnote") {
                    "footnote"
                } else {
                    "endnote"
                };
                let id_str = attr_w(child, "id").unwrap_or_default();
                runs.push(DocRun::Text(Box::new(TextRun {
                    text: id_str.clone(),
                    character_style_id: None,
                    no_break_before: false,
                    no_break_after: false,
                    no_break_hyphen_offsets: Vec::new(),
                    optional_hyphen: false,
                    ruby_base_continuation: false,
                    symbol_character: false,
                    space_advance_pt: None,
                    list_label: None,
                    field_value: false,
                    bold,
                    italic,
                    underline,
                    underline_style: underline_style.clone(),
                    underline_color: underline_color.clone(),
                    strikethrough,
                    font_size,
                    color: color.clone(),
                    font_family: font_family.clone(),
                    font_family_high_ansi: font_family_high_ansi.clone(),
                    font_slots: font_slots.clone(),
                    font_family_east_asia: font_family_east_asia.clone(),
                    font_hint: font_hint.clone(),
                    is_link,
                    background: crate::styles::run_displayed_background(&fmt),
                    color_auto,
                    border: border.clone(),
                    // Effective §17.3.2.42 value only; absence stays absent.
                    // Consistent Office observation (Word 16.113.3, footnote
                    // controls only): an unstyled footnoteReference run without
                    // w:vertAlign prints full-size on the baseline.
                    vert_align: vert_align.clone(),
                    hyperlink: hyperlink.clone(),
                    hyperlink_anchor: hyperlink_anchor.clone(),
                    all_caps,
                    small_caps,
                    double_strikethrough,
                    effects,
                    highlight: highlight.clone(),
                    emphasis_mark: emphasis_mark.clone(),
                    ruby: None,
                    revision: revision.cloned(),
                    rtl,
                    cs: cs_toggle,
                    font_family_cs: font_family_cs.clone(),
                    font_size_cs,
                    bold_cs,
                    italic_cs,
                    lang_bidi: lang_bidi.clone(),
                    lang_east_asia: lang_east_asia.clone(),
                    lang: lang.clone(),
                    lang_script_class: None,
                    lang_east_asia_automatic,
                    lang_bidi_automatic,
                    snap_to_grid,
                    char_spacing,
                    fit_text_val,
                    fit_text_id: fit_text_id.clone(),
                    char_scale,
                    position,
                    kerning,
                    east_asian_vert,
                    east_asian_vert_compress,
                    east_asian_combine,
                    east_asian_combine_brackets: east_asian_combine_brackets.clone(),
                    note_ref: Some(crate::types::NoteRef {
                        kind: kind.to_string(),
                        id: id_str,
                        custom_mark_follows: matches!(
                            tag,
                            "footnoteReference" | "endnoteReference"
                        ) && attr_w(child, "customMarkFollows")
                            .as_deref()
                            .and_then(parse_on_off)
                            == Some(true),
                    }),
                    note_separator_marker: false,
                    typography_acquisition: typography_acquisition.clone(),
                })));
            }
            "AlternateContent" => {
                if let Some(selected) = chartex_choice::select_native_alternate_content(
                    child,
                    &chart_map.renderable_chartex_rids,
                    &docx_understands_drawing_ns,
                    &crate::document_projector::docx_understands_namespace,
                ) {
                    let fallback = child.children().find(|node| {
                        node.is_element()
                            && node.tag_name().namespace()
                                == Some(ooxml_common::bounded_xml::MCE_NS)
                            && node.tag_name().name() == "Fallback"
                    });
                    let use_fallback = selected.tag_name().namespace()
                        == Some(ooxml_common::bounded_xml::MCE_NS)
                        && selected.tag_name().name() == "Choice"
                        && fallback.is_some_and(|fallback| {
                            chartex_choice::native_branch_must_understand(
                                fallback,
                                &crate::document_projector::docx_understands_namespace,
                            )
                        })
                        && chartex_choice::native_verdict(
                            selected,
                            &chart_map.renderable_chartex_rids,
                        ) == Verdict::Unrenderable;
                    // Resource compatibility is intentionally confined to the
                    // single-drawing ChartEx seam (see chartex_choice.rs). Later
                    // Choices never replace the selected Choice; only the authored
                    // drawing/pict fallback is eligible. General MCE stays intact.
                    let branch = if use_fallback {
                        fallback.unwrap_or(selected)
                    } else {
                        selected
                    };
                    for inner in branch.children().filter(|n| n.is_element()) {
                        if inner.tag_name().name() == "drawing"
                            && (!use_fallback || is_w_ns(inner.tag_name().namespace()))
                        {
                            let drawing_runs = parse_inline_drawing(
                                style_map,
                                num_map,
                                inner,
                                media_map,
                                chart_map,
                                rel_map,
                                theme,
                                depth,
                                diagnostics,
                                &attach_drawing_run_facts,
                            );
                            runs.extend(drawing_runs);
                        } else if use_fallback
                            && is_w_ns(inner.tag_name().namespace())
                            && inner.tag_name().name() == "pict"
                        {
                            // Same VML dispatch and host metrics as the pict arm.
                            if let Some(mut group_runs) = vml_group::parse_groups(
                                style_map,
                                num_map,
                                inner,
                                theme,
                                media_map,
                                chart_map,
                                rel_map,
                                depth,
                                diagnostics,
                            ) {
                                attach_drawing_run_facts(&mut group_runs);
                                runs.extend(group_runs);
                            } else if let Some(img) =
                                parse_vml_pict_image(inner, media_map, diagnostics)
                            {
                                let mut pict_runs = vec![DocRun::Image(Box::new(img))];
                                attach_drawing_run_facts(&mut pict_runs);
                                runs.extend(pict_runs);
                            } else if let Some(shp) = parse_vml_pict(
                                style_map, num_map, inner, theme, media_map, chart_map, rel_map,
                                depth,
                            ) {
                                let participates = shp.inline || shp.anchor_acquisition.is_some();
                                let mut pict_runs = vec![DocRun::Shape(Box::new(shp))];
                                if participates {
                                    attach_drawing_run_facts(&mut pict_runs);
                                }
                                runs.extend(pict_runs);
                            }
                        }
                    }
                }
            }
            "pict" => {
                // Legacy VML drawing (ECMA-376 Part 4 §19.1.2): a `<w:pict>`
                // wraps a `<v:shape>`/`<v:rect>`/`<v:roundrect>` carrying one of
                // several payloads. Dispatch by payload:
                //   1. `<v:imagedata r:id>` (§19.1.2.11) — a non-OLE inline VML
                //      picture. Surface it as an inline `ImageRun` through the
                //      ordinary image pipeline.
                //   2. `<v:textbox><w:txbxContent>` or a filled/stroked panel —
                //      surface the shape's fill/stroke/size and its body text as
                //      a `ShapeRun` (the existing text-box path).
                // The imagedata form is tried first so a picture pict is not
                // mistaken for an (empty) text-box panel.
                if let Some(mut group_runs) = vml_group::parse_groups(
                    style_map,
                    num_map,
                    child,
                    theme,
                    media_map,
                    chart_map,
                    rel_map,
                    depth,
                    diagnostics,
                ) {
                    attach_drawing_run_facts(&mut group_runs);
                    runs.extend(group_runs);
                } else if let Some(img) = parse_vml_pict_image(child, media_map, diagnostics) {
                    let mut pict_runs = vec![DocRun::Image(Box::new(img))];
                    attach_drawing_run_facts(&mut pict_runs);
                    runs.extend(pict_runs);
                } else if let Some(shp) = parse_vml_pict(
                    style_map, num_map, child, theme, media_map, chart_map, rel_map, depth,
                ) {
                    let participates = shp.inline || shp.anchor_acquisition.is_some();
                    let mut pict_runs = vec![DocRun::Shape(Box::new(shp))];
                    if participates {
                        attach_drawing_run_facts(&mut pict_runs);
                    }
                    runs.extend(pict_runs);
                }
            }
            "object" => {
                // Embedded OLE object (§17.3.3.19 CT_Object). The schema is
                // `sequence(drawing?, choice(control|objectLink|objectEmbed|
                // movie)?)`: the OPTIONAL first child is a modern `<w:drawing>`
                // carrying the object's DrawingML static representation, and the
                // choice names the actual embedding. Precedence:
                //   1. If a `<w:drawing>` child is present, it IS the on-page
                //      picture — delegate to the DrawingML picture path
                //      (§17.3.3.9). Word emits this in its back-compat output
                //      alongside a legacy VML fallback, so taking the drawing
                //      first also prevents a double-draw.
                //   2. Otherwise fall back to the legacy VML preview Word bakes
                //      into a `<v:shape><v:imagedata r:id>` (usually EMF/WMF,
                //      which core rasterizes), surfaced through the inline-image
                //      pipeline instead of being silently dropped.
                let drawing = child
                    .children()
                    .find(|n| n.is_element() && n.tag_name().name() == "drawing");
                if let Some(drawing) = drawing {
                    let drawing_runs = parse_inline_drawing(
                        style_map,
                        num_map,
                        drawing,
                        media_map,
                        chart_map,
                        rel_map,
                        theme,
                        depth,
                        diagnostics,
                        &attach_drawing_run_facts,
                    );
                    runs.extend(drawing_runs);
                } else if let Some(img) = parse_object_ole_image(child, media_map, diagnostics) {
                    let anchored = img.anchor;
                    let mut object_runs = vec![DocRun::Image(Box::new(img))];
                    // The static preview moves with its run's position like any
                    // inline picture, though it keeps its established leading.
                    for object in object_runs.iter_mut() {
                        set_inline_object_position(object, inline_position);
                    }
                    // Inline OLE previews retain their established allocation:
                    // outer-run leading controls cover ordinary pictures/text
                    // boxes, not an embedded object's static preview.
                    if anchored {
                        attach_drawing_run_facts(&mut object_runs);
                    }
                    runs.extend(object_runs);
                }
            }
            _ => {}
        }
    }
}

/// Layer a run's character style (§17.3.2.29, `style` resolved along its own
/// `basedOn` chain) over the paragraph's run formatting. Every property merges
/// as [`apply_run`] does except the run effects, which §17.7.3 combines
/// with the levels beneath as a toggle.
pub(super) fn apply_character_style(fmt: &mut RunFmt, style: &RunFmt, style_map: &StyleMap) {
    let mut effects = fmt.effects;
    apply_run(fmt, style);
    style_map.apply_character_style_effects(&mut effects, &style.effects);
    fmt.effects = effects;
}

#[cfg(test)]
mod sym_run_tests {
    use super::*;

    const M_NS: &str = math::TRANSITIONAL;

    fn parse_p(inner: &str) -> DocParagraph {
        let xml = format!(
            r#"<w:p xmlns:w="{w}" xmlns:m="{m}">{inner}</w:p>"#,
            w = W_NS,
            m = M_NS
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let mut field = FieldState::default();
        parse_paragraph(
            doc.root_element(),
            &style_map,
            &mut num_map,
            &media,
            &ChartMap::default(),
            &rels,
            &theme,
            None,
            &mut field,
        )
    }

    fn text_runs(p: &DocParagraph) -> Vec<&TextRun> {
        p.runs
            .iter()
            .filter_map(|r| match r {
                DocRun::Text(t) => Some(t.as_ref()),
                _ => None,
            })
            .collect()
    }

    // ECMA-376 §17.3.3.30 — <w:sym w:font="Wingdings" w:char="F0A7"/> emits a
    // one-glyph text run carrying the decoded PUA character (U+F0A7) and the
    // sym's font on the ascii axis, so the renderer's Symbol/Wingdings → Unicode
    // normalization can map it. The hex char is parsed as base-16.
    #[test]
    fn sym_emits_decoded_char_with_sym_font() {
        let p = parse_p(r#"<w:r><w:sym w:font="Wingdings" w:char="F0A7"/></w:r>"#);
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].text, "\u{F0A7}");
        assert_eq!(runs[0].font_family.as_deref(), Some("Wingdings"));
        assert!(runs[0].symbol_character);
        // The same code in w:t is ordinary text.
        let p = parse_p("<w:r><w:t>\u{F0A7}</w:t></w:r>");
        assert!(!text_runs(&p)[0].symbol_character);
    }

    // The sym font overrides the run's rFonts ascii axis for that glyph only:
    // surrounding <w:t> text keeps the run font, the <w:sym> takes its own.
    #[test]
    fn sym_overrides_run_font_and_preserves_order() {
        let p = parse_p(
            r#"<w:r><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr>
                 <w:t xml:space="preserve">a</w:t>
                 <w:sym w:font="Symbol" w:char="F0B7"/>
                 <w:t xml:space="preserve">b</w:t>
               </w:r>"#,
        );
        let runs = text_runs(&p);
        // Order preserved: "a", sym glyph, "b".
        assert_eq!(runs.len(), 3);
        assert_eq!(runs[0].text, "a");
        assert_eq!(runs[0].font_family.as_deref(), Some("Calibri"));
        assert_eq!(runs[1].text, "\u{F0B7}");
        assert_eq!(runs[1].font_family.as_deref(), Some("Symbol"));
        assert_eq!(runs[2].text, "b");
        assert_eq!(runs[2].font_family.as_deref(), Some("Calibri"));
    }

    // A bare (non-PUA) hex char is decoded the same way (§17.3.3.30 places no
    // restriction to the PUA): "00B7" → U+00B7 MIDDLE DOT.
    #[test]
    fn sym_decodes_bare_codepoint() {
        let p = parse_p(r#"<w:r><w:sym w:font="Symbol" w:char="00B7"/></w:r>"#);
        let runs = text_runs(&p);
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].text, "\u{00B7}");
    }

    // A malformed/absent w:char yields no run (no panic) rather than tofu.
    #[test]
    fn sym_with_invalid_char_is_skipped() {
        let p = parse_p(r#"<w:r><w:sym w:font="Wingdings" w:char="ZZZZ"/></w:r>"#);
        assert!(text_runs(&p).is_empty());
        let p2 = parse_p(r#"<w:r><w:sym w:font="Wingdings"/></w:r>"#);
        assert!(text_runs(&p2).is_empty());
    }
}

#[cfg(test)]
mod cs_toggle_tests {
    use super::*;

    fn run_of(body_inner: &str) -> TextRun {
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body_inner}</w:body></w:document>"#
        );
        let doc = XmlDoc::parse(&xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let elems = parse_body_elements(
            body,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        for e in elems {
            if let BodyElement::Paragraph(p) = e {
                for r in p.runs {
                    if let DocRun::Text(t) = r {
                        return *t;
                    }
                }
            }
        }
        panic!("no text run");
    }

    #[test]
    fn cs_element_sets_run_cs_toggle() {
        // §17.3.2.7 <w:cs/> — the complex-script run toggle.
        let run = run_of(r#"<w:p><w:r><w:rPr><w:cs/></w:rPr><w:t>x</w:t></w:r></w:p>"#);
        assert_eq!(run.cs, Some(true));
    }

    #[test]
    fn east_asian_layout_vert_flows_to_text_run_model() {
        // §17.3.2.10 <w:eastAsianLayout w:vert="1" w:vertCompress="1"> — the 縦中横
        // (horizontal-in-vertical) toggles survive from direct rPr onto the
        // serialized TextRun model. Mirrors sample-26's date-digit run.
        let run = run_of(
            r#"<w:p><w:r><w:rPr>
                 <w:w w:val="67"/>
                 <w:eastAsianLayout w:id="121422848" w:vert="1" w:vertCompress="1"/>
               </w:rPr><w:t>２９</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.east_asian_vert, Some(true));
        assert_eq!(run.east_asian_vert_compress, Some(true));
        assert!((run.char_scale.unwrap() - 0.67).abs() < 1e-9); // w:w still parsed
                                                                // combine/combineBrackets absent ⇒ None (parsed but not present here).
        assert_eq!(run.east_asian_combine, None);
        assert_eq!(run.east_asian_combine_brackets, None);
    }

    #[test]
    fn east_asian_layout_combine_and_off_values_parse() {
        // §17.3.2.10 combine + combineBrackets parse (two-lines-in-one; carried
        // for a future implementation). And the ST_OnOff "off"/"0"/"false"
        // vocabulary (§22.9.2.7) reads as Some(false), distinct from an absent
        // attribute (None → inherit).
        let run = run_of(
            r#"<w:p><w:r><w:rPr>
                 <w:eastAsianLayout w:combine="on" w:combineBrackets="curly" w:vert="off"/>
               </w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.east_asian_combine, Some(true));
        assert_eq!(run.east_asian_combine_brackets.as_deref(), Some("curly"));
        assert_eq!(run.east_asian_vert, Some(false)); // explicit off ≠ inherit
        assert_eq!(run.east_asian_vert_compress, None); // absent → inherit
    }

    #[test]
    fn wd4_run_char_metrics_flow_to_text_run_model() {
        // WD4: the four run character metrics (§17.3.2.35 spacing / §17.3.2.43 w
        // / §17.3.2.24 position / §17.3.2.19 kern) survive from direct rPr all the
        // way onto the serialized TextRun model in the documented units (points,
        // and a fraction for scale).
        let run = run_of(
            r#"<w:p><w:r><w:rPr>
                 <w:spacing w:val="200"/>
                 <w:w w:val="67"/>
                 <w:position w:val="-10"/>
                 <w:kern w:val="28"/>
               </w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.char_spacing, Some(10.0)); // 200 twips = 10 pt
        assert!((run.char_scale.unwrap() - 0.67).abs() < 1e-9); // 67%
        assert_eq!(run.position, Some(-5.0)); // -10 half-pt = -5 pt (lowered)
        assert_eq!(run.kerning, Some(14.0)); // 28 half-pt = 14 pt threshold
    }

    #[test]
    fn fit_text_flows_to_text_run_model() {
        // ECMA-376 §17.3.2.14: preserve twips and the signed link id all the way
        // from direct rPr to the camelCase-serialized TextRun model.
        let run = run_of(
            r#"<w:p><w:r><w:rPr>
                 <w:fitText w:val="2400" w:id="-1431456512"/>
               </w:rPr><w:t>氏名</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.fit_text_val, Some(2400.0));
        assert_eq!(run.fit_text_id.as_deref(), Some("-1431456512"));
    }

    /// §17.3.2.40 `<w:u w:val>` → ST_Underline (§17.18.99). All 18 enum values
    /// must parse: `underline` stays true for every non-"none" value; the raw
    /// value is carried through in `underline_style` EXCEPT for the plain single
    /// rule (`single`), which needs no style hint (the renderer draws single from
    /// the bool alone), and `none` (no underline at all).
    #[test]
    fn underline_val_all_st_underline_values_parse() {
        // (val, expect_underline, expect_style)
        let cases: &[(&str, bool, Option<&str>)] = &[
            ("none", false, None),
            ("single", true, None),
            ("words", true, Some("words")),
            ("double", true, Some("double")),
            ("thick", true, Some("thick")),
            ("dotted", true, Some("dotted")),
            ("dottedHeavy", true, Some("dottedHeavy")),
            ("dash", true, Some("dash")),
            ("dashedHeavy", true, Some("dashedHeavy")),
            ("dashLong", true, Some("dashLong")),
            ("dashLongHeavy", true, Some("dashLongHeavy")),
            ("dotDash", true, Some("dotDash")),
            ("dashDotHeavy", true, Some("dashDotHeavy")),
            ("dotDotDash", true, Some("dotDotDash")),
            ("dashDotDotHeavy", true, Some("dashDotDotHeavy")),
            ("wave", true, Some("wave")),
            ("wavyHeavy", true, Some("wavyHeavy")),
            ("wavyDouble", true, Some("wavyDouble")),
        ];
        for (val, exp_u, exp_s) in cases {
            let body =
                format!(r#"<w:p><w:r><w:rPr><w:u w:val="{val}"/></w:rPr><w:t>x</w:t></w:r></w:p>"#);
            let run = run_of(&body);
            assert_eq!(run.underline, *exp_u, "underline bool for val={val}");
            assert_eq!(
                run.underline_style.as_deref(),
                *exp_s,
                "underline_style for val={val}"
            );
        }
    }

    #[test]
    fn underline_val_absent_leaves_style_none() {
        // A run with no <w:u> at all: not underlined, no style.
        let run = run_of(r#"<w:p><w:r><w:t>x</w:t></w:r></w:p>"#);
        assert!(!run.underline);
        assert_eq!(run.underline_style, None);
        assert_eq!(run.underline_color, None);

        // §17.3.2.40: the element may carry color while omitting @val; @val
        // then inherits and must not manufacture a single underline.
        let color_only =
            run_of(r#"<w:p><w:r><w:rPr><w:u w:color="FF0000"/></w:rPr><w:t>x</w:t></w:r></w:p>"#);
        assert!(!color_only.underline);
        assert_eq!(color_only.underline_style, None);
        assert_eq!(color_only.underline_color, None);
    }

    #[test]
    fn underline_color_hex_and_auto_parse() {
        // §17.3.2.40 w:u@color — underline-only colour (hex 6 or literal "auto").
        // Lowercased on parse like the sibling w:color@val field, so the
        // renderer's `underlineColor !== 'auto'` sentinel check is reliable
        // regardless of the source document's attribute casing.
        let hex = run_of(
            r#"<w:p><w:r><w:rPr><w:u w:val="single" w:color="FF0000"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(hex.underline_color.as_deref(), Some("ff0000"));
        let auto = run_of(
            r#"<w:p><w:r><w:rPr><w:u w:val="wave" w:color="auto"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(auto.underline_color.as_deref(), Some("auto"));
        assert_eq!(auto.underline_style.as_deref(), Some("wave"));
    }

    #[test]
    fn underline_none_drops_inherited_style_and_color() {
        // A run that turns underline OFF must not surface any style/colour, even
        // if a style chain set one earlier (drawn-off underline carries nothing).
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="Wavy">
                <w:rPr><w:u w:val="wave" w:color="00FF00"/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="Wavy"/><w:u w:val="none"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert!(!run.underline, "explicit none turns underline off");
        assert_eq!(run.underline_style, None);
        assert_eq!(run.underline_color, None);
    }

    #[test]
    fn character_style_underline_style_propagates_to_referencing_run() {
        // §17.3.2.40 through the style chain (styles::apply_run): a character
        // style's dotted underline + colour reaches a run that references it.
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="Dotted">
                <w:rPr><w:u w:val="dotted" w:color="0000FF"/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="Dotted"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert!(run.underline);
        assert_eq!(run.underline_style.as_deref(), Some("dotted"));
        assert_eq!(run.underline_color.as_deref(), Some("0000ff"));
    }

    #[test]
    fn direct_underline_style_overrides_style_chain() {
        // A direct run rPr underline wins over the referenced character style's.
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="Dotted">
                <w:rPr><w:u w:val="dotted"/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="Dotted"/><w:u w:val="wave"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.underline_style.as_deref(), Some("wave"));
    }

    #[test]
    fn rfonts_cs_attribute_does_not_set_the_toggle() {
        // rFonts@cs is only a font SLOT (§17.3.2.26) — it must not force cs.
        let run =
            run_of(r#"<w:p><w:r><w:rPr><w:rFonts w:cs="Arial"/></w:rPr><w:t>x</w:t></w:r></w:p>"#);
        assert_eq!(run.cs, None);
        assert_eq!(run.font_family_cs.as_deref(), Some("Arial"));
    }

    #[test]
    fn run_snap_to_grid_false_surfaces() {
        let run =
            run_of(r#"<w:p><w:r><w:rPr><w:snapToGrid w:val="0"/></w:rPr><w:t>x</w:t></w:r></w:p>"#);
        assert_eq!(run.snap_to_grid, Some(false));
    }

    #[test]
    fn run_snap_to_grid_inherits_from_character_style() {
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="NoCharGrid">
                <w:rPr><w:snapToGrid w:val="0"/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="NoCharGrid"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.snap_to_grid, Some(false));
    }

    // run_of (above) covers only the DIRECT-rPr path (apply_run). The two
    // tests below exercise the STYLE-CHAIN path (styles::apply_run): a <w:cs/>
    // authored in a paragraph/character style rPr (§17.3.2.7) must survive the
    // chain merge. Before the apply_run cs_toggle arm was added it was dropped,
    // even though apply_run had it (the two were out of parity).
    fn run_of_with_styles(styles_xml: &str, body_inner: &str) -> TextRun {
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body_inner}</w:body></w:document>"#
        );
        let doc = XmlDoc::parse(&xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let style_map = StyleMap::parse(styles_xml);
        let mut num_map = NumberingMap::default();
        let elems = parse_body_elements(
            body,
            &style_map,
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        for e in elems {
            if let BodyElement::Paragraph(p) = e {
                for r in p.runs {
                    if let DocRun::Text(t) = r {
                        return *t;
                    }
                }
            }
        }
        panic!("no text run");
    }

    #[test]
    fn character_style_cs_element_propagates_to_referencing_run() {
        // §17.3.2.7: a <w:cs/> in a CHARACTER style rPr is applied to runs that
        // reference it via rStyle through the style chain (styles::apply_run).
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="CsChar">
                <w:rPr><w:cs/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:r><w:rPr><w:rStyle w:val="CsChar"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.cs, Some(true));
    }

    #[test]
    fn paragraph_style_cs_element_propagates_to_run() {
        // §17.3.2.7: a <w:cs/> in a PARAGRAPH style rPr feeds the run base
        // formatting via the style chain (styles::apply_run) and must reach a
        // styleless run in that paragraph.
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="paragraph" w:styleId="CsPara">
                <w:rPr><w:cs/></w:rPr>
            </w:style>
        </w:styles>"#;
        let run = run_of_with_styles(
            styles,
            r#"<w:p><w:pPr><w:pStyle w:val="CsPara"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(run.cs, Some(true));
    }

    // §17.3.2.13 / §17.3.2.18 / §17.3.2.23 / §17.3.2.31 are §17.7.3 toggle
    // properties: nearest value along one level's basedOn chain, XOR across the
    // table, paragraph and character levels, and direct formatting set
    // outright. With the document defaults on, Word ([MS-OI29500] §2.1.230)
    // counts the levels that are off.
    #[test]
    fn run_effects_follow_toggle_property_combination() {
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:docDefaults><w:rPrDefault><w:rPr><w:imprint/></w:rPr></w:rPrDefault></w:docDefaults>
            <w:style w:type="paragraph" w:styleId="Base">
                <w:rPr><w:outline/><w:shadow/><w:emboss/></w:rPr>
            </w:style>
            <w:style w:type="paragraph" w:styleId="Effects">
                <w:basedOn w:val="Base"/>
                <w:rPr><w:emboss w:val="0"/></w:rPr>
            </w:style>
            <w:style w:type="character" w:styleId="Toggle">
                <w:rPr><w:outline/><w:imprint/></w:rPr>
            </w:style>
            <w:style w:type="character" w:styleId="ImprintOff">
                <w:rPr><w:imprint w:val="0"/></w:rPr>
            </w:style>
        </w:styles>"#;
        let effects = |body: &str| run_of_with_styles(styles, body).effects.unwrap_or_default();
        let para =
            |run: &str| format!(r#"<w:p><w:pPr><w:pStyle w:val="Effects"/></w:pPr>{run}</w:p>"#);
        let plain = effects(&para(r#"<w:r><w:t>x</w:t></w:r>"#));
        assert_eq!(
            (plain.outline, plain.shadow, plain.emboss, plain.imprint),
            (true, true, false, true),
            "the nearest basedOn value wins within the paragraph level"
        );
        let styled = effects(&para(
            r#"<w:r><w:rPr><w:rStyle w:val="Toggle"/></w:rPr><w:t>x</w:t></w:r>"#,
        ));
        assert!(
            !styled.outline,
            "a character style toggles the paragraph style's outline off"
        );
        assert!(styled.shadow);
        assert!(
            styled.imprint,
            "a level set on leaves a default-on toggle on"
        );
        let off = effects(&para(
            r#"<w:r><w:rPr><w:rStyle w:val="ImprintOff"/></w:rPr><w:t>x</w:t></w:r>"#,
        ));
        assert!(
            !off.imprint,
            "one level set off toggles a default-on toggle off"
        );
        let direct = effects(&para(
            r#"<w:r><w:rPr><w:rStyle w:val="Toggle"/><w:outline/><w:imprint w:val="0"/></w:rPr><w:t>x</w:t></w:r>"#,
        ));
        assert!(direct.outline, "direct formatting sets the value outright");
        assert!(
            !direct.imprint,
            "direct formatting overrides even the document defaults"
        );
    }

    #[test]
    fn run_effects_toggle_across_table_and_paragraph_levels() {
        let sm = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="table" w:styleId="Grid"><w:rPr><w:shadow/><w:outline/></w:rPr></w:style>
            <w:style w:type="paragraph" w:styleId="Shadowed"><w:rPr><w:shadow/></w:rPr></w:style>
        </w:styles>"#,
        );
        let (_, run) = sm.resolve_para(Some("Shadowed"), Some("Grid"));
        assert_eq!(run.effects.shadow, Some(false), "table XOR paragraph");
        assert_eq!(run.effects.outline, Some(true));
        let (_, run) = sm.resolve_para(Some("Shadowed"), None);
        assert_eq!(run.effects.shadow, Some(true));
    }
}
