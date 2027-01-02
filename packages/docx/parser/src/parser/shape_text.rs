//! Text boxes: body properties and the block content of `wps:txbx` and
//! `v:textbox`.
use super::*;

/// The value of an XML Schema `token` attribute (XML Schema Part 2 §3.3.2):
/// leading and trailing whitespace removed, inner runs collapsed to one space.
fn xml_schema_token(value: &str) -> String {
    value.split_ascii_whitespace().collect::<Vec<_>>().join(" ")
}

/// The `<wps:txbx>`/`<wps:bodyPr>` body parsed off a shape. The complete
/// `content` stream is parser-only; `legacy_blocks` remains the stable public
/// paragraph projection until that API can be retired independently.
#[derive(Debug)]
pub(super) struct ShapeTextBody {
    pub(super) legacy_blocks: Vec<ShapeText>,
    pub(super) content: Vec<TextBoxBlockWire>,
    pub(super) anchor: Option<String>,
    pub(super) autofit: Option<String>,
    pub(super) vert: Option<String>,
    pub(super) wrap: Option<String>,
    pub(super) horz_overflow: Option<String>,
    pub(super) vert_overflow: Option<String>,
    pub(super) inset_l: f64,
    pub(super) inset_t: f64,
    pub(super) inset_r: f64,
    pub(super) inset_b: f64,
}

fn text_box_qname(node: roxmltree::Node) -> String {
    if is_w_ns(node.tag_name().namespace()) {
        format!("w:{}", node.tag_name().name())
    } else if let Some(namespace) = node.tag_name().namespace() {
        format!("{{{namespace}}}{}", node.tag_name().name())
    } else {
        node.tag_name().name().to_string()
    }
}

/// Flatten block SDTs while retaining an authored element-index path for every
/// effective child. Other schema-permitted wrappers remain explicit unsupported
/// markers until their visible-content semantics are implemented.
fn text_box_block_nodes<'a, 'input>(
    node: roxmltree::Node<'a, 'input>,
) -> Vec<(roxmltree::Node<'a, 'input>, Vec<usize>)> {
    fn collect<'a, 'input>(
        node: roxmltree::Node<'a, 'input>,
        parent_path: &[usize],
        out: &mut Vec<(roxmltree::Node<'a, 'input>, Vec<usize>)>,
    ) {
        for (index, child) in node.children().filter(|node| node.is_element()).enumerate() {
            let mut path = parent_path.to_vec();
            path.push(index);
            if is_w_ns(child.tag_name().namespace()) && child.tag_name().name() == "sdt" {
                if let Some(content) = child_w(child, "sdtContent") {
                    collect(content, &path, out);
                } else {
                    out.push((child, path));
                }
            } else {
                out.push((child, path));
            }
        }
    }

    let mut out = Vec::new();
    collect(node, &[], &mut out);
    out
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_text_box_content(
    content: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    depth: DepthGuard,
) -> (Vec<TextBoxBlockWire>, Vec<ShapeText>) {
    let nodes = text_box_block_nodes(content);
    let sequence_nodes: Vec<_> = nodes.iter().map(|(node, _)| (*node, false)).collect();
    let table_sequences = logical_table_sequence_contexts(
        &sequence_nodes,
        style_map,
        TablePositioningContext::IgnoredStory,
    );
    let mut field = FieldState::default();
    let mut wire = Vec::with_capacity(nodes.len());
    let mut legacy = Vec::new();
    // Acquisition of newly supported blocks must not change the still-active
    // public textBlocks paint route or numbering after the shape. Parse the
    // complete stream against an isolated story snapshot, while the live map
    // advances only through the same direct paragraphs the pre-B2 projection
    // visited. The complete wire still has one coherent internal sequence.
    let mut content_num_map = num_map.clone();

    for (node, source_path) in nodes {
        match (node.tag_name().namespace(), node.tag_name().name()) {
            (namespace, "p") if is_w_ns(namespace) => {
                // Preserve the stable ShapeRun.textBlocks view exactly as the
                // pre-B2 parser emitted it, including numbering across direct
                // paragraphs while newly acquired tables remain invisible.
                let paragraph = parse_paragraph_cond_at_depth(
                    node,
                    style_map,
                    &mut content_num_map,
                    media_map,
                    chart_map,
                    rel_map,
                    theme,
                    None,
                    None,
                    &mut field,
                    depth,
                );
                if let Some(block) =
                    extract_simple_paragraph_text(style_map, num_map, node, theme, media_map)
                {
                    legacy.push(block);
                }
                wire.push(TextBoxBlockWire::Body(BodyElement::Paragraph(Box::new(
                    paragraph,
                ))));
            }
            (namespace, "tbl") if is_w_ns(namespace) && !table_has_rows(node) => {}
            (namespace, "tbl") if is_w_ns(namespace) => {
                if let Some(table_depth) = depth.descend_by(TABLE_DEPTH_LEVELS) {
                    let table = parse_table(
                        node,
                        style_map,
                        &mut content_num_map,
                        media_map,
                        chart_map,
                        rel_map,
                        theme,
                        table_depth,
                        TablePositioningContext::IgnoredStory,
                        table_sequences
                            .get(&node.id())
                            .copied()
                            .unwrap_or_else(|| LogicalTableSequenceContext::standalone(node)),
                    );
                    wire.push(TextBoxBlockWire::Body(BodyElement::Table(Box::new(table))));
                } else {
                    wire.push(TextBoxBlockWire::Unsupported {
                        kind: "unsupportedTextBoxBlock".to_string(),
                        q_name: text_box_qname(node),
                        source_path,
                    });
                }
            }
            _ => wire.push(TextBoxBlockWire::Unsupported {
                kind: "unsupportedTextBoxBlock".to_string(),
                q_name: text_box_qname(node),
                source_path,
            }),
        }
    }

    (wire, legacy)
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_text_box_content_at_depth(
    content: roxmltree::Node,
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    depth: DepthGuard,
) -> (Vec<TextBoxBlockWire>, Vec<ShapeText>) {
    if let Some(content_depth) = depth.descend_by(TEXT_BOX_DEPTH_LEVELS) {
        with_paired_moves(MoveRanges::paired_in(content), || {
            parse_text_box_content(
                content,
                style_map,
                num_map,
                media_map,
                chart_map,
                rel_map,
                theme,
                content_depth,
            )
        })
    } else {
        // descend() has latched a typed resource failure. This provisional
        // container is never published by the package/cursor boundary.
        (
            vec![TextBoxBlockWire::Unsupported {
                kind: "unsupportedTextBoxBlock".to_string(),
                q_name: text_box_qname(content),
                source_path: Vec::new(),
            }],
            Vec::new(),
        )
    }
}

/// Extract the complete text-box block wire, stable legacy text projection,
/// and bodyPr settings from a wsp shape.
///
/// Per ECMA-376 §21.1.2.1.1, lIns/tIns/rIns/bIns are the distance from
/// the rendered (page-space) bounding-box edge to the text, measured in
/// page-space EMU. They are independent of any enclosing group's coordinate
/// transform — the rendered shape edge and the rendered text position both
/// live in page space, so the inset is invariant to the group's sx/sy scale.
/// Defaults follow §21.1.2.1.1: lIns=rIns=91440 EMU (0.1in = 7.2pt),
/// tIns=bIns=45720 EMU (0.05in = 3.6pt).
#[allow(clippy::too_many_arguments)]
pub(super) fn parse_shape_text_body(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    wsp: roxmltree::Node,
    theme: &ThemeColors,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    depth: DepthGuard,
) -> ShapeTextBody {
    let txbx = wsp
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "txbx");
    let body_pr = wsp
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "bodyPr");

    let anchor = body_pr
        .and_then(|b| b.attribute("anchor"))
        .map(|s| s.to_string());
    // ECMA-376 §21.1.2.1.1: wrap="none" permits inline overflow rather than
    // starting another line/column. An absent attribute uses square wrapping.
    // ST_TextWrappingType (§20.1.10.85) and the overflow types below
    // (§20.1.10.69 ST_TextHorzOverflowType, §20.1.10.84
    // ST_TextVertOverflowType) are XML Schema tokens: surrounding and repeated
    // whitespace is not part of the value.
    let token_attr = |name: &str| {
        body_pr
            .and_then(|b| b.attribute(name))
            .map(xml_schema_token)
    };
    let wrap = token_attr("wrap");
    // Absent means the §21.1.2.1.1 default `overflow`; layout reads them only
    // for an unwrapped body (wrap="none").
    let horz_overflow = token_attr("horzOverflow");
    let vert_overflow = token_attr("vertOverflow");
    // ECMA-376 §20.1.10.83 `<wps:bodyPr vert>` (ST_TextVerticalType): carry
    // the direction verbatim into the host-specific retained text-box layout.
    let vert = body_pr
        .and_then(|b| b.attribute("vert"))
        .map(|s| s.to_string());
    // ECMA-376 §21.1.2.1.1 auto-fit: the bodyPr's autofit is a CHILD element,
    // one of <a:noAutofit/> / <a:spAutoFit/> / <a:normAutofit/>. Normalize it to
    // the shared core vocabulary (packages/core src/types/common.ts `autoFit`):
    // `noAutofit → "none"` (fixed box; retained layout owns the overflow policy),
    // `spAutoFit → "sp"` (box grows to fit), `normAutofit → "norm"` (text
    // shrinks to fit). This matches the pptx path so all three formats emit the
    // same enum. ECMA-376 §21.1.2.1.2: when a bodyPr names no auto-fit,
    // noAutofit is implied, so it is "none" (a fixed box) as well.
    let autofit = body_pr.map(|b| {
        b.children()
            .find_map(|n| match n.tag_name().name() {
                "noAutofit" if n.is_element() => Some("none".to_string()),
                "spAutoFit" if n.is_element() => Some("sp".to_string()),
                "normAutofit" if n.is_element() => Some("norm".to_string()),
                _ => None,
            })
            .unwrap_or_else(|| "none".to_string())
    });
    let emu_to_pt = |v: &str| v.parse::<f64>().ok().map(|e| e / 12700.0).unwrap_or(0.0);
    // ECMA-376 §21.1.2.1.1 defaults: lIns=rIns=91440 EMU, tIns=bIns=45720 EMU
    let l = body_pr
        .and_then(|b| b.attribute("lIns"))
        .map(emu_to_pt)
        .unwrap_or(91440.0 / 12700.0);
    let t = body_pr
        .and_then(|b| b.attribute("tIns"))
        .map(emu_to_pt)
        .unwrap_or(45720.0 / 12700.0);
    let r = body_pr
        .and_then(|b| b.attribute("rIns"))
        .map(emu_to_pt)
        .unwrap_or(91440.0 / 12700.0);
    let b = body_pr
        .and_then(|b| b.attribute("bIns"))
        .map(emu_to_pt)
        .unwrap_or(45720.0 / 12700.0);

    let text_box_content = txbx.and_then(|t| {
        t.children()
            .find(|n| n.is_element() && n.tag_name().name() == "txbxContent")
    });
    let (content, legacy_blocks) = text_box_content
        .map(|content| {
            parse_text_box_content_at_depth(
                content, style_map, num_map, media_map, chart_map, rel_map, theme, depth,
            )
        })
        .unwrap_or_default();

    ShapeTextBody {
        legacy_blocks,
        content,
        anchor,
        autofit,
        vert,
        wrap,
        horz_overflow,
        vert_overflow,
        inset_l: l,
        inset_t: t,
        inset_r: r,
        inset_b: b,
    }
}

/// Reduce a <w:p> inside <w:txbxContent> to a single ShapeText. Pulls
/// formatting from the FIRST run encountered; ignores mixed-format runs.
///
/// In addition to run text, the paragraph is scanned for an inline image
/// (`<w:drawing><wp:inline>…<a:blip r:embed>`). Word legitimately wraps a
/// chart/picture as the sole content of a text-box paragraph (e.g. a figure
/// with its caption in the following paragraph). When such an image is found,
/// the block carries `image_path`/`mime_type`/`svg_image_path` and the
/// `<wp:extent cx= cy=>` size (EMU→pt) so the renderer can draw it.
///
/// A paragraph with neither text nor an image yields `None` (after its
/// numbering marker has advanced the list counter, §17.9); an image-only
/// paragraph (empty text) still yields a block so the picture is not dropped.
pub(super) fn extract_simple_paragraph_text(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    p: roxmltree::Node,
    theme: &ThemeColors,
    media_map: &HashMap<String, String>,
) -> Option<ShapeText> {
    // Resolve a run's effective font through the SAME default chain the body
    // uses (ECMA-376 §17.7.2 docDefaults). A text-box run with `<w:rFonts
    // w:hint="eastAsia"/>` and no explicit ascii/eastAsia would otherwise resolve
    // to None and the renderer would fall back to sans-serif; instead inherit the
    // document default ascii (Latin-first text, e.g. an English title/abstract) /
    // eastAsia typeface. Order: run-ascii → run-eastAsia → default-ascii →
    // default-eastAsia (an explicit eastAsia run still wins over the default
    // ascii, while a font-less run lands on the default ascii — Century in
    // sample-10, a serif).
    // ECMA-376 §17.3.2.26 resolves the ascii and eastAsia font axes
    // INDEPENDENTLY: within one run, Latin letters/digits take the ascii face and
    // CJK characters take the eastAsia face. Each axis falls through the
    // docDefaults for its OWN slot (§17.7.2) — the ascii axis to the default ascii
    // (Century, a serif, in sample-10), the eastAsia axis to the default eastAsia
    // (ＭＳ 明朝). Keeping them separate is what lets the renderer pick per character
    // (so serif digits sit inside a gothic Japanese title).
    let resolve_ascii_axis = |fmt: &RunFmt| -> Option<String> {
        theme
            .resolve_font_ref(fmt.font_family_ascii.clone())
            .or_else(|| theme.default_ascii_font_ref())
    };
    let resolve_east_asia_axis = |fmt: &RunFmt| -> Option<String> {
        theme
            .resolve_font_ref(fmt.font_family_east_asia.clone())
            .or_else(|| theme.default_east_asia_font_ref())
    };
    // Block-level single `font_family` keeps the ORIGINAL conflated resolution
    // (run-ascii → run-eastAsia → default-ascii → default-eastAsia). It feeds the
    // single-format fallback path / image-block consumers and the legacy
    // ShapeText tests; the per-run axes above are what the rich renderer uses.
    let resolve_font_with_default = |fmt: &RunFmt| -> Option<String> {
        theme
            .resolve_font_ref(fmt.font_family_ascii.clone())
            .or_else(|| theme.resolve_font_ref(fmt.font_family_east_asia.clone()))
            .or_else(|| theme.default_ascii_font_ref())
            .or_else(|| theme.default_east_asia_font_ref())
    };

    let ppr_node = child_w(p, "pPr");
    let style_id = ppr_node
        .and_then(|ppr| child_w(ppr, "pStyle"))
        .and_then(|s| attr_w(s, "val"));
    // ECMA-376 §17.7.2 — resolve the paragraph style chain once. The
    // paragraph half feeds layout below; the run half is the docDefaults +
    // paragraph-style rPr baseline for every run in this paragraph.
    let (style_para, base_run) = style_map.resolve_para(style_id.as_deref(), None);
    let mut mark_run = base_run.clone();
    if let Some(rpr) = ppr_node.and_then(|ppr| child_w(ppr, "rPr")) {
        apply_run(&mut mark_run, &parse_run_fmt(rpr));
    }
    let direct_numbering = ppr_node.and_then(|ppr| child_w(ppr, "numPr")).is_some();
    let resolve_run_fmt = |rpr_node: Option<roxmltree::Node>| -> RunFmt {
        let mut fmt = base_run.clone();
        if let Some(rpr) = rpr_node {
            // §17.3.2.29 character style, then direct rPr; direct values win.
            if let Some(rs) = child_w(rpr, "rStyle").and_then(|n| attr_w(n, "val")) {
                apply_character_style(&mut fmt, &style_map.resolve_run_style(&rs), style_map);
            }
            apply_run(&mut fmt, &parse_run_fmt(rpr));
        }
        fmt
    };

    let mut text = String::new();
    // Per-run formatting (one entry per `<w:r>` carrying text). Preserves mixed
    // bold/non-bold runs so the renderer can lay the paragraph out as rich text;
    // the single block-level fields below still come from the first text run for
    // backward compatibility.
    let mut runs: Vec<ShapeTextRun> = Vec::new();
    // The FIRST text run's effective format, kept to derive the block-level
    // single fields (resolved through the conflated chain — independent of the
    // per-run ascii axis so the legacy single-`font_family` behaviour is
    // unchanged).
    let mut first_run_fmt: Option<RunFmt> = None;
    let mut push_text_run = |run_text: String, fmt: RunFmt, ruby: Option<RubyAnnotation>| {
        if run_text.is_empty() {
            return;
        }
        text.push_str(&run_text);
        runs.push(ShapeTextRun {
            text: run_text,
            font_size_pt: fmt.font_size.unwrap_or(DEFAULT_FONT_SIZE),
            color: fmt.color.clone(),
            font_family: resolve_ascii_axis(&fmt),
            font_family_east_asia: resolve_east_asia_axis(&fmt),
            bold: fmt.bold.unwrap_or(false),
            italic: fmt.italic.unwrap_or(false),
            rtl: fmt.rtl.unwrap_or(false),
            cs: fmt.cs_toggle.filter(|enabled| *enabled),
            // Preserve the same resolved CS axes as body text (§17.3.2.26,
            // §17.3.2.39, §17.7.2). base_run already includes docDefaults and
            // paragraph styles; resolve_run_fmt adds character/direct rPr.
            font_family_cs: theme
                .resolve_font_ref(fmt.font_family_cs.clone())
                .or_else(|| resolve_font_with_default(&fmt)),
            font_size_cs_pt: fmt.complex_script_size(),
            // §17.3.2.2 / §17.3.2.17: these toggles are independent of b/i.
            // Explicit false also distinguishes parser runs from hand-built
            // public runs, whose missing CS companions retain Latin formatting.
            bold_cs: Some(fmt.bold_cs.unwrap_or(false)),
            italic_cs: Some(fmt.italic_cs.unwrap_or(false)),
            ruby,
        });
        if first_run_fmt.is_none() {
            first_run_fmt = Some(fmt);
        }
    };

    let collect_run_node = |r: roxmltree::Node| -> Vec<(String, RunFmt, Option<RubyAnnotation>)> {
        let mut out = Vec::new();
        let ruby_nodes: Vec<_> = r
            .children()
            .filter(|n| n.is_element() && n.tag_name().name() == "ruby")
            .collect();
        if !ruby_nodes.is_empty() {
            for ruby_node in ruby_nodes {
                let rt_text = child_w(ruby_node, "rt")
                    .map(|rt| {
                        rt.descendants()
                            .filter(|n| n.is_element() && n.tag_name().name() == "t")
                            .filter_map(|n| n.text())
                            .collect::<String>()
                    })
                    .unwrap_or_default();
                let Some(rb) = child_w(ruby_node, "rubyBase") else {
                    continue;
                };
                // Walk the rubyBase runs IN DOCUMENT ORDER, emitting `<w:t>` text
                // and a horizontal tab for each `<w:tab>` (§17.3.3.32). Previously
                // this scanned only `<w:t>`, so an in-base `<w:tab/>` collapsed to
                // nothing (issue #1012). Word GT (`sample-59.pdf`) honors the tab
                // as a real tab, so the base is split at tabs below — parity with
                // the body path (`parse_run_inner`), which emits Text|Tab|Text.
                // Match by WordprocessingML NAMESPACE (not bare local name) so an
                // embedded graphic's DrawingML `<a:tab>`/`<a:t>` cannot leak in,
                // mirroring the non-ruby shape run walk above.
                let mut base_text = String::new();
                let mut base_fmt: Option<RunFmt> = None;
                for rb_run in rb
                    .children()
                    .filter(|n| n.is_element() && n.tag_name().name() == "r")
                {
                    for n in story_bounded_descendants(rb_run)
                        .filter(|n| n.is_element() && is_w_ns(n.tag_name().namespace()))
                    {
                        match n.tag_name().name() {
                            "t" => {
                                if let Some(text_node) = n.text() {
                                    base_text.push_str(text_node);
                                }
                            }
                            "tab" => base_text.push('\t'),
                            _ => {}
                        }
                    }
                    if base_fmt.is_none() {
                        base_fmt = Some(resolve_run_fmt(child_w(rb_run, "rPr")));
                    }
                }
                if base_text.is_empty() {
                    continue;
                }
                let fmt = base_fmt.unwrap_or_default();
                let ruby = if rt_text.is_empty() {
                    None
                } else {
                    let font_size_pt = child_w(ruby_node, "rubyPr")
                        .and_then(|rp| child_w(rp, "hps"))
                        .and_then(|hps| attr_w(hps, "val"))
                        .and_then(|value| half_pt_to_pt(&value))
                        .unwrap_or_else(|| fmt.font_size.unwrap_or(DEFAULT_FONT_SIZE) / 2.0);
                    let hps_raise_pt = child_w(ruby_node, "rubyPr")
                        .and_then(|rp| child_w(rp, "hpsRaise"))
                        .and_then(|hps_raise| attr_w(hps_raise, "val"))
                        .and_then(|value| half_pt_to_pt(&value));
                    Some(RubyAnnotation {
                        text: rt_text,
                        font_size_pt,
                        hps_raise_pt,
                        typography: None,
                    })
                };
                // §17.3.3.25 + §17.3.3.32 — split the base at tabs so the shared
                // line engine resolves each `\t` against the paragraph tab stops
                // (§17.3.1.37), exactly as the body path does. The ruby annotation
                // rides the FIRST EMITTED piece only: the body path
                // (`parse_run_inner`) attaches it to the first `DocRun::Text` — and
                // its `<w:tab/>` is itself a `Text("\t")` run — so a base that opens
                // with a tab attaches ruby to that tab run there too. Mirror that
                // exactly (`ruby_slot.take()` on whichever piece is emitted first,
                // text or tab) so the two paths never diverge. With no tab this is a
                // single run, so the common `漢字` case is unchanged.
                let mut ruby_slot = ruby;
                let parts: Vec<&str> = base_text.split('\t').collect();
                for (i, part) in parts.iter().enumerate() {
                    if !part.is_empty() {
                        out.push((part.to_string(), fmt.clone(), ruby_slot.take()));
                    }
                    if i + 1 < parts.len() {
                        out.push(("\t".to_string(), fmt.clone(), ruby_slot.take()));
                    }
                }
            }
            return out;
        }

        let mut run_text = String::new();
        // Walk the run's descendants IN DOCUMENT ORDER, emitting `<w:t>` text and a
        // horizontal tab for each `<w:tab>` (§17.3.3.32). The body path emits the
        // same `\t` for its run-content `w:tab` (`parse_run_inner`); the shape path
        // previously scanned only `<w:t>`, so a text-box `<w:tab/>` collapsed to
        // nothing and tabbed layouts (sample-32's course grid:
        // "Course<tab><tab>(0.5)<tab>□") lost their column alignment. The `\t`
        // reaches the SAME line engine, which resolves it against the paragraph's
        // tab stops + the default-tab grid (`effState.defaultTabPt`, §17.15.1.25).
        // Match by WordprocessingML NAMESPACE, not bare local name: an embedded
        // graphic under the same `<w:r>` can carry DrawingML `<a:tab>`/`<a:t>`,
        // which are NOT run content and must not leak into the paragraph text.
        // A drawing's text box story (`w:txbxContent`) under the run is a
        // separate story, so its `w:t`s are skipped too.
        for n in story_bounded_descendants(r)
            .filter(|n| n.is_element() && is_w_ns(n.tag_name().namespace()))
        {
            match n.tag_name().name() {
                "t" => {
                    if let Some(text_node) = n.text() {
                        run_text.push_str(text_node);
                    }
                }
                "tab" => run_text.push('\t'),
                _ => {}
            }
        }
        let fmt = resolve_run_fmt(child_w(r, "rPr"));
        out.push((run_text, fmt, None));
        out
    };

    // ECMA-376 §17.5.2: SDTs transparently wrap inline content. Flattening restores
    // pre-a183723 behavior after the direct-child scan dropped text-box SDT runs.
    for child in element_children_flat(p) {
        match child.tag_name().name() {
            "r" => {
                for (run_text, fmt, ruby) in collect_run_node(child) {
                    push_text_run(run_text, fmt, ruby);
                }
            }
            "hyperlink" => {
                for r in child
                    .children()
                    .filter(|n| n.is_element() && n.tag_name().name() == "r")
                {
                    for (run_text, fmt, ruby) in collect_run_node(r) {
                        push_text_run(run_text, fmt, ruby);
                    }
                }
            }
            "ins" | "moveTo" => {
                // ECMA-376 §17.13.5.18 / §17.13.5.25 — inserted or moved-in
                // runs are part of the document's final text. ShapeText is
                // built at parse time with no layout variant, so the shape
                // path fixes final-view semantics: these wrappers flatten
                // into the paragraph while `w:del` / `w:moveFrom` content
                // (final-state-invisible, §17.13.5.14 / §17.13.5.22) is
                // dropped by the default arm below.
                for inner in element_children_flat(child) {
                    match inner.tag_name().name() {
                        "r" => {
                            for (run_text, fmt, ruby) in collect_run_node(inner) {
                                push_text_run(run_text, fmt, ruby);
                            }
                        }
                        "hyperlink" => {
                            for r in inner
                                .children()
                                .filter(|n| n.is_element() && n.tag_name().name() == "r")
                            {
                                for (run_text, fmt, ruby) in collect_run_node(r) {
                                    push_text_run(run_text, fmt, ruby);
                                }
                            }
                        }
                        _ => {}
                    }
                }
            }
            "oMath" | "oMathPara" => {
                let math_text = omml_plain_text(child);
                if !math_text.is_empty() {
                    push_text_run(math_text, base_run.clone(), None);
                }
            }
            _ => {}
        }
    }

    // Inline image inside the text-box paragraph (ECMA-376 §20.4.2.8). Use the
    // SAME picture resolution the body inline/anchor paths use, so the blip +
    // `<wp:extent>` natural size (and the SVG-extension handling) stay in one
    // place. `resolve_inline_blip` yields None unless both a drawable blip and a
    // parseable extent are present, which simply leaves this an image-less
    // paragraph (the drop-if-no-text-and-no-image check below still applies).
    let (image_path, mime_type, svg_image_path, image_width_pt, image_height_pt) =
        match resolve_story_paragraph_blip(p, media_map, theme) {
            Some(b) => (
                Some(b.image_path),
                Some(b.mime_type),
                b.svg_image_path,
                b.width_pt,
                b.height_pt,
            ),
            None => (None, None, None, 0.0, 0.0),
        };
    // NOTE: ShapeText (VML/txbx inline image) does not yet carry a srcRect crop;
    // `resolve_inline_blip` parses one but it is unused on this path. Word's
    // text-box pictures in practice do not use <a:srcRect>, so this is a known
    // gap rather than a regression (the field exists on ImageRun only).

    // ECMA-376 §17.9: a numbered paragraph advances its list level counter
    // whether or not it has visible content. Resolve the marker (which advances
    // the live counter shared with the body paragraphs after this shape) BEFORE
    // the drop below, so an empty numbered text box paragraph still counts.
    let direct_ind = ppr_node.map(parse_para_fmt).unwrap_or_default();
    let numbering = direct_ind.num_id.or(style_para.num_id).and_then(|num_id| {
        if num_id == 0 {
            return None;
        }
        let num_level = direct_ind.num_level.or(style_para.num_level).unwrap_or(0);
        resolve_numbering_marker(
            num_map,
            num_id,
            num_level,
            &mark_run,
            direct_ind.bidi.or(style_para.bidi) == Some(true),
            ppr_node,
            theme,
        )
        .map(Box::new)
    });

    // Drop a paragraph that is neither text nor image; keep image-only ones.
    // The stable textBlocks view keeps omitting it; only the counter advance
    // above is retained.
    if text.is_empty() && image_path.is_none() {
        return None;
    }

    // ECMA-376 §17.7.2 — resolve alignment through the paragraph STYLE chain,
    // then let a direct `<w:jc>` override it. sample-13's "Journal homepage"
    // line is centered ONLY via its style (mJournalHomePageLink → jc=center);
    // reading pPr/jc alone dropped it to the default left and the text rendered
    // flush-left instead of centered in the masthead box.
    let direct_jc = child_w(p, "pPr")
        .and_then(|ppr| child_w(ppr, "jc"))
        .and_then(|jc| attr_w(jc, "val"));
    let alignment = direct_jc
        .or_else(|| style_para.alignment.clone())
        .unwrap_or_else(|| "left".to_string());

    // ECMA-376 §17.3.1.12 — paragraph indentation (left/right/first-line) for the
    // text-box paragraph, resolved with §17.7.2 precedence (a DIRECT `<w:ind>`
    // overrides the style chain PER ATTRIBUTE). `parse_para_fmt` reads the
    // paragraph's OWN `<w:pPr>` (firstLine stored positive, hanging negative —
    // signed, §17.3.1.12); `style_para` carries the style-chain-resolved indent.
    // The first-line sign is KEPT (no clamp): a hanging indent is honored exactly
    // as the docx BODY renderer does (Word honors a signed hanging first-line
    // list-independently), unlike the pptx/xlsx shape paths which clamp because
    // they have no list marker to hang.
    let level = numbering
        .as_ref()
        .and_then(|num| num_map.get_level(num.num_id, num.level));
    // Boxed: ParaFmt is large, and this frame recurses.
    let list_style_indents =
        level.map(|_| Box::new(style_map.resolve_list_style_indents(style_id.as_deref())));
    let unnumbered = (direct_ind.num_id.or(style_para.num_id) == Some(0)).then(|| {
        Box::new(unnumbered_indents(
            &direct_ind,
            direct_numbering,
            style_map,
            style_id.as_deref(),
        ))
    });
    let style_indents = unnumbered.as_deref().unwrap_or(&style_para);
    let (indent_left, indent_first, indent_right) =
        if let Some((l, list_style_indents)) = level.zip(list_style_indents.as_deref()) {
            resolve_numbered_indent_axes(
                &direct_ind,
                list_style_indents,
                &style_para,
                l,
                direct_numbering,
            )
        } else {
            (
                direct_ind
                    .indent_left
                    .or(style_indents.indent_left)
                    .unwrap_or(0.0),
                direct_ind
                    .indent_first
                    .or(style_indents.indent_first)
                    .unwrap_or(0.0),
                direct_ind
                    .indent_right
                    .or(style_indents.indent_right)
                    .unwrap_or(0.0),
            )
        };
    let chars = match level.zip(list_style_indents.as_deref()) {
        Some((l, list_style_indents)) => numbered_character_indents(
            &direct_ind,
            list_style_indents,
            &style_para,
            l,
            direct_numbering,
        ),
        None => {
            let mut chars = ParaFmt::default();
            chars.indent_left_chars = direct_ind
                .indent_left_chars
                .or(style_indents.indent_left_chars);
            chars.indent_right_chars = direct_ind
                .indent_right_chars
                .or(style_indents.indent_right_chars);
            chars.indent_first_chars = direct_ind
                .indent_first_chars
                .or(style_indents.indent_first_chars);
            chars
        }
    };
    let (indent_left, indent_first, indent_right) = resolve_character_unit_indents(
        &chars,
        (indent_left, indent_first, indent_right),
        runs.iter()
            .find(|run| !run.text.is_empty())
            .map(|run| run.font_size_pt)
            .unwrap_or_else(|| mark_run.font_size.unwrap_or(DEFAULT_FONT_SIZE)),
        style_map,
    );

    // ECMA-376 §17.3.1.33 — the txbxContent paragraph's own `<w:spacing>` is
    // reserved INSIDE the text box (twips → pt). Word offsets the text down by
    // `w:before` (sample-13's "Journal homepage" line carries `w:before="1000"`,
    // i.e. 50 pt, which is why it sits well below the box top). Absent ⇒ 0.
    // Resolved EXACTLY like the indent path above — direct `<w:spacing>` wins
    // (via `parse_para_fmt`'s `direct_ind`, which reads the paragraph's OWN
    // `<w:pPr>`), else inherit the style-chain-resolved value (`style_para`,
    // which folds in docDefaults §17.7.2). `ParaFmt` already carries the
    // spaceBefore/After and line/lineRule values with the same twips→pt and
    // auto⇒raw/240 · exact/atLeast⇒raw/20 encoding, so we reuse them instead of
    // re-parsing `<w:spacing>` here. Without the style fallback a txbxContent
    // paragraph carrying no direct `<w:spacing>` lost the inter-paragraph gaps
    // Word applies (sample-6's 3-line box then kept its clipped 3rd line
    // visible); the docDefault `line=276 lineRule=auto` = 1.15× likewise grows
    // the 3-line box past its 82 pt bound so Word — and the renderer — clip it.
    let space_before = direct_ind
        .space_before
        .or(style_para.space_before)
        .unwrap_or(0.0);
    let space_after = direct_ind
        .space_after
        .or(style_para.space_after)
        .unwrap_or(0.0);
    let line_spacing_val = direct_ind.line_spacing_val.or(style_para.line_spacing_val);
    let line_spacing_rule = direct_ind
        .line_spacing_rule
        .clone()
        .or_else(|| style_para.line_spacing_rule.clone());

    // ECMA-376 §17.3.1.9 `<w:contextualSpacing>` — resolved with the SAME
    // §17.7.2 precedence as the spacing above (direct `<w:pPr>` via `direct_ind`
    // wins, else the style-chain-resolved `style_para`, which folds in the
    // paragraph style + docDefaults). Paired with the resolved paragraph style id
    // so the renderer can drop the inter-paragraph gap between two adjacent
    // same-style paragraphs that both set the toggle — the identical rule the body
    // path applies (`contextual_spacing`/`style_id`; renderer `contextualSuppressed`).
    // Without this a `<w:contextualSpacing/>` ListParagraph list inside a fixed box
    // kept the docDefault `after=160` (8 pt) gap that inflated its line pitch and
    // clipped the trailing line (sample-32).
    let contextual_spacing = direct_ind
        .contextual_spacing
        .or(style_para.contextual_spacing)
        .unwrap_or(false);
    // Expose the SAME stable style id the body path stamps (`parse_paragraph`):
    // the explicit `<w:pStyle>`, else the document default paragraph style
    // (locale ids like "a"/"標準"), else "Normal", so grouping survives templates
    // that never name the default style explicitly.
    let resolved_style_id = style_id
        .clone()
        .or_else(|| style_map.default_para_style_id().map(str::to_string))
        .or_else(|| Some("Normal".to_string()));

    // ECMA-376 §17.3.1.37 tab stops and §17.3.1.6 bidi — resolved with the SAME
    // §17.7.2 precedence as the indent/spacing above (direct `<w:pPr>` via
    // `direct_ind` = `parse_para_fmt`, else the style-chain-resolved `style_para`).
    // `parse_para_fmt` already parses `<w:tabs>`/`<w:tab>` into `(pos, val, leader)`
    // tuples (sorted, "clear" dropped) and `<w:bidi>` as an on/off toggle; the body
    // paragraph path converts the SAME tuples into `TabStop` (`parse_paragraph`) — so
    // do the identical conversion here rather than re-reading the XML (PR#613: no
    // drift-prone re-implementation of an existing parse). Carried onto `ShapeText`
    // so the text box is laid out by the main line engine (kinsoku/bidi/justify/
    // tabs), which the old simplified wrapper never applied.
    // §17.3.1.37 — MERGE direct over style-resolved stops by position (not
    // replace), the same rule the body-paragraph path uses via `apply_para`
    // (styles.rs `merge_tab_stops`): a text box's direct tab keeps the style's
    // leader tab rather than dropping it.
    let tab_stops: Vec<TabStop> = merge_tab_stops(
        style_para.tab_stops.as_deref().unwrap_or(&[]),
        direct_ind.tab_stops.as_deref().unwrap_or(&[]),
    )
    .into_iter()
    .map(|(pos, alignment, leader)| TabStop {
        pos,
        alignment,
        leader,
    })
    .collect();
    let bidi = direct_ind.bidi.or(style_para.bidi);

    // Single block-level format fields come from the FIRST text run (kept for
    // backward compatibility with existing consumers and the image-block path).
    // The block-level `font_family` uses the conflated resolution captured above
    // (NOT the per-run ascii axis), so the legacy single-font behaviour — and the
    // ShapeText tests pinned to it — are unchanged. For an image-only paragraph
    // (no text run) fall back to the document default font, the same result the
    // previous no-rPr branch produced.
    let (font_size_pt, color, font_family, bold, italic) = match first_run_fmt {
        Some(fmt) => (
            fmt.font_size.unwrap_or(DEFAULT_FONT_SIZE),
            fmt.color.clone(),
            resolve_font_with_default(&fmt),
            fmt.bold.unwrap_or(false),
            fmt.italic.unwrap_or(false),
        ),
        None => (
            DEFAULT_FONT_SIZE,
            None,
            theme
                .default_ascii_font_ref()
                .or_else(|| theme.default_east_asia_font_ref()),
            false,
            false,
        ),
    };

    Some(ShapeText {
        text,
        font_size_pt,
        default_font_size: Some(mark_run.font_size.unwrap_or(DEFAULT_FONT_SIZE)),
        color,
        paragraph_mark_color: mark_run.color.clone(),
        font_family,
        bold,
        italic,
        runs,
        numbering,
        alignment: normalize_align(&alignment).to_string(),
        space_before,
        space_after,
        before_autospacing: direct_ind
            .before_autospacing
            .or(style_para.before_autospacing),
        after_autospacing: direct_ind
            .after_autospacing
            .or(style_para.after_autospacing),
        line_spacing_val,
        line_spacing_rule,
        indent_left,
        indent_right,
        indent_first,
        tab_stops,
        bidi,
        contextual_spacing,
        style_id: resolved_style_id,
        image_path,
        mime_type,
        svg_image_path,
        image_width_pt,
        image_height_pt,
    })
}

// Inline images living INSIDE a DrawingML text box (`<wps:txbx>`): Word wraps a
// chart/picture as a `<w:drawing><wp:inline>…<a:blip r:embed>` paragraph,
// usually followed by a caption paragraph ("Fig. 1: …"). The parser must
// surface the image on the ShapeText block (image_path + extent→pt size) and
// must NOT drop an image-only paragraph (the prior behaviour reduced each
// paragraph to text only and dropped empty-text ones).
#[cfg(test)]
mod txbx_inline_image_tests {
    use super::*;

    fn parse_shape_text_body(
        style_map: &StyleMap,
        wsp: roxmltree::Node,
        theme: &ThemeColors,
        media_map: &HashMap<String, String>,
    ) -> super::ShapeTextBody {
        let mut num_map = NumberingMap::default();
        super::parse_shape_text_body(
            style_map,
            &mut num_map,
            wsp,
            theme,
            media_map,
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::root(),
        )
    }

    #[test]
    fn text_box_runs_preserve_complex_script_companions() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:docDefaults><w:rPrDefault><w:rPr>
                <w:rFonts w:cstheme="minorBidi"/><w:szCs w:val="30"/><w:iCs/>
              </w:rPr></w:rPrDefault></w:docDefaults>
              <w:style w:type="character" w:styleId="Cs"><w:rPr><w:cs/></w:rPr></w:style>
            </w:styles>"#,
        );
        let mut theme = ThemeColors::default();
        theme.fonts.insert("minor/cs".into(), "Theme CS".into());
        let doc = XmlDoc::parse(
            r#"<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                       xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <wps:txbx><w:txbxContent><w:p>
                <w:r><w:rPr><w:rtl/><w:cs/><w:bCs/><w:iCs/>
                  <w:szCs w:val="36"/><w:rFonts w:cs="Direct CS"/>
                </w:rPr><w:t>אבג</w:t></w:r>
                <w:r><w:rPr><w:rtl/><w:b/><w:i/><w:rStyle w:val="Cs"/></w:rPr><w:t>דהו</w:t></w:r>
              </w:p></w:txbxContent></wps:txbx>
            </wps:wsp>"#,
        ).unwrap();
        let body = parse_shape_text_body(&styles, doc.root_element(), &theme, &HashMap::new());
        let runs = serde_json::to_value(&body.legacy_blocks[0].runs).unwrap();
        assert_eq!(runs[0]["rtl"], true);
        assert_eq!(runs[0]["cs"], true);
        assert_eq!(runs[0]["fontFamilyCs"], "Direct CS");
        assert_eq!(runs[0]["fontSizeCsPt"], 18.0);
        assert_eq!(runs[0]["boldCs"], true);
        assert_eq!(runs[0]["italicCs"], true);
        assert_eq!(runs[1]["cs"], true, "character-style cs is resolved");
        assert_eq!(
            runs[1]["fontFamilyCs"], "Theme CS",
            "docDefaults cs theme font is resolved"
        );
        assert_eq!(runs[1]["fontSizeCsPt"], 15.0);
        assert_eq!(runs[1]["italicCs"], true, "docDefaults iCs is inherited");
        assert_eq!(
            runs[1]["boldCs"], false,
            "absent bCs is explicitly off despite Latin bold"
        );
    }

    #[test]
    fn text_box_runs_preserve_resolved_rtl() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="character" w:styleId="Rtl">
                <w:rPr><w:rtl/></w:rPr>
              </w:style>
            </w:styles>"#,
        );
        let doc = XmlDoc::parse(
            r#"<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                       xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <wps:txbx><w:txbxContent><w:p>
                <w:r><w:rPr><w:rtl/></w:rPr><w:t>direct</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Rtl"/></w:rPr><w:t>styled</w:t></w:r>
                <w:r><w:rPr><w:rStyle w:val="Rtl"/><w:rtl w:val="0"/></w:rPr><w:t>off</w:t></w:r>
                <w:r><w:t>plain</w:t></w:r>
              </w:p></w:txbxContent></wps:txbx>
            </wps:wsp>"#,
        )
        .unwrap();
        let body = parse_shape_text_body(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        let block = &body.legacy_blocks[0];
        let runs = serde_json::to_value(&block.runs).unwrap();
        assert_eq!(runs[0]["rtl"], true, "direct w:rtl is serialized");
        assert_eq!(runs[1]["rtl"], true, "rStyle w:rtl is resolved");
        assert!(
            runs[2].get("rtl").is_none(),
            "explicit off overrides rStyle"
        );
        assert!(runs[3].get("rtl").is_none(), "absent w:rtl stays omitted");
    }

    fn extract_simple_paragraph_text(
        style_map: &StyleMap,
        p: roxmltree::Node,
        theme: &ThemeColors,
        media_map: &HashMap<String, String>,
    ) -> Option<ShapeText> {
        let mut num_map = NumberingMap::default();
        super::extract_simple_paragraph_text(style_map, &mut num_map, p, theme, media_map)
    }

    /// A `<wps:wsp>` whose `<w:txbx><w:txbxContent>` holds (a) a paragraph that
    /// is just an inline `<w:drawing>` (a WMF chart) and (b) a caption
    /// paragraph. `parse_shape_text_body` must return 2 blocks: block0 carries
    /// the resolved image path + the `<wp:extent>` size in pt and no caption
    /// text; block1 carries the caption text and no image.
    #[test]
    fn parse_shape_text_body_surfaces_inline_image_and_caption() {
        // extent cx=2540000 EMU = 200pt, cy=1270000 EMU = 100pt.
        let xml = r#"<wps:wsp
              xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
              xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1905000"/></a:xfrm>
                <a:prstGeom prst="rect"/></wps:spPr>
              <wps:txbx><w:txbxContent>
                <w:p>
                  <w:r><w:drawing>
                    <wp:inline>
                      <wp:extent cx="2540000" cy="1270000"/>
                      <a:graphic><a:graphicData>
                        <a:blip r:embed="rIdImg"/>
                      </a:graphicData></a:graphic>
                    </wp:inline>
                  </w:drawing></w:r>
                </w:p>
                <w:p><w:pPr><w:jc w:val="center"/></w:pPr>
                  <w:r><w:t>Fig. 1: A sample figure.</w:t></w:r>
                </w:p>
              </w:txbxContent></wps:txbx>
            </wps:wsp>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut media = HashMap::new();
        media.insert("rIdImg".to_string(), "word/media/image1.emf".to_string());

        let body = parse_shape_text_body(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &media,
        );
        let blocks = body.legacy_blocks;

        assert_eq!(blocks.len(), 2, "image paragraph + caption paragraph");

        // block0 = the inline image (no caption text on it).
        assert_eq!(
            blocks[0].image_path.as_deref(),
            Some("word/media/image1.emf"),
            "image_path resolved through the media map"
        );
        assert!(blocks[0].text.is_empty(), "image paragraph carries no text");
        assert!(
            (blocks[0].image_width_pt - 200.0).abs() < 1e-6,
            "extent cx 2540000 EMU → 200pt, got {}",
            blocks[0].image_width_pt
        );
        assert!(
            (blocks[0].image_height_pt - 100.0).abs() < 1e-6,
            "extent cy 1270000 EMU → 100pt, got {}",
            blocks[0].image_height_pt
        );
        assert!(
            blocks[0].svg_image_path.is_none(),
            "no svgBlip extension ⇒ svg_image_path None"
        );

        // block1 = the caption (no image).
        assert_eq!(blocks[1].text, "Fig. 1: A sample figure.");
        assert!(
            blocks[1].image_path.is_none(),
            "caption paragraph carries no image"
        );
        assert_eq!(blocks[1].alignment, "center");
    }

    /// `parse_shape_text_body` normalizes the bodyPr auto-fit CHILD element
    /// (§21.1.2.1.1) to the shared core vocabulary: `<a:noAutofit/>` ⇒
    /// Some("none") (fixed box → the renderer clips overflow), `<a:spAutoFit/>`
    /// ⇒ Some("sp"), and an absent auto-fit ⇒ Some("none") (§21.1.2.1.2).
    #[test]
    fn parse_shape_text_body_records_autofit_mode() {
        let wsp = |body_pr: &str| {
            format!(
                r#"<wps:wsp
                     xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                     xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                     <wps:txbx><w:txbxContent><w:p><w:r><w:t>x</w:t></w:r></w:p></w:txbxContent></wps:txbx>
                     {body_pr}
                   </wps:wsp>"#
            )
        };
        let autofit_of = |xml: String| {
            let doc = roxmltree::Document::parse(&xml).unwrap();
            parse_shape_text_body(
                &StyleMap::default(),
                doc.root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .autofit
        };
        assert_eq!(
            autofit_of(wsp(r#"<wps:bodyPr><a:noAutofit/></wps:bodyPr>"#)).as_deref(),
            Some("none")
        );
        assert_eq!(
            autofit_of(wsp(r#"<wps:bodyPr><a:spAutoFit/></wps:bodyPr>"#)).as_deref(),
            Some("sp")
        );
        // §21.1.2.1.2: an omitted auto-fit implies noAutofit.
        assert_eq!(autofit_of(wsp(r#"<wps:bodyPr/>"#)).as_deref(), Some("none"));
    }

    /// `parse_shape_text_body` carries the `<wps:bodyPr vert>` attribute
    /// (ECMA-376 §20.1.10.83 ST_TextVerticalType) verbatim; an absent `vert`
    /// (or an absent bodyPr) ⇒ None (horizontal). The renderer maps the value.
    #[test]
    fn parse_shape_text_body_records_vert_direction() {
        let wsp = |body_pr: &str| {
            format!(
                r#"<wps:wsp
                     xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                     xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                     <wps:txbx><w:txbxContent><w:p><w:r><w:t>x</w:t></w:r></w:p></w:txbxContent></wps:txbx>
                     {body_pr}
                   </wps:wsp>"#
            )
        };
        let vert_of = |xml: String| {
            let doc = roxmltree::Document::parse(&xml).unwrap();
            parse_shape_text_body(
                &StyleMap::default(),
                doc.root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .vert
        };
        assert_eq!(
            vert_of(wsp(r#"<wps:bodyPr vert="eaVert"/>"#)).as_deref(),
            Some("eaVert")
        );
        assert_eq!(
            vert_of(wsp(r#"<wps:bodyPr vert="vert270"/>"#)).as_deref(),
            Some("vert270")
        );
        assert_eq!(
            vert_of(wsp(r#"<wps:bodyPr vert="vert"/>"#)).as_deref(),
            Some("vert")
        );
        // Absent vert ⇒ None (horizontal); absent bodyPr ⇒ None.
        assert_eq!(vert_of(wsp(r#"<wps:bodyPr/>"#)), None);
        assert_eq!(vert_of(wsp("")), None);
    }

    #[test]
    fn parse_shape_text_body_preserves_nonwrapping_wordart() {
        let xml = r#"<wps:wsp
          xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
          xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <wps:txbx><w:txbxContent><w:p><w:r><w:t>ABCDE</w:t></w:r></w:p></w:txbxContent></wps:txbx>
          <wps:bodyPr vert="wordArtVert" wrap="none"/>
        </wps:wsp>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let body = parse_shape_text_body(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        assert_eq!(body.wrap.as_deref(), Some("none"));
        assert_eq!(body.vert.as_deref(), Some("wordArtVert"));
    }

    /// ST_TextWrappingType (§20.1.10.85), ST_TextHorzOverflowType
    /// (§20.1.10.69) and ST_TextVertOverflowType (§20.1.10.84) are XML Schema
    /// tokens: whitespace around the value is collapsed away (#2563).
    #[test]
    fn parse_shape_text_body_normalizes_wrap_and_overflow_tokens() {
        let xml = r#"<wps:wsp
          xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
          xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <wps:txbx><w:txbxContent><w:p><w:r><w:t>ABCDE</w:t></w:r></w:p></w:txbxContent></wps:txbx>
          <wps:bodyPr wrap=" none " horzOverflow="&#9;clip " vertOverflow=" ellipsis"/>
        </wps:wsp>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let body = parse_shape_text_body(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        assert_eq!(body.wrap.as_deref(), Some("none"));
        assert_eq!(body.horz_overflow.as_deref(), Some("clip"));
        assert_eq!(body.vert_overflow.as_deref(), Some("ellipsis"));
        let absent = roxmltree::Document::parse(
            r#"<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:bodyPr/></wps:wsp>"#,
        )
        .unwrap();
        let body = parse_shape_text_body(
            &StyleMap::default(),
            absent.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        assert_eq!(body.wrap, None);
        assert_eq!(body.horz_overflow, None);
        assert_eq!(body.vert_overflow, None);
    }

    /// An image-only paragraph (empty text) must NOT be dropped — the prior
    /// `extract_simple_paragraph_text` returned None for empty text, which is
    /// exactly why the chart never reached the image pipeline.
    #[test]
    fn extract_simple_paragraph_text_keeps_image_only_paragraph() {
        let xml = r#"<w:p
              xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <w:r><w:drawing><wp:inline>
                <wp:extent cx="1270000" cy="635000"/>
                <a:graphic><a:graphicData><a:blip r:embed="rIdImg"/></a:graphicData></a:graphic>
              </wp:inline></w:drawing></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut media = HashMap::new();
        media.insert("rIdImg".to_string(), "word/media/image1.emf".to_string());

        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &media,
        )
        .expect("image-only paragraph must still yield a block");
        assert_eq!(block.image_path.as_deref(), Some("word/media/image1.emf"));
        assert!(block.text.is_empty());
    }

    /// ECMA-376 §17.7.2 — a text-box run whose `<w:rFonts>` carries only a
    /// `w:hint` (no explicit ascii/eastAsia typeface) inherits the document
    /// default ascii font instead of resolving to None (which the renderer would
    /// draw sans-serif). Mirrors sample-10's English title/abstract blocks, which
    /// must come out as the docDefault Century (a serif).
    #[test]
    fn extract_simple_paragraph_text_inherits_default_ascii_font() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr><w:t>Abstract</w:t></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut theme = ThemeColors::default();
        theme.set_default_run_fonts(Some("Century".to_string()), Some("MS Mincho".to_string()));
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &theme,
            &HashMap::new(),
        )
        .expect("text paragraph yields a block");
        assert_eq!(block.text, "Abstract");
        // Latin-first run with no explicit face → the default ascii font, NOT None.
        assert_eq!(block.font_family.as_deref(), Some("Century"));
    }

    /// ECMA-376 §17.7.2 — a text-box run inherits color from its paragraph
    /// style's run properties, and the block-level fallback follows that run.
    #[test]
    fn extract_simple_paragraph_text_inherits_paragraph_style_run_color() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Red">
                <w:rPr><w:color w:val="FF0000"/></w:rPr>
              </w:style>
            </w:styles>"#,
        );
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Red"/></w:pPr>
                 <w:r><w:t>x</w:t></w:r>
               </w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();

        assert_eq!(block.runs[0].color.as_deref(), Some("ff0000"));
        assert_eq!(block.color.as_deref(), Some("ff0000"));
    }

    /// ECMA-376 §17.7.2 and §17.3.2.29 — a text-box run resolves its
    /// character style on top of the paragraph run-format baseline.
    #[test]
    fn extract_simple_paragraph_text_inherits_character_style_run_color() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="character" w:styleId="Green">
                <w:rPr><w:color w:val="00FF00"/></w:rPr>
              </w:style>
            </w:styles>"#,
        );
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:r><w:rPr><w:rStyle w:val="Green"/></w:rPr><w:t>x</w:t></w:r>
               </w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();

        assert_eq!(block.runs[0].color.as_deref(), Some("00ff00"));
    }

    /// ECMA-376 §17.7.2 — a text-box run with no color inherits the
    /// document's `rPrDefault` color.
    #[test]
    fn extract_simple_paragraph_text_inherits_doc_default_run_color() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:docDefaults><w:rPrDefault><w:rPr>
                <w:color w:val="112233"/>
              </w:rPr></w:rPrDefault></w:docDefaults>
            </w:styles>"#,
        );
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:r><w:t>x</w:t></w:r>
               </w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();

        assert_eq!(block.runs[0].color.as_deref(), Some("112233"));
    }

    /// ECMA-376 §17.7.2 — direct text-box run properties override the
    /// paragraph style's inherited run properties.
    #[test]
    fn extract_simple_paragraph_text_direct_run_color_overrides_paragraph_style() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Red">
                <w:rPr><w:color w:val="FF0000"/></w:rPr>
              </w:style>
            </w:styles>"#,
        );
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Red"/></w:pPr>
                 <w:r><w:rPr><w:color w:val="0000FF"/></w:rPr><w:t>x</w:t></w:r>
               </w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();

        assert_eq!(block.runs[0].color.as_deref(), Some("0000ff"));
    }

    /// ECMA-376 §17.7.2 — a text-box run inherits its font size from the
    /// paragraph style's run properties.
    #[test]
    fn extract_simple_paragraph_text_inherits_paragraph_style_run_size() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Large">
                <w:rPr><w:sz w:val="48"/></w:rPr>
              </w:style>
            </w:styles>"#,
        );
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Large"/></w:pPr>
                 <w:r><w:t>x</w:t></w:r>
               </w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();

        assert_eq!(block.runs[0].font_size_pt, 24.0);
    }

    /// ECMA-376 §17.7.2 — a text-box run inherits bold from the paragraph
    /// style's run properties.
    #[test]
    fn extract_simple_paragraph_text_inherits_paragraph_style_run_bold() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Bold">
                <w:rPr><w:b/></w:rPr>
              </w:style>
            </w:styles>"#,
        );
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Bold"/></w:pPr>
                 <w:r><w:t>x</w:t></w:r>
               </w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();

        assert!(block.runs[0].bold);
    }

    /// ECMA-376 §17.7.2 and §17.3.2.6 — direct `auto` color breaks
    /// inheritance of a concrete paragraph-style color.
    #[test]
    fn extract_simple_paragraph_text_auto_run_color_breaks_style_inheritance() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Red">
                <w:rPr><w:color w:val="FF0000"/></w:rPr>
              </w:style>
            </w:styles>"#,
        );
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Red"/></w:pPr>
                 <w:r><w:rPr><w:color w:val="auto"/></w:rPr><w:t>x</w:t></w:r>
               </w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();

        assert_eq!(block.runs[0].color, None);
    }

    /// ECMA-376 §17.7.2 — a text-box paragraph's alignment resolves through its
    /// paragraph STYLE, not just a direct `<w:jc>`. sample-13's "Journal
    /// homepage" line is centered ONLY via its style (mJournalHomePageLink →
    /// jc=center); a direct jc still overrides the style.
    #[test]
    fn extract_simple_paragraph_text_alignment_from_style() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Centered"><w:pPr><w:jc w:val="center"/></w:pPr></w:style>
            </w:styles>"#,
        );
        let parse_block = |xml: &str| {
            let doc = roxmltree::Document::parse(xml).unwrap();
            extract_simple_paragraph_text(
                &styles,
                doc.root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .unwrap()
        };
        // Style-only alignment ⇒ center (was dropped to "left" before the fix).
        let centered = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Centered"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(centered.alignment, "center");
        // Direct jc overrides the style.
        let overridden = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Centered"/><w:jc w:val="right"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(overridden.alignment, "right");
    }

    /// ECMA-376 §17.3.1.33 — a text-box paragraph surfaces its own
    /// spaceBefore/After (twips→pt) so the renderer can offset the text inside
    /// the box (sample-13's homepage line carries `w:before="1000"` = 50 pt).
    #[test]
    fn extract_simple_paragraph_text_surfaces_spacing() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:pPr><w:spacing w:before="1000" w:after="180"/></w:pPr>
              <w:r><w:t>x</w:t></w:r></w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();
        assert!((block.space_before - 50.0).abs() < 1e-6);
        assert!((block.space_after - 9.0).abs() < 1e-6);
    }

    /// A text-box paragraph with NO direct `<w:spacing>` inherits space
    /// before/after from its style chain (§17.3.1.33 + docDefaults), the same
    /// way indent resolves. Per attribute: a direct value overrides the style;
    /// an absent one falls through to the style. (Regression: sample-6's txbx
    /// paragraphs had no direct spacing, so the 3-line box lost the inter-
    /// paragraph gaps Word applies and its clipped 3rd line stayed visible.)
    #[test]
    fn extract_simple_paragraph_text_inherits_style_spacing() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Spaced">
                <w:pPr><w:spacing w:before="240" w:after="120"/></w:pPr>
              </w:style>
            </w:styles>"#,
        );
        // No direct spacing → both inherit from the style (240 tw = 12 pt, 120 tw = 6 pt).
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Spaced"/></w:pPr>
                 <w:r><w:t>x</w:t></w:r></w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();
        assert!((block.space_before - 12.0).abs() < 1e-6);
        assert!((block.space_after - 6.0).abs() < 1e-6);

        // A direct `after` overrides the style per-attribute; `before` (absent
        // on the direct spacing) still inherits.
        let doc2 = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Spaced"/><w:spacing w:after="360"/></w:pPr>
                 <w:r><w:t>x</w:t></w:r></w:p>"#,
        )
        .unwrap();
        let block2 = extract_simple_paragraph_text(
            &styles,
            doc2.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();
        assert!((block2.space_before - 12.0).abs() < 1e-6);
        assert!((block2.space_after - 18.0).abs() < 1e-6);
    }

    /// ECMA-376 §17.3.1.9 — a text-box paragraph surfaces its resolved
    /// `contextualSpacing` toggle AND its style id so the renderer can group
    /// adjacent same-style paragraphs and drop the inter-paragraph gap (the body
    /// path already does this via `contextual_spacing`/`style_id`; the text-box
    /// path previously dropped both, so a `<w:contextualSpacing/>` ListParagraph
    /// list kept the docDefault `after=160` gap that clipped its trailing line —
    /// sample-32). Direct `<w:contextualSpacing/>` wins; an absent one inherits
    /// from the paragraph style; a style id is exposed for grouping.
    #[test]
    fn extract_simple_paragraph_text_surfaces_contextual_spacing_and_style_id() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="ListParagraph">
                <w:name w:val="List Paragraph"/>
                <w:pPr><w:contextualSpacing/><w:spacing w:after="160"/></w:pPr>
              </w:style>
              <w:style w:type="paragraph" w:styleId="Plain">
                <w:name w:val="Plain"/>
                <w:pPr><w:spacing w:after="160"/></w:pPr>
              </w:style>
            </w:styles>"#,
        );
        let parse_block = |xml: &str| {
            let doc = roxmltree::Document::parse(xml).unwrap();
            extract_simple_paragraph_text(
                &styles,
                doc.root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .unwrap()
        };

        // (a) The toggle is INHERITED from the paragraph style (no direct one),
        // and the explicit pStyle is exposed as the block's style id.
        let inherited = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="ListParagraph"/></w:pPr>
                 <w:r><w:t>item</w:t></w:r></w:p>"#,
        );
        assert!(
            inherited.contextual_spacing,
            "contextualSpacing must inherit from the paragraph style"
        );
        assert_eq!(inherited.style_id.as_deref(), Some("ListParagraph"));

        // (b) A style WITHOUT contextualSpacing ⇒ false; its id is still exposed.
        let plain = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Plain"/></w:pPr>
                 <w:r><w:t>item</w:t></w:r></w:p>"#,
        );
        assert!(
            !plain.contextual_spacing,
            "a style without contextualSpacing ⇒ false"
        );
        assert_eq!(plain.style_id.as_deref(), Some("Plain"));

        // (c) A DIRECT `<w:contextualSpacing/>` sets the toggle even over a style
        // that lacks it.
        let direct = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Plain"/><w:contextualSpacing/></w:pPr>
                 <w:r><w:t>item</w:t></w:r></w:p>"#,
        );
        assert!(
            direct.contextual_spacing,
            "direct contextualSpacing must win over a style that lacks it"
        );
    }

    /// ECMA-376 §17.3.1.12 — a text-box paragraph surfaces its own `<w:ind>`
    /// left/right/first-line indent (twips→pt). first-line is SIGNED:
    /// `w:firstLine` is positive, `w:hanging` is negative. Absent ⇒ all 0.
    #[test]
    fn extract_simple_paragraph_text_surfaces_indent() {
        let parse_block = |xml: &str| {
            let doc = roxmltree::Document::parse(xml).unwrap();
            extract_simple_paragraph_text(
                &StyleMap::default(),
                doc.root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .unwrap()
        };
        // left=720 twips = 36 pt, right=360 = 18 pt, hanging=180 = -9 pt (SIGNED).
        let hanging = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:pPr><w:ind w:left="720" w:right="360" w:hanging="180"/></w:pPr>
                  <w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert!((hanging.indent_left - 36.0).abs() < 1e-6);
        assert!((hanging.indent_right - 18.0).abs() < 1e-6);
        assert!((hanging.indent_first - -9.0).abs() < 1e-6);

        // firstLine is POSITIVE (a positive first-line indent, not a hang).
        let first_line = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:pPr><w:ind w:firstLine="240"/></w:pPr>
                  <w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert!((first_line.indent_first - 12.0).abs() < 1e-6);

        // Absent <w:ind> ⇒ all indents 0.
        let none = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(none.indent_left, 0.0);
        assert_eq!(none.indent_right, 0.0);
        assert_eq!(none.indent_first, 0.0);
    }

    /// ECMA-376 §17.7.2 — a text-box paragraph's indent resolves through the
    /// paragraph STYLE chain, then a DIRECT `<w:ind>` overrides it PER ATTRIBUTE.
    /// Here the style sets left/right/firstLine; the paragraph's direct `<w:ind>`
    /// overrides ONLY left, so the direct left wins while right/firstLine fall to
    /// the style.
    #[test]
    fn extract_simple_paragraph_text_indent_direct_overrides_style_per_attr() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Indented">
                <w:pPr><w:ind w:left="720" w:right="360" w:firstLine="240"/></w:pPr>
              </w:style>
            </w:styles>"#,
        );
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr>
                   <w:pStyle w:val="Indented"/>
                   <w:ind w:left="1440"/>
                 </w:pPr>
                 <w:r><w:t>x</w:t></w:r></w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();
        // Direct left=1440 twips = 72 pt wins over the style's 36 pt.
        assert!((block.indent_left - 72.0).abs() < 1e-6);
        // right/firstLine come from the style (no direct override).
        assert!((block.indent_right - 18.0).abs() < 1e-6);
        assert!((block.indent_first - 12.0).abs() < 1e-6);
    }

    /// A text-box run with NO `<w:rPr>` at all still inherits the document default
    /// ascii font (§17.7.2) rather than leaving font_family None.
    #[test]
    fn extract_simple_paragraph_text_no_rpr_inherits_default_font() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:r><w:t>Index Terms</w:t></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut theme = ThemeColors::default();
        theme.set_default_run_fonts(Some("Century".to_string()), None);
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &theme,
            &HashMap::new(),
        )
        .expect("text paragraph yields a block");
        assert_eq!(block.font_family.as_deref(), Some("Century"));
    }

    /// ECMA-376 §17.3.2.26 — a text-box run resolves the ascii and eastAsia
    /// font axes INDEPENDENTLY so the renderer can pick per character. sample-10's
    /// Japanese title run carries `<w:rFonts w:eastAsia="ＭＳ ゴシック"/>` (a gothic)
    /// with NO ascii face; the eastAsia axis takes the gothic while the ascii axis
    /// (used by the embedded digits "11") falls through to the docDefault ascii
    /// "Century" (a serif). Splitting the two axes is what lets Word's serif "11"
    /// inside a gothic CJK title render correctly.
    #[test]
    fn extract_simple_paragraph_text_splits_ascii_and_east_asia_axes() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:r><w:rPr><w:rFonts w:eastAsia="ＭＳ ゴシック"/></w:rPr><w:t>第11回</w:t></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut theme = ThemeColors::default();
        theme.set_default_run_fonts(Some("Century".to_string()), Some("ＭＳ 明朝".to_string()));
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &theme,
            &HashMap::new(),
        )
        .expect("text paragraph yields a block");
        assert_eq!(block.runs.len(), 1);
        // ascii axis: no run ascii face → docDefault ascii "Century" (serif).
        assert_eq!(block.runs[0].font_family.as_deref(), Some("Century"));
        // eastAsia axis: the explicit run eastAsia face wins.
        assert_eq!(
            block.runs[0].font_family_east_asia.as_deref(),
            Some("ＭＳ ゴシック")
        );
    }

    /// The Abstract/English regression guard at the run level: a run with
    /// `<w:rFonts w:hint="eastAsia"/>` and no explicit ascii/eastAsia face resolves
    /// the ascii axis to the docDefault ascii (Century, serif — English stays
    /// serif) and the eastAsia axis to the docDefault eastAsia (ＭＳ 明朝).
    #[test]
    fn extract_simple_paragraph_text_run_axes_fall_to_defaults() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr><w:t>Abstract</w:t></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut theme = ThemeColors::default();
        theme.set_default_run_fonts(Some("Century".to_string()), Some("ＭＳ 明朝".to_string()));
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &theme,
            &HashMap::new(),
        )
        .expect("text paragraph yields a block");
        assert_eq!(block.runs.len(), 1);
        assert_eq!(block.runs[0].font_family.as_deref(), Some("Century"));
        assert_eq!(
            block.runs[0].font_family_east_asia.as_deref(),
            Some("ＭＳ 明朝")
        );
    }

    /// An EXPLICIT eastAsia typeface on the run still wins over the document
    /// default ascii (the fallback only applies when the run sets no face).
    #[test]
    fn extract_simple_paragraph_text_explicit_font_overrides_default() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:r><w:rPr><w:rFonts w:eastAsia="Yu Mincho"/></w:rPr><w:t>本文</w:t></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut theme = ThemeColors::default();
        theme.set_default_run_fonts(Some("Century".to_string()), Some("MS Mincho".to_string()));
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &theme,
            &HashMap::new(),
        )
        .expect("text paragraph yields a block");
        assert_eq!(block.font_family.as_deref(), Some("Yu Mincho"));
    }

    /// With NO document defaults recorded (e.g. a styles-less document), a
    /// face-less run resolves to None exactly as before — no regression.
    #[test]
    fn extract_simple_paragraph_text_no_default_stays_none() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr><w:t>x</w:t></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .expect("text paragraph yields a block");
        assert_eq!(block.font_family, None);
    }

    /// ECMA-376 §17.3.2 — a text-box paragraph with a BOLD label run followed by
    /// a NON-bold body run must preserve each run's formatting in `runs` (the
    /// sample-10 Abstract: "Abstract－ " bold, the body not). The single
    /// block-level fields still come from the first run (bold) for backward
    /// compat, while `runs` carries the per-run bold flags.
    #[test]
    fn extract_simple_paragraph_text_preserves_per_run_bold() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Abstract－ </w:t></w:r>
              <w:r><w:t>This document describes.</w:t></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .expect("text paragraph yields a block");
        // Concatenated text unchanged.
        assert_eq!(block.text, "Abstract－ This document describes.");
        // Single fields from the first (bold) run — backward compat.
        assert!(block.bold);
        // Two runs, each with its own bold flag.
        assert_eq!(block.runs.len(), 2);
        assert_eq!(block.runs[0].text, "Abstract－ ");
        assert!(block.runs[0].bold);
        assert_eq!(block.runs[1].text, "This document describes.");
        assert!(!block.runs[1].bold);
    }

    /// ECMA-376 §17.5.2 — content-control runs inside a text box remain in
    /// document order. This guards the sample-5 cover regression from a183723.
    #[test]
    fn extract_simple_paragraph_text_includes_content_control_runs() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:r><w:t>[</w:t></w:r>
              <w:sdt><w:sdtContent><w:r><w:t>会社名</w:t></w:r></w:sdtContent></w:sdt>
              <w:r><w:t>]</w:t></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .expect("content-control text yields a block");

        assert_eq!(block.text, "[会社名]");
        assert_eq!(
            block
                .runs
                .iter()
                .map(|run| run.text.as_str())
                .collect::<Vec<_>>(),
            vec!["[", "会社名", "]"]
        );
    }

    /// ECMA-376 §17.3.3.25 — ruby inside a legacy VML/text-box paragraph must
    /// remain attached to the rubyBase run. Flattening all descendant `<w:t>`
    /// nodes used to turn `rt` text into visible inline text ("こんごう根号..."),
    /// which is exactly what sample-33 shows on the board-plan title.
    #[test]
    fn extract_simple_paragraph_text_preserves_ruby_runs() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:r><w:ruby>
                <w:rubyPr><w:hps w:val="10"/></w:rubyPr>
                <w:rt><w:r><w:t>こんごう</w:t></w:r></w:rt>
                <w:rubyBase><w:r><w:t>根号</w:t></w:r></w:rubyBase>
              </w:ruby></w:r>
              <w:r><w:t>を含む式の</w:t></w:r>
              <w:r><w:ruby>
                <w:rubyPr><w:hps w:val="10"/></w:rubyPr>
                <w:rt><w:r><w:t>か</w:t></w:r></w:rt>
                <w:rubyBase><w:r><w:t>加</w:t></w:r></w:rubyBase>
              </w:ruby></w:r>
              <w:r><w:ruby>
                <w:rubyPr><w:hps w:val="10"/></w:rubyPr>
                <w:rt><w:r><w:t>げん</w:t></w:r></w:rt>
                <w:rubyBase><w:r><w:t>減</w:t></w:r></w:rubyBase>
              </w:ruby></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .expect("ruby paragraph yields a text block");

        assert_eq!(block.text, "根号を含む式の加減");
        assert_eq!(block.runs[0].text, "根号");
        assert_eq!(
            block.runs[0].ruby.as_ref().map(|r| r.text.as_str()),
            Some("こんごう")
        );
        assert_eq!(
            block.runs[0].ruby.as_ref().map(|r| r.font_size_pt),
            Some(5.0)
        );
        assert_eq!(block.runs[2].text, "加");
        assert_eq!(
            block.runs[2].ruby.as_ref().map(|r| r.text.as_str()),
            Some("か")
        );
        assert_eq!(block.runs[3].text, "減");
        assert_eq!(
            block.runs[3].ruby.as_ref().map(|r| r.text.as_str()),
            Some("げん")
        );
    }

    #[test]
    fn extract_simple_paragraph_text_surfaces_numbering_marker() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr>
              <w:r><w:t>加法、減法の言葉に合った数式を生徒に考えさせる。</w:t></w:r>
            </w:p>"#;
        let numbering = r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:abstractNum w:abstractNumId="3">
                <w:lvl w:ilvl="0">
                  <w:numFmt w:val="bullet"/>
                  <w:lvlText w:val="※"/>
                  <w:lvlJc w:val="left"/>
                  <w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr>
                  <w:rPr><w:rFonts w:ascii="ＭＳ ゴシック" w:eastAsia="ＭＳ ゴシック" w:hAnsi="ＭＳ ゴシック"/></w:rPr>
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="5"><w:abstractNumId w:val="3"/></w:num>
            </w:numbering>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut num_map = NumberingMap::parse(numbering, &HashMap::new());
        let block = super::extract_simple_paragraph_text(
            &StyleMap::default(),
            &mut num_map,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .expect("numbered text-box paragraph yields text");

        assert_eq!(
            block.text,
            "加法、減法の言葉に合った数式を生徒に考えさせる。"
        );
        let numbering = block.numbering.expect("numbering is surfaced");
        assert_eq!(numbering.text, "※");
        assert_eq!(numbering.num_id, 5);
        assert_eq!(numbering.level, 0);
        assert!((block.indent_left - 36.0).abs() < 1e-6);
        assert!((block.indent_first + 36.0).abs() < 1e-6);
    }

    /// ECMA-376 §§17.7.2, 17.7.8.1, 17.9.22 — when a text-box paragraph
    /// directly selects numbering, the authored numbering-level paragraph
    /// properties belong to the final direct-formatting layer. They therefore
    /// override paragraph-style indents, just as they do for body paragraphs.
    #[test]
    fn extract_simple_paragraph_text_direct_numbering_indents_override_style() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Indented">
                <w:pPr><w:ind w:left="840" w:right="360" w:firstLine="240"/></w:pPr>
              </w:style>
            </w:styles>"#,
        );
        let paragraph = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:pPr>
                <w:pStyle w:val="Indented"/>
                <w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>
              </w:pPr>
              <w:r><w:t>Numbered text</w:t></w:r>
            </w:p>"#,
        )
        .unwrap();
        let numbering = r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:abstractNum w:abstractNumId="3">
                <w:lvl w:ilvl="0">
                  <w:numFmt w:val="bullet"/>
                  <w:lvlText w:val="•"/>
                  <w:pPr><w:ind w:left="360" w:right="480" w:hanging="360"/></w:pPr>
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="5"><w:abstractNumId w:val="3"/></w:num>
            </w:numbering>"#;
        let mut num_map = NumberingMap::parse(numbering, &HashMap::new());

        let block = super::extract_simple_paragraph_text(
            &styles,
            &mut num_map,
            paragraph.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .expect("numbered text-box paragraph yields text");

        assert!((block.indent_left - 18.0).abs() < 1e-6);
        assert!((block.indent_right - 24.0).abs() < 1e-6);
        assert!((block.indent_first + 18.0).abs() < 1e-6);
    }

    /// Style-origin numbering is applied before the paragraph style
    /// (§§17.7.2, 17.7.8.1), so the style's own per-axis indents win.
    #[test]
    fn extract_simple_paragraph_text_style_indents_override_style_numbering() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Numbered">
                <w:pPr>
                  <w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>
                  <w:ind w:left="840" w:right="360" w:firstLine="240"/>
                </w:pPr>
              </w:style>
            </w:styles>"#,
        );
        let paragraph = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:pPr><w:pStyle w:val="Numbered"/></w:pPr>
              <w:r><w:t>Numbered text</w:t></w:r>
            </w:p>"#,
        )
        .unwrap();
        let numbering = r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:abstractNum w:abstractNumId="3">
                <w:lvl w:ilvl="0">
                  <w:numFmt w:val="bullet"/>
                  <w:lvlText w:val="•"/>
                  <w:pPr><w:ind w:left="360" w:right="480" w:hanging="360"/></w:pPr>
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="5"><w:abstractNumId w:val="3"/></w:num>
            </w:numbering>"#;
        let mut num_map = NumberingMap::parse(numbering, &HashMap::new());

        let block = super::extract_simple_paragraph_text(
            &styles,
            &mut num_map,
            paragraph.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .expect("numbered text-box paragraph yields text");

        assert!((block.indent_left - 42.0).abs() < 1e-6);
        assert!((block.indent_right - 18.0).abs() < 1e-6);
        assert!((block.indent_first - 12.0).abs() < 1e-6);
    }

    /// A level with no authored `w:ind` carries only the parser's legacy depth
    /// fallback. That fallback must not displace real paragraph-style values,
    /// even when the paragraph selects the numbering directly.
    #[test]
    fn extract_simple_paragraph_text_ignores_unauthored_numbering_indent_fallback() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Indented">
                <w:pPr><w:ind w:left="840" w:firstLine="240"/></w:pPr>
              </w:style>
            </w:styles>"#,
        );
        let paragraph = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:pPr>
                <w:pStyle w:val="Indented"/>
                <w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>
              </w:pPr>
              <w:r><w:t>Numbered text</w:t></w:r>
            </w:p>"#,
        )
        .unwrap();
        let numbering = r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:abstractNum w:abstractNumId="3">
                <w:lvl w:ilvl="0">
                  <w:numFmt w:val="bullet"/>
                  <w:lvlText w:val="•"/>
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="5"><w:abstractNumId w:val="3"/></w:num>
            </w:numbering>"#;
        let mut num_map = NumberingMap::parse(numbering, &HashMap::new());

        let block = super::extract_simple_paragraph_text(
            &styles,
            &mut num_map,
            paragraph.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .expect("numbered text-box paragraph yields text");

        assert!((block.indent_left - 42.0).abs() < 1e-6);
        assert!((block.indent_first - 12.0).abs() < 1e-6);
    }

    #[test]
    fn extract_simple_paragraph_text_includes_inline_omml_radicals() {
        let xml = r#"<w:p
              xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
              <m:oMath>
                <m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>9</m:t></m:r></m:e></m:rad>
                <m:r><m:t>+</m:t></m:r>
                <m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>16</m:t></m:r></m:e></m:rad>
              </m:oMath>
              <w:r><w:t>の計算の仕方を考えよう</w:t></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .expect("math text-box paragraph yields text");

        assert_eq!(block.text, "√9 + √16の計算の仕方を考えよう");
        assert_eq!(block.runs[0].text, "√9 + √16");
    }

    /// A run carrying no text (e.g. a `<w:r>` holding only a `<w:tab/>`) is not
    /// emitted as a run, so an image-only paragraph keeps `runs` empty and the
    /// image path / single-field fallback is unchanged.
    #[test]
    fn extract_simple_paragraph_text_image_only_has_empty_runs() {
        let xml = r#"<w:p
              xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <w:r><w:drawing><wp:inline>
                <wp:extent cx="1270000" cy="635000"/>
                <a:graphic><a:graphicData><a:blip r:embed="rIdImg"/></a:graphicData></a:graphic>
              </wp:inline></w:drawing></w:r>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut media = HashMap::new();
        media.insert("rIdImg".to_string(), "word/media/image1.emf".to_string());
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &media,
        )
        .expect("image-only paragraph must still yield a block");
        assert!(block.runs.is_empty());
        assert_eq!(block.image_path.as_deref(), Some("word/media/image1.emf"));
    }

    /// A paragraph with neither text nor an image still yields None (unchanged).
    #[test]
    fn extract_simple_paragraph_text_drops_empty_paragraph() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:pPr/>
            </w:p>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        assert!(
            extract_simple_paragraph_text(
                &StyleMap::default(),
                doc.root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .is_none(),
            "empty paragraph (no text, no image) is dropped"
        );
    }

    /// ECMA-376 §17.3.1.37 — a text-box paragraph's `<w:tabs>` surfaces on the
    /// `ShapeText` (previously dropped), converted to the SAME `TabStop` the body
    /// paragraph emits (twips→pt, "clear" removed, sorted by position). Absent
    /// `<w:tabs>` ⇒ empty (additive: the field is new, so a tab-less box is
    /// unchanged aside from the empty vec).
    #[test]
    fn extract_simple_paragraph_text_surfaces_tab_stops() {
        let parse_block = |xml: &str| {
            let doc = roxmltree::Document::parse(xml).unwrap();
            extract_simple_paragraph_text(
                &StyleMap::default(),
                doc.root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .unwrap()
        };
        // Two custom stops (unsorted in source) + a "clear" that must be dropped.
        // 2160 twips = 108 pt (right, dot leader); 720 twips = 36 pt (left).
        let block = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:pPr><w:tabs>
                    <w:tab w:val="right" w:pos="2160" w:leader="dot"/>
                    <w:tab w:val="clear" w:pos="1440"/>
                    <w:tab w:val="left" w:pos="720"/>
                  </w:tabs></w:pPr>
                  <w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(block.tab_stops.len(), 2, "clear stop dropped, two remain");
        // Sorted ascending by position: 36 pt (left) then 108 pt (right/dot).
        assert!((block.tab_stops[0].pos - 36.0).abs() < 1e-6);
        assert_eq!(block.tab_stops[0].alignment, "left");
        assert_eq!(block.tab_stops[0].leader, "none");
        assert!((block.tab_stops[1].pos - 108.0).abs() < 1e-6);
        assert_eq!(block.tab_stops[1].alignment, "right");
        assert_eq!(block.tab_stops[1].leader, "dot");

        // Absent <w:tabs> ⇒ empty (the automatic default grid is applied at render).
        let none = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert!(none.tab_stops.is_empty());
    }

    /// ECMA-376 §17.3.3.32 — a `<w:tab/>` inside a text-box run must surface as a
    /// literal `\t` in the block/run text so the line engine can advance to the
    /// next tab stop (or the default-tab grid). The parser previously scanned only
    /// `<w:t>`, so a tab-only run collapsed to nothing and a tabbed course grid
    /// (sample-32: "Course<tab><tab>(0.5)<tab>□") lost its column alignment. The
    /// `\t` must sit in DOCUMENT ORDER between the surrounding text runs.
    #[test]
    fn extract_simple_paragraph_text_surfaces_tab_characters() {
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:r><w:t>Arabic 2250</w:t></w:r>
                 <w:r><w:tab/></w:r>
                 <w:r><w:tab/><w:t>(1.0)</w:t></w:r>
               </w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();
        // Two tabs surface; the mid run interleaves its tab BEFORE its text.
        assert_eq!(block.text, "Arabic 2250\t\t(1.0)");
        // The tab-only run is preserved as its own rich run carrying just "\t"
        // (not dropped as empty), so per-run layout keeps the advance.
        let run_texts: Vec<&str> = block.runs.iter().map(|r| r.text.as_str()).collect();
        assert_eq!(run_texts, vec!["Arabic 2250", "\t", "\t(1.0)"]);
    }

    /// The run-content walk matches `t`/`tab` by WordprocessingML NAMESPACE, not
    /// bare local name: a DrawingML `<a:tab>` (e.g. in an embedded graphic's
    /// `<a:tabLst>`) or `<a:t>` living under the same `<w:r>` must NOT leak into
    /// the paragraph text as a `\t` / text fragment — only §17.3.3.32 `<w:tab/>`
    /// and §17.3.3.31 `<w:t>` are WordprocessingML run content.
    #[test]
    fn extract_simple_paragraph_text_ignores_foreign_namespace_tab_and_t() {
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <w:r>
                   <w:t>A</w:t>
                   <a:tabLst><a:tab/></a:tabLst>
                   <a:t>ignored</a:t>
                   <w:tab/>
                   <w:t>B</w:t>
                 </w:r>
               </w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &StyleMap::default(),
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();
        assert_eq!(block.text, "A\tB");
    }

    /// ECMA-376 §17.3.1.37 — a text-box paragraph's tab stops resolve through the
    /// paragraph STYLE chain (like indent/spacing) when the paragraph carries no
    /// direct `<w:tabs>`. A direct `<w:tabs>` REPLACES the inherited set (§17.7.2 —
    /// tabs merge as a whole set, mirroring the body's `apply_para`).
    #[test]
    fn extract_simple_paragraph_text_inherits_style_tab_stops() {
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Tabbed">
                <w:pPr><w:tabs><w:tab w:val="center" w:pos="1440"/></w:tabs></w:pPr>
              </w:style>
            </w:styles>"#,
        );
        let doc = roxmltree::Document::parse(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                 <w:pPr><w:pStyle w:val="Tabbed"/></w:pPr>
                 <w:r><w:t>x</w:t></w:r></w:p>"#,
        )
        .unwrap();
        let block = extract_simple_paragraph_text(
            &styles,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .unwrap();
        // 1440 twips = 72 pt, center — inherited from the style (no direct tabs).
        assert_eq!(block.tab_stops.len(), 1);
        assert!((block.tab_stops[0].pos - 72.0).abs() < 1e-6);
        assert_eq!(block.tab_stops[0].alignment, "center");
    }

    /// ECMA-376 §17.3.1.6 — a text-box paragraph's `<w:bidi>` surfaces on the
    /// `ShapeText` as the RTL base-direction flag (previously dropped). Present
    /// (empty element ⇒ on) ⇒ Some(true); `w:val="0"` ⇒ Some(false); absent ⇒
    /// None (unspecified/inherit). The renderer reads the identical field the body
    /// paragraph exposes.
    #[test]
    fn extract_simple_paragraph_text_surfaces_bidi() {
        let parse_block = |xml: &str| {
            let doc = roxmltree::Document::parse(xml).unwrap();
            extract_simple_paragraph_text(
                &StyleMap::default(),
                doc.root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .unwrap()
        };
        let on = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:pPr><w:bidi/></w:pPr>
                  <w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(on.bidi, Some(true), "empty <w:bidi/> ⇒ RTL on");

        let off = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:pPr><w:bidi w:val="0"/></w:pPr>
                  <w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(off.bidi, Some(false), "w:val=0 ⇒ explicitly LTR");

        let absent = parse_block(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(absent.bidi, None, "absent ⇒ unspecified (inherit)");
    }
}

// ECMA-376 CT_TxbxContent is w:EG_BlockLevelElts+, not a paragraph-only
// container. These tests pin the parser-only block wire independently of the
// stable ShapeRun.textBlocks compatibility projection.
#[cfg(test)]
mod txbx_block_wire_tests {
    use super::*;

    fn parse_wps_text_body(
        content: &str,
        media_map: &HashMap<String, String>,
        rel_map: &HashMap<String, String>,
        depth: DepthGuard,
    ) -> ShapeTextBody {
        let xml = format!(
            r#"<wps:wsp
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx>
               </wps:wsp>"#,
        );
        let document = roxmltree::Document::parse(&xml).expect("WPS fixture");
        let mut num_map = NumberingMap::default();
        super::parse_shape_text_body(
            &StyleMap::default(),
            &mut num_map,
            document.root_element(),
            &ThemeColors::default(),
            media_map,
            &ChartMap::default(),
            rel_map,
            depth,
        )
    }

    fn block_content() -> &'static str {
        r#"
          <w:p><w:r><w:t>Before</w:t></w:r></w:p>
          <w:tbl>
            <w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid>
            <w:tr><w:tc>
              <w:p><w:r><w:t>Outer cell</w:t></w:r></w:p>
              <w:tbl>
                <w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>
                <w:tr><w:tc><w:p><w:r><w:t>Nested cell</w:t></w:r></w:p></w:tc></w:tr>
              </w:tbl>
            </w:tc></w:tr>
          </w:tbl>
          <w:altChunk r:id="rIdAlt"/>
          <w:p><w:r><w:t>After</w:t></w:r></w:p>
        "#
    }

    fn assert_complete_wire(shape: &ShapeRun) {
        assert_eq!(
            shape
                .text_blocks
                .iter()
                .map(|block| block.text.as_str())
                .collect::<Vec<_>>(),
            ["Before", "After"],
            "the stable paragraph-only compatibility projection remains intact",
        );

        let json = serde_json::to_value(shape).expect("ShapeRun serializes");
        let blocks = json["textBoxContent"]
            .as_array()
            .expect("parser-only textBoxContent array");
        assert_eq!(
            blocks
                .iter()
                .map(|block| block["type"].as_str().unwrap_or(""))
                .collect::<Vec<_>>(),
            ["paragraph", "table", "unsupportedTextBoxBlock", "paragraph"],
            "authored block order is preserved",
        );
        assert_eq!(blocks[0]["runs"][0]["text"], "Before");
        assert_eq!(
            blocks[1]["rows"][0]["cells"][0]["content"][1]["type"], "table",
            "nested table structure is preserved",
        );
        assert_eq!(
            blocks[1]["rows"][0]["cells"][0]["content"][1]["rows"][0]["cells"][0]["content"][0]
                ["runs"][0]["text"],
            "Nested cell",
        );
        assert_eq!(blocks[2]["qName"], "w:altChunk");
        assert_eq!(blocks[2]["sourcePath"], serde_json::json!([2]));
        assert_eq!(blocks[3]["runs"][0]["text"], "After");
    }

    #[test]
    fn wps_txbx_preserves_complete_ordered_block_wire() {
        let xml = format!(
            r#"<wps:wsp
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>
                   <a:prstGeom prst="rect"/></wps:spPr>
                 <wps:txbx><w:txbxContent>{}</w:txbxContent></wps:txbx>
               </wps:wsp>"#,
            block_content(),
        );
        let doc = roxmltree::Document::parse(&xml).expect("WPS fixture");
        let mut num_map = NumberingMap::default();
        let shape = parse_wsp_shape(
            &StyleMap::default(),
            &mut num_map,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::root(),
            0.0,
            true,
            0.0,
            true,
            &AnchorMeta::default(),
            None,
            None,
            0,
        )
        .expect("WPS shape");
        assert_complete_wire(&shape);
    }

    #[test]
    fn vml_txbx_uses_the_same_complete_block_wire() {
        let xml = format!(
            r##"<w:pict
                  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                  xmlns:v="urn:schemas-microsoft-com:vml">
                  <v:shape id="tb1" type="#_x0000_t202"
                      style="position:relative;width:200pt;height:100pt">
                    <v:textbox><w:txbxContent>{}</w:txbxContent></v:textbox>
                  </v:shape>
                </w:pict>"##,
            block_content(),
        );
        let doc = roxmltree::Document::parse(&xml).expect("VML fixture");
        let mut num_map = NumberingMap::default();
        let shape = parse_vml_pict(
            &StyleMap::default(),
            &mut num_map,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::root(),
        )
        .expect("VML shape");
        assert_complete_wire(&shape);
    }

    #[test]
    fn vml_textbox_vertical_layout_flow_maps_to_rotated_text() {
        let xml = r##"<w:pict
                  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:v="urn:schemas-microsoft-com:vml">
                  <v:shape id="tb1" type="#_x0000_t202"
                      style="position:relative;width:200pt;height:100pt">
                    <v:textbox style="layout-flow:vertical"><w:txbxContent>
                      <w:p><w:r><w:t>日本語文章</w:t></w:r></w:p>
                    </w:txbxContent></v:textbox>
                  </v:shape>
                </w:pict>"##;
        let document = roxmltree::Document::parse(xml).expect("VML fixture");
        let mut num_map = NumberingMap::default();
        let shape = parse_vml_pict(
            &StyleMap::default(),
            &mut num_map,
            document.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::root(),
        )
        .expect("VML shape");

        assert_eq!(shape.text_vert.as_deref(), Some("vert"));
    }

    #[test]
    fn vml_textbox_preserves_authored_physical_edge_insets() {
        let xml = r##"<w:pict
                  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:v="urn:schemas-microsoft-com:vml">
                  <v:shape id="tb1" type="#_x0000_t202"
                      style="position:relative;width:200pt;height:100pt">
                    <v:textbox inset="12mm,5mm,0,"><w:txbxContent>
                      <w:p><w:r><w:t>Inset text</w:t></w:r></w:p>
                    </w:txbxContent></v:textbox>
                  </v:shape>
                </w:pict>"##;
        let document = roxmltree::Document::parse(xml).expect("VML fixture");
        let mut num_map = NumberingMap::default();
        let shape = parse_vml_pict(
            &StyleMap::default(),
            &mut num_map,
            document.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::root(),
        )
        .expect("VML shape");

        assert!((shape.text_inset_l - 12.0 * 72.0 / 25.4).abs() < 1e-9);
        assert!((shape.text_inset_t - 5.0 * 72.0 / 25.4).abs() < 1e-9);
        assert_eq!(shape.text_inset_r, 0.0);
        assert_eq!(
            shape.text_inset_b, 3.6,
            "ECMA-376 Part 4 §19.1.2.22: a missing component uses its default",
        );
    }

    #[test]
    fn vml_textbox_accepts_space_separated_insets() {
        let xml = r##"<v:shape xmlns:v="urn:schemas-microsoft-com:vml">
                    <v:textbox inset="1pt 2pt 3pt 4pt"/>
                  </v:shape>"##;
        let document = roxmltree::Document::parse(xml).expect("VML fixture");
        let shape = document.root_element();
        let text_box = shape
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "textbox");

        assert_eq!(vml_textbox_insets(text_box), [1.0, 2.0, 3.0, 4.0]);
    }

    #[test]
    fn vml_textbox_uses_authored_insets_when_insetmode_is_auto() {
        let xml = r##"<v:shape xmlns:v="urn:schemas-microsoft-com:vml"
                    xmlns:o="urn:schemas-microsoft-com:office:office"
                    o:insetmode="auto">
                    <v:textbox inset="1pt,2pt,3pt,4pt" o:insetmode="auto"/>
                  </v:shape>"##;
        let document = roxmltree::Document::parse(xml).expect("VML fixture");
        let shape = document.root_element();
        let text_box = shape
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "textbox");

        assert_eq!(vml_textbox_insets(text_box), [1.0, 2.0, 3.0, 4.0]);
    }

    #[test]
    fn vml_textbox_accepts_mixed_comma_and_space_separators() {
        let xml = r##"<v:shape xmlns:v="urn:schemas-microsoft-com:vml">
                    <v:textbox inset="1pt 2pt, 3pt,4pt"/>
                  </v:shape>"##;
        let document = roxmltree::Document::parse(xml).expect("VML fixture");
        let shape = document.root_element();
        let text_box = shape
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "textbox");

        assert_eq!(vml_textbox_insets(text_box), [1.0, 2.0, 3.0, 4.0]);
    }

    #[test]
    fn exhausted_depth_retains_an_explicit_container_marker() {
        let body = parse_wps_text_body(
            r#"<w:p><w:r><w:t>Too deep</w:t></w:r></w:p>"#,
            &HashMap::new(),
            &HashMap::new(),
            DepthGuard::with_limit(0),
        );

        assert!(body.legacy_blocks.is_empty());
        assert_eq!(body.content.len(), 1);
        let json = serde_json::to_value(&body.content).expect("wire serializes");
        assert_eq!(json[0]["type"], "unsupportedTextBoxBlock");
        assert_eq!(json[0]["qName"], "w:txbxContent");
        assert_eq!(json[0]["sourcePath"], serde_json::json!([]));
    }

    #[test]
    fn vml_exhausted_depth_uses_the_same_explicit_container_marker() {
        let xml = r##"<w:pict
                  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:v="urn:schemas-microsoft-com:vml">
                  <v:shape id="tb1" type="#_x0000_t202"
                      style="position:relative;width:200pt;height:100pt">
                    <v:textbox><w:txbxContent>
                      <w:p><w:r><w:t>Too deep</w:t></w:r></w:p>
                    </w:txbxContent></v:textbox>
                  </v:shape>
                </w:pict>"##;
        let document = roxmltree::Document::parse(xml).expect("VML fixture");
        let mut num_map = NumberingMap::default();
        let shape = parse_vml_pict(
            &StyleMap::default(),
            &mut num_map,
            document.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::with_limit(0),
        )
        .expect("VML shape");

        let json = serde_json::to_value(shape).expect("shape serializes");
        assert_eq!(json["textBoxContent"][0]["type"], "unsupportedTextBoxBlock");
        assert_eq!(json["textBoxContent"][0]["qName"], "w:txbxContent");
        assert_eq!(
            json["textBoxContent"][0]["sourcePath"],
            serde_json::json!([])
        );
    }

    #[test]
    fn text_box_paragraph_uses_its_part_relationship_and_media_context() {
        let mut media_map = HashMap::new();
        media_map.insert(
            "rIdImage".to_string(),
            "word/header-media/image1.png".to_string(),
        );
        let mut rel_map = HashMap::new();
        rel_map.insert(
            "rIdLink".to_string(),
            "https://example.com/header".to_string(),
        );
        let body = parse_wps_text_body(
            r#"
              <w:p>
                <w:hyperlink r:id="rIdLink"><w:r><w:t>Header link</w:t></w:r></w:hyperlink>
                <w:r><w:drawing><wp:inline>
                  <wp:extent cx="127000" cy="254000"/>
                  <a:graphic><a:graphicData>
                    <a:blip r:embed="rIdImage"/>
                  </a:graphicData></a:graphic>
                </wp:inline></w:drawing></w:r>
              </w:p>
            "#,
            &media_map,
            &rel_map,
            DepthGuard::root(),
        );

        let json = serde_json::to_value(&body.content).expect("wire serializes");
        assert_eq!(json[0]["type"], "paragraph");
        assert_eq!(json[0]["runs"][0]["text"], "Header link");
        assert_eq!(
            json[0]["runs"][0]["hyperlink"],
            "https://example.com/header"
        );
        assert_eq!(json[0]["runs"][1]["type"], "image");
        assert_eq!(
            json[0]["runs"][1]["imagePath"],
            "word/header-media/image1.png"
        );
    }

    #[test]
    fn complete_projection_does_not_change_legacy_or_following_numbering() {
        let numbering = r#"
          <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:abstractNum w:abstractNumId="0">
              <w:lvl w:ilvl="0">
                <w:start w:val="1"/>
                <w:numFmt w:val="decimal"/>
                <w:lvlText w:val="%1."/>
              </w:lvl>
            </w:abstractNum>
            <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
          </w:numbering>
        "#;
        let wsp_xml = r#"
          <wps:wsp
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <wps:txbx><w:txbxContent>
              <w:p>
                <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
                <w:r><w:t>Before table</w:t></w:r>
              </w:p>
              <w:tbl>
                <w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid>
                <w:tr><w:tc><w:p>
                  <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
                  <w:r><w:t>Inside table</w:t></w:r>
                </w:p></w:tc></w:tr>
              </w:tbl>
              <w:p>
                <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
                <w:r><w:t>After table</w:t></w:r>
              </w:p>
            </w:txbxContent></wps:txbx>
          </wps:wsp>
        "#;
        let following_xml = r#"
          <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
            <w:r><w:t>Following</w:t></w:r>
          </w:p>
        "#;
        let wsp_document = roxmltree::Document::parse(wsp_xml).expect("WPS fixture");
        let following_document =
            roxmltree::Document::parse(following_xml).expect("paragraph fixture");
        let mut num_map = NumberingMap::parse(numbering, &HashMap::new());

        let body = super::parse_shape_text_body(
            &StyleMap::default(),
            &mut num_map,
            wsp_document.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::root(),
        );
        let mut field = FieldState::default();
        let following = parse_paragraph(
            following_document.root_element(),
            &StyleMap::default(),
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            None,
            &mut field,
        );

        let wire = serde_json::to_value(&body.content).expect("wire serializes");
        assert_eq!(wire[0]["numbering"]["text"], "1.");
        assert_eq!(
            wire[1]["rows"][0]["cells"][0]["content"][0]["numbering"]["text"],
            "2.",
        );
        assert_eq!(wire[2]["numbering"]["text"], "3.");
        assert_eq!(
            body.legacy_blocks
                .iter()
                .map(|block| {
                    block
                        .numbering
                        .as_ref()
                        .map(|numbering| numbering.text.as_str())
                })
                .collect::<Vec<_>>(),
            [Some("1."), Some("2.")],
            "the stable projection must ignore newly acquired table content exactly as before",
        );
        assert_eq!(
            following
                .numbering
                .as_ref()
                .map(|numbering| numbering.text.as_str()),
            Some("3."),
            "newly acquired but not yet rendered table content must not change following output",
        );
    }

    #[test]
    fn vml_text_path_content_does_not_advance_suppressed_legacy_numbering() {
        let numbering = r#"
          <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:abstractNum w:abstractNumId="0">
              <w:lvl w:ilvl="0">
                <w:start w:val="1"/>
                <w:numFmt w:val="decimal"/>
                <w:lvlText w:val="%1."/>
              </w:lvl>
            </w:abstractNum>
            <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
          </w:numbering>
        "#;
        let pict_xml = r##"
          <w:pict
            xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml">
            <v:shape id="wordart" style="width:200pt;height:100pt">
              <v:path textpathok="t"/>
              <v:textpath on="t" string="WordArt"/>
              <v:textbox><w:txbxContent>
                <w:p>
                  <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
                  <w:r><w:t>Suppressed body</w:t></w:r>
                </w:p>
              </w:txbxContent></v:textbox>
            </v:shape>
          </w:pict>
        "##;
        let following_xml = r#"
          <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
            <w:r><w:t>Following</w:t></w:r>
          </w:p>
        "#;
        let pict_document = roxmltree::Document::parse(pict_xml).expect("VML fixture");
        let following_document =
            roxmltree::Document::parse(following_xml).expect("paragraph fixture");
        let mut num_map = NumberingMap::parse(numbering, &HashMap::new());

        let shape = parse_vml_pict(
            &StyleMap::default(),
            &mut num_map,
            pict_document.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::root(),
        )
        .expect("VML shape");
        let mut field = FieldState::default();
        let following = parse_paragraph(
            following_document.root_element(),
            &StyleMap::default(),
            &mut num_map,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            None,
            &mut field,
        );

        assert!(shape.text_path.is_some());
        assert!(shape.text_blocks.is_empty());
        let wire = serde_json::to_value(&shape.text_box_content).expect("wire serializes");
        assert_eq!(wire[0]["numbering"]["text"], "1.");
        assert_eq!(
            following
                .numbering
                .as_ref()
                .map(|numbering| numbering.text.as_str()),
            Some("1."),
            "suppressed pre-B2 textPath body content must not consume live numbering",
        );
    }
}

#[cfg(test)]
mod ruby_tab_tests {
    use super::*;
    use crate::xml_util::W_NS;

    /// Reduce a `<w:p>` (text-box paragraph) to its `ShapeText` via the shape
    /// text path (`extract_simple_paragraph_text` → `collect_run_node`).
    fn parse_shape_para(body: &str) -> Option<ShapeText> {
        let xml = format!(r#"<w:p xmlns:w="{ns}">{body}</w:p>"#, ns = W_NS);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        let media: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        extract_simple_paragraph_text(&style_map, &mut num_map, doc.root_element(), &theme, &media)
    }

    #[test]
    fn shape_ruby_surfaces_hps_raise_and_omits_it_when_absent() {
        let parse = |ruby_pr: &str| {
            parse_shape_para(&format!(
                r#"<w:r><w:ruby>
                    <w:rubyPr><w:hps w:val="15"/>{ruby_pr}</w:rubyPr>
                    <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
                    <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
                  </w:ruby></w:r>"#
            ))
            .expect("text-box paragraph yields a ShapeText block")
        };

        let with_raise = parse(r#"<w:hpsRaise w:val="30"/>"#);
        let annotation = with_raise.runs[0].ruby.as_ref().expect("ruby annotation");
        assert_eq!(
            annotation.font_size_pt, 7.5,
            "w:hps is stored in half-points"
        );
        assert_eq!(annotation.hps_raise_pt, Some(15.0));
        assert_eq!(
            serde_json::to_value(annotation).unwrap()["hpsRaisePt"],
            serde_json::json!(15.0),
        );

        let without_raise = parse("");
        let annotation = without_raise.runs[0]
            .ruby
            .as_ref()
            .expect("ruby annotation");
        assert_eq!(annotation.hps_raise_pt, None);
        assert!(
            serde_json::to_value(annotation)
                .unwrap()
                .get("hpsRaisePt")
                .is_none(),
            "absent w:hpsRaise must remain distinguishable from zero",
        );

        let universal = parse_shape_para(
            r#"<w:r><w:ruby>
              <w:rubyPr><w:hps w:val="12pt"/><w:hpsRaise w:val="3.6mm"/></w:rubyPr>
              <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
              <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
            </w:ruby></w:r>"#,
        )
        .expect("text-box paragraph yields a ShapeText block");
        let annotation = universal.runs[0].ruby.as_ref().expect("ruby annotation");
        assert_eq!(annotation.font_size_pt, 12.0);
        assert!(
            (annotation.hps_raise_pt.expect("universal hpsRaise") - 72.0 * 3.6 / 25.4).abs() < 1e-9
        );

        for invalid in ["-0", "-0pt", "1.5", "1e2", "+12pt"] {
            let invalid_shape = parse_shape_para(&format!(
                r#"<w:r><w:ruby>
                  <w:rubyPr>
                    <w:hps w:val="{invalid}"/><w:hpsRaise w:val="{invalid}"/>
                  </w:rubyPr>
                  <w:rt><w:r><w:t>かん</w:t></w:r></w:rt>
                  <w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase>
                </w:ruby></w:r>"#
            ))
            .expect("text-box paragraph yields a ShapeText block");
            let annotation = invalid_shape.runs[0]
                .ruby
                .as_ref()
                .expect("ruby annotation");
            assert_eq!(
                annotation.font_size_pt, 5.0,
                "{invalid:?} must use the text-box ruby size fallback"
            );
            assert_eq!(
                annotation.hps_raise_pt, None,
                "{invalid:?} must not become a text-box ruby raise"
            );
        }
    }

    /// ECMA-376 §17.3.3.25 (`w:ruby`) + §17.3.3.32 (`w:tab`) — a `<w:tab/>` inside
    /// a rubyBase run must survive the TEXT-BOX parse path (issue #1012). Word GT
    /// (`sample-59.pdf`) honors the in-base tab as a real tab, so the shape path
    /// must mirror the body path (`parse_run_inner`): base `漢<tab>字` becomes the
    /// run sequence [漢(ruby), \t, 字], with the ruby annotation riding the FIRST
    /// (pre-tab) piece only.
    #[test]
    fn ruby_base_internal_tab_is_preserved_in_textbox_path() {
        let st = parse_shape_para(
            r#"<w:r><w:ruby>
                <w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="12"/></w:rubyPr>
                <w:rt><w:r><w:t>かんじ</w:t></w:r></w:rt>
                <w:rubyBase><w:r><w:t xml:space="preserve">漢</w:t><w:tab/><w:t xml:space="preserve">字</w:t></w:r></w:rubyBase>
              </w:ruby></w:r>"#,
        )
        .expect("text-box paragraph yields a ShapeText block");

        let texts: Vec<&str> = st.runs.iter().map(|r| r.text.as_str()).collect();
        assert_eq!(
            texts,
            vec!["漢", "\t", "字"],
            "in-base <w:tab/> is preserved and splits the base like the body path",
        );
        assert_eq!(
            st.runs[0].ruby.as_ref().map(|r| r.text.as_str()),
            Some("かんじ"),
            "ruby annotation rides the first (pre-tab) base piece",
        );
        assert!(st.runs[1].ruby.is_none(), "the tab piece carries no ruby");
        assert!(
            st.runs[2].ruby.is_none(),
            "the post-tab piece carries no ruby"
        );
    }

    /// A rubyBase WITHOUT an internal tab is unchanged: one run carrying the whole
    /// base text with the ruby attached (no spurious split).
    #[test]
    fn ruby_base_without_tab_is_a_single_run() {
        let st = parse_shape_para(
            r#"<w:r><w:ruby>
                <w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="12"/></w:rubyPr>
                <w:rt><w:r><w:t>かんじ</w:t></w:r></w:rt>
                <w:rubyBase><w:r><w:t xml:space="preserve">漢字</w:t></w:r></w:rubyBase>
              </w:ruby></w:r>"#,
        )
        .expect("text-box paragraph yields a ShapeText block");

        let texts: Vec<&str> = st.runs.iter().map(|r| r.text.as_str()).collect();
        assert_eq!(texts, vec!["漢字"], "no tab ⇒ no split");
        assert_eq!(
            st.runs[0].ruby.as_ref().map(|r| r.text.as_str()),
            Some("かんじ"),
        );
    }

    /// Consecutive `<w:tab/>` in the base each survive as their own `\t` piece
    /// (`split('\t')` keeps the empty middle part, which is skipped, but the tab
    /// pieces between parts are still emitted) — parity with the body path, which
    /// emits one `Text("\t")` per `<w:tab/>`.
    #[test]
    fn ruby_base_consecutive_tabs_each_survive() {
        let st = parse_shape_para(
            r#"<w:r><w:ruby>
                <w:rt><w:r><w:t>かんじ</w:t></w:r></w:rt>
                <w:rubyBase><w:r><w:t xml:space="preserve">漢</w:t><w:tab/><w:tab/><w:t xml:space="preserve">字</w:t></w:r></w:rubyBase>
              </w:ruby></w:r>"#,
        )
        .expect("text-box paragraph yields a ShapeText block");
        let texts: Vec<&str> = st.runs.iter().map(|r| r.text.as_str()).collect();
        assert_eq!(texts, vec!["漢", "\t", "\t", "字"], "both tabs preserved");
        assert_eq!(
            st.runs[0].ruby.as_ref().map(|r| r.text.as_str()),
            Some("かんじ"),
            "ruby rides the first (pre-tab) glyph",
        );
        assert!(st.runs[1..].iter().all(|r| r.ruby.is_none()));
    }

    /// A base that OPENS with a tab attaches the ruby to that first (tab) piece —
    /// exactly what the body path does, since its `<w:tab/>` is a `Text("\t")` run
    /// and the ruby attaches to the first `DocRun::Text`. Locks the two paths to
    /// the same edge-case behavior (the annotation is not silently relocated onto
    /// the post-tab glyph in the shape path).
    #[test]
    fn ruby_base_leading_tab_matches_body_first_emitted_piece() {
        let st = parse_shape_para(
            r#"<w:r><w:ruby>
                <w:rt><w:r><w:t>かんじ</w:t></w:r></w:rt>
                <w:rubyBase><w:r><w:tab/><w:t xml:space="preserve">字</w:t></w:r></w:rubyBase>
              </w:ruby></w:r>"#,
        )
        .expect("text-box paragraph yields a ShapeText block");
        let texts: Vec<&str> = st.runs.iter().map(|r| r.text.as_str()).collect();
        assert_eq!(
            texts,
            vec!["\t", "字"],
            "leading tab preserved, base not lost"
        );
        assert_eq!(
            st.runs[0].ruby.as_ref().map(|r| r.text.as_str()),
            Some("かんじ"),
            "ruby rides the first EMITTED piece (the tab), mirroring the body path",
        );
        assert!(st.runs[1].ruby.is_none());
    }
}
