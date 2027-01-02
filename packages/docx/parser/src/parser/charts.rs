//! Chart parts: loading them and resolving their colours.
use super::*;

/// Story-local chart models and resource capability facts. Keeping these
/// together prevents header/footer rIds from borrowing body relationships.
#[derive(Default)]
pub(super) struct ChartMap {
    models: HashMap<String, Arc<ooxml_common::chart::ChartModel>>,
    pub(super) renderable_chartex_rids: Rc<HashSet<String>>,
    source_part: String,
    limit_reporter: Option<ooxml_common::package_session::PackageLimitReporter>,
    drawing_ordinal: std::cell::Cell<usize>,
}

impl std::ops::Deref for ChartMap {
    type Target = HashMap<String, Arc<ooxml_common::chart::ChartModel>>;
    fn deref(&self) -> &Self::Target {
        &self.models
    }
}

impl std::ops::DerefMut for ChartMap {
    fn deref_mut(&mut self) -> &mut Self::Target {
        &mut self.models
    }
}

impl ChartMap {
    pub(super) fn clone_for_drawing(
        &self,
        rid: &str,
    ) -> Option<Arc<ooxml_common::chart::ChartModel>> {
        let chart = self.models.get(rid)?;
        if self.renderable_chartex_rids.contains(rid) {
            // Each drawing is charged for a copy of its own: the parser holds
            // one model, but the serialized document repeats it.
            let ordinal = self.drawing_ordinal.get();
            self.drawing_ordinal.set(ordinal.saturating_add(1));
            if let Some(reporter) = self.limit_reporter.as_ref() {
                let site = format!("drawing:{ordinal}");
                reporter
                    .retain_instance(
                        ooxml_common::resource::HardResourceLimitKind::ChartexAllocationBytes,
                        &self.source_part,
                        &site,
                        ooxml_common::resource::HARD_MAX_CHARTEX_ALLOCATION_BYTES,
                        ooxml_common::chart::cloned_heap_bytes(&**chart),
                    )
                    .ok()?;
            }
        }
        Some(Arc::clone(chart))
    }
}

/// Build a map of rId → parsed [`ChartModel`] for every document relationship
/// whose Type is the DrawingML chart relationship (ECMA-376 §21.2). The chart
/// part (`word/charts/chartN.xml`) is read now, parsed through the shared
/// [`parse_docx_chart`] (with a [`DocxColorResolver`] over the document theme),
/// and stored under the SAME rId a `<c:chart r:id>` inside a `<w:drawing>`
/// references — so the drawing parse resolves its chart with a single map
/// lookup, exactly like `media_map` does for blips. Relationships that don't
/// resolve to a readable, parseable chart part are dropped (the drawing then
/// retains the authored extent and emits the existing unavailable-resource
/// diagnostic through the drawing dispatcher).
pub(super) fn load_chart_map(
    zip: &mut Zip,
    relationships: &BTreeMap<String, RelTarget>,
    source_part: &str,
    theme: &ThemeColors,
) -> ChartMap {
    // ECMA-376 Part 1 §14.2.1 and [MS-ODRAWXML] §2.1.5 identify
    // chart parts by relationship type. OPC targets may name any valid part;
    // neither a charts directory nor an .xml suffix is required.
    let limit_reporter = zip
        .operation()
        .and_then(|operation| operation.limit_reporter())
        .ok();
    let mut chart_map = ChartMap {
        source_part: source_part.to_owned(),
        limit_reporter: limit_reporter.clone(),
        ..ChartMap::default()
    };
    for (rid, relationship) in relationships {
        if !matches!(
            relationship.relationship_type.as_deref(),
            Some(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
                    | "http://purl.oclc.org/ooxml/officeDocument/relationships/chart"
            )
        ) && relationship.relationship_type.as_deref() != Some(CHARTEX_REL)
        {
            continue;
        }
        // Use the stored ZIP item name (§6.2.2.3 equivalence); an absent part
        // is dropped exactly like an unreadable one.
        let Some(path) = relationship
            .resolve_part(source_part)
            .and_then(|path| zip.entry_name(&path))
        else {
            continue;
        };
        let Ok(xml) = read_zip_string(zip, &path) else {
            continue;
        };
        // A chartEx part reads its title font size from the associated
        // chartStyle sidecar (`styleN.xml`), reached via the chart part's OWN
        // rels (`word/charts/_rels/chartN.xml.rels`,
        // Office 2011 / MS-ODRAWXML 2012 `chartStyle`). Resolve+read it best-effort;
        // legacy `<c:>` charts ignore it (their title size is inline).
        let related_parts = ooxml_common::chart::load_chart_related_parts(
            |part| read_zip_string(zip, part).ok(),
            &path,
        );
        // CT_BaseStylesOverride replaces present schemes for this chart only;
        // preserve the document's theme and the other charts' inherited values.
        let local_theme = related_parts.theme_override_xml.as_deref().map(|xml| {
            let mut local_theme = theme.clone();
            let schemes = ooxml_common::theme::ThemeOverride::parse(xml);
            let replacement = ThemeColors::parse(xml);
            if schemes.colors.is_some() {
                local_theme.map = replacement.map;
            }
            if schemes.fonts.is_some() {
                local_theme.fonts = replacement.fonts;
                local_theme.script_fonts = replacement.script_fonts;
            }
            if let Some(format) = schemes.format {
                // Override matrices cannot borrow parent-theme rIds (§14.2.8).
                local_theme.chart_images = Default::default();
                local_theme.format_scheme = format;
                local_theme.format_scheme_present = true;
            }
            local_theme
        });
        let theme = local_theme.as_ref().unwrap_or(theme);
        let image_resolver = ooxml_common::chart::ChartImageResolverChain::new(
            &related_parts.image_relationships,
            &theme.chart_images,
        );
        let user_shapes_xml = parse_guarded(&xml).ok().and_then(|chart_doc| {
            ooxml_common::chart::load_chart_user_shapes_xml(
                |part| read_zip_string(zip, part).ok(),
                &path,
                &chart_doc,
            )
        });
        let Some(reporter) = limit_reporter.as_ref() else {
            continue;
        };
        let mut exact_chartex_root = false;
        if let Some(mut chart) = parse_docx_chart_with_provenance(
            &xml,
            related_parts.style_xml.as_deref(),
            related_parts.color_style_xml.as_deref(),
            theme,
            &image_resolver,
            &mut exact_chartex_root,
            Some(reporter),
            // ChartMap is a parse-time lookup, not a model retained by the
            // returned document. `clone_for_drawing` charges each drawing.
            None,
            Some(ooxml_common::chart::omitted_chart_switches(|part| {
                read_zip_string(zip, part).ok()
            })),
        ) {
            if let (Some(user_shapes_xml), Ok(chart_doc)) =
                (user_shapes_xml.as_deref(), parse_guarded(&xml))
            {
                if let Ok(user_shapes_doc) = parse_guarded(user_shapes_xml) {
                    let resolver = DocxColorResolver { theme };
                    let text_boxes = ooxml_common::chart::parse_chart_user_shapes_for_chart(
                        chart_doc.root_element(),
                        user_shapes_doc.root_element(),
                        &resolver,
                    );
                    if !text_boxes.is_empty() {
                        chart.chart_text_boxes = Some(text_boxes);
                    }
                }
            }
            // [MS-ODRAWXML] §2.1.5: ChartEx is a separate part/relationship family.
            // Reuse the already inflated XML and successful ChartEx parse; no
            // prescan, extra ZIP read, or part-name guess enters the verdict.
            if relationship.relationship_type.as_deref() == Some(CHARTEX_REL)
                && relationship.mode == TargetMode::Internal
                && exact_chartex_root
            {
                Rc::make_mut(&mut chart_map.renderable_chartex_rids).insert(rid.clone());
            }
            chart_map.insert(rid.clone(), Arc::new(chart));
        }
    }
    chart_map
}

/// `ooxml_common::chart::ColorResolver` implementation backed by the document
/// theme. Modeled on pptx's `PptxColorResolver` / xlsx's `XlsxColorResolver`:
/// the shared [`ooxml_common::chart::parse_chart_part`] delegates every
/// `<a:solidFill>` / theme-font / default-accent lookup here so a docx chart
/// resolves colours the SAME Word way body shapes do (via
/// [`resolve_color_element`], which routes through the shared DrawingML colour
/// grammar with `TintMode::WordLiteral`).
pub(super) struct DocxColorResolver<'a> {
    pub(super) theme: &'a ThemeColors,
}

impl ooxml_common::chart::ColorResolver for DocxColorResolver<'_> {
    fn resolve_solid_fill(&self, node: roxmltree::Node<'_, '_>) -> Option<String> {
        // The chart passes the `<a:solidFill>` element itself; its child is the
        // color node — exactly the container `resolve_color_element` expects.
        resolve_color_element(node, self.theme)
    }

    fn resolve_scheme_color(&self, name: &str) -> Option<String> {
        // Numeric classic styles are materialized through the same DrawingML
        // theme matrix as linked chart styles. Expose arbitrary scheme slots
        // here as the PPTX/XLSX adapters already do; `resolve_series_accent`
        // alone is insufficient for Table 2/3 tx/bg and shaded colors.
        self.theme.resolve(name)
    }

    /// Chart shape fills (marker / dPt / errBars `<c:spPr>` / `<a:ln>`) sit one
    /// level below their container and want the FULL DrawingML grammar. The
    /// default trait impl finds the direct-child `<a:solidFill>` and delegates
    /// to `resolve_solid_fill`, which already applies the full grammar for
    /// docx — so no override is needed (mirrors pptx).
    fn theme_major_font_latin(&self) -> Option<String> {
        self.theme.theme_font("major", "latin")
    }

    fn theme_minor_font_latin(&self) -> Option<String> {
        self.theme.theme_font("minor", "latin")
    }

    /// Default series fill when a series carries no explicit `<c:spPr>` fill:
    /// Office cycles the six theme accents, `accent[(idx % 6) + 1]`
    /// (ECMA-376 §21.2.2.84). Word draws charts with this accent palette exactly
    /// like Excel/PowerPoint, so — unlike pptx, whose renderer owns a default
    /// palette — the docx resolver supplies the resolved accent hex here.
    fn resolve_series_accent(&self, idx: usize) -> Option<String> {
        let slot = format!("accent{}", (idx % 6) + 1);
        self.theme.resolve(&slot)
    }

    fn theme_format_scheme(&self) -> Option<&ooxml_common::theme::ThemeFormatScheme> {
        self.theme
            .format_scheme_present
            .then_some(&self.theme.format_scheme)
    }

    fn office_dark_text_contrast_applies(&self, style: u8) -> bool {
        (41..=48).contains(&style)
    }

    fn office_dark_title_contrast_applies(&self, style: u8) -> bool {
        (41..=48).contains(&style)
    }
}

/// Parse a `word/charts/chartN.xml` part into the shared [`ChartModel`].
/// Dispatches on the root element's namespace: a legacy DrawingML chart
/// (`<c:chartSpace>`, ECMA-376 §21.2) goes through
/// [`ooxml_common::chart::parse_chart_part`]; a modern chartEx part
/// (`<cx:chartSpace>`, Microsoft 2014 chartex extension — waterfall,
/// boxWhisker, treemap, sunburst, …) goes through
/// [`ooxml_common::chart::parse_chartex_part`]. Both roots share the local
/// name `chartSpace`, so the namespace URI (not the tag name) is the only
/// reliable signal — the same "chartex" substring check pptx's
/// `shape.rs`/`chart.rs` use on the `<a:graphicData>` `uri` attribute, applied
/// here to the chart part's own root namespace instead (the part itself
/// carries the same URI declaration). Theme colours/fonts resolve through
/// [`DocxColorResolver`] either way. `None` when the XML is malformed or holds
/// no recognized chart type.
#[cfg(test)]
pub(super) fn parse_docx_chart(
    chart_xml: &str,
    style_xml: Option<&str>,
    theme: &ThemeColors,
) -> Option<ooxml_common::chart::ChartModel> {
    parse_docx_chart_with_style_parts(chart_xml, style_xml, None, theme)
}

#[cfg(test)]
fn parse_docx_chart_with_style_parts(
    chart_xml: &str,
    style_xml: Option<&str>,
    color_style_xml: Option<&str>,
    theme: &ThemeColors,
) -> Option<ooxml_common::chart::ChartModel> {
    let images = ooxml_common::chart::ChartImageRelationships::default();
    parse_docx_chart_with_style_parts_and_images(
        chart_xml,
        style_xml,
        color_style_xml,
        theme,
        &images,
    )
}

#[cfg(test)]
fn parse_docx_chart_with_style_parts_and_images(
    chart_xml: &str,
    style_xml: Option<&str>,
    color_style_xml: Option<&str>,
    theme: &ThemeColors,
    image_resolver: &dyn ooxml_common::chart::ChartImageResolver,
) -> Option<ooxml_common::chart::ChartModel> {
    parse_docx_chart_with_provenance(
        chart_xml,
        style_xml,
        color_style_xml,
        theme,
        image_resolver,
        &mut false,
        None,
        None,
        None,
    )
}

#[allow(clippy::too_many_arguments)]
fn parse_docx_chart_with_provenance(
    chart_xml: &str,
    style_xml: Option<&str>,
    color_style_xml: Option<&str>,
    theme: &ThemeColors,
    image_resolver: &dyn ooxml_common::chart::ChartImageResolver,
    exact_chartex_root: &mut bool,
    limit_reporter: Option<&ooxml_common::package_session::PackageLimitReporter>,
    retention_key: Option<ooxml_common::chart::ChartRetentionKey<'_>>,
    omitted_switches: Option<bool>,
) -> Option<ooxml_common::chart::ChartModel> {
    let doc = parse_guarded(chart_xml).ok()?;
    let root = doc.root_element();
    *exact_chartex_root = root.tag_name().namespace() == Some(CHARTEX_NS);
    let resolver = DocxColorResolver { theme };
    let is_chartex = root
        .tag_name()
        .namespace()
        .is_some_and(|ns| ns.contains("chartex") || ns.contains("chartEx"));
    if is_chartex {
        // chartEx (waterfall/boxWhisker/…) reads its title font size from the
        // associated chartStyle part when the `<cx:title>` itself carries none.
        ooxml_common::chart::parse_chartex_part(
            root,
            &ooxml_common::chart::ChartParseContext {
                host: ooxml_common::chart::ChartHost::Word,
                limit_reporter,
                retention_key,
                ..ooxml_common::chart::ChartParseContext::new(
                    &resolver,
                    style_xml,
                    color_style_xml,
                    Some(image_resolver),
                    None,
                )
            },
        )
    } else {
        let mut chart = ooxml_common::chart::parse_chart_part(
            root,
            &ooxml_common::chart::ChartParseContext {
                omitted_switches,
                ..ooxml_common::chart::ChartParseContext::new(
                    &resolver,
                    style_xml,
                    color_style_xml,
                    Some(image_resolver),
                    None,
                )
            },
        )?;
        apply_word_classic_chart_space_frame(&mut chart);
        Some(chart)
    }
}

#[cfg(test)]
mod chart_part_tests {
    use super::*;
    use std::io::Cursor;

    #[test]
    fn word_chart_host_style_scope_varies_the_sets_of_seven_points() {
        let theme = ThemeColors::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Test"><a:dk1><a:srgbClr val="111111"/></a:dk1><a:lt1><a:srgbClr val="FEFEFE"/></a:lt1><a:accent1><a:srgbClr val="808080"/></a:accent1></a:clrScheme><a:fmtScheme name="Test"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst></a:fmtScheme></a:themeElements></a:theme>"#,
        );
        let points = (0..7)
            .map(|index| format!(r#"<c:pt idx="{index}"><c:v>1</c:v></c:pt>"#))
            .collect::<String>();
        let parse = |style: u8| {
            let xml = format!(
                r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <c:style val="{style}"/><c:chart><c:plotArea><c:pieChart><c:varyColors val="1"/>
                    <c:ser><c:idx val="0"/><c:order val="0"/>
                      <c:dPt><c:idx val="5"/><c:spPr><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln></c:spPr></c:dPt>
                      <c:val><c:numLit><c:ptCount val="7"/>{points}</c:numLit></c:val>
                    </c:ser>
                  </c:pieChart></c:plotArea></c:chart>
                </c:chartSpace>"#,
            );
            parse_docx_chart(&xml, None, &theme).expect("Word chart")
        };
        let chart = parse(2);
        let role = &chart
            .classic_varying_point_chart_style_roles
            .as_ref()
            .expect("point-domain numeric roles")["dataPoint"];
        let colors = role
            .fill_colors
            .as_ref()
            .unwrap_or_else(|| panic!("point palette: {role:?}"));
        // Seven points take two sets: 24 % darker, then 23 % lighter.
        assert_eq!(colors[0].as_deref(), Some("717171"));
        assert_eq!(colors[6].as_deref(), Some("A9A9A9"));
        // Direct point paint stays separate from the automatic palette so
        // the renderer can preserve its precedence at either host boundary.
        assert_eq!(
            chart.series[0]
                .data_point_colors
                .as_ref()
                .expect("direct point color")[5]
                .as_deref(),
            Some("ABCDEF"),
        );
        let point = chart.series[0]
            .data_point_overrides
            .as_ref()
            .expect("point formatting")
            .iter()
            .find(|point| point.idx == 5)
            .expect("formatted point");
        assert_eq!(point.line_color.as_deref(), Some("123456"));
        for (style, expected) in [(40, "111111"), (41, "FEFEFE"), (48, "FEFEFE")] {
            let chart = parse(style);
            assert_eq!(
                chart
                    .classic_chart_style_roles
                    .as_ref()
                    .expect("numeric roles")["categoryAxis"]
                    .font_color
                    .as_deref(),
                Some(expected),
                "style {style}",
            );
        }
    }

    /// ECMA-376 §21.2 — `parse_docx_chart` resolves a `word/charts/chartN.xml`
    /// part through the shared `parse_chart_part` + `DocxColorResolver`: the
    /// chart type, categories and single series come out of the caches, and a
    /// series with no explicit `<c:spPr>` fill picks up the theme accent1 the
    /// resolver supplies (Word's accent-cycling default palette).
    #[test]
    fn parse_docx_chart_resolves_bar_series_accent() {
        let theme = ThemeColors::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <a:themeElements><a:clrScheme name="Office">
                   <a:dk1><a:srgbClr val="000000"/></a:dk1>
                   <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                   <a:dk2><a:srgbClr val="44546A"/></a:dk2>
                   <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
                   <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
                   <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
                   <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
                   <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
                   <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
                   <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
                   <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
                   <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
                 </a:clrScheme><a:fmtScheme name="Office">
                   <a:fillStyleLst>
                     <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                     <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                     <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                   </a:fillStyleLst>
                   <a:lnStyleLst>
                     <a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
                     <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
                     <a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
                   </a:lnStyleLst>
                   <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
                 </a:fmtScheme></a:themeElements>
               </a:theme>"#,
        );
        // Bar chart, one series with NO <c:spPr> fill so the accent default applies.
        let chart_xml = r#"<c:chartSpace
            xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <c:style val="35"/>
          <c:chart><c:plotArea><c:barChart>
            <c:barDir val="col"/><c:grouping val="clustered"/>
            <c:ser>
              <c:idx val="0"/><c:order val="0"/>
              <c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>
                <c:ptCount val="1"/><c:pt idx="0"><c:v>Revenue</c:v></c:pt>
              </c:strCache></c:strRef></c:tx>
              <c:cat><c:strRef><c:f>Sheet1!$A$2:$A$3</c:f><c:strCache>
                <c:ptCount val="2"/>
                <c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt>
              </c:strCache></c:strRef></c:cat>
              <c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache>
                <c:ptCount val="2"/>
                <c:pt idx="0"><c:v>120</c:v></c:pt><c:pt idx="1"><c:v>145</c:v></c:pt>
              </c:numCache></c:numRef></c:val>
            </c:ser>
            <c:axId val="1"/><c:axId val="2"/>
          </c:barChart></c:plotArea></c:chart>
        </c:chartSpace>"#;
        let chart = parse_docx_chart(chart_xml, None, &theme).expect("chart must parse");
        assert_eq!(chart.chart_type, "clusteredBar");
        assert_eq!(chart.categories, vec!["Q1".to_string(), "Q2".to_string()]);
        assert_eq!(chart.series.len(), 1);
        assert_eq!(chart.series[0].name, "Revenue");
        // Series 0 with no explicit fill resolves to accent1 (the resolver's
        // accent-cycling default, hex without '#').
        assert_eq!(
            chart.series[0].color.as_deref().map(str::to_uppercase),
            Some("4472C4".to_string()),
            "series 0 default fill must be theme accent1"
        );
        assert_eq!(
            chart.classic_chart_style_roles.as_ref().unwrap()["plotArea"]
                .fill_colors
                .as_deref(),
            Some(&[Some("4472C4".to_string())][..]),
            "style 35 plotArea must resolve its Table 3 accent1 fill"
        );
    }

    #[test]
    fn word_classic_chart_space_frame_tracks_style_boundary_and_defaults() {
        // Numeric chart styles resolve through the document's actual theme
        // matrix. Keep this fixture theme-backed: an absent optional theme is
        // intentionally represented by unresolved semantic paint, not by an
        // invented hard-coded Office palette.
        let theme = ThemeColors::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>
              <a:clrScheme name="Office">
                <a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                <a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
                <a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
                <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
                <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>
                <a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
              </a:clrScheme>
              <a:fmtScheme name="Office"><a:fillStyleLst>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
              </a:fillStyleLst><a:lnStyleLst>
                <a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
                <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
                <a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
              </a:lnStyleLst><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>
            </a:themeElements></a:theme>"#,
        );
        let chart_xml = |style: Option<u8>, rounded: Option<bool>| {
            let style = style
                .map(|value| format!(r#"<c:style val="{value}"/>"#))
                .unwrap_or_default();
            let rounded = rounded
                .map(|value| format!(r#"<c:roundedCorners val="{}"/>"#, u8::from(value)))
                .unwrap_or_default();
            format!(
                r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
                  {style}{rounded}<c:chart><c:plotArea><c:lineChart>
                    <c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/>
                    <c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat>
                    <c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val>
                  </c:ser></c:lineChart></c:plotArea></c:chart>
                </c:chartSpace>"#
            )
        };

        for style in [1, 40, 41, 48] {
            let chart = parse_docx_chart(&chart_xml(Some(style), None), None, &theme)
                .expect("classic chart must parse");
            assert_eq!(chart.rounded_corners, Some(true), "style {style}");
            let frame = chart
                .classic_chart_style_roles
                .as_ref()
                .and_then(|roles| roles.get("chartArea"))
                .expect("implicit chartArea frame");
            if style <= 40 {
                assert_eq!(frame.fill_paint_authored, Some(true), "style {style}");
                assert_eq!(frame.fill_hidden, Some(true), "style {style}");
                assert_eq!(
                    frame.line_colors.as_deref(),
                    Some(&[Some("898989".to_string())][..]),
                    "style {style}"
                );
                assert_eq!(frame.line_width_emu, Some(6_350), "style {style}");
                assert_ne!(frame.line_hidden, Some(true), "style {style}");
            } else {
                assert_ne!(frame.fill_hidden, Some(true), "style {style}");
                assert_eq!(frame.line_hidden, Some(true), "style {style}");
                assert!(frame.line_colors.is_none(), "style {style}");
            }
        }

        let omitted = parse_docx_chart(&chart_xml(None, None), None, &theme)
            .expect("chart with omitted style must parse");
        let omitted_frame = &omitted.classic_chart_style_roles.as_ref().unwrap()["chartArea"];
        assert_eq!(omitted_frame.line_width_emu, Some(6_350));
        assert_eq!(
            omitted_frame.line_colors.as_deref(),
            Some(&[Some("898989".to_string())][..])
        );

        let square = parse_docx_chart(&chart_xml(Some(2), Some(false)), None, &theme)
            .expect("chart with explicit square corners must parse");
        assert_eq!(square.rounded_corners, Some(false));
    }

    #[test]
    fn word_classic_chart_space_frame_preserves_linked_chart_area_role() {
        let theme = ThemeColors::default();
        let chart_xml = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:style val="2"/><c:chart><c:plotArea><c:lineChart>
            <c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/>
            <c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat>
            <c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val>
          </c:ser></c:lineChart></c:plotArea></c:chart>
        </c:chartSpace>"#;
        let style_xml = r#"<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <cs:chartArea><cs:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></cs:spPr></cs:chartArea>
        </cs:chartStyle>"#;

        let chart = parse_docx_chart(chart_xml, Some(style_xml), &theme)
            .expect("classic chart with linked style must parse");
        let frame = &chart.chart_style_roles.as_ref().unwrap()["chartArea"];
        assert_eq!(frame.line_width_emu, Some(25_400));
        assert_eq!(
            frame.line_colors.as_deref(),
            Some(&[Some("FF0000".to_string())][..])
        );
    }

    /// CH14 — `parse_docx_chart` dispatches on the chart part's root
    /// namespace: a `<cx:chartSpace>` (Microsoft 2014 chartex extension) goes
    /// through `parse_chartex_part`, not `parse_chart_part`. Before this, every
    /// chartEx part silently returned `None` because `parse_chart_part` never
    /// finds a `c:barChart`/`c:lineChart`/etc. element and short-circuits to
    /// nothing draws. The chart type comes out as the raw `cx:series
    /// layoutId` string ("boxWhisker" here, matching sample-24's box-and-
    /// whisker chart), which the core renderer currently draws as a labeled
    /// placeholder box until CH15 adds a real box-whisker renderer.
    #[test]
    fn parse_docx_chart_dispatches_chartex_to_parse_chartex_part() {
        let theme = ThemeColors::default();
        let chartex_xml = r#"<cx:chartSpace
            xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <cx:chartData>
            <cx:data id="0">
              <cx:strDim type="cat">
                <cx:lvl ptCount="3">
                  <cx:pt idx="0">Category 1</cx:pt>
                  <cx:pt idx="1">Category 2</cx:pt>
                  <cx:pt idx="2">Category 3</cx:pt>
                </cx:lvl>
              </cx:strDim>
              <cx:numDim type="val">
                <cx:lvl ptCount="3">
                  <cx:pt idx="0">-7</cx:pt>
                  <cx:pt idx="1">36</cx:pt>
                  <cx:pt idx="2">14</cx:pt>
                </cx:lvl>
              </cx:numDim>
            </cx:data>
          </cx:chartData>
          <cx:chart>
            <cx:plotArea>
              <cx:plotAreaRegion>
                <cx:series layoutId="boxWhisker"/>
              </cx:plotAreaRegion>
            </cx:plotArea>
          </cx:chart>
        </cx:chartSpace>"#;
        let chart = parse_docx_chart(chartex_xml, None, &theme).expect("chartex part must parse");
        assert_eq!(chart.chart_type, "boxWhisker");
        assert_eq!(
            chart.categories,
            vec![
                "Category 1".to_string(),
                "Category 2".to_string(),
                "Category 3".to_string()
            ]
        );
        assert_eq!(chart.series.len(), 1);
        assert_eq!(chart.rounded_corners, None);
        assert!(
            chart
                .chart_style_roles
                .as_ref()
                .is_none_or(|roles| !roles.contains_key("chartArea")),
            "classic-chart frame fallback must not leak into ChartEx"
        );
    }

    /// The Word adapter must pass `ChartHost::Word`, which follows PowerPoint's
    /// documented policy: every clustered column is retained and the unowned
    /// Pareto line keeps its percentage axis (the host-neutral default does
    /// not, and Excel keeps a single column).
    #[test]
    fn parse_docx_chart_passes_the_word_chartex_host() {
        let xml = r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
          <cx:chartData>
            <cx:data id="0"><cx:strDim type="cat"><cx:lvl ptCount="2"><cx:pt idx="0">A</cx:pt><cx:pt idx="1">B</cx:pt></cx:lvl></cx:strDim><cx:numDim type="val"><cx:lvl ptCount="2"><cx:pt idx="0">3</cx:pt><cx:pt idx="1">5</cx:pt></cx:lvl></cx:numDim></cx:data>
            <cx:data id="1"><cx:strDim type="cat"><cx:lvl ptCount="2"><cx:pt idx="0">X</cx:pt><cx:pt idx="1">Y</cx:pt></cx:lvl></cx:strDim><cx:numDim type="val"><cx:lvl ptCount="2"><cx:pt idx="0">8</cx:pt><cx:pt idx="1">12</cx:pt></cx:lvl></cx:numDim></cx:data>
          </cx:chartData>
          <cx:chart><cx:plotArea><cx:plotAreaRegion>
            <cx:series layoutId="clusteredColumn"><cx:dataId val="0"/></cx:series>
            <cx:series layoutId="clusteredColumn"><cx:dataId val="1"/></cx:series>
            <cx:series layoutId="paretoLine"><cx:dataId val="0"/><cx:axisId val="2"/></cx:series>
          </cx:plotAreaRegion>
            <cx:axis id="0"><cx:catScaling/></cx:axis>
            <cx:axis id="1"><cx:valScaling/></cx:axis>
            <cx:axis id="2"><cx:valScaling min="0" max="1"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>
          </cx:plotArea></cx:chart>
        </cx:chartSpace>"#;
        let chart = parse_docx_chart(xml, None, &ThemeColors::default()).expect("parses");
        let columns = chart
            .series
            .iter()
            .filter(|series| series.series_type.as_deref() != Some("line"))
            .count();
        assert_eq!(columns, 2);
        assert_eq!(chart.chartex_show_unpaired_percentage_axis, Some(true));
    }

    #[test]
    fn docx_package_loads_chartex_style_and_color_sidecars() {
        use std::io::Write;
        use zip::write::SimpleFileOptions;

        let document_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="4000000" cy="3000000"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#;
        let document_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.microsoft.com/office/2014/relationships/chartEx" Target="figures/chartEx.data"/><Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>"#;
        let chart_xml = r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:lvl ptCount="1"><cx:pt idx="0">A</cx:pt></cx:lvl></cx:strDim><cx:numDim type="val"><cx:lvl ptCount="1"><cx:pt idx="0">1</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="boxWhisker"/></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>"#;
        let chart_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdExternalStyle" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="https://example.invalid/style.xml" TargetMode="External"/><Relationship Id="rIdStyle" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style1.xml"/><Relationship Id="rIdColors" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors1.xml"/><Relationship Id="override" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride" Target="../theme/chartOverride.xml"/></Relationships>"#;
        let style_xml = r#"<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cs:dataPoint><cs:fillRef idx="1"><cs:styleClr val="auto"/></cs:fillRef><cs:spPr><a:pattFill prst="diagCross"><a:fgClr><a:schemeClr val="phClr"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill></cs:spPr></cs:dataPoint><cs:dataPointMarker><cs:fillRef idx="1"><cs:styleClr val="auto"/></cs:fillRef></cs:dataPointMarker><cs:dataLabelCallout><cs:defRPr><a:noFill/></cs:defRPr><cs:bodyPr/></cs:dataLabelCallout><cs:trendlineLabel><cs:defRPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></cs:defRPr></cs:trendlineLabel></cs:chartStyle>"#;
        let colors_xml = r#"<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle"><a:schemeClr val="accent1"/></cs:colorStyle>"#;
        let theme_xml = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" name="Theme"><a:themeElements><a:fmtScheme name="Theme"><a:fillStyleLst><a:blipFill><a:blip r:embed="rIdThemeMarker"/><a:stretch/></a:blipFill></a:fillStyleLst><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>"#;

        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut writer);
            let options = SimpleFileOptions::default();
            for (path, xml) in [
                ("word/document.xml", document_xml),
                ("word/_rels/document.xml.rels", document_rels),
                ("word/figures/chartEx.data", chart_xml),
                ("word/figures/_rels/chartEx.data.rels", chart_rels),
                ("word/figures/style1.xml", style_xml),
                (
                    "word/figures/_rels/style1.xml.rels",
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdMarker" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/style-marker.png"/></Relationships>"#,
                ),
                ("word/figures/colors1.xml", colors_xml),
                ("word/theme/theme1.xml", theme_xml),
                (
                    "word/theme/chartOverride.xml",
                    r#"<a:themeOverride xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:clrScheme name="Chart"><a:accent1><a:srgbClr val="336699"/></a:accent1></a:clrScheme></a:themeOverride>"#,
                ),
                (
                    "word/theme/_rels/theme1.xml.rels",
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdThemeMarker" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/theme-marker.png"/></Relationships>"#,
                ),
                ("word/media/theme-marker.png", "png"),
                ("word/media/style-marker.png", "png"),
            ] {
                writer.start_file(path, options).unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
        }

        let document = parse_from_bytes(&bytes).expect("DOCX package parses");
        let chart = document
            .body
            .iter()
            .find_map(|element| match element {
                BodyElement::Paragraph(paragraph) => {
                    paragraph.runs.iter().find_map(|run| match run {
                        DocRun::Chart(chart) => Some(&chart.chart),
                        _ => None,
                    })
                }
                _ => None,
            })
            .expect("ChartEx run");
        assert_eq!(
            chart.chartex_color_palette.as_deref(),
            Some(&[Some("336699".to_string())][..]),
        );
        assert!(matches!(
            chart
                .chartex_data_point_style
                .as_ref()
                .and_then(|style| style.fill_paints.as_ref())
                .and_then(|paints| paints.first())
                .and_then(Option::as_ref),
            Some(ooxml_common::chart::ChartStyleFill::Pattern { fg, bg, preset })
                if fg == "336699" && bg == "FFFFFF" && preset == "diagCross"
        ));
        let roles = chart.chart_style_roles.as_ref().expect("linked role table");
        assert_eq!(roles["dataLabelCallout"].font_hidden, Some(true));
        assert_eq!(roles["dataLabelCallout"].text_body_authored, Some(true));
        assert_eq!(
            roles["trendlineLabel"].font_color.as_deref(),
            Some("112233")
        );
        assert!(matches!(
            roles["dataPointMarker"]
                .fill_paints
                .as_ref()
                .and_then(|paints| paints.first())
                .and_then(Option::as_ref),
            Some(ooxml_common::chart::ChartStyleFill::Image { image_path, .. })
                if image_path == "word/media/theme-marker.png"
        ));
    }

    #[test]
    fn docx_package_of_office_2007_reads_omitted_elements_its_own_way() {
        use std::io::Write;
        use zip::write::SimpleFileOptions;

        let document_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="4000000" cy="3000000"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#;
        let document_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/></Relationships>"#;
        let chart_xml = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>"#;
        let app_xml = r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office Word</Application><AppVersion>12.0000</AppVersion></Properties>"#;
        let read = |office_2007: bool| {
            let mut bytes = Vec::new();
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut writer);
            let mut parts = vec![
                ("word/document.xml", document_xml),
                ("word/_rels/document.xml.rels", document_rels),
                ("word/charts/chart1.xml", chart_xml),
            ];
            if office_2007 {
                parts.push(("docProps/app.xml", app_xml));
            }
            for (path, xml) in parts {
                writer
                    .start_file(path, SimpleFileOptions::default())
                    .unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
            let document = parse_from_bytes(&bytes).expect("DOCX package parses");
            document
                .body
                .iter()
                .find_map(|element| match element {
                    BodyElement::Paragraph(paragraph) => {
                        paragraph.runs.iter().find_map(|run| match run {
                            DocRun::Chart(chart) => Some((
                                chart.chart.date1904,
                                chart.chart.show_data_labels_over_max,
                                chart.chart.series[0].smooth,
                            )),
                            _ => None,
                        })
                    }
                    _ => None,
                })
                .expect("classic chart run")
        };
        assert_eq!(read(false), (true, None, Some(true)));
        assert_eq!(read(true), (false, Some(false), Some(false)));
    }

    #[test]
    fn docx_package_loads_classic_chart_style_roles() {
        use std::io::Write;
        use zip::write::SimpleFileOptions;

        let document_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="4000000" cy="3000000"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#;
        let document_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/></Relationships>"#;
        let chart_xml = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser><c:dropLines/></c:lineChart></c:plotArea></c:chart></c:chartSpace>"#;
        let chart_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyle" Type="http://schemas.microsoft.com/office/2012/relationships/chartStyle" Target="style1.xml"/><Relationship Id="rIdColors" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors1.xml"/></Relationships>"#;
        let style_xml = r#"<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cs:dropLine><cs:spPr><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></cs:spPr></cs:dropLine></cs:chartStyle>"#;
        let colors_xml = r#"<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle"><a:srgbClr val="336699"/></cs:colorStyle>"#;

        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut writer);
            let options = SimpleFileOptions::default();
            for (path, xml) in [
                ("word/document.xml", document_xml),
                ("word/_rels/document.xml.rels", document_rels),
                ("word/charts/chart1.xml", chart_xml),
                ("word/charts/_rels/chart1.xml.rels", chart_rels),
                ("word/charts/style1.xml", style_xml),
                ("word/charts/colors1.xml", colors_xml),
            ] {
                writer.start_file(path, options).unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
        }

        let document = parse_from_bytes(&bytes).expect("DOCX package parses");
        let chart = document
            .body
            .iter()
            .find_map(|element| match element {
                BodyElement::Paragraph(paragraph) => paragraph.runs.iter().find_map(|run| {
                    if let DocRun::Chart(chart) = run {
                        Some(&chart.chart)
                    } else {
                        None
                    }
                }),
                _ => None,
            })
            .expect("classic chart run");
        assert_eq!(
            chart
                .chart_style_roles
                .as_ref()
                .and_then(|roles| roles.get("dropLine"))
                .and_then(|style| style.line_colors.as_ref())
                .and_then(|colors| colors.first())
                .and_then(Option::as_deref),
            Some("336699"),
        );
    }

    #[test]
    fn docx_package_resolves_picture_marker_relationships() {
        use std::io::Write;
        use zip::write::SimpleFileOptions;

        let document_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="4000000" cy="3000000"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#;
        let document_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/></Relationships>"#;
        let chart_xml = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:order val="0"/><c:marker><c:symbol val="picture"/><c:spPr><a:blipFill><a:blip r:embed="rIdMarker"/><a:stretch/></a:blipFill></c:spPr></c:marker><c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>"#;
        let chart_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdMarker" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/marker.png"/></Relationships>"#;

        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut writer);
            let options = SimpleFileOptions::default();
            for (path, content) in [
                ("word/document.xml", document_xml.as_bytes()),
                ("word/_rels/document.xml.rels", document_rels.as_bytes()),
                ("word/charts/chart1.xml", chart_xml.as_bytes()),
                ("word/charts/_rels/chart1.xml.rels", chart_rels.as_bytes()),
                ("word/media/marker.png", b"png".as_slice()),
            ] {
                writer.start_file(path, options).unwrap();
                writer.write_all(content).unwrap();
            }
            writer.finish().unwrap();
        }

        let document = parse_from_bytes(&bytes).expect("DOCX package parses");
        let chart = document
            .body
            .iter()
            .find_map(|element| match element {
                BodyElement::Paragraph(paragraph) => paragraph.runs.iter().find_map(|run| {
                    if let DocRun::Chart(chart) = run {
                        Some(&chart.chart)
                    } else {
                        None
                    }
                }),
                _ => None,
            })
            .expect("classic chart run");
        assert!(matches!(
            chart.series[0].marker_fill_paint.as_ref(),
            Some(ooxml_common::chart::ChartStyleFill::Image { image_path, mime_type, .. })
                if image_path == "word/media/marker.png" && mime_type == "image/png"
        ));
    }
}
