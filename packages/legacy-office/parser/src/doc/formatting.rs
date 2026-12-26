//! Resolve the shared DOC formatting cascade for ordinary OOXML and direct-model
//! projection. [MS-DOC] 2.4.6, STSH/STD, SttbfFfn and FFN apply. Direct-model
//! projection includes bounded table-style conditional color; other conditional
//! formatting and advanced paragraph properties remain gated.

use super::character::{self, Properties};
use super::fkp::{self, Index, Kind};
use super::sprm::{self, Budget, Sprms};
use super::{numbering, paragraph, table, u16_at, unsupported};
use std::collections::{BTreeMap, BTreeSet};
use std::rc::Rc;

mod cnf;
mod direct;
mod font_records;
pub(in crate::doc) use direct::{revision_wire, DirectRuleControlFacts};
use font_records::FontRecords;
mod table_style;
mod tapx;
pub(in crate::doc) use table_style::TableFormattingKey;

/// Table-aware caches trade recomputation for a fixed retained-entry bound.
/// A document can otherwise present the Cartesian product of paragraph and
/// table style IDs even though each individual style table is bounded.
const MAX_TABLE_AWARE_CACHE_ENTRIES: usize = 256;

struct Style<'a> {
    base: usize,
    kind: u16,
    chpx: &'a [u8],
    papx: &'a [u8],
    table: Option<TableStylePropertySets<'a>>,
    language_compatibility: StyleLanguageCompatibility,
}

/// Raw, ordered MS-DOC 2.9.270 StkTableGRLPUPX members. Acquisition is
/// deliberately lossless: interpretation and inheritance are separate slices.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct TableStylePropertySets<'a> {
    tapx: &'a [u8],
    papx: &'a [u8],
    chpx: &'a [u8],
}

#[derive(Clone)]
struct CachedParagraphProperties {
    properties: paragraph::Properties,
    /// True only while the effective alignment still comes from the table
    /// style. A later paragraph-style/direct/list write clears this marker.
    table_alignment: bool,
    /// Absolute indents and tab stop changes of the paragraph style that
    /// selects the list (sprmPIlfo) and of the styles based on it.
    list_style_properties: DirectParagraphProperties,
}

/// Raw MS-DOC 2.9.112 GRFSTD language-compatibility facts. Interpretation is
/// deferred until the _80/modern language precedence is established.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[allow(dead_code)] // Acquired now; consumed by the subsequent language-resolution slice.
pub(in crate::doc) struct StyleLanguageCompatibility {
    f97_lids_set: bool,
    f_copy_lang: bool,
}

#[allow(dead_code)] // Acquired now; consumed by the subsequent resolution slice.
impl StyleLanguageCompatibility {
    pub(in crate::doc) fn compatibility_lids_applied(self) -> bool {
        self.f97_lids_set
    }

    /// `None` represents MS-DOC's requirement to ignore fCopyLang when
    /// f97LidsSet is clear; the raw bit remains retained in this value.
    pub(in crate::doc) fn copy_language(self) -> Option<bool> {
        self.f97_lids_set.then_some(self.f_copy_lang)
    }
}

#[derive(Clone, Debug, Default)]
struct DirectParagraphProperties {
    bidi: Option<bool>,
    alignment: Option<(u16, u8)>,
    absolute_indents: [Option<(u16, i16)>; 6],
    /// The tab stop changes (sprmPChgTabsPapx, sprmPChgTabs) in order.
    tabs: Vec<(u16, Vec<u8>)>,
    /// sprmPIlfo is present or, outside a paragraph style, sprmPIlvl alone: a
    /// paragraph that states only its level selects that level's formatting,
    /// as a direct w:numPr with only w:ilvl does. A style based on the list
    /// style that states only the level keeps the list style's indents.
    selects_list: bool,
}

impl DirectParagraphProperties {
    fn push_absolute_indent(&mut self, value: (u16, i16)) {
        if let Some(index) = self
            .absolute_indents
            .iter()
            .position(|entry| entry.is_some_and(|entry| entry.0 == value.0))
        {
            self.absolute_indents[index..].rotate_left(1);
            self.absolute_indents[5] = None;
        }
        if let Some(slot) = self.absolute_indents.iter_mut().find(|slot| slot.is_none()) {
            *slot = Some(value);
        } else {
            // There are exactly six recognized absolute-indent codes. A full
            // array with no matching code therefore cannot accept another one.
            debug_assert!(false, "absolute-indent code set exceeded its fixed bound");
        }
    }
}

/// MS-DOC 2.9.260 StdfBase istdBase of a style that is based on no style.
const STI_NIL: usize = 0x0fff;

pub struct Formatting<'a> {
    pub characters: Index<'a>,
    paragraphs: Index<'a>,
    fonts: Vec<String>,
    /// Names of the fonts whose FFN states the symbol character set.
    symbol_fonts: Vec<String>,
    /// The default East Asian font of the style sheet (MS-DOC 2.9.274
    /// Stshif ftcFE) states an East Asian character set.
    pub(in crate::doc) east_asian_default_font: bool,
    /// What the font table records about the fonts, for the document model.
    pub(in crate::doc) font_records: FontRecords,
    defaults: Properties,
    styles: Vec<Option<Style<'a>>>,
    /// `settings::Properties::space_of_same_style_in_tables`.
    pub(in crate::doc) space_of_same_style_in_tables: bool,
    paragraph_cache: BTreeMap<(usize, Option<TableFormattingKey>), Properties>,
    paragraph_marker_styles: BTreeMap<usize, Properties>,
    paragraph_layout_cache:
        BTreeMap<(usize, Option<TableFormattingKey>), CachedParagraphProperties>,
    table_style_cache: BTreeMap<usize, Rc<table_style::Profile>>,
    effective_nfib: u16,
    interpret_table_styles: bool,
    data: &'a [u8],
    budget: Budget,
    numbering: numbering::Tables<'a>,
    /// Some property of the kind has no projection. It is left out where it
    /// is met; `direct_model::build` records it.
    pub unsupported_character_properties: bool,
    pub unsupported_paragraph_properties: bool,
    pub unsupported_piece_properties: bool,
    pub missing_tables: bool,
    pub unsupported_table_properties: bool,
    /// The model is the view without markup, in which deleted paragraph marks,
    /// rows, breaks and section ends are resolved
    /// (`direct_model::final_view`), instead of the document as written.
    pub(in crate::doc) final_view: bool,
    /// Whether the projection met such a deletion.
    pub(in crate::doc) structural_deletion: bool,
    /// The model names the character positions of its content
    /// (`docx_model::origins`), as both models of such a document do.
    pub(in crate::doc) names_sources: bool,
    /// No HTML block has margins or borders of its own (see `html_blocks`).
    plain_html_blocks: bool,
    /// MS-DOC 2.5.6 fcSttbfRMark/lcbSttbfRMark: raw SttbfRMark (revision
    /// author names), decoded once, when a revision mark is projected. `None`
    /// records an out-of-range table so documents without revision marks are
    /// unaffected, while a revision mark that needs it still fails.
    revision_authors: direct::RevisionAuthors<'a>,
}

/// What a paragraph takes from its list.
#[derive(Clone, Copy, PartialEq, Eq)]
enum List {
    None,
    Properties,
    Marker,
}

pub(in crate::doc) struct ResolvedParagraph {
    pub(in crate::doc) properties: paragraph::Properties,
    pub(in crate::doc) numbering: Option<(numbering::Reference, Properties)>,
    pub(in crate::doc) paragraph_mark: Option<Properties>,
}

impl<'a> Formatting<'a> {
    #[allow(dead_code)] // Internal producer seam for the next resolution slice.
    pub(in crate::doc) fn style_language_compatibility(
        &self,
        index: usize,
    ) -> Option<StyleLanguageCompatibility> {
        self.styles
            .get(index)
            .and_then(Option::as_ref)
            .map(|style| style.language_compatibility)
    }

    pub fn read(word: &'a [u8], table: &'a [u8], data: &'a [u8]) -> Result<Self, String> {
        let Fonts {
            names: fonts,
            symbol: symbol_fonts,
            east_asian: east_asian_fonts,
            records: font_records,
        } = read_fonts(fkp::table_part(word, table, 0x112)?)?;
        let (defaults, styles) = read_styles(fkp::table_part(word, table, 0xa2)?)?;
        let east_asian_default_font =
            defaults.fonts[1].is_some_and(|font| east_asian_fonts.contains(&font));
        let characters = Index::read(word, table, Kind::Character)?;
        let paragraphs = Index::read(word, table, Kind::Paragraph)?;
        let missing_tables =
            characters.is_empty() || paragraphs.is_empty() || styles.is_empty() || fonts.is_empty();
        Ok(Self {
            characters,
            paragraphs,
            fonts,
            symbol_fonts,
            east_asian_default_font,
            font_records,
            defaults,
            styles,
            space_of_same_style_in_tables: false,
            paragraph_cache: BTreeMap::new(),
            paragraph_marker_styles: BTreeMap::new(),
            paragraph_layout_cache: BTreeMap::new(),
            table_style_cache: BTreeMap::new(),
            effective_nfib: 0x00c1,
            interpret_table_styles: false,
            data,
            budget: Budget::default(),
            numbering: numbering::Tables::read(word, table)?,
            unsupported_character_properties: false,
            unsupported_paragraph_properties: false,
            unsupported_piece_properties: false,
            missing_tables,
            unsupported_table_properties: false,
            final_view: false,
            structural_deletion: false,
            names_sources: false,
            plain_html_blocks: super::html_blocks::are_plain(word, table),
            // FibRgFcLcb97 entry 51 (0x9A + 51 * 8).
            revision_authors: fkp::table_part(word, table, 0x232).ok().into(),
        })
    }

    pub fn paragraph_style(&self, end_fc: usize) -> Result<usize, String> {
        if !self.paragraphs.is_empty() && self.paragraphs.at(end_fc).is_none() {
            return Err(unsupported("Word paragraph mark outside formatting ranges"));
        }
        let (istd, applied) = fkp::paragraph_styles(&self.paragraphs, end_fc)?;
        Ok(match applied {
            Some(applied) if self.is_paragraph_style(applied) => applied,
            None if self.is_paragraph_style(istd) || self.styles.is_empty() => istd,
            // MS-DOC 2.6.2 sprmPIstd: an istd of an empty or nonexistent
            // style, or of a style of a different type, "is equivalent to
            // applying the paragraph and character document default
            // formatting". stiNil has no properties and no base.
            _ => crate::rejection::spec_default(
                "Word paragraph style index references no paragraph style",
                STI_NIL,
            ),
        })
    }

    /// MS-DOC 2.9.260 StdfBase stk 1: a paragraph style.
    fn is_paragraph_style(&self, istd: usize) -> bool {
        matches!(self.styles.get(istd), Some(Some(style)) if style.kind == 1)
    }

    pub(in crate::doc) fn configure_table_styles(
        &mut self,
        effective_nfib: u16,
        interpret_table_styles: bool,
    ) {
        debug_assert!(self.table_style_cache.is_empty());
        self.effective_nfib = effective_nfib;
        self.interpret_table_styles = interpret_table_styles;
    }

    pub(in crate::doc) fn use_raw_table_shading(&self) -> bool {
        self.effective_nfib > 0x00d9 && self.interpret_table_styles
    }

    pub(in crate::doc) fn resolve_table_style_id(&self, selected: Option<usize>) -> Option<usize> {
        let selected = selected?;
        // [MS-DOC] 2.6.3 sprmTIstd: an empty, missing, or wrong-kind style is
        // equivalent to applying istd 0x000B. Absence remains distinct because
        // 2.4.6.6 Part 1 step 6.3 skips table-style formatting when TIstd was
        // never applied. Validation of style 0x000B itself belongs to the later
        // style-property application slice.
        Some(
            self.styles
                .get(selected)
                .and_then(Option::as_ref)
                .filter(|style| style.kind == 3)
                .map_or(0x000b, |_| selected),
        )
    }

    fn resolve_paragraph_with_table(
        &mut self,
        style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<ResolvedParagraph, String> {
        self.resolve_paragraph_cascade(style, table_style, fc, prm, prcs, List::Marker)
    }

    /// Whether a paragraph outside tables starts a page.
    pub(in crate::doc) fn page_break_before(
        &mut self,
        style: usize,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<bool, String> {
        let resolved =
            self.resolve_paragraph_cascade(style, None, fc, prm, prcs, List::Properties)?;
        Ok(resolved.properties.direct_paragraph().page_break_before)
    }

    /// [MS-DOC] 2.4.3 table-grammar input: the effective frame operands of a
    /// row's first-cell first paragraph. Resolution runs before table
    /// segmentation, so it uses the paragraph's own style, direct PAPX, piece
    /// and list level layers in the same order as
    /// [`Self::resolve_paragraph_with_table`], without the table-style layer.
    /// That omission is exact for every admitted model: a table style's
    /// conditional formatting depends on the segmentation being decided, and
    /// table-style frame SPRMs are refused by the table-style profile gate
    /// rather than applied. No marker or run properties are acquired.
    pub(in crate::doc) fn table_row_frame_key(
        &mut self,
        style: usize,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<super::table_structure::FrameKey, String> {
        let resolved =
            self.resolve_paragraph_cascade(style, None, fc, prm, prcs, List::Properties)?;
        Ok(paragraph::NativeFrameFacts::table_row_key(
            resolved.properties.native_frame().as_ref(),
        ))
    }

    fn resolve_paragraph_cascade(
        &mut self,
        style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
        list: List,
    ) -> Result<ResolvedParagraph, String> {
        let key = (style, table_style);
        let cached = if let Some(cached) = self.paragraph_layout_cache.get(&key) {
            cached.clone()
        } else {
            let mut props = paragraph::Properties::default();
            let mut table_alignment = self.apply_table_paragraph_style(&mut props, table_style)?;
            let mut list_style_properties = DirectParagraphProperties::default();
            for id in self.chain(style, 1)? {
                let bytes = self.styles[id].as_ref().expect("validated style").papx;
                let applied = self.apply_paragraph_from(
                    &mut props,
                    bytes,
                    paragraph::FrameOrigin::ParagraphStyle(id),
                )?;
                if applied.alignment.is_some() {
                    table_alignment = false;
                }
                if applied.selects_list {
                    list_style_properties = applied;
                } else if list_style_properties.selects_list {
                    for indent in applied.absolute_indents.into_iter().flatten() {
                        list_style_properties.push_absolute_indent(indent);
                    }
                    list_style_properties.tabs.extend(applied.tabs);
                }
            }
            let cached = CachedParagraphProperties {
                properties: props,
                table_alignment,
                list_style_properties,
            };
            if self.paragraph_layout_cache.len() >= MAX_TABLE_AWARE_CACHE_ENTRIES {
                self.paragraph_layout_cache.clear();
            }
            self.paragraph_layout_cache.insert(key, cached.clone());
            cached
        };
        let mut props = cached.properties;
        let mut table_alignment = cached.table_alignment;
        let list_style_properties = cached.list_style_properties;
        let direct = self
            .paragraphs
            .at(fc)
            .map_or(&[][..], |(_, run)| run.properties);
        let direct = if direct.is_empty() {
            direct
        } else {
            &direct[2..]
        };
        let simple_piece = if prm & 1 == 0 {
            paragraph::prm0(prm)
        } else {
            None
        };
        let appended = if prm & 1 != 0 {
            let bytes = prcs
                .get((prm >> 1) as usize)
                .ok_or_else(|| unsupported("Word piece property index outside CLX"))?;
            let filter = if self.interpret_table_styles {
                sprm::TopLevelFilter::Paragraph
            } else {
                sprm::TopLevelFilter::All
            };
            Some((*bytes, filter))
        } else {
            simple_piece
                .as_ref()
                .map(|bytes| (&bytes[..], sprm::TopLevelFilter::All))
        };
        let direct_properties = self.apply_paragraph_sources(
            &mut props,
            direct,
            appended,
            paragraph::FrameOrigin::Papx { fc },
            paragraph::FrameOrigin::Piece { fc, prm },
        )?;
        if direct_properties.alignment.is_some() {
            table_alignment = false;
        }
        // MS-DOC 2.4.6.3 part 1 step 3: when PlfLfo has no LFO for the iLfo,
        // "the file is invalid and the algorithm ends", so the paragraph takes
        // no list formatting.
        let reference = numbering::Reference::new(props.ilfo, props.ilvl)?;
        let reference = reference
            .filter(|_| list != List::None)
            .filter(|reference| {
                let listed = self.numbering.has_override(reference.index);
                if !listed {
                    crate::rejection::ignored_value(
                        "Word paragraph references a missing list override",
                    );
                }
                listed
            });
        if let Some(reference) = reference {
            let selected = self.numbering.resolve(reference)?;
            let level = *selected.level;
            let linked = selected.list.styles[usize::from(reference.level)];
            let level_origin = paragraph::FrameOrigin::ListLevel {
                instance: reference.index,
                list: selected.instance.list_index,
                level: reference.level,
            };
            let bullet_origin = character::BulletOrigin::ListLevel {
                instance: reference.index,
                list: selected.instance.list_index,
                level: reference.level,
            };
            let original = props.clone();
            props.clear_list_tabs();
            // The level's own properties follow the style/direct/PCD
            // properties (MS-DOC 2.4.6.3 part 3). Word does not apply the
            // paragraph properties of the style a level is linked to
            // (LSTF.rgistdPara), against MS-DOC 2.4.6.6 part 2: PDF output
            // of a DOC saved by Word for Windows, whose list paragraphs have
            // another style, shows none of the linked style's alignment,
            // indents, tabs, shading, keep, page break and spacing.
            if self
                .apply_paragraph_from(&mut props, level.papx, level_origin)?
                .alignment
                .is_some()
            {
                table_alignment = false;
            }
            // MS-DOC 2.4.6.3 describes applying list properties after the
            // paragraph's style/direct properties. Word-produced evidence
            // establishes narrower precedence exceptions for explicitly
            // authored direct bidi and alignment: retain them after list
            // application. This does not alter other paragraph properties or
            // the same properties inherited only through a style.
            if let Some(value) = direct_properties.bidi {
                props.set_bidi(value);
            }
            if let Some((code, value)) = direct_properties.alignment {
                // Reuse the paragraph property's enum/range validation.
                props.apply(code, &[value])?;
                table_alignment = false;
            }
            // Replay only explicitly direct absolute twip indents, after the
            // list and after final direct bidi restoration. The fixed-size
            // capture preserves PAPX→PCD chronology without retaining style,
            // default, relative-nest, or character-unit properties.
            // Word-produced positive-iLfo controls establish this for signed
            // absolute values, explicit zero, and both paragraph directions;
            // this is observed Office precedence, not the literal list-last
            // ordering in MS-DOC 2.4.6.3. No coordinate correction is applied.
            //
            // The indents of a style that itself selects the list win over
            // the level the same way: ECMA-376 Part 1 17.7.2 lets the style's
            // paragraph properties override the numbering of w:numPr in the
            // style. Word for Windows PDF output of one document (61
            // paragraphs, style 408/-204, level 360/-360) shows the style's.
            // Where the paragraph selects the list, the level overrides the
            // style (listed List Paragraph text in many documents).
            if !direct_properties.selects_list {
                for (code, value) in list_style_properties.absolute_indents.into_iter().flatten() {
                    props.apply(code, &value.to_le_bytes())?;
                }
            }
            for (code, value) in direct_properties.absolute_indents.into_iter().flatten() {
                props.apply(code, &value.to_le_bytes())?;
            }
            // Tab stops follow the indents: what the paragraph, or the style
            // that selects the list, deletes and adds holds against the stop
            // of the level, and a list the paragraph selects replaces the
            // list tab (TBD.jc 6) of its style. Word for Windows PDF output
            // starts the text of such items at the indent where the stop of
            // the level is deleted and at the stop where it is not.
            let mut tabs = direct_properties.tabs;
            if !direct_properties.selects_list {
                tabs.splice(..0, list_style_properties.tabs);
            }
            for (code, operand) in &tabs {
                props.apply(*code, operand)?;
            }
            if reference.preserve_indent {
                props.preserve_list_indent(&original);
            }

            if table_alignment && props.is_bidi() {
                // The Office controls establish unconditional table PAPX
                // alignment only for LTR paragraphs. Keep RTL behavior on the
                // pre-existing paragraph/list cascade until separately proven,
                // and record it when TIstd support is broadened later.
                self.unsupported_paragraph_properties = true;
                props.clear_alignment();
            }
            if list != List::Marker {
                return Ok(ResolvedParagraph {
                    properties: props,
                    numbering: None,
                    paragraph_mark: None,
                });
            }

            // The numbered mark's enabled picture bullet has its consumer:
            // the marker projection (see `run_properties_with_table`).
            let paragraph_mark = self.run_properties_cascade(style, table_style, fc, prm, prcs)?;
            let mut marker = paragraph_mark.clone();
            let mut baseline = self.paragraph_base_with_table(style, table_style)?;
            if linked != 0xfff {
                // Resolve the linked style's toggles against its own base
                // chain once, then overlay its explicit visible properties.
                // Reapplying that chain to an already styled mark would
                // invert relative toggles twice and inject a default size.
                let id = usize::from(linked);
                let patch = if let Some(patch) = self.paragraph_marker_styles.get(&id) {
                    patch.clone()
                } else {
                    let mut patch = Properties::sparse();
                    self.apply_style(&mut patch, id, 1)?;
                    self.paragraph_marker_styles.insert(id, patch.clone());
                    patch
                };
                marker.overlay_visible(&patch);
                baseline.overlay_visible(&patch);
            }
            let mut character_style = baseline.clone();
            self.apply_direct(
                &mut marker,
                &mut character_style,
                &baseline,
                level.chpx,
                bullet_origin,
            )?;
            return Ok(ResolvedParagraph {
                properties: props,
                numbering: Some((reference, marker)),
                paragraph_mark: Some(paragraph_mark),
            });
        }
        if table_alignment && props.is_bidi() {
            // See the bounded LTR compatibility note in the numbered branch.
            self.unsupported_paragraph_properties = true;
            props.clear_alignment();
        }
        Ok(ResolvedParagraph {
            properties: props,
            numbering: None,
            paragraph_mark: None,
        })
    }

    /// Apply the validated table-style PAPX alignment established by the
    /// Office controls. This remains narrower than a general interpretation
    /// of the basedOn array wording in MS-DOC 2.4.6.5.
    fn apply_table_paragraph_style(
        &mut self,
        props: &mut paragraph::Properties,
        table_style: Option<TableFormattingKey>,
    ) -> Result<bool, String> {
        let Some(table_style) = table_style else {
            return Ok(false);
        };
        let profile = self.table_style_profile(table_style.selected_style)?;
        // An empty or nonexistent sprmTIstd fallback slot 0x000B (MS-DOC
        // 2.6.3) yields an empty profile, so nothing is applied; the profile
        // build carries the gate for every other unresolved slot.
        // Apply the table-style base before paragraph styles and direct PAPX;
        // the normal property pipeline preserves authored zero and overrides.
        if let Some(before) = profile.paragraph_before {
            props.apply(0xa413, &before.to_le_bytes())?;
        }
        if let Some(after) = profile.paragraph_after {
            props.apply(0xa414, &after.to_le_bytes())?;
        }
        let mut alignment = profile.paragraph_alignment;
        for condition in table_style.matches.into_iter().flatten() {
            if let Some(patch) = profile.conditional_paragraph_alignment.get(&condition) {
                alignment = Some(*patch);
            }
        }
        if let Some(alignment) = alignment {
            alignment.apply(props);
            Ok(true)
        } else {
            Ok(false)
        }
    }

    #[cfg(test)]
    fn apply_paragraph<'b>(
        &mut self,
        props: &mut paragraph::Properties,
        bytes: &'b [u8],
    ) -> Result<DirectParagraphProperties, String>
    where
        'a: 'b,
    {
        self.apply_paragraph_with_filter(props, bytes, sprm::TopLevelFilter::All)
    }

    fn apply_paragraph_from<'b>(
        &mut self,
        props: &mut paragraph::Properties,
        bytes: &'b [u8],
        origin: paragraph::FrameOrigin,
    ) -> Result<DirectParagraphProperties, String>
    where
        'a: 'b,
    {
        self.apply_paragraph_sources(props, bytes, None, origin, origin)
    }

    #[cfg(test)]
    fn apply_paragraph_with_filter<'b>(
        &mut self,
        props: &mut paragraph::Properties,
        bytes: &'b [u8],
        filter: sprm::TopLevelFilter,
    ) -> Result<DirectParagraphProperties, String>
    where
        'a: 'b,
    {
        match filter {
            sprm::TopLevelFilter::All => self.apply_paragraph_sources(
                props,
                bytes,
                None,
                paragraph::FrameOrigin::Decoded,
                paragraph::FrameOrigin::Decoded,
            ),
            sprm::TopLevelFilter::Paragraph => self.apply_paragraph_sources(
                props,
                &[],
                Some((bytes, sprm::TopLevelFilter::Paragraph)),
                paragraph::FrameOrigin::Decoded,
                paragraph::FrameOrigin::Decoded,
            ),
        }
    }

    fn apply_paragraph_sources<'b>(
        &mut self,
        props: &mut paragraph::Properties,
        direct: &'b [u8],
        appended: Option<(&'b [u8], sprm::TopLevelFilter)>,
        origin: paragraph::FrameOrigin,
        piece_origin: paragraph::FrameOrigin,
    ) -> Result<DirectParagraphProperties, String>
    where
        'a: 'b,
    {
        let mut direct_properties = DirectParagraphProperties::default();
        // MS-DOC 2.6.2 sprmPIstd resets the paragraph properties to the
        // style it names; `props` enters as the properties of that style
        // (`Self::paragraph_style` resolves the last sprmPIstd). The state
        // is restored when the last top-level sprmPIstd of the PAPX is met,
        // so only the properties after it apply.
        let mut pending_style_resets = if direct.windows(2).any(|pair| pair == [0x00, 0x46]) {
            let mut count = 0usize;
            let mut sprms = sprm::Sprms::new(direct);
            let mut budget = sprm::Budget::default();
            while let Some((code, _)) = sprms.next(&mut budget)? {
                count += usize::from(code == 0x4600);
            }
            count
        } else {
            0
        };
        let mut style_base = (pending_style_resets != 0).then(|| props.clone());
        let (appended_bytes, filter) = appended
            .map_or((None, sprm::TopLevelFilter::All), |(bytes, filter)| {
                (Some(bytes), filter)
            });
        sprm::paragraph_properties_appended(
            direct,
            appended_bytes,
            self.data,
            &mut self.budget,
            filter,
            |code, operand, _, is_piece| {
                if code == 0x4600 && !is_piece {
                    pending_style_resets = pending_style_resets.saturating_sub(1);
                    if pending_style_resets == 0 {
                        // The paragraph properties that precede the last
                        // sprmPIstd are replaced by the style it names,
                        // the direct overrides captured from them included.
                        *props = style_base.take().unwrap_or_else(|| props.clone());
                        direct_properties = DirectParagraphProperties::default();
                    }
                }
                if (code >> 10) & 7 == 1
                    && !matches!(code, 0x2416 | 0x2417 | 0x6649 | 0x664a | 0x244b | 0x244c)
                    && !(code == 0x6465 && self.plain_html_blocks)
                    && !props.apply(code, operand)?
                {
                    self.unsupported_paragraph_properties = true;
                }
                // MS-DOC 2.6.2 sprmPIstd preserves NumRM; 2.9.338 forbids
                // preserved properties in UpxPapx. Empty history is a safe
                // display no-op only at legal direct/piece/list-level origins,
                // never in a paragraph style.
                if code == 0xc645
                    && matches!(
                        if is_piece { piece_origin } else { origin },
                        paragraph::FrameOrigin::ParagraphStyle(_)
                    )
                {
                    return Err(unsupported(
                        "Word numbering revision is placed in a paragraph style",
                    ));
                }
                props.record_frame_origin(code, if is_piece { piece_origin } else { origin });
                if code == 0x2441 {
                    // Properties::apply validated this Bool8 operand above.
                    direct_properties.bidi = Some(operand[0] == 1);
                } else if code == 0x460b
                    || (code == 0x260a
                        && !matches!(origin, paragraph::FrameOrigin::ParagraphStyle(_)))
                {
                    direct_properties.selects_list = true;
                } else if matches!(code, 0x2403 | 0x2461) {
                    // Properties::apply validated the alignment enum above.
                    direct_properties.alignment = Some((code, operand[0]));
                } else if matches!(code, 0x840e | 0x840f | 0x845d | 0x845e | 0x8411 | 0x8460) {
                    // Properties::apply validated the signed XAS operand above.
                    direct_properties.push_absolute_indent((code, u16_at(operand, 0)? as i16));
                } else if matches!(code, 0xc60d | 0xc615) {
                    direct_properties.tabs.push((code, operand.to_vec()));
                }
                Ok(())
            },
        )?;
        Ok(direct_properties)
    }

    pub(in crate::doc) fn table_properties_native(
        &mut self,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<table::Properties, String> {
        if !self.interpret_table_styles {
            return Err(unsupported(
                "native Word table-style acquisition is not enabled",
            ));
        }
        self.table_properties_with_policy(fc, prm, prcs, true)
    }

    fn table_properties_with_policy(
        &mut self,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
        interpret_table_styles: bool,
    ) -> Result<table::Properties, String> {
        let mut properties = table::Properties::default();
        // MS-DOC 2.4.3: structural flags are direct, never inherited from STSH.
        let direct = self
            .paragraphs
            .at(fc)
            .map_or(&[][..], |(_, r)| r.properties);
        let direct = if direct.is_empty() {
            direct
        } else {
            &direct[2..]
        };
        let simple_piece = if prm & 1 == 0 { table::prm0(prm) } else { None };
        let (piece, piece_filter) = if prm & 1 != 0 {
            (
                Some(
                    *prcs
                        .get((prm >> 1) as usize)
                        .ok_or_else(|| unsupported("Word piece property index outside CLX"))?,
                ),
                if interpret_table_styles {
                    sprm::TopLevelFilter::Paragraph
                } else {
                    sprm::TopLevelFilter::All
                },
            )
        } else if let Some(bytes) = simple_piece.as_ref() {
            (Some(&bytes[..]), sprm::TopLevelFilter::All)
        } else {
            (None, sprm::TopLevelFilter::All)
        };
        let shading_policy = table::TableShadingPolicy {
            effective_nfib: self.effective_nfib,
            interpret_table_styles,
        };
        let mut native_geometry = table::NativeGeometry::default();
        if interpret_table_styles {
            native_geometry.begin_source();
        }
        let mut piece_started = false;
        let mut native_admission = table::NativeAdmission::new(shading_policy.enabled());
        sprm::paragraph_properties_appended(
            direct,
            piece,
            self.data,
            &mut self.budget,
            piece_filter,
            |code, operand, _, _from_piece| {
                if code == 0x7469 && self.plain_html_blocks {
                    // MS-DOC 2.4.3: rows whose sprmTIpgp operands differ are
                    // rows of different tables, whatever the blocks look like.
                    // The default is 0, no block (2.6.3).
                    if operand.iter().all(|&byte| byte == 0) {
                        properties.row.identity.remove(&code);
                    } else {
                        properties.row.identity.insert(code, operand.to_vec());
                    }
                    return Ok(());
                }
                if interpret_table_styles && _from_piece && !piece_started {
                    native_geometry.begin_source();
                    piece_started = true;
                }
                // Piece table SPRMs arrive here only as top-level piece Prls:
                // piece PTableProps/PHugePapx are never followed (see
                // `sprm::paragraph_properties_appended`). Word applies them to
                // the row mark like direct Prls, so the same per-code appliers
                // and admission gates below decide support. A piece TDefTable
                // after a direct chain that set TDxaCol overrides replaced
                // those widths in the one native control observed; geometry
                // keeps that cross-source case gated until it is generalized.
                if interpret_table_styles {
                    native_admission.observe(code);
                    properties.row.reset_row_properties_at_tistd(code);
                }
                if interpret_table_styles
                    && properties.row.apply_native_cant_split(code, operand)?
                {
                    return Ok(());
                }
                if interpret_table_styles
                    && properties.row.apply_style_aware_margins(code, operand)?
                {
                    return Ok(());
                }
                if interpret_table_styles {
                    match properties.row.apply_style_aware_borders(code, operand)? {
                        table::StyleAwareBorderApply::Handled => return Ok(()),
                        table::StyleAwareBorderApply::HandledUnsupported => {
                            self.unsupported_table_properties = true;
                            return Ok(());
                        }
                        table::StyleAwareBorderApply::Unhandled => {}
                    }
                }
                match properties
                    .row
                    .apply_style_aware_shading(code, operand, shading_policy)?
                {
                    table::StyleAwareShadingApply::Handled => return Ok(()),
                    table::StyleAwareShadingApply::HandledUnsupported => {
                        self.unsupported_table_properties = true;
                        return Ok(());
                    }
                    table::StyleAwareShadingApply::Unhandled => {}
                }
                if interpret_table_styles {
                    match native_geometry.apply(&mut properties.row, code, operand)? {
                        table::NativeGeometryApply::Handled => return Ok(()),
                        table::NativeGeometryApply::HandledUnsupported => {
                            self.unsupported_table_properties = true;
                            return Ok(());
                        }
                        table::NativeGeometryApply::Unhandled => {}
                    }
                    match native_admission.apply(&mut properties.row, code, operand)? {
                        table::NativeAdmissionApply::Handled => return Ok(()),
                        table::NativeAdmissionApply::HandledUnsupported => {
                            self.unsupported_table_properties = true;
                            return Ok(());
                        }
                        table::NativeAdmissionApply::Unhandled => {}
                    }
                }
                if !properties.apply(code, operand)? && (code >> 10) & 7 == 5 {
                    self.unsupported_table_properties = true;
                }
                Ok(())
            },
        )?;
        Ok(properties)
    }

    fn chain(&mut self, mut id: usize, kind: u16) -> Result<Vec<usize>, String> {
        let mut result = Vec::new();
        let mut visited = BTreeSet::new();
        while id != 0xfff {
            self.budget.take()?;
            // Explicit resource policy. No recursive stack growth, cycles, or
            // exponentially expanded arrays of inherited property records.
            if result.len() >= 256 {
                return Err(crate::rejection::resource(
                    "Word style inheritance depth limit exceeded",
                ));
            }
            if !visited.insert(id) {
                return Err(unsupported("cyclic or excessive Word style inheritance"));
            }
            let Some(style) = self.styles.get(id).and_then(Option::as_ref) else {
                // Default Paragraph Font (10) is commonly a latent empty style.
                if (id == 10 && kind == 2) || (id == 0 && self.styles.is_empty()) {
                    break;
                }
                return Err(unsupported("Word style index references a missing style"));
            };
            if style.kind != kind {
                return Err(unsupported("Word style inheritance changes style kind"));
            }
            result.push(id);
            id = style.base;
        }
        result.reverse();
        Ok(result)
    }

    fn apply_style(&mut self, props: &mut Properties, id: usize, kind: u16) -> Result<(), String> {
        for id in self.chain(id, kind)? {
            let baseline = props.clone();
            let mut sprms = Sprms::new(self.styles[id].as_ref().expect("validated style").chpx);
            while let Some((code, operand)) = sprms.next(&mut self.budget)? {
                if matches!(code, 0x6887 | 0x4888) {
                    // [MS-DOC] 2.9.336: a style's UpxChpx MUST NOT contain
                    // sprmCPbiIBullet or sprmCPbiGrf. Only styles this run
                    // actually references reach here. The value is kept with
                    // its malformed Style origin: a disabled value leaves the
                    // text bullet, a legal later layer replaces it, and only
                    // an enabled one still winning after the run's cascade is
                    // recorded (see `run_properties_with_table`).
                    props.apply(code, operand, &baseline)?;
                    props.stamp_picture_bullet(code, character::BulletOrigin::Style(id));
                    continue;
                }
                if !props.apply(code, operand, &baseline)? {
                    self.unsupported_character_properties = true;
                }
            }
        }
        Ok(())
    }

    fn paragraph_base(&mut self, id: usize) -> Result<Properties, String> {
        self.paragraph_base_with_table(id, None)
    }

    fn paragraph_base_with_table(
        &mut self,
        id: usize,
        table_style: Option<TableFormattingKey>,
    ) -> Result<Properties, String> {
        let key = (id, table_style);
        if let Some(value) = self.paragraph_cache.get(&key) {
            return Ok(value.clone());
        }
        let mut props = self.defaults.clone();
        self.apply_table_character_style(&mut props, table_style)?;
        self.apply_style(&mut props, id, 1)?;
        if self.paragraph_cache.len() >= MAX_TABLE_AWARE_CACHE_ENTRIES {
            self.paragraph_cache.clear();
        }
        self.paragraph_cache.insert(key, props.clone());
        Ok(props)
    }

    pub fn passive_special_character(
        &mut self,
        style: usize,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<bool, String> {
        Ok(self
            .run_properties(style, fc, prm, prcs)?
            .picture
            .passive_special())
    }

    /// Whether the character is hidden text (sprmCFVanish).
    pub(in crate::doc) fn hidden_character(
        &mut self,
        style: usize,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<bool, String> {
        Ok(self.run_properties(style, fc, prm, prcs)?.hidden())
    }

    fn run_properties(
        &mut self,
        paragraph_style: usize,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<Properties, String> {
        self.run_properties_with_table(paragraph_style, None, fc, prm, prcs)
    }

    fn run_properties_with_table(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<Properties, String> {
        let props = self.run_properties_cascade(paragraph_style, table_style, fc, prm, prcs)?;
        // MS-DOC 2.6.1: a picture bullet is displayed only through a numbered
        // paragraph's marker. A winning enabled fPicBullet on any other
        // character (a text run, or the mark of a paragraph without
        // numbering) has no consumer and is left out.
        if props.picture_bullet().picture_enabled() {
            self.unsupported_character_properties = true;
        }
        Ok(props)
    }

    fn run_properties_cascade(
        &mut self,
        paragraph_style: usize,
        table_style: Option<TableFormattingKey>,
        fc: usize,
        prm: u16,
        prcs: &[&[u8]],
    ) -> Result<Properties, String> {
        let paragraph = self.paragraph_base_with_table(paragraph_style, table_style)?;
        let mut props = paragraph.clone();
        let mut style = paragraph.clone();
        let direct = match self.characters.at(fc) {
            Some((_, run)) => run.properties,
            None if self.characters.is_empty() => &[],
            // MS-DOC 2.4.6.2 calls a character past the last ChpxFkp range
            // invalid. Some writers end the ranges just before the final
            // paragraph mark; that one character has no direct formatting.
            None if self.characters.end() == Some(fc) => {
                crate::rejection::approximated("Word final character without formatting range", ());
                &[]
            }
            None => return Err(unsupported("Word character outside formatting ranges")),
        };
        self.apply_direct(
            &mut props,
            &mut style,
            &paragraph,
            direct,
            character::BulletOrigin::Direct { fc },
        )?;
        let piece = character::BulletOrigin::Piece { fc, prm };
        if prm & 1 != 0 {
            let bytes = prcs
                .get((prm >> 1) as usize)
                .ok_or_else(|| unsupported("Word piece property index outside CLX"))?;
            self.apply_direct(&mut props, &mut style, &paragraph, bytes, piece)?;
        } else if let Some(bytes) = character::prm0(prm) {
            self.apply_direct(&mut props, &mut style, &paragraph, &bytes, piece)?;
        } else if prm != 0 && paragraph::prm0(prm).is_none() && table::prm0(prm).is_none() {
            self.unsupported_piece_properties = true;
        }
        if props.picture_bullet().style_enabled() {
            // A style-placed (MS-DOC 2.9.336) enabled picture bullet that no
            // legal layer replaced is left out as well.
            self.unsupported_character_properties = true;
        }
        Ok(props)
    }

    fn apply_direct(
        &mut self,
        props: &mut Properties,
        style: &mut Properties,
        paragraph: &Properties,
        bytes: &[u8],
        origin: character::BulletOrigin,
    ) -> Result<(), String> {
        let mut sprms = Sprms::new(bytes);
        while let Some((code, operand)) = sprms.next(&mut self.budget)? {
            if (code >> 10) & 7 != 2 {
                continue;
            }
            match code {
                0x4a30 => {
                    let id = u16_at(operand, 0)? as usize;
                    let mut character_style = paragraph.clone();
                    self.apply_style(&mut character_style, id, 2)?;
                    // Reset exceptions survive both the reset and style application.
                    props.reset_to(&character_style, true);
                    *style = character_style;
                }
                0x2a33 => {
                    // MS-DOC 2.6.1 sprmCPlain requires a zero operand. Reset
                    // to the actual paragraph baseline.
                    if operand != [0] {
                        return Err(unsupported("invalid Word plain-character reset operand"));
                    }
                    props.reset_to(paragraph, false);
                    *style = paragraph.clone();
                }
                _ => {
                    if !props.apply(code, operand, style)? {
                        self.unsupported_character_properties = true;
                    }
                    props.stamp_picture_bullet(code, origin);
                }
            }
        }
        Ok(())
    }
}

/// MS-DOC 2.9.82 FFN chs of the symbol character set (SYMBOL_CHARSET).
const SYMBOL_CHARSET: u8 = 2;
/// FFN chs of Japanese, Korean, Simplified and Traditional Chinese.
const EAST_ASIAN_CHARSETS: [u8; 4] = [0x80, 0x81, 0x86, 0x88];

/// The font table (MS-DOC 2.9.286 SttbfFfn).
#[derive(Debug, Default)]
struct Fonts {
    /// The font names; an empty slot names no font.
    names: Vec<String>,
    /// The names of the fonts with the symbol character set.
    symbol: Vec<String>,
    /// The indices of the fonts with an East Asian character set.
    east_asian: Vec<usize>,
    records: FontRecords,
}

fn read_fonts(bytes: &[u8]) -> Result<Fonts, String> {
    if bytes.is_empty() {
        return Ok(Fonts::default());
    }
    let count = u16_at(bytes, 0)? as usize;
    if count > 0x7ff0 || u16_at(bytes, 2)? != 0 {
        return Err(unsupported("invalid Word font table header"));
    }
    let mut offset = 4;
    let mut fonts = Vec::with_capacity(count);
    let mut symbol_fonts = Vec::new();
    let mut east_asian_fonts = Vec::new();
    let mut records = FontRecords::default();
    for index in 0..count {
        let size = *bytes
            .get(offset)
            .ok_or_else(|| unsupported("truncated Word font record"))? as usize;
        offset += 1;
        let font = bytes
            .get(offset..offset + size)
            .ok_or_else(|| unsupported("truncated Word font data"))?;
        let names = font
            .get(39..)
            .ok_or_else(|| unsupported("short Word font data"))?;
        let mut units = ffn_string(names, 0)
            .ok_or_else(|| crate::rejection::corrupt("unterminated Word font name"))?;
        // MS-DOC 2.9.82 FFN: xszFfn MUST hold a name. An empty one takes the
        // xszAlt substitution name when ixchSzAlt declares one; otherwise the
        // slot stays empty. The slot is kept either way so later indices
        // still address their fonts. An empty slot names no font: the run
        // axes that select it stay unset (`direct_font_axes`), and a symbol
        // run in it keeps the run's own fonts (`direct_symbol`).
        if units.is_empty() {
            units = match font[4] {
                0 => {
                    crate::rejection::ignored_value("empty Word font name");
                    units
                }
                alt => crate::rejection::spec_default(
                    "empty Word font name",
                    ffn_string(names, alt.into()).ok_or_else(|| {
                        crate::rejection::corrupt("unterminated Word alternate font name")
                    })?,
                ),
            };
        }
        let name = String::from_utf16(&units)
            .map_err(|_| unsupported("invalid Unicode Word font name"))?;
        if font[3] == SYMBOL_CHARSET && !name.is_empty() {
            symbol_fonts.push(name.clone());
        }
        if EAST_ASIAN_CHARSETS.contains(&font[3]) {
            east_asian_fonts.push(index);
        }
        records.add(&name, font);
        fonts.push(name);
        offset += size;
    }
    records.share_with_alternates();
    Ok(Fonts {
        names: fonts,
        symbol: symbol_fonts,
        east_asian: east_asian_fonts,
        records,
    })
}

/// The NUL-terminated UTF-16LE string that starts at code unit `start` of an
/// FFN name area (MS-DOC 2.9.82 xszFfn, xszAlt), or `None` when no NUL unit
/// ends it inside the area.
fn ffn_string(name: &[u8], start: usize) -> Option<Vec<u16>> {
    let mut units = Vec::new();
    for unit in name.get(start * 2..)?.as_chunks::<2>().0 {
        match u16::from_le_bytes(*unit) {
            0 => return Some(units),
            unit => units.push(unit),
        }
    }
    None
}

fn read_styles(bytes: &[u8]) -> Result<(Properties, Vec<Option<Style<'_>>>), String> {
    let mut defaults = Properties::default();
    if bytes.is_empty() {
        return Ok((defaults, Vec::new()));
    }
    let header_size = u16_at(bytes, 0)? as usize;
    let header = bytes
        .get(2..2 + header_size)
        .filter(|v| v.len() >= 18)
        .ok_or_else(|| unsupported("truncated Word stylesheet header"))?;
    let count = u16_at(header, 0)? as usize;
    let base_size = u16_at(header, 2)? as usize;
    if !(15..4094).contains(&count) || ![10, 18].contains(&base_size) {
        return Err(unsupported("invalid Word stylesheet header"));
    }
    for (slot, field) in [12, 14, 16, 18].iter().enumerate() {
        if *field + 2 <= header.len() {
            let font = u16_at(header, *field)?;
            if font > i16::MAX as u16 {
                return Err(unsupported("negative default Word font index"));
            }
            defaults.fonts[slot] = Some(font as usize);
        }
    }
    let mut offset = 2 + header_size;
    let mut styles = Vec::with_capacity(count);
    for _ in 0..count {
        let size = u16_at(bytes, offset)? as usize;
        if size > i16::MAX as usize {
            return Err(unsupported("negative Word style size"));
        }
        offset += 2;
        let std = bytes
            .get(offset..offset + size)
            .ok_or_else(|| unsupported("truncated Word style definition"))?;
        offset += size + size % 2;
        if size == 0 {
            styles.push(None);
            continue;
        }
        let kind_and_base = u16_at(std, 2)?;
        let kind = kind_and_base & 15;
        let count = (u16_at(std, 4)? & 15) as usize;
        // MS-DOC 2.9.260 StdfBase requires exactly the three ordered
        // StkTableGRLPUPX members for a non-revision-marked table style.
        if kind == 3 && count != 3 {
            return Err(unsupported("invalid Word table style property set count"));
        }
        // MS-DOC 2.9.260 StdfBase: GRFSTD follows the two-byte bchUpe
        // at offset 6, in both accepted STD header sizes.
        let grfstd = u16_at(std, 8)?;
        let language_compatibility = StyleLanguageCompatibility {
            f97_lids_set: grfstd & (1 << 2) != 0,
            f_copy_lang: grfstd & (1 << 3) != 0,
        };
        let name_len = u16_at(std, base_size)? as usize;
        let mut p = base_size + 2 + name_len * 2;
        if u16_at(std, p)? != 0 {
            return Err(unsupported("unterminated Word style name"));
        }
        p += 2;
        let mut chpx = &[][..];
        let mut papx = &[][..];
        let mut table_sets = [None; 3];
        for i in 0..count {
            let n = u16_at(std, p)? as usize;
            p += 2;
            let upx = std
                .get(p..p + n)
                .ok_or_else(|| unsupported("truncated Word style properties"))?;
            // Other sets include paragraph/table properties and old revision
            // formatting. Never apply those as current character properties.
            if (kind == 1 && i == 1) || (kind == 2 && i == 0) {
                chpx = upx;
            }
            if kind == 1 && i == 0 {
                papx = upx
                    .get(2..)
                    .ok_or_else(|| unsupported("missing Word style paragraph index"))?;
            }
            // A table style has exactly three property sets (checked above).
            if let Some(set) = table_sets.get_mut(i).filter(|_| kind == 3) {
                *set = Some(upx);
            }
            p += n + n % 2;
        }
        let table = (kind == 3).then(|| TableStylePropertySets {
            tapx: table_sets[0].expect("validated table style property set count"),
            papx: table_sets[1].expect("validated table style property set count"),
            chpx: table_sets[2].expect("validated table style property set count"),
        });
        styles.push(Some(Style {
            base: (kind_and_base >> 4) as usize,
            kind,
            chpx,
            papx,
            table,
            language_compatibility,
        }));
    }
    Ok((defaults, styles))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::doc::table_style_condition;
    use docx_model::DocParagraph;

    #[test]
    fn reads_font_names_after_ffn_metadata_not_as_latin1() {
        let mut bytes = vec![1, 0, 0, 0];
        let mut font = vec![0; 39];
        for unit in "日本語 Font\0".encode_utf16() {
            font.extend(unit.to_le_bytes());
        }
        bytes.push(font.len() as u8);
        bytes.extend(font);
        assert_eq!(read_fonts(&bytes).unwrap().names, ["日本語 Font"]);
        bytes.pop();
        assert!(read_fonts(&bytes).is_err());
    }

    #[test]
    fn keeps_the_slot_of_an_empty_font_name_and_reads_the_fonts_after_it() {
        let mut bytes = vec![2, 0, 0, 0];
        for name in ["", "Calibri"] {
            let mut font = vec![0; 39];
            for unit in format!("{name}\0").encode_utf16() {
                font.extend(unit.to_le_bytes());
            }
            bytes.push(font.len() as u8);
            bytes.extend(font);
        }
        crate::rejection::take_best_effort();
        assert_eq!(read_fonts(&bytes).unwrap().names, ["", "Calibri"]);
        assert_eq!(
            crate::rejection::take_best_effort(),
            [(
                crate::rejection::BestEffort::IgnoredValue,
                "empty Word font name"
            )]
        );
    }

    /// A one-font SttbfFfn whose FFN has `ixch_sz_alt` and the name area
    /// `names` (UTF-16LE; NULs are written where `names` has them).
    fn one_font(ixch_sz_alt: u8, names: &str) -> Vec<u8> {
        let mut font = vec![0; 39];
        font[4] = ixch_sz_alt;
        for unit in names.encode_utf16() {
            font.extend(unit.to_le_bytes());
        }
        let mut bytes = vec![1, 0, 0, 0, font.len() as u8];
        bytes.extend(font);
        bytes
    }

    #[test]
    fn rejects_a_font_name_without_a_nul_inside_its_record() {
        for names in ["AB", ""] {
            assert_eq!(
                read_fonts(&one_font(0, names)).unwrap_err(),
                "UNSUPPORTED:unterminated Word font name",
                "{names:?}"
            );
        }
    }

    #[test]
    fn an_empty_font_name_takes_its_declared_alternate_name() {
        crate::rejection::take_best_effort();
        assert_eq!(
            read_fonts(&one_font(1, "\0Arial\0")).unwrap().names,
            ["Arial"]
        );
        // Without ixchSzAlt there is no alternate name to read.
        assert_eq!(read_fonts(&one_font(0, "\0Arial\0")).unwrap().names, [""]);
        assert_eq!(crate::rejection::take_best_effort().len(), 2);
        for (ixch_sz_alt, names) in [(1, "\0Ar"), (9, "\0Arial\0")] {
            assert_eq!(
                read_fonts(&one_font(ixch_sz_alt, names)).unwrap_err(),
                "UNSUPPORTED:unterminated Word alternate font name",
                "{ixch_sz_alt} {names:?}"
            );
        }
    }

    fn empty() -> Formatting<'static> {
        Formatting {
            characters: Index::default(),
            paragraphs: Index::default(),
            fonts: vec![],
            symbol_fonts: vec![],
            east_asian_default_font: false,
            font_records: FontRecords::default(),
            defaults: Properties::default(),
            styles: vec![],
            space_of_same_style_in_tables: false,
            paragraph_cache: BTreeMap::new(),
            paragraph_marker_styles: BTreeMap::new(),
            paragraph_layout_cache: BTreeMap::new(),
            table_style_cache: BTreeMap::new(),
            effective_nfib: 0x00c1,
            interpret_table_styles: false,
            data: &[],
            budget: Budget::default(),
            numbering: numbering::Tables::default(),
            unsupported_character_properties: false,
            unsupported_paragraph_properties: false,
            unsupported_piece_properties: false,
            missing_tables: true,
            unsupported_table_properties: false,
            final_view: false,
            structural_deletion: false,
            names_sources: false,
            plain_html_blocks: false,
            revision_authors: Some(&[][..]).into(),
        }
    }

    /// MS-DOC 2.6.2 sprmPIstd: an istd without a paragraph style applies the
    /// document default formatting.
    #[test]
    fn a_paragraph_without_a_paragraph_style_has_the_document_defaults() {
        let style = |kind, papx: &'static [u8]| {
            Some(Style {
                base: STI_NIL,
                kind,
                chpx: &[],
                papx,
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            })
        };
        // Style 0 is centred; style 1 is a character style, style 2 empty.
        const CENTERED: &[u8] = &[0x61, 0x24, 1];
        for (istd, applied, expected) in [
            (0u16, None, 0usize),
            (1, None, STI_NIL),
            (2, None, STI_NIL),
            (0xffff, None, STI_NIL),
            // sprmPIstd naming the character style.
            (0, Some(1u16), STI_NIL),
        ] {
            let (mut word, table) = fkp::tests::fixture(Kind::Paragraph);
            word[552] = 0;
            word[553] = 1;
            word[554..556].copy_from_slice(&istd.to_le_bytes());
            if let Some(applied) = applied {
                word[553] = 3;
                word[556..558].copy_from_slice(&[0x00, 0x46]);
                word[558..560].copy_from_slice(&applied.to_le_bytes());
            }
            let mut formatting = empty();
            formatting.paragraphs = Index::read(&word, &table, Kind::Paragraph).unwrap();
            formatting.styles = vec![style(1, CENTERED), style(2, &[]), None];
            let id = formatting.paragraph_style(109).unwrap();
            assert_eq!(id, expected, "{istd:#x}");
            let paragraph = formatting
                .direct_paragraph(id, None, 109, 0, &[])
                .unwrap()
                .paragraph;
            assert_eq!(paragraph.alignment.as_str() == "center", expected == 0);
        }
    }

    /// sprmPIpgp and sprmTIpgp matter only when a block has margins or
    /// borders (`html_blocks`).
    #[test]
    fn plain_html_blocks_only_separate_tables() {
        const BLOCK: &[u8] = &[0x65, 0x64, 1, 0, 0, 0];
        let row = [&[0x69, 0x74, 1, 0, 0, 0][..]];
        for plain in [true, false] {
            let mut formatting = empty();
            formatting.plain_html_blocks = plain;
            formatting
                .apply_paragraph(&mut paragraph::Properties::default(), BLOCK)
                .unwrap();
            assert_eq!(formatting.unsupported_paragraph_properties, !plain);
            formatting.interpret_table_styles = true;
            formatting.table_properties_native(0, 1, &row).unwrap();
            assert_eq!(formatting.unsupported_table_properties, !plain);
        }
        let mut formatting = empty();
        formatting.plain_html_blocks = true;
        formatting.interpret_table_styles = true;
        let other = [&[0x69, 0x74, 2, 0, 0, 0][..]];
        let first = formatting.table_properties_native(0, 1, &row).unwrap();
        let second = formatting.table_properties_native(0, 1, &other).unwrap();
        assert_ne!(first.row.identity, second.row.identity);
        // A stated 0 is no block, and sprmTIstd does not preserve a block.
        let mut identity = |sprms: &[&[u8]]| {
            let row = formatting.table_properties_native(0, 1, sprms).unwrap().row;
            row.identity.contains_key(&0x7469)
        };
        assert!(identity(&row));
        assert!(!identity(&[&[0x69, 0x74, 0, 0, 0, 0]]));
        assert!(!identity(&[&[row[0], &[0x3a, 0x56, 0xff, 0x0f]].concat()]));
    }

    fn stylesheet_with_style_flags(base_size: u16, flags: &[(u16, u16, u16)]) -> Vec<u8> {
        let mut header = vec![0; 18];
        header[0..2].copy_from_slice(&15u16.to_le_bytes());
        header[2..4].copy_from_slice(&base_size.to_le_bytes());
        let mut bytes = Vec::new();
        bytes.extend((header.len() as u16).to_le_bytes());
        bytes.extend(header);
        for &(base, kind, grfstd) in flags {
            let cupx = if kind == 1 { 2 } else { 1 };
            let property_bytes = if kind == 1 { 6 } else { 2 };
            let mut std = vec![0; usize::from(base_size) + 4 + property_bytes];
            std[2..4].copy_from_slice(&((base << 4) | kind).to_le_bytes());
            std[4..6].copy_from_slice(&(cupx as u16).to_le_bytes());
            let std_size = std.len() as u16;
            std[6..8].copy_from_slice(&std_size.to_le_bytes());
            std[8..10].copy_from_slice(&grfstd.to_le_bytes());
            let properties = usize::from(base_size) + 4;
            if kind == 1 {
                // StkParaGRLPUPX: a minimal two-byte istd PAPX, then empty CHPX.
                std[properties..properties + 2].copy_from_slice(&2u16.to_le_bytes());
                std[properties + 4..properties + 6].copy_from_slice(&0u16.to_le_bytes());
            } else {
                // StkCharGRLPUPX: one empty CHPX.
                std[properties..properties + 2].copy_from_slice(&0u16.to_le_bytes());
            }
            bytes.extend((std.len() as u16).to_le_bytes());
            bytes.extend(std);
        }
        for _ in flags.len()..15 {
            bytes.extend(0u16.to_le_bytes());
        }
        bytes
    }

    fn stylesheet_with_property_sets(base_size: u16, kind: u16, sets: &[&[u8]]) -> Vec<u8> {
        let mut header = vec![0; 18];
        header[0..2].copy_from_slice(&15u16.to_le_bytes());
        header[2..4].copy_from_slice(&base_size.to_le_bytes());
        let mut std = vec![0; usize::from(base_size) + 4];
        std[2..4].copy_from_slice(&((0x0fff << 4) | kind).to_le_bytes());
        std[4..6].copy_from_slice(&(sets.len() as u16).to_le_bytes());
        for set in sets {
            std.extend((set.len() as u16).to_le_bytes());
            std.extend(*set);
            if set.len() % 2 != 0 {
                std.push(0);
            }
        }
        let std_size = std.len() as u16;
        std[6..8].copy_from_slice(&std_size.to_le_bytes());

        let mut bytes = Vec::new();
        bytes.extend((header.len() as u16).to_le_bytes());
        bytes.extend(header);
        bytes.extend(std_size.to_le_bytes());
        bytes.extend(std);
        for _ in 1..15 {
            bytes.extend(0u16.to_le_bytes());
        }
        bytes
    }

    #[test]
    fn retains_table_style_property_sets_in_specified_order() {
        for base_size in [10, 18] {
            let bytes = stylesheet_with_property_sets(
                base_size,
                3,
                &[
                    &[0x04, 0x34, 1],
                    &[0x0b, 0, 0x41, 0x24, 1],
                    &[0x35, 0x08, 1],
                ],
            );
            let (_, styles) = read_styles(&bytes).unwrap();
            let style = styles[0].as_ref().unwrap();
            assert_eq!(style.kind, 3);
            assert_eq!(style.base, 0x0fff);
            let table = style.table.as_ref().unwrap();
            assert_eq!(table.tapx, [0x04, 0x34, 1]);
            assert_eq!(table.papx, [0x0b, 0, 0x41, 0x24, 1]);
            assert_eq!(table.chpx, [0x35, 0x08, 1]);
            assert!(style.papx.is_empty());
            assert!(style.chpx.is_empty());
        }
    }

    #[test]
    fn retains_empty_table_style_property_sets_without_consuming_padding() {
        let bytes = stylesheet_with_property_sets(10, 3, &[&[], &[0, 0], &[]]);
        let (_, styles) = read_styles(&bytes).unwrap();
        let style = styles[0].as_ref().unwrap();
        let table = style.table.as_ref().unwrap();
        assert!(table.tapx.is_empty());
        assert_eq!(table.papx, [0, 0]);
        assert!(table.chpx.is_empty());
    }

    #[test]
    fn tistd_selection_uses_default_table_style_for_invalid_slots() {
        fn style(kind: u16) -> Option<Style<'static>> {
            Some(Style {
                base: 0xfff,
                kind,
                chpx: &[],
                papx: &[],
                table: (kind == 3).then_some(TableStylePropertySets {
                    tapx: &[],
                    papx: &[],
                    chpx: &[],
                }),
                language_compatibility: StyleLanguageCompatibility::default(),
            })
        }

        let mut formatting = empty();
        formatting.styles.resize_with(15, || None);
        formatting.styles[3] = style(3);
        formatting.styles[4] = style(1);
        formatting.styles[11] = style(3);

        assert_eq!(formatting.resolve_table_style_id(None), None);
        assert_eq!(formatting.resolve_table_style_id(Some(3)), Some(3));
        assert_eq!(formatting.resolve_table_style_id(Some(4)), Some(11));
        assert_eq!(formatting.resolve_table_style_id(Some(5)), Some(11));
        assert_eq!(formatting.resolve_table_style_id(Some(99)), Some(11));
        formatting.styles[11] = None;
        assert_eq!(formatting.resolve_table_style_id(Some(5)), Some(11));
    }

    #[test]
    fn missing_table_normal_slot_projects_no_table_style() {
        // MS-DOC 2.6.3 sprmTIstd: an empty, missing, or wrong-kind selection
        // is equivalent to istd 0x000B (Table Normal). A third-party
        // stylesheet may not define even that slot. Word opens such
        // documents and applies no table style — on DOCX save the tables
        // carry no w:tblStyle — so the reader projects the same instead of
        // refusing the document.
        let mut formatting = empty();
        assert_eq!(formatting.resolve_table_style_id(Some(0)), Some(0x000b));

        let key = formatting
            .table_formatting_key(Some(0x000b), None, [None; 5])
            .unwrap();
        assert!(key.is_some());
        let mut props = Properties::default();
        formatting
            .apply_table_character_style(&mut props, key)
            .unwrap();
        assert_eq!(props, Properties::default());
        assert_eq!(formatting.table_cell_shading(key).unwrap(), None);
        assert!(formatting
            .conditional_table_borders(Some(0x000b))
            .unwrap()
            .is_none());
        assert_eq!(
            formatting
                .table_style_selector_profile(Some(0x000b))
                .unwrap(),
            (None, None, 0)
        );
        let (default_margins, style_margins) = formatting.table_cell_margins_for_key(key).unwrap();
        assert_eq!(default_margins, table::MarginPatch::default());
        assert_eq!(style_margins, table::MarginPatch::default());
        let (indent, before) = formatting.table_row_preferences(Some(0x000b)).unwrap();
        assert!(indent.is_none());
        assert!(before.is_none());
        assert!(formatting
            .table_borders(Some(0x000b))
            .unwrap()
            .iter()
            .all(Option::is_none));
        formatting.direct_paragraph(0, key, 0, 0, &[]).unwrap();

        assert!(!formatting.unsupported_table_properties);
        assert!(!formatting.unsupported_character_properties);
        assert!(!formatting.unsupported_paragraph_properties);
    }

    #[test]
    fn wrong_kind_table_normal_slot_stays_refused() {
        // Only an empty or nonexistent 0x000B slot has the Word no-table-style
        // observation; a slot defined with another style type stays refused.
        let mut formatting = empty();
        formatting.styles.resize_with(12, || None);
        formatting.styles[11] = Some(Style {
            base: 0xfff,
            kind: 1,
            chpx: &[],
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        });
        assert_eq!(formatting.resolve_table_style_id(Some(0)), Some(0x000b));
        let key = formatting
            .table_formatting_key(Some(0x000b), None, [None; 5])
            .unwrap();
        assert_eq!(formatting.table_cell_shading(key).unwrap(), None);
        assert!(formatting.unsupported_table_properties);
    }

    #[test]
    fn table_chpx_color_inheritance_composes_base_to_derived() {
        // Controlled DOC files rendered by Word isolate table-style CHPX color:
        // base red, child blue, empty child red, grandchild green, and a red
        // child overriding a green base. This records the observed composition
        // direction despite the "prepend" wording in MS-DOC 2.4.6.5. It does
        // not establish TAPX, PAPX, size, toggle, or conditional-style behavior.
        const RED: &[u8] = &[0x70, 0x68, 0xff, 0x00, 0x00, 0x00];
        const BLUE: &[u8] = &[0x70, 0x68, 0x00, 0x00, 0xff, 0x00];
        const GREEN: &[u8] = &[0x70, 0x68, 0x00, 0x80, 0x00, 0x00];
        const ORDINARY_POISON: &[u8] = &[0xff];

        fn table_style(base: usize, chpx: &'static [u8]) -> Option<Style<'static>> {
            Some(Style {
                base,
                kind: 3,
                // Deliberately distinguish ordinary CHPX from StkTableGRLPUPX
                // CHPX so this test cannot pass through the legacy alias.
                chpx: ORDINARY_POISON,
                papx: &[],
                table: Some(TableStylePropertySets {
                    tapx: &[],
                    papx: &[],
                    chpx,
                }),
                language_compatibility: StyleLanguageCompatibility::default(),
            })
        }

        let mut formatting = empty();
        formatting.styles = vec![
            table_style(0xfff, RED),   // 0: base
            table_style(0, BLUE),      // 1: derived conflict
            table_style(0, &[]),       // 2: derived missing CHPX
            table_style(1, GREEN),     // 3: grandchild conflict
            table_style(0xfff, GREEN), // 4: reverse-value base
            table_style(4, RED),       // 5: reverse-value child
        ];

        assert_eq!(formatting.chain(0, 3).unwrap(), [0]);
        assert_eq!(formatting.chain(1, 3).unwrap(), [0, 1]);
        assert_eq!(formatting.chain(2, 3).unwrap(), [0, 2]);
        assert_eq!(formatting.chain(3, 3).unwrap(), [0, 1, 3]);
        assert_eq!(formatting.chain(5, 3).unwrap(), [4, 5]);

        for (id, expected) in [
            (0, "ff0000"),
            (1, "0000ff"),
            (2, "ff0000"),
            (3, "008000"),
            (5, "ff0000"),
        ] {
            let mut properties = Properties::default();
            for style_id in formatting.chain(id, 3).unwrap() {
                let baseline = properties.clone();
                let raw = formatting.styles[style_id]
                    .as_ref()
                    .unwrap()
                    .table
                    .as_ref()
                    .unwrap()
                    .chpx;
                let mut sprms = Sprms::new(raw);
                while let Some((code, operand)) = sprms.next(&mut formatting.budget).unwrap() {
                    assert!(properties.apply(code, operand, &baseline).unwrap());
                }
            }
            assert_eq!(
                properties.direct_color().as_deref(),
                Some(expected),
                "style {id}"
            );
        }
    }

    #[test]
    fn obsolete_table_style_complex_script_color_does_not_create_presence() {
        let mut formatting = observed_table_style_formatting();
        formatting.configure_table_styles(0x0112, true);
        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(
            [
                &[0x42, 0x2a, 6, 0x60, 0x4a, 9, 0][..],
                ccnf(table_style_condition::FIRST_ROW, &[0x60, 0x4a, 9, 0]).as_slice(),
            ]
            .concat(),
        );
        assert_eq!(
            formatting.table_style_selector_profile(Some(0)).unwrap().2,
            0
        );
        let run = formatting
            .direct_text_run(7, table_key(0), 0, 0, &[], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.color.as_deref(), Some("ff0000"));
        assert!(!formatting.unsupported_character_properties);

        let mut unknown = observed_table_style_formatting();
        unknown.configure_table_styles(0x0112, true);
        unknown.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(table_style_condition::FIRST_ROW, &[0x60, 0x4a, 9, 1]));
        unknown.table_style_selector_profile(Some(0)).unwrap();
        assert!(unknown.unsupported_character_properties);
    }

    #[test]
    fn obsolete_table_style_color_preserves_supported_conditional_color() {
        let mut formatting = observed_table_style_formatting();
        formatting.configure_table_styles(0x0112, true);
        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(
            table_style_condition::FIRST_ROW,
            &[0x70, 0x68, 0x12, 0x34, 0x56, 0, 0x60, 0x4a, 9, 0],
        ));
        let key = TableFormattingKey {
            selected_style: 0,
            matches: [
                None,
                None,
                None,
                Some(table_style_condition::FIRST_ROW),
                None,
            ],
        };
        let run = formatting
            .direct_text_run(7, Some(key), 0, 0, &[], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.color.as_deref(), Some("123456"));
        assert_eq!(
            formatting.table_style_selector_profile(Some(0)).unwrap().2,
            table_style_condition::FIRST_ROW
        );
        assert!(!formatting.unsupported_character_properties);
    }

    #[test]
    fn table_chpx_absolute_size_inherits_and_direct_size_wins_for_run_and_mark() {
        let mut formatting = observed_table_style_formatting();
        for (id, half_points) in [(0, 28), (1, 36), (3, 44), (4, 44), (5, 28)] {
            formatting.styles[id]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .chpx = leaked(vec![0x43, 0x4a, half_points, 0]);
        }
        formatting.styles[2]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = &[];

        for (id, expected) in [(0, 14.0), (1, 18.0), (2, 14.0), (3, 22.0), (5, 14.0)] {
            let run = formatting
                .direct_text_run(7, table_key(id), 0, 0, &[], "x".into())
                .unwrap()
                .unwrap();
            assert_eq!(run.font_size, expected, "table style {id}");
        }
        let paragraph = formatting
            .direct_paragraph(7, table_key(1), 0, 0, &[])
            .unwrap()
            .paragraph;
        assert_eq!(paragraph.default_font_size, Some(18.0));

        let direct_size = &[0x43, 0x4a, 24, 0][..];
        let run = formatting
            .direct_text_run(7, table_key(3), 0, 1, &[direct_size], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.font_size, 12.0);
        let paragraph = formatting
            .direct_paragraph(7, table_key(3), 0, 1, &[direct_size])
            .unwrap()
            .paragraph;
        assert_eq!(paragraph.default_font_size, Some(12.0));
        assert!(!formatting.unsupported_character_properties);
    }

    #[test]
    fn table_chpx_size_validates_bounds_and_keeps_other_size_axis_gated() {
        for half_points in [1u16, 3277] {
            let mut formatting = observed_table_style_formatting();
            formatting.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .chpx = leaked([vec![0x43, 0x4a], half_points.to_le_bytes().to_vec()].concat());
            assert!(formatting.table_style_selector_profile(Some(0)).is_err());
        }

        let mut complex_script = observed_table_style_formatting();
        complex_script.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = &[0x61, 0x4a, 28, 0];
        complex_script
            .table_style_selector_profile(Some(0))
            .unwrap();
        assert!(complex_script.unsupported_character_properties);
    }

    #[test]
    fn inherited_conditional_character_fields_compose_by_property() {
        let mut formatting = observed_table_style_formatting();
        let base = ccnf(
            table_style_condition::FIRST_ROW,
            &[0x70, 0x68, 0xff, 0, 0, 0, 0x43, 0x4a, 28, 0],
        );
        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(base);
        formatting.styles[1]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(
            table_style_condition::FIRST_ROW,
            &[0x70, 0x68, 0, 0, 0xff, 0],
        ));
        let key = TableFormattingKey {
            selected_style: 1,
            matches: [
                None,
                None,
                None,
                Some(table_style_condition::FIRST_ROW),
                None,
            ],
        };
        let run = formatting
            .direct_text_run(7, Some(key), 0, 0, &[], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.color.as_deref(), Some("0000ff"));
        assert_eq!(run.font_size, 14.0);

        let inherited = TableFormattingKey {
            selected_style: 2,
            matches: [
                None,
                None,
                None,
                Some(table_style_condition::FIRST_ROW),
                None,
            ],
        };
        let run = formatting
            .direct_text_run(7, Some(inherited), 0, 0, &[], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.color.as_deref(), Some("ff0000"));
        assert_eq!(run.font_size, 14.0);
        assert!(!formatting.unsupported_character_properties);
    }

    #[test]
    fn table_chpx_ascii_and_high_ansi_fonts_inherit_and_direct_fonts_win() {
        fn font_axes(index: u16) -> Vec<u8> {
            [
                vec![0x4f, 0x4a],
                index.to_le_bytes().to_vec(),
                vec![0x51, 0x4a],
                index.to_le_bytes().to_vec(),
            ]
            .concat()
        }

        let mut formatting = observed_table_style_formatting();
        formatting.fonts = vec![
            "Times New Roman".into(),
            "Courier New".into(),
            "Arial".into(),
        ];
        for (id, index) in [(0, 0), (1, 1), (3, 2), (4, 2), (5, 0)] {
            formatting.styles[id]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .chpx = leaked(font_axes(index));
        }
        formatting.styles[2]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = &[];

        for (id, expected) in [
            (0, "Times New Roman"),
            (1, "Courier New"),
            (2, "Times New Roman"),
            (3, "Arial"),
            (5, "Times New Roman"),
        ] {
            let run = formatting
                .direct_text_run(7, table_key(id), 0, 0, &[], "x".into())
                .unwrap()
                .unwrap();
            assert_eq!(run.font_family.as_deref(), Some(expected));
            assert_eq!(run.font_family_high_ansi.as_deref(), Some(expected));
        }

        let paragraph = formatting
            .direct_paragraph(7, table_key(1), 0, 0, &[])
            .unwrap()
            .paragraph;
        let mark = paragraph.paragraph_mark_font_facts.unwrap();
        assert_eq!(mark.font_family.as_deref(), Some("Courier New"));
        assert_eq!(mark.font_family_high_ansi.as_deref(), Some("Courier New"));

        let direct_fonts = leaked(font_axes(1));
        let run = formatting
            .direct_text_run(7, table_key(3), 0, 1, &[direct_fonts], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.font_family.as_deref(), Some("Courier New"));
        assert_eq!(run.font_family_high_ansi.as_deref(), Some("Courier New"));
        let paragraph = formatting
            .direct_paragraph(7, table_key(3), 0, 1, &[direct_fonts])
            .unwrap()
            .paragraph;
        let mark = paragraph.paragraph_mark_font_facts.unwrap();
        assert_eq!(mark.font_family.as_deref(), Some("Courier New"));
        assert_eq!(mark.font_family_high_ansi.as_deref(), Some("Courier New"));
        assert!(!formatting.unsupported_character_properties);
    }

    #[test]
    fn table_default_complex_script_language_is_inert_and_other_languages_stay_gated() {
        let mut default = observed_table_style_formatting();
        default.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = &[0x5f, 0x48, 0, 4, 0x43, 0x4a, 28, 0];
        let run = default
            .direct_text_run(7, table_key(0), 0, 0, &[], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.font_size, 14.0);
        assert!(!default.unsupported_character_properties);
        for lid in [0x0401u16, 0x0411, 0x1000, 0xffff] {
            let mut language = observed_table_style_formatting();
            language.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .chpx = leaked([&[0x5f, 0x48][..], &lid.to_le_bytes()].concat());
            language.table_style_selector_profile(Some(0)).unwrap();
            assert!(language.unsupported_character_properties, "{lid:04x}");
        }
        let mut truncated = observed_table_style_formatting();
        truncated.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = &[0x5f, 0x48, 0];
        assert!(truncated.table_style_selector_profile(Some(0)).is_err());
        let mut conditional = observed_table_style_formatting();
        conditional.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(table_style_condition::FIRST_ROW, &[0x5f, 0x48, 0, 4]));
        conditional.table_style_selector_profile(Some(0)).unwrap();
        assert!(conditional.unsupported_character_properties);
    }

    #[test]
    fn table_chpx_fonts_validate_indices_and_keep_other_axes_and_conditions_gated() {
        let mut negative = observed_table_style_formatting();
        negative.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = &[0x4f, 0x4a, 0, 0x80];
        assert!(negative.table_style_selector_profile(Some(0)).is_err());

        let mut outside = observed_table_style_formatting();
        outside.fonts = vec!["Times New Roman".into()];
        outside.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = &[0x4f, 0x4a, 1, 0];
        assert!(outside
            .direct_text_run(7, table_key(0), 0, 0, &[], "x".into())
            .is_err());

        for code in [0x4a50u16, 0x4a5e] {
            let mut other_axis = observed_table_style_formatting();
            other_axis.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .chpx = leaked([code.to_le_bytes().as_slice(), &[0, 0]].concat());
            other_axis.table_style_selector_profile(Some(0)).unwrap();
            assert!(other_axis.unsupported_character_properties);
        }

        let mut conditional = observed_table_style_formatting();
        conditional.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(table_style_condition::FIRST_ROW, &[0x4f, 0x4a, 0, 0]));
        assert_eq!(
            conditional.table_style_selector_profile(Some(0)).unwrap().2,
            0
        );
        assert!(conditional.unsupported_character_properties);
    }

    fn observed_table_style(
        base: usize,
        papx: &'static [u8],
        chpx: &'static [u8],
    ) -> Option<Style<'static>> {
        Some(Style {
            base,
            kind: 3,
            // These ordinary aliases are deliberately malformed: table-style
            // projection must read only the StkTableGRLPUPX members.
            chpx: &[0xff],
            papx: &[0xff],
            table: Some(TableStylePropertySets {
                tapx: &[],
                papx,
                chpx,
            }),
            language_compatibility: StyleLanguageCompatibility::default(),
        })
    }

    fn observed_table_style_formatting() -> Formatting<'static> {
        const RED: &[u8] = &[0x42, 0x2a, 6];
        const BLUE: &[u8] = &[0x70, 0x68, 0x00, 0x00, 0xff, 0x00];
        const GREEN: &[u8] = &[0x70, 0x68, 0x00, 0x80, 0x00, 0x00];
        const BASE_LEFT: &[u8] = &[0, 0, 0x61, 0x24, 0];
        const CHILD_CENTER: &[u8] = &[1, 0, 0x61, 0x24, 1];
        const EMPTY_CHILD: &[u8] = &[2, 0];
        const GRANDCHILD_RIGHT: &[u8] = &[3, 0, 0x61, 0x24, 2];
        const REVERSE_BASE_RIGHT: &[u8] = &[4, 0, 0x61, 0x24, 2];
        const REVERSE_CHILD_LEFT: &[u8] = &[5, 0, 0x61, 0x24, 0];
        const NONDEFAULT_EMPTY_CHILD: &[u8] = &[6, 0];

        let mut formatting = empty();
        formatting.styles = vec![
            observed_table_style(0xfff, BASE_LEFT, RED),
            observed_table_style(0, CHILD_CENTER, BLUE),
            observed_table_style(0, EMPTY_CHILD, &[]),
            observed_table_style(1, GRANDCHILD_RIGHT, GREEN),
            observed_table_style(0xfff, REVERSE_BASE_RIGHT, GREEN),
            observed_table_style(4, REVERSE_CHILD_LEFT, RED),
            observed_table_style(4, NONDEFAULT_EMPTY_CHILD, &[]),
            Some(Style {
                base: 0xfff,
                kind: 1,
                chpx: &[],
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
            Some(Style {
                base: 0xfff,
                kind: 2,
                chpx: BLUE,
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
        ];
        formatting
    }

    fn table_key(id: usize) -> Option<TableFormattingKey> {
        Some(TableFormattingKey::unconditional(id))
    }

    fn leaked(bytes: Vec<u8>) -> &'static [u8] {
        Box::leak(bytes.into_boxed_slice())
    }

    fn cnf(code: u16, condition: u16, properties: &[u8]) -> Vec<u8> {
        let cb = u8::try_from(2 + properties.len()).unwrap();
        let mut bytes = Vec::from(code.to_le_bytes());
        bytes.push(cb);
        bytes.extend(condition.to_le_bytes());
        bytes.extend(properties);
        bytes
    }

    fn ccnf(condition: u16, properties: &[u8]) -> Vec<u8> {
        cnf(0xca85, condition, properties)
    }

    #[test]
    fn table_style_literal_toggle_first_row_wins_in_doc_order_and_direct_override() {
        let mut formatting = observed_table_style_formatting();
        formatting.configure_table_styles(0x0112, true);
        formatting.fonts = vec!["Arial".into(), "Courier New".into()];
        let mut chpx = vec![0x4f, 0x4a, 0, 0, 0x51, 0x4a, 0, 0];
        // Serialize FIRST_ROW before FIRST_COLUMN. The production DOC key
        // applies column then row, so row wins all four independent axes.
        chpx.extend(ccnf(
            table_style_condition::FIRST_ROW,
            &[0x35, 0x08, 1, 0x36, 0x08, 0, 0x5c, 0x08, 0, 0x5d, 0x08, 1],
        ));
        chpx.extend(ccnf(
            table_style_condition::FIRST_COLUMN,
            &[0x35, 0x08, 0, 0x36, 0x08, 1, 0x5c, 0x08, 1, 0x5d, 0x08, 0],
        ));
        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(chpx);
        let key = formatting
            .table_formatting_key(
                Some(0),
                Some((1 << 5) | (1 << 7)),
                [
                    None,
                    None,
                    Some(table_style_condition::FIRST_COLUMN),
                    Some(table_style_condition::FIRST_ROW),
                    None,
                ],
            )
            .unwrap();
        let run = formatting
            .direct_text_run(7, key, 0, 0, &[], "Latin العربية".into())
            .unwrap()
            .unwrap();
        assert!(
            run.bold,
            "selected FIRST_ROW literal bold must reach the typed run"
        );
        assert!(!run.italic);
        assert_eq!(run.bold_cs, Some(false));
        assert_eq!(run.italic_cs, Some(true));
        assert_eq!(run.font_family.as_deref(), Some("Arial"));
        assert_eq!(run.font_family_high_ansi.as_deref(), Some("Arial"));

        let unselected = formatting
            .direct_text_run(7, table_key(0), 0, 0, &[], "x".into())
            .unwrap()
            .unwrap();
        assert!(!unselected.bold && !unselected.italic);
        assert_eq!((unselected.bold_cs, unselected.italic_cs), (None, None));

        let direct = [
            0x35, 0x08, 0, 0x36, 0x08, 1, 0x5c, 0x08, 1, 0x5d, 0x08, 0, 0x4f, 0x4a, 1, 0, 0x51,
            0x4a, 1, 0,
        ];
        let overridden = formatting
            .direct_text_run(7, key, 0, 1, &[&direct], "x".into())
            .unwrap()
            .unwrap();
        assert!(!overridden.bold && overridden.italic);
        assert_eq!(
            (overridden.bold_cs, overridden.italic_cs),
            (Some(true), Some(false))
        );
        assert_eq!(overridden.font_family.as_deref(), Some("Courier New"));
        assert!(!formatting.unsupported_character_properties);
    }

    #[test]
    fn table_style_literal_toggle_child_zero_clears_true_and_empty_child_inherits() {
        let mut formatting = observed_table_style_formatting();
        formatting.configure_table_styles(0x0112, true);
        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(
            table_style_condition::FIRST_ROW,
            &[0x35, 0x08, 1, 0x36, 0x08, 1, 0x5c, 0x08, 1, 0x5d, 0x08, 1],
        ));
        formatting.styles[1]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(
            table_style_condition::FIRST_ROW,
            &[0x35, 0x08, 0, 0x36, 0x08, 0, 0x5c, 0x08, 0, 0x5d, 0x08, 0],
        ));
        for (style, expected) in [(0, true), (1, false), (2, true)] {
            let key = formatting
                .table_formatting_key(
                    Some(style),
                    Some(1 << 5),
                    [
                        None,
                        None,
                        None,
                        Some(table_style_condition::FIRST_ROW),
                        None,
                    ],
                )
                .unwrap();
            let run = formatting
                .direct_text_run(7, key, 0, 0, &[], "x".into())
                .unwrap()
                .unwrap();
            assert_eq!(run.bold, expected, "literal b, selected style {style}");
            assert_eq!(run.italic, expected, "literal i, selected style {style}");
            assert_eq!(
                run.bold_cs,
                Some(expected),
                "literal bCs, selected style {style}"
            );
            assert_eq!(
                run.italic_cs,
                Some(expected),
                "literal iCs, selected style {style}"
            );
        }
        assert!(!formatting.unsupported_character_properties);
    }

    #[test]
    fn table_style_literal_toggle_relative_baseline_remains_unsupported() {
        // Existing ordinary character decoding can resolve 80/81, but a
        // table conditional patch has no established current-style baseline.
        // Preserve rejection even while an independent supported color wins.
        for relative in [[0x35, 0x08, 0x80], [0x5d, 0x08, 0x81]] {
            let mut formatting = observed_table_style_formatting();
            formatting.configure_table_styles(0x0112, true);
            let mut nested = relative.to_vec();
            nested.extend([0x70, 0x68, 0x12, 0x34, 0x56, 0]);
            formatting.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .chpx = leaked(ccnf(table_style_condition::FIRST_ROW, &nested));
            let key = formatting
                .table_formatting_key(
                    Some(0),
                    Some(1 << 5),
                    [
                        None,
                        None,
                        None,
                        Some(table_style_condition::FIRST_ROW),
                        None,
                    ],
                )
                .unwrap();
            let run = formatting
                .direct_text_run(7, key, 0, 0, &[], "x".into())
                .unwrap()
                .unwrap();
            assert_eq!(run.color.as_deref(), Some("123456"));
            assert!(!run.bold);
            assert_eq!(run.italic_cs, None);
            assert!(
                formatting.unsupported_character_properties,
                "relative toggle must retain the direct-model admission gate"
            );
        }
    }

    #[test]
    fn table_style_literal_toggle_zero_presence_selects_first_row_before_band() {
        let mut formatting = observed_table_style_formatting();
        formatting.configure_table_styles(0x0112, true);
        let mut chpx = ccnf(table_style_condition::FIRST_ROW, &[0x35, 0x08, 0]);
        chpx.extend(ccnf(
            table_style_condition::HORIZONTAL_ODD,
            &[0x35, 0x08, 1],
        ));
        let sets = formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap();
        sets.chpx = leaked(chpx);
        sets.tapx = &[0x88, 0x34, 1];
        let (horizontal, vertical, presence) =
            formatting.table_style_selector_profile(Some(0)).unwrap();
        let options =
            table_style_condition::Options::new(1 << 5, horizontal, vertical, presence).unwrap();

        // Acquire an actual two-row, one-cell table context. Literal zero is
        // authored presence: it selects FIRST_ROW and excludes that row from
        // horizontal banding, even though its projected bold value is false.
        let mut paragraphs = Vec::new();
        for _ in 0..2 {
            for row_end in [false, true] {
                let mut properties = table::Properties::default();
                properties.apply(0x6649, &1u32.to_le_bytes()).unwrap();
                properties.row_end = row_end;
                if row_end {
                    properties.row.cells = vec![table::Cell {
                        width: 10,
                        ..Default::default()
                    }];
                }
                paragraphs.push((properties, '\u{7}'));
            }
        }
        let index =
            crate::doc::table_context::Index::build(paragraphs.len(), paragraphs, &mut |_| Ok(()))
                .unwrap();
        for (row, expected_condition, expected_bold) in [
            (0, table_style_condition::FIRST_ROW, false),
            (1, table_style_condition::HORIZONTAL_ODD, true),
        ] {
            let matches = table_style_condition::select(
                &index,
                0,
                row,
                table_style_condition::LogicalColumn {
                    ordinal: 0,
                    count: 1,
                },
                options,
            )
            .unwrap();
            assert_eq!(
                matches.into_iter().flatten().collect::<Vec<_>>(),
                [expected_condition]
            );
            let key = formatting
                .table_formatting_key(Some(0), Some(1 << 5), matches)
                .unwrap();
            let run = formatting
                .direct_text_run(7, key, 0, 0, &[], "x".into())
                .unwrap()
                .unwrap();
            assert_eq!(run.bold, expected_bold, "table row {row}");
        }
        assert!(!formatting.unsupported_character_properties);
    }

    #[test]
    fn table_style_literal_toggle_nonliteral_and_truncated_ccnf_remain_rejected() {
        let mut nonliteral = observed_table_style_formatting();
        nonliteral.configure_table_styles(0x0112, true);
        nonliteral.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(table_style_condition::FIRST_ROW, &[0x35, 0x08, 2]));
        let (_, _, presence) = nonliteral.table_style_selector_profile(Some(0)).unwrap();
        assert_eq!(presence, 0);
        assert!(nonliteral.unsupported_character_properties);

        let mut truncated = observed_table_style_formatting();
        truncated.configure_table_styles(0x0112, true);
        // Outer CNF framing is valid; the nested bold SPRM lacks its operand.
        truncated.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(table_style_condition::FIRST_ROW, &[0x35, 0x08]));
        assert!(truncated.table_style_selector_profile(Some(0)).is_err());
    }

    fn table_style_shading(background: [u8; 3], pattern: u16) -> Vec<u8> {
        let mut bytes = vec![0x87, 0xd6, 10, 0, 0, 0, 255];
        bytes.extend(background);
        bytes.push(0);
        bytes.extend(pattern.to_le_bytes());
        bytes
    }

    fn table_style_shading_auto() -> Vec<u8> {
        vec![0x87, 0xd6, 10, 0, 0, 0, 255, 0, 0, 0, 255, 0, 0]
    }

    fn table_style_shading_nil() -> Vec<u8> {
        [vec![0x87, 0xd6, 10], vec![255; 8], vec![0, 0]].concat()
    }

    fn table_style_margin(code: u16, sides: u8, unit: u8, width: u16) -> Vec<u8> {
        let [lo, hi] = width.to_le_bytes();
        test_prl(code, &[6, 0, 1, sides, unit, lo, hi])
    }

    fn table_style_borders(color: [u8; 3], width: u8) -> Vec<u8> {
        let mut operand = vec![48];
        for _ in 0..6 {
            operand.extend([color[0], color[1], color[2], 0, width, 1, 0, 0]);
        }
        test_prl(0xd613, &operand)
    }

    #[test]
    fn unconditional_table_borders_compose_base_to_child_and_empty_inherits() {
        let mut formatting = observed_table_style_formatting();
        formatting.configure_table_styles(0x0112, true);
        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .tapx = leaked(table_style_borders([0xff, 0, 0], 8));
        formatting.styles[1]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .tapx = leaked(table_style_borders([0, 0, 0xff], 16));

        for (style, color, width) in [(0, "ff0000", 1.0), (1, "0000ff", 2.0), (2, "ff0000", 1.0)] {
            let borders = formatting.table_borders(Some(style)).unwrap();
            for value in borders {
                let spec = value.unwrap().decode().unwrap().direct_spec();
                assert_eq!(spec.color.as_deref(), Some(color));
                assert_eq!(spec.width, width);
                assert_eq!(spec.style, "single");
            }
        }
        assert!(!formatting.unsupported_table_properties);
    }

    #[test]
    fn conditional_and_nil_table_style_borders_stay_behind_admission_gate() {
        let mut conditional = observed_table_style_formatting();
        conditional.configure_table_styles(0x0112, true);
        conditional.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .tapx = leaked(cnf(
            0xd66a,
            table_style_condition::FIRST_ROW,
            &table_style_borders([0xff, 0, 0], 8),
        ));
        assert!(conditional
            .table_borders(Some(0))
            .unwrap()
            .iter()
            .all(Option::is_none));
        assert!(conditional.unsupported_table_properties);

        let mut nil = observed_table_style_formatting();
        nil.configure_table_styles(0x0112, true);
        let mut operand = vec![48];
        for _ in 0..6 {
            operand.extend([0xff; 8]);
        }
        nil.styles[0].as_mut().unwrap().table.as_mut().unwrap().tapx =
            leaked(test_prl(0xd613, &operand));
        assert!(nil
            .table_borders(Some(0))
            .unwrap()
            .iter()
            .all(Option::is_none));
        assert!(nil.unsupported_table_properties);
    }

    #[test]
    fn table_style_margin_overlap_is_gated_but_disjoint_sides_resolve() {
        for (style_side, expected_gate) in [(0x02, true), (0x08, false)] {
            let mut formatting = observed_table_style_formatting();
            formatting.configure_table_styles(0x0112, true);
            formatting.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = leaked(table_style_margin(0xd634, 0x02, 3, 360));
            formatting.styles[1]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = leaked(table_style_margin(0xd63e, style_side, 3, 720));

            let (defaults, cells) = formatting.table_cell_margins(Some(1)).unwrap();
            let mut row = table::Row::default();
            row.apply(0x7621, &[0, 1, 0xe8, 3]).unwrap();
            row.resolve_style_aware_margins(defaults, cells);
            if expected_gate {
                assert_eq!(row.cells[0].margins[1], Some(720));
                assert_eq!(row.cells[0].margins[3], Some(108));
            } else {
                assert_eq!(row.cells[0].margins[1], Some(360));
                assert_eq!(row.cells[0].margins[3], Some(720));
            }
            assert_eq!(formatting.unsupported_table_properties, expected_gate);
        }
    }

    #[test]
    fn conditional_table_style_margin_remains_gated_and_does_not_project() {
        let mut formatting = observed_table_style_formatting();
        formatting.configure_table_styles(0x0112, true);
        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .tapx = leaked(cnf(
            0xd66a,
            table_style_condition::FIRST_ROW,
            &table_style_margin(0xd63e, 0x02, 3, 360),
        ));

        let (defaults, cells) = formatting.table_cell_margins(Some(0)).unwrap();
        let mut row = table::Row::default();
        row.apply(0x7621, &[0, 1, 0xe8, 3]).unwrap();
        row.resolve_style_aware_margins(defaults, cells);
        assert_eq!(row.cells[0].margins[1], Some(108));
        assert!(formatting.unsupported_table_properties);
    }

    #[test]
    fn table_style_margin_profile_checks_range_unit_and_width_boundary() {
        for (code, operand) in [
            (0xd634, [6, 0, 2, 0x02, 3, 0, 0]),
            (0xd63e, [6, 0, 1, 0x02, 0, 0, 0]),
            (0xd63e, [6, 0, 1, 0x02, 3, 0xc1, 0x7b]),
        ] {
            let mut formatting = observed_table_style_formatting();
            formatting.configure_table_styles(0x0112, true);
            formatting.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = leaked(test_prl(code, &operand));
            assert!(formatting.table_cell_margins(Some(0)).is_err());
        }

        let mut boundary = observed_table_style_formatting();
        boundary.configure_table_styles(0x0112, true);
        boundary.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .tapx = leaked(table_style_margin(0xd63e, 0x02, 3, 31_680));
        assert!(boundary.table_cell_margins(Some(0)).is_ok());
        assert!(!boundary.unsupported_table_properties);
    }

    fn conditional_color_formatting() -> Formatting<'static> {
        const RED: &[u8] = &[0x42, 0x2a, 6];
        const BLUE: &[u8] = &[0x70, 0x68, 0x00, 0x00, 0xff, 0x00];
        const GREEN: &[u8] = &[0x70, 0x68, 0x00, 0x80, 0x00, 0x00];
        const MAGENTA: &[u8] = &[0x70, 0x68, 0xff, 0x00, 0xff, 0x00];
        const CYAN: &[u8] = &[0x70, 0x68, 0x00, 0xff, 0xff, 0x00];
        const BLACK: &[u8] = &[0x70, 0x68, 0, 0, 0, 0];

        let mut chpx = RED.to_vec();
        for (condition, color) in [
            (table_style_condition::HORIZONTAL_ODD, BLUE),
            (table_style_condition::VERTICAL_ODD, GREEN),
            (table_style_condition::FIRST_COLUMN, MAGENTA),
            (table_style_condition::FIRST_ROW, CYAN),
            (table_style_condition::TOP_LEFT, BLACK),
        ] {
            chpx.extend(ccnf(condition, color));
        }
        let mut formatting = observed_table_style_formatting();
        let sets = formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap();
        sets.tapx = &[0x88, 0x34, 1, 0x89, 0x34, 1];
        sets.chpx = leaked(chpx);
        formatting
    }

    #[test]
    fn table_style_shading_layers_unconditional_and_ordered_conditions() {
        let red = table_style_shading([255, 0, 0], 0);
        let blue = table_style_shading([0, 0, 255], 0);
        let green = table_style_shading([0, 128, 0], 0);
        let mut tapx = red;
        tapx.extend(cnf(0xd66a, table_style_condition::HORIZONTAL_ODD, &blue));
        tapx.extend(cnf(0xd66a, table_style_condition::FIRST_ROW, &green));

        let mut formatting = observed_table_style_formatting();
        formatting.configure_table_styles(0x0112, true);
        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .tapx = leaked(tapx);
        assert_eq!(
            formatting.table_style_selector_profile(Some(0)).unwrap().2,
            table_style_condition::HORIZONTAL_ODD | table_style_condition::FIRST_ROW
        );
        let key = TableFormattingKey {
            selected_style: 0,
            matches: [
                Some(table_style_condition::HORIZONTAL_ODD),
                None,
                None,
                Some(table_style_condition::FIRST_ROW),
                None,
            ],
        };
        assert_eq!(
            formatting
                .table_cell_shading(Some(key))
                .unwrap()
                .unwrap()
                .direct_background()
                .as_deref(),
            Some("008000")
        );
        assert!(!formatting.unsupported_table_properties);
    }

    #[test]
    fn table_style_shading_distinguishes_empty_nil_and_auto_descendants() {
        let cases = [
            (
                Some(table_style_shading([0, 0, 255], 0)),
                Some("0000ff"),
                true,
                false,
            ),
            (None, Some("ff0000"), true, false),
            (Some(table_style_shading_nil()), None, false, false),
            (Some(table_style_shading_auto()), None, true, false),
        ];
        for (child, expected_fill, expected_value, expected_gate) in cases {
            let mut formatting = observed_table_style_formatting();
            formatting.configure_table_styles(0x0112, true);
            formatting.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = leaked(table_style_shading([255, 0, 0], 0));
            formatting.styles[1]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = child.map_or(&[], leaked);

            let shading = formatting.table_cell_shading(table_key(1)).unwrap();
            assert_eq!(shading.is_some(), expected_value);
            assert_eq!(
                shading.and_then(|shading| shading.direct_background()),
                expected_fill.map(String::from)
            );
            assert_eq!(formatting.unsupported_table_properties, expected_gate);
        }
    }

    fn conditional_diagonal_none_fixture(
        condition: u16,
        properties: &[u8],
        present: bool,
    ) -> Formatting<'static> {
        let mut formatting = observed_table_style_formatting();
        formatting.configure_table_styles(0x0112, true);
        let sets = formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap();
        sets.tapx = leaked(cnf(0xd66a, condition, properties));
        sets.chpx = if present {
            leaked(ccnf(condition, &[0x35, 0x08, 1]))
        } else {
            &[]
        };
        formatting
    }

    #[test]
    fn conditional_diagonal_none_requires_existing_condition_and_interpretation() {
        use table_style_condition::{FIRST_ROW, HORIZONTAL_ODD, LAST_ROW, TOP_LEFT};
        let none = [0x85, 0xd6, 8, 0, 0, 0, 0, 8, 0, 0, 0];
        for condition in [FIRST_ROW, HORIZONTAL_ODD, TOP_LEFT] {
            let mut alone = conditional_diagonal_none_fixture(condition, &none, false);
            assert_eq!(alone.table_style_selector_profile(Some(0)).unwrap().2, 0);
            assert!(
                alone.unsupported_table_properties,
                "NONE cannot invent condition presence"
            );
        }
        let mut disabled = conditional_diagonal_none_fixture(FIRST_ROW, &none, true);
        disabled.configure_table_styles(0x0112, false);
        disabled.table_style_selector_profile(Some(0)).unwrap();
        assert!(disabled.unsupported_table_properties);
        let mut control = conditional_diagonal_none_fixture(FIRST_ROW, &none, true);
        assert_eq!(
            control.table_style_selector_profile(Some(0)).unwrap().2,
            FIRST_ROW
        );
        assert!(!control.unsupported_table_properties);
        // Presence for a different condition cannot discharge this NONE.
        let mut other = conditional_diagonal_none_fixture(FIRST_ROW, &none, false);
        other.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(LAST_ROW, &[0x35, 0x08, 1]));
        assert_eq!(
            other.table_style_selector_profile(Some(0)).unwrap().2,
            LAST_ROW
        );
        assert!(other.unsupported_table_properties);
        // An unsupported character property must not supply table presence,
        // even though it also sets its own character-family refusal.
        let mut font = conditional_diagonal_none_fixture(FIRST_ROW, &none, false);
        font.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(FIRST_ROW, &[0x4f, 0x4a, 0, 0]));
        assert_eq!(font.table_style_selector_profile(Some(0)).unwrap().2, 0);
        assert!(font.unsupported_table_properties);
        // Presence authored in a later child must discharge the parent's
        // redundant NONE without changing the existing conditional text.
        let mut inherited = conditional_diagonal_none_fixture(FIRST_ROW, &none, false);
        inherited.styles[1]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(ccnf(FIRST_ROW, &[0x35, 0x08, 1]));
        assert_eq!(
            inherited.table_style_selector_profile(Some(1)).unwrap().2,
            FIRST_ROW
        );
        assert!(!inherited.unsupported_table_properties);
    }

    #[test]
    fn conditional_diagonal_none_preserves_malformed_visible_nil_and_inherited_refusals() {
        let condition = table_style_condition::FIRST_ROW;
        for (properties, decoding_error) in [
            (vec![0x85, 0xd6, 7, 0, 0, 0, 0, 8, 0, 0], true), // invalid cb
            (vec![0x85, 0xd6, 8, 0, 0, 0, 1, 8, 0, 0, 0], true), // invalid COLORREF
            (vec![0x85, 0xd6, 8, 0, 0, 0, 0, 8, 2, 0, 0], true), // undefined type
            (vec![0x85, 0xd6, 8, 0, 0, 0, 0, 8, 0xff, 0, 0], true), // unresolved FF
            (vec![0x86, 0xd6, 8, 0, 0, 0, 0, 8, 1, 0, 0], false), // visible
            (vec![0x85, 0xd6, 8, 0, 0, 0, 0, 255, 255, 255, 255], false), // Nil
        ] {
            for interpretation in [true, false] {
                let mut formatting =
                    conditional_diagonal_none_fixture(condition, &properties, true);
                formatting.configure_table_styles(0x0112, interpretation);
                let result = formatting.table_style_selector_profile(Some(0));
                assert_eq!(result.is_err(), decoding_error);
                if !decoding_error {
                    assert!(formatting.unsupported_table_properties);
                }
            }
        }
        let none = [0x85, 0xd6, 8, 0, 0, 0, 0, 8, 0, 0, 0];
        let visible = [0x85, 0xd6, 8, 0, 0, 0, 0, 8, 1, 0, 0];
        for properties in [[visible, none].concat(), [none, visible].concat()] {
            let mut formatting = conditional_diagonal_none_fixture(condition, &properties, true);
            formatting.table_style_selector_profile(Some(0)).unwrap();
            assert!(formatting.unsupported_table_properties);
        }
        for kind in [1, 255] {
            let parent = if kind == 255 {
                [0x85, 0xd6, 8, 0, 0, 0, 0, 255, 255, 255, 255]
            } else {
                [0x85, 0xd6, 8, 0, 0, 0, 0, 8, kind, 0, 0]
            };
            let mut formatting = conditional_diagonal_none_fixture(condition, &parent, true);
            formatting.styles[1]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = leaked(cnf(
                0xd66a,
                condition,
                &[0x85, 0xd6, 8, 0, 0, 0, 0, 8, 0, 0, 0],
            ));
            formatting.table_style_selector_profile(Some(1)).unwrap();
            assert!(
                formatting.unsupported_table_properties,
                "child NONE cannot erase a parent's unsupported diagonal"
            );
        }
    }

    #[test]
    fn conditional_table_style_nil_shading_is_noop_and_unmapped_pattern_is_gated() {
        let mut conditional_nil = observed_table_style_formatting();
        conditional_nil.configure_table_styles(0x0112, true);
        let mut tapx = table_style_shading([255, 0, 0], 0);
        tapx.extend(cnf(
            0xd66a,
            table_style_condition::FIRST_ROW,
            &table_style_shading_nil(),
        ));
        conditional_nil.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .tapx = leaked(tapx);
        assert_eq!(
            conditional_nil
                .table_style_selector_profile(Some(0))
                .unwrap()
                .2,
            table_style_condition::FIRST_ROW
        );
        let key = TableFormattingKey {
            selected_style: 0,
            matches: [
                None,
                None,
                None,
                Some(table_style_condition::FIRST_ROW),
                None,
            ],
        };
        assert_eq!(
            conditional_nil
                .table_cell_shading(Some(key))
                .unwrap()
                .unwrap()
                .direct_background()
                .as_deref(),
            Some("ff0000")
        );
        assert!(!conditional_nil.unsupported_table_properties);

        let mut unmapped = observed_table_style_formatting();
        unmapped.configure_table_styles(0x0112, true);
        unmapped.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .tapx = leaked(table_style_shading([255, 0, 0], 0x23));
        assert!(unmapped.table_cell_shading(table_key(0)).unwrap().is_none());
        assert!(unmapped.unsupported_table_properties);
    }

    #[test]
    fn empty_table_condition_does_not_compete_with_present_nil_across_property_families() {
        const BLACK: &[u8] = &[0x70, 0x68, 0, 0, 0, 0];
        const GREEN: &[u8] = &[0x70, 0x68, 0, 0x80, 0, 0];
        let first_row = table_style_condition::FIRST_ROW;
        let last_row = table_style_condition::LAST_ROW;

        for (first_row_tapx, expected_presence, expected_row, expected_fill, expected_text) in [
            (None, last_row, last_row, "0000ff", "008000"),
            (Some(Vec::new()), last_row, last_row, "0000ff", "008000"),
            (
                Some(table_style_shading_nil()),
                first_row | last_row,
                first_row,
                "ff0000",
                "000000",
            ),
        ] {
            let mut formatting = observed_table_style_formatting();
            formatting.configure_table_styles(0x0112, true);

            let mut tapx = table_style_shading([255, 0, 0], 0);
            tapx.extend(cnf(0xd66a, last_row, &table_style_shading([0, 0, 255], 0)));
            if let Some(first_row_tapx) = first_row_tapx {
                tapx.extend(cnf(0xd66a, first_row, &first_row_tapx));
            }
            let mut chpx = BLACK.to_vec();
            chpx.extend(ccnf(last_row, GREEN));
            let sets = formatting.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap();
            sets.tapx = leaked(tapx);
            sets.chpx = leaked(chpx);

            let (_, _, presence) = formatting.table_style_selector_profile(Some(0)).unwrap();
            assert_eq!(presence, expected_presence);
            assert_eq!(presence & first_row, expected_presence & first_row);

            // A singleton row with both TTlp edge flags selects the first
            // supported row condition. Empty TCnf contributes no presence;
            // authored ShdNil does, even though its shading application is a
            // no-op. Exercise the resulting key across TAPX and CHPX.
            let matches = [None, None, None, Some(expected_row), None];
            let key = formatting
                .table_formatting_key(Some(0), Some(96), matches)
                .unwrap()
                .unwrap();
            assert_eq!(key.matches, matches);
            assert_eq!(
                formatting
                    .table_cell_shading(Some(key))
                    .unwrap()
                    .unwrap()
                    .direct_background()
                    .as_deref(),
                Some(expected_fill)
            );
            let run = formatting
                .direct_text_run(7, Some(key), 0, 0, &[], "x".into())
                .unwrap()
                .unwrap();
            assert_eq!(run.color.as_deref(), Some(expected_text));
            assert!(!formatting.unsupported_table_properties);
            assert!(!formatting.unsupported_character_properties);
        }
    }

    #[test]
    fn conditional_color_keys_layer_in_doc_order_before_direct_formatting_and_resets() {
        let mut formatting = conditional_color_formatting();
        assert_eq!(
            formatting.table_style_selector_profile(Some(0)).unwrap(),
            (
                Some(1),
                Some(1),
                table_style_condition::HORIZONTAL_ODD
                    | table_style_condition::VERTICAL_ODD
                    | table_style_condition::FIRST_COLUMN
                    | table_style_condition::FIRST_ROW
                    | table_style_condition::TOP_LEFT,
            )
        );
        let key = |matches| TableFormattingKey {
            selected_style: 0,
            matches,
        };
        let none = key([None; 5]);
        let horizontal = key([
            Some(table_style_condition::HORIZONTAL_ODD),
            None,
            None,
            None,
            None,
        ]);
        let vertical = key([
            None,
            Some(table_style_condition::VERTICAL_ODD),
            None,
            None,
            None,
        ]);
        let all = key([
            Some(table_style_condition::HORIZONTAL_ODD),
            Some(table_style_condition::VERTICAL_ODD),
            Some(table_style_condition::FIRST_COLUMN),
            Some(table_style_condition::FIRST_ROW),
            Some(table_style_condition::TOP_LEFT),
        ]);

        for (key, expected) in [
            (none, "ff0000"),
            (horizontal, "0000ff"),
            (vertical, "008000"),
            (all, "000000"),
        ] {
            let run = formatting
                .direct_text_run(7, Some(key), 0, 0, &[], "x".into())
                .unwrap()
                .unwrap();
            assert_eq!(run.color.as_deref(), Some(expected));
        }
        assert_eq!(formatting.table_style_cache.len(), 1);
        assert_eq!(formatting.paragraph_cache.len(), 4);

        // Direct CHPX remains last in MS-DOC 2.4.6.6.
        let direct_black = [0x70, 0x68, 0, 0, 0, 0];
        let run = formatting
            .direct_text_run(7, Some(horizontal), 0, 1, &[&direct_black], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.color.as_deref(), Some("000000"));

        // A character style can override the condition; CPlain resets to the
        // same conditional table-aware paragraph baseline.
        let select_blue_then_plain = [0x30, 0x4a, 8, 0, 0x33, 0x2a, 0];
        let run = formatting
            .direct_text_run(
                7,
                Some(vertical),
                0,
                1,
                &[&select_blue_then_plain],
                "x".into(),
            )
            .unwrap()
            .unwrap();
        assert_eq!(run.color.as_deref(), Some("008000"));
    }

    #[test]
    fn absent_ttlp_and_table_mark_keys_apply_only_unconditional_color() {
        let mut formatting = conditional_color_formatting();
        let absent = formatting
            .table_formatting_key(Some(0), None, [None; 5])
            .unwrap()
            .unwrap();
        let table_mark = formatting
            .table_formatting_key(Some(0), None, [None; 5])
            .unwrap()
            .unwrap();
        assert_eq!(absent, table_mark);
        assert_eq!(absent.matches, [None; 5]);
        let mut properties = Properties::default();
        formatting
            .apply_table_character_style(&mut properties, Some(absent))
            .unwrap();
        assert_eq!(properties.direct_color().as_deref(), Some("ff0000"));
    }

    #[test]
    fn empty_edge_ccnf_has_no_supported_presence_or_missing_edge_gate() {
        let mut formatting = observed_table_style_formatting();
        let sets = formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap();
        sets.tapx = &[0x89, 0x34, 1];
        sets.chpx = leaked(ccnf(table_style_condition::FIRST_COLUMN, &[]));

        assert_eq!(
            formatting.table_style_selector_profile(Some(0)).unwrap(),
            (None, Some(1), 0)
        );
        let _ = formatting
            .table_formatting_key(Some(0), Some(1 << 7), [None; 5])
            .unwrap();
        assert!(!formatting.unsupported_character_properties);
    }

    #[test]
    fn invalid_and_unsupported_conditional_properties_fail_closed() {
        let mut invalid = observed_table_style_formatting();
        invalid.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = &[0x85, 0xca, 2, 0, 0];
        assert!(invalid.table_style_selector_profile(Some(0)).is_err());

        let mut invalid_paragraph = observed_table_style_formatting();
        invalid_paragraph.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = &[0, 0, 0x66, 0xc6, 2, 3, 0];
        assert!(invalid_paragraph
            .resolve_paragraph_with_table(7, table_key(0), 0, 0, &[])
            .is_err());

        let mut unsupported = observed_table_style_formatting();
        let mut chpx = ccnf(table_style_condition::FIRST_COLUMN, &[0x35, 0x08, 1]);
        chpx.extend(ccnf(
            table_style_condition::FIRST_ROW,
            &[0x85, 0xca, 2, 1, 0],
        ));
        unsupported.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .chpx = leaked(chpx);
        let _ = unsupported.table_style_selector_profile(Some(0)).unwrap();
        assert!(unsupported.unsupported_character_properties);

        let mut paragraph = observed_table_style_formatting();
        let mut papx = vec![0, 0];
        papx.extend(cnf(
            0xc666,
            table_style_condition::FIRST_ROW,
            &[0x03, 0x24, 1],
        ));
        paragraph.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = leaked(papx);
        paragraph
            .resolve_paragraph_with_table(7, table_key(0), 0, 0, &[])
            .unwrap();
        assert!(paragraph.unsupported_paragraph_properties);

        let mut table = observed_table_style_formatting();
        let table_shading = [0x87, 0xd6, 10, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
        table.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .tapx = leaked(cnf(
            0xd66a,
            table_style_condition::FIRST_ROW,
            &table_shading,
        ));
        let _ = table.table_style_selector_profile(Some(0)).unwrap();
        assert!(table.unsupported_table_properties);

        let mut invalid_band = observed_table_style_formatting();
        invalid_band.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .tapx = &[0x88, 0x34, 0];
        assert!(invalid_band.table_style_selector_profile(Some(0)).is_err());
    }

    #[test]
    fn invalid_table_tapx_never_publishes_a_partial_profile() {
        // A valid band before an invalid property must not survive a failed
        // build in the bounded profile cache.
        for invalid in [
            vec![0x35, 0x08, 1],
            vec![0x60, 0xd6, 10, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
            vec![0x87, 0xd6, 9, 0, 0, 0, 0, 0, 0, 0, 0, 0],
        ] {
            let mut formatting = observed_table_style_formatting();
            let mut bytes = vec![0x88, 0x34, 3];
            bytes.extend(invalid);
            formatting.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = leaked(bytes);
            assert!(formatting.table_style_selector_profile(Some(0)).is_err());
            assert!(formatting.table_style_cache.is_empty());
            formatting.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = &[0x88, 0x34, 1];
            assert_eq!(
                formatting.table_style_selector_profile(Some(0)).unwrap(),
                (Some(1), None, 0)
            );
        }
    }

    #[test]
    fn supported_conditional_inheritance_and_conflicting_bands_are_independent() {
        // Office controls establish inherited supported CCnf composition.
        // Conflicting inherited band widths remain a separate unsupported
        // TAPX property.
        let mut conditional = conditional_color_formatting();
        conditional.table_style_selector_profile(Some(1)).unwrap();
        let mut properties = Properties::default();
        conditional
            .apply_table_character_style(
                &mut properties,
                Some(TableFormattingKey {
                    selected_style: 1,
                    matches: [
                        None,
                        None,
                        None,
                        Some(table_style_condition::FIRST_ROW),
                        None,
                    ],
                }),
            )
            .unwrap();
        assert_eq!(properties.direct_color().as_deref(), Some("00ffff"));
        assert!(!conditional.unsupported_character_properties);

        for (child_width, unsupported) in [(1, false), (2, true)] {
            let mut formatting = observed_table_style_formatting();
            formatting.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = &[0x88, 0x34, 1];
            formatting.styles[1]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = leaked(vec![0x88, 0x34, child_width]);
            formatting.table_style_selector_profile(Some(1)).unwrap();
            assert_eq!(formatting.unsupported_table_properties, unsupported);
        }
    }

    fn resolved_alignment(resolved: &ResolvedParagraph) -> String {
        resolved.properties.direct_paragraph().alignment
    }

    #[test]
    fn table_papx_alignment_uses_embedded_style_index_and_observed_descendant_priority() {
        // Word-produced LTR controls establish these base/child/grandchild and
        // reverse-value results. The test is deliberately limited to PJc and
        // does not generalize the 2.4.6.5 array wording to other PAPX.
        let mut formatting = observed_table_style_formatting();
        for (table_style, expected) in [
            (0, "left"),
            (1, "center"),
            (2, "left"),
            (3, "right"),
            (4, "right"),
            (5, "left"),
            (6, "right"),
        ] {
            let resolved = formatting
                .resolve_paragraph_with_table(7, table_key(table_style), 0, 0, &[])
                .unwrap();
            assert_eq!(
                resolved_alignment(&resolved),
                expected,
                "table style {table_style}"
            );
        }

        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = &[1, 0, 0x03, 0x24, 0];
        formatting.paragraph_layout_cache.clear();
        formatting.table_style_cache.clear();
        let error = match formatting.resolve_paragraph_with_table(7, table_key(0), 0, 0, &[]) {
            Err(error) => error,
            Ok(_) => panic!("mismatched embedded table style index must fail"),
        };
        assert!(error.contains("mismatched style index"), "{error}");
    }

    #[test]
    fn empty_numbering_history_cannot_bypass_paragraph_style_placement_rules() {
        let mut operand = [0u8; 129];
        operand[0] = 128;
        let prl = [vec![0x45, 0xc6], operand.to_vec()].concat();
        let error = empty()
            .apply_paragraph_from(
                &mut paragraph::Properties::default(),
                &prl,
                paragraph::FrameOrigin::ParagraphStyle(0),
            )
            .err()
            .unwrap();
        assert!(error.contains("placed in a paragraph style"), "{error}");
        let mut formatting = observed_table_style_formatting();
        formatting.styles[7].as_mut().unwrap().papx = leaked(prl.clone());
        assert!(formatting
            .resolve_paragraph_with_table(7, None, 0, 0, &[])
            .is_err());
        for origin in [
            paragraph::FrameOrigin::Papx { fc: 0 },
            paragraph::FrameOrigin::Piece { fc: 0, prm: 1 },
        ] {
            empty()
                .apply_paragraph_from(&mut paragraph::Properties::default(), &prl, origin)
                .unwrap();
        }
    }

    #[test]
    fn redundant_physical_table_alignment_normalizes_only_to_equivalent_later_logical_alignment() {
        for (sprms, alignment, unsupported) in [
            (
                vec![0x03, 0x24, 3, 0x14, 0xa4, 80, 0, 0x61, 0x24, 3],
                "justify",
                false,
            ),
            (vec![0x03, 0x24, 1, 0x61, 0x24, 1], "center", false),
            (vec![0x61, 0x24, 3, 0x03, 0x24, 3], "justify", true),
            (vec![0x03, 0x24, 2, 0x61, 0x24, 3], "justify", true),
            (vec![0x03, 0x24, 4, 0x61, 0x24, 4], "distribute", true),
            (vec![0x03, 0x24, 3], "left", true),
        ] {
            let mut formatting = observed_table_style_formatting();
            formatting.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .papx = leaked([vec![0, 0], sprms].concat());
            let resolved = formatting
                .resolve_paragraph_with_table(7, table_key(0), 0, 0, &[])
                .unwrap();
            assert_eq!(resolved_alignment(&resolved), alignment);
            assert_eq!(formatting.unsupported_paragraph_properties, unsupported);
            if !unsupported && alignment == "justify" {
                assert_eq!(resolved.properties.direct_paragraph().space_after, 4.0);
            }
        }
        let mut invalid = observed_table_style_formatting();
        invalid.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = &[0, 0, 0x03, 0x24, 6, 0x61, 0x24, 3];
        assert!(invalid
            .resolve_paragraph_with_table(7, table_key(0), 0, 0, &[])
            .is_err());
        let mut inherited = observed_table_style_formatting();
        inherited.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = &[0, 0, 0x03, 0x24, 1];
        inherited
            .resolve_paragraph_with_table(7, table_key(1), 0, 0, &[])
            .unwrap();
        assert!(inherited.unsupported_paragraph_properties);
    }

    #[test]
    fn conditional_pjc_layers_in_selector_order_and_direct_formatting_wins() {
        let mut formatting = observed_table_style_formatting();
        let sets = formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap();
        let mut papx = vec![0, 0, 0x61, 0x24, 0];
        for (condition, value) in [
            (table_style_condition::HORIZONTAL_ODD, 1),
            (table_style_condition::VERTICAL_ODD, 2),
            (table_style_condition::FIRST_COLUMN, 1),
            (table_style_condition::FIRST_ROW, 2),
            (table_style_condition::TOP_LEFT, 1),
        ] {
            papx.extend(cnf(0xc666, condition, &[0x61, 0x24, value]));
        }
        sets.papx = leaked(papx);

        assert_eq!(
            formatting.table_style_selector_profile(Some(0)).unwrap().2,
            table_style_condition::HORIZONTAL_ODD
                | table_style_condition::VERTICAL_ODD
                | table_style_condition::FIRST_COLUMN
                | table_style_condition::FIRST_ROW
                | table_style_condition::TOP_LEFT
        );
        let key = Some(TableFormattingKey {
            selected_style: 0,
            matches: [
                Some(table_style_condition::HORIZONTAL_ODD),
                Some(table_style_condition::VERTICAL_ODD),
                Some(table_style_condition::FIRST_COLUMN),
                Some(table_style_condition::FIRST_ROW),
                Some(table_style_condition::TOP_LEFT),
            ],
        });
        let resolved = formatting
            .resolve_paragraph_with_table(7, key, 0, 0, &[])
            .unwrap();
        assert_eq!(resolved_alignment(&resolved), "center");

        let direct_right = &[0x61, 0x24, 2][..];
        let resolved = formatting
            .resolve_paragraph_with_table(7, key, 0, 1, &[direct_right])
            .unwrap();
        assert_eq!(resolved_alignment(&resolved), "right");
        assert!(!formatting.unsupported_paragraph_properties);

        let direct_bidi = &[0x41, 0x24, 1][..];
        let resolved = formatting
            .resolve_paragraph_with_table(7, key, 0, 1, &[direct_bidi])
            .unwrap();
        assert_eq!(resolved_alignment(&resolved), "left");
        assert!(formatting.unsupported_paragraph_properties);
    }

    #[test]
    fn table_style_spacing_reaches_paragraphs_with_descendant_and_direct_overrides() {
        let mut formatting = observed_table_style_formatting();
        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = &[0, 0, 0x13, 0xa4, 240, 0, 0x14, 0xa4, 120, 0];
        formatting.styles[1]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = &[1, 0, 0x14, 0xa4, 180, 0];
        let inherited = formatting
            .direct_paragraph(7, table_key(1), 0, 0, &[])
            .unwrap()
            .paragraph;
        assert_eq!((inherited.space_before, inherited.space_after), (12.0, 9.0));
        let cleared = formatting
            .direct_paragraph(7, table_key(1), 0, 1, &[&[0x13, 0xa4, 0, 0]])
            .unwrap()
            .paragraph;
        assert_eq!((cleared.space_before, cleared.space_after), (0.0, 9.0));

        let mut paragraph_style = observed_table_style_formatting();
        paragraph_style.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = &[0, 0, 0x13, 0xa4, 240, 0, 0x14, 0xa4, 120, 0];
        paragraph_style.styles[7].as_mut().unwrap().papx = &[0x14, 0xa4, 60, 0];
        let overridden = paragraph_style
            .direct_paragraph(7, table_key(0), 0, 0, &[])
            .unwrap()
            .paragraph;
        assert_eq!(
            (overridden.space_before, overridden.space_after),
            (12.0, 3.0)
        );
    }

    #[test]
    fn table_style_pjc80_is_gated_and_does_not_create_condition_presence() {
        let mut unconditional = observed_table_style_formatting();
        unconditional.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = &[0, 0, 0x03, 0x24, 1];
        let resolved = unconditional
            .resolve_paragraph_with_table(7, table_key(0), 0, 0, &[])
            .unwrap();
        assert_eq!(resolved_alignment(&resolved), "left");
        assert!(unconditional.unsupported_paragraph_properties);

        let mut conditional = observed_table_style_formatting();
        conditional.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = leaked(
            [
                &[0, 0][..],
                cnf(0xc666, table_style_condition::FIRST_ROW, &[0x03, 0x24, 1]).as_slice(),
            ]
            .concat(),
        );
        assert_eq!(
            conditional.table_style_selector_profile(Some(0)).unwrap().2,
            0
        );
        assert!(conditional.unsupported_paragraph_properties);
    }

    #[test]
    fn inherited_conditional_pjc_overrides_child_unconditional_alignment() {
        let mut formatting = observed_table_style_formatting();
        let mut papx = vec![0, 0];
        papx.extend(cnf(
            0xc666,
            table_style_condition::FIRST_ROW,
            &[0x61, 0x24, 2],
        ));
        formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap()
            .papx = leaked(papx);
        let key = TableFormattingKey {
            selected_style: 1,
            matches: [
                None,
                None,
                None,
                Some(table_style_condition::FIRST_ROW),
                None,
            ],
        };
        let resolved = formatting
            .resolve_paragraph_with_table(7, Some(key), 0, 0, &[])
            .unwrap();
        assert_eq!(resolved_alignment(&resolved), "right");
        assert!(!formatting.unsupported_paragraph_properties);
    }

    #[test]
    fn cached_table_alignment_profile_is_reused_across_paragraph_contexts() {
        let mut formatting = observed_table_style_formatting();
        formatting.styles.push(Some(Style {
            base: 0xfff,
            kind: 1,
            chpx: &[],
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        }));

        formatting
            .resolve_paragraph_with_table(7, table_key(1), 0, 0, &[])
            .unwrap();
        let before = formatting.budget.remaining();
        let resolved = formatting
            .resolve_paragraph_with_table(9, table_key(1), 0, 0, &[])
            .unwrap();
        let after = formatting.budget.remaining();

        // Only the new ordinary paragraph-style chain consumes one operation;
        // the cached table chain and its PAPX/UPX are not scanned again.
        assert_eq!(before - after, 1);
        assert_eq!(resolved_alignment(&resolved), "center");
    }

    #[test]
    fn direct_projection_layers_observed_table_color_and_ltr_alignment_before_higher_sources() {
        let mut formatting = observed_table_style_formatting();

        // Resolve two table identities through the same paragraph style. This
        // exercises both table-aware caches through the typed projection seam.
        let base = formatting
            .direct_paragraph(7, table_key(0), 0, 0, &[])
            .unwrap()
            .paragraph;
        assert_eq!(base.alignment, "left");
        assert_eq!(base.paragraph_mark_color.as_deref(), Some("ff0000"));
        let child = formatting
            .direct_paragraph(7, table_key(1), 0, 0, &[])
            .unwrap()
            .paragraph;
        assert_eq!(child.alignment, "center");
        assert_eq!(child.paragraph_mark_color.as_deref(), Some("0000ff"));
        let empty_child = formatting
            .direct_text_run(7, table_key(2), 0, 0, &[], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(empty_child.color.as_deref(), Some("ff0000"));
        let grandchild = formatting
            .direct_text_run(7, table_key(3), 0, 0, &[], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(grandchild.color.as_deref(), Some("008000"));
        let nondefault_empty_child = formatting
            .direct_text_run(7, table_key(6), 0, 0, &[], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(nondefault_empty_child.color.as_deref(), Some("008000"));

        // MS-DOC 2.4.6.6 places direct CHPX after the table and paragraph
        // styles. This direct black Ccv is the only direct override established
        // by the Office control; no direct-alignment claim is made from it.
        let black = [0x70, 0x68, 0, 0, 0, 0];
        let direct = formatting
            .direct_text_run(7, table_key(1), 0, 1, &[&black], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(direct.color.as_deref(), Some("000000"));

        // Character styles sit above the table contribution; CPlain then
        // returns to the table-aware paragraph baseline, preserving red.
        let select_blue_then_plain = [0x30, 0x4a, 8, 0, 0x33, 0x2a, 0];
        let reset = formatting
            .direct_text_run(
                7,
                table_key(0),
                0,
                1,
                &[&select_blue_then_plain],
                "x".into(),
            )
            .unwrap()
            .unwrap();
        assert_eq!(reset.color.as_deref(), Some("ff0000"));

        // Table PAPX alignment is currently bounded to the observed LTR case.
        let rtl = [0x41, 0x24, 1];
        let paragraph = formatting
            .direct_paragraph(7, table_key(4), 0, 1, &[&rtl])
            .unwrap()
            .paragraph;
        assert_eq!(paragraph.alignment, "left");
        assert!(formatting.unsupported_paragraph_properties);

        // The ordinary paragraph style and direct PAPX retain their normative
        // positions above the table contribution.
        formatting.styles[7].as_mut().unwrap().chpx = &[0x70, 0x68, 0x80, 0x00, 0x80, 0x00];
        formatting.styles[7].as_mut().unwrap().papx = &[0x03, 0x24, 1];
        formatting.paragraph_cache.clear();
        formatting.paragraph_layout_cache.clear();
        let styled = formatting
            .direct_paragraph(7, table_key(4), 0, 0, &[])
            .unwrap()
            .paragraph;
        assert_eq!(styled.alignment, "center");
        assert_eq!(styled.paragraph_mark_color.as_deref(), Some("800080"));
        let direct_left = [0x03, 0x24, 0];
        let direct = formatting
            .direct_paragraph(7, table_key(1), 0, 1, &[&direct_left])
            .unwrap()
            .paragraph;
        assert_eq!(direct.alignment, "left");
    }

    #[test]
    fn unsupported_table_style_properties_keep_the_admission_gates_closed() {
        let mut formatting = observed_table_style_formatting();
        let sets = formatting.styles[0]
            .as_mut()
            .unwrap()
            .table
            .as_mut()
            .unwrap();
        sets.tapx = &[0x04, 0x34, 1];
        sets.papx = &[0, 0, 0x41, 0x24, 1];
        sets.chpx = &[0x35, 0x08, 1];

        let _ = formatting
            .direct_paragraph(7, table_key(0), 0, 0, &[])
            .unwrap();
        assert!(formatting.unsupported_table_properties);
        assert!(formatting.unsupported_paragraph_properties);
        assert!(formatting.unsupported_character_properties);
    }

    #[test]
    fn table_aware_formatting_caches_have_a_fixed_entry_bound() {
        let mut formatting = empty();
        for id in 0..=MAX_TABLE_AWARE_CACHE_ENTRIES {
            let embedded_style = Box::leak(
                u16::try_from(id)
                    .unwrap()
                    .to_le_bytes()
                    .to_vec()
                    .into_boxed_slice(),
            );
            formatting
                .styles
                .push(observed_table_style(0xfff, embedded_style, &[]));
            if id == 0x000b {
                formatting.styles[id]
                    .as_mut()
                    .unwrap()
                    .table
                    .as_mut()
                    .unwrap()
                    .tapx = &[0x17, 0xf6, 3, 0, 0];
            }
        }
        let paragraph_style = formatting.styles.len();
        formatting.styles.push(Some(Style {
            base: 0xfff,
            kind: 1,
            chpx: &[],
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        }));

        for table_style in 0..=MAX_TABLE_AWARE_CACHE_ENTRIES {
            let paragraph = formatting
                .direct_paragraph(paragraph_style, table_key(table_style), 0, 0, &[])
                .unwrap()
                .paragraph;
            assert_eq!(paragraph.alignment, "left");
        }
        assert!(formatting.paragraph_cache.len() <= MAX_TABLE_AWARE_CACHE_ENTRIES);
        assert!(formatting.paragraph_layout_cache.len() <= MAX_TABLE_AWARE_CACHE_ENTRIES);
        assert!(formatting.table_style_cache.len() <= MAX_TABLE_AWARE_CACHE_ENTRIES);
    }

    #[test]
    fn retains_short_table_style_papx_losslessly_and_rejects_truncated_lpupx() {
        for papx in [&[][..], &[0x01][..]] {
            let bytes = stylesheet_with_property_sets(10, 3, &[&[0x11], papx, &[0x31]]);
            let (_, styles) = read_styles(&bytes).unwrap();
            assert_eq!(
                styles[0].as_ref().unwrap().table.as_ref().unwrap().papx,
                papx
            );
        }

        let mut bytes = stylesheet_with_property_sets(10, 3, &[&[0x11], &[0, 0], &[0x31]]);
        let papx_length = 22 + 10 + 4 + 2 + 1 + 1;
        bytes[papx_length..papx_length + 2].copy_from_slice(&u16::MAX.to_le_bytes());
        let error = read_styles(&bytes)
            .err()
            .expect("truncated LPUpxPapx must fail");
        assert!(error.contains("truncated Word style properties"), "{error}");
    }

    #[test]
    fn enforces_only_the_table_style_property_set_count() {
        for count in [0, 1, 2, 4] {
            let sets = vec![&[][..]; count];
            let bytes = stylesheet_with_property_sets(10, 3, &sets);
            let error = read_styles(&bytes)
                .err()
                .expect("invalid table cupx must fail");
            assert!(error.contains("table style property set count"), "{error}");
        }

        assert!(read_styles(&stylesheet_with_property_sets(10, 1, &[&[0, 0], &[], &[]],)).is_ok());
        assert!(read_styles(&stylesheet_with_property_sets(18, 2, &[&[], &[]])).is_ok());
    }

    #[test]
    fn paragraph_and_character_style_acquisition_remains_unchanged() {
        let paragraph = stylesheet_with_property_sets(10, 1, &[&[0x34, 0x12, 0x21], &[0x31]]);
        let (_, styles) = read_styles(&paragraph).unwrap();
        let style = styles[0].as_ref().unwrap();
        assert!(style.table.is_none());
        assert_eq!(style.papx, [0x21]);
        assert_eq!(style.chpx, [0x31]);

        let character = stylesheet_with_property_sets(18, 2, &[&[0x41]]);
        let (_, styles) = read_styles(&character).unwrap();
        let style = styles[0].as_ref().unwrap();
        assert!(style.table.is_none());
        assert!(style.papx.is_empty());
        assert_eq!(style.chpx, [0x41]);
    }

    #[test]
    fn reads_raw_style_language_compatibility_from_both_std_base_sizes() {
        for base_size in [10, 18] {
            for kind in [1, 2] {
                for bits in 0..4u16 {
                    let grfstd = 0xf000 | (bits << 2);
                    let bytes = stylesheet_with_style_flags(base_size, &[(0x0fff, kind, grfstd)]);
                    let (_, styles) = read_styles(&bytes).unwrap();
                    let style = styles[0].as_ref().unwrap();
                    assert_eq!(style.kind, kind);
                    let facts = style.language_compatibility;
                    assert_eq!(facts.f97_lids_set, bits & 1 != 0);
                    assert_eq!(facts.f_copy_lang, bits & 2 != 0);
                    assert_eq!(facts.compatibility_lids_applied(), bits & 1 != 0);
                    assert_eq!(
                        facts.copy_language(),
                        (bits & 1 != 0).then_some(bits & 2 != 0)
                    );
                }
            }
        }
    }

    #[test]
    fn style_language_compatibility_is_per_style_and_strictly_bounded() {
        for kind in [1, 2] {
            let bytes =
                stylesheet_with_style_flags(10, &[(0x0fff, kind, 0x000c), (0, kind, 0x0008)]);
            let (_, styles) = read_styles(&bytes).unwrap();
            assert_eq!(styles[0].as_ref().unwrap().base, 0x0fff);
            assert_eq!(styles[1].as_ref().unwrap().base, 0);
            assert_eq!(styles[0].as_ref().unwrap().kind, kind);
            assert_eq!(styles[1].as_ref().unwrap().kind, kind);
            let mut formatting = empty();
            formatting.styles = styles;
            assert_eq!(
                formatting
                    .style_language_compatibility(0)
                    .unwrap()
                    .copy_language(),
                Some(true)
            );
            // The derived style's raw bits are its own; inheritance is not
            // applied during acquisition, and fCopyLang is ignored while
            // f97LidsSet=false.
            let derived = formatting.style_language_compatibility(1).unwrap();
            assert!(!derived.compatibility_lids_applied());
            assert_eq!(derived.copy_language(), None);
            assert!(formatting.style_language_compatibility(14).is_none());
            assert!(formatting.style_language_compatibility(15).is_none());
        }

        for base_size in [10, 18] {
            let mut short_header = stylesheet_with_style_flags(base_size, &[]);
            short_header[0..2].copy_from_slice(&17u16.to_le_bytes());
            assert!(read_styles(&short_header).is_err());

            let mut short_std = stylesheet_with_style_flags(base_size, &[(0x0fff, 1, 0)]);
            short_std[20..22].copy_from_slice(&(base_size - 2).to_le_bytes());
            assert!(read_styles(&short_std).is_err());
        }
    }

    fn with_direct_paragraph_runs(
        runs: &[(u32, u32, Vec<u8>)],
        data: Vec<u8>,
    ) -> Formatting<'static> {
        assert!(!runs.is_empty());
        assert!(runs
            .windows(2)
            .all(|pair| pair[0].1 == pair[1].0 && pair[0].0 < pair[0].1));
        assert!(runs.last().unwrap().0 < runs.last().unwrap().1);
        let mut word = vec![0u8; 1024];
        let table: Vec<u8> = [runs[0].0, runs.last().unwrap().1, 1]
            .into_iter()
            .flat_map(u32::to_le_bytes)
            .collect();
        word[0x106..0x10a].copy_from_slice(&12u32.to_le_bytes());
        let page = &mut word[512..1024];
        for (index, (start, _, _)) in runs.iter().enumerate() {
            page[index * 4..index * 4 + 4].copy_from_slice(&start.to_le_bytes());
        }
        let count = runs.len();
        page[count * 4..count * 4 + 4].copy_from_slice(&runs.last().unwrap().1.to_le_bytes());
        let bx = (count + 1) * 4;
        let mut payload = (bx + count * 13 + 1) & !1;
        for (index, (_, _, properties)) in runs.iter().enumerate() {
            if properties.is_empty() {
                continue;
            }
            page[bx + index * 13] = (payload / 2) as u8;
            if properties.len() % 2 == 0 {
                page[payload] = 0;
                page[payload + 1] = (properties.len() / 2) as u8;
                page[payload + 2..payload + 2 + properties.len()].copy_from_slice(properties);
                payload += 2 + properties.len();
            } else {
                page[payload] = properties.len().div_ceil(2) as u8;
                page[payload + 1..payload + 1 + properties.len()].copy_from_slice(properties);
                payload += 1 + properties.len();
            }
            payload = (payload + 1) & !1;
            assert!(payload < 511);
        }
        page[511] = count as u8;
        // The index borrows its inputs, so leak this small test fixture.
        Formatting::read(
            Box::leak(word.into_boxed_slice()),
            Box::leak(table.into_boxed_slice()),
            Box::leak(data.into_boxed_slice()),
        )
        .unwrap()
    }

    fn with_direct_paragraph(properties: &[u8]) -> Formatting<'static> {
        with_direct_paragraph_runs(&[(100, 110, properties.to_vec())], Vec::new())
    }

    fn test_prl(code: u16, operand: &[u8]) -> Vec<u8> {
        [code.to_le_bytes().as_slice(), operand].concat()
    }

    fn test_prc_data(grpprl: Vec<u8>) -> Vec<u8> {
        assert!(grpprl.len() >= 10);
        let mut data = Vec::with_capacity(2 + grpprl.len());
        data.extend(u16::try_from(grpprl.len()).unwrap().to_le_bytes());
        data.extend(grpprl);
        data
    }

    fn level_bidi_formatting(value: u8) -> numbering::Tables<'static> {
        numbering::Tables {
            lists: vec![numbering::List {
                id: 42,
                styles: [0xfff; 9],
                auto_number: false,
                levels: vec![numbering::Level {
                    start: Some(1),
                    format: 0,
                    justification: 0,
                    legal: false,
                    restart: Some(0),
                    follow: 0,
                    papx: Box::leak(vec![0x41, 0x24, value, 0x03, 0x24, 2].into_boxed_slice()),
                    chpx: &[],
                    text: &[0, 0, b'.', 0],
                    placeholders: [Some((1, 0)), None, None, None, None, None, None, None, None],
                }],
            }],
            overrides: vec![numbering::Override {
                list_index: 0,
                first_cp: None,
                auto_number_field: None,
                levels: vec![],
            }],
        }
    }

    fn level_paragraph_formatting(papx: Vec<u8>) -> numbering::Tables<'static> {
        let mut tables = level_bidi_formatting(0);
        tables.lists[0].levels[0].papx = Box::leak(papx.into_boxed_slice());
        tables
    }

    fn list_piece(ilfo: i16) -> Vec<u8> {
        [vec![0x0b, 0x46], ilfo.to_le_bytes().to_vec()].concat()
    }

    #[test]
    fn a_list_reference_without_its_lfo_leaves_the_paragraph_unlisted() {
        // MS-DOC 2.4.6.3 part 1 step 3: the algorithm ends with no list
        // formatting. These tables hold no LFO at all.
        let plain = empty().direct_paragraph(0, None, 0, 1, &[&[]]).unwrap();
        for ilfo in [1, 5, -3] {
            let mut formatting = empty();
            crate::rejection::take_best_effort();
            let listed = formatting
                .direct_paragraph(0, None, 0, 1, &[&list_piece(ilfo)])
                .unwrap();
            assert!(listed.numbering.is_none(), "{ilfo}");
            assert_eq!(
                serde_json::to_value(listed.paragraph).unwrap(),
                serde_json::to_value(&plain.paragraph).unwrap(),
                "{ilfo}"
            );
            assert!(!formatting.unsupported_paragraph_properties);
            assert!(crate::rejection::take_best_effort().contains(&(
                crate::rejection::BestEffort::IgnoredValue,
                "Word paragraph references a missing list override"
            )));
        }
    }

    #[test]
    fn direct_paragraph_preserves_piece_reference_errors_and_unsupported_flags() {
        let mut formatting = empty();
        let error = match formatting.direct_paragraph(0, None, 0, 1, &[]) {
            Ok(_) => panic!("invalid piece reference unexpectedly resolved"),
            Err(error) => error,
        };
        assert!(error.contains("outside CLX"), "{error}");
        assert!(!formatting.unsupported_paragraph_properties);
        assert!(!formatting.unsupported_piece_properties);

        // A defined property without a projection keeps its gate.
        let unsupported = [0x65, 0x64, 0, 0, 0, 0];
        let mut formatting = empty();
        formatting
            .direct_paragraph(0, None, 0, 1, &[&unsupported])
            .unwrap();
        assert!(formatting.unsupported_paragraph_properties);
        // An opcode MS-DOC does not define is skipped.
        let undefined = [0x00, 0x24, 0];
        let mut formatting = empty();
        crate::rejection::take_best_effort();
        let skipped = formatting
            .direct_paragraph(0, None, 0, 1, &[&undefined])
            .unwrap()
            .paragraph;
        let plain = empty()
            .direct_paragraph(0, None, 0, 1, &[&[]])
            .unwrap()
            .paragraph;
        assert_eq!(
            serde_json::to_value(skipped).unwrap(),
            serde_json::to_value(plain).unwrap()
        );
        assert!(!formatting.unsupported_paragraph_properties);
        assert!(crate::rejection::take_best_effort().contains(&(
            crate::rejection::BestEffort::Skipped,
            "unknown Word property"
        )));
    }

    #[test]
    fn marker_font_validation_happens_at_direct_numbering_activation() {
        let piece = list_piece(1);
        let mut formatting = empty();
        formatting.numbering = level_bidi_formatting(1);
        formatting.numbering.lists[0].levels[0].chpx =
            Box::leak(vec![0x4f, 0x4a, 1, 0].into_boxed_slice());
        // Paragraph resolution retains the marker; its font reference is
        // validated only when the list marker is projected.
        let direct = formatting
            .direct_paragraph(0, None, 0, 1, &[&piece])
            .unwrap();
        let (reference, marker) = direct.numbering.expect("resolved numbering");
        let mut store = numbering::direct::Store::default();
        let error = formatting
            .direct_numbering(&mut store, reference, &marker, &direct.paragraph)
            .unwrap_err();
        assert!(
            error.contains("font index outside empty font table"),
            "{error}"
        );
    }

    #[test]
    fn only_an_inserted_mark_marks_its_list_label() {
        let mut formatting = empty();
        formatting.numbering = level_bidi_formatting(1);
        // SttbfRMark naming one author, "A".
        formatting.revision_authors = Some(&[0xff, 0xff, 1, 0, 0, 0, 1, 0, b'A', 0][..]).into();
        for (toggle, expected) in [(0x01, Some("A")), (0x00, None)] {
            let piece = [list_piece(1), vec![toggle, 0x08, 1]].concat();
            let direct = formatting
                .direct_paragraph(0, None, 0, 1, &[&piece])
                .unwrap();
            let (reference, marker) = direct.numbering.expect("resolved numbering");
            let mut store = numbering::direct::Store::default();
            let numbering = formatting
                .direct_numbering(&mut store, reference, &marker, &direct.paragraph)
                .unwrap();
            assert_eq!(
                numbering.font_facts.unwrap().inserted_by.as_deref(),
                expected
            );
        }
    }

    /// sprmPNumRM with fNumRM set, xst "<placeholder>." and pnbr[0] `number`.
    fn numbering_revision(number: u32) -> Vec<u8> {
        let mut operand = vec![0u8; 129];
        operand[0] = 128;
        operand[1] = 1;
        operand[9] = 1; // rgbxchNums[0]: xst position 1
        operand[29..33].copy_from_slice(&number.to_le_bytes());
        operand[65] = 2; // cch
        operand[67..71].copy_from_slice(&[0, 0, b'.', 0]);
        test_prl(0xc645, &operand)
    }

    #[test]
    fn numbering_revision_keeps_the_current_numbering() {
        // Whatever the prior label, the paragraph shows its current number.
        for (prior, format) in [(1, 0), (2, 0), (1, 5)] {
            let piece = [list_piece(1), numbering_revision(prior)].concat();
            let mut formatting = empty();
            formatting.numbering = level_bidi_formatting(0);
            formatting.numbering.lists[0].levels[0].format = format;
            crate::rejection::take_best_effort();
            let direct = formatting
                .direct_paragraph(0, None, 0, 1, &[&piece])
                .unwrap();
            let (reference, marker) = direct.numbering.expect("resolved numbering");
            let mut store = numbering::direct::Store::default();
            let numbering = formatting
                .direct_numbering(&mut store, reference, &marker, &direct.paragraph)
                .unwrap();
            assert_eq!(numbering.text, "1.");
            assert!(!formatting.unsupported_paragraph_properties);
            assert!(crate::rejection::take_best_effort().contains(&(
                crate::rejection::BestEffort::Skipped,
                "direct DOC model encountered a numbering revision"
            )));
        }
        // A previously numbered paragraph without current numbering stays
        // unnumbered.
        let mut formatting = empty();
        let direct = formatting
            .direct_paragraph(0, None, 0, 1, &[&numbering_revision(1)])
            .unwrap();
        assert!(direct.numbering.is_none());
        assert!(!formatting.unsupported_paragraph_properties);
    }

    /// The direct paragraph at FC 100 with a list-selecting piece.
    fn listed_paragraph(formatting: &mut Formatting<'static>, piece: &[u8]) -> DocParagraph {
        formatting
            .direct_paragraph(0, None, 100, 1, &[piece])
            .unwrap()
            .paragraph
    }

    #[test]
    fn direct_absolute_indent_axes_replay_after_list_in_last_write_order() {
        let mut f = with_direct_paragraph(&[
            0, 0, 0x41, 0x24, 1, // direct RTL
            0x0e, 0x84, 0xd0, 0x02, // physical right 720 => RTL logical left
            0x5e, 0x84, 0x68, 0x01, // later logical left 360 wins
            0x0f, 0x84, 0xf0, 0x00, // physical left 240 => RTL logical right
            0x5d, 0x84, 0xe0, 0x01, // later logical right 480 wins
        ]);
        f.numbering =
            level_paragraph_formatting(vec![0x5e, 0x84, 0xd0, 0x02, 0x5d, 0x84, 0xd0, 0x02]);
        let paragraph = listed_paragraph(&mut f, &list_piece(1));
        assert_eq!(paragraph.bidi, Some(true));
        assert_eq!(
            (paragraph.indent_left, paragraph.indent_right),
            (18.0, 24.0)
        );
    }

    #[test]
    fn direct_zero_and_first_line_replay_but_absent_axis_inherits_list() {
        let mut f = with_direct_paragraph(&[
            0, 0, 0x0f, 0x84, 0, 0, // explicit physical-left zero
            0x60, 0x84, 0x68, 0x01, // explicit first line +360
        ]);
        f.numbering = level_paragraph_formatting(vec![
            0x5e, 0x84, 0xd0, 0x02, // list left 720
            0x5d, 0x84, 0x68, 0x01, // list right 360 (must remain: absent direct)
            0x60, 0x84, 0x98, 0xfe, // list hanging 360
        ]);
        let paragraph = listed_paragraph(&mut f, &list_piece(1));
        assert_eq!(
            (
                paragraph.indent_left,
                paragraph.indent_right,
                paragraph.indent_first
            ),
            (0.0, 18.0, 18.0)
        );
    }

    #[test]
    fn ltr_physical_logical_and_first_line_use_latest_direct_writes() {
        let mut f = with_direct_paragraph(&[
            0, 0, 0x0f, 0x84, 0xd0, 0x02, // physical left 720
            0x5e, 0x84, 0xa0, 0x05, // later logical left 1440
            0x11, 0x84, 0x68, 0x01, // first80 +360
            0x60, 0x84, 0x98, 0xfe, // later first -360
        ]);
        f.numbering = level_paragraph_formatting(vec![0x5e, 0x84, 0x68, 0x01, 0x60, 0x84, 0, 0]);
        let paragraph = listed_paragraph(&mut f, &list_piece(1));
        assert_eq!(
            (paragraph.indent_left, paragraph.indent_first),
            (72.0, -18.0)
        );
    }

    #[test]
    fn pcd_absolute_indent_is_the_later_direct_layer() {
        let mut f = with_direct_paragraph(&[0, 0, 0x5e, 0x84, 0xd0, 0x02]);
        f.numbering = level_paragraph_formatting(vec![0x5e, 0x84, 0x68, 0x01]);
        let piece = [list_piece(1), vec![0x5e, 0x84, 0xa0, 0x05]].concat();
        assert_eq!(listed_paragraph(&mut f, &piece).indent_left, 72.0);
    }

    #[test]
    fn repeated_same_axis_writes_never_evict_an_unchanged_opposite_axis() {
        let mut bytes = vec![
            0, 0, 0x41, 0x24, 1, // RTL
            0x0e, 0x84, 0, 0, // physical right zero => RTL logical left
        ];
        for value in 1_i16..=7 {
            bytes.extend([0x0f, 0x84]); // repeatedly replace physical left
            bytes.extend(value.to_le_bytes());
        }
        let mut f = with_direct_paragraph(&bytes);
        f.numbering =
            level_paragraph_formatting(vec![0x5e, 0x84, 0xd0, 0x02, 0x5d, 0x84, 0xd0, 0x02]);
        let paragraph = listed_paragraph(&mut f, &list_piece(1));
        assert_eq!((paragraph.indent_left, paragraph.indent_right), (0.0, 0.35));
    }

    #[test]
    fn all_six_codes_survive_when_pcd_repeats_one_papx_code() {
        let mut f = with_direct_paragraph(&[
            0, 0, 0x0e, 0x84, 10, 0, 0x0f, 0x84, 20, 0, 0x5d, 0x84, 30, 0, 0x5e, 0x84, 40, 0, 0x11,
            0x84, 50, 0, 0x60, 0x84, 60, 0,
        ]);
        f.numbering = level_paragraph_formatting(vec![0x5e, 0x84, 0xd0, 0x02]);
        let piece = [list_piece(1), vec![0x0e, 0x84, 70, 0]].concat();
        let paragraph = listed_paragraph(&mut f, &piece);
        // PCD's repeated physical-right code moves last without dropping the
        // other five distinct codes; logical-left remains later for LTR left.
        assert_eq!(
            (
                paragraph.indent_left,
                paragraph.indent_right,
                paragraph.indent_first
            ),
            (2.0, 3.5, 3.0)
        );
    }

    #[test]
    fn negative_list_reference_preservation_stays_authoritative() {
        let mut f = with_direct_paragraph(&[0, 0, 0x5e, 0x84, 0xd0, 0x02, 0x60, 0x84, 0x98, 0xfe]);
        f.numbering =
            level_paragraph_formatting(vec![0x5e, 0x84, 0xa0, 0x05, 0x60, 0x84, 0x68, 0x01]);
        let paragraph = listed_paragraph(&mut f, &list_piece(-1));
        assert_eq!(
            (paragraph.indent_left, paragraph.indent_first),
            (36.0, -18.0)
        );
    }

    #[test]
    fn explicit_direct_bidi_and_physical_alignment_survive_list_level_formatting() {
        let mut f = with_direct_paragraph(&[0, 0, 0x41, 0x24, 0]);
        f.numbering = level_bidi_formatting(1);
        let paragraph = listed_paragraph(&mut f, &list_piece(1));
        assert_eq!(paragraph.bidi, Some(false));
        // Direct bidi does not protect an absent alignment from the level.
        assert_eq!(paragraph.alignment, "right");

        let mut f = with_direct_paragraph(&[0, 0, 0x41, 0x24, 0, 0x03, 0x24, 0]);
        f.numbering = level_bidi_formatting(1);
        let paragraph = listed_paragraph(&mut f, &list_piece(1));
        assert_eq!(paragraph.bidi, Some(false));
        assert_eq!(paragraph.alignment, "left");
    }

    #[test]
    fn direct_alignment_is_independent_and_uses_its_last_explicit_write() {
        let mut f = with_direct_paragraph(&[0, 0, 0x03, 0x24, 2, 0x61, 0x24, 0]);
        f.numbering = level_bidi_formatting(1);
        let paragraph = listed_paragraph(&mut f, &list_piece(1));
        assert_eq!(paragraph.bidi, Some(true));
        // The later logical PJc left replaces the earlier physical PJc80 right.
        assert_eq!(paragraph.alignment, "left");
    }

    #[test]
    fn direct_bidi_controls_are_explicit_last_write_and_piece_override() {
        for (papx, level_bidi, piece, expected) in [
            (vec![0, 0, 0x41, 0x24, 1], 0, list_piece(1), true),
            (vec![], 1, list_piece(1), true),
            (
                vec![0, 0, 0x41, 0x24, 1, 0x41, 0x24, 0],
                1,
                list_piece(1),
                false,
            ),
            (
                vec![0, 0, 0x41, 0x24, 0],
                0,
                [list_piece(1), vec![0x41, 0x24, 1]].concat(),
                true,
            ),
        ] {
            let mut f = with_direct_paragraph(&papx);
            f.numbering = level_bidi_formatting(level_bidi);
            assert_eq!(listed_paragraph(&mut f, &piece).bidi, Some(expected));
        }
    }

    #[test]
    fn paragraph_and_character_styles_resolve_before_piece_overrides() {
        let mut f = empty();
        f.styles = vec![
            Some(Style {
                kind: 1,
                base: 0xfff,
                chpx: &[0x43, 0x4a, 24, 0, 0x35, 8, 1],
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
            Some(Style {
                kind: 1,
                base: 0,
                chpx: &[0x43, 0x4a, 32, 0],
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
            Some(Style {
                kind: 2,
                base: 0xfff,
                chpx: &[0x36, 8, 1],
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
        ];
        let run = f
            .direct_text_run(
                1,
                None,
                0,
                1,
                &[&[0x30, 0x4a, 2, 0, 0x35, 8, 0x81]],
                "x".into(),
            )
            .unwrap()
            .unwrap();
        assert_eq!(run.font_size, 16.0);
        assert!(run.italic);
        assert!(!run.bold);
        let run = f
            .direct_text_run(1, None, 0, 0x0100 | (0x55 << 1), &[], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.font_size, 16.0);
    }

    #[test]
    fn contextual_spacing_and_fit_text_project_without_admission_gates() {
        let style = || Style {
            kind: 1,
            base: 0xfff,
            chpx: &[],
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        };
        let piece = [0x6d, 0x24, 1, 0x76, 0xca, 8, 0x60, 9, 0, 0, 1, 0, 0, 0];
        let mut direct = empty();
        direct.styles = vec![Some(style())];
        let paragraph = direct.direct_paragraph(0, None, 0, 1, &[&piece]).unwrap();
        assert!(paragraph.paragraph.contextual_spacing);
        let run = direct
            .direct_text_run(0, None, 0, 1, &[&piece], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.fit_text_val, Some(2400.0));
        assert!(!direct.unsupported_paragraph_properties);
        assert!(!direct.unsupported_character_properties);

        // A no-effect property stays silent.
        let bar = [0x29, 0x66, 0xff, 0xff, 0xff, 0xff];
        let mut f = empty();
        f.styles = vec![Some(style())];
        f.direct_paragraph(0, None, 0, 1, &[&bar]).unwrap();
        assert!(!f.unsupported_paragraph_properties);
    }

    #[test]
    fn direct_insertion_revisions_carry_the_sttbfrmark_author_and_dttm() {
        let mut table = vec![0xff, 0xff, 2, 0, 0, 0];
        for name in ["Unknown", "Reviewer"] {
            table.extend((name.len() as u16).to_le_bytes());
            for unit in name.encode_utf16() {
                table.extend(unit.to_le_bytes());
            }
        }
        let table: &'static [u8] = Box::leak(table.into_boxed_slice());
        let mut f = empty();
        f.styles = vec![Some(Style {
            kind: 1,
            base: 0xfff,
            chpx: &[],
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        })];
        f.revision_authors = Some(table).into();
        let piece = [
            0x01, 0x08, 1, 0x04, 0x48, 1, 0, 0x05, 0x68, 0x2e, 0x2d, 0xa1, 0x86,
        ];
        let run = f
            .direct_text_run(0, None, 0, 1, &[&piece], "x".into())
            .unwrap()
            .unwrap();
        let revision = run.revision.unwrap();
        assert_eq!(revision.kind, "insertion");
        assert_eq!(revision.author.as_deref(), Some("Reviewer"));
        assert_eq!(revision.date.as_deref(), Some("2006-01-05T20:46:00Z"));
        assert_eq!(revision.id, None);
        let wire = run.typography_acquisition.unwrap().revision.unwrap();
        assert_eq!(wire.author.as_deref(), Some("Reviewer"));
        // An author index outside the table is the default index 0; a missing
        // table fails.
        let outside = [0x01, 0x08, 1, 0x04, 0x48, 5, 0];
        let run = f
            .direct_text_run(0, None, 0, 1, &[&outside], "x".into())
            .unwrap()
            .unwrap();
        assert_eq!(run.revision.unwrap().author.as_deref(), Some("Unknown"));
        f.revision_authors = None.into();
        assert!(f
            .direct_text_run(0, None, 0, 1, &[&piece], "x".into())
            .is_err());
        // An inserted paragraph mark is shown as the paragraph stands.
        f.revision_authors = Some(table).into();
        crate::rejection::take_best_effort();
        f.direct_paragraph(0, None, 0, 1, &[&piece]).unwrap();
        assert!(!f.unsupported_character_properties);
        assert!(crate::rejection::take_best_effort()
            .iter()
            .any(|(_, site)| *site == "Word paragraph mark insertion"));
    }

    #[test]
    fn frame_provenance_tracks_cascade_winners_and_piece_reset() {
        use paragraph::{FrameOrigin, FrameProperty};
        let style = |base, papx| Style {
            kind: 1,
            base,
            chpx: &[],
            papx,
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        };
        let mut f = with_direct_paragraph(&[0, 0, 0x1a, 0x84, 200, 0]);
        f.styles = vec![
            Some(style(0xfff, &[0x1b, 0x26, 0x60, 0x19, 0x84, 2, 0])),
            Some(style(0, &[0x1a, 0x84, 100, 0])),
        ];
        let resolve = |f: &mut Formatting<'static>, fc, prm, prcs| {
            f.direct_paragraph(1, None, fc, prm, prcs)
                .unwrap()
                .native_frame
                .unwrap()
        };
        let direct = resolve(&mut f, 100, 0, &[]);
        assert_eq!(direct.value(FrameProperty::Width), Some(200));
        assert_eq!(
            direct.origin(FrameProperty::Width),
            Some(FrameOrigin::Papx { fc: 100 })
        );
        assert_eq!(
            direct.origin(FrameProperty::Y),
            Some(FrameOrigin::ParagraphStyle(0))
        );
        // Explicit authored zero replaces a direct width; it is not absence.
        let piece = resolve(&mut f, 100, 1, &[&[0x1a, 0x84, 0, 0]]);
        assert_eq!(piece.value(FrameProperty::Width), Some(0));
        assert_eq!(
            piece.origin(FrameProperty::Width),
            Some(FrameOrigin::Piece { fc: 100, prm: 1 })
        );
        let cached = resolve(&mut f, 0, 0, &[]);
        assert_eq!(cached.value(FrameProperty::Width), Some(100));
        assert_eq!(
            cached.origin(FrameProperty::Width),
            Some(FrameOrigin::ParagraphStyle(1))
        );
        assert_eq!(cached.origin(FrameProperty::Height), None);
        // MS-DOC list PAPX follows direct/PCD.
        f.numbering = level_paragraph_formatting(vec![0x1a, 0x84, 64, 1]);
        f.numbering.lists[0].styles[0] = 1;
        let listed = resolve(&mut f, 100, 1, &[&list_piece(1)]);
        assert_eq!(listed.value(FrameProperty::Width), Some(320));
        assert_eq!(
            listed.origin(FrameProperty::Width),
            Some(FrameOrigin::ListLevel {
                instance: 0,
                list: 0,
                level: 0
            })
        );
        assert_eq!(
            listed.origin(FrameProperty::Y),
            Some(FrameOrigin::ParagraphStyle(0))
        );
    }

    #[test]
    fn table_row_frame_key_compares_effective_cascade_values_not_origins() {
        let style = |base, papx| Style {
            kind: 1,
            base,
            chpx: &[],
            papx,
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        };
        let mut f = with_direct_paragraph(&[0, 0, 0x1a, 0x84, 100, 0]);
        // PositionCodeOperand 0x66 carries padding bits (MS-DOC 2.9.208).
        f.styles = vec![
            Some(style(0xfff, &[0x1b, 0x26, 0x66, 0x19, 0x84, 2, 0])),
            Some(style(0, &[0x1a, 0x84, 100, 0])),
        ];
        let key = |f: &mut Formatting<'static>, fc, prm, prcs| {
            f.table_row_frame_key(1, fc, prm, prcs).unwrap()
        };
        let projected = |f: &mut Formatting<'static>, fc, prm, prcs| {
            paragraph::NativeFrameFacts::table_row_key(
                f.direct_paragraph(1, None, fc, prm, prcs)
                    .unwrap()
                    .native_frame
                    .as_ref(),
            )
        };
        // Style-supplied and PAPX-supplied width 100 are one effective key.
        let styled = key(&mut f, 0, 0, &[]);
        assert_eq!(styled, key(&mut f, 100, 0, &[]));
        assert_eq!(
            (styled.anchors, styled.y, styled.width),
            (Some(0x60), 2, 100)
        );
        // The authored piece zero and the later list level win in the same
        // order as the projected paragraph.
        let piece_zero: &[&[u8]] = &[&[0x1a, 0x84, 0, 0]];
        assert_eq!(key(&mut f, 100, 1, piece_zero).width, 0);
        f.numbering = level_paragraph_formatting(vec![0x1a, 0x84, 64, 1]);
        let listed: &[&[u8]] = &[&list_piece(1)];
        assert_eq!(key(&mut f, 100, 1, listed).width, 320);
        for (fc, prm, prcs) in [(0, 0, &[][..]), (100, 1, piece_zero), (100, 1, listed)] {
            assert_eq!(key(&mut f, fc, prm, prcs), projected(&mut f, fc, prm, prcs));
        }
        // No frame SPRM anywhere is the all-default key.
        let mut plain = with_direct_paragraph(&[0, 0]);
        plain.styles = vec![Some(style(0xfff, &[])), Some(style(0, &[]))];
        assert_eq!(key(&mut plain, 100, 0, &[]), Default::default());
    }

    #[test]
    fn style_placed_picture_bullets_refuse_only_a_referenced_winning_enabled_value() {
        use character::{BulletOrigin, PbiGrf};
        let index = |cp: u32| [&[0x87u8, 0x68][..], &cp.to_le_bytes()].concat();
        let grf = |flags: u8| vec![0x88, 0x48, flags, 0];
        let style = |kind: u16, chpx: Vec<u8>| Style {
            kind,
            base: 0xfff,
            chpx: Box::leak(chpx.into_boxed_slice()),
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        };
        // Style 0 is the referenced paragraph style; style 1 is a paragraph
        // or character style carrying the malformed (MS-DOC 2.9.336) operands.
        let resolve = |paragraph_style: usize, kind: u16, chpx: Vec<u8>, piece: Vec<u8>| {
            let mut f = with_direct_paragraph(&[0, 0]);
            f.styles = vec![Some(style(1, Vec::new())), Some(style(kind, chpx))];
            let prcs: &[&[u8]] = &[&piece];
            let mark = f
                .run_properties(paragraph_style, 100, u16::from(!piece.is_empty()), prcs)
                .unwrap();
            (
                f.unsupported_character_properties,
                mark.picture_bullet().flags(),
            )
        };
        let enabled = [index(0), grf(1)].concat();
        let disabled = [index(0), grf(0)].concat();
        let off = PbiGrf {
            picture: false,
            no_auto_size: false,
        };

        // A disabled style value keeps the text bullet: no new refusal.
        assert_eq!(
            resolve(1, 1, disabled, vec![]),
            (false, Some((off, BulletOrigin::Style(1))))
        );
        // An unreferenced style is never scanned.
        assert_eq!(resolve(0, 1, enabled.clone(), vec![]), (false, None));
        // A referenced, winning enabled style value stays refused.
        assert!(resolve(1, 1, enabled.clone(), vec![]).0);
        // A legal later layer that disables the bullet owns the result.
        assert_eq!(
            resolve(1, 1, enabled.clone(), grf(0)),
            (false, Some((off, BulletOrigin::Piece { fc: 100, prm: 1 })))
        );
        // sprmCPlain resets to the paragraph style, whose value wins again.
        assert!(
            resolve(
                1,
                1,
                enabled.clone(),
                [grf(0), vec![0x33, 0x2a, 0]].concat()
            )
            .0
        );
        // A character style is referenced only through sprmCIstd.
        assert_eq!(
            resolve(0, 2, enabled.clone(), vec![0x35, 0x08, 1]),
            (false, None)
        );
        assert!(resolve(0, 2, enabled, vec![0x30, 0x4a, 1, 0]).0);
    }

    #[test]
    fn picture_bullets_follow_legal_list_direct_and_piece_layers() {
        use character::{BulletOrigin, PbiGrf};
        let index = |cp: u32| [&[0x87u8, 0x68][..], &cp.to_le_bytes()].concat();
        let grf = |flags: u8| vec![0x88, 0x48, flags, 0];
        let style = |chpx: &'static [u8]| Style {
            kind: 1,
            base: 0xfff,
            chpx,
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        };

        // The mark's piece supplies a disabled bullet; the list level, which
        // follows it, enables another picture and sets the marker size.
        let mut f = with_direct_paragraph(&[0, 0]);
        f.styles = vec![Some(style(&[]))];
        f.numbering = level_paragraph_formatting(vec![]);
        f.numbering.lists[0].levels[0].chpx = Box::leak(
            [index(1), grf(3), vec![0x43, 0x4a, 48, 0]]
                .concat()
                .into_boxed_slice(),
        );
        let piece = [list_piece(1), index(5), grf(0)].concat();
        let resolved = f.direct_paragraph(0, None, 100, 1, &[&piece]).unwrap();
        let (_, marker) = resolved.numbering.unwrap();
        let level = BulletOrigin::ListLevel {
            instance: 0,
            list: 0,
            level: 0,
        };
        assert_eq!(marker.picture_bullet().index(), Some((1, level)));
        assert_eq!(
            marker.picture_bullet().flags(),
            Some((
                PbiGrf {
                    picture: true,
                    no_auto_size: true
                },
                level
            ))
        );
        // Marker typography is resolved independently of the bullet facts.
        assert_eq!(marker.direct_font_size_pt().unwrap(), 24.0);
        // The paragraph mark keeps its own piece-owned disabled bullet.
        let mark = f.run_properties(0, 100, 1, &[&piece]).unwrap();
        assert_eq!(
            mark.picture_bullet().index(),
            Some((5, BulletOrigin::Piece { fc: 100, prm: 1 }))
        );
        assert_eq!(mark.picture_bullet().enabled(), Ok(None));
        // The enabled level flag belongs to the marker, whose consumer
        // decides; it is not a refusal of the paragraph's formatting.
        assert!(!f.unsupported_character_properties);
        // A winning enabled flag on any other character has no consumer.
        let run = [index(5), grf(1)].concat();
        f.run_properties(0, 100, 1, &[&run]).unwrap();
        assert!(f.unsupported_character_properties);
    }

    #[test]
    fn direct_paragraph_frames_fail_closed_through_the_formatting_flag() {
        let style = Style {
            kind: 1,
            base: 0xfff,
            chpx: &[],
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        };
        // sprmPDyaAbs without sprmPPc takes the sprmTPc default anchor (top
        // margin, column), as Word places it.
        let piece = [0x19, 0x84, 2, 0];
        let mut f = empty();
        f.styles = vec![Some(style)];
        let paragraph = f.direct_paragraph(0, None, 0, 1, &[&piece]).unwrap();
        assert!(paragraph.frame_gap.is_none());
        let frame = paragraph.paragraph.frame_pr.unwrap();
        assert_eq!((frame.v_anchor.as_str(), frame.y), ("margin", Some(0.05)));
        assert!(paragraph.native_frame.is_some());
        assert!(!f.unsupported_paragraph_properties);
        // The unmeasured frames left of the text are a gap the story gates.
        let piece = [0x1b, 0x26, 0x80];
        let paragraph = f.direct_paragraph(0, None, 0, 1, &[&piece]).unwrap();
        assert!(paragraph.paragraph.frame_pr.is_none());
        assert_eq!(paragraph.frame_gap, Some(paragraph::FrameGap::LeftOfText));
        let piece = [0x1b, 0x26, 0x60, 0x19, 0x84, 2, 0];
        let paragraph = f.direct_paragraph(0, None, 0, 1, &[&piece]).unwrap();
        assert!(paragraph.frame_gap.is_none());
        let frame = paragraph.paragraph.frame_pr.unwrap();
        assert_eq!((frame.v_anchor.as_str(), frame.y), ("text", Some(0.05)));
        assert!(!f.unsupported_paragraph_properties);
    }

    #[test]
    fn direct_run_and_mark_use_the_existing_style_and_piece_cascade() {
        let mut f = empty();
        f.fonts = ["ASCII", "East Asia", "High ANSI", "Complex Script"]
            .map(String::from)
            .to_vec();
        f.styles = vec![
            Some(Style {
                kind: 1,
                base: 0xfff,
                chpx: &[0x43, 0x4a, 24, 0, 0x4f, 0x4a, 0, 0, 0x35, 8, 1],
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
            Some(Style {
                kind: 1,
                base: 0,
                chpx: &[0x50, 0x4a, 1, 0, 0x51, 0x4a, 2, 0, 0x5e, 0x4a, 3, 0],
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
            Some(Style {
                kind: 2,
                base: 0xfff,
                chpx: &[0x36, 8, 1],
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
        ];
        let piece = [
            0x30, 0x4a, 2, 0, // character style
            0x35, 8, 0x81, // toggle inherited bold off
            0x70, 0x68, 0, 0, 0, 0xff, // auto color
        ];
        let run = f
            .direct_text_run(1, None, 0, 1, &[&piece], "x".into())
            .unwrap()
            .unwrap();
        // Style 0 supplies 12pt, bold and the ASCII font; style 1 adds the
        // other three font axes; the piece selects the italic character
        // style, toggles the inherited bold off and sets automatic color.
        assert_eq!(run.font_size, 12.0);
        assert!(!run.bold);
        assert!(run.italic);
        assert_eq!(run.color, None);
        assert!(run.color_auto);
        let expected_fonts = [
            Some("ASCII"),
            Some("East Asia"),
            Some("High ANSI"),
            Some("Complex Script"),
        ];
        assert_eq!(
            [
                run.font_family.as_deref(),
                run.font_family_east_asia.as_deref(),
                run.font_family_high_ansi.as_deref(),
                run.font_family_cs.as_deref(),
            ],
            expected_fonts
        );

        let direct = f.direct_paragraph(1, None, 0, 1, &[&piece]).unwrap();
        let paragraph = &direct.paragraph;
        // The direct model carries the istd identity (for contextual spacing)
        // and the MS-DOC 2.6.2 sprmPIstd outline level of fixed-index style 1.
        assert_eq!(paragraph.style_id.as_deref(), Some("1"));
        assert_eq!(paragraph.outline_level, Some(0));
        assert_eq!(paragraph.default_font_size, Some(12.0));
        assert_eq!(paragraph.default_font_family.as_deref(), Some("ASCII"));
        assert_eq!(
            paragraph.default_font_family_east_asia.as_deref(),
            Some("East Asia")
        );
        assert_eq!(paragraph.paragraph_mark_color, None);
        let mark = paragraph.paragraph_mark_font_facts.as_ref().unwrap();
        assert!(!mark.bold);
        assert!(mark.italic);
        assert_eq!(
            [
                mark.font_family.as_deref(),
                mark.font_family_east_asia.as_deref(),
                mark.font_family_high_ansi.as_deref(),
                mark.font_family_cs.as_deref(),
            ],
            expected_fonts
        );
        assert!(direct.numbering.is_none());
    }

    #[test]
    fn direct_font_validation_precedes_hidden_mark_and_run_filtering() {
        let mut f = empty();
        let base = f.defaults.clone();
        assert!(f.defaults.apply(0x083c, &[1], &base).unwrap());
        assert!(f
            .defaults
            .apply(0x4a4f, &1u16.to_le_bytes(), &base)
            .unwrap());
        assert!(f.direct_paragraph(0, None, 0, 0, &[]).is_err());
        assert!(f
            .direct_text_run(0, None, 0, 0, &[], "hidden".into())
            .is_err());
    }

    #[test]
    fn direct_projection_uses_physical_chpx_before_piece_overrides() {
        let mut word = vec![0u8; 1024];
        let table: Vec<u8> = [100u32, 110, 1]
            .into_iter()
            .flat_map(u32::to_le_bytes)
            .collect();
        word[0xfe..0x102].copy_from_slice(&12u32.to_le_bytes());
        let page = &mut word[512..];
        page[..4].copy_from_slice(&100u32.to_le_bytes());
        page[4..8].copy_from_slice(&110u32.to_le_bytes());
        page[8] = 32;
        page[64..68].copy_from_slice(&[3, 0x35, 0x08, 1]);
        page[511] = 1;
        let mut f = Formatting::read(&word, &table, &[]).unwrap();
        assert!(
            f.direct_text_run(0, None, 100, 0, &[], "x".into())
                .unwrap()
                .unwrap()
                .bold
        );
        assert!(
            f.direct_paragraph(0, None, 109, 0, &[])
                .unwrap()
                .paragraph
                .paragraph_mark_font_facts
                .unwrap()
                .bold
        );
        let clear = [0x35, 0x08, 0];
        assert!(
            !f.direct_text_run(0, None, 100, 1, &[&clear], "x".into())
                .unwrap()
                .unwrap()
                .bold
        );
        assert!(f
            .direct_text_run(0, None, 111, 0, &[], "outside".into())
            .is_err());
        let hidden = [0x3c, 0x08, 1];
        assert!(f
            .direct_text_run(0, None, 100, 1, &[&hidden], "hidden".into())
            .unwrap()
            .is_none());
        // sprmCHpsPos -10: 5 pt below the baseline.
        let picture = [
            0x55, 0x08, 1, 0x03, 0x6a, 123, 0, 0, 0, 0x45, 0x48, 0xf6, 0xff, 0x3c, 0x08, 1,
        ];
        let facts = f
            .direct_inline_picture_facts(0, None, 100, 1, &[&picture])
            .unwrap();
        assert_eq!(facts.location, Some(123));
        assert!(facts.vanish);
        assert_eq!(facts.position, Some(-5.0));
        let special = [0x55, 0x08, 1];
        let host = f
            .direct_anchor_host_metrics(0, None, 100, 1, &[&special])
            .unwrap()
            .unwrap();
        assert_eq!(host.font_size, 10.0);
        assert!(f
            .direct_anchor_host_metrics(0, None, 100, 1, &[&picture])
            .unwrap()
            .is_none());
        assert!(f.direct_anchor_host_metrics(0, None, 100, 0, &[]).is_err());
        assert!(
            f.direct_paragraph(0, None, 109, 1, &[&hidden])
                .unwrap()
                .paragraph
                .mark_vanish
        );
    }

    #[test]
    fn direct_paragraph_retains_numbering_reference_and_marker_without_activation() {
        let mut f = empty();
        f.numbering = level_bidi_formatting(1);
        f.numbering.lists[0].levels[0].chpx = &[0x35, 8, 1];
        let piece = [0x0b, 0x46, 1, 0];
        let direct = f.direct_paragraph(0, None, 0, 1, &[&piece]).unwrap();
        let (reference, marker) = direct.numbering.expect("resolved numbering");
        assert_eq!((reference.index, reference.level), (0, 0));
        assert!(
            !direct
                .paragraph
                .paragraph_mark_font_facts
                .as_ref()
                .unwrap()
                .bold
        );
        assert!(marker.direct_font_facts(&[]).unwrap().bold);
        assert!(direct.paragraph.numbering.is_none());
    }

    fn font_hint(
        formatting: &mut Formatting<'static>,
        style: usize,
        piece: &[u8],
    ) -> Option<String> {
        let prm = u16::from(!piece.is_empty());
        formatting
            .direct_text_run(style, None, 0, prm, &[piece], "x".into())
            .unwrap()
            .unwrap()
            .font_hint
    }

    #[test]
    fn font_hint_resolves_style_direct_no_guidance_and_reset_semantics() {
        let mut f = empty();
        f.styles = vec![
            Some(Style {
                kind: 1,
                base: 0xfff,
                chpx: &[0x6f, 0x28, 1], // eastAsia
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
            Some(Style {
                kind: 1,
                base: 0,
                chpx: &[0x6f, 0x28, 0], // inherited eastAsia -> default
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
            Some(Style {
                kind: 2,
                base: 0xfff,
                chpx: &[0x6f, 0x28, 0], // must not replace a pre-CIstd hint
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
        ];

        assert_eq!(font_hint(&mut f, 0, &[]).as_deref(), Some("eastAsia"));
        assert_eq!(font_hint(&mut f, 1, &[]).as_deref(), Some("default"));
        // PCD/direct formatting is later than paragraph-style inheritance.
        assert_eq!(
            font_hint(&mut f, 1, &[0x6f, 0x28, 2]).as_deref(),
            Some("cs")
        );
        // Both CIstd and CPlain preserve the previous sprmCIdctHint operand.
        let reset = [
            0x6f, 0x28, 2, // cs
            0x30, 0x4a, 2, 0, // CIstd 2
            0x33, 0x2a, 0, // CPlain
        ];
        assert_eq!(font_hint(&mut f, 0, &reset).as_deref(), Some("cs"));
        // 0xFF is a valid explicit cancellation with no ST_Hint equivalent.
        assert_eq!(
            font_hint(&mut f, 0, &[0x6f, 0x28, 0xff, 0x33, 0x2a, 0]),
            None
        );
    }

    fn one_level_list(linked_style: u16, chpx: &'static [u8]) -> numbering::Tables<'static> {
        let mut tables = level_paragraph_formatting(Vec::new());
        tables.lists[0].styles = [linked_style; 9];
        tables.lists[0].levels[0].chpx = chpx;
        tables
    }

    #[test]
    fn list_marker_style_patches_do_not_toggle_twice_or_inject_default_sizes() {
        for (chpx, bold) in [(&[][..], true), (&[0x35, 0x08, 0x81][..], false)] {
            let mut f = empty();
            f.styles = vec![Some(Style {
                kind: 1,
                base: 0xfff,
                chpx: &[0x35, 0x08, 0x81],
                papx: &[],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            })];
            f.numbering = one_level_list(0, chpx);
            let piece: &[u8] = &[0x0b, 0x46, 1, 0, 0x43, 0x4a, 40, 0];
            // The second resolution reuses the cached linked-style patch.
            for _ in 0..2 {
                let (_, marker) = f
                    .direct_paragraph(0, None, 0, 1, &[piece])
                    .unwrap()
                    .numbering
                    .expect("resolved numbering");
                let facts = marker.direct_font_facts(&[]).unwrap();
                assert_eq!(facts.bold, bold);
                assert_eq!(facts.font_size, Some(20.0));
            }
            assert!(
                f.direct_text_run(0, None, 0, 1, &[piece], "x".into())
                    .unwrap()
                    .unwrap()
                    .bold
            );
        }
    }

    #[test]
    fn a_list_paragraph_takes_nothing_from_the_style_its_level_is_linked_to() {
        let style = |papx| {
            Some(Style {
                kind: 1,
                base: 0xfff,
                chpx: &[],
                papx,
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            })
        };
        let mut f = empty();
        f.styles = vec![
            // Linked: centered, left 1440, tab at 4320, keep next, page
            // break before, 2 pt before, contextual spacing.
            style(&[
                0x61, 0x24, 1, 0x5e, 0x84, 0xa0, 5, 0x0d, 0xc6, 5, 0, 1, 0xe0, 0x10, 0, 0x06, 0x24,
                1, 0x07, 0x24, 1, 0x13, 0xa4, 40, 0, 0x6d, 0x24, 1,
            ]),
            style(&[]),
        ];
        f.numbering = one_level_list(0, &[]);
        let mut facts = |istd, piece: &[u8]| {
            let listed = f.direct_paragraph(istd, None, 0, 1, &[piece]).unwrap();
            assert!(listed.numbering.is_some());
            let p = listed.paragraph;
            (
                p.alignment,
                p.indent_left,
                p.tab_stops.len(),
                p.keep_next,
                p.page_break_before,
                p.space_before,
                p.contextual_spacing,
            )
        };
        assert_eq!(
            facts(1, &list_piece(1)),
            ("left".into(), 0.0, 0, false, false, 0.0, false)
        );
        // As the paragraph's own style it applies, below direct properties.
        let direct = [&list_piece(1)[..], &[0x06, 0x24, 0, 0x13, 0xa4, 140, 0]].concat();
        assert_eq!(
            facts(0, &direct),
            ("center".into(), 72.0, 1, false, true, 7.0, true)
        );
    }

    #[test]
    fn indents_of_the_style_that_selects_the_list_override_the_level() {
        let style = |base, papx| {
            Some(Style {
                kind: 1,
                base,
                chpx: &[],
                papx,
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            })
        };
        let mut f = empty();
        f.styles = vec![
            // Left 408, hanging 204; no list.
            style(0xfff, &[0x5e, 0x84, 0x98, 1, 0x60, 0x84, 0x34, 0xff]),
            // The same indents and the list.
            style(
                0xfff,
                &[
                    0x0b, 0x46, 1, 0, 0x5e, 0x84, 0x98, 1, 0x60, 0x84, 0x34, 0xff,
                ],
            ),
            // Based on the list style: left 600.
            style(1, &[0x5e, 0x84, 0x58, 2]),
            // Based on the indented style: the list.
            style(0, &[0x0b, 0x46, 1, 0]),
            // Based on the list style: only the level.
            style(1, &[0x0a, 0x26, 0]),
        ];
        // Level: left 360, hanging 360.
        f.numbering = level_paragraph_formatting(vec![0x5e, 0x84, 0x68, 1, 0x60, 0x84, 0x98, 0xfe]);
        f.numbering.lists[0].styles = [0xfff; 9];
        let mut indents = |istd, piece: &[u8]| {
            let listed = f.direct_paragraph(istd, None, 0, 1, &[piece]).unwrap();
            assert!(listed.numbering.is_some());
            (listed.paragraph.indent_left, listed.paragraph.indent_first)
        };
        assert_eq!(indents(1, &[]), (20.4, -10.2));
        assert_eq!(indents(2, &[]), (30.0, -10.2));
        // Direct indents stay highest, each axis for itself.
        assert_eq!(indents(1, &[0x5e, 0x84, 0xc8, 0]), (10.0, -10.2));
        // The level overrides a style below the one that selects the list,
        // and every style when the paragraph selects it.
        assert_eq!(indents(3, &[]), (18.0, -18.0));
        assert_eq!(indents(0, &list_piece(1)), (18.0, -18.0));
        assert_eq!(indents(1, &list_piece(1)), (18.0, -18.0));
        // So does a level the paragraph states alone, but not one of a style.
        assert_eq!(indents(1, &[0x0a, 0x26, 0]), (18.0, -18.0));
        assert_eq!(indents(4, &[]), (20.4, -10.2));

        // Removing the list drops the indents of all styles, but not those
        // stated with the removal. Without a list there is nothing to remove.
        let mut removed = |istd, rest: &[u8]| {
            let piece = [list_piece(0), rest.to_vec()].concat();
            let plain = f.direct_paragraph(istd, None, 0, 1, &[&piece]).unwrap();
            assert!(plain.numbering.is_none());
            (plain.paragraph.indent_left, plain.paragraph.indent_first)
        };
        assert_eq!(removed(1, &[]), (0.0, 0.0));
        assert_eq!(removed(3, &[]), (0.0, 0.0));
        assert_eq!(removed(1, &[0x5e, 0x84, 0x68, 1]), (18.0, 0.0));
        assert_eq!(removed(0, &[]), (20.4, -10.2));
    }

    #[test]
    fn list_marker_hint_patch_can_cancel_and_level_chpx_can_override_it() {
        let marker_hint = |level_chpx: &'static [u8]| {
            let mut f = empty();
            f.styles = vec![
                Some(Style {
                    kind: 1,
                    base: 0xfff,
                    chpx: &[0x6f, 0x28, 1], // paragraph inherits eastAsia
                    papx: &[],
                    table: None,
                    language_compatibility: StyleLanguageCompatibility::default(),
                }),
                Some(Style {
                    kind: 1,
                    base: 0,
                    chpx: &[0x6f, 0x28, 0xff], // linked marker style: no guidance
                    papx: &[],
                    table: None,
                    language_compatibility: StyleLanguageCompatibility::default(),
                }),
            ];
            f.numbering = one_level_list(1, level_chpx);
            let (_, marker) = f
                .direct_paragraph(0, None, 0, 1, &[&list_piece(1)])
                .unwrap()
                .numbering
                .expect("resolved numbering");
            marker.direct_font_facts(&[]).unwrap().font_hint
        };

        assert_eq!(marker_hint(&[]), None);
        assert_eq!(marker_hint(&[0x6f, 0x28, 2]).as_deref(), Some("cs"));
    }

    #[test]
    fn paragraph_border_style_cascade_and_piece_resets_do_not_mutate_the_cache() {
        let mut f = empty();
        f.styles = vec![
            Some(Style {
                kind: 1,
                base: 0xfff,
                chpx: &[],
                papx: &[0x24, 0x64, 8, 1, 2, 0, 0x26, 0x64, 8, 1, 2, 0],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
            Some(Style {
                kind: 1,
                base: 0,
                chpx: &[],
                papx: &[0x50, 0xc6, 8, 0xff, 0, 0, 0, 16, 3, 0, 0],
                table: None,
                language_compatibility: StyleLanguageCompatibility::default(),
            }),
        ];
        let styles = |f: &mut Formatting<'static>, prm: u16, prcs: &[&[u8]]| {
            let borders = f
                .direct_paragraph(1, None, 0, prm, prcs)
                .unwrap()
                .paragraph
                .borders
                .unwrap();
            (
                borders.top.map(|edge| edge.style),
                borders.bottom.map(|edge| edge.style),
            )
        };
        let before = styles(&mut f, 0, &[]);
        assert_eq!(
            before,
            (Some("single".to_string()), Some("double".to_string()))
        );
        let cleared = styles(&mut f, 1, &[&[0x50, 0xc6, 8, 0, 0, 0, 0xff, 0, 0, 0, 0]]);
        assert_eq!(
            cleared,
            (Some("single".to_string()), Some("none".to_string()))
        );
        assert_eq!(styles(&mut f, 0, &[]), before);
        assert!(!f.unsupported_paragraph_properties);
    }

    #[test]
    fn rejects_style_cycles_and_invalid_complex_piece_references() {
        let mut f = empty();
        f.styles = vec![Some(Style {
            kind: 1,
            base: 0,
            chpx: &[],
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        })];
        assert!(f
            .direct_text_run(0, None, 0, 0, &[], "x".into())
            .unwrap_err()
            .contains("cyclic"));
        f.styles.clear();
        assert!(f
            .direct_text_run(0, None, 0, 1, &[], "x".into())
            .unwrap_err()
            .contains("outside CLX"));
    }

    #[test]
    fn tab_stops_of_the_paragraph_and_the_list_style_hold_against_the_level() {
        let mut f = empty();
        // The style selects the list, with a list tab at 300.
        f.styles = vec![Some(Style {
            kind: 1,
            base: 0xfff,
            chpx: &[],
            papx: &[0x0b, 0x46, 1, 0, 0x0d, 0xc6, 5, 0, 1, 0x2c, 1, 6],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        })];
        // The level: a list tab at 360.
        f.numbering = level_paragraph_formatting(vec![0x0d, 0xc6, 5, 0, 1, 0x68, 1, 6]);
        f.numbering.lists[0].styles = [0xfff; 9];
        let mut stops = |piece: &[u8]| -> Vec<f64> {
            let listed = f.direct_paragraph(0, None, 0, 1, &[piece]).unwrap();
            listed
                .paragraph
                .tab_stops
                .iter()
                .map(|tab| tab.pos)
                .collect()
        };
        assert_eq!(stops(&[]), [15.0, 18.0]);
        // The paragraph deletes the stop of the level and adds one at 400.
        let change = [0x0d, 0xc6, 7, 1, 0x68, 1, 1, 0x90, 1, 6];
        assert_eq!(stops(&change), [15.0, 20.0]);
        // A list the paragraph selects replaces the list tab of the style.
        assert_eq!(stops(&list_piece(1)), [18.0]);
        assert_eq!(stops(&[list_piece(1), change.to_vec()].concat()), [20.0]);
    }

    #[test]
    fn custom_tabs_resolve_style_additions_then_direct_deletions_and_replacements() {
        let mut f = empty();
        f.styles = vec![Some(Style {
            kind: 1,
            base: 0xfff,
            chpx: &[],
            // Two tabs: 720 left/dotted, 1440 right/no leader.
            papx: &[0x0d, 0xc6, 8, 0, 2, 0xd0, 2, 0xa0, 5, 8, 2],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        })];
        let tabs = |f: &mut Formatting<'static>, prm: u16, prcs: &[&[u8]]| {
            f.direct_paragraph(0, None, 0, prm, prcs)
                .unwrap()
                .paragraph
                .tab_stops
                .into_iter()
                .map(|tab| (tab.pos, tab.alignment, tab.leader))
                .collect::<Vec<_>>()
        };
        let original = tabs(&mut f, 0, &[]);
        assert_eq!(
            original,
            [
                (36.0, "left".to_string(), "dot".to_string()),
                (72.0, "right".to_string(), "none".to_string()),
            ]
        );
        // Delete at 740 (+20 twips from inherited 720), replace 1440 with center.
        let modified = tabs(&mut f, 1, &[&[0x0d, 0xc6, 7, 1, 0xe4, 2, 1, 0xa0, 5, 1]]);
        assert_eq!(modified, [(72.0, "center".to_string(), "none".to_string())]);
        assert_eq!(tabs(&mut f, 0, &[]), original);
        assert!(!f.unsupported_paragraph_properties);
    }

    #[test]
    fn inherited_paragraph_layout_is_overridden_by_piece_properties() {
        let mut f = empty();
        f.styles = vec![Some(Style {
            kind: 1,
            base: 0xfff,
            chpx: &[],
            papx: &[0x12, 0x64, 0xd4, 0xfe, 0, 0, 0x13, 0xa4, 240, 0],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        })];
        let paragraph = f
            .direct_paragraph(0, None, 0, 1, &[&[0x13, 0xa4, 0, 0, 0x07, 0x24, 1]])
            .unwrap()
            .paragraph;
        let line = paragraph.line_spacing.unwrap();
        assert_eq!((line.value, line.rule.as_str()), (15.0, "exact"));
        assert_eq!(paragraph.space_before, 0.0);
        assert!(paragraph.page_break_before);
        let inherited = f.direct_paragraph(0, None, 0, 0, &[]).unwrap().paragraph;
        assert_eq!(inherited.space_before, 12.0);
        assert!(!inherited.page_break_before);
    }

    #[test]
    fn paragraph_mark_physical_offset_selects_direct_layout_before_piece_override() {
        let mut word = vec![0u8; 1024];
        // A single FKP can contain both paragraph runs; its BTE covers both.
        let table: Vec<u8> = [100u32, 120, 1]
            .into_iter()
            .flat_map(u32::to_le_bytes)
            .collect();
        word[0x106..0x10a].copy_from_slice(&12u32.to_le_bytes());
        let page = &mut word[512..1024];
        for (i, fc) in [100u32, 110, 120].into_iter().enumerate() {
            page[i * 4..i * 4 + 4].copy_from_slice(&fc.to_le_bytes());
        }
        page[12] = 32;
        page[25] = 48;
        page[64..74].copy_from_slice(&[5, 0, 0, 0x13, 0xa4, 120, 0, 0x61, 0x24, 1]);
        page[96..106].copy_from_slice(&[5, 0, 0, 0x13, 0xa4, 240, 0, 0x61, 0x24, 2]);
        page[511] = 2;
        let mut f = Formatting::read(&word, &table, &[]).unwrap();
        let first = f.direct_paragraph(0, None, 109, 0, &[]).unwrap().paragraph;
        assert_eq!(
            (first.space_before, first.alignment.as_str()),
            (6.0, "center")
        );
        let second = f
            .direct_paragraph(0, None, 110, 1, &[&[0x13, 0xa4, 0, 0]])
            .unwrap()
            .paragraph;
        assert_eq!(
            (second.space_before, second.alignment.as_str()),
            (0.0, "right")
        );
        let outside = f.direct_paragraph(0, None, 120, 0, &[]).unwrap().paragraph;
        assert_eq!(outside.space_before, 0.0);
    }

    #[test]
    fn paragraph_data_indirection_replaces_tail_and_rejects_cycles() {
        let data = [10, 0, 0x12, 0x64, 0xd4, 0xfe, 0, 0, 0x13, 0xa4, 120, 0];
        let mut f = empty();
        f.data = &data;
        let mut props = paragraph::Properties::default();
        f.apply_paragraph(&mut props, &[0x46, 0x66, 0, 0, 0, 0, 0x13, 0xa4, 240, 0])
            .unwrap();
        let paragraph = props.direct_paragraph();
        assert_eq!(paragraph.space_before, 6.0);
        assert_eq!(paragraph.line_spacing.unwrap().value, 15.0);
        // A non-first PHugePapx must be ignored, including an invalid pointer.
        f.apply_paragraph(&mut props, &[0x07, 0x24, 1, 0x46, 0x66, 255, 255, 255, 255])
            .unwrap();
        assert!(f
            .apply_paragraph(&mut props, &[0x46, 0x66, 255, 255, 255, 255])
            .is_err());
        let cyclic = [10, 0, 0x46, 0x66, 0, 0, 0, 0, 0x13, 0xa4, 0, 0];
        f.data = &cyclic;
        assert!(f
            .apply_paragraph(&mut props, &[0x46, 0x66, 0, 0, 0, 0])
            .unwrap_err()
            .contains("cyclic"));
    }

    #[test]
    fn piece_table_properties_apply_after_direct_ptableprops_data() {
        let data = test_prc_data(
            [
                test_prl(0x2416, &[1]),
                test_prl(0x2417, &[1]),
                test_prl(0x7621, &[0, 1, 0xe8, 3]),
                test_prl(0x563a, &4u16.to_le_bytes()),
                test_prl(0x740a, &[0, 0, 0x20, 0]),
                test_prl(0x3404, &[1]),
            ]
            .concat(),
        );
        let first_papx = [
            vec![0, 0],
            test_prl(0x646b, &0u32.to_le_bytes()),
            // Compatibility TDefTable for readers that ignore PTableProps.
            // Processing PTableProps replaces this direct tail (MS-DOC 2.6.2).
            test_prl(0xd608, &[6, 0, 1, 0, 0, 0xd0, 7]),
        ]
        .concat();
        let neighboring_papx = [
            vec![0, 0],
            test_prl(0x2416, &[1]),
            test_prl(0x2417, &[1]),
            test_prl(0x7621, &[0, 1, 0x90, 1]),
            test_prl(0x563a, &7u16.to_le_bytes()),
            test_prl(0x740a, &[0, 0, 0x40, 0]),
            test_prl(0x3404, &[1]),
        ]
        .concat();
        let mut formatting = with_direct_paragraph_runs(
            &[(100, 110, first_papx), (110, 120, neighboring_papx)],
            data,
        );
        formatting.configure_table_styles(0x0112, true);

        let base = formatting.table_properties_native(109, 0, &[]).unwrap();
        assert!(base.in_table && base.row_end && base.row.header);
        assert_eq!(base.row.cells.len(), 1);
        assert_eq!(base.row.cells[0].width, 1000);
        assert_eq!(base.row.table_style, Some(4));
        assert_eq!(base.row.table_style_options, Some(0x20));

        let piece = [
            test_prl(0x563a, &9u16.to_le_bytes()),
            test_prl(0x740a, &[0, 0, 0x40, 3]),
            test_prl(0x7623, &[0, 1, 0xdc, 5]),
            test_prl(0x3404, &[0]),
        ]
        .concat();
        // The piece is not part of the replaced direct array: Word applies it
        // after the PrcData (see `sprm::paragraph_properties_appended`).
        let overridden = formatting
            .table_properties_native(109, 1, &[&piece])
            .unwrap();
        assert_eq!(overridden.row.cells[0].width, 1500);
        assert_eq!(overridden.row.table_style, Some(9));
        assert_eq!(overridden.row.table_style_options, Some(0x0340));
        assert!(!overridden.row.header);

        let neighbor = formatting.table_properties_native(110, 0, &[]).unwrap();
        assert_eq!(neighbor.row.cells[0].width, 400);
        assert_eq!(neighbor.row.table_style, Some(7));
        assert_eq!(neighbor.row.table_style_options, Some(0x40));
        assert!(neighbor.row.header);
        assert!(
            !formatting
                .table_properties_native(120, 0, &[])
                .unwrap()
                .in_table
        );
    }

    #[test]
    fn native_table_acquisition_enables_raw_shading_only_after_word_2000() {
        let definition = test_prl(0xd608, &[6, 0, 1, 0, 0, 0xd0, 7]);
        let raw = test_prl(0xd670, &[10, 0, 0, 0, 255, 255, 0, 0, 0, 0, 0]);
        let papx = [vec![0, 0], definition, raw].concat();

        let mut native = with_direct_paragraph(&papx);
        native.configure_table_styles(0x00da, true);
        let properties = native.table_properties_native(109, 0, &[]).unwrap();
        assert!(matches!(
            properties.row.cells[0].prepared_shading,
            Some(table::PreparedCellShading::Explicit(_))
        ));
        assert!(!native.unsupported_table_properties);

        let mut old_native = with_direct_paragraph(&papx);
        old_native.configure_table_styles(0x00d9, true);
        let properties = old_native.table_properties_native(109, 0, &[]).unwrap();
        assert!(properties.row.cells[0].prepared_shading.is_none());
        assert!(old_native.unsupported_table_properties);
    }

    #[test]
    fn native_tistd_resets_preceding_cell_margins() {
        let papx = [
            vec![0, 0],
            test_prl(0x7621, &[0, 1, 0xe8, 3]),
            test_prl(0xd632, &[6, 0, 1, 0x02, 3, 0xd0, 2]),
            test_prl(0x563a, &1u16.to_le_bytes()),
        ]
        .concat();

        let mut native = with_direct_paragraph(&papx);
        native.configure_table_styles(0x00da, true);
        let mut properties = native.table_properties_native(109, 0, &[]).unwrap();
        properties.row.resolve_style_aware_margins(
            table::MarginPatch::default(),
            table::MarginPatch::default(),
        );
        assert_eq!(properties.row.cells[0].margins[1], Some(108));
        assert_eq!(properties.row.cells[0].width, 1000);
    }

    #[test]
    fn native_margin_acquisition_distinguishes_style_defaults_and_later_row_overrides() {
        // Native bordered controls isolate D634 by removing the later direct
        // Nil that would mask it. D63E remains above row D634 even when the
        // latter is authored after TIstd ([MS-DOC] 2.6.3).
        let cases = [
            (table_style_margin(0xd634, 0x02, 3, 288), vec![], 288),
            (table_style_margin(0xd634, 0x02, 3, 0), vec![], 0),
            (table_style_margin(0xd634, 0x02, 0, 0), vec![], 0),
            (
                table_style_margin(0xd634, 0x02, 3, 288),
                table_style_margin(0xd634, 0x02, 0, 0),
                0,
            ),
            (
                table_style_margin(0xd63e, 0x02, 3, 288),
                table_style_margin(0xd634, 0x02, 3, 72),
                288,
            ),
            (
                [
                    table_style_margin(0xd634, 0x02, 3, 288),
                    table_style_margin(0xd63e, 0x02, 3, 72),
                ]
                .concat(),
                table_style_margin(0xd634, 0x02, 0, 0),
                72,
            ),
        ];
        for (tapx, direct, expected) in cases {
            let papx = [
                vec![0, 0],
                test_prl(0x7621, &[0, 1, 0xe8, 3]),
                test_prl(0x563a, &0u16.to_le_bytes()),
                direct,
            ]
            .concat();
            let mut native = with_direct_paragraph(&papx);
            native.configure_table_styles(0x0112, true);
            native.styles = observed_table_style_formatting().styles;
            native.styles[0]
                .as_mut()
                .unwrap()
                .table
                .as_mut()
                .unwrap()
                .tapx = leaked(tapx);
            let (defaults, cells) = native.table_cell_margins(Some(0)).unwrap();
            assert!(!native.unsupported_table_properties);
            let mut properties = native.table_properties_native(109, 0, &[]).unwrap();
            properties.row.resolve_style_aware_margins(defaults, cells);
            assert_eq!(properties.row.cells[0].margins[1], Some(expected));
            assert_eq!(properties.row.cells[0].width, 1000);
            // TInsert before the selection is established cell geometry.
            assert!(!native.unsupported_table_properties);
        }
    }

    #[test]
    fn native_table_acquisition_resets_authored_shading_at_each_tistd() {
        let definition = test_prl(0xd608, &[6, 0, 1, 0, 0, 0xd0, 7]);
        let tistd = |style: u16| test_prl(0x563a, &style.to_le_bytes());
        let compatibility = test_prl(0xd612, &[10, 0, 0, 0, 255, 0x12, 0x34, 0x56, 0, 0, 0]);
        let raw_nil = test_prl(0xd670, &[10, 255, 255, 255, 255, 255, 255, 255, 255, 0, 0]);

        let acquire = |ordered: Vec<u8>| {
            let papx = [vec![0, 0], ordered].concat();
            let mut formatting = with_direct_paragraph(&papx);
            formatting.configure_table_styles(0x0112, true);
            let properties = formatting.table_properties_native(109, 0, &[]).unwrap();
            (properties, formatting.unsupported_table_properties)
        };

        let (before_reset, unsupported) = acquire(
            [
                definition.clone(),
                tistd(1),
                compatibility.clone(),
                raw_nil.clone(),
            ]
            .concat(),
        );
        assert!(
            !unsupported,
            "established shading records around TIstd are admitted"
        );
        assert!(matches!(
            &before_reset.row.cells[0].prepared_shading,
            Some(table::PreparedCellShading::Explicit(shading))
                if shading.direct_background().as_deref() == Some("123456")
        ));

        let (reversed, unsupported) = acquire(
            [
                definition.clone(),
                tistd(1),
                raw_nil.clone(),
                compatibility.clone(),
            ]
            .concat(),
        );
        assert!(
            !unsupported,
            "established shading records around TIstd are admitted"
        );
        assert!(matches!(
            &reversed.row.cells[0].prepared_shading,
            Some(table::PreparedCellShading::Explicit(shading))
                if shading.direct_background().as_deref() == Some("123456")
        ));

        let (after_reset, unsupported) = acquire(
            [
                definition,
                tistd(1),
                compatibility,
                raw_nil.clone(),
                tistd(2),
                raw_nil,
            ]
            .concat(),
        );
        assert!(
            !unsupported,
            "established shading records around TIstd are admitted"
        );
        assert_eq!(after_reset.row.table_style, Some(2));
        assert!(matches!(
            after_reset.row.cells[0].prepared_shading,
            Some(table::PreparedCellShading::StyleDeferred)
        ));
        assert_eq!(after_reset.row.cells[0].compatibility_shading, None);
        assert!(after_reset.row.cells[0].raw_nil_authored);
    }

    #[test]
    fn native_table_acquisition_retains_d635_authored_state_across_tistd() {
        let definition = test_prl(0xd608, &[6, 0, 1, 0, 0, 0xe8, 3]);
        let preferred = test_prl(0xd635, &[5, 0, 1, 3, 0xa0, 5]);
        let nil = test_prl(0xd635, &[5, 0, 1, 0, 0, 0]);
        let tistd = |style: u16| test_prl(0x563a, &style.to_le_bytes());

        let acquire = |ordered: Vec<u8>| {
            let papx = [vec![0, 0], ordered].concat();
            let mut formatting = with_direct_paragraph(&papx);
            formatting.configure_table_styles(0x0112, true);
            formatting.table_properties_native(109, 0, &[]).unwrap().row
        };

        for ordered in [
            [definition.clone(), preferred.clone(), tistd(1)].concat(),
            [definition.clone(), tistd(1), preferred.clone()].concat(),
            [definition.clone(), preferred.clone(), tistd(1), tistd(2)].concat(),
        ] {
            let row = acquire(ordered);
            assert_eq!(row.cells[0].width, 1000);
            assert_eq!(
                row.cells[0].preferred,
                Some(table::PreferredWidth::Dxa(1440))
            );
        }

        let row = acquire([definition, preferred, tistd(1), nil].concat());
        assert_eq!(row.cells[0].width, 1000);
        assert_eq!(row.cells[0].preferred, None);
    }

    #[test]
    fn native_table_acquisition_preserves_tdxacol_across_same_count_tdef() {
        fn definition(boundaries: &[i16]) -> Vec<u8> {
            let count = boundaries.len() - 1;
            let mut operand = vec![0, 0, count as u8];
            for boundary in boundaries {
                operand.extend_from_slice(&boundary.to_le_bytes());
            }
            operand.resize(operand.len() + count * 20, 0);
            let cb = (operand.len() - 1) as u16;
            operand[..2].copy_from_slice(&cb.to_le_bytes());
            test_prl(0xd608, &operand)
        }
        let first = definition(&[0, 1500, 6000, 9000]);
        let tistd = test_prl(0x563a, &21u16.to_le_bytes());

        for (width, second, expected) in [
            (
                test_prl(0x7623, &[1, 2, 0xdc, 5]),
                definition(&[0, 1500, 3000, 6000]),
                [1500, 1500, 3000],
            ),
            (
                test_prl(0x7623, &[1, 2, 0xb8, 0xb]),
                definition(&[0, 2500, 4000, 9000]),
                [2500, 3000, 5000],
            ),
        ] {
            for ordered in [
                [
                    first.clone(),
                    width.clone(),
                    second.clone(),
                    test_prl(0x3615, &[0]),
                ]
                .concat(),
                [
                    first.clone(),
                    second.clone(),
                    width.clone(),
                    test_prl(0x3615, &[0]),
                ]
                .concat(),
            ] {
                let papx = [vec![0, 0], ordered.clone()].concat();
                let mut formatting = with_direct_paragraph(&papx);
                formatting.configure_table_styles(0x0112, true);
                let properties = formatting.table_properties_native(109, 0, &[]).unwrap();
                assert_eq!(
                    properties
                        .row
                        .cells
                        .iter()
                        .map(|cell| cell.width)
                        .collect::<Vec<_>>(),
                    expected
                );
                assert!(
                    !formatting.unsupported_table_properties,
                    "the proven geometry profile has its own open gate"
                );

                let papx = [vec![0, 0], [ordered, tistd.clone()].concat()].concat();
                let mut formatting = with_direct_paragraph(&papx);
                formatting.configure_table_styles(0x0112, true);
                let properties = formatting.table_properties_native(109, 0, &[]).unwrap();
                assert_eq!(properties.row.table_style, Some(21));
                assert!(
                    !formatting.unsupported_table_properties,
                    "TIstd after the proven geometry profile is admitted"
                );
            }
        }
    }

    #[test]
    fn native_table_acquisition_preserves_varied_tdxacol_ranges_and_order() {
        fn definition(boundaries: &[i16]) -> Vec<u8> {
            let count = boundaries.len() - 1;
            let mut operand = vec![0, 0, count as u8];
            for boundary in boundaries {
                operand.extend_from_slice(&boundary.to_le_bytes());
            }
            operand.resize(operand.len() + count * 20, 0);
            let cb = (operand.len() - 1) as u16;
            operand[..2].copy_from_slice(&cb.to_le_bytes());
            test_prl(0xd608, &operand)
        }
        let first = definition(&[0, 1500, 6000, 9000]);
        let second = definition(&[0, 2500, 4000, 9000]);
        let width = |first: u8, limit: u8, value: u16| {
            let [lo, hi] = value.to_le_bytes();
            test_prl(0x7623, &[first, limit, lo, hi])
        };

        for (widths, expected) in [
            (vec![width(0, 1, 1200)], [1200, 1500, 5000]),
            (vec![width(2, 3, 4800)], [2500, 1500, 4800]),
            (
                vec![width(0, 1, 1200), width(2, 3, 4800)],
                [1200, 1500, 4800],
            ),
            (
                vec![width(0, 2, 2000), width(1, 3, 4000)],
                [2000, 4000, 4000],
            ),
            (
                vec![width(1, 3, 4000), width(0, 2, 2000)],
                [2000, 2000, 4000],
            ),
        ] {
            for before_second_definition in [true, false] {
                let mut ordered = vec![first.clone()];
                if before_second_definition {
                    ordered.extend(widths.clone());
                    ordered.push(second.clone());
                } else {
                    ordered.push(second.clone());
                    ordered.extend(widths.clone());
                }
                ordered.push(test_prl(0x3615, &[0]));
                let papx = [vec![0, 0], ordered.concat()].concat();
                let mut formatting = with_direct_paragraph(&papx);
                formatting.configure_table_styles(0x0112, true);
                let properties = formatting.table_properties_native(109, 0, &[]).unwrap();
                assert_eq!(
                    properties
                        .row
                        .cells
                        .iter()
                        .map(|cell| cell.width)
                        .collect::<Vec<_>>(),
                    expected
                );
                assert!(!formatting.unsupported_table_properties);
            }
        }
    }

    #[test]
    fn native_tistd_resets_only_independently_authored_row_properties_in_data_order() {
        let before_tistd = [
            test_prl(0x2416, &[1]),
            test_prl(0x2417, &[1]),
            test_prl(0x7621, &[0, 1, 0xe8, 3]),
            test_prl(0x548a, &2u16.to_le_bytes()),
            test_prl(0x3404, &[1]),
            test_prl(0x3466, &[1]),
            test_prl(0x3465, &[1]),
            test_prl(0x360d, &[0x20]),
            test_prl(0x940e, &721u16.to_le_bytes()),
            test_prl(0x9410, &120u16.to_le_bytes()),
            test_prl(0x9601, &720u16.to_le_bytes()),
            test_prl(0x9602, &180u16.to_le_bytes()),
            test_prl(0x9407, &720u16.to_le_bytes()),
            test_prl(0xf614, &[3, 0x70, 0x17]),
            test_prl(0x3615, &[1]),
            test_prl(0x740a, &[0, 0, 0x20, 0]),
            test_prl(0x560b, &1u16.to_le_bytes()),
            test_prl(0x5664, &0u16.to_le_bytes()),
        ]
        .concat();
        let reset = test_prl(0x563a, &1u16.to_le_bytes());
        let data = test_prc_data([before_tistd.clone(), reset.clone()].concat());
        let papx = [vec![0, 0], test_prl(0x646b, &0u32.to_le_bytes())].concat();

        let mut native = with_direct_paragraph_runs(&[(100, 110, papx.clone())], data.clone());
        native.configure_table_styles(0x0112, true);
        let properties = native.table_properties_native(109, 0, &[]).unwrap();
        assert_eq!(properties.row.alignment, (0, false));
        assert!(!properties.row.header);
        assert!(!properties.row.cant_split);
        let (position, overlap) = properties.row.position.direct();
        let position = position.unwrap();
        assert_eq!(position.tblp_x, 36.0);
        assert_eq!(position.left_from_text, 120.0 / 20.0);
        assert_eq!(overlap, None);
        assert_eq!(properties.row.left, 720);
        assert_eq!(properties.row.gap, 180);
        assert_eq!(properties.row.height, 720);
        assert_eq!(
            properties.row.preferred_width,
            Some(table::PreferredWidth::Dxa(6000))
        );
        assert!(properties.row.autofit);
        assert_eq!(properties.row.table_style_options, Some(0x20));
        assert_eq!(properties.row.cells[0].width, 1000);
        assert!(properties.row.bidi);
        assert!(!properties.row.identity.contains_key(&0x3465));
        assert!(native.unsupported_table_properties);

        let after_tistd = [
            reset.clone(),
            test_prl(0x548a, &1u16.to_le_bytes()),
            test_prl(0x3404, &[1]),
            test_prl(0x3466, &[1]),
            test_prl(0x3465, &[1]),
        ]
        .concat();
        let data = test_prc_data(after_tistd);
        let mut native = with_direct_paragraph_runs(&[(100, 110, papx.clone())], data);
        native.configure_table_styles(0x0112, true);
        let properties = native.table_properties_native(109, 0, &[]).unwrap();
        assert_eq!(properties.row.alignment, (1, false));
        assert!(properties.row.header);
        assert!(properties.row.cant_split);
        assert_eq!(properties.row.position.direct().1.as_deref(), Some("never"));

        let repeated = test_prc_data(
            [
                before_tistd,
                reset.clone(),
                test_prl(0x548a, &1u16.to_le_bytes()),
                test_prl(0x3404, &[1]),
                test_prl(0x3466, &[1]),
                test_prl(0x3465, &[1]),
                reset,
            ]
            .concat(),
        );
        let mut native = with_direct_paragraph_runs(&[(100, 110, papx)], repeated);
        native.configure_table_styles(0x0112, true);
        let properties = native.table_properties_native(109, 0, &[]).unwrap();
        assert_eq!(properties.row.alignment, (0, false));
        assert!(!properties.row.header);
        assert!(!properties.row.cant_split);
        assert_eq!(properties.row.position.direct().1, None);
    }

    #[test]
    fn native_current_word_cant_split_policy_is_ordered_and_not_selected_by_nfib() {
        fn native_value(papx: &[u8], effective_nfib: u16) -> bool {
            let mut formatting = with_direct_paragraph(papx);
            formatting.configure_table_styles(effective_nfib, true);
            formatting
                .table_properties_native(109, 0, &[])
                .unwrap()
                .row
                .cant_split
        }

        let modern_then_legacy =
            [vec![0, 0], test_prl(0x3466, &[1]), test_prl(0x3403, &[0])].concat();
        assert!(native_value(&modern_then_legacy, 0x00d9));
        assert!(native_value(&modern_then_legacy, 0x0112));

        let repeated_reset = [
            vec![0, 0],
            test_prl(0x3466, &[1]),
            test_prl(0x563a, &1u16.to_le_bytes()),
            test_prl(0x3403, &[1]),
            test_prl(0x3466, &[1]),
            test_prl(0x563a, &2u16.to_le_bytes()),
            test_prl(0x3403, &[1]),
        ]
        .concat();
        assert!(!native_value(&repeated_reset, 0x0112));

        let modern_after_reset = [repeated_reset, test_prl(0x3466, &[1])].concat();
        assert!(native_value(&modern_after_reset, 0x0112));
    }

    #[test]
    fn table_acquisition_normalizes_explicit_overlap_false_to_omission() {
        fn acquired(overlap: Option<u8>) -> (bool, Option<String>) {
            let mut papx = vec![0, 0];
            if let Some(value) = overlap {
                papx.extend(test_prl(0x3465, &[value]));
            }
            let mut formatting = with_direct_paragraph(&papx);
            formatting.configure_table_styles(0x0112, true);
            let properties = formatting.table_properties_native(109, 0, &[]).unwrap();
            (
                properties.row.identity.contains_key(&0x3465),
                properties.row.position.direct().1,
            )
        }

        assert_eq!(acquired(None), (false, None));
        assert_eq!(acquired(Some(0)), (false, None));
        assert_eq!(acquired(Some(1)), (true, Some("never".into())));
    }

    #[test]
    fn table_properties_follow_mixed_data_indirection_and_reject_bad_records() {
        // Direct PTableProps -> A. A: follow its first PTableProps to B and
        // ignore its tail. B: follow its first PHugePapx to C and ignore its
        // tail. C: apply, ignoring non-first redirects. Every complete PrcData
        // has cbGrpprl >= 10.
        let offset_b = 17u32;
        let offset_c = 29u32;
        let record_a = test_prc_data(
            [
                test_prl(0x646b, &offset_b.to_le_bytes()),
                test_prl(0x2416, &[0]),
                test_prl(0x6646, &u32::MAX.to_le_bytes()),
            ]
            .concat(),
        );
        let record_b = test_prc_data(
            [
                test_prl(0x6646, &offset_c.to_le_bytes()),
                test_prl(0x563a, &99u16.to_le_bytes()),
            ]
            .concat(),
        );
        let record_c = test_prc_data(
            [
                test_prl(0x2416, &[1]),
                test_prl(0x2417, &[1]),
                test_prl(0x6646, &u32::MAX.to_le_bytes()),
                test_prl(0x646b, &u32::MAX.to_le_bytes()),
                test_prl(0x7621, &[0, 1, 0xe8, 3]),
                test_prl(0x3404, &[1]),
            ]
            .concat(),
        );
        assert_eq!(record_a.len(), offset_b as usize);
        assert_eq!(record_a.len() + record_b.len(), offset_c as usize);
        let data = [record_a, record_b, record_c].concat();
        let papx = [vec![0, 0], test_prl(0x646b, &0u32.to_le_bytes())].concat();
        let mut formatting = with_direct_paragraph_runs(&[(100, 110, papx.clone())], data);
        formatting.configure_table_styles(0x0112, true);
        let properties = formatting.table_properties_native(109, 0, &[]).unwrap();
        assert!(properties.in_table && properties.row_end && properties.row.header);
        assert_eq!(properties.row.cells[0].width, 1000);
        assert_eq!(properties.row.table_style, None);

        let cycle = test_prc_data(
            [
                test_prl(0x646b, &0u32.to_le_bytes()),
                test_prl(0x563a, &1u16.to_le_bytes()),
            ]
            .concat(),
        );
        let mut formatting = with_direct_paragraph_runs(&[(100, 110, papx.clone())], cycle);
        formatting.configure_table_styles(0x0112, true);
        assert!(formatting
            .table_properties_native(109, 0, &[])
            .err()
            .unwrap()
            .contains("cyclic"));

        let mut truncated = 10u16.to_le_bytes().to_vec();
        truncated.extend([0u8; 9]);
        let mut formatting = with_direct_paragraph_runs(&[(100, 110, papx)], truncated);
        formatting.configure_table_styles(0x0112, true);
        assert!(formatting
            .table_properties_native(109, 0, &[])
            .err()
            .unwrap()
            .contains("outside Data stream"));
    }

    #[test]
    fn supported_paragraph_prm_does_not_report_character_loss() {
        let mut f = empty();
        for code in [0x09, 0x18, 0x19] {
            f.direct_text_run(0, None, 0, 0x0100 | (code << 1), &[], "x".into())
                .unwrap();
        }
        assert!(!f.unsupported_piece_properties && !f.unsupported_character_properties);
    }

    #[test]
    fn undefined_style_property_is_skipped() {
        let style = |chpx: &'static [u8]| Style {
            kind: 1,
            base: 0xfff,
            chpx,
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        };
        let run = |chpx: &'static [u8]| {
            let mut f = empty();
            f.styles = vec![Some(style(chpx))];
            let run = f
                .direct_text_run(0, None, 0, 1, &[&[]], "quartz".into())
                .unwrap();
            assert!(!f.unsupported_character_properties);
            serde_json::to_value(run).unwrap()
        };
        let plain = run(&[]);
        crate::rejection::take_best_effort();
        // 0x0066 is not an MS-DOC 2.6 opcode (only a property identifier).
        assert_eq!(run(&[0x66, 0x00, 0x00]), plain);
        assert!(crate::rejection::take_best_effort().contains(&(
            crate::rejection::BestEffort::Skipped,
            "unknown Word property"
        )));
    }

    #[test]
    fn custom_hresi_in_any_owner_projects_as_standard_breaking() {
        let normal = &[0x4e, 0x48, 1, 0][..];
        let custom = &[0x4e, 0x48, 2, b'q'][..];
        let style = |kind, chpx: &'static [u8]| Style {
            kind,
            base: 0xfff,
            chpx,
            papx: &[],
            table: None,
            language_compatibility: StyleLanguageCompatibility::default(),
        };
        let run = |paragraph_style: &'static [u8], direct: &[u8]| {
            let mut f = empty();
            f.styles = vec![Some(style(1, paragraph_style))];
            let run = f
                .direct_text_run(0, None, 0, 1, &[direct], "quartz".into())
                .unwrap();
            let size = f.direct_normal_style_font_size_pt().unwrap();
            assert!(!f.unsupported_character_properties);
            (serde_json::to_value(run).unwrap(), size)
        };
        let expected = run(normal, normal);
        crate::rejection::take_best_effort();
        for (paragraph_style, direct) in [
            (custom, normal),
            (normal, custom),
            (custom, &[0x4e, 0x48, 1, 0, 0x33, 0x2a, 0][..]),
            (custom, custom),
        ] {
            assert_eq!(run(paragraph_style, direct), expected);
            let notes = crate::rejection::take_best_effort();
            assert!(!notes.is_empty());
            assert!(notes.iter().all(|note| *note
                == (
                    crate::rejection::BestEffort::Approximated,
                    "Word word-breaking method requires a consumer"
                )));
        }
        // A list marker owning a custom method keeps its numbering.
        let mut f = empty();
        f.styles = vec![Some(style(1, normal)), Some(style(1, custom))];
        f.numbering = one_level_list(1, custom);
        assert!(f
            .direct_paragraph(0, None, 0, 1, &[&list_piece(1)])
            .unwrap()
            .numbering
            .is_some());
        assert!(!f.unsupported_character_properties);
    }

    #[test]
    fn hresi_change_does_not_open_unimplemented_table_style_consumers() {
        for chpx in [
            &[0x4e, 0x48, 1, 0][..],
            leaked(ccnf(
                table_style_condition::FIRST_COLUMN,
                &[0x4e, 0x48, 1, 0],
            )),
        ] {
            let mut f = observed_table_style_formatting();
            f.styles[0].as_mut().unwrap().table.as_mut().unwrap().chpx = chpx;
            f.apply_table_character_style(
                &mut Properties::default(),
                Some(TableFormattingKey::unconditional(0)),
            )
            .unwrap();
            assert!(f.unsupported_character_properties);
        }
    }
    #[test]
    fn only_the_character_just_past_the_last_range_lacks_formatting() {
        let (word, table) = super::super::fkp::tests::fixture(Kind::Character);
        let mut f = empty();
        f.characters = Index::read(&word, &table, Kind::Character).unwrap();
        crate::rejection::take_best_effort();
        assert!(f.direct_text_run(0, None, 110, 0, &[], "\r".into()).is_ok());
        assert!(crate::rejection::take_best_effort()
            .iter()
            .any(|(_, site)| *site == "Word final character without formatting range"));
        for fc in [99, 111] {
            assert!(f.direct_text_run(0, None, fc, 0, &[], "x".into()).is_err());
        }
    }
}
