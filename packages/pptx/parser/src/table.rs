//! Tables (`<a:tbl>`): table styles, rows and cells.

use crate::fill::{
    parse_color_node, parse_fill, parse_stroke, parse_style_matrix_fill_from_source,
    parse_table_style_fill,
};
use crate::line_style::{resolve_style_line_ref, style_line_ref_is_explicit_no_line};
use crate::master::{DefaultTextLevels, TableTextLevels};
use crate::text::{
    empty_level_bullets, parse_text_body, resolve_latin_face, InheritedBodyPr, LevelRunProperties,
    RunProperties, HARD_DEFAULT_LATIN_FACE,
};
use crate::theme::PptxThemeSource;
use crate::types::*;
use crate::{
    attr, attr_i64, child, read_zip_str, resolve_path, table_style_presets, PptxZip,
    ResolvedTableCellStyle, TableCellBorderStyle, TableLineStyle, TablePartStyle, TableStyleDef,
    TableStyleFlags, TableStyleFont, TableTextStyle,
};
use ooxml_common::xml_node::attr_flag;
use std::collections::HashMap;

/// Parse ppt/tableStyles.xml into a map of styleId → TableStyleDef.
pub(crate) fn parse_table_styles_xml(
    xml: &str,
    theme_source: &(impl PptxThemeSource + ?Sized),
) -> HashMap<String, TableStyleDef> {
    parse_table_styles_xml_with_relationships(xml, theme_source, &HashMap::new())
}

/// Explicit style blips belong to tableStyles.xml; fillRef blips belong to
/// the theme. Never resolve either against the consuming slide's rIds.
fn parse_table_styles_xml_with_relationships(
    xml: &str,
    theme_source: &(impl PptxThemeSource + ?Sized),
    relationships: &HashMap<String, String>,
) -> HashMap<String, TableStyleDef> {
    let theme = theme_source.colors();
    let mut map = HashMap::new();
    let Ok(doc) = crate::parse_preflighted_pptx_xml(xml) else {
        return map;
    };
    let root = doc.root_element();
    for style_node in root
        .children()
        .filter(|n| n.is_element() && n.tag_name().name() == "tblStyle")
    {
        let Some(style_id) = attr(&style_node, "styleId") else {
            continue;
        };
        let style_id = style_id.to_string();
        let mut def = TableStyleDef::default();

        let parse_on_off_default = |value: Option<String>| -> Option<bool> {
            match value.as_deref() {
                Some("on" | "1" | "true") => Some(true),
                Some("off" | "0" | "false") => Some(false),
                // ST_OnOffStyleType `def` inherits; it is not explicit off.
                Some("def") | None => None,
                _ => None,
            }
        };
        let parse_tc_text = |role: roxmltree::Node<'_, '_>| -> TableTextStyle {
            let Some(text) = child(role, "tcTxStyle") else {
                return TableTextStyle::default();
            };
            // EG_ThemeableFontStyles: `fontRef` names the theme major/minor
            // collection (idx none: no font); `font` carries its own faces.
            let font = child(text, "fontRef")
                .and_then(|font_ref| attr(&font_ref, "idx"))
                .and_then(|idx| match idx.as_str() {
                    "major" => Some(TableStyleFont::Collection("+mj")),
                    "minor" => Some(TableStyleFont::Collection("+mn")),
                    _ => None,
                })
                .or_else(|| {
                    child(text, "font").map(|font| {
                        let face =
                            |name: &str| child(font, name).and_then(|n| attr(&n, "typeface"));
                        TableStyleFont::Faces {
                            latin: face("latin"),
                            ea: face("ea"),
                            cs: face("cs"),
                        }
                    })
                });
            TableTextStyle {
                color: parse_color_node(text, theme),
                bold: parse_on_off_default(attr(&text, "b")),
                italic: parse_on_off_default(attr(&text, "i")),
                font,
            }
        };

        // ECMA-376 §20.1.4.2.4 `CT_TableCellBorderStyle` declares left,
        // right, top, bottom, insideH, and insideV independently. A role's
        // explicit no-fill line is retained as `NoLine`; absence inherits.
        let parse_part = |role: roxmltree::Node<'_, '_>| -> TablePartStyle {
            let Some(tc_style) = child(role, "tcStyle") else {
                return TablePartStyle {
                    text: parse_tc_text(role),
                    ..Default::default()
                };
            };
            // §20.1.4.2.27: the role fill is `fill` or `fillRef`, never a fill
            // child directly on `tcStyle`.
            let fill = child(tc_style, "fill")
                .and_then(|fill| {
                    parse_table_blip_fill(fill, theme, relationships, "ppt/tableStyles.xml")
                        .or_else(|| parse_table_style_fill(fill, theme))
                })
                .or_else(|| {
                    child(tc_style, "fillRef").and_then(|fill_ref| {
                        let index = attr(&fill_ref, "idx")
                            .and_then(|value| value.parse::<u32>().ok())
                            .unwrap_or(0);
                        if index == 0 {
                            Some(Fill::None)
                        } else {
                            parse_style_matrix_fill_from_source(fill_ref, theme_source).or_else(
                                || {
                                    parse_color_node(fill_ref, theme)
                                        .map(|color| Fill::Solid { color })
                                },
                            )
                        }
                    })
                });
            let tc_bdr = child(tc_style, "tcBdr");
            let parse_side = |side: &str| -> TableLineStyle {
                let Some(side_node) = tc_bdr.and_then(|borders| child(borders, side)) else {
                    return TableLineStyle::Unspecified;
                };
                if let Some(line) = child(side_node, "ln") {
                    if child(line, "noFill").is_some() {
                        return TableLineStyle::NoLine;
                    }
                    return TableLineStyle::from_stroke(parse_stroke(line, theme));
                }
                if let Some(line_ref) = child(side_node, "lnRef") {
                    let index = attr(&line_ref, "idx")
                        .and_then(|value| value.parse::<u32>().ok())
                        .unwrap_or(0);
                    if index == 0 {
                        return TableLineStyle::NoLine;
                    }
                    if style_line_ref_is_explicit_no_line(line_ref, theme_source) {
                        return TableLineStyle::NoLine;
                    }
                    return TableLineStyle::from_stroke(resolve_style_line_ref(
                        line_ref,
                        theme_source,
                    ));
                }
                TableLineStyle::Unspecified
            };
            TablePartStyle {
                fill,
                text: parse_tc_text(role),
                borders: TableCellBorderStyle {
                    left: parse_side("left"),
                    right: parse_side("right"),
                    top: parse_side("top"),
                    bottom: parse_side("bottom"),
                    inside_h: parse_side("insideH"),
                    inside_v: parse_side("insideV"),
                    diagonal_tl: parse_side("tl2br"),
                    diagonal_tr: parse_side("tr2bl"),
                },
            }
        };

        // ECMA-376 §20.1.4.2.25: tblBg is a table-sized paint below the
        // thirteen cell roles. Keeping it separate preserves gradients and
        // the alpha composition of band1H/band1V over that background.
        // Background effects (effect/effectRef) are not supported here.
        def.background = child(style_node, "tblBg").and_then(|background| {
            child(background, "fill")
                .and_then(|fill| {
                    parse_table_blip_fill(fill, theme, relationships, "ppt/tableStyles.xml")
                        .or_else(|| parse_table_style_fill(fill, theme))
                })
                .or_else(|| {
                    child(background, "fillRef").and_then(|reference| {
                        parse_style_matrix_fill_from_source(reference, theme_source)
                    })
                })
        });

        macro_rules! parse_role {
            ($xml_name:literal, $field:ident) => {
                if let Some(role) = child(style_node, $xml_name) {
                    def.$field = parse_part(role);
                }
            };
        }
        parse_role!("wholeTbl", whole_tbl);
        // The cell's default grid survives an unspecified whole-table
        // border; an explicit noFill line removes it. Tagged PDF controls
        // distinguish a custom wholeTbl with empty tcBdr (1pt black grid)
        // from the documented No Style, No Grid definition (all NoLine).
        let grid = TableLineStyle::from_stroke(Some(table_style_presets::stroke("000000")));
        for side in [
            &mut def.whole_tbl.borders.left,
            &mut def.whole_tbl.borders.right,
            &mut def.whole_tbl.borders.top,
            &mut def.whole_tbl.borders.bottom,
            &mut def.whole_tbl.borders.inside_h,
            &mut def.whole_tbl.borders.inside_v,
        ] {
            if matches!(side, TableLineStyle::Unspecified) {
                *side = grid.clone();
            }
        }

        parse_role!("band1H", band1_h);
        parse_role!("band2H", band2_h);
        parse_role!("band1V", band1_v);
        parse_role!("band2V", band2_v);
        parse_role!("firstRow", first_row);
        parse_role!("lastRow", last_row);
        parse_role!("firstCol", first_col);
        parse_role!("lastCol", last_col);
        parse_role!("nwCell", nw_cell);
        parse_role!("neCell", ne_cell);
        parse_role!("swCell", sw_cell);
        parse_role!("seCell", se_cell);

        map.insert(style_id, def);
    }
    map
}

#[derive(Clone, Copy)]
enum TablePartRegion {
    Whole,
    Row,
    Column,
    Cell,
}

/// Resolve the table-style cascade for one physical cell. ECMA-376 §21.1.3.11
/// defines thirteen `CT_TablePartStyle` components. PowerPoint applies the
/// general table role first, then banding, edge roles, and finally the corner
/// intersection. A role only replaces fields it actually declares.
#[allow(clippy::too_many_arguments)]
pub(crate) fn resolve_table_cell_style(
    style: &TableStyleDef,
    flags: TableStyleFlags,
    row: usize,
    col: usize,
    row_count: usize,
    col_count: usize,
) -> ResolvedTableCellStyle {
    let last_row = row_count.saturating_sub(1);
    let last_col = col_count.saturating_sub(1);
    let mut resolved = ResolvedTableCellStyle::default();

    let overlay =
        |resolved: &mut ResolvedTableCellStyle, role: &TablePartStyle, region: TablePartRegion| {
            if role.fill.is_some() {
                resolved.fill = role.fill.clone();
            }
            resolved.text.overlay(&role.text);

            resolved.diagonal_tl.overlay(&role.borders.diagonal_tl);
            resolved.diagonal_tr.overlay(&role.borders.diagonal_tr);

            let overlay_line = |target: &mut TableLineStyle, source: &TableLineStyle| {
                target.overlay(source);
            };
            match region {
                TablePartRegion::Whole => {
                    overlay_line(
                        &mut resolved.border_l,
                        if col == 0 {
                            &role.borders.left
                        } else {
                            &role.borders.inside_v
                        },
                    );
                    overlay_line(
                        &mut resolved.border_r,
                        if col == last_col {
                            &role.borders.right
                        } else {
                            &role.borders.inside_v
                        },
                    );
                    overlay_line(
                        &mut resolved.border_t,
                        if row == 0 {
                            &role.borders.top
                        } else {
                            &role.borders.inside_h
                        },
                    );
                    overlay_line(
                        &mut resolved.border_b,
                        if row == last_row {
                            &role.borders.bottom
                        } else {
                            &role.borders.inside_h
                        },
                    );
                }
                TablePartRegion::Row => {
                    overlay_line(
                        &mut resolved.border_l,
                        if col == 0 {
                            &role.borders.left
                        } else {
                            &role.borders.inside_v
                        },
                    );
                    overlay_line(
                        &mut resolved.border_r,
                        if col == last_col {
                            &role.borders.right
                        } else {
                            &role.borders.inside_v
                        },
                    );
                    overlay_line(&mut resolved.border_t, &role.borders.top);
                    overlay_line(&mut resolved.border_b, &role.borders.bottom);
                }
                TablePartRegion::Column => {
                    overlay_line(&mut resolved.border_l, &role.borders.left);
                    overlay_line(&mut resolved.border_r, &role.borders.right);
                    overlay_line(
                        &mut resolved.border_t,
                        if row == 0 {
                            &role.borders.top
                        } else {
                            &role.borders.inside_h
                        },
                    );
                    overlay_line(
                        &mut resolved.border_b,
                        if row == last_row {
                            &role.borders.bottom
                        } else {
                            &role.borders.inside_h
                        },
                    );
                }
                TablePartRegion::Cell => {
                    overlay_line(&mut resolved.border_l, &role.borders.left);
                    overlay_line(&mut resolved.border_r, &role.borders.right);
                    overlay_line(&mut resolved.border_t, &role.borders.top);
                    overlay_line(&mut resolved.border_b, &role.borders.bottom);
                }
            }
        };

    overlay(&mut resolved, &style.whole_tbl, TablePartRegion::Whole);
    if flags.band_row {
        let band_row = row.saturating_sub(usize::from(flags.first_row));
        overlay(
            &mut resolved,
            if band_row % 2 == 0 {
                &style.band1_h
            } else {
                &style.band2_h
            },
            TablePartRegion::Row,
        );
    }
    // ECMA-376 §20.1.4.2.2/.4 define vertical band roles. PowerPoint
    // applies them to the interior
    // columns after enabled first/last-column regions are reserved. Tagged
    // PDF combined-flag controls distinguish this from overwriting a row
    // band: an edge column retains its horizontal band but gets no vertical
    // band fill (both-bands and all-flags counterexamples).
    if flags.band_col && !(flags.first_col && col == 0 || flags.last_col && col == last_col) {
        let band_col = col.saturating_sub(usize::from(flags.first_col));
        overlay(
            &mut resolved,
            if band_col % 2 == 0 {
                &style.band1_v
            } else {
                &style.band2_v
            },
            TablePartRegion::Column,
        );
    }
    if flags.first_row && row == 0 {
        overlay(&mut resolved, &style.first_row, TablePartRegion::Row);
    }
    if flags.last_row && row == last_row {
        overlay(&mut resolved, &style.last_row, TablePartRegion::Row);
    }
    if flags.first_col && col == 0 {
        overlay(&mut resolved, &style.first_col, TablePartRegion::Column);
    }
    if flags.last_col && col == last_col {
        overlay(&mut resolved, &style.last_col, TablePartRegion::Column);
    }
    if flags.first_row && row == 0 && flags.first_col && col == 0 {
        overlay(&mut resolved, &style.nw_cell, TablePartRegion::Cell);
    }
    if flags.first_row && row == 0 && flags.last_col && col == last_col {
        overlay(&mut resolved, &style.ne_cell, TablePartRegion::Cell);
    }
    if flags.last_row && row == last_row && flags.first_col && col == 0 {
        overlay(&mut resolved, &style.sw_cell, TablePartRegion::Cell);
    }
    if flags.last_row && row == last_row && flags.last_col && col == last_col {
        overlay(&mut resolved, &style.se_cell, TablePartRegion::Cell);
    }

    resolved
}

/// The list-level base a table cell's text inherits, built before the cell's
/// own text is parsed so its lstStyle, paragraph defRPr and runs apply over it
/// and every theme token resolves with the completed cascade (issue #1627).
///
/// * Latin: the table style's tcTxStyle face, else the theme minor font, else
///   the hard default. Observed: a cell of a built-in table style rendered in
///   the master theme's minor font even when defaultTextStyle named another
///   face (issue #1620); a cell of no table style, or of a custom style whose
///   tcTxStyle names no font, also rendered in the theme minor font at every
///   level, not in the defaultTextStyle or master otherStyle face (#1628). A
///   style fontRef whose collection has an empty Latin face gives the hard default face.
/// * ea/cs: a tcTxStyle `fontRef` is the CT_FontReference a shape's p:style
///   uses; the text-box controls (#1627 N13, N20, I26, P31-P35) and the
///   table-lang controls show a fontRef naming its collection for the ea and
///   cs slots as well as Latin. A cell without a style font takes the minor
///   collection like its Latin face; a tcTxStyle `<a:font>` supplies its own
///   authored ea/cs. A token or literal authored in the cell overrides it,
///   `typeface=""` included.
/// * No list-style language or faces: cells take neither the defaultTextStyle
///   nor the otherStyle faces (#1628), and the #1627 table-lang controls show
///   no defaultTextStyle lang (ja-JP, ko-KR, he-IL) or literal ea/cs reaching
///   a cell, styled or not, while the text-box twins took them. Only the
///   cell's own lang / altLang apply.
pub(crate) fn table_cell_chain(
    style_font: Option<&TableStyleFont>,
    theme: &HashMap<String, String>,
) -> LevelRunProperties {
    let theme_minor = || resolve_latin_face("+mn-lt", theme);
    let (face, ea, cs) = match style_font {
        // A fontRef collection holds for ea/cs whatever its Latin face; an
        // empty Latin face takes the hard default face (#1627 table-lang TE*, like a
        // shape's fontRef, XE*).
        Some(TableStyleFont::Collection(set)) => (
            resolve_latin_face(&format!("{set}-lt"), theme),
            Some(format!("{set}-ea")),
            Some(format!("{set}-cs")),
        ),
        // `<a:font>` faces are authored values: a Latin token naming an empty
        // slot is unspecified and the cell falls through to the theme minor
        // face (#1620 / #1628 behaviour); ea/cs are used as authored.
        Some(TableStyleFont::Faces { latin, ea, cs }) => (
            latin
                .as_deref()
                .and_then(|face| resolve_latin_face(face, theme))
                .or_else(theme_minor),
            ea.clone(),
            cs.clone(),
        ),
        None => (
            theme_minor(),
            Some("+mn-ea".to_owned()),
            Some("+mn-cs".to_owned()),
        ),
    };
    let face = face.or_else(|| Some(HARD_DEFAULT_LATIN_FACE.to_owned()));
    std::array::from_fn(|_| {
        RunProperties::script_base(ea.clone(), cs.clone(), None, None)
            // Sizes stay on the level-size tier (`TableTextLevels`), which
            // the renderer applies to runs without their own size.
            .with_chain_face_and_size(face.clone(), None)
    })
}

/// Apply the resolved style below direct `tcPr` formatting. This separate step
/// makes the precedence rule testable without constructing a complete package.
pub(crate) fn apply_resolved_table_cell_style(
    cell: &mut TableCell,
    effective: ResolvedTableCellStyle,
) {
    if !cell.has_direct_fill {
        cell.fill = effective.fill;
    }
    if cell.text_color.is_none() {
        cell.text_color = effective.text.color;
    }
    if let (Some(b), Some(tb)) = (effective.text.bold, cell.text_body.as_mut()) {
        if tb.default_bold.is_none() {
            tb.default_bold = Some(b);
        }
    }
    if let (Some(i), Some(tb)) = (effective.text.italic, cell.text_body.as_mut()) {
        if tb.default_italic.is_none() {
            tb.default_italic = Some(i);
        }
    }
    if !cell.has_direct_border_l {
        effective.border_l.apply_to(&mut cell.border_l);
    }
    if !cell.has_direct_border_r {
        effective.border_r.apply_to(&mut cell.border_r);
    }
    if !cell.has_direct_border_t {
        effective.border_t.apply_to(&mut cell.border_t);
    }
    if !cell.has_direct_border_b {
        effective.border_b.apply_to(&mut cell.border_b);
    }
    if !cell.has_direct_diagonal_tl {
        effective.diagonal_tl.apply_to(&mut cell.diagonal_tl);
    }
    if !cell.has_direct_diagonal_tr {
        effective.diagonal_tr.apply_to(&mut cell.diagonal_tr);
    }
}

pub(crate) fn parse_table(
    tbl: roxmltree::Node<'_, '_>,
    t: &Transform,
    theme_source: &(impl PptxThemeSource + ?Sized),
    rels: &HashMap<String, String>,
    source_part: &str,
    default_text: &DefaultTextLevels,
    zip: &mut PptxZip,
) -> Option<TableElement> {
    let theme = theme_source.colors();
    // Parse tblPr attributes and look up table style
    let tbl_pr = child(tbl, "tblPr");
    let style_id = tbl_pr
        .and_then(|n| child(n, "tableStyleId"))
        .and_then(|n| n.text())
        .map(|s| s.to_string());
    let flag = |attr_name: &str| -> bool {
        tbl_pr
            .and_then(|n| attr_flag(&n, attr_name))
            .unwrap_or(false)
    };
    let first_row = flag("firstRow");
    let last_row = flag("lastRow");
    // ECMA-376 §21.1.3.13 (a:tblPr@rtl): right-to-left table layout.
    let rtl = flag("rtl");
    let band_row = flag("bandRow");
    let band_col = flag("bandCol");
    let first_col = flag("firstCol");
    let last_col = flag("lastCol");

    // Load style definitions once
    let table_styles_xml = read_zip_str(zip, "ppt/tableStyles.xml").ok();
    let style_relationships = read_zip_str(zip, "ppt/_rels/tableStyles.xml.rels")
        .ok()
        .map(|xml| {
            ooxml_common::rels::parse_rels(&xml)
                .into_iter()
                .filter(|(_, rel)| rel.mode == ooxml_common::rels::TargetMode::Internal)
                .map(|(id, rel)| (id, rel.target))
                .collect::<HashMap<_, _>>()
        })
        .unwrap_or_default();
    let table_styles = table_styles_xml
        .as_deref()
        .map(|xml| {
            parse_table_styles_xml_with_relationships(xml, theme_source, &style_relationships)
        })
        .unwrap_or_default();
    let style_owned: Option<TableStyleDef> = style_id
        .as_deref()
        .and_then(|id| {
            table_styles
                .get(id)
                .cloned()
                .or_else(|| table_style_presets::lookup_builtin_table_style(id, theme_source))
        })
        .or_else(|| {
            // [MS-OE376] §2.1.1343(a): an unresolved ID applies no table style.
            // Tagged PowerPoint controls for omitted tblPr/ID, unknown and zero
            // IDs (flags absent/all enabled) retain a plain 1pt black grid, even
            // with a contrasting tblStyleLst default. Direct cell formatting wins.
            table_style_presets::lookup_builtin_table_style(
                "{5940675A-B579-460E-94D1-54222C63F5DA}",
                theme_source,
            )
        });
    let style = style_owned.as_ref();

    let cols: Vec<i64> = tbl
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "tblGrid")
        .map(|grid| {
            grid.children()
                .filter(|n| n.is_element() && n.tag_name().name() == "gridCol")
                .filter_map(|n| attr_i64(&n, "w"))
                .collect()
        })
        .unwrap_or_default();

    if cols.is_empty() {
        return None;
    }

    let col_count = cols.len();

    let style_flags = TableStyleFlags {
        first_row,
        last_row,
        first_col,
        last_col,
        band_row,
        band_col,
    };
    let row_nodes: Vec<_> = tbl
        .children()
        .filter(|n| n.is_element() && n.tag_name().name() == "tr")
        .collect();
    let row_count = row_nodes.len();
    // The table-style tier of each cell's text is known from its position, so
    // the cell text is parsed over it (see `table_cell_chain`).
    let cell_font = |ri: usize, ci: usize| -> Option<TableStyleFont> {
        let s = style?;
        resolve_table_cell_style(s, style_flags, ri, ci, row_count, col_count)
            .text
            .font
    };
    let mut rows: Vec<TableRow> = row_nodes
        .iter()
        .enumerate()
        .map(|(ri, tr)| {
            parse_table_row_with(
                *tr,
                theme,
                rels,
                source_part,
                &default_text.table,
                zip,
                |ci| table_cell_chain(cell_font(ri, ci).as_ref(), theme),
            )
        })
        .collect();

    // Apply table style fills and borders to each cell
    for (ri, row) in rows.iter_mut().enumerate() {
        for (ci, cell) in row.cells.iter_mut().enumerate() {
            if let Some(s) = style {
                let effective =
                    resolve_table_cell_style(s, style_flags, ri, ci, row_count, col_count);

                // Direct `tcPr` formatting is the final tier. The presence flags
                // preserve an authored noFill/no-line, which is not equivalent to
                // an omitted property inheriting the table style.
                apply_resolved_table_cell_style(cell, effective);
            }
        }
    }

    Some(TableElement {
        math_fallback: None,
        // §21.1.3.15 CT_TableProperties admits direct EG_FillProperties.
        // Direct table formatting overrides the style's tblBg, including noFill.
        background: tbl_pr
            .and_then(|properties| {
                parse_table_blip_fill(properties, theme, rels, source_part)
                    .or_else(|| parse_fill(properties, theme))
            })
            .or_else(|| style.and_then(|s| s.background.clone())),
        id: None,
        x: t.x,
        y: t.y,
        width: t.cx,
        height: t.cy,
        rotation: t.rot,
        flip_h: t.flip_h,
        flip_v: t.flip_v,
        cols,
        rows,
        rtl,
        row_height_rule: Default::default(),
    })
}

fn parse_table_row_with(
    tr: roxmltree::Node<'_, '_>,
    theme: &HashMap<String, String>,
    rels: &HashMap<String, String>,
    source_part: &str,
    table_text: &TableTextLevels,
    zip: &mut PptxZip,
    chain_for: impl Fn(usize) -> LevelRunProperties,
) -> TableRow {
    let height = attr_i64(&tr, "h").unwrap_or(0);
    let cells: Vec<TableCell> = tr
        .children()
        .filter(|n| n.is_element() && n.tag_name().name() == "tc")
        .enumerate()
        .map(|(ci, tc)| {
            parse_table_cell_with_chain(
                tc,
                theme,
                rels,
                source_part,
                table_text,
                &chain_for(ci),
                zip,
            )
        })
        .collect();
    TableRow { height, cells }
}

/// A table cell outside any table-style context (tests).
#[cfg(test)]
pub(crate) fn parse_table_cell(
    tc: roxmltree::Node<'_, '_>,
    theme: &HashMap<String, String>,
    rels: &HashMap<String, String>,
    source_part: &str,
    table_text: &TableTextLevels,
    zip: &mut PptxZip,
) -> TableCell {
    let chain = table_cell_chain(None, theme);
    parse_table_cell_with_chain(tc, theme, rels, source_part, table_text, &chain, zip)
}

/// CT_TableCellProperties and CT_TableStyleCellStyle both admit blipFill
/// (§§21.1.3.17 / 20.1.4.2.27). The generic colour fill parser deliberately
/// cannot resolve image relationships; use the same blip grammar as shapes.
/// OPC Part 2 §6.4.1 resolves against the owning slide/layout/master part
/// for direct fills, or tableStyles.xml for explicit style fills.
fn parse_table_blip_fill(
    node: roxmltree::Node<'_, '_>,
    theme: &HashMap<String, String>,
    relationships: &HashMap<String, String>,
    source_part: &str,
) -> Option<Fill> {
    let blip = child(node, "blipFill")?;
    crate::fill::parse_blip_fill(blip, theme, &mut |id| {
        relationships
            .get(id)
            .map(|target| resolve_path(source_part, target))
    })
}

fn parse_table_cell_with_chain(
    tc: roxmltree::Node<'_, '_>,
    theme: &HashMap<String, String>,
    rels: &HashMap<String, String>,
    source_part: &str,
    table_text: &TableTextLevels,
    chain: &LevelRunProperties,
    zip: &mut PptxZip,
) -> TableCell {
    let tc_pr = child(tc, "tcPr");
    // tcPr > anchor controls vertical text alignment within the cell
    let anchor = tc_pr
        .and_then(|n| attr(&n, "anchor"))
        .map(|a| a.to_string());
    let text_direction = tc_pr.and_then(|n| attr(&n, "vert"));
    // Table-cell margins (tcPr marL/marT/marR/marB) play the role of the
    // inherited insets for the cell's text body.
    let text_insets = tc_pr.map(|n| InheritedBodyPr {
        insets: [
            attr_i64(&n, "marL"),
            attr_i64(&n, "marT"),
            attr_i64(&n, "marR"),
            attr_i64(&n, "marB"),
        ],
        ..InheritedBodyPr::default()
    });
    let text_body = child(tc, "txBody").map(|n| {
        let mut body = parse_text_body(
            n,
            theme,
            rels,
            source_part,
            None,
            // Master otherStyle sizes (`TableTextLevels`); the table-style
            // face tier is in `chain` (`table_cell_chain`).
            table_text.sizes,
            std::array::from_fn(|_| None),
            chain.clone(),
            table_text.indents,
            Some(&table_text.tabs),
            &empty_level_bullets(),
            anchor,
            text_insets,
            &table_text.paragraphs,
            // Every level carries an explicit marL (`TableTextLevels`).
            &Default::default(),
            zip,
        );
        // ECMA-376 §21.1.3.17: cell margins belong to tcPr (defaults
        // 0.1in horizontally and 0.05in vertically). Tagged PowerPoint PDF
        // controls with bodyPr 9pt and tcPr 1pt retain the 1pt cell margins;
        // bodyPr insets do not override these cell-owned properties.
        let margin = |name, default| tc_pr.and_then(|n| attr_i64(&n, name)).unwrap_or(default);
        body.l_ins = margin("marL", 91_440);
        body.r_ins = margin("marR", 91_440);
        body.t_ins = margin("marT", 45_720);
        body.b_ins = margin("marB", 45_720);
        // Table-cell text direction is authored on tcPr rather than txBody's
        // bodyPr (ECMA-376 §21.1.3.17 CT_TableCellProperties@vert).
        if let Some(direction) = text_direction.as_deref() {
            body.vert = direction.to_owned();
        }
        // PowerPoint applies neither a text warp nor an autofit mode of bodyPr
        // in a cell. In its PDFs of pptx-021 (Windows and Mac) a textInflate
        // cell is flat text in a 24 pt row (slide 8, W1), three lines under
        // normAutofit fontScale 50 % stay at 20 pt and grow the row to 72 pt
        // (W3), and spAutoFit gives the rows of a plain cell (slide 5, D2).
        // Measured in horizontal cells; other presets, lnSpcReduction and
        // rotated cells are taken to follow.
        body.text_warp = None;
        body.auto_fit = "none".to_owned();
        body.font_scale = None;
        body.ln_spc_reduction = None;
        body
    });

    let fill = tc_pr.and_then(|n| {
        parse_table_blip_fill(n, theme, rels, source_part).or_else(|| parse_fill(n, theme))
    });

    // ECMA-376 §21.1.3.17 (`CT_TableCellProperties`) makes direct formatting
    // the final cascade tier. Presence must be tracked separately because
    // direct `noFill`/no-line legitimately parse to no painted stroke.
    let has_direct_fill = tc_pr.is_some_and(|n| {
        [
            "noFill",
            "solidFill",
            "gradFill",
            "blipFill",
            "pattFill",
            "grpFill",
        ]
        .iter()
        .any(|name| child(n, name).is_some())
    });
    let has_direct_border_l = tc_pr.is_some_and(|n| child(n, "lnL").is_some());
    let has_direct_border_r = tc_pr.is_some_and(|n| child(n, "lnR").is_some());
    let has_direct_border_t = tc_pr.is_some_and(|n| child(n, "lnT").is_some());
    let has_direct_border_b = tc_pr.is_some_and(|n| child(n, "lnB").is_some());
    let has_direct_diagonal_tl = tc_pr.is_some_and(|n| child(n, "lnTlToBr").is_some());
    let has_direct_diagonal_tr = tc_pr.is_some_and(|n| child(n, "lnBlToTr").is_some());

    let border_l = tc_pr
        .and_then(|n| child(n, "lnL"))
        .and_then(|n| parse_stroke(n, theme));
    let border_r = tc_pr
        .and_then(|n| child(n, "lnR"))
        .and_then(|n| parse_stroke(n, theme));
    let border_t = tc_pr
        .and_then(|n| child(n, "lnT"))
        .and_then(|n| parse_stroke(n, theme));
    let border_b = tc_pr
        .and_then(|n| child(n, "lnB"))
        .and_then(|n| parse_stroke(n, theme));
    // Diagonal borders: lnTlToBr (top-left→bottom-right) and lnBlToTr (bottom-left→top-right)
    // These are CT_LineProperties elements (same structure as lnL/lnR/lnT/lnB)
    let diagonal_tl = tc_pr
        .and_then(|n| child(n, "lnTlToBr"))
        .and_then(|n| parse_stroke(n, theme));
    let diagonal_tr = tc_pr
        .and_then(|n| child(n, "lnBlToTr"))
        .and_then(|n| parse_stroke(n, theme));

    let grid_span: u32 = attr(&tc, "gridSpan")
        .and_then(|v| v.parse().ok())
        .unwrap_or(1);
    let row_span: u32 = attr(&tc, "rowSpan")
        .and_then(|v| v.parse().ok())
        .unwrap_or(1);
    let h_merge = attr_flag(&tc, "hMerge").unwrap_or(false);
    let v_merge = attr_flag(&tc, "vMerge").unwrap_or(false);

    TableCell {
        text_body,
        // CT_TableCellProperties@horzOverflow defaults to clip. Keep authored
        // choices on the cell rather than borrowing shape bodyPr overflow.
        // An invalid token cannot enable overflow: the omitted/default path clips.
        horz_overflow: tc_pr
            .and_then(|n| attr(&n, "horzOverflow"))
            .and_then(|value| {
                // ST_TextHorzOverflowType derives from xsd:token. For these
                // single-word enum values, XML whitespace collapse reduces to
                // trimming U+0020, TAB, LF and CR. Internal whitespace cannot
                // match either value; Unicode whitespace is not XML whitespace.
                match value.trim_matches(&[' ', '\t', '\n', '\r'][..]) {
                    "clip" => Some("clip".to_owned()),
                    "overflow" => Some("overflow".to_owned()),
                    _ => None,
                }
            }),
        fill,
        has_direct_fill,
        text_color: None,
        border_l,
        border_r,
        border_t,
        border_b,
        has_direct_border_l,
        has_direct_border_r,
        has_direct_border_t,
        has_direct_border_b,
        has_direct_diagonal_tl,
        has_direct_diagonal_tr,
        diagonal_tl,
        diagonal_tr,
        grid_span,
        row_span,
        h_merge,
        v_merge,
    }
}

#[cfg(test)]
mod table_tests {
    use super::*;
    use crate::master::LayoutPlaceholders;
    use crate::shape::parse_sp_tree_node;
    use crate::theme::PptxTheme;
    use ooxml_common::depth::DepthGuard;
    use std::io::Cursor;

    fn empty_zip() -> PptxZip {
        let mut bytes = Vec::new();
        {
            let writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            writer.finish().unwrap();
        }
        PptxZip::new(Cursor::new(bytes)).unwrap()
    }

    /// Issue #1627 review round 3: an authored `<a:font><a:latin
    /// typeface="+mj-lt"/>` is an ordinary token. With an empty major Latin
    /// face it falls through to the theme minor face (main's behaviour), not
    /// the hard default face of a fontRef whose collection has an empty Latin face.
    #[test]
    fn table_style_authored_latin_token_keeps_the_minor_fallback() {
        let theme: HashMap<String, String> =
            [("+mn-lt", "Corbel"), ("+mj-script-Jpan", "MajorJpan")]
                .into_iter()
                .map(|(k, v)| (k.to_owned(), v.to_owned()))
                .collect();
        let xml = r#"<a:tc xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:txBody><a:bodyPr/>
            <a:p><a:r><a:rPr lang="ja-JP"/><a:t>a</a:t></a:r></a:p></a:txBody></a:tc>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let run = |font: TableStyleFont| {
            let mut zip = empty_zip();
            let chain = table_cell_chain(Some(&font), &theme);
            let cell = parse_table_cell_with_chain(
                doc.root_element(),
                &theme,
                &HashMap::new(),
                "ppt/slides/slide1.xml",
                &crate::master::TableTextLevels::default(),
                &chain,
                &mut zip,
            );
            match cell.text_body.unwrap().paragraphs.remove(0).runs.remove(0) {
                TextRun::Text(t) => t,
                other => panic!("expected text, got {other:?}"),
            }
        };
        let authored = run(TableStyleFont::Faces {
            latin: Some("+mj-lt".to_owned()),
            ea: Some("+mj-ea".to_owned()),
            cs: None,
        });
        assert_eq!(authored.font_family.as_deref(), Some("Corbel"));
        assert_eq!(authored.font_family_ea.as_deref(), Some("MajorJpan"));
        // Parsing keeps the two tcTxStyle forms apart.
        let styles = parse_table_styles_xml(
            r#"<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{A}">
              <a:tblStyle styleId="{A}" styleName="authored"><a:wholeTbl><a:tcTxStyle><a:font><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface=""/></a:font></a:tcTxStyle></a:wholeTbl></a:tblStyle>
              <a:tblStyle styleId="{B}" styleName="ref"><a:wholeTbl><a:tcTxStyle><a:fontRef idx="major"/></a:tcTxStyle></a:wholeTbl></a:tblStyle>
            </a:tblStyleLst>"#,
            &theme,
        );
        assert_eq!(
            styles["{A}"].whole_tbl.text.font,
            Some(TableStyleFont::Faces {
                latin: Some("+mj-lt".to_owned()),
                ea: Some("+mj-ea".to_owned()),
                cs: Some(String::new()),
            })
        );
        assert_eq!(
            styles["{B}"].whole_tbl.text.font,
            Some(TableStyleFont::Collection("+mj"))
        );
        let font_ref = run(TableStyleFont::Collection("+mj"));
        assert_eq!(
            font_ref.font_family.as_deref(),
            Some(HARD_DEFAULT_LATIN_FACE)
        );
        assert_eq!(font_ref.font_family_ea.as_deref(), Some("MajorJpan"));
    }

    /// Issue #1627 review: a tcTxStyle fontRef names its theme collection for
    /// ea/cs even when that collection's Latin face is empty, so the Latin
    /// face falls back (the hard default face) while Japanese and Hebrew keep the MAJOR
    /// script fonts.
    #[test]
    fn table_style_font_ref_collection_survives_an_empty_latin_face() {
        let theme: HashMap<String, String> = [
            ("+mn-lt", "Corbel"),
            ("+mj-script-Jpan", "MajorJpan"),
            ("+mj-script-Hebr", "MajorHebr"),
            ("+mn-script-Jpan", "MinorJpan"),
            ("+mn-script-Hebr", "MinorHebr"),
        ]
        .into_iter()
        .map(|(k, v)| (k.to_owned(), v.to_owned()))
        .collect();
        let xml = r#"<a:tc xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:txBody><a:bodyPr/>
            <a:p><a:r><a:rPr lang="ja-JP"/><a:t>a</a:t></a:r></a:p>
            <a:p><a:r><a:rPr lang="he-IL"/><a:t>b</a:t></a:r></a:p></a:txBody></a:tc>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut zip = empty_zip();
        let chain = table_cell_chain(Some(&TableStyleFont::Collection("+mj")), &theme);
        let cell = parse_table_cell_with_chain(
            doc.root_element(),
            &theme,
            &HashMap::new(),
            "ppt/slides/slide1.xml",
            &crate::master::TableTextLevels::default(),
            &chain,
            &mut zip,
        );
        let runs: Vec<_> = cell
            .text_body
            .unwrap()
            .paragraphs
            .into_iter()
            .map(|p| match p.runs.into_iter().next() {
                Some(TextRun::Text(t)) => t,
                other => panic!("expected text, got {other:?}"),
            })
            .collect();
        // #1627 table-lang TE*: the empty major Latin face takes the hard default face.
        assert_eq!(
            runs[0].font_family.as_deref(),
            Some(HARD_DEFAULT_LATIN_FACE)
        );
        assert_eq!(runs[0].font_family_ea.as_deref(), Some("MajorJpan"));
        assert_eq!(runs[1].font_family_cs.as_deref(), Some("MajorHebr"));
    }

    /// pptx-021 slide 8: PowerPoint draws the text of a textInflate cell (W1)
    /// flat, and that of a cell with fontScale 50 % (W3) at its authored size.
    #[test]
    fn table_cell_ignores_text_warp_and_autofit() {
        for fit in [
            r#"<a:prstTxWarp prst="textInflate"><a:avLst/></a:prstTxWarp>"#,
            r#"<a:normAutofit fontScale="50000" lnSpcReduction="20000"/>"#,
            "<a:spAutoFit/>",
        ] {
            let xml = format!(
                r#"<a:tc xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:txBody>
                  <a:bodyPr>{fit}</a:bodyPr><a:p><a:r><a:t>Hg</a:t></a:r></a:p></a:txBody></a:tc>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let body = parse_table_cell(
                doc.root_element(),
                &HashMap::new(),
                &HashMap::new(),
                "ppt/slides/slide1.xml",
                &TableTextLevels::default(),
                &mut empty_zip(),
            )
            .text_body
            .unwrap();
            assert!(body.text_warp.is_none(), "{fit}");
            assert_eq!(body.auto_fit, "none", "{fit}");
            assert_eq!((body.font_scale, body.ln_spc_reduction), (None, None));
        }
    }

    #[test]
    fn table_cell_blip_retains_slide_relationships_and_tile_properties() {
        let xml = r#"<a:tc xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <a:tcPr><a:blipFill dpi="300"><a:blip r:embed="image"/>
            <a:srcRect l="25000"/><a:tile tx="12700" sx="50000" flip="x"/>
          </a:blipFill></a:tcPr></a:tc>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut zip = empty_zip();
        let cell = parse_table_cell(
            doc.root_element(),
            &HashMap::new(),
            &HashMap::from([("image".to_owned(), "../media/cell.png".to_owned())]),
            "ppt/slides/slide1.xml",
            &TableTextLevels::default(),
            &mut zip,
        );
        let fill = serde_json::to_value(cell.fill.unwrap()).unwrap();
        assert_eq!(fill["fillType"], "image");
        assert_eq!(fill["imagePath"], "ppt/media/cell.png");
        // Office sizes the tile by the picture's own resolution.
        assert!(fill.get("dpi").is_none());
        assert_eq!(fill["srcRect"]["l"], 0.25);
        assert_eq!(fill["tile"]["tx"], 12700);
        assert_eq!(fill["tile"]["sx"], 0.5);
        assert_eq!(fill["tile"]["flip"], "x");
    }

    #[test]
    fn table_cell_preserves_horizontal_overflow() {
        // CT_TableCellProperties defaults to clip. Absence is kept optional in
        // the model; only the explicit schema token can enable overflow.
        for (attribute, expected) in [
            ("", None),
            (r#"horzOverflow="clip""#, Some("clip")),
            (r#"horzOverflow="overflow""#, Some("overflow")),
            (r#"horzOverflow="invalid""#, None),
            (r#"horzOverflow=" overflow ""#, Some("overflow")),
            (r#"horzOverflow="&#x9;clip&#xA;&#xD;""#, Some("clip")),
            (
                r#"horzOverflow="&#x9;&#xA;&#xD;overflow&#x20;""#,
                Some("overflow"),
            ),
            (r#"horzOverflow="&#xA0;overflow&#xA0;""#, None),
            (r#"horzOverflow="over&#x9;flow""#, None),
        ] {
            let xml = format!(
                r#"<a:tc xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:tcPr {attribute}/></a:tc>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let mut zip = empty_zip();
            let cell = parse_table_cell(
                doc.root_element(),
                &HashMap::new(),
                &HashMap::new(),
                "ppt/slides/slide1.xml",
                &crate::master::TableTextLevels::default(),
                &mut zip,
            );
            assert_eq!(cell.horz_overflow.as_deref(), expected, "{attribute}");
        }
    }

    #[test]
    fn table_cell_vertical_tokens_preserve_raw_direction() {
        for (raw, expected) in [
            ("horz", "horz"),
            ("&#x20;&#x9;horz&#xA;&#xD;", " \thorz\n\r"),
            ("&#xA0;horz&#xA0;", "\u{a0}horz\u{a0}"),
            ("ho&#x9;rz", "ho\trz"),
            (" vert270 ", " vert270 "),
            (" vert ", " vert "),
            (" wordArtVert ", " wordArtVert "),
        ] {
            // Keep the direction unchanged for orientation dispatch; only the
            // renderer's horizontal clip admission tolerates XML token padding.
            // bodyPr serves table and shape text; tcPr overrides it for cells.
            for on_cell in [false, true] {
                let (body_attr, cell_attr) = if on_cell {
                    (r#"vert="vert""#.to_owned(), format!(r#"vert="{raw}""#))
                } else {
                    (format!(r#"vert="{raw}""#), String::new())
                };
                let xml = format!(
                    r#"<a:tc xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <a:txBody><a:bodyPr {body_attr}/><a:p/></a:txBody>
                      <a:tcPr {cell_attr}/>
                    </a:tc>"#
                );
                let doc = roxmltree::Document::parse(&xml).unwrap();
                let mut zip = empty_zip();
                let cell = parse_table_cell(
                    doc.root_element(),
                    &HashMap::new(),
                    &HashMap::new(),
                    "ppt/slides/slide1.xml",
                    &crate::master::TableTextLevels::default(),
                    &mut zip,
                );
                assert_eq!(
                    cell.text_body.unwrap().vert,
                    expected,
                    "{raw}, tcPr={on_cell}"
                );
                if !on_cell {
                    let body_pr = doc
                        .descendants()
                        .find(|n| {
                            n.has_tag_name((
                                "http://schemas.openxmlformats.org/drawingml/2006/main",
                                "bodyPr",
                            ))
                        })
                        .unwrap();
                    assert_eq!(
                        crate::text::InheritedBodyPr::from_body_pr(body_pr)
                            .vert
                            .as_deref(),
                        Some(expected)
                    );
                }
            }
        }
    }

    #[test]
    fn table_cell_projects_tcpr_vertical_text_and_margins_into_the_text_body() {
        let doc = roxmltree::Document::parse(
            r#"<a:tc xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:txBody><a:bodyPr lIns="9999" tIns="9999" rIns="9999" bIns="9999"/><a:lstStyle/><a:p><a:r><a:t>Vertical label</a:t></a:r></a:p></a:txBody>
              <a:tcPr vert="vert270" anchor="ctr" marL="100" marT="200" marR="300" marB="400"/>
            </a:tc>"#,
        )
        .unwrap();
        let mut zip = empty_zip();
        let cell = parse_table_cell(
            doc.root_element(),
            &HashMap::new(),
            &HashMap::new(),
            "ppt/slides/slide1.xml",
            &crate::master::TableTextLevels::default(),
            &mut zip,
        );
        let body = cell.text_body.expect("table cell text body");
        assert_eq!(body.vert, "vert270");
        assert_eq!(body.vertical_anchor, "ctr");
        assert_eq!(
            (body.l_ins, body.t_ins, body.r_ins, body.b_ins),
            (100, 200, 300, 400)
        );
    }

    #[test]
    fn table_element_exposes_graphic_frame_id() {
        let doc = roxmltree::Document::parse(
            r#"<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvGraphicFramePr><p:cNvPr id="42" name="Table 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
              <p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm>
              <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                <a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="100"/></a:tblGrid>
                  <a:tr h="100"><a:tc><a:txBody/></a:tc></a:tr>
                </a:tbl>
              </a:graphicData></a:graphic>
            </p:graphicFrame>"#,
        )
        .unwrap();
        let mut zip = empty_zip();
        let mut out = Vec::new();
        parse_sp_tree_node(
            doc.root_element(),
            &LayoutPlaceholders::default(),
            "ppt/slides/slide1.xml",
            &HashMap::new(),
            &HashMap::new(),
            &mut zip,
            &PptxTheme::default(),
            &mut out,
            false,
            None,
            DepthGuard::root(),
        );

        let SlideElement::Table(table) = out.pop().expect("table output") else {
            panic!("expected TableElement")
        };
        assert_eq!(table.id.as_deref(), Some("42"));
    }
}
