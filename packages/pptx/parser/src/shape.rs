//! Shape tree of a slide: turns a `<p:spTree>` and its children into
//! `SlideElement`s. Shapes, connectors, groups, graphic frames and SmartArt
//! are assembled here; pictures, media, tables and OLE previews have their own
//! modules.

use crate::chart::{parse_chartex_with_images, parse_legacy_chart_with_style_parts_and_images};
use crate::fill::{
    parse_color_node, parse_effect_lst, parse_fill, parse_scene3d, parse_sp3d,
    parse_style_matrix_effects, parse_style_matrix_fill_from_source, parse_xfrm, EffectLst,
};
use crate::line_style::{merge_local_stroke, parse_style_stroke};
use crate::master::{DefaultTextLevels, InheritedShapeGeometry, LayoutPlaceholders};
use crate::non_visual::read_cnv_pr;
use crate::ole_preview::vml_ole_preview_picture;
use crate::picture::{
    blip_fill_repeats, parse_ole_preview_picture, parse_pic_node, parse_picture,
    parse_picture_blip_effects, parse_repeated_blip_fill, picture_geometry, resolve_blip_source,
    resolve_picture_shape_properties, BlipSource, PictureShapeProperties,
};
use crate::table::parse_table;
use crate::text::{
    complete_level_faces, complete_level_sizes, empty_level_bullets, parse_text_body,
    resolve_latin_face, LevelBullets, LevelFaces, LevelFontSizes, LevelIndents, LevelRunProperties,
    HARD_DEFAULT_LATIN_FACE,
};
use crate::theme::{PptxSchemeResolver, PptxThemeSource};
use crate::types::*;
use crate::{attr, attr_f64, attr_i64, attr_r, child, read_zip_str, resolve_path, PptxZip};
use ooxml_common::blip::{parse_blip_duotone, parse_stretched_margin, parse_stretched_src_rect};
use ooxml_common::depth::DepthGuard;
use ooxml_common::drawing::{drawing_node_hidden, own_cnv_pr};
use ooxml_common::ns::{is_diagram_uri, is_pml_ole_uri};
use ooxml_common::preset_geometry::adjust_guides;
use ooxml_common::retained_package::FormatPackage;
use ooxml_common::units::EMU_PER_PX_96DPI;
use ooxml_common::xml_node::attr_flag;
use std::collections::HashMap;

/// ECMA-376 Part 3 §9.3 "given application configuration" for the pptx parser:
/// the extension namespaces whose `<mc:Choice>` content the parser actually
/// renders. chartEx (any dated version — the chart path renders them via the
/// existing `uri.contains("chartex")` gate) and the Microsoft 2010 drawing
/// extensions (a14) that wrap ordinary `<p:sp>`/`<p:pic>`. Deliberately EXCLUDES
/// PowerPoint-2010 (`p14`, ink `<p:contentPart>`) and VML (`v`), which we cannot
/// render, so a Choice requiring them yields the Fallback preview.
pub(crate) fn pptx_understands_ns(ns: &str) -> bool {
    ns.contains("chartex") || ns == "http://schemas.microsoft.com/office/drawing/2010/main"
}

#[cfg(test)]
mod chartex_sidecar_package_tests {
    use std::io::{Cursor, Write};

    #[test]
    fn pptx_package_loads_chartex_style_and_color_sidecars() {
        let content_types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#;
        let root_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdOffice" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#;
        let presentation_xml = r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rIdSlide"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#;
        let presentation_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdSlide" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/><Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>"#;
        let slide_xml = r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><p:cSld><p:spTree><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Chart 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="3000000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chart r:id="rIdChart"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>"#;
        let slide_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.microsoft.com/office/2014/relationships/chartEx" Target="../charts/chartEx1.xml"/></Relationships>"#;
        let chart_xml = r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:lvl ptCount="1"><cx:pt idx="0">1</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="boxWhisker"/></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>"#;
        let rels_xml = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdExternalStyle" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="https://example.invalid/style.xml" TargetMode="External"/><Relationship Id="rIdStyle" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style1.xml"/><Relationship Id="rIdColors" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors1.xml"/><Relationship Id="override" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride" Target="../theme/chartOverride.xml"/></Relationships>"#;
        let style_xml = r#"<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cs:dataPoint><cs:fillRef idx="1"><cs:styleClr val="auto"/></cs:fillRef><cs:spPr><a:pattFill prst="diagCross"><a:fgClr><a:schemeClr val="phClr"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill></cs:spPr></cs:dataPoint><cs:dataPointMarker><cs:fillRef idx="1"><cs:styleClr val="auto"/></cs:fillRef></cs:dataPointMarker><cs:dataLabelCallout><cs:defRPr><a:noFill/></cs:defRPr><cs:bodyPr/></cs:dataLabelCallout><cs:trendlineLabel><cs:defRPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></cs:defRPr></cs:trendlineLabel></cs:chartStyle>"#;
        let colors_xml = r#"<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle"><a:schemeClr val="accent1"/></cs:colorStyle>"#;
        let theme_xml = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" name="Theme"><a:themeElements><a:fmtScheme name="Theme"><a:fillStyleLst><a:blipFill><a:blip r:embed="rIdThemeMarker"/><a:stretch/></a:blipFill></a:fillStyleLst><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>"#;

        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            let options = zip::write::SimpleFileOptions::default();
            for (path, xml) in [
                ("[Content_Types].xml", content_types),
                ("_rels/.rels", root_rels),
                ("ppt/presentation.xml", presentation_xml),
                ("ppt/_rels/presentation.xml.rels", presentation_rels),
                ("ppt/slides/slide1.xml", slide_xml),
                ("ppt/slides/_rels/slide1.xml.rels", slide_rels),
                ("ppt/charts/chartEx1.xml", chart_xml),
                ("ppt/charts/_rels/chartEx1.xml.rels", rels_xml),
                ("ppt/charts/style1.xml", style_xml),
                (
                    "ppt/charts/_rels/style1.xml.rels",
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdMarker" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/style-marker.png"/></Relationships>"#,
                ),
                ("ppt/charts/colors1.xml", colors_xml),
                ("ppt/theme/theme1.xml", theme_xml),
                (
                    "ppt/theme/chartOverride.xml",
                    r#"<a:themeOverride xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:clrScheme name="Chart"><a:accent1><a:srgbClr val="336699"/></a:accent1></a:clrScheme></a:themeOverride>"#,
                ),
                (
                    "ppt/theme/_rels/theme1.xml.rels",
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdThemeMarker" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/theme-marker.png"/></Relationships>"#,
                ),
                ("ppt/media/theme-marker.png", "png"),
                ("ppt/media/style-marker.png", "png"),
            ] {
                writer.start_file(path, options).unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
        }

        let json = crate::parse_pptx_native(&bytes).expect("full PPTX package parses");
        let presentation: serde_json::Value =
            serde_json::from_str(&json).expect("presentation JSON");
        let element = &presentation["slides"][0]["elements"][0];
        assert_eq!(element["id"], serde_json::Value::String("2".to_string()));
        let chart = &element["chart"];
        assert_eq!(
            chart["chartexColorPalette"][0],
            serde_json::Value::String("336699".to_string()),
        );
        assert_eq!(
            chart["chartStyleRoles"]["dataLabelCallout"]["fontHidden"],
            serde_json::Value::Bool(true),
        );
        assert_eq!(
            chart["chartStyleRoles"]["dataLabelCallout"]["textBodyAuthored"],
            serde_json::Value::Bool(true),
        );
        assert_eq!(
            chart["chartStyleRoles"]["trendlineLabel"]["fontColor"],
            serde_json::Value::String("112233".to_string()),
        );
        assert_eq!(
            chart["chartexDataPointStyle"]["fillPaints"][0],
            serde_json::json!({
                "fillType": "pattern",
                "fg": "336699",
                "bg": "FFFFFF",
                "preset": "diagCross",
            }),
        );
        assert_eq!(
            chart["chartStyleRoles"]["dataPointMarker"]["fillPaints"][0],
            serde_json::json!({
                "fillType": "image",
                "imagePath": "ppt/media/theme-marker.png",
                "mimeType": "image/png",
                "stretch": true,
            }),
        );
    }

    #[test]
    fn pptx_package_of_office_2007_reads_omitted_elements_its_own_way() {
        let content_types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#;
        let root_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdOffice" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#;
        let presentation_xml = r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rIdSlide"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#;
        let presentation_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdSlide" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#;
        let slide_xml = r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><p:cSld><p:spTree><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Chart 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="3000000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>"#;
        let slide_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#;
        let chart_xml = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>"#;
        let app_xml = r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office PowerPoint</Application><AppVersion>12.0000</AppVersion></Properties>"#;
        let read = |office_2007: bool| {
            let mut bytes = Vec::new();
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            let mut parts = vec![
                ("[Content_Types].xml", content_types),
                ("_rels/.rels", root_rels),
                ("ppt/presentation.xml", presentation_xml),
                ("ppt/_rels/presentation.xml.rels", presentation_rels),
                ("ppt/slides/slide1.xml", slide_xml),
                ("ppt/slides/_rels/slide1.xml.rels", slide_rels),
                ("ppt/charts/chart1.xml", chart_xml),
            ];
            if office_2007 {
                parts.push(("docProps/app.xml", app_xml));
            }
            for (path, xml) in parts {
                writer
                    .start_file(path, zip::write::SimpleFileOptions::default())
                    .unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
            let json = crate::parse_pptx_native(&bytes).expect("full PPTX package parses");
            let presentation: serde_json::Value =
                serde_json::from_str(&json).expect("presentation JSON");
            let chart = &presentation["slides"][0]["elements"][0]["chart"];
            assert!(chart.is_object());
            (
                chart["date1904"] == true,
                chart["showDataLabelsOverMax"].as_bool(),
                chart["series"][0]["smooth"].as_bool(),
            )
        };
        assert_eq!(read(false), (true, None, Some(true)));
        assert_eq!(read(true), (false, Some(false), Some(false)));
    }

    #[test]
    fn pptx_package_loads_classic_chart_style_roles() {
        let content_types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#;
        let root_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdOffice" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#;
        let presentation_xml = r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rIdSlide"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#;
        let presentation_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdSlide" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#;
        let slide_xml = r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><p:cSld><p:spTree><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Chart 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="3000000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>"#;
        let slide_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#;
        let chart_xml = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser><c:dropLines/></c:lineChart></c:plotArea></c:chart></c:chartSpace>"#;
        let rels_xml = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyle" Type="http://schemas.microsoft.com/office/2012/relationships/chartStyle" Target="style1.xml"/><Relationship Id="rIdColors" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors1.xml"/></Relationships>"#;
        let style_xml = r#"<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cs:dropLine><cs:spPr><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></cs:spPr></cs:dropLine></cs:chartStyle>"#;
        let colors_xml = r#"<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle"><a:srgbClr val="336699"/></cs:colorStyle>"#;

        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            let options = zip::write::SimpleFileOptions::default();
            for (path, xml) in [
                ("[Content_Types].xml", content_types),
                ("_rels/.rels", root_rels),
                ("ppt/presentation.xml", presentation_xml),
                ("ppt/_rels/presentation.xml.rels", presentation_rels),
                ("ppt/slides/slide1.xml", slide_xml),
                ("ppt/slides/_rels/slide1.xml.rels", slide_rels),
                ("ppt/charts/chart1.xml", chart_xml),
                ("ppt/charts/_rels/chart1.xml.rels", rels_xml),
                ("ppt/charts/style1.xml", style_xml),
                ("ppt/charts/colors1.xml", colors_xml),
            ] {
                writer.start_file(path, options).unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
        }

        let json = crate::parse_pptx_native(&bytes).expect("full PPTX package parses");
        let presentation: serde_json::Value =
            serde_json::from_str(&json).expect("presentation JSON");
        let chart = &presentation["slides"][0]["elements"][0]["chart"];
        assert_eq!(
            chart["chartStyleRoles"]["dropLine"]["lineColors"][0],
            serde_json::Value::String("336699".to_string()),
        );
    }

    #[test]
    fn pptx_package_resolves_picture_marker_relationships() {
        let content_types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#;
        let root_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdOffice" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#;
        let presentation_xml = r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rIdSlide"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#;
        let presentation_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdSlide" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#;
        let slide_xml = r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><p:cSld><p:spTree><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Chart 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="3000000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>"#;
        let slide_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#;
        let chart_xml = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:order val="0"/><c:marker><c:symbol val="picture"/><c:spPr><a:blipFill><a:blip r:embed="rIdMarker"/><a:stretch/></a:blipFill></c:spPr></c:marker><c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>"#;
        let chart_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdMarker" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/marker.png"/></Relationships>"#;

        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            let options = zip::write::SimpleFileOptions::default();
            for (path, content) in [
                ("[Content_Types].xml", content_types.as_bytes()),
                ("_rels/.rels", root_rels.as_bytes()),
                ("ppt/presentation.xml", presentation_xml.as_bytes()),
                (
                    "ppt/_rels/presentation.xml.rels",
                    presentation_rels.as_bytes(),
                ),
                ("ppt/slides/slide1.xml", slide_xml.as_bytes()),
                ("ppt/slides/_rels/slide1.xml.rels", slide_rels.as_bytes()),
                ("ppt/charts/chart1.xml", chart_xml.as_bytes()),
                ("ppt/charts/_rels/chart1.xml.rels", chart_rels.as_bytes()),
                ("ppt/media/marker.png", b"png".as_slice()),
            ] {
                writer.start_file(path, options).unwrap();
                writer.write_all(content).unwrap();
            }
            writer.finish().unwrap();
        }

        let json = crate::parse_pptx_native(&bytes).expect("full PPTX package parses");
        let presentation: serde_json::Value = serde_json::from_str(&json).unwrap();
        assert_eq!(
            presentation["slides"][0]["elements"][0]["chart"]["series"][0]["markerFillPaint"],
            serde_json::json!({
                "fillType": "image",
                "imagePath": "ppt/media/marker.png",
                "mimeType": "image/png",
                "stretch": true,
            }),
        );
    }
}

/// OOXML spec default positions for common placeholder types.
/// Values are in EMU, assuming a 9144000×6858000 slide (10"×7.5").
pub(crate) fn default_placeholder_transform(ph_type: &str) -> Transform {
    match ph_type {
        "title" | "ctrTitle" => Transform {
            x: 457200,
            y: 274638,
            cx: 8229600,
            cy: 1143000,
            rot: 0.0,
            flip_h: false,
            flip_v: false,
        },
        "subTitle" => Transform {
            x: 457200,
            y: 1600200,
            cx: 8229600,
            cy: 899160,
            rot: 0.0,
            flip_h: false,
            flip_v: false,
        },
        "dt" => Transform {
            x: 0,
            y: 6261600,
            cx: 2286000,
            cy: 596900,
            rot: 0.0,
            flip_h: false,
            flip_v: false,
        },
        "ftr" => Transform {
            x: 2972400,
            y: 6261600,
            cx: 3086100,
            cy: 596900,
            rot: 0.0,
            flip_h: false,
            flip_v: false,
        },
        "sldNum" => Transform {
            x: 6629400,
            y: 6261600,
            cx: 2057400,
            cy: 596900,
            rot: 0.0,
            flip_h: false,
            flip_v: false,
        },
        // "body" and everything else: full-width content area below title
        _ => Transform {
            x: 457200,
            y: 1600200,
            cx: 8229600,
            cy: 4525963,
            rot: 0.0,
            flip_h: false,
            flip_v: false,
        },
    }
}

/// Returns true if the node contains a `p:ph` descendant.
pub(crate) fn is_placeholder(node: roxmltree::Node<'_, '_>) -> bool {
    node.descendants()
        .any(|n| n.is_element() && n.tag_name().name() == "ph")
}

pub(crate) fn parse_shape(
    sp_node: roxmltree::Node<'_, '_>,
    lph: &LayoutPlaceholders,
    theme_source: &(impl PptxThemeSource + ?Sized),
    rels: &HashMap<String, String>,
    source_part: &str,
    group_fill: Option<&Fill>,
    zip: &mut PptxZip,
) -> Option<ShapeElement> {
    let theme = theme_source.colors();
    // --- Placeholder info (for layout fallback) ---
    let ph_node = sp_node
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "ph");
    let explicit_ph_type = ph_node.as_ref().and_then(|n| attr(n, "type"));
    let ph_idx: Option<u32> = ph_node
        .as_ref()
        .and_then(|n| attr(n, "idx"))
        .and_then(|v| v.parse().ok())
        // PowerPoint uses the unsigned maximum as an unbound-placeholder
        // sentinel. It is not a real layout slot; treating it as an authored
        // idx suppresses the normal type/bodyStyle fallback.
        .filter(|idx| *idx != u32::MAX);
    let ph_type = explicit_ph_type
        .clone()
        .or_else(|| ph_idx.and_then(|idx| lph.by_idx_placeholder_type.get(&idx).cloned()))
        // CT_Placeholder @type defaults to "obj" (ECMA-376 pml.xsd), after
        // inheritance from the matching layout slot has been considered.
        .unwrap_or_else(|| "obj".into());
    // Surface the explicit ph @type / @idx (when present) on the ShapeElement
    // JSON. We keep `ph_type` defaulted to the schema's "obj" for lookup
    // path, but only emit the `placeholder_type` field when a real `<p:ph>`
    // node was found.
    let placeholder_type_out: Option<String> = ph_node.as_ref().map(|_| ph_type.clone());
    let cnv = read_cnv_pr(sp_node, rels);

    // --- Transform: slide xfrm OR layout fallback ---
    let sp_pr = child(sp_node, "spPr");
    let slide_xfrm = sp_pr.and_then(|p| child(p, "xfrm"));

    let t: Transform = if let Some(xfrm) = slide_xfrm {
        parse_xfrm(xfrm)
    } else if ph_node.is_some() {
        match lph.lookup(&ph_type, ph_idx) {
            Some(lt) => lt.clone(),
            None => default_placeholder_transform(&ph_type),
        }
    } else {
        return None; // non-placeholder with no xfrm — skip
    };

    // cx=0 AND cy=0 → skip (zero-area invisible shape). With one of them 0 the
    // shape keeps its stated extent, as in PowerPoint: a rectangle is a rule
    // and its text is anchored to it (`renderTextBody`).
    if t.cx == 0 && t.cy == 0 {
        return None;
    }
    // Presentation slides inherit layout information unless they provide a
    // local override (ECMA-376 Part 1, Annex L.3.2.3). Geometry is part of the
    // shape properties: a placeholder with only a local xfrm can still inherit
    // an ellipse/custom geometry from the matching layout placeholder.
    let local_geometry = sp_pr.and_then(|properties| {
        InheritedShapeGeometry::from_sp_pr(properties, t.cx as f64, t.cy as f64)
    });
    let own_geometry = local_geometry.is_some();
    let shape_geometry = local_geometry
        .or_else(|| {
            if ph_node.is_some() {
                lph.lookup_geometry(&ph_type, ph_idx)
            } else {
                None
            }
        })
        .unwrap_or_else(|| InheritedShapeGeometry {
            geometry: "rect".to_owned(),
            cust_geom: None,
            cust_geom_paint: None,
            cust_geom_text_rect: None,
            adjustments: [None; 8],
        });
    let geometry = shape_geometry.geometry;
    let cust_geom = shape_geometry.cust_geom;
    let cust_geom_paint = shape_geometry.cust_geom_paint;
    // §20.1.9.22: the text rectangle is in the coordinate space of the shape
    // as drawn, so resolve it against this shape's effective extent (an
    // inherited layout geometry keeps its guides, not the layout's extent).
    let cust_geom_text_rect = shape_geometry
        .cust_geom_text_rect
        .as_ref()
        .and_then(|rect| rect.resolve(t.cx as f64, t.cy as f64));
    let [adj, adj2, adj3, adj4, adj5, adj6, adj7, adj8] = shape_geometry.adjustments;

    // --- Shape style (p:style) provides fill/stroke/text-color fallbacks ---
    let style_node = child(sp_node, "style");

    // fillRef idx=0 → explicit no-fill; idx>0 → resolve the referenced
    // theme fill style, substituting this ref's colour for phClr. Retain the
    // former solid-colour fallback for incomplete/malformed themes.
    let style_fill: Option<Fill> = style_node.and_then(|s| child(s, "fillRef")).and_then(|fr| {
        let idx: u32 = attr(&fr, "idx").and_then(|v| v.parse().ok()).unwrap_or(1);
        if idx == 0 {
            Some(Fill::None)
        } else {
            parse_style_matrix_fill_from_source(fr, theme_source)
                .or_else(|| parse_color_node(fr, theme).map(|c| Fill::Solid { color: c }))
        }
    });

    // lnRef idx=0 → no line; idx>0 → resolve the complete theme fmtScheme >
    // lnStyleLst recipe, substituting the ref color only for `phClr`.
    let style_stroke = parse_style_stroke(style_node, theme_source);

    // fontRef → default text color for this shape.
    // Fall back to layout/master placeholder inherited color (lstStyle > lvl1pPr > defRPr
    // > solidFill) when the shape is a placeholder and has no explicit p:style > fontRef.
    let default_text_color: Option<String> = style_node
        .and_then(|s| child(s, "fontRef"))
        .and_then(|fr| parse_color_node(fr, theme))
        .or_else(|| {
            if ph_node.is_some() && !lph.is_list_style_cut(&ph_type, ph_idx) {
                lph.lookup_color(&ph_type, ph_idx)
            } else {
                None
            }
        });

    // spPr fill resolution order (ECMA-376 §19.3.1.36 / §20.1.4.2):
    //   1. spPr `<a:grpFill>` → inherit from parent group
    //   2. spPr explicit fill (`<a:solidFill>`, `<a:noFill>`, gradient, pattern, blip)
    //   3. the slide shape's `<p:style><a:fillRef>`
    //   4. layout/master placeholder fill only when this shape did not author
    //      a style component
    // Some(Fill::None) (noFill in spPr) is treated as an explicit choice and
    // must NOT be overridden by step 3 or 4.
    let sp_pr_has_grp_fill = sp_pr.and_then(|p| child(p, "grpFill")).is_some();
    let fill = if sp_pr_has_grp_fill {
        group_fill.cloned()
    } else {
        // A resolvable stretched p:sp blipFill is emitted as PictureElement by
        // the tree walker before parse_shape. A repeated one is an ordinary
        // shape fill. Otherwise an authored blipFill here means that its image
        // relationship is unavailable. The direct fill component is still
        // authoritative: leave the interior unpainted instead of replacing
        // the missing image with fillRef or placeholder paint (which commonly
        // produces a black rectangle).
        let own = if let Some(blip_fill) = sp_pr.and_then(|p| child(p, "blipFill")) {
            Some(
                parse_repeated_blip_fill(blip_fill, theme, source_part, rels, zip)
                    .unwrap_or(Fill::None),
            )
        } else {
            sp_pr.and_then(|p| parse_fill(p, theme))
        };
        let inherited = if own.is_none() && style_fill.is_none() && ph_node.is_some() {
            lph.lookup_fill(&ph_type, ph_idx)
        } else {
            None
        };
        own.or(style_fill).or(inherited)
    };

    // A local line is a field-wise override over layout/style inheritance;
    // explicit noFill still suppresses the inherited line entirely.
    let has_style_line_ref = style_node.and_then(|style| child(style, "lnRef")).is_some();
    let inherited_stroke = if has_style_line_ref {
        // Presence is authoritative even when idx=0 or the selected theme
        // recipe is noFill. Do not resurrect a layout/master outline.
        style_stroke
    } else if ph_node.is_some() {
        lph.lookup_stroke(&ph_type, ph_idx)
    } else {
        None
    };
    let stroke = merge_local_stroke(sp_pr.and_then(|p| child(p, "ln")), inherited_stroke, theme)
        .filter(|_| own_geometry || ph_node.is_none() || !lph.lacks_geometry(&ph_type, ph_idx));

    // A layout slot without a txBody cuts off master inheritance for the
    // properties gated by this flag. See `LayoutPlaceholders::is_list_style_cut`.
    let placeholder_inherits = ph_node.is_some() && !lph.is_list_style_cut(&ph_type, ph_idx);

    // A placeholder inherits from its layout slot and the master, ordinary text
    // from the presentation defaultTextStyle level (§19.2.1.8).
    let inherited_level_paragraphs = if placeholder_inherits {
        lph.lookup_level_paragraphs(&ph_type, ph_idx)
    } else if ph_node.is_none() {
        lph.default_text.paragraphs.clone()
    } else {
        Default::default()
    };
    // Shape-level bodyPr values are not list-style properties; a placeholder
    // keeps them even when its layout slot has no txBody.
    let (inherited_anchor, inherited_body_pr) = if ph_node.is_some() {
        (
            lph.lookup_anchor(&ph_type, ph_idx),
            lph.lookup_body_pr(&ph_type, ph_idx),
        )
    } else {
        (None, None)
    };
    // Latin face and size per list level, each ending at the hard default
    // (HARD_DEFAULT_LATIN_FACE, 18 pt) so no level falls back to the level-1 value or to a
    // renderer-side theme font (issue #1620):
    //   placeholder: layout slot → master placeholder → class style
    //                (titleStyle / bodyStyle / defaultTextStyle);
    //   ordinary shape: p:style fontRef (face only) → defaultTextStyle.
    // The shape's own lstStyle, the paragraph defRPr and the run are applied
    // over these in parse_text_body.
    // DrawingML §20.1.4.2.10: a shape style's fontRef names the theme
    // major/minor collection (idx none names none).
    let style_font_set = style_node
        .and_then(|s| child(s, "fontRef"))
        .and_then(|fr| attr(&fr, "idx"))
        .and_then(|idx| match idx.as_str() {
            "major" => Some("+mj"),
            "minor" => Some("+mn"),
            _ => None,
        });
    let (chain_faces, chain_sizes): (LevelFaces, LevelFontSizes) = if ph_node.is_some() {
        if placeholder_inherits {
            (
                lph.lookup_level_faces(&ph_type, ph_idx),
                lph.lookup_level_font_sizes(&ph_type, ph_idx),
            )
        } else {
            (LevelFaces::default(), [None; 9])
        }
    } else {
        // DrawingML §20.1.4.2.10: a shape style's fontRef names the theme
        // major/minor collection (idx none names none). Observed (#1620): a
        // text box's defaultTextStyle face yields to fontRef minor/major, and
        // fontRef none leaves the defaultTextStyle face; sizes still come from
        // defaultTextStyle. A fontRef naming a collection whose Latin face is
        // empty draws in the application default face, not the
        // defaultTextStyle face (#1627 table-lang controls XE*):
        // HARD_DEFAULT_LATIN_FACE.
        let style_face = style_font_set.map(|set| {
            resolve_latin_face(&format!("{set}-lt"), theme)
                .unwrap_or_else(|| HARD_DEFAULT_LATIN_FACE.to_owned())
        });
        let faces = match style_face {
            Some(face) => std::array::from_fn(|_| Some(face.clone())),
            None => lph.default_text.faces.clone(),
        };
        (faces, lph.default_text.sizes)
    };
    let inherited_level_faces = complete_level_faces(&chain_faces);
    let inherited_level_font_sizes = complete_level_sizes(&chain_sizes);
    let inherited_font_size = inherited_level_font_sizes[0];
    // Per-level paragraph indents (marL/marR/indent) a paragraph inherits when it
    // omits them (ECMA-376 §21.1.2.4.13): the layout/master placeholder cascade.
    let inherited_level_indents: LevelIndents = if placeholder_inherits {
        lph.lookup_level_indents(&ph_type, ph_idx)
    } else {
        Default::default()
    };

    // Per-level bullets a paragraph inherits when it declares no explicit one
    // (ECMA-376 §19.7.10): the layout/master placeholder cascade for this slot.
    let inherited_level_bullets: LevelBullets = if placeholder_inherits {
        lph.lookup_level_bullets(&ph_type, ph_idx)
    } else if ph_node.is_none() {
        lph.default_text.bullets.clone()
    } else {
        empty_level_bullets()
    };
    let inherited_level_colors = if placeholder_inherits
        && style_node
            .and_then(|style| child(style, "fontRef"))
            .is_none()
    {
        lph.lookup_level_colors(&ph_type, ph_idx)
    } else if ph_node.is_none() && default_text_color.is_none() {
        // Ordinary text takes its defaultTextStyle level colour (resolved
        // against the slide's effective colour map) below its own lstStyle
        // and paragraph defRPr. A p:style fontRef colour replaces it at every
        // level; a fontRef without a colour leaves it (issue #1989 controls).
        lph.default_text.colors.clone()
    } else {
        std::array::from_fn(|_| None)
    };
    let chain_run_properties: LevelRunProperties = if placeholder_inherits {
        let levels = lph.lookup_level_run_properties(&ph_type, ph_idx);
        if style_node
            .and_then(|style| child(style, "fontRef"))
            .is_some()
        {
            levels.map(|props| props.without_fill())
        } else {
            levels
        }
    } else if ph_node.is_none() {
        // Ordinary text inherits every character property of its
        // defaultTextStyle level; a fontRef major/minor replaces the ea/cs
        // faces with its collection's tokens at every level, below the shape's
        // own lstStyle (issue #1627: N10, N13, N20, I26, P31-P36).
        let levels = LevelRunProperties::clone(&lph.default_text.run_properties);
        match style_font_set {
            Some(set) => levels
                .map(|props| props.with_script_faces(format!("{set}-ea"), format!("{set}-cs"))),
            None => levels,
        }
    } else {
        std::array::from_fn(|_| Default::default())
    };
    // The resolved chain is authoritative for the Latin face and size of every
    // level; the other character properties keep their own cascade.
    let inherited_level_run_properties: LevelRunProperties = {
        let mut level = 0;
        chain_run_properties.map(|props| {
            let resolved = props.with_chain_face_and_size(
                inherited_level_faces[level].clone(),
                inherited_level_font_sizes[level],
            );
            level += 1;
            resolved
        })
    };
    let text_body = child(sp_node, "txBody").map(|n| {
        parse_text_body(
            n,
            theme,
            rels,
            source_part,
            inherited_font_size,
            inherited_level_font_sizes,
            inherited_level_colors,
            inherited_level_run_properties,
            inherited_level_indents,
            // Tabs follow the bound slot even when its missing txBody cuts
            // off other list-style properties. Ordinary shapes take the
            // presentation defaultTextStyle (PowerPoint PDF controls, #2376).
            if ph_node.is_some() {
                lph.lookup_level_tabs(&ph_type, ph_idx)
            } else {
                Some(&lph.default_text.tabs)
            },
            &inherited_level_bullets,
            inherited_anchor,
            inherited_body_pr,
            &inherited_level_paragraphs,
            // A placeholder paragraph that no list style indents starts at the
            // inset (#1630: title levels 2-5); ordinary text takes its
            // defaultTextStyle level.
            &if ph_node.is_some() {
                LevelIndents::default()
            } else {
                lph.default_text.indents
            },
            zip,
        )
    });

    // Effects from spPr > effectLst (outerShdw / innerShdw / glow / softEdge /
    // reflection are independent siblings — ECMA-376 §20.1.8.16). Pull each.
    let style_effects = style_node
        .and_then(|style| child(style, "effectRef"))
        .map(|effect_ref| parse_style_matrix_effects(effect_ref, theme))
        .unwrap_or_default();
    let style_scene3d = style_effects.scene3d;
    let style_sp3d = style_effects.sp3d;
    let local_effect_node =
        sp_pr.and_then(|p| child(p, "effectLst").or_else(|| child(p, "effectDag")));
    let EffectLst {
        shadow,
        inner_shadow,
        glow,
        soft_edge,
        reflection,
        ..
    } = if local_effect_node.is_some() {
        // MS-OI29500 §20.1.2.2.37(b): a local effect component replaces the
        // style component rather than merging missing fields from effectRef.
        parse_effect_lst(local_effect_node, theme)
    } else {
        style_effects.effects
    };

    Some(ShapeElement {
        math_fallback: None,
        x: t.x,
        y: t.y,
        width: t.cx,
        height: t.cy,
        rotation: t.rot,
        flip_h: t.flip_h,
        flip_v: t.flip_v,
        geometry,
        fill,
        stroke,
        text_body,
        default_text_color,
        cust_geom,
        cust_geom_paint,
        cust_geom_text_rect,
        adj,
        adj2,
        adj3,
        adj4,
        adj5,
        adj6,
        adj7,
        adj8,
        shadow,
        inner_shadow,
        glow,
        soft_edge,
        reflection,
        id: cnv.id,
        name: cnv.name,
        hyperlink: cnv.hyperlink,
        hyperlink_action: cnv.hyperlink_action,
        placeholder_type: placeholder_type_out,
        placeholder_idx: ph_idx,
        text_rect: None,
        scene3d: sp_pr.and_then(parse_scene3d).or(style_scene3d),
        sp3d: sp_pr
            .and_then(|node| parse_sp3d(node, theme))
            .or(style_sp3d),
    })
}

/// Walk a master/layout `<p:cSld><p:spTree>` and collect its NON-placeholder
/// (decorative) shapes as `SlideElement`s (ECMA-376 §19.3.1.38 showMasterSp /
/// layout decorations). Placeholders are skipped (`skip_placeholders = true`).
/// Extracted verbatim from the two inline spTree walks in `parse_slide` so the
/// master decorations can be pre-computed once per cached master; `theme`,
/// `rels`, `smartart_drawings`, and `source_part` are the resolution context of the
/// tree being walked. Appends to `out` (callers control ordering/gating).
// The part's rels/drawings, its theme and the presentation defaultTextStyle
// levels are independent inheritance inputs of the decorative shape tree.
#[allow(clippy::too_many_arguments)]
pub(crate) fn extract_decorative_shapes(
    root: roxmltree::Node<'_, '_>,
    source_part: &str,
    rels: &HashMap<String, String>,
    smartart_drawings: &HashMap<String, String>,
    theme: &(impl PptxThemeSource + ?Sized),
    default_text: &DefaultTextLevels,
    zip: &mut PptxZip,
    out: &mut Vec<SlideElement>,
) {
    if let Some(sp_tree) = child(root, "cSld").and_then(|n| child(n, "spTree")) {
        // Decorations are ordinary shapes: no placeholder inheritance, only the
        // presentation defaultTextStyle levels (observed for master and layout
        // text boxes, issue #1620).
        let empty_lph = LayoutPlaceholders {
            default_text: default_text.clone(),
            ..LayoutPlaceholders::default()
        };
        for node in sp_tree.children().filter(|n| n.is_element()) {
            parse_sp_tree_node(
                node,
                &empty_lph,
                source_part,
                rels,
                smartart_drawings,
                zip,
                theme,
                out,
                true, // skip placeholder shapes
                None, // no inherited group fill at top level
                DepthGuard::root(),
            );
        }
    }
}

/// What a shape tree node takes from the groups around it.
pub(crate) struct GroupContext<'a> {
    fill: Option<&'a Fill>,
    placed: Option<&'a PlacedGroup>,
}

fn read_group_transform(grp_sp_pr: roxmltree::Node<'_, '_>) -> Option<GroupTransform> {
    let xfrm = child(grp_sp_pr, "xfrm")?;
    let value = |element, name| {
        child(xfrm, element)
            .and_then(|n| attr_i64(&n, name))
            .unwrap_or(0)
    };
    let flip = |name| attr_flag(&xfrm, name) == Some(true);
    Some(GroupTransform {
        x: value("off", "x"),
        y: value("off", "y"),
        cx: value("ext", "cx"),
        cy: value("ext", "cy"),
        ch_x: value("chOff", "x"),
        ch_y: value("chOff", "y"),
        ch_cx: value("chExt", "cx"),
        ch_cy: value("chExt", "cy"),
        flip_h: flip("flipH"),
        flip_v: flip("flipV"),
        rot: attr_f64(&xfrm, "rot").unwrap_or(0.0) / 60000.0,
    })
}

// Recurses the shape tree carrying placeholder/layout context, theme, rels,
// smartart drawings, the zip, the output buffer and inherited group fill.
//
// `depth` bounds the `<p:grpSp>` recursion: a hand-crafted, thousands-deep group
// nest would otherwise blow the fixed WASM stack and trap the whole parse. Past
// the shared limit the group's children are dropped and parsing continues with
// the rest of the slide (graceful degradation). See `ooxml_common::depth`.
//
// CT_GroupShape (ECMA-376 Part 4, pml.xsd) allows nested groups and every leaf
// kind at each level. Keep leaf construction in non-inlined helpers: Rust reserves
// stack for the largest match arm even while this function only visits a group.
// The old debug frame was 813,120 bytes per level and a release WASM build trapped
// on a synthetic nine-group slide with the linker's 1 MiB stack. The split
// debug frame is 3,088 bytes; the same WASM build parses all 64 guarded levels.
// The 64-level truncation is library resource policy, not an OOXML schema limit.
#[allow(clippy::too_many_arguments)]
pub(crate) fn parse_sp_tree_node(
    node: roxmltree::Node<'_, '_>,
    lph: &LayoutPlaceholders,
    slide_part: &str,
    rels: &HashMap<String, String>,
    smartart_drawings: &HashMap<String, String>,
    zip: &mut PptxZip,
    theme_source: &(impl PptxThemeSource + ?Sized),
    out: &mut Vec<SlideElement>,
    skip_placeholders: bool,
    group: Option<&GroupContext<'_>>,
    depth: DepthGuard,
) {
    let theme = theme_source.colors();
    let group_fill = group.and_then(|group| group.fill);
    let parent = group.and_then(|group| group.placed);
    let start = out.len();
    // §20.1.2.2.8 — a shape/pic/graphicFrame/cxnSp/grpSp whose own
    // `<p:cNvPr hidden="1">` marks it hidden is not rendered. Skip at parse
    // time (no viewer-side "show hidden" mode is meaningful for a shape, unlike
    // a whole slide). A hidden grpSp elides its entire subtree here.
    // `mc:AlternateContent` has no cNvPr of its own, so it recurses normally.
    if drawing_node_hidden(node) {
        return;
    }
    match node.tag_name().name() {
        "sp" => parse_sp_node(
            node,
            lph,
            slide_part,
            rels,
            zip,
            theme_source,
            out,
            skip_placeholders,
            group_fill,
        ),
        "pic" => parse_pic_node(node, lph, slide_part, rels, zip, theme_source, out),
        "AlternateContent" => {
            // ECMA-376 Part 3 §9.3 — select the first Choice whose Requires namespaces
            // are all understood, else the Fallback (replaces the old output-emptiness
            // heuristic that never inspected Requires — issue #787).
            let selected = ooxml_common::mce::select_alternate_content(node, &pptx_understands_ns);
            // Ink/handwriting: a `<p:contentPart>` in any Choice is InkML PowerPoint
            // renders directly and we cannot; its `p14` Choice is not understood, so the
            // Fallback PNG is selected. Detect it so the PNG is drawn at its natural size
            // (a few px for empty/single-tap strokes) rather than stretched to the box.
            let is_ink = node
                .children()
                .filter(|n| n.is_element() && n.tag_name().name() == "Choice")
                .any(|c| {
                    c.descendants()
                        .any(|n| n.is_element() && n.tag_name().name() == "contentPart")
                });
            let selected_is_fallback = selected.is_some_and(|s| s.tag_name().name() == "Fallback");
            // The natural size of ink belongs to the group's child space, so the
            // group is applied after it.
            let ink_group = group
                .filter(|_| is_ink && selected_is_fallback)
                .map(|group| GroupContext {
                    placed: None,
                    ..*group
                });
            let branch_group = ink_group.as_ref().or(group);
            if let Some(sel) = selected {
                for child_node in sel.children().filter(|n| n.is_element()) {
                    // `mc:AlternateContent` is a transparent wrapper, not a group level —
                    // pass `depth` through unchanged.
                    parse_sp_tree_node(
                        child_node,
                        lph,
                        slide_part,
                        rels,
                        smartart_drawings,
                        zip,
                        theme_source,
                        out,
                        skip_placeholders,
                        branch_group,
                        depth,
                    );
                }
            }
            // Part 3 §9.3 defines whole-branch alternatives. As library recovery
            // policy, retain the alternative when the selected equation branch
            // may fail at runtime; it can contain text, tables or pictures. This
            // does not change normative Requires-based selection above.
            if !selected_is_fallback {
                // Shapes and table cells both carry DrawingML paragraphs. The
                // anchor stores the range; it does not limit recovery to its own text.
                let has_math = |body: &TextBody| {
                    body.paragraphs.iter().any(|para| {
                        para.runs
                            .iter()
                            .any(|run| matches!(run, TextRun::Math { .. }))
                    })
                };
                let owner = out[start..].iter().position(|element| match element {
                    SlideElement::Shape(shape) => shape.text_body.as_ref().is_some_and(has_math),
                    SlideElement::Table(table) => table.rows.iter().any(|row| {
                        row.cells
                            .iter()
                            .any(|cell| cell.text_body.as_ref().is_some_and(has_math))
                    }),
                    _ => false,
                });
                if let (Some(owner), Some(fallback)) = (owner, child(node, "Fallback")) {
                    let mut elements = Vec::new();
                    for child_node in fallback.children().filter(|n| n.is_element()) {
                        parse_sp_tree_node(
                            child_node,
                            lph,
                            slide_part,
                            rels,
                            smartart_drawings,
                            zip,
                            theme_source,
                            &mut elements,
                            skip_placeholders,
                            group,
                            depth,
                        );
                    }
                    let after = out.len() - start - owner - 1;
                    if !elements.is_empty() {
                        let recovery = EquationBranchFallback {
                            elements,
                            before: owner,
                            after,
                        };
                        match &mut out[start + owner] {
                            SlideElement::Shape(shape) => shape.math_fallback = Some(recovery),
                            SlideElement::Table(table) => table.math_fallback = Some(recovery),
                            _ => unreachable!("equation anchor must carry text"),
                        }
                    }
                }
            }
            if is_ink && selected_is_fallback {
                // Render the fallback PNG at its natural pixel size centered
                // inside the original bounding box, so a 6×6 px empty-stroke
                // PNG is drawn as a 6×6 px dot rather than stretched into a
                // blocky cross. Visible strokes whose PNG natural size already
                // matches the box keep their existing extent.
                for el in &mut out[start..] {
                    if let SlideElement::Picture(p) = el {
                        if let (Some(nat_w_px), Some(nat_h_px)) =
                            (p.intrinsic_width_px, p.intrinsic_height_px)
                        {
                            let nat_w = (nat_w_px as i64) * EMU_PER_PX_96DPI;
                            let nat_h = (nat_h_px as i64) * EMU_PER_PX_96DPI;
                            if nat_w < p.width && nat_h < p.height {
                                p.x += (p.width - nat_w) / 2;
                                p.y += (p.height - nat_h) / 2;
                                p.width = nat_w;
                                p.height = nat_h;
                            }
                        }
                    }
                }
            } else {
                // Every child placed itself.
                return;
            }
        }
        "graphicFrame" => parse_graphic_frame(
            node,
            slide_part,
            rels,
            smartart_drawings,
            &lph.default_text,
            zip,
            theme_source,
            out,
        ),
        "grpSp" => {
            let grp_sp_pr = child(node, "grpSpPr");
            let placed = grp_sp_pr
                .and_then(read_group_transform)
                .map(|gt| gt.placed_in(parent))
                .or_else(|| parent.cloned());

            // Determine the fill to propagate to child shapes that use grpFill.
            // - Group has solidFill/noFill → use that as child group fill
            // - Group has grpFill → inherit from parent
            // - Group has no fill → inherit from parent
            let grp_has_grp_fill = grp_sp_pr.and_then(|pr| child(pr, "grpFill")).is_some();
            let grp_explicit_fill = grp_sp_pr.and_then(|pr| parse_fill(pr, theme));
            let child_group_fill: Option<Fill> = if grp_has_grp_fill {
                group_fill.cloned()
            } else if let Some(f) = grp_explicit_fill {
                Some(f)
            } else {
                group_fill.cloned()
            };

            // Stop recursion at the existing ceiling. descend() latches a
            // typed resource failure, so the package rejects this projection.
            if let Some(child_depth) = depth.descend() {
                let group = GroupContext {
                    fill: child_group_fill.as_ref(),
                    placed: placed.as_ref(),
                };
                for child_node in node.children().filter(|n| n.is_element()) {
                    parse_sp_tree_node(
                        child_node,
                        lph,
                        slide_part,
                        rels,
                        smartart_drawings,
                        zip,
                        theme_source,
                        out,
                        skip_placeholders,
                        Some(&group),
                        child_depth,
                    );
                }
            }
            return;
        }
        "cxnSp" => parse_connector_node(node, rels, theme_source, out, skip_placeholders),
        _ => {}
    }
    if let Some(parent) = parent {
        for el in &mut out[start..] {
            apply_group_transform_to_element(el, parent);
        }
    }
}

// Constructing SlideElement::Shape here would enlarge every recursive frame.
#[inline(never)]
fn parse_connector_node(
    node: roxmltree::Node<'_, '_>,
    rels: &HashMap<String, String>,
    theme_source: &(impl PptxThemeSource + ?Sized),
    out: &mut Vec<SlideElement>,
    skip_placeholders: bool,
) {
    if skip_placeholders && is_placeholder(node) {
        return;
    }
    if let Some(shape) = parse_connector(node, theme_source, rels) {
        out.push(SlideElement::Shape(shape));
    }
}

// Keep picture and shape temporaries out of the recursive shape-tree frame.
#[allow(clippy::too_many_arguments)]
#[inline(never)]
fn parse_sp_node(
    node: roxmltree::Node<'_, '_>,
    lph: &LayoutPlaceholders,
    slide_part: &str,
    rels: &HashMap<String, String>,
    zip: &mut PptxZip,
    theme_source: &(impl PptxThemeSource + ?Sized),
    out: &mut Vec<SlideElement>,
    skip_placeholders: bool,
    group_fill: Option<&Fill>,
) {
    let theme = theme_source.colors();
    if skip_placeholders && is_placeholder(node) {
        return;
    }
    // Image-filled shape: render through the same source resolver as
    // p:pic. [MS-ODRAWXML] §1.3.3 / §2.26.1.1 identify svgBlip as the
    // SVG resource and the main blip raster as its compatibility copy.
    // That copy can be absent or point at a missing part; in that case
    // the surviving SVG is still the authored picture. Requiring the
    // raster here used to fall through to parse_shape, where the shape's
    // fillRef could paint a black rectangle instead.
    let sp_pr_node = child(node, "spPr");
    let blip_fill_node = sp_pr_node.and_then(|p| child(p, "blipFill"));
    let blip_source = blip_fill_node
        .filter(|bf| !blip_fill_repeats(*bf))
        .and_then(|bf| resolve_blip_source(bf, slide_part, rels, zip));
    if let Some(BlipSource {
        image_path,
        mime_type,
        intrinsic_width_px,
        intrinsic_height_px,
        svg_image_path,
    }) = blip_source
    {
        if let Some(xfrm_node) = sp_pr_node.and_then(|p| child(p, "xfrm")) {
            let t = parse_xfrm(xfrm_node);
            if t.cx > 0 && t.cy > 0 {
                // §20.1.9.18 — the sp's prstGeom (any preset, not just
                // roundRect) is the picture's clip silhouette.
                let (prst_geom, prst_adjust, cust_geom) = picture_geometry(sp_pr_node, &t, None);
                let PictureShapeProperties {
                    stroke,
                    shadow,
                    inner_shadow,
                    glow,
                    soft_edge,
                    reflection,
                    scene3d,
                    sp3d,
                } = resolve_picture_shape_properties(
                    sp_pr_node,
                    child(node, "style"),
                    None,
                    theme_source,
                );
                let text_shape = picture_filled_shape_text(
                    node,
                    lph,
                    theme_source,
                    rels,
                    slide_part,
                    group_fill,
                    zip,
                    &t,
                    scene3d.is_some(),
                );
                out.push(SlideElement::Picture(PictureElement {
                    id: own_cnv_pr(node).and_then(|cnv| attr(&cnv, "id")),
                    x: t.x,
                    y: t.y,
                    width: t.cx,
                    height: t.cy,
                    rotation: t.rot,
                    flip_h: t.flip_h,
                    flip_v: t.flip_v,
                    image_path,
                    mime_type,
                    svg_image_path,
                    intrinsic_width_px,
                    intrinsic_height_px,
                    stroke,
                    // The sp's spPr fill is this blipFill itself; there
                    // is no separate backing fill.
                    fill: None,
                    prst_geom,
                    prst_adjust,
                    src_rect: blip_fill_node.and_then(parse_stretched_src_rect),
                    fill_margin: blip_fill_node.and_then(parse_stretched_margin),
                    alpha: None, /* alpha is baked by the ordered blip chain */
                    duotone: blip_fill_node.and_then(|bf| {
                        parse_blip_duotone(
                            bf,
                            &PptxSchemeResolver { theme },
                            ooxml_common::color::TintMode::PowerPointLinear,
                        )
                    }),
                    blip_effects: blip_fill_node
                        .map(|bf| {
                            parse_picture_blip_effects(
                                bf,
                                &PptxSchemeResolver { theme },
                                ooxml_common::color::TintMode::PowerPointLinear,
                                slide_part,
                                rels,
                            )
                        })
                        .unwrap_or_default(),
                    cust_geom,
                    shadow,
                    inner_shadow,
                    glow,
                    soft_edge,
                    reflection,
                    scene3d,
                    sp3d,
                    text_shape,
                }));
                return;
            }
        }
    }
    // Picture-placeholder inheritance: slide sp has a ph but no own blipFill →
    // look up an inherited blipFill from the layout placeholder. Transform
    // comes from the slide's xfrm when present, otherwise from the layout.
    if blip_fill_node.is_none() {
        if let Some(ph) = node
            .descendants()
            .find(|n| n.is_element() && n.tag_name().name() == "ph")
        {
            let ph_type = attr(&ph, "type").unwrap_or_else(|| "body".into());
            let ph_idx: Option<u32> = attr(&ph, "idx")
                .and_then(|v| v.parse().ok())
                .filter(|idx| *idx != u32::MAX);
            if let Some(bf) = lph.lookup_blip_fill(&ph_type, ph_idx) {
                let slide_xfrm = sp_pr_node.and_then(|p| child(p, "xfrm")).map(parse_xfrm);
                let t = slide_xfrm.or_else(|| lph.lookup(&ph_type, ph_idx).cloned());
                if let Some(t) = t {
                    if t.cx > 0 && t.cy > 0 {
                        let PictureShapeProperties {
                            stroke,
                            shadow,
                            inner_shadow,
                            glow,
                            soft_edge,
                            reflection,
                            scene3d,
                            sp3d,
                        } = resolve_picture_shape_properties(
                            sp_pr_node,
                            child(node, "style"),
                            lph.lookup_picture_properties(&ph_type, ph_idx),
                            theme_source,
                        );
                        let text_shape = picture_filled_shape_text(
                            node,
                            lph,
                            theme_source,
                            rels,
                            slide_part,
                            group_fill,
                            zip,
                            &t,
                            scene3d.is_some(),
                        );
                        out.push(SlideElement::Picture(PictureElement {
                            id: own_cnv_pr(node).and_then(|cnv| attr(&cnv, "id")),
                            x: t.x,
                            y: t.y,
                            width: t.cx,
                            height: t.cy,
                            rotation: t.rot,
                            flip_h: t.flip_h,
                            flip_v: t.flip_v,
                            image_path: bf.image_path,
                            mime_type: bf.mime_type,
                            // TODO: an inherited layout-placeholder blipFill
                            // (LayoutPlaceholders::lookup_blip_fill) does not
                            // yet carry the svgBlip extension. Picture
                            // placeholders pointing at an SVG are rare; thread
                            // the svg path through BlipFill if a sample needs it.
                            svg_image_path: None,
                            // Intrinsic size is only consumed by the ink
                            // fallback (PNG-IHDR centering); inherited
                            // placeholder pictures stretch to the box, so
                            // None matches the prior behaviour.
                            intrinsic_width_px: None,
                            intrinsic_height_px: None,
                            stroke,
                            fill: None,
                            prst_geom: None,
                            prst_adjust: None,
                            src_rect: bf.src_rect,
                            fill_margin: bf.fill_margin,
                            alpha: bf.alpha,
                            // §20.1.8.23 duotone inherited from the layout
                            // placeholder's blipFill (resolved through the
                            // theme in InheritedBlipFill); the PictureElement
                            // render applies it via the shared core cache.
                            duotone: bf.duotone,
                            blip_effects: bf.blip_effects,
                            cust_geom: None,
                            shadow,
                            inner_shadow,
                            glow,
                            soft_edge,
                            reflection,
                            scene3d,
                            sp3d,
                            text_shape,
                        }));
                        return;
                    }
                }
            }
        }
    }
    if let Some(shape) = parse_shape(node, lph, theme_source, rels, slide_part, group_fill, zip) {
        out.push(SlideElement::Shape(shape));
    }
}

/// The text of a `p:sp` painted as a picture (its spPr fill is
/// `a:blipFill`, ECMA-376 §20.1.8.14). The picture keeps painting the image,
/// outline, effects and 3-D exactly as before; this returns the same node
/// parsed as the shape it is, so its `p:txBody` gets the text frame and text
/// inheritance any `p:sp` gets. Only the text is kept: fill, outline, effects
/// and bevel belong to the picture.
///
/// Admitted only as plain 2-D text, the case the slide painter draws as an
/// ordinary shape's text after the picture. `None` (the text is not drawn, as
/// before this text was carried at all) when the body has no run or field, or
/// has any of:
/// - an equation (`a14:m`, `m:oMath`, `m:oMathPara`, §22.1), whose failure
///   recovery is owned by top-level elements;
/// - a picture bullet (`a:buBlip`, §21.1.2.4.2) on any paragraph after the
///   list-style and placeholder cascade, which the bullet image preparation
///   reads from top-level shapes only;
/// - a 3-D camera (`a:scene3d`, §20.1.4.1.26) resolved for the picture or the
///   shape (own, style or layout slot), whose projection of text with a
///   flipped picture is not settled.
#[allow(clippy::too_many_arguments)]
fn picture_filled_shape_text(
    node: roxmltree::Node<'_, '_>,
    lph: &LayoutPlaceholders,
    theme_source: &(impl PptxThemeSource + ?Sized),
    rels: &HashMap<String, String>,
    slide_part: &str,
    group_fill: Option<&Fill>,
    zip: &mut PptxZip,
    frame: &Transform,
    picture_has_camera: bool,
) -> Option<Box<ShapeElement>> {
    if picture_has_camera {
        return None;
    }
    let body = child(node, "txBody")?;
    let mut has_text = false;
    for n in body.descendants().filter(|n| n.is_element()) {
        match n.tag_name().name() {
            "r" | "fld" => has_text = true,
            // The same local names the paragraph parser takes as math.
            "oMath" | "oMathPara" | "m" => return None,
            _ => {}
        }
    }
    if !has_text {
        return None;
    }
    let mut shape = parse_shape(node, lph, theme_source, rels, slide_part, group_fill, zip)?;
    let text_body = shape.text_body.as_ref()?;
    let declined = shape.scene3d.is_some()
        || text_body.paragraphs.iter().any(|para| {
            matches!(para.bullet, Bullet::Blip { .. })
                || para
                    .runs
                    .iter()
                    .any(|run| matches!(run, TextRun::Math { .. }))
        });
    if declined {
        return None;
    }
    // The text frame is the picture's frame, however each was inherited.
    shape.x = frame.x;
    shape.y = frame.y;
    shape.width = frame.cx;
    shape.height = frame.cy;
    shape.rotation = frame.rot;
    shape.flip_h = frame.flip_h;
    shape.flip_v = frame.flip_v;
    shape.fill = None;
    shape.stroke = None;
    shape.shadow = None;
    shape.inner_shadow = None;
    shape.glow = None;
    shape.soft_edge = None;
    shape.reflection = None;
    shape.sp3d = None;
    Some(Box::new(shape))
}

// Keep chart/table/diagram temporaries out of the recursive shape-tree frame.
// CT_GroupShape (ECMA-376 Part 4, pml.xsd) can contain graphicFrame at every
// level, but these large locals are needed only when visiting that leaf.
#[inline(never)]
// Same shape-tree context as parse_sp_tree_node, plus the defaultTextStyle
// levels that table-cell text falls back to.
#[allow(clippy::too_many_arguments)]
fn parse_graphic_frame(
    node: roxmltree::Node<'_, '_>,
    slide_part: &str,
    rels: &HashMap<String, String>,
    smartart_drawings: &HashMap<String, String>,
    default_text: &DefaultTextLevels,
    zip: &mut PptxZip,
    theme_source: &(impl PptxThemeSource + ?Sized),
    out: &mut Vec<SlideElement>,
) {
    let theme = theme_source.colors();
    let xfrm_node = child(node, "xfrm");
    let t = xfrm_node.map(parse_xfrm).unwrap_or_default();

    // Table
    let tbl_node = node
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "tbl");
    if let Some(tbl_node) = tbl_node {
        if let Some(mut table) = parse_table(
            tbl_node,
            &t,
            theme_source,
            rels,
            slide_part,
            default_text,
            zip,
        ) {
            table.id = own_cnv_pr(node).and_then(|cnv| attr(&cnv, "id"));
            out.push(SlideElement::Table(table));
        }
        return;
    }

    // SmartArt (ECMA-376 §21.4). Preferred path: replay the
    // PowerPoint-prebaked drawing (`drawingN.xml` / `dsp:spTree`) when
    // Office persisted one — that carries the true layout geometry.
    //
    // Fallback (PP3): when no drawing part exists, or the part holds no
    // shape (issue #3244), recover the diagram's *content* from its data
    // model (`dataN.xml`) — every node's text, indented by its parent/child
    // depth — as a bulleted list filling the frame. Layout-engine
    // reconstruction (hierarchy/cycle geometry) is still not implemented; see
    // `smartart_fallback`.
    if let Some(gd) = node
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "graphicData")
    {
        let uri = attr(&gd, "uri").unwrap_or_default();
        if is_diagram_uri(&uri) {
            if let Some(rel_ids) = child(gd, "relIds") {
                if let Some(dm_rid) = attr_r(&rel_ids, "dm") {
                    let drawing_xml = smartart_drawings.get(&dm_rid);
                    if drawing_xml
                        .is_some_and(|xml| parse_smartart_drawing(xml, &t, theme, out, zip))
                    {
                        return;
                    }
                    // No prebaked shapes → data-model fallback. `rels` are
                    // the referencing part's, so `rels[dm_rid]` resolved
                    // against `slide_part` is the data part (§21.4.2.22
                    // relIds `r:dm`). Emits M (content list) or S
                    // (placeholder); either way this graphicData is a
                    // diagram, so we return regardless of the outcome. An
                    // empty drawing of a diagram without text shows what it
                    // is, nothing, so it gets no placeholder; nor does an
                    // unreadable one.
                    crate::smartart_fallback::emit_smartart_fallback(
                        &dm_rid,
                        &t,
                        slide_part,
                        rels,
                        theme,
                        zip,
                        out,
                        drawing_xml.is_none(),
                    );
                    return;
                }
            }
        }
    }

    // Chart
    if let Some(gd) = node
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "graphicData")
    {
        let uri = attr(&gd, "uri").unwrap_or_default();
        // Both <c:chart> and <cx:chart> share the local name "chart"
        let chart_rid = gd
            .descendants()
            .find(|n| n.is_element() && n.tag_name().name() == "chart")
            .and_then(|n| attr_r(&n, "id"));
        if let Some(rid) = chart_rid {
            if let Some(rel_target) = rels.get(&rid) {
                let chart_path = resolve_path(slide_part, rel_target);
                if let Ok(chart_xml) = read_zip_str(zip, &chart_path) {
                    let graphic_frame_ordinal = node
                        .document()
                        .root_element()
                        .descendants()
                        .filter(|candidate| {
                            candidate.is_element() && candidate.tag_name().name() == "graphicFrame"
                        })
                        .position(|candidate| candidate.id() == node.id())
                        .unwrap_or(0);
                    let retention_site = format!("graphicFrame:{graphic_frame_ordinal}");
                    let related_parts = ooxml_common::chart::load_chart_related_parts(
                        |part| read_zip_str(zip, part).ok(),
                        &chart_path,
                    );
                    let chart_theme = related_parts.theme_override_xml.as_deref().map(|xml| {
                        let mut theme = crate::theme::PptxTheme::from_source(theme_source);
                        crate::theme::apply_theme_override(&mut theme, xml);
                        theme
                    });
                    let theme = chart_theme
                        .as_ref()
                        .map(|theme| theme.colors())
                        .unwrap_or(theme);
                    let format_scheme = chart_theme
                        .as_ref()
                        .and_then(|theme| theme.format_scheme())
                        .or_else(|| theme_source.format_scheme());
                    let empty_theme_images =
                        ooxml_common::chart::ChartImageRelationships::default();
                    let image_resolver = ooxml_common::chart::ChartImageResolverChain::new(
                        &related_parts.image_relationships,
                        chart_theme
                            .as_ref()
                            .and_then(|theme| theme.chart_images())
                            .or_else(|| theme_source.chart_images())
                            .unwrap_or(&empty_theme_images),
                    );
                    let chart_opt = if uri.contains("chartex") || uri.contains("chartEx") {
                        // chartEx title font size lives in the chart
                        // part's associated chartStyle sidecar
                        // (`styleN.xml`), reached via that part's OWN
                        // rels. Read it best-effort before parsing.
                        zip.operation()
                            .and_then(|operation| operation.limit_reporter())
                            .ok()
                            .and_then(|reporter| {
                                parse_chartex_with_images(
                                    &chart_xml,
                                    related_parts.style_xml.as_deref(),
                                    related_parts.color_style_xml.as_deref(),
                                    theme,
                                    format_scheme,
                                    &image_resolver,
                                    Some(&reporter),
                                    Some(ooxml_common::chart::ChartRetentionKey {
                                        source_part: slide_part,
                                        site: &retention_site,
                                    }),
                                )
                            })
                    } else {
                        let user_shapes_xml = crate::parse_preflighted_pptx_xml(&chart_xml)
                            .ok()
                            .and_then(|chart_doc| {
                                ooxml_common::chart::load_chart_user_shapes_xml(
                                    |part| read_zip_str(zip, part).ok(),
                                    &chart_path,
                                    &chart_doc,
                                )
                            });
                        parse_legacy_chart_with_style_parts_and_images(
                            &chart_xml,
                            related_parts.style_xml.as_deref(),
                            related_parts.color_style_xml.as_deref(),
                            user_shapes_xml.as_deref(),
                            theme,
                            format_scheme,
                            &image_resolver,
                            Some(ooxml_common::chart::omitted_chart_switches(|part| {
                                read_zip_str(zip, part).ok()
                            })),
                        )
                    };
                    if let Some(mut chart) = chart_opt {
                        chart.id = own_cnv_pr(node).and_then(|cnv| attr(&cnv, "id"));
                        chart.x = t.x;
                        chart.y = t.y;
                        chart.width = t.cx;
                        chart.height = t.cy;
                        chart.rotation = t.rot;
                        chart.flip_h = t.flip_h;
                        chart.flip_v = t.flip_v;
                        out.push(SlideElement::Chart(chart));
                    }
                }
            }
        }
    }

    // OLE embedded object (§19.3.2.4 CT_OleObject). We can't run the
    // embedded application, but the OOXML author bakes a preview `<p:pic>`
    // inside `<p:oleObj>` for exactly this case. Route that picture through
    // the ordinary image pipeline so the object is visible instead of a
    // silent hole.
    if let Some(gd) = node
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "graphicData")
    {
        let uri = attr(&gd, "uri").unwrap_or_default();
        if is_pml_ole_uri(&uri) {
            // `<p:oleObj>` is commonly wrapped in `mc:AlternateContent`.
            // PowerPoint's canonical output puts a spid-only oleObj in the
            // `mc:Choice Requires="v"` (VML) branch and the drawable
            // `<p:pic>`-carrying oleObj in `mc:Fallback` — the `spid`
            // attribute and a `<p:pic>` child are mutually exclusive on
            // CT_OleObject (ECMA-376 Part 3 §B.1). Since we do not
            // understand the `v` (VML) namespace, MCE §9.3 says to take the
            // representation we can render, i.e. the Fallback's pic. Rather
            // than depend on document order or Choice/Fallback wrapping,
            // select the first oleObj that actually carries a `<p:pic>`
            // (the capability predicate "has something drawable"). This also
            // makes a bare, unwrapped `<p:oleObj><p:pic/>` work unchanged.
            let ole_pic = gd
                .descendants()
                .filter(|n| n.is_element() && n.tag_name().name() == "oleObj")
                .find_map(|ole| child(ole, "pic"));
            if let Some(pic_node) = ole_pic {
                // The preview pic's own `<a:xfrm>` is 0,0-relative (or
                // absent), so the graphicFrame's `<p:xfrm>` is authoritative
                // for placement. Parse the blip, then stamp gf geometry.
                if let Some(mut pic) = parse_picture(pic_node, slide_part, rels, theme_source, zip)
                {
                    pic.id = own_cnv_pr(node).and_then(|cnv| attr(&cnv, "id"));
                    pic.x = t.x;
                    pic.y = t.y;
                    pic.width = t.cx;
                    pic.height = t.cy;
                    out.push(SlideElement::Picture(pic));
                } else if let Some(mut pic) =
                    parse_ole_preview_picture(pic_node, &t, slide_part, rels, theme, zip)
                {
                    // The pic lacked an `<a:xfrm>` (parse_picture requires
                    // one), but still carries a resolvable blip — build the
                    // element directly on the graphicFrame geometry.
                    pic.id = own_cnv_pr(node).and_then(|cnv| attr(&cnv, "id"));
                    out.push(SlideElement::Picture(pic));
                }
            } else if let Some(spid) = gd
                .descendants()
                .filter(|n| n.is_element() && n.tag_name().name() == "oleObj")
                .find_map(|ole| attr(&ole, "spid"))
            {
                // No oleObj carries a `<p:pic>` (a deck PowerPoint converted
                // from binary .ppt writes a bare spid-only oleObj with no MCE
                // Fallback). §19.3.2.4 `spid` names the shape in the part's
                // legacy VML drawing, whose `<v:imagedata>` is the preview.
                if let Some(mut pic) = vml_ole_preview_picture(&spid, &t, slide_part, zip) {
                    pic.id = own_cnv_pr(node).and_then(|cnv| attr(&cnv, "id"));
                    out.push(SlideElement::Picture(pic));
                }
            }
        }
    }
}

/// Render a SmartArt diagram's pre-baked fallback drawing (drawing1.xml).
/// The drawing file stores a standard dsp:spTree whose shapes share the same
/// element shape as a regular p:sp / p:cxnSp / p:grpSp (children use the `a:`
/// namespace). Coordinates inside the drawing are local to the enclosing
/// graphicFrame, so we translate every emitted element by the graphicFrame's xfrm.
/// Read a SmartArt shape's explicit text frame from `<dsp:txXfrm>`
/// (`<a:off>` / `<a:ext>`), in the drawing's local EMU coordinates. Returns
/// `None` when the shape has no txXfrm (most ordinary shapes). The optional
/// `rot` attribute is intentionally not consumed here — none of the supported
/// SmartArt layouts rotate the text frame independently of the shape, and the
/// renderer already rotates text by the shape's own rotation.
fn parse_tx_xfrm(sp_node: roxmltree::Node<'_, '_>) -> Option<TextRect> {
    let txx = child(sp_node, "txXfrm")?;
    let off = child(txx, "off")?;
    let ext = child(txx, "ext")?;
    Some(TextRect {
        x: attr_i64(&off, "x")?,
        y: attr_i64(&off, "y")?,
        width: attr_i64(&ext, "cx")?,
        height: attr_i64(&ext, "cy")?,
    })
}

/// Returns whether the drawing holds a shape or connector, hidden or not. One
/// that cannot be read, or has at most empty groups, holds none.
fn parse_smartart_drawing(
    drawing_xml: &str,
    gf_xfrm: &Transform,
    theme: &HashMap<String, String>,
    out: &mut Vec<SlideElement>,
    zip: &mut PptxZip,
) -> bool {
    let doc = match crate::parse_preflighted_pptx_xml(drawing_xml) {
        Ok(d) => d,
        Err(_) => return false,
    };
    let root = doc.root_element();
    let Some(sp_tree) = child(root, "spTree") else {
        return false;
    };
    if !drawing_holds_shape(sp_tree) {
        return false;
    }

    // The colour map without a format scheme, in the type that every other
    // caller passes: a second theme type would compile the generic shape and
    // connector parsers a second time.
    let theme = &crate::theme::PptxTheme::from_source(theme);

    let start = out.len();
    for node in sp_tree.children().filter(|n| n.is_element()) {
        replay_drawing_node(node, theme, out, zip, None, DepthGuard::root());
    }

    for el in &mut out[start..] {
        // PowerPoint gives a line of SmartArt text the natural height of its
        // font, and the text of any other shape without compatLnSpc 1.2 times
        // the size. In its PDFs SmartArt lines are the same with compatLnSpc
        // omitted, 0 and 1 (Calibri 1.22, Meiryo 1.95 times the size).
        if let SlideElement::Shape(shape) = el {
            if let Some(body) = &mut shape.text_body {
                body.compat_ln_spc = Some(false);
            }
        }
        // Translate all emitted elements by the graphicFrame's position.
        offset_slide_element(el, gf_xfrm.x, gf_xfrm.y);
    }
    true
}

/// Whether [`replay_drawing_node`] reaches a shape or connector, hidden or not,
/// among the children of `node`.
fn drawing_holds_shape(node: roxmltree::Node<'_, '_>) -> bool {
    node.children().any(|n| match n.tag_name().name() {
        "sp" | "cxnSp" => true,
        "grpSp" => drawing_holds_shape(n),
        _ => false,
    })
}

/// Emits a dsp:sp, dsp:cxnSp or dsp:grpSp, which share local names with their
/// p:* counterparts, and places it in `parent`, its group with all ancestors
/// applied. This bypasses `parse_sp_tree_node`, which knows no dsp:txXfrm, so it
/// has its own check of `hidden` (ECMA-376 §20.1.2.2.8); a hidden group hides
/// its subtree.
///
/// As there, the leaves are built outside the recursive frame.
fn replay_drawing_node(
    node: roxmltree::Node<'_, '_>,
    theme: &crate::theme::PptxTheme,
    out: &mut Vec<SlideElement>,
    zip: &mut PptxZip,
    parent: Option<&PlacedGroup>,
    depth: DepthGuard,
) {
    if drawing_node_hidden(node) {
        return;
    }
    if node.tag_name().name() != "grpSp" {
        replay_drawing_leaf(node, theme, out, zip, parent);
        return;
    }
    let placed = child(node, "grpSpPr")
        .and_then(read_group_transform)
        .map(|group| group.placed_in(parent));
    if let Some(child_depth) = depth.descend() {
        for child_node in node.children().filter(|n| n.is_element()) {
            replay_drawing_node(
                child_node,
                theme,
                out,
                zip,
                placed.as_ref().or(parent),
                child_depth,
            );
        }
    }
}

#[inline(never)]
fn replay_drawing_leaf(
    node: roxmltree::Node<'_, '_>,
    theme: &crate::theme::PptxTheme,
    out: &mut Vec<SlideElement>,
    zip: &mut PptxZip,
    parent: Option<&PlacedGroup>,
) {
    // The relationships of the drawing part are not read, so a picture fill or
    // picture bullet of its shapes is not drawn.
    let rels = HashMap::new();
    let shape = match node.tag_name().name() {
        "sp" => parse_shape(
            node,
            &LayoutPlaceholders::default(),
            theme,
            &rels,
            "",
            None,
            zip,
        )
        .map(|mut shape| {
            shape.text_rect = parse_tx_xfrm(node);
            shape
        }),
        "cxnSp" => parse_connector(node, theme, &rels),
        _ => None,
    };
    if let Some(shape) = shape {
        let mut element = SlideElement::Shape(shape);
        if let Some(parent) = parent {
            apply_group_transform_to_element(&mut element, parent);
        }
        out.push(element);
    }
}

fn offset_slide_element(el: &mut SlideElement, dx: i64, dy: i64) {
    match el {
        SlideElement::Shape(s) => {
            s.x += dx;
            s.y += dy;
            if let Some(tr) = &mut s.text_rect {
                tr.x += dx;
                tr.y += dy;
            }
        }
        SlideElement::Picture(p) => {
            p.x += dx;
            p.y += dy;
            if let Some(text) = p.text_shape.take() {
                let mut text = SlideElement::Shape(*text);
                offset_slide_element(&mut text, dx, dy);
                if let SlideElement::Shape(text) = text {
                    p.text_shape = Some(Box::new(text));
                }
            }
        }
        SlideElement::Table(t) => {
            t.x += dx;
            t.y += dy;
        }
        SlideElement::Chart(c) => {
            c.x += dx;
            c.y += dy;
        }
        SlideElement::Media(m) => {
            m.x += dx;
            m.y += dy;
        }
    }
}

/// Parse a connector shape (p:cxnSp) as a ShapeElement with line geometry.
pub(crate) fn parse_connector(
    node: roxmltree::Node<'_, '_>,
    theme_source: &(impl PptxThemeSource + ?Sized),
    rels: &HashMap<String, String>,
) -> Option<ShapeElement> {
    let theme = theme_source.colors();
    let sp_pr = child(node, "spPr")?;
    let xfrm = child(sp_pr, "xfrm")?;
    let t = parse_xfrm(xfrm);
    if t.cx == 0 && t.cy == 0 {
        return None;
    }
    let cnv = read_cnv_pr(node, rels);

    // Style-based stroke fallback. `p:style > a:lnRef idx="N"` references the
    // complete theme fmtScheme lnStyleLst entry N (1-based).
    let style_node = child(node, "style");
    let style_stroke = parse_style_stroke(style_node, theme_source);

    let stroke = merge_local_stroke(child(sp_pr, "ln"), style_stroke, theme);

    let style_effects = style_node
        .and_then(|style| child(style, "effectRef"))
        .map(|effect_ref| parse_style_matrix_effects(effect_ref, theme))
        .unwrap_or_default();
    let style_scene3d = style_effects.scene3d;
    let style_sp3d = style_effects.sp3d;
    let local_effect_node = child(sp_pr, "effectLst").or_else(|| child(sp_pr, "effectDag"));
    let EffectLst {
        shadow,
        inner_shadow,
        glow,
        soft_edge,
        reflection,
        ..
    } = if local_effect_node.is_some() {
        parse_effect_lst(local_effect_node, theme)
    } else {
        style_effects.effects
    };

    let cy = if t.cy == 0 { 1 } else { t.cy };

    // Preserve the actual preset geometry (bentConnector3, curvedConnector4, …)
    // rather than collapsing every p:cxnSp to "line" — otherwise the renderer
    // can't distinguish bent/curved paths from a straight segment.
    let prst_geom_node = child(sp_pr, "prstGeom");
    let geometry = prst_geom_node
        .and_then(|n| attr(&n, "prst"))
        .unwrap_or_else(|| "line".to_owned());

    // Pull connector adjust values from avLst (e.g. bentConnector3 adj1 = bend %).
    let gd_nodes: Vec<_> = prst_geom_node.into_iter().flat_map(adjust_guides).collect();
    let [adj, adj2, adj3, adj4] =
        std::array::from_fn(|index| crate::master::preset_adjustment(&gd_nodes, index));

    Some(ShapeElement {
        math_fallback: None,
        x: t.x,
        y: t.y,
        width: t.cx,
        height: cy,
        rotation: t.rot,
        flip_h: t.flip_h,
        flip_v: t.flip_v,
        geometry,
        fill: None,
        stroke,
        text_body: None,
        default_text_color: None,
        cust_geom: None,
        cust_geom_paint: None,
        cust_geom_text_rect: None,
        adj,
        adj2,
        adj3,
        adj4,
        adj5: None,
        adj6: None,
        adj7: None,
        adj8: None,
        shadow,
        inner_shadow,
        glow,
        soft_edge,
        reflection,
        id: cnv.id,
        name: cnv.name,
        hyperlink: cnv.hyperlink,
        hyperlink_action: cnv.hyperlink_action,
        placeholder_type: None,
        placeholder_idx: None,
        text_rect: None,
        scene3d: parse_scene3d(sp_pr).or(style_scene3d),
        sp3d: parse_sp3d(sp_pr, theme).or(style_sp3d),
    })
}

#[cfg(test)]
mod tree_tests {
    use super::*;
    use std::io::{Cursor, Write};

    /// A 2×2 PNG so `png_size_from_bytes` returns Some((2, 2)) and
    /// `read_zip_bytes` succeeds. Only the 8-byte signature + IHDR are read.
    fn tiny_png() -> Vec<u8> {
        let mut b = Vec::new();
        b.extend_from_slice(b"\x89PNG\r\n\x1a\n"); // signature
        b.extend_from_slice(&[0, 0, 0, 13]); // IHDR length
        b.extend_from_slice(b"IHDR");
        b.extend_from_slice(&2u32.to_be_bytes()); // width
        b.extend_from_slice(&2u32.to_be_bytes()); // height
        b.extend_from_slice(&[8, 6, 0, 0, 0]); // bit depth / colour type / etc.
        b.extend_from_slice(&[0, 0, 0, 0]); // fake CRC (unread)
        b
    }

    fn zip_with(parts: &[(&str, &[u8])]) -> PptxZip {
        let mut buf = Vec::new();
        {
            let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
            let o = zip::write::SimpleFileOptions::default();
            for (path, bytes) in parts {
                w.start_file(*path, o).unwrap();
                w.write_all(bytes).unwrap();
            }
            w.finish().unwrap();
        }
        PptxZip::new(Cursor::new(buf)).unwrap()
    }

    fn ns() -> &'static str {
        concat!(
            r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
            r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#
        )
    }

    fn run(xml: &str, zip: &mut PptxZip, rels: &HashMap<String, String>) -> Vec<SlideElement> {
        let doc = roxmltree::Document::parse(xml).unwrap();
        let lph = LayoutPlaceholders::default();
        let theme = HashMap::new();
        let smart = HashMap::new();
        let mut out = Vec::new();
        parse_sp_tree_node(
            doc.root_element(),
            &lph,
            "ppt/slides/slide1.xml",
            rels,
            &smart,
            zip,
            &theme,
            &mut out,
            false,
            None,
            DepthGuard::root(),
        );
        out
    }

    // ── MCE AlternateContent selection (ECMA-376 Part 3 §9.3) ───────────────
    //
    // A `<p:pic>` whose `<a:blip r:embed>` names `embed`, sized so
    // `parse_picture` yields a `SlideElement::Picture` with `image_path`
    // `ppt/media/<embed>.png`. Used to tell which MCE branch was selected.
    fn mce_pic(embed: &str) -> String {
        format!(
            r#"<p:pic>
                 <p:nvPicPr><p:cNvPr id="7" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                 <p:blipFill><a:blip r:embed="{embed}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                 <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                   <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
               </p:pic>"#
        )
    }

    /// `<mc:AlternateContent>` whose Choice carries `mce_pic("choice")` behind the
    /// given `requires` prefix, and whose Fallback carries `mce_pic("fallback")`.
    /// The `unk`/`a14`/`p14` prefixes are declared so `Requires` resolves. Returns
    /// the single emitted picture's `image_path` (or a marker string).
    fn mce_selected_pic_path(requires: &str, choice_inner: &str) -> Vec<SlideElement> {
        mce_run(&mce_xml(requires, choice_inner))
    }

    fn mce_run(xml: &str) -> Vec<SlideElement> {
        let mut rels = HashMap::new();
        rels.insert("rIdChoice".to_string(), "../media/choice.png".to_string());
        rels.insert(
            "rIdFallback".to_string(),
            "../media/fallback.png".to_string(),
        );
        let mut zip = zip_with(&[
            ("ppt/media/choice.png", &tiny_png()),
            ("ppt/media/fallback.png", &tiny_png()),
        ]);
        run(xml, &mut zip, &rels)
    }

    fn mce_xml(requires: &str, choice_inner: &str) -> String {
        format!(
            r#"<mc:AlternateContent {ns}
                 xmlns:unk="http://example.com/an/extension/we/do/not/understand"
                 xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
                 xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                 xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
                 <mc:Choice Requires="{requires}">{choice_inner}</mc:Choice>
                 <mc:Fallback>{fallback}</mc:Fallback>
               </mc:AlternateContent>"#,
            ns = ns(),
            requires = requires,
            choice_inner = choice_inner,
            fallback = mce_pic("rIdFallback"),
        )
    }

    #[test]
    fn equation_mce_retains_picture_preview_and_complete_choice_range() {
        let shape = r#"<p:sp xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
          <p:nvSpPr><p:cNvPr id="8" name="Equation"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
          <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m></a:p></p:txBody>
        </p:sp>"#;
        let selected = format!("{}{}{}", mce_pic("rIdChoice"), shape, shape);
        let out = mce_selected_pic_path("a14", &selected);
        assert_eq!(out.len(), 3);
        let SlideElement::Shape(shape) = &out[1] else {
            panic!("equation")
        };
        let fallback = shape.math_fallback.as_ref().expect("retained preview");
        assert_eq!((fallback.before, fallback.after), (1, 1));
        assert_eq!(only_pic_path(&fallback.elements), "ppt/media/fallback.png");
    }

    #[test]
    fn equation_table_mce_retains_complete_preview_for_table_only_and_mixed_branches() {
        let table = r#"<p:graphicFrame xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
          <p:nvGraphicFramePr><p:cNvPr id="9" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
          <p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
          <a:tblPr/><a:tblGrid><a:gridCol w="914400"/></a:tblGrid><a:tr h="914400"><a:tc>
          <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m></a:p></a:txBody>
          <a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic>
        </p:graphicFrame>"#;
        let text_shape = r#"<p:sp><p:nvSpPr><p:cNvPr id="10" name="Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>
          <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Text</a:t></a:r></a:p></p:txBody></p:sp>"#;
        for mixed in [false, true] {
            let choice = if mixed {
                format!("{}{}{}", text_shape, table, mce_pic("rIdChoice"))
            } else {
                table.to_string()
            };
            let out = mce_selected_pic_path("a14", &choice);
            let owner = usize::from(mixed);
            let SlideElement::Table(table) = &out[owner] else {
                panic!("equation table")
            };
            assert!(table.rows[0].cells[0]
                .text_body
                .as_ref()
                .unwrap()
                .paragraphs[0]
                .runs
                .iter()
                .any(|run| matches!(run, TextRun::Math { .. })));
            let value = serde_json::to_value(&out[owner]).unwrap();
            let preview = &value["mathFallback"];
            assert_eq!(preview["before"], owner);
            assert_eq!(preview["after"], owner);
            assert_eq!(
                preview["elements"][0]["imagePath"],
                "ppt/media/fallback.png"
            );
            // Recovery content follows its owning group just like the live table.
            let out = mce_run(&format!(
                r#"<p:grpSp {}><p:grpSpPr><a:xfrm>
                     <a:off x="100" y="200"/><a:ext cx="1828800" cy="1828800"/>
                     <a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/>
                   </a:xfrm></p:grpSpPr>{}</p:grpSp>"#,
                ns(),
                mce_xml("a14", &choice),
            ));
            let transformed = serde_json::to_value(&out[owner]).unwrap();
            let picture = &transformed["mathFallback"]["elements"][0];
            assert_eq!(picture["x"], 100);
            assert_eq!(picture["y"], 200);
            assert_eq!(picture["width"], 1828800);
        }
    }

    #[test]
    fn nested_groups_are_placed_from_the_outermost_inwards() {
        // A group stretched to twice its width holds a group turned 45 degrees
        // that holds a picture turned 45 degrees. Each is stretched across its
        // own turned box, so the picture gets the width of the outer stretch.
        let group = |xfrm: &str, inner: &str| {
            format!(
                r#"<p:grpSp {}><p:grpSpPr>{xfrm}</p:grpSpPr>{inner}</p:grpSp>"#,
                ns()
            )
        };
        let picture = mce_pic("rIdChoice");
        let (head, tail) = picture.split_once("<a:xfrm>").expect("picture placement");
        let (_, tail) = tail.split_once("</a:xfrm>").unwrap();
        let picture = format!(
            r#"{head}<a:xfrm rot="2700000"><a:off x="6000" y="12000"/><a:ext cx="32000" cy="10000"/></a:xfrm>{tail}"#
        );
        let out = mce_run(&group(
            r#"<a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="50000"/><a:chOff x="-25000" y="-25000"/><a:chExt cx="50000" cy="50000"/></a:xfrm>"#,
            &group(
                r#"<a:xfrm rot="2700000"><a:off x="-20000" y="-20000"/><a:ext cx="40000" cy="40000"/><a:chOff x="0" y="0"/><a:chExt cx="40000" cy="40000"/></a:xfrm>"#,
                &picture,
            ),
        ));
        let [SlideElement::Picture(picture)] = out.as_slice() else {
            panic!("one picture")
        };
        assert_eq!((picture.width, picture.height), (64_000, 10_000));
        // Centre 5657, -2828 from the middle of the outer group.
        assert_eq!((picture.x, picture.y), (23_657, 17_172));
        assert_eq!(picture.rotation, 90.0);
    }

    fn only_pic_path(out: &[SlideElement]) -> String {
        let pics: Vec<&String> = out
            .iter()
            .filter_map(|e| match e {
                SlideElement::Picture(p) => Some(&p.image_path),
                _ => None,
            })
            .collect();
        assert_eq!(pics.len(), 1, "expected exactly one Picture, got {out:?}");
        pics[0].clone()
    }

    /// ECMA-376 Part 3 §9.3(1) — a `<mc:Choice>` is selected only when EVERY
    /// namespace in its `Requires` is understood. `unk` is a namespace the pptx
    /// shape walker has no handler for; although the Choice's `<p:pic>` WOULD
    /// render, the consumer must NOT select an un-understood Choice — it selects
    /// the `<mc:Fallback>` instead. The old output-emptiness heuristic wrongly
    /// kept the Choice because its picture produced output; this pins §9.3.
    #[test]
    fn mce_unhandled_choice_selects_fallback_picture() {
        let out = mce_selected_pic_path("unk", &mce_pic("rIdChoice"));
        assert_eq!(
            only_pic_path(&out),
            "ppt/media/fallback.png",
            "un-understood Choice must yield the Fallback picture, not the Choice's"
        );
    }

    /// §9.3(1) — the drawing-2010 (`a14`) namespace IS understood by the pptx
    /// shape walker (Word/PowerPoint wrap ordinary `<p:sp>`/`<p:pic>` carrying an
    /// a14 extension in `<mc:Choice Requires="a14">`, e.g. sample-8's 115 such
    /// choices). The understood Choice must be selected and its picture kept, the
    /// Fallback dropped — guarding against a regression on those real slides.
    #[test]
    fn mce_understood_a14_choice_selected_over_fallback() {
        let out = mce_selected_pic_path("a14", &mce_pic("rIdChoice"));
        assert_eq!(
            only_pic_path(&out),
            "ppt/media/choice.png",
            "understood a14 Choice must be selected, Fallback dropped"
        );
    }

    /// §9.3 + the "understood = renderable" contract — `p14`
    /// (PowerPoint-2010, ink `<p:contentPart>`) is NOT rendered by the shape
    /// walker, so a `Requires="p14"` Choice must not be selected: the Fallback
    /// preview picture is drawn instead. (Matches sample-3's ink slides.)
    #[test]
    fn mce_ink_p14_contentpart_choice_falls_back_to_picture() {
        let out = mce_selected_pic_path("p14", r#"<p:contentPart r:id="rIdInk"/>"#);
        assert_eq!(
            only_pic_path(&out),
            "ppt/media/fallback.png",
            "un-rendered ink Choice must yield the Fallback picture"
        );
    }

    /// ECMA-376 §21.1.2.3.5 — a `<p:cNvPr><a:hlinkClick @r:id>` on a shape makes
    /// the whole shape an EXTERNAL click target; r:id resolves via slide rels.
    #[test]
    fn shape_cnv_hlink_click_external_resolves_url() {
        let mut rels = HashMap::new();
        rels.insert("rId9".to_string(), "https://example.com/".to_string());
        let mut zip = zip_with(&[]);
        let xml = format!(
            r#"<p:sp {ns}>
                <p:nvSpPr>
                  <p:cNvPr id="3" name="Rect"><a:hlinkClick r:id="rId9"/></p:cNvPr>
                  <p:cNvSpPr/><p:nvPr/>
                </p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
               </p:sp>"#,
            ns = ns()
        );
        let out = run(&xml, &mut zip, &rels);
        let shape = match &out[0] {
            SlideElement::Shape(s) => s,
            _ => panic!("expected a shape element"),
        };
        assert_eq!(shape.hyperlink.as_deref(), Some("https://example.com/"));
        assert!(shape.hyperlink_action.is_none());
    }

    /// A `<a:hlinkClick action="ppaction://hlinksldjump" r:id>` on a shape is an
    /// INTERNAL slide jump: `hyperlink` is the resolved internal slide part and
    /// `hyperlink_action` carries the raw ppaction verb. ECMA-376 §21.1.2.3.5.
    #[test]
    fn shape_cnv_hlink_click_internal_slidejump() {
        let mut rels = HashMap::new();
        rels.insert("rId3".to_string(), "../slides/slide3.xml".to_string());
        let mut zip = zip_with(&[]);
        let xml = format!(
            r#"<p:sp {ns}>
                <p:nvSpPr>
                  <p:cNvPr id="4" name="Btn"><a:hlinkClick action="ppaction://hlinksldjump" r:id="rId3"/></p:cNvPr>
                  <p:cNvSpPr/><p:nvPr/>
                </p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
               </p:sp>"#,
            ns = ns()
        );
        let out = run(&xml, &mut zip, &rels);
        let shape = match &out[0] {
            SlideElement::Shape(s) => s,
            _ => panic!("expected a shape element"),
        };
        assert_eq!(shape.hyperlink.as_deref(), Some("../slides/slide3.xml"));
        assert_eq!(
            shape.hyperlink_action.as_deref(),
            Some("ppaction://hlinksldjump")
        );
    }

    /// A shape with no cNvPr hlinkClick has both hyperlink fields None.
    #[test]
    fn shape_cnv_without_hlink_click_is_none() {
        let rels = HashMap::new();
        let mut zip = zip_with(&[]);
        let xml = format!(
            r#"<p:sp {ns}>
                <p:nvSpPr><p:cNvPr id="5" name="Plain"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
               </p:sp>"#,
            ns = ns()
        );
        let out = run(&xml, &mut zip, &rels);
        let shape = match &out[0] {
            SlideElement::Shape(s) => s,
            _ => panic!("expected a shape element"),
        };
        assert!(shape.hyperlink.is_none());
        assert!(shape.hyperlink_action.is_none());
    }
}

#[cfg(test)]
mod style_ref_tests {
    use super::*;
    use crate::master::LayoutPlaceholders;
    use crate::table::parse_table_cell;
    use crate::theme::PptxTheme;
    use std::io::Cursor;

    fn empty_zip() -> PptxZip {
        let mut bytes = Vec::new();
        {
            let writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            writer.finish().unwrap();
        }
        PptxZip::new(Cursor::new(bytes)).unwrap()
    }

    fn zero_height_rect_height(text_body: &str) -> i64 {
        let xml = format!(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvSpPr><p:cNvPr id="1" name="Rule"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr>
                <a:xfrm><a:off x="731520" y="1737360"/><a:ext cx="1280160" cy="0"/></a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                <a:noFill/>
                <a:ln w="25400"><a:solidFill><a:srgbClr val="C9A227"/></a:solidFill></a:ln>
              </p:spPr>
              {text_body}
            </p:sp>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut zip = empty_zip();
        parse_shape(
            doc.root_element(),
            &LayoutPlaceholders::default(),
            &PptxTheme::default(),
            &HashMap::new(),
            "ppt/slides/slide1.xml",
            None,
            &mut zip,
        )
        .expect("zero-height rect is drawn")
        .height
    }

    #[test]
    fn zero_height_rect_stays_a_rule() {
        assert_eq!(zero_height_rect_height(""), 0);
        assert_eq!(
            zero_height_rect_height(
                r#"<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody>"#
            ),
            0
        );
        assert_eq!(
            zero_height_rect_height(
                r#"<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Caption</a:t></a:r></a:p></p:txBody>"#
            ),
            0,
            "text does not give the rectangle a height"
        );
    }

    #[test]
    fn partial_shape_line_and_effect_refs_inherit_theme_styles() {
        let theme = PptxTheme::from_xml(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:themeElements>
                <a:clrScheme name="Regression">
                  <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                  <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
                </a:clrScheme>
                <a:fmtScheme name="Regression">
                  <a:fillStyleLst/>
                  <a:lnStyleLst>
                    <a:ln w="9525"/><a:ln w="25400"/>
                  <a:ln w="38100" cmpd="dbl"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                    <a:prstDash val="dash"/><a:headEnd type="triangle"/>
                  </a:ln>
                  </a:lnStyleLst>
                  <a:effectStyleLst>
                    <a:effectStyle><a:effectLst>
                      <a:outerShdw blurRad="40000" dist="23000" dir="5400000">
                        <a:schemeClr val="phClr"><a:alpha val="35000"/></a:schemeClr>
                      </a:outerShdw>
                    </a:effectLst>
                      <a:scene3d><a:camera prst="isometricLeftUp"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>
                      <a:sp3d prstMaterial="matte"><a:bevelT w="12700" h="6350"/></a:sp3d>
                    </a:effectStyle>
                  </a:effectStyleLst>
                  <a:bgFillStyleLst/>
                </a:fmtScheme>
              </a:themeElements>
            </a:theme>"#,
        );
        let doc = roxmltree::Document::parse(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvSpPr><p:cNvPr id="1" name="Styled"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                <a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
                <a:ln w="44444" cmpd="sng"><a:prstDash val="solid"/><a:headEnd type="none"/><a:tailEnd type="none"/></a:ln>
                <a:effectLst/>
              </p:spPr>
              <p:style>
                <a:lnRef idx="3"><a:schemeClr val="lt1"/></a:lnRef>
                <a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>
                <a:effectRef idx="1"><a:schemeClr val="accent1"/></a:effectRef>
                <a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>
              </p:style>
            </p:sp>"#,
        )
        .unwrap();
        let mut zip = empty_zip();

        let shape = parse_shape(
            doc.root_element(),
            &LayoutPlaceholders::default(),
            &theme,
            &HashMap::new(),
            "ppt/slides/slide1.xml",
            None,
            &mut zip,
        )
        .unwrap();

        let stroke = shape.stroke.expect("theme line must survive partial a:ln");
        assert_eq!(stroke.color, "FFFFFF");
        assert_eq!(stroke.width, 44444, "local width overrides styled paint");
        assert_eq!(stroke.dash_style, None, "explicit solid clears theme dash");
        assert!(
            stroke.head_end.is_none(),
            "explicit none clears theme arrow"
        );
        assert_eq!(
            stroke.cmpd, None,
            "explicit single clears theme compound line"
        );
        assert!(
            shape.shadow.is_none(),
            "an authored effectLst replaces the theme effect component"
        );
        assert_eq!(
            shape
                .scene3d
                .as_ref()
                .map(|scene| scene.camera.prst.as_str()),
            Some("isometricLeftUp"),
            "effectRef retains the theme scene3d component"
        );
        assert_eq!(
            shape
                .sp3d
                .as_ref()
                .map(|surface| surface.prst_material.as_str()),
            Some("matte"),
            "effectRef retains the theme sp3d component"
        );
    }

    #[test]
    fn fixed_theme_line_color_does_not_require_a_color_on_ln_ref() {
        let theme = PptxTheme::from_xml(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:themeElements>
                <a:clrScheme name="Test"><a:accent1><a:srgbClr val="123456"/></a:accent1></a:clrScheme>
                <a:fmtScheme name="Test"><a:fillStyleLst/><a:lnStyleLst>
                  <a:ln w="19050" cap="rnd" algn="in"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
                    <a:custDash><a:ds d="125000" sp="75000"/></a:custDash><a:miter lim="800000"/>
                  </a:ln>
                </a:lnStyleLst><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>
              </a:themeElements>
            </a:theme>"#,
        );
        let style = roxmltree::Document::parse(
            r#"<p:style xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <a:lnRef idx="1"/>
                </p:style>"#,
        )
        .unwrap();

        let stroke = parse_style_stroke(Some(style.root_element()), &theme)
            .expect("fixed recipe color should resolve");
        assert_eq!(stroke.color, "123456");
        assert_eq!(stroke.width, 19050);
        assert_eq!(stroke.line_cap.as_deref(), Some("round"));
        assert_eq!(stroke.dash_style, None);
        assert_eq!(stroke.custom_dash.len(), 1);
        assert!((stroke.custom_dash[0].dash - 1.25).abs() < f64::EPSILON);
        assert!((stroke.custom_dash[0].space - 0.75).abs() < f64::EPSILON);
        assert_eq!(stroke.line_join.as_deref(), Some("miter"));
        assert_eq!(stroke.miter_limit, Some(8.0));
        assert_eq!(stroke.alignment.as_deref(), Some("in"));
    }

    #[test]
    fn slide_style_presence_replaces_placeholder_fill_and_line_including_no_style() {
        let theme = PptxTheme::default();
        let mut placeholders = LayoutPlaceholders::default();
        placeholders.by_idx_fill.insert(
            7,
            Fill::Solid {
                color: "AABBCC".to_owned(),
            },
        );
        placeholders.by_idx_stroke.insert(
            7,
            Stroke {
                color: "DDEEFF".to_owned(),
                width: 12700,
                fill: None,
                dash_style: None,
                custom_dash: Vec::new(),
                line_cap: None,
                line_join: None,
                miter_limit: None,
                alignment: None,
                head_end: None,
                tail_end: None,
                cmpd: None,
            },
        );
        let doc = roxmltree::Document::parse(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:nvSpPr><p:cNvPr id="1" name="Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="7"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:style><a:lnRef idx="0"/><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"/></p:style></p:sp>"#,
        )
        .unwrap();
        let mut zip = empty_zip();
        let shape = parse_shape(
            doc.root_element(),
            &placeholders,
            &theme,
            &HashMap::new(),
            "ppt/slides/slide1.xml",
            None,
            &mut zip,
        )
        .expect("shape");

        assert!(shape.stroke.is_none());
        assert!(matches!(shape.fill, Some(Fill::None)));
    }

    #[test]
    fn slide_font_ref_replaces_placeholder_list_level_color() {
        let theme = PptxTheme::default();
        let mut placeholders = LayoutPlaceholders::default();
        placeholders.by_idx_level_colors.insert(
            7,
            std::array::from_fn(|level| {
                if level == 1 {
                    Some("68217A".to_owned())
                } else {
                    None
                }
            }),
        );
        let doc = roxmltree::Document::parse(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvSpPr><p:cNvPr id="1" name="Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="7"/></p:nvPr></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
              <p:style><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></p:style>
              <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr lvl="1"/><a:r><a:t>Styled text</a:t></a:r></a:p></p:txBody>
            </p:sp>"#,
        )
        .unwrap();
        let mut zip = empty_zip();

        let shape = parse_shape(
            doc.root_element(),
            &placeholders,
            &theme,
            &HashMap::new(),
            "ppt/slides/slide1.xml",
            None,
            &mut zip,
        )
        .expect("shape");

        assert_eq!(shape.default_text_color.as_deref(), Some("FFFFFF"));
        assert_eq!(
            shape
                .text_body
                .as_ref()
                .and_then(|body| body.paragraphs.first())
                .and_then(|paragraph| paragraph.def_color.as_deref()),
            None,
            "an explicit slide fontRef must remain authoritative over placeholder list styles"
        );
    }

    /// Issue #1618: theme objectDefaults are templates for newly inserted
    /// objects only. PowerPoint renders existing text boxes, autoshapes (with
    /// or without their own p:style) and table cells that omit bodyPr
    /// attributes with the schema defaults, whatever txDef/spDef say.
    #[test]
    fn theme_object_defaults_do_not_reach_existing_text_bodies() {
        let theme = PptxTheme::from_xml(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="t">
              <a:themeElements/>
              <a:objectDefaults>
                <a:spDef><a:spPr/><a:bodyPr wrap="none" vert="vert270" anchor="b" lIns="1371600"
                  tIns="1143000" rIns="685800" bIns="533400" numCol="2" rtlCol="1" spcFirstLastPara="1">
                  <a:normAutofit fontScale="50000"/></a:bodyPr>
                  <a:lstStyle><a:lvl1pPr defTabSz="36pt"><a:tabLst><a:tab pos="100pt"/></a:tabLst></a:lvl1pPr></a:lstStyle>
                </a:spDef>
                <a:txDef><a:spPr/><a:bodyPr wrap="none" anchor="ctr" lIns="914400" tIns="0"
                  rIns="457200" bIns="381000" numCol="2" spcFirstLastPara="1"><a:spAutoFit/></a:bodyPr>
                  <a:lstStyle><a:lvl1pPr defTabSz="40pt"><a:tabLst><a:tab pos="120pt"/></a:tabLst></a:lvl1pPr></a:lstStyle>
                </a:txDef>
              </a:objectDefaults>
            </a:theme>"#,
        );
        let body = |c_nv_sp_pr: &str, style: &str| {
            format!(
                r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvSpPr><p:cNvPr id="2" name="s"/>{c_nv_sp_pr}<p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>{style}
                  <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Hg</a:t></a:r></a:p></p:txBody>
                </p:sp>"#
            )
        };
        let style = r#"<p:style><a:lnRef idx="1"><a:srgbClr val="000000"/></a:lnRef>
            <a:fillRef idx="1"><a:srgbClr val="000000"/></a:fillRef>
            <a:effectRef idx="0"><a:srgbClr val="000000"/></a:effectRef>
            <a:fontRef idx="minor"><a:srgbClr val="000000"/></a:fontRef></p:style>"#;
        for xml in [
            body(r#"<p:cNvSpPr txBox="1"/>"#, ""),
            body("<p:cNvSpPr/>", ""),
            body("<p:cNvSpPr/>", style),
        ] {
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let mut zip = empty_zip();
            let mut out = Vec::new();
            parse_sp_tree_node(
                doc.root_element(),
                &LayoutPlaceholders::default(),
                "ppt/slides/slide1.xml",
                &HashMap::new(),
                &HashMap::new(),
                &mut zip,
                &theme,
                &mut out,
                false,
                None,
                DepthGuard::root(),
            );
            let Some(SlideElement::Shape(shape)) = out.pop() else {
                panic!("expected a shape")
            };
            let tb = shape.text_body.expect("text body");
            assert_eq!(
                (tb.l_ins, tb.t_ins, tb.r_ins, tb.b_ins),
                (91_440, 45_720, 91_440, 45_720),
                "{xml}"
            );
            assert_eq!(
                (
                    tb.vertical_anchor.as_str(),
                    tb.wrap.as_str(),
                    tb.vert.as_str()
                ),
                ("t", "square", "horz")
            );
            assert_eq!((tb.auto_fit.as_str(), tb.font_scale), ("none", None));
            assert_eq!(
                (tb.num_col, tb.rtl_col, tb.spc_first_last_para),
                (1, false, false)
            );
            assert_eq!(tb.paragraphs[0].def_tab_sz, None);
            assert!(tb.paragraphs[0].tab_stops.is_empty());
        }

        let cell = roxmltree::Document::parse(
            r#"<a:tc xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Cell</a:t></a:r></a:p></a:txBody>
              <a:tcPr/>
            </a:tc>"#,
        )
        .unwrap();
        let mut zip = empty_zip();
        let cell = parse_table_cell(
            cell.root_element(),
            &theme,
            &HashMap::new(),
            "ppt/slides/slide1.xml",
            &crate::master::TableTextLevels::default(),
            &mut zip,
        );
        let tb = cell.text_body.expect("table cell text body");
        assert_eq!((tb.t_ins, tb.b_ins), (45_720, 45_720));
        assert_eq!(tb.paragraphs[0].def_tab_sz, None);
        assert!(tb.paragraphs[0].tab_stops.is_empty());
    }
}

/// §20.1.2.2.8 — `<p:cNvPr hidden="1">` marks a shape/pic/graphicFrame/cxnSp/
/// grpSp as not-to-be-rendered. The parser must skip such nodes (and a hidden
/// group's whole subtree) while leaving `hidden="0"` / absent shapes untouched.
#[cfg(test)]
mod hidden_tests {
    use super::*;
    use crate::master::LayoutPlaceholders;
    use std::collections::HashMap;

    const NS: &str = concat!(
        r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" "#,
        r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
        r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#
    );

    fn run(xml: &str) -> Vec<SlideElement> {
        let doc = roxmltree::Document::parse(xml).unwrap();
        let lph = LayoutPlaceholders::default();
        let theme = HashMap::new();
        let smart = HashMap::new();
        // No zip access needed for plain shapes; build an empty in-memory zip.
        let mut zip = {
            use std::io::Cursor;
            let mut buf = Vec::new();
            {
                let w = zip::ZipWriter::new(Cursor::new(&mut buf));
                w.finish().unwrap();
            }
            PptxZip::new(Cursor::new(buf)).unwrap()
        };
        let rels = HashMap::new();
        let mut out = Vec::new();
        parse_sp_tree_node(
            doc.root_element(),
            &lph,
            "ppt/slides/slide1.xml",
            &rels,
            &smart,
            &mut zip,
            &theme,
            &mut out,
            false,
            None,
            DepthGuard::root(),
        );
        out
    }

    fn shape_xml(name: &str, hidden_attr: &str) -> String {
        format!(
            r#"<p:sp {ns}>
              <p:nvSpPr><p:cNvPr id="2" name="{name}"{hidden}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
              <p:txBody><a:bodyPr/><a:p><a:r><a:t>{name}</a:t></a:r></a:p></p:txBody>
            </p:sp>"#,
            ns = NS,
            name = name,
            hidden = hidden_attr,
        )
    }

    #[test]
    fn hidden_shape_is_not_emitted() {
        // hidden="1" and hidden="true" both suppress the shape.
        for attr in [r#" hidden="1""#, r#" hidden="true""#] {
            let out = run(&shape_xml("Hidden", attr));
            assert!(
                out.is_empty(),
                "hidden shape emitted (attr={attr}): {out:?}"
            );
        }
    }

    #[test]
    fn visible_shape_is_emitted_unchanged() {
        // Absent, "0", and "false" all keep the shape.
        for attr in ["", r#" hidden="0""#, r#" hidden="false""#] {
            let out = run(&shape_xml("Visible", attr));
            assert_eq!(out.len(), 1, "visible shape dropped (attr={attr})");
            assert!(matches!(out[0], SlideElement::Shape(_)));
        }
    }

    #[test]
    fn hidden_group_elides_whole_subtree() {
        // A hidden grpSp must suppress its visible children too.
        let xml = format!(
            r#"<p:grpSp {ns}>
              <p:nvGrpSpPr><p:cNvPr id="2" name="Grp" hidden="1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>
                <a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></p:grpSpPr>
              <p:sp><p:nvSpPr><p:cNvPr id="3" name="Child"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                <p:txBody><a:bodyPr/><a:p><a:r><a:t>c</a:t></a:r></a:p></p:txBody></p:sp>
            </p:grpSp>"#,
            ns = NS,
        );
        assert!(run(&xml).is_empty(), "hidden group leaked a child shape");
    }

    #[test]
    fn hidden_child_inside_visible_group_is_skipped() {
        // A visible group with one hidden and one visible child emits only the
        // visible child — proves the check is per-node, not just top-level.
        let xml = format!(
            r#"<p:grpSp {ns}>
              <p:nvGrpSpPr><p:cNvPr id="2" name="Grp"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>
                <a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></p:grpSpPr>
              <p:sp><p:nvSpPr><p:cNvPr id="3" name="Hidden" hidden="1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                <p:txBody><a:bodyPr/><a:p><a:r><a:t>h</a:t></a:r></a:p></p:txBody></p:sp>
              <p:sp><p:nvSpPr><p:cNvPr id="4" name="Shown"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="457200" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                <p:txBody><a:bodyPr/><a:p><a:r><a:t>s</a:t></a:r></a:p></p:txBody></p:sp>
            </p:grpSp>"#,
            ns = NS,
        );
        let out = run(&xml);
        assert_eq!(out.len(), 1, "expected only the visible child: {out:?}");
    }

    // ── Group-shape recursion depth guard (RB2) ────────────────────────────

    /// `<p:grpSp>` nested `levels` deep (levels ≥ 1), with one visible leaf shape
    /// at the very bottom. Each `<p:grpSp>` is a real `parse_sp_tree_node`
    /// recursion. The outermost `<p:grpSp>` carries the namespace decls and is
    /// returned as the root element (the `run` helper parses it as one node).
    fn nested_groups(levels: usize) -> String {
        assert!(levels >= 1);
        let leaf = concat!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="99" name="Leaf"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>"#,
            r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>"#,
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>"#,
            r#"<p:txBody><a:bodyPr/><a:p><a:r><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>"#,
        );
        // Inner groups carry no xmlns (inherited from the root grpSp).
        let open_inner = concat!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"#,
            r#"<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>"#,
            r#"<a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></p:grpSpPr>"#,
        );
        let mut inner = leaf.to_string();
        // levels-1 inner groups around the leaf …
        for _ in 0..levels - 1 {
            inner = format!("{open_inner}{inner}</p:grpSp>");
        }
        // … then the outermost group with the namespace declarations, as root.
        format!(
            r#"<p:grpSp xmlns:p="{P}" xmlns:a="{A}"><p:nvGrpSpPr><p:cNvPr id="1" name="Root"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></p:grpSpPr>{inner}</p:grpSp>"#,
            P = P_NS,
            A = A_NS,
        )
    }

    fn run_deep(levels: usize) -> Vec<SlideElement> {
        // Exercise the recursive group-shape walker with native stack headroom;
        // trusted fixtures bypass the separate production XML depth policy.
        std::thread::Builder::new()
            .stack_size(256 * 1024 * 1024)
            .spawn(move || run(&nested_groups(levels)))
            .unwrap()
            .join()
            .unwrap()
    }

    #[test]
    fn group_depth_crossing_is_a_typed_resource_failure() {
        std::thread::Builder::new()
            .stack_size(32 * 1024 * 1024)
            .spawn(|| {
                let governor = ooxml_common::resource::ResourceGovernor::from_wasm(
                    ooxml_common::resource::OoxmlFormat::Pptx,
                    None,
                    None,
                    None,
                );
                let _scope = governor.scope("group-depth-test");
                let _provisional = run(&nested_groups(65));
                let error = governor
                    .first_error()
                    .expect("group depth must fail closed");
                assert!(error.starts_with("OOXML_RESOURCE_LIMIT:"), "{error}");
                assert!(error.contains("\"limit\":64"), "{error}");
            })
            .unwrap()
            .join()
            .unwrap();
    }

    #[test]
    fn deeply_nested_groups_do_not_trap() {
        // ~2 000 nested groups is ~30× the depth limit; pre-guard this recurses
        // 2 000 frames and traps on the WASM stack. The guard caps the descent so
        // parsing RETURNS instead of aborting. A group deeper than the limit drops
        // its subtree, so the single leaf below it does NOT survive — the assertion
        // is simply that we get here (no trap) with a bounded result.
        //
        // NB: this runs on a 256 MB stack, so it cannot by itself catch a removed
        // DepthGuard (the big stack absorbs the recursion). The LOAD-BEARING
        // coverage for the roxmltree-layer trap is the default-stack neutralization
        // test `theme::tests::deeply_nested_theme_xml_is_rejected_not_trapped`
        // (and the docx/xlsx siblings), which would overflow if the PPTX guarded
        // pre-check were bypassed. This test's job is the truncation contract.
        let out = run_deep(2_000);
        assert!(out.len() <= 1, "guard should bound the emitted shapes");
    }

    #[test]
    fn shallow_nested_groups_keep_their_leaf() {
        // A modest nest (well under the limit) parses in full: the leaf survives.
        let out = run_deep(10);
        assert_eq!(out.len(), 1, "leaf under a shallow group nest must survive");
        assert!(matches!(out[0], SlideElement::Shape(_)));
    }

    // Namespaces for `nested_groups` (kept local to these depth tests).
    const P_NS: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const A_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
}

#[cfg(test)]
mod smartart_hidden_tests {
    // `parse_smartart_drawing` dispatches dsp:sp/cxnSp/grpSp manually (it never
    // routes through `parse_sp_tree_node`), so its own hidden check is a
    // separate code path from `hidden_tests` above and needs its own coverage.
    use super::*;
    use std::collections::HashMap;

    const NS: &str = concat!(
        r#"xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" "#,
        r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#
    );

    fn run(sp_tree_children: &str) -> Vec<SlideElement> {
        // parse_smartart_drawing parses the drawing XML itself (it is the
        // dsp:drawing1.xml part, not a subtree passed in already-parsed).
        let xml = format!(
            r#"<dsp:drawing {ns}><dsp:spTree>{children}</dsp:spTree></dsp:drawing>"#,
            ns = NS,
            children = sp_tree_children,
        );
        let theme = HashMap::new();
        let gf_xfrm = Transform::default();
        let mut out = Vec::new();
        let mut zip = {
            use std::io::Cursor;
            let mut buf = Vec::new();
            {
                let w = zip::ZipWriter::new(Cursor::new(&mut buf));
                w.finish().unwrap();
            }
            PptxZip::new(Cursor::new(buf)).unwrap()
        };
        parse_smartart_drawing(&xml, &gf_xfrm, &theme, &mut out, &mut zip);
        out
    }

    fn dsp_sp(name: &str, hidden_attr: &str) -> String {
        format!(
            r#"<dsp:sp>
              <dsp:nvSpPr><dsp:cNvPr id="2" name="{name}"{hidden}/><dsp:cNvSpPr/><dsp:nvPr/></dsp:nvSpPr>
              <dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></dsp:spPr>
              <dsp:txBody><a:bodyPr/><a:p><a:r><a:t>{name}</a:t></a:r></a:p></dsp:txBody>
            </dsp:sp>"#,
            name = name,
            hidden = hidden_attr,
        )
    }

    #[test]
    fn hidden_top_level_smartart_shape_is_not_emitted() {
        let out = run(&dsp_sp("Hidden", r#" hidden="1""#));
        assert!(out.is_empty(), "hidden top-level dsp:sp emitted: {out:?}");
    }

    #[test]
    fn visible_top_level_smartart_shape_is_emitted_unchanged() {
        let out = run(&dsp_sp("Visible", ""));
        assert_eq!(out.len(), 1);
        assert!(matches!(out[0], SlideElement::Shape(_)));
    }

    #[test]
    fn smartart_text_takes_the_natural_line_whatever_the_file_says() {
        let compat = |xml: &str| match &run(xml)[0] {
            SlideElement::Shape(shape) => shape.text_body.as_ref().unwrap().compat_ln_spc,
            other => panic!("not a shape: {other:?}"),
        };
        let shape = dsp_sp("A", "");
        assert_eq!(compat(&shape), Some(false));
        assert_eq!(
            compat(&shape.replace("<a:bodyPr/>", r#"<a:bodyPr compatLnSpc="1"/>"#)),
            Some(false)
        );
    }

    #[test]
    fn hidden_smartart_group_elides_whole_subtree() {
        let xml = format!(
            r#"<dsp:grpSp>
              <dsp:nvGrpSpPr><dsp:cNvPr id="2" name="Grp" hidden="1"/><dsp:cNvGrpSpPr/><dsp:nvPr/></dsp:nvGrpSpPr>
              <dsp:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>
                <a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></dsp:grpSpPr>
              {child}
            </dsp:grpSp>"#,
            child = dsp_sp("Child", ""),
        );
        assert!(
            run(&xml).is_empty(),
            "hidden SmartArt group leaked a child shape"
        );
    }

    #[test]
    fn hidden_child_inside_visible_smartart_group_is_skipped() {
        let xml = format!(
            r#"<dsp:grpSp>
              <dsp:nvGrpSpPr><dsp:cNvPr id="2" name="Grp"/><dsp:cNvGrpSpPr/><dsp:nvPr/></dsp:nvGrpSpPr>
              <dsp:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>
                <a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></dsp:grpSpPr>
              {hidden}
              {shown}
            </dsp:grpSp>"#,
            hidden = dsp_sp("Hidden", r#" hidden="1""#),
            shown = dsp_sp("Shown", ""),
        );
        let out = run(&xml);
        assert_eq!(out.len(), 1, "expected only the visible child: {out:?}");
    }
}

#[cfg(test)]
mod smartart_empty_drawing_tests {
    //! Issue #3244: a drawing part that holds no shape draws nothing, so the
    //! diagram's text comes from its data model.
    use super::*;
    use std::io::{Cursor, Write};

    const NS: &str = concat!(
        r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" "#,
        r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
        r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
        r#"xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" "#,
        r#"xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram""#
    );
    const TEXT: &str = "<dgm:t><a:bodyPr/><a:p><a:r><a:t>Manager</a:t></a:r></a:p></dgm:t>";
    const HEAD: &str = r#"<dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>"#;

    fn tree(children: &str) -> String {
        format!("<dsp:drawing {NS}><dsp:spTree>{HEAD}{children}</dsp:spTree></dsp:drawing>")
    }

    /// A group at `xfrm` (attributes, then children) around `children`.
    fn group(attrs: &str, xfrm: [i64; 8], children: &str) -> String {
        let [x, y, cx, cy, ch_x, ch_y, ch_cx, ch_cy] = xfrm;
        format!(
            r#"<dsp:grpSp><dsp:nvGrpSpPr><dsp:cNvPr id="3" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr>
              <dsp:grpSpPr><a:xfrm{attrs}><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/>
                <a:chOff x="{ch_x}" y="{ch_y}"/><a:chExt cx="{ch_cx}" cy="{ch_cy}"/></a:xfrm></dsp:grpSpPr>
              {children}</dsp:grpSp>"#
        )
    }

    /// A shape at 60, 55 of 40 x 20 with its text frame in the left quarter.
    const PLACED: &str = r#"<dsp:sp><dsp:nvSpPr><dsp:cNvPr id="2" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>
      <dsp:spPr><a:xfrm><a:off x="60" y="55"/><a:ext cx="40" cy="20"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></dsp:spPr>
      <dsp:txBody><a:bodyPr/><a:p><a:r><a:t>Drawn</a:t></a:r></a:p></dsp:txBody>
      <dsp:txXfrm><a:off x="60" y="55"/><a:ext cx="10" cy="10"/></dsp:txXfrm></dsp:sp>"#;

    /// Frame and text frame of the one shape of a drawing, each as x, y, width,
    /// height, and its rotation and flips.
    fn placed(children: &str) -> ([i64; 4], [i64; 4], (f64, bool, bool)) {
        let mut zip = PptxZip::new(Cursor::new(crate::lib_tests::empty_zip_bytes())).unwrap();
        let mut out = Vec::new();
        assert!(parse_smartart_drawing(
            &tree(children),
            &Transform::default(),
            &HashMap::new(),
            &mut out,
            &mut zip
        ));
        let [SlideElement::Shape(shape)] = &out[..] else {
            panic!("expected one shape, got {out:?}")
        };
        let text = shape.text_rect.as_ref().unwrap();
        (
            [shape.x, shape.y, shape.width, shape.height],
            [text.x, text.y, text.width, text.height],
            (shape.rotation, shape.flip_h, shape.flip_v),
        )
    }

    fn sp(hidden: &str) -> String {
        format!(
            r#"<dsp:sp><dsp:nvSpPr><dsp:cNvPr id="2" name=""{hidden}/><dsp:cNvSpPr/></dsp:nvSpPr>
              <dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></dsp:spPr>
              <dsp:txBody><a:bodyPr/><a:p><a:r><a:t>Drawn</a:t></a:r></a:p></dsp:txBody></dsp:sp>"#
        )
    }

    /// The texts of every shape a diagram frame emits. `drawing` is the text
    /// of its drawing part, `t` the text body of its one node.
    fn texts(drawing: Option<&str>, t: &str) -> Vec<String> {
        let data = format!(
            r#"<dgm:dataModel {NS}><dgm:ptLst><dgm:pt modelId="0" type="doc"/>
              <dgm:pt modelId="1">{t}</dgm:pt></dgm:ptLst><dgm:cxnLst>
              <dgm:cxn modelId="2" srcId="0" destId="1" srcOrd="0" destOrd="0"/></dgm:cxnLst></dgm:dataModel>"#
        );
        let mut buf = Vec::new();
        let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
        w.start_file(
            "ppt/diagrams/data1.xml",
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        w.write_all(data.as_bytes()).unwrap();
        w.finish().unwrap();
        let mut zip = PptxZip::new(Cursor::new(buf)).unwrap();
        let xml = format!(
            r#"<p:graphicFrame {NS}><p:nvGraphicFramePr><p:cNvPr id="4" name=""/></p:nvGraphicFramePr>
              <p:xfrm><a:off x="100" y="200"/><a:ext cx="914400" cy="914400"/></p:xfrm>
              <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
                <dgm:relIds r:dm="rId2"/></a:graphicData></a:graphic></p:graphicFrame>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let rels = HashMap::from([("rId2".to_owned(), "../diagrams/data1.xml".to_owned())]);
        let drawings: HashMap<String, String> = drawing
            .map(|xml| ("rId2".to_owned(), xml.to_owned()))
            .into_iter()
            .collect();
        let mut out = Vec::new();
        parse_sp_tree_node(
            doc.root_element(),
            &LayoutPlaceholders::default(),
            "ppt/slides/slide1.xml",
            &rels,
            &drawings,
            &mut zip,
            &HashMap::new(),
            &mut out,
            false,
            None,
            DepthGuard::root(),
        );
        out.iter()
            .map(|el| {
                let SlideElement::Shape(shape) = el else {
                    panic!("expected a shape, got {el:?}")
                };
                let body = shape.text_body.as_ref().unwrap();
                match body.paragraphs[0].runs.first() {
                    Some(TextRun::Text(run)) => run.text.clone(),
                    other => panic!("expected text, got {other:?}"),
                }
            })
            .collect()
    }

    #[test]
    fn drawing_without_a_shape_falls_back_to_the_data_model() {
        let empty_group = format!("<dsp:grpSp>{HEAD}</dsp:grpSp>");
        let no_tree = format!("<dsp:drawing {NS}/>");
        for drawing in [
            &tree(""),
            &tree(&empty_group),
            &no_tree,
            "",
            "<dsp:drawing>",
        ] {
            assert_eq!(texts(Some(drawing), TEXT), ["Manager"], "{drawing}");
        }
    }

    #[test]
    fn drawing_with_a_shape_is_replayed() {
        assert_eq!(texts(Some(&tree(&sp(""))), TEXT), ["Drawn"]);
        let group = format!("<dsp:grpSp>{HEAD}{}</dsp:grpSp>", sp(""));
        assert_eq!(texts(Some(&tree(&group)), TEXT), ["Drawn"]);
        // Shapes that the author hid stay hidden.
        assert!(texts(Some(&tree(&sp(r#" hidden="1""#))), TEXT).is_empty());
    }

    #[test]
    fn nested_groups_of_a_drawing_place_their_shapes() {
        // Both groups double: 60 - 50 = 10 is 20 + 2 x 10 in the outer group.
        let inner = group("", [20, 10, 200, 100, 50, 50, 100, 50], PLACED);
        let outer = [1000, 2000, 400, 200, 0, 0, 200, 100];
        assert_eq!(
            placed(&group("", outer, &inner)),
            (
                [1080, 2040, 160, 80],
                [1080, 2040, 40, 40],
                (0.0, false, false)
            )
        );
        // The box 80, 40, 160, 80 in an outer group turned about 1200, 2100.
        assert_eq!(
            placed(&group(r#" rot="10800000""#, outer, &inner)).0,
            [1160, 2080, 160, 80]
        );
        let (frame, _, turn) = placed(&group(
            "",
            outer,
            &group(r#" flipH="1""#, [20, 10, 200, 100, 50, 50, 100, 50], PLACED),
        ));
        assert_eq!((frame, turn), ([1240, 2040, 160, 80], (0.0, true, false)));
        // A group without a transform keeps that of its parent.
        let bare = format!("<dsp:grpSp>{HEAD}{PLACED}</dsp:grpSp>");
        assert_eq!(placed(&group("", outer, &bare)).0, [1120, 2110, 80, 40]);
    }

    #[test]
    fn hidden_nested_group_of_a_drawing_hides_its_shapes() {
        let hidden = group("", [0, 0, 1, 1, 0, 0, 1, 1], &sp("")).replacen(
            r#"name="""#,
            r#"name="" hidden="1""#,
            1,
        );
        let outer = format!("<dsp:grpSp>{HEAD}{hidden}</dsp:grpSp>");
        assert!(texts(Some(&tree(&outer)), TEXT).is_empty());
    }

    /// The renderer turns the text frame about the centre of the shape, by the
    /// rotation of the shape or half a turn off it (`shapeTextRotation`).
    #[test]
    fn text_frame_of_a_drawing_follows_a_turned_or_flipped_group() {
        // From the centre of the shape, 80, 65, the text lies 15 left, 5 up.
        for (attrs, offset) in [
            ("", (-15, -5)),
            (r#" rot="5400000""#, (-15, -5)),
            (r#" rot="10800000""#, (-15, -5)),
            (r#" flipH="1""#, (15, -5)),
            (r#" flipV="1""#, (-15, 5)),
            (r#" flipH="1" flipV="1""#, (15, 5)),
            (r#" flipH="1" rot="5400000""#, (15, -5)),
            // Readable at 0 degrees: the picture is that of flipV.
            (r#" flipH="1" rot="10800000""#, (-15, 5)),
        ] {
            let (frame, text, _) = placed(&group(attrs, [0, 0, 200, 200, 0, 0, 200, 200], PLACED));
            let center = |[x, y, w, h]: [i64; 4]| (x + w / 2, y + h / 2);
            let (shape, text_center) = (center(frame), center(text));
            assert_eq!(
                (text_center.0 - shape.0, text_center.1 - shape.1),
                offset,
                "{attrs}"
            );
            assert_eq!(text[2..], [10, 10], "{attrs}");
        }

        // Stacked text takes a half turn in a shape flipped top to bottom.
        let stacked = PLACED.replace("<a:bodyPr/>", r#"<a:bodyPr vert="wordArtVert"/>"#);
        let (frame, text, _) = placed(&group(
            r#" flipV="1""#,
            [0, 0, 200, 200, 0, 0, 200, 200],
            &stacked,
        ));
        assert_eq!((frame, text), ([60, 125, 40, 20], [90, 125, 10, 10]));

        // A group twice as wide stretches the height of a shape on its side.
        let side = PLACED.replace("<a:xfrm>", r#"<a:xfrm rot="5400000">"#);
        let (frame, text, _) = placed(&group("", [0, 0, 400, 200, 0, 0, 200, 200], &side));
        assert_eq!((frame, text), ([140, 45, 40, 40], [140, 45, 10, 20]));
    }

    /// Every guarded level, on a stack no larger than that of the WASM module.
    #[test]
    fn drawing_groups_at_the_depth_limit_are_replayed() {
        let depth = ooxml_common::depth::MAX_PARSE_DEPTH as usize;
        std::thread::Builder::new()
            .stack_size(1 << 20)
            .spawn(move || {
                let open = "<dsp:grpSp>".repeat(depth);
                let close = "</dsp:grpSp>".repeat(depth);
                placed(&format!("{open}{PLACED}{close}"))
            })
            .unwrap()
            .join()
            .unwrap();
    }

    /// Only a diagram without a drawing part gets the placeholder box.
    #[test]
    fn empty_drawing_of_a_diagram_without_text_stays_blank() {
        assert!(texts(Some(&tree("")), "").is_empty());
        assert_eq!(texts(None, ""), ["SmartArt"]);
    }
}

/// Strict-conformance (ISO/IEC 29500 Strict) fixtures. PresentationML and
/// DrawingML elements are matched by local name (already Strict-safe); the one
/// namespace-pinned site is `attr_r`, which reads `r:embed` / `r:id`. These
/// tests declare the p / a / r namespaces under the `http://purl.oclc.org/ooxml/`
/// Strict URIs and assert a shape's text and a picture's resolved image path come
/// out identical to the Transitional case — proving `attr_r` accepts the Strict
/// relationships namespace. (Real Office-authored Strict `.pptx` end-to-end
/// validation is the QA11 public-conformance-corpus track.)
#[cfg(test)]
mod strict_namespace_tests {
    use super::*;
    use crate::master::LayoutPlaceholders;
    use std::io::{Cursor, Write};

    const STRICT_NS: &str = concat!(
        r#"xmlns:p="http://purl.oclc.org/ooxml/presentationml/main" "#,
        r#"xmlns:a="http://purl.oclc.org/ooxml/drawingml/main" "#,
        r#"xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships""#
    );

    fn tiny_png() -> Vec<u8> {
        let mut b = Vec::new();
        b.extend_from_slice(b"\x89PNG\r\n\x1a\n");
        b.extend_from_slice(&[0, 0, 0, 13]);
        b.extend_from_slice(b"IHDR");
        b.extend_from_slice(&2u32.to_be_bytes());
        b.extend_from_slice(&2u32.to_be_bytes());
        b.extend_from_slice(&[8, 6, 0, 0, 0]);
        b.extend_from_slice(&[0, 0, 0, 0]);
        b
    }

    fn zip_with(parts: &[(&str, &[u8])]) -> PptxZip {
        let mut buf = Vec::new();
        {
            let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
            let o = zip::write::SimpleFileOptions::default();
            for (path, bytes) in parts {
                w.start_file(*path, o).unwrap();
                w.write_all(bytes).unwrap();
            }
            w.finish().unwrap();
        }
        PptxZip::new(Cursor::new(buf)).unwrap()
    }

    /// Parse each child of the `<p:spTree>` root, mirroring the real slide
    /// driver (which iterates `cSld > spTree`'s element children).
    fn run(xml: &str, zip: &mut PptxZip, rels: &HashMap<String, String>) -> Vec<SlideElement> {
        run_with_smart(xml, zip, rels, &HashMap::new())
    }

    /// Like [`run`], but threads a `dm_rid → drawing_xml` SmartArt cache
    /// through, mirroring [`crate::build_smartart_drawings`]'s output — needed
    /// by tests that exercise the `<a:graphicData uri="…diagram">` fallback
    /// path.
    fn run_with_smart(
        xml: &str,
        zip: &mut PptxZip,
        rels: &HashMap<String, String>,
        smart: &HashMap<String, String>,
    ) -> Vec<SlideElement> {
        let doc = roxmltree::Document::parse(xml).unwrap();
        let lph = LayoutPlaceholders::default();
        let theme = HashMap::new();
        let mut out = Vec::new();
        for node in doc.root_element().children().filter(|n| n.is_element()) {
            parse_sp_tree_node(
                node,
                &lph,
                "ppt/slides/slide1.xml",
                rels,
                smart,
                zip,
                &theme,
                &mut out,
                false,
                None,
                DepthGuard::root(),
            );
        }
        out
    }

    // A Strict `<p:sp>` text body yields the run text (local-name matching is
    // namespace-agnostic), and a Strict `<p:pic>` resolves its blip `r:embed`
    // through the relationships map into an `image_path` — the latter exercises
    // `attr_r` against the Strict relationships URI.
    #[test]
    fn strict_shape_text_and_picture_embed_resolve() {
        let mut rels = HashMap::new();
        rels.insert("rIdImg".to_string(), "../media/image1.png".to_string());
        let mut zip = zip_with(&[("ppt/media/image1.png", &tiny_png())]);

        let xml = format!(
            r#"<p:spTree {STRICT_NS}>
                <p:sp>
                  <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="457200"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                  <p:txBody><a:bodyPr/><a:p><a:r><a:t>Strict Slide</a:t></a:r></a:p></p:txBody>
                </p:sp>
                <p:pic>
                  <p:nvPicPr><p:cNvPr id="3" name="Image"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                  <p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                  <p:spPr><a:xfrm><a:off x="0" y="500000"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                </p:pic>
              </p:spTree>"#
        );

        let out = run(&xml, &mut zip, &rels);

        let shape_text = out.iter().find_map(|e| match e {
            SlideElement::Shape(s) => s
                .text_body
                .as_ref()
                .and_then(|tb| tb.paragraphs.first())
                .and_then(|para| para.runs.first())
                .and_then(|r| match r {
                    TextRun::Text(t) => Some(t.text.clone()),
                    _ => None,
                }),
            _ => None,
        });
        assert_eq!(
            shape_text.as_deref(),
            Some("Strict Slide"),
            "Strict shape text must parse"
        );

        let image_path = out.iter().find_map(|e| match e {
            SlideElement::Picture(p) => Some(p.image_path.clone()),
            _ => None,
        });
        assert_eq!(
            image_path.as_deref(),
            Some("ppt/media/image1.png"),
            "Strict r:embed must resolve to the media part via attr_r"
        );
    }

    /// A `<p:graphicFrame>` whose `<a:graphicData uri="…">` is the *Strict*
    /// SmartArt diagram literal (`http://purl.oclc.org/ooxml/drawingml/
    /// diagram`, ECMA-376 Part 1 Strict `dml-diagram.xsd` targetNamespace) must
    /// still be recognized and routed through the cached `drawing1.xml`
    /// fallback — proving the `graphicData@uri` comparison itself (not just
    /// `attr_r`) accepts the Strict value.
    #[test]
    fn strict_graphicframe_diagram_uri_renders_smartart_fallback() {
        let rels = HashMap::new();
        let mut zip = zip_with(&[]);

        let dm_rid = "rIdData1";
        let mut smart = HashMap::new();
        smart.insert(
            dm_rid.to_string(),
            format!(
                r#"<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" {STRICT_NS}>
                  <p:spTree>
                    <p:sp>
                      <p:nvSpPr><p:cNvPr id="2" name="Node1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                      <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>
                        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                      <p:txBody><a:bodyPr/><a:p><a:r><a:t>SmartArt Node</a:t></a:r></a:p></p:txBody>
                    </p:sp>
                  </p:spTree>
                </dsp:drawing>"#
            ),
        );

        let xml = format!(
            r#"<p:spTree {STRICT_NS}>
                <p:graphicFrame>
                  <p:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></p:xfrm>
                  <a:graphic><a:graphicData uri="http://purl.oclc.org/ooxml/drawingml/diagram">
                    <dgm:relIds xmlns:dgm="http://purl.oclc.org/ooxml/drawingml/diagram" r:dm="{dm_rid}" r:lo="rIdLo1" r:qs="rIdQs1" r:cs="rIdCs1"/>
                  </a:graphicData></a:graphic>
                </p:graphicFrame>
              </p:spTree>"#
        );

        let out = run_with_smart(&xml, &mut zip, &rels, &smart);
        let smartart_text = out.iter().find_map(|e| match e {
            SlideElement::Shape(s) => s
                .text_body
                .as_ref()
                .and_then(|tb| tb.paragraphs.first())
                .and_then(|para| para.runs.first())
                .and_then(|r| match r {
                    TextRun::Text(t) => Some(t.text.clone()),
                    _ => None,
                }),
            _ => None,
        });
        assert_eq!(
            smartart_text.as_deref(),
            Some("SmartArt Node"),
            "Strict graphicData@uri for a diagram must still route to the cached drawing fallback"
        );
    }

    /// A `<p:graphicFrame>` whose `<a:graphicData uri="…">` is the *Strict* OLE
    /// literal (`http://purl.oclc.org/ooxml/presentationml/ole`, confirmed by
    /// ECMA-376 Part 1 Annex L.7.2.5 Strict example markup) must still surface
    /// the embedded object's preview `<p:pic>` as a picture element.
    #[test]
    fn strict_graphicframe_ole_uri_renders_preview_picture() {
        let mut rels = HashMap::new();
        rels.insert("rIdImg".to_string(), "../media/oleImage1.png".to_string());
        let mut zip = zip_with(&[("ppt/media/oleImage1.png", &tiny_png())]);

        let xml = format!(
            r#"<p:spTree {STRICT_NS}>
                <p:graphicFrame>
                  <p:xfrm><a:off x="1000000" y="2000000"/><a:ext cx="1828800" cy="914400"/></p:xfrm>
                  <a:graphic><a:graphicData uri="http://purl.oclc.org/ooxml/presentationml/ole">
                    <p:oleObj r:id="rIdOle" progId="Excel.Sheet.12"><p:embed/>
                      <p:pic>
                        <p:nvPicPr><p:cNvPr id="5" name="Object"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                        <p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                      </p:pic>
                    </p:oleObj>
                  </a:graphicData></a:graphic>
                </p:graphicFrame>
              </p:spTree>"#
        );

        let out = run(&xml, &mut zip, &rels);
        let SlideElement::Picture(p) = out
            .iter()
            .find(|e| matches!(e, SlideElement::Picture(_)))
            .expect("a Strict OLE graphicData@uri must still emit the preview picture")
        else {
            unreachable!()
        };
        assert_eq!((p.x, p.y), (1_000_000, 2_000_000));
        assert_eq!((p.width, p.height), (1_828_800, 914_400));
    }
}
