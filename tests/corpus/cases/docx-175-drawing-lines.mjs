import { COLOR, DOCX } from '../lib/grid.mjs';
import { CHART_CT, columnChart } from '../lib/chart.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS, wpsShape } from '../lib/drawing.mjs';
import { R_NS, W, WML, docxPackage, header, run } from '../lib/docx.mjs';
import { A_SERIES } from '../lib/iso216.mjs';
import { VML_NS, p } from '../lib/wml.mjs';
import { NS, XML_DECL } from '../lib/xml.mjs';

// Drawings and the lines of text beside them.
//   A. A floating VML shape whose w10:wrap names the frames of its position
//      and has no type (ECMA-376 Part 4 §19.3.2.6): the text runs under it.
//   B. An inline group (wpg:wgp) and C. an inline chart in lines of double
//      spacing. The multiple adds the leading of the text to the line, not
//      the height of the drawing once more.
//   D. The page total in a text box of the header. The cached result is 1.
const { LINE, HEADER_DIST, TYPE, colStart, emu, rowLine, span } = DOCX;
const pt = (twips) => twips / 20;
const WPG_NS = 'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"';
const W10_NS = 'xmlns:w10="urn:schemas-microsoft-com:office:word"';
const DOUBLE = `<w:spacing w:line="${2 * LINE}" w:lineRule="auto"/>`;
const SIZES = A_SERIES.slice(0, 5);

const BOX = '<w:r><w:pict><v:rect id="Rule" style="position:absolute;'
  + `margin-left:${pt(colStart(2))}pt;margin-top:0;width:${pt(span(2, 2))}pt;height:${pt(3 * LINE)}pt;z-index:-1;`
  + 'mso-position-horizontal-relative:margin;mso-position-vertical-relative:text" '
  + `filled="f" strokecolor="#${COLOR.accent}" strokeweight="1pt"><w10:wrap anchorx="margin"/></v:rect></w:pict></w:r>`;

const CX = emu(span(1, 2));
const GROUP_H = emu(3 * LINE);
const CHART_H = emu(9 * LINE);
const child = (id, x) => `<wps:wsp><wps:cNvPr id="${id}" name="Child ${id}"/><wps:cNvSpPr/>`
  + `<wps:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="${emu(span(1, 1))}" cy="${GROUP_H}"/></a:xfrm>`
  + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${COLOR.accent}"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp>`;
const inline = (id, name, cy, uri, graphic) => '<wp:inline distT="0" distB="0" distL="0" distR="0">'
  + `<wp:extent cx="${CX}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${name}"/><wp:cNvGraphicFramePr/>`
  + `<a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:inline>`;
const GROUP = `<w:r><mc:AlternateContent><mc:Choice Requires="wpg"><w:drawing>${inline(1, 'Group', GROUP_H, NS.wpg,
  `<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${CX}" cy="${GROUP_H}"/><a:chOff x="0" y="0"/><a:chExt cx="${CX}" cy="${GROUP_H}"/></a:xfrm></wpg:grpSpPr>`
  + `${child(2, 0)}${child(3, emu(colStart(2)))}</wpg:wgp>`)}</w:drawing></mc:Choice><mc:Fallback/></mc:AlternateContent></w:r>`;
const CHART = `<w:r><w:drawing>${inline(4, 'Chart', CHART_H, NS.c, `<c:chart xmlns:c="${NS.c}" r:id="rId3"/>`)}</w:drawing></w:r>`;

const TOTAL = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>'
  + '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
const HEADER = `${XML_DECL}<w:hdr ${[W, A_NS, WP_NS, WPS_NS, MC_NS].join(' ')}>${p('<w:pStyle w:val="Caption"/>', wpsShape({
  id: 10, x: emu(colStart(3)), y: 0, cx: emu(span(3, 4)), cy: emu(LINE),
  text: p('<w:pStyle w:val="Caption"/>', run('D. Pages in all: ') + TOTAL),
}))}</w:hdr>`;

const caption = (text, row) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], at: rowLine(row) });
const drawing = (content) => ({
  kind: 'raw', xml: p(DOUBLE, content) + p('', run('This line follows.')),
});

export default {
  id: 'docx-175',
  slug: 'drawing-lines',
  format: 'docx',
  title: 'Drawings and lines',
  covers: [
    'word/document.xml|w:pict>v:rect',
    'word/document.xml|a:graphicData>wpg:wgp',
    'word/document.xml|a:graphicData>c:chart',
    'word/header1.xml|w:txbxContent>w:p',
    'word/header1.xml|w:r>w:instrText',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-175',
      title: 'Drawings and lines',
      verify: [
        'Verify: A the text runs through the frame; B and C the',
        'line after a drawing follows it closely; D the box in',
        'the header says 2.',
      ],
    }),
    caption('A. A floating shape without a wrap type', 2),
    { kind: 'p', cols: [1, 3], height: 2, runs: [BOX, run('The frame in column 2 names its position frames in w10:wrap and '
      + 'gives no type. The lines keep the width of the paragraph and pass through the frame.')] },
    caption('B. A group in a line of double spacing', 3),
    drawing(GROUP),
    { kind: 'p', style: 'caption', bold: true, pageBreakBefore: true, lines: ['C. A chart in a line of double spacing'] },
    drawing(CHART),
  ], {
    ns: [R_NS, WP_NS, A_NS, WPS_NS, WPG_NS, MC_NS, ...VML_NS, W10_NS],
    firstSection: { refs: '<w:headerReference w:type="default" r:id="rId4"/>', headerDist: HEADER_DIST },
    parts: {
      'word/charts/chart1.xml': columnChart({
        seriesName: 'Height mm', cats: SIZES.map((s) => s[0]), vals: SIZES.map((s) => s[2]), max: 1200, majorUnit: 400, labelSz: TYPE.caption.sz * 50,
      }),
      'word/header1.xml': HEADER,
    },
    rels: [['rId3', 'chart', 'charts/chart1.xml'], ['rId4', 'header', 'header1.xml']],
    overrides: { 'word/charts/chart1.xml': CHART_CT, 'word/header1.xml': `${WML}.header+xml` },
  }),
};
