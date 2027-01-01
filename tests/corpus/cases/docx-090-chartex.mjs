import { COLOR, DOCX } from '../lib/grid.mjs';
import {
  CHARTEX_CT, CHARTEX_NS, CHARTEX_REL, axes, chartExPart, chartExStyleParts, dim, fill, line, seriesText, spPr, txPr, uniqueId,
} from '../lib/chartex.mjs';
import { A_NS, PIC_NS, WP_NS, pictureGraphic } from '../lib/drawing.mjs';
import { MC_NS } from '../lib/drawing.mjs';
import { R_NS, docxPackage, header, run } from '../lib/docx.mjs';
import { A_SERIES } from '../lib/iso216.mjs';
import { png } from '../lib/png.mjs';

// Chart extensions in a Word document. Word writes a chartEx drawing inside
// mc:AlternateContent: the Choice requires the layout's namespace (cx2 for
// funnel, cx1 for treemap) and the Fallback is a picture.
//   A. Funnel, inline (cx2), columns 1-2 of row 2.
//   B. Treemap, anchored to the margin (cx1), columns 3-4 of row 2.
// A region map (cx4) is left out: Word needs online geodata for it and shows a
// banner asking for map data instead of a map.
// The fallback pictures are a framed square with a solid cyan block, so a
// consumer that shows a fallback is obvious. Data are literal (no workbook).
const at = DOCX.rowLine;
const { emu, span, colStart, lineTop, LINE } = DOCX;
const CAP = DOCX.TYPE.caption.sz / 2;
const TEXT = DOCX.TYPE.text.sz / 2;
const SIZE = { cx: emu(span(1, 2)), cy: emu(9 * LINE) };
const REQ = {
  cx2: 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex',
  cx1: 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex',
};
const fallbackPng = png(64, 64, [COLOR.paper, COLOR.ink, COLOR.accent], [
  [0, 0, 64, 2, 1], [0, 62, 64, 2, 1], [0, 0, 2, 64, 1], [62, 0, 2, 64, 1], [16, 16, 32, 32, 2],
]);

const chartFrame = (id, name, rId) => '<a:graphic><a:graphicData uri="' + CHARTEX_NS + '">'
  + `<cx:chart xmlns:cx="${CHARTEX_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rId}"/>`
  + '</a:graphicData></a:graphic>';
const choice = (requires, drawing) => `<mc:Choice xmlns:${requires}="${REQ[requires]}" Requires="${requires}">${drawing}</mc:Choice>`;
const fallback = (drawing) => `<mc:Fallback>${drawing}</mc:Fallback>`;
const inline = (id, name, graphic) => '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
  + `<wp:extent cx="${SIZE.cx}" cy="${SIZE.cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${name}"/><wp:cNvGraphicFramePr/>${graphic}</wp:inline></w:drawing>`;
const anchored = (id, name, graphic) => '<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
  + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>${emu(colStart(3))}</wp:posOffset></wp:positionH>`
  + `<wp:positionV relativeFrom="margin"><wp:posOffset>${emu(lineTop(at(2)))}</wp:posOffset></wp:positionV>`
  + `<wp:extent cx="${SIZE.cx}" cy="${SIZE.cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="${name}"/><wp:cNvGraphicFramePr/>${graphic}</wp:anchor></w:drawing>`;
const picture = (id, name) => pictureGraphic(id, name, 'rId8', SIZE.cx, SIZE.cy);

const FUNNEL = inline(1, 'Funnel chart', chartFrame(1, 'Funnel chart', 'rId4'));
const FUNNEL_RUN = `<w:r><mc:AlternateContent>${choice('cx2', FUNNEL)}${fallback(inline(1, 'Funnel chart', picture(11, 'Funnel fallback')))}</mc:AlternateContent></w:r>`;
const MAP = anchored(2, 'Treemap', chartFrame(2, 'Treemap', 'rId5'));
const MAP_RUN = `<w:r><mc:AlternateContent>${choice('cx1', MAP)}${fallback(anchored(2, 'Treemap', picture(12, 'Treemap fallback')))}</mc:AlternateContent></w:r>`;

const LABELS = `<cx:dataLabels pos="ctr">${txPr(CAP)}<cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels>`;
const ROWS = A_SERIES.slice(0, 7);
const funnel = chartExPart({
  data: [[0, dim('str', 'cat', { levels: [ROWS.map(([k]) => k)] }) + dim('num', 'val', { levels: [ROWS.map(([, w]) => w)], formatCode: 'General' })]],
  titleText: 'ISO 216 A widths', titlePt: TEXT, textPt: CAP,
  plot: `<cx:series layoutId="funnel" uniqueId="${uniqueId(1)}">${seriesText('Sheet1!$C$1', 'Width mm')}${spPr(fill(COLOR.accent))}${LABELS}<cx:dataId val="0"/></cx:series>`,
  axesXml: axes({ cat: { gapWidth: 0.25 } }),
});
const MONTHS = [['January', 31], ['February', 28], ['March', 31], ['April', 30], ['May', 31], ['June', 30],
  ['July', 31], ['August', 31], ['September', 30], ['October', 31], ['November', 30], ['December', 31]];
const treemap = chartExPart({
  data: [[0, dim('str', 'cat', { levels: [MONTHS.map(([m]) => m), MONTHS.map((_, i) => `Q${Math.floor(i / 3) + 1}`)] })
    + dim('num', 'size', { levels: [MONTHS.map(([, d]) => d)], formatCode: 'General' })]],
  titleText: 'Days by quarter and month', titlePt: TEXT, textPt: CAP,
  plot: `<cx:series layoutId="treemap" uniqueId="${uniqueId(2)}">${seriesText('Sheet1!$D$1', 'Days')}`
    + `${spPr(fill(COLOR.accent) + line(COLOR.paper, 12700))}`
    + `<cx:dataLabels pos="inEnd">${txPr(CAP)}<cx:visibility seriesName="0" categoryName="1" value="1"/><cx:separator>, </cx:separator></cx:dataLabels>`
    + '<cx:dataId val="0"/><cx:layoutPr><cx:parentLabelLayout val="banner"/></cx:layoutPr></cx:series>',
});
const s1 = chartExStyleParts('word/charts', 1);
const s2 = chartExStyleParts('word/charts', 2);

export default {
  id: 'docx-090',
  slug: 'chartex',
  format: 'docx',
  title: 'Chart extensions in Word',
  covers: [
    'word/document.xml|w:r>mc:AlternateContent',
    'word/document.xml|mc:AlternateContent>mc:Choice',
    'word/document.xml|mc:AlternateContent>mc:Fallback',
    'word/document.xml|a:graphicData>cx:chart',
    'word/document.xml|wp:inline>a:graphic',
    'word/document.xml|wp:anchor>a:graphic',
    'word/document.xml|a:graphicData>pic:pic',
    'word/charts/chartEx1.xml|cx:series@layoutId=funnel',
    'word/charts/chartEx1.xml|cx:numDim>cx:lvl',
    'word/charts/chartEx2.xml|cx:series@layoutId=treemap',
    'word/charts/chartEx2.xml|cx:numDim@type=size',
    'word/charts/chartEx2.xml|cx:layoutPr>cx:parentLabelLayout',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-090',
      title: 'Chart extensions in Word',
      verify: [
        'Verify: row 2 holds a funnel of seven cyan bars (columns',
        '1-2, inline) and a treemap of 12 month tiles in 4 quarter',
        'groups (columns 3-4, anchored). No framed fallback square.',
      ],
    }),
    { kind: 'p', at: at(2), lineAuto: true, height: 9, runs: [FUNNEL_RUN, MAP_RUN] },
    {
      kind: 'p', at: at(3), style: 'caption', cols: [1, 2], height: 5,
      runs: [run('Charts in WordprocessingML (cx2, cx1). ', '<w:b/>'), run('Each drawing sits in mc:AlternateContent: the Choice '
        + 'requires cx2 (funnel) or cx1 (treemap) and holds a cx:chart related to word/charts/chartEx1.xml or chartEx2.xml; '
        + 'the Fallback is a framed picture. Data are literal; the treemap groups months by quarter.')],
    },
  ], {
    ns: [R_NS, WP_NS, A_NS, PIC_NS, MC_NS],
    parts: {
      'word/charts/chartEx1.xml': funnel,
      'word/charts/chartEx2.xml': treemap,
      ...s1.parts,
      ...s2.parts,
      'word/media/image1.png': fallbackPng,
    },
    rels: [['rId4', CHARTEX_REL, 'charts/chartEx1.xml'], ['rId5', CHARTEX_REL, 'charts/chartEx2.xml'], ['rId8', 'image', 'media/image1.png']],
    overrides: { 'word/charts/chartEx1.xml': CHARTEX_CT, 'word/charts/chartEx2.xml': CHARTEX_CT, ...s1.overrides, ...s2.overrides },
    defaults: { png: 'image/png' },
  }),
};
