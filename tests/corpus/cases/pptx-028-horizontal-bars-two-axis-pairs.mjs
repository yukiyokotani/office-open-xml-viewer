import { COLOR } from '../lib/grid.mjs';
import { CHART_CT, mixedChart } from '../lib/chart.mjs';
import { A_SERIES } from '../lib/iso216.mjs';
import { field, header, pptxPackage, textBox } from '../lib/pptx.mjs';

const A = A_SERIES.slice(0, 4);
const outlined = (rgb) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln>`;
const AREA = A.map((_, i) => 100 / 2 ** i);
const cats = A.map(([name]) => name);

const OVERLAID = mixedChart({
  cats, horizontal: true,
  groups: [
    { kind: 'bar', series: [
      { name: 'Width mm', vals: A.map(([, width]) => width), paint: outlined(COLOR.paper) },
      { name: 'Height mm', vals: A.map(([, , height]) => height), paint: outlined(COLOR.paper) },
    ] },
    { kind: 'bar', secondary: true, series: [{ name: 'Area dm2 (top)', vals: AREA, paint: outlined(COLOR.accent) }] },
  ],
  primary: { max: 1200, majorUnit: 400 },
  secondary: { max: 120, majorUnit: 40 },
});
const FACING = mixedChart({
  cats, horizontal: true, facing: true,
  groups: [
    { kind: 'bar', series: [{ name: 'Width mm', vals: A.map(([, width]) => width), paint: outlined(COLOR.paper) }] },
    { kind: 'bar', secondary: true, series: [{ name: 'Area dm2 (top)', vals: AREA, paint: outlined(COLOR.accent) }] },
  ],
  primary: { max: 2400, majorUnit: 800 },
  secondary: { max: 240, majorUnit: 80 },
});

const frame = (id, name, box, rId) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>`
  + `<p:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></p:xfrm>`
  + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
  + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rId}"/></a:graphicData></a:graphic></p:graphicFrame>`;

export default {
  id: 'pptx-028',
  slug: 'horizontal-bars-two-axis-pairs',
  format: 'pptx',
  title: 'Horizontal bars on two axis pairs',
  covers: [
    'ppt/charts/chart1.xml|c:barDir@val=bar',
    'ppt/charts/chart1.xml|c:catAx>c:delete',
    'ppt/charts/chart1.xml|c:axPos@val=t',
    'ppt/charts/chart1.xml|c:crosses@val=max',
    'ppt/charts/chart2.xml|c:barDir@val=bar',
    'ppt/charts/chart2.xml|c:axPos@val=r',
    'ppt/charts/chart2.xml|c:orientation@val=maxMin',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-028',
      title: 'Horizontal bars on two axis pairs',
      verify: [
        'Verify: left, one cyan bar in front of two white bars for each size, read on the axis at the top (0 to 120);',
        'right, white bars grow from the left and cyan bars from the right, with the sizes named on both sides.',
      ],
    }),
    frame(3, 'Overlaid bars', field(1, 6, 2, 3), 'rId2'),
    frame(4, 'Facing bars', field(7, 12, 2, 3), 'rId3'),
    textBox(5, 'Caption', field(1, 6, 4, 4), [
      { style: 'caption', bold: true, text: 'ISO 216 A series: width, height and sheet area' },
      { style: 'caption', text: 'Two c:barChart with c:barDir bar; the area is on the second pair of axes.' },
      { style: 'caption', text: 'The second category axis is deleted, the second value axis crosses at max.' },
    ]),
    textBox(6, 'Caption', field(7, 12, 4, 4), [
      { style: 'caption', bold: true, text: 'ISO 216 A series: width, and sheet area' },
      { style: 'caption', text: 'The second value axis runs from right to left (c:orientation maxMin),' },
      { style: 'caption', text: 'so the second category axis stands at the right, at its zero.' },
    ]),
  ], {
    parts: { 'ppt/charts/chart1.xml': OVERLAID, 'ppt/charts/chart2.xml': FACING },
    rels: [['rId2', 'chart', '../charts/chart1.xml'], ['rId3', 'chart', '../charts/chart2.xml']],
    overrides: { 'ppt/charts/chart1.xml': CHART_CT, 'ppt/charts/chart2.xml': CHART_CT },
  }),
};
