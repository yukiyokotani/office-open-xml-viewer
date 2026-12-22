import { COLOR } from '../lib/grid.mjs';
import { CHART_CT, mixedChart } from '../lib/chart.mjs';
import { A_SERIES, B_SERIES } from '../lib/iso216.mjs';
import { field, header, pptxPackage, textBox } from '../lib/pptx.mjs';

const N = 7;
const A = A_SERIES.slice(0, N);
const B = B_SERIES.slice(0, N);
const fill = (rgb) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
const rule = (rgb, w) => `<a:ln w="${w}">${fill(rgb)}</a:ln>`;
const outlined = (rgb) => `${fill(rgb)}${rule(COLOR.ink, 6350)}`;
const stroke = (dash = '') => `<a:ln w="28575" cap="flat">${fill(COLOR.ink)}${dash}<a:round/></a:ln>`;

// Written column, area, line: neither the file order nor the axis decides
// what covers what.
const MIX = mixedChart({
  cats: A.map(([name]) => name),
  groups: [
    { kind: 'bar', series: [{ name: 'Width mm', vals: A.map(([, width]) => width), paint: outlined(COLOR.paper) }] },
    { kind: 'area', series: [{ name: 'Height mm', vals: A.map(([, , height]) => height), paint: outlined(COLOR.accent) }] },
    { kind: 'line', secondary: true, series: [{ name: 'Area dm2 (right)', vals: A.map((_, i) => 100 / 2 ** i), paint: stroke() }] },
  ],
  primary: { max: 1200, majorUnit: 400 },
  secondary: { max: 120, majorUnit: 40 },
});
const STACKS = mixedChart({
  cats: A.map((_, i) => i),
  groups: [
    { kind: 'area', grouping: 'stacked', series: [
      { name: 'A width', vals: A.map(([, width]) => width), paint: outlined(COLOR.accent) },
      { name: 'A height', vals: A.map(([, , height]) => height), paint: outlined(COLOR.paper) },
    ] },
    { kind: 'line', grouping: 'stacked', series: [
      { name: 'B width', vals: B.map(([, width]) => width), paint: stroke('<a:prstDash val="sysDash"/>') },
      { name: 'B height', vals: B.map(([, , height]) => height), paint: stroke() },
    ] },
  ],
  primary: { max: 2500, majorUnit: 500 },
});

const frame = (id, name, box, rId) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>`
  + `<p:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></p:xfrm>`
  + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
  + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rId}"/></a:graphicData></a:graphic></p:graphicFrame>`;

export default {
  id: 'pptx-027',
  slug: 'area-column-line-chart',
  format: 'pptx',
  title: 'Area, column and line in one chart',
  covers: [
    'ppt/charts/chart1.xml|c:plotArea>c:barChart',
    'ppt/charts/chart1.xml|c:plotArea>c:areaChart',
    'ppt/charts/chart1.xml|c:plotArea>c:lineChart',
    'ppt/charts/chart1.xml|c:catAx>c:delete',
    'ppt/charts/chart1.xml|c:crosses@val=max',
    'ppt/charts/chart1.xml|c:axPos@val=r',
    'ppt/charts/chart2.xml|c:plotArea>c:areaChart',
    'ppt/charts/chart2.xml|c:areaChart>c:grouping',
    'ppt/charts/chart2.xml|c:lineChart>c:grouping',
    'ppt/charts/chart2.xml|c:grouping@val=stacked',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-027',
      title: 'Area, column and line in one chart',
      verify: [
        'Verify: left, white columns in front of a cyan area and a black line in front of both, on the right axis;',
        'right, two lines stacked by themselves over two stacked areas: A0 areas to 2030, B0 lines to 2414.',
      ],
    }),
    frame(3, 'Column, area, line', field(1, 6, 2, 3), 'rId2'),
    frame(4, 'Stacked area, stacked line', field(7, 12, 2, 3), 'rId3'),
    textBox(5, 'Caption', field(1, 6, 4, 4), [
      { style: 'caption', bold: true, text: 'ISO 216 A series: width, height and sheet area' },
      { style: 'caption', text: 'Written c:barChart, c:areaChart, c:lineChart.' },
      { style: 'caption', text: 'The line is on the secondary value axis (c:crosses max).' },
    ]),
    textBox(6, 'Caption', field(7, 12, 4, 4), [
      { style: 'caption', bold: true, text: 'ISO 216 sizes 0 to 6: width plus height in millimetres' },
      { style: 'caption', text: 'c:areaChart and c:lineChart, both c:grouping stacked, on one axis pair.' },
    ]),
  ], {
    parts: { 'ppt/charts/chart1.xml': MIX, 'ppt/charts/chart2.xml': STACKS },
    rels: [['rId2', 'chart', '../charts/chart1.xml'], ['rId3', 'chart', '../charts/chart2.xml']],
    overrides: { 'ppt/charts/chart1.xml': CHART_CT, 'ppt/charts/chart2.xml': CHART_CT },
  }),
};
