import { COLOR, PPTX } from '../lib/grid.mjs';
import { CHART_CT, mixedChart } from '../lib/chart.mjs';
import { field, header, pptxPackage, solid, textBox, xfrm } from '../lib/pptx.mjs';
import { NS } from '../lib/xml.mjs';

// Slide 1: a legend moved by hand (c:legend/c:layout) beside the same chart
// with the automatic one; Office keeps the automatic plot area. Slide 2: text
// columns (a:bodyPr@numCol); PowerPoint fills a column to the foot of the box.
const CHART = {
  cats: ['A3', 'A4', 'A5'],
  groups: [{
    kind: 'bar',
    series: [
      { name: 'Height', vals: [420, 297, 210], paint: solid(COLOR.ink) },
      { name: 'Width', vals: [297, 210, 148], paint: solid(COLOR.accent) },
    ],
  }],
  primary: { max: 450, majorUnit: 150 },
};
const manual = (box) => '<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/>'
  + `${Object.entries(box).map(([name, value]) => `<c:${name} val="${value}"/>`).join('')}</c:manualLayout></c:layout>`;
const chart = (pos, box) => mixedChart(CHART)
  .replace('<c:legendPos val="b"/>', `<c:legendPos val="${pos}"/>${box ? manual(box) : ''}`);
const CHARTS = [
  { part: chart('t'), text: 'legendPos t, automatic' },
  { part: chart('t', { x: 0.25, y: 0.25, w: 0.625, h: 0.125 }), text: 'legendPos t, moved to y 0.25' },
  { part: chart('r'), text: 'legendPos r, automatic' },
  { part: chart('r', { x: 0.375, y: 0.125, w: 0.25, h: 0.25 }), text: 'legendPos r, moved to x 0.375' },
];
const span = (i) => [1 + 3 * (i % 4), 3 + 3 * (i % 4)];
const frame = (id, name, box, rId) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>`
  + `${xfrm(box).replaceAll('a:xfrm', 'p:xfrm')}<a:graphic><a:graphicData uri="${NS.c}">`
  + `<c:chart xmlns:c="${NS.c}" r:id="${rId}"/></a:graphicData></a:graphic></p:graphicFrame>`;

const column = (id, i, count, { attributes = '', first = PPTX.TYPE.caption.leading, before = 0, numCol = 2, vert } = {}) => {
  const box = field(...span(i), 2 + Math.floor(i / 4), 2 + Math.floor(i / 4));
  return textBox(id, `Columns ${i + 1}`, box,
    Array.from({ length: count }, (_, n) => ({ style: 'caption', text: `line ${n + 1}`, before: n ? before : 0 })),
    '', { numCol, spcCol: PPTX.GUTTER, vert })
    .replace(`spcPts val="${PPTX.TYPE.caption.leading}"`, `spcPts val="${first}"`)
    .replace(' anchor="t"', attributes.includes('anchor') ? ` ${attributes}` : `${attributes && ` ${attributes}`} anchor="t"`);
};

export default {
  id: 'pptx-036',
  slug: 'moved-legends-text-columns',
  format: 'pptx',
  title: 'Moved legends, text columns',
  covers: [
    'ppt/charts/chart2.xml|c:legend>c:layout',
    'ppt/charts/chart2.xml|c:legendPos@val=t',
    'ppt/charts/chart4.xml|c:legendPos@val=r',
    'ppt/slides/slide2.xml|a:bodyPr@numCol',
    'ppt/slides/slide2.xml|a:bodyPr@rtlCol',
    'ppt/slides/slide2.xml|a:bodyPr@vert=vert',
    'ppt/slides/slide2.xml|a:bodyPr@anchor=ctr',
    'ppt/slides/slide2.xml|a:bodyPr@anchor=b',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-036',
      title: 'Moved legends',
      verify: [
        'Verify: in each pair the columns and axis labels stand at the same place; only the legend',
        'moves, over the columns if need be.',
      ],
    }),
    ...CHARTS.map((_, i) => frame(3 + i, `Chart ${i + 1}`, field(...span(i), 2, 3), `rId${i + 2}`)),
    ...CHARTS.map(({ text }, i) => textBox(7 + i, `Caption ${i + 1}`, field(...span(i), 4, 4), [{ style: 'caption', text }])),
  ], {
    parts: Object.fromEntries(CHARTS.map(({ part }, i) => [`ppt/charts/chart${i + 1}.xml`, part])),
    rels: CHARTS.map((_, i) => [`rId${i + 2}`, 'chart', `../charts/chart${i + 1}.xml`]),
    overrides: Object.fromEntries(CHARTS.map((_, i) => [`ppt/charts/chart${i + 1}.xml`, CHART_CT])),
    slides: [[
      header({
        id: 'pptx-036',
        title: 'Text columns',
        verify: [
          'Verify: a column ends at the foot of its box, nine lines down, before the next one starts;',
          'only the boxes with twenty lines hold ten in each column.',
        ],
      }),
      column(3, 0, 12),
      column(4, 1, 12, { first: PPTX.TYPE.caption.leading + 100 }),
      column(5, 2, 8, { before: 1 }),
      column(6, 3, 12, { attributes: 'rtlCol="1"' }),
      column(7, 4, 20),
      column(8, 5, 20, { attributes: 'anchor="ctr"' }),
      column(9, 6, 12, { attributes: 'anchor="b"' }),
      column(10, 7, 20, { vert: 'vert' }),
      textBox(11, 'Caption', field(1, 12, 4, 4), [
        { style: 'caption', before: 1, text: 'Upper row: 12 lines; 12 lines, the first 1 pt taller, so that the ninth ends 1 pt below the box; 8 paragraphs with one line of space before; 12 lines, rtlCol.' },
        { style: 'caption', text: 'Lower row: 20 lines; 20 lines, anchor ctr; 12 lines, anchor b; 20 lines, vert, where a column holds seventeen.' },
      ]),
    ]],
  }),
};
