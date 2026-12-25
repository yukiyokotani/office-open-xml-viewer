import { expect, it, vi } from 'vitest';
import { prepareSlideMath, renderTextBody } from './renderer.js';
import type { Paragraph, TextBody } from './types.js';

vi.mock('@silurus/ooxml-core', async (load) => ({
  ...await load<typeof import('@silurus/ooxml-core')>(),
  rasterizeMathSvg: async () => ({ source: {} }),
  tintMathRaster: () => ({}),
}));

/** Draw paragraphs of one equation each in a 300 px box; the boxes [x, top, bottom] of the equations. */
async function drawEquations(...paragraphs: object[]): Promise<number[][]> {
  // A 20 pt fraction: 40 px above the baseline and 30 px below it.
  const math = {
    loadMathJax: async () => {},
    mathMLToSvg: async () => ({ svg: '<svg/>', widthEm: 1, ascentEm: 2, descentEm: 1.5 }),
  };
  const equation = (extra: object): Paragraph => ({
    alignment: 'l', marL: 0, marR: 0, indent: 0,
    spaceBefore: null, spaceAfter: null, spaceLine: null, lvl: 0,
    bullet: { type: 'none' }, defFontSize: null, defColor: null,
    defBold: null, defItalic: null, defFontFamily: null, tabStops: [], eaLnBrk: true,
    runs: [{ type: 'math', nodes: [{ kind: 'run', text: 'x', style: 'italic' }], display: true, fontSize: 20, ...extra }],
    ...extra,
  } as unknown as Paragraph);
  const body = {
    verticalAnchor: 't', paragraphs: paragraphs.map(equation), defaultFontSize: 20,
    defaultBold: null, defaultItalic: null, lIns: 0, rIns: 0, tIns: 0, bIns: 0,
    wrap: 'square', vert: 'horz', autoFit: 'none', numCol: 1, spcCol: 0,
  } as unknown as TextBody;
  await prepareSlideMath({ elements: [{ type: 'shape', textBody: body }] } as never, math as never);
  const boxes: number[][] = [];
  const context = new Proxy({
    canvas: { style: {} }, font: '20px serif',
    measureText: (text: string) => ({ width: text.length * 10, actualBoundingBoxAscent: 14, actualBoundingBoxDescent: 0 }),
    drawImage: (_image: unknown, x: number, y: number, _w: number, h: number) => { boxes.push([x, y, y + h].map(Math.round)); },
  } as Record<string, unknown>, {
    get: (target, key) => key in target ? target[key as string] : () => undefined,
  }) as unknown as CanvasRenderingContext2D;
  renderTextBody(context, body, 0, 0, 300, 300, 1 / 12700, null, 0, false, false, '#000000', undefined,
    { themeMajorFont: null, themeMinorFont: null, dpr: 1, math } as never);
  return boxes;
}

it('keeps tall equations inside their own lines, with the leading of the math font', async () => {
  const boxes = await drawEquations({}, {});
  expect(boxes.map((box) => box.slice(1))).toEqual([[3, 73], [76, 146]]);
});

it('centres a display equation unless m:jc says otherwise', async () => {
  // 20 px wide; a margin of 40 px counts once, and keeps the equation out.
  const margin = { marL: 40 * 12700 };
  const starts = async (...paragraphs: object[]) => (await drawEquations(...paragraphs)).map(([x]) => x);
  expect(await starts({}, { alignment: 'r' }, { __jc: 'left' }, { __jc: 'right', alignment: 'l' }))
    .toEqual([140, 140, 0, 280]);
  expect(await starts(margin, { ...margin, __jc: 'left' }, { ...margin, __jc: 'right' }, { marL: 250 * 12700 }))
    .toEqual([120, 40, 240, 250]);
  // An equation in a line of text follows the paragraph.
  expect(await starts({ display: false })).toEqual([0]);
});

it('draws the equations of one m:oMathPara on lines that start together', async () => {
  // 20 and 40 px wide.
  const lines = async (extra: object, paragraph: object = {}) => {
    const run = { type: 'math', nodes: [{ kind: 'run', text: 'x', style: 'italic' }], display: true, ...extra };
    const boxes = await drawEquations({
      ...paragraph, runs: [{ ...run, fontSize: 20 }, { ...run, fontSize: 40, nodes: [...run.nodes], __continues: true }],
    });
    expect(boxes[1][1]).toBeGreaterThan(boxes[0][2]);
    return boxes.map(([x]) => x);
  };
  expect(await lines({})).toEqual([130, 130]);
  expect(await lines({ __jc: 'centerGroup' }, { alignment: 'ctr' })).toEqual([130, 130]);
  expect(await lines({ __jc: 'center' })).toEqual([140, 130]);
  expect(await lines({ __jc: 'right' })).toEqual([280, 260]);
});

it('puts the letter spacing of a text before the equation after it, not at the line end', async () => {
  // Three glyphs of 10 px with 5 px after each, then 20 px, in 300 px.
  const runs = [
    { type: 'text', text: 'abc', fontSize: 20, letterSpacing: 5 },
    { type: 'math', nodes: [{ kind: 'run', text: 'x', style: 'italic' }], display: false, fontSize: 20 },
  ];
  const starts = async (alignment: string) => (await drawEquations({ alignment, runs })).map(([x]) => x);
  expect(await starts('l')).toEqual([45]);
  expect(await starts('ctr')).toEqual([(300 - 65) / 2 + 45].map(Math.round));
  expect(await starts('r')).toEqual([280]);
});

it('aligns the equation beside a list marker like text, and the later ones as displays', async () => {
  // Two equations of 20 px, text from 40 px on, the marker at the edge.
  const run = { type: 'math', nodes: [{ kind: 'run', text: 'x', style: 'italic' }], display: true, fontSize: 20 };
  const starts = async (alignment: string, jc?: string) => (await drawEquations({
    alignment, marL: 40 * 12700, indent: -40 * 12700, bullet: { type: 'char', char: '•' },
    runs: [{ ...run, __jc: jc }, { ...run, nodes: [...run.nodes], __jc: jc, __continues: true }],
  })).map(([x]) => x);
  // The later line loses no margin, for the first one starts at the edge.
  expect(await starts('l')).toEqual([40, 140]);
  expect(await starts('ctr')).toEqual([160, 140]);
  expect(await starts('ctr', 'center')).toEqual([160, 140]);
  expect(await starts('r', 'left')).toEqual([280, 40]);
  expect(await starts('ctr', 'right')).toEqual([160, 280]);
});

it('centres an equation like text only for algn="ctr" with m:jc="center"', async () => {
  const centred = { alignment: 'ctr', marL: 40 * 12700 };
  const boxes = await drawEquations(centred, { ...centred, __jc: 'centerGroup' }, { ...centred, __jc: 'center' });
  expect(boxes.map(([x]) => x)).toEqual([120, 120, 160]);
});
