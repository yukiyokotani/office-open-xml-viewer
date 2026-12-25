import { expect, it, vi } from 'vitest';
import { prepareSlideMath, renderTextBody } from './renderer.js';
import type { Paragraph, TextBody } from './types.js';

vi.mock('@silurus/ooxml-core', async (load) => ({
  ...await load<typeof import('@silurus/ooxml-core')>(),
  rasterizeMathSvg: async () => ({ source: {} }),
  tintMathRaster: () => ({}),
}));

it('keeps tall equations inside their own lines', async () => {
  // A 20 pt fraction: 40 px above the baseline and 30 px below it.
  const math = {
    loadMathJax: async () => {},
    mathMLToSvg: async () => ({ svg: '<svg/>', widthEm: 1, ascentEm: 2, descentEm: 1.5 }),
  };
  const equation = (): Paragraph => ({
    alignment: 'l', marL: 0, marR: 0, indent: 0,
    spaceBefore: null, spaceAfter: null, spaceLine: null, lvl: 0,
    bullet: { type: 'none' }, defFontSize: null, defColor: null,
    defBold: null, defItalic: null, defFontFamily: null, tabStops: [], eaLnBrk: true,
    runs: [{ type: 'math', nodes: [{ kind: 'run', text: 'x', style: 'italic' }], display: true, fontSize: 20 }],
  } as unknown as Paragraph);
  const body = {
    verticalAnchor: 't', paragraphs: [equation(), equation()], defaultFontSize: 20,
    defaultBold: null, defaultItalic: null, lIns: 0, rIns: 0, tIns: 0, bIns: 0,
    wrap: 'square', vert: 'horz', autoFit: 'none', numCol: 1, spcCol: 0,
  } as unknown as TextBody;
  await prepareSlideMath({ elements: [{ type: 'shape', textBody: body }] } as never, math as never);
  const boxes: number[][] = [];
  const context = new Proxy({
    canvas: { style: {} }, font: '20px serif',
    measureText: (text: string) => ({ width: text.length * 10, actualBoundingBoxAscent: 14, actualBoundingBoxDescent: 0 }),
    drawImage: (_image: unknown, _x: number, y: number, _w: number, h: number) => { boxes.push([y, y + h]); },
  } as Record<string, unknown>, {
    get: (target, key) => key in target ? target[key as string] : () => undefined,
  }) as unknown as CanvasRenderingContext2D;
  renderTextBody(context, body, 0, 0, 300, 300, 1 / 12700, null, 0, false, false, '#000000', undefined,
    { themeMajorFont: null, themeMinorFont: null, dpr: 1, math } as never);
  // PowerPoint keeps .15 em above the ink of each.
  expect(boxes.map((box) => box.map(Math.round))).toEqual([[3, 73], [76, 146]]);
});
