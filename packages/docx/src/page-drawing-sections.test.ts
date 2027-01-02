import { beforeAll, describe, expect, it } from 'vitest';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

// word-page-anchor-region-registration: a continuous section that starts below
// other text on the page. Windows Word PDFs, mode 15.
beforeAll(() => initParser());

const words = (from: number, count: number, run = '') => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>${run}<w:r><w:t>${
  Array.from({ length: count }, (_, index) => `w${String(from + index).padStart(3, '0')}`).join(' ')}</w:t></w:r></w:p>`;
const section = (left: number, columns = 1) => '<w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/>'
  + `<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="${left}" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="${columns}" w:space="300"/>`;
const ended = (properties: string) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/><w:sectPr>${properties}</w:sectPr></w:pPr></w:p>`;
const ns = 'http://schemas.openxmlformats.org/drawingml/2006';
/** An 80 by 72pt shape at the left of `from`, `topPt` below the top margin. */
const drawing = (from: string, topPt: number, vertical = 'margin', size = '') => `<w:r><w:drawing><wp:anchor xmlns:wp="${ns}/wordprocessingDrawing" distT="0" distB="0" distL="63500" distR="63500" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
  + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${from}"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="${vertical}"><wp:posOffset>${topPt * 12700}</wp:posOffset></wp:positionV>`
  + `<wp:extent cx="1016000" cy="914400"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="9" name="s"/><a:graphic xmlns:a="${ns}/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">`
  + '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1016000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp>'
  + `</a:graphicData></a:graphic>${size}</wp:anchor></w:drawing></w:r>`;
const halfMargin = '<wp14:sizeRelH xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" relativeFrom="margin"><wp14:pctWidth>50000</wp14:pctWidth></wp14:sizeRelH>';

/** The left edges of each text line, by baseline. */
async function lines(body: string) {
  const { runs, layout } = await paintedDocument(`${body}<w:p><w:r><w:t>n</w:t></w:r></w:p>`, { section: '<w:type w:val="continuous"/>' });
  const starts = new Map<number, number[]>();
  for (const { text, x, y } of runs) if (text.includes('w')) starts.set(y, [...starts.get(y) ?? [], Math.round(x)]);
  return { runs, layout, starts: [...starts].sort(([a], [b]) => a - b).map(([, xs]) => xs.sort((a, b) => a - b)) };
}

describe('a page drawing anchored in a section that starts on the page', () => {
  it('is wrapped by the first column when its anchor stands in the second', async () => {
    const { runs, starts } = await lines(words(0, 20) + ended(section(1440))
      + words(100, 180) + words(280, 90, drawing('margin', 75)) + ended(section(1440, 2)));
    expect(runs.find(({ text }) => text.includes('w280'))!.x).toBeGreaterThan(310);
    expect(starts.filter(([x]) => x === 157)).toHaveLength(7);
  });

  it('is wrapped by the section above', async () => {
    const { starts } = await lines(words(0, 180) + ended(section(1440)) + words(200, 40, drawing('margin', 24)) + ended(section(1440)));
    expect(starts.map(([x]) => x).slice(0, 9)).toEqual([72, 72, 157, 157, 157, 157, 157, 157, 72]);
  });

  /** The line starts beside a drawing, without the words that follow there. */
  const beside = (starts: number[][], x: number) => starts.slice(9, 12).map((xs) => xs.filter((at, index) => index === 0 || at === x));

  it.each(['margin', 'page', 'paragraph', 'line'].flatMap((vertical) => [
    [vertical, 'larger', 1440, 3400, [170]],
    [vertical, 'smaller', 3400, 1440, [72, 255]],
  ] as const))('is placed from the margins the page opens with (positionV from the %s, %s margins below)', async (vertical, _, above, below, expected) => {
    const topPt = { margin: 72, page: 144 }[vertical] ?? 0;
    const { starts } = await lines(words(0, 20) + ended(section(above))
      + words(100, 90) + words(190, 90, drawing('margin', topPt, vertical)) + ended(section(below)));
    expect(beside(starts, 255)).toEqual([expected, expected, expected]);
  });

  // Half of 370 and of 468.
  it.each(['margin', 'paragraph'].flatMap((vertical) => [
    [vertical, 'larger', 1440, 3400, [262]],
    [vertical, 'smaller', 3400, 1440, [72, 409]],
  ] as const))('takes a width relative to the margins from its own section (positionV from the %s, %s margins below)', async (vertical, _, above, below, expected) => {
    const { starts } = await lines(words(0, 20) + ended(section(above))
      + words(100, 90) + words(190, 90, drawing('margin', vertical === 'margin' ? 72 : 0, vertical, halfMargin)) + ended(section(below)));
    expect(beside(starts, 409)).toEqual([expected, expected, expected]);
  });

  it('has that width for the section above too', async () => {
    const { starts } = await lines(words(0, 180) + ended(section(1440))
      + words(200, 40, drawing('margin', 24, 'margin', halfMargin)) + ended(section(3400)));
    expect(starts.slice(2, 8).map(([x]) => x)).toEqual([262, 262, 262, 262, 262, 262]);
  });

  it('lies where the text wraps when its anchor is in a frame', async () => {
    const frame = '<w:framePr w:w="2000" w:wrap="around" w:vAnchor="margin" w:hAnchor="margin" w:x="5000" w:y="9000"/>';
    const { starts, layout } = await lines(words(0, 20) + ended(section(3400)) + words(100, 90)
      + words(190, 5, drawing('margin', 72)).replace('<w:pPr>', `<w:pPr>${frame}`) + words(200, 90) + ended(section(1440)));
    const drawings = layout.pages[0]!.layers.body.flatMap((node) => node.kind === 'paragraph' ? node.drawings : []);
    expect(drawings.map(({ flowBounds }) => flowBounds.xPt)).toEqual([170]);
    expect(beside(starts, 255)).toEqual([[72, 255], [72, 255], [72, 255]]);
  });

  // word-later-anchor-earlier-line-wrap: six lines, and the drawing 72pt above
  // its anchor below them.
  it.each([
    ['a larger left margin', 3400, 'margin', 255], ['the same margins', 1440, 'margin', 157],
    ['the same margins, placed from the column', 1440, 'column', 157],
  ] as const)('is wrapped by the section above when its anchor places it there: %s', async (_, above, from, expected) => {
    const { starts, layout } = await lines(Array.from({ length: 6 }, (__, index) => words(index, 1)).join('') + ended(section(above))
      + words(100, 1, drawing(from, -84, 'paragraph')) + words(101, 1) + ended(section(1440)));
    const drawings = layout.pages[0]!.layers.body.flatMap((node) => node.kind === 'paragraph' ? node.drawings : []);
    expect(drawings.map(({ flowBounds }) => [flowBounds.xPt, flowBounds.yPt])).toEqual([[expected - 85, 72]]);
    expect(starts.map(([x]) => x)).toEqual([expected, expected, expected, expected, expected, expected, 72, 72]);
  });

  it.each([['margin', 1], ['page', 1], ['margin', 2]] as const)(
    'is wrapped by its own section when it is placed from the column and the %s (%d columns)', async (vertical, columns) => {
      const { starts } = await lines(words(0, 5) + ended(section(1440))
        + words(100, 30, drawing('column', vertical === 'page' ? 216 : 144, vertical)) + words(200, 400) + ended(section(1440, columns)));
      // 72pt of lines beside the drawing at the left edge.
      expect(starts.filter(([x]) => x === 157).length).toBeGreaterThanOrEqual(6);
      expect(starts.slice(13, 17).every(([x]) => x === 157)).toBe(true);
    });

  const columnBreak = '<w:r><w:br w:type="column"/></w:r>';
  it.each([0, 24])('is wrapped by the first column when it starts %dpt below its anchor in the second', async (topPt) => {
    const { runs, starts } = await lines(Array.from({ length: 12 }, (_, index) => words(index, 1)).join('')
      + words(100, 1, columnBreak + drawing('margin', topPt, 'paragraph')) + ended(section(1440, 2)));
    expect(runs.find(({ text }) => text.includes('w100'))!.x).toBeGreaterThan(310);
    expect(starts.slice(0, 12).filter(([x]) => x === 157)).toHaveLength(6);
  });

  it('balances the columns above again around it', async () => {
    const wide = drawing('margin', -120, 'paragraph').replace('<wp:posOffset>0<', `<wp:posOffset>${250 * 12700}<`).replaceAll('cy="914400"', `cy="${140 * 12700}"`);
    const { layout } = await lines(words(0, 56) + words(56, 56) + ended(section(1440, 2))
      + words(200, 10, wide) + words(210, 10) + ended(section(1440)));
    const ends = [0, 1].map((column) => Math.max(...layout.pages[0]!.layers.body.flatMap((node) => (
      node.kind === 'paragraph' && node.flowDomainId.endsWith(`253A0:column:${column}`) ? node.lines.map(({ bounds }) => bounds.yPt) : []))));
    // The balance without the drawing would give 204.
    expect(Math.max(...ends)).toBe(180);
  });

  it('is wrapped by the first column when it is placed from its anchor in the second', async () => {
    const { runs, starts } = await lines(words(0, 20) + ended(section(1440))
      + words(100, 180) + words(280, 90, drawing('margin', -24, 'paragraph')) + ended(section(1440, 2)));
    expect(runs.find(({ text }) => text.includes('w280'))!.x).toBeGreaterThan(310);
    expect(starts.filter(([x]) => x === 157).length).toBeGreaterThanOrEqual(6);
  });

  it('takes the column of its own section', async () => {
    const { starts } = await lines(words(0, 20) + ended(section(3400))
      + words(100, 90) + words(190, 90, drawing('column', 72)) + ended(section(1440)));
    expect(starts.slice(8, 11).map(([x]) => x)).toEqual([157, 157, 157]);
  });
});
