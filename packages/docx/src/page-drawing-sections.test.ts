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
const drawing = (from: string, topPt: number, vertical = 'margin') => `<w:r><w:drawing><wp:anchor xmlns:wp="${ns}/wordprocessingDrawing" distT="0" distB="0" distL="63500" distR="63500" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
  + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${from}"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="${vertical}"><wp:posOffset>${topPt * 12700}</wp:posOffset></wp:positionV>`
  + `<wp:extent cx="1016000" cy="914400"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="9" name="s"/><a:graphic xmlns:a="${ns}/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">`
  + '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1016000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp>'
  + '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';

/** The left edges of each text line, by baseline. */
async function lines(body: string) {
  const { runs } = await paintedDocument(`${body}<w:p><w:r><w:t>n</w:t></w:r></w:p>`, { section: '<w:type w:val="continuous"/>' });
  const starts = new Map<number, number[]>();
  for (const { text, x, y } of runs) if (text.includes('w')) starts.set(y, [...starts.get(y) ?? [], Math.round(x)]);
  return { runs, starts: [...starts].sort(([a], [b]) => a - b).map(([, xs]) => xs.sort((a, b) => a - b)) };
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

  it.each([
    ['larger', 1440, 3400, [170]],
    ['smaller', 3400, 1440, [72, 255]],
  ])('is placed from the margins the page opens with: %s margins below', async (_, above, below, expected) => {
    const { starts } = await lines(words(0, 20) + ended(section(above))
      + words(100, 90) + words(190, 90, drawing('margin', 72)) + ended(section(below)));
    const beside = starts.slice(8, 11).map((xs) => xs.filter((x, index) => index === 0 || x === 255));
    expect(beside).toEqual([expected, expected, expected]);
  });

  // Not measured in Word.
  it.each(['paragraph', 'line'])('keeps the margins of its own section when placed from a %s', async (vertical) => {
    const { starts } = await lines(words(0, 20) + ended(section(1440))
      + words(100, 90) + words(190, 90, drawing('margin', 12, vertical)) + ended(section(3400)));
    expect(starts.filter(([x]) => x === 255).length).toBeGreaterThan(3);
  });

  it('takes the column of its own section', async () => {
    const { starts } = await lines(words(0, 20) + ended(section(3400))
      + words(100, 90) + words(190, 90, drawing('column', 72)) + ended(section(1440)));
    expect(starts.slice(8, 11).map(([x]) => x)).toEqual([157, 157, 157]);
  });
});
