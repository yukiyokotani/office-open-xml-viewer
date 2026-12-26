import { beforeAll, describe, expect, it } from 'vitest';
import { initParser, paintedDocument, withAdvances } from './test-support/painted-glyphs.test-support.js';

// WORD_INLINE_PICTURE_AUTO_LEADING for a drawing group and a chart.
beforeAll(() => initParser());

const GROUP = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const SHAPE = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

const inline = (heightPt: number, uri: string, graphic: string) => '<w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
  + `<wp:extent cx="1270000" cy="${heightPt * 12700}"/><wp:docPr id="1" name="Object"/>`
  + `<a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const group = (heightPt: number) => {
  const box = `<a:off x="0" y="0"/><a:ext cx="1270000" cy="${heightPt * 12700}"/>`;
  return inline(heightPt, GROUP, `<wpg:wgp xmlns:wpg="${GROUP}" xmlns:wps="${SHAPE}"><wpg:grpSpPr><a:xfrm>${box}`
    + `<a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="${heightPt * 12700}"/></a:xfrm></wpg:grpSpPr>`
    + `<wps:wsp><wps:spPr><a:xfrm>${box}</a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:bodyPr/></wps:wsp></wpg:wgp>`);
};
const chart = (heightPt: number) => inline(heightPt, CHART, `<c:chart xmlns:c="${CHART}" r:id="rIdC"/>`);

/** Height of the line of `object`, in a paragraph with `line` 240ths. */
async function lineHeight(object: string, line: number, after = '', mark = '', compatibilityMode = 15): Promise<number> {
  const { runs } = await withAdvances(() => 0.5, () => paintedDocument(
    `<w:p><w:pPr><w:spacing w:line="${line}" w:lineRule="auto"/>${mark}</w:pPr>${object}</w:p><w:p><w:r><w:t>x</w:t></w:r></w:p>${after}`, {
      eastAsianBoxEm: 1.5,
      compatibilityMode,
      parts: { 'word/charts/chart1.xml': `<c:chartSpace xmlns:c="${CHART}"><c:chart><c:plotArea><c:layout/><c:barChart>`
        + '<c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser>'
        + '<c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>' },
      relationships: '<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>',
      contentTypes: '<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
    }));
  return runs.find((run) => run.text === 'x')!.y - 72;
}

describe('automatic multiples and inline objects', () => {
  it('sizes the line of a thin group like the single line of its run, times the multiple', async () => {
    // The run is 20pt high: a line of 20pt in the stand-in's metrics.
    expect(await lineHeight(group(1), 240)).toBeCloseTo(20, 3);
    expect(await lineHeight(group(1), 480)).toBeCloseTo(40, 3);
  });

  it('takes the Latin face of its run in a document with East Asian text', async () => {
    const fonts = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="MS Mincho"/>';
    const object = group(1).replace('<w:rPr>', `<w:rPr>${fonts}`);
    expect(await lineHeight(object, 240, '<w:p><w:r><w:t>あ</w:t></w:r></w:p>')).toBeCloseTo(await lineHeight(object, 240), 3);
  });

  it('takes the paragraph mark, not the run, before mode 15', async () => {
    const mark = (halfPoints: number, hint = '') => `<w:rPr>${hint}<w:sz w:val="${halfPoints}"/></w:rPr>`;
    const at = (mode: number, halfPoints: number, hint?: string) =>
      lineHeight(group(1), 240, '<w:p><w:r><w:t>あ</w:t></w:r></w:p>', mark(halfPoints, hint), mode);
    expect(await at(14, 16)).toBeCloseTo(8, 3);
    expect(await at(14, 60)).toBeCloseTo(30, 3);
    expect(await at(14, 60, '<w:rFonts w:hint="eastAsia"/>')).toBeCloseTo(30, 3);
    expect(await at(15, 16)).toBeCloseTo(20, 3);
    expect(await at(15, 60)).toBeCloseTo(20, 3);
  });

  it('keeps the least line below one line of spacing', async () => {
    expect(await lineHeight(group(1), 192)).toBeCloseTo(16, 3);
  });

  it.each([['group', group], ['chart', chart]])('adds the leading of the text to a high %s, not its own height again', async (_name, object) => {
    const single = await lineHeight(object(200), 240);
    const double = await lineHeight(object(200), 480);
    expect(double - single).toBeGreaterThan(0);
    expect(double - single).toBeLessThan(30);
  });
});
