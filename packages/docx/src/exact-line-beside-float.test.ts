import { beforeAll, expect, it } from 'vitest';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

// WORD_EXACT_LINE_BASELINE: a wrapped drawing that narrows an exact line does
// not move the text in it.
beforeAll(() => initParser());

const box = (yPt: number) => '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
  + '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>2540000</wp:posOffset></wp:positionH>'
  + `<wp:positionV relativeFrom="page"><wp:posOffset>${yPt * 12700}</wp:posOffset></wp:positionV><wp:extent cx="762000" cy="101600"/>`
  + '<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="box"/>'
  + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
  + '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="762000" cy="101600"/></a:xfrm>'
  + '<a:prstGeom prst="rect"/></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';

it.each([[14, 400], [15, 400], [15, 20]])('keeps the baseline in mode %d with a line of %dpt', async (compatibilityMode, heightPt) => {
  const baseline = async (drawing: string) => {
    const { glyphs } = await paintedDocument(`<w:p><w:pPr><w:spacing w:line="${heightPt * 20}" w:lineRule="exact"/></w:pPr>`
      + `${drawing}<w:r><w:t>x</w:t></w:r></w:p>`, { compatibilityMode });
    return glyphs.find((glyph) => glyph.character === 'x')!.box;
  };
  const alone = await baseline('');
  expect(await baseline(box(72 + heightPt / 2 - 4))).toEqual(alone);
});
