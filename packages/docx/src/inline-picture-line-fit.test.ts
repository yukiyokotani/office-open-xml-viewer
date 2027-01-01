import { beforeAll, describe, expect, it } from 'vitest';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

// WORD_INLINE_PICTURE_LINE_FIT: a picture fits its line in whole twips
// (635 EMU). The column is 468pt wide and the text before the picture 20pt.
beforeAll(() => initParser());

const EMU = 12700;

/** Whether a picture `overEmu` wider than the rest of the line stays on it. */
async function staysOnLine(overEmu: number, effectEmu = 0): Promise<boolean> {
  const cx = 448 * EMU + overEmu - effectEmu;
  const picture = '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
    + `<wp:extent cx="${cx}" cy="${10 * EMU}"/><wp:effectExtent l="0" t="0" r="${effectEmu}" b="0"/><wp:docPr id="1" name="P"/>`
    + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    + '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr>'
    + `<pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${10 * EMU}"/></a:xfrm>`
    + '<a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  const run = (text: string) => `<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r>`;
  const { runs } = await paintedDocument(
    `<w:p>${run('abcd')}${picture}</w:p><w:p>${run('x')}</w:p>`, {
      parts: { 'word/media/p.png': 'x' },
      relationships: '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>',
      contentTypes: '<Default Extension="png" ContentType="image/png"/>',
    });
  const top = (text: string) => runs.find((entry) => entry.text === text)!.y;
  return top('x') - top('abcd') < 15;
}

describe('the width of an inline picture at the end of a line', () => {
  it.each([[-700, true], [0, true], [100, true], [600, true], [700, false], [12700, false]])(
    'with %d EMU more than the room: stays %s', async (overEmu, stays) => {
      expect(await staysOnLine(overEmu)).toBe(stays);
      expect(await staysOnLine(overEmu, 63 * 635)).toBe(stays);
    });
});
