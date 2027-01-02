import { beforeAll, describe, expect, it } from 'vitest';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

beforeAll(() => initParser());

const drawing = (layoutInCell: 0 | 1, wrap: string, vertical: string) => '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
  + `distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="${layoutInCell}" allowOverlap="1"><wp:simplePos x="0" y="0"/>`
  + `<wp:positionH relativeFrom="margin"><wp:posOffset>254000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="${vertical}"><wp:posOffset>254000</wp:posOffset></wp:positionV>`
  + `<wp:extent cx="1016000" cy="914400"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${wrap}<wp:docPr id="1" name="d"/><wp:cNvGraphicFramePr/>`
  + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1016000" cy="914400"/></a:xfrm>'
  + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFCC00"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
const paragraph = (content: string) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>${content}</w:p>`;
const square = '<wp:wrapSquare wrapText="bothSides"/>';
const none = '<wp:wrapNone/>';

/** The drawing of the second cell, and the height of its row. */
async function inCell(layoutInCell: 0 | 1, wrap: string, vertical: string, compatibilityMode: number) {
  const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
  const cell = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraph(content)}</w:tc>`;
  const { layout } = await paintedDocument(paragraph(text('a'))
    + '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>'
    + `${cell(text('b'))}${cell(drawing(layoutInCell, wrap, vertical) + text('c'))}</w:tr></w:tbl>${paragraph(text('d'))}`, { compatibilityMode });
  const table = layout.pages[0]!.layers.body.find((node) => node.kind === 'table')!;
  const host = table.rows[0]!.cells[1]!.blocks[0]!.layout;
  const [shape] = host.kind === 'paragraph' ? host.drawings : [];
  return { rowPt: table.flowBounds.heightPt, box: shape!.flowBounds, inCell: shape!.anchorLayer?.layoutInCell === true };
}

// word-mode15-layout-in-cell-always: Windows Word PDFs of 42 such pairs.
describe('a drawing with layoutInCell off in a table cell', () => {
  it.each([
    ['square', square, 'paragraph', 92], ['square', square, 'margin', 92],
    ['none', none, 'paragraph', 12], ['none', none, 'margin', 12],
  ])('is laid out in the cell in mode 15 (wrap %s)', async (_, wrap, vertical, rowPt) => {
    const off = await inCell(0, wrap, vertical, 15);
    expect(off).toEqual(await inCell(1, wrap, vertical, 15));
    expect(off.rowPt).toBeCloseTo(rowPt, 5);
    expect(off.inCell).toBe(true);
  });

  it('is laid out from the page before mode 15', async () => {
    const off = await inCell(0, square, 'margin', 14);
    expect(off.inCell).toBe(false);
    expect(off.box).toMatchObject({ xPt: 92, yPt: 92 });
    expect(off.rowPt).toBeCloseTo(12, 5);
  });
});
