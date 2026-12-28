import { beforeAll, describe, expect, it } from 'vitest';
import { textRunsForPage } from './text-run-projection.js';
import { initParser, paintedDocument, withAdvances } from './test-support/painted-glyphs.test-support.js';

beforeAll(() => initParser());

const field = (name: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> ${name} </w:instrText></w:r>`
  + '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>0</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';

const box = (content: string) => '<w:p><w:r><w:drawing>'
  + '<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" '
  + 'simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
  + '<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>'
  + '<wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>'
  + '<wp:extent cx="2540000" cy="635000"/><wp:wrapNone/><wp:docPr id="1" name="Box"/>'
  + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
  + '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
  + '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:xfrm><a:off x="0" y="0"/>'
  + '<a:ext cx="2540000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr>'
  + `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`;

const TOTALS = `<w:p>${field('PAGE')}<w:r><w:t>/</w:t></w:r>${field('NUMPAGES')}</w:p>`;
const BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';

const painted = (body: string, footer?: string) => withAdvances(() => 0.5, () => paintedDocument(body, footer === undefined ? {} : {
  section: '<w:footerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="default" r:id="rIdF"/>',
  parts: { 'word/footer1.xml': `<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${footer}</w:ftr>` },
  relationships: '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
  contentTypes: '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>',
}));

describe('page fields in a text box', () => {
  it.each([
    ['of a footer', () => painted(`<w:p/>${BREAK}${BREAK}<w:p/>`, box(TOTALS)), '1/32/33/3'],
    ['in a table of a footer text box', () => painted(`<w:p/>${BREAK}<w:p/>`,
      box(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p>${field('NUMPAGES')}</w:p></w:tc></w:tr></w:tbl><w:p/>`)), '22'],
    ['of the body of a section with its own numbers', () => withAdvances(() => 0.5, () => paintedDocument(
      `<w:p/>${BREAK}${box(`<w:p>${field('PAGE')}</w:p>`)}`, { section: '<w:pgNumType w:fmt="upperRoman" w:start="7"/>' })), 'VIII'],
    ['of the body', () => painted(`<w:p/>${BREAK}${box(TOTALS)}${BREAK}<w:p/>`), '2/3'],
  ])('%s show the page and the number of pages', async (_name, paint, expected) => {
    const { layout } = await paint();
    expect(layout.pages.flatMap((_page, index) => textRunsForPage(layout, index, { scale: 1 }))
      .map((run) => run.text).join('')).toBe(expected);
  });
});
