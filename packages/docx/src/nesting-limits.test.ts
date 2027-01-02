// The WASM build's stack (1 MiB) holds the deepest nesting that the parser
// admits (depth.rs MAX_PARSE_DEPTH); native tests have a larger one.
import { beforeAll, describe, expect, it } from 'vitest';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

beforeAll(() => initParser());

const NS = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
  + 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
type Wrap = (content: string) => string;
const table: Wrap = (content) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>${content}<w:p/></w:tc></w:tr></w:tbl>`;
const textBox: Wrap = (content) => `<w:p ${NS}><w:r><w:drawing><wp:inline><wp:extent cx="2540000" cy="1270000"/><wp:docPr id="1" name="a"/>`
  + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr>'
  + '<a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr>'
  + `<wps:txbx><w:txbxContent>${content}<w:p/></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
const smartTag: Wrap = (content) => `<w:smartTag w:element="a">${content}</w:smartTag>`;
const nest = (levels: number, wrap: Wrap, content: string) => Array.from({ length: levels }).reduce<string>(wrap, content);
/** A paragraph that nests its content as deep as it may. */
const innermost = `<w:p>${nest(64, smartTag, '<w:r><w:t>innermost</w:t></w:r>')}</w:p>`;

describe('the deepest nesting of a document', () => {
  it.each([
    ['tables', table, 33],
    ['text boxes', textBox, 8],
    ['text boxes in tables', (content: string) => table(textBox(content)), 6],
  ] as const)('opens %s up to the limit and reports the limit past it', async (_, wrap, levels) => {
    const { model } = await paintedDocument(nest(levels, wrap, innermost));
    expect(JSON.stringify(model)).toContain('innermost');
    await expect(paintedDocument(nest(levels + 1, wrap, innermost))).rejects.toThrow(/OOXML_RESOURCE_LIMIT.*"metric":"depth","limit":64,"observed":65/);
  });
});
