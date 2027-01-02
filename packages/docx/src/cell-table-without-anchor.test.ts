// Positioned tables of a cell that no regular paragraph follows (§17.4.57).
import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { initParser, oracleMeasureContext, paintedDocument } from './test-support/painted-glyphs.test-support.js';

beforeAll(() => initParser());

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
  + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml"';
const paragraph = (runs: string, properties = '') => `<w:p ${NS}><w:pPr>${properties}</w:pPr>${runs}</w:p>`;
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const table = (content: string, properties = '') => `<w:tbl ${NS}><w:tblPr>${properties}<w:tblW w:w="3000" w:type="dxa"/></w:tblPr>`
  + `<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;
const positions = {
  text: '<w:tblpPr w:vertAnchor="text" w:horzAnchor="text" w:tblpX="400" w:tblpY="600"/>',
  page: '<w:tblpPr w:vertAnchor="page" w:horzAnchor="page" w:tblpX="4000" w:tblpY="6000"/>',
};
const framed = (value: string) => paragraph(text(value), '<w:framePr w:w="1000" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>');
/** What follows the table in its cell. */
const endings = { nothing: '', 'a framed paragraph': framed('q'), 'another table': table(paragraph(text('z')), positions.page) };

const hosts: Readonly<Record<string, (cell: string) => { body: string; options?: Parameters<typeof paintedDocument>[1] }>> = {
  body: (cell) => ({ body: table(cell) + paragraph(text('tail')) }),
  'a positioned table': (cell) => ({ body: table(cell, positions.text) + paragraph(text('tail')) }),
  'a nested table': (cell) => ({ body: table(table(cell) + paragraph('')) + paragraph(text('tail')) }),
  'a text box': (cell) => ({ body: paragraph(`<w:r><w:pict><v:shape id="s" type="#_x0000_t202" style="width:200pt;height:200pt"><v:textbox>`
    + `<w:txbxContent>${table(cell)}${paragraph('')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`) }),
  'a header': (cell) => ({ body: paragraph(text('tail')), options: {
    section: '<w:headerReference w:type="default" r:id="rIdH"/>',
    parts: { 'word/header1.xml': `<w:hdr ${NS}>${table(cell)}${paragraph('')}</w:hdr>` },
    relationships: '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
    contentTypes: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
  } }),
};

describe('a positioned table of a cell without an anchor paragraph', () => {
  it.each(Object.keys(hosts))('stands in the flow of the cell in %s', async (host) => {
    for (const ending of Object.values(endings)) for (const position of Object.values(positions)) {
      const pages = async (properties: string) => {
        const { body, options } = hosts[host]!(paragraph(text('a')) + table(paragraph(text('inner')), properties) + ending);
        const { model, glyphs } = await paintedDocument(body, options);
        const services = createLayoutServices(model, { measureContext: oracleMeasureContext() });
        expect(layoutDocument(model, services, { currentDateMs: 0, showTrackedChanges: true }).pages).toHaveLength(1);
        return glyphs;
      };
      expect(await pages(position)).toEqual(await pages(''));
    }
  });

  it('keeps its position where a regular paragraph follows, framed ones between them too', async () => {
    const glyphs = async (properties: string) => (await paintedDocument(
      table(table(paragraph(text('inner')), properties) + framed('q') + paragraph(text('anchor'))) + paragraph(text('tail')))).glyphs;
    expect(await glyphs(positions.text)).not.toEqual(await glyphs(''));
  });
});
