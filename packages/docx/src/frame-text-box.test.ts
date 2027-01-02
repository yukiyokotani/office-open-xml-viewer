// Text boxes anchored in framed paragraphs (§17.3.1.11 w:framePr), and in the
// other containers that lay out a text box's complete story.
import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { initParser, oracleMeasureContext, paintedDocument } from './test-support/painted-glyphs.test-support.js';

beforeAll(() => initParser());

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
  + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
  + 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
  + 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"';
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const paragraph = (runs: string, properties = '') => `<w:p ${NS}><w:pPr>${properties}</w:pPr>${runs}</w:p>`;

/** A 100pt by 40pt text box, 10pt right of its column and below its paragraph. */
const drawingBox = (content: string) => '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
  + 'relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
  + '<wp:positionH relativeFrom="column"><wp:posOffset>127000</wp:posOffset></wp:positionH>'
  + '<wp:positionV relativeFrom="paragraph"><wp:posOffset>127000</wp:posOffset></wp:positionV>'
  + '<wp:extent cx="1270000" cy="508000"/><wp:wrapNone/><wp:docPr id="7" name="Box"/><a:graphic>'
  + '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>'
  + '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="508000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>'
  + `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
const vmlBox = (content: string) => '<w:r><w:pict><v:shape id="s1" type="#_x0000_t202" style="width:100pt;height:40pt">'
  + `<v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
const boxes = { drawing: drawingBox, vml: vmlBox };

const frames = {
  text: '<w:framePr w:w="3000" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:x="1000" w:y="200"/>',
  page: '<w:framePr w:w="3000" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="1000" w:y="2000"/>',
  dropCap: '<w:framePr w:dropCap="drop" w:lines="2" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>',
};

const table = (content: string, properties = '') => `<w:tbl><w:tblPr>${properties}<w:tblW w:w="5000" w:type="dxa"/></w:tblPr>`
  + `<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;
const positioned = '<w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="1000" w:tblpY="300"/>';
type Case = Readonly<{ body: string; options?: Parameters<typeof paintedDocument>[1] }>;
const withPart = (body: string, name: string, root: string, content: string): Case => ({ body, options: {
  parts: { [`word/${name}.xml`]: `<w:${root} ${NS}>${content}</w:${root}>` },
  relationships: `<Relationship Id="rIdX" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${name}" Target="${name}.xml"/>`,
  contentTypes: `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml"/>`,
} });
const pageStory = (kind: 'header' | 'footer', root: string) => (content: string) => withPart(
  paragraph(text('tail')), kind, root, content + paragraph(text('end')));
const referenced = (kind: 'header' | 'footer', root: string) => (content: string): Case => {
  const made = pageStory(kind, root)(content);
  return { ...made, options: { ...made.options, section: `<w:${kind}Reference w:type="default" r:id="rIdX"/>` } };
};
const note = (kind: 'footnote' | 'endnote') => (content: string) => withPart(
  paragraph(`${text('a')}<w:r><w:${kind}Reference w:id="2"/></w:r>`), `${kind}s`, `${kind}s`, `<w:${kind} w:id="2">${content}</w:${kind}>`);

/** Where the framed paragraph stands, by name. */
const hosts: Readonly<Record<string, (content: string) => Case>> = {
  'the body': (content) => ({ body: content + paragraph(text('tail')) }),
  'a header': referenced('header', 'hdr'),
  'a footer': referenced('footer', 'ftr'),
  'a footnote': note('footnote'),
  'an endnote': note('endnote'),
  'a text box': (content) => ({ body: paragraph(drawingBox(content + paragraph(''))) + paragraph(text('tail')) }),
  'a text box of a frame': (content) => ({
    body: paragraph(text('first'), frames.text) + paragraph(drawingBox(content + paragraph('')), frames.text) + paragraph(text('tail')) }),
  'a table cell': (content) => ({ body: table(content + paragraph('')) + paragraph(text('tail')) }),
  'a positioned table': (content) => ({ body: table(content + paragraph(''), positioned) + paragraph(text('tail')) }),
  'a table of framed paragraphs': (content) => ({ body: table(content) + paragraph(text('tail')) }),
  'a table in a text box': (content) => ({
    body: paragraph(drawingBox(table(content + paragraph('')) + paragraph(''))) + paragraph(text('tail')) }),
  'a vertical section': (content) => ({ body: content + paragraph(text('tail')), options: { vertical: true } }),
};

describe('a text box anchored in a framed paragraph', () => {
  it.each(Object.keys(hosts))('of %s is laid out with its text', async (host) => {
    for (const frame of Object.values(frames)) for (const box of Object.values(boxes)) {
      const { body, options } = hosts[host]!(paragraph(text('lead') + box(paragraph(text('boxed'))), frame));
      const { layout, model } = await paintedDocument(body, options);
      const markup = layoutDocument(model, createLayoutServices(model, { measureContext: oracleMeasureContext() }),
        { currentDateMs: 0, showTrackedChanges: true });
      for (const each of [layout, markup]) {
        const words = JSON.stringify(each).match(/"text":"(?:lead|boxed)"/gu) ?? [];
        expect(new Set(words)).toEqual(new Set(['"text":"lead"', '"text":"boxed"']));
      }
    }
  });

  it.each(['the body', 'a header'])('moves with the frame (%s)', async (host) => {
    const placed = async (frame: string) => {
      const { body, options } = hosts[host]!(paragraph(text('Q') + drawingBox(paragraph(text('Z'))), frame));
      const { glyphs } = await paintedDocument(body, options);
      const top = (character: string) => glyphs.find((glyph) => glyph.character === character)!.box.top;
      return { lead: top('Q'), boxed: top('Z') };
    };
    const plain = await placed('');
    const framed = await placed(frames.page);
    expect(framed.lead).toBeCloseTo(100);
    expect(framed.boxed - framed.lead).toBeCloseTo(plain.boxed - plain.lead);
  });

  it('moves with the frame in a vertical section, where its top is the start of the line', async () => {
    const placed = async (frame: string) => {
      const { body, options } = hosts['a vertical section']!(paragraph(text('Q') + drawingBox(paragraph(text('Z'))), frame));
      const { glyphs } = await paintedDocument(body, options);
      const top = (character: string) => glyphs.find((glyph) => glyph.character === character)!.box.top;
      return { lead: top('Q'), boxed: top('Z') };
    };
    const plain = await placed('');
    expect(plain.lead).toBeCloseTo(72);
    for (const [frame, start] of [[frames.page, 50], [frames.text, 72 + 50]] as const) {
      const framed = await placed(frame);
      expect(framed.lead).toBeCloseTo(start);
      expect(framed.boxed - framed.lead).toBeCloseTo(plain.boxed - plain.lead);
    }
  });

  it('shows the number of each page in a header', async () => {
    const field = '<w:fldSimple w:instr="PAGE"><w:r><w:t>9</w:t></w:r></w:fldSimple>';
    const { body, options } = hosts['a header']!(paragraph(drawingBox(paragraph(`${text('p')}${field}`)), frames.text));
    const { layout } = await paintedDocument(`${body}${paragraph('<w:r><w:br w:type="page"/></w:r>')}${body}`, options);
    expect(layout.pages.map((page) => /"text":"p?(\d)"/u.exec(JSON.stringify(page))?.[1])).toEqual(['1', '2']);
  });
});
