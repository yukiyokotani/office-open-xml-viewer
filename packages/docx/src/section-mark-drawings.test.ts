import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// WORD_SECTION_MARK_DRAWINGS_JOIN_NEXT: lines of 20pt from the page top at 20pt.

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const context = {
  font: '10px serif', letterSpacing: '0px', fontKerning: 'none',
  measureText: (text: string) => ({
    width: text.length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
  }),
} as unknown as CanvasRenderingContext2D;

const para = (content: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${content}</w:p>`;
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const section = (type: string) => `<w:sectPr><w:type w:val="${type}"/><w:pgSz w:w="6000" w:h="6000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;
const box = (wrap = '<wp:wrapNone/>') => `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
  <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>1270000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
  <wp:extent cx="635000" cy="381000"/>${wrap}<wp:docPr id="1" name="box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/>
  <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="381000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;

/** The tops of the text line after the section mark and of the drawing. */
function tops(mode: number, mark: string, { type = 'nextPage', next = 'continuous', before = para(run('before')), pPr = '', after = para(run('after')) } = {}) {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="t" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/><Relationship Id="f" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>'],
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>
      ${before}${para(mark, pPr + section(type))}${after}${section(next)}</w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`],
    ['word/footnotes.xml', `<w:footnotes xmlns:w="${w}"><w:footnote w:id="1">${para(run('note'))}</w:footnote></w:footnotes>`],
    ['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`],
  ]);
  const { document } = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes))));
  const { pages } = layoutDocument(document, createLayoutServices(document, { measureContext: context }), { currentDateMs: 0 });
  const paragraphs = pages.at(-1)!.layers.body.filter((node) => node.kind === 'paragraph');
  const drawings = pages.flatMap((page) => page.layers.body).flatMap((node) => node.kind === 'paragraph' ? node.drawings : []);
  return { pages: pages.length, drawingPage: pages.findIndex((page) => page.layers.body.some((node) => node.kind === 'paragraph' && node.drawings.length > 0)) + 1, after: paragraphs.at(-1)!.lines[0]!.bounds.yPt, drawing: drawings[0]?.inkBounds.yPt };
}

it.each([
  [14, 'wrapNone', '<wp:wrapNone/>', 40],
  [14, 'wrapTopAndBottom', '<wp:wrapTopAndBottom/>', 70],
  [15, 'wrapNone', '<wp:wrapNone/>', 60],
])('mode %s: places the next section after a mark that holds a %s drawing', (mode, _name, wrap, after) => {
  expect(tops(mode, box(wrap))).toMatchObject({ pages: 1, after, drawing: 40 });
});

it('drops the spacing of such a mark', () => {
  expect(tops(14, box(), { pPr: '<w:spacing w:before="400" w:after="200" w:line="400" w:lineRule="exact"/>' }).after).toBe(40);
});

it('keeps the line of a mark with text, after a page break and before a new page', () => {
  expect(tops(14, box() + run(' ')).after).toBe(60);
  expect(tops(14, box(), { before: para('<w:r><w:br w:type="page"/></w:r>') })).toMatchObject({ pages: 2, after: 40, drawing: 20 });
  expect(tops(14, box(), { next: 'nextPage' })).toMatchObject({ pages: 2, after: 20, drawing: 40 });
});

it.each([
  ['folds the space after of the mark into the space before of the next section', 200, 400, 50],
  ['drops a space before that is smaller', 400, 200, 40],
])('%s', (_name, after, before, top) => {
  const spacing = (value: string) => `<w:spacing ${value} w:line="400" w:lineRule="exact"/>`;
  expect(tops(14, box(), {
    pPr: spacing(`w:after="${after}"`), after: para(run('after'), spacing(`w:before="${before}"`)),
  }).after).toBe(top);
});

const VANISH = '<w:rPr><w:vanish/></w:rPr>';
it.each([
  [14, 'stays past the text', '', undefined, { drawingPage: 1, drawing: 280 }],
  [14, 'moves on with square wrap', '', '<wp:wrapSquare wrapText="bothSides"/>', { drawingPage: 2, drawing: 20 }],
  [14, 'moves on with a hidden mark', VANISH, undefined, { drawingPage: 2, drawing: 20 }],
  [15, 'moves on with a hidden mark', VANISH, undefined, { drawingPage: 2, drawing: 20 }],
])('mode %s: a drawing at the mark of a full page %s', (mode, _name, pPr, wrap, expected) => {
  expect(tops(mode, box(wrap), { pPr, before: para(run('before')).repeat(13) })).toMatchObject({ pages: 2, after: 20, ...expected });
});

it('leaves such a mark among the notes that the space before it reaches', () => {
  const spacing = (value: string) => `<w:spacing ${value} w:line="400" w:lineRule="exact"/>`;
  const continuous = (columns: string) => section('continuous')
    .replace('w:bottom="400"', 'w:bottom="600"').replace('</w:sectPr>', `${columns}</w:sectPr>`);
  const before = para(run('x')).repeat(8) + para(run('x'), continuous(''))
    + para(run('x'), spacing('w:after="200"')) + para(run('x'))
    + para('<w:r><w:footnoteReference w:id="1"/></w:r>', spacing('w:before="400" w:after="200"'))
    + para(box(), continuous('<w:cols w:num="2" w:space="300"/>'));
  expect(tops(14, '', { before, type: 'continuous' })).toMatchObject({ drawingPage: 1, drawing: 250 });
});
