import { beforeAll, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { computeSectionColumns } from './layout-context.js';
import { createLayoutServices } from './layout-runtime.js';
import type { SectionProps } from './types.js';
import { canvas, initParser, parseBody, r } from './test-support/one-paragraph-layout.test-support.js';

// A value out of range or a reference without its target must not keep the
// document from opening.

beforeAll(initParser);

const paragraph = (properties = '', more = '') => `<w:p><w:pPr>${properties}</w:pPr>${r('one')}${more}</w:p>`;

function pagesOf(body: string, margins = 'w:left="1440" w:top="1440" w:bottom="1440"', columns = '', size = 'w:w="11906" w:h="16838"') {
  const document = parseBody(body, `<w:pgSz ${size}/><w:pgMar w:right="0" ${margins}/>${columns}`);
  const { pages } = layoutDocument(document, createLayoutServices(document, { measureContext: canvas() }), { currentDateMs: 0 });
  return JSON.stringify(pages.map((page) => page.layers.roots));
}

it('opens with a footnote reference without its note', () => {
  // The line is higher than the page, below a header row that repeats.
  const row = (properties: string, content: string) => `<w:tr><w:trPr>${properties}</w:trPr><w:tc>${content}</w:tc></w:tr>`;
  expect(pagesOf(`<w:tbl><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>${
    row('<w:trHeight w:val="12000" w:hRule="exact"/><w:tblHeader/>', '<w:p/>')}${
    row('', paragraph('<w:spacing w:line="14640" w:lineRule="exact"/>', '<w:r><w:footnoteReference w:id="5"/></w:r>'))
  }</w:tbl><w:p/>`)).toContain('"text":"one"');
});

it.each([
  ['negative space after', '<w:spacing w:after="-240"/>'],
  ['a frame of negative height', '<w:framePr w:w="2000" w:h="-480" w:hRule="exact"/>'],
  ['a left margin past the page', '', 'w:left="12000" w:top="0" w:bottom="0"'],
  ['a top margin past the page', '', 'w:left="0" w:top="17000" w:bottom="0"'],
  ['columns wider than the page', '', undefined, '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="9000" w:space="720"/><w:col w:w="9000"/></w:cols>'],
])('opens with %s', (_case, properties, margins?: string, columns?: string) => {
  expect(pagesOf(paragraph(properties) + paragraph(), margins, columns)).toMatch(/"text":"o/);
});

it.each([
  ['a page without an area', paragraph(), '', 'w:w="0" w:h="-20"'],
  ['an unknown text direction', paragraph(), '<w:textDirection w:val="up"/>'],
  ['a border of negative width and space', paragraph('<w:pBdr><w:top w:val="single" w:sz="-8" w:space="-5"/></w:pBdr>')],
  ['a cell over billions of grid columns', `<w:tbl><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2147483600"/></w:tcPr>${paragraph()}</w:tc></w:tr></w:tbl><w:p/>`],
  ['billions of columns', paragraph(), '<w:cols w:num="4000000000"/>'],
  ['a row that skips billions of grid columns', `<w:tbl><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:trPr><w:gridBefore w:val="2147483600"/><w:gridAfter w:val="2147483600"/></w:trPr><w:tc>${paragraph()}</w:tc></w:tr></w:tbl><w:p/>`],
])('opens with %s', (_case, body, more = '', size?: string) => {
  expect(pagesOf(body, undefined, more, size)).toMatch(/"text":"o/);
});

it('leaves columns that end at the page edge as they are', () => {
  // 464.0375 + 147.9625 is 612, but 612 - 464.0375 is a rounding step below
  // 147.9625: the last column would no longer be as wide as the others.
  const section = { pageWidth: 612, pageHeight: 792, marginLeft: 20, marginRight: 0,
    columns: { count: 4, spacePt: 0.05, equalWidth: true, sep: false, cols: [] } } as unknown as SectionProps;
  expect(new Set(computeSectionColumns(section).map(({ wPt }) => wPt)).size).toBe(1);
});

it('does not number a reference without its note inside another note as that note', () => {
  const document = parseBody(`<w:p>${r('one')}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>`,
    '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1440" w:right="1440" w:top="1440" w:bottom="1440"/>');
  const mark = (id: string) => {
    const paragraph = document.body[0] as { runs: { type: string; text?: string; noteRef?: { kind: string; id: string } }[] };
    const run = paragraph.runs.find(({ noteRef }) => noteRef)!;
    return { ...run, text: id, noteRef: { ...run.noteRef!, id } };
  };
  document.footnotes = [{ id: '1', content: [{ ...document.body[0]!, runs: [mark('9')] }] }] as unknown as typeof document.footnotes;
  const { pages } = layoutDocument(document, createLayoutServices(document, { measureContext: canvas() }), { currentDateMs: 0 });
  expect(JSON.stringify(pages[0]!.layers.roots)).toContain('"text":"9"');
});
