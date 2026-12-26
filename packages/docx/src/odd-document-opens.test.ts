import { beforeAll, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { canvas, initParser, parseBody, r } from './test-support/one-paragraph-layout.test-support.js';

// A value out of range or a reference without its target must not keep the
// document from opening.

beforeAll(initParser);

const paragraph = (properties = '', more = '') => `<w:p><w:pPr>${properties}</w:pPr>${r('one')}${more}</w:p>`;

function pagesOf(body: string, margins = 'w:left="1440" w:top="1440" w:bottom="1440"', columns = '') {
  const document = parseBody(body, `<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:right="0" ${margins}/>${columns}`);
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
