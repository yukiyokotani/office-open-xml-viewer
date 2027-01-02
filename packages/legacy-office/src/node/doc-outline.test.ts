// Binary Word outline levels (MS-DOC 2.6.2 sprmPOutLvl) through getOutline()
// of the Node DOCX session.
import { expect, it } from 'vitest';
import { buildDocFixture, concat, little16 } from '../test-fixtures.js';
import { testDocSource } from '../test-sources.js';
import { openDocxDocument, skia, skiaFactory } from './node-facade.js';
import { readPdf } from '../../../node/src/test-pdf-reader.ts';

it.skipIf(!skia)('lists the headings of a DOC with the pages of the session', async () => {
  const bytes = buildDocFixture({
    text: 'First\r\fSecond\r',
    paragraphProperties: concat(little16(0x2640), new Uint8Array([2])),
  });
  const session = await openDocxDocument(bytes, { factory: skiaFactory(), currentDate: 0, legacyDoc: testDocSource() });
  expect((await session.getOutline()).map(({ level, text, pageIndex }) => [level, text, pageIndex]))
    .toEqual([[3, 'First', 0], [3, 'Second', 1]]);
  await session.close();
  await expect(session.getOutline()).rejects.toThrow('closed');
});

it.skipIf(!skia)('writes the pages of a DOC as a PDF file', async () => {
  const session = await openDocxDocument(buildDocFixture({ text: 'First\r\fSecond\r' }), {
    factory: skiaFactory(), currentDate: 0, legacyDoc: testDocSource(),
  });
  expect(readPdf(await session.toPdf()).map((page) => page.text)).toEqual(['First', 'Second']);
  expect(readPdf(await session.toPdf({ pages: [1] })).map((page) => page.text)).toEqual(['Second']);
  await session.close();
});
