// style:min-row-height is the least height of the whole row in LibreOffice,
// its cell padding included. In a Word document the padding comes on top
// (word-at-least-row-height-cell-margins).
import { expect, it } from 'vitest';
import { buildOdtFixture } from '../odt-fixture.js';
import { testOdtSource } from '../test-sources.js';
import { materializeDocxDocument } from './node-facade.js';
import { createLayoutServices } from '../../../docx/src/layout-runtime.ts';
import { layoutDocument } from '../../../docx/src/document-layout.ts';
import type { DocxDocumentModel } from '../../../docx/src/types.ts';

function measureContext(): CanvasRenderingContext2D {
  return {
    font: '10px serif',
    measureText: (text: string) => ({
      width: [...text].length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
      actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
    }) as TextMetrics,
  } as unknown as CanvasRenderingContext2D;
}

it('counts the cell padding within the least height of an ODT row', async () => {
  const row = '<table:table-row table:style-name="R"><table:table-cell table:style-name="C" office:value-type="string"><text:p text:style-name="L">x</text:p></table:table-cell></table:table-row>';
  const model = await materializeDocxDocument(buildOdtFixture({
    styles: '<style:style style:name="L" style:family="paragraph"><style:paragraph-properties fo:line-height="10pt" fo:margin-top="0pt" fo:margin-bottom="0pt"/></style:style>',
    automaticStyles: '<style:style style:name="R" style:family="table-row"><style:table-row-properties style:min-row-height="1cm"/></style:style>'
      + '<style:style style:name="C" style:family="table-cell"><style:table-cell-properties fo:padding="0.097cm"/></style:style>',
    body: `<table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:name="T"><table:table-column/>${row.repeat(3)}</table:table><text:p>after</text:p>`,
  }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
  const [page] = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 }).pages;
  const table = page!.layers.body.find((node) => node.kind === 'table')!;
  expect(table.flowBounds.heightPt).toBeCloseTo(3 * 72 / 2.54, 1);
});

// LibreOffice counts style:min-row-height once for a row that is cut: the
// first part takes it, and the next is as high as its lines. In a Word
// document every part is as high as the minimum
// (word-authored-row-height-page-boundary).
it.each([
  // Least height, 10pt lines before the row (the page holds 728.5pt), lines
  // of the row, parts.
  [48, 68, 6, [48, 20]], [58, 67, 7, [58, 20]], [58, 67, 8, [58, 30]], [98, 63, 11, [98, 20]], [60, 64, 12, [80, 40]],
] as const)('gives the least height of %dpt to the first part of a cut ODT row only', async (leastPt, above, count, parts) => {
  const line = (text: string) => `<text:p text:style-name="L">${text}</text:p>`;
  const model = await materializeDocxDocument(buildOdtFixture({
    styles: '<style:style style:name="L" style:family="paragraph"><style:paragraph-properties fo:line-height="10pt" fo:margin-top="0pt" fo:margin-bottom="0pt"/></style:style>',
    automaticStyles: `<style:style style:name="R" style:family="table-row"><style:table-row-properties style:min-row-height="${leastPt}pt" fo:keep-together="auto"/></style:style>`,
    body: `${line('x').repeat(above)}<table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:name="T"><table:table-column/><table:table-row table:style-name="R"><table:table-cell office:value-type="string">${line('y').repeat(count)}</table:table-cell></table:table-row></table:table>${line('after')}`,
  }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
  const { pages } = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 });
  expect(pages.map((page) => page.layers.body.find((node) => node.kind === 'table')?.flowBounds.heightPt)).toEqual(parts);
  const [table, after] = pages[1]!.layers.body;
  expect(after!.flowBounds.yPt - table!.flowBounds.yPt).toBeCloseTo(parts[1], 6);
});
