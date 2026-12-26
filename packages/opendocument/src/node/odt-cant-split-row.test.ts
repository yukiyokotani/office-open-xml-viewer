// libreoffice-kept-row-over-page: an ODT row with fo:keep-together="always"
// that no page holds is cut between its lines (__plainTableRowPagination).
import { describe, expect, it } from 'vitest';
import { buildOdtFixture } from '../odt-fixture.js';
import { testOdtSource } from '../test-sources.js';
import { materializeDocxDocument } from './node-facade.js';
import { createLayoutServices } from '../../../docx/src/layout-runtime.ts';
import { layoutDocument } from '../../../docx/src/document-layout.ts';
import type { DocxDocumentModel } from '../../../docx/src/types.ts';

function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    measureText: (text: string) => ({
      width: [...text].length * px() * 0.5,
      fontBoundingBoxAscent: px() * 0.8,
      fontBoundingBoxDescent: px() * 0.2,
      actualBoundingBoxAscent: px() * 0.8,
      actualBoundingBoxDescent: px() * 0.2,
    }) as TextMetrics,
  } as unknown as CanvasRenderingContext2D;
}

describe('an ODT keep-together row taller than the page band', () => {
  it('goes on on the next page, below a header that covers the page too', async () => {
    const paragraphs = (prefix: string, count: number) => Array.from(
      { length: count }, (_, index) => `<text:p text:style-name="L">${prefix}${index + 1}</text:p>`).join('');
    // The page body is 728pt high; its first page has no header.
    for (const [header, counts] of [['', [72, 4]], [paragraphs('H', 72), [71, 1, 1, 1, 1, 1]]] as const) {
      const model = await materializeDocxDocument(buildOdtFixture({
        styles: '<style:style style:name="L" style:family="paragraph"><style:paragraph-properties fo:line-height="10pt" fo:margin-top="0pt" fo:margin-bottom="0pt"/></style:style>',
        automaticStyles: '<style:style style:name="R" style:family="table-row"><style:table-row-properties fo:keep-together="always"/></style:style>',
        ...(header ? { masterContent: `<style:header>${header}</style:header><style:header-first><text:p text:style-name="L"/></style:header-first>` } : {}),
        body: `<table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:name="T"><table:table-column/><table:table-row table:style-name="R"><table:table-cell office:value-type="string">${paragraphs('r', 76)}</table:table-cell></table:table-row></table:table><text:p text:style-name="L">after</text:p>`,
      }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
      const { pages } = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 });
      const body = pages.map((page) => JSON.stringify(page.layers.body));
      const counted = body.map((page) => new Set([...page.matchAll(/"text":"(r\d+)"/g)].map((match) => match[1])).size);
      expect(counted.filter((count) => count > 0)).toEqual(counts);
      expect(body.at(-1)).toContain('"text":"after"');
    }
  });

  it('moves a header row that may break only where the next page holds it', async () => {
    const paragraphs = (prefix: string, count: number) => Array.from(
      { length: count }, (_, index) => `<text:p text:style-name="L">${prefix}${index + 1}</text:p>`).join('');
    const countsOf = async (lines: number) => {
      const model = await materializeDocxDocument(buildOdtFixture({
        styles: '<style:style style:name="L" style:family="paragraph"><style:paragraph-properties fo:line-height="10pt" fo:margin-top="0pt" fo:margin-bottom="0pt"/></style:style>',
        body: `${paragraphs('b', 20)}<table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:name="T"><table:table-column/><table:table-header-rows><table:table-row><table:table-cell office:value-type="string">${paragraphs('r', lines)}</table:table-cell></table:table-row></table:table-header-rows><table:table-row><table:table-cell office:value-type="string">${paragraphs('s', 1)}</table:table-cell></table:table-row></table:table>`,
      }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
      const { pages } = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 });
      return pages.map((page) => new Set([...JSON.stringify(page.layers.body).matchAll(/"text":"(r\d+)"/g)].map((match) => match[1])).size);
    };
    // The page holds 72 lines, 52 of them below the 20 before the table.
    expect(await countsOf(60)).toEqual([0, 60]);
    expect((await countsOf(100)).slice(0, 2)).toEqual([52, 48]);
  });
});
