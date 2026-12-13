// word-over-page-cant-split-clip and word-repeated-header-row-admission are
// Word rules, measured in Word documents. An ODT row with
// fo:keep-together="always" maps to cantSplit, and the reader keeps both
// rules off (__plainTableRowPagination): a row no page band holds keeps the
// band-end clip.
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
  it('keeps the band-end clip', async () => {
    const lines = Array.from({ length: 76 }, (_, index) => `<text:p text:style-name="L">L${index + 1}</text:p>`).join('');
    const model = await materializeDocxDocument(buildOdtFixture({
      styles: '<style:style style:name="L" style:family="paragraph"><style:paragraph-properties fo:line-height="10pt" fo:margin-top="0pt" fo:margin-bottom="0pt"/></style:style>',
      automaticStyles: '<style:style style:name="R" style:family="table-row"><style:table-row-properties fo:keep-together="always"/></style:style>',
      body: `<table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:name="T"><table:table-column/><table:table-row table:style-name="R"><table:table-cell office:value-type="string">${lines}</table:table-cell></table:table-row></table:table><text:p>after</text:p>`,
    }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
    expect((model.settings as { __plainTableRowPagination?: boolean }).__plainTableRowPagination).toBe(true);
    const pages = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 }).pages;
    const table = pages[0]!.layers.body.find((node) => node.kind === 'table')!;
    // 76 lines of 10pt are 760pt; the row ends with its page band.
    expect(table.flowBounds.heightPt).toBeLessThan(760);
    expect(table.clipBounds?.heightPt).toBe(table.flowBounds.heightPt);
  });
});
