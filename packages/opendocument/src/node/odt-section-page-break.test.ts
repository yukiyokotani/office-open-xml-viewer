// word-section-mark-page-break is a Word rule, measured in Word documents. In
// ODT a paragraph's fo:break-before (ODF 1.3 §20.175) and the master page
// change of the next one (§19.501) are two authored page transitions, and the
// empty paragraph between them keeps its page.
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

describe('an empty ODT paragraph between two page transitions', () => {
  it('keeps its page', async () => {
    const model = await materializeDocxDocument(buildOdtFixture({
      masterStyles: '<style:master-page style:name="Other" style:page-layout-name="pm1"/>',
      automaticStyles: '<style:style style:name="Break" style:family="paragraph"><style:paragraph-properties fo:break-before="page"/></style:style>'
        + '<style:style style:name="NewStyle" style:family="paragraph" style:master-page-name="Other"/>',
      body: '<text:p>A</text:p><text:p text:style-name="Break"/><text:p text:style-name="NewStyle">B</text:p>',
    }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
    const { pages } = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 });
    expect(pages).toHaveLength(3);
  });
});
