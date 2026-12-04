// word-header-footer-displayed-extent is a Word rule: LibreOffice grows a
// header to its whole content, so an ODT header taller than 40% of the page
// keeps every line (the reader sets __wholeHeaderFooterStories).
import { describe, expect, it } from 'vitest';
import { buildOdtFixture } from '../odt-fixture.js';
import { testOdtSource } from '../test-sources.js';
import { materializeDocxDocument } from './node-facade.js';
import { createLayoutServices } from '../../../docx/src/layout-runtime.ts';
import { layoutDocument } from '../../../docx/src/document-layout.ts';
import type { DocxDocumentModel } from '../../../docx/src/types.ts';
import type { PaintNode } from '../../../docx/src/layout/types.ts';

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

const texts = (nodes: readonly PaintNode[]) => nodes.flatMap((node) => node.kind === 'paragraph'
  ? [node.lines.flatMap((line) => line.placements)
    .flatMap((placement) => (placement.kind === 'text' ? [placement.text] : [])).join('')]
  : []);

describe('a tall ODT header', () => {
  it('keeps all 32 exact 12pt lines on A4 (Word would show 28)', async () => {
    const lines = Array.from({ length: 32 }, (_, index) => `<text:p text:style-name="HL">H${index + 1}</text:p>`).join('');
    const model = await materializeDocxDocument(buildOdtFixture({
      styles: '<style:style style:name="HL" style:family="paragraph"><style:paragraph-properties fo:line-height="12pt" fo:margin-top="0pt" fo:margin-bottom="0pt"/></style:style>',
      body: '<text:p>x</text:p>',
      masterContent: `<style:header>${lines}</style:header>`,
    }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
    const pages = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 }).pages;
    const header = texts(pages[0]!.layers.header);
    expect(header).toHaveLength(32);
    expect(header.at(-1)).toBe('H32');
  });
});
