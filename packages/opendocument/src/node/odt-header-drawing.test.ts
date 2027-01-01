// LibreOffice lays the text of a header out as if the images of the header
// were not there, whatever their wrap; the lines of the body wrap around them
// (word-header-anchor-wrap, the profile of whole stories).
// As in LibreOffice 26.8.2.2 PDFs of 72 such headers.
import { describe, expect, it } from 'vitest';
import { buildOdtFixture } from '../odt-fixture.js';
import { testOdtSource } from '../test-sources.js';
import { materializeDocxDocument } from './node-facade.js';
import { createLayoutServices } from '../../../docx/src/layout-runtime.ts';
import { layoutDocument } from '../../../docx/src/document-layout.ts';
import type { DocxDocumentModel } from '../../../docx/src/types.ts';
import type { PaintNode } from '../../../docx/src/layout/types.ts';

function measureContext(): CanvasRenderingContext2D {
  return {
    font: '10px serif',
    measureText: (text: string) => ({
      width: [...text].length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
      actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
    }) as TextMetrics,
  } as unknown as CanvasRenderingContext2D;
}

const lines = (nodes: readonly PaintNode[]) => nodes.flatMap((node) => (node.kind === 'paragraph'
  ? node.lines.map((line) => [
    Math.round(line.placements.find((placement) => placement.kind === 'text')!.bounds.xPt), Math.round(line.bounds.yPt)]) : []));

const DRAW = 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';

/** A4, margins 2cm (56.7pt), 12pt lines; a header of three lines whose
 * second paragraph holds an image 120pt high, 20pt from the page top or at
 * its own top. */
async function page(wrap: string, rel: 'page' | 'paragraph', widthPt: number) {
  const image = `<draw:frame ${DRAW} draw:style-name="G" text:anchor-type="paragraph" svg:x="${rel === 'page' ? 56.7 : 0}pt" `
    + `svg:y="${rel === 'page' ? 20 : 0}pt" svg:width="${widthPt}pt" svg:height="120pt"><draw:image xlink:href="Pictures/a.png" xlink:type="simple"/></draw:frame>`;
  const model = await materializeDocxDocument(buildOdtFixture({
    styles: '<style:style style:name="L" style:family="paragraph"><style:paragraph-properties fo:line-height="12pt" fo:margin-top="0pt" fo:margin-bottom="0pt"/></style:style>'
      + `<style:style style:name="G" style:family="graphic"><style:graphic-properties style:wrap="${wrap}" style:number-wrapped-paragraphs="no-limit" `
      + `style:vertical-pos="from-top" style:vertical-rel="${rel}" style:horizontal-pos="from-left" style:horizontal-rel="${rel}"/></style:style>`,
    masterContent: `<style:header><text:p text:style-name="L">h1</text:p><text:p text:style-name="L">${image}h2</text:p><text:p text:style-name="L">h3</text:p></style:header>`,
    body: '<text:p text:style-name="L">b1</text:p><text:p text:style-name="L">b2</text:p>',
    extraFiles: [['Pictures/a.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])]],
  }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
  const [first] = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 }).pages;
  return { header: lines(first!.layers.header), body: lines(first!.layers.body) };
}

describe('an image in an ODT header', () => {
  it.each(['none', 'parallel', 'dynamic', 'run-through'].flatMap((wrap) => (
    [[wrap, 'page', 100], [wrap, 'page', 482], [wrap, 'paragraph', 100], [wrap, 'paragraph', 482]] as const
  )))('does not move the header text (wrap %s, from the %s, %dpt wide)', async (wrap, rel, widthPt) => {
    expect((await page(wrap, rel, widthPt)).header).toEqual([[57, 57], [57, 69], [57, 81]]);
  });

  it('wraps the lines of the body around it', async () => {
    // It ends at x 156.7, and at y 140 or 188.7.
    expect((await page('parallel', 'page', 100)).body).toEqual([[157, 93], [157, 105]]);
    expect((await page('dynamic', 'paragraph', 100)).body).toEqual([[157, 93], [157, 105]]);
    expect((await page('none', 'page', 100)).body).toEqual([[57, 140], [57, 152]]);
  });

  it('starts the body below one without room beside it', async () => {
    // From the page the image ends at 140, from its paragraph at 188.7.
    expect((await page('none', 'page', 482)).body).toEqual([[57, 140], [57, 152]]);
    expect((await page('parallel', 'page', 482)).body).toEqual([[57, 140], [57, 152]]);
    expect((await page('parallel', 'paragraph', 482)).body).toEqual([[57, 189], [57, 201]]);
    expect((await page('run-through', 'page', 482)).body).toEqual([[57, 93], [57, 105]]);
  });
});
