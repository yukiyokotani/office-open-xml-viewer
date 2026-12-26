// `libreoffice-breaking-frame`: a frame with loext:may-break-between-pages is
// a floating table that is cut at the bottom margin wherever it is anchored.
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

const row = (text: string, style = 'R') => (
  `<table:table-row table:style-name="${style}"><table:table-cell office:value-type="string"><text:p text:style-name="L">${text}</text:p></table:table-cell></table:table-row>`
);
const table = (rows: string) => `<table:table><table:table-column/>${rows}</table:table>`;

const LOEXT = 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0';

/** The texts of a frame (each "r<n>") on each page, and the tops of its parts.
 * The page is 842pt high with margins of 56.7pt. */
async function pagesOf(content: string, y: string, verticalRel: string, other = '') {
  const model = await materializeDocxDocument(buildOdtFixture({
    styles: '<style:style style:name="L" style:family="paragraph"><style:paragraph-properties fo:line-height="10pt" fo:margin-top="0pt" fo:margin-bottom="0pt"/></style:style>',
    automaticStyles: `<style:style style:name="R" style:family="table-row"><style:table-row-properties style:min-row-height="20pt"/></style:style><style:style style:name="X" style:family="table-row"><style:table-row-properties style:row-height="300pt"/></style:style><style:style style:name="F" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="from-left" style:horizontal-rel="page" style:vertical-pos="from-top" style:vertical-rel="${verticalRel}" fo:border="none" fo:padding="0pt" loext:allow-overlap="${other ? 'false' : 'true'}" xmlns:loext="${LOEXT}"/></style:style>`,
    body: `<text:p text:style-name="L">${other}before</text:p><text:p text:style-name="L"><draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:loext="${LOEXT}" draw:style-name="F" text:anchor-type="paragraph" svg:x="100pt" svg:y="${y}" svg:width="200pt" loext:may-break-between-pages="true"><draw:text-box>${content}</draw:text-box></draw:frame>anchor</text:p>`,
  }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
  const { pages } = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 });
  return pages.map((page) => {
    const tables = page.layers.body.filter((node) => node.kind === 'table');
    return {
      texts: [...JSON.stringify(tables).matchAll(/"text":"(r\d+)"/g)].map((match) => match[1]!)
        .filter((text, index, all) => all.indexOf(text) === index),
      tops: tables.map((node) => Math.round(node.flowBounds.yPt)),
    };
  });
}

const names = (from: number, to: number) => Array.from({ length: to - from }, (_, index) => `r${from + index}`);

describe('a text frame that may break between pages', () => {
  it('is cut at the bottom margin where it is anchored to the page', async () => {
    const pages = await pagesOf(table(names(0, 20).map((text) => row(text)).join('')), '600pt', 'page');
    expect(pages).toHaveLength(2);
    expect(pages[0]!.tops).toEqual([600]);
    expect(pages[0]!.texts.length).toBeGreaterThan(4);
    expect([...pages[0]!.texts, ...pages[1]!.texts]).toEqual(names(0, 20));
  });

  it('loses no row of a table taller than two pages', async () => {
    const pages = await pagesOf(table(names(0, 90).map((text) => row(text)).join('')), '50pt', 'paragraph');
    expect(pages).toHaveLength(3);
    expect(pages.flatMap((page) => page.texts)).toEqual(names(0, 90));
  });

  it('cuts paragraphs taller than a page once', async () => {
    const lines = names(0, 100).map((text) => `<text:p text:style-name="L">${text}</text:p>`).join('');
    const pages = await pagesOf(lines, '400pt', 'paragraph');
    expect(pages).toHaveLength(2);
    expect(pages.flatMap((page) => page.texts)).toEqual(names(0, 100));
  });

  it('keeps a first row in place whose height alone passes the margin', async () => {
    const pages = await pagesOf(table(row('r0', 'X') + row('r1')), '600pt', 'page');
    expect(pages.map((page) => page.texts)).toEqual([['r0'], ['r1']]);
    expect(pages[0]!.tops).toEqual([600]);
  });

  it('goes below a frame it may not overlap and is cut there', async () => {
    const other = '<draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" draw:style-name="F" text:anchor-type="paragraph" svg:x="100pt" svg:y="500pt" svg:width="100pt" svg:height="20pt"><draw:text-box><text:p>other</text:p></draw:text-box></draw:frame>';
    const pages = await pagesOf(table(names(0, 20).map((text) => row(text)).join('')), '320pt', 'paragraph', other);
    expect(pages[0]!.tops).toEqual([577]);
    expect(pages[1]!.texts.length).toBeGreaterThan(0);
    expect(pages.flatMap((page) => page.texts)).toEqual(names(0, 20));
  });
});
