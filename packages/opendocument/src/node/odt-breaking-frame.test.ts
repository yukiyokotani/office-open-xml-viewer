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

const row = (text: string, style = 'R', cell = '') => (
  `<table:table-row table:style-name="${style}"><table:table-cell table:style-name="${cell}" office:value-type="string"><text:p text:style-name="L">${text}</text:p></table:table-cell></table:table-row>`
);
const table = (rows: string) => `<table:table><table:table-column/>${rows}</table:table>`;

const LOEXT = 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0';

/** The texts of a frame (each "r<n>") on each page, and the tops of its parts.
 * The page is 842pt high with margins of 56.7pt. */
async function pagesOf(content: string, y: string, verticalRel: string, { other = '', before = 'before', overlap = !other, tabOverMargin, position = 'from-left', frame = 'fo:border="none" fo:padding="0pt"' }: { other?: string; overlap?: boolean; before?: string | null; tabOverMargin?: boolean; position?: string; frame?: string } = {}) {
  const model = await materializeDocxDocument(buildOdtFixture({
    ...(tabOverMargin === undefined ? {} : {
      extraFiles: [['settings.xml', `<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.3"><office:settings><config:config-item-set config:name="ooo:configuration-settings"><config:config-item config:name="TabOverMargin" config:type="boolean">${tabOverMargin}</config:config-item></config:config-item-set></office:settings></office:document-settings>`] as const],
    }),
    styles: '<style:style style:name="P" style:family="paragraph" style:parent-style-name="L"><style:paragraph-properties fo:break-before="page"/></style:style><style:style style:name="L" style:family="paragraph"><style:paragraph-properties fo:line-height="10pt" fo:margin-top="0pt" fo:margin-bottom="0pt"/></style:style>',
    automaticStyles: `<style:style style:name="W" style:family="table"><style:table-properties style:width="200pt" table:align="left" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"/></style:style><style:style style:name="WC" style:family="table-column"><style:table-column-properties style:column-width="200pt"/></style:style><style:style style:name="M" style:family="table-cell"><style:table-cell-properties fo:padding="6pt" fo:border="none"/></style:style><style:style style:name="R" style:family="table-row"><style:table-row-properties style:min-row-height="20pt"/></style:style><style:style style:name="X" style:family="table-row"><style:table-row-properties style:row-height="300pt"/></style:style><style:style style:name="F" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="${position}" style:horizontal-rel="page" style:vertical-pos="from-top" style:vertical-rel="${verticalRel}" ${frame} loext:allow-overlap="${!other}" xmlns:loext="${LOEXT}"/></style:style><style:style style:name="G" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="${position}" style:horizontal-rel="page" style:vertical-pos="from-top" style:vertical-rel="${verticalRel}" ${frame} loext:allow-overlap="${overlap}" xmlns:loext="${LOEXT}"/></style:style>`,
    body: `${before === null ? '' : `<text:p text:style-name="L">${other}${before}</text:p>`}<text:p text:style-name="${before === null ? 'P' : 'L'}"><draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:loext="${LOEXT}" draw:style-name="G" text:anchor-type="paragraph" svg:x="100pt" svg:y="${y}" svg:width="200pt" loext:may-break-between-pages="true"><draw:text-box>${content}</draw:text-box></draw:frame>anchor</text:p>`,
  }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
  const { pages } = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 });
  return pages.map((page) => {
    const tables = page.layers.body.filter((node) => node.kind === 'table');
    return {
      texts: [...JSON.stringify(tables).matchAll(/"text":"(r\d+)"/g)].map((match) => match[1]!)
        .filter((text, index, all) => all.indexOf(text) === index),
      lefts: tables.map((node) => Math.round(node.flowBounds.xPt)),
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

  // Rows of 20pt, each with a footnote of `lines` lines of 10pt.
  it.each([
    ['10pt', 12, [5, 5, 2]],
    // The first two rows end exactly where their notes start.
    ['0.139in', 24, [2, 2, 2, 2, 2, 2]],
  ])('keeps the rows whose notes fit the page beside them (at %s, notes of %d lines)', async (y, lines, counts) => {
    const note = `<text:note text:note-class="footnote"><text:note-body>${'<text:p text:style-name="L">note</text:p>'.repeat(lines)}</text:note-body></text:note>`;
    const pages = await pagesOf(table(names(0, 12).map((text) => row(`${text}${note}`)).join('')), y, 'paragraph');
    expect(pages.map((page) => page.texts.length)).toEqual(counts);
  });

  it('starts no page of its own where the break of its paragraph starts the document', async () => {
    const pages = await pagesOf(table(row('r0') + row('r1')), '0pt', 'paragraph', { before: null });
    expect(pages.map((page) => page.texts)).toEqual([['r0', 'r1']]);
  });

  it('keeps a first row that starts above the page end where nothing fits above the margin', async () => {
    const pages = await pagesOf(table(row('r0') + row('r1')), '780pt', 'page');
    expect(pages.map((page) => page.texts)).toEqual([['r0'], ['r1']]);
    // One pushed below the frame it may not overlap stays as well.
    const other = '<draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:loext="' + LOEXT + '" draw:style-name="F" text:anchor-type="paragraph" svg:x="100pt" svg:y="100pt" svg:width="200pt" loext:may-break-between-pages="true"><draw:text-box>'
      + table(names(100, 134).map((text) => row(text)).join('')) + '</draw:text-box></draw:frame>';
    const pushed = await pagesOf(table(row('r0', 'X')), '100pt', 'page', { other });
    expect(pushed).toHaveLength(1);
    expect(pushed[0]!.tops).toEqual([100, 780]);
  });

  it('passes the bottom margin from the page where the producer says so', async () => {
    const rows = (count: number) => table(names(0, count).map((text) => row(text)).join(''));
    const counts = async (count: number, y: string, rel: string, tabOverMargin: boolean) => (
      (await pagesOf(rows(count), y, rel, { tabOverMargin })).map((page) => page.texts.length)
    );
    // Rows of 20pt; the page is 842pt high, its body 728pt from 56.7pt down.
    expect(await counts(16, '500pt', 'page', true)).toEqual([16]);
    expect(await counts(10, '700pt', 'page', true)).toEqual([7, 3]);
    expect(await counts(60, '100pt', 'page', true)).toEqual([36, 24]);
    expect(await counts(16, '500pt', 'page', false)).toEqual([14, 2]);
    expect(await counts(16, '500pt', 'page-content', true)).toEqual([11, 5]);
  });

  it('goes below a frame it may not overlap and is cut there', async () => {
    const other = '<draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" draw:style-name="F" text:anchor-type="paragraph" svg:x="100pt" svg:y="500pt" svg:width="100pt" svg:height="20pt"><draw:text-box><text:p>other</text:p></draw:text-box></draw:frame>';
    const pages = await pagesOf(table(names(0, 20).map((text) => row(text)).join('')), '320pt', 'paragraph', { other });
    expect(pages[0]!.tops).toEqual([577]);
    expect(pages[1]!.texts.length).toBeGreaterThan(0);
    expect(pages.flatMap((page) => page.texts)).toEqual(names(0, 20));
  });

  // The page is 595pt wide, the frame 200pt.
  it.each([['from-left', 100], ['left', 0], ['center', 198], ['right', 395]])('has its edge at the place of the frame (%s)', async (position, left) => {
    // Cells with a margin of their own, in a frame with none and in one with a border and padding.
    const wide = '<table:table table:style-name="W"><table:table-column table:style-name="WC"/>' + row('r0', 'R', 'M') + '</table:table>';
    for (const frame of ['fo:border="none" fo:padding="0pt"', 'fo:border="1pt solid #000000" fo:padding="8pt"']) {
      const [page] = await pagesOf(wide, '200pt', 'page', { position, frame });
      expect(page!.lefts).toEqual([left]);
    }
  });

  it('stays over an earlier frame that may not overlap, where it may itself', async () => {
    const other = `<draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:loext="${LOEXT}" draw:style-name="F" text:anchor-type="paragraph" svg:x="150pt" svg:y="150pt" svg:width="200pt" loext:may-break-between-pages="true"><draw:text-box>${
      table(names(100, 110).map((text) => row(text)).join(''))}</draw:text-box></draw:frame>`;
    const placesOf = async (overlap: boolean) => (await pagesOf(
      table(row('r0') + row('r1')), '200pt', 'page', { other, overlap })).map((page) => [page.lefts, page.tops]);
    expect(await placesOf(true)).toEqual([[[150, 100], [150, 200]]]);
    expect(await placesOf(false)).toEqual([[[150, 100], [150, 350]]]);
  });

  // Two columns of 231pt, 57 and 308pt from the page edge; the frame is 100pt
  // wide and its table narrower or wider, at the left of the frame. A column
  // holds 72 lines.
  it.each([['right', 80, [188, 439]], ['right', 99.9, [188, 439]], ['right', 130, [188, 439]], ['center', 80, [122, 373]]] as const)(
    'stands in its own column (%s, a table of %dpt)', async (position, width, lefts) => {
      const frame = (name: string) => `<text:p text:style-name="L"><draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:loext="${LOEXT}" draw:name="${name}" draw:style-name="F" text:anchor-type="paragraph" svg:width="100pt" loext:may-break-between-pages="true"><draw:text-box><table:table table:style-name="W"><table:table-column table:style-name="WC"/>${row('r0')}</table:table></draw:text-box></draw:frame>anchor</text:p>`;
      const lines = (count: number) => '<text:p text:style-name="L">line</text:p>'.repeat(count);
      const model = await materializeDocxDocument(buildOdtFixture({
        styles: '<style:style style:name="L" style:family="paragraph"><style:paragraph-properties fo:line-height="10pt" fo:margin-top="0pt" fo:margin-bottom="0pt"/></style:style>',
        automaticStyles: `<style:style style:name="S" style:family="section"><style:section-properties><style:columns fo:column-count="2" fo:column-gap="20pt"/></style:section-properties></style:style><style:style style:name="W" style:family="table"><style:table-properties style:width="${width}pt" table:align="left" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"/></style:style><style:style style:name="WC" style:family="table-column"><style:table-column-properties style:column-width="${width}pt"/></style:style><style:style style:name="F" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="${position}" style:horizontal-rel="paragraph" style:vertical-pos="from-top" style:vertical-rel="paragraph" fo:border="none" fo:padding="0pt"/></style:style>`,
        body: `<text:section text:style-name="S" text:name="s">${frame('A')}${lines(80)}${frame('B')}${lines(5)}</text:section>`,
      }), { odt: testOdtSource() }) as unknown as DocxDocumentModel;
      const { pages } = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 });
      expect(pages.flatMap((page) => page.layers.body.filter((node) => node.kind === 'table'))
        .map((node) => Math.round(node.flowBounds.xPt))).toEqual(lefts);
    });
});
