import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from '../document-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import { initParser, oracleMeasureContext, paintedDocument, withAdvances } from '../test-support/painted-glyphs.test-support.js';
import { paragraphLineWork } from './paragraph-resume.js';
import type { DocumentLayout } from './types.js';

beforeAll(() => initParser());

/** A section whose text area is 468pt wide and `heightPt` high. */
const page = (heightPt: number, columns = '') => `<w:sectPr><w:pgSz w:w="12240" w:h="${2880 + heightPt * 20}"/>`
  + `<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/>${columns}</w:sectPr>`;
/** A page that holds a few lines of a few words, in both directions. */
const smallPage = '<w:sectPr><w:pgSz w:w="2000" w:h="1800"/>'
  + '<w:pgMar w:top="200" w:right="200" w:bottom="200" w:left="200" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
const words = (count: number) => Array.from({ length: count }, (_, index) => `w${index} ${'x'.repeat(index % 9)}`).join(' ');
const paragraph = (text: string, properties = '') => (
  `<w:p><w:pPr>${properties}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`);

/** The layout of a document that ends with a page of its own. */
const layoutOf = async (body: string) => (await paintedDocument(`${body}<w:p/>`)).layout;
/** The lines of each page but the last: their text and its pieces' places. */
const linesOf = (layout: DocumentLayout) => layout.pages.slice(0, -1).map((each) => each.layers.body.flatMap((node) => (
  node.kind === 'paragraph' ? node.lines.map((line) => line.placements.flatMap((placement) => (
    placement.kind === 'text' ? [[placement.text, placement.origin.xPt] as const] : []))) : [])));

describe('a paragraph over many pages', () => {
  it.each(['', '<w:jc w:val="both"/>', '<w:spacing w:before="200" w:after="200"/><w:ind w:firstLine="600"/>'])(
    'has on its pages the lines it has on one (%s)', async (properties) => {
      const body = (heightPt: number) => paragraph(words(500), properties + page(heightPt));
      const whole = linesOf(await layoutOf(body(1400))).flat();
      const pages = linesOf(await layoutOf(body(60)));
      expect(pages.length).toBeGreaterThan(7);
      expect(pages.flat()).toEqual(whole);
    });

  it('is broken again for a column of another width', async () => {
    const columns = '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="5000" w:space="360"/><w:col w:w="4000"/></w:cols>';
    const layout = await layoutOf(paragraph(words(500), page(100, columns)));
    const nodes = layout.pages.slice(0, -1).flatMap(({ layers }) => layers.body.flatMap((node) => (node.kind === 'paragraph' ? [node] : [])));
    const widths = nodes.slice(0, 4).map((node) => Math.max(...node.lines.map((line) => line.placements
      .reduce((sum, placement) => sum + (placement.kind === 'text' ? placement.advancePt : 0), 0))));
    expect(widths.map((width) => width > 220)).toEqual([true, false, true, false]);
    expect(nodes.flatMap((node) => node.lines.flatMap((line) => line.placements.flatMap((placement) => (
      placement.kind === 'text' ? [placement.text] : [])))).join('').replace(/ /gu, '')).toBe(words(500).replace(/ /gu, ''));
  });

  it('places its lines a bounded number of times, whatever the number of pages', async () => {
    const placed = async (count: number) => {
      const { model } = await paintedDocument(paragraph(words(count), smallPage));
      const services = createLayoutServices(model, { measureContext: oracleMeasureContext() });
      const before = paragraphLineWork.lines;
      const layout = withAdvances(() => 0.5, () => layoutDocument(model, services, { currentDateMs: 0 }));
      return { lines: paragraphLineWork.lines - before, pages: layout.pages.length };
    };
    const short = await placed(250);
    const long = await placed(1000);
    expect(long.pages).toBeGreaterThan(3 * short.pages);
    expect(long.lines / long.pages).toBeLessThan(1.5 * short.lines / short.pages);
  });
});
