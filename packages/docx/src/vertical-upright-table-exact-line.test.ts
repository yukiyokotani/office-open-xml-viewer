import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { ParagraphLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { anchoredRectangle, T } from './test-support/vertical-section-upright.test-support.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// `word-vertical-section-upright-block-table` with exact line spacing: the
// strips that flow around an upright block table keep the line axis of the
// strips beside them (WORD_EXACT_LINE_BASELINE, four fifths down the exact
// line). They are not float-conditioned lines, whose centred box would put
// their glyphs off the axis and over the neighbouring strip. The public
// corpus specimen docx-063 (page 2: a tbRlV section with exact 24 pt lines,
// a paragraph, a table and a paragraph holding an inline picture) is the
// control; its Word PDFs lie beside it.

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

function pagesOf(bytes: Uint8Array) {
  const { document } = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes))));
  const measureContext = {
    font: '10px serif', letterSpacing: '0px', fontKerning: 'none',
    measureText(this: { font: string }, text: string) {
      const em = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? 10);
      return {
        width: [...text].length * em,
        fontBoundingBoxAscent: em * 0.8, fontBoundingBoxDescent: em * 0.2,
        actualBoundingBoxAscent: em * 0.8, actualBoundingBoxDescent: em * 0.2,
      };
    },
  } as unknown as CanvasRenderingContext2D;
  const services = createLayoutServices(document, { measureContext });
  return layoutDocument(document, services, { currentDateMs: 0 }).pages;
}

/** The body strips of a page, in layout order. */
const stripsOf = (page: ReturnType<typeof pagesOf>[number]) => page.layers.roots
  .filter((root) => root.coordinateSpace === 'section-logical' && root.node.kind === 'paragraph')
  .flatMap((root) => (root.node as ParagraphLayout).lines);

it('keeps the exact line axis of the strips that flow around an upright table', () => {
  const page = pagesOf(readFileSync(new URL('../public/corpus/docx-063-section-tbrlv.docx', import.meta.url)))[1]!;
  const table = page.layers.roots.find((root) => root.node.kind === 'table')!;
  expect(table.coordinateSpace).toBe('upright-physical');
  const strips = stripsOf(page);
  // Column 1: the strip before the table's paragraph, the strip just before
  // the table and the strip after it; the last two start below the table.
  const [first, before, after] = strips;
  expect(before!.bounds.xPt).toBeGreaterThan(first!.bounds.xPt);
  expect(after!.bounds.xPt).toBe(before!.bounds.xPt);
  // Each exact 24 pt strip has its axis four fifths down its own box.
  for (const line of strips) {
    expect(line.bounds.heightPt).toBe(24);
    expect(line.baselinePt - line.bounds.yPt).toBeCloseTo(19.2, 6);
  }
});

it.each([
  ['far along the block axis', anchoredRectangle(55, 700, 25, 25)],
  ['outside the text band along the inline axis', anchoredRectangle(480, 10, 30, 25)],
] as const)('decides the axis of each strip by the exclusions that meet it: a drawing %s', (_where, drawing) => {
  // tbRl, exact 24 pt lines, compatibility mode 15: a paragraph, a table and
  // a paragraph that anchors a square-wrapped rectangle: far along the block
  // axis (page position 55, 700), or in the strips' block range but above
  // the text band (it ends at physical y 35; the band starts at 60). The
  // rectangle meets neither strip's band, so both keep the four-fifths
  // axis; only a strip whose band a drawing meets is float-conditioned.
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const exact = '<w:pPr><w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="exact"/></w:pPr>';
  const para = (text: string, extra = '') => `<w:p>${exact}<w:r><w:t>${text}</w:t></w:r>${extra}</w:p>`;
  const body = para('あいうえお') + T + para('かきくけこ', drawing)
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
    + '<w:pgMar w:top="1200" w:right="1800" w:bottom="1600" w:left="800" w:header="720" w:footer="720" w:gutter="0"/>'
    + '<w:textDirection w:val="tbRl"/></w:sectPr>';
  const pages = pagesOf(storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
      + '</Relationships>'],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:body>${body}</w:body></w:document>`],
    ['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat><w:compatSetting w:name="compatibilityMode"`
      + ' w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'],
  ]));
  const strips = stripsOf(pages[0]!);
  expect(strips).toHaveLength(2);
  // Both strips start below the table.
  expect(strips[1]!.bounds.xPt).toBe(strips[0]!.bounds.xPt);
  for (const line of strips) {
    expect(line.bounds.heightPt).toBe(24);
    expect(line.baselinePt - line.bounds.yPt).toBeCloseTo(19.2, 6);
  }
});

it('counts a drawing inside a first line\'s hanging region as meeting that strip', () => {
  // As above, but the anchoring paragraph hangs its first line by 80 pt and
  // the rectangle (480, 100) lies inside that widened first-line band: the
  // wrap solver moves the line's inline start for it, so the strip is
  // float-conditioned and keeps origin/main's exact-line axis (12 pt).
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const spacing = '<w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="exact"/>';
  const para = (text: string, ind = '', extra = '') =>
    `<w:p><w:pPr>${spacing}${ind}</w:pPr><w:r><w:t>${text}</w:t></w:r>${extra}</w:p>`;
  const body = para('あいうえお') + T
    + para('かきくけこ', '<w:ind w:left="1600" w:hanging="1600"/>', anchoredRectangle(480, 100, 30, 25))
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
    + '<w:pgMar w:top="1200" w:right="1800" w:bottom="1600" w:left="800" w:header="720" w:footer="720" w:gutter="0"/>'
    + '<w:textDirection w:val="tbRl"/></w:sectPr>';
  const pages = pagesOf(storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
      + '</Relationships>'],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:body>${body}</w:body></w:document>`],
    ['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat><w:compatSetting w:name="compatibilityMode"`
      + ' w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'],
  ]));
  const strips = stripsOf(pages[0]!);
  expect(strips).toHaveLength(2);
  const anchored = strips[1]!;
  expect(anchored.baselinePt - anchored.bounds.yPt).toBeCloseTo(12, 6);
});
