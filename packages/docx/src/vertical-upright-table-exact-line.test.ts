import { readFileSync } from 'node:fs';
import { beforeAll, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { ParagraphLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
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

it('keeps the exact line axis of the strips that flow around an upright table', () => {
  const bytes = readFileSync(new URL('../public/corpus/docx-063-section-tbrlv.docx', import.meta.url));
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
  const page = layoutDocument(document, services, { currentDateMs: 0 }).pages[1]!;
  const table = page.layers.roots.find((root) => root.node.kind === 'table')!;
  expect(table.coordinateSpace).toBe('upright-physical');
  const strips = page.layers.roots
    .filter((root) => root.coordinateSpace === 'section-logical' && root.node.kind === 'paragraph')
    .flatMap((root) => (root.node as ParagraphLayout).lines);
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
