import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { ParagraphLayout } from './layout/types.js';

// WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT on the public specimen
// docx-073-hidden-anchor-paragraph (exact 12pt lines, so the synthetic
// metrics below do not change any line advance).
const context = {
  font: '10px Arial', letterSpacing: '0px', fontKerning: 'none',
  measureText: (text: string) => {
    const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(context.font)?.[1] ?? '10');
    return {
      width: [...text].length * px * 0.6,
      fontBoundingBoxAscent: px * 0.8, fontBoundingBoxDescent: px * 0.2,
      actualBoundingBoxAscent: px * 0.8, actualBoundingBoxDescent: px * 0.2,
    };
  },
} as unknown as CanvasRenderingContext2D;

type Placed = Readonly<{ page: number; layout: ParagraphLayout }>;
let placed: Map<string, Placed[]>;

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
  const bytes = await readFile(new URL('../public/corpus/docx-073-hidden-anchor-paragraph.docx', import.meta.url));
  const archive = new DocxArchive(new Uint8Array(bytes));
  let model;
  try {
    model = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally {
    archive.free();
  }
  const layout = layoutDocument(model, createLayoutServices(model, { measureContext: context }), { currentDateMs: 0 });
  placed = new Map();
  layout.pages.forEach((page, pageIndex) => {
    const seen = new Set<object>();
    const walk = (node: unknown): void => {
      if (!node || typeof node !== 'object' || seen.has(node)) return;
      seen.add(node);
      const candidate = node as Partial<ParagraphLayout>;
      if (candidate.kind === 'paragraph' && candidate.source?.story === 'body') {
        const key = candidate.source.path.join('.');
        placed.set(key, [...placed.get(key) ?? [], { page: pageIndex, layout: candidate as ParagraphLayout }]);
      }
      for (const value of Object.values(node)) walk(value);
    };
    walk(page.layers);
  });
});

const at = (path: string): Placed => {
  const found = placed.get(path)?.[0];
  if (!found) throw new Error(`paragraph ${path} was not laid out`);
  return found;
};
const extent = (layout: ParagraphLayout) => layout.lines.reduce((sum, line) => sum + line.bounds.heightPt, 0);

describe('word-hidden-anchor-paragraph-joins-next', () => {
  it('lays a joining hidden paragraph out with no extent at the top of the paragraph it joins', () => {
    // A (body 4 before 5) and B (cell paragraphs 29 and 59 of the split row).
    for (const [hidden, next] of [['4', '5'], ['8.0.0.29', '8.0.0.30'], ['8.0.0.59', '8.0.0.60']] as const) {
      const carrier = at(hidden);
      const joined = at(next);
      expect(extent(carrier.layout)).toBe(0);
      expect(carrier.layout.drawings).toHaveLength(1);
      expect(joined.page).toBe(carrier.page);
      expect(joined.layout.lines[0]!.bounds.yPt).toBeCloseTo(carrier.layout.lines[0]!.bounds.yPt, 6);
      expect(carrier.layout.drawings[0]!.inkBounds.yPt).toBeCloseTo(joined.layout.lines[0]!.bounds.yPt, 6);
    }
  });

  it('moves the drawing to the next page with the paragraph it joins', () => {
    // C: page 4 is full; the keepLines paragraph after the hidden one moves.
    const carrier = at('13');
    const joined = at('14');
    expect(extent(carrier.layout)).toBe(0);
    expect(carrier.page).toBe(joined.page);
    expect(at('12').page).toBe(carrier.page - 1);
  });

  it('keeps its own line before a column break or a paragraph with pageBreakBefore', () => {
    // D: the next paragraph starts with a column break; E: pageBreakBefore.
    for (const [hidden, next] of [['19', '21'], ['26', '27']] as const) {
      const carrier = at(hidden);
      expect(extent(carrier.layout)).toBe(12);
      expect(carrier.layout.drawings).toHaveLength(1);
      expect(at(next).page).toBeGreaterThanOrEqual(carrier.page);
    }
    expect(at('27').page).toBe(at('26').page + 1);
  });
});
