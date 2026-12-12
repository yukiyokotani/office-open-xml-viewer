import { beforeAll, describe, expect, it, vi } from 'vitest';
import {
  COLUMN_END,
  anchoredRectangle,
  layOutPages,
  loadParser,
  table,
} from './test-support/vertical-section-upright.test-support.js';

/** Every line-window query the layout makes on the paragraph's band. */
const lineQueries: Array<{ hinted: boolean; visits: number; candidates: number }> = [];
vi.mock('./layout/float-wrap.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/float-wrap.js')>();
  return {
    ...actual,
    computePreparedLineFloatWindow: (
      ...args: Parameters<typeof actual.computePreparedLineFloatWindow>
    ) => {
      const { window, diagnostics } = actual.computePreparedLineFloatWindowWithDiagnostics(...args);
      lineQueries.push({
        hinted: args[11] !== undefined,
        // The search's work, from independent counters: objects read,
        // contour reads, cover operations and schedule index work.
        visits: diagnostics.activeFloatVisitCount + diagnostics.contourReadCount
          + diagnostics.coverHeapOperationCount + diagnostics.coverSortComparisonCount + diagnostics.coverPassCount
          + diagnostics.coverTreeOperationCount + diagnostics.scheduleOperationCount,
        candidates: diagnostics.evaluatedYCount,
      });
      return window;
    },
  };
});

beforeAll(loadParser);

// ECMA-376 §17.3.3.1 br@clear in a vertical section (§17.6.20 tbLrV) beside
// an upright block table. The table's text exclusion asks a least width of
// the gap it bounds (`word-vertical-section-upright-block-table`), measured
// to the next object of the column, also one outside the paragraph's
// indented band.
describe('w:br w:clear beside an upright table and drawings outside the band', () => {
  // A 40 pt table, then a paragraph of exact 10 pt lines whose inline band
  // runs from 20 to 115 pt down the page, with "A", a break and "B". Its
  // drawings stand at 117 pt, 2 pt past the band, 5 pt along it, and
  // 1, 1.25, 1.5, ... pt along the block axis from the same start: together
  // they leave 16 pt between the table's exclusion and themselves, less
  // than the table asks, until the last one ends. A plain break takes the
  // band before the table's exclusion on the next line; clear=right needs
  // the gap beside the drawings and restarts where the last one ends. No
  // single object refuses that gap, and the search still tests one line
  // top, with a constant number of reads of each drawing.
  const lay = (count: number, clear: boolean) => {
    const drawings = Array.from({ length: count }, (_, index) =>
      anchoredRectangle(50, 117, 1 + index / 4, 5).replace('id="1"', `id="${index + 2}"`)).join('');
    const paragraph = `<w:p><w:pPr><w:ind w:left="-800" w:right="${Math.round((COLUMN_END - 115) * 20)}"/>`
      + '<w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr>'
      + `${drawings}<w:r><w:t>A</w:t><w:br${clear ? ' w:clear="right"' : ''}/><w:t>B</w:t></w:r></w:p>`;
    lineQueries.length = 0;
    const strips = layOutPages('tbLrV', [table(1, 40), paragraph], 1, 0)[0]!.strips[0]!;
    const hinted = lineQueries.filter((query) => query.hinted);
    return {
      strips,
      hinted: hinted.length,
      visits: hinted.reduce((sum, query) => sum + query.visits, 0),
      candidates: Math.max(0, ...hinted.map((query) => query.candidates)),
    };
  };

  it('a plain break continues on the next line', () => {
    const { strips, hinted } = lay(160, false);
    expect(hinted).toBe(0);
    expect(strips).toHaveLength(2);
    expect(strips[1]!.block - strips[0]!.block).toBeCloseTo(10, 6);
    expect(strips[1]!.inlineStart).toBeCloseTo(20, 6);
  });

  it('clear=right restarts where the last drawing ends, with O(n log n) work', () => {
    const runs = [160, 320, 640].map((count) => {
      const run = lay(count, true);
      expect(run.hinted, `${count}`).toBeGreaterThan(0);
      expect(run.strips, `${count}`).toHaveLength(2);
      // The drawings start one line down and the last is 1 + (count - 1) / 4 pt long.
      expect(run.strips[1]!.block - run.strips[0]!.block, `${count}`).toBeCloseTo(10 + 1 + (count - 1) / 4, 6);
      expect(run.strips[1]!.inlineStart, `${count}`).toBeCloseTo(101, 6);
      expect(run.candidates, `${count}`).toBeLessThanOrEqual(4);
      return run.visits;
    });
    expect(runs[1]! / runs[0]!).toBeLessThan(2.5);
    expect(runs[2]! / runs[1]!).toBeLessThan(2.5);
    // O(n log n) per query, for two queries: 8 n log2(n + 2) each.
    expect(runs[2]!).toBeLessThan(2 * 8 * 641 * Math.log2(643));
  }, 120_000);
});
