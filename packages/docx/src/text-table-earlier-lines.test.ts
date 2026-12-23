import { beforeAll, describe, expect, it, vi } from 'vitest';
import {
  ANCHOR, CAPTION, NEXT, SECTION, lines, p, places, table,
} from './test-support/floating-table-page.test-support.js';
import { LayoutInvariantError } from './layout/diagnostics.js';
import { initParser } from './test-support/one-paragraph-layout.test-support.js';

// `word-text-table-earlier-line-push` and `word-space-before-below-float`.
// The Word positions of the same constructions are the issue #2454 controls.

// The blocks the paginator places, those of repeated page layouts included.
const work = vi.hoisted(() => ({ blocks: 0, failNext: null as Error | null }));
vi.mock('./layout/paginator.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/paginator.js')>();
  return {
    ...actual,
    placeFlowNode: (...args: Parameters<typeof actual.placeFlowNode>) => {
      work.blocks += 1;
      const failure = work.failNext;
      work.failNext = null;
      if (failure) throw failure;
      return actual.placeFlowNode(...args);
    },
  };
});

beforeAll(initParser);

describe('a body that does not converge with the rules that move lines for a float', () => {
  // T spans 30..70, so C starts below it: 10pt lower with its space before.
  const body = p('a') + table({ rows: 2, overlap: 'overlap', vAnchor: 'page', y: 30, label: 'T' }) + CAPTION + NEXT;

  it('is laid out without them', () => {
    expect(places(body)).toMatchObject({ T: [1, 30, 20], C: [1, 80], N: [1, 90] });
    work.failNext = new LayoutInvariantError('NON_CONVERGENCE', 'cycle');
    expect(places(body)).toMatchObject({ T: [1, 30, 20], C: [1, 70], N: [1, 80] });
  });

  it('reports every other failure', () => {
    work.failNext = new LayoutInvariantError('INVALID_GEOMETRY', 'broken');
    expect(() => places(body)).toThrow('broken');
  });
});

const open = { rows: 2, overlap: 'overlap' } as const;
/** `before` lines from y 20, A, C with 10pt before, the table at `y` from its
 * anchor, N. */
const over = (y: number, options: Parameters<typeof table>[0] = {}, before = 10, mode = 15) =>
  places(lines(before) + ANCHOR + CAPTION + table({ ...open, y, ...options }) + NEXT, mode);

describe('a text-anchored table over the lines before it', () => {
  it('keeps its place and moves the lines it covers below it', () => {
    expect(over(-30)).toMatchObject({ t10: [1, 110], R: [1, 120, 20], A: [1, 160], C: [1, 180], N: [1, 190] });
    expect(over(-30, { overlap: 'never' })).toEqual(over(-30));
  });

  it('leaves a line that only touches it', () => {
    expect(over(-10)).toMatchObject({ A: [1, 120], R: [1, 140, 20], C: [1, 190] });
    expect(over(-20)).toMatchObject({ A: [1, 120], R: [1, 130, 20] });
    // The table's top, reckoned from its anchor, misses the line's end by a
    // rounding error: 56.7 + 96 - 36 against 56.7 + 60.
    const twelve = (label: string) => p(label, '<w:spacing w:line="240" w:lineRule="exact"/>');
    const at = places(Array.from({ length: 8 }, (_, i) => twelve(`t${i + 1}`)).join('') + table({ ...open, y: -36 }) + NEXT,
      15, '', '1134');
    expect([at.t5![1], at.t6![1]]).toEqual([expect.closeTo(104.7, 5), expect.closeTo(156.7, 5)]);
  });

  it('is placed again when a continuous section balances its columns', () => {
    // The table is over t5 and t6 while the first column takes every line. In
    // the balanced columns they would leave the first one, so it starts the second.
    const ends = (label: string, columns = '') =>
      p(label, `<w:sectPr><w:type w:val="continuous"/>${SECTION}${columns}</w:sectPr>`);
    const twoColumns = '<w:cols w:num="2" w:space="200"/>';
    const at = places(ends('H') + lines(6) + table({ ...open, w: 125, y: -20, hAnchor: 'text' })
      + p('A') + p('B') + p('C') + p('D') + p('E') + ends('Z', twoColumns) + NEXT, 15, '<w:type w:val="continuous"/>');
    expect(at).toMatchObject({ t6: [1, 80], R: [1, 10, 155], A: [1, 50], Z: [1, 100], N: [1, 110] });
  });

  it('takes the space before a moved paragraph again below the table', () => {
    expect(over(-10).C).toEqual([1, 190]);
  });

  it('starts the next page, not over its top, when the lines it covers would leave the page', () => {
    // Lines 20..290, A 290, C 310..320: the table would start at 270.
    expect(over(-50, { rows: 1 }, 27)).toMatchObject({ t27: [1, 280], A: [1, 290], C: [1, 310], R: [2, 0, 20], N: [2, 20] });
  });

  it('starts the next page when the first text of the page would leave it', () => {
    // 14 rows from y 25 leave 15pt of the page, too little for H's line of 24.
    const head = p('H', '<w:spacing w:line="480" w:lineRule="exact"/>');
    const tall = (rows: number) => table({ ...open, rows, y: -5 });
    const next = { R: [2, 15, 20], N: [2, 295] };
    expect(places(head + tall(14) + NEXT)).toMatchObject({ H: [1, 20], ...next });
    expect(places(p('x') + p('H', '<w:pageBreakBefore/><w:spacing w:line="480" w:lineRule="exact"/>') + tall(14) + NEXT))
      .toMatchObject({ H: [2, 20], R: [3, 15, 20], N: [3, 295] });
    // With room for it, it moves below the table.
    expect(places(head + tall(12) + NEXT)).toMatchObject({ R: [1, 39, 20], H: [1, 279], N: [1, 303] });
  });

  it('stops at the top of the page beside another floating table too', () => {
    // From y 60 the table would start 100pt over the page.
    const other = table({ ...open, vAnchor: 'page', y: 200, label: 'O' });
    expect(places(lines(4) + other + table({ ...open, y: -160 }) + NEXT)).toMatchObject({ R: [1, 0, 20], O: [1, 200, 20] });
    expect(places(lines(4) + other + table({ y: -160, rows: 2 }) + NEXT)).toMatchObject({ R: [1, 0, 20], O: [1, 200, 20] });
  });

  it('starts the next page with all its rows when it would divide over a line', () => {
    // 3 rows of 6 would fit below the lines, and 14 of 16 below H.
    expect(over(-10, { rows: 6 }, 21)).toMatchObject({ A: [1, 230], C: [1, 250], R: [2, 10, 20], N: [2, 130] });
    expect(places(p('H') + table({ ...open, rows: 16, y: -5 }) + NEXT)).toMatchObject({ H: [1, 20], R: [2, 15, 20], N: [3, 40] });
  });

  it('places several such tables from where the ones before left the text', () => {
    const one = (label: string) => table({ rows: 1, overlap: 'overlap', y: -10, label });
    expect(places(lines(3) + one('R') + p('x') + p('y') + one('S') + NEXT))
      .toMatchObject({ t2: [1, 30], R: [1, 40, 20], t3: [1, 60], x: [1, 70], S: [1, 80, 20], y: [1, 100], N: [1, 110] });
  });

  it('gives way last table first when the lines moved by two leave the page', () => {
    const one = (label: string) => table({ rows: 2, overlap: 'overlap', y: -10, label });
    const both = places(lines(20) + one('R') + p('x') + p('y') + p('z') + one('S') + NEXT);
    // R: 210..250, t20 below it at 250, x..z 260..290. S would stand at 280
    // and move z past the page end, so it starts the next page.
    expect(both).toMatchObject({ R: [1, 210, 20], t20: [1, 250], z: [1, 280], S: [2, 10, 20] });
  });

  it('does so in every compatibility mode', () => {
    for (const mode of [12, 14]) expect(over(-30, {}, 10, mode)).toEqual(over(-30));
    // The space before is taken again in the measured modes only.
    expect([over(-10, {}, 10, 14).C, over(-10, {}, 10, 12).C]).toEqual([[1, 190], [1, 180]]);
  });

  describe('in a section of two columns', () => {
    const columns = (body: string) => places(body, 15, '<w:cols w:num="2" w:space="200"/>');
    const narrow = table({ ...open, w: 125, y: -20, hAnchor: 'text' });

    it('moves the lines of its own column', () => {
      expect(columns(lines(5) + ANCHOR + narrow + NEXT))
        .toMatchObject({ t4: [1, 50], R: [1, 60, 20], t5: [1, 100], A: [1, 110], N: [1, 120] });
      expect(columns(lines(35) + ANCHOR + narrow + NEXT))
        .toMatchObject({ t30: [1, 310], t34: [1, 50], R: [1, 60, 155], t35: [1, 100], A: [1, 110], N: [1, 120] });
    });

    it('starts the next column when they would leave their own', () => {
      expect(columns(lines(27) + ANCHOR + narrow + NEXT))
        .toMatchObject({ t27: [1, 280], A: [1, 290], R: [1, 0, 155], N: [1, 40] });
    });

    it('starts the next column when the first text of theirs would leave it', () => {
      const tall = table({ ...open, rows: 14, w: 125, y: -5, hAnchor: 'text' });
      expect(columns(p('H', '<w:spacing w:line="480" w:lineRule="exact"/>') + tall + NEXT))
        .toMatchObject({ H: [1, 20], R: [1, 15, 155], N: [1, 295] });
    });
  });

  it('lays out again only from the lines a table covers', () => {
    const tables = (count: number) => {
      const body = Array.from({ length: count }, (_, i) =>
        p(`a${i}`) + table({ rows: 1, overlap: 'overlap', y: -5, label: `R${i}` })).join('');
      work.blocks = 0;
      const at = places(body + NEXT);
      // Each table stands 5pt below the text before it, and its line below it.
      for (let i = 0; i < count; i += 1) expect([at[`R${i}`], at[`a${i}`]]).toEqual([[1, 25 + 35 * i, 20], [1, 45 + 35 * i]]);
      return work.blocks;
    };
    // A line and its table, each placed twice.
    expect([tables(4), tables(8)]).toEqual([17, 33]);
  });

  it('lays out only the page of each table again', () => {
    const pages = (count: number) => {
      const body = Array.from({ length: count }, (_, i) =>
        p(`h${i}`, i ? '<w:pageBreakBefore/>' : '') + lines(10) + p(`c${i}`) + table({ ...open, y: -15, label: `R${i}` }) + p(`n${i}`)).join('');
      work.blocks = 0;
      const at = places(body);
      // t10 and the caption are below their table, on its page.
      for (let i = 0; i < count; i += 1) expect([at[`R${i}`], at[`c${i}`]]).toEqual([[i + 1, 125, 20], [i + 1, 175]]);
      return work.blocks;
    };
    const [ten, forty] = [pages(10), pages(40)];
    expect(forty).toBe(4 * ten);
    // One layout of 14 blocks a page, and one more up to its table.
    expect(ten).toBeLessThanOrEqual(10 * 28);
  });
});
