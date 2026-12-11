import { describe, expect, it } from 'vitest';
import {
  contentResolutionOneLineMaximums, resolveTableColumnLayout, resolveTableColumnWidths,
  type ContentResolutionColumns,
} from './table-columns.js';
import type { TableColumnLayoutInput } from './types.js';

function input(overrides: Partial<TableColumnLayoutInput> = {}): TableColumnLayoutInput {
  return {
    layout: 'fixed',
    availableWidthPt: 200,
    gridWidthsPt: [40, 60],
    tablePreferredWidthPt: null,
    rows: [],
    ...overrides,
  };
}

describe('ECMA-376 §17.18.87 table column solver', () => {
  it('fits two growing unpreferred tracks between their content minima and maxima', () => {
    // Word's simultaneous-growth controls distinguish content-interval sharing
    // from sharing deficits over the saved grid or sharing absolute maxima.
    const solve = (availableWidthPt: number, gridWidthsPt = [25, 25]) => resolveTableColumnWidths(input({
      layout: 'autofit', availableWidthPt, gridWidthsPt, growUnpreferredColumns: true,
      rows: [{ before: null, after: null, cells: [
        { columnStart: 0, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 20, maxContentWidthPt: 300 },
        { columnStart: 1, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 20, maxContentWidthPt: 200 },
      ] }],
    }));
    const binding = solve(300);
    expect(binding[0]).toBeCloseTo(20 + 260 * 280 / 460, 8);
    expect(binding[1]).toBeCloseTo(20 + 260 * 180 / 460, 8);
    expect(solve(600)).toEqual([300, 200]);
    // An oversized saved short track must release room for the long track.
    expect(solve(300, [280, 30])[0]).toBeCloseTo(20 + 260 * 280 / 460, 8);
  });

  it('releases unpreferred saved width beyond the content maximum for a growing neighbor', () => {
    const result = resolveTableColumnWidths(input({
      layout: 'autofit', availableWidthPt: 430, gridWidthsPt: [340, 85],
      growUnpreferredColumns: true,
      rows: [{ before: null, after: null, cells: [
        { columnStart: 0, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 96, maxContentWidthPt: 96 },
        { columnStart: 1, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 45, maxContentWidthPt: 1400 },
      ] }],
    }));
    expect(result).toEqual([96, 334]);
  });

  it('retains the established solver result outside the two-track simultaneous-growth evidence', () => {
    expect(resolveTableColumnWidths(input({
      layout: 'autofit', availableWidthPt: 300, gridWidthsPt: [25, 25, 25],
      growUnpreferredColumns: true,
      rows: [{ before: null, after: null, cells: [300, 200, 100].map((maximum, column) => ({
        columnStart: column, columnSpan: 1, preferredWidth: null,
        minContentWidthPt: 20, maxContentWidthPt: maximum,
      })) }],
    }))).toEqual([25, 25, 25]);
  });

  it('constructs a zero-width grid when tblGrid is omitted and extends it for gridSpan', () => {
    expect(resolveTableColumnWidths(input({
      gridWidthsPt: [],
      rows: [{ before: null, after: null, cells: [{
        columnStart: 0, columnSpan: 3,
        preferredWidth: { kind: 'dxa', value: 90 },
        minContentWidthPt: 0, maxContentWidthPt: 0,
      }] }],
    }))).toEqual([0, 0, 90]);
  });

  it('treats a missing gridCol width as zero instead of inventing a default', () => {
    expect(resolveTableColumnWidths(input({
      gridWidthsPt: [36, 0],
      rows: [],
    }))).toEqual([36, 0]);
  });

  it('applies fixed tcW and skipped-column preferences as constraints over the initial grid', () => {
    expect(resolveTableColumnWidths(input({
      gridWidthsPt: [10, 10, 10, 10],
      rows: [{
        before: { columnSpan: 1, preferredWidth: { kind: 'dxa', value: 20 } },
        after: { columnSpan: 1, preferredWidth: { kind: 'dxa', value: 15 } },
        cells: [{
          columnStart: 1, columnSpan: 2,
          preferredWidth: { kind: 'dxa', value: 50 },
          minContentWidthPt: 0, maxContentWidthPt: 0,
        }],
      }],
    }))).toEqual([20, 25, 25, 15]);
  });

  it('proportionally reduces fixed constraints only when an authored table width requires it', () => {
    expect(resolveTableColumnWidths(input({
      gridWidthsPt: [70, 30],
      tablePreferredWidthPt: 50,
    }))).toEqual([35, 15]);
  });

  it('proportionally fits fixed tracks to the caller-projected physical boundary', () => {
    expect(resolveTableColumnWidths(input({
      availableWidthPt: 75,
      gridWidthsPt: [70, 30],
    }))).toEqual([52.5, 22.5]);
  });

  it('keeps fixed tracks unconstrained when the caller owns no width ceiling', () => {
    expect(resolveTableColumnWidths(input({
      availableWidthPt: null,
      gridWidthsPt: [70, 30],
    }))).toEqual([70, 30]);
  });

  it('gives solver-changed tracks exact keys for their final numeric definitions', () => {
    expect(resolveTableColumnLayout(input({
      availableWidthPt: 75,
      gridWidthsPt: [70, 30],
      gridWidthKeys: [null, '30/1'],
    }))).toEqual({
      widthsPt: [52.5, 22.5],
      widthKeys: ['105/2', '45/2'],
    });
  });

  it('distributes a preferred table width when every declared grid track starts at zero', () => {
    expect(resolveTableColumnWidths(input({
      gridWidthsPt: [0, 0],
      tablePreferredWidthPt: 80,
    }))).toEqual([40, 40]);
  });

  it('gives unsized grid tracks what the preferred table width leaves', () => {
    // Word for Windows controls: 100 % table of 468 pt, two gridCol without
    // w:w, first cell 25 %; the second column starts 117 pt in.
    const cell = (columnStart: number, preferred: number | null, columnSpan = 1) => ({
      columnStart, columnSpan,
      preferredWidth: preferred === null ? null : { kind: 'pct' as const, value: preferred },
      minContentWidthPt: 0, maxContentWidthPt: 0,
    });
    const body = { before: null, after: null, cells: [cell(0, 0.25), cell(1, null)] };
    const spanning = { before: null, after: null, cells: [cell(0, null, 2)] };
    const solve = (rows: TableColumnLayoutInput['rows'], gridWidthsPt = [0, 0]) => resolveTableColumnWidths(input({
      availableWidthPt: 468, gridWidthsPt, tablePreferredWidthPt: 468, rows,
    }));
    expect(solve([spanning, body, body])).toEqual([117, 351]);
    expect(solve([body, body])).toEqual([117, 351]);
    // Both cells sized, or none: as before.
    expect(solve([{ before: null, after: null, cells: [cell(0, 0.25), cell(1, 0.75)] }])).toEqual([117, 351]);
    expect(solve([{ before: null, after: null, cells: [cell(0, null), cell(1, null)] }])).toEqual([234, 234]);
    // Several unsized tracks share the remainder equally.
    expect(solve([{ before: null, after: null, cells: [cell(0, 0.25), cell(1, null), cell(2, null)] }], [0, 0, 0]))
      .toEqual([117, 175.5, 175.5]);
    // AutoFit and an omitted tblLayout (resolved as autofit) give the same split.
    const content = { minContentWidthPt: 20, maxContentWidthPt: 400 };
    const autoRow = (...cells: ReturnType<typeof cell>[]) => ({ before: null, after: null, cells: cells.map((c) => ({ ...c, ...content })) });
    expect(resolveTableColumnWidths(input({
      layout: 'autofit', availableWidthPt: 468, gridWidthsPt: [0, 0], tablePreferredWidthPt: 468,
      rows: [autoRow(cell(0, null, 2)), autoRow(cell(0, 0.25), cell(1, null))],
    }))).toEqual([117, 351]);
    // A zero track inside a span that states a width is not unsized.
    expect(solve([{ before: null, after: null, cells: [cell(0, 0.25, 2), cell(2, 0.25)] }], [0, 0, 0]))
      .toEqual([0, 234, 234]);
    // Sized tracks that fall short with no unsized track still scale.
    expect(solve([body], [0, 117])).toEqual([234, 234]);
  });

  it('keeps AutoFit span minima that the scaled grid satisfied', () => {
    const cell = (columnStart: number, columnSpan: number, contentPt: number, preferred = false) => ({
      columnStart, columnSpan, minContentWidthPt: contentPt, maxContentWidthPt: contentPt,
      preferredWidth: preferred ? { kind: 'pct' as const, value: 0.25 } : null,
    });
    const row = (...cells: ReturnType<typeof cell>[]) => ({ before: null, after: null, cells });
    const widths = resolveTableColumnWidths(input({
      layout: 'autofit', availableWidthPt: 200, tablePreferredWidthPt: 200, gridWidthsPt: [0, 0, 0, 0],
      rows: [
        row(cell(0, 1, 5, true), cell(1, 1, 5), cell(2, 1, 5), cell(3, 1, 5)),
        row(cell(0, 3, 170), cell(3, 1, 5)),
        row(cell(0, 1, 5), cell(1, 2, 130), cell(3, 1, 5)),
        row(cell(0, 2, 40), cell(2, 2, 160)),
      ],
    }));
    expect(widths[2]! + widths[3]!).toBeGreaterThanOrEqual(160 - 1e-6);
    expect(widths[0]! + widths[1]! + widths[2]!).toBeGreaterThanOrEqual(170 - 1e-6);
  });

  it('leaves AutoFit on the scaled grid when the grid carries a width', () => {
    const cell = (columnStart: number, columnSpan: number, min: number, max: number, noWrapDxa?: number) => ({
      columnStart, columnSpan, minContentWidthPt: min, maxContentWidthPt: max,
      preferredWidth: noWrapDxa === undefined ? null : { kind: 'dxa' as const, value: noWrapDxa },
      ...(noWrapDxa === undefined ? {} : { noWrap: true }),
    });
    const row = (...cells: ReturnType<typeof cell>[]) => ({ before: null, after: null, cells });
    const widths = resolveTableColumnWidths(input({
      layout: 'autofit', availableWidthPt: 200, tablePreferredWidthPt: 200, gridWidthsPt: [40, 0, 0],
      rows: [
        row(cell(0, 1, 1, 1), cell(1, 1, 10, 10), cell(2, 1, 40, 60)),
        row(cell(0, 2, 40, 40), cell(2, 1, 40, 40, 60)),
        row(cell(0, 1, 120, 120), cell(1, 2, 80, 80, 70)),
      ],
    }));
    [120, 10, 70].forEach((expected, column) => expect(widths[column]).toBeCloseTo(expected, 8));
  });

  it('does not trade a content minimum for a noWrap width in AutoFit', () => {
    const cell = (columnStart: number, columnSpan: number, min: number, max: number, extra: object = {}) => ({
      columnStart, columnSpan, minContentWidthPt: min, maxContentWidthPt: max, preferredWidth: null, ...extra,
    });
    const row = (...cells: ReturnType<typeof cell>[]) => ({ before: null, after: null, cells });
    const widths = resolveTableColumnWidths(input({
      layout: 'autofit', availableWidthPt: 200, tablePreferredWidthPt: 200, gridWidthsPt: [0, 0, 0],
      rows: [
        row(cell(0, 1, 5, 5, { preferredWidth: { kind: 'pct', value: 0.25 } }), cell(1, 1, 5, 70),
          cell(2, 1, 5, 5, { preferredWidth: { kind: 'dxa', value: 100 }, noWrap: true })),
        row(cell(0, 2, 110, 110), cell(2, 1, 5, 5)),
        row(cell(0, 1, 5, 5), cell(1, 2, 170, 170)),
      ],
    }));
    expect(widths[0]! + widths[1]!).toBeGreaterThanOrEqual(110 - 1e-6);
    expect(widths[1]! + widths[2]!).toBeGreaterThanOrEqual(170 - 1e-6);
  });

  it('uses tcW even when a preferred table width exists', () => {
    expect(resolveTableColumnWidths(input({
      gridWidthsPt: [70, 30],
      tablePreferredWidthPt: 100,
      rows: [{ before: null, after: null, cells: [
        {
          columnStart: 0, columnSpan: 1,
          preferredWidth: { kind: 'dxa', value: 40 },
          minContentWidthPt: 0, maxContentWidthPt: 0,
        },
        {
          columnStart: 1, columnSpan: 1,
          preferredWidth: { kind: 'dxa', value: 60 },
          minContentWidthPt: 0, maxContentWidthPt: 0,
        },
      ] }],
    }))).toEqual([40, 60]);
  });

  it('autofit grows a spanning constraint to its minimum content width', () => {
    expect(resolveTableColumnWidths(input({
      layout: 'autofit',
      gridWidthsPt: [20, 20, 20],
      rows: [{ before: null, after: null, cells: [{
        columnStart: 0, columnSpan: 2, preferredWidth: null,
        minContentWidthPt: 70, maxContentWidthPt: 120,
      }] }],
    }))).toEqual([35, 35, 0]);
  });

  it('autofit may override a preferred table width up to the available band', () => {
    expect(resolveTableColumnWidths(input({
      layout: 'autofit',
      availableWidthPt: 120,
      gridWidthsPt: [30, 30],
      tablePreferredWidthPt: 60,
      rows: [{ before: null, after: null, cells: [
        {
          columnStart: 0, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 80, maxContentWidthPt: 100,
        },
        {
          columnStart: 1, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 20, maxContentWidthPt: 20,
        },
      ] }],
    }))).toEqual([80, 20]);
  });

  it('resolves circular tcW percentages against the resulting table width', () => {
    expect(resolveTableColumnWidths(input({
      gridWidthsPt: [50, 50],
      rows: [
        { before: null, after: null, cells: [
          {
            columnStart: 0, columnSpan: 1,
            preferredWidth: { kind: 'pct', value: 0.5 },
            minContentWidthPt: 0, maxContentWidthPt: 0,
          },
          {
            columnStart: 1, columnSpan: 1,
            preferredWidth: { kind: 'pct', value: 0.5 },
            minContentWidthPt: 0, maxContentWidthPt: 0,
          },
        ] },
        { before: null, after: null, cells: [
          {
            columnStart: 0, columnSpan: 1,
            preferredWidth: { kind: 'dxa', value: 100 },
            minContentWidthPt: 0, maxContentWidthPt: 0,
          },
          {
            columnStart: 1, columnSpan: 1,
            preferredWidth: { kind: 'dxa', value: 50 },
            minContentWidthPt: 0, maxContentWidthPt: 0,
          },
        ] },
      ],
    }))).toEqual([100, 100]);
  });

  it('uses maximum content width when reallocating autofit slack to a deficient cell', () => {
    expect(resolveTableColumnWidths(input({
      layout: 'autofit',
      availableWidthPt: 100,
      gridWidthsPt: [20, 80],
      rows: [{ before: null, after: null, cells: [
        {
          columnStart: 0, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 40, maxContentWidthPt: 60,
        },
        {
          columnStart: 1, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 20, maxContentWidthPt: 80,
        },
      ] }],
    }))).toEqual([60, 40]);
  });

  it('shrinks autofit slack before forcing widths below content minimums', () => {
    expect(resolveTableColumnWidths(input({
      layout: 'autofit',
      availableWidthPt: 100,
      gridWidthsPt: [90, 60],
      rows: [{ before: null, after: null, cells: [
        {
          columnStart: 0, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 70, maxContentWidthPt: 90,
        },
        {
          columnStart: 1, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 30, maxContentWidthPt: 60,
        },
      ] }],
    }))).toEqual([70, 30]);
  });

  it('preserves a satisfiable spanning minimum while fitting autofit to the page band', () => {
    expect(resolveTableColumnWidths(input({
      layout: 'autofit',
      availableWidthPt: 160,
      gridWidthsPt: [100, 100, 100],
      rows: [{ before: null, after: null, cells: [
        {
          columnStart: 0, columnSpan: 2, preferredWidth: null,
          minContentWidthPt: 160, maxContentWidthPt: 200,
        },
      ] }],
    }))).toEqual([80, 80, 0]);
  });

  it('uses the first preferred cell width as the single-column maximum', () => {
    expect(resolveTableColumnWidths(input({
      layout: 'autofit',
      availableWidthPt: 100,
      gridWidthsPt: [20, 80],
      rows: [{ before: null, after: null, cells: [
        {
          columnStart: 0, columnSpan: 1,
          preferredWidth: { kind: 'dxa', value: 50 },
          minContentWidthPt: 60, maxContentWidthPt: 70,
        },
        {
          columnStart: 1, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 20, maxContentWidthPt: 80,
        },
      ] }],
    }))).toEqual([60, 40]);
  });

  it('protects a noWrap dxa preference until the competing column reaches its minimum', () => {
    const makeInput = (noWrap: boolean) => input({
      layout: 'autofit',
      availableWidthPt: 150,
      gridWidthsPt: [100, 100],
      rows: [{ before: null, after: null, cells: [
        { columnStart: 0, columnSpan: 1, preferredWidth: { kind: 'dxa', value: 100 },
          noWrap, minContentWidthPt: 20, maxContentWidthPt: 100 },
        { columnStart: 1, columnSpan: 1, preferredWidth: { kind: 'dxa', value: 100 },
          minContentWidthPt: 20, maxContentWidthPt: 100 },
      ] }],
    });
    expect(resolveTableColumnWidths(makeInput(true))).toEqual([100, 50]);
    expect(resolveTableColumnWidths(makeInput(false))).toEqual([75, 75]);

    // Once the other column reaches its absolute minimum, the protected
    // preference can also shrink to fit the remaining available width.
    expect(resolveTableColumnWidths({ ...makeInput(true), availableWidthPt: 90 }))
      .toEqual([70, 20]);
  });

  it('protects the aggregate dxa preference of a spanning noWrap cell', () => {
    const result = resolveTableColumnWidths(input({
      layout: 'autofit', availableWidthPt: 150, gridWidthsPt: [60, 40, 100],
      rows: [{ before: null, after: null, cells: [
        { columnStart: 0, columnSpan: 2, preferredWidth: { kind: 'dxa', value: 100 },
          noWrap: true, minContentWidthPt: 20, maxContentWidthPt: 100 },
        { columnStart: 2, columnSpan: 1, preferredWidth: { kind: 'dxa', value: 100 },
          minContentWidthPt: 20, maxContentWidthPt: 100 },
      ] }],
    }));
    expect(result).toEqual([60, 40, 50]);
  });

  it('reclaims protected dxa width only to satisfy another cell minimum', () => {
    const result = resolveTableColumnWidths(input({
      layout: 'autofit', availableWidthPt: 220, gridWidthsPt: [100, 100],
      rows: [{ before: null, after: null, cells: [
        { columnStart: 0, columnSpan: 1, preferredWidth: { kind: 'dxa', value: 100 },
          noWrap: true, minContentWidthPt: 20, maxContentWidthPt: 100 },
        { columnStart: 1, columnSpan: 1, preferredWidth: null,
          minContentWidthPt: 120, maxContentWidthPt: 150 },
      ] }],
    }));
    expect(result).toEqual([80, 120]);
  });
});

describe('WORD_AUTOFIT_CONTENT_RESOLUTION one-line span share', () => {
  // Two overlapping spans without preferred widths over dxa columns. Their
  // one-line shares would bind the 390 pt ceiling, which is unmeasured, so
  // the table keeps the resolution without them in either row order.
  const dxa = (value: number) => ({ kind: 'dxa' as const, value });
  const plain = (column: number) => ({ columnStart: column, columnSpan: 1,
    preferredWidth: dxa([90, 72, 120][column]!),
    minContentWidthPt: [90, 30, 120][column]!, maxContentWidthPt: [90, 30, 120][column]! });
  const wide = { before: null, after: null, cells: [
    { columnStart: 0, columnSpan: 2, preferredWidth: null, minContentWidthPt: 60, maxContentWidthPt: 1200 }, plain(2)] };
  const narrow = { before: null, after: null, cells: [
    plain(0), { columnStart: 1, columnSpan: 2, preferredWidth: null, minContentWidthPt: 300, maxContentWidthPt: 300 }] };
  const plainRow = { before: null, after: null, cells: [plain(0), plain(1), plain(2)] };
  const solve = (rows: TableColumnLayoutInput['rows'], oneLine: boolean) => resolveTableColumnWidths(input({
    layout: 'autofit', availableWidthPt: 390, gridWidthsPt: [90, 72, 120], rows: [plainRow, ...rows],
    contentResolution: true, contentResolutionCeilingEstablished: true, contentResolutionSpanOneLine: oneLine,
  }));

  it('keeps the resolution without the share when it would bind, in either row order', () => {
    const without = solve([wide, narrow], false);
    for (const rows of [[wide, narrow], [narrow, wide]]) {
      solve(rows, true).forEach((width, column) => expect(width).toBeCloseTo(without[column]!, 8));
    }
    expect(without[0]).toBeCloseTo(90, 8);
    expect(without[1]! + without[2]!).toBeCloseTo(300, 8);
  });

  // A table that cannot use the share does no work for it: the second
  // resolution runs only when this returns grown maxima.
  it('asks for no second resolution where no span can use the share', () => {
    const columns = (spans: ContentResolutionColumns['spans'], protectedColumns = false): ContentResolutionColumns => ({
      kinds: ['dxa', 'dxa'], minimums: [10, 10], maximums: [50, 50], fractions: [0, 0], insets: [1, 1],
      protectedColumns, spans });
    const heading = { columnStart: 0, columnSpan: 2, preferredWidth: null, minContentWidthPt: 20, maxContentWidthPt: 200 };
    const eligible = input({ layout: 'autofit', contentResolution: true, contentResolutionSpanOneLine: true });
    expect(contentResolutionOneLineMaximums(eligible, columns([heading]))).toEqual([100, 100]);
    expect(contentResolutionOneLineMaximums(eligible, columns([]))).toBeNull();
    expect(contentResolutionOneLineMaximums(eligible, columns([heading], true))).toBeNull();
    expect(contentResolutionOneLineMaximums({ ...eligible, tablePreferredWidthPt: 300 }, columns([heading]))).toBeNull();
    expect(contentResolutionOneLineMaximums({ ...eligible, contentResolutionSpanOneLine: false }, columns([heading]))).toBeNull();
    expect(contentResolutionOneLineMaximums(eligible, columns([{ ...heading, maxContentWidthPt: 90 }]))).toBeNull();
  });

  it('grows no column by less than the solver tolerance', () => {
    const columns: ContentResolutionColumns = {
      kinds: ['dxa', 'dxa'], minimums: [10, 10], maximums: [50, 50], fractions: [0, 0], insets: [1, 1],
      protectedColumns: false,
      spans: [{ columnStart: 0, columnSpan: 2, preferredWidth: null, minContentWidthPt: 20, maxContentWidthPt: 100 + 1.5e-9 }] };
    expect(contentResolutionOneLineMaximums(
      input({ layout: 'autofit', contentResolution: true, contentResolutionSpanOneLine: true }), columns)).toBeNull();
  });

  it('screens spans that cannot use the share without scanning their columns', () => {
    // 60 columns, every other one without a width, under 1,500 spans that
    // grow nothing: the column kinds and maxima are read a fixed number of
    // times per table, not once per covered column of every span.
    let reads = 0;
    const counted = <T,>(values: T[]): T[] => new Proxy(values, {
      get(target, key, receiver) {
        if (typeof key === 'string' && /^\d+$/.test(key)) reads += 1;
        return Reflect.get(target, key, receiver);
      },
    });
    const kinds = Array.from({ length: 60 }, (_, column) => (column % 2 === 0 ? 'dxa' as const : 'auto' as const));
    const spans = Array.from({ length: 1500 }, (_, index) => ({
      columnStart: index % 59, columnSpan: 2,
      preferredWidth: index % 3 === 0 ? { kind: 'dxa' as const, value: 10 } : null,
      minContentWidthPt: 1, maxContentWidthPt: 20,
    }));
    const columns: ContentResolutionColumns = {
      kinds: counted(kinds), minimums: kinds.map(() => 10), maximums: counted(kinds.map(() => 50)),
      fractions: kinds.map(() => 0), insets: kinds.map(() => 1), protectedColumns: false, spans };
    expect(contentResolutionOneLineMaximums(
      input({ layout: 'autofit', availableWidthPt: null, contentResolution: true, contentResolutionSpanOneLine: true }),
      columns)).toBeNull();
    expect(reads).toBeLessThanOrEqual(4 * 60);
  });

  it('stops at the first span whose share passes the ceiling', () => {
    // 1,500 full-width spans of 700 pt over 60 dxa columns of 5 pt maxima
    // under a 480 pt ceiling: the first span already passes it, so the
    // maxima are read a bounded number of times, not once per covered
    // column of every span.
    let reads = 0;
    const maximums = new Proxy(Array.from({ length: 60 }, () => 5), {
      get(target, key, receiver) {
        if (typeof key === 'string' && /^\d+$/.test(key)) reads += 1;
        return Reflect.get(target, key, receiver);
      },
    });
    const columns: ContentResolutionColumns = {
      kinds: Array.from({ length: 60 }, () => 'dxa' as const), minimums: Array.from({ length: 60 }, () => 1),
      maximums, fractions: Array.from({ length: 60 }, () => 0), insets: Array.from({ length: 60 }, () => 1),
      protectedColumns: false,
      spans: Array.from({ length: 1500 }, () => ({
        columnStart: 0, columnSpan: 60, preferredWidth: null, minContentWidthPt: 1, maxContentWidthPt: 700 })) };
    expect(contentResolutionOneLineMaximums(input({
      layout: 'autofit', availableWidthPt: 480, contentResolution: true, contentResolutionSpanOneLine: true,
    }), columns)).toBeNull();
    expect(reads).toBeLessThanOrEqual(5 * 60);
  });
});
