import { describe, expect, it, vi } from 'vitest';
import * as polygonWrap from './polygon-wrap.js';
import { layoutLines, type LayoutSeg, type LayoutTextSeg, type WrapLayoutCtx } from '../line-layout.js';
import type { BreakClear } from '../types.js';
import {
  classifyClearBreak, clearSidesFree, computePreparedLineFloatWindow, computePreparedLineFloatWindowWithDiagnostics,
  prepareFloatWrap, type FloatRect, type LineSweepHints,
} from './float-wrap.js';

// ECMA-376 §17.3.3.1 br@clear / §17.18.3 ST_BrClear. A 200-wide paragraph
// band with 10-high lines; every glyph is 5 wide.
function context(): CanvasRenderingContext2D {
  return { measureText: (text: string) => ({ width: text.length * 5,
    fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2 }) } as unknown as CanvasRenderingContext2D;
}
function token(text: string): LayoutTextSeg {
  return { text, fontSize: 10, fontFamily: 'Arial', bold: false, italic: false,
    underline: false, strikethrough: false, color: null, vertAlign: null, measuredWidth: 0 };
}
function br(clear?: BreakClear): LayoutSeg {
  return { lineBreak: true, fontSize: 10, measuredWidth: 0, ...(clear ? { clear } : {}) };
}
function float(left: number, right: number, top = 0, bottom = 60): FloatRect {
  return { kind: 'shape', mode: 'square', authoredWrap: 'square', imageKey: 'test',
    imageX: left, imageY: top, imageW: right - left, imageH: bottom - top,
    xLeft: left, xRight: right, yTop: top, yBottom: bottom, side: 'bothSides',
    distLeft: 0, distRight: 0, distTop: 0, distBottom: 0, paraId: 0 };
}
function contour(
  wrap: 'tight' | 'through', points: ReadonlyArray<readonly [number, number]>,
): FloatRect {
  const xs = points.map(([x]) => x);
  const ys = points.map(([, y]) => y);
  const [left, right, top, bottom] = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)];
  return { ...float(left, right, top, bottom), authoredWrap: wrap,
    wrapPolygon: points.map(([xPt, yPt]) => ({ xPt, yPt })) };
}
function lay(segs: LayoutSeg[], floats: FloatRect[], rtl = false, firstIndent = 0) {
  // A hanging first line reaches into the column outside the start indent
  // (left of the band left-to-right, right of it right-to-left).
  const hanging = -Math.min(0, firstIndent);
  const wrap: WrapLayoutCtx = { floats, paraX: 0, startPageY: 0,
    columnXPt: rtl ? 0 : -hanging, columnWidthPt: 200 + hanging,
    readingDirection: rtl ? 'rtl' : 'ltr', pageH: 800, lineBoxH: () => 10 };
  return layoutLines(context(), segs, 200, firstIndent, 1, [], wrap, {}, 0,
    undefined, undefined, undefined, undefined, rtl);
}
const placed = (lines: ReturnType<typeof lay>) => lines.map((line) => [line.topY, line.xOffset]);

type SearchDiagnostics = ReturnType<typeof computePreparedLineFloatWindowWithDiagnostics>['diagnostics'];

/** The work of a hinted search, from independent counters: the objects its
 * tests and its refusal cover read, the contour spans and span-index nodes
 * they read, and the cover's heap comparisons, sort comparisons and passes.
 * Preserve the separate walk budgets alongside the total including indexes. */
const walkWork = (diagnostics: SearchDiagnostics): number =>
  diagnostics.activeFloatVisitCount + diagnostics.contourReadCount
  + diagnostics.coverHeapOperationCount + diagnostics.coverSortComparisonCount + diagnostics.coverPassCount;
const workOf = (diagnostics: SearchDiagnostics): number => walkWork(diagnostics)
  + diagnostics.coverTreeOperationCount + diagnostics.scheduleOperationCount;

/** n + E of a search: its objects and their contour vertices (a contour
 * has about as many spans, and twice as many line-top events, as vertices). */
const sizeOf = (floats: readonly FloatRect[]): number =>
  floats.length + floats.reduce((sum, { wrapPolygon }) => sum + (wrapPolygon?.length ?? 0), 0);

// The cost criterion of a clearing break's search with cleared edges, on
// any input: besides what the search that tests every candidate does, it
// does O((n + E) log (n + E)) work,
//   work(with cover) <= work(every candidate) + c (n + E) log2(n + E + 2).
// `coverCostFactor` is the c of one search; COVER_COST_C bounds it.
const COVER_COST_C = 8;
const coverCostFactor = (floats: readonly FloatRect[], covered: SearchDiagnostics, every: SearchDiagnostics): number => {
  const size = sizeOf(floats);
  return (workOf(covered) - workOf(every)) / (size * Math.log2(size + 2));
};
/** A search whose own tests are few: all its work is within the bound. */
const expectSearchCost = (floats: readonly FloatRect[], diagnostics: SearchDiagnostics, label: string): void => {
  const size = sizeOf(floats);
  expect(workOf(diagnostics) / (size * Math.log2(size + 2)), label).toBeLessThanOrEqual(COVER_COST_C);
};
const expectCoverCost = (
  floats: readonly FloatRect[], covered: SearchDiagnostics, every: SearchDiagnostics, label: string,
): void => {
  expect(coverCostFactor(floats, covered, every), label).toBeLessThanOrEqual(COVER_COST_C);
};

describe('text-wrapping break clear (§17.3.3.1, §17.18.3)', () => {
  it('all restarts on the next line no object interrupts', () => {
    const lines = lay([token('AAAA'), br('all'), token('BBBB')], [float(0, 40)]);
    expect(placed(lines)).toEqual([[0, 40], [60, 0]]);
    expect(lines[1].wrapAffected).toBe(true);
    // Through every object it meets, not only those of the break's line.
    expect(placed(lay([token('AAAA'), br('all'), token('BBBB')],
      [float(0, 40), float(160, 200, 50, 90)]))).toEqual([[0, 40], [90, 0]]);
  });

  it('an ordinary break, none and a clear whose lines meet no object restart on the next line', () => {
    for (const clear of [undefined, 'all', 'left', 'right'] as const) {
      expect(placed(lay([token('AAAA'), br(clear), token('BBBB')], [float(0, 40, 100, 160)])))
        .toEqual([[0, 0], [10, 0]]);
    }
    expect(placed(lay([token('AAAA'), br(), token('BBBB')], [float(0, 40)])))
      .toEqual([[0, 40], [10, 40]]);
    // An object starting on the next line: the break's own line is whole.
    for (const clear of ['all', 'left'] as const) {
      expect(placed(lay([token('AAAA'), br(clear), token('BBBB')], [float(0, 40, 10, 60)])))
        .toEqual([[0, 0], [10, 40]]);
    }
  });

  it('left and right clear an object on their side of the break, down to the lowest stacked one', () => {
    expect(placed(lay([token('AAAA'), br('left'), token('BBBB')], [float(0, 40), float(0, 30, 60, 100)])))
      .toEqual([[0, 40], [100, 0]]);
    expect(placed(lay([token('AAAA'), br('right'), token('BBBB')], [float(160, 200)])))
      .toEqual([[0, 0], [60, 0]]);
    // An object only on the other side does not move the text: right clears
    // nothing beside a left object; left in the first region continues in the
    // next region of the line (below).
    expect(placed(lay([token('AAAA'), br('right'), token('BBBB')], [float(0, 40)])))
      .toEqual([[0, 40], [10, 40]]);
    // Later lines are judged on the cleared side only: a right object below
    // does not hold a left clear.
    expect(placed(lay([token('AAAA'), br('left'), token('BBBB')], [float(0, 40), float(160, 200, 0, 120)])))
      .toEqual([[0, 40], [60, 0]]);
  });

  it('left in the first region without an object on its left continues in the next region of the line', () => {
    expect(placed(lay([token('AAAA'), br('left'), token('BBBB')], [float(40, 160)])))
      .toEqual([[0, 0], [0, 160]]);
    // No later region on the line: the next line.
    expect(placed(lay([token('AAAA'), br('left'), token('BBBB')], [float(160, 200)])))
      .toEqual([[0, 0], [10, 0]]);
  });

  it('left beyond the first region is the ordinary break; right and all still clear', () => {
    const segs = (clear: BreakClear) => [token('AAAA '), token('BBBB'), br(clear), token('CCCC')];
    expect(placed(lay(segs('left'), [float(40, 160)]))).toEqual([[0, 0], [0, 160], [10, 0]]);
    expect(placed(lay(segs('right'), [float(40, 160)]))).toEqual([[0, 0], [0, 160], [10, 0]]);
    expect(placed(lay(segs('all'), [float(40, 160)]))).toEqual([[0, 0], [0, 160], [60, 0]]);
  });

  it('mirrors the start side in a right-to-left paragraph', () => {
    // right is the start side: an object on the right of the first region.
    expect(placed(lay([token('AAAA'), br('right'), token('BBBB')], [float(160, 200)], true)))
      .toEqual([[0, 0], [60, 0]]);
    // left is the end side: an object on the left of the break.
    expect(placed(lay([token('AAAA'), br('left'), token('BBBB')], [float(0, 40)], true)))
      .toEqual([[0, 40], [60, 0]]);
    // right without an object on the right: the next region, leftwards.
    expect(placed(lay([token('AAAA'), br('right'), token('BBBB')], [float(40, 160)], true)))
      .toEqual([[0, 160], [0, 0]]);
  });

  it('reads contours with the line-window rules: a touched tight edge, a contour leaving the band', () => {
    // A tight rectangle's bottom edge still holds a line starting on it, so
    // the full line comes one line step later.
    const tight = contour('tight', [[0, 0], [40, 0], [40, 60], [0, 60]]);
    expect(placed(lay([token('AAAA'), br('all'), token('BBBB')], [tight]))).toEqual([[0, 40], [70, 0]]);
    expect(placed(lay([token('AAAA'), br('left'), token('BBBB')], [tight]))).toEqual([[0, 40], [70, 0]]);
    // A through contour that leaves the paragraph band (into the margin)
    // from 20 to 60 frees the line at 20, before the object's bottom.
    const through = contour('through', [[-60, 0], [40, 0], [40, 20], [-20, 20], [-20, 60],
      [40, 60], [40, 80], [-60, 80]]);
    expect(placed(lay([token('AAAA'), br('all'), token('BBBB')], [through]))).toEqual([[0, 40], [20, 0]]);
    expect(placed(lay([token('AAAA'), br('left'), token('BBBB')], [through]))).toEqual([[0, 40], [20, 0]]);
  });

  it('reads a side on the whole band, so an object wrapping on one side still blocks the other', () => {
    // The second object wraps text on its right only (wrapText="right"), so
    // it excludes everything left of it: the left side is not clear at 20.
    const rightOnly = { ...float(40, 50, 20, 60), side: 'right' };
    expect(placed(lay([token('AAAA'), br('left'), token('BBBB')], [float(0, 40, 0, 20), rightOnly])))
      .toEqual([[0, 40], [60, 0]]);
  });

  it('reads the break line on its own band, a hanging first line included', () => {
    // The first object narrows only the hanging part of the first line,
    // which starts at x=-20 (offset 20 from its hanging start).
    expect(placed(lay([token('AAAA'), br('all'), token('BBBB')],
      [float(-40, -20, 0, 20), float(0, 40, 10, 60)], false, -40))).toEqual([[0, 20], [60, 0]]);
  });

  // Every side, direction and first-line indent: the break's region is read
  // at its physical edges, whatever indent the line's origin carries.
  // Scenario `before`: an object at the band's start, the break after it.
  // Scenario `after`: the break in the first region, an object after it,
  // 25 past the start of the region's text (inside a hanging part). A
  // cleared side is read on the window the text takes, so `right` restarts
  // in the window after the object, which has none on its right.
  // Scenario `narrow`: a 5-wide object at the break line's start, and on the
  // next lines a gap at the band's start too narrow for the word.
  // Right-to-left mirrors the band (x -> 200 - x) and the sides.
  describe.each([['none', 0], ['firstLine', 20], ['hanging', -40]] as const)('%s indent', (_, indent) => {
    const mirror = (rtl: boolean, l: number, r: number, top = 0, bottom = 60) =>
      rtl ? float(200 - r, 200 - l, top, bottom) : float(l, r, top, bottom);
    const bandStart = Math.min(0, indent);
    const afterStart = bandStart + Math.max(0, indent) + 25;
    // A hanging part lies outside the next line's band: the narrow object
    // no longer interrupts it.
    const narrowTop = indent < 0 ? 10 : 60;
    it.each([
      // [scenario, clear in left-to-right terms, second line top, its offset]
      ['before', 'left', 60, 0],
      ['before', 'right', 10, 40],
      ['before', 'all', 60, 0],
      ['after', 'left', 0, afterStart + 40],
      ['after', 'right', 10, afterStart + 40],
      ['after', 'all', 60, 0],
      ['narrow', 'left', narrowTop, 0],
      ['narrow', 'right', 10, indent < 0 ? 0 : 5],
      ['narrow', 'all', narrowTop, 0],
    ] as const)('%s, clear=%s', (scenario, clear, top, offset) => {
      for (const rtl of [false, true]) {
        const objects = scenario === 'before' ? [mirror(rtl, bandStart, 40)]
          : scenario === 'after' ? [mirror(rtl, afterStart, afterStart + 40)]
            : [mirror(rtl, bandStart, bandStart + 5, 0, 20), mirror(rtl, 10, 80, 20, 60)];
        const side = rtl ? ({ left: 'right', right: 'left', all: 'all' } as const)[clear] : clear;
        const lines = lay([token('AAAA'), br(side), token('BBBB')], objects, rtl, indent);
        expect.soft(lines[1] && [lines[1].topY, lines[1].xOffset], `${rtl ? 'rtl' : 'ltr'} ${side}`)
          .toEqual([top, rtl ? 0 : offset]);
      }
    });
  });

  // A line of two fragments: the start-side clear continues on the same
  // line, and the following `all` is read on that physical line's band (a
  // hanging part included), not on the band of its later fragment.
  it.each([['none', 0], ['hanging', -80]] as const)('a second clear on a fragment, %s indent', (_, indent) => {
    for (const rtl of [false, true]) {
      const mirror = (l: number, r: number, top: number, bottom: number) =>
        rtl ? float(200 - r, 200 - l, top, bottom) : float(l, r, top, bottom);
      const bandStart = Math.min(0, indent);
      const lines = lay([token('AAAA'), br(rtl ? 'right' : 'left'), token('BBBB'), br('all'), token('CCCC')],
        [mirror(bandStart + 20, bandStart + 30, 0, 20), mirror(0, 40, 10, 60)], rtl, indent);
      const label = rtl ? 'rtl' : 'ltr';
      expect.soft(lines.map((line) => line.topY), label).toEqual([0, 0, 60]);
      expect.soft(lines[2]?.xOffset, label).toBe(0);
    }
  });

  it('stops the restart search at the usable block end', () => {
    // An admission no window meets below the stop line: the stop line is
    // still tested before anything below it.
    const window = computePreparedLineFloatWindow(
      0, 20, 10, 0, 200, prepareFloatWrap([float(0, 40, 0, 500)]), 0, 200, undefined, 20,
      (candidate) => candidate.topY >= 300, { edgeXPts: [0], stopYPt: 300 },
    );
    expect(window).toEqual({ topY: 300, xOffset: 40, maxWidth: 160 });
  });

  it('ends the restart search at the stop line when nothing fits there', () => {
    // Full-width objects from 0 down past the stop line (40): no window at
    // or above it. The search returns the stop line itself (a line that
    // does not fit the region, which pagination moves on) after the same
    // few candidates, however many objects lie below.
    const counts = [20, 40, 80, 160].map((stacked) => {
      const floats = [float(0, 200, 0, 40),
        ...Array.from({ length: stacked }, (_, index) => float(0, 200, 40 + 20 * index, 60 + 20 * index))];
      const { window, diagnostics } = computePreparedLineFloatWindowWithDiagnostics(
        0, 20, 10, 0, 200, prepareFloatWrap(floats), 0, 200, undefined, 20,
        () => true, { edgeXPts: [0, 200], stopYPt: 40 },
      );
      expect(window).toEqual({ topY: 40, xOffset: 0, maxWidth: 200 });
      return diagnostics.evaluatedYCount;
    });
    expect(new Set(counts).size).toBe(1);
    expect(counts[0]).toBeLessThanOrEqual(4);
  }, 20_000);

  it('visits only the objects a candidate band can meet', () => {
    // A table cell has no block end, so a clear=all there searches past every
    // object stacked down its left edge (5-wide, 5-high, touching). Each
    // candidate reads only the objects its band can meet, so the work grows
    // with the objects, not with candidates times objects.
    const visits = [80, 160, 320, 640].map((count) => {
      const floats = Array.from({ length: count }, (_, index) => float(0, 5, 5 * index, 5 * index + 5));
      const { window, diagnostics } = computePreparedLineFloatWindowWithDiagnostics(
        0, 20, 10, 0, 200, prepareFloatWrap(floats), 0, 200, undefined, 20,
        (candidate) => candidate.xOffset === 0 && candidate.maxWidth === 200, { edgeXPts: [0, 200] },
      );
      expect(window).toEqual({ topY: 5 * count, xOffset: 0, maxWidth: 200 });
      expectSearchCost(floats, diagnostics, String(count));
      return walkWork(diagnostics);
    });
    expect(visits[0]!).toBeLessThanOrEqual(80 * 20);
    expect(visits[1]!).toBeLessThanOrEqual(160 * 20);
    expect(visits[1]! / visits[0]!).toBeLessThan(2.2);
    expect(visits[2]! / visits[1]!).toBeLessThan(2.2);
    expect(visits[3]! / visits[2]!).toBeLessThan(2.2);
  }, 20_000);

  it('reads the active-object view only in a hinted search, with the same results', () => {
    // Sweep hints with no edge and no stop change nothing but the objects
    // each candidate reads (activeFloats) and the events of objects beside
    // the band it skips, so the query must equal the
    // ordinary one, also for a negative probe: a tight rectangle's bottom
    // touch (y = 10 below a band at 10 probing -12) still counts.
    let seed = 2562;
    const random = () => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed / 0x7fffffff; };
    const object = (): FloatRect => {
      const top = Math.round(random() * 120);
      const bottom = top + 1 + Math.round(random() * 40);
      const left = Math.round(random() * 180) - 10;
      const right = left + 5 + Math.round(random() * 80);
      const rect = float(left, right, top, bottom);
      if (random() < 0.4) {
        return { ...rect, authoredWrap: random() < 0.5 ? 'tight' : 'through', wrapPolygon: [
          { xPt: left, yPt: top }, { xPt: right, yPt: top },
          { xPt: right, yPt: bottom }, { xPt: left, yPt: bottom }] };
      }
      return random() < 0.2 ? { ...rect, mode: 'topAndBottom', authoredWrap: 'topAndBottom' } : rect;
    };
    const tight: FloatRect = { ...float(0, 60, 0, 10), authoredWrap: 'tight',
      wrapPolygon: [{ xPt: 0, yPt: 0 }, { xPt: 60, yPt: 0 }, { xPt: 60, yPt: 10 }, { xPt: 0, yPt: 10 }] };
    const cases: Array<[FloatRect[], number, number]> = [[[tight], 10, -12]];
    for (let index = 0; index < 600; index += 1) {
      cases.push([Array.from({ length: 1 + Math.floor(random() * 8) }, object),
        Math.round(random() * 140), [10, 3, -4, -12, -30][Math.floor(random() * 5)]!]);
    }
    for (const [floats, top, probe] of cases) {
      const prepared = prepareFloatWrap(floats);
      const query = (hints?: { edgeXPts: [] }) => {
        try {
          return computePreparedLineFloatWindowWithDiagnostics(
            top, 20, probe, 0, 200, prepared, 0, 200, undefined, 20, undefined, hints);
        } catch (error) {
          return String(error);
        }
      };
      const ordinary = query();
      const hinted = query({ edgeXPts: [] });
      if (typeof ordinary === 'string' || typeof hinted === 'string') {
        expect(hinted).toEqual(ordinary);
        continue;
      }
      expect(ordinary.diagnostics.activeFloatVisitCount).toBe(0);
      expect(hinted.window, JSON.stringify({ floats, top, probe })).toEqual(ordinary.window);
      // A hinted search schedules only the events of objects its band can
      // meet (`bandScopedPreparation`): never more than the ordinary one.
      expect(hinted.diagnostics.structuralEventCount).toBeLessThanOrEqual(ordinary.diagnostics.structuralEventCount);
      expect(hinted.diagnostics.contourReadCount).toBeLessThanOrEqual(ordinary.diagnostics.contourReadCount);
      expect({ ...hinted.diagnostics, scheduleOperationCount: 0, scopeVisitCount: 0, scheduleEventReadCount: 0, activeFloatVisitCount: 0, structuralEventCount: 0,
        contourReadCount: ordinary.diagnostics.contourReadCount })
        .toEqual({ ...ordinary.diagnostics, scheduleOperationCount: 0, scopeVisitCount: 0, scheduleEventReadCount: 0, structuralEventCount: 0 });
    }
    const [example] = cases;
    expect(computePreparedLineFloatWindowWithDiagnostics(
      10, 20, -12, 0, 200, prepareFloatWrap(example![0]), 0, 200, undefined, 20, undefined, { edgeXPts: [] },
    ).window.xOffset).toBe(60);
  });

  it('reads distant contour events only once across same-line clear restarts', () => {
    const events = polygonWrap.polygonLineTopEventYPts;
    let reads = 0;
    const spy = vi.spyOn(polygonWrap, 'polygonLineTopEventYPts').mockImplementation((polygon, height, work) => {
      const before = work.scheduleEventReadCount;
      const result = events(polygon, height, work);
      reads += work.scheduleEventReadCount - before;
      return result;
    });
    try {
      const counts = [4, 16, 36, 64].map((n) => {
        reads = 0;
        const floats: FloatRect[] = [];
        const segments: LayoutSeg[] = [];
        const expected = [];
        for (let i = 0; i < n; i++) {
          const x = 20 + 160 * i / n;
          const y = 10 * i;
          floats.push(float(x, x + 1, y, y + 1), contour('through', [
            [195, 700], [198, 700],
            ...Array.from({ length: Math.sqrt(n) }, (_, j) => [197 + j % 2, 701 + j] as const),
            [198, 789], [195, 789],
          ]));
          segments.push(token('A'), br('left'), token('B'), br());
          expected.push([y, 0], [y, x + 1]);
        }
        expect(placed(lay(segments, floats)).slice(0, 2 * n)).toEqual(expected);
        return reads;
      });
      // One ordinary height schedule, two reads per distinct vertex height.
      const base = [32, 192, 576, 1280];
      expect(counts).toEqual(base);
      expect(counts.slice(1).map((count, i) => count / counts[i]!))
        .toEqual(base.slice(1).map((count, i) => count / base[i]!));
    } finally {
      spy.mockRestore();
    }
  }, 20_000);

  it('reports a blocked baseline without consulting a cold or warm schedule', () => {
    const prepared = prepareFloatWrap([float(0, 200), contour('through', [[0, 100], [50, 100], [0, 200]])]);
    const query = (hints?: LineSweepHints) => computePreparedLineFloatWindowWithDiagnostics(
      10, 5, 10, 0, 200, prepared, 0, 200, undefined, 5, undefined, hints);
    for (const warm of [false, true]) {
      if (warm) expect(query().diagnostics.scheduleEventReadCount).toBeGreaterThan(0);
      const { window, diagnostics } = query({ stopYPt: 10 });
      expect(window.topY).toBeGreaterThan(10);
      expect(diagnostics).toMatchObject({ evaluatedYCount: 1, scheduleOperationCount: 0,
        scheduleEventReadCount: 0, contourReadCount: 0 });
      expect(query({ stopYPt: 10, stopIsPageEnd: true }).window).toEqual({ topY: 10, xOffset: 0, maxWidth: 200 });
    }
  });

  it('restarts a clear on the same line on its baseline only, in both directions', () => {
    // An object leaves 20 at the line's start and a 3-wide region at its
    // end, with objects stacked below it. A clear of the start side (left
    // left-to-right, right right-to-left) with nothing on that side goes on
    // in the next region of the break's line (§17.18.3). That region is too
    // narrow, so the text takes the next line as after a plain break, and
    // the restart reads only the break's baseline: the work does not grow
    // with the stacked objects.
    const run = (rtl: boolean, stacked: number) => {
      const span = (left: number, right: number, top: number, bottom: number) =>
        rtl ? float(200 - right, 200 - left, top, bottom) : float(left, right, top, bottom);
      const floats = [span(20, 197, 0, 60),
        ...Array.from({ length: stacked }, (_, index) => span(0, 200, 60 + 20 * index, 80 + 20 * index))];
      const prepared = prepareFloatWrap(floats);
      const reference = { xLeftPt: 0, xRightPt: 200, readingDirection: rtl ? 'rtl' : 'ltr' } as const;
      let evaluated = 0;
      const wrap: WrapLayoutCtx = {
        floats, paraX: 0, startPageY: 0, columnXPt: 0, columnWidthPt: 200,
        readingDirection: reference.readingDirection, pageH: Number.POSITIVE_INFINITY, lineBoxH: () => 10,
        lineWindow: (input) => {
          const { window, diagnostics } = computePreparedLineFloatWindowWithDiagnostics(
            input.topYPt, input.minimumStartWidthPt, input.probeHeightPt, input.paragraphXPt,
            input.maximumWidthPt, prepared, input.columnXPt, input.columnXPt + input.columnWidthPt, reference,
            input.squareMinimumStartWidthPt ?? input.minimumStartWidthPt, input.admitsWindow, input.sweepHints,
          );
          evaluated += diagnostics.evaluatedYCount;
          return { topYPt: window.topY, xOffsetPt: window.xOffset, maximumWidthPt: window.maxWidth };
        },
        clearBreak: (query) => classifyClearBreak(prepared, query, reference),
      };
      const lines = layoutLines(context(), [token('AA'), br(rtl ? 'right' : 'left'), token('BB')], 200, 0, 1, [],
        wrap, {}, 0, undefined, undefined, undefined, undefined, rtl);
      return { placed: placed(lines), evaluated };
    };
    for (const rtl of [false, true]) {
      const results = [20, 40, 80, 160].map((stacked) => run(rtl, stacked));
      for (const { placed: lines } of results) {
        expect(lines, `rtl ${rtl}`).toEqual([[0, rtl ? 180 : 0], [10, rtl ? 180 : 0]]);
      }
      expect(new Set(results.map(({ evaluated }) => evaluated)).size, `rtl ${rtl}`).toBe(1);
    }
  }, 20_000);

  describe('clear search over random object stacks', () => {
    // Square objects on integer coordinates (with some topAndBottom ones)
    // stacked disjoint, nested, overlapping or staggered, at a band edge,
    // inside the band, straddling an edge or outside it (objects the search
    // does not read, which add no candidates), read left to right and right
    // to left, for each cleared side, beside one tight contour outside the
    // band, straddling its edge or inside it (or none), down the whole
    // stack or a third of it. The search (sweep hints with the cleared
    // edges) returns the top the search finds that tests every candidate
    // (no cleared edges in its hints), a top that is admitted. Without
    // a contour taking line steps in the band (none, outside) that is the
    // first admitted top: no top on a 0.5 pt grid before it is admitted.
    type Pattern = 'disjoint' | 'nested' | 'overlapping' | 'staggered';
    type Place = 'edge' | 'interior' | 'straddling' | 'offBand';
    const patterns = ['disjoint', 'nested', 'overlapping', 'staggered'] as const;
    const places = ['edge', 'interior', 'straddling', 'offBand'] as const;
    // Each contour runs down the whole stack or its early, middle or late
    // third: a contour ahead of the search takes line steps there.
    const contours = ['none', ...(['outside', 'straddling', 'inside'] as const).flatMap((side) =>
      (['whole', 'early', 'middle', 'late'] as const).map((part) => `${side} ${part}` as const))] as const;
    const withContour = (floats: FloatRect[], kind: (typeof contours)[number]): FloatRect[] => {
      if (kind === 'none') return floats;
      const [side, part] = kind.split(' ');
      const bottom = Math.max(...floats.map(({ yBottom }) => yBottom));
      const [left, right] = side === 'outside' ? [205, 210] : side === 'straddling' ? [195, 205] : [100, 105];
      const third = Math.round(bottom / 3);
      const [top, end] = part === 'whole' ? [0, bottom] : part === 'early' ? [0, third]
        : part === 'middle' ? [third, 2 * third] : [2 * third, bottom];
      return [contour('tight', [[left, top], [right, top], [right, end], [left, end]]), ...floats];
    };
    let seed = 92;
    const random = () => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed / 0x7fffffff; };
    const stack = (pattern: Pattern, count: number, place: Place): FloatRect[] => Array.from({ length: count }, (_, index) => {
      const atLeft = random() < 0.5;
      const width = 5 + Math.floor(random() * 60);
      const [left, right] = place === 'interior' ? [30 + Math.floor(random() * 60), 110 + Math.floor(random() * 60)]
        : place === 'edge' ? (atLeft ? [0, width] : [200 - width, 200])
          : place === 'offBand' ? (atLeft ? [-5 - width, -5] : [205, 205 + width])
            : atLeft ? [-20, width] : [200 - width, 220];
      const [top, bottom] = pattern === 'disjoint' ? [4 * index, 4 * index + 3]
        : pattern === 'nested' ? [index, 4 * count - index]
          : pattern === 'overlapping' ? [0, 1 + index]
            : [2 * index, 2 * index + 7];
      const rect = float(left, right, top, bottom);
      return random() < 0.05 ? { ...rect, mode: 'topAndBottom', authoredWrap: 'topAndBottom' } : rect;
    });
    const search = (floats: FloatRect[], clear: BreakClear, rtl: boolean, reach: boolean) => {
      const reference = { xLeftPt: 0, xRightPt: 200, readingDirection: rtl ? 'rtl' : 'ltr' } as const;
      const admits = (window: { xOffset: number; maxWidth: number }) =>
        clearSidesFree(clear, window.xOffset, window.xOffset + window.maxWidth, 0, 200);
      const hints: LineSweepHints = {
        edgeXPts: clear === 'left' ? [0] : clear === 'right' ? [200] : [0, 200],
        ...(reach && clear !== 'right' ? { reachLeftPt: 0 } : {}),
        ...(reach && clear !== 'left' ? { reachRightPt: 200 } : {}),
      };
      const prepared = prepareFloatWrap(floats);
      const query = (top: number, given: LineSweepHints) => computePreparedLineFloatWindowWithDiagnostics(
        top, 10, 10, 0, 200, prepared, 0, 200, reference, 10, admits, given);
      return { query, result: query(0, hints) };
    };
    it('finds the first admitted top', () => {
      for (const pattern of patterns) for (const place of places) for (const kind of contours) {
        const floats = withContour(stack(pattern, 2 + Math.floor(random() * 10), place), kind);
        for (const clear of ['left', 'right', 'all'] as const) {
          for (const rtl of [false, true]) {
            const label = JSON.stringify({ pattern, place, kind, clear, rtl, floats: floats.map(({ xLeft, xRight, yTop, yBottom, mode }) =>
              [xLeft, xRight, yTop, yBottom, mode]) });
            const { query, result } = search(floats, clear, rtl, true);
            expect(result.window, label).toEqual(search(floats, clear, rtl, false).result.window);
            const top = result.window.topY;
            const at = (y: number) => query(y, { stopYPt: y + Math.max(Math.abs(y) * Number.EPSILON, Number.MIN_VALUE) })
              .window.topY === y;
            expect(at(top), label).toBe(true);
            if (kind.startsWith('straddling') || kind.startsWith('inside')) continue;
            for (let y = 0; y < top; y += 0.5) expect(at(y), `${label} ${y}`).toBe(false);
          }
        }
      }
    }, 20_000);
    it.each(patterns)('does work near-linear in the objects: %s', (pattern) => {
      // Each stack alone, and beside one object down the whole stack: across
      // the band, inside it, or at its left edge (each keeps a cleared side
      // blocked to its bottom: all for every one, left for the edge one).
      for (const place of places) {
        for (const clear of ['left', 'right', 'all'] as const) {
          for (const cover of ['none', 'full', 'interior', 'edge'] as const) for (const kind of contours) {
            const visits = [20, 40, 80, 160].map((count) => {
              seed = 7;
              const long = { full: float(0, 200, 0, 8 * count), interior: float(100, 105, 0, 8 * count),
                edge: float(0, 5, 0, 8 * count) };
              const floats = withContour(
                cover === 'none' ? stack(pattern, count, place) : [long[cover], ...stack(pattern, count, place)], kind);
              const { diagnostics } = search(floats, clear, false, true).result;
              expectSearchCost(floats, diagnostics, `${pattern} ${place} ${count}`);
              return [walkWork(diagnostics), floats.length] as const;
            });
            // A bound in the objects themselves (a ratio between sizes
            // would also move with where each random stack lets the line in).
            for (const [reads, objects] of visits) {
              expect(reads, `${pattern} ${place} ${clear} ${cover} ${kind} ${objects}`)
                .toBeLessThanOrEqual(8 * objects + 64);
            }
          }
        }
      }
    }, 20_000);
  });

  describe('clear search over random wraps, contours and least widths', () => {
    // Objects of every wrap kind on a 200-wide band in a 260-wide column
    // (30 either side): square rectangles (some bounding their gaps with a
    // least width, some `bandStartInclusive`, some with an exempt line),
    // topAndBottom ones, and tight and through contours: rectangles,
    // L shapes whose bar crosses the band only at the top (the rest of the
    // contour has left it), triangles and sloped quadrilaterals. They stand
    // in the band, across either edge, beside the band inside the column, or
    // outside the column, on quarter-point and decimal coordinates, wrapped
    // on both sides, one side or the largest.
    type Shape = 'rect' | 'bar' | 'triangle' | 'slope';
    const generator = (start: number, degenerate = false) => {
      let seed = start;
      const random = () => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed / 0x7fffffff; };
      const pick = <T,>(values: readonly T[]): T => values[Math.floor(random() * values.length)]!;
      const coordinate = (value: number) => pick([Math.round(value), Math.round(value * 4) / 4, Math.round(value * 10) / 10]);
      const object = (top: number, bottom: number): FloatRect => {
        // Some objects have no width, and some contours no area.
        const width = degenerate && random() < 0.15 ? 0 : coordinate(4 + random() * 70);
        const left = coordinate(pick([
          () => random() * (200 - width), () => -width / 2, () => 200 - width / 2,
          () => -28, () => 202, () => -60 - width, () => 240,
          () => 0, () => 200 - width,
        ])());
        const right = left + width;
        const side = pick(['bothSides', 'bothSides', 'bothSides', 'left', 'right', 'largest']);
        const kind = random();
        if (kind < 0.08) return { ...float(left, right, top, bottom), mode: 'topAndBottom', authoredWrap: 'topAndBottom' };
        if (kind < 0.55) {
          return { ...float(left, right, top, bottom), side,
            ...(random() < (degenerate ? 0.3 : 0.12) ? { leastBoundedGapPt: coordinate(5 + random() * 120) } : {}),
            ...(random() < 0.08 ? { bandStartInclusive: true as const } : {}),
            ...(random() < 0.08 ? { exemptLineTopPt: coordinate(top + random() * (bottom - top)) } : {}) };
        }
        const wrap = random() < 0.5 ? 'tight' : 'through';
        const shape = pick<Shape>(['rect', 'bar', 'triangle', 'slope']);
        const bar = top + (bottom - top) / 8;
        const inset = left + (right - left) * 0.75;
        const points: Array<readonly [number, number]> = shape === 'rect'
          ? [[left, top], [right, top], [right, bottom], [left, bottom]]
          : shape === 'bar'
            ? (random() < 0.5
              ? [[left, top], [right, top], [right, bottom], [inset, bottom], [inset, bar], [left, bar]]
              : [[left, top], [right, top], [right, bar], [left + (right - left) / 4, bar],
                [left + (right - left) / 4, bottom], [left, bottom]])
            : shape === 'triangle'
              ? pick([
                [[left, top], [right, top], [left, bottom]], [[left, top], [right, top], [right, bottom]],
                [[left, top], [right, bottom], [left, bottom]], [[right, top], [right, bottom], [left, bottom]],
              ] as const)
              : [[left, top], [right - (right - left) / 3, top], [right, bottom], [left + (right - left) / 3, bottom]];
        return { ...contour(wrap, points), side,
          ...(degenerate && random() < 0.1 ? { leastBoundedGapPt: coordinate(5 + random() * 60) } : {}),
          ...(wrap === 'tight' && random() < 0.15 ? { topEdgeInclusiveFromYPt: top - 10 } : {}) };
      };
      return { random, pick, coordinate, object };
    };
    const search = (
      floats: FloatRect[], clear: BreakClear, rtl: boolean, stepThroughPolygons: boolean, probe: number,
      required: number, reach: boolean, stop?: number,
    ) => {
      const reference = { xLeftPt: 0, xRightPt: 200, readingDirection: rtl ? 'rtl' : 'ltr', stepThroughPolygons } as const;
      const hints: LineSweepHints = {
        edgeXPts: clear === 'left' ? [0] : clear === 'right' ? [200] : [0, 200],
        ...(stop === undefined ? {} : { stopYPt: stop }),
        ...(reach && clear !== 'right' ? { reachLeftPt: 0 } : {}),
        ...(reach && clear !== 'left' ? { reachRightPt: 200 } : {}),
      };
      try {
        return computePreparedLineFloatWindowWithDiagnostics(
          0, required, probe, 0, 200, prepareFloatWrap(floats), -30, 230, reference, required,
          (window) => (stop !== undefined && window.topY >= stop)
            || clearSidesFree(clear, window.xOffset, window.xOffset + window.maxWidth, 0, 200), hints);
      } catch (error) {
        return String(error);
      }
    };

    // `degenerate`: also objects without width (a zero-width rectangle, a
    // contour without area, which a line window does not count), contours
    // with a least width, and more rectangles with one, so that most
    // searches measure a gap between two objects.
    it.each([[2600, false], [2618, true]] as const)('returns the window of the search that tests every candidate (seed %i, degenerate %s)', (seed, degenerate) => {
      const { random, pick, coordinate, object } = generator(seed, degenerate);
      for (let trial = 0; trial < 200; trial += 1) {
        const pattern = pick(['disjoint', 'nested', 'overlapping', 'staggered', 'free'] as const);
        const count = 1 + Math.floor(random() * 9);
        const floats = Array.from({ length: count }, (_, index) => {
          const [top, bottom] = pattern === 'disjoint' ? [6 * index, 6 * index + 5]
            : pattern === 'nested' ? [index, 8 * count - index]
              : pattern === 'overlapping' ? [0, 2 + 3 * index]
                : pattern === 'staggered' ? [3 * index, 3 * index + 11]
                  : [random() * 60, 0];
          const start = coordinate(top);
          return object(start, pattern === 'free' ? start + coordinate(1 + random() * 50) : coordinate(bottom));
        }).filter(({ yBottom, yTop }) => yBottom > yTop);
        const probe = pick([10, 10, 3, 0.7, 12.3]);
        const required = pick([10, 10, 1, 35, 150, 199, 200]);
        const stop = random() < 0.2 ? coordinate(random() * 80) : undefined;
        for (const clear of ['left', 'right', 'all'] as const) {
          const rtl = random() < 0.5;
          const step = random() < 0.5;
          const every = search(floats, clear, rtl, step, probe, required, false, stop);
          const skipping = search(floats, clear, rtl, step, probe, required, true, stop);
          const label = JSON.stringify({ floats, clear, rtl, step, probe, required, stop });
          if (typeof every === 'string' || typeof skipping === 'string') {
            expect(skipping, label).toEqual(every);
            continue;
          }
          expect(skipping.window, label).toEqual(every.window);
          expect(skipping.diagnostics.evaluatedYCount, label).toBeLessThanOrEqual(every.diagnostics.evaluatedYCount);
          expectCoverCost(floats, skipping.diagnostics, every.diagnostics, label);
        }
      }
    }, 20_000);

    const patterns = ['disjoint', 'nested', 'overlapping', 'staggered'] as const;
    const keepers = ['none', 'square', 'topAndBottom', 'through', 'through slope', 'tight', 'through bar'] as const;
    const keeper = (kind: (typeof keepers)[number], clear: BreakClear, bottom: number): FloatRect[] => {
      // On the cleared side (the left for `all`).
      const [l, r] = clear === 'right' ? [160, 200] : [0, 40];
      switch (kind) {
        case 'none': return [];
        case 'square': return [float(l, r, 0, bottom)];
        case 'topAndBottom': return [{ ...float(l, r, 0, bottom), mode: 'topAndBottom', authoredWrap: 'topAndBottom' }];
        case 'through': return [contour('through', [[l, 0], [r, 0], [r, bottom], [l, bottom]])];
        case 'through slope': return [contour('through', [[l - 20, 0], [r, 0], [r + 20, bottom], [l, bottom]])];
        case 'tight': return [contour('tight', [[l, 0], [r, 0], [r, bottom], [l, bottom]])];
        case 'through bar': return [contour('through', clear === 'right'
          ? [[150, 0], [260, 0], [260, bottom], [230, bottom], [230, bottom / 8], [150, bottom / 8]]
          : [[-60, 0], [50, 0], [50, bottom / 8], [-30, bottom / 8], [-30, bottom], [-60, bottom]])];
      }
    };
    const stacks = function* (pattern: (typeof patterns)[number], count: number) {
      const { object, coordinate } = generator(17);
      const stack = Array.from({ length: count }, (_, index) => {
        const [top, bottom] = pattern === 'disjoint' ? [4 * index, 4 * index + 3]
          : pattern === 'nested' ? [index, 4 * count - index]
            : pattern === 'overlapping' ? [0, 1 + index]
              : [2 * index, 2 * index + 7];
        return object(coordinate(top), coordinate(bottom));
      }).filter(({ yBottom, yTop }) => yBottom > yTop);
      for (const kind of keepers) for (const clear of ['left', 'right', 'all'] as const) {
        const floats = [...keeper(kind, clear, 4 * count), ...stack];
        for (const step of [false, true]) {
          yield { floats, clear, step, label: `${pattern} ${kind} ${clear} ${step} ${count}` };
        }
      }
    };

    it('agrees with every candidate for each object keeping the line out', () => {
      for (const pattern of patterns) for (const { floats, clear, step, label } of stacks(pattern, 20)) {
        const result = search(floats, clear, false, step, 10, 10, true);
        const every = search(floats, clear, false, step, 10, 10, false);
        if (typeof result === 'string') throw new Error(result);
        if (typeof every === 'string') throw new Error(every);
        expect(every.window, label).toEqual(result.window);
        expectCoverCost(floats, result.diagnostics, every.diagnostics, label);
      }
    }, 20_000);

    it.each(patterns)(
      'does O(n log n) work in the objects, whatever one object keeps the line out: %s', (pattern) => {
        // 20 to 160 random objects down a stack, alone or beside one
        // object that keeps the cleared side blocked down the whole stack: a
        // square rectangle, a topAndBottom one, a through contour (a
        // rectangle, or one sloping along the band's edge), a tight contour
        // (which takes line steps all the way), or a through L whose bar
        // leaves the band after the first eighth. An object the search does
        // not test the tops of costs O(log n) work, so the work is
        // O(n log n), not objects times candidates.
        for (const count of [20, 40, 80, 160]) {
          for (const { floats, clear, step, label } of stacks(pattern, count)) {
            const result = search(floats, clear, false, step, 10, 10, true);
            if (typeof result === 'string') throw new Error(result);
            expectSearchCost(floats, result.diagnostics, label);
          }
        }
      }, 20_000);
  });

  it('reads no object beside the band that an ended least width keeps in the search', () => {
    // A through contour 100 in keeps the full-width line out down to its
    // bottom. A rectangle with a least width (FloatRect.leastBoundedGapPt)
    // ended above the first line, but through it the objects of the column
    // beside the band (205 to 225, in a column to 230) take part in every
    // line window. The search tests no top the contour refuses, so their
    // ends are no candidates of it: the work is O(n log n) in them.
    const runs = [80, 160, 320, 640].map((count) => {
      const floats = [
        contour('through', [[100, 0], [105, 0], [105, count + 10], [100, count + 10]]),
        { ...float(210, 220, -20, -5), leastBoundedGapPt: 20 },
        ...Array.from({ length: count }, (_, index) => float(205, 225, 0, 1 + index)),
      ];
      const { window, diagnostics } = computePreparedLineFloatWindowWithDiagnostics(
        0, 10, 10, 0, 200, prepareFloatWrap(floats), -30, 230, undefined, 10,
        (candidate) => clearSidesFree('all', candidate.xOffset, candidate.xOffset + candidate.maxWidth, 0, 200),
        { edgeXPts: [0, 200], reachLeftPt: 0, reachRightPt: 200 },
      );
      expect(window).toEqual({ topY: count + 10, xOffset: 0, maxWidth: 200 });
      expectSearchCost(floats, diagnostics, `${count}`);
      return workOf(diagnostics);
    });
    expect(runs[1]! / runs[0]!).toBeLessThan(2.5);
    expect(runs[2]! / runs[1]!).toBeLessThan(2.5);
    expect(runs[3]! / runs[2]!).toBeLessThan(2.5);
  }, 20_000);

  describe('clear search beside a least width measured between two objects', () => {
    // A rectangle of the band with a least width (FloatRect
    // .leastBoundedGapPt) of 20 bounds the gap at the cleared edge, 16 wide
    // on the band, and the objects of a stack beyond that edge bound it on
    // its other side, 2 past the band: 18 between them, less than the least
    // width, until the last of the stack ends. No single object refuses the
    // line; the search measures that gap between the objects that bound it
    // (`clearRefusalCover`), so it tests the first top and the answer, in
    // O(n log n) work, where the ordinary search of the same band takes its
    // first top.
    const kinds = ['square', 'square stairs', 'square hidden', 'tight', 'through slope', 'zero width'] as const;
    const stack = (kind: (typeof kinds)[number], clear: 'left' | 'right', count: number): FloatRect[] => {
      // Mirrored for clear=left: x -> 200 - x.
      const at = (left: number, right: number): [number, number] => clear === 'right' ? [left, right] : [200 - right, 200 - left];
      const points = (corners: ReadonlyArray<readonly [number, number]>) =>
        corners.map(([x, y]) => [clear === 'right' ? x : 200 - x, y] as const);
      const bounding = { ...float(...at(60, 184), 0, count + 50), leastBoundedGapPt: 20 };
      const beside = Array.from({ length: count }, (_, index): FloatRect => {
        const bottom = 1 + index;
        switch (kind) {
          case 'square': return float(...at(202, 225), 0, bottom);
          // Each nearer than the last, from later tops.
          case 'square stairs': return float(...at(203.5 - index / count, 225), index / 2, count);
          // Another object of the band hides the bounding rectangle's edge
          // from 30: the gap is then measured from that object, which asks
          // no least width, and holds the line.
          case 'square hidden': return float(...at(202, 225), 0, bottom);
          case 'tight': return contour('tight', points([[202, 0], [225, 0], [225, bottom], [202, bottom]]));
          case 'through slope': return contour('through', points([[202, 0], [225, 0], [228, bottom], [203, bottom]]));
          case 'zero width': return float(...at(202, 202), 0, bottom);
        }
      });
      const hiding = kind === 'square hidden' ? [float(...at(150, 185), 30, count / 2)] : [];
      return [bounding, ...hiding, ...beside];
    };
    const run = (floats: FloatRect[], clear: 'left' | 'right', reach: boolean) =>
      computePreparedLineFloatWindowWithDiagnostics(
        0, 10, 10, 0, 200, prepareFloatWrap(floats), -30, 230, undefined, 10,
        (candidate) => clearSidesFree(clear, candidate.xOffset, candidate.xOffset + candidate.maxWidth, 0, 200),
        { edgeXPts: [clear === 'left' ? 0 : 200], ...(reach ? (clear === 'left' ? { reachLeftPt: 0 } : { reachRightPt: 200 }) : {}) },
      );
    const cases = kinds.flatMap((kind) => [[kind, 'right'], [kind, 'left']] as const);
    it('agrees with every candidate for each least-width boundary on both sides', () => {
      for (const [kind, clear] of cases) {
        const floats = stack(kind, clear, 80);
        expect(run(floats, clear, true).window, `${kind} ${clear}`).toEqual(run(floats, clear, false).window);
      }
    }, 20_000);

    it.each(cases)(
      'does O(n log n) work in the objects: %s, clear=%s', (kind, clear) => {
        const runs = [80, 160, 320, 640].map((count) => {
          const floats = stack(kind, clear, count);
          const { window, diagnostics } = run(floats, clear, true);
          const ordinary = computePreparedLineFloatWindowWithDiagnostics(
            0, 10, 10, 0, 200, prepareFloatWrap(floats), -30, 230, undefined, 10);
          expect(ordinary.window.topY).toBe(0);
          if (kind === 'square' || kind === 'zero width') {
            expect(window).toEqual({ topY: count, xOffset: clear === 'right' ? 184 : 0, maxWidth: 16 });
          }
          if (kind === 'square hidden') expect(window.topY).toBeLessThan(40);
          // The cover is built within what the tests have read, so it
          // follows them in rounds that double: O(log n) tests.
          expect(diagnostics.evaluatedYCount, `${count}`).toBeLessThanOrEqual(4);
          expectSearchCost(floats, diagnostics, `${count}`);
          return workOf(diagnostics);
        });
        // O(n log n): doubling the objects little more than doubles the work.
        expect(runs[1]! / runs[0]!).toBeLessThan(2.5);
        expect(runs[2]! / runs[1]!).toBeLessThan(2.5);
        expect(runs[3]! / runs[2]!).toBeLessThan(2.5);
      }, 20_000);
  });

  it('projects no contour that a topAndBottom object or the stop line keeps the line from', () => {
    // The search starts at 312 and stops at 313 (the body's end), on a
    // 240-high band. A topAndBottom object from 314 to 800 refuses every
    // top the search can test, and 8 to 64 through contours from 315 to
    // 379, zigzags of 16 to 128 segments, lie on the same bands. The
    // search that tests every candidate projects none of them: its test ends
    // at the topAndBottom object. Neither does the cover: a contour all of
    // whose tops an object already refuses is never projected, and nothing
    // starting past the stop line is taken.
    for (const count of [8, 16, 32, 64]) for (const segments of [16, 32, 64, 128]) {
      const contours = Array.from({ length: count }, (_, index) => {
        const x = 30 + index % 90;
        return contour('through', [[x, 315],
          ...Array.from({ length: segments + 1 }, (_, vertex) =>
            [x + (vertex % 2 === 1 ? 5 : 3.75), 315 + 64 * vertex / segments] as const),
          [x, 379]]);
      });
      const floats: FloatRect[] = [
        { ...float(0, 10, 314, 800), mode: 'topAndBottom', authoredWrap: 'topAndBottom' }, ...contours];
      const prepared = prepareFloatWrap(floats);
      const query = (cover: boolean) => computePreparedLineFloatWindowWithDiagnostics(
        312, 1, 240, 0, 468, prepared, 0, 468, undefined, 1,
        (candidate) => clearSidesFree('all', candidate.xOffset, candidate.xOffset + candidate.maxWidth, 0, 468),
        { stopYPt: 313, edgeXPts: [0, 468], ...(cover ? { reachLeftPt: 0, reachRightPt: 468 } : {}) });
      const cold = query(false);
      const every = query(false);
      const covered = query(true);
      const label = `${count} ${segments}`;
      expect(covered.window, label).toEqual(every.window);
      expect(covered.window.topY, label).toBe(313);
      // Cold scheduling shifts both orders once, without projecting a band.
      expect(cold.window, label).toEqual(every.window);
      expect(cold.diagnostics.scheduleEventReadCount, label).toBe(2 * count * (segments + 1));
      expect(cold.diagnostics.contourReadCount, label).toBe(0);
      expect(every.diagnostics.scheduleEventReadCount, label).toBe(0);
      expect(covered.diagnostics.scheduleEventReadCount, label).toBe(0);
      expect(every.diagnostics.scheduleOperationCount, label).toBeLessThan(count * (2 * Math.ceil(Math.log2(segments + 2)) + 16));
      expect(every.diagnostics.contourReadCount, label).toBe(0);
      expect(covered.diagnostics.contourReadCount, label).toBe(0);
      expectCoverCost(floats, covered.diagnostics, every.diagnostics, label);
    }
  }, 20_000);

  describe('clear search work beside objects it cannot be refused by', () => {
    const band = 468;
    const run = (floats: FloatRect[], top: number, probe: number, stop: number) => {
      const prepared = prepareFloatWrap(floats);
      const query = (cover: boolean) => computePreparedLineFloatWindowWithDiagnostics(
        top, 1, probe, 0, band, prepared, 0, band, undefined, 1,
        (candidate) => clearSidesFree('all', candidate.xOffset, candidate.xOffset + candidate.maxWidth, 0, band),
        { stopYPt: stop, edgeXPts: [0, band], ...(cover ? { reachLeftPt: 0, reachRightPt: band } : {}) });
      // Once to warm the preparation's caches, as a paragraph's later lines find them.
      const cold = query(false);
      query(true);
      return { cold, every: query(false), covered: query(true) };
    };
    const sequence = () => {
      let seed = 21;
      return () => {
        seed = (Math.imul(1664525, seed) + 1013904223) >>> 0;
        return seed / 2 ** 32;
      };
    };
    const box = (wrap: 'tight' | 'through', top: number) =>
      contour(wrap, [[40, top], [50, top], [50, top + 8], [40, top + 8]]);

    it('drops contours a topAndBottom object refuses every top of, in O(n log n)', () => {
      // The short-body case with the contours' tops spread over 315 to 379:
      // every top they could matter at is refused by the topAndBottom
      // object, so each is dropped where it stands, unread and without
      // entering the heap of started contours.
      for (const count of [128, 512, 2048, 8192]) {
        const random = sequence();
        const floats: FloatRect[] = [
          { ...float(0, 40, 314, 800), mode: 'topAndBottom', authoredWrap: 'topAndBottom' },
          ...Array.from({ length: count }, () => box('through', 315 + random() * 64))];
        const { every, covered } = run(floats, 312, 240, 313);
        expect(covered.window, `${count}`).toEqual(every.window);
        expect(covered.window.topY, `${count}`).toBe(313);
        expect(covered.diagnostics.contourReadCount, `${count}`).toBe(0);
        expect(covered.diagnostics.coverHeapOperationCount, `${count}`).toBe(0);
        expectCoverCost(floats, covered.diagnostics, every.diagnostics, `${count}`);
      }
    }, 20_000);

    it('does not sort or read the tight contours below the stop line', () => {
      // A 5-high band from 0 that stops at 10, beside a rectangle to 20,
      // and tight rectangles from 50 down: none can meet a band the search
      // tests, so neither the cover nor the line-step index holds them.
      for (const count of [128, 512, 2048, 8192]) {
        const random = sequence();
        const floats: FloatRect[] = [
          float(0, 10, 0, 20), ...Array.from({ length: count }, () => box('tight', 50 + random() * 650))];
        const { every, covered } = run(floats, 0, 5, 10);
        expect(covered.window, `${count}`).toEqual(every.window);
        expect(covered.window.topY, `${count}`).toBe(10);
        expect(covered.diagnostics.contourReadCount, `${count}`).toBe(0);
        expect(covered.diagnostics.coverSortComparisonCount, `${count}`).toBe(0);
        expect(covered.diagnostics.coverHeapOperationCount, `${count}`).toBe(0);
        expectCoverCost(floats, covered.diagnostics, every.diagnostics, `${count}`);
      }
    }, 20_000);

    const checkWork = (label: string, size: number, covered: SearchDiagnostics, every: SearchDiagnostics) => {
      const budget = size * Math.log2(size + 2);
      for (const diagnostics of [covered, every]) {
        expect(workOf(diagnostics) / budget, label).toBeLessThanOrEqual(COVER_COST_C);
      }
    };

    it('inserts disjoint refusals in reverse crossing order without shifting a suffix', () => {
      for (const count of [128, 256, 512, 1024]) {
        const bottom = 5 * (count + 1);
        const floats = [float(0, 0.25, 0, 1), ...Array.from({ length: count }, (_, i) => {
          const x = -5 * (count - i);
          return contour('through', [[x, 0], [x + 0.25, 0], [x + bottom + 0.25, bottom], [x + bottom, bottom]]);
        })];
        const prepared = prepareFloatWrap(floats);
        const query = (cover: boolean) => computePreparedLineFloatWindowWithDiagnostics(
          0, 1, 1, 0, 2, prepared, 0, 2,
          { xLeftPt: 0, xRightPt: 2, readingDirection: 'ltr', stepThroughPolygons: true }, 1,
          (candidate) => clearSidesFree('all', candidate.xOffset, candidate.xOffset + candidate.maxWidth, 0, 2),
          { edgeXPts: [0, 2], ...(cover ? { reachLeftPt: 0, reachRightPt: 2 } : {}) });
        const covered = query(true);
        const every = query(false);
        expect(covered.window).toEqual(every.window);
        expect(covered.window.topY).toBe(1);
        expect(covered.diagnostics.evaluatedYCount).toBe(2);
        expect(covered.diagnostics.coverTreeOperationCount).toBeGreaterThan(count);
        checkWork(`strips ${count}`, sizeOf(floats), covered.diagnostics, every.diagnostics);
      }
    }, 20_000);

    const clearQuery = (prepared: ReturnType<typeof prepareFloatWrap>, top: number, stop: number,
      cover = true, probe = 5, width = 200, through = true) =>
      computePreparedLineFloatWindowWithDiagnostics(
        top, 1, probe, 0, width, prepared, 0, 200,
        { xLeftPt: 0, xRightPt: 200, readingDirection: 'ltr', stepThroughPolygons: through }, 1,
        (candidate) => clearSidesFree('all', candidate.xOffset, candidate.xOffset + candidate.maxWidth, 0, width),
        { stopYPt: stop, edgeXPts: [0, width], ...(cover ? { reachLeftPt: 0, reachRightPt: width } : {}) });
    const distant = (count: number, top = 400) => contour('through', [[100, top],
      ...Array.from({ length: count }, (_, i) => [110 + i % 2, top + i] as const), [100, top + count - 1]]);

    it('reuses one height schedule after disjoint warm-ups for clear and ordinary lines', () => {
      for (const count of [32, 64, 128, 256]) {
        const floats = [float(0, 10, 0, 10), ...Array.from({ length: count }, (_, i) => {
          const y = 100 + 32 * i;
          return contour('through', [[100, y], [110, y], [110, y + 8], [100, y + 8]]);
        })];
        const warm = () => {
          const prepared = prepareFloatWrap(floats);
          for (let i = 0; i < count; i += 1) {
            const y = 100 + 32 * i;
            clearQuery(prepared, y, y + 1);
          }
          return prepared;
        };
        const clear = clearQuery(warm(), 0, 100 + 32 * count);
        const ordinary = computePreparedLineFloatWindowWithDiagnostics(0, 1, 5, 0, 200, warm());
        expect(clear.window.topY).toBe(10);
        expect(clear.diagnostics.evaluatedYCount).toBe(2);
        expect(clear.diagnostics.scheduleOperationCount).toBeLessThanOrEqual(4 * count);
        expect(clear.diagnostics.scheduleEventReadCount).toBe(0);
        expect(ordinary.window).toEqual({ topY: 0, xOffset: 10, maxWidth: 190 });
        // The merge base only looks up the cached schedule when the first candidate fits.
        expect(ordinary.diagnostics.evaluatedYCount).toBe(1);
        expect(ordinary.diagnostics.scheduleOperationCount).toBe(0);
      }
    }, 20_000);

    it('bounds warm jumps by the events before the stop', () => {
      const costs = new Set<number>();
      for (const count of [64, 128, 256, 512, 1024]) {
        const prepared = prepareFloatWrap([float(0, 10, 0, 10), distant(count)]);
        clearQuery(prepared, 0, 440 + count);
        const covered = clearQuery(prepared, 0, 20);
        expect(covered.window).toEqual(clearQuery(prepared, 0, 20, false).window);
        expect(covered.window.topY).toBe(10);
        expect(covered.diagnostics.evaluatedYCount).toBe(2);
        expect(covered.diagnostics.contourReadCount).toBe(0);
        costs.add(workOf(covered.diagnostics));
      }
      expect(costs.size).toBe(1);
    }, 20_000);

    it('queries overlapping ranges without rereading shifted events', () => {
      const floats = [float(0, 10, 0, 10), distant(1024), float(500, 510)];
      const prepared = prepareFloatWrap(floats);
      expect(clearQuery(prepared, 0, 1464).diagnostics.scheduleEventReadCount).toBe(2048);
      for (const top of [1, 0, 1, 0]) {
        const result = clearQuery(prepared, top, 1464 + top);
        expect(result.diagnostics.scheduleEventReadCount).toBe(0);
        expect(result.window.topY).toBe(10);
        expect(result.window).toEqual(clearQuery(prepared, top, 1464 + top, false).window);
      }
    }, 20_000);

    it('seeks between two distant tails without rereading either contour', () => {
      for (const count of [64, 128, 256, 512, 1024]) {
        const prepared = prepareFloatWrap([float(0, 10, 10000, 10010), distant(count), distant(count, 10400)]);
        clearQuery(prepared, 0, 10001);
        clearQuery(prepared, 10019, 15000);
        const result = clearQuery(prepared, 10000, 10020);
        expect(result.window.topY).toBe(10010);
        expect(result.window).toEqual(clearQuery(prepared, 10000, 10020, false).window);
        expect(result.diagnostics.scheduleEventReadCount).toBe(0);
        expect(result.diagnostics.scheduleOperationCount).toBeLessThanOrEqual(2 * Math.ceil(Math.log2(count)) + 22);
      }
    }, 20_000);

    it('queries disjoint ranges in either direction and isolates geometry, height and band changes', () => {
      for (const bottom of [402, 413]) {
        const floats = [float(0, 10, 390, bottom), distant(64), float(500, 510)];
        const prepared = prepareFloatWrap(floats);
        let reads = 0;
        for (const [top, stop] of [[420, 435], [450, 470], [391, 410], [405, 455], [390, 470]] as const) {
          const result = clearQuery(prepared, top, stop);
          reads += result.diagnostics.scheduleEventReadCount;
          expect(result.window).toEqual(clearQuery(prepareFloatWrap(floats), top, stop, false).window);
        }
        expect(reads).toBe(128);
        for (const [height, width, through] of [[7, 200, true], [5, 80, true], [5, 200, false], [5, 200, true]] as const) {
          const fresh = clearQuery(prepareFloatWrap(floats), 391, 470, false, height, width, through);
          const warm = clearQuery(prepared, 391, 470, true, height, width, through);
          expect(warm.window).toEqual(fresh.window);
          expect(warm.diagnostics.scheduleEventReadCount).toBe(height === 7 ? 128 : 0);
        }
      }
    }, 20_000);

    it('reuses horizontal membership and line steps at later cursors', () => {
      const floats = [float(0, 10, 0, 10), float(500, 510),
        ...Array.from({ length: 128 }, (_, i) => box('through', 40 + i))];
      const prepared = prepareFloatWrap(floats);
      const warm = clearQuery(prepared, 0, 200);
      expect(warm.diagnostics.scopeVisitCount).toBe(130);
      expect(warm.diagnostics.steppingEntryCount).toBe(128);
      for (const top of [1, 2, 3]) {
        const result = clearQuery(prepared, top, 200);
        expect(result.window).toEqual(clearQuery(prepared, top, 200, false).window);
        expect(result.diagnostics).toMatchObject({ scopeVisitCount: 0, steppingEntryCount: 0, scheduleEventReadCount: 0 });
      }
    }, 20_000);

    it('seeks past a distant tail once, including with an off-band square', () => {
      for (const count of [64, 128, 256, 512, 1024]) for (const scoped of [false, true]) {
        const floats = [contour('through', [[100, 0], [110, 0],
          ...Array.from({ length: count }, (_, i) => [110 + i % 2, 40 + i] as const), [100, 39 + count]])];
        if (scoped) floats.push(float(500, 510));
        const { every, covered, cold } = run(floats, 0, 5, 10);
        expect(covered.window).toEqual(every.window);
        expect(covered.window.topY).toBe(10);
        // Charge the full sort once per height. Later queries only seek
        // to the intersecting span and the two ends of the event window.
        const depth = Math.ceil(Math.log2(count + 1));
        expect(cold.diagnostics.scheduleEventReadCount).toBe(2 * (count + 1));
        expect(cold.diagnostics.scheduleOperationCount).toBeLessThan(4 * (count + 1) * depth);
        expect(every.diagnostics.scheduleEventReadCount).toBe(0);
        expect(covered.diagnostics.scheduleEventReadCount).toBe(0);
        expect(every.diagnostics.scheduleOperationCount).toBeLessThanOrEqual(10);
        checkWork(`tail ${count} ${scoped}`, floats.length + 3 + 2 * depth, covered.diagnostics, every.diagnostics);
      }
    }, 20_000);

    it('reuses each scoped event order across alternating indents', () => {
      const prepared = prepareFloatWrap([float(500, 510), float(467.5, 469), contour('through', [[100, 0], [110, 0],
        ...Array.from({ length: 1024 }, (_, i) => [110 + i % 2, 40 + i] as const), [100, 1063]])]);
      const query = (width: number) => computePreparedLineFloatWindowWithDiagnostics(
        0, 1, 5, 0, width, prepared, 0, band, undefined, 1, () => true,
        { stopYPt: 1128, edgeXPts: [0, width] });
      query(band);
      query(467);
      for (const width of [467, 468, 467, 468]) {
        expect(query(width).diagnostics.scheduleOperationCount).toBeLessThan(10);
      }
    }, 20_000);

    it('follows alternating least-width and direct refusals only once', () => {
      for (const count of [128, 256, 512, 1024]) {
        const floats = Array.from({ length: count }, (_, i) => {
          const t = 2 * i;
          const b = t + 2;
          return [i % 2 ? { ...float(1.5, 2, t, b), leastBoundedGapPt: 2 } : float(0, 1, t, b),
            contour('tight', [[100, t], [110, t], [110, b], [100, b]])];
        }).flat();
        const prepared = prepareFloatWrap(floats);
        const query = (cover: boolean) => computePreparedLineFloatWindowWithDiagnostics(
          0, 1, 1, 0, 200, prepared, 0, 200, undefined, 1, (candidate) => candidate.xOffset === 0,
          { stopYPt: 2 * count + 2, edgeXPts: [0], ...(cover ? { reachLeftPt: 0 } : {}) });
        const covered = query(true);
        const every = query(false);
        expect(covered.window).toEqual(every.window);
        expect(covered.window.topY).toBe(2 * count);
        expectCoverCost(floats, covered.diagnostics, every.diagnostics, String(count));
      }
    }, 20_000);

    it('bounds repeated span reads on tall bands during least-width lookahead', () => {
      for (const count of [128, 256, 512, 1024]) {
        const floats = [float(0, 1, 0, 1),
          ...Array.from({ length: count }, () => ({ ...float(190, 199, 0, 200), leastBoundedGapPt: 1 })),
          contour('through', [[100, 0], [110, 0],
            ...Array.from({ length: count }, (_, i) => [110 + i % 2, 1 + 20 * i / count] as const), [100, 21]])];
        const prepared = prepareFloatWrap(floats);
        const query = (cover: boolean) => computePreparedLineFloatWindowWithDiagnostics(
          0, 1, 100, 0, 200, prepared, 0, 200, undefined, 1, (candidate) => candidate.xOffset === 0,
          { stopYPt: 110, edgeXPts: [0], ...(cover ? { reachLeftPt: 0 } : {}) });
        const every = query(false);
        const covered = query(true);
        expect(covered.window).toEqual(every.window);
        expect(covered.window.topY).toBe(1);
        expectCoverCost(floats, covered.diagnostics, every.diagnostics, String(count));
      }
    }, 20_000);

    it.each([[0, 10], [150, 170]])('clips both slab projections to [%i, %i]', (top, stop) => {
      const spy = vi.spyOn(polygonWrap, 'polygonBandExactIntervalFunctions');
      try {
        for (const count of [1, 128, 256, 512, 1024]) {
          spy.mockClear();
          const floats = Array.from({ length: count }, () =>
            contour('through', [[100, 0], [110, 0], [110, 300], [100, 300]]));
          const { every, covered } = run(floats, top, 5, stop);
          expect(covered.window).toEqual(every.window);
          expect(covered.window.topY).toBe(stop);
          expect(spy.mock.calls.length).toBeGreaterThan(count);
          expect(spy.mock.calls.every(([, , lo, hi]) => lo === top && hi === stop)).toBe(true);
          checkWork(`slab ${top} ${count}`, sizeOf(floats), covered.diagnostics, every.diagnostics);
        }
      } finally {
        spy.mockRestore();
      }
    }, 20_000);
  });

  it('makes no float query in the region after a clear reached its end', () => {
    // A left object down to 40, the region's end, and full-width objects
    // stacked below it. The line after the clear=all reaches the end: it is
    // placed there (a line the region cannot hold, which pagination moves
    // on) and the rest of the measurement queries nothing, with or without
    // a trailing-indent extension to probe.
    const run = (stacked: number, marginRight: number) => {
      const floats = [float(0, 40, 0, 40),
        ...Array.from({ length: stacked }, (_, index) => float(0, 200, 40 + 20 * index, 60 + 20 * index))];
      const prepared = prepareFloatWrap(floats);
      let evaluated = 0;
      const wrap: WrapLayoutCtx = {
        floats, paraX: 0, startPageY: 0, columnXPt: 0, columnWidthPt: 260, readingDirection: 'ltr',
        pageH: 40, lineBoxH: () => 10,
        lineWindow: (input) => {
          const { window, diagnostics } = computePreparedLineFloatWindowWithDiagnostics(
            input.topYPt, input.minimumStartWidthPt, input.probeHeightPt, input.paragraphXPt,
            input.maximumWidthPt, prepared, input.columnXPt, input.columnXPt + input.columnWidthPt, undefined,
            input.squareMinimumStartWidthPt ?? input.minimumStartWidthPt, input.admitsWindow, input.sweepHints,
          );
          evaluated += diagnostics.evaluatedYCount;
          return { topYPt: window.topY, xOffsetPt: window.xOffset, maximumWidthPt: window.maxWidth };
        },
        clearBreak: (query) => classifyClearBreak(prepared, query,
          { xLeftPt: 0, xRightPt: 200, readingDirection: 'ltr' }),
      };
      const lines = layoutLines(context(), [token('AAAA'), br('all'), token('BBBB')], 200, 0, 1, [], wrap,
        {}, 0, undefined, undefined, undefined, marginRight);
      return { placed: placed(lines), evaluated };
    };
    for (const marginRight of [200, 260]) {
      const results = [20, 40, 80, 160].map((stacked) => run(stacked, marginRight));
      for (const { placed: lines } of results) expect(lines).toEqual([[0, 40], [40, 0]]);
      expect.soft(new Set(results.map(({ evaluated }) => evaluated)).size, `margin ${marginRight}`).toBe(1);
      expect.soft(results[0]!.evaluated, `margin ${marginRight}`).toBeLessThanOrEqual(12);
    }
  }, 20_000);
});
