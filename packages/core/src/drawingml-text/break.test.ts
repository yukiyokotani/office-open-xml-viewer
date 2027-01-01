import { describe, expect, it } from 'vitest';
import { breakDrawingMlText, type DrawingMlBreakOptions, type DrawingMlInputRun, type DrawingMlTabStop } from './index.js';

// Synthetic advances keep the test independent of the host Canvas fonts. Cases
// C00–C11 come from matched Office wrap controls: identical `a:txBody` runs,
// explicit insets, `wrap="square"` and `noAutofit` in a PowerPoint shape and an
// Excel `xdr:oneCellAnchor` shape of the same size, exported to PDF by Office
// for Mac 16.113.2; both hosts produced the same lines.
// - C00–C08, C10 and C11 assert the observed Office line partition. `lines()`
//   trims trailing spaces, so C05–C07 do not test terminal-space advance (PDF
//   extraction cannot show it either). C08 records one run-seam result; it is
//   not a general kinsoku override.
// - C10: Office's PDF text extracts NBSP as a space (`abc d / ef`); keeping the
//   U+00A0 itself in the line is a library assertion.
// - C11: Office showed `abc / d / ef`; the tab segment is asserted at the
//   start of the second line.
// - C09: Office broke `supercal / ifragilisti / c`. The expected
//   `supercal / ifragili / stic` comes from the synthetic 10-unit advances and
//   checks grapheme breaking of an overwide word, not Office's break points.
const measure = (value: string): number =>
  [...value].reduce((width, ch) => width + (/\p{Script=Han}/u.test(ch) || ch === '、' ? 20 : 10), 0);

function lines(
  parts: readonly string[], width: number, defaultTabSize = 72, tabStops: DrawingMlTabStop[] = [], loneTabAtLeftStop = true,
  extra: Pick<DrawingMlBreakOptions<string>, 'nonMonotoneMeasure' | 'zeroAdvanceForUnstoppedTab'> = {},
): string[] {
  const runs: DrawingMlInputRun<string>[] = parts.map((text) => ({ type: 'text', text, style: 'same' }));
  return breakDrawingMlText(runs, {
    maxWidth: width,
    measureText: measure,
    sameStyle: (a, b) => a === b,
    defaultTabSize,
    tabStops,
    loneTabAtLeftStop,
    ...extra,
  }).map((line) => line.segments.map((segment) => segment.type === 'text'
    ? segment.text : segment.type === 'tab' ? '\t' : '').join('').replace(/ +$/u, ''));
}

describe('matched PowerPoint and Excel DrawingML wrap controls', () => {
  it('wraps a Latin word at the same grapheme with or without a run seam (C00/C01)', () => {
    expect(lines(['abcdef'], 45)).toEqual(['abcd', 'ef']);
    expect(lines(['abc', 'def'], 45)).toEqual(['abcd', 'ef']);
  });

  it('uses the space, hyphen, and CJK/Latin opportunities (C02–C04/C07)', () => {
    expect(lines(['abc def'], 50)).toEqual(['abc', 'def']);
    expect(lines(['日本語Power'], 70)).toEqual(['日本語', 'Power']);
    expect(lines(['non-managed'], 70)).toEqual(['non-', 'managed']);
    expect(lines(['abc ', '$', '100'], 55)).toEqual(['abc', '$100']);
  });

  it('counts the spacing of a text before an object, in every way of fitting', () => {
    // 'abc' 30, its spacing 5, the object 20; the tab reaches 72.
    for (const [parts, width] of [[['abc'], 55], [['\t', 'abc'], 127]] as const) {
      for (const nonMonotoneMeasure of [false, true]) {
        const count = (maxWidth: number) => breakDrawingMlText<string>([
          ...parts.map((text) => ({ type: 'text' as const, text, style: 'same' })),
          { type: 'object', width: 20, style: 'object' },
        ], {
          maxWidth, measureText: measure, boundaryAdvance: () => 5, sameStyle: (l, r) => l === r,
          defaultTabSize: 72, nonMonotoneMeasure,
        }).length;
        expect([count(width), count(width - 1)]).toEqual([1, 2]);
      }
    }
  });

  it('does not reserve a visual continuation for terminal ordinary spaces (C05/C06)', () => {
    expect(lines(['abc  '], 35)).toEqual(['abc']);
    expect(lines(['abc', '  '], 35)).toEqual(['abc']);
  });

  it('retains the advance of spaces before an authored line break for alignment', () => {
    const result = breakDrawingMlText<string>([
      { type: 'text', text: 'Analyze & ', style: 'same' },
      { type: 'break' },
      { type: 'text', text: 'Control', style: 'same' },
    ], { maxWidth: 200, measureText: measure });
    expect(result.map((line) => ({
      text: line.segments.map((segment) => segment.type === 'text' ? segment.text : '').join(''),
      width: line.width,
    }))).toEqual([
      { text: 'Analyze & ', width: 100 },
      { text: 'Control', width: 70 },
    ]);
  });

  it('keeps the observed authored punctuation seam and NBSP behavior (C08/C10)', () => {
    expect(lines(['日本語', '、次'], 60)).toEqual(['日本語', '、次']);
    expect(lines(['abc\u00a0def'], 50)).toEqual(['abc\u00a0d', 'ef']);
  });

  it('breaks an overwide word at grapheme boundaries (C09)', () => {
    expect(lines(['supercalifragilistic'], 80)).toEqual(['supercal', 'ifragili', 'stic']);
  });

  it('carries an overflowing tab to the next line and seats one glyph after its stop (C11)', () => {
    expect(lines(['abc\tdef'], 85)).toEqual(['abc', '\td', 'ef']);
  });

  it('leaves a fitting tab alone on its line when no glyph after its stop fits (pptx-021 slide 5, control9)', () => {
    // A 75 pt box whose 72 pt stop leaves no room for a glyph. PowerPoint
    // paints AA / (tab) / BBB: pptx-021 slide 5 table cells (Windows and
    // Mac) and the control9 text box S1 (Mac), default grid.
    expect(lines(['aa\tbbb'], 75)).toEqual(['aa', '\t', 'bbb']);
    // control9 S2 (text box, explicit 72 pt left stop): AA / (tab) / BBB CC,
    // the words after the tab wrapping together as a normal line. A 36 pt
    // default grid makes the explicit stop decide: on that grid alone the
    // tab stops at 36 and `aa\tbbb` fits the first line.
    const stop: DrawingMlTabStop[] = [{ pos: 72, algn: 'l' }];
    expect(lines(['aa\tbbb cc'], 75, 36, stop)).toEqual(['aa', '\t', 'bbb cc']);
    expect(lines(['aa\tbbb cc'], 75, 36)).toEqual(['aa\tbbb', 'cc']);
    // The default 72 pt grid gives the same lines as S2 (control9 table cell T2).
    expect(lines(['aa\tbbb cc'], 75)).toEqual(['aa', '\t', 'bbb cc']);
    expect(lines(['\t bbb'], 75)).toEqual(['\t', 'bbb']);
    // A stop beyond the box still carries its next cell.
    expect(lines(['aa\tbbb'], 60)).toEqual(['aa', '\tbbb']);
  });

  it('keeps carrying the next cell without loneTabAtLeftStop (Excel hosts)', () => {
    // Only PowerPoint controls measure the lone tab; a host that does not
    // opt in keeps the earlier partition.
    expect(lines(['aa\tbbb'], 75, 72, [], false)).toEqual(['aa', '\tbbb']);
    expect(lines(['aa\tbbb cc'], 75, 36, [{ pos: 72, algn: 'l' }], false)).toEqual(['aa', '\tbbb', 'cc']);
  });

  it('keeps carrying the next cell after a fitting tab that resolves to no left stop', () => {
    // A tab without a stop and a centre stop keep the earlier partition.
    expect(lines(['\tb c'], 15, 0)).toEqual(['\tb', 'c']);
    expect(lines(['aa\tbbb cc'], 75, 36, [{ pos: 72, algn: 'ctr' }])).toEqual(['aa', '\tbbb', 'cc']);
    for (const algn of ['r', 'dec']) {
      expect(lines(['\t日本'], 15, 0, [{ pos: 12, algn }])).toEqual(['\t日', '本']);
    }
  });

  it.each([false, true])('uses the same resolved stops with non-monotone measurement set to %s', (nonMonotoneMeasure) => {
    const options = { nonMonotoneMeasure, zeroAdvanceForUnstoppedTab: true };
    // The left stop takes precedence over the older single explicit Latin
    // cell rule when the tab already starts the line.
    expect(lines(['\tbbb'], 75, 0, [{ pos: 72, algn: 'l' }], true, options)).toEqual(['\t', 'bbb']);
    expect(lines(['\tb'], 75, 0, [{ pos: 90, algn: 'l' }], true, options)).toEqual(['\tb']);
    // With no reachable stop a tab consumes no width and still carries an
    // overwide first glyph. A space fallback would wrap the first case.
    expect(lines(['\tbb'], 20, 0, [], true, options)).toEqual(['\tbb']);
    expect(lines(['\t日本'], 15, 0, [], true, options)).toEqual(['\t日', '本']);
  });

  it('puts a display equation on its own line between text runs', () => {
    const result = breakDrawingMlText<string>([
      { type: 'text', text: 'before', style: 'same' },
      { type: 'object', width: 30, style: 'same', payload: 'equation', display: true },
      { type: 'text', text: 'after', style: 'same' },
    ], { maxWidth: 200, measureText: measure });
    expect(result.map((line) => line.segments.map((segment) =>
      segment.type === 'text' ? segment.text : segment.type === 'object' ? '[equation]' : '\t').join('')))
      .toEqual(['before', '[equation]', 'after']);
  });

  it('bounds work for a long unbreakable word in a one-character box', () => {
    let measuredCharacters = 0;
    const result = breakDrawingMlText([{ type: 'text', text: 'a'.repeat(3200), style: 'same' }], {
      maxWidth: 1,
      measureText(value) { measuredCharacters += value.length; return value.length; },
    });
    expect(result).toHaveLength(3200);
    // Deterministic work bound instead of wall-clock time (#2039): a linear
    // breaker measures ~4n characters here; re-measuring every prefix is
    // ~n²/2 ≈ 5.1M.
    expect(measuredCharacters).toBeLessThan(30_000);
  });

  it('bounds measurement for negative tracking in a one-character box', () => {
    let measuredCharacters = 0;
    const result = breakDrawingMlText([{ type: 'text', text: 'a'.repeat(3200), style: 'same' }], {
      maxWidth: 1,
      nonMonotoneMeasure: true,
      measureText(value) { measuredCharacters += value.length; return value.length; },
    });
    expect(result).toHaveLength(3200);
    // The bounded shaping window measures ~63n characters; re-measuring every
    // prefix is ~n²/2 ≈ 5.1M.
    expect(measuredCharacters).toBeLessThan(1_000_000);
  });

  it('bounds tab resolution for a densely tabbed negative-tracking paragraph', () => {
    let measuredCharacters = 0;
    let tabResolutions = 0;
    const result = breakDrawingMlText([{ type: 'text', text: 'ab\t'.repeat(1067), style: 'same' }], {
      maxWidth: 9,
      defaultTabSize: 72,
      nonMonotoneMeasure: true,
      tabStartPen() { tabResolutions++; return 0; },
      measureText(value) {
        measuredCharacters += value.length;
        const glyphs = [...value].length;
        return glyphs * 9 - 1.5 * Math.max(0, glyphs - 1);
      },
    });
    expect(result.length).toBeGreaterThan(1000);
    // One pen per line for the fit and one for the closed line's paint width;
    // re-resolving every candidate prefix would call this per candidate.
    expect(tabResolutions).toBeLessThanOrEqual(2 * result.length);
    // ~2n characters for n = 3201; re-measuring every prefix is ~n²/2 ≈ 5.1M.
    expect(measuredCharacters).toBeLessThan(100_000);
  });

  it('keeps the last fitting prefix past a shaping window under negative tracking', () => {
    // 'a' advances 9px and 'b' 30px with -10px tracking: each 'a' after the
    // first narrows the line, so the 20th-glyph prefix fits after the first
    // glyph alone overflows, and the final 'b' does not.
    const text = `${'a'.repeat(20)}b`;
    const result = breakDrawingMlText([{ type: 'text', text, style: 'same' }], {
      maxWidth: 8,
      nonMonotoneMeasure: true,
      measureText(value) {
        let width = 0;
        for (const ch of value) width += ch === 'b' ? 30 : 9;
        return width - 10 * Math.max(0, value.length - 1);
      },
    });
    expect(result.map((line) => line.segments.map((segment) => segment.type === 'text' ? segment.text : '').join('')))
      .toEqual(['a'.repeat(20), 'b']);
  });

  it('keeps the last fitting prefix when negative tracking makes widths non-monotone', () => {
    const result = breakDrawingMlText([{ type: 'text', text: 'abcd', style: 'same' }], {
      maxWidth: 1,
      nonMonotoneMeasure: true,
      measureText(value) { return [0, 1, 3, 0.5, 5][value.length]; },
    });
    expect(result.map((line) => line.segments.map((segment) => segment.type === 'text' ? segment.text : '').join('')))
      .toEqual(['abc', 'd']);
  });

});

describe('segment sources', () => {
  it('records which input runs a coalesced segment holds, on every emitted line', () => {
    const sources = (runs: DrawingMlInputRun<string>[], width: number) => breakDrawingMlText(runs, {
      maxWidth: width, measureText: measure, sameStyle: (a, b) => a === b,
    }).map((line) => line.segments.map((segment) => (segment.type === 'text' ? segment.sources : undefined)));
    // One paint style: the plain path still splits the segment by run.
    expect(sources([
      { type: 'text', text: 'ab', style: 's' }, { type: 'text', text: 'cd', style: 's' },
    ], Infinity)).toEqual([[[{ run: 0, start: 0, end: 2 }, { run: 1, start: 2, end: 4 }]]]);
    // Wrapped, with a second style: offsets are per segment and per line.
    expect(sources([
      { type: 'text', text: 'ab ', style: 's' }, { type: 'text', text: 'cd ef', style: 's' },
      { type: 'text', text: 'g', style: 't' },
    ], 50)).toEqual([
      [[{ run: 0, start: 0, end: 3 }, { run: 1, start: 3, end: 5 }]],
      [[{ run: 1, start: 0, end: 2 }], [{ run: 2, start: 0, end: 1 }]],
    ]);
  });
});

describe('grapheme clusters across input-run seams (UAX #29)', () => {
  const broken = (runs: DrawingMlInputRun<string>[], width: number) => breakDrawingMlText(runs, {
    maxWidth: width, measureText: measure, sameStyle: (a, b) => a === b,
  });
  const text = (result: ReturnType<typeof broken>) => result.map((line) => line.segments
    .map((segment) => segment.type === 'text' ? segment.text : '').join(''));

  it('keeps a cluster split over same-style runs whole, as in one run, with each run as a source', () => {
    // GB9: U+0301 extends the e of the previous run. An overwide word falls
    // back to grapheme breaks; the seam inside the cluster is not one.
    expect(lines(['abce', '\u0301f'], 45)).toEqual(lines(['abce\u0301f'], 45));
    expect(lines(['abce', '\u0301f'], 45)).toEqual(['abc', 'e\u0301f']);
    // A kana and U+3099 at an ideographic opportunity, and a ZWJ sequence (GB11).
    expect(lines(['かか', '\u3099か'], 25)).toEqual(lines(['かか\u3099か'], 25));
    expect(lines(['ab\u{1F469}\u200d', '\u{1F469}cd'], 35)).toEqual(lines(['ab\u{1F469}\u200d\u{1F469}cd'], 35));
    const result = broken([
      { type: 'text', text: 'abce', style: 's' }, { type: 'text', text: '', style: 's' },
      { type: 'text', text: '\u0301', style: 's' }, { type: 'text', text: 'f', style: 's' },
    ], 45);
    expect(result.map((line) => line.segments.map((segment) => segment.type === 'text' ? segment.sources : undefined)))
      .toEqual([
        [[{ run: 0, start: 0, end: 3 }]],
        [[{ run: 0, start: 0, end: 1 }, { run: 2, start: 1, end: 2 }, { run: 3, start: 2, end: 3 }]],
      ]);
    // An empty run inside the cluster paints nothing and sits with the
    // cluster's line.
    expect(result.map((line) => line.hiddenRuns)).toEqual([undefined, [1]]);
  });

  it('never breaks inside a cluster that crosses a style seam', () => {
    const runs: DrawingMlInputRun<string>[] = [
      { type: 'text', text: 'abce', style: 's' }, { type: 'text', text: '\u0301f', style: 't' },
    ];
    expect(text(broken(runs, 45))).toEqual(['abc', 'e\u0301f']);
    // A cluster wider than the box stays whole when it opens the line.
    expect(text(broken(runs, 5))).toEqual(['a', 'b', 'c', 'e\u0301', 'f']);
    // A space that a mark of another style extends is no break opportunity.
    expect(text(broken([
      { type: 'text', text: 'ab ', style: 's' }, { type: 'text', text: '\u0301cd', style: 't' },
    ], 35))).toEqual(lines(['ab \u0301cd'], 35));
    expect(lines(['ab \u0301cd'], 35)).toEqual(['ab', ' \u0301c', 'd']);
  });

  it('keeps CR LF split over runs as two line-ending characters', () => {
    expect(text(broken([
      { type: 'text', text: 'ab\r', style: 's' }, { type: 'text', text: '\ncd', style: 's' },
    ], Infinity))).toEqual(['ab', 'cd']);
  });
});

describe('kinsoku over clusters that span same-style runs', () => {
  it('retracts over whole clusters and judges kinsoku at the boundary it lands on', () => {
    // 「 may not end a line and 、 may not start one; 「 and U+3099 form one
    // cluster over the seam. The only legal boundary is after 日.
    const ten = (value: string): number => [...value].length * 10;
    const result = breakDrawingMlText<string>([
      { type: 'text', text: '日「', style: 's' }, { type: 'text', text: '\u3099、', style: 's' },
    ], { maxWidth: 30, measureText: ten, sameStyle: (a, b) => a === b });
    expect(result.map((line) => line.segments.map((segment) => segment.type === 'text' ? segment.text : '').join('')))
      .toEqual(['日', '「\u3099、']);
  });

  it('keeps the break before a tab or an object when kinsoku retracts', () => {
    // The tab and the object carry no character: the boundary before them
    // is legal, so the comma that may not start a line moves nowhere.
    const ten = (value: string): number => [...value].length * 10;
    const text = (runs: DrawingMlInputRun<string>[], options: Partial<DrawingMlBreakOptions<string>> = {}) =>
      breakDrawingMlText(runs, { maxWidth: 40, measureText: ten, ...options })
        .map((line) => line.segments.map((segment) => segment.type === 'text' ? segment.text
          : segment.type === 'tab' ? '\t' : '[object]').join(''));
    expect(text([{ type: 'text', text: '日本\t、、、', style: 's' }], { defaultTabSize: 10 }))
      .toEqual(['日本', '\t、、、']);
    expect(text([
      { type: 'text', text: '日本', style: 's' }, { type: 'object', width: 0, style: 's' },
      { type: 'text', text: '、、、', style: 's' },
    ])).toEqual(['日本', '[object]、、、']);
  });

  it('leaves a leading tab with the text after it when no retraction is legal', () => {
    const ten = (value: string): number => [...value].length * 10;
    expect(breakDrawingMlText<string>([{ type: 'text', text: '\t日、、', style: 's' }], {
      maxWidth: 30, defaultTabSize: 10, measureText: ten,
    }).map((line) => line.segments.map((segment) => segment.type === 'text' ? segment.text : '\t').join('')))
      .toEqual(['\t日、', '、']);
  });
});

describe('empty runs across the cluster pass', () => {
  it('keeps an empty run on its own line before a display object', () => {
    // The empty run holds its line open, so the display object starts the
    // next line (the host reserves a blank line for it).
    const result = breakDrawingMlText<string>([
      { type: 'text', text: '', style: 's' },
      { type: 'object', width: 10, style: 's', display: true },
    ], { maxWidth: 100, measureText: measure });
    expect(result.map((line) => line.segments.map((segment) => segment.type))).toEqual([['text'], ['object']]);
    expect(result.map((line) => line.hiddenRuns)).toEqual([undefined, undefined]);
  });

  it('opens a line after a display object only for content', () => {
    const lines = (...runs: ('E' | 'br' | string)[]) => breakDrawingMlText<string>(runs.map((run) => (
      run === 'E' ? { type: 'object' as const, width: 10, style: 's', display: true }
        : run === 'br' ? { type: 'break' as const, style: 's' }
          : { type: 'text' as const, text: run, style: 's' }
    )), { maxWidth: 100, measureText: measure }).map((line) => line.segments.map((s) => s.type).join('+'));
    // The paragraph's end and an authored break end the equation's own line.
    expect(lines('E')).toEqual(['object']);
    expect(lines('E', 'br', 'E')).toEqual(['object', 'object']);
    expect(lines('E', 'E')).toEqual(['object', 'object']);
    expect(lines('E', 'a')).toEqual(['object', 'text']);
    expect(lines('E', 'br', 'br', 'a')).toEqual(['object', '', 'text']);
  });
});

describe('clusters that take one position of the line', () => {
  const pairs = (texts: string[], maxWidth: number, nonMonotoneMeasure = false) =>
    breakDrawingMlText(texts.map((text) => ({ type: 'text' as const, text, style: 'a' })), {
      maxWidth, nonMonotoneMeasure,
      measureText: (text) => (text.match(/[0-9]{1,2}|[^0-9]/g) ?? []).length * 10,
      joinClusters: (left, right) => /^[0-9]{2}$/.test(left + right),
    }).map((line) => line.segments.map((part) => (part.type === 'text' ? part.text : '')).join(''));

  it('never splits them, whichever rule moves the break', () => {
    for (const nonMonotone of [false, true]) {
      // An overwide number, then a full stop that may not start a line.
      expect(pairs(['123456'], 25, nonMonotone)).toEqual(['1234', '56']);
      expect(pairs(['漢字12。'], 30, nonMonotone)).toEqual(['漢字', '12。']);
      // More clusters than the context that later advances are measured in.
      expect(pairs(['12345678901234'], 60, nonMonotone)).toEqual(['123456789012', '34']);
      // A pair that opens the line stays, although no legal break is left.
      expect(pairs(['12。'], 10, nonMonotone)).toEqual(['12', '。']);
    }
  });

  it('joins within one input run only', () => {
    const [line] = breakDrawingMlText([
      { type: 'text', text: '1', style: 'a' }, { type: 'text', text: '23', style: 'b' },
    ], { maxWidth: 10, measureText: () => 10, joinClusters: () => true });
    expect(line.segments).toMatchObject([{ text: '1', sources: [{ run: 0, start: 0, end: 1 }] }]);
  });
});
