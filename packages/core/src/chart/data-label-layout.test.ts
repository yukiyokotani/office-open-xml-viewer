import { describe, expect, it, vi } from 'vitest';
import { formatChartValLabel, joinLabelText, type ChartLabelText } from './chart-number-format';
import { effectiveDataLabelLabel, effectiveDataLabelText } from './data-label-content';
import { fitDataLabelLines, officeLabelRoom, resolveDataLabelPlacement, type DataLabelRect } from './data-label-layout';
import type { ChartManualLayout } from '../types/chart';

const bounds = { x: 0, y: 0, w: 200, h: 100 };

describe('resolveDataLabelPlacement', () => {
  it('leaves a label moved by a manual layout the room of its text', () => {
    for (let step = 0; step < 100; step++) {
      const size = { w: 20.1 + step * 0.13, h: 12.1 + step * 0.01 };
      const got = resolveDataLabelPlacement(
        { kind: 'bar', rect: { x: 40.7, y: 40.3, w: 40, h: 50 }, orientation: 'vertical', negative: false },
        bounds, size, 10, { x: step * 0.0013, y: -step * 0.0007, xMode: 'factor', yMode: 'factor' },
      );
      expect([got?.maxWidth, got?.maxHeight]).toEqual([size.w, size.h]);
    }
  });

  describe('as Office places it in 2-D charts', () => {
    const chart = { x: 0, y: 0, w: 360, h: 216 };
    const size = { w: 20, h: 14 };
    const point = (position: string, markerGap: number) => resolveDataLabelPlacement(
      { kind: 'point', x: 100, y: 100, position, markerGap, office: true }, chart, size, 10,
    )?.rect;
    const bar = (position: string, length: number, negative = false, stacked = false) => resolveDataLabelPlacement(
      {
        kind: 'bar', rect: { x: 40, y: negative ? 100 : 100 - length, w: 40, h: length },
        orientation: 'vertical', negative, position, office: true, stacked,
      }, chart, size, 10,
    )?.rect;

    it('keeps 3 pt from the marker, and a point without one counts as 5 pt', () => {
      expect([0, 1, 2.5, 5, 10].map(radius => point('r', radius)?.x)).toEqual([105.5, 104, 105.5, 108, 113]);
      expect(point('l', 0)).toEqual({ x: 74.5, y: 93, ...size });
      expect(point('t', 10)?.y).toBe(73);
      expect(point('b', 10)?.y).toBe(113);
      expect(point('ctr', 10)).toEqual({ x: 90, y: 93, ...size });
    });

    it('keeps 3 pt from both ends of a bar, and from the base of a short one', () => {
      expect(['outEnd', 'inEnd', 'ctr', 'inBase'].map(at => bar(at, 60)?.y)).toEqual([23, 43, 63, 83]);
      expect(['outEnd', 'inEnd', 'ctr', 'inBase'].map(at => bar(at, 60, true)?.y)).toEqual([163, 143, 123, 103]);
      expect(['inEnd', 'ctr', 'inBase'].map(at => bar(at, 2)?.y)).toEqual([83, 83, 83]);
      expect(['inEnd', 'ctr', 'inBase'].map(at => bar(at, 2, true)?.y)).toEqual([103, 103, 103]);
    });

    it('lets the label of a short bar in a stack pass its base', () => {
      expect(['inEnd', 'ctr', 'inBase'].map(at => bar(at, 2, false, true)?.y)).toEqual([101, 92, 83]);
      expect(['inEnd', 'ctr', 'inBase'].map(at => bar(at, 2, true, true)?.y)).toEqual([85, 94, 103]);
    });

    it('lets text that may not wrap run over both sides of the widest box', () => {
      const wide = resolveDataLabelPlacement(
        { kind: 'point', x: 100, y: 100, position: 'r', office: true }, chart, { w: 100, h: 14 }, 10,
      );
      expect(wide?.rect).toEqual({ x: 105.5 + 36 - 50, y: 93, w: 100, h: 14 });
    });

    it('keeps the whole of a wider box off the marker where the file has its own limit', () => {
      const wide = resolveDataLabelPlacement(
        { kind: 'point', x: 100, y: 100, position: 'r', office: true }, chart, { w: 100, h: 14 }, 10,
        undefined, chart, 1, 100,
      );
      expect(wide?.rect).toEqual({ x: 105.5, y: 93, w: 100, h: 14 });
    });

    it('drops the whole word that does not fit beside the ellipsis', () => {
      const fit = (text: string, width: number, office = true) =>
        fitDataLabelLines(text, width, 20, 10, value => value.length, office);
      expect(fit('one two three four five', 10)).toEqual(['one two', 'three…']);
      expect(fit('one two three four five', 10, false)).toEqual(['one two ', 'three …']);
      expect(fit('abcdefghijklmnopqrstuvwxyz', 10)).toEqual(['abcdefghij', 'klmnopqrs…']);
    });

    it('holds the whole box in the chart, also when the file moves it', () => {
      expect(bar('outEnd', 95)?.y).toBe(0);
      const moved = (x: number, y: number) => resolveDataLabelPlacement(
        { kind: 'point', x: 100, y: 100, office: true }, chart, size, 10, { x, y }, chart,
      )?.rect;
      expect(moved(2, 2)).toEqual({ x: 340, y: 202, ...size });
      expect(moved(-2, -2)).toEqual({ x: 0, y: 0, ...size });
    });
  });

  it.each([
    [false, 'inBase', 85], [false, 'inEnd', 15], [false, 'outEnd', 5],
    [true, 'inBase', 15], [true, 'inEnd', 85], [true, 'outEnd', 95],
  ] as const)('maps vertical bar sign=%s position=%s deterministically', (negative, position, expectedY) => {
    const got = resolveDataLabelPlacement(
      { kind: 'bar', rect: { x: 40, y: 10, w: 40, h: 80 }, orientation: 'vertical', negative, position },
      bounds, { w: 20, h: 10 }, 10,
    );
    expect(got?.x).toBe(60);
    expect(got?.y).toBe(expectedY);
  });

  it('maps horizontal positive, negative, and zero-sized bars without non-finite geometry', () => {
    const positive = resolveDataLabelPlacement(
      { kind: 'bar', rect: { x: 40, y: 20, w: 80, h: 20 }, orientation: 'horizontal', negative: false, position: 'outEnd' },
      bounds, { w: 20, h: 10 }, 10,
    );
    const negative = resolveDataLabelPlacement(
      { kind: 'bar', rect: { x: 40, y: 20, w: 80, h: 20 }, orientation: 'horizontal', negative: true, position: 'outEnd' },
      bounds, { w: 20, h: 10 }, 10,
    );
    const zero = resolveDataLabelPlacement(
      { kind: 'bar', rect: { x: 40, y: 20, w: 0, h: 20 }, orientation: 'horizontal', negative: false },
      bounds, { w: 20, h: 10 }, 10,
    );
    expect(positive?.x).toBe(125);
    expect(negative?.x).toBe(35);
    expect(zero?.x).toBe(45);
  });

  it('keeps line/scatter edge labels inside wide and tall plot bounds', () => {
    const left = resolveDataLabelPlacement(
      { kind: 'point', x: 1, y: 50, position: 'l' }, bounds, { w: 40, h: 10 }, 10,
    );
    const top = resolveDataLabelPlacement(
      { kind: 'point', x: 100, y: 1, position: 't' }, bounds, { w: 40, h: 10 }, 10,
    );
    expect(left).toMatchObject({ x: 40, y: 50, textAlign: 'right' });
    expect(top).toMatchObject({ x: 100, y: 10, textBaseline: 'bottom' });
  });

  it('maps bounded box positions with a half-em inset', () => {
    const rect = { x: 20, y: 10, w: 100, h: 60 };
    const topLeft = resolveDataLabelPlacement(
      { kind: 'box', rect, position: 'inBase' }, bounds, { w: 20, h: 10 }, 10,
    );
    const bottomLeft = resolveDataLabelPlacement(
      { kind: 'box', rect, position: 'inEnd' }, bounds, { w: 20, h: 10 }, 10,
    );
    expect(topLeft).toMatchObject({ x: 25, y: 15, textAlign: 'left', textBaseline: 'top' });
    expect(bottomLeft).toMatchObject({ x: 25, y: 65, textAlign: 'left', textBaseline: 'bottom' });
  });

  it('applies authored manual layout after the automatic anchor', () => {
    const got = resolveDataLabelPlacement(
      { kind: 'point', x: 20, y: 20, position: 'r' }, bounds, { w: 20, h: 10 }, 10,
      { xMode: 'edge', yMode: 'edge', x: 0.75, y: 0.25, w: 0.1, h: 0.2 },
    );
    expect(got).toMatchObject({
      x: 160, y: 35, maxWidth: 20, maxHeight: 20,
      rect: { x: 150, y: 25, w: 20, h: 20 },
    });
  });

  it('resolves manual fractions against chart space while clipping to plot space', () => {
    const chartRect = { x: 0, y: 0, w: 400, h: 200 };
    const plotClip = { x: 100, y: 50, w: 200, h: 100 };
    const got = resolveDataLabelPlacement(
      { kind: 'point', x: 120, y: 70, position: 'r' },
      plotClip,
      { w: 20, h: 10 },
      10,
      { xMode: 'edge', yMode: 'edge', x: 0.5, y: 0.5, w: 0.1, h: 0.1 },
      chartRect,
    );
    expect(got).toMatchObject({
      x: 220, y: 110, maxWidth: 40, maxHeight: 20,
      rect: { x: 200, y: 100, w: 40, h: 20 },
      clip: { x: 200, y: 100, w: 40, h: 20 },
    });
  });

  it('preserves a partially clipped manual center and fails closed when fully outside', () => {
    const chartRect = { x: 0, y: 0, w: 400, h: 200 };
    const plotClip = { x: 100, y: 50, w: 200, h: 100 };
    const partial = resolveDataLabelPlacement(
      { kind: 'point', x: 150, y: 75 }, plotClip, { w: 20, h: 10 }, 10,
      { xMode: 'edge', yMode: 'edge', x: 0.2, y: 0.25, w: 0.1, h: 0.2 },
      chartRect,
    );
    expect(partial).toMatchObject({
      x: 100, y: 70,
      rect: { x: 80, y: 50, w: 40, h: 40 },
      clip: { x: 100, y: 50, w: 20, h: 40 },
    });
    expect(resolveDataLabelPlacement(
      { kind: 'point', x: 150, y: 75 }, plotClip, { w: 20, h: 10 }, 10,
      { xMode: 'edge', yMode: 'edge', x: 0, y: 0, w: 0.1, h: 0.1 },
      chartRect,
    )).toBeNull();
  });

  it('omits labels in tiny bounds and rejects non-finite input', () => {
    expect(resolveDataLabelPlacement(
      { kind: 'point', x: 1, y: 1 }, { x: 0, y: 0, w: 4, h: 4 }, { w: 10, h: 10 }, 10,
    )).toBeNull();
    expect(resolveDataLabelPlacement(
      { kind: 'point', x: Number.POSITIVE_INFINITY, y: 1 }, bounds, { w: 10, h: 10 }, 10,
    )).toBeNull();
  });
});

describe('fitDataLabelLines', () => {
  const measure = (text: string): number => text.length * 5;

  it('uses one bounded wrapping/elision policy for wide and tall labels', () => {
    expect(fitDataLabelLines('alpha beta gamma', 45, 30, 10, measure)).toEqual(['alpha ', 'beta ', 'gamma']);
    expect(fitDataLabelLines('abcdefghijk', 30, 10, 10, measure)).toEqual(['abcde…']);
  });

  // A group separator the number format generated is not a word boundary.
  // Its position arrives beside the text; a plain string is wrapped as ever.
  describe('held group separators', () => {
    const inLocale = <T>(locale: string, run: () => T): T => {
      vi.stubGlobal('navigator', { language: locale });
      try { return run(); } finally { vi.unstubAllGlobals(); }
    };
    const fit = (text: string | ChartLabelText, chars: number): string[] =>
      fitDataLabelLines(text, chars * 5, 100, 10, measure);

    it('splits an over-wide grouped number by code point, like en-US', () => {
      // `#,##0` at three characters per line.
      expect(inLocale('en-US', () => fit(formatChartValLabel(1234, '#,##0'), 3))).toEqual(['1,2', '34']);
      expect(inLocale('fr-FR', () => fit(formatChartValLabel(1234, '#,##0'), 3))).toEqual(['1\u202f2', '34']);
    });

    it('keeps the number whole when words wrap, and breaks at authored spaces', () => {
      const label = (): ChartLabelText => effectiveDataLabelLabel({
        showSeries: true, seriesName: 'Net sales', showValue: true, separator: ' ', sourceValue: 1234567, formatCode: '#,##0',
      });
      expect(inLocale('fr-FR', () => fit(label(), 10))).toEqual(['Net sales ', '1\u202f234\u202f567']);
      expect(inLocale('en-US', () => fit(label(), 10))).toEqual(['Net sales ', '1,234,567']);
      // The same characters as a plain string are authored text.
      expect(inLocale('fr-FR', () => fit('1\u202f234\u202f567', 5))).toEqual(['1\u202f', '234\u202f', '567']);
      expect(inLocale('fr-FR', () => fit(formatChartValLabel(1234567, '#,##0'), 5)))
        .toEqual(['1\u202f234', '\u202f567']);
    });

    it('handles many paragraphs in one pass, CRLF included', () => {
      // 500 paragraphs (within the label character bound), each a grouped
      // number that fits its line; the two line-break forms alternate. Work
      // is counted, not timed: the wrapper measures each paragraph once, plus
      // the bounded elision of the last kept line.
      const count = 500;
      const parts: (string | ChartLabelText)[] = [];
      inLocale('fr-FR', () => {
        for (let index = 0; index < count; index++) {
          if (index > 0) parts.push(index % 2 ? '\r\n' : '\n');
          parts.push(formatChartValLabel(1000 + index, '#,##0'));
        }
      });
      const label = joinLabelText(parts);
      let measured = 0;
      const counting = (text: string): number => { measured++; return measure(text); };
      const lines = inLocale('fr-FR', () => fitDataLabelLines(label, 25, 1e9, 1, counting));
      expect(lines).toHaveLength(4);
      expect(lines[0]).toBe('1\u202f000');
      expect(lines[1]).toBe('1\u202f001');
      expect(lines[2]).toBe('1\u202f002');
      expect(measured).toBeLessThanOrEqual(count + 40);
      // A narrower line makes every paragraph wrap: still held, still linear.
      measured = 0;
      const narrow = inLocale('fr-FR', () => fitDataLabelLines(label, 20, 1e9, 1, counting));
      expect(narrow[0]).toBe('1\u202f00');
      expect(narrow[1]).toBe('0');
      expect(narrow[2]).toBe('1\u202f00');
      expect(measured).toBeLessThanOrEqual(count * 20);
    });

    it('tracks held positions across authored line breaks and the separator', () => {
      const label = (): ChartLabelText => effectiveDataLabelLabel({
        showCategory: true, category: formatChartValLabel(2345678, '#,##0'),
        showValue: true, sourceValue: 1234567, formatCode: '#,##0', separator: '\n',
      });
      expect(inLocale('fr-FR', label)).toEqual({ text: '2\u202f345\u202f678\n1\u202f234\u202f567', heldBreaks: [1, 5, 11, 15] });
      expect(inLocale('fr-FR', () => fit(label(), 9))).toEqual(['2\u202f345\u202f678', '1\u202f234\u202f567']);
    });
  });

  it('bounds line count and safely omits an unpaintable label', () => {
    expect(fitDataLabelLines('a\nb\nc\nd\ne', 30, 100, 10, measure)).toHaveLength(4);
    expect(fitDataLabelLines('value', 30, 5, 10, measure)).toEqual([]);
  });

  it('preserves authored whitespace while wrapping and eliding', () => {
    expect(fitDataLabelLines('A  42', 50, 10, 10, measure)).toEqual(['A  42']);
    expect(fitDataLabelLines('alpha  beta', 35, 20, 10, measure)).toEqual(['alpha  ', 'beta']);
  });

  it('counts the 4096-character ceiling by Unicode scalar without splitting a surrogate pair', () => {
    const result = fitDataLabelLines(
      '😀'.repeat(4097),
      5000,
      10,
      10,
      text => Array.from(text).length,
    );
    expect(result).toHaveLength(1);
    expect(Array.from(result[0])).toHaveLength(4097);
    expect(result[0]).toBe(`${'😀'.repeat(4096)}…`);
  });
});

describe('data-label parts', () => {
  const point = {
    category: 'East', seriesName: 'Alpha', sourceValue: 4, percentRatio: 0.5, percentFormatCode: '0%',
  };

  it('writes series, category, value and percentage in this order', () => {
    expect(effectiveDataLabelText({
      ...point, showSeries: true, showCategory: true, showValue: true, showPercent: true,
    })).toBe('Alpha, East, 4, 50%');
    expect(effectiveDataLabelText({
      ...point, showSeries: true, showCategory: true, showValue: true, separator: '; ',
    })).toBe('Alpha; East; 4');
  });

  it('breaks the line between category and percentage alone (§21.2.2.166)', () => {
    const parts = { ...point, showCategory: true, showPercent: true, slice: true };
    expect(effectiveDataLabelText(parts)).toBe('East\n50%');
    expect(effectiveDataLabelText({ ...parts, showValue: true })).toBe('East, 4, 50%');
    expect(effectiveDataLabelText({ ...parts, separator: ' ' })).toBe('East 50%');
    expect(effectiveDataLabelText({ ...parts, slice: false })).toBe('East, 50%');
  });

  // Lines of a PowerPoint for Windows PDF: pie labels in Arial 20 pt.
  it.each([
    [234, 312, '5.00', ['5.00']], [234, 312, '355.00', ['355.', '00']], [234, 312, '330.0 units', ['330.', '0', 'unit', 's']],
    [308, 237, '30.00', ['30.00']], [308, 237, '355.00', ['355.0', '0']], [308, 154, '330.0 units', ['330.0', 'units']],
  ])('breaks inside a number or word wider than a fifth of the chart (%i x %i pt, %s)', (w, h, text, lines) => {
    const advance: Record<string, number> = { '.': 0.278, ' ': 0.278, i: 0.222, t: 0.278, s: 0.5 };
    const width = (value: string) => [...value].reduce((sum, ch) => sum + 20 * (advance[ch] ?? 0.556), 0);
    const room = officeLabelRoom({ w, h }, { left: 3, top: 1.5, right: 3, bottom: 1.5 }, 0, 20);
    expect(fitDataLabelLines(text, room.maxWidth, room.maxHeight, 23, width, true)).toEqual(lines);
  });

  it('starts no wrapped line with the space between two words', () => {
    // One unit per character: `funds,` fits on a line, its space does not.
    expect(fitDataLabelLines('funds, 7%', 6, 100, 10, value => value.length)).toEqual(['funds, ', '7%']);
  });
});

describe('places of pie labels', () => {
  // Centres measured in PDFs of PowerPoint for Windows, from the middle of a pie of
  // radius 92.6 pt: label size, middle and angle of the slice in degrees from the top.
  const chart = { x: -154, y: -118.5, w: 308, h: 237 };
  const place = (
    position: string, mid: number, sweep: number, w: number, h: number,
    placed = new Map<number, DataLabelRect>(), explosion = 0, radius = 92.6, room: DataLabelRect = chart,
    manualLayout?: ChartManualLayout,
  ) => resolveDataLabelPlacement({
    kind: 'slice', x: 0, y: 0, radius, explosion, position, placed, room, office: true,
    angle: (mid - 90) * Math.PI / 180, sweep: sweep * Math.PI / 180,
  }, chart, { w, h }, 12, manualLayout, chart, 1)!;

  const apart = (placed: Map<number, DataLabelRect>) => [...placed.values()].every((a, i, boxes) => boxes.slice(i + 1).every(b =>
    a.x + a.w <= b.x + 1e-9 || b.x + b.w <= a.x + 1e-9 || a.y + a.h <= b.y + 1e-9 || b.y + b.h <= a.y + 1e-9));

  it.each([
    ['inside, the far corner on the rim', 45, 90, 19.4, 16.8, 55.9, -55.8],
    ['inside, beside the centre', 270, 90, 19.4, 16.8, -81.5, 0],
    ['outside, the side on the rim', 2.5, 5, 12.7, 16.8, 4.1, -102],
    ['outside, the corner on the rim', 220, 10, 19.4, 16.8, -67.6, 78.8],
  ])('puts the automatic label %s', (_name, mid, sweep, w, h, x, y) => {
    const box = place('bestFit', mid, sweep, w, h);
    expect(Math.hypot(box.x - x, box.y - y)).toBeLessThan(3);
  });

  it('moves an automatic label past a former one and along the rim at the edge of the room', () => {
    const placed = new Map<number, DataLabelRect>();
    place('bestFit', 315, 10, 19.4, 16.8, placed);
    const second = place('bestFit', 322, 7, 19.4, 16.8, placed);
    const alone = place('bestFit', 322, 7, 19.4, 16.8);
    expect(Math.hypot(second.x - alone.x, second.y - alone.y)).toBeGreaterThan(1);
    expect(apart(placed)).toBe(true);
    const room = { ...chart, y: chart.y + 4, h: chart.h - 4 };
    const held = place('bestFit', 2.5, 5, 17.1, 30, undefined, 0, 92.6, room);
    expect(held.rect.y).toBeCloseTo(room.y);
    expect(Math.hypot(held.rect.x, held.rect.y + held.rect.h)).toBeCloseTo(92.6);
  });

  it('keeps automatic labels apart, in the order of the slices and near their own', () => {
    for (const [count, w, all] of [[12, 40, true], [40, 20, true], [90, 60, false]] as const) {
      const placed = new Map<number, DataLabelRect>();
      const drawn = Array.from({ length: count }, (_, i) => (i + 0.5) * 360 / count).flatMap(mid => {
        const label = place('bestFit', mid, 360 / count, w, 14, placed);
        return label ? [{ mid, ...label }] : [];
      });
      expect(apart(placed)).toBe(true);
      expect(drawn).toHaveLength(placed.size);
      expect(drawn.length === count).toBe(all);
      const around = drawn.map(({ x, y }) => (Math.atan2(x, -y) * 180 / Math.PI + 360) % 360);
      expect(around).toEqual([...around].sort((a, b) => a - b));
      for (const { mid, rect } of drawn) {
        expect(rect.x).toBeGreaterThanOrEqual(chart.x);
        expect(rect.x + rect.w).toBeLessThanOrEqual(chart.x + chart.w + 1e-9);
        const [x, y] = [92.6 * Math.sin(mid * Math.PI / 180), -92.6 * Math.cos(mid * Math.PI / 180)];
        const away = Math.hypot(
          Math.max(0, rect.x + 3 - x, x - rect.x - rect.w + 3),
          Math.max(0, rect.y + 1.5 - y, y - rect.y - rect.h + 1.5),
        );
        expect(away).toBeLessThanOrEqual(3.5 * 12 + 1e-9);
      }
    }
  });

  it('keeps a label without a free place inside if half of it fits the slice', () => {
    const wall = new Map([[Math.PI, { x: -154, y: 85, w: 308, h: 35 }]]);
    const box = place('bestFit', 180, 40, 90, 14, wall);
    expect([box.x, box.y < 85]).toEqual([expect.closeTo(0), true]);
    expect(place('bestFit', 180, 5, 90, 14, wall)).toBeNull();
  });

  it('asked twice for one slice, does not avoid its own place', () => {
    const placed = new Map<number, DataLabelRect>();
    const first = place('bestFit', 45, 90, 30, 16, placed);
    expect(place('bestFit', 45, 90, 30, 16, placed).rect).toEqual(first.rect);
    expect(placed.size).toBe(1);
  });

  it('counts an authored offset from the place of the label alone, which stays free', () => {
    const placed = new Map<number, DataLabelRect>();
    place('bestFit', 315, 10, 19.4, 16.8, placed);
    const layout = { xMode: 'factor', yMode: 'factor', x: -0.1, y: 0 } as const;
    const alone = place('bestFit', 322, 7, 19.4, 16.8);
    const moved = place('bestFit', 322, 7, 19.4, 16.8, placed, 0, 92.6, chart, layout);
    expect([moved.x, moved.y]).toEqual([expect.closeTo(alone.x - 30.8), expect.closeTo(alone.y)]);
    expect(placed.size).toBe(1);
    // PowerPoint: a name of two lines on a slice of 7 degrees, the chart's edge above it.
    const above = (offset?: ChartManualLayout) =>
      place('bestFit', 356.4, 7.2, 65.3, 25.7, undefined, 0, 83.4, { x: -180, y: -108, w: 360, h: 216 }, offset);
    expect(above().x).toBeLessThan(-40);
    expect(Math.abs(above({ ...layout, x: 0 }).x + 11.8)).toBeLessThan(1);
  });

  it('places an automatic label that is wider than the pie', () => {
    const box = place('bestFit', 175, 11, 61, 14, undefined, 0, 20);
    expect(box.rect.y).toBeGreaterThan(19);
  });

  it('moves the label with an exploded slice', () => {
    expect(place('inEnd', 90, 90, 20, 16, undefined, 10).x).toBeCloseTo(place('inEnd', 90, 90, 20, 16).x + 10);
    expect(place('bestFit', 90, 90, 20, 16, undefined, 10).x).toBeCloseTo(place('bestFit', 90, 90, 20, 16).x + 10);
  });
});
