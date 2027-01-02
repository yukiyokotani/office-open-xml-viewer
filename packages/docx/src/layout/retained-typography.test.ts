import { describe, expect, it } from 'vitest';
import { stableFingerprint } from './fingerprint.js';
import {
  leaderGlyphOrigins,
  groupedRunBorderFragments,
  retainedEmphasisGlyphs,
  retainedTextDecorations,
  ruleProbe,
} from './retained-typography.js';

const fontRoute = {
  familyList: '"Test Sans"', scope: 'native', fingerprint: 'test-font-route',
} as const;

describe('retained typography geometry', () => {
  it('retains the selected authored emphasis glyph and its authoritative face geometry', () => {
    const common = {
      origin: { xPt: 10, yPt: 30 },
      clusters: [
        { range: { start: 0, end: 1 }, offset: { xPt: 0, yPt: 0 }, advancePt: 9 },
        { range: { start: 1, end: 2 }, offset: { xPt: 9, yPt: 0 }, advancePt: 4 },
        { range: { start: 2, end: 3 }, offset: { xPt: 13, yPt: 0 }, advancePt: 11 },
      ],
      clusterInk: [
        { text: '観', range: { start: 0, end: 1 }, ink: { xMinPt: 1, xMaxPt: 8, ascentPt: 7, descentPt: 2 } },
        { text: ' ', range: { start: 1, end: 2 }, ink: { xMinPt: 0, xMaxPt: 4, ascentPt: 0, descentPt: 0 } },
        { text: '察', range: { start: 2, end: 3 }, ink: { xMinPt: 2, xMaxPt: 10, ascentPt: 8, descentPt: 1 } },
      ],
      mark: {
        inkBounds: { xMinPt: -1, xMaxPt: 3, ascentPt: 4, descentPt: 1 },
        fontRoute, fontSizePt: 6, fontWeight: 700, fontStyle: 'italic' as const,
        color: { kind: 'explicit' as const, color: '#123456' },
      },
      scaleX: 1,
    };
    const glyphFor = (authored: string, glyph: string) => retainedEmphasisGlyphs({
      ...common, authored, glyph,
    });

    const dot = glyphFor('dot', '•');
    const comma = glyphFor('comma', '﹅');
    const circle = glyphFor('circle', '○');
    expect(dot.map((operation) => operation.text)).toEqual(['•', '•']);
    expect(comma.map((operation) => operation.text)).toEqual(['﹅', '﹅']);
    expect(circle.map((operation) => operation.text)).toEqual(['○', '○']);
    expect(circle[0]).toMatchObject({
      origin: { xPt: 13.5, yPt: 22 },
      fontRoute, fontSizePt: 6, fontWeight: 700, fontStyle: 'italic',
      inkBounds: { xMinPt: -1, xMaxPt: 3, ascentPt: 4, descentPt: 1 },
    });
    expect(circle[1]).toMatchObject({ origin: { xPt: 28, yPt: 21 } });
    expect(glyphFor('underDot', '•')[0]).toMatchObject({ origin: { xPt: 13.5, yPt: 36 } });
    expect(circle[0]).not.toHaveProperty('points');
    expect(circle[0]).not.toHaveProperty('stroke');
    expect(structuredClone(circle)).toEqual(circle);
    expect(stableFingerprint('emphasis', circle)).toBe(stableFingerprint('emphasis', structuredClone(circle)));
  });

  it('takes the thickness of a rule from library policy where the engine clamps ink at the baseline', () => {
    // WebKit at 20pt: true ink of `-` 6.2 to 4.4 above, of `_` 2.6 to 4 below.
    const metric = (ascentPt: number, descentPt: number) =>
      ({ ascentPt: 18, descentPt: 4, inkBounds: { xMinPt: 0, xMaxPt: 10, ascentPt, descentPt } });
    const engine = (ink: Record<'-' | '_', readonly [number, number]>) => (glyph: '-' | '_', fontSizePt: number) =>
      metric(ink[glyph][0] * fontSizePt / 20, ink[glyph][1] * fontSizePt / 20);
    const clamped = engine({ '-': [6.2, 0], _: [0, 4] });
    const lines = retainedTextDecorations({
      origin: { xPt: 0, yPt: 0 }, advancePt: 20, color: '#000',
      underline: { color: '#000', probe: ruleProbe('_', clamped, 20) },
      strike: { double: false, probe: ruleProbe('-', clamped, 20) },
    });
    expect(lines.map(({ kind, widthPt, from }) => [kind, widthPt.toFixed(4), from.yPt.toFixed(4)].join(' ')))
      .toEqual(['underline 1.0000 3.5000', 'strikethrough 1.0000 -5.7000']);
    // Measured near edges are kept, also of a low line that starts at the baseline.
    const touching = engine({ '-': [6.2, -4.4], _: [0, 2] });
    for (const [glyph, ascentPt, descentPt] of [['-', 6.2, -4.4], ['_', 0, 2]] as const) {
      const ink = ruleProbe(glyph, touching, 20).inkBounds!;
      expect(ink.ascentPt).toBeCloseTo(ascentPt, 9);
      expect(ink.descentPt).toBeCloseTo(descentPt, 9);
    }
  });

  it('keeps rules of small text thin where the engine gives ink in whole pixels', () => {
    // Chromium on Linux: the low line of a 9px face reaches from 0 to 2px.
    const whole = (glyph: '-' | '_', size: number) => {
      const [topPt, bottomPt] = glyph === '_' ? [0.075 * size, 0.125 * size] : [-0.28 * size, -0.2 * size];
      return { ascentPt: size, descentPt: size / 4, inkBounds: {
        xMinPt: 0, xMaxPt: size / 2, ascentPt: -Math.floor(topPt), descentPt: Math.ceil(bottomPt),
      } };
    };
    const [underline, strike] = retainedTextDecorations({
      origin: { xPt: 0, yPt: 0 }, advancePt: 20, color: '#000',
      underline: { color: '#000', probe: ruleProbe('_', whole, 9) },
      strike: { double: false, probe: ruleProbe('-', whole, 9) },
    });
    expect(Math.abs(underline!.widthPt - 0.45)).toBeLessThan(0.09);
    expect(Math.abs(underline!.from.yPt - 0.9)).toBeLessThan(0.09);
    expect(Math.abs(strike!.widthPt - 0.72)).toBeLessThan(0.09);
    expect(Math.abs(strike!.from.yPt + 2.16)).toBeLessThan(0.09);
  });

  it('takes the place of an underline and thickness from the low line of the face (word-underline-face-position)', () => {
    const [underline] = retainedTextDecorations({
      origin: { xPt: 5, yPt: 10 }, advancePt: 20,
      color: '#000000',
      underline: {
        authoredStyle: 'single', color: '#112233',
        probe: {
          ascentPt: 2, descentPt: 2,
          inkBounds: { xMinPt: 0, xMaxPt: 5, ascentPt: -.5, descentPt: 1.5 },
        },
      },
    });
    expect(underline).toMatchObject({
      kind: 'underline', widthPt: 1, color: '#112233',
      from: { xPt: 5, yPt: 11 }, to: { xPt: 25, yPt: 11 },
    });
  });

  it.each([
    // [low line centre, thickness] -> [top edge, thickness]
    ['a small size', [1.4, 0.8], [0.5, 1.4]],
    ['a large size', [4.5, 1], [2, 2.5]],
  ] as const)('draws a thick underline as one rule for %s (word-thick-underline-geometry)', (_name, face, rule) => {
    const [centerPt, thicknessPt] = face;
    const underlines = retainedTextDecorations({
      origin: { xPt: 5, yPt: 10 }, advancePt: 20,
      color: '#000000',
      underline: {
        authoredStyle: 'thick', color: '#112233',
        probe: { ascentPt: 2, descentPt: 2, inkBounds: {
          xMinPt: 0, xMaxPt: 5, ascentPt: thicknessPt / 2 - centerPt, descentPt: centerPt + thicknessPt / 2,
        } },
      },
    });
    expect(underlines).toHaveLength(1);
    expect(underlines[0]).toMatchObject({ kind: 'underline', style: 'solid', authoredStyle: 'thick' });
    expect(underlines[0]!.widthPt).toBeCloseTo(rule[1], 9);
    expect(underlines[0]!.from.yPt - underlines[0]!.widthPt / 2).toBeCloseTo(10 + rule[0], 9);
  });

  it('omits absent optional authored underline style from the canonical retained node', () => {
    const [underline] = retainedTextDecorations({
      origin: { xPt: 5, yPt: 10 }, advancePt: 20,
      color: '#000000',
      underline: {
        color: '#112233',
        probe: { ascentPt: 2, descentPt: 2 },
      },
    });

    expect(underline).toEqual({
      kind: 'underline', color: '#112233', widthPt: 2, style: 'solid',
      from: { xPt: 5, yPt: 10 }, to: { xPt: 25, yPt: 10 },
    });
    expect(underline).not.toHaveProperty('authoredStyle');
    expect(structuredClone(underline)).toEqual(underline);
  });

  it('centers a shaped tab-leader sequence inside the authored tab interval', () => {
    expect(leaderGlyphOrigins({
      interval: { xPt: 10, yPt: 4, widthPt: 23, heightPt: 12 },
      baselinePt: 14,
      glyph: '.',
      advancePt: 5,
      fontRoute,
      fontSizePt: 10,
      fontWeight: 700,
      fontStyle: 'normal',
      color: { kind: 'explicit', color: '#123456' },
    })).toEqual([
      expect.objectContaining({ text: '.', origin: { xPt: 11.5, yPt: 14 } }),
      expect.objectContaining({ text: '.', origin: { xPt: 16.5, yPt: 14 } }),
      expect.objectContaining({ text: '.', origin: { xPt: 21.5, yPt: 14 } }),
      expect.objectContaining({ text: '.', origin: { xPt: 26.5, yPt: 14 } }),
    ]);
  });

  it.each([
    [{ xPt: 10.5, widthPt: 23 }, [15, 20, 25]],
    [{ xPt: 12, widthPt: 23 }, [15, 20, 25, 30]],
    [{ xPt: 11, widthPt: 6 }, []],
  ])('stands the tab leader at whole advances from the page edge in %o (WORD_TAB_LEADER_GRID)', (interval, expected) => {
    expect(leaderGlyphOrigins({
      interval: { yPt: 4, heightPt: 12, ...interval }, baselinePt: 14, glyph: '.', advancePt: 5, onGrid: true,
      fontRoute, fontSizePt: 10, fontWeight: 400, fontStyle: 'normal', color: { kind: 'default' },
    }).map(({ origin }) => origin.xPt)).toEqual(expected);
  });

  it('groups visually adjacent equal run borders and includes owned justification slack', () => {
    const border = {
      val: 'single', color: '#123456', widthPt: 1, spacePt: 2,
      themeColor: 'accent1', themeTint: '66', shadow: false, frame: false,
    } as const;
    const fragments = groupedRunBorderFragments([
      { bounds: { xPt: 10, yPt: 5, widthPt: 12, heightPt: 10 }, trailingSlackPt: 3, border },
      { bounds: { xPt: 25, yPt: 5, widthPt: 8, heightPt: 10 }, trailingSlackPt: 0, border },
    ]);

    expect(fragments).toHaveLength(4);
    expect(fragments).toContainEqual(expect.objectContaining({
      edge: 'top', from: { xPt: 8, yPt: 3 }, to: { xPt: 35, yPt: 3 },
    }));
    expect(fragments).toContainEqual(expect.objectContaining({
      edge: 'bottom', from: { xPt: 8, yPt: 17 }, to: { xPt: 35, yPt: 17 },
    }));
  });

  it('retains authored DOCX border tokens separately from shared paint treatment', () => {
    const fragments = groupedRunBorderFragments([
      {
        bounds: { xPt: 0, yPt: 0, widthPt: 20, heightPt: 10 }, trailingSlackPt: 0,
        border: { val: 'dotDash', color: '#123456', widthPt: 2, spacePt: 0 },
      },
    ]);
    const doubled = groupedRunBorderFragments([
      {
        bounds: { xPt: 0, yPt: 0, widthPt: 20, heightPt: 10 }, trailingSlackPt: 0,
        border: { val: 'double', color: '#123456', widthPt: 3, spacePt: 0 },
      },
    ]);
    const equivalentPaint = groupedRunBorderFragments([
      {
        bounds: { xPt: 0, yPt: 0, widthPt: 20, heightPt: 10 }, trailingSlackPt: 0,
        border: { val: 'dashDotStroked', color: '#123456', widthPt: 2, spacePt: 0 },
      },
    ]);

    expect(fragments[0]).toMatchObject({
      authoredStyle: 'dotDash', style: 'dashed', dashPatternPt: [2, 4, 6, 4],
    });
    expect(equivalentPaint[0]).toMatchObject({
      authoredStyle: 'dashDotStroked', style: 'dashed', dashPatternPt: [2, 4, 6, 4],
    });
    expect(stableFingerprint('border', fragments[0])).not.toBe(
      stableFingerprint('border', equivalentPaint[0]),
    );
    expect(doubled[0]).toMatchObject({
      authoredStyle: 'double', style: 'double', dashPatternPt: [],
    });
  });
});
