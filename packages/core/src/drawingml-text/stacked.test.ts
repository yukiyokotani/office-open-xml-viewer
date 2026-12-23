import { describe, expect, it } from 'vitest';
import { layoutStackedText, type StackedParagraph, type StackedLayoutOptions } from './stacked.js';
import { stackedFaceBox, STACKED_CELL_FACTOR } from './stacked-faces.js';
import { fontBoxAmbiguous } from '../fonts/face-box.js';
import { stackedClusters, stackedVerticalGlyphText } from './stacked-glyphs.js';

// A 1.1172 em face box at 24 px: cell = 7/6 × 1.1172 × 24 = 31.28.
const CELL = STACKED_CELL_FACTOR * (2288 / 2048) * 24;
const RECT = { left: 0, top: 0, width: 185.6, height: 172.8 };

type Style = { tag: string };
const S: Style = { tag: 'a' };
const para = (texts: string[], extra: Partial<StackedParagraph<Style>> = {}): StackedParagraph<Style> => ({
  runs: texts.map((text) => ({ type: 'text' as const, text, style: S })),
  emptyThickness: CELL,
  ...extra,
});
const options = (extra: Partial<StackedLayoutOptions<Style>> = {}): StackedLayoutOptions<Style> => ({
  direction: 'wordArtVert',
  rect: RECT,
  wrap: true,
  pxPerPt: 1,
  glyphs: (text, style) => [...text].map((ch) => ({
    text: ch, style, kind: 'upright' as const, advance: CELL, thickness: CELL, space: ch === ' ',
  })),
  ...extra,
});
const axes = (paragraphs: StackedParagraph<Style>[], extra: Partial<StackedLayoutOptions<Style>> = {}) =>
  layoutStackedText(paragraphs, options(extra)).columns.map((c) => c.axisX);

// Expected values follow the model; the comments give the PowerPoint export
// (issue #1626 controls, text y corrected for the export's 1.0015 scale).
describe('layoutStackedText (wordArtVert / wordArtVertRtl)', () => {
  it('stacks columns from the start side, half a cell from the edge', () => {
    // FV02 "ABCDEFGHIJKLMN" in a 172.8 pt column: 5 per column, axes 15.23 / 46.90 / 77.93.
    const l = layoutStackedText([para(['ABCDEFGHIJKLMN'])], options());
    expect(l.columns.map((c) => c.axisX)).toEqual([CELL / 2, CELL * 1.5, CELL * 2.5].map((v) => expect.closeTo(v, 6)));
    expect(l.glyphs.filter((g) => g.column === 0).map((g) => g.text).join('')).toBe('ABCDE');
    expect(l.glyphs[1].cellTop).toBeCloseTo(CELL, 6);
    // FR02: right to left from the right edge (15.65 / 46.65 / 78.30 from the right).
    expect(axes([para(['ABCDEFGHIJKLMN'])], { direction: 'wordArtVertRtl' }))
      .toEqual([185.6 - CELL / 2, 185.6 - CELL * 1.5, 185.6 - CELL * 2.5].map((v) => expect.closeTo(v, 6)));
  });

  it('wraps at spaces, keeps the trailing space in its column and starts a column per paragraph', () => {
    // FV05 "Hi all foo bar": columns "Hi␠" / "all␠" / "foo␠" / "bar".
    const l = layoutStackedText([para(['Hi all foo bar'])], options());
    const cols = [0, 1, 2, 3].map((c) => l.glyphs.filter((g) => g.column === c).map((g) => g.text).join(''));
    expect(cols).toEqual(['Hi ', 'all ', 'foo ', 'bar']);
    expect(axes([para(['AB']), para(['CDE']), para(['F'])])).toHaveLength(3);
    // wrap="none" never breaks (FV06 runs past the box bottom).
    expect(layoutStackedText([para(['ABCDEFGH'])], options({ wrap: false })).columns).toHaveLength(1);
  });

  it('puts lnSpc extra on the page-right side and paragraph spacing per direction', () => {
    const spaced = (extra: Partial<StackedParagraph<Style>>) => [para(['ABCD'], extra), para(['EFGH'], extra)];
    const pct150 = { lineSpacing: { type: 'pct' as const, val: 150000 }, spaceBefore: { type: 'pts' as const, val: 12 } };
    // FV07: 16.08, 62.89 — spcBef lies right of paragraph 2's column.
    expect(axes(spaced(pct150))).toEqual([CELL / 2, CELL * 1.5 + CELL / 2].map((v) => expect.closeTo(v, 6)));
    // FR07: 30.64, 89.71 from the right — spcBef between the paragraphs.
    const r = axes(spaced(pct150), { direction: 'wordArtVertRtl' }).map((x) => 185.6 - x);
    expect(r).toEqual([CELL, CELL * 2 + 12 + CELL / 2].map((v) => expect.closeTo(v, 6)));
    // SPV02 spcAft 12 on all three: 27.53, 70.67, 102.46 — the first paragraph's
    // spcAft lies left of its column, the last one's is suppressed.
    const aft = [para(['AB'], { spaceAfter: { type: 'pts', val: 12 } }), para(['CD'], { spaceAfter: { type: 'pts', val: 12 } }),
      para(['EF'], { spaceAfter: { type: 'pts', val: 12 } })];
    expect(axes(aft)).toEqual([12 + CELL / 2, 24 + CELL * 1.5, 24 + CELL * 2.5].map((v) => expect.closeTo(v, 6)));
    // spcFirstLastPara restores it (SPV06: 113.99 for the third column).
    expect(axes(aft, { spcFirstLastPara: true })[2]).toBeCloseTo(36 + CELL * 2.5, 6);
  });

  it('keeps the natural descent of the last line when spacing shortens the lines', () => {
    // LSVU80 lnSpc 80 %: pitches 25.22 / 24.48 / 25.22 / 26.64 (H 25.02; last H + (L - H) / 4).
    const H = CELL * 0.8;
    const five = [0, 1, 2, 3, 4].map(() => para(['HH'], { lineSpacing: { type: 'pct', val: 80000 } }));
    const v = axes(five, { rect: { ...RECT, width: 205.6 } });
    const pitches = v.slice(1).map((x, i) => x - v[i]);
    expect(pitches.slice(0, 3)).toEqual([H, H, H].map((p) => expect.closeTo(p, 6)));
    expect(pitches[3]).toBeCloseTo(H + (CELL - H) / 4, 6);
    // First column: the reduced descent 0.25 H + L / 4 (LSVU80 14.37).
    expect(v[0]).toBeCloseTo(0.25 * H + CELL / 4, 6);
    // wordArtVertRtl keeps every pitch at H; the last descent sits on the far side.
    const r = axes(five, { direction: 'wordArtVertRtl', rect: { ...RECT, width: 205.6 } });
    expect(r.slice(1).map((x, i) => r[i] - x)).toEqual([H, H, H, H].map((p) => expect.closeTo(p, 6)));
  });

  it('anchors the block across the columns and anchorCtr centres it along them', () => {
    const two = [para(['AB']), para(['CDE'])];
    // ANV3 anchor b: the last column's axis half a cell from the right.
    expect(axes(two, { anchor: 'b' })[1]).toBeCloseTo(185.6 - CELL / 2, 6);
    expect(axes(two, { anchor: 'ctr' })[0]).toBeCloseTo((185.6 - 2 * CELL) / 2 + CELL / 2, 6);
    // ANR3 anchor b in Rtl: the block sits at the left edge.
    expect(axes(two, { anchor: 'b', direction: 'wordArtVertRtl' })[1]).toBeCloseTo(CELL / 2, 6);
    // ANV4 anchorCtr: columns keep a common top, the longest one centred.
    const l = layoutStackedText(two, options({ anchorCtr: true }));
    expect(l.glyphs[0].cellTop).toBeCloseTo((172.8 - 3 * CELL) / 2, 6);
    expect(l.glyphs[2].cellTop).toBeCloseTo(l.glyphs[0].cellTop, 6);
  });

  it('aligns along each column; just stretches spaces, dist spreads glyphs', () => {
    const tops = (algn: string, text = 'BCD') =>
      layoutStackedText([para([text], { alignment: algn })], options({ rect: { ...RECT, height: 212.8 } }))
        .glyphs.filter((g) => !g.space).map((g) => g.cellTop);
    expect(tops('r')[2]).toBeCloseTo(212.8 - CELL, 6); // ALV3: last glyph at the bottom
    expect(tops('ctr')[0]).toBeCloseTo((212.8 - 3 * CELL) / 2, 6);
    expect(tops('dist')).toEqual([0, (212.8 - CELL) / 2, 212.8 - CELL].map((v) => expect.closeTo(v, 6)));
    expect(tops('dist', 'A')[0]).toBeCloseTo((212.8 - CELL) / 2, 6); // one glyph is centred
    // ALV6 just "AB CDE FG HIJ KL": the first column ends at the bottom through its space.
    const just = tops('just', 'AB CDE FG HIJ KL');
    expect(just[4]).toBeCloseTo(212.8 - CELL, 6);
    expect(just[1]).toBeCloseTo(CELL, 6);
  });
});

describe('layoutStackedText input size', () => {
  it('lays out a 150,000-glyph run without spreading it into an argument list', () => {
    const text = 'A'.repeat(150_000);
    const one = layoutStackedText([para([text])], options({ wrap: false }));
    expect(one.glyphs).toHaveLength(150_000);
    expect(one.columns[0].thickness).toBeCloseTo(CELL, 6);
    const centred = layoutStackedText([para([text])], options({ wrap: false, anchorCtr: true }));
    expect(centred.glyphs[0].cellTop).toBeCloseTo((172.8 - 150_000 * CELL) / 2, 3);
    // Wrapped into columns of five cells: 30,000 columns in one paragraph.
    const wrapped = layoutStackedText([para(['A '.repeat(75_000)])], options());
    expect(wrapped.columns.length).toBeGreaterThan(20_000);
  }, 60_000);
});

describe('stacked face box and character classes', () => {
  it('measures the face box of the painting font at a large size', () => {
    const fonts: string[] = [];
    const context = {
      font: 'initial',
      measureText: () => ({ fontBoundingBoxAscent: 905, fontBoundingBoxDescent: 212 }) as TextMetrics,
    };
    const probe = new Proxy(context, {
      set(target, key, value) {
        if (key === 'font') fonts.push(value as string);
        return Reflect.set(target, key, value);
      },
    });
    expect(stackedFaceBox(probe, 'bold 24px "Any Face", sans-serif')).toEqual({ ascent: 0.905, descent: 0.212 });
    expect(fonts[0]).toBe('bold 1000px "Any Face", sans-serif');
    expect(context.font).toBe('initial');
    const empty = { font: '', measureText: () => ({ fontBoundingBoxAscent: 0, fontBoundingBoxDescent: 0 }) as TextMetrics };
    expect(stackedFaceBox(empty, '12px x')).toBeUndefined();
  });

  it('measures the box under the alphabetic baseline and restores the caller state', () => {
    for (const baseline of ['top', 'middle'] as const) {
      const context = {
        font: '9px serif',
        textBaseline: baseline as string,
        // The font box follows textBaseline, as Canvas reports it.
        measureText: () => ({
          fontBoundingBoxAscent: context.textBaseline === 'alphabetic' ? 905 : 0,
          fontBoundingBoxDescent: context.textBaseline === 'alphabetic' ? 212 : 1117,
        }) as TextMetrics,
      };
      expect(stackedFaceBox(context, '24px "Any Face"')).toEqual({ ascent: 0.905, descent: 0.212 });
      expect(context.textBaseline).toBe(baseline);
      expect(context.font).toBe('9px serif');
    }
  });

  it('declines the box of a family registered as several faces for the style', () => {
    type Face = { family: string; style: string; weight: string; unicodeRange: string };
    const realm = (faces: Face[]) => ({
      font: '',
      canvas: { ownerDocument: { fonts: { forEach: (fn: (face: Face) => void) => faces.forEach(fn) } } },
      measureText: () => ({ fontBoundingBoxAscent: 905, fontBoundingBoxDescent: 212 }) as TextMetrics,
    });
    const latin = { family: 'Split Face', style: 'normal', weight: '400', unicodeRange: 'U+0-7F' };
    const cjk = { ...latin, unicodeRange: 'U+3000-9FFF' };
    expect(stackedFaceBox(realm([latin, cjk]), '24px "Split Face", sans-serif')).toBeUndefined();
    expect(fontBoxAmbiguous(realm([latin, cjk]), '24px "Split Face"')).toBe(true);
    // Canvas reports the box of the face U+0020 selects (CSS Fonts 4 §5.2), so
    // a text that this face alone draws has a box, in either order.
    for (const faces of [[latin, cjk], [cjk, latin]]) {
      const font = '24px "Split Face", sans-serif';
      expect(stackedFaceBox(realm(faces), font, 'Ab 1')).toEqual({ ascent: 0.905, descent: 0.212 });
      expect(stackedFaceBox(realm(faces), font, '漢')).toBeUndefined();
      expect(stackedFaceBox(realm(faces), font, 'A漢')).toBeUndefined();
      // In neither range: another family paints it.
      expect(stackedFaceBox(realm(faces), font, 'é')).toBeUndefined();
    }
    // Where ranges overlap the last declared face draws (§4.5).
    const letters = { ...latin, unicodeRange: 'U+41-5A' };
    expect(fontBoxAmbiguous(realm([latin, letters]), '24px "Split Face"', 'a')).toBe(false);
    expect(fontBoxAmbiguous(realm([latin, letters]), '24px "Split Face"', 'A')).toBe(true);
    expect(fontBoxAmbiguous(realm([letters, latin]), '24px "Split Face"', 'A')).toBe(false);
    // No face with the space, one still loading, or faces that are not one
    // composite face: no attribution.
    expect(fontBoxAmbiguous(realm([letters, cjk]), '24px "Split Face"', 'A')).toBe(true);
    const loading = { ...latin, status: 'loading' };
    expect(fontBoxAmbiguous(realm([cjk, loading]), '24px "Split Face"', 'A')).toBe(true);
    expect(fontBoxAmbiguous(realm([latin, { ...cjk, weight: '100 900' }]), '24px "Split Face"', 'A')).toBe(true);
    // A bold face beside the regular one is another tuple: not ambiguous.
    expect(stackedFaceBox(realm([latin, { ...cjk, weight: '700' }]), '24px "Split Face"'))
      .toEqual({ ascent: 0.905, descent: 0.212 });
    // The first registered family decides; an unregistered (installed) one
    // before it does not make a later split family's box its own.
    expect(fontBoxAmbiguous(realm([latin, cjk]), '24px "Other", "Split Face"')).toBe(true);
    expect(fontBoxAmbiguous(realm([latin, cjk]), '24px "Other", sans-serif, "Split Face"')).toBe(false);
  });

  it('stands a sideways character as a vertical glyph only when the painting face draws its form', () => {
    const advances = { upright: 10, verticalGlyph: 20, rotated: (ch: string) => 30 + ch.length };
    const drawn = new Set(['︵', '︑']);
    const face = { drawsVerticalForm: (form: string) => drawn.has(form) };
    const kinds = (text: string) => stackedClusters(text, face, advances).map((c) => c.kind[0]).join('');
    // ( and ー have no vertical presentation form; 「 has one the face lacks.
    expect(kinds('(（、「ーA日')).toBe('rvvrruu');
    expect(kinds('（')).toBe('v');
    expect(stackedClusters('（', { drawsVerticalForm: () => false }, advances)[0].kind).toBe('rotated');
    // One cell per grapheme cluster, classed by its base; a cluster with a
    // mark has no lone form and rotates.
    expect(stackedClusters('（́A(（', face, advances)).toEqual([
      { text: '（́', kind: 'rotated', advance: 32 },
      { text: 'A', kind: 'upright', advance: 10 },
      { text: '(', kind: 'rotated', advance: 31 },
      { text: '（', kind: 'verticalGlyph', advance: 20 },
    ]);
    // Paragraph markers stand upright whatever their characters.
    expect(stackedClusters('（', face, advances, true)[0].kind).toBe('upright');
  });

  it('draws a vertical glyph as its presentation form', () => {
    expect(stackedVerticalGlyphText({ text: '（' })).toBe('︵');
    expect(stackedVerticalGlyphText({ text: '、' })).toBe('︑');
    expect(stackedVerticalGlyphText({ text: '（́' })).toBeNull();
    expect(stackedVerticalGlyphText({ text: 'ー' })).toBeNull();
  });
});

it.each(['wordArtVert', 'wordArtVertRtl'] as const)('%s wraps an upright inline object atomically using its column extent', (direction) => {
  const object = { type: 'object' as const, width: 48, style: S, payload: 'equation' };
  const result = layoutStackedText([para([], { runs: [
    { type: 'text', text: 'A', style: S }, object,
    { type: 'text', text: 'B', style: S },
  ] })], options({ direction, rect: { ...RECT, height: CELL + 48 },
    objectGlyph: (segment) => ({ text: String(segment.payload), style: segment.style,
      kind: 'upright', advance: segment.width, thickness: 72, space: false }),
  }));
  expect(result.glyphs.map((g) => [g.text, g.column, g.cellTop])).toEqual([
    ['A', 0, 0], ['equation', 0, CELL], ['B', 1, 0],
  ]);
  expect(result.columns[0].thickness).toBe(72);
  expect(Math.sign(result.columns[1].axisX - result.columns[0].axisX))
    .toBe(direction === 'wordArtVert' ? 1 : -1);
});

it.each(['wordArtVert', 'wordArtVertRtl'] as const)('%s preserves blank display columns and zero inline advance for unavailable objects', (direction) => {
  for (const display of [false, true]) {
    const result = layoutStackedText([para([], { runs: [
      { type: 'text', text: 'A', style: S },
      { type: 'object', width: 0, style: S, display },
      { type: 'text', text: 'B', style: S },
    ] })], options({ direction, objectGlyph: ({ style }) => ({
      text: '', style, kind: 'upright', advance: 0, thickness: 0, space: false,
    }) }));
    expect(result.columns.map((c) => c.thickness)).toEqual(display ? [CELL, CELL, CELL] : [CELL]);
    expect(result.blockWidth).toBeCloseTo((display ? 3 : 1) * CELL);
    const [a, b] = result.glyphs;
    expect(result.glyphs.map((g) => [g.text, g.column, g.cellTop])).toEqual([
      ['A', 0, 0], ['B', display ? 2 : 0, display ? 0 : CELL],
    ]);
    expect(b.axisX - a.axisX).toBeCloseTo(display ? (direction === 'wordArtVert' ? 2 : -2) * CELL : 0);
  }
});

// The prefix is atomic: it consumes the first column's wrap/alignment budget,
// never repeats on a continuation, and participates in that column's thickness.
it('includes an atomic prefix in first-column wrapping, alignment and anchoring', () => {
  const p = para(['ABC'], { firstLineIndent: -CELL / 2,
    firstLinePrefix: { advance: 2 * CELL, thickness: 2 * CELL } });
  const l = layoutStackedText([p], options({ rect: { ...RECT, height: 3 * CELL } }));
  expect(l.glyphs.map(g => [g.text, g.column, g.cellTop / CELL])).toEqual([
    ['A', 0, 1.5], ['B', 1, 0], ['C', 1, 1],
  ]);
  expect(l.columns[0].thickness).toBe(2 * CELL);
  expect(l.columns[0].prefixTop).toBeCloseTo(-CELL / 2);
  expect(l.columns[1].prefixTop).toBeUndefined();
  const centered = layoutStackedText([para(['A'], { firstLinePrefix: p.firstLinePrefix })],
    options({ rect: { ...RECT, height: 4 * CELL }, anchorCtr: true }));
  expect(centered.columns[0].prefixTop).toBeCloseTo(CELL / 2);
  expect(centered.glyphs[0].cellTop).toBeCloseTo(2.5 * CELL);
});
