import { describe, expect, it } from 'vitest';
import type { ParagraphBorders } from '../types.js';
import { bottomBorderExtentPt, resolveParagraphBorderEdges, topBorderExtentPt, wordParagraphBorderThicknessPt } from './paragraph-border-adjacency.js';
import type { ParagraphLayoutSource } from './text.js';

describe('paragraph border flow extent', () => {
  it('reserves spacing plus the whole visible bottom stroke (WORD_PARAGRAPH_BORDER_FLOW_RESERVATION)', () => {
    const borders = {
      top: null,
      right: null,
      bottom: { style: 'single', width: 2, space: 3 },
      left: null,
      between: null,
    } as ParagraphBorders;

    expect(bottomBorderExtentPt(borders)).toBe(5);
    expect(bottomBorderExtentPt(borders, { suppressBottom: true })).toBe(0);
    // WORD_PARAGRAPH_NONE_BORDER_SPACE: a none edge takes its w:space only.
    expect(bottomBorderExtentPt({
      ...borders,
      bottom: { style: 'none', width: 0, space: 3 },
    } as ParagraphBorders)).toBe(3);
    expect(bottomBorderExtentPt({
      ...borders,
      bottom: { style: 'none', width: 0, space: 0 },
    } as ParagraphBorders)).toBe(0);
    expect(bottomBorderExtentPt(null)).toBe(0);
  });

  it('reserves only a visible, selected top edge', () => {
    const borders = {
      top: { style: 'single', width: 2, space: 3 },
      between: { style: 'single', width: 1, space: 2 },
      bottom: null, left: null, right: null,
    } as ParagraphBorders;
    expect(topBorderExtentPt(borders, 'top')).toBe(5);
    // A between border takes its spacing on both sides of its stroke.
    expect(topBorderExtentPt(borders, 'between')).toBe(5);
    expect(topBorderExtentPt(borders, 'none')).toBe(0);
    expect(topBorderExtentPt({ ...borders, top: { style: 'nil', width: 2, space: 3 } } as ParagraphBorders, 'top')).toBe(0);
    expect(topBorderExtentPt({ ...borders, top: { style: 'none', width: 0, space: 3 } } as ParagraphBorders, 'top')).toBe(3);
    // A none between edge is never selected as a rule.
    expect(topBorderExtentPt({ ...borders, between: { style: 'none', width: 0, space: 3 } } as ParagraphBorders, 'between')).toBe(0);
  });
});

describe('wordParagraphBorderThicknessPt (WORD_PARAGRAPH_BORDER_FLOW_RESERVATION)', () => {
  it.each([
    ['single', 1.5, 1.5], ['dotted', 1.5, 1.5], ['outset', 3, 3],
    ['double', 1.5, 4.5], ['triple', 3, 15],
    ['thinThickSmallGap', 0.5, 2], ['thickThinSmallGap', 6, 7.5], ['thinThickThinSmallGap', 1.5, 4.5],
    ['thinThickMediumGap', 3, 6], ['thinThickThinMediumGap', 6, 18],
    ['thickThinLargeGap', 0.5, 2.75], ['thinThickThinLargeGap', 6, 15],
    ['threeDEmboss', 0.5, 2], ['threeDEngrave', 3, 6], ['threeDEmboss', 6, 9],
    ['wave', 1.5, 3.75], ['wave', 3, 3], ['doubleWave', 0.5, 5.25],
  ] as const)('gives %s at %spt a %spt band', (style, width, thickness) => {
    expect(wordParagraphBorderThicknessPt(style, width)).toBeCloseTo(thickness, 10);
  });

  it('keeps a wave band independent of w:sz except at w:sz 12', () => {
    for (const sz of [2, 4, 6, 8, 10, 12, 14, 16, 18, 20, 24, 36, 48]) {
      expect(wordParagraphBorderThicknessPt('wave', sz / 8)).toBe(sz === 12 ? 3.75 : 3);
      expect(wordParagraphBorderThicknessPt('doubleWave', sz / 8)).toBe(5.25);
    }
  });
});

describe('paragraph border groups (§17.3.1.24)', () => {
  const edge = { style: 'single', width: 0.5, space: 4 };
  const box = { top: edge, left: edge, bottom: edge, right: edge, between: null } as ParagraphBorders;
  // The compatibility-mode-15 policy (DocxCompatProfile.paragraphBorderBoxSplitsOnEdgeChange).
  const edges = (
    previous: ParagraphLayoutSource | null, current: ParagraphLayoutSource, next: ParagraphLayoutSource | null,
  ) => resolveParagraphBorderEdges(previous, current, next, false, true);
  const paragraph = (indentLeft: number, indentRight: number) =>
    ({ borders: box, indentLeft, indentRight }) as unknown as ParagraphLayoutSource;

  it('starts a new box with all four edges where the indents change', () => {
    const p1 = paragraph(18, 18);
    const p2 = paragraph(72, 18);
    const p3 = paragraph(18, 18);
    // P1 keeps its own full-width bottom and P3 its own full-width top; P2
    // draws its own narrower top and bottom.
    expect(edges(null, p1, p2)).toEqual({ top: 'top', bottom: 'bottom' });
    expect(edges(p1, p2, p3)).toEqual({ top: 'top', bottom: 'bottom' });
    expect(edges(p2, p3, null)).toEqual({ top: 'top', bottom: 'bottom' });
  });

  it('splits every border where the edges change, for LibreOffice', () => {
    const rules = { top: edge, bottom: edge, between: null, left: null, right: null } as ParagraphBorders;
    const lines = (indentLeft: number, borders = rules) =>
      ({ borders, indentLeft, indentRight: 0 }) as unknown as ParagraphLayoutSource;
    const split = (previous: ParagraphLayoutSource, current: ParagraphLayoutSource) =>
      resolveParagraphBorderEdges(previous, current, null, false, 'every-border').top;
    expect(split(lines(18), lines(72))).toBe('top');
    expect(split(lines(18), lines(18))).toBe('none');
    // style:join-border="false" sets a rule between.
    const apart = { ...rules, between: edge } as ParagraphBorders;
    expect(split(lines(18, apart), lines(72, apart))).toBe('top');
    expect(split(lines(18, apart), lines(18, apart))).toBe('between');
  });

  it('compares physical edges with a half-twip tolerance', () => {
    const ltr = { borders: box, indentLeft: 18, indentRight: 36 } as unknown as ParagraphLayoutSource;
    const rtl = { borders: box, indentLeft: 36, indentRight: 18, bidi: true } as unknown as ParagraphLayoutSource;
    expect(edges(null, ltr, rtl).bottom).toBe('none');
    const chars = paragraph(9.450000000000001, 0);
    const twips = paragraph(9.45, 0);
    expect(edges(null, chars, twips).bottom).toBe('none');
  });

  it('keeps a separator-only group across different indents', () => {
    const sep = { style: 'single', width: 0.5, space: 1 };
    const only = { top: null, left: null, bottom: null, right: null, between: sep } as unknown as ParagraphBorders;
    const a = { borders: only, indentLeft: 18, indentRight: 0 } as unknown as ParagraphLayoutSource;
    const b = { borders: only, indentLeft: 72, indentRight: 0 } as unknown as ParagraphLayoutSource;
    expect(edges(a, b, null).top).toBe('between');
  });

  it('keeps one group when a side border is missing', () => {
    const noSides = { top: edge, bottom: edge, between: edge, left: null, right: null } as unknown as ParagraphBorders;
    const a = { borders: noSides, indentLeft: 18, indentRight: 0 } as unknown as ParagraphLayoutSource;
    const b = { borders: noSides, indentLeft: 36, indentRight: 0 } as unknown as ParagraphLayoutSource;
    expect(edges(a, b, null).top).toBe('between');
  });

  it('compares the painted box, including a hanging indent', () => {
    const flat = { borders: box, indentLeft: 18, indentRight: 0, indentFirst: 0 } as unknown as ParagraphLayoutSource;
    const hanging = { borders: box, indentLeft: 36, indentRight: 0, indentFirst: -18 } as unknown as ParagraphLayoutSource;
    expect(edges(null, flat, hanging).bottom).toBe('none');
    const deeper = { borders: box, indentLeft: 36, indentRight: 0, indentFirst: 0 } as unknown as ParagraphLayoutSource;
    expect(edges(null, flat, deeper).bottom).toBe('bottom');
  });

  it('keeps the group when a numbering marker can widen a box after grouping', () => {
    // A marker's extent is known only once the lines are laid out, so a
    // numbered paragraph's painted box cannot be compared here.
    const numbering = { numId: 1, level: 0 };
    const flat = { borders: box, indentLeft: 18, indentRight: 0 } as unknown as ParagraphLayoutSource;
    const numbered = { borders: box, indentLeft: 36, indentRight: 0, numbering } as unknown as ParagraphLayoutSource;
    expect(edges(null, flat, numbered)).toEqual({ top: 'top', bottom: 'none' });
    expect(edges(flat, numbered, flat)).toEqual({ top: 'none', bottom: 'none' });
    expect(edges(numbered, flat, null)).toEqual({ top: 'none', bottom: 'bottom' });
  });

  it('keeps the group when only one paragraph takes the character-grid right adjustment', () => {
    // w:adjustRightInd (default on) moves the painted right edge by a
    // section-grid remainder the predicate does not have.
    const on = { borders: box, indentLeft: 18, indentRight: 0 } as unknown as ParagraphLayoutSource;
    const off = { borders: box, indentLeft: 36, indentRight: 0, adjustRightInd: false } as unknown as ParagraphLayoutSource;
    expect(edges(null, on, off).bottom).toBe('none');
    expect(edges(on, off, null).top).toBe('none');
    // The same setting on both sides shifts both right edges alike.
    const explicitOn = { borders: box, indentLeft: 36, indentRight: 0, adjustRightInd: true } as unknown as ParagraphLayoutSource;
    expect(edges(null, on, explicitOn).bottom).toBe('bottom');
    const offToo = { borders: box, indentLeft: 18, indentRight: 0, adjustRightInd: false } as unknown as ParagraphLayoutSource;
    expect(edges(null, offToo, off).bottom).toBe('bottom');
  });

  it('keeps an authored between separator across different indents', () => {
    const between = { style: 'single', width: 0.5, space: 1, color: '00FF00' };
    const withBetween = { ...box, between } as ParagraphBorders;
    const a = { borders: withBetween, indentLeft: 18, indentRight: 0 } as unknown as ParagraphLayoutSource;
    const b = { borders: withBetween, indentLeft: 36, indentRight: 0 } as unknown as ParagraphLayoutSource;
    expect(edges(null, a, b)).toEqual({ top: 'top', bottom: 'none' });
    expect(edges(a, b, null)).toEqual({ top: 'between', bottom: 'bottom' });
    // A between border of style none is no separator.
    const none = { ...box, between: { style: 'none', width: 0.5, space: 1 } } as ParagraphBorders;
    const c = { borders: none, indentLeft: 18, indentRight: 0 } as unknown as ParagraphLayoutSource;
    const d = { borders: none, indentLeft: 36, indentRight: 0 } as unknown as ParagraphLayoutSource;
    expect(edges(null, c, d).bottom).toBe('bottom');
  });

  it('keeps the group outside the measured mode, as for a binary Word document', () => {
    // A .doc model is compatibility mode 11: same indents, a 9pt hanging
    // indent on the second paragraph.
    const flat = { borders: box, indentLeft: 18, indentRight: 18, indentFirst: 0 } as unknown as ParagraphLayoutSource;
    const hanging = { borders: box, indentLeft: 18, indentRight: 18, indentFirst: -9 } as unknown as ParagraphLayoutSource;
    expect(edges(null, flat, hanging).bottom).toBe('bottom');
    expect(resolveParagraphBorderEdges(null, flat, hanging)).toEqual({ top: 'top', bottom: 'none' });
    expect(resolveParagraphBorderEdges(flat, hanging, null)).toEqual({ top: 'none', bottom: 'bottom' });
    expect(resolveParagraphBorderEdges(null, flat, hanging, false, false).bottom).toBe('none');
  });

  it('keeps one box across paragraphs with the same borders and indents', () => {
    const a = paragraph(18, 18);
    const b = paragraph(18, 18);
    expect(edges(null, a, b)).toEqual({ top: 'top', bottom: 'none' });
    expect(edges(a, b, null)).toEqual({ top: 'none', bottom: 'bottom' });
  });

  it('compares left and right none edges as absent, whatever their space (WORD_PARAGRAPH_NONE_BORDER_SPACE)', () => {
    const between = { style: 'single', width: 0.5, space: 1 };
    const withLeft = (space: number) => ({
      borders: {
        top: null, bottom: null, right: null, between,
        left: { style: 'none', width: 0, space },
      },
      indentLeft: 0, indentRight: 0,
    }) as unknown as ParagraphLayoutSource;
    const a = withLeft(4);
    const b = withLeft(10);
    expect(edges(null, a, b)).toEqual({ top: 'top', bottom: 'none', gapAfterPt: 1 });
    expect(edges(a, b, null)).toEqual({ top: 'between', bottom: 'bottom' });
    // A paragraph whose only none-with-space edges are left/right forms no group.
    const sideOnly = {
      borders: { top: null, bottom: null, between: null,
        left: { style: 'none', width: 0, space: 4 }, right: { style: 'none', width: 0, space: 4 } },
    } as unknown as ParagraphLayoutSource;
    expect(resolveParagraphBorderEdges(null, sideOnly, sideOnly)).toEqual({ top: 'top', bottom: 'bottom' });
    expect(resolveParagraphBorderEdges(null, sideOnly, sideOnly, true)).toEqual({ top: 'top', bottom: 'bottom' });
  });

  it('groups top and bottom none edges with the same space, also in frame groups', () => {
    const none = (space: number) => ({ style: 'none', width: 0, space });
    const spaced = (space: number, framePr?: object) => ({
      borders: { top: none(space), bottom: none(space), left: null, right: null, between: null },
      ...(framePr ? { framePr } : {}),
    }) as unknown as ParagraphLayoutSource;
    expect(resolveParagraphBorderEdges(null, spaced(10), spaced(10)).bottom).toBe('none');
    expect(resolveParagraphBorderEdges(null, spaced(10), spaced(20)).bottom).toBe('bottom');
    expect(resolveParagraphBorderEdges(null, spaced(10, {}), spaced(10, {}), true).bottom).toBe('none');
  });
});

describe('the gap inside one painted box (WORD_PARAGRAPH_BOX_GAP)', () => {
  const edge = { style: 'single', width: 1, space: 4, color: 'FF0000' };
  const box = { top: edge, left: edge, bottom: edge, right: edge, between: null };
  type Extra = Record<string, unknown>;
  const pair = (common: Extra, upper: Extra = {}, lower: Extra = {}, frame = false, split = false, additive = false) => {
    const a = { spaceBefore: 0, spaceAfter: 6, ...common, ...upper } as unknown as ParagraphLayoutSource;
    const b = { spaceBefore: 12, spaceAfter: 0, ...common, ...lower } as unknown as ParagraphLayoutSource;
    const fold = additive ? 'additive' : 'maximum';
    return [
      resolveParagraphBorderEdges(null, a, b, frame, split, fold).gapAfterPt ?? 0,
      resolveParagraphBorderEdges(a, b, null, frame, split, fold).gapBeforePt ?? 0,
    ];
  };
  const shaded = { shading: 'FFFF66' };

  it('gives the upper box its space after and the lower one the remainder', () => {
    for (const common of [shaded, { borders: box }, { borders: box, ...shaded }]) {
      expect(pair(common)).toEqual([6, 6]);
      expect(pair(common, { spaceAfter: 12 }, { spaceBefore: 6 })).toEqual([12, 0]);
      expect(pair(common, { spaceAfter: 0 })).toEqual([0, 12]);
      expect(pair(common, {}, {}, false, false, true)).toEqual([6, 12]);
    }
  });

  it('follows the contextualSpacing suppression of each side', () => {
    const styled = { ...shaded, styleId: 'a' };
    const contextual = { contextualSpacing: true };
    expect(pair(styled, contextual, contextual)).toEqual([0, 0]);
    expect(pair(styled, contextual)).toEqual([0, 6]);
    expect(pair(styled, {}, contextual)).toEqual([6, 0]);
  });

  it('joins shading of any colour, on the same painted edges only', () => {
    expect(pair(shaded, {}, { shading: 'FFFFFF', indentFirst: 36 })).toEqual([6, 6]);
    expect(pair(shaded, { indentLeft: 18 }, { indentLeft: 36, indentFirst: -18 })).toEqual([6, 6]);
    expect(pair(shaded, {}, { indentLeft: 1 })).toEqual([0, 0]);
    expect(pair(shaded, {}, { shading: null })).toEqual([0, 0]);
    expect(pair(shaded, {}, { borders: box })).toEqual([0, 0]);
    expect(pair(shaded, { borders: box }, { borders: { ...box, top: null } })).toEqual([0, 0]);
  });

  it('puts the between rule below the space after', () => {
    const rule = { borders: { ...box, between: edge } };
    expect(pair(rule)).toEqual([10, 6]);
    expect(pair(rule, { spaceAfter: 0 }, { spaceBefore: 0 })).toEqual([4, 0]);
  });

  it('closes both boxes at pageBreakBefore', () => {
    expect(pair(shaded, {}, { pageBreakBefore: true })).toEqual([0, 0]);
    expect(pair({ borders: box }, {}, { pageBreakBefore: true })).toEqual([0, 0]);
  });

  it('leaves the gap of a group whose painted edges move', () => {
    for (const split of [false, true]) {
      expect(pair({ borders: box }, {}, { indentLeft: 36 }, false, split)).toEqual([0, 0]);
    }
  });

  it('joins the members of one frame, not a frame and the body', () => {
    const framed = { ...shaded, framePr: {} };
    expect(pair(framed, {}, {}, true)).toEqual([6, 6]);
    expect(pair(shaded, { framePr: {} })).toEqual([0, 0]);
  });
});
