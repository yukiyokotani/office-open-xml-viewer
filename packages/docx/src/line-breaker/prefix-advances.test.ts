import { describe, expect, it } from 'vitest';
import type { DocGridCtx, LayoutTextSeg } from './model.js';
import {
  performStrAdvance, performStrNaturalAdvance, type PassOperationState, type PrefixAdvances,
} from './pass-operations.js';
import { onDemandLineEnd } from './punctuation-on-demand.js';

const textSegment = (text: string, fields: Partial<LayoutTextSeg> = {}): LayoutTextSeg => (
  { text, fontSize: 10, ...fields } as LayoutTextSeg);

/** Ten pixels a character; `measured` holds every text the state measures. */
function fitting(characterGrid?: DocGridCtx) {
  const measured: string[] = [];
  const probed: string[] = [];
  const prefixes: PrefixAdvances = { segment: undefined, compressions: undefined, widths: new Map() };
  const state = {
    scale: 1, characterGrid, snapPitchPx: characterGrid ? 12 : null,
    effectiveFontPx: () => 10, verticalInkExtra: () => 0,
    measurement: { condensedAdvanceUnits: () => undefined, measureRunText: (_: LayoutTextSeg, text: string) => {
      measured.push(text);
      return { width: text.length * 10 };
    } },
    standaloneSnapAdvance: (segment: LayoutTextSeg, width: number) => {
      probed.push(segment.text);
      return Math.ceil(width / 12) * 12;
    },
    strNaturalAdvance: (segment: LayoutTextSeg, text: string, retain?: boolean) =>
      performStrNaturalAdvance(state, prefixes, segment, text, retain),
  } as unknown as PassOperationState;
  return { state, measured, probed, prefixes };
}

describe('prefix advances of the segment being fitted', () => {
  it('measures a prefix once while the segment stays the same', () => {
    const { state, measured } = fitting();
    const segment = textSegment('甲乙丙');
    expect([1, 2, 1, 2].map((end) => state.strNaturalAdvance(segment, segment.text.slice(0, end)))).toEqual([10, 20, 10, 20]);
    expect(measured).toEqual(['甲', '甲乙']);
    // Another segment, of the same text too, is measured for itself.
    state.strNaturalAdvance(textSegment('甲乙丙'), '甲');
    expect(measured).toEqual(['甲', '甲乙', '甲']);
  });

  it('measures again after the compression of the segment changed', () => {
    const { state } = fitting();
    const segment = textSegment('甲、乙');
    expect(state.strNaturalAdvance(segment, '甲、')).toBe(20);
    segment.punctuationCompressions = [{ end: 2, adjustmentPt: -5 }];
    expect(state.strNaturalAdvance(segment, '甲、')).toBe(15);
    segment.punctuationCompressions = undefined;
    expect(state.strNaturalAdvance(segment, '甲、')).toBe(20);
  });

  it('adds the automatic gap as it is at the time of the question', () => {
    const { state, measured } = fitting();
    const segment = textSegment('甲乙', { autoSpaceBeforePt: 2.5 });
    expect(state.strNaturalAdvance(segment, '甲')).toBe(12.5);
    segment.autoSpaceLeadingPx = 0;
    expect(state.strNaturalAdvance(segment, '甲')).toBe(10);
    expect(measured).toEqual(['甲']);
  });

  it('takes a tail for itself, never for a prefix of the same text', () => {
    const { state } = fitting();
    const segment = textSegment('、甲、', { punctuationCompressions: [{ end: 3, adjustmentPt: -5 }] });
    expect(state.strNaturalAdvance(segment, '、')).toBe(10);
    expect(state.strNaturalAdvance(segment, '、', true)).toBe(5);
    expect(state.strNaturalAdvance(segment, '、')).toBe(10);
  });

  it('remembers a bounded number of prefixes', () => {
    const { state, prefixes } = fitting();
    const segment = textSegment('甲'.repeat(1000));
    for (let end = 1; end <= 1000; end += 1) {
      expect(state.strNaturalAdvance(segment, segment.text.slice(0, end))).toBe(end * 10);
    }
    expect(prefixes.widths.size).toBeLessThanOrEqual(256);
  });
});

describe('the allocation of a prefix', () => {
  it('asks the character grid only for text on it', () => {
    const plain = fitting();
    expect(performStrAdvance(plain.state, textSegment('甲乙'), '甲')).toBe(10);
    expect(plain.probed).toEqual([]);
    const grid = fitting({ type: 'snapToChars', linePitchPt: null, characterPitchPt: 12 });
    expect(performStrAdvance(grid.state, textSegment('甲乙'), '甲')).toBe(12);
    expect(grid.probed).toEqual(['甲']);
  });
});

describe('the end of a closed line', () => {
  const end = (...line: LayoutTextSeg[]) => {
    const asked: string[] = [];
    const result = onDemandLineEnd(line as never, (_, text) => { asked.push(text); return text.length * 10; });
    return { asked, spacePx: result.spacePx, mark: result.mark };
  };

  it('measures nothing on a line that ends with a letter', () => {
    expect(end(textSegment('甲乙'))).toMatchObject({ asked: [], spacePx: 0, mark: undefined });
  });

  it('measures the hanging space, and the mark only when its width is asked for', () => {
    const { asked, spacePx, mark } = end(textSegment('甲、 '), textSegment(' '));
    expect(spacePx).toBe(20);
    expect(asked).toEqual([' ', '甲、 ', '甲、']);
    expect(mark).toMatchObject({ end: 1, compressible: false });
    expect(mark!.advancePx()).toBe(30);
  });
});
