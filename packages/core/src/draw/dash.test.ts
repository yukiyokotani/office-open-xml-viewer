import { describe, expect, it } from 'vitest';
import {
  dashArray,
  docxBorderDashArray,
  drawingmlLineDashArray,
  xlsxBorderDashArray,
  pptxUnderlineDashArray,
  pptxPresetDashArray,
  shapeStrokeDashArray,
} from './dash.js';

describe('dashArray (generic on/off × unit helper)', () => {
  it('scales a relative pattern by unit', () => {
    expect(dashArray([1, 2], 2)).toEqual([2, 4]);
    expect(dashArray([3, 2], 4)).toEqual([12, 8]);
  });
  it('is the identity at unit = 1', () => {
    expect(dashArray([4, 3], 1)).toEqual([4, 3]);
  });
  it('returns [] for an empty (solid) pattern', () => {
    expect(dashArray([], 5)).toEqual([]);
  });
});

// Byte-for-byte equivalence with the former inline docx implementation
// (§17.18.2 ST_Border, lw-relative).
describe('docxBorderDashArray (§17.18.2 ST_Border)', () => {
  const lw = 2;
  it('maps the dash/dot family to lw-scaled patterns', () => {
    expect(docxBorderDashArray('dotted', lw)).toEqual([2, 4]);
    expect(docxBorderDashArray('dashed', lw)).toEqual([6, 4]);
    expect(docxBorderDashArray('dashSmallGap', lw)).toEqual([6, 2]);
    expect(docxBorderDashArray('dotDash', lw)).toEqual([2, 4, 6, 4]);
    expect(docxBorderDashArray('dotDotDash', lw)).toEqual([2, 4, 2, 4, 6, 4]);
    // dashDotStroked (thin/thick alternation) is approximated as dotDash.
    expect(docxBorderDashArray('dashDotStroked', lw)).toEqual([2, 4, 6, 4]);
  });
  it('scales with the border width', () => {
    expect(docxBorderDashArray('dashed', 1)).toEqual([3, 2]);
    expect(docxBorderDashArray('dashed', 4)).toEqual([12, 8]);
  });
  it('returns [] for solid / non-dash styles', () => {
    for (const s of ['single', 'thick', 'triple', 'double', 'wave', 'none', 'nil', 'inset']) {
      expect(docxBorderDashArray(s, lw)).toEqual([]);
    }
  });
});

// Byte-for-byte equivalence with the former inline xlsx implementation
// (§18.18.3 ST_BorderStyle, static px — the medium* variants share the cadence
// of their thin counterparts).
describe('xlsxBorderDashArray (§18.18.3 ST_BorderStyle, static px)', () => {
  it('maps the dash families to static-pixel patterns', () => {
    expect(xlsxBorderDashArray('hair')).toEqual([1, 1]);
    expect(xlsxBorderDashArray('dashed')).toEqual([4, 3]);
    expect(xlsxBorderDashArray('mediumDashed')).toEqual([4, 3]);
    expect(xlsxBorderDashArray('dotted')).toEqual([2, 2]);
    expect(xlsxBorderDashArray('dashDot')).toEqual([4, 2, 1, 2]);
    expect(xlsxBorderDashArray('mediumDashDot')).toEqual([4, 2, 1, 2]);
    expect(xlsxBorderDashArray('dashDotDot')).toEqual([4, 2, 1, 2, 1, 2]);
    expect(xlsxBorderDashArray('mediumDashDotDot')).toEqual([4, 2, 1, 2, 1, 2]);
    expect(xlsxBorderDashArray('slantDashDot')).toEqual([5, 3, 1, 3]);
  });
  it('returns [] for solid styles', () => {
    for (const s of ['thin', 'medium', 'thick', 'double', '']) {
      expect(xlsxBorderDashArray(s)).toEqual([]);
    }
  });
});

// Byte-for-byte equivalence with the former inline pptx underline implementation
// (§20.1.10.82 ST_TextUnderlineType, lineW-relative — the *Heavy variants share
// the base cadence). The old call site did `dashFor(s).map(v => v*lineW)`.
describe('pptxUnderlineDashArray (§20.1.10.82 ST_TextUnderlineType)', () => {
  const lineW = 2;
  it('maps the underline dash names to lineW-scaled patterns', () => {
    expect(pptxUnderlineDashArray('dotted', lineW)).toEqual([3, 6]);
    expect(pptxUnderlineDashArray('dottedHeavy', lineW)).toEqual([3, 6]);
    expect(pptxUnderlineDashArray('dash', lineW)).toEqual([12, 6]);
    expect(pptxUnderlineDashArray('dashHeavy', lineW)).toEqual([12, 6]);
    expect(pptxUnderlineDashArray('dashLong', lineW)).toEqual([20, 8]);
    expect(pptxUnderlineDashArray('dashLongHeavy', lineW)).toEqual([20, 8]);
    expect(pptxUnderlineDashArray('dotDash', lineW)).toEqual([12, 6, 3, 6]);
    expect(pptxUnderlineDashArray('dotDashHeavy', lineW)).toEqual([12, 6, 3, 6]);
    expect(pptxUnderlineDashArray('dotDotDash', lineW)).toEqual([12, 6, 3, 6, 3, 6]);
    expect(pptxUnderlineDashArray('dotDotDashHeavy', lineW)).toEqual([12, 6, 3, 6, 3, 6]);
  });
  it('returns [] for solid underline types (sng / unknown)', () => {
    expect(pptxUnderlineDashArray('sng', lineW)).toEqual([]);
    expect(pptxUnderlineDashArray('solid', lineW)).toEqual([]);
  });
});

// §20.1.10.49 gives every member a bit pattern (1 on, 0 off), one bit per line
// width. All 10 non-solid members map to a non-empty pattern; solid / unknown
// map to [].
describe('pptxPresetDashArray (§20.1.10.49 ST_PresetLineDashVal, shape borders)', () => {
  const lw = 2;
  const BITS: Record<string, string> = {
    dash: '1111000',
    dot: '1000',
    dashDot: '11110001000',
    lgDash: '11111111000',
    lgDashDot: '111111110001000',
    lgDashDotDot: '1111111100010001000',
    sysDash: '1110',
    sysDot: '10',
    sysDashDot: '111010',
    sysDashDotDot: '11101010',
  };

  it.each(Object.entries(BITS))('maps %s to the runs of its bit pattern', (style, bits) => {
    const runs = [...bits.matchAll(/1+|0+/g)].map(([run]) => run.length * lw);
    expect(pptxPresetDashArray(style, lw)).toEqual(runs);
  });

  // The operators PowerPoint and Excel write for lines of 2, 1 and 2.5 pt.
  it('counts round and square caps to the length of a dash', () => {
    expect(pptxPresetDashArray('sysDot', 2, 'rnd')).toEqual([0, 4]);
    expect(pptxPresetDashArray('sysDash', 1, 'round')).toEqual([2, 2]);
    expect(pptxPresetDashArray('dash', 2.5, 'sq')).toEqual([7.5, 10]);
    expect(pptxPresetDashArray('dash', 2, 'flat')).toEqual([8, 6]);
    expect(pptxPresetDashArray('dash', 2, 'butt')).toEqual([8, 6]);
  });

  it('covers all 10 non-solid ST_PresetLineDashVal members', () => {
    // Regression guard for the table's completeness (sysDashDotDot was missing,
    // which rendered that border as solid). solid is filtered upstream ⇒ [].
    expect(Object.keys(BITS)).toHaveLength(10);
    for (const style of Object.keys(BITS)) {
      expect(pptxPresetDashArray(style, lw).length).toBeGreaterThan(0);
    }
  });

  it('returns [] for solid / unknown styles', () => {
    expect(pptxPresetDashArray('solid', lw)).toEqual([]);
    expect(pptxPresetDashArray('notARealStyle', lw)).toEqual([]);
  });

  it('scales with the line width', () => {
    expect(pptxPresetDashArray('sysDash', 3)).toEqual([9, 3]);
    expect(pptxPresetDashArray('dash', 1)).toEqual([4, 3]);
  });
});

describe('drawingmlLineDashArray (§20.1.8.21-22 custom dash)', () => {
  it('scales every authored dash and space by the rendered line width', () => {
    expect(drawingmlLineDashArray([
      { dash: 1.25, space: 0.75 },
      { dash: 3, space: 1 },
    ], 'dot', 4)).toEqual([5, 3, 12, 4]);
  });

  it('keeps an authored empty custom list authoritative over a preset', () => {
    expect(drawingmlLineDashArray([], 'dash', 2)).toEqual([]);
  });

  it('uses the preset only when custom dash is absent', () => {
    expect(drawingmlLineDashArray(undefined, 'dash', 2)).toEqual([8, 6]);
  });

  it('retains a zero-length round-cap dot and rejects only a zero-advance pair', () => {
    expect(drawingmlLineDashArray([{ dash: 0, space: 2 }], 'dash', 3))
      .toEqual([0, 6]);
    expect(drawingmlLineDashArray([{ dash: 0, space: 0 }], 'dash', 3))
      .toEqual([]);
  });

  it('bounds public custom-dash work and ignores invalid positive-percentage atoms', () => {
    const authored = Array.from({ length: 600 }, () => ({ dash: 1, space: 2 }));
    expect(drawingmlLineDashArray(authored, 'dash', 1)).toHaveLength(1024);
    expect(drawingmlLineDashArray([
      { dash: Number.NaN, space: 1 },
      { dash: 1, space: -1 },
      { dash: 2, space: 3 },
    ], 'dash', 2)).toEqual([4, 6]);
  });
});

describe('shapeStrokeDashArray — normalized presets and VML numeric sequences', () => {
  it('keeps the PPTX preset contract unchanged', () => {
    expect(shapeStrokeDashArray('sysDashDot', 2)).toEqual([6, 2, 2, 2]);
  });

  it('discards the final value from an odd VML numeric sequence (Part 4 §19.1.2.21)', () => {
    expect(shapeStrokeDashArray('1 2 3', 2)).toEqual([2, 4]);
  });

  it('rejects invalid numeric sequences and preserves a zero-length dot', () => {
    expect(shapeStrokeDashArray('1 nope', 2)).toEqual([]);
    expect(shapeStrokeDashArray('0 2', 2)).toEqual([0, 4]);
  });
});
