import { describe, expect, it } from 'vitest';
import {
  generalCharBudget, hashFillCount, numberCellMetric, numberCellPadding, numberTextFits,
} from './number-cell-width.js';

// The oracles are Excel for Windows on control workbooks (issue #2592),
// restated with a synthetic font: digits of half an em.

describe('numberCellPadding', () => {
  it('is the 5 px of ECMA-376 §18.3.1.13 at the digit widths of the usual normal fonts', () => {
    for (const digitWidth of [5, 6, 7, 8]) expect(numberCellPadding(digitWidth)).toBe(5);
  });

  it('follows the digit width as the padding of Excel columns was measured to', () => {
    // Column widths at 200 % display scaling: 9 px at digit width 15, 11 at 17.
    expect(numberCellPadding(15)).toBe(9);
    expect(numberCellPadding(17)).toBe(11);
    // General ladders in a cell font of digit width 11 and 22: 7 and 13-14.
    expect(numberCellPadding(11)).toBe(7);
    expect(numberCellPadding(22)).toBe(13);
  });

  it('never exceeds half a digit width plus three pixels', () => {
    // The padding a column was sized with is this same expression, so a cell
    // in the normal font keeps the characters its column was sized for.
    for (let digitWidth = 1; digitWidth <= 64; digitWidth++) {
      expect(numberCellPadding(digitWidth)).toBeLessThanOrEqual(digitWidth / 2 + 3);
    }
  });
});

describe('numberCellMetric', () => {
  it('rounds the exact digit advance as the column grid does and scales the painted one to it', () => {
    // 11 pt: 14.667 px exact, painted at 15 px.
    const metric = numberCellMetric(7.33, 7.5);
    expect(metric.digitWidth).toBe(7);
    expect(metric.padding).toBe(5);
    expect(7.5 * metric.advanceScale).toBeCloseTo(7, 10);
  });

  it('scales with the zoom of the render', () => {
    const metric = numberCellMetric(7.33, 14.5, 2);
    expect(metric.digitWidth).toBe(14);
    expect(metric.padding).toBe(10);
    expect(14.5 * metric.advanceScale).toBeCloseTo(14, 10);
  });

  it('takes an unmeasurable font as it paints', () => {
    expect(numberCellMetric(0, 0)).toEqual({ digitWidth: 0, advanceScale: 1, padding: 5 });
    expect(generalCharBudget(0, numberCellMetric(0, 0), 10)).toBe(Infinity);
  });
});

describe('the width test', () => {
  const metric = numberCellMetric(7.33, 7.5);

  it('shows five digits in a column sized to five digits, and not one pixel below', () => {
    // 5 x 7 + 5 = 40 px: the painted advance is 37.5 px, Excel's is 35.
    expect(numberTextFits(5 * 7.5, metric, 40 - metric.padding)).toBe(true);
    expect(numberTextFits(5 * 7.5, metric, 39 - metric.padding)).toBe(false);
  });

  it('budgets a General number by characters, a decimal point as much as a digit', () => {
    // `12345.7` first shows at seven characters, though its advance (six
    // digits and a narrow point) fits half a character below.
    expect(generalCharBudget(0, metric, 54 - 5)).toBe(7);
    expect(generalCharBudget(0, metric, 53 - 5)).toBe(6);
    expect(numberTextFits(6 * 7.5 + 3.75, metric, 53 - 5)).toBe(true);
  });

  it('takes the sign and the literals out of the budget by their advance', () => {
    // `-12345.7` needs seven characters and the hyphen (0.3 em at 15 px).
    const hyphen = 4.5;
    const needed = 7 * 7 + hyphen * metric.advanceScale;
    expect(generalCharBudget(hyphen, metric, Math.ceil(needed))).toBe(7);
    expect(generalCharBudget(hyphen, metric, Math.floor(needed))).toBe(6);
  });

  it('never budgets fewer than five characters', () => {
    expect(generalCharBudget(0, metric, 20)).toBe(5);
    expect(generalCharBudget(100, metric, 20)).toBe(5);
  });

  it('counts the marks of a "#" fill, none when not one fits', () => {
    expect(hashFillCount(7.5, metric, 34)).toBe(4);
    expect(hashFillCount(7.5, metric, 7)).toBe(1);
    expect(hashFillCount(7.5, metric, 6.9)).toBe(0);
    expect(hashFillCount(7.5, metric, -3)).toBe(0);
    expect(hashFillCount(0, metric, 34)).toBe(0);
  });
});
