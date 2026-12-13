import { describe, expect, it } from 'vitest';
import { COLUMN_PADDING_PX, uiColWidthToPx } from './grid-metrics.js';
import {
  excelAdvance, generalCharBudget, hashFillCount, numberCellMetric, numberTextFits,
} from './number-cell-width.js';

// The oracles are Excel for Windows on control workbooks (issue #2592),
// restated with a synthetic font: digits of half an em.

/** An 11 pt cell font (14.667 px exact, painted at 15 px) under a normal
 *  font of digit width 7. */
const metric = numberCellMetric({
  exactDigitAdvance: 7.33, paintedDigitAdvance: 7.5, exactOverPaintedSize: 14.667 / 15, normalDigitWidth: 7,
});
const digits = (count: number) => ({ digits: count * 7.5, rest: 0 });

describe('numberCellMetric', () => {
  it('rounds the exact digit advance as the column grid does and scales the painted one to it', () => {
    expect(metric.digitWidth).toBe(7);
    expect(7.5 * metric.digitScale).toBeCloseTo(7, 10);
  });

  it('gives a cell in the normal font the padding its column was encoded with', () => {
    expect(metric.padding).toBe(COLUMN_PADDING_PX);
    // Whatever the digit width: a column encoded for n characters shows n
    // digits of the normal font.
    for (let width = 1; width <= 40; width++) {
      const normal = numberCellMetric({
        exactDigitAdvance: width, paintedDigitAdvance: width * 1.03, exactOverPaintedSize: 1 / 1.03, normalDigitWidth: width,
      });
      expect(normal.padding).toBe(COLUMN_PADDING_PX);
      for (const chars of [1, 5, 11]) {
        const available = uiColWidthToPx(chars, width) - normal.padding;
        expect(numberTextFits({ digits: chars * width * 1.03, rest: 0 }, normal, available), `${chars} x ${width}`).toBe(true);
        expect(generalCharBudget({ digits: 0, rest: 0 }, normal, available)).toBe(Math.max(chars, 5));
      }
    }
  });

  it('scales the padding of another cell font by the ratio of the digit widths', () => {
    // Under a normal font of digit width 15 and 9 px: 6.6, 13.2 and 10.2 px
    // for digit widths 11, 22 and 17 (Excel fits best with 7, 14 and 11-12).
    const padding = (width: number) => numberCellMetric({
      exactDigitAdvance: width, paintedDigitAdvance: width, exactOverPaintedSize: 1, normalDigitWidth: 15,
    }).padding * 9 / COLUMN_PADDING_PX;
    expect(padding(11)).toBeCloseTo(6.6, 10);
    expect(padding(22)).toBeCloseTo(13.2, 10);
    expect(padding(17)).toBeCloseTo(10.2, 10);
  });

  it('scales with the zoom of the render', () => {
    const zoomed = numberCellMetric({
      exactDigitAdvance: 7.33, paintedDigitAdvance: 14.5, exactOverPaintedSize: 29.333 / 29, normalDigitWidth: 7, cs: 2,
    });
    expect(zoomed.digitWidth).toBe(14);
    expect(zoomed.padding).toBe(10);
    expect(14.5 * zoomed.digitScale).toBeCloseTo(14, 10);
  });

  it('takes an unmeasurable font as it paints', () => {
    const unmeasured = numberCellMetric({ exactDigitAdvance: 0, paintedDigitAdvance: 0, exactOverPaintedSize: 1, normalDigitWidth: 7 });
    expect(unmeasured).toEqual({ digitWidth: 0, digitScale: 1, textScale: 1, padding: 5, pixel: 1 });
    expect(generalCharBudget({ digits: 0, rest: 0 }, unmeasured, 10)).toBe(Infinity);
  });
});

describe('the width test', () => {
  it('shows five digits in a column sized to five digits, and not one pixel below', () => {
    // 5 x 7 + 5 = 40 px: the painted advance is 37.5 px, Excel's is 35.
    expect(numberTextFits(digits(5), metric, 40 - metric.padding)).toBe(true);
    expect(numberTextFits(digits(5), metric, 39 - metric.padding)).toBe(false);
  });

  it('takes a sign or a literal at its exact size, rounded to a pixel', () => {
    // A hyphen of 0.3 em: 4.5 px painted, 4.4 px exact, 4 px in the test.
    expect(excelAdvance({ digits: 0, rest: 4.5 }, metric)).toBe(4);
    expect(excelAdvance({ digits: 5 * 7.5, rest: 4.5 }, metric)).toBeCloseTo(39, 10);
  });

  it('counts a line feed as one digit width', () => {
    expect(excelAdvance({ ...digits(5), lineFeeds: 1 }, metric)).toBeCloseTo(42, 10);
  });

  it('budgets a General number by characters, a decimal point as much as a digit', () => {
    // `12345.7` first shows at seven characters, though its advance (six
    // digits and a narrow point) fits half a character below.
    const none = { digits: 0, rest: 0 };
    expect(generalCharBudget(none, metric, 54 - 5)).toBe(7);
    expect(generalCharBudget(none, metric, 53 - 5)).toBe(6);
    expect(numberTextFits({ digits: 6 * 7.5, rest: 3.75 }, metric, 53 - 5)).toBe(true);
  });

  it('takes the sign and the literals out of the budget by their advance', () => {
    const hyphen = { digits: 0, rest: 4.5 };
    expect(generalCharBudget(hyphen, metric, 7 * 7 + 4)).toBe(7);
    expect(generalCharBudget(hyphen, metric, 7 * 7 + 3)).toBe(6);
  });

  it('never budgets fewer than five characters', () => {
    expect(generalCharBudget({ digits: 0, rest: 0 }, metric, 20)).toBe(5);
    expect(generalCharBudget({ digits: 0, rest: 100 }, metric, 20)).toBe(5);
  });

  it('counts the marks of a "#" fill, none when not one fits', () => {
    // A mark of half an em: 7.5 px painted, 7.33 px at the exact size.
    expect(hashFillCount(7.5, metric, 34)).toBe(4);
    expect(hashFillCount(7.5, metric, 7.4)).toBe(1);
    expect(hashFillCount(7.5, metric, 7.2)).toBe(0);
    expect(hashFillCount(7.5, metric, -3)).toBe(0);
    expect(hashFillCount(0, metric, 34)).toBe(0);
  });
});
