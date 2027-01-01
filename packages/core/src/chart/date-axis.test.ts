import { describe, expect, it } from 'vitest';
import { excelSerialToUtcDate } from '../excel-date.js';
import { MAX_AXIS_TICKS } from './axis-scale.js';
import { planDateCategoryAxis } from './date-axis.js';

describe('classic chart date-axis planning', () => {
  it('keeps calendar coordinates without inventing an omitted automatic interval', () => {
    const plan = planDateCategoryAxis({
      categories: ['1', '100', '101'],
      baseTimeUnit: 'days',
      crossBetween: false,
    });
    expect(plan).not.toBeNull();
    expect(plan!.positions[1]! - plan!.positions[0]!).toBeCloseTo(0.99);
    expect(plan!.positions[2]! - plan!.positions[1]!).toBeCloseTo(0.01);
    expect(plan!.majorTicks).toEqual([]);
    expect(plan!.minorTicks).toEqual([]);
  });

  const day = (count: number, start = 46389) =>
    Array.from({ length: count }, (_, index) => String(start + index));
  const automatic = (categories: string[], minLabelFraction: number, extra = {}) =>
    planDateCategoryAxis({ categories, minLabelFraction, ...extra })!.majorTicks
      .map(tick => excelSerialToUtcDate(tick.serial).toISOString().slice(0, 10));

  // Control chart-2332-dates: the steps PowerPoint takes as the labels get
  // less room, counted from the first date (2027-01-02 is serial 46389).
  it.each([
    [10, 0.08, ['2027-01-02', '2027-01-03']],
    [20, 0.08, ['2027-01-02', '2027-01-04']],
    [45, 0.08, ['2027-01-02', '2027-01-09']],
    [365, 0.07, ['2027-01-02', '2027-02-02']],
    [730, 0.3, ['2027-01-02', '2028-01-02']],
  ])('steps %i daily categories automatically at label share %d', (count, share, first) => {
    expect(automatic(day(count), share, { baseTimeUnit: 'days' }).slice(0, 2)).toEqual(first);
  });

  it('labels the first day when its data carries a time', () => {
    const at8 = (count: number) => day(count).map(serial => String(Number(serial) + 1 / 3));
    expect(automatic(at8(10), 0.15, { baseTimeUnit: 'days' }))
      .toEqual(['2027-01-02', '2027-01-04', '2027-01-06', '2027-01-08', '2027-01-10']);
    expect(automatic(at8(28), 0.3, { baseTimeUnit: 'days' })[0]).toBe('2027-01-02');
  });

  it('derives the base unit and steps months and years by whole counts', () => {
    const starts = (count: number, step: number) => Array.from({ length: count }, (_, index) =>
      String(Date.UTC(2024, index * step, 1) / 86_400_000 + 25_569));
    expect(automatic(starts(12, 1), 0.08)).toHaveLength(12);
    expect(automatic(starts(60, 1), 0.066).slice(0, 2)).toEqual(['2024-01-01', '2024-05-01']);
    expect(automatic(starts(12, 3), 0.066).slice(0, 2)).toEqual(['2024-01-01', '2024-04-01']);
    expect(automatic(starts(6, 12), 0.1).slice(0, 2)).toEqual(['2024-01-01', '2025-01-01']);
  });

  // Word, PowerPoint and Excel exports of date-base-r1. From 2024-01-01, dates
  // 28 days apart share one month, and dates 365 days apart one year.
  it.each([
    [27, 8, 190], [28, 9, 8], [30, 9, 8], [364, 3, 24], [365, 3, 2],
  ])('measures dates %s days apart in the largest unit they span', (step, count, units) => {
    const categories = Array.from({ length: count }, (_, index) => String(45292 + index * step));
    expect(1 / planDateCategoryAxis({ categories })!.categoryBandFractions[0]).toBeCloseTo(units);
  });

  it('gives one label per base unit when the major unit is finer', () => {
    const categories = ['44927', '44958', '44986'];
    const fine = { baseTimeUnit: 'months', majorTimeUnit: 'days' };
    for (const majorUnit of [null, 1, 7]) {
      expect(automatic(categories, 0.1, { ...fine, majorUnit }))
        .toEqual(['2023-01-01', '2023-02-01', '2023-03-01']);
    }
  });

  it('keeps month ends inside their month and centres labels in the base unit', () => {
    const plan = planDateCategoryAxis({
      categories: day(120, 46418), baseTimeUnit: 'days', minLabelFraction: 0.2,
    })!;
    expect(plan.majorTicks.map(tick => excelSerialToUtcDate(tick.serial).getUTCDate()))
      .toEqual([31, 28, 31, 30]);
    expect(plan.majorTicks[0]!.fraction).toBe(0);
    expect(plan.majorTicks[0]!.labelFraction).toBeCloseTo(0.5 / 120);
  });

  it('uses base-month buckets and calendar-aligned major/minor ticks', () => {
    const plan = planDateCategoryAxis({
      categories: ['45658', '45688', '45719', '45748', '45778', '45808', '45838'],
      baseTimeUnit: 'months',
      majorTimeUnit: 'months',
      majorUnit: 2,
      minorTimeUnit: 'months',
      minorUnit: 1,
      crossBetween: true,
    });

    expect(plan).not.toBeNull();
    const months = plan!.majorTicks.map(tick => excelSerialToUtcDate(tick.serial).getUTCMonth());
    expect(months).toEqual([0, 2, 4]);
    expect(plan!.positions[0]).toBeGreaterThan(0);
    expect(plan!.positions.at(-1)).toBeLessThan(1);
    expect(plan!.positions[0]).toBe(plan!.positions[1]);
    expect(plan!.categoryBandFractions.every(width => width === plan!.categoryBandFractions[0]))
      .toBe(true);
    const minorMonths = plan!.minorTicks.map(tick =>
      excelSerialToUtcDate(tick.serial).getUTCMonth());
    expect(minorMonths).toEqual([1, 3, 5]);
  });

  it('keeps integral calendar units and fails closed for fractional month/year steps above one', () => {
    const integral = planDateCategoryAxis({
      categories: ['45292', '45536'],
      baseTimeUnit: 'days',
      majorTimeUnit: 'months',
      majorUnit: 4,
      explicitMin: 45292,
      explicitMax: 45536,
      crossBetween: false,
    });
    expect(integral?.majorTicks.map(tick =>
      excelSerialToUtcDate(tick.serial).getUTCMonth()))
      .toEqual([0, 4, 8]);
    for (const value of [1.01, 1.5, 1.99, 2.01, 2.5, 2.99, 3.01, 3.5, 3.99, 4.1]) {
      const fractional = planDateCategoryAxis({
        categories: ['45292', '46753'],
        baseTimeUnit: 'days',
        majorTimeUnit: 'months',
        majorUnit: value,
        minorTimeUnit: 'years',
        minorUnit: value,
        crossBetween: false,
      });
      expect(fractional?.majorTicks, `majorUnit=${value}`).toEqual([]);
      expect(fractional?.minorTicks, `minorUnit=${value}`).toEqual([]);
    }
  });

  it('atomically suppresses an authored date tick layer above the shared ceiling', () => {
    const plan = planDateCategoryAxis({
      categories: ['1', String(MAX_AXIS_TICKS + 2)],
      baseTimeUnit: 'days',
      majorTimeUnit: 'days',
      majorUnit: 1,
      explicitMin: 1,
      explicitMax: MAX_AXIS_TICKS + 2,
      crossBetween: false,
    });

    expect(plan?.majorTicks).toEqual([]);
  });

  it('honors authored bounds and reversed orientation', () => {
    const forward = planDateCategoryAxis({
      categories: ['1', '11'],
      baseTimeUnit: 'days',
      majorTimeUnit: 'days',
      majorUnit: 5,
      explicitMin: 1,
      explicitMax: 11,
      crossBetween: false,
    });
    const reversed = planDateCategoryAxis({
      categories: ['1', '11'],
      baseTimeUnit: 'days',
      majorTimeUnit: 'days',
      majorUnit: 5,
      explicitMin: 1,
      explicitMax: 11,
      crossBetween: false,
      reversed: true,
    });

    expect(forward?.positions).toEqual([0, 1]);
    expect(reversed?.positions).toEqual([1, 0]);
    expect(forward?.minorTicks).toEqual([]);
  });

  it('treats an authored cross-between minimum as a bucket boundary', () => {
    const plan = planDateCategoryAxis({
      categories: ['45658', '45689', '45717'],
      baseTimeUnit: 'months',
      majorTimeUnit: 'months',
      majorUnit: 1,
      explicitMin: 45658,
      crossBetween: true,
    });

    expect(plan).not.toBeNull();
    expect(plan!.majorTicks[0]?.fraction).toBe(0);
    expect(plan!.positions[0]).toBeGreaterThan(0);
    expect(plan!.positions[0] - plan!.categoryBandFractions[0]! / 2).toBeCloseTo(0);
    expect(plan!.positions.at(-1)).toBeLessThan(1);
  });

  it('clamps a tiny day step and honors a fractional minimum', () => {
    const plan = planDateCategoryAxis({
      categories: ['45658', '45659'],
      baseTimeUnit: 'days',
      majorTimeUnit: 'days',
      majorUnit: 1e-20,
      minorTimeUnit: 'days',
      minorUnit: 1e-20,
      explicitMin: 45658.5,
      crossBetween: false,
    });

    expect(plan).not.toBeNull();
    expect(plan!.majorTicks).toEqual([{ serial: 45659, fraction: 1, labelFraction: 1 }]);
    expect(plan!.minorTicks).toEqual([]);
  });

  it.each([
    { unit: 'months', serials: [45658, 45689, 45717] },
    { unit: 'years', serials: [45292, 45658, 46023] },
  ])('clamps half-unit major and minor intervals in $unit', ({ unit, serials }) => {
    const options = { categories: serials.map(String), baseTimeUnit: unit };
    const major = planDateCategoryAxis({ ...options, majorUnit: 0.5 });
    const minor = planDateCategoryAxis({ ...options, minorUnit: 0.5 });

    expect(major?.majorTicks.map(tick => tick.serial)).toEqual(serials);
    expect(minor?.minorTicks.map(tick => tick.serial)).toEqual(serials);
  });

  it('plans large valid caches without spreading them into function arguments', () => {
    const categories = Array.from({ length: 200_000 }, (_, index) => String(index + 1));
    const plan = planDateCategoryAxis({
      categories,
      baseTimeUnit: 'days',
      crossBetween: false,
    });

    expect(plan?.positions).toHaveLength(categories.length);
    expect(plan?.positions[0]).toBe(0);
    expect(plan?.positions.at(-1)).toBe(1);
  });
});
