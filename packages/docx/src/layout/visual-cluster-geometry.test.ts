import { describe, expect, it } from 'vitest';
import { clusterBoxes, joinedPlacement } from './visual-cluster-geometry.js';

describe('the boxes of joined letters', () => {
  // Three letters, 30 wide and drawn as 5, 5 and 20. Cut off after the second
  // letter, the word is wider than the whole.
  const placement = (operations: readonly (readonly [number, number])[]) => ({
    text: '\u0628\u0628\u0628',
    range: { start: 0, end: 3 },
    direction: 'rtl',
    origin: { xPt: 100, yPt: 0 },
    bounds: { xPt: 100, yPt: 0, widthPt: 30, heightPt: 12 },
    clusters: [[0, 20, undefined], [20, 15, -15], [35, -5, -25]].map(([xPt, advancePt, joinedShiftPt], start) => ({
      range: { start, end: start + 1 }, offset: { xPt, yPt: 0 }, advancePt, glyphAdvancePt: advancePt, joinedShiftPt,
    })),
    paintOps: operations.map(([start, end]) => ({ range: { start, end }, offset: { xPt: 0, yPt: 0 } })),
  }) as unknown as Parameters<typeof clusterBoxes>[0];
  const boxes = (from: Parameters<typeof clusterBoxes>[0]) =>
    clusterBoxes(from, 0, 3, 0, 3, 100).map(({ xPt, widthPt, glyphXPt, glyphWidthPt }) => [xPt, widthPt, glyphXPt, glyphWidthPt]);

  it('lie where paint draws the letters', () => {
    const retained = placement([[0, 3]]);
    expect(boxes(joinedPlacement(retained))).toEqual([[25, 5, 25, 5], [20, 5, 20, 5], [0, 20, 0, 20]]);
    // Layout and paint keep the clusters that they fit lines with.
    expect(retained.clusters.map(({ offset }) => offset.xPt)).toEqual([0, 20, 35]);
  });

  it('keep the pens of letters that separate operations draw', () => {
    const apart = placement([[0, 1], [1, 2], [2, 3]]);
    expect(joinedPlacement(apart)).toBe(apart);
  });
});
