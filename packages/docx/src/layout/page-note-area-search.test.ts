import { describe, expect, it } from 'vitest';
import { LAYOUT_LENGTH_RESOLUTION_PT } from './layout-precision.js';
import { noteFlowSearch, type PageNoteFlow } from './page-note-area.js';

/** A queue of lines of 10 to 13.7pt: a capacity holds the lines that fit it. */
function lines(count: number) {
  const tops = [0];
  for (let index = 0; index < count; index++) tops.push(tops[index]! + 10 + (index * 0.37) % 3.7);
  let flows = 0;
  const flow = (capacityPt: number): PageNoteFlow => {
    flows++;
    const sourceIndex = tops.filter(topPt => topPt <= capacityPt).length - 1;
    return { chunks: [], heightPt: tops[sourceIndex]!, remaining: [], progress: { sourceIndex, cursor: null } };
  };
  return { flow, flows: () => flows };
}

describe('note flow search', () => {
  it('answers a bisection to the last bit with one flow for each few steps', () => {
    for (const target of [1, 7, 23, 39]) {
      const plain = lines(40), searched = lines(40);
      const at = noteFlowSearch(searched.flow);
      let lowerPt = 0, upperPt = 600, steps = 0;
      for (;;) {
        const middlePt = lowerPt + (upperPt - lowerPt) / 2;
        if (middlePt === lowerPt || middlePt === upperPt) break;
        steps++;
        // A capacity just short of a flow, by less than the resolution of
        // lengths, may name that flow: its height tells it does not fit.
        const expected = plain.flow(middlePt);
        const flow = at(middlePt);
        if (flow.heightPt > middlePt) expect(flow.heightPt - middlePt).toBeLessThanOrEqual(LAYOUT_LENGTH_RESOLUTION_PT);
        else expect(flow).toEqual(expected);
        if (expected.progress.sourceIndex >= target) upperPt = middlePt;
        else lowerPt = middlePt;
      }
      expect(steps).toBeGreaterThan(45);
      expect(searched.flows()).toBeLessThan(16);
    }
  });

  it('does not take a flow that exceeds its capacity for one that fits', () => {
    const forced: PageNoteFlow = { chunks: [], heightPt: 50, remaining: [], progress: { sourceIndex: 1, cursor: null } };
    const empty: PageNoteFlow = { ...forced, heightPt: 0, progress: { sourceIndex: 0, cursor: null } };
    const at = noteFlowSearch(capacityPt => capacityPt === 40 ? forced : empty);
    expect(at(40)).toBe(forced);
    expect(at(45)).toBe(empty);
  });
});
