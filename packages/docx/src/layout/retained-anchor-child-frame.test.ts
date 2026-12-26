import { describe, expect, it } from 'vitest';
import type { AnchorAcquisitionInput } from './anchor-input.js';
import { retainedAnchorChildFrame } from './retained-anchor-child-frame.js';

const member = (widthPt: number, heightPt: number) => ({
  extent: { widthPt, heightPt, widthStatus: 'valid', heightStatus: 'valid' },
  group: { resolvedChildFrame: { offsetXPt: 10, offsetYPt: 0, widthPt: 40, heightPt: 0 } },
}) as unknown as AnchorAcquisitionInput;

describe('retainedAnchorChildFrame', () => {
  it('places a line in a group without a height', () => {
    expect(retainedAnchorChildFrame(member(100, 0), { xPt: 5, yPt: 7, widthPt: 200, heightPt: 0 }))
      .toEqual({ xPt: 25, yPt: 7, widthPt: 80, heightPt: 0 });
  });

  it('still rejects an extent below 0', () => {
    expect(() => retainedAnchorChildFrame(member(100, -1), { xPt: 5, yPt: 7, widthPt: 200, heightPt: 0 })).toThrow();
  });
});
