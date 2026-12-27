import { expect, it } from 'vitest';
import { unitLeft } from './unit-placement';

it.each([
  { room: 'plenty of room', viewportWidth: 600, left: 150 },
  { room: 'room beside the unit but not beside its center', viewportWidth: 420, left: 28 },
  { room: 'no room', viewportWidth: 380, left: 12 },
])('keeps a unit centered and gives a right rail what it lacks: $room', ({ viewportWidth, left }) => {
  expect(unitLeft(viewportWidth, 300, 12, 12, 80)).toBe(left);
});

it('centers a unit without a rail whatever the right padding', () => {
  expect(unitLeft(420, 300, 12, 100, 0)).toBe(60);
});
