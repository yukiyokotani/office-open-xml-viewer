import { expect, it } from 'vitest';
import type { MathNode } from '@silurus/ooxml-core';
import { mathFallbackText } from './math-fallback-text.js';

it('separates the elements of a delimiter with its authored m:sepChr', () => {
  const run = (text: string): MathNode => ({ kind: 'run', text, style: 'italic' });
  const text = (extra: object) => mathFallbackText([
    { kind: 'delimiter', begChar: '(', endChar: ')', items: [[run('a')], [run('b')]], ...extra } as MathNode,
  ]);
  expect(text({ __sep: '|' })).toBe('(a|b)');
  expect(text({ __sep: '' })).toBe('(ab)');
  expect(text({})).toBe('(a,b)');
});
