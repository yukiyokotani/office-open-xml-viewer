import { describe, expect, it } from 'vitest';
import { decodeCfLiteral } from './cf-operand.js';

describe('decodeCfLiteral', () => {
  it('decodes plain literals', () => {
    expect(decodeCfLiteral('10')).toBe(10);
    expect(decodeCfLiteral('-5')).toBe(-5);
    expect(decodeCfLiteral('+.5')).toBe(0.5);
    expect(decodeCfLiteral('1.5E+2')).toBe(150);
    expect(decodeCfLiteral('"a""b"')).toBe('a"b');
    expect(decodeCfLiteral('""')).toBe('');
  });

  it.each(['0+10', '-B1', '1E400', 'TRUE', 'B1', '"open', '1.2.3', ''])('leaves %s to the evaluator', (f) => {
    expect(decodeCfLiteral(f)).toBeUndefined();
  });
});
