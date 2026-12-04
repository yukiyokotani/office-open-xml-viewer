import { describe, expect, it } from 'vitest';
import { isCopyShortcutKey } from './selection-input.js';

describe('isCopyShortcutKey', () => {
  it.each([
    ['c', 'KeyC', true],             // US layout
    ['C', 'KeyC', true],             // Caps Lock
    ['с', 'KeyC', true],             // Russian/Ukrainian layout: Cyrillic es
    ['ψ', 'KeyC', true],             // Greek layout
    ['c', 'KeyI', true],             // Dvorak: C sits on the I key
    ['j', 'KeyC', false],            // Dvorak: the C key types j
    ['v', 'KeyV', false],
    ['с', 'KeyS', false],            // a Cyrillic letter on another key
    ['Control', 'ControlLeft', false],
  ] as const)('key %s on %s → %s', (key, code, expected) => {
    expect(isCopyShortcutKey({ key, code })).toBe(expected);
  });

  it('leaves Shift-modified forms to the browser', () => {
    expect(isCopyShortcutKey({ key: 'C', code: 'KeyC', shiftKey: true })).toBe(false);
    expect(isCopyShortcutKey({ key: 'С', code: 'KeyC', shiftKey: true })).toBe(false);
  });

  it('leaves a non-Latin letter with Alt (Windows AltGr) to type', () => {
    expect(isCopyShortcutKey({ key: 'с', code: 'KeyC', altKey: true })).toBe(false);
    expect(isCopyShortcutKey({ key: 'c', code: 'KeyC', altKey: true })).toBe(true); // as before
    expect(isCopyShortcutKey({ key: 'C', code: 'KeyC', altKey: true })).toBe(false); // as before
  });
});
