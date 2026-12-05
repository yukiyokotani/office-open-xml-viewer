import { describe, expect, it } from 'vitest';
import {
  officeFaceWebAlias,
} from './font-stack';

describe('font-stack substitution policy views', () => {
  it('aliases only Office faces whose substitute is another family', () => {
    expect(officeFaceWebAlias('Calibri')).toBe('Carlito');
    expect(officeFaceWebAlias('CAMBRIA')).toBe('Caladea');
    expect(officeFaceWebAlias('Franklin Gothic Medium')).toBe('Libre Franklin');
    expect(officeFaceWebAlias('Univers Next Arabic')).toBe('Noto Sans Arabic');
    // Families served under their own name and the Noto faces are not aliases.
    expect(officeFaceWebAlias('Roboto')).toBeUndefined();
    expect(officeFaceWebAlias('Noto Naskh Arabic')).toBeUndefined();
    expect(officeFaceWebAlias('constructor')).toBeUndefined();
  });
});
