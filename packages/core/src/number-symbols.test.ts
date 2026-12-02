import { expect, it } from 'vitest';
import { hostNumberSymbols } from './number-symbols.js';

it('formats separators independently for concrete regional formats', () => {
  expect(hostNumberSymbols('en-US')).toEqual({ decimal: '.', group: ',' });
  expect(hostNumberSymbols('de-DE')).toEqual({ decimal: ',', group: '.' });
  expect(hostNumberSymbols('fr-FR')).toEqual({ decimal: ',', group: '\u202f' });
  expect(hostNumberSymbols('en-US')).toEqual({ decimal: '.', group: ',' });
});
