// The font table of a binary Word file (MS-DOC 2.9.82 FFN), "intended for the
// purpose of font substitution when that named font is not available", through
// the ordinary DOCX font routes.
import { expect, it } from 'vitest';
import { buildDocFixture } from '../test-fixtures.js';
import { testDocSource } from '../test-sources.js';
import { materializeDocxDocument, openDocxDocument, skia, skiaFactory } from './node-facade.js';

const ROMAN = 0x12, SWISS = 0x22, MODERN_FIXED = 0x31;

it('hands the font table to the model in WordprocessingML font table terms', async () => {
  const bytes = buildDocFixture({
    text: 'Text\r',
    fonts: [
      { name: 'Invented Serif', charset: 0, ffid: ROMAN },
      {
        name: 'Invented Mincho', charset: 0x80, ffid: 0x11, codePages: 0x20009, alternate: 'Invented Alternate',
        panose: new Uint8Array([2, 2, 4, 0, 0, 0, 0, 0, 0, 0]),
      },
    ],
  });
  expect(await materializeDocxDocument(bytes, { legacyDoc: testDocSource() })).toMatchObject({
    fontFamilyClasses: { 'Invented Serif': 'roman', 'Invented Mincho': 'roman', 'Invented Alternate': 'roman' },
    fontFamilyPitches: { 'Invented Serif': 'variable', 'Invented Mincho': 'fixed' },
    fontFamilyCharsets: { 'Invented Serif': '00', 'Invented Mincho': '80' },
    fontFamilyPanoses: { 'Invented Mincho': '02020400000000000000' },
    fontFamilyCodePages: { 'Invented Serif': '00000000', 'Invented Mincho': '00020009', 'Invented Alternate': '00020009' },
    fontFamilyAltNames: { 'Invented Mincho': ['Invented Alternate'] },
  });
});

it.skipIf(!skia).each([
  [ROMAN, 'serif'],
  [SWISS, 'sans-serif'],
  [MODERN_FIXED, 'monospace'],
])('paints a font the host lacks in the family its record 0x%x states', async (ffid, generic) => {
  const bytes = buildDocFixture({
    text: 'Text\r',
    fonts: [{ name: 'Invented Face', charset: 0, ffid, alternate: 'Invented Alternate' }],
  });
  const session = await openDocxDocument(bytes, { factory: skiaFactory(), currentDate: 0, legacyDoc: testDocSource() });
  try {
    const fonts: string[] = [];
    await session.renderPage(0, { dpr: 1, onTextRun: run => fonts.push(run.font) });
    expect(fonts).toHaveLength(1);
    const families = fonts[0].slice(fonts[0].indexOf('px ') + 3).split(',').map(family => family.trim().replaceAll('"', ''));
    expect(families.slice(0, 2)).toEqual(['Invented Face', 'Invented Alternate']);
    expect(families.find(family => ['serif', 'sans-serif', 'monospace'].includes(family))).toBe(generic);
  } finally { await session.close(); }
});
