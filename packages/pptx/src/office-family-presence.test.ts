import { describe, expect, it } from 'vitest';
import type { FontFamilyPresence } from '@silurus/ooxml-core';
import { pptxSlideFaceFamilies } from './font-requests.js';
import { installedOfficeFamilies } from './office-family-presence.js';
import type { Paragraph, Slide } from './types.js';

// Line metrics are measured only for a face that paints. An authored family
// paints as itself when an installed face of that name exists, proven by one
// family-presence probe per family (core probeFontFamilyPresence).

function presence(installed: string[], checked = installed): FontFamilyPresence {
  return { installed: new Set(installed), checked: new Set(checked) };
}

function paragraph(): Paragraph {
  return {
    runs: [{ type: 'text', text: 'A', fontFamily: 'Arial', fontSize: 60, bold: false, italic: false },
      { type: 'break', fontFamily: 'Meiryo', fontSize: 16 }],
    endRunProperties: { fontFamily: 'Yu Gothic', fontSize: 16 },
    alignment: 'l', marL: 0, marR: 0, indent: 0, spaceBefore: null, spaceAfter: null, spaceLine: null,
    lvl: 0, bullet: { type: 'none' }, defFontFamily: null, defFontSize: null, defColor: null, defBold: null,
    defItalic: null, tabStops: [],
  } as unknown as Paragraph;
}

describe('PPTX authored-family presence', () => {
  it('probes each slide\'s new families in one batch and caches them', async () => {
    const calls: string[][] = [];
    const cache = new Map();
    const probe = async (families: string[]) => { calls.push(families); return presence(['arial']); };
    expect(await installedOfficeFamilies(cache, ['Arial', 'Calibri', 'arial'], probe, null)).toEqual(['arial']);
    expect(await installedOfficeFamilies(cache, ['Arial', 'Georgia'], probe, null)).toEqual(['arial']);
    expect(calls).toEqual([['arial', 'Calibri'], ['Georgia']]);
  });

  it('returns only the families this call names, independent of earlier slides', async () => {
    const cache = new Map();
    const probe = async () => presence(['arial', 'yu gothic']);
    await installedOfficeFamilies(cache, ['Arial', 'Yu Gothic'], probe, null);
    expect(await installedOfficeFamilies(cache, ['Arial'], probe, null)).toEqual(['arial']);
  });

  it('counts a failed or undecided probe as absent', async () => {
    expect(await installedOfficeFamilies(new Map(), ['Arial'], async () => { throw new Error('no sentinels'); }, null))
      .toEqual([]);
    expect(await installedOfficeFamilies(new Map(), ['Arial'], async () => presence([], []), null)).toEqual([]);
  });

  it('treats families named after prototype members like any other family', async () => {
    const names = ['__proto__', 'constructor', 'toString', 'hasOwnProperty'];
    expect(await installedOfficeFamilies(new Map(), names, async () => presence([]), null)).toEqual([]);
    expect(await installedOfficeFamilies(new Map(), names, async () => presence(['__proto__']), null))
      .toEqual(['__proto__']);
  });

  it('does not report a family shadowed by an application FontFace as installed', async () => {
    // A declared FontFace owns the authored family name for every style, so
    // the system face's presence cannot describe what paints.
    const declared = [{ family: '"Arial"', status: 'loaded' }] as unknown as FontFace[];
    const set = { [Symbol.iterator]: () => declared[Symbol.iterator]() } as unknown as FontFaceSet;
    expect(await installedOfficeFamilies(new Map(), ['Arial', 'Georgia'],
      async () => presence(['arial', 'georgia']), set)).toEqual(['georgia']);
  });

  it('names the faces of line breaks and end marks, which contribute line metrics', () => {
    const families = pptxSlideFaceFamilies(
      { elements: [{ type: 'shape', textBody: { paragraphs: [paragraph()] } }] } as unknown as Slide, null, null);
    expect(families).toEqual(expect.arrayContaining(['Arial', 'Meiryo', 'Yu Gothic']));
  });
});
