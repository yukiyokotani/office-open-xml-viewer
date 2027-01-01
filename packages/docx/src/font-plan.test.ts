import { describe, expect, it } from 'vitest';
import { fontSourceDescriptors, googleFonts } from '@silurus/ooxml-core/internal/font-sources';
import { declaredFontSubstitutions, docxFontPresenceFamilies } from './font-plan.js';
import {
  completeDocxFontPresence,
  docxFontDemandCandidates,
  docxFontFamilyPlan,
  type DocxFontPresence,
} from './font-demand-plan.js';
import type { DocxDocumentModel } from './types.js';

const GOOGLE = fontSourceDescriptors([googleFonts()]);
const SUBSTITUTES = declaredFontSubstitutions(GOOGLE);

/** Demanded names before the installed check: authored, then fallback. */
function docxFontPreloadNames(doc: DocxDocumentModel, fallback?: Parameters<typeof docxFontDemandCandidates>[2]): string[] {
  const candidates = docxFontDemandCandidates(doc, SUBSTITUTES, fallback);
  return [...candidates.authored, ...candidates.fallback];
}

/** Build a minimal model whose body is a single paragraph with one text run. */
function docWith(text: string, major = 'Calibri', minor = 'Calibri'): DocxDocumentModel {
  return {
    section: {} as DocxDocumentModel['section'],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    majorFont: major,
    minorFont: minor,
    body: [
      {
        type: 'paragraph',
        runs: [{ type: 'text', text } as never],
      } as never,
    ],
  } as DocxDocumentModel;
}

/** The parser's internal fontTable charset map (`w:charset w:val`). */
function withCharsets(doc: DocxDocumentModel, charsets: Record<string, string>): void {
  (doc as unknown as { fontFamilyCharsets: Record<string, string> }).fontFamilyCharsets = charsets;
}

describe('docxFontPreloadNames — script-aware preload', () => {
  it('pure-Latin doc preloads ONLY the theme fonts (no CJK / script faces)', () => {
    const names = docxFontPreloadNames(docWith('Hello, world.'));
    expect(names).toEqual(['Calibri']);
    // The expensive CJK faces must NOT be queued for a Latin document.
    expect(names).not.toContain('Noto Sans JP');
    expect(names).not.toContain('Noto Sans KR');
    expect(names).not.toContain('Noto Naskh Arabic');
  });

  it('Japanese doc preloads the JP Noto faces', () => {
    const names = docxFontPreloadNames(docWith('こんにちは世界'));
    expect(names).toContain('Noto Sans JP');
    expect(names).toContain('Noto Serif JP');
    expect(names).not.toContain('Noto Sans KR');
  });

  it('Han with a Hangul-charset theme font uses the kr lang hint', () => {
    const doc = docWith('漢字', 'Malgun Gothic', 'Malgun Gothic');
    // HANGUL_CHARSET (0x81) in word/fontTable.xml, never the face name.
    withCharsets(doc, { 'Malgun Gothic': '81' });
    const names = docxFontPreloadNames(doc);
    expect(names).toContain('Noto Sans KR');
    expect(names).not.toContain('Noto Sans JP');
  });

  it('Han in a non-theme face with a GBK charset preloads the SC faces it paints with', () => {
    const doc = docWith('漢');
    (doc.body[0] as { runs: object[] }).runs = [
      { type: 'text', text: '漢', fontFamily: 'Example GBK', fontFamilyEastAsia: 'Example GBK' },
    ];
    // GB2312_CHARSET (0x86) on a face the theme does not name: its stack's
    // CJK chain leads with SC (font-routes.ts), so preload must fetch SC.
    withCharsets(doc, { 'Example GBK': '86' });
    // The face's route alone, with no generic JP demand ahead of it.
    expect(docxFontPreloadNames(doc, 'jp')).toEqual(['Calibri', 'Example GBK', 'Noto Sans SC', 'Noto Serif SC']);
  });

  it('Kana in a face with a GBK charset also names the JP faces, for a source without SC', () => {
    const doc = docWith('東京かな');
    (doc.body[0] as { runs: object[] }).runs = [
      { type: 'text', text: '東京かな', fontFamily: 'Example GBK', fontFamilyEastAsia: 'Example GBK' },
    ];
    withCharsets(doc, { 'Example GBK': '86' });
    expect(docxFontPreloadNames(doc)).toEqual(
      ['Calibri', 'Example GBK', 'Noto Sans SC', 'Noto Serif SC', 'Noto Sans JP', 'Noto Serif JP']);
  });

  it('is deterministic — same model yields the same set (main == worker)', () => {
    const doc = docWith('日本語 العربية');
    expect(docxFontPreloadNames(doc)).toEqual(docxFontPreloadNames(doc));
  });
});

it('probes each distinct authored family once, whatever styles it is used in', () => {
  const doc = docWith('body', 'Aptos', 'Aptos');
  (doc.body[0] as { runs: object[] }).runs = [
    { type: 'text', text: 'regular', fontFamily: 'Calibri', bold: false, italic: false },
    { type: 'text', text: 'emphasis', fontFamily: 'calibri', bold: true, italic: true },
    { type: 'text', text: 'light', fontFamily: 'Calibri Light', bold: false, italic: false },
  ];
  expect(docxFontPresenceFamilies(doc)).toEqual(['Aptos', 'Calibri', 'Calibri Light']);
});

it('demands every rendered authored family, whatever a source serves', () => {
  const doc = docWith('body');
  doc.majorFont = undefined;
  doc.minorFont = undefined;
  (doc.body[0] as { runs: object[] }).runs = [
    { type: 'text', text: 'a', fontFamily: 'Ubuntu' },
    { type: 'text', text: 'b', fontFamily: 'Arial', fontFamilyEastAsia: 'Roboto' },
    { type: 'text', text: 'c', fontFamily: 'Arial', fontFamilyCs: 'Franklin Gothic Book' },
  ];
  expect(docxFontPreloadNames(doc)).toEqual(['Ubuntu', 'Arial', 'Roboto', 'Franklin Gothic Book']);
});

it('checks substitute family presence independent of the styles used', () => {
  const doc = docWith('body');
  doc.majorFont = undefined;
  doc.minorFont = undefined;
  (doc.body[0] as { runs: object[] }).runs = [
    { type: 'text', text: 'Bold only', fontFamily: 'Franklin Gothic Book', bold: true },
  ];
  // Presence is asked for the family, never for the style tuple.
  expect(docxFontPresenceFamilies(doc, { fontDemand: true })).toEqual(['Franklin Gothic Book']);
  expect(docxFontPresenceFamilies(doc)).toEqual(['Franklin Gothic Book']);

  const plan = docxFontFamilyPlan(doc, GOOGLE, undefined, { installed: ['franklin gothic book'] });
  expect(plan.families).not.toContain('Franklin Gothic Book');
  expect(plan.installedSubstituteFamilies).toEqual(['franklin gothic book']);
  const absent = docxFontFamilyPlan(doc, GOOGLE, undefined, {});
  expect(absent.families).toContain('Franklin Gothic Book');
  // An installed family without a declared substitute is not demanded either.
  expect(docxFontFamilyPlan(doc, [], undefined, { installed: ['franklin gothic book'] }).families)
    .toEqual([]);
});

it('loads the themed bold face when a run inherits its family', () => {
  const doc = docWith('body');
  (doc.body[0] as { runs: object[] }).runs = [
    { type: 'text', text: 'heading', bold: true },
  ];
  expect(docxFontPresenceFamilies(doc)).toContain('Calibri');
});

it('loads the inherited Latin face when only an East Asian face is authored', () => {
  const doc = docWith('Latin text', 'Aptos', 'Calibri');
  (doc.body[0] as { runs: object[] }).runs = [
    { type: 'text', text: 'Latin text', fontFamilyEastAsia: 'Meiryo', bold: true },
  ];
  const families = docxFontPresenceFamilies(doc);
  expect(families).toContain('Calibri');
  expect(families).toContain('Meiryo');
});

it('does not load the theme face for an explicitly authored Latin face', () => {
  const doc = docWith('Latin text', 'Aptos', 'Calibri');
  (doc.body[0] as { runs: object[] }).runs = [
    { type: 'text', text: 'Latin text', fontFamily: 'Arial', fontFamilyEastAsia: 'Meiryo', bold: true },
  ];
  // The theme face is still probed (it governs paragraph marks); the run's
  // own faces are probed too.
  const families = docxFontPresenceFamilies(doc);
  expect(families).toContain('Arial');
  expect(families).toContain('Meiryo');
});

it('demands a theme minorFont such as Ubuntu', () => {
  expect(docxFontPreloadNames(docWith('City or Town', 'Calibri', 'Ubuntu'))).toContain('Ubuntu');
});

it('demands a family with Arabic-scoped substitutes, admitting the substitute only for Arabic text', () => {
  const doc = docWith('body', 'Aptos', 'Aptos');
  (doc.body[0] as { runs: object[] }).runs = [
    { type: 'text', text: 'Latin only', fontFamily: 'Sakkal Majalla' },
  ];
  // The authored family is always demanded (a source may serve it by name);
  // only its Arabic-scoped substitute waits for Arabic text.
  expect(docxFontPreloadNames(doc)).toContain('Sakkal Majalla');
  expect(docxFontDemandCandidates(doc, SUBSTITUTES).substituteScripts['sakkal majalla']).toEqual([]);
  (doc.body[0] as { runs: object[] }).runs.push({ type: 'text', text: 'مرحبا', fontFamily: 'Sakkal Majalla' });
  expect(docxFontDemandCandidates(doc, SUBSTITUTES).substituteScripts['sakkal majalla']).toEqual(['arabic']);
});

it('preloads the configured fallback only for ambiguous Han', () => {
  expect(docxFontPreloadNames(docWith('漢字'), 'sc')).toContain('Noto Sans SC');
  expect(docxFontPreloadNames(docWith('漢字'), 'sc')).not.toContain('Noto Sans JP');
  expect(docxFontPreloadNames(docWith('Hello'), 'sc')).toEqual(['Calibri']);
  const shiftJisTheme = docWith('漢字', 'Meiryo');
  withCharsets(shiftJisTheme, { Meiryo: '80' });
  expect(docxFontPreloadNames(shiftJisTheme, 'sc')).toContain('Noto Sans JP');
  // Without font-table data the face name alone does not choose a language.
  expect(docxFontPreloadNames(docWith('漢字', 'Meiryo'), 'sc')).not.toContain('Noto Sans JP');
  expect(docxFontPreloadNames(docWith('漢字かな'), 'sc')).toContain('Noto Sans JP');
});


it('preloads the Japanese chain head that paints Hangul without Han, beside the Korean face', () => {
  // Text without Han takes no regional choice from its script: its stack
  // leads with the Japanese chain (font-routes.ts), so that head is fetched
  // with the Korean face that holds the Hangul glyphs.
  for (const fallback of [undefined, 'sc', 'kr'] as const) {
    const names = docxFontPreloadNames(docWith('한국어'), fallback);
    expect(names).toContain('Noto Sans JP');
    expect(names).toContain('Noto Sans KR');
  }
});

it('keeps the Korean face for Hangul in a face whose charset routes another region', () => {
  const doc = docWith('한', 'Calibri');
  Object.assign((doc.body[0] as { runs: object[] }).runs[0], { fontFamily: 'GB Face' });
  withCharsets(doc, { 'GB Face': '86' });
  const names = docxFontPreloadNames(doc);
  expect(names).toContain('Noto Sans SC');
  expect(names).toContain('Noto Sans KR');
});

it('preloads an explicitly authored East Asian run language ahead of host preference', () => {
  const doc = docWith('漢字');
  Object.assign((doc.body[0] as { runs: object[] }).runs[0], { langEastAsia: 'ja-JP' });
  const names = docxFontPreloadNames(doc, 'sc');
  expect(names).toContain('Noto Sans JP');
  expect(names).not.toContain('Noto Sans SC');
});


it('preloads the explicit Chinese region even when the same run contains kana', () => {
  const doc = docWith('漢字かな');
  Object.assign((doc.body[0] as { runs: object[] }).runs[0], { langEastAsia: 'zh-CN' });
  expect(docxFontPreloadNames(doc, 'tc')).toContain('Noto Sans SC');
  expect(docxFontPreloadNames(doc, 'tc')).toContain('Noto Sans JP');
});

it('keeps default native preflight at its existing slot projection', () => {
  const doc = docWith('body');
  (doc.body[0] as { runs: object[] }).runs = [{ type: 'text', text: 'body',
    fontFamily: 'Arial', fontSlots: { direct: { ascii: 'Arial', highAnsi: 'Cambria',
      eastAsia: 'Arial', complexScript: 'Arial' }, themePresent: {} } }];
  expect(docxFontPresenceFamilies(doc)).not.toContain('Cambria');
  expect(docxFontPresenceFamilies(doc, { fontDemand: true })).toContain('Cambria');
  expect(docxFontPreloadNames(doc)).toContain('Cambria');
});

it('demands only families whose presence was probed, probing what the load did not check', async () => {
  // 33 authored families; the load's probe checked the first 32, and
  // "Face 33" is installed on the host.
  const doc = docWith('body');
  doc.majorFont = undefined;
  doc.minorFont = undefined;
  const names = Array.from({ length: 33 }, (_, index) => `Face ${index + 1}`);
  (doc.body[0] as { runs: object[] }).runs = names.map((family) => ({ type: 'text', text: 'x', fontFamily: family }));
  const capped: DocxFontPresence = { presenceChecked: names.slice(0, 32).map((family) => family.toLowerCase()) };
  // Unproven: never demanded, so no source face can shadow it.
  expect(docxFontFamilyPlan(doc, GOOGLE, undefined, capped).families).toEqual(names.slice(0, 32));
  const probed: string[][] = [];
  const completed = await completeDocxFontPresence(doc, GOOGLE, undefined, capped, async (families) => {
    probed.push([...families]);
    return { installed: new Set(['face 33']), checked: new Set(families.map((family) => family.toLowerCase())) };
  });
  expect(probed).toEqual([['Face 33']]);
  const plan = docxFontFamilyPlan(doc, GOOGLE, undefined, completed);
  expect(plan.families).toEqual(names.slice(0, 32));
  expect(completed.installed).toEqual(['face 33']);
});

it('probes and demands the w:altName names of rendered families only (§17.8.3.1)', () => {
  const doc = docWith('body');
  doc.majorFont = undefined;
  doc.minorFont = undefined;
  (doc.body[0] as { runs: object[] }).runs = [
    { type: 'text', text: 'a', fontFamily: 'Primary Face' },
    { type: 'text', text: 'b', fontFamily: 'Plain Face' },
  ];
  (doc as unknown as { fontFamilyAltNames: Record<string, string[]> }).fontFamilyAltNames = {
    'primary face': ['Second Name', 'Third Name', 'Plain Face'],
    'Unused Face': ['Unused Alternate'],
  };
  const all = ['primary face', 'plain face', 'second name', 'third name'];

  expect(docxFontPresenceFamilies(doc)).toEqual(['Primary Face', 'Plain Face', 'Second Name', 'Third Name']);
  const plan = (installed: string[]) =>
    docxFontFamilyPlan(doc, GOOGLE, undefined, { installed, presenceChecked: all });
  // Alternates are authored names: they follow the document's families, each once.
  expect(plan([]).families).toEqual(['Primary Face', 'Plain Face']);
  expect(plan([]).alternateFamilies).toEqual(['Second Name', 'Third Name']);
  // An installed family needs no alternate; an installed alternate ends the lookup.
  expect(plan(['primary face']).alternateFamilies).toEqual([]);
  expect(plan(['second name']).alternateFamilies).toEqual([]);
  expect(plan(['third name']).alternateFamilies).toEqual(['Second Name']);
});

it('demands only the alternates that leave room for every authored family and script fallback', () => {
  const doc = docWith('日本語');
  doc.majorFont = undefined;
  doc.minorFont = undefined;
  const faces = Array.from({ length: 60 }, (_, index) => `Face ${index}`);
  (doc.body[0] as { runs: object[] }).runs = faces.map((fontFamily) => ({ type: 'text', text: '日本語', fontFamily }));
  (doc as unknown as { fontFamilyAltNames: Record<string, string[]> }).fontFamilyAltNames = Object.fromEntries(
    faces.map((family, index) => [family, Array.from({ length: 8 }, (_, alt) => `Alternate ${index} ${alt}`)]),
  );
  const plan = docxFontFamilyPlan(doc, GOOGLE, undefined, {});
  expect(plan.families).toEqual(faces);
  expect(plan.fallbackFamilies.length).toBeGreaterThan(0);
  expect(plan.families.length + plan.fallbackFamilies.length + plan.alternateFamilies.length).toBe(256);
});

it('probes the alternates the load did not check, and none for a face only a chart names', async () => {
  const doc = docWith('body');
  doc.majorFont = undefined;
  doc.minorFont = undefined;
  (doc.body[0] as { runs: object[] }).runs = [{ type: 'text', text: 'a', fontFamily: 'Primary Face' }];
  (doc as unknown as { fontFamilyAltNames: Record<string, string[]> }).fontFamilyAltNames = {
    'Primary Face': ['Second Name'],
  };
  const probed: string[][] = [];
  await completeDocxFontPresence(doc, GOOGLE, undefined, { presenceChecked: ['primary face'] }, async (names) => {
    probed.push([...names]);
    return { installed: new Set<string>(), checked: new Set(names.map((name) => name.toLowerCase())) };
  });
  expect(probed).toEqual([['Second Name']]);

  // A face only a chart names is demanded; its alternates are not.
  (doc.body[0] as { runs: object[] }).runs.push({
    type: 'chart',
    chart: { title: { fontFace: 'Chart Face' } },
  });
  (doc as unknown as { fontFamilyAltNames: Record<string, string[]> }).fontFamilyAltNames = {
    'Primary Face': ['Second Name'],
    'Chart Face': ['Chart Alternate'],
  };
  const candidates = docxFontDemandCandidates(doc, SUBSTITUTES);
  expect(candidates.authored).toContain('Chart Face');
  expect(candidates.alternates).toEqual([{ family: 'Primary Face', alternates: ['Second Name'] }]);
  expect(docxFontPresenceFamilies(doc, { fontDemand: true })).not.toContain('Chart Alternate');
});
