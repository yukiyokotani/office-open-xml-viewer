import { cjkLangFromCharset, type CjkLang } from '@silurus/ooxml-core';
import type { TextRunData } from './types.js';

/**
 * The font data a run records for the face one of its slots names: the
 * CT_TextFont attributes (ECMA-376 §21.1.2.3.7 latin, §21.1.2.3.3 ea,
 * §21.1.2.3.1 cs) — `pitchFamily` (ST_PitchFamily §20.1.10.41), `panose`
 * (ST_Panose) and `charset` — which the producing application read from the
 * font itself. Each slot's data describes only that slot's element, and only
 * when it names the same typeface (a theme token such as `+mn-lt` carries no
 * data). Every face is treated alike: no data, no class (generic sans-serif)
 * and no CJK language of its own.
 *
 * Paint (renderer.ts) and preload (font-requests.ts) both resolve a run's
 * fonts through this module, so the faces a slide preloads are the faces it
 * paints.
 */
export interface PptxTextFontData {
  readonly pitchFamily?: string;
  readonly panose?: string;
  readonly charset?: string;
}

export type PptxFontSlot = 'latin' | 'ea' | 'cs';

export function runTextFontData(
  attributes: Readonly<Record<string, Readonly<Record<string, string>>>> | undefined,
  slot: PptxFontSlot,
  face: string | null | undefined,
): PptxTextFontData | undefined {
  const font = attributes?.[slot];
  if (!font || !face || font.typeface?.trim().toLocaleLowerCase('en-US') !== face.trim().toLocaleLowerCase('en-US')) {
    return undefined;
  }
  return { pitchFamily: font.pitchFamily, panose: font.panose, charset: font.charset };
}

/** A DrawingML decimal byte attribute (`xsd:byte`, so signed), or null. */
export function parseFontDataByte(value: string | null | undefined): number | null {
  if (value == null || !/^\s*-?\d+\s*$/.test(value)) return null;
  return Number(value);
}

/** The CJK language a slot's recorded charset proves, or null. */
export function fontDataCjkLang(data: PptxTextFontData | undefined): CjkLang | null {
  return cjkLangFromCharset(parseFontDataByte(data?.charset));
}

/** The CJK languages a run's slots record for the faces they name: the
 * languages whose CJK chains the renderer's slot stacks lead with. */
export function runAuthoredCjkLangs(run: TextRunData): CjkLang[] {
  const attributes = run.characterChildAttributes;
  if (!attributes) return [];
  const langs = new Set<CjkLang>();
  for (const [slot, face] of [
    ['latin', run.fontFamily], ['ea', run.fontFamilyEa], ['cs', run.fontFamilyCs],
  ] as const) {
    const lang = fontDataCjkLang(runTextFontData(attributes, slot, face));
    if (lang) langs.add(lang);
  }
  return [...langs];
}
