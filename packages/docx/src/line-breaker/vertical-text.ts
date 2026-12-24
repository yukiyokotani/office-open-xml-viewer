import { isSymbolFontFamily } from '@silurus/ooxml-core';
import type { LayoutTextSeg } from './model.js';
import type { VerticalGlyphMeasurementService } from '../layout/measurement-capabilities.js';

/** The vo=Tr fallback can under-report an upright glyph's inline extent.
 * Prefix fitting and committed line measurement use the same correction. */
export function verticalRunInkExtra(
  text: string,
  verticalRun: boolean,
  measurement?: VerticalGlyphMeasurementService,
  /** The route language the text is measured in (CanvasFontRoute.lang). */
  lang?: string,
): number {
  if (!verticalRun) return 0;
  if (!measurement) {
    throw new Error('Vertical glyph measurement capability is required for vertical text');
  }
  return measurement.measureRunInkExtra(text, lang);
}

const EAST_ASIAN_LETTER = /(?=\p{L})[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;

/** WORD_VERTICAL_LINE_CENTRED_BOX: symbol-font text turns with an upright
 * vertical line (planRun `turned`), whatever UAX #50 says of its private-use
 * codes and converted characters. A letter no symbol font draws is not such
 * text, though its slot names one. */
export function symbolTextTurns(symbolFontText: boolean | undefined, text: string): boolean {
  return symbolFontText === true && !EAST_ASIAN_LETTER.test(text);
}

/** The middle, above the baseline, of the line box of a segment converted
 * from a symbol font (core convertedSymbolLineBox). Text a symbol face of the
 * host draws keeps that face's name and its measured centre. */
export function symbolTextCenterPt(
  { symbolFontText, authoredFontFamily, resolvedDesignAscentRatio: ascent, resolvedDesignDescentRatio: descent }:
    Pick<LayoutTextSeg, 'symbolFontText' | 'authoredFontFamily' | 'resolvedDesignAscentRatio' | 'resolvedDesignDescentRatio'>,
  fontSizePt: number,
): number | undefined {
  return symbolFontText && !isSymbolFontFamily(authoredFontFamily) && ascent !== undefined && descent !== undefined
    ? (ascent - descent) / 2 * fontSizePt : undefined;
}
