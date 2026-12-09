/**
 * XLSX font requests independent of font sources: the workbook's CJK fallback
 * language and the shape faces whose presence the renderer probes.
 * Font-source demand (`LoadOptions.fonts`) lives in the lazily loaded
 * `font-source-load.ts`.
 */
import {
  cjkFallbackForText,
  cjkLangFromCharset,
  normalizeLocalFontMetricFamily,
  type CjkLang,
} from '@silurus/ooxml-core';
import type { ParsedWorkbook, Worksheet } from './types.js';
import { shapeLineFamilies } from './shape-office-line.js';

/** Yield every textual cell value carried by the parsed workbook: the shared
 *  string table (`text` plus rich-text `runs[].text`). This is the bulk of a
 *  workbook's painted text and is present in BOTH main and worker at parse time
 *  (sheets parse lazily, but the shared string table is workbook-level).
 *  Numbers / dates carry no script-specific glyphs, so they are irrelevant to
 *  the script evidence. */
export function* xlsxTextRuns(wb: ParsedWorkbook | undefined): Generator<string> {
  for (const s of wb?.sharedStrings ?? []) {
    if (s.runs && s.runs.length > 0) {
      for (const r of s.runs) yield r.text;
    } else {
      yield s.text;
    }
  }
}

/** The same workbook hint is used for font demand and ambiguous cell fallback:
 * the first style font whose recorded `<charset>` is a CJK one (never its
 * name), else the caller's fallback, refined by the text's scripts. */
export function xlsxCjkFallback(wb: ParsedWorkbook | undefined, fallback: CjkLang): CjkLang {
  for (const font of wb?.styles?.fonts ?? []) {
    const region = cjkLangFromCharset(font.charset);
    if (region) return cjkFallbackForText(xlsxTextRuns(wb), region);
  }
  return cjkFallbackForText(xlsxTextRuns(wb), fallback);
}

/** The faces that could own a DrawingML shape line box on a worksheet
 * (shape-office-line.ts), once each: the families whose presence the
 * workbook probes before the worksheet's shapes are laid out. */
export function xlsxWorksheetShapeLineFamilies(ws: Worksheet): string[] {
  const found = new Map<string, string>();
  for (const anchor of ws.shapeGroups ?? []) for (const shape of anchor.shapes) {
    if (!shape.text) continue;
    for (const family of shapeLineFamilies(shape.text)) {
      const key = normalizeLocalFontMetricFamily(family);
      if (!found.has(key)) found.set(key, family);
    }
  }
  return [...found.values()];
}
