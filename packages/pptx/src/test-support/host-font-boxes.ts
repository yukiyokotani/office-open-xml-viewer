import type { Paragraph } from '../types.js';

// The test host: the Canvas font box each face reports, as Canvas reports it
// on Windows (the OS/2 usWin box, or the typo box with line gap above the
// ascender under USE_TYPO_METRICS), in font units over unitsPerEm. These are
// the faces' own tables, the host data the library measures; the library
// itself names no face. A face missing here reports no font box.
export type HostBox = readonly [ascent: number, descent: number, unitsPerEm: number, externalLeading?: number];
const HOST_BOXES_MUTABLE: Record<string, HostBox> = {
  // Arial's Windows external leading (hhea lineGap 67) is outside its font
  // box: Excel's compatLnSpc="0" natural box adds it, Canvas does not report
  // it (core excelMeasuredLineRatios), an accepted font-data difference.
  'arial': [1854, 434, 2048, 67],
  'calibri': [1950, 550, 2048],
  'calibri light': [1950, 550, 2048],
  'yu gothic': [2017, 619, 2048],
  'gabriola': [2800 + 2867, 1296, 4096],
  'baskerville old face': [1805, 531, 2048],
  'stencil': [1860, 567, 2048],
  'times new roman': [1825, 443, 2048],
  'georgia': [1878, 449, 2048],
  'courier new': [1705, 615, 2048],
  'meiryo': [2171, 901, 2048],
  'ms gothic': [220, 36, 256],
  'ms pgothic': [220, 36, 256],
  'aptos': [1923, 577, 2048],
};
/** Faces whose records PowerPoint writes with the Japanese charset (128,
 * written signed as -128), the Far East class of #1604. */
export const HOST_BOXES: Readonly<typeof HOST_BOXES_MUTABLE> = HOST_BOXES_MUTABLE;
const FAR_EAST = new Set(['meiryo', 'yu gothic', 'ms gothic', 'ms pgothic']);

export function hostFontBox(font: string): { fontBoundingBoxAscent?: number; fontBoundingBoxDescent?: number } {
  const size = Number(/(\d*\.?\d+)px/.exec(font)?.[1] ?? 0);
  const family = /px\s+"([^"]+)"/.exec(font)?.[1]?.toLowerCase() ?? '';
  const box = HOST_BOXES[family];
  return box ? { fontBoundingBoxAscent: size * box[0] / box[2], fontBoundingBoxDescent: size * box[1] / box[2] } : {};
}

/** Whether any face named in the paragraphs has external leading that the
 * font box omits: its compatLnSpc="0" controls are accepted differences. */
export function namesExternalLeading(paragraphs: readonly Paragraph[]): boolean {
  const faces = paragraphs.flatMap((p) => [p.defFontFamily, p.endRunProperties?.fontFamily,
    ...p.runs.map((r) => (r as { fontFamily?: string }).fontFamily)]);
  return faces.some((face) => (HOST_BOXES[face?.toLowerCase() ?? '']?.[3] ?? 0) > 0);
}

/** The DrawingML font records a run carries for a face in its latin and ea
 * slots, as the parser resolves them. */
export function fontRecords(font: string): Record<string, Record<string, string>> | undefined {
  if (!FAR_EAST.has(font.toLowerCase())) return undefined;
  return { latin: { typeface: font, charset: '-128' }, ea: { typeface: font, charset: '-128' } };
}

/** Run `fn` with `family` reporting `box` (a face the deck embeds under a
 * private alias, for example). */
export function withHostBox<T>(family: string, box: HostBox, fn: () => T): T {
  HOST_BOXES_MUTABLE[family] = box;
  try { return fn(); } finally { delete HOST_BOXES_MUTABLE[family]; }
}

/** Faces of the test host that draw the Unicode vertical presentation forms
 * (core `stackedFontDrawsVerticalForm`, proven by route sentinels in a real
 * realm). */
const VERTICAL_FORM_FACES = new Set(['yu gothic', 'ms gothic', 'ms mincho', 'meiryo']);

export function hostDrawsVerticalForm(font: string): boolean {
  return VERTICAL_FORM_FACES.has(/px\s+"([^"]+)"/.exec(font)?.[1]?.toLowerCase() ?? '');
}
