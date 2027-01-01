/**
 * Office-observed automatic single-line allocation from one static OpenType
 * face. Historical Word for Mac synthetic controls isolated OS/2 code-page
 * bits 17–20 and found 1.3× hhea for that class. Windows Word 16.0.20430 instead
 * matches 1.3× usWin: Yu Gothic/Mincho have identical vertical tables across the tested
 * Mac/Windows faces but different hhea/usWin boxes; MS Mincho, MS Gothic and
 * Meiryo are equal-box counterexamples. Controls cover 8/12/20pt grid/snap-off
 * and 10/30pt atLeast lines. Library policy selects that Windows result from
 * each face's own data, independent of the viewer OS. Other faces retain
 * signed hhea lineGap above the baseline. ECMA-376 §17.3.1.33 defines the
 * spacing multiplier, not this table choice. Missing usWin data declines the
 * Far East projection: hhea or Canvas ink cannot establish the Windows box.
 */
export const OFFICE_FAR_EAST_SINGLE_LINE_FACTOR = 1.3;

function farEastWindowsLineBox(winAscent?: number, winDescent?: number) {
  if (winAscent == null || winDescent == null
    || !Number.isFinite(winAscent) || !Number.isFinite(winDescent)
    || winAscent < 0 || winDescent < 0 || winAscent + winDescent <= 0) return null;
  const half = ((OFFICE_FAR_EAST_SINGLE_LINE_FACTOR - 1) / 2) * (winAscent + winDescent);
  return { ascent: winAscent + half, descent: winDescent + half };
}

export function officeOpenTypeAutoLineRatios(metrics: Readonly<{
  unitsPerEm: number;
  hheaAscent: number;
  hheaDescent: number;
  hheaLineGap: number;
  winAscent?: number;
  winDescent?: number;
  farEastCodePage: boolean;
}>): Readonly<{
  lineHeightRatio: number;
  designAscentRatio: number;
  designDescentRatio: number;
}> | null {
  const { unitsPerEm, hheaAscent, hheaDescent, hheaLineGap, farEastCodePage } = metrics;
  if (!(Number.isFinite(unitsPerEm) && unitsPerEm > 0
    && Number.isFinite(hheaAscent) && hheaAscent >= 0
    && Number.isFinite(hheaDescent) && hheaDescent <= 0
    && Number.isFinite(hheaLineGap))) return null;
  const glyphBox = hheaAscent - hheaDescent;
  if (!(glyphBox > 0)) return null;
  const box = farEastCodePage
    ? farEastWindowsLineBox(metrics.winAscent, metrics.winDescent)
    : { ascent: hheaAscent + hheaLineGap, descent: -hheaDescent };
  if (!box) return null;
  const { ascent, descent } = box;
  if (!(ascent >= 0 && descent >= 0 && ascent + descent > 0)) return null;
  return Object.freeze({
    lineHeightRatio: (ascent + descent) / unitsPerEm,
    designAscentRatio: ascent / unitsPerEm,
    designDescentRatio: descent / unitsPerEm,
  });
}

/**
 * Excel's natural single line for DrawingML shape text (observed behaviour;
 * ECMA-376 does not select font tables), over the face box the host reports.
 *
 * Excel for Mac 16.113.2 PDF controls (#1604, 177 shape bodies over twelve
 * faces at 8–72 pt) fixed the rule over a face's own tables: the glyph box is
 * the OS/2 usWin extent, and a face in the Far East code-page class (OS/2
 * ulCodePageRange1 bits 17–20) gets 1.3 × that box, half of the added leading
 * above the ascent and half below the descent (Meiryo 1.95 em, MS Gothic
 * 1.3 em). The class follows the face, not `lang` or the text.
 *
 * Library policy: the box is the Canvas font box of the face that paints the
 * run on this host (`box`, em ratios), and the class comes from the
 * document's record of the authored face (far-east-class.ts). Canvas reports
 * the usWin box on Windows and the hhea or typo box on macOS; the Windows
 * external leading and the font-table choice between those boxes are not
 * observable, so a face whose tables differ is laid out with the box the
 * host reports, an accepted font-data difference.
 */
export function excelMeasuredLineRatios(
  box: Readonly<{ ascent: number; descent: number }>,
  farEastCodePage: boolean,
): Readonly<{ ascentRatio: number; descentRatio: number }> | null {
  const { ascent, descent } = box;
  if (!(Number.isFinite(ascent) && Number.isFinite(descent) && ascent >= 0 && descent >= 0
    && ascent + descent > 0)) return null;
  const projected = farEastCodePage ? farEastWindowsLineBox(ascent, descent) : { ascent, descent };
  if (!projected) return null;
  return Object.freeze({ ascentRatio: projected.ascent, descentRatio: projected.descent });
}

/** {@link OFFICE_FAR_EAST_SINGLE_LINE_FACTOR} × a measured face box, the
 * added leading split evenly above and below; null for an empty box. */
export function officeFarEastMeasuredBox(
  ascent: number,
  descent: number,
): { ascent: number; descent: number } | null {
  return farEastWindowsLineBox(ascent, descent);
}
