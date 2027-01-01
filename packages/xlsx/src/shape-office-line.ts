import {
  canvasFontFaceBox, farEastFaceClass, fontFamilyOwningText, normalizeLocalFontMetricFamily, type OwningFamily,
} from '@silurus/ooxml-core';
import { quoteCssFontFamily } from '@silurus/ooxml-core/internal/css-font-family';
import { excelMeasuredLineRatios, OFFICE_FAR_EAST_SINGLE_LINE_FACTOR } from '@silurus/ooxml-core/internal/office-auto-line';
import type { SpaceLine } from '@silurus/ooxml-core';
import type { ShapeText, ShapeTextRun } from './types.js';

type TextRun = Extract<ShapeTextRun, { type: 'text' }>;

/** Excel's natural line box of one shape-text run, as em ratios. */
export interface ShapeRunLineRatios {
  ascentRatio: number;
  descentRatio: number;
}

/** The single face that owns a run's line box, or undefined when the run
 * names no face or routes East Asian / complex-script text to another face.
 * The shape paint path selects a:latin; a distinct a:ea or a:cs face would
 * need script-run routing before its metrics could own the line. */
function soleFace(run: TextRun): string | undefined {
  const face = run.fontFace?.trim();
  if (!face) return undefined;
  const same = (other: string | undefined) => !other?.trim()
    || other.trim().toLocaleLowerCase('en-US') === face.toLocaleLowerCase('en-US');
  return same(run.fontFaceEa) && same(run.fontFaceCs) ? face : undefined;
}

/** The faces of a shape body that could own Excel's line box: the families
 * whose presence the workbook probes in each realm that paints the body. */
export function shapeLineFamilies(text: ShapeText): string[] {
  const families: string[] = [];
  for (const paragraph of text.paragraphs) for (const run of paragraph.runs) {
    const face = run.type === 'text' ? soleFace(run) : undefined;
    if (face) families.push(face);
  }
  return families;
}

/**
 * A spacing value (`a:lnSpc`, `a:spcBef`, `a:spcAft`) as Excel lays shape
 * text out with it. Excel rounds each value on its own to a whole unit,
 * halves rounding up, before any line box or gap is built: `a:spcPts` to whole
 * points, `a:spcPct` to whole percent. The percentage's result in points is
 * not rounded further, and spcAft and spcBef on one gap are rounded one by one,
 * not as a sum.
 *
 * Observed Excel for Mac 16.113.2 behaviour (#1604 boundary and rounding
 * controls). Neighbouring values painted identically within each whole unit
 * and differently across units:
 * - lnSpc spcPts: Meiryo 14 pt 36-40 pt, Yu Gothic 14 pt 26.5-30.5 pt and
 *   Meiryo 24 pt 62.5-66.5 pt in 0.25 pt steps plus 0.01-0.05 pt steps.
 *   36.25 painted like 36, 36.5-37.35 like 37, 37.5-38.25 like 38.
 * - lnSpc spcPct: the same faces across their 4d boundary (Meiryo 132-140 %,
 *   Yu Gothic 114-122 %) in 0.5 % steps plus 0.1 % steps. 136.1-136.4 %
 *   painted like 136 %, 136.5-136.7 % like 137 %, 132.5 % like 133 %.
 *   Meiryo 24 pt at 136.4 % kept its natural descent. Unrounded, its H
 *   (63.835 pt) would pass 4d (63.834 pt) and step by 4.3 pt. H itself is not
 *   rounded: Yu Gothic 14 pt at 118 % (H 27.64 pt) kept its descent, which it
 *   would not if H rounded to 28 pt.
 * - spcBef/spcAft spcPts 3.0-4.0 pt in 0.1 pt steps: 3.0-3.4 painted like 3,
 *   3.5-4.0 like 4, 10.5 like 11. Both 3.3 pt on one gap gave 6 pt, not 7.
 * - spcBef/spcAft spcPct 10-15 % of the natural line in 0.5 % steps plus
 *   12.2/12.8 %: 10.5 and 11 % painted alike, as did 11.5-12.2 %, 12.5-13 %,
 *   13.5-14 % and 14.5-15 %.
 */
export function excelShapeSpacing(spacing: SpaceLine | null | undefined): SpaceLine | null | undefined {
  if (!spacing) return spacing;
  if (spacing.type === 'pts') return { type: 'pts', val: Math.floor(spacing.val + 0.5) };
  return { type: 'pct', val: Math.floor(spacing.val / 1000 + 0.5) * 1000 };
}

/** A face's Canvas font box, as em ratios. */
export interface ShapeFontBox {
  ascent: number;
  descent: number;
}

/** The box of the faces that paint a text ({@link canvasPaintingFaceBox}). */
export interface ShapePaintingBox extends ShapeFontBox {
  /** The box of the authored face alone, when it paints part of the text. */
  authored?: ShapeFontBox;
}

/** Reads the Canvas font box of a run's authored face in the run's style.
 * Returns undefined when the engine does not expose it. */
export type ShapeFontBoxProbe = (run: TextRun) => ShapeFontBox | undefined;

/** A probe that measures a run's authored face on `ctx` (core
 * `canvasFontFaceBox`: the Canvas font box under the alphabetic baseline,
 * undefined for a family registered as several faces for the style), once
 * per family and style for the probe's lifetime: one shape body's paint.
 * TextMetrics.fontBoundingBoxAscent/Descent report the ascent and descent of
 * the face the engine resolves (hhea or typo on macOS, usWin on Windows), the
 * same measurement for every face. */
export function canvasShapeFontBoxProbe(
  ctx: Pick<CanvasRenderingContext2D, 'font' | 'measureText'>,
): ShapeFontBoxProbe {
  const boxes = new Map<string, ShapeFontBox | null>();
  return (run) => {
    const family = run.fontFace?.trim();
    if (!family) return undefined;
    const font = `${run.italic ? 'italic' : 'normal'} ${run.bold ? 700 : 400} 1000px ${quoteCssFontFamily(family)}`;
    let box = boxes.get(font);
    if (box === undefined) {
      box = canvasFontFaceBox(ctx, font) ?? null;
      boxes.set(font, box);
    }
    return box ?? undefined;
  };
}

/** Answers of one synchronous paint (canvasPaintingFaceBox): which family
 * paints a character, and each face's box. They depend on the faces of the
 * painting canvas's document at paint time, so the shapes of one drawing pass
 * share them and the next pass asks again. */
export interface ShapePaintingFaces {
  readonly owners: Map<string, OwningFamily | null>;
  readonly boxes: Map<string, ShapeFontBox | null>;
}

export function shapePaintingFaces(): ShapePaintingFaces {
  return { owners: new Map(), boxes: new Map() };
}

/**
 * The font box of the faces that paint `text` in `paintFont` (the Canvas font
 * the shape paints the run with, script fallbacks and served substitutes
 * included), each character's face proven with the route sentinels (core
 * fontFamilyOwningText): the largest ascent and descent among them, so the
 * line holds every face the run paints with. Null when a character is painted
 * by a CSS generic family or a browser fallback face (no face of the stack
 * can be measured as the painting one), or when a painting face's box is
 * ambiguous (core `canvasFontFaceBox`: a family registered as several faces);
 * undefined when the realm cannot judge ownership. The same proof is used
 * for every face. `authored` lists the names the authored face paints under
 * in `paintFont`.
 */
export function canvasPaintingFaceBox(
  ctx: Pick<CanvasRenderingContext2D, 'font' | 'measureText'>,
  paintFont: string,
  text: string,
  faces: ShapePaintingFaces = shapePaintingFaces(),
  authored: readonly string[] = [],
): ShapePaintingBox | null | undefined {
  const characters = new Set([...text].filter((ch) => !/\s/u.test(ch)));
  if (characters.size === 0) characters.add(' ');
  const painting = new Map<string, boolean>();
  for (const ch of characters) {
    const key = `${paintFont}\0${ch}`;
    let owner = faces.owners.get(key);
    if (owner === undefined) {
      const judged = fontFamilyOwningText(ctx, paintFont, ch);
      if (judged === undefined) return undefined;
      faces.owners.set(key, judged);
      owner = judged;
    }
    if (!owner || owner.generic) return null;
    painting.set(owner.font, authored.includes(owner.family));
  }
  let box: ShapePaintingBox | null = null;
  for (const [face, own] of painting) {
    let measured = faces.boxes.get(face);
    if (measured === undefined) {
      measured = canvasFontFaceBox(ctx, face) ?? null;
      faces.boxes.set(face, measured);
    }
    if (!measured) return null;
    const before = box as ShapePaintingBox | null;
    const ownBox = own ? tallest(measured, before?.authored) : before?.authored;
    box = { ...tallest(measured, before), ...(ownBox ? { authored: ownBox } : {}) };
  }
  return box;
}

const tallest = (a: ShapeFontBox, b: ShapeFontBox | null | undefined): ShapeFontBox => ({
  ascent: Math.max(a.ascent, b?.ascent ?? a.ascent), descent: Math.max(a.descent, b?.descent ?? a.descent),
});

/**
 * Excel's natural line box for one run (core `excelMeasuredLineRatios`): the
 * Canvas font box of the face that paints the run, and 1.3 × the box of the
 * AUTHORED face, centred, when that paints and the document records it in the
 * Far East code-page class (`<a:latin@charset>`, core far-east-class.ts).
 *
 * The record says nothing about the box of another face. Where one paints
 * instead of an absent Far East face, the line is 1.3 em, centred on the box
 * that paints: the library's policy for the line of such a face
 * (docs/design-docs/core-beliefs.md; DOCX LIBRARY_ABSENT_FAR_EAST_FACE_LINE).
 * 1.3 × the box of Noto Sans JP would be 1.88 em, where MS PGothic has 1.3.
 *
 * `painting` is the box of the painting faces (canvasPaintingFaceBox): null
 * when a generic or browser fallback face paints, and the caller keeps the
 * ordinary Canvas line box. When the realm cannot judge which face paints
 * (`painting` undefined), the box is read only from an authored face that
 * resolves as itself in the painting realm (`installed`, from core
 * `probeFontFamilyPresence`) and routes no East Asian or complex-script text
 * to another face; otherwise the run is unresolved. The same rule holds for
 * every face; no family is singled out.
 */
export function shapeRunLineRatios(
  run: TextRun,
  installed: ReadonlySet<string> | undefined,
  probe: ShapeFontBoxProbe,
  painting?: ShapePaintingBox | null,
): ShapeRunLineRatios | undefined {
  const farEast = farEastFaceClass({ charset: run.fontCharset });
  let box: ShapeFontBox | undefined;
  if (painting !== undefined) {
    if (!painting) return undefined;
    if (farEast) {
      const { authored } = painting;
      if (!authored) {
        const room = (OFFICE_FAR_EAST_SINGLE_LINE_FACTOR - painting.ascent - painting.descent) / 2;
        return { ascentRatio: painting.ascent + room, descentRatio: painting.descent + room };
      }
      const own = excelMeasuredLineRatios(authored, true);
      return own ? {
        ascentRatio: Math.max(own.ascentRatio, painting.ascent),
        descentRatio: Math.max(own.descentRatio, painting.descent),
      } : undefined;
    }
    box = painting;
  } else {
    const family = soleFace(run);
    if (!family || !installed?.has(normalizeLocalFontMetricFamily(family))) return undefined;
    box = probe(run);
  }
  if (!box) return undefined;
  return excelMeasuredLineRatios(box, farEast) ?? undefined;
}
