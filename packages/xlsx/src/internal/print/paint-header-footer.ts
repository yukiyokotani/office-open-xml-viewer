import { drawImageCropped, type CjkLang } from '@silurus/ooxml-core';
import type { CellFont, PrintSettings, Run } from '../../types.js';
import { resolveCellBidi } from '../../bidi-line.js';
import { buildFont } from '../../render/cell-fonts.js';
import {
  applyRunFont, drawResolvedRichLine, richRunSegments, symbolRichRuns, withoutControls,
} from '../../render/cell-text.js';
import {
  headerFooterPictureKey, headerFooterResources, type HeaderFooterPicture, type HeaderFooterPictures,
} from './header-footer-pictures.js';
import {
  headerFooterOfPage, headerFooterSections, type HeaderFooterOptions, type PageFacts, type SectionRun, type Side,
} from './header-footer.js';
import { breakOffsets } from './line-breaks.js';
import { DOTS_PER_INCH } from './paper.js';
import type { PrintPlan } from './print-plan.js';

const PX_PER_INCH = 96;
const PX_PER_POINT = 96 / 72;
const DPR = DOTS_PER_INCH / PX_PER_INCH;
const DEFAULT_DISTANCE = 0.3;
const SIDES: readonly Side[] = ['left', 'center', 'right'];

// Distances that Excel for Windows leaves, measured in its PDF files with Calibri 11.
// They do not scale with the sheet.
/** From the paper to the text with `alignWithMargins="0"`, whatever the margins are. */
const UNALIGNED_SIDE = 0.75 * PX_PER_INCH;
/** Around a text in one format: above its first line, and beside a single line. */
const INSET = 1 * PX_PER_POINT;
/** Below the last line of a footer. */
const BELOW_FOOTER = 1.7 * PX_PER_POINT;
/** What a line of text is higher than its font: 14.5 pt for the 13.4 pt of Calibri 11.
 *  Preliminary: that other fonts and sizes add the same, half of it above the text. */
const LINE_GAP = 1 * PX_PER_POINT;

export interface HeaderFooterPaint {
  readonly facts: PageFacts;
  /** See {@link headerFooterOfPage}. */
  readonly sheetOfPaper: number;
  readonly font: HeaderFooterOptions['font'];
  readonly pictures?: HeaderFooterPictures;
  /** Decoded pictures by {@link headerFooterPictureKey}. One that is missing leaves
   *  its room empty. */
  readonly images?: ReadonlyMap<string, CanvasImageSource | null>;
  readonly cjkFallback?: CjkLang;
}

type Segments = ReturnType<typeof richRunSegments>;
type Bidi = ReturnType<typeof resolveCellBidi>;
type Piece = { readonly width: number } & (
  { readonly segments: Segments; readonly bidi: Bidi } | { readonly picture: HeaderFooterPicture; readonly height: number });
interface Line {
  readonly pieces: readonly Piece[];
  /** Above and below the base line, which all texts and pictures of a line share. */
  readonly ascent: number;
  readonly descent: number;
}
interface Section {
  readonly lines: readonly Line[];
  /** Whether all of it is text in one format. */
  readonly plain: boolean;
}

/** Paint the header and the footer of a page (ECMA-376 §18.3.1.46). A header begins at
 *  its distance from the top of the paper and goes down, and the last line of a footer
 *  ends at its distance from the bottom; neither moves the cells. As in Excel, a line
 *  breaks at the full width between the sides, so that long sections run over each
 *  other.
 *
 *  Preliminary: a picture stands on the base line like a character, and a line with one
 *  does not break. Right-to-left text is ordered on each side of a picture alone.
 *
 *  @param ctx measures CSS px from the corner of the paper. The caller has bound the
 *  fonts of the canvas (bindXlsxCanvasFonts).
 *  @param page counted from 0 in the plan */
export function paintHeaderFooter(
  ctx: CanvasRenderingContext2D, settings: PrintSettings, plan: PrintPlan, page: number,
  { facts, sheetOfPaper, font, pictures, images, cjkFallback }: HeaderFooterPaint,
): void {
  const { headerFooter, pageMargins } = settings;
  if (!headerFooter) return;
  const { __themeColors: themeColors } = headerFooterResources(headerFooter);
  const px = (dots: number): number => (dots * PX_PER_INCH) / DOTS_PER_INCH;
  const aligned = headerFooter.alignWithMargins !== false;
  const left = aligned ? px(plan.margins.left) : UNALIGNED_SIDE;
  const right = px(plan.paper.width) - (aligned ? px(plan.margins.right) : UNALIGNED_SIDE);
  const top = (pageMargins?.header ?? DEFAULT_DISTANCE) * PX_PER_INCH;
  const paperBottom = px(plan.paper.height);
  const bottom = paperBottom - (pageMargins?.footer ?? DEFAULT_DISTANCE) * PX_PER_INCH - BELOW_FOOTER;
  const scale = headerFooter.scaleWithDoc === false ? 1 : plan.scale / 100;
  const base: CellFont = { bold: false, italic: false, underline: false, strike: false, color: null, ...font };
  const { header, footer, pages } = headerFooterOfPage(headerFooter, page, sheetOfPaper);
  ctx.save();
  for (const [text, kind] of [[header, 'H'], [footer, 'F']] as const) {
    if (!text) continue;
    const sections = headerFooterSections(text, facts, { font, themeColors });
    for (const side of SIDES) {
      const picture = pictures?.get(`${side.charAt(0).toUpperCase()}${kind}${pages}`);
      const { lines, plain } = layOut(ctx, sections[side], picture, base, scale, right - left, cjkFallback);
      const inset = plain && lines.length === 1 ? INSET : 0;
      let y = kind === 'H'
        ? top + (plain ? INSET : 0)
        : bottom - lines.reduce((sum, line) => sum + line.ascent + line.descent, 0);
      for (const line of lines) {
        const width = line.pieces.reduce((sum, piece) => sum + piece.width, 0);
        const x = { left: left + inset, center: (left + right - width) / 2, right: right - inset - width }[side];
        // A hostile text has any number of lines.
        if (y < paperBottom && y + line.ascent + line.descent > 0) {
          paintLine(ctx, line, x, y + line.ascent, scale, images, cjkFallback);
        }
        y += line.ascent + line.descent;
      }
    }
  }
  ctx.restore();
}

/** The lines of a section, none wider than `width` if the text can break. */
function layOut(
  ctx: CanvasRenderingContext2D, runs: readonly SectionRun[], picture: HeaderFooterPicture | undefined,
  base: CellFont, scale: number, width: number, cjkFallback: CjkLang | undefined,
): Section {
  const lines: Line[] = [];
  /** The runs of the line that the text has reached. */
  let own: SectionRun[] = [];
  let last = base;
  const endLine = (): void => {
    lines.push(...layOutLine(own));
    own = [];
  };
  const box = (font: CellFont, text: string): { ascent: number; descent: number } => {
    ctx.font = buildFont(ctx, { ...font, vertAlign: undefined }, scale, cjkFallback, text);
    const { fontBoundingBoxAscent, fontBoundingBoxDescent } = ctx.measureText('');
    return { ascent: fontBoundingBoxAscent + LINE_GAP / 2, descent: fontBoundingBoxDescent + LINE_GAP / 2 };
  };
  const line = (pieces: readonly Piece[]): Line => {
    // An empty line is as high as the font in force.
    const boxes = pieces.length === 0 ? [box(last, '')] : pieces.flatMap((piece) => 'picture' in piece
      ? { ascent: piece.height, descent: 0 } : piece.segments.map(({ font, text }) => box(font, text)));
    const most = (of: readonly number[]): number => of.reduce((a, b) => Math.max(a, b), 0);
    return { pieces, ascent: most(boxes.map(({ ascent }) => ascent)), descent: most(boxes.map(({ descent }) => descent)) };
  };
  const text = (segments: Segments, bidi: Bidi): Piece =>
    ({ segments, bidi, width: segments.reduce((sum, segment) => sum + segment.width, 0) });
  const layOutText = (texts: readonly Run[]): { runs: Run[]; piece: Piece } => {
    const painted = symbolRichRuns(ctx, [...texts], base, scale, cjkFallback) ?? [...texts];
    const bidi = resolveCellBidi(undefined, painted.map((run) => run.text).join(''));
    return { runs: painted, piece: text(richRunSegments(ctx, painted, base, scale, cjkFallback), bidi) };
  };
  const layOutLine = (all: readonly SectionRun[]): Line[] => {
    const pieces: Piece[] = [];
    let from = 0;
    all.forEach((run, index) => {
      if (!run.picture) return;
      if (index > from) pieces.push(layOutText(all.slice(from, index)).piece);
      pieces.push({
        picture: picture!, height: picture!.heightPt * PX_PER_POINT * scale, width: picture!.widthPt * PX_PER_POINT * scale,
      });
      from = index + 1;
    });
    if (from === all.length) return [line(pieces)];
    const { runs: rest, piece } = layOutText(all.slice(from));
    if (from > 0 || piece.width <= width || !('segments' in piece)) return [line([...pieces, piece])];
    return brokenLines(rest, width, (some) => richRunSegments(ctx, some, base, scale, cjkFallback)
      .reduce((sum, segment) => sum + segment.width, 0))
      .map((own) => line([text(richRunSegments(ctx, own, base, scale, cjkFallback), piece.bidi)]));
  };
  ctx.textBaseline = 'alphabetic';
  const formats = new Set<string>();
  let pictured = false;
  for (const run of runs) {
    if (run.picture) {
      if (!picture) continue;
      pictured = true;
      own.push(run);
      continue;
    }
    last = applyRunFont(base, run);
    formats.add(JSON.stringify(last));
    withoutControls(run.text).split('\n').forEach((part, index) => {
      if (index > 0) endLine();
      if (part) own.push({ ...run, text: part });
    });
  }
  if (formats.size > 0 || pictured) endLine();
  return { lines, plain: !pictured && formats.size === 1 };
}

/** Breaks runs into lines that are no wider than `width`, where a break is possible. The
 *  blanks at a break go. */
function brokenLines(runs: readonly Run[], width: number, measure: (runs: readonly Run[]) => number): Run[][] {
  const text = runs.map((run) => run.text).join('');
  const offsets = [...breakOffsets(text), text.length];
  let index = 0;
  let start = 0;
  /** The runs from one offset to another. The offsets only grow. */
  const part = (from: number, to: number): Run[] => {
    const parts: Run[] = [];
    while (from < to) {
      const run = runs[index];
      if (from >= start + run.text.length) {
        start += run.text.length;
        index += 1;
        continue;
      }
      const end = Math.min(to, start + run.text.length);
      parts.push({ ...run, text: run.text.slice(from - start, end - start) });
      from = end;
    }
    return parts;
  };
  const lines: Run[][] = [];
  let line: Run[] = [];
  let blanks: Run[] = [];
  let used = 0;
  let from = 0;
  for (const to of offsets) {
    const ink = from + text.slice(from, to).trimEnd().length;
    const word = part(from, ink);
    const room = measure(word);
    const gap = measure(blanks);
    if (line.length > 0 && used + gap + room > width) {
      lines.push(line);
      [line, used] = [[], 0];
    } else {
      line = line.concat(blanks);
      used += gap;
    }
    line = line.concat(word);
    used += room;
    blanks = part(ink, to);
    from = to;
  }
  lines.push(line);
  // The words of one run in one piece again, as they are shaped and read together.
  return lines.map((words) => words.reduce<Run[]>((joined, run) => {
    const last = joined[joined.length - 1];
    if (last && last.font === run.font && isSymbol(last) === isSymbol(run)) last.text += run.text;
    else joined.push({ ...run });
    return joined;
  }, []));
}

const isSymbol = (run: Run): boolean => (run as { symbolUnicode?: true }).symbolUnicode === true;

function paintLine(
  ctx: CanvasRenderingContext2D, line: Line, x: number, baseline: number, scale: number,
  images: HeaderFooterPaint['images'], cjkFallback: CjkLang | undefined,
): void {
  for (const piece of line.pieces) {
    if ('picture' in piece) {
      const image = images?.get(headerFooterPictureKey(piece.picture));
      if (image) drawImageCropped(ctx, image, piece.picture.srcRect, x, baseline - piece.height, piece.width, piece.height);
    } else {
      drawResolvedRichLine(ctx, piece.segments, x, baseline, 'alphabetic', scale, DPR, piece.bidi, cjkFallback);
    }
    x += piece.width;
  }
}
