import { drawImageCropped, type CjkLang } from '@silurus/ooxml-core';
import type { CellFont, PrintSettings, Run } from '../../types.js';
import { resolveCellBidi } from '../../bidi-line.js';
import { buildFont } from '../../render/cell-fonts.js';
import {
  applyRunFont, drawResolvedRichLine, richRunSegments, symbolRichRuns, withoutControls,
} from '../../render/cell-text.js';
import {
  headerFooterPictureKey, headerFooterResources, type HeaderFooterPicture,
} from './header-footer-pictures.js';
import {
  headerFooterOfPage, headerFooterSections, type HeaderFooterOptions, type PageFacts, type SectionRun, type Side,
} from './header-footer.js';
import { DOTS_PER_INCH } from './paper.js';
import type { PrintPlan } from './print-plan.js';

const PX_PER_INCH = 96;
const PX_PER_POINT = 96 / 72;
const DPR = DOTS_PER_INCH / PX_PER_INCH;
const DEFAULT_DISTANCE = 0.3;
const SIDES: readonly Side[] = ['left', 'center', 'right'];

export interface HeaderFooterPaint {
  readonly facts: PageFacts;
  readonly font: HeaderFooterOptions['font'];
  /** Decoded pictures by {@link headerFooterPictureKey}. One that is missing leaves
   *  its room empty. */
  readonly images?: ReadonlyMap<string, CanvasImageSource | null>;
  readonly cjkFallback?: CjkLang;
}

type Segments = ReturnType<typeof richRunSegments>;
type Piece = { readonly width: number } & (
  { readonly segments: Segments } | { readonly picture: HeaderFooterPicture; readonly height: number });
interface Line {
  readonly pieces: Piece[];
  /** Above and below the base line, which all texts and pictures of a line share. */
  ascent: number;
  descent: number;
}

/** Paint the header and the footer of a page (ECMA-376 §18.3.1.46). A header begins at
 *  its distance from the top of the paper, and the last line of a footer ends at its
 *  distance from the bottom. Lines break only where the text does, and sections that
 *  are too long run over each other.
 *
 *  Preliminary: a line is as high as its largest font, whose line gap does not count,
 *  and a picture stands on the base line like a character. Right-to-left text is
 *  ordered on each side of a picture alone.
 *
 *  @param ctx measures CSS px from the corner of the paper. The caller has bound the
 *  fonts of the canvas (bindXlsxCanvasFonts).
 *  @param page counted from 0 in the plan */
export function paintHeaderFooter(
  ctx: CanvasRenderingContext2D, settings: PrintSettings, plan: PrintPlan, page: number,
  { facts, font, images, cjkFallback }: HeaderFooterPaint,
): void {
  const { headerFooter, pageMargins } = settings;
  if (!headerFooter) return;
  const { __themeColors: themeColors, __pictures: pictures } = headerFooterResources(headerFooter);
  const px = (dots: number): number => (dots * PX_PER_INCH) / DOTS_PER_INCH;
  const aligned = headerFooter.alignWithMargins !== false;
  const left = aligned ? px(plan.margins.left) : 0;
  const right = px(plan.paper.width) - (aligned ? px(plan.margins.right) : 0);
  const top = (pageMargins?.header ?? DEFAULT_DISTANCE) * PX_PER_INCH;
  const bottom = px(plan.paper.height) - (pageMargins?.footer ?? DEFAULT_DISTANCE) * PX_PER_INCH;
  const scale = headerFooter.scaleWithDoc === false ? 1 : plan.scale / 100;
  const base: CellFont = { bold: false, italic: false, underline: false, strike: false, color: null, ...font };
  const { header, footer, pages } = headerFooterOfPage(headerFooter, page, facts.page);
  ctx.save();
  for (const [text, kind] of [[header, 'H'], [footer, 'F']] as const) {
    if (!text) continue;
    const sections = headerFooterSections(text, facts, { font, themeColors });
    for (const side of SIDES) {
      const picture = pictures?.[`${side.charAt(0).toUpperCase()}${kind}${pages}`];
      const lines = layOut(ctx, sections[side], picture, base, scale, cjkFallback);
      let y = kind === 'H' ? top : bottom - lines.reduce((sum, line) => sum + line.ascent + line.descent, 0);
      for (const line of lines) {
        const free = right - left - line.pieces.reduce((sum, piece) => sum + piece.width, 0);
        paintLine(ctx, line, left + free * { left: 0, center: 0.5, right: 1 }[side], y + line.ascent, scale, images, cjkFallback);
        y += line.ascent + line.descent;
      }
    }
  }
  ctx.restore();
}

/** The lines of a section. An empty line is as high as the font in force. */
function layOut(
  ctx: CanvasRenderingContext2D, runs: readonly SectionRun[], picture: HeaderFooterPicture | undefined,
  base: CellFont, scale: number, cjkFallback: CjkLang | undefined,
): Line[] {
  const lines: Line[] = [];
  let line: Line = { pieces: [], ascent: 0, descent: 0 };
  /** Height of the font in force, which only a line left empty takes. */
  let empty = { ascent: 0, descent: 0 };
  let texts: Run[] = [];
  const endLine = (): void => {
    endText();
    lines.push(line.pieces.length > 0 ? line : { ...line, ...empty });
    line = { pieces: [], ascent: 0, descent: 0 };
  };
  const endText = (): void => {
    const segments = richRunSegments(ctx, symbolRichRuns(ctx, texts, base, scale, cjkFallback) ?? texts, base, scale, cjkFallback);
    if (segments.length > 0) line.pieces.push({ segments, width: segments.reduce((sum, { width }) => sum + width, 0) });
    texts = [];
  };
  ctx.textBaseline = 'alphabetic';
  for (const run of runs) {
    if (run.picture) {
      if (!picture) continue;
      endText();
      const height = picture.heightPt * PX_PER_POINT * scale;
      line.pieces.push({ picture, height, width: picture.widthPt * PX_PER_POINT * scale });
      line.ascent = Math.max(line.ascent, height);
      continue;
    }
    ctx.font = buildFont(ctx, { ...applyRunFont(base, run), vertAlign: undefined }, scale, cjkFallback, run.text);
    const { fontBoundingBoxAscent, fontBoundingBoxDescent } = ctx.measureText('');
    empty = { ascent: fontBoundingBoxAscent, descent: fontBoundingBoxDescent };
    withoutControls(run.text).split('\n').forEach((text, index) => {
      if (index > 0) endLine();
      if (!text) return;
      texts.push({ ...run, text });
      line.ascent = Math.max(line.ascent, fontBoundingBoxAscent);
      line.descent = Math.max(line.descent, fontBoundingBoxDescent);
    });
  }
  if (runs.length > 0) endLine();
  return lines;
}

function paintLine(
  ctx: CanvasRenderingContext2D, line: Line, x: number, baseline: number, scale: number,
  images: HeaderFooterPaint['images'], cjkFallback: CjkLang | undefined,
): void {
  for (const piece of line.pieces) {
    if ('picture' in piece) {
      const image = images?.get(headerFooterPictureKey(piece.picture));
      if (image) drawImageCropped(ctx, image, piece.picture.srcRect, x, baseline - piece.height, piece.width, piece.height);
    } else {
      const bidi = resolveCellBidi(undefined, piece.segments.map(({ text }) => text).join(''));
      drawResolvedRichLine(ctx, piece.segments, x, baseline, 'alphabetic', scale, DPR, bidi, cjkFallback);
    }
    x += piece.width;
  }
}
