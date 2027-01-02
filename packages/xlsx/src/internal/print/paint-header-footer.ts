import type { CjkLang } from '@silurus/ooxml-core';
import type { CellFont, PrintSettings } from '../../types.js';
import { drawWrappedRichText } from '../../render/cell-text.js';
import {
  headerFooterOfPage, headerFooterSections, type HeaderFooterOptions, type PageFacts, type Side,
} from './header-footer.js';
import { DOTS_PER_INCH } from './paper.js';
import type { PrintPlan } from './print-plan.js';

const PX_PER_INCH = 96;
const DEFAULT_DISTANCE = 0.3;
const SIDES: readonly Side[] = ['left', 'center', 'right'];

/** Paint the header and the footer of a page (ECMA-376 §18.3.1.46). A header begins at
 *  its distance from the top of the paper, and the last line of a footer ends at its
 *  distance from the bottom. Lines break only where the text does, and sections that
 *  are too long run over each other.
 *
 *  @param ctx measures CSS px from the corner of the paper. The caller has bound the
 *  fonts of the canvas (bindXlsxCanvasFonts).
 *  @param page counted from 0 in the plan */
export function paintHeaderFooter(
  ctx: CanvasRenderingContext2D, settings: PrintSettings, plan: PrintPlan, page: number,
  facts: PageFacts, options: HeaderFooterOptions, cjkFallback?: CjkLang,
): void {
  const { headerFooter, pageMargins } = settings;
  if (!headerFooter) return;
  const px = (dots: number): number => (dots * PX_PER_INCH) / DOTS_PER_INCH;
  const aligned = headerFooter.alignWithMargins !== false;
  const left = aligned ? px(plan.margins.left) : 0;
  const right = px(plan.paper.width) - (aligned ? px(plan.margins.right) : 0);
  const top = (pageMargins?.header ?? DEFAULT_DISTANCE) * PX_PER_INCH;
  const bottom = px(plan.paper.height) - (pageMargins?.footer ?? DEFAULT_DISTANCE) * PX_PER_INCH;
  const scale = headerFooter.scaleWithDoc === false ? 1 : plan.scale / 100;
  const base: CellFont = { bold: false, italic: false, underline: false, strike: false, color: null, ...options.font };
  const { header, footer } = headerFooterOfPage(headerFooter, page, facts.page);
  for (const [text, alignV] of [[header, 'top'], [footer, 'bottom']] as const) {
    if (!text) continue;
    const sections = headerFooterSections(text, facts, options);
    for (const side of SIDES) {
      const runs = sections[side];
      if (runs.length === 0) continue;
      // Each section is a cell across the page that breaks only at its line feeds.
      drawWrappedRichText(ctx, [...runs], base, {
        alignH: side, alignV, cx: left, cy: top, cellW: right - left, cellH: bottom - top,
        leftPad: 0, paddingX: 0, paddingY: 0, lineFeedsOnly: true,
      }, scale, DOTS_PER_INCH / PX_PER_INCH, {}, cjkFallback);
    }
  }
}
