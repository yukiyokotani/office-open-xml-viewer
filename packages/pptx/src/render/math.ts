/** OMML equations of a slide: preparation, cache and painting. */
import type { Slide, SlideElement, TextBody } from '../types';
import {
  mathToMathML, rasterizeMathSvg, cachedTintedMathRaster, drawMathRaster, isOoxmlDecodedImageLimitError,
  OoxmlResourceLimitError, paintOptionalImagePlaceholder, type MathNode, type MathRenderer,
  type RasterizedMathSvg,
} from '@silurus/ooxml-core';
import { isUnsupportedBlipEffectError } from './image-fill.js';
import type { LayoutSegment } from './text-model.js';

// ── Math (OMML) rendering ──────────────────────────────────────────────────
// Equations are converted to SVG by MathJax once, cached by the engine that
// converts them and their MathNode[] reference (stable from parse through
// render), then drawn as images inline.
// Mirrors the docx renderer's pipeline so the typesetting is identical.
export interface MathRender {
  /** The equation rasterized as opaque black glyphs on transparent. */
  raster: RasterizedMathSvg;
  /** baseline-relative extents in em (1em = the equation's font size in px). */
  widthEm: number;
  ascentEm: number;
  descentEm: number;
  /** Per-colour tinted copies (the black `img` recoloured via source-in). */
  tinted: Map<string, CanvasImageSource>;
}
/** What one engine made of the equations given to it. A slide model can be
 *  rendered with one engine, another or none, also at the same time. */
interface PreparedMath {
  readonly renders: WeakMap<MathNode[], MathRender>;
  readonly failed: WeakSet<MathNode[]>;
}
const preparedByEngine = new WeakMap<MathRenderer, PreparedMath>();

export function preparedMath(math: MathRenderer): PreparedMath {
  let prepared = preparedByEngine.get(math);
  if (!prepared) preparedByEngine.set(math, prepared = { renders: new WeakMap(), failed: new WeakSet() });
  return prepared;
}

/** All currently supported text-bearing slide elements, including table cells. */
export function* elementTextBodies(element: SlideElement): Generator<TextBody> {
  if (element.type === 'shape' && element.textBody) yield element.textBody;
  else if (element.type === 'table') {
    for (const row of element.rows) for (const cell of row.cells) {
      if (cell.textBody) yield cell.textBody;
    }
  }
}

/** Gather every math run reachable from a slide's shapes and table cells. */
function collectSlideMathRuns(slide: Slide): { nodes: MathNode[]; display: boolean }[] {
  const found: { nodes: MathNode[]; display: boolean }[] = [];
  for (const element of slide.elements) for (const body of elementTextBodies(element)) {
    for (const para of body.paragraphs) for (const run of para.runs) {
      if (run.type === 'math') found.push({ nodes: run.nodes, display: run.display });
    }
  }
  return found;
}

/**
 * Pre-render every equation on the slide to an image (async), so the
 * synchronous layout/draw passes can place them by reading cached extents.
 * Conversion failures retain their authored fallback or a visible diagnostic.
 * An absent optional engine remains an explicit caller opt-out.
 */
export async function prepareSlideMath(slide: Slide, math: MathRenderer): Promise<void> {
  const runs = collectSlideMathRuns(slide);
  if (runs.length === 0) return;
  const { renders, failed } = preparedMath(math);
  try { await math.loadMathJax(); }
  catch (error) {
    if (error instanceof OoxmlResourceLimitError || isOoxmlDecodedImageLimitError(error)) throw error;
    for (const r of runs) if (!renders.has(r.nodes)) failed.add(r.nodes);
    return;
  }
  // Equal equations of a slide share one conversion and one picture.
  const equal = new Map<string, MathRender>();
  for (const r of runs) {
    if (renders.has(r.nodes)) continue;
    try {
      const mathml = mathToMathML(r.nodes, r.display);
      const known = equal.get(mathml);
      if (known) {
        failed.delete(r.nodes);
        renders.set(r.nodes, known);
        continue;
      }
      const out = await math.mathMLToSvg(mathml);
      const raster = await rasterizeMathSvg(out, '#000000');
      failed.delete(r.nodes);
      const render: MathRender = {
        raster,
        widthEm: out.widthEm,
        ascentEm: out.ascentEm,
        descentEm: out.descentEm,
        tinted: new Map(),
      };
      renders.set(r.nodes, render);
      equal.set(mathml, render);
    } catch (error) {
      // Resource governance is fail-closed; only conversion failures select
      // an authored preview or the unavailable-equation diagnostic.
      if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error)) throw error;
      failed.add(r.nodes);
    }
  }
}

/** Reuse the unavailable-content painter for a failed equation with no MCE
 * preview. This is library failure policy, not a substitute Office equation. */
export function paintEquation(ctx: CanvasRenderingContext2D, style: LayoutSegment, x: number, y: number) {
  const equation = style.math!;
  const { render } = equation;
  const height = equation.ascent + equation.descent;
  if (!(equation.width > 0 && height > 0)) return;
  if (render) drawMathRaster(ctx, cachedTintedMathRaster(render, style.color), x, y, equation.width, height);
  else if (equation.fallbackText) {
    ctx.font = style.font;
    ctx.fillStyle = style.color;
    const baseline = ctx.textBaseline;
    const align = ctx.textAlign;
    ctx.textBaseline = 'top'; ctx.textAlign = 'left';
    ctx.fillText(equation.fallbackText, x, y);
    ctx.textBaseline = baseline; ctx.textAlign = align;
  } else if (equation.unavailable) {
    paintOptionalImagePlaceholder(ctx, 'equation', { x, y, width: equation.width, height });
  }
}
