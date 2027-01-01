import type { RetainedTextEffects } from '../layout/types.js';
import type { CanvasPaintContext } from './types.js';

/** Paints a run's glyphs once at (`shiftXPt`, `shiftYPt`) from their retained
 * origins in the current fill colour, or stroked when `stroke` is set.
 * `tint` is the share towards white of the fill colour set for the pass
 * (absent: the glyph colour itself), for a pass that draws glyphs of
 * several colours and sets each itself ({@link towardsWhite}). */
export type TextEffectPass = (shiftXPt: number, shiftYPt: number, stroke: boolean, tint?: number) => void;

/** `color` carried `share` of the way towards white, or `color` itself when
 * the canvas does not report it as an opaque sRGB colour. */
export function towardsWhite(context: CanvasPaintContext, color: string, share: number): string {
  const { ctx } = context;
  ctx.fillStyle = color;
  // The canvas serializes an opaque colour as #rrggbb, whatever its source
  // syntax (a caller's default text colour may be any CSS colour).
  const normalized = String(ctx.fillStyle);
  const match = /^#([0-9a-f]{6})$/iu.exec(normalized);
  if (!match) return color;
  const value = Number.parseInt(match[1]!, 16);
  const channel = (shift: number): string => {
    const c = (value >> shift) & 0xff;
    return Math.round(c + (255 - c) * share).toString(16).padStart(2, '0');
  };
  return `#${channel(16)}${channel(8)}${channel(0)}`;
}

/** The retained run effects (`word-run-text-effects`), painted as `pass`
 * copies back to front. `color` is the run's resolved glyph colour; the fill
 * colour is left at it. */
export function paintTextEffects(
  effects: RetainedTextEffects,
  color: string,
  context: CanvasPaintContext,
  pass: TextEffectPass,
): void {
  const { ctx } = context;
  if (effects.relief) {
    const light = towardsWhite(context, color, effects.relief.tint);
    const step = effects.relief.kind === 'emboss' ? -effects.relief.stepPt : effects.relief.stepPt;
    if (effects.relief.kind === 'emboss') {
      ctx.fillStyle = light;
      pass(0, 0, false, effects.relief.tint);
      ctx.fillStyle = color;
      pass(2 * step, 2 * step, false);
    } else {
      ctx.fillStyle = color;
      pass(2 * step, 2 * step, false);
      ctx.fillStyle = light;
      pass(0, 0, false, effects.relief.tint);
      ctx.fillStyle = color;
    }
    pass(step, step, false);
    return;
  }
  if (effects.shadow) {
    ctx.fillStyle = towardsWhite(context, color, effects.shadow.tint);
    pass(effects.shadow.offset.xPt, effects.shadow.offset.yPt, false, effects.shadow.tint);
    ctx.fillStyle = color;
  }
  if (effects.outlineWidthPt === undefined) {
    pass(0, 0, false);
    return;
  }
  const previous = { strokeStyle: ctx.strokeStyle, lineWidth: ctx.lineWidth, lineJoin: ctx.lineJoin };
  ctx.strokeStyle = color;
  // §17.3.2.23 draws the outline "one pixel wide": never thinner than one
  // device pixel, as other hairlines (oneDevicePixelCssWidth).
  ctx.lineWidth = Math.max(effects.outlineWidthPt, 1 / (context.dpr * context.scale));
  ctx.lineJoin = 'round';
  pass(0, 0, true);
  ctx.strokeStyle = previous.strokeStyle;
  ctx.lineWidth = previous.lineWidth;
  ctx.lineJoin = previous.lineJoin;
}
