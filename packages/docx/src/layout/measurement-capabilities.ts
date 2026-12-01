import type { WritingMode } from './types.js';

/** Canvas capabilities that retained layout may use synchronously.
 *
 * Vertical OpenType feature probing is deliberately excluded: it needs the
 * backing DOM canvas and is injected separately as a document-scoped service.
 */
export interface MeasurementTextContext {
  /** Optional: unknown structural contexts do not opt into directed acquisition. */
  direction?: CanvasDirection;
  textAlign?: CanvasTextAlign;
  font: string;
  letterSpacing: string;
  fontKerning: CanvasFontKerning;
  /** Canvas `lang`, present only where the engine supports it. */
  lang?: string;
  measureText(text: string): TextMetrics;
  /** Put back a `font` read from this context before (save/restore around a
   * measurement). Where absent, callers assign `font`. A reference-advance
   * view restores without planning a shorthand it never planned
   * (core reference-advances.ts restoreFont). */
  restoreFont?(font: string): void;
}

/** Document-scoped vertical glyph measurement bound to the same concrete
 * context as {@link MeasurementTextContext}, without exposing its canvas or
 * paint methods to acquisition. Calls are synchronous because the underlying
 * OpenType feature probe mutates and restores font state in one stack frame. */
export interface VerticalGlyphMeasurementService {
  readonly fingerprint: string;
  /** `lang`: the route language the text is measured in
   * (CanvasFontRoute.lang), passed to the `vert` probe; none for untagged. */
  measureRunInkExtra(text: string, lang?: string): number;
  planRun(input: Readonly<{
    text: string;
    font: string;
    fontKerning: CanvasFontKerning;
    fontSizePt: number;
    letterSpacingPt: number;
    /** Per-scalar grid/fit contribution, independent of run tracking. */
    characterGridDeltaPt?: number;
    charScale: number;
    growTrRotateInk: boolean;
    writingMode: WritingMode;
    /** Language of the route `font` was built from (CanvasFontRoute.lang):
     * a shorthand cannot carry it, so it travels beside the shorthand. */
    lang?: string;
    /** Punctuation compression and width balance of a source range, floored
     * with the cell (WORD_CONDENSED_SPACING_ADVANCE_FLOOR); when supplied,
     * reported advances include it. */
    characterAdjustmentPt?: (start: number, end: number) => number;
  }>): readonly Readonly<{
    range: Readonly<{ start: number; end: number }>;
    text: string;
    orientation: 'upright' | 'rotate' | 'sideways';
    originPt: number;
    advancePt: number;
    drawOffsetPt: Readonly<{ xPt: number; yPt: number }>;
    verticalFeature: boolean;
    blockAxisInkBounds?: Readonly<{ startPt: number; endPt: number }>;
    floored?: true;
    naturalAdvancePt?: number;
  }>[];
}
