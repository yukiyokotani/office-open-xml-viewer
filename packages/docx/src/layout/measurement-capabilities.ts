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
  /** Save and restore the applied font state around a measurement, where
   * the context offers it (both or neither): a reference-advance view
   * restores the saved plan without a planner lookup
   * (core reference-advances.ts). Elsewhere callers reassign `font`. */
  saveFont?(): object;
  restoreFont?(state: object): void;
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
    /** Turn every character: symbol-font text, whose private-use codes and
     * converted characters are not East Asian text although UAX #50 stands
     * them upright (WORD_VERTICAL_LINE_CENTRED_BOX). */
    turned?: boolean;
    /** The middle of the turned text's line box above its baseline, where
     * another face than the one that paints it sets that box. */
    turnedCenterPt?: number;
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
