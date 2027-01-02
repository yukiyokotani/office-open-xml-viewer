/** The laid-out text of a paragraph, as layout produces it and the text painters read it. */
import type { Fill } from '../types';
import type { MathNode, HyperlinkTarget } from '@silurus/ooxml-core';
import type { MathRender } from './math.js';
import type { PowerPointFaceMetrics } from '../powerpoint-line-metrics.js';

export type LayoutSegment = {
  text: string;
  font: string;
  /** Inline DrawingML TAB, classified UAX#9 S during visual ordering (#916). */
  isTab?: true;
  /** PowerPoint's line metrics for this segment's face (see
   * powerPointFaceMetrics); undefined when the face is not resolvable. */
  lineMetric?: PowerPointFaceMetrics;
  /** Metrics of the run's latin face. PowerPoint sizes a line by the run's
   * latin face even when an East Asian segment draws none of its glyphs
   * (#1610 powerpoint-line-supplement-3); null when unresolved. */
  lineMetricLatin?: PowerPointFaceMetrics | null;
  /** Of a symbol: the metric of its run's latin face, which only the
   *  paragraph mark after it takes. */
  lineMetricMark?: PowerPointFaceMetrics;
  /** The authored face that draws this segment's glyphs (latin, ea, cs or
   * symbol slot after theme resolution). */
  faceFamily?: string;
  /** The run's latin face: it sizes a stacked column even where an East Asian
   * segment draws none of its glyphs, as it sizes a horizontal line (#1610). */
  faceFamilyLatin?: string;
  /** The Canvas font of the run's latin face, whose measured box sizes that
   * stacked column (stacked-text.ts). */
  fontLatin?: string;
  /** The face of an a:br or endParaRPr mark (text ''), kept so the mark can be
   * re-sized to the run it follows (see `layoutParagraph`). */
  markFace?: { family: string; bold: boolean; italic: boolean };
  /** Baseline displacement of this segment under pPr@fontAlgn t / ctr / b,
   * relative to the line's `metricAscent` (powerPointFontAlgnOffset). */
  fontAlgnOffsetPx?: number;
  /** Reading-frame gap resolved against a:tabLst immediately before paint. */
  tabWidthPx?: number;
  sizePx: number;
  /**
   * Actual glyph size used for paint and width measurement. PowerPoint renders
   * any non-zero DrawingML baseline run at about 65% of its authored size while
   * retaining `sizePx` for line height and baseline displacement.
   */
  drawSizePx?: number;
  color: string;
  patternFill?: Extract<Fill, { fillType: 'pattern' }>;
  gradientFill?: Extract<Fill, { fillType: 'gradient' }>;
  noFill?: boolean;
  underline: boolean;
  /** OOXML rPr @u value when not the default "sng": "dbl"/"dotted"/"wavy"/etc. */
  underlineStyle?: string;
  /** rgba() colour for the underline when uFill overrides the text colour. */
  underlineColor?: string;
  /** Explicit rPr > uFill; otherwise the underline follows the glyph paint. */
  underlineFill?: Fill;
  underlineLine?: import('@silurus/ooxml-core').TextOutline;
  underlineLineNoFill?: boolean;
  strikethrough: boolean;
  /** Two parallel strike lines (rPr strike="dblStrike"). */
  strikeDouble?: boolean;
  /** Extra inter-character spacing in px (already scaled). */
  letterSpacingPx?: number;
  /** Internal identity of the authored run. */
  sourceRunId?: number;
  /** Cascaded `rPr@lang` of the authored run; selects kinsoku across seams. */
  lang?: string;
  /** One or two digits standing upright in vertical table text: the ascent and
   * descent of their font, whose sum is their advance along the line. */
  uprightDigits?: { ascent: number; descent: number };
  /** The rPr@spc that follows the text segment before this text or equation. */
  leadingLetterSpacingPx?: number;
  baseline?: number;
  /** Run-level glyph drop shadow (rPr > effectLst > outerShdw). */
  shadow?: import('@silurus/ooxml-core').Shadow;
  /** Run-level mirrored glyph reflection (rPr > effectLst > reflection). */
  reflection?: import('@silurus/ooxml-core').Reflection;
  /** Run-level glyph outline (rPr > a:ln). Width in EMU; renderer scales. */
  outline?: import('@silurus/ooxml-core').TextOutline;
  /**
   * Run-level text highlight (rPr > a:highlight, ECMA-376 §21.1.2.3.4) as an
   * rgba() string. Renderer fills a background box behind the glyphs.
   */
  highlight?: string;
  /**
   * Resolved hyperlink target for this segment's run (IX1). Carried so the
   * onTextRun callback can attach it to the overlay span. Does not affect glyph
   * drawing (colour + underline already handled via `color`/`underline`).
   */
  hyperlink?: HyperlinkTarget;
  /**
   * Present when this segment is an OMML equation drawn as an image instead of
   * text (`text` is then ""). Box metrics are in px at the current scale.
   */
  math?: {
    nodes: MathNode[];
    /** The converted equation; absent when `unavailable` or without an engine. */
    render?: MathRender;
    display: boolean;
    /** `m:jc` of the display equation. */
    jc?: string;
    /** Not the first equation of its `m:oMathPara`. */
    continues?: boolean;
    width: number;
    ascent: number;
    descent: number;
    fallbackText?: string;
    unavailable?: boolean;
  };
};

export interface LayoutLine {
  segments: LayoutSegment[];
  /** ECMA-376 §21.1.2.2.1 — this line is terminated by a MANUAL line break
   *  (`<a:br>`). In a `just` paragraph it is the end of a logical line and is
   *  left-aligned, not stretched — like the paragraph's last line (§20.1.10.59).
   *  `dist`/`thaiDist` still fill every line, including these. */
  endsWithBreak?: boolean;
  /** The text goes on in the next line, and the spaces that wrapping dropped
   *  after this one (DrawingMlBrokenLine). */
  continues?: true;
  droppedSpaces?: string;
  /** The a:br / endParaRPr marks that size this line with text (see
   * `followingMark`). They take part in the line metrics only: they draw
   * nothing and are not layout pieces. */
  metricMarks?: LayoutSegment[];
}
