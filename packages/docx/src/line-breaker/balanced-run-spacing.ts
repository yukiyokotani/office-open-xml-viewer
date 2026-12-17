import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import {
  WORD_BALANCED_RUN_SPACING_KANA_PROBE,
  wordBalancedRunSpacingClass,
  wordBalancedRunSpacingEmWide,
} from '../layout/line-compatibility.js';
import type { TextLayoutService, TextShapeRequest, TextShapeSpan } from '../layout/text.js';
import type { LineLayoutEnvironment } from './model.js';

/** A piece of run text whose characters all take the authored §17.3.2.35
 * spacing `factor` times (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH). */
export interface BalancedRunSpacingPart {
  readonly text: string;
  readonly factor: 1 | 2;
}

type Measurement = Readonly<{
  service: Pick<TextLayoutService, 'shape' | 'routeAdvancePt'>;
  /** The request the text is shaped with (its faces, size and languages). */
  request: () => Readonly<TextShapeRequest>;
}>;

/**
 * Whether lines run in the physical horizontal direction, unrotated: no
 * vertical section (tbRl, or btLr turned wholesale) and no quarter-turned
 * frame, upright or rotated. WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH was
 * measured in such lines only, so both its doubled spacing and its automatic
 * gap apply there alone.
 */
export function balancedRunSpacingFlows(
  environment: Pick<LineLayoutEnvironment, 'verticalCJK' | 'verticalFrameLines'>
    & Readonly<{ verticalPageFrame?: boolean }>,
): boolean {
  return environment.verticalCJK !== true && environment.verticalFrameLines === undefined
    && environment.verticalPageFrame !== true;
}

/** Whether the face drawing through `span`'s route sets `text` one em wide
 * and sets every JIS kana one em wide. Both are measured through that route
 * itself (never through a request slot, which may select another face), as
 * glyph advances without spacing or kerning; the service keeps them in its
 * bounded measurement cache, so each distinct grapheme and face is measured
 * once. A face's kana are never wider than its em (they sit in the full-width
 * cell; proportional faces only narrow them), so the probe is one em per kana
 * exactly when every kana is. */
function emGlyphInEmKanaFace(
  service: Pick<TextLayoutService, 'routeAdvancePt'>,
  span: Readonly<TextShapeSpan>,
  text: string,
  fontSizePt: number,
): boolean {
  if (!service.routeAdvancePt) return false;
  const measure = (probe: string) => service.routeAdvancePt!({
    text: probe, fontRoute: span.fontRoute, fontSizePt, weight: span.font.weight, style: span.font.style,
  });
  return wordBalancedRunSpacingEmWide(measure(text), fontSizePt)
    && wordBalancedRunSpacingEmWide(
      measure(WORD_BALANCED_RUN_SPACING_KANA_PROBE) / WORD_BALANCED_RUN_SPACING_KANA_PROBE.length,
      fontSizePt,
    );
}

/**
 * Split `text` where WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH changes how many
 * times its characters take the run spacing. Grapheme clusters are never
 * cut: a cluster takes the factor of its first code point. Host shaping runs
 * only when the text holds a character whose factor depends on its face and
 * glyph (`em-glyph`): once for the text, to learn the face drawing each
 * character, then once per distinct grapheme and face for their advances.
 */
export function balancedRunSpacingParts(
  text: string,
  measurement: Measurement | undefined,
): readonly BalancedRunSpacingPart[] {
  const bounds = [0, ...graphemeClusterOffsets(text), text.length]
    .filter((offset, index, all) => index === 0 || offset > all[index - 1]!);
  const classes = bounds.slice(0, -1).map((start) => wordBalancedRunSpacingClass(text.codePointAt(start)!));
  if (!classes.some((kind) => kind !== 'single')) return [{ text, factor: 1 }];
  let emGlyphDouble: ((start: number, end: number) => boolean) | undefined;
  if (classes.includes('em-glyph') && measurement) {
    const request = measurement.request();
    // The spans say which face (route) draws each character in this text;
    // no per-cluster geometry is needed, so the shape is linear in the text.
    const { spans } = measurement.service.shape({ ...request, measure: true, clusterGeometry: false });
    // Graphemes are visited in order: walk the spans with them.
    let spanIndex = 0;
    emGlyphDouble = (start, end) => {
      while (spanIndex < spans.length && spans[spanIndex]!.end <= start) spanIndex += 1;
      const span = spans[spanIndex];
      return span !== undefined && span.start <= start && end <= span.end
        && emGlyphInEmKanaFace(measurement.service, span, text.slice(start, end), request.fontSizePt);
    };
  }
  const parts: { text: string; factor: 1 | 2 }[] = [];
  for (let index = 0; index < classes.length; index += 1) {
    const start = bounds[index]!;
    const end = bounds[index + 1]!;
    const kind = classes[index]!;
    const factor: 1 | 2 = kind === 'double' || (kind === 'em-glyph' && emGlyphDouble?.(start, end) === true)
      ? 2 : 1;
    const last = parts.at(-1);
    if (last?.factor === factor) last.text += text.slice(start, end);
    else parts.push({ text: text.slice(start, end), factor });
  }
  return parts;
}
