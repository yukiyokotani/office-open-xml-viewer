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
  /** The face resolution of the whole text that draws this part, where the
   * text was split: the part is drawn through the same faces. */
  readonly face?: BalancedRunSpacingFace;
}

type Measurement = Readonly<{
  service: Pick<TextLayoutService, 'shape' | 'routeAdvancePt'>;
  /** The request the text is shaped with (its faces, size and languages). */
  request: () => Readonly<TextShapeRequest>;
}>;

/**
 * Whether WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH applies to the lines being
 * laid out: only lines that run in the physical horizontal direction
 * (LineLayoutEnvironment.horizontalLineFlow, the flow of the story actually
 * entered, so a rotated table cell is excluded in its intrinsic measurement
 * too). It was measured in such lines only; its doubled spacing and its
 * automatic gap apply there alone.
 */
export function balancedRunSpacingFlows(
  environment: Pick<LineLayoutEnvironment, 'horizontalLineFlow'>,
): boolean {
  return environment.horizontalLineFlow === true;
}

/** Judges em-glyph characters by the face that draws them. Every advance is
 * measured through that face's own route (never through a request slot,
 * which may select another face), as glyph advances without spacing or
 * kerning; the service keeps them in its bounded measurement cache, and the
 * judge remembers each face and grapheme for one run's text, so a run costs
 * one judgement per distinct grapheme and face. Every kana of the face must
 * be one em wide. */
function emGlyphJudge(
  service: Pick<TextLayoutService, 'routeAdvancePt'>,
  fontSizePt: number,
): (span: Readonly<TextShapeSpan>, grapheme: string) => boolean {
  const routeAdvancePt = service.routeAdvancePt?.bind(service);
  if (!routeAdvancePt) return () => false;
  const faces = new Map<string, boolean>();
  const glyphs = new Map<string, boolean>();
  let lastSpan: Readonly<TextShapeSpan> | undefined;
  let face = '';
  return (span, grapheme) => {
    const { fontRoute, font: { weight, style } } = span;
    if (span !== lastSpan) {
      lastSpan = span;
      face = JSON.stringify([fontRoute.fingerprint, fontRoute.lang ?? null, weight, style]);
    }
    const key = `${face}${grapheme}`;
    const known = glyphs.get(key);
    if (known !== undefined) return known;
    const advancePt = (text: string) => routeAdvancePt({ text, fontRoute, fontSizePt, weight, style });
    let kanaEmWide = faces.get(face);
    if (kanaEmWide === undefined) {
      // The whole probe first: a face with proportional kana fails there
      // with one measurement. Only a face whose kana add up to one em each
      // has every kana measured on its own.
      kanaEmWide = wordBalancedRunSpacingEmWide(
        advancePt(WORD_BALANCED_RUN_SPACING_KANA_PROBE) / WORD_BALANCED_RUN_SPACING_KANA_PROBE.length, fontSizePt)
        && [...WORD_BALANCED_RUN_SPACING_KANA_PROBE].every((kana) => wordBalancedRunSpacingEmWide(advancePt(kana), fontSizePt));
      faces.set(face, kanaEmWide);
    }
    const double = kanaEmWide && wordBalancedRunSpacingEmWide(advancePt(grapheme), fontSizePt);
    glyphs.set(key, double);
    return double;
  };
}

/** The face resolution a part keeps from the whole text's shape: the Han
 * fact the text service resolved its faces for (TextShapeSpan.faceHan) and
 * the spans that draw it, whose route languages it retains. */
export interface BalancedRunSpacingFace {
  readonly han: boolean;
  readonly spans: readonly TextShapeSpan[];
}

/**
 * Split `text` where WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH changes how many
 * times its characters take the run spacing. Grapheme clusters are never
 * cut: a cluster takes the factor of its first code point.
 *
 * Splitting must not change the face that draws a character. The text
 * service resolves a face from facts of the text it resolves it for (a
 * regional fallback list follows its Han), so a part shaped on its own could
 * take another face than the one its factor was judged on. When the text
 * splits, it is shaped once (without cluster geometry, so linearly) and the
 * service reports the Han fact it resolved each span's face for
 * (TextShapeSpan.faceHan): the one source of the faces. Parts are cut where
 * the factor, the slot or that fact changes, and each carries the fact and
 * its spans ({@link BalancedRunSpacingPart.face}), so its emission resolves
 * the same faces (TextShapeRequest.faceHan) and keeps their route languages.
 * An `em-glyph` character is judged on its span's face: once per distinct
 * grapheme and face.
 */
export function balancedRunSpacingParts(
  text: string,
  measurement: Measurement | undefined,
): readonly BalancedRunSpacingPart[] {
  const bounds = [0, ...graphemeClusterOffsets(text), text.length]
    .filter((offset, index, all) => index === 0 || offset > all[index - 1]!);
  const classes = bounds.slice(0, -1).map((start) => wordBalancedRunSpacingClass(text.codePointAt(start)!));
  if (!classes.some((kind) => kind !== 'single')) return [{ text, factor: 1 }];
  const hasEmGlyph = classes.includes('em-glyph');
  // Without an em-glyph character the factors need no face: text of one
  // factor is not split, and so is not shaped here.
  if (!hasEmGlyph && classes.every((kind) => kind === 'double')) return [{ text, factor: 2 }];
  // Without a text service an em-glyph character keeps single spacing.
  if (!measurement) return unfacedParts(text, bounds, classes.map((kind) => kind === 'double' ? 2 : 1));
  const request = measurement.request();
  // The service reports the Han fact it resolved each span's face for: the
  // one source of the faces a part must keep.
  const { spans } = measurement.service.shape({
    ...request, measure: true, clusterGeometry: false, faceFacts: true,
  });
  const judge = emGlyphJudge(measurement.service, request.fontSizePt);
  const factors: (1 | 2)[] = [];
  const spanOf: (TextShapeSpan | undefined)[] = [];
  // Graphemes are visited in order: walk the spans with them.
  let spanIndex = 0;
  for (let index = 0; index < classes.length; index += 1) {
    const start = bounds[index]!;
    const end = bounds[index + 1]!;
    while (spanIndex < spans.length && spans[spanIndex]!.end <= start) spanIndex += 1;
    const span = spans[spanIndex];
    const within = span !== undefined && span.start <= start && end <= span.end ? span : undefined;
    const kind = classes[index]!;
    factors.push(kind === 'double' || (kind === 'em-glyph' && within !== undefined
      && judge(within, text.slice(start, end))) ? 2 : 1);
    spanOf.push(span !== undefined && span.start <= start ? span : undefined);
  }
  if (factors.every((factor) => factor === factors[0])) return [{ text, factor: factors[0]! }];
  // A part changes where the factor changes, and also where the face
  // resolution does: a part keeps one Han fact and one slot (so its retained
  // route language covers it).
  const parts: { text: string; factor: 1 | 2; face?: { han: boolean; spans: TextShapeSpan[] } }[] = [];
  for (let index = 0; index < classes.length; index += 1) {
    const grapheme = text.slice(bounds[index]!, bounds[index + 1]!);
    const factor = factors[index]!;
    const span = spanOf[index];
    const last = parts.at(-1);
    const lastSpan = last?.face?.spans.at(-1);
    const sameFace = last !== undefined && (span === undefined || span === lastSpan
      || (lastSpan !== undefined && span.faceHan === last.face!.han && span.script === lastSpan.script
        && span.substituteScope === lastSpan.substituteScope));
    if (last?.factor === factor && sameFace) {
      last.text += grapheme;
      if (span !== undefined && span !== lastSpan) last.face!.spans.push(span);
    } else {
      parts.push(span !== undefined && span.faceHan !== undefined
        ? { text: grapheme, factor, face: { han: span.faceHan, spans: [span] } }
        : { text: grapheme, factor });
    }
  }
  return parts;
}

function unfacedParts(
  text: string,
  bounds: readonly number[],
  factors: readonly (1 | 2)[],
): readonly BalancedRunSpacingPart[] {
  const parts: { text: string; factor: 1 | 2 }[] = [];
  for (let index = 0; index < factors.length; index += 1) {
    const grapheme = text.slice(bounds[index]!, bounds[index + 1]!);
    const last = parts.at(-1);
    if (last?.factor === factors[index]) last.text += grapheme;
    else parts.push({ text: grapheme, factor: factors[index]! });
  }
  return parts;
}
