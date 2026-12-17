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
  /** The face group of the whole text that draws this part, where the text
   * was split: the part is drawn by the face resolved for that group. */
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

/** The face group of a part: the spans of the whole text's shape that one
 * face resolution covers (contiguous spans of one script slot and one scoped
 * substitute decision), with their offsets in the whole text. */
export interface BalancedRunSpacingFace {
  readonly start: number;
  readonly end: number;
  readonly spans: readonly TextShapeSpan[];
}

/**
 * Split `text` where WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH changes how many
 * times its characters take the run spacing. Grapheme clusters are never
 * cut: a cluster takes the factor of its first code point.
 *
 * Splitting must not change the face that draws a character: a face is
 * resolved from the text of its group (a regional fallback list, for
 * instance, follows the Han in it), so a part shaped on its own could take
 * another face than the one its factor was judged on. When the text splits,
 * it is shaped once (without cluster geometry, so linearly) and every part
 * is cut within one face group and carries that group ({@link
 * BalancedRunSpacingPart.face}), for its emission to resolve the group's
 * face. An `em-glyph` character is judged on that face: once per distinct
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
  const { spans } = measurement.service.shape({ ...request, measure: true, clusterGeometry: false });
  const judge = emGlyphJudge(measurement.service, request.fontSizePt);
  const faces = faceGroups(spans);
  const factors: (1 | 2)[] = [];
  const faceOf: (BalancedRunSpacingFace | undefined)[] = [];
  // Graphemes are visited in order: walk the spans and groups with them.
  let spanIndex = 0;
  let faceIndex = 0;
  for (let index = 0; index < classes.length; index += 1) {
    const start = bounds[index]!;
    const end = bounds[index + 1]!;
    while (spanIndex < spans.length && spans[spanIndex]!.end <= start) spanIndex += 1;
    while (faceIndex < faces.length && faces[faceIndex]!.end <= start) faceIndex += 1;
    const span = spans[spanIndex];
    const kind = classes[index]!;
    factors.push(kind === 'double' || (kind === 'em-glyph' && span !== undefined && span.start <= start
      && end <= span.end && judge(span, text.slice(start, end))) ? 2 : 1);
    const face = faces[faceIndex];
    faceOf.push(face !== undefined && face.start <= start ? face : undefined);
  }
  if (factors.every((factor) => factor === factors[0])) return [{ text, factor: factors[0]! }];
  const parts: { text: string; factor: 1 | 2; face?: BalancedRunSpacingFace }[] = [];
  let previousFace: BalancedRunSpacingFace | undefined;
  for (let index = 0; index < classes.length; index += 1) {
    const grapheme = text.slice(bounds[index]!, bounds[index + 1]!);
    const factor = factors[index]!;
    const face = faceOf[index];
    const last = parts.at(-1);
    if (last?.factor === factor && (face === undefined || face === previousFace)) last.text += grapheme;
    else parts.push(face ? { text: grapheme, factor, face } : { text: grapheme, factor });
    if (face) previousFace = face;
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

/** Contiguous spans of one script slot and one scoped substitute decision:
 * the text the shaper resolves one face for. */
function faceGroups(spans: readonly TextShapeSpan[]): readonly BalancedRunSpacingFace[] {
  const groups: { start: number; end: number; spans: TextShapeSpan[] }[] = [];
  for (const span of spans) {
    const last = groups.at(-1);
    const previous = last?.spans.at(-1);
    if (last && previous && previous.end === span.start && previous.script === span.script
      && previous.substituteScope === span.substituteScope) {
      last.end = span.end;
      last.spans.push(span);
    } else {
      groups.push({ start: span.start, end: span.end, spans: [span] });
    }
  }
  return groups;
}
