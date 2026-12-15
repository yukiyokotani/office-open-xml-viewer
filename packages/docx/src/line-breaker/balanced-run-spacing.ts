import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import {
  WORD_BALANCED_RUN_SPACING_KANA_PROBE,
  wordBalancedRunSpacingClass,
  wordBalancedRunSpacingEmWide,
} from '../layout/line-compatibility.js';
import type { TextShapeRequest, TextShapeResult } from '../layout/text.js';
import { independentTextShapeRequest } from '../layout/text.js';

/** A piece of run text whose characters all take the authored §17.3.2.35
 * spacing `factor` times (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH). */
export interface BalancedRunSpacingPart {
  readonly text: string;
  readonly factor: 1 | 2;
}

type Shape = (request: TextShapeRequest) => TextShapeResult;

/** Whether every JIS kana of a face is one em wide, by shaping service and
 * face route. The face is judged once; the probe is one shaping call. */
const kanaEmFaces = new WeakMap<object, Map<string, boolean>>();

function faceKanaAreEmWide(
  service: object,
  shape: Shape,
  request: Readonly<TextShapeRequest>,
  routeFingerprint: string,
): boolean {
  let faces = kanaEmFaces.get(service);
  if (!faces) kanaEmFaces.set(service, faces = new Map());
  const key = `${routeFingerprint}|${request.weight}|${request.style}`;
  const known = faces.get(key);
  if (known !== undefined) return known;
  // One measurement of the whole probe, not one per kana: per-cluster
  // geometry costs a measurement per prefix. A face's kana are never wider
  // than its em (they sit in the full-width cell; proportional faces only
  // narrow them), so the probe is one em per kana exactly when every kana is.
  const probe = shape({
    ...independentTextShapeRequest(request, WORD_BALANCED_RUN_SPACING_KANA_PROBE),
    fontHint: 'eastAsia',
    measure: true,
    clusterGeometry: false,
  });
  // The probe must be drawn by the face being judged: a kana that falls back
  // to another face says nothing about this one.
  const count = WORD_BALANCED_RUN_SPACING_KANA_PROBE.length;
  const emWide = probe.spans.length > 0
    && probe.spans.every((span) => span.fontRoute.fingerprint === routeFingerprint)
    && wordBalancedRunSpacingEmWide(probe.advancePt / count, request.fontSizePt);
  faces.set(key, emWide);
  return emWide;
}

const graphemeAnswerCache = new WeakMap<object, Map<string, Map<string, boolean>>>();

/** Per-grapheme answers for the faces of `request`, or undefined when the
 * request crosses language ranges (its faces vary along the text). */
function graphemeAnswers(service: object, request: Readonly<TextShapeRequest>): Map<string, boolean> | undefined {
  if (request.languageRanges !== undefined) return undefined;
  let byRequest = graphemeAnswerCache.get(service);
  if (!byRequest) graphemeAnswerCache.set(service, byRequest = new Map());
  const key = JSON.stringify([
    request.fonts, request.themeFonts, request.themeFontPresence, request.fontHint, request.weight,
    request.style, request.fontSizePt, request.kerning, request.verticalForms, request.language,
    request.eastAsiaLanguage, request.complexScriptLanguage, request.scriptClassLanguage,
    request.canvasEastAsiaLanguage, request.canvasLanguagePin, request.complexScript,
  ]);
  let answers = byRequest.get(key);
  if (!answers) byRequest.set(key, answers = new Map());
  return answers;
}

/**
 * Split `text` where WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH changes how many
 * times its characters take the run spacing. Grapheme clusters are never
 * cut: a cluster takes the factor of its first code point. Host shaping runs
 * only when the text holds a character whose factor depends on its face and
 * glyph (`em-glyph`): once for the text, and once per face for the kana
 * probe.
 */
export function balancedRunSpacingParts(
  text: string,
  measurement: Readonly<{
    service: object;
    shape: Shape;
    /** The request the text is shaped with (its faces, size and languages). */
    request: () => Readonly<TextShapeRequest>;
  }> | undefined,
): readonly BalancedRunSpacingPart[] {
  const bounds = [0, ...graphemeClusterOffsets(text), text.length]
    .filter((offset, index, all) => index === 0 || offset > all[index - 1]!);
  const classes = bounds.slice(0, -1).map((start) => wordBalancedRunSpacingClass(text.codePointAt(start)!));
  if (!classes.some((kind) => kind !== 'single')) return [{ text, factor: 1 }];
  let emGlyphDouble: ((start: number, end: number) => boolean) | undefined;
  if (classes.includes('em-glyph') && measurement) {
    const request = measurement.request();
    // A grapheme's answer depends on the faces and size the request selects,
    // not on its neighbours: reuse it across pieces, so text whose graphemes
    // were all judged before is not shaped again.
    const known = graphemeAnswers(measurement.service, request);
    const pending = classes.some((kind, index) => kind === 'em-glyph'
      && known?.get(text.slice(bounds[index]!, bounds[index + 1]!)) === undefined);
    let shaped: TextShapeResult | undefined;
    if (pending) shaped = measurement.shape({ ...request, measure: true, clusterGeometry: true });
    emGlyphDouble = (start, end) => {
      const grapheme = text.slice(start, end);
      const cached = known?.get(grapheme);
      if (cached !== undefined) return cached;
      const span = shaped!.spans.find((candidate) => candidate.start <= start && start < candidate.end);
      const cluster = shaped!.clusters?.find((candidate) => candidate.range.start === start);
      const double = span !== undefined && cluster !== undefined && cluster.range.end === end
        && wordBalancedRunSpacingEmWide(cluster.advancePt, request.fontSizePt)
        && faceKanaAreEmWide(measurement.service, measurement.shape, request, span.fontRoute.fingerprint);
      known?.set(grapheme, double);
      return double;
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
