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
  const probe = shape({
    ...independentTextShapeRequest(request, WORD_BALANCED_RUN_SPACING_KANA_PROBE),
    fontHint: 'eastAsia',
    measure: true,
    clusterGeometry: true,
  });
  const clusters = probe.clusters ?? [];
  // The probe must be drawn by the face being judged: a kana that falls back
  // to another face says nothing about this one.
  const emWide = probe.spans.length > 0
    && probe.spans.every((span) => span.fontRoute.fingerprint === routeFingerprint)
    && clusters.length === WORD_BALANCED_RUN_SPACING_KANA_PROBE.length
    && clusters.every((cluster) => wordBalancedRunSpacingEmWide(cluster.advancePt, request.fontSizePt));
  faces.set(key, emWide);
  return emWide;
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
    const shaped = measurement.shape({ ...request, measure: true, clusterGeometry: true });
    const clusters = shaped.clusters ?? [];
    emGlyphDouble = (start, end) => {
      const span = shaped.spans.find((candidate) => candidate.start <= start && start < candidate.end);
      const cluster = clusters.find((candidate) => candidate.range.start === start);
      return span !== undefined && cluster !== undefined && cluster.range.end === end
        && wordBalancedRunSpacingEmWide(cluster.advancePt, request.fontSizePt)
        && faceKanaAreEmWide(measurement.service, measurement.shape, request, span.fontRoute.fingerprint);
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
