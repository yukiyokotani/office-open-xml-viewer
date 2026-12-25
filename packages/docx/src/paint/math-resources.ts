import { mathToMathML, rasterizeMathSvg } from '@silurus/ooxml-core';
import type {
  MathLayoutResource,
  MathOccurrence,
  MathRenderer,
} from '../layout/types.js';

/** Prepare the external math-engine outputs consumed by layout and paint.
 * This is a resource-adapter concern rather than a paint operation: layout
 * receives immutable extents while paint receives only the decoded drawable. */
export async function prepareMathResources(
  occurrences: readonly MathOccurrence[],
  math: MathRenderer,
  /** Throws once a caller-signal load was cancelled (#2674): run after the
   * engine initialised and before each conversion, so no further call
   * reaches the application's math engine. */
  checkpoint?: () => void,
) {
  if (occurrences.length === 0) return { records: [], drawables: new Map() };
  await math.loadMathJax();
  checkpoint?.();
  const records: MathLayoutResource[] = [];
  const drawables = new Map<string, CanvasImageSource>();
  const seen = new Set<string>();
  // Equal equations of a document share one conversion and one picture: the
  // picture takes some milliseconds, and a text repeats its symbols.
  const prepared = new Map<string, readonly [
    Awaited<ReturnType<MathRenderer['mathMLToSvg']>>, CanvasImageSource,
  ]>();
  for (const occurrence of occurrences) {
    if (seen.has(occurrence.resourceKey)) {
      throw new Error(`Duplicate math occurrence: ${occurrence.resourceKey}`);
    }
    seen.add(occurrence.resourceKey);
    checkpoint?.();
    const draw = async (
      { nodes, resourceKey }: Pick<MathOccurrence, 'nodes' | 'resourceKey'>,
    ): Promise<MathLayoutResource> => {
      const mathml = mathToMathML(nodes, occurrence.display);
      let equation = prepared.get(mathml);
      if (!equation) {
        const svg = await math.mathMLToSvg(mathml);
        equation = [svg, (await rasterizeMathSvg(svg, '#000000')).source];
        prepared.set(mathml, equation);
      }
      const [{ widthEm, ascentEm, descentEm }, image] = equation;
      drawables.set(resourceKey, image);
      return { resourceKey, widthEm, ascentEm, descentEm, diagnostics: [] };
    };
    try {
      const record = await draw(occurrence);
      if (occurrence.broken) checkpoint?.();
      records.push(occurrence.broken ? { ...record, broken: await draw(occurrence.broken) } : record);
    } catch {
      // A cancelled load stops between the two drawings as well.
      checkpoint?.();
      drawables.delete(occurrence.resourceKey);
      records.push({
        resourceKey: occurrence.resourceKey,
        widthEm: 0,
        ascentEm: 0,
        descentEm: 0,
        available: false,
        diagnostics: [{
          code: 'UNSUPPORTED_FEATURE',
          severity: 'warning',
          message: 'Math conversion failed; using the deterministic text fallback',
        }],
      });
    }
  }
  return { records, drawables };
}
