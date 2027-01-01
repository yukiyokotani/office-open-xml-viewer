/** The drawings of an equation, from wide to narrow; the line breaker takes the
 * first that fits. WORD_EQUATION_MANUAL_BREAK: on one line; broken at its
 * manual breaks (`m:brk`) with the further lines at the wrap indent; the same
 * without the indent. */
import type { MathNode } from '@silurus/ooxml-core';
import type { MathOccurrence } from './resources.js';

/** The key of the next drawing of an equation. */
function narrowerKey(resourceKey: string): string {
  return `${resourceKey}#broken`;
}

/** The equation with each manual break replaced, or the same nodes without any.
 * The parser states the wrap indent in twips as the value of a break. */
function mapBreaks(nodes: MathNode[], replace: (twips: number) => object): MathNode[] {
  const mapped = nodes.map((node) => {
    if (node.kind === 'group') {
      const items = mapBreaks(node.items, replace);
      return items === node.items ? node : { ...node, items };
    }
    const { __break, ...rest } = node as MathNode & { __break?: number };
    return __break === undefined ? node : { ...rest, ...replace(__break) } as MathNode;
  });
  return mapped.some((node, index) => node !== nodes[index]) ? mapped : nodes;
}

/** An equation of the document with what its drawings show. Only a display
 * equation has breaks. */
export function mathOccurrence(
  { nodes, display, fontSize }: Readonly<{ nodes: MathNode[]; display: boolean; fontSize: number }>,
  source: MathOccurrence['source'],
  resourceKey: string,
): MathOccurrence {
  let indent = 0;
  const line = display ? mapBreaks(nodes, (twips) => { indent = twips / 20 / fontSize; return {}; }) : nodes;
  if (line === nodes) return { nodes, display, source, resourceKey };
  const key = narrowerKey(resourceKey);
  const at = (__indent: number) => mapBreaks(nodes, () => ({ __break: 0, __indent }));
  return {
    nodes: line, display, source, resourceKey,
    broken: indent > 0
      ? { nodes: at(indent), resourceKey: key, broken: { nodes: at(0), resourceKey: narrowerKey(key) } }
      : { nodes: at(0), resourceKey: key },
  };
}

/** The occurrence with the width that every line has for it: up to there its
 * narrower drawings are not converted. */
export function withLineRoom(occurrence: MathOccurrence, beyondEm: number): MathOccurrence {
  const { broken } = occurrence;
  if (!broken) return occurrence;
  return {
    ...occurrence,
    broken: { ...broken, beyondEm, ...(broken.broken ? { broken: { ...broken.broken, beyondEm } } : {}) },
  };
}

type Drawings = Readonly<{ resourceKey: string; broken?: Drawings }>;

/** The keys of the drawings of an equation. */
export function mathDrawingKeys({ resourceKey, broken }: Drawings): string[] {
  return broken ? [resourceKey, ...mathDrawingKeys(broken)] : [resourceKey];
}

/** The drawings of an equation under the key of another occurrence of it. */
export function withMathKey<T extends Drawings>(drawing: T, resourceKey: string): T {
  const { broken } = drawing;
  return { ...drawing, resourceKey, ...(broken ? { broken: withMathKey(broken, narrowerKey(resourceKey)) } : {}) };
}
