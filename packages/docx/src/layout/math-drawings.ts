/** The drawings of an equation: on one line and, with manual breaks (`m:brk`),
 * also broken there. The line breaker takes the first that fits. */
import type { MathNode } from '@silurus/ooxml-core';
import type { MathOccurrence } from './resources.js';

/** The key of the drawing of an equation with its manual breaks. */
export function brokenMathResourceKey(resourceKey: string): string {
  return `${resourceKey}#broken`;
}

/** The equation without its manual breaks, or the same nodes without any. */
function onOneLine(nodes: MathNode[]): MathNode[] {
  const line = nodes.map((node) => {
    if (node.kind === 'group') {
      const items = onOneLine(node.items);
      return items === node.items ? node : { ...node, items };
    }
    const { __break, ...rest } = node as MathNode & { __break?: number };
    return __break === undefined ? node : rest as MathNode;
  });
  return line.some((node, index) => node !== nodes[index]) ? line : nodes;
}

/** An equation of the document with what its drawings show. Only a display
 * equation has breaks. */
export function mathOccurrence(
  { nodes, display }: Readonly<{ nodes: MathNode[]; display: boolean }>,
  source: MathOccurrence['source'],
  resourceKey: string,
): MathOccurrence {
  const line = display ? onOneLine(nodes) : nodes;
  return {
    nodes: line, display, source, resourceKey,
    ...(line === nodes ? {} : { broken: { nodes, resourceKey: brokenMathResourceKey(resourceKey) } }),
  };
}

/** The keys of the drawings of an equation. */
export function mathDrawingKeys({ resourceKey, broken }: MathOccurrence): string[] {
  return broken ? [resourceKey, broken.resourceKey] : [resourceKey];
}
