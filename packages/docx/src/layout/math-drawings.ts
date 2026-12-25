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
  let changed = false;
  const line = nodes.map((node) => {
    if (node.kind === 'group') {
      const items = onOneLine(node.items);
      if (items === node.items) return node;
      changed = true;
      return { ...node, items };
    }
    if ((node as { __break?: number }).__break === undefined) return node;
    changed = true;
    return { ...node, __break: undefined };
  });
  return changed ? line : nodes;
}

/** The nodes of an equation for one line. Only a display equation has breaks. */
export function mathOnOneLine({ nodes, display }: Pick<MathOccurrence, 'nodes' | 'display'>): MathNode[] {
  return display ? onOneLine(nodes) : nodes;
}

/** The keys of the drawings of an equation. */
export function mathDrawingKeys(occurrence: MathOccurrence): string[] {
  const { resourceKey, nodes } = occurrence;
  return mathOnOneLine(occurrence) === nodes ? [resourceKey] : [resourceKey, brokenMathResourceKey(resourceKey)];
}
