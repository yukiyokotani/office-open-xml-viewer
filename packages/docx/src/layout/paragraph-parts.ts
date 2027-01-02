import { layoutSourceStoreOf } from './runtime-state.js';
import type { LayoutServices, SourceRef } from './types.js';

/** For a paragraph of the document of `services` that goes on from a part which
 * the parser split off at a page or column break: how many blocks back that part
 * is. A marker of the break can stand between them. */
export function blocksBackOf(services: LayoutServices): (source: SourceRef) => number | undefined {
  const blocks = layoutSourceStoreOf(services)?.blocks;
  return (source) => {
    const block = blocks?.find(source);
    if (block?.type !== 'paragraph' || block.continuesParagraph !== true) return undefined;
    const at = source.path.at(-1)!;
    for (let back = 1; back <= at; back++) {
      if (blocks!.find({ ...source, path: [...source.path.slice(0, -1), at - back] })) return back;
    }
    return undefined;
  };
}
