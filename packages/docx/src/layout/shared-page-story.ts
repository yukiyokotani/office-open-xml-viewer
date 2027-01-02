import { isInlineDrawingRun } from './line-compatibility.js';
import { projectBodyOccurrence } from './occurrence-projection.js';
import { deepFreezePlainDataWithFrozenAliases } from './plain-data.js';
import { paginationFieldDependency } from './pagination-fields.js';
import { referenceResultTexts } from './reference-fields.js';
import type { LayoutSourceStore, LayoutStoryBlock, LayoutTableBlock } from './layout-source-store.js';
import type { ParagraphAcquisitionRuntimeCache, ReferenceResults } from './runtime-state.js';
import type { ParagraphLayoutSource } from './text.js';
import type { ParagraphLayout, SourceRef, StoryLayout, TableLayout } from './types.js';

/**
 * One layout of a header or footer for every page that shows it.
 *
 * Each section holds its own copy of the parts that it names or inherits
 * (ECMA-376 §17.10.1), and a page places its header without knowing those of
 * other pages. A long header that many sections use was therefore laid out in
 * full for each page. A story whose content takes no place from its page is
 * laid out once per content, section geometry and field texts instead, under
 * ids that name no page; the page composer gives the blocks that the page
 * shows the ids of that page ({@link pageStoryOccurrence}), so that the work
 * of a page grows with what it shows and not with the length of the part.
 */

/** Container id of a shared layout, before a page takes its blocks. */
export const SHARED_PAGE_STORY_DOMAIN = 'story:shared';

/** Work counter for the test: the header and footer layouts run. */
export const pageStoryWork = { layouts: 0 };

/** What the pages can share of one header or footer story. */
export interface SharedPageStory {
  /** First story of the document with this content: the one that is laid out. */
  readonly source: SourceRef;
  readonly root: readonly LayoutStoryBlock[];
  readonly showsPageNumber: boolean;
  readonly showsPageCount: boolean;
  readonly referenceParagraphs: readonly ParagraphLayoutSource[];
}

const sharedByRoot = new WeakMap<readonly LayoutStoryBlock[], SharedPageStory | null>();
const sharedByContent = new WeakMap<LayoutSourceStore, Map<string, SharedPageStory>>();

/** The paragraphs of a story that holds only content of its own flow, or null,
 * with the facts of its tables. Frames (§17.3.1.11), anchored drawings
 * (§20.4.2.3), text boxes and positioned tables (§17.4.57) are placed by their
 * page, or hold stories that are. */
function flowContent(root: readonly LayoutStoryBlock[], { acquisition }: LayoutSourceStore) {
  const paragraphs: ParagraphLayoutSource[] = [];
  const tables: unknown[] = [];
  const visit = (block: LayoutStoryBlock): boolean => {
    if (block.type === 'paragraph') {
      paragraphs.push(block);
      return !block.framePr && !(block as { carriedAnchorRuns?: readonly unknown[] }).carriedAnchorRuns?.length
        && block.runs.every((run) => run.type === 'text' || run.type === 'field' || run.type === 'break'
          || run.type === 'ptab' || (isInlineDrawingRun(run) && !('textBoxInput' in run && run.textBoxInput)));
    }
    if (block.type !== 'table') return false;
    const table = block as LayoutTableBlock;
    tables.push(acquisition.acquisitionInputs.tableSourceAcquisitionInput(table));
    return !acquisition.effectiveTablePositioning(table)
      && table.rows.every((row) => row.cells.every((cell) => cell.content.every((child) => visit(child as LayoutStoryBlock))));
  };
  return root.every(visit) ? { paragraphs, tables } : null;
}

/** The shared story of the header or footer `source`, or null where its page
 * places some of its content. Stories are compared by their complete content,
 * so sections also share a part that the package stores twice. */
export function sharedPageStoryOf(
  store: LayoutSourceStore,
  source: SourceRef,
  root: readonly LayoutStoryBlock[],
): SharedPageStory | null {
  let shared = sharedByRoot.get(root);
  if (shared !== undefined) return shared;
  const content = root.length === 0 ? null : flowContent(root, store);
  shared = null;
  if (content) {
    let known = sharedByContent.get(store);
    if (!known) sharedByContent.set(store, known = new Map());
    // The key of a complex field names its story. Only the result of a
    // `PAGEREF \p` is found by it, and a header or footer shows the stored one
    // (reference-fields.ts). In JSON, no text can hold the name unescaped.
    const key = JSON.stringify([source.story, root, content.tables]).replaceAll(
      `"occurrenceKey":"complex-field:${source.story}:${source.storyInstance}:`, '"occurrenceKey":"complex-field:',
    );
    shared = known.get(key) ?? null;
    if (!shared) {
      const dependencies = new Set(content.paragraphs.flatMap(({ runs }) => runs.flatMap((run) => (
        run.type === 'field' ? [paginationFieldDependency(run)] : []))));
      shared = Object.freeze({
        source, root,
        showsPageNumber: dependencies.has('page'),
        showsPageCount: dependencies.has('total-pages'),
        referenceParagraphs: Object.freeze(content.paragraphs.filter((paragraph) => referenceResultTexts(paragraph, {}).length > 0)),
      });
      known.set(key, shared);
    }
  }
  sharedByRoot.set(root, shared);
  return shared;
}

/** Layouts of one story kept at a time, whatever their size. The pages of a
 * story mostly have one geometry and the cache of the page stories keeps
 * others, but it takes no layout as large as that of a long header. What is
 * kept here is bounded by the size of the document's distinct stories. */
const RETAINED_LAYOUTS = 2;

type SharedLayouts = WeakMap<SharedPageStory, Map<string, StoryLayout>>;
const layoutsByPagination = new WeakMap<ParagraphAcquisitionRuntimeCache, SharedLayouts>();

/** The layout of `shared` under `key` in the pagination that owns `scope`. */
export function sharedPageStoryLayout(
  scope: ParagraphAcquisitionRuntimeCache,
  shared: SharedPageStory,
  key: string,
  acquire: () => StoryLayout,
): StoryLayout {
  let stories = layoutsByPagination.get(scope);
  if (!stories) layoutsByPagination.set(scope, stories = new WeakMap());
  let known = stories.get(shared);
  if (!known) stories.set(shared, known = new Map());
  const story = known.get(key) ?? acquire();
  known.delete(key);
  known.set(key, story);
  if (known.size > RETAINED_LAYOUTS) known.delete(known.keys().next().value!);
  return story;
}

/** The texts that `results` give the reference fields of a shared story. */
export function sharedReferenceTexts(
  { referenceParagraphs }: SharedPageStory,
  results: ReferenceResults | undefined,
): readonly unknown[] | null {
  return results && referenceParagraphs.length > 0
    ? referenceParagraphs.map((paragraph) => referenceResultTexts(paragraph, results)) : null;
}

/** `value` with each name that an id or source takes from the shared layout
 * replaced by that of the page and its section. */
function named<T>(value: T, rename: (id: string) => string, source: SourceRef, to: SourceRef): T {
  if (typeof value !== 'object' || value === null) return value;
  if (Array.isArray(value)) {
    let copy: unknown[] | undefined;
    value.forEach((item, index) => {
      const next = named(item, rename, source, to);
      if (next !== item) (copy ??= [...value])[index] = next;
    });
    return (copy ? Object.freeze(copy) : value) as T;
  }
  let copy: Record<string, unknown> | undefined;
  for (const [key, item] of Object.entries(value)) {
    let next = item as unknown;
    if (typeof item === 'string') {
      if (key === 'id' || key.endsWith('Id')) next = rename(item);
    } else if (key === 'source' && (item as Partial<SourceRef> | null)?.storyInstance === source.storyInstance
      && (item as SourceRef).story === source.story) {
      next = to.storyInstance === source.storyInstance ? item
        : Object.freeze({ ...(item as SourceRef), storyInstance: to.storyInstance });
    } else next = named(item, rename, source, to);
    if (next !== item) (copy ??= { ...value } as Record<string, unknown>)[key] = next;
  }
  return (copy ? Object.freeze(copy) : value) as T;
}

/** The blocks of `story` as the page with the container `containerId` shows
 * them for the section that owns `source`. Any story but a shared one already
 * is a page's own. */
export function pageStoryOccurrence(story: StoryLayout, source: SourceRef, containerId: string): StoryLayout {
  if (!story.sharedSource) return story;
  const { sharedSource, ...own } = story;
  const names = [sharedSource, source].map((ref) => `${ref.story}:${ref.storyInstance}:`) as [string, string];
  const rename = (id: string): string => {
    const inDomain = id.startsWith(`${SHARED_PAGE_STORY_DOMAIN}:`);
    const local = inDomain ? id.slice(SHARED_PAGE_STORY_DOMAIN.length + 1) : id;
    const placed = local.startsWith(names[0]) ? `${names[1]}${local.slice(names[0].length)}` : local;
    return inDomain ? `${containerId}:${placed}` : placed;
  };
  return Object.freeze({
    ...own,
    blocks: Object.freeze(story.blocks.map((shared, index) => {
      if (shared.kind !== 'paragraph' && shared.kind !== 'table') {
        throw new Error(`Shared story emitted unsupported node: ${shared.kind}`);
      }
      const block: ParagraphLayout | TableLayout = shared.kind === 'paragraph' && names[0] === names[1]
        ? shared : deepFreezePlainDataWithFrozenAliases(named(shared, rename, sharedSource, source), shared) as typeof shared;
      // A paragraph cut at the displayed extent adds its lines to the id of
      // the whole paragraph (sliceParagraphLayout).
      const suffix = block.kind === 'paragraph' && block.continuation
        ? `:${block.continuation.lineStart}-${block.continuation.lineEnd}` : '';
      const cut = suffix !== '' && block.id.endsWith(suffix) ? suffix : '';
      const placed = projectBodyOccurrence(
        cut === '' ? block : Object.freeze({ ...block, id: block.id.slice(0, -cut.length) }),
        {
          occurrenceId: `${containerId}:block:${index}`,
          destination: {
            coordinateSpace: 'logical-page-points', flowDomainId: containerId, translation: { xPt: 0, yPt: 0 },
          },
        },
      );
      return cut === '' ? placed : Object.freeze({ ...placed, id: `${placed.id}${cut}` });
    })),
  });
}
