/**
 * ECMA-376 §17.13.5 tracked-change colours and rules of the markup view.
 *
 * The palette is the evidence-backed compatibility fact
 * (`WORD_TRACK_CHANGE_AUTHOR_PALETTE` / `WORD_TRACK_CHANGE_AUTHOR_COLORS` in
 * paint-compatibility.ts). The author → palette-index policy is deliberately
 * outside that claim, and is defined HERE as first appearance in document run
 * order over the main text, then over the other stories in the order of
 * `STORIES`. It is read from the whole source before layout, so it depends
 * neither on the page or story laid out first nor on the thread, and it counts
 * the author of a move, whose own colour is never shown.
 */

import {
  WORD_TRACK_CHANGE_AUTHOR_COLORS,
  WORD_TRACK_CHANGE_MOVE_COLOR,
  WORD_TRACK_CHANGE_NO_AUTHOR_COLOR,
  wordTrackChangeDecoration,
} from './paint-compatibility.js';
import { inverseMapAxisAlignedRect } from './affine.js';
import { physicalSectionGeometry } from './context.js';
import { transformRect } from './coordinate-space.js';
import { lineGeometryForPage, type LineGeometry } from './text-index.js';
import type { RunTypographyAcquisitionInput } from './typography-input.js';
import type { LayoutBlockRepository } from './layout-source-store.js';
import type {
  ChangeBarLayout,
  DocumentLayout,
  LineLayout,
  Matrix2DData,
  SourceRef,
} from './types.js';

interface RevisionRunShape {
  readonly type?: string;
  readonly revision?: Readonly<{ kind?: string; author?: string }>;
  readonly typographyInput?: Readonly<Pick<RunTypographyAcquisitionInput, 'revision'>>;
}

interface RevisionBlockShape {
  readonly type?: string;
  readonly numberingMarkerShapeInput?: Readonly<{ insertedBy?: string }>;
  readonly runs?: readonly RevisionRunShape[];
}

/** Resolve an author (undefined or empty = none) to a stable palette colour.
 * See module doc for the index policy. */
export type RevisionAuthorColorResolver = (author?: string) => string;

/** What the markup view shows of a run's revision
 * (`word-track-change-decoration`). */
export interface TrackChangeMarkup {
  /** `moveFrom` and `moveTo` are halves of a move; an unpaired move container
   * is a `deletion` or `insertion`. */
  readonly kind: 'insertion' | 'deletion' | 'moveFrom' | 'moveTo';
  /** The colour of the text and of the revision's rules. */
  readonly color: string;
  /** Deleted text of an insertion: the colour of that insertion. */
  readonly insertedColor?: string;
}

interface TrackChangeEnvironment {
  readonly showTrackedChanges?: boolean;
  readonly revisionAuthorColor?: RevisionAuthorColorResolver;
}

function authorColor(environment: TrackChangeEnvironment, author: string | undefined): string {
  return environment.revisionAuthorColor?.(author) ?? WORD_TRACK_CHANGE_AUTHOR_COLORS[0];
}

/** The markup of `run`; undefined in the final view and without a revision. */
export function trackChangeMarkup(
  run: RevisionRunShape | undefined,
  environment: TrackChangeEnvironment,
): TrackChangeMarkup | undefined {
  const revision = run?.revision;
  if (!revision || environment.showTrackedChanges !== true) return undefined;
  const { kind, author } = revision;
  const facts = run.typographyInput?.revision;
  if (kind === 'moveFrom' || kind === 'moveTo') {
    return facts?.pairedMove ? { kind, color: WORD_TRACK_CHANGE_MOVE_COLOR }
      : { kind: kind === 'moveTo' ? 'insertion' : 'deletion', color: authorColor(environment, author) };
  }
  if (kind !== 'insertion' && kind !== 'deletion') return undefined;
  const insertedColor = facts?.insertedBy === undefined
    ? undefined : authorColor(environment, facts.insertedBy);
  return { kind, color: authorColor(environment, author), ...(insertedColor ? { insertedColor } : {}) };
}

/** The markup of the number of a paragraph whose mark is an insertion. */
export function numberTrackChangeMarkup(
  marker: Readonly<{ insertedBy?: string }> | undefined,
  environment: TrackChangeEnvironment,
): TrackChangeMarkup | undefined {
  return marker?.insertedBy === undefined || environment.showTrackedChanges !== true ? undefined
    : { kind: 'insertion', color: authorColor(environment, marker.insertedBy) };
}

interface AuthoredRules {
  readonly underline?: boolean;
  readonly underlineStyle?: string | null;
  readonly underlineColor?: string | null;
  readonly strikethrough?: boolean;
  readonly doubleStrikethrough?: boolean;
}

/** The underline and strike painted for a run: its authored ones, as its
 * revision, if shown, changes them (`word-track-change-decoration`). An
 * authored rule without a colour of its own takes `textColor`. */
export function runRules(
  authored: AuthoredRules,
  markup: TrackChangeMarkup | undefined,
  textColor: string,
): Readonly<{
  underline?: Readonly<{ authoredStyle?: string; color: string }>;
  strike?: Readonly<{ double: boolean }>;
}> {
  const revision = wordTrackChangeDecoration(markup?.kind);
  const insertedColor = revision.underline ? markup!.color : markup?.insertedColor;
  const underline = insertedColor
    ? { ...(revision.underline && revision.double ? { authoredStyle: 'double' } : {}), color: insertedColor }
    : authored.underline ? {
        ...(authored.underlineStyle ? { authoredStyle: authored.underlineStyle } : {}),
        color: authored.underlineColor && authored.underlineColor !== 'auto'
          ? `#${authored.underlineColor}` : textColor,
      } : undefined;
  const strike = authored.strikethrough || authored.doubleStrikethrough || revision.strike
    ? { double: authored.doubleStrikethrough === true || (revision.strike && revision.double) }
    : undefined;
  return { ...(underline ? { underline } : {}), ...(strike ? { strike } : {}) };
}

const STORIES: readonly SourceRef['story'][] = ['body', 'textbox', 'footnote', 'endnote', 'header', 'footer'];

export function createRevisionAuthorColorResolver(
  blocks: Pick<LayoutBlockRepository, 'sources' | 'resolve'>,
): RevisionAuthorColorResolver {
  const colors = new Map<string, string>();
  const record = (author: string | undefined) => {
    if (author && !colors.has(author)) {
      colors.set(author, WORD_TRACK_CHANGE_AUTHOR_COLORS[colors.size % WORD_TRACK_CHANGE_AUTHOR_COLORS.length]!);
    }
  };
  for (const story of STORIES) {
    // (A table's cell paragraphs are sources of their own, in order.)
    for (const source of blocks.sources) {
      if (source.story !== story) continue;
      const block = blocks.resolve(source) as RevisionBlockShape;
      if (block.type !== 'paragraph') continue;
      record(block.numberingMarkerShapeInput?.insertedBy);
      for (const run of block.runs ?? []) {
        record(run.typographyInput?.revision?.insertedBy);
        if (run.revision?.kind) record(run.revision.author);
      }
    }
  }
  return (author) => colors.get(author ?? '') ?? WORD_TRACK_CHANGE_NO_AUTHOR_COLOR;
}

/** ECMA-376 defines no bar geometry; the hairline weight is the fixed
 * convention claimed by the `word-track-change-bar` compatibility rule. */
const CHANGE_BAR_WIDTH_PT = 0.75;
/** From the edge of the text to the bar's outer edge, in a margin that is
 * twice as wide or wider. */
const CHANGE_BAR_DISTANCE_PT = 36;

function lineHasRevisionText(line: LineLayout): boolean {
  return line.placements.some(
    (placement) => placement.kind === 'text' && placement.revision !== undefined,
  );
}

/** An extent across the lines of the text, in the coordinates of a page root. */
type LineExtent = Readonly<{ yPt: number; heightPt: number }>;

/** Whether the clips `line` is painted under leave nothing of it. */
function isClippedAway({ line, pointToPage, clips }: LineGeometry): boolean {
  if (clips.length === 0) return false;
  const bounds = transformRect(pointToPage, line.bounds);
  return clips.some((clip) => {
    const visible = transformRect(clip.pointToPage, clip.bounds);
    return bounds.xPt >= visible.xPt + visible.widthPt || visible.xPt >= bounds.xPt + bounds.widthPt
      || bounds.yPt >= visible.yPt + visible.heightPt || visible.yPt >= bounds.yPt + bounds.heightPt;
  });
}

/** One extent for lines that lie side by side, as those of the cells of a row
 * do; lines that only touch keep their own. */
function mergeOverlapping(extents: readonly LineExtent[]): readonly LineExtent[] {
  const merged: LineExtent[] = [];
  for (const extent of [...extents].sort((left, right) => left.yPt - right.yPt)) {
    const last = merged[merged.length - 1];
    const lastEndPt = last ? last.yPt + last.heightPt : -Infinity;
    if (!last || extent.yPt > lastEndPt - 1e-3) merged.push(extent);
    else merged[merged.length - 1] = {
      yPt: last.yPt, heightPt: Math.max(lastEndPt, extent.yPt + extent.heightPt) - last.yPt,
    };
  }
  return merged;
}

/**
 * Markup-view post-pass (`word-track-change-bar`): attach one margin bar per
 * painted line that retains revision content, in the margin where the lines of
 * the page start; lines side by side share one. A vertical page has its bars
 * where its section transform puts them, those of its upright tables in the
 * left margin, and none for its upright header and footer. Pure geometry translation over the completed layers — no
 * measurement, no repagination — mirroring the §17.6.8 line-number
 * composition pass. Pages without revision lines are returned unchanged, and
 * the default final-view variant never runs this (its layouts carry no
 * `changeBars` at all).
 */
export function attachTrackChangeBars(layout: DocumentLayout): DocumentLayout {
  let attached = false;
  const pages = layout.pages.map((page, pageIndex) => {
    // The upright roots of a vertical page, by layer.
    const upright = new Map(page.layers.roots.flatMap(({ node, layer, coordinateSpace }) =>
      coordinateSpace === 'upright-physical' ? [[node.id, layer] as const] : []));
    // The coordinate spaces of the roots with revised lines (the sections of a
    // page may differ in their transform), by value.
    const spaces = new Map<string, { toPage: Matrix2DData; upright: boolean; extents: LineExtent[] }>();
    for (const geometry of lineGeometryForPage(layout, pageIndex)) {
      const { line, pointToPage, rootNodeId, rootPointToPage: toPage } = geometry;
      const uprightLayer = upright.get(rootNodeId);
      if (uprightLayer === 'header' || uprightLayer === 'footer'
        || !lineHasRevisionText(line) || isClippedAway(geometry)) continue;
      const extent = inverseMapAxisAlignedRect(toPage, transformRect(pointToPage, line.bounds));
      if (!extent) continue;
      const key = [uprightLayer !== undefined, toPage.a, toPage.b, toPage.c, toPage.d, toPage.e, toPage.f].join();
      const space = spaces.get(key) ?? { toPage, upright: uprightLayer !== undefined, extents: [] };
      spaces.set(key, space);
      space.extents.push(extent);
    }
    if (spaces.size === 0) return page;
    attached = true;
    const { geometry } = page.section;
    const changeBars: readonly ChangeBarLayout[] = Object.freeze([...spaces.values()].flatMap((space) => {
      const { marginLeft } = space.upright
        ? physicalSectionGeometry(geometry, page.sectionRegions[0]?.coordinateSpace.writingMode ?? 'horizontal-tb')
        : geometry;
      const xPt = Math.max(0, marginLeft - Math.min(CHANGE_BAR_DISTANCE_PT, marginLeft / 2));
      return mergeOverlapping(space.extents).map(({ yPt, heightPt }) => Object.freeze({
        bounds: Object.freeze(transformRect(space.toPage, { xPt, yPt, widthPt: CHANGE_BAR_WIDTH_PT, heightPt })),
      }));
    }));
    return Object.freeze({ ...page, changeBars });
  });
  return attached ? Object.freeze({ ...layout, pages: Object.freeze(pages) }) : layout;
}
