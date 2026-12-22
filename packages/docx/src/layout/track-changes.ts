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
import { composeAffine, mapAffinePoint, translationAffine } from './affine.js';
import { tableCellBlockPlacement } from './table-cell-placement.js';
import type { RunTypographyAcquisitionInput } from './typography-input.js';
import type { LayoutBlockRepository } from './layout-source-store.js';
import type {
  ChangeBarLayout,
  DocumentLayout,
  LineLayout,
  Matrix2DData,
  ParagraphLayout,
  PointPt,
  SourceRef,
  TableLayout,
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

function lineHasRevisionText(line: LineLayout): boolean {
  return line.placements.some(
    (placement) => placement.kind === 'text' && placement.revision !== undefined,
  );
}

type VerticalExtent = Readonly<{ yPt: number; heightPt: number }>;

/** The vertical extent on the page of every revision line of a paragraph or
 * table, whose coordinates `toPage` maps to the page. The lines of a cell are
 * in the coordinates of its block, which is placed as paint places it
 * (canvas-table.ts). */
function revisionLineExtents(
  node: ParagraphLayout | TableLayout,
  toPage: Matrix2DData = translationAffine(0, 0),
): readonly VerticalExtent[] {
  if (node.kind === 'paragraph') {
    return node.lines.filter(lineHasRevisionText).map(({ bounds }) => {
      // (A line of rotated cell text runs down the page.)
      const from = mapAffinePoint(toPage, bounds).yPt;
      const to = mapAffinePoint(toPage, {
        xPt: bounds.xPt + bounds.widthPt, yPt: bounds.yPt + bounds.heightPt,
      }).yPt;
      return { yPt: Math.min(from, to), heightPt: Math.abs(to - from) };
    });
  }
  const placed = (child: ParagraphLayout | TableLayout, at: PointPt, space: Matrix2DData) =>
    revisionLineExtents(child, composeAffine(space, translationAffine(
      at.xPt - child.flowBounds.xPt, at.yPt - child.flowBounds.yPt,
    )));
  const inCells = node.rows.flatMap((row) => row.cells.flatMap((cell) => {
    if (cell.verticalMerge === 'continue' && cell.visualMergeOwnership !== 'continuation') return [];
    const rotated = cell.verticalText && composeAffine(toPage, cell.verticalText.transform);
    return cell.blocks.flatMap((block) => rotated
      ? placed(block.layout, { xPt: cell.contentBounds.xPt, yPt: block.offsetPt }, rotated)
      : placed(block.layout, tableCellBlockPlacement(cell, block), toPage));
  }));
  // A resolved floating table is placed on the page itself.
  return [...inCells, ...(node.resolvedFloatingTables ?? []).flatMap((floating) =>
    placed(floating.child, floating, translationAffine(0, 0)))];
}

/** One extent for lines that lie side by side, as those of the cells of a row
 * do; lines that only touch keep their own. */
function mergeOverlapping(extents: readonly VerticalExtent[]): readonly VerticalExtent[] {
  const merged: VerticalExtent[] = [];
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
 * line of the body, header or footer that retains revision content, centered
 * in the left page margin; lines side by side share one. Pure geometry
 * translation over the completed layers — no measurement, no repagination —
 * mirroring the §17.6.8 line-number composition pass. Pages
 * without revision lines are returned unchanged, and the default final-view
 * variant never runs this (its layouts carry no `changeBars` at all).
 */
export function attachTrackChangeBars(layout: DocumentLayout): DocumentLayout {
  let attached = false;
  const pages = layout.pages.map((page) => {
    const lines = mergeOverlapping([page.layers.header, page.layers.body, page.layers.footer].flatMap(
      (nodes) => nodes.flatMap((node) =>
        node.kind === 'paragraph' || node.kind === 'table' ? revisionLineExtents(node) : []),
    ));
    if (lines.length === 0) return page;
    attached = true;
    const xPt = Math.max(0, page.section.geometry.marginLeft / 2 - CHANGE_BAR_WIDTH_PT / 2);
    const changeBars: readonly ChangeBarLayout[] = Object.freeze(lines.map((line) => Object.freeze({
      bounds: Object.freeze({
        xPt,
        yPt: line.yPt,
        widthPt: CHANGE_BAR_WIDTH_PT,
        heightPt: line.heightPt,
      }),
    })));
    return Object.freeze({ ...page, changeBars });
  });
  return attached ? Object.freeze({ ...layout, pages: Object.freeze(pages) }) : layout;
}
