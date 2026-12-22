/**
 * ECMA-376 §17.13.5 tracked-change colours and rules of the markup view.
 *
 * The palette is the evidence-backed compatibility fact
 * (`WORD_TRACK_CHANGE_AUTHOR_PALETTE` / `WORD_TRACK_CHANGE_AUTHOR_COLORS` in
 * paint-compatibility.ts). The author → palette-index policy is deliberately
 * outside that claim, and is defined HERE as first appearance in document run
 * order over the main story: deterministic for one document across rebuilds,
 * variants, and the main/worker split (both walk the same projected body).
 * An author first seen outside the body walk (a header/footer/text-box story)
 * is appended on first lookup — still deterministic within a layout build,
 * because story acquisition order is itself deterministic.
 */

import {
  WORD_TRACK_CHANGE_AUTHOR_COLORS,
  WORD_TRACK_CHANGE_MOVE_COLOR,
  WORD_TRACK_CHANGE_NO_AUTHOR_COLOR,
  wordTrackChangeDecoration,
} from './paint-compatibility.js';
import type { RunTypographyAcquisitionInput } from './typography-input.js';
import type {
  ChangeBarLayout,
  DocumentLayout,
  LineLayout,
  ParagraphLayout,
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
  readonly rows?: readonly Readonly<{
    cells: readonly Readonly<{ content: readonly RevisionBlockShape[] }>[];
  }>[];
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

export function createRevisionAuthorColorResolver(
  body: readonly RevisionBlockShape[],
): RevisionAuthorColorResolver {
  const indexByAuthor = new Map<string, number>();
  const record = (author: string) => {
    if (author && !indexByAuthor.has(author)) indexByAuthor.set(author, indexByAuthor.size);
  };
  const walk = (elements: readonly RevisionBlockShape[]) => {
    for (const element of elements) {
      if (element.type === 'paragraph' && element.runs) {
        record(element.numberingMarkerShapeInput?.insertedBy ?? '');
        for (const run of element.runs) {
          record(run.typographyInput?.revision?.insertedBy ?? '');
          if (run.revision?.kind) record(run.revision.author ?? '');
        }
      } else if (element.type === 'table' && element.rows) {
        for (const row of element.rows) {
          for (const cell of row.cells) walk(cell.content);
        }
      }
    }
  };
  walk(body);
  return (author) => {
    if (!author) return WORD_TRACK_CHANGE_NO_AUTHOR_COLOR;
    record(author);
    const index = indexByAuthor.get(author)!;
    return WORD_TRACK_CHANGE_AUTHOR_COLORS[index % WORD_TRACK_CHANGE_AUTHOR_COLORS.length]!;
  };
}

/** ECMA-376 defines no bar geometry; the hairline weight is the fixed
 * convention claimed by the `word-track-change-bar` compatibility rule. */
const CHANGE_BAR_WIDTH_PT = 0.75;

function lineHasRevisionText(line: LineLayout): boolean {
  return line.placements.some(
    (placement) => placement.kind === 'text' && placement.revision !== undefined,
  );
}

function sliceRevisionLines(slice: ParagraphLayout | TableLayout): readonly LineLayout[] {
  if (slice.kind === 'paragraph') return slice.lines.filter(lineHasRevisionText);
  return slice.rows.flatMap((row) => row.cells.flatMap((cell) =>
    cell.blocks.flatMap((block) => sliceRevisionLines(block.layout))));
}

/**
 * Markup-view post-pass (`word-track-change-bar`): attach one margin bar per
 * line that retains revision content, centered in the left page margin. Pure
 * geometry translation over the completed body layers — no measurement, no
 * repagination — mirroring the §17.6.8 line-number composition pass. Pages
 * without revision lines are returned unchanged, and the default final-view
 * variant never runs this (its layouts carry no `changeBars` at all).
 */
export function attachTrackChangeBars(layout: DocumentLayout): DocumentLayout {
  let attached = false;
  const pages = layout.pages.map((page) => {
    const lines = page.layers.body.flatMap((node) => (
      node.kind === 'paragraph' || node.kind === 'table' ? sliceRevisionLines(node) : []
    ));
    if (lines.length === 0) return page;
    attached = true;
    const xPt = Math.max(0, page.section.geometry.marginLeft / 2 - CHANGE_BAR_WIDTH_PT / 2);
    const changeBars: readonly ChangeBarLayout[] = Object.freeze(lines.map((line) => Object.freeze({
      bounds: Object.freeze({
        xPt,
        yPt: line.bounds.yPt,
        widthPt: CHANGE_BAR_WIDTH_PT,
        heightPt: line.bounds.heightPt,
      }),
    })));
    return Object.freeze({ ...page, changeBars });
  });
  return attached ? Object.freeze({ ...layout, pages: Object.freeze(pages) }) : layout;
}
