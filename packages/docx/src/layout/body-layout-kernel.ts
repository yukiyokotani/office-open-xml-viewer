import type { FloatRect } from './float-wrap.js';
import type { LayoutParagraphBlock } from './layout-source-store.js';
import type { PageStoryDrawingExclusion, PageStoryTableExclusion } from './header-footer-reserve.js';
import type { SectionLayoutContext } from '../layout-context.js';
import type { LayoutOptions } from './options.js';
import type {
  ParagraphFragmentation,
  ParagraphFragmentCursor,
} from './paragraph-pagination.js';
import type { TableFragmentCursor } from './table-pagination.js';
import type { BodyAdjacentTableGroupInput, BodyParagraphSourceInput } from './body-layout-input.js';
import type { HostFloatAnchor } from './anchor-line-deferral.js';
import type {
  BodyFlowRegistryDeltaPt,
  BodyFlowRegistrySnapshotPt,
  DeepReadonly,
  FloatRegistryEntryPt,
  LayoutRect,
  LayoutServices,
  ParagraphLayout,
  PointPt,
  SourceRef,
  StoryLayout,
  FlowContainer,
  NoteLayout,
  TableLayout,
} from './types.js';
import type { UprightBlockExclusionEntry, UprightBlockRegistration } from './upright-block-index.js';

/** A note can occur in multiple column bands of one physical page. */
export function noteBandKey(bandId: string, noteId: string): string {
  return JSON.stringify([bandId, noteId]);
}

export class NoteCapacityExceededError extends Error {
  readonly code = 'NOTE_CAPACITY_EXCEEDED' as const;

  constructor(
    readonly kind: 'footnote' | 'endnote',
    readonly pageIndex: number,
    readonly containerId: string,
  ) {
    super(`${kind} story exceeds ${containerId} on page ${pageIndex}`);
    this.name = 'NoteCapacityExceededError';
  }
}

/** Page-local acquisition coordinates supplied by the immutable paginator.
 * This value cannot open a page or choose a transition. */
export interface BodyAcquisitionLocation {
  readonly pageIndex: number;
  readonly columnIndex: number;
  readonly flowDomainId: string;
  readonly section: DeepReadonly<SectionLayoutContext>;
  readonly cursorPt: PointPt;
  readonly availableBounds: LayoutRect;
  /** The cursor is at the page's content start: the next block is the first
   * of its page, or of a column that starts there. */
  readonly opensPageColumn?: boolean;
  /** Height of the page's body, whatever stands on the page. */
  readonly pageExtentPt?: number;
  /** The side margins of the section the page opens with, where they are not
   * those of this one (word-page-anchor-region-registration). */
  readonly anchorMargins?: Readonly<{ marginLeft: number; marginRight: number }>;
}

export interface BodyLayoutSessionInput {
  readonly source: SourceRef;
  readonly section: DeepReadonly<SectionLayoutContext>;
  readonly initialLocation: BodyAcquisitionLocation;
  /** Lays the body out with `withoutFloatMoves` (compat-profile). */
  readonly withoutFloatMoves?: boolean;
}

export interface BodyParagraphAcquisitionInput {
  readonly input: Pick<BodyParagraphSourceInput, 'kind' | 'source' | 'textFrameMember'>;
  readonly location: BodyAcquisitionLocation;
  readonly availableInlineExtentPt: number;
  readonly suppressSpaceBefore: boolean;
  /** WORD_AUTOMATIC_COLUMN_TOP_SPACING: the part of the space before that the
   * space after left in the column above already gave. */
  readonly foldedSpaceBeforePt?: number;
  readonly continuation: ParagraphFragmentCursor;
  /** WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL: host-float keys (HostFloatAnchor)
   * whose anchor line moves on; acquired without their text wrap. */
  readonly deferredHostAnchorKeys?: readonly string[];
  /** WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL: host-float keys and the points
   * by which those floats rise to end at the body bottom. */
  readonly hostAnchorLiftsPt?: readonly (readonly [string, number])[];
  /** `word-vertical-section-upright-table-rewrapped-strip`: upright blocks
   * planned after this fragment (BodyLayoutSession.planUprightBlocks) whose
   * text exclusions this acquisition wraps around although they are not
   * registered yet, and below whose box the wrapped drawings it anchors
   * lie, as below a registered one. */
  readonly besideUprightBlocks?: UprightBlockRegistration;
}

export interface AdjacentTableGroupCursor {
  readonly tableIndex: number;
  readonly sourceRowIndex: number;
  readonly tableCursor?: TableFragmentCursor;
}

/**
 * Entry into the next owner segment of a table projected into cell-owner runs
 * (table-owner-runs.ts). `same-region`: the previous segment completed and
 * this one starts in the same flow region, so the paginator must not open a
 * new region. `fresh-region`: this segment's start moved to a new region, so
 * it continues the source table there and repeats its header rows.
 */
export type OwnerSegmentEntry = 'same-region' | 'fresh-region';

export type BodyTableContinuationCursor =
  | Readonly<{
      kind: 'table';
      cursor: TableFragmentCursor;
      floatingContinuationFrame?: 'fresh-text' | 'authored';
      /** How far a floating table that must not overlap was moved right. */
      floatingMovedRightPt?: number;
      ownerSegmentEntry?: OwnerSegmentEntry;
    }>
  | Readonly<{
      kind: 'adjacent-table-group';
      cursor: AdjacentTableGroupCursor;
      floatingContinuationFrame?: 'fresh-text';
      ownerSegmentEntry?: OwnerSegmentEntry;
    }>;

export interface BodyTableAcquisitionInput {
  readonly input: Readonly<{ kind: 'table'; source: SourceRef }> | BodyAdjacentTableGroupInput;
  readonly location: BodyAcquisitionLocation;
  /** Initial insertion reference of this fragment in this flow region.
   * Same-region wrap retries advance location without moving an empty
   * paragraph's nominal anchor. New regions/fragments acquire a new reference. */
  readonly unwrappedLocation?: BodyAcquisitionLocation;
  readonly availableInlineExtentPt: number;
  readonly availableBlockExtentPt: number;
  readonly freshPageBlockExtentPt: number;
  /** Whether flow content already occupies the current page. */
  readonly pageHasContent?: boolean;
  /** The current page's reserved body interval has zero extent: a header or
   * footer covers the body area (#2443, LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP). */
  readonly emptyBodyInterval?: true;
  /** WORD_BODY_TABLE_AT_STORY_TABLE: the positioned header and footer tables
   * of the page, by occurrence id. `fit` is absent for the first request. A
   * fragment that finds no room below them is then asked for `above` (the
   * rows that end before them) and, on an empty page only, for `below` (one
   * row that runs past the body below them) and for `over`. */
  readonly pageStoryTables?: Readonly<{ ids: readonly string[]; fit?: 'above' | 'below' | 'over' }>;
  /** The fragment starts a page, in its first column, whose reserved body
   * interval is positive but narrower than the margins give, because a
   * header or footer story extends past its margin
   * (WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT). `clipped`: the fragment keeps
   * the ordinary page-end clip there (its footnotes lie below the band). */
  readonly storyNarrowedPageStart?: 'whole-row' | 'clipped';
  /** The page holds a section region of more than one column
   * (WORD_OVER_BAND_CELL_UNIT is measured on pages of one column only). */
  readonly multiColumnPage?: true;
  /** The page holds a committed footnote reserve (WORD_OVER_BAND_CELL_UNIT
   * keeps the band-end clip there, as the note band begins below it). */
  readonly footnoteReservePage?: true;
  /** Whether the block before the table in source order is a keepNext
   * paragraph (§17.3.1.15), which the paginator keeps with the table. */
  readonly followsKeepWithNext?: boolean;
  /** The fragment starts a column that is no shorter than the next page's:
   * rows kept together gain nothing there (WORD_KEEP_NEXT_ROW). */
  readonly startsFullRegion?: true;
  /** WORD_KEEP_NEXT_ROW: the fragment ends before this row. */
  readonly breakBeforeRowIndex?: number;
  /** Whether no further column of the page follows the current one. */
  readonly lastColumnOfPage?: boolean;
  /** Where the section region of the current column starts on this page. */
  readonly flowRegionStartBlockPt?: number;
  /** `word-vertical-section-upright-block-table`: the text exclusions of the
   * wrapped drawings that the paragraph fragment before the table anchors,
   * in section-logical page points, when the table is planned with that
   * fragment (BodyLayoutSession.planUprightBlocks) before the fragment and
   * its drawings are committed. */
  readonly precedingDrawings?: readonly LayoutRect[];
  readonly cursor?: BodyTableContinuationCursor;
}

export interface AcquiredParagraphBlock {
  readonly layout: ParagraphLayout;
  /** Reacquire only carried drawings when their paragraph adds a note reserve. */
  readonly layoutWithCarriedNoteMarginBottom?: (marginBottomPt: number) => ParagraphLayout;
  readonly blockExtentPt: number;
  readonly fragmentation: ParagraphFragmentation;
  /** True when this mark's line box occupies a §17.6.5 document-grid cell. */
  readonly markOnLineGrid?: boolean;
  /** Off-grid automatic-multiple extra space below the mark's single line. */
  readonly markMultipleLeadingPt?: number;
  /** Grid-only leading below a mark's own natural/authored box. */
  readonly markGridAfterLeadingPt?: number;
  /** WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL: host-owned wrapping floats by
   * anchor line; present only where the rule applies and a float exists. */
  readonly hostFloatsByLine?: readonly (readonly HostFloatAnchor[])[];
  readonly flowRegistryDelta?: BodyFlowRegistryDeltaPt;
  /** `word-vertical-section-upright-block-table`: the wrapped drawings of
   * this acquisition whose text exclusion was registered when the page
   * started, with the geometry the acquisition gives them, and whether that
   * differs from what was registered (a drawing of an earlier paragraph,
   * positioned from its text, was not known then, or the drawing's own size
   * was fitted to its text). The paginator pins them (body-paginator.ts). */
  readonly uprightDrawingPins?: readonly Readonly<{
    occurrenceId: string; pin: UprightDrawingPin; differs: boolean;
  }>[];
  readonly placement?: Readonly<{
    coordinateSpace: 'logical-body';
    xPt: number;
    yPt: number;
    sectionFlowOwnership: 'host-flow' | 'page';
  }>;
  /** §17.3.1.11 admits identical adjacent framePr members with their owner. */
  readonly retainedFootnoteReferenceIds?: readonly string[];
  readonly relocationBlockExtentPt?: number;
  /** Owner of a text-anchored frame group: the facts the paginator needs to
   * carry the frame to its page start (WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH). */
  readonly frameCarry?: FrameCarryObservation;
}

/** One text-anchored frame group as placed in a pass. */
export type FrameCarryObservation = Readonly<{
  /** Frame group identity, stable across passes. */
  key: string;
  /** The run of consecutive framed paragraphs the group belongs to. */
  runKey: string;
  paragraphSource: SourceRef;
  /** Placed at a carried first-placement position in this pass. */
  frozen: boolean;
  bounds: Readonly<{ xPt: number; yPt: number; widthPt: number; heightPt: number }>;
  exclusionBounds: Readonly<{ xPt: number; yPt: number; widthPt: number; heightPt: number }>;
  exclusionMode: 'square' | 'topAndBottom';
  /** As on the registry entry (FloatRegistryEntryPt). */
  avoidedByTablesAfter?: number;
}>;

export interface AcquiredTableBlock {
  readonly layout: TableLayout;
  readonly blockExtentPt: number;
  /** Retained table height beyond an Office-clipped page band. */
  readonly unpaintedOverflowPt?: number;
  /** The physical page ends with the fragment: a whole row placed past a
   * story-narrowed band (WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT), or a part
   * of kept rows longer than a column (WORD_KEEP_NEXT_ROW). */
  readonly endsPhysicalPage?: true;
  /** The notes of the fragment start on the following page: on a page of
   * their own (`note-page`, WORD_OVER_BAND_CELL_UNIT), or at the foot of the
   * page the body goes on with (`next-page`,
   * WORD_REPEATED_HEADER_ROW_ADMISSION before mode 15). */
  readonly deferCellFootnote?: 'note-page' | 'next-page';
  /** Clipped at the band end because a row's authored exact or atLeast track
   * exceeds every band (table-pagination.ts TableFragmentResult). */
  readonly clipsAuthoredTrack?: true;
  readonly nextCursor?: BodyTableContinuationCursor | null;
  readonly flowRegistryDelta?: BodyFlowRegistryDeltaPt;
  /** Host-flow extent below the cursor occupied by a zero-advance owner,
   * charged with its footnote reserve exactly like a placed paragraph frame. */
  readonly relocationBlockExtentPt?: number;
  readonly requiresFreshFlowRegion?: boolean;
  /** With requiresFreshFlowRegion: the fresh region must start a new page,
   * not the next column. */
  readonly requiresFreshPage?: boolean;
  /** The least extent in which the row that the fragment ends before is cut
   * (table-pagination.ts TableFragmentResult). */
  readonly minimumRowExtentPt?: number;
  /** WORD_KEEP_NEXT_ROW: the table ends here, and the block after it is kept
   * with its rows from this one on. */
  readonly keptRowsStartIndex?: number;
  readonly retryAtBlockStartPt?: number;
  /** WORD_BODY_TABLE_AT_STORY_TABLE: the rows after this fragment are tried
   * further down the same region first. */
  readonly continuesInRegion?: true;
  /** `word-vertical-section-upright-block-table`: what accepting this
   * fragment adds to the page's upright blocks
   * (BodyLayoutSession.commitUprightBlocks). */
  readonly uprightBlocks?: UprightBlockRegistration;
  /** `word-vertical-section-upright-block-table`: where the placed
   * fragment's box ends along the block axis. It charges no flow advance,
   * so the footnotes it refers to are admitted against this. */
  readonly uprightBlockEndPt?: number;
  /** `word-vertical-section-upright-block-table`: the fragment's block lies
   * over a column laid out before its own. Registered when the page's layout
   * starts (commitUprightBlocks), it makes the text of that column flow
   * around the block and the table take this position again. */
  readonly uprightPagePin?: UprightBlockRegistration;
  readonly placement?: Readonly<{
    coordinateSpace: 'logical-body' | 'upright-physical';
    xPt: number;
    yPt: number;
    sectionFlowOwnership?: 'host-flow' | 'page';
  }>;
}

/** Immutable source cut, independent of a prior column's shaped line index. */
export interface NoteSourceContinuation {
  readonly blockIndex: number;
  readonly paragraph: ParagraphFragmentCursor;
}

export interface StoryLayoutAcquisitionInput {
  readonly sourceStart?: NoteSourceContinuation;
  /** Section occurrence selecting this header/footer. Direct root acquisition
   * defaults to source ownership; production page composers supply the section. */
  readonly pageStoryOwner?: string;
  readonly source: SourceRef;
  readonly pageIndex: number;
  /** A selected page story already knows its displayed numbering, including
   * section restarts on pages not observed by the previous pagination pass. */
  readonly pageNumber?: Readonly<{ displayNumber: number; format: import('@silurus/ooxml-core').NumberFormat }>;
  readonly section: DeepReadonly<SectionLayoutContext>;
  readonly container: FlowContainer;
  /**
   * The translation its composer applies to the laid-out story (a header,
   * footer or note band), when known before layout. Content only a page
   * position places then resolves on the page through it: a header/footer
   * root cell-owner host anchored to the page or margin states its wrap
   * exclusion in story coordinates through its inverse, and the §17.4.57
   * positioned tables of story tables are given final frames through it.
   */
  readonly bandTranslationPt?: Readonly<{ xPt: number; yPt: number }>;
  /**
   * The destination page's page and margin rectangles stated in this story's
   * own coordinates, when its composer knows the transform that places the
   * laid-out story (a text box: its anchor offset, autofit shift, orientation
   * and final drawing placement; story-page-frames.ts). Positioned tables of
   * its tables then resolve against them in story coordinates and move with
   * every later transform of the story, like its other content.
   */
  readonly pageFrames?: Readonly<{ page: LayoutRect; margin: LayoutRect }>;
  /**
   * `false` lays a footer out to find its band: its page- or margin-anchored
   * frame paragraphs are placed but register no wrap exclusion
   * (WORD_FOOTER_PAGE_FRAME_FIXED_BAND).
   */
  readonly pagePlacedFrameWrap?: false;
  /** WORD_HEADER_ANCHOR_WRAP: drawings of this header or footer over lines
   * before their paragraph, in the story's coordinates where an earlier layout
   * of it placed them. They keep that place and wrap the whole story. */
  readonly settledDrawings?: readonly FloatRect[];
  /**
   * `word-vertical-section-upright-block-table`: the text exclusions of the
   * destination page's upright block tables, in this story's coordinates
   * (the page's through the inverse of `bandTranslationPt`). Each paragraph
   * of the story wraps around those its lines can meet, as a body paragraph
   * does (production-body-layout.ts addUprightBlockExclusionFloats). Only
   * document-end notes, laid out where they are painted, carry them
   * (NoteLayoutAcquisitionInput.wrapsUprightBlocks).
   */
  readonly uprightExclusions?: readonly UprightBlockExclusionEntry[];
  /** Results of the page's reference fields (reference-fields.ts), for a
   * header, a footer and the text boxes in them. */
  readonly references?: import('./runtime-state.js').ReferenceResults;
  /** The caller takes a layout that names no page, and names the blocks that
   * the page shows (shared-page-story.ts pageStoryOccurrence). */
  readonly acrossPages?: true;
}

export interface NoteLayoutAcquisitionInput {
  /** Page-wide area only: the first column's measured separator advance,
   * retained as a blank top band in another column. No separator is acquired
   * or painted there; its text width must not change the shared top edge. */
  readonly blankLeadingAdvancePt?: number;
  readonly sourceStart?: NoteSourceContinuation;
  readonly kind: 'footnote' | 'endnote';
  readonly referenceIds: readonly string[];
  readonly pageIndex: number;
  readonly section: DeepReadonly<SectionLayoutContext>;
  readonly container: FlowContainer;
  readonly firstOnPage: boolean;
  /** The first note on this page resumes a note begun on an earlier page. */
  readonly continuing?: boolean;
  /** The page of a note's reference where that is an earlier page. A PAGE
   * field of a note shows the number of that page on every page the note
   * goes on (Windows Word, compatibility modes 14 and 15, footnotes over two
   * and three pages and document-end endnotes). */
  readonly referencePageIndexOf?: (id: string) => number | undefined;
  /**
   * Present when the container already states the notes' final page
   * position (document-end endnotes are laid out where they are painted):
   * each note story's band translation, the identity there, so the
   * positioned tables of its tables resolve on the page
   * (`StoryLayoutAcquisitionInput.bandTranslationPt`). Footnotes are stacked
   * after layout and omit it. Note-root tables elect no cell-owner carrier
   * (table-owner-runs.ts tableRowsElectCarriers).
   */
  readonly bandTranslationPt?: Readonly<{ xPt: number; yPt: number }>;
  /**
   * `word-vertical-section-upright-block-table`: the notes continue the
   * flow of the current page, and their separator and lines wrap around
   * the page's upright block tables as body text does. Requires
   * `bandTranslationPt` (the notes' final page position); document-end
   * endnotes only.
   */
  readonly wrapsUprightBlocks?: true;
  /**
   * Footnotes: the page-final flow top a previous pass composed for a note
   * whose story is band dependent, keyed by noteBandKey (header-footer-reserve.ts
   * `footnoteTopsPt`; for a continued tail, moved by its source cut). That
   * note's story is laid out with the band that moves its flow top there,
   * the translation composition then applies to its retained content.
   */
  readonly plannedTopsPt?: Readonly<Record<string, number>>;
}

export interface FollowingBodyBlockMeasurementInput {
  readonly input: Readonly<{ kind: 'paragraph'; source: SourceRef }>
    | BodyTableAcquisitionInput['input'];
  readonly location: BodyAcquisitionLocation;
  readonly availableInlineExtentPt: number;
  /** Footnote reserve of the references in the keep set before this block,
   * which are not admitted yet. A table is placed in the block extent left
   * after them, as when the flow reaches it
   * (`word-vertical-section-upright-block-table`). */
  readonly precedingFootnoteReservePt?: number;
  /** Block extent of a fresh page, as given to measureTable. */
  readonly freshPageBlockExtentPt?: number;
  /** As given to measureTable. */
  readonly lastColumnOfPage?: boolean;
  /** The wrapped drawings the keep set before this block anchors, which are
   * not committed yet (BodyTableAcquisitionInput.precedingDrawings). Given
   * for a table only: a paragraph does not read them. */
  readonly precedingDrawings?: readonly LayoutRect[];
  /** The floats the keep set before this block anchors, which are not
   * committed yet and which this block wraps around. */
  readonly precedingFloats?: readonly FloatRegistryEntryPt[];
  readonly suppressSpaceBefore?: boolean;
}

export interface FollowingBodyBlockMeasurement {
  /** Paragraph only: the floats it anchors here, in the coordinates of the page. */
  readonly floats?: readonly FloatRegistryEntryPt[];
  readonly fullExtentPt: number;
  readonly leadContentExtentPt: number;
  /** WORD_AUTO_MULTIPLE_LINE_PAGE_FIT: `leadContentExtentPt` where the page
   * has a footnote area or the flow ends above the body bottom (the line's
   * overhang is not admitted there); absent when the same. */
  readonly reservedLeadContentExtentPt?: number;
  /** `word-vertical-section-upright-block-table`: where the box of an
   * upright block table (with the tables that run on from it) ends along
   * the block axis when it starts here. */
  readonly uprightBlockEndPt?: number;
  /** Retained first-line slice for reservation-aware grid admission. Only
   * acquired for grid lines; later paragraph decoration is excluded. */
  readonly leadGridParagraph?: ParagraphLayout;
  /** All lines of the whole paragraph, before the first-line slice. */
  readonly wholeParagraphHasPlacements?: boolean;
  /** References painted when the complete block is retained with a keep chain. */
  readonly fullFootnoteReferenceIds?: readonly string[];
  /** References painted by the first indivisible content admitted with keepNext. */
  readonly leadFootnoteReferenceIds?: readonly string[];
  /** Paragraph only, when more than its first line: the extent and references
   * of the first fragment its keepLines or widow control place on a page. */
  readonly keptLeadExtentPt?: number;
  /** Paragraph only (WORD_KEEP_NEXT_SPLIT). */
  readonly lineCount?: number;
  /** `keptLeadExtentPt` at a reserved page bottom, as `reservedLeadContentExtentPt`. */
  readonly reservedKeptLeadExtentPt?: number;
  /** That fragment, for the selector's grid and vertical admission. */
  readonly keptLeadParagraph?: ParagraphLayout;
  readonly keptLeadCompletes?: boolean;
  readonly keptLeadFootnoteReferenceIds?: readonly string[];
  /** The block does not start in this flow region after the keep set before
   * it, whatever block extent is left: its extents are those it has in a
   * fresh region, and a keep set ending with it starts there too
   * (`word-vertical-section-upright-block-table`). */
  readonly startsFreshRegion?: true;
  /** Table only: every row is kept with the next, so that the block after the
   * table belongs to the keep set too (WORD_KEEP_NEXT_ROW). */
  readonly keptWithNextBlock?: true;
  /** Table only: placed under WORD_KEEP_NEXT_BEFORE_TABLE. */
  readonly keptAboveRows?: true;
  /** Table only, with startsFreshRegion: its rows start the next page, not the
   * next column (WORD_KEEP_NEXT_ROW). */
  readonly startsFreshPage?: true;
  /** Paragraph only: the text exclusions of the wrapped drawings it anchors
   * (uprightPrecedingDrawings), which its keep set is not committed with. */
  readonly precedingDrawings?: readonly LayoutRect[];
  /** Paragraph only: page-owned drawing occurrence keys anchored on each
   * measured line, so keepNext can honour an anchor-line deferral. */
  readonly pageOwnedAnchorKeysByLine?: readonly (readonly string[])[];
  /** Paragraph only: host-owned wrapping floats by line, measured at the
   * lookahead location (see AcquiredParagraphBlock.hostFloatsByLine). */
  readonly hostFloatsByLine?: readonly (readonly HostFloatAnchor[])[];
}

/** First-placement geometry of a carried paragraph-relative drawing. */
export type CarriedHostAnchor = Readonly<{
  bounds: Readonly<{ xPt: number; yPt: number; widthPt: number; heightPt: number }>;
  exclusionBounds: Readonly<{ xPt: number; yPt: number; widthPt: number; heightPt: number }>;
  horizontalOwnership?: 'page' | 'host';
  verticalOwnership?: 'page' | 'host';
  wrap: 'square' | 'tight' | 'through' | 'topAndBottom';
  wrapSide?: string | null;
  wrapDistances?: Readonly<{ topPt: number; rightPt: number; bottomPt: number; leftPt: number }>;
  wrapPolygon?: readonly Readonly<{ xPt: number; yPt: number }>[];
  topEdgeInclusiveFromYPt?: number;
  anchorLineExemptTopPt?: number;
}>;

export interface PageAnchorPrescanInput {
  readonly anchors: readonly (
    | Readonly<{
        kind: 'drawing';
        occurrenceId: string;
        paragraphSource: SourceRef;
        /** The side margins of the anchor's section, which its relative width
         * counts from, where they are not those of `location`. */
        sectionMargins?: NonNullable<BodyAcquisitionLocation['anchorMargins']>;
      }>
    | Readonly<{
        kind: 'floating-table';
        occurrenceId: string;
        tableSource: SourceRef;
        bounds: Readonly<{ xPt: number; yPt: number; widthPt: number; heightPt: number }>;
      }>
    | Readonly<{
        /** WORD_LATER_ANCHOR_EARLIER_LINE_WRAP: a paragraph-relative drawing
         * pinned on this page with its first-placement geometry. */
        kind: 'host-drawing';
        occurrenceId: string;
        paragraphSource: SourceRef;
        carry: CarriedHostAnchor;
      }>
    | Readonly<{
        /** WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH: a text-anchored frame carried
         * from a previous pass with its first-placement geometry. */
        kind: 'frame';
        occurrenceId: string;
        paragraphSource: SourceRef;
        carry: FrameCarryObservation;
      }>
  )[];
  readonly location: BodyAcquisitionLocation;
  readonly availableInlineExtentPt: number;
  /** `word-vertical-section-upright-block-table`: the drawings of this page
   * that are registered with the geometry an earlier layout of the page
   * acquired for them, instead of being placed here
   * (AcquiredParagraphBlock.uprightDrawingPins); their paragraphs place them
   * exactly there. */
  readonly drawingPins?: ReadonlyMap<string, UprightDrawingPin>;
}

/** `word-vertical-section-upright-block-table`: the frame, text exclusion
 * and wrap polygon a paragraph's acquisition gave a drawing whose exclusion
 * is registered when its page starts, in section-logical page points. */
export type UprightDrawingPin = Readonly<{
  bounds: LayoutRect;
  exclusionBounds: LayoutRect;
  wrapPolygon?: readonly PointPt[];
}>;

export interface LineNumberGlyphMetrics {
  readonly widthPt: number;
  readonly ascentPt: number;
  readonly descentPt: number;
  readonly font?: string;
}

export interface BodyLayoutSession {
  readonly hasPaginationFields: boolean;
  /** Automatic eachPage footnote numbers applied by this pass, for cycle recovery. */
  readonly eachPageFootnoteNumbers?: ReadonlyMap<string, number>;
  measureParagraph(request: BodyParagraphAcquisitionInput): AcquiredParagraphBlock;
  measureLeadingColumnBreakLine?(
    line: LayoutParagraphBlock,
    source: SourceRef,
    location: BodyAcquisitionLocation,
  ): number;
  /** WORD_PAGE_BREAK_LINE_OCCUPANCY: every family is one the font demand of
   * visible content names (rendered or theme families), so the break line is
   * measured with a face main also loads. */
  breakLineFamiliesDemanded?(families: readonly string[]): boolean;
  /** WORD_PAGE_BREAK_LINE_OCCUPANCY: the location's page holds a float wrap
   * exclusion of any kind anywhere, which could move or shorten the break
   * line's probe. */
  breakLineProbeObstructed?(location: BodyAcquisitionLocation): boolean;
  measureTable(request: BodyTableAcquisitionInput): AcquiredTableBlock;
  /** B1 story acquisition. Optional only for synthetic body-only kernels. */
  layoutStory?(request: StoryLayoutAcquisitionInput): StoryLayout;
  /** B1 note acquisition. Optional only for synthetic body-only kernels. */
  layoutNotes?(request: NoteLayoutAcquisitionInput): readonly NoteLayout[];
  measureFollowingBlock(request: FollowingBodyBlockMeasurementInput): FollowingBodyBlockMeasurement;
  prescanPageAnchors?(request: PageAnchorPrescanInput): BodyFlowRegistryDeltaPt | null;
  measureLineNumberGlyph(text: string): LineNumberGlyphMetrics;
  resetPageAcquisition(location: BodyAcquisitionLocation): void;
  /** Registers the page's positioned header and footer tables
   * (WORD_HEADER_FOOTER_POSITIONED_TABLE) and the wrapped drawings of its
   * header (WORD_HEADER_ANCHOR_WRAP) before its body is laid out. */
  registerPageStoryTables?(tables: readonly PageStoryTableExclusion[], drawings?: readonly PageStoryDrawingExclusion[]): void;
  moveAcquisitionCursor(location: BodyAcquisitionLocation): void;
  /** What takes the page's float registries back to their present content
   * (`word-text-table-earlier-line-push`). */
  capturePageAcquisition?(): () => void;
  flowRegistrySnapshot(): BodyFlowRegistrySnapshotPt;
  commitFlowRegistryDelta(delta: BodyFlowRegistryDeltaPt): void;
  /**
   * `word-vertical-section-upright-block-table`: the upright block tables
   * that are placed whole on this page if the flow reaches `request.input`
   * at `request.location`, or null when that table is not such a block or is
   * not placed whole there. Reads the page's upright blocks and changes
   * nothing; the paginator commits the result once the paragraph fragment
   * before the table is accepted wrapped around it.
   */
  planUprightBlocks?(request: BodyTableAcquisitionInput): UprightBlockRegistration | null;
  /** Registers accepted upright blocks on the current page. */
  commitUprightBlocks?(registration: UprightBlockRegistration): void;
  /** `word-vertical-section-upright-block-table`: the far block edge of the
   * upright blocks registered on the current page (negative infinity when
   * there is none). They add no flow advance, so the flow position alone
   * does not say how far the page's content reaches. */
  uprightOccupiedBlockEndPt?(): number;
  /** The far block edge of the current page's upright text exclusions
   * (UprightBlockPageIndex.exclusionBlockEndPt): past it no text meets them. */
  uprightExclusionBlockEndPt?(): number;
  /** `word-vertical-section-upright-footnote-band`: the current page's
   * upright text exclusions whose far block edge lies past `blockFromPt` and
   * whose inline extent touches [`inlineStartPt`, `inlineEndPt`]
   * (uprightBlockExclusionsAhead), as section-logical rectangles. */
  uprightExclusionsAhead?(blockFromPt: number, inlineStartPt: number, inlineEndPt: number): readonly LayoutRect[];
  /** `word-vertical-section-upright-block-table`: whether endnote `id` is
   * text that wraps around the page's upright blocks
   * (NoteLayoutAcquisitionInput.wrapsUprightBlocks): plain text with text
   * separators, in a document that anchors no drawing, frame or floating
   * table in any story. */
  endnoteFlowsAroundUprightBlocks?(id: string): boolean;
}

/** Document-private acquisition adapter. Page construction and transition
 * policy are intentionally absent from this interface. */
export interface BodyLayoutKernel {
  openBodyLayoutSession(
    input: BodyLayoutSessionInput,
    services: LayoutServices,
    options: LayoutOptions,
  ): BodyLayoutSession;
}
