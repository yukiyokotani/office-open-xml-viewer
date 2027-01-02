// The options of paragraph and text box acquisition.
import type { ParagraphLayoutContext } from '../layout-context.js';
import type {
  ParagraphMeasurementEnvironment,
  ParagraphPlacement as MeasurementPlacement,
  TextMeasurer,
} from '../paragraph-measure.js';
import type { TextBoxAcquisitionInput } from './textbox-input.js';
import type { ParagraphBorderEdges } from './paragraph-border-adjacency.js';
import type { AnchorReferenceFramesInput } from './anchor-frame.js';
import type { StoryPageFrames } from './story-page-frames.js';
import type { UprightBlockPageIndex } from './upright-block-index.js';
import type {
  DrawingMLCollisionEntryPt,
  LayoutRect,
  SourceRef,
  StoryLayout,
  FlowContainer,
  WrapExclusion,
} from './types.js';

export interface ParagraphAcquisitionOptions {
  readonly id: string;
  readonly source: SourceRef;
  readonly flowDomainId: string;
  readonly ordinaryFlow: boolean;
  readonly context: ParagraphLayoutContext;
  readonly placement: MeasurementPlacement;
  readonly measurer: TextMeasurer;
  readonly environment: ParagraphMeasurementEnvironment;
  readonly exclusions: readonly WrapExclusion[];
  /** Effective prior DrawingML objects in this flow domain. */
  readonly anchorCollisions?: readonly DrawingMLCollisionEntryPt[];
  /** `word-vertical-section-upright-block-table`: the page's upright block
   * tables, and the boxes of tables planned after this paragraph that its
   * drawings have to clear as well. A wrapped drawing the paragraph anchors
   * is moved along the inline axis to lie below every such box it would
   * cover (uprightDrawingMovePt); how that move and the
   * paragraph's own anchor reflow are resolved together is stated at
   * AnchorReflowMoves. */
  readonly uprightTables?: Readonly<{
    index: UprightBlockPageIndex | undefined;
    planned?: readonly LayoutRect[];
    /** How far past a table's far edge a drawing moved along the block
     * axis lies (UprightDrawingLimits.tableClearancePt). */
    clearancePt: number;
  }>;
  /** Set by acquireParagraphResult only, for one reflow pass. */
  readonly anchorReflowMoves?: AnchorReflowMoves;
  /** Set by acquireParagraphResult only: the exclusions the pass measured
   * its lines against, when an upright block table's is among them
   * (planMeasuredLines). */
  readonly uprightTableWrapExclusions?: readonly WrapExclusion[];
  /** Present only while acquiring a paragraph hosted by a table cell. */
  readonly anchorCellBounds?: LayoutRect;
  /** The authored content height of that cell (0 when it has none): the
   * height of the cell box a horizontal-section layoutInCell anchor aligns
   * in before the anchor grows it to its own extent
   * (`word-layout-in-cell-reference-box`). Null when the cell has no cell
   * box (table-acquisition.ts layoutInCellAnchorCellHeightPt). */
  readonly anchorCellContentHeightPt?: number | null;
  /** The cell is a fragment of a row split across pages: an overlay keeps
   * the frames it had before `word-layout-in-cell-reference-box`. */
  readonly anchorCellSplitRow?: boolean;
  /** The cell is in a row of exact height (WORD_ROTATED_CELL_FLOATING_PICTURE). */
  readonly anchorCellExactRow?: boolean;
  /** WORD_STORY_VML_PAGE_POSITION: the bottom of the body text area above
   * the page's notes, the bottom of the margin frame of a page-positioned
   * note shape. Present only for a body paragraph hosting one. */
  readonly storyAnchorMarginBottomPt?: number;
  /** The same frame for markup-only note shapes carried by a body paragraph. */
  readonly carriedNoteMarginBottomPt?: number;
  /** Effective enclosing fill, retained only for automatic text-color resolution. */
  readonly containerShading?: string | null;
  /** Layout-owned §17.3.1.7 edge selection for adjacent/sliced border boxes. */
  readonly paragraphBorderEdges?: ParagraphBorderEdges;
  /** Positioned frame members use centered strokes and their own gap model. */
  readonly frameGroupMember?: true;
  /** Final flow reservation; may exceed w:after when a bottom border owns more space. */
  readonly trailingExtentPt?: number;
  /** The measurement starts after a consumed line boundary on another flow slice. */
  readonly continuesFromPrevious?: boolean;
  /** Exact paragraph occurrence offset corresponding to the continuation boundary. */
  readonly sourceRangeStart?: number;
  /** More than any region the lines after the boundary are paginated into can
   * hold: the lines further on may be left out (paragraph-resume.ts). */
  readonly continuedExtentPt?: number;
  readonly anchorFrames?: Readonly<Pick<
    AnchorReferenceFramesInput,
    'page' | 'margin' | 'column' | 'pageParity' | 'pageBandDistances'
  >>;
  /** The side margins of the section the page opens with, where they are not
   * those of `anchorFrames` (word-page-anchor-region-registration). */
  readonly pageOpeningMargins?: Readonly<{ marginLeft: number; marginRight: number }>;
  /** Real page and enclosing column frames for page-positioned story VML. */
  readonly storyAnchorFrames?: ParagraphAcquisitionOptions['anchorFrames'];
  readonly acquireCompleteStory?: CompleteTextBoxStoryAcquirer;
  /**
   * The translation from this paragraph's coordinates to the coordinates of
   * its `anchorFrames` page that its host-following content still receives,
   * when its acquisition knows it: none for a body paragraph, its band for a
   * header, footer or note story given one. Absent (a table cell, whose page
   * position only pagination knows) the page frames of its drawings' text box
   * stories are unknown. Page-owned drawing axes never receive it.
   * `cellContentTopPt` is the block translation of a table cell's content
   * top, which an overlay placed from it receives instead of `yPt`
   * (DrawingLayout.anchorLayer.cellTopVertical).
   */
  readonly hostFlowPageTranslationPt?: Readonly<{ xPt: number; yPt: number; cellContentTopPt?: number }>;
  /** WORD_HEADER_ANCHOR_WRAP, set for a paragraph of a header or footer: the block
   * translation its flow still receives, through which the exclusion of a
   * page-placed drawing is stated in the story; or the drawings that the text
   * of the story is laid out over (DocxCompatProfile.headerTextOverDrawings). */
  readonly headerWrapBand?: number | 'before-mode15' | 'every';
  /**
   * The page frames that translation reaches, when they are not the
   * `anchorFrames` page: in a text box story, the destination page carried
   * into the coordinates its page-owned anchor axes keep
   * (story-page-frames.ts storyAnchorPageFrames). Null where that story has
   * no page frames (its box's placement carries no page band into it, or it
   * is laid out before its box is placed): its drawings' text box stories
   * then get none either.
   */
  readonly hostPageFrames?: StoryPageFrames | null;
  /** WORD_MODE14_TIGHT_ANCHOR_LINE_REWRAP decisions, keyed by anchor
   * occurrence: the host line top whose layout ignores that object. */
  readonly anchorLineExemptions?: ReadonlyMap<string, number>;
  /** WORD_LATER_ANCHOR_EARLIER_LINE_WRAP: carried first-placement object
   * frames keyed by anchor occurrence. */
  readonly frozenAnchorFrames?: ReadonlyMap<string, LayoutRect>;
  /** `word-vertical-section-upright-block-table`: the frames of the
   * drawings pinned for this layout of their page, by occurrence. A pinned
   * drawing lies there and is not moved for a table or another drawing. */
  readonly pinnedAnchorFrames?: ReadonlyMap<string, LayoutRect>;
  /** Cell-grid wrap preserves an empty carrier's insertion reference while
   * its paragraph flow is admitted below the grid. Paragraph-local points. */
  readonly paragraphAnchorReferenceDeltaPt?: number;
  /** WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL: anchor occurrences whose line
   * moves to a later region. Their objects take no part in this acquisition's
   * text wrap, so the lines left behind do not wrap around them. */
  readonly deferredAnchorOccurrenceIds?: ReadonlySet<string>;
  /** WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL: anchor occurrences raised by
   * this many points so that they end at the body bottom. */
  readonly hostAnchorLiftsPt?: ReadonlyMap<string, number>;
}

export type CompleteTextBoxStoryAcquirer = (
  request: Readonly<{
    source: SourceRef;
    container: FlowContainer;
    /** Parser-owned vertical-page drawings acquire their shape content in the
     * same upright local frame as the surrounding DrawingML geometry. */
    coordinateSpace?: 'section-logical' | 'upright-physical';
    /** The destination page and margin rectangles in the story's own
     * coordinates (StoryLayoutAcquisitionInput.pageFrames). */
    pageFrames?: StoryPageFrames;
  }>,
) => StoryLayout;

export interface ShapeTextBoxAcquisitionOptions {
  readonly id: string;
  readonly source: SourceRef;
  readonly flowDomainId: string;
  readonly context: ParagraphLayoutContext;
  readonly measurer: TextMeasurer;
  readonly environment: ParagraphMeasurementEnvironment;
  readonly input?: TextBoxAcquisitionInput;
  readonly acquireCompleteStory?: CompleteTextBoxStoryAcquirer;
  readonly coordinateSpace?: 'section-logical' | 'upright-physical';
  /**
   * The destination page and margin rectangles in the coordinates of `rect`
   * (the returned layout's, before the caller's own transforms), when the
   * caller knows how it places the box on the page. The story's page-placed
   * content then resolves through the box's own story placement as well
   * (acquireShapeTextBoxLayout).
   */
  readonly pageFrames?: StoryPageFrames;
  /**
   * The extent of the parent container of the shape's anchor (its page
   * column) in the physical axes of `rect`; only the extent is read. An
   * unwrapped body (bodyPr wrap="none") flows up to it
   * (WORD_UNWRAPPED_TEXT_BOX_PARENT_CONTAINER,
   * LIBRARY_UNWRAPPED_VERTICAL_TEXT_BOX_COLUMN_HEIGHT); absent, its lines
   * never break.
   */
  readonly parentContainer?: Readonly<{ widthPt: number; heightPt: number }>;
}

/**
 * How the anchor reflow of a paragraph ends (acquireParagraphResult), and
 * how the move of a wrapped drawing below upright block tables
 * (`word-vertical-section-upright-block-table`) is resolved with it. Library
 * solver policy for the body paragraphs of a section that lays block tables
 * out upright (ParagraphAcquisitionOptions.uprightTables). Every other
 * acquisition (horizontal sections, table cells, headers and footers, notes,
 * text boxes and frames) keeps the exact-state convergence without it.
 *
 * Each reflow pass lays the paragraph's lines out against the drawings
 * where the pass before left them, then places every drawing from those
 * lines. A drawing positioned relative to its character or line follows its
 * text, so its own exclusion can move it; and one that a table has moved
 * lies in other text than the one it was positioned from, so the two can
 * feed each other.
 *
 * Table moves. A drawing that a table has moved never moves back. From the
 * pass in which a table first moves it, it takes, along each axis, the
 * farther of the position its text gives it and the position it had after
 * the pass before (`held`), and is then moved clear of the tables it covers
 * there, and of the drawings it may not overlap, in one search that moves
 * it forward along either axis only (uprightDrawingMovePt). The set of drawings a table has moved only grows, and their
 * positions only grow along both axes, so no pass returns such a drawing
 * to an earlier position: a table move cannot make the passes repeat.
 *
 * Convergence. The passes end at the first one that leaves every drawing
 * where the pass before left it; its lines are then laid out against the
 * drawings exactly where they lie. What can keep them from ending is the
 * reflow of the drawings no table moved (positions that repeat with a
 * period longer than one pass), or positions that keep changing past the
 * pass limit. Either ends in the hold pass (`exact`): one more pass lays
 * the lines out against the drawings of the last pass and places every
 * wrapped drawing where that pass left it, whatever its text now gives.
 * That pass depends on no further one, so a paragraph takes at most the
 * pass limit plus one passes and its reflow always ends; every position a
 * pass leaves is clear of the upright tables, so the held ones are too.
 */
export type AnchorReflowMoves = Readonly<{
  /** Where each drawing lay after the pass before, by occurrence: those a
   * table has moved, or in the hold pass every wrapped drawing. */
  held: ReadonlyMap<string, Readonly<{ xPt: number; yPt: number }>>;
  /** The hold pass: a drawing lies exactly at its `held` position. */
  exact: boolean;
  /** Written by the pass: where each wrapped drawing lies after it, and
   * whether a table has moved it in this pass or an earlier one. */
  placed: Map<string, Readonly<{ xPt: number; yPt: number; moved: boolean }>>;
}>;
