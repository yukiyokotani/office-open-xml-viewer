import type { ParagraphLayoutContext, StoryContext } from '../layout-context.js';
import {
  enterTableCellStoryContext,
  resolveParagraphLayoutContext,
} from '../layout-context.js';
import { getDefaultFontSize } from '../line-layout.js';
import { withReferenceResults } from './reference-fields.js';
import type { ParagraphLayoutSource } from './text.js';
import type { BodyAcquisitionState, RetainedTableRecord } from './acquisition-context.js';
import type { AnchorReferenceFramesInput } from './anchor-frame.js';
import type { TableCellVerticalMode } from './types.js';
import { wordRotatedCellInlinePictureTurn } from './table-compatibility.js';
import { applyNumberingBodyOffset } from './numbering-marker.js';
import { verticalGlyphFlow } from '../line-breaker/segment-builder.js';

export const BODY_STORY_CONTEXT: StoryContext = Object.freeze({
  story: 'body',
  containers: Object.freeze([]),
  lineNumberingEligible: true,
});

/** The main body's root story position, which carries
 * StoryContext.closingMarkHangAdmitted (as do header and footnote story roots,
 * production-body-layout.ts layoutBodyStory). BODY_STORY_CONTEXT, the
 * fallback for states without a story, never admits. */
export const MAIN_BODY_STORY_CONTEXT: StoryContext = Object.freeze({
  ...BODY_STORY_CONTEXT,
  closingMarkHangAdmitted: true,
  inlineObjectRunLeadingAdmitted: true,
  mainBodyFlow: true,
});

type ParagraphContextState = Pick<
  BodyAcquisitionState,
  'layoutSettings' | 'sectionLayout' | 'acquisitionInputs'
> & Partial<Pick<BodyAcquisitionState, 'layoutServices' | 'defaultTabPt'
  | 'storyContext' | 'verticalCJK' | 'verticalAllRotated' | 'verticalGlyphMeasurement'>>;

type BodyAnchorFrameState = Pick<
  BodyAcquisitionState,
  | 'pageIndex'
  | 'pageWidth'
  | 'pageH'
  | 'marginLeft'
  | 'marginRight'
  | 'marginTop'
  | 'marginBottom'
  | 'contentX'
  | 'contentW'
> & Partial<Pick<BodyAcquisitionState, 'sectionLayout' | 'anchorMargins'>>;

/** Projects the body page, margin, and column reference frames without
 * crossing out of retained layout's canonical point coordinate space. */
export function bodyAnchorReferenceFrames(
  state: BodyAnchorFrameState,
): Readonly<Pick<
  AnchorReferenceFramesInput,
  'page' | 'margin' | 'column' | 'pageParity' | 'pageBandDistances'
>> {
  const blockExtentPt = Math.max(
    0,
    state.pageH - state.marginTop - state.marginBottom,
  );
  const { marginLeft, marginRight } = state.anchorMargins ?? state;

  return {
    page: {
      xPt: 0,
      yPt: 0,
      widthPt: state.pageWidth,
      heightPt: state.pageH,
    },
    margin: {
      xPt: marginLeft,
      yPt: state.marginTop,
      widthPt: Math.max(0, state.pageWidth - marginLeft - marginRight),
      heightPt: blockExtentPt,
    },
    column: {
      xPt: state.contentX,
      yPt: state.marginTop,
      widthPt: state.contentW,
      heightPt: blockExtentPt,
    },
    pageParity: state.pageIndex % 2 === 0 ? 'odd' : 'even',
    pageBandDistances: state.sectionLayout ? {
      headerPt: state.sectionLayout.geometry.headerDistance,
      footerPt: state.sectionLayout.geometry.footerDistance,
    } : null,
  };
}

/** The planner of the state's upright vertical lines, by the same facts as
 * paragraphMeasurementEnvironment; undefined where lines are horizontal or
 * turned whole. */
export function uprightLineGlyphs(
  state: Pick<ParagraphContextState, 'storyContext' | 'verticalCJK' | 'verticalAllRotated' | 'verticalGlyphMeasurement'>,
): BodyAcquisitionState['verticalGlyphMeasurement'] | undefined {
  return verticalGlyphFlow({
    verticalCJK: state.verticalCJK && !state.verticalAllRotated,
    verticalFrameLines: state.storyContext?.verticalCell ?? state.storyContext?.verticalFrameLines,
  }) ? state.verticalGlyphMeasurement : undefined;
}

function applyNumberingContext(
  state: ParagraphContextState,
  paragraph: ParagraphLayoutSource,
  context: ParagraphLayoutContext,
): ParagraphLayoutContext {
  return applyNumberingBodyOffset(context, {
    numbering: paragraph.numbering,
    ...(paragraph.numbering ? {
      markerInput: state.acquisitionInputs.numberingMarkerShapeInput(
        paragraph.numbering,
        getDefaultFontSize(paragraph),
      ),
    } : {}),
    authoredFirstIndentPt: paragraph.indentFirst,
    tabStops: paragraph.tabStops,
    defaultTabPt: state.defaultTabPt,
    compat: state.layoutSettings.compat,
    service: state.layoutServices?.text,
    verticalGlyphs: uprightLineGlyphs(state),
  });
}

/** A body-level paragraph (a top-level or framed paragraph of its story)
 * keeps the facts that decide its line grid (`word-header-footer-off-line-grid`):
 * a header or footer story identity, and the header/footer hosting of a
 * text-box story. Every other story position resolves as the body did
 * before. */
function bodyLevelStoryContext(storyContext: StoryContext | undefined): StoryContext {
  if (storyContext?.story === 'header' || storyContext?.story === 'footer') {
    return Object.freeze({
      ...BODY_STORY_CONTEXT,
      story: storyContext.story,
      ...(storyContext.headerFooterHosted ? { headerFooterHosted: true as const } : {}),
    });
  }
  return storyContext?.headerFooterHosted
    ? Object.freeze({ ...BODY_STORY_CONTEXT, headerFooterHosted: true as const })
    : BODY_STORY_CONTEXT;
}

export function resolveBodyParagraphLayoutContext(
  state: ParagraphContextState,
  paragraph: ParagraphLayoutSource,
): ParagraphLayoutContext {
  return applyNumberingContext(
    state,
    paragraph,
    resolveParagraphLayoutContext(
      state.layoutSettings,
      state.sectionLayout,
      // A top-level paragraph keeps the main body's hang admission only
      // when the state is the main body root itself (frame paragraphs
      // reaching here stay outside the class by their framePr).
      state.storyContext === MAIN_BODY_STORY_CONTEXT ? MAIN_BODY_STORY_CONTEXT : bodyLevelStoryContext(state.storyContext),
      paragraph,
    ),
  );
}

export function resolveStateParagraphLayoutContext(
  state: ParagraphContextState,
  paragraph: ParagraphLayoutSource,
): ParagraphLayoutContext {
  // The scripts of the shown text decide the context, not the stored one's.
  paragraph = withReferenceResults(paragraph, state.layoutServices);
  return applyNumberingContext(
    state,
    paragraph,
    resolveParagraphLayoutContext(
      state.layoutSettings,
      state.sectionLayout,
      state.storyContext ?? BODY_STORY_CONTEXT,
      paragraph,
    ),
  );
}

export function withTableCellStory<State extends Pick<BodyAcquisitionState, 'storyContext'>>(
  state: State,
  cellFlowsHorizontally: boolean,
  verticalMode?: TableCellVerticalMode,
): State {
  const storyContext = enterTableCellStoryContext(
    state.storyContext ?? BODY_STORY_CONTEXT,
    cellFlowsHorizontally,
    verticalMode !== undefined,
  );
  return {
    ...state,
    // WORD_VERTICAL_LINE_CENTRED_BOX: use the same §17.4.72 frame on acquisition and replay.
    storyContext: verticalMode
      ? {
          ...storyContext,
          verticalCell: verticalMode === 'eaVert' ? 'upright' : 'rotated',
          verticalCellPictureTurn: wordRotatedCellInlinePictureTurn(verticalMode),
        }
      : storyContext,
  };
}

export function retainedTableRecord(
  state: BodyAcquisitionState,
  sourceIndex: number,
): RetainedTableRecord {
  const record = state.retainedTablesBySourceIndex?.get(sourceIndex);
  if (!record) throw new Error('Table placement requires retained table acquisition');
  return record;
}
