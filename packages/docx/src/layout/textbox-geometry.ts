// Geometry of a text box body: insets, vertical text orientation and autofit.
import { wordTextBoxVerticalMode } from './compatibility.js';
import {
  eastAsianUprightPaintOps,
  uprightFrameRuby,
  uprightFrameSidewaysOffsetPt,
} from './vertical-glyph-orientation.js';
import { WORD_FLIPPED_SHAPE_TEXT } from './paint-compatibility.js';
import type { ShapeRun } from '../types.js';
import { alignedAnchorPlacement } from './anchor-frame.js';
import {
  translateParagraphLayout,
  translatePlacement,
  translateRect,
  translateTextBoxStoryTable,
} from './retained-geometry-translation.js';
import type { LayoutTranslation } from './retained-geometry-translation.js';
import type { LayoutRect, ParagraphLayout, StoryLayout, TextBoxLayout } from './types.js';

type RetainedTextBoxVerticalMode = NonNullable<TextBoxLayout['verticalMode']>;

export function retainedTextBoxVerticalMode(value: string | null | undefined): RetainedTextBoxVerticalMode | undefined {
  return wordTextBoxVerticalMode(value);
}

/** ECMA-376 §21.1.2.1.1 `CT_TextBodyProperties@anchor`: resolve the text
 * story's block-axis position inside the inset content rectangle. The offset is
 * retained in point-space story geometry so paint does not inspect the model or
 * reconstruct text-box alignment. */
export function textBoxAnchorOffsetPt(
  anchor: string | null | undefined,
  availableExtentPt: number,
  storyExtentPt: number,
): number {
  const remainingPt = Math.max(0, availableExtentPt - storyExtentPt);
  if (anchor === 'b') return remainingPt;
  if (anchor === 'ctr') return remainingPt / 2;
  return 0;
}

/** WORD_FLIPPED_SHAPE_TEXT. Stacked WordArt was measured in issue #1668. */
export function turnsTextUpsideDown(shape: TextBoxShape): boolean {
  void WORD_FLIPPED_SHAPE_TEXT;
  return Boolean(shape.flipV) && !shape.vmlTextBox && !shape.textUpright
    && (retainedTextBoxVerticalMode(shape.textVert) === undefined
      || shape.textVert === 'wordArtVert' || shape.textVert === 'wordArtVertRtl');
}

type TextBoxInsets = { topPt: number; rightPt: number; bottomPt: number; leftPt: number };

/** WORD_TEXT_BOX_PHYSICAL_INSETS: the physical lIns/tIns/rIns/bIns of
 * ECMA-376 §21.1.2.1.1 in the logical frame of a quarter-turned story.
 * mongolianVert keeps its established unrotated mapping (unmeasured). */
export function textBoxLogicalInsets(physical: Readonly<TextBoxInsets>, mode: RetainedTextBoxVerticalMode | undefined): TextBoxInsets {
  if (mode === 'vert' || mode === 'eaVert') {
    return { topPt: physical.rightPt, rightPt: physical.bottomPt, bottomPt: physical.leftPt, leftPt: physical.topPt };
  }
  if (mode === 'vert270') {
    return { topPt: physical.leftPt, rightPt: physical.topPt, bottomPt: physical.rightPt, leftPt: physical.bottomPt };
  }
  return { ...physical };
}

export function orientVerticalTextBoxParagraph(
  paragraph: ParagraphLayout,
  mode: RetainedTextBoxVerticalMode,
  innerBounds: LayoutRect,
  insets: Readonly<{ topPt: number; rightPt: number; bottomPt: number; leftPt: number }>,
  wordArt = false,
): ParagraphLayout {
  const eastAsianUpright = mode === 'eaVert' || mode === 'mongolianVert';
  const lines = paragraph.lines.map((line) => {
    const rubyReservePt = mode === 'mongolianVert' && wordArt
      ? line.placements.reduce((reserve, placement) => placement.kind === 'text' && placement.ruby
          ? Math.max(
              reserve,
              line.baselinePt - Math.min(
                line.baselinePt,
                ...placement.ruby.paintOps.map((operation) => operation.origin.yPt),
              ),
            )
          : reserve, 0)
      : 0;
    // A mongolianVert story's strips run in the reverse order; outside WordArt
    // each strip keeps its own arrangement (WORD_VERTICAL_LINE_CENTRED_BOX:
    // a centred box, its ruby toward the same edge), so the strip moves.
    const mirroredBaselinePt = mode !== 'mongolianVert'
      ? line.baselinePt
      : wordArt
        ? 2 * innerBounds.yPt + innerBounds.heightPt - line.baselinePt + rubyReservePt
        : 2 * innerBounds.yPt + innerBounds.heightPt + insets.bottomPt - insets.leftPt
          - (line.bounds.yPt + line.bounds.heightPt) + (line.baselinePt - line.bounds.yPt);
    const deltaYPt = mirroredBaselinePt - line.baselinePt;
    const mirroredY = line.bounds.yPt + deltaYPt;
    const placements = line.placements.map((placement) => {
      if (placement.kind !== 'text') {
        return 'bounds' in placement && placement.bounds
          ? { ...placement, bounds: { ...placement.bounds, yPt: placement.bounds.yPt + deltaYPt } }
          : placement;
      }
      const paintOps = eastAsianUpright
        ? eastAsianUprightPaintOps(placement, wordArt, wordArt ? 0 : uprightFrameSidewaysOffsetPt(placement))
        : placement.paintOps;
      const ruby = eastAsianUpright && !wordArt ? uprightFrameRuby(placement) : placement.ruby;
      return translatePlacementY({ ...placement, paintOps, ...(ruby ? { ruby } : {}) }, deltaYPt);
    });
    return {
      ...line,
      bounds: { ...line.bounds, yPt: mirroredY },
      baselinePt: line.baselinePt + deltaYPt,
      placements,
    };
  });
  return { ...paragraph, lines };
}

function orientVerticalTextBoxTable(
  table: import('./types.js').TableLayout,
  mode: RetainedTextBoxVerticalMode,
  wordArt = false,
): import('./types.js').TableLayout {
  const orientChild = (
    child: ParagraphLayout | import('./types.js').TableLayout,
    cellBounds: LayoutRect,
  ): ParagraphLayout | import('./types.js').TableLayout =>
    child.kind === 'paragraph'
      ? orientVerticalTextBoxParagraph(
          child,
          // A table cell owns its own horizontal line frame. Mongolian column
          // reflection belongs to the outer text-box story, while its glyphs
          // use the same upright/sideways rule as eaVert.
          mode === 'mongolianVert' ? 'eaVert' : mode,
          cellBounds,
          { topPt: 0, rightPt: 0, bottomPt: 0, leftPt: 0 },
          wordArt,
        )
      : orientVerticalTextBoxTable(child, mode, wordArt);
  const oriented: import('./types.js').TableLayout = {
    ...table,
    rows: table.rows.map((row) => ({
      ...row,
      cells: row.cells.map((cell) => ({
        ...cell,
        blocks: cell.blocks.map((block) => ({
          ...block,
          layout: orientChild(block.layout, cell.contentBounds),
        })),
      })),
    })),
  };
  const sourceMemo = new Map<
    import('./types.js').FloatingTablePlacementLayout,
    import('./types.js').FloatingTablePlacementLayout
  >();
  const orientSource = (
    placement: import('./types.js').FloatingTablePlacementLayout,
  ): import('./types.js').FloatingTablePlacementLayout => {
    const prior = sourceMemo.get(placement);
    if (prior) return prior;
    const result = {
      ...placement,
      child: orientVerticalTextBoxTable(placement.child, mode, wordArt),
    };
    sourceMemo.set(placement, result);
    return result;
  };
  const floatingTables = table.floatingTables?.map(orientSource);
  const resolvedFloatingTables = table.resolvedFloatingTables?.map(
    (placement) => {
      const source = orientSource(placement.source);
      return { ...placement, source, child: source.child };
    },
  );
  return {
    ...oriented,
    ...(floatingTables ? { floatingTables } : {}),
    ...(resolvedFloatingTables ? { resolvedFloatingTables } : {}),
  };
}

export function orientVerticalTextBoxStory(
  story: StoryLayout,
  mode: RetainedTextBoxVerticalMode,
  innerBounds: LayoutRect,
  insets: Readonly<{ topPt: number; rightPt: number; bottomPt: number; leftPt: number }>,
  wordArt = false,
): StoryLayout {
  return {
    ...story,
    blocks: story.blocks.map((block) => {
      if (block.kind === 'paragraph') {
        return orientVerticalTextBoxParagraph(block, mode, innerBounds, insets, wordArt);
      }
      if (block.kind === 'table') return orientVerticalTextBoxTable(block, mode, wordArt);
      throw new Error(`Text-box story contains unsupported retained node: ${block.kind}`);
    }),
  };
}

export function translateTextBoxStory(
  story: StoryLayout,
  deltaYPt: number,
  translateClipBounds = true,
): StoryLayout {
  if (deltaYPt === 0) return story;
  const delta = { xPt: 0, yPt: deltaYPt };
  return {
    ...story,
    flowBounds: translateRect(story.flowBounds, delta),
    inkBounds: translateRect(story.inkBounds, delta),
    ...(story.clipBounds ? {
      clipBounds: translateClipBounds ? translateRect(story.clipBounds, delta) : story.clipBounds,
    } : {}),
    blocks: story.blocks.map((block) => {
      if (block.kind === 'paragraph') return translateParagraphLayout(block, delta);
      if (block.kind === 'table') return translateTextBoxStoryTable(block, delta);
      throw new Error(`Text-box story contains unsupported retained node: ${block.kind}`);
    }),
  };
}


/**
 * Translation that keeps an aligned anchor's `wp:align` values when a fit
 * gives a text box a fitted extent different from its authored one
 * (ECMA-376 §20.4.2.2 wp:align / §20.4.3.2 ST_AlignV, §21.1.2.1.3 spAutoFit): the aligned edge
 * belongs to the drawn extent. A trailing value (`right`/`bottom`, or
 * `inside`/`outside` by page parity) keeps the fitted box's trailing edge on
 * the authored one and `center` keeps the centre. Offsets, percentages and
 * leading values keep the fitted box where acquisition placed it. Both frames
 * are in the same coordinate space, whose axes are the anchor's physical
 * positionH/positionV axes (the logical page, or the upright drawing frame of
 * a vertical section).
 */
export function alignedAutofitTranslation(
  input: Readonly<Pick<import('./anchor-input.js').AnchorAcquisitionInput, 'horizontal' | 'vertical'>>,
  pageParity: 'odd' | 'even' | null,
  authored: LayoutRect,
  fitted: LayoutRect,
): LayoutTranslation {
  const axisShift = (
    axis: 'horizontal' | 'vertical',
    authoredStart: number,
    authoredSize: number,
    fittedStart: number,
    fittedSize: number,
  ): number => {
    const choice = input[axis].choice;
    if (choice.kind !== 'align' || authoredSize === fittedSize) return 0;
    const placement = alignedAnchorPlacement(axis, choice.value, pageParity);
    const shift = placement === 'trailing'
      ? authoredStart + authoredSize - fittedStart - fittedSize
      : placement === 'center'
        ? authoredStart + authoredSize / 2 - fittedStart - fittedSize / 2
        : 0;
    return Number.isFinite(shift) ? shift : 0;
  };
  return {
    xPt: axisShift('horizontal', authored.xPt, authored.widthPt, fitted.xPt, fitted.widthPt),
    yPt: axisShift('vertical', authored.yPt, authored.heightPt, fitted.yPt, fitted.heightPt),
  };
}

export type TextBoxShape = import('./types.js').DeepReadonly<ShapeRun & import('./types.js').VmlShapeAcquisitionFacts
  & import('./types.js').ShapeTextBodyAcquisitionFacts>;

/** UnwrappedTextBoxPass.lines of `blocks`. Paragraph blocks only; a table
 * keeps its own width. */
export function textBoxLineExtents(
  blocks: readonly import('./types.js').DeepReadonly<StoryLayout['blocks'][number]>[],
  bandStartPt: number,
): (readonly [number, number])[] {
  const extents: (readonly [number, number])[] = [];
  for (const block of blocks) {
    if (block.kind !== 'paragraph') continue;
    for (const line of block.lines) {
      extents.push([line.bounds.xPt - bandStartPt, line.bounds.xPt + line.bounds.widthPt - bandStartPt]);
    }
  }
  return extents;
}

/** The box that `rect` covers after a quarter turn about its centre. */
export function quarterTurnedRect(rect: import('./types.js').DeepReadonly<LayoutRect>): LayoutRect {
  const half = (rect.widthPt - rect.heightPt) / 2;
  return Object.freeze({
    xPt: rect.xPt + half, yPt: rect.yPt - half, widthPt: rect.heightPt, heightPt: rect.widthPt,
  });
}
const translatePlacementY = (
  placement: import('./types.js').ParagraphPlacement,
  yPt: number,
): import('./types.js').ParagraphPlacement => translatePlacement(placement, { xPt: 0, yPt });
