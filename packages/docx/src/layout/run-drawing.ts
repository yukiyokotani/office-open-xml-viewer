// The retained drawings of drawing runs: shapes, pictures, charts and
// horizontal rules.
import { shadowInkBounds } from './vml-shadow.js';
import {
  imageResourceKey,
  vmlPictureResourceKey,
  vmlStrokeResourceKey,
  vmlEdgeResourceKey,
} from './source-key.js';
import { stableFingerprint } from './fingerprint.js';
import { chartResourceKey as canonicalChartResourceKey } from './source-key.js';
import { planShapeDrawing, type ShapeDrawingPlanResult } from './shape-drawing-plan.js';
import { uprightPageResourceOrientation } from './coordinate-space.js';
import type { ParagraphAcquisitionInput, ParagraphShapeRun } from './text.js';
import type {
  DrawingLayout,
  DrawingPaintCommand,
  LayoutDiagnostic,
  LayoutRect,
  SourceRef,
} from './types.js';
import type { ParagraphAcquisitionOptions } from './paragraph-acquisition-options.js';

export function runSource(source: SourceRef, runIndex: number): SourceRef {
  return { ...source, path: [...source.path, runIndex] };
}

export function shapePlanDiagnostics(
  plan: ShapeDrawingPlanResult,
  source: SourceRef,
): readonly LayoutDiagnostic[] {
  const diagnostics = plan.diagnostics ?? [];
  if (diagnostics.length === 0) return Object.freeze([]);
  const retainedSource = Object.freeze({
    ...source,
    path: Object.freeze([...source.path]),
  });
  return Object.freeze(diagnostics.map((diagnostic) => Object.freeze({
    ...diagnostic,
    source: retainedSource,
  })));
}

export function chartResourceKey(source: SourceRef): string {
  return canonicalChartResourceKey(source);
}

export function unavailableDrawingId(source: SourceRef, runIndex: number): string {
  return stableFingerprint('unavailable-drawing', runSource(source, runIndex));
}

export function unavailableDrawingDiagnostic(
  resourceKind: 'image' | 'chart',
  source: SourceRef,
): LayoutDiagnostic {
  return Object.freeze({
    code: 'MISSING_RESOURCE',
    severity: 'warning',
    source: Object.freeze({
      ...source,
      path: Object.freeze([...source.path]),
    }),
    message: `Drawing ${resourceKind} resource is unavailable`,
  });
}

type PublicAnchorPositionRun = Extract<
  ParagraphAcquisitionInput['runs'][number],
  { type: 'shape' | 'image' | 'chart' }
>;

function resolvedPublicAnchorLayoutRect(
  run: PublicAnchorPositionRun,
  options: ParagraphAcquisitionOptions,
): LayoutRect | null {
  const frames = options.anchorFrames;
  const horizontalReference = run.anchorXRelativeFrom
    ?? (run.anchorXFromMargin ? 'margin' : 'page');
  const verticalReference = run.anchorYRelativeFrom
    ?? (run.anchorYFromPara ? 'paragraph' : 'page');
  const page = frames?.page;
  const margin = frames?.margin;
  const leftMarginFrame = page && margin ? {
    xPt: page.xPt,
    yPt: page.yPt,
    widthPt: Math.max(0, margin.xPt - page.xPt),
    heightPt: page.heightPt,
  } : null;
  const rightMarginFrame = page && margin ? {
    xPt: margin.xPt + margin.widthPt,
    yPt: page.yPt,
    widthPt: Math.max(
      0,
      page.xPt + page.widthPt - margin.xPt - margin.widthPt,
    ),
    heightPt: page.heightPt,
  } : null;
  const topMarginFrame = page && margin ? {
    xPt: page.xPt,
    yPt: page.yPt,
    widthPt: page.widthPt,
    heightPt: Math.max(0, margin.yPt - page.yPt),
  } : null;
  const bottomMarginFrame = page && margin ? {
    xPt: page.xPt,
    yPt: margin.yPt + margin.heightPt,
    widthPt: page.widthPt,
    heightPt: Math.max(
      0,
      page.yPt + page.heightPt - margin.yPt - margin.heightPt,
    ),
  } : null;
  const evenPage = frames?.pageParity === 'even';
  const insideMarginFrame = evenPage ? rightMarginFrame : leftMarginFrame;
  const outsideMarginFrame = evenPage ? leftMarginFrame : rightMarginFrame;
  const horizontalFrame = horizontalReference === 'page' ? page
    : horizontalReference === 'column' || horizontalReference === 'character' ? frames?.column
      : horizontalReference === 'leftMargin' ? leftMarginFrame
        : horizontalReference === 'rightMargin' ? rightMarginFrame
          : horizontalReference === 'insideMargin' ? insideMarginFrame
            : horizontalReference === 'outsideMargin' ? outsideMarginFrame
              : margin;
  const verticalFrame = verticalReference === 'paragraph' ? {
    xPt: options.placement.paragraphXPt,
    yPt: options.placement.startYPt,
    widthPt: options.placement.availableWidthPt,
    heightPt: 0,
  } : verticalReference === 'line' || verticalReference === 'character' ? {
    xPt: options.placement.paragraphXPt,
    yPt: options.placement.startYPt,
    widthPt: options.placement.availableWidthPt,
    heightPt: 0,
  } : verticalReference === 'page' ? page
    : verticalReference === 'column' ? frames?.column
      : verticalReference === 'topMargin' ? topMarginFrame
        : verticalReference === 'bottomMargin' ? bottomMarginFrame
          : verticalReference === 'insideMargin'
            ? (evenPage ? bottomMarginFrame : topMarginFrame)
            : verticalReference === 'outsideMargin'
              ? (evenPage ? topMarginFrame : bottomMarginFrame)
              : margin;
  if (!horizontalFrame || !verticalFrame) return null;
  const widthPt = run.widthPt;
  const heightPt = run.heightPt;
  const offsetXPt = run.anchorXPt ?? 0;
  const offsetYPt = run.anchorYPt ?? 0;
  const pctPosH = run.type === 'shape' ? run.pctPosH : null;
  const pctPosV = run.type === 'shape' ? run.pctPosV : null;
  // pctPos and posOffset are an OOXML choice. Public hand-built values can
  // nevertheless carry both; preserve the established compatibility rule by
  // applying the explicit offset after the percentage.
  const xPt = pctPosH != null
    ? horizontalFrame.xPt + horizontalFrame.widthPt * pctPosH + offsetXPt
    : run.anchorXAlign === 'center'
      ? horizontalFrame.xPt + (horizontalFrame.widthPt - widthPt) / 2
      : run.anchorXAlign === 'right'
        || (run.anchorXAlign === 'outside' && !evenPage)
        || (run.anchorXAlign === 'inside' && evenPage)
        ? horizontalFrame.xPt + horizontalFrame.widthPt - widthPt
        : horizontalFrame.xPt + offsetXPt;
  const yPt = pctPosV != null
    ? verticalFrame.yPt + verticalFrame.heightPt * pctPosV + offsetYPt
    : run.anchorYAlign === 'center'
      ? verticalFrame.yPt + (verticalFrame.heightPt - heightPt) / 2
      : run.anchorYAlign === 'bottom'
        || (run.anchorYAlign === 'outside' && !evenPage)
        || (run.anchorYAlign === 'inside' && evenPage)
        ? verticalFrame.yPt + verticalFrame.heightPt - heightPt
        : verticalFrame.yPt + offsetYPt;
  return { xPt, yPt, widthPt, heightPt };
}

export function resolvedShapeLayoutRect(
  shape: Extract<ParagraphAcquisitionInput['runs'][number], { type: 'shape' }>,
  options: ParagraphAcquisitionOptions,
): LayoutRect {
  return resolvedPublicAnchorLayoutRect(shape, options) ?? {
    xPt: shape.anchorXPt + (shape.anchorXFromMargin ? options.placement.paragraphXPt : 0),
    yPt: shape.anchorYPt + (shape.anchorYFromPara ? options.placement.startYPt : 0),
    widthPt: shape.widthPt,
    heightPt: shape.heightPt,
  };
}

/** The 3-D shading of a VML horizontal rule (Part 4 §19.1.2, `o:hrnoshade`
 * false), WORD_VML_HORIZONTAL_RULE_SHADING: after the fill, a 0.24pt groove
 * inside the edges, top and left #A0A0A0, bottom and right #E3E3E3, painted
 * so that the top-right corner is dark and the bottom-left light. */
function horizontalRuleShading(rect: LayoutRect): DrawingPaintCommand[] {
  const shadow = '#a0a0a0';
  const light = '#e3e3e3';
  const acrossX = Math.min(HORIZONTAL_RULE_GROOVE_PT, rect.widthPt);
  const acrossY = Math.min(HORIZONTAL_RULE_GROOVE_PT, rect.heightPt);
  return [
    { kind: 'fill-rect', fill: light, rect: { ...rect, xPt: rect.xPt + rect.widthPt - acrossX, widthPt: acrossX } },
    { kind: 'fill-rect', fill: shadow, rect: { ...rect, widthPt: acrossX } },
    { kind: 'fill-rect', fill: shadow, rect: { ...rect, heightPt: acrossY } },
    { kind: 'fill-rect', fill: light, rect: { ...rect, yPt: rect.yPt + rect.heightPt - acrossY, heightPt: acrossY } },
  ];
}

/** WORD_VML_HORIZONTAL_RULE_SHADING groove thickness, in points. */
const HORIZONTAL_RULE_GROOVE_PT = 0.24;

export function drawingForShape(
  shape: Extract<ParagraphAcquisitionInput['runs'][number], { type: 'shape' }>,
  rect: LayoutRect,
  options: ParagraphAcquisitionOptions,
  runIndex: number,
  inline = false,
): DrawingLayout {
  const source = runSource(options.source, runIndex);
  const plan = planShapeDrawing(
    shape,
    rect,
    options.environment.layoutServices?.text,
    shape.vmlTextPathInput,
    shape.fill?.fillType === 'image'
      ? imageResourceKey(source, shape.fill.imagePath)
      : undefined,
    undefined,
    shape.vmlPicture ? vmlPictureResourceKey(source, shape.vmlPicture.imagePath) : undefined,
    shape.vmlStrokeFill ? vmlStrokeResourceKey(source, shape.vmlStrokeFill.imagePath) : undefined,
    vmlEdgeResourceKey(source),
  );
  const commands = [
    ...(plan.status === 'planned' ? plan.before ?? [] : []), plan.command,
    ...(shape.horizontalRule && !shape.horizontalRule.noShade ? horizontalRuleShading(rect) : []),
  ];
  const diagnostics = shapePlanDiagnostics(plan, source);
  return {
    kind: 'drawing', id: `${options.id}:drawing:${runIndex}`, source,
    flowDomainId: options.flowDomainId, flowBounds: rect, inkBounds: shadowInkBounds(plan.status === 'planned' ? plan.before ?? [] : [], rect), advancePt: 0,
    ordinaryFlow: false,
    commands,
    ...(diagnostics.length === 0 ? {} : { diagnostics }),
    ...(!inline ? { anchorLayer: {
      occurrenceId: `public-shape:${options.id}:${runIndex}`,
      behindDoc: shape.behindDoc === true,
      relativeHeight: Number.isFinite(shape.zOrder) ? shape.zOrder : runIndex,
      sourceOrder: runIndex,
      horizontalOwnership: shape.anchorXRelativeFrom === 'character'
        || shape.anchorXRelativeFrom === 'column'
        ? 'host' : 'page',
      verticalOwnership: shape.anchorYRelativeFrom === 'paragraph'
        || shape.anchorYRelativeFrom === 'line'
        || shape.anchorYRelativeFrom === 'character'
        || (!shape.anchorYRelativeFrom && shape.anchorYFromPara)
        ? 'host' : 'page',
    } } : {}),
  };
}

export function publicAnchoredResourceDrawing(
  run: Extract<ParagraphAcquisitionInput['runs'][number], { type: 'image' | 'chart' }>,
  options: ParagraphAcquisitionOptions,
  runIndex: number,
): DrawingLayout | null {
  if (!run.anchor || run.anchorAcquisitionInput) return null;
  const rect = resolvedPublicAnchorLayoutRect(run, options);
  if (!rect) return null;
  const verticalReference = run.anchorYRelativeFrom ?? (run.anchorYFromPara ? 'paragraph' : 'page');
  const source = runSource(options.source, runIndex);
  return {
    kind: 'drawing', id: `${options.id}:public-anchor-drawing:${runIndex}`, source,
    flowDomainId: options.flowDomainId, flowBounds: rect, inkBounds: rect,
    advancePt: 0, ordinaryFlow: false,
    commands: [{
      kind: 'resource',
      resourceKind: run.type,
      resourceKey: run.type === 'image'
        ? imageResourceKey(source, run.imagePath) : chartResourceKey(source),
      rect,
      ...(options.environment.verticalPageFrame
        ? {
            orientation: uprightPageResourceOrientation(
              options.environment.verticalPageFrame,
              options.environment.pageWritingMode,
            )!,
          }
        : {}),
    }],
    anchorLayer: {
      occurrenceId: `public-anchor:${options.id}:${runIndex}`,
      behindDoc: false,
      relativeHeight: runIndex,
      sourceOrder: runIndex,
      horizontalOwnership: 'page',
      verticalOwnership: verticalReference === 'paragraph' ? 'host' : 'page',
    },
  };
}

export type AnchoredPayloadRun = Extract<
  ParagraphAcquisitionInput['runs'][number],
  { type: 'image' | 'chart' | 'shape' | 'unavailableDrawing' }
> & Readonly<{ anchorAcquisitionInput?: import('./anchor-input.js').AnchorAcquisitionInput }>;

export function anchoredPayloadRun(
  run: ParagraphAcquisitionInput['runs'][number],
): run is AnchoredPayloadRun {
  return (
    run.type === 'image'
    || run.type === 'chart'
    || run.type === 'shape'
    || run.type === 'unavailableDrawing'
  )
    && run.anchorAcquisitionInput !== undefined;
}

export function percentageHorizontalRuleRun(run: ParagraphAcquisitionInput['runs'][number]): boolean {
  return run.type === 'shape' && ((run as Partial<ParagraphShapeRun>).horizontalRule?.widthFraction ?? null) !== null;
}
