import { describe, expect, it, vi } from 'vitest';
import { layoutDocument } from '../document-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import { installStubCanvas, syntheticDocxModel } from '../testing/synthetic-document.js';
import { DEFAULT_KINSOKU_RULES, type CanvasFontRoute } from '@silurus/ooxml-core';
import type { ParagraphLayoutContext } from '../layout-context.js';
import { paragraphAcquisitionInput, numberingMarkerShapeInput } from '../parser-model.js';
import type { DocParagraph, NumberingInfo } from '../types.js';
import { applyNumberingBodyOffset } from './numbering-marker.js';
import { projectBodyOccurrence } from './occurrence-projection.js';
import { acquireParagraphLayout } from './paragraph.js';
import { engineContinuation, sliceParagraphLayout } from './paragraph-slice.js';
import type { ParagraphAcquisitionOptions } from './paragraph-acquisition-options.js';
import {
  ENGINE_ISSUED_ACQUISITION,
  acquisitionYieldsOwnedPlainData,
  deepFreezePlainData,
  hasEngineProvenance,
  isProcessedPlainDataRoot,
} from './plain-data.js';
import { layoutTable } from './table.js';
import type {
  DocumentLayout,
  LayoutServices,
  ParagraphLayout,
  TableLayout,
  TableLayoutInput,
  TextLayoutService,
  WrapExclusion,
} from './types.js';

// The strict development pre-pass rejects accessors outright; these cases
// cover the production walks that run without it.
vi.mock('./validation-policy.js', () => ({ documentLayoutValidationEnabled: vi.fn(() => false) }));

// What a caller-supplied text service returns is not engine-owned: a paragraph
// acquired through it must not be sealed as processed plain data in place, so
// the table snapshot still copies it (reading through proxies and accessors
// into own data properties) exactly as an unbranded root always was.

installStubCanvas();

function servicesWithRoutes(
  model: ReturnType<typeof syntheticDocxModel>,
  route: (fontRoute: CanvasFontRoute) => CanvasFontRoute,
): LayoutServices {
  const base = createLayoutServices(model);
  return {
    ...base,
    text: {
      ...base.text,
      shape(request) {
        const result = base.text.shape(request);
        return { ...result, spans: result.spans.map((span) => ({ ...span, fontRoute: route(span.fontRoute) })) };
      },
    },
  };
}

function proxiedRouteText(text: TextLayoutService): TextLayoutService {
  return {
    ...text,
    shape(request) {
      const result = text.shape(request);
      return { ...result, spans: result.spans.map((span) => ({ ...span, fontRoute: new Proxy(span.fontRoute, {}) })) };
    },
  };
}

const noBorders = { top: null, right: null, bottom: null, left: null, insideH: null, insideV: null };
const tablePlacement = {
  container: { id: 'body', kind: 'body' as const, bounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 200 } },
  cursor: { xPt: 0, yPt: 0 },
  availableBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 200 },
};

function tableOf(paragraph: ParagraphLayout): TableLayoutInput {
  return {
    kind: 'table', id: 'table-0',
    source: { story: 'body', storyInstance: 'body', path: [0] },
    flowDomainId: 'body', ordinaryFlow: true,
    alignment: 'left', indentPt: 0, bidiVisual: false,
    columnWidthsPt: [100], borders: noBorders,
    rows: [{
      logicalRowIndex: 0, id: 'row-0',
      source: { story: 'body', storyInstance: 'body', path: [0, 0] },
      heightPt: 20, heightRule: 'atLeast',
      cells: [{
        id: 'cell-0', source: { story: 'body', storyInstance: 'body', path: [0, 0] },
        columnStart: 0, columnSpan: 1, verticalMerge: 'none',
        margins: { topPt: 0, rightPt: 0, bottomPt: 0, leftPt: 0 },
        vAlign: 'top', borders: noBorders, blocks: [{ layout: paragraph }],
      }],
    }],
  } as unknown as TableLayoutInput;
}

const numbering = {
  numId: 1, level: 0, format: 'decimal', text: '1.', indentLeft: 36, tab: 18, suff: 'tab',
} as NumberingInfo;

function baseContext(): ParagraphLayoutContext {
  return {
    lineGrid: { active: false, pitchPt: null },
    characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
    rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
    physicalIndentLeftPt: 36, physicalIndentRightPt: 0, firstIndentPt: -18,
    lineSpacing: null, spaceBeforePt: 0, spaceAfterPt: 0,
    baseRtl: false, isJustified: false, stretchLastLine: false,
    tabStops: [], hasRuby: false, hasEastAsianText: false,
    kinsoku: DEFAULT_KINSOKU_RULES, defaultTabPt: 36,
  } as ParagraphLayoutContext;
}

/** One numbered paragraph acquired directly through engine-owned services,
 * the way a caller of the acquisition API (not the engine's layout run)
 * assembles it. */
const occurrenceOptions = {
  occurrenceId: 'page-2',
  destination: {
    coordinateSpace: 'logical-page-points' as const,
    flowDomainId: 'body/page-2', translation: { xPt: 0, yPt: 10 },
  },
};

function acquireNumberedParagraph(
  overrides: Partial<Pick<ParagraphAcquisitionOptions, 'context' | 'exclusions'>> & {
    environment?: { engineIssued: object };
  } = {},
): ParagraphLayout {
  const model = syntheticDocxModel('plain', { paragraphs: 1 });
  const services = createLayoutServices(model);
  const docParagraph = {
    type: 'paragraph', alignment: 'left', indentLeft: 36, indentRight: 0, indentFirst: -18,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering, tabStops: [],
    runs: [{ text: 'Numbered', bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 10, color: null, fontFamily: 'Times New Roman', background: null, vertAlign: null }],
    defaultFontSize: 10, defaultFontFamily: 'Times New Roman',
  } as unknown as DocParagraph;
  const source = { story: 'body' as const, storyInstance: 'body', path: [0] };
  return acquireParagraphLayout(paragraphAcquisitionInput(docParagraph, source), {
    id: 'numbered', source, flowDomainId: 'body', ordinaryFlow: true,
    context: overrides.context ?? baseContext(),
    placement: { startYPt: 0, paragraphXPt: 0, availableWidthPt: 100, maximumYPt: 1e7, suppressSpaceBefore: false },
    measurer: { context: new OffscreenCanvas(1, 1).getContext('2d') as unknown as CanvasRenderingContext2D, fontFamilyClasses: {} },
    environment: {
      pageIndex: 0, totalPages: 1, documentHasEastAsianText: false,
      pageWritingMode: 'horizontal-tb', layoutServices: services, ...overrides.environment,
    },
    exclusions: overrides.exclusions ?? [],
  });
}

function fontRoutesOf(layout: DocumentLayout): CanvasFontRoute[] {
  const routes: CanvasFontRoute[] = [];
  const seen = new Set<object>();
  const walk = (value: unknown): void => {
    if (value === null || typeof value !== 'object' || seen.has(value)) return;
    seen.add(value);
    for (const [key, child] of Object.entries(value)) {
      if (key === 'fontRoute' && child && typeof child === 'object') routes.push(child as CanvasFontRoute);
      walk(child);
    }
  };
  walk(layout.pages);
  return routes;
}

type AcquisitionInputClass = 'services' | 'engine-run' | 'primitive';

const acquisitionOptionClasses: Record<keyof ParagraphAcquisitionOptions, AcquisitionInputClass> = {
  id: 'primitive', flowDomainId: 'primitive', ordinaryFlow: 'primitive',
  anchorCellContentHeightPt: 'primitive', anchorCellSplitRow: 'primitive',
  anchorCellExactRow: 'primitive',
  storyAnchorMarginBottomPt: 'primitive', carriedNoteMarginBottomPt: 'primitive',
  containerShading: 'primitive', frameGroupMember: 'primitive', trailingExtentPt: 'primitive',
  continuesFromPrevious: 'primitive', sourceRangeStart: 'primitive', continuedExtentPt: 'primitive',
  paragraphAnchorReferenceDeltaPt: 'primitive',
  environment: 'services',
  source: 'engine-run', context: 'engine-run', placement: 'engine-run', measurer: 'engine-run',
  exclusions: 'engine-run', anchorCollisions: 'engine-run', uprightTables: 'engine-run',
  anchorReflowMoves: 'engine-run', uprightTableWrapExclusions: 'engine-run',
  anchorCellBounds: 'engine-run', paragraphBorderEdges: 'engine-run', anchorFrames: 'engine-run', pageOpeningMargins: 'engine-run',
  storyAnchorFrames: 'engine-run', acquireCompleteStory: 'engine-run',
  hostFlowPageTranslationPt: 'engine-run', hostPageFrames: 'engine-run',
  headerWrapBand: 'primitive',
  anchorLineExemptions: 'engine-run', frozenAnchorFrames: 'engine-run',
  pinnedAnchorFrames: 'engine-run', deferredAnchorOccurrenceIds: 'engine-run',
  hostAnchorLiftsPt: 'engine-run',
};

const acquisitionContextClasses: Record<keyof ParagraphLayoutContext, AcquisitionInputClass> = {
  runDirectionUnauthored: 'primitive', sectionDocumentGrid: 'primitive',
  clipsHangingMark: 'primitive',
  physicalIndentLeftPt: 'primitive', physicalIndentRightPt: 'primitive', firstIndentPt: 'primitive',
  spaceBeforePt: 'primitive', spaceAfterPt: 'primitive', baseRtl: 'primitive',
  isJustified: 'primitive', stretchLastLine: 'primitive', hasRuby: 'primitive',
  hasEastAsianText: 'primitive', defaultTabPt: 'primitive', overflowPunct: 'primitive',
  cjkClosingMarkHang: 'primitive', topLinePunct: 'primitive', wordWrap: 'primitive',
  endsAtHardBreak: 'primitive', mathDefJc: 'primitive',
  lineGrid: 'engine-run', characterGrid: 'engine-run', rightIndentGrid: 'engine-run',
  lineSpacing: 'engine-run', tabStops: 'engine-run', kinsoku: 'engine-run',
  lineEdgeRules: 'engine-run', documentKinsoku: 'engine-run', established: 'engine-run',
  // Shaped by the text service before the acquisition (applyNumberingBodyOffset).
  numberingMarkerGeometry: 'engine-run',
};

describe('caller-supplied services at the processed plain-data boundary', () => {
  it('attests only engine-issued acquisitions over engine-built components', () => {
    const model = syntheticDocxModel('tables', { paragraphs: 1 });
    const base = createLayoutServices(model);
    const engineIssued = ENGINE_ISSUED_ACQUISITION;
    expect(acquisitionYieldsOwnedPlainData({ engineIssued, layoutServices: base })).toBe(true);
    expect(acquisitionYieldsOwnedPlainData({ layoutServices: base })).toBe(false);
    expect(acquisitionYieldsOwnedPlainData({ engineIssued: {}, layoutServices: base })).toBe(false);
    expect(acquisitionYieldsOwnedPlainData({
      engineIssued, layoutServices: { ...base, text: { ...base.text } },
    })).toBe(false);
  });

  it('leaves a caller-assembled acquisition freeze-only even over engine-owned services', () => {
    expect(isProcessedPlainDataRoot(acquireNumberedParagraph())).toBe(false);
  });

  it('classifies every acquisition input (projectAcquiredParagraph)', () => {
    // A key added to these types fails to type-check until it is classified
    // here and beside the seal decision in projectAcquiredParagraph:
    //   services   - checked as engine-owned components
    //   engine-run - an object the engine's layout run builds; trusted only
    //                through environment.engineIssued
    //   primitive  - carries no aliasable data
    expect(Object.keys(acquisitionOptionClasses).length).toBeGreaterThan(0);
    expect(Object.keys(acquisitionContextClasses).length).toBeGreaterThan(0);
  });

  it('keeps tables and occurrences structured-clone-safe over caller-built numbering geometry', () => {
    // The marker geometry is shaped by a caller's text service before the
    // acquisition, which itself runs over engine-owned services.
    const services = createLayoutServices(syntheticDocxModel('plain', { paragraphs: 1 }));
    const context = applyNumberingBodyOffset(baseContext(), {
      numbering,
      markerInput: numberingMarkerShapeInput(numbering, 10),
      authoredFirstIndentPt: -18,
      tabStops: [],
      service: proxiedRouteText(services.text),
    });
    expect(context.numberingMarkerGeometry).toBeDefined();
    const paragraph = acquireNumberedParagraph({ context });
    const table = layoutTable(tableOf(paragraph), tablePlacement, services).layout;
    expect(() => structuredClone(table)).not.toThrow();
    // Projected as a table occurrence (a bare paragraph's projection shares
    // its freeze-only payload, unchanged from before).
    const occurrence = projectBodyOccurrence(table, occurrenceOptions);
    expect(() => structuredClone(occurrence)).not.toThrow();
  });

  it('never seals a slice of a projection over caller-built data', () => {
    // The projection of a freeze-only paragraph is processed but not
    // engine-built, so a slice of it, even at an engine continuation, keeps
    // main's freeze-only path and the table snapshot copies it.
    const services = createLayoutServices(syntheticDocxModel('plain', { paragraphs: 1 }));
    const context = applyNumberingBodyOffset(baseContext(), {
      numbering,
      markerInput: numberingMarkerShapeInput(numbering, 10),
      authoredFirstIndentPt: -18,
      tabStops: [],
      service: proxiedRouteText(services.text),
    });
    const projected = projectBodyOccurrence(acquireNumberedParagraph({ context }), {
      ...occurrenceOptions,
      destination: { ...occurrenceOptions.destination, translation: { xPt: 0, yPt: 0 } },
    });
    expect(hasEngineProvenance(projected)).toBe(false);
    for (const continuation of [
      { lineStart: 0, lineEnd: projected.lines.length, continuesFromPrevious: false, continuesOnNext: false },
      engineContinuation({
        lineStart: 0, lineEnd: projected.lines.length, continuesFromPrevious: false, continuesOnNext: false,
      }),
    ]) {
      const slice = sliceParagraphLayout(projected, continuation);
      expect(isProcessedPlainDataRoot(slice)).toBe(false);
      const table = layoutTable(tableOf(slice), tablePlacement, services).layout;
      expect(() => structuredClone(table)).not.toThrow();
    }
  });

  it('reads a caller continuation through, as retained, after slicing', () => {
    const acquired = acquireNumberedParagraph({ environment: { engineIssued: ENGINE_ISSUED_ACQUISITION } });
    expect(hasEngineProvenance(acquired)).toBe(true);
    let continuesOnNext = false;
    const continuation = Object.defineProperty(
      { lineStart: 0, lineEnd: acquired.lines.length, continuesFromPrevious: false },
      'continuesOnNext',
      { get: () => continuesOnNext, enumerable: true, configurable: true },
    ) as NonNullable<ParagraphLayout['continuation']>;
    const slice = sliceParagraphLayout(acquired, continuation);
    continuesOnNext = true;
    expect(slice.continuation?.continuesOnNext).toBe(true);
    // An engine continuation over an engine-built paragraph is sealed.
    const sealed = sliceParagraphLayout(acquired, engineContinuation({
      lineStart: 0, lineEnd: acquired.lines.length, continuesFromPrevious: false, continuesOnNext: false,
    }));
    expect(hasEngineProvenance(sealed)).toBe(true);
  });

  it('reads caller exclusions afresh on each table layout of one acquired paragraph', () => {
    let xPt = 200;
    const bounds = Object.defineProperty(
      { yPt: 1000, widthPt: 10, heightPt: 10 },
      'xPt',
      { get: () => xPt, enumerable: true, configurable: true },
    );
    const exclusion = {
      id: 'caller-exclusion', wrap: 'square', wrapSide: 'bothSides', bounds, polygon: [],
    } as unknown as WrapExclusion;
    const paragraph = acquireNumberedParagraph({ exclusions: [exclusion] });
    const services = createLayoutServices(syntheticDocxModel('plain', { paragraphs: 1 }));
    const exclusionX = (layout: TableLayout) => ((layout.rows[0]!.cells[0]!.blocks[0]!.layout as ParagraphLayout)
      .exclusions.find((entry) => entry.id === 'caller-exclusion')!).bounds.xPt;
    const first = layoutTable(tableOf(paragraph), tablePlacement, services).layout;
    xPt = 300;
    expect(exclusionX(first)).toBe(200);
    expect(exclusionX(layoutTable(tableOf(paragraph), tablePlacement, services).layout)).toBe(300);
  });

  it('keeps a layout structured-clone-safe when the service returns a proxied font route', () => {
    const model = syntheticDocxModel('tables', { paragraphs: 1 });
    const services = servicesWithRoutes(model, (fontRoute) => new Proxy(fontRoute, {}));
    const layout = layoutDocument(model, services);
    expect(fontRoutesOf(layout).length).toBeGreaterThan(0);
    expect(() => structuredClone(layout)).not.toThrow();
  });

  it('copies a font route accessor into a data property', () => {
    const model = syntheticDocxModel('tables', { paragraphs: 1 });
    const services = servicesWithRoutes(model, (fontRoute) => Object.defineProperty(
      { ...fontRoute },
      'familyList',
      { get: () => fontRoute.familyList, enumerable: true, configurable: true },
    ));
    const routes = fontRoutesOf(layoutDocument(model, services));
    expect(routes.length).toBeGreaterThan(0);
    for (const route of routes) {
      expect(Object.getOwnPropertyDescriptor(route, 'familyList')).toHaveProperty('value');
    }
  });

  it('keeps the value an accessor answered when the table was snapshot', () => {
    const model = syntheticDocxModel('tables', { paragraphs: 1 });
    let familyList: string | undefined;
    const services = servicesWithRoutes(model, (fontRoute) => Object.defineProperty(
      { ...fontRoute },
      'familyList',
      { get: () => familyList ?? fontRoute.familyList, enumerable: true, configurable: true },
    ));
    const layout = layoutDocument(model, services);
    const before = fontRoutesOf(layout).map((route) => route.familyList);
    expect(before.length).toBeGreaterThan(0);
    familyList = 'changed-after-snapshot';
    expect(fontRoutesOf(layout).map((route) => route.familyList)).toEqual(before);
  });

  it('reads an accessor afresh on each later layout through the same services', () => {
    const model = syntheticDocxModel('tables', { paragraphs: 1 });
    let current: string | undefined;
    const services = servicesWithRoutes(model, (fontRoute) => Object.defineProperty(
      { ...fontRoute },
      'familyList',
      { get: () => current ?? fontRoute.familyList, enumerable: true, configurable: true },
    ));
    current = 'first';
    expect(new Set(fontRoutesOf(layoutDocument(model, services)).map((route) => route.familyList)))
      .toEqual(new Set(['first']));
    current = 'second';
    expect(new Set(fontRoutesOf(layoutDocument(model, services)).map((route) => route.familyList)))
      .toEqual(new Set(['second']));
  });

  it('copies a freeze-only cell paragraph afresh on each table layout', () => {
    // A paragraph acquired through a caller-supplied service is freeze-only:
    // every table snapshot copies it again, as each reads it then.
    let current = 'first';
    const paragraph = deepFreezePlainData(Object.defineProperty({
      kind: 'paragraph', id: 'p0',
      source: { story: 'body', storyInstance: 'body', path: [0, 0, 0] },
      flowDomainId: 'cell-0', ordinaryFlow: true,
      flowBounds: { xPt: 0, yPt: 0, widthPt: 20, heightPt: 10 },
      inkBounds: { xPt: 0, yPt: 0, widthPt: 10, heightPt: 10 },
      advancePt: 10, spacing: { beforePt: 0, afterPt: 0 }, contextualSpacing: false,
      lines: [], borders: [], resources: [], drawings: [], textBoxes: [], events: [], exclusions: [],
    }, 'styleId', { get: () => current, enumerable: true, configurable: true }) as ParagraphLayout);
    const input = tableOf(paragraph);
    const placement = tablePlacement;
    const services = createLayoutServices(syntheticDocxModel('plain', { paragraphs: 1 }));
    const styleOf = (layout: TableLayout) => (
      layout.rows[0]!.cells[0]!.blocks[0]!.layout as ParagraphLayout).styleId;
    const first = layoutTable(input, placement, services).layout;
    current = 'second';
    expect(styleOf(first)).toBe('first');
    expect(styleOf(layoutTable(input, placement, services).layout)).toBe('second');
  });
});
