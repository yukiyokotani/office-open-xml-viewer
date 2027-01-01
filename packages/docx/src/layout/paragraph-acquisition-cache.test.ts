import { compatProfile } from '../test-support/compat-environment.test-support.js';
import { DEFAULT_KINSOKU_RULES, getDefaultBidiEngine, setBidiEngine } from '@silurus/ooxml-core';
import { describe, expect, it } from 'vitest';
import type { ParagraphLayoutContext } from '../layout-context.js';
import { createLayoutServices } from '../layout-runtime.js';
import { paragraphAcquisitionInput } from '../parser-model.js';
import type { DocParagraph, DocRun, DocxDocumentModel } from '../types.js';
import type { ParagraphAcquisitionInput } from './text.js';
import type { LayoutServices, SourceRef, WrapExclusion } from './types.js';
import { acquireParagraphResult } from './paragraph.js';
import { paragraphAcquisitionCacheKey } from './paragraph-acquisition-key.js';
import { engineContinuation, sliceParagraphLayout } from './paragraph-slice.js';
import type { ParagraphAcquisitionOptions } from './paragraph-acquisition-options.js';
import { ENGINE_ISSUED_ACQUISITION, hasEngineProvenance, isProcessedPlainDataRoot } from './plain-data.js';
import {
  accessParagraphWrapRegistry,
} from './paragraph-wrap-registry.js';
import { acquireRegisteredParagraph } from './registered-paragraph-acquisition.js';
import {
  createFieldAcquisitionServicesView,
  createLayoutServicesRuntimeView,
  createParagraphAcquisitionCacheServicesView,
  paragraphAcquisitionCacheOf,
} from './runtime-state.js';

const source: SourceRef = { story: 'body', storyInstance: 'body', path: [0] };

function measureContext(): CanvasRenderingContext2D {
  return {
    font: '',
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText: (text: string) => ({
      width: [...text].length * 5,
      actualBoundingBoxAscent: 8,
      actualBoundingBoxDescent: 2,
      fontBoundingBoxAscent: 8,
      fontBoundingBoxDescent: 2,
    }),
  } as unknown as CanvasRenderingContext2D;
}

function model(): DocxDocumentModel {
  return {
    section: {
      pageWidth: 612, pageHeight: 792,
      marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72,
      headerDistance: 36, footerDistance: 36,
      titlePage: false, evenAndOddHeaders: false,
    },
    body: [],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
  } as DocxDocumentModel;
}

function textParagraph(value = 'cache me'): DocParagraph {
  return {
    type: 'paragraph',
    alignment: 'left',
    indentLeft: 0,
    indentRight: 0,
    indentFirst: 0,
    spaceBefore: 0,
    spaceAfter: 0,
    lineSpacing: null,
    numbering: null,
    tabStops: [],
    runs: [{
      type: 'text',
      text: value,
      bold: false,
      italic: false,
      underline: false,
      strikethrough: false,
      fontSize: 10,
      color: null,
      fontFamily: 'Test Sans',
      isLink: false,
      background: null,
      vertAlign: null,
      hyperlink: null,
    } as DocRun],
  } as DocParagraph;
}

const context: ParagraphLayoutContext = {
  lineGrid: { active: false, pitchPt: null },
  characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
  rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
  physicalIndentLeftPt: 0,
  physicalIndentRightPt: 0,
  firstIndentPt: 0,
  lineSpacing: null,
  spaceBeforePt: 0,
  spaceAfterPt: 0,
  baseRtl: false,
  isJustified: false,
  stretchLastLine: false,
  tabStops: [],
  hasRuby: false,
  hasEastAsianText: false,
  kinsoku: DEFAULT_KINSOKU_RULES,
  defaultTabPt: 36,
};
const acquisitionMeasureContext = measureContext();
const acquisitionFontFamilyClasses = Object.freeze({});

function scopedServices(): LayoutServices {
  const services = createLayoutServices(model(), { measureContext: measureContext() });
  return createParagraphAcquisitionCacheServicesView(services);
}

function options(
  services: LayoutServices,
  overrides: Partial<ParagraphAcquisitionOptions> = {},
): ParagraphAcquisitionOptions {
  return {
    id: 'paragraph:0',
    source,
    flowDomainId: 'body:page:0:column:0',
    ordinaryFlow: true,
    context: { ...context, tabStops: [...context.tabStops] },
    placement: {
      startYPt: 72,
      paragraphXPt: 72,
      availableWidthPt: 468,
      maximumYPt: 720,
      suppressSpaceBefore: false,
    },
    measurer: {
      context: acquisitionMeasureContext,
      fontFamilyClasses: acquisitionFontFamilyClasses,
    },
    environment: {
      pageIndex: 0,
      totalPages: 1,
      displayPageNumber: 1,
      pageNumberFormat: 'decimal',
      currentDateMs: 100,
      noteNumbers: new Map(),
      pageWritingMode: 'horizontal-tb',
      documentHasEastAsianText: false,
      layoutServices: services,
    },
    exclusions: [],
    paragraphBorderEdges: { top: 'top', bottom: 'bottom' },
    trailingExtentPt: 0,
    ...overrides,
  };
}

describe('paragraph acquisition cache', () => {
  it('reacquires a percentage horizontal rule when the page text width changes on a warm cache', () => {
    const services = scopedServices();
    const ruleParagraph = (): DocParagraph => ({ ...textParagraph(), runs: [{
      type: 'shape', inline: true, widthPt: 0, heightPt: 2, zOrder: 0,
      anchorXPt: 0, anchorYPt: 0, anchorXFromMargin: false, anchorYFromPara: false,
      subpaths: [], presetGeometry: 'rect', fill: null, stroke: null,
      textAnchor: 't', textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
      __vmlHorizontalRule: { widthFraction: 0.5, noShade: false, align: 'left' },
    } as unknown as DocRun] });
    const input = paragraphAcquisitionInput(ruleParagraph(), source);
    const at = (marginWidthPt: number, startYPt: number) => options(services, {
      placement: { startYPt, paragraphXPt: 72, availableWidthPt: 200, maximumYPt: 720, suppressSpaceBefore: false },
      anchorFrames: {
        page: null, column: null, pageParity: null,
        margin: { xPt: 72, yPt: 72, widthPt: marginWidthPt, heightPt: 648 },
      },
    });
    const ruleWidth = (result: ReturnType<typeof acquireParagraphResult>) => result.layout.drawings.map((drawing) => {
      const command = drawing.commands.find((entry) => entry.kind === 'drawingml-shape');
      return command?.kind === 'drawingml-shape' ? command.plan.rect.w : null;
    });
    expect(ruleWidth(acquireParagraphResult(input, at(400, 72)))).toEqual([200]);
    // A moved paragraph misses the exact result but may reuse its lines; the
    // reused lines must agree with a cold acquisition at the new page width.
    const warm = ruleWidth(acquireParagraphResult(input, at(500, 92)));
    const cold = ruleWidth(acquireParagraphResult(paragraphAcquisitionInput(ruleParagraph(), source), at(500, 92)));
    expect(cold).toEqual([250]);
    expect(warm).toEqual(cold);
  });

  // Issue #2563: the inline spAutoFit fit of an unwrapped text box is keyed
  // by what reaches measurement, not by the fresh environment each
  // acquisition allocates, so an equivalent acquisition fits nothing again
  // and reuses the cached paragraph.
  it('fits an inline unwrapped spAutoFit text box once across fresh environments', () => {
    const services = scopedServices();
    let measured = 0;
    const base = measureContext();
    const counting = new Proxy(base, {
      get(target, property) {
        if (property === 'measureText') return (text: string) => { measured += 1; return target.measureText(text); };
        return Reflect.get(target, property, target);
      },
      set(target, property, value) { return Reflect.set(target, property, value, target); },
    });
    const measurer = { context: counting, fontFamilyClasses: acquisitionFontFamilyClasses };
    const paragraph = { ...textParagraph(), runs: [{
      type: 'shape', inline: true, widthPt: 20, heightPt: 30, zOrder: 0,
      anchorXPt: 0, anchorYPt: 0, anchorXFromMargin: false, anchorYFromPara: false,
      subpaths: [], presetGeometry: 'rect', fill: null, stroke: null, textWrap: 'none', textAutofit: 'sp',
      textAnchor: 't', textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
      textBlocks: [{ text: 'ABCDEFGH', fontSizePt: 10, alignment: 'left',
        runs: [{ text: 'ABCDEFGH', fontSizePt: 10, fontFamily: 'Test Sans' }] }],
    } as DocRun] };
    const input = paragraphAcquisitionInput(paragraph, source);
    const first = acquireParagraphResult(input, options(services, { measurer }));
    const afterFirst = measured;
    expect(first.layout.textBoxes[0]!.flowBounds.widthPt).toBeCloseTo(40);
    const second = acquireParagraphResult(input, options(services, { measurer }));
    expect(measured).toBe(afterFirst);
    expect(second).toBe(first);
  });

  // The fitted extents are scoped to the session whose object ordinals key
  // them: a second session measuring twice as wide fits its own extent.
  it('keeps inline text-box fits of separate layout sessions apart', () => {
    const shapeParagraph = { ...textParagraph(), runs: [{
      type: 'shape', inline: true, widthPt: 20, heightPt: 30, zOrder: 0,
      anchorXPt: 0, anchorYPt: 0, anchorXFromMargin: false, anchorYFromPara: false,
      subpaths: [], presetGeometry: 'rect', fill: null, stroke: null, textWrap: 'none', textAutofit: 'sp',
      textAnchor: 't', textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
      textBlocks: [{ text: 'ABCDEFGH', fontSizePt: 10, alignment: 'left',
        runs: [{ text: 'ABCDEFGH', fontSizePt: 10, fontFamily: 'Test Sans' }] }],
    } as DocRun] };
    const input = paragraphAcquisitionInput(shapeParagraph, source);
    const session = (advancePt: number) => {
      const context = {
        ...measureContext(),
        measureText: (text: string) => ({
          width: [...text].length * advancePt,
          actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
          fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
        }),
      } as unknown as CanvasRenderingContext2D;
      const services = createParagraphAcquisitionCacheServicesView(
        createLayoutServices(model(), { measureContext: context }),
      );
      const layout = acquireParagraphResult(input, options(services, {
        measurer: { context, fontFamilyClasses: acquisitionFontFamilyClasses },
      })).layout;
      const drawing = layout.drawings[0]!;
      const placement = layout.lines.flatMap((line) => line.placements)
        .find((entry) => entry.kind === 'drawing' && entry.drawingId === drawing.id)!;
      return [layout.textBoxes[0]!.flowBounds.widthPt, drawing.flowBounds.widthPt, placement.bounds!.widthPt];
    };
    expect(session(5)).toEqual([40, 40, 40]);
    expect(session(10)).toEqual([80, 80, 80]);
  });

  it('invalidates a warmed host when document rules change its compatibility textbox child', () => {
    const services = scopedServices();
    const paragraph = { ...textParagraph(), runs: [{
      type: 'shape', inline: true, widthPt: 10, heightPt: 100, zOrder: 0,
      anchorXPt: 0, anchorYPt: 0, anchorXFromMargin: false, anchorYFromPara: false,
      subpaths: [], presetGeometry: 'rect', fill: null, stroke: null,
      textAnchor: 't', textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
      textBlocks: [{ text: 'あい々う', fontSizePt: 10, alignment: 'left',
        runs: [{ text: 'あい々う', fontSizePt: 10, fontFamily: 'Test Sans' }] }],
    } as DocRun] };
    const input = paragraphAcquisitionInput(paragraph, source);
    const disabled = { ...DEFAULT_KINSOKU_RULES, enabled: false };
    const acquire = (documentEnabled: boolean) => {
      const result = acquireParagraphResult(input, options(services, {
        context: { ...context, kinsoku: disabled, overflowPunct: false,
          documentKinsoku: documentEnabled ? DEFAULT_KINSOKU_RULES : disabled },
      })).layout;
      const child = result.textBoxes[0]?.story.blocks[0];
      if (child?.kind !== 'paragraph') throw new Error('expected compatibility child');
      return child.lines.map(line => line.placements
        .filter(p => p.kind === 'text').map(p => p.text).join(''));
    };
    expect(acquire(true)).toEqual(['あ', 'い々', 'う']);
    expect(acquire(false)).toEqual(['あい', '々う']);
    expect(acquire(true)).toEqual(['あ', 'い々', 'う']);
  });

  it('reacquires a compatibility text box when its host line grid changes on a warm cache', () => {
    const services = scopedServices();
    const paragraph = { ...textParagraph(), runs: [{
      type: 'shape', inline: true, widthPt: 60, heightPt: 100, zOrder: 0,
      anchorXPt: 0, anchorYPt: 0, anchorXFromMargin: false, anchorYFromPara: false,
      subpaths: [], presetGeometry: 'rect', fill: null, stroke: null,
      textAnchor: 't', textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
      textBlocks: [{ text: '\u3042', fontSizePt: 10, alignment: 'left',
        runs: [{ text: '\u3042', fontSizePt: 10, fontFamily: 'Test Sans' }] }],
    } as DocRun] };
    const input = paragraphAcquisitionInput(paragraph, source);
    const childAdvance = (pitchPt: number | null) => {
      const result = acquireParagraphResult(input, options(services, {
        context: { ...context, lineGrid: { active: pitchPt !== null, pitchPt } },
      })).layout;
      const child = result.textBoxes[0]?.story.blocks[0];
      if (child?.kind !== 'paragraph') throw new Error('expected compatibility child');
      return child.lines[0]!.advancePt;
    };
    // The text box inherits its host's grid; each warm request keys on it.
    expect(childAdvance(18)).toBe(18);
    expect(childAdvance(24)).toBe(24);
    expect(childAdvance(null)).toBeLessThan(18);
    expect(childAdvance(18)).toBe(18);
  });

  it('preserves external numbered frames across body, story, cell and grid cache contexts', () => {
    const services = scopedServices();
    const paragraph = { ...textParagraph('word'), indentLeft: 50, indentFirst: -50,
      numbering: { numId: 1, level: 0, format: 'decimal', text: '1.', indentLeft: 50,
        tab: 50, suff: 'tab', jc: 'left', fontFamily: 'serif', fontSize: 10 } };
    const base = options(services, {
      context: { ...context, physicalIndentLeftPt: 50, firstIndentPt: 0 },
      exclusions: [{ id: 'leading-float', wrap: 'square', bounds: { xPt: 72, yPt: 72, widthPt: 150, heightPt: 60 },
        polygon: [], verticalOwnership: 'host' }],
    });
    const acquire = (overrides: Partial<ParagraphAcquisitionOptions>) => {
      const selected = { ...base, ...overrides };
      return acquireParagraphResult(paragraphAcquisitionInput(paragraph, selected.source), selected).layout.lines[0]!;
    };
    const markerBody = (line: ReturnType<typeof acquire>) => line.placements
      .filter(p => p.kind === 'text').map(p => ({ text: p.text, x: p.origin.xPt, range: p.range }));
    // This caller supplies an external exclusion, not a parser-owned anchor.
    // Warm the body cache without borrowing the self-owned legacy capability.
    const external = acquire({});
    expect(markerBody(external)).toEqual(markerBody(acquire({
      environment: { ...base.environment, compat: compatProfile({ doNotSuppressIndentation: true }) },
    })));
    const declined: Partial<ParagraphAcquisitionOptions>[] = [
      { source: { story: 'header', storyInstance: 'header:default', path: [0] } },
      { ordinaryFlow: false },
      { source: { ...source, path: [0, 0, 0, 0] }, anchorCellBounds: { xPt: 72, yPt: 72, widthPt: 468, heightPt: 300 } },
      { context: { ...base.context, runDirectionUnauthored: true } },
      { context: { ...base.context, lineGrid: { active: true, pitchPt: 20 } } },
      { context: { ...base.context, characterGrid: { active: true, kind: 'linesAndChars', deltaPt: 0, pitchPt: 10 } } },
    ];
    for (const override of declined) {
      const actual = acquire(override);
      const established = acquire({ ...override,
        environment: { ...base.environment, compat: compatProfile({ doNotSuppressIndentation: true }) } });
      // Same physical frame and source, unchanged established marker/body
      // geometry. The true setting is only a bypass reference, not its Word rule.
      expect(markerBody(actual)).toEqual(markerBody(established));
    }
  });

  it('does not reuse directed body topology for equal-width unadmitted or incapable acquisition', () => {
    const ctx = Object.assign(measureContext(), { direction: 'inherit' as CanvasDirection, textAlign: 'left' as CanvasTextAlign });
    const services = createParagraphAcquisitionCacheServicesView(createLayoutServices(model(), { measureContext: ctx }));
    const paragraph = textParagraph('ابتXray Yoke ابت.');
    paragraph.bidi = true;
    const input = paragraphAcquisitionInput(paragraph, source);
    const base = options(services, { context: { ...context, baseRtl: true } });
    const admitted = { ...base, environment: { ...base.environment, nativeUnitMinimumBandPt: 468 } };
    // Directed units draw a word and its space apart, ordinary text together.
    const drawsSpaces = (result: ReturnType<typeof acquireParagraphResult>) => result.layout.lines
      .flatMap(line => line.placements).filter(piece => piece.kind === 'text')
      .flatMap(piece => piece.paintOps).some(op => /[A-Za-z] /u.test(op.text));
    expect(drawsSpaces(acquireParagraphResult(input, admitted))).toBe(false);
    // Same paragraph, dimensions and memo owner, but frame/intrinsic callers
    // do not supply the semantic body band. Both placement and line memos miss.
    expect(drawsSpaces(acquireParagraphResult(input, base))).toBe(true);
    const { acquireProjectableNativeUnits: _capability, ...ordinary } = services.text;
    const legacy = createLayoutServicesRuntimeView(services, { text: Object.freeze(ordinary) });
    expect(drawsSpaces(acquireParagraphResult(input, { ...admitted,
      environment: { ...admitted.environment, layoutServices: legacy } }))).toBe(true);
    const originalEngine = getDefaultBidiEngine();
    let bundles = 0;
    const changing = createLayoutServicesRuntimeView(services, { text: Object.freeze({ ...services.text,
      acquireProjectableNativeUnits(requests: Parameters<NonNullable<typeof services.text.acquireProjectableNativeUnits>>[0]) {
        bundles++;
        const result = services.text.acquireProjectableNativeUnits!(requests);
        // Even reinstalling the SAME native engine changes its lifecycle.
        setBidiEngine(originalEngine);
        return result;
      },
    }) });
    const fresh = paragraphAcquisitionInput({ ...paragraph, runs: [...paragraph.runs] }, source);
    try {
      expect(drawsSpaces(acquireParagraphResult(fresh, { ...admitted,
        environment: { ...admitted.environment, layoutServices: changing } }))).toBe(true);
      expect(bundles).toBe(1);
      // The new lifecycle cannot hit the previous ordinary deferral snapshot.
      expect(drawsSpaces(acquireParagraphResult(fresh, admitted))).toBe(false);
    } finally { setBidiEngine(originalEngine); }

  });

  it('reacquires decimal geometry when manual-break expansion changes', () => {
    const services = scopedServices();
    const paragraph = textParagraph();
    const run = paragraph.runs[0] as Extract<DocRun, { type: 'text' }>;
    paragraph.alignment = 'thaiDistribute';
    paragraph.bidi = true;
    paragraph.tabStops = [{ pos: 216, alignment: 'decimal', leader: 'none' }];
    paragraph.runs = [
      { ...run, text: 'AB' }, { ...run, text: '\t' },
      { ...run, text: 'אבגד ', rtl: true },
      { ...run, text: 'Label 12.50 هذا نص' },
      { type: 'break', breakType: 'line' }, { ...run, text: 'tail' },
    ];
    const input = paragraphAcquisitionInput(paragraph, source);
    const base = options(services, {
      context: { ...context, baseRtl: true, isJustified: true, tabStops: paragraph.tabStops },
    });
    const at = (doNotExpandShiftReturn: boolean, startYPt: number) => ({
      ...base,
      environment: { ...base.environment, compat: compatProfile({ compatibilityMode: 15, doNotExpandShiftReturn }) },
      placement: { ...base.placement, startYPt },
    });
    const geometry = (result: ReturnType<typeof acquireParagraphResult>) => result.layout.lines.map(line =>
      line.placements.flatMap(placement => placement.kind === 'text'
        ? [[placement.text, placement.origin.xPt, placement.origin.yPt, placement.advancePt]] : []));
    const expanded = acquireParagraphResult(input, at(false, 72));
    const cold = (startYPt: number) => acquireParagraphResult(
      paragraphAcquisitionInput({ ...paragraph, runs: [...paragraph.runs] }, source), at(true, startYPt),
    );
    const coldSame = cold(72);
    const coldMoved = cold(92);
    expect(geometry(coldSame)).not.toEqual(geometry(expanded));
    // Moving the paragraph bypasses exact-result reuse but can still reuse
    // line acquisition; the changed tab anchor must agree with a cold layout.
    expect(geometry(acquireParagraphResult(input, at(true, 92)))).toEqual(geometry(coldMoved));
    expect(geometry(acquireParagraphResult(input, at(true, 72)))).toEqual(geometry(coldSame));
  });

  it('reacquires decimal geometry after provider lifecycle or method changes', () => {
    const engine = getDefaultBidiEngine();
    const geometry = (value: ReturnType<typeof acquireParagraphResult>) => value.layout.lines.map(line =>
      line.placements.flatMap(p => p.kind === 'text'
        ? [[p.text, p.origin.xPt, p.origin.yPt, p.advancePt]] : []));
    try {
      for (const change of ['same-object setter', 'method replacement']) {
        let reverse = change === 'method replacement';
        const adapter = {
          computeLevels: (...args: Parameters<typeof engine.computeLevels>) => engine.computeLevels(...args),
          reorderVisual: (...args: Parameters<typeof engine.reorderVisual>) => {
            const order = engine.reorderVisual(...args);
            return reverse ? order.reverse() : order;
          },
          getMirror: (...args: Parameters<typeof engine.getMirror>) => engine.getMirror(...args),
        };
        setBidiEngine(adapter);
        const services = scopedServices();
        const paragraph = textParagraph();
        const run = paragraph.runs[0] as Extract<DocRun, { type: 'text' }>;
        paragraph.bidi = true;
        paragraph.alignment = 'left';
        paragraph.tabStops = [{ pos: 216, alignment: 'decimal', leader: 'none' }];
        paragraph.runs = [{ ...run, text: 'AB' }, { ...run, text: '\t' },
          { ...run, text: '12.50 אבגד הוזח', rtl: true }];
        const input = paragraphAcquisitionInput(paragraph, source);
        const base = options(services, {
          context: { ...context, baseRtl: true, tabStops: paragraph.tabStops },
        });
        const at = (startYPt: number) => ({ ...base,
          environment: { ...base.environment, compat: compatProfile({ compatibilityMode: 15 }) },
          placement: { ...base.placement, startYPt } });
        const initial = geometry(acquireParagraphResult(input, at(72)));
        if (change === 'same-object setter') { reverse = true; setBidiEngine(adapter); }
        else adapter.reorderVisual = (...args) => engine.reorderVisual(...args);
        const cold = (y: number) => geometry(acquireParagraphResult(
          paragraphAcquisitionInput({ ...paragraph, runs: [...paragraph.runs] }, source), at(y),
        ));
        const coldSame = cold(72), coldMoved = cold(92);
        expect(coldSame).not.toEqual(initial);
        // Same placement exercises exact reuse; moving Y exercises the
        // reusable measured-line owner. Both must use the current provider.
        expect(geometry(acquireParagraphResult(input, at(72)))).toEqual(coldSame);
        expect(geometry(acquireParagraphResult(input, at(92)))).toEqual(coldMoved);
      }
    } finally { setBidiEngine(engine); }
  });

  it('disables zero-threshold content kerning whatever the compatibility mode', () => {
    const ctx = measureContext();
    ctx.measureText = function (text) {
      return {
        width: [...text].length * 5 - (this.fontKerning === 'normal' && text.includes('AV') ? 2 : 0),
        actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
        fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
      } as TextMetrics;
    };
    const services = createParagraphAcquisitionCacheServicesView(
      createLayoutServices(model(), { measureContext: ctx }),
    );
    const paragraph = textParagraph('AV');
    (paragraph.runs[0] as Extract<DocRun, { type: 'text' }>).kerning = 0;
    const input = paragraphAcquisitionInput(paragraph, source);
    const base = options(services, { measurer: { context: ctx, fontFamilyClasses: {} } });
    const at = (compatibilityMode: number | undefined, startYPt: number) => acquireParagraphResult(input, {
      ...base,
      environment: { ...base.environment, compat: compatProfile({ compatibilityMode }) },
      placement: { ...base.placement, startYPt },
    }).layout.lines[0]!.placements.find((placement) => placement.kind === 'text')?.kerning;
    // WORD_KERN_THRESHOLD_AUTHORITY: measured with the mode omitted and in
    // mode 15; an explicit zero is never a kerning threshold for content text.
    expect(at(14, 72)).toBe(false);
    expect(at(15, 73)).toBe(false);
    expect(at(14, 74)).toBe(false);
    expect(at(undefined, 75)).toBe(false);
  });

  it('reuses the immutable result across initial and field service views', () => {
    const services = scopedServices();
    const fieldView = createFieldAcquisitionServicesView(services, { totalPages: 1 });
    const input = paragraphAcquisitionInput(textParagraph(), source);
    const first = acquireParagraphResult(input, options(services));
    const firstLayoutLine = first.measured.lines[0]!.layout;
    const firstSegment = firstLayoutLine.segments![0]!;
    const originalMeasuredWidth = firstSegment.measuredWidth;
    let mutationError: unknown;
    try {
      Object.assign(firstSegment, { measuredWidth: originalMeasuredWidth + 100 });
    } catch (error) {
      mutationError = error;
    }
    const second = acquireParagraphResult(input, options(fieldView));

    expect(second).toBe(first);
    expect(mutationError).toBeInstanceOf(TypeError);
    expect(second.measured.lines[0]!.layout.segments![0]!.measuredWidth)
      .toBe(originalMeasuredWidth);
    expect(Object.isFrozen(second)).toBe(true);
    expect(Object.isFrozen(second.measured)).toBe(true);
    expect(Object.isFrozen(second.measured.lines)).toBe(true);
    expect(Object.isFrozen(second.measured.placement)).toBe(true);
    for (const line of second.measured.lines) {
      expect(Object.isFrozen(line)).toBe(true);
      expect(Object.isFrozen(line.layout)).toBe(true);
      expect(Object.isFrozen(line.layout.segments!)).toBe(true);
      for (const segment of line.layout.segments!) expect(Object.isFrozen(segment)).toBe(true);
    }

    const otherScope = scopedServices();
    expect(acquireParagraphResult(input, options(otherScope))).not.toBe(first);
    expect(acquireParagraphResult(
      paragraphAcquisitionInput(textParagraph(), source),
      options(services),
    )).not.toBe(first);
  });

  it('keeps the wrap-registry transaction outside a cached acquisition', () => {
    const services = scopedServices();
    const input = paragraphAcquisitionInput(textParagraph(), source);
    const owner = {};
    const before = accessParagraphWrapRegistry(owner, 'body:page:0:column:0');
    const first = acquireRegisteredParagraph(owner, input, options(services));
    const afterFirst = accessParagraphWrapRegistry(owner, 'body:page:0:column:0');
    const second = acquireRegisteredParagraph(owner, input, options(services));
    const afterSecond = accessParagraphWrapRegistry(owner, 'body:page:0:column:0');

    expect(second).toBe(first);
    expect(afterFirst).not.toBe(before);
    expect(afterSecond).not.toBe(afterFirst);
  });

  it('separates nominal carrier references in cache without moving paragraph flow', () => {
    const services = scopedServices();
    const missingEdges = {
      topPt: null, topStatus: 'missing', rightPt: null, rightStatus: 'missing',
      bottomPt: null, bottomStatus: 'missing', leftPt: null, leftStatus: 'missing',
    };
    const input = paragraphAcquisitionInput({ ...textParagraph(), runs: [
      { type: 'anchorHost', fontSize: 10, __anchorOccurrenceId: 'box' },
      { type: 'shape', widthPt: 20, heightPt: 8, presetGeometry: 'rect', subpaths: [],
        fill: { fillType: 'solid', color: 'FFFFFF' }, stroke: null,
        __anchorAcquisition: {
          occurrenceId: 'box',
          simplePosition: { enabled: false, status: 'valid', xPt: 0, xStatus: 'valid', yPt: 0, yStatus: 'valid' },
          horizontal: { relativeFrom: 'column', relativeFromStatus: 'valid', choice: { kind: 'offset', valuePt: 60 } },
          vertical: { relativeFrom: 'paragraph', relativeFromStatus: 'valid', choice: { kind: 'offset', valuePt: 4 } },
          extent: { widthPt: 20, widthStatus: 'valid', heightPt: 8, heightStatus: 'valid' },
          parentEffectExtent: missingEdges, anchorDistances: missingEdges,
          relativeSize: { horizontal: null, vertical: null },
          wrap: { kind: 'none', authoredKinds: ['wrapNone'], side: 'bothSides', distances: missingEdges, effectExtent: null, polygon: null },
          behavior: { behindDoc: false, behindDocStatus: 'valid', relativeHeight: 0, relativeHeightStatus: 'valid',
            locked: false, lockedStatus: 'valid', allowOverlap: true, allowOverlapStatus: 'valid',
            layoutInCell: true, layoutInCellStatus: 'valid' },
          group: null,
        },
      },
    ] } as unknown as DocParagraph, source);
    const anchorFrames = {
      page: { xPt: 0, yPt: 0, widthPt: 612, heightPt: 792 },
      margin: { xPt: 72, yPt: 72, widthPt: 468, heightPt: 648 },
      column: { xPt: 72, yPt: 72, widthPt: 468, heightPt: 648 },
      pageParity: 'odd' as const,
    };
    const plain = options(services, { anchorFrames,
      anchorCellBounds: { xPt: 0, yPt: 0, widthPt: 468, heightPt: 648 },
    });
    const nominal = { ...plain, paragraphAnchorReferenceDeltaPt: -35 };
    const first = acquireParagraphResult(input, nominal);
    const second = acquireParagraphResult(input, plain);
    const third = acquireParagraphResult(input, nominal);
    expect(first.layout.drawings[0]!.inkBounds.yPt).toBe(41);
    expect(second.layout.drawings[0]!.inkBounds.yPt).toBe(76);
    const flowLines = (layout: typeof first.layout) => layout.lines.map((line) => ({
      ...line, placements: line.placements.filter((placement) => placement.kind !== 'drawing'),
    }));
    expect(flowLines(first.layout)).toEqual(flowLines(second.layout));
    expect(first.layout.flowBounds).toEqual(second.layout.flowBounds);
    expect(second).not.toBe(first);
    expect(third).toBe(first);
    const frame = first.layout.anchorFrames![0]!;
    if (frame.status !== 'resolved') throw new Error('expected resolved nominal frame');
    expect(frame.geometry.objectFrame.yPt).toBe(41);
    if (frame.axes.vertical.status !== 'resolved') throw new Error('expected paragraph reference');
    expect(frame.axes.vertical.baseStartPt).toBe(37);
  });

  it('does not reuse public anchored drawings across distinct supplied frames', () => {
    const services = scopedServices();
    const input = paragraphAcquisitionInput({
      ...textParagraph(),
      runs: [{
        type: 'image',
        imagePath: 'word/media/image.png',
        mimeType: 'image/png',
        widthPt: 20,
        heightPt: 10,
        anchor: true,
        anchorXPt: 5,
        anchorYPt: 6,
        anchorXRelativeFrom: 'page',
        anchorYRelativeFrom: 'page',
      }],
    } as DocParagraph, source);
    const anchorFrames = {
      page: { xPt: 0, yPt: 0, widthPt: 612, heightPt: 792 },
      margin: { xPt: 72, yPt: 72, widthPt: 468, heightPt: 648 },
      column: { xPt: 72, yPt: 72, widthPt: 468, heightPt: 648 },
      pageParity: 'odd' as const,
    };
    const first = acquireParagraphResult(input, options(services, { anchorFrames }));
    const second = acquireParagraphResult(input, options(services, {
      anchorFrames: {
        ...anchorFrames,
        page: { ...anchorFrames.page, xPt: 100 },
      },
    }));

    expect(first.layout.drawings[0]?.flowBounds.xPt).toBe(5);
    expect(second.layout.drawings[0]?.flowBounds.xPt).toBe(105);
    expect(second).not.toBe(first);
  });

  it('keys the layoutInCell cell content height of an anchored paragraph', () => {
    const services = scopedServices();
    const input = paragraphAcquisitionInput({
      ...textParagraph(),
      runs: [{
        type: 'image', imagePath: 'word/media/image.png', mimeType: 'image/png',
        widthPt: 20, heightPt: 10, anchor: true, anchorXPt: 5, anchorYPt: 6,
        anchorXRelativeFrom: 'page', anchorYRelativeFrom: 'page',
      }],
    } as DocParagraph, source);
    const cell = { anchorCellBounds: { xPt: 0, yPt: 0, widthPt: 468, heightPt: 648 } };
    const key = (anchorCellContentHeightPt: number) => paragraphAcquisitionCacheKey(
      paragraphAcquisitionCacheOf(services)!, input,
      options(services, { ...cell, anchorCellContentHeightPt }),
    );
    // `word-layout-in-cell-reference-box`: the cell box height places the anchor.
    expect(key(32)).not.toBe(key(92));
  });

  it('keys the clear stop only for a paragraph with a clearing break', () => {
    // A footnote reserve moves the region's usable end (clearStopYPt) on
    // every page that carries a note; a paragraph without a clearing break
    // cannot read it, so its exact key (and its cache hit) stays put.
    const services = scopedServices();
    const cache = paragraphAcquisitionCacheOf(services)!;
    const key = (paragraph: DocParagraph, clearStopYPt: number | undefined) => {
      const base = options(services);
      return paragraphAcquisitionCacheKey(cache, paragraphAcquisitionInput(paragraph, source), {
        ...base,
        placement: {
          ...base.placement,
          ...(clearStopYPt === undefined ? {} : { clearStopYPt }),
        },
      });
    };
    const plain = textParagraph();
    expect(key(plain, 733.9)).toBe(key(plain, 761.9));
    expect(key(plain, 733.9)).toBe(key(plain, undefined));
    const lineBreak = { ...plain, runs: [...plain.runs, { type: 'break', breakType: 'line' } as DocRun] };
    expect(key(lineBreak, 733.9)).toBe(key(lineBreak, 761.9));
    const clearing = {
      ...plain,
      runs: [...plain.runs, { type: 'break', breakType: 'line', clear: 'all' } as DocRun],
    };
    expect(key(clearing, 733.9)).not.toBe(key(clearing, 761.9));
    expect(key(clearing, 733.9)).not.toBe(key(clearing, undefined));
  });

  it('retains only the two most recent placements for one paragraph input', () => {
    const services = scopedServices();
    const input = paragraphAcquisitionInput(textParagraph(), source);
    const at = (startYPt: number) => acquireParagraphResult(input, options(services, {
      placement: { ...options(services).placement, startYPt },
    }));

    const first = at(72);
    const second = at(73);
    expect(at(72)).toBe(first);
    at(74);

    expect(at(72)).toBe(first);
    expect(at(73)).not.toBe(second);
  });

  it('reuses line breaking after a vertical move but remeasures position-sensitive lines', () => {
    const services = scopedServices();
    const input = paragraphAcquisitionInput(textParagraph('a paragraph long enough to wrap across lines'), source);
    const base = options(services, {
      context: { ...context, spaceBeforePt: 6 },
      placement: { ...options(services).placement, availableWidthPt: 80 },
    });
    const at = (startYPt: number, overrides: Partial<ParagraphAcquisitionOptions> = {}) =>
      acquireParagraphResult(input, {
        ...base,
        placement: { ...base.placement, startYPt },
        ...overrides,
      });

    const first = at(72);
    const moved = at(92);
    expect(moved.measured.lines[0]!.layout).toBe(first.measured.lines[0]!.layout);
    expect(moved.measured.lines.map((line) => line.layout))
      .toEqual(first.measured.lines.map((line) => line.layout));
    expect(moved.layout.flowBounds.yPt).toBe(92);
    const withoutCache = acquireParagraphResult(
      paragraphAcquisitionInput(textParagraph('a paragraph long enough to wrap across lines'), source),
      { ...base, placement: { ...base.placement, startYPt: 92 } },
    );
    expect(moved.measured).toEqual(withoutCache.measured);
    expect(moved.layout).toEqual(withoutCache.layout);

    const suppressed = at(112, {
      placement: {
        ...base.placement, startYPt: 112, maximumYPt: 300, suppressSpaceBefore: true,
      },
    });
    const suppressedFresh = acquireParagraphResult(
      paragraphAcquisitionInput(textParagraph('a paragraph long enough to wrap across lines'), source),
      {
        ...base,
        placement: {
          ...base.placement, startYPt: 112, maximumYPt: 300, suppressSpaceBefore: true,
        },
      },
    );
    expect(suppressed.measured.lines[0]!.layout).toBe(first.measured.lines[0]!.layout);
    expect(suppressed.measured).toEqual(suppressedFresh.measured);
    expect(suppressed.layout).toEqual(suppressedFresh.layout);

    const nextPage = at(92, {
      flowDomainId: 'body:page:1:column:0',
      environment: { ...base.environment, pageIndex: 1, displayPageNumber: 2 },
    });
    expect(nextPage.measured.lines[0]!.layout).toBe(first.measured.lines[0]!.layout);
    expect(nextPage.layout.flowDomainId).toBe('body:page:1:column:0');

    const wrap = {
      skipTopAndBottomBands: ({ yPt }: { yPt: number }) => yPt,
      lineWindow: ({ topYPt, maximumWidthPt }: { topYPt: number; maximumWidthPt: number }) => ({
        topYPt,
        xOffsetPt: 0,
        maximumWidthPt: topYPt < 80 ? 30 : maximumWidthPt,
      }),
    };
    const wrapped = (startYPt: number) => at(startYPt, {
      placement: { ...base.placement, startYPt, wrap },
    });
    const high = wrapped(72);
    const low = wrapped(92);
    expect(high.measured.lines.length).toBeGreaterThan(low.measured.lines.length);
    expect(low.measured.lines[0]!.layout).not.toBe(high.measured.lines[0]!.layout);
  });

  it('lays a paragraph out once for one start reached by differently rounded sums', () => {
    const services = scopedServices();
    const paragraph = paragraphAcquisitionInput(textParagraph(), source);
    const at = (startYPt: number, extra: Partial<ParagraphAcquisitionOptions> = {}) => {
      const base = options(services, extra);
      return acquireParagraphResult(paragraph, { ...base, placement: { ...base.placement, startYPt } });
    };
    // Lines of 13.62 pt: added to the cursor one by one, or as a height first.
    const linePt = 13.62;
    const oneByOne = 72 + linePt + linePt + linePt;
    const together = 72 + (linePt + linePt + linePt);
    expect(oneByOne).not.toBe(together);
    expect(at(together)).toBe(at(oneByOne));
    // The smallest step between authored positions stays one.
    expect(at(oneByOne + 1 / 122_880_000)).not.toBe(at(oneByOne));
    // Beside a float the exact start decides.
    const wrap: WrapExclusion = {
      id: 'float', wrap: 'square', wrapSide: 'bothSides',
      bounds: { xPt: 100, yPt: 0, widthPt: 20, heightPt: together },
      polygon: [],
    } as unknown as WrapExclusion;
    expect(at(oneByOne, { exclusions: [wrap] }).measured.placement.startYPt).toBe(oneByOne);
  });

  it('keeps page-field text in the line-breaking identity', () => {
    const services = scopedServices();
    const field = {
      ...textParagraph().runs[0],
      type: 'field', fieldType: 'page', instruction: 'PAGE', fallbackText: '1',
    } as DocRun;
    const input = paragraphAcquisitionInput({
      ...textParagraph(), runs: [field],
    } as DocParagraph, source);
    const base = options(services);
    const atPage = (pageIndex: number) => acquireParagraphResult(input, {
      ...base,
      environment: {
        ...base.environment,
        pageIndex,
        displayPageNumber: pageIndex + 1,
      },
    });
    const first = atPage(0);
    const second = atPage(1);
    const text = (result: typeof first) => result.measured.lines.flatMap((line) =>
      line.layout.segments!.flatMap((segment) => 'text' in segment ? [segment.text] : [])).join('');

    expect(text(first)).toBe('1');
    expect(text(second)).toBe('2');
    expect(second.measured.lines[0]!.layout).not.toBe(first.measured.lines[0]!.layout);
  });

  it('reuses a placed paragraph across pagination passes that change only values it cannot read', () => {
    const services = scopedServices();
    const input = paragraphAcquisitionInput(textParagraph(), source);
    const base = options(services);
    const first = acquireParagraphResult(input, base);
    // A later field-convergence pass knows the document's real page count and
    // page numbering, and every pass carries the whole document's note
    // numbers. A text-only paragraph at the same placement reads none of them.
    const laterPass = acquireParagraphResult(input, {
      ...base,
      environment: {
        ...base.environment,
        totalPages: 700,
        displayPageNumber: 9,
        pageNumberFormat: 'upperRoman',
        currentDateMs: 101,
        noteNumbers: new Map([['footnote:1', 1], ['footnote:2', 2]]),
      },
    });

    expect(laterPass).toBe(first);
  });

  it('keys page-field and note values for paragraphs that read them', () => {
    const services = scopedServices();
    const cache = paragraphAcquisitionCacheOf(services)!;
    const base = options(services);
    const run = textParagraph().runs[0]!;
    const withRun = (extra: object) =>
      paragraphAcquisitionInput({ ...textParagraph(), runs: [{ ...run, ...extra } as DocRun] }, source);
    const numPages = withRun({
      type: 'field', fieldType: 'numPages', instruction: 'NUMPAGES', fallbackText: '1',
    });
    const noteReference = withRun({ noteRef: { kind: 'footnote', id: '1' } });
    const key = (
      input: ParagraphAcquisitionInput,
      environment: Partial<ParagraphAcquisitionOptions['environment']>,
    ) => paragraphAcquisitionCacheKey(cache, input, {
      ...base, environment: { ...base.environment, ...environment },
    });

    expect(key(numPages, { totalPages: 2 })).not.toBe(key(numPages, {}));
    expect(key(noteReference, { noteNumbers: new Map([['footnote:1', 2]]) }))
      .not.toBe(key(noteReference, { noteNumbers: new Map([['footnote:1', 1]]) }));
  });

  it('keys every value that can change acquisition output', () => {
    const services = scopedServices();
    const cache = paragraphAcquisitionCacheOf(services);
    expect(cache).toBeDefined();
    const anchoredCompleteTextBox = {
      ...paragraphAcquisitionInput(textParagraph(), source),
      runs: [{
        type: 'shape',
        textBlocks: [],
        anchorAcquisitionInput: { occurrenceId: 'anchor:0' },
        textBoxInput: { kind: 'complete', source, blockCount: 0 },
      }],
    } as unknown as ParagraphAcquisitionInput;
    const base = options(services, {
      anchorCollisions: [],
      anchorCellBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 100 },
      anchorFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 612, heightPt: 792 },
        margin: { xPt: 72, yPt: 72, widthPt: 468, heightPt: 648 },
        column: { xPt: 72, yPt: 72, widthPt: 468, heightPt: 648 },
        pageParity: 'odd',
      },
      acquireCompleteStory: () => ({}) as never,
    });
    const key = (
      optionOverrides: Partial<ParagraphAcquisitionOptions> = {},
      continuation?: Parameters<typeof acquireParagraphResult>[2],
    ) => paragraphAcquisitionCacheKey(
      cache!,
      anchoredCompleteTextBox,
      { ...base, ...optionOverrides },
      continuation,
    );
    const exclusion: WrapExclusion = {
      id: 'float:0',
      wrap: 'square',
      bounds: { xPt: 1, yPt: 2, widthPt: 3, heightPt: 4 },
      polygon: [],
      verticalOwnership: 'host',
    };
    const keys = [
      key(),
      key({ id: 'paragraph:1' }),
      key({ source: { ...source, path: [1] } }),
      key({ flowDomainId: 'other' }),
      key({ ordinaryFlow: false }),
      key({ placement: { ...base.placement, startYPt: 73 } }),
      key({ context: { ...base.context, spaceBeforePt: 1 } }),
      key({ measurer: { ...base.measurer, context: measureContext() } }),
      key({ measurer: { ...base.measurer, fontFamilyClasses: { latin: 'serif' } } }),
      key({ environment: { ...base.environment, pageIndex: 1 } }),
      key({ environment: { ...base.environment, totalPages: 2 } }),
      key({ environment: { ...base.environment, displayPageNumber: 2 } }),
      key({ environment: { ...base.environment, pageNumberFormat: 'upperRoman' } }),
      key({ environment: { ...base.environment, currentDateMs: 101 } }),
      key({ environment: { ...base.environment, noteNumbers: new Map([['footnote:1', 1]]) } }),
      key({ environment: { ...base.environment, noteReferenceNumber: 1 } }),
      key({ environment: {
        ...base.environment,
        noteNumbering: {
          footnote: { format: 'decimal', start: 1 },
          endnote: { format: 'lowerRoman', start: 1 },
        },
      } }),
      key({ environment: { ...base.environment, pageWritingMode: 'vertical-lr' } }),
      key({ environment: { ...base.environment, verticalCJK: true } }),
      key({ environment: { ...base.environment, verticalPageFrame: true } }),
      key({ environment: { ...base.environment, documentHasEastAsianText: true } }),
      key({ environment: { ...base.environment, compat: compatProfile({ useFeLayout: true }) } }),
      key({ environment: { ...base.environment, compat: compatProfile({ lineWrapLikeWord6: true }) } }),
      key({ environment: {
        ...base.environment,
        compat: compatProfile({ balanceSingleByteDoubleByteWidth: true }),
      } }),
      key({ environment: {
        ...base.environment,
        resolvedLocalFonts: {
          'test sans': {
            requestedFamily: 'Test Sans',
            ascentPt: 8,
            descentPt: 2,
            lineGapPt: 0,
            unitsPerEm: 10,
          },
        },
      } as never }),
      key({ environment: {
        ...base.environment,
        layoutServices: {
          ...services,
          text: { ...services.text, fingerprint: 'other-text' },
        },
      } }),
      key({ environment: {
        ...base.environment,
        verticalGlyphMeasurement: {
          fingerprint: 'vertical:other',
          measureRunInkExtra: () => 0,
          planRun: () => [],
        },
      } }),
      key({ exclusions: [exclusion] }),
      key({ anchorCollisions: [{
        occurrenceId: 'prior',
        bounds: { xPt: 1, yPt: 2, widthPt: 3, heightPt: 4 },
        horizontalOwnership: 'host',
        verticalOwnership: 'host',
      }] }),
      key({ paragraphBorderEdges: { top: 'none', bottom: 'bottom' } }),
      key({ trailingExtentPt: 1 }),
      key({ containerShading: '#ffffff' }),
      key({ continuesFromPrevious: true }),
      key({ sourceRangeStart: 1 }),
      key({ anchorCellBounds: { xPt: 1, yPt: 0, widthPt: 100, heightPt: 100 } }),
      key({ anchorFrames: {
        ...base.anchorFrames!,
        pageParity: 'even',
      } }),
      key({ acquireCompleteStory: () => ({}) as never }),
      key({}, { boundary: { kind: 'line', index: 1 } } as never),
    ];

    expect(new Set(keys)).toHaveLength(keys.length);
  });

  it('keys service identities and kinsoku sets by exact session ordinals', () => {
    const services = scopedServices();
    const cache = paragraphAcquisitionCacheOf(services)!;
    const input = paragraphAcquisitionInput(textParagraph(), source);
    const base = options(services);
    const key = (overrides: Partial<ParagraphAcquisitionOptions>) =>
      paragraphAcquisitionCacheKey(cache, input, { ...base, ...overrides });
    // A production text-service fingerprint spells out the document's whole
    // font-metric snapshot; every retained key used to repeat it.
    const withText = (fingerprint: string) => ({
      environment: {
        ...base.environment,
        layoutServices: { ...services, text: { ...services.text, fingerprint } },
      },
    });
    const large = `text:${'m'.repeat(60_000)}`;
    const largeKey = key(withText(large));
    expect(largeKey.length).toBeLessThan(4_096);
    expect(key(withText(`${large.slice(0, -1)}n`))).not.toBe(largeKey);
    expect(key(withText(large.slice()))).toBe(largeKey);

    // A value-equal rule set from another object must still hit, or the
    // session miss budget would be spent on a spurious re-acquisition.
    const kinsoku = {
      enabled: DEFAULT_KINSOKU_RULES.enabled,
      lineStartForbidden: new Set([...DEFAULT_KINSOKU_RULES.lineStartForbidden].reverse()),
      lineEndForbidden: new Set(DEFAULT_KINSOKU_RULES.lineEndForbidden),
    };
    expect(key({ context: { ...base.context, kinsoku } })).toBe(key({}));
    expect(key({ context: { ...base.context, kinsoku: { ...kinsoku, enabled: !kinsoku.enabled } } }))
      .not.toBe(key({}));
  });

  it('seals acquireParagraphResult and sliceParagraphLayout as processed roots without mutating caller inputs', () => {
    const services = scopedServices();
    const callerSource: SourceRef = { story: 'body', storyInstance: 'body', path: [0] };
    const callerExclusion: WrapExclusion = {
      id: 'float:caller',
      wrap: 'square',
      bounds: { xPt: 200, yPt: 0, widthPt: 40, heightPt: 20 },
      polygon: [],
      verticalOwnership: 'host',
    };
    const input = paragraphAcquisitionInput(
      textParagraph('First line of text followed by enough words to wrap onto a second line.'),
      callerSource,
    );
    // As the engine's layout run issues it (paragraphMeasurementEnvironment):
    // only such an acquisition is sealed in place.
    const engineOptions = options(services);
    const acquired = acquireParagraphResult(input, {
      ...options(services, {
        environment: { ...engineOptions.environment, engineIssued: ENGINE_ISSUED_ACQUISITION },
        source: callerSource,
        exclusions: [callerExclusion],
        placement: {
          ...options(services).placement,
          availableWidthPt: 100,
        },
      }),
    });
    expect(isProcessedPlainDataRoot(acquired.layout)).toBe(true);
    expect(Object.isFrozen(callerExclusion)).toBe(false);
    expect(acquired.layout.lines.length).toBeGreaterThanOrEqual(2);

    // A caller's continuation keeps the slice freeze-only; one the engine
    // built (engineContinuation) lets it be sealed.
    const callerContinuation = {
      lineStart: 0,
      lineEnd: 1,
      continuesFromPrevious: false,
      continuesOnNext: true,
    };
    expect(isProcessedPlainDataRoot(sliceParagraphLayout(acquired.layout, callerContinuation))).toBe(false);
    const slice = sliceParagraphLayout(acquired.layout, engineContinuation({ ...callerContinuation }));
    expect(isProcessedPlainDataRoot(slice)).toBe(true);
    expect(hasEngineProvenance(slice)).toBe(true);
    const origPlacement = acquired.layout.lines[0]?.placements[0];
    const slicePlacement = slice.lines[0]?.placements[0];
    expect(origPlacement?.kind).toBe('text');
    expect(slicePlacement?.kind).toBe('text');
    if (origPlacement?.kind === 'text' && slicePlacement?.kind === 'text') {
      expect(slicePlacement.typography).toBe(origPlacement.typography);
      expect(slicePlacement.paintOps).toBe(origPlacement.paintOps);
    }
  });
});
