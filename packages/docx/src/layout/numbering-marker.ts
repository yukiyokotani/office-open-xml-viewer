import { DEFAULT_DOCX_COMPAT_PROFILE, type DocxCompatProfile } from './compat-profile.js';
import { canvasFontString, isSymbolFontFamily, symbolTextToUnicodeSegments } from '@silurus/ooxml-core';
import type { NumberingInfo, TabStop } from '../types.js';
import {
  wordArabicTextKerned,
  wordNumberingSuffixAcceptsCoincidentListTab,
  wordNumberingSuffixBodyFloorPt,
  wordVerticalSingleLinePx,
} from './line-compatibility.js';
import { nextTabStop, type TextLayoutService, type TextShapeRequest, type TextShapeResult } from './text.js';
import type { DeepReadonly, NumberingMarkerShapeInput } from './types.js';
import type { VerticalGlyphMeasurementService } from './measurement-capabilities.js';
import { symbolTextTurns } from '../line-breaker/vertical-text.js';
import type { ResolvedFontMetric } from './text.js';
import { fontLineBoxProjection, indexedFontMetrics, selectResourceMetric, selectedFontLineMetric, wordLineBoxes } from '../line-breaker/font-metrics.js';

export interface NumberingMarkerTextLayout {
  readonly shape: TextShapeResult;
  readonly fontSizePx: number;
  readonly lineBox: NumberingMarkerLineBox;
}

export interface NumberingMarkerLineBox {
  readonly ascentPt: number;
  readonly descentPt: number;
  readonly intendedSinglePt: number;
  /** The head side of the marker in an upright vertical line: half its
   * vertical single line (WORD_VERTICAL_LINE_CENTRED_BOX). */
  readonly verticalAscentPt: number;
}

export interface NumberingMarkerGeometry {
  readonly bodyOffsetPt: number;
  readonly markerText: string;
  readonly markerWidthPt: number;
  readonly markerShiftPt: number;
  readonly shape: TextShapeResult | null;
  readonly lineBox?: NumberingMarkerLineBox;
  /** The planned cells of each span of `shape` in an upright vertical line. */
  readonly verticalCells?: readonly ReturnType<VerticalGlyphMeasurementService['planRun']>[];
}

/** The marker's Canvas kerning (§17.3.2.19). */
export function numberingMarkerKerning(input: NumberingMarkerShapeInput | undefined, text: string): 'normal' | 'none' {
  return input?.kerning || wordArabicTextKerned(text) ? 'normal' : 'none';
}

/** Marker interval in the paragraph's logical-leading coordinate system. */
export function numberingMarkerLogicalInterval(input: Readonly<{
  leadingIndentPt: number;
  authoredFirstIndentPt: number;
  markerShiftPt: number;
  markerWidthPt: number;
}>): Readonly<{ startPt: number; endPt: number }> {
  const startPt = input.leadingIndentPt
    + input.authoredFirstIndentPt
    + input.markerShiftPt;
  return { startPt, endPt: startPt + input.markerWidthPt };
}

/** Convert the same logical-leading marker interval to physical page X. Keeping
 * this conversion beside intrinsic marker geometry prevents RTL auto-width
 * acquisition and final retained placement from choosing different origins. */
export function numberingMarkerPhysicalLeft(input: Readonly<{
  baseRtl: boolean;
  alignedLeadingEdgePt: number;
  authoredFirstIndentPt: number;
  markerShiftPt: number;
  markerWidthPt: number;
}>): number {
  const logicalStartPt = input.authoredFirstIndentPt + input.markerShiftPt;
  return input.baseRtl
    ? input.alignedLeadingEdgePt - logicalStartPt - input.markerWidthPt
    : input.alignedLeadingEdgePt + logicalStartPt;
}

/** Apply retained marker geometry to an otherwise parser-independent paragraph context. */
export function applyNumberingBodyOffset<Context extends Readonly<{
  baseRtl: boolean;
  firstIndentPt: number;
  physicalIndentLeftPt: number;
  physicalIndentRightPt: number;
  defaultTabPt: number;
}>>(
  context: Context,
  input: Readonly<{
    numbering: DeepReadonly<NumberingInfo> | null;
    markerInput?: NumberingMarkerShapeInput;
    authoredFirstIndentPt: number;
    tabStops: readonly TabStop[];
    defaultTabPt?: number;
    compat?: DocxCompatProfile;
    service?: TextLayoutService;
    clusterGeometry?: boolean;
    verticalGlyphs?: VerticalGlyphMeasurementService;
  }>,
): Context {
  const { numbering, markerInput, service } = input;
  const hasMarker = numbering != null
    && (numbering.text !== '' || numbering.picBulletImagePath != null);
  if (!numbering || !markerInput || !service || !hasMarker) return context;
  const geometry = resolveNumberingMarkerGeometry(numbering, markerInput, {
    authoredFirstIndentPt: input.authoredFirstIndentPt,
    leadingIndentPt: context.baseRtl ? context.physicalIndentRightPt : context.physicalIndentLeftPt,
    tabStops: input.tabStops,
    defaultTabPt: input.defaultTabPt ?? context.defaultTabPt,
    ...(input.compat ? { compat: input.compat } : {}),
    ...(input.verticalGlyphs ? { verticalGlyphs: input.verticalGlyphs } : {}),
  }, service, input.clusterGeometry ?? true);
  return {
    ...context,
    firstIndentPt: geometry.bodyOffsetPt,
    numberingMarkerGeometry: geometry,
  };
}

/** Shape numbering text through the document's one font authority. ECMA-376
 * §17.9.6 applies the level rPr to the marker, while §17.3.2.26 selects a
 * slot for each scalar; a mixed marker therefore cannot be represented by one
 * leading-code-point family. Older parser models still enter the service using
 * their public ascii/eastAsia projection, but selection and exact Canvas routes
 * remain owned by TextLayoutService. */
export function shapeNumberingMarkerText(
  input: NumberingMarkerShapeInput,
  text: string,
  scale: number,
  service: TextLayoutService | undefined,
  clusterGeometry = true,
  /** Text converted from a symbol font takes that font's sides. */
  symbolBox?: Partial<ResolvedFontMetric>,
): NumberingMarkerTextLayout | null {
  if (!service) return null;
  const request: { -readonly [K in keyof TextShapeRequest]: TextShapeRequest[K] } = {
    text,
    fontSizePt: input.fontSizePt * scale,
    fonts: input.fonts,
    themeFonts: input.themeFonts,
    themeFontPresence: input.themeFontPresence,
    weight: input.weight,
    style: input.style,
    complexScript: input.complexScript,
    fontHint: input.fontHint,
    eastAsiaLanguage: input.eastAsiaLanguage,
    kerning: input.kerning ?? false,
    measure: true,
    clusterGeometry,
  };
  // Language facts join the request only where the marker names them, so an
  // untagged marker keeps its request shape.
  if (input.language !== undefined) request.language = input.language;
  if (input.complexScriptLanguage !== undefined) request.complexScriptLanguage = input.complexScriptLanguage;
  if (input.canvasEastAsiaLanguage !== undefined) request.canvasEastAsiaLanguage = input.canvasEastAsiaLanguage;
  if (input.scriptClassLanguage !== undefined) request.scriptClassLanguage = input.scriptClassLanguage;
  const shape = service.shape(request);
  const metrics = indexedFontMetrics(service.fontMetrics ?? service.localMetrics ?? {});
  // Another producer's markers keep Word's projection.
  const projection = wordLineBoxes(service) ? fontLineBoxProjection(service, false) : 'word';
  let ascentPt = 0;
  let descentPt = 0;
  let intendedSinglePt = 0;
  let verticalAscentPt = 0;
  for (const span of shape.spans) {
    const { resourceMetric, lineMetric } = symbolBox ? { resourceMetric: symbolBox, lineMetric: symbolBox } : selectedFontLineMetric(
      selectResourceMetric(metrics, span.font, span.text), true, projection,
    );
    const design = resourceMetric?.lineHeightRatio != null ? resourceMetric : undefined;
    // Body text admits these same selected-face sides. Using raw Canvas boxes
    // only for markers adds device-pixel rounding to otherwise precise lines,
    // including same-face/same-size numbered headings near a keepNext boundary.
    const ownsSides = design?.designAscentRatio != null && design.designDescentRatio != null;
    const spanAscentPt = ownsSides ? design.designAscentRatio! * input.fontSizePt * scale : span.ascentPt;
    const spanDescentPt = ownsSides ? design.designDescentRatio! * input.fontSizePt * scale : span.descentPt;
    ascentPt = Math.max(ascentPt, spanAscentPt);
    descentPt = Math.max(descentPt, spanDescentPt);
    const ratio = span.script === 'eastAsia'
      ? lineMetric?.eastAsianLineHeightRatio ?? lineMetric?.lineHeightRatio
      : lineMetric?.lineHeightRatio;
    const singlePt = (ratio ?? 0) * input.fontSizePt * scale;
    intendedSinglePt = Math.max(intendedSinglePt, singlePt);
    verticalAscentPt = Math.max(verticalAscentPt, wordVerticalSingleLinePx(
      singlePt > 0 ? singlePt : spanAscentPt + spanDescentPt, input.fontSizePt * scale,
      design ? design.farEastCodePage === true : span.script === 'eastAsia', scale) / 2);
  }
  const lineBox = Object.freeze(shape.spans.length > 0 ? { ascentPt, descentPt, intendedSinglePt, verticalAscentPt }
    : { ascentPt: shape.ascentPt, descentPt: shape.descentPt, intendedSinglePt: 0,
        verticalAscentPt: (shape.ascentPt + shape.descentPt) / 2 });
  return { shape, fontSizePx: input.fontSizePt * scale, lineBox };
}

/** Resolve the tab synthesized by w:suff="tab". ST_TabJc `num` identifies the
 * list tab between the marker and paragraph contents. The coincident-stop branch
 * is governed by WORD_NUMBERING_SUFFIX_COINCIDENT_LIST_TAB; ordinary tab
 * characters retain the strictly-forward {@link nextTabStop} rule. */
function numberingSuffixTabStop(
  currentMarginPt: number,
  tabStops: readonly TabStop[],
  defaultTabPt: number,
): Readonly<{ pos: number }> | null {
  const coincidentListStop = tabStops.find((stop) =>
    wordNumberingSuffixAcceptsCoincidentListTab(currentMarginPt, stop));
  return coincidentListStop
    ?? nextTabStop(currentMarginPt, [...tabStops], defaultTabPt);
}

/** Resolve the marker and suffix once in document points. The body offset is a
 * measurement input, not paint-time decoration: line breaking and retained
 * placement must consume this same value or a hanging list acquires a different
 * first-line partition from the one it paints. */
export function resolveNumberingMarkerGeometry(
  numbering: DeepReadonly<NumberingInfo>,
  markerInput: NumberingMarkerShapeInput,
  input: Readonly<{
    authoredFirstIndentPt: number;
    /** Start indent: the right one of a right-to-left paragraph. */
    leadingIndentPt: number;
    /** Observed legacy false-flag numbering window. Ordinary custom/grid
     * coordinates follow this origin; the implicit indent stop does not. */
    suffixFrameOriginPt?: number;
    tabStops: readonly TabStop[];
    defaultTabPt: number;
    /** Document profile; absent means DEFAULT_DOCX_COMPAT_PROFILE. */
    compat?: DocxCompatProfile;
    /** The planner of an upright vertical line, whose label paints and takes
     * the cells its text would (WORD_VERTICAL_LINE_CENTRED_BOX). */
    verticalGlyphs?: VerticalGlyphMeasurementService;
  }>,
  service: TextLayoutService,
  clusterGeometry = true,
): NumberingMarkerGeometry {
  // A symbol-font marker (§17.9.x w:lvlText in Symbol/Wingdings...) is judged
  // against the font the text service selects for it, exactly as run text
  // (core symbol-font.ts), and is then shaped as ONE run, as every marker is:
  //   - no code converts: the authored codes, in the marker's symbol slots;
  //   - codes convert and the face draws none of the marker's codes (the font
  //     is missing or Unicode-encoded, like Apple's Symbol): the converted
  //     text. It keeps the authored slots, as in 0.89, only when every
  //     character of it lies above U+00FF, where no symbol cmap reads a
  //     character as a code; otherwise every slot is cleared (a
  //     Unicode-capable generic route), because a symbol cmap would re-read
  //     e.g. a converted U+00A9 as its own code 0xA9 (a heart in Symbol), and
  //     whether a face reads a Latin-1 character as itself cannot be
  //     established. The colour proof of the conversion was made in the
  //     cleared route, so the authored slots are also given up where they
  //     would paint the text in its own colours, and for a target written
  //     with VS15;
  //   - codes convert while the face draws another code of the same marker
  //     (a face with only part of its encoding): one run cannot take both
  //     routes, so the marker stays as authored, as before this conversion.
  const markerFamily = numbering.fontFamily ?? markerInput.fonts.ascii ?? null;
  const slots = [markerInput.fonts, markerInput.themeFonts].flatMap((fonts) => fonts
    ? [fonts.ascii, fonts.highAnsi, fonts.eastAsia, fonts.complexScript] : []);
  const markerSlots = {
    fonts: markerInput.fonts, themeFonts: markerInput.themeFonts, themeFontPresence: markerInput.themeFontPresence,
    weight: markerInput.weight, style: markerInput.style, complexScript: markerInput.complexScript,
    fontHint: markerInput.fontHint, eastAsiaLanguage: markerInput.eastAsiaLanguage,
  };
  // Slots carry the effective level rPr. Where a slot that shaping selects
  // does not name a symbol font (an older/public model, or a complex-script
  // marker whose cs slot names a text face), the lvlText codes still belong
  // to the marker's symbol font (§17.9.x): the marker is judged, and its kept
  // codes shaped, in that family alone.
  const slotted = service.scalarFamily
    ? [...numbering.text].every((character) => isSymbolFontFamily(service.scalarFamily!(markerSlots, character)))
    : slots.some(isSymbolFontFamily);
  const symbolMarker = !numbering.picBulletImagePath && [markerFamily, ...slots].some(isSymbolFontFamily);
  const keptInput: NumberingMarkerShapeInput = slotted || !symbolMarker || !isSymbolFontFamily(markerFamily) ? markerInput : {
    ...markerInput,
    fonts: { ascii: markerFamily, highAnsi: markerFamily, eastAsia: markerFamily, complexScript: markerFamily },
    themeFonts: undefined,
    themeFontPresence: undefined,
  };
  const keptSlots = { ...markerSlots, fonts: keptInput.fonts, themeFonts: keptInput.themeFonts, themeFontPresence: keptInput.themeFontPresence };
  const judged = !symbolMarker ? [{ text: numbering.text, mapped: false }]
    : service.symbolText?.({ ...keptSlots, text: numbering.text })
      ?? symbolTextToUnicodeSegments(numbering.text, markerFamily);
  const judgedText = judged.map((part) => part.text).join('');
  const drawnAsSymbol = (slotsOf: typeof markerSlots, text: string) =>
    [...text].some((character) => service.symbolDraws?.(slotsOf, character) === true);
  const anyConverted = judged.some((part) => part.mapped);
  // "Draws another code": a code the judgement kept. (A native code that
  // was nevertheless converted, see SymbolTextOptions.keepsShifted, is not.)
  const converted = anyConverted
    && !judged.some((part) => !part.mapped && drawnAsSymbol(keptSlots, part.text));
  // A kept code takes its judged form: a bare code that bidi mirroring would
  // replace is written F0-shifted there (core symbol-font.ts). So a wholly
  // kept marker is the judged text, and a partly native one is the authored
  // text with each kept code in that form (judged code by code; the codes
  // that would have converted stay as authored).
  const authoredKept = () => [...numbering.text].map((character) => {
    const parts = service.symbolText?.({ ...keptSlots, text: character });
    return parts?.length === 1 && !parts[0]!.mapped ? parts[0]!.text : character;
  }).join('');
  const markerText = numbering.picBulletImagePath ? ''
    : converted || !anyConverted ? judgedText : authoredKept();
  const symbolBox = converted ? service.symbolLineBox?.({ ...keptSlots, text: numbering.text }) : undefined;
  const markerLayout = markerText
    ? shapeNumberingMarkerText(
        !converted ? keptInput
          : [...markerText].every((character) => character.codePointAt(0)! > 0xff && character !== '\uFE0E')
            && service.symbolMonochrome?.(markerSlots, markerText) !== false ? markerInput
            : { ...markerInput, fonts: { ascii: null, highAnsi: null, eastAsia: null, complexScript: null },
              themeFonts: undefined, themeFontPresence: undefined },
        markerText,
        1,
        service,
        clusterGeometry,
        symbolBox,
      ) ?? null
    : null;
  const markerShape = markerLayout?.shape ?? null;
  const turned = symbolTextTurns(symbolMarker && (slotted || isSymbolFontFamily(markerFamily)), markerText);
  const verticalCells = input.verticalGlyphs && markerShape?.spans.map((span) => input.verticalGlyphs!.planRun({
    turned,
    ...(symbolBox ? { turnedCenterPt: (symbolBox.designAscentRatio - symbolBox.designDescentRatio) / 2 * markerInput.fontSizePt } : {}),
    text: span.text,
    font: canvasFontString(span.fontRoute, markerInput.fontSizePt, span.font.weight, span.font.style),
    fontKerning: numberingMarkerKerning(markerInput, span.text),
    lang: span.fontRoute.lang,
    fontSizePt: markerInput.fontSizePt,
    letterSpacingPt: 0,
    charScale: 1,
    growTrRotateInk: true,
    writingMode: 'vertical-rl',
  }));
  const markerWidthPt = numbering.picBulletImagePath
    ? numbering.picBulletWidthPt ?? markerInput.fontSizePt
    : verticalCells ? verticalCells.flat().reduce((sum, cell) => sum + cell.advancePt, 0)
    : markerShape?.advancePt ?? 0;
  const markerShiftPt = numbering.jc === 'right'
    ? -markerWidthPt
    : numbering.jc === 'center' ? -markerWidthPt / 2 : 0;
  const markerEndPt = input.authoredFirstIndentPt + markerShiftPt + markerWidthPt;
  const suffix = numbering.suff || 'tab';
  let bodyOffsetPt = markerEndPt;
  if (suffix === 'space') {
    // §17.9.28 / §17.18.46: the suffix is one U+0020 space. It is measured
    // in the marker's own resolved font at the marker size, through the same
    // text service and fallback as every other font; no face is substituted.
    bodyOffsetPt += shapeNumberingMarkerText(
      markerInput,
      ' ',
      1,
      service,
      clusterGeometry,
    )?.shape.advancePt ?? 0;
  } else if (suffix === 'tab') {
    bodyOffsetPt = 0;
    // `word-numbering-marker-overflow-tab-advance`
    if (markerEndPt > 0) {
      const origin = input.suffixFrameOriginPt;
      const stop = origin === undefined
        ? numberingSuffixTabStop(input.leadingIndentPt + markerEndPt, input.tabStops, input.defaultTabPt)
        : numberingSuffixTabStop(input.leadingIndentPt + markerEndPt - origin,
          [...input.tabStops, { pos: Math.max(input.leadingIndentPt, origin) - origin, alignment: 'num', leader: 'none' }],
          input.defaultTabPt);
      bodyOffsetPt = stop ? stop.pos + (origin ?? 0) - input.leadingIndentPt : markerEndPt;
    } else if (markerEndPt < 0) {
      // `word-numbering-suffix-stop-inside-hanging-indent`
      const ignoresIndent = input.compat?.doNotUseIndentAsNumberingTabStop === true;
      const indentPt = input.leadingIndentPt - (input.suffixFrameOriginPt ?? 0);
      const fromPt = indentPt + markerEndPt;
      const custom = nextTabStop(fromPt, input.tabStops, 0);
      const stop = custom ?? (ignoresIndent ? nextTabStop(fromPt, [], input.defaultTabPt) : null);
      if (stop && (stop.pos < indentPt || (custom && ignoresIndent))) bodyOffsetPt = stop.pos - indentPt;
    }
  }
  // `word-numbering-hanging-region-suffix-body`: a nothing or space suffix
  // body may start inside the hanging region (§17.9.28), never before the
  // paragraph frame edge.
  bodyOffsetPt = Math.max(wordNumberingSuffixBodyFloorPt(input.leadingIndentPt), bodyOffsetPt);
  return {
    bodyOffsetPt,
    markerText,
    markerWidthPt,
    markerShiftPt,
    shape: markerShape,
    ...(markerLayout ? { lineBox: markerLayout.lineBox } : {}),
    ...(verticalCells ? { verticalCells } : {}),
  };
}
