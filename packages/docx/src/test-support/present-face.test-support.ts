import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import { nativeRouteLineRequests } from '../layout-runtime.js';
import { wordOpenTypeAutoLineRatios } from '../layout/line-compatibility.js';
import { nativeRouteMetricKey, type NativeRouteLineMetric } from '../layout/font-service.js';
import type { DocxDocumentModel } from '../types.js';

/** The CSS normal line a host measures for an installed fixture face, in
 * design units: its Canvas font box (ascent, descent) and the normal-line
 * leading above it. */
export interface FixtureFaceLine {
  readonly unitsPerEm: number;
  readonly ascent: number;
  readonly descent: number;
  readonly lineGap: number;
}

/**
 * Native route metrics for authored faces the viewing host has installed, as
 * layout receives them from the route measurement (native-route-line-metrics
 * .ts admitDocxNativeRouteLines) for every route of `model` whose first
 * family is such a face. Tests whose expectations were taken with a real face
 * present supply its measured line here; layout holds no table of named
 * faces. The fixture proves the face draws every cluster (no coverage probe
 * runs outside a browser).
 */
export function presentNativeRoutes(
  model: DocxDocumentModel,
  faces: Readonly<Record<string, FixtureFaceLine>>,
): Record<string, NativeRouteLineMetric> {
  const metrics: Record<string, NativeRouteLineMetric> = {};
  for (const request of nativeRouteLineRequests(model, model)) {
    const first = request.familyList.split(',')[0]!.trim().replace(/^"(.*)"$/, '$1');
    const face = Object.entries(faces).find(([family]) => family.toLowerCase() === first.toLowerCase());
    if (!face) continue;
    const [family, line] = face;
    const ascent = (line.ascent + line.lineGap) / line.unitsPerEm;
    const descent = line.descent / line.unitsPerEm;
    metrics[nativeRouteMetricKey(request.familyList, request.weight, request.style)] = Object.freeze({
      family, requestedFamily: family, weight: request.weight, style: request.style,
      nativeRoutePrimaryFamily: JSON.stringify(family),
      lineHeightRatio: ascent + descent,
      designAscentRatio: ascent,
      designDescentRatio: descent,
      lineGapRatio: line.lineGap / line.unitsPerEm,
      normalAscentRatio: line.ascent / line.unitsPerEm,
      normalDescentRatio: descent,
      normalLineGapRatio: line.lineGap / line.unitsPerEm,
    });
  }
  return metrics;
}

/** Font tables of a fixture face (design units). */
export interface FixtureFaceTables {
  readonly unitsPerEm: number;
  /** hhea ascender, descender (negative), lineGap. */
  readonly hhea: readonly [number, number, number];
  /** OS/2 usWinAscent, usWinDescent. */
  readonly win?: readonly [number, number];
  /** OS/2 code pages in a Far East class (ulCodePageRange1 bits 17-20). */
  readonly farEast: boolean;
}

/** A registered face resource whose tables were parsed, under Word's
 * projection (as an embedded or served face with readable tables). */
export function tableFaceMetric(
  family: string,
  tables: FixtureFaceTables,
  sourceIdentity: string,
): ResolvedFontMetric {
  const ratios = wordOpenTypeAutoLineRatios({
    unitsPerEm: tables.unitsPerEm,
    hheaAscent: tables.hhea[0],
    hheaDescent: tables.hhea[1],
    hheaLineGap: tables.hhea[2],
    winAscent: tables.win?.[0],
    winDescent: tables.win?.[1],
    farEastCodePage: tables.farEast,
  });
  if (!ratios) throw new Error(`Fixture tables of ${family} have no line box`);
  return {
    family, requestedFamily: family, weight: 400, style: 'normal', sourceIdentity,
    farEastCodePage: tables.farEast,
    lineHeightRatio: ratios.lineHeightRatio,
    designAscentRatio: ratios.designAscentRatio,
    designDescentRatio: ratios.designDescentRatio,
  };
}
