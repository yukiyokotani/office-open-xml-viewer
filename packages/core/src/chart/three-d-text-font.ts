// Font families of 3-D chart text.
import type { ChartModel } from '../types/chart.js';
import { chartFallbackFontStack, chartFaceList, resolveThemeFontRef } from './shared/fonts.js';

// Library policy: when neither the element nor the theme supplies a face, the
// 3-D renderer draws with the chart fallback stack (shared/fonts.ts). ECMA-376
// defines no last-resort face; it is left to the consumer. An unresolved theme
// reference (`+mn-*` / `+mj-*` with no theme threaded into the chart) takes the
// same fallback, which a named face keeps after it.
const fontFamily = (face: string | null | undefined, chart?: ChartModel): string => {
  if (!face || face.startsWith('+')) return chartFallbackFontStack(chart);
  return `${chartFaceList(face.replace(/["\\]/g, ''), chart)}, ${chartFallbackFontStack(chart)}`;
};

/** Resolve an element face, including a DrawingML theme font reference
 *  (`+mj-*` / `+mn-*`, ECMA-376 §20.1.4.1.16 against the theme font scheme),
 *  before applying {@link fontFamily}. An absent face keeps the fallback. */
export const elementFontFamily = (chart: ChartModel, face: string | null | undefined): string =>
  fontFamily(resolveThemeFontRef(chart, face), chart);

export const chartFontFamily = (
  chart: ChartModel,
  face: string | null | undefined,
  role: 'major' | 'minor' = 'minor',
): string => {
  const reference = face?.startsWith('+mj-')
    ? chart.themeMajorFontLatin
    : face?.startsWith('+mn-') ? chart.themeMinorFontLatin : face;
  const resolved = reference ?? (role === 'major' ? chart.themeMajorFontLatin : chart.themeMinorFontLatin);
  return fontFamily(resolved, chart);
};
