import { normalizeLocalFontMetricFamily } from '@silurus/ooxml-core';
import { renderTextBody as renderTextBodyRaw } from '../renderer.js';
import type { TextBody } from '../types.js';

type RenderTextBodyArgs = Parameters<typeof renderTextBodyRaw>;

/**
 * Line metrics are measured only for a face that paints (a deck-embedded face
 * or an installed authored family). These controls model PowerPoint with its
 * authored faces installed, so declare every family the body names installed.
 */
export function presentFacesContext(body: TextBody): NonNullable<RenderTextBodyArgs[13]> {
  const families = new Set<string>();
  for (const paragraph of body.paragraphs ?? []) {
    if (paragraph.defFontFamily) families.add(paragraph.defFontFamily);
    for (const run of paragraph.runs ?? []) {
      if (run.type !== 'text') continue;
      for (const family of [run.fontFamily, run.fontFamilyEa, run.fontFamilyCs]) {
        if (family) families.add(family);
      }
    }
  }
  const officeInstalledFamilies = [...new Set([...families].map(normalizeLocalFontMetricFamily))].sort();
  return { themeMajorFont: null, themeMinorFont: null, dpr: 1, officeInstalledFamilies };
}

/** renderTextBody with the body's faces declared present unless a context is given. */
export function renderTextBodyWithPresentFaces(...args: RenderTextBodyArgs): ReturnType<typeof renderTextBodyRaw> {
  const next = [...args] as RenderTextBodyArgs;
  for (let index = next.length; index < 13; index++) (next as unknown[])[index] = undefined;
  if (next[13] === undefined) next[13] = presentFacesContext(next[1]);
  return renderTextBodyRaw(...next);
}
