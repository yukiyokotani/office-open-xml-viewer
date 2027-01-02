import type { LocatedPlace, MarkViewer } from '@silurus/ooxml-core/internal/find-controller';
import { sliceHorizontalExtent, type MarkStatus, type MatchRunSlice } from '@silurus/ooxml-core';
import type { PptxFindController, PptxMatchLocation } from './find';
import type { PptxMarkHost } from './mark-viewer';
import { findPptxPlacedElements, resolvePptxPlace } from './place-lookup.js';
import { findPlacedElements, slidesOf, type PptxPresentation } from './presentation';
import { subscribePptxLayout } from './presentation-layout-events.js';
import type { PptxTextRunInfo } from './renderer';
import type { PptxPlace } from './types';

/** What a place names in certain runs of its slide. */
interface Resolved {
  readonly runs: readonly PptxTextRunInfo[];
  readonly status: MarkStatus;
  readonly slices: MatchRunSlice[];
}

export type PptxMarkLocator = Pick<MarkViewer<PptxPlace, PptxMatchLocation>, 'locate' | 'layout'>;

/** Finds the places of one mark session. This module is loaded with the first
 *  marks. */
export function createPptxMarkLocator(find: PptxFindController, host: PptxMarkHost): PptxMarkLocator {
  let resolved = new WeakMap<PptxPlace, Resolved>();
  let of: PptxPresentation | null = null;
  /** Whether slides are left that can be looked at now. */
  let more = false;
  let available = 0;

  /** Look at one more slide at a time: its text comes from a render. */
  const locate = async (places: readonly PptxPlace[], first?: number): Promise<LocatedPlace[]> => {
    const presentation = host.presentation()!;
    if (of !== presentation) {
      of = presentation;
      resolved = new WeakMap();
    }
    const ids = slidesOf(presentation).map(({ slideId }) => slideId);
    available = presentation.availableSlideCount;
    const slides = places.map(({ slideId, slideIndex }) => {
      if (slideId != null) return ids.indexOf(slideId);
      return Number.isInteger(slideIndex) && slideIndex! < presentation.slideCount ? slideIndex! : -1;
    });
    const known = (index: number): Resolved | undefined => {
      const at = resolved.get(places[index]);
      return at && at.runs === find.slideRuns(slides[index]) ? at : undefined;
    };
    const open = () => slides.flatMap((slide, index) =>
      slide >= 0 && slide < available && !known(index) ? [slide] : []);
    const waiting = open();
    if (waiting.length > 0) {
      const slide = first !== undefined && waiting.includes(slides[first]) ? slides[first]
        : host.mounted().find((mounted) => waiting.includes(mounted)) ?? Math.min(...waiting);
      const indices = [...slides.keys()].filter((index) => slides[index] === slide && !known(index));
      const elements = await findPlacedElements(
        presentation, slide, [...new Set(indices.map((index) => places[index].shapeId))], findPptxPlacedElements);
      await find.ensureRuns([slide]);
      const runs = find.slideRuns(slide);
      if (runs) for (const index of indices) {
        resolved.set(places[index], { runs, ...resolvePptxPlace(places[index], elements, runs) });
      }
    }
    more = open().length > 0;
    return places.map(({ slideId }, index): LocatedPlace => {
      const slide = slides[index];
      if (slide < 0) return { status: 'not-found', settled: true, units: [] };
      // The id of a slide is unique (ECMA-376 Part 1 §19.2.1.33).
      if (slideId != null && ids.lastIndexOf(slideId) !== slide) return { status: 'ambiguous', settled: true, units: [] };
      const at = known(index);
      if (!at) return { status: 'not-drawn', settled: false, units: [] };
      if (at.status !== 'shown') return { status: at.status, settled: true, units: [] };
      // Hidden slides are shown when there is no other one.
      if (host.hidden(slide)) return { status: 'not-drawn', settled: presentation.layoutComplete, units: [] };
      return { status: 'shown', settled: true, units: [{ unit: slide, slices: at.slices }] };
    });
  };

  /** The next slides that are ready, or a failure of the rest. */
  const layout = async (change: Promise<void>): Promise<void> => {
    const presentation = host.presentation();
    if (!presentation) return change;
    if (more || presentation.availableSlideCount !== available) return;
    let stop: (() => void) | undefined;
    const published = new Promise<void>((resolve) => {
      let initial = true;
      stop = subscribePptxLayout(presentation, () => ({
        availableSlides: presentation.availableSlideCount, slideCount: presentation.slideCount,
        exact: presentation.layoutComplete, complete: presentation.layoutComplete,
      }), () => {
        if (!initial) resolve();
        initial = false;
      }, () => {});
    });
    try {
      await Promise.race([change, published, presentation.waitUntilLayoutComplete()]);
    } finally {
      stop?.();
    }
  };

  return { locate, layout };
}

/** The middle of the start of the marked text, in the coordinates of `runs`. */
export function markStart(
  runs: readonly PptxTextRunInfo[], slices: readonly MatchRunSlice[],
  measure: (font: string) => (text: string) => number,
): { x: number; y: number } | undefined {
  const [slice] = slices;
  const run = slice && runs[slice.runIndex];
  if (!run) return undefined;
  const extent = sliceHorizontalExtent(run.text, slice.start, slice.end, measure(run.font));
  // As pptxRunFrameTransform turns the frame about its centre.
  const turn = (x: number, y: number, degrees: number) => {
    const angle = degrees * Math.PI / 180;
    return [x * Math.cos(angle) - y * Math.sin(angle), x * Math.sin(angle) + y * Math.cos(angle)] as const;
  };
  const [x, y] = turn(
    run.inShapeX + extent.x - run.shapeW / 2, run.inShapeY + run.h / 2 - run.shapeH / 2, run.textBodyRotation ?? 0);
  const [dx, dy] = turn(run.shapeFlipH ? -x : x, run.shapeFlipV ? -y : y, run.rotation);
  return { x: run.shapeX + run.shapeW / 2 + dx, y: run.shapeY + run.shapeH / 2 + dy };
}
