import type { LocatedPlace, MarkViewer } from '@silurus/ooxml-core/internal/mark-control';
import type { MarkBox, MarkStatus, MatchRunSlice } from '@silurus/ooxml-core';
import type { PptxFindController, PptxMatchLocation } from './find';
import type { sliceRects } from './find-highlight-layer';
import type { PptxMarkAccess, PptxMarkHost } from './mark-session';
import { findPptxPlacedElements, resolvePptxPlace } from './place-lookup.js';
import type { PptxPresentation } from './presentation';
import type { PptxTextRunInfo } from './renderer';
import type { PptxPlace } from './types';

/** What a place names in certain runs of its slide. */
interface Resolved {
  readonly runs: readonly PptxTextRunInfo[];
  readonly status: MarkStatus;
  readonly slices: MatchRunSlice[];
  readonly boxes?: readonly MarkBox[];
}

export type PptxMarkLocator = Pick<MarkViewer<PptxPlace, PptxMatchLocation>, 'locate' | 'layout' | 'more'>;

/** Finds the places of one mark session. */
export function createPptxMarkLocator(
  find: PptxFindController, host: PptxMarkHost,
  { findPlacedElements, sliceRects: rectsOf, slidesOf, subscribePptxLayout, textContainersOf }: PptxMarkAccess,
): PptxMarkLocator {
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
    // An entry that an application stored can be anything; null names no slide.
    const slides = places.map((place) => {
      const { slideId, slideIndex } = place ?? {};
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
        const found = resolvePptxPlace(places[index], elements, textContainersOf(runs));
        const width = find.runsWidth(runs);
        resolved.set(places[index], {
          runs, ...found,
          ...(found.status === 'shown' && width ? { boxes: markBoxes(slide, runs, found.slices,
            (font) => host.measure(font), rectsOf, width, width * presentation.slideHeight / presentation.slideWidth) } : {}),
        });
      }
    }
    // Without runs the lookup was replaced meanwhile.
    more = open().length > 0 && open().length < waiting.length;
    return places.map((place, index): LocatedPlace => {
      const slide = slides[index];
      if (slide < 0) return { status: 'not-found', settled: true, units: [] };
      const { slideId } = place;
      // The id of a slide is unique (ECMA-376 Part 1 §19.2.1.33).
      if (slideId != null && ids.lastIndexOf(slideId) !== slide) return { status: 'ambiguous', settled: true, units: [] };
      const at = known(index);
      if (!at) return { status: 'not-drawn', settled: false, units: [] };
      if (at.status !== 'shown') return { status: at.status, settled: true, units: [] };
      // Hidden slides are shown when there is no other one.
      if (host.hidden(slide)) return { status: 'not-drawn', settled: presentation.layoutComplete, units: [] };
      return { status: 'shown', settled: true, units: [{ unit: slide, slices: at.slices }], ...(at.boxes ? { boxes: at.boxes } : {}) };
    });
  };

  /** The next slides that are ready, or a failure of the rest. */
  const layout = async (change: Promise<void>): Promise<void> => {
    const presentation = host.presentation();
    if (!presentation) return change;
    if (more) return change;
    if (presentation.availableSlideCount !== available) return;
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

  return { locate, layout, more: () => more };
}

/** The point of the slide at `x`, `y` of the run's shape, as
 * pptxRunFrameTransform turns the shape's frame about its centre. */
function slidePoint(run: PptxTextRunInfo, x: number, y: number): { x: number; y: number } {
  const turn = (dx: number, dy: number, degrees: number) => {
    const angle = degrees * Math.PI / 180;
    return [dx * Math.cos(angle) - dy * Math.sin(angle), dx * Math.sin(angle) + dy * Math.cos(angle)] as const;
  };
  const [along, across] = turn(x - run.shapeW / 2, y - run.shapeH / 2, run.textBodyRotation ?? 0);
  const [dx, dy] = turn(run.shapeFlipH ? -along : along, run.shapeFlipV ? -across : across, run.rotation);
  return { x: run.shapeX + run.shapeW / 2 + dx, y: run.shapeY + run.shapeH / 2 + dy };
}

type SliceRects = typeof sliceRects;

/** Where the marked text starts, in the coordinates of `runs`. */
export type MarkStart = (
  runs: readonly PptxTextRunInfo[], slices: readonly MatchRunSlice[],
) => { x: number; y: number } | undefined;

/** The middle of the start of the marked text, in the coordinates of `runs`. */
export function markStart(
  runs: readonly PptxTextRunInfo[], slices: readonly MatchRunSlice[],
  measure: (font: string) => (text: string) => number, rectsOf: SliceRects,
): { x: number; y: number } | undefined {
  const run = runs[slices[0]?.runIndex];
  const rect = run && rectsOf(run, slices[0], measure)[0];
  return rect && slidePoint(run, run.inShapeX + rect.x, run.inShapeY + rect.y + rect.h / 2);
}

/** What find paints for the slices, as boxes in shares of the slide. */
function markBoxes(
  index: number, runs: readonly PptxTextRunInfo[], slices: readonly MatchRunSlice[],
  measure: (font: string) => (text: string) => number, rectsOf: SliceRects, width: number, height: number,
): MarkBox[] {
  return slices.flatMap((slice) => {
    const run = runs[slice.runIndex];
    return rectsOf(run, slice, measure).flatMap((rect) => {
      const left = run.inShapeX + rect.x;
      const top = run.inShapeY + rect.y;
      const points = [left, left + rect.w].flatMap((x) => [top, top + rect.h].map((y) => slidePoint(run, x, y)));
      const share = (values: number[], whole: number) => values.map((value) => Math.min(1, Math.max(0, value / whole)));
      const xs = share(points.map(({ x }) => x), width);
      const ys = share(points.map(({ y }) => y), height);
      const [x, y] = [Math.min(...xs), Math.min(...ys)];
      const box = { index, x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y };
      return box.width > 0 && box.height > 0 ? [box] : [];
    });
  });
}
