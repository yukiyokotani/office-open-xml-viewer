import type { DimOptions } from './types';
import type { PptxTextRunInfo } from './renderer';
import type { PresentationPreflight } from './presentation-preflight';
import type { PptxPartFailure } from './part-failures';
import type { WireErrorPlaceholder } from '@silurus/ooxml-core/internal/part-failures';
import type {
  NormalizedOoxmlResourcePolicy,
  PullSessionIdentity,
  WorkerErrorPayload,
  WorkerRendererDescriptors,
} from '@silurus/ooxml-core/worker';
import type { OoxmlResourceUsageSnapshot } from '@silurus/ooxml-core';
import type {
  PptxElementContextOptions,
  PptxElementContext,
  PptxElementBounds,
  PptxSlidePoint,
} from './element-selection';

/** Canonical compact payload emitted by Rust `presentation_bootstrap()`. */
export interface PresentationBootstrap {
  readonly slideCount: number;
  readonly slideWidth: number;
  readonly slideHeight: number;
  readonly defaultTextColor: string | null;
  readonly majorFont: string | null;
  readonly minorFont: string | null;
  readonly hlinkColor: string | null;
  readonly folHlinkColor: string | null;
  readonly embeddedFonts: readonly PptxEmbeddedFontRef[];
  readonly slides: readonly PresentationBootstrapSlide[];
}

export type PptxEmbeddedFontStyle = 'regular' | 'bold' | 'italic' | 'boldItalic';

/** Compact ECMA-376 Part 1 §19.2.1.9 embedded-font reference. */
export interface PptxEmbeddedFontRef {
  readonly fontName: string;
  readonly style: PptxEmbeddedFontStyle;
  readonly partPath: string;
  readonly contentType: 'application/x-font-ttf' | 'application/x-fontdata';
}

export interface PresentationBootstrapSlide {
  readonly index: number;
  readonly slideId?: number;
  readonly partName?: string;
}

export type PptxWorkerRequest =
  | { kind: 'init'; wasmUrl: string }
  | {
      kind: 'parse';
      id: number;
      buffer: ArrayBuffer;
      /** Application-selected model source (LoadOptions.legacyPpt or odp). */
      source?: import('@silurus/ooxml-core').ModelSourceModuleDescriptor;
      sourceTransfer?: readonly Transferable[];
      /** Row sizing for every table of the source's slides, from the option
       *  that claimed the input (RenderContext.tableRowHeightRule). */
      tableRowHeightRule?: import('./types').TableRowHeightRule;
      sourceOwnerUrl?: string;
      resourcePolicy: NormalizedOoxmlResourcePolicy;
      /** Resolved regional Han fallback. PPTX derives its font-preload set from
       *  the preflight built inside this worker, so the region Window resolved
       *  has to cross the protocol — docx/xlsx compute their main-mode preload
       *  names in Window from the returned model and carry no such field.
       *  Required rather than optional: `load()` always knows the concrete
       *  region, and dropping it silently preloads the `jp` default while the
       *  renderer paints the resolved one. */
      cjkFallback: import('@silurus/ooxml-core').CjkLang;
      /** Regional format snapshotted by the loader. */
      regionalFormat: string;
      /** Font sources are configured: the parse worker's preflight also
       * collects the font-source demand facts and scalars, with the
       * collector imported from this absolute sidecar URL (`''`: none
       * resolvable, every subset is demanded). Internal opt-in
       * only; omission preserves ordinary parse payloads. */
      collectFontDemand?: string;
      progressiveLayout?: boolean;
    }
  | ({
      kind: 'openSlideSession';
      id: number;
      slideIndex: number;
    } & PullSessionIdentity<number>)
  | { kind: 'finishPresentationPreflight'; id: number }
  | { kind: 'extractMedia'; id: number; path: string }
  | { kind: 'extractImage'; id: number; path: string }
  | { kind: 'extractFont'; id: number; path: string }
  | { kind: 'resourceUsage'; id: number }
  | { kind: 'toMarkdown'; id: number };

export type PptxWorkerResponse =
  | { kind: 'presentationOpened'; id: number; bootstrap: PresentationBootstrap }
  | ({ kind: 'slideSessionOpened'; id: number } & PullSessionIdentity<number>)
  | {
      kind: 'presentationPreflightReady';
      id: number;
      preflight: PresentationPreflight;
      /** #1974 — failed slides, clamped in the worker; outside the preflight. */
      partFailures?: readonly PptxPartFailure[];
    }
  | { kind: 'mediaExtracted'; id: number; bytes: ArrayBuffer }
  | { kind: 'imageExtracted'; id: number; bytes: ArrayBuffer }
  | { kind: 'fontExtracted'; id: number; bytes: ArrayBuffer }
  // `usage` is absent when the loaded model source has no ZIP accounting.
  | { kind: 'resourceUsage'; id: number; usage?: OoxmlResourceUsageSnapshot }
  | { kind: 'markdownRendered'; id: number; markdown: string }
  | ({ kind: 'error'; id: number } & WorkerErrorPayload);

// The render worker owns both the cursor and bounded slide repository. It
// returns the exact same compact preflight contract as the main-mode worker,
// while complete Slide models never cross into Window.
export type RenderWorkerRequest =
  | { kind: 'init'; wasmUrl: string }
  | { kind: 'continuePresentationPreflight'; forId: number; availableSlides: number }
  | {
      kind: 'parse';
      id: number;
      buffer: ArrayBuffer;
      /** Application-selected model source (LoadOptions.legacyPpt or odp). */
      source?: import('@silurus/ooxml-core').ModelSourceModuleDescriptor;
      sourceTransfer?: readonly Transferable[];
      /** Row sizing for every table of the source's slides, from the option
       *  that claimed the input (RenderContext.tableRowHeightRule). */
      tableRowHeightRule?: import('./types').TableRowHeightRule;
      sourceOwnerUrl?: string;
      resourcePolicy: NormalizedOoxmlResourcePolicy;
      /** Validated `LoadOptions.fonts` descriptors (plain, structured-clone
       * safe data; `fontFiles` bytes are copied, never transferred). The worker
       * re-validates them and runs the same font-source demand and session as
       * main mode against its own FontFaceSet. Never the deprecated
       * `useGoogleFonts`. */
      fonts?: readonly import('@silurus/ooxml-core/internal/font-sources').FontSourceDescriptor[];
      cjkFallback?: import('@silurus/ooxml-core').CjkLang;
      /** Regional format snapshotted by the loader. */
      regionalFormat: string;
      renderers?: WorkerRendererDescriptors;
      progressiveLayout?: boolean;
    }
  | { kind: 'extractMedia'; id: number; path: string }
  | { kind: 'extractImage'; id: number; path: string }
  | { kind: 'extractFont'; id: number; path: string }
  | { kind: 'resourceUsage'; id: number }
  | { kind: 'toMarkdown'; id: number }
  | {
      kind: 'renderSlide';
      id: number;
      slideIndex: number;
      width: number;
      dpr: number;
      imageResources?: import('@silurus/ooxml-core').ImageResourceOptions;
      skipMediaControls?: boolean;
      dim?: DimOptions;
      /** #1974 — placeholder text resolved on the main thread. */
      errorPlaceholderText?: WireErrorPlaceholder;
      /** Contextless caller-realm surface, transferred so worker text uses the
       *  caller's inherited canvas language. Absent: the worker creates one. */
      canvas?: OffscreenCanvas;
    }
  // Collection paints to observe runs, so it takes the same surface.
  | { kind: 'collectRuns'; id: number; slideIndex: number; width: number; canvas?: OffscreenCanvas }
  | {
      kind: 'hitTestElement';
      id: number;
      slideIndex: number;
      point: PptxSlidePoint;
      options: PptxElementContextOptions;
      /** Table extents of the render the caller shows (table-hit-extents.ts). */
      tableExtents?: [number, import('./renderer').TablePaintedExtent][];
    }
  | {
      kind: 'resolveElementBounds';
      id: number;
      slideIndex: number;
      elementIds: readonly string[];
    }
  | { kind: 'findPlaces'; id: number; slideIndex: number; shapeIds: readonly string[] }
  | {
      kind: 'collectElements';
      id: number;
      slideIndex: number;
      options: Pick<PptxElementContextOptions, 'maxTextCharacters'>;
    };

export type RenderWorkerResponse =
  | Exclude<
      PptxWorkerResponse,
      { kind: 'presentationOpened' | 'slideSessionOpened' | 'presentationPreflightReady' }
    >
  | {
      kind: 'presentationReady';
      id: number;
      preflight: PresentationPreflight;
      /** #1974 — the complete bounded failure list, for reconciliation. */
      partFailures?: readonly PptxPartFailure[];
      usage?: OoxmlResourceUsageSnapshot;
    }
  | {
      kind: 'presentationLayoutPartial';
      forId: number;
      bootstrap?: PresentationBootstrap;
      availableSlides: number;
      slide: PresentationPreflight['slides'][number];
      fontPreloadNames: PresentationPreflight['fontPreloadNames'];
      /** #1974 — this publication's slide failure only (a delta). */
      partFailure?: PptxPartFailure;
      usage?: OoxmlResourceUsageSnapshot;
    }
  | {
      kind: 'slideRendered'; id: number; bitmap: ImageBitmap; runs: PptxTextRunInfo[];
      /** Painted grids of the tables this completed paint drew taller than
       *  authored, by element index (table-hit-extents.ts). */
      tableExtents?: [number, import('./renderer').TablePaintedExtent][];
    }
  | { kind: 'runsCollected'; id: number; runs: PptxTextRunInfo[] }
  | { kind: 'elementHit'; id: number; context: PptxElementContext | null }
  | { kind: 'elementBoundsResolved'; id: number; bounds: readonly PptxElementBounds[] }
  | { kind: 'placesFound'; id: number; elements: import('./place-lookup').PptxPlacedElement[] }
  | { kind: 'elementsCollected'; id: number; contexts: PptxElementContext[] };
