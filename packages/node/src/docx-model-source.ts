import {
  acquireDocxNodeDocument,
  createLayoutServices,
  discardDocumentPullSession,
  errorPageLayoutReady,
  materializeDocumentPullLayoutSession,
  materializeDocumentPullSession,
  normalizeDocxDocumentModel,
  normalizeDocxParserError,
  normalizeLayoutOptions,
  retainRenderWorkerDocumentLayout,
  type AcquiredDocxNodeDocument,
  type DocxNodeAcquisitionOptions,
  type DocxNodePullIdentity,
  type DocxNodePullOptions,
  type DocxNodePullTransport,
  type DocxNodeArchive,
} from '@silurus/ooxml-docx/internal/session';
import { resolveCjkFallback } from '@silurus/ooxml-core';
import { parseResourceLimitError, parseTypedParserError } from '@silurus/ooxml-core/worker';
import { throwIfAborted } from '@silurus/ooxml-core/internal/abort';
import { usingOwnedSession } from '@silurus/ooxml-core/internal/owned-session';
import type { DocxDocumentModel } from '@silurus/ooxml-docx';
import type { OoxmlNodeSessionOptions } from './session-options.ts';
import { normalizeCurrentDate } from './input-normalization.ts';
import { resolveNodeSessionInput } from './model-source.ts';
import type { NodeCanvasLike } from './render.ts';
import {
  admitDocxPictureSession,
  DocxDocumentSessionImpl,
  prepareNodeMath,
  type DocxDocumentSession,
  type DocxPageRenderOptions,
  type DocxPictureSession,
  type OpenDocxDocumentOptions,
} from './docx.ts';

class SourceDocxDocumentSession extends DocxDocumentSessionImpl {
  protected override readonly showsTrackedChanges = true;

  constructor(
    ...args: ConstructorParameters<typeof DocxDocumentSessionImpl>
  ) {
    super(...args);
  }

  protected override paintPage(target: () => NodeCanvasLike, pageIndex: number, options: DocxPageRenderOptions) {
    return super.paintPage(target, pageIndex, { ...options, showTrackedChanges: true } as DocxPageRenderOptions);
  }
}

export async function openDocxSource(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenDocxDocumentOptions,
  wasmModule: () => WebAssembly.Module,
  regionalFormat: string,
): Promise<DocxDocumentSession> {
  const cjkFallback = resolveCjkFallback(options.cjkFallback);
  const { acquired, viewDefaults } = await acquireDocxInput(
    buffer, options, wasmModule, materializeDocumentPullLayoutSession,
  );
  try {
    throwIfAborted(options.signal, 'DOCX document session was aborted');
    const equations = options.math
      && await prepareNodeMath(acquired.result.mathOccurrences, options.math, options.factory, options.signal);
    const measurementCanvas = options.factory.createCanvas(1, 1);
    const services = createLayoutServices(acquired.result, {
      ...equations,
      internalLimitScale: acquired.internalLimitScale,
      cjkFallback,
      measureContext: measurementCanvas.getContext('2d') as CanvasRenderingContext2D,
      // Symbol colour probes draw on this session's own canvas backend.
      createCanvas: (width: number, height: number) => options.factory.createCanvas(width, height) as never,
      // Same library default as openDocxDocument's OOXML branch.
      allowFootnoteContinuation: options.allowFootnoteContinuation !== false,
    });
    const defaultCurrentDateMs = normalizeCurrentDate(options.currentDate);
    // A fatally unparseable document loads its error page here (#2248).
    const errorPage = errorPageLayoutReady(acquired.result, options.signal);
    if (errorPage) await errorPage;
    const retained = retainRenderWorkerDocumentLayout(acquired.result, services, defaultCurrentDateMs);
    const showTrackedChanges = viewDefaults.showTrackedChanges === true;
    const layout = showTrackedChanges
      ? retained.layoutVariants.layoutFor(
        normalizeLayoutOptions(defaultCurrentDateMs, defaultCurrentDateMs, true),
      )
      : retained.layoutVariants.defaultLayout;
    const Session = showTrackedChanges ? SourceDocxDocumentSession : DocxDocumentSessionImpl;
    const session = new Session(
      acquired.closeArchive, acquired.archive as unknown as DocxNodeArchive, acquired.result, services,
      layout, options.factory, defaultCurrentDateMs, acquired.usage,
      acquired.metrics, options.signal, regionalFormat, acquired.internalLimitScale,
    );
    acquired.metrics.observeUsage(session.resourceUsage);
    acquired.metrics.checkpoint('pagination ready');
    return session;
  } catch (error) {
    try { acquired.closeArchive(); } catch {}
    const normalized = parseResourceLimitError(error) ?? error;
    acquired.metrics.fail(normalized);
    throw normalized;
  }
}

export async function materializeDocxSource(
  buffer: ArrayBuffer | Uint8Array,
  options: OoxmlNodeSessionOptions & Pick<OpenDocxDocumentOptions, 'legacyDoc' | 'odt'>,
  wasmModule: () => WebAssembly.Module,
): Promise<DocxDocumentModel> {
  return usingOwnedSession(
    async () => {
      const { acquired } = await acquireDocxInput(
        buffer, options, wasmModule, materializeDocumentPullSession,
      );
      let succeeded = false;
      return {
        acquired,
        markSucceeded: () => { succeeded = true; },
        close: async () => {
          try {
            acquired.closeArchive();
            if (succeeded) acquired.metrics.succeed({ documents: 1 });
          } catch (error) {
            acquired.metrics.fail(error);
            throw error;
          }
        },
      };
    },
    async ({ acquired, markSucceeded }) => {
      try {
        const document = normalizeDocxDocumentModel(acquired.result);
        acquired.metrics.checkpoint('document materialized', acquired.usage);
        markSucceeded();
        return document;
      } catch (error) {
        acquired.metrics.fail(error);
        throw error;
      }
    },
  );
}

/** Factory-less picture session over a selected source: the body is parsed
 * (a model source builds its picture store while parsing), no layout runs. */
export async function openDocxPicturesSource(
  buffer: ArrayBuffer | Uint8Array,
  options: Omit<OpenDocxDocumentOptions, 'factory'>,
  wasmModule: () => WebAssembly.Module,
): Promise<DocxPictureSession> {
  const { acquired } = await acquireDocxInput(
    buffer, options, wasmModule, discardDocumentPullSession,
  );
  return admitDocxPictureSession(acquired, options.signal);
}

/** Selected-source DOCX acquisition, loaded only after source-option dispatch. */
export async function acquireDocxInput<TResult>(
  buffer: ArrayBuffer | Uint8Array,
  options: OoxmlNodeSessionOptions & DocxNodeAcquisitionOptions & Pick<OpenDocxDocumentOptions, 'legacyDoc' | 'odt'>,
  wasmModule: () => WebAssembly.Module,
  consume: (
    transport: DocxNodePullTransport,
    identity: DocxNodePullIdentity,
    options: DocxNodePullOptions,
  ) => Promise<TResult>,
): Promise<Readonly<{
  acquired: AcquiredDocxNodeDocument<TResult>;
  viewDefaults: Readonly<{ showTrackedChanges?: boolean }>;
}>> {
  const {
    acquireDocxSessionFromArchive,
    validateDocxModelSourceArchive,
    validateDocxModelSourceViewDefaults,
  } = await import('@silurus/ooxml-docx/internal/model-source-session');
  const input = await resolveNodeSessionInput(
    buffer, 'docx', { ...options, sources: [options.legacyDoc, options.odt] }, validateDocxModelSourceArchive,
    error => parseTypedParserError(error) ?? normalizeDocxParserError(error),
  );
  if (input.kind === 'ooxml') {
    return {
      acquired: await acquireDocxNodeDocument(input.bytes, wasmModule(), options, consume),
      viewDefaults: {},
    };
  }
  let viewDefaults: Readonly<{ showTrackedChanges?: boolean }>;
  try {
    viewDefaults = validateDocxModelSourceViewDefaults(input.opened.viewDefaults);
  } catch (error) {
    try { input.opened.close(); } catch {}
    throw error;
  }
  const acquired = await acquireDocxSessionFromArchive({
    archive: input.opened.archive,
    sourceByteLength: input.sourceByteLength,
    closeArchive: input.opened.close,
  }, options, consume);
  return { acquired, viewDefaults };
}
