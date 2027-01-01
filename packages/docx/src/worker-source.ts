import { normalizeDocxParserError } from './internal/parser-errors.js';
import init, { DocxArchive, reinit } from './wasm/docx_parser.js';
import {
  decodeDataUrl,
  WasmParserHost,
} from '@silurus/ooxml-core';
import { createAbortError } from '@silurus/ooxml-core/internal/abort';
import {
  archiveUnavailableError,
  decodeOoxmlResourceUsage,
  PULL_SESSION_PROTOCOL,
  resourcePolicyForWasm,
  serializeWorkerError,
  type PullSessionCommand,
  type PullSessionResponse,
} from '@silurus/ooxml-core/worker';
import type { WorkerRequest, WorkerResponse } from './types';
import { DocumentPullWorker, isDocumentPullCommand } from './document-pull-worker.js';
import type { WorkerDocumentSourceOwner } from './internal/worker-document-source.js';

// RB6: a `panic = "abort"` build traps (not unwinds) on a Rust panic / OOM /
// stack overflow, poisoning this worker's single WASM instance so every LATER
// file would crash on the corrupted memory too. `WasmParserHost` draws the line
// between a graceful `Result::Err` (instance stays healthy) and a trap (instance
// recycled): `host.run(...)` catches a trap, frees the archive, marks the
// instance poisoned, and `host.ensureReady()` respawns a fresh module before the
// next request — so one bad file fails alone and the next parses on clean memory.
//
// The host also OWNS the archive handle (`host.archive`): a
// `DocxArchive(bytes, max)` copies the file into WASM ONCE and scans the central
// directory ONCE, then a later `extractImage` reads media by zip path straight
// from the retained archive. Freed + replaced on a re-parse, and freed + nulled
// by the host itself on a trap so a later parse never double-frees a handle from
// a discarded instance.
const host = new WasmParserHost<DocxArchive>(init, {
  freeArchive: (a) => a.free(),
  // RB6 recovery must re-instantiate, not re-`init` (a no-op against the
  // wasm-bindgen singleton). `reinit` forces fresh linear memory after a trap.
  reinit,
});
let source: WorkerDocumentSourceOwner<DocxArchive> | undefined;
const documentPull = new DocumentPullWorker(
  () => source?.cursor() ?? host.archive,
  (operation) => source
    ? source.execute(operation)
    : host.run(() => {
      const archive = host.archive;
      if (!archive) throw new Error('No docx loaded');
      return operation(archive);
    }),
);
let documentGeneration = 0;
let parseGeneration = 0;

const post = (
  message: WorkerResponse | PullSessionResponse<ArrayBuffer, number>,
  transfer?: Transferable[],
) => (self.postMessage as (message: unknown, transfer?: Transferable[]) => void)(message, transfer);

self.onmessage = async (e: MessageEvent<WorkerRequest | PullSessionCommand<number>>) => {
  const req = e.data;

  if (isDocumentPullCommand(req)) {
    try {
      await documentPull.dispatch(req, post);
    } catch (error) {
      post({
        protocol: PULL_SESSION_PROTOCOL,
        kind: 'error',
        sessionId: req.sessionId,
        operationId: req.operationId,
        generation: req.generation,
        requestId: req.requestId,
        error: serializeWorkerError(normalizeDocxParserError(error)),
      });
    }
    return;
  }

  if (req.type === 'init') {
    host.setWasmInput(decodeDataUrl(req.wasmUrl) ?? req.wasmUrl);
    return;
  }

  // Echo the correlation id so the client routes the response to the right
  // pending promise (id correlation, not response-type matching).
  const id = req.id;
  let requestedParseGeneration: number | undefined;
  try {
    if (req.type === 'parse' ? !req.source : !source) await host.ensureReady();
    if (req.type !== 'parse' && (source?.cursor() ?? host.archive)) {
      if (source) source.execute((archive) => archive.assert_healthy());
      else host.run(() => host.archive?.assert_healthy());
    }
    if (req.type === 'parse') {
      const requestedGeneration = ++parseGeneration;
      requestedParseGeneration = requestedGeneration;
      await documentPull.reset();
      if (requestedGeneration !== parseGeneration) throw supersededParseError();
      source?.closeModelSource();
      source = undefined;
      host.run(() => host.disposeArchive());
      const bytes = new Uint8Array(req.data);
      // OOXML construction/cursor calls run under `host.run`; a model source
      // applies its own trap boundary. The parse response opens a correlated
      // pull session; complete body units, never a monolithic model JSON
      // value, cross to Window and require consumer ACK.
      let viewDefaults: { showTrackedChanges?: boolean } | undefined;
      if (req.source) {
        if (!req.sourceOwnerUrl) throw new TypeError('DOCX source owner URL is missing');
        const { WorkerDocumentSourceOwner } = await import(/* @vite-ignore */ req.sourceOwnerUrl) as typeof import('./internal/worker-document-source.js');
        source ??= new WorkerDocumentSourceOwner(host);
        viewDefaults = await source.openModelSource(bytes, req.source, req.sourceTransfer, { resourcePolicy: req.resourcePolicy });
        if (requestedGeneration !== parseGeneration) {
          throw supersededParseError();
        }
      } else {
        if (requestedGeneration !== parseGeneration) throw supersededParseError();
        const [maxEntry, maxTotal, maxEntries, internalLimitScale] = resourcePolicyForWasm(req.resourcePolicy);
        host.run(() => {
          const archive = new DocxArchive(bytes, maxEntry, maxTotal, maxEntries, internalLimitScale);
          host.setArchive(archive);
        });
      }
      documentGeneration += 1;
      const identity = {
        sessionId: documentGeneration,
        operationId: documentGeneration,
        generation: documentGeneration,
      };
      documentPull.open(identity, req.resourcePolicy.internalLimitScale);
      post({
        type: 'documentSessionOpened',
        id,
        ...identity,
        ...(viewDefaults ? { viewDefaults } : {}),
      });
      return;
    }

    if (req.type === 'extractImage') {
      // wasm-bindgen already hands back a fresh, standalone Uint8Array here (its
      // glue does `getArrayU8FromWasm0(ptr,len).slice()` then frees the Rust Vec),
      // so `.buffer` is a full-span, non-WASM-backed ArrayBuffer we own outright —
      // transfer it directly. A second `new Uint8Array(bytes).slice()` would just
      // re-copy the whole entry for nothing.
      const out = source
        ? source.extractImage(req.path)
        : host.run(() => {
          const archive = host.archive;
          if (!archive) throw archiveUnavailableError('No docx loaded');
          return archive.extract_image(req.path).buffer as ArrayBuffer;
        });
      const res: WorkerResponse = { type: 'imageExtracted', id, bytes: out };
      (self.postMessage as (message: unknown, transfer: Transferable[]) => void)(res, [out]);
      return;
    }
    if (req.type === 'resourceUsage') {
      const bytes = source?.resourceUsage() ?? (host.archive
        ? host.run(() => host.archive?.resource_usage())
        : undefined);
      post({ type: 'resourceUsage', id, usage: bytes ? decodeOoxmlResourceUsage(bytes) : undefined });
      return;
    }
    if (req.type === 'toMarkdown') {
      // Project the already-opened handle to markdown (no re-copy of the file,
      // no re-scan of the central directory). A plain string has no transferable
      // backing, so it is posted by structured clone like any other value.
      const markdown = source
        ? source.toMarkdown()
        : host.run(() => {
          const archive = host.archive;
          if (!archive) throw new Error('No docx loaded');
          return archive.to_markdown();
        });
      const res: WorkerResponse = { type: 'markdownRendered', id, markdown };
      post(res);
      return;
    }
  } catch (err) {
    if (requestedParseGeneration !== undefined && requestedParseGeneration === parseGeneration) {
      await documentPull.reset().catch(() => undefined);
      if (requestedParseGeneration === parseGeneration) {
        try { source?.closeModelSource(); } catch {}
      }
    }
    const res: WorkerResponse = { type: 'error', id, ...serializeWorkerError(normalizeDocxParserError(err)) };
    post(res);
  }
};

function supersededParseError(): Error {
  return createAbortError('DOCX parse was superseded');
}
