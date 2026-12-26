/**
 * Owning-realm runtime for model sources backed by a wasm-bindgen reader:
 * pins one realm-global glue generation to one WASM URL, wraps every native
 * archive in a guarded proxy, and poisons the whole trap domain after a WASM
 * trap so no later call re-enters a broken instance. Companion source modules
 * bundle it; nothing in the ordinary OOXML entries imports it.
 */
import { createAbortError, throwIfAborted } from '../internal/abort.js';
import { detachWasmBindgenResource, isWasmTrap, WasmTrapError } from '../worker/wasm-guard.js';

interface RuntimeHandle { invalidate(): void }
/** `failure`: the trap, or the browser's own error for a failed start. */
interface TrapDomain { failure?: Error; live: Set<RuntimeHandle> }
const trapDomains = new WeakMap<object, TrapDomain>();

const SUPPORTED_WASM_PROTOCOLS = new Set(['http:', 'https:', 'file:', 'blob:', 'data:']);

/** Admit only an absolute WASM URL; the module never resolves one itself. */
export function validateDirectWasmUrl(value: unknown, label: string): string {
  if (typeof value !== 'string' || value.length === 0 || value.trim() !== value) {
    throw new TypeError(`${label} wasmUrl must be a nonempty absolute URL`);
  }
  let url: URL;
  try {
    url = new URL(value);
  } catch {
    throw new TypeError(`${label} wasmUrl must be a nonempty absolute URL`);
  }
  if (!SUPPORTED_WASM_PROTOCOLS.has(url.protocol)) {
    throw new TypeError(`${label} wasmUrl protocol is unsupported`);
  }
  return value;
}

export interface DirectSourceArchive {
  free(): void;
}

export interface OwnedDirectSource<A> {
  readonly archive: A;
  readonly sourceByteLength: number;
  closeArchive(): void;
}

export interface DirectSourceGlue {
  default(input: { module_or_path: unknown }): Promise<unknown>;
}

export function createDirectSourceRuntime<
  G extends DirectSourceGlue,
  A extends DirectSourceArchive,
  O = undefined,
>(
  config: Readonly<{
    label: string;
    /**
     * Decode a native (Rust `Result`) failure into the model-source error
     * vocabulary, for example the v2 `MODEL_SOURCE_UNSUPPORTED` signal. Only
     * native construction and archive-method failures pass through it, never
     * initialization or network errors. Omitted: failures pass unchanged.
     */
    mapNativeError?(error: unknown): unknown;
    loadGlue(): Promise<G>;
    resolveWasm(wasmUrl: string): Promise<unknown>;
    /** `options` is the per-load value passed to `open()` (for example the
     *  caller's resource policy); it never outlives the construction call. */
    construct(glue: G, bytes: Uint8Array, options: O | undefined): A;
    closeNative(archive: A): void;
  }>,
): Readonly<{
  open(bytes: Uint8Array, wasmUrl: string, signal?: AbortSignal, options?: O): Promise<OwnedDirectSource<A>>;
}> {
  const abortMessage = `${config.label} direct source was aborted`;
  let initialized: Promise<G> | undefined;
  let initializedUrl: string | undefined;
  let domain: TrapDomain | undefined;
  const failure = (): Error | undefined => domain?.failure;
  const failTrap = (error: unknown): never => {
    if (!isWasmTrap(error)) throw asError(error);
    const normalized = failure() ?? new WasmTrapError(`${config.label} WASM runtime trapped and is unavailable`);
    if (domain) {
      domain.failure ??= normalized;
      for (const handle of domain.live) handle.invalidate();
      domain.live.clear();
    }
    throw normalized;
  };
  const runNative = <T>(operation: () => T): T => {
    const poisoned = failure();
    if (poisoned) throw poisoned;
    try { return operation(); } catch (error) { return failTrap(config.mapNativeError ? config.mapNativeError(error) : error); }
  };
  const initialize = (wasmUrl: string): Promise<G> => {
    if (initialized) {
      if (wasmUrl !== initializedUrl) {
        return Promise.reject(new Error(`${config.label} source engine is pinned to another WASM URL`));
      }
      return initialized;
    }
    initializedUrl = wasmUrl;
    // Generated glue is realm-global. Initialization failure may leave a
    // partially installed instance, so never retry or replace its generation
    // while native sessions may still refer to it.
    initialized = config.loadGlue().then(async (glue) => {
      domain = trapDomains.get(glue as object);
      if (!domain) {
        domain = { live: new Set() };
        trapDomains.set(glue as object, domain);
      }
      if (domain.failure) throw domain.failure;
      try {
        const wasm = await config.resolveWasm(wasmUrl);
        await glue.default({ module_or_path: wasm });
      } catch (error) {
        // No parser code has run, so this is no trap: pass on the error of
        // the browser, for example its RangeError when it has no memory left
        // for another instance. An error of this class is kept for every
        // runtime of this glue, so that the glue is not started again.
        if (isWasmTrap(error)) domain.failure = error as Error;
        throw asError(error);
      }
      return glue;
    });
    return initialized;
  };

  return Object.freeze({
    async open(bytes, wasmUrl, signal, options) {
      const poisoned = failure();
      if (poisoned) throw poisoned;
      const validatedUrl = validateDirectWasmUrl(wasmUrl, config.label);
      throwIfAborted(signal, abortMessage);
      const glue = await waitForInitialization(initialize(validatedUrl), signal, abortMessage);
      domain = trapDomains.get(glue as object);
      if (!domain) throw new Error(`${config.label} source runtime identity is unavailable`);
      if (domain.failure) throw domain.failure;
      throwIfAborted(signal, abortMessage);
      let archive: A | undefined;
      try {
        archive = runNative(() => config.construct(glue, bytes, options));
        throwIfAborted(signal, abortMessage);
      } catch (error) {
        if (archive) {
          try { closeAndFree(archive, config.closeNative, runNative); } catch {}
        }
        throw error;
      }
      let closed = false;
      let raw: A | undefined = archive;
      const handle = {
        invalidate() {
          const current = raw;
          raw = undefined;
          detachWasmBindgenResource(current);
        },
      };
      domain.live.add(handle);
      const guarded = new Proxy(archive, {
        get(_target, property) {
          const current = raw;
          if (!current) throw failure() ?? new Error(`${config.label} source archive is closed`);
          const value = runNative(() => Reflect.get(current, property, current));
          if (typeof value !== 'function') return value;
          return (...args: unknown[]) => {
            const live = raw;
            if (!live) throw failure() ?? new Error(`${config.label} source archive is closed`);
            return runNative(() => {
              const method = Reflect.get(live, property, live) as (...values: unknown[]) => unknown;
              return Reflect.apply(method, live, args);
            });
          };
        },
      }) as A;
      return {
        archive: guarded,
        sourceByteLength: bytes.byteLength,
        closeArchive() {
          if (closed) return;
          closed = true;
          domain?.live.delete(handle);
          const current = raw;
          raw = undefined;
          if (current) closeAndFree(current, config.closeNative, runNative);
        },
      };
    },
  });
}

export async function resolveDirectWasmInput(wasmUrl: string): Promise<unknown> {
  // The runtime admits only absolute URLs (validateDirectWasmUrl). Avoid an
  // import.meta-relative fallback here: besides being unreachable through a
  // validated URL, it would make the emitted source module unsuitable for
  // consumers that copy it as an opaque file.
  const url = new URL(wasmUrl);
  const nodeProcess = (globalThis as { process?: { versions?: { node?: string } } }).process;
  if (url.protocol === 'file:' && nodeProcess?.versions?.node) {
    const nodeFsPromises: string = 'node:fs/promises';
    const { readFile } = await import(/* @vite-ignore */ nodeFsPromises);
    return readFile(url);
  }
  return url;
}

function closeAndFree<A extends DirectSourceArchive>(archive: A, closeNative: (archive: A) => void, run: <T>(operation: () => T) => T): void {
  let primary: unknown;
  let failed = false;
  try { run(() => closeNative(archive)); } catch (error) { failed = true; primary = error; }
  // A trap invalidates the instance; never re-enter it through a destructor.
  if (isWasmTrap(primary) || primary instanceof WasmTrapError) {
    detachWasmBindgenResource(archive);
  } else {
    try { run(() => archive.free()); } catch (error) {
      if (!failed) { failed = true; primary = error; }
      if (isWasmTrap(error) || error instanceof WasmTrapError) detachWasmBindgenResource(archive);
    }
  }
  if (failed) throw primary;
}

function waitForInitialization<T>(pending: Promise<T>, signal: AbortSignal | undefined, abortMessage: string): Promise<T> {
  if (!signal) return pending;
  throwIfAborted(signal, abortMessage);
  return new Promise<T>((resolve, reject) => {
    const abort = (): void => { cleanup(); reject(createAbortError(abortMessage)); };
    const cleanup = (): void => signal.removeEventListener('abort', abort);
    signal.addEventListener('abort', abort, { once: true });
    pending.then((value) => { cleanup(); resolve(value); }, (error: unknown) => { cleanup(); reject(error); });
  });
}

/**
 * wasm-bindgen surfaces a Rust `Err(JsValue::from_str(..))` as a thrown
 * string. Callers of every reader receive an Error with that message instead,
 * so a DOC, XLS or PPT failure has the same shape as any other load failure.
 */
function asError(error: unknown): unknown {
  return typeof error === 'string' ? new Error(error) : error;
}
