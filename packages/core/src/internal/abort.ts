/**
 * Shared cancellation errors. Every session and pull path reports an aborted
 * operation as an `Error` named `AbortError` (the DOM `AbortSignal` convention)
 * whose message names the owning operation.
 */

/** An `AbortError` carrying the owning operation's message. */
export function createAbortError(message: string): Error {
  const error = new Error(message);
  error.name = 'AbortError';
  return error;
}

/** Throw {@link createAbortError} when `signal` is already aborted. */
export function throwIfAborted(signal: AbortSignal | undefined, message: string): void {
  if (!signal?.aborted) return;
  throw createAbortError(message);
}

/**
 * The one settle point of an engine `load()` that took the caller's
 * `LoadSignalOptions.signal`; the factory returns this promise itself. In
 * order: an already-aborted signal rejects; the abort listener is registered;
 * `acquire` starts (a synchronous throw is a rejection); the first of the
 * acquisition and the abort settles the load. On settling the listener is
 * removed and the caller's promise is resolved or rejected *before* `commit`
 * releases what the engine held (a held onLayoutComplete), so an abort from
 * a released callback is already post-settle and ignored. An engine acquired
 * after the abort is destroyed (a throwing destroy() included); a failure
 * after it is swallowed. An abort reports the load's resource metrics first
 * ({@link LoadCancellation}). As in the
 * `@silurus/ooxml/node` sessions, every abort rejects with one
 * {@link createAbortError}, never the signal's `reason`.
 *
 * Bounded cleanup: an abort settles the load at once, but work the browser
 * cannot interrupt (a pending FontFace load, an installed-family probe) is not
 * cancelled. Its owner is destroyed, so whatever it acquires is released when
 * it settles, at the latest at the font ceiling (`FONT_LOAD_CEILING_MS`);
 * nothing is retained past that.
 */
export function settleLoad<T extends { destroy(): void }>(
  signal: AbortSignal,
  message: string,
  acquire: (cancellation: LoadCancellation) => Promise<T>,
  commit?: (engine: T) => void,
): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    if (signal.aborted) return reject(createAbortError(message));
    const cancellation = new LoadCancellation();
    let settled = false;
    const settle = (): boolean => {
      if (settled) return false;
      settled = true;
      signal.removeEventListener('abort', onAbort);
      return true;
    };
    const onAbort = () => {
      if (!settle()) return;
      const error = createAbortError(message);
      cancellation.cancel(error);
      reject(error);
    };
    signal.addEventListener('abort', onAbort);
    let acquisition: Promise<T>;
    try {
      acquisition = acquire(cancellation);
    } catch (error) {
      acquisition = Promise.reject(error);
    }
    acquisition.then(
      (engine) => {
        try {
          if (settle()) {
            resolve(engine);
            commit?.(engine);
          } else {
            engine.destroy();
          }
        } catch {
          // load() has settled: a late commit or cleanup failure has no reader.
        }
      },
      (error: unknown) => { if (settle()) reject(error); },
    );
  });
}

/** The metrics session of a load, as {@link LoadCancellation} drives it. */
interface CancellableMetrics {
  fail(error: unknown): unknown;
  discard(): void;
}

/**
 * The abort side of one engine load given a caller's signal, run by
 * {@link settleLoad} before `load()` rejects:
 * - The load binds each metrics session it opens. An abort fails the bound
 *   session, so the app receives the `error` report before the rejection (as
 *   for any failed load), and a session finishes once: nothing more reaches
 *   the app. A session bound after the abort is discarded without a report.
 * - The load adds cleanups for what it holds (its half-built engine, an
 *   admitted model source). An abort runs each once, at once, even while the
 *   acquisition still awaits work it cannot interrupt. Once load() settles
 *   the signal is no longer observed, so the cleanups never run and the
 *   load's own teardown applies. A cleanup added after the abort runs at
 *   once; each must be idempotent.
 */
export class LoadCancellation {
  private session?: CancellableMetrics;
  private readonly cleanups = new Set<() => void>();
  cancelled = false;

  bind(session: CancellableMetrics): void {
    if (this.cancelled) session.discard();
    else this.session = session;
  }

  add(cleanup: () => void): void {
    if (this.cancelled) cleanup();
    else this.cleanups.add(cleanup);
  }

  cancel(error: Error): void {
    this.cancelled = true;
    this.session?.fail(error);
    for (const cleanup of this.cleanups) {
      try {
        cleanup();
      } catch {
        // The load rejects with the abort; a cleanup failure has no reader.
      }
    }
    this.cleanups.clear();
  }
}

/**
 * The public engine `load()` shared by DOCX, PPTX and XLSX. Without a signal
 * (as `signalOf` reads it) the result is `acquire(options)` itself, so an
 * ordinary load keeps its timing; with one it is {@link settleLoad}'s promise
 * and `acquire` receives the options without `signal`. Options other than the
 * signal are read only after the abort check, and every synchronous failure
 * (an option getter) is a rejection.
 */
export function engineLoad<T extends { destroy(): void }, O extends { readonly signal?: AbortSignal }>(
  options: O,
  message: string,
  acquire: (options: O, signal?: AbortSignal, cancellation?: LoadCancellation) => Promise<T>,
  commit?: (engine: T) => void,
  signalOf: (options: O) => AbortSignal | undefined = (o) => o?.signal,
): Promise<T> {
  try {
    const signal = signalOf(options);
    if (!signal) return acquire(options);
    return settleLoad(signal, message, (cancellation) => {
      const { signal: _signal, ...rest } = options;
      return acquire(rest as O, signal, cancellation);
    }, commit);
  } catch (error) {
    return Promise.reject(error);
  }
}

/**
 * Run `dispose` when `signal` aborts, until the returned release is called.
 * Engine `load()` binds its half-built engine here and releases when the load
 * settles, so the signal is observed only for acquisition and a long-lived
 * signal does not keep the engine reachable afterwards.
 */
export function disposeOnAbort(signal: AbortSignal | undefined, dispose: () => void): () => void {
  if (!signal) return () => {};
  signal.addEventListener('abort', dispose, { once: true });
  return () => signal.removeEventListener('abort', dispose);
}
