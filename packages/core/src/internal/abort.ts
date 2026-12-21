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
        if (settle()) {
          resolve(engine);
          commit?.(engine);
          return;
        }
        try {
          engine.destroy();
        } catch {
          // The load already rejected; a cleanup failure has no reader.
        }
      },
      (error: unknown) => { if (settle()) reject(error); },
    );
  });
}

/**
 * The resource-metrics side of one engine load given a caller's signal. The
 * load binds its metrics session here and passes its `onResourceMetrics`
 * through {@link guard}. An abort first fails the bound session, so the app
 * receives the `error` report before `load()` rejects (as for any failed
 * load), and after that the guarded callback is silent: nothing reaches the
 * app once the load was cancelled. An abort before any session exists
 * reports nothing, as a load that fails before its session does.
 */
export class LoadCancellation {
  private session?: { fail(error: unknown): unknown };
  private cancelled = false;

  guard<M>(callback: ((metrics: M) => void) | undefined): ((metrics: M) => void) | undefined {
    return callback && ((metrics) => { if (!this.cancelled) callback(metrics); });
  }

  bind(session: { fail(error: unknown): unknown }): void {
    this.session = session;
  }

  cancel(error: Error): void {
    this.session?.fail(error);
    this.cancelled = true;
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
