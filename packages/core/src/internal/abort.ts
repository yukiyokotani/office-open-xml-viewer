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
 * after the abort is destroyed; a failure after it is swallowed. As in the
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
  acquire: () => Promise<T>,
  commit?: (engine: T) => void,
): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    if (signal.aborted) return reject(createAbortError(message));
    let settled = false;
    const settle = (): boolean => {
      if (settled) return false;
      settled = true;
      signal.removeEventListener('abort', onAbort);
      return true;
    };
    const onAbort = () => { if (settle()) reject(createAbortError(message)); };
    signal.addEventListener('abort', onAbort);
    let acquisition: Promise<T>;
    try {
      acquisition = acquire();
    } catch (error) {
      acquisition = Promise.reject(error);
    }
    acquisition.then(
      (engine) => {
        if (!settle()) return engine.destroy();
        resolve(engine);
        commit?.(engine);
      },
      (error: unknown) => { if (settle()) reject(error); },
    );
  });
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
