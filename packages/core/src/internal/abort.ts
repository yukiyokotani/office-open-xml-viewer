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
 * `LoadSignalOptions.signal`. The factory returns this promise itself (no
 * async wrapper), so the abort listener is removed only in the job that
 * settles the caller's promise. Without a signal it is `acquire()` unchanged.
 *
 * - The load rejects with {@link createAbortError} as soon as the signal
 *   aborts, even while `acquire` still awaits work that cannot be interrupted.
 *   As in the `@silurus/ooxml/node` sessions, the signal's `reason` is not
 *   surfaced, and every failure after an abort is reported as that one error.
 * - The signal is re-checked once `acquire` resolved, so an abort from a
 *   synchronous application callback (onResourceMetrics, progress observers)
 *   disposes the engine instead of returning it. `commit` runs only for an
 *   engine that is returned, in the job that resolves the load (the engines
 *   release a held onLayoutComplete there).
 * - An acquisition still running after the rejection is observed: a late
 *   engine is destroyed and a late failure is not left unhandled.
 *
 * Bounded cleanup: an abort settles the load at once, but work the browser
 * cannot interrupt (a pending FontFace load, an installed-family probe) is not
 * cancelled. Its owner is destroyed, so whatever it acquires is released when
 * it settles, at the latest at the font ceiling (`FONT_LOAD_CEILING_MS`);
 * nothing is retained past that.
 */
export function settleLoad<T extends { destroy(): void }>(
  signal: AbortSignal | undefined,
  message: string,
  acquire: () => Promise<T>,
  commit?: (engine: T) => void,
): Promise<T> {
  if (!signal) return acquire();
  if (signal.aborted) return Promise.reject(createAbortError(message));
  const acquisition = acquire();
  let onAbort: () => void = () => {};
  const aborted = new Promise<never>((_resolve, reject) => {
    onAbort = () => reject(createAbortError(message));
    signal.addEventListener('abort', onAbort, { once: true });
  });
  return Promise.race([acquisition, aborted]).then(
    (engine) => {
      signal.removeEventListener('abort', onAbort);
      if (signal.aborted) {
        engine.destroy();
        throw createAbortError(message);
      }
      commit?.(engine);
      return engine;
    },
    (error: unknown) => {
      signal.removeEventListener('abort', onAbort);
      if (!signal.aborted) throw error;
      void acquisition.then((late) => late.destroy(), () => undefined);
      throw createAbortError(message);
    },
  );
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
