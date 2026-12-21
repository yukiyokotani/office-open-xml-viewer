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
 * `LoadSignalOptions.signal`. `acquire` is the factory's own acquisition; it
 * binds its half-built engine with {@link disposeOnAbort}, so an abort releases
 * the fetch, worker and fonts at once.
 *
 * - The load rejects with {@link createAbortError} as soon as the signal
 *   aborts, even while `acquire` still awaits work that cannot be interrupted
 *   (a font load, a synchronous slice). Like the `@silurus/ooxml/node`
 *   sessions, the signal's `reason` is not surfaced, and every failure after
 *   an abort (a fetch `AbortError`, a worker request rejected by the teardown)
 *   is reported as that one error.
 * - The signal is re-checked after `acquire` resolved, so an abort from a
 *   synchronous application callback (onResourceMetrics, progress observers)
 *   or from a nested load that already settled still disposes the engine
 *   instead of returning it.
 * - An acquisition still running after the rejection is observed: a late
 *   engine is destroyed and a late failure is not left unhandled.
 * - The listener is removed when the load settles, so the signal is observed
 *   only for acquisition and a long-lived signal keeps nothing reachable.
 */
export async function settleLoad<T extends { destroy(): void }>(
  signal: AbortSignal | undefined,
  message: string,
  acquire: () => Promise<T>,
): Promise<T> {
  if (!signal) return acquire();
  if (signal.aborted) throw createAbortError(message);
  const acquisition = acquire();
  let onAbort: () => void = () => {};
  const aborted = new Promise<never>((_resolve, reject) => {
    onAbort = () => reject(createAbortError(message));
    signal.addEventListener('abort', onAbort, { once: true });
  });
  try {
    const engine = await Promise.race([acquisition, aborted]);
    if (signal.aborted) {
      engine.destroy();
      throw createAbortError(message);
    }
    return engine;
  } catch (error) {
    if (!signal.aborted) throw error;
    void acquisition.then((late) => late.destroy(), () => undefined);
    throw createAbortError(message);
  } finally {
    signal.removeEventListener('abort', onAbort);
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
