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
 * The rejection of an engine `load()` that took the caller's
 * `LoadSignalOptions.signal`. Once that signal has aborted, every failure of
 * the acquisition — the fetch's own `AbortError`, a worker request rejected by
 * the teardown, an internal checkpoint — is reported as one
 * {@link createAbortError}. Like the `@silurus/ooxml/node` sessions, the
 * signal's `reason` is not surfaced.
 */
export function loadRejection(signal: AbortSignal | undefined, error: unknown, message: string): unknown {
  return signal?.aborted ? createAbortError(message) : error;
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
