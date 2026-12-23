const CODE = 'ooxml-archive-unavailable';

/**
 * An opened file that can no longer be read: its worker failed or did not
 * answer in time, or a WASM trap discarded the archive the worker held.
 * Callers that tolerate one unreadable part must not tolerate this, because
 * every part of the file is affected. The owner closing the file is not this
 * error: such a render is stale, not incomplete. The code survives the worker boundary
 * (`WorkerErrorPayload.code`), so no caller has to match the message.
 */
export function archiveUnavailableError(message: string): Error {
  return Object.assign(new Error(message), { code: CODE });
}

/** An {@link archiveUnavailableError}, or the `WasmTrapError` (parser-crashed)
 * that made the archive unavailable, in this realm or sent by a worker. */
export function isArchiveUnavailableError(error: unknown): boolean {
  const code = error instanceof Error ? (error as { code?: unknown }).code : undefined;
  return code === CODE || code === 'parser-crashed';
}
