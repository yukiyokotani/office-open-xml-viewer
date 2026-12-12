/**
 * Driving a suspendable pagination across event-loop turns.
 *
 * `paginateBodySteps` and friends are generators that suspend between body
 * entries (see `PaginationSteps` in `body-paginator.ts`). Synchronously drained
 * they behave exactly as pagination always has. Drained through a scheduler,
 * the same computation releases the thread periodically, which is what lets a
 * large document lay out without freezing the main thread — and what lets a
 * consumer observe pages as they are committed.
 *
 * The scheduler is injected rather than hard-coded so tests can drive an
 * adversarial policy (yield on every single entry) and a deterministic clock,
 * and so a worker can use a different budget from the main thread.
 */

/** Wall-clock source, injectable so tests are deterministic. */
export type PaginationClock = () => number;

export interface PaginationSchedulerOptions {
  /**
   * Milliseconds of uninterrupted work before releasing the thread. The default
   * is one 60fps frame's worth of budget: long enough that the per-slice
   * overhead stays negligible against a multi-second layout, short enough that
   * input handled between slices still feels responsive.
   */
  readonly sliceMs?: number;
  /** Defaults to `performance.now`, falling back to `Date.now`. */
  readonly now?: PaginationClock;
  /** Releases the thread. Defaults to a macrotask so rendering can interleave. */
  readonly yieldToHost?: () => Promise<void>;
  /** Aborts the drain at the next suspension point. */
  readonly signal?: AbortSignal;
  /**
   * Holds the drain at its next thread release while suspended. An abort
   * through {@link signal} still ends a held drain.
   */
  readonly suspension?: PaginationSuspension;
  /**
   * Called at each suspension point with the number of pages committed so far.
   * Monotonic within a pass, but NOT across passes: a convergence pass restarts
   * pagination from page zero, so this can go down. Consumers that surface it
   * must treat a decrease as "this pass is re-deriving what you already saw".
   */
  readonly onProgress?: (committedPages: number) => void;
}

const DEFAULT_SLICE_MS = 16;

function defaultClock(): number {
  const performanceNow = (globalThis as { performance?: { now?: () => number } })
    .performance?.now;
  return performanceNow ? performanceNow.call(globalThis.performance) : Date.now();
}

/**
 * Release the thread so the host can paint and handle input.
 *
 * `MessageChannel` is used rather than `setTimeout(0)` because timers are
 * clamped (4ms after a few nested levels) and would dominate the slice budget;
 * a message task is dispatched on the next turn without clamping. Workers have
 * `MessageChannel` too, so both threads take this path.
 */
function defaultYieldToHost(): Promise<void> {
  const channelConstructor = (globalThis as { MessageChannel?: typeof MessageChannel })
    .MessageChannel;
  if (!channelConstructor) return new Promise((resolve) => { setTimeout(resolve, 0); });
  return new Promise((resolve) => {
    const channel = new channelConstructor();
    channel.port1.onmessage = () => {
      channel.port1.close();
      channel.port2.close();
      resolve();
    };
    channel.port2.postMessage(null);
  });
}

/**
 * Counted hold on background pagination.
 *
 * A viewer replacing its document keeps the outgoing one installed until the
 * replacement commits, so that a failed load can roll back to it (#2544). In
 * main mode that document's background pagination shares the page thread with
 * the replacement load: every await of the load queued behind one of its
 * slices, and the replacement finished only about when the old layout did.
 * Suspending, rather than aborting, keeps the rollback able to finish its
 * layout: a failed or superseded replacement resumes it where it stopped.
 *
 * Holds are counted because rapid reloads overlap: each load releases only its
 * own hold, and the drain resumes when the last one is released.
 */
export class PaginationSuspension {
  private holds = 0;
  private waiters: (() => void)[] = [];

  get suspended(): boolean {
    return this.holds > 0;
  }

  /** Take a hold; the returned release is idempotent. */
  suspend(): () => void {
    this.holds++;
    let released = false;
    return () => {
      if (released) return;
      released = true;
      this.holds--;
      if (this.holds > 0) return;
      const waiters = this.waiters;
      this.waiters = [];
      for (const wake of waiters) wake();
    };
  }

  /** Resolves when no hold remains or `signal` aborts. */
  whenRunnable(signal?: AbortSignal): Promise<void> {
    if (!this.suspended || signal?.aborted) return Promise.resolve();
    return new Promise((resolve) => {
      const wake = () => {
        signal?.removeEventListener('abort', wake);
        const index = this.waiters.indexOf(wake);
        if (index >= 0) this.waiters.splice(index, 1);
        resolve();
      };
      this.waiters.push(wake);
      signal?.addEventListener('abort', wake, { once: true });
    });
  }
}

/** Thrown when a drain is cancelled through its {@link AbortSignal}. */
export class PaginationAbortError extends Error {
  constructor() {
    super('Pagination was aborted');
    this.name = 'PaginationAbortError';
  }
}

/**
 * Drive a pagination generator to completion, releasing the thread whenever the
 * slice budget is spent.
 *
 * The generator's own suspension points decide WHERE it is safe to stop; this
 * decides WHETHER to stop there. Because the two are separate, the layout
 * produced here is identical to the synchronous one for any scheduling policy —
 * including yielding at every opportunity, which the equivalence tests use.
 */
export async function drainPaginationAsync<T>(
  steps: Generator<number, T, void>,
  options: PaginationSchedulerOptions = {},
): Promise<T> {
  const sliceMs = options.sliceMs ?? DEFAULT_SLICE_MS;
  const now = options.now ?? defaultClock;
  const yieldToHost = options.yieldToHost ?? defaultYieldToHost;
  const { signal, onProgress, suspension } = options;
  let sliceStart = now();
  const checkAbort = () => {
    if (signal?.aborted) {
      steps.return(undefined as never);
      throw new PaginationAbortError();
    }
  };
  checkAbort();
  let step = steps.next();
  while (!step.done) {
    // Finalization suspends with an internal sentinel, not a page publication.
    if (Number.isFinite(step.value)) onProgress?.(step.value);
    checkAbort();
    if (now() - sliceStart >= sliceMs) {
      await yieldToHost();
      checkAbort();
      // A loop, not a test: a new hold can be taken between the release
      // and this continuation.
      while (suspension?.suspended) {
        await suspension.whenRunnable(signal);
        checkAbort();
      }
      sliceStart = now();
    }
    step = steps.next();
  }
  checkAbort();
  return step.value;
}
