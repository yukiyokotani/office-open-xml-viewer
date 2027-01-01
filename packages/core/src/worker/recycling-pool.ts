/**
 * Reuse of a destroyed document's parser/render worker by the next document
 * (#2529). Starting a worker and instantiating its WASM module is the largest
 * fixed cost of a load, and a reload (`viewer.load(revision2)`) pays it again
 * although the previous revision's worker is about to be thrown away.
 *
 * Ownership stays exclusive: a live document owns its worker outright, as
 * before. Only a destroyed document's worker is offered back:
 *
 * 1. The owner's bridge releases the worker ({@link WorkerBridge.release}) and
 *    the pool posts a {@link WorkerRecycleRequest}. The worker drops every
 *    trace of the document (the same reset a re-parse performs) and answers
 *    with a {@link WorkerRecycleResponse} saying whether it is fit for reuse.
 * 2. Only a worker that answered `reusable` before the deadline waits idle.
 *    A worker whose WASM instance ever trapped, whose linear memory grew past
 *    {@link RECYCLED_WORKER_MAX_WASM_BYTES} (WASM memory never shrinks), that
 *    failed, or that did not answer, is terminated.
 * 3. The next load of the same worker kind takes an idle worker instead of
 *    starting one. A reload, which loads the new revision before destroying
 *    the old one, therefore alternates between two workers.
 *
 * At most {@link MAX_IDLE_WORKERS} workers wait idle in all, and each for at
 * most {@link IDLE_WORKER_TIMEOUT_MS}.
 *
 * Messages are ordered, so nothing the previous document sent reaches the
 * worker after the reset. A reply the worker was still producing for the
 * previous owner may arrive after the next owner attached; such a reply
 * carries one of the previous owner's request ids or parse generation, which
 * the next owner's bridge (started at {@link WorkerLease.firstRequestId}) and
 * document never match.
 *
 * Realm state a reset cannot undo vetoes reuse ({@link markRealmNotRecyclable}):
 * a failed math engine, a failed render-worker renderer import (settled
 * before the worker answers), a failed worker sidecar. Beyond those, a lazy
 * chunk import that failed stays failed in the realm's module map, as it
 * already does in the window realm that every main-mode document shares: a
 * transient chunk-load failure is not retried by a recycled worker, just as
 * it is not retried by main mode.
 *
 * Realm-wide serials that keep generated names unique in the realm (embedded
 * and served font family aliases, for one) also continue across documents, so
 * a recycled worker's second document gets the next serial, exactly as the
 * second main-mode document in a window does. Those names are unique within a
 * realm, not stable per document; what they paint is identical.
 */
import { closeImageBitmapIfSupported } from '../image/image-bitmap-lifecycle.js';
import type { WorkerRendererDescriptors } from './renderer-module-contract.js';
import type { WorkerLike } from './bridge.js';

export const WORKER_RECYCLE_PROTOCOL = 'ooxml-worker-recycle';

export interface WorkerRecycleRequest {
  readonly protocol: typeof WORKER_RECYCLE_PROTOCOL;
  readonly kind: 'recycle';
  readonly recycleId: number;
}

export interface WorkerRecycleResponse {
  readonly protocol: typeof WORKER_RECYCLE_PROTOCOL;
  readonly kind: 'recycled';
  readonly recycleId: number;
  readonly reusable: boolean;
}

/** A worker whose WASM linear memory is larger than this after a document is
 *  not kept: the memory a large file grew stays allocated for the worker's
 *  life, and an idle worker should not hold it. 64 MiB keeps the workers of
 *  ordinary documents and drops those of the files that grow memory most. */
export const RECYCLED_WORKER_MAX_WASM_BYTES = 64 * 1024 * 1024;
/** Workers waiting idle across every pool. A reload needs one per format and
 *  mode in use; more would hold memory for loads that may never come. */
export const MAX_IDLE_WORKERS = 2;
/** An idle worker not taken within this time is terminated. */
export const IDLE_WORKER_TIMEOUT_MS = 30_000;
/** A released worker that has not confirmed its reset within this time is
 *  presumed wedged and terminated. */
export const WORKER_RECYCLE_TIMEOUT_MS = 2_000;
/** How long a load waits for a reset in flight before it starts a worker
 *  instead. A reset normally takes milliseconds; one still waiting for the
 *  released document's work to end must not hold up the next load. */
export const ACQUIRE_RECYCLE_WAIT_MS = 100;

export function isWorkerRecycleRequest(message: unknown): message is WorkerRecycleRequest {
  return typeof message === 'object' && message !== null
    && (message as { protocol?: unknown }).protocol === WORKER_RECYCLE_PROTOCOL
    && (message as { kind?: unknown }).kind === 'recycle'
    && typeof (message as { recycleId?: unknown }).recycleId === 'number';
}

function isWorkerRecycleResponse(message: unknown, recycleId: number): message is WorkerRecycleResponse {
  return typeof message === 'object' && message !== null
    && (message as { protocol?: unknown }).protocol === WORKER_RECYCLE_PROTOCOL
    && (message as { kind?: unknown }).kind === 'recycled'
    && (message as { recycleId?: unknown }).recycleId === recycleId;
}

/** Set on a worker realm that must not serve another document. A global,
 *  not module state: optional renderers load as separate chunks with their
 *  own module instances, yet share the worker's global realm. */
const REALM_NOT_RECYCLABLE = Symbol.for('@silurus/ooxml-core/worker-realm-not-recyclable');

/**
 * Veto reuse of the current worker realm, for state a reset cannot undo (an
 * optional engine whose failed initialization stays cached, for one). The
 * next recycle answers not reusable, and the worker is terminated. In the
 * main realm, which is never recycled, this has no effect.
 */
export function markRealmNotRecyclable(): void {
  (globalThis as Record<symbol, unknown>)[REALM_NOT_RECYCLABLE] = true;
}

/** The facts a worker reports about its WASM host after a reset. */
export interface RecyclableWasmHost {
  readonly everTrapped: boolean;
  readonly wasmMemoryBytes: number | undefined;
}

/**
 * Worker side: the message handlers still running. A recycle waits for them,
 * because a handler of the destroyed document that resumes after the reset
 * could otherwise leave its state (an archive, fonts, a lifecycle flag) in
 * the next owner's worker.
 */
export class WorkerActivity {
  private active = 0;
  private readonly drained: Array<() => void> = [];

  async run<T>(handler: () => Promise<T> | T): Promise<T> {
    this.active += 1;
    try {
      return await handler();
    } finally {
      this.active -= 1;
      if (this.active === 0) for (const resolve of this.drained.splice(0)) resolve();
    }
  }

  idle(): Promise<void> {
    return this.active === 0 ? Promise.resolve() : new Promise((resolve) => { this.drained.push(resolve); });
  }
}

export interface WorkerRecycleHandling {
  readonly hosts: readonly RecyclableWasmHost[];
  readonly activity: WorkerActivity;
  /** Drop every trace of the released document. Runs twice: first to end
   *  what is still running for it (aborts, superseded generations, waiters
   *  released), then, once {@link activity} is idle, to drop whatever those
   *  handlers left as they finished. */
  readonly reset: () => Promise<void> | void;
  readonly post: (response: WorkerRecycleResponse) => void;
}

/**
 * Worker side: reset, wait for the released document's handlers, reset
 * again, then answer the pool. A reset that throws, a host that ever trapped,
 * and a host whose memory grew past the limit answer not reusable. A handler
 * that never ends leaves the pool's deadline to terminate the worker.
 */
export async function answerWorkerRecycle(
  request: WorkerRecycleRequest,
  handling: WorkerRecycleHandling,
): Promise<void> {
  let reusable = true;
  try {
    await handling.reset();
    await handling.activity.idle();
    await handling.reset();
  } catch {
    reusable = false;
  }
  if ((globalThis as Record<symbol, unknown>)[REALM_NOT_RECYCLABLE] === true) reusable = false;
  for (const host of handling.hosts) {
    if (host.everTrapped || (host.wasmMemoryBytes ?? 0) > RECYCLED_WORKER_MAX_WASM_BYTES) reusable = false;
  }
  handling.post({ protocol: WORKER_RECYCLE_PROTOCOL, kind: 'recycled', recycleId: request.recycleId, reusable });
}

/** A worker handed to one document. */
export interface WorkerLease<W extends WorkerLike> {
  readonly worker: W;
  /** First request id the owner's bridge allocates (`WorkerBridgeOptions.firstRequestId`). */
  readonly firstRequestId: number;
  /** True for a worker started for this lease, which still needs its `init`. */
  readonly fresh: boolean;
  /**
   * Give the worker back when its document is destroyed. Pass what the
   * owner's `WorkerBridge.release()` returned: `undefined` (the bridge found
   * the worker unusable) or `reusable: false` terminates the worker instead.
   * Only the first call acts, so a second `destroy()` can never terminate or
   * re-offer a worker the pool has meanwhile leased to another document.
   */
  release(firstRequestId: number | undefined, reusable?: boolean): void;
  /**
   * Called by the owner when its load succeeded. A lease released before this
   * (a load that failed, or was aborted or destroyed while loading) terminates
   * its worker: a load cut short may leave state that no reset is known to
   * cover, and only a completed load's teardown is exercised by the tests.
   */
  markLoaded(): void;
  /** True once released: the worker may already belong to another document,
   *  so an asynchronous reply of the old owner must not be posted to it. */
  readonly released: boolean;
}

interface IdleWorker {
  readonly pool: WorkerRecyclingPool<WorkerLike>;
  readonly worker: WorkerLike;
  readonly firstRequestId: number;
  readonly evict: () => void;
  readonly timer: ReturnType<typeof setTimeout>;
}

/** Idle workers of every pool, oldest first. */
const idleWorkers: IdleWorker[] = [];
let nextRecycleId = 1;

function removeIdle(entry: IdleWorker): void {
  const index = idleWorkers.indexOf(entry);
  if (index >= 0) idleWorkers.splice(index, 1);
  clearTimeout(entry.timer);
  entry.worker.removeEventListener('error', entry.evict);
  entry.worker.removeEventListener('messageerror', entry.evict);
}

function terminateQuietly(worker: WorkerLike): void {
  try { worker.terminate(); } catch { /* already gone */ }
}

/** One kind of worker (a format's parse worker or render worker, for one
 *  WASM input and math engine). Workers of different kinds never substitute for each other. */
export class WorkerRecyclingPool<W extends WorkerLike> {
  /** Resets in flight; an acquire waits for them rather than start a worker. */
  private readonly recycling = new Set<Promise<void>>();
  /** Leases not yet released. */
  private leased = 0;
  /** Acquisitions not yet settled (waiting on a reset, or starting a worker). */
  private acquiring = 0;

  constructor(
    private readonly create: () => W,
    /** Called when the pool holds nothing (no lease, reset or idle worker),
     *  so the registry can forget it. */
    private readonly onEmpty: () => void = () => {},
  ) {}

  /** Forget this pool in the registry once nothing refers to its workers. */
  checkEmpty(): void {
    if (this.leased > 0 || this.acquiring > 0 || this.recycling.size > 0) return;
    if (idleWorkers.some((entry) => entry.pool === (this as WorkerRecyclingPool<WorkerLike>))) return;
    this.onEmpty();
  }

  /** `checkpoint` throws once the load was cancelled. It runs right before a
   *  worker is taken or started, so a cancelled load costs neither. */
  async acquire(checkpoint?: () => void): Promise<WorkerLease<W>> {
    // While an acquisition is pending the pool stays registered, so a reset
    // finishing meanwhile cannot drop it and strand the worker it then keeps
    // idle; a worker constructor that throws still lets the pool be forgotten.
    this.acquiring += 1;
    try {
      return await this.acquireNow(checkpoint);
    } finally {
      this.acquiring -= 1;
      this.checkEmpty();
    }
  }

  private async acquireNow(checkpoint: (() => void) | undefined): Promise<WorkerLease<W>> {
    checkpoint?.();
    let idle = this.takeIdle();
    if (!idle && this.recycling.size > 0) {
      // A reset takes milliseconds; starting a worker takes far longer.
      let timer: ReturnType<typeof setTimeout> | undefined;
      await Promise.race([
        ...this.recycling,
        new Promise<void>((resolve) => { timer = setTimeout(resolve, ACQUIRE_RECYCLE_WAIT_MS); }),
      ]);
      clearTimeout(timer);
      checkpoint?.();
      idle = this.takeIdle();
    }
    return idle
      ? this.lease(idle.worker as W, idle.firstRequestId, false)
      : this.lease(this.create(), 1, true);
  }

  private lease(worker: W, firstRequestId: number, fresh: boolean): WorkerLease<W> {
    let released = false;
    let loaded = false;
    this.leased += 1;
    return {
      get released() {
        return released;
      },
      markLoaded: () => {
        loaded = true;
      },
      worker,
      firstRequestId,
      fresh,
      release: (nextRequestId, reusable = true) => {
        if (released) return;
        released = true;
        this.leased -= 1;
        this.recycle(worker, nextRequestId, reusable && loaded);
        this.checkEmpty();
      },
    };
  }

  private recycle(worker: W, firstRequestId: number | undefined, reusable: boolean): void {
    if (firstRequestId === undefined || !reusable) {
      terminateQuietly(worker);
      return;
    }
    const recycleId = nextRecycleId++;
    let settle!: () => void;
    const done = new Promise<void>((resolve) => { settle = resolve; });
    this.recycling.add(done);
    const finish = (keep: boolean): void => {
      clearTimeout(timer);
      worker.removeEventListener('message', onMessage);
      worker.removeEventListener('messageerror', onError);
      worker.removeEventListener('error', onError);
      if (keep) this.keepIdle(worker, firstRequestId);
      else terminateQuietly(worker);
      this.recycling.delete(done);
      settle();
      this.checkEmpty();
    };
    const onMessage = (event: MessageEvent): void => {
      if (isWorkerRecycleResponse(event.data, recycleId)) finish(event.data.reusable);
      // All render formats transfer ownership in the top-level bitmap field.
      else if (event.data?.bitmap) closeImageBitmapIfSupported(event.data.bitmap);
    };
    const onError = (): void => finish(false);
    const timer = setTimeout(() => finish(false), WORKER_RECYCLE_TIMEOUT_MS);
    worker.addEventListener('message', onMessage);
    worker.addEventListener('messageerror', onError);
    worker.addEventListener('error', onError);
    try {
      worker.postMessage({ protocol: WORKER_RECYCLE_PROTOCOL, kind: 'recycle', recycleId } satisfies WorkerRecycleRequest);
    } catch {
      finish(false);
    }
  }

  private keepIdle(worker: WorkerLike, firstRequestId: number): void {
    const evict = (): void => {
      removeIdle(entry);
      terminateQuietly(worker);
      this.checkEmpty();
    };
    const entry: IdleWorker = {
      pool: this as WorkerRecyclingPool<WorkerLike>, worker, firstRequestId, evict,
      timer: setTimeout(evict, IDLE_WORKER_TIMEOUT_MS),
    };
    worker.addEventListener('error', evict);
    worker.addEventListener('messageerror', evict);
    idleWorkers.push(entry);
    while (idleWorkers.length > MAX_IDLE_WORKERS) idleWorkers[0]!.evict();
  }

  private takeIdle(): IdleWorker | undefined {
    for (let i = idleWorkers.length - 1; i >= 0; i--) {
      const entry = idleWorkers[i]!;
      if (entry.pool !== (this as WorkerRecyclingPool<WorkerLike>)) continue;
      removeIdle(entry);
      return entry;
    }
    return undefined;
  }
}

// MathJax installs its first engine in the worker realm for its lifetime.
export function renderWorkerPoolKey(format: string, wasmUrl: string, renderers: WorkerRendererDescriptors | undefined): string {
  const math = renderers?.math;
  return JSON.stringify([format, 'render', wasmUrl, math?.builtin === 'math' ? math.engineAssetUrl : null]);
}

const pools = new Map<string, WorkerRecyclingPool<WorkerLike>>();

/** The pool for one worker kind, created on first use. `key` names the kind
 *  and the assets its workers retain across resets. */
export function workerRecyclingPool<W extends WorkerLike>(key: string, create: () => W): WorkerRecyclingPool<W> {
  let pool = pools.get(key);
  if (!pool) {
    const created: WorkerRecyclingPool<WorkerLike> = new WorkerRecyclingPool<WorkerLike>(create, () => {
      if (pools.get(key) === created) pools.delete(key);
    });
    pool = created;
    pools.set(key, pool);
  }
  return pool as WorkerRecyclingPool<W>;
}

/**
 * Terminate every idle worker and forget every pool, so the next load starts
 * a worker and waits for no reset in flight. For the library's own tests,
 * whose fake workers outlive one case; no public entry exports it. A reset
 * still in flight completes into a forgotten pool and ends with its idle
 * timeout.
 */
export function resetWorkerRecycling(): void {
  for (const entry of [...idleWorkers]) entry.evict();
  pools.clear();
}
