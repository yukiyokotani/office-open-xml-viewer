import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { WorkerBridge, type WorkerLike } from './bridge.js';
import {
  ACQUIRE_RECYCLE_WAIT_MS,
  answerWorkerRecycle,
  IDLE_WORKER_TIMEOUT_MS,
  isWorkerRecycleRequest,
  MAX_IDLE_WORKERS,
  RECYCLED_WORKER_MAX_WASM_BYTES,
  resetWorkerRecycling,
  renderWorkerPoolKey,
  WorkerActivity,
  WORKER_RECYCLE_PROTOCOL,
  WORKER_RECYCLE_TIMEOUT_MS,
  WorkerRecyclingPool,
  workerRecyclingPool,
  markRealmNotRecyclable,
  type WorkerRecycleRequest,
  type WorkerRecycleResponse,
} from './recycling-pool.js';

class FakeWorker implements WorkerLike {
  posted: unknown[] = [];
  terminated = false;
  private readonly listeners = new Map<string, Set<(e: never) => void>>();

  postMessage(message: unknown): void {
    this.posted.push(message);
  }
  addEventListener(type: string, listener: (e: never) => void): void {
    let set = this.listeners.get(type);
    if (!set) this.listeners.set(type, set = new Set());
    set.add(listener);
  }
  removeEventListener(type: string, listener: (e: never) => void): void {
    this.listeners.get(type)?.delete(listener);
  }
  terminate(): void {
    this.terminated = true;
  }
  respond(data: unknown): void {
    for (const listener of [...(this.listeners.get('message') ?? [])]) {
      (listener as (e: MessageEvent) => void)({ data } as MessageEvent);
    }
  }
  emitError(type: 'error' | 'messageerror' = 'error'): void {
    for (const listener of [...(this.listeners.get(type) ?? [])]) {
      (listener as (e: ErrorEvent) => void)({ type } as ErrorEvent);
    }
  }
  listenerCount(type: string): number {
    return this.listeners.get(type)?.size ?? 0;
  }
  lastRecycleRequest(): WorkerRecycleRequest {
    const request = [...this.posted].reverse().find(isWorkerRecycleRequest);
    if (!request) throw new Error('no recycle request was posted');
    return request;
  }
  answerRecycle(reusable: boolean): void {
    this.respond({
      protocol: WORKER_RECYCLE_PROTOCOL,
      kind: 'recycled',
      recycleId: this.lastRecycleRequest().recycleId,
      reusable,
    } satisfies WorkerRecycleResponse);
  }
}

function newPool(): { pool: WorkerRecyclingPool<FakeWorker>; created: FakeWorker[] } {
  const created: FakeWorker[] = [];
  const pool = new WorkerRecyclingPool(() => {
    const worker = new FakeWorker();
    created.push(worker);
    return worker;
  });
  // Every lease below stands for a completed load unless a test says otherwise.
  const acquire = pool.acquire.bind(pool);
  pool.acquire = async () => {
    const lease = await acquire();
    lease.markLoaded();
    return lease;
  };
  return { pool, created };
}

function newRawPool(): { pool: WorkerRecyclingPool<FakeWorker>; created: FakeWorker[] } {
  const created: FakeWorker[] = [];
  const pool = new WorkerRecyclingPool(() => {
    const worker = new FakeWorker();
    created.push(worker);
    return worker;
  });
  return { pool, created };
}

beforeEach(() => {
  vi.useFakeTimers();
});

afterEach(() => {
  resetWorkerRecycling();
  vi.useRealTimers();
});

describe('WorkerRecyclingPool', () => {
  it('reuses a released worker that confirmed its reset', async () => {
    const { pool, created } = newPool();
    const first = await pool.acquire();
    expect(first.fresh).toBe(true);
    expect(first.firstRequestId).toBe(1);
    first.release(7);
    expect(isWorkerRecycleRequest(first.worker.lastRecycleRequest())).toBe(true);
    first.worker.answerRecycle(true);

    expect(first.worker.listenerCount('error')).toBe(1);
    const second = await pool.acquire();
    expect(second.worker).toBe(first.worker);
    expect(second.fresh).toBe(false);
    expect(second.firstRequestId).toBe(7);
    expect(created).toHaveLength(1);
    // The pool's own listeners are gone once the idle worker is leased.
    expect(first.worker.listenerCount('message')).toBe(0);
    expect(first.worker.listenerCount('error')).toBe(0);
  });

  it.each(['error', 'messageerror'] as const)('evicts an idle worker on %s', async (event) => {
    const { pool } = newPool();
    const lease = await pool.acquire();
    lease.release(2);
    lease.worker.answerRecycle(true);
    lease.worker.emitError(event);
    expect(lease.worker.terminated).toBe(true);
    expect(lease.worker.listenerCount(event)).toBe(0);
    expect((await pool.acquire()).fresh).toBe(true);
  });

  it('leases a warm math renderer only for the same engine asset', async () => {
    const poolFor = (url?: string) => workerRecyclingPool(renderWorkerPoolKey('pptx', 'parser.wasm', url ? {
      math: { builtin: 'math', protocol: 'ooxml-worker-renderer-module/v1', engineAssetUrl: url },
    } : undefined), () => new FakeWorker());
    const first = await poolFor('https://host/a.js').acquire();
    first.markLoaded();
    first.release(2);
    first.worker.answerRecycle(true);
    expect((await poolFor('https://host/b.js').acquire()).fresh).toBe(true);
    expect((await poolFor().acquire()).fresh).toBe(true);
    expect((await poolFor('https://host/a.js').acquire()).worker).toBe(first.worker);
  });

  it('terminates a worker that answers not reusable, fails, or does not answer', async () => {
    const { pool } = newPool();
    const refused = await pool.acquire();
    refused.release(2);
    refused.worker.answerRecycle(false);
    expect(refused.worker.terminated).toBe(true);

    const failed = await pool.acquire();
    failed.release(2);
    failed.worker.emitError();
    expect(failed.worker.terminated).toBe(true);

    const silent = await pool.acquire();
    silent.release(2);
    vi.advanceTimersByTime(WORKER_RECYCLE_TIMEOUT_MS);
    expect(silent.worker.terminated).toBe(true);

    const next = await pool.acquire();
    expect(next.fresh).toBe(true);
  });

  it('terminates a worker the bridge found unusable, or the owner marked not reusable', async () => {
    const { pool } = newPool();
    const unusable = await pool.acquire();
    unusable.release(undefined);
    expect(unusable.worker.terminated).toBe(true);
    expect(unusable.worker.posted).toHaveLength(0);

    const refused = await pool.acquire();
    refused.release(3, false);
    expect(refused.worker.terminated).toBe(true);
  });

  it('acts on the first release only, so a second destroy cannot touch the next owner', async () => {
    const { pool } = newPool();
    const first = await pool.acquire();
    first.release(4);
    first.worker.answerRecycle(true);
    const second = await pool.acquire();
    expect(second.worker).toBe(first.worker);

    first.release(undefined);
    expect(second.worker.terminated).toBe(false);
    expect(second.worker.posted.filter(isWorkerRecycleRequest)).toHaveLength(1);
  });

  it('ignores a late reply to the released owner while the reset is pending', async () => {
    const { pool } = newPool();
    const lease = await pool.acquire();
    lease.release(5);
    const close = vi.fn();
    lease.worker.respond({ id: 4, bitmap: { close } });
    expect(close).toHaveBeenCalledOnce();
    lease.worker.respond({ id: 4, type: 'imageExtracted' });
    lease.worker.respond({
      protocol: WORKER_RECYCLE_PROTOCOL, kind: 'recycled', recycleId: -1, reusable: true,
    });
    expect(lease.worker.terminated).toBe(false);
    lease.worker.answerRecycle(true);
    expect((await pool.acquire()).worker).toBe(lease.worker);
  });

  it('terminates the worker of a load that never completed', async () => {
    const { pool, created } = newRawPool();
    const aborted = await pool.acquire();
    aborted.release(3);
    expect(aborted.worker.terminated).toBe(true);
    expect(aborted.worker.posted.some(isWorkerRecycleRequest)).toBe(false);
    expect((await pool.acquire()).fresh).toBe(true);
    expect(created).toHaveLength(2);
  });

  it('forgets a registered pool once it holds no worker', async () => {
    const created: FakeWorker[] = [];
    const make = () => {
      const worker = new FakeWorker();
      created.push(worker);
      return worker;
    };
    const pool = workerRecyclingPool('test:forget', make);
    const lease = await pool.acquire();
    expect(workerRecyclingPool('test:forget', make)).toBe(pool);
    lease.release(undefined);
    expect(workerRecyclingPool('test:forget', make)).not.toBe(pool);
  });

  it('forgets a registered pool whose worker failed to start', async () => {
    const make = (): FakeWorker => { throw new Error('no worker'); };
    const pool = workerRecyclingPool('test:throws', make);
    await expect(pool.acquire()).rejects.toThrow('no worker');
    expect(workerRecyclingPool('test:throws', make)).not.toBe(pool);
  });

  it('keeps a pool registered while an acquisition waits on a failing reset', async () => {
    const make = () => new FakeWorker();
    const pool = workerRecyclingPool('test:waiting', make);
    const first = await pool.acquire();
    first.markLoaded();
    first.release(4);
    const pending = pool.acquire();
    first.worker.answerRecycle(false);
    const second = await pending;
    expect(workerRecyclingPool('test:waiting', make)).toBe(pool);
    second.markLoaded();
    second.release(2);
    second.worker.answerRecycle(true);
    expect((await workerRecyclingPool('test:waiting', make).acquire()).worker).toBe(second.worker);
  });

  it('waits for a pending reset rather than start a worker', async () => {
    const { pool, created } = newPool();
    const first = await pool.acquire();
    first.release(9);
    const pending = pool.acquire();
    first.worker.answerRecycle(true);
    const second = await pending;
    expect(second.worker).toBe(first.worker);
    expect(created).toHaveLength(1);
  });

  it('starts a worker when a pending reset takes too long', async () => {
    const { pool, created } = newPool();
    const first = await pool.acquire();
    first.release(9);
    const pending = pool.acquire();
    await vi.advanceTimersByTimeAsync(ACQUIRE_RECYCLE_WAIT_MS);
    const second = await pending;
    expect(second.fresh).toBe(true);
    expect(created).toHaveLength(2);
    // The slow reset still completes, and its worker waits idle.
    first.worker.answerRecycle(true);
    expect((await pool.acquire()).worker).toBe(first.worker);
  });

  it('neither takes nor starts a worker for a load cancelled before or while it waits', async () => {
    const { pool, created } = newRawPool();
    const cancelled = () => { throw new Error('cancelled'); };
    const first = await pool.acquire();
    first.markLoaded();
    first.release(9);
    let aborted = false;
    const pending = pool.acquire(() => { if (aborted) cancelled(); });
    aborted = true;
    first.worker.answerRecycle(true);
    await expect(pending).rejects.toThrow('cancelled');
    await expect(pool.acquire(cancelled)).rejects.toThrow('cancelled');
    // The idle worker is still there for the next load.
    expect((await pool.acquire()).worker).toBe(first.worker);
    expect(created).toHaveLength(1);
  });

  it('hands an idle worker to one acquirer only', async () => {
    const { pool, created } = newPool();
    const first = await pool.acquire();
    first.release(2);
    const a = pool.acquire();
    const b = pool.acquire();
    first.worker.answerRecycle(true);
    const [leaseA, leaseB] = await Promise.all([a, b]);
    expect(new Set([leaseA.worker, leaseB.worker]).size).toBe(2);
    expect(created).toHaveLength(2);
  });

  it('never hands a worker to another kind', async () => {
    const docx = newPool();
    const xlsx = newPool();
    const lease = await docx.pool.acquire();
    lease.release(2);
    lease.worker.answerRecycle(true);
    const other = await xlsx.pool.acquire();
    expect(other.fresh).toBe(true);
    expect(other.worker).not.toBe(lease.worker);
  });

  it(`keeps at most ${MAX_IDLE_WORKERS} idle workers, terminating the oldest`, async () => {
    const pools = Array.from({ length: MAX_IDLE_WORKERS + 1 }, newPool);
    const leases = [];
    for (const { pool } of pools) leases.push(await pool.acquire());
    for (const lease of leases) {
      lease.release(2);
      lease.worker.answerRecycle(true);
    }
    expect(leases[0]!.worker.terminated).toBe(true);
    for (const lease of leases.slice(1)) expect(lease.worker.terminated).toBe(false);
  });

  it('terminates an idle worker nobody takes in time', async () => {
    const { pool } = newPool();
    const lease = await pool.acquire();
    lease.release(2);
    lease.worker.answerRecycle(true);
    vi.advanceTimersByTime(IDLE_WORKER_TIMEOUT_MS);
    expect(lease.worker.terminated).toBe(true);
    expect((await pool.acquire()).fresh).toBe(true);
  });

  it('a taken worker outlives the idle timeout', async () => {
    const { pool } = newPool();
    const lease = await pool.acquire();
    lease.release(2);
    lease.worker.answerRecycle(true);
    const taken = await pool.acquire();
    vi.advanceTimersByTime(IDLE_WORKER_TIMEOUT_MS * 2);
    expect(taken.worker.terminated).toBe(false);
  });
});

describe('WorkerBridge.release', () => {
  it('rejects pending requests as terminate does, keeps the worker, and continues the ids', async () => {
    const worker = new FakeWorker();
    const bridge = new WorkerBridge<{ id: number }>(worker, { correlate: (res) => res.id });
    const pending = bridge.request((id) => ({ id }));
    bridge.request((id) => ({ id })).catch(() => undefined);
    const next = bridge.release();
    await expect(pending).rejects.toThrow('Worker terminated');
    expect(worker.terminated).toBe(false);
    expect(next).toBe(3);
    expect(worker.listenerCount('message')).toBe(0);
    expect(bridge.release()).toBeUndefined();

    const successor = new WorkerBridge<{ id: number }>(worker, { correlate: (res) => res.id, firstRequestId: next });
    const fresh = successor.request((id) => ({ id }));
    // A late reply to the released owner's request id 1 resolves nothing.
    worker.respond({ id: 1 });
    worker.respond({ id: 3 });
    await expect(fresh).resolves.toEqual({ id: 3 });
  });

  it('terminates a failed worker instead of handing it on', () => {
    const worker = new FakeWorker();
    const bridge = new WorkerBridge<{ id: number }>(worker, { correlate: (res) => res.id });
    worker.emitError();
    expect(bridge.release()).toBeUndefined();
    expect(worker.terminated).toBe(true);
  });
});

describe('answerWorkerRecycle', () => {
  const request: WorkerRecycleRequest = { protocol: WORKER_RECYCLE_PROTOCOL, kind: 'recycle', recycleId: 11 };
  const healthy = { everTrapped: false, wasmMemoryBytes: 1024 };

  async function answer(
    hosts: Array<{ everTrapped: boolean; wasmMemoryBytes: number | undefined }>,
    reset: () => Promise<void> | void = () => undefined,
    activity = new WorkerActivity(),
  ): Promise<WorkerRecycleResponse> {
    const posted: WorkerRecycleResponse[] = [];
    await answerWorkerRecycle(request, { hosts, activity, reset, post: (r) => posted.push(r) });
    expect(posted).toHaveLength(1);
    return posted[0]!;
  }

  it('answers reusable for a healthy host', async () => {
    expect(await answer([healthy])).toEqual({
      protocol: WORKER_RECYCLE_PROTOCOL, kind: 'recycled', recycleId: 11, reusable: true,
    });
  });

  it('answers not reusable after a trap, a memory high-water mark past the limit, or a failed reset', async () => {
    expect((await answer([{ ...healthy, everTrapped: true }])).reusable).toBe(false);
    expect((await answer([{ ...healthy, wasmMemoryBytes: RECYCLED_WORKER_MAX_WASM_BYTES + 1 }])).reusable).toBe(false);
    expect((await answer([{ ...healthy, wasmMemoryBytes: RECYCLED_WORKER_MAX_WASM_BYTES }])).reusable).toBe(true);
    expect((await answer([healthy], () => { throw new Error('reset failed'); })).reusable).toBe(false);
  });

  it('answers not reusable once the realm vetoed reuse', async () => {
    const key = Symbol.for('@silurus/ooxml-core/worker-realm-not-recyclable');
    try {
      markRealmNotRecyclable();
      expect((await answer([healthy])).reusable).toBe(false);
    } finally {
      delete (globalThis as Record<symbol, unknown>)[key];
    }
  });

  it('resets, waits for running handlers, then resets again', async () => {
    vi.useRealTimers();
    const activity = new WorkerActivity();
    const order: string[] = [];
    let finishHandler!: () => void;
    const handler = activity.run(() => new Promise<void>((resolve) => {
      let ended = false;
      finishHandler = () => {
        if (ended) return;
        ended = true;
        order.push('handler ended');
        resolve();
      };
    }));
    const answered = answer([healthy], () => {
      order.push('reset');
      finishHandler();
    }, activity);
    await handler;
    await answered;
    expect(order).toEqual(['reset', 'handler ended', 'reset']);
  });
});
