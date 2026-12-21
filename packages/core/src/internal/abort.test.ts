import { describe, expect, it } from 'vitest';
import { settleLoad } from './abort.js';
import { OoxmlResourceMetricsSession } from '../worker/resource-debug.js';

// #2674: the settle boundary of an engine load() given a caller's signal.

const ticks = async (n = 5) => { for (let i = 0; i < n; i++) await new Promise((r) => setTimeout(r, 0)); };

describe('settleLoad', () => {
  it('swallows a throwing destroy() of an engine acquired after the abort', async () => {
    const unhandled: unknown[] = [];
    const onUnhandled = (reason: unknown) => { unhandled.push(reason); };
    process.on('unhandledRejection', onUnhandled);
    try {
      let finish!: (engine: { destroy(): void }) => void;
      const controller = new AbortController();
      let destroyed = 0;
      const loading = settleLoad(controller.signal, 'aborted', () => new Promise<{ destroy(): void }>((resolve) => { finish = resolve; }));
      controller.abort();
      await expect(loading).rejects.toMatchObject({ name: 'AbortError', message: 'aborted' });
      finish({ destroy: () => { destroyed++; throw new Error('destroy failed'); } });
      await ticks();
      expect(destroyed).toBe(1);
      expect(unhandled).toEqual([]);
    } finally {
      process.off('unhandledRejection', onUnhandled);
    }
  });

  it('reports the bound metrics session before rejecting and nothing after', async () => {
    const events: string[] = [];
    const controller = new AbortController();
    let fail!: (error: unknown) => void;
    let report!: (metrics: { status: string }) => void;
    const loading = settleLoad(controller.signal, 'aborted', (cancellation) => {
      const session = new OoxmlResourceMetricsSession({
        enabled: true,
        format: 'docx',
        mode: 'main',
        policy: { maxArchiveEntryBytes: 1, maxTotalInflatedBytes: 1, maxArchiveEntries: 1, internalLimitScale: 1 },
        onMetrics: (report = cancellation.guard((metrics: { status: string }) => {
          events.push(`metrics:${metrics.status}`);
        })!),
      });
      cancellation.bind(session);
      return new Promise<{ destroy(): void }>((_resolve, reject) => {
        fail = (error) => { session.fail(error); reject(error); };
      });
    });
    loading.catch(() => events.push('rejected'));
    controller.abort();
    // The acquisition's own failure path runs later; its report is silent.
    fail(new Error('late'));
    report({ status: 'ok' });
    await ticks();
    expect(events).toEqual(['metrics:error', 'rejected']);
  });
});
