import { describe, expect, it } from 'vitest';
import { LoadCancellation, settleLoad } from './abort.js';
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

  it('resolves and swallows a commit that throws after settlement', async () => {
    const unhandled: unknown[] = [];
    const onUnhandled = (reason: unknown) => { unhandled.push(reason); };
    process.on('unhandledRejection', onUnhandled);
    try {
      const engine = { destroy() {} };
      const loading = settleLoad(new AbortController().signal, 'aborted', async () => engine, () => {
        throw Object.create(null);
      });
      await expect(loading).resolves.toBe(engine);
      await ticks();
      expect(unhandled).toEqual([]);
    } finally {
      process.off('unhandledRejection', onUnhandled);
    }
  });

  it('reports the bound metrics session before rejecting and nothing after', async () => {
    const events: string[] = [];
    const session = () => new OoxmlResourceMetricsSession({
      enabled: true,
      format: 'docx',
      mode: 'main',
      policy: { maxArchiveEntryBytes: 1, maxTotalInflatedBytes: 1, maxArchiveEntries: 1, internalLimitScale: 1 },
      onMetrics: (metrics) => { events.push(`metrics:${metrics.status}`); },
    });
    const controller = new AbortController();
    let bound!: OoxmlResourceMetricsSession;
    let late!: () => OoxmlResourceMetricsSession;
    const loading = settleLoad(controller.signal, 'aborted', (cancellation) => {
      bound = session();
      cancellation.bind(bound);
      late = () => { const opened = session(); cancellation.bind(opened); return opened; };
      return new Promise<{ destroy(): void }>(() => {});
    });
    loading.catch(() => events.push('rejected'));
    controller.abort();
    // The acquisition's own failure path, and a session opened after the
    // abort (a nested acquisition), report nothing.
    bound.fail(new Error('late'));
    late().fail(new Error('late'));
    await ticks();
    expect(events).toEqual(['metrics:error', 'rejected']);
  });
});

describe('LoadCancellation cleanups', () => {
  it('runs each cleanup once at the abort and a late one at once', () => {
    const cancellation = new LoadCancellation();
    const calls: string[] = [];
    cancellation.add(() => { calls.push('a'); throw new Error('ignored'); });
    cancellation.add(() => calls.push('b'));
    cancellation.cancel(new Error('abort'));
    cancellation.cancel(new Error('again'));
    expect(calls).toEqual(['a', 'b']);
    cancellation.add(() => calls.push('late'));
    expect(calls).toEqual(['a', 'b', 'late']);
  });
});
