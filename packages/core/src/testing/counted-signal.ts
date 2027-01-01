/** An AbortController whose signal counts its live `abort` listeners, so an
 * engine-load test can prove load() leaves none behind (#2674). A `once`
 * listener counts until the abort fires, when the platform drops it. */
export function countedSignal(): { controller: AbortController; live: () => number } {
  const controller = new AbortController();
  const listeners = new Set<unknown>();
  const signal = controller.signal;
  const add = signal.addEventListener.bind(signal);
  const remove = signal.removeEventListener.bind(signal);
  signal.addEventListener = ((type: string, listener: EventListener, options?: AddEventListenerOptions) => {
    if (type === 'abort') {
      listeners.add(listener);
      if (options?.once) add('abort', () => listeners.delete(listener), { once: true });
    }
    add(type, listener, options);
  }) as typeof signal.addEventListener;
  signal.removeEventListener = ((type: string, listener: EventListener, options?: EventListenerOptions) => {
    if (type === 'abort') listeners.delete(listener);
    remove(type, listener, options);
  }) as typeof signal.removeEventListener;
  return { controller, live: () => listeners.size };
}
