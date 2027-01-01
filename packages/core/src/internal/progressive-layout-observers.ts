/** Isolates application observer failures from the authoritative layout result. */
export class ProgressiveLayoutObserverNotifier {
  /** One callback may intentionally serve more than one lifecycle slot. A
   * failure disables only that registration, not the same function registered
   * under another observer name. */
  private readonly failed = new WeakMap<Function, Set<string>>();
  /** While a load holds its terminal notification (#2674): true, or the one
   * held delivery (a load reports a single completion). */
  private held: boolean | (() => void) = false;

  /** Queue {@link notifyTerminal} until {@link releaseTerminal}. Only an
   * engine load given the caller's signal holds its terminal callback
   * (onLayoutComplete), until settleLoad returns the engine, so an aborted
   * load never reports a completion, whichever of the drain and the abort came
   * first. Other loads never hold, and notify exactly as before. */
  holdTerminal(): void {
    this.held ||= true;
  }

  /** Deliver the held terminal notification, if any, and stop holding. */
  releaseTerminal(): void {
    const held = this.held;
    this.held = false;
    if (typeof held === 'function') held();
  }

  /** {@link notify} for a terminal callback: queued while held. */
  notifyTerminal<Args extends readonly unknown[]>(
    name: string,
    callback: ((...args: Args) => unknown) | undefined,
    ...args: Args
  ): void {
    if (this.held) {
      if (callback) this.held = () => this.notify(name, callback, ...args);
      return;
    }
    this.notify(name, callback, ...args);
  }

  notify<Args extends readonly unknown[]>(
    name: string,
    callback: ((...args: Args) => unknown) | undefined,
    ...args: Args
  ): void {
    if (!callback || this.failed.get(callback)?.has(name)) return;
    try {
      const result = callback(...args);
      if (result && typeof (result as PromiseLike<unknown>).then === 'function') {
        Promise.resolve(result).catch((error) => this.reportOnce(name, callback, error));
      }
    } catch (error) {
      this.reportOnce(name, callback, error);
    }
  }

  private reportOnce(name: string, callback: Function, cause: unknown): void {
    const registrations = this.failed.get(callback) ?? new Set<string>();
    if (registrations.has(name)) return;
    registrations.add(name);
    if (!this.failed.has(callback)) this.failed.set(callback, registrations);
    let error = cause;
    // String() throws for some values (a null-prototype object): never let
    // the report itself throw.
    try { if (!(cause instanceof Error)) error = new Error(String(cause)); } catch {}
    console.error(`[ooxml] ${name} callback failed and was disabled:`, error);
  }
}
