/**
 * The recording fake DOM of the DOCX and PPTX viewer suites (the repository has
 * no jsdom). Each package keeps its fake engine beside its tests. Import only
 * from tests: this module needs vitest.
 */
import { vi } from 'vitest';

/** A recording fake DOM element. Covers the surface the viewers touch: scrollTop,
 *  clientHeight/Width, event listeners, removeChild/remove, canvas ctx. */
export interface FakeEl {
  tag: string;
  /** Uppercase tag, mirroring the real DOM (`div` → `DIV`) — the viewer's
   *  canvas-container guard reads it. */
  tagName: string;
  className: string;
  textContent: string;
  innerHTML: string;
  dataset: Record<string, string>;
  style: Record<string, string> & { cssText: string };
  children: FakeEl[];
  parentElement: FakeEl | null;
  /** DOM alias of `parentElement` (viewer destroy reads `canvas.parentNode`). */
  readonly parentNode: FakeEl | null;
  /** The element following this one under its parent, or null (viewer destroy
   *  captures `canvas.nextSibling` so it can re-`insertBefore` at the original
   *  slot). Computed from the parent's child order, like the real DOM. */
  readonly nextSibling: FakeEl | null;
  readonly ownerDocument: Document;
  // canvas-only
  width: number;
  height: number;
  // scrollHost-only (settable by the test to drive the virtualization loop)
  scrollTop: number;
  scrollLeft: number;
  clientHeight: number;
  clientWidth: number;
  /** Spacer-only: laid-out width. The real DOM derives it from style.width; the
   *  fake keeps it a settable number (default 0) so a horizontal-zoom test can
   *  give the scroll extent a concrete size. */
  offsetWidth: number;
  _listeners: Map<string, Array<(e: unknown) => void>>;
  _bitmapCtx?: { transferFromImageBitmap: (b: unknown) => void; lastBitmap: unknown };
  /** Records every DEVICE-BUFFER resize (a `canvas.width`/`canvas.height`
   *  assignment). The flicker-free CSS-preview path must NOT touch the device
   *  buffer of an in-window slot (it only CSS-resizes via `style.width/height`),
   *  so a preview leaves this array untouched; a settle/mount render appends. */
  _deviceResizes: Array<{ prop: 'width' | 'height'; value: number }>;
  /** Monotonic id assigned at creation, so tests can order operations and tell a
   *  freshly-created spare canvas from the on-screen one it replaces. */
  _uid: number;
  appendChild(c: FakeEl): FakeEl;
  append(...children: FakeEl[]): void;
  replaceChildren(...children: FakeEl[]): void;
  setAttribute(name: string, value: string): void;
  removeChild(c: FakeEl): FakeEl;
  remove(): void;
  contains(other: FakeEl | null): boolean;
  insertBefore(n: FakeEl, ref: FakeEl | null): FakeEl;
  addEventListener(type: string, fn: (e: unknown) => void, opts?: unknown): void;
  removeEventListener(type: string, fn: (e: unknown) => void): void;
  getContext(kind: string): unknown;
  getBoundingClientRect(): { top: number; left: number; width: number; height: number };
  /** test-only: fire a recorded listener */
  dispatch(type: string, event?: unknown): void;
}

let _uidSeq = 0;

export function makeEl(tag: string): FakeEl {
  const style: Record<string, string> = {};
  const el: FakeEl = {
    tag,
    tagName: tag.toUpperCase(),
    className: '',
    textContent: '',
    innerHTML: '',
    dataset: {},
    width: 0,
    height: 0,
    scrollTop: 0,
    scrollLeft: 0,
    clientHeight: 0,
    clientWidth: 0,
    offsetWidth: 0,
    children: [],
    parentElement: null,
    // Placeholders for the interface; replaced by computed getters below
    // (Object.defineProperty), mirroring innerHTML/width/height.
    parentNode: null,
    nextSibling: null,
    ownerDocument: globalThis.document,
    _listeners: new Map(),
    _deviceResizes: [],
    _uid: _uidSeq++,
    style: new Proxy(style as Record<string, string> & { cssText: string }, {
      set(target, prop: string, value: string) {
        if (prop === 'cssText') {
          for (const decl of value.split(';')) {
            const idx = decl.indexOf(':');
            if (idx > 0) target[decl.slice(0, idx).trim()] = decl.slice(idx + 1).trim();
          }
          target.cssText = value;
        } else {
          target[prop] = value;
        }
        return true;
      },
      get(target, prop: string) {
        return target[prop] ?? '';
      },
    }),
    appendChild(c: FakeEl) {
      // Real-DOM move semantics: detach from the current parent first so a
      // reparent (wrapper.appendChild(canvas)) removes the node from its old
      // slot rather than duplicating it.
      c.parentElement?.removeChild(c);
      c.parentElement = this;
      this.children.push(c);
      return c;
    },
    append(...children: FakeEl[]) {
      for (const child of children) this.appendChild(child);
    },
    replaceChildren(...children: FakeEl[]) {
      for (const child of this.children) child.parentElement = null;
      this.children.length = 0;
      for (const child of children) this.appendChild(child);
    },
    setAttribute(name: string, value: string) {
      if (name === 'class') this.className = value;
      if (name.startsWith('data-')) {
        const key = name.slice(5).replace(/-([a-z])/g, (_, char: string) => char.toUpperCase());
        this.dataset[key] = value;
      }
    },
    removeChild(c: FakeEl) {
      const i = this.children.indexOf(c);
      if (i >= 0) this.children.splice(i, 1);
      c.parentElement = null;
      return c;
    },
    remove() {
      this.parentElement?.removeChild(this);
    },
    contains(other: FakeEl | null) {
      return other === this || this.children.some((child) => child.contains(other));
    },
    insertBefore(n: FakeEl, ref: FakeEl | null) {
      // Real-DOM pre-insert validity: a non-null reference that is not a child
      // of this node throws NotFoundError. Modelled so viewer code cannot
      // silently rely on a stale sibling reference (real browsers would throw).
      if (ref && !this.children.includes(ref)) {
        throw new Error('NotFoundError: the node before which the new node is to be inserted is not a child of this node');
      }
      // Real-DOM move semantics: detach from the current parent first (see
      // appendChild). Detach BEFORE resolving `ref`'s index so re-inserting a
      // node relative to a sibling under the same parent still lands correctly.
      n.parentElement?.removeChild(n);
      n.parentElement = this;
      const i = ref ? this.children.indexOf(ref) : -1;
      if (i >= 0) this.children.splice(i, 0, n);
      else this.children.push(n);
      return n;
    },
    addEventListener(type: string, fn: (e: unknown) => void) {
      const arr = this._listeners.get(type) ?? [];
      arr.push(fn);
      this._listeners.set(type, arr);
    },
    removeEventListener(type: string, fn: (e: unknown) => void) {
      const arr = this._listeners.get(type);
      if (arr) this._listeners.set(type, arr.filter((f) => f !== fn));
    },
    getContext(kind: string) {
      if (kind === 'bitmaprenderer') {
        this._bitmapCtx = {
          lastBitmap: null,
          transferFromImageBitmap(b: unknown) {
            this.lastBitmap = b;
          },
        };
        return this._bitmapCtx;
      }
      // A minimal recording 2d context is never actually used by the viewer
      // (the engine owns the ctx); return a no-op object for safety.
      return { drawImage() {} };
    },
    getBoundingClientRect() {
      return { top: 0, left: 0, width: this.clientWidth, height: this.clientHeight };
    },
    dispatch(type: string, event: unknown = {}) {
      for (const fn of this._listeners.get(type) ?? []) fn(event);
    },
  };
  // Mirror the DOM: assigning `innerHTML = ''` detaches all children (both
  // the text-layer builder's leading clear and the viewer's overlay-teardown clear on
  // recycle rely on this). A non-empty assignment only records the string (the
  // viewer/text-layer never set non-empty innerHTML, so no parsing is needed).
  let _html = '';
  Object.defineProperty(el, 'innerHTML', {
    get() {
      return _html;
    },
    set(value: string) {
      _html = value;
      if (value === '') {
        for (const c of el.children) c.parentElement = null;
        el.children.length = 0;
      }
    },
    enumerable: true,
    configurable: true,
  });
  // Record device-buffer resizes. A real canvas.width/height assignment resizes
  // (and CLEARS) the backing store; the flicker-free preview path must never do
  // this to an on-screen slot (it CSS-resizes instead). Making width/height
  // recording accessors lets the preview tests assert "no device-buffer resize
  // happened during the CSS preview" (test a). The value is still stored so the
  // worker transfer path (`canvas.width = bmp.width`) and the main render
  // backing-store sizing read back correctly.
  let _w = 0;
  let _h = 0;
  Object.defineProperty(el, 'width', {
    get() {
      return _w;
    },
    set(value: number) {
      _w = value;
      el._deviceResizes.push({ prop: 'width', value });
    },
    enumerable: true,
    configurable: true,
  });
  Object.defineProperty(el, 'height', {
    get() {
      return _h;
    },
    set(value: number) {
      _h = value;
      el._deviceResizes.push({ prop: 'height', value });
    },
    enumerable: true,
    configurable: true,
  });
  // DOM-mirroring read-only relations. `parentNode` aliases `parentElement`;
  // `nextSibling` is derived from the parent's live child order so it reflects
  // reparent/insertBefore mutations exactly as the browser would.
  Object.defineProperty(el, 'parentNode', {
    get() {
      return el.parentElement;
    },
    enumerable: true,
    configurable: true,
  });
  Object.defineProperty(el, 'nextSibling', {
    get() {
      const p = el.parentElement;
      if (!p) return null;
      const i = p.children.indexOf(el);
      return i >= 0 && i + 1 < p.children.length ? p.children[i + 1] : null;
    },
    enumerable: true,
    configurable: true,
  });
  Object.defineProperty(el, 'ownerDocument', {
    get() {
      return globalThis.document;
    },
    enumerable: true,
    configurable: true,
  });
  return el;
}

/** A container FakeEl with a nonzero clientWidth so `width` defaults resolve. */
export function makeContainer(clientWidth = 800, clientHeight = 600): FakeEl {
  const c = makeEl('div');
  c.clientWidth = clientWidth;
  c.clientHeight = clientHeight;
  return c;
}

const resizeObservers = new Map<object, () => void>();

/** Dispatch a resize through the observer registered on this viewer's container. */
export function resizeViewer(viewer: unknown): void {
  const host = (viewer as { _container: object })._container;
  resizeObservers.get(host)?.();
}

/** Install a recording document + window + ResizeObserver into globals.
 *  Returns the last-constructed ResizeObserver callback so a test can fire a
 *  synthetic resize. Call `vi.unstubAllGlobals()` in afterEach. */
export function installDom(): {
  resizeCb: () => (() => void) | undefined;
  dispatchDocument(type: string, event?: unknown): void;
  listenerCount(type: string): number;
  setSelection(selection: Selection | null): void;
} {
  resizeObservers.clear();
  let lastResizeCb: (() => void) | undefined;
  let currentSelection: Selection | null = null;
  const listeners = new Map<string, Array<(event: unknown) => void>>();
  vi.stubGlobal('document', {
    createElement: (t: string) => makeEl(t),
    createElementNS: (_namespace: string, t: string) => makeEl(t),
    getSelection: () => currentSelection,
    addEventListener: (type: string, listener: (event: unknown) => void) => {
      listeners.set(type, [...(listeners.get(type) ?? []), listener]);
    },
    removeEventListener: (type: string, listener: (event: unknown) => void) => {
      listeners.set(type, (listeners.get(type) ?? []).filter((entry) => entry !== listener));
    },
  });
  vi.stubGlobal('window', { devicePixelRatio: 1 });
  vi.stubGlobal(
    'ResizeObserver',
    class {
      constructor(private readonly cb: () => void) {
        lastResizeCb = cb;
      }
      observe(target: object): void { resizeObservers.set(target, this.cb); }
      disconnect(): void {
        for (const [target, cb] of resizeObservers) if (cb === this.cb) resizeObservers.delete(target);
      }
    },
  );
  return {
    resizeCb: () => lastResizeCb,
    dispatchDocument: (type, event = {}) => {
      for (const listener of listeners.get(type) ?? []) listener(event);
    },
    listenerCount: (type) => listeners.get(type)?.length ?? 0,
    setSelection: (selection) => { currentSelection = selection; },
  };
}
