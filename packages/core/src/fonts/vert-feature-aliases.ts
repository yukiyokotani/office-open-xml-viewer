/**
 * OpenType `vert` through `FontFace` aliases for a document's embedded faces.
 *
 * HTML canvas text preparation applies only `font`, `direction`,
 * `font-kerning`, `font-stretch`, `font-variant-caps`, `letter-spacing`,
 * `word-spacing` and `text-rendering` to canvas text, so the element
 * `font-feature-settings` route in `text/vertical-vert-feature.ts` is a
 * Chromium behaviour (Firefox declines it, Mozilla bug 2024179). The standard
 * route is the `FontFace` `featureSettings` descriptor (CSS Fonts 4 §4.7): a
 * second face from the same bytes with `"vert" 1`, registered under a private
 * family that a vertical draw puts before the real one.
 *
 * Measured 2026-12 (Playwright, macOS; element canvas, main-thread
 * OffscreenCanvas and Worker OffscreenCanvas), glyphs whose `vert` alternate
 * differs (「」（）。、ー～〜：【】…‥ぁァ＝ in three CJK faces):
 *
 * - byte and `url()` sources: the descriptor applies in Chromium 156/158 and
 *   Firefox 157 in every realm;
 * - `local()`: Chromium matches only the full name (name ID 4) or the
 *   PostScript name (ID 6), as CSS Fonts 4 §4.3 specifies, never a family
 *   name, so a face the document names by family (installed fonts), a generic
 *   family and per-glyph system fallback cannot be aliased. The library knows
 *   neither name, and Local Font Access is main-thread only and prompts;
 * - WebKit 27.2 applies neither this descriptor nor the element route;
 * - Chromium before 140 accepts the descriptor without applying it.
 *
 * Design (library policy):
 *
 * - **One route per realm.** {@link vertAliasRouteApplies} decides once, with
 *   a generated probe face whose `vert` alternate has another advance, whether
 *   the descriptor applies and the element route does not (Firefox). Only then
 *   does a document open a session; Chromium keeps exactly the element route,
 *   and WebKit registers nothing.
 * - **One session per document.** {@link createVertAliasSession} owns that
 *   document's faces under family names no other session or page face has (a
 *   random token per session). Nothing is shared between documents, and no
 *   module state outlives a session: `release()` deletes its faces.
 * - **Twins, built at registration from the same bytes.**
 *   `registerEmbeddedFonts` hands each face's bytes to the session while it
 *   registers the face, so no byte copy is kept. For a face with a GSUB
 *   `vert` feature ({@link fontHasVertFeature}) the session registers two
 *   private faces with the face's descriptors: an `off` twin and an `on` twin
 *   that adds `"vert" 1`. They differ in the descriptor alone.
 * - **Proved per glyph, by pixels.** The `vert` probe
 *   (`verticalVertGlyphReachable`) accepts the `on` twin for a shorthand and a
 *   code point only when the authored shorthand paints exactly what the same
 *   shorthand led by the `off` twins paints, and the `on` twins paint
 *   something else. The first proves the twins stand for the face the
 *   document's text uses, under the same weight, style and range matching
 *   (CSS font matching chooses among all faces of a family; another document
 *   or the page may hold faces under the authored name). The second is the
 *   feature, switched on the same bytes.
 * - **Stable for retained paint.** Paint selects the `on` twins of its own
 *   session, so faces that another document or the page adds under the
 *   authored name later do not change text that is already laid out.
 * - **Private names are checked.** Once per synchronous unit of probing and
 *   before every page paint the session reads the FontFaceSet; a twin family
 *   that holds anything but its own loaded faces is not used. A page that
 *   registers faces under these names or under the embedded family name on
 *   purpose is outside what this defends against (see `read` below).
 * - **Advance.** A vertical cell takes the advance measured under the same
 *   `vert` state as paint (`measureVerticalVertGlyph`). The element route
 *   reports the alternate's advance there (Chromium 156 with the probe face:
 *   32 px default, 64 px alternate, 64 px under the element route), and so
 *   does the `on` twin, so both routes lay out the same cells.
 */
import { withFontCeiling } from './font-registry.js';
import { sentinelFontBytes, SENTINELS } from './route-sentinels.js';
import { parseFamilyList, quoteCssFontFamily } from '../internal/css-font-family.js';

const VERT_ON = '"vert" 1';

function randomToken(): string {
  const bytes = new Uint8Array(8);
  if (typeof crypto !== 'undefined' && typeof crypto.getRandomValues === 'function') crypto.getRandomValues(bytes);
  else for (let i = 0; i < bytes.length; i += 1) bytes[i] = Math.floor(Math.random() * 256);
  return Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');
}

/**
 * Whether the sfnt in `bytes` lists a GSUB `vert` feature. A collection, a
 * compressed container or malformed data has none: such a face is not aliased.
 */
export function fontHasVertFeature(bytes: Uint8Array): boolean {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const fits = (offset: number, size: number): boolean => offset >= 0 && offset + size <= view.byteLength;
  if (!fits(0, 12)) return false;
  const version = view.getUint32(0);
  // TrueType outlines, 'OTTO' (CFF) or Apple 'true'.
  if (version !== 0x00010000 && version !== 0x4f54544f && version !== 0x74727565) return false;
  const tableCount = view.getUint16(4);
  for (let index = 0; index < tableCount; index += 1) {
    const record = 12 + index * 16;
    if (!fits(record, 16)) return false;
    if (view.getUint32(record) !== 0x47535542) continue; // 'GSUB'
    const table = view.getUint32(record + 8);
    if (!fits(table, 10)) return false;
    const featureList = table + view.getUint16(table + 6);
    if (!fits(featureList, 2)) return false;
    const featureCount = view.getUint16(featureList);
    if (!fits(featureList + 2, featureCount * 6)) return false;
    for (let feature = 0; feature < featureCount; feature += 1) {
      if (view.getUint32(featureList + 2 + feature * 6) === 0x76657274) return true; // 'vert'
    }
    return false;
  }
  return false;
}

// ---- realm route ------------------------------------------------------------

const PROBE_PX = 64;
const PROBE_UPM = 1024;
const PROBE_VERT_ADVANCE = 1024;
const routes = new WeakMap<Document, Promise<boolean>>();

async function probeRoute(doc: Document): Promise<boolean | null> {
  const parent = doc.body ?? doc.documentElement;
  if (!parent || typeof (parent as HTMLElement).attachShadow !== 'function') return null;
  const token = randomToken();
  const offFamily = `ooxml-vert-probe-${token}-off`;
  const onFamily = `ooxml-vert-probe-${token}-on`;
  const sentinel = SENTINELS[0];
  const bytes = sentinelFontBytes(
    sentinel.advance, sentinel.ascent, sentinel.descent, sentinel.inkUp, sentinel.inkDown, offFamily, PROBE_VERT_ADVANCE,
  ).buffer as ArrayBuffer;
  const faces: FontFace[] = [];
  // The canvas sits in a closed shadow tree, out of reach of the host page's
  // selectors: a host rule on `canvas` cannot make the element route look
  // absent in an engine that applies it.
  const host = doc.createElement('div');
  host.setAttribute('aria-hidden', 'true');
  Object.assign(host.style, { position: 'fixed', left: '-99999px', top: '0', opacity: '0', pointerEvents: 'none' });
  try {
    faces.push(new FontFace(offFamily, bytes), new FontFace(onFamily, bytes, { featureSettings: VERT_ON }));
    for (const face of faces) doc.fonts.add(face);
    const loaded = await withFontCeiling(Promise.all(faces.map((face) => face.load())));
    if (!Array.isArray(loaded)) return false;
    const canvas = doc.createElement('canvas');
    host.attachShadow({ mode: 'closed' }).appendChild(canvas);
    parent.appendChild(host);
    const ctx = canvas.getContext('2d');
    if (ctx === null) return false;
    const advance = (family: string): number => {
      ctx.font = `${PROBE_PX}px ${quoteCssFontFamily(family)}`;
      return ctx.measureText('A').width;
    };
    const is = (measured: number, units: number): boolean =>
      Math.abs(measured - (units * PROBE_PX) / PROBE_UPM) < 0.5;
    const plain = advance(offFamily);
    const descriptor = advance(onFamily);
    canvas.style.fontFeatureSettings = VERT_ON;
    const element = advance(offFamily);
    return is(plain, sentinel.advance) && is(descriptor, PROBE_VERT_ADVANCE) && !is(element, PROBE_VERT_ADVANCE);
  } catch {
    return false;
  } finally {
    for (const face of faces) {
      try { doc.fonts.delete(face); } catch { /* a set without delete() */ }
    }
    host.remove();
  }
}

/**
 * Whether this realm selects `vert` through the `FontFace` descriptor and not
 * through the element route (Firefox). Decided once per document realm; false
 * wherever the element route applies (Chromium), the descriptor does not
 * (WebKit, Chromium before 140), or there is no DOM (workers).
 */
export function vertAliasRouteApplies(
  doc: Document | undefined = typeof document === 'undefined' ? undefined : document,
): Promise<boolean> {
  if (!doc?.fonts || typeof FontFace === 'undefined') return Promise.resolve(false);
  const known = routes.get(doc);
  if (known) return known;
  const route = probeRoute(doc).then((result) => {
    // No attached tree yet: undecided, so a later document asks again.
    if (result === null) routes.delete(doc);
    return result === true;
  });
  routes.set(doc, route);
  return route;
}

// ---- document sessions ------------------------------------------------------

interface TwinFamily {
  /** The private families (lower case, so each is its own key). */
  readonly off: string;
  readonly on: string;
  readonly quotedOff: string;
  readonly quotedOn: string;
  readonly faces: FontFace[];
  /** The last scan found both private families holding exactly `faces`, loaded. */
  intact: boolean;
}

export interface VertAliasProbe {
  readonly off: string;
  readonly on: string;
  readonly results: Map<string, boolean>;
}

/** One document's `vert` twins. */
export interface VertAliasSession {
  /** Register the twins of `original`, an embedded face of this document,
   * from the bytes it is being registered from. A face without a `vert`
   * feature gets none. */
  add(original: FontFace, bytes: Uint8Array, descriptors: FontFaceDescriptors): void;
  /** Wait until the twins are usable. `loaded` are the document's embedded
   * faces that loaded: the twins of any other face are removed at once, and
   * so is a family with a twin that fails to load. */
  ready(loaded: Iterable<FontFace>): Promise<void>;
  /** `font` (a canvas shorthand) led, per family, by the `off` and by the
   * `on` twins, for the `vert` probe; null when it names no usable twin.
   * `results` holds the probe's answers for the faces the FontFaceSet has
   * right now: it starts empty whenever they change (a FontFaceSet reports
   * no event for a loaded face that is added or deleted), and it goes with
   * the session. */
  probeFonts(font: string): VertAliasProbe | null;
  /** `font` with each family that has usable twins led by its `on` twins. */
  paintFont(font: string): string;
  /** Re-read the FontFaceSet now (before a paint). A probe reads it once per
   * synchronous unit of work. */
  refresh(): void;
  /** Delete this session's faces. The session then selects nothing. */
  release(): void;
}

const SIZE = /(^|\s)\d*\.?\d+(?:px|pt|pc|in|cm|mm|q|em|rem|%)(?:\/[^\s]+)?\s/i;
const FAMILY_KEY_MEMO_LIMIT = 256;
const RESULT_LIMIT = 4096;
const DESCRIPTORS = ['style', 'weight', 'stretch', 'unicodeRange', 'status'] as const;
/** Identity of a face in a set signature; nothing is kept for a face. */
const faceIds = new WeakMap<FontFace, number>();
let faceSerial = 0;

export function createVertAliasSession(set: FontFaceSet): VertAliasSession {
  const token = randomToken();
  /** Authored family key → its twin families. */
  const families = new Map<string, TwinFamily>();
  const byPrivateName = new Map<string, TwinFamily>();
  const owners = new Map<FontFace, TwinFamily>();
  /** Embedded face → its twins (none for a face without the feature). */
  const seen = new Map<FontFace, readonly FontFace[]>();
  const keys = new Map<string, string>();
  const results = new Map<string, boolean>();
  let signature = '';
  /** The set was read in the current synchronous unit of work. */
  let fresh = false;
  let released = false;

  const familyKey = (family: string): string => {
    let key = keys.get(family);
    if (key === undefined) {
      key = (parseFamilyList(family)?.[0]?.name ?? family).trim().toLocaleLowerCase('en-US');
      if (keys.size >= FAMILY_KEY_MEMO_LIMIT) keys.clear();
      keys.set(family, key);
    }
    return key;
  };
  const drop = (family: TwinFamily, faces: readonly FontFace[]): void => {
    for (const face of faces) {
      owners.delete(face);
      const index = family.faces.indexOf(face);
      if (index >= 0) family.faces.splice(index, 1);
      try { set.delete(face); } catch { /* a set without delete() */ }
    }
    family.intact = false;
    fresh = false;
  };

  /** Read the set once: a private family is usable while it holds exactly
   * its own faces, all loaded. The probe's results are kept only while the
   * set holds the same faces under the same names. */
  const scan = (): void => {
    const present = new Map<TwinFamily, number>();
    const polluted = new Set<TwinFamily>();
    const members: string[] = [];
    for (const face of set) {
      const key = familyKey(face.family);
      const named = byPrivateName.get(key);
      const owner = owners.get(face);
      // A page face under a private name, or a twin someone renamed.
      if (named && named !== owner) polluted.add(named);
      if (owner && owner === named) present.set(owner, (present.get(owner) ?? 0) + 1);
      // Any face may take part in what a shorthand paints (a family ahead
      // of this session's in the list); the matching descriptors are read
      // for the faces of this session's own families.
      let id = faceIds.get(face);
      if (id === undefined) faceIds.set(face, id = ++faceSerial);
      members.push(named || owner || families.has(key)
        ? `${id}:${key}:${DESCRIPTORS.map((name) => face[name]).join(':')}`
        : `${id}:${key}`);
    }
    const current = members.join('|');
    if (current !== signature) {
      signature = current;
      results.clear();
    }
    for (const family of families.values()) {
      family.intact = family.faces.length > 0 && !polluted.has(family)
        && present.get(family) === family.faces.length
        && family.faces.every((face) => face.status === 'loaded');
    }
  };

  /**
   * {@link scan}, at most once per synchronous unit of work. No page code
   * runs inside one (a layout slice, a page paint), so the set cannot change
   * there, and a probe answered from `results` reads no face at all: one
   * scan serves every glyph of the unit. The next unit reads the set again.
   * (Measured before this, Firefox 157: 4,000 cached probes against a set of
   * 512 unrelated faces took 1.0-1.3 s; they now share one scan.)
   *
   * What the check covers: a page face that happens to sit under a private
   * name, and a twin that left the set. A page that registers faces under
   * this document's embedded family name or under the private names on
   * purpose is misconfigured, and is outside what the library defends
   * against: such a face can make the pixel proof accept a twin for text the
   * page's face would paint, or make a retained page repaint without its
   * twins.
   */
  const read = (): void => {
    if (fresh) return;
    scan();
    fresh = true;
    queueMicrotask(() => { fresh = false; });
  };

  const led = (font: string, lead: 'quotedOff' | 'quotedOn'): string => {
    const size = SIZE.exec(font);
    const entries = size ? parseFamilyList(font.slice(size.index + size[0].length)) : null;
    if (!size || !entries) return font;
    const out: string[] = [];
    for (const entry of entries) {
      const family = entry.generic ? undefined : families.get(entry.name.trim().toLocaleLowerCase('en-US'));
      if (family?.intact) out.push(family[lead]);
      out.push(entry.text);
    }
    return out.length === entries.length ? font : font.slice(0, size.index + size[0].length) + out.join(', ');
  };

  return {
    add(original, bytes, descriptors) {
      if (released || seen.has(original)) return;
      seen.set(original, []);
      if (!fontHasVertFeature(bytes)) return;
      const key = familyKey(original.family);
      let family = families.get(key);
      if (!family) {
        const stem = `ooxml-vert-${token}-${families.size + 1}`;
        family = {
          off: `${stem}-off`, on: `${stem}-on`,
          quotedOff: quoteCssFontFamily(`${stem}-off`), quotedOn: quoteCssFontFamily(`${stem}-on`),
          faces: [], intact: false,
        };
        families.set(key, family);
        byPrivateName.set(family.off, family);
        byPrivateName.set(family.on, family);
      }
      const twins: FontFace[] = [];
      try {
        // One standalone copy for both: `bytes` may view a larger buffer.
        const copy = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
        twins.push(
          new FontFace(family.off, copy, { ...descriptors }),
          new FontFace(family.on, copy, { ...descriptors, featureSettings: VERT_ON }),
        );
        for (const twin of twins) {
          set.add(twin);
          owners.set(twin, family);
          family.faces.push(twin);
        }
        fresh = false;
        seen.set(original, twins);
      } catch {
        drop(family, twins);
      }
    },
    async ready(loaded) {
      const usable = new Set(loaded);
      for (const [original, twins] of seen) {
        const family = twins[0] && owners.get(twins[0]);
        if (family && !usable.has(original)) drop(family, twins);
      }
      const pending = [...owners.keys()];
      if (pending.length === 0) return;
      await withFontCeiling(Promise.allSettled(pending.map((face) => Promise.resolve().then(() => face.load()))));
      // A family with a twin that did not load is not used at all.
      for (const family of new Set(owners.values())) {
        if (family.faces.some((face) => face.status !== 'loaded')) drop(family, [...family.faces]);
      }
      if (!released) {
        fresh = false;
        read();
      }
    },
    probeFonts(font) {
      if (released || owners.size === 0) return null;
      read();
      const on = led(font, 'quotedOn');
      if (on === font) return null;
      if (results.size >= RESULT_LIMIT) results.clear();
      return { off: led(font, 'quotedOff'), on, results };
    },
    paintFont(font) {
      return released || owners.size === 0 ? font : led(font, 'quotedOn');
    },
    refresh() {
      if (released || owners.size === 0) return;
      fresh = false;
      read();
    },
    release() {
      if (released) return;
      released = true;
      for (const family of families.values()) drop(family, [...family.faces]);
      families.clear();
      byPrivateName.clear();
      seen.clear();
      keys.clear();
      results.clear();
    },
  };
}

// ---- canvas binding ---------------------------------------------------------
// A session reaches the `vert` probe and paint through the canvas they work
// on: the document's measuring canvas for its lifetime, and a page's paint
// surface for the duration of that paint.

const bound = new WeakMap<object, VertAliasSession>();

/** Select `session` for text on `canvas`; returns a function restoring the
 * previous binding. The session re-reads the FontFaceSet. */
export function bindVertAliasSession(canvas: object, session: VertAliasSession): () => void {
  const previous = bound.get(canvas);
  bound.set(canvas, session);
  session.refresh();
  return () => {
    if (previous) bound.set(canvas, previous);
    else bound.delete(canvas);
  };
}

/** The session bound to `canvas`, if any. */
export function vertAliasSessionOf(canvas: object | null | undefined): VertAliasSession | undefined {
  return canvas ? bound.get(canvas) : undefined;
}

// ---- paint scope ------------------------------------------------------------
// A vertical draw that selected aliases (`withVertFeature`) may assign a
// shorthand inside its callback (retained paint at a reference em,
// reference-advances.ts drawTextAtReference); that assignment keeps the
// draw's alias selection through this scope.

const scopes = new WeakMap<object, VertAliasSession>();

/** Mark `ctx` as drawing with the aliases of `session`; returns the outer scope. */
export function enterVertFeatureScope(ctx: object, session: VertAliasSession): VertAliasSession | undefined {
  const previous = scopes.get(ctx);
  scopes.set(ctx, session);
  return previous;
}

/** Restore the scope {@link enterVertFeatureScope} returned. */
export function exitVertFeatureScope(ctx: object, previous: VertAliasSession | undefined): void {
  if (previous) scopes.set(ctx, previous);
  else scopes.delete(ctx);
}

/** `font` as a draw on `ctx` inside a vert feature scope selects it. */
export function vertFeatureScopedFont(ctx: object, font: string): string {
  const session = scopes.get(ctx);
  return session ? session.paintFont(font) : font;
}
