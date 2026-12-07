/**
 * OpenType `vert` through `FontFace` aliases for embedded faces.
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
 *   Firefox 157 in every realm; `measureText` advances are unchanged;
 * - `local()`: Chromium matches only the full name (name ID 4) or the
 *   PostScript name (ID 6), as CSS Fonts 4 §4.3 specifies, never a family
 *   name, so a face the document names by family (installed fonts), a generic
 *   family and per-glyph system fallback cannot be aliased. The library knows
 *   neither name, and Local Font Access is main-thread only and prompts;
 * - WebKit 27.2 applies neither this descriptor nor the element route;
 * - Chromium before 140 accepts the descriptor without applying it.
 *
 * Scope (library policy):
 *
 * - Only embedded faces are aliased, and only those a vertical DOCX document
 *   registers on the main thread, through {@link recordVertAliasSource}:
 *   their bytes are the one snapshot both registrations are built from, kept
 *   only while the face lives (bounded by the embedded-font resource
 *   ceilings). Font-source faces are not aliased: a face registered from a
 *   URL has no byte snapshot, and a second fetch could load other bytes.
 * - The alias is used only where the element route does not apply
 *   (`vertical-vert-feature.ts` decides that once per document), so Chromium
 *   keeps exactly the element route.
 * - A family is aliased only while the alias reproduces it exactly: every
 *   face the set holds under that family name is a recorded original, loaded,
 *   with a loaded alias. CSS font matching chooses weight and style among all
 *   faces of a family before `unicode-range`, so a partial alias family could
 *   match another face or synthesize a style the real family would not.
 * - Alias family names carry a per-realm random token and are checked
 *   against every face in the set, so a host `@font-face` cannot supply part
 *   of an alias family.
 */
import { addFaceMembershipListener, withFontCeiling } from './font-registry.js';
import { parseFamilyList, quoteCssFontFamily } from '../internal/css-font-family.js';

interface AliasSource {
  readonly bytes: ArrayBuffer;
  readonly descriptors: FontFaceDescriptors;
}

const sources = new WeakMap<FontFace, AliasSource>();

/**
 * Keep `bytes` (a standalone copy of the data `face` was built from) so a
 * `vert` alias of `face` can be built from the same data. Only a caller that
 * lays out vertical text records a face.
 */
export function recordVertAliasSource(
  face: FontFace,
  bytes: () => ArrayBuffer,
  descriptors: FontFaceDescriptors,
): void {
  if (!sources.has(face)) sources.set(face, { bytes: bytes(), descriptors: { ...descriptors } });
}

interface AliasEntry {
  readonly original: FontFace;
  readonly alias: FontFace;
  readonly key: string;
  holders: number;
}

interface ActiveFamily {
  readonly family: string;
  readonly quoted: string;
  readonly entries: readonly AliasEntry[];
}

interface SetState {
  readonly entries: Map<FontFace, AliasEntry>;
  /** Real family key → its private alias family. */
  readonly names: Map<string, string>;
  /** Real family key → the alias family that reproduces it exactly. */
  active: Map<string, ActiveFamily>;
  dirty: boolean;
  readonly fonts: Map<string, string>;
  readonly onChange: () => void;
}

const states = new WeakMap<FontFaceSet, SetState>();
const FONT_MEMO_LIMIT = 1024;
const aliasFaces = new WeakSet<FontFace>();
let aliasSerial = 0;
const realmToken = (() => {
  const bytes = new Uint8Array(6);
  if (typeof crypto !== 'undefined' && typeof crypto.getRandomValues === 'function') crypto.getRandomValues(bytes);
  else for (let i = 0; i < bytes.length; i += 1) bytes[i] = Math.floor(Math.random() * 256);
  return Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');
})();

const familyKey = (family: string): string =>
  (parseFamilyList(family)?.[0]?.name ?? family).trim().toLocaleLowerCase('en-US');

function allocateName(set: FontFaceSet): string {
  const taken = new Set<string>();
  for (const face of set) taken.add(familyKey(face.family));
  let name: string;
  do name = `ooxml-vert-${realmToken}-${++aliasSerial}`;
  while (taken.has(name));
  return name;
}

function removeEntry(set: FontFaceSet, state: SetState, entry: AliasEntry): void {
  state.entries.delete(entry.original);
  try { set.delete(entry.alias); } catch { /* a set without delete() */ }
  state.dirty = true;
}

// Registry faces joining or leaving a set (font-registry.ts) invalidate its
// lookups; an original leaving (its last holder released it) takes its alias
// with it at once, whatever other document still holds aliases there.
addFaceMembershipListener((face, set, change) => {
  const state = states.get(set);
  if (state) state.dirty = true;
  if (change === 'added') return;
  sources.delete(face);
  const entry = state?.entries.get(face);
  if (state && entry) removeEntry(set, state, entry);
});

/** Rebuild the families whose alias reproduces them exactly. */
function refresh(set: FontFaceSet, state: SetState): void {
  for (const entry of [...state.entries.values()]) {
    if (!set.has(entry.original)) removeEntry(set, state, entry);
  }
  state.dirty = false;
  state.fonts.clear();
  const candidates = new Set([...state.entries.values()].map((entry) => entry.key));
  const realByAlias = new Map([...state.names].map(([real, alias]) => [alias, real]));
  const members = new Map<string, FontFace[]>();
  const blocked = new Set<string>();
  for (const face of set) {
    if (aliasFaces.has(face)) continue;
    const key = familyKey(face.family);
    // A foreign face under an alias name would join that alias family.
    const shadowed = realByAlias.get(key);
    if (shadowed !== undefined) blocked.add(shadowed);
    if (!candidates.has(key)) continue;
    const list = members.get(key);
    if (list) list.push(face);
    else members.set(key, [face]);
  }
  const active = new Map<string, ActiveFamily>();
  for (const [key, faces] of members) {
    if (blocked.has(key)) continue;
    const entries: AliasEntry[] = [];
    const exact = faces.every((face) => {
      const entry = state.entries.get(face);
      if (!entry || face.status !== 'loaded' || entry.alias.status !== 'loaded' || !set.has(entry.alias)) return false;
      entries.push(entry);
      return true;
    });
    const family = state.names.get(key)!;
    if (exact) active.set(key, { family, quoted: quoteCssFontFamily(family), entries });
  }
  state.active = active;
}

export interface VertFeatureAliases {
  /** Drop this holder; aliases no other holder needs leave the set. */
  release(): void;
}

/**
 * Register `vert` aliases in `set` for the recorded `faces` of one vertical
 * document and wait until they are usable. Faces without a recorded source,
 * or not loaded, get none, and their whole family then stays unaliased.
 */
export async function prepareVertFeatureAliases(
  set: FontFaceSet | null,
  faces: readonly FontFace[],
): Promise<VertFeatureAliases> {
  const none: VertFeatureAliases = { release() {} };
  if (!set || typeof FontFace === 'undefined') return none;
  let state = states.get(set);
  if (!state) {
    const created: SetState = {
      entries: new Map(),
      names: new Map(),
      active: new Map(),
      dirty: true,
      fonts: new Map(),
      onChange: () => { created.dirty = true; },
    };
    state = created;
    states.set(set, state);
    set.addEventListener?.('loading', state.onChange);
    set.addEventListener?.('loadingdone', state.onChange);
    set.addEventListener?.('loadingerror', state.onChange);
  }
  const owned = state;
  const held: AliasEntry[] = [];
  for (const face of new Set(faces)) {
    const source = sources.get(face);
    if (!source || face.status !== 'loaded' || !set.has(face)) continue;
    let entry = owned.entries.get(face);
    if (!entry) {
      const key = familyKey(face.family);
      let name = owned.names.get(key);
      if (!name) {
        name = allocateName(set);
        owned.names.set(key, name);
      }
      try {
        const alias = new FontFace(name, source.bytes, { ...source.descriptors, featureSettings: '"vert" 1' });
        aliasFaces.add(alias);
        set.add(alias);
        entry = { original: face, alias, key, holders: 0 };
        owned.entries.set(face, entry);
      } catch {
        continue;
      }
    }
    entry.holders += 1;
    held.push(entry);
  }
  owned.dirty = true;
  if (held.length === 0) return none;
  await withFontCeiling(Promise.allSettled(held.map((entry) => entry.alias.load())));
  owned.dirty = true;
  let released = false;
  return {
    release() {
      if (released) return;
      released = true;
      for (const entry of held) {
        entry.holders -= 1;
        if (entry.holders <= 0 && owned.entries.get(entry.original) === entry) removeEntry(set, owned, entry);
      }
    },
  };
}

/**
 * `font` (a canvas font shorthand) with each exactly aliased family preceded
 * by its `vert` alias, or `font` itself when `set` has none. A code point
 * outside the alias faces falls to the real family next.
 */
export function vertFeatureFont(font: string, set: FontFaceSet | null | undefined): string {
  const state = set ? states.get(set) : undefined;
  if (!set || !state || state.entries.size === 0) return font;
  if (state.dirty) refresh(set, state);
  if (state.active.size === 0) return font;
  let result = state.fonts.get(font);
  if (result === undefined) {
    result = font;
    const size = /(^|\s)\d*\.?\d+(?:px|pt|pc|in|cm|mm|q|em|rem|%)(?:\/[^\s]+)?\s/i.exec(font);
    const entries = size ? parseFamilyList(font.slice(size.index + size[0].length)) : null;
    if (size && entries) {
      const out: string[] = [];
      for (const entry of entries) {
        const alias = entry.generic ? undefined : state.active.get(entry.name.trim().toLocaleLowerCase('en-US'));
        if (alias !== undefined) out.push(alias.quoted);
        out.push(entry.text);
      }
      if (out.length !== entries.length) result = font.slice(0, size.index + size[0].length) + out.join(', ');
    }
    if (state.fonts.size >= FONT_MEMO_LIMIT) state.fonts.clear();
    state.fonts.set(font, result);
  }
  if (result !== font) {
    // Library faces report membership through the registry and loads through
    // the set's events. A face the host deletes reports neither, so the alias
    // families this shorthand selects are checked here. A host face added
    // already loaded under an aliased family reports nothing either; it is
    // seen at the next load event or preparation.
    for (const alias of state.active.values()) {
      if (!result.includes(alias.quoted)) continue;
      if (alias.entries.some((entry) => !set.has(entry.original) || !set.has(entry.alias))) {
        state.dirty = true;
        return vertFeatureFont(font, set);
      }
    }
  }
  return result;
}

// ---- paint scope ----------------------------------------------------------
// A vertical draw that selected aliases (`withVertFeature`) may assign a
// shorthand inside its callback (retained paint at a reference em,
// reference-advances.ts drawTextAtReference); that assignment keeps the
// draw's alias selection through this scope.

const scopes = new WeakMap<object, FontFaceSet>();

/** Mark `ctx` as drawing with the aliases of `set`; returns the outer scope. */
export function enterVertFeatureScope(ctx: object, set: FontFaceSet): FontFaceSet | undefined {
  const previous = scopes.get(ctx);
  scopes.set(ctx, set);
  return previous;
}

/** Restore the scope {@link enterVertFeatureScope} returned. */
export function exitVertFeatureScope(ctx: object, previous: FontFaceSet | undefined): void {
  if (previous) scopes.set(ctx, previous);
  else scopes.delete(ctx);
}

/** `font` as a draw on `ctx` inside a vert feature scope selects it. */
export function vertFeatureScopedFont(ctx: object, font: string): string {
  const set = scopes.get(ctx);
  return set ? vertFeatureFont(font, set) : font;
}
