/**
 * OpenType `vert` through `FontFace` aliases for faces the library registers.
 *
 * HTML canvas text preparation applies only `font`, `direction`,
 * `font-kerning`, `font-stretch`, `font-variant-caps`, `letter-spacing`,
 * `word-spacing` and `text-rendering` to canvas text, so the element
 * `font-feature-settings` route in `text/vertical-vert-feature.ts` is a
 * Chromium-only behaviour (Firefox declines it, Mozilla bug 2024179). The
 * standard route is the `FontFace` `featureSettings` descriptor (CSS Fonts 4
 * §4.7): a second face from the same source, with `"vert" 1`, registered
 * under a private family that a vertical draw puts before the real one.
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
 * So only faces the library itself constructs (embedded fonts, font-source
 * bytes and URLs) are aliased, through {@link createLibraryFontFace}, and only
 * in a realm that enables it ({@link prepareVertFeatureAliases}; DOCX enables
 * it on the main thread for documents with vertical layout). Every other face
 * keeps the element route, which is why DOCX vertical layout still leaves the
 * worker (`packages/docx/src/vertical-render-capability.ts`). Where the
 * element route applies (Chromium), the alias selects the same `vert` glyph
 * from the same font data, so its output is unchanged; on Chromium before 140
 * the element route alone still selects it.
 *
 * A family is aliased only when every face the set holds under that family
 * is a library face: CSS font matching chooses weight and style among all
 * faces of a family before `unicode-range`, so an alias family missing a
 * face could match another weight or synthesize a style the real family
 * would not. A face's alias registers once its original has loaded, and a
 * family is used only while every loaded original has a loaded alias, so the
 * alias never trades a loaded glyph for a pending one.
 */
import { parseFamilyList, quoteCssFontFamily } from '../internal/css-font-family.js';
import { withFontCeiling } from './font-registry.js';

type FaceSource = string | BufferSource;

interface LibraryFaceRecord {
  /** The source the face was built from (bytes or a CSS `url()`). */
  readonly source: FaceSource;
  readonly descriptors: FontFaceDescriptors;
}

const libraryFaces = new WeakMap<FontFace, LibraryFaceRecord>();
const aliasFaces = new WeakSet<FontFace>();

/**
 * Build a `FontFace` the library registers, remembering its source and
 * descriptors so a `vert` alias can be built from the same data. The record
 * lives as long as the face (a byte source stays referenced with it).
 */
export function createLibraryFontFace(
  family: string,
  source: FaceSource,
  descriptors: FontFaceDescriptors = {},
): FontFace {
  const face = new FontFace(family, source, descriptors);
  libraryFaces.set(face, { source, descriptors: { ...descriptors } });
  return face;
}

interface AliasEntry {
  readonly original: FontFace;
  alias: FontFace | null;
}

interface SetState {
  holders: number;
  readonly entries: Map<FontFace, AliasEntry>;
  /** Lower-cased family → its alias family, for families currently usable. */
  active: Map<string, string>;
  dirty: boolean;
  size: number;
  readonly fonts: Map<string, string>;
  readonly onChange: () => void;
}

const states = new WeakMap<FontFaceSet, SetState>();
const FONT_MEMO_LIMIT = 1024;

const familyKey = (family: string): string =>
  (parseFamilyList(family)?.[0]?.name ?? family).trim().toLocaleLowerCase('en-US');

function aliasFamilyFor(family: string): string {
  return `ooxml-vert-feature ${familyKey(family)}`;
}

function buildAlias(set: FontFaceSet, entry: AliasEntry): void {
  const record = libraryFaces.get(entry.original);
  if (!record || entry.alias) return;
  try {
    const alias = new FontFace(aliasFamilyFor(entry.original.family), record.source, {
      ...record.descriptors,
      featureSettings: '"vert" 1',
    });
    aliasFaces.add(alias);
    set.add(alias);
    entry.alias = alias;
    alias.load().catch(() => undefined);
  } catch {
    entry.alias = null;
  }
}

/** Rebuild the usable families from the set's current faces. */
function refresh(set: FontFaceSet, state: SetState): void {
  state.dirty = false;
  const byFamily = new Map<string, FontFace[]>();
  for (const face of set) {
    if (aliasFaces.has(face)) continue;
    const key = familyKey(face.family);
    const faces = byFamily.get(key);
    if (faces) faces.push(face);
    else byFamily.set(key, [face]);
  }
  // Originals that left the set take their aliases with them.
  for (const [original, entry] of state.entries) {
    if (set.has(original)) continue;
    if (entry.alias) set.delete(entry.alias);
    state.entries.delete(original);
  }
  const active = new Map<string, string>();
  for (const [key, faces] of byFamily) {
    if (!faces.every((face) => libraryFaces.has(face))) continue;
    let usable = false;
    let complete = true;
    for (const face of faces) {
      let entry = state.entries.get(face);
      if (!entry) {
        entry = { original: face, alias: null };
        state.entries.set(face, entry);
      }
      if (face.status !== 'loaded') continue;
      buildAlias(set, entry);
      if (entry.alias?.status === 'loaded') usable = true;
      else complete = false;
    }
    if (usable && complete) active.set(key, aliasFamilyFor(key));
  }
  state.active = active;
  state.size = set.size;
  state.fonts.clear();
}

export interface VertFeatureAliases {
  /** Drop this holder; the last one removes every alias from the set. */
  release(): void;
}

/**
 * Enable `vert` aliases in `set` for this holder and wait until the aliases
 * of the library faces loaded so far are usable. Faces loaded later get
 * their aliases when the set reports the load.
 */
export async function prepareVertFeatureAliases(set: FontFaceSet | null): Promise<VertFeatureAliases> {
  if (!set || typeof FontFace === 'undefined') return { release() {} };
  let state = states.get(set);
  if (!state) {
    const created: SetState = {
      holders: 0,
      entries: new Map(),
      active: new Map(),
      dirty: true,
      size: -1,
      fonts: new Map(),
      onChange: () => { created.dirty = true; },
    };
    state = created;
    states.set(set, state);
    set.addEventListener?.('loadingdone', state.onChange);
    set.addEventListener?.('loadingerror', state.onChange);
  }
  state.holders += 1;
  const owned = state;
  refresh(set, owned);
  const pending = [...owned.entries.values()].flatMap((entry) => entry.alias ? [entry.alias.loaded] : []);
  await withFontCeiling(Promise.allSettled(pending));
  owned.dirty = true;
  let released = false;
  return {
    release() {
      if (released) return;
      released = true;
      owned.holders -= 1;
      if (owned.holders > 0) return;
      for (const entry of owned.entries.values()) if (entry.alias) set.delete(entry.alias);
      set.removeEventListener?.('loadingdone', owned.onChange);
      set.removeEventListener?.('loadingerror', owned.onChange);
      states.delete(set);
    },
  };
}

/**
 * `font` (a canvas font shorthand) with each aliased family preceded by its
 * `vert` alias, or `font` itself when `set` has no usable alias. A gap in the
 * alias (a code point outside its faces) falls to the real family next.
 */
export function vertFeatureFont(font: string, set: FontFaceSet | null | undefined): string {
  const state = set ? states.get(set) : undefined;
  if (!set || !state) return font;
  // A face added or deleted without a load event still changes the size.
  if (state.dirty || state.size !== set.size) refresh(set, state);
  if (state.active.size === 0) return font;
  const memo = state.fonts.get(font);
  if (memo !== undefined) return memo;
  let result = font;
  const size = /(^|\s)\d*\.?\d+(?:px|pt|pc|in|cm|mm|q|em|rem|%)(?:\/[^\s]+)?\s/i.exec(font);
  if (size) {
    const head = font.slice(0, size.index + size[0].length);
    const entries = parseFamilyList(font.slice(head.length));
    if (entries) {
      const out: string[] = [];
      for (const entry of entries) {
        const alias = entry.generic ? undefined : state.active.get(entry.name.trim().toLocaleLowerCase('en-US'));
        if (alias !== undefined) out.push(quoteCssFontFamily(alias));
        out.push(entry.text);
      }
      if (out.length !== entries.length) result = head + out.join(', ');
    }
  }
  if (state.fonts.size >= FONT_MEMO_LIMIT) state.fonts.clear();
  state.fonts.set(font, result);
  return result;
}
