import { retainFace, releaseFaces, withFontCeiling } from './font-registry.js';
import type { CanvasFontBoxProbeContext } from './canvas-font-box.js';
import { parseFamilyList, quoteCssFontFamily } from '../internal/css-font-family.js';

// ── Route sentinels ─────────────────────────────────────────────────────────
//
// A CSS family list names faces by family, and a family that is not installed
// is skipped silently. Neither which entry Canvas uses as the first available
// face nor which face draws a given cluster is observable by name. Two
// generated registrations make both observable. Each maps every Unicode scalar
// (cmap format 13: many-to-one ranges, the format of a last-resort font) to one
// glyph, and they differ only in their advance and font box:
//
//   sentinel A: advance 0.50 em, box 0.70 / 0.20 em, ink 8 em up / 3 em down
//   sentinel B: advance 0.75 em, box 0.60 / 0.30 em, ink 9 em up / 4 em down
//
// A sentinel glyph therefore makes the cluster's ink box at least 11 em tall
// wherever it is placed, unless the cluster's own ink is that tall already
// (then ownership is not claimed).
//
// Appending a sentinel to a family-list prefix ends font fallback there: every
// cluster the prefix cannot draw is drawn by the sentinel, never by a later
// family or a system fallback face.
//
// - First available family: `family, A` and `family, B` report the same Canvas
//   font box exactly when the family resolves to a face (the box is that
//   face's); otherwise they report the two sentinel boxes. The first available
//   family of a list is its first family whose boxes agree.
// - Ownership: the families before the first available one resolve to no
//   face, so a cluster is drawn by that family in both `family, A` and
//   `family, B`, or (partly) by a sentinel in each. Equal advance and ink extents therefore prove that no
//   sentinel glyph, i.e. no face after that family, drew any part of it; any
//   sentinel glyph changes the advance or the ink box. This holds only for a
//   cluster the engine routes through the family list at all, which a
//   sentinel-only control establishes first (nativeRouteClusterOwned).
//   Families before the first available one are system families that matched
//   nothing: callers decline a route when one of them is a registered
//   FontFace (a unicode-range resource can draw some clusters without being
//   the first available face).
// - Blanks: an engine may paint a character without a glyph of any face, as
//   Chrome 159 does U+3000 (one em, whatever the font) and Firefox the bidi
//   controls. The control pair is then equal and has no ink (paintsNoGlyph).
//   Such a cluster tells nothing about the faces of its text, so it belongs to
//   the first available one, as CSS sizes a line without glyphs. An equal
//   control with ink is another face's glyph, chosen past the list.
//
// This proves which faces of the list draw a cluster without a coverage table,
// a family-name guess or size-adjust (WebKit keeps ink extents under
// size-adjust, so the size-adjust oracle of local-line-metrics declines there).
// Both registrations validate themselves before use; an engine that cannot
// load or measure them declines.

export const SENTINELS = [
  { family: '__ooxml_route_sentinel_a_6d2e91__', advance: 512, ascent: 716, descent: 204, inkUp: 8192, inkDown: 3072 },
  { family: '__ooxml_route_sentinel_b_6d2e91__', advance: 768, ascent: 614, descent: 307, inkUp: 9216, inkDown: 4096 },
] as const;
/** Equal to the probe size, so every sentinel metric is a whole pixel. */
export const SENTINEL_UPM = 1024;
export const SENTINEL_FAMILIES = SENTINELS.map((sentinel) => sentinel.family);
/** One size for every probe, which is also the half-size strut: engines cache
 * font lookups per size, so the listed families are resolved at two sizes in
 * all. */
export const PROBE_EM = 1024;

/**
 * Minimal TrueType face: .notdef plus one box glyph that every scalar maps to.
 *
 * With `vertAdvance`, a third glyph (the same box, that advance) and a GSUB
 * table whose only feature, `vert` (DFLT script), substitutes it for the box
 * glyph: the advance then reports whether a route applied `vert`
 * (vert-feature-aliases.ts).
 */
export function sentinelFontBytes(
  advance: number, ascent: number, descent: number, inkUp: number, inkDown: number, name: string,
  vertAdvance?: number,
): Uint8Array {
  const u16 = (value: number) => [(value >> 8) & 255, value & 255];
  const i16 = (value: number) => u16(value & 0xffff);
  const u32 = (value: number) => [(value >>> 24) & 255, (value >>> 16) & 255, (value >>> 8) & 255, value & 255];
  const zeros = (count: number) => new Array<number>(count).fill(0);
  const inkTop = inkUp;
  const glyph = [...i16(1), ...i16(0), ...i16(-inkDown), ...i16(advance), ...i16(inkTop), ...u16(3), ...u16(0), 1, 1, 1, 1];
  const points = [[0, -inkDown], [advance, -inkDown], [advance, inkTop], [0, inkTop]];
  const xs: number[] = [];
  const ys: number[] = [];
  let previousX = 0;
  let previousY = 0;
  for (const [x, y] of points) {
    xs.push(...i16(x! - previousX));
    ys.push(...i16(y! - previousY));
    previousX = x!;
    previousY = y!;
  }
  glyph.push(...xs, ...ys);
  while (glyph.length % 4) glyph.push(0);
  const nameRecords: number[] = [];
  const nameStorage: number[] = [];
  for (const [id, value] of [[1, name], [2, 'Regular'], [4, name], [6, name]] as const) {
    const bytes = [...value].flatMap((character) => u16(character.charCodeAt(0)));
    nameRecords.push(...u16(3), ...u16(1), ...u16(0x409), ...u16(id), ...u16(bytes.length), ...u16(nameStorage.length));
    nameStorage.push(...bytes);
  }
  // Surrogate code points are not scalars; every other value maps to glyph 1.
  const groups = [[0x0000, 0xd7ff], [0xe000, 0x10ffff]] as const;
  const cmap13 = [...u16(13), ...u16(0), ...u32(16 + 12 * groups.length), ...u32(0), ...u32(groups.length)];
  for (const [start, end] of groups) cmap13.push(...u32(start), ...u32(end), ...u32(1));
  const vert = vertAdvance !== undefined;
  const glyphCount = vert ? 3 : 2;
  const tables: Record<string, number[]> = {
    'OS/2': [
      ...u16(4), ...i16(advance), ...u16(400), ...u16(5), ...u16(0), ...zeros(16),
      ...i16(50), ...i16(250), ...i16(0), ...zeros(10), ...zeros(16), 0x4f, 0x4f, 0x58, 0x4d,
      ...u16(0x00c0), ...u16(0x20), ...u16(0xffff),
      ...i16(ascent), ...i16(-descent), ...i16(0), ...u16(ascent), ...u16(descent),
      ...u32(1), ...u32(0), ...i16(inkTop), ...i16(inkTop), ...u16(0), ...u16(0x20), ...u16(1),
    ],
    cmap: [...u16(0), ...u16(1), ...u16(3), ...u16(10), ...u32(12), ...cmap13],
    glyf: vert ? [...glyph, ...glyph] : glyph,
    head: [
      ...u32(0x00010000), ...u32(0x00010000), ...u32(0), ...u32(0x5f0f3cf5), ...u16(0x000b),
      ...u16(SENTINEL_UPM), ...zeros(16), ...i16(0), ...i16(-inkDown), ...i16(advance), ...i16(inkTop),
      ...u16(0), ...u16(8), ...i16(2), ...i16(0), ...i16(0),
    ],
    hhea: [
      ...u32(0x00010000), ...i16(ascent), ...i16(-descent), ...i16(0), ...u16(Math.max(advance, vertAdvance ?? 0)),
      ...i16(0), ...i16(0), ...i16(advance), ...i16(1), ...i16(0), ...i16(0), ...zeros(8), ...i16(0), ...u16(glyphCount),
    ],
    hmtx: [...u16(advance), ...i16(0), ...u16(advance), ...i16(0), ...(vert ? [...u16(vertAdvance!), ...i16(0)] : [])],
    loca: [...u16(0), ...u16(0), ...u16(glyph.length / 2), ...(vert ? u16(glyph.length) : [])],
    maxp: [...u32(0x00010000), ...u16(glyphCount), ...u16(4), ...u16(1), ...zeros(4), ...u16(2), ...zeros(16)],
    name: [...u16(0), ...u16(4), ...u16(6 + nameRecords.length), ...nameRecords, ...nameStorage],
    post: [...u32(0x00030000), ...zeros(4), ...i16(-100), ...i16(50), ...zeros(20)],
  };
  if (vert) {
    tables.GSUB = [
      // Header: ScriptList at 10, FeatureList at 30, LookupList at 44.
      ...u16(1), ...u16(0), ...u16(10), ...u16(30), ...u16(44),
      // ScriptList: DFLT, whose default LangSys lists feature 0.
      ...u16(1), 0x44, 0x46, 0x4c, 0x54, ...u16(8), ...u16(4), ...u16(0),
      ...u16(0), ...u16(0xffff), ...u16(1), ...u16(0),
      // FeatureList: `vert` with lookup 0.
      ...u16(1), 0x76, 0x65, 0x72, 0x74, ...u16(8), ...u16(0), ...u16(1), ...u16(0),
      // LookupList: one single substitution (format 1, delta +1) of glyph 1.
      ...u16(1), ...u16(4), ...u16(1), ...u16(0), ...u16(1), ...u16(8),
      ...u16(1), ...u16(6), ...i16(1), ...u16(1), ...u16(1), ...u16(1),
    ];
  }
  const tags = Object.keys(tables).sort();
  let selector = 0;
  while ((1 << (selector + 1)) <= tags.length) selector += 1;
  const searchRange = (1 << selector) * 16;
  const checksum = (bytes: ArrayLike<number>) => {
    let sum = 0;
    for (let index = 0; index < bytes.length; index += 4) {
      sum = (sum + ((((bytes[index] ?? 0) << 24) >>> 0) + ((bytes[index + 1] ?? 0) << 16)
        + ((bytes[index + 2] ?? 0) << 8) + (bytes[index + 3] ?? 0))) >>> 0;
    }
    return sum;
  };
  const directory: number[] = [];
  const body: number[] = [];
  let offset = 12 + 16 * tags.length;
  let headOffset = 0;
  for (const tag of tags) {
    const data = tables[tag]!;
    if (tag === 'head') headOffset = offset;
    directory.push(...[...tag].map((character) => character.charCodeAt(0)),
      ...u32(checksum(data)), ...u32(offset), ...u32(data.length));
    body.push(...data);
    while (body.length % 4) body.push(0);
    offset = 12 + 16 * tags.length + body.length;
  }
  const font = new Uint8Array([
    ...u32(0x00010000), ...u16(tags.length), ...u16(searchRange), ...u16(selector),
    ...u16(tags.length * 16 - searchRange), ...directory, ...body,
  ]);
  font.set(u32((0xb1b0afba - checksum(font)) >>> 0), headOffset + 8);
  return font;
}

/** Canvas text state that changes what measureText reports for the same font
 * (the ink box follows the baseline; spacing changes the advance). */
const PROBE_TEXT_STATE = [
  ['textBaseline', 'alphabetic'], ['textAlign', 'start'], ['direction', 'ltr'],
  ['letterSpacing', '0px'], ['wordSpacing', '0px'], ['fontKerning', 'auto'],
  ['fontStretch', 'normal'], ['fontVariantCaps', 'normal'], ['textRendering', 'auto'],
] as const;

/**
 * Run `probe` with the context's text state at the values the sentinel
 * geometry is defined for, then restore the caller's state (font included).
 * A probe on a caller-owned canvas then judges the same way whatever baseline,
 * alignment or spacing the caller left set.
 */
export function withProbeTextState<T>(context: CanvasFontBoxProbeContext, probe: () => T): T {
  // Only the text-state keys below are read or written, each guarded by `in`.
  const target: Record<string, unknown> = Object(context);
  const saved: [string, unknown][] = [];
  const previousFont = context.font;
  for (const [key, value] of PROBE_TEXT_STATE) {
    if (!(key in target) || target[key] === value) continue;
    saved.push([key, target[key]]);
    try { target[key] = value; } catch { /* read-only on this engine */ }
  }
  try {
    return probe();
  } finally {
    for (const [key, value] of saved.reverse()) {
      try { target[key] = value; } catch { /* read-only on this engine */ }
    }
    context.font = previousFont;
  }
}

export function sentinelsWork(context: CanvasFontBoxProbeContext): boolean {
  return withProbeTextState(context, () => {
    try {
      return SENTINELS.every((sentinel) => {
        context.font = `${PROBE_EM}px ${quoteCssFontFamily(sentinel.family)}`;
        const measured = context.measureText('A');
        const scale = PROBE_EM / SENTINEL_UPM;
        return Math.abs(measured.width - sentinel.advance * scale) < 0.01
          && Math.abs(measured.actualBoundingBoxAscent - sentinel.inkUp * scale) < 1
          && Math.abs(measured.fontBoundingBoxAscent - sentinel.ascent * scale) < 0.01
          && Math.abs(measured.fontBoundingBoxDescent - sentinel.descent * scale) < 0.01;
      });
    } catch {
      return false;
    }
  });
}

/** Register both sentinels in `fontSet` (refcounted). Returns the retained
 * faces for the caller's release list, or null (nothing retained) when this
 * realm cannot register or load them. Registration is not proof that a realm
 * applies them: every consumer (measurement, verification, ownership)
 * validates the sentinel geometry itself before relying on it, and declines
 * otherwise. */
export async function loadNativeRouteSentinels(fontSet: FontFaceSet | null): Promise<FontFace[] | null> {
  if (!fontSet || typeof FontFace === 'undefined') return null;
  const faces: FontFace[] = [];
  try {
    for (const sentinel of SENTINELS) {
      faces.push(retainFace(`native-route-sentinel:${sentinel.family}`, fontSet, () => {
        const face = new FontFace(sentinel.family, sentinelFontBytes(
          sentinel.advance, sentinel.ascent, sentinel.descent, sentinel.inkUp, sentinel.inkDown,
          sentinel.family.replace(/_/g, ''),
        ) as BufferSource);
        fontSet.add(face);
        return face;
      }).face);
    }
    const loaded = await withFontCeiling(Promise.all(faces.map((face) => face.load())));
    if (loaded) return faces;
  } catch { /* Unregistrable sentinels decline every native route. */ }
  releaseFaces(faces);
  return null;
}

// ── Family lists ──────────────────────────────────────────────────────────────

export { parseFamilyList, type FamilyEntry } from '../internal/css-font-family.js';

// ── Drawn text ────────────────────────────────────────────────────────────────

const DRAWN_PROBE_PX = 64;

function drawnGeometry(context: CanvasFontBoxProbeContext, font: string, text: string): readonly number[] {
  context.font = font;
  const m = context.measureText(text);
  return [m.width, m.actualBoundingBoxLeft, m.actualBoundingBoxRight,
    m.actualBoundingBoxAscent, m.actualBoundingBoxDescent];
}

/** Whether a cluster whose two controls measure alike is a blank the engine
 * paints without a glyph (see the sentinel notes above). `control` is width,
 * left, right, ascent, descent; WebKit gives a blank its advance as extent. */
export function paintsNoGlyph(control: readonly number[]): boolean {
  return control[3] === 0 && control[4] === 0;
}

/** Font box of the context's first available face. */
export function fontBox(context: CanvasFontBoxProbeContext): readonly number[] {
  const m = context.measureText('');
  return [m.fontBoundingBoxAscent, m.fontBoundingBoxDescent];
}

function sameDrawn(a: readonly number[], b: readonly number[]): boolean | undefined {
  // A partial ink box proves neither a different control nor a missing glyph.
  if (!a.every(Number.isFinite) || !b.every(Number.isFinite)) return undefined;
  return a.every((value, index) => Object.is(value, b[index]));
}

/**
 * Whether the faces of the Canvas font `font` (a CSS font shorthand whose
 * size is its first `<number>px` token, as the library writes them) draw
 * every part of `text` in this realm, rather than a system fallback face:
 * appending a sentinel to the family list ends font fallback there, so
 * `list, A` and `list, B` measure `text` alike exactly when no sentinel glyph
 * was needed. A control first shows that a sentinel alone draws `text` at
 * all. Undefined for incomplete metrics, unavailable sentinels or a font
 * that cannot be split: callers then decline whatever the
 * proof would admit. The context's font is restored.
 */
export function fontDrawsText(
  context: CanvasFontBoxProbeContext,
  font: string,
  text: string,
): boolean | undefined {
  return createFontDrawsTextProbe(context, font)(text);
}

/** Reuse only within one synchronous record, while the loaded faces are
 *  fixed. Sentinel availability is shared, but each text needs its own
 *  control because the sentinels may not cover that character. */
export function createFontDrawsTextProbe(
  context: CanvasFontBoxProbeContext,
  font: string,
): (text: string) => boolean | undefined {
  const split = /^(.*?)\d*\.?\d+px\s+(.+)$/su.exec(font);
  if (!split) return (text) => text ? undefined : true;
  const prefix = `${split[1]}${DRAWN_PROBE_PX}px `;
  let available: boolean | undefined;
  return (text) => {
    if (!text) return true;
    available ??= sentinelsWork(context);
    if (!available) return undefined;
    const share = withProbeTextState(context, () => drawnShares(context, prefix, text, true)(split[2]!));
    return share === undefined ? undefined : share === 'all';
  };
}

/** What each sentinel alone draws of a text in one style and weight. Undefined
 * for incomplete metrics, or when no sentinel draws the text: a list then
 * cannot be told from the system fallback. */
interface SentinelControl { readonly a: readonly number[]; readonly b: readonly number[]; readonly alike: boolean }

function sentinelControl(context: CanvasFontBoxProbeContext, prefix: string, text: string): SentinelControl | undefined {
  const [a, b] = SENTINEL_FAMILIES
    .map((family) => drawnGeometry(context, `${prefix}${quoteCssFontFamily(family)}`, text)) as [readonly number[], readonly number[]];
  const alike = sameDrawn(a, b);
  return alike === undefined || (alike && !paintsNoGlyph(a)) ? undefined : { a, b, alike };
}

/** Sentinel drawings kept by {@link fontDrawsAny}'s caller, by style and text. */
export type SentinelControls = Map<string, SentinelControl | undefined>;

/**
 * Whether the family list of the Canvas font `font` draws any character of
 * `text`, which has ink. One measurement per font: the list followed by a
 * sentinel measures as that sentinel alone exactly when the list draws
 * nothing of it. What the sentinel draws is asked once per `controls`, which
 * stands for one state of the realm's faces with working sentinels
 * ({@link sentinelsWork}). Undefined: not judged.
 */
export function fontDrawsAny(
  context: CanvasFontBoxProbeContext, font: string, text: string, controls: SentinelControls,
): boolean | undefined {
  const split = /^(.*?)\d*\.?\d+px\s+(.+)$/su.exec(font);
  if (!split) return undefined;
  const prefix = `${split[1]}${DRAWN_PROBE_PX}px `;
  return withProbeTextState(context, () => {
    try {
      const key = `${prefix}${text}`;
      if (!controls.has(key)) controls.set(key, sentinelControl(context, prefix, text));
      const control = controls.get(key);
      if (!control || control.alike) return undefined;
      const same = sameDrawn(
        drawnGeometry(context, `${prefix}${split[2]}, ${quoteCssFontFamily(SENTINEL_FAMILIES[0]!)}`, text), control.a);
      return same === undefined ? undefined : !same;
    } catch {
      return undefined;
    }
  });
}

/** How much of `text` a family list draws by itself, asked list by list under
 * the probe text state (withProbeTextState), with the sentinels' own drawing
 * of `text` measured once for all lists. Undefined: not judged.
 * `none`: with either sentinel the text measures as that sentinel alone. A
 * character the list drew would add one advance to both measurements, and
 * the two sentinels' advances differ, so it cannot match both.
 * `whole` asks only for 'all': a first measurement that equals sentinel A
 * alone has a sentinel's ink, so the list did not draw all of `text`, and the
 * second one is left out. It does not tell 'some' from 'none' (a character of
 * the list may have sentinel A's advance), so the answer is then 'some'. */
function drawnShares(
  context: CanvasFontBoxProbeContext, prefix: string, text: string, whole: boolean,
): (list: string) => 'all' | 'some' | 'none' | undefined {
  const [a, b] = SENTINEL_FAMILIES.map(quoteCssFontFamily) as [string, string];
  let control: SentinelControl | undefined;
  let asked = false;
  return (list) => {
    try {
      if (!asked) {
        control = sentinelControl(context, prefix, text);
        asked = true;
      }
      if (!control) return undefined;
      const { alike } = control;
      const [listA, listB] = [`${prefix}${list}, ${a}`, `${prefix}${list}, ${b}`];
      if (alike) {
        // A blank is the first available family's: whether the list has one.
        context.font = listA;
        const box = fontBox(context);
        context.font = listB;
        const available = sameDrawn(box, fontBox(context));
        return available === undefined ? undefined : available ? 'all' : 'none';
      }
      const drawnA = drawnGeometry(context, listA, text);
      if (whole && sameDrawn(drawnA, control.a)) return 'some';
      const drawnB = drawnGeometry(context, listB, text);
      const same = sameDrawn(drawnA, drawnB);
      if (same === undefined) return undefined;
      if (same) return 'all';
      return sameDrawn(drawnA, control.a) && sameDrawn(drawnB, control.b) ? 'none' : 'some';
    } catch {
      return undefined;
    }
  };
}

/** The face of a family list that draws a text, as one family. */
export interface OwningFamily {
  /** `font` narrowed to the owning family alone, at the same size and style. */
  readonly font: string;
  /** The owning entry's family name (quotes removed). */
  readonly family: string;
  /** Whether that entry is a CSS generic family. */
  readonly generic: boolean;
  /** Whether that entry is a generic or follows one in the list: the answer
   * then depends on which face the generic is, which the canvas's language
   * decides too. */
  readonly pastGeneric: boolean;
}

/** `entry` of a parsed list as the owner; `prefix` is the font before it. */
function owningEntry(entries: NonNullable<ReturnType<typeof parseFamilyList>>, index: number, prefix: string): OwningFamily {
  const { text, name, generic } = entries[index]!;
  return { font: `${prefix}${text}`, family: name, generic, pastGeneric: entries.slice(0, index + 1).some((entry) => entry.generic) };
}

/** Every printable ASCII character, U+0020..U+007E. */
const PRINTABLE_ASCII = String.fromCharCode(...Array.from({ length: 95 }, (_, index) => 0x20 + index));

/**
 * {@link fontFamilyOwningText} for every nonempty printable-ASCII text at
 * once (see {@link fontFamilyOwningEach}).
 */
export function fontFamilyOwningAscii(
  context: CanvasFontBoxProbeContext,
  font: string,
  judgeable?: boolean,
): OwningFamily | null | 'mixed' | undefined {
  return fontFamilyOwningEach(context, font, PRINTABLE_ASCII, judgeable);
}

/**
 * {@link fontFamilyOwningText} for each character of `characters` at once: the
 * first family of `font`'s list that draws all of them, when each family
 * before it draws none of them. 'mixed' when an earlier family draws only
 * some: ownership then depends on the character. Null when no family draws any
 * of them; undefined when the realm cannot judge. The characters must be
 * clusters of their own in this order, none of them a blank.
 */
export function fontFamilyOwningEach(
  context: CanvasFontBoxProbeContext,
  font: string,
  characters: string,
  judgeable?: boolean,
): OwningFamily | null | 'mixed' | undefined {
  return owningFamily(context, font, characters, 'mixed', judgeable);
}

/**
 * The family of `font`'s list that draws `text` (one grapheme cluster, or a
 * run all of whose characters one face draws): the first entry that draws it
 * whole by itself (`fontDrawsText`), as CSS font matching walks the list per
 * character (CSS Fonts 4 §5.4). Null when no entry draws it (the engine's
 * system fallback paints it, or the text needs several faces); undefined when
 * the realm cannot judge (sentinels not working, a malformed list). The same
 * proof is used for every family; no face is singled out.
 *
 * `judgeable` is a {@link sentinelsWork} the caller already asked for the
 * faces the realm has now; absent, it is asked here.
 */
export function fontFamilyOwningText(
  context: CanvasFontBoxProbeContext,
  font: string,
  text: string,
  judgeable?: boolean,
): OwningFamily | null | undefined {
  return owningFamily(context, font, text, null, judgeable);
}

/** The first entry of `font`'s list that draws `text` whole. An entry that
 * draws part of it ends the walk with `partial`, or is passed over for null. */
function owningFamily<P extends 'mixed' | null>(
  context: CanvasFontBoxProbeContext, font: string, text: string, partial: P, judgeable?: boolean,
): OwningFamily | null | P | undefined {
  const split = /^((.*?)\d*\.?\d+px\s+)(.+)$/su.exec(font);
  const entries = split && parseFamilyList(split[3]!);
  if (!split || !entries || entries.length === 0) return undefined;
  if (!text) return owningEntry(entries, 0, split[1]!);
  if (!(judgeable ?? sentinelsWork(context))) return undefined;
  const prefix = `${split[2]}${DRAWN_PROBE_PX}px `;
  return withProbeTextState(context, () => {
    const share = drawnShares(context, prefix, text, partial === null);
    for (const [index, entry] of entries.entries()) {
      const drawn = share(entry.text);
      if (drawn === undefined) return undefined;
      if (drawn === 'some' && partial) return partial;
      if (drawn === 'all') return owningEntry(entries, index, split[1]!);
    }
    return null;
  });
}
