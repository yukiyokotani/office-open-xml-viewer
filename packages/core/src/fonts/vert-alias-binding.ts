/**
 * How a document's `vert` alias session (vert-feature-aliases.ts, which holds
 * the design and the implementation) reaches the shared vertical text code.
 *
 * Every format draws vertical text, but only DOCX opens sessions. This module
 * holds only the contract and the bindings, so the XLSX and PPTX entries do
 * not carry the implementation.
 */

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
