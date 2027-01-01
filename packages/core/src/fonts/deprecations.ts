/**
 * The `useGoogleFonts` → `fonts` migration (library API policy, not OOXML
 * behaviour).
 *
 * `useGoogleFonts` is removed from the option types and ignored at run time: a
 * value that untyped callers or casts still pass never adds a font source, and
 * its only effect is a once-per-realm warning (never a `TypeError`, so an
 * application that has not migrated keeps working, offline). Each load entry point
 * calls {@link normalizeFontOptions} before anything else reads its options,
 * so the rest of the load sees only `fonts`. Viewers forward their options to
 * those entry points, and a render worker receives the normalised
 * descriptors, never the key, so the warning is emitted by the realm that
 * received the option and nowhere else.
 */
import { fontSourceDescriptors, type FontSource } from './source.js';

export const USE_GOOGLE_FONTS_DEPRECATION_MESSAGE =
  '[ooxml] useGoogleFonts is deprecated and ignored (no web fonts are loaded). Replace it with fonts: [googleFonts()] — import { googleFonts } from \'@silurus/ooxml\' (also exported from the docx/xlsx/pptx entries). When fonts is also given, fonts wins and useGoogleFonts is ignored. A Google-compatible mirror is googleFonts({ baseUrl }); other sources are fontCssApi(), fontCss(), fontFiles() and fontResolver(). See https://github.com/yukiyokotani/office-open-xml-viewer/blob/main/docs/migration-0.90.md.';

// One realm's module instance (main window, each popup, each worker) warns
// once, however many documents or viewers pass the deprecated key.
let warned = false;

/** @internal Test hook: forget that this realm already warned. */
export function resetFontDeprecationWarningsForTests(): void {
  warned = false;
}

/** The font fields a load entry point accepts. */
export interface FontLoadOptions {
  readonly fonts?: readonly FontSource[];
}

/**
 * The removed `useGoogleFonts` value of an options object, read untyped, as
 * the one field a viewer forwards to its load entry point so that the realm
 * that receives it emits the warning. Empty when the option is unset.
 */
export function removedUseGoogleFonts(options: object): { readonly useGoogleFonts?: unknown } {
  const value = (options as { useGoogleFonts?: unknown }).useGoogleFonts;
  return value === undefined ? {} : { useGoogleFonts: value };
}

/**
 * Normalise the font fields of one load request: the returned options carry
 * the checked `fonts` (omitted when there are no sources; read their
 * descriptors with `optionFontSources`) and never `useGoogleFonts`.
 *
 * - `useGoogleFonts` (any value) is read untyped, dropped and adds no source;
 * - when `fonts` is given (even an empty list) it wins: the deprecated key
 *   adds nothing to it, whatever its value, and never throws;
 * - either value warns once per realm (the key was used);
 * - an undefined value (a viewer forwarding an unset option) is ignored;
 * - `fonts` must hold only values the factories returned (`TypeError`
 *   otherwise; see {@link fontSourceDescriptors}).
 */
export function normalizeFontOptions<T extends FontLoadOptions>(
  options: T,
): Omit<T, 'fonts'> & { readonly fonts?: readonly FontSource[] } {
  const { useGoogleFonts, fonts, ...rest } = options as T & { readonly useGoogleFonts?: unknown };
  if (useGoogleFonts !== undefined) {
    if (!warned) {
      warned = true;
      console.warn(USE_GOOGLE_FONTS_DEPRECATION_MESSAGE);
    }
  }
  // Checked here, before anything else reads the options; the values stay
  // the factories' own (opaque) objects.
  if (fonts !== undefined) fontSourceDescriptors(fonts);
  const kept = rest as unknown as Omit<T, 'fonts'>;
  return fonts !== undefined && fonts.length > 0 ? { ...kept, fonts: Object.freeze([...fonts]) } : kept;
}
