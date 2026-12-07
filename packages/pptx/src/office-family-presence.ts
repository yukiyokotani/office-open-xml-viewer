import { normalizeLocalFontMetricFamily, type FontFamilyPresence } from '@silurus/ooxml-core';

/** Presence probes per normalized family; one probe batch backs several
 * families. */
export type FamilyPresenceCache = Map<string, Promise<FontFamilyPresence>>;

const NO_PRESENCE: FontFamilyPresence = { installed: new Set(), checked: new Set() };

/**
 * The authored families of one slide that an installed face paints under
 * their own name, normalized (core `normalizeLocalFontMetricFamily`) and
 * sorted. Layout measures the line metrics of exactly these faces (renderer
 * lineMetricFor); every other authored face paints with a fallback whose box
 * describes nothing authored.
 *
 * Each family is probed once per cache; families not yet cached are probed
 * together in one `probe` call (core `probeFontFamilyPresence`). A failed or
 * undecided probe proves nothing, so the family counts as absent. An
 * application FontFace declaring an authored family name shadows the system
 * family (CSS font matching), so system presence cannot describe the face
 * that paints: such a family is removed, checked per call since faces can be
 * added later. Deck-embedded and served faces register under private
 * aliases and never shadow an authored family here.
 */
export async function installedOfficeFamilies(
  cache: FamilyPresenceCache,
  families: readonly string[],
  probe: (families: string[]) => Promise<FontFamilyPresence>,
  fontSet: FontFaceSet | null,
): Promise<string[]> {
  const keys = new Map<string, string>();
  for (const family of families) {
    const key = normalizeLocalFontMetricFamily(family);
    if (key) keys.set(key, family);
  }
  const fresh = [...keys].filter(([key]) => !cache.has(key));
  if (fresh.length > 0) {
    const batch = probe(fresh.map(([, family]) => family)).catch(() => NO_PRESENCE);
    for (const [key] of fresh) cache.set(key, batch);
  }
  const installed = new Set<string>();
  for (const key of keys.keys()) {
    if ((await cache.get(key)!).installed.has(key)) installed.add(key);
  }
  for (const family of declaredFamilies(fontSet)) installed.delete(family);
  return [...installed].sort();
}

/** Families named by FontFaces declared in the set. */
function declaredFamilies(fontSet: FontFaceSet | null): Set<string> {
  if (!fontSet || typeof fontSet[Symbol.iterator] !== 'function') return new Set();
  return new Set([...fontSet].map((face) =>
    normalizeLocalFontMetricFamily(face.family.replace(/^(['"])(.*)\1$/u, '$2'))));
}
