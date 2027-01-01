// Sets of wrap exclusions and anchor collisions a paragraph sees and adds.
import { stableFingerprint } from './fingerprint.js';
import type { DrawingMLCollisionEntryPt, ParagraphLayout, WrapExclusion } from './types.js';

export function canonicalOwnedExclusions(
  layout: ParagraphLayout,
  occurrenceIds: ReadonlySet<string>,
): readonly WrapExclusion[] {
  const byOccurrence = new Map<string, WrapExclusion>();
  for (const exclusion of layout.exclusions) {
    const occurrenceId = exclusion.anchorOccurrenceId;
    if (!occurrenceId || !occurrenceIds.has(occurrenceId)) continue;
    if (byOccurrence.has(occurrenceId)) {
      throw new Error(`Paragraph anchor occurrence produced duplicate exclusions: ${occurrenceId}`);
    }
    byOccurrence.set(occurrenceId, exclusion);
  }
  return Object.freeze([...byOccurrence.values()]);
}

export function exclusionSetState(exclusions: readonly WrapExclusion[]): string {
  return stableFingerprint('paragraph-effective-wrap-exclusions', exclusions.map((exclusion) => ({
    id: exclusion.id,
    ...(exclusion.anchorOccurrenceId === undefined
      ? {} : { occurrenceId: exclusion.anchorOccurrenceId }),
    wrap: exclusion.wrap,
    ...(exclusion.wrapSide === undefined ? {} : { wrapSide: exclusion.wrapSide }),
    bounds: exclusion.bounds,
    polygon: exclusion.polygon,
    ...(exclusion.verticalOwnership === undefined
      ? {} : { verticalOwnership: exclusion.verticalOwnership }),
    ...(exclusion.anchorLineExemptTopPt === undefined
      ? {} : { anchorLineExemptTopPt: exclusion.anchorLineExemptTopPt }),
    ...(exclusion.topEdgeInclusiveFromYPt === undefined
      ? {} : { topEdgeInclusiveFromYPt: exclusion.topEdgeInclusiveFromYPt }),
    ...(exclusion.wordMode14TightAnchor === true ? { wordMode14TightAnchor: true } : {}),
    ...(exclusion.bandStartInclusive === true ? { bandStartInclusive: true } : {}),
    ...(exclusion.leastBoundedGapPt === undefined ? {} : { leastBoundedGapPt: exclusion.leastBoundedGapPt }),
    ...(exclusion.dropCap === true ? { dropCap: true } : {}),
  })));
}

export function externalExclusionOccurrenceIds(
  exclusions: readonly WrapExclusion[],
): ReadonlySet<string> {
  const occurrenceIds = new Set<string>();
  for (const exclusion of exclusions) {
    const occurrenceId = exclusion.anchorOccurrenceId;
    if (!occurrenceId) continue;
    if (occurrenceIds.has(occurrenceId)) {
      throw new Error(`Duplicate external paragraph exclusion occurrence: ${occurrenceId}`);
    }
    occurrenceIds.add(occurrenceId);
  }
  return occurrenceIds;
}

export function mergeParagraphExclusions(
  external: readonly WrapExclusion[],
  owned: readonly WrapExclusion[],
): readonly WrapExclusion[] {
  const externallyOwned = externalExclusionOccurrenceIds(external);
  return Object.freeze([
    ...external,
    ...owned.filter((exclusion) =>
      !exclusion.anchorOccurrenceId || !externallyOwned.has(exclusion.anchorOccurrenceId)),
  ]);
}

export function mergeAnchorCollisions(
  external: readonly DrawingMLCollisionEntryPt[],
  owned: readonly DrawingMLCollisionEntryPt[],
): readonly DrawingMLCollisionEntryPt[] {
  const externalOccurrences = new Set<string>();
  for (const entry of external) {
    if (externalOccurrences.has(entry.occurrenceId)) {
      throw new Error(`Duplicate external anchor collision occurrence: ${entry.occurrenceId}`);
    }
    externalOccurrences.add(entry.occurrenceId);
  }
  return Object.freeze([
    ...external,
    ...owned.filter((entry) => !externalOccurrences.has(entry.occurrenceId)),
  ]);
}
