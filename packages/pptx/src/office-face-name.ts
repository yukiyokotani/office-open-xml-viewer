/** The face name a run is laid out with: the authored name, trimmed. No
 * face is mapped to another by name; a face absent from the viewing host lays
 * out with the metrics of the face that actually paints (core beliefs, Fonts). */
export function officeLayoutFaceName(family: string): string {
  return family.trim();
}

/** The catalogued face weight a run selects (`officeFaceWeight`,
 * powerpoint-line-metrics.ts). */
export type OfficeFaceWeight = (family: string, bold: boolean, italic: boolean) => number;
