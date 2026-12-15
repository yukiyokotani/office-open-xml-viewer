// Text rotation of a flipped DrawingML shape. ECMA-376 §20.1.7.6 (`a:xfrm`)
// flips and rotates the shape geometry but does not say how its text body
// follows. Office keeps the body readable: it is painted unmirrored and turned
// by the rotation below. The rule was measured in PowerPoint; Excel's stacked
// WordArt controls (#1668) agree with it. The PPTX and XLSX shape painters
// share it, so one DrawingML shape transform has one text rule.

/**
 * Resolve the rotation Office uses for text in a singly-reflected shape.
 *
 * ECMA-376 §20.1.7.6 permits rotation and axis flips in the same transform.
 * For a one-axis reflection, two decompositions describe the same geometry:
 * rotating by another 180 degrees while exchanging flipH and flipV leaves the
 * shape matrix unchanged. PowerPoint chooses the decomposition whose text
 * rotation is in the readable -90..90 degree half-plane. Geometry continues
 * to use the authored transform verbatim; only its unmirrored text frame uses
 * this equivalent rotation.
 */
export function reflectedShapeTextRotation(
  rotation: number,
  flipH: boolean,
  flipV: boolean,
): number {
  if (flipH === flipV || !Number.isFinite(rotation)) return rotation;

  let readable = ((rotation + 180) % 360 + 360) % 360 - 180;
  if (readable > 90) readable -= 180;
  else if (readable < -90) readable += 180;
  return Object.is(readable, -0) ? 0 : readable;
}

/**
 * Text rotation of a shape's unmirrored text frame. Stacked vertical text
 * (`wordArtVert` / `wordArtVertRtl`) does not take the readable decomposition
 * of {@link reflectedShapeTextRotation}: in a flipV shape PowerPoint turns it
 * 180° and flipH leaves it unchanged (#1626 wordartvert slide 13: rotation 0
 * with flipH and with flipV, both directions; Excel's #1668 controls show the
 * same).
 */
export function shapeTextRotation(vert: string | undefined, rotation: number, flipH: boolean, flipV: boolean): number {
  if (vert === 'wordArtVert' || vert === 'wordArtVertRtl') return rotation + (flipV ? 180 : 0);
  return reflectedShapeTextRotation(rotation, flipH, flipV);
}
