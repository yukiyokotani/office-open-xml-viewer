/**
 * Canvas join of a DrawingML line.
 *
 * ECMA-376 §20.1.2.2.24 makes the join group optional and gives no default for
 * a line that states none, neither itself nor through its theme or layout line.
 * PowerPoint, Word and Excel draw such a line with round joins, on shapes and
 * on charts alike.
 */
export function canvasLineJoin(join: string | null | undefined): CanvasLineJoin {
  return join === 'miter' || join === 'bevel' ? join : 'round';
}
