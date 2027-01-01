/**
 * Ascent/descent split of a synthetic one-em line box, as fractions of the font
 * size (or, for PowerPoint, of its line height).
 *
 * Library fallback, not a spec value and not an Office measurement. ECMA-376
 * takes a line's ascent and descent from the font (§17.3.1.33 / §21.1.2.1.2
 * line spacing is defined relative to the font's single line), and every caller
 * prefers real font metrics: the painting face's Canvas `fontBoundingBox*` or
 * a parsed resource metric. The split is used only where neither exists — an engine without `TextMetrics` font boxes, a
 * zero-height measurement, or as the minimum line box reserved around inline
 * math whose ink is shorter than a text line. It is deliberately one shared
 * pair rather than a per-font value.
 */
export const SYNTHETIC_ASCENT_EM = 0.8;
export const SYNTHETIC_DESCENT_EM = 0.2;

/** MathLeading in the MATH table of STIX Two Math, the face that draws the
 * equations: the space above the ink of an equation in its line. Word
 * (WORD_EQUATION_LINE_BOX) and PowerPoint keep it for every equation line that
 * is taller than a line of text. */
export const MATH_LEADING_EM = 0.15;
