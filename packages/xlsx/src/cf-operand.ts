const NUMERIC_LITERAL = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
const STRING_LITERAL = /^"(?:[^"]|"")*"$/;

/** The literal's value, or `undefined` when `formula` is not a plain
 *  numeric or string literal. */
export function decodeCfLiteral(formula: string): number | string | undefined {
  const t = formula.trim();
  if (STRING_LITERAL.test(t)) return t.slice(1, -1).replace(/""/g, '"');
  if (NUMERIC_LITERAL.test(t)) {
    const n = Number(t);
    return Number.isFinite(n) ? n : undefined;
  }
  return undefined;
}
