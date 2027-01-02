import type {
  JoinedTableRulesLayout,
  ResolvedBorderSegment,
  TableRuleRailEnd,
  TableRuleRailLayout,
} from './types.js';

/** The lines of a border of several lines, or 0 for any other border. */
function railCount(border: ResolvedBorderSegment): number {
  if (border.style === 'double') return 2;
  if (border.style !== 'compound') return 0;
  return border.authoredStyle === 'triple' || border.authoredStyle.startsWith('thinThickThin') ? 3 : 2;
}

interface Rule {
  readonly border: ResolvedBorderSegment;
  readonly horizontal: boolean;
  /** Centre line across the rule, and its extent along it. */
  readonly acrossPt: number;
  readonly fromPt: number;
  readonly toPt: number;
  readonly junctions: Junction[];
}

/** Where a horizontal and a vertical rule meet, with the sides that hold one. */
interface Junction {
  readonly xPt: number;
  readonly yPt: number;
  up: boolean;
  down: boolean;
  left: boolean;
  right: boolean;
}

const EPSILON_PT = 1e-3;

/** A compound token names its lines from the cell outwards, so the outer top
 * and left rules run the other way than the rest. */
const mirrored = (border: ResolvedBorderSegment): boolean => border.edge === 'top' || border.edge === 'left';

function ruleOf(border: ResolvedBorderSegment): Rule | null {
  const { from, to } = border;
  const horizontal = from.yPt === to.yPt;
  if (!border.edge || horizontal === (from.xPt === to.xPt)) return null;
  const [start, end] = horizontal ? [from.xPt, to.xPt] : [from.yPt, to.yPt];
  return { border, horizontal, acrossPt: horizontal ? from.yPt : from.xPt,
    fromPt: Math.min(start, end), toPt: Math.max(start, end), junctions: [] };
}

/** Finds the junctions of equal rules. A vertical rule ends at a row boundary,
 * and the horizontal rule there lies within the band beside it, so their
 * centre lines may miss each other by half the band. */
function connect(rules: readonly Rule[], halfBandPt: number): boolean {
  const junctions = new Map<string, Junction>();
  const horizontals = rules.filter((rule) => rule.horizontal).sort((a, b) => a.acrossPt - b.acrossPt);
  for (const vertical of rules) {
    if (vertical.horizontal) continue;
    const xPt = vertical.acrossPt;
    const firstPt = vertical.fromPt - halfBandPt - EPSILON_PT;
    let low = 0;
    for (let high = horizontals.length; low < high;) {
      const middle = (low + high) >> 1;
      if (horizontals[middle]!.acrossPt < firstPt) low = middle + 1;
      else high = middle;
    }
    for (let index = low; index < horizontals.length; index += 1) {
      const horizontal = horizontals[index]!;
      const yPt = horizontal.acrossPt;
      if (yPt > vertical.toPt + halfBandPt + EPSILON_PT) break;
      if (xPt < horizontal.fromPt - EPSILON_PT || xPt > horizontal.toPt + EPSILON_PT) continue;
      const key = `${xPt.toFixed(3)}:${yPt.toFixed(3)}`;
      let junction = junctions.get(key);
      if (!junction) {
        junction = { xPt, yPt, up: false, down: false, left: false, right: false };
        junctions.set(key, junction);
      }
      junction.up ||= vertical.fromPt < yPt - halfBandPt - EPSILON_PT;
      junction.down ||= vertical.toPt > yPt + halfBandPt + EPSILON_PT;
      junction.left ||= horizontal.fromPt < xPt - EPSILON_PT;
      junction.right ||= horizontal.toPt > xPt + EPSILON_PT;
      if (!vertical.junctions.includes(junction)) vertical.junctions.push(junction);
      if (!horizontal.junctions.includes(junction)) horizontal.junctions.push(junction);
    }
  }
  return junctions.size > 0;
}

/**
 * Where line `rail` of one arm ends at a junction. `atEnd`: the arm comes from
 * the left or from above. An outer line follows the edge of the cell beside
 * it: it turns into the nearest line of the crossing rule on that side, goes
 * straight on where no rule leaves on that side, or runs round the corner
 * into the farthest line. The middle line of three meets the middle one.
 */
function railEnd(
  junction: Junction, horizontal: boolean, atEnd: boolean, rail: number, count: number, crossing: Rule | undefined,
): TableRuleRailEnd {
  const pt = horizontal ? junction.xPt : junction.yPt;
  const before = horizontal ? junction.up : junction.left;
  const after = horizontal ? junction.down : junction.right;
  const onward = horizontal ? (atEnd ? junction.right : junction.left) : (atEnd ? junction.down : junction.up);
  const last = count - 1;
  const at = (crossingRail: number): TableRuleRailEnd => ({ pt, rail: crossingRail,
    ...(crossing && mirrored(crossing.border) ? { mirrored: true as const } : {}) });
  if (rail * 2 === last) return before || after ? at(rail) : { pt };
  const depth = Math.min(rail, last - rail);
  const near = atEnd ? depth : last - depth;
  if (rail * 2 < last ? before : after) return at(near);
  return onward ? { pt } : at(last - near);
}

function railsOf(rule: Rule, count: number, halfBandPt: number, crossings: ReadonlyMap<string, Rule>): TableRuleRailLayout[] {
  const along = (junction: Junction) => rule.horizontal ? junction.xPt : junction.yPt;
  const crossingAt = (junction: Junction) => crossings.get((rule.horizontal ? junction.xPt : junction.yPt).toFixed(3));
  const junctions = [...rule.junctions].sort((a, b) => along(a) - along(b));
  const stops: (Junction | number)[] = [...junctions];
  const reachPt = rule.horizontal ? EPSILON_PT : halfBandPt + EPSILON_PT;
  if (!junctions[0] || along(junctions[0]) > rule.fromPt + reachPt) stops.unshift(rule.fromPt);
  if (!junctions.length || along(junctions.at(-1)!) < rule.toPt - reachPt) stops.push(rule.toPt);
  return stops.slice(1).flatMap((end, index) => {
    const start = stops[index]!;
    return Array.from({ length: count }, (_, rail): TableRuleRailLayout => ({
      horizontal: rule.horizontal,
      acrossPt: rule.acrossPt,
      rail,
      ...(mirrored(rule.border) ? { mirrored: true as const } : {}),
      start: typeof start === 'number' ? { pt: start }
        : railEnd(start, rule.horizontal, false, rail, count, crossingAt(start)),
      end: typeof end === 'number' ? { pt: end }
        : railEnd(end, rule.horizontal, true, rail, count, crossingAt(end)),
    }));
  });
}

/**
 * Joins the lines of equal table rules of several lines (`double`, `triple`,
 * the thin/thick styles) where they meet. Word closes the line beside each
 * cell to a box, and the gap between the lines runs through the crossings
 * (docx-179 A, double and triple). The pieces are retained here; paint only
 * rounds them to device pixels.
 */
export function joinedTableRules(borders: readonly ResolvedBorderSegment[]): readonly JoinedTableRulesLayout[] {
  const groups = new Map<string, Array<Readonly<{ rule: Rule; index: number }>>>();
  borders.forEach((border, index) => {
    const rule = railCount(border) > 0 ? ruleOf(border) : null;
    if (!rule) return;
    const key = `${border.authoredStyle}\u0000${border.color}\u0000${border.widthPt}`;
    const group = groups.get(key);
    if (group) group.push({ rule, index });
    else groups.set(key, [{ rule, index }]);
  });
  return [...groups.values()].flatMap((group) => {
    const { border } = group[0]!.rule;
    const halfBandPt = border.widthPt / 2;
    const rules = group.map(({ rule }) => rule);
    if (!connect(rules, halfBandPt)) return [];
    const byAcross = (horizontal: boolean) => new Map(rules
      .filter((rule) => rule.horizontal === horizontal)
      .map((rule) => [rule.acrossPt.toFixed(3), rule]));
    const crossings = { horizontal: byAcross(true), vertical: byAcross(false) };
    return [{
      border: { authoredStyle: border.authoredStyle, color: border.color, widthPt: border.widthPt, style: border.style },
      rails: rules.flatMap((rule) => railsOf(rule, railCount(border), halfBandPt,
        rule.horizontal ? crossings.vertical : crossings.horizontal)),
      segmentIndexes: group.map(({ index }) => index),
    }];
  });
}
