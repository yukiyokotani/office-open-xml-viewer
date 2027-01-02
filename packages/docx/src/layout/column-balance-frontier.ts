import { adjustForWidowOrphan } from '../line-fit-policy.js';
import { wordSectionMarkOutsideBalance } from './body-pagination-compatibility.js';
import type { BodyLayoutInput } from './body-layout-input.js';
import {
  solveExactColumnBalance,
  type ColumnBalanceFragment,
} from './column-balancing.js';
import { footnoteIdsInRetainedSlice } from './note-reference-ownership.js';
import type { BodyFlowAllocation } from './section-flow-composition.js';
import { sourceKey } from './source-key.js';
import type { LayoutPage, PageSectionRegion } from './types.js';

interface RetainedBalanceFragment extends ColumnBalanceFragment {
  readonly sequenceIndex: number;
  readonly sourceIdentity: string;
  readonly paragraphLine: boolean;
}

type BalanceSourcePolicy = Readonly<{
  sequenceIndex: number;
  keepLines: boolean;
  keepNext: boolean;
  widowControl: boolean;
}>;

/** What every balance of a document reads from its source. */
interface BalanceSources {
  readonly policies: ReadonlyMap<string, BalanceSourcePolicy>;
  /** The sequence indexes of the authored column breaks of each section. */
  readonly columnBreaks: ReadonlyMap<string, readonly number[]>;
}

const balanceSourcesByInput = new WeakMap<BodyLayoutInput, BalanceSources>();

function balanceSources(input: BodyLayoutInput): BalanceSources {
  const known = balanceSourcesByInput.get(input);
  if (known) return known;
  const policies = new Map<string, BalanceSourcePolicy>();
  const columnBreaks = new Map<string, number[]>();
  let { sectionOccurrenceId } = input.initialSection;
  input.sequence.forEach((entry, sequenceIndex) => {
    if (entry.kind === 'begin-section') {
      ({ sectionOccurrenceId } = entry.section);
    } else if (entry.kind === 'authored-break') {
      if (entry.break !== 'column') return;
      const breaks = columnBreaks.get(sectionOccurrenceId);
      if (breaks) breaks.push(sequenceIndex);
      else columnBreaks.set(sectionOccurrenceId, [sequenceIndex]);
    } else if (entry.kind === 'body-block') {
      const { block } = entry;
      policies.set(sourceKey(block.source), Object.freeze({
        sequenceIndex,
        keepLines: block.kind === 'paragraph' && block.keepLines,
        keepNext: block.kind === 'paragraph' && block.keepNext,
        widowControl: block.kind === 'paragraph' && block.widowControl,
      }));
    } else if (entry.kind === 'adjacent-table-group') {
      entry.tables.forEach((table) => policies.set(sourceKey(table.source), Object.freeze({
        sequenceIndex,
        keepLines: false,
        keepNext: false,
        widowControl: false,
      })));
    }
  });
  const sources = Object.freeze({ policies, columnBreaks });
  balanceSourcesByInput.set(input, sources);
  return sources;
}

function splitRetainedExtent(
  blockStartPt: number,
  blockEndPt: number,
  retainedBoundariesPt: readonly number[],
): readonly number[] {
  const extentPt = blockEndPt - blockStartPt;
  if (retainedBoundariesPt.length <= 1) return Object.freeze([extentPt]);
  const result: number[] = [];
  let priorBoundaryPt = blockStartPt;
  for (const boundaryPt of retainedBoundariesPt) {
    if (!Number.isFinite(boundaryPt)
      || boundaryPt < priorBoundaryPt
      || boundaryPt > blockEndPt) return Object.freeze([extentPt]);
    result.push(boundaryPt - priorBoundaryPt);
    priorBoundaryPt = boundaryPt;
  }
  // The final fragment owns trailing paragraph spacing/table flow charge. This
  // derives from the accepted allocation rather than recreating spacing policy.
  result[result.length - 1] = result.at(-1)! + blockEndPt - priorBoundaryPt;
  return Object.freeze(result);
}

function retainedColumnBalanceFragments(
  input: BodyLayoutInput,
  allocations: readonly BodyFlowAllocation[],
  page: LayoutPage,
  outgoing: PageSectionRegion,
): readonly RetainedBalanceFragment[] {
  const domains = new Set(outgoing.flowDomainIds);
  const nodes = new Map(page.layers.body.map((node) => [node.id, node]));
  const { policies, columnBreaks } = balanceSources(input);
  const markOutside = input.compat?.sectionMarkBelowTableKeepsLine === true
    && !input.compat.sectionEndKeepsEmptyParagraph;
  const fragments: Array<{
    extentPt: number;
    closingPt: number | undefined;
    openingPt: number | undefined;
    breakAfter: ColumnBalanceFragment['breakAfter'];
    sequenceIndex: number;
    sourceIdentity: string;
    paragraphLine: boolean;
    nodeId: string;
    keptRow: boolean;
  }> = [];
  for (const allocation of allocations) {
    if (!domains.has(allocation.flowDomainId)) continue;
    const node = nodes.get(allocation.nodeId);
    if (!node || !node.ordinaryFlow) continue;
    const identity = sourceKey(node.source);
    const policy = policies.get(identity);
    if (!policy) continue;
    // A row kept with the mark takes its line along, so the balance counts it.
    // So it does below a floating table, which has no rows to balance.
    const above = fragments.at(-1);
    if (markOutside && above && !above.keptRow && nodes.get(above.nodeId)?.kind === 'table'
      && wordSectionMarkOutsideBalance(input.sequence, policy.sequenceIndex)) continue;
    // The page admits a last line by less than its advance where its extra
    // space may hang below the body bottom (WORD_AUTO_MULTIPLE_LINE_PAGE_FIT,
    // WORD_GRID_LINE_CONTENT_FIT_ADMISSION, LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT).
    // The allocation then ends at the bottom. A balanced column ends higher,
    // where the line needs its whole advance again, and the text below the
    // columns starts after the paragraph's own space.
    const lastLine = node.kind === 'paragraph' ? node.lines.at(-1) : undefined;
    const blockEndPt = node.kind === 'paragraph' && lastLine
      ? Math.max(allocation.blockEndPt, lastLine.bounds.yPt + lastLine.advancePt + node.spacing.afterPt)
      : allocation.blockEndPt;
    const retainedBoundariesPt = node.kind === 'paragraph'
      && !policy.keepLines
      && node.lines.length > 1
      ? node.lines.map((line) => line.bounds.yPt + line.advancePt)
      : node.kind === 'table' && node.rows.length > 1
        ? node.rows.map((row) => row.flowBounds.yPt + row.advancePt)
        : [blockEndPt];
    const pieces = splitRetainedExtent(
      allocation.blockStartPt,
      blockEndPt,
      retainedBoundariesPt,
    );
    // WORD_KEEP_NEXT_ROW, for the tables it applies to.
    const keptRow = (index: number): boolean => node.kind === 'table'
      && node.rows[index]?.keepNext === true
      && outgoing.coordinateSpace.writingMode === 'horizontal-tb'
      && footnoteIdsInRetainedSlice({ ...node, rows: [node.rows[index]!] }).length === 0;
    // The last row of a table fragment holds its own bottom rule. A column that
    // ends after another row draws that row's rule there and needs its width.
    const closingPt = (index: number) => (node.kind === 'table' && index < pieces.length - 1
      ? node.rows[index]!.closingRulePt : undefined);
    pieces.forEach((piece, index) => fragments.push({
      extentPt: piece,
      closingPt: closingPt(index),
      // The first row of a table fragment holds the spacing above it already.
      openingPt: node.kind === 'table' && index > 0 ? node.rows[index]!.openingSpacingPt : undefined,
      breakAfter: 'allowed',
      sequenceIndex: policy.sequenceIndex,
      sourceIdentity: identity,
      paragraphLine: node.kind === 'paragraph'
        && !policy.keepLines
        && node.lines.length > 0,
      nodeId: node.id,
      keptRow: keptRow(index),
    }));
  }

  const bySource = new Map<string, number[]>();
  fragments.forEach((fragment, index) => {
    const indexes = bySource.get(fragment.sourceIdentity) ?? [];
    indexes.push(index);
    bySource.set(fragment.sourceIdentity, indexes);
  });
  for (const [identity, indexes] of bySource) {
    const policy = policies.get(identity);
    if (!policy) continue;
    const lineIndexes = indexes.filter((index) => fragments[index]!.paragraphLine);
    if (policy.keepLines) {
      indexes.slice(0, -1).forEach((index) => {
        fragments[index]!.breakAfter = 'forbidden';
      });
    }
    for (let ordinal = 0; ordinal + 1 < lineIndexes.length; ordinal += 1) {
      if (adjustForWidowOrphan({
        widowControl: policy.widowControl,
        start: 0,
        end: ordinal + 1,
        totalLines: lineIndexes.length,
        canRelocate: true,
      }).kind === 'keep') continue;
      fragments[lineIndexes[ordinal]!]!.breakAfter = 'forbidden';
    }
    if (policy.keepNext) {
      fragments[indexes.at(-1)!]!.breakAfter = 'forbidden';
    }
  }
  // Rows kept with the next one stay in a column with it. Those that were cut
  // between columns are longer than one: they are balanced like other rows.
  for (let start = 0; start < fragments.length;) {
    const { sourceIdentity, nodeId } = fragments[start]!;
    let end = start;
    while (fragments[end]?.keptRow && fragments[end]!.sourceIdentity === sourceIdentity) end += 1;
    const cut = fragments.slice(start, end + 1).some((row) => (
      row.sourceIdentity === sourceIdentity && row.nodeId !== nodeId));
    for (; start < end; start += 1) if (!cut) fragments[start]!.breakAfter = 'forbidden';
    if (!fragments[start]?.keptRow) start += 1;
  }
  for (const sequenceIndex of columnBreaks.get(outgoing.sectionOccurrenceId) ?? []) {
    for (let priorIndex = fragments.length - 1; priorIndex >= 0; priorIndex -= 1) {
      if (fragments[priorIndex]!.sequenceIndex >= sequenceIndex) continue;
      fragments[priorIndex]!.breakAfter = 'forced';
      break;
    }
  }
  return Object.freeze(fragments.map((fragment) => Object.freeze(fragment)));
}

/**
 * The shared column extent of the section's content on the page.
 *
 * Compatibility rule: WORD_BALANCE_BESIDE_NOTES
 * §17.18.77 asks for balanced columns and says nothing of the page's
 * footnotes. Word balances each section on its own content, whatever notes
 * the page holds and whichever section refers to them: compatibility modes 14
 * and 15, two and three columns, one or several sections on a page.
 */
export function exactRetainedColumnBalanceTarget(
  input: BodyLayoutInput,
  allocations: readonly BodyFlowAllocation[],
  page: LayoutPage,
  outgoing: PageSectionRegion,
): number {
  const fragments = retainedColumnBalanceFragments(input, allocations, page, outgoing);
  return solveExactColumnBalance({
    columnCount: outgoing.flowDomainIds.length,
    fragments,
  }).targetPt;
}
