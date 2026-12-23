import type { BodyLayoutInput } from './body-layout-input.js';
import { LayoutInvariantError } from './diagnostics.js';

/** Inputs that meet a header or footer table, and how a further attempt is
 * laid out: with footnotes over the footer tables, or as if there were no
 * tables. */
export const bodiesAtStoryTables = new WeakMap<BodyLayoutInput, 'met' | 'notes-over' | 'ignored'>();

/**
 * Paginates `input` with `paginate`. Moving a body for the positioned tables
 * of a header or footer can cycle, and they can leave a page without room for
 * a row and its notes. Such a body is then laid out with the notes over the
 * tables, and last as if there were no tables.
 *
 * It surrounds the whole pagination because the final validation can be what
 * rejects an attempt. `first` is false for a further attempt, which publishes
 * nothing: the pages published so far stay until the exact layout.
 */
export function* paginateWithStoryTableAttempts<Step, Result>(
  input: BodyLayoutInput,
  paginate: (input: BodyLayoutInput, first: boolean) => Generator<Step, Result, void>,
): Generator<Step, Result, void> {
  let body = input;
  for (let next: 'notes-over' | 'ignored' | undefined = 'notes-over'; ; next = next === 'notes-over' ? 'ignored' : undefined) {
    try {
      return yield* paginate(body, body === input);
    } catch (error) {
      if (!next || !bodiesAtStoryTables.has(input) || !(error instanceof LayoutInvariantError
        || (error as { code?: unknown } | null)?.code === 'FOOTNOTE_RESERVE_EXCEEDS_FRESH_PAGE')) throw error;
      body = Object.freeze({ ...input });
      bodiesAtStoryTables.set(body, next);
    }
  }
}
