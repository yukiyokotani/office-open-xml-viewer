import { LayoutInvariantError } from './diagnostics.js';
import type { PageNoteFlow, PageNoteSource } from './page-note-area.js';

/** Internal control transfer to the live page's immutable source checkpoint. */
export class PageNoteReplay extends Error {}

type NoteAreaBuilder = (sources: readonly PageNoteSource[], capacityPt: number, balanced: boolean,
  retainAllHeads?: boolean) => PageNoteFlow;

interface NoteAreaSearch {
  readonly baseSources: readonly PageNoteSource[];
  readonly baseRequired: readonly string[];
  readonly baseArea: PageNoteFlow;
  readonly addedIds: readonly string[];
  lowerPt: number;
  upperPt: number;
  capacityPt: number;
  best?: PageNoteFlow;
  finalizing: boolean;
  /** The balanced area lost a reference: the page keeps `best` unbalanced. */
  unbalanced?: true;
  readonly outcomes: Map<number, boolean>;
}

const NOTHING_BEHIND = Object.freeze({ recovery: false, ids: () => Object.freeze([]) });

/** A single live page's note-space transaction. No preceding page or body
 * prefix is retained here. Trial acceptance is grounded by actual committed
 * reference occurrences, never speculative shaping or a source flag. Trials
 * stop as soon as their last required reference commits; rejection happens
 * before advancing the physical page. The caller replays that page through
 * its ordinary body paginator and shares its acquisition/work ledgers.
 *
 * A later ordinary reference is deferred while an earlier reference's trial
 * is unresolved. Mandatory keep/widow-unit references instead join one trial:
 * rejecting that group relocates the same unit the body selector requires.
 */
export class PageNoteController {
  private sources: readonly PageNoteSource[];
  private required: readonly string[] = [];
  private readonly actual = new Set<string>();
  private readonly blocked = new Set<string>();
  /** Every reference that was turned down, also while it is tried again. */
  private readonly refused = new Set<string>();
  private readonly incoming: ReadonlySet<string>;
  private search: NoteAreaSearch | undefined;
  private evaluations = 0;
  private retained: PageNoteFlow;

  constructor(
    sources: readonly PageNoteSource[],
    private readonly maximumPt: number,
    private readonly build: NoteAreaBuilder,
    private readonly allowContinuation: boolean,
    private readonly recoveryAllowed: (ids: readonly string[]) => boolean = () => false,
    private readonly capacityFailure: (ids: readonly string[], error: Error) => never = (_ids, error) => { throw error; },
    /** The waiting notes queued behind `sources`, which the page cannot
     * reach: whether any holds a recovery permission, and their ids. They
     * count wherever the whole queue does (`committed`, `evaluate`). */
    private readonly behind: Readonly<{ recovery: boolean; ids: () => readonly string[] }> = NOTHING_BEHIND,
  ) {
    this.sources = sources;
    this.incoming = new Set(sources.map(source => source.id));
    this.retained = this.evaluate(maximumPt, true);
    this.resetActual();
  }

  get area(): PageNoteFlow { return this.retained; }
  private forcedHeads = false;
  get hasForcedHeads(): boolean { return this.forcedHeads; }

  private rowCut = false;
  /** The table row that starts the page is cut beside the notes, also within
   * its minimum height: no trial placed them below that minimum. Not beside
   * forced heads, whose references the page keeps with their rows. */
  get cutsFirstRow(): boolean { return this.rowCut && !this.forcedHeads; }
  /** The page holds the rows above the first note that it turned down. */
  get holdsPartOfRows(): boolean { return this.rowCut; }

  /** The most references of the present group that one trial placed. */
  private reached: readonly string[] = [];
  /** The part of the last rejected group to try next: those that a trial
   * placed or the first half, whichever is more. Empty after a group of one. */
  private smaller: readonly string[] = [];
  /** Turned-down references to try again once the smaller group is settled. */
  private waiting: readonly string[] = [];

  /** Tries the notes of the page's first rows again beside a cut of the row,
   * then ever smaller groups of them: a page holds the notes of the rows that
   * stay on it, and the other rows go on with theirs. */
  retryBesideCutRow(ids: readonly string[]): void {
    const group = this.rowCut ? this.smaller : ids;
    if (group.length === 0 || !this.turnsDown(ids)) return;
    this.rowCut = true;
    this.smaller = [];
    group.forEach(id => this.blocked.delete(id));
    this.waiting = ids.filter(id => this.blocked.has(id));
    throw new PageNoteReplay();
  }

  /** Whether the page has turned down the note of one of these references. */
  turnsDown(ids: readonly string[]): boolean { return ids.some(id => this.blocked.has(id)); }

  private settle(): void {
    this.search = undefined;
    this.waiting.forEach(id => this.blocked.delete(id));
    this.waiting = [];
  }

  private reach(placed: ReadonlySet<string>): void {
    const ids = this.search!.addedIds.filter(id => placed.has(id));
    if (ids.length > this.reached.length) this.reached = ids;
  }

  /** Reset only the page's real-reference journal before replay. Incoming
   * fragments own this page without requiring another body reference. */
  resetActual(): readonly string[] {
    this.actual.clear();
    for (const chunk of this.retained.chunks) {
      if (this.incoming.has(chunk.layout.source.storyInstance)) this.actual.add(chunk.layout.source.storyInstance);
    }
    return Object.freeze([...this.actual]);
  }

  /** False asks the ordinary selector to relocate this reference. New plans
   * throw PageNoteReplay so every column sees their common reserve. */
  discover(ids: readonly string[], mandatoryUnit: boolean): boolean {
    if (this.turnsDown(ids)) return false;
    const known = new Set(this.sources.map(source => source.id));
    const added = [...new Set(ids)].filter(id => !known.has(id));
    if (added.length === 0) return true;
    if (this.search && !mandatoryUnit) return false;
    const prior = this.search;
    if (!prior) this.reached = this.smaller = [];
    const baseSources = prior?.baseSources ?? this.sources;
    const baseRequired = prior?.baseRequired ?? this.required;
    const baseArea = prior?.baseArea ?? this.retained;
    this.sources = Object.freeze([...this.sources, ...added.map(id => Object.freeze({ id, cursor: null }))]);
    this.required = Object.freeze([...this.required, ...added]);
    this.search = {
      baseSources, baseRequired, baseArea,
      addedIds: Object.freeze([...(prior?.addedIds ?? []), ...added]),
      lowerPt: 0, upperPt: this.maximumPt, capacityPt: this.maximumPt, finalizing: false, outcomes: new Map(),
    };
    const first = this.evaluate(this.maximumPt, false);
    // A source-ordered prefix unable to reach every required head at full
    // capacity cannot coexist with this reference unit on this page.
    if (!this.containsRequired(first)) {
      this.reach(new Set(first.chunks.map(chunk => chunk.layout.source.storyInstance)));
      return this.rejectGroup();
    }
    this.retained = first;
    throw new PageNoteReplay();
  }

  committed(ids: readonly string[]): void {
    // A fresh-region body selector can force an indivisible reference unit
    // after ordinary admission rejects it. That is permission for overflow,
    // never permission to commit references without their note content.
    // Replay with every required head retained; subsequent pages own tails.
    const heads = this.recoveryAllowed(ids)
      ? new Set(this.retained.chunks.map(chunk => chunk.layout.source.storyInstance)) : undefined;
    if (heads && ids.some(id => !heads.has(id))) {
      if (!ids.every(id => heads.has(id) || this.refused.has(id))) {
        throw new Error('A committed reference has no retained note head');
      }
      const known = new Set(this.sources.map(source => source.id));
      this.sources = Object.freeze([...this.sources,
        ...ids.filter(id => !known.has(id)).map(id => Object.freeze({ id, cursor: null }))]);
      this.required = Object.freeze([...new Set([...this.required, ...ids])]);
      this.retained = this.build(this.sources, this.maximumPt, false, true);
      this.forcedHeads = true;
      const retainedHeads = new Set(this.retained.chunks.map(chunk => chunk.layout.source.storyInstance));
      if (!this.required.every(id => retainedHeads.has(id))) throw new Error('Overflow omitted a required note head');
      ids.forEach(id => this.blocked.delete(id));
      throw new PageNoteReplay();
    }
    ids.forEach(id => this.actual.add(id));
    const search = this.search;
    if (!search || !this.required.every(id => this.actual.has(id))) return;
    // The builder uses unbalanced recovery flow for the entire queue,
    // including incoming tails. Once every body reference commits, another
    // trial would only repartition that recovered source to balance it.
    if (this.behind.recovery || this.recoveryAllowed(this.sources.map(source => source.id))) {
      this.settle();
      return;
    }
    if (search.finalizing) {
      this.settle();
      return;
    }
    search.outcomes.set(this.retained.heightPt, true);
    search.best = this.retained;
    search.lowerPt = search.capacityPt;
    if (search.capacityPt === this.maximumPt) this.finalizeSearch();
    this.nextTrial();
  }

  beforePageClose(): void {
    const search = this.search;
    if (!search) return;
    // The body can flow differently in the balanced area than in the trial
    // that this area was chosen from: around floats, or where a lower reserve
    // lets a row take a reference more.
    if (search.finalizing) {
      if (search.best && !search.unbalanced) {
        search.unbalanced = true;
        this.retained = search.best;
        throw new PageNoteReplay();
      }
      throw new LayoutInvariantError('NON_CONVERGENCE', 'Balanced page note area lost an admitted reference');
    }
    this.reach(this.actual);
    search.outcomes.set(this.retained.heightPt, false);
    search.upperPt = search.capacityPt;
    this.nextTrial();
  }

  private containsRequired(area: PageNoteFlow): boolean {
    if (!this.allowContinuation && area.remaining.length > 0) return false;
    const heads = new Set(area.chunks.map(chunk => chunk.layout.source.storyInstance));
    return this.required.every(id => heads.has(id));
  }

  private evaluate(capacityPt: number, balanced: boolean): PageNoteFlow {
    // Resource policy, shared by all reference groups on this one page. Work
    // credits are not restored when body/source state rolls back.
    if (++this.evaluations > 1024) this.capacityFailure([...this.sources.map(source => source.id), ...this.behind.ids()],
      new Error('Page note planning exceeded its operational evaluation limit'));
    return this.build(this.sources, capacityPt, balanced);
  }

  private nextTrial(): never {
    const search = this.search!;
    for (;;) {
      const middlePt = search.lowerPt + (search.upperPt - search.lowerPt) / 2;
      if (middlePt === search.lowerPt || middlePt === search.upperPt) this.finalizeSearch();
      search.capacityPt = middlePt;
      const trial = this.evaluate(middlePt, false);
      if (!this.containsRequired(trial)) {
        search.lowerPt = middlePt;
        continue;
      }
      // Body acquisition observes only the common reserve, not how this
      // source prefix is distributed inside the independent note story. An
      // exactly repeated reserve reuses its actual-reference verdict; no
      // nearby height or different required-reference group is inferred.
      const known = search.outcomes.get(trial.heightPt);
      if (known !== undefined) {
        if (known) { search.best = trial; search.lowerPt = middlePt; }
        else search.upperPt = middlePt;
        continue;
      }
      this.retained = trial;
      throw new PageNoteReplay();
    }
  }

  private finalizeSearch(): never {
    const search = this.search!;
    if (!search.best) return this.rejectGroup();
    this.retained = this.evaluate(search.best.heightPt, true);
    if (!this.containsRequired(this.retained)) throw new Error('Balanced page note area lost a required note head');
    search.finalizing = true;
    throw new PageNoteReplay();
  }

  private rejectGroup(): never {
    const search = this.search!;
    const half = search.addedIds.slice(0, search.addedIds.length / 2);
    // Without continuation a trial can reach every reference and still leave a
    // rest of their notes. The same group would then be tried again forever.
    this.smaller = this.reached.length > half.length && this.reached.length < search.addedIds.length
      ? this.reached : half;
    for (const id of search.addedIds) {
      this.blocked.add(id);
      this.refused.add(id);
    }
    this.waiting = [];
    this.sources = search.baseSources;
    this.required = search.baseRequired;
    this.retained = search.baseArea;
    this.search = undefined;
    throw new PageNoteReplay();
  }
}
