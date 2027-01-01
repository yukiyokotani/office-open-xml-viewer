import type { DocxDocument } from './document';
import type { DocxTextRunInfo } from './renderer';
import { commentAnchorPlacement, resolveCommentAnchorRunsOnPage } from './comments';
import { overlayBoxes } from './overlay-geometry';
import { visiblePoint } from './run-clip';

type ScrollBehavior = { behavior?: 'auto' | 'smooth' };

interface CommentNavigationHooks {
  document(): DocxDocument | null;
  destroyed(): boolean;
  scale(): number;
  pageWidth(page: number): number;
  currentDate(): Date | number | undefined;
  showTrackedChanges(): boolean;
  waitForLayout(doc: DocxDocument): Promise<void>;
  /** `point` (page CSS px) lies in the part of the comment that is seen. */
  select(commentId: string, page: number, point: Readonly<{ x: number; y: number }>, options?: ScrollBehavior): void;
}

/** A point of what the page shows of an anchor's `runs`: one that every clip
 * of the first visible box of its tint shows (overlay-geometry.ts
 * overlayBoxes, run-clip.ts visiblePoint). The boxes are those of the tint,
 * made from the runs together: a tab is marked beside the text it leads,
 * not over the whole height of its line. Undefined when the clips hide
 * everything. */
function shownPoint(runs: readonly Readonly<DocxTextRunInfo>[]): Readonly<{ x: number; y: number }> | undefined {
  for (const box of overlayBoxes(runs)) {
    const point = visiblePoint(box, box.clips);
    if (point) return point;
  }
  return undefined;
}

/** DOCX anchor-to-page index for application-owned comment list navigation.
 * A comment is reached where it is seen: on the page that carries its card
 * (CommentAnchorPlacement.cardPageIndex), else on the first page that shows
 * something of an anchor of it, at the first run with a visible part, and
 * at a point of that part: the middle of the run's own box may lie where a
 * clip hides it (a picture wider than its fixed cell). A run its clips hide
 * whole is not a destination. Pages are indexed in order
 * because repeated header anchors must resolve to their earliest occurrence;
 * run collection is shared by concurrent requests. */
export class DocxScrollCommentNavigation {
  private readonly pageById = new Map<string, number>();
  private readonly runsByPage = new Map<number, {
    readonly scale: number;
    readonly runs: Promise<readonly Readonly<DocxTextRunInfo>[]>;
  }>();
  private readonly indexedPages = new Set<number>();
  private frontier = 0;
  private generation = 0;

  constructor(private readonly hooks: CommentNavigationHooks) {}

  reset(): void {
    this.generation++;
    this.clearIndex();
  }

  private clearIndex(): void {
    this.pageById.clear();
    this.runsByPage.clear();
    this.indexedPages.clear();
    this.frontier = 0;
  }

  commitRuns(page: number, runs: readonly Readonly<DocxTextRunInfo>[]): void {
    this.runsByPage.set(page, { scale: this.hooks.scale(), runs: Promise.resolve(runs) });
    const doc = this.hooks.document();
    if (doc && page === this.frontier) this.indexPage(page, runs, doc.commentAnchorRanges());
  }

  private indexPage(page: number, runs: readonly Readonly<DocxTextRunInfo>[],
    anchors: ReturnType<DocxDocument['commentAnchorRanges']>): void {
    if (this.indexedPages.has(page)) return;
    for (const anchor of anchors) {
      if (!this.pageById.has(anchor.commentId)
        && overlayBoxes(resolveCommentAnchorRunsOnPage(anchor, runs, page)).length > 0) {
        this.pageById.set(anchor.commentId, page);
      }
    }
    this.indexedPages.add(page);
    while (this.indexedPages.has(this.frontier)) this.frontier++;
  }

  private async runsForPage(page: number, doc: DocxDocument):
    Promise<readonly Readonly<DocxTextRunInfo>[] | null> {
    while (!this.hooks.destroyed() && this.hooks.document() === doc) {
      const scale = this.hooks.scale();
      let entry = this.runsByPage.get(page);
      if (!entry || entry.scale !== scale) {
        const runs = doc.collectPageRuns(page, {
          width: this.hooks.pageWidth(page),
          currentDate: this.hooks.currentDate(),
          ...(this.hooks.showTrackedChanges() ? { showTrackedChanges: true } : {}),
        });
        entry = { scale, runs };
        this.runsByPage.set(page, entry);
      }
      try {
        const runs = await entry.runs;
        if (this.hooks.destroyed() || this.hooks.document() !== doc) return null;
        if (this.hooks.scale() !== scale) continue;
        return runs;
      } catch (error) {
        if (this.runsByPage.get(page) === entry) this.runsByPage.delete(page);
        // A document torn down under the request fails it; that is the
        // teardown's outcome, not an error of the navigation.
        if (this.hooks.destroyed() || this.hooks.document() !== doc) return null;
        throw error;
      }
    }
    return null;
  }

  async goToComment(commentId: string,
    opts?: { pageIndex?: number; behavior?: 'auto' | 'smooth' }): Promise<boolean> {
    if (this.hooks.destroyed()) throw new Error('DocxScrollViewer is destroyed');
    const doc = this.hooks.document();
    if (!doc || !doc.comments.some((comment) =>
      comment.id === commentId && comment.parentId === undefined)) return false;
    const generation = ++this.generation;
    const provisional = !doc.layoutComplete;
    const requestedPage = opts?.pageIndex;
    if (requestedPage !== undefined && (!Number.isInteger(requestedPage) || requestedPage < 0)) {
      return false;
    }
    const current = (): boolean => {
      if (this.hooks.destroyed()) throw new Error('DocxScrollViewer is destroyed');
      return this.hooks.document() === doc && generation === this.generation;
    };
    let target = await this.locate(commentId, requestedPage, doc, current);
    // Pages still being laid out may lack the requested page, or the comment
    // on it: a comment is published only once its whole authored extent is
    // laid out. Only the complete layout says that a comment is absent.
    if (!target && provisional && current()) {
      await this.hooks.waitForLayout(doc);
      if (!current()) return false;
      this.clearIndex();
      target = await this.locate(commentId, requestedPage, doc, current);
    }
    if (!target || !current()) return false;
    this.hooks.select(commentId, target.page, target.point, opts);
    return true;
  }

  /** Where the pages laid out so far show the comment: on `requestedPage`
   * when given, else on the page this index chooses. Undefined when they do
   * not, or once the request is no longer `current`. */
  private async locate(
    commentId: string,
    requestedPage: number | undefined,
    doc: DocxDocument,
    current: () => boolean,
  ): Promise<Readonly<{ page: number; point: Readonly<{ x: number; y: number }> }> | undefined> {
    const allAnchors = doc.commentAnchorRanges();
    const anchors = allAnchors.filter((anchor) => anchor.commentId === commentId);
    if (anchors.length === 0 || (requestedPage !== undefined && requestedPage >= doc.pageCount)) return undefined;
    let page = requestedPage;
    for (const anchor of anchors) page ??= commentAnchorPlacement(anchor)?.cardPageIndex;
    page ??= this.pageById.get(commentId);
    while (page === undefined && this.frontier < doc.pageCount) {
      const index = this.frontier;
      const runs = await this.runsForPage(index, doc);
      if (!current() || !runs) return undefined;
      this.indexPage(index, runs, allAnchors);
      page = this.pageById.get(commentId);
    }
    if (page === undefined) return undefined;
    const runs = await this.runsForPage(page, doc);
    if (!current() || !runs) return undefined;
    for (const anchor of anchors) {
      const point = shownPoint(resolveCommentAnchorRunsOnPage(anchor, runs, page));
      if (point) return { page, point };
    }
    return undefined;
  }

  destroy(): void { this.reset(); }
}
