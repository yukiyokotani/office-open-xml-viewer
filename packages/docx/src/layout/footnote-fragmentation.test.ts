import { describe, expect, it } from 'vitest';
import { createFootnotePartitioner, partitionFootnote } from './footnote-fragmentation.js';
import type { NoteLayout, NoteSeparatorLayout, ParagraphLayout } from './types.js';
import { deepFreezePlainData } from './plain-data.js';

const source = { story: 'footnote' as const, storyInstance: '7', path: [0] };

/** A note of one paragraph of four 10pt lines below a 6pt separator, cut at
 * any line. */
function note(pageIndex: number): NoteLayout {
  const bounds = { xPt: 0, yPt: 6, widthPt: 180, heightPt: 40 };
  const paragraph = {
    kind: 'paragraph', id: `footnote:7:page:${pageIndex}:paragraph`, source,
    flowDomainId: `notes:page:${pageIndex}:footnote:7`, ordinaryFlow: true,
    flowBounds: bounds, inkBounds: bounds, advancePt: 40,
    spacing: { beforePt: 0, afterPt: 0 }, contextualSpacing: false, noteWidowControlOff: true,
    borders: [], resources: [], drawings: [], textBoxes: [], events: [], exclusions: [],
    lines: Array.from({ length: 4 }, (_, index) => ({
      range: { start: index, end: index + 1 },
      bounds: { xPt: 0, yPt: 6 + index * 10, widthPt: 20, heightPt: 10 },
      baselinePt: 14 + index * 10, advancePt: 10,
      placements: [{
        kind: 'text' as const, range: { start: index, end: index + 1 },
        origin: { xPt: 0, yPt: 14 + index * 10 },
        bounds: { xPt: 0, yPt: 6 + index * 10, widthPt: 20, heightPt: 10 },
        advancePt: 20, decorations: [],
      }],
    })),
  } as unknown as ParagraphLayout;
  return {
    kind: 'note', id: `footnote:7:page:${pageIndex}`, source,
    flowDomainId: `notes:page:${pageIndex}`, ordinaryFlow: true,
    flowBounds: { xPt: 0, yPt: 0, widthPt: 180, heightPt: 46 },
    inkBounds: { xPt: 0, yPt: 0, widthPt: 180, heightPt: 46 },
    advancePt: 46, separator: [],
    story: {
      story: 'footnote', blocks: [paragraph], flowBounds: bounds,
      inkBounds: bounds, advancePt: 40, diagnostics: [],
    },
  };
}

function notice(advancePt: number): NoteSeparatorLayout {
  const bounds = { xPt: 0, yPt: 0, widthPt: 180, heightPt: advancePt };
  const source = { story: 'footnote' as const, storyInstance: 'reserved:continuation-notice', path: [] };
  return deepFreezePlainData({
    role: 'continuationNotice', source, flowBounds: bounds, advancePt,
    paragraph: {
      kind: 'paragraph', id: 'notice', source: { ...source, path: [0] }, flowDomainId: 'notice',
      ordinaryFlow: true, flowBounds: bounds, inkBounds: bounds, advancePt,
      spacing: { beforePt: 0, afterPt: 0 }, contextualSpacing: false, lines: [],
      borders: [], resources: [], drawings: [], textBoxes: [], events: [], exclusions: [],
    } as unknown as ParagraphLayout,
  }) as NoteSeparatorLayout;
}

describe('page-bottom footnote continuation', () => {
  it('retains an indivisible over-band line and its notice, then resumes every remaining line once', () => {
    const original = note(0);
    const paragraph = original.story.blocks[0] as ParagraphLayout;
    const lines = paragraph.lines.map((line, index) => ({ ...line,
      advancePt: index === 0 ? 120 : 10,
      bounds: { ...line.bounds, yPt: index === 0 ? 6 : 126 + (index - 1) * 10,
        heightPt: index === 0 ? 120 : 10 },
    }));
    const bounds = { ...paragraph.flowBounds, heightPt: 150 };
    const acquired: NoteLayout = { ...original, advancePt: 156,
      flowBounds: { ...original.flowBounds, heightPt: 156 },
      story: { ...original.story, advancePt: 150, blocks: [{ ...paragraph,
        flowBounds: bounds, inkBounds: bounds, advancePt: 150, lines }] },
    };
    expect(partitionFootnote(acquired, null, 80)).toBeNull();
    const head = createFootnotePartitioner(() => true)(acquired, null, 80, () => notice(4), 'overflow')!;
    expect(head.fragment.advancePt).toBe(130);
    expect(head.fragment.trailing?.advancePt).toBe(4);
    const tail = partitionFootnote(acquired, head.nextCursor, 80)!;
    expect(tail.nextCursor).toBeNull();
    expect([head, tail].flatMap(part => part.fragment.story.blocks.flatMap(block =>
      block.kind === 'paragraph' ? block.lines.map(line => line.range.start) : []))).toEqual([0, 1, 2, 3]);
  });

  it('does not rescan a retained long paragraph for every continuation page', () => {
    const total = 2_000;
    let advanceReads = 0;
    const original = note(0);
    const paragraph = original.story.blocks[0] as ParagraphLayout;
    const line = paragraph.lines[0]!;
    const lines = Array.from({ length: total }, (_, index) => ({
      ...line, range: { start: index, end: index + 1 },
      bounds: { ...line.bounds, yPt: 6 + index * 10 }, baselinePt: 14 + index * 10,
      get advancePt() { advanceReads++; return 10; },
      placements: [{ ...line.placements[0]!, range: { start: index, end: index + 1 },
        sourceRunIndex: 0 }],
    }));
    const bounds = { ...paragraph.flowBounds, heightPt: total * 10 };
    const block = deepFreezePlainData({ ...paragraph, lines, advancePt: total * 10, flowBounds: bounds });
    const acquired = deepFreezePlainData({ ...original, advancePt: total * 10 + 6,
      flowBounds: { ...original.flowBounds, heightPt: total * 10 + 6 },
      story: { ...original.story, advancePt: total * 10, flowBounds: bounds,
        blocks: [block] },
    }) as NoteLayout;
    advanceReads = 0;
    const partition = createFootnotePartitioner();
    let cursor = null;
    const retained: number[] = [];
    do {
      const result = partition(acquired, cursor, 106);
      if (!result) throw new Error('Expected source progress');
      retained.push(...result.fragment.story.blocks.flatMap(block => block.kind === 'paragraph'
        ? block.lines.map(line => line.range.start) : []));
      cursor = result.nextCursor;
    } while (cursor);
    expect(retained).toEqual(Array.from({ length: total }, (_, index) => index));
    // Includes indexing and retained-fragment finalization. This bound detects
    // whole-source work per page without a machine-dependent timing threshold.
    expect(advanceReads).toBeLessThan(total * 25);
  });

  it('shares a placed slice between trials only while its cut, position and occurrence are equal', () => {
    const slices = (acquired: NoteLayout, capacityPt: number, partition = createFootnotePartitioner()) =>
      partition(acquired, null, capacityPt)!.fragment.story.blocks[0] as ParagraphLayout;
    // Pagination acquires each note paragraph as its own sealed root.
    const draft = note(0);
    const sealed: NoteLayout = { ...draft, story: { ...draft.story,
      blocks: [deepFreezePlainData(draft.story.blocks[0] as ParagraphLayout) as ParagraphLayout] } };
    const partition = createFootnotePartitioner();
    const first = slices(sealed, 26, partition);
    expect(first.lines).toHaveLength(2);
    // Another capacity with the same cut: the trial of a later body line.
    expect(slices(sealed, 29, partition)).toBe(first);
    // Another cut, another story position and another note of the same block.
    expect(slices(sealed, 36, partition)).toEqual(slices(sealed, 36));
    const moved = { ...sealed, story: { ...sealed.story, flowBounds: { ...sealed.story.flowBounds, yPt: 9 } } };
    const renamed = { ...sealed, id: 'footnote:7:again' };
    const elsewhere = { ...sealed, flowDomainId: 'notes:page:1' };
    for (const changed of [moved, renamed, elsewhere]) {
      slices(sealed, 26, partition);
      expect(slices(changed, 26, partition)).toEqual(slices(changed, 26));
    }
    // Two continuations that end at the same line but resume at different ones.
    const resume = (start: number) => partitionFootnote(sealed, null, 6 + start * 10)!.nextCursor!;
    const continued = (start: number, capacityPt: number, using = createFootnotePartitioner()) =>
      using(sealed, resume(start), capacityPt)!.fragment.story.blocks[0] as ParagraphLayout;
    const lineStarts = (slice: ParagraphLayout) => slice.lines.map(line => line.range.start);
    expect(lineStarts(continued(1, 26, partition))).toEqual([1, 2]);
    expect(lineStarts(continued(2, 16, partition))).toEqual([2]);
    expect(continued(2, 16, partition)).toEqual(continued(2, 16));
    // A caller graph that is not sealed may change between two trials.
    const mutable = note(0);
    slices(mutable, 26, partition);
    (mutable.story.blocks[0] as { styleId?: string }).styleId = 'changed';
    expect(slices(mutable, 26, partition).styleId).toBe('changed');
  });

  it('retains each source line exactly once across a page boundary', () => {
    const first = partitionFootnote(note(0), null, 27)!;
    expect(first.nextCursor).not.toBeNull();
    expect(first.fragment.story.blocks[0]?.kind).toBe('paragraph');
    expect(first.fragment.advancePt).toBe(26);
    const second = partitionFootnote(note(1), first.nextCursor, 100)!;
    expect(second.nextCursor).toBeNull();
    const ranges = [first.fragment, second.fragment].flatMap((part) =>
      part.story.blocks.flatMap((block) => block.kind === 'paragraph'
        ? block.lines.map((line) => line.range.start) : []));
    expect(ranges).toEqual([0, 1, 2, 3]);
    expect(second.fragment.flowDomainId).toBe('notes:page:1');
  });

  it('keeps fractional line gaps and before/after ownership at a capacity boundary', () => {
    const original = note(0);
    const paragraph = original.story.blocks[0] as ParagraphLayout;
    const block = deepFreezePlainData({ ...paragraph, advancePt: 46,
      flowBounds: { ...paragraph.flowBounds, heightPt: 46 },
      spacing: { beforePt: 2, afterPt: 3 },
      lines: paragraph.lines.map((line, index) => ({ ...line, advancePt: 10.1,
        bounds: { ...line.bounds, yPt: 8 + index * 10.3, heightPt: 10.1 },
      })),
    });
    const acquired = { ...original, advancePt: 52,
      flowBounds: { ...original.flowBounds, heightPt: 52 },
      story: { ...original.story, blocks: [block], advancePt: 46 },
    } as NoteLayout;
    const partition = createFootnotePartitioner();
    const first = partition(acquired, null, 28.4)!;
    expect(first.nextCursor?.lineIndex).toBe(2);
    expect(first.fragment.advancePt).toBeCloseTo(28.4);
    expect(partition(acquired, null, 28.3)!.nextCursor?.lineIndex).toBe(1);
    const last = partition(acquired, first.nextCursor, 29.4)!;
    expect(last.nextCursor).toBeNull();
    expect(last.fragment.advancePt).toBeCloseTo(29.4);
    expect(last.fragment.story.blocks[0]?.kind === 'paragraph'
      && last.fragment.story.blocks[0].spacing).toEqual({ beforePt: 0, afterPt: 3 });
  });

  it('relocates a reference if no note line can fit', () => {
    expect(partitionFootnote(note(0), null, 15)).toBeNull();
  });

  it('rejects a changed continuation width before a line cursor can skip text', () => {
    const first = partitionFootnote(note(0), null, 27)!;
    const second = { ...note(1), flowBounds: { ...note(1).flowBounds, widthPt: 160 } };
    expect(() => partitionFootnote(second, first.nextCursor, 100)).toThrow(/different text widths/);
  });

  it('keeps a fitting note whole', () => {
    const whole = partitionFootnote(note(0), null, 46)!;
    expect(whole.nextCursor).toBeNull();
    expect(whole.fragment.advancePt).toBe(46);
  });

  it('preserves independently positioned paragraphs whole instead of folding their frame as a margin', () => {
    const original = note(0);
    const acquired = { ...original, story: { ...original.story,
      blocks: original.story.blocks.map(block => ({ ...block, ordinaryFlow: false })),
    } } as NoteLayout;
    expect(partitionFootnote(acquired, null, 46)?.fragment).toBe(acquired);
    expect(partitionFootnote(acquired, null, 27)).toBeNull();
  });

  it('retains a trailing empty paragraph when it continues alone', () => {
    const original = note(0);
    const empty = {
      ...original.story.blocks[0],
      id: 'empty', source: { ...source, path: [1] }, lines: [],
      flowBounds: { xPt: 0, yPt: 46, widthPt: 180, heightPt: 11 },
      inkBounds: { xPt: 0, yPt: 46, widthPt: 180, heightPt: 11 },
      advancePt: 11,
    } as ParagraphLayout;
    const story = {
      ...original.story,
      blocks: [original.story.blocks[0]!, empty],
      advancePt: 51,
      flowBounds: { ...original.story.flowBounds, heightPt: 51 },
    };
    const acquired: NoteLayout = {
      ...original, story, advancePt: 57,
      flowBounds: { ...original.flowBounds, heightPt: 57 },
    };
    const first = partitionFootnote(acquired, null, 46)!;
    expect(first.nextCursor).not.toBeNull();
    const second = partitionFootnote(acquired, first.nextCursor, 100)!;
    expect(second.nextCursor).toBeNull();
    expect(second.fragment.story.blocks.map((block) => block.source.path)).toEqual([[1]]);
  });

  it('reserves a measured continuation notice only on a continuing fragment', () => {
    let acquisitions = 0;
    const provider = () => { acquisitions += 1; return notice(8); };
    const intact = partitionFootnote(note(0), null, 46, provider)!;
    expect(intact.nextCursor).toBeNull();
    expect(intact.fragment.trailing).toBeUndefined();
    expect(acquisitions).toBe(0);
    // Three lines fit without the notice (36pt); its 8pt reserve leaves two.
    const first = partitionFootnote(note(0), null, 37, provider)!;
    expect(first.nextCursor?.lineIndex).toBe(2);
    expect(first.fragment.advancePt).toBe(34);
    expect(first.fragment.trailing).toMatchObject({
      role: 'continuationNotice', advancePt: 8, flowBounds: { yPt: 26, heightPt: 8 },
      paragraph: { flowDomainId: 'notes:page:0', flowBounds: { yPt: 26 } },
    });
    // The page occurrence is projected under the continuing note's identity.
    expect(first.fragment.trailing?.paragraph?.id.startsWith('footnote:7:page:0:notice')).toBe(true);
    const last = partitionFootnote(note(1), first.nextCursor, 100, provider)!;
    expect(last.nextCursor).toBeNull();
    expect(last.fragment.trailing).toBeUndefined();
    // A notice that leaves no real note line relocates the reference rather
    // than retaining a separator/notice-only fragment.
    expect(partitionFootnote(note(0), null, 23, provider)).toBeNull();
    // An empty or hidden notice story owns no advance.
    expect(partitionFootnote(note(0), null, 37, () => null)!.fragment.advancePt).toBe(36);
  });
});

describe('widow control in a continued footnote (§17.3.1.44)', () => {
  /** The note of `note()` with paragraphs of `counts` lines, widow control on. */
  const widowNote = (counts: readonly number[], story: 'footnote' | 'endnote' = 'footnote'): NoteLayout => {
    const original = note(0);
    const { noteWidowControlOff: _off, ...paragraph } = original.story.blocks[0] as ParagraphLayout;
    const line = paragraph.lines[0]!;
    let top = 6;
    const blocks = counts.map((count, path) => {
      const yPt = top;
      top += count * 10;
      const bounds = { ...paragraph.flowBounds, yPt, heightPt: count * 10 };
      return { ...paragraph, id: `p${path}`, source: { ...paragraph.source, path: [path] },
        flowBounds: bounds, inkBounds: bounds, advancePt: count * 10,
        lines: Array.from({ length: count }, (_, index) => ({ ...line,
          range: { start: index, end: index + 1 },
          bounds: { ...line.bounds, yPt: yPt + index * 10 }, baselinePt: yPt + 8 + index * 10 })) } as ParagraphLayout;
    });
    return { ...original, source: { ...original.source, story }, advancePt: top,
      flowBounds: { ...original.flowBounds, heightPt: top },
      story: { ...original.story, blocks, advancePt: top - 6 } };
  };
  /** Lines of the note on each page: `rooms` lines on it, then all the rest. */
  const split = (acquired: NoteLayout, ...rooms: number[]): number[] | null => {
    const parts: number[] = [];
    let cursor = null as Parameters<typeof partitionFootnote>[1];
    for (const room of [...rooms, 100]) {
      const part = partitionFootnote(acquired, cursor, 6 + room * 10);
      if (!part) return null;
      parts.push(part.fragment.story.blocks.reduce((sum, block) =>
        sum + (block.kind === 'paragraph' ? block.lines.length : 0), 0));
      cursor = part.nextCursor;
      if (!cursor) break;
    }
    return parts;
  };

  it.each([
    { counts: [8], rooms: [7], parts: [6, 2] },
    { counts: [8], rooms: [6], parts: [6, 2] },
    { counts: [8], rooms: [2], parts: [2, 6] },
    { counts: [8], rooms: [3, 4], parts: [3, 3, 2] },
    { counts: [8], rooms: [1], parts: null },
    { counts: [3], rooms: [2], parts: null },
    { counts: [2, 6], rooms: [3], parts: [2, 6] },
    { counts: [1, 1, 1], rooms: [1], parts: [1, 2] },
  ])('leaves two lines and takes two: $counts lines, room for $rooms', ({ counts, rooms, parts }) => {
    expect(split(widowNote(counts), ...rooms)).toEqual(parts);
  });

  it('takes the least part of a note at two lines, or the whole of three', () => {
    const least = (counts: readonly number[]) =>
      partitionFootnote(widowNote(counts), null, 0, undefined, 'minimum')!.fragment.advancePt;
    expect([[8], [3], [2], [1, 8]].map(least)).toEqual([26, 36, 26, 16]);
  });

  it('keeps one line of a note where the page holds no two', () => {
    const recovered = createFootnotePartitioner(() => true)(widowNote([8]), null, 10, undefined, 'overflow')!;
    expect(recovered.nextCursor?.lineIndex).toBe(1);
  });

  it('leaves the breaks of endnotes', () => {
    expect(split(widowNote([8], 'endnote'), 7)).toEqual([7, 1]);
  });
});
