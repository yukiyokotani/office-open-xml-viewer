// @vitest-environment node
import { beforeAll, describe, expect, it } from 'vitest';
import {
  COLUMN_END,
  ENDNOTE_REFERENCE,
  MARGIN,
  P,
  PAGE_W,
  PITCH,
  layOutPages,
  loadParser,
  paragraph,
  table,
  type Direction,
  type Page,
} from './test-support/vertical-section-upright.test-support.js';

// `word-vertical-section-upright-block-table`, seventeenth set (Windows Word
// 16.0.20625, one column, tbRl and tbLrV, 18 pt line grid and none, a final
// table referring to a two-paragraph endnote, endnotes at the document end):
// the endnote separator and lines continue the flow in the strips after the
// last paragraph; the strips that meet the table start below its bottom
// edge, as body text does; below a table that leaves about 20 pt of room the
// separator lies in that room and a note line that does not fit there
// resumes 7.14 pt past the table at the column top.

beforeAll(loadParser);

/** The block extent of the page's tables: from the near edge of the first
 * to the far edge of the last, along the block axis from the block origin. */
const tablesRange = (direction: Direction, page: Page) => ({
  start: Math.min(...page.tables.map((placed) =>
    direction === 'tbRl' ? PAGE_W - MARGIN.right - placed.paintedRight : placed.paintedLeft - MARGIN.left)),
  end: Math.max(...page.tables.map((placed) =>
    direction === 'tbRl' ? PAGE_W - MARGIN.right - placed.paintedLeft : placed.paintedRight - MARGIN.left)),
});
const tablesBottom = (page: Page) => Math.max(...page.tables.map((placed) => placed.bottom));
const endnoted = (xml: string) => xml.replace('</w:p>', `${ENDNOTE_REFERENCE}</w:p>`);
const NOTE = paragraph('NOTEあいうえお').repeat(2);

describe('document-end notes beside upright tables', () => {
  for (const linePitch of [360, 0]) {
    it.each(['tbRl', 'tbLrV'] as const)(`continue in the strips after the last paragraph, below the table (%s, pitch ${linePitch})`, (direction) => {
      const pages = layOutPages(direction, [P, endnoted(table(2, 40)), '<w:p/>'], 1, linePitch, undefined, undefined,
        { endnote: NOTE });
      expect(pages).toHaveLength(1);
      const page = pages[0]!;
      const range = tablesRange(direction, page);
      const firstStrip = page.strips[0]![0]!;
      // The notes start in the strips after the last paragraph (the final
      // empty one takes the strip after the first), inside the table's
      // block range, not past its box.
      expect(page.noteStart!).toBeGreaterThan(firstStrip.block);
      expect(page.noteStart!).toBeLessThan(range.end);
      expect(page.noteLines.length).toBeGreaterThanOrEqual(2);
      // Every note line and the separator rule meeting the table start
      // below its bottom edge.
      const meeting = page.noteLines.filter((line) => line.block < range.end);
      expect(meeting.length).toBeGreaterThan(0);
      for (const line of meeting) expect(line.inlineStart).toBeGreaterThanOrEqual(tablesBottom(page) - 1e-6);
      expect(page.noteRules).toHaveLength(1);
      expect(page.noteRules[0]!.block).toBeLessThan(range.end);
      expect(page.noteRules[0]!.inlineStart).toBeGreaterThanOrEqual(tablesBottom(page) - 1e-6);
      expect(page.noteRules[0]!.inlineEnd).toBeGreaterThan(page.noteRules[0]!.inlineStart);
    });
  }

  it.each(['tbRl', 'tbLrV'] as const)('lay the separator in the room below a tall table and resume the lines past it (%s)', (direction) => {
    // Two 340 pt rows: the table leaves less room below it than a note line
    // needs but not less than the separator paragraph's least room.
    const pages = layOutPages(direction, [P, endnoted(table(2, 340)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: NOTE });
    const page = pages[0]!;
    const range = tablesRange(direction, page);
    const room = COLUMN_END - tablesBottom(page);
    expect(room).toBeGreaterThan(0);
    expect(room).toBeLessThan(2 * PITCH);
    // The separator lies in the room below the table, its rule cut to the
    // column end; the note lines, which do not fit there, resume 7.14 pt
    // past the table at the column top.
    expect(page.noteRules).toHaveLength(1);
    const rule = page.noteRules[0]!;
    expect(rule.block).toBeLessThan(range.end);
    expect(rule.inlineStart).toBeCloseTo(tablesBottom(page), 6);
    expect(rule.inlineEnd).toBeCloseTo(COLUMN_END, 6);
    expect(page.noteLines.length).toBeGreaterThanOrEqual(2);
    for (const line of page.noteLines) {
      expect(line.block).toBeGreaterThanOrEqual(range.end + 7.14 - 1e-6);
      expect(line.inlineStart).toBeCloseTo(MARGIN.top, 6);
    }
  });

  it.each(['tbRl', 'tbLrV'] as const)('start past the box where the flow already is past it (%s)', (direction) => {
    // Strips after the table that reach past its box: the notes follow them,
    // at the column top.
    const pages = layOutPages(direction, [P, endnoted(table(2, 40)), ...Array.from({ length: 14 }, () => P)], 1, 360,
      undefined, undefined, { endnote: NOTE });
    const page = pages[0]!;
    const range = tablesRange(direction, page);
    expect(page.noteStart!).toBeGreaterThanOrEqual(range.end - 1e-6);
    expect(Math.min(...page.noteLines.map((line) => line.inlineStart))).toBeLessThanOrEqual(MARGIN.top + 1e-6);
  });

  it('leaves horizontal document-end notes where they were', () => {
    const pages = layOutPages('lrTb', [P, endnoted(table(2, 40)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: NOTE });
    expect(pages).toHaveLength(1);
    expect(pages[0]!.noteLines.length).toBeGreaterThanOrEqual(2);
  });
});
