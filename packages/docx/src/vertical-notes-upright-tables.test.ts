// @vitest-environment node
import { beforeAll, describe, expect, it } from 'vitest';
import {
  COLUMN_END,
  ENDNOTE_REFERENCE,
  anchoredRectangle,
  FOOTNOTE_REFERENCE,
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

  it.each(['tbRl', 'tbLrV'] as const)('wrap notes starting in the text clearance past the table (%s)', (direction) => {
    // The flow ends past the table's far edge but inside its text exclusion
    // (the 7.14 pt clearance): the separator still meets the exclusion and
    // starts below the table.
    // No line grid; eighteen empty paragraphs and a 1 pt exact one end the
    // flow there.
    const body = [P, endnoted(table(2, 40)), ...Array.from({ length: 18 }, () => '<w:p/>'),
      '<w:p><w:pPr><w:spacing w:line="20" w:lineRule="exact"/></w:pPr></w:p>'];
    const pages = layOutPages(direction, body, 1, 0, undefined, undefined,
      { endnote: paragraph('NOTE1') + paragraph('NOTE2') });
    const page = pages[0]!;
    expect(page.noteRules).toHaveLength(1);
    expect(page.noteRules[0]!.inlineStart).toBeGreaterThanOrEqual(tablesBottom(page) - 1e-6);
  });

  it.each(['tbRl', 'tbLrV'] as const)('continue a long note cut beside the table on the next page (%s)', (direction) => {
    // The note's first page lays it out around the table; its cut holds for
    // that layout only, and the next page, which has no table, continues it
    // from its source.
    const pages = layOutPages(direction, [P, endnoted(table(2, 40)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: paragraph('あ'.repeat(1800)) });
    expect(pages.length).toBeGreaterThanOrEqual(2);
    expect(pages[0]!.noteLines.length).toBeGreaterThan(0);
    expect(pages[1]!.noteLines.length).toBeGreaterThan(0);
    const range = tablesRange(direction, pages[0]!);
    for (const line of pages[0]!.noteLines.filter((line) => line.block < range.end)) {
      expect(line.inlineStart).toBeGreaterThanOrEqual(tablesBottom(pages[0]!) - 1e-6);
    }
  });

  it.each(['tbRl', 'tbLrV'] as const)('start a note holding a table past the box (%s)', (direction) => {
    // A note table is placed by its own admission, which takes no upright
    // exclusion: the note keeps the box clear (library policy).
    const noteTable = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
      + '<w:tr><w:trPr><w:trHeight w:val="800" w:hRule="atLeast"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>'
      + `${paragraph('N')}</w:tc></w:tr></w:tbl>${paragraph('')}`;
    const pages = layOutPages(direction, [P, endnoted(table(2, 40)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: noteTable });
    expect(pages).toHaveLength(1);
    const page = pages[0]!;
    expect(page.noteStart).not.toBeNull();
    expect(page.noteStart!).toBeGreaterThanOrEqual(tablesRange(direction, page).end - 1e-6);
  });

  it.each(['tbRl', 'tbLrV'] as const)('start a shaded note past the box (%s)', (direction) => {
    // Paragraph shading paints the paragraph's whole band, not only the
    // room its lines take beside the table: the note keeps the box clear.
    const shaded = NOTE.replace(/<w:pPr>/g, '<w:pPr><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>');
    const pages = layOutPages(direction, [P, endnoted(table(2, 40)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: shaded });
    const page = pages[0]!;
    expect(page.noteStart!).toBeGreaterThanOrEqual(tablesRange(direction, page).end - 1e-6);
  });

  it.each(['tbRl', 'tbLrV'] as const)('move a note that no room beside the table holds on, not past the page (%s)', (direction) => {
    // Two columns, mode 14: a 440 pt-wide table of one 700 pt row leaves
    // the notes' column little room; two note lines of exactly 70 pt fit
    // none of it and move on instead of overflowing the page.
    const wide = endnoted(table(1, 700).replace(/w:w="1440"/g, 'w:w="4400"').replace(/w:w="2160"/g, 'w:w="4400"'));
    const line = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="1400" w:lineRule="exact"/></w:pPr>'
      + '<w:r><w:t>note</w:t></w:r></w:p>';
    const pages = layOutPages(direction, [wide, '<w:p/>'], 2, 360, undefined, undefined,
      { endnote: line.repeat(2), compatibilityMode: 14 });
    const blockExtent = PAGE_W - MARGIN.left - MARGIN.right;
    expect(pages.reduce((sum, page) => sum + page.noteLines.length, 0)).toBe(2);
    for (const page of pages) {
      for (const noteLine of page.noteLines) expect(noteLine.block + 70).toBeLessThanOrEqual(blockExtent + 1e-6);
    }
  });

  it.each(['tbRl', 'tbLrV'] as const)('wrap a separator with text around a tall table (%s)', (direction) => {
    // A separator story with a large character after its mark: only a bare
    // mark is laid out in the room below the table; this one wraps like
    // text and stays inside the column.
    const separator = '<w:p><w:r><w:separator/></w:r><w:r><w:rPr><w:sz w:val="48"/></w:rPr><w:t>※</w:t></w:r></w:p>';
    const pages = layOutPages(direction, [P, endnoted(table(2, 340)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: NOTE, endnoteSeparator: separator });
    const page = pages[0]!;
    expect(page.separatorLines.length).toBeGreaterThan(0);
    for (const line of page.separatorLines) {
      expect(line.inlineStart).toBeGreaterThanOrEqual(MARGIN.top - 1e-6);
      expect(line.inlineEnd).toBeLessThanOrEqual(COLUMN_END + 1e-6);
    }
    for (const rule of page.noteRules) expect(rule.inlineEnd).toBeLessThanOrEqual(COLUMN_END + 1e-6);
  });

  const separatorTable = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
    + '<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>';
  for (const [name, separator] of [
    ['bordered', '<w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="16" w:space="0" w:color="auto"/></w:pBdr></w:pPr>'
      + '<w:r><w:separator/></w:r></w:p>'],
    ['table-holding', `<w:p><w:r><w:separator/></w:r></w:p>${separatorTable}`],
  ] as const) {
    it.each(['tbRl', 'tbLrV'] as const)(`start notes with a ${name} separator past the box (%s)`, (direction) => {
      // A separator that paints its whole band, or that leaves the library's
      // scalar rule, does not flow around the table: the notes keep the box
      // clear (library policy).
      const pages = layOutPages(direction, [P, endnoted(table(2, 40)), '<w:p/>'], 1, 360, undefined, undefined,
        { endnote: NOTE, endnoteSeparator: separator });
      const page = pages[0]!;
      expect(page.noteStart!).toBeGreaterThanOrEqual(tablesRange(direction, page).end - 1e-6);
    });
  }

  it.each(['tbRl', 'tbLrV'] as const)('keep endnotes and beneath-text footnotes past the box (%s)', (direction) => {
    // Footnotes beneath the text follow the page's endnotes: both keep the
    // box clear (library policy).
    const body = endnoted(table(2, 40)).replace('</w:p>', `${FOOTNOTE_REFERENCE}</w:p>`);
    const pages = layOutPages(direction, [P, body, '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: NOTE, footnote: NOTE, footnotesBeneathText: true });
    const page = pages[0]!;
    expect(page.noteStarts.length).toBeGreaterThanOrEqual(2);
    for (const start of page.noteStarts) expect(start).toBeGreaterThanOrEqual(tablesRange(direction, page).end - 1e-6);
  });

  it.each([
    ['tbRl', ''], ['tbLrV', ''], ['tbRl', '<w:bidi/>'], ['tbLrV', '<w:bidi/>'],
  ] as const)('keep a rule for an indented separator mark below a tall table (%s %s)', (direction, bidi) => {
    // The indent moves the mark past the room below the table (in a
    // right-to-left paragraph the rule starts at its far edge): the
    // separator wraps instead and its rule is still drawn.
    const separator = `<w:p><w:pPr>${bidi}<w:ind w:left="480"/></w:pPr><w:r><w:separator/></w:r></w:p>`;
    const pages = layOutPages(direction, [P, endnoted(table(2, 340)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: NOTE, endnoteSeparator: separator });
    const page = pages[0]!;
    expect(page.noteRules).toHaveLength(1);
    const rule = page.noteRules[0]!;
    expect(rule.inlineEnd - rule.inlineStart).toBeGreaterThan(100);
    expect(rule.inlineEnd).toBeLessThanOrEqual(COLUMN_END + 1e-6);
  });

  it.each(['tbRl', 'tbLrV'] as const)('keep endnotes clear of a square-wrapped body drawing (%s)', (direction) => {
    // Endnote text takes no exclusion of a body drawing: on a page with one
    // the notes keep the old placement, clear of it (library policy).
    const anchor = `<w:p>${anchoredRectangle(370, 150, 110, 100)}</w:p>`;
    const pages = layOutPages(direction, [P, endnoted(table(2, 40)), anchor], 1, 360, undefined, undefined,
      { endnote: paragraph('あいうえおかきくけこ').repeat(2) });
    const page = pages[0]!;
    expect(page.drawingBoxes).toHaveLength(1);
    const box = page.drawingBoxes[0]!;
    const overlaps = (line: Readonly<{ block: number; blockEnd: number; inlineStart: number; inlineEnd: number }>) =>
      line.block < box.blockEnd - 1e-6 && box.block < line.blockEnd - 1e-6
      && line.inlineStart < box.inlineEnd - 1e-6 && box.inlineStart < line.inlineEnd - 1e-6;
    expect(page.noteLines.length).toBeGreaterThan(0);
    expect(page.noteLines.filter(overlaps)).toEqual([]);
    expect(page.separatorLines.filter(overlaps)).toEqual([]);
    for (const rule of page.noteRules) {
      expect(rule.block >= box.block - 1e-6 && rule.block <= box.blockEnd + 1e-6
        && rule.inlineStart < box.inlineEnd && box.inlineStart < rule.inlineEnd).toBe(false);
    }
  });

  for (const [name, wrap] of [['wrapNone', '<wp:wrapNone/>'], ['behind-text', '<wp:wrapNone/>']] as const) {
    it.each(['tbRl', 'tbLrV'] as const)(`keep endnotes clear of a ${name} body drawing (%s)`, (direction) => {
      // A drawing with no wrap area still paints over the notes: on a page
      // with one the notes keep the old placement (library policy).
      let rectangle = anchoredRectangle(370, 150, 110, 100).replace('<wp:wrapSquare wrapText="bothSides"/>', wrap);
      if (name === 'behind-text') rectangle = rectangle.replace('behindDoc="0"', 'behindDoc="1"');
      const pages = layOutPages(direction, [P, endnoted(table(2, 40)), `<w:p>${rectangle}</w:p>`], 1, 360,
        undefined, undefined, { endnote: paragraph('あいうえおかきくけこ').repeat(2) });
      const page = pages[0]!;
      expect(page.noteStart!).toBeGreaterThanOrEqual(tablesRange(direction, page).end - 1e-6);
    });
  }

  it.each(['tbRl', 'tbLrV'] as const)('keep endnotes clear of a drawing anchored in the footer (%s)', (direction) => {
    // A page-relative drawing of another story can lie where the wrapped
    // notes would go: the notes keep the old placement (library policy).
    const pages = layOutPages(direction, [P, endnoted(table(2, 40)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: paragraph('NOTE1') + paragraph('NOTE2'), footer: `<w:p>${anchoredRectangle(420, 145, 45, 100)}</w:p>` });
    const page = pages[0]!;
    expect(page.noteStart!).toBeGreaterThanOrEqual(tablesRange(direction, page).end - 1e-6);
  });

  it.each(['tbRl', 'tbLrV'] as const)('start a note holding an inline drawing past the box (%s)', (direction) => {
    // A continued suffix of a wrapped note does not carry its inline
    // drawings: such a note keeps the old placement (library policy).
    const inline = anchoredRectangle(0, 0, 25, 25)
      .replace(/<wp:anchor [^>]*>/u, '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">')
      .replace(/<wp:simplePos[^>]*\/>/u, '').replace(/<wp:positionH.*?<\/wp:positionV>/u, '')
      .replace('<wp:wrapSquare wrapText="bothSides"/>', '').replace('</wp:anchor>', '</wp:inline>');
    const note = `<w:p><w:r><w:t>${'あ'.repeat(1800)}</w:t></w:r>${inline}</w:p>`;
    const pages = layOutPages(direction, [P, endnoted(table(2, 40)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: note });
    const page = pages[0]!;
    expect(page.noteStart!).toBeGreaterThanOrEqual(tablesRange(direction, page).end - 1e-6);
    // The drawing is painted once, on whichever page holds it.
    expect(pages.reduce((count, laidOut) => count + laidOut.noteDrawings, 0)).toBe(1);
  });

  it.each(['tbRl', 'tbLrV'] as const)('keep endnotes with a producer separator past the box (%s)', (direction) => {
    // A producer's reserved separator draws its rule across its area: the
    // notes keep the old placement (library policy).
    const pages = layOutPages(direction, [P, endnoted(table(2, 40)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: NOTE, reservedEndnoteSeparators: true });
    const page = pages[0]!;
    expect(page.noteStart!).toBeGreaterThanOrEqual(tablesRange(direction, page).end - 1e-6);
    const range = tablesRange(direction, page);
    for (const rule of page.noteRules) expect(rule.block).toBeGreaterThanOrEqual(range.end - 1e-6);
  });

  it('leaves horizontal document-end notes where they were', () => {
    const pages = layOutPages('lrTb', [P, endnoted(table(2, 40)), '<w:p/>'], 1, 360, undefined, undefined,
      { endnote: NOTE });
    expect(pages).toHaveLength(1);
    expect(pages[0]!.noteLines.length).toBeGreaterThanOrEqual(2);
  });
});
