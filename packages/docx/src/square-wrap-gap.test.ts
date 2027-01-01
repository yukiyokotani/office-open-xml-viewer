import { describe, expect, it } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { canvas } from './test-support/one-paragraph-layout.test-support.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, DocParagraph, SectionProps } from './types';

// WORD_SQUARE_WRAP_GAP: a 200pt column from (20, 20), 10pt text of 5pt a
// character on 10pt lines, and a picture from y 20 to 75.

const SECTION = {
  pageWidth: 240, pageHeight: 400, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
} as SectionProps;
const BOTTOM = 75;

type Run = DocParagraph['runs'][number];
const picture = (from: number, to: number, extra: object = {}): Run => ({
  type: 'image', imagePath: 'word/media/image1.png', mimeType: 'image/png', widthPt: to - from, heightPt: BOTTOM - 20,
  anchor: true, anchorXPt: from, anchorYPt: 20, anchorXFromMargin: true, anchorYFromPara: false,
  anchorXRelativeFrom: 'margin', anchorYRelativeFrom: 'page', wrapMode: 'square', wrapSide: 'bothSides',
  distLeft: 0, distRight: 0, distTop: 0, distBottom: 0, allowOverlap: true, ...extra,
} as Run);
const text = (value: string): Run => ({
  type: 'text', text: value, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize: 10, color: null, fontFamily: 'Face', isLink: false, background: null, vertAlign: null, hyperlink: null,
} as Run);
const para = (runs: Run[], extra: object = {}): BodyElement => ({
  type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
  spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
  runs, defaultFontSize: 10, defaultFontFamily: 'Face', widowControl: false,
  paragraphMarkFontFacts: { fontFamily: 'Face', fontSize: 10 }, ...extra,
} as unknown as BodyElement);

type Mode = number | undefined;
function paragraphs(body: BodyElement[], compatibilityMode: Mode): ParagraphLayout[] {
  const layout = layoutBodyModel(body, SECTION, canvas(), {}, { compatibilityMode });
  return layout.pages[0]!.layers.body.filter((node): node is ParagraphLayout => node.kind === 'paragraph');
}
/** The lines of the first paragraph as [text, x in the column, top]. */
function lines(value: string, pictures: Run[], mode: Mode, extra: object = {}) {
  return paragraphs([para([...pictures, text(value)], extra)], mode)[0]!.lines.map((line) => {
    const texts = line.placements.filter((item) => item.kind === 'text');
    return [texts.map((item) => item.text).join(''), Math.round((texts[0]?.bounds.xPt ?? 20) - 20),
      Math.round(line.bounds.yPt)];
  });
}
/** Where the text after an empty paragraph starts. */
const afterEmpty = (pictures: Run[], mode: Mode, extra: object = {}) =>
  Math.round(paragraphs([para(pictures, extra), para([text('z')], { indentLeft: 0 })], mode).at(-1)!.lines[0]!.bounds.yPt);

const EARLIER = [undefined, 11, 12, 14] as const;
const ALL = [...EARLIER, 15] as const;

describe('the least gap beside a drawing with square wrapping', () => {
  it.each(ALL)('holds a one-letter word from 18pt on in mode %s', (mode) => {
    for (const [pictures, x] of [
      [(gap: number) => [picture(gap, 200)], 0],
      [(gap: number) => [picture(0, 200 - gap)], 182],
      [(gap: number) => [picture(0, 80), picture(80 + gap, 200)], 80],
    ] as const) {
      expect(lines('i', pictures(17.5), mode)).toEqual([['i', 0, BOTTOM]]);
      expect(lines('i', pictures(18), mode)).toEqual([['i', x, 20]]);
    }
  });

  it.each(ALL)('holds an empty paragraph from 18pt on in mode %s, whatever its mark or its indent leaves', (mode) => {
    expect(afterEmpty([picture(17.5, 200)], mode)).toBe(BOTTOM + 10);
    expect(afterEmpty([picture(18, 200)], mode)).toBe(30);
    expect(afterEmpty([picture(20, 200)], mode, { indentLeft: 15 })).toBe(30);
  });

  it('holds empty paragraphs beside a positioned table before mode 15, whatever their indent', () => {
    const cell = { content: [para([])], colSpan: 1, vMerge: null, borders: {}, background: null, vAlign: 'top', widthPt: null };
    const table = (gap: number) => ({
      type: 'table', colWidths: [200 - gap], jc: 'left', borders: {}, layout: 'fixed',
      cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
      rows: [{ rowHeight: BOTTOM - 20, rowHeightRule: 'exact', isHeader: false, cells: [cell] }],
      tblpPr: {
        leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0,
        horzAnchor: 'margin', horzSpecified: true, vertAnchor: 'page', tblpX: gap, tblpY: 20,
      },
    } as unknown as BodyElement);
    const after = (gap: number, mode: Mode, indentLeft = 0) => paragraphs(
      [table(gap), para([], { indentLeft }), para([text('abcdef')])], mode).at(-1)!.lines.map((line) => Math.round(line.bounds.yPt));
    for (const mode of EARLIER) {
      expect(after(21, mode)).toEqual([30, 40]);
      expect(after(21, mode, 14)).toEqual([30, 40]);
      expect(after(21, mode, 106)).toEqual([30, 40]);
      expect(after(7, mode)).toEqual([BOTTOM + 10]);
    }
    expect(after(21, 15, 106)).toEqual([BOTTOM + 10]);
  });

  it('leaves a tight contour its own least gap', () => {
    const tight = picture(17, 200, { wrapMode: 'tight' });
    expect(lines('i', [tight], 15)).toEqual([['i', 0, 20]]);
  });
});

describe('a word wider than the gap', () => {
  const word = 'abcdefghij'; // 50pt

  it('goes directly below the picture from mode 15', () => {
    expect(lines(word, [picture(40, 200)], 15)).toEqual([[word, 0, BOTTOM]]);
    expect(lines(word, [picture(40, 160)], 15)).toEqual([[word, 0, BOTTOM]]);
  });

  it.each(EARLIER)('is broken in the only gap in mode %s', (mode) => {
    expect(lines(word, [picture(40, 200)], mode)).toEqual([['abcdefgh', 0, 20], ['ij', 0, 30]]);
    // 10pt on the right is no gap.
    expect(lines(word, [picture(40, 190)], mode)).toEqual([['abcdefgh', 0, 20], ['ij', 0, 30]]);
    expect(lines(word, [picture(0, 160)], mode)).toEqual([['abcdefgh', 160, 20], ['ij', 160, 30]]);
    expect(lines(`ab ${word}`, [picture(40, 200)], mode))
      .toEqual([['ab ', 0, 20], ['abcdefgh', 0, 30], ['ij', 0, 40]]);
  });

  it.each(EARLIER)('is broken with keepLines too where its lines fit beside the picture in mode %s', (mode) => {
    expect(lines(word, [picture(40, 200)], mode, { keepLines: true })).toEqual([['abcdefgh', 0, 20], ['ij', 0, 30]]);
  });

  it.each(EARLIER)('steps down by lines beside two gaps in mode %s', (mode) => {
    expect(lines(word, [picture(40, 160)], mode)).toEqual([[word, 0, 80]]);
    expect(lines(word, [picture(40, 150)], mode)).toEqual([[word, 150, 20]]);
  });

  it('keeps a paragraph that reaches out of its column where it starts, before mode 15', () => {
    expect(lines('ab', [picture(40, 200)], 14, { indentLeft: -10 })).toEqual([['ab', -10, 20]]);
  });

  it.each(ALL)('keeps a wider inline picture on its line before mode 15 only (mode %s)', (mode) => {
    // The column is 200pt wide; an anchor in the same paragraph takes no line.
    const inline = picture(0, 60, { anchor: false, inlinePicture: true });
    const line = (...drawings: Run[]) =>
      Math.round(paragraphs([para([...drawings, inline])], mode)[0]!.lines[0]!.bounds.yPt);
    const y = mode === 15 ? BOTTOM : 20;
    expect(line(picture(40, 200))).toBe(y);
    expect(line(picture(0, 160))).toBe(y);
    // The first of two gaps, though the second one holds it.
    expect(line(picture(40, 100))).toBe(20);
    expect(line(picture(40, 160))).toBe(y);
  });

  it.each(ALL)('sets a picture wider than the column on the line of the anchor before it in mode %s', (mode) => {
    const wide = picture(0, 260, { anchor: false, inlinePicture: true });
    // The parser puts the anchor character of a drawing before it.
    const anchor = { type: 'anchorHost', fontSize: 10, __anchorOccurrenceId: 'drawing' } as unknown as Run;
    const [host, next] = paragraphs([para([anchor, picture(40, 100, { wrapMode: 'none' }), wide]), para([text('z')])], mode);
    expect(host!.lines).toHaveLength(1);
    expect(Math.round(host!.lines[0]!.bounds.yPt)).toBe(20);
    // As far below as without the anchor.
    expect(next!.lines[0]!.bounds.yPt).toBe(paragraphs([para([wide]), para([text('z')])], mode)[1]!.lines[0]!.bounds.yPt);
  });

  it('starts at the only gap where the paragraph lies outside it, before mode 15', () => {
    expect(lines('ab', [picture(0, 100)], 14, { indentRight: 150 }))
      .toEqual([['a', 100, 20], ['b', 100, 30]]);
    expect(afterEmpty([picture(0, 100)], 14, { indentRight: 150 })).toBe(30);
    expect(afterEmpty([picture(0, 100)], 15, { indentRight: 150 })).toBe(BOTTOM + 10);
  });

  it.each(EARLIER)('holds an empty paragraph indented past the only gap in mode %s', (mode) => {
    for (const indentLeft of [20, 25, 100]) expect(afterEmpty([picture(20, 200)], mode, { indentLeft })).toBe(30);
  });

  const PAST = [{ indentLeft: 72 }, { indentLeft: 90, indentFirst: -18 }, { indentFirst: 72 }];

  it.each(EARLIER)('is set one character a line where its text starts past the only gap in mode %s', (mode) => {
    for (const extra of PAST) {
      const [first, second, ...rest] = lines('abcdefgh', [picture(60, 200)], mode, extra);
      expect(first, JSON.stringify(extra)).toEqual(['a', 72, 20]);
      const { indentLeft = 0 } = extra as { indentLeft?: number };
      expect(second, JSON.stringify(extra)).toEqual(indentLeft ? ['b', indentLeft, 30] : ['bcdefgh', 0, 30]);
      // Each line is a line of its own: no two at one height.
      expect(new Set([first, second, ...rest].map((line) => line![2])).size).toBe(rest.length + 2);
    }
    // The mirror: `indentLeft` is the leading, right side.
    expect(lines('ab', [picture(0, 140)], mode, { indentLeft: 72, bidi: true })).toEqual([['a', 123, 20], ['b', 123, 30]]);
  });

  it('goes below the picture where its text starts past the only gap from mode 15', () => {
    for (const extra of PAST) {
      expect(lines('abcdef', [picture(60, 200)], 15, extra), JSON.stringify(extra)).toEqual([['abcdef', 72, BOTTOM]]);
    }
    expect(lines('abcdef', [picture(0, 140)], 15, { indentLeft: 72, bidi: true }).map(([, , y]) => y)).toEqual([BOTTOM]);
  });
});

describe('word-keep-lines-picture-strips', () => {
  const kept = { keepLines: true };
  /** The lines, as [text, x, top], of a paragraph after one line of 10pt. */
  const later = (value: string, pictures: Run[], mode: Mode, extra: object = kept) =>
    paragraphs([para(pictures), para([text(value)], extra)], mode)[1]!.lines.map((line) => {
      const texts = line.placements.filter((item) => item.kind === 'text');
      return [texts.map((item) => item.text).join('').trim(), Math.round(texts[0]!.bounds.xPt - 20), Math.round(line.bounds.yPt)];
    });
  const tops = (found: ReturnType<typeof later>) => found.map(([, , y]) => y);
  const six = 'ab cd ef gh ij kl'; // six lines in a 20pt gap; five, from 30 on, stand beside the picture

  it.each(EARLIER)('starts a paragraph that does not fit beside the picture below it in mode %s', (mode) => {
    const gap = [picture(20, 200)];
    expect(tops(later('ab cd ef gh ij', gap, mode))).toEqual([30, 40, 50, 60, 70]);
    expect(later(six, gap, mode)).toEqual([[six, 0, 80]]);
    // Its space before again.
    expect(later(six, gap, mode, { ...kept, spaceBefore: 10 })).toEqual([[six, 0, 90]]);
    // A word broken in the gap.
    expect(later('abcdefghij', [picture(40, 200)], mode)).toEqual([['abcdefgh', 0, 30], ['ij', 0, 40]]);
    expect(later('abcdefghijklmnopqrstuvwxyz', gap, mode)).toEqual([['abcdefghijklmnopqrstuvwxyz', 0, 80]]);
  });

  it('starts at the bottom edge of a picture between two gaps', () => {
    const long = 'ab cd ef gh ij kl mn op qr st uv wx';
    expect(later(long, [picture(20, 180)], 14)).toEqual([[long, 0, BOTTOM]]);
    // A word that no gap holds.
    expect(later('abcdefgh', [picture(20, 180)], 14)).toEqual([['abcdefgh', 0, BOTTOM]]);
    expect(later('abcdefgh', [picture(20, 180)], 14, { ...kept, spaceBefore: 10 })).toEqual([['abcdefgh', 0, BOTTOM + 10]]);
    expect(later('abcdefgh', [picture(20, 180)], 14, {})).toEqual([['abcdefgh', 0, 80]]);
  });

  const line = 'abcde '.repeat(6).trim(); // 175pt

  it('stands whole above the picture or beside it', () => {
    const lower = [picture(100, 200, { anchorYPt: 40 })];
    expect(later(line, lower, 14)).toEqual([[line, 0, 30]]);
    expect(tops(later(`${line} abcdefgh`, lower, 14))).toEqual([40, 50, 60]);
    const band = [picture(0, 200, { anchorYPt: 40, wrapMode: 'topAndBottom' })];
    expect(later(line, band, 14)).toEqual([[line, 0, 30]]);
    expect(later(`${line} abcdefgh`, band, 14)).toEqual([[line, 0, 95], ['abcdefgh', 0, 105]]);
  });

  describe('beside a dropped letter', () => {
    // Three lines high and 20pt wide, after one line of 10pt.
    const letter = (hAnchor: string) => para([text('MMMM')], { framePr: {
      dropCap: 'drop', lines: 3, wrap: 'around', vAnchor: 'text', hAnchor, hRule: 'auto', hSpace: 0, vSpace: 0,
    } });
    const beside = (mode: Mode, extra: object, hAnchor = 'text') =>
      paragraphs([para([text('z')]), letter(hAnchor), para([text(line)], { indentRight: 80, ...extra })], mode)
        .at(-1)!.lines.map((item) => [Math.round(item.bounds.yPt),
          Math.round(item.placements.find((part) => part.kind === 'text')!.bounds.xPt - 20)]);
    const wrapped = [[30, 20], [40, 20]];

    it.each(EARLIER)('starts a paragraph that is longer than the letter below it in mode %s', (mode) => {
      expect(beside(mode, { ...kept, indentRight: 150 }).slice(0, 2)).toEqual([[60, 0], [70, 0]]);
      expect(beside(mode, { indentRight: 150 }).slice(0, 2)).toEqual(wrapped);
      // All of it stands beside the letter.
      expect(beside(mode, kept)).toEqual(wrapped);
    });

    // WORD_DROP_CAP_ANCHOR: a negative indent of the text leaves a gap that
    // holds a word to the left of a letter in the text.
    it.each([14, 15])('stands to its right only, and beside none in the page margin, in mode %s', (mode) => {
      const out = { indentLeft: -40, indentRight: 150 };
      const [first, second, , fourth] = beside(mode, out);
      expect([first, second, fourth]).toEqual([[30, 20], [40, 20], [60, -40]]);
      expect(beside(mode, out, 'page').map(([, x]) => x)).toEqual([-40, -40]);
    });

    it('stays beside it in mode 15', () => {
      expect(beside(15, { ...kept, indentRight: 150 }).slice(0, 2)).toEqual(wrapped);
    });
  });

  it('fills the first strip with the first paragraph of a page and keeps the rest in one', () => {
    // The second strip holds the lines at 30, 40 and 50.
    const first = (value: string) => lines(value, [picture(60, 200, { anchorYPt: 30, heightPt: 25 })], 14, kept)
      .map(([part, , y]) => [String(part).trim(), y]);
    expect(first(`${line} abcde abcde`)).toEqual([[line, 20], ['abcde abcde', 30]]);
    expect(first(`${line} ${line}`)).toEqual([[line, 20], ['abcde abcde', 30], ['abcde abcde', 40], ['abcde abcde', 50]]);
    expect(first(`${line} ${line} abcde`)).toEqual([[line, 20], [line, 60], ['abcde', 70]]);
  });

  const at = (from: number, to: number, top: number, bottom: number, extra: object = {}) =>
    picture(from, to, { anchorYPt: top, heightPt: bottom - top, ...extra });
  /** The tops of a paragraph's lines, the first of its page. */
  const firstTops = (value: string, pictures: Run[]) => lines(value, pictures, 14, kept).map(([, , y]) => y);

  it('moves a paragraph that is too high for a page below its picture as without the rule', () => {
    // A page holds 36 lines, the picture stands below two of the paragraph's.
    const own = (heightPt: number) => picture(0, 200, {
      heightPt, anchorYPt: 25, anchorYFromPara: true, anchorYRelativeFrom: 'paragraph', wrapMode: 'topAndBottom',
    });
    const pages = (count: number, before: number, heightPt = 55) => {
      const body = [...Array.from({ length: before }, () => para([text('x')])),
        para([own(heightPt), text(Array(count).fill(line).join(' '))], kept)];
      return layoutBodyModel(body, SECTION, canvas(), {}, { compatibilityMode: 14 }).pages.map((page) =>
        page.layers.body.flatMap((node) => node.kind === 'paragraph' ? node.lines : []).map((item) => Math.round(item.bounds.yPt)));
    };
    // 29 lines below the picture end 370pt from the start, one more than a page.
    const high = pages(29, 5);
    expect(high.map((page) => page.length)).toEqual([5, 29]);
    expect(high[1]!.slice(0, 4)).toEqual([20, 30, 100, 110]);
    expect(pages(28, 0)[0]).toHaveLength(28);
    // 14 lines and a picture of 200pt fit a page only with two lines above it.
    const tall = pages(14, 3, 200);
    expect(tall.map((page) => page.length)).toEqual([3, 14]);
    expect(tall[1]!.slice(0, 4)).toEqual([20, 30, 245, 255]);
    // Four lines below the picture fit a page, but not this one.
    expect(pages(4, 25).map((page) => page.length)).toEqual([25, 4]);
    expect(pages(4, 23)[0]!.slice(23)).toEqual([330, 340, 350, 360]);
  });

  it('ends below a second picture that follows one that moved a line down', () => {
    // The line after the first strip moves from 30 to 60, and 60 to 75 is too
    // low for the rest.
    const second = at(120, 200, 75, 100);
    const long = `${line} ${line} ${line} ${line}`;
    for (const moving of [at(0, 200, 30, 60, { wrapMode: 'topAndBottom' }), at(0, 190, 30, 60)]) {
      expect(firstTops(long, [moving, second])).toEqual([20, 100, 110, 120]);
    }
    // Pictures at the paragraph and one line below it, on both sides.
    expect(firstTops(`abcdefghijklmnopqrst ${long}`, [at(0, 80, 20, 60), at(190, 200, 34, 74)]).at(-1)).toBe(110);
  });

  it('ends at lines without height on an edge and below a clearing break at the page end', () => {
    const sized = (value: string, fontSize: number) => ({ ...text(value), fontSize }) as Run;
    const lineBreak = (clear?: string) => ({ type: 'break', breakType: 'line', ...(clear ? { clear } : {}) }) as unknown as Run;
    const zero = [sized('zz', 0), lineBreak(), sized('yy', 0), lineBreak(), text(line)];
    const laid = paragraphs([para([at(100, 200, 30, 90)]), para(zero, kept)], 14)[1]!.lines;
    expect(laid.map((item) => Math.round(item.bounds.yPt))).toEqual([30, 30, 30, 40]);
    // The break at 20 finds no line above the page end at 380.
    const past = [at(100, 200, 20, 450), at(100, 200, 460, 470), at(100, 200, 480, 500)];
    const layout = layoutBodyModel([para([...past, text('abcde'), lineBreak('all'), text(`${line} `.repeat(40))], kept)],
      SECTION, canvas(), {}, { compatibilityMode: 14 });
    const all = layout.pages.flatMap((page) => page.layers.body).flatMap((node) => node.kind === 'paragraph' ? node.lines : []);
    expect(all.flatMap((item) => item.placements).filter((item) => item.kind === 'text').map((item) => item.text)
      .join('').replaceAll(' ', '')).toBe(`abcde${'abcde'.repeat(240)}`);
  });

  it('is no rule from mode 15 on or without keepLines', () => {
    const gap = [picture(20, 200)];
    expect(tops(later(six, gap, 15))).toEqual([30, 40, 50, 60, 70, 80]);
    expect(tops(later(six, gap, 14, {}))).toEqual([30, 40, 50, 60, 70, 80]);
  });
});
