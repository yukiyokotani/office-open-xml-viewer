import { beforeAll, describe, expect, it } from 'vitest';
import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import {
  canvas, initParser, paragraphLayouts, parse, r, runs, type Options,
} from './test-support/one-paragraph-layout.test-support.js';
import { buildSegments, type LayoutTextSeg } from './line-layout.js';
import type { TextPlacement } from './layout/types.js';
import type { DocRun } from './types.js';

// FORMATTING_SEAM_NO_BREAK: runs that differ only in paint (colour, shading,
// highlight, underline, strike) are one text for layout. Every case lays one
// text out twice, as one run and cut into runs that alternate a paint
// property, and compares the layouts exactly: the source range of every
// line, and the position and advance of every retained cluster. A seam
// where a property that can change an advance or a metric differs (bold
// here) stays the segment boundary it was: those layouts are pinned by a
// digest.

beforeAll(initParser);

const COLOUR = '<w:color w:val="C00000"/>';
/** One alternate formatting per paint property of the allow-list. */
const PAINTS = [COLOUR, '<w:highlight w:val="yellow"/>', '<w:u w:val="single"/>', '<w:u w:val="wave" w:color="00B050"/>',
  '<w:strike/>', '<w:dstrike/>', '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'];
const NO_OVERFLOW = '<w:overflowPunct w:val="0"/>';

interface Laid {
  /** Where each line ends in the source, over every page. */
  readonly ends: number[];
  /** `line:start:x:advance` of every retained cluster, sorted. A line of
   * text with right-to-left characters gives the sum of its advances
   * instead: a line is reordered by segment, and a segment of both
   * directions is one unit of that order (with its line-end space drawn
   * before its origin) while each of its paint parts is its own, as the
   * runs were before they were joined. */
  readonly clusters: string[];
  /** The paint identity of each source offset a cluster starts at. */
  readonly paint: Map<number, string>;
}

const KERNED = '<w:kern w:val="2"/>';

/** `properties` with {@link KERNED} lay out on the probe canvas that kerns
 * `AV` and `VA`. */
function laid(parts: readonly string[], options: Options, alternate = COLOUR, properties = ''): Laid {
  return laidXml(runs(parts, properties, alternate), options, parts.join(''), properties.includes(KERNED));
}

function laidXml(xml: string, options: Options, text: string, kerned = false): Laid {
  const parts = [text];
  const paragraphs = paragraphLayouts(parse(xml, options), canvas(kerned));
  const ends: number[] = [];
  const clusters: string[] = [];
  const paint = new Map<number, string>();
  const bidi = /[\u0590-\u08ff]/u.test(parts.join(''));
  for (const paragraph of paragraphs) {
    for (const line of paragraph.lines) {
      ends.push(line.range.end);
      const row = String(ends.length).padStart(4, '0');
      let advance = 0;
      for (const placement of line.placements) {
        if (placement.kind !== 'text') continue;
        const text: TextPlacement = placement;
        const identity = JSON.stringify([text.color, text.highlight ?? null, text.decorations.map((decoration) => decoration.kind)]);
        advance += text.advancePt;
        for (const cluster of text.clusters) {
          if (!bidi) {
            clusters.push(`${row}:${String(cluster.range.start).padStart(5, '0')}:${
              (text.origin.xPt + cluster.offset.xPt).toFixed(4)}:${cluster.advancePt.toFixed(4)}`);
          }
          paint.set(cluster.range.start, identity);
        }
      }
      if (bidi) clusters.push(`${row}:${advance.toFixed(4)}`);
    }
  }
  return { ends, clusters: clusters.sort(), paint };
}

/** Asserts that `parts` lay out exactly as their text in one run. */
function expectAsOneRun(parts: readonly string[], options: Options, alternate = COLOUR, properties = ''): void {
  const whole = laid([parts.join('')], options, alternate, properties);
  const split = laid(parts, options, alternate, properties);
  expect(split.ends).toEqual(whole.ends);
  expect(split.clusters).toEqual(whole.clusters);
}

const TABS = (alignment: string) => `<w:tabs><w:tab w:val="${alignment}" w:pos="2400"/></w:tabs>`;

describe('a paint seam is laid out as the same position inside one run', () => {
  it.each<[string, number, Options?]>([
    // A solidus, a full stop and a hyphen pair hold no opportunity.
    ['aaaa--bbbb cc/¦dd', 80],
    ['aaaa bbb.¦cc', 80],
    ['aaaa bb-¦-cc', 80],
    ['aaaaaa¦bbbbbb cc', 80],
    // An opening bracket does not end a line, a closing one does not begin one.
    ['aaaaaa b(¦n', 80],
    ['xxxx aaaaa¦)b', 90],
    ['1a-¦(a)', 40],
    // The authored hyphen opportunity of the complete text stays.
    ['aaaaaa-¦bbbbbb', 80],
    ['aaaaa¦a-bbbbbb', 80],
    // CJK text breaks between its characters, under the kinsoku tables.
    ['漢漢漢漢漢漢¦漢漢漢', 70],
    ['漢漢漢漢漢漢漢¦、漢', 70],
    ['漢漢漢漢漢漢（¦漢漢', 70],
    ['漢漢漢漢漢漢漢¦　漢', 70],
    ['漢漢漢aaa¦aaa漢漢', 70],
    // Thai text breaks at the dictionary boundaries of the whole word.
    ['ภาษาไทย¦ภาษา¦ไทยภาษาไทย', 80],
    ['ภาษาไ¦ทยภาษาไทยภาษาไทย', 80],
    ['ภ¦า¦ษา.PDF?!', 90, { table: true }],
    ['日本語.W¦ord', 30, { eastAsia: 'ja-JP', paragraphProperties: NO_OVERFLOW }],
    // A table cell and an AutoFit table take the same lines.
    ['aaaa--bbbb cc/¦dd', 80, { table: true }],
    ['aaaa--bbbb cc/¦dd', 80, { table: true, autoFit: true }],
    // A unit wider than its line is cut by width, in whichever run that falls.
    ['hello a¦bc(\u2014 k¦g', 40, { paragraphProperties: NO_OVERFLOW }],
    ['hello a¦bc(\u2014 k¦g', 40, { table: true, paragraphProperties: `${NO_OVERFLOW}<w:kinsoku w:val="0"/>` }],
    ['ประเท¦ศไทย,', 90, { paragraphProperties: NO_OVERFLOW }],
    ['มหาวิทยา¦ลัย,', 110, { table: true, paragraphProperties: NO_OVERFLOW }],
    ['ก ประเท¦ศไทย,', 90, { paragraphProperties: NO_OVERFLOW }],
    ['ประเท¦ศไทย¦)', 90, { paragraphProperties: NO_OVERFLOW }],
    ['abcdefghi¦,', 90, { paragraphProperties: NO_OVERFLOW }],
    ['日本語¦:¦Eng¦lish', 90, { eastAsia: 'zh-TW', paragraphProperties: NO_OVERFLOW }],
    ['日本語¦:¦English', 90],
    ['日本語¦:¦cat', 30, { eastAsia: 'ja-JP', paragraphProperties: NO_OVERFLOW }],
    ['hello¦…¦!¦!¦!¦world', 70],
    ['hello¦…¦!¦!¦!¦world', 70, { table: true }],
    ['hello¦…¦!¦!¦!', 70],
    ['“word”¦.¦.¦.¦next', 70],
    ['“word”¦.¦.¦.¦next', 70, { paragraphProperties: NO_OVERFLOW }],
    ['“word”¦.¦.¦.¦next', 50, { paragraphProperties: NO_OVERFLOW }],
    ['ป¦ระเทศไทย,cat', 40, { table: true, eastAsia: 'ja-JP' }],
    ['ป¦ร¦ะ¦เ¦ท¦ศ¦ไ¦ท¦ย¦,cat', 40],
    ['ก ป¦ระเทศไทย', 40],
    ['ภาษ¦าภ¦าษา¦?¦2¦0¦24', 50, { table: true, eastAsia: 'ja-JP', paragraphProperties: NO_OVERFLOW }],
    ['.โรงพย¦าบาล漢字.,¦cat', 90, { eastAsia: 'zh-CN', paragraphProperties: NO_OVERFLOW }],
    ['มหาว¦ิทยาลั¦ย', 60, { eastAsia: 'ja-JP' }],
    ['ศไทย¦.¦?(¦.', 50, { table: true, eastAsia: 'zh-CN', paragraphProperties: NO_OVERFLOW }],
    ['\u2013 1a)-%(a¦b¦-a', 40, { eastAsia: 'zh-TW', settings: '<w:noLineBreaksBefore w:lang="zh-TW" w:val="\u2014-a"/>' }],
    // A digit group, glue characters and a word joiner hold no seam of their own.
    ['aaaa 12¦.¦34 bb', 70],
    ['אאאא 12¦.¦34 אא', 70, { paragraphProperties: '<w:bidi/>' }],
    ['aaaa 10¦\u00a0¦kg bb', 70],
    ['aaaa bb¦\u2060¦cc dd', 70],
    ['aaaa 10\u202f¦kg bb', 70],
    // Justified and distributed lines open the same gaps.
    ['aa b¦b cc dd¦d ee ff gg', 90, { paragraphProperties: '<w:jc w:val="both"/>' }],
    ['aa b¦b cc dd¦d ee ff gg', 90, { paragraphProperties: '<w:jc w:val="distribute"/>' }],
    ['漢漢a¦a漢漢漢¦漢漢漢、漢漢漢', 90, { eastAsia: 'ja-JP', paragraphProperties: '<w:jc w:val="both"/>' }],
    ['漢漢a¦a漢漢漢¦漢漢漢、漢漢漢', 90, { eastAsia: 'ja-JP', paragraphProperties: '<w:jc w:val="distribute"/>' }],
    ['ภาษาไ¦ทย ภาษา¦ไทย ภาษาไทย', 90, { paragraphProperties: '<w:jc w:val="thaiDistribute"/>' }],
    ['aa b¦b cc dd¦d ee ff gg', 90, { paragraphProperties: '<w:jc w:val="center"/>' }],
    ['אא ב¦ב גג a¦a bb', 70, { paragraphProperties: '<w:bidi/><w:jc w:val="both"/>' }],
    // Text after a tab is placed against its stop as one run is.
    ['a\tbb¦b.c¦c dd ee', 200, { paragraphProperties: TABS('right') }],
    ['a\tbb¦b.c¦c dd ee', 200, { paragraphProperties: TABS('center') }],
    ['a\t12¦.¦34 dd ee', 200, { paragraphProperties: TABS('decimal') }],
    ['a\tbb¦b.c¦c dd ee', 200, { paragraphProperties: TABS('left') }],
    ['\tAB¦CDEF gh', 60, { table: true, autoFit: true, paragraphProperties: '<w:tabs><w:tab w:val="left" w:pos="1200"/></w:tabs>' }],
    ['a\tbb¦b.c¦c dd', 200, { table: true, autoFit: true, paragraphProperties: TABS('right') }],
    ['a\t12¦.¦34 dd', 200, { table: true, autoFit: true, paragraphProperties: TABS('decimal') }],
  ])('lays %s out the same however it is cut into runs', (marked, widthPt, extra = {}) => {
    expectAsOneRun(marked.split('¦'), { widthPt, ...extra });
  });

  it.each(PAINTS)('takes %s for paint', (paint) => {
    for (const [marked, widthPt] of [['aaaaaa¦bbbbbb cc/¦dd', 80], ['漢漢漢漢漢漢¦漢、漢¦漢漢', 70], ['ภาษาไ¦ทยภาษาไทย', 60]] as const) {
      expectAsOneRun(marked.split('¦'), { widthPt }, paint);
      // Each run keeps its paint: the first and the third one, the second another.
      const parts = marked.split('¦');
      const painted = laid(parts, { widthPt }, paint).paint;
      const second = parts[0]!.length;
      expect(painted.get(second)).not.toBe(painted.get(0));
      if (parts.length > 2) expect(painted.get(second + parts[1]!.length)).toBe(painted.get(0));
    }
  });

  it.each([
    ['small capitals', '<w:smallCaps/>'],
    ['capitals', '<w:caps/>'],
    ['character spacing', '<w:spacing w:val="20"/>'],
    ['character scale', '<w:w w:val="80"/>'],
    ['bold', '<w:b/>'],
  ])('takes a paint seam inside text in %s the same way', (_name, properties) => {
    for (const marked of ['Aaaa bb¦Bb ccC¦c dd', 'aaaa 12¦.¦34 bb', 'aaaaaa¦bbbbbb cc/¦dd']) {
      expectAsOneRun(marked.split('¦'), { widthPt: 80 }, COLOUR, properties);
    }
  });

  it('gives every run its own paint, a cluster cut by a seam that of its base', () => {
    const parts = ['aaa b', 'bb\u6f22', '\u6f22 e', '\u0301cc'];
    const split = laid(parts, { widthPt: 70 });
    const [plain, red] = [split.paint.get(0), split.paint.get(5)];
    expect(red).not.toBe(plain);
    // (`e` + U+0301 is one cluster: the mark takes the paint of the third run.)
    expect([...split.paint].sort((a, b) => a[0] - b[0]).map(([, paint]) => paint === red ? 'r' : paint === plain ? '-' : '?').join(''))
      .toBe('-----rrr----rr');
    expect(split.clusters).toEqual(laid([parts.join('')], { widthPt: 70 }).clusters);
  });

  it('keeps a pair kerned across a paint seam as one run does', () => {
    // The parts of a segment are not shaped apart: `A` before a red `VATAR`
    // keeps the AV pair, and the bold `B` after them starts where they end.
    const options = { widthPt: 200 };
    const whole = laidXml(r('AVATAR', KERNED) + r('B', `${KERNED}<w:b/>`), options, 'AVATARB', true);
    const split = laidXml(r('A', KERNED) + r('VATAR', KERNED + COLOUR) + r('B', `${KERNED}<w:b/>`), options, 'AVATARB', true);
    expect(split.clusters).toEqual(whole.clusters);
    // (Two pairs of 2 pt at 20 pt: `B` starts before the sixth cell ends.)
    expect(whole.clusters.at(-1)).toBe('0001:00006:56.0000:10.0000');
    expect(split.paint.get(1)).not.toBe(split.paint.get(0));
    // The red part is painted from its pen: under the `A` by the pair, so
    // its ink ends where `B` starts.
    const red = paragraphLayouts(parse(r('A', KERNED) + r('VATAR', KERNED + COLOUR) + r('B', `${KERNED}<w:b/>`), options),
      canvas(true))[0]!.lines[0]!.placements.filter((placement): placement is TextPlacement => placement.kind === 'text')[1]!;
    expect([red.text, red.origin.xPt + red.paintOps[0]!.offset.xPt, red.origin.xPt + red.advancePt]).toEqual(['VATAR', 8, 56]);
    for (const marked of ['AV¦AV A¦VA VAV¦A AVA', 'A¦V¦A¦V¦A¦V A¦V¦A', 'TAV¦A-AV¦AT']) {
      for (const paragraphProperties of ['', '<w:jc w:val="both"/>', '<w:jc w:val="distribute"/>']) {
        expectAsOneRun(marked.split('¦'), { widthPt: 70, paragraphProperties }, COLOUR, KERNED);
      }
    }
  });

  it('paints a tab and its leader as the run that holds the tab', () => {
    const options = { widthPt: 200, paragraphProperties: '<w:tabs><w:tab w:val="left" w:leader="dot" w:pos="2000"/></w:tabs>' };
    const formatted = '<w:u w:val="single"/><w:color w:val="FF0000"/>';
    const painted = (xml: string) => {
      const { placements } = paragraphLayouts(parse(xml, options))[0]!.lines[0]!;
      const tab = placements.find((placement) => placement.kind === 'tab')!;
      return {
        underlines: placements.flatMap((placement) => 'decorations' in placement ? placement.decorations ?? [] : [])
          .map((decoration) => [decoration.kind, decoration.color, decoration.from.xPt, decoration.to.xPt]),
        leader: JSON.stringify(tab).includes('#ff0000'),
      };
    };
    // The tab is in the second run: `abc` ends at 30 pt, `def` at 130 pt.
    expect(painted(r('abc') + r('\tdef', formatted))).toEqual({ underlines: [['underline', '#ff0000', 30, 130]], leader: true });
    expect(painted(r('abc', formatted) + r('\tdef'))).toEqual({ underlines: [['underline', '#ff0000', 0, 30]], leader: false });
    expect(painted(r('abc', formatted) + r('\tdef', formatted))).toEqual({ underlines: [['underline', '#ff0000', 0, 130]], leader: true });
  });

  it('keeps the paint of a run beside a line break, a field result and an empty run', () => {
    // A manual line break ends a text sequence in every paint.
    expectAsOneRun(['aaa b', 'bb\ncc', 'c dd'], { widthPt: 70 });
    const broken = laid(['aaa b', 'bb\ncc', 'c dd'], { widthPt: 70 }).paint;
    expect([0, 5, 9, 11].map((offset) => broken.get(offset) === broken.get(0))).toEqual([true, false, false, true]);
    // A field result in another paint than the text around it.
    const field = (properties: string) => `${r('aa')}<w:fldSimple w:instr=" QUOTE &quot;bb&quot; ">${r('bb', properties)}</w:fldSimple>${r('cc dd')}`;
    const painted = laidXml(field(COLOUR), { widthPt: 70 }, 'aabbcc dd');
    const plain = laidXml(field(''), { widthPt: 70 }, 'aabbcc dd');
    expect(painted.ends).toEqual(plain.ends);
    expect(painted.clusters).toEqual(plain.clusters);
    expect([0, 2, 3, 4].map((offset) => painted.paint.get(offset) === painted.paint.get(0))).toEqual([true, false, false, true]);
    // Empty runs, in the middle and at the end.
    for (const parts of [['aaa b', '', 'bb'], ['aaa b', 'bb', ''], ['aaa b', 'bb', '', '']]) {
      const split = laid(parts, { widthPt: 70 });
      expect(split.clusters).toEqual(laid([parts.join('')], { widthPt: 70 }).clusters);
      expect(split.paint.get(0)).toBe(laid(['aaa bbb'], { widthPt: 70 }).paint.get(0));
    }
    expect(laid(['aaa b', 'bb', ''], { widthPt: 70 }).paint.get(5)).not.toBe(laid(['aaa bbb'], { widthPt: 70 }).paint.get(0));
  });

  it('paints text after an empty run of another paint as its own run', () => {
    const split = laid(['', 'aaa b', 'bb'], { widthPt: 70 });
    expect(split.paint.get(0)).not.toBe(split.paint.get(5));
    expect(split.paint.get(0)).toBe(laid(['', 'aaa bbb'], { widthPt: 70 }).paint.get(0));
  });

  it('lays a paragraph that continues over pages out the same', () => {
    const next = random(7);
    const words = Array.from({ length: 700 }, () => ['aaa', 'bb-cc', '漢字漢', 'dd/ee', 'ภาษาไทย', 'f.'][Math.floor(next() * 6)]!);
    const text = words.join(' ');
    const parts: string[] = [];
    for (let at = 0; at < text.length;) {
      let end = Math.min(text.length, at + 1 + Math.floor(next() * 9));
      // (A run that begins with U+0020 is WORD_SOURCE_RUN_SPACE_SEQUENCE's.)
      while (end < text.length && text[end] === ' ') end += 1;
      parts.push(text.slice(at, end));
      at = end;
    }
    const options = { widthPt: 110, paragraphProperties: '<w:jc w:val="both"/>' };
    const pages = paragraphLayouts(parse(runs(parts, '', COLOUR), options));
    expect(pages.length).toBeGreaterThan(1);
    expectAsOneRun(parts, options);
  }, 60_000);

  it('still breaks at a seam where the complete text has an opportunity', () => {
    // After the authored hyphen, and after the space that ends a run.
    expect(laid(['aaaaaa-', 'bbbbbb'], { widthPt: 80 }).ends).toEqual([7, 13]);
    expect(laid(['aaaaaa ', 'bbbbbb'], { widthPt: 80 }).ends).toEqual([7, 13]);
    // And not where it has none.
    expect(laid(['aaaa bbb/', 'cccc'], { widthPt: 80 }).ends).toEqual([5, 13]);
  });

  it('leaves a run that begins with U+0020 to WORD_SOURCE_RUN_SPACE_SEQUENCE', () => {
    // That seam stays one in a paint seam as in any other; the paint seams
    // beside it are none.
    for (const [parts, joined, options] of [
      [['ภ', 'า', 'ษา.PDF?!', ' ประเทศไทย 日本語'], ['ภาษา.PDF?!', ' ประเทศไทย 日本語'], { widthPt: 90, table: true }],
      [['日本語.W', 'ord', ' ', '？'], ['日本語.Word', ' ', '？'], { widthPt: 30, eastAsia: 'ja-JP', paragraphProperties: NO_OVERFLOW }],
      [['aa', 'aa bb', 'bb', ' ', 'c', 'c', '  dd'], ['aaaa bbbb', ' ', 'cc', '  dd'], { widthPt: 50 }],
    ] as const) {
      const split = laid(parts, options);
      expect(split.ends).toEqual(laid(joined, options, '<w:b/>').ends);
      expect(split.clusters).toEqual(laid(joined, options, '<w:b/>').clusters);
    }
  });
});

describe('a run that is a unit of its own beside a paint seam', () => {
  const text = (value: string, extra: object = {}) => ({
    type: 'text', text: value, bold: false, italic: false, underline: false, strikethrough: false, fontSize: 12,
    color: null, fontFamily: 'serif', isLink: false, background: null, vertAlign: null, allCaps: false,
    smallCaps: false, doubleStrikethrough: false, ...extra,
  }) as unknown as DocRun;
  const segments = (runs: DocRun[]) => buildSegments(runs, { pageIndex: 0, totalPages: 1 })
    .filter((segment): segment is LayoutTextSeg => 'text' in segment)
    .map((segment) => [segment.text, segment.color, segment.sourceRunIndex, segment.paintRanges?.map((range) => range.runIndex)]);

  it.each<[string, object]>([
    ['a note reference', { noteRef: { kind: 'footnote', id: '1' }, vertAlign: 'superscript' }],
    ['a symbol in another font', { fontFamily: 'Symbol' }],
    ['a fitText unit', { fitTextVal: 400 }],
    ['an upright cell of vertical text', { eastAsianVert: true }],
  ])('keeps %s out of the text around it, in its own paint', (_name, unit) => {
    // The unit is red between black text: neither neighbour joins it, and
    // the two halves of each neighbour (black, then blue) still join.
    expect(segments([text('a'), text('b', { color: '0000FF' }), text('1', { ...unit, color: 'FF0000' }), text('c'),
      text('d', { color: '0000FF' })])).toEqual([
      ['ab', null, 0, [0, 1]],
      ['1', 'FF0000', 2, undefined],
      ['cd', null, 3, [3, 4]],
    ]);
  });
});

// Seeded random text, in runs that alternate a paint property. A case is
// exact unless one of two authored units is in it, which are seams of their
// own whatever the formatting: a run holding a noBreakHyphen (U+2011 below;
// the whole run is the unit, text-sequence.ts visibleTextRun) and a run
// that begins with U+0020 (WORD_SOURCE_RUN_SPACE_SEQUENCE). Those cases are
// only held to cutting no grapheme cluster.

const WORDS = ['a', 'a', 'b', '1', '-', '-', '\u2013', '\u2014', ' '];
const LATIN = ['a', 'a', 'b', 'n', '1', '2', '-', '-', '\u2013', '\u2014', ' ', ' ', ')', '(', '/', '>', '<', '_', ',', '.',
  ':', '"', '\u00a0', '\u2011', '\u201c', '\u201d', '\u2026', '%', '$'];
const CJK = ['a', '1', ' ', '\u6f22', '\u5b57', '\u6f22', '\u5b57', '\u3041', '\u30fc', '\u3001', '\u3002', '\u300c', '\u300d',
  '\uff08', '\uff09', '\u{20BB7}', '\u2014', '\u2026', '\u3000', '\uff01', '\u30a2', '\uac00'];
const MIXED = ['a', 'a', 'b', 'n', '1', '2', '-', '-', '-', '-', '\u2013', '\u2013', '\u2014', '\u2014', ' ', ' ',
  ')', '(', '/', '>', '<', '_', ',', '.', ':', '"', '\u05d0', '\u6f22', '\u5b57', '\u3041', '\u30fc',
  '\u3001', '\u3002', '\u300c', '\u300d', '\uff08', '\uff09', '\u{20BB7}', '\u200d', '\u0301', '\u00a0', '\u2011'];
const THAI = ['a', '1', ' ', '\u0e01', '\u0e32', '\u0e23', '\u0e44', '\u0e17', '\u0e22', '\u0e04', '\u0e19', '\u0e14',
  '\u0e35', '\u0e21', '\u0e48', '\u0e2d', '\u0e07', '\u6f22', ',', '-'];
const BIDI = ['a', 'b', 'n', '1', '-', '-', '\u2013', '\u2014', ' ', ' ', ' ', ' ', '\u05d0', '\u05d0', '\u05d0', '\u05d0',
  '\u6f22', '\u{20BB7}', '\u30fc', ')', '(', '/', '"'];
const CLUSTERS = ['a', '1', '-', '-', '\u2013', '\u2014', '\u2014', '\u5b57', '\u6f22', '\u3041', ' ',
  '\u200d', '\u200d', '\u200c', '\u0301', '\u0301', '\ufe0f', '\u3099', '\u{1F469}', '\u{1F1EF}'];
// Words as documents hold them, for narrow cells: dictionary words, Latin
// words and numbers, CJK words and the marks between them.
const PHRASES = ['ประเทศไทย', 'ภาษา', 'โรงพยาบาล', 'มหาวิทยาลัย', 'cat', 'Word', 'PDF', '2024', '日本語', '漢字', 'カタカナ',
  ',', '.', ':', '(', ')', '!', '?', '、', '。', ' ', ' ', ' '];
const KERNING = ['A', 'A', 'V', 'V', 'T', 'a', '-', ' ', ' ', '\u6f22'];
const LANGUAGES = [undefined, 'ja-JP', 'zh-CN', 'zh-TW', 'ko-KR'] as const;

function random(seed: number): () => number {
  let state = seed;
  return () => (state = (Math.imul(state, 1664525) + 1013904223) >>> 0) / 2 ** 32;
}

function generate(next: () => number, alphabet: readonly string[], rtlParagraph: boolean) {
  const pick = <T>(values: readonly T[]): T => values[Math.floor(next() * values.length)]!;
  const length = 3 + Math.floor(next() * (alphabet === PHRASES ? 6 : 12));
  let text = '';
  for (let index = 0; index < length; index += 1) text += pick(alphabet);
  text = text.replace(/^[\u200d\u200c\u0301\ufe0f\u3099 ]+/u, '').replace(/ +$/u, '') || '-';
  // The corpora without a dash of their own always hold one.
  if (alphabet !== LATIN && alphabet !== CJK && alphabet !== THAI && alphabet !== PHRASES && !/[-\u2013\u2014]/u.test(text)) {
    text += pick(['-', '--', '\u2013', '\u2014']) + pick(['a', '\u6f22', ')', '1']);
  }
  const parts: string[] = [];
  let current = '';
  for (const character of text) {
    if (current && next() < 0.3) { parts.push(current); current = ''; }
    current += character;
  }
  parts.push(current);
  const eastAsia = pick(LANGUAGES);
  const kinsokuOff = next() < 0.1;
  const overflowPunct = next() < 0.5;
  const language = eastAsia ?? 'ja-JP';
  const custom = next() < 0.15
    ? (next() < 0.5 ? { after: pick(['-', '\u2013\u2014-', '\u2014']) } : { before: pick(['-', '\u2013', '\u2014-a']) })
    : undefined;
  const container = next();
  const options: Options = {
    widthPt: 30 + 10 * Math.floor(next() * 8),
    ...(eastAsia ? { eastAsia } : {}),
    ...(container < 0.45 ? { table: true } : container < 0.6 ? { table: true, autoFit: true } : {}),
    paragraphProperties: `${rtlParagraph ? '<w:bidi/>' : ''}${kinsokuOff ? '<w:kinsoku w:val="0"/>' : ''}${
      overflowPunct ? '' : '<w:overflowPunct w:val="0"/>'}`,
    ...(custom ? { settings: 'after' in custom
      ? `<w:noLineBreaksAfter w:lang="${language}" w:val="${custom.after}"/>`
      : `<w:noLineBreaksBefore w:lang="${language}" w:val="${custom.before}"/>` } : {}),
  };
  return { text, parts, options, kinsokuOff, overflowPunct, rtlParagraph,
    tables: {
      eastAsiaLanguage: eastAsia,
      ...(custom?.after !== undefined ? { noLineBreaksAfter: [{ lang: language, val: custom.after }] } : {}),
      ...(custom?.before !== undefined ? { noLineBreaksBefore: [{ lang: language, val: custom.before }] } : {}),
    } };
}


/** Cases per corpus: 150 by default, SEAM_PARITY_CASES for a larger run. */
const CASES = Number(process.env.SEAM_PARITY_CASES ?? 150);

const CORPORA: readonly [string, readonly string[], boolean][] = [
  ['words', WORDS, false],
  ['latin', LATIN, false],
  ['cjk', CJK, false],
  ['mixed', MIXED, false],
  ['thai', THAI, false],
  ['bidirectional', BIDI, false],
  ['right-to-left', BIDI, true],
  ['cluster', CLUSTERS, false],
  // (Dictionary words, Latin words, numbers, CJK and marks in narrow cells.)
  ['phrases', PHRASES, false],
  // (Pairs the probe canvas kerns, in runs with kerning on.)
  ['kerned', KERNING, false],
];

function digest(text: string): string {
  let hash = 0x811c9dc5;
  for (let index = 0; index < text.length; index += 1) hash = Math.imul(hash ^ text.charCodeAt(index), 0x01000193) >>> 0;
  return hash.toString(16).padStart(8, '0');
}

describe('random text cut into runs', () => {
  it.each(CORPORA)('lays %s text out as one run where its runs differ in paint', (name, alphabet, rtl) => {
    const next = random(2545);
    let exact = 0;
    let lineEnds = 0;
    const dependent: string[] = [];
    const clusterCuts: string[] = [];
    for (let index = 0; index < CASES; index += 1) {
      const { text, parts, options, kinsokuOff } = generate(next, alphabet, rtl);
      // A paragraph with kinsoku off takes its line-edge rule by whether its
      // runs are all underlined or struck alike (kinsoku-off-edges.ts
      // japaneseOffOrdinarySource), which one run always is.
      const paint = PAINTS[index % PAINTS.length]!;
      const alternate = kinsokuOff && /<w:(?:u|strike) /u.test(paint.replace('/>', ' />')) ? COLOUR : paint;
      const properties = alphabet === KERNING ? KERNED : '';
      const whole = laid([text], options, alternate, properties);
      const split = laid(parts, options, alternate, properties);
      if (!parts.some((part, at) => part.includes('\u2011') || (at > 0 && part.startsWith(' ')))) {
        exact += 1;
        if (whole.ends.join() !== split.ends.join()) lineEnds += 1;
        if (whole.ends.join() !== split.ends.join() || whole.clusters.join() !== split.clusters.join()) {
          dependent.push(`${index} ${JSON.stringify(parts)} ${JSON.stringify(options)}`);
        }
      }
      // (A line ends after a U+0020 whatever follows it, a mark or joiner
      // that extends the space included.)
      const boundaries = new Set([0, ...graphemeClusterOffsets(text), text.length]);
      for (const end of [...whole.ends, ...split.ends]) {
        if (!boundaries.has(end) && text[end - 1] !== ' ') clusterCuts.push(`${JSON.stringify(parts)} at ${end}`);
      }
    }
    // A larger run reports its counts (vitest --disableConsoleIntercept).
    if (process.env.SEAM_PARITY_CASES) console.info(`${name}: ${exact} of ${CASES} cases held exact, ${dependent.length} differ (${lineEnds} in a line end)`);
    expect(clusterCuts).toEqual([]);
    expect(dependent).toEqual([]);
  }, 600_000);

  it('leaves the lines of runs that differ in a metric as they were', () => {
    // Bold changes advances in a real font: its seam stays a segment
    // boundary. The digest is of these lines before paint seams were joined.
    const lines: string[] = [];
    for (const [, alphabet, rtl] of CORPORA) {
      if (alphabet === KERNING) continue;
      const next = random(2545);
      for (let index = 0; index < 150; index += 1) {
        const { parts, options } = generate(next, alphabet, rtl);
        lines.push(laid(parts, options, '<w:b/>').ends.join());
      }
    }
    expect(digest(lines.join('\n'))).toBe('8a6c49d5');
  }, 600_000);
});
