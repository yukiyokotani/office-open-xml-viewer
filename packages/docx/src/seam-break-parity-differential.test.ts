import { beforeAll, describe, expect, it } from 'vitest';
import { Canvas } from 'skia-canvas';
import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import {
  canvas, initParser, paragraphLayouts, parse, r, runs, type Options,
} from './test-support/one-paragraph-layout.test-support.js';
import { buildSegments, type LayoutTextSeg } from './line-layout.js';
import type { TextPlacement } from './layout/types.js';
import type { DocRun } from './types.js';
import { renderDocumentToCanvas } from './renderer.js';
import { paintSpanDraws } from './paint/paint-span-draws.js';
import { visualClusterStartXPt } from './layout/visual-cluster-geometry.js';
import { inkJoinsAcross } from './line-breaker/text-sequence.js';
import { readdirSync, readFileSync } from 'node:fs';
import { DocxArchive } from './wasm/docx_parser.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { DocxDocumentModel } from './types.js';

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
  /** `line:start:x:advance` of every retained cluster. */
  readonly clusters: string[];
  /** `line:text:x` of every paint operation. */
  readonly ops: string[];
  /** The paint identity of each source offset a cluster starts at. */
  readonly paint: Map<number, string>;
}

const KERNED = '<w:kern w:val="2"/>';

/** Asserts, for a piece in several paints, that paint fills every operation
 * exactly once (in the order of the operations, each whole, or under clips
 * that partition the line), and that every cluster is filled in the paint
 * of the run its source belongs to: the spans name all the clusters in
 * order, the run that owns a cluster's source offset (`sourceRuns`, rebased
 * with the text) is one of its span's, the draw that covers the cluster is
 * of its span's paint, and (with `runColors`, the paragraph's runs' own
 * colours) that colour is the run's. Returns whether the piece holds
 * several paints. */
function expectEveryOperationDrawnOnce(placement: TextPlacement, runColors?: readonly (string | null)[]): boolean {
  const spans = placement.paintSpans;
  if (!spans) return false;
  const draws = paintSpanDraws(placement);
  expect(draws.map((draw) => draw.op)).toEqual([...draws.map((draw) => draw.op)].sort((left, right) => left - right));
  expect([...new Set(draws.map((draw) => draw.op))]).toEqual(placement.paintOps.map((_, index) => index));
  placement.paintOps.forEach((_, op) => {
    const own = draws.filter((draw) => draw.op === op);
    for (const draw of own) expect(spans[draw.span]).toBeDefined();
    if (own.length === 1 && !own[0]!.clip) return;
    const clips = own.flatMap((draw) => draw.clip!).sort((left, right) =>
      (left.fromPt ?? Number.NEGATIVE_INFINITY) - (right.fromPt ?? Number.NEGATIVE_INFINITY));
    expect(clips[0]!.fromPt).toBeUndefined();
    expect(clips.at(-1)!.toPt).toBeUndefined();
    clips.slice(1).forEach((clip, index) => {
      expect(clip.fromPt).toBe(clips[index]!.toPt);
      expect(clip.fromPt).toBeDefined();
    });
  });
  expect(spans.flatMap((span) => [span.clusters.start, span.clusters.end]))
    .toEqual(spans.flatMap((span, index) => [index === 0 ? 0 : spans[index - 1]!.clusters.end,
      index === spans.length - 1 ? placement.clusters.length : spans[index + 1]!.clusters.start]));
  const paint = (span: number) => JSON.stringify([spans[span]!.color, spans[span]!.background ?? null]);
  spans.forEach((span, index) => {
    for (let at = span.clusters.start; at < span.clusters.end; at += 1) {
      const cluster = placement.clusters[at]!;
      const owner = placement.sourceRuns?.find((candidate) =>
        candidate.range.start <= cluster.range.start && cluster.range.start < candidate.range.end);
      if (placement.sourceRuns) {
        expect(owner, `the run of the cluster at ${cluster.range.start}`).toBeDefined();
        expect(owner!.sourceRunIndex).toBeGreaterThanOrEqual(span.sourceRunIndex);
        if (spans[index + 1]) expect(owner!.sourceRunIndex).toBeLessThan(spans[index + 1]!.sourceRunIndex);
        if (runColors) {
          expect(span.color.kind === 'explicit' ? span.color.color.slice(1).toUpperCase() : null)
            .toBe(runColors[owner!.sourceRunIndex]?.toUpperCase() ?? null);
        }
      }
      // The draw over the cluster: of its operation, whole, or the one
      // whose clip holds the middle of where the cluster is painted.
      const op = placement.paintOps.findIndex((operation) =>
        operation.range.start <= cluster.range.start && cluster.range.start < operation.range.end);
      const own = draws.filter((draw) => draw.op === op);
      const atPt = visualClusterStartXPt(placement, at) - placement.bounds.xPt + cluster.advancePt / 2;
      const covering = own.filter((draw) => !draw.clip || draw.clip.some((clip) =>
        (clip.fromPt ?? Number.NEGATIVE_INFINITY) <= atPt && atPt < (clip.toPt ?? Number.POSITIVE_INFINITY)));
      // (A cluster without extent in an operation cut by a seam stands on
      // the seam itself: its ink is shared out by position.)
      if (own.length > 1 && !(cluster.advancePt > 0)) continue;
      expect(covering.map((draw) => paint(draw.span)), `the paint of the cluster at ${cluster.range.start}`).toEqual([paint(index)]);
    }
  });
  return true;
}

/** `properties` with {@link KERNED} lay out on the probe canvas that kerns
 * `AV` and `VA`. */
function laid(parts: readonly string[], options: Options, alternate = COLOUR, properties = ''): Laid {
  return laidXml(runs(parts, properties, alternate), options, parts.join(''), properties.includes(KERNED));
}

function laidXml(xml: string, options: Options, text: string, kerned = false): Laid {
  const parts = [text];
  const doc = parse(xml, options);
  const first = doc.body[0] as { type: string; runs?: readonly { color?: string | null }[] } | undefined;
  // (The paragraph's runs' own colours; the paragraph of a table is in its cell.)
  const runColors = first?.type === 'paragraph' ? first.runs?.map((run) => run.color ?? null) : undefined;
  const paragraphs = paragraphLayouts(doc, canvas(kerned));
  const ends: number[] = [];
  const clusters: string[] = [];
  const ops: string[] = [];
  const paint = new Map<number, string>();
  const bidi = /[\u0590-\u08ff]/u.test(parts.join(''));
  for (const paragraph of paragraphs) {
    for (const line of paragraph.lines) {
      ends.push(line.range.end);
      const row = String(ends.length).padStart(4, '0');
      for (const placement of line.placements) {
        if (placement.kind !== 'text') continue;
        const text: TextPlacement = placement;
        expectEveryOperationDrawnOnce(text, runColors);
        for (const operation of text.paintOps) {
          ops.push(`${row}:${operation.text}:${(text.origin.xPt + operation.offset.xPt).toFixed(4)}`);
        }
        for (const [index, cluster] of text.clusters.entries()) {
          clusters.push(`${row}:${String(cluster.range.start).padStart(5, '0')}:${
            (text.origin.xPt + cluster.offset.xPt).toFixed(4)}:${cluster.advancePt.toFixed(4)}`);
          // What is painted at the middle of the cluster: the colour of the
          // span that holds it, and the rules and backgrounds over it.
          const middle = text.origin.xPt + cluster.offset.xPt + cluster.advancePt / 2;
          const span = text.paintSpans?.find((candidate) => index < candidate.clusters.end);
          const over = (from: number, to: number) => bidi || (from <= middle && middle < to);
          paint.set(cluster.range.start, JSON.stringify([
            span ? span.color : text.color,
            text.highlightFragments?.filter((fragment) => over(fragment.rect.xPt, fragment.rect.xPt + fragment.rect.widthPt))
              .map((fragment) => fragment.color) ?? [],
            text.decorations.filter((decoration) => over(decoration.from.xPt, decoration.to.xPt))
              .map((decoration) => [decoration.kind, decoration.color]),
            span && !bidi ? span.intervals.some((interval) => over(text.bounds.xPt + interval.fromPt,
              text.bounds.xPt + interval.toPt)) : true,
          ]));
        }
      }
    }
  }
  return { ends, clusters: clusters.sort(), ops: ops.sort(), paint };
}

/** Whether a seam of `parts` (each a unit of one paint) is one whose paints
 * cannot be drawn apart in one shaped text (text-sequence.ts
 * inkJoinsAcross): the units stay texts of their own there. */
function joinsInk(parts: readonly string[]): boolean {
  return parts.some((part, index) => index > 0 && inkJoinsAcross(parts[index - 1]!, part));
}

// The classes inkJoinsAcross names, by example.
it('names the seams whose paints cannot be drawn apart in one shaped text', () => {
  const joins = (before: string, after: string) => inkJoinsAcross(before, after);
  // Cursive scripts, joined across the seam or not (Arabic, Syriac, N'Ko,
  // Mongolian, Adlam), beside other text too.
  for (const [before, after] of [['\u0628', '\u0628'], ['\u0628\u0627', '\u0628'], ['a', '\u0628'], ['\u0628 ', 'a'],
    ['\u0712', '\u0712'], ['\u07ca', '\u07ca'], ['\u1820', '\u1820'], ['\u{1e922}', '\u{1e922}'], ['\u0628', '\u064e']]) {
    expect(joins(before!, after!), `${before}|${after}`).toBe(true);
  }
  // A seam that may lie inside a grapheme cluster: a mark, joiner, jamo,
  // spacing vowel or regional indicator on either side of it. The rule is
  // local: it asks no segmentation, so an indicator pair is never counted.
  for (const [before, after] of [['\u05d0', '\u05b8'], ['\u{1F469}', '\u200d\u{1F469}'], ['\u{1F469}\u200d', '\u{1F469}'],
    ['\u{1F1EF}', '\u{1F1F5}'], ['\u{1F1FA}\u{1F1F8}', '\u{1F1EF}'], ['\u{1F1E6}'.repeat(9), '\u{1F1E7}'], ['\u0e19', '\u0e33'],
    ['\u0e27', '\u0e34'], ['a', '\u0301'], ['\u304b', '\u3099'], ['\u0915', '\u094d'], ['\u0915\u094d', '\u0937'],
    ['\u1100', '\u1161'], ['\uac00', '\u11a8'], ['\u{1F44D}', '\u{1F3FD}'], ['a', '\ufe0f'], ['a\u200d', 'b']]) {
    expect(joins(before!, after!), `${before}|${after}`).toBe(true);
  }
  // A unit that begins with such a part detached from its base takes no
  // paint seam on either side.
  for (const [before, after] of [['\u3099', '\u306a'], ['\u094d\u0937', '\u0924'], ['\u0e34\u0e17', '\u0e22'], ['\u{1F1F8}a', 'b']]) {
    expect(joins(before!, after!), `${before}|${after}`).toBe(true);
  }
  // One text: scripts that do not join, between whole clusters.
  for (const [before, after] of [['a', 'b'], ['\u05d0', '\u05d1'], ['\u6f22', '\u5b57'], ['\u0e27\u0e34\u0e17', '\u0e22'],
    ['\u0e01', '\u0e32'], ['\u0915\u094d\u0937', '\u0924'], ['\u304c', '\u306a'], ['\uac00', '\uac01'], ['\u{1F469}', 'a'],
    ['', 'a'], ['a', '']]) {
    expect(joins(before!, after!), `${before}|${after}`).toBe(false);
  }
});

/** Asserts that `parts` lay out exactly as their text in one run. */
function expectAsOneRun(parts: readonly string[], options: Options, alternate = COLOUR, properties = ''): void {
  const whole = laid([parts.join('')], options, alternate, properties);
  const split = laid(parts, options, alternate, properties);
  expect(split.ends).toEqual(whole.ends);
  expect(split.clusters).toEqual(whole.clusters);
  expect(split.ops).toEqual(whole.ops);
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
    ['มหา¦วิทยา¦ลัย', 60, { eastAsia: 'ja-JP' }],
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

  it('gives every run its own paint, cluster by cluster', () => {
    const parts = ['aaa b', 'bb\u6f22', '\u6f22 e', '\u0301cc'];
    const split = laid(parts, { widthPt: 70 });
    const [plain, red] = [split.paint.get(0), split.paint.get(5)];
    expect(red).not.toBe(plain);
    // (The probe font gives U+0301 a cluster and a cell of its own, which
    // its run paints; a mark shaped into its base's cluster is painted with
    // the base, where it stands.)
    expect([...split.paint].sort((a, b) => a[0] - b[0]).map(([, paint]) => paint === red ? 'r' : paint === plain ? '-' : '?').join(''))
      .toBe('-----rrr---rrr');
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
    // The two runs are one piece, shaped and painted as one text: the red
    // run's stretch of it starts where `A` ends inside the kerned pair.
    const [piece, bold] = paragraphLayouts(parse(r('A', KERNED) + r('VATAR', KERNED + COLOUR) + r('B', `${KERNED}<w:b/>`), options),
      canvas(true))[0]!.lines[0]!.placements.filter((placement): placement is TextPlacement => placement.kind === 'text');
    expect(piece!.paintOps.map((operation) => [operation.text, operation.offset.xPt])).toEqual([['AVATAR', 0]]);
    expect(piece!.paintSpans?.map((span) => [span.clusters, span.sourceRunIndex, span.color, span.intervals])).toEqual([
      [{ start: 0, end: 1 }, 0, { kind: 'default' }, [{ fromPt: 0, toPt: 10 }]],
      [{ start: 1, end: 6 }, 1, { kind: 'explicit', color: '#c00000' }, [{ fromPt: 10, toPt: 56 }]],
    ]);
    expect([bold!.text, bold!.origin.xPt]).toEqual(['B', 56]);
    for (const marked of ['AV¦AV A¦VA VAV¦A AVA', 'A¦V¦A¦V¦A¦V A¦V¦A', 'TAV¦A-AV¦AT']) {
      for (const paragraphProperties of ['', '<w:jc w:val="both"/>', '<w:jc w:val="distribute"/>']) {
        expectAsOneRun(marked.split('¦'), { widthPt: 70, paragraphProperties }, COLOUR, KERNED);
      }
    }
  });

  it('leaves letters that join across a paint seam to runs that are texts of their own', () => {
    // Canvas fills a shaped text whole, and the extents of joined glyphs
    // are not their clusters' advances: neither a clip nor a text drawn in
    // parts gives each letter its paint. Such a seam stays the boundary it
    // was (text-sequence.ts inkJoinsAcross), like a seam of another kind.
    const k = `${KERNED}<w:rtl/>`;
    const options = { widthPt: 100, paragraphProperties: '<w:bidi/>' };
    const pieces = (xml: string, context = canvas(true)) => paragraphLayouts(parse(xml, options), context)[0]!.lines
      .map((line) => line.placements.map((placement) => placement.kind === 'text'
        ? [placement.text, placement.origin, placement.bounds, placement.clusters.map((cluster) => cluster.advancePt),
          placement.paintOps.map((operation) => operation.text), placement.color] : placement.kind));
    // (A seam of another kind that changes no glyph.)
    const other = '<w:snapToGrid w:val="0"/>';
    const real = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:rtl/><w:szCs w:val="40"/>';
    for (const [properties, context] of [[k, canvas(true)],
      [real, new Canvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D]] as const) {
      const split = pieces(r('\u0628', properties) + r('\u0628\u0628', properties + COLOUR), context);
      expect(split).toEqual(pieces(r('\u0628', properties) + r('\u0628\u0628', properties + COLOUR + other), context));
      expect(split[0]!.map((piece) => Array.isArray(piece) ? piece[0] : piece).sort()).toEqual(['\u0628', '\u0628\u0628']);
    }
    // Through a transparent mark too, and a mark in a paint of its own is
    // a text of its own (a red fatha on a black letter).
    for (const xml of [r('\u0628\u064e', k) + r('\u0628', k + COLOUR), r('\u0628', k) + r('\u064e', k + COLOUR)]) {
      expect(pieces(xml)[0]).toHaveLength(2);
    }
    // Letters that do not join across the seam (alef joins only the letter
    // before it) too: the clusters of a cursive word are not where its
    // glyphs stand, least of all condensed. Nor does cursive text join a
    // sequence that holds a paint seam.
    for (const xml of [r('\u0628\u0627', k) + r('\u0628', k + COLOUR),
      r('\u0628', k) + r('a', k) + r('b', k + COLOUR), r('a', k) + r('b', k + COLOUR) + r('\u0628', k + COLOUR + '<w:lang w:bidi="ar-SA"/>')]) {
      const texts = paragraphLayouts(parse(xml, options), canvas(true))[0]!
        .lines[0]!.placements.filter((placement): placement is TextPlacement => placement.kind === 'text');
      expect(texts.every((placement) => placement.paintSpans === undefined || !placement.text.includes('\u0628')), xml).toBe(true);
      expect(texts.filter((placement) => placement.text.includes('\u0628')).every((placement) => !/[ab]/u.test(placement.text)
        || placement.paintSpans === undefined), xml).toBe(true);
    }
  });

  it('leaves a paint seam of condensed text the seam it was', () => {
    // Text set tighter than its glyphs' advances (text-sequence.ts
    // condensed) cannot be told apart by the stretches of its clusters: a
    // cluster may be narrower than its glyph, or floored at nothing
    // (WORD_CONDENSED_SPACING_ADVANCE_FLOOR). Its paint seams are laid out
    // as a seam of another kind that changes no glyph; expanded text is one
    // text.
    const other = '<w:snapToGrid w:val="0"/>';
    for (const marked of ['AV¦AV A¦VA VAV¦A AVA', 'A¦V¦A¦V¦A¦V A¦V¦A']) {
      for (const spacing of [-180, -60, -20]) {
        const properties = `${KERNED}<w:spacing w:val="${spacing}"/>`;
        const split = laid(marked.split('¦'), { widthPt: 70 }, COLOUR, properties);
        const apart = laid(marked.split('¦'), { widthPt: 70 }, other, properties);
        expect([split.ends, split.clusters, split.ops]).toEqual([apart.ends, apart.clusters, apart.ops]);
      }
      expectAsOneRun(marked.split('¦'), { widthPt: 70 }, COLOUR, `${KERNED}<w:spacing w:val="40"/>`);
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

describe('the paint of a piece that holds several runs', () => {
  /** What a page draws: every text with its fill and the clip it is under,
   * and every filled rectangle and stroked rule. */
  async function painted(xml: string, options: Options, page = 0, prepare?: (doc: DocxDocumentModel) => void) {
    const measure = canvas(true);
    const drawn: string[] = [];
    let path: number[][] = [];
    let clip: number[][] | undefined;
    const clips: (number[][] | undefined)[] = [];
    let line: number[] = [];
    const context = Object.assign(Object.create(measure) as Record<string, unknown>, {
      fillStyle: '#000000', strokeStyle: '#000000', lineWidth: 1, textAlign: 'left', textBaseline: 'alphabetic',
      direction: 'ltr', globalAlpha: 1, lineCap: 'butt', lineJoin: 'miter',
      save() { clips.push(clip); }, restore() { clip = clips.pop(); },
      beginPath() { path = []; line = []; }, closePath() {},
      rect(x: number, y: number, w: number, h: number) { path.push([x, y, w, h]); },
      clip() { clip = path; },
      moveTo(x: number) { line.push(x); }, lineTo(x: number) { line.push(x); },
      stroke(this: { strokeStyle: string }) { if (line.length > 1) drawn.push(`rule ${this.strokeStyle} ${line[0]}..${line.at(-1)}`); },
      fillRect(this: { fillStyle: string }, x: number, _y: number, w: number) { drawn.push(`fill ${this.fillStyle} ${x}..${x + w}`); },
      fillText(this: { fillStyle: string }, text: string, x: number) {
        // (The clip of a span: within the line, and open past the piece's ends.)
        const within = clip?.map(([from, , width]) => `${from! < 0 ? '' : from}..${from! + width! > 140 ? '' : from! + width!}`).join(' ');
        drawn.push(`text ${this.fillStyle} ${text}@${x}${within === undefined ? '' : ` in ${within}`}`);
      },
      fill() {}, strokeRect() {}, scale() {}, translate() {}, rotate() {}, setLineDash() {}, drawImage() {},
      clearRect() {}, arc() {}, quadraticCurveTo() {}, bezierCurveTo() {}, strokeText() {}, setTransform() {},
      resetTransform() {}, transform() {},
    });
    const doc = parse(xml, options);
    prepare?.(doc);
    await renderDocumentToCanvas(doc,
      { width: 0, height: 0, style: {}, getContext: () => context } as unknown as HTMLCanvasElement, page, { dpr: 1 });
    return drawn.filter((entry) => !entry.startsWith('fill #ffffff'));
  }

  it('keeps every run in its paint on a page the paragraph continues on, whatever its source offsets become', async () => {
    // The PAGE field's result grows from one character to two on the page
    // the paragraph continues on, so the lines there are laid out again from
    // a later source offset and their ranges rebased. A span names its
    // clusters by index, not by source offset.
    const short = (doc: DocxDocumentModel) => {
      const section = doc.section as unknown as Record<string, unknown> & { __sectionPlacement?: { pageGeometry?: Record<string, unknown> } };
      for (const geometry of [section, section.__sectionPlacement?.pageGeometry]) {
        if (geometry) Object.assign(geometry, { pageHeight: 80, marginTop: 5, marginBottom: 5 });
      }
    };
    const field = `<w:fldSimple w:instr=" PAGE ">${r('9')}</w:fldSimple>`;
    const options = { widthPt: 85, sectionProperties: '<w:pgNumType w:start="9"/>',
      paragraphProperties: '<w:widowControl w:val="0"/>' };
    const text = (xml: string) => painted(xml, options, 1, short).then((drawn) => drawn.filter((entry) => entry.startsWith('text')));
    const split = await text(field + r(' first line words ') + r('AAA') + r('B', COLOUR) + r(' CCC ') + r('D') + r('E', COLOUR));
    // The same text in runs that are pieces of their own (bold is no wider
    // in the probe font): which text is red.
    const apart = await text(field + r(' first line words ') + r('AAA') + r('B', `${COLOUR}<w:b/>`) + r(' CCC ') + r('D')
      + r('E', `${COLOUR}<w:b/>`));
    expect(apart).toEqual(['text #000000 AAA@0', 'text #c00000 B@30', 'text #000000  @40', 'text #000000 CCC @50',
      'text #000000 D@0', 'text #c00000 E@10']);
    expect(split).toEqual(['text #000000 AAAB@0 in ..30', 'text #c00000 AAAB@0 in 30..', 'text #000000  @40',
      'text #000000 CCC @50', 'text #000000 DE@0 in ..10', 'text #c00000 DE@0 in 10..']);
  });

  it('draws the one text once for each run, clipped to the stretch that run owns', async () => {
    const black = '<w:color w:val="000000"/>';
    const split = await painted(r('A', KERNED + black) + r('VATAR', `${KERNED}${COLOUR}<w:u w:val="single"/>`)
      + r('B', `${KERNED}<w:b/>${black}`), { widthPt: 200 });
    // The red run's glyphs are those of `AVATAR`, kerned to the `A`; its rule
    // runs under its own stretch, and the bold `B` follows the whole text.
    expect(split).toEqual([
      'text #000000 AVATAR@0 in ..10',
      'text #c00000 AVATAR@0 in 10..',
      'rule #c00000 10..56',
      'text #000000 B@56',
    ]);
    // One run draws the same text once, unclipped.
    expect(await painted(r('AVATAR', KERNED + black) + r('B', `${KERNED}<w:b/>${black}`), { widthPt: 200 }))
      .toEqual(['text #000000 AVATAR@0', 'text #000000 B@56']);
  });

  it('gives every stretch its own background, rule and automatic contrast', async () => {
    const drawn = await painted(r('aa') + r('bb', '<w:highlight w:val="black"/>') + r('cc', '<w:strike/>')
      + r('dd', '<w:u w:val="single"/>') + r('ee', '<w:u w:val="single"/>') + r('ff', `<w:u w:val="single"/>${COLOUR}`),
    { widthPt: 200 });
    expect(drawn).toEqual([
      'fill #000000 20..40',
      // (Runs of one colour over one background are drawn together.)
      'text #000000 aabbccddeeff@0 in ..20 40..100',
      // (Automatic text over the black highlight.)
      'text #FFFFFF aabbccddeeff@0 in 20..40',
      'text #c00000 aabbccddeeff@0 in 100..',
      'rule #000000 40..60',
      // (Runs that share a rule share one stroke; the red run's is its own.)
      'rule #000000 60..100',
      'rule #c00000 100..120',
    ]);
  });

  it('draws an operation once for each paint it holds, however many runs it is cut into', async () => {
    const text = 'abcdefghij'.repeat(4);
    const alternating = await painted(runs([...text], '', COLOUR), { widthPt: 400 });
    expect(alternating.filter((entry) => entry.startsWith('text'))).toHaveLength(2);
    // Every run in a colour of its own: once per cluster at most.
    const rainbow = await painted([...text].map((character, index) =>
      r(character, `<w:color w:val="${(index * 4099).toString(16).padStart(6, '0')}"/>`)).join(''), { widthPt: 400 });
    expect(rainbow.filter((entry) => entry.startsWith('text'))).toHaveLength(text.length);
  });

  it('draws an operation that lies in one run once, unclipped, wherever it stands', async () => {
    // Upright vertical text draws every cluster as an operation of its
    // own: each is its run's, drawn once and unclipped, in the order of the
    // text whichever runs share a colour.
    const upright = { widthPt: 200, sectionProperties: '<w:textDirection w:val="tbRl"/>' };
    const colours = (entries: readonly string[]) => entries.map((entry) => entry.replace(/@.*$/u, ''));
    const three = (properties: string) => ['000000', 'C00000', '000000'].map((colour) =>
      r('\u6f22', `${properties}<w:color w:val="${colour}"/>`)).join('');
    const [piece] = paragraphLayouts(parse(three(''), upright), canvas())[0]!.lines[0]!
      .placements.filter((placement): placement is TextPlacement => placement.kind === 'text');
    expect([piece!.text, piece!.paintOps.length, piece!.paintSpans?.length]).toEqual(['\u6f22\u6f22\u6f22', 3, 3]);
    expect(colours(await painted(three(''), upright))).toEqual(['text #000000 \u6f22', 'text #c00000 \u6f22', 'text #000000 \u6f22']);
    expect((await painted(three(''), upright)).some((entry) => entry.includes(' in '))).toBe(false);
    // So does every pass of a run effect (the shadows, then the glyphs).
    const shadowed = colours(await painted(three('<w:shadow/>'), upright));
    expect(shadowed).toHaveLength(6);
    expect(shadowed.slice(3)).toEqual(['text #000000 \u6f22', 'text #c00000 \u6f22', 'text #000000 \u6f22']);
    expect(shadowed[0]).toBe(shadowed[2]);
    expect(shadowed[1]).not.toBe(shadowed[0]);
    const many = await painted(runs([...'\u6f22'.repeat(150)], '', COLOUR), upright);
    expect(many).toHaveLength(150);
    expect(many.some((entry) => entry.includes(' in '))).toBe(false);
  });

  async function pixels(xml: string, options: Options, width = 300): Promise<Uint8ClampedArray> {
    const surface = new Canvas(1, 1);
    await renderDocumentToCanvas(parse(xml, options), surface as unknown as HTMLCanvasElement, 0, { dpr: 2, width });
    return surface.getContext('2d').getImageData(0, 0, surface.width, surface.height).data as unknown as Uint8ClampedArray;
  }

  it('draws every bit of ink exactly once, as one run does', async () => {
    // Two paints of one colour (automatic and explicit black): the page is
    // that of one run, pixel for pixel. An operation cut by a seam is
    // clipped on device pixel boundaries, so nothing is drawn twice and no
    // background shows through where ink crosses the seam.
    const black = '<w:color w:val="000000"/>';
    for (const properties of [
      '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:spacing w:val="40"/>',
      '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:kern w:val="2"/>',
      '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:i/><w:outline/>',
    ]) {
      const whole = await pixels(r('iiAVAVfifi', properties), { widthPt: 150 });
      for (const cut of [1, 2, 5, 9]) {
        const split = await pixels(r('iiAVAVfifi'.slice(0, cut), properties)
          + r('iiAVAVfifi'.slice(cut), properties + black), { widthPt: 150 });
        expect(Buffer.from(split.buffer).equals(Buffer.from(whole.buffer)), `${properties} cut at ${cut}`).toBe(true);
      }
    }
    // Every pass of a run effect draws the operations of the piece in
    // their order, pass by pass, as one run's are.
    const slanted = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:i/><w:sz w:val="40"/>';
    for (const effect of ['<w:shadow/>', '<w:outline/>', '<w:emboss/>', '<w:imprint/>']) {
      const whole = await pixels(r('fff', slanted + effect), { widthPt: 150 });
      const split = await pixels(r('f', slanted + effect) + r('f', slanted + effect + black) + r('f', slanted + effect), { widthPt: 150 });
      expect(Buffer.from(split.buffer).equals(Buffer.from(whole.buffer)), effect).toBe(true);
    }
    // Right-to-left text that does not join (Hebrew) is one text too.
    const rtl = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:rtl/><w:szCs w:val="40"/>';
    const options = { widthPt: 150, paragraphProperties: '<w:bidi/>' };
    const hebrew = await pixels(r('\u05d0\u05d1\u05d2\u05d3', rtl), options);
    expect(Buffer.from((await pixels(r('\u05d0\u05d1', rtl) + r('\u05d2\u05d3', rtl + black), options)).buffer)
      .equals(Buffer.from(hebrew.buffer))).toBe(true);
  });

  it('paints joined letters and a mark in its own colour as runs that are texts of their own', async () => {
    // What cannot be told apart inside one shaped text (inkJoinsAcross) is
    // drawn as it was before paint seams were joined: the pixels of the
    // same runs with a seam of another kind that changes no glyph.
    const props = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:szCs w:val="40"/><w:rtl/>';
    const condensed = `${props}<w:spacing w:val="-100"/>`;
    const options = { widthPt: 200, paragraphProperties: '<w:bidi/>' };
    const other = '<w:snapToGrid w:val="0"/>';
    const redPixels = (data: Uint8ClampedArray) => {
      let count = 0;
      for (let at = 0; at < data.length; at += 4) if (data[at]! > 120 && data[at + 1]! < 80 && data[at + 2]! < 80) count += 1;
      return count;
    };
    const darkPixels = (data: Uint8ClampedArray) => {
      let count = 0;
      for (let at = 0; at < data.length; at += 4) if (data[at]! < 80 && data[at + 1]! < 80 && data[at + 2]! < 80) count += 1;
      return count;
    };
    for (const [first, second, properties] of [
      ['\u0628', '\u0628', props],
      ['\u0628\u0628', '\u0628\u0628', condensed],
      ['\u0628', '\u064e', props],
      // (Letters that do not join across the seam, condensed: Canvas draws
      // a cursive word narrower than its clusters.)
      ['\u0628\u0627', '\u0628\u0627', condensed],
    ] as const) {
      const split = await pixels(r(first, properties) + r(second, properties + COLOUR), options);
      const apart = await pixels(r(first, properties) + r(second, properties + COLOUR + other), options);
      expect(Buffer.from(split.buffer).equals(Buffer.from(apart.buffer)), `${first}|${second}`).toBe(true);
      expect(redPixels(split), `red ${first}|${second}`).toBeGreaterThan(0);
      expect(darkPixels(split), `black ${first}|${second}`).toBeGreaterThan(0);
    }
    // The same on the probe canvas: each run is drawn as its own text.
    const k = '<w:rtl/>';
    expect((await painted(r('\u0628', k) + r('\u0628', k + COLOUR), options)).map((entry) => entry.replace(/@.*$/u, '')).sort())
      .toEqual(['text #000000 \u0628', 'text #c00000 \u0628']);
    expect((await painted(r('\u0628', k) + r('\u064e', k + COLOUR), options)).map((entry) => entry.replace(/@.*$/u, '')).sort())
      .toEqual(['text #000000 \u0628', 'text #c00000 \u064e']);
  });

  it('leaves a paint seam that may lie inside a grapheme cluster to texts of their own', async () => {
    // The parts of a cluster have no place of their own in one shaped text,
    // and a part detached from its base is no cluster to tell apart by
    // position: such seams are laid out and painted as before paint seams
    // were joined, in every writing mode (text-sequence.ts
    // paintsStayApart). The oracle is the same runs with a seam of another
    // kind that changes no glyph wherever the paint changes.
    const props = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="40"/><w:szCs w:val="40"/>';
    const other = '<w:snapToGrid w:val="0"/>';
    const wide = { widthPt: 200 };
    const vertical = { widthPt: 200, sectionProperties: '<w:textDirection w:val="tbRl"/>' };
    type Part = readonly [text: string, paint: string];
    const plain = (parts: readonly Part[]) => (base: string, seam: (index: number) => string) =>
      parts.map(([text, paint], index) => r(text, base + paint + seam(index))).join('');
    // (Which runs take the other seam: every second unit of one paint.)
    const units = (parts: readonly Part[]) => {
      let unit = 0;
      return parts.map(([, paint], index) => (index > 0 && paint !== parts[index - 1]![1] ? unit += 1 : unit) % 2 === 1);
    };
    const cases: readonly (readonly [string, readonly Part[], Options,
      ((base: string, seam: (index: number) => string) => string)?])[] = [
      // A voiced sound mark in its own colour, upright and along the line:
      // the detached mark has no advance, and the text after it is no part
      // of its paint.
      ['vertical mark', [['\u304b', ''], ['\u3099', COLOUR], ['\u306a', '']], vertical],
      ['mark', [['\u304b', ''], ['\u3099', COLOUR], ['\u306a', '']], wide],
      // (The mark as the result of a field.)
      ['field mark', [['\u304b', ''], ['\u3099', COLOUR], ['\u306a', '']], wide, (base, seam) =>
        `${r('\u304b', base + seam(0))}<w:fldSimple w:instr=" QUOTE &quot;\u3099&quot; ">${r('\u3099', base + COLOUR + seam(1))}</w:fldSimple>${
          r('\u306a', base + seam(2))}`],
      // A Thai vowel mark: the consonant after it stands after the mark's
      // own advance.
      ['thai', [['\u0e01', ''], ['\u0e34', COLOUR], ['\u0e19', '']], wide],
      // A virama whose cluster a later run of its paint completes.
      ['conjunct', [['\u0915', ''], ['\u094d', COLOUR], ['\u0937', COLOUR], ['\u0924', '']], wide],
      // Regional indicators pair from the start of the text, not of a
      // sequence: no rule here counts them.
      ['indicators', [['\u{1F1FA}', ''], ['\u{1F1F8}', COLOUR], ['\u{1F1EF}', '']], wide],
      // (With a hidden run between them.)
      ['hidden run', [['\u{1F1FA}', ''], ['\u{1F1F8}', COLOUR], ['\u{1F1EF}', '']], wide, (base, seam) =>
        `${r('\u{1F1FA}', base + seam(0))}${r('x', `${base}<w:vanish/>`)}${r('\u{1F1F8}', base + COLOUR + seam(1))}${
          r('\u{1F1EF}', base + seam(2))}`],
      ['nine indicators', [['\u{1F1E6}'.repeat(9), ''], ['\u{1F1E7}', COLOUR]], wide],
      // Condensed text: a cluster's advance is less than its glyph's (the
      // stretch of the one letter in its own colour has no extent on the
      // device), or floored at nothing.
      ['condensed', [['da', '<w:spacing w:val="-110"/>'], ['t', `<w:spacing w:val="-110"/>${COLOUR}`], ['a', '<w:spacing w:val="-110"/>']], wide],
      ['floored', [['i', '<w:spacing w:val="-400"/>'], ['i', `<w:spacing w:val="-400"/>${COLOUR}`], ['i', '<w:spacing w:val="-400"/>']], wide],
      // A character grid whose pitch is less than the font size.
      ['tight grid', [['\u6f22\u5b57', ''], ['\u6f22', COLOUR], ['\u5b57', '']],
        { widthPt: 200, sectionProperties: '<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="-8192"/>' }],
    ];
    const layout = (xml: string, options: Options, context: CanvasRenderingContext2D) =>
      paragraphLayouts(parse(xml, options), context)[0]!.lines.map((line) => line.placements.map((placement) =>
        placement.kind === 'text' ? [placement.text, placement.origin, placement.bounds, placement.color,
          placement.clusters.map((cluster) => [cluster.range, cluster.offset, cluster.advancePt]),
          placement.paintOps.map((operation) => [operation.text, operation.range, operation.offset])] : placement.kind));
    for (const [name, parts, options, build = plain(parts)] of cases) {
      const apartAt = units(parts);
      for (const base of [props, '']) {
        const split = build(base, () => '');
        // (On a character grid, a seam that leaves the run on the grid.)
        const apart = build(base, (index) => apartAt[index] ? (name === 'tight grid' ? '<w:position w:val="0"/>' : other) : '');
        for (const context of [canvas(), new Canvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D]) {
          const laidOut = layout(split, options, context);
          expect(laidOut, `${name} layout`).toEqual(layout(apart, options, context));
          // (Every unit is a text of its own.)
          expect(laidOut.flat().filter((piece) => Array.isArray(piece)).length, `${name} pieces`)
            .toBeGreaterThanOrEqual(1 + apartAt.filter((value, at) => at > 0 && value !== apartAt[at - 1]).length);
        }
        const pixelsSplit = await pixels(split, options);
        expect(Buffer.from(pixelsSplit.buffer).equals(Buffer.from((await pixels(apart, options)).buffer)), `${name} pixels`).toBe(true);
        let red = 0;
        for (let at = 0; at < pixelsSplit.length; at += 4) {
          if (pixelsSplit[at]! > 120 && pixelsSplit[at + 1]! < 80 && pixelsSplit[at + 2]! < 80) red += 1;
        }
        // (An indicator is drawn in the colours of its own glyph.)
        // (And the floored letters lie under the last, as they did.)
        if (!/indicators|hidden|floored/u.test(name)) expect(red, `${name} red`).toBeGreaterThan(0);
        expect((await painted(split, options)).map((entry) => entry.replace(/@.*$/u, '')), `${name} paint`)
          .toEqual((await painted(apart, options)).map((entry) => entry.replace(/@.*$/u, '')));
      }
    }
  });

  it('keeps each run\'s ink where only blank advance is taken from a cluster', async () => {
    // Compressed full-width punctuation gives up its unused half, a
    // character grid of whole cells holds each glyph, and a justified line
    // moves its clusters apart: no cluster is narrower than its glyph, so
    // one text in several paints holds the ink of each colour that the
    // same runs hold as texts of their own (text-sequence.ts condensed).
    const font = '<w:rFonts w:ascii="Hiragino Sans" w:hAnsi="Hiragino Sans" w:eastAsia="Hiragino Sans"/><w:sz w:val="40"/>';
    const other = '<w:position w:val="0"/>';
    const ink = (data: Uint8ClampedArray) => {
      let red = 0;
      let dark = 0;
      for (let at = 0; at < data.length; at += 4) {
        if (data[at]! > 120 && data[at + 1]! < 80 && data[at + 2]! < 80) red += 1;
        else if (data[at]! < 80 && data[at + 1]! < 80 && data[at + 2]! < 80) dark += 1;
      }
      return [red, dark];
    };
    for (const [parts, options] of [
      [['\u6f22\u300d', '\u300c\u5b57\u3001', '\u300c\u6f22'], { widthPt: 200, eastAsia: 'ja-JP' }],
      [['\u6f22\u3002\u300d', '\uff08\u5b57\uff09', '\u3001\u6f22'], { widthPt: 200, eastAsia: 'ja-JP' }],
      [['\u6f22\u5b57', '\u6f22', '\u5b57'], { widthPt: 200,
        sectionProperties: '<w:docGrid w:type="snapToChars" w:linePitch="360" w:charSpace="-40000"/>' }],
      [['aa bb c', 'c dd', ' eeeeeeeeeeee ffffffffff'], { widthPt: 120, paragraphProperties: '<w:jc w:val="both"/>' }],
    ] as const) {
      const xml = (seam: string) => parts.map((text, index) => r(text, font + (index % 2 ? COLOUR + seam : ''))).join('');
      const texts = (seam: string) => paragraphLayouts(parse(xml(seam), options), canvas())[0]!.lines
        .flatMap((line) => line.placements).filter((placement) => placement.kind === 'text').length;
      expect(texts(''), parts.join('|')).toBeLessThan(texts(other));
      const merged = ink(await pixels(xml(''), options));
      expect(merged, parts.join('|')).toEqual(ink(await pixels(xml(other), options)));
      expect(merged[0]).toBeGreaterThan(0);
    }
  });

  it('keeps the colour of a letter whose ink is narrower than a device pixel', async () => {
    // An edge moved to a device pixel boundary could pass all of that ink:
    // text scaled to a sliver, and ordinary text on a page drawn small,
    // whether the letter stands between others, first, last or spaced out.
    const font = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="40"/>';
    const other = '<w:position w:val="0"/>';
    const tint = (data: Uint8ClampedArray) => {
      let sum = 0;
      for (let at = 0; at < data.length; at += 4) sum += Math.max(0, data[at]! - data[at + 1]!);
      return sum;
    };
    // (Antialiased at a pixel or two: how strong the tint is differs with
    // where the glyph falls, but none of it is lost.)
    for (const [name, base, parts, width] of [
      ['scaled', `${font}<w:w w:val="5"/>`, ['W', 'j', 'a'], 300],
      ['scaled', `${font}<w:w w:val="5"/>`, ['a', 'j'], 150],
      ['scaled', `${font}<w:w w:val="5"/>`, ['a', 'i'], 150],
      ...['', 'n', 'nn', 'W', 'Wn', 'mmm'].flatMap((lead) => [
        ['thumbnail', font, [`${lead}a`, 'l', 'a'], 15],
        ['thumbnail', font, [`${lead}i`, '!'], 13],
        ['thumbnail', `${font}<w:spacing w:val="100"/>`, [`${lead}i`, '!'], 13],
      ] as const),
    ] as const) {
      const xml = (seam: string) => parts.map((text, index) => r(text, base + (index === 1 ? COLOUR + seam : ''))).join('');
      const apart = tint(await pixels(xml(other), { widthPt: 200 }, width));
      const merged = tint(await pixels(xml(''), { widthPt: 200 }, width));
      expect(apart, `${name} ${parts[0]}`).toBeGreaterThan(0);
      expect(merged / apart, `${name} ${parts[0]}`).toBeGreaterThan(0.3);
    }
  });

  it('colours an emphasis mark as the character it stands over, where that is painted', () => {
    // A right-to-left piece paints its clusters in visual order: the first
    // run's characters, and their marks, are on the right.
    const e = '<w:em w:val="dot"/><w:rtl/>';
    const options = { widthPt: 200, paragraphProperties: '<w:bidi/>' };
    const marks = (xml: string, context = canvas()) => paragraphLayouts(parse(xml, options), context)[0]!.lines[0]!
      .placements.flatMap((placement) => placement.kind === 'text' ? (placement.emphasis?.glyphs ?? []).map((glyph) => {
        const middle = glyph.origin.xPt + (glyph.inkBounds!.xMinPt + glyph.inkBounds!.xMaxPt) / 2 - placement.bounds.xPt;
        // The paint of the text the mark stands over.
        const under = placement.paintSpans?.find((span) => span.intervals.some((interval) =>
          interval.fromPt <= middle && middle < interval.toPt));
        return { x: Math.round(glyph.origin.xPt * 100) / 100, color: glyph.color, text: under ? under.color : placement.color };
      }) : []);
    const real = `${e}<w:szCs w:val="40"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>`;
    for (const [properties, context] of [[e, canvas()], [real, new Canvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D]] as const) {
      const split = marks(r('\u05d0\u05d1', properties + COLOUR) + r('\u05d2\u05d3', properties), context);
      expect(split).toHaveLength(4);
      for (const mark of split) expect(mark.color).toEqual(mark.text);
      expect(split.map((mark) => mark.color.kind)).toEqual(['explicit', 'explicit', 'default', 'default']);
      // In source order the marks run from the right, as the text does.
      expect(split.map((mark) => mark.x)).toEqual(split.map((mark) => mark.x).sort((left, right) => right - left));
      // The marks stand where those of one run do, and (the probe font's
      // bold is no wider) where those of runs that are pieces of their own do.
      expect(split.map((mark) => mark.x)).toEqual(marks(r('\u05d0\u05d1\u05d2\u05d3', properties), context).map((mark) => mark.x));
      if (properties === e) expect(split.map((mark) => mark.x)).toEqual(
        marks(r('\u05d0\u05d1', properties) + r('\u05d2\u05d3', `${properties}<w:bCs/>`), context).map((mark) => mark.x)
          .sort((left, right) => right - left));
    }
  });

  it('gives a stretch on a character grid the cells of its characters', () => {
    // §17.6.5 snapToChars: a character is drawn centred in its cells. The
    // highlight and the rule of the first run cover its two cells, as those
    // of a run that is a piece of its own do: not the lead of the next
    // cell, and every stroke of the rule ends with the ink of the last
    // character (word-snap-to-chars-terminal-underline).
    // The column holds six whole cells of 30 pt.
    const options = { widthPt: 180, eastAsia: 'ja-JP',
      sectionProperties: '<w:docGrid w:type="snapToChars" w:linePitch="600" w:charSpace="40960"/>' };
    const u = '<w:u w:val="double"/><w:highlight w:val="yellow"/>';
    const first = (xml: string, context: CanvasRenderingContext2D) => {
      const placement = paragraphLayouts(parse(xml, options), context)[0]!.lines[0]!.placements
        .find((candidate): candidate is TextPlacement => candidate.kind === 'text')!;
      return {
        highlight: placement.highlightFragments?.map((fragment) => [fragment.rect.xPt, fragment.rect.xPt + fragment.rect.widthPt]),
        rules: placement.decorations.map((decoration) => [decoration.kind, decoration.from.xPt, decoration.to.xPt]),
        spans: placement.paintSpans?.map((span) => span.intervals),
      };
    };
    for (const [font, context] of [['', canvas()], ['<w:rFonts w:ascii="Hiragino Sans" w:eastAsia="Hiragino Sans"/>',
      new Canvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D]] as const) {
      const split = first(r('\u3042\u3044', font + u) + r('\u3046\u3048', font), context);
      const apart = first(r('\u3042\u3044', font + u) + r('\u3046\u3048', `${font}<w:b/>`), context);
      expect(split.spans).toEqual([[{ fromPt: 0, toPt: 60 }], [{ fromPt: 60, toPt: 120 }]]);
      expect(split.highlight).toEqual([[0, 60]]);
      expect(split.highlight).toEqual(apart.highlight);
      expect(split.rules).toHaveLength(2);
      expect(split.rules).toEqual(apart.rules);
      expect(split.rules[0]![2]).toBeLessThan(60);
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
    .map((segment) => [segment.text, segment.color, segment.sourceRunIndex,
      segment.sourceTextSequence?.map((source) => source.runIndex)]);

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
// that begins with U+0020 (WORD_SOURCE_RUN_SPACE_SEQUENCE); or a seam whose
// paints cannot be drawn apart in one shaped text (inkJoinsAcross: joined
// cursive letters, or inside a cluster of right-to-left or joining text).
// The cases of the first two are only held to cutting no grapheme cluster.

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
// (One cursive letter in thirty: a case that holds it is not exact.)
const KERNING = ['A', 'A', 'V', 'V', 'T', 'a', '-', ' ', ' ', '\u6f22', '\u05d0', '\u05d0', 'A', 'V', 'T', 'a', '-', ' ', '\u6f22', '\u05d0',
  'A', 'A', 'V', 'V', 'T', 'a', '-', ' ', '\u05d0', '\u0628'];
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
      if (!parts.some((part, at) => part.includes('\u2011') || (at > 0 && part.startsWith(' '))) && !joinsInk(parts)) {
        exact += 1;
        if (whole.ends.join() !== split.ends.join()) lineEnds += 1;
        if (whole.ends.join() !== split.ends.join() || whole.clusters.join() !== split.clusters.join()
          || whole.ops.join() !== split.ops.join()) {
          dependent.push(`${index} ${JSON.stringify(parts)} ${JSON.stringify(options)}`);
        }
      }
      // (A line ends after a U+0020 whatever follows it, a mark or joiner
      // that extends the space included.)
      const boundaries = new Set([0, ...graphemeClusterOffsets(text), text.length]);
      // (A seam that stays a boundary is laid out as before paint seams
      // were joined, where a line that nothing else fits may end at it.)
      for (const end of joinsInk(parts) ? whole.ends : [...whole.ends, ...split.ends]) {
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
    // boundary. The digest is of these lines before paint seams were joined,
    // with the breaks of WORD_DASH_LINE_BREAKS, the cut of an overlong word
    // before a closing mark (WORD_OVERLONG_TOKEN_EMERGENCY_BREAK), no
    // hanging mark (WORD_JUSTIFICATION_PUNCTUATION_HANG), no closing mark
    // past the line under the established rules (§17.3.1.16), AutoFit
    // columns wide enough for a word with its marks and breaks beside an
    // ideograph beyond U+FFFF (WORD_AUTOFIT_LATIN_WORD_WITH_MARK), and a
    // U+3000 that hangs at the end of a line although another run holds it
    // (WORD_IDEOGRAPHIC_SPACE_LINE_END; two of the lines). The texts in
    // Korean or with Hangul have a digest of their own, with the breaks of
    // WORD_KOREAN_WORD_BREAKS and of the Korean table of WORD_KINSOKU_TABLES.
    const lines: string[] = [];
    const korean: string[] = [];
    for (const [, alphabet, rtl] of CORPORA) {
      if (alphabet === KERNING) continue;
      const next = random(2545);
      for (let index = 0; index < 150; index += 1) {
        const { parts, options } = generate(next, alphabet, rtl);
        const target = options.eastAsia === 'ko-KR' || /\p{Script=Hangul}/u.test(parts.join('')) ? korean : lines;
        target.push(laid(parts, options, '<w:b/>').ends.join());
      }
    }
    expect(digest(lines.join('\n'))).toBe('f9537c87');
    expect(digest(korean.join('\n'))).toBe('48efcb53');
  }, 600_000);
});
