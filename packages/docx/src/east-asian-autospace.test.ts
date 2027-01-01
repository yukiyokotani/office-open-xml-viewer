import { beforeAll, describe, expect, it } from 'vitest';
import type { TextPlacement } from './layout/types.js';
import { assignEastAsianAutoSpace, eastAsianAutoSpaceClass } from './line-breaker/east-asian-autospace.js';
import type { LayoutSeg, LayoutTextSeg } from './line-breaker/model.js';
import {
  FONTS, advancePt, layoutStubParagraph, retainStubParagraph, services,
} from './test-support/word-space-fit.test-support.js';
import { initParser, lineText, paragraphLayouts, parse, r } from './test-support/one-paragraph-layout.test-support.js';

// WORD_EAST_ASIAN_AUTO_SPACE (§17.3.1.2 autoSpaceDE / §17.3.1.3 autoSpaceDN):
// production segment building, line breaking and retained paint over the
// fixture faces' own hmtx advances.
const FACE = FONTS['BIZ UDGothic|700']!;
const run = (text: string, sizePt = 8.5) =>
  ({ text, ascii: 'BIZ UDGothic', eastAsia: 'BIZ UDGothic', sizePt, bold: true }) as const;
const ON = { autoSpaceDE: true, autoSpaceDN: true } as const;
const MODE_15 = { compatibilityMode: 15, characterSpacingControl: 'doNotCompress', ...ON } as const;
const MODE_14 = { compatibilityMode: 14, characterSpacingControl: 'compressPunctuation', ...ON } as const;
const adv = (text: string, sizePt = 8.5) => advancePt(FACE, text, sizePt);
const lineTexts = (lines: ReturnType<typeof layoutStubParagraph>) =>
  lines.map((line) => line.map((segment) => segment.text).join(''));
const lineWidths = (lines: ReturnType<typeof layoutStubParagraph>) =>
  lines.map((line) => line.reduce((sum, segment) => sum + segment.width, 0));
const wide = (runs: readonly ReturnType<typeof run>[], environment: object = MODE_15) =>
  layoutStubParagraph({ runs, environment, bandPt: 1000, justification: 'left' });

describe('WORD_EAST_ASIAN_AUTO_SPACE', () => {
  it('adds a quarter em on both sides of a Latin letter or digit whose face field is unknown', () => {
    for (const [text, flags] of [
      ['甲A甲', { autoSpaceDE: true, autoSpaceDN: false }],
      ['甲1甲', { autoSpaceDE: false, autoSpaceDN: true }],
      ['ぁBｱ', { autoSpaceDE: true, autoSpaceDN: false }],
    ] as const) {
      const [line] = wide([run(text)], { ...MODE_15, ...flags });
      expect(line!.map((segment) => segment.width)).toEqual([...text].map((character, index) =>
        expect.closeTo(adv(character) + (index > 0 ? 8.5 / 4 : 0), 6)));
    }
    // The character before the gap gives the size, whichever side it is.
    const [mixed] = wide([run('甲', 10), run('A', 20), run('甲', 12)]);
    expect(mixed!.map((segment) => segment.width)).toEqual([
      expect.closeTo(adv('甲', 10), 6),
      expect.closeTo(adv('A', 20) + 10 / 4, 6),
      expect.closeTo(adv('甲', 12) + 20 / 4, 6),
    ]);
  });

  it('adds half the OS/2 average width after Latin text in a resource outside the Far East class', () => {
    const base = services(['Arial', 'Meiryo']);
    const widths = (farEast: Readonly<Record<string, boolean | undefined>>, environment = {}) => {
      const fontMetrics = Object.fromEntries(Object.entries(base.text.fontMetrics!).map(
        ([key, metric]) => [key, { ...metric, farEastCodePage: farEast[metric.family] }]));
      const [line] = layoutStubParagraph({
        runs: [{ text: '甲A甲', ascii: 'Arial', eastAsia: 'Meiryo', sizePt: 10, bold: true }],
        environment: { ...MODE_15, ...environment, layoutServices: { ...base, text: { ...base.text, fontMetrics } } },
        bandPt: 1000, justification: 'left',
      });
      const latin = advancePt(FONTS['Arial|700']!, 'A', 10);
      const ideograph = advancePt(FONTS['Meiryo|700']!, '甲', 10);
      return [line![1]!.width - latin, line![2]!.width - ideograph];
    };
    const field = FONTS['Arial|700']!.xAvgCharWidth / FONTS['Arial|700']!.unitsPerEm;
    expect(field / 2).not.toBeCloseTo(1 / 4, 2);
    const known = { Arial: false, Meiryo: true };
    expect(widths(known)).toEqual([expect.closeTo(2.5, 5), expect.closeTo(10 * field / 2, 5)]);
    expect(widths(known, { balanceSingleByteDoubleByteWidth: true }))
      .toEqual([expect.closeTo(2.5, 5), expect.closeTo(2.5, 5)]);
    // A Far East face, and a face of unknown class, take the quarter em.
    for (const Arial of [true, undefined]) {
      expect(widths({ ...known, Arial })).toEqual([expect.closeTo(2.5, 5), expect.closeTo(2.5, 5)]);
    }
  });

  it('takes size, scale, spacing and grid pitch from the character before the gap', () => {
    const gap = (before: Partial<LayoutTextSeg>, after: Partial<LayoutTextSeg> = {}, linesAndCharsDeltaPt?: number) =>
      (['甲A', 'A甲'] as const).map(([left, right]) => {
        const segs = [{ text: left, fontSize: 10, ...before }, { text: right, fontSize: 10, ...after }];
        assignEastAsianAutoSpace(segs as unknown as LayoutSeg[], { linesAndCharsDeltaPt });
        return (segs[1] as unknown as LayoutTextSeg).autoSpaceBeforePt;
      });
    const both = (value: number) => [expect.closeTo(value, 9), expect.closeTo(value, 9)];
    expect(gap({}, { fontSize: 30, vertAlign: 'super', charScale: 2, charSpacing: 4 })).toEqual(both(2.5));
    expect(gap({ fontSize: 20 })).toEqual(both(5));
    expect(gap({ vertAlign: 'super' })).toEqual(both(1.625));
    expect(gap({ charScale: 2 })).toEqual(both(5));
    expect(gap({ charSpacing: 2 })).toEqual(both(3));
    expect(gap({ charSpacing: -50 })).toEqual(both(0));
    expect(gap({}, {}, 1)).toEqual(both(2.75));
    expect(gap({ snapToCharacterGrid: false }, {}, 1)).toEqual(both(2.5));
  });

  it('applies each flag to its own class and leaves neutral neighbours unspaced', () => {
    const natural = (text: string) => adv(text);
    for (const [text, flags] of [
      ['甲A甲', { autoSpaceDE: false, autoSpaceDN: true }],
      ['甲1甲', { autoSpaceDE: true, autoSpaceDN: false }],
      // East Asian punctuation, ASCII symbols and an authored space are neutral.
      ['甲、A', ON], ['「A」', ON], ['甲+1', ON], ['甲 A', ON], ['（A）', ON],
    ] as const) {
      expect(lineWidths(wide([run(text)], { ...MODE_15, ...flags }))[0], text)
        .toBeCloseTo(natural(text), 6);
    }
  });

  it('takes a cased letter as Latin text unless its font slot is the East Asian one', () => {
    const kinds = (characters: string, slot: LayoutTextSeg['script']) =>
      new Set([...characters].map((character) => eastAsianAutoSpaceClass(character, { script: slot })));
    expect(kinds('AzÀßŒĀªºµⁱⁿμαΩЯжℓℕ\u212a\u212b', 'highAnsi')).toEqual(new Set(['latinLetter']));
    expect(kinds('éªºⁿμαΩЯжℓℕ\u212a\u212bＡ', 'eastAsia')).toEqual(new Set([undefined]));
    // Uncased letters, letters of no case pair and symbols, in any slot.
    expect(kinds('ʰʔƻℵ²°±×Ⅳⓐאაქ', 'highAnsi')).toEqual(new Set([undefined]));
  });

  describe('from w:hint and the run font', () => {
    beforeAll(initParser);
    /** Gaps on the one line of `content`: every scalar is 10pt wide, a gap 5pt. */
    const gaps = (content: string, eastAsia = 'ja-JP') => {
      const [line] = paragraphLayouts(parse(content, { widthPt: 400, eastAsia }))[0]!.lines;
      const last = line!.placements.filter((placement): placement is TextPlacement => placement.kind === 'text').at(-1)!;
      const penPt = last.bounds.xPt + last.clusters.at(-1)!.offset.xPt;
      return (penPt - 10 * ([...lineText(line!)].length - 1)) / 5;
    };
    const HINT = '<w:rFonts w:hint="eastAsia"/>';

    it('leaves a letter unspaced that takes the East Asian font', () => {
      for (const [text, plain, hinted] of [
        ['甲μ甲', 2, 0], ['甲Я甲', 2, 0], ['甲ª甲', 2, 0], ['甲µ甲', 2, 2], ['甲A甲', 2, 2], ['甲é甲', 2, 2],
        ['甲μm甲', 2, 1], ['甲Ａ甲', 0, 0], ['甲±甲', 0, 0],
      ] as const) {
        expect(gaps(r(text)), text).toBeCloseTo(plain, 6);
        expect(gaps(r(text, HINT)), `${text} hinted`).toBeCloseTo(hinted, 6);
      }
      // In Chinese text the hint moves é too.
      expect(gaps(r('甲é甲'), 'zh-CN')).toBeCloseTo(2, 6);
      expect(gaps(r('甲é甲', HINT), 'zh-CN')).toBeCloseTo(0, 6);
    });

    it('leaves the glyphs of a symbol font unspaced, Greek letters or not', () => {
      const symbol = '<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>';
      for (const content of ['<w:r><w:sym w:font="Symbol" w:char="F061"/></w:r>', r('a', symbol), r('1', symbol)]) {
        expect(gaps(r('甲') + content + r('甲')), content).toBeCloseTo(0, 6);
      }
    });

    it('goes by the font of the slot the text uses, not by a symbol font elsewhere in the run', () => {
      const fonts = (names: string) => `<w:rFonts w:ascii="Probe" w:hAnsi="Probe" ${names}/>`;
      for (const names of ['w:eastAsia="Symbol"', 'w:eastAsia="Symbol" w:hint="eastAsia"', 'w:cs="Wingdings"']) {
        expect(gaps(r('永HH永HH永', fonts(names))), names).toBeCloseTo(4, 6);
        expect(gaps(r('永55永55永', fonts(names))), names).toBeCloseTo(4, 6);
      }
      expect(gaps(r('甲A1乙', '<w:rFonts w:ascii="Probe" w:hAnsi="Wingdings"/>'))).toBeCloseTo(2, 6);
      const symbol = '<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>';
      expect(gaps(r('甲乙', symbol) + r('A'))).toBeCloseTo(1, 6);
      expect(gaps(r('甲a乙', symbol) + r('A'))).toBeCloseTo(1, 6);
    });
  });

  it('keeps the gap only between partners on the same line', () => {
    const text = '甲甲甲甲A甲甲';
    const lines = layoutStubParagraph({
      runs: [run(text)], environment: MODE_15, bandPt: adv('甲甲甲甲') + 1, justification: 'left',
    });
    expect(lineTexts(lines)).toEqual(['甲甲甲甲', 'A甲甲']);
    // Neither the line end before A nor the line start at A carries it.
    expect(lineWidths(lines)[0]).toBeCloseTo(adv('甲甲甲甲'), 6);
    expect(lines[1]![0]!.width).toBeCloseTo(adv('A'), 6);
    expect(lineWidths(lines)[1]).toBeCloseTo(adv('A甲甲') + 8.5 / 4, 6);
  });

  it('fits a mode-15 line with its natural gap and a mode-14 compressing line down to an eighth em', () => {
    const text = '甲A甲甲';
    const natural = adv(text) + 2 * 8.5 / 4;
    const lines = (environment: object, bandPt: number) => lineTexts(layoutStubParagraph({
      runs: [run(text)], environment, bandPt, justification: 'left',
    }));
    expect(lines(MODE_15, natural)).toEqual([text]);
    expect(lines(MODE_15, natural - 0.01)).toHaveLength(2);
    // Two gaps may each give up 1/8 em: 2.125pt in total at 8.5pt.
    const compressed = layoutStubParagraph({
      runs: [run(text)], environment: MODE_14, bandPt: natural - 2, justification: 'left',
    });
    expect(lineTexts(compressed)).toEqual([text]);
    expect(lineWidths(compressed)[0]).toBeCloseTo(natural - 2, 6);
    expect(lines(MODE_14, natural - 2.2)).toHaveLength(2);
    expect(lines({ ...MODE_14, characterSpacingControl: 'doNotCompress' }, natural - 0.01)).toHaveLength(2);
  });

  const placementsOf = (node: ReturnType<typeof retainStubParagraph>, line: number) =>
    node.lines[line]!.placements.filter((placement): placement is TextPlacement => placement.kind === 'text');

  it('paints the glyph after the gap and keeps the retained box at its measured advance', () => {
    const node = retainStubParagraph({
      runs: [run('甲A甲')], environment: MODE_15, bandPt: 1000, justification: 'left',
    });
    const [ea, latin, last] = placementsOf(node, 0);
    expect(latin!.bounds.xPt).toBeCloseTo(ea!.bounds.xPt + adv('甲'), 9);
    expect(latin!.advancePt).toBeCloseTo(adv('A') + 8.5 / 4, 9);
    expect(latin!.clusters[0]!.offset.xPt).toBeCloseTo(8.5 / 4, 9);
    expect(latin!.paintOps[0]!.offset.xPt).toBeCloseTo(8.5 / 4, 9);
    expect(last!.bounds.xPt).toBeCloseTo(latin!.bounds.xPt + latin!.advancePt, 9);
    expect(last!.clusters[0]!.offset.xPt).toBeCloseTo(8.5 / 4, 9);
  });

  it('widens the gaps first, up to half an em, when justifying', () => {
    const text = '甲A甲甲甲甲甲甲甲甲';
    const natural = adv(text) + 2 * 8.5 / 4;
    const justified = (slackPt: number) => {
      const node = retainStubParagraph({
        runs: [run(`${text}${text}`)], environment: MODE_15, bandPt: natural + slackPt,
        justification: 'both',
      });
      const placements = placementsOf(node, 0);
      expect(placements.map((placement) => placement.text).join('')).toBe(text);
      return placements;
    };
    // 3pt of slack fits in the two gaps' room (2 × 2.125pt): ideographs keep
    // their natural pitch.
    const small = justified(3);
    expect(small[2]!.bounds.xPt - small[1]!.bounds.xPt).toBeCloseTo(adv('A') + 8.5 / 4 + 1.5, 6);
    expect(small[2]!.clusters[1]!.offset.xPt - small[2]!.clusters[0]!.offset.xPt).toBeCloseTo(adv('甲'), 6);
    // Beyond that room the rest reaches the ordinary opportunities.
    const large = justified(6);
    const latinToNext = large[2]!.bounds.xPt - large[1]!.bounds.xPt;
    expect(latinToNext).toBeGreaterThan(adv('A') + 8.5 / 2);
    const pitch = large[2]!.clusters[1]!.offset.xPt - large[2]!.clusters[0]!.offset.xPt;
    expect(pitch).toBeGreaterThan(adv('甲'));
  });

  it('admits a justified ideograph by compressing the gaps in mode 15', () => {
    const text = '甲A甲A甲甲甲甲甲甲甲甲';
    // Four gaps (S = 8.5pt); the tenth character overflows by 1pt <= S/4.
    const head = [...text].slice(0, 10).join('');
    const band = adv(head) + 4 * 8.5 / 4 - 1;
    const first = (justification: 'both' | 'left') => placementsOf(retainStubParagraph({
      runs: [run(text)], environment: MODE_15, bandPt: band, justification,
    }), 0).map((placement) => placement.text).join('');
    expect(first('both')).toBe(head);
    expect(first('left')).toBe([...head].slice(0, 9).join(''));
  });

  it('shifts punctuation-compressed glyph groups by the gap once', () => {
    const node = retainStubParagraph({
      runs: [run('A甲、甲')], environment: MODE_14, bandPt: 1000, justification: 'left',
    });
    const ea = placementsOf(node, 0).find((placement) => placement.text.startsWith('甲'))!;
    expect(ea.clusters[0]!.offset.xPt).toBeCloseTo(8.5 / 4, 9);
    expect(ea.paintOps[0]!.offset.xPt).toBeCloseTo(ea.clusters[0]!.offset.xPt, 9);
  });

  it('lets the space alone keep a character on a justified line without automatic gaps', () => {
    const lines = retainStubParagraph({
      runs: [run('甲甲 乙乙乙乙')], environment: { ...MODE_15, autoSpaceDE: false, autoSpaceDN: false },
      bandPt: 29, justification: 'both',
    }).lines;
    // The third ideograph overflows by less than a quarter of the space
    // (WORD_MODE15_JUSTIFIED_SHARES).
    expect(lines).toHaveLength(2);
  });

  it('keeps a compressed justified line consistent when a kinsoku leader is forced onto it', () => {
    // The line is admitted by compressing its gaps; the closing mark that may
    // not start a line then joins it. Planning must follow the closed line.
    const node = retainStubParagraph({
      runs: [run('甲A甲 ）')], environment: MODE_15, bandPt: 24.5, justification: 'both',
    });
    // Gaps shrink by the accepted amount only, never below zero.
    for (const line of node.lines) {
      const placements = placementsOf(node, node.lines.indexOf(line));
      for (const [index, placement] of placements.entries()) {
        for (const cluster of placement.clusters) expect(cluster.advancePt).toBeGreaterThan(0);
        const next = placements[index + 1];
        // Visible glyphs never overlap (a space cluster keeps its natural
        // advance; the pen carries its justified delta).
        const end = placement.clusters[[...placement.text.trimEnd()].length - 1];
        if (next && end) {
          expect(next.bounds.xPt + next.clusters[0]!.offset.xPt)
            .toBeGreaterThanOrEqual(placement.bounds.xPt + end.offset.xPt + end.advancePt - 1e-9);
        }
      }
    }
  });

  it('counts the gap inside an aligned tab cell', () => {
    const node = retainStubParagraph({
      runs: [run('\t甲A甲')], environment: MODE_15, bandPt: 200, justification: 'left',
      tabStops: [{ pos: 80, alignment: 'right', leader: 'none' }],
    });
    const last = placementsOf(node, 0).at(-1)!;
    expect(last.bounds.xPt + last.advancePt).toBeCloseTo(80, 6);
    expect(last.clusters.at(-1)!.offset.xPt + last.clusters.at(-1)!.advancePt).toBeCloseTo(last.advancePt, 6);
  });

  it('reads adjacency between grapheme-cluster bases, across and inside segments', () => {
    const segments = (...texts: string[]) => texts.map((text) =>
      ({ text, fontSize: 10, measuredWidth: 0 }) as unknown as LayoutTextSeg);
    const gaps = (segs: LayoutSeg[]) => {
      assignEastAsianAutoSpace(segs, {});
      return segs.map((segment) => [(segment as LayoutTextSeg).text, (segment as LayoutTextSeg).autoSpaceBeforePt]);
    };
    // A variation selector, a combining voiced mark and a half-width voiced
    // mark belong to their East Asian base; a decomposed Latin letter to its base.
    expect(gaps(segments('葛\u{E0100}', 'A'))).toEqual([['葛\u{E0100}', undefined], ['A', 2.5]]);
    expect(gaps(segments('か\u3099', 'A'))).toEqual([['か\u3099', undefined], ['A', 2.5]]);
    // An extender authored in its own run still belongs to the base before it.
    expect(gaps(segments('葛', '\u{E0100}', 'A'))).toEqual([['葛', undefined], ['\u{E0100}', undefined], ['A', 2.5]]);
    expect(gaps(segments('か', '\u3099', 'A'))).toEqual([['か', undefined], ['\u3099', undefined], ['A', 2.5]]);
    // A run that starts with its predecessor's mark splits after the mark.
    expect(gaps(segments('甲', '\u0301é'))).toEqual([['甲', undefined], ['\u0301', undefined], ['é', 2.5]]);
    expect(gaps(segments('ﾃﾞ', 'A'))).toEqual([['ﾃﾞ', undefined], ['A', 2.5]]);
    expect(gaps(segments('e\u0301', '漢'))).toEqual([['e\u0301', undefined], ['漢', 2.5]]);
    // A boundary inside one segment (a Latin letter on the East Asian face)
    // becomes a segment seam that owns the gap.
    expect(gaps(segments('漢é漢'))).toEqual([['漢', undefined], ['é', 2.5], ['漢', 2.5]]);
    // A symbol and an empty metric host do not form a boundary; the empty
    // host does not interrupt one either.
    expect(gaps(segments('漢', '±', '漢'))).toEqual([['漢', undefined], ['±', undefined], ['漢', undefined]]);
    expect(gaps(segments('漢', '', 'A'))).toEqual([['漢', undefined], ['', undefined], ['A', 2.5]]);
  });
});
