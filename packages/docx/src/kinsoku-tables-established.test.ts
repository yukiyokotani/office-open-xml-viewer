import { describe, it, expect, vi } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, DocSettings, SectionProps } from './types';

// WORD_KINSOKU_TABLES library policy: a paragraph the per-language tables
// would overflow or cut a Latin word in is laid out with the document's
// established rules (paragraph-measure.ts), and that layout is the one the
// line breaker gave every paragraph before the tables: no rule the tables
// add (the across-space sets, the leader measure of a moved word, the
// retraction of a glued member) applies under the established rules. The
// seeded paragraphs below are laid out with the established rules and their
// lines compared, as a digest, with that earlier layout; the same
// paragraphs under the tables must lay out without throwing.

let established = false;
vi.mock('@silurus/ooxml-core', async (importOriginal) => {
  const core = await importOriginal<typeof import('@silurus/ooxml-core')>();
  const on = core.resolveKinsokuRules();
  const off = core.resolveKinsokuRules({ kinsoku: false });
  return {
    ...core,
    resolveWordKinsokuRules: (settings: Parameters<typeof core.resolveWordKinsokuRules>[0]) => established
      ? (settings.kinsoku === false ? off : on) : core.resolveWordKinsokuRules(settings),
  };
});

/** Stub glyph advance: every character 0.5 em (10 pt at 20 pt). */
function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s].length * p * 0.5,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

/** mulberry32: a small deterministic generator. */
function random(seed: number): () => number {
  let state = seed;
  return () => {
    state = (state + 0x6d2b79f5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

interface Case {
  readonly runs: readonly string[];
  readonly settings: DocSettings;
  readonly paragraph: Partial<DocParagraph>;
  readonly section: Partial<SectionProps>;
  readonly runLanguage: boolean;
}

const WORDS = ['abc', 'abcdef', 'xy', 'Word', 'x'.repeat(12), 'かなかな', 'カタカナ', '漢字', '漢漢漢漢漢漢'];
const MARKS = [...'（）「」、。！？・ー“”([)]!?,.%$¥'];
const GRIDS = ['lines', 'linesAndChars', 'snapToChars'] as const;

/** Paragraphs of Latin words, kana, CJK text and marks, cut into runs of one
 * to three characters half the time (formatting seams inside words), in
 * every language, compatibility mode, grid and hanging setting, with
 * topLinePunct on and off. */
function generate(next: () => number): Case {
  const pick = <T,>(items: readonly T[]): T => items[Math.floor(next() * items.length)]!;
  let text = '';
  for (let count = 4 + Math.floor(next() * 14); count > 0; count -= 1) {
    const kind = next();
    if (kind < 0.4) text += pick(WORDS);
    else if (kind < 0.62) text += ' '.repeat(1 + Math.floor(next() * 2));
    else if (kind < 0.65) text += '\u00a0';
    else text += pick(MARKS);
  }
  const runs: string[] = [];
  const seams = next() < 0.5;
  for (let rest = text; rest.length > 0;) {
    const cut = seams ? 1 + Math.floor(next() * 3) : next() < 0.4 ? rest.length : 1 + Math.floor(next() * rest.length);
    runs.push(rest.slice(0, cut));
    rest = rest.slice(cut);
  }
  const language = pick(['ja-JP', 'zh-CN', 'zh-TW', 'ko-KR', undefined]);
  const mode = pick([undefined, 14, 15]);
  const band = 40 + 5 * Math.floor(next() * 38);
  const grid = next() < 0.4 ? { docGridType: pick(GRIDS), docGridLinePitch: 24, docGridCharSpace: pick([0, -4096, 8192]) } : {};
  return {
    runs,
    settings: { ...(language ? { eastAsiaLanguage: language } : {}), ...(mode ? { compatibilityMode: mode } : {}) },
    paragraph: {
      alignment: next() < 0.2 ? 'both' : 'left',
      overflowPunct: next() < 0.5,
      ...(next() < 0.5 ? { topLinePunct: true } : {}),
      ...(next() < 0.2 ? { kinsoku: false } : {}),
    },
    section: { pageWidth: band + 40, ...grid },
    runLanguage: next() < 0.5,
  };
}

/** The coordinates of every placed text, line by line. */
function layOut(testCase: Case): string[] {
  const paragraph = {
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
    runs: testCase.runs.map((text, index) => ({
      type: 'text', text, bold: index % 2 === 1, italic: false, underline: false, strikethrough: false,
      fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
      vertAlign: null, hyperlink: null, ...(testCase.runLanguage ? { langEastAsia: 'ja-jp' } : {}),
    })),
    ...testCase.paragraph,
  } as unknown as DocParagraph;
  const section: SectionProps = {
    pageWidth: 240, pageHeight: 40000,
    marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
    headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    ...testCase.section,
  };
  const layout = layoutBodyModel([paragraph as BodyElement], section, makeCtx(), {}, { ...testCase.settings });
  return layout.pages.flatMap((page) => page.layers.body.flatMap((node) => node.kind === 'paragraph' ? [...node.lines] : []))
    .map((line) => line.placements.filter((p): p is TextPlacement => p.kind === 'text')
      .map((p) => `${p.text}@${Math.round(p.origin.xPt * 100) / 100}`).join('|'));
}

/** FNV-1a over the UTF-16 code units of `text`. */
function digest(text: string): string {
  let hash = 0x811c9dc5;
  for (let index = 0; index < text.length; index += 1) {
    hash = Math.imul(hash ^ text.charCodeAt(index), 0x01000193);
  }
  return (hash >>> 0).toString(16).padStart(8, '0');
}

/** Paragraphs a review found the tables' rules reaching into the fallback
 * layout, or a retraction requested where the pass kept no admissions. */
const REPROS: readonly Case[] = [
  {
    runs: ['x ', 'a', 'b', 'c ', 'abcdef'], settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 15 }, paragraph: {},
    section: { pageWidth: 90, docGridType: 'snapToChars', docGridLinePitch: 24, docGridCharSpace: 0 }, runLanguage: true,
  },
  {
    runs: ['漢漢漢（abcd xxxxx'], settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 15 },
    paragraph: { topLinePunct: true }, section: { pageWidth: 85 }, runLanguage: true,
  },
];

describe('WORD_KINSOKU_TABLES fallback to the established rules', () => {
  it('reads the character before a glued leader on a condensed character grid', () => {
    // FORMATTING_SEAM_NO_BREAK asks whether that character and the leader
    // fit a line: its advance is read from the placed segment, whose
    // condensed character-grid units belong to prefixes of its text.
    established = true;
    try {
      expect(layOut({
        runs: ['     「漢漢漢漢漢漢  かなかな.Word  漢字   xy'], settings: { compatibilityMode: 14 },
        paragraph: { overflowPunct: false, topLinePunct: true },
        section: { pageWidth: 245, docGridType: 'linesAndChars', docGridLinePitch: 24, docGridCharSpace: -4096 },
        runLanguage: false,
      }).length).toBeGreaterThan(1);
    } finally {
      established = false;
    }
  });

  it('lays out with the established rules as the line breaker did before the tables', () => {
    const next = random(2547);
    const cases = [...REPROS];
    for (let index = 0; index < 3000; index += 1) cases.push(generate(next));
    const lines: string[] = [];
    for (const testCase of cases) {
      // Under the tables: no request of theirs may throw.
      established = false;
      layOut(testCase);
      established = true;
      try {
        lines.push(layOut(testCase).join('\n'));
      } finally {
        established = false;
      }
    }
    expect(lines.slice(0, REPROS.length)).toEqual([
      'x @20|a@40|b@50|c@60\n @20\nabcde@20\nf@20',
      '漢漢漢（@20\nabcd @20\nxxxx@20\nx@20',
    ]);
    // The digest of these lines as the line breaker laid them out before the
    // per-language tables were added (every paragraph then took the
    // established rules). A change to the established rules changes it:
    // FORMATTING_SEAM_NO_BREAK did (a run seam breaks as the same position
    // inside one run, under these rules as under the tables, and with
    // overflowPunct off a leader glued after CJK or South-East Asian text
    // no longer stays past the line end where it and the character before
    // it fit a line; a formatting slice is placed as the rest of the one
    // segment a single run holds its piece in).
    expect(digest(lines.join('\n\n'))).toBe('11822566');
  }, 120_000);
});
