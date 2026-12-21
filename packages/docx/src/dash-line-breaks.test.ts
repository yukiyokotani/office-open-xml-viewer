import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { measureParagraphIntrinsicWidths } from './layout/intrinsic-width.js';
import { compatProfile } from './test-support/compat-environment.test-support.js';
import type { ParagraphLayoutContext } from './layout-context.js';
import { resolveKinsokuRules, type KinsokuRules } from '@silurus/ooxml-core';
import type { DocParagraph, DocxDocumentModel } from './types.js';
import type { LineLayout, ParagraphLayout, TextPlacement } from './layout/types.js';

// WORD_DASH_LINE_BREAKS through the parser and the production layout. Every
// scalar is 0.5 em wide (10 pt at the 20 pt size below), so a 100 pt band
// holds exactly ten characters and a line's text shows where it broke.

const NO_KINSOKU: KinsokuRules = { enabled: true, lineStartForbidden: new Set(), lineEndForbidden: new Set() };
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

function canvas(): CanvasRenderingContext2D {
  let font = '10px serif';
  const size = () => Number(/([\d.]+)px/u.exec(font)?.[1] ?? 10);
  return {
    get font() { return font; }, set font(value: string) { font = value; },
    letterSpacing: '0px', fontKerning: 'auto',
    measureText(text: string) {
      const p = size();
      const width = [...text].length * p * 0.5;
      return { width, actualBoundingBoxLeft: 0, actualBoundingBoxRight: width,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2 } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

const escape = (text: string) => text.replace(/&/gu, '&amp;').replace(/</gu, '&lt;');
/** A run; U+2011 marks an authored <w:noBreakHyphen/>. */
const r = (text: string, properties = '') => `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ''}${
  text.split('\u2011').map(part => `<w:t xml:space="preserve">${escape(part)}</w:t>`).join('<w:noBreakHyphen/>')}</w:r>`;

interface Options {
  readonly widthPt?: number;
  readonly eastAsia?: string;
  readonly settings?: string;
  readonly paragraphProperties?: string;
  readonly table?: boolean;
}

function parse(content: string, options: Options = {}): DocxDocumentModel {
  const width = Math.round((options.widthPt ?? 100) * 20);
  const paragraph = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${options.paragraphProperties ?? ''}</w:pPr>${content}</w:p>`;
  const body = options.table
    ? `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/><w:tblW w:w="${width}" w:type="dxa"/><w:tblCellMar><w:left w:w="0"/><w:right w:w="0"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${paragraph}</w:tc></w:tr></w:tbl><w:p/>`
    : paragraph;
  const files = new Map<string, string>([
    ['word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="${options.table ? width + 2000 : width}" w:h="40000"/><w:pgMar w:top="400" w:right="0" w:bottom="400" w:left="0" w:header="0" w:footer="0"/></w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Probe" w:hAnsi="Probe" w:eastAsia="Probe" w:cs="Probe"/><w:sz w:val="40"/>${options.eastAsia ? `<w:lang w:val="en-US" w:eastAsia="${options.eastAsia}"/>` : ''}</w:rPr></w:rPrDefault></w:docDefaults></w:styles>`],
    ['word/settings.xml', `<w:settings xmlns:w="${W}">${options.settings ?? ''}<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="t" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>`],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>`],
  ]);
  const archive = new DocxArchive(storeZip(new Map([...files].map(([name, xml]) => [name, new TextEncoder().encode(xml)]))));
  try { return JSON.parse(new TextDecoder().decode(archive.parse())) as DocxDocumentModel; }
  finally { archive.free(); }
}

function paragraphLayouts(doc: DocxDocumentModel): ParagraphLayout[] {
  const layout = layoutDocument(doc, createLayoutServices(doc, { measureContext: canvas() }));
  const result: ParagraphLayout[] = [];
  const seen = new WeakSet<object>();
  const visit = (value: unknown): void => {
    if (!value || typeof value !== 'object' || seen.has(value)) return;
    seen.add(value);
    if ('kind' in value && value.kind === 'paragraph' && 'lines' in value && 'textBoxes' in value) {
      result.push(value as ParagraphLayout);
      return;
    }
    for (const [key, child] of Object.entries(value)) if (key !== 'source') {
      if (Array.isArray(child)) child.forEach(visit); else visit(child);
    }
  };
  layout.pages.forEach(visit);
  return result.filter(p => p.lines.length > 0 && lineText(p.lines[0]!) !== '');
}

const lineText = (line: LineLayout) => line.placements
  .filter((p): p is TextPlacement => p.kind === 'text').map(p => p.text).join('');

/** The body text of the first paragraph, its line ends marked `|`. */
function wrapped(content: string, options?: Options): string {
  return paragraphLayouts(parse(content, options))[0]!.lines.map(lineText).join('|');
}

/** Lead word `z…` (k letters) and a space, then the token, then ` nn`. */
const lead = (k: number, token: string) => `${'z'.repeat(k)} ${token} nn`;

/** Formatting partitions of `text`: one run, each two-way split and each
 * character alone, alternate runs bold so every seam is a real one. */
function partitions(text: string): string[][] {
  const chars = [...text];
  const result = [[text], chars];
  for (let i = 1; i < chars.length; i++) result.push([chars.slice(0, i).join(''), chars.slice(i).join('')]);
  return result;
}
/** No seam of `parts` lies before a dash that follows a non-dash letter. */
function seamsKeepNoBreakBeforeDash(parts: readonly string[]): boolean {
  return parts.slice(1).every((part, index) => !/^[-\u2013\u2014]/u.test(part) || /[-\u2013\u2014\s]$/u.test(parts[index]!));
}
const runs = (parts: readonly string[], properties = '') =>
  parts.map((part, index) => r(part, index % 2 ? `<w:b/>${properties}` : properties)).join('');

describe('WORD_DASH_LINE_BREAKS', () => {
  it.each([
    // Between letters: after any dash of the run, never before the first.
    [1, 'aaaa--bbbb', 'z aaaa--|bbbb nn'],
    [4, 'aaaa--bbbb', 'zzzz aaaa-|-bbbb nn'],
    [3, 'aaaa---bbbb', 'zzz aaaa--|-bbbb nn'],
    [5, 'aaaa---bbbb', 'zzzzz |aaaa---|bbbb nn'],
    [1, 'a------------b', 'z a-------|-----b nn'],
    // Digits on either side.
    [4, '10--20', 'zzzz 10--|20 nn'],
    [6, '10--20', 'zzzzzz 10-|-20 nn'],
    [5, '5--abc', 'zzzzz 5--|abc nn'],
    [4, 'abc--5', 'zzzz abc--|5 nn'],
    // Word-initial.
    [3, '--option', 'zzz --|option nn'],
    [1, '-12345678', 'z -|12345678 |nn'],
    [1, '-abcdefgh', 'z -|abcdefgh |nn'],
    // Symbols.
    [2, 'aaaa->bbbb', 'zz aaaa-|>bbbb nn'],
    [1, 'aaaa<--bbbb', 'z aaaa<--|bbbb nn'],
    [1, 'xn--abcdefgh', 'z xn--|abcdefgh |nn'],
    // Standalone runs fill the line.
    [2, '-'.repeat(20), `zz -------|----------|--- nn`],
    [3, '\u2013'.repeat(12), `zzz ${'\u2013'.repeat(6)}|${'\u2013'.repeat(6)} nn`],
    [3, '\u2014'.repeat(12), `zzz ${'\u2014'.repeat(6)}|${'\u2014'.repeat(6)} nn`],
    [1, `Name:${'\u2014'.repeat(10)}`, `z Name:\u2014\u2014\u2014|${'\u2014'.repeat(7)} nn`],
    [1, `Name:${'-'.repeat(10)}`, `z Name:---|------- nn`],
    // En and em dashes between letters.
    [1, 'aaaa\u2013\u2013bbbb', 'z aaaa\u2013\u2013|bbbb nn'],
    [4, 'aaaa\u2013\u2013bbbb', 'zzzz aaaa\u2013|\u2013bbbb nn'],
    [1, 'aaaa\u2014bbbb', 'z aaaa\u2014|bbbb nn'],
    // Never before a dash inside one segment: the token moves whole. An en
    // or em dash takes a font slot of its own, and that seam keeps its break.
    [5, 'aaaa-bbbb', 'zzzzz |aaaa-bbbb |nn'],
    [5, 'aaaa\u2014bbbb', 'zzzzz aaaa|\u2014bbbb nn'],
    [5, 'aaaa\u2013bbbb', 'zzzzz aaaa|\u2013bbbb nn'],
    // UAX #14 keeps the classes it forbids a break before, and LB21a.
    [1, 'aaaa-)bbb', 'z |aaaa-)bbb |nn'],
    [1, 'aaaa-\u201dbbb', 'z |aaaa-\u201dbbb |nn'],
    [4, '\u05d0\u05d1\u05d2\u05d3-1', 'zzzz |\u05d0\u05d1\u05d2\u05d3-1 nn'],
    [4, '\u05d0\u05d1\u05d2\u05d3-\u05d4\u05d5', 'zzzz \u05d0\u05d1\u05d2\u05d3-|\u05d4\u05d5 nn'],
    // Unchanged.
    [1, 'aaaa-1bbbb', 'z aaaa-|1bbbb nn'],
    [3, '_'.repeat(12), `zzz |${'_'.repeat(10)}|__ nn`],
    [3, '='.repeat(12), `zzz |${'='.repeat(10)}|== nn`],
    [1, 'label_____', 'z |label_____ |nn'],
    [1, 'aaaa \u2013 bbbb', 'z aaaa \u2013 |bbbb nn'],
  ])('lead %i + %s', (k, token, expected) => {
    const text = lead(k, token);
    expect(wrapped(r(text))).toBe(expected);
    // The same break in every formatting partition of the token, except
    // one with a seam before a dash: that seam keeps the break it had.
    for (const parts of partitions(token).filter(seamsKeepNoBreakBeforeDash)) {
      // (Each line's characters sorted: bidi reorders Hebrew letters in runs of their own.)
      const sorted = (lines: string) => lines.split('|').map(line => [...line].sort().join('')).join('|');
      expect(sorted(wrapped(r(`${'z'.repeat(k)} `) + runs(parts) + r(' nn'))), parts.join('|')).toBe(sorted(expected));
    }
  });

  it('breaks the same way inside an internal hyperlink', () => {
    const link = (content: string) => `<w:hyperlink w:anchor="Target">${content}</w:hyperlink>`;
    expect(wrapped(r('z ') + link(r('aaaa--bbbb')) + r(' nn'))).toBe('z aaaa--|bbbb nn');
    expect(wrapped(r('z ') + link(r('-abcdefgh')) + r(' nn'))).toBe('z -|abcdefgh |nn');
    expect(wrapped(r('z ') + link(r('Name:') + r('-'.repeat(10), '<w:b/>')) + r(' nn')))
      .toBe('z Name:---|------- nn');
    expect(wrapped(r('zzzzz ') + link(r('aaaa') + r('\u2014bbbb', '<w:b/>')) + r(' nn')))
      .toBe('zzzzz aaaa|\u2014bbbb nn');
  });

  it('keeps authored no-break hyphens, fitText and ruby whole', () => {
    expect(wrapped(r(lead(1, 'aaaa\u2011\u2011bbbb')))).toBe('z |aaaa--bbbb |nn');
    // A noBreakHyphen beside an ordinary hyphen: the ordinary one still breaks.
    expect(wrapped(r(lead(1, 'aaaa\u2011-bbbb')))).toBe('z aaaa--|bbbb nn');
    expect(wrapped(r('zzzz ') + r('aa--bb', '<w:fitText w:val="1200" w:id="7"/>') + r(' nn'))).toBe('zzzz |aa--bb nn');
    const ruby = `<w:r><w:ruby><w:rubyPr><w:hps w:val="10"/><w:hpsRaise w:val="10"/><w:hpsBaseText w:val="20"/></w:rubyPr><w:rt>${r('x')}</w:rt><w:rubyBase>${r('aaaa--bb')}</w:rubyBase></w:ruby></w:r>`;
    expect(wrapped(r('zzz ') + ruby + r(' nn'))).toBe('zzz |aaaa--bb |nn');
  });

  it('lets the kinsoku tables veto a dash leading or ending a line, whatever the run seams', () => {
    const custom = '<w:noLineBreaksBefore w:lang="ja-JP" w:val="\u2013"/>';
    const options = { eastAsia: 'ja-JP', settings: custom };
    const token = 'aaaa\u2013\u2013bbbb';
    // Word's Japanese table lets an en dash begin a line.
    expect(wrapped(r(lead(4, token)), { eastAsia: 'ja-JP' })).toBe('zzzz aaaa\u2013|\u2013bbbb nn');
    for (const parts of partitions(token)) {
      expect(wrapped(r('zzzz ') + runs(parts) + r(' nn'), options), parts.join('|'))
        .toBe('zzzz |aaaa\u2013\u2013bbbb |nn');
    }
    // A table that forbids the dash at a line end keeps it with what follows.
    const end = { eastAsia: 'zh-CN', settings: '<w:noLineBreaksAfter w:lang="zh-CN" w:val="-"/>' };
    expect(wrapped(r(lead(1, 'aaaa--bbbb')), end)).toBe('z |aaaa--bbbb |nn');
    // Supplementary-plane Han beside the dashes is CJK text for the tables.
    const han = '\u{20BB7}\u{20BB7}\u2013\u2013\u{20BB7}\u{20BB7}';
    for (const parts of partitions(han)) {
      const lines = wrapped(r('zzzzz ') + runs(parts) + r(' nn'), options).split('|');
      for (const line of lines) expect(line.startsWith('\u2013'), parts.join('|')).toBe(false);
    }
    // Under the Japanese default table a Han character may precede an em dash line start.
    expect(wrapped(r(`zzzzzzz \u6f22\u6f22\u2014\u2014`), { eastAsia: 'ja-JP' })).toBe('zzzzzzz \u6f22\u6f22|\u2014\u2014');
  });

  it('never lets a formatting seam push ink past a fixed table cell', () => {
    // The right edge of the last cluster of each line, in the cell's frame.
    const inkRight = (line: LineLayout) => Math.max(0, ...line.placements.flatMap(p => p.kind === 'text'
      ? p.clusters.map(c => p.origin.xPt + c.offset.xPt + c.advancePt) : []));
    const cases: [string[], number, Options][] = [
      [['aaaa', '-bbb'], 60, {}], [['aaaa-', '-bbb'], 60, {}], [['aaaa', '\u2014', 'bbbbbbbbbbbbbb'], 60, {}],
      [['-'.repeat(13), '-'.repeat(13)], 60, {}],
      [['aaaa\u2014)bbbb'], 50, { eastAsia: 'ja-JP' }], [[...'aaaa\u2014)bbbb'], 50, { eastAsia: 'ja-JP' }],
      [['aaaa\u2014', ')bbbb'], 50, { eastAsia: 'ja-JP' }], [['aaaa', '\u2014)', 'bbbb'], 50, { eastAsia: 'ja-JP' }],
    ];
    for (const [parts, width, options] of cases) {
      const cell = paragraphLayouts(parse(r('zz ') + runs(parts) + r(' nn'), { ...options, table: true, widthPt: width }))[0]!;
      for (const line of cell.lines) expect(inkRight(line), parts.join('|')).toBeLessThanOrEqual(width + 1e-6);
    }
  });

  it('adds no break after a joiner that follows a dash, in one run or across seams', () => {
    const text = 'aaaa-\u200dbbbb';
    expect(wrapped(r(`zz ${text} nn`), { widthPt: 90 })).toBe('zz |aaaa-\u200dbbb|b nn');
    expect(wrapped(r('zz ') + runs([...text]) + r(' nn'), { widthPt: 90 })).toBe('zz aaaa|-\u200dbbbb nn');
  });

  it('keeps supplementary-plane Han beside a dash as before, in any partition', () => {
    const han = '\u{20BB7}\u{20BB7}\u2013\u{20BB7}\u{20BB7}';
    for (const parts of partitions(han)) {
      expect(wrapped(r('zz ') + runs(parts) + r(' nn'), { widthPt: 50, eastAsia: 'ja-JP' }), parts.join('|'))
        .toBe('zz \u{20BB7}\u{20BB7}|\u2013\u{20BB7}\u{20BB7} |nn');
    }
  });

  it('keeps an authored line-end table in the established fallback', () => {
    const options = { widthPt: 60, eastAsia: 'ja-JP', settings: '<w:noLineBreaksAfter w:lang="ja-JP" w:val="\u2013\u2014-"/>' };
    // The tables refuse every end after a dash; the established fallback
    // pass reads the same authored table, so no line ends at a dash.
    expect(wrapped(r('zz aaaa\u2013\u2013bbbb nn'), options)).toBe('zz |aaaa|\u2013\u2013bbbb |nn');
    expect(wrapped(r('zz aaaa--bbbb nn'), options)).toBe('zz |aaaa|--bbbb |nn');
  });

  it('keeps the established hyphen breaks under a table that forbids a dash at a line end', () => {
    const options = { eastAsia: 'ja-JP', settings: '<w:noLineBreaksAfter w:lang="ja-JP" w:val="\u2013\u2014-"/>' };
    expect(wrapped(r('zz aaaa-bbbb nn'), { ...options, widthPt: 60 })).toBe('zz |aaaa|-bbbb |nn');
    expect(wrapped(r('zz aaaa-') + r('bbbb', '<w:b/>') + r(' nn'), { ...options, widthPt: 60 })).toBe('zz |aaaa|-bbbb |nn');
    expect(wrapped(r('zz aaaa-bbbb nn'), { ...options, widthPt: 80 })).toBe('zz aaaa|-bbbb nn');
    expect(wrapped(r('zz aaaa-') + r('bbbb', '<w:b/>') + r(' nn'), { ...options, widthPt: 80 })).toBe('zz aaaa|-bbbb nn');
  });

  it('gives intrinsic minimum widths the same opportunities', () => {
    const minimum = (content: string, kinsoku: KinsokuRules = NO_KINSOKU) => {
      const doc = parse(content);
      const paragraph = doc.body[0] as DocParagraph & { type: 'paragraph' };
      const measure = canvas();
      const context: ParagraphLayoutContext = {
        lineGrid: { active: false, pitchPt: null },
        characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
        rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
        physicalIndentLeftPt: 0, physicalIndentRightPt: 0, firstIndentPt: 0,
        lineSpacing: null, spaceBeforePt: 0, spaceAfterPt: 0, baseRtl: false,
        isJustified: false, stretchLastLine: false, tabStops: [], hasRuby: false, hasEastAsianText: false,
        kinsoku, defaultTabPt: 36,
      };
      return measureParagraphIntrinsicWidths(paragraph, context, 1000, { context: measure, fontFamilyClasses: {} }, {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb', documentHasEastAsianText: false,
        compat: compatProfile({ compatibilityMode: 15 }),
        layoutServices: createLayoutServices(doc, { measureContext: measure }),
      }).minWidthPt;
    };
    // The widest piece between the opportunities, never wider than before:
    // `aaaa-` and `-bbbb`; across a seam `-bbbb` breaks too; `Name:-`;
    // `aaaaaaaa` before a dash its font slot or run seam splits off;
    // `aaaa—/bbbb` keeps no break before the separator, its seams theirs.
    expect(minimum(r('aaaa--bbbb'))).toBeCloseTo(50, 6);
    expect(minimum(r('aaaa') + r('--bbbb', '<w:b/>'))).toBeCloseTo(40, 6);
    expect(minimum(r(`Name:${'-'.repeat(30)}`))).toBeCloseTo(60, 6);
    expect(minimum(r('aaaaaaaa\u2014b'))).toBeCloseTo(80, 6);
    expect(minimum(r('aaaa\u2014/bbbb'))).toBeCloseTo(50, 6);
    expect(minimum(runs([...'aaaa\u2014/bbbb']))).toBeCloseTo(40, 6);
    expect(minimum(r('aaaa-/bbbb'))).toBeCloseTo(100, 6);
    // A table forbidding a dash at a line end vetoes only the added
    // opportunities: those between word characters stay.
    const custom = resolveKinsokuRules({ noLineBreaksAfter: '\u2013\u2014-' });
    expect(minimum(r('aaaa-bbbb'), custom)).toBeCloseTo(50, 6);
    expect(minimum(r('aaaa-1'), custom)).toBeCloseTo(50, 6);
    expect(minimum(r('a-a-a-a-a-a'), custom)).toBeCloseTo(20, 6);
    expect(minimum(r('aaaa--bbbb'), custom)).toBeCloseTo(100, 6);
  });

  it('fills every line of long condensed dash runs', () => {
    for (const [token, count, spacing] of [['-', 640, -20], ['-', 3000, -20], ['\u2014', 3000, -20], ['-', 6000, 0]] as const) {
      const lines = paragraphLayouts(parse(r(token.repeat(count), `<w:spacing w:val="${spacing}"/>`)))
        .flatMap(p => p.lines.map(lineText));
      expect(lines.join('')).toBe(token.repeat(count));
      const perLine = lines[0]!.length;
      for (const line of lines.slice(0, -1)) expect(line).toHaveLength(perLine);
    }
  }, 120_000);
});
