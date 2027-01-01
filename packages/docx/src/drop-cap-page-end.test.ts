import { expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { canvas } from './test-support/one-paragraph-layout.test-support.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, DocxDocumentModel, SectionProps } from './types';

// WORD_DROP_CAP_MOVES_WITH_PARAGRAPH: pages of 12 lines of 10pt, a drop cap M
// three lines high, a paragraph of eight lines.

const section = (columns?: number): SectionProps => ({
  pageWidth: 240, pageHeight: 160, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
  ...(columns ? { columns: { count: columns, spacePt: 20, equalWidth: true, sep: false, cols: [] } } : {}),
} as unknown as SectionProps);
const text = (value: string) => ({
  type: 'text', text: value, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize: 10, color: null, fontFamily: 'Face', isLink: false, background: null, vertAlign: null, hyperlink: null,
});
const para = (lines: string[], extra: object = {}): BodyElement => ({
  type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
  spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
  runs: lines.flatMap((line, index) => [...(index ? [{ type: 'break', breakType: 'line' }] : []), text(line)]),
  defaultFontSize: 10, defaultFontFamily: 'Face', widowControl: false,
  paragraphMarkFontFacts: { fontFamily: 'Face', fontSize: 10 }, ...extra,
} as unknown as BodyElement);

interface Case { kind?: object; mode?: number; settings?: object; lines?: number; capLines?: number; hAnchor?: string; columns?: number; caps?: string[]; noteLines?: number }
/** What stands of the cap and its paragraph in each column of the pages. */
function columnsOf(left: number, { kind = { keepLines: true }, mode = 15, settings = {}, lines = 8, capLines = 3, hAnchor = 'text', columns, caps = ['M'], noteLines }: Case = {}) {
  const body = [
    ...Array.from({ length: 12 - left }, () => para(['z'])),
    // Caps whose spaces around them differ are not one frame.
    ...caps.map((cap, index) => para([cap], { framePr: {
      dropCap: 'drop', lines: capLines, wrap: 'around', vAnchor: 'text', hAnchor, hRule: 'auto', hSpace: index, vSpace: 0,
    } })),
    para(Array.from({ length: lines }, (_, index) => String(index + 1)), kind),
  ];
  if (noteLines) {
    (body[body.length - 1] as unknown as { runs: object[] }).runs.push({ ...text(''), noteRef: { kind: 'footnote', id: '1' } });
  }
  const model = {
    body, section: section(columns), fontFamilyClasses: {}, settings: { compatibilityMode: mode, ...settings },
    headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null }, endnotes: [],
    footnotes: noteLines ? [{ id: '1', content: [para(Array.from({ length: noteLines }, () => 'n'))] }] : [],
  } as unknown as DocxDocumentModel;
  const { pages } = layoutDocument(model, createLayoutServices(model, { measureContext: canvas() }), { currentDateMs: 0 });
  const found = new Map<string, string>();
  for (const page of pages) {
    for (const node of page.layers.body) {
      if (node.kind !== 'paragraph') continue;
      const shown = (node as ParagraphLayout).lines.flatMap((line) => line.placements
        .flatMap((item) => (item.kind === 'text' ? [item.text] : []))).join('').replace(/z/g, '');
      found.set(node.flowDomainId, (found.get(node.flowDomainId) ?? '') + shown);
    }
  }
  return [...found.values()];
}

it.each(['text', 'page'])('takes the cap along with a kept paragraph in mode 15 (anchor %s)', (hAnchor) => {
  for (const left of [1, 2, 3, 5, 7]) expect(columnsOf(left, { hAnchor })).toEqual(['', 'M12345678']);
  expect(columnsOf(8, { hAnchor })).toEqual(['M12345678']);
});

it('takes the cap to the next column', () => {
  expect(columnsOf(5, { columns: 2 })).toEqual(['', 'M12345678']);
});

it('takes the cap along with a paragraph that widow control moves whole', () => {
  expect(columnsOf(2, { kind: { widowControl: true }, lines: 3, capLines: 2 })).toEqual(['', 'M123']);
});

it('leaves the cap with the first lines of a paragraph that is cut', () => {
  expect(columnsOf(5, { kind: {} })).toEqual(['M12345', '678']);
  expect(columnsOf(5, { kind: { keepNext: true } })).toEqual(['M12345', '678']);
});

it('leaves the cap behind in mode 14, except under the producer setting', () => {
  expect(columnsOf(5, { mode: 14 })).toEqual(['M', '12345678']);
  expect(columnsOf(5, { mode: 14, settings: { __plainTableRowPagination: true } })).toEqual(['', 'M12345678']);
});

it('takes all consecutive caps along, whichever of them or the paragraph does not fit', () => {
  for (const left of [3, 5, 7]) expect(columnsOf(left, { caps: ['M', 'N'] })).toEqual(['', 'MN12345678']);
});

// The last 1 is the note's mark. The layout is tried with several heights of
// the notes, and the cap stands in another column in each.
it.each([
  // The paragraph finds no column that holds it whole beside its cap.
  [{ columns: 2, left: 12, lines: 4, noteLines: 8 }, null],
  [{ columns: 2, left: 5, lines: 8, noteLines: 6 }, ['', 'M123456781']],
  [{ columns: 3, capLines: 2, left: 5, lines: 6, noteLines: 6 }, ['', 'M1234561']],
])('ends beside a footnote in columns, the cap with its paragraph: %o', (shape, expected) => {
  const shown = columnsOf(shape.left, shape);
  expect(shown.join('')).toBe(`M${Array.from({ length: shape.lines }, (_, index) => index + 1).join('')}1`);
  expect(shown).not.toContain('M');
  if (expected) expect(shown).toEqual(expected);
});
