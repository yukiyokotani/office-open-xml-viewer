import { expect, it } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { canvas } from './test-support/one-paragraph-layout.test-support.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, SectionProps } from './types';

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

interface Case { kind?: object; mode?: number; settings?: object; lines?: number; capLines?: number; hAnchor?: string; columns?: number }
/** What stands of the cap and its paragraph in each column of the pages. */
function columnsOf(left: number, { kind = { keepLines: true }, mode = 15, settings = {}, lines = 8, capLines = 3, hAnchor = 'text', columns }: Case = {}) {
  const body = [
    ...Array.from({ length: 12 - left }, () => para(['z'])),
    para(['M'], { framePr: {
      dropCap: 'drop', lines: capLines, wrap: 'around', vAnchor: 'text', hAnchor, hRule: 'auto', hSpace: 0, vSpace: 0,
    } }),
    para(Array.from({ length: lines }, (_, index) => String(index + 1)), kind),
  ];
  const { pages } = layoutBodyModel(body, section(columns), canvas(), {}, { compatibilityMode: mode, ...settings });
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
