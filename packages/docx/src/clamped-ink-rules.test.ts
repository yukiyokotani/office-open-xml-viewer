import { expect, it } from 'vitest';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, SectionProps } from './types.js';

/** A measuring context whose `-` and `_` have their usual ink; `clamps` reports
 * it as WebKit does, reaching at least the baseline. */
function context(clamps: boolean): CanvasRenderingContext2D {
  const ink: Record<string, [number, number]> = { '-': [0.3, -0.22], _: [-0.13, 0.2] };
  const target = {
    font: '10px serif', letterSpacing: '0px', textAlign: 'left', direction: 'ltr',
    measureText(text: string) {
      const size = Number.parseFloat(/([\d.]+)px/u.exec(this.font)![1]!);
      const [ascent, descent] = ink[text] ?? [0.7, 0];
      const floor = (value: number) => (clamps ? Math.max(0, value) : value) * size;
      return {
        width: [...text].length * size * 0.5, actualBoundingBoxLeft: 0, actualBoundingBoxRight: size * 0.5,
        fontBoundingBoxAscent: size * 0.8, fontBoundingBoxDescent: size * 0.2,
        actualBoundingBoxAscent: floor(ascent), actualBoundingBoxDescent: floor(descent),
      };
    },
    save() {}, restore() {},
  };
  return target as unknown as CanvasRenderingContext2D;
}

function rules(clamps: boolean): string[] {
  const run = (text: string, extra: object) => ({
    type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false, fontSize: 20,
    color: null, fontFamily: 'NotInMetrics', isLink: false, background: null, vertAlign: null, hyperlink: null, ...extra,
  });
  const document = {
    section: {
      pageWidth: 600, pageHeight: 800, marginTop: 60, marginRight: 90, marginBottom: 80, marginLeft: 40,
      headerDistance: 36, footerDistance: 36, titlePage: false, evenAndOddHeaders: false,
    } as SectionProps,
    body: [{
      type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      runs: [run('a', { underline: true }), run('b', { strikethrough: true }), run('\t', { underline: true })],
      defaultFontSize: 20, defaultFontFamily: 'NotInMetrics', widowControl: false,
    } as unknown as DocParagraph & BodyElement],
    headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null },
    fontFamilyClasses: {},
  } as unknown as DocxDocumentModel;
  const page = layoutDocument(document, createLayoutServices(document, { measureContext: context(clamps) }),
    { currentDateMs: 0 }).pages[0]!;
  const line = page.layers.body.find((entry): entry is ParagraphLayout => entry.kind === 'paragraph')!.lines[0]!;
  return line.placements.flatMap((placement) => placement.kind === 'text' || placement.kind === 'tab'
    ? (placement.decorations ?? []).map((rule) =>
      `${placement.kind} ${rule.kind} ${rule.widthPt.toFixed(2)} at ${(rule.from.yPt - line.baselinePt).toFixed(2)}`)
    : []);
}

it('draws thin rules, on text and tabs alike, where the engine clamps ink at the baseline', () => {
  expect(rules(true)).toEqual([
    'text underline 1.00 at 3.50', 'text strikethrough 1.00 at -5.50', 'tab underline 1.00 at 3.50',
  ]);
  expect(rules(false)).toEqual([
    'text underline 1.40 at 3.30', 'text strikethrough 1.60 at -5.20', 'tab underline 1.40 at 3.30',
  ]);
});
