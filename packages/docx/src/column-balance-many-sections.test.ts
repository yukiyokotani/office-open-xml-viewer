import { beforeAll, describe, expect, it, vi } from 'vitest';
import { layoutDocument } from './document-layout.js';
import type { BodyLayoutInput } from './layout/body-layout-input.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, SectionProps } from './types.js';

// Each continuous section start balances the columns above it (§17.18.77). A
// full pass over the document for each of them exceeded the acquisition limit
// at about 80 sections.
let measuredTexts = 0;

/** The entries and allocations of the document that the balances read. */
let balanceVisits = 0;
const countedInputs = new WeakMap<BodyLayoutInput, BodyLayoutInput>();
function counted<T>(items: readonly T[]): readonly T[] {
  return new Proxy(items, {
    get(target, key) {
      if (typeof key === 'string' && /^\d+$/.test(key)) balanceVisits += 1;
      return Reflect.get(target, key) as unknown;
    },
  });
}
vi.mock('./layout/column-balance-frontier.js', async (original) => {
  const actual = await original<typeof import('./layout/column-balance-frontier.js')>();
  const exactRetainedColumnBalanceTarget: typeof actual.exactRetainedColumnBalanceTarget = (input, allocations, ...rest) => {
    const known = countedInputs.get(input) ?? { ...input, sequence: counted(input.sequence) };
    countedInputs.set(input, known);
    return actual.exactRetainedColumnBalanceTarget(known, counted(allocations), ...rest);
  };
  return { ...actual, exactRetainedColumnBalanceTarget };
});

beforeAll(() => {
  (globalThis as unknown as { OffscreenCanvas: unknown }).OffscreenCanvas = class {
    getContext() {
      return {
        font: '10px serif', letterSpacing: '0px',
        measureText: (text: string) => {
          measuredTexts += 1;
          return {
            width: text.length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
            actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
          } as TextMetrics;
        },
      };
    }
  };
});

function para(text: string, runs: readonly unknown[] = []): BodyElement {
  return {
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: { value: 10, rule: 'exact' }, numbering: null, tabStops: [],
    runs: [...runs, {
      type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false, fontSize: 10,
      color: null, fontFamily: 'Times New Roman', fontFamilyEastAsia: '', isLink: false, background: null,
      vertAlign: null, hyperlink: null,
    }],
    defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false,
  } as unknown as BodyElement;
}

const pageAnchoredPicture = {
  type: 'image', imagePath: 'word/media/image1.png', mimeType: 'image/png', widthPt: 20, heightPt: 20, anchor: true,
  anchorXPt: 170, anchorYPt: 40, anchorXFromMargin: false, anchorYFromPara: false,
  anchorXRelativeFrom: 'page', anchorYRelativeFrom: 'page', wrapMode: 'square', wrapSide: 'bothSides',
  distTop: 0, distBottom: 0, distLeft: 0, distRight: 0,
};

const marginPicture = {
  ...pageAnchoredPicture, anchorXFromMargin: true, anchorXRelativeFrom: 'margin', anchorYRelativeFrom: 'margin',
};

const noteReference = (id: string) => ({
  type: 'text', text: id, bold: false, italic: false, underline: false, strikethrough: false, fontSize: 10,
  color: null, fontFamily: 'Times New Roman', fontFamilyEastAsia: '', isLink: false, background: null,
  vertAlign: null, hyperlink: null, noteRef: { kind: 'footnote', id },
});

function layoutBody(body: BodyElement[], sectionStart: string, notes = 0) {
  const model = {
    section: {
      pageWidth: 220, pageHeight: 420, marginTop: 10, marginRight: 10, marginBottom: 10, marginLeft: 10,
      headerDistance: 4, footerDistance: 4, titlePage: false, evenAndOddHeaders: false,
      sectionStart, columns: null,
    } as SectionProps,
    body,
    headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null },
    fontFamilyClasses: { 'Times New Roman': 'roman' },
    settings: { compatibilityMode: 15 },
    footnotes: Array.from({ length: notes }, (_, section) => ({
      id: `${section + 1}`, content: [para(`n${section}`)],
    })),
  } as unknown as DocxDocumentModel;
  return layoutDocument(model);
}

/** `sections` times a one-column heading over a balanced two-column section.
 * The first heading holds `firstRuns`, and a frame if `framed`; the others `runs`. */
function layoutSections(sections: number, firstRuns: readonly unknown[] = [], notes = false,
  { framed = false, runs = [] }: Readonly<{ framed?: boolean; runs?: readonly unknown[] }> = {}) {
  const twoColumns = { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] };
  const body = Array.from({ length: sections }, (_, section) => [
    ...framed && section === 0 ? [{ ...para('frame'), framePr: marginFrame } as BodyElement] : [],
    para(`h${section}`, section === 0 ? firstRuns : runs),
    { type: 'sectionBreak', kind: 'continuous', columns: null },
    ...Array.from({ length: 6 }, (_, item) => para(`s${section}-${item}`,
      notes && item === 1 ? [noteReference(`${section + 1}`)] : [])),
    { type: 'sectionBreak', kind: 'continuous', columns: twoColumns },
  ] as BodyElement[]).flat();
  return layoutBody([...body, para('end')], 'continuous', notes ? sections : 0);
}

const marginFrame = { dropCap: 'none', lines: 1, w: 30, h: 20, hRule: 'exact', wrap: 'around', hAnchor: 'margin', vAnchor: 'margin', x: 160, y: 50, hSpace: 0, vSpace: 0 };

/** The number of lines each section has in its two columns. */
function columnLines(layout: ReturnType<typeof layoutDocument>): Map<string, number[]> {
  const lines = new Map<string, number[]>();
  for (const page of layout.pages) {
    for (const node of page.layers.body) {
      if (node.kind !== 'paragraph') continue;
      const text = (node as ParagraphLayout).lines.flatMap((line) => line.placements)
        .map((placement) => placement.kind === 'text' ? placement.text : '').join('');
      const section = /s(\d+)-/.exec(text)?.[1];
      if (section === undefined) continue;
      const counts = lines.get(section) ?? [0, 0];
      counts[node.flowBounds.xPt < 110 ? 0 : 1]! += 1;
      lines.set(section, counts);
    }
  }
  return lines;
}

describe('a document of many balanced sections', () => {
  it('lays out 300 sections and balances each of them', () => {
    const layout = layoutSections(300);
    const lines = columnLines(layout);
    expect(lines.size).toBe(300);
    // Four lines of a section and its heading: ten sections fill a page.
    expect(layout.pages).toHaveLength(31);
    expect([...lines.values()].every(([first, second]) => first === 3 && second === 3)).toBe(true);
  }, 30_000);

  it('lays out 300 sections of a document with a page-anchored picture', () => {
    const lines = columnLines(layoutSections(300, [pageAnchoredPicture]));
    expect(lines.size).toBe(300);
    expect([...lines.values()].slice(20).every(([first, second]) => first === 3 && second === 3)).toBe(true);
  }, 30_000);

  it('lays out 40 sections with a footnote each on pages that share the notes', () => {
    // Mode 15: every balance depends on the complete note area of its page.
    const layout = layoutSections(40, [], true);
    expect(columnLines(layout).size).toBe(40);
    expect(layout.pages.flatMap((page) => page.layers.notes).filter((note) => note.kind === 'note')).toHaveLength(40);
  }, 30_000);

  it('keeps the page start of a hard page break when the page is laid out again', () => {
    // The section starts on the page before, so its balance repeats page 2 from
    // its start: the heading's space before stays suppressed there (compatibility
    // rule word-standalone-hard-page-break-top-spacing).
    const heading = { ...para('heading'), spaceBefore: 24 } as BodyElement;
    const twoColumns = { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] };
    const top = (balanced: boolean) => layoutBody([
      para('first'), { type: 'pageBreak', origin: 'authored' } as unknown as BodyElement, heading, para('a'), para('b'), para('c'),
      { type: 'sectionBreak', kind: 'nextPage', columns: twoColumns } as unknown as BodyElement, para('end'),
    ], balanced ? 'continuous' : 'nextPage').pages[1]!.layers.body[0]!;
    const lineTop = (balanced: boolean) => (top(balanced) as ParagraphLayout).lines[0]!.bounds.yPt;
    expect(lineTop(false)).toBe(10);
    expect(lineTop(true)).toBe(10);
  });

  it.each([
    ['text only', {}], ['a text frame in the first', { framed: true }], ['a picture placed from the margin in each', { runs: [marginPicture] }],
  ])('measures and balances in proportion to the number of sections: %s', (_, content) => {
    const work = (sections: number) => {
      measuredTexts = 0;
      balanceVisits = 0;
      layoutSections(sections, [], false, content);
      return [measuredTexts, balanceVisits] as const;
    };
    const [few, many] = [work(15), work(60)];
    expect(many[0] / few[0]).toBeLessThan(5);
    expect(many[1] / few[1]).toBeLessThan(5);
  }, 30_000);
});
