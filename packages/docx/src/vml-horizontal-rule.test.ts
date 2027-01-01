/// <reference types="node" />
import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { measureContext } from './test-support/tab-fitting.test-support.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { ParagraphLayout } from './layout/types.js';
import { expandHorizontalRuleLines } from './paragraph-measure.js';
import { paintLayoutPageContent } from './paint/canvas-page.js';
import { __test_observeInlineDrawingOwnership } from './layout/paragraph.js';
import type { LayoutSeg } from './line-layout.js';
import type { ParagraphLayoutSource } from './layout/text.js';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
  + 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const encode = (text: string) => new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${text}`);
// A4 with 72pt side margins: the text column is 595.3 - 144 = 451.3pt.
const LEFT_PT = 72;
const COLUMN_PT = 11906 / 20 - 144;

const rule = (attributes: string, style = 'width:0;height:3pt') =>
  `<w:r><w:pict><v:rect style="${style}" ${attributes} o:hr="t" fillcolor="#12bfd8" stroked="f"/></w:pict></w:r>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const paragraph = (content: string, pPr = '') =>
  `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>${pPr}</w:pPr>${content}</w:p>`;

function layout(body: string) {
  return layoutPages(body)[0]!;
}

function layoutPages(body: string) {
  const document = `<w:document ${NS}><w:body>${body}`
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>';
  const archive = new DocxArchive(storeZip(new Map([
    ['[Content_Types].xml', encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', encode(`<Relationships xmlns="${PKG}"><Relationship Id="rId1" `
      + 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', encode(document)],
  ])));
  let parsed;
  try {
    parsed = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse())));
  } finally { archive.free(); }
  const model = parsed.document;
  return layoutDocument(model, createLayoutServices(model, { measureContext: measureContext(5) }), { currentDateMs: 0 }).pages;
}

/** Per page, the inline drawing placements of its paragraphs and how many of
 * them have a retained drawing (which is what paint draws). */
function retainedRules(pages: ReturnType<typeof layoutPages>) {
  return pages.map((page) => bodyParagraphs(page).reduce((total, block) => {
    const drawn = new Set(block.drawings.map((drawing) => drawing.id));
    const placed = block.lines.flatMap((line) => line.placements.flatMap((placement) =>
      placement.kind === 'drawing' ? [placement.drawingId] : []));
    return { placed: total.placed + placed.length, drawn: total.drawn + placed.filter((id) => drawn.has(id)).length };
  }, { placed: 0, drawn: 0 }));
}

/** The painted rectangle of every drawing and the line each sits on. */
function rules(paragraph: ParagraphLayout) {
  return paragraph.drawings.map((drawing) => {
    const command = drawing.commands.find((entry) => entry.kind === 'drawingml-shape');
    if (command?.kind !== 'drawingml-shape') throw new Error('expected a shape command');
    const lineIndex = paragraph.lines.findIndex((line) => line.placements.some((placement) =>
      placement.kind === 'drawing' && placement.drawingId === drawing.id));
    const { x, y, w, h } = command.plan.rect;
    return { xPt: x, yPt: y, widthPt: w, heightPt: h, lineIndex };
  });
}

function bodyParagraphs(page: ReturnType<typeof layout>): ParagraphLayout[] {
  return page.layers.body.filter((block): block is ParagraphLayout => block.kind === 'paragraph');
}

describe('VML horizontal rule (Part 4 §19.1.2 o:hr)', () => {
  it('takes o:hrpct of the text column and places it by o:hralign', () => {
    const page = layout([
      // Word's Insert > Horizontal Line: hrpct absent (1000), centred.
      paragraph(rule('o:hralign="center" o:hrstd="t"')),
      paragraph(rule('o:hrpct="500" o:hrstd="t" o:hrnoshade="t"')),
      paragraph(rule('o:hrpct="500" o:hralign="center" o:hrstd="t" o:hrnoshade="t"')),
      paragraph(rule('o:hrpct="500" o:hralign="right" o:hrstd="t" o:hrnoshade="t"')),
      // hrpct 0: the shape's own width, still aligned in the line.
      paragraph(rule('o:hrpct="0" o:hralign="right"', 'width:100pt;height:3pt')),
    ].join(''));
    const placed = bodyParagraphs(page).map((block) => rules(block)[0]!);
    const half = COLUMN_PT / 2;
    expect(placed.map(({ xPt, widthPt, heightPt }) => [xPt, widthPt, heightPt])).toEqual([
      [LEFT_PT, COLUMN_PT, 3],
      [LEFT_PT, half, 3],
      [LEFT_PT + half / 2, half, 3],
      [LEFT_PT + half, half, 3],
      [LEFT_PT + COLUMN_PT - 100, 100, 3],
    ].map(([x, w, h]) => [expect.closeTo(x!, 6), expect.closeTo(w!, 6), h]));
  });

  // The expectations below are the Word for Windows controls of #2579
  // (A4, 72pt margins, a 451.3pt text width).
  it('puts text before and after a rule on lines of their own (T1)', () => {
    const page = layout(paragraph(text('Before') + rule('o:hrpct="500" o:hralign="center"') + text('After')));
    const [block] = bodyParagraphs(page);
    const [placed] = rules(block!);
    expect(block!.lines).toHaveLength(3);
    expect(placed!.lineIndex).toBe(1);
    expect(placed!.widthPt).toBeCloseTo(COLUMN_PT / 2, 6);
    expect(placed!.xPt).toBeCloseTo(LEFT_PT + COLUMN_PT / 4, 6);
  });

  it('gives the line of a rule 2.5 pt above and below it, and at least the line of its font when alone', () => {
    const page = layout(paragraph(text('Before') + rule('') + text('After'))
      + paragraph(rule('', 'width:0;height:20pt')) + paragraph(rule('')) + paragraph(text('x'))
      + paragraph(rule('')).replace('w:line="240" w:lineRule="auto"', 'w:line="200" w:lineRule="atLeast"'));
    const [mixed, tall, alone, font, atLeast] = bodyParagraphs(page);
    expect(mixed!.lines[1]!.advancePt).toBeCloseTo(8, 6);
    expect(rules(mixed!)[0]!.yPt - mixed!.lines[1]!.bounds.yPt).toBeCloseTo(2.5, 6);
    expect(tall!.lines[0]!.advancePt).toBeCloseTo(25, 6);
    const single = font!.lines[0]!.advancePt;
    expect(single).toBeGreaterThan(8);
    expect(alone!.lines[0]!.advancePt).toBeCloseTo(single, 6);
    // The rule stands at the bottom of the line.
    expect(rules(alone!)[0]!.yPt - alone!.lines[0]!.bounds.yPt).toBeCloseTo(single - 5.5, 6);
    expect(atLeast!.lines[0]!.advancePt).toBeCloseTo(10, 6);
  });

  it('takes o:hrpct less the paragraph indents and aligns in a box that the first-line indent moves (I1, I2, I4)', () => {
    const page = layout([
      paragraph(rule('o:hrpct="500" o:hralign="right"'), '<w:ind w:firstLine="720"/>'),
      paragraph(rule('o:hrpct="500" o:hralign="right"'), '<w:ind w:left="1440" w:hanging="720"/>'),
      paragraph(rule('o:hralign="center"'), '<w:ind w:left="1440" w:right="1440"/>'),
    ].join(''));
    const placed = bodyParagraphs(page).map((block) => rules(block)[0]!);
    const box = (entry: typeof placed[number]) => [entry.xPt, entry.widthPt];
    // I1: 225.6pt ending 36pt past the right margin (Word: 333.7 + 225.6).
    expect(box(placed[0]!)).toEqual([expect.closeTo(108 + COLUMN_PT / 2, 6), expect.closeTo(COLUMN_PT / 2, 6)]);
    // I2: 50% of 451.3 - 72pt, ending 379.3pt after the 108pt first-line start (Word: 297.7 + 189.6).
    expect(box(placed[1]!)).toEqual([expect.closeTo(108 + (COLUMN_PT - 72) / 2, 6), expect.closeTo((COLUMN_PT - 72) / 2, 6)]);
    // I4: 100% of the 307.3pt between the indents (Word: 144 + 307.3).
    expect(box(placed[2]!)).toEqual([expect.closeTo(144, 6), expect.closeTo(COLUMN_PT - 144, 6)]);
    expect(placed.every((entry) => entry.lineIndex === 0)).toBe(true);
  });

  it('moves a rule after text to a continuation line under a hanging indent (I3)', () => {
    const page = layout(paragraph(
      text('A') + rule('o:hrpct="500" o:hralign="center"') + text('Z'),
      '<w:ind w:left="1440" w:hanging="720"/>',
    ));
    const [block] = bodyParagraphs(page);
    const [placed] = rules(block!);
    expect(block!.lines).toHaveLength(3);
    expect(placed!.lineIndex).toBe(1);
    // Word: 238.8 + 189.6, centred in 144..523.3.
    expect(placed!.widthPt).toBeCloseTo((COLUMN_PT - 72) / 2, 6);
    expect(placed!.xPt).toBeCloseTo(144 + (COLUMN_PT - 72) / 4, 6);
  });

  it('places the rule by o:hralign whatever the paragraph alignment (J1, J2)', () => {
    const page = layout([
      paragraph(rule('o:hrpct="500" o:hralign="center"'), '<w:jc w:val="left"/>'),
      paragraph(rule('o:hrpct="500" o:hralign="left"'), '<w:jc w:val="right"/>'),
      paragraph(text('A') + rule('o:hrpct="500" o:hralign="right"') + text('Z'),
        '<w:ind w:left="720" w:hanging="720"/><w:jc w:val="right"/>'),
    ].join(''));
    const placed = bodyParagraphs(page).map((block) => rules(block)[0]!);
    expect(placed[0]!.xPt).toBeCloseTo(LEFT_PT + COLUMN_PT / 4, 6);
    expect(placed[1]!.xPt).toBeCloseTo(LEFT_PT, 6);
    expect(placed[2]!.xPt + placed[2]!.widthPt).toBeCloseTo(LEFT_PT + COLUMN_PT, 6);
  });

  it('paints the 3-D groove of a shaded rule only (S1-S4)', () => {
    const page = layout([
      paragraph(rule('o:hralign="center" o:hrstd="t"')),
      paragraph(rule('o:hralign="center" o:hrstd="t" o:hrnoshade="t"')),
    ].join(''));
    const [shaded, flat] = bodyParagraphs(page).map((block) => rules(block)[0]!);
    const fills = bodyParagraphs(page).map((block) => block.drawings[0]!.commands
      .flatMap((command) => command.kind === 'fill-rect'
        ? [[command.fill, ...[command.rect.xPt, command.rect.yPt, command.rect.widthPt, command.rect.heightPt]
          .map((value) => Number(value.toFixed(4)))]] : []));
    // The 1.5pt default rule keeps its fill between 0.24pt edges (Word's PDF strips).
    const { xPt: x, yPt: y, widthPt: w, heightPt: h } = shaded!;
    const at = (...values: number[]) => values.map((value) => Number(value.toFixed(4)));
    expect(h).toBe(3);
    expect(fills[0]).toEqual([
      ['#e3e3e3', ...at(x + w - 0.24, y, 0.24, h)],
      ['#a0a0a0', ...at(x, y, 0.24, h)],
      ['#a0a0a0', ...at(x, y, w, 0.24)],
      ['#e3e3e3', ...at(x, y + h - 0.24, w, 0.24)],
    ]);
    expect(flat).toBeDefined();
    expect(fills[1]).toEqual([]);
  });

  it('takes o:hrpct of the page width without margins in a table cell', () => {
    const cellPt = 200;
    const page = layout(
      `<w:tbl><w:tblPr><w:tblW w:w="${cellPt * 20}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
      + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
      + `<w:tblGrid><w:gridCol w:w="${cellPt * 20}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${cellPt * 20}" w:type="dxa"/></w:tcPr>`
      + `${paragraph(rule('o:hrpct="250" o:hralign="right"'))}${paragraph(rule('o:hrpct="500"'))}</w:tc></w:tr></w:tbl>${paragraph('')}`,
    );
    const table = page.layers.body.find((block) => block.kind === 'table');
    if (table?.kind !== 'table') throw new Error('expected a table');
    const cell = table.rows[0]!.cells[0]!;
    const [quarter, half] = cell.blocks.map((block) => block.layout)
      .filter((block): block is ParagraphLayout => block.kind === 'paragraph')
      .map((block) => rules(block)[0]!);
    // [MS-OI29500] §2.1.1790 and the Word controls C1/C2: a share of the
    // 451.3pt between the page margins, not of the 200pt cell, right-aligned
    // to the cell; cell paragraphs use the cell's frame.
    expect(cell.contentBounds.widthPt).toBe(cellPt);
    expect(quarter!.widthPt).toBeCloseTo(COLUMN_PT / 4, 6);
    expect(quarter!.xPt).toBeCloseTo(cellPt - COLUMN_PT / 4, 6);
    // Longer than the narrow cell: kept at its length, from the cell start.
    expect(half!.widthPt).toBeCloseTo(COLUMN_PT / 2, 6);
    expect(half!.xPt).toBeCloseTo(0, 6);
  });

  it('gives rules their own lines in a pass linear in the segments', () => {
    // Counts the element writes of the rebuilt array: a pass that shifts the
    // array for each inserted break grows with the square of the rules.
    const writes = (rules: number) => {
      const runs = Array.from({ length: rules * 2 }, (_, index) => index % 2 === 0
        ? { type: 'text', text: 'x' }
        : { type: 'shape', inline: true, horizontalRule: { widthFraction: 0.5, noShade: true, align: 'left' } });
      const segments: LayoutSeg[] = runs.map((run, index) => (run.type === 'text'
        ? { text: 'x', fontSize: 10, measuredWidth: 5, sourceRunIndex: index }
        : { imagePath: '', mimeType: '', widthPt: 0, heightPt: 3, fontSize: 10, measuredWidth: 0, inlineShape: true, sourceRunIndex: index }) as unknown as LayoutSeg);
      let count = 0;
      const counted = new Proxy(segments, {
        set(target, property, value) { count += 1; return Reflect.set(target, property, value); },
      });
      expandHorizontalRuleLines(counted, { runs } as unknown as ParagraphLayoutSource, {
        continuation: false, paragraphWidthPt: 400, firstIndentPt: 0, referenceWidthPt: 400,
      });
      // A break between each text and rule, and after each rule but the last.
      expect(segments).toHaveLength(rules * 4 - 1);
      return count;
    };
    const small = writes(1_000);
    expect(writes(4_000)).toBeLessThanOrEqual(small * 4 + 8);
  });

  it('acquires the drawings of a rule-heavy paragraph from its lines in work linear in the rules', () => {
    // Every line, placement and owned drawing a fragment visits to acquire
    // its inline drawings, over a whole layout of every page.
    const visits = (rules: number) => {
      const body = paragraph(Array.from({ length: rules }, () => text('x') + rule('o:hrnoshade="t"', 'width:0;height:1pt')).join(''));
      const counts = { line: 0, placement: 0, owned: 0 };
      __test_observeInlineDrawingOwnership((visit) => { counts[visit] += 1; });
      let pages: ReturnType<typeof layoutPages>;
      try { pages = layoutPages(body); } finally { __test_observeInlineDrawingOwnership(undefined); }
      // Every rule keeps a retained drawing on the page that places it.
      const perPage = retainedRules(pages);
      expect(perPage.length).toBeGreaterThan(1);
      expect(perPage.every(({ placed, drawn }) => placed > 0 && drawn === placed)).toBe(true);
      expect(perPage.reduce((sum, { drawn }) => sum + drawn, 0)).toBe(rules);
      // Each rule makes two lines (its text and itself). The first fragment
      // visits every line it measured; each continuation only those it
      // keeps, so every line is visited about twice and every drawing is
      // acquired about twice, whatever the page count.
      expect(counts.line).toBeLessThanOrEqual(rules * 5);
      expect(counts.placement).toBeLessThanOrEqual(rules * 5);
      expect(counts.owned).toBeLessThanOrEqual(rules * 3);
      return counts;
    };
    // All sizes span several pages, so each pays for pagination alike.
    const sizes = [200, 800, 3200].map(visits);
    for (let index = 1; index < sizes.length; index += 1) {
      const [smaller, larger] = [sizes[index - 1]!, sizes[index]!];
      for (const visit of ['line', 'placement', 'owned'] as const) {
        expect(larger[visit]).toBeGreaterThan(0);
        expect(larger[visit]).toBeLessThan(smaller[visit] * 5);
      }
    }
    // 3,200 rules lay out many pages.
  }, 60_000);

  it('paints the rules of a paragraph continued on the next page', () => {
    // Shaded rules: each paints its groove as filled #a0a0a0 rectangles.
    const pages = layoutPages(paragraph(Array.from({ length: 100 }, () => text('x') + rule('')).join('')));
    const [, second] = pages;
    const placed = retainedRules([second!])[0]!.placed;
    let fillStyle = '';
    let grooves = 0;
    const ctx = new Proxy({} as Record<string, unknown>, {
      get: (target, key: string) => key === 'fillRect'
        ? () => { if (fillStyle === '#a0a0a0') grooves += 1; }
        : key === 'measureText'
          ? () => ({ width: 0, actualBoundingBoxAscent: 0, actualBoundingBoxDescent: 0, fontBoundingBoxAscent: 0, fontBoundingBoxDescent: 0 })
          : target[key] ?? (() => undefined),
      set: (target, key: string, value) => {
        if (key === 'fillStyle') fillStyle = String(value);
        target[key] = value;
        return true;
      },
    }) as unknown as CanvasRenderingContext2D;
    paintLayoutPageContent(second!, { ctx, scale: 1, dpr: 1, resources: { paint: () => {} } });
    expect(placed).toBeGreaterThan(0);
    // Two dark strips (top and left) per rule placed on the page.
    expect(grooves).toBe(placed * 2);
  });
});
