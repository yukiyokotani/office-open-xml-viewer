/// <reference types="node" />
import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { measureContext } from './test-support/tab-fitting.test-support.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { paintTableLayout } from './paint/canvas-table.js';
import { textRunsForPage } from './text-run-projection.js';
import { clippedBoxVisible } from './run-clip.js';
import type { TableLayout } from './layout/types.js';
import type { PaintCanvas2D } from './paint/types.js';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
const DOC = 'http://schemas.openxmlformats.org/officeDocument/2006';
const encode = (text: string) => new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${text}`);

const p = (text: string) => '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>'
  + `<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** A fixed table without cell margins; its rules are sz8 and of `color`. */
function table(rows: readonly (readonly string[])[], columnTwips: number, color: string, properties = '', rowProperties = ''): string {
  const columns = rows[0]!.length;
  const edges = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((edge) => `<w:${edge} w:val="single" w:sz="8" w:space="0" w:color="${color}"/>`).join('');
  return `<w:tbl><w:tblPr><w:tblW w:w="${columns * columnTwips}" w:type="dxa"/>${properties}<w:tblBorders>${edges}</w:tblBorders>`
    + '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
    + `<w:tblGrid>${`<w:gridCol w:w="${columnTwips}"/>`.repeat(columns)}</w:tblGrid>`
    + rows.map((row) => `<w:tr>${rowProperties}${row.map((content) => (
      `<w:tc><w:tcPr><w:tcW w:w="${columnTwips}" w:type="dxa"/></w:tcPr>${content}</w:tc>`)).join('')}</w:tr>`).join('')
    + '</w:tbl>';
}

const EXACT = '<w:trPr><w:trHeight w:val="600" w:hRule="exact"/></w:trPr>';
const CENTER = '<w:jc w:val="center"/>';
/** Two 90pt columns, 180pt wide. */
const inner = (properties = '', rowCount = 1) => table(
  Array.from({ length: rowCount }, () => [p('IL'), p('IR')]), 1800, 'FF0000', properties);
/** Three 100pt cells; `content` is the second one, 100pt to 200pt. */
const outer = (content: string, rowProperties = '') => table([[p('A'), content, p('C')]], 2000, '000000', '', rowProperties);

function layout(body: string) {
  const document = `<w:document xmlns:w="${W}"><w:body>${body}`
    + '<w:sectPr><w:pgSz w:w="12240" w:h="4000"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" '
    + 'w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>';
  const bytes = storeZip(new Map([
    ['[Content_Types].xml', encode(`<Types xmlns="${PKG}/content-types">`
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', encode(`<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" `
      + `Type="${DOC}/relationships/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', encode(document)],
  ]));
  const archive = new DocxArchive(bytes);
  try {
    const model = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
    return layoutDocument(model, createLayoutServices(model, { measureContext: measureContext(5) }), { currentDateMs: 0 });
  } finally { archive.free(); }
}

const bodyTable = (result: ReturnType<typeof layout>, page = 0): TableLayout => {
  const found = result.pages[page]!.layers.body.find((node) => node.kind === 'table');
  if (found?.kind !== 'table') throw new Error('expected a table');
  return found;
};

/** The horizontal clip, relative to the outer table, that is active when each
 * text and each rule of a nested (red) table is painted. */
function paintedClips(table: TableLayout): Readonly<{ texts: Map<string, [number, number][]>; rules: [number, number][] }> {
  type State = { dx: number; clip: [number, number]; stroke: unknown; fill: unknown };
  const open = (): [number, number] => [-Infinity, Infinity];
  let state: State = { dx: 0, clip: open(), stroke: '', fill: '' };
  let rect: [number, number] | undefined;
  const stack: State[] = [];
  const texts = new Map<string, [number, number][]>();
  const rules: [number, number][] = [];
  const relative = (): [number, number] => {
    const at = (x: number) => (Math.abs(x) > 1e5 ? Math.sign(x) * Infinity : Math.round(x - table.flowBounds.xPt));
    return [at(state.clip[0]), at(state.clip[1])];
  };
  const red = (color: unknown) => /ff0000/i.test(String(color));
  const ctx = new Proxy({
    save() { stack.push({ ...state }); },
    restore() { state = stack.pop() ?? state; },
    translate(x: number) { state.dx += x; },
    beginPath() { rect = undefined; },
    rect(x: number, _y: number, width: number) { rect = [x + state.dx, x + width + state.dx]; },
    clip() { if (rect) state.clip = [Math.max(state.clip[0], rect[0]), Math.min(state.clip[1], rect[1])]; },
    stroke() { if (red(state.stroke)) rules.push(relative()); },
    fillRect() { if (red(state.fill)) rules.push(relative()); },
    fillText(text: string) { texts.set(text, [...(texts.get(text) ?? []), relative()]); },
    measureText: () => ({ width: 0 }),
  }, {
    get(target, key) { return key in target ? target[key as keyof typeof target] : () => undefined; },
    set(_target, key, value) {
      if (key === 'strokeStyle') state.stroke = value;
      if (key === 'fillStyle') state.fill = value;
      return true;
    },
  }) as unknown as PaintCanvas2D;
  paintTableLayout(table, { ctx, scale: 1, dpr: 1, resources: { paint() {} } });
  return { texts, rules };
}

/** The clip every rule of the nested table is painted under. */
const ruleClip = (table: TableLayout) => {
  const { rules } = paintedClips(table);
  expect(rules.length).toBeGreaterThan(0);
  expect(new Set(rules.map(String)).size).toBe(1);
  return rules[0]!;
};

describe('word-nested-table-cell-clip', () => {
  it('leaves a table that opens its cell unclipped', () => {
    expect(ruleClip(bodyTable(layout(outer(inner() + p('End')))))).toEqual([-Infinity, Infinity]);
  });

  it('cuts a table after a paragraph, or after an empty one, at the edge it passes', () => {
    for (const text of ['Before', '']) {
      expect(ruleClip(bodyTable(layout(outer(p(text) + inner() + p('End')))))).toEqual([-Infinity, 200]);
    }
  });

  it('does not count a paragraph hidden with its mark as a block before the table', () => {
    const hidden = (mark: string) => `<w:p><w:pPr>${mark}</w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r></w:p>`;
    const clip = (mark: string) => ruleClip(bodyTable(layout(outer(hidden(mark) + inner() + p('End')))));
    expect(clip('<w:rPr><w:vanish/></w:rPr>')).toEqual([-Infinity, Infinity]);
    expect(clip('')).toEqual([-Infinity, 200]);
  });

  it('cuts a centered table at both cell edges', () => {
    expect(ruleClip(bodyTable(layout(outer(p('Before') + inner(CENTER) + p('End')))))).toEqual([100, 200]);
  });

  it('decides for each table of the cell', () => {
    const { rules } = paintedClips(bodyTable(layout(outer(inner() + p('Mid') + inner() + p('End')))));
    expect([...new Set(rules.map(String))]).toEqual(['-Infinity,Infinity', '-Infinity,200']);
  });

  it('cuts the first table too in a row of exact height, rules included', () => {
    const [left, right] = ruleClip(bodyTable(layout(outer(inner() + p('End'), EXACT))));
    expect(left).toBeLessThanOrEqual(0);
    expect(right).toBe(200);
  });

  it('opens no clip for a table inside its cell', () => {
    const narrow = table([[p('IL'), p('IR')]], 1000, 'FF0000');
    expect(ruleClip(bodyTable(layout(outer(p('Before') + narrow + p('End')))))).toEqual([-Infinity, Infinity]);
  });

  it('decides for each page: the part that opens the next page is not cut', () => {
    const result = layout(outer(p('Before') + inner('', 12) + p('End')));
    expect(result.pages.length).toBeGreaterThan(1);
    expect(ruleClip(bodyTable(result, 0))).toEqual([-Infinity, 200]);
    expect(ruleClip(bodyTable(result, 1))).toEqual([-Infinity, Infinity]);
  });

  it('hides the cut text from the text layer', () => {
    const visible = (body: string) => textRunsForPage(layout(body), 0, { scale: 1 })
      .filter((run) => clippedBoxVisible({ x: run.x, y: run.y, width: run.w, height: run.h }, run.clips))
      .map((run) => run.text);
    // The second inner column starts at 190pt; a table moved 20pt has it wholly past the cell.
    const moved = inner('<w:tblInd w:w="400" w:type="dxa"/>');
    expect(visible(outer(p('Before') + moved + p('End')))).not.toContain('IR');
    expect(visible(outer(moved + p('End')))).toContain('IR');
  });
});
